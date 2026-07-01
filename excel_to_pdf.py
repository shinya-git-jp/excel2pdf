"""
Excel (.xlsx) を空行で区切ったブロックごとに PDF 化し、シート単位で1ファイルに結合する。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client as win32

# Excel 定数
XL_PAPER_SIZES: dict[str, int] = {
    "A4": 9,
    "LETTER": 1,
    "LEGAL": 5,
    "A3": 8,
}
XL_PORTRAIT = 1
XL_LANDSCAPE = 2
XL_TYPE_PDF = 0
XL_QUALITY_STANDARD = 0
XL_QUALITY_MINIMUM = 1
XL_DOWN_THEN_OVER = 1
XL_SHEET_VISIBLE = -1

PAPER_DIMENSIONS_INCH: dict[str, tuple[float, float]] = {
    "A4": (8.27, 11.69),
    "LETTER": (8.5, 11.0),
    "LEGAL": (8.5, 14.0),
    "A3": (11.69, 16.54),
}

POINTS_PER_INCH = 72.0
DEFAULT_CONFIG_PATH = Path(__file__).resolve().parent / "config.json"
HEADER_DATA_SCORE_THRESHOLD = 6


@dataclass
class VisualBlock:
    """シート上の1つの印刷単位（空行で区切られたセル塊）。"""

    index: int
    start_row: int
    start_col: int
    end_row: int
    end_col: int

    @property
    def print_area(self) -> str:
        return (
            f"{range_address(self.start_row, self.start_col)}:"
            f"{range_address(self.end_row, self.end_col)}"
        )


def load_config(config_path: Path) -> dict[str, Any]:
    with config_path.open(encoding="utf-8") as f:
        return json.load(f)


def inch_to_points(value: float) -> float:
    return value * POINTS_PER_INCH


def sanitize_filename(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*]', "_", name).strip() or "sheet"


def col_letter(col: int) -> str:
    result = ""
    while col > 0:
        col, rem = divmod(col - 1, 26)
        result = chr(65 + rem) + result
    return result


def range_address(row: int, col: int) -> str:
    return f"{col_letter(col)}{row}"


def cell_display_text(cell: Any) -> str:
    value = cell.Text
    if value is None:
        value = cell.Value
    if value is None:
        return ""
    return str(value).strip()


def cell_value_nonempty(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def normalize_range_values(values: Any) -> list[list[Any]]:
    """Range.Value2 を 2 次元リストに正規化する。"""
    if values is None:
        return [[]]
    if not isinstance(values, tuple):
        return [[values]]
    if len(values) == 0:
        return [[]]
    if not isinstance(values[0], tuple):
        return [list(values)]
    return [list(row) for row in values]


def load_used_range_grid(
    sheet: Any,
    max_rows: int | None = None,
    max_cols: int | None = None,
) -> tuple[list[list[Any]], int, int, int, int] | None:
    """UsedRange を一括取得し、(grid, start_row, start_col, end_row, end_col) を返す。"""
    used = sheet.UsedRange
    if used is None or int(used.Count) == 0:
        return None

    start_row = int(used.Row)
    start_col = int(used.Column)
    row_count = int(used.Rows.Count)
    col_count = int(used.Columns.Count)

    if max_rows is not None and row_count > max_rows:
        row_count = max_rows
    if max_cols is not None and col_count > max_cols:
        col_count = max_cols

    end_row = start_row + row_count - 1
    end_col = start_col + col_count - 1

    if row_count == int(used.Rows.Count) and col_count == int(used.Columns.Count):
        values = used.Value2
    else:
        cell_range = sheet.Range(
            range_address(start_row, start_col),
            range_address(end_row, end_col),
        )
        values = cell_range.Value2

    grid = normalize_range_values(values)

    # 行数・列数の不整合を補正（COM 戻り値の揺れ対策）
    while len(grid) < row_count:
        grid.append([])
    for i, row in enumerate(grid):
        if len(row) < col_count:
            grid[i] = row + [None] * (col_count - len(row))

    return grid, start_row, start_col, end_row, end_col


def grid_row_has_content(
    grid: list[list[Any]],
    row_idx: int,
    col_start: int,
    col_end: int,
) -> bool:
    if row_idx < 0 or row_idx >= len(grid):
        return False
    row = grid[row_idx]
    for col_idx in range(col_start, min(col_end + 1, len(row))):
        if cell_value_nonempty(row[col_idx]):
            return True
    return False


def grid_row_is_completely_empty(
    grid: list[list[Any]],
    row_idx: int,
    col_start: int,
    col_end: int,
) -> bool:
    """セルに文字データが1つもない行。"""
    return not grid_row_has_content(grid, row_idx, col_start, col_end)


def trim_grid_to_content_bounds(
    grid: list[list[Any]],
) -> tuple[int, int, int, int]:
    """グリッド内の実データ外接矩形（0-based）。"""
    if not grid:
        return 0, 0, -1, -1

    nrows = len(grid)
    ncols = max((len(row) for row in grid), default=0)
    if ncols == 0:
        return 0, 0, -1, -1

    row_top: int | None = None
    row_bottom: int | None = None
    for r in range(nrows):
        if grid_row_has_content(grid, r, 0, ncols - 1):
            if row_top is None:
                row_top = r
            row_bottom = r

    if row_top is None or row_bottom is None:
        return 0, 0, -1, -1

    col_left = ncols
    col_right = -1
    for r in range(row_top, row_bottom + 1):
        row = grid[r]
        for c in range(ncols):
            if c < len(row) and cell_value_nonempty(row[c]):
                col_left = min(col_left, c)
                col_right = max(col_right, c)

    if col_right < col_left:
        return 0, 0, -1, -1
    return row_top, col_left, row_bottom, col_right


def get_block_column_bounds_grid(
    grid: list[list[Any]],
    row_from: int,
    row_to: int,
    col_start: int,
    col_end: int,
) -> tuple[int, int]:
    """ブロック行範囲内の実データ列境界（グリッド 0-based）。"""
    min_col = col_end + 1
    max_col = col_start - 1

    for row_idx in range(row_from, row_to + 1):
        row = grid[row_idx] if row_idx < len(grid) else []
        for col_idx in range(col_start, min(col_end + 1, len(row))):
            if cell_value_nonempty(row[col_idx]):
                min_col = min(min_col, col_idx)
                max_col = max(max_col, col_idx)

    if min_col > max_col:
        return col_start, col_end
    return min_col, max_col


def scan_row_blocks_by_single_empty_row(
    grid: list[list[Any]],
    row_start: int,
    row_end: int,
    col_start: int,
    col_end: int,
) -> list[tuple[int, int]]:
    """
    上から走査し、完全に空の行（1行でも）でブロックを分割する。
    空行はどのブロックにも含めない。
    """
    blocks: list[tuple[int, int]] = []
    in_block = False
    block_start = row_start

    for row_idx in range(row_start, row_end + 1):
        if grid_row_is_completely_empty(grid, row_idx, col_start, col_end):
            if in_block:
                blocks.append((block_start, row_idx - 1))
                in_block = False
            continue

        if not in_block:
            block_start = row_idx
            in_block = True

    if in_block:
        blocks.append((block_start, row_end))
    return blocks


def detect_visual_blocks(sheet: Any, config: dict[str, Any]) -> list[VisualBlock]:
    """
    UsedRange を上から走査し、空行1行ごとにブロックを分割する。
    後からの結合・図形拡張は行わない。
    """
    max_scan_rows = int(config.get("scan_max_rows", 2000))
    max_scan_cols = int(config.get("scan_max_cols", 200))

    loaded = load_used_range_grid(sheet, max_scan_rows, max_scan_cols)
    if loaded is None:
        return []

    grid, abs_start_row, abs_start_col, _, _ = loaded
    row_top, col_left, row_bottom, col_right = trim_grid_to_content_bounds(grid)
    if row_bottom < row_top:
        return []

    row_blocks = scan_row_blocks_by_single_empty_row(
        grid, row_top, row_bottom, col_left, col_right
    )

    blocks: list[VisualBlock] = []
    for i, (row_from, row_to) in enumerate(row_blocks, start=1):
        c1, c2 = get_block_column_bounds_grid(
            grid, row_from, row_to, col_left, col_right
        )
        blocks.append(VisualBlock(
            index=i,
            start_row=abs_start_row + row_from,
            start_col=abs_start_col + c1,
            end_row=abs_start_row + row_to,
            end_col=abs_start_col + c2,
        ))
    return blocks


def get_used_bounds(sheet: Any) -> tuple[int, int, int, int] | None:
    loaded = load_used_range_grid(sheet)
    if loaded is None:
        return None
    _, start_row, start_col, end_row, end_col = loaded
    return start_row, start_col, end_row, end_col


# --- ヘッダー行検出（ブロックスコープ） ---


def row_data_score(
    sheet: Any,
    row: int,
    start_col: int,
    end_col: int,
) -> int:
    numeric = non_empty = 0
    for col in range(start_col, end_col + 1):
        cell = sheet.Cells(row, col)
        text = cell_display_text(cell)
        if not text:
            continue
        non_empty += 1
        value = cell.Value
        if isinstance(value, (int, float)) or hasattr(value, "year"):
            numeric += 1
    if non_empty == 0:
        return 0
    return int(numeric / non_empty * 10)


def is_data_row(
    sheet: Any,
    row: int,
    start_col: int,
    end_col: int,
    threshold: int = HEADER_DATA_SCORE_THRESHOLD,
) -> bool:
    return row_data_score(sheet, row, start_col, end_col) >= threshold


def row_style_score(
    sheet: Any,
    row: int,
    start_col: int,
    end_col: int,
) -> tuple[int, int, int]:
    filled = bold = border_bottom = 0
    for col in range(start_col, end_col + 1):
        cell = sheet.Cells(row, col)
        if cell_display_text(cell):
            filled += 1
        try:
            if bool(cell.Font.Bold):
                bold += 1
        except Exception:
            pass
        try:
            if cell.Borders(9).LineStyle != -4142:
                border_bottom += 1
        except Exception:
            pass
    return filled, bold, border_bottom


def _ranges_overlap(min_a: int, max_a: int, min_b: int, max_b: int) -> bool:
    return min_a <= max_b and min_b <= max_a


def detect_from_list_objects(
    sheet: Any,
    start_row: int,
    end_row: int,
    start_col: int,
    end_col: int,
) -> tuple[int, int] | None:
    try:
        count = int(sheet.ListObjects.Count)
    except Exception:
        return None
    if count < 1:
        return None

    best: tuple[int, int] | None = None
    best_overlap = -1

    for i in range(1, count + 1):
        try:
            table = sheet.ListObjects(i)
            if not table.ShowHeaders:
                continue
            tr = table.Range
            t_row, t_col = int(tr.Row), int(tr.Column)
            t_end_row = t_row + int(tr.Rows.Count) - 1
            t_end_col = t_col + int(tr.Columns.Count) - 1
            if not _ranges_overlap(start_row, end_row, t_row, t_end_row):
                continue
            if not _ranges_overlap(start_col, end_col, t_col, t_end_col):
                continue
            hr = table.HeaderRowRange
            hf = int(hr.Row)
            hl = hf + int(hr.Rows.Count) - 1
            score = (
                (min(end_row, t_end_row) - max(start_row, t_row) + 1)
                * (min(end_col, t_end_col) - max(start_col, t_col) + 1)
            )
            if score > best_overlap:
                best_overlap = score
                best = (hf, hl)
        except Exception:
            continue
    return best


def detect_structural_header_range(
    sheet: Any,
    start_row: int,
    end_row: int,
    start_col: int,
    end_col: int,
    config: dict[str, Any],
) -> tuple[int, int] | None:
    max_scan = int(config.get("header_scan_max_rows", 20))
    threshold = int(config.get("header_data_threshold", HEADER_DATA_SCORE_THRESHOLD))
    scan_end = min(start_row + max_scan - 1, end_row)

    first_data_row: int | None = None
    for row in range(start_row, scan_end + 1):
        if is_data_row(sheet, row, start_col, end_col, threshold):
            first_data_row = row
            break

    if first_data_row is None or first_data_row <= start_row:
        return None

    header_first = start_row
    header_last = first_data_row - 1
    width = max(1, end_col - start_col + 1)
    for row in range(start_row, header_last + 1):
        filled, bold, border_bottom = row_style_score(sheet, row, start_col, end_col)
        if filled >= max(2, width // 4) or bold >= 1 or border_bottom >= 1:
            header_first = row
            break

    if header_first > header_last:
        return None
    return header_first, header_last


def detect_block_header_rows(
    sheet: Any,
    block: VisualBlock,
    config: dict[str, Any],
) -> tuple[int, int, str]:
    """ブロック内の見出し行のみを検出（他ブロックのヘッダーは混ざらない）。"""
    start_row, end_row = block.start_row, block.end_row
    start_col, end_col = block.start_col, block.end_col

    from_table = detect_from_list_objects(
        sheet, start_row, end_row, start_col, end_col
    )
    if from_table is not None:
        first, last = from_table
        first = max(start_row, first)
        last = min(end_row, last)
        if first <= last:
            return first, last, "list_object"

    structural = detect_structural_header_range(
        sheet, start_row, end_row, start_col, end_col, config
    )
    if structural is not None:
        return structural[0], structural[1], "structural"

    fallback = max(1, int(config.get("header_row_count", 1)))
    return start_row, start_row + fallback - 1, "fallback"


# --- 印刷レイアウト ---


def printable_size_points(
    paper_key: str,
    orientation: int,
    margins_inch: dict[str, float],
) -> tuple[float, float]:
    w_in, h_in = PAPER_DIMENSIONS_INCH[paper_key]
    if orientation == XL_LANDSCAPE:
        w_in, h_in = h_in, w_in
    return (
        inch_to_points(w_in - margins_inch["left"] - margins_inch["right"]),
        inch_to_points(h_in - margins_inch["top"] - margins_inch["bottom"]),
    )


def get_print_dimensions(
    sheet: Any,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
) -> tuple[float, float]:
    cell_range = sheet.Range(
        range_address(start_row, start_col),
        range_address(end_row, end_col),
    )
    return float(cell_range.Width), float(cell_range.Height)


def calc_width_fit_zoom(content_w: float, printable_w: float) -> int:
    if content_w <= printable_w:
        return 100
    return max(1, int(printable_w / content_w * 100))


def calc_height_fit_zoom(content_h: float, printable_h: float) -> int:
    if content_h <= printable_h:
        return 100
    return max(1, int(printable_h / content_h * 100))


def get_margin_profiles(config: dict[str, Any]) -> list[tuple[str, dict[str, float]]]:
    normal = dict(config["margins_inch"])
    compact_cfg = config.get("compact_margins_inch")
    compact = dict(compact_cfg) if compact_cfg else {
        "left": normal.get("left", 0.5),
        "right": normal.get("right", 0.5),
        "top": 0.0,
        "bottom": 0.0,
    }
    return [("compact", compact), ("normal", normal)]


def paper_candidates(config: dict[str, Any]) -> list[str]:
    papers: list[str] = [config["paper_size"].upper()]
    for paper in config.get("escalate_paper_to", ["A3"]):
        key = paper.upper()
        if key not in papers:
            papers.append(key)
    return papers


def orientations_for_config(forced: str) -> list[int]:
    if forced == "portrait":
        return [XL_PORTRAIT]
    if forced == "landscape":
        return [XL_LANDSCAPE]
    return [XL_LANDSCAPE, XL_PORTRAIT]


def resolve_block_print_layout(
    content_w: float,
    content_h: float,
    config: dict[str, Any],
) -> dict[str, Any]:
    """
    ブロックの横幅を1ページに収める用紙・向き・余白を決定する。
    PrintArea が表ぴったりなら FitToPagesWide=1 で横いっぱいに拡大される。
    """
    min_zoom = int(config["min_zoom"])
    max_side = float(config.get("max_paper_side_inch", 17.5))
    forced = config.get("orientation", "auto").lower()

    candidates: list[dict[str, Any]] = []
    for margin_name, margins in get_margin_profiles(config):
        for paper in paper_candidates(config):
            if paper not in PAPER_DIMENSIONS_INCH:
                continue
            if max(PAPER_DIMENSIONS_INCH[paper]) > max_side:
                continue
            for orientation in orientations_for_config(forced):
                pw, ph = printable_size_points(paper, orientation, margins)
                width_zoom = calc_width_fit_zoom(content_w, pw)
                candidates.append({
                    "margin_name": margin_name,
                    "margins": margins,
                    "paper": paper,
                    "orientation": orientation,
                    "printable_w": pw,
                    "printable_h": ph,
                    "width_zoom": width_zoom,
                    "height_zoom": calc_height_fit_zoom(content_h, ph),
                })

    if not candidates:
        paper = config["paper_size"].upper()
        margins = dict(config.get("compact_margins_inch", config["margins_inch"]))
        orient = XL_LANDSCAPE if forced != "portrait" else XL_PORTRAIT
        pw, ph = printable_size_points(paper, orient, margins)
        return {
            "mode": "fit_width",
            "margin_name": "fallback",
            "margins": margins,
            "paper": paper,
            "orientation": orient,
            "width_zoom": calc_width_fit_zoom(content_w, pw),
            "height_zoom": calc_height_fit_zoom(content_h, ph),
        }

    valid = [c for c in candidates if c["width_zoom"] >= min_zoom]
    pool = valid if valid else candidates
    chosen = max(
        pool,
        key=lambda c: (
            c["width_zoom"],
            1 if c["margin_name"] == "compact" else 0,
            c["printable_w"] * c["printable_h"],
        ),
    )
    return {**chosen, "mode": "fit_width"}


def clear_page_breaks(sheet: Any) -> None:
    try:
        for i in range(sheet.HPageBreaks.Count, 0, -1):
            sheet.HPageBreaks(i).Delete()
        for i in range(sheet.VPageBreaks.Count, 0, -1):
            sheet.VPageBreaks(i).Delete()
    except Exception:
        pass


def apply_fit_to_one_page_wide(ps: Any) -> None:
    ps.FitToPagesWide = False
    ps.FitToPagesTall = False
    ps.Zoom = False
    ps.FitToPagesTall = False
    ps.FitToPagesWide = 1


def get_workbook_sheet(workbook: Any, sheet_index: int) -> Any:
    """COM 参照を毎回取り直し、デタッチした Sheet オブジェクトを避ける。"""
    return workbook.Worksheets(sheet_index)


def apply_block_print_title_rows(
    sheet: Any,
    header_first: int,
    header_last: int,
) -> str:
    if header_last < header_first:
        sheet.PageSetup.PrintTitleRows = ""
        return ""
    title_rows = f"${header_first}:${header_last}"
    ps = sheet.PageSetup
    ps.PrintTitleRows = ""
    ps.PrintTitleRows = title_rows
    return title_rows


def apply_block_page_setup(
    sheet: Any,
    block: VisualBlock,
    config: dict[str, Any],
) -> dict[str, Any]:
    """1ブロック分の PrintArea / FitToPages / PrintTitleRows を適用。"""
    header_first, header_last, header_source = detect_block_header_rows(
        sheet, block, config
    )

    content_w, content_h = get_print_dimensions(
        sheet, block.start_row, block.start_col, block.end_row, block.end_col
    )
    layout = resolve_block_print_layout(content_w, content_h, config)
    margins = layout["margins"]

    ps = sheet.PageSetup
    clear_page_breaks(sheet)

    ps.PrintArea = block.print_area
    ps.PaperSize = XL_PAPER_SIZES[layout["paper"]]
    ps.Orientation = layout["orientation"]
    ps.LeftMargin = inch_to_points(margins["left"])
    ps.RightMargin = inch_to_points(margins["right"])
    ps.TopMargin = inch_to_points(margins["top"])
    ps.BottomMargin = inch_to_points(margins["bottom"])
    ps.CenterHorizontally = bool(config.get("center_horizontally", False))
    ps.CenterVertically = bool(config.get("center_vertically", False))
    ps.Order = XL_DOWN_THEN_OVER
    ps.BlackAndWhite = False
    ps.Draft = False

    # 横1ページ固定（PrintArea が表ぴったりなら横幅いっぱいに拡大）
    apply_fit_to_one_page_wide(ps)
    title_rows = apply_block_print_title_rows(sheet, header_first, header_last)

    return {
        **layout,
        "block_index": block.index,
        "print_area": block.print_area,
        "header_first": header_first,
        "header_last": header_last,
        "header_source": header_source,
        "print_title_rows": title_rows,
    }


def export_sheet_to_pdf(
    workbook: Any,
    sheet_index: int,
    pdf_path: Path,
    quality: str,
) -> None:
    """PDF 出力直前に Sheet 参照を取り直して COM デタッチを防ぐ。"""
    sheet = get_workbook_sheet(workbook, sheet_index)
    pdf_quality = (
        XL_QUALITY_STANDARD if quality.lower() == "standard" else XL_QUALITY_MINIMUM
    )
    sheet.ExportAsFixedFormat(
        Type=XL_TYPE_PDF,
        Filename=str(pdf_path.resolve()),
        Quality=pdf_quality,
        IncludeDocProperties=True,
        IgnorePrintAreas=False,
        OpenAfterPublish=False,
    )


def format_sheet_filename(
    config: dict[str, Any],
    workbook_name: str,
    sheet_name: str,
) -> str:
    pattern = config.get("filename_pattern", "{workbook}_{sheet}.pdf")
    return pattern.format(workbook=workbook_name, sheet=sheet_name, block=0)


def format_temp_block_filename(
    config: dict[str, Any],
    workbook_name: str,
    sheet_name: str,
    block_index: int,
) -> str:
    pattern = config.get(
        "temp_filename_pattern",
        "_tmp_{workbook}_{sheet}_block{block}.pdf",
    )
    return pattern.format(
        workbook=workbook_name,
        sheet=sheet_name,
        block=block_index,
    )


def merge_pdf_files(sources: list[Path], destination: Path) -> None:
    """複数 PDF を順番に結合して1ファイルに書き出す。"""
    if not sources:
        raise ValueError("No PDF sources to merge.")

    destination.parent.mkdir(parents=True, exist_ok=True)

    if len(sources) == 1:
        shutil.move(str(sources[0]), str(destination))
        return

    from pypdf import PdfReader, PdfWriter

    writer = PdfWriter()
    for path in sources:
        reader = PdfReader(str(path))
        for page in reader.pages:
            writer.add_page(page)
    with destination.open("wb") as fp:
        writer.write(fp)


def cleanup_temp_files(paths: list[Path], temp_dir: Path | None = None) -> None:
    """結合成功後に中間 PDF と空の一時ディレクトリを削除する。"""
    for path in paths:
        try:
            if path.exists():
                os.remove(path)
        except OSError:
            pass
    if temp_dir is not None:
        try:
            temp_dir.rmdir()
        except OSError:
            pass
        try:
            temp_dir.parent.rmdir()
        except OSError:
            pass


def convert_workbook(config: dict[str, Any], base_dir: Path) -> list[Path]:
    input_path = (base_dir / config["input"]).resolve()
    output_dir = (base_dir / config["output_dir"]).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    pythoncom.CoInitialize()
    excel = None
    workbook = None
    created: list[Path] = []
    workbook_name = sanitize_filename(input_path.stem)

    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = bool(config.get("excel_visible", False))
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.Interactive = False

        workbook = excel.Workbooks.Open(
            str(input_path),
            ReadOnly=False,
            UpdateLinks=0,
        )

        sheet_count = int(workbook.Worksheets.Count)
        for sheet_index in range(1, sheet_count + 1):
            sheet = get_workbook_sheet(workbook, sheet_index)

            if not config.get("include_hidden_sheets", False):
                if int(sheet.Visible) != XL_SHEET_VISIBLE:
                    continue

            sheet_display_name = str(sheet.Name)
            blocks = detect_visual_blocks(sheet, config)
            if not blocks:
                print(f"  Skip empty sheet: {sheet_display_name}")
                continue

            sheet_name = sanitize_filename(sheet_display_name)
            print(f"  Sheet: {sheet_display_name} ({len(blocks)} block(s))")

            temp_dir = output_dir / ".tmp" / f"{workbook_name}_{sheet_name}"
            temp_dir.mkdir(parents=True, exist_ok=True)
            temp_paths: list[Path] = []

            try:
                for block in blocks:
                    sheet = get_workbook_sheet(workbook, sheet_index)
                    layout = apply_block_page_setup(sheet, block, config)
                    temp_name = format_temp_block_filename(
                        config, workbook_name, sheet_name, block.index
                    )
                    temp_path = temp_dir / temp_name
                    export_sheet_to_pdf(
                        workbook,
                        sheet_index,
                        temp_path,
                        config.get("pdf_quality", "standard"),
                    )
                    temp_paths.append(temp_path)

                    mode = layout["mode"]
                    zoom_info = f"width_zoom≈{layout['width_zoom']}%"
                    orient = (
                        "landscape"
                        if layout["orientation"] == XL_LANDSCAPE
                        else "portrait"
                    )
                    print(
                        f"    block{block.index} (temp) -> {temp_path.name} "
                        f"[{layout['paper']} {orient}, {mode}, {zoom_info}, "
                        f"area={block.print_area}, "
                        f"header={layout['print_title_rows']} "
                        f"({layout['header_source']})]"
                    )

                final_name = format_sheet_filename(config, workbook_name, sheet_name)
                final_path = output_dir / final_name
                merge_pdf_files(temp_paths, final_path)
                cleanup_temp_files(temp_paths, temp_dir)
                created.append(final_path)
                print(f"  Merged -> {final_path.name} ({len(blocks)} block(s))")
            except Exception:
                print(
                    f"  Error on sheet '{sheet_display_name}': merge failed; "
                    f"temp files kept in {temp_dir}",
                    file=sys.stderr,
                )
                raise

        if workbook is not None:
            workbook.Close(SaveChanges=False)
            workbook = None
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return created


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Convert Excel sheets to PDF (block-optimized, merged per sheet)."
    )
    parser.add_argument(
        "-c",
        "--config",
        type=Path,
        default=DEFAULT_CONFIG_PATH,
        help=f"Path to config JSON (default: {DEFAULT_CONFIG_PATH.name})",
    )
    args = parser.parse_args()

    config_path = args.config.resolve()
    if not config_path.exists():
        print(f"Config not found: {config_path}", file=sys.stderr)
        return 1

    config = load_config(config_path)
    base_dir = config_path.parent

    print(f"Input : {(base_dir / config['input']).resolve()}")
    print(f"Output: {(base_dir / config['output_dir']).resolve()}")
    print("Converting (block-optimize + merge per sheet)...")

    try:
        paths = convert_workbook(config, base_dir)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print(f"Done. {len(paths)} PDF(s) created.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
