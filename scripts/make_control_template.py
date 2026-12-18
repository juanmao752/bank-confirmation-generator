"""Extract the 3-8-2 control-table header and row styles from a project workbook.

Produces two artefacts:
  1. a blank .xlsx holding only rows 1-7 (the four-level header), column widths, merges and
     freeze panes — no account rows, no total row, so row count never depends on the template;
  2. a .json describing the data-row and total-row cell styles, applied at fill time.

Keeping the styles in JSON rather than in spare template rows means the generated table can
hold any number of accounts without insert/delete gymnastics.
"""
import argparse
import json
from copy import copy
from io import BytesIO
from pathlib import Path
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

HEADER_ROWS = (1, 2, 3, 4, 5, 6, 7)
DATA_START = 8


def _rgb(item):
    """Return a hex colour string, handling theme/indexed/auto colours safely."""
    if item is None:
        return None
    value = getattr(item, "rgb", None)
    if isinstance(value, str):
        return value
    if isinstance(value, (int, float)):
        text = str(value)
        return text if len(text) == 6 else None
    return None


def _font(cell):
    font = cell.font
    return {
        "name": font.name, "size": font.size, "bold": font.bold, "italic": font.italic,
        "color": _rgb(font.color),
    }


def _border(cell):
    border = cell.border

    def side(item):
        return {"style": getattr(item, "style", None), "color": _rgb(getattr(item, "color", None))}

    return {name: side(getattr(border, name)) for name in ("left", "right", "top", "bottom")}


def _style(cell):
    return {
        "font": _font(cell),
        "border": _border(cell),
        "alignment": {
            "horizontal": cell.alignment.horizontal,
            "vertical": cell.alignment.vertical,
            "wrap_text": cell.alignment.wrap_text,
        },
        "number_format": cell.number_format,
        "fill": {"pattern": cell.fill.patternType, "color": _rgb(cell.fill.fgColor)},
    }


def _find_total_row(sheet):
    for row in range(DATA_START, sheet.max_row + 1):
        value = sheet.cell(row, 11).value
        if isinstance(value, str) and value.upper().startswith("=SUM"):
            return row
    return None


def build(source, destination, style_file):
    destination, style_file = Path(destination), Path(style_file)
    if destination.exists() or style_file.exists():
        raise FileExistsError("模板或样式文件已存在，不能覆盖")
    if destination.suffix.lower() != ".xlsx" or style_file.suffix.lower() != ".json":
        raise ValueError("模板和样式须分别输出 .xlsx 和 .json")
    origin = load_workbook(source, keep_links=False)
    sheet = origin[origin.sheetnames[0]]
    max_col = sheet.max_column

    book = Workbook()
    target = book.active
    target.title = "3-8-2"
    if (max_col != 34 or sheet["G4"].value != "银行账号" or sheet["K4"].value != "函证数量"
            or sheet.max_row < DATA_START):
        raise ValueError("须提供 3-8-2 标准工作表及一行数据样式")
    canonical = Path(__file__).resolve().parents[1] / "templates" / "3-8-2 银行账户核查控制表（空白模板）.xlsx"
    # Never copy custom project names, links or hidden formulas from a header.
    reference = load_workbook(canonical, keep_links=False)
    if any(sheet.cell(row, col).value != reference.active.cell(row, col).value
           for row in HEADER_ROWS for col in range(1, max_col + 1)):
        raise ValueError("源表表头与空白模板不同，请先核实并清除项目专有信息")
    reference.close()

    for row in HEADER_ROWS:
        for col in range(1, max_col + 1):
            src = sheet.cell(row, col)
            dst = target.cell(row, col)
            if src.value is not None:
                dst.value = src.value
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.protection = copy(src.protection)
            dst.number_format = src.number_format

    for merged in sheet.merged_cells.ranges:
        if merged.max_row <= HEADER_ROWS[-1]:
            target.merge_cells(str(merged))

    for col in range(1, max_col + 1):
        letter = get_column_letter(col)
        dimension = sheet.column_dimensions.get(letter)
        if dimension is not None and dimension.width:
            target.column_dimensions[letter].width = dimension.width
    for row in HEADER_ROWS:
        dimension = sheet.row_dimensions.get(row)
        if dimension is not None and dimension.height:
            target.row_dimensions[row].height = dimension.height

    target.freeze_panes = "E8"

    data_dimension = sheet.row_dimensions.get(DATA_START)
    total_row = _find_total_row(sheet)
    total_dimension = sheet.row_dimensions.get(total_row) if total_row else None
    styles = {
        "sheet": target.title,
        "max_col": max_col,
        "data_start": DATA_START,
        "data_height": data_dimension.height if data_dimension is not None else None,
        "total_height": total_dimension.height if total_dimension is not None else None,
        "data": {str(col): _style(sheet.cell(DATA_START, col)) for col in range(1, max_col + 1)},
        "total": {str(col): _style(sheet.cell(total_row, col)) for col in range(1, max_col + 1)} if total_row else {},
    }

    destination.parent.mkdir(parents=True, exist_ok=True)
    style_file.parent.mkdir(parents=True, exist_ok=True)
    buffer = BytesIO()
    book.save(buffer)
    book.close()
    origin.close()
    with destination.open("xb") as stream:
        stream.write(buffer.getbuffer())
    with style_file.open("x", encoding="utf-8") as stream:
        json.dump(styles, stream, ensure_ascii=False, indent=2)
    return {
        "sheet": target.title,
        "max_col": max_col,
        "merged": len([m for m in sheet.merged_cells.ranges if m.max_row <= HEADER_ROWS[-1]]),
        "has_total_style": bool(total_row),
    }


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="从项目控制表提取空白模板与行样式")
    parser.add_argument("--source", required=True, type=Path, help="项目现有 3-8-2 控制表")
    parser.add_argument("--output", required=True, type=Path, help="输出的空白模板 xlsx")
    parser.add_argument("--styles", required=True, type=Path, help="输出的行样式 json")
    options = parser.parse_args()
    result = build(options.source, options.output, options.styles)
    print(f"模板已生成 {options.output}")
    print(f"样式已生成 {options.styles}")
    print(f"  工作表 {result['sheet']} | 列数 {result['max_col']} | 表头合并 {result['merged']} | "
          f"含合计行样式 {result['has_total_style']}")
