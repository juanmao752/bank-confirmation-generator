"""Fill 3-8-2 using only records matched, reviewed and in scope for generated letters.

Standalone runs use the same preflight; never re-read all detail sheets after a
pipeline preflight. C, N/O, Q, R–T, W–AF remain available for project follow-up.
"""
import argparse
from copy import copy
from decimal import Decimal, InvalidOperation
import math
import unicodedata
from io import BytesIO
import json
from pathlib import Path
import re
import sys
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.views import Selection

from excel_input import visible_sheets, text_value

DATA_START = 8
TOTAL_COLUMNS = (11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22)
ORIGINAL_CURRENCY_COLUMNS = (12, 14, 16, 19, 21)
CNY_CODES = {"人民币", "CNY", "RMB"}


def _number(value):
    """Reject malformed numbers, silent Excel precision loss, infinity and NaN."""
    value = getattr(value, "value", value)
    if value is None or str(value).strip() in ("", "无", "不适用", "-", "—"):
        return None
    raw = str(value).strip().replace("，", ",")
    if "," in raw and not re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", raw):
        raise ValueError("控制表金额千分位格式有误")
    try:
        amount = Decimal(raw.replace(",", ""))
    except InvalidOperation as exc:
        raise ValueError("控制表金额不是有效数字") from exc
    if (not amount.is_finite() or not -307 <= amount.adjusted() <= 307
            or len(amount.normalize().as_tuple().digits) > 15):
        raise ValueError("控制表金额不是可由 Excel 精确表示的有限数字，请复核源数据")
    return float(amount)


def accounts_from_report(report, include_closed=False):
    """Preserve letter order, actual outward number, confirmed rows and each base date."""
    if report.get("issues"):
        raise ValueError("尚有全局预检问题，不能汇总控制表")
    result = []
    for letter in report["letters"]:
        if letter["status"] != "可生成":
            continue
        if "control_rows" not in letter:
            raise ValueError("预检缺少控制表依据，请用当前版本重新预检")
        meta = letter["meta"]
        for row in letter["control_rows"]:
            item = row["item"]
            if item != "1" and not (include_closed and item == "3"):
                continue
            if letter["items"][item]["status"] != "included":
                raise ValueError("控制表账户与已确认范围不一致")
            if not row.get("account"):
                raise ValueError("控制表缺少可追溯账号，请复核原表")
            result.append({
                "number": meta["number"], "base_date": meta.get("base_date"),
                "company": row.get("account_name") or meta["company"],
                "bank": row.get("opening_bank") or "",
                "account": row["account"], "account_type": row.get("account_type", ""),
                "currency": row.get("currency", ""), "source": row.get("source", ""),
                "subject": "银行存款" if item == "1" else "注销的银行存款账户",
                "amount": _number(row.get("amount")) if item == "1" else None,
                "cny_amount": _number(row.get("cny_amount")) if item == "1" else None,
            })
    return result


def _unique_keys(pairs):
    result = {}
    for name, value in pairs:
        if name in result:
            raise ValueError("确认记录包含重复键，请合并后再试。")
        result[name] = value
    return result


def _invalid_constant(_):
    raise ValueError("确认记录中含有非有限数值。")


def collect_accounts(paths, overrides=None, include_closed=False, *, format_no=1, supplement=None):
    from import_jimu_xlsm import read_jimu
    from preflight import preflight
    prepared = [read_jimu(p) if Path(p).suffix.lower() == ".xlsm" else p for p in paths]
    report = preflight(prepared, format_no, supplement, overrides or {})
    if (not report["letters"] or report["issues"]
            or any(letter["status"] != "可生成" for letter in report["letters"])):
        raise ValueError("控制表单独生成须全批预检通过，请先运行 run_pipeline.py preflight 并确认范围")
    return accounts_from_report(report, include_closed)


def _apply_style(cell, spec):
    """Apply a style dict produced by make_control_template.py."""
    font = spec.get("font") or {}
    if font.get("name") or font.get("size"):
        cell.font = Font(name=font.get("name") or "Times New Roman",
                         size=font.get("size") or 10,
                         bold=bool(font.get("bold")),
                         italic=bool(font.get("italic")),
                         color=Color(rgb=font["color"]) if font.get("color") else None)
    border = spec.get("border") or {}
    cell.border = Border(
        left=Side(style=border.get("left", {}).get("style"),
                  color=border.get("left", {}).get("color")),
        right=Side(style=border.get("right", {}).get("style"),
                   color=border.get("right", {}).get("color")),
        top=Side(style=border.get("top", {}).get("style"),
                 color=border.get("top", {}).get("color")),
        bottom=Side(style=border.get("bottom", {}).get("style"),
                    color=border.get("bottom", {}).get("color")),
    )
    align = spec.get("alignment") or {}
    cell.alignment = Alignment(horizontal=align.get("horizontal"),
                               vertical=align.get("vertical"),
                               wrap_text=align.get("wrap_text"))
    fill = spec.get("fill") or {}
    if fill.get("pattern"):
        cell.fill = PatternFill(fill_type=fill["pattern"],
                                fgColor=Color(rgb=fill["color"]) if fill.get("color") else "000000")
    cell.number_format = spec.get("number_format") or "General"


def _put(sheet, row, col, value):
    """An account or a name beginning with '=' must remain literal workbook data."""
    if value is None or value == "":
        return
    if isinstance(value, str) and len(value) > 32767:
        raise ValueError(f"控制表 R{row}C{col} 超过 Excel 文本长度限制")
    cell = sheet.cell(row, col, value)
    if isinstance(value, str):
        cell.data_type = "s"


def _style_row(sheet, row, spec, height, style_cache):
    if height:
        sheet.row_dimensions[row].height = height
    for idx, style in spec.items():
        cell = sheet.cell(row, int(idx))
        if idx not in style_cache:
            _apply_style(cell, style)
            style_cache[idx] = cell._style
        else:
            cell._style = style_cache[idx]


def _size_text_columns(sheet, last):
    """Only widen populated columns. Long bank/account names may need extra lines."""
    if last < DATA_START:
        return
    for col in (2, 4, 5, 6, 7, 8, 9, 10, 34):
        cells = [sheet.cell(r, col) for r in range(DATA_START, last + 1)]
        widths = [sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1
                      for ch in str(cell.value or "")) for cell in cells]
        if not any(widths):
            continue
        dimension = sheet.column_dimensions[get_column_letter(col)]
        dimension.width = max(dimension.width, min(48, max(widths) + 4))
        for cell, width in zip(cells, widths):
            if width + 2 > dimension.width:
                # Style ids from other rows are shared; copy before enabling wrap.
                cell._style = copy(cell._style)
                align = copy(cell.alignment)
                align.wrap_text = True
                cell.alignment = align
                dim = sheet.row_dimensions[cell.row]
                dim.height = min(409, max(dim.height or 0, 16 * math.ceil(width / (dimension.width - 2))))


def _currency(code):
    upper = (code or "").strip().upper()
    return "CNY" if upper in CNY_CODES else upper


def _total_formulas(sheet, row, last, *, mixed_dates, mixed_currency):
    # Difference and balance totals must not silently count missing records as zero.
    for col in TOTAL_COLUMNS:
        key = get_column_letter(col)
        span = f"{key}{DATA_START}:{key}{last}"
        if col == 11:
            formula = f"=SUM({span})"
        elif col == 18:
            formula = f'=IF(COUNT({span})=0,"",SUM({span}))'
        elif mixed_dates or (col in ORIGINAL_CURRENCY_COLUMNS and mixed_currency):
            continue
        else:
            formula = f'=IF(COUNT({span})=ROWS({span}),SUM({span}),"")'
        sheet.cell(row, col, formula)


def fill(template, destination, accounts, year_label=None, mailing=None, account_list=None,
         style_file=None):
    """Generate a fresh control workbook; incomplete balance totals remain blank."""
    template = Path(template)
    destination = Path(destination)
    if destination.suffix.lower() != ".xlsx":
        raise ValueError("控制表输出必须是 .xlsx 文件")
    if destination.exists():
        raise FileExistsError("控制表已存在，请使用新文件名")
    style_file = Path(style_file) if style_file else template.with_suffix(".styles.json")
    styles = json.loads(style_file.read_text(encoding="utf-8"))
    book = load_workbook(template, keep_links=False)
    sheet = book.active
    if (len(book.sheetnames) != 1 or sheet.max_row != 7 or sheet.max_column != 34
            or sheet["G4"].value != "银行账号" or sheet["K4"].value != "函证数量"
            or styles.get("data_start") != DATA_START or styles.get("max_col") != 34
            or set(styles.get("data", {})) != {str(i) for i in range(1, 35)}):
        raise ValueError("控制表空白模板或行样式与 3-8-2 的 7 行、34 列表头不符")
    # The 1215 blank workbook inherited AB77: freezing 76 rows hides data on small screens.
    sheet.sheet_view.pane = None
    sheet.sheet_view.selection = [Selection()]
    sheet.freeze_panes = "E8"
    sheet.print_title_rows = "1:7"
    listed = {re.sub(r"\s+", "", str(a)) for a in account_list if re.sub(r"\s+", "", str(a))} if account_list is not None else None
    accounts = list(accounts)
    confirmed = {a["account"] for a in accounts}
    orphans = sorted(listed - confirmed) if listed else []
    currencies = {_currency(a.get("currency")) for a in accounts}
    mixed_currency = len(currencies - {""}) > 1
    mixed_dates = len({a.get("base_date") for a in accounts}) > 1
    if mixed_dates and year_label:
        raise ValueError("同批含不同基准日，不能用同一 --year-label 覆盖")
    missing_amount, missing_currency, unconverted = [], [], []
    missing_bank = [a for a in accounts if not a.get("bank")]
    seen, cache = set(), {}
    cursor = DATA_START
    for index, account in enumerate(accounts, 1):
        number, account_no = account["number"], account["account"]
        if not number or not isinstance(account_no, str) or not account_no.strip():
            raise ValueError(f"控制表第 {cursor} 行缺对外编号或文本型银行账号")
        _style_row(sheet, cursor, styles["data"], styles.get("data_height"), cache)
        for col, value in ((1, index), (2, year_label or account.get("base_date")),
                           (4, number), (5, account.get("company")), (6, account.get("bank")),
                           (7, account_no), (8, account.get("account_type")), (9, account.get("currency")),
                           (10, account["subject"]), (11, 1 if number not in seen else None)):
            _put(sheet, cursor, col, value)
        seen.add(number)

        amount = _number(account.get("amount"))
        cny = _number(account.get("cny_amount"))
        currency = _currency(account.get("currency"))
        if account["subject"] != "注销的银行存款账户":
            if amount is None:
                missing_amount.append(account)
            if not currency:
                missing_currency.append(account)
            if currency == "CNY" and cny is None:
                cny = amount
            if cny is None and currency and currency != "CNY":
                unconverted.append(account)
        _put(sheet, cursor, 12, amount)
        _put(sheet, cursor, 13, cny)
        for col, left, right in ((16, "L", "N"), (21, "N", "S"), (22, "O", "T")):
            a, b = f"{left}{cursor}", f"{right}{cursor}"
            sheet.cell(cursor, col, f'=IF(COUNT({a},{b})=2,{a}-{b},"")')
        if mailing:
            for col, key in ((23, "recipient"), (24, "address"), (25, "sent_date"), (26, "tracking")):
                _put(sheet, cursor, col, mailing.get(key))
        if listed is not None:
            _put(sheet, cursor, 33, "是" if account_no in listed else "否")
        cursor += 1

    last = cursor - 1
    for account in orphans:
        _style_row(sheet, cursor, styles["data"], styles.get("data_height"), cache)
        _put(sheet, cursor, 33, "否")
        _put(sheet, cursor, 34, account)
        cursor += 1
    _size_text_columns(sheet, cursor - 1)
    if accounts:
        _style_row(sheet, cursor, styles.get("total") or {}, styles.get("total_height"), {})
        _put(sheet, cursor, 1, "合计")
        _total_formulas(sheet, cursor, last, mixed_dates=mixed_dates, mixed_currency=mixed_currency or bool(missing_currency))

    book.calculation.fullCalcOnLoad = True
    data = BytesIO()
    book.save(data)
    book.close()
    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open("xb") as stream:
        stream.write(data.getbuffer())
    comparable = accounts and not (mixed_currency or missing_currency or mixed_dates or missing_amount) and all(
        a["subject"] != "注销的银行存款账户" for a in accounts)
    return {
        "rows": len(accounts), "last_data_row": last, "total_row": cursor if accounts else None,
        "orphans": orphans, "unconverted": unconverted, "missing_amount": missing_amount,
        "missing_bank": missing_bank, "missing_currency": missing_currency, "mixed_currency": mixed_currency, "mixed_dates": mixed_dates,
        "amount_sum": float(sum(Decimal(str(_number(a["amount"]))) for a in accounts)) if comparable else None,
    }


def read_account_list(path):
    """Read a labelled account column, or one account per text line, not arbitrary numbers."""
    path = Path(path)
    numbers = []
    if path.suffix.lower() in (".xlsx", ".xls"):
        for _, rows in visible_sheets(path):
            for ri, row in enumerate(rows[:20]):
                columns = [i for i, cell in enumerate(row) if text_value(cell).replace(" ", "") in
                           {"账号", "银行账号", "银行帐号", "帐号", "开户账号", "账户号码", "账户账号"}]
                if len(columns) > 1:
                    raise ValueError("开户清单有多个账号列，请整理为单一账号列")
                if not columns:
                    continue
                for line in rows[ri + 1:]:
                    cell = line[columns[0]]
                    text = text_value(cell)
                    if cell.error:
                        raise ValueError("开户清单账号有错误或未缓存公式，请核实")
                    if not text:
                        continue
                    if not isinstance(cell.value, str):
                        raise ValueError("开户清单账号须为文本，避免精度截断或丢失前导零")
                    cleaned = re.sub(r"\s+", "", text)
                    if cleaned:
                        numbers.append(cleaned)
                break
    elif path.suffix.lower() == ".txt":
        for line in path.read_text(encoding="utf-8-sig").splitlines():
            text = re.sub(r"\s+", "", line)
            if text and not re.fullmatch(r"[0-9A-Za-z-]{8,}", text):
                raise ValueError("开户清单文本须每行一个账号，请先核实 OCR 结果")
            if text:
                numbers.append(text)
    else:
        raise ValueError("开户清单须是 .xlsx、.xls 或每行一个账号的 .txt")
    if not numbers:
        raise ValueError("开户清单未识别到有效账号，请检查账号表头及明细")
    return list(dict.fromkeys(numbers))


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="从已确认范围和账户生成 3-8-2 银行账户核查控制表")
    parser.add_argument("--excel", required=True, action="append", type=Path, help="函证 .xlsx/.xls/.xlsm，可重复")
    parser.add_argument("--format", choices=(1, 2), type=int, default=1)
    parser.add_argument("--answers", type=Path)
    parser.add_argument("--supplement", type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--template", type=Path,
                        default=Path(__file__).resolve().parent.parent / "templates" / "3-8-2 银行账户核查控制表（空白模板）.xlsx")
    parser.add_argument("--year-label")
    parser.add_argument("--account-list", type=Path)
    parser.add_argument("--include-closed", action="store_true", help="同时纳入第 3 项注销账户（余额合计不完整时留空）")
    options = parser.parse_args()
    try:
        if options.answers:
            overrides = json.loads(options.answers.read_text(encoding="utf-8-sig"),
                                   object_pairs_hook=_unique_keys, parse_constant=_invalid_constant)
            if not isinstance(overrides, dict):
                raise ValueError("确认记录须为 JSON 对象。")
        else:
            overrides = {}
        accounts = collect_accounts(options.excel, overrides, options.include_closed,
                                    format_no=options.format, supplement=options.supplement)
        listed = read_account_list(options.account_list) if options.account_list else None
        result = fill(options.template, options.out, accounts, year_label=options.year_label, account_list=listed)
    except (ValueError, OSError, TypeError, ImportError, BadZipFile, ParseError) as exc:
        parser.error(str(exc))
    print(f"已生成 {result['rows']} 行；开户清单待核 {len(result['orphans'])} 项，"
          f"原币余额待补 {len(result['missing_amount'])} 项，未折算 {len(result['unconverted'])} 项。")
    if result["missing_bank"]:
        print(f"开户银行缺失 {len(result['missing_bank'])} 项，F 列留空待核，不以收件行代填。")
    if result["mixed_currency"] or result["mixed_dates"] or result["missing_currency"]:
        print("币种不明、币种不同或基准日不一时，不汇总不可比的金额。")


if __name__ == "__main__":
    main()
