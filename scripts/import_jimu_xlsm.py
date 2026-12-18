"""只读识别券商积木式 XLSM。仅解析工作簿、样式、字符串和目标 XML；不加载 VBA 或更新外部链接。

主流程使用 read_jimu() 直接提供带原坐标的 Cell，不生成临时文件。
兼容的 convert() 仅在单独明确调用时导出数据副本和空确认框架。
"""
import argparse
from dataclasses import dataclass
from datetime import datetime, timedelta
import json
import math
from pathlib import Path
import posixpath
import re
import sys
from xml.etree import ElementTree as ET
import zipfile

from excel_input import Cell, get_column_letter, text_value
from schema import DETAIL, key

ITEM_SHEETS = {
    "存款": "1", "借款": "2", "销户": "3",
    "委托贷款委托人": "4", "委托贷款借款人": "5",
    "担保（包含保函）提供": "6a", "担保（包含保函）接受": "6b",
    "应付票据": "7", "票据贴现": "8", "票据托收": "9", "信用证": "10",
    "外汇买卖合约": "11", "有价证券和其他产权文件": "12", "理财产品": "13",
    "其他": "14", "资金池": "annex",
}

# (源列号, 目标字段) —— 字段名照 schema.DETAIL；汇率列必须用 interestRate 以免与 fx_rate 撞
COLUMN_MAP = {
    "1": [(2, "account_name"), (3, "account"), (5, "currency"), (6, "interestRate"),
          (7, "account_type"), (8, "amount"), (9, "pool"), (10, "open_date"),
          (11, "end_date"), (12, "restriction"), (13, "remark")],
    "2": [(2, "borrower"), (3, "loan_account"), (4, "currency"), (5, "amount"),
          (7, "loan_date"), (8, "maturity"), (9, "interestRate"), (10, "pledge"), (13, "remark")],
    "3": [(2, "account_name"), (6, "account"), (9, "currency"), (11, "close_date")],
    "4": [(2, "account_name"), (4, "account"), (6, "counterparty"), (8, "currency"),
          (9, "interestRate"), (10, "amount"), (12, "term"), (13, "remark")],
    "5": [(2, "account_name"), (4, "account"), (6, "counterparty"), (8, "currency"),
          (9, "interestRate"), (10, "amount"), (12, "term"), (13, "remark")],
    "6a": [(2, "guaranteed"), (3, "guarantee_type"), (5, "currency"), (7, "amount"),
           (8, "maturity"), (9, "contract"), (12, "remark")],
    "6b": [(2, "guaranteed"), (4, "guarantee_type"), (6, "currency"), (7, "amount"),
           (8, "maturity"), (9, "contract"), (12, "remark")],
    "7": [(2, "draft"), (4, "account"), (7, "currency"), (8, "amount"),
          (9, "draft_date"), (10, "maturity"), (12, "pledge")],
    "8": [(2, "draft"), (3, "acceptor"), (6, "currency"), (7, "amount"),
          (8, "draft_date"), (9, "maturity"), (10, "discount_date"),
          (12, "discount_rate"), (13, "discount_amount")],
    "9": [(2, "draft"), (4, "acceptor"), (8, "currency"), (9, "amount"),
          (10, "draft_date"), (12, "maturity")],
    "10": [(2, "credit_number"), (4, "beneficiary"), (8, "currency"), (9, "amount"),
           (10, "maturity"), (12, "unused")],
    "11": [(2, "fx_type"), (4, "contract"), (7, "sell_currency"), (8, "buy_currency"),
           (9, "amount"), (10, "fx_rate"), (12, "settlement")],
    "12": [(2, "security_name"), (6, "security_number"), (9, "quantity"),
           (10, "currency"), (12, "amount")],
    "13": [(2, "product"), (4, "product_type"), (6, "currency"), (7, "share"),
           (8, "nav"), (9, "purchase_date"), (10, "maturity"), (12, "restriction")],
    "annex": [(2, "sequence"), (3, "provider"), (4, "provider_account"), (6, "user_company"),
              (7, "user_account"), (9, "currency"), (10, "amount"), (13, "remark")],
}

# 写表头时的别名：`end_date` 这个字段名会被 _match 的别名表撞到 term_end（别名 endDate），
# 改用 end_date 自己的别名 terminationDate，绕开碰撞。
HEADER_ALIAS = {"end_date": "terminationDate"}
# 编号/账号类字段：源表单元格里可能有换行符，
# 抄进来会让 Word 里显示成多行，必须把空白全去掉。
IDENT_WS_FIELDS = {"account", "loan_account", "draft", "credit_number", "contract",
                   "security_number", "provider_account", "user_account"}
SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
BUILTIN_FORMATS = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%",
    11: "0.00E+00", 14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
    18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yy h:mm",
    37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)",
    40: "#,##0.00;[Red](#,##0.00)", 49: "@",
}


# 单次导入边界超限时停止，不能把截断的数据当成完整的发函资料。
MAX_PART = 96 * 1024 * 1024
MAX_XML_TOTAL = 256 * 1024 * 1024
MAX_ROW = 50000
TAG = "{" + SML + "}"
BASE = {2: "companyName", 3: "consigneeCompany", 4: "serialNumber", 7: "authPayAccount"}
BASE_LABELS = {2: "被审计单位名称", 3: "被函证单位名称", 4: "索引号", 7: "授权支付的银行账户"}
EXTRA_LABELS = {
    "sequence": ("序号",),
    "account": ("银行结算账号",), "amount": ("账户余额", "余额", "金额"),
    "provider": ("资金提供机构名称(即拨入资金的具体机构)",),
    "user_company": ("资金使用机构名称(即向该具体机构拨出资金)",),
}


@dataclass(eq=False)
class JimuInput:
    name: str
    sheets: list
    candidates: list
    suffix: str = ".xlsm"


def _parts(zf):
    seen, size = set(), 0
    for entry in zf.infolist():
        if not entry.filename.endswith((".xml", ".rels")):
            continue
        if entry.filename in seen:
            raise ValueError("XLSM 包含重复 XML 部件")
        seen.add(entry.filename)
        size += entry.file_size
        if entry.file_size > MAX_PART or size > MAX_XML_TOTAL:
            raise ValueError("XLSM 解压后的 XML 超出安全上限，请分册后再预检。")


def _load_sheets(zf):
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    props = wb.find(TAG + "workbookPr")
    epoch1904 = props is not None and props.get("date1904") in ("1", "true")
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    targets = {}
    for rel in rels.findall(f"{{{PKG_REL}}}Relationship"):
        if rel.get("Type") != REL + "/worksheet" or rel.get("TargetMode", "Internal") != "Internal":
            continue
        raw_target = rel.get("Target", "")
        if not raw_target or "\\" in raw_target or ":" in raw_target:
            continue
        if ".." in raw_target.split("/"):
            continue
        base = "" if raw_target.startswith("/") else "xl/"
        target = posixpath.normpath(base + raw_target.lstrip("/"))
        if re.fullmatch(r"xl/worksheets/[^/:\\]+\.xml", target):
            targets[rel.get("Id")] = target
    sheets = {}
    for sheet in wb.findall(f"{TAG}sheets/{TAG}sheet"):
        name = sheet.get("name", "")
        mapped = name == "基本信息" or name in ITEM_SHEETS
        if sheet.get("state", "visible") != "visible":
            if mapped:
                raise ValueError(f"积木式业务页「{name}」被隐藏，请先确认其范围。")
            continue
        rid = sheet.get(f"{{{REL}}}id")
        if rid not in targets or name in sheets:
            raise ValueError("无法安全识别 XLSM 内部工作表关系。")
        sheets[name] = targets[rid]
    if "基本信息" not in sheets:
        raise ValueError("未找到可见的积木式「基本信息」页，不能按固定列导入。")
    return sheets, epoch1904


def _load_shared(zf):
    try:
        data = zf.read("xl/sharedStrings.xml")
    except KeyError:
        return []
    root = ET.fromstring(data)
    out = []
    for si in root.findall(f"{{{SML}}}si"):
        parts = []
        if si.text:
            parts.append(si.text)
        for child in si:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "t":
                parts.append(child.text or "")
            elif tag == "r":
                for node in child:
                    if node.tag.endswith("}t"):
                        parts.append(node.text or "")
        out.append("".join(parts))
    return out


def _load_fmts(zf):
    try:
        root = ET.fromstring(zf.read("xl/styles.xml"))
    except KeyError:
        return []
    custom = {}
    node = root.find(f"{{{SML}}}numFmts")
    if node is not None:
        for fmt in node.findall(f"{{{SML}}}numFmt"):
            custom[int(fmt.get("numFmtId", 0))] = fmt.get("formatCode", "General")
    fmts = []
    node = root.find(f"{{{SML}}}cellXfs")
    if node is not None:
        for xf in node.findall(f"{{{SML}}}xf"):
            fid = int(xf.get("numFmtId", 0))
            fmts.append(custom.get(fid) or BUILTIN_FORMATS.get(fid) or "General")
    return fmts


_DIGIT_RE = re.compile(r"[0#]")
_DATE_FMT_RE = re.compile(r"[ymdhs]", re.I)


def _is_date_fmt(fmt):
    # 去掉 [Red]/[颜色] 与引号文字/转义后，日期格式只剩 y m d h s / : - 空格 ; @ 等
    code = re.sub(r"\[[^\]]*\]", "", fmt or "")
    code = re.sub(r'"[^"]*"|\\.', "", code)
    if _DIGIT_RE.search(code):
        return False
    return bool(_DATE_FMT_RE.search(code))


# 特宽表中几十万个只有样式的 <c .../> 不必建树。仅对标准 Excel 输出走快速路径：
# 保留每个带正文单元格的完整 XML，交给 XML 解析器处理属性顺序、富文本及字符实体。
# 非标准命名空间、注释/CDATA 等回退到普通 XML，不用 dimension 推断有效行数。
_CELL_END = re.compile(rb"</(?:[\w.-]+:)?c\s*>|<!")
_REF = re.compile(r"([A-Z]{1,3})([1-9]\d*)")


def _cells(data):
    if len(data) > 100_000 and b"<worksheet " in data[:1024] and b"\x00" not in data[:200]:
        pieces, previous = [], 0
        for closing in _CELL_END.finditer(data):
            if closing.group() != b"</c>":
                break
            begin = data.rfind(b"<c ", previous, closing.start())
            if begin == -1:
                break
            pieces.append(data[begin:closing.end()])
            previous = closing.end()
        else:
            wrapper = b'<sheetData xmlns="' + SML.encode() + b'">'
            try:
                return ET.fromstring(wrapper + b"".join(pieces) + b"</sheetData>")
            except ET.ParseError:
                pass  # e.g. namespaced attributes declared on the root element
    sheet = ET.fromstring(data)
    sheet_data = sheet.find(TAG + "sheetData")
    if sheet_data is None:
        raise ValueError("无法识别工作表 XML。")
    return sheet_data.iter(TAG + "c")


def _value(cell, source, shared, fmts, epoch1904):
    style = int(cell.get("s", 0))
    if style < 0 or (style and style >= len(fmts)):
        raise ValueError(f"{source} 的样式编号无效")
    fmt = fmts[style] if fmts else "General"
    kind = cell.get("t", "n")
    formula = cell.find(TAG + "f") is not None
    raw = cell.findtext(TAG + "v")
    error = ""
    if kind == "inlineStr":
        value = "".join(el.text or "" for el in cell.iter(TAG + "t"))
    elif not raw:
        value = None
        if formula:
            error = "公式没有保存可读取的结果"
    elif kind == "s":
        index = int(raw)
        if not 0 <= index < len(shared):
            raise ValueError(f"{source} 的共享字符串索引无效")
        value = shared[index]
    elif kind == "e":
        value, error = None, "Excel 单元格有错误"
    elif kind == "b":
        value = raw in ("1", "true")
    elif kind == "str":
        value = raw
    elif kind == "d":
        value = datetime.fromisoformat(raw.replace("Z", "+00:00"))
    elif kind == "n":
        value = int(raw) if re.fullmatch(r"[+-]?\d+", raw) else float(raw)
        if not math.isfinite(value):
            raise ValueError(f"{source} 的数值无效")
        if _is_date_fmt(fmt):
            if not epoch1904 and 60 <= value < 61:
                raise ValueError(f"{source} 包含不存在的 1900-02-29。")
            epoch = datetime(1904, 1, 1) if epoch1904 else datetime(1899, 12, 30 if value >= 61 else 31)
            value = epoch + timedelta(days=value)
    else:
        raise ValueError(f"{source} 的单元格类型未识别")
    return Cell(value, source, fmt, error, formula)


def _read_sheet(zf, part, shared, fmts, epoch1904, source, columns, page=False):
    rows = {}
    for c in _cells(zf.read(part)):
        if not len(c):
            continue
        ref = c.get("r", "")
        match = _REF.fullmatch(ref)
        if not match:
            raise ValueError(f"{source} 无法确定单元格位置。")
        letter, row = match.groups()
        if letter not in columns:
            continue
        r = int(row)
        if page and r > 120:
            continue
        if r > MAX_ROW:
            raise ValueError(f"{source} 有业务数据超出 {MAX_ROW} 行，请分册后再预检。")
        index = ord(letter) - 64
        line = rows.setdefault(r, {})
        if index in line:
            raise ValueError(f"{source}!{ref} 地址重复。")
        line[index] = _value(c, f"{source}!{ref}", shared, fmts, epoch1904)
    return rows


_COMMON_PATTERNS = {
    "firm": r"聘请的?(.+?)正在对本公司",
    "period": r"正在对本公司(.+?)的财务报表进行",
    "purpose": r"的财务报表进行(.+?)，按照",
    "engagement_standard": r"，按照(.+?)的要求",
    "reply_to": r"回函直接寄至(.+?)，地址及联系方式如下",
    "reply_addr": r"回函地址[：:]\s*(.+)",
    "contact": r"联系人[：:]\s*(.+)",
    "phone": r"电话[：:]\s*(.+)",
    "zipcode": r"邮编[：:]\s*(\d+)$",
    "email": r"电子邮箱[：:]\s*([^\s]+)",
    "base_date": r"截至(.+?)（即[“\"]函证基准日",
}


def _common(rows):
    """旧函证页只提供待核坐标，不得带入机构、回函地址、日期或口径。"""
    result = {}
    for row in rows.values():
        for cell in row.values():
            if not isinstance(cell.value, str):
                continue
            value = text_value(cell)
            if not value or not any(marker in value for marker in ("聘请", "正在对本公司", "财务报表", "按照", "寄至",
                                                                 "：", ":", "截至", "期间内注销")):
                continue
            for field, pattern in _COMMON_PATTERNS.items():
                if field in result:
                    continue
                found = re.search(pattern, value)
                if found:
                    result[field] = cell.source
            closed = re.search(r"自(.+?)起至(.+?)期间内注销的银行存款账户", value)
            if closed:
                for field in ("close_start", "close_end"):
                    result[field] = cell.source
    return result


def _check_header(rows, name, header, fields):
    for col, field in fields.items():
        cell = rows.get(header, {}).get(col)
        if name == "基本信息":
            aliases = [BASE_LABELS[col]]
        elif field == "serialNumber":
            aliases = ["索引号", "函证索引"]
        elif name == "其他":
            continue
        else:
            target = "rate" if field == "interestRate" else field
            aliases = [*DETAIL.get(target, ()), *EXTRA_LABELS.get(field, ())]
        if not cell or key(text_value(cell)) not in {key(a) for a in (*aliases, field)}:
            raise ValueError(f"积木式「{name}」{get_column_letter(col)}{header} 表头不符，请核对源表结构。")


def _project(rows, source, header, fields, other=False):
    width = max(fields)
    blank = [Cell(None, "")] * width
    output = [blank] * max(header, max(rows, default=0))
    headings = blank.copy()
    for col, field in fields.items():
        headings[col - 1] = Cell(HEADER_ALIAS.get(field, field), f"{source}!{get_column_letter(col)}{header}")
    output[header - 1] = headings
    for r, row in rows.items():
        if r <= header:
            continue
        line = blank.copy()
        for col, field in fields.items():
            c = row.get(col, Cell(None, f"{source}!{get_column_letter(col)}{r}"))
            if isinstance(c.value, str) and field in IDENT_WS_FIELDS | {"authPayAccount"}:
                c = Cell(re.sub(r"\s+", "", c.value), c.source, c.number_format, c.error, c.formula)
            line[col - 1] = c
        if other:
            parts, errors = [], []
            for col in sorted(row):
                if col == 1:
                    continue
                if row[col].error:
                    errors.append(row[col].error)
                value = text_value(row[col])
                label = text_value(rows[header].get(col))
                if value:
                    parts.append(f"{label}：{value}" if label else value)
            line[1] = Cell("；".join(parts), f"{source}!B{r}:N{r}", error="；".join(errors),
                           formula=any(cell.formula for cell in row.values()))
        output[r - 1] = line
    return output


def read_jimu(src):
    """Preserve physical rows and source columns. Never infer scope, negatives or external numbers."""
    path = Path(src)
    with zipfile.ZipFile(path) as zf:
        _parts(zf)
        sheets, epoch1904 = _load_sheets(zf)
        shared, fmts = _load_shared(zf), _load_fmts(zf)

        def read(name, letters, page=False):
            return _read_sheet(zf, sheets[name], shared, fmts, epoch1904,
                               f"{path.name}::{name}", set(letters), page)

        base = read("基本信息", "BCDG")
        _check_header(base, "基本信息", 1, BASE)
        serials = {text_value(row.get(4)) for r, row in base.items() if r > 1} - {""}
        by_serial = {}
        for name in sheets:
            if not name.isdecimal():
                continue
            page = read(name, "ABCDEFGHIJKLMNOPQRST", page=True)
            # 仅使用与基本信息索引完全相同的函证页，不能把首页地址或日期套给其余函。
            serial = text_value(page.get(4, {}).get(9))
            if not serial or serial not in serials:
                continue
            if serial in by_serial:
                raise ValueError(f"函证页 {name}!I4 索引重复，无法确定回函信息。")
            by_serial[serial] = _common(page)
        candidates = [{"dispatch": row[4].source, "fields": by_serial[text_value(row[4])]}
                      for r, row in base.items() if r > 1 and text_value(row.get(4)) in by_serial]
        output = [("基本信息", _project(base, f"{path.name}::基本信息", 1, BASE))]
        for name, code in ITEM_SHEETS.items():
            if name not in sheets:
                continue
            fields = {1: "serialNumber", **({2: "remark"} if code == "14" else dict(COLUMN_MAP[code]))}
            letters = "ABCDEFGHIJKLMN" if code == "14" else [get_column_letter(i) for i in fields]
            rows = read(name, letters)
            _check_header(rows, name, 2, fields)
            output.append((name, _project(rows, f"{path.name}::{name}", 2, fields, other=code == "14")))
        for name in sheets:
            if name != "基本信息" and name not in ITEM_SHEETS and not name.isdecimal():
                output.append((name, []))  # 报告未处理的可见辅助页，不能把它们当作无业务。
        return JimuInput(path.name, output, candidates)


def convert(src, out_xlsx, out_answers):
    target, answers = Path(out_xlsx), Path(out_answers)
    if (target.suffix.lower() != ".xlsx" or answers.suffix.lower() != ".json" or
            target.resolve() == answers.resolve()):
        raise ValueError("请分别指定新的 .xlsx 和 .json 输出文件。")
    if any(p.exists() or p.is_symlink() for p in (target, answers)):
        raise FileExistsError("转换目标已存在，请另选新文件。")
    jimu = read_jimu(src)
    converted = []
    for name, rows in jimu.sheets:
        if not rows:
            continue
        cols = []
        for row in rows:
            if any(cell.error or cell.formula for cell in row):
                raise ValueError("单独转换不能保留原公式及错误来源，请直接用 run_pipeline.py 预检原表。")
            cols.append([(c.value, c.number_format) for c in row])
        converted.append((name, cols))
    _write_xlsx(target, converted)
    with answers.open("x", encoding="utf-8") as stream:
        json.dump({"project": {}, "letters": {}}, stream, ensure_ascii=False, indent=2)
    return sum(bool(text_value(row[3])) for row in jimu.sheets[0][1][1:]), {}


def _write_xlsx(path, sheets):
    """最小 xlsx 写入器：避免 openpyxl 每 sheet 生成/删除临时 XML（本机沙箱下每次删除 0.2s）。"""
    from xml.sax.saxutils import escape
    fmts = []
    for _, rows in sheets:
        for row in rows:
            for _, fmt in row:
                if fmt and fmt != "General" and fmt not in fmts:
                    fmts.append(fmt)
    fmt_id = {fmt: 164 + i for i, fmt in enumerate(fmts)}
    fmt_style = {fmt: i + 1 for i, fmt in enumerate(fmts)}
    sheet_xml = []
    for _, rows in sheets:
        parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                 '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
                 '<sheetData>']
        for rno, row in enumerate(rows, 1):
            parts.append(f'<row r="{rno}">')
            for cno, (value, fmt) in enumerate(row, 1):
                if value is None or value == "":
                    continue
                ref = f"{get_column_letter(cno)}{rno}"
                style = f' s="{fmt_style[fmt]}"' if fmt and fmt != "General" else ""
                if isinstance(value, bool):
                    parts.append(f'<c r="{ref}"{style} t="b"><v>{1 if value else 0}</v></c>')
                elif isinstance(value, (int, float)):
                    parts.append(f'<c r="{ref}"{style}><v>{value}</v></c>')
                else:
                    parts.append(f'<c r="{ref}"{style} t="inlineStr"><is><t xml:space="preserve">'
                                 f'{escape(str(value))}</t></is></c>')
            parts.append("</row>")
        parts.append("</sheetData></worksheet>")
        sheet_xml.append("".join(parts))

    nf_xml = "".join(f'<numFmt numFmtId="{fmt_id[f]}" formatCode="{escape(f, {chr(34): "&quot;"})}"/>'
                     for f in fmts)
    styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
              + (f'<numFmts count="{len(fmts)}">{nf_xml}</numFmts>' if fmts else "")
              + '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
              '<fills count="2"><fill><patternFill patternType="none"/></fill>'
              '<fill><patternFill patternType="gray125"/></fill></fills>'
              '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
              '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
              f'<cellXfs count="{len(fmts) + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
              + "".join(f'<xf numFmtId="{fmt_id[f]}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
                        for f in fmts)
              + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/>'
              '</cellStyles></styleSheet>')

    wb_sheets = "".join(f'<sheet name="{escape(title)}" sheetId="{i}" r:id="rId{i}"/>'
                        for i, (title, _) in enumerate(sheets, 1))
    workbook = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                f'<sheets>{wb_sheets}</sheets></workbook>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="rId{i}" '
                      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                      f'Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(sheets) + 1))
            + f'<Relationship Id="rId{len(sheets) + 1}" '
              'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
              'Target="styles.xml"/></Relationships>')
    content_types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                     '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                     '<Default Extension="xml" ContentType="application/xml"/>'
                     '<Override PartName="/xl/workbook.xml" '
                     'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                     + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                               'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                               for i in range(1, len(sheets) + 1))
                     + '<Override PartName="/xl/styles.xml" '
                       'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                       '</Types>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" '
                 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
                 'Target="xl/workbook.xml"/></Relationships>')
    with zipfile.ZipFile(path, "x", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", rels)
        z.writestr("xl/styles.xml", styles)
        for i, xml in enumerate(sheet_xml, 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", xml)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True)
    ap.add_argument("--out", required=True, help="输出的标准导入模板 xlsx 路径")
    ap.add_argument("--answers", required=True, help="输出的 answers json 路径")
    args = ap.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    n, common = convert(args.source, args.out, args.answers)
    print(f"转换完成：{n} 份函证 → {args.out}；answers → {args.answers}")
    print("请核对原表，按预检 id 确认编号、函证项目与无交易项目。")


if __name__ == "__main__":
    main()
