"""Fill the editable Word forms from a letter that passed preflight."""

from copy import deepcopy
from io import BytesIO
from pathlib import Path
import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

import formatting
from schema import AUDIT_PURPOSES, ITEMS, FORMAT2_IDENTIFIERS

TEMPLATES = Path(__file__).resolve().parents[1] / "templates"
ITEM_IDS = ("1", "2", "3", "4", "5", "6a", "6b", "7", "8", "9", "10", "11", "12", "13", "14", "annex")
SLOT = re.compile(r"\{\{([a-z_]+)\}\}")
REQUIRED_META = (
    "number", "bank", "company", "firm", "period", "reply_to", "reply_addr", "contact",
    "phone", "zipcode", "email", "base_date", "purpose",
)


def _zip_strict(left, right):
    left_seq = list(left)
    right_seq = list(right)
    if len(left_seq) != len(right_seq):
        raise ValueError("序列长度不一致")
    return zip(left_seq, right_seq)


def _write_cell(cell, value):
    """Write to the prototype run, preserving paragraph mark style and leading zeros."""
    tc = cell._tc
    p = tc.find(qn("w:p"))
    if p is None:
        p = OxmlElement("w:p")
        tc.append(p)
    runs = p.findall(qn("w:r"))
    run = runs[0] if runs else None
    if run is None:
        run = OxmlElement("w:r")
        pPr = p.find(qn("w:pPr"))
        mark_style = pPr.find(qn("w:rPr")) if pPr is not None else None
        if mark_style is not None:
            run.append(deepcopy(mark_style))
        p.append(run)
    else:
        if run.find(qn("w:rPr")) is None:
            pPr = p.find(qn("w:pPr"))
            mark_style = pPr.find(qn("w:rPr")) if pPr is not None else None
            if mark_style is not None:
                run.insert(0, deepcopy(mark_style))
    for child in list(run):
        if child.tag != qn("w:rPr"):
            run.remove(child)
    text = "" if value is None else str(value)
    if text:
        parts = text.replace("\r\n", "\n").replace("\r", "\n").replace("\t", "\n").split("\n")
        for i, part in enumerate(parts):
            if i:
                run.append(OxmlElement("w:br"))
            if part:
                t = OxmlElement("w:t")
                if part != part.strip() or "  " in part:
                    t.set(qn("xml:space"), "preserve")
                t.text = part
                run.append(t)


def _strike_cell(cell):
    properties = cell._tc.get_or_add_tcPr()
    borders = properties.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        properties.insert_element_before(borders, "w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:vAlign")
    diagonal = OxmlElement("w:tr2bl")
    diagonal.set(qn("w:val"), "single")
    diagonal.set(qn("w:sz"), "6")
    diagonal.set(qn("w:color"), "000000")
    borders.append(diagonal)


def _fill_table(table, item_id, item, format_no):
    status, rows = item["status"], item["rows"]
    valid_statuses = {"included", "none", "excluded"}
    if (status not in valid_statuses or (rows and status != "included")
            or (format_no == 1 and status == "included" and not rows)):
        raise ValueError(f"第 {item_id} 项的函证状态与明细不一致")
    if format_no == 1 and item_id == "14" and (status == "none" or any(
            not row or str(row[0] or "").strip() in ("", "无") for row in rows)):
        raise ValueError("格式一第 14 项须写明具体事项，不能笼统填无")
    row_index = 0 if item_id == "14" else 1
    prototype = table.rows[row_index]
    column_count = len(prototype.cells)

    if status == "included" and any(len(row) != column_count for row in rows):
        raise ValueError(f"第 {item_id} 项每行须按官方版式提供 {column_count} 列")

    if format_no == 1 and any(value is None or not str(value).strip()
                              for row in rows for value in row):
        raise ValueError(f"格式一第 {item_id} 项有未确认的空栏")
    if format_no == 2:
        # Reject a mismatched format-one report even if its table dimensions fit.
        identifier = FORMAT2_IDENTIFIERS.get(item_id)
        fields = ITEMS[item_id][1]
        if any(field != identifier and value not in ("", None)
               for row in rows for field, value in _zip_strict(fields, row)):
            raise ValueError(f"格式二第 {item_id} 项的银行填写栏不得预填")
    for _ in range(len(rows) - 1):
        table._tbl.append(deepcopy(prototype._tr))

    if status == "included" and rows:
        for row, values in _zip_strict(table.rows[row_index:], rows):
            for cell, value in _zip_strict(row.cells, values):
                _write_cell(cell, "" if value is None else str(value))
    elif status == "none" and format_no == 1:
        # 仅格式一、范围内且已明确确认无的栏目写“无”。附表首列序号留空。
        for index, cell in enumerate(prototype.cells):
            if item_id == "annex" and index == 0:
                continue
            _write_cell(cell, "无")
    elif status == "excluded":
        for cell in prototype.cells:
            _strike_cell(cell)

    # 排除项下面那句「除上述列示的……外，本公司并无……」属于被函证信息本身，
    # 排除时整句不成立，删掉。
    if status == "excluded":
        successor = table._tbl.getnext()
        if format_no == 1 and successor is not None and successor.tag == qn("w:p"):
            prose = "".join(text.text or "" for text in successor.iter(qn("w:t")))
            if prose.startswith("除上述列示"):
                successor.getparent().remove(successor)


def _fill_slots(document, meta, closed_status):
    values = dict(meta)
    standard = meta.get("engagement_standard") or meta.get("standard")
    if not standard:
        audit = meta["purpose"] in AUDIT_PURPOSES
        if not audit or any(marker in meta["firm"] for marker in ("证券", "券商")):
            raise ValueError("请先确认本项目函证依据，不自动套用审计准则或保荐依据")
        standard = "中国注册会计师审计准则"
    values["engagement_standard"] = standard

    close_start, close_end = (meta.get(key) for key in ("close_start", "close_end"))
    if close_start and close_end:
        values["closed_heading"] = f"3.自{close_start}起至{close_end}期间内注销的银行存款账户"
    elif closed_status == "excluded":
        values["closed_heading"] = "3.注销的银行存款账户"
    else:
        raise ValueError("第 3 项需要销户查询的起始日和截止日")

    values["stamp_date"] = meta.get("signing_date") or "年    月    日"
    acceptance_info = meta.get("acceptance_info")
    values["acceptance_line"] = f"补充其他受理信息（如适用）：{acceptance_info}" if acceptance_info else ""
    for field in ("handler", "handler_role", "handler_phone"):
        values[field] = meta.get(field) or "          "

    for paragraph in list(document.element.body.iter(qn("w:p"))):
        combined = "".join(node.text or "" for node in paragraph.iter(qn("w:t")))
        if (combined == "{{acceptance_line}}" and not acceptance_info) or (
            "{{debit_account}}" in combined and not meta.get("debit_account")
        ):
            paragraph.getparent().remove(paragraph)
            continue
        for node in paragraph.iter(qn("w:t")):
            if node.text:
                node.text = SLOT.sub(lambda match: str(values[match[1]]), node.text)


def render_letter(letter, format_no, output_path, *, demo=False):
    """Write a format-one or format-two letter without modifying its template.

    Preflight supplies every item's disposition and its table-ordered cells.
    For format two, only the scope-identification values are passed in rows.
    """
    if format_no not in (1, 2):
        raise ValueError("函证格式必须为 1 或 2")
    if letter.get("status", "可生成") != "可生成" or letter.get("issues"):
        raise ValueError("仅允许生成预检已通过的函件")
    meta, items = letter["meta"], letter["items"]
    absent = [field for field in REQUIRED_META if not meta.get(field)]
    if absent:
        raise ValueError("缺少函证共用字段 " + ", ".join(absent))
    if set(items) != set(ITEM_IDS):
        raise ValueError("须确认第 1–14 项及附表的函证范围")

    template = TEMPLATES / f"银行询证函（格式{'一' if format_no == 1 else '二'}）.docx"
    document = Document(template)
    if len(document.tables) != 18:
        raise ValueError("Word 模板表格结构与官方附式不一致")
    # Resolve form placeholders before inserting external text into the tables.
    _fill_slots(document, meta, items["3"]["status"])
    first_item = 0 if format_no == 1 else 1
    required_tables = document.tables[first_item:first_item + len(ITEM_IDS)]
    for item_id, table in _zip_strict(ITEM_IDS, required_tables):
        _fill_table(table, item_id, items[item_id], format_no)

    if demo:
        caption = document.paragraphs[0].insert_paragraph_before("虚构样稿  仅供复核")
        caption.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        caption.paragraph_format.space_after = Pt(3)
        caption.runs[0].font.size = Pt(10.5)
        caption.runs[0].font.color.rgb = RGBColor.from_string("000000")

    formatting.apply(document, format_no)

    destination = Path(output_path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    buffer = BytesIO()
    document.save(buffer)
    with destination.open("xb") as stream:
        stream.write(buffer.getbuffer())
    return destination
