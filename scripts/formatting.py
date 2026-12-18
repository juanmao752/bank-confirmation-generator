"""Apply pagination safeguards to the supplied forms, never using row text to infer roles.

Font metrics are only an estimate. A structural check cannot certify Word pagination.
"""

from functools import lru_cache
import os
import sys

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


def _debug(message):
    """诊断输出（仅当 BANKFMT_DEBUG 置位时）。"""
    if os.environ.get("BANKFMT_DEBUG"):
        print(message, file=sys.stderr)

CN_FONT = "仿宋_GB2312"
EN_FONT = "Times New Roman"

TABLE_FONT_SIZE = Pt(10.5)  # 与附式和《银行函证工作操作指引》第二部分（一）3 的原则一致
HEADER_FONT_PT = 10.5        # 表头：保持模板原样的仿宋_GB2312 五号

# 正文区宽度：A4 21cm - 左右边距 3.17cm×2 = 14.65cm
BODY_WIDTH_TWIPS = 8306
# 可打印边距（每边约 0.5cm）：表格可以左右超出正文区，但不能顶到纸边。
# 上限 = 页宽 11906 - 2×283 = 11340 twips（约 20cm），此时 jc=center 保证纸面对称。
PRINTABLE_MARGIN_TWIPS = 283
TABLE_MAX_TWIPS = 11906 - 2 * PRINTABLE_MARGIN_TWIPS
# 单元格单边内边距（twips）。四边齐全写进单元格级 tcMar，缺 top/bottom
# 会让 Word 整块忽略、回退到样式默认 108 twips，白吃宽度导致账号列折行。
CELL_SIDE_TWIPS = 40
CELL_MARGIN_TWIPS = 2 * CELL_SIDE_TWIPS
# 安全余量，避免刚好卡边界被 Word 判为折行
SAFETY_TWIPS = 30
# 表头允许折行数
HEADER_MAX_LINES = 3
# 单列最小宽度
MIN_COL_TWIPS = 320  # 五号汉字 210 + 左右内边距 80 + 余量 30
# 单列最大宽度（放大时防止某列过宽）
MAX_COL_TWIPS = 2600
# 行高 0.7cm（1cm = 567 twips）
ROW_HEIGHT_TWIPS = 397

ACCOUNT_KEYS = ("账号", "帐号", "号码", "编号", "合约号", "借据")
AMOUNT_KEYS = ("余额", "金额", "净额", "份额", "净值")
TYPE_KEYS = ("类型", "方式", "类别", "担保人", "抵押", "质押")
RIGID_KINDS = ("account", "amount")

def form_tables(document, fmt):
    """两份附式的签章表位置不同；项目备注也可能合法地写有“经办人”等字眼。"""
    tables = document.tables
    if len(tables) != 18 or fmt not in (1, 2):
        raise ValueError("Word 附式的表格数量或格式不符")
    start = fmt - 1
    signature = tables[16 if fmt == 1 else 0]
    if "预留签章" not in signature._tbl.xml or "银行盖章" not in tables[-1]._tbl.xml:
        raise ValueError("Word 签章区或银行确认区不符")
    return tables[start:start + 16], signature


def _set_run_font_xml(r, size_pt):
    """只处理填写区，保留模板段落与字号。"""
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:ascii"), EN_FONT)
    rFonts.set(qn("w:hAnsi"), EN_FONT)
    rFonts.set(qn("w:eastAsia"), CN_FONT)
    rFonts.set(qn("w:cs"), EN_FONT)
    rPr.get_or_add_color().set(qn("w:val"), "000000")
    sz = rPr.get_or_add_sz()
    sz.set(qn("w:val"), str(int(round(size_pt * 2))))


def _format_rows(table, *, header=True):
    """表头样式不变；第 14 项无表头；数据行不跨页、最小行高 0.7cm、允许自增。"""
    for tr in table._tbl.tr_lst[int(header):]:
        trPr = tr.get_or_add_trPr()
        for old in trPr.findall(qn("w:cantSplit")):
            trPr.remove(old)
        trPr.insert_element_before(OxmlElement("w:cantSplit"), "w:trHeight", "w:tblHeader", "w:jc")
        height = trPr.get_or_add_trHeight()
        height.set(qn("w:val"), str(ROW_HEIGHT_TWIPS))
        height.set(qn("w:hRule"), "atLeast")
        for tc in tr.tc_lst:
            tc.get_or_add_tcPr().get_or_add_vAlign().set(qn("w:val"), "center")
            for para in tc.findall(qn("w:p")):
                props = para.get_or_add_pPr()
                props.get_or_add_jc().set(qn("w:val"), "center")
                spacing = props.get_or_add_spacing()
                spacing.set(qn("w:line"), "360")
                spacing.set(qn("w:lineRule"), "auto")
                for run in para.findall(qn("w:r")):
                    _set_run_font_xml(run, TABLE_FONT_SIZE.pt)


def _keep_signature_together(table):
    """只加不拆行和与下段同页提示；保留签章区字体、内容、行高及手签留白。"""
    rows = table._tbl.tr_lst
    for i, row in enumerate(rows):
        props = row.get_or_add_trPr()
        if props.find(qn("w:cantSplit")) is None:
            props.insert_element_before(OxmlElement("w:cantSplit"), "w:trHeight", "w:jc")
        if i < len(rows) - 1:
            for para in row.iter(qn("w:p")):
                para.get_or_add_pPr().get_or_add_keepNext().val = True


# ---------- 列宽（字体度量精确计算） ----------

_FONT_CACHE = {}


def _load_font(path, index=0):
    key = (path, index)
    if key not in _FONT_CACHE:
        from fontTools.ttLib import TTCollection, TTFont

        if path.lower().endswith(".ttc"):
            _FONT_CACHE[key] = TTCollection(path).fonts[index]
        else:
            _FONT_CACHE[key] = TTFont(path)
    return _FONT_CACHE[key]


def _font_paths():
    windir = os.environ.get("WINDIR") or os.environ.get("SystemRoot")
    if not windir:
        return None
    fonts = os.path.join(windir, "Fonts")
    return os.path.join(fonts, "simfang.ttf"), os.path.join(fonts, "times.ttf")


@lru_cache(maxsize=1)
def _font_data():
    try:
        paths = _font_paths()
        if not paths:
            return None
        cn_path, en_path = paths
        cn = _load_font(cn_path, 0)
        en = _load_font(en_path, 0)
        return (cn, en, cn["head"].unitsPerEm, en["head"].unitsPerEm,
                      cn.getBestCmap(), en.getBestCmap(), cn["hmtx"], en["hmtx"])
    except (ImportError, OSError, IndexError, KeyError, ValueError):
        return None


@lru_cache(maxsize=4096)
def _glyph_width(ch, size_pt):
    metrics = _font_data()
    if not metrics:
        # 没有 Windows 字库时估算；英文大写不能按半角数字宽度估算。
        units = 0.5 if ch in "0123456789 ,.-" else 1.0 if ord(ch) > 127 or ch in "MW" else 0.75
        return int(round(units * size_pt * 20))
    _, _, cn_upem, en_upem, cn_map, en_map, cn_hmtx, en_hmtx = metrics
    code = ord(ch)
    if code > 0x2E80:
        glyph = cn_map.get(code)
        width_pt = (cn_hmtx[glyph][0] / cn_upem * size_pt) if glyph else size_pt
    else:
        glyph = en_map.get(code)
        width_pt = (en_hmtx[glyph][0] / en_upem * size_pt) if glyph else size_pt * 0.5
    value = int(round(width_pt * 20))
    return value


@lru_cache(maxsize=4096)
def char_widths_twips(text, size_pt=10.5):
    return tuple(_glyph_width(ch, size_pt) for ch in text)


def _header_texts(table):
    try:
        return [cell.text.replace("\n", "").replace(" ", "") for cell in table.rows[0].cells]
    except Exception:
        return []


def _col_kind(header):
    if any(key in header for key in ACCOUNT_KEYS):
        return "account"
    if any(key in header for key in AMOUNT_KEYS):
        return "amount"
    if "名称" in header or "户名" in header:
        return "name"
    if any(key in header for key in TYPE_KEYS):
        return "type"
    if "日期" in header or "到期" in header:
        return "date"
    if "序号" in header:
        return "seq"
    return "normal"


def _header_line_count(header_par, original_width):
    """表头在**模板原宽**下折成几行（仅供估算）。

    官方模板的长表头本来就折很多行（「是否属于资金归集（资金池或其他资金
    管理）」在 755 twips 里折 11 行）。把它作为压缩上限：压缩后的宽度不得让
    表头折行数超过这个值，否则表头会变高，「整表最窄」反而变成「整表最高」。

    必须与 :func:`_line_count` 用**同一套逐字符贪心**口径。早期版本用
    「最宽段落 ÷ 可用宽」向上取整，有两个坑：
    ① 只取最宽段落，丢掉表头里的硬换行段（「截至…余额\\n（拨出填列…）」）；
    ② 取整近似会低估行数（tbl16 c6 真值 4 行被算成 2 行）。
    二者叠加会把表头所需宽度从 1790 虚高到 3470，把整张附表撑出正文宽。
    """
    if int(original_width) <= 0 or not header_par:
        return 0
    return _line_count(header_par, original_width)


def _paragraph_widths(cell, size_pt):
    """一个单元格内**逐段落**的字符宽度列表（twips）。

    表头里有硬换行（「银行\\n账号」）是两段，各占一行，必须分开算，
    不能合并成一串——否则会低估表头所需高度。
    """
    paragraphs = []
    for paragraph in cell.paragraphs:
        paragraphs.append(char_widths_twips(paragraph.text.strip(), size_pt))
    return paragraphs or [[]]


def _paragraph_widths_tc(tc, size_pt):
    """同 :func:`_paragraph_widths`，直接走 XML 避开 python-docx 对象包装。"""
    paragraphs = []
    for p in tc.findall(qn("w:p")):
        text = "".join(node.text or "" if node.tag == qn("w:t") else "\n"
                       for node in p.iter(qn("w:t"), qn("w:br"), qn("w:cr")))
        paragraphs.extend(char_widths_twips(line.strip(), size_pt) for line in text.split("\n"))
    return paragraphs or [[]]


def _line_count(par_chars, col_width):
    """给定列宽，按字符贪心折行后的**总行数**（不替代 Word 检查）。
    """
    avail = int(col_width) - CELL_MARGIN_TWIPS - SAFETY_TWIPS
    if avail <= 0:
        return 10 ** 6
    lines = 0
    for chars in par_chars:
        if not chars:
            lines += 1                       # 空段落也占一行
            continue
        lines += 1
        used = 0
        for width in chars:
            if width > avail:
                return 10 ** 6
            if used + width > avail and used > 0:
                lines += 1
                used = width
            else:
                used += width
    return lines


def _min_width_for_lines(par_chars, max_lines):
    return _cached_width(tuple(tuple(p) for p in par_chars), max_lines)


@lru_cache(maxsize=8192)
def _cached_width(par_chars, max_lines):
    """二分求：使总行数不超过 ``max_lines`` 的最小列宽（twips）。

    每个段落至少占一行（含硬换行与空段落），所以有效行数下限是
    ``max(max_lines, 段数)``——表头「银行\\n账号」是两段，永远压不成一行。
    结果按「段落字符宽度元组 + 行数」缓存：同一列几百行重复值（0.00 / 否 /
    CNY / 日期）只算一次。
    """
    usable = max(max_lines, len(par_chars))
    lo, hi = MIN_COL_TWIPS, 10 ** 6
    while lo < hi:
        mid = (lo + hi) // 2
        if _line_count(par_chars, mid) <= usable:
            hi = mid
        else:
            lo = mid + 1
    return lo


def adjust_table_layout(table, max_width=TABLE_MAX_TWIPS, body_width=BODY_WIDTH_TWIPS, preserve_blank=False):
    """列宽分配：刚性列单行，其余列让位，整体行高最小。

    算法：
    1. 逐列算「表头所需宽度」——不得超过模板原宽下的表头折行数（防止表头变高）；
    2. 逐列算「数据所需宽度」——给定单元格允许的最大行数 L；
    3. 从小到大试 L（1、2、3…），取第一个使整表总宽装得进 ``max_width`` 的 L。
       L 越小行高越低，所以第一个可行值就是「行高最小」的解；
    4. 刚性列（账号、余额）永远取 L=1，其它列可以折行让位。

    ``max_width`` 是「页宽 − 2×可打印边距」，可以超过正文宽（表格左右伸进
    页边距），但不能顶到纸边；``jc=center`` 保证纸面对称。
    """
    ncols = len(table.columns)
    if ncols <= 1:
        return
    headers = _header_texts(table)
    if len(headers) != ncols:
        raise ValueError("Word 表头与列宽不一致")

    # 先快照模板原列宽：后面会改写 tblGrid，届时读不到原值。
    original_widths = []
    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for node in grid.findall(qn("w:gridCol")):
            original_widths.append(int(node.get(qn("w:w")) or 0))
    if len(original_widths) != ncols:
        original_widths = [0] * ncols

    # 直接操作 XML：单元格无合并时 tr.tc_lst 与 grid 列一一对应，
    # 避开 python-docx 的 cells 重建（195 行×11 列的表里是主要耗时点）。
    trs = table._tbl.tr_lst
    tcs_rows = [tr.tc_lst for tr in trs]
    simple = len(tcs_rows) == len(table.rows) and all(len(tcs) == ncols for tcs in tcs_rows)
    if simple:
        for tcs in tcs_rows:
            for tc in tcs:
                tcPr = tc.tcPr
                if tcPr is not None and (tcPr.find(qn("w:gridSpan")) is not None
                                         or tcPr.find(qn("w:vMerge")) is not None):
                    simple = False
                    break
            if not simple:
                break
    row_cells = None if simple else [row.cells for row in table.rows]

    header_needs, data_chars, kinds = [], [], []
    for col in range(ncols):
        if simple:
            header_par = _paragraph_widths_tc(tcs_rows[0][col], HEADER_FONT_PT)
        else:
            header_par = _paragraph_widths(row_cells[0][col], HEADER_FONT_PT)
        # 表头不得比模板原宽下折得更多行（同一套逐字符口径）。
        template_lines = _header_line_count(header_par, original_widths[col]) or HEADER_MAX_LINES
        header_needs.append(max(MIN_COL_TWIPS, _min_width_for_lines(header_par, template_lines)))

        column = []
        if simple:
            for tcs in tcs_rows[1:]:
                column.append(_paragraph_widths_tc(tcs[col], TABLE_FONT_SIZE.pt))
        else:
            for cells in row_cells[1:]:
                if col < len(cells):
                    column.append(_paragraph_widths(cells[col], TABLE_FONT_SIZE.pt))
        if preserve_blank and not any(any(p) for p in column):
            # 格式二为银行手填的列至少保留原始宽度。
            header_needs[-1] = max(header_needs[-1], original_widths[col])
        data_chars.append(column)
        kinds.append(_col_kind(headers[col]))

    def width_at(col, lines):
        # 刚性列：内容单行是硬约束。其余列按允许行数取最小宽。
        need = header_needs[col]
        for par in data_chars[col]:
            need = max(need, _min_width_for_lines(par, lines))
        return max(MIN_COL_TWIPS, need)

    # 找最小的 L 使整表装得进上限；L 越小行高越低。
    widths = None
    chosen_lines = None
    for lines in (1, 2, 3, 4, 5, 6, 8, 10, 12):
        trial = [
            width_at(col, 1) if kinds[col] in RIGID_KINDS else width_at(col, lines)
            for col in range(ncols)
        ]
        if os.environ.get("BANKFMT_DEBUG"):
            _debug(f"  L={lines} sum={sum(trial)} <= {max_width}? {sum(trial) <= max_width}"
                   f"  trial={trial}")
        if sum(trial) <= max_width:
            widths = trial
            chosen_lines = lines
            break
    if widths is None:
        # 不能偷偷把账号/金额改成 12 行，也不能生成超出纸面的表格。
        raise ValueError("表格无法在可打印范围内保留账号和金额单行，请人工复核列宽和字段长度")
    if os.environ.get("BANKFMT_DEBUG"):
        _debug(f"chosen L={chosen_lines} ncols={ncols} headers={headers}"
               f" kinds={kinds} hdr_needs={header_needs}")

    # 目标总宽：装得进正文宽就压回正文宽（不无谓伸进页边距），否则取自身宽度。
    floor_sum = sum(widths)
    target = min(max(floor_sum, body_width), max_width)

    if sum(widths) < target:
        scale = target / sum(widths)
        capped = [max(w, min(int(w * scale), MAX_COL_TWIPS)) for w in widths]
        diff = target - sum(capped)
        flex = [i for i in range(ncols) if capped[i] < MAX_COL_TWIPS]
        if diff > 0 and flex:
            share = diff // len(flex)
            for i in flex:
                capped[i] = min(MAX_COL_TWIPS, capped[i] + share)
        widths = capped

    table_w = sum(widths)
    # 表格比正文宽时用负缩进把左边界左移，配合 jc=center 使纸面左右对称外伸。
    # 缩进上限 = 页面左边距 − 可打印边距，保证左侧仍留可打印边距。
    indent = 0
    if table_w > body_width and body_width > 0:
        margin_left = (11906 - body_width) // 2      # 页面左边距
        indent = -int((table_w - body_width) / 2)
        indent = max(indent, -(margin_left - PRINTABLE_MARGIN_TWIPS))

    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)

    # 格式一 6b 原为浮动表，附着点临近页底会侵入页脚，改为随正文流动。
    for floating in tblPr.findall(qn("w:tblpPr")):
        tblPr.remove(floating)
    order = [
        "w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual",
        "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW",
        "w:jc", "w:tblCellSpacing", "w:tblInd", "w:tblBorders",
        "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
        "w:tblCaption", "w:tblDescription",
    ]

    def put(tag, attrs):
        """Insert in schema order; Word silently ignores out-of-order children."""
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)
        element = OxmlElement(tag)
        for key, value in attrs.items():
            element.set(qn(key), value)
        position = order.index(tag)
        tblPr.insert_element_before(element, *order[position + 1:])
        return element

    put("w:tblW", {"w:type": "dxa", "w:w": str(table_w)})
    put("w:jc", {"w:val": "center"})
    put("w:tblInd", {"w:type": "dxa", "w:w": str(indent)})
    put("w:tblLayout", {"w:type": "fixed"})

    # 单元格内边距必须写在**每个单元格**的 tcMar 上。
    # 左右各 40 twips，上下为 0；按实际字体另做 Word 复核，不认定临界宽度跨平台通用。
    for old in tblPr.findall(qn("w:tblCellMar")):
        tblPr.remove(old)

    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for index, column in enumerate(grid.findall(qn("w:gridCol"))):
            if index < ncols:
                column.set(qn("w:w"), str(widths[index]))

    if simple:
        cell_iter = ((tc, tc.get_or_add_tcPr()) for tcs in tcs_rows for tc in tcs)
    else:
        cell_iter = ((cell._tc, cell._tc.get_or_add_tcPr()) for cells in row_cells for cell in cells)
    for index, (tc, tcPr) in enumerate(cell_iter):
        col = index % ncols
        tcW = tcPr.find(qn("w:tcW"))
        if tcW is None:
            tcW = OxmlElement("w:tcW")
            tcPr.insert(0, tcW)
        tcW.set(qn("w:type"), "dxa")
        tcW.set(qn("w:w"), str(widths[col]))

        for old in tcPr.findall(qn("w:tcMar")):
            tcPr.remove(old)
        margins = OxmlElement("w:tcMar")
        for side in ("top", "left", "bottom", "right"):
            element = OxmlElement(f"w:{side}")
            element.set(qn("w:w"), "0" if side in ("top", "bottom") else str(CELL_SIDE_TWIPS))
            element.set(qn("w:type"), "dxa")
            margins.append(element)
        # tcMar 在 tcPr 里的 schema 位置：shd/noWrap 之后、vAlign 之前。
        tcPr.insert_element_before(
            margins, "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")


# ---------- 分页符 ----------

def remove_inner_page_breaks(document):
    """Drop the page breaks the official template puts between items 1—14.

    Items 1—14 should run continuously. The break before item 1 and the ones
    after item 14 stay.
    """
    paragraphs = document.paragraphs
    start = end = None
    for index, paragraph in enumerate(paragraphs):
        text = paragraph.text.strip()
        if start is None and text.startswith("1.") and "银行存款" in text:
            start = index
        elif text.startswith("14.") and "其他" in text:
            end = index
            break
    if start is None or end is None or end <= start:
        return 0

    removed = 0
    empty = []
    for paragraph in paragraphs[start + 1:end + 1]:
        element = paragraph._element
        has_break = False
        for br in element.findall(".//" + qn("w:br")):
            if br.get(qn("w:type")) == "page":
                br.getparent().remove(br)
                has_break = True
                removed += 1
        pPr = element.find(qn("w:pPr"))
        if pPr is not None:
            break_before = pPr.find(qn("w:pageBreakBefore"))
            if break_before is not None:
                pPr.remove(break_before)
                has_break = True
                removed += 1
        # A paragraph that held nothing but a page break leaves a blank line.
        if has_break and not paragraph.text.strip():
            empty.append(element)

    for element in empty:
        element.getparent().remove(element)
    return removed


def _find_paragraph(document, predicate):
    for paragraph in document.paragraphs:
        if predicate(paragraph.text.strip()):
            return paragraph
    return None


def break_before_annex(document):
    """附表与「14.其他」之间只隔一个空行，**不分页**。

    项目组要求：附表紧跟第 14 项，留一个回车的距离即可，不要把附表推到新页。
    幂等：重复调用不会叠加空行，也不会残留分页符。
    """
    target = _find_paragraph(
        document,
        lambda text: text.startswith("附表") and "资金归集" in text,
    )
    if target is None:
        return False
    _clear_page_break(target)
    _ensure_blank_before(target)
    return True


def _clear_page_break(paragraph):
    """去掉段落上的 pageBreakBefore 与分页 br。"""
    _clear_page_break_in_element(paragraph._element)


def _clear_page_break_in_element(element):
    pPr = element.find(qn("w:pPr"))
    if pPr is not None:
        for node in pPr.findall(qn("w:pageBreakBefore")):
            pPr.remove(node)
    for br in element.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            br.getparent().remove(br)


def _ensure_blank_before(paragraph):
    """保证目标段落前面有一个空段落（「一个回车的距离」）。"""
    previous = paragraph._element.getprevious()
    if previous is None:
        return
    if previous.tag == qn("w:p"):
        _ensure_blank_before_table(previous)
    else:
        previous.addnext(OxmlElement("w:p"))


def _ensure_blank_before_table(previous_paragraph):
    """空段落必须是**真正空白**的，否则补一个。"""
    text = "".join(node.text or "" for node in previous_paragraph.iter(qn("w:t")))
    if not text.strip():
        _clear_page_break_in_element(previous_paragraph)
    else:
        holder = OxmlElement("w:p")
        previous_paragraph.addnext(holder)


def shrink_trailing_empty_paragraph(document):
    """Collapse the last empty paragraph so it does not spill onto a blank page.

    Word requires a paragraph after the final table, before sectPr. When the
    reply block fills the page that paragraph starts a new page of its own.
    """
    body = document.element.body
    last_p = None
    for element in reversed(list(body.iterchildren())):
        if element.tag == qn("w:sectPr"):
            continue
        if element.tag == qn("w:p"):
            last_p = element
        break
    if last_p is None:
        return False
    if "".join(node.text or "" for node in last_p.iter(qn("w:t"))).strip():
        return False

    pPr = last_p.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        last_p.insert(0, pPr)
    for old in pPr.findall(qn("w:spacing")):
        pPr.remove(old)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "20")
    spacing.set(qn("w:lineRule"), "exact")
    pPr.append(spacing)
    for tag in ("w:rPr",):
        for old in pPr.findall(qn(tag)):
            pPr.remove(old)
    size = OxmlElement("w:rPr")
    half_points = OxmlElement("w:sz")
    half_points.set(qn("w:val"), "2")
    size.append(half_points)
    pPr.append(size)
    return True


def _bank_section_break(document):
    """Use a heading break instead of an empty paragraph carrying a hard break.

    The latter can spill onto its own empty page after a full signature table.
    """
    heading = _find_paragraph(document, lambda text: text == "以下由被询证银行填列")
    if heading is None:
        raise ValueError("银行填列区标题缺失")
    p = heading._p
    prev = p.getprevious()
    if prev is None or prev.tag != qn("w:p") or not any(
            b.get(qn("w:type")) == "page" for b in prev.iter(qn("w:br"))):
        return
    while prev is not None and prev.tag == qn("w:p"):
        if "".join(t.text or "" for t in prev.iter(qn("w:t"))).strip():
            break
        prev.getparent().remove(prev)
        prev = p.getprevious()
    heading.paragraph_format.page_break_before = True


def apply(document, fmt=1, blank_before_annex=True, blank_before_signature=True):
    """保留原有的分区分页符。仅格式一在附表和签章间留一空行。"""
    tables, signature = form_tables(document, fmt)
    removed = remove_inner_page_breaks(document)
    if blank_before_annex:
        break_before_annex(document)
    if fmt == 1 and blank_before_signature:
        prev = signature._tbl.getprevious()
        if prev is not None and prev.tag == qn("w:p"):
            _ensure_blank_before_table(prev)
        else:
            signature._tbl.addprevious(OxmlElement("w:p"))
    _keep_signature_together(signature)
    _bank_section_break(document)
    for i, table in enumerate(tables):
        _format_rows(table, header=i != 14)  # 6a/6b 占两表，第 14 项为零基序号 14。
        adjust_table_layout(table, preserve_blank=fmt == 2)
    if fmt == 1:
        # 末行签章区末尾有两个纯空段。仅收紧最后一个，防止空框单独溢出一页。
        # 不删除段落、不动银行文字、行高和签字位。
        tail = document.tables[-1].rows[-1].cells[-1].paragraphs
        if len(tail) >= 2 and not any(p.text.strip() for p in tail[-2:]):
            tail[-1].paragraph_format.line_spacing = Pt(1)
    shrink_trailing_empty_paragraph(document)
    return {"inner_breaks_removed": removed}
