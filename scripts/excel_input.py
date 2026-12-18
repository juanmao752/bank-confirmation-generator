"""Read visible workbook data and propose column mappings with source locations."""

from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Optional
import re
import zipfile

from schema import DETAIL, META, META_LABELS, ITEMS, item_id, key


def get_column_letter(index):
    # The in-memory XLSM adapter does not need to load the full XLSX library.
    if index < 1:
        raise ValueError("列号必须从 1 开始")
    letters = ""
    while index:
        index, digit = divmod(index - 1, 26)
        letters = chr(65 + digit) + letters
    return letters


@dataclass(frozen=True)
class Cell:
    value: object
    source: str
    number_format: str = ""
    error: str = ""
    formula: bool = False
    defaulted: bool = False


class SourceRow(dict):
    """Nonempty parsed values plus evidence for genuine mapped source blanks."""

    def __init__(self, values=(), blank_cells=None, confirmed_fields=()):
        super().__init__(values)
        self.blank_cells = dict(blank_cells or {})
        self.confirmed_fields = set(confirmed_fields)


@dataclass
class Table:
    path: Path
    sheet: str
    header: int
    columns: dict
    unmapped: list
    duplicates: list
    rows: list
    skipped_rows: list
    kind: str
    item: Optional[str]

    @property
    def name(self):
        return f"{self.path.name}::{self.sheet}"


def _expanded(rows, ranges):
    for low_row, high_row, low_col, high_col in ranges:
        anchor = rows[low_row][low_col]
        if anchor.value is None and not anchor.error:
            continue
        for row in range(low_row, high_row):
            for col in range(low_col, high_col):
                rows[row][col] = anchor
    return rows


def _has_formulas(path):
    """只有工作簿里确实存在公式时，才需要再读一遍 data_only=False 的定义簿。"""
    try:
        with zipfile.ZipFile(path) as archive:
            for name in archive.namelist():
                if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                    xml = archive.read(name)
                    # Include namespaced formulas (<x:f>), not just the usual <f>.
                    if b"\x00" in xml[:100] or re.search(rb"<(?:[\w.-]+:)?f[\s/>]", xml):
                        return True
    except Exception:
        return True
    return False


def _xlsx(path):
    from openpyxl import load_workbook

    data = load_workbook(path, data_only=True, keep_links=False)
    definitions = load_workbook(path, data_only=False, keep_links=False) if _has_formulas(path) else None
    try:
        for sheet in data.worksheets:
            if sheet.sheet_state != "visible":
                continue
            definitions_sheet = definitions[sheet.title] if definitions is not None else None
            rows = []
            for line in sheet.iter_rows():
                cells = []
                for cell in line:
                    value = cell.value
                    error = ""
                    if cell.data_type == "e":
                        error = "Excel 单元格有错误"
                    formula = definitions_sheet is not None and definitions_sheet[cell.coordinate].data_type == "f"
                    if value is None and formula:
                        error = "公式没有保存可读取的结果"
                    elif value is None and cell.data_type in {"s", "str", "inlineStr"}:
                        value = ""  # An explicitly typed empty string is not a source blank.
                    cells.append(Cell(value, f"{path.name}::{sheet.title}!{cell.coordinate}", cell.number_format,
                                      error, formula))
                rows.append(cells)
            ranges = [(m.min_row - 1, m.max_row, m.min_col - 1, m.max_col) for m in sheet.merged_cells.ranges]
            yield sheet.title, _expanded(rows, ranges)
    finally:
        data.close()
        if definitions is not None:
            definitions.close()


def _xls(path):
    import xlrd

    book = None
    try:
        book = xlrd.open_workbook(str(path), formatting_info=True, on_demand=True)
        for sheet in book.sheets():
            if sheet.visibility:
                continue
            rows = []
            for ri in range(sheet.nrows):
                cells = []
                for ci in range(sheet.ncols):
                    cell = sheet.cell(ri, ci)
                    value = cell.value
                    style = book.xf_list[cell.xf_index].format_key if cell.xf_index is not None else None
                    fmt = book.format_map[style].format_str if style in book.format_map else ""
                    error = ""
                    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        value = None
                    elif cell.ctype == xlrd.XL_CELL_DATE:
                        value = xlrd.xldate_as_datetime(value, book.datemode)
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        error = "Excel 单元格有错误"
                    cells.append(Cell(value, f"{path.name}::{sheet.name}!{get_column_letter(ci + 1)}{ri + 1}", fmt, error))
                rows.append(cells)
            yield sheet.name, _expanded(rows, sheet.merged_cells)
    except xlrd.XLRDError as exc:
        raise ValueError(f"{path.name} 无法作为 .xls 读取（可能已损坏、受密码保护或并非有效 .xls 文件）：{exc}") from exc
    finally:
        if book is not None:
            book.release_resources()


def visible_sheets(path):
    if hasattr(path, "sheets"):
        return iter(path.sheets)
    path = Path(path)
    if path.suffix.lower() == ".xlsx":
        return _xlsx(path)
    if path.suffix.lower() == ".xls":
        return _xls(path)
    raise ValueError(f"{path.name} 需要 .xls 或 .xlsx 文件")


META_ALIASES = {key(alias): field for field, aliases in META.items() for alias in (field, *aliases)}
DETAIL_ALIASES = {key(alias): field for field, aliases in DETAIL.items() for alias in (field, *aliases)}
PROJECT_ALIASES = {**META_ALIASES, **{key(label): field for field, label in META_LABELS.items()}}
MAPPING_FIELDS = set(META) | set(DETAIL) | {"fx_amount", "sequence"}


def text_value(cell):
    if not cell or cell.value is None:
        return ""
    value = cell.value
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return str(value).strip()


def _match(cell, item):
    name = key(cell.value)
    # key() collapses underscores and case. Resolve both historical collisions
    # without depending on insertion order in the alias dictionary.
    if name == "enddate":
        return "term_end" if item in ("4", "5") else "end_date"
    if name == "rate":
        return "fx_rate" if item == "11" else "rate"
    if item in ("4", "5") and name == "startdate":
        return "term_start"
    if item in ("6a", "6b") and name == "endingdate":
        return "maturity"
    if item == "annex" and name in ("sequence", "序号"):
        return "sequence"
    if name == "buysellmoney":
        return "fx_amount"
    return META_ALIASES.get(name) or DETAIL_ALIASES.get(name)


def _clean_description(row):
    if any(cell.error for cell in row):
        return False
    values = [text_value(c) for c in row if text_value(c)]
    if not values:
        return True
    hints = sum(bool(re.match(r"^\s*(必填|选填|非必填|可选|请填写|填写说明)", v)) for v in values)
    first = key(values[0])
    return hints * 2 >= len(values) or first in {"合计", "总计", "小计", "说明", "填表说明"}


def _header_fields(line, item, parent=None, description=None):
    keys, conflicts = {}, {}
    for ci, cell in enumerate(line):
        field = _match(cell, item)
        if field in ("candidate_start", "candidate_end") and description and ci < len(description):
            described_as = META_ALIASES.get(key(description[ci].value))
            if described_as in ("base_date", "close_start", "close_end"):
                field = described_as
        if parent and ci < len(parent) and text_value(cell):
            group, leaf = key(parent[ci].value), key(cell.value)
            parent_unit, leaf_unit = _money_unit(group), _money_unit(leaf)
            amount_labels = {"amount", "ambiguous_amount", "cny_amount", "local_amount"}
            group_field = _match(parent[ci], item)
            if field in amount_labels or (field is None and group_field in amount_labels and leaf_unit):
                # A two-level head can read “原币 / 余额” or “账面余额 / 原币”.
                # “本位币” alone does not identify RMB.
                context = [code for code in (parent_unit, leaf_unit) if code]
                if len(set(context)) > 1:
                    conflicts[ci] = (parent[ci].source, cell.source)
                elif context:
                    field = context[0]
        if field:
            keys[ci] = field
    return keys, conflicts


def _money_unit(label):
    if label == "cny" or re.fullmatch(r"(?:折|折合|折算)?人民币(?:金额|余额)?|(?:金额|余额)人民币", label):
        return "cny_amount"
    if re.fullmatch(r"(?:记账)?本位币(?:金额|余额)?|(?:金额|余额)本位币", label):
        return "local_amount"
    if re.fullmatch(r"原币(?:金额|余额)?|(?:金额|余额)原币", label):
        return "amount"
    return None


def _header_candidates(rows, item):
    found = []
    near = []
    for ri, line in enumerate(rows):
        # Header recognition needs at least two populated cells; skipping title or
        # separator rows costs little even if the sheet has a very wide used range.
        candidates = [ci for ci, c in enumerate(line) if isinstance(c.value, str) and c.value.strip()]
        if len(candidates) < 2:
            continue
        fields, conflicts = _header_fields(line, item, rows[ri - 1] if ri else None,
                                           rows[ri + 1] if ri + 1 < len(rows) else None)
        distinct = set(fields.values())
        with_ids = {"serial", "number"} & distinct
        with_data = set(DETAIL) & distinct
        plausible = len(distinct) >= 2 and (
            (with_ids and (with_data or len(distinct) >= 3))
            or ("company" in distinct and {"bank", "opening_bank"} & distinct)
            or ((item or "item" in distinct) and len(with_data) >= 2)
            or ("account" in distinct and {"bank", "opening_bank"} & distinct and len(distinct) >= 3)
            or bool(_infer_item(distinct))
        )
        # Recognized field positions take priority; not more than six hint rows
        # are kept for an unrecognized sheet with partial labels.
        entry = (ri, fields, conflicts)
        if plausible:
            found.append(entry)
        elif len(near) < 6 and distinct:
            near.append(entry)
    return found, near


def _column_review(rows, ri, fields, item):
    columns = {}
    unnamed = {}
    for ci, cell in enumerate(rows[ri]):
        label = text_value(cell)
        # Don't echo examples or body rows in candidate review: only header text
        # at known header coordinates, bounded in the private report.
        if not label:
            continue
        field = fields.get(ci)
        letter = get_column_letter(ci + 1)
        parent = rows[ri - 1][ci] if ri and ci < len(rows[ri - 1]) else Cell(None, "")
        group = text_value(parent)
        info = {"source": cell.source, "label": label[:100], "field": field}
        if group and group != label and (_money_unit(group) or _match(parent, item) in
                                         {"ambiguous_amount", "cny_amount", "local_amount", "amount"}):
            info["parent"] = {"source": parent.source, "label": group[:100]}
        (columns if field else unnamed)[letter] = info
    # Unknown label coordinates are still in the existing unmapped_headers list
    # for identified tables. A bounded preview keeps a 16K-column sheet usable.
    columns.update(list(unnamed.items())[:32])
    return {"row": ri + 1, "columns": columns}


def _same_header(left, right):
    ra, a, _ = left
    rb, b, _ = right
    if a == b:
        return True
    if abs(ra - rb) > 1:
        return False
    # Same bilingual/two-level head when both rows agree on the identity and
    # classification columns and the only discrepancies are common translations.
    common = sum(other == a.get(ci) for ci, other in b.items())
    agreement = max(2, (min(len(a), len(b)) + 1) // 2)
    scope_fields = {"number", "serial", "bank", "company", "item", "account", "loan_account"}
    anchors = {a[ci] for ci in set(a) & set(b) if a[ci] == b[ci]} & scope_fields
    return bool(anchors) and common >= agreement


def _project_values(rows):
    fields = {}
    for line in rows:
        if len(line) < 2:
            continue
        label, value = line[0:2]
        field = PROJECT_ALIASES.get(key(label.value))
        if field and (text_value(value) or value.error):
            fields.setdefault(field, []).append(value)
    return fields


def _infer_item(mapped):
    signatures = (
        ("3", {"account", "close_date"}),
        ("2", {"borrower", "loan_date"}),
        ("1", {"account", "account_type", "currency"}),
    )
    matches = [code for code, fields in signatures if fields <= mapped]
    return matches[0] if len(matches) == 1 else None


def _dispatch_example(data):
    # Some source workbooks include a complete-looking example under the two
    # header rows. Require the three literal placeholders together before
    # treating a row as an example, and report its location.
    placeholders = {
        "bank": {"银行名称", "开户银行", "函证收件银行", "函证收件人"},
        "debit_account": {"授权账号", "付款账号", "扣款账号"},
        "company": {"公司名称", "被函证单位", "被审计单位", "授权客户名称"},
    }
    return all(key(text_value(data.get(field))) in labels for field, labels in placeholders.items())


def _id_description(line, columns):
    ids = {field: line[ci] for ci, field in columns.items() if field in {"number", "serial"} and ci < len(line)}
    if set(ids) != {"number", "serial"} or any(c.error or c.formula for c in ids.values()):
        return False
    if any(c.error or c.formula or (c.value is not None and not isinstance(c.value, str)) for c in line):
        return False
    # This bilingual template puts a human label “索引号(必填)” / “编号(必填)”
    # under both machine headings, sometimes with display-label order reversed.
    # Never skip actual values like “编号2028-017” or a matching single marker.
    labels = [key(text_value(c)) for c in ids.values()]
    return all(re.fullmatch(r"(?:函证编号|函证索引|索引号|编号|附表编号)?(?:非必填|必填|选填|可选)", label)
               or label in {"函证编号", "函证索引", "索引号", "编号"} for label in labels)


def inspect_input(path, overrides, row_overrides, mapping_reviews=None, mapping_issues=None):
    tables = []
    projects = []
    ignored = []
    if mapping_reviews is None:
        mapping_reviews = []
    if mapping_issues is None:
        mapping_issues = []
    for sheet, rows in visible_sheets(path):
        name = f"{path.name}::{sheet}"
        adjustment = overrides.get(name, {})
        if not isinstance(adjustment, dict) or set(adjustment) - {"row", "end_row", "kind", "item", "columns"}:
            raise ValueError(f"{name} 的 mappings 仅支持 row、end_row、kind、item 和 columns")
        if "kind" in adjustment and adjustment["kind"] not in {"dispatch", "detail"}:
            raise ValueError(f"{name} 的 kind 须为 dispatch（发函清单）或 detail（明细）")
        if "item" in adjustment and adjustment["item"] not in ITEMS:
            raise ValueError(f"{name} 的项目编号无效")
        item = adjustment.get("item", item_id(sheet))
        if "columns" in adjustment and not isinstance(adjustment["columns"], dict):
            raise ValueError(f"{name} 的 columns 须为按列字母指定的对象")
        end_row = adjustment.get("end_row", len(rows))
        if type(end_row) is not int or end_row < 0 or end_row > len(rows):
            raise ValueError(f"{name} 的 end_row 须为工作表范围内的整数")
        candidates, near = _header_candidates(rows[:end_row], item)
        review = {"sheet": name, "item": item, "header_row": None, "selected": None,
                  "candidates": [_column_review(rows, r, f, item) for r, f, _ in (candidates or near)[:6]]}
        if review["candidates"]:
            mapping_reviews.append(review)
        if "row" in adjustment:
            if type(adjustment["row"]) is not int:
                raise ValueError(f"{name} 的指定表头行应为整数")
            ri = adjustment["row"] - 1
            if not 0 <= ri < end_row:
                raise ValueError(f"{name} 的指定表头行不存在或晚于 end_row")
            columns, conflicts = _header_fields(rows[ri], item, rows[ri - 1] if ri else None,
                                                rows[ri + 1] if ri + 1 < end_row else None)
        elif candidates:
            ri, columns, conflicts = max(candidates, key=lambda c: (len(set(c[1].values())), -c[0]))
        else:
            project = _project_values(rows)
            if project:
                projects.append(project)
            else:
                ignored.append(name)
            continue
        headings = rows[ri]
        repeated_headers = set()
        incompatible = []
        for candidate in candidates:
            r, fields, _ = candidate
            if r == ri:
                continue
            example = _dispatch_example({field: rows[r][ci] for ci, field in columns.items() if ci < len(rows[r])})
            if example and r > ri:
                continue  # scanned and reported via the actual example row, below
            if _same_header((ri, columns, conflicts), candidate) or (
                    r == ri + 1 and _id_description(rows[r], columns)):
                if r > ri:
                    repeated_headers.add(r + 1)
            elif r > ri or "row" not in adjustment:
                incompatible.append(f"{name}!{r + 1}")
        if incompatible:
            mapping_issues.append({"message": "同一页有多个不相容的表头候选，不能默选其一。请拆分表块，或明确本次 "
                                   "mappings.row 与 end_row 的范围后复核遗漏。", "sources": [f"{name}!{ri + 1}", *incompatible]})
        if adjustment.get("columns"):
            unknown = set(adjustment["columns"]) - {get_column_letter(i + 1) for i in range(len(headings))}
            if unknown:
                raise ValueError(f"{name} 的指定列不存在：{', '.join(sorted(unknown))}")
            for ci in range(len(headings)):
                letter = get_column_letter(ci + 1)
                if letter in adjustment["columns"]:
                    conflicts.pop(ci, None)
                    field = adjustment["columns"][letter]
                    if field is None:
                        columns.pop(ci, None)
                    elif field in MAPPING_FIELDS:
                        columns[ci] = field
                    else:
                        raise ValueError(f"{name} 的 {letter} 列指定了未知字段 {field}")
        for locations in conflicts.values():
            mapping_issues.append({"message": "同列的分组标题和子标题指向不同货币口径，请用 mappings.columns 核实。",
                                   "sources": list(dict.fromkeys(locations))})
        review.update({"item": item, "header_row": ri + 1, "selected": _column_review(rows, ri, columns, item),
                       "end_row": end_row})
        if not review["candidates"]:
            mapping_reviews.append(review)
        by_field = {}
        for ci, field in columns.items():
            by_field.setdefault(field, []).append(ci)
        duplicates = [(field, [headings[ci].source for ci in indexes]) for field, indexes in by_field.items()
                      if len(indexes) > 1]
        accepted = {ci: field for ci, field in columns.items() if len(by_field[field]) == 1}
        mapped = set(accepted.values())
        if item is None and "item" not in mapped:
            item = _infer_item(mapped)
        data_rows = []
        skipped_rows = []
        has_details = bool(item or "item" in mapped or {"account", "loan_account"} & mapped)
        if "kind" in adjustment:
            has_details = adjustment["kind"] == "detail"
        kind = "detail" if has_details else "dispatch"
        structural_skips = []
        review.update({"item": item, "kind": kind, "non_data_rows": structural_skips})
        for row_no, line in enumerate(rows[ri + 1:end_row], start=ri + 2):
            row_key = f"{name}!{row_no}"
            if _clean_description(line):
                if any(text_value(c) for c in line):
                    structural_skips.append({"source": row_key, "reason": "说明或汇总行"})
                continue
            if row_no in repeated_headers or (row_no == ri + 2 and _id_description(line, columns)):
                structural_skips.append({"source": row_key, "reason": "列说明、分层或重复表头"})
                continue
            filled = {ci: field for ci, field in accepted.items() if text_value(line[ci])}
            repeated = {field for ci, field in filled.items() if _match(line[ci], item) == field}
            if repeated & {"serial", "number"} and len(repeated) >= max(2, len(filled) * .75):
                structural_skips.append({"source": row_key, "reason": "重复表头"})
                continue
            data = SourceRow({field: line[ci] for ci, field in accepted.items()
                              if text_value(line[ci]) or line[ci].error})
            if has_details:
                # None alone identifies a genuine source blank here. Legacy
                # .xls can expose cached formula "" as text, not as None.
                data.blank_cells = {
                    field: line[ci] for ci, field in accepted.items()
                    if line[ci].value is None and line[ci].source and not line[ci].error and not line[ci].formula
                }
            raw_confirmation = row_overrides.pop(row_key, {})
            if not isinstance(raw_confirmation, dict):
                raise ValueError(f"{row_key} 的补充资料须为字段与值的对象")
            confirmed_row = dict(raw_confirmation)
            disposition = confirmed_row.pop("disposition", None)
            if disposition not in (None, "include", "exclude"):
                raise ValueError(f"{row_key} 的行处理决定须为 include 或 exclude")
            if disposition == "exclude":
                skipped_rows.append({"source": row_key, "reason": "用户确认排除"})
                continue
            if not has_details and disposition is None and _dispatch_example(data):
                skipped_rows.append({"source": row_key, "reason": "发函清单示例行"})
                continue
            if disposition:
                data["disposition"] = Cell(disposition, f"用户确认@{name}!{row_no}")
            for field, value in confirmed_row.items():
                if field not in MAPPING_FIELDS:
                    raise ValueError(f"{row_key} 的补充资料包含未知字段 {field}")
                if isinstance(value, (dict, list, bool)) and not (
                        field in {"scope", "negative"} and isinstance(value, list)):
                    raise ValueError(f"{row_key} 的 {field} 应为单个值")
                # Explicit clear is not the same as a source blank.
                data.confirmed_fields.add(field)
                data.blank_cells.pop(field, None)
                if value is None or str(value).strip() == "":
                    data.pop(field, None)
                else:
                    column = next((ci for ci, mapped_field in accepted.items() if mapped_field == field), None)
                    location = line[column].source if column is not None else row_key
                    data[field] = Cell(value, f"用户确认@{location}")
            if not (set(data) - {"sequence"}):
                continue
            data_rows.append(data)
        unmapped = [c.source for ci, c in enumerate(headings) if ci not in columns and text_value(c)]
        tables.append(Table(path, sheet, ri + 1, {get_column_letter(ci + 1): field for ci, field in accepted.items()},
                            unmapped, duplicates, data_rows, skipped_rows, kind, item))
    unmatched_overrides = [name for name in overrides if name.startswith(path.name + "::")
                           and name not in {table.name for table in tables}]
    if unmatched_overrides:
        raise ValueError(f"指定映射的工作表未找到或无法读取：{', '.join(unmatched_overrides)}")
    return tables, projects, ignored
