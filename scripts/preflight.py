"""Associate source rows, validate the selected scope, and prepare Word values."""

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, InvalidOperation
import re
import unicodedata

from excel_input import Cell, SourceRow, PROJECT_ALIASES, inspect_input, text_value, visible_sheets
from schema import (
    AMOUNTS, AUDIT_PURPOSES, COMMON_REQUIRED, CONFIRMATION_CANDIDATES, DATE_FIELDS, FORMAT2_IDENTIFIERS,
    FULL_SCOPE, IDENTIFIERS, ITEMS, LABELS, META, item_id, key,
)

# 表内日期栏：输出 2023/2/7（省 3 个字宽）。正文的 base_date / close_start / close_end 仍输出中文年月日。
COMPACT_DATE_FIELDS = {"open_date", "end_date", "loan_date", "maturity", "close_date",
                       "draft_date", "discount_date", "settlement", "purchase_date",
                       "term_start", "term_end"}
PENDING = {"未提供", "待补", "待确认", "待核", "待定", "待补充", "未知", "—", "-", "/", "N/A", "NA"}
DEBIT_WAIVER = {"不适用", "无需扣款"}
_DEBIT_WAIVED = ("__DEBIT_WAIVED__",)
_DATE_PART_PATTERN = r"(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})日?"
TERM_RANGE_RE = re.compile(rf"^\s*{_DATE_PART_PATTERN}\s*(?:至|到|~|～|—|–|-)\s*{_DATE_PART_PATTERN}\s*$")
ACCOUNT_FIELDS = {"account", "loan_account", "provider_account", "user_account", "debit_account",
                  "draft", "credit_number", "contract", "security_number"}
F1_BLANK_DEFAULTS = {
    **dict.fromkeys(("amount", "discount_amount", "unused", "quantity", "share", "nav",
                     "rate", "discount_rate"), 0),
    **dict.fromkeys(("pool", "restriction"), "否"),
    **dict.fromkeys(("remark", "pledge"), "无"),
}


@dataclass
class Letter:
    identity: str
    meta: dict = field(default_factory=dict)
    details: dict = field(default_factory=lambda: defaultdict(list))
    issues: list = field(default_factory=list)


def issue(issues, message, *sources):
    record = {"message": message, "sources": list(dict.fromkeys(s for s in sources if s))}
    if record not in issues:
        issues.append(record)


def sources(row):
    positions = {}
    for cell in row.values():
        sheet, separator, address = cell.source.rpartition("!")
        line = re.search(r"(\d+)$", address) if separator else None
        positions[f"{sheet} 第{line.group(1)}行" if line else cell.source] = None
    return "、".join(positions)


def meaningful(value):
    return bool(value) and str(value).strip().upper() not in PENDING and value not in {"无", "不适用", "不涉及"}


def decimal_text(cell):
    text = re.sub(r"[\r\n]+", "", text_value(cell)).replace("，", ",")
    # Remove only genuine thousands separators. "1,23" must never become 123.
    text = re.sub(r"[ \u00a0\u202f]", ",", text)
    if not re.fullmatch(r"[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?", text):
        raise ValueError("请核对数值及千分位格式")
    value = Decimal(text.replace(",", ""))
    if not value.is_finite() or abs(value.adjusted()) > 100 or abs(value.as_tuple().exponent) > 100:
        raise ValueError("数值超出可用范围")
    return value


def clean_value(field_name, cell):
    text = text_value(cell)
    if cell.error:
        raise ValueError(cell.error)
    if isinstance(cell.value, bool) or re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", text):
        raise ValueError("请核对布尔值或控制字符并提供可印刷的文本")
    if field_name in DATE_FIELDS:
        compact = re.sub(r"\s+", "", text)
        if compact == "不适用" and field_name in {"open_date", "end_date", "purchase_date", "maturity"}:
            return compact
        if compact == "见备注" and field_name == "maturity":
            return compact
        # 源表日期单元格可能内嵌换行/空格（如 2023/5/\n18），先去空白再解析
        match = re.fullmatch(r"(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:00:00:00)?", compact)
        if not match:
            raise ValueError("请确认日期并用 YYYY-MM-DD 或中文年月日填写")
        value = date(*(int(part) for part in match.groups()))
        # 表内日期栏统一 2023/2/7（比「2023年2月7日」省 3 个字宽，避免挤列折行）；
        # 正文里的基准日 / 销户期间仍用中文年月日。
        if field_name in COMPACT_DATE_FIELDS:
            return f"{value.year}/{value.month}/{value.day}"
        return f"{value.year}年{value.month}月{value.day}日"
    if field_name in IDENTIFIERS and isinstance(cell.value, (int, float)):
        value = decimal_text(cell)
        if value != value.to_integral_value() or value < 0 or value >= Decimal(10) ** 15:
            raise ValueError("数字格式可能截断标识或丢失精度，请从权威来源按文本提供原值")
        digits = str(int(value))
        fmt = cell.number_format.split(";")[0]
        return digits.zfill(len(fmt)) if re.fullmatch("0+", fmt or "") else digits
    if field_name in ACCOUNT_FIELDS:
        # Do not silently accept scientific notation as an account/contract ID.
        compact = re.sub(r"\s+", "", text)
        if re.fullmatch(r"[+-]?\d+(?:\.\d+)?[Ee][+-]?\d+", compact):
            raise ValueError("标识为科学计数法，请核对后按文本提供完整原值")
        return compact
    if field_name in AMOUNTS:
        value = decimal_text(cell)
        if len(value.normalize().as_tuple().digits) > 15:
            raise ValueError("金额有效位数超过 15 位，请核实原表精度或公式尾差后按精确数值确认")
        if field_name in {"quantity", "share", "nav"}:
            return format(value, "f")
        places = max(2, -value.as_tuple().exponent)
        return f"{value:,.{places}f}"
    if field_name in {"rate", "discount_rate"}:
        if isinstance(cell.value, (int, float)):
            value = decimal_text(cell)
            fmt = cell.number_format.split(";")[0]
            if "%" in re.sub(r'"[^"]*"|\\.', "", fmt):
                return f"{(value * 100).normalize():f}%"
            if value == 0:
                return "0%"
            if field_name == "rate" and abs(value) < 1 and "0.0000" in fmt:
                return f"{value:.4f}" if value == round(value, 4) else f"{value:f}"
            raise ValueError("利率未标明百分比或小数口径，请确认")
        if re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?", text):
            if not re.fullmatch(r"[+-]?0\.\d{4}", text) and decimal_text(cell) != 0:
                raise ValueError("文本利率请注明百分号或用四位小数明确口径")
    return text


def record_value(row, field_name, issues):
    cell = row.get(field_name)
    if cell is None:
        return ""
    try:
        value = clean_value(field_name, cell)
    except (ValueError, InvalidOperation, OverflowError) as exc:
        issue(issues, f"{LABELS.get(field_name, field_name)}无法使用。{exc}", cell.source)
        return ""
    if field_name in IDENTIFIERS and not meaningful(value):
        return ""
    return value


def add_meta(target, row, *, detail=False):
    for name in set(row) & META.keys():
        # A centralized recipient can confirm accounts at several opening branches.
        if detail and name == "opening_bank":
            continue
        target.setdefault(name, []).append(row[name])


def add_answer_meta(target, values):
    if not isinstance(values, dict):
        raise ValueError("项目或单函补充资料应为字段与值的对象")
    for name, value in values.items():
        if name not in META:
            raise ValueError(f"补充资料包含未知字段 {name}")
        if isinstance(value, (dict, list, bool)) and not (
                name in {"scope", "negative"} and isinstance(value, list)):
            raise ValueError(f"补充资料 {name} 应为单个值")
        if value is not None and str(value).strip():
            target[name] = [Cell(value, f"用户确认@{name}")]


def parse_scope(cell, issues):
    if cell is None:
        return []
    if cell.error or cell.formula:
        issue(issues, "函证范围或确认无的项目含错误或由公式推算，请逐函明确确认。", cell.source)
        return []
    value = cell.value
    if isinstance(value, (list, float, int)):
        tokens = value if isinstance(value, list) else [value]
    else:
        tokens = re.split(r"[,，、;；\s]+", text_value(cell))
    if tokens == ["全部"]:
        return list(FULL_SCOPE)
    found = []
    for token in tokens:
        if not isinstance(token, (str, int, float)) or isinstance(token, bool):
            issue(issues, "函证项目必须按编号或名称逐项确认。", cell.source)
            continue
        if not str(token).strip() or token in ("无", "无项目"):
            continue
        code = item_id(token)
        if code:
            found.append(code)
        else:
            issue(issues, f"函证项目「{token}」无法对应到附式。请按项目编号确认（担保分 6a、6b）。", cell.source)
    if found and any(t in ("无", "无项目") for t in tokens):
        issue(issues, "项目清单同时包含「无」与具体项目，请确认。", cell.source)
    return list(dict.fromkeys(found))


def load_supplement(path):
    project = {}
    for _, rows in visible_sheets(path):
        for line in rows:
            if len(line) < 2:
                continue
            label, value = line[:2]
            name = PROJECT_ALIASES.get(key(label.value))
            if name and (text_value(value) or value.error):
                project.setdefault(name, []).append(value)
    return project


def row_value(row, field_name):
    cell = row.get(field_name)
    try:
        return clean_value(field_name, cell) if cell and text_value(cell) else ""
    except (InvalidOperation, ValueError):
        return text_value(cell)


def build_letters(tables, global_issues, project, supplement):
    letters = {}
    indexes = {"serial": defaultdict(set), "number": defaultdict(set)}
    dispatch_files = {table.path.name for table in tables if table.kind == "dispatch"}

    def add_letter(table, row, identity):
        letter = letters.setdefault(identity, Letter(identity))
        add_meta(letter.meta, row, detail=table.kind == "detail")
        for name in ("serial", "number"):
            identifier = row_value(row, name)
            if meaningful(identifier):
                indexes[name][identifier].add(identity)
        return letter

    for table in tables:
        if table.kind != "dispatch":
            continue
        for sequence, row in enumerate(table.rows, 1):
            serial, number = (record_value(row, name, global_issues) for name in ("serial", "number"))
            token = (f"索引 {serial}" if serial else f"编号 {number}") if (serial or number) else f"清单第 {sequence} 条"
            identity = f"{table.path.name} / {token}"
            if identity in letters:
                # Two dispatch records are never one letter merely because an
                # internal key was reused. Keep both visible and block release.
                prior = letters[identity]
                message = "同一文件有重复发函索引或清单标识，请先核对，不能合并出函。"
                issue(prior.issues, message, sources(row))
                duplicate = add_letter(table, row, f"{identity} / {table.sheet} 第{sequence}条")
                issue(duplicate.issues, message, sources(row))
            else:
                add_letter(table, row, identity)

    context_fields = ("company", "bank", "base_date")
    project_context = {}
    for name in ("company", "base_date"):
        cells = project.get(name, []) + supplement.get(name, [])
        valid = {row_value({name: cell}, name): cell for cell in cells if text_value(cell)}
        if len(valid) == 1:
            project_context[name] = next(iter(valid.values()))
    buckets = defaultdict(set)
    for identity, letter in letters.items():
        values = tuple(row_value({name: letter.meta[name][0]}, name) if name in letter.meta
                       else row_value(project_context, name) for name in context_fields)
        if all(values):
            buckets[values].add(identity)

    for table in tables:
        if table.kind != "detail":
            continue
        for row in table.rows:
            reported = row.get("item")
            row_code = item_id(reported.value) if reported else None
            code = row_code or table.item
            matched = []
            for name in ("serial", "number"):
                identifier = record_value(row, name, global_issues)
                if not identifier:
                    continue
                matches = indexes[name].get(identifier, set())
                local = {m for m in matches if m.startswith(table.path.name + " / ")}
                # A separate details file can join a unique dispatch list.
                # Independent self-contained files must never borrow an ID.
                matched.append(local if not dispatch_files or table.path.name in dispatch_files else matches)
            candidates = set.intersection(*matched) if matched and all(matched) else set()
            if not matched:
                row = SourceRow({**project_context, **row}, getattr(row, "blank_cells", None),
                                getattr(row, "confirmed_fields", ()))
                direct_context = tuple(row_value(row, name) for name in context_fields)
                if all(direct_context):
                    candidates = buckets.get(direct_context, set())
                    if table.path.name in dispatch_files:
                        candidates = {m for m in candidates if m.startswith(table.path.name + " / ")}
            if not candidates and not any(matched) and not dispatch_files:
                serial, number = (row_value(row, name) for name in ("serial", "number"))
                group_values = [row_value(row, name) for name in ("company", "bank", "base_date")]
                if serial or number or all(group_values):
                    token = f"索引 {serial}" if serial else f"编号 {number}" if number else " / ".join(group_values)
                    letter = add_letter(table, row, f"{table.path.name} / {token}")
                else:
                    issue(global_issues, "明细缺少函证索引或单位、银行和基准日，无法确定归属。", sources(row))
                    continue
            elif len(candidates) == 1:
                letter = letters[next(iter(candidates))]
                add_meta(letter.meta, row, detail=True)
            else:
                message = "明细与发函清单无法唯一匹配，请核对函证索引和编号。"
                related = set.union(set(candidates), *matched)
                if related:
                    for identity in related:
                        issue(letters[identity].issues, message, sources(row))
                else:
                    issue(global_issues, message, sources(row))
                continue
            if code is None:
                issue(letter.issues, "明细的业务类型无法对应到询证函项目。", sources(row))
                continue
            if reported and (reported.error or not row_code or (table.item and row_code != table.item)):
                issue(letter.issues, "明细行的业务类型与页签项目不一致。", sources(row))
                continue
            letter.details[code].append(row)
    return list(letters.values())


def resolve_metadata(letter, project, supplement, confirmed):
    # A project-level value supplements a blank letter field. Only explicit, per-letter
    # confirmation can resolve a conflict already present in a letter's data.
    all_values = {name: list(values) for name, values in letter.meta.items()}
    for name, values in project.items():
        if all_values.get(name):
            if name not in {"number", "serial", "bank", "base_date", "close_start", "close_end", "scope",
                            "negative", "debit_account"}:
                all_values[name].extend(values)
        else:
            all_values[name] = list(values)
    for name, values in supplement.items():
        if all_values.get(name):
            all_values[name].extend(values)
        else:
            all_values[name] = list(values)
    add_answer_meta(all_values, confirmed)
    meta, provenance, scopes, scope_issues, waived = {}, {}, {}, [], set()
    for name, cells in all_values.items():
        values = {}
        for c in cells:
            if name in {"scope", "negative"}:
                value = tuple(sorted(parse_scope(c, scope_issues)))
            elif (name == "debit_account" and c.source.startswith("用户确认@")
                  and re.sub(r"\s+", "", text_value(c)) in DEBIT_WAIVER):
                value = _DEBIT_WAIVED
            else:
                value = record_value({name: c}, name, letter.issues)
            if value or (name == "negative" and text_value(c)):
                values.setdefault(value, []).append(c.source)
        if len(values) > 1:
            target_issues = scope_issues if name in {"scope", "negative"} else letter.issues
            issue(target_issues, f"{LABELS.get(name, name)}在来源中不一致，请确认以哪项为准。",
                  *(loc for entries in values.values() for loc in entries))
        if len(values) != 1:
            continue
        value, provenance[name] = next(iter(values.items()))
        if name in {"scope", "negative"}:
            scopes[name] = set(value)
        elif name == "debit_account" and value == _DEBIT_WAIVED:
            waived.add(name)
        else:
            meta[name] = value
    letter.issues.extend(scope_issues)
    return meta, provenance, scopes, not scope_issues, waived


def _legacy_placeholder(row, code):
    if row_value(row, "disposition") == "include":
        return False
    if key(row_value(row, "legacy_blank")) not in {"是", "yes", "true", "1"}:
        return False
    # Legacy sheets reuse this flag for different meanings in formats 1 and 2.
    # Only a row with no business evidence at all can be treated as boilerplate.
    fields = ((set(ITEMS[code][1]) - {"sequence"}) |
              ({"cny_amount", "local_amount", "ambiguous_amount"} if code in {"1", "2"} else set()))
    for name in fields:
        cell = row.get(name)
        if cell and cell.error:
            return False
        value = row_value(row, name)
        if not meaningful(value):
            continue
        if name in AMOUNTS:
            try:
                if decimal_text(cell) == 0:
                    continue
            except (InvalidOperation, ValueError):
                pass
        if name == "pool" and key(value) in {"否", "no", "false", "0"}:
            continue
        if name in {"restriction", "pledge"} and key(value) in {"否", "no", "false", "0"}:
            continue
        return False
    return True


def _uncertain_legacy_loan(row):
    if key(row_value(row, "legacy_blank")) not in {"是", "yes", "true", "1"}:
        return False
    if row_value(row, "disposition") == "include" or not meaningful(row_value(row, "loan_account")):
        return False
    if any(meaningful(row_value(row, name)) for name in ("loan_date", "maturity", "rate")):
        return False
    amount = row.get("amount")
    try:
        return amount is None or decimal_text(amount) == 0
    except (InvalidOperation, ValueError):
        return False


def _prefer_columns(row, code):
    row = SourceRow(row, getattr(row, "blank_cells", None), getattr(row, "confirmed_fields", ()))
    if code == "2" and "loan_account" not in row and "account" in row and "loan_account" not in row.confirmed_fields:
        row["loan_account"] = row["account"]
    if code == "11" and "amount" not in row.confirmed_fields:
        if "fx_amount" in row:
            row["amount"] = row["fx_amount"]
        elif "fx_amount" in row.blank_cells and "amount" not in row:
            row.blank_cells["amount"] = row.blank_cells["fx_amount"]
    return row


def _converted_agrees_with_zero(row):
    if "cny_amount" not in row:
        return True
    cny = row["cny_amount"]
    try:
        return not cny.error and decimal_text(cny) == 0
    except (InvalidOperation, ValueError):
        return False


def _apply_f1_defaults(row, code, trace):
    if code == "14" or not row.blank_cells:
        return row
    # A batch/letter key with no identifiable business data doesn't become a
    # business record just because some amount or optional notes are blank.
    if not any(meaningful(row_value(row, name)) for name in ITEMS[code][1]
               if name not in F1_BLANK_DEFAULTS and name != "sequence"):
        return row
    result = SourceRow(row, row.blank_cells, row.confirmed_fields)
    for name in ITEMS[code][1]:
        if name in row or name not in row.blank_cells or name not in F1_BLANK_DEFAULTS:
            continue
        if name == "amount" and {"ambiguous_amount", "local_amount"} & row.keys():
            # A float-looking value in another column is not evidence that the
            # original-currency blank is zero. Report the mapping issue instead.
            continue
        if name == "amount" and not _converted_agrees_with_zero(row):
            continue  # Never silently pair default-zero original and nonzero/invalid converted.
        source = row.blank_cells[name].source
        cell = Cell(F1_BLANK_DEFAULTS[name], source, defaulted=True)
        result[name] = cell
        trace.append({"item": code, "field": name, "source": source, "value": clean_value(name, cell)})
    return result


def _cell_trace(cell):
    return f"{cell.source}（空白默认）" if cell.defaulted else cell.source


def _f1_row(row, code, sequence, issues):
    # Every cell, including a pending one, occupies one slot in the source trace.
    locations = []
    values = []
    missing = []
    if ("amount" in ITEMS[code][1] and "ambiguous_amount" in row and "amount" not in row):
        issue(issues, f"{ITEMS[code][0]}有未标明金额口径的列。请确认是否为原币金额。",
              row["ambiguous_amount"].source)
    if "amount" in ITEMS[code][1] and "local_amount" in row and "amount" not in row:
        issue(issues, "有记账本位币金额，但函证需要原币。请核对原币金额，不将本位币直接当原币或人民币。",
              row["local_amount"].source)
    if ("amount" in ITEMS[code][1] and "amount" not in row
            and "amount" in getattr(row, "blank_cells", {}) and not _converted_agrees_with_zero(row)):
        issue(issues, "原币金额为空且折人民币金额非零或有误，未默认填零，请核对。",
              row.blank_cells["amount"].source, row["cny_amount"].source)
    synthesized_term = False
    for name in ITEMS[code][1]:
        if name == "sequence":
            values.append(str(sequence))
            locations.append("按附表顺序编号")
            continue
        value = record_value(row, name, issues)
        if name == "term" and not value and "term_start" in row and "term_end" in row:
            start = record_value(row, "term_start", issues)
            end = record_value(row, "term_end", issues)
            if start and end:
                value = f"{start}至{end}"
                locations.append(f'{row["term_start"].source}、{row["term_end"].source}')
                synthesized_term = True
                if _date_parts(start) > _date_parts(end):
                    issue(issues, f"{ITEMS[code][0]}起始日晚于到期或终止日。",
                          row["term_start"].source, row["term_end"].source)
            else:
                locations.append("")
        else:
            source_cell = row.get(name) or getattr(row, "blank_cells", {}).get(name)
            locations.append(_cell_trace(source_cell) if source_cell else "")
        if (not value or value.upper() in PENDING or
                (name in {"currency", "account_name", "borrower", "account_type", "rate", "discount_rate",
                          "pool", "sell_currency", "buy_currency", "fx_rate"} and not meaningful(value))):
            missing.append(f"{LABELS.get(name, name)}({name})")
            value = ""
        values.append(value)
    if missing:
        issue(issues, f"{ITEMS[code][0]}待补字段为{'、'.join(missing)}。未适用空白默认规则，请按原件或逐行确认。",
              sources(row))
    fields = dict(zip(ITEMS[code][1], values))
    if code == "14" and not meaningful(fields["remark"]):
        issue(issues, "第14项须写明需确认的具体事项，不能只填「无」。", sources(row))
    if code in ("4", "5") and fields.get("term") and not synthesized_term:
        term_cell = row.get("term")
        _check_term_range(fields["term"], ITEMS[code][0], term_cell.source if term_cell else sources(row), issues)
    if code == "1":
        if fields["pool"] and fields["pool"] not in {"是", "否"}:
            issue(issues, "是否属于资金归集账户请按资料明确为是或否。", sources(row))
        if ("定期" in fields["account_type"] and "不定期" not in fields["account_type"]
                and "不适用" in (fields["open_date"], fields["end_date"])):
            issue(issues, "定期存款请核对约定的起始、终止日期。", sources(row))
    if "见备注" in values and not meaningful(fields.get("remark")):
        issue(issues, "填写了「见备注」，请补充具体说明。", sources(row))
    for start, end in (("open_date", "end_date"), ("loan_date", "maturity"), ("draft_date", "maturity"),
                       ("draft_date", "discount_date"), ("discount_date", "maturity"), ("purchase_date", "maturity")):
        if (fields.get(start, "")[:1].isdigit() and fields.get(end, "")[:1].isdigit()
                and _date_parts(fields[start]) > _date_parts(fields[end])):
            issue(issues, f"{ITEMS[code][0]}起始日晚于到期或终止日。", sources(row))
    return values, locations


def _check_term_range(text, label, source, issues):
    match = TERM_RANGE_RE.fullmatch(text or "")
    if not match:
        return
    parts = [int(part) for part in match.groups()]
    try:
        start_date = date(*parts[:3])
        end_date = date(*parts[3:])
    except ValueError:
        issue(issues, f"{label}起止日期无效，请核对。", source)
        return
    if start_date > end_date:
        issue(issues, f"{label}起始日晚于到期或终止日。", source)


def _date_parts(value):
    return tuple(int(n) for n in re.findall(r"\d+", value))


def _control_row(row, code, issues, meta, provenance):
    # Same population and overrides as the letter, including in format 2.
    # Source strings retain leading zeros and precision. Never infer CNY here.
    fields = ("account_name", "account", "opening_bank", "currency", "account_type", "amount", "cny_amount")
    values = {field: record_value(row, field, issues) for field in fields}
    if code == "1" and "ambiguous_amount" in row and "amount" not in row:
        issue(issues, "银行存款有未标明金额口径的列。请确认是否为原币金额。", row["ambiguous_amount"].source)
    locations = {field: _cell_trace(row[field]) for field in fields if field in row}
    if code == "1" and "local_amount" in row and "cny_amount" not in row:
        locations["unconverted_local_amount"] = row["local_amount"].source
    if "opening_bank" not in row and meaningful(meta.get("opening_bank")):
        values["opening_bank"] = meta["opening_bank"]
        locations["opening_bank"] = "、".join(provenance["opening_bank"])
    if not meaningful(values["opening_bank"]):
        values["opening_bank"] = ""
    return {"item": code, **values, "source": sources(row), "sources": locations}


def _f2_row(row, code, issues):
    columns = ITEMS[code][1]
    name = FORMAT2_IDENTIFIERS[code]
    value = record_value(row, name, issues)
    if not value and code == "3":
        return None
    if not value:
        issue(issues, f"{ITEMS[code][0]}缺少识别函证范围所需的{LABELS[name]}。", sources(row))
        return None
    return ([value if field == name else "" for field in columns],
            [row[name].source if field == name else "" for field in columns])


def prepare_letter(letter, format_no, project, supplement, confirmed, *, allow_blank_defaults=True):
    meta, provenance, scopes, valid_scope_data, waived = resolve_metadata(letter, project, supplement, confirmed)
    for name in COMMON_REQUIRED:
        if name in waived:
            continue
        if not meaningful(meta.get(name)):
            candidate = CONFIRMATION_CANDIDATES.get(name)
            candidate_locations = provenance.get(candidate, ())
            if candidate_locations:
                issue(letter.issues, f"原表有{LABELS[candidate]}，请确认是否应作为{LABELS[name]}。",
                      *candidate_locations)
            else:
                issue(letter.issues, f"请补充或确认{LABELS[name]}。", *provenance.get(name, ()))
    broker = any(token in meta.get("firm", "") for token in ("证券", "券商"))
    if (meta.get("purpose") and (meta["purpose"] not in AUDIT_PURPOSES or broker)
            and not meaningful(meta.get("engagement_standard"))):
        issue(letter.issues, "非审计业务或证券机构项目请确认函证依据及前言表述。",
              *provenance.get("purpose", ()), *provenance.get("firm", ()))
    if meaningful(meta.get("email")) and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", meta["email"]):
        issue(letter.issues, "回函电子邮箱格式需要确认。", *provenance.get("email", ()))
    if meaningful(meta.get("number")) and (
        re.search(r'[<>:"/\\|?*\x00-\x1f]', meta["number"]) or meta["number"].endswith((".", " "))
        or re.fullmatch(r"(?i)(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", meta["number"])
        or len(meta["number"].encode("utf-8")) > 250
    ):
        issue(letter.issues, "函证编号含文件名无法使用的字符，请确认编号。", *provenance.get("number", ()))

    detail_rows = {}
    for code, original in letter.details.items():
        normalized = [_prefer_columns(row, code) for row in original]
        detail_rows[code] = [row for row in normalized if not _legacy_placeholder(row, code)]

    selection = scopes.get("scope")
    scope_confirmed = bool(selection)
    negative = scopes.get("negative", set())
    if not scope_confirmed:
        issue(letter.issues, "请确认每份函需要函证的项目及需银行确认无交易的项目。", *provenance.get("serial", ()))
        selection = {code for code, rows in detail_rows.items() if rows} | negative
    if negative - selection:
        issue(letter.issues, "确认无交易的项目必须列入函证范围。", *provenance.get("negative", ()))
        valid_scope_data = False
    close_range = None
    if "3" in selection:
        if not all(meaningful(meta.get(name)) for name in ("close_start", "close_end")):
            date_candidates = provenance.get("candidate_start", []) + provenance.get("candidate_end", [])
            if date_candidates:
                issue(letter.issues, "第3项需要明确销户查询起止日，请确认与源表函证起止日期的关系。", *date_candidates)
            else:
                issue(letter.issues, "第3项需要明确销户查询起止日。")
        else:
            close_range = (_date_parts(meta["close_start"]), _date_parts(meta["close_end"]))
            if close_range[0] > close_range[1]:
                issue(letter.issues, "销户查询起始日晚于截止日。",
                      *(provenance["close_start"] + provenance["close_end"]))

    items, control_rows, blank_defaults = {}, [], []
    for code, (label, _) in ITEMS.items():
        source_rows = detail_rows.get(code, [])
        if scope_confirmed:
            status = "excluded" if code not in selection else "none" if code in negative else "included"
        else:
            status = "unconfirmed"
        rows, evidence = [], []
        if status == "none" and source_rows:
            issue(letter.issues, f"{label}标记为无，但同时有业务行，请确认。",
                  *(sources(row) for row in source_rows[:3]))
        if status == "none" and code == "14":
            issue(letter.issues, "第14项不能笼统确认无。请移出 negative，在明细备注中写明具体事项及口径；"
                  "若无需函证请移出 scope。", *provenance.get("negative", ()))
        if code == "2" and code in selection:
            for row in source_rows:
                if _uncertain_legacy_loan(row):
                    issue(letter.issues, "该行有账号、金额为零且缺借款日期、到期日和利率，请确认属于借款函证范围，或确认排除此行。",
                          sources(row))
        if status == "included" or (not scope_confirmed and code in selection and source_rows):
            if allow_blank_defaults and valid_scope_data and format_no == 1 and status == "included":
                source_rows = [_apply_f1_defaults(row, code, blank_defaults) for row in source_rows]
            if status == "included" and code in {"1", "3"}:
                seen_details = {}
                for row in source_rows:
                    control = _control_row(row, code, letter.issues, meta, provenance)
                    if control["account"]:
                        # Format 2 collapses repeated identifiers in the Word form,
                        # not the ledger. Surface exact repeated evidence BEFORE
                        # including the same account/amount twice in control totals.
                        if format_no == 2:
                            signature = tuple((k, text_value(row[k])) for k in sorted(row)
                                              if (k not in META or k == "opening_bank") and k != "disposition")
                            if signature in seen_details:
                                issue(letter.issues, f"{label}有内容相同的重复行，请核对。",
                                      seen_details[signature], control["source"])
                            else:
                                seen_details[signature] = control["source"]
                        control_rows.append(control)
            if code == "3" and close_range:
                for row in source_rows:
                    closed = record_value(row, "close_date", letter.issues)
                    if closed and not close_range[0] <= _date_parts(closed) <= close_range[1]:
                        issue(letter.issues, "注销账户日不在本函销户查询期间内，请核对。", row["close_date"].source)
            if format_no == 1:
                if not source_rows:
                    issue(letter.issues, f"{label}已选为需要函证，当前缺明细或明确无交易的确认。")
                seen = {}
                for seq, row in enumerate(source_rows, 1):
                    cells, trace = _f1_row(row, code, seq, letter.issues)
                    signature = tuple(cells[1:] if code == "annex" else cells)
                    if signature in seen:
                        issue(letter.issues, f"{label}有内容相同的重复行，请核对。", seen[signature], sources(row))
                    else:
                        seen[signature] = sources(row)
                    rows.append(cells)
                    evidence.append(trace)
            elif code in FORMAT2_IDENTIFIERS:
                if code != "3" and not source_rows:
                    issue(letter.issues, f"{label}已选为需要函证，缺少范围识别所需账号。")
                seen_identifiers = set()
                for row in source_rows:
                    result = _f2_row(row, code, letter.issues)
                    if result and tuple(result[0]) not in seen_identifiers:
                        seen_identifiers.add(tuple(result[0]))
                        rows.append(result[0])
                        evidence.append(result[1])
            elif scope_confirmed and not meaningful(meta.get("acceptance_info")):
                issue(letter.issues, f"{label}已选为格式二范围，请补充银行识别该范围所需的受理信息，"
                      "如银行确认无需额外信息，请写明该项及确认口径。")
        items[code] = {"status": status, "rows": rows, "sources": evidence,
                       "source_row_count": len(source_rows),
                       "placeholder_row_count": len(letter.details.get(code, [])) - len(source_rows)}
    if format_no == 2 and selection & negative & {"1", "2"} and not meaningful(meta.get("acceptance_info")):
        issue(letter.issues, "存款或借款选为确认无交易，请提供银行识别查询范围所需信息。")
    counts = {code: len(rows) for code, rows in detail_rows.items() if scope_confirmed and rows and code not in selection}
    return {"id": letter.identity, "meta": meta, "sources": provenance, "items": items, "issues": letter.issues,
            "control_rows": control_rows,
            "blank_defaults": blank_defaults,
            "out_of_scope_rows": counts}


def preflight(paths, format_no, supplement_path=None, answers=None):
    if format_no not in (1, 2):
        raise ValueError("函证格式必须为 1 或 2")
    answers = {} if answers is None else answers
    if not isinstance(answers, dict) or set(answers) - {"project", "letters", "rows", "mappings"}:
        raise ValueError("确认记录只支持 project、letters、rows、mappings，不接受预检报告或未知选项")
    if not all(isinstance(value, dict) for value in answers.values()):
        raise ValueError("确认记录中的各部分须为 JSON 对象")
    names = [unicodedata.normalize("NFC", path.name).casefold() for path in paths]
    if len(set(names)) != len(names):
        raise ValueError("输入文件同名，无法提供唯一来源，请为工作簿使用不同文件名。")
    project, tables, ignored, mapping_reviews, global_issues = {}, [], [], [], []
    row_overrides = dict(answers.get("rows", {}))
    for path in paths:
        found, project_sheets, skipped = inspect_input(path, answers.get("mappings", {}), row_overrides,
                                                      mapping_reviews, global_issues)
        tables.extend(found)
        ignored.extend(skipped)
        for values in project_sheets:
            for name, cells in values.items():
                project.setdefault(name, []).extend(cells)
    for source in ignored:
        if item_id(source.rsplit("::", 1)[-1]):
            issue(global_issues, "未识别业务页的表头，不能据此判断没有交易。请核对映射或移除无关页。", source)
    for name in sorted(set(answers.get("mappings", {})) - {t.name for t in tables}):
        issue(global_issues, "指定映射没有匹配到输入工作表，请核对文件名和页签。", name)
    for row_key in row_overrides:
        issue(global_issues, "补充记录没有匹配到 Excel 数据行，请核对文件名、页签和行号。", row_key)
    for table in tables:
        for field_name, locations in table.duplicates:
            issue(global_issues, f"{LABELS.get(field_name, field_name)}有多列候选，需确认对应列。", *locations)
    supplement = load_supplement(supplement_path) if supplement_path else {}
    for name, value in answers.get("project", {}).items():
        updated = {}
        add_answer_meta(updated, {name: value})
        if name in updated:
            supplement[name] = updated[name]
    letters = build_letters(tables, global_issues, project, supplement)
    prepared = []
    confirmations = answers.get("letters", {})
    remaining_keys = set(confirmations)
    matches = defaultdict(set)
    for letter in letters:
        matches[letter.identity].add(letter.identity)
        numbers = {row_value({"number": c}, "number") for c in letter.meta.get("number", [])}
        if len(numbers) == 1:
            number = next(iter(numbers))
            if meaningful(number):
                matches[number].add(letter.identity)
    bound = {}
    for name, values in confirmations.items():
        if not matches.get(name):
            continue
        remaining_keys.discard(name)
        if not isinstance(values, dict):
            raise ValueError("letters 中每份函的确认记录须为 JSON 对象")
        if len(matches[name]) != 1:
            issue(global_issues, "同一确认记录匹配多份函，请逐份使用报告中的 id。", name)
            continue
        identity = next(iter(matches[name]))
        if identity in bound:
            issue(global_issues, "同一份函同时使用编号和 id 补填，请合并为一份记录。", name)
            continue
        bound[identity] = values
    for name in sorted(remaining_keys):
        issue(global_issues, f"确认记录「{name}」未匹配任何函证，请检查编号或预检标识。")
    for letter in letters:
        confirmed = bound.get(letter.identity, {})
        prepared.append(prepare_letter(letter, format_no, project, supplement, confirmed,
                                       allow_blank_defaults=not global_issues))
    if not prepared:
        issue(global_issues, "未识别到可分函的数据。请指出发函清单或明细表的表头行和关联字段。")
    by_number = defaultdict(list)
    for letter in prepared:
        number = letter["meta"].get("number", "")
        if meaningful(number):
            by_number[unicodedata.normalize("NFC", number).casefold()].append(letter)
    for group in by_number.values():
        if len(group) > 1:
            for letter in group:
                issue(letter["issues"], "函证编号重复，请确认各份函使用的唯一编号。", *letter["sources"]["number"])
    for letter in prepared:
        letter["status"] = "待补或确认" if global_issues or letter["issues"] else "可生成"
    return {
        "format": format_no,
        "letters": prepared,
        "issues": global_issues,
        "tables": [{
            "name": t.name, "header_row": t.header, "kind": t.kind, "item": t.item, "columns": t.columns,
            "unmapped_headers": t.unmapped, "row_count": len(t.rows), "skipped_rows": t.skipped_rows,
            "formula_sources": [cell.source for row in t.rows for cell in row.values() if cell.formula],
        } for t in tables],
        "unrecognized_sheets": ignored,
        "mapping_review": mapping_reviews,
        # Old numbered pages only help a reviewer locate the source; they are
        # not current instructions, even when every letter happens to agree.
        "xlsm_candidates": [c for path in paths for c in getattr(path, "candidates", ())],
    }
