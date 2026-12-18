"""仅在用户明确批准后复用同版银行模板的列映射，不复用任何项目事实。

保存：python scripts/mapping_profile.py save --excel 已复核.xlsx --confirmed-answers 已确认.json --out 列规则.json
应用：python scripts/mapping_profile.py apply --excel 本期.xlsx --profile 列规则.json --out 本期映射.json
再将本期映射交给 preflight 的 --answers；各函口径及其他补充仍需要本次确认。

仅支持可见的 .xls/.xlsx 原始页。版式变动、页签名改变、列/合并位置改变或任何匹配不唯一时，
整份规则不应用。配置的哈希用于保守比较，不等于签名；只使用可信、经审批的本地配置。
"""
import argparse
from hashlib import sha256
import json
from pathlib import Path
import re
import sys
from zipfile import BadZipFile

from excel_input import MAPPING_FIELDS, _header_fields, visible_sheets
from schema import ITEMS, item_id

VERSION = 1
MAX_HEADER_ROW = 300
MAX_COLUMNS = 512
MAX_HEADER_CELLS = 100000


def _object(pairs):
    result = {}
    for name, value in pairs:
        if name in result:
            raise ValueError("JSON 中有重复键，不能安全应用规则。")
        result[name] = value
    return result


def _read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=_object)


def _mapping(mapping):
    if (not isinstance(mapping, dict) or set(mapping) - {"row", "item", "columns"}
            or type(mapping.get("row")) is not int or not 1 <= mapping["row"] <= MAX_HEADER_ROW):
        raise ValueError("每张已确认页须明确提供 1～300 范围内的 row；只支持 row、item、columns。")
    item = mapping.get("item")
    if "item" in mapping and (not isinstance(item, str) or item not in ITEMS):
        raise ValueError("映射的业务项目编号无法识别。")
    columns = mapping.get("columns", {})
    if not isinstance(columns, dict) or (not item and not columns):
        raise ValueError("可复用规则必须至少包含一个已确认的业务项目或列映射。")
    for column, field in columns.items():
        if not re.fullmatch("[A-Z]{1,3}", column):
            raise ValueError("列映射的键须为大写物理列名。")
        if field is not None and (not isinstance(field, str) or field not in MAPPING_FIELDS):
            raise ValueError("列映射中含有未知的字段。")
        if field in ("scope", "negative"):
            raise ValueError("模板规则不复用函证范围或无交易字段的映射，请本次单独复核。")
    result = {"row": mapping["row"]}
    if item:
        result["item"] = item
    if columns:
        result["columns"] = dict(columns)
    return result


def _supported(path):
    path = Path(path)
    if path.suffix.lower() not in (".xlsx", ".xls"):
        raise ValueError("列规则仅支持 .xls/.xlsx；积木式 .xlsm 仍使用专用预检。")
    return path


def _colnum(column):
    index = 0
    for ch in column:
        index = index * 26 + ord(ch) - 64
    return index


def _signature(path, sheet, rows, mapping):
    n = mapping["row"]
    if n > len(rows) or not rows[n - 1]:
        raise ValueError("无法确认被配置的表头行。")
    width = len(rows[n - 1])
    if (width > MAX_COLUMNS or n * width > MAX_HEADER_CELLS
            or any(c > width for c in map(_colnum, mapping.get("columns", {})))):
        raise ValueError("指定列不存在或表宽超出模板规则支持范围。")
    headings = []
    for line in rows[:n]:
        if len(line) != width:
            raise ValueError("表头行与上方标题的列结构不一致。")
        signature_row = []
        for cell in line:
            if cell.error or cell.formula:
                raise ValueError("表头或上方标题含公式或错误，需重新确认列映射。")
            # Position in the array is the physical column; include the anchor
            # position for merged headings expanded by visible_sheets().
            position = cell.source.rsplit("!", 1)[-1]
            signature_row.append([position, type(cell.value).__name__, str(cell.value), cell.number_format])
        headings.append(signature_row)
    if not any(cell.value is not None and str(cell.value).strip() for cell in rows[n - 1]):
        raise ValueError("指定表头为空，不能保存或复用规则。")
    overridden = {_colnum(c) - 1 for c in mapping.get("columns", {})}
    if any(not any(row[ci].value is not None and str(row[ci].value).strip() for row in rows[:n])
           for ci in overridden):
        raise ValueError("不能复用无表头文字的列映射，请本次单独确认。")
    description = rows[n] if n < len(rows) else None
    if description and len(description) != width:
        raise ValueError("无法确认表头下方说明行。")
    # Use the exact same structural interpretation as preflight. This notices
    # if the next row changes the meaning of a candidate date header, without
    # hashing or exporting next-row values, which may be business data.
    mapped, conflicts = _header_fields(rows[n - 1], mapping.get("item", item_id(sheet)),
                                       rows[n - 2] if n > 1 else None, description)
    if set(conflicts) - overridden:
        raise ValueError("表头上下级口径冲突尚未确认，不能批准为复用规则。")
    evidence = [VERSION, path.suffix.lower(), sheet, headings, sorted(mapped.items()), sorted(conflicts), mapping]
    return sha256(json.dumps(evidence, ensure_ascii=False, sort_keys=True,
                             separators=(",", ":")).encode("utf-8")).hexdigest()


def save_profile(path, answers):
    """Read only the workbook and the already reviewed mappings, not the other confirmation values."""
    path = _supported(path)
    mappings = answers.get("mappings") if isinstance(answers, dict) else None
    if not isinstance(mappings, dict) or not mappings:
        raise ValueError("已确认记录未提供映射，不能创建模板规则。")
    by_sheet = {}
    for name, value in mappings.items():
        prefix = path.name + "::"
        if not name.startswith(prefix) or not name[len(prefix):]:
            raise ValueError("请只保留本源文件对应的 mappings；不能跨工作簿猜测映射归属。")
        by_sheet[name[len(prefix):]] = _mapping(value)
    entries = {}
    for sheet, rows in visible_sheets(path):
        if sheet not in by_sheet:
            continue
        mapping = by_sheet[sheet]
        if sheet in entries:
            raise ValueError("可见页签未能唯一匹配，请重新确认。")
        entries[sheet] = {"signature": _signature(path, sheet, rows, mapping), "mapping": mapping}
    if len(entries) != len(by_sheet):
        raise ValueError("有已确认映射未匹配可见页签，未保存模板规则。")
    # No workbook/sheet names, heading text, addresses, rows, IDs or project
    # confirmation values are written to the reusable profile.
    return {"version": VERSION, "entries": sorted(entries.values(), key=lambda d: d["signature"])}


def apply_profile(path, profile):
    """All-or-nothing application of a local, already approved profile."""
    path = _supported(path)
    if (not isinstance(profile, dict) or set(profile) != {"version", "entries"}
            or type(profile["version"]) is not int or profile["version"] != VERSION
            or not isinstance(profile["entries"], list) or not profile["entries"]):
        raise ValueError("模板规则格式或版本不受支持。")
    entries = {}
    for entry in profile["entries"]:
        if (not isinstance(entry, dict) or set(entry) != {"signature", "mapping"}
                or not isinstance(entry["signature"], str)
                or not re.fullmatch("[0-9a-f]{64}", entry["signature"])
                or entry["signature"] in entries):
            raise ValueError("模板规则有未知字段或重复结构签名。")
        entries[entry["signature"]] = _mapping(entry["mapping"])
    matches, output = set(), {}
    for sheet, rows in visible_sheets(path):
        for signature, mapping in entries.items():
            try:
                actual = _signature(path, sheet, rows, mapping)
            except ValueError:
                continue  # Nonmatching sheet or unsupported layout is not evidence.
            if actual != signature:
                continue
            name = f"{path.name}::{sheet}"
            if name in output or signature in matches:
                raise ValueError("模板规则不能唯一匹配，未应用任何映射。")
            output[name] = mapping
            matches.add(signature)
    if len(matches) != len(entries):
        raise ValueError("模板版式与已批准的规则不完全一致，未应用任何映射。请重新预检并确认。")
    return {"mappings": output}


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    actions = parser.add_subparsers(dest="action", required=True)
    for action, source in (("save", "--confirmed-answers"), ("apply", "--profile")):
        command = actions.add_parser(action, allow_abbrev=False)
        command.add_argument("--excel", required=True, type=Path)
        command.add_argument(source, required=True, type=Path)
        command.add_argument("--out", required=True, type=Path, help="项目私有目录下新的 .json 文件")
    args = parser.parse_args(argv)
    try:
        if args.out.suffix.lower() != ".json" or args.out.exists() or args.out.is_symlink():
            raise ValueError("请指定不存在的新 .json 路径。")
        if args.action == "save":
            result = save_profile(args.excel, _read_json(args.confirmed_answers))
        else:
            result = apply_profile(args.excel, _read_json(args.profile))
        encoded = json.dumps(result, ensure_ascii=False, indent=2) + "\n"
        with args.out.open("x", encoding="utf-8") as stream:
            stream.write(encoded)
        count = len(result["entries" if args.action == "save" else "mappings"])
        print(f"{'已保存' if args.action == 'save' else '已应用'} {count} 张表的结构映射；不包括任何本次函证确认。")
        return 0
    except (OSError, ValueError, RuntimeError, ImportError, BadZipFile, TypeError) as err:
        print(f"未完成：{err}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
