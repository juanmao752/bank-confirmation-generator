"""Windows Word worker; outside worker mode this is a read-only, portable CLI."""
import json
from math import isfinite
import sys

from signature_layout import insert_signature_page_break, main


def _page(character):
    page = character.Information(3)  # wdActiveEndPageNumber, not adjusted numbering
    if not isinstance(page, (int, float)) or not isfinite(page) or page < 1:
        raise ValueError("Word 页码不可用")
    return page


def _same_page(rng):
    chars = rng.Characters
    if chars.Count < 1:
        raise ValueError("Word 范围为空")
    return _page(chars(1)) == _page(chars(chars.Count))


def cell_state(cell):
    """Inspect actual first/last non-marker characters; -1 is unknown, not a matched Y."""
    rng = cell.Range
    chars = rng.Characters
    count = chars.Count
    if not count:
        return None
    end = count
    while end > 0 and not chars(end).Text.strip(" \t\r\n\x07\x0b\x0c"):
        end -= 1
    if end == 0:
        return None
    first, last = chars(1), chars(end)
    if _page(first) != _page(last):
        return False
    y1, y2 = first.Information(6), last.Information(6)
    if not all(isinstance(y, (int, float)) and isfinite(y) and y >= 0 for y in (y1, y2)):
        return None
    return abs(y1 - y2) <= 2


def _check_one(word, job, index, repair, result):
    for attempt in range(2):
        doc = word.Documents.Open(job["path"], ReadOnly=True, AddToRecentFiles=False, Visible=False,
                                  ConfirmConversions=False)
        try:
            doc.Repaginate()
            if doc.Tables.Count != 18:
                result["errors"].append(f"第 {index} 份：Word 读取表格数量异常")
                return
            sig = doc.Tables(job["signature"]).Range
            if "预留签章" not in sig.Text:
                result["errors"].append(f"第 {index} 份：Word 签章表定位不符")
                return
            if _same_page(sig):
                for ti, ri, ci in job["targets"]:
                    state = cell_state(doc.Tables(ti).Cell(ri, ci))
                    if state is None:
                        return
                    result["cells_checked"] += 1
                    if not state:
                        result["errors"].append(f"第 {index} 份：表 {ti} 行 {ri} 列 {ci} 折行")
                result["word_checked"] += 1
                result["fixed"] += attempt
                return
        finally:
            doc.Close(False)
        if not repair or attempt or not insert_signature_page_break(job["path"], job["signature"]):
            result["errors"].append(f"第 {index} 份：签章表跨页")
            return


def inspect_word(request):
    result = {"word_checked": 0, "fixed": 0, "cells_checked": 0, "errors": [], "complete": False}
    word = None
    try:
        import win32com.client

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        for i, job in enumerate(request["jobs"], 1):
            _check_one(word, job, i, request["repair"], result)
        result["complete"] = result["word_checked"] == len(request["jobs"])
    except Exception:
        # COM errors may include paths, text, bank names, or identifiers; never echo them.
        result["complete"] = False
    finally:
        if word is not None:
            try:
                word.Quit(False)
            except Exception:
                result["complete"] = False
    return result


if __name__ == "__main__":
    if sys.argv[1:] == ["--worker"]:
        print(json.dumps(inspect_word(json.load(sys.stdin.buffer))))
    else:
        sys.exit(main())
