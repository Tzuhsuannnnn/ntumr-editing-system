from io import BytesIO

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock


def _rich_text_runs(value, default_font=None):
    if not isinstance(value, CellRichText):
        text = "" if value is None else str(value)
        return [{
            "text": text,
            "italic": False,
            "underline": bool(getattr(default_font, "underline", None)),
        }]

    runs = []
    for item in value:
        if isinstance(item, TextBlock):
            runs.append({
                "text": item.text,
                "italic": bool(item.font.i),
                "underline": bool(item.font.u)
                or bool(getattr(default_font, "underline", None)),
            })
        else:
            runs.append({
                "text": str(item),
                "italic": False,
                "underline": bool(getattr(default_font, "underline", None)),
            })
    return runs


def load_reference_rich_text(file_bytes, column_name, sheet_name=None):
    """Load per-cell rich-text runs without changing pandas' tabular values."""
    try:
        workbook = load_workbook(
            BytesIO(file_bytes),
            read_only=False,
            data_only=False,
            rich_text=True,
        )
        worksheet = workbook.worksheets[0] if sheet_name is None else workbook[sheet_name]
        headers = {
            cell.value: cell.column
            for cell in worksheet[1]
            if cell.value is not None
        }
        column_index = headers.get(column_name)
        if column_index is None:
            return {}, f"找不到 Reference 欄位：{column_name}"

        runs_by_row = {}
        for row_index in range(2, worksheet.max_row + 1):
            cell = worksheet.cell(row_index, column_index)
            runs_by_row[row_index - 2] = _rich_text_runs(
                cell.value,
                cell.font,
            )
        return runs_by_row, ""
    except Exception as exc:
        return {}, f"讀取 Excel Rich Text 失敗：{exc}"


def _has_italic(runs, start, end):
    position = 0
    covered = False
    for run in runs:
        run_start = position
        run_end = position + len(run["text"])
        overlap_start = max(start, run_start)
        overlap_end = min(end, run_end)
        if overlap_start < overlap_end:
            covered = True
            if not run["italic"]:
                return False
        position = run_end
    return covered


def _range_is_only_target_italic(runs, start, end):
    states = []
    for run in runs:
        states.extend([run["italic"]] * len(run["text"]))

    if end > len(states) or not all(states[start:end]):
        return False
    if start > 0 and states[start - 1]:
        return False
    if end < len(states) and states[end]:
        return False
    return True


def _find_target(raw_text, target):
    if not target:
        return None
    start = raw_text.find(target)
    if start < 0:
        return None
    return start, start + len(target)


def check_italic_formatting(raw_text, runs, doc_type, parsed):
    """Check only the italic spans required by the References rules."""
    if not runs:
        return {
            "status": "NOT_VERIFIABLE",
            "detail": "【斜體 / 格式未核對】Excel 未提供可讀取的 Rich Text 格式。",
        }

    targets = []
    if doc_type == "journal-article":
        targets.append(("期刊名", parsed.get("journal", "")))
    elif doc_type == "book":
        targets.append(("書名", parsed.get("book_title", "")))
        targets.append(("版次資訊", _find_edition(raw_text)))
    elif doc_type == "book-chapter":
        targets.append(("書名", parsed.get("book_title", "")))

    targets = [(label, target) for label, target in targets if target]
    if not targets:
        return {
            "status": "NOT_VERIFIABLE",
            "detail": "【斜體 / 格式未核對】文本未解析到期刊名、書名或篇名，無法定位應斜體的文字範圍。",
        }

    issues = []
    checked = 0
    for label, target in targets:
        target_text = target if isinstance(target, str) else target[0]
        location = target if isinstance(target, tuple) else _find_target(raw_text, target_text)
        if not location:
            continue
        checked += 1
        start, end = location
        if not _range_is_only_target_italic(runs, start, end):
            issues.append(f"{label}應完整使用斜體，且前後相鄰標點不應納入斜體。")

    if issues:
        return {"status": "ISSUE", "detail": "【斜體 / 格式需查核】" + "；".join(issues)}
    if checked == 0:
        return {
            "status": "NOT_VERIFIABLE",
            "detail": "【斜體 / 格式未核對】解析出的期刊名、書名或篇名與原始 Reference 不符，無法定位應斜體的文字範圍。",
        }
    return {"status": "PASS", "detail": "斜體範圍符合文獻細則。"}


def _find_edition(raw_text):
    import re

    match = re.search(
        r"\(\s*\d+(?:st|nd|rd|th)\s+ed\.?\s*\)",
        raw_text,
        flags=re.I,
    )
    if not match:
        return ""
    return match.start(), match.end()
