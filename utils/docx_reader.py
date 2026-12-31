"""讀 Word 稿件與找出 References 範圍，「一致性」和「文獻格式」兩頁共用。"""
import re
from dataclasses import dataclass, field

import regex as reg
from docx import Document
from docx.document import Document as DocumentClass
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from utils.chinese import YEAR_TOKEN


DEFAULT_REFERENCE_HEADING = "參考文獻"
REFERENCE_HEADING_HELP = "例如：參考文獻、References、Bibliography"
DEFAULT_STOP_HEADING = "Author Biography"
STOP_HEADING_HELP = "例如 Author Biography、作者簡介、附錄。留空則自動判斷。"

# 文字可能包在超連結、已插入的修訂、內容控制項裡；已刪除的修訂（w:del）不讀
_RUN_CONTAINERS = {
    qn(tag)
    for tag in (
        "w:hyperlink", "w:ins", "w:moveTo", "w:smartTag",
        "w:sdt", "w:sdtContent", "w:fldSimple",
    )
}


@dataclass
class Entry:
    """Word 裡的一個段落，或表格的一列。"""

    text: str
    page: int
    # [{"text", "italic", "underline"}]，接起來等於 text
    runs: list = field(default_factory=list)


# ============================================================
# 段落與格式
# ============================================================

def _iter_runs(element, paragraph):
    for child in element.iterchildren():
        if child.tag == qn("w:r"):
            yield Run(child, paragraph)
        elif child.tag in _RUN_CONTAINERS:
            yield from _iter_runs(child, paragraph)


def _style_format(style, name):
    """樣式（含上層樣式）設定的斜體或底線；都沒有設定時回傳 None。"""
    while style is not None:
        value = getattr(style.font, name)
        if value is not None:
            return bool(value)
        style = style.base_style
    return None


def _run_format(run, paragraph, name):
    """實際看到的斜體或底線：文字本身的設定優先，其次才是樣式。"""
    direct = getattr(run.font, name)
    if direct is not None:
        return bool(direct)

    character = _style_format(run.style, name)
    from_paragraph = _style_format(paragraph.style, name)

    if name == "italic":
        # Word 規則：字元樣式與段落樣式都是斜體時，會互相抵銷
        return bool(character) != bool(from_paragraph)

    return bool(from_paragraph if character is None else character)


def _strip_runs(runs):
    """去掉頭尾空白，讓文字接起來等於 text.strip()。"""
    runs = [dict(run) for run in runs if run["text"]]

    while runs and not runs[0]["text"].strip():
        runs.pop(0)
    while runs and not runs[-1]["text"].strip():
        runs.pop()
    if runs:
        runs[0]["text"] = runs[0]["text"].lstrip()
        runs[-1]["text"] = runs[-1]["text"].rstrip()

    return runs


def paragraph_runs(paragraph):
    return _strip_runs(
        {
            "text": run.text,
            "italic": _run_format(run, paragraph, "italic"),
            "underline": _run_format(run, paragraph, "underline"),
        }
        for run in _iter_runs(paragraph._p, paragraph)
    )


def _join_runs(groups, separator):
    joined = []
    for group in groups:
        if not group:
            continue
        if joined:
            joined.append(
                {"text": separator, "italic": False, "underline": False}
            )
        joined.extend(group)
    return joined


# ============================================================
# 讀取 Word
# ============================================================

def iter_block_items(parent):

    if isinstance(parent, DocumentClass):
        parent_element = parent.element.body
    else:
        parent_element = parent._tc

    yield from _iter_blocks(parent_element, parent)


def _iter_blocks(element, parent):
    for child in element.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)
        elif child.tag in (qn("w:sdt"), qn("w:sdtContent")):
            # Word 內建的書目、文獻管理軟體會把文獻清單放在內容控制項裡
            yield from _iter_blocks(child, parent)


def count_page_breaks(block):

    count = 0

    for element in block._element.iter():

        if element.tag == qn("w:lastRenderedPageBreak"):
            count += 1

        elif (
            element.tag == qn("w:br")
            and element.get(qn("w:type")) == "page"
        ):
            count += 1

    return count


def read_entries(uploaded_file):
    """讀出每個段落（表格則是每一列）的文字、頁碼與格式。"""

    doc = Document(uploaded_file)
    entries = []
    page_number = 1

    for block in iter_block_items(doc):

        if isinstance(block, Paragraph):
            rows = [paragraph_runs(block)]
        else:
            rows = [
                _join_runs(
                    (
                        _join_runs(map(paragraph_runs, cell.paragraphs), " ")
                        for cell in row.cells
                    ),
                    " | ",
                )
                for row in block.rows
            ]

        for runs in rows:
            text = "".join(run["text"] for run in runs)
            if text:
                entries.append(Entry(text, page_number, runs))

        page_number += count_page_breaks(block)

    return entries


def read_docx(uploaded_file):
    """回傳 (每段文字, 每段頁碼)。"""

    entries = read_entries(uploaded_file)

    return (
        [entry.text for entry in entries],
        [entry.page for entry in entries],
    )


# ============================================================
# References 範圍
# ============================================================

def find_reference_section(paragraphs, custom_heading):

    candidates = [
        custom_heading,
        "參考文獻",
        "References",
        "Reference",
        "Bibliography",
    ]

    candidates = [
        x.strip().lower().replace(" ", "")
        for x in candidates
        if x and x.strip()
    ]

    for i, p in enumerate(paragraphs):

        cleaned = p.strip().lower().replace(" ", "")

        # 可抓：參考文獻、伍、參考文獻、References
        if any(cleaned.endswith(heading) for heading in candidates):
            return i

    return None


def find_reference_end(paragraphs, start_index, custom_stop):

    auto_stops = [
        custom_stop,
        "Author Biography",
        "About the author",
        "作者簡介",
        "作者介紹",
        "Appendix",
        "附錄",
    ]

    auto_stops = tuple(
        x.strip().lower()
        for x in auto_stops
        if x and x.strip()
    )

    for i in range(start_index + 1, len(paragraphs)):

        if paragraphs[i].strip().lower().startswith(auto_stops):
            return i

    return len(paragraphs)


def reference_entries(entries, reference_heading, stop_heading):
    """取出 References 標題之後的每一筆；找不到標題時回傳 None。"""

    texts = [entry.text for entry in entries]
    start = find_reference_section(texts, reference_heading)

    if start is None:
        return None

    return entries[start + 1:find_reference_end(texts, start, stop_heading)]


# ============================================================
# 分段是否可疑
# ============================================================

_YEAR = rf"(?:{YEAR_TOKEN}|in\s+press)"
_YEAR_PATTERN = reg.compile(_YEAR, flags=reg.I)
_INITIALS = r"(?:\p{Lu}\.[\s\-‐‑]*)+"
_AUTHOR = rf"\p{{Lu}}[\p{{L}}'’\-‐‑ ]*,\s*{_INITIALS}"
# 第一個年份之後，又出現「作者＋年份」
_SECOND_REFERENCE_PATTERN = reg.compile(
    rf"(?:\s|(?<=[.。]))"
    rf"(?:{_AUTHOR}(?:,?\s*(?:and\s+|&\s*)?{_AUTHOR})*"
    rf"[(（]?{_YEAR}[a-z]?[)）]?\."
    rf"|(?<=[.。]\s*)[\p{{Han}}、]{{2,30}}[，,]\s*{_YEAR}[，,])"
)
_DOI_PATTERN = re.compile(r"doi\.org/(10\.\S+)", flags=re.I)


def segmentation_warnings(text):
    """這一段可能不是剛好一筆文獻時，回傳提醒文字。"""

    warnings = []
    year = _YEAR_PATTERN.search(text)

    if not year:
        warnings.append("沒有年份，可能是上一筆被切斷的後半段，或不是文獻")
    elif (
        _SECOND_REFERENCE_PATTERN.search(text, year.end())
        or len({doi.rstrip(".,;").lower()
                for doi in _DOI_PATTERN.findall(text)}) > 1
    ):
        warnings.append("這一段可能有兩筆文獻")

    if "\n" in text:
        warnings.append("段落中有換行")

    return "；".join(warnings)
