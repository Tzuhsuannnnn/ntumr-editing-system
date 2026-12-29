import streamlit as st
import pandas as pd
import regex as reg
from pathlib import Path

from docx import Document
from docx.document import Document as DocumentClass
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.oxml.ns import qn
from io import BytesIO
from collections import defaultdict, Counter
from unidecode import unidecode
import importlib.util

from utils.chinese import (
    extract_chinese_citations,
    normalize_chinese_author,
    parse_chinese_reference,
)
from utils.lang import is_chinese, reference_author_part
from utils.page_text import (
    CONSISTENCY_DESCRIPTION,
    CONSISTENCY_ICON,
    CONSISTENCY_NAME,
    CONSISTENCY_TITLE,
)


content_checker_path = (
    Path(__file__).resolve().parent
    / "3_content_checker.py"
)
content_checker_spec = (
    importlib.util.spec_from_file_location(
        "content_checker",
        content_checker_path,
    )
)
content_checker_module = (
    importlib.util.module_from_spec(
        content_checker_spec
    )
)
content_checker_spec.loader.exec_module(
    content_checker_module
)


# ============================================================
# Page
# ============================================================

st.set_page_config(
    page_title=CONSISTENCY_NAME,
    layout="wide"
)

st.page_link("app.py", label="回首頁", icon="🏠")
st.title(f"{CONSISTENCY_ICON} {CONSISTENCY_TITLE}")

st.markdown(CONSISTENCY_DESCRIPTION)
st.caption("請上傳 .docx 檔，目前版本以 Author–Year citation style 為主。")


# ============================================================
# Upload
# ============================================================

uploaded_file = st.file_uploader(
    "上傳論文全文 Word 檔案",
    type=["docx"]
)


# ============================================================
# Sidebar
# ============================================================

st.sidebar.header("⚙️ 文件設定")

reference_heading = st.sidebar.text_input(
    "References 章節標題",
    value="參考文獻",
    help="例如：參考文獻、References、Bibliography"
)

stop_heading = st.sidebar.text_input(
    "References 結束標題（可留空）",
    value="Author Biography",
    help="例如 Author Biography、作者簡介、附錄。留空則自動判斷。"
)


# ============================================================
# Text normalization
# ============================================================

def normalize_name(text):

    text = str(text)
    text = text.replace("’", "'").replace("‘", "'")
    text = unidecode(text)
    text = text.lower().strip()
    return reg.sub(r"\s+", " ", text)


def normalize_year(year):
    return str(year).lower().strip()


def extract_citation_years(year_text):
    return [
        normalize_year(year)
        for year in reg.findall(
            r"(?:19|20)\d{2}[a-z]?",
            str(year_text),
            flags=reg.I,
        )
    ]


def base_year(year):
    m = reg.match(r"\d{4}", str(year))
    return m.group(0) if m else str(year)


# ============================================================
# DOCX extraction
# ============================================================

def read_docx(uploaded_file):

    doc = Document(uploaded_file)
    paragraphs = []
    page_numbers = []
    page_number = 1

    for block in iter_block_items(doc):

        page_breaks = count_page_breaks(block)

        if isinstance(block, Paragraph):
            text = block.text.strip()
            if text:
                paragraphs.append(text)
                page_numbers.append(page_number)

        elif isinstance(block, Table):
            for row in block.rows:
                cells = []
                for cell in row.cells:
                    cell_text = " ".join(
                        p.text.strip()
                        for p in cell.paragraphs
                        if p.text.strip()
                    )
                    if cell_text:
                        cells.append(cell_text)
                if cells:
                    paragraphs.append(" | ".join(cells))
                    page_numbers.append(page_number)

        page_number += page_breaks

    return paragraphs, page_numbers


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


def iter_block_items(parent):

    if isinstance(parent, DocumentClass):
        parent_element = parent.element.body

    else:
        parent_element = parent._tc

    for child in parent_element.iterchildren():

        if isinstance(child, CT_P):
            yield Paragraph(child, parent)

        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def is_author_omission(text):

    return bool(
        reg.fullmatch(
            r"[\s._\-…]+",
            str(text).strip(),
        )
    )


def extract_reference_authors(authors_block):

    cleaned_block = authors_block.strip(" .(,;")

    authors = []

    author_chunks = reg.split(
        r"\s+(?:and|&|與)\s+|\s*;\s*",
        cleaned_block,
        flags=reg.I,
    )

    for chunk in author_chunks:
        chunk = chunk.strip(" .")

        if not chunk:
            continue

        author_matches = reg.findall(
            r"(?:^|,\s*)"
            r"(?P<family>[^,]+?)"
            r"\s*,\s*"
            r"(?:"
            r"[A-ZÀ-ÖØ-Þ]\.\s*|"
            r"[A-ZÀ-ÖØ-Þ](?=\s|$|[,&;])"
            r"){1,8}"
            r"(?=,|$)",
            chunk,
            flags=reg.I,
        )

        if author_matches:
            families = author_matches
        elif "," in chunk:
            families = [chunk.split(",", 1)[0].strip()]
        else:
            families = [chunk.strip()]

        for family in families:
            family = reg.sub(
                r"^(?:and|&|與)\s+",
                "",
                family,
                flags=reg.I,
            ).strip(" .")

            if family:
                authors.append(family)

    return authors


def extract_first_author_initials(authors_block):

    match = reg.match(
        r"\s*[^,]+\s*,\s*(?P<initials>"
        r"(?:"
        r"[A-ZÀ-ÖØ-Þ]\.\s*|"
        r"[A-ZÀ-ÖØ-Þ](?=\s|$|[,&;])"
        r"){1,4}"
        r")",
        authors_block,
        flags=reg.I,
    )

    if not match:
        return ""

    return normalize_name(
        reg.sub(
            r"[^a-zà-öø-ÿ]",
            "",
            match.group("initials"),
            flags=reg.I,
        )
    )


def extract_reference_author_records(authors_block):

    records = []

    pending_surname = None

    authors_block = reg.sub(
        r"\s+(?:and|&|與)\s+",
        ", ",
        authors_block,
        flags=reg.I,
    )

    for block in reg.split(
        r"\s*,\s*|\s*;\s*",
        authors_block,
        flags=reg.I,
    ):
        block = block.strip()

        if not block:
            continue

        if reg.fullmatch(
            r"et\s+al\.?",
            block,
            flags=reg.I,
        ):
            continue

        if reg.fullmatch(
            r"(?:"
            r"[A-ZÀ-ÖØ-Þ]\.\s*|"
            r"[A-ZÀ-ÖØ-Þ](?=\s|$)"
            r"){1,8}",
            block,
            flags=reg.I,
        ):
            if pending_surname:
                records.append(
                    {
                        "Surname": normalize_name(
                            pending_surname
                        ),
                        "Initials": normalize_name(
                            reg.sub(
                                r"[^a-zà-öø-ÿ]",
                                "",
                                block,
                                flags=reg.I,
                            )
                        ),
                    }
                )
                pending_surname = None
            continue

        if pending_surname:
            records.append(
                {
                    "Surname": normalize_name(
                        pending_surname
                    ),
                    "Initials": "",
                }
            )

        pending_surname = reg.sub(
            r"^(?:and|&|與)\s+",
            "",
            block,
            flags=reg.I,
        )

    if pending_surname:
        records.append(
            {
                "Surname": normalize_name(
                    pending_surname
                ),
                "Initials": "",
            }
        )

    if records:
        return records

    return [
        {
            "Surname": normalize_name(author),
            "Initials": "",
        }
        for author in extract_reference_authors(
            authors_block
        )
    ]


def author_records_match(
    citation_records,
    reference_records,
    allow_prefix=False,
):

    if not allow_prefix and (
        len(citation_records)
        != len(reference_records)
    ):
        return False

    if allow_prefix and (
        len(citation_records)
        > len(reference_records)
    ):
        return False

    for citation, reference in zip(
        citation_records,
        reference_records,
    ):
        if citation["Surname"] != reference["Surname"]:
            return False

        if (
            citation.get("Initials")
            and citation["Initials"]
            != reference.get("Initials", "")
        ):
            return False

    return True


# ============================================================
# Detect References section
# ============================================================

def find_reference_section(
    paragraphs,
    custom_heading
):

    candidates = [
        custom_heading,
        "參考文獻",
        "References",
        "Reference",
        "Bibliography"
    ]

    candidates = [
        x.strip().lower()
        for x in candidates
        if x and x.strip()
    ]

    for i, p in enumerate(paragraphs):

        cleaned = (
            p.strip()
            .lower()
            .replace(" ", "")
        )

        for heading in candidates:

            h = heading.replace(
                " ",
                ""
            )

            # 可抓：
            # 參考文獻
            # 伍、參考文獻
            # References
            if (
                cleaned == h
                or cleaned.endswith(h)
            ):

                return i

    return None


def find_reference_end(
    paragraphs,
    start_index,
    custom_stop
):

    auto_stops = [
        custom_stop,
        "Author Biography",
        "作者簡介",
        "作者介紹",
        "Appendix",
        "附錄"
    ]

    auto_stops = [
        x.strip().lower()
        for x in auto_stops
        if x and x.strip()
    ]

    for i in range(
        start_index + 1,
        len(paragraphs)
    ):

        text = paragraphs[i].strip().lower()

        for stop in auto_stops:

            if (
                text == stop
                or text.startswith(stop)
            ):

                return i

    return len(paragraphs)


# ============================================================
# Parse Reference entries
# ============================================================

YEAR_PATTERN = reg.compile(
    r"(?<!\d)((?:19|20)\d{2}[a-z]?)\b",
    flags=reg.I
)


def parse_reference_entry(
    text,
    reference_number,
    inherited_authors_block=""
):

    year_match = YEAR_PATTERN.search(
        text
    )

    if not year_match:

        return None

    year = normalize_year(
        year_match.group(1)
    )

    # 年份之前視為 authors block
    authors_block = (
        text[:year_match.start()]
        .strip(" .(,;")
    )

    authors_block = reg.sub(
        r"^\s*(?:\[\s*\d+\s*\]|\d+[.)]?)(?:\s*\|\s*|\s+)",
        "",
        authors_block,
        count=1,
    )

    if is_author_omission(authors_block):

        if not inherited_authors_block:
            return None

        authors_block = inherited_authors_block

    # 你的 Reference 格式：
    #
    # Abbey, J. D., Kleber, R., ...
    #
    # 因此第一個逗號前就是 first author surname

    first_author = (
        authors_block
        .split(",", 1)[0]
        .strip()
    )

    if not first_author:

        return None

    authors = extract_reference_authors(
        authors_block
    )

    if not authors:
        authors = [first_author]

    first_author_initials = (
        extract_first_author_initials(
            authors_block
        )
    )

    author_records = (
        extract_reference_author_records(
            authors_block
        )
    )

    if not author_records:
        author_records = [
            {
                "Surname": normalize_name(
                    first_author
                ),
                "Initials": first_author_initials,
            }
        ]

    author_norm = normalize_name(
        first_author
    )

    citation_key = (
        author_norm,
        year
    )

    authors_key = tuple(
        normalize_name(author)
        for author in authors
    )

    duplicate_key = (
        authors_key,
        year
    )

    return {
        "Reference No.": reference_number,
        "First Author": first_author,
        "First Author Initials": first_author_initials,
        "Author Normalized": author_norm,
        "Year": year,
        "Authors": author_records,
        "Author Surnames": authors,
        "Author Records": author_records,
        "Uses Et Al": bool(
            reg.search(
                r"\bet\s+al\.?\b",
                authors_block,
                flags=reg.I,
            )
        ),
        "Authors Block": authors_block,
        "Citation Key": citation_key,
        "Duplicate Key": duplicate_key,
        "Key": citation_key,
        "Reference": text
    }


def parse_reference_list(
    reference_paragraphs
):

    parsed = []
    unparsed = []
    previous_authors_block = ""

    for i, text in enumerate(
        reference_paragraphs,
        start=1
    ):

        author_part = reference_author_part(text)
        if is_chinese(author_part):
            item = parse_chinese_reference_entry(text, i)
        else:
            item = parse_reference_entry(
                text,
                i,
                inherited_authors_block=previous_authors_block
            )

        if item:

            parsed.append(
                item
            )

            if item.get("Language") != "chinese":
                previous_authors_block = item[
                    "Authors Block"
                ]

        else:

            unparsed.append(
                {
                    "Reference No.": i,
                    "Text": text
                }
            )

    return parsed, unparsed


def parse_chinese_reference_entry(text, reference_number):
    parsed = parse_chinese_reference(text)
    if not parsed:
        return None

    authors = parsed["authors"]
    normalized_authors = [
        normalize_chinese_author(author)
        for author in authors
    ]
    author_records = [
        {"Surname": author, "Initials": ""}
        for author in normalized_authors
    ]
    authors_block = reference_author_part(text).strip(
        " \t\r\n.,，、;；:：()（）"
    )
    citation_key = (normalized_authors[0], parsed["year"])

    return {
        "Reference No.": reference_number,
        "First Author": authors[0],
        "First Author Initials": "",
        "Author Normalized": normalized_authors[0],
        "Year": parsed["year"],
        "Year Raw": parsed["year_raw"],
        "Authors": author_records,
        "Author Surnames": authors,
        "Author Records": author_records,
        "Chinese Authors": authors,
        "Uses Et Al": False,
        "Authors Block": authors_block,
        "Citation Key": citation_key,
        "Duplicate Key": (tuple(normalized_authors), parsed["year"]),
        "Key": citation_key,
        "Reference": parsed["raw"],
        "Language": "chinese",
    }


# ============================================================
# Build author alias dictionary
# ============================================================

def build_author_aliases(
    references
):

    alias_map = defaultdict(set)

    display_name = {}

    for ref in references:
        if ref.get("Language") == "chinese":
            continue

        canonical = ref[
            "Author Normalized"
        ]

        display_name[
            canonical
        ] = ref[
            "First Author"
        ]

        # 完整 surname
        alias_map[
            canonical
        ].add(
            canonical
        )

        # 處理：
        # Berry Jaeker -> Jaeker
        # de Vries     -> Vries
        tokens = canonical.split()

        if len(tokens) > 1:

            alias_map[
                tokens[-1]
            ].add(
                canonical
            )

    return (
        alias_map,
        display_name
    )


# ============================================================
# Resolve known author
# ============================================================

def resolve_known_author(
    text,
    alias_map,
    display_name
):

    normalized_text = normalize_name(
        text
    )

    aliases = sorted(
        alias_map.keys(),
        key=len,
        reverse=True
    )

    candidates = []

    for alias in aliases:

        pattern = (
            rf"(?<![a-z])"
            rf"{reg.escape(alias)}"
            rf"(?![a-z])"
        )

        for match in reg.finditer(
            pattern,
            normalized_text
        ):

            candidates.append(
                (
                    match.start(),
                    -len(alias),
                    alias
                )
            )

    if not candidates:

        return None, None

    candidates.sort()

    for _, _, alias in candidates:

        canonical_names = (
            alias_map[alias]
        )

        if len(
            canonical_names
        ) == 1:

            canonical = next(
                iter(
                    canonical_names
                )
            )

            return (
                display_name[
                    canonical
                ],
                canonical
            )

        # 如果 alias 本身就是 canonical
        if alias in canonical_names:

            return (
                display_name[
                    alias
                ],
                alias
            )

    return None, None


# ============================================================
# Generic surname extraction
# ============================================================

LATIN_SURNAME = reg.compile(
    r"\p{Latin}+"
    r"(?:['’\-]\p{Latin}+)*"
)


def generic_first_author(
    author_text
):

    # 切開：
    # Smith 等人
    # Smith 與 Jones
    # Smith and Jones
    # Smith et al.
    first_part = reg.split(
        r"\s+(?:"
        r"等人|"
        r"與|"
        r"and|"
        r"&|"
        r"et\s+al\.?"
        r")\s*",
        author_text,
        maxsplit=1,
        flags=reg.I
    )[0]

    tokens = LATIN_SURNAME.findall(
        first_part
    )

    if not tokens:
        return None

    # 如果前面有中文：
    # 「如Yilmaz」
    # 「由Kong」
    #
    # 最後一個 Latin token 才是 surname
    return tokens[-1]


def extract_citation_first_author(author_text):

    first_part = reg.split(
        r"\s+(?:"
        r"等人|"
        r"與|"
        r"and|"
        r"&|"
        r"et\s+al\.?"
        r")\s*",
        author_text,
        maxsplit=1,
        flags=reg.I
    )[0]

    return first_part.strip(" ,，")


def extract_citation_first_initials(author_text):

    first_part = reg.split(
        r"\s+(?:"
        r"等人|"
        r"與|"
        r"and|"
        r"&|"
        r"et\s+al\.?"
        r")\s*",
        str(author_text),
        maxsplit=1,
        flags=reg.I,
    )[0]

    match = reg.search(
        r",\s*(?P<initials>"
        r"(?:"
        r"[A-ZÀ-ÖØ-Þ]\.\s*"
        r"){1,4}"
        r")",
        first_part.strip(" ,，"),
        flags=reg.I,
    )

    if not match:
        return ""

    return normalize_name(
        reg.sub(
            r"[^a-zà-öø-ÿ]",
            "",
            match.group("initials"),
            flags=reg.I,
        )
    )


def extract_citation_author_sequence(author_text):

    text = str(author_text).strip()

    text = reg.sub(
        r"\s*[（(]?\s*(?:19|20)\d{2}[a-z]?\s*[）)]?\s*$",
        "",
        text,
        flags=reg.I,
    ).strip(" ,.;:，；。()（）")

    text = reg.sub(
        r"['’]s\s*$",
        "",
        text,
        flags=reg.I,
    ).strip()

    if reg.search(
        r"\bet\s+al\.?\b|等人",
        text,
        flags=reg.I,
    ):
        text = reg.split(
            r"\s+et\s+al\.?\b|等人",
            text,
            maxsplit=1,
            flags=reg.I,
        )[0].strip(" ,.;:，；。")

        author_blocks = reg.split(
            r"\s*,\s*",
            text,
        )

        sequence = []

        for block in author_blocks:
            block = block.strip(" ,.;:，；。")

            if not block or reg.fullmatch(
                r"[A-ZÀ-ÖØ-Þ]\.?",
                block,
                flags=reg.I,
            ):
                continue

            normalized_surname = normalize_name(
                block
            )

            if normalized_surname:
                sequence.append(
                    normalized_surname
                )

        return tuple(sequence)

    text = reg.sub(
        r"\s*,?\s+(?:and|與|&)\s+",
        ", ",
        text,
        flags=reg.I,
    )

    author_blocks = reg.split(
        r"\s*,\s*|\s*;\s*",
        text,
        flags=reg.I,
    )

    sequence = []

    for block in author_blocks:
        block = block.strip(" ,.;:，；。")

        if not block:
            continue

        block = reg.sub(
            r"^(?:and|與|&)\s+",
            "",
            block,
            flags=reg.I,
        ).strip()

        if reg.fullmatch(
            r"[A-ZÀ-ÖØ-Þ]\.?",
            block,
            flags=reg.I,
        ):
            continue

        if "," in block:
            surname = block.split(",", 1)[0].strip()
        else:
            surname = block

        normalized_surname = normalize_name(surname)

        if normalized_surname:
            sequence.append(normalized_surname)

    return tuple(sequence)


def extract_citation_author_records(author_text):

    text = str(author_text).strip()

    text = reg.sub(
        r"\s*[（(]?\s*(?:19|20)\d{2}[a-z]?\s*[）)]?\s*$",
        "",
        text,
        flags=reg.I,
    ).strip(" ,.;:，；。()（）")

    text = reg.split(
        r"\s+et\s+al\.?\b|等人",
        text,
        maxsplit=1,
        flags=reg.I,
    )[0]

    text = reg.sub(
        r"\s*,?\s+(?:and|與|&)\s+",
        ", ",
        text,
        flags=reg.I,
    )

    records = []
    pending_initials = ""

    for block in reg.split(
        r"\s*,\s*|\s*;\s*",
        text,
        flags=reg.I,
    ):
        block = block.strip(" ,;:，；。()（）")

        if not block:
            continue

        if reg.fullmatch(
            r"(?:[A-ZÀ-ÖØ-Þ]\.\s*){1,8}",
            block,
            flags=reg.I,
        ):
            pending_initials = normalize_name(
                reg.sub(
                    r"[^a-zà-öø-ÿ]",
                    "",
                    block,
                    flags=reg.I,
                )
            )
            if records:
                records[-1]["Initials"] = (
                    pending_initials
                )
            pending_initials = ""
            continue

        records.append(
            {
                "Surname": normalize_name(
                    block.strip(" .")
                ),
                "Initials": "",
            }
        )

    return records


def detect_author(
    text,
    alias_map,
    display_name
):

    # 先用 References 已知作者
    display, canonical = (
        resolve_known_author(
            text,
            alias_map,
            display_name
        )
    )

    if display:

        return (
            display,
            canonical
        )

    # 找不到才 generic fallback
    generic = generic_first_author(
        text
    )

    if not generic:

        return None, None

    return (
        generic,
        normalize_name(
            generic
        )
    )


# ============================================================
# Context excerpt
# ============================================================

def make_excerpt(
    paragraph,
    search_text,
    window=90
):

    position = paragraph.find(
        search_text
    )

    if position == -1:

        return paragraph[:250]

    start = max(
        0,
        position - window
    )

    end = min(
        len(paragraph),
        position
        + len(search_text)
        + window
    )

    excerpt = paragraph[
        start:end
    ]

    if start > 0:
        excerpt = "…" + excerpt

    if end < len(paragraph):
        excerpt += "…"

    return excerpt


# ============================================================
# Citation extraction
# ============================================================

def extract_citations(
    body_paragraphs,
    references,
    body_page_numbers=None
):

    alias_map, display_name = (
        build_author_aliases(
            references
        )
    )

    citations = []

    if body_page_numbers is None:
        body_page_numbers = [
            number
            for number in range(
                1,
                len(body_paragraphs) + 1
            )
        ]

    def page_for(paragraph_number):

        index = paragraph_number - 1

        if index < len(body_page_numbers):
            return body_page_numbers[index]

        return paragraph_number

    # --------------------------------------------------------
    # Known first authors 用於 narrative citations
    # --------------------------------------------------------

    known_authors = sorted(
        {
            r["First Author"]
            for r in references
            if r.get("Language") != "chinese"
        },
        key=len,
        reverse=True
    )
    known_chinese_authors = sorted(
        {
            author
            for reference in references
            if reference.get("Language") == "chinese"
            for author in reference.get("Chinese Authors", [])
        },
        key=len,
        reverse=True,
    )

    known_alt = "|".join(
        reg.escape(x)
        for x in known_authors
    )

    # 第二作者 expression
    second_author_name = (
        r"\p{Latin}+"
        r"(?:['’\-]\p{Latin}+)*"
        r"(?:\s+\p{Latin}+"
        r"(?:['’\-]\p{Latin}+)*){0,2}"
    )

    second_author = (
        rf"{second_author_name}"
        rf"(?:\s*,\s*"
        rf"(?:[A-ZÀ-ÖØ-Þ]\.?\s*){{1,4}})?"
    )

    coauthor_list = (
        rf"{second_author}"
        rf"(?:\s*,\s*{second_author})*"
        rf"\s*,?\s*(?:and|&)\s+{second_author}"
    )

    chinese_coauthor_list = (
        rf"{second_author}"
        rf"(?:\s+與\s+{second_author})*"
    )

    coauthor_expression = (
        rf"(?:"
        rf"等人|"
        rf"et\s+al\.?|"
        rf"{second_author}"
        rf"(?:\s*,\s*{second_author})*"
        rf"\s*,?\s+et\s+al\.?|"
        rf"與\s+{chinese_coauthor_list}|"
        rf"and\s+{second_author}|"
        rf"&\s+{second_author}|"
        rf"{coauthor_list}"
        rf")"
    )

    possessive_suffix = r"(?:['’]s)?"

    # --------------------------------------------------------
    # Narrative known-author regex
    #
    # Fisher (2007)
    # Atasu 等人 (2020)
    # Mišić 與 Perakis (2020)
    # --------------------------------------------------------

    if known_alt:

        known_narrative_pattern = reg.compile(
            rf"(?<!\p{{Latin}})"
            rf"(?P<author>{known_alt})"
            rf"(?!\p{{Latin}})"
            rf"(?:\s*,\s*(?P<initials>(?:[A-ZÀ-ÖØ-Þ]\.?\s*){{1,4}}))?"
            rf"(?:\s*,?\s*{coauthor_expression})?"
            rf"{possessive_suffix}"
            # 容許括號前多打一個逗號（Smith, (2020)），讀進來後由內文格式第 8 條提示
            rf"(?:\s*[,，])?"
            rf"\s*"
            rf"[（(]"
            rf"\s*"
            rf"(?P<years>"
            rf"(?:19|20)\d{{2}}[a-z]?"
            rf"(?:\s*,\s*(?:19|20)\d{{2}}[a-z]?)*"
            rf")"
            rf"\s*"
            rf"[）)]",
            flags=reg.I
        )

    else:

        known_narrative_pattern = None

    # --------------------------------------------------------
    # Generic narrative fallback
    # --------------------------------------------------------

    generic_narrative_pattern = reg.compile(
        rf"(?<!\p{{Latin}})"
        rf"(?P<author>"
        rf"\p{{Latin}}+"
        rf"(?:['’\-]\p{{Latin}}+)*"
        rf")"
        rf"(?!\p{{Latin}})"
        rf"(?:\s*,\s*(?P<initials>(?:[A-ZÀ-ÖØ-Þ]\.?\s*){{1,4}}))?"
        rf"(?:\s*,?\s*{coauthor_expression})?"
        rf"{possessive_suffix}"
            # 容許括號前多打一個逗號（Smith, (2020)），讀進來後由內文格式第 8 條提示
            rf"(?:\s*[,，])?"
        rf"\s*"
        rf"[（(]"
        rf"\s*"
        rf"(?P<years>"
        rf"(?:19|20)\d{{2}}[a-z]?"
        rf"(?:\s*,\s*(?:19|20)\d{{2}}[a-z]?)*"
        rf")"
        rf"\s*"
        rf"[）)]",
        flags=reg.I
    )

    # ========================================================
    # Paragraph by paragraph
    # ========================================================

    for paragraph_number, paragraph in enumerate(
        body_paragraphs,
        start=1
    ):

        occupied_spans = []

        # ====================================================
        # A. Parenthetical citations
        #
        # (Atasu 等人，2020；Dai 等人，2020)
        # (Mišić 與 Perakis，2020)
        # ====================================================

        parentheses = reg.finditer(
            r"[（(]"
            r"([^（）()]*(?:19|20)\d{2}[a-z]?[^（）()]*)"
            r"[）)]",
            paragraph,
            flags=reg.I
        )

        for match in parentheses:

            content = match.group(1)

            # 分割多篇引用
            segments = reg.split(
                r"[；;]",
                content
            )

            segment_offset = 0

            for segment in segments:

                year_match = YEAR_PATTERN.search(
                    segment
                )

                if not year_match:
                    segment_offset += len(segment) + 1
                    continue

                before_year = (
                    segment[
                        :year_match.start()
                    ].strip()
                )

                if is_chinese(before_year):
                    segment_offset += len(segment) + 1
                    continue

                # 若是：
                # Fisher (2007)
                #
                # 括號裡只有 2007
                # 這裡不處理，交給 narrative
                if not reg.search(
                    r"\p{Latin}",
                    before_year
                ):

                    segment_offset += len(segment) + 1
                    continue

                candidate_author = (
                    extract_citation_first_author(
                        before_year
                    )
                )

                if not candidate_author:
                    segment_offset += len(segment) + 1
                    continue

                first_author, author_norm = (
                    detect_author(
                        candidate_author,
                        alias_map,
                        display_name
                    )
                )

                if not first_author:
                    segment_offset += len(segment) + 1
                    continue

                year = normalize_year(
                    year_match.group(1)
                )

                first_author_initials = (
                    extract_citation_first_initials(
                        before_year
                    )
                )

                citation_key = (
                    author_norm,
                    year
                )

                author_sequence = (
                    extract_citation_author_sequence(
                        before_year
                    )
                )

                citations.append(
                    {
                        "Paragraph": paragraph_number,
                        "Position": match.start(1) + segment_offset,
                        "Page": page_for(paragraph_number),
                        "Citation Type": "Parenthetical",
                        "Citation": segment.strip(),
                        "Citation in Text": match.group(0),
                        "First Author": first_author,
                        "First Author Initials": first_author_initials,
                        "Author Normalized": author_norm,
                        "Author Sequence": author_sequence,
                        "Author Records":
                            extract_citation_author_records(
                                before_year
                            ),
                        "Uses Et Al": bool(
                            reg.search(
                                r"\bet\s+al\.?\b|等人",
                                segment,
                                flags=reg.I,
                            )
                        ),
                        "Year": year,
                        "Key": citation_key,
                        "Context": make_excerpt(
                            paragraph,
                            match.group(0)
                        )
                    }
                )

                segment_offset += len(segment) + 1

        # ====================================================
        # B. Narrative citations — known authors
        # ====================================================

        if known_narrative_pattern:

            for match in (
                known_narrative_pattern
                .finditer(
                    paragraph
                )
            ):

                first_author, author_norm = (
                    detect_author(
                        match.group(
                            "author"
                        ),
                        alias_map,
                        display_name
                    )
                )

                if not first_author:
                    continue

                for year in extract_citation_years(
                    match.group("years")
                ):
                    first_author_initials = (
                        extract_citation_first_initials(
                            reg.split(
                                r"[（(]",
                                match.group(0),
                                maxsplit=1,
                            )[0]
                        )
                    )
                    author_sequence = (
                        extract_citation_author_sequence(
                            reg.split(
                                r"[（(]",
                                match.group(0),
                                maxsplit=1,
                            )[0]
                        )
                    )

                    citations.append(
                        {
                            "Paragraph": paragraph_number,
                            "Position": match.start(),
                            "Page": page_for(paragraph_number),
                            "Citation Type": "Narrative",
                            "Citation": match.group(0),
                            "Citation in Text": match.group(0),
                            "First Author": first_author,
                            "First Author Initials": first_author_initials,
                            "Author Normalized": author_norm,
                            "Author Sequence": author_sequence,
                            "Author Records":
                                extract_citation_author_records(
                                    match.group(0).split(
                                        "(", 1
                                    )[0]
                                ),
                            "Uses Et Al": bool(
                                reg.search(
                                    r"\bet\s+al\.?\b|等人",
                                    match.group(0),
                                    flags=reg.I,
                                )
                            ),
                            "Year": year,
                            "Key": (
                                author_norm,
                                year
                            ),
                            "Context": make_excerpt(
                                paragraph,
                                match.group(0)
                            )
                        }
                    )

                occupied_spans.append(
                    (
                        match.start(),
                        match.end()
                    )
                )

        # ====================================================
        # C. Narrative citations — generic fallback
        # ====================================================

        for match in (
            generic_narrative_pattern
            .finditer(
                paragraph
            )
        ):

            # 已被 known pattern 抓過
            overlap = any(
                not (
                    match.end() <= start
                    or
                    match.start() >= end
                )
                for start, end
                in occupied_spans
            )

            if overlap:
                continue

            first_author, author_norm = (
                detect_author(
                    match.group(
                        "author"
                    ),
                    alias_map,
                    display_name
                )
            )

            if not first_author:
                continue

            for year in extract_citation_years(
                match.group("years")
            ):
                first_author_initials = (
                    extract_citation_first_initials(
                        reg.split(
                            r"[（(]",
                            match.group(0),
                            maxsplit=1,
                        )[0]
                    )
                )
                author_sequence = (
                    extract_citation_author_sequence(
                        reg.split(
                            r"[（(]",
                            match.group(0),
                            maxsplit=1,
                        )[0]
                    )
                )

                citations.append(
                    {
                        "Paragraph": paragraph_number,
                        "Position": match.start(),
                        "Page": page_for(paragraph_number),
                        "Citation Type": "Narrative",
                        "Citation": match.group(0),
                        "Citation in Text": match.group(0),
                        "First Author": first_author,
                        "First Author Initials": first_author_initials,
                        "Author Normalized": author_norm,
                        "Author Sequence": author_sequence,
                        "Author Records":
                            extract_citation_author_records(
                                match.group(0).split(
                                    "(", 1
                                )[0]
                            ),
                        "Uses Et Al": bool(
                            reg.search(
                                r"\bet\s+al\.?\b|等人",
                                match.group(0),
                                flags=reg.I,
                            )
                        ),
                        "Year": year,
                        "Key": (
                            author_norm,
                            year
                        ),
                        "Context": make_excerpt(
                            paragraph,
                            match.group(0)
                        )
                    }
                )

        for chinese_citation in extract_chinese_citations(
            paragraph,
            known_chinese_authors,
        ):
            authors = chinese_citation["authors"]
            normalized_authors = [
                normalize_chinese_author(author)
                for author in authors
            ]
            author_records = [
                {"Surname": author, "Initials": ""}
                for author in normalized_authors
            ]
            author_normalized = normalized_authors[0]
            year = chinese_citation["year"]
            raw_citation = chinese_citation["raw"]

            citations.append(
                {
                    "Paragraph": paragraph_number,
                    "Position": chinese_citation["position"],
                    "Page": page_for(paragraph_number),
                    "Citation Type": chinese_citation[
                        "citation_type"
                    ],
                    "Citation": raw_citation,
                    "Citation in Text": chinese_citation[
                        "citation_in_text"
                    ],
                    "First Author": authors[0],
                    "First Author Initials": "",
                    "Author Normalized": author_normalized,
                    "Author Sequence": tuple(normalized_authors),
                    "Author Records": author_records,
                    "Uses Et Al": chinese_citation["et_al"],
                    "Year": year,
                    "Key": (author_normalized, year),
                    "Context": make_excerpt(
                        paragraph,
                        chinese_citation["citation_in_text"],
                    ),
                    "Language": "chinese",
                    "Chinese Authors": authors,
                    "Comma Style": chinese_citation["comma"],
                    "Bracket Style": chinese_citation["bracket"],
                }
            )

    # --------------------------------------------------------
    # 去除完全重複 extraction
    # --------------------------------------------------------

    unique = []

    seen = set()

    for item in citations:

        identity = (
            item["Paragraph"],
            item["Citation Type"],
            item["Position"],
            item["Citation"],
            item["Author Normalized"],
            item["Year"]
        )

        if identity in seen:
            continue

        seen.add(
            identity
        )

        unique.append(
            item
        )

    unique.sort(
        key=lambda item: (
            item["Paragraph"],
            item.get("Position", 0),
            item["Citation Type"],
        )
    )

    return unique


# ============================================================
# Build reports
# ============================================================

def resolve_citation(
    citation,
    references
):

    matching_refs = [
        ref
        for ref in references
        if ref["Citation Key"] == citation["Key"]
    ]

    if not matching_refs:
        return {
            "Status": "NO_KEY",
            "Reference": None,
            "Candidates": []
        }

    if citation.get("Language") == "chinese":
        citation_authors = tuple(
            normalize_chinese_author(author)
            for author in citation.get("Chinese Authors", [])
        )
        has_et_al = bool(citation.get("Uses Et Al"))
        eligible_refs = []
        same_first_refs = []

        for ref in matching_refs:
            reference_authors = tuple(
                normalize_chinese_author(author)
                for author in ref.get("Chinese Authors", [])
            )
            if not reference_authors:
                continue
            if reference_authors[0] != citation.get(
                "Author Normalized"
            ):
                continue

            same_first_refs.append(ref)
            if has_et_al:
                if len(reference_authors) >= 3:
                    eligible_refs.append(ref)
            elif citation_authors == reference_authors:
                eligible_refs.append(ref)

        if len(eligible_refs) == 1:
            return {
                "Status": "MATCHED",
                "Reference": eligible_refs[0],
                "Candidates": matching_refs,
            }
        if not eligible_refs and len(same_first_refs) == 1:
            return {
                "Status": "MATCHED",
                "Reference": same_first_refs[0],
                "Candidates": matching_refs,
            }
        return {
            "Status": "AMBIGUOUS",
            "Reference": None,
            "Candidates": matching_refs,
        }

    citation_sequence = tuple(
        author
        for author in citation.get(
            "Author Sequence",
            ()
        )
        if not reg.fullmatch(
            r"[a-z]",
            author,
            flags=reg.I,
        )
    )

    has_et_al = bool(
        reg.search(
            r"\bet\s+al\.?\b|等人",
            citation["Citation"],
            flags=reg.I,
        )
    )

    sequence_matches = []

    for ref in matching_refs:

        reference_records = ref.get(
            "Author Records",
            [
                {
                    "Surname": normalize_name(
                        author
                    ),
                    "Initials": "",
                }
                for author in ref["Authors"]
            ],
        )
        citation_records = citation.get(
            "Author Records",
            [],
        )

        if citation_records:
            is_match = author_records_match(
                citation_records,
                reference_records,
                allow_prefix=(
                    has_et_al
                    and (
                        ref.get(
                            "Uses Et Al",
                            False,
                        )
                        or len(
                            reference_records
                        )
                        > len(citation_records)
                    )
                ),
            )
        elif len(citation_sequence) > 1:
            reference_sequence = tuple(
                record["Surname"]
                for record in reference_records
            )
            is_match = (
                reference_sequence[
                    :len(citation_sequence)
                ] == citation_sequence
                if has_et_al
                else reference_sequence
                == citation_sequence
            )
        else:
            is_match = (
                len(reference_records) == 1
                and reference_records[0]["Surname"]
                == citation.get(
                    "Author Normalized"
                )
            )

        if is_match:
            sequence_matches.append(ref)

    initials = citation.get(
        "First Author Initials",
        ""
    )

    if initials:
        initials_matches = [
            ref
            for ref in matching_refs
            if ref.get(
                "First Author Initials",
                ""
            ) == initials
        ]
    else:
        initials_matches = matching_refs

    if sequence_matches:
        candidates = [
            ref
            for ref in sequence_matches
            if ref in initials_matches
        ]
    else:
        candidates = initials_matches

    candidates_before_et_al = list(candidates)

    if has_et_al:
        candidates = [
            ref
            for ref in candidates
            if (
                ref.get(
                    "Uses Et Al",
                    False,
                )
                or (
                    len(
                        ref.get(
                            "Author Records",
                            ref["Authors"],
                        )
                    )
                    - len(
                        citation.get(
                            "Author Records",
                            citation_sequence,
                        )
                    )
                    > 1
                )
            )
        ]

    if len(candidates) == 1:
        return {
            "Status": "MATCHED",
            "Reference": candidates[0],
            "Candidates": matching_refs
        }

    # 同姓氏＋年份的文獻只有一筆，只是 et al. 用錯（作者太少或只省略一位）：
    # 仍對到這一筆，交給 citation_style_issues 報 et al. 用法錯誤。
    # 有兩筆以上時維持「對不到」，避免選錯文獻。
    if (
        has_et_al
        and not candidates
        and len(matching_refs) == 1
        and len(candidates_before_et_al) == 1
    ):
        return {
            "Status": "MATCHED",
            "Reference": candidates_before_et_al[0],
            "Candidates": matching_refs
        }

    return {
        "Status": "AMBIGUOUS",
        "Reference": None,
        "Candidates": matching_refs
    }


def citation_style_issues(
    citation,
    reference,
    is_first_mention,
):

    if citation.get("Language") == "chinese":
        citation_authors = tuple(
            normalize_chinese_author(author)
            for author in citation.get("Chinese Authors", [])
        )
        reference_authors = tuple(
            normalize_chinese_author(author)
            for author in reference.get("Chinese Authors", [])
        )
        if citation.get("Uses Et Al"):
            if (
                not reference_authors
                or reference_authors[0] != citation.get(
                    "Author Normalized"
                )
                or len(reference_authors) < 3
            ):
                return [
                    "「等人」須對應第一作者相同且至少三位作者的文獻"
                ]
            return []
        if citation_authors != reference_authors:
            return [
                "中文引註作者需列出與 References 相同的完整姓名，"
                "或以「等人」標示三位以上作者"
            ]
        return []

    total_authors = len(
        reference.get(
            "Author Records",
            reference["Authors"],
        )
    )
    listed_authors = len(
        citation.get(
            "Author Records",
            citation.get("Author Sequence", ()),
        )
    )
    omitted_authors = total_authors - listed_authors
    issues = []

    if not citation.get("Uses Et Al"):
        if not author_records_match(
            citation.get(
                "Author Records",
                [],
            ),
            reference.get(
                "Author Records",
                reference["Authors"],
            ),
        ):
            issues.append(
                "【校對人員查核修訂後，請作者確認】\n"
                "請確認此筆 References 完整作者資訊；"
                "若使用 et al.，請符合論叢 et al. 使用規範。\n"
                f"{reference.get('Reference', '')}"
            )
        return issues

    if is_first_mention:
        issues.append(
            "【校對人員直接修訂，在文稿加註解；若此情況數量太多，可請作者調整】\n"
            "依本刊格式，三名以上作者之文獻，第一次引註不可使用 et al.，"
            "請列出完整作者姓氏。"
        )

    if total_authors <= 2:
        issues.append(
            "【校對人員直接修訂，在文稿加註解；若此情況數量太多，可請作者調整】\n"
            f"此筆 References 僅有 {total_authors} 位作者，不應使用 et al.，"
            "請列出完整作者姓氏。"
        )
    elif omitted_authors <= 1:
        issues.append(
            "【校對人員直接修訂，在文稿加註解；若此情況數量太多，可請作者調整】\n"
            "et al. 後至少須省略 2 位作者，此處引註不符合 et al. 使用情境，"
            "請列出完整作者姓氏。個別特殊情況請參考論叢投稿格式。"
        )

    return issues


def build_reports(
    references,
    citations
):

    duplicate_counter = Counter(
        ref["Duplicate Key"]
        for ref in references
    )

    citation_reference_counter = Counter(
        ref["Citation Key"]
        for ref in references
    )

    citation_groups = defaultdict(
        list
    )

    for citation in citations:

        citation_groups[
            citation["Key"]
        ].append(
            citation
        )

    citation_keys = set(
        citation_groups.keys()
    )

    reference_keys = set(
        citation_reference_counter.keys()
    )

    first_mention_indices = {}

    for index, citation in enumerate(citations):
        first_mention_indices.setdefault(
            citation["Key"],
            index,
        )

    style_issues_by_index = {}

    for index, citation in enumerate(citations):
        resolution = resolve_citation(
            citation,
            references,
        )

        if (
            resolution["Status"] != "MATCHED"
        ):
            continue

        style_issues = citation_style_issues(
            citation,
            resolution["Reference"],
            index == first_mention_indices[
                citation["Key"]
            ],
        )

        if style_issues:
            style_issues_by_index[index] = (
                style_issues
            )


    # ========================================================
    # 1. 前 → 後
    # Citation -> Reference
    # ========================================================

    forward_rows = []

    for key, group_occurrences in (
        citation_groups.items()
    ):

        occurrence_indices = [
            index
            for index, citation in enumerate(
                citations
            )
            if citation["Key"] == key
        ]

        occurrences = list(group_occurrences)

        matching_refs = [
            ref
            for ref in references
            if ref["Citation Key"] == key
        ]

        occurrence_resolutions = []

        for citation in occurrences:

            resolution = resolve_citation(
                citation,
                references
            )

            resolved = set()

            if resolution["Status"] == "MATCHED":
                resolved.add(
                    resolution[
                        "Reference"
                    ][
                        "Reference No."
                    ]
                )

            occurrence_resolutions.append(
                resolved
            )

        all_occurrences_resolved = (
            bool(occurrence_resolutions)
            and all(
                len(resolved) == 1
                for resolved in occurrence_resolutions
            )
        )

        unresolved_occurrences = []

        for citation, resolved in zip(
            occurrences,
            occurrence_resolutions,
        ):
            if len(resolved) != 1:
                unresolved_occurrences.append(
                    citation
                )

        style_occurrences = [
            citation
            for index, citation in zip(
                occurrence_indices,
                occurrences,
            )
            if index in style_issues_by_index
        ]

        # 正確存在就不用報 issue
        if key in reference_keys and (
            len(matching_refs) == 1
            or all_occurrences_resolved
        ) and not style_occurrences:
            continue

        issue_occurrences = []

        for citation in (
            unresolved_occurrences
            + style_occurrences
        ):
            if citation not in issue_occurrences:
                issue_occurrences.append(
                    citation
                )

        if issue_occurrences:
            occurrences = issue_occurrences

        first = occurrences[0]

        same_author_years = sorted(
            {
                ref["Year"]
                for ref in references
                if (
                    ref[
                        "Author Normalized"
                    ]
                    ==
                    first[
                        "Author Normalized"
                    ]
                )
            }
        )

        citation_year = (
            first["Year"]
        )

        same_base_year = [
            y
            for y in same_author_years
            if (
                base_year(y)
                ==
                base_year(
                    citation_year
                )
            )
        ]

        # --------------------------------------------
        # status
        # --------------------------------------------

        style_messages = []

        for index, citation in zip(
            occurrence_indices,
            group_occurrences,
        ):
            if index in style_issues_by_index:
                style_messages.extend(
                    style_issues_by_index[index]
                )

        style_messages = list(
            dict.fromkeys(style_messages)
        )

        if style_messages:

            status = "CITATION_STYLE"

            suggestion = "；".join(
                style_messages
            )

        elif len(matching_refs) > 1:

            status = "AMBIGUOUS_REFERENCE"

            suggestion = (
                "【直接加註解，請作者調整】存在多筆同姓氏同年份的 References。"
                "請在內文引註加上第一作者名字首字縮寫。例：(Chen, Y., 2018)、(Chen, I., 2018)"
            )

        elif same_base_year:

            status = (
                "POSSIBLE_SUFFIX_MISMATCH"
            )

            suggestion = (
                "【直接加註解，請作者調整】"
                f"同一作者有其他 {base_year(citation_year)} 年的 References。"
                "請同步確認內文引註與 References 的 a/b/c… 後綴。"
                "例：(Smith, 2020a)、(Smith, 2020b)；"
                "Smith, A. 2020a.、________. 2020b."
            )

        elif same_author_years:

            status = (
                "POSSIBLE_YEAR_MISMATCH"
            )

            same_author_references = "\n".join(
                ref["Reference"]
                for ref in references
                if ref["Author Normalized"]
                == first["Author Normalized"]
            )

            suggestion = (
                "【校對人員查核修訂後，請作者確認】"
                "請確認此筆 References 出版年份是否應為 "
                f"{citation_year} (以紙本出版為準)。\n"
                f"{same_author_references}"
            )

        else:

            status = (
                "MISSING_REFERENCE"
            )

            suggestion = (
                "【直接加註解，請作者調整】\n"
                "References 中未找到此筆文獻，請作者協助增補。"
            )

        forward_rows.append(
            {
                "Status": status,
                "Citation":
                    first[
                        "Citation"
                    ],
                "First Author":
                    first[
                        "First Author"
                    ],
                "Citation Year":
                    citation_year,
                "Uses et al.":
                    "是"
                    if first.get("Uses Et Al")
                    else "否",
                "Occurrences":
                    len(
                        occurrences
                    ),
                "First Page":
                    first[
                        "Page"
                    ],
                "Reference Years "
                "for Same Author":
                    ", ".join(
                        same_author_years
                    ),
                "Suggestion":
                    suggestion,
                "Example Context":
                    first[
                        "Context"
                    ]
            }
        )


    # ========================================================
    # 2. 後 → 前
    # Reference -> Citation
    # ========================================================

    backward_rows = []

    for ref in references:

        key = ref["Citation Key"]

        matching_refs = [
            candidate
            for candidate in references
            if candidate["Citation Key"] == key
        ]

        matching_citations = [
            citation
            for citation in citations
            if citation["Key"] == key
        ]

        resolved_citations = [
            citation
            for index, citation in enumerate(
                citations
            )
            if citation in matching_citations
            if (
                resolve_citation(
                    citation,
                    references
                )["Status"] == "MATCHED"
                and resolve_citation(
                    citation,
                    references
                )["Reference"]["Reference No."]
                == ref["Reference No."]
                and index not in style_issues_by_index
            )
        ]

        initial_citations = [
            citation
            for citation in matching_citations
            if (
                citation.get("First Author Initials")
                and citation.get("First Author Initials")
                == ref.get("First Author Initials")
                and sum(
                    candidate.get(
                        "First Author Initials"
                    )
                    == citation[
                        "First Author Initials"
                    ]
                    for candidate in matching_refs
                ) == 1
            )
        ]

        exact_citations = [
            citation
            for citation in matching_citations
            if (
                (
                    citation.get("Uses Et Al")
                    and (
                        ref.get(
                            "Uses Et Al",
                            False,
                        )
                        or len(ref["Authors"])
                        - len(
                            citation.get(
                                "Author Records",
                                [],
                            )
                        ) > 1
                    )
                    and author_records_match(
                        citation.get(
                            "Author Records",
                            [],
                        ),
                        ref.get(
                            "Author Records",
                            [],
                        ),
                        allow_prefix=True,
                    )
                    and sum(
                        len(candidate["Authors"])
                        - len(
                            citation.get(
                                "Author Records",
                                [],
                            )
                        ) > 1
                        and author_records_match(
                            citation.get(
                                "Author Records",
                                [],
                            ),
                            candidate.get(
                                "Author Records",
                                [],
                            ),
                            allow_prefix=True,
                        )
                        for candidate in matching_refs
                    ) == 1
                )
                or (
                    not citation.get("Uses Et Al")
                    and author_records_match(
                        citation.get(
                            "Author Records",
                            [],
                        ),
                        ref.get(
                            "Author Records",
                            [],
                        ),
                    )
                    and sum(
                        author_records_match(
                            citation.get(
                                "Author Records",
                                [],
                            ),
                            candidate.get(
                                "Author Records",
                                [],
                            ),
                        )
                        for candidate in matching_refs
                    ) == 1
                )
            )
        ]

        same_author_body_years = sorted(
            {
                c["Year"]
                for c in citations
                if (
                    c[
                        "Author Normalized"
                    ]
                    ==
                    ref[
                        "Author Normalized"
                    ]
                    and author_records_match(
                        c.get(
                            "Author Records",
                            [],
                        ),
                        ref.get(
                            "Author Records",
                            [],
                        ),
                        allow_prefix=c.get(
                            "Uses Et Al",
                            False,
                        ),
                    )
                )
            }
        )

        if (
            matching_citations
            and (
                resolved_citations
                or initial_citations
                or exact_citations
            )
        ):

            status = "USED"

            suggestion = ""

        elif matching_citations:

            style_messages = []
            for index, citation in enumerate(
                citations
            ):
                if (
                    citation in matching_citations
                    and index in style_issues_by_index
                ):
                    style_messages.extend(
                        style_issues_by_index[index]
                    )

            if style_messages:
                status = "CITATION_STYLE"
                suggestion = "；".join(
                    dict.fromkeys(style_messages)
                )
            else:
                status = (
                    "AMBIGUOUS_USAGE"
                )

                suggestion = (
                    "【直接加註解，請作者調整】\n"
                    "References 中有多篇相同第一作者姓氏＋年份，"
                    "請在內文引註加入第一作者名字首字縮寫，"
                    "或確認是否需要加上 a/b/c… 後綴。"
                    "例：(Chen, Y., 2018)、(Chen, I., 2018)；\n"
                    "(Smith, 2020a)、(Smith, 2020b)"
                )

        elif (
            same_author_body_years
        ):

            status = (
                "POSSIBLE_YEAR_MISMATCH"
            )

            suggestion = (
                "【校對人員查核修訂後，請作者確認】\n"
                "請校對人員先查核 References 出版年份正確性。"
                "若正確，請作者確認相關內文引註是否應為 "
                + (
                    f"（{ref['First Author']}，{ref['Year']}）。"
                    if ref.get("Language") == "chinese"
                    else f"({ref['First Author']}, {ref['Year']})。"
                )
                + "\n"
                + ref["Reference"]
            )

        else:

            status = "UNUSED"

            suggestion = (
                "【直接加註解，請作者調整】\n"
                "內文引註未使用此筆 References，"
                "請作者確認是否增補內文引註或刪除此筆文獻。"
            )

        backward_rows.append(
            {
                "Status": status,
                "Reference No.":
                    ref[
                        "Reference No."
                    ],
                "First Author":
                    ref[
                        "First Author"
                    ],
                "First Author Initials":
                    ref.get(
                        "First Author Initials",
                        ""
                    ),
                "Reference Year":
                    ref[
                        "Year"
                    ],
                "Body Years "
                "for Same Author":
                    ", ".join(
                        same_author_body_years
                    ),
                "Suggestion":
                    suggestion,
                "Reference":
                    ref[
                        "Reference"
                    ]
            }
        )


    # ========================================================
    # 3. Duplicate author-year references
    # ========================================================

    duplicate_rows = []

    for key, count in (
        duplicate_counter.items()
    ):

        if count <= 1:
            continue

        matching_refs = [
            ref
            for ref in references
            if ref["Duplicate Key"] == key
        ]

        for ref in matching_refs:

            duplicate_rows.append(
                {
                    "First Author":
                        ref[
                            "First Author"
                        ],
                    "Year":
                        ref[
                            "Year"
                        ],
                    "Duplicate Count":
                        count,
                    "Reference No.":
                        ref[
                            "Reference No."
                        ],
                    "Reference":
                        ref[
                            "Reference"
                        ]
                }
            )


    # ========================================================
    # DataFrames
    # ========================================================

    forward_df = pd.DataFrame(
        forward_rows
    )

    backward_df = pd.DataFrame(
        backward_rows
    )

    duplicates_df = pd.DataFrame(
        duplicate_rows
    )

    reference_occurrences = Counter()

    for citation in citations:

        resolution = resolve_citation(
            citation,
            references
        )

        if resolution["Status"] == "MATCHED":

            reference_number = resolution[
                "Reference"
            ][
                "Reference No."
            ]

            reference_occurrences[
                reference_number
            ] += 1

            citation[
                "Reference Occurrence"
            ] = reference_occurrences[
                reference_number
            ]

        else:

            citation[
                "Reference Occurrence"
            ] = None

    citations_df = pd.DataFrame(
        [
            {
                key: value
                for key, value
                in c.items()
                if key not in [
                    "Key",
                    "Author Normalized",
                    "Paragraph",
                    "Position",
                    "Page"
                ]
            }
            for c in citations
        ]
    )

    references_df = pd.DataFrame(
        [
            {
                key: value
                for key, value
                in r.items()
                if key not in [
                    "Key",
                    "Citation Key",
                    "Duplicate Key",
                    "Author Normalized",
                    "Authors Block"
                ]
            }
            for r in references
        ]
    )

    return (
        forward_df,
        backward_df,
        duplicates_df,
        citations_df,
        references_df
    )


# ============================================================
# Excel download
# ============================================================

def create_excel_report(
    forward_df,
    backward_df,
    duplicates_df,
    citations_df,
    references_df,
    unparsed_df,
    content_format_df
):

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        forward_df.to_excel(
            writer,
            sheet_name="Citation_to_Reference",
            index=False
        )

        backward_df.to_excel(
            writer,
            sheet_name="Reference_to_Citation",
            index=False
        )

        citations_df.to_excel(
            writer,
            sheet_name="All_Citations",
            index=False
        )

        references_df.to_excel(
            writer,
            sheet_name="All_References",
            index=False
        )

        content_format_df.to_excel(
            writer,
            sheet_name="Content_Format",
            index=False
        )

    output.seek(0)

    return output


# ============================================================
# MAIN
# ============================================================

if uploaded_file:

    if st.button(
        "🚀 開始 Citation–Reference 一致性檢查",
        type="primary"
    ):

        try:

            # ------------------------------------------------
            # 1. Read document
            # ------------------------------------------------

            paragraphs, page_numbers = read_docx(
                uploaded_file
            )


            # ------------------------------------------------
            # 2. Find references section
            # ------------------------------------------------

            ref_start = find_reference_section(
                paragraphs,
                reference_heading
            )

            if ref_start is None:

                st.error(
                    "❌ 找不到 References 章節。"
                    "請確認左側的章節標題設定。"
                )

                st.stop()


            ref_end = find_reference_end(
                paragraphs,
                ref_start,
                stop_heading
            )


            body_paragraphs = (
                paragraphs[
                    :ref_start
                ]
            )

            body_page_numbers = (
                page_numbers[
                    :ref_start
                ]
            )

            reference_paragraphs = (
                paragraphs[
                    ref_start + 1:
                    ref_end
                ]
            )


            # ------------------------------------------------
            # 3. Parse References
            # ------------------------------------------------

            (
                references,
                unparsed
            ) = parse_reference_list(
                reference_paragraphs
            )


            if not references:

                st.error(
                    "❌ 無法解析 References。"
                    "請確認 Reference 格式。"
                )

                st.stop()


            # ------------------------------------------------
            # 4. Extract citations
            # ------------------------------------------------

            citations = extract_citations(
                body_paragraphs,
                references,
                body_page_numbers
            )


            # ------------------------------------------------
            # 5. Reports
            # ------------------------------------------------

            (
                forward_df,
                backward_df,
                duplicates_df,
                citations_df,
                references_df
            ) = build_reports(
                references,
                citations
            )

            content_format_df = (
                content_checker_module
                .create_content_format_report(
                    citations
                )
            )

            # 全文檢查（細則 54 撇號、55 非引註括號），引註部分會略過
            body_text_df = (
                content_checker_module
                .create_body_text_report(
                    body_paragraphs,
                    body_page_numbers,
                    citations
                )
            )

            if not body_text_df.empty:
                content_format_df = pd.concat(
                    [content_format_df, body_text_df],
                    ignore_index=True
                )

            unparsed_df = pd.DataFrame(
                unparsed
            )


            # =================================================
            # Summary
            # =================================================

            st.success(
                "✅ Citation–Reference 一致性檢查完成"
            )

            col1, col2, col3, col4 = (
                st.columns(4)
            )

            col1.metric(
                "References",
                len(
                    references
                )
            )

            col2.metric(
                "Citation occurrences",
                len(
                    citations
                )
            )

            unique_citations = len(
                {
                    (
                        c[
                            "Author Normalized"
                        ],
                        c[
                            "Year"
                        ]
                    )
                    for c in citations
                }
            )

            col3.metric(
                "Unique citation keys",
                unique_citations
            )

            col4.metric(
                "Unparsed References",
                len(
                    unparsed
                )
            )


            # =================================================
            # Tabs
            # =================================================

            tab1, tab2, tab3, tab4, tab5 = (
                st.tabs(
                    [
                        "⚠️ 前 → 後",
                        "📚 後 → 前",
                        "🔎 所有 Citation",
                        "📖 所有 References",
                        "✍️ 內文格式"
                    ]
                )
            )


            # -------------------------------------------------
            # Forward
            # -------------------------------------------------

            with tab1:

                st.subheader(
                    "內文 Citation → References"
                )

                st.caption(
                    "只顯示找不到完全匹配 Reference "
                    "、疑似年份 / a-b 後綴不一致，"
                    "或 et al. 使用規則不符合的 citation。"
                )

                if forward_df.empty:

                    st.success(
                        "所有偵測到的內文引用"
                        "都能在 References 找到。"
                    )

                else:

                    st.metric(
                        "需要檢查",
                        len(
                            forward_df
                        )
                    )

                    st.dataframe(
                        forward_df,
                        use_container_width=True,
                        height=550
                    )


            # -------------------------------------------------
            # Backward
            # -------------------------------------------------

            with tab2:

                st.subheader(
                    "References → 內文 Citation"
                )

                st.caption(
                    "USED = 已確認有被引用；"
                    "UNUSED = 尚未在內文找到；"
                    "CITATION_STYLE = 作者未列完整或 et al. 規則不符；"
                    "POSSIBLE_YEAR_MISMATCH = "
                    "可能年份寫錯；"
                    "AMBIGUOUS_USAGE = "
                    "同作者同年份有多篇，無法判斷。"
                )

                st.dataframe(
                    backward_df,
                    use_container_width=True,
                    height=550
                )


            # -------------------------------------------------
            # All citations
            # -------------------------------------------------

            with tab3:

                st.subheader(
                    "程式辨識到的所有內文 Citation"
                )

                st.dataframe(
                    citations_df,
                    use_container_width=True,
                    height=600
                )


            # -------------------------------------------------
            # All references
            # -------------------------------------------------

            with tab4:

                st.subheader(
                    "程式辨識到的所有 References"
                )

                st.dataframe(
                    references_df,
                    use_container_width=True,
                    height=600
                )


            # -------------------------------------------------
            # Content format
            # -------------------------------------------------

            with tab5:

                st.subheader(
                    "內文格式校對結果"
                )

                if content_format_df.empty:

                    st.success(
                        "未發現附圖規則中的內文格式問題"
                    )

                else:

                    st.metric(
                        "需要檢查",
                        len(
                            content_format_df
                        )
                    )

                    st.dataframe(
                        content_format_df,
                        use_container_width=True,
                        height=600
                    )

            # =================================================
            # Excel download
            # =================================================

            excel_report = create_excel_report(
                forward_df,
                backward_df,
                duplicates_df,
                citations_df,
                references_df,
                unparsed_df,
                content_format_df
            )

            st.download_button(
                label="📥 下載完整一致性檢查報告 (.xlsx)",
                data=excel_report,
                file_name=(
                    f"{Path(uploaded_file.name).stem}_一致性報告.xlsx"
                ),
                mime=(
                    "application/vnd.openxmlformats-"
                    "officedocument.spreadsheetml.sheet"
                )
            )


        except Exception as e:

            st.exception(
                e
            )