import streamlit as st
import pandas as pd
import re
import html
import unicodedata
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from pathlib import Path
from urllib.parse import quote
import requests
from reference_checker.author_rules import (
    find_duplicate_author_rows,
    normalize_author_block,
)
from reference_checker.sorting_rules import (
    build_sort_record,
    find_sorting_issues,
    is_repeated_author_marker,
)
from reference_checker import (
    check_italic_formatting,
    classify_doc_type,
    common_format_checks,
    metadata_labels,
)
from utils.docx_reader import (
    DEFAULT_REFERENCE_HEADING,
    DEFAULT_STOP_HEADING,
    REFERENCE_HEADING_HELP,
    STOP_HEADING_HELP,
    read_entries,
    reference_entries,
    segmentation_warnings,
)
from utils.page_text import (
    HEADING_REMINDER,
    REFERENCE_DESCRIPTION,
    REFERENCE_ICON,
    REFERENCE_NAME,
    REFERENCE_TITLE,
)


# ============================================================
# Streamlit 頁面
# ============================================================
st.set_page_config(page_title=REFERENCE_NAME, layout="wide")
st.page_link("app.py", label="回首頁", icon="🏠")
st.title(f"{REFERENCE_ICON} {REFERENCE_TITLE}")
st.markdown(REFERENCE_DESCRIPTION)
st.caption("請上傳論文全文 .docx 檔，程式會自動找出 References，每一段當作一筆文獻。排序只檢查可由 Crossref 資料辨識的英文文獻。")

st.sidebar.header("設定參數")
email = st.sidebar.text_input(
    "您的 Email（Crossref polite pool，建議填寫）:",
    ""
)
identity_threshold = st.sidebar.slider(
    "無 DOI / DOI 疑似錯誤時：最低文獻身份匹配信心",
    0.50, 0.95, 0.72, 0.01
)
reference_heading = st.sidebar.text_input(
    "References 章節標題",
    value=DEFAULT_REFERENCE_HEADING,
    help=REFERENCE_HEADING_HELP,
)
stop_heading = st.sidebar.text_input(
    "References 結束標題（可留空）",
    value=DEFAULT_STOP_HEADING,
    help=STOP_HEADING_HELP,
)
st.warning(HEADING_REMINDER, icon="⚠️")
uploaded_file = st.file_uploader(
    "上傳論文全文 Word 檔案",
    type=["docx"]
)


# ============================================================
# 基本 normalization
# ============================================================
def strip_html_tags(text):
    return re.sub(r"<[^>]+>", " ", str(text or ""))


def normalize_text(text):
    """忽略大小寫、HTML、標點、不同 dash/quote，只比較文字內容。"""
    text = html.unescape(strip_html_tags(text))
    text = unicodedata.normalize("NFKC", text)
    text = (
        text.replace("’", "'")
        .replace("‘", "'")
        .replace("“", '"')
        .replace("”", '"')
        .replace("–", "-")
        .replace("—", "-")
    )
    text = text.lower()
    text = re.sub(r"[^0-9a-zÀ-ÖØ-öø-ÿ]+", " ", text, flags=re.I)
    return re.sub(r"\s+", " ", text).strip()


def normalize_name(text):
    text = html.unescape(strip_html_tags(text))
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower().replace("’", "'")
    text = re.sub(r"[^a-z0-9]+", "", text)
    return text


def normalize_name_case_sensitive(text):
    text = html.unescape(strip_html_tags(text))
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.replace("’", "'")
    return re.sub(r"[^a-zA-Z0-9]+", "", text)


def normalize_simple(text):
    text = unicodedata.normalize("NFKC", str(text or ""))
    text = text.lower().strip()
    text = (
        text.replace("–", "-")
        .replace("—", "-")
        .replace("−", "-")
    )
    return re.sub(r"\s+", "", text)


def normalize_pages(text):
    text = str(text or "")
    text = (
        text.replace("–", "-")
        .replace("—", "-")
        .replace("−", "-")
    )
    text = re.sub(r"\s+", "", text)
    return text.lower().strip(". ,;:")


def similarity(a, b):
    a = normalize_text(a)
    b = normalize_text(b)
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


# ============================================================
# DOI
# ============================================================
def normalize_doi(doi):
    if doi is None:
        return ""
    doi = str(doi).strip()
    doi = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", doi, flags=re.I)
    doi = re.sub(r"^doi\s*:\s*", "", doi, flags=re.I)
    return doi.rstrip(".,;:").lower()


def doi_url(doi):
    doi = normalize_doi(doi)
    return f"https://doi.org/{doi}" if doi else ""


def extract_doi(text):
    if not isinstance(text, str):
        return ""
    m = re.search(
        r"10\.\d{4,9}/[-._;()/:A-Z0-9]+",
        text,
        flags=re.I
    )
    return normalize_doi(m.group(0)) if m else ""


# ============================================================
# Reference parser
# 預期格式最適合：Authors. Year. Title. Journal, Volume(Issue): Pages.
# ============================================================
def extract_year_from_reference(raw_text):
    m = re.search(r"\b((?:19|20)\d{2})[a-z]?\b", str(raw_text))
    return m.group(1) if m else ""


def extract_author_block(raw_text):
    raw_text = str(raw_text)
    m = re.search(r"\b(?:19|20)\d{2}[a-z]?\b", raw_text)
    if not m:
        return raw_text.strip()
    # 年份寫成 (2013) 時，左括號不屬於作者，留著會讓最後一位作者解析不到
    return raw_text[:m.start()].rstrip(" \t\r\n\xa0(（")


def parse_reference_authors(raw_text, previous_authors=None):
    """
    解析：Abbey, J. D., Kleber, R., Souza, G. C., and Voigt, G.
    回傳：[{family:'Abbey', initials:['J','D']}, ...]
    """
    block = extract_author_block(raw_text)
    if is_repeated_author_marker(raw_text):
        return [dict(author) for author in previous_authors or []]

    block = re.sub(r",?\s+\band\b\s+", ", ", block, flags=re.I)
    block = re.sub(r",?\s*(?:&\s+|＆\s*)", ", ", block)

    pattern = re.compile(
        r"""
        (?:^|,\s*)
        (?P<family>[^,]+?)
        \s*,\s*
        (?P<initials>
            (?:
                [A-ZÀ-ÖØ-Þ]\.
                (?:\s*-\s*[A-ZÀ-ÖØ-Þ]\.)?
                \s*
            ){1,6}
        )
        (?:,\s*(?P<suffix>Jr\.?|Sr\.?|II|III|IV|V)\.?)?
        (?=,|$)
        """,
        flags=re.X | re.I,
    )

    authors = []
    for m in pattern.finditer(block):
        family = re.sub(r"\s+", " ", m.group("family")).strip(" .")
        suffix = (m.group("suffix") or "").strip()
        if suffix:
            family = f"{family}, {suffix}"
        initials = re.findall(
            r"([A-Za-zÀ-ÖØ-öø-ÿ])\.",
            m.group("initials")
        )
        authors.append({
            "family": family,
            "initials": [x.upper() for x in initials]
        })
    return authors


def text_after_year(raw_text):
    raw_text = str(raw_text)
    m = re.search(r"\b(?:19|20)\d{2}[a-z]?\b[\s\.,:;)）]*", raw_text)
    return raw_text[m.end():].strip() if m else ""


def split_title_journal(prefix, official_title="", official_journal=""):
    """
    以句點作為候選切點，再利用 Crossref Title + Journal 找最佳切法。
    這比單純 rsplit('.') 更不容易被標題中的句點干擾。
    """
    prefix = str(prefix or "").strip().strip(". ")
    if not prefix:
        return "", ""

    split_positions = [
        m.end()
        for m in re.finditer(
            r"[.!?]\s+",
            prefix,
        )
    ]
    if not split_positions:
        return prefix, ""

    best_title = prefix
    best_journal = ""
    best_score = -1.0

    for pos in split_positions:
        left = prefix[:pos].rstrip(". ").strip()
        right = prefix[pos:].strip(" ,.")

        title_score = similarity(left, official_title) if official_title else 0.0
        journal_score = similarity(right, official_journal) if official_journal else 0.0

        if official_title and official_journal:
            score = 0.75 * title_score + 0.25 * journal_score
        elif official_title:
            score = title_score
        else:
            score = journal_score

        if score > best_score:
            best_score = score
            best_title = left
            best_journal = right

    return best_title, best_journal


def parse_reference_fields(raw_text, official_title="", official_journal=""):
    """
    解析 Title / Journal / Volume / Issue / Pages。
    支援例如：
      Journal, 65 (1): 4–21.
      Journal, 65(1), 4-21.
      Journal, 65: 4-21.
      Journal, 23 (1), Article 1804.   （電子期刊：以 Article 編號取代頁碼）
    """
    after = text_after_year(raw_text)

    # 若 DOI 放在 reference 最後，先移除 DOI 字串再解析 volume/issue/pages
    after = re.sub(
        r"\s*(?:https?://(?:dx\.)?doi\.org/|doi\s*:\s*)10\.\d{4,9}/\S+\s*$",
        "",
        after,
        flags=re.I,
    ).strip()

    tail_pattern = re.compile(
        r"""
        (?P<volume>
            [A-Za-z]?\d+[A-Za-z]?
            (?:\s*[-–—−]\s*[A-Za-z]?\d+[A-Za-z]?)?
        )
        \s*
        (?:\(\s*(?P<issue>[^)]+?)\s*\))?
        \s*
        (?:
            ,\s*Article\s+(?P<article>[A-Za-z]?\d+[A-Za-z0-9-]*)
        |
            (?::|,)
            \s*
            (?P<pages>
                (?:[A-Za-z]?\d+)
                (?:\s*[-–—−]\s*[A-Za-z]?\d+)?
            )
        )
        \s*\.?\s*$
        """,
        flags=re.X | re.I,
    )

    m = tail_pattern.search(after)
    volume = ""
    issue = ""
    pages = ""
    article = ""
    prefix = after

    if m:
        volume = (m.group("volume") or "").strip()
        volume = re.sub(
            r"\s*[-–—−]\s*",
            "-",
            volume,
        )
        issue = (m.group("issue") or "").strip()
        pages = (m.group("pages") or "").strip()
        article = (m.group("article") or "").strip()
        prefix = after[:m.start()].rstrip(" ,;:.")

    title, journal = split_title_journal(
        prefix,
        official_title=official_title,
        official_journal=official_journal,
    )

    return {
        "title": title,
        "journal": journal,
        "volume": volume,
        "issue": issue,
        "pages": pages,
        "article": article,
    }


# ============================================================
# Crossref metadata helpers
# ============================================================
def first_list_value(meta, key):
    value = meta.get(key, "")
    if isinstance(value, list):
        return str(value[0]) if value else ""
    return str(value or "")


def get_crossref_title(meta):
    return first_list_value(meta, "title")


def get_crossref_journal(meta):
    return first_list_value(meta, "container-title")


def get_crossref_publisher(meta):
    return str(meta.get("publisher", "") or "").strip()


def get_crossref_editors(meta):
    return meta.get("editor", []) or []


def get_crossref_edition(meta):
    for key in ("edition-number", "edition"):
        value = meta.get(key)
        if value not in (None, ""):
            return str(value).strip()
    return ""


def get_crossref_book_title(meta):
    return get_crossref_title(meta) if meta.get("type") != "book-chapter" else get_crossref_journal(meta)


def parse_book_reference_fields(raw_text, official_title="", official_publisher=""):
    after = text_after_year(raw_text)
    after = re.sub(
        r"\s*(?:https?://(?:dx\.)?doi\.org/|doi\s*:\s*)10\.\d{4,9}/\S+\s*$",
        "",
        after,
        flags=re.I,
    ).strip()
    title, publisher = split_title_journal(
        after.rstrip(" ,.;:"),
        official_title=official_title,
        official_journal=official_publisher,
    )
    title = re.sub(
        r"\s*\(\s*\d+(?:st|nd|rd|th)\s+ed\.?\s*\)",
        "",
        title,
        flags=re.I,
    ).strip(" .")
    edition_match = re.search(
        r"\((?P<edition>\d+(?:st|nd|rd|th)\s+ed\.?)\)",
        after,
        flags=re.I,
    )
    return {
        "title": title,
        "book_title": title,
        "publisher": publisher,
        "edition": edition_match.group("edition") if edition_match else "",
        "pages": "",
        "journal": "",
        "volume": "",
        "issue": "",
    }


def parse_book_chapter_fields(
    raw_text,
    official_title="",
    official_book_title="",
    official_publisher="",
):
    after = text_after_year(raw_text).rstrip(" ,.;:")
    in_match = re.search(r"\.\s+In\s+", after, flags=re.I)
    if not in_match:
        return {
            **parse_book_reference_fields(
                raw_text,
                official_title=official_title,
                official_publisher=official_publisher,
            ),
            "editors": "",
        }

    chapter_title = after[:in_match.start()].strip(" .")
    body = after[in_match.end():].strip()
    pages_match = re.search(
        r"\(?\s*pp?\.\s*(?P<pages>[A-Za-z]?\d+(?:\s*[-–—]\s*[A-Za-z]?)?\d*)\s*\)?",
        body,
        flags=re.I,
    )
    pages = pages_match.group("pages").strip() if pages_match else ""
    editor_part = body[:body.find(",")] if "," in body else body
    book_title = ""
    if official_book_title:
        title_match = re.search(
            re.escape(official_book_title),
            body,
            flags=re.I,
        )
        if title_match:
            book_title = title_match.group(0).strip(" .")
    publisher = ""
    if pages_match:
        publisher = body[pages_match.end():].strip(" .,;:")
    if official_publisher and publisher:
        publisher = publisher or official_publisher

    return {
        "title": chapter_title,
        "book_title": book_title,
        "publisher": publisher,
        "edition": "",
        "pages": pages,
        "journal": "",
        "volume": "",
        "issue": "",
        "editors": editor_part.strip(),
    }


def get_date_year(meta, field):
    try:
        value = meta.get(field, {}).get("date-parts", [[None]])[0][0]
        return str(value) if value else ""
    except Exception:
        return ""


def get_crossref_years(meta):
    print_year = get_date_year(meta, "published-print")
    online_year = get_date_year(meta, "published-online")
    issued_year = get_date_year(meta, "issued")

    # Citation 建議值：print > issued > online
    recommended = print_year or issued_year or online_year

    return {
        "print": print_year,
        "online": online_year,
        "issued": issued_year,
        "recommended": recommended,
    }


def official_initials_from_given(given):
    """
    James D. -> J, D
    Rainer -> R
    Gilvan C. -> G, C
    Jean-Pierre -> J, P
    Zhongju (John) -> Z
    """
    given = re.sub(r"\([^)]*\)", "", str(given or "")).strip()
    tokens = re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿ]+", given)
    return [token[0].upper() for token in tokens if token]


def official_authors(meta):
    out = []
    for author in meta.get("author", []) or []:
        family = str(author.get("family", "") or "").strip()
        given = str(author.get("given", "") or "").strip()
        suffix = str(author.get("suffix", "") or "").strip()
        if family:
            compare_family = f"{family} {suffix}".strip() if suffix else family
            out.append({
                "family": compare_family,
                "base_family": family,
                "given": given,
                "suffix": suffix,
                "initials": official_initials_from_given(given),
            })
    return out


# ============================================================
# Crossref API
# ============================================================
def make_headers():
    if email.strip():
        return {
            "User-Agent": f"ReferenceChecker/4.0 (mailto:{email.strip()})"
        }
    return {"User-Agent": "ReferenceChecker/4.0"}


def fetch_crossref_by_doi(doi):
    doi = normalize_doi(doi)
    if not doi:
        return None

    url = f"https://api.crossref.org/works/{quote(doi, safe='')}"
    res = requests.get(url, headers=make_headers(), timeout=20)

    if res.status_code == 404:
        return None
    res.raise_for_status()
    return res.json()["message"]


def author_overlap_score(meta, raw_text):
    official = [normalize_name(a["family"]) for a in official_authors(meta)]
    parsed = [normalize_name(a["family"]) for a in parse_reference_authors(raw_text)]

    official = [x for x in official if x]
    parsed = [x for x in parsed if x]

    if not official or not parsed:
        return 0.0

    a = Counter(official)
    b = Counter(parsed)
    intersection = sum((a & b).values())
    union = sum((a | b).values())
    return intersection / union if union else 0.0


def identity_score(meta, raw_text):
    official_title = get_crossref_title(meta)
    official_journal = get_crossref_journal(meta)
    parsed = parse_reference_fields(raw_text, official_title, official_journal)

    title_score = similarity(parsed["title"], official_title)
    journal_score = similarity(parsed["journal"], official_journal)
    author_score = author_overlap_score(meta, raw_text)

    ref_year = extract_year_from_reference(raw_text)
    years = get_crossref_years(meta)
    year_score = 1.0 if ref_year and ref_year in set(years.values()) else 0.0

    # Title 是最主要的 identity signal
    score = (
        0.70 * title_score
        + 0.15 * author_score
        + 0.10 * year_score
        + 0.05 * journal_score
    )
    return score


def search_crossref(raw_text, rows=5):
    params = {
        "query.bibliographic": str(raw_text),
        "rows": rows,
    }
    res = requests.get(
        "https://api.crossref.org/works",
        params=params,
        headers=make_headers(),
        timeout=25,
    )
    res.raise_for_status()
    items = res.json()["message"].get("items", [])

    if not items:
        return None, 0.0

    scored = [(item, identity_score(item, raw_text)) for item in items]
    scored.sort(key=lambda x: x[1], reverse=True)
    return scored[0]


def resolve_metadata(provided_doi, raw_text):
    """
    1. 有 DOI：先查 DOI。
    2. 若 DOI 指向的文獻與 citation 不像，再用 bibliographic search 找候選。
    3. 無 DOI：直接 search。
    """
    provided_doi = normalize_doi(provided_doi)

    if provided_doi:
        direct_meta = fetch_crossref_by_doi(provided_doi)
        if direct_meta:
            direct_score = identity_score(direct_meta, raw_text)
            if direct_score >= identity_threshold:
                return direct_meta, direct_score, "DOI"

            # DOI 存在，但疑似指向別篇：再用 citation 本身搜尋
            search_meta, search_score = search_crossref(raw_text)
            if search_meta and search_score > direct_score:
                return search_meta, search_score, "SEARCH_AFTER_DOI_MISMATCH"
            return direct_meta, direct_score, "DOI_LOW_MATCH"

        # DOI 根本不存在：改用 citation 搜尋，讓 DOI check 可以回報正確 DOI
        search_meta, search_score = search_crossref(raw_text)
        if search_meta:
            return search_meta, search_score, "SEARCH_AFTER_DOI_NOT_FOUND"
        return None, 0.0, "NOT_FOUND"

    search_meta, search_score = search_crossref(raw_text)
    if search_meta:
        return search_meta, search_score, "SEARCH"
    return None, 0.0, "NOT_FOUND"


# ============================================================
# Check result helper
# ============================================================
def check_result(status, detail):
    return {"status": status, "detail": detail}


# ============================================================
# 9 項檢查
# ============================================================
def check_doi(meta, supplied_doi, reference_doi):
    official = normalize_doi(meta.get("DOI", ""))
    supplied = normalize_doi(supplied_doi)
    reference_doi = normalize_doi(reference_doi)

    if not reference_doi:
        if not official:
            return check_result(
                "ISSUE",
                "【DOI 需查核】作者未提供 DOI，Crossref 也未找到可核對 DOI。"
                "此文獻可能過於老舊，或屬於其他類型資料，請人工查核。"
                "若此文獻確實沒有 DOI，Reference 維持原樣即可。",
            )
        return check_result(
            "ISSUE",
            "【DOI 需查核】作者未提供 DOI。請確認以下 DOI 是否連結到此文獻："
            f"{doi_url(official)}"
        )

    if not official:
        return check_result(
            "NOT_VERIFIABLE",
            "【DOI 需查核】Crossref 未找到可核對 DOI。"
            f"請確認作者提供的 DOI 是否連結到此文獻：{doi_url(reference_doi)}",
        )

    if supplied == official:
        return check_result("PASS", f"DOI 正確：{official}")

    return check_result(
        "ISSUE",
        f"【DOI 需查核】作者提供的 DOI ({doi_url(supplied)}) 與 Crossref 建議的 DOI "
        f"({doi_url(official)}) 不同。請確認何者能正確連結到此文獻。"
    )


def check_title(meta, parsed):
    official = get_crossref_title(meta)
    text_title = parsed.get("title", "")

    if not official:
        return check_result("NOT_VERIFIABLE", "【標題未核對】Crossref 未提供 Title 資料，請人工查核。")
    if not text_title:
        return check_result(
            "ISSUE",
            "【標題需查核】無法從文本解析 Title，可能包含特殊字元或系統發生問題，"
            f"請人工查核。Crossref 建議 Title 為：{official}",
        )

    normalized_text = normalize_text(text_title)
    normalized_official = normalize_text(official)
    if normalized_text == normalized_official:
        return check_result("PASS", "Title 符合。")

    return check_result(
        "ISSUE",
        f"【標題需查核】Title 不符（相似度 {similarity(text_title, official):.3f}）。"
        f"請以出版網站為準，並根據論叢格式修訂。\n文本：{text_title}\nCrossref：{official}"
    )


def check_authors(meta, parsed_authors):
    official = official_authors(meta)

    if not official:
        return check_result("NOT_VERIFIABLE", "【作者未核對】Crossref 未提供作者資料，請人工查核。")
    if not parsed_authors:
        return check_result(
            "ISSUE",
            "【作者需查核】無法從文本解析任何作者，可能包含特殊字元或系統發生問題，請人工查核。\n"
            "註：中文作者、法人作者、底線代替同作者均會回報此問題，修訂時請以論叢格式為準。",
        )

    off_map = defaultdict(list)
    txt_map = defaultdict(list)
    off_case_map = defaultdict(list)
    txt_case_map = defaultdict(list)

    for a in official:
        name = normalize_name(a["family"])
        off_map[name].append(a)
        off_case_map[name].append(normalize_name_case_sensitive(a["family"]))
    for a in parsed_authors:
        name = normalize_name(a["family"])
        txt_map[name].append(a)
        txt_case_map[name].append(normalize_name_case_sensitive(a["family"]))

    off_counts = Counter({k: len(v) for k, v in off_map.items()})
    txt_counts = Counter({k: len(v) for k, v in txt_map.items()})

    problems = []

    missing = off_counts - txt_counts
    extra = txt_counts - off_counts

    case_problems = []
    for key in sorted(set(off_map) & set(txt_map)):
        if (
            off_counts[key] == txt_counts[key]
            and Counter(off_case_map[key]) != Counter(txt_case_map[key])
        ):
            official_display = ", ".join(a["family"] for a in off_map[key])
            text_display = ", ".join(a["family"] for a in txt_map[key])
            case_problems.append(
                "作者姓名大小寫不符，請以出版網站為準。"
                f"文本：{text_display}；Crossref：{official_display}"
            )

    if missing:
        names = []
        for key, count in missing.items():
            display = off_map[key][0]["family"] if off_map[key] else key
            names.extend([display] * count)
        problems.append("文本缺少作者：" + ", ".join(names))

    if extra:
        names = []
        for key, count in extra.items():
            display = txt_map[key][0]["family"] if txt_map[key] else key
            names.extend([display] * count)
        problems.append("多出作者：" + ", ".join(names))

    problems.extend(case_problems)

    # 只有該姓氏在兩邊都有時，比 initials；順序在另一個 check 處理
    for key in sorted(set(off_map) & set(txt_map)):
        off_entries = off_map[key]
        txt_entries = txt_map[key]

        off_initial_sets = sorted(
            tuple(a["initials"]) for a in off_entries if a["initials"]
        )
        txt_initial_sets = sorted(
            tuple(a["initials"]) for a in txt_entries if a["initials"]
        )

        # Crossref 若根本沒有 given name，不硬判 initials
        if off_initial_sets and off_initial_sets != txt_initial_sets:
            family = off_entries[0]["family"]
            official_display = [".".join(x) + "." for x in off_initial_sets]
            text_display = [".".join(x) + "." for x in txt_initial_sets]
            problems.append(
                f"{family} 的名字縮寫不符。文本：{text_display}；Crossref：{official_display}"
            )

    if problems:
        detail = "【作者需查核】" + "；".join(problems)
        if missing or extra:
            detail += (
                "\n註1：Crossref 會將人名後綴（Jr. / III 等）包含在姓氏中，"
                "若遇此類情況請以論叢格式為準。例：Green, W. G., III."
                "\n註2：Crossref 對非英語系作者的姓名有時會判斷錯誤，"
                "若遇此類情況請多方檢索作者資訊（機構成員簡介、著作列表等）進行判斷。"
            )
        return check_result("ISSUE", detail)

    return check_result("PASS", "作者姓名與 initials 符合（不含順序）。")


def check_author_order(meta, parsed_authors):
    official = official_authors(meta)
    if not official:
        return check_result("NOT_VERIFIABLE", "【作者順序未核對】Crossref 未提供作者資料。")
    if not parsed_authors:
        return check_result(
            "NOT_VERIFIABLE",
            "【作者順序未核對】無法從文本解析任何作者，因此無法判斷順序，請人工查核。",
        )

    off = [normalize_name(a["family"]) for a in official]
    txt = [normalize_name(a["family"]) for a in parsed_authors]

    # 若作者集合/人數不同，順序不單獨判錯，避免重複報錯
    if Counter(off) != Counter(txt):
        return check_result(
            "NOT_VERIFIABLE",
            "【作者順序未核對】作者資訊不符，請修正：作者姓名 or 作者人數 or 作者順序。"
        )

    if off == txt:
        return check_result("PASS", "作者順序符合。")

    official_display = " → ".join(a["family"] for a in official)
    text_display = " → ".join(a["family"] for a in parsed_authors)
    return check_result(
        "ISSUE",
        f"【作者順序需查核】作者順序不符，請以出版網站為準。文本：{text_display}；Crossref：{official_display}"
    )


def check_author_count(meta, parsed_authors):
    official = official_authors(meta)
    if not official:
        return check_result("NOT_VERIFIABLE", "【作者人數未核對】Crossref 未提供作者資料。")

    official_n = len(official)
    text_n = len(parsed_authors)

    if official_n == text_n:
        return check_result("PASS", f"作者人數正確：{official_n} 位。")

    return check_result(
        "ISSUE",
        f"【作者人數需查核】作者人數不符：Crossref 紀錄為 {official_n} 位；"
        f"文本解析到 {text_n} 位。請以出版網站為準。"
    )


def check_year(meta, raw_text):
    text_year = extract_year_from_reference(raw_text)
    years = get_crossref_years(meta)
    recommended = years["recommended"]

    available = {
        label: year
        for label, year in years.items()
        if label != "recommended" and year
    }

    if not available:
        return check_result("NOT_VERIFIABLE", "【年份未核對】Crossref 未提供可核對的出版年份。")
    if not text_year:
        return check_result(
            "ISSUE",
            "【年份需查核】文本未解析到年份，可能包含特殊字元或系統發生問題，"
            f"請人工查核。Crossref 建議年份為：{recommended}",
        )

    if recommended and text_year == recommended:
        return check_result("PASS", f"年份符合：{text_year}")

    # 若文本使用 online year，但 print/issued 另有年份，明確提示
    if text_year in available.values():
        dates = ", ".join(f"{k}={v}" for k, v in available.items())
        return check_result(
            "ISSUE",
            f"【年份需查核】文本引用的年份 ({text_year}) 存在，但 Crossref 建議年份為 {recommended}。\n"
            "註：此問題通常是因為文獻存在不同版本（例如持續增訂或更換出版社）。"
            "請根據 Reference 實際引用的版本，檢索出版網站或 PDF 版權頁；"
            "也請留意紙本書與電子書的區別，以紙本書為準。"
        )

    dates = ", ".join(f"{k}={v}" for k, v in available.items())
    return check_result(
        "ISSUE",
        f"【年份需查核】文本引用的年份 ({text_year}) 不存在；Crossref 建議年份為 {recommended}，"
        "請以出版網站為準。\n"
        "註：有些期刊會預先公開電子檔，因此可能會檢索到兩個年份，"
        "請一律以紙本出版（與卷期對應的年份）為準。"
    )


def check_journal(meta, parsed):
    official = get_crossref_journal(meta)
    text_journal = parsed.get("journal", "")

    if not official:
        return check_result("NOT_VERIFIABLE", "【期刊未核對】Crossref 未提供 Journal 資料，請以出版網站為準。")
    if not text_journal:
        return check_result(
            "ISSUE",
            "【期刊需查核】無法從文本解析 Journal，可能是 Title 後沒有正確使用句點區隔。"
            f"Crossref 建議期刊為：{official}",
        )

    if normalize_text(text_journal) == normalize_text(official):
        return check_result("PASS", "Journal 符合。")

    return check_result(
        "ISSUE",
        f"【期刊需查核】Journal 不符或使用不同縮寫（相似度 {similarity(text_journal, official):.3f}）。"
        "論叢格式原則上不允許期刊名稱用縮寫，請寫出完整名稱。"
        f"\n文本：{text_journal}\nCrossref：{official}"
    )


def combine_volume_issue_status(volume_status, issue_status):
    statuses = {volume_status["status"], issue_status["status"]}
    if "ISSUE" in statuses:
        return "ISSUE"
    if statuses == {"PASS"}:
        return "PASS"
    return "NOT_VERIFIABLE"


def check_volume_issue(meta, parsed):
    official_volume = str(meta.get("volume", "") or "").strip()
    official_issue = str(meta.get("issue", "") or "").strip()
    text_volume = str(parsed.get("volume", "") or "").strip()
    text_issue = str(parsed.get("issue", "") or "").strip()

    # Volume
    if not official_volume:
        vol = check_result(
            "NOT_VERIFIABLE",
            "【卷 / 期未核對】Crossref 未提供 Volume。\n"
            "註：此問題常見於尚未排入卷期的 online first 文獻，引用時依照論叢格式視為電子資源。\n"
            "例：.... Journal Title, Article 123456.",
        )
    elif not text_volume:
        vol = check_result(
            "ISSUE",
            "【卷 / 期需查核】文本未解析到 Volume，可能是 Reference 寫法不符合論叢格式，"
            f"或此文獻屬於其他類型資料。Crossref 建議卷數為：{official_volume}",
        )
    elif normalize_simple(text_volume) == normalize_simple(official_volume):
        vol = check_result("PASS", f"Volume={official_volume}")
    else:
        vol = check_result(
            "ISSUE",
            f"【卷 / 期需查核】Volume 不符。文本：{text_volume}；Crossref：{official_volume}",
        )

    # Issue
    if not official_issue:
        issue = check_result(
            "NOT_VERIFIABLE",
            "【卷 / 期未核對】Crossref 未提供 Issue。請檢索出版網站確認此文獻是否沒有期數，"
            "或補上正確的期數。\n註：有些期刊實際上有期數，但不會在文獻頁面標示出來。可以從期刊網站上 Volume/Issue 的選單進去確認。",
        )
    elif not text_issue:
        issue = check_result(
            "ISSUE",
            f"【卷 / 期需查核】文本未解析到 Issue；Crossref 建議期數為 {official_issue}，"
            "請檢索出版網站確認期數正確性。\n註：有些期刊實際上有期數，但不會在文獻頁面標示出來。可以從期刊網站上 Volume/Issue 的選單進去確認。",
        )
    elif normalize_simple(text_issue) == normalize_simple(official_issue):
        issue = check_result("PASS", f"Issue={official_issue}")
    else:
        issue = check_result(
            "ISSUE",
            f"【卷 / 期需查核】Issue 不符。文本：{text_issue}；Crossref：{official_issue}",
        )

    status = combine_volume_issue_status(vol, issue)
    # Volume、Issue 各自有標籤，只列出有問題的那一項
    details = [
        part["detail"]
        for part in (vol, issue)
        if part["status"] != "PASS"
    ]
    return check_result(
        status,
        "\n".join(details) or f"Volume：{vol['detail']}；Issue：{issue['detail']}",
    )


def check_pages(meta, parsed):
    official = str(meta.get("page", "") or "").strip()
    text_pages = str(parsed.get("pages", "") or "").strip()

    # 電子期刊用「, Article 編號」取代頁碼：和 Crossref 的 article-number 比對
    text_article = str(parsed.get("article", "") or "").strip()
    official_article = str(meta.get("article-number", "") or "").strip()
    if text_article and official_article:
        if normalize_simple(text_article) == normalize_simple(official_article):
            return check_result("PASS", f"Article 編號符合：{official_article}")
        return check_result(
            "ISSUE",
            f"【頁碼需查核】頁碼不符。文本：Article {text_article}；"
            f"Crossref：Article {official_article}",
        )

    if not official:
        return check_result(
            "NOT_VERIFIABLE",
            "【頁碼未核對】\nCrossref 未提供頁碼。若此文獻為期刊或編輯書之章節，"
            "依照論叢格式必須要有頁碼，請檢索出版網站確認。\n"
            "註：若此文獻為電子期刊論文，請以 “, Article + 編號.” 方式引用；"
            "若沒有頁碼也沒有編號，請改以合適的網路資源格式引用。",
        )
    if not text_pages:
        return check_result(
            "ISSUE",
            "【頁碼需查核】\n文本未解析到頁碼，可能是 Reference 寫法不符合論叢格式，"
            f"或此文獻屬於電子期刊論文。Crossref 建議頁碼為：{official}",
        )

    if normalize_pages(text_pages) == normalize_pages(official):
        return check_result("PASS", f"Pages 符合：{official}")

    return check_result(
        "ISSUE",
        f"【頁碼需查核】頁碼不符。文本：{text_pages}；Crossref：{official}"
    )


def check_publisher(meta, parsed):
    official = get_crossref_publisher(meta)
    text_publisher = str(parsed.get("publisher", "") or "").strip()
    if not official:
        return check_result(
            "NOT_VERIFIABLE",
            "【出版社未核對】Crossref 未提供 Publisher，請檢索出版網站確認。"
            "若能找到 PDF 的話，出版社資訊以版權頁為準。",
        )
    if not text_publisher:
        return check_result(
            "ISSUE",
            "【出版社需查核】文本未解析到 Publisher，可能是 Reference 寫法不符合論叢格式。"
            f"Crossref 建議出版社為：{official}",
        )
    if normalize_text(text_publisher) == normalize_text(official):
        return check_result("PASS", "Publisher 符合。")
    return check_result(
        "ISSUE",
        f"【出版社需查核】Publisher 不符。文本：{text_publisher}；Crossref：{official}\n"
        "註：依照論叢格式，出版社須寫出完整名稱（包含 Inc.、Ltd. 等），大小寫以書籍版權頁為準。",
    )


def check_book_title(meta, parsed):
    official = get_crossref_book_title(meta)
    text_title = str(parsed.get("book_title", "") or "").strip()
    if not official:
        return check_result("NOT_VERIFIABLE", "【編輯書名未核對】Crossref 未提供 Book Title，請檢索出版網站確認。")
    if not text_title:
        return check_result(
            "ISSUE",
            "【編輯書名需查核】文本未解析到 Book Title，可能是 Reference 引用的書名不符。"
            f"Crossref 建議書名為：{official}",
        )
    if normalize_text(text_title) == normalize_text(official):
        return check_result("PASS", "Book Title 符合。")
    return check_result(
        "ISSUE",
        f"【編輯書名需查核】Book Title 不符（相似度 {similarity(text_title, official):.3f}）。\n"
        "註：可能是 Reference 未使用 “. In…” 的編輯書格式，導致程式解析錯誤。",
    )


def check_edition(meta, parsed):
    official = get_crossref_edition(meta)
    text_edition = str(parsed.get("edition", "") or "").strip()
    if not official:
        return check_result(
            "NOT_VERIFIABLE",
            "【版次未核對】Crossref 未提供 Edition，請以文本引用的版次為準，檢索相應的出版資訊。若 Reference 未註明版次，預設引用第一版。",
        )
    if not text_edition:
        return check_result(
            "ISSUE",
            "【版次需查核】文本未解析到 Edition，請以文本引用的版次為準，檢索相應的出版資訊。若 Reference 未註明版次，預設引用第一版。",
        )
    if normalize_simple(text_edition) == normalize_simple(official):
        return check_result("PASS", "Edition 符合。")
    return check_result(
        "ISSUE",
        "【版次需查核】Crossref 提供的 Edition 與文本不符。請以文本引用的版次為準，檢索相應的出版資訊。若 Reference 未註明版次，預設引用第一版。",
    )


def check_editors(meta, parsed):
    official = get_crossref_editors(meta)
    if not official:
        return check_result("NOT_VERIFIABLE", "【編者未核對】Crossref 未提供 Editors，請檢索出版網站確認。")
    text_editors = str(parsed.get("editors", "") or "").strip()
    if not text_editors:
        return check_result(
            "ISSUE",
            "【編者需查核】文本未解析到 Editors，可能是 Reference 寫法不符合論叢格式。",
        )
    missing = [
        str(editor.get("family", "")).strip()
        for editor in official
        if editor.get("family")
        and normalize_name(editor["family"]) not in normalize_name(text_editors)
    ]
    if missing:
        return check_result(
            "ISSUE",
            "【編者需查核】Editors 不符。缺少編者：" + ", ".join(missing)
            + "\n註：有多位編者時，第一個逗號後的編者容易解析不到，請自行對照確認。",
        )
    return check_result(
        "PASS",
        "Editors 符合（編者格式與 Ed./Eds. 標記仍需人工確認）。",
    )


def type_specific_checks(doc_type, meta, parsed):
    if doc_type == "book":
        return {
            "Publisher": check_publisher(meta, parsed),
            "Edition": check_edition(meta, parsed),
            "Journal": check_result("N/A", "N/A (Book)"),
            "Volume/Issue": check_result("N/A", "N/A (Book)"),
            "Pages": check_result("N/A", "N/A (Book)"),
        }
    if doc_type == "book-chapter":
        return {
            "Book Title": check_book_title(meta, parsed),
            "Editors": check_editors(meta, parsed),
            "Publisher": check_publisher(meta, parsed),
            "Pages": check_pages(meta, parsed),
            "Journal": check_result("N/A", "N/A (Book Chapter)"),
            "Volume/Issue": check_result("N/A", "N/A (Book Chapter)"),
        }
    return {
        "Journal": check_journal(meta, parsed),
        "Volume/Issue": check_volume_issue(meta, parsed),
        "Pages": check_pages(meta, parsed),
    }


# ============================================================
# 單篇完整檢查
# ============================================================
def verify_reference(
    raw_text,
    supplied_doi="",
    rich_text_runs=None,
    previous_authors=None,
):
    raw_text = str(raw_text or "").strip()
    supplied_doi = normalize_doi(supplied_doi)
    parsed_authors = parse_reference_authors(raw_text, previous_authors)

    if not raw_text:
        return {
            "Overall": "ERROR",
            "Doc Type": "UNVERIFIED",
            "Italic": "NOT_VERIFIABLE",
            "Match Confidence": "",
            "Matched DOI": "",
            "Match Source": "",
            "Official Title": "",
            "Official Journal": "",
            "Official Volume": "",
            "Official Issue": "",
            "Official Pages": "",
            "DOI": "NOT_VERIFIABLE",
            "Title": "NOT_VERIFIABLE",
            "Authors": "NOT_VERIFIABLE",
            "Author Order": "NOT_VERIFIABLE",
            "Author Count": "NOT_VERIFIABLE",
            "Year": "NOT_VERIFIABLE",
            "Journal": "NOT_VERIFIABLE",
            "Volume/Issue": "NOT_VERIFIABLE",
            "Pages": "NOT_VERIFIABLE",
            "檢查結果與建議": "Reference 為空白。",
            "_sort_record": None,
            "_parsed_authors": parsed_authors,
        }

    meta, confidence, source = resolve_metadata(supplied_doi, raw_text)

    if not meta:
        return {
            "Overall": "NOT_FOUND",
            "Doc Type": "UNVERIFIED",
            "Italic": "NOT_VERIFIABLE",
            "Match Confidence": round(confidence, 3),
            "Matched DOI": "",
            "Match Source": source,
            "Official Title": "",
            "Official Journal": "",
            "Official Volume": "",
            "Official Issue": "",
            "Official Pages": "",
            "DOI": "NOT_VERIFIABLE",
            "Title": "NOT_VERIFIABLE",
            "Authors": "NOT_VERIFIABLE",
            "Author Order": "NOT_VERIFIABLE",
            "Author Count": "NOT_VERIFIABLE",
            "Year": "NOT_VERIFIABLE",
            "Journal": "NOT_VERIFIABLE",
            "Volume/Issue": "NOT_VERIFIABLE",
            "Pages": "NOT_VERIFIABLE",
            "檢查結果與建議": "Crossref 找不到可信的候選文獻。",
            "_sort_record": None,
            "_parsed_authors": parsed_authors,
        }

    doc_type = classify_doc_type(meta, raw_text)
    labels = metadata_labels(doc_type)
    official_container = (
        get_crossref_book_title(meta)
        if doc_type in {"book", "book-chapter"}
        else get_crossref_journal(meta)
    )

    # 身份信心過低時，只執行純文本格式規則，避免硬配不相關 metadata。
    if doc_type == "UNVERIFIED" or confidence < identity_threshold:
        format_findings = common_format_checks(
            raw_text,
            doc_type,
            rich_text_runs,
        )
        reason = (
            f"Crossref 文獻類型 {meta.get('type', '') or '未知'} 無法分流；"
            "未執行類型專屬 Metadata 校正。"
            if doc_type == "UNVERIFIED"
            else
            "【Reference 未核對】\n找不到匹配文獻，可能此文獻未收入 Crossref 資料庫，"
            "或屬於中文文獻。請人工查核，以出版網站為準，並根據論叢格式修訂。"
        )
        return {
            "Overall": "LOW_CONFIDENCE",
            "Doc Type": doc_type,
            "Italic": "NOT_VERIFIABLE",
            "Match Confidence": round(confidence, 3),
            "Matched DOI": doi_url(meta.get("DOI", "")),
            "Match Source": source,
            "Official Title": get_crossref_title(meta),
            "Official Journal": official_container,
            "Official Volume": str(meta.get("volume", "") or ""),
            "Official Issue": str(meta.get("issue", "") or ""),
            "Official Pages": str(meta.get("page", "") or ""),
            "DOI": "NOT_VERIFIABLE",
            "Title": "NOT_VERIFIABLE",
            "Authors": "NOT_VERIFIABLE",
            "Author Order": "NOT_VERIFIABLE",
            "Author Count": "NOT_VERIFIABLE",
            "Year": "NOT_VERIFIABLE",
            "Journal": "NOT_VERIFIABLE",
            "Volume/Issue": "NOT_VERIFIABLE",
            "Pages": "NOT_VERIFIABLE",
            "檢查結果與建議": "\n".join(
                (
                    [
                    reason,
                    "為避免誤判，未進行 Metadata 內容校正，僅執行純文本格式規則。"
                    ]
                    if doc_type == "UNVERIFIED"
                    else [reason]
                )
                + [
                    f["detail"] for f in format_findings
                ]
                + (
                    ["請人工確認 Matched DOI / Official Title。"]
                    if doc_type == "UNVERIFIED"
                    else []
                )
            ),
            "_sort_record": None,
            "_parsed_authors": parsed_authors,
        }

    if doc_type == "book":
        parsed = parse_book_reference_fields(
            raw_text,
            official_title=get_crossref_title(meta),
            official_publisher=get_crossref_publisher(meta),
        )
    elif doc_type == "book-chapter":
        parsed = parse_book_chapter_fields(
            raw_text,
            official_title=get_crossref_title(meta),
            official_book_title=get_crossref_book_title(meta),
            official_publisher=get_crossref_publisher(meta),
        )
    else:
        parsed = parse_reference_fields(
            raw_text,
            official_title=get_crossref_title(meta),
            official_journal=get_crossref_journal(meta),
        )
    checks = {
        "DOI": check_doi(meta, supplied_doi, extract_doi(raw_text)),
        "Title": check_title(meta, parsed),
        "Authors": check_authors(meta, parsed_authors),
        "Author Order": check_author_order(meta, parsed_authors),
        "Author Count": check_author_count(meta, parsed_authors),
        "Year": check_year(meta, raw_text),
    }
    checks.update(type_specific_checks(doc_type, meta, parsed))
    checks["Italic"] = check_italic_formatting(
        raw_text,
        rich_text_runs,
        doc_type,
        parsed,
    )
    format_findings = common_format_checks(
        raw_text,
        doc_type,
        rich_text_runs,
        journal_name=(
            parsed.get("journal", "")
            or get_crossref_journal(meta)
        ),
        title_texts=(
            parsed.get("title", ""),
            parsed.get("book_title", ""),
        ),
        issue_value=parsed.get("issue", ""),
    )
    checks["Format"] = (
        check_result("ISSUE", "\n".join(f["detail"] for f in format_findings))
        if format_findings
        else check_result("PASS", "共通格式規則符合。")
    )

    statuses = [x["status"] for x in checks.values()]
    if "ISSUE" in statuses:
        overall = "ISSUE"
    elif "NOT_VERIFIABLE" in statuses:
        overall = "PARTIAL"
    else:
        overall = "PASS"

    details = []
    for name, result in checks.items():
        # N/A（書、書章不適用的欄位）不需處理，不顯示
        if result["status"] not in {"PASS", "N/A"}:
            if name == "Format":
                details.append(result["detail"])
            elif str(result["detail"]).startswith("【"):
                # 文字已自帶中文標籤（例如【DOI 需查核】），不再加【名稱｜狀態】
                details.append(result["detail"])
            else:
                details.append(f"【{name}｜{result['status']}】{result['detail']}")

    if not details:
        detail_text = "9 項檢查均符合 Crossref metadata。"
    else:
        detail_text = "\n".join(details)

    sort_record = build_sort_record(
        raw_text,
        meta.get("author"),
        parsed_authors,
        parsed.get("title")
        or parsed.get("book_title")
        or get_crossref_title(meta),
    )

    return {
        "Overall": overall,
        "Doc Type": doc_type,
        "Match Confidence": round(confidence, 3),
        "Matched DOI": doi_url(meta.get("DOI", "")),
        "Match Source": source,
        "Official Title": get_crossref_title(meta),
        "Official Journal": official_container,
        "Official Book Title": (
            get_crossref_book_title(meta)
            if doc_type in {"book", "book-chapter"}
            else ""
        ),
        "Official Publisher": get_crossref_publisher(meta),
        "Official Edition": get_crossref_edition(meta),
        "Official Editors": ", ".join(
            str(editor.get("family", "")).strip()
            for editor in get_crossref_editors(meta)
            if editor.get("family")
        ),
        "Official Volume": str(meta.get("volume", "") or ""),
        "Official Issue": str(meta.get("issue", "") or ""),
        "Official Pages": str(meta.get("page", "") or ""),
        "DOI": checks["DOI"]["status"],
        "Title": checks["Title"]["status"],
        "Authors": checks["Authors"]["status"],
        "Author Order": checks["Author Order"]["status"],
        "Author Count": checks["Author Count"]["status"],
        "Year": checks["Year"]["status"],
        "Journal": checks["Journal"]["status"],
        "Book Title": checks.get("Book Title", {}).get("status", "N/A"),
        "Editors": checks.get("Editors", {}).get("status", "N/A"),
        "Publisher": checks.get("Publisher", {}).get("status", "N/A"),
        "Edition": checks.get("Edition", {}).get("status", "N/A"),
        "Volume/Issue": checks["Volume/Issue"]["status"],
        "Pages": checks["Pages"]["status"],
        "Format": checks["Format"]["status"],
        "Italic": checks["Italic"]["status"],
        "檢查結果與建議": detail_text,
        "_sort_record": sort_record,
        "_parsed_authors": parsed_authors,
    }


# ============================================================
# Streamlit 主流程
# ============================================================
if uploaded_file:
    try:
        entries = reference_entries(
            read_entries(uploaded_file),
            reference_heading,
            stop_heading,
        )

        if entries is None:
            st.error(
                "❌ 找不到參考文獻章節。請在左側的「References 章節標題」"
                "填入稿件使用的標題。"
            )
            st.stop()

        if not entries:
            st.error("❌ 參考文獻標題後面沒有找到任何文獻，請確認稿件內容。")
            st.stop()

        # 先列出來讓人確認分段，再開始檢查
        preview_df = pd.DataFrame(
            [
                {
                    "序號": number,
                    "文獻": entry.text,
                    "提醒": segmentation_warnings(entry.text),
                }
                for number, entry in enumerate(entries, start=1)
            ]
        )
        suspicious_df = preview_df[preview_df["提醒"] != ""]

        st.subheader(f"📋 找到 {len(entries)} 筆文獻")
        st.caption(
            "請先確認筆數和每一筆的分段。需要修改時，請改 Word 後重新上傳。"
        )

        column_config = {
            "序號": st.column_config.NumberColumn(width=60),
            "文獻": st.column_config.TextColumn(width="large"),
        }

        if not suspicious_df.empty:
            st.warning(f"有 {len(suspicious_df)} 筆的分段可能有問題，請先確認：")
            st.dataframe(
                suspicious_df,
                use_container_width=True,
                hide_index=True,
                column_config=column_config,
            )

        st.dataframe(
            preview_df,
            use_container_width=True,
            hide_index=True,
            column_config=column_config,
        )

        if st.button(
            f"🚀 確認無誤，開始校對 {len(entries)} 筆文獻", type="primary"
        ):
            st.info("正在連線 Crossref、辨識文獻類型並進行對應格式比對，請稍候……")

            results = []
            progress_bar = st.progress(0)
            status_text = st.empty()
            total = len(entries)
            reference_texts = [entry.text for entry in entries]
            author_keys = [
                normalize_author_block(extract_author_block(raw_ref))
                if extract_year_from_reference(raw_ref)
                else ""
                for raw_ref in reference_texts
            ]
            duplicate_author_rows = find_duplicate_author_rows(author_keys)
            sort_records = []
            previous_reference_authors = []

            for pos, raw_ref in enumerate(reference_texts):

                supplied_doi = extract_doi(raw_ref)

                try:
                    verified = verify_reference(
                        raw_ref,
                        supplied_doi,
                        rich_text_runs=entries[pos].runs,
                        previous_authors=previous_reference_authors,
                    )
                except requests.exceptions.Timeout:
                    verified = {"Overall": "ERROR", "檢查結果與建議": "Crossref API 連線逾時。"}
                except requests.exceptions.RequestException as e:
                    verified = {"Overall": "ERROR", "檢查結果與建議": f"Crossref API 連線錯誤：{e}"}
                except Exception as e:
                    verified = {"Overall": "ERROR", "檢查結果與建議": f"解析失敗：{e}"}

                sort_record = verified.pop("_sort_record", None)
                parsed_authors = verified.pop("_parsed_authors", None)
                if parsed_authors is None:
                    parsed_authors = parse_reference_authors(
                        raw_ref,
                        previous_reference_authors,
                    )

                if sort_record is not None:
                    previous_reference_authors = sort_record["authors"] or []
                else:
                    previous_reference_authors = parsed_authors

                if sort_record:
                    sort_record["row_number"] = pos + 1
                    sort_records.append(sort_record)

                if pos in duplicate_author_rows:
                    warning = (
                        "【格式需查核】作者名單與較早的文獻完全相同；"
                        "此筆作者應以底線取代，並在底線後加句點。"
                    )
                    existing_suggestion = verified.get("檢查結果與建議", "")
                    verified["檢查結果與建議"] = "\n".join(
                        part
                        for part in (existing_suggestion, warning)
                        if part
                    )
                    verified["Format"] = "ISSUE"
                    if verified.get("Overall") in {"PASS", "PARTIAL"}:
                        verified["Overall"] = "ISSUE"

                output = {
                    "Reference": raw_ref,
                    "Input DOI": supplied_doi,
                }
                output.update(verified)
                results.append(output)

                progress_bar.progress((pos + 1) / total)
                status_text.text(f"正在處理 {pos + 1} / {total}")

            for row_number, warnings in find_sorting_issues(sort_records).items():
                output = results[row_number - 1]
                sort_warning = "【排序需查核】" + "\n".join(warnings)
                existing_suggestion = output.get("檢查結果與建議", "")
                output["檢查結果與建議"] = "\n".join(
                    part
                    for part in (existing_suggestion, sort_warning)
                    if part
                )
                output["Format"] = "ISSUE"
                if output.get("Overall") in {"PASS", "PARTIAL"}:
                    output["Overall"] = "ISSUE"

            res_df = pd.DataFrame(results)
            st.success("✅ 校對完成！")

            st.subheader("📊 結果統計")
            counts = res_df["Overall"].value_counts() if "Overall" in res_df.columns else {}

            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("總文獻數", len(res_df))
            c2.metric("PASS", int(counts.get("PASS", 0)))
            c3.metric("PARTIAL", int(counts.get("PARTIAL", 0)))
            c4.metric("ISSUE", int(counts.get("ISSUE", 0)))
            c5.metric(
                "需人工確認",
                int(counts.get("LOW_CONFIDENCE", 0))
                + int(counts.get("NOT_FOUND", 0))
                + int(counts.get("ERROR", 0)),
            )

            status_options = list(res_df["Overall"].dropna().unique())
            selected_status = st.multiselect(
                "篩選 Overall Status",
                options=status_options,
                default=status_options,
            )

            filtered = res_df[res_df["Overall"].isin(selected_status)]

            display_cols = [
                "Reference",
                "Input DOI",
                "Matched DOI",
                "Doc Type",
                "Overall",
                "Match Confidence",
                "DOI",
                "Title",
                "Authors",
                "Author Order",
                "Author Count",
                "Year",
                "Journal",
                "Book Title",
                "Editors",
                "Publisher",
                "Edition",
                "Volume/Issue",
                "Pages",
                "Format",
                "Italic",
                "檢查結果與建議",
            ]
            display_cols = [c for c in display_cols if c in filtered.columns]

            st.subheader("✅ 9 項校對結果")
            st.dataframe(
                filtered[display_cols],
                use_container_width=True,
                height=650,
            )

            with st.expander("查看 Crossref 官方 Metadata 欄位"):
                meta_cols = [
                    "Reference",
                    "Matched DOI",
                    "Doc Type",
                    "Official Title",
                    "Official Journal",
                    "Official Book Title",
                    "Official Publisher",
                    "Official Edition",
                    "Official Editors",
                    "Official Volume",
                    "Official Issue",
                    "Official Pages",
                    "Match Source",
                ]
                meta_cols = [c for c in meta_cols if c in res_df.columns]
                st.dataframe(res_df[meta_cols], use_container_width=True)

            csv_data = res_df.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                "📥 下載完整校對報告 (.csv)",
                data=csv_data,
                file_name=(
                    f"{Path(uploaded_file.name).stem}"
                    "_文獻格式報告.csv"
                ),
                mime="text/csv",
            )

    except Exception as e:
        st.error(f"讀取檔案失敗：{e}")
