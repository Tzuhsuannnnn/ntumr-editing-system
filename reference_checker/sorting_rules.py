import re
import unicodedata

from utils.lang import is_chinese, reference_author_part


_DATE_PATTERN = re.compile(
    r"\bin\s+press\b|\bn\.d\.(?!\w)|\b(?:19|20)\d{2}[a-z]?\b",
    flags=re.I,
)
_TITLE_ARTICLE_PATTERN = re.compile(r"^(?:a|an|the)\b[\s:,-]*", flags=re.I)
_DASHES_AND_APOSTROPHES = str.maketrans("", "", "-‐‑‒–—'’‘`")


def _remove_accents(text):
    normalized = unicodedata.normalize("NFKD", str(text or "").lower())
    return "".join(char for char in normalized if not unicodedata.combining(char))


def normalize_author_surname(surname):
    normalized = _remove_accents(surname).translate(_DASHES_AND_APOSTROPHES)
    return " ".join(normalized.split())


def normalize_title(title):
    normalized = _remove_accents(title)
    normalized = _TITLE_ARTICLE_PATTERN.sub("", normalized)
    normalized = re.sub(r"[^a-z0-9]+", " ", normalized)
    return " ".join(normalized.split())


def _initials_key(initials):
    if isinstance(initials, str):
        initials = re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿ]", initials)
    return tuple(str(initial).upper() for initial in (initials or ()))


def _date_parts(raw_reference):
    match = _DATE_PATTERN.search(str(raw_reference or ""))
    if not match:
        return None

    token = match.group(0).strip()
    lowered = token.lower()
    if lowered.startswith("in"):
        return {"category": 2, "year": 0, "suffix": "", "label": "in press"}
    if lowered.startswith("n."):
        return {"category": 0, "year": 0, "suffix": "", "label": "n.d."}

    year_match = re.fullmatch(r"((?:19|20)\d{2})([a-z]?)", token, flags=re.I)
    return {
        "category": 1,
        "year": int(year_match.group(1)),
        "suffix": year_match.group(2).lower(),
        "label": token,
    }


def is_repeated_author_marker(raw_reference):
    raw_reference = str(raw_reference or "")
    date_match = _DATE_PATTERN.search(raw_reference)
    if not date_match:
        return False

    author_block = raw_reference[:date_match.start()]
    author_block = re.sub(r"^\s*\d+\s*[.)]\s*", "", author_block)
    # 年份寫成 (2013) 時，左括號不屬於作者
    author_block = author_block.rstrip(" \t\r\n\xa0(（")
    author_block = author_block.strip().strip(".").strip()
    return bool(
        "_" in author_block
        and re.fullmatch(r"[\s._]+", author_block)
    )


def _crossref_authors(crossref_authors, parsed_authors):
    crossref_authors = crossref_authors or []
    group_names = [
        str(author.get("name", "") or "").strip()
        for author in crossref_authors
        if str(author.get("name", "") or "").strip()
    ]
    if group_names:
        return [{"family": name, "initials": []} for name in group_names]

    if parsed_authors:
        return [
            {
                "family": str(author.get("family", "") or "").strip(),
                "initials": author.get("initials", []),
            }
            for author in parsed_authors
            if str(author.get("family", "") or "").strip()
        ]

    if not crossref_authors:
        return []

    return [
        {
            "family": _crossref_family(author),
            "initials": re.findall(
                r"[A-Za-zÀ-ÖØ-öø-ÿ]",
                str(author.get("given", "") or ""),
            ),
        }
        for author in crossref_authors
        if _crossref_family(author)
    ]


def _crossref_family(author):
    family = str(author.get("family", "") or "").strip()
    particle = str(author.get("non-dropping-particle", "") or "").strip()
    if particle and not family.lower().startswith(particle.lower() + " "):
        family = f"{particle} {family}".strip()
    return family


def build_sort_record(
    raw_reference,
    crossref_authors,
    parsed_authors,
    title,
):
    """Build sorting data only when Crossref resolved the reference."""
    title = str(title or "").strip()
    if is_chinese(reference_author_part(raw_reference)):
        return None

    repeat_author = is_repeated_author_marker(raw_reference)
    if repeat_author and parsed_authors:
        authors = [
            {
                "family": str(author.get("family", "") or "").strip(),
                "initials": author.get("initials", []),
            }
            for author in parsed_authors
            if str(author.get("family", "") or "").strip()
        ]
    else:
        authors = _crossref_authors(crossref_authors, parsed_authors)
    if repeat_author and not authors:
        return None

    date = _date_parts(raw_reference)
    if not date:
        return None
    if authors:
        author_label = authors[0]["family"]
    else:
        author_label = title

    return {
        "authors": authors or None,
        "title": title,
        "title_key": normalize_title(title),
        "date": date,
        "label": f"{author_label}, {date['label']}",
        "repeat_author": repeat_author,
    }


def sort_key(record):
    title_key = record["title_key"]
    authors = record["authors"]
    if authors:
        first_author = authors[0]
        author_key = (
            normalize_author_surname(first_author["family"]),
            _initials_key(first_author.get("initials")),
            0 if len(authors) == 1 else 1,
            tuple(
                (
                    normalize_author_surname(author["family"]),
                    _initials_key(author.get("initials")),
                )
                for author in authors[1:]
            ),
        )
    else:
        author_key = (title_key, (), 0, ())

    date = record["date"]
    return (
        *author_key,
        date["category"],
        date["year"],
        title_key,
    )


def find_sorting_issues(records):
    """Return row-numbered order and same-year suffix suggestions."""
    issues = {}
    keyed_records = [
        (record, sort_key(record))
        for record in records
    ]

    for index, (record, key) in enumerate(keyed_records):
        earlier_out_of_order = next(
            (
                previous
                for previous, previous_key in keyed_records[:index]
                if key < previous_key
            ),
            None,
        )
        if earlier_out_of_order:
            row_number = record["row_number"]
            earlier_row_number = earlier_out_of_order["row_number"]
            issues.setdefault(row_number, []).append(
                f"第 {row_number} 條（{record['label']}）應排在"
                f"第 {earlier_row_number} 條（{earlier_out_of_order['label']}）之前。"
            )

    same_author_year = {}
    for record in records:
        date = record["date"]
        if date["category"] != 1 or not date["suffix"]:
            continue
        authors = record["authors"]
        author_key = tuple(
            (
                normalize_author_surname(author["family"]),
                _initials_key(author.get("initials")),
            )
            for author in (authors or ())
        )
        same_author_year.setdefault((author_key, date["year"]), []).append(record)

    for (_, year), year_records in same_author_year.items():
        by_title = sorted(year_records, key=lambda record: record["title_key"])
        for earlier, later in zip(by_title, by_title[1:]):
            earlier_suffix = earlier["date"]["suffix"]
            later_suffix = later["date"]["suffix"]
            if earlier_suffix > later_suffix:
                row_number = later["row_number"]
                issues.setdefault(row_number, []).append(
                    f"第 {row_number} 條（{later['label']}）的年份後綴需依標題排序；"
                    f"忽略開頭的 A / An / The 後，標題較前者應用較前的後綴"
                    f"（例如 {year}a、{year}b）。"
                )

    return issues
