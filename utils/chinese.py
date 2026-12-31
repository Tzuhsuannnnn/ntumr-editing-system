import regex as reg
import unicodedata

from .lang import is_chinese
from .years import expand_years, segment_split_pattern, year_list


YEAR_TOKEN = (
    r"民國\s*\d{1,3}\s*年|"
    r"(?:19|20)\d{2}[a-z]?|"
    r"n\.d\.|出版中"
)
YEAR_PATTERN = reg.compile(YEAR_TOKEN, flags=reg.I)
# 合寫多個年份：（王大明，2020，2024）
YEAR_LIST_PATTERN = reg.compile(year_list(YEAR_TOKEN), flags=reg.I)
BRACKET_PATTERN = reg.compile(
    r"(?P<open>（|\()(?P<content>[^（）()]*)"
    r"(?P<close>）|\))"
)
AUTHOR_SEPARATOR_PATTERN = r"\s*(?:、|與|和|及|,|，|and|&)\s*"
# 「等人」或「等」都視為省略其他作者，例如（黃輝雄等，2012）
ET_AL_PATTERN = reg.compile(r"等人?\s*$")


def normalize_chinese_author(author: str) -> str:
    normalized = unicodedata.normalize("NFKC", str(author or "")).strip()
    return reg.sub(r"[\s，,、;；。・·]+", "", normalized)


def _normalize_chinese_year(year_raw: str) -> str:
    roc_match = reg.fullmatch(
        r"民國\s*(\d{1,3})\s*年",
        year_raw,
        flags=reg.I,
    )
    if roc_match:
        return str(int(roc_match.group(1)) + 1911)

    return year_raw.lower().strip()


def _normalize_chinese_years(years_text: str) -> list[str]:
    return list(
        dict.fromkeys(
            _normalize_chinese_year(year)
            for year in expand_years(years_text, YEAR_TOKEN)
        )
    )


def _clean_author_part(author_part: str) -> str:
    author_part = reg.sub(
        r"^\s*(?:\[\s*\d+\s*\]|\d+[.)]?)\s*",
        "",
        author_part,
        count=1,
    )
    return author_part.strip(" \t\r\n.,，、;；:：()（）")


def _split_chinese_authors(author_part: str) -> list[str]:
    cleaned = _clean_author_part(author_part)
    return [
        author.strip(" \t\r\n.,，、;；:：()（）")
        for author in reg.split(AUTHOR_SEPARATOR_PATTERN, cleaned)
        if author.strip(" \t\r\n.,，、;；:：()（）")
    ]


def parse_chinese_reference(raw: str) -> dict | None:
    text = str(raw or "").strip()
    year_match = YEAR_PATTERN.search(text)
    if not year_match:
        return None

    author_part = _clean_author_part(text[:year_match.start()])
    if not is_chinese(author_part):
        return None

    authors = _split_chinese_authors(author_part)
    if not authors:
        return None

    year_raw = year_match.group(0)
    return {
        "authors": authors,
        "year": _normalize_chinese_year(year_raw),
        "year_raw": year_raw,
        "raw": text,
    }


def _known_author_tokens(author_part: str, known_authors: list[str]) -> list[str]:
    tokens = _split_chinese_authors(ET_AL_PATTERN.sub("", author_part))
    known_by_normalized = {
        normalize_chinese_author(author): author
        for author in known_authors
        if is_chinese(author)
    }
    authors = []
    for token in tokens:
        normalized = normalize_chinese_author(token)
        matched = known_by_normalized.get(normalized)
        if matched:
            authors.append(matched)
        elif reg.fullmatch(r"\p{Han}{2,10}", normalized):
            authors.append(token)
    return authors


def _citation_year_match(text: str):
    return YEAR_PATTERN.search(text)


def _parenthetical_chinese_citations(
    text: str,
    known_authors: list[str],
) -> list[dict]:
    citations = []
    for bracket_match in BRACKET_PATTERN.finditer(text):
        content = bracket_match.group("content")
        separators = list(
            reg.finditer(
                segment_split_pattern(YEAR_TOKEN), content, flags=reg.I
            )
        )
        segment_bounds = [
            (0, separators[0].start() if separators else len(content))
        ]
        segment_bounds.extend(
            (separator.end(), separators[index + 1].start()
             if index + 1 < len(separators)
             else len(content))
            for index, separator in enumerate(separators)
        )

        for start, end in segment_bounds:
            segment = content[start:end]
            year_match = _citation_year_match(segment)
            if not year_match:
                continue

            before_year = segment[:year_match.start()].rstrip()
            comma_match = reg.search(r"([，,])\s*$", before_year)
            author_part = (
                before_year[:comma_match.start()].strip()
                if comma_match
                else before_year.strip()
            )
            if not is_chinese(author_part):
                continue

            authors = _known_author_tokens(author_part, known_authors)
            if not authors:
                continue

            raw_segment = segment.strip()
            years_text = YEAR_LIST_PATTERN.match(
                segment, year_match.start()
            ).group(0)
            leading_space = len(segment) - len(segment.lstrip())
            citations.append(
                {
                    "authors": authors,
                    "year": _normalize_chinese_year(year_match.group(0)),
                    "years": _normalize_chinese_years(years_text),
                    "years_text": years_text,
                    "et_al": bool(ET_AL_PATTERN.search(author_part)),
                    "raw": raw_segment,
                    "position": (
                        bracket_match.start("content")
                        + start
                        + leading_space
                    ),
                    "bracket": (
                        "full"
                        if bracket_match.group("open") == "（"
                        else "half"
                    ),
                    "comma": (
                        "full"
                        if comma_match and comma_match.group(1) == "，"
                        else "half"
                        if comma_match
                        else None
                    ),
                    "citation_type": "Parenthetical",
                    "citation_in_text": bracket_match.group(0),
                }
            )

    return citations


def _narrative_chinese_citations(
    text: str,
    known_authors: list[str],
) -> list[dict]:
    names = sorted(
        {
            author
            for author in known_authors
            if is_chinese(author)
        },
        key=len,
        reverse=True,
    )
    if not names:
        return []

    name_pattern = "|".join(reg.escape(name) for name in names)
    # 名單要先括起來，「與／、＋下一位作者」才會接在每個名字後面；
    # 允許重複，三位以上作者（甲、乙與丙）也能完整讀到。
    # 也讀「甲，乙」「甲, 乙 and 丙」這類不合規定的連接方式，讀進來後由內文格式第 10 條提示。
    name = rf"(?:{name_pattern})"
    author_sequence = (
        rf"{name}"
        rf"(?:\s*(?:與|和|、|及|,|，|and|&)\s*{name})*"
    )
    pattern = reg.compile(
        rf"(?P<authors>{author_sequence})"
        rf"(?P<et_al>\s*等人?)?"
        rf"(?:\s*[,，])?"
        rf"\s*(?P<open>（|\()"
        rf"\s*(?P<years>{year_list(YEAR_TOKEN)})\s*"
        rf"(?P<close>）|\))",
        flags=reg.I,
    )

    citations = []
    for match in pattern.finditer(text):
        authors = _known_author_tokens(
            match.group("authors"),
            names,
        )
        if not authors:
            continue
        citations.append(
            {
                "authors": authors,
                "year": _normalize_chinese_years(match.group("years"))[0],
                "years": _normalize_chinese_years(match.group("years")),
                "years_text": match.group("years"),
                "et_al": bool(match.group("et_al")),
                "raw": match.group(0),
                "position": match.start(),
                "bracket": "full" if match.group("open") == "（" else "half",
                "comma": None,
                "citation_type": "Narrative",
                "citation_in_text": match.group(0),
            }
        )
    return citations


def extract_chinese_citations(
    text: str,
    known_authors: list[str],
) -> list[dict]:
    paragraph = str(text or "")
    citations = _parenthetical_chinese_citations(
        paragraph,
        known_authors,
    )
    citations.extend(
        _narrative_chinese_citations(paragraph, known_authors)
    )
    citations.sort(key=lambda citation: citation["position"])
    return citations
