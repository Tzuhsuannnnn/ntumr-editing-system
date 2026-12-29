import regex as reg


REFERENCE_DATE_PATTERN = reg.compile(
    r"民國\s*\d{1,3}\s*年|"
    r"(?:19|20)\d{2}[a-z]?|"
    r"n\.d\.|出版中|in\s+press",
    flags=reg.I,
)


def is_chinese(author_part: str) -> bool:
    """Return whether an author part contains a Han character."""
    return bool(reg.search(r"\p{Han}", str(author_part or "")))


def reference_author_part(reference: str) -> str:
    """Return the text before the first recognized reference date."""
    text = str(reference or "")
    match = REFERENCE_DATE_PATTERN.search(text)
    return text[:match.start()] if match else text
