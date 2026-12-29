import re
import unicodedata


def normalize_author_block(author_block):
    author_block = re.sub(
        r"^\s*(?:\[\s*\d+\s*\]|\d+[.)]?)(?:\s*\|\s*|\s+)",
        "",
        str(author_block or ""),
        count=1,
    )
    author_block = unicodedata.normalize("NFKC", author_block)
    author_block = re.sub(r"\s+", " ", author_block).strip(
        " \t\r\n,;.，。；："
    )
    return author_block if any(char.isalpha() for char in author_block) else ""


def find_duplicate_author_rows(author_keys):
    first_occurrence = {}
    duplicates = {}

    for row_index, key in enumerate(author_keys):
        if not key:
            continue

        if key in first_occurrence:
            duplicates[row_index] = first_occurrence[key]
        else:
            first_occurrence[key] = row_index

    return duplicates
