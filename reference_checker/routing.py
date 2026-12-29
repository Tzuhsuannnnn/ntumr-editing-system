TYPE_ALIASES = {
    "journal-article": "journal-article",
    "book": "book",
    "monograph": "book",
    "edited-book": "book",
    "reference-book": "book",
    "book-chapter": "book-chapter",
}


def classify_doc_type(meta, raw_text=""):
    """Map Crossref types to the three supported citation families."""
    crossref_type = str(meta.get("type", "") or "").strip().lower()
    if crossref_type in TYPE_ALIASES:
        return TYPE_ALIASES[crossref_type]

    text = str(raw_text or "").lower()
    if " in " in text or " ed.)" in text or " eds.)" in text:
        return "book-chapter"
    return "UNVERIFIED"


def metadata_labels(doc_type):
    if doc_type == "book":
        return {
            "container": "Book Title",
            "official_container": "Official Book Title",
        }
    if doc_type == "book-chapter":
        return {
            "container": "Book Title",
            "official_container": "Official Book Title",
        }
    return {
        "container": "Journal",
        "official_container": "Official Journal",
    }
