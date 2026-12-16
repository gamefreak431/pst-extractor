"""Extract emails and contacts from an Outlook .pst file into CSV files."""


def excel_length(text: str) -> int:
    """Return the length of text as Excel counts it (UTF-16 code units)."""
    return len(text.encode("utf-16-le")) // 2
