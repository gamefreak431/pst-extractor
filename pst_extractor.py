"""Extract emails and contacts from an Outlook .pst file into CSV files."""

import unicodedata
from dataclasses import dataclass
from zoneinfo import ZoneInfo

READPST_FLAGS = ["-r", "-j", "0", "-b"]
READPST_DIR_NAME = "readpst_output"
MULTI_VALUE_DELIMITER = "; "
EXCEL_CELL_LIMIT = 32_767  # Excel's limit, not a preference
TRUNCATION_MARKER = " [TRUNCATED]"
FORMULA_PREFIXES = ("=", "+", "-", "@")
OUTPUT_TIMEZONE = ZoneInfo("Australia/Melbourne")
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"
CSV_ENCODING = "utf-8-sig"


@dataclass
class Conversion:
    folders: int | None  # None = couldn't be read from readpst's messages
    skipped: int | None


@dataclass
class Counts:
    found: int = 0
    written: int = 0
    skipped: int = 0


@dataclass
class Contact:
    name: str
    company: str
    job_title: str
    emails: list[str]
    phones: list[str]
    fax_numbers: list[str]
    pager_numbers: list[str]


@dataclass
class AddressRecord:
    display_names: dict[str, None]  # a dict used as an ordered set
    contact_names: dict[str, None]
    phones: dict[str, None]


Addresses = dict[str, AddressRecord]  # key: lowercased address
NameLookup = dict[
    str, set[str]
]  # key: name_key(name), value: every address seen for it


@dataclass
class RecipientLists:
    lookup: NameLookup
    unreadable: int


def excel_length(text: str) -> int:
    """Return the length of text as Excel counts it (UTF-16 code units)."""
    return len(text.encode("utf-16-le")) // 2


def excel_safe(text: str) -> str:
    """Return text made safe for one Excel cell.

    1. Changes every line ending to "\\n", then removes control characters
       other than line breaks and tabs, and spaces at the start and end.
    2. Adds an apostrophe if the text starts with a formula character, or
       is only digits and spaces starting with 0, so Excel keeps it as text.
    3. Cuts it to EXCEL_CELL_LIMIT, counted as Excel does, ending with
       TRUNCATION_MARKER and without splitting an emoji.
    """
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = "".join(
        char for char in text if unicodedata.category(char) != "Cc" or char in "\n\t"
    ).strip()

    needs_apostrophe = text.startswith(FORMULA_PREFIXES) or (
        text.replace(" ", "").isdigit() and text.startswith("0")
    )
    if needs_apostrophe:
        text = f"'{text}"

    if excel_length(text) > EXCEL_CELL_LIMIT:
        byte_limit = (EXCEL_CELL_LIMIT - excel_length(TRUNCATION_MARKER)) * 2
        text = (
            text.encode("utf-16-le")[:byte_limit].decode("utf-16-le", errors="ignore")
            + TRUNCATION_MARKER
        )

    return text
