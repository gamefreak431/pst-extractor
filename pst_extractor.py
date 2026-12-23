"""Extract emails and contacts from an Outlook .pst file into CSV files."""

import logging
import re
import shutil
import subprocess
import unicodedata
from collections.abc import Iterator
from dataclasses import dataclass
from email.header import Header, decode_header, make_header
from email.message import Message
from email.utils import getaddresses
from enum import IntEnum
from pathlib import Path
from zoneinfo import ZoneInfo

try:
    import pypff
except ImportError:
    pypff = None

logger = logging.getLogger(__name__)

READPST_FLAGS = ["-r", "-j", "0", "-b"]
READPST_DIR_NAME = "readpst_output"
MULTI_VALUE_DELIMITER = "; "
EXCEL_CELL_LIMIT = 32_767  # Excel's limit, not a preference
TRUNCATION_MARKER = " [TRUNCATED]"
FORMULA_PREFIXES = ("=", "+", "-", "@")
OUTPUT_TIMEZONE = ZoneInfo("Australia/Melbourne")
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"
CSV_ENCODING = "utf-8-sig"
FOLDER_LINE = re.compile(r'\t"(.*)" - (\d+) items done, (\d+) items skipped\.')
EMAIL_CLASSES = ("IPM.Note", "IPM.Schedule.Meeting", "REPORT")
READPST_PLACEHOLDERS = ("MAILER-DAEMON",)  # names readpst writes when it has no address
EMAIL_ADDRESS_REGEX = re.compile(r"[^\s<>;,\"]+@[^\s<>;,\"]+")


class PropertyTag(IntEnum):
    """What a PST entry holds, as its MAPI property number."""

    MESSAGE_CLASS = 0x001A  # e.g. IPM.Note, IPM.Appointment
    DISPLAY_NAME = 0x3001  # a recipient's name
    EMAIL_ADDRESS = 0x3003  # an address, or an internal Exchange ID
    SMTP_ADDRESS = 0x39FE  # an internet address


class ValueType(IntEnum):
    """How a PST text entry is encoded."""

    UNICODE = 0x001F  # UTF-16LE
    STRING8 = 0x001E  # 8-bit text, read as cp1252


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


class ExtractorError(Exception):
    """A problem that stops the whole run."""


def convert_pst(pst_path: Path, readpst_dir: Path) -> Conversion:
    """Convert the PST into readpst_dir and return readpst's folder and skip counts.

    Both counts are None if readpst's folder lines couldn't be read.
    """
    readpst_installed = shutil.which("readpst")
    if not readpst_installed:
        raise ExtractorError(
            "readpst not installed on system.\n"
            "Enter:\n"
            "Mac: 'brew install libpst' or\n"
            "Linux: 'sudo apt install pst-utils' in the terminal and try again"
        )

    readpst_dir.mkdir(parents=True, exist_ok=True)
    try:
        readpst_output = subprocess.run(
            ["readpst", *READPST_FLAGS, "-o", str(readpst_dir), str(pst_path)],
            check=True,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        readpst_stdout = readpst_output.stdout
        folder_counts = re.findall(FOLDER_LINE, readpst_stdout)

        no_output_files = not (
            find_output_files(readpst_dir, "mbox")
            or find_output_files(readpst_dir, "contacts")
        )

        if no_output_files:
            raise ExtractorError("readpst produced no emails or contacts")

        if not folder_counts:
            return Conversion(
                folders=None,
                skipped=None,
            )

        return Conversion(
            folders=len(folder_counts),
            skipped=sum(int(num[2]) for num in folder_counts),
        )
    except subprocess.CalledProcessError as err:
        raise ExtractorError(f"readpst failed: {err.stderr or err.stdout}") from err


def find_output_files(readpst_dir: Path, kind: str) -> list[Path]:
    """
    Return readpst's files of one kind ('mbox' or 'contacts'), sorted.
    readpst adds eight digits to a file's name if the name is already taken.
    """
    name_pattern = re.compile(rf"{kind}(\d{{8}})?")
    return sorted(
        file_path
        for file_path in readpst_dir.rglob(f"{kind}*")
        if file_path.is_file() and name_pattern.fullmatch(file_path.name)
    )


def read_recipient_lists(pst_path: Path, addresses: Addresses) -> RecipientLists:
    """Read every email's recipient list straight from the PST.

    Adds each address to addresses, which is changed in place. Returns a
    lookup of names to addresses, and how many items couldn't be read. Those
    are logged and skipped.

    Raises ExtractorError if libpff-python is missing, too old or can't open
    the PST.
    """
    if not pypff:
        raise ExtractorError(
            "libpff-python not installed: run 'uv sync' and try again."
        )
    if not hasattr(pypff.message, "recipients"):
        raise ExtractorError(
            "libpff-python is too old to read recipients: run 'uv sync' and try again."
        )

    try:
        pst_file = pypff.file()
        pst_file.open(str(pst_path))
    except Exception as err:
        raise ExtractorError(f"pypff error opening PST: {err}")

    try:
        root = pst_file.get_root_folder()
        lookup: NameLookup = {}
        unreadable = 0

        for folder in _walk_folders(root):
            for position in range(folder.number_of_sub_messages):
                try:
                    message = folder.get_sub_message(position)
                    if not _is_email(message):
                        continue
                    _read_recipients(message, addresses, lookup)
                except Exception as err:
                    unreadable += 1
                    logger.warning(
                        "Unreadable recipient list: folder %s, item %d (%s)",
                        folder.name,
                        position + 1,
                        type(err).__name__,
                    )

    finally:
        pst_file.close()

    return RecipientLists(lookup=lookup, unreadable=unreadable)


def _walk_folders(folder: "pypff.folder") -> Iterator["pypff.folder"]:
    """Yield folder and every folder below it, except Deleted Items."""
    if folder.name == "Deleted Items":
        return
    yield folder
    for sub_folder in folder.sub_folders:
        yield from _walk_folders(sub_folder)


def _is_email(message: "pypff.message") -> bool:
    """Return True for emails, meeting requests and delivery reports."""
    for record_set in message.record_sets:
        for entry in record_set.entries:
            if entry.entry_type == PropertyTag.MESSAGE_CLASS:
                return _decode_mapi_string(entry).startswith(EMAIL_CLASSES)
    return False


def _read_recipients(
    message: "pypff.message", addresses: Addresses, lookup: NameLookup
) -> None:
    """Add one message's recipients to addresses and lookup.

    Uses SMTP_ADDRESS, or EMAIL_ADDRESS if that has no "@". A recipient
    with no "@" in either is ignored, because it's an internal Exchange ID.
    Does nothing if the message has no recipient list.
    """
    email_recipients = message.recipients
    if email_recipients is None:
        return
    # Each record_set in message.recipients corresponds to one recipient
    for recipient in email_recipients.record_sets:
        record = {"name": "", "email_address": ""}
        for entry in recipient.entries:
            match entry.entry_type:
                case PropertyTag.DISPLAY_NAME:
                    record["name"] = _decode_mapi_string(entry)
                case PropertyTag.SMTP_ADDRESS:
                    email_address = _decode_mapi_string(entry)
                    if "@" in email_address:
                        record["email_address"] = email_address.lower()
                case PropertyTag.EMAIL_ADDRESS:
                    email_address = _decode_mapi_string(entry).lower()
                    if not record["email_address"] and "@" in email_address:
                        record["email_address"] = email_address

        name = record["name"]
        email = record["email_address"]
        if not email:
            continue

        if email not in addresses:
            addresses[email] = AddressRecord({}, {}, {})

        if name:
            addresses[email].display_names[name] = None
            lookup.setdefault(name_key(name), set()).add(email)


def _decode_mapi_string(entry: "pypff.record_entry") -> str:
    """Return a PST text entry as a string, or "" if it has no data.

    Bytes that can't be decoded are replaced, so a damaged name or address
    doesn't raise an error.
    """
    if not entry.data:
        return ""
    encoding = "utf-16-le" if entry.value_type == ValueType.UNICODE else "cp1252"
    return entry.data.decode(encoding, errors="replace").rstrip("\x00")


def name_key(name: str) -> str:
    """Return name in a form that matches however it was written.

    Only used for matching, never written to a file.
    """
    parts = name.split(",")
    if len(parts) == 2:
        name = f"{parts[1]} {parts[0]}"
    return " ".join(name.casefold().split())


def fill_address(name: str, lookup: NameLookup) -> str:
    """Return an address only when the name has exactly one.

    With none or several, it returns an empty string.
    """
    address = lookup.get(name_key(name), set())
    if len(address) != 1:
        return ""
    return next(iter(address))


def read_header(msg: Message, name: str) -> str:
    """Return a header as one line of text, or "" if the email doesn't have it.

    This is step 1 of reading a header. Encoded words such as
    =?utf-8?q?caf=C3=A9?= are left encoded, because address headers must be
    split before names are decoded. _decode_words does step 2.

    The email library returns a Header object, not a str, when the header
    holds non-ASCII bytes. readpst writes those bytes as UTF-8, so they are
    decoded as UTF-8, and any that aren't valid are replaced. A header
    written over several lines is joined into one line.
    """
    raw_header = msg.get(name)
    if not raw_header:
        return ""

    if isinstance(raw_header, Header):
        pieces = decode_header(raw_header)
        raw_bytes = b"".join(part for part, _charset in pieces)
        header = raw_bytes.decode("utf-8", errors="replace")
    else:
        header = raw_header

    normalised_header = re.sub(r"\r?\n[ \t]+", " ", header)
    return normalised_header


def read_addresses(header: str) -> list[tuple[str, str]]:
    """Return each person in an address header as (display name, address).

    Takes a header from read_header, with its encoded words still encoded.
    A standard header is split with getaddresses before names are decoded,
    so an encoded comma can't split one person into two.

    If that finds no address with an "@", the header holds Outlook display
    names. It is decoded first, then split on ";", and readpst placeholders
    are dropped. In each piece:

    - a name with no address gives (name, ""). build_email_row fills in the
      address from the lookup, so it isn't done here.
    - one address gives the address, and whatever is left as the name.
    - several addresses means the header is malformed, so each address is
      returned with a blank name.

    A missing header gives an empty list.
    """
    name_address_pairs = getaddresses([header])
    normalised_addresses = [
        (_decode_words(display_name), address)
        for display_name, address in name_address_pairs
        if "@" in address
    ]
    if not normalised_addresses:
        decoded_pieces = [
            word.strip()
            for word in _decode_words(header).split(";")
            if word.strip().upper() not in READPST_PLACEHOLDERS and word.strip()
        ]
        for piece in decoded_pieces:
            match EMAIL_ADDRESS_REGEX.findall(piece):
                case []:
                    normalised_addresses.append((piece, ""))
                case [address]:
                    display_name = EMAIL_ADDRESS_REGEX.sub("", piece).strip(' <>"')
                    normalised_addresses.append((display_name, address))
                case addresses:
                    normalised_addresses.extend(("", address) for address in addresses)
    return normalised_addresses


def _decode_words(text: str) -> str:
    """Return text with its encoded words decoded.

    This is step 2 of reading a header, after read_header. build_email_row
    calls it on the subject, and read_addresses on each name after
    splitting, so an encoded comma can't split one person into two.

    If an encoded word uses an unknown encoding, or its bytes don't match
    the encoding it names, the original text is returned.
    """
    try:
        decoded_text = str(make_header(decode_header(text)))
    except (LookupError, UnicodeDecodeError):
        decoded_text = text
    return decoded_text


def format_date(header: str) -> str:
    pass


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


def excel_length(text: str) -> int:
    """Return the length of text as Excel counts it (UTF-16 code units)."""
    return len(text.encode("utf-16-le")) // 2
