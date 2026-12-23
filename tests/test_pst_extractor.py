import mailbox
import shutil
import subprocess
from pathlib import Path
from types import SimpleNamespace

import pytest

import pst_extractor
from pst_extractor import (
    EXCEL_CELL_LIMIT,
    READPST_FLAGS,
    TRUNCATION_MARKER,
    Conversion,
    ExtractorError,
    _decode_words,
    convert_pst,
    excel_length,
    excel_safe,
    fill_address,
    find_output_files,
    name_key,
    read_addresses,
    read_header,
    read_recipient_lists,
)


def test_excel_length_plain_text():
    assert excel_length("hello") == 5


def test_excel_length_counts_emoji_as_two():
    assert excel_length("😀") == 2


# excel_safe: the test table in Technical Design §7.8


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("0412345678", "'0412345678"),
        ("+61 400 000 000", "'+61 400 000 000"),
        ("-----Original Message-----", "'-----Original Message-----"),
        ("0abc@example.com", "0abc@example.com"),
    ],
)
def test_excel_safe_apostrophe_table(value, expected):
    assert excel_safe(value) == expected


def test_excel_safe_cuts_long_text_to_the_limit_with_marker():
    result = excel_safe("a" * 40_000)
    assert excel_length(result) == EXCEL_CELL_LIMIT
    assert result.endswith(TRUNCATION_MARKER)


def test_excel_safe_cuts_emoji_within_the_limit_without_splitting_one():
    result = excel_safe("😀" * 20_000)
    assert excel_length(result) <= EXCEL_CELL_LIMIT
    assert result.endswith(TRUNCATION_MARKER)
    kept = result.removesuffix(TRUNCATION_MARKER)
    assert set(kept) == {"😀"}  # half an emoji would show up as another character


# excel_safe: step 1, cleaning


def test_excel_safe_makes_line_endings_consistent():
    assert excel_safe("one\r\ntwo\rthree\nfour") == "one\ntwo\nthree\nfour"


def test_excel_safe_removes_other_control_characters():
    assert excel_safe("Jane\x00 Smith\x07") == "Jane Smith"


def test_excel_safe_keeps_tabs():
    assert excel_safe("Jane Smith\tExample Pty Ltd") == "Jane Smith\tExample Pty Ltd"


def test_excel_safe_strips_spaces_at_start_and_end():
    assert excel_safe("  \n Jane Smith \n ") == "Jane Smith"


@pytest.mark.parametrize("value", ["", "   ", "\r\n"])
def test_excel_safe_blank_text_stays_blank(value):
    assert excel_safe(value) == ""


# excel_safe: step 2, the apostrophe


@pytest.mark.parametrize("value", ["=SUM(A1:A2)", "@example", "0"])
def test_excel_safe_adds_apostrophe(value):
    assert excel_safe(value) == f"'{value}"


def test_excel_safe_adds_apostrophe_to_zero_number_with_spaces():
    assert excel_safe("0412 345 678") == "'0412 345 678"


@pytest.mark.parametrize("value", ["412345678", "Jane Smith", "1 Example St"])
def test_excel_safe_leaves_other_text_unchanged(value):
    assert excel_safe(value) == value


# excel_safe: the order of the steps


def test_excel_safe_cleans_before_adding_apostrophe():
    assert excel_safe("  =1+1") == "'=1+1"


def test_excel_safe_adds_apostrophe_before_cutting():
    result = excel_safe("=" + "a" * 40_000)
    assert result.startswith("'=")
    assert excel_length(result) == EXCEL_CELL_LIMIT
    assert result.endswith(TRUNCATION_MARKER)


def test_excel_safe_apostrophe_counts_towards_the_limit():
    # The apostrophe takes the text from exactly the limit to one over it.
    result = excel_safe("=" + "a" * (EXCEL_CELL_LIMIT - 1))
    assert excel_length(result) == EXCEL_CELL_LIMIT
    assert result.endswith(TRUNCATION_MARKER)


def test_excel_safe_leaves_text_at_the_limit_uncut():
    value = "a" * EXCEL_CELL_LIMIT
    assert excel_safe(value) == value


# convert_pst: Technical Design §7.2, with a stand-in for readpst

PST_PATH = Path("mailbox.pst")
FOLDER_LINES = (
    'Processing Folder "Inbox"\n'
    '\t"Inbox" - 12 items done, 0 items skipped.\n'
    '\t"Contacts" - 3 items done, 2 items skipped.\n'
)


def make_files(folder, names):
    for name in names:
        path = folder / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.touch()


class FakeReadpst:
    """Stands in for subprocess.run, so the tests don't need readpst installed."""

    def __init__(self):
        self.files = ["Inbox/mbox"]
        self.stdout = FOLDER_LINES
        self.stderr = ""
        self.returncode = 0
        self.command = None
        self.options = None

    def __call__(self, command, **options):
        self.command = command
        self.options = options
        if self.returncode != 0 and options.get("check"):
            raise subprocess.CalledProcessError(
                self.returncode, command, self.stdout, self.stderr
            )
        # Like readpst, this fails if the output folder doesn't exist yet.
        output_dir = Path(command[command.index("-o") + 1])
        assert output_dir.is_dir()
        make_files(output_dir, self.files)
        return subprocess.CompletedProcess(
            command, self.returncode, self.stdout, self.stderr
        )


@pytest.fixture
def readpst(monkeypatch):
    fake = FakeReadpst()
    monkeypatch.setattr(shutil, "which", lambda name: f"/usr/bin/{name}")
    monkeypatch.setattr(subprocess, "run", fake)
    return fake


def test_convert_pst_runs_readpst_with_a_list_of_arguments(readpst, tmp_path):
    output_dir = tmp_path / "new" / "readpst_output"
    convert_pst(PST_PATH, output_dir)
    assert readpst.command == [
        "readpst",
        *READPST_FLAGS,
        "-o",
        str(output_dir),
        str(PST_PATH),
    ]
    assert not readpst.options.get("shell")


def test_convert_pst_counts_folders_and_skips(readpst, tmp_path):
    assert convert_pst(PST_PATH, tmp_path) == Conversion(folders=2, skipped=2)


def test_convert_pst_counts_are_none_when_no_folder_lines_match(readpst, tmp_path):
    readpst.stdout = "a future version's new wording\n"
    assert convert_pst(PST_PATH, tmp_path) == Conversion(folders=None, skipped=None)


def test_convert_pst_fails_when_readpst_is_not_installed(
    readpst, monkeypatch, tmp_path
):
    monkeypatch.setattr(shutil, "which", lambda name: None)
    with pytest.raises(ExtractorError, match="brew install libpst") as error:
        convert_pst(PST_PATH, tmp_path)
    assert "sudo apt install pst-utils" in str(error.value)
    assert readpst.command is None


@pytest.mark.parametrize("stream", ["stdout", "stderr"])
def test_convert_pst_shows_readpst_error_from_either_stream(readpst, tmp_path, stream):
    readpst.returncode = 1
    readpst.stdout = ""
    setattr(readpst, stream, "Error opening File\n")
    with pytest.raises(ExtractorError, match="Error opening File"):
        convert_pst(PST_PATH, tmp_path)


@pytest.mark.parametrize("files", [[], ["Calendar/calendar", "Journal/journal"]])
def test_convert_pst_fails_without_mbox_or_contacts_files(readpst, tmp_path, files):
    readpst.files = files
    with pytest.raises(ExtractorError, match="readpst produced no emails or contacts"):
        convert_pst(PST_PATH, tmp_path)


@pytest.mark.parametrize("file", ["Inbox/mbox", "Contacts/contacts"])
def test_convert_pst_needs_only_one_kind_of_file(readpst, tmp_path, file):
    readpst.files = [file]
    assert convert_pst(PST_PATH, tmp_path) == Conversion(folders=2, skipped=2)


# find_output_files: Technical Design §7.3


@pytest.mark.parametrize("kind", ["mbox", "contacts"])
def test_find_output_files_finds_names_with_or_without_digits_in_order(tmp_path, kind):
    names = [f"Sent/{kind}", f"Inbox/{kind}00000001", f"Inbox/{kind}"]
    make_files(tmp_path, names)
    assert find_output_files(tmp_path, kind) == [
        tmp_path / "Inbox" / kind,
        tmp_path / "Inbox" / f"{kind}00000001",
        tmp_path / "Sent" / kind,
    ]


def test_find_output_files_ignores_other_files(tmp_path):
    others = ["calendar", "journal", "contacts", "mbox1", "mbox000000001", "mbox_old"]
    make_files(tmp_path, others)
    assert find_output_files(tmp_path, "mbox") == []


def test_find_output_files_ignores_a_folder_with_a_matching_name(tmp_path):
    make_files(tmp_path, ["mbox/mbox"])
    assert find_output_files(tmp_path, "mbox") == [tmp_path / "mbox" / "mbox"]


# read_recipient_lists: Technical Design §7.3a, with a stand-in for pypff


def make_record_set(properties):
    """Build one record set from {property number: text}."""
    return SimpleNamespace(
        entries=[
            SimpleNamespace(
                entry_type=number, value_type=0x001F, data=text.encode("utf-16-le")
            )
            for number, text in properties.items()
        ]
    )


class FakeMessage:
    """Stands in for pypff.message. recipients is a list of property dicts."""

    recipients = None  # on the class too, because the "too old" check looks there

    def __init__(self, recipients=None, message_class="IPM.Note"):
        self.record_sets = [make_record_set({0x001A: message_class})]
        if recipients is not None:
            self.recipients = SimpleNamespace(
                record_sets=[make_record_set(recipient) for recipient in recipients]
            )


class FakeFolder:
    """Stands in for pypff.folder."""

    def __init__(self, name, messages=(), sub_folders=()):
        self.name = name
        self.messages = messages
        self.sub_folders = sub_folders
        self.number_of_sub_messages = len(messages)

    def get_sub_message(self, position):
        return self.messages[position]


class FakePypff:
    """Stands in for the pypff module, and for the file object it opens."""

    def __init__(self):
        self.message = FakeMessage
        self.root = FakeFolder(None)
        self.open_error = None
        self.opened = None
        self.closed = False

    def file(self):
        return self

    def open(self, path):
        if self.open_error:
            raise self.open_error
        self.opened = path

    def get_root_folder(self):
        return self.root

    def close(self):
        self.closed = True


@pytest.fixture
def pypff(monkeypatch):
    fake = FakePypff()
    monkeypatch.setattr(pst_extractor, "pypff", fake)
    return fake


def test_read_recipient_lists_adds_addresses_and_closes_the_pst(pypff):
    jane = {0x3001: "Jane Smith", 0x39FE: "Jane@example.com"}
    inbox = FakeFolder("Inbox", [FakeMessage([jane])])
    pypff.root = FakeFolder(None, sub_folders=[inbox])
    addresses = {}

    result = read_recipient_lists(PST_PATH, addresses)

    assert list(addresses) == ["jane@example.com"]
    assert list(addresses["jane@example.com"].display_names) == ["Jane Smith"]
    assert result.unreadable == 0
    assert pypff.opened == str(PST_PATH)
    assert pypff.closed


def test_read_recipient_lists_fails_when_pypff_is_missing(monkeypatch):
    monkeypatch.setattr(pst_extractor, "pypff", None)
    with pytest.raises(ExtractorError, match="not installed.*uv sync"):
        read_recipient_lists(PST_PATH, {})


def test_read_recipient_lists_fails_when_pypff_is_too_old(pypff):
    pypff.message = object  # like older versions, it has no recipients
    with pytest.raises(ExtractorError, match="too old.*uv sync"):
        read_recipient_lists(PST_PATH, {})
    assert pypff.opened is None


def test_read_recipient_lists_fails_when_the_pst_cannot_be_opened(pypff):
    pypff.open_error = OSError("unable to open file")
    with pytest.raises(ExtractorError, match="unable to open file"):
        read_recipient_lists(PST_PATH, {})


def test_read_recipient_lists_groups_a_names_addresses_in_the_lookup(pypff):
    first = FakeMessage([{0x3001: "Smith, John", 0x39FE: "john@example.com"}])
    second = FakeMessage([{0x3001: "john  smith", 0x39FE: "js@example.com"}])
    pypff.root = FakeFolder("Inbox", [first, second])

    result = read_recipient_lists(PST_PATH, {})

    assert result.lookup == {"john smith": {"john@example.com", "js@example.com"}}


def message_to(address, message_class="IPM.Note"):
    recipient = {0x3001: "Jane Smith", 0x39FE: address}
    return FakeMessage([recipient], message_class)


def test_read_recipient_lists_reads_every_folder_except_deleted_items(pypff):
    deep = FakeFolder("Deep", [message_to("deep@example.com")])
    inside_deleted = FakeFolder("Old", [message_to("old@example.com")])
    pypff.root = FakeFolder(
        None,
        sub_folders=[
            FakeFolder("Inbox", [message_to("inbox@example.com")], [deep]),
            FakeFolder(
                "Deleted Items", [message_to("deleted@example.com")], [inside_deleted]
            ),
            FakeFolder("Sent Items", [message_to("sent@example.com")]),
        ],
    )
    addresses = {}

    read_recipient_lists(PST_PATH, addresses)

    assert set(addresses) == {
        "inbox@example.com",
        "deep@example.com",
        "sent@example.com",
    }


@pytest.mark.parametrize(
    ("message_class", "is_read"),
    [
        ("IPM.Note", True),
        ("IPM.Note.SMIME", True),
        ("IPM.Schedule.Meeting.Request", True),
        ("REPORT.IPM.Note.NDR", True),
        ("IPM.Appointment", False),
        ("IPM.Contact", False),
    ],
)
def test_read_recipient_lists_reads_only_email_classes(pypff, message_class, is_read):
    pypff.root = FakeFolder("Inbox", [message_to("jane@example.com", message_class)])
    addresses = {}

    result = read_recipient_lists(PST_PATH, addresses)

    assert ("jane@example.com" in addresses) == is_read
    assert result.unreadable == 0


class DamagedMessage(FakeMessage):
    """Raises OSError when its recipients are read, as pypff does."""

    @property
    def recipients(self):
        raise OSError("private@example.com")


def test_read_recipient_lists_counts_and_logs_a_damaged_message(pypff, caplog):
    no_recipient_list = FakeMessage()
    pypff.root = FakeFolder(
        "Inbox",
        [no_recipient_list, DamagedMessage(), message_to("jane@example.com")],
    )
    addresses = {}

    result = read_recipient_lists(PST_PATH, addresses)

    assert result.unreadable == 1
    assert list(addresses) == ["jane@example.com"]
    assert caplog.messages == [
        "Unreadable recipient list: folder Inbox, item 2 (OSError)"
    ]


@pytest.mark.parametrize(
    ("recipient", "expected"),
    [
        ({0x39FE: "Jane@example.com", 0x3003: "x@example.com"}, ["jane@example.com"]),
        ({0x3003: "x@example.com", 0x39FE: "Jane@example.com"}, ["jane@example.com"]),
        ({0x39FE: "/O=EXAMPLE", 0x3003: "Jane@example.com"}, ["jane@example.com"]),
        ({0x39FE: "/O=EXAMPLE", 0x3003: "/O=EXAMPLE"}, []),
    ],
)
def test_read_recipient_lists_chooses_the_address(pypff, recipient, expected):
    pypff.root = FakeFolder("Inbox", [FakeMessage([recipient])])
    addresses = {}

    read_recipient_lists(PST_PATH, addresses)

    assert list(addresses) == expected


# name_key: Technical Design §7.3a


@pytest.mark.parametrize(
    ("name", "expected"),
    [
        ("Smith, John", "john smith"),
        ("John Smith", "john smith"),
        ("john  smith", "john smith"),
        ("Smith,John", "john smith"),
        (" John\tSmith ", "john smith"),
        ("John Smith,", "john smith"),
        ("Smith, John, Jr", "smith, john, jr"),
        ("Cher", "cher"),
        (",", ""),
    ],
)
def test_name_key(name, expected):
    assert name_key(name) == expected


# fill_address: Technical Design §7.3a and §7.5


@pytest.mark.parametrize(
    ("name", "expected"),
    [
        ("John Smith", "john@example.com"),
        ("Smith, John", "john@example.com"),
        ("Jane Doe", ""),  # two addresses
        ("Alex Nguyen", ""),  # not in the lookup
    ],
)
def test_fill_address_needs_exactly_one_address(name, expected):
    lookup = {
        "john smith": {"john@example.com"},
        "jane doe": {"jane@example.com", "jdoe@example.com"},
    }
    assert fill_address(name, lookup) == expected


def test_fill_address_leaves_the_lookup_unchanged():
    lookup = {"john smith": {"john@example.com"}}
    fill_address("John Smith", lookup)
    fill_address("Alex Nguyen", lookup)
    assert lookup == {"john smith": {"john@example.com"}}


# read_header: Technical Design §7.5, step 1


def make_message(headers: bytes) -> mailbox.mboxMessage:
    """Build a message the way process_emails gets one from mailbox.mbox."""
    return mailbox.mboxMessage(headers + b"\n\nBody text.\n")


@pytest.mark.parametrize(
    "headers",
    [
        b"From: jane@example.com",  # no Subject header
        b"Subject: ",  # Subject header with no text
    ],
)
def test_read_header_is_blank_when_missing_or_empty(headers):
    assert read_header(make_message(headers), "Subject") == ""


def test_read_header_leaves_plain_text_unchanged():
    msg = make_message(b"Subject: Quarterly report")
    assert read_header(msg, "Subject") == "Quarterly report"


def test_read_header_decodes_raw_utf8():
    msg = make_message("Subject: Café menu".encode())
    assert read_header(msg, "Subject") == "Café menu"


def test_read_header_replaces_bytes_that_are_not_utf8():
    msg = make_message(b"Subject: Caf\xe9 menu")  # cp1252 byte for é
    assert read_header(msg, "Subject") == "Caf\ufffd menu"


def test_read_header_leaves_encoded_words_encoded():
    msg = make_message(b"Subject: =?utf-8?q?caf=C3=A9?=")
    assert read_header(msg, "Subject") == "=?utf-8?q?caf=C3=A9?="


def test_read_header_decodes_raw_utf8_but_leaves_encoded_words():
    msg = make_message("Subject: Café =?utf-8?q?men=C3=BC?=".encode())
    assert read_header(msg, "Subject") == "Café =?utf-8?q?men=C3=BC?="


def test_read_header_keeps_an_encoded_comma_for_read_addresses_to_split():
    msg = make_message(
        b"To: =?utf-8?q?Smith=2C_John?= <john@example.com>, jane@example.com"
    )
    assert read_header(msg, "To") == (
        "=?utf-8?q?Smith=2C_John?= <john@example.com>, jane@example.com"
    )


@pytest.mark.parametrize(
    "headers",
    [
        b"Subject: First part\n second part",
        b"Subject: First part\r\n\tsecond part",
        b"Subject: First part\n   second part",
    ],
)
def test_read_header_unfolds_to_one_line_with_one_space(headers):
    assert read_header(make_message(headers), "Subject") == "First part second part"


# _decode_words: Technical Design §7.5, step 2


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("", ""),
        ("Quarterly report", "Quarterly report"),
        ("=?utf-8?q?caf=C3=A9?=", "café"),
        ("=?UTF-8?Q?caf=C3=A9?=", "café"),
        ("=?utf-8?b?Y2Fmw6k=?=", "café"),
        ("=?iso-8859-1?q?caf=E9?=", "café"),
        ("Re: =?utf-8?q?caf=C3=A9?= menu", "Re: café menu"),
        ("=?utf-8?q?caf?= =?utf-8?q?=C3=A9?=", "café"),  # adjacent words join
        ("=?utf-8?q?Smith=2C_John?=", "Smith, John"),
    ],
)
def test_decode_words(text, expected):
    assert _decode_words(text) == expected


@pytest.mark.parametrize(
    "text",
    [
        "=?x-made-up?q?caf=E9?=",  # unknown encoding
        "=?utf-8?q?caf=E9?=",  # bytes don't match the encoding named
    ],
)
def test_decode_words_keeps_the_original_text_when_it_cannot_decode(text):
    assert _decode_words(text) == text


def test_decode_words_keeps_the_original_when_raw_and_encoded_text_mix():
    # A known v1 limitation (§7.5): the text stays readable, but the
    # encoded word isn't decoded.
    text = "Café =?utf-8?q?men=C3=BC?="
    assert _decode_words(text) == text


# read_addresses: Technical Design §7.5, standard headers split with getaddresses


@pytest.mark.parametrize(
    ("header", "expected"),
    [
        pytest.param(
            "Jane Smith <jane@example.com>, bob@example.com",
            [("Jane Smith", "jane@example.com"), ("", "bob@example.com")],
            id="names and bare addresses",
        ),
        pytest.param(
            '"Smith, John" <john@example.com>',
            [("Smith, John", "john@example.com")],
            id="quoted comma",
        ),
        pytest.param(
            "Zoë Park <zoe@example.com>",
            [("Zoë Park", "zoe@example.com")],
            id="accented name",
        ),
        pytest.param(
            "=?utf-8?q?Zo=C3=AB_Park?= <zoe@example.com>",
            [("Zoë Park", "zoe@example.com")],
            id="encoded name decoded",
        ),
    ],
)
def test_read_addresses_standard_header(header, expected):
    assert read_addresses(header) == expected


def test_read_addresses_keeps_a_name_with_an_encoded_comma_as_one_person():
    header = "=?utf-8?q?Smith=2C_John?= <john@example.com>, jane@example.com"
    assert read_addresses(header) == [
        ("Smith, John", "john@example.com"),
        ("", "jane@example.com"),
    ]


@pytest.mark.parametrize(
    "header",
    [
        "Jane Smith <jane@example.com>, not-an-address, bob@example.com",
        "Jane Smith <jane@example.com>, MAILER-DAEMON, bob@example.com",
    ],
)
def test_read_addresses_skips_an_entry_without_an_at_sign(header):
    assert read_addresses(header) == [
        ("Jane Smith", "jane@example.com"),
        ("", "bob@example.com"),
    ]


# read_addresses: Technical Design §7.5, the ";" fallback for Outlook display names


def test_read_addresses_splits_display_names_on_semicolons():
    # The §7.5 case: three entries, one with an address. Names are not
    # filled in from the lookup here; build_email_row does that.
    header = "Jane Smith; bob@example.com; Smith, John"
    assert read_addresses(header) == [
        ("Jane Smith", ""),
        ("", "bob@example.com"),
        ("Smith, John", ""),
    ]


@pytest.mark.parametrize(
    ("header", "expected"),
    [
        pytest.param(
            "Jane Smith; Bob Lee <bob@example.com>",
            [("Jane Smith", ""), ("Bob Lee", "bob@example.com")],
            id="name with address",
        ),
        pytest.param(
            "Smith, John <john@example.com>; Jane Smith",
            [("Smith, John", "john@example.com"), ("Jane Smith", "")],
            id="comma kept in name",
        ),
        pytest.param(
            '"Zoe Park" <zoe@example.com>; Jane Smith',
            [("Zoe Park", "zoe@example.com"), ("Jane Smith", "")],
            id="quotes removed from name",
        ),
    ],
)
def test_read_addresses_finds_the_address_in_a_piece(header, expected):
    assert read_addresses(header) == expected


def test_read_addresses_decodes_a_whole_encoded_list_before_splitting():
    header = "=?utf-8?q?Zo=C3=AB_Park=3B_bob=40example=2Ecom=3B_Smith=2C_John?="
    assert read_addresses(header) == [
        ("Zoë Park", ""),
        ("", "bob@example.com"),
        ("Smith, John", ""),
    ]


def test_read_addresses_takes_every_address_from_a_malformed_piece():
    header = "Jane Smith; jane@example.com bob@example.com"
    assert read_addresses(header) == [
        ("Jane Smith", ""),
        ("", "jane@example.com"),
        ("", "bob@example.com"),
    ]


@pytest.mark.parametrize(
    ("header", "expected"),
    [
        pytest.param("MAILER-DAEMON", [], id="placeholder only"),
        pytest.param("mailer-daemon; Jane Smith", [("Jane Smith", "")], id="any case"),
    ],
)
def test_read_addresses_drops_readpst_placeholders(header, expected):
    assert read_addresses(header) == expected


@pytest.mark.parametrize(
    ("header", "expected"),
    [
        pytest.param("", [], id="missing header"),
        pytest.param(" ; ", [], id="only separators"),
        pytest.param("Jane Smith;", [("Jane Smith", "")], id="trailing semicolon"),
    ],
)
def test_read_addresses_ignores_empty_pieces(header, expected):
    assert read_addresses(header) == expected
