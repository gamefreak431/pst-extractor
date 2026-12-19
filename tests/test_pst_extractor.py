import shutil
import subprocess
from pathlib import Path

import pytest

from pst_extractor import (
    EXCEL_CELL_LIMIT,
    READPST_FLAGS,
    TRUNCATION_MARKER,
    Conversion,
    ExtractorError,
    convert_pst,
    excel_length,
    excel_safe,
    find_output_files,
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
