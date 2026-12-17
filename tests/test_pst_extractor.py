import pytest

from pst_extractor import (
    EXCEL_CELL_LIMIT,
    TRUNCATION_MARKER,
    excel_length,
    excel_safe,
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
