from pst_extractor import excel_length


def test_excel_length_plain_text():
    assert excel_length("hello") == 5


def test_excel_length_counts_emoji_as_two():
    assert excel_length("😀") == 2
