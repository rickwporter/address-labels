from address_labels.types import Label
from address_labels.types import Skipped


def test_label_holds_lines_and_emphasis() -> None:
    label = Label(lines=["Ada Lovelace", "1 Main St"], bold_first=True)

    assert label.lines == ["Ada Lovelace", "1 Main St"]
    assert label.bold_first is True


def test_skipped_records_the_row_and_reason() -> None:
    skipped = Skipped(row=4, name="Ada", reason="no address")

    assert skipped.row == 4
    assert skipped.name == "Ada"
    assert skipped.reason == "no address"
