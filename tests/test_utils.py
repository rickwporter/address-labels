import pytest
import typer

from address_labels.utils import cell_text
from address_labels.utils import fail


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (None, ""),
        (True, "yes"),
        (False, "no"),
        (3.0, "3"),
        (3.5, "3.5"),
        (7, "7"),
        ("  hi  ", "hi"),
    ],
)
def test_cell_text(value: object, expected: str) -> None:
    assert cell_text(value) == expected


def test_fail_prints_the_message_and_exits(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(typer.Exit) as caught:
        fail("Cannot continue")

    assert caught.value.exit_code == 1
    assert capsys.readouterr().err == "Cannot continue\n"
