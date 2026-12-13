from pathlib import Path

import pytest

from address_labels.label_dimensions import LabelDimensions
from address_labels.rich_render import RichRender
from address_labels.types import Label


def test_render_lays_labels_out_like_the_sheet(
    dimensions_csv: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5161")
    labels = [
        Label(lines=["Ada Lovelace", "1 Main St"], bold_first=True),
        Label(lines=["Bea Smith"], bold_first=False),
        Label(lines=["Cam"], bold_first=True),
    ]

    RichRender(dimensions).render(labels)

    output = capsys.readouterr().out
    assert "Avery 5161" in output
    assert "1/2" not in output
    assert "Ada Lovelace" in output
    assert "1 Main St" in output
    assert "Bea Smith" in output
    assert "Cam" in output


def test_render_numbers_pages_when_labels_overflow(
    dimensions_csv: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")
    labels = [
        Label(lines=["First"], bold_first=True),
        Label(lines=["Second"], bold_first=True),
    ]

    RichRender(dimensions).render(labels)

    output = capsys.readouterr().out
    assert "1/2" in output
    assert "2/2" in output
    assert "First" in output
    assert "Second" in output


def test_render_empty_label_list_prints_nothing(
    dimensions_csv: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")

    RichRender(dimensions).render([])

    assert capsys.readouterr().out == ""


def test_render_accepts_a_label_with_no_lines(
    dimensions_csv: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")

    RichRender(dimensions).render([Label(lines=[], bold_first=False)])

    output = capsys.readouterr().out
    assert "Avery" in output
    assert "5165" in output
