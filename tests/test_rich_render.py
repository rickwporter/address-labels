from pathlib import Path

import pytest

from address_labels.label_dimensions import LabelDimensions
from address_labels.rich_render import RichRender
from address_labels.types import Label


def test_render_lays_labels_out_like_the_sheet(dimensions_csv: Path, tmp_path: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5161")
    labels = [
        Label(lines=["Ada Lovelace", "1 Main St"], bold_first=True),
        Label(lines=["Bea Smith"], bold_first=False),
        Label(lines=["Cam"], bold_first=True),
    ]
    path = tmp_path / "labels.txt"

    RichRender(dimensions).render(path, labels)

    output = path.read_text(encoding="utf-8")
    assert "Avery 5161" in output
    assert "1/2" not in output
    assert "Ada Lovelace" in output
    assert "1 Main St" in output
    assert "Bea Smith" in output
    assert "Cam" in output


def test_render_keeps_overflow_in_one_table(dimensions_csv: Path, tmp_path: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")
    labels = [
        Label(lines=["First"], bold_first=True),
        Label(lines=["Second"], bold_first=True),
    ]
    path = tmp_path / "labels.txt"

    RichRender(dimensions).render(path, labels)

    output = path.read_text(encoding="utf-8")
    assert output.count("Avery 5165") == 1
    assert "1/2" not in output
    assert "2/2" not in output
    assert output.count("┌") == 1
    assert output.count("└") == 1
    assert "First" in output
    assert "Second" in output
    assert output.index("First") < output.index("Second")


def test_render_empty_label_list_writes_an_empty_file(dimensions_csv: Path, tmp_path: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")
    path = tmp_path / "empty.txt"

    RichRender(dimensions).render(path, [])

    assert path.read_text(encoding="utf-8") == ""


def test_render_accepts_a_label_with_no_lines(dimensions_csv: Path, tmp_path: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")
    path = tmp_path / "blank.txt"

    RichRender(dimensions).render(path, [Label(lines=[], bold_first=False)])

    output = path.read_text(encoding="utf-8")
    assert "Avery" in output
    assert "5165" in output


def test_preview_prints_labels_to_the_console(
    dimensions_csv: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5161")
    labels = [Label(lines=["Ada Lovelace", "1 Main St"], bold_first=True)]

    RichRender(dimensions).preview(labels)

    output = capsys.readouterr().out
    assert "Avery 5161" in output
    assert "Ada Lovelace" in output
    assert "1 Main St" in output
