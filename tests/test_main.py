from pathlib import Path
from unittest.mock import patch

import pytest
import typer
from docx import Document
from openpyxl import Workbook
from typer.testing import CliRunner

from address_labels.label_dimensions import LabelDimensions
from address_labels.main import _format_size
from address_labels.main import _included_labels
from address_labels.main import _label_summary
from address_labels.main import _reject_bad_excel
from address_labels.main import _reject_bad_paths
from address_labels.main import app
from address_labels.types import Label
from address_labels.types import Skipped

runner = CliRunner()

HEADERS = ["Name", "Address", "City", "State", "Zip", "Delivery", "Notes"]
GOOD = ["Ada Lovelace", "1 Main St", "Durham", "NC", "27701", None, "friend"]


DIMENSIONS_HEADER = (
    "labelTypeName,labelSheetWidth,labelSheetHeight,topMargin,bottomMargin,"
    "leftMargin,rightMargin,numberOfRows,numberOfColumns,horizontalGutter,verticalGutter"
)


def save_dimensions(path: Path, name: str) -> None:
    path.write_text(f"{DIMENSIONS_HEADER}\n{name},8.5,11,0.5,0.5,0.5,0.5,1,1,0,0\n", encoding="utf-8")


def save_workbook(path: Path, rows: list[list[object]], sheet_name: str = "Cards") -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet_name
    worksheet.append(HEADERS)
    for row in rows:
        worksheet.append(row)
    workbook.save(path)


def test_format_size() -> None:
    assert _format_size(0.5) == "0.5"
    assert _format_size(0.188) == "0.188"
    assert _format_size(1.0) == "1"
    assert _format_size(0.0) == "0"
    assert _format_size(10) == "10"


def test_label_summary(dimensions_csv: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5161")
    one = [Label(lines=["Ada"], bold_first=True)]

    assert _label_summary(one, dimensions, None) == "1 label (1 page) of Avery 5161"
    assert _label_summary(one * 21, dimensions, Path("labels.pdf")) == (
        "Wrote 21 labels (2 pages) of Avery 5161 to labels.pdf"
    )


def test_reject_bad_excel(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    for name in ("people.xlsx", "people.XLSM", "people.XLSX"):
        path = tmp_path / name
        path.write_bytes(b"")
        _reject_bad_excel(path)

    legacy = tmp_path / "old.XLS"
    legacy.write_bytes(b"x")
    with pytest.raises(typer.Exit):
        _reject_bad_excel(legacy)
    assert "legacy .xls" in capsys.readouterr().err

    other = tmp_path / "people.csv"
    other.write_bytes(b"x")
    with pytest.raises(typer.Exit):
        _reject_bad_excel(other)
    assert "people.csv" in capsys.readouterr().err

    missing = tmp_path / "missing.xlsx"
    with pytest.raises(typer.Exit):
        _reject_bad_excel(missing)
    assert "not found" in capsys.readouterr().err


def test_reject_bad_paths_when_resolve_fails(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    excel = tmp_path / "people.xlsx"
    excel.write_bytes(b"x")
    output = tmp_path / "out.pdf"

    with patch.object(Path, "resolve", side_effect=OSError("too many links")), pytest.raises(typer.Exit):
        _reject_bad_paths(excel, output)

    assert "too many links" in capsys.readouterr().err


def test_export_writes_pdf(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(
        excel,
        [
            GOOD,
            ["Hand Guy", "9 Lane", "Raleigh", "NC", "27601", "Hand deliver", None],
        ],
    )
    output = tmp_path / "Labels.PDF"

    result = runner.invoke(app, ["export", str(excel), str(output), "--label", "Avery 5161"])

    assert result.exit_code == 0, result.output
    assert output.read_bytes().startswith(b"%PDF")
    assert "Wrote 1 label (1 page) of Avery 5161 to Labels.PDF" in result.output
    assert "Using sheet 'Cards' columns: Name, Address, City, State, Zip, Delivery" in result.output
    assert "Skipped 1 marked Hand deliver" in result.output
    assert "Hand Guy" not in result.output


def test_export_writes_txt(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [GOOD])
    output = tmp_path / "Labels.TXT"

    result = runner.invoke(app, ["export", str(excel), str(output)])

    assert result.exit_code == 0, result.output
    text = output.read_text(encoding="utf-8")
    assert "Ada Lovelace" in text
    assert "1 Main St" in text
    assert "Wrote 1 label (1 page) of Avery 5161 to Labels.TXT" in result.output


def test_export_writes_docx(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [GOOD])
    output = tmp_path / "Labels.DOCX"

    result = runner.invoke(app, ["export", str(excel), str(output)])

    assert result.exit_code == 0, result.output
    document = Document(output)
    assert document.tables[0].cell(0, 0).text.startswith("Ada Lovelace")
    assert "1 Main St" in document.tables[0].cell(0, 0).text


def test_export_selected_sheet(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    workbook = Workbook()
    workbook.active.title = "Empty"
    cards = workbook.create_sheet("Card List")
    cards.append(HEADERS)
    cards.append(GOOD)
    workbook.save(excel)
    output = tmp_path / "labels.pdf"

    missing = runner.invoke(app, ["export", str(excel), str(output)])
    assert missing.exit_code == 1
    assert "Empty" in missing.output

    wrong = runner.invoke(app, ["export", str(excel), str(output), "Nope"])
    assert wrong.exit_code == 1
    assert "Nope" in wrong.output

    result = runner.invoke(app, ["export", str(excel), str(output), "card list"])
    assert result.exit_code == 0, result.output
    assert "Using sheet 'Card List'" in result.output
    assert output.is_file()


def test_included_labels_prints_skipped_names_only() -> None:
    labels = [Label(lines=["Ada Lovelace", "1 Main St"], bold_first=True)]
    skipped = [
        Skipped(row=2, name="Hand Guy", reason="hand deliver"),
        Skipped(row=3, name="", reason="no address"),
        Skipped(row=4, name="No Street", reason="no address"),
    ]

    assert _included_labels(labels, skipped, "active") == labels
    assert _included_labels(labels, skipped, "skipped") == [
        Label(lines=["Hand Guy", "", ""], bold_first=True),
        Label(lines=["No Street", "", ""], bold_first=True),
    ]
    assert _included_labels(labels, skipped, "all") == [
        *labels,
        Label(lines=["Hand Guy", "", ""], bold_first=True),
        Label(lines=["No Street", "", ""], bold_first=True),
    ]


def test_export_include_skipped_prints_names_only(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(
        excel,
        [
            GOOD,
            ["Hand Guy", "9 Lane", "Raleigh", "NC", "27601", "Hand deliver", None],
            ["No Street", None, "Raleigh", "NC", None, None, None],
            [None, None, "Chapel Hill", None, None, None, None],
        ],
    )
    output = tmp_path / "labels.txt"

    result = runner.invoke(app, ["export", str(excel), str(output), "--include", "skipped"])

    assert result.exit_code == 0, result.output
    text = output.read_text(encoding="utf-8")
    assert "Hand Guy" in text
    assert "No Street" in text
    assert "9 Lane" not in text
    assert "Ada Lovelace" not in text
    assert "1 Main St" not in text
    assert "(no name)" not in text
    assert "Wrote 2 labels (1 page) of Avery 5161 to labels.txt" in result.output


def test_export_include_all_prints_addresses_then_skipped_names(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(
        excel,
        [
            GOOD,
            ["Hand Guy", "9 Lane", "Raleigh", "NC", "27601", "Hand deliver", None],
            ["No Street", None, "Raleigh", "NC", None, None, None],
        ],
    )
    output = tmp_path / "labels.txt"

    result = runner.invoke(app, ["export", str(excel), str(output), "--include", "all"])

    assert result.exit_code == 0, result.output
    text = output.read_text(encoding="utf-8")
    assert "Ada Lovelace" in text
    assert "1 Main St" in text
    assert "Hand Guy" in text
    assert "No Street" in text
    assert "9 Lane" not in text
    assert text.index("Ada Lovelace") < text.index("Hand Guy")
    assert "Wrote 3 labels (1 page) of Avery 5161 to labels.txt" in result.output


def test_export_include_all_when_only_skipped(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [["Hand Guy", "9 Lane", "Raleigh", "NC", "27601", "Hand deliver", None]])
    output = tmp_path / "labels.txt"

    result = runner.invoke(app, ["export", str(excel), str(output), "--include", "all"])

    assert result.exit_code == 0, result.output
    text = output.read_text(encoding="utf-8")
    assert "Hand Guy" in text
    assert "9 Lane" not in text
    assert "Wrote 1 label (1 page) of Avery 5161 to labels.txt" in result.output


def test_export_include_skipped_when_none(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [GOOD])
    output = tmp_path / "labels.txt"

    result = runner.invoke(app, ["export", str(excel), str(output), "--include", "skipped"])

    assert result.exit_code == 1
    assert "No skipped names to write from 'Cards'." in result.output
    assert not output.exists()


def test_include_rejects_unknown_choice(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [GOOD])
    output = tmp_path / "labels.txt"

    exported = runner.invoke(app, ["export", str(excel), str(output), "--include", "nope"])
    assert exported.exit_code == 2
    assert "all" in exported.output
    assert "active" in exported.output
    assert "skipped" in exported.output

    previewed = runner.invoke(app, ["preview", str(excel), "--include", "nope"])
    assert previewed.exit_code == 2


def test_preview_include_skipped_prints_names_only(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(
        excel,
        [
            GOOD,
            ["Hand Guy", "9 Lane", "Raleigh", "NC", "27601", "Hand deliver", None],
            ["No Street", None, "Raleigh", "NC", None, None, None],
        ],
    )

    result = runner.invoke(app, ["preview", str(excel), "--include", "skipped"])

    assert result.exit_code == 0, result.output
    assert "2 labels (1 page) of Avery 5161" in result.output
    assert "Hand Guy" in result.output
    assert "No Street" in result.output
    assert "9 Lane" not in result.output
    assert "Ada Lovelace" not in result.output
    assert "1 Main St" not in result.output


def test_export_no_labels(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(
        excel,
        [
            ["Hand Guy", "9 Lane", "Raleigh", "NC", "27601", "Hand deliver", None],
            ["No Street", None, "Raleigh", "NC", None, None, None],
        ],
    )
    output = tmp_path / "labels.pdf"

    result = runner.invoke(app, ["export", str(excel), str(output)])

    assert result.exit_code == 1
    assert "No labels to write from 'Cards'." in result.output
    assert "Skipped 1 marked Hand deliver and 1 without a street." in result.output
    assert not output.exists()


def test_export_rejects_bad_inputs(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [GOOD])
    output = tmp_path / "labels.pdf"
    legacy = tmp_path / "old.xls"
    legacy.write_bytes(b"x")
    other = tmp_path / "people.csv"
    other.write_bytes(b"x")

    legacy_result = runner.invoke(app, ["export", str(legacy), str(output)])
    assert legacy_result.exit_code == 1
    assert "legacy .xls" in legacy_result.output

    missing = runner.invoke(app, ["export", str(tmp_path / "missing.xlsx"), str(output)])
    assert missing.exit_code == 1
    assert "not found" in missing.output

    suffix = runner.invoke(app, ["export", str(other), str(output)])
    assert suffix.exit_code == 1
    assert "people.csv" in suffix.output

    folder = runner.invoke(app, ["export", str(excel), str(tmp_path / "missing" / "out.pdf")])
    assert folder.exit_code == 1
    assert "does not exist" in folder.output

    same = runner.invoke(app, ["export", str(excel), str(excel)])
    assert same.exit_code == 1
    assert "different file" in same.output

    html = runner.invoke(app, ["export", str(excel), str(tmp_path / "out.html")])
    assert html.exit_code == 1
    assert "out.html" in html.output

    unknown = runner.invoke(app, ["export", str(excel), str(output), "--label", "Nope"])
    assert unknown.exit_code == 1
    assert "Nope" in unknown.output


def test_preview_shows_labels_and_skips(tmp_path: Path) -> None:
    rows: list[list[object]] = [
        GOOD,
        ["Hand Guy", "9 Lane", "Raleigh", "NC", "27601", "Hand deliver", None],
        [None, None, "Chapel Hill", None, None, None, None],
    ]
    rows.extend([f"Missing {index}", None, "Town", None, None, None, None] for index in range(1, 11))
    rows.append([None, None, None, None, None, None, "secret note"])
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, rows)

    result = runner.invoke(app, ["preview", str(excel), "--label", "Avery 5165"])

    assert result.exit_code == 0, result.output
    assert "Using sheet 'Cards' columns: Name, Address, City, State, Zip, Delivery" in result.output
    assert "1 label (1 page) of Avery 5165" in result.output
    assert "Ada Lovelace" in result.output
    assert "Skipped 1 marked Hand deliver" in result.output
    assert "Hand Guy" not in result.output
    assert "(no name)" in result.output
    assert "Missing 9" in result.output
    assert "Missing 10" not in result.output
    assert "... 1 more" in result.output
    assert "secret note" not in result.output
    assert "Notes" not in result.output


def test_preview_no_labels(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [["No Street", None, "Raleigh", "NC", None, None, None]])

    result = runner.invoke(app, ["preview", str(excel), "Cards"])

    assert result.exit_code == 1
    assert "No labels to show from 'Cards'." in result.output
    assert "Skipped 0 marked Hand deliver and 1 without a street." in result.output


def test_preview_rejects_legacy_xls(tmp_path: Path) -> None:
    path = tmp_path / "old.xls"
    path.write_bytes(b"x")

    result = runner.invoke(app, ["preview", str(path)])

    assert result.exit_code == 1
    assert "legacy .xls" in result.output


def test_skipped_lists_reasons(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(
        excel,
        [
            ["Hand Guy", "9 Lane", "Raleigh", "NC", "27601", "Hand deliver", None],
            ["No Street", None, "Raleigh", "NC", None, None, None],
        ],
    )
    clean = tmp_path / "clean.xlsx"
    save_workbook(clean, [GOOD])

    listed = runner.invoke(app, ["skipped", str(excel)])
    assert listed.exit_code == 0, listed.output
    assert "Hand Guy (row 2): hand deliver" in listed.output
    assert "No Street (row 3): no address" in listed.output

    empty = runner.invoke(app, ["skipped", str(clean), "Cards"])
    assert empty.exit_code == 0, empty.output
    assert "No skipped users" in empty.output

    missing = runner.invoke(app, ["skipped", str(excel), "Nope"])
    assert missing.exit_code == 1
    assert "Nope" in missing.output


def test_dimensions_lists_and_filters() -> None:
    listed = runner.invoke(app, ["dimensions"])
    assert listed.exit_code == 0, listed.output
    assert "products." in listed.output
    assert "Avery 5161" in listed.output

    one = runner.invoke(app, ["dimensions", "--name", "Avery 8765"])
    assert one.exit_code == 0, one.output
    assert "1 product." in one.output
    assert "Avery 8765" in one.output

    matched = runner.invoke(app, ["dimensions", "--name", "5160", "--rows", "10", "--columns", "3"])
    assert matched.exit_code == 0, matched.output
    assert "Avery 5160" in matched.output
    assert "Avery 5161" not in matched.output

    none = runner.invoke(app, ["dimensions", "-n", "missing", "-r", "1", "-c", "1"])
    assert none.exit_code == 1
    assert "No label products match." in none.output


def test_dimensions_reads_dimensions_argument(tmp_path: Path) -> None:
    custom = tmp_path / "custom.csv"
    save_dimensions(custom, "Tiny Label")

    result = runner.invoke(app, ["dimensions", "--dimensions", str(custom)])

    assert result.exit_code == 0, result.output
    assert "1 product." in result.output
    assert "Tiny Label" in result.output
    assert "Avery" not in result.output


def test_export_reads_from_env(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [GOOD])
    custom = tmp_path / "from-env.csv"
    save_dimensions(custom, "Env Label")
    output = tmp_path / "labels.pdf"

    result = runner.invoke(
        app,
        ["export", str(excel), str(output)],
        env={"DIMENSIONS_FILE": str(custom), "LABEL_NAME": "Env"},
    )

    assert result.exit_code == 0, result.output
    assert "Wrote 1 label (1 page) of Env Label to labels.pdf" in result.output
    assert output.read_bytes().startswith(b"%PDF")


def test_preview_reads_dimensions_argument(tmp_path: Path) -> None:
    excel = tmp_path / "people.xlsx"
    save_workbook(excel, [GOOD])
    custom = tmp_path / "custom.csv"
    save_dimensions(custom, "Tiny Label")

    result = runner.invoke(
        app,
        ["preview", str(excel), "--label", "Tiny Label", "--dimensions", str(custom)],
    )

    assert result.exit_code == 0, result.output
    assert "1 label (1 page) of Tiny Label" in result.output
