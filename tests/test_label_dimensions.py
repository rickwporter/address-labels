from pathlib import Path

import pytest
import typer

from address_labels.label_dimensions import LabelDimensions


def test_all_from_csv_reads_products_in_file_order(dimensions_csv: Path) -> None:
    products = LabelDimensions.all_from_csv(dimensions_csv)

    assert products[0].label_type_name == "Avery 2160 Bottom"
    assert products[-1].label_type_name == "Avery 8665"
    assert any(product.label_type_name == "Avery 5161" for product in products)


def test_all_from_csv_reports_an_unreadable_file(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    missing = tmp_path / "missing.csv"

    with pytest.raises(typer.Exit) as caught:
        LabelDimensions.all_from_csv(missing)

    assert caught.value.exit_code == 1
    assert f"Could not read label dimensions {missing}" in capsys.readouterr().err


def test_from_csv_matches_names_without_case(dimensions_csv: Path) -> None:
    product = LabelDimensions.from_csv(dimensions_csv, "aVeRy 5161")

    assert product.label_type_name == "Avery 5161"
    assert product.number_of_rows == 10
    assert product.number_of_columns == 2


def test_from_csv_rejects_a_name_that_matches_more_than_one_product(
    dimensions_csv: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    with pytest.raises(typer.Exit) as caught:
        LabelDimensions.from_csv(dimensions_csv, "2160")

    assert caught.value.exit_code == 1
    message = capsys.readouterr().err
    assert "Found 2 matches for '2160'" in message
    assert "Avery 2160 Bottom, Avery 2160 Top" in message
    assert str(dimensions_csv) in message

    narrowed = LabelDimensions.from_csv(dimensions_csv, "  2160 bottom ")
    assert narrowed.label_type_name == "Avery 2160 Bottom"


def test_from_csv_rejects_an_unknown_product(dimensions_csv: Path, capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(typer.Exit) as caught:
        LabelDimensions.from_csv(dimensions_csv, "Not A Product")

    assert caught.value.exit_code == 1
    message = capsys.readouterr().err
    assert "Not A Product" in message
    assert str(dimensions_csv) in message


def test_find_matches_keeps_products_that_pass_every_filter(dimensions_csv: Path) -> None:
    products = LabelDimensions.all_from_csv(dimensions_csv)

    assert LabelDimensions.find_matches(products, None, None, None) == products
    assert LabelDimensions.find_matches(products, "   ", None, None) == products

    named = LabelDimensions.find_matches(products, "5160", None, None)
    assert [product.label_type_name for product in named] == ["Avery 5160"]

    matched = LabelDimensions.find_matches(products, "avery 5160", 10, 3)
    assert [product.label_type_name for product in matched] == ["Avery 5160"]

    assert LabelDimensions.find_matches(products, "no such label", None, None) == []
    assert LabelDimensions.find_matches(products, "5160", 1, None) == []
    assert LabelDimensions.find_matches(products, None, 10, 9) == []


def test_sheet_geometry_converts_inches_to_points(dimensions_csv: Path) -> None:
    full_page = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")

    assert full_page.page_width == 612
    assert full_page.page_height == 792
    assert full_page.top_margin_pt == 0
    assert full_page.bottom_margin_pt == 0
    assert full_page.left_margin_pt == 0
    assert full_page.right_margin_pt == 0
    assert full_page.horizontal_gutter_pt == 0
    assert full_page.vertical_gutter_pt == 0
    assert full_page.labels_per_page == 1
    assert full_page.label_width == 612
    assert full_page.label_height == 792
    assert full_page.label_origin(0) == (0, 792)

    grid = LabelDimensions.from_csv(dimensions_csv, "Avery 8768")
    assert grid.horizontal_gutter_pt == 18
    assert grid.vertical_gutter_pt == 18
    assert grid.labels_per_page == 4
    assert grid.label_width == 270
    assert grid.label_height == 342
    assert grid.label_origin(0) == (27, 747)
    assert grid.label_origin(3) == (315, 387)


def test_single_row_or_column_has_no_gutter(make_dimensions) -> None:
    single = make_dimensions(
        number_of_rows=1,
        number_of_columns=1,
        horizontal_gutter=0.2,
        vertical_gutter=0.3,
    )

    assert single.horizontal_gutter_pt == 0
    assert single.vertical_gutter_pt == 0
    assert single.labels_per_page == 1
