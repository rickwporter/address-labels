from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.oxml.ns import qn
from docx.text.run import Font

from address_labels.doc_render import DocRender
from address_labels.label_dimensions import LabelDimensions
from address_labels.types import Label


def test_render_inserts_gutter_rows_and_columns(tmp_path: Path, dimensions_csv: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 8768")
    labels = [
        Label(lines=["Ada Lovelace", "1 Main St"], bold_first=True),
        Label(lines=["Bea Smith"], bold_first=True),
        Label(lines=["Cam", "2 Oak Ave"], bold_first=False),
    ]
    path = tmp_path / "labels.docx"

    DocRender(dimensions).render(path, labels)

    document = Document(path)
    table = document.tables[0]
    assert len(table.rows) == 3
    assert len(table.columns) == 3
    assert table.cell(0, 0).text == "Ada Lovelace\n1 Main St"
    assert table.cell(0, 1).text == ""
    assert table.cell(0, 2).text == "Bea Smith"
    assert table.cell(1, 0).text == ""
    assert table.cell(2, 0).text == "Cam\n2 Oak Ave"
    name = table.cell(0, 0).paragraphs[0].runs[0]
    street = table.cell(0, 0).paragraphs[1].runs[0]
    assert name.bold is True
    assert name.font.name == "Calibri"
    assert street.bold is False
    fonts = name._element.get_or_add_rPr().find(qn("w:rFonts"))
    assert fonts is not None
    assert fonts.get(qn("w:ascii")) == "Calibri"
    section = document.sections[0]
    assert section.page_width.twips == round(dimensions.page_width * 20)
    bottom = round(dimensions.bottom_margin_pt * 20)
    assert section.bottom_margin.twips == bottom - min(120, bottom // 2)
    assert section.header_distance.twips == 0


def test_render_without_gutters_uses_one_cell_per_label(tmp_path: Path, dimensions_csv: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")
    labels = [
        Label(lines=["Ada Lovelace"], bold_first=True),
        Label(lines=["Bea Smith"], bold_first=True),
    ]
    path = tmp_path / "labels.docx"

    DocRender(dimensions).render(path, labels)

    document = Document(path)
    table = document.tables[0]
    assert len(table.rows) == 2
    assert len(table.columns) == 1
    assert table.cell(0, 0).text == "Ada Lovelace"
    assert table.cell(1, 0).text == "Bea Smith"
    assert document.sections[0].bottom_margin.twips == 0


def test_render_empty_label_list_writes_an_empty_table(tmp_path: Path, dimensions_csv: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")
    path = tmp_path / "empty.docx"

    DocRender(dimensions).render(path, [])

    document = Document(path)
    assert len(document.tables) == 1
    assert len(document.tables[0].rows) == 0


def test_write_run_creates_font_elements_when_the_run_has_none(dimensions_csv: Path) -> None:
    ignore_name = property(Font.name.fget, lambda _self, _value: None)
    renderer = DocRender(LabelDimensions.from_csv(dimensions_csv, "Avery 5165"))
    paragraph = Document().add_paragraph()

    with patch.object(Font, "name", ignore_name):
        renderer._write_run(paragraph, "Ada", bold=True)

    fonts = paragraph.runs[0]._element.get_or_add_rPr().find(qn("w:rFonts"))
    assert fonts is not None
    assert fonts.get(qn("w:ascii")) == "Calibri"
    assert fonts.get(qn("w:hAnsi")) == "Calibri"
    assert fonts.get(qn("w:cs")) == "Calibri"


def test_gutter_index_math(dimensions_csv: Path) -> None:
    wide = DocRender(LabelDimensions.from_csv(dimensions_csv, "Avery 8768"))
    single = DocRender(LabelDimensions.from_csv(dimensions_csv, "Avery 5165"))

    assert single._gutter_twips(vertical=False) == 0
    assert single._gutter_twips(vertical=True) == 0
    assert wide._gutter_twips(vertical=False) > 0
    assert wide._gutter_twips(vertical=True) > 0
    assert single._label_cell_index(0) == 0
    assert wide._label_cell_index(1) == 2
    assert single._table_row_index(1) == 1
    assert wide._table_row_index(1) == 2
    assert single._table_row_count(0) == 0
    assert wide._table_row_count(0) == 0
    assert single._table_row_count(3) == 3
    assert wide._table_row_count(3) == 5
    assert single._is_gutter_column(1) is False
    assert wide._is_gutter_column(0) is False
    assert wide._is_gutter_column(1) is True
    assert single._is_gutter_row(1) is False
    assert wide._is_gutter_row(1) is True

    widths = wide._column_widths()
    assert len(widths) == 3
    assert widths[1] == wide._gutter_twips(vertical=False)
    content = wide._twips(wide.dimensions.page_width)
    content -= wide._twips(wide.dimensions.left_margin_pt)
    content -= wide._twips(wide.dimensions.right_margin_pt)
    assert sum(widths) == content
    assert single._column_widths() == [single._twips(single.dimensions.page_width)]


def test_xml_helpers_replace_existing_nodes(dimensions_csv: Path) -> None:
    renderer = DocRender(LabelDimensions.from_csv(dimensions_csv, "Avery 8768"))
    document = Document()
    renderer._configure_section(document)
    renderer._configure_section(document)

    table = document.add_table(rows=1, cols=2)
    tbl_pr = table._tbl.tblPr
    look = tbl_pr.find(qn("w:tblLook"))
    if look is not None:
        tbl_pr.remove(look)
    renderer._set_table_geometry(table, [1000, 200])
    renderer._set_table_geometry(table, [1000, 200])
    assert tbl_pr.find(qn("w:tblLayout")).get(qn("w:type")) == "fixed"

    cell = table.rows[0].cells[0]
    renderer._set_cell_margins(cell, None)
    margins = {"top": 10, "bottom": 10, "left": 10, "right": 10}
    renderer._set_cell_margins(cell, margins)
    renderer._set_cell_margins(cell, margins)
    renderer._set_cell_margins(cell, None)
    assert cell._tc.get_or_add_tcPr().find(qn("w:tcMar")) is None
    renderer._set_cell_width(cell, 1000)
    renderer._set_cell_width(cell, 900)

    row = table.rows[0]
    renderer._prevent_row_split(row)
    renderer._prevent_row_split(row)
    assert row._tr.get_or_add_trPr().find(qn("w:cantSplit")) is not None

    properties = cell.paragraphs[0]._p.get_or_add_pPr()
    renderer._disable_widow_control(properties)
    renderer._disable_widow_control(properties)
    assert properties.find(qn("w:widowControl")).get(qn("w:val")) == "0"

    body = document.element.body
    section = body.find(qn("w:sectPr"))
    assert section is not None
    body.remove(section)
    renderer._add_trailing_paragraph(document)
    assert body[-1].tag == qn("w:p")
