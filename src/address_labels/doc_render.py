"""Contains the DocRender class and other code to render labels to a document file (e.g. *.docx)."""
from pathlib import Path

from docx import Document
from docx.document import Document as WordDocument
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.xmlchemy import BaseOxmlElement
from docx.shared import Pt
from docx.shared import Twips
from docx.table import Table as WordTable
from docx.table import _Cell as WordCell
from docx.table import _Row as WordRow
from docx.text.paragraph import Paragraph

from .label_dimensions import LabelDimensions
from .types import Label

TWIPS_PER_POINT = 20


class DocRender:
    """Write labels as a Word table sized from the same sheet geometry."""

    font_name = "Calibri"
    font_size = Pt(11)
    cell_margin = {"top": 40, "bottom": 20, "left": 144, "right": 100}
    # Ten exact rows fill the body. Word still places a paragraph after the
    # table, so this slack comes only from the bottom margin.
    bottom_slack_twips = 120

    def __init__(self, dimensions: LabelDimensions) -> None:
        """Construct a DocRender object with specified label dimensions."""
        self.dimensions = dimensions

    def render(self, path: Path, labels: list[Label]) -> None:
        """Render the labels to the specified file."""
        document = Document()
        self._configure_section(document)
        self._configure_normal_style(document)
        table = self._add_label_table(document, labels)
        self._place_labels(table, labels)
        self._add_trailing_paragraph(document)
        document.save(path)

    def _configure_section(self, document: WordDocument) -> None:
        dimensions = self.dimensions
        section = document.sections[0]
        section.page_width = Twips(self._twips(dimensions.page_width))
        section.page_height = Twips(self._twips(dimensions.page_height))
        section.top_margin = Twips(self._twips(dimensions.top_margin_pt))
        section.bottom_margin = Twips(self._bottom_margin_twips())
        section.left_margin = Twips(self._twips(dimensions.left_margin_pt))
        section.right_margin = Twips(self._twips(dimensions.right_margin_pt))
        section.header_distance = Twips(0)
        section.footer_distance = Twips(0)
        section.gutter = Twips(0)
        grid = section._sectPr.find(qn("w:docGrid"))
        if grid is not None:
            section._sectPr.remove(grid)

    def _configure_normal_style(self, document: WordDocument) -> None:
        style = document.styles["Normal"]
        style.font.name = self.font_name
        style.font.size = self.font_size
        style.font.bold = False
        paragraph = style.paragraph_format
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)
        paragraph.line_spacing = 1.0
        paragraph.line_spacing_rule = WD_LINE_SPACING.SINGLE

    def _add_label_table(self, document: WordDocument, labels: list[Label]) -> WordTable:
        dimensions = self.dimensions
        label_rows = (len(labels) + dimensions.number_of_columns - 1) // dimensions.number_of_columns
        widths = self._column_widths()
        table = document.add_table(rows=self._table_row_count(label_rows), cols=len(widths))
        table.autofit = False
        table.allow_autofit = False
        self._set_table_geometry(table, widths)
        for row_index, row in enumerate(table.rows):
            gutter_row = self._is_gutter_row(row_index)
            height = self._gutter_twips(vertical=True) if gutter_row else self._row_height()
            row.height = Twips(height)
            row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            self._prevent_row_split(row)
            for column, (cell, width) in enumerate(zip(row.cells, widths, strict=False)):
                cell.width = Twips(width)
                self._set_cell_width(cell, width)
                text_cell = not gutter_row and not self._is_gutter_column(column)
                self._set_cell_margins(cell, self.cell_margin if text_cell else None)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                self._format_paragraph(cell.paragraphs[0])
        return table

    def _place_labels(self, table: WordTable, labels: list[Label]) -> None:
        dimensions = self.dimensions
        for index, label in enumerate(labels):
            label_row, column = divmod(index, dimensions.number_of_columns)
            row_index = self._table_row_index(label_row)
            cell_index = self._label_cell_index(column)
            self._write_label(table.rows[row_index].cells[cell_index], label)

    def _write_label(self, cell: WordCell, label: Label) -> None:
        paragraph = cell.paragraphs[0]
        self._format_paragraph(paragraph)
        self._write_run(paragraph, label.lines[0], bold=label.bold_first)
        for line in label.lines[1:]:
            paragraph = cell.add_paragraph()
            self._format_paragraph(paragraph)
            self._write_run(paragraph, line, bold=False)

    def _write_run(self, paragraph: Paragraph, text: str, bold: bool) -> None:
        run = paragraph.add_run(text)
        run.bold = bold
        run.font.name = self.font_name
        run.font.size = self.font_size
        fonts = run._element.get_or_add_rPr().find(qn("w:rFonts"))
        if fonts is None:
            fonts = OxmlElement("w:rFonts")
            run._element.get_or_add_rPr().append(fonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs"):
            fonts.set(qn(attr), self.font_name)

    def _format_paragraph(self, paragraph: Paragraph) -> None:
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0
        fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
        self._disable_widow_control(paragraph._p.get_or_add_pPr())

    def _add_trailing_paragraph(self, document: WordDocument) -> None:
        paragraph = OxmlElement("w:p")
        properties = OxmlElement("w:pPr")
        spacing = OxmlElement("w:spacing")
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), "0")
        spacing.set(qn("w:line"), "20")
        spacing.set(qn("w:lineRule"), "exact")
        properties.append(spacing)
        self._disable_widow_control(properties)
        run_properties = OxmlElement("w:rPr")
        for tag in ("w:sz", "w:szCs"):
            size = OxmlElement(tag)
            size.set(qn("w:val"), "2")
            run_properties.append(size)
        properties.append(run_properties)
        paragraph.append(properties)
        section = document.element.body.find(qn("w:sectPr"))
        if section is not None:
            section.addprevious(paragraph)
        else:
            document.element.body.append(paragraph)

    def _bottom_margin_twips(self) -> int:
        bottom = self._twips(self.dimensions.bottom_margin_pt)
        return bottom - min(self.bottom_slack_twips, bottom // 2)

    def _column_widths(self) -> list[int]:
        dimensions = self.dimensions
        columns = dimensions.number_of_columns
        content = self._twips(dimensions.page_width)
        content -= self._twips(dimensions.left_margin_pt)
        content -= self._twips(dimensions.right_margin_pt)
        gutter = self._gutter_twips(vertical=False)
        label_total = content - gutter * (columns - 1)
        base, extra = divmod(label_total, columns)
        widths: list[int] = []
        for index in range(columns):
            widths.append(base + (1 if index < extra else 0))
            if gutter and index < columns - 1:
                widths.append(gutter)
        return widths

    def _row_height(self) -> int:
        dimensions = self.dimensions
        content = self._twips(dimensions.page_height)
        content -= self._twips(dimensions.top_margin_pt)
        content -= self._twips(dimensions.bottom_margin_pt)
        gutters = self._gutter_twips(vertical=True) * (dimensions.number_of_rows - 1)
        return (content - gutters) // dimensions.number_of_rows

    def _gutter_twips(self, vertical: bool) -> int:
        dimensions = self.dimensions
        count = dimensions.number_of_rows if vertical else dimensions.number_of_columns
        if count <= 1:
            return 0
        points = dimensions.vertical_gutter_pt if vertical else dimensions.horizontal_gutter_pt
        return self._twips(points)

    def _is_gutter_column(self, index: int) -> bool:
        return self._gutter_twips(vertical=False) > 0 and index % 2 == 1

    def _is_gutter_row(self, index: int) -> bool:
        return self._gutter_twips(vertical=True) > 0 and index % 2 == 1

    def _label_cell_index(self, column: int) -> int:
        if self._gutter_twips(vertical=False) == 0:
            return column
        return column * 2

    def _table_row_index(self, label_row: int) -> int:
        if self._gutter_twips(vertical=True) == 0:
            return label_row
        return label_row * 2

    def _table_row_count(self, label_rows: int) -> int:
        if label_rows <= 0:
            return 0
        if self._gutter_twips(vertical=True) == 0:
            return label_rows
        return label_rows * 2 - 1

    @staticmethod
    def _twips(points: float) -> int:
        return round(points * TWIPS_PER_POINT)

    @staticmethod
    def _disable_widow_control(properties: BaseOxmlElement) -> None:
        control = properties.find(qn("w:widowControl"))
        if control is None:
            control = OxmlElement("w:widowControl")
            properties.append(control)
        control.set(qn("w:val"), "0")

    def _set_table_geometry(self, table: WordTable, widths: list[int]) -> None:
        tbl = table._tbl
        tbl_pr = tbl.tblPr
        total = sum(widths)
        self._set_dxa(tbl_pr, "w:tblW", total)
        layout = tbl_pr.find(qn("w:tblLayout"))
        if layout is None:
            layout = OxmlElement("w:tblLayout")
            tbl_pr.append(layout)
        layout.set(qn("w:type"), "fixed")
        self._set_dxa(tbl_pr, "w:tblInd", 0)
        self._append_borders(tbl_pr, "w:tblBorders", ("top", "left", "bottom", "right", "insideH", "insideV"))
        self._set_table_cell_margins(tbl_pr)
        self._disable_table_look(tbl_pr)
        grid = tbl.find(qn("w:tblGrid"))
        if grid is not None:
            tbl.remove(grid)
        grid = OxmlElement("w:tblGrid")
        for width in widths:
            column = OxmlElement("w:gridCol")
            column.set(qn("w:w"), str(width))
            grid.append(column)
        tbl_pr.addnext(grid)

    def _set_table_cell_margins(self, tbl_pr: BaseOxmlElement) -> None:
        margins = OxmlElement("w:tblCellMar")
        for edge, value in self.cell_margin.items():
            node = OxmlElement(f"w:{edge}")
            node.set(qn("w:w"), str(value))
            node.set(qn("w:type"), "dxa")
            margins.append(node)
        existing = tbl_pr.find(qn("w:tblCellMar"))
        if existing is not None:
            tbl_pr.remove(existing)
        tbl_pr.append(margins)

    @staticmethod
    def _disable_table_look(tbl_pr: BaseOxmlElement) -> None:
        look = tbl_pr.find(qn("w:tblLook"))
        if look is None:
            look = OxmlElement("w:tblLook")
            tbl_pr.append(look)
        look.set(qn("w:val"), "0000")
        for flag in ("w:firstRow", "w:lastRow", "w:firstColumn", "w:lastColumn"):
            look.set(qn(flag), "0")
        look.set(qn("w:noHBand"), "1")
        look.set(qn("w:noVBand"), "1")

    def _set_cell_width(self, cell: WordCell, width: int) -> None:
        tc_pr = cell._tc.get_or_add_tcPr()
        self._set_dxa(tc_pr, "w:tcW", width)
        self._append_borders(tc_pr, "w:tcBorders", ("top", "left", "bottom", "right"))

    def _set_cell_margins(self, cell: WordCell, margins: dict[str, int] | None) -> None:
        tc_pr = cell._tc.get_or_add_tcPr()
        existing = tc_pr.find(qn("w:tcMar"))
        if existing is not None:
            tc_pr.remove(existing)
        if not margins:
            return
        tc_mar = OxmlElement("w:tcMar")
        for edge, value in margins.items():
            node = OxmlElement(f"w:{edge}")
            node.set(qn("w:w"), str(value))
            node.set(qn("w:type"), "dxa")
            tc_mar.append(node)
        tc_pr.append(tc_mar)

    @staticmethod
    def _set_dxa(parent: BaseOxmlElement, tag: str, width: int) -> None:
        node = parent.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            parent.append(node)
        node.set(qn("w:w"), str(width))
        node.set(qn("w:type"), "dxa")

    @staticmethod
    def _append_borders(parent: BaseOxmlElement, tag: str, edges: tuple[str, ...]) -> None:
        existing = parent.find(qn(tag))
        if existing is not None:
            parent.remove(existing)
        borders = OxmlElement(tag)
        for edge in edges:
            element = OxmlElement(f"w:{edge}")
            element.set(qn("w:val"), "nil")
            element.set(qn("w:sz"), "0")
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), "auto")
            borders.append(element)
        parent.append(borders)

    @staticmethod
    def _prevent_row_split(row: WordRow) -> None:
        tr_pr = row._tr.get_or_add_trPr()
        if tr_pr.find(qn("w:cantSplit")) is None:
            tr_pr.append(OxmlElement("w:cantSplit"))
