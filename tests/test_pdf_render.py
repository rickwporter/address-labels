from pathlib import Path
from unittest.mock import patch

from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen.canvas import Canvas

from address_labels.label_dimensions import LabelDimensions
from address_labels.pdf_render import PdfRender
from address_labels.types import Label


def test_render_writes_a_pdf_and_breaks_pages(tmp_path: Path, dimensions_csv: Path) -> None:
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")
    labels = [
        Label(lines=["Ada Lovelace", "1 Main St"], bold_first=True),
        Label(lines=["Bea Smith"], bold_first=False),
    ]
    shown = {"count": 0}
    original = Canvas.showPage

    def spy(self: Canvas) -> None:
        shown["count"] += 1
        original(self)

    path = tmp_path / "labels.pdf"
    with patch.object(Canvas, "showPage", spy):
        PdfRender(dimensions).render(path, labels)

    assert path.read_bytes().startswith(b"%PDF")
    assert shown["count"] >= 2


def test_render_empty_label_list_still_writes_a_pdf(tmp_path: Path, dimensions_csv: Path) -> None:
    path = tmp_path / "empty.pdf"
    dimensions = LabelDimensions.from_csv(dimensions_csv, "Avery 5165")

    PdfRender(dimensions).render(path, [])

    assert path.read_bytes().startswith(b"%PDF")


def _tiny(make_dimensions, height_points: float) -> PdfRender:
    return PdfRender(
        make_dimensions(
            label_sheet_width=2,
            label_sheet_height=height_points / 72,
            top_margin=0,
            bottom_margin=0,
            left_margin=0,
            right_margin=0,
            number_of_rows=1,
            number_of_columns=1,
            horizontal_gutter=0,
            vertical_gutter=0,
        )
    )


def test_draw_label_clips_lines_that_fall_outside_the_label(tmp_path: Path, make_dimensions) -> None:
    path = tmp_path / "clip.pdf"
    one_line = _tiny(make_dimensions, 24)
    none_fit = _tiny(make_dimensions, 10)
    label = Label(lines=["One", "Two"], bold_first=True)

    drawn: list[str] = []
    pdf = Canvas(str(path), pagesize=(one_line.dimensions.page_width, one_line.dimensions.page_height))
    pdf.drawString = lambda _x, _y, text: drawn.append(text)  # type: ignore[method-assign]
    one_line._draw_label(pdf, label, 0)
    assert drawn == ["One"]

    drawn.clear()
    none_fit._draw_label(pdf, label, 0)
    assert drawn == []


def test_wrap_text_breaks_on_word_boundaries(make_dimensions) -> None:
    renderer = PdfRender(make_dimensions())
    font = renderer.font_regular
    size = renderer.font_size
    one = stringWidth("Hello", font, size)
    both = stringWidth("Hello World", font, size)

    assert renderer._wrap_text("Hello World", font, (one + both) / 2) == ["Hello", "World"]
    huge = "Supercalifragilistic"
    assert renderer._wrap_text(huge, font, stringWidth(huge, font, size) / 2) == [huge]
    assert renderer._wrap_text("Hi", font, 500) == ["Hi"]
    assert renderer._wrap_text("   ", font, 0) == ["   "]


def test_wrapped_label_bolds_only_the_first_line(make_dimensions) -> None:
    renderer = PdfRender(make_dimensions())
    bold = Label(lines=["Ada Lovelace", "1 Main Street"], bold_first=True)
    plain = Label(lines=["Ada"], bold_first=False)

    assert renderer._wrapped_label(bold, 1000) == [("Ada Lovelace", True), ("1 Main Street", False)]
    assert renderer._wrapped_label(plain, 1000) == [("Ada", False)]
