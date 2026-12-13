"""Contains the PdfRender class and other code to render labels to a PDF file."""

from pathlib import Path

from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen.canvas import Canvas

from .label_dimensions import LabelDimensions
from .types import Label


class PdfRender:
    """Draw each label on the Avery grid. The type size stays fixed."""

    font_regular = "Helvetica"
    font_bold = "Helvetica-Bold"
    font_size = 11
    leading = 13
    padding = 4

    def __init__(self, dimensions: LabelDimensions) -> None:
        """Construct a PdfRender object with specified label dimensions."""
        self.dimensions = dimensions

    def render(self, path: Path, labels: list[Label]) -> None:
        """Render the labels to the specified file."""
        dimensions = self.dimensions
        pdf = Canvas(str(path), pagesize=(dimensions.page_width, dimensions.page_height))
        per_page = dimensions.labels_per_page
        for index, label in enumerate(labels):
            if index > 0 and index % per_page == 0:
                pdf.showPage()
            self._draw_label(pdf, label, index % per_page)
        pdf.save()

    def _draw_label(self, pdf: Canvas, label: Label, index_on_page: int) -> None:
        dimensions = self.dimensions
        x, top = dimensions.label_origin(index_on_page)
        max_width = dimensions.label_width - (2 * self.padding)
        baseline = top - self.padding - self.font_size
        lowest = top - dimensions.label_height + self.padding
        for text, bold in self._wrapped_label(label, max_width):
            if baseline < lowest:
                break
            pdf.setFont(self.font_bold if bold else self.font_regular, self.font_size)
            pdf.drawString(x + self.padding, baseline, text)
            baseline -= self.leading

    def _wrapped_label(self, label: Label, max_width: float) -> list[tuple[str, bool]]:
        wrapped: list[tuple[str, bool]] = []
        for index, line in enumerate(label.lines):
            bold = label.bold_first and index == 0
            font = self.font_bold if bold else self.font_regular
            wrapped.extend((piece, bold) for piece in self._wrap_text(line, font, max_width))
        return wrapped

    def _wrap_text(self, text: str, font: str, max_width: float) -> list[str]:
        if stringWidth(text, font, self.font_size) <= max_width:
            return [text]
        pieces: list[str] = []
        current = ""
        for word in text.split():
            trial = word if not current else f"{current} {word}"
            if stringWidth(trial, font, self.font_size) <= max_width:
                current = trial
                continue
            if current:
                pieces.append(current)
            current = word
        if current:
            pieces.append(current)
        return pieces or [text]
