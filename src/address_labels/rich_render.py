"""Contains the RichRender class for rendering a label preview to the console or a text file."""

from pathlib import Path
from typing import TextIO

from rich.box import SQUARE
from rich.console import Console
from rich.table import Table
from rich.text import Text

from .label_dimensions import LabelDimensions
from .types import Label


class RichRender:
    """Print labels in a table laid out like the sheet."""

    def __init__(self, dimensions: LabelDimensions) -> None:
        """Construct a RichRender object with specified label dimensions."""
        self.dimensions = dimensions

    def render(self, path: Path, labels: list[Label]) -> None:
        """Render the labels to the specified file."""
        with path.open("w", encoding="utf-8") as file:
            self._write(labels, file)

    def preview(self, labels: list[Label]) -> None:
        """Render the labels to the console."""
        self._write(labels, None)

    def _write(self, labels: list[Label], file: TextIO | None) -> None:
        if not labels:
            return
        table = self._table(labels)
        # A width override is ignored on a dumb terminal unless height is set too.
        # Size the console to the table so every column stays visible.
        height = 8 + self._table_height(labels)
        probe = Console(width=1000, height=height)
        width = probe.measure(table).maximum
        if file is None:
            console = Console(width=width, height=height)
        else:
            console = Console(file=file, width=width, height=height, color_system=None, no_color=True)
        console.print(table, crop=False)

    def _table(self, labels: list[Label]) -> Table:
        columns = self.dimensions.number_of_columns
        table = Table(
            title=self.dimensions.label_type_name,
            show_header=False,
            show_lines=True,
            box=SQUARE,
            padding=(0, 2),
        )
        width = self._column_width(labels)
        for _column in range(columns):
            table.add_column(no_wrap=True, min_width=width, vertical="top")
        for cells in self._rows(labels, columns):
            table.add_row(*cells)
        return table

    def _rows(self, labels: list[Label], columns: int) -> list[list[Text | str]]:
        rows: list[list[Text | str]] = []
        row_count = (len(labels) + columns - 1) // columns
        for row_index in range(row_count):
            cells: list[Text | str] = []
            for column in range(columns):
                index = row_index * columns + column
                cells.append(self._label_text(labels[index]) if index < len(labels) else "")
            rows.append(cells)
        return rows

    def _label_text(self, label: Label) -> Text:
        text = Text()
        for index, line in enumerate(label.lines):
            if index:
                text.append("\n")
            if label.bold_first and index == 0:
                text.append(line, style="bold")
            else:
                text.append(line)
        return text

    def _column_width(self, labels: list[Label]) -> int:
        return max((len(line) for label in labels for line in label.lines), default=0)

    def _table_height(self, labels: list[Label]) -> int:
        columns = self.dimensions.number_of_columns
        row_count = (len(labels) + columns - 1) // columns
        height = 3
        for row_index in range(row_count):
            chunk = labels[row_index * columns : (row_index + 1) * columns]
            height += max(len(label.lines) for label in chunk) + 2
        return height
