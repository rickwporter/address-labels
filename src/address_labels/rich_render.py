"""Contains the RichRender class for rendering a label preview to the console."""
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

    def render(self, labels: list[Label]) -> None:
        """Render the labels to the console."""
        if not labels:
            return
        pages = self._pages(labels)
        tables = [self._table(page, index, len(pages)) for index, page in enumerate(pages)]
        # A width override is ignored on a dumb terminal unless height is set too.
        # Size the console to the table so every column stays visible.
        height = 8 + sum(self._page_height(page) for page in pages)
        probe = Console(width=1000, height=height)
        width = max(probe.measure(table).maximum for table in tables)
        console = Console(width=width, height=height)
        for index, table in enumerate(tables):
            if index:
                console.print()
            console.print(table, crop=False)

    def _pages(self, labels: list[Label]) -> list[list[Label]]:
        per_page = self.dimensions.labels_per_page
        return [labels[start : start + per_page] for start in range(0, len(labels), per_page)]

    def _table(
        self,
        labels: list[Label],
        page_index: int,
        page_count: int,
    ) -> Table:
        columns = self.dimensions.number_of_columns
        table = Table(
            title=self._title(page_index, page_count),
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

    def _title(self, page_index: int, page_count: int) -> str:
        name = self.dimensions.label_type_name
        if page_count <= 1:
            return name
        return f"{name}  {page_index + 1}/{page_count}"

    def _column_width(self, labels: list[Label]) -> int:
        return max((len(line) for label in labels for line in label.lines), default=0)

    def _page_height(self, labels: list[Label]) -> int:
        columns = self.dimensions.number_of_columns
        row_count = (len(labels) + columns - 1) // columns
        height = 3
        for row_index in range(row_count):
            chunk = labels[row_index * columns : (row_index + 1) * columns]
            height += max(len(label.lines) for label in chunk) + 2
        return height
