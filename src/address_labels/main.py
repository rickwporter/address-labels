"""Module containing the CLI things that pull this whole module together."""

from pathlib import Path
from typing import Annotated
from typing import Any

import typer
from rich.console import Console
from rich.table import Table

from .doc_render import DocRender
from .excel_source import choose_sheet
from .excel_source import labels_from_rows
from .excel_source import open_workbook
from .label_dimensions import LabelDimensions
from .pdf_render import PdfRender
from .rich_render import RichRender
from .types import Label
from .types import Skipped
from .utils import cell_text
from .utils import fail

app = typer.Typer(no_args_is_help=True, help="Manage action items in a spreadsheet.")

DimensionsFileOption = Annotated[
    str | None,
    typer.Option(
        "--dimensions",
        metavar="<filename>",
        envvar="DIMENSIONS_FILE",
        show_default=False,
        help="CSV file name with label dimensions",
    ),
]
ExcelArg = Annotated[
    str,
    typer.Argument(
        metavar="EXCEL",
        help="Excel workbook of addresses, such as '~/Downloads/Xmas List.xlsx'.",
    ),
]
SheetArg = Annotated[
    str | None,
    typer.Argument(
        metavar="SHEET",
        show_default=False,
        help="Worksheet name. Defaults to the first visible sheet.",
    ),
]

DEFAULT_LABEL_TYPE = "Avery 5161"
DIMENSIONS_FILE = Path(__file__).resolve().parent / "LabelDimensions.csv"
MAX_SKIPPED_COUNT = 10

# Display header for every LabelDimensions field, in CSV column order.
_SIZE_HEADERS: dict[str, str] = {
    "label_type_name": "Name",
    "label_sheet_width": "Sheet width",
    "label_sheet_height": "Sheet height",
    "top_margin": "Top",
    "bottom_margin": "Bottom",
    "left_margin": "Left",
    "right_margin": "Right",
    "number_of_rows": "Rows",
    "number_of_columns": "Columns",
    "horizontal_gutter": "H gutter",
    "vertical_gutter": "V gutter",
}


def _format_size(value: Any) -> str:
    if isinstance(value, float):
        return f"{value:.4f}".rstrip("0").rstrip(".") or "0"
    return str(value)


def _print_label_dimensions(products: list[LabelDimensions]) -> None:
    """Print every dimensions column. The table is wide enough to show them all."""
    count = len(products)
    noun = "product" if count == 1 else "products"
    table = Table(caption=f"{count} {noun}. Measurements in inches.")
    fields = list(LabelDimensions.model_fields)
    for name in fields:
        header = _SIZE_HEADERS.get(name, name)
        justify = "left" if name == "label_type_name" else "right"
        table.add_column(header, justify=justify, no_wrap=True, min_width=len(header))
    for product in products:
        table.add_row(*(_format_size(getattr(product, name)) for name in fields))
    # A width override is ignored on a dumb terminal unless height is set too.
    # Size the console to the table so every column stays visible.
    height = len(products) + 16
    probe = Console(width=1000, height=height)
    width = probe.measure(table).maximum
    Console(width=width, height=height).print(table, crop=False)


def _label_summary(labels: list[Label], dimensions: LabelDimensions, output: Path | None) -> str:
    pages = (len(labels) + dimensions.labels_per_page - 1) // dimensions.labels_per_page
    label_word = "label" if len(labels) == 1 else "labels"
    page_word = "page" if pages == 1 else "pages"
    summary = f"{len(labels)} {label_word} ({pages} {page_word}) of {dimensions.label_type_name}"
    if output is None:
        return summary
    return f"Wrote {summary} to {output.name}"


def _reject_bad_excel(excel: Path) -> None:
    if excel.suffix.lower() == ".xls":
        fail("Save the workbook as .xlsx (this script does not read legacy .xls).")
    if excel.suffix.lower() not in {".xlsx", ".xlsm"}:
        fail(f"Expected an .xlsx workbook, got {excel.name}.")
    if not excel.is_file():
        fail(f"Excel file not found: {excel.as_posix()}")


def _reject_bad_paths(excel: Path, doc: Path) -> None:
    _reject_bad_excel(excel)
    if not doc.parent.exists():
        fail(f"Output folder does not exist: {doc.parent}")
    try:
        if excel.resolve() == doc.resolve():
            fail("Output document has to be a different file than the spreadsheet.")
    except OSError as exc:
        fail(f"Could not use {doc.as_posix()}: {exc}")


def _renderer_factory(path: Path, dimensions: LabelDimensions) -> PdfRender | DocRender:
    """Pick Pdf or Doc from the output file extension."""
    chosen = {".pdf": PdfRender, ".docx": DocRender}.get(path.suffix.casefold())
    if chosen is None:
        fail(f"Output must be a .pdf or .docx file, not {path.name!r}.")
    return chosen(dimensions)


def _echo_skipped(skipped: list[Skipped]) -> None:
    hand = [item for item in skipped if item.reason == "hand deliver"]
    missing = [item for item in skipped if item.reason == "no address"]
    if hand:
        typer.echo(f"Skipped {len(hand)} marked Hand deliver")
    if missing:
        typer.echo(f"Skipped {len(missing)} without a street address:")
        for item in missing[:MAX_SKIPPED_COUNT]:
            typer.echo(f"  row {item.row}: {item.name or '(no name)'}")
        if len(missing) > MAX_SKIPPED_COUNT:
            typer.echo(f"  ... {len(missing) - MAX_SKIPPED_COUNT} more")


def _report(
    sheet: str,
    headers: list[Any],
    roles: list[str | None],
    output: Path,
    labels: list[Label],
    skipped: list[Skipped],
    dimensions: LabelDimensions,
) -> None:
    used = [cell_text(header) for header, role in zip(headers, roles, strict=False) if role and role not in {"notes"}]
    typer.echo(f"Using sheet {sheet!r} columns: {', '.join(used)}")
    typer.echo(_label_summary(labels, dimensions, output))
    _echo_skipped(skipped)


@app.command("export", short_help="Export the address labels to a PDF or Word file")
def export_labels(
    excel: ExcelArg,
    output: Annotated[
        str,
        typer.Argument(
            metavar="OUTPUT",
            help="Label file to write. .pdf draws a PDF; .docx writes Word.",
        ),
    ],
    sheet: SheetArg = None,
    label: Annotated[
        str,
        typer.Option(
            "--label",
            help="Label product in LabelDimensions.csv.",
        ),
    ] = DEFAULT_LABEL_TYPE,
    dimensions_file: DimensionsFileOption = None,
) -> None:
    """Create address labels for people who are not marked Hand deliver."""
    excel = Path(excel).expanduser()
    output = Path(output).expanduser()
    dimensions_file = Path(dimensions_file) if dimensions_file else DIMENSIONS_FILE
    dimensions = LabelDimensions.from_csv(dimensions_file, label)
    _reject_bad_paths(excel, output)
    renderer = _renderer_factory(output, dimensions)

    workbook = open_workbook(excel)
    try:
        worksheet, headers, roles, data_rows = choose_sheet(workbook, sheet)
        labels, skipped = labels_from_rows(roles, data_rows)
    finally:
        workbook.close()

    if not labels:
        hand = sum(1 for item in skipped if item.reason == "hand deliver")
        missing = [item for item in skipped if item.reason == "no address"]
        typer.echo(
            f"No labels to write from {worksheet.title!r}. "
            f"Skipped {hand} marked Hand deliver and {len(missing)} without a street.",
            err=True,
        )
        raise typer.Exit(1)

    renderer.render(output, labels)
    _report(worksheet.title, headers, roles, output, labels, skipped, dimensions)


@app.command("preview", short_help="Print the labels in a table")
def preview_labels(
    excel: ExcelArg,
    sheet: SheetArg = None,
    label: Annotated[
        str,
        typer.Option(
            "--label",
            help="Label product in LabelDimensions.csv.",
        ),
    ] = DEFAULT_LABEL_TYPE,
    dimensions_file: DimensionsFileOption = None,
) -> None:
    """Print address labels to the console in a table laid out like the sheet."""
    excel = Path(excel).expanduser()
    dimensions_file = Path(dimensions_file) if dimensions_file else DIMENSIONS_FILE
    dimensions = LabelDimensions.from_csv(dimensions_file, label)
    _reject_bad_excel(excel)

    workbook = open_workbook(excel)
    try:
        worksheet, headers, roles, data_rows = choose_sheet(workbook, sheet)
        labels, skipped = labels_from_rows(roles, data_rows)
    finally:
        workbook.close()

    if not labels:
        hand = sum(1 for item in skipped if item.reason == "hand deliver")
        missing = [item for item in skipped if item.reason == "no address"]
        typer.echo(
            f"No labels to show from {worksheet.title!r}. "
            f"Skipped {hand} marked Hand deliver and {len(missing)} without a street.",
            err=True,
        )
        raise typer.Exit(1)

    used = [cell_text(header) for header, role in zip(headers, roles, strict=False) if role and role not in {"notes"}]
    typer.echo(f"Using sheet {worksheet.title!r} columns: {', '.join(used)}")
    typer.echo(_label_summary(labels, dimensions, None))
    RichRender(dimensions).render(labels)
    _echo_skipped(skipped)


@app.command("skipped", short_help="Show the skipped rows with the reason.")
def skipped_labels(
    excel: ExcelArg,
    sheet: SheetArg = None,
) -> None:
    """Display all the skipped users, and the reason they were skipped."""
    excel = Path(excel).expanduser()

    workbook = open_workbook(excel)
    try:
        _worksheet, _headers, roles, data_rows = choose_sheet(workbook, sheet)
        _labels, skipped = labels_from_rows(roles, data_rows)
    finally:
        workbook.close()

    if not skipped:
        typer.echo("No skipped users")
        return

    nl = "\n    "
    display = [f"{item.name} (row {item.row}): {item.reason}" for item in skipped]
    typer.echo(f"Skipped:{nl + nl.join(display)}")


@app.command("sizes", short_help="Show label sheet sizes")
def label_sizes(
    name: Annotated[
        str | None,
        typer.Option(
            "--name",
            "-n",
            help="Keep products whose name contains this text.",
            show_default=False,
        ),
    ] = None,
    rows: Annotated[
        int | None,
        typer.Option(
            "--rows",
            "-r",
            min=1,
            help="Keep products with this many rows.",
            show_default=False,
        ),
    ] = None,
    columns: Annotated[
        int | None,
        typer.Option(
            "--columns",
            "-c",
            min=1,
            help="Keep products with this many columns.",
            show_default=False,
        ),
    ] = None,
    dimensions_file: DimensionsFileOption = None,
) -> None:
    """List label products from LabelDimensions.csv.

    Filters combine: a product must match every filter that is set. --name
    matches any part of the product name, ignoring case.
    """
    dimensions_file = Path(dimensions_file) if dimensions_file else DIMENSIONS_FILE
    products = LabelDimensions.all_from_csv(dimensions_file)
    matched = LabelDimensions.find_matches(products, name, rows, columns)
    if not matched:
        typer.echo("No label products match.")
        raise typer.Exit(1)
    _print_label_dimensions(matched)


if __name__ == "__main__":
    app()
