[![codecov](https://codecov.io/gh/rickwporter/address-labels/branch/main/graph/badge.svg)](https://codecov.io/gh/rickwporter/address-labels)


# address-labels

Create mailing labels from an Excel address list. The tool finds the name and address columns, skips rows that should not be mailed, and lays the rest out for a label sheet.

Output is a PDF, a Word document, or plain text. The default sheet is Avery 5161. `address-labels dimensions` lists the other label formats that ship with the package.

Published on [PyPI](https://pypi.org/project/address-labels/) as `address-labels`. Requires Python 3.10 or newer.

## Install

```sh
pip install address-labels
```

With [uv](https://docs.astral.sh/uv/):

```sh
uv tool install address-labels
```

```sh
address-labels --help
```

## Spreadsheet

Use an `.xlsx` or `.xlsm` workbook. The header row needs a name (or first and last name) and a street, city, or city/state/zip column. Headers are matched loosely, so `Name`, `Street Address`, `Home City`, `Zip Code`, and similar titles all work. The header can sit a few rows below the top of the sheet.

A typical sheet:

| Name | Address | City | State | Zip | Delivery |
| --- | --- | --- | --- | --- | --- |
| Ada Lovelace | 12 Analytical Engine Ln | London |  | SW1A 1AA | |
| Grace Hopper | 1 Compiler Way | Arlington | VA | 22201 | Hand deliver |

Rows are skipped when:

- a cell says `Hand deliver`, or a Hand deliver / Delivery column is marked yes
- the row has a name but no street

Empty rows are ignored. United States is left off the label. A spouse or partner column is folded into the name (`Ada and Charles Lovelace` when first, last, and spouse are separate).

Pass a sheet name when the workbook has more than one worksheet. Otherwise the first visible sheet is used.

## Commands

Export labels. The output extension chooses the format: `.pdf`, `.docx`, or `.txt`.

```sh
address-labels export "Xmas List.xlsx" labels.pdf
address-labels export "Xmas List.xlsx" labels.docx "Cards"
address-labels export "Xmas List.xlsx" labels.txt --label "Avery 5160"
```

`--include` chooses who is printed:

- `active` (default) prints addresses and reports skipped rows
- `skipped` prints skipped names only, with no address
- `all` prints active labels, then skipped names

Preview the same layout in the terminal:

```sh
address-labels preview "Xmas List.xlsx"
address-labels preview "Xmas List.xlsx" --include all
```

List every skipped row and why it was skipped:

```sh
address-labels skipped "Xmas List.xlsx"
```

List label products. Filters combine, and `--name` matches any part of the product name:

```sh
address-labels dimensions
address-labels dimensions --name 5161
address-labels dimensions --rows 10 --columns 2
```

`LABEL_NAME` overrides the default product (`Avery 5161`). `DIMENSIONS_FILE` points at a different CSV with the same columns as the packaged `LabelDimensions.csv`. Measurements in that file are inches.

## Development

From a checkout of this repository, [uv](https://docs.astral.sh/uv/) installs the project and its dependencies:

```sh
uv sync
uv run address-labels --help
```

```sh
make test       # pytest
make coverage   # pytest with a coverage report
make lint       # ruff
make delint     # ruff --fix
```

## License

MIT. See [LICENSE](LICENSE).
