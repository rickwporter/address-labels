"""Contains the LabelDimensions class which drives layouts within the renderers."""
from __future__ import annotations

import csv
from collections.abc import Iterable
from pathlib import Path

from pydantic import BaseModel
from pydantic import ConfigDict
from pydantic import Field
from reportlab.lib.units import inch

from .utils import fail


class LabelDimensions(BaseModel):
    """Sheet geometry for one product in LabelDimensions.csv."""

    model_config = ConfigDict(populate_by_name=True)

    label_type_name: str = Field(alias="labelTypeName")
    label_sheet_width: float = Field(alias="labelSheetWidth")
    label_sheet_height: float = Field(alias="labelSheetHeight")
    top_margin: float = Field(alias="topMargin")
    bottom_margin: float = Field(alias="bottomMargin")
    left_margin: float = Field(alias="leftMargin")
    right_margin: float = Field(alias="rightMargin")
    number_of_rows: int = Field(alias="numberOfRows")
    number_of_columns: int = Field(alias="numberOfColumns")
    horizontal_gutter: float = Field(alias="horizontalGutter")
    vertical_gutter: float = Field(alias="verticalGutter")

    @classmethod
    def all_from_csv(cls, path: Path) -> list[LabelDimensions]:
        """Return every product in the dimensions file, in file order."""
        try:
            handle = path.open(newline="", encoding="utf-8")
        except OSError as exc:
            fail(f"Could not read label dimensions {path}: {exc}")
        with handle:
            return [cls.model_validate(row) for row in csv.DictReader(handle)]

    @classmethod
    def from_csv(cls, path: Path, name: str) -> LabelDimensions:
        """Return the product named `name` from the dimensions file."""
        matches = cls.find_matches(cls.all_from_csv(path), name, None, None)
        if not matches:
            fail(f"No label product named {name!r} in {path}.")
        if len(matches) > 1:
            found = ", ".join(match.label_type_name for match in matches)
            fail(f"Found {len(matches)} matches for {name!r} in {path}: {found}.")
        return matches[0]

    @classmethod
    def find_matches(
        cls,
        products: Iterable[LabelDimensions],
        name: str | None,
        rows: int | None,
        columns: int | None,
    ) -> list[LabelDimensions]:
        """Keep products matching every filter that is set."""
        needle = (name or "").casefold().strip()
        matched: list[LabelDimensions] = []
        for product in products:
            if needle and needle not in product.label_type_name.casefold():
                continue
            if rows is not None and product.number_of_rows != rows:
                continue
            if columns is not None and product.number_of_columns != columns:
                continue
            matched.append(product)
        return matched

    @staticmethod
    def _points(inches: float) -> float:
        return inches * inch

    @property
    def page_width(self) -> float:
        return self._points(self.label_sheet_width)

    @property
    def page_height(self) -> float:
        return self._points(self.label_sheet_height)

    @property
    def top_margin_pt(self) -> float:
        return self._points(self.top_margin)

    @property
    def bottom_margin_pt(self) -> float:
        return self._points(self.bottom_margin)

    @property
    def left_margin_pt(self) -> float:
        return self._points(self.left_margin)

    @property
    def right_margin_pt(self) -> float:
        return self._points(self.right_margin)

    @property
    def horizontal_gutter_pt(self) -> float:
        if self.number_of_columns <= 1:
            return 0.0
        return self._points(self.horizontal_gutter)

    @property
    def vertical_gutter_pt(self) -> float:
        if self.number_of_rows <= 1:
            return 0.0
        return self._points(self.vertical_gutter)

    @property
    def labels_per_page(self) -> int:
        return self.number_of_rows * self.number_of_columns

    @property
    def label_width(self) -> float:
        """Width of one label, in points."""
        gutters = self.horizontal_gutter_pt * (self.number_of_columns - 1)
        usable = self.page_width - self.left_margin_pt - self.right_margin_pt - gutters
        return usable / self.number_of_columns

    @property
    def label_height(self) -> float:
        """Height of one label, in points."""
        gutters = self.vertical_gutter_pt * (self.number_of_rows - 1)
        usable = self.page_height - self.top_margin_pt - self.bottom_margin_pt - gutters
        return usable / self.number_of_rows

    def label_origin(self, index_on_page: int) -> tuple[float, float]:
        """Top-left corner of a label, in PDF points (origin at the bottom-left)."""
        column = index_on_page % self.number_of_columns
        row = index_on_page // self.number_of_columns
        x = self.left_margin_pt + column * (self.label_width + self.horizontal_gutter_pt)
        top = self.page_height - self.top_margin_pt - row * (self.label_height + self.vertical_gutter_pt)
        return x, top
