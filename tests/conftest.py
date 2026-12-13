"""Fixtures shared by the address-labels tests."""

from pathlib import Path
from typing import Any

import pytest

from address_labels.label_dimensions import LabelDimensions
from address_labels.main import DIMENSIONS_FILE


@pytest.fixture
def dimensions_csv() -> Path:
    return DIMENSIONS_FILE


@pytest.fixture
def make_dimensions():
    def _make(**overrides: Any) -> LabelDimensions:
        values: dict[str, Any] = {
            "label_type_name": "Custom",
            "label_sheet_width": 8.5,
            "label_sheet_height": 11,
            "top_margin": 0.5,
            "bottom_margin": 0.5,
            "left_margin": 0.5,
            "right_margin": 0.5,
            "number_of_rows": 2,
            "number_of_columns": 2,
            "horizontal_gutter": 0.25,
            "vertical_gutter": 0.25,
        }
        values.update(overrides)
        return LabelDimensions(**values)

    return _make
