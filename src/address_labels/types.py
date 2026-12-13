"""Contains some basic models for labels."""

from pydantic import BaseModel


class Label(BaseModel):
    """One mailing label."""

    lines: list[str]
    bold_first: bool


class Skipped(BaseModel):
    """A spreadsheet row that did not become a label."""

    row: int
    name: str
    reason: str
