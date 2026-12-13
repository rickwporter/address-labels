"""Path checks and command failure for the address-labels commands."""
from typing import Any

import typer


def cell_text(value: Any) -> str:
    """Extract text of provided cell value.

    This converts booleans, ints, etc to consistent string types.
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return "yes" if value else "no"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    return str(value).strip()


def fail(message: str) -> None:
    """Print the error message and exit to program."""
    typer.echo(message, err=True)
    raise typer.Exit(1)
