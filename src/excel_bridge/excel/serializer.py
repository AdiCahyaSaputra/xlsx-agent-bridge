"""JSON-safe serialization for native Excel values and error tokens."""

from typing import Any

from excel_bridge.models.range import CellGrid, CellScalar


def serialize_cell_value(value: Any) -> CellScalar:
    """Convert a single Excel value into a JSON-safe scalar or structured error."""
    raise NotImplementedError(
        "Milestone 1: serialize dates, Decimal, NaN/infinity, and Excel error values."
    )


def serialize_range_values(raw_values: Any) -> CellGrid:
    """Normalize an xlwings scalar, 1D list, or 2D grid into a 2D JSON-safe grid."""
    raise NotImplementedError("Milestone 1: normalize range values to a 2D CellGrid.")
