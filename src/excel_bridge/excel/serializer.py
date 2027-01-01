"""JSON-safe serialization and A1 range validation for Excel values."""

import math
import re
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from typing import Any

from excel_bridge.models.common import (
    BridgeError,
    ErrorCode,
    ExcelCellError,
    ExcelErrorCode,
    NonFiniteNumber,
    NonFiniteNumberCode,
)
from excel_bridge.models.range import CellGrid, CellScalar

MAX_EXCEL_ROWS = 1_048_576
MAX_EXCEL_COLUMNS = 16_384

_CELL_PATTERN = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
_EXCEL_ERROR_MAP: dict[str, ExcelErrorCode] = {code.value: code for code in ExcelErrorCode}


@dataclass(frozen=True, kw_only=True)
class RangeBounds:
    """Validated 1-based rectangular bounds for an A1 range address."""

    start_row: int
    start_col: int
    end_row: int
    end_col: int
    normalized_address: str

    @property
    def row_count(self) -> int:
        return self.end_row - self.start_row + 1

    @property
    def column_count(self) -> int:
        return self.end_col - self.start_col + 1

    @property
    def cell_count(self) -> int:
        return self.row_count * self.column_count

    @property
    def is_single_cell(self) -> bool:
        return self.row_count == 1 and self.column_count == 1


def column_letters_to_index(letters: str) -> int:
    """Convert Excel column letters (A..XFD) to a 1-based column index."""
    index = 0

    for char in letters.upper():
        index = index * 26 + (ord(char) - ord("A") + 1)

    return index


def column_index_to_letters(index: int) -> str:
    """Convert a 1-based column index to Excel column letters."""
    is_out_of_bounds = index < 1 or index > MAX_EXCEL_COLUMNS

    if is_out_of_bounds:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=f"Column index out of Excel bounds: {index}",
        )

    letters: list[str] = []
    remaining = index

    while remaining > 0:
        remaining, remainder = divmod(remaining - 1, 26)
        letters.append(chr(ord("A") + remainder))

    return "".join(reversed(letters))


def format_cell_address(row: int, col: int) -> str:
    """Format 1-based row and column indices as an A1 cell address."""
    return f"{column_index_to_letters(col)}{row}"


def format_range_address(
    *,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
) -> str:
    """Format 1-based bounds as an A1 or A1:B2 range address."""
    start = format_cell_address(start_row, start_col)
    is_single_cell = start_row == end_row and start_col == end_col

    if is_single_cell:
        return start

    end = format_cell_address(end_row, end_col)

    return f"{start}:{end}"


def _parse_single_cell(token: str) -> tuple[int, int]:
    match = _CELL_PATTERN.match(token)

    if match is None:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=f"Invalid Excel cell reference: {token!r}",
        )

    col_letters, row_digits = match.groups()
    col_index = column_letters_to_index(col_letters)
    row_index = int(row_digits)
    is_out_of_bounds = (
        row_index < 1
        or row_index > MAX_EXCEL_ROWS
        or col_index < 1
        or col_index > MAX_EXCEL_COLUMNS
    )

    if is_out_of_bounds:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=f"Cell reference exceeds Excel worksheet bounds: {token!r}",
        )

    return row_index, col_index


def parse_range_address(address: str, max_cells: int = 10_000) -> RangeBounds:
    """Validate an A1 cell or rectangular range address and enforce cell limits."""
    stripped = address.strip()
    is_invalid_syntax = not stripped or "!" in stripped

    if is_invalid_syntax:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=f"Invalid Excel range address: {address!r}",
        )

    parts = stripped.split(":")

    if len(parts) == 1:
        start_row, start_col = _parse_single_cell(parts[0])
        end_row, end_col = start_row, start_col
    elif len(parts) == 2:
        start_row, start_col = _parse_single_cell(parts[0])
        end_row, end_col = _parse_single_cell(parts[1])
    else:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=f"Invalid Excel range address: {address!r}",
        )

    is_inverted = start_row > end_row or start_col > end_col

    if is_inverted:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=f"Range start must precede range end: {address!r}",
        )

    normalized = format_range_address(
        start_row=start_row,
        start_col=start_col,
        end_row=end_row,
        end_col=end_col,
    )
    bounds = RangeBounds(
        start_row=start_row,
        start_col=start_col,
        end_row=end_row,
        end_col=end_col,
        normalized_address=normalized,
    )

    if bounds.cell_count > max_cells:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=(
                f"Range {normalized} has {bounds.cell_count} cells, "
                f"exceeding the maximum of {max_cells}."
            ),
        )

    return bounds


def _is_appscript_missing_value(value: Any) -> bool:
    type_module = type(value).__module__
    keyword_name = getattr(value, "name", None)

    return type_module.startswith("appscript") and keyword_name == "missing_value"


def serialize_cell_value(value: Any) -> CellScalar:
    """Convert a single Excel value into a JSON-safe scalar or structured error."""
    is_missing = value is None or _is_appscript_missing_value(value)

    if is_missing:
        return None

    if isinstance(value, (ExcelCellError, NonFiniteNumber)):
        return value

    if isinstance(value, bool):
        return value

    if isinstance(value, int):
        return value

    if isinstance(value, float):
        if math.isnan(value):
            return NonFiniteNumber(value=NonFiniteNumberCode.NAN)

        if math.isinf(value):
            code = NonFiniteNumberCode.INFINITY if value > 0 else NonFiniteNumberCode.NEG_INFINITY
            return NonFiniteNumber(value=code)

        if value == 0.0:
            return 0.0

        return value

    if isinstance(value, Decimal):
        if value.is_nan():
            return NonFiniteNumber(value=NonFiniteNumberCode.NAN)

        if value.is_infinite():
            code = NonFiniteNumberCode.INFINITY if value > 0 else NonFiniteNumberCode.NEG_INFINITY
            return NonFiniteNumber(value=code)

        if value == value.to_integral_value():
            return int(value)

        as_float = float(value)

        if math.isinf(as_float):
            code = (
                NonFiniteNumberCode.INFINITY if as_float > 0 else NonFiniteNumberCode.NEG_INFINITY
            )
            return NonFiniteNumber(value=code)

        return as_float

    if isinstance(value, datetime):
        return value.isoformat()

    if isinstance(value, date):
        return value.isoformat()

    if isinstance(value, str):
        excel_error = _EXCEL_ERROR_MAP.get(value)

        if excel_error is not None:
            return ExcelCellError(code=excel_error)

        return value

    raise TypeError(f"Unsupported Excel cell value type: {type(value).__name__}")


def normalize_grid(
    *,
    raw: Any,
    row_count: int,
    column_count: int,
) -> list[list[Any]]:
    """Normalize an xlwings scalar, 1D sequence, or 2D sequence to (row_count, column_count)."""
    is_single_cell = row_count == 1 and column_count == 1

    if is_single_cell:
        if isinstance(raw, (list, tuple)):
            is_single_nested_cell = (
                len(raw) == 1 and isinstance(raw[0], (list, tuple)) and len(raw[0]) == 1
            )

            if is_single_nested_cell:
                return [[raw[0][0]]]

            is_single_flat_cell = len(raw) == 1 and not isinstance(raw[0], (list, tuple))

            if is_single_flat_cell:
                return [[raw[0]]]

        return [[raw]]

    is_2d_sequence = (
        isinstance(raw, (list, tuple)) and bool(raw) and isinstance(raw[0], (list, tuple))
    )

    if is_2d_sequence:
        return [list(row) for row in raw]

    if isinstance(raw, (list, tuple)):
        if row_count == 1:
            return [list(raw)]

        if column_count == 1:
            return [[item] for item in raw]

    raise ValueError(f"Cannot normalize raw Excel payload into a {row_count}x{column_count} grid.")


def serialize_range_values(raw_values: Any) -> CellGrid:
    """Normalize a scalar, 1D sequence, or 2D sequence into a 2D JSON-safe CellGrid."""
    if not isinstance(raw_values, (list, tuple)):
        return [[serialize_cell_value(raw_values)]]

    if not raw_values:
        return []

    if not isinstance(raw_values[0], (list, tuple)):
        return [[serialize_cell_value(item) for item in raw_values]]

    return [[serialize_cell_value(item) for item in row] for row in raw_values]


def serialize_formula_grid(
    *,
    raw_formulas: Any,
    row_count: int,
    column_count: int,
) -> list[list[str | None]]:
    """Normalize an xlwings formula payload into a 2D grid of formula strings or None."""
    grid = normalize_grid(raw=raw_formulas, row_count=row_count, column_count=column_count)
    serialized: list[list[str | None]] = []

    for row in grid:
        serialized_row: list[str | None] = []

        for cell in row:
            is_empty = cell is None or cell == "" or _is_appscript_missing_value(cell)
            serialized_row.append(None if is_empty else str(cell))

        serialized.append(serialized_row)

    return serialized
