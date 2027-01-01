"""Live Excel write and save operations executed inside the dedicated worker."""

from typing import Any

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.excel.adapter import classify_excel_exception
from excel_bridge.excel.formatter import ExcelFormatter
from excel_bridge.excel.serializer import (
    MAX_EXCEL_COLUMNS,
    MAX_EXCEL_ROWS,
    format_range_address,
    parse_range_address,
)
from excel_bridge.models.common import BridgeError, ErrorCode
from excel_bridge.models.range import RangeFormatting
from excel_bridge.models.workbook import SaveResult


def _validate_rectangular_values(
    values: list[list[Any]],
    max_cells: int,
) -> tuple[int, int]:
    if not values or not values[0]:
        raise BridgeError(
            code=ErrorCode.INVALID_PAYLOAD,
            message="Values must be a non-empty 2D grid.",
        )

    row_count = len(values)
    col_count = len(values[0])
    has_ragged_row = any(len(row) != col_count for row in values)

    if has_ragged_row:
        raise BridgeError(
            code=ErrorCode.INVALID_PAYLOAD,
            message="All rows in values must have the same length.",
        )

    if row_count * col_count > max_cells:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=(
                f"Write payload has {row_count * col_count} cells, "
                f"exceeding the maximum of {max_cells}."
            ),
        )

    return row_count, col_count


def resolve_write_target_address(
    *,
    address: str,
    values: list[list[Any]],
    max_cells: int,
) -> tuple[str, int, int]:
    """Validate values and return (normalized_target_address, row_count, col_count)."""
    row_count, col_count = _validate_rectangular_values(values, max_cells)
    bounds = parse_range_address(address, max_cells)

    if bounds.is_single_cell:
        end_row = bounds.start_row + row_count - 1
        end_col = bounds.start_col + col_count - 1
        exceeds_sheet = end_row > MAX_EXCEL_ROWS or end_col > MAX_EXCEL_COLUMNS

        if exceeds_sheet:
            raise BridgeError(
                code=ErrorCode.INVALID_RANGE,
                message="Write target exceeds Excel worksheet bounds.",
            )

        target_address = format_range_address(
            start_row=bounds.start_row,
            start_col=bounds.start_col,
            end_row=end_row,
            end_col=end_col,
        )
    else:
        shape_matches = bounds.row_count == row_count and bounds.column_count == col_count

        if not shape_matches:
            raise BridgeError(
                code=ErrorCode.INVALID_PAYLOAD,
                message=(
                    f"Range {bounds.normalized_address} expects "
                    f"{bounds.row_count}x{bounds.column_count} values, "
                    f"got {row_count}x{col_count}."
                ),
            )

        target_address = bounds.normalized_address

    return target_address, row_count, col_count


class ExcelWriter:
    """Writes values, formulas, rows, formatting, and explicit saves to Excel."""

    def __init__(
        self,
        session: WorkbookSession,
        formatter: ExcelFormatter | None = None,
    ) -> None:
        self.session = session
        self.formatter = formatter or ExcelFormatter(session)

    def write_range(
        self,
        *,
        sheet: str,
        address: str,
        values: list[list[Any]],
    ) -> dict[str, Any]:
        """Write a 2D block of values into a worksheet range without saving."""
        target_address, row_count, col_count = resolve_write_target_address(
            address=address,
            values=values,
            max_cells=self.session.max_range_cells,
        )
        ws = self.session.get_sheet(sheet)

        try:
            rng = ws.range(target_address)
            is_single_value = row_count == 1 and col_count == 1
            rng.value = values[0][0] if is_single_value else values

            return {
                "sheet": sheet,
                "address": target_address,
                "row_count": row_count,
                "column_count": col_count,
            }
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def set_formula(self, *, sheet: str, address: str, formula: str) -> dict[str, Any]:
        """Write a formula to a target range without saving."""
        if not formula.startswith("="):
            raise BridgeError(
                code=ErrorCode.INVALID_PAYLOAD,
                message="Formula must start with '='.",
            )

        bounds = parse_range_address(address, self.session.max_range_cells)
        ws = self.session.get_sheet(sheet)

        try:
            ws.range(bounds.normalized_address).formula = formula

            return {
                "sheet": sheet,
                "address": bounds.normalized_address,
                "formula": formula,
            }
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def clear_range(self, sheet: str, address: str) -> dict[str, Any]:
        """Clear cell contents in a target range without saving."""
        bounds = parse_range_address(address, self.session.max_range_cells)
        ws = self.session.get_sheet(sheet)

        try:
            ws.range(bounds.normalized_address).clear_contents()

            return {
                "sheet": sheet,
                "address": bounds.normalized_address,
            }
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def insert_rows(self, *, sheet: str, row: int, count: int = 1) -> dict[str, Any]:
        """Insert one or more rows at the specified 1-based row index."""
        end_row = row + count - 1
        is_invalid_row_range = row < 1 or count < 1 or end_row > MAX_EXCEL_ROWS

        if is_invalid_row_range:
            raise BridgeError(
                code=ErrorCode.INVALID_RANGE,
                message=f"Row insertion {row}:{end_row} is outside Excel bounds.",
            )

        ws = self.session.get_sheet(sheet)

        try:
            ws.range(f"{row}:{end_row}").insert(shift="down")

            return {
                "sheet": sheet,
                "row": row,
                "count": count,
            }
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def format_range(
        self,
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> dict[str, Any]:
        """Apply constrained formatting attributes to a target range."""
        normalized_address = self.formatter.apply(
            sheet=sheet,
            address=address,
            formatting=formatting,
        )

        return {
            "sheet": sheet,
            "address": normalized_address,
        }

    def save(self) -> SaveResult:
        """Explicitly save the bound workbook in Excel."""
        try:
            self.session.workbook.save()

            return SaveResult(
                success=True,
                workbook_name=self.session.name,
                saved=self.session.is_saved(),
            )
        except Exception as exc:
            raise classify_excel_exception(exc) from exc
