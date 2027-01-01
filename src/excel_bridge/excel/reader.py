"""Live Excel read operations executed inside the dedicated worker."""

from typing import Any

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.excel.adapter import classify_excel_exception
from excel_bridge.excel.serializer import (
    format_cell_address,
    normalize_grid,
    parse_range_address,
    serialize_formula_grid,
    serialize_range_values,
)
from excel_bridge.models.common import BridgeError, ErrorCode, ExcelErrorCode
from excel_bridge.models.range import CellGrid, FindCellsMatch, UsedRangeResponse
from excel_bridge.models.workbook import SelectionInfo, SheetInfo, WorkbookInfo

_EXCEL_ERROR_TOKENS = frozenset(code.value for code in ExcelErrorCode)


def _merge_macos_error_tokens(
    *,
    rng: Any,
    grid: list[list[Any]],
    row_count: int,
    column_count: int,
) -> list[list[Any]]:
    """Restore Excel error strings on macOS without triggering xlwings err_to_str bugs."""
    api = getattr(rng, "api", None)
    string_value_attr = getattr(api, "string_value", None)
    string_value_getter = getattr(string_value_attr, "get", None)

    if not callable(string_value_getter):
        return grid

    try:
        raw_strings = string_value_getter()
        string_grid = normalize_grid(
            raw=raw_strings,
            row_count=row_count,
            column_count=column_count,
        )
    except Exception:
        return grid

    merged: list[list[Any]] = []

    for row_index, row in enumerate(grid):
        merged_row: list[Any] = []

        for col_index, cell in enumerate(row):
            string_cell = string_grid[row_index][col_index]
            is_macos_error_cell = (
                isinstance(string_cell, str)
                and string_cell in _EXCEL_ERROR_TOKENS
                and (cell is None or cell == "" or not isinstance(cell, (int, float, bool)))
            )

            if is_macos_error_cell:
                merged_row.append(string_cell)
            else:
                merged_row.append(cell)

        merged.append(merged_row)

    return merged


def _read_range_values(
    *,
    rng: Any,
    row_count: int,
    column_count: int,
) -> CellGrid:
    options_fn = getattr(rng, "options", None)
    raw_values = options_fn(ndim=2).value if callable(options_fn) else rng.value

    normalized = normalize_grid(
        raw=raw_values,
        row_count=row_count,
        column_count=column_count,
    )
    merged = _merge_macos_error_tokens(
        rng=rng,
        grid=normalized,
        row_count=row_count,
        column_count=column_count,
    )

    return serialize_range_values(merged)


def _format_xlwings_address(rng: Any) -> str:
    get_address = getattr(rng, "get_address", None)

    if callable(get_address):
        return str(get_address(row_absolute=False, column_absolute=False))

    return str(rng.address).replace("$", "")


class ExcelReader:
    """Reads live workbook metadata, selections, values, and formulas."""

    def __init__(self, session: WorkbookSession) -> None:
        self.session = session

    def get_workbook(self) -> WorkbookInfo:
        """Read metadata for the bound workbook."""
        try:
            return WorkbookInfo(
                name=self.session.name,
                path=str(self.session.workbook_path),
                active_sheet=self.session.active_sheet,
                sheets=self.session.sheets,
                saved=self.session.is_saved(),
            )
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def get_sheets(self) -> list[SheetInfo]:
        """List worksheets in the bound workbook."""
        try:
            active_name = self.session.active_sheet

            return [
                SheetInfo(
                    name=sheet_name,
                    index=index,
                    is_active=sheet_name == active_name,
                )
                for index, sheet_name in enumerate(self.session.sheets)
            ]
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def get_selection(self) -> SelectionInfo:
        """Read the user's currently selected worksheet and range address."""
        try:
            selection = self.session.workbook.selection
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

        if selection is None:
            raise BridgeError(
                code=ErrorCode.INVALID_RANGE,
                message="Current Excel selection is not a cell range.",
            )

        try:
            selection_sheet = selection.sheet
            selection_book = getattr(selection_sheet, "book", None)
            is_other_workbook = (
                selection_book is not None and str(selection_book.name) != self.session.name
            )

            if is_other_workbook:
                raise BridgeError(
                    code=ErrorCode.INVALID_RANGE,
                    message="Active Excel selection belongs to a different workbook.",
                )

            return SelectionInfo(
                sheet=str(selection_sheet.name),
                address=_format_xlwings_address(selection),
            )
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def get_used_range(self, sheet: str) -> UsedRangeResponse:
        """Read the populated range bounds for a worksheet."""
        ws = self.session.get_sheet(sheet)

        try:
            used_range = ws.used_range
            address = _format_xlwings_address(used_range)
            bounds = parse_range_address(address, max_cells=1_048_576 * 16_384)

            if bounds.is_single_cell:
                single_value = used_range.value
                single_formula = used_range.formula
                is_empty_sheet = single_value is None and (
                    single_formula is None or single_formula == ""
                )

                if is_empty_sheet:
                    return UsedRangeResponse(
                        sheet=sheet,
                        address=None,
                        row_count=0,
                        column_count=0,
                    )

            return UsedRangeResponse(
                sheet=sheet,
                address=bounds.normalized_address,
                row_count=bounds.row_count,
                column_count=bounds.column_count,
            )
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def read_range(
        self,
        *,
        sheet: str,
        address: str,
        include_formulas: bool = False,
    ) -> dict[str, Any]:
        """Read live values and optionally formulas for a rectangular range."""
        bounds = parse_range_address(address, self.session.max_range_cells)
        ws = self.session.get_sheet(sheet)

        try:
            rng = ws.range(bounds.normalized_address)
            values = _read_range_values(
                rng=rng,
                row_count=bounds.row_count,
                column_count=bounds.column_count,
            )
            formulas: list[list[str | None]] | None = None

            if include_formulas:
                formulas = serialize_formula_grid(
                    raw_formulas=rng.formula,
                    row_count=bounds.row_count,
                    column_count=bounds.column_count,
                )

            return {
                "sheet": sheet,
                "address": bounds.normalized_address,
                "values": values,
                "formulas": formulas,
            }
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

    def find_cells(self, sheet: str, query: str) -> list[FindCellsMatch]:
        """Search populated cells in a worksheet for case-insensitive matches."""
        if not query:
            raise BridgeError(
                code=ErrorCode.INVALID_PAYLOAD,
                message="Search query must not be empty.",
            )

        used = self.get_used_range(sheet)

        if used.address is None:
            return []

        bounds = parse_range_address(used.address, self.session.max_range_cells)
        range_data = self.read_range(
            sheet=sheet,
            address=bounds.normalized_address,
            include_formulas=False,
        )
        needle = query.lower()
        matches: list[FindCellsMatch] = []

        for row_offset, row in enumerate(range_data["values"]):
            for col_offset, value in enumerate(row):
                if value is None:
                    continue

                text = value.code.value if hasattr(value, "code") else str(value)

                if needle in text.lower():
                    cell_address = format_cell_address(
                        bounds.start_row + row_offset,
                        bounds.start_col + col_offset,
                    )
                    matches.append(
                        FindCellsMatch(
                            sheet=sheet,
                            address=cell_address,
                            value=value,
                        )
                    )

        return matches
