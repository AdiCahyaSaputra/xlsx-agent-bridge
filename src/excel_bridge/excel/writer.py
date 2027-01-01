"""Live Excel write and save operations executed inside the dedicated worker."""

from typing import Any

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.models.range import RangeFormatting
from excel_bridge.models.workbook import SaveResult


class ExcelWriter:
    """Writes values, formulas, rows, formatting, and explicit saves to Excel."""

    def __init__(self, session: WorkbookSession) -> None:
        self.session = session

    def write_range(
        self,
        *,
        sheet: str,
        address: str,
        values: list[list[Any]],
    ) -> dict[str, Any]:
        """Write a 2D block of values into a worksheet range."""
        raise NotImplementedError("Milestone 1: write values to Excel range.")

    def set_formula(self, *, sheet: str, address: str, formula: str) -> dict[str, Any]:
        """Write a formula to a target range."""
        raise NotImplementedError("Milestone 1: set Excel formula.")

    def clear_range(self, sheet: str, address: str) -> dict[str, Any]:
        """Clear cell contents in a target range."""
        raise NotImplementedError("Milestone 1: clear Excel range.")

    def insert_rows(self, *, sheet: str, row: int, count: int = 1) -> dict[str, Any]:
        """Insert one or more rows at the specified 1-based row index."""
        raise NotImplementedError("Milestone 1: insert worksheet rows.")

    def format_range(
        self,
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> dict[str, Any]:
        """Apply constrained formatting attributes to a target range."""
        raise NotImplementedError("Milestone 1: format Excel range.")

    def save(self) -> SaveResult:
        """Save the bound workbook in Excel."""
        raise NotImplementedError("Milestone 1: save Excel workbook.")
