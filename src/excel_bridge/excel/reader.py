"""Live Excel read operations executed inside the dedicated worker."""

from typing import Any

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.models.range import FindCellsMatch, UsedRangeResponse
from excel_bridge.models.workbook import SelectionInfo, SheetInfo, WorkbookInfo


class ExcelReader:
    """Reads live workbook metadata, selections, values, and formulas."""

    def __init__(self, session: WorkbookSession) -> None:
        self.session = session

    def get_workbook(self) -> WorkbookInfo:
        """Read metadata for the bound workbook."""
        raise NotImplementedError("Milestone 1: read active workbook metadata.")

    def get_sheets(self) -> list[SheetInfo]:
        """List worksheets in the bound workbook."""
        raise NotImplementedError("Milestone 1: list worksheets.")

    def get_selection(self) -> SelectionInfo:
        """Read the user's currently selected worksheet and range address."""
        raise NotImplementedError("Milestone 1: read active Excel selection.")

    def get_used_range(self, sheet: str) -> UsedRangeResponse:
        """Read the populated range bounds for a worksheet."""
        raise NotImplementedError("Milestone 1: read worksheet used range.")

    def read_range(
        self,
        *,
        sheet: str,
        address: str,
        include_formulas: bool = False,
    ) -> dict[str, Any]:
        """Read live values and optionally formulas for a rectangular range."""
        raise NotImplementedError("Milestone 1: read Excel range.")

    def find_cells(self, sheet: str, query: str) -> list[FindCellsMatch]:
        """Search populated cells in a worksheet for matching text."""
        raise NotImplementedError("Milestone 1: search cells in worksheet.")
