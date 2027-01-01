"""Constrained Excel range formatting helper."""

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.models.range import RangeFormatting


class ExcelFormatter:
    """Applies validated RangeFormatting rules to an xlwings range."""

    def __init__(self, session: WorkbookSession) -> None:
        self.session = session

    def apply(
        self,
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> None:
        """Apply constrained formatting fields to a worksheet range."""
        raise NotImplementedError("Milestone 1: apply RangeFormatting to Excel range.")
