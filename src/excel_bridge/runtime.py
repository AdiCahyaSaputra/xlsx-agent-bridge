"""Shared local bridge runtime coordinating Excel, queue, revisions, and polling."""

from pathlib import Path
from typing import Any

from excel_bridge.config import BridgeConfig
from excel_bridge.core.change_detector import ChangeDetector
from excel_bridge.core.operation_queue import OperationQueue
from excel_bridge.core.revision import RevisionManager
from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.core.worker import ExcelWorker
from excel_bridge.excel.adapter import ExcelAdapter
from excel_bridge.models.changes import ChangesResponse
from excel_bridge.models.range import (
    InsertRowsResponse,
    RangeFormatting,
    ReadFormulasResponse,
    ReadRangeResponse,
    WriteRangeResponse,
)
from excel_bridge.models.workbook import (
    SaveResult,
    SelectionInfo,
    SheetInfo,
    WorkbookInfo,
    WorkbookStatus,
)


class BridgeRuntime:
    """Single-process owner of the active Excel session and concurrency pipeline."""

    def __init__(
        self,
        *,
        workbook_path: Path,
        config: BridgeConfig,
        api_token: str,
    ) -> None:
        self.workbook_path = workbook_path
        self.config = config
        self.api_token = api_token
        self.adapter = ExcelAdapter()
        self.worker = ExcelWorker(max_queue_size=config.max_queue_size)
        self.queue = OperationQueue(
            worker=self.worker,
            operation_timeout=config.operation_timeout,
        )
        self.revisions = RevisionManager()
        self.change_detector = ChangeDetector(
            poll_interval=config.poll_interval,
            debounce_ms=config.debounce_ms,
            max_history=config.max_change_history,
        )
        self.session: WorkbookSession | None = None

    async def start(self) -> None:
        """Attach to the target workbook and start worker and polling loops."""
        raise NotImplementedError("Milestone 2: start BridgeRuntime lifecycle.")

    async def stop(self) -> None:
        """Drain queued operations and release bridge handles without closing Excel."""
        raise NotImplementedError("Milestone 6: graceful BridgeRuntime shutdown.")

    async def get_workbook(self) -> WorkbookInfo:
        """Return metadata for the bound workbook."""
        raise NotImplementedError("Milestone 3: wire get_workbook through OperationQueue.")

    async def get_workbook_status(self) -> WorkbookStatus:
        """Return connection state, save status, and current revision."""
        raise NotImplementedError("Milestone 3: wire get_workbook_status through OperationQueue.")

    async def get_sheets(self) -> list[SheetInfo]:
        """List worksheets in the bound workbook."""
        raise NotImplementedError("Milestone 3: wire get_sheets through OperationQueue.")

    async def get_selection(self) -> SelectionInfo:
        """Return the active worksheet selection in Excel."""
        raise NotImplementedError("Milestone 3: wire get_selection through OperationQueue.")

    async def save_workbook(self) -> SaveResult:
        """Explicitly save the bound workbook."""
        raise NotImplementedError("Milestone 3: wire save_workbook through OperationQueue.")

    async def read_range(
        self,
        *,
        sheet: str,
        address: str,
        include_formulas: bool = False,
    ) -> ReadRangeResponse:
        """Read live values, optional formulas, range hash, and revision."""
        raise NotImplementedError("Milestone 3: wire read_range through OperationQueue.")

    async def read_formulas(self, sheet: str, address: str) -> ReadFormulasResponse:
        """Read formulas, range hash, and revision for a range."""
        raise NotImplementedError("Milestone 3: wire read_formulas through OperationQueue.")

    async def write_range(
        self,
        *,
        sheet: str,
        address: str,
        values: list[list[Any]],
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        """Validate expected_range_hash and write values to a range."""
        raise NotImplementedError("Milestone 3: wire write_range through OperationQueue.")

    async def set_formula(
        self,
        *,
        sheet: str,
        address: str,
        formula: str,
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        """Validate expected_range_hash and write a formula to a range."""
        raise NotImplementedError("Milestone 3: wire set_formula through OperationQueue.")

    async def clear_range(
        self,
        *,
        sheet: str,
        address: str,
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        """Validate expected_range_hash and clear contents of a range."""
        raise NotImplementedError("Milestone 3: wire clear_range through OperationQueue.")

    async def format_range(
        self,
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> WriteRangeResponse:
        """Apply constrained formatting to a range."""
        raise NotImplementedError("Milestone 3: wire format_range through OperationQueue.")

    async def insert_rows(
        self,
        *,
        sheet: str,
        row: int,
        count: int = 1,
    ) -> InsertRowsResponse:
        """Insert one or more rows into a worksheet."""
        raise NotImplementedError("Milestone 3: wire insert_rows through OperationQueue.")

    async def get_changes(self, since_revision: int = 0) -> ChangesResponse:
        """Return recorded manual and bridge changes since a revision."""
        raise NotImplementedError("Milestone 5: wire get_changes to ChangeDetector.")
