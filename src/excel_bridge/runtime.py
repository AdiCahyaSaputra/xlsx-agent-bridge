"""Shared local bridge runtime coordinating Excel, queue, revisions, and polling."""

import asyncio
from contextlib import suppress
from pathlib import Path
from typing import Any
from uuid import uuid4

from excel_bridge.config import BridgeConfig
from excel_bridge.core.change_detector import ChangeDetector
from excel_bridge.core.operation_queue import OperationQueue
from excel_bridge.core.revision import RevisionManager, compute_range_hash
from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.core.worker import ExcelWorker, WorkerState
from excel_bridge.excel.adapter import ExcelAdapter
from excel_bridge.excel.reader import ExcelReader
from excel_bridge.excel.serializer import parse_range_address
from excel_bridge.excel.writer import ExcelWriter, resolve_write_target_address
from excel_bridge.models.changes import ChangesResponse, WatchedRange
from excel_bridge.models.common import BridgeError, ConnectionStatus, DisconnectionReason, ErrorCode
from excel_bridge.models.range import (
    FindCellsMatch,
    InsertRowsResponse,
    RangeFormatting,
    ReadFormulasResponse,
    ReadRangeResponse,
    UsedRangeResponse,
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
        adapter: ExcelAdapter | None = None,
    ) -> None:
        self.workbook_path = workbook_path.expanduser().resolve()
        self.config = config
        self.api_token = api_token
        self.adapter = adapter or ExcelAdapter()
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
        self._reader: ExcelReader | None = None
        self._writer: ExcelWriter | None = None
        self._poll_task: asyncio.Task[None] | None = None

    def _require_components(self) -> tuple[WorkbookSession, ExcelReader, ExcelWriter]:
        is_unattached = self.session is None or self._reader is None or self._writer is None

        if is_unattached:
            raise BridgeError(
                code=ErrorCode.WORKBOOK_NOT_CONNECTED,
                message="Bridge runtime is not connected to an open workbook.",
                reason=DisconnectionReason.WORKBOOK_CLOSED,
            )

        assert self.session is not None
        assert self._reader is not None
        assert self._writer is not None

        return self.session, self._reader, self._writer

    def _attach_on_worker(self) -> WorkbookSession:
        session = self.adapter.create_session(
            workbook_path=self.workbook_path,
            max_range_cells=self.config.max_range_cells,
        )
        reader = ExcelReader(session)
        writer = ExcelWriter(session)

        self.session = session
        self._reader = reader
        self._writer = writer
        self.revisions.set_range_reader(
            lambda sheet, address: reader.read_range(
                sheet=sheet,
                address=address,
                include_formulas=True,
            )
        )
        self.change_detector.set_dependencies(
            hash_reader=self.revisions.get_range_hash,
            revision_advancer=self.revisions.advance_revision,
        )

        return session

    async def _poll_loop(self) -> None:
        while True:
            await asyncio.sleep(self.config.poll_interval)

            if not self.change_detector.has_watched_ranges():
                continue

            if self.worker.state is not WorkerState.RUNNING:
                return

            try:
                await self.queue.execute(operation=self.change_detector.poll)
            except BridgeError:
                continue

    async def start(self) -> None:
        """Start the worker thread, attach to the target workbook, and start polling."""
        self.worker.start()

        try:
            await self.queue.execute(operation=self._attach_on_worker)
        except Exception:
            self.worker.stop(timeout=self.config.operation_timeout)
            raise

        self._poll_task = asyncio.create_task(self._poll_loop(), name="excel-bridge-poller")

    async def stop(self) -> None:
        """Stop polling, drain queued operations, and release handles without closing Excel."""
        if self._poll_task is not None:
            self._poll_task.cancel()

            with suppress(asyncio.CancelledError):
                await self._poll_task

            self._poll_task = None

        if self.worker.state is WorkerState.RUNNING:
            self.worker.stop(timeout=self.config.operation_timeout)

        self.change_detector.set_dependencies(hash_reader=None, revision_advancer=None)
        self.revisions.set_range_reader(None)
        self.session = None
        self._reader = None
        self._writer = None

    async def reconnect(self) -> WorkbookStatus:
        """Re-attach to the target workbook after Excel or workbook disconnection."""
        if self.worker.state is not WorkerState.RUNNING:
            self.worker.start()

        def run_reconnect() -> WorkbookStatus:
            session = self._attach_on_worker()
            watched = self.change_detector.list_watched_ranges()

            for item in watched:
                self.change_detector.register_range(item.sheet, item.address)

            return WorkbookStatus(
                status=ConnectionStatus.CONNECTED,
                workbook_name=session.name,
                saved=session.is_saved(),
                revision=self.revisions.get_revision(),
            )

        return await self.queue.execute(operation=run_reconnect)

    async def get_workbook(self) -> WorkbookInfo:
        """Return metadata for the bound workbook."""
        _, reader, _ = self._require_components()

        return await self.queue.execute(operation=reader.get_workbook)

    async def get_workbook_status(self) -> WorkbookStatus:
        """Return connection state, save status, and current revision."""
        is_stopped_or_unattached = (
            self.session is None or self.worker.state is not WorkerState.RUNNING
        )

        if is_stopped_or_unattached:
            return WorkbookStatus(
                status=ConnectionStatus.DISCONNECTED,
                disconnection_reason=DisconnectionReason.WORKBOOK_CLOSED,
                revision=self.revisions.get_revision(),
            )

        session = self.session

        def inspect_status() -> WorkbookStatus:
            reason = session.check_connection()

            if reason is not None:
                return WorkbookStatus(
                    status=ConnectionStatus.DISCONNECTED,
                    disconnection_reason=reason,
                    revision=self.revisions.get_revision(),
                )

            return WorkbookStatus(
                status=ConnectionStatus.CONNECTED,
                workbook_name=session.name,
                saved=session.is_saved(),
                revision=self.revisions.get_revision(),
            )

        return await self.queue.execute(operation=inspect_status)

    async def get_sheets(self) -> list[SheetInfo]:
        """List worksheets in the bound workbook."""
        _, reader, _ = self._require_components()

        return await self.queue.execute(operation=reader.get_sheets)

    async def get_selection(self) -> SelectionInfo:
        """Return the active worksheet selection in Excel."""
        _, reader, _ = self._require_components()

        return await self.queue.execute(operation=reader.get_selection)

    async def get_used_range(self, sheet: str) -> UsedRangeResponse:
        """Return populated range dimensions for a worksheet."""
        _, reader, _ = self._require_components()

        return await self.queue.execute(operation=lambda: reader.get_used_range(sheet))

    async def find_cells(self, sheet: str, query: str) -> list[FindCellsMatch]:
        """Search populated worksheet cells for matching text."""
        _, reader, _ = self._require_components()

        return await self.queue.execute(operation=lambda: reader.find_cells(sheet, query))

    async def save_workbook(self) -> SaveResult:
        """Explicitly save the bound workbook."""
        _, _, writer = self._require_components()

        return await self.queue.execute(operation=writer.save)

    async def read_range(
        self,
        *,
        sheet: str,
        address: str,
        include_formulas: bool = False,
    ) -> ReadRangeResponse:
        """Read live values, optional formulas, range hash, and revision."""
        _, reader, _ = self._require_components()

        def run_read() -> ReadRangeResponse:
            raw = reader.read_range(
                sheet=sheet,
                address=address,
                include_formulas=True,
            )
            range_hash = compute_range_hash(
                values=raw["values"],
                formulas=raw["formulas"],
            )

            return ReadRangeResponse(
                sheet=raw["sheet"],
                address=raw["address"],
                values=raw["values"],
                formulas=raw["formulas"] if include_formulas else None,
                range_hash=range_hash,
                revision=self.revisions.get_revision(),
            )

        return await self.queue.execute(operation=run_read)

    async def read_formulas(self, sheet: str, address: str) -> ReadFormulasResponse:
        """Read formulas, range hash, and revision for a range."""
        _, reader, _ = self._require_components()

        def run_read() -> ReadFormulasResponse:
            raw = reader.read_range(
                sheet=sheet,
                address=address,
                include_formulas=True,
            )
            range_hash = compute_range_hash(
                values=raw["values"],
                formulas=raw["formulas"],
            )

            return ReadFormulasResponse(
                sheet=raw["sheet"],
                address=raw["address"],
                formulas=raw["formulas"],
                range_hash=range_hash,
                revision=self.revisions.get_revision(),
            )

        return await self.queue.execute(operation=run_read)

    async def write_range(
        self,
        *,
        sheet: str,
        address: str,
        values: list[list[Any]],
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        """Validate expected_range_hash and write values to a range."""
        session, reader, writer = self._require_components()
        operation_id = uuid4().hex

        def run_write() -> WriteRangeResponse:
            target_address, _, _ = resolve_write_target_address(
                address=address,
                values=values,
                max_cells=session.max_range_cells,
            )
            before = reader.read_range(
                sheet=sheet,
                address=target_address,
                include_formulas=True,
            )
            actual_hash = compute_range_hash(
                values=before["values"],
                formulas=before["formulas"],
            )
            self.revisions.assert_write_hash(
                expected_hash=expected_range_hash,
                actual_hash=actual_hash,
                sheet=sheet,
                address=target_address,
            )

            writer.write_range(sheet=sheet, address=target_address, values=values)
            after = reader.read_range(
                sheet=sheet,
                address=target_address,
                include_formulas=True,
            )
            new_hash = compute_range_hash(
                values=after["values"],
                formulas=after["formulas"],
            )
            revision = self.revisions.record_change(
                operation_id=operation_id,
                sheet=sheet,
                address=target_address,
            )
            self.change_detector.record_bridge_change(
                revision=revision,
                sheet=sheet,
                address=target_address,
            )

            return WriteRangeResponse(
                success=True,
                sheet=sheet,
                address=target_address,
                revision=revision,
                range_hash=new_hash,
            )

        return await self.queue.execute(operation=run_write, operation_id=operation_id)

    async def set_formula(
        self,
        *,
        sheet: str,
        address: str,
        formula: str,
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        """Validate expected_range_hash and write a formula to a range."""
        session, reader, writer = self._require_components()
        operation_id = uuid4().hex

        def run_set_formula() -> WriteRangeResponse:
            bounds = parse_range_address(address, session.max_range_cells)
            target_address = bounds.normalized_address
            before = reader.read_range(
                sheet=sheet,
                address=target_address,
                include_formulas=True,
            )
            actual_hash = compute_range_hash(
                values=before["values"],
                formulas=before["formulas"],
            )
            self.revisions.assert_write_hash(
                expected_hash=expected_range_hash,
                actual_hash=actual_hash,
                sheet=sheet,
                address=target_address,
            )

            writer.set_formula(sheet=sheet, address=target_address, formula=formula)
            after = reader.read_range(
                sheet=sheet,
                address=target_address,
                include_formulas=True,
            )
            new_hash = compute_range_hash(
                values=after["values"],
                formulas=after["formulas"],
            )
            revision = self.revisions.record_change(
                operation_id=operation_id,
                sheet=sheet,
                address=target_address,
            )
            self.change_detector.record_bridge_change(
                revision=revision,
                sheet=sheet,
                address=target_address,
            )

            return WriteRangeResponse(
                success=True,
                sheet=sheet,
                address=target_address,
                revision=revision,
                range_hash=new_hash,
            )

        return await self.queue.execute(operation=run_set_formula, operation_id=operation_id)

    async def clear_range(
        self,
        *,
        sheet: str,
        address: str,
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        """Validate expected_range_hash and clear contents of a range."""
        session, reader, writer = self._require_components()
        operation_id = uuid4().hex

        def run_clear() -> WriteRangeResponse:
            bounds = parse_range_address(address, session.max_range_cells)
            target_address = bounds.normalized_address
            before = reader.read_range(
                sheet=sheet,
                address=target_address,
                include_formulas=True,
            )
            actual_hash = compute_range_hash(
                values=before["values"],
                formulas=before["formulas"],
            )
            self.revisions.assert_write_hash(
                expected_hash=expected_range_hash,
                actual_hash=actual_hash,
                sheet=sheet,
                address=target_address,
            )

            writer.clear_range(sheet, target_address)
            after = reader.read_range(
                sheet=sheet,
                address=target_address,
                include_formulas=True,
            )
            new_hash = compute_range_hash(
                values=after["values"],
                formulas=after["formulas"],
            )
            revision = self.revisions.record_change(
                operation_id=operation_id,
                sheet=sheet,
                address=target_address,
            )
            self.change_detector.record_bridge_change(
                revision=revision,
                sheet=sheet,
                address=target_address,
            )

            return WriteRangeResponse(
                success=True,
                sheet=sheet,
                address=target_address,
                revision=revision,
                range_hash=new_hash,
            )

        return await self.queue.execute(operation=run_clear, operation_id=operation_id)

    async def format_range(
        self,
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> WriteRangeResponse:
        """Apply constrained formatting to a range."""
        _, reader, writer = self._require_components()
        operation_id = uuid4().hex

        def run_format() -> WriteRangeResponse:
            formatted = writer.format_range(
                sheet=sheet,
                address=address,
                formatting=formatting,
            )
            target_address = formatted["address"]
            after = reader.read_range(
                sheet=sheet,
                address=target_address,
                include_formulas=True,
            )
            current_hash = compute_range_hash(
                values=after["values"],
                formulas=after["formulas"],
            )
            revision = self.revisions.record_change(
                operation_id=operation_id,
                sheet=sheet,
                address=target_address,
            )
            self.change_detector.record_bridge_change(
                revision=revision,
                sheet=sheet,
                address=target_address,
            )

            return WriteRangeResponse(
                success=True,
                sheet=sheet,
                address=target_address,
                revision=revision,
                range_hash=current_hash,
            )

        return await self.queue.execute(operation=run_format, operation_id=operation_id)

    async def insert_rows(
        self,
        *,
        sheet: str,
        row: int,
        count: int = 1,
    ) -> InsertRowsResponse:
        """Insert one or more rows into a worksheet."""
        _, _, writer = self._require_components()
        operation_id = uuid4().hex

        def run_insert() -> InsertRowsResponse:
            writer.insert_rows(sheet=sheet, row=row, count=count)
            row_address = f"{row}:{row + count - 1}"
            revision = self.revisions.record_change(
                operation_id=operation_id,
                sheet=sheet,
                address=row_address,
            )
            self.change_detector.record_bridge_change(
                revision=revision,
                sheet=sheet,
                address=row_address,
            )

            return InsertRowsResponse(
                success=True,
                sheet=sheet,
                row=row,
                count=count,
                revision=revision,
            )

        return await self.queue.execute(operation=run_insert, operation_id=operation_id)

    async def register_watched_range(self, sheet: str, address: str) -> WatchedRange:
        """Register a range for periodic manual-edit polling."""
        session, _, _ = self._require_components()

        def run_register() -> WatchedRange:
            parse_range_address(address, session.max_range_cells)
            session.get_sheet(sheet)

            return self.change_detector.register_range(sheet, address)

        return await self.queue.execute(operation=run_register)

    async def unregister_watched_range(self, sheet: str, address: str) -> WatchedRange:
        """Remove a range from periodic manual-edit polling."""
        return self.change_detector.unregister_range(sheet, address)

    async def list_watched_ranges(self) -> list[WatchedRange]:
        """List all ranges currently monitored for manual edits."""
        return self.change_detector.list_watched_ranges()

    async def get_changes(self, since_revision: int = 0) -> ChangesResponse:
        """Return recorded manual and bridge changes since a revision."""
        return ChangesResponse(
            current_revision=self.revisions.get_revision(),
            changes=self.change_detector.get_changes(since_revision),
        )
