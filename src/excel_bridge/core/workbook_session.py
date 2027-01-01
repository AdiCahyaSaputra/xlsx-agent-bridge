"""Session state binding the bridge to a single open Excel workbook."""

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from excel_bridge.models.common import BridgeError, DisconnectionReason, ErrorCode


@dataclass(kw_only=True)
class WorkbookSession:
    """Single active Excel workbook attached to the bridge runtime."""

    workbook: Any
    workbook_path: Path
    session_id: str
    max_range_cells: int = 10_000

    @property
    def name(self) -> str:
        return str(self.workbook.name)

    @property
    def sheets(self) -> list[str]:
        return [str(sheet.name) for sheet in self.workbook.sheets]

    @property
    def active_sheet(self) -> str:
        return str(self.workbook.sheets.active.name)

    def get_sheet(self, sheet: str) -> Any:
        """Return the worksheet matching sheet by exact name."""
        from excel_bridge.excel.adapter import classify_excel_exception

        try:
            for candidate in self.workbook.sheets:
                if str(candidate.name) == sheet:
                    return candidate
        except Exception as exc:
            raise classify_excel_exception(exc) from exc

        raise BridgeError(
            code=ErrorCode.SHEET_NOT_FOUND,
            message=f"Worksheet not found: {sheet}",
        )

    def is_saved(self) -> bool:
        """Return whether the bound workbook has no unsaved changes."""
        api = getattr(self.workbook, "api", None)
        saved_attr = getattr(api, "saved", None)

        if saved_attr is not None:
            saved_getter = getattr(saved_attr, "get", None)
            if callable(saved_getter):
                return bool(saved_getter())

            return bool(saved_attr)

        if hasattr(self.workbook, "saved"):
            return bool(self.workbook.saved)

        raise BridgeError(
            code=ErrorCode.EXCEL_UNAVAILABLE,
            message="Unable to inspect saved status on bound workbook.",
            reason=DisconnectionReason.WORKBOOK_INACCESSIBLE,
        )

    def check_connection(self) -> DisconnectionReason | None:
        """Return None when connected, or the specific disconnection reason."""
        from excel_bridge.excel.adapter import classify_excel_exception, resolve_book_path

        try:
            _ = self.workbook.name
            _ = len(self.workbook.sheets)
            resolved_path = resolve_book_path(self.workbook)
        except Exception as exc:
            bridge_error = classify_excel_exception(exc)
            return bridge_error.reason or DisconnectionReason.WORKBOOK_INACCESSIBLE

        has_wrong_workbook = (
            resolved_path is not None and resolved_path != self.workbook_path.resolve()
        )

        if has_wrong_workbook:
            return DisconnectionReason.WORKBOOK_CLOSED

        return None
