"""Workbook metadata, selection, and save schemas."""

from pydantic import BaseModel

from excel_bridge.models.common import ConnectionStatus, DisconnectionReason


class WorkbookInfo(BaseModel):
    """Metadata for the currently connected workbook."""

    name: str
    path: str
    active_sheet: str
    sheets: list[str]
    saved: bool


class WorkbookStatus(BaseModel):
    """Live connection and save status of the bound workbook."""

    status: ConnectionStatus
    workbook_name: str | None = None
    saved: bool | None = None
    disconnection_reason: DisconnectionReason | None = None
    revision: int


class SheetInfo(BaseModel):
    """Metadata for a single worksheet."""

    name: str
    index: int
    is_active: bool = False


class SelectionInfo(BaseModel):
    """Currently selected range in Microsoft Excel."""

    sheet: str
    address: str


class SaveResult(BaseModel):
    """Outcome of an explicit workbook save request."""

    success: bool
    workbook_name: str
    saved: bool
