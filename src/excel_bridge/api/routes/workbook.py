"""Workbook metadata, status, selection, and save routes."""

from fastapi import APIRouter

from excel_bridge.api.dependencies import AuthDep, RuntimeDep
from excel_bridge.models.workbook import SaveResult, SelectionInfo, WorkbookInfo, WorkbookStatus

router = APIRouter(tags=["workbook"])


@router.get("/workbook", response_model=WorkbookInfo)
async def get_workbook(runtime: RuntimeDep, _auth: AuthDep) -> WorkbookInfo:
    """Return metadata for the connected workbook."""
    return await runtime.get_workbook()


@router.get("/workbook/status", response_model=WorkbookStatus)
async def get_workbook_status(runtime: RuntimeDep, _auth: AuthDep) -> WorkbookStatus:
    """Return live connection and save status."""
    return await runtime.get_workbook_status()


@router.post("/workbook/reconnect", response_model=WorkbookStatus)
async def reconnect_workbook(runtime: RuntimeDep, _auth: AuthDep) -> WorkbookStatus:
    """Re-attach to the bound workbook after disconnection."""
    return await runtime.reconnect()


@router.get("/selection", response_model=SelectionInfo)
async def get_selection(runtime: RuntimeDep, _auth: AuthDep) -> SelectionInfo:
    """Return the active worksheet selection."""
    return await runtime.get_selection()


@router.post("/save", response_model=SaveResult)
async def save_workbook(runtime: RuntimeDep, _auth: AuthDep) -> SaveResult:
    """Save the connected workbook in Excel."""
    return await runtime.save_workbook()
