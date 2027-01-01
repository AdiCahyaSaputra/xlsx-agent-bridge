"""Worksheet listing route."""

from fastapi import APIRouter

from excel_bridge.api.dependencies import AuthDep, RuntimeDep
from excel_bridge.models.workbook import SheetInfo

router = APIRouter(tags=["sheets"])


@router.get("/sheets", response_model=list[SheetInfo])
async def get_sheets(runtime: RuntimeDep, _auth: AuthDep) -> list[SheetInfo]:
    """List worksheets in the connected workbook."""
    return await runtime.get_sheets()
