"""Change feed polling route."""

from typing import Annotated

from fastapi import APIRouter, Query

from excel_bridge.api.dependencies import AuthDep, RuntimeDep
from excel_bridge.models.changes import ChangesResponse

router = APIRouter(tags=["changes"])


@router.get("/changes", response_model=ChangesResponse)
async def get_changes(
    *,
    since_revision: Annotated[int, Query(ge=0)] = 0,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> ChangesResponse:
    """Return detected manual and bridge changes since a revision."""
    return await runtime.get_changes(since_revision)
