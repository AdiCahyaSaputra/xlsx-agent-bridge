"""Change feed and watched range registration routes."""

from typing import Annotated

from fastapi import APIRouter, Query

from excel_bridge.api.dependencies import AuthDep, RuntimeDep
from excel_bridge.models.changes import ChangesResponse, WatchedRange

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


@router.get("/changes/watched", response_model=list[WatchedRange])
async def list_watched_ranges(runtime: RuntimeDep, _auth: AuthDep) -> list[WatchedRange]:
    """List ranges currently registered for manual-edit polling."""
    return await runtime.list_watched_ranges()


@router.post("/changes/watched", response_model=WatchedRange)
async def register_watched_range(
    *,
    body: WatchedRange,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> WatchedRange:
    """Register a range for periodic manual-edit polling."""
    return await runtime.register_watched_range(body.sheet, body.address)


@router.delete("/changes/watched", response_model=WatchedRange)
async def unregister_watched_range(
    *,
    body: WatchedRange,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> WatchedRange:
    """Remove a range from periodic manual-edit polling."""
    return await runtime.unregister_watched_range(body.sheet, body.address)
