"""Range read, write, formula, clear, format, and row insertion routes."""

from typing import Annotated

from fastapi import APIRouter, Query

from excel_bridge.api.dependencies import AuthDep, RuntimeDep
from excel_bridge.models.range import (
    ClearRangeRequest,
    FindCellsMatch,
    FormatRangeRequest,
    InsertRowsRequest,
    InsertRowsResponse,
    ReadFormulasResponse,
    ReadRangeResponse,
    SetFormulaRequest,
    UsedRangeResponse,
    WriteRangeRequest,
    WriteRangeResponse,
)

router = APIRouter(tags=["ranges"])


@router.get("/sheets/{sheet}/range/{address}", response_model=ReadRangeResponse)
async def read_range(
    *,
    sheet: str,
    address: str,
    include_formulas: bool = False,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> ReadRangeResponse:
    """Read live values and optionally formulas from a worksheet range."""
    return await runtime.read_range(
        sheet=sheet,
        address=address,
        include_formulas=include_formulas,
    )


@router.put("/sheets/{sheet}/range/{address}", response_model=WriteRangeResponse)
async def write_range(
    *,
    sheet: str,
    address: str,
    body: WriteRangeRequest,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> WriteRangeResponse:
    """Write values to a worksheet range with optimistic concurrency."""
    return await runtime.write_range(
        sheet=sheet,
        address=address,
        values=body.values,
        expected_range_hash=body.expected_range_hash,
    )


@router.get(
    "/sheets/{sheet}/range/{address}/formulas",
    response_model=ReadFormulasResponse,
)
async def read_formulas(
    *,
    sheet: str,
    address: str,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> ReadFormulasResponse:
    """Read formulas from a worksheet range."""
    return await runtime.read_formulas(sheet, address)


@router.put(
    "/sheets/{sheet}/range/{address}/formula",
    response_model=WriteRangeResponse,
)
async def set_formula(
    *,
    sheet: str,
    address: str,
    body: SetFormulaRequest,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> WriteRangeResponse:
    """Set a formula on a worksheet range with optimistic concurrency."""
    return await runtime.set_formula(
        sheet=sheet,
        address=address,
        formula=body.formula,
        expected_range_hash=body.expected_range_hash,
    )


@router.delete("/sheets/{sheet}/range/{address}", response_model=WriteRangeResponse)
async def clear_range(
    *,
    sheet: str,
    address: str,
    body: ClearRangeRequest,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> WriteRangeResponse:
    """Clear cell contents in a worksheet range."""
    return await runtime.clear_range(
        sheet=sheet,
        address=address,
        expected_range_hash=body.expected_range_hash,
    )


@router.put("/sheets/{sheet}/range/{address}/format", response_model=WriteRangeResponse)
async def format_range(
    *,
    sheet: str,
    address: str,
    body: FormatRangeRequest,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> WriteRangeResponse:
    """Apply constrained formatting to a worksheet range."""
    return await runtime.format_range(
        sheet=sheet,
        address=address,
        formatting=body.formatting,
    )


@router.get("/sheets/{sheet}/used-range", response_model=UsedRangeResponse)
async def get_used_range(
    *,
    sheet: str,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> UsedRangeResponse:
    """Return populated range bounds for a worksheet."""
    return await runtime.get_used_range(sheet)


@router.get("/sheets/{sheet}/find", response_model=list[FindCellsMatch])
async def find_cells(
    *,
    sheet: str,
    query: Annotated[str, Query(min_length=1)],
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> list[FindCellsMatch]:
    """Search populated cells in a worksheet for matching text."""
    return await runtime.find_cells(sheet, query)


@router.post("/sheets/{sheet}/rows", response_model=InsertRowsResponse)
async def insert_rows(
    *,
    sheet: str,
    body: InsertRowsRequest,
    runtime: RuntimeDep,
    _auth: AuthDep,
) -> InsertRowsResponse:
    """Insert one or more rows into a worksheet."""
    return await runtime.insert_rows(
        sheet=sheet,
        row=body.row,
        count=body.count,
    )
