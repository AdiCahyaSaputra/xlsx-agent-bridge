"""Unit tests verifying HTTP API wiring, auth, error mapping, and MCP tools."""

from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import httpx
import pytest

from excel_bridge.api.app import create_app
from excel_bridge.config import BridgeConfig
from excel_bridge.mcp.client import ExcelBridgeClient
from excel_bridge.mcp.server import create_mcp_server
from excel_bridge.models.changes import ChangeEvent, ChangeSource, ChangesResponse
from excel_bridge.models.common import BridgeError, ConnectionStatus, ErrorCode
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
from excel_bridge.runtime import BridgeRuntime

TEST_TOKEN = "test-local-secret-token"


class StubRuntime(BridgeRuntime):
    """In-memory runtime double used to verify API and MCP boundary wiring."""

    def __init__(self) -> None:
        super().__init__(
            workbook_path=Path("/tmp/accounting.xlsx"),
            config=BridgeConfig(),
            api_token=TEST_TOKEN,
        )
        self.last_call: dict[str, Any] = {}

    async def get_workbook(self) -> WorkbookInfo:
        return WorkbookInfo(
            name="accounting.xlsx",
            path="/tmp/accounting.xlsx",
            active_sheet="General Ledger",
            sheets=["Journal", "General Ledger"],
            saved=True,
        )

    async def get_workbook_status(self) -> WorkbookStatus:
        return WorkbookStatus(
            status=ConnectionStatus.CONNECTED,
            workbook_name="accounting.xlsx",
            saved=True,
            revision=15,
        )

    async def get_sheets(self) -> list[SheetInfo]:
        return [
            SheetInfo(name="Journal", index=0, is_active=False),
            SheetInfo(name="General Ledger", index=1, is_active=True),
        ]

    async def get_selection(self) -> SelectionInfo:
        return SelectionInfo(sheet="General Ledger", address="A1:C3")

    async def save_workbook(self) -> SaveResult:
        return SaveResult(success=True, workbook_name="accounting.xlsx", saved=True)

    async def read_range(
        self,
        *,
        sheet: str,
        address: str,
        include_formulas: bool = False,
    ) -> ReadRangeResponse:
        self.last_call = {
            "op": "read_range",
            "sheet": sheet,
            "address": address,
            "include_formulas": include_formulas,
        }

        return ReadRangeResponse(
            sheet=sheet,
            address=address,
            values=[["Cash", 1000]],
            formulas=[["Cash", "=500+500"]] if include_formulas else None,
            range_hash="sha256:abc",
            revision=15,
        )

    async def read_formulas(self, sheet: str, address: str) -> ReadFormulasResponse:
        return ReadFormulasResponse(
            sheet=sheet,
            address=address,
            formulas=[["=SUM(C2:C3)"]],
            range_hash="sha256:abc",
            revision=15,
        )

    async def write_range(
        self,
        *,
        sheet: str,
        address: str,
        values: list[list[Any]],
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        if expected_range_hash == "sha256:stale":
            raise BridgeError(
                code=ErrorCode.REVISION_CONFLICT,
                message="Range changed since last read.",
            )

        self.last_call = {
            "op": "write_range",
            "sheet": sheet,
            "address": address,
            "values": values,
            "expected_range_hash": expected_range_hash,
        }

        return WriteRangeResponse(
            success=True,
            sheet=sheet,
            address=address,
            revision=16,
            range_hash="sha256:def",
        )

    async def set_formula(
        self,
        *,
        sheet: str,
        address: str,
        formula: str,
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        self.last_call = {
            "op": "set_formula",
            "sheet": sheet,
            "address": address,
            "formula": formula,
            "expected_range_hash": expected_range_hash,
        }

        return WriteRangeResponse(
            success=True,
            sheet=sheet,
            address=address,
            revision=17,
            range_hash="sha256:ghi",
        )

    async def clear_range(
        self,
        *,
        sheet: str,
        address: str,
        expected_range_hash: str,
    ) -> WriteRangeResponse:
        self.last_call = {
            "op": "clear_range",
            "sheet": sheet,
            "address": address,
            "expected_range_hash": expected_range_hash,
        }

        return WriteRangeResponse(
            success=True,
            sheet=sheet,
            address=address,
            revision=18,
            range_hash="sha256:jkl",
        )

    async def format_range(
        self,
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> WriteRangeResponse:
        self.last_call = {
            "op": "format_range",
            "sheet": sheet,
            "address": address,
            "formatting": formatting,
        }

        return WriteRangeResponse(
            success=True,
            sheet=sheet,
            address=address,
            revision=19,
            range_hash="sha256:mno",
        )

    async def insert_rows(
        self,
        *,
        sheet: str,
        row: int,
        count: int = 1,
    ) -> InsertRowsResponse:
        return InsertRowsResponse(
            success=True,
            sheet=sheet,
            row=row,
            count=count,
            revision=20,
        )

    async def get_changes(self, since_revision: int = 0) -> ChangesResponse:
        return ChangesResponse(
            current_revision=17,
            changes=[
                ChangeEvent(
                    revision=17,
                    source=ChangeSource.MANUAL,
                    sheet="Journal",
                    address="B5",
                    timestamp=datetime(2027, 1, 1, 6, 30, tzinfo=UTC),
                )
            ],
        )


@pytest.mark.asyncio
async def test_http_api_auth_and_error_envelopes() -> None:
    runtime = StubRuntime()
    app = create_app(runtime=runtime, api_token=TEST_TOKEN)
    transport = httpx.ASGITransport(app=app)

    async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
        missing_auth = await client.get("/v1/workbook")
        wrong_auth = await client.get(
            "/v1/workbook",
            headers={"Authorization": "Bearer wrong-token"},
        )
        invalid_payload = await client.put(
            "/v1/sheets/Journal/range/A1",
            headers={"Authorization": f"Bearer {TEST_TOKEN}"},
            json={"values": [[1]], "expected_range_hash": "sha256:abc", "extra": True},
        )
        conflict = await client.put(
            "/v1/sheets/Journal/range/A1",
            headers={"Authorization": f"Bearer {TEST_TOKEN}"},
            json={"values": [[1]], "expected_range_hash": "sha256:stale"},
        )

    assert missing_auth.status_code == 401
    assert missing_auth.json()["error"]["code"] == ErrorCode.UNAUTHORIZED

    assert wrong_auth.status_code == 401
    assert wrong_auth.json()["error"]["code"] == ErrorCode.UNAUTHORIZED

    assert invalid_payload.status_code == 422
    assert invalid_payload.json()["error"]["code"] == ErrorCode.INVALID_PAYLOAD

    assert conflict.status_code == 409
    assert conflict.json()["error"]["code"] == ErrorCode.REVISION_CONFLICT


@pytest.mark.asyncio
async def test_mcp_server_registers_all_spec_tools_and_forwards_requests() -> None:
    runtime = StubRuntime()
    app = create_app(runtime=runtime, api_token=TEST_TOKEN)
    transport = httpx.ASGITransport(app=app)
    bridge_client = ExcelBridgeClient(
        base_url="http://testserver/v1",
        api_token=TEST_TOKEN,
        transport=transport,
    )
    server = create_mcp_server(bridge_client)

    tools = await server.list_tools()
    tool_names = {tool.name for tool in tools}
    expected_tools = {
        "excel_get_workbook",
        "excel_get_sheets",
        "excel_get_selection",
        "excel_read_range",
        "excel_write_range",
        "excel_set_formula",
        "excel_clear_range",
        "excel_format_range",
        "excel_get_changes",
        "excel_save",
    }

    assert expected_tools.issubset(tool_names)

    read_result = await server.call_tool(
        "excel_read_range",
        {"sheet": "General Ledger", "address": "A1:B1", "include_formulas": True},
    )
    assert read_result.is_error is False
    assert runtime.last_call == {
        "op": "read_range",
        "sheet": "General Ledger",
        "address": "A1:B1",
        "include_formulas": True,
    }

    clear_result = await server.call_tool(
        "excel_clear_range",
        {
            "sheet": "General Ledger",
            "address": "A1:B1",
            "expected_range_hash": "sha256:abc",
        },
    )
    assert clear_result.is_error is False
    assert runtime.last_call["op"] == "clear_range"

    format_result = await server.call_tool(
        "excel_format_range",
        {
            "sheet": "Journal",
            "address": "A1:D1",
            "formatting": {"bold": True, "fill_color": "#EEEEEE"},
        },
    )
    assert format_result.is_error is False
    assert runtime.last_call["op"] == "format_range"
    assert runtime.last_call["formatting"].bold is True
