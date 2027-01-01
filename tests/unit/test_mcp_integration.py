"""Integration tests verifying multiple MCP agents sharing one BridgeRuntime."""

import asyncio
import json
from pathlib import Path
from types import SimpleNamespace

import httpx
import pytest
from mcp.server.mcpserver.exceptions import ToolError

from excel_bridge.api.app import create_app
from excel_bridge.config import (
    ENV_BRIDGE_AGENT,
    ENV_BRIDGE_STATE_DIR,
    ENV_BRIDGE_TOKEN,
    BridgeConfig,
)
from excel_bridge.excel.adapter import ExcelAdapter
from excel_bridge.mcp.client import BridgeApiError, ExcelBridgeClient
from excel_bridge.mcp.server import create_mcp_server
from excel_bridge.runtime import BridgeRuntime
from tests.unit.fake_excel import FakeWorkbook

API_TOKEN = "milestone4-mcp-token"


def _parse_tool_json(result: object) -> dict:
    content = result.content
    return json.loads(content[0].text)


@pytest.mark.asyncio
async def test_two_mcp_agents_collaborate_on_shared_runtime_and_detect_conflicts(
    tmp_path: Path,
) -> None:
    workbook_path = tmp_path / "accounting.xlsx"
    workbook_path.write_bytes(b"")

    book = FakeWorkbook(name="accounting.xlsx", fullname=str(workbook_path))
    fake_app = SimpleNamespace(books=[book])
    runtime = BridgeRuntime(
        workbook_path=workbook_path,
        config=BridgeConfig(),
        api_token=API_TOKEN,
        adapter=ExcelAdapter(apps_provider=lambda: [fake_app]),
    )
    await runtime.start()

    app = create_app(runtime=runtime, api_token=API_TOKEN)
    transport = httpx.ASGITransport(app=app)

    codex_server = create_mcp_server(
        ExcelBridgeClient(
            base_url="http://testserver/v1",
            api_token=API_TOKEN,
            agent_name="codex",
            transport=transport,
        )
    )
    claude_server = create_mcp_server(
        ExcelBridgeClient(
            base_url="http://testserver/v1",
            api_token=API_TOKEN,
            agent_name="claude",
            transport=transport,
        )
    )

    try:
        read_a1 = _parse_tool_json(
            await codex_server.call_tool(
                "excel_read_range",
                {"sheet": "Journal", "address": "A1:B1", "include_formulas": True},
            )
        )
        read_z10 = _parse_tool_json(
            await claude_server.call_tool(
                "excel_read_range",
                {"sheet": "Journal", "address": "Z10", "include_formulas": False},
            )
        )

        res_codex, res_claude = await asyncio.gather(
            codex_server.call_tool(
                "excel_write_range",
                {
                    "sheet": "Journal",
                    "address": "A1:B1",
                    "values": [["Cash", 1000]],
                    "expected_range_hash": read_a1["range_hash"],
                },
            ),
            claude_server.call_tool(
                "excel_write_range",
                {
                    "sheet": "Journal",
                    "address": "Z10",
                    "values": [["Note"]],
                    "expected_range_hash": read_z10["range_hash"],
                },
            ),
        )
        assert res_codex.is_error is False
        assert res_claude.is_error is False

        with pytest.raises(ToolError) as stale_err:
            await claude_server.call_tool(
                "excel_write_range",
                {
                    "sheet": "Journal",
                    "address": "A1:B1",
                    "values": [["Overwrite", 9999]],
                    "expected_range_hash": read_a1["range_hash"],
                },
            )
        assert "REVISION_CONFLICT" in str(stale_err.value)

        found = _parse_tool_json(
            await codex_server.call_tool(
                "excel_find_cells",
                {"sheet": "Journal", "query": "cash"},
            )
        )
        assert found["address"] == "A1" if isinstance(found, dict) else found[0]["address"] == "A1"

        saved = _parse_tool_json(await claude_server.call_tool("excel_save", {}))
        assert saved["saved"] is True
        assert book.save_count == 1
    finally:
        await runtime.stop()


def test_mcp_client_reads_stored_token_when_env_token_is_unset(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    token_path = tmp_path / "token"
    token_path.write_text("stored-file-token\n", encoding="utf-8")
    monkeypatch.delenv(ENV_BRIDGE_TOKEN, raising=False)
    monkeypatch.setenv(ENV_BRIDGE_STATE_DIR, str(tmp_path))
    monkeypatch.setenv(ENV_BRIDGE_AGENT, "codex")

    client = ExcelBridgeClient.from_env()

    assert client.api_token == "stored-file-token"
    assert client.agent_name == "codex"


@pytest.mark.asyncio
async def test_mcp_client_reports_actionable_error_when_bridge_unreachable() -> None:
    def failing_handler(request: httpx.Request) -> httpx.Response:
        raise httpx.ConnectError("Connection refused", request=request)

    client = ExcelBridgeClient(
        base_url="http://127.0.0.1:8765/v1",
        api_token=API_TOKEN,
        transport=httpx.MockTransport(failing_handler),
    )

    with pytest.raises(BridgeApiError) as exc_info:
        await client.get_workbook()

    assert exc_info.value.code == "BRIDGE_UNREACHABLE"
    assert "excel-bridge start" in str(exc_info.value)
