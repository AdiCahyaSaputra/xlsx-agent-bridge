"""Live Microsoft Excel integration tests for Milestones 1 through 6."""

import asyncio
import json
from pathlib import Path

import httpx
import pytest
import xlwings as xw
from mcp.server.mcpserver.exceptions import ToolError

from excel_bridge.api.app import create_app
from excel_bridge.config import BridgeConfig
from excel_bridge.core.lifecycle import AuditLogger
from excel_bridge.excel.adapter import ExcelAdapter
from excel_bridge.excel.reader import ExcelReader
from excel_bridge.excel.writer import ExcelWriter
from excel_bridge.mcp.client import ExcelBridgeClient
from excel_bridge.mcp.server import create_mcp_server
from excel_bridge.models.changes import ChangeSource
from excel_bridge.models.common import (
    BridgeError,
    ConnectionStatus,
    DisconnectionReason,
    ErrorCode,
    ExcelCellError,
    ExcelErrorCode,
)
from excel_bridge.models.range import HorizontalAlignment, RangeFormatting, VerticalAlignment
from excel_bridge.runtime import BridgeRuntime


def _parse_mcp_json(result: object) -> dict:
    content = result.content
    return json.loads(content[0].text)


@pytest.mark.integration
def test_milestone1_live_excel_read_write_formula_format_rows_and_save(tmp_path: Path) -> None:
    """Verify full Milestone 1 controller behavior against a live macOS Excel workbook."""
    workbook_path = tmp_path / "disposable_accounting.xlsx"
    unopened_path = tmp_path / "not_open.xlsx"
    unopened_path.write_bytes(b"")

    app = xw.App(visible=True, add_book=False)
    book = None

    try:
        book = app.books.add()
        book.save(str(workbook_path))

        adapter = ExcelAdapter()
        session = adapter.create_session(workbook_path=workbook_path)
        reader = ExcelReader(session)
        writer = ExcelWriter(session)

        with pytest.raises(BridgeError) as unopened_err:
            adapter.connect(unopened_path)
        assert unopened_err.value.code is ErrorCode.WORKBOOK_NOT_CONNECTED
        assert unopened_err.value.reason is DisconnectionReason.WORKBOOK_CLOSED

        sheet_name = session.active_sheet
        assert reader.get_used_range(sheet_name).address is None

        writer.write_range(
            sheet=sheet_name,
            address="A1",
            values=[
                ["Date", "Account", "Debit"],
                ["2027-01-01", "Cash", 1_000_000],
                ["2027-01-01", "Capital", 1_000_000],
            ],
        )
        assert session.is_saved() is False

        writer.set_formula(sheet=sheet_name, address="C4", formula="=SUM(C2:C3)")
        writer.set_formula(sheet=sheet_name, address="D2", formula="=1/0")

        read_result = reader.read_range(
            sheet=sheet_name,
            address="A1:D4",
            include_formulas=True,
        )
        assert read_result["values"][0][:3] == ["Date", "Account", "Debit"]
        assert read_result["values"][1][1] == "Cash"
        assert read_result["values"][1][2] == 1_000_000.0
        assert read_result["values"][1][3] == ExcelCellError(code=ExcelErrorCode.DIV_ZERO)
        assert read_result["values"][3][2] == 2_000_000.0
        assert read_result["formulas"][3][2] == "=SUM(C2:C3)"

        workbook_info = reader.get_workbook()
        assert workbook_info.name == workbook_path.name
        assert workbook_info.saved is False

        sheets = reader.get_sheets()
        assert any(s.name == sheet_name and s.is_active for s in sheets)

        selection = reader.get_selection()
        assert selection.sheet == sheet_name

        writer.format_range(
            sheet=sheet_name,
            address="A1:C1",
            formatting=RangeFormatting(
                bold=True,
                fill_color="#EEEEEE",
                horizontal_alignment=HorizontalAlignment.RIGHT,
                vertical_alignment=VerticalAlignment.CENTER,
                wrap_text=True,
            ),
        )

        writer.insert_rows(sheet=sheet_name, row=2, count=1)
        matches = reader.find_cells(sheet_name, "cash")
        assert len(matches) == 1
        assert matches[0].address == "B3"

        writer.clear_range(sheet_name, "D3")
        cleared = reader.read_range(sheet=sheet_name, address="D3")
        assert cleared["values"] == [[None]]
        assert session.is_saved() is False

        save_result = writer.save()
        assert save_result.success is True
        assert save_result.saved is True
    finally:
        if book is not None:
            book.close()

        app.quit()


@pytest.mark.integration
@pytest.mark.asyncio
async def test_definition_of_done_live_excel_mcp_sync_conflict_and_reconnect(
    tmp_path: Path,
) -> None:
    """Prove the full Definition of Done end-to-end against live Microsoft Excel."""
    workbook_path = tmp_path / "accounting.xlsx"
    audit_path = tmp_path / "audit.jsonl"
    token = "live-e2e-secret-token"

    excel_app = xw.App(visible=True, add_book=False)
    book = None

    try:
        book = excel_app.books.add()
        sheet = book.sheets[0]
        sheet.name = "Journal"
        sheet.range("A1:C3").value = [
            ["Date", "Account", "Debit"],
            ["2027-01-01", "Cash", 1_000_000],
            ["2027-01-01", "Capital", 1_000_000],
        ]
        book.save(str(workbook_path))

        config = BridgeConfig(poll_interval=0.25, debounce_ms=0)
        runtime = BridgeRuntime(
            workbook_path=workbook_path,
            config=config,
            api_token=token,
        )
        await runtime.start()

        audit_logger = AuditLogger(audit_path, secret_token=token)
        fastapi_app = create_app(
            runtime=runtime,
            api_token=token,
            audit_logger=audit_logger,
        )
        transport = httpx.ASGITransport(app=fastapi_app)

        codex = create_mcp_server(
            ExcelBridgeClient(
                base_url="http://testserver/v1",
                api_token=token,
                agent_name="codex",
                transport=transport,
            )
        )
        claude = create_mcp_server(
            ExcelBridgeClient(
                base_url="http://testserver/v1",
                api_token=token,
                agent_name="claude",
                transport=transport,
            )
        )

        try:
            # Register watched range through MCP.
            await codex.call_tool("excel_watch_range", {"sheet": "Journal", "address": "A1:C4"})

            # Definition of Done step 1: Codex inserts SUM formula in C4.
            c4_before = _parse_mcp_json(
                await codex.call_tool(
                    "excel_read_range",
                    {"sheet": "Journal", "address": "C4", "include_formulas": True},
                )
            )
            sum_write = _parse_mcp_json(
                await codex.call_tool(
                    "excel_set_formula",
                    {
                        "sheet": "Journal",
                        "address": "C4",
                        "formula": "=SUM(C2:C3)",
                        "expected_range_hash": c4_before["range_hash"],
                    },
                )
            )
            assert sum_write["success"] is True

            # Verify real Excel evaluated =SUM(C2:C3) to 2,000,000 immediately.
            c4_after = _parse_mcp_json(
                await claude.call_tool(
                    "excel_read_range",
                    {"sheet": "Journal", "address": "C4", "include_formulas": True},
                )
            )
            assert c4_after["values"] == [[2_000_000.0]]
            assert c4_after["formulas"] == [["=SUM(C2:C3)"]]

            # Two simultaneous disjoint writes execute sequentially.
            d1_before = _parse_mcp_json(
                await codex.call_tool("excel_read_range", {"sheet": "Journal", "address": "D1"})
            )
            e1_before = _parse_mcp_json(
                await claude.call_tool("excel_read_range", {"sheet": "Journal", "address": "E1"})
            )
            r1, r2 = await asyncio.gather(
                codex.call_tool(
                    "excel_write_range",
                    {
                        "sheet": "Journal",
                        "address": "D1",
                        "values": [["CodexNote"]],
                        "expected_range_hash": d1_before["range_hash"],
                    },
                ),
                claude.call_tool(
                    "excel_write_range",
                    {
                        "sheet": "Journal",
                        "address": "E1",
                        "values": [["ClaudeNote"]],
                        "expected_range_hash": e1_before["range_hash"],
                    },
                ),
            )
            assert r1.is_error is False
            assert r2.is_error is False

            # Capture pre-manual-edit hash for C2.
            c2_before_manual = _parse_mcp_json(
                await codex.call_tool("excel_read_range", {"sheet": "Journal", "address": "C2"})
            )
            rev_before_manual = c2_before_manual["revision"]

            # Definition of Done step 2: User manually changes transaction amount in Excel.
            book.sheets["Journal"].range("C2").value = 1_500_000

            manual_detected = False
            for _ in range(12):
                await asyncio.sleep(0.2)
                feed = _parse_mcp_json(
                    await claude.call_tool(
                        "excel_get_changes",
                        {"since_revision": rev_before_manual},
                    )
                )
                if any(event["source"] == ChangeSource.MANUAL for event in feed["changes"]):
                    manual_detected = True
                    break

            assert manual_detected is True

            # Stale write with pre-manual hash fails with REVISION_CONFLICT.
            with pytest.raises(ToolError) as stale_err:
                await codex.call_tool(
                    "excel_write_range",
                    {
                        "sheet": "Journal",
                        "address": "C2",
                        "values": [[999]],
                        "expected_range_hash": c2_before_manual["range_hash"],
                    },
                )
            assert "REVISION_CONFLICT" in str(stale_err.value)

            # Verify Excel recalculated C4 to 2,500,000 after manual edit.
            c4_recalc = _parse_mcp_json(
                await codex.call_tool("excel_read_range", {"sheet": "Journal", "address": "C4"})
            )
            assert c4_recalc["values"] == [[2_500_000.0]]

            # Explicit save persists edits.
            saved = _parse_mcp_json(await codex.call_tool("excel_save", {}))
            assert saved["saved"] is True

            # Manual workbook close -> status reports disconnected, then reconnect recovers.
            book.close()
            book = None

            async with httpx.AsyncClient(
                transport=transport,
                base_url="http://testserver",
                headers={"Authorization": f"Bearer {token}"},
            ) as http_client:
                disconnected = (await http_client.get("/v1/workbook/status")).json()
                assert disconnected["status"] == ConnectionStatus.DISCONNECTED
                assert disconnected["disconnection_reason"] == DisconnectionReason.WORKBOOK_CLOSED

                book = excel_app.books.open(str(workbook_path))
                reconnected = (await http_client.post("/v1/workbook/reconnect")).json()
                assert reconnected["status"] == ConnectionStatus.CONNECTED
                assert reconnected["workbook_name"] == "accounting.xlsx"
        finally:
            await runtime.stop()

        # Bridge shutdown left Excel and workbook open.
        assert book is not None
        assert book.name == "accounting.xlsx"

        # Audit log recorded operations and never leaked the bearer token.
        audit_text = audit_path.read_text(encoding="utf-8")
        assert token not in audit_text
        assert '"agent":"codex"' in audit_text
        assert '"agent":"claude"' in audit_text
    finally:
        if book is not None:
            book.close()

        excel_app.quit()
