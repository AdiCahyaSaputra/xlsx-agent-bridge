"""End-to-end HTTP API tests wired to the real BridgeRuntime and ExcelWorker."""

import asyncio
from pathlib import Path
from types import SimpleNamespace

import httpx
import pytest

from excel_bridge.api.app import create_app
from excel_bridge.config import BridgeConfig
from excel_bridge.excel.adapter import ExcelAdapter
from excel_bridge.models.common import ConnectionStatus, ErrorCode
from excel_bridge.runtime import BridgeRuntime
from tests.unit.fake_excel import FakeWorkbook

API_TOKEN = "milestone3-secret-token"


async def _make_running_runtime(
    tmp_path: Path,
) -> tuple[FakeWorkbook, BridgeRuntime, httpx.ASGITransport]:
    workbook_path = tmp_path / "accounting.xlsx"
    workbook_path.write_bytes(b"")

    book = FakeWorkbook(name="accounting.xlsx")
    book.fullname = str(workbook_path)
    fake_app = SimpleNamespace(books=[book])
    adapter = ExcelAdapter(apps_provider=lambda: [fake_app])
    runtime = BridgeRuntime(
        workbook_path=workbook_path,
        config=BridgeConfig(),
        api_token=API_TOKEN,
        adapter=adapter,
    )
    await runtime.start()

    app = create_app(runtime=runtime, api_token=API_TOKEN)

    return book, runtime, httpx.ASGITransport(app=app)


@pytest.mark.asyncio
async def test_http_api_full_read_write_conflict_format_rows_and_save_flow(
    tmp_path: Path,
) -> None:
    book, runtime, transport = await _make_running_runtime(tmp_path)
    headers = {"Authorization": f"Bearer {API_TOKEN}"}

    try:
        async with httpx.AsyncClient(
            transport=transport,
            base_url="http://testserver",
            headers=headers,
        ) as client:
            wb_resp = await client.get("/v1/workbook")
            assert wb_resp.status_code == 200
            assert wb_resp.json()["name"] == "accounting.xlsx"

            status_resp = await client.get("/v1/workbook/status")
            assert status_resp.status_code == 200
            assert status_resp.json()["status"] == ConnectionStatus.CONNECTED

            sheets_resp = await client.get("/v1/sheets")
            assert sheets_resp.status_code == 200
            assert [s["name"] for s in sheets_resp.json()] == ["Journal", "Empty"]

            initial_read = await client.get("/v1/sheets/Journal/range/A1:B2")
            assert initial_read.status_code == 200
            initial_hash = initial_read.json()["range_hash"]
            assert initial_read.json()["formulas"] is None

            write_resp = await client.put(
                "/v1/sheets/Journal/range/A1",
                json={
                    "values": [["Account", "Debit"], ["Cash", 1000]],
                    "expected_range_hash": initial_hash,
                },
            )
            assert write_resp.status_code == 200
            assert write_resp.json()["address"] == "A1:B2"
            assert write_resp.json()["revision"] == 1
            assert book.save_count == 0

            stale_write = await client.put(
                "/v1/sheets/Journal/range/A1:B2",
                json={
                    "values": [["Account", "Debit"], ["Cash", 9999]],
                    "expected_range_hash": initial_hash,
                },
            )
            assert stale_write.status_code == 409
            assert stale_write.json()["error"]["code"] == ErrorCode.REVISION_CONFLICT

            cell_read = await client.get("/v1/sheets/Journal/range/B3?include_formulas=true")
            assert cell_read.status_code == 200
            formula_resp = await client.put(
                "/v1/sheets/Journal/range/B3/formula",
                json={
                    "formula": "=SUM(B2:B2)",
                    "expected_range_hash": cell_read.json()["range_hash"],
                },
            )
            assert formula_resp.status_code == 200

            formulas_only = await client.get("/v1/sheets/Journal/range/B3/formulas")
            assert formulas_only.status_code == 200
            assert formulas_only.json()["formulas"] == [["=SUM(B2:B2)"]]

            format_resp = await client.put(
                "/v1/sheets/Journal/range/A1:B1/format",
                json={"formatting": {"bold": True, "fill_color": "#EEEEEE"}},
            )
            assert format_resp.status_code == 200

            used_resp = await client.get("/v1/sheets/Journal/used-range")
            assert used_resp.status_code == 200
            assert used_resp.json()["address"] == "A1:B2"

            find_resp = await client.get("/v1/sheets/Journal/find", params={"query": "cash"})
            assert find_resp.status_code == 200
            assert find_resp.json()[0]["address"] == "A2"

            rows_resp = await client.post("/v1/sheets/Journal/rows", json={"row": 2, "count": 1})
            assert rows_resp.status_code == 200

            clear_read = await client.get("/v1/sheets/Journal/range/A2:B2")
            clear_resp = await client.request(
                "DELETE",
                "/v1/sheets/Journal/range/A2:B2",
                json={"expected_range_hash": clear_read.json()["range_hash"]},
            )
            assert clear_resp.status_code == 200
            assert book.save_count == 0

            save_resp = await client.post("/v1/save")
            assert save_resp.status_code == 200
            assert save_resp.json()["saved"] is True
            assert book.save_count == 1
    finally:
        await runtime.stop()


@pytest.mark.asyncio
async def test_http_api_serializes_concurrent_disjoint_writes(tmp_path: Path) -> None:
    _, runtime, transport = await _make_running_runtime(tmp_path)
    headers = {"Authorization": f"Bearer {API_TOKEN}"}

    try:
        async with httpx.AsyncClient(
            transport=transport,
            base_url="http://testserver",
            headers=headers,
        ) as client:
            r1 = await client.get("/v1/sheets/Journal/range/A1")
            r2 = await client.get("/v1/sheets/Journal/range/Z10")

            w1, w2 = await asyncio.gather(
                client.put(
                    "/v1/sheets/Journal/range/A1",
                    json={"values": [["Left"]], "expected_range_hash": r1.json()["range_hash"]},
                ),
                client.put(
                    "/v1/sheets/Journal/range/Z10",
                    json={"values": [["Right"]], "expected_range_hash": r2.json()["range_hash"]},
                ),
            )

            assert w1.status_code == 200
            assert w2.status_code == 200
            assert {w1.json()["revision"], w2.json()["revision"]} == {1, 2}
    finally:
        await runtime.stop()
