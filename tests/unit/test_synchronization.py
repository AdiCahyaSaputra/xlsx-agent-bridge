"""Unit tests for ChangeDetector polling, debouncing, history, and runtime sync."""

import asyncio
from pathlib import Path
from types import SimpleNamespace

import httpx
import pytest

from excel_bridge.api.app import create_app
from excel_bridge.config import BridgeConfig
from excel_bridge.core.change_detector import ChangeDetector
from excel_bridge.excel.adapter import ExcelAdapter
from excel_bridge.models.changes import ChangeSource
from excel_bridge.models.common import ErrorCode
from excel_bridge.runtime import BridgeRuntime
from tests.unit.fake_excel import FakeWorkbook

API_TOKEN = "milestone5-sync-token"


def test_change_detector_debounces_manual_changes_and_bounds_history() -> None:
    current_time = 100.0
    live_hash = "sha256:v1"
    revision = 0

    def next_revision() -> int:
        nonlocal revision
        revision += 1
        return revision

    detector = ChangeDetector(
        poll_interval=0.5,
        debounce_ms=300,
        max_history=2,
        clock=lambda: current_time,
    )
    detector.set_dependencies(
        hash_reader=lambda sheet, address: live_hash,
        revision_advancer=next_revision,
    )
    detector.register_range("Journal", "A1:C5")

    assert detector.poll() == []

    # First change seen at t=100.0 -> pending debounce.
    live_hash = "sha256:v2"
    assert detector.poll() == []

    # Rapid change before debounce finishes resets debounce timer.
    current_time = 100.15
    live_hash = "sha256:v3"
    assert detector.poll() == []

    # Still under 300 ms since v3 appeared.
    current_time = 100.35
    assert detector.poll() == []

    # At 300 ms after v3 appeared -> emits single debounced manual change.
    current_time = 100.46
    events = detector.poll()
    assert len(events) == 1
    assert events[0].source is ChangeSource.MANUAL
    assert events[0].revision == 1
    assert events[0].address == "A1:C5"

    # Subsequent poll with same hash emits nothing.
    current_time = 101.0
    assert detector.poll() == []

    # Bridge changes respect max_history=2.
    detector.record_bridge_change(revision=2, sheet="Journal", address="A1")
    detector.record_bridge_change(revision=3, sheet="Journal", address="B2")
    all_changes = detector.get_changes(since_revision=0)
    assert [e.revision for e in all_changes] == [2, 3]
    assert [e.revision for e in detector.get_changes(since_revision=2)] == [3]


@pytest.mark.asyncio
async def test_runtime_detects_manual_edit_without_echoing_bridge_writes(
    tmp_path: Path,
) -> None:
    workbook_path = tmp_path / "accounting.xlsx"
    workbook_path.write_bytes(b"")

    book = FakeWorkbook(name="accounting.xlsx", fullname=str(workbook_path))
    fake_app = SimpleNamespace(books=[book])
    config = BridgeConfig(poll_interval=0.02, debounce_ms=0)
    runtime = BridgeRuntime(
        workbook_path=workbook_path,
        config=config,
        api_token=API_TOKEN,
        adapter=ExcelAdapter(apps_provider=lambda: [fake_app]),
    )
    await runtime.start()

    app = create_app(runtime=runtime, api_token=API_TOKEN)
    transport = httpx.ASGITransport(app=app)
    headers = {"Authorization": f"Bearer {API_TOKEN}"}

    try:
        async with httpx.AsyncClient(
            transport=transport,
            base_url="http://testserver",
            headers=headers,
        ) as client:
            watch_resp = await client.post(
                "/v1/changes/watched",
                json={"sheet": "Journal", "address": "A1:C4"},
            )
            assert watch_resp.status_code == 200

            watched_list = await client.get("/v1/changes/watched")
            assert watched_list.json() == [{"sheet": "Journal", "address": "A1:C4"}]

            read_before = await client.get("/v1/sheets/Journal/range/A1:B1")
            initial_hash = read_before.json()["range_hash"]

            # Bridge write records a "bridge" event and updates watched baselines.
            write_resp = await client.put(
                "/v1/sheets/Journal/range/A1:B1",
                json={
                    "values": [["Cash", 1000]],
                    "expected_range_hash": initial_hash,
                },
            )
            assert write_resp.status_code == 200
            fresh_hash = write_resp.json()["range_hash"]

            await asyncio.sleep(0.06)
            after_bridge = (await client.get("/v1/changes?since_revision=0")).json()
            assert [e["source"] for e in after_bridge["changes"]] == [ChangeSource.BRIDGE]

            # Simulate user manually editing B1 directly in Excel outside the bridge.
            book.sheets[0].cells[(1, 2)] = 2500
            book.sheets[0].formulas[(1, 2)] = "2500"

            await asyncio.sleep(0.08)
            after_manual = (await client.get("/v1/changes?since_revision=1")).json()
            assert len(after_manual["changes"]) == 1
            assert after_manual["changes"][0]["source"] == ChangeSource.MANUAL
            assert after_manual["changes"][0]["address"] == "A1:C4"

            # Stale write using hash from before the manual edit is rejected with 409.
            stale_write = await client.put(
                "/v1/sheets/Journal/range/A1:B1",
                json={
                    "values": [["Cash", 1500]],
                    "expected_range_hash": fresh_hash,
                },
            )
            assert stale_write.status_code == 409
            assert stale_write.json()["error"]["code"] == ErrorCode.REVISION_CONFLICT

            unwatch_resp = await client.request(
                "DELETE",
                "/v1/changes/watched",
                json={"sheet": "Journal", "address": "A1:C4"},
            )
            assert unwatch_resp.status_code == 200
            assert (await client.get("/v1/changes/watched")).json() == []
    finally:
        await runtime.stop()
