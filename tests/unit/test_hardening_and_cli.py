"""Unit tests for singleton lock, audit logging, backups, reconnect, and CLI helpers."""

import json
import os
from datetime import UTC, datetime
from pathlib import Path
from types import SimpleNamespace

import httpx
import pytest

from excel_bridge.api.app import create_app
from excel_bridge.cli import main, parse_watch_spec
from excel_bridge.config import AGENT_HEADER_NAME, ENV_BRIDGE_STATE_DIR, BridgeConfig
from excel_bridge.core.lifecycle import (
    AuditLogger,
    BridgeStateRecord,
    SingletonLock,
    create_workbook_backup,
    write_state_file,
    write_token_file,
)
from excel_bridge.excel.adapter import ExcelAdapter
from excel_bridge.models.common import (
    BridgeError,
    ConnectionStatus,
    DisconnectionReason,
    ErrorCode,
)
from excel_bridge.runtime import BridgeRuntime
from tests.unit.fake_excel import FakeWorkbook


def test_singleton_lock_blocks_second_instance_and_releases(tmp_path: Path) -> None:
    lock_path = tmp_path / "bridge.lock"
    first = SingletonLock(lock_path)
    second = SingletonLock(lock_path)

    first.acquire()

    try:
        with pytest.raises(BridgeError) as exc_info:
            second.acquire()
        assert exc_info.value.code is ErrorCode.EXCEL_UNAVAILABLE
    finally:
        first.release()

    second.acquire()
    second.release()


@pytest.mark.asyncio
async def test_audit_middleware_logs_agent_and_never_writes_bearer_token(
    tmp_path: Path,
) -> None:
    secret_token = "super-secret-bearer-token-value"
    workbook_path = tmp_path / "accounting.xlsx"
    workbook_path.write_bytes(b"")
    audit_path = tmp_path / "audit.jsonl"

    book = FakeWorkbook(name="accounting.xlsx", fullname=str(workbook_path))
    fake_app = SimpleNamespace(books=[book])
    runtime = BridgeRuntime(
        workbook_path=workbook_path,
        config=BridgeConfig(),
        api_token=secret_token,
        adapter=ExcelAdapter(apps_provider=lambda: [fake_app]),
    )
    await runtime.start()

    audit_logger = AuditLogger(audit_path, secret_token=secret_token)
    app = create_app(
        runtime=runtime,
        api_token=secret_token,
        audit_logger=audit_logger,
    )
    transport = httpx.ASGITransport(app=app)

    try:
        async with httpx.AsyncClient(transport=transport, base_url="http://testserver") as client:
            ok_resp = await client.get(
                "/v1/sheets/Journal/range/A1:B2",
                headers={
                    "Authorization": f"Bearer {secret_token}",
                    AGENT_HEADER_NAME: "codex",
                },
            )
            unauth_resp = await client.get("/v1/workbook")

        assert ok_resp.status_code == 200
        assert unauth_resp.status_code == 401
    finally:
        await runtime.stop()

    raw_log = audit_path.read_text(encoding="utf-8")
    assert secret_token not in raw_log

    entries = [json.loads(line) for line in raw_log.splitlines()]
    assert len(entries) == 2
    assert entries[0]["agent"] == "codex"
    assert entries[0]["target_range"] == "Journal!A1:B2"
    assert entries[0]["outcome"] == "ok"
    assert entries[1]["outcome"] == "error"
    assert entries[1]["status_code"] == 401


@pytest.mark.asyncio
async def test_runtime_detects_disconnection_and_recovers_on_reconnect(
    tmp_path: Path,
) -> None:
    workbook_path = tmp_path / "accounting.xlsx"
    workbook_path.write_bytes(b"")
    token = "reconnect-token"

    book_v1 = FakeWorkbook(name="accounting.xlsx", fullname=str(workbook_path))
    open_books: list[FakeWorkbook] = [book_v1]
    fake_app = SimpleNamespace(books=open_books)
    runtime = BridgeRuntime(
        workbook_path=workbook_path,
        config=BridgeConfig(),
        api_token=token,
        adapter=ExcelAdapter(apps_provider=lambda: [fake_app]),
    )
    await runtime.start()

    try:
        connected = await runtime.get_workbook_status()
        assert connected.status is ConnectionStatus.CONNECTED

        # Simulate user closing the workbook in Excel.
        class ClosedBook:
            @property
            def name(self) -> str:
                raise RuntimeError("OSERROR: -1728 Can't get workbook 'accounting.xlsx'.")

            @property
            def sheets(self) -> list:
                raise RuntimeError("OSERROR: -1728 Can't get workbook 'accounting.xlsx'.")

        assert runtime.session is not None
        runtime.session.workbook = ClosedBook()
        disconnected = await runtime.get_workbook_status()
        assert disconnected.status is ConnectionStatus.DISCONNECTED
        assert disconnected.disconnection_reason is DisconnectionReason.WORKBOOK_CLOSED

        # Simulate user re-opening the same workbook.
        book_v2 = FakeWorkbook(name="accounting.xlsx", fullname=str(workbook_path))
        open_books[:] = [book_v2]
        recovered = await runtime.reconnect()
        assert recovered.status is ConnectionStatus.CONNECTED
        assert recovered.workbook_name == "accounting.xlsx"
    finally:
        await runtime.stop()


def test_backup_blocks_unsaved_workbook_unless_forced(tmp_path: Path) -> None:
    workbook_path = tmp_path / "accounting.xlsx"
    workbook_path.write_bytes(b"excel-binary-data")

    with pytest.raises(BridgeError) as unsaved_err:
        create_workbook_backup(workbook_path=workbook_path, is_saved=False)
    assert unsaved_err.value.code is ErrorCode.REVISION_CONFLICT

    backup_dir = tmp_path / "backups"
    backup_path = create_workbook_backup(
        workbook_path=workbook_path,
        is_saved=True,
        backup_dir=backup_dir,
    )
    assert backup_path.is_file()
    assert backup_path.read_bytes() == b"excel-binary-data"

    forced_path = create_workbook_backup(
        workbook_path=workbook_path,
        is_saved=False,
        backup_dir=backup_dir,
        force=True,
    )
    assert forced_path.is_file()


def test_cli_watch_parser_and_info_token_masking(
    *,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    assert parse_watch_spec("Journal!a1:d10") == ("Journal", "A1:D10")

    with pytest.raises(BridgeError) as bad_watch:
        parse_watch_spec("JournalA1")
    assert bad_watch.value.code is ErrorCode.INVALID_RANGE

    monkeypatch.setenv(ENV_BRIDGE_STATE_DIR, str(tmp_path))
    token = "cli-info-secret-token"
    write_token_file(tmp_path, token)
    write_state_file(
        tmp_path,
        BridgeStateRecord(
            pid=os.getpid(),
            host="127.0.0.1",
            port=8765,
            base_url="http://127.0.0.1:8765/v1",
            workbook_path=str(tmp_path / "accounting.xlsx"),
            workbook_name="accounting.xlsx",
            session_id="sess-cli",
            started_at=datetime.now(UTC),
        ),
    )

    assert main(["info"]) == 0
    masked_out = capsys.readouterr().out
    assert token not in masked_out
    assert "[mcp_servers.excel_bridge]" in masked_out

    assert main(["info", "--show-token"]) == 0
    shown_out = capsys.readouterr().out
    assert token in shown_out
