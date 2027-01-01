"""Unit tests for ExcelAdapter connection matching and WorkbookSession lifecycle."""

from pathlib import Path
from types import SimpleNamespace

import pytest

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.excel.adapter import ExcelAdapter, classify_excel_exception
from excel_bridge.models.common import BridgeError, DisconnectionReason, ErrorCode


def _make_fake_book(
    *,
    name: str,
    fullname: str,
    sheet_names: list[str] | None = None,
    saved: bool = True,
) -> SimpleNamespace:
    sheets = [SimpleNamespace(name=s) for s in (sheet_names or ["Journal"])]

    return SimpleNamespace(
        name=name,
        fullname=fullname,
        sheets=sheets,
        api=SimpleNamespace(saved=SimpleNamespace(get=lambda: saved)),
    )


def test_adapter_matches_exact_resolved_path_among_duplicate_names(tmp_path: Path) -> None:
    dir_a = tmp_path / "a"
    dir_b = tmp_path / "b"
    dir_a.mkdir()
    dir_b.mkdir()
    file_a = dir_a / "accounting.xlsx"
    file_b = dir_b / "accounting.xlsx"
    file_a.write_bytes(b"")
    file_b.write_bytes(b"")

    unsaved = _make_fake_book(name="Book1", fullname="Book1")
    book_a = _make_fake_book(name="accounting.xlsx", fullname=str(file_a))
    book_b = _make_fake_book(name="accounting.xlsx", fullname=str(file_b))
    fake_app = SimpleNamespace(books=[unsaved, book_a, book_b])

    adapter = ExcelAdapter(apps_provider=lambda: [fake_app])
    session = adapter.create_session(workbook_path=file_b, session_id="sess-b")

    assert session.workbook is book_b
    assert session.workbook_path == file_b.resolve()
    assert session.session_id == "sess-b"


def test_adapter_raises_when_excel_is_not_running(tmp_path: Path) -> None:
    adapter = ExcelAdapter(apps_provider=lambda: [])

    with pytest.raises(BridgeError) as exc_info:
        adapter.connect(tmp_path / "accounting.xlsx")

    assert exc_info.value.code is ErrorCode.EXCEL_UNAVAILABLE
    assert exc_info.value.reason is DisconnectionReason.EXCEL_QUIT


def test_adapter_raises_when_workbook_is_not_open(tmp_path: Path) -> None:
    other = tmp_path / "other.xlsx"
    target = tmp_path / "accounting.xlsx"
    other.write_bytes(b"")
    target.write_bytes(b"")
    fake_app = SimpleNamespace(books=[_make_fake_book(name="other.xlsx", fullname=str(other))])
    adapter = ExcelAdapter(apps_provider=lambda: [fake_app])

    with pytest.raises(BridgeError) as exc_info:
        adapter.connect(target)

    assert exc_info.value.code is ErrorCode.WORKBOOK_NOT_CONNECTED
    assert exc_info.value.reason is DisconnectionReason.WORKBOOK_CLOSED


def test_classify_excel_exception_distinguishes_permission_quit_and_closed() -> None:
    permission_err = classify_excel_exception(
        RuntimeError("OSERROR: -1743 Not authorized to send Apple events to Microsoft Excel."),
        apps_provider=lambda: [SimpleNamespace()],
    )
    quit_err = classify_excel_exception(
        RuntimeError("OSERROR: -600 Application isn't running."),
        apps_provider=lambda: [],
    )
    closed_err = classify_excel_exception(
        RuntimeError("OSERROR: -1728 Can't get workbook 'accounting.xlsx'."),
        apps_provider=lambda: [SimpleNamespace()],
    )

    assert permission_err.code is ErrorCode.EXCEL_UNAVAILABLE
    assert permission_err.reason is DisconnectionReason.WORKBOOK_INACCESSIBLE

    assert quit_err.code is ErrorCode.WORKBOOK_NOT_CONNECTED
    assert quit_err.reason is DisconnectionReason.EXCEL_QUIT

    assert closed_err.code is ErrorCode.WORKBOOK_NOT_CONNECTED
    assert closed_err.reason is DisconnectionReason.WORKBOOK_CLOSED


def test_workbook_session_lookup_and_saved_state(tmp_path: Path) -> None:
    book = _make_fake_book(
        name="accounting.xlsx",
        fullname=str(tmp_path / "accounting.xlsx"),
        sheet_names=["Journal", "Ledger"],
        saved=False,
    )
    session = WorkbookSession(
        workbook=book,
        workbook_path=tmp_path / "accounting.xlsx",
        session_id="sess-1",
    )

    assert session.get_sheet("Ledger").name == "Ledger"
    assert session.is_saved() is False
    assert session.check_connection() is None

    with pytest.raises(BridgeError) as exc_info:
        session.get_sheet("MissingSheet")

    assert exc_info.value.code is ErrorCode.SHEET_NOT_FOUND


def test_check_connection_detects_macos_index_shift_to_another_workbook(
    tmp_path: Path,
) -> None:
    target = tmp_path / "accounting.xlsx"
    other = tmp_path / "PERSONAL.XLSB"
    target.write_bytes(b"")
    other.write_bytes(b"")

    shifted_book = _make_fake_book(name="PERSONAL.XLSB", fullname=str(other))
    session = WorkbookSession(
        workbook=shifted_book,
        workbook_path=target,
        session_id="sess-shift",
    )

    assert session.check_connection() is DisconnectionReason.WORKBOOK_CLOSED


def test_get_sheet_classifies_closed_workbook_errors(tmp_path: Path) -> None:
    class ClosedWorkbook:
        @property
        def sheets(self) -> list:
            raise RuntimeError("OSERROR: -1728 The object you are trying to access does not exist")

    session = WorkbookSession(
        workbook=ClosedWorkbook(),
        workbook_path=tmp_path / "accounting.xlsx",
        session_id="sess-closed",
    )

    with pytest.raises(BridgeError) as exc_info:
        session.get_sheet("Journal")

    assert exc_info.value.code is ErrorCode.WORKBOOK_NOT_CONNECTED
    assert exc_info.value.reason in (
        DisconnectionReason.WORKBOOK_CLOSED,
        DisconnectionReason.EXCEL_QUIT,
    )
