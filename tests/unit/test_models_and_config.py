"""Unit tests for BridgeConfig, enums, error mapping, and Pydantic schemas."""

from pathlib import Path
from types import SimpleNamespace

import pytest
from pydantic import ValidationError

from excel_bridge.config import BridgeConfig
from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.models.common import (
    ERROR_STATUS_CODES,
    BridgeError,
    DisconnectionReason,
    ErrorCode,
)
from excel_bridge.models.range import (
    HorizontalAlignment,
    RangeFormatting,
    VerticalAlignment,
    WriteRangeRequest,
)


def test_bridge_config_defaults_match_spec() -> None:
    config = BridgeConfig()

    assert config.host == "127.0.0.1"
    assert config.port == 8765
    assert config.poll_interval == 1.0
    assert config.debounce_ms == 300
    assert config.max_queue_size == 100
    assert config.operation_timeout == 30.0
    assert config.max_range_cells == 10_000
    assert config.max_change_history == 1_000


def test_bridge_config_rejects_unknown_fields() -> None:
    with pytest.raises(ValidationError):
        BridgeConfig(unknown_option=True)


def test_error_codes_map_to_expected_http_statuses() -> None:
    expected_statuses = {
        ErrorCode.INVALID_RANGE: 400,
        ErrorCode.UNAUTHORIZED: 401,
        ErrorCode.SHEET_NOT_FOUND: 404,
        ErrorCode.REVISION_CONFLICT: 409,
        ErrorCode.WORKBOOK_NOT_CONNECTED: 409,
        ErrorCode.INVALID_PAYLOAD: 422,
        ErrorCode.EXCEL_UNAVAILABLE: 503,
        ErrorCode.OPERATION_TIMEOUT: 504,
    }

    assert dict(ERROR_STATUS_CODES) == expected_statuses


def test_bridge_error_serializes_disconnection_reason() -> None:
    error = BridgeError(
        code=ErrorCode.WORKBOOK_NOT_CONNECTED,
        message="Workbook was closed by the user.",
        reason=DisconnectionReason.WORKBOOK_CLOSED,
    )
    payload = error.to_response().model_dump(mode="json")

    assert error.status_code == 409
    assert payload == {
        "error": {
            "code": "WORKBOOK_NOT_CONNECTED",
            "message": "Workbook was closed by the user.",
            "reason": "workbook_closed",
            "details": None,
        }
    }


def test_range_formatting_enforces_constrained_schema() -> None:
    formatting = RangeFormatting(
        bold=True,
        font_color="#1A2B3C",
        horizontal_alignment=HorizontalAlignment.RIGHT,
        vertical_alignment=VerticalAlignment.CENTER,
    )

    assert formatting.bold is True
    assert formatting.horizontal_alignment is HorizontalAlignment.RIGHT

    with pytest.raises(ValidationError):
        RangeFormatting(font_color="not-a-hex-color")

    with pytest.raises(ValidationError):
        RangeFormatting(raw_applescript="tell application 'Excel' to quit")


def test_write_range_request_requires_non_empty_hash() -> None:
    with pytest.raises(ValidationError):
        WriteRangeRequest(values=[[1]], expected_range_hash="")


def test_workbook_session_reads_workbook_metadata() -> None:
    fake_book = SimpleNamespace(
        name="accounting.xlsx",
        sheets=[SimpleNamespace(name="Journal"), SimpleNamespace(name="Ledger")],
    )
    session = WorkbookSession(
        workbook=fake_book,
        workbook_path=Path("/tmp/accounting.xlsx"),
        session_id="sess-1",
    )

    assert session.name == "accounting.xlsx"
    assert session.sheets == ["Journal", "Ledger"]
