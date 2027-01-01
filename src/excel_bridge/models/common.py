"""Shared enums, error schemas, and domain exception types."""

from enum import StrEnum
from typing import Any

from pydantic import BaseModel


class ErrorCode(StrEnum):
    """Standard machine-readable bridge error codes."""

    INVALID_RANGE = "INVALID_RANGE"
    UNAUTHORIZED = "UNAUTHORIZED"
    SHEET_NOT_FOUND = "SHEET_NOT_FOUND"
    REVISION_CONFLICT = "REVISION_CONFLICT"
    WORKBOOK_NOT_CONNECTED = "WORKBOOK_NOT_CONNECTED"
    INVALID_PAYLOAD = "INVALID_PAYLOAD"
    EXCEL_UNAVAILABLE = "EXCEL_UNAVAILABLE"
    OPERATION_TIMEOUT = "OPERATION_TIMEOUT"


ERROR_STATUS_CODES: dict[ErrorCode, int] = {
    ErrorCode.INVALID_RANGE: 400,
    ErrorCode.UNAUTHORIZED: 401,
    ErrorCode.SHEET_NOT_FOUND: 404,
    ErrorCode.REVISION_CONFLICT: 409,
    ErrorCode.WORKBOOK_NOT_CONNECTED: 409,
    ErrorCode.INVALID_PAYLOAD: 422,
    ErrorCode.EXCEL_UNAVAILABLE: 503,
    ErrorCode.OPERATION_TIMEOUT: 504,
}


class DisconnectionReason(StrEnum):
    """Specific cause when the bound workbook is no longer reachable."""

    EXCEL_QUIT = "excel_quit"
    WORKBOOK_CLOSED = "workbook_closed"
    WORKBOOK_INACCESSIBLE = "workbook_inaccessible"


class ConnectionStatus(StrEnum):
    """Connection state of the bound Excel workbook session."""

    CONNECTED = "connected"
    DISCONNECTED = "disconnected"


class CellValueKind(StrEnum):
    """Discriminators for structured non-primitive cell values."""

    EXCEL_ERROR = "excel_error"
    NON_FINITE_NUMBER = "non_finite_number"


class NonFiniteNumberCode(StrEnum):
    """Canonical tokens for non-finite IEEE 754 floating-point values."""

    NAN = "NaN"
    INFINITY = "Infinity"
    NEG_INFINITY = "-Infinity"


class NonFiniteNumber(BaseModel):
    """JSON-safe representation of NaN or infinite numeric values."""

    kind: CellValueKind = CellValueKind.NON_FINITE_NUMBER
    value: NonFiniteNumberCode


class ExcelErrorCode(StrEnum):
    """Excel formula evaluation error tokens."""

    NULL = "#NULL!"
    DIV_ZERO = "#DIV/0!"
    VALUE = "#VALUE!"
    REF = "#REF!"
    NAME = "#NAME?"
    NUM = "#NUM!"
    NA = "#N/A"
    GETTING_DATA = "#GETTING_DATA"
    SPILL = "#SPILL!"
    CALC = "#CALC!"


class ExcelCellError(BaseModel):
    """JSON-safe representation of an Excel formula error value."""

    kind: CellValueKind = CellValueKind.EXCEL_ERROR
    code: ExcelErrorCode


class ErrorDetail(BaseModel):
    """Structured error payload returned by the HTTP API."""

    code: ErrorCode
    message: str
    reason: DisconnectionReason | None = None
    details: dict[str, Any] | None = None


class ErrorResponse(BaseModel):
    """Top-level HTTP error envelope."""

    error: ErrorDetail


class BridgeError(Exception):
    """Domain error mapped directly to an HTTP status and error payload."""

    def __init__(
        self,
        *,
        code: ErrorCode,
        message: str,
        reason: DisconnectionReason | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.reason = reason
        self.details = details

    @property
    def status_code(self) -> int:
        return ERROR_STATUS_CODES[self.code]

    def to_response(self) -> ErrorResponse:
        return ErrorResponse(
            error=ErrorDetail(
                code=self.code,
                message=self.message,
                reason=self.reason,
                details=self.details,
            )
        )
