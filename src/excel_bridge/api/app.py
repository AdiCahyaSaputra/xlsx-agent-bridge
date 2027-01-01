"""FastAPI application factory and centralized error mapping."""

from fastapi import FastAPI, Request
from fastapi.exceptions import RequestValidationError
from fastapi.responses import JSONResponse

from excel_bridge import __version__
from excel_bridge.api.routes import changes, ranges, sheets, workbook
from excel_bridge.config import DEFAULT_API_PREFIX
from excel_bridge.models.common import (
    ERROR_STATUS_CODES,
    BridgeError,
    ErrorCode,
    ErrorDetail,
    ErrorResponse,
)
from excel_bridge.runtime import BridgeRuntime


def _handle_bridge_error(_request: Request, exc: BridgeError) -> JSONResponse:
    return JSONResponse(
        status_code=exc.status_code,
        content=exc.to_response().model_dump(mode="json"),
    )


def _handle_validation_error(_request: Request, exc: RequestValidationError) -> JSONResponse:
    response = ErrorResponse(
        error=ErrorDetail(
            code=ErrorCode.INVALID_PAYLOAD,
            message="Request validation failed.",
            details={"errors": exc.errors()},
        )
    )

    return JSONResponse(
        status_code=ERROR_STATUS_CODES[ErrorCode.INVALID_PAYLOAD],
        content=response.model_dump(mode="json"),
    )


def create_app(*, runtime: BridgeRuntime, api_token: str) -> FastAPI:
    """Create the local FastAPI app bound to a single BridgeRuntime."""
    app = FastAPI(
        title="Excel Agent Bridge",
        version=__version__,
    )
    app.state.runtime = runtime
    app.state.api_token = api_token

    app.add_exception_handler(BridgeError, _handle_bridge_error)
    app.add_exception_handler(RequestValidationError, _handle_validation_error)

    app.include_router(workbook.router, prefix=DEFAULT_API_PREFIX)
    app.include_router(sheets.router, prefix=DEFAULT_API_PREFIX)
    app.include_router(ranges.router, prefix=DEFAULT_API_PREFIX)
    app.include_router(changes.router, prefix=DEFAULT_API_PREFIX)

    return app
