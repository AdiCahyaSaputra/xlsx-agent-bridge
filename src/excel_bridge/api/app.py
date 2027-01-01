"""FastAPI application factory, centralized error mapping, and audit logging."""

from collections.abc import AsyncIterator, Awaitable, Callable
from contextlib import asynccontextmanager
from urllib.parse import unquote
from uuid import uuid4

from fastapi import FastAPI, Request, Response
from fastapi.exceptions import RequestValidationError
from fastapi.responses import JSONResponse

from excel_bridge import __version__
from excel_bridge.api.routes import changes, ranges, sheets, workbook
from excel_bridge.config import AGENT_HEADER_NAME, DEFAULT_API_PREFIX
from excel_bridge.core.lifecycle import AuditLogger, AuditOutcome
from excel_bridge.models.common import (
    ERROR_STATUS_CODES,
    BridgeError,
    ErrorCode,
    ErrorDetail,
    ErrorResponse,
)
from excel_bridge.runtime import BridgeRuntime


def _extract_target_range(path: str) -> str | None:
    parts = path.strip("/").split("/")
    has_range_segment = len(parts) >= 5 and parts[1] == "sheets" and parts[3] == "range"

    if has_range_segment:
        sheet = unquote(parts[2])
        address = unquote(parts[4])
        return f"{sheet}!{address}"

    return None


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


def create_app(
    *,
    runtime: BridgeRuntime,
    api_token: str,
    audit_logger: AuditLogger | None = None,
    manage_runtime: bool = False,
) -> FastAPI:
    """Create the local FastAPI app bound to a single BridgeRuntime."""

    @asynccontextmanager
    async def lifespan(_app: FastAPI) -> AsyncIterator[None]:
        if manage_runtime:
            await runtime.start()

        try:
            yield
        finally:
            if manage_runtime:
                await runtime.stop()

    app = FastAPI(
        title="Excel Agent Bridge",
        version=__version__,
        lifespan=lifespan,
    )
    app.state.runtime = runtime
    app.state.api_token = api_token
    app.state.audit_logger = audit_logger

    if audit_logger is not None:

        @app.middleware("http")
        async def audit_middleware(
            request: Request,
            call_next: Callable[[Request], Awaitable[Response]],
        ) -> Response:
            operation_id = uuid4().hex
            agent = request.headers.get(AGENT_HEADER_NAME, "unknown")
            operation = f"{request.method} {request.url.path}"
            target_range = _extract_target_range(request.url.path)

            try:
                response = await call_next(request)
            except Exception:
                audit_logger.record(
                    operation_id=operation_id,
                    agent=agent,
                    operation=operation,
                    target_range=target_range,
                    outcome=AuditOutcome.ERROR,
                    error_code="UNHANDLED_ERROR",
                    status_code=500,
                )
                raise

            is_success = response.status_code < 400
            audit_logger.record(
                operation_id=operation_id,
                agent=agent,
                operation=operation,
                target_range=target_range,
                outcome=AuditOutcome.OK if is_success else AuditOutcome.ERROR,
                error_code=None if is_success else f"HTTP_{response.status_code}",
                status_code=response.status_code,
            )

            return response

    app.add_exception_handler(BridgeError, _handle_bridge_error)
    app.add_exception_handler(RequestValidationError, _handle_validation_error)

    app.include_router(workbook.router, prefix=DEFAULT_API_PREFIX)
    app.include_router(sheets.router, prefix=DEFAULT_API_PREFIX)
    app.include_router(ranges.router, prefix=DEFAULT_API_PREFIX)
    app.include_router(changes.router, prefix=DEFAULT_API_PREFIX)

    return app
