"""FastAPI dependencies for bearer-token authentication and runtime access."""

import secrets
from typing import Annotated

from fastapi import Depends, Header, Request

from excel_bridge.models.common import BridgeError, ErrorCode
from excel_bridge.runtime import BridgeRuntime

BEARER_SCHEME = "bearer"


def verify_bearer_token(
    request: Request,
    authorization: Annotated[str | None, Header()] = None,
) -> None:
    """Validate the Authorization header against the runtime bearer token."""
    expected_token: str = request.app.state.api_token

    if authorization is None:
        raise BridgeError(
            code=ErrorCode.UNAUTHORIZED,
            message="Missing Authorization header.",
        )

    scheme, _, provided_token = authorization.partition(" ")
    is_bearer_scheme = scheme.lower() == BEARER_SCHEME
    has_non_empty_token = bool(provided_token)
    is_valid_token = (
        is_bearer_scheme
        and has_non_empty_token
        and secrets.compare_digest(provided_token, expected_token)
    )

    if not is_valid_token:
        raise BridgeError(
            code=ErrorCode.UNAUTHORIZED,
            message="Invalid API token.",
        )


def get_runtime(request: Request) -> BridgeRuntime:
    """Return the BridgeRuntime instance bound to the FastAPI app."""
    return request.app.state.runtime


RuntimeDep = Annotated[BridgeRuntime, Depends(get_runtime)]
AuthDep = Annotated[None, Depends(verify_bearer_token)]
