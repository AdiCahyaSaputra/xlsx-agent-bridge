"""HTTP client adapter used by the stdio MCP server."""

import os
from enum import StrEnum
from pathlib import Path
from typing import Any
from urllib.parse import quote

import httpx

from excel_bridge.config import (
    AGENT_HEADER_NAME,
    DEFAULT_BRIDGE_URL,
    ENV_BRIDGE_AGENT,
    ENV_BRIDGE_TOKEN,
    ENV_BRIDGE_URL,
    get_state_dir,
)
from excel_bridge.models.range import RangeFormatting


class HttpMethod(StrEnum):
    """HTTP methods used by the MCP-to-bridge client."""

    GET = "GET"
    PUT = "PUT"
    POST = "POST"
    DELETE = "DELETE"


class BridgeApiError(RuntimeError):
    """Structured client error raised when the local bridge rejects a request."""

    def __init__(
        self,
        *,
        status_code: int,
        code: str,
        message: str,
        reason: str | None = None,
    ) -> None:
        detail = f"{code}: {message}"

        if reason:
            detail = f"{detail} (reason: {reason})"

        super().__init__(detail)
        self.status_code = status_code
        self.code = code
        self.message = message
        self.reason = reason


def _encode_sheet_path(sheet: str) -> str:
    return f"/sheets/{quote(sheet, safe='')}"


def _encode_range_path(sheet: str, address: str) -> str:
    encoded_address = quote(address, safe="")

    return f"{_encode_sheet_path(sheet)}/range/{encoded_address}"


def _read_stored_token(state_dir: Path) -> str | None:
    token_file = state_dir / "token"

    if not token_file.is_file():
        return None

    try:
        token = token_file.read_text(encoding="utf-8").strip()
    except OSError:
        return None

    return token or None


def _build_api_error(response: httpx.Response) -> BridgeApiError:
    try:
        body = response.json()
    except ValueError:
        body = None

    has_error_envelope = (
        isinstance(body, dict)
        and isinstance(body.get("error"), dict)
        and isinstance(body["error"].get("code"), str)
    )

    if has_error_envelope:
        error_info = body["error"]

        return BridgeApiError(
            status_code=response.status_code,
            code=error_info["code"],
            message=str(error_info.get("message", response.reason_phrase)),
            reason=error_info.get("reason"),
        )

    return BridgeApiError(
        status_code=response.status_code,
        code=f"HTTP_{response.status_code}",
        message=response.text or response.reason_phrase,
    )


class ExcelBridgeClient:
    """Thin async HTTP client forwarding MCP tool requests to the bridge API."""

    def __init__(
        self,
        *,
        base_url: str = DEFAULT_BRIDGE_URL,
        api_token: str | None = None,
        agent_name: str = "mcp",
        timeout: float = 30.0,
        transport: httpx.AsyncBaseTransport | None = None,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.api_token = api_token
        self.agent_name = agent_name
        self.timeout = timeout
        self._transport = transport

    @classmethod
    def from_env(cls) -> "ExcelBridgeClient":
        """Build a client from environment variables, falling back to stored local token."""
        env_token = os.getenv(ENV_BRIDGE_TOKEN)
        token = env_token if env_token else _read_stored_token(get_state_dir())
        agent_name = os.getenv(ENV_BRIDGE_AGENT, "mcp")

        return cls(
            base_url=os.getenv(ENV_BRIDGE_URL, DEFAULT_BRIDGE_URL),
            api_token=token,
            agent_name=agent_name,
        )

    async def request(
        self,
        *,
        method: HttpMethod,
        path: str,
        params: dict[str, Any] | None = None,
        payload: dict[str, Any] | None = None,
    ) -> Any:
        """Send an authenticated request to the local bridge HTTP API."""
        headers: dict[str, str] = {AGENT_HEADER_NAME: self.agent_name}

        if self.api_token:
            headers["Authorization"] = f"Bearer {self.api_token}"

        try:
            async with httpx.AsyncClient(
                timeout=self.timeout,
                transport=self._transport,
            ) as client:
                response = await client.request(
                    method=method.value,
                    url=f"{self.base_url}{path}",
                    params=params,
                    json=payload,
                    headers=headers,
                )
        except httpx.ConnectError as exc:
            raise BridgeApiError(
                status_code=503,
                code="BRIDGE_UNREACHABLE",
                message=(
                    f"Cannot reach Excel Bridge at {self.base_url}. "
                    "Start it first with: excel-bridge start --workbook <path>"
                ),
            ) from exc

        if response.is_error:
            raise _build_api_error(response)

        return response.json()

    async def get_workbook(self) -> dict[str, Any]:
        return await self.request(method=HttpMethod.GET, path="/workbook")

    async def get_workbook_status(self) -> dict[str, Any]:
        return await self.request(method=HttpMethod.GET, path="/workbook/status")

    async def get_sheets(self) -> list[dict[str, Any]]:
        return await self.request(method=HttpMethod.GET, path="/sheets")

    async def get_selection(self) -> dict[str, Any]:
        return await self.request(method=HttpMethod.GET, path="/selection")

    async def get_used_range(self, sheet: str) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.GET,
            path=f"{_encode_sheet_path(sheet)}/used-range",
        )

    async def find_cells(self, sheet: str, query: str) -> list[dict[str, Any]]:
        return await self.request(
            method=HttpMethod.GET,
            path=f"{_encode_sheet_path(sheet)}/find",
            params={"query": query},
        )

    async def read_range(
        self,
        *,
        sheet: str,
        address: str,
        include_formulas: bool = False,
    ) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.GET,
            path=_encode_range_path(sheet, address),
            params={"include_formulas": include_formulas},
        )

    async def write_range(
        self,
        *,
        sheet: str,
        address: str,
        values: list[list[Any]],
        expected_range_hash: str,
    ) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.PUT,
            path=_encode_range_path(sheet, address),
            payload={
                "values": values,
                "expected_range_hash": expected_range_hash,
            },
        )

    async def set_formula(
        self,
        *,
        sheet: str,
        address: str,
        formula: str,
        expected_range_hash: str,
    ) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.PUT,
            path=f"{_encode_range_path(sheet, address)}/formula",
            payload={
                "formula": formula,
                "expected_range_hash": expected_range_hash,
            },
        )

    async def clear_range(
        self,
        *,
        sheet: str,
        address: str,
        expected_range_hash: str,
    ) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.DELETE,
            path=_encode_range_path(sheet, address),
            payload={"expected_range_hash": expected_range_hash},
        )

    async def format_range(
        self,
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.PUT,
            path=f"{_encode_range_path(sheet, address)}/format",
            payload={"formatting": formatting.model_dump(mode="json", exclude_none=True)},
        )

    async def insert_rows(
        self,
        *,
        sheet: str,
        row: int,
        count: int = 1,
    ) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.POST,
            path=f"{_encode_sheet_path(sheet)}/rows",
            payload={"row": row, "count": count},
        )

    async def get_changes(self, since_revision: int = 0) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.GET,
            path="/changes",
            params={"since_revision": since_revision},
        )

    async def list_watched_ranges(self) -> list[dict[str, Any]]:
        return await self.request(method=HttpMethod.GET, path="/changes/watched")

    async def watch_range(self, sheet: str, address: str) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.POST,
            path="/changes/watched",
            payload={"sheet": sheet, "address": address},
        )

    async def unwatch_range(self, sheet: str, address: str) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.DELETE,
            path="/changes/watched",
            payload={"sheet": sheet, "address": address},
        )

    async def save(self) -> dict[str, Any]:
        return await self.request(method=HttpMethod.POST, path="/save")
