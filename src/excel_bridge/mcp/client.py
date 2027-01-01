"""HTTP client adapter used by the stdio MCP server."""

import os
from enum import StrEnum
from typing import Any
from urllib.parse import quote

import httpx

from excel_bridge.config import DEFAULT_BRIDGE_URL, ENV_BRIDGE_TOKEN, ENV_BRIDGE_URL
from excel_bridge.models.range import RangeFormatting


class HttpMethod(StrEnum):
    """HTTP methods used by the MCP-to-bridge client."""

    GET = "GET"
    PUT = "PUT"
    POST = "POST"
    DELETE = "DELETE"


def _encode_range_path(sheet: str, address: str) -> str:
    encoded_sheet = quote(sheet, safe="")
    encoded_address = quote(address, safe="")

    return f"/sheets/{encoded_sheet}/range/{encoded_address}"


class ExcelBridgeClient:
    """Thin async HTTP client forwarding MCP tool requests to the bridge API."""

    def __init__(
        self,
        *,
        base_url: str = DEFAULT_BRIDGE_URL,
        api_token: str | None = None,
        timeout: float = 30.0,
        transport: httpx.AsyncBaseTransport | None = None,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.api_token = api_token
        self.timeout = timeout
        self._transport = transport

    @classmethod
    def from_env(cls) -> "ExcelBridgeClient":
        """Build a client using EXCEL_BRIDGE_URL and EXCEL_BRIDGE_TOKEN."""
        return cls(
            base_url=os.getenv(ENV_BRIDGE_URL, DEFAULT_BRIDGE_URL),
            api_token=os.getenv(ENV_BRIDGE_TOKEN),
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
        headers: dict[str, str] = {}

        if self.api_token:
            headers["Authorization"] = f"Bearer {self.api_token}"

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
            response.raise_for_status()

            return response.json()

    async def get_workbook(self) -> dict[str, Any]:
        return await self.request(method=HttpMethod.GET, path="/workbook")

    async def get_sheets(self) -> list[dict[str, Any]]:
        return await self.request(method=HttpMethod.GET, path="/sheets")

    async def get_selection(self) -> dict[str, Any]:
        return await self.request(method=HttpMethod.GET, path="/selection")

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

    async def get_changes(self, since_revision: int = 0) -> dict[str, Any]:
        return await self.request(
            method=HttpMethod.GET,
            path="/changes",
            params={"since_revision": since_revision},
        )

    async def save(self) -> dict[str, Any]:
        return await self.request(method=HttpMethod.POST, path="/save")
