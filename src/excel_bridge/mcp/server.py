"""Stateless stdio MCP server exposing Excel bridge tools to AI agents."""

from collections.abc import Awaitable, Callable
from enum import StrEnum
from typing import Any

from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

from excel_bridge.mcp.client import BridgeApiError, ExcelBridgeClient
from excel_bridge.models.range import RangeFormatting


class McpTransport(StrEnum):
    """Supported MCP server transports."""

    STDIO = "stdio"


async def _run_tool[T](call: Callable[[], Awaitable[T]]) -> T:
    try:
        return await call()
    except BridgeApiError as exc:
        raise ToolError(str(exc)) from exc


def create_mcp_server(client: ExcelBridgeClient | None = None) -> MCPServer:
    """Build an MCPServer wired to the given HTTP bridge client."""
    bridge_client = client or ExcelBridgeClient.from_env()
    server = MCPServer("Excel Bridge")

    @server.tool()
    async def excel_get_workbook() -> dict[str, Any]:
        """Get metadata for the connected Excel workbook."""
        return await _run_tool(bridge_client.get_workbook)

    @server.tool()
    async def excel_get_sheets() -> list[dict[str, Any]]:
        """List worksheets in the connected Excel workbook."""
        return await _run_tool(bridge_client.get_sheets)

    @server.tool()
    async def excel_get_selection() -> dict[str, Any]:
        """Get the currently selected worksheet and range in Excel."""
        return await _run_tool(bridge_client.get_selection)

    @server.tool()
    async def excel_get_used_range(sheet: str) -> dict[str, Any]:
        """Get the populated range bounds for a worksheet."""
        return await _run_tool(lambda: bridge_client.get_used_range(sheet))

    @server.tool()
    async def excel_find_cells(sheet: str, query: str) -> list[dict[str, Any]]:
        """Search populated cells in a worksheet for case-insensitive matches."""
        return await _run_tool(lambda: bridge_client.find_cells(sheet, query))

    @server.tool()
    async def excel_read_range(
        *,
        sheet: str,
        address: str,
        include_formulas: bool = False,
    ) -> dict[str, Any]:
        """Read live values and optionally formulas from a range."""
        return await _run_tool(
            lambda: bridge_client.read_range(
                sheet=sheet,
                address=address,
                include_formulas=include_formulas,
            )
        )

    @server.tool()
    async def excel_write_range(
        *,
        sheet: str,
        address: str,
        values: list[list[Any]],
        expected_range_hash: str,
    ) -> dict[str, Any]:
        """Write a 2D block of values using optimistic concurrency."""
        return await _run_tool(
            lambda: bridge_client.write_range(
                sheet=sheet,
                address=address,
                values=values,
                expected_range_hash=expected_range_hash,
            )
        )

    @server.tool()
    async def excel_set_formula(
        *,
        sheet: str,
        address: str,
        formula: str,
        expected_range_hash: str,
    ) -> dict[str, Any]:
        """Set a formula on a target range using optimistic concurrency."""
        return await _run_tool(
            lambda: bridge_client.set_formula(
                sheet=sheet,
                address=address,
                formula=formula,
                expected_range_hash=expected_range_hash,
            )
        )

    @server.tool()
    async def excel_clear_range(
        *,
        sheet: str,
        address: str,
        expected_range_hash: str,
    ) -> dict[str, Any]:
        """Clear cell contents in a target range."""
        return await _run_tool(
            lambda: bridge_client.clear_range(
                sheet=sheet,
                address=address,
                expected_range_hash=expected_range_hash,
            )
        )

    @server.tool()
    async def excel_format_range(
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> dict[str, Any]:
        """Apply constrained formatting to a worksheet range."""
        return await _run_tool(
            lambda: bridge_client.format_range(
                sheet=sheet,
                address=address,
                formatting=formatting,
            )
        )

    @server.tool()
    async def excel_insert_rows(
        *,
        sheet: str,
        row: int,
        count: int = 1,
    ) -> dict[str, Any]:
        """Insert one or more rows at a 1-based row index."""
        return await _run_tool(lambda: bridge_client.insert_rows(sheet=sheet, row=row, count=count))

    @server.tool()
    async def excel_get_changes(since_revision: int = 0) -> dict[str, Any]:
        """Retrieve detected manual and bridge changes since a revision."""
        return await _run_tool(lambda: bridge_client.get_changes(since_revision))

    @server.tool()
    async def excel_watch_range(sheet: str, address: str) -> dict[str, Any]:
        """Register a worksheet range for live manual-edit polling."""
        return await _run_tool(lambda: bridge_client.watch_range(sheet, address))

    @server.tool()
    async def excel_unwatch_range(sheet: str, address: str) -> dict[str, Any]:
        """Stop polling a worksheet range for manual edits."""
        return await _run_tool(lambda: bridge_client.unwatch_range(sheet, address))

    @server.tool()
    async def excel_list_watched_ranges() -> list[dict[str, Any]]:
        """List worksheet ranges currently polled for manual edits."""
        return await _run_tool(bridge_client.list_watched_ranges)

    @server.tool()
    async def excel_save() -> dict[str, Any]:
        """Explicitly save the connected Excel workbook."""
        return await _run_tool(bridge_client.save)

    return server


def main() -> None:
    """Run the Excel Bridge MCP server over stdio."""
    server = create_mcp_server()
    server.run(transport=McpTransport.STDIO)


if __name__ == "__main__":
    main()
