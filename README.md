# excel-agent-bridge

> Disclaimer: This is just for my personal use, I vibe-coded the project

Local macOS bridge connecting AI coding agents (Codex, Claude Code, Antigravity, or HTTP clients) to an already-open Microsoft Excel workbook while you continue editing Excel live.

See [SPEC.md](SPEC.md) for the full technical design.

## Prerequisites

- macOS with desktop Microsoft Excel installed
- Python 3.12+ and `uv`
- macOS Automation permission granted to your terminal for Microsoft Excel under **System Settings > Privacy & Security > Automation**

## Install

```bash
uv sync --extra dev
```

Verify that `xlwings` can see Microsoft Excel (with a disposable workbook open):

```bash
uv run python -c "import xlwings as xw; print(xw.apps)"
```

## Quick start

1. Open your `.xlsx` workbook in Microsoft Excel.
2. Start the local bridge in a terminal:

```bash
uv run excel-bridge start \
  --workbook "/absolute/path/to/accounting.xlsx" \
  --watch "Journal!A1:D50"
```

3. In another terminal, check status or print connection and MCP setup instructions:

```bash
uv run excel-bridge status
uv run excel-bridge info
```

4. Stop the bridge when finished (Excel and your workbook remain open):

```bash
uv run excel-bridge stop
```

To create a timestamped backup copy of the saved workbook:

```bash
uv run excel-bridge backup
```

## Connect AI agents via MCP

The MCP server runs as a stateless `stdio` process that talks to the running bridge on `http://127.0.0.1:8765/v1`. When `EXCEL_BRIDGE_TOKEN` is omitted, the MCP client automatically reads the active token from `~/.excel-bridge/token` (owner-only `0600`).

### Codex (`~/.codex/config.toml`)

```toml
[mcp_servers.excel_bridge]
command = "uv"
args = [
    "--directory",
    "/Users/macbookpro/projects/passion/xlsx-agent-bridge",
    "run",
    "python",
    "-m",
    "excel_bridge.mcp.server",
]

[mcp_servers.excel_bridge.env]
EXCEL_BRIDGE_URL = "http://127.0.0.1:8765/v1"
EXCEL_BRIDGE_AGENT = "codex"
```

### Claude Code

```bash
claude mcp add \
  --transport stdio \
  --scope user \
  --env EXCEL_BRIDGE_URL="http://127.0.0.1:8765/v1" \
  --env EXCEL_BRIDGE_AGENT="claude" \
  excel_bridge \
  -- uv \
  --directory /Users/macbookpro/projects/passion/xlsx-agent-bridge \
  run python -m excel_bridge.mcp.server
```

### Direct HTTP API

Read the active token from `~/.excel-bridge/token` (or pass `--show-token` to `excel-bridge info`):

```bash
TOKEN=$(cat ~/.excel-bridge/token)
curl -H "Authorization: Bearer $TOKEN" http://127.0.0.1:8765/v1/workbook
curl -H "Authorization: Bearer $TOKEN" "http://127.0.0.1:8765/v1/sheets/Journal/range/A1:D10?include_formulas=true"
```

## Development checks

```bash
uv run ruff check
uv run ruff format --check
uv run pytest
uv run pytest -m integration
```
