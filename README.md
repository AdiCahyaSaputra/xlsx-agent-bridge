# excel-agent-bridge

Local macOS service that connects AI coding agents (such as Codex, Claude Code, and Antigravity) to an already-open Microsoft Excel workbook through a serialized `xlwings` worker, a local FastAPI HTTP API, and a `stdio` MCP adapter.

See [SPEC.md](SPEC.md) for the complete architecture, API contract, concurrency model, and implementation milestones.

## Setup

```bash
uv sync --extra dev
```

Verify that `xlwings` can see a running Microsoft Excel instance (use a disposable test workbook):

```bash
uv run python -c "import xlwings as xw; print(xw.apps)"
```

## Development checks

```bash
uv run ruff check
uv run pytest
uv run pytest -m integration
uv run excel-bridge --help
```
