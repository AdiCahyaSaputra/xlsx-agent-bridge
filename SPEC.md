# Excel agent bridge specification

- **Project name:** `excel-agent-bridge` (repository folder: `xlsx-agent-bridge`)
- **Platform:** macOS with desktop Microsoft Excel
- **Scope:** One explicitly selected, already-open workbook
- **Lifecycle:** Manual CLI startup, no UI
- **Source design chat:** [Inviting Excel Collaborators](https://chatgpt.com/share/6b374984-e8e8-83ee-b71a-02928b0e5a9e)

## Objective

Build a local macOS service that lets AI coding agents such as Codex, Claude Code, and Antigravity read and edit an already-open Microsoft Excel workbook while you continue editing in Excel.

Excel is the source of truth. The bridge interacts with the running Excel application through `xlwings` instead of modifying the `.xlsx` file on disk directly.

## 1. Architecture

One local bridge process owns all communication with Microsoft Excel. Both the MCP adapter and direct HTTP clients send requests to that same runtime.

```text
Codex, Claude Code, and other MCP clients
      |
      v
MCP server (stdio transport, thin adapter)
      |
      v
HTTP API (FastAPI on 127.0.0.1:8765/v1)  <-- Direct HTTP clients
      |
      v
Bridge runtime
  - OperationQueue (serialized execution)
  - RevisionManager (range hashes and revisions)
  - ChangeDetector (polling and change feed)
      |
      v
Dedicated Excel worker thread (all xlwings calls)
      |
      v
Microsoft Excel for macOS (one explicitly selected open workbook)
```

### Key architectural rule

The MCP adapter never connects to Excel directly and never owns workbook state. Routing MCP requests through the local HTTP runtime ensures that MCP and HTTP callers share one operation queue, one validation layer, and one conflict-detection path.

## 2. Technology stack

Use `uv` for Python dependency and environment management.

| Layer | Technology | Purpose |
| --- | --- | --- |
| Runtime | Python 3.12+ | Core language and runtime |
| Excel automation | `xlwings` | Communicate with the active macOS Excel instance |
| HTTP API | FastAPI | Local REST API |
| ASGI server | Uvicorn (`uvicorn[standard]`) | Serve the FastAPI app |
| Agent protocol | MCP Python SDK (`mcp[cli]`) | Expose tools over `stdio` |
| Validation | Pydantic | Request, response, and config schemas |
| HTTP client | `httpx` | Forward MCP tool calls to the HTTP runtime |
| Testing | `pytest`, `pytest-asyncio` | Unit and integration tests |
| Linting and formatting | `ruff` | Code formatting and static checks |

Target `pyproject.toml`:

```toml
[project]
name = "excel-agent-bridge"
version = "0.1.0"
requires-python = ">=3.12"
dependencies = [
    "xlwings",
    "fastapi",
    "uvicorn[standard]",
    "mcp[cli]",
    "pydantic",
    "httpx",
]

[project.optional-dependencies]
dev = [
    "pytest",
    "pytest-asyncio",
    "ruff",
]

[project.scripts]
excel-bridge = "excel_bridge.cli:main"
```

Pin tested dependency versions in `uv.lock` before distributing the package.

## 3. Repository layout

```text
xlsx-agent-bridge/
├── SPEC.md
├── pyproject.toml
├── uv.lock
├── README.md
├── .gitignore
├── src/
│   └── excel_bridge/
│       ├── __init__.py
│       ├── cli.py
│       ├── config.py
│       ├── runtime.py
│       ├── core/
│       │   ├── worker.py
│       │   ├── operation_queue.py
│       │   ├── revision.py
│       │   ├── change_detector.py
│       │   └── workbook_session.py
│       ├── excel/
│       │   ├── adapter.py
│       │   ├── reader.py
│       │   ├── writer.py
│       │   ├── formatter.py
│       │   └── serializer.py
│       ├── api/
│       │   ├── app.py
│       │   ├── dependencies.py
│       │   └── routes/
│       │       ├── workbook.py
│       │       ├── sheets.py
│       │       ├── ranges.py
│       │       └── changes.py
│       ├── mcp/
│       │   ├── server.py
│       │   └── client.py
│       └── models/
│           ├── common.py
│           ├── workbook.py
│           ├── range.py
│           └── changes.py
└── tests/
    ├── unit/
    ├── integration/
    └── fixtures/
```

### Package boundaries

- `excel/`: Direct `xlwings` operations and value serialization.
- `core/`: Runtime orchestration, worker thread, operation queue, revisions, and polling.
- `api/`: FastAPI application, auth dependency, and route handlers.
- `mcp/`: Thin `stdio` MCP server and HTTP client wrapper.
- `models/`: Shared Pydantic request, response, and event schemas.

Keep business logic out of FastAPI route handlers and MCP tool functions.

## 4. Excel connection and workbook lifecycle

The bridge attaches only to an already-open workbook matching an explicit file path. It must never create a new workbook or silently open a file from disk.

### Startup command

```bash
excel-bridge start \
  --workbook "/Users/adi/Documents/accounting.xlsx" \
  --host 127.0.0.1 \
  --port 8765
```

### Expected startup sequence

1. Parse CLI arguments and validate the target workbook path.
2. Acquire a singleton lock so only one bridge instance controls the workbook.
3. Find a running Microsoft Excel application.
4. Locate the open workbook matching the resolved absolute path.
5. Verify that the workbook is accessible.
6. Bind the workbook to a single `WorkbookSession`.
7. Start the `ExcelWorker` thread.
8. Start the `ChangeDetector`.
9. Start the FastAPI server.

If the target workbook is not open, exit with a clear error. Do not fall back to `xw.Book()`, which can attach to or open an unintended workbook.

### Core interfaces

`src/excel_bridge/core/workbook_session.py`:

```python
from dataclasses import dataclass
from pathlib import Path
import xlwings as xw


@dataclass
class WorkbookSession:
    workbook: xw.Book
    workbook_path: Path
    session_id: str

    @property
    def name(self) -> str:
        return self.workbook.name

    @property
    def sheets(self) -> list[str]:
        return [sheet.name for sheet in self.workbook.sheets]
```

`src/excel_bridge/excel/adapter.py`:

```python
from pathlib import Path
import xlwings as xw


class ExcelAdapter:
    def connect(self, workbook_path: Path) -> xw.Book:
        target = workbook_path.resolve()

        for app in xw.apps:
            for book in app.books:
                current = Path(book.fullname).resolve()
                if current == target:
                    return book

        raise RuntimeError(f"Workbook is not open: {target}")
```

Handle these edge cases in the adapter and session layer:

- Unsaved workbooks whose `fullname` is not a resolved filesystem path.
- Duplicate workbook names across different directories.
- Inaccessible workbooks or missing macOS Automation permission.
- Excel quitting or the user closing the workbook during an active session.

## 5. Concurrency model

Excel automation on macOS relies on AppleScript inter-process communication. A single dedicated worker thread must execute every `xlwings` call, including reads, writes, formula updates, and saves.

HTTP handlers and MCP callers submit work to the queue and never touch `xlwings` objects directly.

### Worker interface

`src/excel_bridge/core/worker.py`:

```python
from concurrent.futures import Future
from queue import Queue
from threading import Thread
from typing import Any, Callable


class ExcelWorker:
    def __init__(self) -> None:
        self.queue: Queue = Queue()
        self.thread = Thread(target=self._run, daemon=True)

    def start(self) -> None:
        self.thread.start()

    def submit(self, operation: Callable[..., Any], *args: Any, **kwargs: Any) -> Future:
        future: Future = Future()
        self.queue.put((future, operation, args, kwargs))
        return future

    def _run(self) -> None:
        while True:
            future, operation, args, kwargs = self.queue.get()
            try:
                if future.set_running_or_notify_cancel():
                    result = operation(*args, **kwargs)
                    future.set_result(result)
            except Exception as exc:
                future.set_exception(exc)
            finally:
                self.queue.task_done()
```

### Queue interface

`src/excel_bridge/core/operation_queue.py`:

```python
import asyncio
from typing import Any, Callable


class OperationQueue:
    def __init__(self, worker: ExcelWorker) -> None:
        self.worker = worker

    async def execute(self, operation: Callable[..., Any], *args: Any, **kwargs: Any) -> Any:
        future = self.worker.submit(operation, *args, **kwargs)
        return await asyncio.wrap_future(future)
```

### Required runtime controls

- Enforce a bounded queue size (`max_queue_size`).
- Enforce per-operation timeouts (`operation_timeout`).
- Assign an operation ID to each queued request.
- Classify automation, timeout, and disconnection errors consistently.
- Support graceful shutdown that drains pending operations without closing Excel.
- Do not abort an in-flight Excel write when an HTTP client disconnects; let the worker finish and record the actual outcome.

## 6. Excel operations and serialization

These interfaces define the contract between the runtime and `xlwings`.

### Reader

`src/excel_bridge/excel/reader.py`:

```python
class ExcelReader:
    def __init__(self, session: WorkbookSession) -> None:
        self.session = session

    def get_workbook(self) -> dict: ...
    def get_sheets(self) -> list[dict]: ...
    def get_selection(self) -> dict: ...
    def get_used_range(self, sheet: str) -> dict: ...
    def read_range(self, sheet: str, address: str, include_formulas: bool = False) -> dict: ...
    def find_cells(self, sheet: str, query: str) -> list[dict]: ...
```

### Writer

`src/excel_bridge/excel/writer.py`:

```python
class ExcelWriter:
    def __init__(self, session: WorkbookSession) -> None:
        self.session = session

    def write_range(self, sheet: str, address: str, values: list) -> dict: ...
    def set_formula(self, sheet: str, address: str, formula: str) -> dict: ...
    def clear_range(self, sheet: str, address: str) -> dict: ...
    def insert_rows(self, sheet: str, row: int, count: int = 1) -> dict: ...
    def format_range(self, sheet: str, address: str, formatting: dict) -> dict: ...
    def save(self) -> dict: ...
```

Use Excel's rectangular range model. Keep evaluated values (`rng.value`) and formulas (`rng.formula`) in separate response fields:

```python
def read_range(self, sheet: str, address: str, include_formulas: bool = False) -> dict:
    ws = self.session.workbook.sheets[sheet]
    rng = ws.range(address)
    return {
        "sheet": sheet,
        "address": address,
        "values": rng.value,
        "formulas": rng.formula if include_formulas else None,
    }
```

### Value serialization

`src/excel_bridge/excel/serializer.py` must normalize values that are not directly JSON-serializable:

- `datetime` and `date`: serialize as ISO 8601 strings.
- `Decimal`: serialize deterministically.
- `None`: serialize as JSON `null`.
- `NaN` and infinity: normalize explicitly instead of emitting non-standard JSON.
- Excel error values (such as `#DIV/0!`, `#REF!`, `#N/A`): serialize using a structured error object.
- Nested lists and tuples: normalize to rectangular 2D JSON arrays.

## 7. HTTP API specification

Base URL: `http://127.0.0.1:8765/v1`

All endpoints require `Authorization: Bearer <token>`.

### Workbook endpoints

| Method | Endpoint | Description |
| --- | --- | --- |
| `GET` | `/workbook` | Current workbook metadata |
| `GET` | `/workbook/status` | Connection and save status |
| `GET` | `/sheets` | Worksheet list |
| `GET` | `/selection` | Active Excel selection |
| `POST` | `/save` | Save the active workbook |

### Range and change endpoints

| Method | Endpoint | Description |
| --- | --- | --- |
| `GET` | `/sheets/{sheet}/range/{address}` | Read range values (query: `include_formulas=false`) |
| `PUT` | `/sheets/{sheet}/range/{address}` | Write range values |
| `GET` | `/sheets/{sheet}/range/{address}/formulas` | Read range formulas |
| `PUT` | `/sheets/{sheet}/range/{address}/formula` | Set a formula |
| `DELETE` | `/sheets/{sheet}/range/{address}` | Clear range contents |
| `PUT` | `/sheets/{sheet}/range/{address}/format` | Apply constrained formatting |
| `POST` | `/sheets/{sheet}/rows` | Insert rows |
| `GET` | `/changes` | Retrieve detected changes (query: `since_revision`) |

### Example requests and responses

Read a range (`GET /v1/sheets/Journal/range/A1:D5?include_formulas=false`):

```json
{
  "sheet": "Journal",
  "address": "A1:D5",
  "values": [
    ["Date", "Description", "Debit", "Credit"],
    ["2027-01-01", "Cash", 1000000, null]
  ],
  "formulas": null,
  "range_hash": "sha256:...",
  "revision": 15
}
```

Write values (`PUT /v1/sheets/Journal/range/A2`):

```json
{
  "values": [
    ["2027-01-01", "Cash", 1000000, 0]
  ],
  "expected_range_hash": "sha256:..."
}
```

Write response:

```json
{
  "success": true,
  "sheet": "Journal",
  "address": "A2",
  "revision": 16,
  "range_hash": "sha256:..."
}
```

Set a formula (`PUT /v1/sheets/Journal/range/E2/formula`):

```json
{
  "formula": "=C2-D2",
  "expected_range_hash": "sha256:..."
}
```

### Standard error responses

| HTTP status | Error code | Meaning |
| --- | --- | --- |
| `400` | `INVALID_RANGE` | Invalid Excel range address |
| `401` | `UNAUTHORIZED` | Missing or invalid bearer token |
| `404` | `SHEET_NOT_FOUND` | Worksheet does not exist |
| `409` | `REVISION_CONFLICT` | Target range changed since it was read |
| `409` | `WORKBOOK_NOT_CONNECTED` | Bound workbook is no longer connected |
| `422` | `INVALID_PAYLOAD` | Request payload failed validation |
| `503` | `EXCEL_UNAVAILABLE` | Excel automation is unavailable |
| `504` | `OPERATION_TIMEOUT` | Queued operation exceeded timeout |

For workbook disconnections, distinguish in error details and logs between Excel quitting, the workbook closing, and the workbook becoming inaccessible.

## 8. Revision tracking and conflict detection

Use range-level optimistic concurrency instead of relying only on a global workbook revision. Edits to disjoint ranges (such as `A1` and `Z100`) must not conflict.

### Range hash

Compute a SHA-256 hash over canonical JSON containing both normalized `values` and `formulas`:

```json
{
  "values": [
    ["Cash", 1000000]
  ],
  "formulas": [
    ["Cash", 1000000]
  ]
}
```

Every range read returns its `range_hash` and the current global `revision`. Every mutating range call supplies `expected_range_hash`:

1. Read the current target range inside the worker thread.
2. Compute its current `range_hash`.
3. If the hash differs from `expected_range_hash`, reject with `409 REVISION_CONFLICT`.
4. If the hashes match, execute the write and advance the global revision.

Global revisions order the change feed. Range hashes prevent stale writes.

### Revision manager interface

`src/excel_bridge/core/revision.py`:

```python
class RevisionManager:
    def get_revision(self) -> int: ...
    def get_range_hash(self, sheet: str, address: str) -> str: ...
    def validate_write(self, expected_hash: str, actual_hash: str) -> bool: ...
    def record_change(self, operation_id: str, sheet: str, address: str) -> int: ...
```

### Residual race caveat

Excel does not provide an atomic compare-and-swap lock against manual edits in the desktop UI. A manual edit occurring in the brief window between the hash check and the write can still race with the write. Minimize that window, keep all bridge operations serialized in the worker thread, and document the limitation.

## 9. Live change detection

macOS Excel automation does not provide a reliable cell-change event stream. Use polling over explicitly registered watched ranges for the MVP.

### Defaults

| Setting | Default |
| --- | --- |
| Poll interval | `1.0` second |
| Debounce | `300` ms |
| Max change-feed history | `1,000` events |
| Initial watched ranges | Explicitly registered ranges only |
| Snapshot source | Live Excel via worker queue |

Do not hash an entire large workbook on every poll cycle.

### Change detector interface

`src/excel_bridge/core/change_detector.py`:

```python
class ChangeDetector:
    def register_range(self, sheet: str, address: str) -> None: ...
    def unregister_range(self, sheet: str, address: str) -> None: ...
    def poll(self) -> list[dict]: ...
    def get_changes(self, since_revision: int) -> list[dict]: ...
```

### Change event format

```json
{
  "revision": 17,
  "source": "manual",
  "sheet": "Journal",
  "address": "B5",
  "timestamp": "2027-01-01T13:30:00+07:00"
}
```

Use `"source": "bridge"` for edits initiated through the bridge and `"source": "manual"` for edits detected in Excel outside the bridge. In v1, change detection may report the watched range address without pinpointing individual modified cells.

Expose changes through `GET /v1/changes?since_revision=15`. Server-Sent Events can be added later without changing the underlying feed.

## 10. MCP adapter

Run the MCP server as a separate lightweight process over `stdio`. Each AI client launches its own MCP process, and all of them talk to the single running HTTP runtime.

### Initial MCP tool set

| MCP tool | Parameters |
| --- | --- |
| `excel_get_workbook` | None |
| `excel_get_sheets` | None |
| `excel_get_selection` | None |
| `excel_read_range` | `sheet`, `address`, `include_formulas` |
| `excel_write_range` | `sheet`, `address`, `values`, `expected_range_hash` |
| `excel_set_formula` | `sheet`, `address`, `formula`, `expected_range_hash` |
| `excel_clear_range` | `sheet`, `address`, `expected_range_hash` |
| `excel_format_range` | `sheet`, `address`, `formatting` |
| `excel_get_changes` | `since_revision` |
| `excel_save` | None |

Constrain `excel_format_range` to an explicit Pydantic formatting schema. Never accept arbitrary Python or AppleScript.

### Representative adapter pattern

`src/excel_bridge/mcp/server.py`:

```python
import os
from urllib.parse import quote
import httpx
from mcp.server.fastmcp import FastMCP

BASE_URL = os.getenv("EXCEL_BRIDGE_URL", "http://127.0.0.1:8765/v1")
API_TOKEN = os.getenv("EXCEL_BRIDGE_TOKEN")

mcp = FastMCP("Excel Bridge")


async def request(
    method: str,
    path: str,
    *,
    params: dict | None = None,
    payload: dict | None = None,
) -> dict:
    headers = {}
    if API_TOKEN:
        headers["Authorization"] = f"Bearer {API_TOKEN}"

    async with httpx.AsyncClient(timeout=30.0) as client:
        response = await client.request(
            method,
            f"{BASE_URL}{path}",
            params=params,
            json=payload,
            headers=headers,
        )
        response.raise_for_status()
        return response.json()


@mcp.tool()
async def excel_get_workbook() -> dict:
    """Get metadata for the connected workbook."""
    return await request("GET", "/workbook")


@mcp.tool()
async def excel_get_sheets() -> dict:
    """List worksheets in the connected workbook."""
    return await request("GET", "/sheets")


@mcp.tool()
async def excel_read_range(
    sheet: str,
    address: str,
    include_formulas: bool = False,
) -> dict:
    """Read values and optionally formulas from a range."""
    encoded_sheet = quote(sheet, safe="")
    encoded_address = quote(address, safe="")
    return await request(
        "GET",
        f"/sheets/{encoded_sheet}/range/{encoded_address}",
        params={"include_formulas": include_formulas},
    )


@mcp.tool()
async def excel_write_range(
    sheet: str,
    address: str,
    values: list,
    expected_range_hash: str,
) -> dict:
    """Write values using optimistic concurrency."""
    encoded_sheet = quote(sheet, safe="")
    encoded_address = quote(address, safe="")
    return await request(
        "PUT",
        f"/sheets/{encoded_sheet}/range/{encoded_address}",
        payload={
            "values": values,
            "expected_range_hash": expected_range_hash,
        },
    )


@mcp.tool()
async def excel_save() -> dict:
    """Save the connected workbook."""
    return await request("POST", "/save")


if __name__ == "__main__":
    mcp.run(transport="stdio")
```

Always pass `include_formulas` as a query parameter on `GET` requests (never as a request body) and URL-encode worksheet names and range addresses in URL paths.

### Client configuration

Codex (`~/.codex/config.toml`):

```toml
[mcp_servers.excel_bridge]
command = "uv"
args = [
    "--directory",
    "/absolute/path/to/xlsx-agent-bridge",
    "run",
    "python",
    "-m",
    "excel_bridge.mcp.server",
]

[mcp_servers.excel_bridge.env]
EXCEL_BRIDGE_URL = "http://127.0.0.1:8765/v1"
EXCEL_BRIDGE_TOKEN = "your-local-token"
```

Claude Code:

```bash
claude mcp add \
  --transport stdio \
  --scope user \
  --env EXCEL_BRIDGE_URL=http://127.0.0.1:8765/v1 \
  --env EXCEL_BRIDGE_TOKEN=your-local-token \
  excel_bridge \
  -- uv \
  --directory /absolute/path/to/xlsx-agent-bridge \
  run python -m excel_bridge.mcp.server
```

Generate a random bearer token at startup or initialization and never commit tokens to Git.

## 11. Runtime and CLI

Control the bridge from the terminal with no UI.

### Commands

```bash
excel-bridge start --workbook "/path/to/accounting.xlsx"
excel-bridge status
excel-bridge stop
excel-bridge info
```

### Shutdown behavior

On shutdown signal:

1. Stop accepting new HTTP requests.
2. Drain pending operations in the queue.
3. Release bridge handles and the singleton lock.
4. Leave Microsoft Excel and the user's workbook open.

### Configuration model

`src/excel_bridge/config.py`:

```python
from pydantic import BaseModel


class BridgeConfig(BaseModel):
    host: str = "127.0.0.1"
    port: int = 8765

    poll_interval: float = 1.0
    debounce_ms: int = 300

    max_queue_size: int = 100
    operation_timeout: float = 30.0

    max_range_cells: int = 10000
    max_change_history: int = 1000
```

## 12. Security and operational safeguards

Treat every connected AI agent as an untrusted local client.

| Safeguard | Implementation |
| --- | --- |
| Local-only access | Bind to `127.0.0.1` by default |
| Authentication | Random bearer token required on every request |
| Input validation | Strict Pydantic request models |
| Range limits | Reject reads or writes exceeding `max_range_cells` |
| Code safety | No `eval()`, arbitrary Python, or raw AppleScript execution |
| Write safety | Require `expected_range_hash` on range mutations |
| Save safety | Never auto-save after cell edits; save only on explicit `POST /save` |
| Audit logging | Structured local logs with agent identity, operation, target range, timestamp, and outcome |
| Secret hygiene | Never write the bearer token to logs or Git |

Additional rules:

- Do not expose filesystem access through MCP.
- Do not let agents open or switch to arbitrary workbooks.
- Validate worksheet names and range addresses against the bound workbook.
- Require explicit confirmation for destructive operations.
- Rely on Excel's native file handling for backups initially; add explicit backup commands later with care around open workbook state.

## 13. Testing strategy and acceptance criteria

Separate Excel-free unit tests from live Excel integration tests.

### Unit tests (no Microsoft Excel required)

- Request payload validation
- Range address validation and cell-count limits
- Value and error serialization
- Canonical range hashing
- Revision tracking
- Operation queue ordering, bounds, and timeouts
- Optimistic conflict detection
- Bearer-token authentication

### Integration tests (running Microsoft Excel with a disposable workbook)

| Scenario | Expected result |
| --- | --- |
| Connect to open workbook | Attaches to the matching workbook |
| Read `A1:B5` | Returns live cell values |
| Write `A1` | Excel window updates immediately |
| Set formula | Excel evaluates the formula |
| Manual cell edit | Change detector records a `"manual"` change |
| Two simultaneous writes | Worker executes both sequentially |
| Stale range hash | API returns HTTP `409 REVISION_CONFLICT` |
| Workbook closed manually | Bridge reports `WORKBOOK_NOT_CONNECTED` |
| Explicit save | Excel saves the bound workbook |
| Agent disconnect | Bridge continues running cleanly |

### MVP acceptance checklist

- [x] Attach to an already-open Excel workbook
- [x] Read cell values and formulas
- [x] Write values and formulas into the active workbook
- [x] Display agent edits immediately in Excel
- [x] Detect manual changes in registered watched ranges
- [x] Prevent stale writes using range hashes
- [x] Connect Codex through MCP
- [x] Connect Claude Code through MCP
- [x] Expose the same operations over HTTP
- [x] Serialize all Excel automation operations through one worker thread
- [x] Handle Excel closing or becoming unavailable
- [x] Save only when explicitly requested

## 14. Implementation milestones

Build the bridge in six sequential milestones.

1. **Milestone 1: Excel connectivity.** Implement `ExcelAdapter`, `WorkbookSession`, `ExcelReader`, and `ExcelWriter`. Verify that modifying a cell from Python updates an already-open macOS Excel window immediately.
2. **Milestone 2: Runtime and concurrency.** Implement `ExcelWorker`, `OperationQueue`, `RevisionManager`, and session lifecycle handling. Verify simultaneous reads and writes serialize cleanly.
3. **Milestone 3: HTTP API.** Implement the FastAPI app, workbook and range endpoints, bearer-token authentication, and standard error responses.
4. **Milestone 4: MCP integration.** Implement the `stdio` MCP server, all initial MCP tools, the `httpx` client adapter, and client configs for Codex and Claude Code.
5. **Milestone 5: Synchronization.** Implement watched range registration, change polling, revision tracking, optimistic conflict detection, and change history.
6. **Milestone 6: Hardening.** Implement graceful shutdown, disconnection recovery, structured audit logging, backup strategy, and live integration tests.

## 15. Initial setup commands

Run from the repository root on macOS:

```bash
uv init --package
uv add xlwings fastapi "uvicorn[standard]" "mcp[cli]" pydantic httpx
uv add --dev pytest pytest-asyncio ruff
```

Verify macOS Excel automation with a disposable open workbook:

```bash
uv run python -c "import xlwings as xw; print(xw.apps)"
```

Ensure Microsoft Excel is running and macOS has granted Automation permission to your terminal or Python process under **System Settings > Privacy & Security > Automation**. Always test against a disposable workbook rather than a production spreadsheet.

## 16. Locked decisions and caveats

| Decision | Choice |
| --- | --- |
| Runtime | Python 3.12+ |
| Excel integration | `xlwings` |
| Workbook ownership | One explicitly selected open workbook |
| Excel automation | Dedicated worker thread |
| HTTP framework | FastAPI on `127.0.0.1:8765` |
| Agent protocol | MCP over `stdio` |
| Secondary interface | HTTP REST |
| Concurrency | Single serialized operation queue |
| Conflict detection | Optimistic SHA-256 range hashes |
| Change detection | 1-second polling of registered ranges |
| Startup lifecycle | Manual CLI |
| UI | None |
| Persistence | Active Excel workbook |
| Automatic saving | Disabled |

### Implementation caveats

- Excel automation is not a true multi-user collaboration protocol. A narrow race window remains between a manual edit in Excel and an agent write.
- Polling at a 1-second interval is not instantaneous and depends on Excel automation latency.
- MCP adapters must stay stateless with respect to Excel; only the HTTP runtime interacts with the workbook.

## 17. Definition of done

With a disposable workbook such as `accounting.xlsx` open on the `Journal` sheet:

1. An agent connected through MCP adds a `SUM` formula in `C4`, and the formula and calculated total appear immediately in the open Excel window.
2. You manually edit a transaction amount in Excel, and the bridge detects the manual change on the next poll cycle and records it in the change feed.
