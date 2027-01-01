"""Terminal CLI for starting and managing the local Excel bridge."""

import argparse
import asyncio
import os
import signal
import sys
import time
from collections.abc import Sequence
from datetime import UTC, datetime
from enum import StrEnum
from pathlib import Path

import httpx
import uvicorn

from excel_bridge.api.app import create_app
from excel_bridge.config import (
    DEFAULT_API_PREFIX,
    DEFAULT_HOST,
    DEFAULT_PORT,
    ENV_BRIDGE_TOKEN,
    BridgeConfig,
    get_state_dir,
)
from excel_bridge.core.lifecycle import (
    AuditLogger,
    BridgeStateRecord,
    SingletonLock,
    create_workbook_backup,
    generate_api_token,
    is_process_alive,
    read_state_file,
    read_token_file,
    remove_state_file,
    remove_token_file,
    write_state_file,
    write_token_file,
)
from excel_bridge.excel.serializer import parse_range_address
from excel_bridge.models.common import BridgeError, ErrorCode
from excel_bridge.runtime import BridgeRuntime


class CliCommand(StrEnum):
    """Top-level CLI subcommands defined by the specification."""

    START = "start"
    STATUS = "status"
    STOP = "stop"
    INFO = "info"
    BACKUP = "backup"


def parse_watch_spec(raw: str) -> tuple[str, str]:
    """Parse a 'SheetName!A1:D10' watch expression into (sheet, normalized_address)."""
    sheet, separator, address = raw.partition("!")
    sheet_name = sheet.strip()
    is_invalid = not separator or not sheet_name or not address.strip()

    if is_invalid:
        raise BridgeError(
            code=ErrorCode.INVALID_RANGE,
            message=f"Invalid --watch range '{raw}'. Expected format: SheetName!A1:D10",
        )

    bounds = parse_range_address(address)

    return sheet_name, bounds.normalized_address


def build_parser() -> argparse.ArgumentParser:
    """Build the argument parser for the excel-bridge CLI."""
    parser = argparse.ArgumentParser(
        prog="excel-bridge",
        description="Local macOS bridge connecting AI agents to a live Microsoft Excel workbook.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    start_parser = subparsers.add_parser(
        CliCommand.START,
        help="Attach to an already-open Excel workbook and start the HTTP bridge.",
    )
    start_parser.add_argument(
        "--workbook",
        type=Path,
        required=True,
        help="Absolute or relative path to an already-open .xlsx workbook.",
    )
    start_parser.add_argument(
        "--host",
        default=DEFAULT_HOST,
        help=f"Bind address for the local HTTP server (default: {DEFAULT_HOST}).",
    )
    start_parser.add_argument(
        "--port",
        type=int,
        default=DEFAULT_PORT,
        help=f"Port for the local HTTP server (default: {DEFAULT_PORT}).",
    )
    start_parser.add_argument(
        "--poll-interval",
        type=float,
        default=1.0,
        help="Seconds between watched-range manual-edit polls (default: 1.0).",
    )
    start_parser.add_argument(
        "--watch",
        action="append",
        default=[],
        metavar="SHEET!RANGE",
        help="Register a watched range at startup (repeatable, e.g. Journal!A1:D50).",
    )

    subparsers.add_parser(
        CliCommand.STATUS,
        help="Check whether a local bridge instance is running.",
    )
    subparsers.add_parser(
        CliCommand.STOP,
        help="Gracefully stop the running bridge without closing Excel.",
    )

    info_parser = subparsers.add_parser(
        CliCommand.INFO,
        help="Display connection details and MCP client config for the running bridge.",
    )
    info_parser.add_argument(
        "--show-token",
        action="store_true",
        help="Display the active bearer token instead of a redacted placeholder.",
    )

    backup_parser = subparsers.add_parser(
        CliCommand.BACKUP,
        help="Create a timestamped backup copy of the bound workbook.",
    )
    backup_parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help=(
            "Directory to store the backup file (default: .excel-bridge-backups next to workbook)."
        ),
    )
    backup_parser.add_argument(
        "--force",
        action="store_true",
        help="Copy the on-disk file even if Excel currently has unsaved edits.",
    )

    return parser


def _query_live_status(state: BridgeStateRecord, token: str | None) -> dict | None:
    headers = {"Authorization": f"Bearer {token}"} if token else {}

    try:
        response = httpx.get(
            f"{state.base_url}/workbook/status",
            headers=headers,
            timeout=3.0,
        )
        if response.is_success:
            return response.json()
    except httpx.HTTPError:
        return None

    return None


def _run_start(args: argparse.Namespace) -> int:
    workbook_path = args.workbook.expanduser().resolve()

    if not workbook_path.is_file():
        print(f"Error: workbook file does not exist: {workbook_path}", file=sys.stderr)
        return 1

    watched_specs = [parse_watch_spec(item) for item in args.watch]
    config = BridgeConfig(
        host=args.host,
        port=args.port,
        poll_interval=args.poll_interval,
    )
    state_dir = get_state_dir()
    lock = SingletonLock(state_dir / "bridge.lock")
    lock.acquire()

    token = os.getenv(ENV_BRIDGE_TOKEN) or generate_api_token()
    token_path = write_token_file(state_dir, token)
    audit_logger = AuditLogger(state_dir / "audit.jsonl", secret_token=token)
    runtime = BridgeRuntime(
        workbook_path=workbook_path,
        config=config,
        api_token=token,
    )

    async def serve() -> None:
        await runtime.start()

        try:
            for sheet_name, address in watched_specs:
                await runtime.register_watched_range(sheet_name, address)

            assert runtime.session is not None
            base_url = f"http://{config.host}:{config.port}{DEFAULT_API_PREFIX}"
            record = BridgeStateRecord(
                pid=os.getpid(),
                host=config.host,
                port=config.port,
                base_url=base_url,
                workbook_path=str(workbook_path),
                workbook_name=runtime.session.name,
                session_id=runtime.session.session_id,
                started_at=datetime.now(UTC),
            )
            write_state_file(state_dir, record)

            print(f"Excel Bridge running at {base_url}")
            print(f"Workbook: {runtime.session.name} ({workbook_path})")
            print(f"Token stored at: {token_path} (permissions 0600)")
            print(f"Audit log: {state_dir / 'audit.jsonl'}")

            if watched_specs:
                watched_label = ", ".join(f"{s}!{a}" for s, a in watched_specs)
                print(f"Watched ranges: {watched_label}")

            print("Run 'excel-bridge info' in another terminal for Codex/Claude MCP config.")
            print("Press Ctrl+C to stop (Microsoft Excel and your workbook stay open).")

            app = create_app(
                runtime=runtime,
                api_token=token,
                audit_logger=audit_logger,
                manage_runtime=False,
            )
            uvicorn_config = uvicorn.Config(
                app=app,
                host=config.host,
                port=config.port,
                log_level="warning",
            )
            server = uvicorn.Server(uvicorn_config)
            server.install_signal_handlers = lambda: None  # type: ignore[method-assign]
            loop = asyncio.get_running_loop()

            def request_shutdown() -> None:
                server.should_exit = True

            for sig in (signal.SIGINT, signal.SIGTERM):
                loop.add_signal_handler(sig, request_shutdown)

            try:
                await server.serve()
            finally:
                for sig in (signal.SIGINT, signal.SIGTERM):
                    loop.remove_signal_handler(sig)
        finally:
            await runtime.stop()
            remove_state_file(state_dir)
            remove_token_file(state_dir)
            lock.release()

    try:
        asyncio.run(serve())
    finally:
        remove_state_file(state_dir)
        remove_token_file(state_dir)
        lock.release()

    return 0


def _run_status() -> int:
    state_dir = get_state_dir()
    state = read_state_file(state_dir)

    if state is None:
        print("Status: stopped (no active excel-bridge state found).")
        return 1

    if not is_process_alive(state.pid):
        print(f"Status: stopped (stale state for PID {state.pid}).")
        return 1

    token = read_token_file(state_dir)
    live = _query_live_status(state, token)
    print(f"Status: running (PID {state.pid})")
    print(f"API URL: {state.base_url}")
    print(f"Workbook: {state.workbook_name} ({state.workbook_path})")

    if live is not None:
        print(f"Workbook connection: {live.get('status')}")
        print(f"Saved: {live.get('saved')}")
        print(f"Revision: {live.get('revision')}")

        if live.get("disconnection_reason"):
            print(f"Disconnection reason: {live['disconnection_reason']}")
    else:
        print("Workbook connection: unreachable over HTTP")

    return 0


def _run_stop() -> int:
    state_dir = get_state_dir()
    state = read_state_file(state_dir)

    if state is None:
        print("No running excel-bridge instance found.")
        return 1

    if not is_process_alive(state.pid):
        remove_state_file(state_dir)
        remove_token_file(state_dir)
        print(f"Cleaned up stale state for stopped PID {state.pid}.")
        return 0

    os.kill(state.pid, signal.SIGTERM)
    deadline = time.monotonic() + 10.0

    while time.monotonic() < deadline:
        if not is_process_alive(state.pid):
            print(f"Stopped excel-bridge (PID {state.pid}). Microsoft Excel was left open.")
            return 0

        time.sleep(0.1)

    print(f"Timed out waiting for PID {state.pid} to stop.", file=sys.stderr)

    return 1


def _run_info(show_token: bool) -> int:
    state_dir = get_state_dir()
    state = read_state_file(state_dir)
    is_running = state is not None and is_process_alive(state.pid)

    if not is_running:
        print("No running excel-bridge instance found. Start one with:")
        print('  excel-bridge start --workbook "/path/to/workbook.xlsx"')
        return 1

    assert state is not None
    token = read_token_file(state_dir)
    has_visible_token = show_token and bool(token)
    display_token = token if has_visible_token else "<reads automatically from token file>"
    project_dir = Path(__file__).resolve().parents[2]
    mcp_args = (
        f'args = ["--directory", "{project_dir}", "run", "python", "-m", "excel_bridge.mcp.server"]'
    )

    print(f"Bridge URL:   {state.base_url}")
    print(f"PID:          {state.pid}")
    print(f"Session ID:   {state.session_id}")
    print(f"Workbook:     {state.workbook_name} ({state.workbook_path})")
    print(f"Token file:   {state_dir / 'token'}")
    print(f"Audit log:    {state_dir / 'audit.jsonl'}")

    if has_visible_token:
        print(f"Bearer token: {token}")

    print("\nCodex (~/.codex/config.toml):")
    print("[mcp_servers.excel_bridge]")
    print('command = "uv"')
    print(mcp_args)
    print("[mcp_servers.excel_bridge.env]")
    print(f'EXCEL_BRIDGE_URL = "{state.base_url}"')
    print('EXCEL_BRIDGE_AGENT = "codex"')

    if has_visible_token:
        print(f'EXCEL_BRIDGE_TOKEN = "{display_token}"')

    print("\nClaude Code:")
    token_flag = f'--env EXCEL_BRIDGE_TOKEN="{token}" ' if has_visible_token else ""
    print(
        "claude mcp add --transport stdio --scope user "
        f'--env EXCEL_BRIDGE_URL="{state.base_url}" '
        '--env EXCEL_BRIDGE_AGENT="claude" '
        f"{token_flag}"
        f'excel_bridge -- uv --directory "{project_dir}" '
        "run python -m excel_bridge.mcp.server"
    )

    return 0


def _run_backup(output_dir: Path | None, force: bool) -> int:
    state_dir = get_state_dir()
    state = read_state_file(state_dir)
    is_running = state is not None and is_process_alive(state.pid)

    if not is_running:
        print("No running excel-bridge instance found.", file=sys.stderr)
        return 1

    assert state is not None

    token = read_token_file(state_dir)
    live = _query_live_status(state, token)
    is_saved = bool(live.get("saved")) if live is not None else False
    backup_path = create_workbook_backup(
        workbook_path=Path(state.workbook_path),
        is_saved=is_saved,
        backup_dir=output_dir,
        force=force,
    )
    print(f"Backup created: {backup_path}")

    return 0


def main(argv: Sequence[str] | None = None) -> int:
    """Entry point for the excel-bridge console script."""
    parser = build_parser()
    args = parser.parse_args(argv)
    command = CliCommand(args.command)

    try:
        if command is CliCommand.START:
            return _run_start(args)

        if command is CliCommand.STATUS:
            return _run_status()

        if command is CliCommand.STOP:
            return _run_stop()

        if command is CliCommand.INFO:
            return _run_info(show_token=bool(args.show_token))

        if command is CliCommand.BACKUP:
            return _run_backup(output_dir=args.output_dir, force=bool(args.force))
    except BridgeError as exc:
        print(f"Error [{exc.code}]: {exc.message}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
