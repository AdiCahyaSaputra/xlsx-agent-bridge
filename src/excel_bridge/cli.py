"""Terminal CLI for starting and managing the local Excel bridge."""

import argparse
from collections.abc import Sequence
from enum import StrEnum
from pathlib import Path

from excel_bridge.config import DEFAULT_HOST, DEFAULT_PORT


class CliCommand(StrEnum):
    """Top-level CLI subcommands defined by the specification."""

    START = "start"
    STATUS = "status"
    STOP = "stop"
    INFO = "info"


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

    subparsers.add_parser(
        CliCommand.STATUS,
        help="Check whether a local bridge instance is running.",
    )
    subparsers.add_parser(
        CliCommand.STOP,
        help="Gracefully stop the running bridge without closing Excel.",
    )
    subparsers.add_parser(
        CliCommand.INFO,
        help="Display connection details for the running bridge.",
    )

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    """Entry point for the excel-bridge console script."""
    parser = build_parser()
    args = parser.parse_args(argv)
    command = CliCommand(args.command)

    if command is CliCommand.START:
        raise NotImplementedError(
            "Milestone 1-3: start command is scaffolded but runtime startup is not implemented yet."
        )

    if command is CliCommand.STATUS:
        raise NotImplementedError("Milestone 6: status command is not implemented yet.")

    if command is CliCommand.STOP:
        raise NotImplementedError("Milestone 6: stop command is not implemented yet.")

    if command is CliCommand.INFO:
        raise NotImplementedError("Milestone 6: info command is not implemented yet.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
