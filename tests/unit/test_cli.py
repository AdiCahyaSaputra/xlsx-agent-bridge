"""Unit tests for CLI argument parsing."""

from pathlib import Path

import pytest

from excel_bridge.cli import CliCommand, build_parser


def test_cli_parses_start_command_defaults() -> None:
    parser = build_parser()
    args = parser.parse_args(["start", "--workbook", "/tmp/accounting.xlsx"])

    assert CliCommand(args.command) is CliCommand.START
    assert args.workbook == Path("/tmp/accounting.xlsx")
    assert args.host == "127.0.0.1"
    assert args.port == 8765


@pytest.mark.parametrize(
    "command",
    [CliCommand.STATUS, CliCommand.STOP, CliCommand.INFO, CliCommand.BACKUP],
)
def test_cli_parses_management_commands(command: CliCommand) -> None:
    parser = build_parser()
    args = parser.parse_args([command.value])

    assert CliCommand(args.command) is command


def test_cli_start_requires_workbook_flag() -> None:
    parser = build_parser()

    with pytest.raises(SystemExit):
        parser.parse_args(["start"])
