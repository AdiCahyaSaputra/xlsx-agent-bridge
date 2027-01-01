"""Live Microsoft Excel integration tests for Milestone 1 connectivity."""

from pathlib import Path

import pytest
import xlwings as xw

from excel_bridge.excel.adapter import ExcelAdapter
from excel_bridge.excel.reader import ExcelReader
from excel_bridge.excel.writer import ExcelWriter
from excel_bridge.models.common import (
    BridgeError,
    DisconnectionReason,
    ErrorCode,
    ExcelCellError,
    ExcelErrorCode,
)
from excel_bridge.models.range import HorizontalAlignment, RangeFormatting, VerticalAlignment


@pytest.mark.integration
def test_milestone1_live_excel_read_write_formula_format_rows_and_save(tmp_path: Path) -> None:
    """Verify full Milestone 1 controller behavior against a live macOS Excel workbook."""
    workbook_path = tmp_path / "disposable_accounting.xlsx"
    unopened_path = tmp_path / "not_open.xlsx"
    unopened_path.write_bytes(b"")

    app = xw.App(visible=True, add_book=False)
    book = None

    try:
        book = app.books.add()
        book.save(str(workbook_path))

        adapter = ExcelAdapter()
        session = adapter.create_session(workbook_path=workbook_path)
        reader = ExcelReader(session)
        writer = ExcelWriter(session)

        with pytest.raises(BridgeError) as unopened_err:
            adapter.connect(unopened_path)
        assert unopened_err.value.code is ErrorCode.WORKBOOK_NOT_CONNECTED
        assert unopened_err.value.reason is DisconnectionReason.WORKBOOK_CLOSED

        sheet_name = session.active_sheet
        assert reader.get_used_range(sheet_name).address is None

        writer.write_range(
            sheet=sheet_name,
            address="A1",
            values=[
                ["Date", "Account", "Debit"],
                ["2027-01-01", "Cash", 1_000_000],
                ["2027-01-01", "Capital", 1_000_000],
            ],
        )
        assert session.is_saved() is False

        writer.set_formula(sheet=sheet_name, address="C4", formula="=SUM(C2:C3)")
        writer.set_formula(sheet=sheet_name, address="D2", formula="=1/0")

        read_result = reader.read_range(
            sheet=sheet_name,
            address="A1:D4",
            include_formulas=True,
        )
        assert read_result["values"][0][:3] == ["Date", "Account", "Debit"]
        assert read_result["values"][1][1] == "Cash"
        assert read_result["values"][1][2] == 1_000_000.0
        assert read_result["values"][1][3] == ExcelCellError(code=ExcelErrorCode.DIV_ZERO)
        assert read_result["values"][3][2] == 2_000_000.0
        assert read_result["formulas"][3][2] == "=SUM(C2:C3)"

        workbook_info = reader.get_workbook()
        assert workbook_info.name == workbook_path.name
        assert workbook_info.saved is False

        sheets = reader.get_sheets()
        assert any(s.name == sheet_name and s.is_active for s in sheets)

        selection = reader.get_selection()
        assert selection.sheet == sheet_name

        writer.format_range(
            sheet=sheet_name,
            address="A1:C1",
            formatting=RangeFormatting(
                bold=True,
                fill_color="#EEEEEE",
                horizontal_alignment=HorizontalAlignment.RIGHT,
                vertical_alignment=VerticalAlignment.CENTER,
                wrap_text=True,
            ),
        )

        writer.insert_rows(sheet=sheet_name, row=2, count=1)
        matches = reader.find_cells(sheet_name, "cash")
        assert len(matches) == 1
        assert matches[0].address == "B3"

        writer.clear_range(sheet_name, "D3")
        cleared = reader.read_range(sheet=sheet_name, address="D3")
        assert cleared["values"] == [[None]]
        assert session.is_saved() is False

        save_result = writer.save()
        assert save_result.success is True
        assert save_result.saved is True
    finally:
        if book is not None:
            book.close()

        app.quit()
