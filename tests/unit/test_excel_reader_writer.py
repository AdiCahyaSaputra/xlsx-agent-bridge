"""Unit tests for ExcelReader, ExcelWriter, and ExcelFormatter."""

from pathlib import Path

import pytest

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.excel.reader import ExcelReader
from excel_bridge.excel.writer import ExcelWriter
from excel_bridge.models.common import BridgeError, ErrorCode, ExcelCellError, ExcelErrorCode
from excel_bridge.models.range import HorizontalAlignment, RangeFormatting, VerticalAlignment
from tests.unit.fake_excel import FakeWorkbook


def _make_session(max_range_cells: int = 10_000) -> tuple[FakeWorkbook, WorkbookSession]:
    book = FakeWorkbook()
    session = WorkbookSession(
        workbook=book,
        workbook_path=Path("/tmp/accounting.xlsx"),
        session_id="sess-test",
        max_range_cells=max_range_cells,
    )

    return book, session


def test_reader_reads_metadata_sheets_selection_and_used_range() -> None:
    book, session = _make_session()
    reader = ExcelReader(session)
    writer = ExcelWriter(session)

    assert reader.get_used_range("Empty").address is None

    writer.write_range(
        sheet="Journal",
        address="A1",
        values=[["Date", "Account", "Debit"], ["2027-01-01", "Cash", 1000]],
    )
    workbook_info = reader.get_workbook()
    sheets = reader.get_sheets()
    selection = reader.get_selection()
    used = reader.get_used_range("Journal")

    assert workbook_info.name == "accounting.xlsx"
    assert workbook_info.active_sheet == "Journal"
    assert workbook_info.saved is False
    assert [s.name for s in sheets] == ["Journal", "Empty"]
    assert sheets[0].is_active is True
    assert selection.sheet == "Journal"
    assert selection.address == "A1:B2"
    assert used.address == "A1:C2"
    assert used.row_count == 2
    assert used.column_count == 3
    assert book.save_count == 0


def test_reader_restores_macos_formula_errors_and_finds_cells() -> None:
    book, session = _make_session()
    journal = book.sheets[0]
    journal.cells[(1, 1)] = "Cash"
    journal.cells[(1, 2)] = None
    journal.formulas[(1, 1)] = "Cash"
    journal.formulas[(1, 2)] = "=1/0"
    journal.string_values[(1, 2)] = "#DIV/0!"

    reader = ExcelReader(session)
    result = reader.read_range(sheet="Journal", address="A1:B1", include_formulas=True)
    matches = reader.find_cells("Journal", "cash")

    assert result["values"] == [["Cash", ExcelCellError(code=ExcelErrorCode.DIV_ZERO)]]
    assert result["formulas"] == [["Cash", "=1/0"]]
    assert len(matches) == 1
    assert matches[0].address == "A1"
    assert matches[0].value == "Cash"


def test_writer_enforces_shapes_formulas_formatting_rows_and_explicit_save() -> None:
    book, session = _make_session()
    writer = ExcelWriter(session)

    write_info = writer.write_range(sheet="Journal", address="A2", values=[["Cash", 1000]])
    assert write_info["address"] == "A2:B2"
    assert book.saved is False

    with pytest.raises(BridgeError) as shape_err:
        writer.write_range(sheet="Journal", address="A1:B2", values=[["OnlyOneRow", 1]])
    assert shape_err.value.code is ErrorCode.INVALID_PAYLOAD

    with pytest.raises(BridgeError) as formula_err:
        writer.set_formula(sheet="Journal", address="C2", formula="SUM(B2:B2)")
    assert formula_err.value.code is ErrorCode.INVALID_PAYLOAD

    writer.set_formula(sheet="Journal", address="C2", formula="=SUM(B2:B2)")
    assert book.sheets[0].formulas[(2, 3)] == "=SUM(B2:B2)"

    writer.format_range(
        sheet="Journal",
        address="A2:C2",
        formatting=RangeFormatting(
            bold=True,
            italic=False,
            font_name="Inter",
            font_size=11,
            font_color="#112233",
            fill_color="#EEEEEE",
            number_format="#,##0",
            horizontal_alignment=HorizontalAlignment.RIGHT,
            vertical_alignment=VerticalAlignment.CENTER,
            wrap_text=True,
        ),
    )
    formatted_range = book.sheets[0].range("A2:C2")
    assert formatted_range.font.bold is True
    assert formatted_range.font.color == "#112233"
    assert formatted_range.color == "#EEEEEE"
    assert formatted_range.horizontal_alignment == "right"
    assert formatted_range.vertical_alignment == "center"
    assert formatted_range.wrap_text is True

    writer.insert_rows(sheet="Journal", row=2, count=2)
    assert book.sheets[0].inserted_operations == [("2:3", "down")]

    writer.clear_range("Journal", "A2:B2")
    assert (2, 1) not in book.sheets[0].cells
    assert book.save_count == 0

    save_result = writer.save()
    assert save_result.success is True
    assert save_result.saved is True
    assert book.save_count == 1
