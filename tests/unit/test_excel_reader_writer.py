"""Unit tests for ExcelReader, ExcelWriter, and ExcelFormatter."""

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pytest

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.excel.reader import ExcelReader
from excel_bridge.excel.serializer import format_cell_address, parse_range_address
from excel_bridge.excel.writer import ExcelWriter
from excel_bridge.models.common import BridgeError, ErrorCode, ExcelCellError, ExcelErrorCode
from excel_bridge.models.range import HorizontalAlignment, RangeFormatting, VerticalAlignment


@dataclass
class FakeFont:
    bold: bool | None = None
    italic: bool | None = None
    name: str | None = None
    size: float | None = None
    color: str | None = None


class FakeRangeOptions:
    def __init__(self, fake_range: "FakeRange", *, ndim: int) -> None:
        self._range = fake_range
        self._ndim = ndim

    @property
    def value(self) -> Any:
        return self._range.read_grid()


class FakeRange:
    def __init__(self, sheet: "FakeSheet", address: str) -> None:
        self.sheet = sheet
        self.address = address
        self.font = FakeFont()
        self.color: str | None = None
        self.number_format: str | None = None
        self.horizontal_alignment: str | None = None
        self.vertical_alignment: str | None = None
        self.wrap_text: bool | None = None
        self.api = self._build_api()

    def _build_api(self) -> Any:
        fake_range = self

        class StringValueProxy:
            def get(self) -> list[list[str]]:
                return fake_range.read_string_grid()

        class RangeApi:
            string_value = StringValueProxy()

        return RangeApi()

    def get_address(
        self,
        row_absolute: bool = True,
        column_absolute: bool = True,
    ) -> str:
        return self.address

    def options(self, *, ndim: int = 1) -> FakeRangeOptions:
        return FakeRangeOptions(self, ndim=ndim)

    def read_grid(self) -> list[list[Any]]:
        bounds = parse_range_address(self.address)
        rows: list[list[Any]] = []

        for row in range(bounds.start_row, bounds.end_row + 1):
            row_values: list[Any] = []
            for col in range(bounds.start_col, bounds.end_col + 1):
                row_values.append(self.sheet.cells.get((row, col)))
            rows.append(row_values)

        return rows

    def read_string_grid(self) -> list[list[str]]:
        bounds = parse_range_address(self.address)
        rows: list[list[str]] = []

        for row in range(bounds.start_row, bounds.end_row + 1):
            row_strings: list[str] = []
            for col in range(bounds.start_col, bounds.end_col + 1):
                row_strings.append(self.sheet.string_values.get((row, col), ""))
            rows.append(row_strings)

        return rows

    @property
    def value(self) -> Any:
        grid = self.read_grid()
        if len(grid) == 1 and len(grid[0]) == 1:
            return grid[0][0]

        return grid

    @value.setter
    def value(self, payload: Any) -> None:
        bounds = parse_range_address(self.address)
        self.sheet.book.saved = False

        if bounds.is_single_cell and not isinstance(payload, list):
            self.sheet.cells[(bounds.start_row, bounds.start_col)] = payload
            self.sheet.formulas[(bounds.start_row, bounds.start_col)] = (
                "" if payload is None else str(payload)
            )
            return

        for row_offset, row_values in enumerate(payload):
            for col_offset, cell_value in enumerate(row_values):
                coord = (bounds.start_row + row_offset, bounds.start_col + col_offset)
                self.sheet.cells[coord] = cell_value
                self.sheet.formulas[coord] = "" if cell_value is None else str(cell_value)

    @property
    def formula(self) -> Any:
        bounds = parse_range_address(self.address)

        if bounds.is_single_cell:
            return self.sheet.formulas.get((bounds.start_row, bounds.start_col), "")

        return tuple(
            tuple(
                self.sheet.formulas.get((row, col), "")
                for col in range(bounds.start_col, bounds.end_col + 1)
            )
            for row in range(bounds.start_row, bounds.end_row + 1)
        )

    @formula.setter
    def formula(self, expression: str) -> None:
        bounds = parse_range_address(self.address)
        self.sheet.book.saved = False

        for row in range(bounds.start_row, bounds.end_row + 1):
            for col in range(bounds.start_col, bounds.end_col + 1):
                self.sheet.formulas[(row, col)] = expression

    def clear_contents(self) -> None:
        bounds = parse_range_address(self.address)
        self.sheet.book.saved = False

        for row in range(bounds.start_row, bounds.end_row + 1):
            for col in range(bounds.start_col, bounds.end_col + 1):
                self.sheet.cells.pop((row, col), None)
                self.sheet.formulas.pop((row, col), None)
                self.sheet.string_values.pop((row, col), None)

    def insert(self, shift: str | None = None) -> None:
        self.sheet.inserted_operations.append((self.address, shift))
        self.sheet.book.saved = False


class FakeSheet:
    def __init__(self, book: "FakeWorkbook", name: str) -> None:
        self.book = book
        self.name = name
        self.cells: dict[tuple[int, int], Any] = {}
        self.formulas: dict[tuple[int, int], str] = {}
        self.string_values: dict[tuple[int, int], str] = {}
        self.ranges: dict[str, FakeRange] = {}
        self.inserted_operations: list[tuple[str, str | None]] = []

    def range(self, address: str) -> FakeRange:
        existing = self.ranges.get(address)

        if existing is None:
            existing = FakeRange(self, address)
            self.ranges[address] = existing

        return existing

    @property
    def used_range(self) -> FakeRange:
        populated = [coord for coord, val in self.cells.items() if val is not None]

        if not populated:
            return self.range("A1")

        min_row = min(row for row, _ in populated)
        max_row = max(row for row, _ in populated)
        min_col = min(col for _, col in populated)
        max_col = max(col for _, col in populated)
        start = format_cell_address(min_row, min_col)
        end = format_cell_address(max_row, max_col)
        address = start if start == end else f"{start}:{end}"

        return self.range(address)


class FakeSheets(list[FakeSheet]):
    def __init__(self, sheets: list[FakeSheet]) -> None:
        super().__init__(sheets)
        self.active = sheets[0]


class FakeWorkbook:
    def __init__(self, name: str = "accounting.xlsx") -> None:
        self.name = name
        self.saved = True
        self.save_count = 0
        self.sheets = FakeSheets([FakeSheet(self, "Journal"), FakeSheet(self, "Empty")])
        self.selection: FakeRange | None = self.sheets[0].range("A1:B2")

    def save(self) -> None:
        self.save_count += 1
        self.saved = True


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
