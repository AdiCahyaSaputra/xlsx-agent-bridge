"""In-memory xlwings test doubles for Excel-free unit tests."""

from dataclasses import dataclass
from typing import Any

from excel_bridge.excel.serializer import format_cell_address, parse_range_address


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
        _ = (row_absolute, column_absolute)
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
        is_single = len(grid) == 1 and len(grid[0]) == 1

        if is_single:
            return grid[0][0]

        return grid

    @value.setter
    def value(self, payload: Any) -> None:
        bounds = parse_range_address(self.address)
        self.sheet.book.saved = False
        is_scalar_write = bounds.is_single_cell and not isinstance(payload, list)

        if is_scalar_write:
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
    def __init__(self, name: str = "accounting.xlsx", fullname: str = "") -> None:
        self.name = name
        self.fullname = fullname
        self.saved = True
        self.save_count = 0
        self.sheets = FakeSheets([FakeSheet(self, "Journal"), FakeSheet(self, "Empty")])
        self.selection: FakeRange | None = self.sheets[0].range("A1:B2")

    def save(self) -> None:
        self.save_count += 1
        self.saved = True
