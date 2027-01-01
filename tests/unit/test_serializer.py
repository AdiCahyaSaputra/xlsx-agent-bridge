"""Unit tests for A1 range validation and Excel value/formula serialization."""

import math
from datetime import UTC, date, datetime
from decimal import Decimal

import pytest

from excel_bridge.excel.serializer import (
    column_index_to_letters,
    column_letters_to_index,
    normalize_grid,
    parse_range_address,
    serialize_cell_value,
    serialize_formula_grid,
    serialize_range_values,
)
from excel_bridge.models.common import (
    BridgeError,
    ErrorCode,
    ExcelCellError,
    ExcelErrorCode,
    NonFiniteNumber,
    NonFiniteNumberCode,
)


@pytest.mark.parametrize(
    ("letters", "expected_index"),
    [("A", 1), ("Z", 26), ("AA", 27), ("AZ", 52), ("XFD", 16_384)],
)
def test_column_index_conversion_round_trips(letters: str, expected_index: int) -> None:
    assert column_letters_to_index(letters) == expected_index
    assert column_index_to_letters(expected_index) == letters


def test_parse_range_address_normalizes_valid_ranges() -> None:
    single = parse_range_address(" $b$2 ")
    rect = parse_range_address("a1:d5")

    assert single.normalized_address == "B2"
    assert single.is_single_cell is True
    assert single.cell_count == 1

    assert rect.normalized_address == "A1:D5"
    assert rect.row_count == 5
    assert rect.column_count == 4
    assert rect.cell_count == 20


@pytest.mark.parametrize(
    "invalid_address",
    [
        "",
        "   ",
        "Journal!A1",
        "A0",
        "1A",
        "A1:B2:C3",
        "C5:A1",
        "B2:A5",
        "XFE1",
        "A1048577",
    ],
)
def test_parse_range_address_rejects_malformed_or_out_of_bounds_addresses(
    invalid_address: str,
) -> None:
    with pytest.raises(BridgeError) as exc_info:
        parse_range_address(invalid_address)

    assert exc_info.value.code is ErrorCode.INVALID_RANGE


def test_parse_range_address_enforces_max_cells_limit() -> None:
    with pytest.raises(BridgeError) as exc_info:
        parse_range_address("A1:Z100", max_cells=500)

    assert exc_info.value.code is ErrorCode.INVALID_RANGE


def test_serialize_cell_value_handles_primitives_dates_decimals_and_errors() -> None:
    dt = datetime(2027, 1, 1, 13, 30, tzinfo=UTC)

    assert serialize_cell_value(None) is None
    assert serialize_cell_value(True) is True
    assert serialize_cell_value(False) is False
    assert serialize_cell_value(42) == 42
    assert serialize_cell_value(-0.0) == 0.0
    assert serialize_cell_value(3.5) == 3.5
    assert serialize_cell_value(Decimal("1000000.00")) == 1_000_000
    assert isinstance(serialize_cell_value(Decimal("1000000.00")), int)
    assert serialize_cell_value(Decimal("10.50")) == 10.5
    assert serialize_cell_value(dt) == "2027-01-01T13:30:00+00:00"
    assert serialize_cell_value(date(2027, 1, 1)) == "2027-01-01"
    assert serialize_cell_value("Cash") == "Cash"
    assert serialize_cell_value("#DIV/0!") == ExcelCellError(code=ExcelErrorCode.DIV_ZERO)
    assert serialize_cell_value(math.nan) == NonFiniteNumber(value=NonFiniteNumberCode.NAN)
    assert serialize_cell_value(math.inf) == NonFiniteNumber(value=NonFiniteNumberCode.INFINITY)
    assert serialize_cell_value(-math.inf) == NonFiniteNumber(
        value=NonFiniteNumberCode.NEG_INFINITY
    )
    assert serialize_cell_value(Decimal("NaN")) == NonFiniteNumber(value=NonFiniteNumberCode.NAN)
    assert serialize_cell_value(Decimal("-Infinity")) == NonFiniteNumber(
        value=NonFiniteNumberCode.NEG_INFINITY
    )


def test_serialize_cell_value_rejects_unsupported_objects() -> None:
    with pytest.raises(TypeError):
        serialize_cell_value(object())


def test_normalize_grid_and_formula_serialization_handle_all_shapes() -> None:
    assert normalize_grid(raw="Cash", row_count=1, column_count=1) == [["Cash"]]
    assert normalize_grid(raw=("A", "B"), row_count=1, column_count=2) == [["A", "B"]]
    assert normalize_grid(raw=("A", "B"), row_count=2, column_count=1) == [["A"], ["B"]]
    assert normalize_grid(raw=(("A", "B"), ("C", "D")), row_count=2, column_count=2) == [
        ["A", "B"],
        ["C", "D"],
    ]

    assert serialize_range_values("Cash") == [["Cash"]]
    assert serialize_range_values(["Cash", 100]) == [["Cash", 100]]
    assert serialize_formula_grid(
        raw_formulas=("=SUM(A1:A2)", ""),
        row_count=2,
        column_count=1,
    ) == [["=SUM(A1:A2)"], [None]]
