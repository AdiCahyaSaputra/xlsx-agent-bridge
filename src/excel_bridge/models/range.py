"""Range read, write, formula, row, and formatting schemas."""

from enum import StrEnum
from typing import Any

from pydantic import BaseModel, ConfigDict, Field

from excel_bridge.models.common import ExcelCellError, NonFiniteNumber

type CellScalar = str | int | float | bool | None | ExcelCellError | NonFiniteNumber
type CellGrid = list[list[CellScalar]]


class HorizontalAlignment(StrEnum):
    """Allowed horizontal cell alignment options."""

    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"
    JUSTIFY = "justify"


class VerticalAlignment(StrEnum):
    """Allowed vertical cell alignment options."""

    TOP = "top"
    CENTER = "center"
    BOTTOM = "bottom"


class RangeFormatting(BaseModel):
    """Constrained formatting schema for range styling operations."""

    model_config = ConfigDict(extra="forbid")

    bold: bool | None = None
    italic: bool | None = None
    font_name: str | None = None
    font_size: float | None = Field(default=None, gt=0, le=409)
    font_color: str | None = Field(default=None, pattern=r"^#[0-9A-Fa-f]{6}$")
    fill_color: str | None = Field(default=None, pattern=r"^#[0-9A-Fa-f]{6}$")
    number_format: str | None = None
    horizontal_alignment: HorizontalAlignment | None = None
    vertical_alignment: VerticalAlignment | None = None
    wrap_text: bool | None = None


class ReadRangeResponse(BaseModel):
    """Values, optional formulas, and optimistic concurrency hash for a range."""

    sheet: str
    address: str
    values: CellGrid
    formulas: list[list[str | None]] | None = None
    range_hash: str
    revision: int


class ReadFormulasResponse(BaseModel):
    """Formulas and concurrency hash for a range."""

    sheet: str
    address: str
    formulas: list[list[str | None]]
    range_hash: str
    revision: int


class WriteRangeRequest(BaseModel):
    """Payload for writing a 2D block of values to a range."""

    model_config = ConfigDict(extra="forbid")

    values: list[list[Any]]
    expected_range_hash: str = Field(min_length=1)


class WriteRangeResponse(BaseModel):
    """Outcome of a range mutation with the updated hash and revision."""

    success: bool
    sheet: str
    address: str
    revision: int
    range_hash: str


class SetFormulaRequest(BaseModel):
    """Payload for setting an Excel formula on a target range."""

    model_config = ConfigDict(extra="forbid")

    formula: str = Field(min_length=1)
    expected_range_hash: str = Field(min_length=1)


class ClearRangeRequest(BaseModel):
    """Payload for clearing contents of a target range."""

    model_config = ConfigDict(extra="forbid")

    expected_range_hash: str = Field(min_length=1)


class FormatRangeRequest(BaseModel):
    """Payload for applying constrained formatting to a target range."""

    model_config = ConfigDict(extra="forbid")

    formatting: RangeFormatting


class InsertRowsRequest(BaseModel):
    """Payload for inserting one or more rows in a worksheet."""

    model_config = ConfigDict(extra="forbid")

    row: int = Field(ge=1)
    count: int = Field(default=1, ge=1)


class InsertRowsResponse(BaseModel):
    """Outcome of inserting rows in a worksheet."""

    success: bool
    sheet: str
    row: int
    count: int
    revision: int


class UsedRangeResponse(BaseModel):
    """Dimensions and address of a worksheet's populated range."""

    sheet: str
    address: str | None
    row_count: int
    column_count: int


class FindCellsMatch(BaseModel):
    """Single cell match returned by worksheet search."""

    sheet: str
    address: str
    value: CellScalar
