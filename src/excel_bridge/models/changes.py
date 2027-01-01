"""Change detection and change feed schemas."""

from datetime import datetime
from enum import StrEnum

from pydantic import BaseModel, ConfigDict, Field


class ChangeSource(StrEnum):
    """Origin of a detected workbook modification."""

    MANUAL = "manual"
    BRIDGE = "bridge"


class WatchedRange(BaseModel):
    """Worksheet range registered for periodic change polling."""

    model_config = ConfigDict(extra="forbid")

    sheet: str = Field(min_length=1)
    address: str = Field(min_length=1)


class ChangeEvent(BaseModel):
    """Single revision event recorded in the bridge change feed."""

    revision: int
    source: ChangeSource
    sheet: str
    address: str
    timestamp: datetime


class ChangesResponse(BaseModel):
    """Change feed entries returned since a requested revision."""

    current_revision: int
    changes: list[ChangeEvent]
