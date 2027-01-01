"""Session state binding the bridge to a single open Excel workbook."""

from dataclasses import dataclass
from pathlib import Path
from typing import Any


@dataclass(kw_only=True)
class WorkbookSession:
    """Single active Excel workbook attached to the bridge runtime."""

    workbook: Any
    workbook_path: Path
    session_id: str

    @property
    def name(self) -> str:
        return str(self.workbook.name)

    @property
    def sheets(self) -> list[str]:
        return [str(sheet.name) for sheet in self.workbook.sheets]
