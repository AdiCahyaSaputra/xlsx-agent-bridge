"""Adapter for attaching to an already-open Microsoft Excel workbook."""

from pathlib import Path
from typing import Any


class ExcelAdapter:
    """Finds and connects to an already-open workbook without opening new files."""

    def connect(self, workbook_path: Path) -> Any:
        """Attach to an already-open Excel workbook matching workbook_path."""
        raise NotImplementedError("Milestone 1: attach to running Excel workbook via xlwings.")
