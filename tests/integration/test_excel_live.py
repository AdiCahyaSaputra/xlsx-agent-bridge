"""Live Microsoft Excel integration tests (implemented across Milestones 1-6)."""

import pytest


@pytest.mark.integration
@pytest.mark.skip(reason="Implemented starting in Milestone 1 with a disposable open workbook.")
def test_excel_live_connectivity_placeholder() -> None:
    """Verify attaching to an already-open Excel workbook on macOS."""
