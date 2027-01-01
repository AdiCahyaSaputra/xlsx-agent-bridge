"""Periodic polling detector for manual Excel edits."""

from excel_bridge.models.changes import ChangeEvent, WatchedRange


class ChangeDetector:
    """Polls explicitly registered ranges to detect edits made outside the bridge."""

    def __init__(
        self,
        *,
        poll_interval: float = 1.0,
        debounce_ms: int = 300,
        max_history: int = 1_000,
    ) -> None:
        self.poll_interval = poll_interval
        self.debounce_ms = debounce_ms
        self.max_history = max_history
        self._watched_ranges: list[WatchedRange] = []

    def register_range(self, sheet: str, address: str) -> None:
        """Register a worksheet range for change polling."""
        raise NotImplementedError("Milestone 5: register watched range.")

    def unregister_range(self, sheet: str, address: str) -> None:
        """Stop polling a previously registered worksheet range."""
        raise NotImplementedError("Milestone 5: unregister watched range.")

    def poll(self) -> list[ChangeEvent]:
        """Inspect registered ranges and return newly detected change events."""
        raise NotImplementedError("Milestone 5: poll watched ranges.")

    def get_changes(self, since_revision: int = 0) -> list[ChangeEvent]:
        """Return recorded change events with revision greater than since_revision."""
        raise NotImplementedError("Milestone 5: query change feed.")
