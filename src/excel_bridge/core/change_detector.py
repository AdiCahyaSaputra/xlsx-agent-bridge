"""Periodic polling detector for manual Excel edits and change history."""

import time
from collections import deque
from collections.abc import Callable
from dataclasses import dataclass
from datetime import UTC, datetime
from threading import RLock

from excel_bridge.excel.serializer import parse_range_address
from excel_bridge.models.changes import ChangeEvent, ChangeSource, WatchedRange

type HashReaderFn = Callable[[str, str], str]
type RevisionAdvancerFn = Callable[[], int]
type ClockFn = Callable[[], float]


@dataclass(kw_only=True)
class _WatchedEntry:
    watched: WatchedRange
    last_hash: str | None = None
    pending_hash: str | None = None
    pending_since: float | None = None


class ChangeDetector:
    """Polls explicitly registered ranges to detect edits made outside the bridge."""

    def __init__(
        self,
        *,
        poll_interval: float = 1.0,
        debounce_ms: int = 300,
        max_history: int = 1_000,
        clock: ClockFn | None = None,
    ) -> None:
        self.poll_interval = poll_interval
        self.debounce_ms = debounce_ms
        self.max_history = max_history
        self._clock: ClockFn = clock or time.monotonic
        self._lock = RLock()
        self._watched: dict[tuple[str, str], _WatchedEntry] = {}
        self._history: deque[ChangeEvent] = deque(maxlen=max_history)
        self._hash_reader: HashReaderFn | None = None
        self._revision_advancer: RevisionAdvancerFn | None = None

    def set_dependencies(
        self,
        *,
        hash_reader: HashReaderFn | None,
        revision_advancer: RevisionAdvancerFn | None,
    ) -> None:
        """Bind or clear live hash reading and revision callbacks."""
        with self._lock:
            self._hash_reader = hash_reader
            self._revision_advancer = revision_advancer

    def has_watched_ranges(self) -> bool:
        """Return True if at least one range is currently registered."""
        with self._lock:
            return bool(self._watched)

    def list_watched_ranges(self) -> list[WatchedRange]:
        """Return all currently registered watched ranges."""
        with self._lock:
            return [entry.watched for entry in self._watched.values()]

    def register_range(self, sheet: str, address: str) -> WatchedRange:
        """Register a worksheet range for change polling and capture its baseline hash."""
        bounds = parse_range_address(address)
        normalized = bounds.normalized_address
        key = (sheet, normalized)
        watched = WatchedRange(sheet=sheet, address=normalized)

        with self._lock:
            hash_reader = self._hash_reader

        baseline_hash = hash_reader(sheet, normalized) if hash_reader is not None else None

        with self._lock:
            self._watched[key] = _WatchedEntry(
                watched=watched,
                last_hash=baseline_hash,
            )

        return watched

    def unregister_range(self, sheet: str, address: str) -> WatchedRange:
        """Stop polling a previously registered worksheet range."""
        bounds = parse_range_address(address)
        normalized = bounds.normalized_address
        key = (sheet, normalized)

        with self._lock:
            self._watched.pop(key, None)

        return WatchedRange(sheet=sheet, address=normalized)

    def record_bridge_change(
        self,
        *,
        revision: int,
        sheet: str,
        address: str,
    ) -> ChangeEvent:
        """Record a bridge-initiated mutation and sync watched baselines on that sheet."""
        event = ChangeEvent(
            revision=revision,
            source=ChangeSource.BRIDGE,
            sheet=sheet,
            address=address,
            timestamp=datetime.now(UTC),
        )

        with self._lock:
            self._history.append(event)
            hash_reader = self._hash_reader
            sheet_keys = [key for key in self._watched if key[0] == sheet]

        if hash_reader is not None:
            for key in sheet_keys:
                watched_sheet, watched_address = key
                fresh_hash = hash_reader(watched_sheet, watched_address)

                with self._lock:
                    entry = self._watched.get(key)
                    if entry is not None:
                        entry.last_hash = fresh_hash
                        entry.pending_hash = None
                        entry.pending_since = None

        return event

    def poll(self) -> list[ChangeEvent]:
        """Inspect registered ranges and return newly detected manual change events."""
        with self._lock:
            hash_reader = self._hash_reader
            revision_advancer = self._revision_advancer
            keys = list(self._watched.keys())

        can_poll = hash_reader is not None and revision_advancer is not None and bool(keys)

        if not can_poll:
            return []

        assert hash_reader is not None
        assert revision_advancer is not None

        now = self._clock()
        emitted: list[ChangeEvent] = []

        for key in keys:
            sheet, address = key
            current_hash = hash_reader(sheet, address)

            with self._lock:
                entry = self._watched.get(key)
                if entry is None:
                    continue

                if entry.last_hash is None:
                    entry.last_hash = current_hash
                    continue

                if current_hash == entry.last_hash:
                    entry.pending_hash = None
                    entry.pending_since = None
                    continue

                should_emit_immediately = self.debounce_ms == 0

                if should_emit_immediately:
                    event = self._emit_manual_event_locked(
                        entry=entry,
                        new_hash=current_hash,
                        revision_advancer=revision_advancer,
                    )
                    emitted.append(event)
                    continue

                if entry.pending_hash != current_hash:
                    entry.pending_hash = current_hash
                    entry.pending_since = now
                    continue

                pending_since = entry.pending_since if entry.pending_since is not None else now
                elapsed_ms = (now - pending_since) * 1000.0

                if elapsed_ms >= self.debounce_ms:
                    event = self._emit_manual_event_locked(
                        entry=entry,
                        new_hash=current_hash,
                        revision_advancer=revision_advancer,
                    )
                    emitted.append(event)

        return emitted

    def _emit_manual_event_locked(
        self,
        *,
        entry: _WatchedEntry,
        new_hash: str,
        revision_advancer: RevisionAdvancerFn,
    ) -> ChangeEvent:
        revision = revision_advancer()
        event = ChangeEvent(
            revision=revision,
            source=ChangeSource.MANUAL,
            sheet=entry.watched.sheet,
            address=entry.watched.address,
            timestamp=datetime.now(UTC),
        )
        entry.last_hash = new_hash
        entry.pending_hash = None
        entry.pending_since = None
        self._history.append(event)

        return event

    def get_changes(self, since_revision: int = 0) -> list[ChangeEvent]:
        """Return recorded change events with revision greater than since_revision."""
        with self._lock:
            return [event for event in self._history if event.revision > since_revision]
