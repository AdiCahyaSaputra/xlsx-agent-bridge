"""Global revision tracking and range-level optimistic concurrency."""

import hashlib
import json
from collections.abc import Callable
from threading import RLock
from typing import Any

from pydantic import BaseModel

from excel_bridge.models.common import BridgeError, ErrorCode

type RangeReaderFn = Callable[[str, str], dict[str, Any]]


def _to_canonical_json_value(value: Any) -> Any:
    if isinstance(value, BaseModel):
        return value.model_dump(mode="json")

    if isinstance(value, list):
        return [_to_canonical_json_value(item) for item in value]

    if isinstance(value, tuple):
        return [_to_canonical_json_value(item) for item in value]

    if isinstance(value, dict):
        return {str(k): _to_canonical_json_value(v) for k, v in value.items()}

    return value


def compute_range_hash(*, values: Any, formulas: Any) -> str:
    """Compute a deterministic SHA-256 hash over normalized range values and formulas."""
    canonical_payload = {
        "values": _to_canonical_json_value(values),
        "formulas": _to_canonical_json_value(formulas),
    }
    encoded = json.dumps(
        canonical_payload,
        sort_keys=True,
        separators=(",", ":"),
        ensure_ascii=False,
    ).encode("utf-8")
    digest = hashlib.sha256(encoded).hexdigest()

    return f"sha256:{digest}"


class RevisionManager:
    """Tracks workbook revisions and SHA-256 range hashes."""

    def __init__(self, range_reader: RangeReaderFn | None = None) -> None:
        self._revision = 0
        self._lock = RLock()
        self._range_reader = range_reader

    def set_range_reader(self, range_reader: RangeReaderFn | None) -> None:
        """Bind or clear the live range reader callback used by get_range_hash."""
        with self._lock:
            self._range_reader = range_reader

    def get_revision(self) -> int:
        """Return the latest observed global revision number."""
        with self._lock:
            return self._revision

    def get_range_hash(self, sheet: str, address: str) -> str:
        """Read a live range and compute its canonical SHA-256 hash."""
        with self._lock:
            reader = self._range_reader

        if reader is None:
            raise BridgeError(
                code=ErrorCode.WORKBOOK_NOT_CONNECTED,
                message="No active workbook reader is attached to RevisionManager.",
            )

        range_data = reader(sheet, address)

        return compute_range_hash(
            values=range_data["values"],
            formulas=range_data["formulas"],
        )

    def validate_write(self, *, expected_hash: str, actual_hash: str) -> bool:
        """Return whether the caller's expected range hash matches live state."""
        return expected_hash == actual_hash

    def assert_write_hash(
        self,
        *,
        expected_hash: str,
        actual_hash: str,
        sheet: str,
        address: str,
    ) -> None:
        """Raise REVISION_CONFLICT when the live range hash differs from expected_hash."""
        if not self.validate_write(expected_hash=expected_hash, actual_hash=actual_hash):
            raise BridgeError(
                code=ErrorCode.REVISION_CONFLICT,
                message=(
                    f"Range {sheet}!{address} changed since it was last read. "
                    "Re-read the range and retry with the latest range_hash."
                ),
                details={
                    "sheet": sheet,
                    "address": address,
                    "expected_range_hash": expected_hash,
                    "actual_range_hash": actual_hash,
                },
            )

    def record_change(self, *, operation_id: str, sheet: str, address: str) -> int:
        """Advance and return the revision number for a recorded mutation."""
        _ = (operation_id, sheet, address)

        with self._lock:
            self._revision += 1
            return self._revision

    def advance_revision(self) -> int:
        """Atomically increment and return the global revision counter."""
        with self._lock:
            self._revision += 1
            return self._revision
