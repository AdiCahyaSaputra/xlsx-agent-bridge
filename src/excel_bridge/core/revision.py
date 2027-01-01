"""Global revision tracking and range-level optimistic concurrency."""


class RevisionManager:
    """Tracks workbook revisions and SHA-256 range hashes."""

    def __init__(self) -> None:
        self._revision = 0

    def get_revision(self) -> int:
        """Return the latest observed global revision number."""
        return self._revision

    def get_range_hash(self, sheet: str, address: str) -> str:
        """Compute the canonical SHA-256 hash for a worksheet range."""
        raise NotImplementedError("Milestone 2: compute canonical SHA-256 range hash.")

    def validate_write(self, *, expected_hash: str, actual_hash: str) -> bool:
        """Return whether the caller's expected range hash matches live state."""
        return expected_hash == actual_hash

    def record_change(self, *, operation_id: str, sheet: str, address: str) -> int:
        """Advance and return the revision number for a recorded mutation."""
        raise NotImplementedError("Milestone 2: record revision change.")
