"""Singleton lock, persisted bridge state, structured audit logging, and backups."""

import fcntl
import json
import os
import secrets
import shutil
from datetime import UTC, datetime
from enum import StrEnum
from pathlib import Path
from typing import TextIO

from pydantic import BaseModel, ConfigDict

from excel_bridge.models.common import BridgeError, ErrorCode


class AuditOutcome(StrEnum):
    """High-level outcome recorded in the local operation audit log."""

    OK = "ok"
    ERROR = "error"


class BridgeStateRecord(BaseModel):
    """Metadata written for a running local bridge process (excludes secrets)."""

    model_config = ConfigDict(extra="forbid")

    pid: int
    host: str
    port: int
    base_url: str
    workbook_path: str
    workbook_name: str
    session_id: str
    started_at: datetime


class AuditEntry(BaseModel):
    """Single structured audit log line written for bridge operations."""

    timestamp: datetime
    operation_id: str
    agent: str
    operation: str
    target_range: str | None = None
    outcome: AuditOutcome
    error_code: str | None = None
    status_code: int


class SingletonLock:
    """Advisory non-blocking file lock preventing multiple bridge instances."""

    def __init__(self, lock_path: Path) -> None:
        self.lock_path = lock_path
        self._handle: TextIO | None = None

    def acquire(self) -> None:
        """Acquire an exclusive lock or raise BridgeError if already held."""
        self.lock_path.parent.mkdir(parents=True, exist_ok=True)
        handle = self.lock_path.open("a+", encoding="utf-8")

        try:
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError as exc:
            handle.close()
            raise BridgeError(
                code=ErrorCode.EXCEL_UNAVAILABLE,
                message=(
                    "Another excel-bridge instance is already running. "
                    "Use 'excel-bridge status' or 'excel-bridge stop' first."
                ),
            ) from exc

        handle.seek(0)
        handle.truncate()
        handle.write(f"{os.getpid()}\n")
        handle.flush()
        self._handle = handle

    def release(self) -> None:
        """Release the exclusive file lock if currently held."""
        if self._handle is None:
            return

        try:
            fcntl.flock(self._handle.fileno(), fcntl.LOCK_UN)
        finally:
            self._handle.close()
            self._handle = None


class AuditLogger:
    """Append-only local JSONL audit log that never persists API bearer tokens."""

    def __init__(self, log_path: Path, secret_token: str | None = None) -> None:
        self.log_path = log_path
        self._secret_token = secret_token

    def record(
        self,
        *,
        operation_id: str,
        agent: str,
        operation: str,
        target_range: str | None = None,
        outcome: AuditOutcome,
        error_code: str | None = None,
        status_code: int,
    ) -> None:
        """Write one JSON audit record with owner-only file permissions."""
        self.log_path.parent.mkdir(parents=True, exist_ok=True)
        safe_operation = self._redact(operation)
        safe_target = self._redact(target_range) if target_range is not None else None
        safe_agent = self._redact(agent)

        entry = AuditEntry(
            timestamp=datetime.now(UTC),
            operation_id=operation_id,
            agent=safe_agent,
            operation=safe_operation,
            target_range=safe_target,
            outcome=outcome,
            error_code=error_code,
            status_code=status_code,
        )
        line = entry.model_dump_json() + "\n"
        flags = os.O_WRONLY | os.O_CREAT | os.O_APPEND
        fd = os.open(self.log_path, flags, 0o600)

        with os.fdopen(fd, "a", encoding="utf-8") as handle:
            handle.write(line)

    def _redact(self, text: str) -> str:
        contains_secret = bool(self._secret_token) and self._secret_token in text

        if contains_secret:
            assert self._secret_token is not None
            return text.replace(self._secret_token, "[REDACTED]")

        return text


def generate_api_token() -> str:
    """Generate a cryptographically secure random bearer token."""
    return secrets.token_urlsafe(32)


def write_token_file(state_dir: Path, token: str) -> Path:
    """Persist the local API token with owner-only permissions (0600)."""
    state_dir.mkdir(parents=True, exist_ok=True)
    token_path = state_dir / "token"
    flags = os.O_WRONLY | os.O_CREAT | os.O_TRUNC
    fd = os.open(token_path, flags, 0o600)

    with os.fdopen(fd, "w", encoding="utf-8") as handle:
        handle.write(f"{token}\n")

    os.chmod(token_path, 0o600)

    return token_path


def read_token_file(state_dir: Path) -> str | None:
    """Read the persisted local API token if present."""
    token_path = state_dir / "token"

    if not token_path.is_file():
        return None

    try:
        value = token_path.read_text(encoding="utf-8").strip()
    except OSError:
        return None

    return value or None


def remove_token_file(state_dir: Path) -> None:
    """Delete the persisted local token file if it exists."""
    token_path = state_dir / "token"

    if token_path.exists():
        token_path.unlink()


def write_state_file(state_dir: Path, record: BridgeStateRecord) -> Path:
    """Write running bridge metadata to state.json."""
    state_dir.mkdir(parents=True, exist_ok=True)
    state_path = state_dir / "state.json"
    state_path.write_text(record.model_dump_json(indent=2) + "\n", encoding="utf-8")

    return state_path


def read_state_file(state_dir: Path) -> BridgeStateRecord | None:
    """Read running bridge metadata from state.json if valid."""
    state_path = state_dir / "state.json"

    if not state_path.is_file():
        return None

    try:
        raw = json.loads(state_path.read_text(encoding="utf-8"))
        return BridgeStateRecord.model_validate(raw)
    except Exception:
        return None


def remove_state_file(state_dir: Path) -> None:
    """Delete state.json if present."""
    state_path = state_dir / "state.json"

    if state_path.exists():
        state_path.unlink()


def is_process_alive(pid: int) -> bool:
    """Return True if a local process with the given PID exists."""
    if pid <= 0:
        return False

    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True

    return True


def create_workbook_backup(
    *,
    workbook_path: Path,
    is_saved: bool,
    backup_dir: Path | None = None,
    force: bool = False,
) -> Path:
    """Create a timestamped filesystem copy of the bound workbook.

    Refuses to copy while Excel holds unsaved in-memory edits unless force=True.
    """
    source = workbook_path.expanduser().resolve()

    if not source.is_file():
        raise BridgeError(
            code=ErrorCode.WORKBOOK_NOT_CONNECTED,
            message=f"Workbook file not found on disk: {source}",
        )

    should_block_unsaved = not is_saved and not force

    if should_block_unsaved:
        raise BridgeError(
            code=ErrorCode.REVISION_CONFLICT,
            message=(
                "Workbook has unsaved changes in Microsoft Excel. "
                "Save the workbook first, or re-run with --force to copy the last saved file."
            ),
        )

    target_dir = (
        backup_dir.expanduser().resolve()
        if backup_dir is not None
        else source.parent / ".excel-bridge-backups"
    )
    target_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now(UTC).strftime("%Y%m%d_%H%M%S")
    backup_path = target_dir / f"{source.stem}_{timestamp}{source.suffix}"
    shutil.copy2(source, backup_path)

    return backup_path
