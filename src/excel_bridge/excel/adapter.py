"""Adapter for attaching to an already-open Microsoft Excel workbook."""

from collections.abc import Callable, Iterable
from pathlib import Path
from typing import Any
from uuid import uuid4

import xlwings as xw

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.models.common import BridgeError, DisconnectionReason, ErrorCode

_PERMISSION_ERROR_TOKENS = ("-1743", "not authorized", "not permitted")
_APP_QUIT_ERROR_TOKENS = ("-600", "procnotfound", "isn't running", "is not running")
_OBJECT_MISSING_TOKENS = ("-1728", "can't get", "invalid index", "does not exist")


def _default_apps_provider() -> Iterable[Any]:
    return xw.apps


def _has_running_excel_app(apps_provider: Callable[[], Iterable[Any]]) -> bool:
    try:
        return len(list(apps_provider())) > 0
    except Exception:
        return False


def classify_excel_exception(
    exc: Exception,
    apps_provider: Callable[[], Iterable[Any]] | None = None,
) -> BridgeError:
    """Map an Excel or AppleScript exception to a structured BridgeError."""
    if isinstance(exc, BridgeError):
        return exc

    provider = apps_provider or _default_apps_provider
    error_text = str(exc).lower()
    is_permission_error = any(token in error_text for token in _PERMISSION_ERROR_TOKENS)

    if is_permission_error:
        return BridgeError(
            code=ErrorCode.EXCEL_UNAVAILABLE,
            message="macOS Automation permission for Microsoft Excel was denied.",
            reason=DisconnectionReason.WORKBOOK_INACCESSIBLE,
        )

    is_app_quit_error = any(token in error_text for token in _APP_QUIT_ERROR_TOKENS)

    if is_app_quit_error:
        return BridgeError(
            code=ErrorCode.WORKBOOK_NOT_CONNECTED,
            message="Microsoft Excel is no longer running.",
            reason=DisconnectionReason.EXCEL_QUIT,
        )

    is_missing_object = any(token in error_text for token in _OBJECT_MISSING_TOKENS)

    if is_missing_object:
        if not _has_running_excel_app(provider):
            return BridgeError(
                code=ErrorCode.WORKBOOK_NOT_CONNECTED,
                message="Microsoft Excel is no longer running.",
                reason=DisconnectionReason.EXCEL_QUIT,
            )

        return BridgeError(
            code=ErrorCode.WORKBOOK_NOT_CONNECTED,
            message="Bound workbook was closed in Microsoft Excel.",
            reason=DisconnectionReason.WORKBOOK_CLOSED,
        )

    if not _has_running_excel_app(provider):
        return BridgeError(
            code=ErrorCode.WORKBOOK_NOT_CONNECTED,
            message="Microsoft Excel is no longer running.",
            reason=DisconnectionReason.EXCEL_QUIT,
        )

    return BridgeError(
        code=ErrorCode.EXCEL_UNAVAILABLE,
        message=f"Excel automation failed: {exc}",
        reason=DisconnectionReason.WORKBOOK_INACCESSIBLE,
    )


def resolve_book_path(book: Any) -> Path | None:
    """Resolve a workbook's local filesystem path, returning None if unsaved or remote."""
    try:
        raw_fullname = book.fullname
    except Exception:
        return None

    if not isinstance(raw_fullname, str):
        return None

    cleaned = raw_fullname.strip()
    is_unsaved_or_remote = not cleaned or "://" in cleaned or "/" not in cleaned

    if is_unsaved_or_remote:
        return None

    try:
        return Path(cleaned).expanduser().resolve()
    except OSError:
        return None


def _rebind_book_by_name(*, app: Any, book: Any, expected_path: Path) -> Any:
    """Prefer a name-keyed xlwings Book reference so closing a book never shifts indices."""
    books_collection = getattr(app, "books", None)
    getitem = getattr(books_collection, "__getitem__", None)

    if not callable(getitem):
        return book

    try:
        named_book = books_collection[book.name]
    except Exception:
        return book

    if resolve_book_path(named_book) == expected_path:
        return named_book

    return book


class ExcelAdapter:
    """Finds and connects to an already-open workbook without opening new files."""

    def __init__(
        self,
        apps_provider: Callable[[], Iterable[Any]] | None = None,
    ) -> None:
        self._apps_provider = apps_provider or _default_apps_provider

    def connect(self, workbook_path: Path) -> Any:
        """Attach to an already-open Excel workbook matching workbook_path."""
        target = workbook_path.expanduser().resolve()

        try:
            apps = list(self._apps_provider())
        except Exception as exc:
            raise classify_excel_exception(exc, self._apps_provider) from exc

        if not apps:
            raise BridgeError(
                code=ErrorCode.EXCEL_UNAVAILABLE,
                message="Microsoft Excel is not running.",
                reason=DisconnectionReason.EXCEL_QUIT,
            )

        for app in apps:
            try:
                books = list(app.books)
            except Exception as exc:
                raise classify_excel_exception(exc, self._apps_provider) from exc

            for book in books:
                resolved = resolve_book_path(book)

                if resolved == target:
                    bound_book = _rebind_book_by_name(
                        app=app,
                        book=book,
                        expected_path=target,
                    )

                    try:
                        _ = bound_book.name
                        _ = len(bound_book.sheets)
                    except Exception as exc:
                        raise classify_excel_exception(exc, self._apps_provider) from exc

                    return bound_book

        raise BridgeError(
            code=ErrorCode.WORKBOOK_NOT_CONNECTED,
            message=f"Workbook is not open in Microsoft Excel: {target}",
            reason=DisconnectionReason.WORKBOOK_CLOSED,
        )

    def create_session(
        self,
        *,
        workbook_path: Path,
        session_id: str | None = None,
        max_range_cells: int = 10_000,
    ) -> WorkbookSession:
        """Connect to the target workbook and wrap it in a WorkbookSession."""
        book = self.connect(workbook_path)

        return WorkbookSession(
            workbook=book,
            workbook_path=workbook_path.expanduser().resolve(),
            session_id=session_id or uuid4().hex,
            max_range_cells=max_range_cells,
        )
