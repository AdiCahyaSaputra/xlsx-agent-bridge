"""Dedicated worker thread that serializes all Excel automation calls."""

from collections.abc import Callable
from concurrent.futures import Future


class ExcelWorker:
    """Single-threaded executor owning every xlwings call."""

    def __init__(self, max_queue_size: int = 100) -> None:
        self.max_queue_size = max_queue_size

    def start(self) -> None:
        """Start the dedicated worker thread."""
        raise NotImplementedError("Milestone 2: start dedicated ExcelWorker thread.")

    def stop(self, timeout: float = 30.0) -> None:
        """Stop accepting work and drain pending operations."""
        raise NotImplementedError("Milestone 2: graceful ExcelWorker shutdown.")

    def submit[T](self, operation: Callable[[], T]) -> Future[T]:
        """Enqueue a zero-argument callable to run on the worker thread."""
        raise NotImplementedError("Milestone 2: enqueue operation on ExcelWorker.")
