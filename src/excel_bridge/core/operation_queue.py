"""Async queue adapter bridging FastAPI requests to the ExcelWorker."""

from collections.abc import Callable

from excel_bridge.core.worker import ExcelWorker


class OperationQueue:
    """Async facade over ExcelWorker with timeouts and operation tracking."""

    def __init__(self, worker: ExcelWorker, operation_timeout: float = 30.0) -> None:
        self.worker = worker
        self.operation_timeout = operation_timeout

    async def execute[T](self, operation: Callable[[], T]) -> T:
        """Run an Excel operation on the worker and await its result."""
        raise NotImplementedError("Milestone 2: execute operation via OperationQueue.")
