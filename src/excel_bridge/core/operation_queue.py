"""Async queue adapter bridging FastAPI requests to the ExcelWorker."""

import asyncio
from collections.abc import Callable
from uuid import uuid4

from excel_bridge.core.worker import ExcelWorker
from excel_bridge.models.common import BridgeError, ErrorCode


class OperationQueue:
    """Async facade over ExcelWorker with timeouts, operation IDs, and safe cancellation."""

    def __init__(self, worker: ExcelWorker, operation_timeout: float = 30.0) -> None:
        self.worker = worker
        self.operation_timeout = operation_timeout

    async def execute[T](
        self,
        *,
        operation: Callable[[], T],
        operation_id: str | None = None,
        timeout: float | None = None,
    ) -> T:
        """Run an Excel operation on the worker and await its result.

        If a timeout or client cancellation arrives before execution starts, the
        queued Future is cancelled. Once the worker starts executing an operation,
        it is allowed to run to completion without interruption.
        """
        op_id = operation_id or uuid4().hex
        effective_timeout = self.operation_timeout if timeout is None else timeout
        future = self.worker.submit(operation)
        wrapped = asyncio.wrap_future(future)

        try:
            return await asyncio.wait_for(asyncio.shield(wrapped), timeout=effective_timeout)
        except TimeoutError as exc:
            future.cancel()
            raise BridgeError(
                code=ErrorCode.OPERATION_TIMEOUT,
                message=(f"Excel operation {op_id} exceeded timeout of {effective_timeout:.1f}s."),
                details={"operation_id": op_id},
            ) from exc
        except asyncio.CancelledError:
            future.cancel()
            raise
