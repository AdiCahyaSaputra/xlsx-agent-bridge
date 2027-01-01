"""Dedicated worker thread that serializes all Excel automation calls."""

from collections.abc import Callable
from concurrent.futures import Future
from enum import StrEnum
from queue import Full, Queue
from threading import Lock, Thread
from typing import Any

from excel_bridge.models.common import BridgeError, ErrorCode

_STOP_SENTINEL = object()


class WorkerState(StrEnum):
    """Lifecycle states for the dedicated ExcelWorker thread."""

    IDLE = "idle"
    RUNNING = "running"
    STOPPING = "stopping"
    STOPPED = "stopped"


class ExcelWorker:
    """Single-threaded executor owning every xlwings call."""

    def __init__(self, max_queue_size: int = 100) -> None:
        if max_queue_size < 1:
            raise ValueError("max_queue_size must be at least 1.")

        self.max_queue_size = max_queue_size
        self._queue: Queue[Any] = Queue(maxsize=max_queue_size)
        self._state = WorkerState.IDLE
        self._state_lock = Lock()
        self._thread: Thread | None = None

    @property
    def state(self) -> WorkerState:
        with self._state_lock:
            return self._state

    @property
    def thread_ident(self) -> int | None:
        return self._thread.ident if self._thread is not None else None

    @property
    def pending_count(self) -> int:
        return self._queue.qsize()

    def start(self) -> None:
        """Start the dedicated worker thread."""
        with self._state_lock:
            if self._state is WorkerState.RUNNING:
                return

            if self._state is not WorkerState.IDLE:
                raise BridgeError(
                    code=ErrorCode.EXCEL_UNAVAILABLE,
                    message=f"Cannot start ExcelWorker from state '{self._state}'.",
                )

            self._thread = Thread(
                target=self._run,
                name="excel-bridge-worker",
                daemon=True,
            )
            self._state = WorkerState.RUNNING
            self._thread.start()

    def submit[T](self, operation: Callable[[], T]) -> Future[T]:
        """Enqueue a zero-argument callable to run on the worker thread."""
        with self._state_lock:
            if self._state is not WorkerState.RUNNING:
                raise BridgeError(
                    code=ErrorCode.EXCEL_UNAVAILABLE,
                    message=f"Excel worker is not accepting operations (state: {self._state}).",
                )

            future: Future[T] = Future()

            try:
                self._queue.put_nowait((future, operation))
            except Full as exc:
                raise BridgeError(
                    code=ErrorCode.EXCEL_UNAVAILABLE,
                    message=(
                        f"Excel operation queue is full ({self.max_queue_size} pending items)."
                    ),
                ) from exc

        return future

    def stop(self, timeout: float = 30.0) -> None:
        """Stop accepting new work and drain queued operations before exiting."""
        with self._state_lock:
            if self._state in (WorkerState.IDLE, WorkerState.STOPPED):
                self._state = WorkerState.STOPPED
                return

            if self._state is WorkerState.RUNNING:
                self._state = WorkerState.STOPPING
                # Put sentinel with blocking timeout so shutdown waits for a queue slot if full.
                self._queue.put(_STOP_SENTINEL, timeout=timeout)

            thread = self._thread

        if thread is not None and thread.is_alive():
            thread.join(timeout=timeout)

        with self._state_lock:
            self._state = WorkerState.STOPPED

    def _run(self) -> None:
        while True:
            item = self._queue.get()

            if item is _STOP_SENTINEL:
                self._queue.task_done()
                return

            future, operation = item

            try:
                if future.set_running_or_notify_cancel():
                    result = operation()
                    future.set_result(result)
            except Exception as exc:
                future.set_exception(exc)
            finally:
                self._queue.task_done()
