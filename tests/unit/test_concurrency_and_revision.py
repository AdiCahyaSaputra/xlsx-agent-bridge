"""Unit tests for ExcelWorker, OperationQueue, and RevisionManager."""

import asyncio
import threading
import time

import pytest

from excel_bridge.core.operation_queue import OperationQueue
from excel_bridge.core.revision import RevisionManager, compute_range_hash
from excel_bridge.core.worker import ExcelWorker, WorkerState
from excel_bridge.models.common import (
    BridgeError,
    ErrorCode,
    ExcelCellError,
    ExcelErrorCode,
)


@pytest.mark.asyncio
async def test_operation_queue_serializes_concurrent_calls_on_single_thread() -> None:
    worker = ExcelWorker(max_queue_size=16)
    worker.start()
    queue = OperationQueue(worker=worker, operation_timeout=5.0)
    active_count = 0
    max_concurrent = 0
    observed_threads: set[int] = set()
    completed_order: list[int] = []

    def make_op(item: int):
        def run() -> int:
            nonlocal active_count, max_concurrent
            active_count += 1
            max_concurrent = max(max_concurrent, active_count)
            observed_threads.add(threading.get_ident())
            time.sleep(0.01)
            completed_order.append(item)
            active_count -= 1
            return item * 10

        return run

    try:
        results = await asyncio.gather(*[queue.execute(operation=make_op(idx)) for idx in range(6)])
    finally:
        worker.stop(timeout=5.0)

    assert results == [0, 10, 20, 30, 40, 50]
    assert completed_order == [0, 1, 2, 3, 4, 5]
    assert max_concurrent == 1
    assert len(observed_threads) == 1
    assert worker.state is WorkerState.STOPPED


def test_worker_rejects_submissions_when_full_or_stopped() -> None:
    blocker = threading.Event()
    started = threading.Event()
    worker = ExcelWorker(max_queue_size=1)

    with pytest.raises(BridgeError) as idle_err:
        worker.submit(lambda: 1)
    assert idle_err.value.code is ErrorCode.EXCEL_UNAVAILABLE

    worker.start()

    try:

        def blocking_op() -> str:
            started.set()
            blocker.wait(timeout=2.0)
            return "done"

        first = worker.submit(blocking_op)
        assert started.wait(timeout=2.0) is True
        second = worker.submit(lambda: "queued")

        with pytest.raises(BridgeError) as full_err:
            worker.submit(lambda: "overflow")
        assert full_err.value.code is ErrorCode.EXCEL_UNAVAILABLE

        blocker.set()
        assert first.result(timeout=2.0) == "done"
        assert second.result(timeout=2.0) == "queued"
    finally:
        blocker.set()
        worker.stop(timeout=5.0)

    with pytest.raises(BridgeError) as stopped_err:
        worker.submit(lambda: 1)
    assert stopped_err.value.code is ErrorCode.EXCEL_UNAVAILABLE


@pytest.mark.asyncio
async def test_operation_timeout_lets_started_write_finish_and_cancels_queued_op() -> None:
    started = threading.Event()
    finished = threading.Event()
    queued_ran = False
    worker = ExcelWorker(max_queue_size=4)
    worker.start()
    queue = OperationQueue(worker=worker, operation_timeout=0.05)

    def slow_write() -> str:
        started.set()
        time.sleep(0.12)
        finished.set()
        return "committed"

    def queued_op() -> str:
        nonlocal queued_ran
        queued_ran = True
        return "should-not-run"

    try:
        slow_task = asyncio.create_task(queue.execute(operation=slow_write, timeout=0.05))
        assert await asyncio.to_thread(started.wait, 2.0) is True

        queued_task = asyncio.create_task(queue.execute(operation=queued_op, timeout=0.02))

        with pytest.raises(BridgeError) as queued_err:
            await queued_task
        assert queued_err.value.code is ErrorCode.OPERATION_TIMEOUT

        with pytest.raises(BridgeError) as slow_err:
            await slow_task
        assert slow_err.value.code is ErrorCode.OPERATION_TIMEOUT

        # In-flight write completes cleanly even after caller timed out.
        assert await asyncio.to_thread(finished.wait, 2.0) is True
        assert queued_ran is False
    finally:
        worker.stop(timeout=5.0)


def test_revision_manager_hashes_canonically_and_rejects_stale_writes() -> None:
    hash_value_only = compute_range_hash(
        values=[["Cash", 1000, ExcelCellError(code=ExcelErrorCode.DIV_ZERO)]],
        formulas=[["Cash", "1000", "=1/0"]],
    )
    hash_same = compute_range_hash(
        values=[["Cash", 1000, ExcelCellError(code=ExcelErrorCode.DIV_ZERO)]],
        formulas=[["Cash", "1000", "=1/0"]],
    )
    hash_different_formula = compute_range_hash(
        values=[["Cash", 1000, ExcelCellError(code=ExcelErrorCode.DIV_ZERO)]],
        formulas=[["Cash", "=500+500", "=1/0"]],
    )

    assert hash_value_only.startswith("sha256:")
    assert hash_value_only == hash_same
    assert hash_value_only != hash_different_formula

    manager = RevisionManager(
        range_reader=lambda sheet, address: {
            "values": [["Cash", 1000]],
            "formulas": [["Cash", "1000"]],
        }
    )
    actual_hash = manager.get_range_hash("Journal", "A1:B1")

    assert manager.validate_write(expected_hash=actual_hash, actual_hash=actual_hash) is True
    assert manager.record_change(operation_id="op-1", sheet="Journal", address="A1:B1") == 1
    assert manager.get_revision() == 1

    with pytest.raises(BridgeError) as conflict_err:
        manager.assert_write_hash(
            expected_hash="sha256:stale",
            actual_hash=actual_hash,
            sheet="Journal",
            address="A1:B1",
        )
    assert conflict_err.value.code is ErrorCode.REVISION_CONFLICT
