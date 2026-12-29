"""PDF text extraction in worker processes, off the GIL.

pypdf is pure Python: reading a PDF on a download thread holds the GIL, and embedding in the
same process fell from 11.4 to 0.4 passages/s on the owner's M1 Pro, while reading the PDFs
in separate processes left it at 10.5-11.5. `PdfPool.text(data)` runs `pdftext.pdf_text` in
one of `processes` spawned processes ("spawn": no fork while sqlite connections and threads
are open) and waits for it on the calling (fetch) thread. The executor is made at the first
call, so a run that reads no PDF starts no process.

Errors: an unreadable PDF is the worker's PdfTextError, as in-thread. A worker that dies
(a crash, the OOM killer) breaks the executor: the next call makes a fresh one, and each PDF
that was in it is read again alone in a process of its own; one that kills that process too
fails with PdfTextError (charged like any unreadable PDF), the others are read. `close()` (pause, stop,
the run's end) cancels what is queued, terminates the processes (killing any still alive after
TERMINATE_WAIT) and wakes every caller with `Stopped` within WAIT: the units abandoned stay
listed, downloaded again next run, and no child process outlives the run.
"""
from __future__ import annotations

import multiprocessing
import threading
import time
from concurrent.futures import Future, ProcessPoolExecutor
from concurrent.futures import TimeoutError as FutureTimeout
from concurrent.futures.process import BrokenProcessPool
from typing import Callable

from crecsearch import pdftext
from crecsearch.govinfo import Stopped

START_METHOD = "spawn"
WAIT = 0.2               # seconds between a waiting caller's checks for close()
TERMINATE_WAIT = 2.0     # seconds close() gives terminated processes before killing them
WORKER: Callable[[bytes], tuple[int, str]] = pdftext.worker_text  # (a seam for tests)


class PdfPool:
    """`processes` spawned processes reading PDFs' text layers; `text` is thread-safe."""

    def __init__(self, processes: int, *, worker: Callable[[bytes], tuple[int, str]] | None = None):
        if processes < 1:
            raise ValueError("a PDF pool needs at least one process")
        self.processes = processes
        self.worker = worker  # None: the module's WORKER at the first call
        self.start_method = START_METHOD
        self.worker_pids: set[int] = set()  # processes that returned a text (for the log, tests)
        self._lock = threading.Lock()
        self._closed = threading.Event()
        self._executor: ProcessPoolExecutor | None = None
        self._alone: set[ProcessPoolExecutor] = set()  # one-process executors re-reading a PDF

    @property
    def started(self) -> bool:
        return self._executor is not None

    def process_pids(self) -> list[int]:
        """The current executor's processes (none before the first call)."""
        ex = self._executor
        return list((getattr(ex, "_processes", None) or {}).keys()) if ex is not None else []

    def _new_executor(self, processes: int) -> ProcessPoolExecutor:
        if self.worker is None:
            self.worker = WORKER
        return ProcessPoolExecutor(max_workers=processes,
                                   mp_context=multiprocessing.get_context(START_METHOD),
                                   initializer=pdftext.worker_init)

    def _current(self) -> ProcessPoolExecutor:
        with self._lock:
            if self._closed.is_set():
                raise Stopped("the PDF pool was shut down")
            if self._executor is None:
                self._executor = self._new_executor(self.processes)
            return self._executor

    def _broken(self, ex: ProcessPoolExecutor) -> None:
        """Drop a broken executor (once, whichever caller sees it first): the next call makes
        a fresh one."""
        with self._lock:
            if self._executor is not ex:
                return
            self._executor = None
        _shutdown(ex)

    def text(self, data: bytes) -> str:
        """The PDF's text layer (`pdftext.pdf_text`), read in a pool process. PdfTextError if
        it can't be read or its process died; Stopped once the pool is closed. A process
        dying breaks the whole executor, and which of its PDFs killed it is unknown: each PDF
        in it is read again alone, in a process of its own, so only the one that kills its
        process again fails."""
        ex = self._current()
        try:
            return self._read(ex, data)
        except _Broken:
            self._broken(ex)
        with self._lock:
            if self._closed.is_set():
                raise Stopped("the PDF pool was shut down")
            alone = self._new_executor(1)
            self._alone.add(alone)
        try:
            return self._read(alone, data)
        except _Broken as e:
            raise pdftext.PdfTextError(f"PDF text process failed: {e.__cause__ or e}") from e
        finally:
            with self._lock:
                self._alone.discard(alone)
            _shutdown(alone)

    def _read(self, ex: ProcessPoolExecutor, data: bytes) -> str:
        try:
            future: Future = ex.submit(self.worker, data)
        except (BrokenProcessPool, RuntimeError) as e:  # broken, or shut down meanwhile
            if self._closed.is_set():
                raise Stopped("the PDF pool was shut down") from e
            raise _Broken(str(e)) from e
        while True:
            if self._closed.is_set():
                future.cancel()
                raise Stopped("the PDF pool was shut down")
            try:
                pid, text = future.result(timeout=WAIT)
            except FutureTimeout:
                continue
            except BrokenProcessPool as e:
                if self._closed.is_set():
                    raise Stopped("the PDF pool was shut down") from e
                raise _Broken(str(e)) from e
            except pdftext.PdfTextError:
                raise
            except Exception as e:  # anything else from the worker is the PDF's
                raise pdftext.PdfTextError(f"PDF text process failed: {type(e).__name__}: {e}") from e
            self.worker_pids.add(pid)
            return text

    def close(self) -> None:
        """Stop for good: queued work cancelled, processes ended, waiting callers Stopped."""
        with self._lock:
            self._closed.set()
            ex, self._executor = self._executor, None
            alone, self._alone = list(self._alone), set()
        for e in ([ex] if ex is not None else []) + alone:
            _shutdown(e)


class _Broken(Exception):
    """An executor's process died (BrokenProcessPool) while the pool is open."""


def _shutdown(ex: ProcessPoolExecutor) -> None:
    """Shut an executor down without waiting for the PDFs in its processes: terminate them
    (killed after TERMINATE_WAIT), reap them, and let its manager thread end."""
    procs = list((getattr(ex, "_processes", None) or {}).values())
    manager = getattr(ex, "_executor_manager_thread", None)  # (shutdown forgets it)
    ex.shutdown(wait=False, cancel_futures=True)
    for p in procs:
        if p.is_alive():
            p.terminate()
    end = time.monotonic() + TERMINATE_WAIT
    # the manager thread reaps them too: let it end first, so no reaping races ours
    if manager is not None and manager is not threading.current_thread():
        manager.join(TERMINATE_WAIT)
    for p in procs:
        p.join(max(0.0, end - time.monotonic()))
        if p.is_alive():
            p.kill()
            p.join(1.0)
