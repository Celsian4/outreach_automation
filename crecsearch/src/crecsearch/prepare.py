"""Preparing saved units for embedding (read the raw files, parse, split) in worker processes.

On a fast GPU the embed loop's own preparation became the bottleneck: reading a scanned
section's OCR text, finding its pages and cutting it into passages is pure Python, about
250 passages/s on one fast core and far less on Colab's, while the GPU waits. With
`prepare_processes` above 0 the embed loop hands units already downloaded (their raw files on
disk) to that many spawned processes ("spawn": no fork while sqlite connections, threads and
the model are open) and keeps up to `AHEAD` per process in flight, so the GPU embeds one group
while the next are prepared. 0 (the default): prepared on the embed thread, as before.

A worker returns ("ok", unit, debates, texts), ("read", message) when the raw files are
missing or damaged (the unit is downloaded again), or ("parse", message) when the unit's own
data can't be parsed or split; exceptions never cross the process boundary. Log lines a
source writes in a worker (page-number notes) go to the run's log file ($CRECSEARCH_LOG, set
by `crecsearch index`), else to that process's stderr.
"""
from __future__ import annotations

import logging
import multiprocessing
import os
import signal
import sqlite3
from concurrent.futures import Future, ProcessPoolExecutor
from pathlib import Path

from crecsearch.config import Config

__all__ = ["AHEAD", "START_METHOD", "Preparer", "prepare_unit", "worker_init"]

START_METHOD = "spawn"
AHEAD = 4  # units in flight per process


def worker_init() -> None:
    """In a worker: ignore Ctrl-C (it reaches the whole process group; the main process pauses
    the run and shuts the workers down), and log to the run's log file, as the main process
    does (cli._log_to)."""
    signal.signal(signal.SIGINT, signal.SIG_IGN)
    path = os.environ.get("CRECSEARCH_LOG")
    if not path:
        return
    handler = logging.FileHandler(path, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s",
                                           "%Y-%m-%d %H:%M:%S"))
    root = logging.getLogger("crecsearch")
    root.addHandler(handler)
    root.setLevel(logging.INFO)
    root.propagate = False


def _config(settings: dict[str, str]) -> Config:
    cfg = Config(sqlite3.connect(":memory:"))
    for name, value in settings.items():
        cfg._store(name, value)
    return cfg


def prepare_unit(home: str, src, ref, settings: dict[str, str]) -> tuple:
    """Read, parse and split one saved unit (runs in a worker, or inline in tests)."""
    from crecsearch.indexer import _read_raw  # (late: indexer imports this module)

    try:
        raw = _read_raw(Path(home), ref)
    except (OSError, EOFError, ValueError) as exc:
        return ("read", f"{type(exc).__name__}: {exc}")
    try:
        unit = src.parse(raw)
        debates = src.split(unit, raw, _config(settings))
    except Exception as exc:  # the unit's own data
        return ("parse", f"{type(exc).__name__}: {exc}")
    return ("ok", unit, debates, [p.embed_text for _, ps in debates for p in ps])


def settings_of(cfg: Config) -> dict[str, str]:
    """Every stored setting (the worker's Config falls back to DEFAULTS for the rest)."""
    return dict(cfg.conn.execute("SELECT name, value FROM meta").fetchall())


class Preparer:
    """`processes` spawned processes preparing units; made at the first `submit`."""

    def __init__(self, processes: int, home: Path, settings: dict[str, str]):
        if processes < 1:
            raise ValueError("a preparer needs at least one process")
        self.processes, self.home, self.settings = processes, str(home), settings
        self._executor: ProcessPoolExecutor | None = None

    @property
    def window(self) -> int:
        return self.processes * AHEAD

    def submit(self, src, ref) -> Future:
        if self._executor is None:
            self._executor = ProcessPoolExecutor(
                max_workers=self.processes, mp_context=multiprocessing.get_context(START_METHOD),
                initializer=worker_init)
        return self._executor.submit(prepare_unit, self.home, src, ref, self.settings)

    def close(self) -> None:
        if self._executor is not None:
            self._executor.shutdown(wait=True, cancel_futures=True)  # (running ones finish: seconds)
            self._executor = None
