"""Resumable staged indexer: list, download, then parse, split, embed and store, newest year first.

Two loops: a download thread (lists each source's units a year at a time, then fetches them,
storing the raw summary and body gzipped under `home/raw/<source>/<package>/` when `keep_raw`,
or handing them over in a bounded in-memory queue otherwise) and the embed loop in the calling
thread (the only code that touches the Index). Either can run alone (`only="download"` /
`only="embed"`).

Saved progress: every `batch_passages` passages or `batch_seconds` seconds the embed loop
flushes vector shards and only then marks the batch's units indexed in `progress.db`. A kill
at any point loses at most that batch; the next run redoes it and skips units the Index already
holds. A `home/PAUSE` file, the `stop` event or Ctrl+C stops both loops after the current unit
and saves; a second Ctrl+C stops at once.
"""
from __future__ import annotations

import gzip
import json
import os
import queue
import signal
import sqlite3
import sys
import threading
import time
from collections import deque
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Callable, Sequence

import numpy as np

from crecsearch.config import Config
from crecsearch.embed import quantize
from crecsearch.index import DB_NAME, Index
from crecsearch.model import Debate, Passage, Unit
from crecsearch.progress import Progress, Status
from crecsearch.sources import DEFAULT_REGISTRY, RawUnit, Registry, Source, UnitRef

__all__ = ["run", "Status", "sigint_handler", "raw_paths", "PAUSE_NAME", "PROGRESS_NAME"]

PAUSE_NAME = "PAUSE"
PROGRESS_NAME = "progress.db"
RAW_DIR = "raw"
EMBED_GROUP = 256        # passages per embedding call (fewer when a batch is nearly full)
TAKE = 64                # downloaded units read from progress.db at a time
QUEUE_UNITS = 64         # bound of the in-memory queue when raw files aren't kept
STATUS_EVERY = 5.0       # seconds between on_status calls while waiting
WAIT = 0.2               # seconds the embed loop waits for downloads
EMBED_FAIL_LIMIT = 25    # this many units in a row failing to embed stops the run
_replace = os.replace    # (a seam for the interruption tests)


# ---- raw files ---------------------------------------------------------------------------
def _safe(part: str) -> str:
    if not part or "/" in part or "\\" in part or part in (".", "..") or "\0" in part:
        raise ValueError(f"not usable as a file name: {part!r}")
    return part


def raw_paths(home: Path, ref: UnitRef) -> tuple[Path, Path]:
    """(summary .json.gz, body .htm.gz) of a unit's kept raw files."""
    d = Path(home) / RAW_DIR / _safe(ref.source) / _safe(ref.package_id)
    g = _safe(ref.granule_id)
    return d / f"{g}.json.gz", d / f"{g}.htm.gz"


def _write_raw(home: Path, raw: RawUnit) -> None:
    """Write both files to `.tmp`, fsync, rename into place (a crash never leaves half a file)."""
    js, htm = raw_paths(home, raw.ref)
    js.parent.mkdir(parents=True, exist_ok=True)
    for path, data in ((htm, raw.html), (js, json.dumps(raw.summary).encode())):
        tmp = path.with_name(path.name + ".tmp")
        with open(tmp, "wb") as fh:
            fh.write(gzip.compress(data, mtime=0))
            fh.flush()
            os.fsync(fh.fileno())
        _replace(tmp, path)


def _read_raw(home: Path, ref: UnitRef) -> RawUnit:
    js, htm = raw_paths(home, ref)
    return RawUnit(ref, json.loads(gzip.decompress(js.read_bytes())), gzip.decompress(htm.read_bytes()))


# ---- helpers -----------------------------------------------------------------------------
def sigint_handler(stop: threading.Event) -> Callable:
    """First Ctrl+C: set `stop` (finish the current unit, save, exit). Second: stop at once."""
    presses = [0]

    def handler(signum, frame):
        presses[0] += 1
        if presses[0] > 1:
            raise KeyboardInterrupt
        stop.set()
        print("Pausing after the current batch; press Ctrl+C again to stop now.", file=sys.stderr)
    return handler


def _read_config(home: Path) -> Config:
    """The index settings, read without opening the Index (so without its writer lock)."""
    mem = sqlite3.connect(":memory:", check_same_thread=False)
    cfg = Config(mem)
    db = Path(home) / DB_NAME
    if db.is_file():
        src = sqlite3.connect(db.absolute().as_uri() + "?mode=ro", uri=True, timeout=30)
        try:
            rows = src.execute("SELECT name, value FROM meta").fetchall()
        except sqlite3.OperationalError:
            rows = []
        finally:
            src.close()
        mem.executemany("INSERT INTO meta(name, value) VALUES (?, ?)", rows)
        mem.commit()
    return cfg


def _message(exc: BaseException) -> str:
    text = str(exc).strip()
    return f"{type(exc).__name__}: {text}" if text else type(exc).__name__


@dataclass
class _Item:
    source: str
    unit_id: str
    package_id: str
    year: int
    raw: RawUnit | None = None   # None: read the kept raw files

    @property
    def key(self) -> tuple[str, str]:
        return (self.source, self.unit_id)

    @property
    def ref(self) -> UnitRef:
        return UnitRef(self.source, self.package_id, self.unit_id)


@dataclass
class _Prepared:
    item: _Item
    unit: Unit
    debates: list[tuple[Debate, list[Passage]]]
    texts: list[str]


class _Run:
    def __init__(self, home: Path, client, embedder, srcs: dict[str, Source], ranges, start: date,
                 end: date, stop: threading.Event, on_status, only, index: Index | None,
                 cfg: Config, progress: Progress, clock):
        self.home, self.client, self.embedder, self.srcs = home, client, embedder, srcs
        self.ranges, self.start, self.end = ranges, start, end
        self.stop, self.on_status, self.only = stop, on_status, only
        self.index, self.cfg, self.progress, self.clock = index, cfg, progress, clock
        self.names = list(srcs)
        self.year_min = min(lo for lo, _ in ranges.values()) if ranges else end.year
        self.year_max = max(hi for _, hi in ranges.values()) if ranges else end.year
        self.keep_raw = cfg.int("keep_raw") == 1
        self.batch_passages = cfg.int("batch_passages")
        self.batch_seconds = cfg.int("batch_seconds")
        self.pause_path = home / PAUSE_NAME
        self.halt = threading.Event()            # the run is failing: download thread exits
        self.ready = threading.Event()           # a unit was downloaded
        self.download_done = threading.Event()
        self.download_error: BaseException | None = None
        self.embed_error: BaseException | None = None  # too many failures in a row
        self.queue: queue.Queue = queue.Queue(maxsize=QUEUE_UNITS)
        self.queued: set[tuple[str, str]] = set()   # handed to the embed loop in memory
        self.claimed: set[tuple[str, str]] = set()  # taken by the embed loop, not yet marked
        self.last_status = clock()

    # ---- shared ----------------------------------------------------------------------
    def stopping(self) -> bool:
        if not self.stop.is_set() and self.pause_path.exists():
            self.stop.set()
        return self.stop.is_set()

    def _halted(self) -> bool:
        return self.halt.is_set() or self.stopping()

    def _status(self, state: str = "running") -> Status:
        status = self.progress.status(state=state)
        if self.on_status is not None:
            self.on_status(status)
        self.last_status = self.clock()
        return status

    def _reset_failed(self) -> None:
        """Failed units in scope get a fresh set of attempts on every run."""
        keys = []
        for source, unit_id, package_id, _year in self.progress.failed(self.names, self.year_min,
                                                                       self.year_max):
            js, htm = raw_paths(self.home, UnitRef(source, package_id, unit_id))
            keys.append((source, unit_id, "downloaded" if js.is_file() and htm.is_file() else "listed"))
        if keys:
            self.progress.retry(keys)

    # ---- download thread -------------------------------------------------------------
    def download(self) -> None:
        try:
            for year in range(self.year_max, self.year_min - 1, -1):
                names = [n for n in self.names if self.ranges[n][0] <= year <= self.ranges[n][1]]
                for name in names:
                    if self._halted():
                        return
                    self._list(name, year)
                if self._halted():
                    return
                self._download_year(names, year)
                if self._halted():
                    return
        except BaseException as exc:  # handed to the main thread, which saves and re-raises
            self.download_error = exc
        finally:
            self.download_done.set()
            self.ready.set()

    def _list(self, name: str, year: int) -> None:
        first = max(self.start, date(year, 1, 1))
        last = min(self.end, date(year, 12, 31))
        if self.progress.is_listed(name, first, last):
            return
        units = []
        try:
            for ref in self.srcs[name].list_units(self.client, first, last):
                if self._halted():
                    return  # not recorded as listed: listed again next time
                units.append((ref.granule_id, ref.package_id, year))
        except Exception as exc:
            self.progress.log_error(name, f"listing {first}..{last}", _message(exc))
            return
        self.progress.add_listed(name, first, last, units)

    def _download_year(self, names: list[str], year: int) -> None:
        if not names:
            return
        while True:  # passes until every unit of the year is downloaded or failed for good
            rows = self.progress.pending("listed", names, year, year, exclude=self.queued)
            if not rows:
                return
            for source, unit_id, package_id, y in rows:
                if self._halted():
                    return
                item = _Item(source, unit_id, package_id, y)
                try:
                    raw_paths(self.home, item.ref)
                    raw = self.srcs[source].fetch(self.client, item.ref)
                except Exception as exc:
                    self.progress.mark_failure(source, unit_id, _message(exc))
                    continue
                raw = RawUnit(item.ref, raw.summary, raw.html)
                if self.keep_raw:
                    _write_raw(self.home, raw)  # disk errors are fatal, not the unit's fault
                    self.progress.mark_downloaded(source, unit_id)
                    self.ready.set()
                else:
                    item.raw = raw
                    self.queued.add(item.key)
                    while True:
                        try:
                            self.queue.put(item, timeout=WAIT)
                            break
                        except queue.Full:
                            if self._halted():
                                return  # still "listed": downloaded again next run
                    self.ready.set()

    # ---- embed loop (the only code using the Index) -----------------------------------
    def embed(self) -> None:
        buffer: deque[_Item] = deque()
        batch: list[_Item] = []
        batch_n = 0
        batch_t: float | None = None
        fails = [0]
        while True:
            if self.stopping() or self.download_error is not None or self.embed_error is not None:
                break
            downloads_over = self.download_done.is_set()
            group: list[_Prepared] = []
            texts = 0
            want = min(EMBED_GROUP, max(1, self.batch_passages - batch_n))
            while texts < want and self.embed_error is None:
                item = self._next(buffer)
                if item is None:
                    break
                prepared = self._prepare(item, buffer, fails)
                if prepared is not None:
                    group.append(prepared)
                    texts += len(prepared.texts)
            if group:
                for p in self._embed_and_add(group, buffer, fails):
                    batch.append(p.item)
                    batch_n += len(p.texts)
                    if batch_t is None:
                        batch_t = self.clock()
            if batch and (batch_n >= self.batch_passages
                          or self.clock() - batch_t >= self.batch_seconds):
                self._commit(batch, batch_n)
                batch, batch_n, batch_t = [], 0, None
                self._status()
            if not group and not buffer:
                if downloads_over:
                    break
                self.ready.wait(WAIT)
                self.ready.clear()
                if self.clock() - self.last_status >= STATUS_EVERY:
                    self._status()
        self._commit(batch, batch_n)

    def _next(self, buffer: deque) -> _Item | None:
        if buffer:
            return buffer.popleft()
        rows = self.progress.pending("downloaded", self.names, self.year_min, self.year_max,
                                     limit=TAKE, exclude=self.claimed)
        if rows:
            for source, unit_id, package_id, year in rows:
                self.claimed.add((source, unit_id))
                buffer.append(_Item(source, unit_id, package_id, year))
            return buffer.popleft()
        try:
            item = self.queue.get_nowait()
        except queue.Empty:
            return None
        self.claimed.add(item.key)
        return item

    def _fail(self, item: _Item, exc: BaseException, buffer: deque, *, back_to: str | None = None) -> None:
        stage = self.progress.mark_failure(item.source, item.unit_id, _message(exc), back_to=back_to)
        if stage == "failed" or back_to is not None:
            self.claimed.discard(item.key)
            self.queued.discard(item.key)
        else:
            buffer.append(item)  # another attempt later in this run

    def _prepare(self, item: _Item, buffer: deque, fails: list) -> _Prepared | None:
        raw = item.raw
        if raw is None:
            try:
                raw = _read_raw(self.home, item.ref)
            except (OSError, EOFError, ValueError) as exc:  # missing or damaged: download again
                self._fail(item, exc, buffer, back_to="listed")
                return None
        src = self.srcs[item.source]
        try:
            unit = src.parse(raw)
            if self.index.has_unit(unit.source, unit.unit_id):
                # stored before the last run stopped, not yet marked: mark it now
                self.progress.mark_indexed([item.key], passages=0)
                self.claimed.discard(item.key)
                self.queued.discard(item.key)
                return None
            debates = src.split(unit, raw, self.cfg)
        except Exception as exc:
            self._embed_failed(item, exc, buffer, fails)
            return None
        return _Prepared(item, unit, debates, [p.text for _, ps in debates for p in ps])

    def _embed_failed(self, item: _Item, exc: BaseException, buffer: deque, fails: list) -> None:
        self._fail(item, exc, buffer)
        fails[0] += 1
        if fails[0] >= EMBED_FAIL_LIMIT and self.embed_error is None:
            # something systematic (model, settings), not one bad unit: save and stop
            self.embed_error = RuntimeError(
                f"{fails[0]} attempts in a row could not be parsed, split, embedded or stored; "
                f"last: {item.source} {item.unit_id}: {_message(exc)}")

    def _embed_and_add(self, group: list[_Prepared], buffer: deque, fails: list) -> list[_Prepared]:
        texts = [t for p in group for t in p.texts]
        try:
            vecs = np.asarray(self.embedder.documents(texts))
            if vecs.ndim != 2 or vecs.shape[0] != len(texts):
                raise ValueError(f"embedder returned shape {vecs.shape} for {len(texts)} texts")
        except Exception as exc:
            if len(group) > 1:  # find the unit at fault
                return [p for one in group for p in self._embed_and_add([one], buffer, fails)]
            self._embed_failed(group[0].item, exc, buffer, fails)
            return []
        q = quantize(vecs)
        added, i = [], 0
        for p in group:
            n = len(p.texts)
            try:
                self.index.add(p.unit, p.debates, q[i:i + n])
            except ValueError as exc:  # the unit's data was refused; nothing stored
                self._embed_failed(p.item, exc, buffer, fails)
            else:
                added.append(p)
                fails[0] = 0
            i += n
        return added

    def _commit(self, batch: Sequence[_Item], passages: int) -> None:
        """Save: vectors into their shards, then (only then) the units as indexed."""
        self.index.flush_shards()
        if not batch:
            return
        self.progress.mark_indexed([it.key for it in batch], passages=passages)
        for it in batch:
            self.claimed.discard(it.key)
            self.queued.discard(it.key)
            if not self.keep_raw:
                for path in raw_paths(self.home, it.ref):
                    path.unlink(missing_ok=True)

    # ---- driver ----------------------------------------------------------------------
    def go(self) -> Status:
        self.progress.set_started(time.time())
        self._reset_failed()
        thread = None
        previous = None
        if threading.current_thread() is threading.main_thread():
            previous = signal.signal(signal.SIGINT, sigint_handler(self.stop))
        try:
            if self.only != "embed":
                thread = threading.Thread(target=self.download, name="crecsearch-download",
                                          daemon=True)
                thread.start()
            else:
                self.download_done.set()
            if self.only != "download":
                self.embed()
                if self.embed_error is not None:
                    self.halt.set()  # don't download on while nothing can be embedded
            else:
                while thread.is_alive():
                    thread.join(STATUS_EVERY)
                    if thread.is_alive():
                        self._status()
            if thread is not None:
                thread.join()
            for error in (self.download_error, self.embed_error):
                if error is not None:
                    raise error
            return self._status("paused" if self.stop.is_set() else "done")
        except BaseException as exc:
            self.halt.set()
            if thread is not None and not isinstance(exc, KeyboardInterrupt):
                thread.join()
            raise
        finally:
            if previous is not None:
                signal.signal(signal.SIGINT, previous)
            if thread is None or not thread.is_alive():
                self.progress.close()


def _ranges(srcs: dict[str, Source], cfg: Config, start: date, end: date) -> dict[str, tuple[int, int]]:
    """Each source's years to index: its own years, narrowed by `sources_enabled` and start..end."""
    enabled = cfg.sources_enabled
    out = {}
    for name, src in srcs.items():
        lo, hi = src.years[0], src.years[1] if src.years[1] is not None else end.year
        if name in enabled:
            lo = max(lo, enabled[name][0])
            if enabled[name][1] is not None:
                hi = min(hi, enabled[name][1])
        lo, hi = max(lo, start.year), min(hi, end.year)
        if lo <= hi:
            out[name] = (lo, hi)
    return out


def run(home: Path, client, embedder, *, sources: list[str], start: date, end: date,
        stop: threading.Event, on_status: Callable[[Status], None] | None = None,
        only: str | None = None, registry: Registry | None = None,
        clock: Callable[[], float] = time.monotonic) -> Status:
    """Index `sources` for issues dated start..end into the index at `home`, resuming any
    earlier run. Returns the final Status ("done", or "paused" when stopped on request)."""
    if only not in (None, "download", "embed"):
        raise ValueError(f'only must be "download" or "embed", not {only!r}')
    if start > end:
        raise ValueError("start is after end")
    home = Path(home)
    reg = registry if registry is not None else DEFAULT_REGISTRY
    srcs = {name: reg.get(name) for name in sources}
    home.mkdir(parents=True, exist_ok=True)
    (home / PAUSE_NAME).unlink(missing_ok=True)
    index = Index(home) if only != "download" else None
    try:
        cfg = index.config if index is not None else _read_config(home)
        if only == "download" and cfg.int("keep_raw") != 1:
            raise ValueError("Downloading alone needs keep_raw=1 (downloads are kept only on disk).")
        progress = Progress(home / PROGRESS_NAME)
        return _Run(home, client, embedder, srcs, _ranges(srcs, cfg, start, end), start, end, stop,
                    on_status, only, index, cfg, progress, clock).go()
    finally:
        if index is not None:
            index.close()
