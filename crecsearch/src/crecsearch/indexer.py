"""Resumable staged indexer: list, download, then parse, split, embed and store, newest year first.

Two loops: a download thread (lists each source's units a year at a time, then fetches them,
several at once on fetch threads that only make requests, and records each one
itself: the raw summary and body stored gzipped under `home/raw/<source>/<package>/` when
`keep_raw`, or handed over in a bounded in-memory queue otherwise) and the embed loop in the
calling thread (the only code that touches the Index). Only those two threads write progress.db
(serialised by its lock); fetch threads write nothing, so a stop never leaves a unit half
recorded: a fetch not yet recorded leaves its unit "listed", downloaded again next run. Either
loop can run alone (`only="download"` / `only="embed"`).

Downloads at once: `download_workers` with `download_adaptive` 0; with it on (the default)
the count starts there and adapts to govinfo's throughput between hand-outs (see adaptive:
one more while it pays, half on network errors, and a ceiling below the count at which govinfo
asked to slow down, kept in progress.db until `download_max` is set again). A change never
cancels a download in flight. A source reading PDFs (`reads_pdfs`) has their text read in
`pdf_processes` spawned processes (crecsearch.pdfpool, off the GIL the embedder needs; 0: on
the fetch threads), made at the first PDF and shut down when the run ends, pause included.

Saved progress: every `batch_passages` passages or `batch_seconds` seconds the embed loop
flushes vector shards and only then marks the batch's units indexed in `progress.db`. A kill
at any point loses at most that batch; the next run redoes it and skips units the Index already
holds. A `home/PAUSE` file, the `stop` event or Ctrl+C stops both loops after the current unit
and saves; a second Ctrl+C stops at once. Stopping never waits more than JOIN_TIMEOUT for the
download thread (it is crash-safe), and the govinfo client's waits check for a stop.

Failures: a unit failing MAX_ATTEMPTS times is marked failed and the run goes on; units failed
in an earlier run are tried again after this run's fresh work. A request failing in a way
that may be govinfo's (network error, 429/5xx after every retry, 401/403) is not charged until
a different request shows whether govinfo answers: if it does, the failure was the request's
own and is charged (a listing gets MAX_ATTEMPTS tries too); if not, govinfo is down, nothing is
charged, and the download thread waits, longer each time up to 15 minutes, probing between
waits. A run that finishes with a listing or units failed ends "incomplete", with the reasons
in its Status.

Bound edition first: for each year a daily-edition source and a bound-edition source both
cover (sources whose `edition` is "daily"/"bound" and that have `issue_parts`), the bound
sources are listed first, with the previous volume when it is in range (its last part prints
the year's first days; again on every run until the year is covered, so parts GPO publishes
later are found), and then asked whether they cover the year: every day the daily edition has
an issue for is printed in bound packages this index has listed in full (their units are in
progress). A day in a part never listed (the previous volume outside the bound source's years,
or a part published since the listing) is unproven, and so is the year. A covered year is
recorded in progress.db with each day's packages; unless `keep_daily_where_bound` is 1 its
daily edition is then neither listed nor downloaded, and once every unit of those packages is
indexed a run that wasn't paused ends by dropping the daily units dated on those days
(`Index.replace_daily_with_bound`) and forgetting their progress. A year not yet covered keeps
its daily edition (both editions are searchable meanwhile). If coverage can't be checked
(govinfo refuses), the year's daily edition waits for the next run and the run is "incomplete".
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
from typing import Callable, Iterable, Sequence

import numpy as np

from crecsearch import pdfpool, prepare
from crecsearch.adaptive import Concurrency
from crecsearch.config import Config
from crecsearch.embed import quantize
from crecsearch.govinfo import GovInfoError, Stopped
from crecsearch.index import DB_NAME, Index
from crecsearch.model import Debate, Passage, Unit
from crecsearch.progress import MAX_ATTEMPTS, Progress, Status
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
EMBED_FAIL_LIMIT = 25    # this many embedding/storing failures in a row stop the run
OUTAGE_AFTER = 5         # units in a row failing as if govinfo were down: probe it now
OUTAGE_WAITS = (30.0, 60.0, 120.0, 240.0, 480.0, 900.0)  # seconds between tries while down
OUTAGE_GIVE_UP = 3600.0  # seconds of waiting with only content down before the held are charged
PROBE_UNITS = 3          # distinct units whose content the outage probe asks for
JOIN_TIMEOUT = 10.0      # seconds a stopping run waits for the download thread
FETCH_NAME = "crecsearch-fetch"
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


def _unreachable(exc: BaseException) -> bool:
    """True if `exc` says govinfo is unreachable or refusing the key, not that the request is
    at fault: a network error, 429 or 5xx after every retry, or 401/403."""
    if isinstance(exc, GovInfoError):
        return exc.transient or exc.status in (401, 403)
    return isinstance(exc, (OSError, TimeoutError))


def edition_of(src: Source) -> str | None:
    """A source's edition ("daily" or "bound") if it can tell the days it covers and the
    packages printing them (`issue_parts`), else None (such sources take no part in preferring
    the bound edition)."""
    return getattr(src, "edition", None) if callable(getattr(src, "issue_parts", None)) else None


@dataclass
class _Item:
    source: str
    unit_id: str
    package_id: str
    year: int
    raw: RawUnit | None = None   # None: read the kept raw files
    seq: int = 0                 # its number when handed to a fetch thread (from 1)
    conc: int = 0                # the downloads at once allowed when it was handed out

    @property
    def key(self) -> tuple[str, str]:
        return (self.source, self.unit_id)

    @property
    def ref(self) -> UnitRef:
        return UnitRef(self.source, self.package_id, self.unit_id)


class _Fetchers:
    """`n` daemon threads fetching units for the download thread: each takes an _Item from
    `jobs`, calls `fetch(item)` (requests only: nothing is written) and puts (item, raw,
    error) on `results`. The download thread hands out at most `n` at a time and records the
    results itself. `close` lets them end after the fetch in hand (whose result nobody reads);
    being daemons, one stuck in a request never holds the process."""

    def __init__(self, n: int, fetch: Callable[[_Item], RawUnit]):
        self.fetch = fetch
        self.jobs: queue.Queue = queue.Queue()
        self.results: queue.Queue = queue.Queue()
        self.closed = threading.Event()
        self.threads: list[threading.Thread] = []
        self.ensure(n)

    def ensure(self, n: int) -> list[threading.Thread]:
        """Have at least `n` threads (more downloads at once allowed); returns those started.
        Threads are never ended early: with fewer allowed, fewer are handed out and the rest
        wait idle."""
        new = [threading.Thread(target=self._work, name=f"{FETCH_NAME}-{i}", daemon=True)
               for i in range(len(self.threads), n)]
        for t in new:
            t.start()
        self.threads += new
        return new

    def _work(self) -> None:
        while not self.closed.is_set():
            try:
                item = self.jobs.get(timeout=WAIT)
            except queue.Empty:
                continue
            if self.closed.is_set():
                return
            try:
                raw, error = self.fetch(item), None
            except BaseException as exc:  # handed over: the download thread decides
                raw, error = None, exc
            self.results.put((item, raw, error))

    def close(self) -> None:
        self.closed.set()


@dataclass
class _Prepared:
    item: _Item
    unit: Unit
    debates: list[tuple[Debate, list[Passage]]]
    texts: list[str]


class _OutOfMemory(Exception):
    """The embedder kept running out of memory: the run was paused."""


class _Run:
    def __init__(self, home: Path, client, embedder, srcs: dict[str, Source], ranges, start: date,
                 end: date, stop: threading.Event, on_status, only, index: Index | None,
                 cfg: Config, progress: Progress, clock, relist_years=frozenset(),
                 retry_failed: bool = False, on_retry: Callable[[int, int], None] | None = None):
        self.relist = set(relist_years)  # years listed again even if listed after they ended
        self.retry_first, self.on_retry = retry_failed, on_retry  # (`index --retry-failed`)
        self.home, self.client, self.embedder, self.srcs = home, client, embedder, srcs
        self.ranges, self.start, self.end = ranges, start, end
        self.stop, self.on_status, self.only = stop, on_status, only
        self.index, self.cfg, self.progress, self.clock = index, cfg, progress, clock
        self.names = list(srcs)
        self.year_min = min(lo for lo, _ in ranges.values()) if ranges else end.year
        self.year_max = max(hi for _, hi in ranges.values()) if ranges else end.year
        self.keep_raw = cfg.int("keep_raw") == 1
        self.keep_daily = cfg.int("keep_daily_where_bound") == 1
        self.daily_names = [n for n in self.names if edition_of(srcs[n]) == "daily"]
        self.bound_names = [n for n in self.names if edition_of(srcs[n]) == "bound"]
        self.failed_coverage: dict[int, str] = {}  # year: why its bound coverage is unknown
        self.listed_now: set[tuple[str, int]] = set()  # (source, year) listed in this run
        self.batch_passages = cfg.int("batch_passages")
        self.batch_seconds = cfg.int("batch_seconds")
        self.pause_path = home / PAUSE_NAME
        self.halt = threading.Event()            # the run is failing: download thread exits
        self.download_error: BaseException | None = None
        self.oom_message = ""  # why the run paused itself (out of memory), if it did
        self.embed_error: BaseException | None = None  # too many failures in a row
        self.listing = True                      # False on the retry pass
        self.failed_listings: dict[tuple[str, date, date], str] = {}
        self.outage_waits = 0                    # waits so far in the current outage
        self.outage_waited = 0.0                 # of which seconds with only content down
        self.held: list[tuple[UnitRef, str]] = []  # failures not yet charged to their units
        self.good: dict[str, deque[UnitRef]] = {}  # per source: units fetched lately, latest first
        # downloads run in parallel, so results arrive from fetches handed out earlier: numbered
        # as handed out, a fetch handed out by `outage_mark` began before the latest outage, and
        # one handed out by `held_mark` before the first failure now held
        self.handed = 0
        self.outage_mark = 0
        self.held_mark = 0
        self.thread: threading.Thread | None = None
        self.download_workers = cfg.int("download_workers")
        # read here, on the calling thread: the download thread must not use the Index's sqlite
        # connection while the embed loop does ("bad parameter or other API misuse")
        self.download_settings = {k: cfg.int(k) for k in (
            "download_min", "download_max", "download_adaptive", "download_check_seconds",
            "download_gain_pct", "download_error_threshold", "download_hold_checks")}
        self.conc: Concurrency | None = None  # downloads at once (made by the download thread)
        self.fetch_threads: list[threading.Thread] = []
        # scanned PDFs' text read in processes (made at the first PDF; closed when the run ends)
        self.pdf_processes = cfg.int("pdf_processes")
        # saved units prepared (read, parsed, split) in spawned processes ahead of the GPU
        n = cfg.int("prepare_processes")
        self.preparer = (prepare.Preparer(n, home, prepare.settings_of(cfg))
                         if n > 0 and only != "download" else None)
        self.inflight: deque = deque()  # (item, Future or None) handed to the preparer
        self.pdf_pool: pdfpool.PdfPool | None = None
        self._new_pass()
        self.last_status = clock()

    def _new_pass(self) -> None:
        self.ready = threading.Event()           # a unit was downloaded
        self.download_done = threading.Event()
        self.queue: queue.Queue = queue.Queue(maxsize=QUEUE_UNITS)
        self.queued: set[tuple[str, str]] = set()   # handed to the embed loop in memory
        self.claimed: set[tuple[str, str]] = set()  # taken by the embed loop, not yet marked

    # ---- shared ----------------------------------------------------------------------
    def stopping(self) -> bool:
        if not self.stop.is_set() and self.pause_path.exists():
            self.stop.set()
        return self.stop.is_set()

    def _halted(self) -> bool:
        return self.halt.is_set() or self.stopping()

    def _status(self, state: str = "running", reasons: Sequence[str] = ()) -> Status:
        status = self.progress.status(state=state, reasons=reasons)
        if self.on_status is not None:
            self.on_status(status)
        self.last_status = self.clock()
        return status

    def _retry_failed(self, units) -> tuple[int, int]:
        """Give units failed in an earlier run a fresh set of attempts (those this run can
        take on: download-only takes back only those to download again, embed-only only
        those with raw files): back to "downloaded" when their raw files are kept (parsed
        again from them, never downloaded), else "listed". Returns how many went to each."""
        keys = []
        for source, unit_id, package_id, _year in units:
            js, htm = raw_paths(self.home, UnitRef(source, package_id, unit_id))
            stage = "downloaded" if js.is_file() and htm.is_file() else "listed"
            if (stage == "listed" and self.only == "embed") or (
                    stage == "downloaded" and self.only == "download"):
                continue
            keys.append((source, unit_id, stage))
        if keys:
            self.progress.retry(keys)
        kept = sum(1 for k in keys if k[2] == "downloaded")
        return kept, len(keys) - kept

    # ---- download thread -------------------------------------------------------------
    def download(self) -> None:
        try:
            for year in range(self.year_max, self.year_min - 1, -1):
                names = [n for n in self.names if self.ranges[n][0] <= year <= self.ranges[n][1]]
                daily = [n for n in names if n in self.daily_names]
                rest = [n for n in names if n not in daily]  # bound first: they decide on daily
                bound = [n for n in rest if n in self.bound_names]
                # and the previous bound volume when in range: its last part prints the year's
                # first days, and coverage counts only days of parts already listed
                before = [n for n in bound if daily and self.ranges[n][0] <= year - 1]
                for name, y in ([(n, year) for n in rest] + [(n, year - 1) for n in before]
                                if self.listing else ()):
                    if self._halted():
                        return
                    self._list(name, y)
                if self._halted():
                    return
                if daily and self._covered(year, bound, daily) is not False and not self.keep_daily:
                    names = rest  # covered (or not known yet): the bound edition only
                for name in [n for n in daily if n in names] if self.listing else ():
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

    # govinfo reachability. A unit failure that may be govinfo's is held, not charged, until
    # govinfo is seen to answer a different request (then it is charged: the failure was the
    # unit's) or not (an outage: dropped, and the thread waits). That is settled by the next
    # unit that answers, or by a probe when OUTAGE_AFTER are held, when a pass over a year ends
    # with some held, and after each listing failure, so the same requests are never retried
    # on and on without either charging them or waiting. A unit is retried uncharged only
    # after an outage wait, the waits grow until real work answers, and a held unit whose own
    # cheap probe answers is never excused by it. Waiting while only content fails ends after
    # OUTAGE_GIVE_UP seconds (then the held set is charged); waiting while the listing fails
    # too (offline) never charges anything. With parallel downloads, only a download handed
    # out after the first held failure shows govinfo answered after it (`fresh`), and a
    # download handed out before the latest outage that failed as if govinfo were down failed
    # in the outage: dropped uncharged, as the outage's own failures are.
    def _answered(self, ref: UnitRef | None = None, *, fresh: bool = True) -> None:
        if ref is not None:
            good = self.good.setdefault(ref.source, deque(maxlen=PROBE_UNITS))
            if ref in good:
                good.remove(ref)
            good.appendleft(ref)
        if not fresh:
            return  # began before the held failures: shows nothing about them
        self.outage_waits = 0
        self.outage_waited = 0.0
        held, self.held = self.held, []
        for ref_, message in held:
            self.progress.mark_failure(ref_.source, ref_.granule_id, message)

    def _source_fetch(self, src: Source, ref: UnitRef) -> RawUnit:
        """`src.fetch`, a source reading PDFs given the run's PDF process pool (unless
        pdf_processes is 0: then it reads them on the calling thread, as without the pool)."""
        if self.pdf_processes > 0 and getattr(src, "reads_pdfs", False):
            if self.pdf_pool is None:
                self.pdf_pool = pdfpool.PdfPool(self.pdf_processes)
            return src.fetch(self.client, ref, pdf_text=self.pdf_pool.text)
        return src.fetch(self.client, ref)

    def _close_pdf_pool(self) -> None:
        if self.pdf_pool is not None:
            self.pdf_pool.close()

    def _asks(self, src: Source, ref: UnitRef, *, whole: bool = False) -> Callable[[], object]:
        """A request for a unit's content, to probe govinfo with: the source's `probe` (its
        summary plus the first bytes of its PDF, say) if it has one, else (or `whole`) fetching
        the unit again."""
        probe = getattr(src, "probe", None)
        if callable(probe) and not whole:
            return lambda: probe(self.client, ref)
        return lambda: self._source_fetch(src, ref)

    def _probe_units(self, source: str, held: Sequence[tuple[UnitRef, str]]
                     ) -> tuple[list[UnitRef], list[UnitRef]]:
        """Units to probe content with: up to PROBE_UNITS distinct ones, those fetched lately
        (the source's in this run, else in earlier ones from progress.db, else other sources'
        in this run: the same govinfo content service) first, then the held ones; and which
        of them were fetched."""
        fetched = list(self.good.get(source, ()))
        if len(fetched) < PROBE_UNITS:
            fetched += [r for r in (UnitRef(source, p, u)
                                    for p, u in self.progress.fetched(source, PROBE_UNITS * 2))
                        if r not in fetched]
        fetched += [r for n in self.names if n != source for r in self.good.get(n, ())]
        fetched = fetched[:PROBE_UNITS]
        units = list(fetched)
        for ref, _ in held:
            if ref not in units and len(units) < PROBE_UNITS:
                units.append(ref)
        return units, fetched

    def _ask(self, ask: Callable[[], object]) -> bool | None:
        """Make one probe request: True if govinfo answers it (a success or an error of the
        request's own, 404 say), False if it doesn't, None if the run stops."""
        if self._halted():
            return None
        try:
            ask()
        except Exception as exc:
            if isinstance(exc, Stopped) or self._halted():
                return None
            if _unreachable(exc):
                return False
        return True

    def _probe(self, source: str, held: Sequence[tuple[UnitRef, str]] = ()
               ) -> tuple[str, list[tuple[UnitRef, str]]]:
        """Is govinfo answering? Returns (state, charge):
        - "offline": a one-day listing doesn't answer (the network or govinfo is down), or the
          run stops;
        - "content": the listing answers but no unit's content does: the cheap probe (its
          summary plus the first bytes of its PDF, say) of up to PROBE_UNITS distinct units,
          those fetched lately first, then the held ones, nor one fetched unit fetched whole
          (a probe of its own, a Range request say, may fail while downloads answer);
        - "up": the listing and some unit's content answer.
        A held unit's own cheap probe answering doesn't show its download works: it is
        fetched whole. If that answers, "up"; if not, "up" too (govinfo answers), but the
        unit is in `charge`: its failure is its own, so it is never retried uncharged."""
        src = self.srcs[source]
        day = self.end
        listed = self._ask(lambda: next(iter(src.list_units(self.client, day, day)), None))
        if not listed:
            return "offline", []
        units, fetched = self._probe_units(source, held)
        if not units:
            return "up", []
        for ref in units:
            unit_src = self.srcs[ref.source]
            answered = self._ask(self._asks(unit_src, ref))
            if answered is None:
                return "offline", []
            if not answered:
                continue  # this unit's content doesn't answer: ask another
            if ref in fetched or not callable(getattr(unit_src, "probe", None)):
                return "up", []  # (a held unit fetched whole as its probe: its download works)
            whole = self._ask(self._asks(unit_src, ref, whole=True))
            if whole is None:
                return "offline", []
            if whole:
                return "up", []
            return "up", [h for h in held if h[0] == ref][:1] or [(ref, "download failed")]
        for ref in [r for r in fetched if callable(getattr(self.srcs[r.source], "probe", None))][:1]:
            answered = self._ask(self._asks(self.srcs[ref.source], ref, whole=True))
            if answered is None:
                return "offline", []
            if answered:
                return "up", []
        return "content", []

    def _charge(self, charge: Sequence[tuple[UnitRef, str]],
                held: list[tuple[UnitRef, str]]) -> list[tuple[UnitRef, str]]:
        """Charge the units in `charge` and return `held` without them."""
        refs = [ref for ref, _ in charge]
        for ref, message in charge:
            self.progress.mark_failure(ref.source, ref.granule_id, message)
        return [h for h in held if h[0] not in refs]

    def _settle(self, source: str, failure: str) -> bool:
        """Settle the held failures (and the caller's `failure`). Govinfo answers a probe: they
        are charged and True is returned. It doesn't: an outage; the error is logged, and this
        waits (OUTAGE_WAITS, probing after each) until govinfo answers (they are dropped,
        uncharged: False, the requests are tried again) or the run stops (False). A held unit
        whose own probe answered while its download failed is charged either way. The waits
        grow until real work (a download, a listing) answers, not a probe, so no unit is retried
        at the first wait over and over. Seconds waited while the listing answered but content
        didn't count towards OUTAGE_GIVE_UP, across settles until real work answers: past it
        they are charged after all (True), so a failure of the units' own that looks like an
        outage never holds the run forever. Waits while the listing itself doesn't answer (the
        Mac offline) never count: those go on, uncharged, until govinfo is back or the run
        stops."""
        state, charge = self._probe(source, self.held)
        self.held = self._charge(charge, self.held)
        if state == "up":
            self._answered()
            return True
        held, self.held = self.held, []  # the outage's, not the units', unless it never ends
        self.progress.log_error(source, "govinfo unreachable", f"{failure}; waiting and trying again")
        while not self._halted():
            if state == "content" and self.outage_waited >= OUTAGE_GIVE_UP:
                self.progress.log_error(source, "govinfo unreachable",
                                        f"{failure}; content still failing after "
                                        f"{self.outage_waited:.0f} s of waiting: charged to the units")
                self._charge(held, [])
                self.outage_waited = 0.0
                return True
            wait = OUTAGE_WAITS[min(self.outage_waits, len(OUTAGE_WAITS) - 1)]
            self.outage_waits += 1
            self._outage_wait(wait)
            if self._halted():
                break
            if state == "content":  # waited while govinfo answered all but content
                self.outage_waited += wait
            state, charge = self._probe(source, held)
            held = self._charge(charge, held)
            if state == "up":
                break  # over: the rest are tried again, uncharged
        self.outage_mark = self.handed  # fetches in flight now failing failed in the outage
        return False

    def _outage_wait(self, seconds: float) -> None:
        """Wait `seconds` (real time), returning early when the run stops. The throughput
        interval starts afresh after it (an outage says nothing about how many at once pay)."""
        end = time.monotonic() + seconds
        try:
            while not self._halted():
                left = end - time.monotonic()
                if left <= 0:
                    return
                time.sleep(min(left, WAIT))
        finally:
            if self.conc is not None:
                self.conc.begin()

    def _uncovered_bound(self, name: str, year: int) -> bool:
        """True for a bound source in a year a daily source also covers that the bound edition
        doesn't cover yet: listed on every run (GPO publishes a volume's parts over years)."""
        return (name in self.bound_names and not self.progress.bound_covered(year)
                and any(self.ranges[n][0] <= year <= self.ranges[n][1] for n in self.daily_names))

    def _covered(self, year: int, bound: list[str], daily: list[str]) -> bool | None:
        """Does the bound edition cover calendar `year`: is every day with a daily issue printed
        in bound packages whose listing this index has completed (their units are in progress)?
        True once recorded (with each day's packages, the swap's evidence); else asked of
        govinfo (on the listing pass) and recorded when so. A day printed in a part not listed
        (the previous volume outside the bound source's years, or a part published since the
        listing) is unproven, and so is the year: False. None if it can't be told (govinfo
        refused, a bound listing of the year or the year before failed in this run, or the run
        stopped)."""
        if self.progress.bound_covered(year):
            return True
        if not self.listing:  # the retry pass: what the listing pass found
            return None if year in self.failed_coverage else False
        if not bound:
            return False
        for y in (year, year - 1):
            first, last = max(self.start, date(y, 1, 1)), min(self.end, date(y, 12, 31))
            if any((n, first, last) in self.failed_listings for n in bound):
                return None  # a bound listing failed: its units aren't all known yet
        tries = 0
        while not self._halted():
            try:
                parts: dict[date, set[tuple[str, str]]] = {}
                for n in bound:
                    for day, packages in self.srcs[n].issue_parts(self.client, year).items():
                        parts.setdefault(day, set()).update((n, p) for p in packages)
                daily_days: set[date] = set()
                if parts:  # (no bound part yet: not covered, no need to ask about daily)
                    for n in daily:
                        daily_days.update(self.srcs[n].issue_parts(self.client, year))
            except Exception as exc:
                if isinstance(exc, Stopped) or self._halted():
                    return None
                if _unreachable(exc):
                    if not self._settle(bound[0], _message(exc)):
                        continue  # govinfo was down: ask again, uncharged
                    tries += 1
                    if tries < MAX_ATTEMPTS:
                        continue
                else:
                    self._answered()
                self.progress.log_error(bound[0], f"bound coverage {year}", _message(exc))
                self.failed_coverage[year] = _message(exc)
                return None
            self._answered()
            self.failed_coverage.pop(year, None)
            if not daily_days or not daily_days <= set(parts):
                return False
            evidence = {day: parts[day] for day in daily_days}
            listed = self.progress.package_counts(set().union(*evidence.values()))
            if any(pair not in listed for pairs in evidence.values() for pair in pairs):
                return False  # a part never listed: its days aren't known to be indexable
            self.progress.set_bound_covered(year, evidence)
            return True
        return None

    def _list(self, name: str, year: int) -> None:
        first = max(self.start, date(year, 1, 1))
        last = min(self.end, date(year, 12, 31))
        if (name, year) in self.listed_now or (
                year not in self.relist and not self._uncovered_bound(name, year)
                and self.progress.is_listed(name, first, last)):
            return
        src = self.srcs[name]
        tries = 0
        while not self._halted():  # (stopped: not recorded as listed, so listed again next time)
            units = []
            try:
                for ref in src.list_units(self.client, first, last):
                    if self._halted():
                        return
                    units.append((ref.granule_id, ref.package_id, year))
            except Exception as exc:
                if isinstance(exc, Stopped) or self._halted():
                    return
                if _unreachable(exc):
                    if not self._settle(name, _message(exc)):
                        continue  # govinfo was down: list again, uncharged
                    tries += 1
                    if tries < MAX_ATTEMPTS:
                        continue  # govinfo answers others: this listing's own failure
                else:
                    self._answered()
                self.progress.log_error(name, f"listing {first}..{last}", _message(exc))
                self.failed_listings[(name, first, last)] = _message(exc)
                return
            self._answered()
            self.progress.add_listed(name, first, last, units)
            self.failed_listings.pop((name, first, last), None)
            self.listed_now.add((name, year))
            return

    def _fetch(self, item: _Item) -> RawUnit:
        """Fetch a unit (on a fetch thread: requests only)."""
        raw_paths(self.home, item.ref)  # (an id unusable as a file name fails the unit)
        label = getattr(self.client, "label", None)
        if callable(label):
            label(item.conc)  # a slow-down reply to these requests names the count they ran at
        return self._source_fetch(self.srcs[item.source], item.ref)

    # downloads at once (see adaptive): judged between hand-outs on the download thread
    def _concurrency(self) -> Concurrency:
        if self.conc is None:
            ds = self.download_settings
            traffic = getattr(self.client, "traffic", None)
            self.conc = Concurrency(
                start=self.download_workers, low=ds["download_min"],
                high=ds["download_max"], adaptive=ds["download_adaptive"] == 1,
                check_seconds=ds["download_check_seconds"],
                gain_pct=ds["download_gain_pct"],
                error_threshold=ds["download_error_threshold"],
                hold_checks=ds["download_hold_checks"],
                ceiling=self.progress.download_ceiling(),
                traffic=traffic if callable(traffic) else (lambda: (0, 0)), clock=self.clock,
                on_update=self._concurrency_changed)
            self._concurrency_changed(self.conc)
        return self.conc

    def _concurrency_changed(self, conc: Concurrency) -> None:
        """Record the count, ceiling and MB/s for status; keep a new ceiling for later runs."""
        if conc.ceiling is not None and conc.ceiling != self.progress.download_ceiling():
            self.progress.set_download_ceiling(conc.ceiling)
        self.progress.set_downloads(conc.state())

    def _adapt(self, conc: Concurrency, *, starved: bool) -> None:
        take = getattr(self.client, "take_slowdowns", None)
        for at in take() if callable(take) else ():
            if at is not None:  # (a listing's or probe's: no downloads ran with it)
                conc.slowdown(at)
        conc.tick(starved=starved)

    def _download_year(self, names: list[str], year: int) -> None:
        if not names:
            return
        conc = self._concurrency()
        conc.begin()  # (the time since the last year's downloads was spent listing)
        fetchers = _Fetchers(conc.count, self._fetch)
        self.fetch_threads = [t for t in self.fetch_threads if t.is_alive()] + fetchers.threads
        try:
            while True:  # passes until every unit of the year is downloaded or failed for good
                rows = self.progress.pending("listed", names, year, year, exclude=self.queued)
                if not rows:
                    return
                todo = deque(rows)
                busy = 0  # units handed to the fetch threads, not yet recorded
                while todo or busy:
                    # a new count applies from the next hand-out; downloads in flight go on
                    self._adapt(conc, starved=not todo)
                    limit = conc.count
                    self.fetch_threads += fetchers.ensure(limit)
                    # (none handed out while a failure is being settled: that runs here)
                    while todo and busy < limit and not self._halted():
                        source, unit_id, package_id, y = todo.popleft()
                        self.handed += 1
                        fetchers.jobs.put(_Item(source, unit_id, package_id, y, seq=self.handed,
                                                conc=limit))
                        busy += 1
                    if self._halted():
                        self._keep_finished(fetchers)
                        return  # those not recorded stay "listed": downloaded next run
                    try:
                        item, raw, error = fetchers.results.get(timeout=WAIT)
                    except queue.Empty:
                        continue
                    busy -= 1
                    if not self._record(item, raw, error):
                        self._keep_finished(fetchers)
                        return
                if self.held and not self._halted():  # settle before trying them again
                    self._settle(self.held[-1][0].source, self.held[-1][1])
        finally:
            fetchers.close()

    def _keep_finished(self, fetchers: _Fetchers) -> None:
        """On a stop: record the downloads already finished (not those still in a request, nor
        failures: those units stay "listed", uncharged)."""
        while True:
            try:
                item, raw, error = fetchers.results.get_nowait()
            except queue.Empty:
                return
            if error is None and not self._record(item, raw, None):
                return

    def _fresh(self, item: _Item) -> bool:
        """May this fetch's answer charge the held failures: was it handed out after the first?"""
        return not self.held or item.seq > self.held_mark

    def _record(self, item: _Item, raw: RawUnit | None, exc: BaseException | None) -> bool:
        """Record one fetch (on the download thread): a failure held or charged, a download
        stored (or queued). False if the run stops."""
        source, unit_id = item.source, item.unit_id
        if exc is not None:
            if not isinstance(exc, Exception):
                raise exc  # (a kill, KeyboardInterrupt): not the unit's
            if isinstance(exc, Stopped) or self._halted():
                return False  # still "listed": downloaded next run
            if _unreachable(exc):
                if item.seq <= self.outage_mark:
                    return True  # in flight in the outage: still "listed", tried again
                if not self.held:
                    self.held_mark = self.handed
                self.held.append((item.ref, _message(exc)))
                if len(self.held) >= OUTAGE_AFTER:
                    self._settle(source, _message(exc))
            else:
                self._answered(fresh=self._fresh(item))
                self.progress.mark_failure(source, unit_id, _message(exc))
            return True
        self._answered(item.ref, fresh=self._fresh(item))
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
                        return False  # still "listed": downloaded again next run
            self.ready.set()
        return True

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
                took, prepared = self._take(buffer, fails)
                if not took:
                    break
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
            if not group and not buffer and not self.inflight:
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

    def _take(self, buffer: deque, fails: list) -> tuple[bool, _Prepared | None]:
        """The next unit, prepared: (False, None) when none is waiting; (True, None) when one
        was taken but failed or needs nothing. With a preparer, keeps its window of saved units
        in flight in its processes and takes them in order (a unit handed over in memory, or
        one whose process broke, is prepared here)."""
        if self.preparer is None:
            item = self._next(buffer)
            return (False, None) if item is None else (True, self._prepare(item, buffer, fails))
        while len(self.inflight) < self.preparer.window:
            item = self._next(buffer)
            if item is None:
                break
            fut = None if item.raw is not None else self.preparer.submit(self.srcs[item.source], item.ref)
            self.inflight.append((item, fut))
        if not self.inflight:
            return False, None
        item, fut = self.inflight.popleft()
        if fut is None:
            return True, self._prepare(item, buffer, fails)
        try:
            result = fut.result()
        except Exception:  # the process died or the pool broke: prepare it here
            return True, self._prepare(item, buffer, fails)
        if result[0] == "read":  # missing or damaged: download again
            self._fail(item, ValueError(result[1]), buffer, back_to="listed")
            return True, None
        if result[0] == "parse":  # the unit's own data
            self._embed_failed(item, ValueError(result[1]), buffer, fails, systematic=False)
            return True, None
        _, unit, debates, texts = result
        if self.index.has_unit(unit.source, unit.unit_id):
            self.progress.mark_indexed([item.key], passages=0)
            self.claimed.discard(item.key)
            self.queued.discard(item.key)
            return True, None
        return True, _Prepared(item, unit, debates, texts)

    def _close_preparer(self) -> None:
        if self.preparer is not None:
            self.preparer.close()
        self.inflight.clear()  # (still claimed only in this run's memory: taken again next run)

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
        except Exception as exc:  # the unit's own data: not counted toward stopping the run
            self._embed_failed(item, exc, buffer, fails, systematic=False)
            return None
        if self.index.has_unit(unit.source, unit.unit_id):  # (an Index error here is fatal)
            # stored before the last run stopped, not yet marked: mark it now
            self.progress.mark_indexed([item.key], passages=0)
            self.claimed.discard(item.key)
            self.queued.discard(item.key)
            return None
        try:
            debates = src.split(unit, raw, self.cfg)
        except Exception as exc:  # likewise the unit's own
            self._embed_failed(item, exc, buffer, fails, systematic=False)
            return None
        return _Prepared(item, unit, debates, [p.embed_text for _, ps in debates for p in ps])

    def _embed_failed(self, item: _Item, exc: BaseException, buffer: deque, fails: list, *,
                      systematic: bool = True) -> None:
        """Charge the unit; embedder and Index failures also count toward EMBED_FAIL_LIMIT
        (parse/split errors and duplicate ids are the unit's own and don't)."""
        self._fail(item, exc, buffer)
        if not systematic:
            return
        fails[0] += 1
        if fails[0] >= EMBED_FAIL_LIMIT and self.embed_error is None:
            # something systematic (model, settings), not one bad unit: save and stop
            self.embed_error = RuntimeError(
                f"{fails[0]} attempts in a row could not be embedded or stored; "
                f"last: {item.source} {item.unit_id}: {_message(exc)}")

    def _documents(self, texts: list[str]):
        """Embed `texts`. Running out of GPU memory is the host's problem, not the unit's: clear
        the embedder's cache, wait (embed_oom_wait seconds, doubling) and try again, up to
        embed_oom_retries times in a row; then pause the run (nothing is charged to any unit,
        the units stay as they were for the next run) and raise _OutOfMemory."""
        retries, wait = self.cfg.int("embed_oom_retries"), self.cfg.int("embed_oom_wait")
        tries = 0
        while True:
            try:
                return self.embedder.documents(texts)
            except RuntimeError as exc:
                if "out of memory" not in str(exc).lower():
                    raise
                clear = getattr(self.embedder, "clear_cache", None)
                if callable(clear):
                    clear()
                tries += 1
                if tries > retries or self.stopping():
                    self.oom_message = (f"the GPU ran out of memory {tries} times in a row "
                                        f"({_message(exc)}); paused, no unit was charged. Run the "
                                        f"same command to resume, or lower embed_batch or "
                                        f"embed_clear_every")
                    self.stop.set()
                    raise _OutOfMemory from exc
                end = time.monotonic() + wait * 2 ** (tries - 1)
                while not self.stopping() and (left := end - time.monotonic()) > 0:
                    time.sleep(min(left, WAIT))

    def _embed_and_add(self, group: list[_Prepared], buffer: deque, fails: list) -> list[_Prepared]:
        texts = [t for p in group for t in p.texts]
        try:
            vecs = np.asarray(self._documents(texts))
            if vecs.ndim != 2 or vecs.shape[0] != len(texts):
                raise ValueError(f"embedder returned shape {vecs.shape} for {len(texts)} texts")
        except _OutOfMemory:
            return []  # the run is paused (see _documents); no unit is charged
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
            except sqlite3.IntegrityError as exc:  # a duplicate id in the unit; rolled back
                self._embed_failed(p.item, exc, buffer, fails, systematic=False)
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
    def _pass(self) -> None:
        """Download and embed until there's nothing left (or the run stops or fails)."""
        self._new_pass()
        thread = None
        if self.only != "embed":
            thread = self.thread = threading.Thread(target=self.download, name="crecsearch-download",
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
                thread.join(WAIT)
                self.stopping()  # (a PAUSE file)
                if thread.is_alive() and self.clock() - self.last_status >= STATUS_EVERY:
                    self._status()
        if thread is not None:
            thread.join(JOIN_TIMEOUT)  # it is crash-safe: a stop never waits on it longer
        for error in (self.download_error, self.embed_error):
            if error is not None:
                raise error

    def _swap(self) -> None:
        """Drop the daily edition of each covered year once every day of its evidence is
        confirmed (all units of the bound packages printing that day are indexed): only the
        daily units dated on those days, then their progress (so a later run doesn't fetch them
        again). Not when keep_daily_where_bound is 1, nor when the run was paused or stopped
        (checked before each year)."""
        if self.index is None or self.keep_daily or self._halted():
            return
        for year in self.progress.covered_years():
            if self._halted():  # a pause lands between years; the rest swap on the next run
                return
            days = self.progress.covered_days(year)
            counts = self.progress.package_counts(set().union(*days.values()))
            done = {pair for pair, (n, indexed) in counts.items() if n == indexed}
            if any(not pairs <= done for pairs in days.values()):
                # not all there yet (a part of the year, or the previous volume's last part,
                # which prints the year's first days): both editions stay until they are
                continue
            gone = self.index.daily_units(year, days)
            if gone:
                self.index.replace_daily_with_bound(year, days)
            kept = self.index.daily_units(year)  # dated on days the bound edition doesn't prove
            names = sorted(set(self.daily_names) | {s for s, _ in gone})
            # units not yet indexed (listed, downloaded, failed) keep their progress: the swap
            # never removed them, and their day may be one the bound edition doesn't prove
            waiting = {(s, u) for st in ("listed", "downloaded")
                       for s, u, _, _ in self.progress.pending(st, names, year, year)}
            waiting |= {(s, u) for s, u, _, _ in self.progress.failed(names, year, year)}
            for name in names:
                keep = {u for s, u in [*kept, *waiting] if s == name}
                self.progress.forget(name, year, year, keep=keep)

    def _finish(self) -> Status:
        if self.stop.is_set():
            return self._status("paused", [self.oom_message] if self.oom_message else [])
        reasons = [f"{name} {first}..{last}: listing failed ({message}); listed again on the next run"
                   for (name, first, last), message in self.failed_listings.items()]
        reasons += [f"bound edition coverage of {year} unknown ({message}); its daily edition "
                    f"waits for the next run" for year, message in sorted(self.failed_coverage.items())]
        failed = self.progress.failed(self.names, self.year_min, self.year_max)
        if failed:
            reasons.append(f"{len(failed)} unit(s) failed {MAX_ATTEMPTS} times (see errors); "
                           f"tried again on the next run")
        return self._status("incomplete" if reasons else "done", reasons)

    def go(self) -> Status:
        self.progress.set_started(time.time())
        if self.retry_first:
            # before any fresh work, so a pause keeps the fresh attempts for the next run
            kept, again = self._retry_failed(self.progress.failed(self.names, self.year_min, self.year_max))
            if self.on_retry is not None:
                self.on_retry(kept, again)
        earlier = self.progress.failed(self.names, self.year_min, self.year_max)
        previous = None
        if threading.current_thread() is threading.main_thread():
            previous = signal.signal(signal.SIGINT, sigint_handler(self.stop))
        hooked = hasattr(self.client, "should_stop")
        if hooked:
            old_should_stop = self.client.should_stop
            self.client.should_stop = self._halted
        try:
            self._pass()
            # units failed in an earlier run: tried again once this run's fresh work is done
            if earlier and not self._halted() and any(self._retry_failed(earlier)):
                self.listing = False
                self._pass()
            self._swap()
            return self._finish()
        except BaseException as exc:
            self.halt.set()
            if self.thread is not None and not isinstance(exc, KeyboardInterrupt):
                self.thread.join(JOIN_TIMEOUT)
            raise
        finally:
            # (first: fetch threads waiting on a PDF see the stop; no process outlives the run)
            self._close_pdf_pool()
            self._close_preparer()
            if previous is not None:
                signal.signal(signal.SIGINT, previous)
            if self.thread is None or not self.thread.is_alive():
                if hooked and not any(t.is_alive() for t in self.fetch_threads):
                    # (a fetch thread still in a request keeps seeing the stop)
                    self.client.should_stop = old_should_stop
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
        relist_years: Iterable[int] = (), retry_failed: bool = False,
        on_retry: Callable[[int, int], None] | None = None,
        clock: Callable[[], float] = time.monotonic) -> Status:
    """Index `sources` for issues dated start..end into the index at `home`, resuming any
    earlier run. Returns the final Status: "done"; "paused" when stopped on request; or
    "incomplete" when a listing or units failed (`Status.reasons`; the next run retries them).
    Years in `relist_years` are listed again even if they were listed after they ended (the
    nightly update uses this to pick up late-published volumes); known units keep their stage.
    With `retry_failed`, units failed in earlier runs get fresh attempts before any other work:
    those whose raw files are kept are parsed again from them, the rest downloaded again
    (`on_retry(from_raw, to_download)` is told how many)."""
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
                    on_status, only, index, cfg, progress, clock, relist_years,
                    retry_failed, on_retry).go()
    finally:
        if index is not None:
            index.close()
