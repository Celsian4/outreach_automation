"""Per-unit progress of an index build, in `home/progress.db` (separate from record.db).

A unit's stage moves listed -> downloaded -> indexed, or to failed after MAX_ATTEMPTS failures.
"indexed" is written only after the Index commit (and shard flush) that stored the unit, so a
crash in between leaves the unit "downloaded" and the indexer, finding it already stored,
just marks it. Listing is recorded per (source, date range) in `listings`, so a resumed run
doesn't list again what it has already listed. `bound_days` records the calendar years the
bound edition covers in full, with the evidence: each daily issue's day and the bound packages
(already listed) printing it, so the year's daily edition is skipped, and dropped day by day
once those packages are indexed (see indexer). (It replaces an earlier `bound_years` table,
whose years had no evidence and are checked again.) Each saved batch is logged in `batches` (for
speed), each failure in `errors` (for status). Safe to use from two threads and two processes.
"""
from __future__ import annotations

import json
import sqlite3
import threading
import time
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Iterable, Sequence

STAGES = ("listed", "downloaded", "indexed", "failed")
MAX_ATTEMPTS = 3
RATE_WINDOW = 600.0
_ERRORS_SHOWN = 10

_SCHEMA = """
CREATE TABLE IF NOT EXISTS units(
    source TEXT NOT NULL, unit_id TEXT NOT NULL, package_id TEXT NOT NULL, year INTEGER NOT NULL,
    stage TEXT NOT NULL, attempts INTEGER NOT NULL DEFAULT 0, last_error TEXT, updated REAL NOT NULL,
    PRIMARY KEY(source, unit_id));
CREATE INDEX IF NOT EXISTS units_work ON units(stage, year DESC, source, package_id, unit_id);
CREATE TABLE IF NOT EXISTS listings(
    source TEXT NOT NULL, start TEXT NOT NULL, end TEXT NOT NULL, listed_on TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS batches(ended REAL NOT NULL, units INTEGER NOT NULL, passages INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS errors(
    at REAL NOT NULL, source TEXT NOT NULL, unit_id TEXT NOT NULL, message TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS errors_at ON errors(at);
CREATE TABLE IF NOT EXISTS meta(name TEXT PRIMARY KEY, value TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS units_package ON units(source, package_id, stage);
CREATE INDEX IF NOT EXISTS units_fetched ON units(source, stage, updated);
CREATE TABLE IF NOT EXISTS bound_days(
    source TEXT NOT NULL, year INTEGER NOT NULL, day TEXT NOT NULL, package_id TEXT NOT NULL,
    covered_on TEXT NOT NULL, PRIMARY KEY(year, day, source, package_id));
DROP TABLE IF EXISTS bound_years;
"""


@dataclass
class Status:
    """A snapshot of an index build, for `on_status` and `crecsearch status`.

    `counts` maps "SOURCE 1990s" to units currently at each stage (listed, downloaded,
    indexed, failed). `passages_done` counts every passage saved, over all runs. Speeds are
    over the last 10 minutes (or since the run started, if sooner). `errors` holds the most
    recent failures of units not yet indexed as (source, unit_id, message), newest first, one
    per unit (a listing failure names its date range in place of a unit). `state` is
    "running", "paused" (stopped on request; resume by running again), "done", or
    "incomplete" (finished, but a listing failed or units failed; `reasons` says which, and
    the next run tries them again). `downloads` is the download concurrency as last recorded
    by a run ({"workers", "ceiling", "mbps", "adaptive"}), or None before any.
    """
    counts: dict[str, dict[str, int]] = field(default_factory=dict)
    passages_done: int = 0
    passages_per_sec: float = 0.0
    units_per_sec: float = 0.0
    started: float | None = None
    errors: list[tuple[str, str, str]] = field(default_factory=list)
    state: str = "running"
    reasons: list[str] = field(default_factory=list)
    downloads: dict | None = None

    @property
    def remaining(self) -> int:
        """Units listed or downloaded but not yet indexed (failed units not counted)."""
        return sum(c["listed"] + c["downloaded"] for c in self.counts.values())

    @property
    def eta_seconds(self) -> float | None:
        """Estimated seconds to finish the units listed so far, at the current speed."""
        if self.remaining == 0:
            return 0.0
        if self.units_per_sec <= 0:
            return None
        return self.remaining / self.units_per_sec


class Progress:
    def __init__(self, path: Path):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self.conn = sqlite3.connect(self.path, isolation_level=None, check_same_thread=False,
                                    timeout=30)
        self.conn.executescript(_SCHEMA)

    def close(self) -> None:
        with self._lock:
            if self.conn is not None:
                self.conn.close()
                self.conn = None

    def __enter__(self) -> "Progress":
        return self

    def __exit__(self, *exc) -> None:
        self.close()

    def _write(self, fn):
        """Run fn(conn) in one IMMEDIATE transaction."""
        with self._lock:
            c = self.conn
            c.execute("BEGIN IMMEDIATE")
            try:
                out = fn(c)
                c.execute("COMMIT")
            except BaseException:
                c.execute("ROLLBACK")
                raise
            return out

    # ---- listing ---------------------------------------------------------------------
    def is_listed(self, source: str, start: date, end: date, *, today: date | None = None) -> bool:
        """True if a listing covering start..end finished on a day after `end` (so nothing
        issued in the range can have been missed); the current year is always listed again."""
        today = today or date.today()
        with self._lock:
            row = self.conn.execute(
                "SELECT 1 FROM listings WHERE source=? AND start<=? AND end>=? AND listed_on>?",
                (source, start.isoformat(), end.isoformat(), end.isoformat())).fetchone()
        return row is not None and today > end

    def add_listed(self, source: str, start: date, end: date,
                   units: Iterable[tuple[str, str, int]], *, today: date | None = None) -> int:
        """Record (unit_id, package_id, year) units as listed (known units keep their stage)
        and the listing of start..end as complete, in one transaction; returns units new."""
        today = today or date.today()
        now = time.time()
        rows = [(source, u, p, y, now) for u, p, y in units]

        def fn(c):
            before = c.total_changes
            c.executemany("INSERT OR IGNORE INTO units(source, unit_id, package_id, year, stage, "
                          "attempts, updated) VALUES (?,?,?,?,'listed',0,?)", rows)
            new = c.total_changes - before
            c.execute("INSERT INTO listings(source, start, end, listed_on) VALUES (?,?,?,?)",
                      (source, start.isoformat(), end.isoformat(), today.isoformat()))
            return new
        return self._write(fn)

    # ---- bound edition coverage -------------------------------------------------------
    def bound_covered(self, year: int) -> list[str]:
        """The bound-edition sources recorded as covering calendar `year` (empty: none)."""
        with self._lock:
            return [r[0] for r in self.conn.execute(
                "SELECT DISTINCT source FROM bound_days WHERE year=? ORDER BY source", (year,))]

    def set_bound_covered(self, year: int, days: dict[date, set[tuple[str, str]]], *,
                          today: date | None = None) -> None:
        """Record `year` as covered, with each daily issue day and the (bound source, package)
        pairs printing it."""
        on = (today or date.today()).isoformat()
        rows = [(s, year, d.isoformat(), p, on) for d, pairs in days.items() for s, p in pairs]
        self._write(lambda c: c.executemany(
            "INSERT OR IGNORE INTO bound_days(source, year, day, package_id, covered_on) "
            "VALUES (?,?,?,?,?)", rows))

    def covered_years(self) -> dict[int, list[str]]:
        """{year: bound sources covering it}."""
        out: dict[int, list[str]] = {}
        with self._lock:
            for source, year in self.conn.execute(
                    "SELECT DISTINCT source, year FROM bound_days ORDER BY year, source"):
                out.setdefault(year, []).append(source)
        return out

    def covered_days(self, year: int) -> dict[date, set[tuple[str, str]]]:
        """{day: (bound source, package) pairs printing it} recorded for a covered `year`."""
        out: dict[date, set[tuple[str, str]]] = {}
        with self._lock:
            for day, source, package_id in self.conn.execute(
                    "SELECT day, source, package_id FROM bound_days WHERE year=?", (year,)):
                out.setdefault(date.fromisoformat(day), set()).add((source, package_id))
        return out

    def package_counts(self, pairs: Iterable[tuple[str, str]]) -> dict[tuple[str, str], tuple[int, int]]:
        """{(source, package): (units, units indexed)} (pairs with no units are left out)."""
        out = {}
        with self._lock:
            for source, package_id in set(pairs):
                n, done = self.conn.execute(
                    "SELECT count(*), coalesce(sum(stage='indexed'), 0) FROM units "
                    "WHERE source=? AND package_id=?", (source, package_id)).fetchone()
                if n:
                    out[(source, package_id)] = (n, done)
        return out

    # ---- work queues -----------------------------------------------------------------
    def pending(self, stage: str, sources: Sequence[str], year_from: int, year_to: int, *,
                limit: int | None = None, exclude: set | frozenset = frozenset()
                ) -> list[tuple[str, str, str, int]]:
        """(source, unit_id, package_id, year) at `stage` with attempts left, newest year
        first; keys in `exclude` (source, unit_id) are skipped."""
        marks = ",".join("?" * len(sources))
        sql = (f"SELECT source, unit_id, package_id, year FROM units WHERE stage=? AND attempts<? "
               f"AND source IN ({marks}) AND year BETWEEN ? AND ? "
               f"ORDER BY year DESC, source, package_id, unit_id")
        params: list = [stage, MAX_ATTEMPTS, *sources, year_from, year_to]
        if limit is not None:
            sql += " LIMIT ?"
            params.append(limit + len(exclude))
        with self._lock:
            rows = self.conn.execute(sql, params).fetchall()
        out = [r for r in rows if (r[0], r[1]) not in exclude]
        return out if limit is None else out[:limit]

    # one stage at a time, so SQLite reads the units_fetched index in order and stops at LIMIT
    FETCHED_SQL = ("SELECT updated, package_id, unit_id FROM units WHERE source=? AND stage=? "
                   "ORDER BY updated DESC LIMIT ?")

    def fetched(self, source: str, limit: int) -> list[tuple[str, str]]:
        """(package_id, unit_id) of up to `limit` units of a source that were downloaded (in
        this run or an earlier one), latest first: requests govinfo once answered."""
        with self._lock:
            rows = [r for stage in ("downloaded", "indexed")
                    for r in self.conn.execute(self.FETCHED_SQL, (source, stage, limit))]
        rows.sort(key=lambda r: r[0], reverse=True)
        return [(p, u) for _, p, u in rows[:limit]]

    def stage_of(self, source: str, unit_id: str) -> tuple[str, int] | None:
        with self._lock:
            row = self.conn.execute("SELECT stage, attempts FROM units WHERE source=? AND unit_id=?",
                                    (source, unit_id)).fetchone()
        return None if row is None else (row[0], row[1])

    def failed(self, sources: Sequence[str], year_from: int, year_to: int
               ) -> list[tuple[str, str, str, int]]:
        marks = ",".join("?" * len(sources))
        with self._lock:
            return self.conn.execute(
                f"SELECT source, unit_id, package_id, year FROM units WHERE stage='failed' "
                f"AND source IN ({marks}) AND year BETWEEN ? AND ?",
                [*sources, year_from, year_to]).fetchall()

    def retry(self, keys: Iterable[tuple[str, str, str]]) -> None:
        """Give units (source, unit_id, stage to return to) a fresh set of attempts."""
        now = time.time()
        rows = [(stage, now, s, u) for s, u, stage in keys]
        self._write(lambda c: c.executemany(
            "UPDATE units SET stage=?, attempts=0, updated=? WHERE source=? AND unit_id=?", rows))

    # ---- stage changes ---------------------------------------------------------------
    def forget(self, source: str, year_from: int, year_to: int, *, keep: Iterable[str] = ()) -> None:
        """Drop a source's units for the years (except the unit ids in `keep`), the listings
        that touch them and the coverage of every year it was recorded as covering in those
        years or whose evidence names a package of a dropped unit (all sources' evidence for
        such a year, which is then checked again), so a later run lists and fetches them again."""
        keep = set(keep)

        def fn(c):
            rows = [r for r in c.execute(
                "SELECT unit_id, package_id FROM units WHERE source=? AND year BETWEEN ? AND ?",
                (source, year_from, year_to)) if r[0] not in keep]
            packages = {p for _, p in rows}
            if keep:
                c.executemany("DELETE FROM units WHERE source=? AND unit_id=?",
                              [(source, u) for u, _ in rows])
            else:
                c.execute("DELETE FROM units WHERE source=? AND year BETWEEN ? AND ?",
                          (source, year_from, year_to))
            # coverage goes by the evidence removed, not the calendar: volume Y's last part
            # prints Jan 1-3 of Y+1, so year Y+1's coverage rests on a package filed under Y
            c.execute("CREATE TEMP TABLE IF NOT EXISTS gone_packages(package_id TEXT PRIMARY KEY)")
            c.execute("DELETE FROM gone_packages")
            c.executemany("INSERT OR IGNORE INTO gone_packages VALUES (?)", [(p,) for p in packages])
            c.execute("DELETE FROM bound_days WHERE year IN (SELECT year FROM bound_days "
                      "WHERE source=? AND (year BETWEEN ? AND ? OR package_id IN "
                      "(SELECT package_id FROM gone_packages)))", (source, year_from, year_to))
            c.execute("DELETE FROM gone_packages")
            c.execute("DELETE FROM listings WHERE source=? AND CAST(substr(start,1,4) AS INTEGER)<=? "
                      "AND CAST(substr(end,1,4) AS INTEGER)>=?", (source, year_to, year_from))
        self._write(fn)

    def mark_downloaded(self, source: str, unit_id: str) -> None:
        self._write(lambda c: c.execute(
            "UPDATE units SET stage='downloaded', updated=? WHERE source=? AND unit_id=?",
            (time.time(), source, unit_id)))

    def mark_indexed(self, keys: Sequence[tuple[str, str]], *, passages: int,
                     now: float | None = None) -> None:
        """Mark units indexed and log the saved batch, in one transaction. Call only after
        the Index commit and shard flush that stored them."""
        now = time.time() if now is None else now

        def fn(c):
            c.executemany("UPDATE units SET stage='indexed', last_error=NULL, updated=? "
                          "WHERE source=? AND unit_id=?", [(now, s, u) for s, u in keys])
            c.execute("INSERT INTO batches(ended, units, passages) VALUES (?,?,?)",
                      (now, len(keys), passages))
        self._write(fn)

    def mark_failure(self, source: str, unit_id: str, error: str, *, back_to: str | None = None,
                     now: float | None = None) -> str:
        """Count a failed attempt (and log it); the unit becomes 'failed' at MAX_ATTEMPTS,
        else stays at its stage (or moves `back_to`, e.g. 'listed' when its raw files are
        unreadable). Returns the unit's stage."""
        now = time.time() if now is None else now
        error = (error or "error").strip()[:1000]

        def fn(c):
            row = c.execute("SELECT stage, attempts FROM units WHERE source=? AND unit_id=?",
                            (source, unit_id)).fetchone()
            if row is None:
                raise KeyError(f"unit not in progress: {source} {unit_id}")
            attempts = row[1] + 1
            stage = "failed" if attempts >= MAX_ATTEMPTS else (back_to or row[0])
            c.execute("UPDATE units SET stage=?, attempts=?, last_error=?, updated=? "
                      "WHERE source=? AND unit_id=?", (stage, attempts, error, now, source, unit_id))
            c.execute("INSERT INTO errors(at, source, unit_id, message) VALUES (?,?,?,?)",
                      (now, source, unit_id, error))
            return stage
        return self._write(fn)

    def log_error(self, source: str, what: str, error: str, *, now: float | None = None) -> None:
        """Log a failure that isn't one unit's (e.g. a listing)."""
        now = time.time() if now is None else now
        self._write(lambda c: c.execute("INSERT INTO errors(at, source, unit_id, message) VALUES (?,?,?,?)",
                                        (now, source, what, (error or "error")[:1000])))

    def set_started(self, when: float) -> None:
        self._write(lambda c: c.execute(
            "INSERT INTO meta(name, value) VALUES ('run_started', ?) "
            "ON CONFLICT(name) DO UPDATE SET value=excluded.value", (repr(float(when)),)))

    def _set_meta(self, name: str, value: str) -> None:
        self._write(lambda c: c.execute(
            "INSERT INTO meta(name, value) VALUES (?, ?) "
            "ON CONFLICT(name) DO UPDATE SET value=excluded.value", (name, value)))

    def _meta(self, name: str) -> str | None:
        with self._lock:
            row = self.conn.execute("SELECT value FROM meta WHERE name=?", (name,)).fetchone()
        return row[0] if row else None

    # ---- download concurrency (see indexer and adaptive) ----------------------------------
    def set_downloads(self, state: dict) -> None:
        """Record the downloads at once, slow-down ceiling and recent MB/s, for status."""
        self._set_meta("downloads", json.dumps(state))

    def download_ceiling(self) -> float | None:
        """The slow-down ceiling a run set (kept across runs), or None."""
        value = self._meta("download_ceiling")
        try:
            return float(value) if value is not None else None
        except ValueError:
            return None

    def set_download_ceiling(self, ceiling: float) -> None:
        self._set_meta("download_ceiling", repr(float(ceiling)))

    def clear_download_ceiling(self) -> None:
        self._write(lambda c: c.execute("DELETE FROM meta WHERE name='download_ceiling'"))

    # ---- reading ---------------------------------------------------------------------
    def counts(self) -> dict[str, dict[str, int]]:
        """Units at each stage, keyed "SOURCE 1990s" (sources A-Z, newest decade first)."""
        with self._lock:
            rows = self.conn.execute(
                "SELECT source, (year / 10) * 10 AS decade, stage, count(*) FROM units "
                "GROUP BY source, decade, stage ORDER BY source, decade DESC").fetchall()
        out: dict[str, dict[str, int]] = {}
        for source, decade, stage, n in rows:
            out.setdefault(f"{source} {decade}s", {s: 0 for s in STAGES})[stage] = n
        return out

    def status(self, *, now: float | None = None, state: str = "running",
               reasons: Sequence[str] = ()) -> Status:
        now = time.time() if now is None else now
        with self._lock:
            c = self.conn
            started = c.execute("SELECT value FROM meta WHERE name='run_started'").fetchone()
            started = float(started[0]) if started else None
            done = c.execute("SELECT coalesce(sum(passages), 0) FROM batches").fetchone()[0]
            since = now - RATE_WINDOW if started is None else max(now - RATE_WINDOW, started)
            units, passages = c.execute(
                "SELECT coalesce(sum(units), 0), coalesce(sum(passages), 0) FROM batches "
                "WHERE ended > ? AND ended <= ?", (since, now)).fetchone()
            errors, seen = [], set()
            for source, unit_id, message in c.execute(
                    "SELECT e.source, e.unit_id, e.message FROM errors e LEFT JOIN units u "
                    "ON u.source = e.source AND u.unit_id = e.unit_id "
                    "WHERE u.stage IS NULL OR u.stage != 'indexed' ORDER BY e.at DESC, e.rowid DESC"):
                if (source, unit_id) in seen:
                    continue
                seen.add((source, unit_id))
                errors.append((source, unit_id, message))
                if len(errors) == _ERRORS_SHOWN:
                    break
        elapsed = now - since
        try:
            downloads = json.loads(self._meta("downloads") or "null")
        except ValueError:
            downloads = None
        return Status(counts=self.counts(), passages_done=done,
                      passages_per_sec=passages / elapsed if elapsed > 0 else 0.0,
                      units_per_sec=units / elapsed if elapsed > 0 else 0.0,
                      started=started, errors=errors, state=state, reasons=list(reasons),
                      downloads=downloads if isinstance(downloads, dict) else None)
