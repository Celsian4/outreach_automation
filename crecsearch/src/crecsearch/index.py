"""The Record index: SQLite (+ FTS5) for units, debates and passages, int8 vector shards on disk.

Layout under `home`: `record.db` and `vectors/<source>/<year>.npy` with `<year>.ids.npy`
(the passages' SQLite rowids, row for row). The `shards` table is the truth for how many
shard rows are committed: `add` keeps new vectors in `pending_vectors` (same transaction as
the passages), `flush_shards` writes each touched shard to a temporary file, renames it into
place and only then commits the new row count. A shard row with an odd `gen` is being
rewritten without deleted rows; opening the index writable finishes any interrupted rewrite,
truncates shards that ran ahead of the database and drops leftover temporary files.
"""
from __future__ import annotations

import fcntl
import os
import shutil
import sqlite3
import time
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Callable, Iterable, Iterator, Sequence

import numpy as np

from crecsearch import table as table_mod
from crecsearch.config import DEFAULTS, Config
from crecsearch.model import Debate, Passage, Unit, filed_by_debate, filed_year

DB_NAME = "record.db"
LOCK_NAME = ".writer.lock"
OLD_AFTER_SECONDS = 600
_READ_TRIES = 5
_OPEN_TRIES = 5
_CHUNK = 500
_FTS_FETCH_MIN = 2000  # ranked keyword rows of a mixed stretch checked against the filters, at least
_FTS_READ_ROWS = 100_000  # unranked matches taken at a time
_FTS_MATCHES = "SELECT rowid, bm25(passages_fts) AS score FROM passages_fts WHERE passages_fts MATCH ?"

_SCHEMA = """
CREATE TABLE IF NOT EXISTS units(
    id INTEGER PRIMARY KEY, source TEXT NOT NULL, unit_id TEXT NOT NULL, package_id TEXT NOT NULL,
    date TEXT NOT NULL, year INTEGER NOT NULL, congress INTEGER NOT NULL, session INTEGER NOT NULL,
    chamber TEXT NOT NULL, edition TEXT NOT NULL, volume INTEGER NOT NULL, title TEXT NOT NULL,
    pdf_url TEXT NOT NULL, details_url TEXT NOT NULL, scanned INTEGER NOT NULL,
    page_first TEXT, page_last TEXT, UNIQUE(source, unit_id));
CREATE INDEX IF NOT EXISTS units_source_year ON units(source, year);
CREATE TABLE IF NOT EXISTS debates(
    id INTEGER PRIMARY KEY, unit INTEGER NOT NULL, source TEXT NOT NULL,
    debate_id TEXT NOT NULL UNIQUE, unit_id TEXT NOT NULL, heading TEXT NOT NULL,
    date TEXT NOT NULL, chamber TEXT NOT NULL, ordinal INTEGER NOT NULL);
CREATE INDEX IF NOT EXISTS debates_unit ON debates(unit);
CREATE TABLE IF NOT EXISTS passages(
    id INTEGER PRIMARY KEY, unit INTEGER NOT NULL, debate INTEGER NOT NULL, source TEXT NOT NULL,
    passage_id TEXT NOT NULL UNIQUE, debate_id TEXT NOT NULL, ordinal INTEGER NOT NULL,
    text TEXT NOT NULL, page_start TEXT NOT NULL, page_end TEXT NOT NULL, citation TEXT NOT NULL,
    pdf_url TEXT NOT NULL, scanned INTEGER NOT NULL,
    year INTEGER NOT NULL, chamber TEXT NOT NULL, edition TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS passages_unit ON passages(unit);
CREATE INDEX IF NOT EXISTS passages_debate ON passages(debate, ordinal);
CREATE INDEX IF NOT EXISTS passages_source_year ON passages(source, year);
CREATE VIRTUAL TABLE IF NOT EXISTS passages_fts USING fts5(
    text, content='passages', content_rowid='id',
    tokenize='porter unicode61 remove_diacritics 2');
CREATE TRIGGER IF NOT EXISTS passages_ai AFTER INSERT ON passages BEGIN
    INSERT INTO passages_fts(rowid, text) VALUES (new.id, new.text);
END;
CREATE TRIGGER IF NOT EXISTS passages_ad AFTER DELETE ON passages BEGIN
    INSERT INTO passages_fts(passages_fts, rowid, text) VALUES ('delete', old.id, old.text);
END;
CREATE TABLE IF NOT EXISTS pending_vectors(
    passage INTEGER PRIMARY KEY, source TEXT NOT NULL, year INTEGER NOT NULL, vec BLOB NOT NULL);
CREATE TABLE IF NOT EXISTS shards(
    source TEXT NOT NULL, year INTEGER NOT NULL, rows INTEGER NOT NULL,
    gen INTEGER NOT NULL DEFAULT 0, PRIMARY KEY(source, year));
CREATE TABLE IF NOT EXISTS retexting(passage_id TEXT PRIMARY KEY);
"""

_UNIT_COLS = ("source, unit_id, package_id, date, congress, session, chamber, edition, volume, "
              "title, pdf_url, details_url, scanned, page_first, page_last")
_DEBATE_COLS = "source, debate_id, unit_id, heading, date, chamber, ordinal"
_PASSAGE_COLS = ("source, passage_id, debate_id, ordinal, text, page_start, page_end, citation, "
                 "pdf_url, scanned")


class IndexMissing(Exception):
    """A read-only index was asked for where none has been built or synced yet."""


class ReadOnlyIndex(Exception):
    """A write was attempted on an index opened read-only."""


class IndexBusy(Exception):
    """Another process has this index open for writing."""


class _Moved(Exception):
    """The index folder was swapped while it was being opened."""


@dataclass(frozen=True)
class IndexFilters:
    """Restrictions on keyword search; None means no restriction."""
    year_from: int | None = None
    year_to: int | None = None
    chambers: frozenset[str] | set[str] | None = None
    sources: frozenset[str] | set[str] | None = None


def _atomic_save(path: Path, arr: np.ndarray) -> None:
    """Write `arr` as .npy to `<path>.tmp`, fsync, then rename over `path`."""
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "wb") as fh:
        np.save(fh, arr)
        fh.flush()
        os.fsync(fh.fileno())
    os.replace(tmp, path)
    _fsync_dir(path.parent)


def _fsync_dir(path: Path) -> None:
    try:
        fd = os.open(path, os.O_RDONLY)
    except OSError:
        return
    try:
        os.fsync(fd)
    except OSError:
        pass
    finally:
        os.close(fd)


def _unit(row) -> Unit:
    """A Unit from the _UNIT_COLS columns followed by `year`."""
    (source, unit_id, package_id, day, congress, session, chamber, edition, volume, title,
     pdf_url, details_url, scanned, first, last, year) = row
    day = date.fromisoformat(day)
    return Unit(source=source, unit_id=unit_id, package_id=package_id, date=day,
                congress=congress, session=session, chamber=chamber, edition=edition,
                volume=volume, title=title, pdf_url=pdf_url, details_url=details_url,
                scanned=bool(scanned), pages=None if first is None else (first, last),
                volume_year=None if year == day.year else year)


def _debate(row) -> Debate:
    source, debate_id, unit_id, heading, day, chamber, ordinal = row
    return Debate(source=source, debate_id=debate_id, unit_id=unit_id, heading=heading,
                  date=date.fromisoformat(day), chamber=chamber, ordinal=ordinal)


def _passage(row) -> Passage:
    source, passage_id, debate_id, ordinal, text, start, end, citation, pdf_url, scanned = row
    return Passage(source=source, passage_id=passage_id, debate_id=debate_id, ordinal=ordinal,
                   text=text, page_start=start, page_end=end, citation=citation,
                   pdf_url=pdf_url, scanned=bool(scanned))


def _match_expression(terms: Iterable[str], phrases: Iterable[str] = ()) -> str:
    """Plain words to an FTS5 expression: each word a quoted string, OR-joined. `phrases`: words
    in a row that a match must have, every one of them; the terms then only add to its score."""
    phrases = list(phrases)
    required, either = _joined(phrases, " AND "), _joined(terms, " OR ")
    if required and either:
        # a phrase stands beside the terms too: a match need not have any of them
        return f"{required} AND ({_joined(phrases[:1], '')} OR {either})"
    return required or either


def _joined(terms: Iterable[str], joint: str) -> str:
    seen: dict[str, None] = {}
    for term in terms:
        term = term.strip()
        if term:
            seen.setdefault(term, None)
    return joint.join('"' + t.replace('"', '""') + '"' for t in seen)


def _passes(meta: tuple[str, int, str], f: "IndexFilters") -> bool:
    source, year, chamber = meta
    return ((f.year_from is None or year >= f.year_from) and (f.year_to is None or year <= f.year_to)
            and (f.chambers is None or chamber in f.chambers)
            and (f.sources is None or source in f.sources))


def _check_name(source: str) -> None:
    if not source or "/" in source or "\\" in source or source in (".", "..") or "\0" in source:
        raise ValueError(f"source name not usable as a folder name: {source!r}")


def swap_in(new_dir: Path, current: Path) -> Path | None:
    """Make `new_dir` the current index: `current` → `current.old-<ts>`, `new_dir` → `current`.

    Returns the moved-aside old index (None if there was none). Open readers keep reading it;
    `remove_old` deletes it once it is 10 minutes old (the nightly job calls it).
    """
    new_dir, current = Path(new_dir), Path(current)
    if not (new_dir / DB_NAME).is_file():
        raise FileNotFoundError(f"no Record index in {new_dir}")
    old = None
    if current.exists():
        ts = int(time.time())
        while (current.parent / f"{current.name}.old-{ts}").exists():
            ts += 1
        old = current.parent / f"{current.name}.old-{ts}"
        os.rename(current, old)
    try:
        os.rename(new_dir, current)
    except OSError:
        if old is not None:
            os.rename(old, current)
        raise
    return old


def remove_old(current: Path, *, min_age: int = OLD_AFTER_SECONDS, now: float | None = None) -> list[Path]:
    """Delete `current.old-<ts>` folders older than `min_age` seconds; returns those removed."""
    current = Path(current)
    now = time.time() if now is None else now
    removed = []
    for path in sorted(current.parent.glob(f"{current.name}.old-*")):
        try:
            ts = int(path.name.rsplit("-", 1)[1])
        except ValueError:
            continue
        if now - ts >= min_age:
            shutil.rmtree(path)
            removed.append(path)
    return removed


class Index:
    def __init__(self, home: Path, *, readonly: bool = False):
        self.home = Path(home)
        self.readonly = readonly
        self.config: Config | None = None
        self.conn: sqlite3.Connection | None = None
        # Shards are read relative to this directory handle, so a reader opened before
        # `swap_in` keeps reading the index it opened.
        self._dir_fd: int | None = None
        self._lock_fd: int | None = None
        if readonly:
            self._open_readonly()
            return
        try:
            self.home.mkdir(parents=True, exist_ok=True)
            self._lock_writer()
            (self.home / "vectors").mkdir(exist_ok=True)
            self.conn = sqlite3.connect(self.home / DB_NAME, isolation_level=None,
                                        check_same_thread=False, timeout=30)
            self._dir_fd = os.open(self.home, os.O_RDONLY)
            before = self._stamp()[:-1]
            self.conn.executescript(_SCHEMA)
            after = self._stamp()[:-1]
            if after != before:     # tables an older index lacks were added: no passage changed
                table_mod.carry((*before, 0), (*after, 0))
            self.config = Config(self.conn)
            self._recover()
        except BaseException:
            self.close()
            raise

    def _lock_writer(self) -> None:
        """One writer per index: recovery deletes files a second writer may be writing."""
        fd = os.open(self.home / LOCK_NAME, os.O_RDWR | os.O_CREAT, 0o644)
        try:
            fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            os.close(fd)
            raise IndexBusy(f"Another crecsearch process is writing this index ({self.home}).") from None
        self._lock_fd = fd

    def _open_readonly(self) -> None:
        """Open db and folder handle from the same index folder, even while `swap_in` runs.

        The folder handle is taken first, then the database by path; both are checked to
        still be what `home` names. A swap in between is retried; an index that is gone
        (or not there yet) is IndexMissing, never a raw OS or SQLite error.
        """
        db = self.home / DB_NAME
        for attempt in range(_OPEN_TRIES):
            dir_fd = conn = None
            try:
                dir_fd = os.open(self.home, os.O_RDONLY)
                db_ino = os.stat(DB_NAME, dir_fd=dir_fd).st_ino
                conn = sqlite3.connect(db.absolute().as_uri() + "?mode=ro", uri=True,
                                       isolation_level=None, check_same_thread=False, timeout=30)
                has_passages = conn.execute(
                    "SELECT 1 FROM sqlite_master WHERE name='passages'").fetchone() is not None
                # The connection now holds the db open. `home` still names the folder we hold
                # and the db we opened is the one in it. (A folder only comes back to `home`
                # when swap_in rolls back, and then `home` was empty in between, so the
                # connect or a stat above failed.)
                if (os.stat(self.home).st_ino != os.fstat(dir_fd).st_ino
                        or os.stat(db).st_ino != db_ino):
                    raise _Moved
                if not has_passages:
                    raise IndexMissing(f"no Record index at {self.home}")
                self.conn, self._dir_fd = conn, dir_fd
                return
            except BaseException as exc:
                if conn is not None:
                    conn.close()
                if dir_fd is not None:
                    os.close(dir_fd)
                if not isinstance(exc, (_Moved, IndexMissing, FileNotFoundError,
                                        NotADirectoryError, sqlite3.DatabaseError)):
                    raise
                if isinstance(exc, IndexMissing) or attempt == _OPEN_TRIES - 1:
                    raise IndexMissing(f"no Record index at {self.home}") from exc
                time.sleep(0.01)  # a swap is under way; it takes a moment

    # ---- lifecycle -------------------------------------------------------------------
    def close(self) -> None:
        if self.conn is not None:
            self.conn.close()
            self.conn = None
        if self._dir_fd is not None:
            os.close(self._dir_fd)
            self._dir_fd = None
        if self._lock_fd is not None:
            os.close(self._lock_fd)  # releases the writer lock
            self._lock_fd = None

    def __enter__(self) -> "Index":
        return self

    def __exit__(self, *exc) -> None:
        self.close()

    def setting(self, name: str) -> str:
        """An index-build setting, read without writing (works read-only, without `meta`)."""
        default = DEFAULTS[name]
        try:
            row = self.conn.execute("SELECT value FROM meta WHERE name=?", (name,)).fetchone()
        except sqlite3.OperationalError:
            return default
        return default if row is None else row[0]

    # ---- writing ---------------------------------------------------------------------
    def has_unit(self, source: str, unit_id: str) -> bool:
        return self.conn.execute("SELECT 1 FROM units WHERE source=? AND unit_id=?",
                                 (source, unit_id)).fetchone() is not None

    def add(self, unit: Unit, debates_passages: Sequence[tuple[Debate, Sequence[Passage]]],
            vectors: np.ndarray) -> None:
        """Store one unit, its debates and passages and their (pending) vectors in one transaction."""
        self._writable()
        _check_name(unit.source)
        n = sum(len(ps) for _, ps in debates_passages)
        if not isinstance(vectors, np.ndarray) or vectors.dtype != np.int8 or vectors.ndim != 2:
            raise ValueError("vectors must be a 2-D int8 array")
        if vectors.shape[0] != n:
            raise ValueError(f"{vectors.shape[0]} vectors for {n} passages")
        width = self._width()
        if width is not None and vectors.shape[1] != width:
            raise ValueError(f"vectors have {vectors.shape[1]} dims; the index holds {width}")
        for d, ps in debates_passages:
            if d.unit_id != unit.unit_id or any(p.debate_id != d.debate_id for p in ps):
                raise ValueError(f"debate {d.debate_id} does not belong to unit {unit.unit_id}")
            if d.source != unit.source or any(p.source != unit.source for p in ps):
                raise ValueError(f"debate {d.debate_id} or its passages have a source other "
                                 f"than the unit's ({unit.source})")
        if self.has_unit(unit.source, unit.unit_id):
            raise ValueError(f"unit already indexed: {unit.source} {unit.unit_id}")
        year = unit.year  # a bound unit's volume year
        first, last = unit.pages if unit.pages else (None, None)
        c = self.conn
        c.execute("BEGIN IMMEDIATE")
        try:
            unit_row = c.execute(
                f"INSERT INTO units({_UNIT_COLS}, year) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (unit.source, unit.unit_id, unit.package_id, unit.date.isoformat(), unit.congress,
                 unit.session, unit.chamber, unit.edition, unit.volume, unit.title, unit.pdf_url,
                 unit.details_url, int(unit.scanned), first, last, year)).lastrowid
            i = 0
            for d, ps in debates_passages:
                filed = filed_year(unit.source, year, d.date)
                debate_row = c.execute(
                    f"INSERT INTO debates(unit, {_DEBATE_COLS}) VALUES (?,?,?,?,?,?,?,?)",
                    (unit_row, d.source, d.debate_id, d.unit_id, d.heading, d.date.isoformat(),
                     d.chamber, d.ordinal)).lastrowid
                for p in ps:
                    pid = c.execute(
                        f"INSERT INTO passages(unit, debate, {_PASSAGE_COLS}, year, chamber, edition)"
                        " VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                        (unit_row, debate_row, p.source, p.passage_id, p.debate_id, p.ordinal,
                         p.text, p.page_start, p.page_end, p.citation, p.pdf_url, int(p.scanned),
                         filed, d.chamber, unit.edition)).lastrowid
                    c.execute("INSERT INTO pending_vectors(passage, source, year, vec) VALUES (?,?,?,?)",
                              (pid, p.source, filed, vectors[i].tobytes()))
                    i += 1
            c.execute("COMMIT")
        except BaseException:
            c.execute("ROLLBACK")
            raise

    def set_texts(self, changes: Sequence[tuple[str, str]], vectors: np.ndarray) -> None:
        """Give stored passages another text: [(passage_id, new text)] and one vector for each.

        The vectors are written first and the texts (with their keyword rows) after them, in one
        transaction. Stopped in between, a passage has its old text and perhaps the new vector: it
        stays in `unfinished_texts`, and must be given a text (the same one will do) again. Nothing
        else about a passage changes, so the passage table in memory stays good and is carried over
        to the new state of the index."""
        self._writable()
        if not isinstance(vectors, np.ndarray) or vectors.dtype != np.int8 or vectors.ndim != 2:
            raise ValueError("vectors must be a 2-D int8 array")
        if len(vectors) != len(changes) or len({pid for pid, _ in changes}) != len(changes):
            raise ValueError("one vector for each passage, and each passage once")
        width = self._width()
        if width is not None and vectors.shape[1] != width:
            raise ValueError(f"vectors have {vectors.shape[1]} dims; the index holds {width}")
        c = self.conn
        before = self._stamp()[:-1]
        todo: list[tuple[int, str, str]] = []                      # rowid, old text, new text
        waiting: list[tuple[bytes, int]] = []                      # vectors not in a shard yet
        shards: dict[tuple[str, int], list[tuple[int, np.ndarray]]] = {}
        for (passage_id, text), vec in zip(changes, vectors):
            row = c.execute("SELECT id, text, source, year FROM passages WHERE passage_id=?", (passage_id,)).fetchone()
            if row is None:
                raise KeyError(f"no passage {passage_id!r}")
            rowid, old, source, year = row
            todo.append((rowid, old, text))
            if c.execute("SELECT 1 FROM pending_vectors WHERE passage=?", (rowid,)).fetchone():
                waiting.append((vec.tobytes(), rowid))
            else:
                shards.setdefault((source, year), []).append((rowid, vec))
        files = []
        for (source, year), wanted in shards.items():
            mat_path, ids_path = self._paths(source, year)
            rows = (self._shard_row(source, year) or (0, 0))[0]
            mat = np.load(mat_path)[:rows] if rows else np.zeros((0, vectors.shape[1]), dtype=np.int8)
            ids = np.load(ids_path)[:rows] if rows else np.zeros(0, dtype=np.int64)
            for rowid, vec in wanted:
                at = np.flatnonzero(ids == rowid)
                if len(at) != 1:
                    raise self._damaged(source, year, f"it has no vector for passage row {rowid}")
                mat[at[0]] = vec
            files.append((mat_path, mat))
        c.execute("BEGIN IMMEDIATE")
        try:
            c.executemany("INSERT OR IGNORE INTO retexting(passage_id) VALUES (?)", [(pid,) for pid, _ in changes])
            c.execute("COMMIT")
        except BaseException:
            c.execute("ROLLBACK")
            raise
        for mat_path, mat in files:
            _atomic_save(mat_path, mat)
        c.execute("BEGIN IMMEDIATE")
        try:
            c.executemany("DELETE FROM retexting WHERE passage_id=?", [(pid,) for pid, _ in changes])
            c.executemany("UPDATE pending_vectors SET vec=? WHERE passage=?", waiting)
            for rowid, old, text in todo:
                c.execute("INSERT INTO passages_fts(passages_fts, rowid, text) VALUES ('delete', ?, ?)", (rowid, old))
                c.execute("UPDATE passages SET text=? WHERE id=?", (text, rowid))
                c.execute("INSERT INTO passages_fts(rowid, text) VALUES (?, ?)", (rowid, text))
            c.execute("COMMIT")
        except BaseException:
            c.execute("ROLLBACK")
            raise
        table_mod.carry((*before, 0), (*self._stamp()[:-1], 0))

    def unfinished_texts(self) -> list[str]:
        """The passages a `set_texts` was stopped on: their vector may not be their text's."""
        try:
            return [r[0] for r in self.conn.execute("SELECT passage_id FROM retexting")]
        except sqlite3.OperationalError:     # an index never opened for writing since this was added
            return []

    def flush_shards(self) -> int:
        """Append pending vectors to their shards; returns how many vectors were written."""
        self._writable()
        groups = self.conn.execute(
            "SELECT source, year FROM pending_vectors GROUP BY source, year ORDER BY source, year"
        ).fetchall()
        written = 0
        for source, year in groups:
            rows, _gen = self._shard_row(source, year) or (0, 0)
            mat_path, ids_path = self._paths(source, year)
            pend = self.conn.execute(
                "SELECT passage, vec FROM pending_vectors WHERE source=? AND year=? ORDER BY passage",
                (source, year)).fetchall()
            new_ids = np.array([r[0] for r in pend], dtype=np.int64)
            new_mat = np.frombuffer(b"".join(r[1] for r in pend), dtype=np.int8)
            new_mat = new_mat.reshape(len(pend), -1)
            if rows:
                old_mat = np.load(mat_path)[:rows]
                old_ids = np.load(ids_path)[:rows]
                if old_mat.shape[1] != new_mat.shape[1]:
                    raise ValueError(f"shard {source}/{year} has {old_mat.shape[1]} dims, "
                                     f"pending vectors have {new_mat.shape[1]}")
                new_mat = np.concatenate([old_mat, new_mat])
                new_ids = np.concatenate([old_ids, new_ids])
            mat_path.parent.mkdir(parents=True, exist_ok=True)
            _atomic_save(mat_path, new_mat)
            _atomic_save(ids_path, new_ids)
            self._commit_shard(source, year, len(new_ids))
            written += len(pend)
        return written

    def _commit_shard(self, source: str, year: int, rows: int) -> None:
        c = self.conn
        c.execute("BEGIN IMMEDIATE")
        try:
            c.execute("INSERT INTO shards(source, year, rows, gen) VALUES (?,?,?,0) "
                      "ON CONFLICT(source, year) DO UPDATE SET rows=excluded.rows",
                      (source, year, rows))
            c.execute("DELETE FROM pending_vectors WHERE source=? AND year=?", (source, year))
            c.execute("COMMIT")
        except BaseException:
            c.execute("ROLLBACK")
            raise

    def remove_source(self, name: str, years: tuple[int, int] | None = None) -> int:
        """Delete a source's units, debates, passages, keyword rows and vectors; returns passages removed."""
        if years is None:
            return self._delete_units("source=?", (name,))
        return self._delete_units("source=? AND year BETWEEN ? AND ?", (name, years[0], years[1]))

    def daily_sources(self, year: int) -> set[str]:
        """The sources holding daily-edition units dated in `year`."""
        return {r[0] for r in self.conn.execute(
            "SELECT DISTINCT source FROM units WHERE edition='daily' AND year=?", (year,))}

    def daily_units(self, year: int, days: Iterable[date] | None = None) -> list[tuple[str, str]]:
        """(source, unit_id) of the daily-edition units of `year` (only those dated on `days`
        when given), sorted."""
        where, params = self._daily_where(year, days)
        return [(r[0], r[1]) for r in self.conn.execute(
            f"SELECT source, unit_id FROM units WHERE {where} ORDER BY source, unit_id", params)]

    def replace_daily_with_bound(self, year: int, days: Iterable[date] | None = None) -> int:
        """Drop the daily edition for `year` (the bound edition replaces it) unless kept by
        setting; only its units dated on `days` when given. Returns passages removed."""
        self._writable()
        if self.setting("keep_daily_where_bound") == "1":
            return 0
        return self._delete_units(*self._daily_where(year, days))

    @staticmethod
    def _daily_where(year: int, days: Iterable[date] | None) -> tuple[str, tuple]:
        if days is None:
            return "edition='daily' AND year=?", (year,)
        isos = sorted({d.isoformat() for d in days})
        return (f"edition='daily' AND year=? AND date IN ({','.join('?' * len(isos))})",
                (year, *isos))

    def _delete_units(self, where: str, params: tuple) -> int:
        self._writable()
        c = self.conn
        units = f"SELECT id FROM units WHERE {where}"
        c.execute("BEGIN IMMEDIATE")
        try:
            touched = c.execute(f"SELECT DISTINCT source, year FROM passages WHERE unit IN ({units})",
                                params).fetchall()
            c.execute(f"DELETE FROM pending_vectors WHERE passage IN "
                      f"(SELECT id FROM passages WHERE unit IN ({units}))", params)
            removed = c.execute(f"DELETE FROM passages WHERE unit IN ({units})", params).rowcount
            c.execute(f"DELETE FROM debates WHERE unit IN ({units})", params)
            c.execute(f"DELETE FROM units WHERE {where}", params)
            rewrite = self._mark_shrunk(touched)
            c.execute("COMMIT")
        except BaseException:
            c.execute("ROLLBACK")
            raise
        for source, year in rewrite:
            self._rewrite(source, year)
        return removed

    def remove_passages(self, rowids: Iterable[int]) -> int:
        """Delete these passages with their keyword rows and vectors, and debates left with none.
        Their units stay, so a build doesn't add them again. Returns passages removed."""
        self._writable()
        c = self.conn
        c.execute("CREATE TEMP TABLE IF NOT EXISTS going(id INTEGER PRIMARY KEY)")
        c.execute("DELETE FROM going")
        c.execute("BEGIN IMMEDIATE")
        try:
            c.executemany("INSERT OR IGNORE INTO going VALUES (?)", ((int(r),) for r in rowids))
            touched = c.execute("SELECT DISTINCT source, year FROM passages "
                                "WHERE id IN (SELECT id FROM going)").fetchall()
            debates = c.execute("SELECT DISTINCT debate FROM passages "
                                "WHERE id IN (SELECT id FROM going)").fetchall()
            c.execute("DELETE FROM pending_vectors WHERE passage IN (SELECT id FROM going)")
            removed = c.execute("DELETE FROM passages WHERE id IN (SELECT id FROM going)").rowcount
            c.executemany("DELETE FROM debates WHERE id=?1 AND NOT EXISTS "
                          "(SELECT 1 FROM passages WHERE debate=?1)", debates)
            rewrite = self._mark_shrunk(touched)
            c.execute("COMMIT")
        except BaseException:
            c.execute("ROLLBACK")
            raise
        for source, year in rewrite:
            self._rewrite(source, year)
        return removed

    _MISFILED = ("FROM passages p JOIN debates d ON d.id=p.debate "
                 "WHERE p.source=? AND p.year<>CAST(substr(d.date, 1, 4) AS INTEGER)")

    def misfiled(self, source: str) -> int:
        """How many passages `refile_years` would move."""
        self._refuse_refile(source)
        return self.conn.execute(f"SELECT count(*) {self._MISFILED}", (source,)).fetchone()[0]

    def refile_years(self, source: str, progress: Callable[[int], None] | None = None) -> int:
        """File each passage of a Globe source under its debate's year (an earlier version filed them
        under their unit's, and a debate's date can be corrected). The vectors move with them;
        nothing is embedded. A year at a time, each in one transaction: stopped half-way, the
        index stays whole and running it again does the rest. `progress` is told how many moved
        after each year. Returns passages moved."""
        self._refuse_refile(source)
        self._writable()
        c = self.conn
        self.flush_shards()                      # so that every vector to move is in a file
        moved = 0
        years = c.execute("SELECT DISTINCT year FROM passages WHERE source=? ORDER BY year", (source,)).fetchall()
        for (year,) in years:
            going = c.execute(f"SELECT p.id, CAST(substr(d.date, 1, 4) AS INTEGER) {self._MISFILED} "
                              "AND p.year=? ORDER BY p.id", (source, year)).fetchall()
            if not going:
                continue
            mat_path, ids_path = self._paths(source, year)
            rows = (self._shard_row(source, year) or (0, 0))[0]
            ids = np.load(ids_path)[:rows] if rows else np.zeros(0, dtype=np.int64)
            at = {int(rowid): i for i, rowid in enumerate(ids)}
            lost = next((rowid for rowid, _ in going if rowid not in at), None)
            if lost is not None:
                raise self._damaged(source, year, f"it has no vector for passage row {lost}")
            mat = np.load(mat_path, mmap_mode="r")
            c.execute("BEGIN IMMEDIATE")
            try:
                c.executemany("INSERT INTO pending_vectors(passage, source, year, vec) VALUES (?,?,?,?)",
                              ((rowid, source, to, mat[at[rowid]].tobytes()) for rowid, to in going))
                c.executemany("UPDATE passages SET year=? WHERE id=?", ((to, rowid) for rowid, to in going))
                rewrite = self._mark_shrunk([(source, year)])
                c.execute("COMMIT")
            except BaseException:
                c.execute("ROLLBACK")
                raise
            for shard in rewrite:
                self._rewrite(*shard)
            self.flush_shards()
            moved += len(going)
            if progress is not None:
                progress(len(going))
        return moved

    @staticmethod
    def _refuse_refile(source: str) -> None:
        if not filed_by_debate(source):
            raise ValueError(f"{source} is filed under its volumes' years, not its debates'")

    def _mark_shrunk(self, touched: Iterable[tuple[str, int]]) -> list[tuple[str, int]]:
        """Within a deletion: note the new size of each shard that lost rows; returns those to `_rewrite`."""
        rewrite = []
        for source, year in touched:
            shard = self._shard_row(source, year)
            if shard is None:
                continue
            rows, gen = shard
            ids = np.load(self._paths(source, year)[1])[:rows]
            keep = int(np.isin(ids, self._alive(source, year)).sum())
            if keep != rows:
                # odd gen: being rewritten; readers retry, a crash is finished on open
                self.conn.execute("UPDATE shards SET rows=?, gen=? WHERE source=? AND year=?",
                                  (keep, gen + 1, source, year))
                rewrite.append((source, year))
        return rewrite

    def _alive(self, source: str, year: int) -> np.ndarray:
        """Rowids that belong in the committed shard: stored passages not still pending."""
        rows = self.conn.execute(
            "SELECT id FROM passages WHERE source=? AND year=? "
            "AND id NOT IN (SELECT passage FROM pending_vectors)", (source, year)).fetchall()
        return np.array([r[0] for r in rows], dtype=np.int64)

    def _rewrite(self, source: str, year: int) -> None:
        """Rewrite a shard without the rows whose passages are gone, then mark it done."""
        mat_path, ids_path = self._paths(source, year)
        ids = np.load(ids_path) if ids_path.exists() else np.zeros(0, dtype=np.int64)
        mask = np.isin(ids, self._alive(source, year))
        mat = np.load(mat_path) if mat_path.exists() else None
        if mat is not None and len(mat) == len(ids):
            mat = mat[mask]
        elif mat is None or len(mat) != int(mask.sum()):
            # the vector file was replaced and the ids file not: mat is already filtered
            raise self._damaged(source, year, f"{mat_path.name} and {ids_path.name} do not match")
        ids = ids[mask]
        if len(ids) == 0:
            self.conn.execute("DELETE FROM shards WHERE source=? AND year=?", (source, year))
            mat_path.unlink(missing_ok=True)
            ids_path.unlink(missing_ok=True)
            return
        _atomic_save(mat_path, mat)
        _atomic_save(ids_path, ids)
        self.conn.execute("UPDATE shards SET rows=?, gen=gen+1 WHERE source=? AND year=?",
                          (len(ids), source, year))

    def _recover(self) -> None:
        """Bring shard files in line with the database after an interrupted run."""
        vdir = self.home / "vectors"
        for tmp in vdir.rglob("*.tmp"):
            tmp.unlink()
        known = set()
        for source, year, rows, gen in self.conn.execute(
                "SELECT source, year, rows, gen FROM shards").fetchall():
            mat_path, ids_path = self._paths(source, year)
            known.update((mat_path, ids_path))
            if gen % 2:
                self._rewrite(source, year)
                continue
            if not (mat_path.exists() and ids_path.exists()):
                raise self._damaged(source, year, "its files are missing")
            for path in (mat_path, ids_path):
                arr = np.load(path, mmap_mode="r")
                if len(arr) < rows:
                    raise self._damaged(source, year,
                                        f"{path.name} holds {len(arr)} rows; the index expects {rows}")
                if len(arr) > rows:
                    _atomic_save(path, np.array(arr[:rows]))
                del arr
        for path in vdir.rglob("*.npy"):
            if path not in known:
                path.unlink()  # a shard written but never committed

    # ---- reading ---------------------------------------------------------------------
    def coverage(self) -> dict[str, dict[int, int]]:
        """Passages stored, per source and year."""
        out: dict[str, dict[int, int]] = {}
        for source, year, n in self.conn.execute(
                "SELECT source, year, count(*) FROM passages GROUP BY source, year ORDER BY source, year"):
            out.setdefault(source, {})[year] = n
        return out

    def vectors(self, sources: Iterable[str] | None = None, year_from: int | None = None,
                year_to: int | None = None) -> Iterator[tuple[np.ndarray, np.ndarray]]:
        """(int8 vectors, int64 passage rowids) per committed shard, memory-mapped."""
        sql, params = "SELECT source, year FROM shards WHERE 1", []
        if sources is not None:
            sources = list(sources)
            sql += f" AND source IN ({','.join('?' * len(sources))})"
            params += sources
        if year_from is not None:
            sql += " AND year >= ?"
            params.append(year_from)
        if year_to is not None:
            sql += " AND year <= ?"
            params.append(year_to)
        for source, year in self.conn.execute(sql + " ORDER BY source, year", params).fetchall():
            got = self._read_shard(source, year)
            if got is not None:
                yield got

    def _read_shard(self, source: str, year: int) -> tuple[np.ndarray, np.ndarray] | None:
        mat = ids = None
        for _ in range(_READ_TRIES):
            before = self._shard_row(source, year)
            if before is None:
                return None
            mat = self._open_npy(f"vectors/{source}/{year}.npy")
            ids = self._open_npy(f"vectors/{source}/{year}.ids.npy")
            after = self._shard_row(source, year)
            if after is None:
                return None
            if mat is not None and ids is not None and before == after and before[1] % 2 == 0:
                n = min(before[0], len(mat), len(ids))
                return mat[:n], ids[:n]
            time.sleep(0.01)  # a rewrite is under way; it takes a moment
        if mat is not None and ids is not None and len(mat) == len(ids):
            return mat, ids  # one consistent generation; rows already deleted just won't resolve
        return None

    def _open_npy(self, rel: str) -> np.ndarray | None:
        try:
            fd = os.open(rel, os.O_RDONLY, dir_fd=self._dir_fd)
        except FileNotFoundError:
            return None
        with os.fdopen(fd, "rb") as fh:
            version = np.lib.format.read_magic(fh)
            if version == (1, 0):
                shape, fortran, dtype = np.lib.format.read_array_header_1_0(fh)
            else:
                shape, fortran, dtype = np.lib.format.read_array_header_2_0(fh)
            if shape[0] == 0:
                return np.zeros(shape, dtype=dtype)
            return np.memmap(fh, dtype=dtype, mode="r", offset=fh.tell(), shape=shape,
                             order="F" if fortran else "C")

    def fts(self, query_terms: list[str], filters: IndexFilters | None, limit: int, *,
            table: table_mod.PassageTable | None = None, phrases: Sequence[str] = ()) -> list[tuple[int, float]]:
        """Keyword search: (passage rowid, BM25 score, higher is better), best first. `table`: the
        passage table the caller already holds (a ranking uses one for all its steps). `phrases`:
        only passages that have every one of them (the terms then need not be there).

        Which passages pass the filters comes from the passage table in memory, never from the
        rows of `passages`. The matches are ranked inside the keyword index, and only in the
        stretches of rowids where passing passages lie (`Passing.stretches`): a source's passages
        sit together, so a search of the Statutes does not score the matches of the debates. In a
        stretch where every passage passes, the best `limit` matches are the answer. In a mixed
        one, a longer ranked look is tried first; if too few of its rows pass, every match of the
        stretch is taken once, unranked, and the filter and the ranking are done here."""
        expr = _match_expression(query_terms, phrases)
        if not expr or limit <= 0:
            return []
        f = filters or IndexFilters()
        table = self.table() if table is None else table
        passing = table.passing(f.year_from, f.year_to, f.chambers, f.sources)
        whole_index = (int(table.ids[0]), int(table.ids[-1])) if len(table.ids) else None
        found: list[tuple[int, float]] = []
        for stretch in passing.stretches:
            where, params = "", [expr]
            if (stretch.first, stretch.last) != whole_index:
                where, params = " AND rowid BETWEEN ? AND ?", [expr, stretch.first, stretch.last]
            fetch = limit if stretch.whole else max(limit * 8, _FTS_FETCH_MIN)
            rows = self.conn.execute(_FTS_MATCHES + where + " ORDER BY score, rowid LIMIT ?", [*params, fetch]).fetchall()
            kept = self._passing_rows(rows, passing)
            if len(kept) < limit and len(rows) == fetch:  # few of the best pass, and there are more matches
                kept = self._best_passing(self.conn.execute(_FTS_MATCHES + where, params), passing, limit)
            found += kept[:limit]
        if len(passing.stretches) > 1:
            found.sort(key=lambda row: (row[1], row[0]))  # bm25: lower is better; ties by rowid
        return [(rowid, -score) for rowid, score in found[:limit]]

    def phrase_rows(self, phrases: Sequence[str]) -> np.ndarray:
        """The rowids of all passages that have every one of `phrases`, ascending. Words match as
        they do in `fts`: case, accents and endings aside (tariff finds tariffs)."""
        expr = _match_expression((), phrases)
        if not expr:
            return np.zeros(0, dtype=np.int64)
        found = self.conn.execute("SELECT rowid FROM passages_fts WHERE passages_fts MATCH ? ORDER BY rowid", [expr])
        return np.fromiter((rowid for rowid, in found), dtype=np.int64)

    @staticmethod
    def _passing_rows(rows: list[tuple[int, float]], passing: table_mod.Passing) -> list[tuple[int, float]]:
        if not rows:
            return []
        ok = passing.of(np.fromiter((rowid for rowid, _score in rows), dtype=np.int64, count=len(rows)))
        return [(rowid, float(score)) for (rowid, score), keep in zip(rows, ok.tolist()) if keep]

    @staticmethod
    def _best_passing(cursor, passing: table_mod.Passing, limit: int) -> list[tuple[int, float]]:
        """The `limit` best (lowest score, then lowest rowid) passing rows of an unranked run of matches."""
        rowids, scores = np.zeros(0, dtype=np.int64), np.zeros(0, dtype=np.float64)
        while rows := cursor.fetchmany(_FTS_READ_ROWS):
            got = np.array(rows, dtype=np.float64)  # rowids are whole numbers far below 2**53: exact
            ids = got[:, 0].astype(np.int64)
            ok = passing.of(ids)
            rowids, scores = np.concatenate([rowids, ids[ok]]), np.concatenate([scores, got[ok, 1]])
            if len(rowids) > limit:
                best = np.lexsort((rowids, scores))[:limit]
                rowids, scores = rowids[best], scores[best]
        order = np.lexsort((rowids, scores))
        return list(zip(rowids[order].tolist(), scores[order].tolist()))

    def table(self) -> table_mod.PassageTable:
        """Every passage's debate, source, year and chamber, in memory (see `crecsearch.table`). It
        is read on the first call, which takes a few seconds on a large index, and again only after
        the index has changed; every opening of the same index in this process shares it."""
        return table_mod.current(self._stamp(), self.conn)

    def held_table(self) -> table_mod.PassageTable | None:
        """The table of the index as it is now if it is in memory already. While it stays the same
        object, nothing but the texts of passages has changed (see `table.carry`)."""
        return table_mod.held(self._stamp())

    def _stamp(self) -> tuple:
        """What tells one state of the database from another: the file (device, inode), its size and
        modified time, the change counter SQLite keeps in its header, and this connection's own
        writes (an index open for writing changes under itself)."""
        st = os.stat(DB_NAME, dir_fd=self._dir_fd)
        fd = os.open(DB_NAME, os.O_RDONLY, dir_fd=self._dir_fd)
        try:
            counter = os.pread(fd, 4, 24)
        finally:
            os.close(fd)
        return (st.st_dev, st.st_ino, st.st_size, st.st_mtime_ns, counter,
                0 if self.readonly else self.conn.total_changes)

    def passage_meta(self, ids: Iterable[int]) -> dict[int, tuple[str, int, str]]:
        """{passage rowid: (source, year, chamber)}; unknown rowids are left out."""
        ids = [int(i) for i in ids]
        out: dict[int, tuple[str, int, str]] = {}
        for start in range(0, len(ids), _CHUNK):
            chunk = ids[start:start + _CHUNK]
            for rowid, source, year, chamber in self.conn.execute(
                    f"SELECT id, source, year, chamber FROM passages "
                    f"WHERE id IN ({','.join('?' * len(chunk))})", chunk):
                out[rowid] = (source, year, chamber)
        return out

    def passage(self, passage_id: str) -> Passage | None:
        """The passage with this id, or None."""
        row = self.conn.execute(
            f"SELECT {_PASSAGE_COLS} FROM passages WHERE passage_id=?", (passage_id,)).fetchone()
        return None if row is None else _passage(row)

    def chambers(self) -> dict[str, set[str]]:
        """The chambers (or kinds of statute) each source's debates have."""
        out: dict[str, set[str]] = {}
        for source, chamber in self.conn.execute("SELECT DISTINCT source, chamber FROM debates"):
            out.setdefault(source, set()).add(chamber)
        return out

    def passages(self, ids: Iterable[int]) -> list[Passage]:
        """Passages by rowid, in the order given; unknown rowids are skipped."""
        ids = [int(i) for i in ids]
        found: dict[int, Passage] = {}
        for start in range(0, len(ids), _CHUNK):
            chunk = ids[start:start + _CHUNK]
            for row in self.conn.execute(
                    f"SELECT id, {_PASSAGE_COLS} FROM passages WHERE id IN ({','.join('?' * len(chunk))})",
                    chunk):
                found[row[0]] = _passage(row[1:])
        return [found[i] for i in ids if i in found]

    def passage_facts(self, ids: Iterable[int]) -> dict[int, tuple[str, str]]:
        """{passage rowid: (debate_id, chamber)}; unknown rowids are left out."""
        ids = [int(i) for i in ids]
        out: dict[int, tuple[str, str]] = {}
        for start in range(0, len(ids), _CHUNK):
            chunk = ids[start:start + _CHUNK]
            for rowid, debate_id, chamber in self.conn.execute(
                    f"SELECT id, debate_id, chamber FROM passages "
                    f"WHERE id IN ({','.join('?' * len(chunk))})", chunk):
                out[rowid] = (debate_id, chamber)
        return out

    def passage_rowids(self, debate_id: str) -> list[int]:
        """Rowids of a debate's passages, in order (through the indexed `debate` column)."""
        return [r[0] for r in self.conn.execute(
            "SELECT p.id FROM debates d JOIN passages p ON p.debate = d.id "
            "WHERE d.debate_id=? ORDER BY p.ordinal", (debate_id,))]

    def stretch(self, debate_id: str, first: int, last: int) -> list[Passage]:
        """A debate's passages numbered `first` to `last` (their `ordinal`), in order."""
        return [_passage(row) for row in self.conn.execute(
            f"SELECT {', '.join('p.' + c.strip() for c in _PASSAGE_COLS.split(','))} FROM debates d "
            "JOIN passages p ON p.debate = d.id WHERE d.debate_id=? AND p.ordinal BETWEEN ? AND ? "
            "ORDER BY p.ordinal", (debate_id, first, last))]

    def debate_totals(self, debate_ids: Iterable[str]) -> dict[str, int]:
        """{debate_id: number of passages}, one grouped indexed query per 500 ids; unknown ids left out."""
        ids = list(dict.fromkeys(debate_ids))
        out: dict[str, int] = {}
        for start in range(0, len(ids), _CHUNK):
            chunk = ids[start:start + _CHUNK]
            out.update(self.conn.execute(
                "SELECT d.debate_id, count(*) FROM debates d JOIN passages p ON p.debate = d.id "
                f"WHERE d.debate_id IN ({','.join('?' * len(chunk))}) GROUP BY d.id", chunk).fetchall())
        return out

    def debate_facts(self, debate_ids: Iterable[str]) -> dict[str, tuple[date, str, str]]:
        """{debate_id: (date, chamber, source)}: what a list of results can be put in order by.
        One indexed query per 500 ids; unknown ids left out."""
        ids = list(dict.fromkeys(debate_ids))
        out: dict[str, tuple[date, str, str]] = {}
        for start in range(0, len(ids), _CHUNK):
            chunk = ids[start:start + _CHUNK]
            for debate_id, day, chamber, source in self.conn.execute(
                    "SELECT debate_id, date, chamber, source FROM debates "
                    f"WHERE debate_id IN ({','.join('?' * len(chunk))})", chunk):
                out[debate_id] = (date.fromisoformat(day), chamber, source)
        return out

    def debate(self, debate_id: str) -> tuple[Debate, Unit, list[Passage]]:
        row = self.conn.execute(
            f"SELECT d.id, {', '.join('d.' + c.strip() for c in _DEBATE_COLS.split(','))}, "
            f"{', '.join('u.' + c.strip() for c in _UNIT_COLS.split(','))}, u.year "
            "FROM debates d JOIN units u ON u.id = d.unit WHERE d.debate_id=?", (debate_id,)).fetchone()
        if row is None:
            raise KeyError(f"no debate {debate_id!r}")
        d = _debate(row[1:8])
        u = _unit(row[8:])
        ps = [_passage(r) for r in self.conn.execute(
            f"SELECT {_PASSAGE_COLS} FROM passages WHERE debate=? ORDER BY ordinal", (row[0],))]
        return d, u, ps

    # ---- helpers ---------------------------------------------------------------------
    def _writable(self) -> None:
        if self.readonly:
            raise ReadOnlyIndex(f"the index at {self.home} is open read-only")

    def _damaged(self, source: str, year: int, why: str) -> RuntimeError:
        stem = self.home / "vectors" / source / str(year)
        return RuntimeError(
            f"The vector shard {source}/{year} is damaged: {why}. Delete {stem}.npy and "
            f"{stem}.ids.npy, then run \"crecsearch index --rebuild\" to rebuild the index.")

    def _paths(self, source: str, year: int) -> tuple[Path, Path]:
        base = self.home / "vectors" / source
        return base / f"{year}.npy", base / f"{year}.ids.npy"

    def _shard_row(self, source: str, year: int) -> tuple[int, int] | None:
        row = self.conn.execute("SELECT rows, gen FROM shards WHERE source=? AND year=?",
                                (source, year)).fetchone()
        return None if row is None else (row[0], row[1])

    def _width(self) -> int | None:
        row = self.conn.execute("SELECT length(vec) FROM pending_vectors LIMIT 1").fetchone()
        if row is not None:
            return row[0]
        row = self.conn.execute("SELECT source, year FROM shards LIMIT 1").fetchone()
        if row is not None:
            return int(np.load(self._paths(*row)[0], mmap_mode="r").shape[1])
        return None

    swap_in = staticmethod(swap_in)
    remove_old = staticmethod(remove_old)
