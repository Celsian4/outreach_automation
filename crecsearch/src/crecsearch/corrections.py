"""Corrections of text that was misread from a scan.

`Store` is the record of them, in a file of its own outside the index folder: who changed which
passage when, from what text to what text, and who undid it. The record is the truth. The index
is brought in line with it by `bring_in_line`: after a save, when the site starts, and after the
index was rebuilt or replaced.

A rebuild can read or cut a passage differently, so one passage id can stand for several readings,
each with corrections of its own. A stored passage is only written over when it holds a text of
one of them, and then only with what that reading's own corrections make of it. A passage that
holds something else is left alone.

Neighbouring passages of a debate share a paragraph (index setting `overlap_paragraphs`), so a
correction inside the shared part changes the neighbour too, as part of the same correction.
"""
from __future__ import annotations

import fcntl
import hashlib
import logging
import os
import re
import sqlite3
import threading
from contextlib import closing
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Callable, Iterable, Sequence

import numpy as np

from crecsearch.edits import Edit, moved as _moved
from crecsearch.embed import quantize
from crecsearch.index import DB_NAME, LOCK_NAME, Index, IndexBusy, IndexMissing
from crecsearch.joined import Cutting, Joined, join
from crecsearch.model import Passage
from crecsearch.passages import clean_text

__all__ = ["MAX_JOINED", "MAX_TEXT", "CannotUndo", "Correction", "Effective", "NotScanned", "NothingToSave", "Outcome",
           "Refused", "Row", "Saved", "Stale", "Store", "TooLong", "bring_in_line", "carry_edit", "correct",
           "correct_joined", "fingerprint", "row", "split", "tidy"]

MAX_TEXT = 20_000       # characters in one corrected passage (a passage is about 300 words)
MAX_JOINED = 10         # passages in a row that can be opened and corrected as one text
SHARED_WORDS = 3        # fewer words in common at the edge of two passages is chance, not a shared paragraph
STALE = ("This text was changed while you were editing. Copy your version, close the page "
         "and open it again to see the new text.")
ONLY_A_JOINT = ("The only change is where two passages meet, and that can't be saved: the index doesn't record "
                "whether a new paragraph starts there.")
EMPTIED = "That would leave one of the passages this text is made of empty."
TOO_LONG_JOINED = f"That text is too long: at most {MAX_TEXT:,} characters in each passage."
BUSY = "An index run or a copy of the index is going on. The correction is saved and will be added when it ends."
NO_WRITE = "The index can't be changed right now. The correction is saved and will be added later."
NO_INDEX = "The index isn't here right now. The correction is saved and will be added later."
NO_MODEL = "The search model isn't available. The correction is saved and will be added later."
_CHUNK = 500
_EMBED = 64             # passages embedded and written at a time
_applying = threading.Lock()
log = logging.getLogger(__name__)

_SCHEMA = """
CREATE TABLE IF NOT EXISTS corrections(
    id INTEGER PRIMARY KEY AUTOINCREMENT, at REAL NOT NULL, who TEXT NOT NULL,
    passage_id TEXT NOT NULL, source TEXT NOT NULL, citation TEXT NOT NULL,
    undone_at REAL, undone_by TEXT);
CREATE TABLE IF NOT EXISTS changes(
    correction INTEGER NOT NULL REFERENCES corrections(id), passage_id TEXT NOT NULL,
    before TEXT NOT NULL, after TEXT NOT NULL,
    reading INTEGER NOT NULL,   -- the first correction made of this reading of the passage
    PRIMARY KEY(correction, passage_id));
CREATE INDEX IF NOT EXISTS changes_passage ON changes(passage_id, correction);
"""


class Refused(Exception):
    """A correction that can't be saved; the message is for the person who made it."""


class Stale(Refused):
    pass


class NothingToSave(Refused):
    pass


class TooLong(Refused):
    pass


class NotScanned(Refused):
    pass


class CannotUndo(Refused):
    pass


@dataclass(frozen=True)
class Saved:
    id: int
    passages: tuple[str, ...]     # the passage corrected, then neighbours that got the same fix
    whole: bool = True            # of a joined text: it now reads as typed, where its passages meet too


@dataclass(frozen=True)
class Effective:
    """What a passage says once its corrections count: `who` and `at` name the latest one, None
    without one; `waiting`: the index doesn't hold this text yet; `original`: as the scan was read."""
    text: str
    who: str | None = None
    at: float | None = None
    waiting: bool = False
    original: str | None = None
    reading: int | None = None    # which reading's corrections these are; None: never corrected


@dataclass(frozen=True)
class Correction:
    id: int
    at: float
    who: str
    passage_id: str
    source: str
    citation: str
    undone_at: float | None
    undone_by: str | None
    before: str
    after: str
    reading: int
    passages: int                 # how many passages it changed
    can_undo: bool


@dataclass(frozen=True)
class Outcome:
    """`done`: the index says what the record says, but for the passages `left` as they are."""
    done: bool
    changed: int = 0
    left: tuple[str, ...] = ()
    reason: str | None = None


@dataclass(frozen=True)
class _History:
    """The corrections of one reading of a passage."""
    wanted: str                   # what the passage should say
    known: frozenset[str]         # every text it has had
    active: bool                  # a correction still counts
    who: str
    at: float
    original: str                 # what the first correction was made from
    reading: int


def fingerprint(text: str) -> str:
    """Names the text an editor was opened on, so a save can tell that it has changed since."""
    return hashlib.sha256(text.encode("utf-8", "surrogatepass")).hexdigest()


def tidy(text: str) -> str:
    """As typed, but with plain line ends, no control characters, no trailing spaces, at most one
    blank line at a time and none around the text."""
    text = clean_text(text)
    text = re.sub(r"[ \t]+\n", "\n", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


# ---- the same fix in the neighbour ----------------------------------------------------------

def _shared(first: str, second: str) -> int:
    """Characters at the end of `first` that also open `second` (0 for less than SHARED_WORDS words)."""
    for size in range(min(len(first), len(second)), 0, -1):
        if first.endswith(second[:size]):
            whole = size == len(first) or not (first[-size - 1].isalnum() and second[0].isalnum())
            whole = whole and (size == len(second) or not (second[size - 1].isalnum() and second[size].isalnum()))
            if whole:
                return size if len(second[:size].split()) >= SHARED_WORDS else 0
    return 0


def carry_edit(old: str, new: str, neighbour: str, side: str) -> str | None:
    """`neighbour` (the "next" or the "previous" passage) with the change from `old` to `new` made
    in the part the two passages share; None when nothing in it changes."""
    if side == "next":
        size = _shared(old, neighbour)
        at = _moved(old, new, len(old) - size, shared_after=True) if size else None
        out = None if at is None else new[at:] + neighbour[size:]
    else:
        size = _shared(neighbour, old)
        at = _moved(old, new, size, shared_after=False) if size else None
        out = None if at is None else neighbour[:len(neighbour) - size] + new[:at]
    return out if out and out != neighbour and out.strip() else None


# ---- passages in a row, corrected as one text ----------------------------------------------

@dataclass(frozen=True)
class Row:
    """Passages that follow each other in a debate, as the index holds them, with what joining
    them takes: the passages just before and after (None at the debate's ends) and the settings
    the index was cut with."""
    passages: tuple[Passage, ...]
    before: Passage | None
    after: Passage | None
    cutting: Cutting

    def joined(self, now: dict[str, "Effective"] | None = None) -> Joined:
        """The passages as one text: as stored, or each saying what `now` has for it. How they
        meet is worked out from the texts as first read (`crecsearch.joined.join`)."""
        now = now or {}

        def text(p: Passage) -> str:
            return now[p.passage_id].text if p.passage_id in now else p.text

        def read(p: Passage) -> str:
            return (now[p.passage_id].original if p.passage_id in now else None) or p.text

        return join([replace(p, text=text(p)) for p in self.passages], before=read(self.before) if self.before else "",
                    last=self.after is None, cutting=self.cutting, originals={p.passage_id: read(p) for p in self.passages})

    def as_read(self, now: dict[str, "Effective"]) -> str | None:
        """The joined text as first read from the scan, when a correction has changed it since."""
        if all(now[p.passage_id].original in (None, now[p.passage_id].text) for p in self.passages):
            return None
        return join([replace(p, text=now[p.passage_id].original or now[p.passage_id].text) for p in self.passages],
                    before=(now[self.before.passage_id].original or self.before.text) if self.before else "",
                    last=self.after is None, cutting=self.cutting).text


def row(index: Index, first_id: str, last_id: str) -> Row:
    """The passages from `first_id` to `last_id`, which is later in the same debate (or the same
    passage). KeyError when they are not that, or are more than MAX_JOINED."""
    first, last = index.passage(first_id), index.passage(last_id)
    if first is None or last is None or first.debate_id != last.debate_id \
            or not 0 <= last.ordinal - first.ordinal < MAX_JOINED:
        raise KeyError(first_id)
    found = {p.ordinal: p for p in index.stretch(first.debate_id, first.ordinal - 1, last.ordinal + 1)}
    if any(n not in found for n in range(first.ordinal, last.ordinal + 1)):
        raise KeyError(first_id)
    return Row(tuple(found[n] for n in range(first.ordinal, last.ordinal + 1)), found.get(first.ordinal - 1),
               found.get(last.ordinal + 1), Cutting.of(index.setting))


def split(one: Joined, new: str) -> list[str]:
    """What each passage of the joined text `one` says once the whole is changed to `new`.
    A change inside a paragraph two passages share goes to both. Where two passages only meet,
    what is added between them goes to the first, and nothing typed is left out."""
    count, edit = len(one.passages), Edit(one.text, new)
    starts, ends = [0] * count, [len(new)] * count
    for i in range(1, count):
        at, end = one.offsets[i], one.ends[i - 1]
        if at < end:        # from `at` to `end` both have
            starts[i] = edit.moved(at, shared_after=True, across="before")
            ends[i - 1] = edit.moved(end, shared_after=False, across="after")
        else:
            starts[i] = ends[i - 1] = edit.moved(at, shared_after=None, across="after")
        starts[i] = max(starts[i], starts[i - 1])       # in the passages' own order, and no text left between two
        ends[i - 1] = max(ends[i - 1], starts[i], ends[i - 2] if i > 1 else 0)
    return [p.text[:skip] + new[a:b] for p, skip, a, b in zip(one.passages, one.skips, starts, ends)]


# ---- the record -----------------------------------------------------------------------------

class Store:
    """The corrections file at `path`, made on the first save."""

    def __init__(self, path: Path):
        self.path = Path(path)

    def _connect(self) -> sqlite3.Connection:
        fresh = not self.path.exists()
        self.path.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(self.path, isolation_level=None, timeout=30)
        if fresh:
            os.chmod(self.path, 0o600)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        conn.executescript(_SCHEMA)
        return conn

    def _histories(self, conn: sqlite3.Connection, ids: Iterable[str] | None = None) -> dict[str, list[_History]]:
        """The readings of each of these passages (None: every one ever corrected), latest first."""
        sql = ("SELECT h.passage_id, h.reading, h.before, h.after, c.who, c.at, c.undone_at FROM changes h "
               "JOIN corrections c ON c.id = h.correction{} ORDER BY h.passage_id, c.id")
        rows: list[sqlite3.Row] = []
        if ids is None:
            rows = conn.execute(sql.format("")).fetchall()
        else:
            ids = list(dict.fromkeys(ids))
            for start in range(0, len(ids), _CHUNK):
                chunk = ids[start:start + _CHUNK]
                rows += conn.execute(sql.format(f" WHERE h.passage_id IN ({','.join('?' * len(chunk))})"), chunk)
        per: dict[tuple[str, int], list[sqlite3.Row]] = {}
        for row in rows:
            per.setdefault((row["passage_id"], row["reading"]), []).append(row)
        out: dict[str, list[_History]] = {}
        for (passage_id, reading), steps in sorted(per.items(), key=lambda item: -item[0][1]):
            last = max((i for i, s in enumerate(steps) if s["undone_at"] is None), default=-1)
            # undone since the last one that counts: back to what the first of those was made from
            wanted = steps[last + 1]["before"] if last + 1 < len(steps) else steps[last]["after"]
            named = steps[last]
            known = frozenset(t for s in steps for t in (s["before"], s["after"]))
            out.setdefault(passage_id, []).append(_History(wanted, known, last >= 0, named["who"], named["at"],
                                                           steps[0]["before"], reading))
        return out

    def histories(self, ids: Iterable[str] | None = None) -> dict[str, list[_History]]:
        if not self.path.exists():
            return {}
        with closing(self._connect()) as conn:
            return self._histories(conn, ids)

    @staticmethod
    def _effective(passage: Passage, readings: Sequence[_History] | None) -> Effective:
        h = _of(readings, passage.text)
        if h is None:
            return Effective(passage.text)
        return Effective(h.wanted, h.who if h.active else None, h.at if h.active else None, h.wanted != passage.text,
                         h.original, h.reading)

    def effective(self, passages: Sequence[Passage]) -> dict[str, Effective]:
        """What these stored passages say, by passage id, corrections included."""
        found = self.histories([p.passage_id for p in passages]) if passages else {}
        return {p.passage_id: self._effective(p, found.get(p.passage_id)) for p in passages}

    def save(self, passage: Passage, neighbours: Sequence[tuple[str, Passage]], base: str, text: str, *,
             who: str, at: float) -> Saved:
        """Record one correction of `passage`, with the same fix in `neighbours` [(side, passage)]."""
        text = tidy(text)
        if len(text) > MAX_TEXT:
            raise TooLong(f"That text is too long: at most {MAX_TEXT:,} characters.")
        if not text:
            raise NothingToSave("The corrected text is empty.")
        with closing(self._connect()) as conn:
            conn.execute("BEGIN IMMEDIATE")     # look and add in one step: two people can't both win
            try:
                found = self._histories(conn, [passage.passage_id, *(p.passage_id for _, p in neighbours)])
                current = self._effective(passage, found.get(passage.passage_id))
                old = current.text
                if fingerprint(old) != base:
                    raise Stale(STALE)
                if text == tidy(old):
                    raise NothingToSave("Nothing was changed.")
                changes = [(passage.passage_id, old, text, current.reading)]
                for side, other in neighbours:
                    theirs = self._effective(other, found.get(other.passage_id))
                    now = carry_edit(old, text, theirs.text, side)
                    if now is not None:
                        changes.append((other.passage_id, theirs.text, now, theirs.reading))
                number = conn.execute("INSERT INTO corrections(at, who, passage_id, source, citation) VALUES (?,?,?,?,?)",
                                      (at, who, passage.passage_id, passage.source, passage.citation)).lastrowid
                conn.executemany("INSERT INTO changes(correction, passage_id, before, after, reading) VALUES (?,?,?,?,?)",
                                 [(number, *change, reading or number) for *change, reading in changes])
                conn.execute("COMMIT")
            except BaseException:
                conn.execute("ROLLBACK")
                raise
        return Saved(number, tuple(change[0] for change in changes))

    def save_joined(self, found: Row, base: str, text: str, *, who: str, at: float) -> Saved:
        """Record one correction of the passages of `found` read as one text: each passage whose
        words changed, and the same fix in the passages just outside that repeat them."""
        text = tidy(text)
        if len(text) > MAX_TEXT * len(found.passages):          # before anything is compared, which takes time
            raise TooLong(TOO_LONG_JOINED)
        if not text:
            raise NothingToSave("The corrected text is empty.")
        around = [p for p in (found.before, *found.passages, found.after) if p is not None]
        with closing(self._connect()) as conn:
            conn.execute("BEGIN IMMEDIATE")
            try:
                histories = self._histories(conn, [p.passage_id for p in around])
                now = {p.passage_id: self._effective(p, histories.get(p.passage_id)) for p in around}
                one = found.joined(now)
                if fingerprint(one.text) != base:
                    raise Stale(STALE)
                if text == tidy(one.text):
                    raise NothingToSave("Nothing was changed.")
                parts = [tidy(part) for part in split(one, text)]
                if any(len(part) > MAX_TEXT for part in parts):
                    raise TooLong(TOO_LONG_JOINED)
                if not all(parts):
                    raise NothingToSave(EMPTIED)
                changes = [(p.passage_id, now[p.passage_id].text, new, now[p.passage_id].reading)
                           for p, new in zip(found.passages, parts) if new != tidy(now[p.passage_id].text)]
                if not changes:
                    raise NothingToSave(ONLY_A_JOINT)
                named = next(p for p in found.passages if p.passage_id == changes[0][0])
                changed = {passage_id: new for passage_id, _old, new, _reading in changes}
                for side, other, mine in (("previous", found.before, found.passages[0]),
                                          ("next", found.after, found.passages[-1])):
                    if other is not None and mine.passage_id in changed:
                        theirs = now[other.passage_id]
                        carried = carry_edit(now[mine.passage_id].text, changed[mine.passage_id], theirs.text, side)
                        if carried is not None:
                            changes.append((other.passage_id, theirs.text, carried, theirs.reading))
                number = conn.execute("INSERT INTO corrections(at, who, passage_id, source, citation) VALUES (?,?,?,?,?)",
                                      (at, who, named.passage_id, named.source, named.citation)).lastrowid
                conn.executemany("INSERT INTO changes(correction, passage_id, before, after, reading) VALUES (?,?,?,?,?)",
                                 [(number, *change, reading or number) for *change, reading in changes])
                conn.execute("COMMIT")
            except BaseException:
                conn.execute("ROLLBACK")
                raise
        after = {p.passage_id: replace(now[p.passage_id], text=changed.get(p.passage_id, now[p.passage_id].text),
                                       original=now[p.passage_id].original or now[p.passage_id].text)
                 for p in around}
        return Saved(number, tuple(change[0] for change in changes), tidy(found.joined(after).text) == text)

    _LATER = ("EXISTS (SELECT 1 FROM changes mine JOIN changes h ON h.passage_id = mine.passage_id "
              "AND h.reading = mine.reading "
              "JOIN corrections l ON l.id = h.correction "
              "WHERE mine.correction = c.id AND l.id > c.id AND l.undone_at IS NULL)")

    def undo(self, number: int, who: str, at: float) -> None:
        with closing(self._connect()) as conn:
            conn.execute("BEGIN IMMEDIATE")
            try:
                row = conn.execute(f"SELECT undone_at, {self._LATER} AS later FROM corrections c WHERE id = ?",
                                   (number,)).fetchone()
                if row is None:
                    raise CannotUndo("There is no such correction.")
                if row["undone_at"] is not None:
                    raise CannotUndo("That correction was already undone.")
                if row["later"]:
                    raise CannotUndo("A later correction changed the same text. Undo the later one first.")
                conn.execute("UPDATE corrections SET undone_at = ?, undone_by = ? WHERE id = ?", (at, who, number))
                conn.execute("COMMIT")
            except BaseException:
                conn.execute("ROLLBACK")
                raise

    def listing(self, limit: int = 100, offset: int = 0) -> list[Correction]:
        """Corrections, newest first, undone ones included."""
        if not self.path.exists():
            return []
        with closing(self._connect()) as conn:
            rows = conn.execute(
                f"SELECT c.*, h.before, h.after, h.reading, (SELECT count(*) FROM changes WHERE correction = c.id) AS passages, "
                f"c.undone_at IS NULL AND NOT {self._LATER} AS can_undo FROM corrections c "
                "JOIN changes h ON h.correction = c.id AND h.passage_id = c.passage_id "
                "ORDER BY c.id DESC LIMIT ? OFFSET ?", (limit, offset)).fetchall()
        return [Correction(**{**dict(row), "can_undo": bool(row["can_undo"])}) for row in rows]


def _of(readings: Sequence[_History] | None, text: str) -> _History | None:
    """The reading (the latest, of several) that `text` belongs to."""
    return next((h for h in readings or () if text in h.known), None)


def correct(store: Store, index: Index, passage_id: str, base: str, text: str, *, who: str, at: float) -> Saved:
    """Save `text` as what `passage_id` really says. `base` is the `fingerprint` of the text the
    person was shown. The index itself is changed by `bring_in_line`."""
    passage = index.passage(passage_id)
    if passage is None:
        raise KeyError(passage_id)
    if not passage.scanned:
        raise NotScanned("This text wasn't read from a scan, so it can't be corrected here.")
    around = {p.ordinal - passage.ordinal: p for p in index.passages(index.passage_rowids(passage.debate_id))}
    neighbours = [(side, around[step]) for step, side in ((-1, "previous"), (1, "next")) if step in around]
    return store.save(passage, neighbours, base, text, who=who, at=at)


def correct_joined(store: Store, index: Index, first_id: str, last_id: str, base: str, text: str, *, who: str,
                   at: float) -> Saved:
    """Save `text` as what the passages from `first_id` to `last_id` really say, read as one
    text. `base` is the `fingerprint` of the joined text the person was shown."""
    found = row(index, first_id, last_id)
    if not all(p.scanned for p in found.passages):
        raise NotScanned("This text wasn't read from a scan, so it can't be corrected here.")
    return store.save_joined(found, base, text, who=who, at=at)


# ---- the index ------------------------------------------------------------------------------

def bring_in_line(store: Store, home: Path, embedder: Callable[[Index], object]) -> Outcome:
    """Write every correction (and every undoing of one) the index doesn't have yet into it.
    `embedder(index)` gives the model, and is asked only when there is something to write."""
    from crecsearch import cli      # cli imports most of the package

    home, changed = Path(home), 0
    with _applying:
        wanted = store.histories()      # (read in here: what was undone while waiting is not written)
        if not wanted:
            return Outcome(True)
        try:
            with Index(home, readonly=True) as ix:
                opened = os.stat(home / DB_NAME).st_ino
                todo, left = _differences(ix, wanted)
                if not todo:
                    return Outcome(True, 0, left)
                if (held := _held(home)) is not None:       # before the model does its work for nothing
                    return Outcome(False, 0, left, held)
                try:
                    model = embedder(ix)
                    batches = [(part, quantize(np.asarray(model.documents([new for _, _, new in part]))))
                               for part in _parts(ix, todo)]
                except (sqlite3.Error, OSError):
                    raise
                except Exception:
                    log.exception("corrections: the texts could not be embedded")
                    return Outcome(False, 0, left, NO_MODEL)
            if os.stat(home / DB_NAME).st_ino != opened:    # another index was put in its place meanwhile
                return Outcome(False, 0, left, NO_WRITE)
            with cli._Running(home), Index(home) as ix:
                for part, vectors in batches:
                    now = {p: ix.passage(p) for p, _, _ in part}
                    keep = [i for i, (p, old, _) in enumerate(part) if now[p] is not None and now[p].text == old]
                    if keep:        # (one changed or gone since it was looked at waits for the next time)
                        ix.set_texts([(part[i][0], part[i][2]) for i in keep], vectors[keep])
                        changed += len(keep)
            return Outcome(changed == len(todo), changed, left, None if changed == len(todo) else BUSY)
        except (cli.CliError, IndexBusy):
            return Outcome(False, changed, reason=BUSY)
        except (IndexMissing, FileNotFoundError):
            return Outcome(False, changed, reason=NO_INDEX)
        except (sqlite3.Error, OSError, ValueError, RuntimeError):      # the last two: vectors that don't fit it
            log.exception("corrections: the index could not be changed")
            return Outcome(False, changed, reason=NO_WRITE)


def _held(home: Path) -> str | None:
    """Why the index at `home` can't be written to at the moment, or None."""
    from crecsearch import cli

    if cli._moved_note(home) is not None or cli._running_pid(home) not in (None, os.getpid()):
        return BUSY
    if not os.access(home, os.W_OK) or not os.access(home / DB_NAME, os.W_OK):
        return NO_WRITE
    try:
        fd = os.open(home / LOCK_NAME, os.O_RDWR)
    except OSError:
        return None                     # no writer yet; opening the index says the rest
    try:
        fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        return BUSY
    finally:
        os.close(fd)
    return None


def _differences(ix: Index, wanted: dict[str, list[_History]]) -> tuple[list[tuple[str, str, str]], tuple[str, ...]]:
    """([(passage id, text now, text wanted)], the corrected passages to leave as they are)."""
    todo, left = [], []
    unfinished = set(ix.unfinished_texts())     # written half-way: once more, whatever they should say now
    for passage_id in [*wanted, *(unfinished - wanted.keys())]:
        passage, readings = ix.passage(passage_id), wanted.get(passage_id, [])
        h = None if passage is None else _of(readings, passage.text)
        if h is None and any(r.active for r in readings):
            left.append(passage_id)
        if passage is None:
            continue
        should = passage.text if h is None else h.wanted
        if should != passage.text or passage_id in unfinished:
            todo.append((passage_id, passage.text, should))
    return todo, tuple(left)


def _parts(ix: Index, todo: list[tuple[str, str, str]]) -> list[list[tuple[str, str, str]]]:
    """`todo` in parts of one source and year: each part rewrites one vector file."""
    places = {passage_id: ix.conn.execute("SELECT source, year FROM passages WHERE passage_id=?",
                                          (passage_id,)).fetchone() for passage_id, _, _ in todo}
    per: dict[tuple, list] = {}
    for change in todo:
        per.setdefault(places[change[0]], []).append(change)
    return [group[i:i + _EMBED] for group in per.values() for i in range(0, len(group), _EMBED)]
