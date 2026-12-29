"""Corrections of text that was misread from a scan.

`Store` is the record of them, in a file of its own outside the index folder: who changed which
passage when, from what text to what text, and who undid it. The record is the truth. The index
is brought in line with it by `bring_in_line`: after a save, when the site starts, and after the
index was rebuilt or replaced.

A stored passage is only written over when it holds a text its own history knows: the one a
correction was made from, or another step of it. After a rebuild that read or cut the passage
differently it holds something else, and is left alone.

Neighbouring passages of a debate share a paragraph (index setting `overlap_paragraphs`), so a
correction inside the shared part changes the neighbour too, as part of the same correction.
"""
from __future__ import annotations

import hashlib
import logging
import os
import re
import sqlite3
import threading
from contextlib import closing
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Callable, Iterable, Sequence

import numpy as np

from crecsearch.embed import quantize
from crecsearch.index import Index, IndexBusy, IndexMissing
from crecsearch.model import Passage
from crecsearch.passages import clean_text

__all__ = ["MAX_TEXT", "CannotUndo", "Correction", "Effective", "NotScanned", "NothingToSave", "Outcome", "Refused",
           "Saved", "Stale", "Store", "TooLong", "bring_in_line", "carry_edit", "correct", "fingerprint", "tidy"]

MAX_TEXT = 60_000       # characters in one corrected passage (a passage is about 300 words)
SHARED_WORDS = 3        # fewer words in common at the edge of two passages is chance, not a shared paragraph
BUSY = "An index run or a copy of the index is going on. The correction is saved and will be added when it ends."
NO_WRITE = "The index can't be changed right now. The correction is saved and will be added later."
NO_INDEX = "The index isn't here right now. The correction is saved and will be added later."
NO_MODEL = "The search model isn't available. The correction is saved and will be added later."
_CHUNK = 500
_EMBED = 64             # passages embedded and written at a time
_TOKEN = re.compile(r"\s+|[^\W_]+|.", re.S)
_applying = threading.Lock()
log = logging.getLogger(__name__)

_SCHEMA = """
CREATE TABLE IF NOT EXISTS corrections(
    id INTEGER PRIMARY KEY AUTOINCREMENT, at REAL NOT NULL, who TEXT NOT NULL,
    passage_id TEXT NOT NULL, source TEXT NOT NULL, citation TEXT NOT NULL,
    undone_at REAL, undone_by TEXT);
CREATE TABLE IF NOT EXISTS changes(
    correction INTEGER NOT NULL REFERENCES corrections(id), passage_id TEXT NOT NULL,
    before TEXT NOT NULL, after TEXT NOT NULL, PRIMARY KEY(correction, passage_id));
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


@dataclass(frozen=True)
class Effective:
    """What a passage says once its corrections count: `who` and `at` name the latest one, None
    without one; `waiting`: the index doesn't hold this text yet; `original`: as the scan was read."""
    text: str
    who: str | None = None
    at: float | None = None
    waiting: bool = False
    original: str | None = None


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
    wanted: str                   # what the passage should say
    known: frozenset[str]         # every text it has had
    active: bool                  # a correction still counts
    who: str
    at: float
    original: str                 # what the first correction was made from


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


def _moved(old: str, new: str, at: int, *, shared_after: bool) -> int | None:
    """Where character `at` of `old` is in `new`; None when an edit runs across it. Words added
    exactly there belong to the shared side, unless they are a paragraph of their own."""
    kept_before = new.startswith(old[:at])
    kept_after = len(new) >= len(old) - at and new.endswith(old[at:])
    if kept_before and kept_after and len(new) >= len(old):     # nothing changed but words added right here
        end = len(new) - (len(old) - at)
        return at if shared_after != ("\n\n" in new[at:end]) else end
    if kept_before:
        return at
    if kept_after:
        return len(new) - (len(old) - at)
    a, b = _TOKEN.findall(old), _TOKEN.findall(new)             # changes on both sides: line up the words
    starts_a, starts_b = [0], [0]
    for tokens, starts in ((a, starts_a), (b, starts_b)):
        for token in tokens:
            starts.append(starts[-1] + len(token))
    if at not in starts_a:
        return None
    pos = starts_a.index(at)
    spots: list[int] = []
    for tag, i1, i2, j1, j2 in SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if tag == "equal" and i1 <= pos <= i2:
            spots.append(j1 + pos - i1)
        elif i1 < pos < i2:
            return None
        elif tag != "equal" and pos in (i1, i2):
            spots += [j1] * (pos == i1) + [j2] * (pos == i2)
    return starts_b[min(spots) if shared_after else max(spots)] if spots else None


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

    def _histories(self, conn: sqlite3.Connection, ids: Iterable[str] | None = None) -> dict[str, _History]:
        """What each of these passages (None: every one ever corrected) should say, and has said."""
        sql = ("SELECT h.passage_id, h.before, h.after, c.who, c.at, c.undone_at FROM changes h "
               "JOIN corrections c ON c.id = h.correction{} ORDER BY h.passage_id, c.id")
        rows: list[sqlite3.Row] = []
        if ids is None:
            rows = conn.execute(sql.format("")).fetchall()
        else:
            ids = list(dict.fromkeys(ids))
            for start in range(0, len(ids), _CHUNK):
                chunk = ids[start:start + _CHUNK]
                rows += conn.execute(sql.format(f" WHERE h.passage_id IN ({','.join('?' * len(chunk))})"), chunk)
        per: dict[str, list[sqlite3.Row]] = {}
        for row in rows:
            per.setdefault(row["passage_id"], []).append(row)
        out = {}
        for passage_id, steps in per.items():
            last = max((i for i, s in enumerate(steps) if s["undone_at"] is None), default=-1)
            # undone since the last one that counts: back to what the first of those was made from
            wanted = steps[last + 1]["before"] if last + 1 < len(steps) else steps[last]["after"]
            named = steps[last]
            out[passage_id] = _History(wanted, frozenset(t for s in steps for t in (s["before"], s["after"])),
                                       last >= 0, named["who"], named["at"], steps[0]["before"])
        return out

    def histories(self, ids: Iterable[str] | None = None) -> dict[str, _History]:
        if not self.path.exists():
            return {}
        with closing(self._connect()) as conn:
            return self._histories(conn, ids)

    @staticmethod
    def _effective(passage: Passage, h: _History | None) -> Effective:
        if h is None or passage.text not in h.known:
            return Effective(passage.text)
        return Effective(h.wanted, h.who if h.active else None, h.at if h.active else None, h.wanted != passage.text,
                         h.original)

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
                old = self._effective(passage, found.get(passage.passage_id)).text
                if fingerprint(old) != base:
                    raise Stale("This text was changed while you were editing. Copy your version, close the page "
                                "and open it again to see the new text.")
                if text == tidy(old):
                    raise NothingToSave("Nothing was changed.")
                changes = [(passage.passage_id, old, text)]
                for side, other in neighbours:
                    was = self._effective(other, found.get(other.passage_id)).text
                    now = carry_edit(old, text, was, side)
                    if now is not None:
                        changes.append((other.passage_id, was, now))
                number = conn.execute("INSERT INTO corrections(at, who, passage_id, source, citation) VALUES (?,?,?,?,?)",
                                      (at, who, passage.passage_id, passage.source, passage.citation)).lastrowid
                conn.executemany("INSERT INTO changes(correction, passage_id, before, after) VALUES (?,?,?,?)",
                                 [(number, *change) for change in changes])
                conn.execute("COMMIT")
            except BaseException:
                conn.execute("ROLLBACK")
                raise
        return Saved(number, tuple(change[0] for change in changes))

    _LATER = ("EXISTS (SELECT 1 FROM changes mine JOIN changes h ON h.passage_id = mine.passage_id "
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
                f"SELECT c.*, h.before, h.after, (SELECT count(*) FROM changes WHERE correction = c.id) AS passages, "
                f"c.undone_at IS NULL AND NOT {self._LATER} AS can_undo FROM corrections c "
                "JOIN changes h ON h.correction = c.id AND h.passage_id = c.passage_id "
                "ORDER BY c.id DESC LIMIT ? OFFSET ?", (limit, offset)).fetchall()
        return [Correction(**{**dict(row), "can_undo": bool(row["can_undo"])}) for row in rows]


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


# ---- the index ------------------------------------------------------------------------------

def bring_in_line(store: Store, home: Path, embedder: Callable[[Index], object]) -> Outcome:
    """Write every correction (and every undoing of one) the index doesn't have yet into it.
    `embedder(index)` gives the model, and is asked only when there is something to write."""
    from crecsearch import cli      # cli imports most of the package

    wanted = store.histories()
    if not wanted:
        return Outcome(True)
    home, changed = Path(home), 0
    with _applying:
        try:
            with Index(home, readonly=True) as ix:
                todo, left = _differences(ix, wanted)
                if not todo:
                    return Outcome(True, 0, left)
                model = None
                try:
                    model = embedder(ix)
                    batches = [(part, quantize(np.asarray(model.documents([new for _, _, new in part]))))
                               for part in _parts(ix, todo)]
                except (sqlite3.Error, OSError):
                    raise
                except Exception:
                    log.exception("corrections: the texts could not be embedded")
                    return Outcome(False, 0, left, NO_MODEL)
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
        except IndexMissing:
            return Outcome(False, changed, reason=NO_INDEX)
        except (sqlite3.Error, OSError, ValueError, RuntimeError):      # the last two: vectors that don't fit it
            log.exception("corrections: the index could not be changed")
            return Outcome(False, changed, reason=NO_WRITE)


def _differences(ix: Index, wanted: dict[str, _History]) -> tuple[list[tuple[str, str, str]], tuple[str, ...]]:
    """([(passage id, text now, text wanted)], the corrected passages to leave as they are)."""
    todo, left = [], []
    for passage_id, h in wanted.items():
        passage = ix.passage(passage_id)
        if passage is None or passage.text not in h.known:
            if h.active:
                left.append(passage_id)
        elif passage.text != h.wanted:
            todo.append((passage_id, passage.text, h.wanted))
    return todo, tuple(left)


def _parts(ix: Index, todo: list[tuple[str, str, str]]) -> list[list[tuple[str, str, str]]]:
    """`todo` in parts of one source and year: each part rewrites one vector file."""
    places = {passage_id: ix.conn.execute("SELECT source, year FROM passages WHERE passage_id=?",
                                          (passage_id,)).fetchone() for passage_id, _, _ in todo}
    per: dict[tuple, list] = {}
    for change in todo:
        per.setdefault(places[change[0]], []).append(change)
    return [group[i:i + _EMBED] for group in per.values() for i in range(0, len(group), _EMBED)]
