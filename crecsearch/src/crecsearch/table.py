"""The passage table: the small facts of every passage, held in memory.

A search needs, for hundreds of thousands of passages at a time, which debate each belongs to and
that debate's source, year and chamber. In the database those facts sit in the rows of `passages`,
beside each passage's text, so looking them up row by row reads much of a table of many gigabytes
from the disk. Here they are read once, from the small tables and from the indexes of `passages`
that hold no text (a passage's source and chamber are its debate's, and its year is its unit's, or
for the Globe one of its debate's own: `Index.add` writes them so), and kept as arrays by passage
rowid.

A table belongs to one state of the index: `current` reads a new one when the index's stamp (see
`Index.table`) is another than the one it was read under.
"""
from __future__ import annotations

import sqlite3
import threading
from dataclasses import dataclass
from typing import Iterable

import numpy as np

from crecsearch.model import filed_by_debate

PASSAGES = "SELECT id, debate FROM passages"   # answered from the index on (debate, ordinal): no text is read
DEBATES = "SELECT id, debate_id, chamber, source, unit FROM debates"
YEARS = "SELECT id, year FROM passages INDEXED BY passages_source_year WHERE source=?"   # no text here either
UNITS = "SELECT id, year FROM units"
GAP_SHARE = 16      # a run of failing passages this share of the index (1/16) or longer is left out of the stretches
MAX_STRETCHES = 8   # stretches a filter's passages are gathered into, at most
_READ_ROWS = 200_000
_KEPT_FILTERS = 32
_KEPT_TABLES = 2

__all__ = ["PassageTable", "Passing", "Stretch", "carry", "current", "held", "PASSAGES", "GAP_SHARE", "MAX_STRETCHES"]


@dataclass(frozen=True)
class Stretch:
    """Passage rowids `first` to `last`, which both pass; `whole`: every passage between them passes too."""
    first: int
    last: int
    whole: bool


class Passing:
    """Which passages pass a filter: `of` answers for given rowids, `count` is how many pass, and
    `stretches` are the runs of rowids they lie in, in order (long runs of failing passages left out)."""

    def __init__(self, mask: np.ndarray, stretches: list[Stretch]):
        self._mask = mask
        self.count = int(np.count_nonzero(mask))
        self.stretches = stretches

    def of(self, rowids: np.ndarray) -> np.ndarray:
        """True for each of `rowids` that passes; a rowid the table does not hold passes nothing."""
        rowids = np.asarray(rowids, dtype=np.int64)
        out = np.zeros(len(rowids), dtype=bool)
        known = (rowids >= 0) & (rowids < len(self._mask))
        out[known] = self._mask[rowids[known]]
        return out


def _pairs(cursor: sqlite3.Cursor) -> np.ndarray:
    """Every row of a query of two whole numbers, as an array of two columns."""
    parts = []
    while rows := cursor.fetchmany(_READ_ROWS):
        parts.append(np.array(rows, dtype=np.int64))
    return np.concatenate(parts) if parts else np.zeros((0, 2), dtype=np.int64)


class PassageTable:
    """`ids`: every passage rowid, ascending (a passage whose debate is gone is not counted)."""

    def __init__(self, debate_of: np.ndarray, debate_ids: np.ndarray, chamber_of: np.ndarray, chambers: list[str],
                 source_of: np.ndarray, sources: list[str], year_of: np.ndarray):
        self._debate_of = debate_of        # by passage rowid: its row in `debates`; 0 where there is no passage
        self._debate_ids = debate_ids      # by debates row: the debate's id ('' where there is no debate)
        self._chamber_of = chamber_of      # by debates row: a number for its chamber (-1: no debate)
        self._source_of = source_of
        self._year_of = year_of
        self._chambers = np.array(chambers, dtype=object)   # the chamber each number stands for
        self._sources = np.array(sources, dtype=object)
        self.ids = np.flatnonzero(debate_of).astype(np.int64)
        self._totals = np.bincount(debate_of[self.ids], minlength=len(debate_ids))
        self._passing: dict[tuple, Passing] = {}
        self._lock = threading.Lock()

    @classmethod
    def read(cls, conn: sqlite3.Connection) -> "PassageTable":
        own = not conn.in_transaction
        if own:
            conn.execute("BEGIN")  # the reads see one state of the index
        try:
            unit_years = dict(conn.execute(UNITS))
            top = conn.execute("SELECT max(id) FROM debates").fetchone()[0] or 0
            debate_ids = np.full(top + 1, "", dtype=object)
            chamber_of = np.full(top + 1, -1, dtype=np.int32)
            source_of = np.full(top + 1, -1, dtype=np.int32)
            year_of = np.zeros(top + 1, dtype=np.int32)
            chambers: dict[str, int] = {}
            sources: dict[str, int] = {}
            cursor = conn.execute(DEBATES)
            while rows := cursor.fetchmany(_READ_ROWS):
                for row, debate_id, chamber, source, unit in rows:
                    if 0 < row <= top and unit in unit_years:
                        debate_ids[row] = debate_id
                        chamber_of[row] = chambers.setdefault(chamber, len(chambers))
                        source_of[row] = sources.setdefault(source, len(sources))
                        year_of[row] = unit_years[unit]
            pairs = _pairs(conn.execute(PASSAGES))
            years = [_pairs(conn.execute(YEARS, (source,))) for source in sources if filed_by_debate(source)]
        finally:
            if own:
                conn.execute("COMMIT")
        rowids, debates = pairs[:, 0], pairs[:, 1]
        there = (rowids > 0) & (debates > 0) & (debates <= top)
        there[there] = source_of[debates[there]] >= 0
        debate_of = np.zeros(int(rowids[there].max()) + 1 if there.any() else 1, dtype=np.int32)
        debate_of[rowids[there]] = debates[there]
        for filed in years:
            filed = filed[(filed[:, 0] > 0) & (filed[:, 0] < len(debate_of))]
            year_of[debate_of[filed[:, 0]]] = filed[:, 1]
        return cls(debate_of, debate_ids, chamber_of, list(chambers), source_of, list(sources), year_of)

    def _held(self, rowids: Iterable[int]) -> tuple[np.ndarray, np.ndarray]:
        """Those of `rowids` the table holds, in the order given, and the debates row of each."""
        rowids = np.asarray(rowids if isinstance(rowids, np.ndarray) else list(rowids), dtype=np.int64)
        rowids = rowids[(rowids >= 0) & (rowids < len(self._debate_of))]
        debates = self._debate_of[rowids]
        return rowids[debates > 0], debates[debates > 0]

    def debate_rows(self, rowids: np.ndarray) -> np.ndarray:
        """A number for the debate of each passage, the same for two passages of one debate; 0 for a
        rowid the table does not hold."""
        rowids = np.asarray(rowids, dtype=np.int64)
        out = np.zeros(len(rowids), dtype=self._debate_of.dtype)
        known = (rowids >= 0) & (rowids < len(self._debate_of))
        out[known] = self._debate_of[rowids[known]]
        return out

    def facts(self, rowids: Iterable[int]) -> dict[int, tuple[str, str]]:
        """{passage rowid: (debate_id, chamber)}; unknown rowids are left out (as `Index.passage_facts`)."""
        rowids, debates = self._held(rowids)
        return dict(zip(rowids.tolist(), zip(self._debate_ids[debates].tolist(),
                                             self._chambers[self._chamber_of[debates]].tolist())))

    def meta(self, rowids: Iterable[int]) -> dict[int, tuple[str, int, str]]:
        """{passage rowid: (source, year, chamber)}; unknown rowids are left out (as `Index.passage_meta`)."""
        rowids, debates = self._held(rowids)
        return dict(zip(rowids.tolist(), zip(self._sources[self._source_of[debates]].tolist(),
                                             self._year_of[debates].tolist(),
                                             self._chambers[self._chamber_of[debates]].tolist())))

    def totals(self, rowids: Iterable[int]) -> dict[str, int]:
        """{debate_id: its number of passages}, for the debates these passages belong to."""
        _rowids, debates = self._held(rowids)
        debates = np.unique(debates)
        return dict(zip(self._debate_ids[debates].tolist(), self._totals[debates].tolist()))

    def passing(self, year_from: int | None, year_to: int | None, chambers: Iterable[str] | None,
                sources: Iterable[str] | None) -> Passing:
        """The passages a filter lets through (None: no restriction), kept for the next asker."""
        key = (year_from, year_to, None if chambers is None else frozenset(chambers),
               None if sources is None else frozenset(sources))
        with self._lock:
            got = self._passing.get(key)
            if got is None:
                ok = self._source_of >= 0
                if key[3] is not None:
                    ok &= np.isin(self._source_of, [i for i, name in enumerate(self._sources) if name in key[3]])
                if key[2] is not None:
                    ok &= np.isin(self._chamber_of, [i for i, name in enumerate(self._chambers) if name in key[2]])
                if year_from is not None:
                    ok &= self._year_of >= year_from
                if year_to is not None:
                    ok &= self._year_of <= year_to
                mask = ok[self._debate_of]
                got = Passing(mask, self._stretches(mask))
                while len(self._passing) >= _KEPT_FILTERS:
                    del self._passing[next(iter(self._passing))]
                self._passing[key] = got
            return got

    def _stretches(self, mask: np.ndarray) -> list[Stretch]:
        """From the first passing passage to the last, cut where a long run of passages fails."""
        passes = mask[self.ids]                    # by position in `ids`
        hits = np.flatnonzero(passes)
        if not len(hits):
            return []
        first, last = int(hits[0]), int(hits[-1])
        inside = passes[first:last + 1]
        change = np.flatnonzero(inside[1:] != inside[:-1])   # passing and failing runs take turns, passing first and last
        gap_first, gap_last = change[0::2] + 1 + first, change[1::2] + first
        sizes = gap_last - gap_first + 1
        long = np.flatnonzero(sizes >= max(1, len(self.ids) // GAP_SHARE))
        if len(long) > MAX_STRETCHES - 1:
            long = np.sort(long[np.argsort(-sizes[long], kind="stable")[:MAX_STRETCHES - 1]])
        starts = [first, *(int(gap_last[g]) + 1 for g in long)]
        ends = [*(int(gap_first[g]) - 1 for g in long), last]
        return [Stretch(int(self.ids[a]), int(self.ids[b]), bool(passes[a:b + 1].all())) for a, b in zip(starts, ends)]


_tables: dict[tuple, PassageTable] = {}
_reading = threading.Lock()


def current(stamp: tuple, conn: sqlite3.Connection) -> PassageTable:
    """The table read under `stamp` (whose first two entries name the database file), read now
    through `conn` if there is none; tables of the same file under an earlier stamp are dropped."""
    with _reading:  # one reader at a time: a second asker waits for the first one's table
        table = _tables.get(stamp)
        if table is None:
            table = PassageTable.read(conn)
            for old in [s for s in _tables if s[:2] == stamp[:2]]:
                del _tables[old]
            while len(_tables) >= _KEPT_TABLES:
                del _tables[next(iter(_tables))]
            _tables[stamp] = table
        return table


def held(stamp: tuple) -> PassageTable | None:
    """The table that stands for `stamp`, if one is in memory; nothing is read."""
    return _tables.get(stamp)


def carry(before: tuple, after: tuple) -> None:
    """The index went from one stamp to another without any fact of the table changing (only the
    texts of passages did): the table read under `before` now stands for `after`."""
    with _reading:
        table = _tables.pop(before, None)
        if table is not None:
            _tables[after] = table
