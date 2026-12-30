"""Looking through the index without a search: a source's days, a day's debates, a year's laws.

Everything is read from an open `Index`, by source and by the year passages are filed under (see
`crecsearch.model.filed_year`). Text is read only for the items a page lists.
"""
from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass
from datetime import date, timedelta
from typing import Iterable, Sequence

from crecsearch.index import Index
from crecsearch.model import Debate, Unit, filed_by_debate, filed_year

__all__ = ["Item", "Law", "PAPERS", "around", "day_items", "days", "law_items", "laws", "paper_items", "year_of"]

PAPERS = ("index", "unnumbered")  # an imported Globe PDF's pages outside the debates: their date says little
_START = 400                      # characters of an item's text read to show how it begins
_CHUNK = 500
_DIGITS = re.compile(r"(\d+)")


@dataclass(frozen=True)
class Item:
    """A debate (or a part of a law) as a list shows it."""
    debate_id: str
    heading: str
    chamber: str
    citation: str   # its first passage's
    begins: str     # how its text begins
    passages: int
    row: int


@dataclass(frozen=True)
class Law:
    title: str
    kind: str
    date: date
    parts: int      # a long law is split into parts, each a "debate" of its own
    unit_id: str
    row: int        # its row in `units`


def _natural(text: str) -> tuple:
    """Printed order for ids that differ by numbers: ...-pt4-v79-9 before ...-pt4-v79-10."""
    return tuple((0, int(part), "") if part.isdigit() else (1, 0, part) for part in _DIGITS.split(text) if part)


def _in_year(source: str, year: int) -> tuple[str, tuple]:
    """The debates of `source` filed under `year`, as a condition on units u and debates d."""
    if filed_by_debate(source):
        return "u.source=? AND d.date>=? AND d.date<?", (source, f"{year:04d}-01-01", f"{year + 1:04d}-01-01")
    return "u.source=? AND u.year=?", (source, year)


def year_of(debate: Debate, unit: Unit) -> int:
    return filed_year(debate.source, unit.year, debate.date)


def days(ix: Index, source: str, year: int) -> tuple[dict[date, Counter], int]:
    """({day: {chamber: debates}}, how many index and unnumbered runs of pages) filed under `year`."""
    where, params = _in_year(source, year)
    found: dict[date, Counter] = {}
    papers = 0
    for day, chamber, n in ix.conn.execute(
            f"SELECT d.date, d.chamber, count(*) FROM units u JOIN debates d ON d.unit=u.id WHERE {where} "
            "GROUP BY d.date, d.chamber ORDER BY d.date", params):
        if chamber in PAPERS:
            papers += n
        else:
            found.setdefault(date.fromisoformat(day), Counter())[chamber] += n
    return found, papers


def _ordered(ix: Index, where: str, params: Sequence) -> list[tuple]:
    """(row, debate_id, heading, chamber) in printed order."""
    rows = ix.conn.execute("SELECT d.id, d.debate_id, d.heading, d.chamber, u.unit_id, d.ordinal "
                           f"FROM units u JOIN debates d ON d.unit=u.id WHERE {where}", tuple(params)).fetchall()
    # a session's Appendix is a unit of its own, bound behind the debates
    rows.sort(key=lambda r: ("appendix" in r[4], _natural(r[4]), r[5]))
    return [r[:4] for r in rows]


def _items(ix: Index, rows: Iterable[tuple]) -> list[Item]:
    out = []
    for row, debate_id, heading, chamber in rows:
        first = ix.conn.execute(f"SELECT citation, substr(text, 1, {_START}) FROM passages WHERE debate=? "
                                "ORDER BY ordinal LIMIT 1", (row,)).fetchone()
        if first is None:
            continue
        count = ix.conn.execute("SELECT count(*) FROM passages WHERE debate=?", (row,)).fetchone()[0]
        out.append(Item(debate_id, heading, chamber, first[0], first[1], count, row))
    return out


def _day_rows(ix: Index, source: str, year: int, day: date) -> list[tuple]:
    where, params = _in_year(source, year)
    return _ordered(ix, f"{where} AND d.date=? AND d.chamber NOT IN (?, ?)", (*params, day.isoformat(), *PAPERS))


def _paper_rows(ix: Index, source: str, year: int) -> list[tuple]:
    where, params = _in_year(source, year)
    return _ordered(ix, f"{where} AND d.chamber IN (?, ?)", (*params, *PAPERS))


def day_items(ix: Index, source: str, year: int, day: date) -> list[Item]:
    """The debates of one day, in printed order (one chamber after the other, as the volumes have them)."""
    return _items(ix, _day_rows(ix, source, year, day))


def paper_items(ix: Index, source: str, year: int) -> list[Item]:
    """The index and unnumbered pages filed under `year`."""
    return _items(ix, _paper_rows(ix, source, year))


def laws(ix: Index, source: str, year: int) -> list[Law]:
    """A year's laws in printed order."""
    where, params = _in_year(source, year)
    rows = ix.conn.execute(
        "SELECT u.id, u.unit_id, u.volume, u.title, u.chamber, u.date, count(*) FROM units u "
        f"JOIN debates d ON d.unit=u.id WHERE {where} GROUP BY u.id", params).fetchall()
    rows.sort(key=lambda r: (r[2], _natural(r[1])))
    return [Law(title=r[3], kind=r[4], date=date.fromisoformat(r[5]), parts=r[6], unit_id=r[1], row=r[0]) for r in rows]


def law_items(ix: Index, listed: Sequence[Law]) -> list[tuple[Item | None, list[tuple[str, str]]]]:
    """For each law, its first part and every part's (debate_id, heading), in order (most laws have one part)."""
    parts: dict[int, list[tuple]] = {}
    ids = [law.row for law in listed]
    for start in range(0, len(ids), _CHUNK):
        chunk = ids[start:start + _CHUNK]
        for unit, *row in ix.conn.execute(
                "SELECT unit, id, debate_id, heading, chamber FROM debates "
                f"WHERE unit IN ({','.join('?' * len(chunk))}) ORDER BY unit, ordinal", chunk):
            parts.setdefault(unit, []).append(tuple(row))
    return [(next(iter(_items(ix, parts.get(i, [])[:1])), None), [(r[1], r[2]) for r in parts.get(i, [])]) for i in ids]


def around(ix: Index, debate: Debate, unit: Unit, *, by_day: bool) -> tuple[tuple[str, str] | None, tuple[str, str] | None]:
    """((debate_id, heading) before, the same after) `debate`: among its day's debates (`by_day`), or,
    for a law, its own other parts and then the laws of its year. None at an end."""
    year = year_of(debate, unit)
    if not by_day:
        rows = [(r[0], r[1], r[2], r[3]) for r in sorted(
            ix.conn.execute("SELECT d.id, d.debate_id, d.heading, d.chamber, u.volume, u.unit_id, d.ordinal "
                            "FROM units u JOIN debates d ON d.unit=u.id WHERE u.source=? AND u.year=?",
                            (debate.source, year)), key=lambda r: (r[4], _natural(r[5]), r[6]))]
    elif debate.chamber in PAPERS:
        rows = _paper_rows(ix, debate.source, year)
    else:
        rows = _day_rows(ix, debate.source, year, debate.date)
    at = next((n for n, r in enumerate(rows) if r[1] == debate.debate_id), None)
    if at is None:
        return None, None
    before = rows[at - 1] if at > 0 else None
    after = rows[at + 1] if at + 1 < len(rows) else None
    return (before[1], before[2]) if before else None, (after[1], after[2]) if after else None


def weeks(year: int, month: int) -> list[list[date | None]]:
    """A month as rows of seven, Sunday first, with None for the blanks around it."""
    first = date(year, month, 1)
    cells: list[date | None] = [None] * ((first.weekday() + 1) % 7)
    day = first
    while day.month == month:
        cells.append(day)
        day += timedelta(days=1)
    cells += [None] * (-len(cells) % 7)
    return [cells[i:i + 7] for i in range(0, len(cells), 7)]
