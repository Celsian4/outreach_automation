"""The index's units as a tree (source > year > volume and part > day > unit), and lookups.

Reads `progress.db` (every unit listed, its stage and last error) and `record.db` (the indexed
units' dates, chambers, titles and passages), both opened read-only, so a running index build is
never disturbed. A unit known only to the progress file (failed, not yet embedded) gets its date
and title from its kept raw summary when its part is opened.
"""
from __future__ import annotations

import gzip
import json
import random
import re
import sqlite3
from datetime import date
from pathlib import Path

from crecsearch.index import DB_NAME, _DEBATE_COLS, _PASSAGE_COLS, _debate, _passage
from crecsearch.indexer import PROGRESS_NAME, raw_paths
from crecsearch.model import Debate, Passage
from crecsearch.sources import RawUnit, UnitRef

__all__ = ["Catalog", "package_label"]

_CRECB = re.compile(r"^GPO-CRECB-(\d{4})-pt([0-9A-Za-z]+)(?:-v(\d+))?$")
_STATUTE = re.compile(r"^STATUTE-(\d+)$")
_DAILY = re.compile(r"^CREC-(\d{4}-\d{2}-\d{2})$")
_CITATION = re.compile(r"^\s*(\d+)\s+Cong\.?\s*Rec\.?\s+([A-Z]?\d+)", re.IGNORECASE)
_ISO = re.compile(r"^\s*(\d{4}-\d{2}-\d{2})\s*$")
_MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august",
           "september", "october", "november", "december")
_DATE = re.compile(r"\b(" + "|".join(_MONTHS) + r")\s+(\d{1,2}),\s*(\d{4})\b", re.IGNORECASE)
GLOBE = "globe"
_CHAMBER_WORDS = {"senate": "senate", "house": "house", "extensions": "extensions"}


def package_label(package_id: str, volume: int | None = None) -> str:
    """`Volume 79, Part 4` for a bound part, `Volume 36` for a Statutes volume, the date for a
    daily issue, else the id."""
    m = _CRECB.match(package_id)
    if m:
        vol = m.group(3) or (str(volume) if volume else None)
        return f"Volume {vol}, Part {m.group(2)}" if vol else f"Part {m.group(2)}"
    m = _STATUTE.match(package_id)
    if m:
        return f"Volume {m.group(1)}"
    m = _DAILY.match(package_id)
    if m:
        return f"Daily issue {m.group(1)}"
    return package_id


def _sort_key(package_id: str):
    m = _CRECB.match(package_id)
    if m:
        part = m.group(2)
        return (int(m.group(3) or 0), int(part) if part.isdigit() else 0, part)
    return (0, 0, package_id)


def _ro(path: Path) -> sqlite3.Connection | None:
    if not path.is_file():
        return None
    return sqlite3.connect(path.absolute().as_uri() + "?mode=ro", uri=True,
                           check_same_thread=False, timeout=30)


class Catalog:
    def __init__(self, home: Path):
        self.home = Path(home).expanduser()
        self.record = _ro(self.home / DB_NAME)
        self.progress = _ro(self.home / PROGRESS_NAME)
        if self.record is None and self.progress is None:
            raise FileNotFoundError(f"no index at {self.home} (no {DB_NAME} or {PROGRESS_NAME})")

    def close(self) -> None:
        for c in (self.record, self.progress):
            if c is not None:
                c.close()

    # ---- the tree ----------------------------------------------------------------------------
    def _counts(self, where: str, params: tuple, group: str) -> dict:
        """{group value: {units, indexed, failed}} from the progress file (else the index)."""
        out: dict = {}
        if self.progress is not None:
            for key, stage, n in self.progress.execute(
                    f"SELECT {group}, stage, count(*) FROM units WHERE {where} GROUP BY {group}, stage",
                    params):
                c = out.setdefault(key, {"units": 0, "indexed": 0, "failed": 0})
                c["units"] += n
                if stage in ("indexed", "failed"):
                    c[stage] += n
        elif self.record is not None:
            for key, n in self.record.execute(
                    f"SELECT {group}, count(*) FROM units WHERE {where} GROUP BY {group}", params):
                out[key] = {"units": n, "indexed": n, "failed": 0}
        return out

    def sources(self) -> list[dict]:
        return [{"source": k, **v} for k, v in sorted(self._counts("1", (), "source").items())]

    def years(self, source: str) -> list[dict]:
        return [{"year": k, **v} for k, v in sorted(self._counts("source=?", (source,), "year").items())]

    def packages(self, source: str, year: int) -> list[dict]:
        counts = self._counts("source=? AND year=?", (source, year), "package_id")
        volumes: dict[str, tuple[int, str, int]] = {}
        if self.record is not None:
            volumes = {k: (v, t, n) for k, v, t, n in self.record.execute(
                "SELECT package_id, max(volume), max(title), count(*) FROM units "
                "WHERE source=? AND year=? GROUP BY package_id", (source, year))}

        def label(k: str) -> str:
            vol, title, n = volumes.get(k, (None, None, 0))
            found = package_label(k, vol)
            if found == k and n == 1 and title:  # an item that is its own unit (the Globe)
                return " ".join(str(title).split())
            return found
        return [{"package_id": k, "label": label(k), **counts[k]}
                for k in sorted(counts, key=_sort_key)]

    def units(self, source: str, package_id: str) -> list[dict]:
        """The part's units, by date then chamber: unit_id, date, chamber, title, stage, error,
        passages."""
        rows: dict[str, dict] = {}
        if self.record is not None:
            for unit_id, day, chamber, title, n, first, last in self.record.execute(
                    "SELECT u.unit_id, u.date, u.chamber, u.title, "
                    "(SELECT count(*) FROM passages p WHERE p.unit = u.id), "
                    "(SELECT min(d.date) FROM debates d WHERE d.unit = u.id), "
                    "(SELECT max(d.date) FROM debates d WHERE d.unit = u.id) "
                    "FROM units u WHERE u.source=? AND u.package_id=?", (source, package_id)):
                rows[unit_id] = {"unit_id": unit_id, "date": day, "chamber": chamber,
                                 "title": title, "stage": "indexed", "error": None, "passages": n,
                                 "dates": [first or day, last or day]}
        if self.progress is not None:
            for unit_id, stage, error in self.progress.execute(
                    "SELECT unit_id, stage, last_error FROM units WHERE source=? AND package_id=?",
                    (source, package_id)):
                row = rows.get(unit_id)
                if row is None:
                    row = rows[unit_id] = {"unit_id": unit_id, "passages": 0,
                                           **self._from_raw(source, package_id, unit_id)}
                row["stage"], row["error"] = stage, error
        for row in rows.values():
            issue = self._issue_date(source, package_id, row["unit_id"]) if source == GLOBE else None
            if issue:  # an issue's own date; its pages are dated by the sittings they report
                row["date"] = issue
            row.setdefault("dates", [row["date"], row["date"]])
        return sorted(rows.values(), key=lambda r: (r["date"] or "9999", r["chamber"] or "",
                                                    r["unit_id"]))

    def _issue_date(self, source: str, package_id: str, unit_id: str) -> str | None:
        """A Globe item's own date (Internet Archive's `date`), from its kept raw summary."""
        try:
            js, _ = raw_paths(self.home, UnitRef(source, package_id, unit_id))
            value = str(json.loads(gzip.decompress(js.read_bytes())).get("date") or "")
        except (OSError, ValueError):
            return None
        return value[:10] if re.match(r"\d{4}-\d\d-\d\d", value) else None

    def _from_raw(self, source: str, package_id: str, unit_id: str) -> dict:
        """date, chamber, title from a unit's kept raw summary (none known if it isn't kept)."""
        out = {"date": None, "chamber": None, "title": unit_id, "raw": False}
        try:
            js, _ = raw_paths(self.home, UnitRef(source, package_id, unit_id))
            s = json.loads(gzip.decompress(js.read_bytes()))
        except (OSError, ValueError):
            return out
        title = " ".join(str(s.get("title") or unit_id).split())
        out.update(title=title, raw=True)
        if re.match(r"\d{4}-\d\d-\d\d", str(s.get("date") or "")):  # a Globe item's date
            out["date"] = str(s["date"])[:10]
            return out
        m = _DATE.search(title)
        if m:
            try:
                out["date"] = date(int(m.group(3)), _MONTHS.index(m.group(1).lower()) + 1,
                                   int(m.group(2))).isoformat()
            except ValueError:
                pass
        if ":" in title:
            first = title.split(":", 1)[0].strip().lower().split()
            out["chamber"] = next((_CHAMBER_WORDS[w] for w in first if w in _CHAMBER_WORDS), None)
        return out

    # ---- one unit ----------------------------------------------------------------------------
    def locate(self, source: str, unit_id: str) -> dict | None:
        """{package_id, stage, error} of a unit, None if unknown."""
        out = None
        if self.record is not None:
            row = self.record.execute("SELECT package_id FROM units WHERE source=? AND unit_id=?",
                                      (source, unit_id)).fetchone()
            if row:
                out = {"package_id": row[0], "stage": "indexed", "error": None}
        if self.progress is not None:
            row = self.progress.execute(
                "SELECT package_id, stage, last_error FROM units WHERE source=? AND unit_id=?",
                (source, unit_id)).fetchone()
            if row:
                out = {"package_id": row[0], "stage": row[1], "error": row[2]}
        return out

    def raw(self, source: str, package_id: str, unit_id: str) -> RawUnit | None:
        ref = UnitRef(source, package_id, unit_id)
        try:
            js, body = raw_paths(self.home, ref)
            return RawUnit(ref, json.loads(gzip.decompress(js.read_bytes())),
                           gzip.decompress(body.read_bytes()))
        except (OSError, ValueError):
            return None

    def stored(self, source: str, unit_id: str) -> list[tuple[Debate, list[Passage]]] | None:
        """The unit's debates and passages in the index, None if it isn't indexed."""
        if self.record is None:
            return None
        row = self.record.execute("SELECT id FROM units WHERE source=? AND unit_id=?",
                                  (source, unit_id)).fetchone()
        if row is None:
            return None
        out = []
        for drow in self.record.execute(
                f"SELECT id, {_DEBATE_COLS} FROM debates WHERE unit=? ORDER BY ordinal", (row[0],)):
            ps = [_passage(r) for r in self.record.execute(
                f"SELECT {_PASSAGE_COLS} FROM passages WHERE debate=? ORDER BY ordinal", (drow[0],))]
            out.append((_debate(drow[1:]), ps))
        return out

    # ---- finding -----------------------------------------------------------------------------
    def find(self, query: str) -> list[dict]:
        """Units matching a passage or debate id, a unit id, a citation (`79 Cong. Rec. 3980`)
        or a date (`1935-03-19`): [{source, unit_id, package_id, title, date, chamber}]."""
        q = query.strip()
        if not q or self.record is None and self.progress is None:
            return []
        cols = "u.source, u.unit_id, u.package_id, u.title, u.date, u.chamber"
        hits: list[tuple] = []
        if self.record is not None:
            hits += self.record.execute(
                f"SELECT {cols} FROM passages p JOIN units u ON u.id = p.unit WHERE p.passage_id=?",
                (q,)).fetchall()
            hits += self.record.execute(
                f"SELECT {cols} FROM debates d JOIN units u ON u.id = d.unit WHERE d.debate_id=?",
                (q,)).fetchall()
            hits += self.record.execute(f"SELECT {cols} FROM units u WHERE u.unit_id=?", (q,)).fetchall()
            m = _ISO.match(q)
            if m:
                hits += self.record.execute(f"SELECT {cols} FROM units u WHERE u.date=? "
                                            "ORDER BY u.source, u.chamber", (m.group(1),)).fetchall()
            m = _CITATION.match(q)
            if m:
                page = m.group(2)
                rows = self.record.execute(
                    f"SELECT {cols}, u.page_first, u.page_last FROM units u WHERE u.volume=? "
                    "AND u.page_first IS NOT NULL", (int(m.group(1)),)).fetchall()
                hits += [r[:6] for r in rows if _within(page, r[6], r[7])]
        out = [dict(zip(("source", "unit_id", "package_id", "title", "date", "chamber"), h)) for h in hits]
        if not out and self.progress is not None:
            for source, unit_id, package_id in self.progress.execute(
                    "SELECT source, unit_id, package_id FROM units WHERE unit_id=?", (q,)):
                out.append({"source": source, "unit_id": unit_id, "package_id": package_id,
                            **{k: v for k, v in self._from_raw(source, package_id, unit_id).items()
                               if k != "raw"}})
        seen, unique = set(), []
        for h in out:
            if (h["source"], h["unit_id"]) not in seen:
                seen.add((h["source"], h["unit_id"]))
                unique.append(h)
        return unique

    def random(self, stage: str | None = None, source: str | None = None,
               rng: random.Random | None = None) -> dict | None:
        """A random unit ({source, unit_id, package_id}) at `stage` (any if None)."""
        rng = rng or random.Random()
        conn = self.progress or self.record
        where, params = [], []
        if stage and self.progress is not None:
            where.append("stage=?")
            params.append(stage)
        if source:
            where.append("source=?")
            params.append(source)
        sql = " WHERE " + " AND ".join(where) if where else ""
        n = conn.execute(f"SELECT count(*) FROM units{sql}", params).fetchone()[0]
        if not n:
            return None
        row = conn.execute(f"SELECT source, unit_id, package_id FROM units{sql} LIMIT 1 OFFSET ?",
                           (*params, rng.randrange(n))).fetchone()
        return {"source": row[0], "unit_id": row[1], "package_id": row[2]}


def _within(page: str, first: str | None, last: str | None) -> bool:
    def num(x):
        m = re.match(r"^([A-Z]?)(\d+)$", x or "")
        return (m.group(1), int(m.group(2))) if m else None

    p, a, b = num(page), num(first), num(last)
    return bool(p and a and b and p[0] == a[0] == b[0] and a[1] <= p[1] <= b[1])
