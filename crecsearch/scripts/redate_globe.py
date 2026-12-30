"""Read the dates of a Globe source's debates again from the kept raw files, and correct them in
the finished index. Nothing is embedded again: the passages' text and vectors stay the same.

    python crecsearch/scripts/redate_globe.py HOME SOURCE [--dry-run] [--processes 4]

SOURCE is globe-paddle (the OCR'd PDFs) or globe (Internet Archive). Each unit is parsed again
and matched passage by passage with what is stored; its debates' dates, its own date and its
citations' years are then updated in one transaction. At the end each passage is filed under its
debate's year (as scripts/refile_years.py does), which moves vectors between files. A unit whose passages don't match is left
as it is and listed (exit code 1). --dry-run only counts the changes. Running it again changes
nothing more. Refuses if an index run is going on HOME or it is away on another machine.
"""
from __future__ import annotations

import argparse
import sqlite3
import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from crecsearch import cli, indexer
from crecsearch.index import DB_NAME, Index
from crecsearch.sources import UnitRef, get


def reread(home: str, source: str, unit: str, package: str):
    """(unit date, [(debate id, date)], [(passage id, text's hash, citation)]) as read now."""
    src, ref = get(source), UnitRef(source, unit, package)
    raw = indexer._read_raw(Path(home), ref)
    parsed = src.parse(raw)
    debates = src.split(parsed, raw, indexer._read_config(Path(home)))
    return (parsed.date.isoformat(), [(d.debate_id, d.date.isoformat()) for d, _ in debates],
            [(p.passage_id, p.text, p.citation) for _, ps in debates for p in ps])


def apply(conn: sqlite3.Connection, source: str, unit: str, new, *, dry_run: bool) -> tuple[int, int, int] | None:
    """(debates, debates re-dated, citations changed), or None if the passages don't match."""
    day, debates, passages = new
    rowid = conn.execute("SELECT id FROM units WHERE source=? AND unit_id=?", (source, unit)).fetchone()[0]
    stored = {p: (t, c) for p, t, c in conn.execute(
        "SELECT passage_id, text, citation FROM passages WHERE unit=?", (rowid,))}
    had = dict(conn.execute("SELECT debate_id, date FROM debates WHERE unit=?", (rowid,)))
    if (len(stored) != len(passages) or any(stored.get(p, ("",))[0] != t for p, t, _ in passages)
            or had.keys() != {d for d, _ in debates}):
        return None
    dates = [(d, i) for i, d in debates if had[i] != d]
    cites = [(c, p) for p, _, c in passages if stored[p][1] != c]
    if not dry_run:
        conn.execute("BEGIN IMMEDIATE")
        try:
            conn.execute("UPDATE units SET date=? WHERE id=?", (day, rowid))
            conn.executemany("UPDATE debates SET date=? WHERE debate_id=?", dates)
            conn.executemany("UPDATE passages SET citation=? WHERE passage_id=?", cites)
            conn.execute("COMMIT")
        except BaseException:
            conn.execute("ROLLBACK")
            raise
    return len(debates), len(dates), len(cites)


def _progress(items, total: int):
    if sys.stderr.isatty():
        try:
            from tqdm import tqdm
            return tqdm(items, total=total, unit="unit", desc="Dates")
        except ImportError:
            pass

    def lines():
        for n, x in enumerate(items, 1):
            if n % 10 == 0 or n == total:
                print(f"{n} of {total} units", file=sys.stderr, flush=True)
            yield x
    return lines()


def redate(home: Path, source: str, *, dry_run: bool = False, processes: int = 4) -> dict:
    home = Path(home).expanduser()
    if not (home / DB_NAME).is_file():
        raise SystemExit(f"redate_globe: no index in {home}")
    if cli._moved_note(home) is not None:
        raise SystemExit(f"redate_globe: {home} is marked as being away on another machine")
    if cli._running_pid(home) is not None:
        raise SystemExit(f"redate_globe: an index run is going on {home}")
    out = {"units": 0, "debates": 0, "redated": 0, "citations": 0, "refiled": 0, "unmatched": []}
    with Index(home, readonly=True) if dry_run else Index(home) as ix:
        units = ix.conn.execute("SELECT unit_id, package_id FROM units WHERE source=? ORDER BY unit_id",
                                (source,)).fetchall()
        if not units:
            raise SystemExit(f"redate_globe: {home} holds nothing from {source}")
        with ProcessPoolExecutor(processes) as pool:
            n = len(units)
            news = pool.map(reread, [str(home)] * n, [source] * n, *zip(*units))
            for (unit, _), new in _progress(zip(units, news), n):
                got = apply(ix.conn, source, unit, new, dry_run=dry_run)
                out["units"] += 1
                if got is None:
                    out["unmatched"].append(unit)
                    continue
                for key, k in zip(("debates", "redated", "citations"), got):
                    out[key] += k
        if not dry_run:
            out["refiled"] = ix.refile_years(source)
    return out


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("home", type=Path)
    p.add_argument("source", choices=("globe-paddle", "globe-dots", "globe-pdftext", "globe"))
    p.add_argument("--dry-run", action="store_true", help="count the changes, change nothing")
    p.add_argument("--processes", type=int, default=4)
    args = p.parse_args(argv)
    r = redate(args.home, args.source, dry_run=args.dry_run, processes=args.processes)
    print(f"{r['units']} units: {r['redated']:,} of {r['debates']:,} debates "
          f"{'would get' if args.dry_run else 'got'} another date, {r['citations']:,} citations another year.")
    if r["refiled"]:
        print(f"{r['refiled']:,} passages are now filed under another year.")
    for unit in r["unmatched"]:
        print(f"left as it was (its passages are cut differently now): {unit}")
    return 1 if r["unmatched"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
