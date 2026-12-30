"""File the Globe's passages under the year of their own debate, in a finished index.

    python crecsearch/scripts/refile_years.py HOME [SOURCE ...] [--dry-run]

An index built before this was fixed has each Globe passage under the year its volume or session
began, so a search from 1862 to 1862 misses the debates of 1862 in the session that opened in
December 1861. This moves the passages and their vectors to the right year (by the debate's date);
no text is read again and nothing is embedded. SOURCE: globe, globe-paddle, ... (default: every
Globe source in the index). --dry-run only counts. Stopped half-way, run it again. Refuses if an
index run is going on HOME or it is away on another machine.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from crecsearch import cli
from crecsearch.index import DB_NAME, Index
from crecsearch.model import filed_by_debate


def _refuse(msg: str) -> None:
    raise SystemExit(f"refile_years: {msg}")


def _count(ix: Index, source: str) -> tuple[int, int]:
    """(passages, vectors) of a source."""
    n = ix.conn.execute("SELECT count(*) FROM passages WHERE source=?", (source,)).fetchone()[0]
    return n, sum(len(ids) for _, ids in ix.vectors([source]))


def refile(ix: Index, source: str) -> tuple[int, int]:
    """(passages moved, passages in all); shows its progress."""
    total, vectors = _count(ix, source)
    n, bar, done = ix.misfiled(source), None, 0
    if n and sys.stderr.isatty():
        try:
            from tqdm import tqdm
            bar = tqdm(total=n, unit="passage", desc=source, unit_scale=True)
        except ImportError:
            pass

    def step(k: int) -> None:
        nonlocal done
        done += k
        if bar:
            bar.update(k)
        else:
            print(f"{source}: {done:,} of {n:,} moved", file=sys.stderr, flush=True)
    moved = ix.refile_years(source, step)
    if bar:
        bar.close()
    left, now = ix.misfiled(source), _count(ix, source)
    if left or now[0] != total or now[1] < vectors:
        _refuse(f"{source}: {left:,} passages still under another year; {now[0]:,} passages and {now[1]:,} "
                f"vectors, before {total:,} and {vectors:,}")
    return moved, total


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("home", type=Path)
    p.add_argument("source", nargs="*", help="Globe sources (default: all in the index)")
    p.add_argument("--dry-run", action="store_true", help="only count what would move")
    a = p.parse_args(argv)
    home = a.home.expanduser()
    if not (home / DB_NAME).is_file():
        _refuse(f"no index in {home}")
    if cli._moved_note(home) is not None:
        _refuse(f"{home} is marked as being away on another machine ({home / 'MOVED'})")

    def sources(ix: Index) -> list[str]:
        there = [r[0] for r in ix.conn.execute("SELECT DISTINCT source FROM passages ORDER BY source")]
        for name in a.source:
            if not filed_by_debate(name):
                _refuse(f"{name} is not a Globe source; the others are filed by their volume's year")
            if name not in there:
                _refuse(f"{home} holds nothing from {name}")
        return a.source or [s for s in there if filed_by_debate(s)] or _refuse(f"{home} holds nothing of the Globe")

    if a.dry_run:
        with Index(home, readonly=True) as ix:
            for source in sources(ix):
                print(f"{source}: {ix.misfiled(source):,} of {_count(ix, source)[0]:,} passages are filed under "
                      "another year than their debate's.")
        return 0
    if cli._running_pid(home) is not None:
        _refuse(f"an index run is going on {home}; pause it first")
    with cli._Running(home), Index(home) as ix:
        for source in sources(ix):
            moved, total = refile(ix, source)
            print(f"{source}: {moved:,} of {total:,} passages moved to their debate's year.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
