"""Take an older reading of the Globe out of the index wherever a newer one covers the same pages.

    python crecsearch/scripts/drop_covered.py HOME OLD NEW [--dry-run]
        [--same 41-1=41-0 ...] [--drop-units TEXT ...]

A passage of source OLD (e.g. globe) goes only if every page it is cited to has a passage of
source NEW (e.g. globe-paddle): the same Congress, session, page, and Appendix or not. Everything
else of OLD stays, so its text still fills NEW's gaps. --same 41-1=41-0 also counts OLD's pages of
the 41st Congress, 1st session as covered by NEW's special session, where the two are filed
differently. --drop-units takes out whole OLD units whose id contains TEXT.

--dry-run only prints the table: passages to go and to stay, by session. Back up HOME first (the
text can only come back from a copy). Works a year at a time; stopped half-way, run it again.
"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

from crecsearch import cli
from crecsearch.index import DB_NAME, Index
from crecsearch.sessions import session_label

LONGEST = 20  # pages in one passage: a longer range is a misread page number
_CITE = re.compile(r"Cong\. Globe( App\.)?, (\d+)\w+ Cong\., (?:(\d)\w+|(Spec\.)) Sess\. (\d+)(?:-(\d+))? \(\d{4}\)")
Page = tuple[bool, int, int, int]  # (appendix, congress, session (0: special), page)


def pages_of(citation: str) -> set[Page]:
    """The pages a Globe citation names; empty when it can't be told."""
    m = _CITE.fullmatch(citation)
    if not m:
        return set()
    first = int(m.group(5))
    last = int(m.group(6) or first)
    if not first <= last < first + LONGEST:
        return set()
    session = 0 if m.group(4) else int(m.group(3))
    return {(bool(m.group(1)), int(m.group(2)), session, n) for n in range(first, last + 1)}


def _refuse(msg: str) -> None:
    raise SystemExit(f"drop_covered: {msg}")


def plan(ix: Index, old: str, new: str, same: dict[tuple[int, int], tuple[int, int]],
         drop_units: list[str]) -> tuple[dict[int, list[int]], dict[tuple, Counter]]:
    """({year: rowids to remove}, {(congress, session, appendix): passages to "go" and to "stay"})."""
    covered: set[Page] = set()
    for (citation,) in ix.conn.execute("SELECT citation FROM passages WHERE source=?", (new,)):
        covered |= pages_of(citation)
    if not covered:
        _refuse(f"{ix.home} has no passages of {new}")
    whole: set[int] = set()
    for text in drop_units:
        found = [r[0] for r in ix.conn.execute("SELECT id FROM units WHERE source=? AND instr(unit_id, ?)",
                                              (old, text))]
        if not found:
            _refuse(f"--drop-units {text} matches no unit of {old}")
        whole.update(found)
    go: dict[int, list[int]] = defaultdict(list)
    table: dict[tuple, Counter] = defaultdict(Counter)
    for rowid, unit, year, citation in ix.conn.execute(
            "SELECT id, unit, year, citation FROM passages WHERE source=?", (old,)):
        pages = pages_of(citation)

        def has(page: Page) -> bool:
            app, congress, session, n = page
            return page in covered or (app, *same.get((congress, session), (0, 0)), n) in covered
        out = unit in whole or (bool(pages) and all(map(has, pages)))
        key = next(((c, s, a) for a, c, s, _ in pages), (0, 0, False))
        table[key]["go" if out else "stay"] += 1
        if out:
            go[year].append(rowid)
    return go, table


def report(table: dict[tuple, Counter]) -> None:
    print(f"{'session':34}{'to go':>10}{'to stay':>10}")
    for (congress, session, appendix), n in sorted(table.items()):
        name = session_label(congress, session) + (" App." if appendix else "") if congress else "(page not readable)"
        print(f"{name:34}{n['go']:>10,}{n['stay']:>10,}")


def remove(ix: Index, go: dict[int, list[int]]) -> int:
    total, done, bar = sum(map(len, go.values())), 0, None
    if sys.stderr.isatty():
        try:
            from tqdm import tqdm
            bar = tqdm(total=total, unit="passage", desc="Removing", unit_scale=True)
        except ImportError:
            pass
    for year in sorted(go):
        done += ix.remove_passages(go[year])
        if bar:
            bar.update(len(go[year]))
        else:
            print(f"{done:,} of {total:,} passages ({year})", flush=True)
    if bar:
        bar.close()
    return done


def _session(text: str) -> tuple[int, int]:
    congress, session = text.split("-")
    return int(congress), int(session)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("home", type=Path)
    p.add_argument("old", help="the source to thin out, e.g. globe")
    p.add_argument("new", help="the source that covers it, e.g. globe-paddle")
    p.add_argument("--same", nargs="+", default=[], metavar="OLD=NEW", help="sessions filed differently, like 41-1=41-0")
    p.add_argument("--drop-units", nargs="+", default=[], metavar="TEXT", help="OLD units to take out whole")
    p.add_argument("--dry-run", action="store_true", help="only print what would go")
    a = p.parse_args(argv)
    home = a.home.expanduser()
    if not (home / DB_NAME).is_file():
        _refuse(f"no index in {home}")
    if a.old == a.new:
        _refuse("the two sources are the same")
    if cli._moved_note(home) is not None:
        _refuse(f"{home} is marked as being away on another machine ({home / 'MOVED'})")
    try:
        same = dict(tuple(map(_session, x.split("="))) for x in a.same)
    except ValueError:
        _refuse("--same takes sessions like 41-1=41-0")

    def work(ix: Index) -> None:
        go, table = plan(ix, a.old, a.new, same, a.drop_units)
        report(table)
        n, total = sum(map(len, go.values())), sum(sum(c.values()) for c in table.values())
        print(f"{n:,} of {total:,} passages of {a.old} {'would go' if a.dry_run else 'to take out'}.")
        if a.dry_run or not n:
            return
        remove(ix, go)
        left = ix.conn.execute("SELECT count(*) FROM passages WHERE source=?", (a.old,)).fetchone()[0]
        vectors = sum(len(i) for _, i in ix.vectors([a.old]))
        if not left == vectors == total - n:
            _refuse(f"{home} now holds {left:,} passages and {vectors:,} vectors of {a.old}; expected {total - n:,}")
        print(f"Done: {left:,} passages of {a.old} stay.")

    if a.dry_run:
        with Index(home, readonly=True) as ix:
            work(ix)
    else:
        if cli._running_pid(home) is not None:
            _refuse(f"an index run is going on {home}; pause it first")
        with cli._Running(home), Index(home) as ix:
            work(ix)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
