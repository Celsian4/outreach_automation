"""Move one source's downloads from a side index home into the main one.

    python crecsearch/scripts/merge_downloads.py SIDE_HOME MAIN_HOME SOURCE

For downloading a source while the main home is away (packed for Colab, MOVED) or busy: run
`crecsearch sources add SOURCE --home SIDE` and `crecsearch index --source SOURCE --only download
--home SIDE`, then, with the main home back and nothing running in either, merge. Copies
SIDE/raw/SOURCE/ into MAIN/raw/SOURCE/ and adds SIDE's units of SOURCE to MAIN's progress.db:
downloaded ones as downloaded (their raw files must be there), listed and failed ones as listed
(to be fetched again); units MAIN already has are left as they are. Also copies SOURCE's
listings. Running it twice changes nothing. Nothing in SIDE is changed or deleted.
"""
from __future__ import annotations

import shutil
import sqlite3
import sys
import time
from pathlib import Path

PROGRESS = "progress.db"
BUSY = ("MOVED", "RUNNING")


def _refuse(msg: str) -> None:
    raise SystemExit(f"merge_downloads: {msg}")


def merge(side: Path, main: Path, source: str) -> dict[str, int]:
    side, main = Path(side).expanduser(), Path(main).expanduser()
    for home in (side, main):
        if not (home / PROGRESS).exists():
            _refuse(f"{home} has no {PROGRESS}")
        for name in BUSY:
            if (home / name).exists():
                _refuse(f"{home / name} exists: the index is away or running; merge when it is back and idle")
    src = sqlite3.connect(side / PROGRESS)
    try:
        rows = src.execute("SELECT unit_id, package_id, year, stage FROM units WHERE source=?",
                           (source,)).fetchall()
        listings = src.execute("SELECT start, end, listed_on FROM listings WHERE source=?",
                               (source,)).fetchall()
    finally:
        src.close()
    for unit, package, _, stage in rows:
        if stage in ("downloaded", "indexed"):
            for ext in (".json.gz", ".htm.gz"):
                if not (side / "raw" / source / package / f"{unit}{ext}").exists():
                    _refuse(f"missing raw file for {unit} ({ext}) in {side}")
    dst = sqlite3.connect(main / PROGRESS)
    try:
        have = {u for (u,) in dst.execute("SELECT unit_id FROM units WHERE source=?", (source,))}
        new = [r for r in rows if r[0] not in have]
        # files first: a unit is only marked downloaded once its raw files are in place
        for unit, package, _, stage in new:
            if stage in ("downloaded", "indexed"):
                to = main / "raw" / source / package
                to.mkdir(parents=True, exist_ok=True)
                for ext in (".json.gz", ".htm.gz"):
                    shutil.copy2(side / "raw" / source / package / f"{unit}{ext}", to / f"{unit}{ext}")
        now = time.time()
        counts = {"downloaded": 0, "listed": 0, "skipped": len(rows) - len(new)}
        with dst:
            for unit, package, year, stage in new:
                kept = "downloaded" if stage in ("downloaded", "indexed") else "listed"
                counts[kept] += 1
                dst.execute("INSERT INTO units(source, unit_id, package_id, year, stage, attempts, updated) "
                            "VALUES (?, ?, ?, ?, ?, 0, ?)", (source, unit, package, year, kept, now))
            known = set(dst.execute("SELECT start, end, listed_on FROM listings WHERE source=?", (source,)))
            dst.executemany("INSERT INTO listings(source, start, end, listed_on) VALUES (?, ?, ?, ?)",
                            [(source, *x) for x in listings if x not in known])
    finally:
        dst.close()
    return counts


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    print(merge(Path(sys.argv[1]), Path(sys.argv[2]), sys.argv[3]))
