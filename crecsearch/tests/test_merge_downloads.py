"""scripts/merge_downloads.py: one source's downloads moved from a side index home into the main one."""
from __future__ import annotations

import importlib.util
import sqlite3
import sys
from pathlib import Path

import pytest

from crecsearch.progress import Progress

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
spec = importlib.util.spec_from_file_location("merge_downloads", SCRIPTS / "merge_downloads.py")
merge = importlib.util.module_from_spec(spec)
sys.modules["merge_downloads"] = merge
spec.loader.exec_module(merge)


def _home(tmp, name, rows, listings=()):
    home = tmp / name
    home.mkdir()
    Progress(home / "progress.db").close()
    db = sqlite3.connect(home / "progress.db")
    db.executemany("INSERT INTO units(source, unit_id, package_id, year, stage, attempts, updated) "
                   "VALUES (?, ?, ?, ?, ?, 0, 1.0)", rows)
    db.executemany("INSERT INTO listings(source, start, end, listed_on) VALUES (?, ?, ?, ?)", listings)
    db.commit()
    db.close()
    for source, unit, package, _, stage in rows:
        if stage == "downloaded":
            d = home / "raw" / source / package
            d.mkdir(parents=True, exist_ok=True)
            (d / f"{unit}.json.gz").write_bytes(b"s")
            (d / f"{unit}.htm.gz").write_bytes(b"h")
    return home


def _units(home):
    db = sqlite3.connect(home / "progress.db")
    try:
        return sorted(db.execute("SELECT source, unit_id, stage FROM units").fetchall())
    finally:
        db.close()


def test_moves_one_sources_downloads_and_listings(tmp_path):
    side = _home(tmp_path, "side", [("globe", "a", "a", 1852, "downloaded"),
                                    ("globe", "b", "b", 1853, "listed"),
                                    ("globe", "c", "c", 1854, "failed"),
                                    ("record", "r", "r", 1900, "downloaded")],
                 [("globe", "1833-01-01", "1873-12-31", "2026-12-20")])
    main = _home(tmp_path, "main", [("record", "x", "x", 1901, "indexed"),
                                    ("globe", "b", "b", 1853, "downloaded")])
    out = merge.merge(side, main, "globe")
    assert out == {"downloaded": 1, "listed": 1, "skipped": 1}
    assert _units(main) == [("globe", "a", "downloaded"), ("globe", "b", "downloaded"),
                            ("globe", "c", "listed"), ("record", "x", "indexed")]
    assert (main / "raw" / "globe" / "a" / "a.htm.gz").read_bytes() == b"h"
    assert not (main / "raw" / "record").exists()
    db = sqlite3.connect(main / "progress.db")
    assert db.execute("SELECT source, start, end FROM listings").fetchall() == [
        ("globe", "1833-01-01", "1873-12-31")]
    merge.merge(side, main, "globe")  # twice is harmless
    assert db.execute("SELECT count(*) FROM listings").fetchone() == (1,)


@pytest.mark.parametrize("lock", ["MOVED", "RUNNING"])
def test_refuses_a_main_home_that_is_away_or_running(tmp_path, lock):
    side = _home(tmp_path, "side", [("globe", "a", "a", 1852, "downloaded")])
    main = _home(tmp_path, "main", [])
    (main / lock).write_text("x")
    with pytest.raises(SystemExit):
        merge.merge(side, main, "globe")
    assert _units(main) == []


def test_refuses_missing_raw_files(tmp_path):
    side = _home(tmp_path, "side", [("globe", "a", "a", 1852, "downloaded")])
    (side / "raw" / "globe" / "a" / "a.htm.gz").unlink()
    main = _home(tmp_path, "main", [])
    with pytest.raises(SystemExit):
        merge.merge(side, main, "globe")
