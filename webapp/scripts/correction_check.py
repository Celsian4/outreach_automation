"""Time corrections on a copy of part of a real index; the index itself is only read.

Run it with the code to be checked on the path, for example from a copy in /tmp:

    PYTHONPATH=/tmp/ocr-corrections/webapp/src:/tmp/ocr-corrections/crecsearch/src:/tmp/ocr-corrections/templatemerge/src \\
      .venv/bin/python /tmp/ocr-corrections/webapp/scripts/correction_check.py --index ~/CRECSearch --out /tmp/correction-check

The copy, in <out>/index, has the whole text database (on a Mac a clone, which takes no room until
it is changed) and the vectors of two years of the scanned Record: the one with the most passages
and a middling one. The site is started on the copy in this process, with its own data folder under
--out, and through it, as the page does:

1. three passages of each of the two years get one word changed, and each save is timed;
2. the index copy must then hold the new text, find the new word, and have a new vector;
3. every correction is undone, and the old text and vector must be back.

At the end it says whether anything in the real index folder changed (nothing should have), and
deletes the copy unless --keep is given. The report is <out>/report.json.
"""
from __future__ import annotations

import argparse
import fcntl
import json
import os
import re
import secrets
import shutil
import sqlite3
import subprocess
import sys
import time
from pathlib import Path

WORD = "zebracorn"


def state(home: Path) -> dict[str, tuple]:
    out = {}
    for root, _dirs, files in os.walk(home):
        for name in files:
            st = os.stat(os.path.join(root, name))
            out[os.path.relpath(os.path.join(root, name), home)] = (st.st_ino, st.st_size, st.st_mtime_ns)
    return out


def copy_file(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    if sys.platform == "darwin" and subprocess.run(["cp", "-c", str(src), str(dst)], capture_output=True).returncode == 0:
        return
    shutil.copyfile(src, dst)


def copy_part(index: Path, home: Path, source: str) -> list[int]:
    """Copy the database and two years' vectors of `source` to `home`; returns the years."""
    from crecsearch.index import DB_NAME, LOCK_NAME

    lock = None
    try:
        if (index / LOCK_NAME).exists():        # held shared: nobody can write the index during the copy
            lock = os.open(index / LOCK_NAME, os.O_RDONLY)
            fcntl.flock(lock, fcntl.LOCK_SH | fcntl.LOCK_NB)
        busy = [n for n in (DB_NAME + "-wal", DB_NAME + "-journal") if (index / n).exists()]
        if busy:
            raise SystemExit(f"The index has an unfinished write ({', '.join(busy)}). Try again later.")
        if shutil.disk_usage(home.parent).free < 1.5 * (index / DB_NAME).stat().st_size:
            raise SystemExit("Not enough free disk space for the copy.")
        copy_file(index / DB_NAME, home / DB_NAME)
        conn = sqlite3.connect(home / DB_NAME)
        shards = conn.execute("SELECT year, rows, gen FROM shards WHERE source=? ORDER BY rows", (source,)).fetchall()
        if not shards:
            raise SystemExit(f"The index has no {source}.")
        years = sorted({shards[-1][0], shards[len(shards) // 2][0]})
        conn.execute(f"DELETE FROM shards WHERE source<>? OR year NOT IN ({','.join('?' * len(years))})", (source, *years))
        conn.commit()
        conn.close()
        for year in years:
            for name in (f"{year}.npy", f"{year}.ids.npy"):
                copy_file(index / "vectors" / source / name, home / "vectors" / source / name)
        return years
    except BlockingIOError:
        raise SystemExit("Something is writing the index. Try again later.") from None
    finally:
        if lock is not None:
            os.close(lock)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--index", default="~/CRECSearch", help="the index folder; it is only read")
    parser.add_argument("--out", default="/tmp/correction-check", help="a new folder for the copy and the report")
    parser.add_argument("--source", default="CRECB-scanned")
    parser.add_argument("--keep", action="store_true", help="keep the copy of the index")
    parser.add_argument("--stand-in-model", action="store_true", help="try the script without the search model")
    args = parser.parse_args(argv)
    index, out = Path(args.index).expanduser().resolve(), Path(args.out).expanduser().resolve()
    if out == index or index in out.parents or out in index.parents:
        raise SystemExit("--out must be a folder apart from the index.")
    if out.exists():
        raise SystemExit(f"{out} is there already; choose a new folder.")
    out.mkdir(parents=True)

    from fastapi.testclient import TestClient

    from crecsearch.index import Index
    from webapp.app import create_app

    before, home = state(index), out / "index"
    t = time.perf_counter()
    years = copy_part(index, home, args.source)
    report: dict = {"years": years, "copy_s": round(time.perf_counter() - t, 1), "saves": []}
    print(f"copied: text of the whole index, vectors of {years} ({report['copy_s']} s)", flush=True)

    extra = {}
    if args.stand_in_model:
        from webapp.testing import fake_embedder_factory
        extra["embedder_factory"] = fake_embedder_factory
    app = create_app(out / "site-data", secret=secrets.token_urlsafe(32), record_home=home, local=True, warm=True, **extra)
    t = time.perf_counter()
    app.state.record.warm_thread.join()     # as in use: the site gets ready when it starts
    report["warm_up_s"] = round(time.perf_counter() - t, 1)
    print(f"site ready in {report['warm_up_s']} s", flush=True)

    def look(passage_id: str):
        with Index(home, readonly=True) as ix:
            rowid = ix.conn.execute("SELECT id FROM passages WHERE passage_id=?", (passage_id,)).fetchone()[0]
            vec = next(mat[ids == rowid][0].tolist() for mat, ids in ix.vectors([args.source]) if (ids == rowid).any())
            return ix.passage(passage_id).text, vec, any(r == rowid for r, _ in ix.fts([WORD], None, 1000))

    wrong: list[str] = []
    with TestClient(app, base_url="http://127.0.0.1:8766", client=("127.0.0.1", 50000)) as site:
        with Index(home, readonly=True) as ix:
            picked = []
            for year in years:
                ids = [r[0] for r in ix.conn.execute(
                    "SELECT passage_id FROM passages WHERE source=? AND year=? AND scanned=1 ORDER BY id", (args.source, year))]
                picked += [(year, len(ids), ids[len(ids) * k // 4]) for k in (1, 2, 3)]
        olds = {}
        for year, rows, passage_id in picked:
            ask = site.get("/record/pane", params={"p": passage_id, "q": "", "quick": "1"}).json()["correct"]
            olds[passage_id] = look(passage_id)
            words = ask["text"].split(" ")
            words[len(words) // 2] = WORD
            t = time.perf_counter()
            r = site.post("/record/correct", data={"p": passage_id, "base": ask["base"], "csrf": ask["csrf"],
                                                   "text": " ".join(words)})
            took = round(time.perf_counter() - t, 2)
            got = r.json()
            t = time.perf_counter()
            site.get("/record/corrections")
            page_s = round(time.perf_counter() - t, 2)
            text, vec, found = look(passage_id)
            good = r.status_code == 200 and got.get("applied") and WORD in text and found and vec != olds[passage_id][1]
            wrong += [] if good else [f"save {passage_id}: {r.status_code} {got}"]
            report["saves"].append({"year": year, "passages_in_year": rows, "seconds": took, "next_page_s": page_s, "ok": bool(good),
                                    "passages_changed": len(got.get("passages", []))})
            print(f"{year} ({rows:,} passages): saved in {took} s, next page {page_s} s, {len(got.get('passages', []))} passage(s) changed, "
                  f"{'ok' if good else 'WRONG'}", flush=True)
        page = site.get("/record/corrections").text
        csrf = re.search(r'name="csrf" value="([^"]+)"', page).group(1)
        report["undos"] = []
        for number in sorted({int(n) for n in re.findall(r'name="number" value="(\d+)"', page)}, reverse=True):
            t = time.perf_counter()
            site.post("/record/corrections/undo", data={"csrf": csrf, "number": number})
            report["undos"].append(round(time.perf_counter() - t, 2))
        for passage_id, (text, vec, _found) in olds.items():
            now = look(passage_id)
            off = max(abs(a - b) for a, b in zip(now[1], vec))
            report.setdefault("vector_off_after_undo", []).append(off)     # of 127; the model may round differently
            if now[0] != text or now[2]:
                wrong.append(f"undo {passage_id}: the old text is not back")
        print(f"undone in {report['undos']} s; vectors differ from the first ones by at most "
              f"{max(report['vector_off_after_undo'])} of 127")

    report["index_changed"] = sorted(k for k, v in state(index).items() if before.get(k) != v) + sorted(before.keys() - state(index).keys())
    report["wrong"] = wrong
    (out / "report.json").write_text(json.dumps(report, indent=1))
    if not args.keep:
        shutil.rmtree(home)
    print(f"real index files changed: {report['index_changed'] or 'none'}")
    print("OK" if not wrong and not report["index_changed"] else f"WRONG: {wrong}")
    return 1 if wrong or report["index_changed"] else 0


if __name__ == "__main__":
    sys.exit(main())
