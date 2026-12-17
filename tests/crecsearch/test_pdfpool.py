"""crecsearch.pdfpool: PDF text extraction in spawned worker processes (off the GIL)."""
from __future__ import annotations

import multiprocessing
import os
import sqlite3
import subprocess
import sys
import threading
import time
from datetime import date
from pathlib import Path

import pytest

from crecsearch import pdfpool
from crecsearch.config import Config
from crecsearch.govinfo import GovInfo, Stopped
from crecsearch.index import Index
from crecsearch.indexer import run
from crecsearch.pdftext import PdfTextError, pdf_text
from crecsearch.sources import Registry, UnitRef
from crecsearch.sources.crecb_scanned import ScannedSource
from tests.crecsearch.fakes import FakeClock, FakeEmbedder, make_pdf
from tests.crecsearch.test_scanned import (G73, P73, TODAY, ScannedWorld, _client, _fetch_routes,
                                           header)

MARKER = "CRECSEARCH_TEST_PDF_MARKER"
ROOT = Path(__file__).resolve().parents[2]


# ---- workers run in the spawned processes (top-level: picklable by reference) --------------
def slow_worker(data: bytes) -> tuple[int, str]:
    """Says it started (a file named by the environment), then works for a minute."""
    Path(os.environ[MARKER]).write_text(str(os.getpid()))
    time.sleep(60)
    return os.getpid(), ""


def crashing_worker(data: bytes) -> tuple[int, str]:
    """Dies (as a segfault or the OOM killer would) on b"crash"; else the real worker."""
    if data == b"crash":
        os._exit(1)
    return pdfpool.pdftext.worker_text(data)


def _alive(pid: int) -> bool:
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    try:  # a zombie (exited, not reaped) is no running process either
        return Path(f"/proc/{pid}/status").read_text().find("State:\tZ") < 0
    except OSError:
        return True


def _wait_for(path: Path, seconds: float = 30.0) -> None:
    end = time.monotonic() + seconds
    while not path.exists():
        assert time.monotonic() < end, "the worker process never started"
        time.sleep(0.05)


PAGES = [header(3) + "\nIN THE SENATE.\nTHURSDAY, March 6, 1873.\nThe Senate met.",
         header(4) + "\nThe Senate adjourned."]


# ---- the pool itself -----------------------------------------------------------------------
def test_pool_runs_pdf_text_in_a_spawned_process():
    pool = pdfpool.PdfPool(1)
    try:
        data = make_pdf(PAGES)
        assert pool.text(data) == pdf_text(data)  # identical to the in-thread text
        assert pool.worker_pids and os.getpid() not in pool.worker_pids
        assert pool.start_method == "spawn"
    finally:
        pool.close()
    assert not any(_alive(p) for p in pool.worker_pids)
    assert multiprocessing.active_children() == []


def test_pool_is_created_lazily():
    pool = pdfpool.PdfPool(2)
    assert pool.worker_pids == set() and not pool.started
    pool.close()
    with pytest.raises(Stopped):
        pool.text(make_pdf(["x"]))  # closed: never started again


def test_unreadable_pdf_in_a_worker_is_a_pdf_text_error():
    pool = pdfpool.PdfPool(1)
    try:
        with pytest.raises(PdfTextError, match="unreadable PDF"):
            pool.text(b"not a pdf")
        assert pool.text(make_pdf(["after"])).startswith("after")  # the pool goes on
    finally:
        pool.close()


def test_worker_module_imports_neither_torch_nor_the_indexer():
    code = ("import sys, crecsearch.pdftext as p; p.worker_text; "
            "print(sorted({m.split('.')[0] for m in sys.modules} & {'torch', 'numpy', 'httpx'}), "
            "sorted(m for m in sys.modules if m.startswith('crecsearch')))")
    out = subprocess.run([sys.executable, "-c", code], cwd=ROOT, capture_output=True, text=True,
                         check=True).stdout
    assert out.strip() == "[] ['crecsearch', 'crecsearch.pdftext']"


def test_close_with_work_in_the_pool_is_prompt_and_leaves_no_child(tmp_path, monkeypatch):
    marker = tmp_path / "started"
    monkeypatch.setenv(MARKER, str(marker))
    pool = pdfpool.PdfPool(2, worker=slow_worker)
    got: list = []
    t = threading.Thread(target=lambda: got.append(_catch(pool.text, b"%PDF")), daemon=True)
    t.start()
    _wait_for(marker)
    pids = set(pool.process_pids())
    assert pids  # (processes start as work comes)
    t0 = time.monotonic()
    pool.close()
    t.join(5)
    assert time.monotonic() - t0 < 5 and not t.is_alive()
    assert isinstance(got[0], Stopped)  # abandoned, not failed: the unit stays listed
    assert not any(_alive(p) for p in pids)
    assert multiprocessing.active_children() == []


def _catch(fn, *args):
    try:
        return fn(*args)
    except BaseException as exc:  # noqa: BLE001 (the test inspects it)
        return exc


def test_broken_pool_is_recreated_not_fatal():
    pool = pdfpool.PdfPool(1, worker=crashing_worker)
    try:
        with pytest.raises(PdfTextError, match="process"):
            pool.text(b"crash")
        first = set(pool.worker_pids)
        data = make_pdf(["after the crash"])
        assert pool.text(data) == pdf_text(data)  # a fresh pool
        assert pool.worker_pids - first
    finally:
        pool.close()
    assert multiprocessing.active_children() == []


def test_a_pdf_in_the_pool_when_another_kills_it_is_read_again_alone(tmp_path, monkeypatch):
    pool = pdfpool.PdfPool(1, worker=crashing_worker)
    data = make_pdf(["innocent"])
    got: dict = {}
    try:
        threads = [threading.Thread(target=lambda k=k, d=d: got.__setitem__(k, _catch(pool.text, d)))
                   for k, d in (("bad", b"crash"), ("good", data))]
        for t in threads:
            t.start()
        for t in threads:
            t.join(60)
        assert isinstance(got["bad"], PdfTextError)
        assert got["good"] == pdf_text(data)
    finally:
        pool.close()
    assert multiprocessing.active_children() == []


# ---- the scanned source --------------------------------------------------------------------
def test_scanned_fetch_uses_a_given_extractor_and_stays_usable_without_one():
    data = make_pdf(PAGES)
    client, _ = _client(_fetch_routes(data))
    calls = []
    raw = ScannedSource(today=lambda: TODAY).fetch(
        client, UnitRef("CRECB-scanned", P73, G73),
        pdf_text=lambda b: calls.append(b) or pdf_text(b))
    assert calls == [data] and raw.html.decode() == pdf_text(data)
    client, _ = _client(_fetch_routes(data))
    assert ScannedSource(today=lambda: TODAY).fetch(client, UnitRef("CRECB-scanned", P73, G73)).html == raw.html


# ---- through the indexer -------------------------------------------------------------------
def _run(home, world, *, processes: str | None, stop=None):
    if processes is not None:
        with Index(home) as ix:
            ix.config.set("pdf_processes", processes)
    reg = Registry()
    reg.register(ScannedSource(today=lambda: TODAY))
    clock = FakeClock()
    client = GovInfo("k", transport=world.transport([1940, 1941, 1942]), clock=clock, sleep=clock.sleep)
    return run(home, client, FakeEmbedder(8), sources=["CRECB-scanned"], start=date(1941, 1, 1),
               end=date(1941, 12, 31), stop=stop or threading.Event(), registry=reg)


def _passages(home) -> list:
    with Index(home, readonly=True) as ix:
        return ix.conn.execute("SELECT passage_id, text, citation, pdf_url FROM passages ORDER BY passage_id").fetchall()


def _world() -> ScannedWorld:
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    return w


def test_config_pdf_processes():
    cfg = Config(sqlite3.connect(":memory:"))
    assert cfg.int("pdf_processes") == 2
    cfg.set("pdf_processes", "0")
    cfg.set("pdf_processes", "16")
    for bad in ("-1", "17", "1.5", "two"):
        with pytest.raises(ValueError):
            cfg.set("pdf_processes", bad)
    assert not Config.needs_rebuild("pdf_processes")


def test_indexer_extracts_in_the_pool_with_results_identical_to_in_thread(tmp_path, monkeypatch):
    used: list = []
    real = pdfpool.PdfPool.text
    monkeypatch.setattr(pdfpool.PdfPool, "text", lambda self, data: (used.append(self), real(self, data))[1])
    status = _run(tmp_path / "pool", _world(), processes="2")
    assert status.state == "done", status
    assert len(used) == 3 and used[0].worker_pids and os.getpid() not in used[0].worker_pids
    assert multiprocessing.active_children() == []  # shut down at the run's end
    used.clear()
    status = _run(tmp_path / "thread", _world(), processes="0")
    assert status.state == "done", status
    assert used == []  # pdf_processes=0: in the fetch thread, as before
    assert _passages(tmp_path / "pool") == _passages(tmp_path / "thread") != []


def test_indexer_with_no_pdf_processes_never_makes_a_pool(tmp_path, monkeypatch):
    monkeypatch.setattr(pdfpool, "PdfPool", lambda *a, **k: pytest.fail("a pool was made"))
    assert _run(tmp_path, _world(), processes="0").state == "done"


def test_indexer_pause_with_work_in_the_pool_is_prompt(tmp_path, monkeypatch):
    marker = tmp_path / "started"
    monkeypatch.setenv(MARKER, str(marker))
    monkeypatch.setattr(pdfpool, "WORKER", slow_worker)
    stop = threading.Event()

    def pause_when_started():
        _wait_for(marker, 60)
        stop.set()
        times.append(time.monotonic())
    times: list[float] = []
    threading.Thread(target=pause_when_started, daemon=True).start()
    status = _run(tmp_path, _world(), processes="2", stop=stop)
    assert status.state == "paused"
    assert time.monotonic() - times[0] < 15  # never waits on the minute-long extraction
    assert multiprocessing.active_children() == []
    conn = sqlite3.connect(tmp_path / "progress.db")
    try:  # abandoned units stay listed, uncharged
        assert conn.execute("SELECT stage, max(attempts) FROM units GROUP BY stage").fetchall() == [
            ("listed", 0)]
    finally:
        conn.close()


def test_indexer_charges_a_worker_crash_to_the_unit_and_goes_on(tmp_path, monkeypatch):
    w = _world()
    bad = "/packages/GPO-CRECB-1941-pt3-v87/granules/GPO-CRECB-1941-pt3-v87-2-1/pdf"
    w.routes[bad] = type(w.routes[bad])(200, {}, b"crash")
    monkeypatch.setattr(pdfpool, "WORKER", crashing_worker)
    status = _run(tmp_path, w, processes="1")
    assert status.state == "incomplete" and any("failed" in r for r in status.reasons)
    conn = sqlite3.connect(tmp_path / "progress.db")
    try:
        rows = dict(conn.execute("SELECT unit_id, stage FROM units").fetchall())
        assert rows["GPO-CRECB-1941-pt3-v87-2-1"] == "failed"
        assert sorted(rows.values()) == ["failed", "indexed", "indexed"]
        assert any("process" in m for (m,) in conn.execute("SELECT message FROM errors"))
    finally:
        conn.close()
    assert multiprocessing.active_children() == []
