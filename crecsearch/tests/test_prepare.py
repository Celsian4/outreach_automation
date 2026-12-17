"""Preparing saved units in worker processes (prepare_processes, crecsearch.prepare)."""
from __future__ import annotations

import multiprocessing
import pickle
import shutil
import sqlite3
import threading
from datetime import date

import pytest

from crecsearch import prepare
from crecsearch.config import Config
from crecsearch.govinfo import GovInfo
from crecsearch.index import Index
from crecsearch.indexer import _write_raw, run
from crecsearch.sources import RawUnit, Registry, UnitRef
from crecsearch.sources.crecb_scanned import ScannedSource
from crecsearch.testing.fakes import FakeClock, FakeEmbedder
from crecsearch.testing.worlds import TODAY, ScannedWorld

import json
from pathlib import Path

FIX = Path(__file__).parent / "fixtures" / "CRECB-1940-refused"
P40 = "GPO-CRECB-1940-pt1-v86"


def load(_era, name):
    return json.loads((FIX / name).read_text())


def text_of(_era, granule):
    return (FIX / f"{granule}.pdf.txt").read_text(encoding="utf-8")


def _world() -> ScannedWorld:
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    return w


def _run(home, *, only, processes=None, src=None):
    with Index(home) as ix:
        ix.config.set("keep_raw", "1")
        if processes is not None:
            ix.config.set("prepare_processes", processes)
    reg = Registry()
    reg.register(src or ScannedSource())
    clock = FakeClock()
    client = (GovInfo("k", transport=_world().transport([1940, 1941, 1942]), clock=clock, sleep=clock.sleep)
              if only != "embed" else None)
    return run(home, client, FakeEmbedder(8) if only != "download" else None, sources=["CRECB-scanned"],
               start=date(1941, 1, 1), end=date(1941, 12, 31), stop=threading.Event(),
               registry=reg, only=only)


def _passages(home) -> list:
    with Index(home, readonly=True) as ix:
        return ix.conn.execute("SELECT passage_id, text, citation FROM passages ORDER BY passage_id").fetchall()


def test_config_prepare_processes():
    cfg = Config(sqlite3.connect(":memory:"))
    assert cfg.int("prepare_processes") == 0
    cfg.set("prepare_processes", "8")
    for bad in ("-1", "33", "two"):
        with pytest.raises(ValueError):
            cfg.set("prepare_processes", bad)
    assert not Config.needs_rebuild("prepare_processes")


def test_scanned_source_pickles_without_its_lock_or_cache():
    src = pickle.loads(pickle.dumps(ScannedSource()))
    assert isinstance(src, ScannedSource) and src.today == date.today


def test_prepare_unit_matches_inline_and_reports_missing_files(tmp_path):
    g = f"{P40}-20-1"
    raw = RawUnit(UnitRef("CRECB-scanned", P40, g), load("CRECB-1940-refused", f"{g}.summary.json"),
                  text_of("CRECB-1940-refused", g).encode())
    _write_raw(tmp_path, raw)
    src = ScannedSource()
    kind, unit, debates, texts = prepare.prepare_unit(str(tmp_path), src, raw.ref, {})
    assert kind == "ok" and texts
    inline = src.split(src.parse(raw), raw, Config(sqlite3.connect(":memory:")))
    assert texts == [p.text for _, ps in inline for p in ps]
    missing = prepare.prepare_unit(str(tmp_path), src, UnitRef("CRECB-scanned", P40, f"{P40}-99-1"), {})
    assert missing[0] == "read"


def test_embed_with_preparer_processes_gives_the_same_index(tmp_path, monkeypatch):
    submitted = []
    real = prepare.Preparer.submit
    monkeypatch.setattr(prepare.Preparer, "submit",
                        lambda self, src, ref: (submitted.append(ref), real(self, src, ref))[1])
    base = tmp_path / "downloaded"
    assert _run(base, only="download").state in ("done", "incomplete")
    shutil.copytree(base, tmp_path / "pool")
    shutil.copytree(base, tmp_path / "inline")
    status = _run(tmp_path / "pool", only="embed", processes="2")
    assert status.state == "done", status
    assert multiprocessing.active_children() == []  # shut down at the run's end
    assert len(submitted) == 3  # every saved unit went to the processes
    submitted.clear()
    assert _run(tmp_path / "inline", only="embed", processes="0").state == "done"
    assert submitted == []
    assert _passages(tmp_path / "pool") == _passages(tmp_path / "inline") != []


def test_worker_logs_to_the_run_log_file(tmp_path, monkeypatch):
    import logging
    log = tmp_path / "w.log"
    monkeypatch.setenv("CRECSEARCH_LOG", str(log))
    root = logging.getLogger("crecsearch")
    before = list(root.handlers)
    try:
        prepare.worker_init()
        logging.getLogger("crecsearch.sources.crecb_scanned").warning("page note from a worker")
        assert "page note from a worker" in log.read_text()
    finally:
        for h in [h for h in root.handlers if h not in before]:
            root.removeHandler(h)
            h.close()
        root.propagate = True


def test_workers_ignore_ctrl_c(monkeypatch):
    # Ctrl-C in a terminal reaches the whole process group: the run pauses cleanly by itself,
    # and the workers must not die with a traceback each
    import signal
    monkeypatch.delenv("CRECSEARCH_LOG", raising=False)
    old = signal.getsignal(signal.SIGINT)
    try:
        prepare.worker_init()
        assert signal.getsignal(signal.SIGINT) is signal.SIG_IGN
    finally:
        signal.signal(signal.SIGINT, old)
