from __future__ import annotations

import random
import signal
import sqlite3
import threading
import time
from datetime import date
from pathlib import Path

import numpy as np
import pytest

from crecsearch import index as index_mod
from crecsearch import indexer
from crecsearch.govinfo import GovInfo, Response
from crecsearch.index import Index
from crecsearch.indexer import Status, run
from crecsearch.progress import Progress
from crecsearch.testing import corpus
from crecsearch.testing.fakes import FakeEmbedder

SOURCES = ["FAKEA", "FAKEB"]
N_UNITS = len(corpus.all_units())


class Crash(BaseException):
    """Stands in for a kill: not an Exception, so nothing in the indexer catches it."""


def configure(home: Path, **settings) -> None:
    with Index(home) as ix:
        for k, v in settings.items():
            ix.config.set(k, v)


def build(home: Path, crash_after: int | None = None, *, monkeypatch=None, transport=None,
          registry=None, stop=None, only=None, on_status=None, clock=None, batch_passages=7,
          sources=SOURCES, client=None, embedder=None, end=None, count_only=False,
          retry_failed=False):
    """One run over the corpus. With crash_after, a Crash is raised at that numbered call into
    the transport, Index.add, shard saves and commits, raw-file renames and progress marks
    (counted before and after each call); returns None when it crashed. With count_only, the
    same calls are counted and the count returned (no crash)."""
    configure(home, batch_passages=batch_passages)
    t = transport if transport is not None else corpus.transport()
    kw = dict(sources=sources, start=corpus.START, end=end or corpus.END,
              stop=stop or threading.Event(), registry=registry or corpus.registry(),
              on_status=on_status, only=only)
    if retry_failed:
        kw["retry_failed"] = True
    if clock is not None:
        kw["clock"] = clock
    emb = embedder if embedder is not None else FakeEmbedder(8)
    if crash_after is None and not count_only:
        return run(home, client if client is not None else corpus.client(t), emb, **kw)
    lock = threading.Lock()
    count = [0]

    def hit():
        with lock:
            count[0] += 1
            if count[0] == crash_after:
                raise Crash(f"crash at call {crash_after}")

    def wrap(fn):
        def wrapped(*a, **k):
            hit()
            out = fn(*a, **k)
            hit()
            return out
        return wrapped

    with monkeypatch.context() as m:
        m.setattr(Index, "add", wrap(Index.add))
        m.setattr(Index, "_commit_shard", wrap(Index._commit_shard))
        m.setattr(index_mod, "_atomic_save", wrap(index_mod._atomic_save))
        m.setattr(Progress, "mark_downloaded", wrap(Progress.mark_downloaded))
        m.setattr(Progress, "mark_indexed", wrap(Progress.mark_indexed))
        m.setattr(indexer, "_replace", wrap(indexer._replace))
        try:
            run(home, corpus.client(wrap(t)), emb, **kw)
        except Crash:
            return None
    if count_only:
        return count[0]
    raise AssertionError(f"no crash: the run made fewer than {crash_after} counted calls")


def snapshot(home: Path) -> dict:
    """Everything a search can see, keyed by stable ids (rowids and timing columns left out)."""
    conn = sqlite3.connect(home / "record.db")
    try:
        conn.execute("INSERT INTO passages_fts(passages_fts) VALUES('integrity-check')")
        out = {
            "units": sorted(conn.execute(
                "SELECT source, unit_id, package_id, date, year, edition, volume, title, page_first, "
                "page_last FROM units")),
            "debates": sorted(conn.execute(
                "SELECT d.debate_id, d.unit_id, d.heading, d.ordinal, u.unit_id "
                "FROM debates d JOIN units u ON u.id = d.unit")),
            "passages": sorted(conn.execute(
                "SELECT p.passage_id, p.debate_id, p.ordinal, p.text, p.citation, p.page_start, "
                "p.page_end, p.year, d.debate_id FROM passages p JOIN debates d ON d.id = p.debate")),
            "fts_rows": conn.execute("SELECT count(*) FROM passages_fts").fetchone()[0],
            "fts_match": {w: sorted(r[0] for r in conn.execute(
                "SELECT p.passage_id FROM passages_fts JOIN passages p ON p.id = passages_fts.rowid "
                "WHERE passages_fts MATCH ?", (w,))) for w in ("tariff", "silver", "navy")},
            "pending": conn.execute("SELECT count(*) FROM pending_vectors").fetchone()[0],
        }
        pid = dict(conn.execute("SELECT id, passage_id FROM passages"))
        shards = {}
        for source, year, rows, gen in conn.execute("SELECT source, year, rows, gen FROM shards"):
            mat = np.load(home / "vectors" / source / f"{year}.npy")
            ids = np.load(home / "vectors" / source / f"{year}.ids.npy")
            assert len(mat) == len(ids) == rows and gen % 2 == 0
            assert len(set(ids.tolist())) == rows  # no passage twice
            shards[(source, year)] = sorted((pid[i], mat[k].tobytes()) for k, i in enumerate(ids.tolist()))
        out["shards"] = shards
    finally:
        conn.close()
    out["vector_tmp"] = list((home / "vectors").rglob("*.tmp"))  # none left behind
    return out


def stages(home: Path) -> dict[str, int]:
    conn = sqlite3.connect(home / "progress.db")
    try:
        return dict(conn.execute("SELECT stage, count(*) FROM units GROUP BY stage"))
    finally:
        conn.close()


@pytest.fixture(scope="module")
def full(tmp_path_factory):
    home = tmp_path_factory.mktemp("full")
    status = build(home)
    return home, snapshot(home), status


def test_uninterrupted_build_indexes_the_whole_corpus(full):
    home, snap, status = full
    assert len(snap["units"]) == N_UNITS
    assert set(snap["shards"]) == {("FAKEA", 2019), ("FAKEA", 2020), ("FAKEA", 2021),
                                   ("FAKEB", 2020), ("FAKEB", 2021)}
    assert sum(len(v) for v in snap["shards"].values()) == len(snap["passages"]) == snap["fts_rows"]
    assert snap["pending"] == 0
    assert stages(home) == {"indexed": N_UNITS}
    assert status.state == "done"
    assert status.counts["FAKEA 2010s"]["indexed"] == 4
    assert status.counts["FAKEA 2020s"]["indexed"] == 8
    assert status.counts["FAKEB 2020s"]["indexed"] == 4
    assert status.passages_done == len(snap["passages"])
    # raw kept compressed by default
    assert (home / "raw" / "FAKEA" / "FAKEA-2019-01" / "FAKEA-2019-01-g1.json.gz").is_file()
    assert (home / "raw" / "FAKEA" / "FAKEA-2019-01" / "FAKEA-2019-01-g1.htm.gz").is_file()


def test_interrupt_anywhere_then_resume_equals_uninterrupted(tmp_path, full, monkeypatch):  # Review Focus 3
    _, want, _ = full
    # crash points span the whole run: the range is the fewest counted calls of a few full runs
    # (how often shards are saved varies a little with how downloads and embedding interleave)
    total = min(build(tmp_path / f"count{i}", monkeypatch=monkeypatch, count_only=True) for i in range(3))
    assert total > 200
    points = [random.Random(seed).randint(1, total) for seed in range(18)] + [total - 1, total]
    for seed, point in enumerate(points):
        home = tmp_path / f"b{seed}"
        assert build(home, crash_after=point, monkeypatch=monkeypatch) is None
        build(home)  # resume
        assert snapshot(home) == want, f"seed {seed}"
        assert stages(home) == {"indexed": N_UNITS}


def test_crash_between_index_commit_and_progress_mark_does_not_duplicate(tmp_path, full, monkeypatch):
    _, want, _ = full
    home = tmp_path / "h"

    def boom(self, *a, **k):
        raise Crash("killed after the index commit, before the progress mark")
    with monkeypatch.context() as m:
        m.setattr(Progress, "mark_indexed", boom)
        with pytest.raises(Crash):
            build(home)
    with Index(home) as ix:
        assert ix.conn.execute("SELECT count(*) FROM units").fetchone()[0] > 0
    assert "indexed" not in stages(home)
    build(home)
    assert snapshot(home) == want


def test_finished_run_resumes_without_requests(tmp_path, full):
    home = tmp_path / "h"
    build(home)
    t = corpus.transport()
    status = build(home, transport=t)
    assert t.calls == []
    assert status.state == "done" and snapshot(home) == full[1]


def test_stop_event_finishes_current_batch_and_saves(tmp_path, full, monkeypatch):
    home = tmp_path / "h"
    stop = threading.Event()
    added = []
    real_add = Index.add

    def add(self, unit, dps, vecs):
        real_add(self, unit, dps, vecs)
        added.append(unit.unit_id)
        if len(added) == 3:
            stop.set()
    with monkeypatch.context() as m:
        m.setattr(Index, "add", add)
        m.setattr(indexer, "EMBED_GROUP", 1)  # one unit per embedding call
        status = build(home, stop=stop, batch_passages=1000)
    assert status.state == "paused"
    assert 3 <= len(added) < N_UNITS
    # everything embedded was saved: flushed to shards and marked indexed
    with Index(home) as ix:
        assert ix.conn.execute("SELECT count(*) FROM pending_vectors").fetchone()[0] == 0
        stored = {r[0] for r in ix.conn.execute("SELECT unit_id FROM units")}
        shard_rows = ix.conn.execute("SELECT coalesce(sum(rows), 0) FROM shards").fetchone()[0]
        assert shard_rows == ix.conn.execute("SELECT count(*) FROM passages").fetchone()[0]
    assert stored == set(added)
    assert stages(home)["indexed"] == len(added)
    build(home)
    assert snapshot(home) == full[1]


def test_pause_file_stops_the_run_and_is_cleared_at_start(tmp_path, full, monkeypatch):
    home = tmp_path / "h"
    home.mkdir()
    (home / "PAUSE").write_text("")  # stale from an earlier pause: removed when a run starts
    real_add = Index.add
    calls = []

    def add(self, unit, dps, vecs):
        real_add(self, unit, dps, vecs)
        calls.append(unit.unit_id)
        if len(calls) == 2:
            (home / "PAUSE").write_text("")
    with monkeypatch.context() as m:
        m.setattr(Index, "add", add)
        m.setattr(indexer, "EMBED_GROUP", 1)
        status = build(home)
    assert status.state == "paused" and 2 <= len(calls) < N_UNITS
    assert stages(home)["indexed"] == len(calls)
    build(home)
    assert not (home / "PAUSE").exists()
    assert snapshot(home) == full[1]


def test_sigint_once_sets_stop_twice_exits():
    stop = threading.Event()
    handler = indexer.sigint_handler(stop)
    handler(signal.SIGINT, None)
    assert stop.is_set()
    with pytest.raises(KeyboardInterrupt):
        handler(signal.SIGINT, None)


def test_run_installs_and_restores_sigint_handler(tmp_path):
    before = signal.getsignal(signal.SIGINT)
    seen = []
    build(tmp_path / "h", on_status=lambda s: seen.append(signal.getsignal(signal.SIGINT)))
    assert seen and all(h is not before for h in seen)
    assert signal.getsignal(signal.SIGINT) is before


class Clock:
    def __init__(self):
        self.now = 0.0

    def __call__(self):
        return self.now


def _record_flushes(monkeypatch, home):
    """Each flush: (passages added since the last flush, units then marked indexed before it)."""
    log, since = [], [0]
    real_add, real_flush = Index.add, Index.flush_shards

    def add(self, unit, dps, vecs):
        real_add(self, unit, dps, vecs)
        since[0] += len(vecs)

    def flush(self):
        conn = sqlite3.connect(home / "progress.db")
        unmarked = conn.execute("SELECT count(*) FROM units WHERE stage != 'indexed'").fetchone()[0]
        conn.close()
        log.append((since[0], unmarked))
        since[0] = 0
        return real_flush(self)
    monkeypatch.setattr(Index, "add", add)
    monkeypatch.setattr(Index, "flush_shards", flush)
    return log


def test_batch_commits_every_n_passages(tmp_path, monkeypatch):
    home = tmp_path / "h"
    log = _record_flushes(monkeypatch, home)
    build(home, batch_passages=5, clock=Clock())
    assert len(log) >= 4
    assert all(n >= 5 for n, _ in log[:-1])        # never before 5 passages
    assert all(n < 5 + 9 for n, _ in log[:-1])       # and as soon as a unit takes it past 5
    total = sum(n for n, _ in log)
    with Index(home) as ix:
        assert total == ix.conn.execute("SELECT count(*) FROM passages").fetchone()[0]


def test_batch_commits_every_t_seconds(tmp_path, monkeypatch):
    home = tmp_path / "h"
    clock = Clock()
    log = _record_flushes(monkeypatch, home)
    real_add = Index.add
    adds = []

    def add(self, unit, dps, vecs):
        real_add(self, unit, dps, vecs)
        adds.append(unit.unit_id)
        clock.now += 25.0  # each unit "takes" 25 s; batch_seconds defaults to 60
    monkeypatch.setattr(Index, "add", add)
    monkeypatch.setattr(indexer, "EMBED_GROUP", 1)  # one unit per embedding call
    build(home, batch_passages=100000, clock=clock)
    # first unit at t=25 opens the batch; t>=25+60 is reached on the 4th unit
    assert len(log) >= N_UNITS // 4
    assert len(adds) == N_UNITS


def test_progress_marked_only_after_flush(tmp_path, monkeypatch):
    home = tmp_path / "h"
    order = []
    real_flush, real_mark = Index.flush_shards, Progress.mark_indexed

    def flush(self):
        order.append("flush")
        return real_flush(self)

    def mark(self, *a, **k):
        order.append("mark")
        return real_mark(self, *a, **k)
    monkeypatch.setattr(Index, "flush_shards", flush)
    monkeypatch.setattr(Progress, "mark_indexed", mark)
    build(home)
    assert order and order[0] == "flush"
    for i, step in enumerate(order):
        if step == "mark" and order[i - 1] != "mark":
            assert order[i - 1] == "flush"


def test_failed_unit_retried_then_marked_failed_run_continues(tmp_path, full):
    home = tmp_path / "h"
    bad_dl, bad_parse = "FAKEA-2021-01-g1", "FAKEB-2020-01-g2"
    t = corpus.transport(missing_summaries=(bad_dl,))
    status = build(home, transport=t, registry=corpus.registry(FAKEB=(bad_parse,)))
    summary_calls = [c for c in t.calls if c[0].endswith(f"/granules/{bad_dl}/summary")]
    assert len(summary_calls) == 3
    conn = sqlite3.connect(home / "progress.db")
    rows = dict(((r[0]), r[1:]) for r in conn.execute(
        "SELECT unit_id, stage, attempts, last_error FROM units WHERE stage='failed'"))
    conn.close()
    assert set(rows) == {bad_dl, bad_parse}
    assert rows[bad_dl][:2] == ("failed", 3) and "404" in rows[bad_dl][2]
    assert rows[bad_parse][:2] == ("failed", 3) and "cannot parse" in rows[bad_parse][2]
    assert stages(home) == {"indexed": N_UNITS - 2, "failed": 2}
    assert status.state == "incomplete"
    assert any("2 unit" in r for r in status.reasons)
    assert status.counts["FAKEA 2020s"]["failed"] == 1
    assert {(s, u) for s, u, _ in status.errors} == {("FAKEA", bad_dl), ("FAKEB", bad_parse)}
    # the next run gives failed units a fresh chance; fixed now, they index
    build(home)
    assert stages(home) == {"indexed": N_UNITS}
    assert snapshot(home) == full[1]


def test_download_only_then_embed_only(tmp_path, full):
    home = tmp_path / "h"
    status = build(home, only="download")
    assert stages(home) == {"downloaded": N_UNITS}
    with Index(home) as ix:
        assert ix.conn.execute("SELECT count(*) FROM passages").fetchone()[0] == 0
    assert status.counts["FAKEA 2020s"]["downloaded"] == 8

    def offline(url, params, headers=None):
        raise AssertionError("embed-only must not touch the network")
    build(home, only="embed", transport=offline)
    assert stages(home) == {"indexed": N_UNITS}
    assert snapshot(home) == full[1]


def test_download_only_does_not_hold_the_index_lock(tmp_path):
    home = tmp_path / "h"
    configure(home)
    seen = []

    def on_status(s):
        try:
            Index(home).close()
            seen.append("free")
        except index_mod.IndexBusy:
            seen.append("busy")
    build(home, only="download", on_status=on_status)
    assert seen and set(seen) == {"free"}


def test_keep_raw_off_keeps_nothing_on_disk(tmp_path, full):
    home = tmp_path / "h"
    configure(home, keep_raw=0)
    build(home)
    assert not list((home / "raw").rglob("*.gz")) if (home / "raw").exists() else True
    assert stages(home) == {"indexed": N_UNITS}
    assert snapshot(home) == full[1]
    with pytest.raises(ValueError, match="keep_raw"):
        build(home, only="download")


def test_newest_year_first(tmp_path, monkeypatch):
    home = tmp_path / "h"
    years, fetched = [], []
    real_add = Index.add

    def add(self, unit, dps, vecs):
        years.append(unit.date.year)
        real_add(self, unit, dps, vecs)
    monkeypatch.setattr(Index, "add", add)
    t = corpus.transport()

    def spy(url, params, headers=None):
        if "/content/" in url:
            fetched.append(int(url.rsplit("/", 1)[1].split("-")[1]))
        return t(url, params, headers)
    build(home, transport=spy)
    assert years == sorted(years, reverse=True) and len(years) == N_UNITS
    assert fetched == sorted(fetched, reverse=True)
    assert years[0] == 2021 and years[-1] == 2019


def test_unknown_source_is_an_error_before_any_work(tmp_path):
    with pytest.raises(KeyError, match="NOPE"):
        build(tmp_path / "h", sources=["NOPE"])


def test_status_reports_rate_and_recent_errors(tmp_path):
    home = tmp_path / "h"
    p = Progress(home / "progress.db")
    try:
        p.add_listed("S", date(1990, 1, 1), date(1990, 12, 31),
                     [("u1", "pkg", 1990), ("u2", "pkg", 1990), ("u3", "pkg", 1875)], today=date(2026, 1, 1))
        p.mark_downloaded("S", "u1")
        p.mark_indexed([("S", "u1")], passages=120, now=1000.0)
        p.mark_failure("S", "u2", "boom", now=1001.0)
        p.set_started(900.0)
        s = p.status(now=1100.0)
        assert s.counts == {"S 1870s": {"listed": 1, "downloaded": 0, "indexed": 0, "failed": 0},
                            "S 1990s": {"listed": 1, "downloaded": 0, "indexed": 1, "failed": 0}}
        assert s.passages_done == 120
        assert s.passages_per_sec == pytest.approx(120 / 200)  # run is 200 s old (< 10 min)
        assert s.started == 900.0
        assert s.errors == [("S", "u2", "boom")]
        later = p.status(now=900.0 + 3600)
        assert later.passages_per_sec == 0.0  # the batch is older than the 10-minute window
        assert p.is_listed("S", date(1990, 1, 1), date(1990, 12, 31), today=date(2026, 1, 1))
        assert p.is_listed("S", date(1990, 3, 1), date(1990, 6, 30), today=date(2026, 1, 1))
        assert not p.is_listed("S", date(1991, 1, 1), date(1991, 12, 31), today=date(2026, 1, 1))
    finally:
        p.close()


def test_current_year_is_listed_again(tmp_path):
    p = Progress(tmp_path / "progress.db")
    try:
        p.add_listed("S", date(2026, 1, 1), date(2026, 12, 31), [], today=date(2026, 6, 1))
        assert not p.is_listed("S", date(2026, 1, 1), date(2026, 12, 31), today=date(2026, 6, 2))
    finally:
        p.close()


class BreakingEmbedder(FakeEmbedder):
    """Embeds the first `good` calls, then fails every call (the model broke)."""

    def __init__(self, good: int):
        super().__init__(8)
        self.good = good

    def documents(self, texts):
        if len(self.calls) >= self.good:
            self.calls.append(list(texts))
            raise RuntimeError("model broke")
        return super().documents(texts)


def test_embedder_failing_in_a_row_stops_the_run_after_saving(tmp_path, monkeypatch):
    home = tmp_path / "h"
    monkeypatch.setattr(indexer, "EMBED_FAIL_LIMIT", 4)
    monkeypatch.setattr(indexer, "EMBED_GROUP", 1)  # one unit per embedding call
    with pytest.raises(RuntimeError, match="in a row"):
        build(home, embedder=BreakingEmbedder(3), batch_passages=100000)
    # the units embedded before the failures began were saved, not left for next time
    with Index(home) as ix:
        assert ix.conn.execute("SELECT count(*) FROM pending_vectors").fetchone()[0] == 0
    assert stages(home)["indexed"] == 3


class OomEmbedder(FakeEmbedder):
    """Runs out of GPU memory on the calls numbered in `ooms` (from 1); `always` on every call."""

    def __init__(self, ooms=(), always=False, message="MPS backend out of memory (MPS allocated: 12 GB)"):
        super().__init__(8)
        self.ooms, self.always, self.message = set(ooms), always, message
        self.n = 0
        self.cleared = 0

    def clear_cache(self):
        self.cleared += 1

    def documents(self, texts):
        self.n += 1
        if self.always or self.n in self.ooms:
            raise RuntimeError(self.message)
        return super().documents(texts)


def _attempts(home: Path) -> int:
    conn = sqlite3.connect(home / "progress.db")
    try:
        return conn.execute("SELECT coalesce(sum(attempts), 0) FROM units").fetchone()[0]
    finally:
        conn.close()


def test_out_of_memory_clears_the_cache_retries_and_charges_no_unit(tmp_path, full):
    home = tmp_path / "h"
    configure(home, embed_oom_wait="0", embed_oom_retries="3")
    emb = OomEmbedder(ooms=(1, 2, 5, 6))  # two in a row (twice), each cleared by a success
    status = build(home, embedder=emb)
    assert status.state == "done" and _attempts(home) == 0
    assert emb.cleared == 4
    assert snapshot(home) == full[1]


def test_out_of_memory_in_a_row_pauses_the_run_without_charging_units(tmp_path, full):
    home = tmp_path / "h"
    configure(home, embed_oom_wait="0", embed_oom_retries="3")
    emb = OomEmbedder(ooms=(), always=True)
    status = build(home, embedder=emb)
    assert status.state == "paused" and emb.n == 4  # the try and three retries
    assert any("out of memory" in r for r in status.reasons)
    assert _attempts(home) == 0 and "failed" not in stages(home)
    assert build(home).state == "done"  # the next run carries on, units still had all attempts
    assert snapshot(home) == full[1]


def test_out_of_memory_also_matches_cuda_and_other_runtime_errors_still_count(tmp_path):
    home = tmp_path / "h"
    configure(home, embed_oom_wait="0", embed_oom_retries="1")
    cuda = OomEmbedder(always=True, message="CUDA out of memory. Tried to allocate 2.00 GiB")
    assert build(home, embedder=cuda).state == "paused" and _attempts(home) == 0
    other = OomEmbedder(always=True, message="model broke")
    with pytest.raises(RuntimeError, match="in a row"):
        build(tmp_path / "h2", embedder=other)


def test_retry_failed_resets_units_failed_by_out_of_memory(tmp_path, full):
    home = tmp_path / "h"
    assert build(home, only="download").state in ("done", "incomplete")
    conn = sqlite3.connect(home / "progress.db")
    try:
        ids = [r[0] for r in conn.execute("SELECT unit_id FROM units ORDER BY unit_id LIMIT 4")]
        conn.executemany("UPDATE units SET stage='failed', attempts=3, "
                         "last_error='MPS backend out of memory' WHERE unit_id=?", [(i,) for i in ids])
        conn.commit()
    finally:
        conn.close()
    assert set(_failed(home)) == set(ids)
    t = corpus.transport()
    status = build(home, transport=t, retry_failed=True)
    assert status.state == "done" and not _failed(home)
    assert snapshot(home) == full[1]
    assert not [g for g in ids if g in " ".join(_content_calls(t))]  # from their kept raw files


def _units_in_order() -> list[tuple[str, str]]:
    """(source, unit_id) in the order the indexer takes them: newest year, then source, package, unit."""
    return [(s, g) for s, p, g, y in sorted(corpus.all_units(), key=lambda u: (-u[3], u[0], u[1], u[2]))]


def _failed(home: Path) -> dict[str, tuple[int, str]]:
    conn = sqlite3.connect(home / "progress.db")
    try:
        return {u: (a, e) for u, a, e in conn.execute(
            "SELECT unit_id, attempts, last_error FROM units WHERE stage='failed'")}
    finally:
        conn.close()


def test_duplicate_passage_id_fails_the_unit_and_the_run_continues(tmp_path):
    home = tmp_path / "h"
    dup = "FAKEA-2020-01-g1"
    status = build(home, registry=corpus.registry(dup_ids={"FAKEA": (dup,)}))
    failed = _failed(home)
    assert set(failed) == {dup}
    assert failed[dup][0] == 3 and "UNIQUE" in failed[dup][1]
    assert stages(home) == {"indexed": N_UNITS - 1, "failed": 1}
    with Index(home) as ix:
        assert not ix.has_unit("FAKEA", dup)
        assert ix.conn.execute("SELECT count(*) FROM pending_vectors").fetchone()[0] == 0
    assert status.state == "incomplete"


def test_a_cluster_of_bad_units_does_not_stop_the_run(tmp_path, monkeypatch):
    monkeypatch.setattr(corpus, "GRANULES", 10)  # 80 units
    order = _units_in_order()
    bad = order[:30]  # 30 adjacent units: all of 2021, the first year indexed
    assert {u.split("-")[1] for _, u in bad} == {"2021"}
    reg = corpus.registry(split_broken={s: tuple(u for s2, u in bad if s2 == s) for s in corpus.YEARS})
    home = tmp_path / "h"
    status = build(home, registry=reg)
    assert status.state == "incomplete"
    assert stages(home) == {"indexed": len(order) - 30, "failed": 30}
    assert all(a == 3 for a, _ in _failed(home).values())
    # the next run retries them (after any fresh work) and doesn't stop early either
    status = build(home, registry=reg)
    assert status.state == "incomplete"
    assert stages(home) == {"indexed": len(order) - 30, "failed": 30}


def test_failed_units_are_retried_after_fresh_work(tmp_path, full, monkeypatch):
    home = tmp_path / "h"
    bad = tuple(g for s, p, g, y in corpus.all_units() if s == "FAKEA" and y == 2020)
    status = build(home, registry=corpus.registry(split_broken={"FAKEA": bad}), end=date(2020, 12, 31))
    assert status.state == "incomplete" and set(_failed(home)) == set(bad)
    added = []
    real_add = Index.add

    def add(self, unit, dps, vecs):
        added.append(unit.unit_id)
        real_add(self, unit, dps, vecs)
    monkeypatch.setattr(Index, "add", add)
    status = build(home)  # fixed now; 2021 is new work
    fresh = [g for s, p, g, y in corpus.all_units() if y == 2021]
    assert sorted(added[:len(fresh)]) == sorted(fresh)
    assert sorted(added[len(fresh):]) == sorted(bad)
    assert status.state == "done"
    assert snapshot(home) == full[1]


def _content_calls(transport) -> list[str]:
    return [c[0] for c in transport.calls if "/content/" in c[0] or "/summary" in c[0]]


def test_retry_failed_reparses_kept_raw_files_without_downloading(tmp_path, full):
    home = tmp_path / "h"
    bad = tuple(g for s, p, g, y in corpus.all_units() if s == "FAKEA" and y == 2020)
    status = build(home, registry=corpus.registry(split_broken={"FAKEA": bad}), end=date(2020, 12, 31))
    assert status.state == "incomplete" and set(_failed(home)) == set(bad)
    # one failed unit lost its raw files: it is downloaded again
    gone = next((s, p, g) for s, p, g, y in corpus.all_units() if g == bad[0])
    for path in indexer.raw_paths(home, indexer.UnitRef(*gone)):
        path.unlink()
    t = corpus.transport()
    status = build(home, transport=t, retry_failed=True)  # the parser is fixed now
    assert status.state == "done"
    assert snapshot(home) == full[1]
    fetched = " ".join(_content_calls(t))
    assert bad[0] in fetched
    assert not [g for g in bad[1:] if g in fetched]  # reparsed from their raw files


def test_retry_failed_reset_survives_a_pause(tmp_path, full):
    home = tmp_path / "h"
    bad = tuple(g for s, p, g, y in corpus.all_units() if s == "FAKEA" and y == 2020)
    build(home, registry=corpus.registry(split_broken={"FAKEA": bad}))
    assert set(_failed(home)) == set(bad)
    stop = threading.Event()
    stop.set()  # paused straight away: the failed units keep their fresh attempts
    assert build(home, stop=stop, retry_failed=True).state == "paused"
    assert not _failed(home)
    conn = sqlite3.connect(home / "progress.db")
    try:
        rows = conn.execute(f"SELECT stage, attempts FROM units WHERE unit_id IN "
                            f"({','.join('?' * len(bad))})", bad).fetchall()
    finally:
        conn.close()
    assert rows and all(r == ("downloaded", 0) for r in rows)
    t = corpus.transport()
    assert build(home, transport=t).state == "done"  # resumed by a plain run
    assert snapshot(home) == full[1]
    assert not [g for g in bad if g in " ".join(_content_calls(t))]


# ---- govinfo unreachable ------------------------------------------------------------------
class Outage:
    """A transport whose calls numbered first..first+n-1 (from 1) fail with a network error."""

    def __init__(self, inner, first: int, n: int):
        self.inner, self.first, self.n = inner, first, n
        self.count = 0
        self.lock = threading.Lock()

    def __call__(self, url, params, headers=None):
        with self.lock:
            self.count += 1
            down = self.first <= self.count < self.first + self.n
        if down:
            raise ConnectionError("network is down")
        return self.inner(url, params, headers)


def _record_waits(monkeypatch, waits=(0.001, 0.002, 0.004)):
    monkeypatch.setattr(indexer, "OUTAGE_WAITS", waits)
    seen = []
    real = indexer._Run._outage_wait

    def spy(self, seconds):
        seen.append(seconds)
        return real(self, seconds)
    monkeypatch.setattr(indexer._Run, "_outage_wait", spy)
    return seen


def _max_attempts(home: Path) -> int:
    conn = sqlite3.connect(home / "progress.db")
    try:
        return conn.execute("SELECT max(attempts) FROM units").fetchone()[0]
    finally:
        conn.close()


def _logged(home: Path, what: str) -> list[str]:
    conn = sqlite3.connect(home / "progress.db")
    try:
        return [m for (m,) in conn.execute("SELECT message FROM errors WHERE unit_id=?", (what,))]
    finally:
        conn.close()


def test_outage_while_downloading_waits_without_failing_units(tmp_path, full, monkeypatch):
    waits = _record_waits(monkeypatch)
    home = tmp_path / "h"
    # call 20 is among the 2021 downloads; 90 calls is 15 unit attempts of 6 tries each
    status = build(home, transport=Outage(corpus.transport(), 20, 90))
    assert status.state == "done"
    assert stages(home) == {"indexed": N_UNITS}
    assert _max_attempts(home) == 0          # no unit was charged for the outage
    assert len(waits) >= 5 and waits[:3] == [0.001, 0.002, 0.004] and max(waits) == 0.004
    assert _logged(home, "govinfo unreachable")
    assert snapshot(home) == full[1]


def test_outage_while_listing_waits_then_lists(tmp_path, full, monkeypatch):
    waits = _record_waits(monkeypatch)
    home = tmp_path / "h"
    status = build(home, transport=Outage(corpus.transport(), 1, 60))  # from the first listing call
    assert waits and status.state == "done"
    assert stages(home) == {"indexed": N_UNITS} and _max_attempts(home) == 0
    assert snapshot(home) == full[1]


def test_one_unit_answering_500_is_failed_not_an_outage(tmp_path, monkeypatch):
    waits = _record_waits(monkeypatch)
    home = tmp_path / "h"
    bad = "FAKEA-2020-02-g2"
    t = corpus.transport()
    t.routes[f"/content/{bad}.htm"] = Response(500, {}, b"")
    status = build(home, transport=t)
    assert set(_failed(home)) == {bad} and _failed(home)[bad][0] == 3
    assert stages(home) == {"indexed": N_UNITS - 1, "failed": 1}
    assert waits == [] and not _logged(home, "govinfo unreachable")
    assert status.state == "incomplete"


def _guard(seconds: float = 15.0) -> tuple[threading.Event, threading.Timer]:
    """A stop event set after `seconds`: a run that never ends comes back "paused" instead of hanging."""
    stop = threading.Event()
    timer = threading.Timer(seconds, stop.set)
    timer.daemon = True
    timer.start()
    return stop, timer


def test_two_units_answering_500_at_the_end_of_a_year_fail_and_the_run_moves_on(tmp_path, monkeypatch):
    waits = _record_waits(monkeypatch)
    home = tmp_path / "h"
    bad = ("FAKEB-2021-01-g1", "FAKEB-2021-01-g2")  # the last two units of 2021, the first year
    assert [u for _, u in _units_in_order() if "2021" in u][-2:] == list(bad)
    t = corpus.transport()
    for g in bad:
        t.routes[f"/content/{g}.htm"] = Response(500, {}, b"")
    stop, timer = _guard()
    status = build(home, transport=t, stop=stop)
    timer.cancel()
    assert status.state == "incomplete"
    assert set(_failed(home)) == set(bad) and all(a == 3 for a, _ in _failed(home).values())
    assert stages(home) == {"indexed": N_UNITS - 2, "failed": 2}  # 2020 and 2019 indexed
    assert waits == [] and not _logged(home, "govinfo unreachable")
    for g in bad:  # 3 attempts of 6 tries; the probes asked for something else
        assert len([c for c in t.calls if c[0].endswith(f"/content/{g}.htm")]) == 18


def test_listing_answering_503_for_good_is_skipped_and_the_run_moves_on(tmp_path, full, monkeypatch):
    waits = _record_waits(monkeypatch)
    home = tmp_path / "h"
    route = "/published/2020-01-01/2020-12-31"  # FAKEA's and FAKEB's 2020 listings
    t = corpus.transport()
    good = t.routes[route]
    t.routes[route] = Response(503, {}, b"")
    stop, timer = _guard()
    status = build(home, transport=t, stop=stop)
    timer.cancel()
    assert status.state == "incomplete"
    assert any("FAKEA" in r and "2020-01-01..2020-12-31" in r and "listing" in r for r in status.reasons)
    assert any("FAKEB" in r and "2020-01-01..2020-12-31" in r for r in status.reasons)
    assert stages(home) == {"indexed": N_UNITS - 6}  # 2021 and 2019 indexed; 2020 never listed
    for name in SOURCES:  # MAX_ATTEMPTS listings of 6 tries each
        assert len([c for c in t.calls if c[0].endswith(route) and c[1]["collection"] == name]) == 18
    assert waits == [] and not _logged(home, "govinfo unreachable")
    t.routes[route] = good
    status = build(home, transport=t)
    assert status.state == "done"
    assert snapshot(home) == full[1]


def test_outage_at_the_end_of_a_year_charges_nothing(tmp_path, full, monkeypatch):
    waits = _record_waits(monkeypatch)
    home = tmp_path / "h"
    # calls 1-5 list 2021, 6-17 fetch its six units: the outage starts at its last two
    status = build(home, transport=Outage(corpus.transport(), 14, 36))
    assert waits and status.state == "done"
    assert stages(home) == {"indexed": N_UNITS} and _max_attempts(home) == 0
    assert _logged(home, "govinfo unreachable")
    assert snapshot(home) == full[1]


def test_stop_during_an_outage_wait_returns_promptly(tmp_path, full, monkeypatch):
    monkeypatch.setattr(indexer, "OUTAGE_WAITS", (600.0,))
    home = tmp_path / "h"
    stop = threading.Event()
    threading.Timer(0.5, stop.set).start()
    began = time.monotonic()
    status = build(home, transport=Outage(corpus.transport(), 20, 10 ** 9), stop=stop)
    assert time.monotonic() - began < 5
    assert status.state == "paused" and "failed" not in stages(home) and _max_attempts(home) == 0
    build(home)
    assert snapshot(home) == full[1]


def test_listing_refused_makes_the_run_incomplete(tmp_path, full):
    home = tmp_path / "h"
    t = corpus.transport()
    del t.routes["/published/2020-01-01/2020-12-31"]  # answers 404
    status = build(home, transport=t)
    assert status.state == "incomplete"
    assert any("FAKEA" in r and "2020-01-01..2020-12-31" in r and "listing" in r for r in status.reasons)
    assert any("FAKEB" in r and "2020" in r for r in status.reasons)
    assert "FAKEB 2020s" in status.counts  # 2021 indexed
    assert stages(home) == {"indexed": N_UNITS - 6}  # 2020: 4 FAKEA + 2 FAKEB never listed
    status = build(home)
    assert status.state == "done" and status.reasons == []
    assert snapshot(home) == full[1]


# ---- pausing never hangs ------------------------------------------------------------------
def test_stop_during_a_long_retry_after_returns_promptly_and_resumes(tmp_path, full):
    home = tmp_path / "h"
    stop = threading.Event()
    inner = corpus.transport()
    target = "/content/FAKEA-2021-01-g1.htm"

    def slow(url, params, headers=None):
        if url.endswith(target):
            threading.Timer(0.3, stop.set).start()
            return Response(429, {"Retry-After": "3600"}, b"")
        return inner(url, params, headers)
    began = time.monotonic()
    status = build(home, client=GovInfo("k", transport=slow), stop=stop)  # real clock and sleep
    assert time.monotonic() - began < 5
    assert status.state == "paused"
    assert "failed" not in stages(home) and _max_attempts(home) == 0
    build(home)  # the next run resumes the unit
    assert stages(home) == {"indexed": N_UNITS}
    assert snapshot(home) == full[1]


def test_graceful_stop_does_not_wait_for_a_stuck_download(tmp_path, full, monkeypatch):
    monkeypatch.setattr(indexer, "JOIN_TIMEOUT", 0.5)
    home = tmp_path / "h"
    stop = threading.Event()
    release = threading.Event()
    inner = corpus.transport()

    def stuck(url, params, headers=None):
        if url.endswith("/content/FAKEA-2021-01-g2.htm"):
            stop.set()
            release.wait(30)  # a request that hangs (no Retry-After to interrupt)
        return inner(url, params, headers)
    began = time.monotonic()
    status = build(home, client=GovInfo("k", transport=stuck), stop=stop)
    assert time.monotonic() - began < 5
    assert status.state == "paused"
    release.set()
    for t in threading.enumerate():
        if t.name == "crecsearch-download":
            t.join(10)
    build(home)
    assert stages(home) == {"indexed": N_UNITS}
    assert snapshot(home) == full[1]


def test_relist_years_lists_a_finished_year_again(tmp_path):
    """A year listed after it ended is never listed again, unless named in relist_years."""
    home = tmp_path / "h"
    build(home)

    def listing_calls(t, year):
        return [c for c in t.calls if c[0].endswith(f"/published/{year}-01-01/{year}-12-31")]

    t = corpus.transport()
    build(home, transport=t)
    assert listing_calls(t, 2020) == [] and listing_calls(t, 2021) == []

    t = corpus.transport()
    configure(home, batch_passages=7)
    status = run(home, corpus.client(t), FakeEmbedder(8), sources=SOURCES, start=corpus.START,
                 end=corpus.END, stop=threading.Event(), registry=corpus.registry(),
                 relist_years={2020})
    assert status.state == "done"
    assert len(listing_calls(t, 2020)) == 2 and listing_calls(t, 2019) == []
    assert stages(home) == {"indexed": N_UNITS}  # known units keep their stage


def test_outage_probe_query_uses_an_index(tmp_path):
    # M13: `fetched` (the outage probe) must not scan all of a source's units
    from crecsearch.progress import Progress
    with Progress(tmp_path / "progress.db") as p:
        plan = p.conn.execute("EXPLAIN QUERY PLAN " + p.FETCHED_SQL, ("S", "indexed", 3)).fetchall()
        text = " ".join(str(r[-1]) for r in plan)
        assert "units_fetched" in text and "TEMP B-TREE" not in text, text  # read in index order
        now = 100.0
        for i, stage in enumerate(["indexed", "downloaded", "listed", "indexed"]):
            p.conn.execute("INSERT INTO units VALUES ('S', ?, 'P', 2000, ?, 0, NULL, ?)",
                           (f"u{i}", stage, now + i))
        assert p.fetched("S", 2) == [("P", "u3"), ("P", "u1")]  # latest first, listed skipped
        assert p.fetched("S", 9) == [("P", "u3"), ("P", "u1"), ("P", "u0")]


# ---- parallel downloads (download_workers) -----------------------------------------------
class Concurrency:
    """A transport whose content requests take `delay` seconds, counting how many are in
    flight at once."""

    def __init__(self, inner, delay: float = 0.05, on_content=None):
        self.inner, self.delay, self.on_content = inner, delay, on_content
        self.lock = threading.Lock()
        self.active = self.peak = self.content = 0

    def __call__(self, url, params, headers=None):
        if "/content/" not in url:
            return self.inner(url, params, headers)
        with self.lock:
            self.active += 1
            self.content += 1
            self.peak = max(self.peak, self.active)
            n = self.content
        try:
            if self.on_content is not None:
                self.on_content(n, url)
            time.sleep(self.delay)
            return self.inner(url, params, headers)
        finally:
            with self.lock:
                self.active -= 1


@pytest.mark.parametrize("workers", [1, 3])
def test_download_workers_overlap_downloads(tmp_path, full, workers):
    home = tmp_path / "h"
    configure(home, download_workers=workers, download_adaptive=0)  # (adaptive: see below)
    t = Concurrency(corpus.transport())
    status = build(home, transport=t)
    assert status.state == "done"
    assert t.peak == workers  # never more than the setting, and as many as it allows
    assert snapshot(home) == full[1]


def test_pause_during_parallel_downloads_is_prompt_and_resumable(tmp_path, full):
    home = tmp_path / "h"
    configure(home, download_workers=4)

    def pause_at_the_fifth(n, url):
        if n == 5:
            (home / "PAUSE").write_text("")
    t = Concurrency(corpus.transport(), delay=0.3, on_content=pause_at_the_fifth)
    began = time.monotonic()
    status = build(home, transport=t)
    assert time.monotonic() - began < 3
    assert status.state == "paused"
    got = stages(home)
    assert set(got) <= {"listed", "downloaded", "indexed"} and got.get("listed")
    assert _max_attempts(home) == 0  # nothing charged for the pause
    assert not list(home.rglob("*.tmp"))  # no half-written raw file
    status = build(home)
    assert status.state == "done" and stages(home) == {"indexed": N_UNITS}
    assert snapshot(home) == full[1]


def test_a_hung_unit_in_one_worker_does_not_stall_the_others(tmp_path, full):
    home = tmp_path / "h"
    configure(home, download_workers=2)
    release = threading.Event()
    inner = corpus.transport()
    hung = "/content/FAKEA-2021-01-g1.htm"
    year_2021 = [u for _, u in _units_in_order() if "2021" in u]

    def transport(url, params, headers=None):
        if url.endswith(hung):
            release.wait(20)
        return inner(url, params, headers)
    out = {}
    runner = threading.Thread(target=lambda: out.setdefault("status", build(home, transport=transport)))
    runner.start()
    others = {f"/content/{u}.htm" for u in year_2021} - {hung}
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline and not others <= {
            c[0][len(corpus.BASE):] for c in list(inner.calls)}:
        time.sleep(0.02)
    done_while_hung = others <= {c[0][len(corpus.BASE):] for c in list(inner.calls)}
    release.set()
    runner.join(30)
    assert done_while_hung  # the other worker downloaded the rest of the year meanwhile
    assert out["status"].state == "done"
    assert snapshot(home) == full[1]


def test_rate_limit_respected_across_download_workers(tmp_path, full, monkeypatch):
    from crecsearch import govinfo
    monkeypatch.setattr(govinfo, "LIMITS", ((0.1, 5),))  # 80%: 4 requests per 0.1 s
    home = tmp_path / "h"
    configure(home, download_workers=4)
    inner = corpus.transport()
    stamps = []
    lock = threading.Lock()

    def transport(url, params, headers=None):
        with lock:
            stamps.append(time.monotonic())
        return inner(url, params, headers)
    status = build(home, client=GovInfo("k", transport=transport))  # real clock and sleep
    assert status.state == "done"
    stamps.sort()
    assert all(stamps[i + 4] - stamps[i] >= 0.1 - 0.005 for i in range(len(stamps) - 4))
    assert snapshot(home) == full[1]


# ---- parallel downloads and govinfo outages ------------------------------------------------
class _Down:
    """A transport failing every call with a network error while `down` is set, except calls
    made on a thread marked exempt."""

    def __init__(self, inner):
        self.inner = inner
        self.down = threading.Event()
        self.exempt = threading.local()
        self.started = False

    def start(self) -> None:
        """Go down, the first time only."""
        if not self.started:
            self.started = True
            self.down.set()

    def __call__(self, url, params, headers=None):
        if self.down.is_set() and not getattr(self.exempt, "on", False):
            raise ConnectionError("network is down")
        return self.inner(url, params, headers)


def _end_outage_at_first_wait(monkeypatch, t: _Down, before=lambda: None):
    monkeypatch.setattr(indexer, "OUTAGE_WAITS", (0.001,))
    real = indexer._Run._outage_wait

    def wait(self, seconds):
        before()
        t.down.clear()
        return real(self, seconds)
    monkeypatch.setattr(indexer._Run, "_outage_wait", wait)


def test_outage_with_units_in_flight_charges_no_unit(tmp_path, monkeypatch):
    # with 4 workers, the 5th held failure settles while 3 more units are in flight; they fail
    # during the outage but are recorded after it: govinfo's failures, not theirs
    monkeypatch.setattr(corpus, "GRANULES", 4)  # 12 units in 2021
    home = tmp_path / "h"
    configure(home, download_workers=4)
    t = _Down(corpus.transport())
    lock = threading.Lock()
    failed = [0]
    real_fetch = indexer._Run._fetch

    def fetch(self, item):
        t.start()  # from the first download on
        try:
            return real_fetch(self, item)
        except Exception:
            with lock:
                failed[0] += 1
            raise
    monkeypatch.setattr(indexer._Run, "_fetch", fetch)

    def in_flight_failed():  # the 5 held and the 3 in flight have all failed
        deadline = time.monotonic() + 5
        while failed[0] < 8 and time.monotonic() < deadline:
            time.sleep(0.01)
        time.sleep(0.1)  # (their results handed over)
    _end_outage_at_first_wait(monkeypatch, t, in_flight_failed)
    stop, timer = _guard()
    status = build(home, client=corpus.client(t), stop=stop)
    timer.cancel()
    assert failed[0] >= 8
    assert status.state == "done"
    assert stages(home) == {"indexed": len(corpus.all_units())}
    assert _max_attempts(home) == 0


def test_an_old_long_download_finishing_after_failures_does_not_charge_them(tmp_path, monkeypatch):
    # X was handed out before govinfo went down; three units fail, then X's transfer (begun
    # before) finishes: no proof govinfo answers after they failed. More failures make it an
    # outage, which charges nobody.
    home = tmp_path / "h"
    configure(home, download_workers=2)
    year_2021 = [u for _, u in _units_in_order() if "2021" in u]
    x = year_2021[0]
    t = _Down(corpus.transport())
    x_go, x_recorded = threading.Event(), threading.Event()
    real_fetch, real_record = indexer._Run._fetch, indexer._Run._record

    def fetch(self, item):
        t.start()
        if item.unit_id == x and not x_recorded.is_set():
            assert x_go.wait(10)
            t.exempt.on = True  # its transfer began before the outage
            try:
                return real_fetch(self, item)
            finally:
                t.exempt.on = False
        if x_go.is_set() and not x_recorded.is_set():
            assert x_recorded.wait(10)  # fail after X is recorded
        return real_fetch(self, item)

    def record(self, item, raw, exc):
        out = real_record(self, item, raw, exc)
        if item.unit_id == x and exc is None:
            x_recorded.set()
        elif len(self.held) >= 3:
            x_go.set()
        return out
    monkeypatch.setattr(indexer._Run, "_fetch", fetch)
    monkeypatch.setattr(indexer._Run, "_record", record)
    _end_outage_at_first_wait(monkeypatch, t)
    stop, timer = _guard()
    status = build(home, client=corpus.client(t), stop=stop)
    timer.cancel()
    assert x_recorded.is_set()
    assert status.state == "done"
    assert stages(home) == {"indexed": N_UNITS}
    assert _max_attempts(home) == 0


@pytest.mark.parametrize("workers", [2, 4])
def test_one_unit_failing_for_good_is_failed_with_parallel_workers(tmp_path, monkeypatch, workers):
    waits = _record_waits(monkeypatch)
    home = tmp_path / "h"
    configure(home, download_workers=workers)
    bad = "FAKEA-2021-01-g1"  # the first unit of the first year: others are in flight with it
    t = corpus.transport()
    t.routes[f"/content/{bad}.htm"] = Response(503, {}, b"")
    stop, timer = _guard()
    status = build(home, transport=t, stop=stop)
    timer.cancel()
    assert status.state == "incomplete"
    assert set(_failed(home)) == {bad} and _failed(home)[bad][0] == 3
    assert stages(home) == {"indexed": N_UNITS - 1, "failed": 1}
    assert waits == [] and not _logged(home, "govinfo unreachable")
    assert _max_attempts(home) == 3


# ---- adaptive download concurrency ---------------------------------------------------------
class Scaled:
    """A clock running `factor` times faster than real time once released (frozen before)."""

    def __init__(self, factor: float, released: bool = True):
        self.factor = factor
        self.t0 = time.monotonic()
        self.frozen_at = 1000.0
        self.released = threading.Event()
        if released:
            self.released.set()

    def release(self) -> None:
        self.t0 = time.monotonic()
        self.released.set()

    def __call__(self) -> float:
        if not self.released.is_set():
            return self.frozen_at
        return self.frozen_at + (time.monotonic() - self.t0) * self.factor


class Link:
    """Content requests share `slots` connections' worth of bandwidth: each takes `latency`
    seconds once it has a slot and waits for one otherwise, so throughput grows with the
    downloads in flight up to `slots` and is flat past it (the knee). Bodies are padded to
    `size` bytes (download-only runs: nothing parses them). Counts content requests in flight."""

    def __init__(self, inner, *, slots: int = 100, latency: float = 0.05, size: int = 20_000,
                 answer=None):
        self.inner, self.latency, self.size, self.answer = inner, latency, size, answer
        self.slots = threading.Semaphore(slots)
        self.lock = threading.Lock()
        self.active = self.peak = self.content = 0

    def __call__(self, url, params, headers=None):
        if "/content/" not in url:
            return self.inner(url, params, headers)
        with self.lock:
            self.active += 1
            self.content += 1
            self.peak = max(self.peak, self.active)
            n = self.content
        try:
            if self.answer is not None:
                special = self.answer(n, url)
                if special is not None:
                    return special
            with self.slots:
                time.sleep(self.latency)
            r = self.inner(url, params, headers)
            return Response(r.status, r.headers, r.body.ljust(self.size))
        finally:
            with self.lock:
                self.active -= 1


def _record_counts(monkeypatch) -> list[tuple[int, str]]:
    """Every change of the download count: (new count, reason)."""
    from crecsearch import adaptive
    seen = []
    real = adaptive.Concurrency._change

    def change(self, new, reason):
        seen.append((new, reason))
        return real(self, new, reason)
    monkeypatch.setattr(adaptive.Concurrency, "_change", change)
    return seen


def _meta(home: Path, name: str):
    conn = sqlite3.connect(home / "progress.db")
    try:
        row = conn.execute("SELECT value FROM meta WHERE name=?", (name,)).fetchone()
        return row[0] if row else None
    finally:
        conn.close()


def test_adaptive_downloads_ramp_up_to_the_links_knee(tmp_path, monkeypatch):
    monkeypatch.setattr(corpus, "GRANULES", 100)  # FAKEB: 100 units a year
    counts = _record_counts(monkeypatch)
    home = tmp_path / "h"
    configure(home, download_workers=2, download_min=1, download_check_seconds=10,
              download_hold_checks=100, download_gain_pct=20)
    t = Link(corpus.transport(), slots=4, latency=0.1)
    stop, timer = _guard(60)
    status = build(home, client=corpus.client(t), only="download", sources=["FAKEB"],
                   clock=Scaled(20), stop=stop)  # a check every 0.5 s
    timer.cancel()
    assert status.state == "done" and stages(home) == {"downloaded": 200}
    grown = [n for n, _ in counts]
    assert grown and max(grown) >= 4      # 2 -> 3 -> 4 while each step paid
    assert max(grown) <= 5                # the link's knee is 4: one probe past it at most
    assert t.peak <= max(grown)
    downloads = indexer.Progress(home / "progress.db").status().downloads
    assert downloads["workers"] in (3, 4, 5) and downloads["mbps"] > 0
    assert downloads["adaptive"] is True and downloads["ceiling"] is None


def test_adaptive_off_downloads_with_fixed_workers(tmp_path, monkeypatch):
    monkeypatch.setattr(corpus, "GRANULES", 30)
    counts = _record_counts(monkeypatch)
    home = tmp_path / "h"
    configure(home, download_workers=3, download_adaptive=0, download_check_seconds=10)

    def slow_down_once(n, url):
        return Response(429, {"Retry-After": "0"}, b"") if n == 1 else None
    t = Link(corpus.transport(), latency=0.02, answer=slow_down_once)
    status = build(home, client=corpus.client(t), only="download", sources=["FAKEB"],
                   clock=Scaled(100))
    assert status.state == "done"
    assert counts == [] and t.peak == 3
    assert _meta(home, "download_ceiling") is None
    downloads = indexer.Progress(home / "progress.db").status().downloads
    assert downloads["workers"] == 3 and downloads["adaptive"] is False


def test_a_slow_down_reply_at_n_sets_a_ceiling_the_count_never_reaches_again(tmp_path, monkeypatch):
    monkeypatch.setattr(corpus, "GRANULES", 40)
    counts = _record_counts(monkeypatch)
    home = tmp_path / "h"
    configure(home, download_workers=4, download_min=1, download_check_seconds=10,
              download_hold_checks=1)
    clock = Scaled(40, released=False)  # no check before govinfo's reply: the count is 4

    def slow_down_first(n, url):
        if n == 1:
            clock.release()
            return Response(429, {"Retry-After": "0"}, b"")
        return None
    t = Link(corpus.transport(), latency=0.02, answer=slow_down_first)  # more would pay
    status = build(home, client=corpus.client(t), only="download", sources=["FAKEB"], clock=clock)
    assert status.state == "done" and _max_attempts(home) == 0
    cut = [i for i, (n, why) in enumerate(counts) if "slow down" in why]
    assert cut and counts[cut[0]][0] == 3
    assert all(n <= 3 for n, _ in counts[cut[0]:])
    assert float(_meta(home, "download_ceiling")) == 3.5
    # a resumed run remembers it: starts at 3 at most and never reaches 4
    counts.clear()
    monkeypatch.setattr(corpus, "GRANULES", 80)  # more units to download
    t = Link(corpus.transport(), latency=0.02)
    with sqlite3.connect(home / "progress.db") as conn:
        conn.execute("DELETE FROM listings")  # list again, finding the new units
    status = build(home, client=corpus.client(t), only="download", sources=["FAKEB"],
                   clock=Scaled(40))
    assert status.state == "done"
    assert t.peak <= 3 and all(n <= 3 for n, _ in counts)
    assert indexer.Progress(home / "progress.db").status().downloads["ceiling"] == 3.5


def test_halves_downloads_on_network_errors_without_charging_units(tmp_path, monkeypatch):
    monkeypatch.setattr(corpus, "GRANULES", 30)
    counts = _record_counts(monkeypatch)
    home = tmp_path / "h"
    configure(home, download_workers=8, download_min=2, download_check_seconds=10)
    clock = Scaled(1000, released=False)

    def flaky(n, url):
        if n <= 3:
            raise ConnectionError("timed out")
        if n == 4:
            clock.release()
        return None
    t = Link(corpus.transport(), latency=0.02, answer=flaky)
    status = build(home, client=corpus.client(t), only="download", sources=["FAKEB"], clock=clock)
    assert status.state == "done" and _max_attempts(home) == 0
    assert counts and counts[0][0] == 4 and "network errors" in counts[0][1]


def test_pause_during_a_concurrency_change_is_prompt_and_resumable(tmp_path, full, monkeypatch):
    # govinfo asks to slow down while 4 long downloads are in flight: the count drops to 3, so
    # nothing is handed out until one ends; a pause then does not wait for them
    from crecsearch import adaptive
    home = tmp_path / "h"
    configure(home, download_workers=4)
    real = adaptive.Concurrency._change
    paused = []

    def change(self, new, reason):
        real(self, new, reason)
        (home / "PAUSE").write_text("")
        paused.append(time.monotonic())
    monkeypatch.setattr(adaptive.Concurrency, "_change", change)
    release = threading.Event()

    def answer(n, url):
        if n == 1:
            return Response(429, {"Retry-After": "0"}, b"")
        release.wait(20)  # a long download
        return None
    inner = corpus.transport()
    t = Link(inner, latency=0.0, answer=answer)
    t.size = 0
    try:
        status = build(home, transport=t)
        ended = time.monotonic()
    finally:
        release.set()
    assert status.state == "paused" and paused and ended - paused[0] < 2
    assert _max_attempts(home) == 0 and not list(home.rglob("*.tmp"))
    status = build(home)
    assert status.state == "done" and stages(home) == {"indexed": N_UNITS}
    assert snapshot(home) == full[1]
