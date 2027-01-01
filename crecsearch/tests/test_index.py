from __future__ import annotations

import os
import re
import sqlite3
from datetime import date

import numpy as np
import pytest

from crecsearch import index as index_mod
from crecsearch import table as table_mod
from crecsearch.config import DEFAULTS, Config
from crecsearch.index import Index, IndexFilters, IndexMissing, ReadOnlyIndex, swap_in
from crecsearch.testing import factories as f

ALL = IndexFilters()


def add(ix: Index, u, *debate_texts, seed: int = 0, dims: int = 8) -> dict[str, np.ndarray]:
    """Add a unit; returns {passage_id: vector} for checking shards later."""
    u, dps = f.unit_with(u, *debate_texts)
    vecs = f.vectors_for(dps, dims=dims, seed=seed)
    ix.add(u, dps, vecs)
    pids = [p.passage_id for _, ps in dps for p in ps]
    return dict(zip(pids, vecs))


def shard_map(ix: Index, sources=None, year_from=None, year_to=None) -> dict[str, np.ndarray]:
    """{passage_id: vector} for every committed shard row; checks rows and ids line up."""
    out = {}
    for mat, ids in ix.vectors(sources, year_from, year_to):
        assert mat.shape[0] == ids.shape[0]
        by_id = {p_rowid: row for p_rowid, row in zip(ids.tolist(), mat)}
        for rowid, p in zip(ids.tolist(), ix.passages(ids.tolist())):
            out[p.passage_id] = np.array(by_id[rowid])
        assert len(ix.passages(ids.tolist())) == len(ids)  # no vector without its passage
    return out


def same(a: dict, b: dict) -> bool:
    return a.keys() == b.keys() and all(np.array_equal(a[k], b[k]) for k in a)


@pytest.fixture
def ix(tmp_path):
    index = Index(tmp_path / "home")
    yield index
    index.close()


def test_add_then_query_by_fts(ix):
    add(ix, f.unit("U1"), ["The Fourteenth Amendment and equal protection", "tariff on wool"])
    add(ix, f.unit("U2"), ["railroads and rates"], seed=1)
    hits = ix.fts(["amendments"], ALL, 10)  # porter stemming
    assert len(hits) == 1
    rowid, score = hits[0]
    assert isinstance(rowid, int) and isinstance(score, float)
    [p] = ix.passages([rowid])
    assert p.passage_id == "U1-d0-p0"
    assert p.text == "The Fourteenth Amendment and equal protection"
    both = ix.fts(["tariff", "railroads"], ALL, 10)
    assert len(both) == 2
    assert ix.fts([], ALL, 10) == []


def test_fts_ranks_better_match_higher(ix):
    add(ix, f.unit("U1"), ["wool wool wool tariff", "a passage that mentions wool once among many other words here"])
    hits = ix.fts(["wool"], ALL, 10)
    texts = [p.text for p in ix.passages([h[0] for h in hits])]
    assert texts[0] == "wool wool wool tariff"
    assert hits[0][1] > hits[1][1]


def test_fts_filters_years_chambers_sources(ix):
    add(ix, f.unit("A", day=date(1900, 1, 2), chamber="house", source="CRECB-scanned",
                   edition="bound"), ["silver coinage"])
    add(ix, f.unit("B", day=date(1950, 1, 2), chamber="senate", source="CRECB-digital",
                   edition="bound"), ["silver coinage"], seed=1)
    add(ix, f.unit("C", day=date(2020, 1, 2), chamber="senate"), ["silver coinage"], seed=2)

    def units(flt):
        return sorted(p.passage_id[0] for p in ix.passages([r for r, _ in ix.fts(["silver"], flt, 10)]))

    assert units(ALL) == ["A", "B", "C"]
    assert units(IndexFilters(year_from=1940)) == ["B", "C"]
    assert units(IndexFilters(year_to=1950)) == ["A", "B"]
    assert units(IndexFilters(chambers={"senate"})) == ["B", "C"]
    assert units(IndexFilters(sources={"CRECB-scanned", "CREC"})) == ["A", "C"]
    assert units(IndexFilters(year_from=1940, chambers={"house"})) == []
    assert len(ix.fts(["silver"], ALL, 2)) == 2


@pytest.mark.parametrize("term", ['"', "*", "AND", "NEAR(x y)", "(", "§ 1983", "42 U.S.C.", "🙂",
                                  "x" * 5000, 'a"b', "OR", "-", "^", "col:val"])
def test_fts_odd_terms_are_plain_words(ix, term):
    add(ix, f.unit("U1"), ["42 U.S.C. § 1983 and NEAR the AND gate"])
    ix.fts([term], ALL, 10)  # no exception
    ix.fts([term, "gate", term], ALL, 10)


def test_fts_many_terms(ix):
    add(ix, f.unit("U1"), ["word17 appears"])
    assert len(ix.fts([f"word{i}" for i in range(3000)], ALL, 10)) == 1


def test_passages_and_debate_round_trip(ix):
    u, dps = f.unit_with(f.unit("U1", scanned=True, pages=None), ["one", "two", "three"], ["four"])
    ix.add(u, dps, f.vectors_for(dps))
    d, got_unit, ps = ix.debate("U1-d0")
    assert d == dps[0][0]
    assert got_unit == u
    assert ps == dps[0][1]
    rowids = [r for r, _ in ix.fts(["four", "two"], ALL, 10)]
    assert {p.passage_id for p in ix.passages(rowids)} == {"U1-d0-p1", "U1-d1-p0"}
    # order follows the ids given, unknown ids are skipped
    got = ix.passages(list(reversed(rowids)) + [99999])
    assert [p.passage_id for p in got] == [p.passage_id for p in reversed(ix.passages(rowids))]
    with pytest.raises(KeyError):
        ix.debate("nope")


def test_vectors_only_committed_until_flush(ix):
    add(ix, f.unit("U1"), ["one", "two"])
    assert list(ix.vectors(None, None, None)) == []
    ix.flush_shards()
    [(mat, ids)] = list(ix.vectors(None, None, None))
    assert mat.dtype == np.int8 and ids.dtype == np.int64
    assert mat.shape == (2, 8)
    assert isinstance(mat, np.memmap)


def test_vectors_filtered_by_year_and_source(ix):
    expect = {}
    expect.update(add(ix, f.unit("A", day=date(1900, 5, 1), source="CRECB-scanned",
                                 edition="bound"), ["a1", "a2"], seed=1))
    expect.update(add(ix, f.unit("B", day=date(1901, 5, 1), source="CRECB-scanned",
                                 edition="bound"), ["b1"], seed=2))
    ix.flush_shards()
    expect.update(add(ix, f.unit("A2", day=date(1900, 6, 1), source="CRECB-scanned",
                                 edition="bound"), ["a3"], seed=3))  # appended to existing shard
    expect.update(add(ix, f.unit("C", day=date(2001, 5, 1)), ["c1", "c2", "c3"], seed=4))
    ix.flush_shards()
    assert same(shard_map(ix), expect)
    assert set(shard_map(ix, {"CREC"})) == {"C-d0-p0", "C-d0-p1", "C-d0-p2"}
    assert set(shard_map(ix, None, 1900, 1900)) == {"A-d0-p0", "A-d0-p1", "A2-d0-p0"}
    assert set(shard_map(ix, {"CRECB-scanned"}, 1901, None)) == {"B-d0-p0"}
    assert set(shard_map(ix, None, None, 1901)) == {"A-d0-p0", "A-d0-p1", "A2-d0-p0", "B-d0-p0"}
    assert (ix.home / "vectors" / "CRECB-scanned" / "1900.npy").exists()
    assert (ix.home / "vectors" / "CRECB-scanned" / "1900.ids.npy").exists()
    assert not list((ix.home / "vectors").rglob("*.tmp"))


def test_coverage(ix):
    add(ix, f.unit("A", day=date(1900, 5, 1), source="CRECB-scanned", edition="bound"), ["a", "b"])
    add(ix, f.unit("B", day=date(1900, 6, 1), source="CRECB-scanned", edition="bound"), ["c"])
    add(ix, f.unit("C", day=date(2001, 5, 1)), ["d"])
    assert ix.coverage() == {"CRECB-scanned": {1900: 3}, "CREC": {2001: 1}}


def _counts(ix: Index) -> dict[str, int]:
    return {t: ix.conn.execute(f"SELECT count(*) FROM {t}").fetchone()[0]
            for t in ("units", "debates", "passages")}


def test_remove_source_leaves_others_untouched(ix):
    keep = add(ix, f.unit("K", day=date(2001, 1, 1)), ["silver coinage", "gold"], ["more silver"])
    add(ix, f.unit("R", day=date(2001, 1, 1), source="OTHER"), ["silver mines"], seed=1)
    add(ix, f.unit("R2", day=date(1990, 1, 1), source="OTHER"), ["silver again"], seed=2)
    ix.flush_shards()
    crec = IndexFilters(sources={"CREC"})
    hits_before = sorted(r for r, _ in ix.fts(["silver"], crec, 10))
    assert len(hits_before) == 2
    ix.remove_source("OTHER")
    assert _counts(ix) == {"units": 1, "debates": 2, "passages": 3}
    # same passages found (BM25 scores shift with corpus statistics, so compare rowids)
    assert sorted(r for r, _ in ix.fts(["silver"], crec, 10)) == hits_before
    assert {p.source for p in ix.passages([r for r, _ in ix.fts(["silver"], ALL, 10)])} == {"CREC"}
    assert same(shard_map(ix), keep)
    assert ix.coverage() == {"CREC": {2001: 3}}
    assert not (ix.home / "vectors" / "OTHER" / "2001.npy").exists()
    # the FTS index is consistent with its content table
    ix.conn.execute("INSERT INTO passages_fts(passages_fts, rank) VALUES('integrity-check', 1)")


def test_remove_passages_keeps_the_rest_of_their_unit(ix):
    all_ = add(ix, f.unit("K", day=date(2001, 1, 1)), ["silver coinage", "gold"], ["more silver"])
    all_.update(add(ix, f.unit("L", day=date(2002, 1, 1)), ["silver mines"], seed=1))
    ix.flush_shards()
    add(ix, f.unit("P", day=date(2001, 5, 1)), ["silver pending"], seed=2)
    ids = {r[1]: r[0] for r in ix.conn.execute("SELECT id, text FROM passages")}
    gone = [ids["silver coinage"], ids["more silver"], ids["silver pending"]]
    assert ix.remove_passages(gone) == 3
    ix.flush_shards()
    left = {r[0]: r[1] for r in ix.conn.execute("SELECT text, passage_id FROM passages")}
    assert set(left) == {"gold", "silver mines"}
    assert same(shard_map(ix), {p: all_[p] for p in left.values()})
    assert _counts(ix) == {"units": 3, "debates": 2, "passages": 2}  # a unit emptied is still known
    assert {p.text for p in ix.passages([r for r, _ in ix.fts(["silver"], ALL, 10)])} == {"silver mines"}
    ix.conn.execute("INSERT INTO passages_fts(passages_fts, rank) VALUES('integrity-check', 1)")
    assert ix.remove_passages(gone) == 0 and ix.remove_passages([]) == 0


def test_remove_source_year_range(ix):
    expect = {}
    for i, year in enumerate((1990, 1991, 1992, 1993)):
        got = add(ix, f.unit(f"U{year}", day=date(year, 1, 1)), [f"text {year}"], seed=i)
        if year in (1990, 1993):
            expect.update(got)
    ix.flush_shards()
    add(ix, f.unit("PENDING", day=date(1992, 2, 1)), ["pending text"], seed=9)  # not flushed yet
    ix.remove_source("CREC", (1991, 1992))
    ix.flush_shards()
    assert ix.coverage() == {"CREC": {1990: 1, 1993: 1}}
    assert same(shard_map(ix), expect)
    assert _counts(ix)["passages"] == 2


def test_bound_unit_filed_under_its_volume_year(ix):
    # a debate of Jan 2, 2013 printed in volume 158 (2012): stored, filtered and cited as 2012
    u = f.unit("B1", source="CRECB-digital", edition="bound", day=date(2013, 1, 2), volume_year=2012)
    add(ix, u, ["late session words"])
    ix.flush_shards()
    assert ix.coverage() == {"CRECB-digital": {2012: 1}}
    assert ix.debate("B1-d0")[1] == u
    assert len(ix.fts(["late"], IndexFilters(year_from=2012, year_to=2012), 10)) == 1
    assert ix.fts(["late"], IndexFilters(year_from=2013), 10) == []


def test_bound_replaces_daily_for_year(ix):
    assert ix.setting("keep_daily_where_bound") == "0"
    expect = {}
    add(ix, f.unit("D2016", day=date(2016, 3, 1), edition="daily"), ["daily text"], seed=1)
    expect.update(add(ix, f.unit("D2017", day=date(2017, 3, 1), edition="daily"), ["other year"], seed=2))
    expect.update(add(ix, f.unit("B2016", day=date(2016, 3, 1), source="CRECB-digital",
                                 edition="bound"), ["bound text"], seed=3))
    # a source holding both editions in one year: the shard is rewritten without the daily rows
    add(ix, f.unit("MD", day=date(2016, 4, 1), source="MIX", edition="daily"), ["mixed daily"], seed=4)
    expect.update(add(ix, f.unit("MB", day=date(2016, 4, 2), source="MIX", edition="bound"),
                      ["mixed bound", "mixed bound two"], seed=5))
    ix.flush_shards()
    ix.replace_daily_with_bound(2016)
    assert ix.coverage() == {"CREC": {2017: 1}, "CRECB-digital": {2016: 1}, "MIX": {2016: 2}}
    assert same(shard_map(ix), expect)
    assert ix.fts(["daily"], ALL, 10) == []
    ix.conn.execute("INSERT INTO passages_fts(passages_fts, rank) VALUES('integrity-check', 1)")


def test_daily_sources_of_a_year(ix):
    add(ix, f.unit("D1", day=date(2016, 3, 1), edition="daily"), ["daily text"])
    add(ix, f.unit("B1", day=date(2016, 3, 1), source="CRECB-digital", edition="bound"), ["bound"])
    assert ix.daily_sources(2016) == {"CREC"}
    assert ix.daily_sources(2017) == set()


def test_replace_daily_with_bound_only_on_given_days(ix):
    add(ix, f.unit("D1", day=date(2016, 3, 1), edition="daily"), ["daily one"])
    add(ix, f.unit("D2", day=date(2016, 3, 2), edition="daily"), ["daily two"], seed=2)
    add(ix, f.unit("D3", day=date(2016, 3, 3), edition="daily"), ["daily three"], seed=3)
    ix.flush_shards()
    assert ix.daily_units(2016, {date(2016, 3, 1), date(2016, 3, 3)}) == [("CREC", "D1"), ("CREC", "D3")]
    ix.replace_daily_with_bound(2016, days={date(2016, 3, 1), date(2016, 3, 3)})
    assert ix.coverage() == {"CREC": {2016: 1}}
    assert ix.daily_units(2016) == [("CREC", "D2")]
    ix.replace_daily_with_bound(2016, days=set())  # no day given: nothing dropped
    assert ix.coverage() == {"CREC": {2016: 1}}


def test_bound_keeps_daily_when_setting_on(ix):
    ix.config.set("keep_daily_where_bound", "1")
    add(ix, f.unit("D2016", day=date(2016, 3, 1), edition="daily"), ["daily text"])
    ix.flush_shards()
    ix.replace_daily_with_bound(2016)
    assert ix.coverage() == {"CREC": {2016: 1}}


def test_shard_longer_than_db_count_is_truncated(tmp_path, monkeypatch):
    home = tmp_path / "home"
    ix = Index(home)
    first = add(ix, f.unit("U1"), ["one", "two"], seed=1)
    ix.flush_shards()
    add(ix, f.unit("U2"), ["three"], seed=2)

    def crash(*a, **k):
        raise KeyboardInterrupt("killed between os.replace and commit")

    monkeypatch.setattr(Index, "_commit_shard", crash)
    with pytest.raises(KeyboardInterrupt):
        ix.flush_shards()
    ix.close()
    monkeypatch.undo()
    assert np.load(home / "vectors" / "CREC" / "2020.npy").shape[0] == 3  # file ran ahead of the db
    ix = Index(home)
    assert np.load(home / "vectors" / "CREC" / "2020.npy").shape[0] == 2  # truncated on open
    assert np.load(home / "vectors" / "CREC" / "2020.ids.npy").shape[0] == 2
    assert same(shard_map(ix), first)
    ix.flush_shards()  # the unsaved vectors were kept in the db and go in now, once
    assert len(shard_map(ix)) == 3
    assert np.load(home / "vectors" / "CREC" / "2020.npy").shape[0] == 3
    ix.close()


def test_crash_on_first_flush_leaves_no_orphan_rows(tmp_path, monkeypatch):
    home = tmp_path / "home"
    ix = Index(home)
    expect = add(ix, f.unit("U1"), ["one", "two"], seed=1)
    monkeypatch.setattr(Index, "_commit_shard", lambda *a, **k: (_ for _ in ()).throw(OSError("x")))
    with pytest.raises(OSError):
        ix.flush_shards()
    ix.close()
    monkeypatch.undo()
    ix = Index(home)
    assert list(ix.vectors(None, None, None)) == []
    ix.flush_shards()
    assert same(shard_map(ix), expect)
    ix.close()


def test_crash_mid_rewrite_recovers_on_open(tmp_path, monkeypatch):
    home = tmp_path / "home"
    ix = Index(home)
    add(ix, f.unit("MD", day=date(2016, 4, 1), source="MIX", edition="daily"), ["mixed daily"], seed=4)
    expect = add(ix, f.unit("MB", day=date(2016, 4, 2), source="MIX", edition="bound"),
                 ["mixed bound", "two"], seed=5)
    ix.flush_shards()
    calls = []

    def flaky(path, arr):
        calls.append(path)
        raise OSError("disk full")

    monkeypatch.setattr(index_mod, "_atomic_save", flaky)
    with pytest.raises(OSError):
        ix.replace_daily_with_bound(2016)
    ix.close()
    monkeypatch.undo()
    assert calls
    ix = Index(home)
    assert same(shard_map(ix), expect)
    ix.close()
    ro = Index(home, readonly=True)
    assert same(shard_map(ro), expect)
    ro.close()


def test_add_is_one_transaction(ix):
    u, dps = f.unit_with(f.unit("U1"), ["one", "two"])
    d, ps = dps[0]
    bad = [(d, [ps[0], ps[0]])]  # duplicate passage id fails on the second insert
    with pytest.raises(sqlite3.IntegrityError):
        ix.add(u, bad, f.vectors_for(bad))
    assert _counts(ix) == {"units": 0, "debates": 0, "passages": 0}
    assert ix.conn.execute("SELECT count(*) FROM pending_vectors").fetchone()[0] == 0
    ix.add(u, dps, f.vectors_for(dps))
    assert _counts(ix) == {"units": 1, "debates": 1, "passages": 2}
    assert ix.has_unit("CREC", "U1") and not ix.has_unit("CREC", "U2")


def test_add_checks_vectors(ix):
    u, dps = f.unit_with(f.unit("U1"), ["one", "two"])
    with pytest.raises(ValueError):
        ix.add(u, dps, np.zeros((3, 8), dtype=np.int8))
    with pytest.raises(ValueError):
        ix.add(u, dps, np.zeros((2, 8), dtype=np.float32))
    ix.add(u, dps, np.zeros((2, 8), dtype=np.int8))
    u2, dps2 = f.unit_with(f.unit("U2"), ["three"])
    with pytest.raises(ValueError):
        ix.add(u2, dps2, np.zeros((1, 16), dtype=np.int8))  # width differs from what is stored
    with pytest.raises(ValueError):
        ix.add(u, dps, np.zeros((2, 8), dtype=np.int8))  # unit already indexed


def test_readonly_index_refuses_writes(tmp_path):
    w = Index(tmp_path / "home")
    add(w, f.unit("U1"), ["one"])
    w.flush_shards()
    w.close()
    ro = Index(tmp_path / "home", readonly=True)
    u, dps = f.unit_with(f.unit("U2"), ["two"])
    with pytest.raises(ReadOnlyIndex):
        ro.add(u, dps, f.vectors_for(dps))
    for call in (ro.flush_shards, lambda: ro.remove_source("CREC"),
                 lambda: ro.replace_daily_with_bound(2020)):
        with pytest.raises(ReadOnlyIndex):
            call()
    with pytest.raises(sqlite3.OperationalError):
        ro.conn.execute("DELETE FROM passages")
    assert ro.coverage() == {"CREC": {2020: 1}}
    assert ro.config is None
    ro.close()


def test_readonly_missing_home_raises(tmp_path):
    with pytest.raises(IndexMissing):
        Index(tmp_path / "nothing", readonly=True)
    (tmp_path / "empty").mkdir()
    with pytest.raises(IndexMissing):
        Index(tmp_path / "empty", readonly=True)
    assert not (tmp_path / "empty" / "record.db").exists()


def test_setting_readonly(tmp_path):
    home = tmp_path / "home"
    w = Index(home)
    w.config.set("dims", "128")
    w.close()
    ro = Index(home, readonly=True)
    assert ro.setting("dims") == "128"
    assert ro.setting("passage_words") == DEFAULTS["passage_words"]
    with pytest.raises(KeyError):
        ro.setting("nope")
    ro.close()
    # an index file without a meta table still answers with defaults
    con = sqlite3.connect(home / "record.db")
    con.execute("DROP TABLE meta")
    con.commit()
    con.close()
    ro = Index(home, readonly=True)
    assert ro.setting("dims") == DEFAULTS["dims"]
    ro.close()


def test_writable_index_exposes_config(ix):
    assert isinstance(ix.config, Config)
    ix.config.set("passage_words", "350")
    assert ix.setting("passage_words") == "350"


def test_reader_survives_swap(tmp_path):
    record = tmp_path / "record"
    record.mkdir()
    current = record / "current"
    old = Index(current)
    old_expect = add(old, f.unit("OLD"), ["silver old"], seed=1)
    old.flush_shards()
    old.close()
    new_dir = record / "incoming-1"
    new = Index(new_dir)
    add(new, f.unit("NEW"), ["silver new one", "silver new two"], seed=2)
    new.flush_shards()
    new.close()

    reader = Index(current, readonly=True)
    hits = reader.fts(["silver"], ALL, 10)
    moved = swap_in(new_dir, current)
    assert moved is not None and moved.name.startswith("current.old-")
    assert not new_dir.exists()
    # the old handle keeps reading the old index, without error
    assert reader.fts(["silver"], ALL, 10) == hits
    assert [p.passage_id for p in reader.passages([r for r, _ in hits])] == ["OLD-d0-p0"]
    assert same(shard_map(reader), old_expect)
    reader.close()
    fresh = Index(current, readonly=True)
    assert len(fresh.fts(["silver"], ALL, 10)) == 2
    fresh.close()


def test_remove_old_after_ten_minutes(tmp_path):
    record = tmp_path / "record"
    current = record / "current"
    Index(current).close()
    Index(record / "in1").close()
    moved = swap_in(record / "in1", current)
    ts = int(moved.name.rsplit("-", 1)[1])
    assert Index.remove_old(current, now=ts + 599) == []
    assert moved.exists()
    assert Index.remove_old(current, now=ts + 601) == [moved]
    assert not moved.exists() and current.exists()


def test_swap_in_without_current(tmp_path):
    Index(tmp_path / "in1").close()
    assert swap_in(tmp_path / "in1", tmp_path / "current") is None
    assert (tmp_path / "current" / "record.db").exists()
    assert Index.swap_in is swap_in or Index.swap_in.__func__ is swap_in


def test_leftover_tmp_files_removed_on_open(tmp_path):
    home = tmp_path / "home"
    Index(home).close()
    junk = home / "vectors" / "CREC" / "2020.npy.tmp"
    junk.parent.mkdir(parents=True)
    junk.write_bytes(b"partial")
    Index(home).close()
    assert not junk.exists()
    assert os.listdir(home / "vectors" / "CREC") == []


def _mixed(home):
    ix = Index(home)
    add(ix, f.unit("MD", day=date(2016, 4, 1), source="MIX", edition="daily"), ["mixed daily"], seed=4)
    expect = add(ix, f.unit("MB", day=date(2016, 4, 2), source="MIX", edition="bound"),
                 ["mixed bound", "two"], seed=5)
    ix.flush_shards()
    return ix, expect


def test_crash_between_the_two_file_replaces_of_a_rewrite(tmp_path, monkeypatch):
    home = tmp_path / "home"
    ix, expect = _mixed(home)
    real = index_mod._atomic_save
    calls = []

    def second_fails(path, arr):
        calls.append(path)
        if len(calls) == 2:
            raise OSError("killed")
        real(path, arr)

    monkeypatch.setattr(index_mod, "_atomic_save", second_fails)
    with pytest.raises(OSError):
        ix.replace_daily_with_bound(2016)
    ix.close()
    monkeypatch.undo()
    # vector file already filtered, ids file still old
    assert len(np.load(home / "vectors/MIX/2016.npy")) == 2
    assert len(np.load(home / "vectors/MIX/2016.ids.npy")) == 3
    ix = Index(home)
    assert same(shard_map(ix), expect)
    ix.close()


def test_reader_during_unfinished_rewrite_gets_consistent_rows(tmp_path, monkeypatch):
    home = tmp_path / "home"
    ix, expect = _mixed(home)
    monkeypatch.setattr(index_mod, "_atomic_save", lambda path, arr: (_ for _ in ()).throw(OSError()))
    with pytest.raises(OSError):
        ix.replace_daily_with_bound(2016)
    ix.close()
    monkeypatch.undo()
    ro = Index(home, readonly=True)  # no recovery: the shard is still marked as being rewritten
    [(mat, ids)] = list(ro.vectors())
    assert len(mat) == len(ids) == 3
    by_id = dict(zip(ids.tolist(), mat))
    got = {p.passage_id: by_id[r] for r, p in zip(
        [r for r in ids.tolist() if ro.passages([r])], ro.passages(ids.tolist()))}
    assert same(got, expect)  # the deleted row's id no longer resolves
    ro.close()


# ---- review fixes: readonly open racing swap_in, single writer, small checks ---------------

def _two_indexes(tmp_path):
    """`current` (one OLD passage) and `incoming` (two NEW passages), both flushed."""
    record = tmp_path / "record"
    record.mkdir()
    current, incoming = record / "current", record / "incoming-1"
    w = Index(current)
    old_expect = add(w, f.unit("OLD"), ["silver old"], seed=1)
    w.flush_shards()
    w.close()
    w = Index(incoming)
    new_expect = add(w, f.unit("NEW"), ["silver new one", "silver new two"], seed=2)
    w.flush_shards()
    w.close()
    return current, incoming, old_expect, new_expect


def _consistent(ix: Index, old_expect, new_expect) -> str:
    """Which index the handle reads ("old" or "new"); fails if db and shards are mixed."""
    vecs = shard_map(ix)
    hits = {p.passage_id for p in ix.passages([r for r, _ in ix.fts(["silver"], ALL, 10)])}
    if same(vecs, old_expect) and hits == set(old_expect):
        return "old"
    if same(vecs, new_expect) and hits == set(new_expect):
        return "new"
    raise AssertionError(f"mixed index: vectors {sorted(vecs)}, hits {sorted(hits)}")


@pytest.mark.parametrize("hook", ["os.open", "sqlite3.connect"])
def test_readonly_open_racing_swap_is_never_mixed(tmp_path, monkeypatch, hook):
    current, incoming, old_expect, new_expect = _two_indexes(tmp_path)
    conns = []
    real_open, real_connect = os.open, sqlite3.connect
    swapped = []

    def swap_once():
        if not swapped:
            swapped.append(swap_in(incoming, current))

    def fake_open(path, flags, *a, **k):
        if os.fspath(path) == os.fspath(current):
            swap_once()
        return real_open(path, flags, *a, **k)

    def fake_connect(*a, **k):
        swap_once()
        conn = real_connect(*a, **k)
        conns.append(conn)
        return conn

    if hook == "os.open":
        monkeypatch.setattr(index_mod.os, "open", fake_open)
    else:
        monkeypatch.setattr(index_mod.sqlite3, "connect", fake_connect)
    ro = Index(current, readonly=True)
    monkeypatch.undo()
    assert swapped
    assert _consistent(ro, old_expect, new_expect) in ("old", "new")
    for conn in conns:  # a connection given up on during open is closed
        if conn is not ro.conn:
            with pytest.raises(sqlite3.ProgrammingError):
                conn.execute("SELECT 1")
    ro.close()


def test_readonly_open_bridges_the_gap_between_the_two_renames(tmp_path, monkeypatch):
    current, incoming, old_expect, new_expect = _two_indexes(tmp_path)
    aside = current.parent / "current.old-1"
    real_connect = sqlite3.connect
    calls = []

    def fake_connect(*a, **k):
        calls.append(1)
        if len(calls) == 1:
            os.rename(current, aside)  # first rename done, second not yet
            try:
                return real_connect(*a, **k)
            finally:
                os.rename(incoming, current)
        return real_connect(*a, **k)

    monkeypatch.setattr(index_mod.sqlite3, "connect", fake_connect)
    ro = Index(current, readonly=True)
    monkeypatch.undo()
    assert _consistent(ro, old_expect, new_expect) == "new"
    ro.close()


def test_readonly_open_when_index_vanishes_is_index_missing(tmp_path, monkeypatch):
    current, _incoming, _old, _new = _two_indexes(tmp_path)
    real_connect = sqlite3.connect

    def fake_connect(*a, **k):
        if current.exists():
            os.rename(current, current.parent / "gone")
        return real_connect(*a, **k)

    monkeypatch.setattr(index_mod.sqlite3, "connect", fake_connect)
    with pytest.raises(IndexMissing):
        Index(current, readonly=True)


def test_second_writer_is_refused_until_the_first_closes(tmp_path):
    home = tmp_path / "home"
    first = Index(home)
    with pytest.raises(index_mod.IndexBusy, match="Another crecsearch process is writing this index"):
        Index(home)
    ro = Index(home, readonly=True)  # readers are not blocked
    ro.close()
    first.close()
    second = Index(home)
    second.close()


def test_busy_writer_does_not_touch_the_first_writers_files(tmp_path, monkeypatch):
    home = tmp_path / "home"
    ix = Index(home)
    add(ix, f.unit("U1"), ["one"])
    tmp = home / "vectors" / "CREC" / "2020.npy.tmp"
    tmp.parent.mkdir(parents=True)
    tmp.write_bytes(b"being written by the first writer")
    with pytest.raises(index_mod.IndexBusy):
        Index(home)
    assert tmp.exists()
    ix.close()


def test_failed_writable_open_releases_the_lock(tmp_path):
    home = tmp_path / "home"
    ix = Index(home)
    add(ix, f.unit("U1"), ["one"])
    ix.flush_shards()
    ix.close()
    for p in (home / "vectors" / "CREC").iterdir():
        p.unlink()
    with pytest.raises(RuntimeError):
        Index(home)
    with pytest.raises(RuntimeError):  # not IndexBusy: the failed open let go of the lock
        Index(home)


def test_add_rejects_debates_or_passages_from_another_source(ix):
    import dataclasses
    u, dps = f.unit_with(f.unit("U1"), ["one", "two"])
    d, ps = dps[0]
    other_debate = [(dataclasses.replace(d, source="CRECB"), ps)]
    other_passage = [(d, [ps[0], dataclasses.replace(ps[1], source="CRECB")])]
    for bad in (other_debate, other_passage):
        with pytest.raises(ValueError, match="source"):
            ix.add(u, bad, f.vectors_for(bad))
    assert ix.coverage() == {}


def _damage_message(excinfo, home) -> None:
    msg = str(excinfo.value)
    assert 'crecsearch index --rebuild' in msg
    assert str(home / "vectors" / "CREC" / "2020") in msg
    assert "remove" not in msg.lower()


def test_damaged_shard_messages_name_a_usable_recovery(tmp_path):
    home = tmp_path / "home"
    ix = Index(home)
    add(ix, f.unit("U1"), ["one", "two"])
    ix.flush_shards()
    ix.close()
    mat_path = home / "vectors" / "CREC" / "2020.npy"
    np.save(mat_path, np.load(mat_path)[:1])  # fewer rows than committed
    with pytest.raises(RuntimeError) as excinfo:
        Index(home)
    _damage_message(excinfo, home)
    mat_path.unlink()  # files missing
    with pytest.raises(RuntimeError) as excinfo:
        Index(home)
    _damage_message(excinfo, home)


def test_rewrite_of_mismatched_shard_names_a_usable_recovery(tmp_path):
    home = tmp_path / "home"
    ix, _expect = _mixed(home)
    ix.close()
    mat_path = home / "vectors" / "MIX" / "2016.npy"
    np.save(mat_path, np.load(mat_path)[:1])
    con = sqlite3.connect(home / "record.db")
    con.execute("UPDATE shards SET gen=1")
    con.commit()
    con.close()
    with pytest.raises(RuntimeError) as excinfo:
        Index(home)
    msg = str(excinfo.value)
    assert 'crecsearch index --rebuild' in msg and str(home / "vectors" / "MIX" / "2016") in msg
    assert "remove the source" not in msg


def _plans(conn, run):
    """EXPLAIN QUERY PLAN details of every SELECT that `run()` sends to `conn`."""
    sqls: list[str] = []
    conn.set_trace_callback(sqls.append)
    try:
        run()
    finally:
        conn.set_trace_callback(None)
    plans = []
    for sql in sqls:
        if sql.lstrip().upper().startswith("SELECT"):
            plans.append(" | ".join(r[-1] for r in conn.execute("EXPLAIN QUERY PLAN " + sql)))
    return plans


def test_debate_totals_counts_passages_in_one_indexed_query(ix):
    u, dps = f.unit_with(f.unit("U1"), ["a", "b", "c"], ["d"], [])
    ix.add(u, dps, f.vectors_for(dps))
    u2, dps2 = f.unit_with(f.unit("U2"), ["e", "f"])
    ix.add(u2, dps2, f.vectors_for(dps2), )
    assert ix.debate_totals(["U1-d0", "U1-d1", "U2-d0", "U1-d2", "nope"]) == {
        "U1-d0": 3, "U1-d1": 1, "U2-d0": 2}
    assert ix.debate_totals([]) == {}
    plans = _plans(ix.conn, lambda: ix.debate_totals([f"U1-d{i}" for i in range(3)] + ["U2-d0"]))
    assert len(plans) == 1
    assert "SCAN p" not in plans[0] and "SCAN passages" not in plans[0]
    assert "passages_debate" in plans[0]
    many = [f"X{i}" for i in range(1200)] + ["U2-d0"]
    assert ix.debate_totals(many) == {"U2-d0": 2}


def test_debate_facts_are_what_a_list_is_sorted_by(ix):
    add(ix, f.unit("U1", source="CREC", day=date(1900, 5, 1), chamber="senate"), ["a"], ["b"])
    add(ix, f.unit("U2", source="globe", day=date(1866, 3, 9), chamber="house"), ["c"])
    assert ix.debate_facts(["U2-d0", "U1-d1", "nope", "U2-d0"]) == {
        "U2-d0": (date(1866, 3, 9), "house", "globe"), "U1-d1": (date(1900, 5, 1), "senate", "CREC")}
    assert ix.debate_facts([]) == {}
    plans = _plans(ix.conn, lambda: ix.debate_facts(["U1-d0", "U2-d0"]))
    assert len(plans) == 1 and "SCAN" not in plans[0]
    many = [f"X{i}" for i in range(1200)] + ["U2-d0"]   # more than one query's worth of ids
    assert ix.debate_facts(many) == {"U2-d0": (date(1866, 3, 9), "house", "globe")}


def test_passage_rowids_uses_an_index(ix):
    u, dps = f.unit_with(f.unit("U1"), ["a", "b", "c"])
    ix.add(u, dps, f.vectors_for(dps))
    ids = ix.passage_rowids("U1-d0")
    assert [p.passage_id for p in ix.passages(ids)] == ["U1-d0-p0", "U1-d0-p1", "U1-d0-p2"]
    plans = _plans(ix.conn, lambda: ix.passage_rowids("U1-d0"))
    assert plans and all("SCAN p" not in p and "SCAN passages" not in p for p in plans)


def test_stretch_is_a_debates_passages_from_one_place_to_another(ix):
    u, dps = f.unit_with(f.unit("U1"), ["a", "b", "c", "d"], ["e"])
    ix.add(u, dps, f.vectors_for(dps))
    assert [p.passage_id for p in ix.stretch("U1-d0", 1, 2)] == ["U1-d0-p1", "U1-d0-p2"]
    assert [p.text for p in ix.stretch("U1-d0", 3, 9)] == ["d"]
    assert [p.text for p in ix.stretch("U1-d0", -1, 0)] == ["a"]
    assert ix.stretch("U1-d0", 2, 1) == [] and ix.stretch("nope", 0, 5) == []
    plans = _plans(ix.conn, lambda: ix.stretch("U1-d0", 1, 2))
    assert plans and all("SCAN p" not in p and "SCAN passages" not in p for p in plans)
    assert any("passages_debate" in p for p in plans)


def test_fts_equal_scores_order_by_rowid(ix):
    add(ix, f.unit("U1"), ["same wool text"] * 5)
    hits = ix.fts(["wool"], ALL, 10)
    assert [h[0] for h in hits] == sorted(h[0] for h in hits)
    assert ix.fts(["wool"], ALL, 2) == hits[:2]


# ---- keyword ranking inside the keyword index (and the small lookups beside it) -------------

def reference_fts(ix: Index, words, flt, limit):
    """The join query `fts` used before, kept here as the yardstick."""
    expr = index_mod._match_expression(words)
    if not expr or limit <= 0:
        return []
    flt = flt or IndexFilters()
    sql = ("SELECT p.id, bm25(passages_fts) AS score FROM passages_fts "
           "JOIN passages p ON p.id = passages_fts.rowid WHERE passages_fts MATCH ?")
    params: list = [expr]
    if flt.year_from is not None:
        sql += " AND p.year >= ?"
        params.append(flt.year_from)
    if flt.year_to is not None:
        sql += " AND p.year <= ?"
        params.append(flt.year_to)
    for col, values in (("chamber", flt.chambers), ("source", flt.sources)):
        if values is not None:
            values = sorted(values)
            sql += f" AND p.{col} IN ({','.join('?' * len(values))})"
            params += values
    sql += " ORDER BY score, p.id LIMIT ?"
    params.append(limit)
    return [(rowid, -float(score)) for rowid, score in ix.conn.execute(sql, params)]


def _fts_texts(tag: str, n: int) -> list[str]:
    """n passages: "tariff" in all of them (1-3 times, so scores differ and some tie), "wool" in
    every other one, "duty" in every third; padded with words no query uses."""
    out = []
    for i in range(n):
        words = ["tariff"] * (1 + i % 3) + (["wool"] if i % 2 == 0 else []) + (["duty"] if i % 3 == 0 else [])
        out.append(" ".join(words + [f"{tag}{i}w{j}" for j in range(4 + i % 5)]))
    return out


@pytest.fixture
def fts_corpus(tmp_path):
    home = tmp_path / "fts"
    units = [
        (f.unit("S1875", source="CRECB-scanned", day=date(1875, 2, 3), chamber="senate", edition="bound"), 12),
        (f.unit("H1885", source="CRECB-scanned", day=date(1885, 2, 3), chamber="house", edition="bound"), 11),
        (f.unit("G1860", source="globe", day=date(1860, 5, 1), chamber="house", edition="bound"), 9),
        (f.unit("L1890", source="statutes", day=date(1890, 10, 1), chamber="public-law", edition="bound"), 8),
    ]
    with Index(home) as ix:
        for seed, (u, n) in enumerate(units):
            texts = _fts_texts(u.unit_id, n)
            add(ix, u, texts[: n // 2], texts[n // 2:], seed=seed)
        ix.flush_shards()
    index = Index(home, readonly=True)
    yield index
    index.close()


FTS_FILTERS = [IndexFilters(), IndexFilters(year_from=1880), IndexFilters(year_to=1875),
               IndexFilters(chambers={"house"}), IndexFilters(sources={"statutes"}),
               IndexFilters(1870, 1890, {"senate"}, {"CRECB-scanned", "globe"})]


@pytest.mark.parametrize("flt", FTS_FILTERS)
@pytest.mark.parametrize("limit", [1, 3, 500])
def test_fts_matches_the_join_query(fts_corpus, flt, limit):
    for words in (["tariff"], ["tariff", "wool", "duty"], ["absentword"]):
        assert fts_corpus.fts(words, flt, limit) == reference_fts(fts_corpus, words, flt, limit)
    assert len(reference_fts(fts_corpus, ["tariff"], IndexFilters(), 500)) == 40  # the yardstick sees them all


def test_fts_is_right_when_the_first_look_leaves_too_few(fts_corpus, monkeypatch):
    monkeypatch.setattr(index_mod, "_FTS_FETCH_MIN", 2)
    for flt in FTS_FILTERS:
        for words in (["tariff"], ["tariff", "wool", "duty"]):
            got = fts_corpus.fts(words, flt, 5)
            assert got == reference_fts(fts_corpus, words, flt, 5) == filtered_by_hand(fts_corpus, words, flt, 5)


@pytest.fixture
def fts_few_pass(tmp_path):
    """600 Record passages and 3 from the Statutes, all with "tariff"; the statutes rank last (one
    "tariff" in a long passage), so a Statutes filter passes none of the best few hundred."""
    home = tmp_path / "few"
    record = f.unit("R1880", source="CRECB-scanned", day=date(1880, 2, 3), chamber="senate", edition="bound")
    law = f.unit("L1890", source="statutes", day=date(1890, 10, 1), chamber="public-law", edition="bound")
    with Index(home) as ix:
        texts = _fts_texts("r", 600)
        add(ix, record, texts[:300], texts[300:], seed=1)
        add(ix, law, [f"tariff {' '.join(f'law{i}w{j}' for j in range(40 + i))}" for i in range(3)], seed=2)
        ix.flush_shards()
    index = Index(home, readonly=True)
    yield index
    index.close()


def filtered_by_hand(ix: Index, words, flt, limit):
    """A second yardstick that shares no query with `fts`'s joined one: every match ranked with no
    filter, the filter applied here."""
    ranked = ix.fts(words, None, 10 ** 6)
    meta = ix.passage_meta(r for r, _ in ranked)
    return [(r, score) for r, score in ranked if index_mod._passes(meta[r], flt)][:limit]


def _keyword_statements(ix: Index, run) -> list[str]:
    """What `run` returned, and the statements it sent to the keyword index."""
    seen: list[str] = []
    ix.conn.set_trace_callback(seen.append)
    try:
        got = run()
    finally:
        ix.conn.set_trace_callback(None)
    return got, [s for s in seen if "passages_fts MATCH" in s]


READS_PASSAGE_ROWS = re.compile(r"\b(FROM|JOIN) passages\b(?!_)")


@pytest.fixture
def fts_mixed(tmp_path):
    """Laws of two kinds turn about in one volume, after a Record unit: 40 private laws that say
    "tariff" three times, and between them 40 public laws that say it once in a long passage, so a
    public-law filter passes none of the best matches."""
    home = tmp_path / "mixed"
    record = f.unit("R1880", source="CRECB-scanned", day=date(1880, 2, 3), chamber="senate", edition="bound")
    law = f.unit("L1890", source="statutes", day=date(1890, 10, 1), chamber="public-law", edition="bound")
    with Index(home) as ix:
        add(ix, record, _fts_texts("r", 30), seed=1)
        dps = []
        for i in range(80):
            private = i % 2 == 0
            d = f.replace(f.debate(law, i), chamber="private-law" if private else "public-law")
            text = "tariff tariff tariff p%d" % i if private else "tariff " + " ".join(f"law{i}w{j}" for j in range(30 + i))
            dps.append((d, [f.passage(d, 0, text)]))
        ix.add(law, dps, f.vectors_for(dps, seed=2))
        ix.flush_shards()
    index = Index(home, readonly=True)
    yield index
    index.close()


def _all_statements(ix: Index, run):
    """What `run` returned, and every statement it sent to the database."""
    seen: list[str] = []
    ix.conn.set_trace_callback(seen.append)
    try:
        return run(), seen
    finally:
        ix.conn.set_trace_callback(None)


@pytest.mark.parametrize("flt", FTS_FILTERS)
def test_fts_reads_no_row_of_the_passages_table(fts_corpus, monkeypatch, flt):
    # which passages pass a filter comes from the passage table in memory, however few pass
    fts_corpus.table()
    for least in (index_mod._FTS_FETCH_MIN, 2):
        monkeypatch.setattr(index_mod, "_FTS_FETCH_MIN", least)
        for words in (["tariff"], ["tariff", "wool", "duty"]):
            got, seen = _all_statements(fts_corpus, lambda: fts_corpus.fts(words, flt, 5))
            assert got == reference_fts(fts_corpus, words, flt, 5)
            assert [s for s in seen if READS_PASSAGE_ROWS.search(s)] == []


def test_fts_ranks_only_the_stretch_a_source_sits_in(fts_few_pass):
    # the three Statutes passages come after 600 of the Record: only their rowids are ranked
    fts_few_pass.table()
    flt = IndexFilters(sources={"statutes"})
    first, last = fts_few_pass.conn.execute("SELECT min(id), max(id) FROM passages WHERE source='statutes'").fetchone()
    got, statements = _keyword_statements(fts_few_pass, lambda: fts_few_pass.fts(["tariff"], flt, 2))
    assert got == reference_fts(fts_few_pass, ["tariff"], flt, 2) == filtered_by_hand(fts_few_pass, ["tariff"], flt, 2)
    assert len(got) == 2 and len(statements) == 1
    assert f"rowid BETWEEN {first} AND {last}" in statements[0] and "JOIN passages" not in statements[0]


@pytest.mark.parametrize("flt", [IndexFilters(year_from=1900), IndexFilters(chambers={"house"}),
                                 IndexFilters(sources={"nosuch"})])
def test_fts_asks_the_keyword_index_nothing_when_no_passage_passes(fts_few_pass, flt):
    fts_few_pass.table()
    got, statements = _keyword_statements(fts_few_pass, lambda: fts_few_pass.fts(["tariff"], flt, 2))
    assert got == reference_fts(fts_few_pass, ["tariff"], flt, 2) == [] and statements == []


def test_fts_takes_every_match_of_a_stretch_once_when_few_of_its_best_pass(fts_mixed, monkeypatch):
    # public laws rank below the private laws they sit between: one ranked look at the stretch, then
    # one pass over its matches, the filter applied from memory (never a join to `passages`, never
    # a look at the Record's rows before the laws)
    monkeypatch.setattr(index_mod, "_FTS_FETCH_MIN", 2)
    fts_mixed.table()
    flt = IndexFilters(chambers={"public-law"}, sources={"statutes"})
    first, last = fts_mixed.conn.execute("SELECT min(id), max(id) FROM passages WHERE chamber='public-law'").fetchone()
    for limit, found in ((2, 2), (5, 5)):
        got, statements = _keyword_statements(fts_mixed, lambda: fts_mixed.fts(["tariff"], flt, limit))
        assert got == reference_fts(fts_mixed, ["tariff"], flt, limit) == filtered_by_hand(fts_mixed, ["tariff"], flt, limit)
        assert len(got) == found and len(statements) == 2
        assert all(f"rowid BETWEEN {first} AND {last}" in s and "JOIN passages" not in s for s in statements)
        assert "LIMIT" in statements[0] and "LIMIT" not in statements[1]
    # a ranked look that takes in every match of the stretch needs no second pass
    got, statements = _keyword_statements(fts_mixed, lambda: fts_mixed.fts(["tariff"], flt, 60))
    assert got == reference_fts(fts_mixed, ["tariff"], flt, 60) and len(got) == 40 and len(statements) == 1
    # when enough of the best do pass, the ranked look is all there is
    monkeypatch.setattr(index_mod, "_FTS_FETCH_MIN", 2000)
    got, statements = _keyword_statements(fts_mixed, lambda: fts_mixed.fts(["tariff"], flt, 5))
    assert got == reference_fts(fts_mixed, ["tariff"], flt, 5) and len(statements) == 1


def test_fts_breaks_ties_by_rowid_when_every_match_of_a_stretch_is_taken(tmp_path, monkeypatch):
    # 350 public laws with the very same words score the same: the earliest win, as in a ranked look
    home = tmp_path / "ties"
    law = f.unit("L1890", source="statutes", day=date(1890, 10, 1), chamber="public-law", edition="bound")
    with Index(home) as ix:
        dps = []
        for i in range(700):
            private = i % 2 == 0
            d = f.replace(f.debate(law, i), chamber="private-law" if private else "public-law")
            dps.append((d, [f.passage(d, 0, "tariff tariff tariff" if private else "tariff on wool and woolens")]))
        ix.add(law, dps, f.vectors_for(dps, seed=2))
        ix.flush_shards()
    monkeypatch.setattr(index_mod, "_FTS_FETCH_MIN", 2)
    monkeypatch.setattr(index_mod, "_FTS_READ_ROWS", 7)     # several chunks, each cut to the best so far
    flt = IndexFilters(chambers={"public-law"})
    with Index(home, readonly=True) as ix:
        public = [r[0] for r in ix.conn.execute("SELECT id FROM passages WHERE chamber='public-law' ORDER BY id")]
        for limit in (3, 10, 39):
            got, statements = _keyword_statements(ix, lambda: ix.fts(["tariff"], flt, limit))
            assert len(statements) == 2 and "LIMIT" not in statements[1]      # every match was taken, unranked
            assert len({score for _rowid, score in got}) == 1                 # all tied
            assert [rowid for rowid, _score in got] == public[:limit]
            assert got == reference_fts(ix, ["tariff"], flt, limit)


def test_fts_is_right_when_a_filter_s_passages_lie_in_several_stretches(fts_corpus, monkeypatch):
    # every gap its own stretch, and none: the same rows either way
    for share in (10 ** 9, 1):
        monkeypatch.setattr(table_mod, "GAP_SHARE", share)
        table_mod._tables.clear()
        for least in (2, 2000):
            monkeypatch.setattr(index_mod, "_FTS_FETCH_MIN", least)
            for flt in FTS_FILTERS:
                for words in (["tariff"], ["tariff", "wool", "duty"]):
                    for limit in (1, 5, 500):
                        assert fts_corpus.fts(words, flt, limit) == reference_fts(fts_corpus, words, flt, limit) \
                            == filtered_by_hand(fts_corpus, words, flt, limit)
    table_mod._tables.clear()


def test_fts_ranks_once_when_the_filter_passes_enough(fts_few_pass):
    flt = IndexFilters(sources={"CRECB-scanned"})
    got, statements = _keyword_statements(fts_few_pass, lambda: fts_few_pass.fts(["tariff"], flt, 50))
    assert got == reference_fts(fts_few_pass, ["tariff"], flt, 50) and len(got) == 50
    assert len(statements) == 1 and "JOIN passages" not in statements[0]
    got, statements = _keyword_statements(fts_few_pass, lambda: fts_few_pass.fts(["tariff"], None, 700))
    assert len(got) == 603 and len(statements) == 1     # every match, and the ranking ran dry: no second look


def test_fts_ranks_without_joining_passages(fts_corpus):
    seen: list[str] = []
    fts_corpus.conn.set_trace_callback(seen.append)
    try:
        assert len(fts_corpus.fts(["tariff"], None, 3)) == 3
    finally:
        fts_corpus.conn.set_trace_callback(None)
    assert seen and not any("JOIN passages" in s for s in seen)


def test_passage_meta_passage_and_chambers(fts_corpus):
    rowid, _ = fts_corpus.fts(["tariff"], IndexFilters(sources={"statutes"}), 1)[0]
    p = fts_corpus.passages([rowid])[0]
    assert fts_corpus.passage_meta([rowid, 10 ** 9]) == {rowid: ("statutes", 1890, "public-law")}
    assert fts_corpus.passage(p.passage_id) == p
    assert fts_corpus.passage("nope") is None
    assert fts_corpus.chambers() == {"CRECB-scanned": {"senate", "house"}, "globe": {"house"},
                                     "statutes": {"public-law"}}


def test_required_phrases_must_all_be_in_a_match(ix):
    add(ix, f.unit("U1"), ["free silver coinage", "silver that is free", "free silver and the gold standard",
                           "the gold standard alone"])

    def texts(terms, phrases, flt=ALL):
        return sorted(p.text for p in ix.passages([r for r, _ in ix.fts(terms, flt, 10, phrases=phrases)]))

    assert texts([], ["free silver"]) == ["free silver and the gold standard", "free silver coinage"]
    assert texts(["gold"], ["free silver"]) == ["free silver and the gold standard", "free silver coinage"]
    assert texts([], ["free silver", "gold standard"]) == ["free silver and the gold standard"]
    assert texts(["free"], ["silver gold"]) == []
    assert texts([], ["free silver"], IndexFilters(sources={"globe"})) == []


def test_phrase_rows_are_every_passage_with_all_the_phrases(ix):
    add(ix, f.unit("U1"), ["free silver coinage", "silver that is free", "free silver and the gold standard"])
    by_text = {p.text: r for r in range(1, 4) for p in ix.passages([r])}
    rows = ix.phrase_rows(["free silver"])
    assert rows.dtype == np.int64
    assert rows.tolist() == sorted([by_text["free silver coinage"], by_text["free silver and the gold standard"]])
    assert ix.phrase_rows(["free silver", "gold standard"]).tolist() == [by_text["free silver and the gold standard"]]
    assert ix.phrase_rows(["no such words"]).tolist() == []


def test_very_many_phrases(ix):
    add(ix, f.unit("U1"), ["word17 appears"])
    many = [f"word{i}" for i in range(700)]
    assert ix.phrase_rows(many).tolist() == [] and ix.fts(["word17"], ALL, 10, phrases=many) == []
