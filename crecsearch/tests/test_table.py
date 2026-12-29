"""The passage table: the small facts of every passage (its debate, and that debate's source, year
and chamber), read once from the index's small tables and held in memory, so that a search does
not look them up row by row in the big `passages` table."""
from __future__ import annotations

import os
import re
import threading
import time
from dataclasses import replace
from datetime import date

import numpy as np
import pytest

from crecsearch import index as index_mod
from crecsearch import table as table_mod
from crecsearch import search as search_mod
from crecsearch.index import Index, IndexFilters
from crecsearch.search import Filters, SearchSettings
from crecsearch.testing import factories as f
from crecsearch.testing.fakes import FakeEmbedder

READS_PASSAGE_ROWS = re.compile(r"\b(FROM|JOIN) passages\b(?!_)")


def add(ix: Index, u, *debates: tuple[str | None, int], seed: int = 0) -> None:
    """Add a unit with one debate per (chamber or None for the unit's own, number of passages)."""
    dps = []
    for i, (chamber, n) in enumerate(debates):
        d = f.debate(u, i)
        if chamber is not None:
            d = replace(d, chamber=chamber)
        dps.append((d, [f.passage(d, j, f"tariff wool {u.unit_id} d{i} p{j}") for j in range(n)]))
    ix.add(u, dps, f.vectors_for(dps, seed=seed))


def fill(ix: Index) -> None:
    """Record, then Statutes (public and private laws mixed), then Globe, then one late Record unit."""
    add(ix, f.unit("R1875", source="CRECB-scanned", day=date(1875, 2, 3), chamber="senate", edition="bound"),
        (None, 3), (None, 2))
    add(ix, f.unit("R1885", source="CRECB-scanned", day=date(1885, 2, 3), chamber="house", edition="bound"),
        (None, 4), seed=1)
    add(ix, f.unit("L1890", source="statutes", day=date(1890, 10, 1), chamber="public-law", edition="bound"),
        (None, 2), ("private-law", 1), (None, 1), ("private-law", 2), (None, 3), seed=2)
    add(ix, f.unit("G1860", source="globe", day=date(1860, 5, 1), chamber="house", edition="bound"),
        (None, 2), ("senate", 2), ("index", 1), seed=3)
    add(ix, f.unit("R1890", source="CRECB-scanned", day=date(1890, 3, 3), chamber="senate", edition="bound"),
        (None, 2), seed=4)
    ix.flush_shards()


@pytest.fixture
def corpus(tmp_path):
    with Index(tmp_path / "home") as ix:
        fill(ix)
    index = Index(tmp_path / "home", readonly=True)
    yield index
    index.close()


FILTERS = [IndexFilters(), IndexFilters(sources={"statutes"}), IndexFilters(sources={"CRECB-scanned", "globe"}),
           IndexFilters(chambers={"public-law"}, sources={"statutes"}), IndexFilters(chambers={"senate"}),
           IndexFilters(year_from=1880), IndexFilters(year_to=1875), IndexFilters(1870, 1889, {"house"}, {"CRECB-scanned"}),
           IndexFilters(year_from=1990), IndexFilters(chambers={"extensions"}), IndexFilters(sources={"nosuch"})]


def every_rowid(ix: Index) -> list[int]:
    return [r[0] for r in ix.conn.execute("SELECT id FROM passages ORDER BY id")]


def passing_by_hand(ix: Index, flt: IndexFilters) -> list[int]:
    return sorted(r for r, m in ix.passage_meta(every_rowid(ix)).items() if index_mod._passes(m, flt))


def statements(ix: Index, run):
    seen: list[str] = []
    ix.conn.set_trace_callback(seen.append)
    try:
        return run(), seen
    finally:
        ix.conn.set_trace_callback(None)


def test_the_table_says_what_the_passages_table_says(corpus):
    table, rowids = corpus.table(), every_rowid(corpus)
    assert len(rowids) == 25 and table.ids.tolist() == rowids
    unknown = [0, -3, max(rowids) + 1, 10 ** 9]
    assert table.facts(rowids + unknown) == corpus.passage_facts(rowids)
    assert table.meta(rowids + unknown) == corpus.passage_meta(rowids)
    assert table.facts([]) == {} and table.facts(unknown) == {}
    # a debate's chamber is its passages' chamber, also where the unit's is another
    assert {chamber for _debate, chamber in table.facts(rowids).values()} == {
        "senate", "house", "public-law", "private-law", "index"}


def test_totals_count_each_debates_passages(corpus):
    table, rowids = corpus.table(), every_rowid(corpus)
    debates = {debate_id for debate_id, _chamber in corpus.passage_facts(rowids).values()}
    assert table.totals(rowids + [10 ** 9]) == corpus.debate_totals(debates)
    assert len(debates) == 12 and sum(table.totals(rowids).values()) == 25
    one = rowids[3]
    assert table.totals([one]) == corpus.debate_totals([corpus.passage_facts([one])[one][0]])
    assert table.totals([]) == {}


@pytest.mark.parametrize("flt", FILTERS)
def test_passing_is_the_filter_applied_to_every_passage(corpus, flt):
    rowids = every_rowid(corpus)
    asked = np.array(rowids + [0, -3, max(rowids) + 1, 10 ** 9], dtype=np.int64)
    passing = corpus.table().passing(flt.year_from, flt.year_to, flt.chambers, flt.sources)
    assert asked[passing.of(asked)].tolist() == passing_by_hand(corpus, flt)
    assert passing.count == len(passing_by_hand(corpus, flt))


@pytest.mark.parametrize("flt", FILTERS)
def test_stretches_hold_everything_that_passes(corpus, flt, monkeypatch):
    # with a gap of any size worth a stretch of its own, and with none worth one
    for share in (10 ** 9, 1):
        monkeypatch.setattr(table_mod, "GAP_SHARE", share)
        table = table_mod.PassageTable.read(corpus.conn)
        passing = table.passing(flt.year_from, flt.year_to, flt.chambers, flt.sources)
        want, rowids = passing_by_hand(corpus, flt), every_rowid(corpus)
        stretches = passing.stretches
        assert [s.first for s in stretches] == sorted(s.first for s in stretches)
        assert all(a.last < b.first for a, b in zip(stretches, stretches[1:]))        # apart, in order
        assert [r for r in want if not any(s.first <= r <= s.last for s in stretches)] == []
        for s in stretches:
            inside = [r for r in rowids if s.first <= r <= s.last]
            assert s.first in want and s.last in want                                   # no wider than it must be
            assert s.whole == all(r in want for r in inside)
        assert bool(stretches) == bool(want)
        assert len(stretches) <= table_mod.MAX_STRETCHES


def test_a_big_gap_is_left_out_and_a_small_one_is_not(corpus, monkeypatch):
    table = corpus.table()
    rowids = every_rowid(corpus)                     # 9 Record, 9 Statutes, 5 Globe, 2 Record
    debates = table.passing(None, None, None, {"CRECB-scanned", "globe"})
    monkeypatch.setattr(table_mod, "GAP_SHARE", 4)   # a gap of 25 // 4 = 6 passages or more is left out
    debates = table_mod.PassageTable.read(corpus.conn).passing(None, None, None, {"CRECB-scanned", "globe"})
    assert [(s.first, s.last, s.whole) for s in debates.stretches] == [(rowids[0], rowids[8], True),
                                                                      (rowids[18], rowids[24], True)]
    public = table_mod.PassageTable.read(corpus.conn).passing(None, None, {"public-law"}, {"statutes"})
    assert [(s.first, s.last, s.whole) for s in public.stretches] == [(rowids[9], rowids[17], False)]


def test_the_table_is_read_once_while_the_index_is_unchanged(corpus):
    first, reading = statements(corpus, corpus.table)
    assert any(READS_PASSAGE_ROWS.search(s) for s in reading)            # it was read just now
    again, asked = statements(corpus, corpus.table)
    assert again is first and asked == []
    with Index(corpus.home, readonly=True) as other:                      # another opening of the same index shares it
        shared, asked = statements(other, other.table)
        assert shared is first and asked == []


def test_reading_the_table_never_reads_a_passage_s_text(corpus):
    plan = " ".join(str(row) for row in corpus.conn.execute("EXPLAIN QUERY PLAN " + table_mod.PASSAGES))
    assert "COVERING INDEX" in plan


def test_a_writer_s_own_additions_are_in_its_next_table(tmp_path):
    with Index(tmp_path / "home") as ix:
        fill(ix)
        before = ix.table()
        add(ix, f.unit("R1899", source="CRECB-scanned", day=date(1899, 1, 5), chamber="house", edition="bound"), (None, 3))
        after = ix.table()
        assert after is not before and len(after.ids) == len(before.ids) + 3
        assert after.facts(every_rowid(ix)) == ix.passage_facts(every_rowid(ix))


def test_a_reader_sees_what_was_added_after_it_opened(tmp_path):
    with Index(tmp_path / "home") as ix:
        fill(ix)
    reader = Index(tmp_path / "home", readonly=True)
    try:
        before = reader.table()
        with Index(tmp_path / "home") as writer:
            add(writer, f.unit("R1899", source="CRECB-scanned", day=date(1899, 1, 5), chamber="house", edition="bound"),
                (None, 3))
            writer.remove_source("globe")
        after = reader.table()
        rowids = every_rowid(reader)
        assert after is not before and after.ids.tolist() == rowids and len(rowids) == 25 + 3 - 5
        assert after.facts(rowids + before.ids.tolist()) == reader.passage_facts(rowids)   # the removed ones are gone
    finally:
        reader.close()


def test_a_change_that_keeps_the_file_s_size_and_time_is_seen(tmp_path):
    """A repair that rewrites rows in place (the Globe's dates were mended so) leaves the file the
    same size, and a file's time can be too coarse to tell two writes apart: SQLite's own change
    counter in the file's header still moves."""
    with Index(tmp_path / "home") as ix:
        fill(ix)
    db = tmp_path / "home" / index_mod.DB_NAME
    reader = Index(tmp_path / "home", readonly=True)
    try:
        before = reader.table()
        was = os.stat(db)
        senate = [r for r, (_debate, chamber) in before.facts(every_rowid(reader)).items() if chamber == "senate"]
        with Index(tmp_path / "home") as writer:
            writer.conn.execute("UPDATE debates SET chamber = 'house' WHERE chamber = 'senate'")
            writer.conn.execute("UPDATE passages SET chamber = 'house' WHERE chamber = 'senate'")
            writer.conn.commit()
        os.utime(db, ns=(was.st_atime_ns, was.st_mtime_ns))
        now = os.stat(db)
        assert (now.st_size, now.st_mtime_ns, now.st_ino) == (was.st_size, was.st_mtime_ns, was.st_ino)
        after = reader.table()
        assert senate and after is not before
        assert {after.facts(senate)[r][1] for r in senate} == {"house"}
        assert after.facts(every_rowid(reader)) == reader.passage_facts(every_rowid(reader))
    finally:
        reader.close()


def test_many_askers_at_once_share_one_reading(corpus, monkeypatch):
    """The site answers several requests at once, and each opens the index anew: the first reads
    the table and the others wait for it instead of reading 5 million rows each."""
    readings = []
    read = table_mod.PassageTable.read.__func__

    def slow_read(cls, conn):
        readings.append(threading.get_ident())
        time.sleep(0.05)
        return read(cls, conn)

    monkeypatch.setattr(table_mod.PassageTable, "read", classmethod(slow_read))
    got, errors = [], []

    def ask():
        try:
            with Index(corpus.home, readonly=True) as ix:
                got.append(ix.table())
        except Exception as e:  # noqa: BLE001 (a thread's failure must fail the test)
            errors.append(e)

    threads = [threading.Thread(target=ask) for _ in range(8)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    assert not errors and len(got) == 8 and len(readings) == 1
    assert all(table is got[0] for table in got)


def test_a_ranking_reads_the_table_once_however_often_the_index_changes_meanwhile(corpus, monkeypatch):
    """While an indexing run commits every few seconds, each look at the index finds it changed. A
    ranking takes the table once, at its start, and ranks from that one state: it does not read 5
    million rows again for the meaning step, the keyword step and the grouping."""
    readings, stamps = [], iter(range(1, 1000))
    read = table_mod.PassageTable.read.__func__
    stamp = Index._stamp

    def counted(cls, conn):
        readings.append(1)
        return read(cls, conn)

    monkeypatch.setattr(table_mod.PassageTable, "read", classmethod(counted))
    monkeypatch.setattr(Index, "_stamp", lambda self: (*stamp(self), next(stamps)))   # changed at every look
    model = FakeEmbedder(dims=8)
    settings = SearchSettings(meaning_pct=50, candidates=50, results=10, threshold_pct=0)
    for flt in (Filters(), Filters(chambers={"senate"}), Filters(sources={"statutes"})):
        readings.clear()
        ranking = search_mod.rank(corpus, model, "tariff wool", filters=flt, settings=settings)
        assert ranking.debates and len(readings) == 1


def test_an_empty_index_has_an_empty_table(tmp_path):
    with Index(tmp_path / "home") as ix:
        table = ix.table()
        assert len(table.ids) == 0 and table.facts([1, 2]) == {} and table.totals([1]) == {}
        passing = table.passing(None, None, None, None)
        assert passing.stretches == [] and passing.count == 0
        assert passing.of(np.array([1, 5], dtype=np.int64)).tolist() == [False, False]
