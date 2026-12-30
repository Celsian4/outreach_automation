"""Neighbouring passages scored together: runs of consecutive passages as a third ranking."""
from __future__ import annotations

from dataclasses import replace

import numpy as np
import pytest

from crecsearch import search as search_mod
from crecsearch.embed import quantize
from crecsearch.index import Index
from crecsearch.search import RRF_K, Filters, SearchSettings, rank
from crecsearch.testing import factories as f

ALL = Filters()
ALONE = SearchSettings(meaning_pct=100, focus_pct=100)
TOGETHER = replace(ALONE, run_length=2, run_weight_pct=100)


def at(*parts: float) -> list[float]:
    """A unit vector whose first number is the passage's meaning score; the rest say how."""
    left = max(0.0, 1.0 - sum(p * p for p in parts))
    return [*parts, *[0.0] * (7 - len(parts)), left ** 0.5]


Q = np.array(at(1.0), dtype=np.float32)


def build(home, units, *, texts=None, drop=()) -> Index:
    """units: [(unit, [[vector per passage] per debate])]; `drop`: passage ids removed afterwards."""
    with Index(home) as ix:
        for u, debates in units:
            words = [[(texts or {}).get((u.unit_id, d, p), f"{u.unit_id} {d} {p}") for p in range(len(vs))]
                     for d, vs in enumerate(debates)]
            u, dps = f.unit_with(u, *words)
            ix.add(u, dps, quantize(np.array([v for vs in debates for v in vs], dtype=np.float32)))
        ix.flush_shards()
        if drop:
            ix.remove_passages([row for row, pid in ix.conn.execute("SELECT id, passage_id FROM passages") if pid in drop])
    return Index(home, readonly=True)


def order(ranking) -> list[str]:
    return [d.debate_id for d in ranking.debates]


def ranked(ix, settings, query="topic", filters=ALL):
    return rank(ix, None, query, filters=filters, settings=settings, qvec=Q)


# Two passages that each hold half the topic (their other halves differ) against one passage that is
# better than either alone, beside a neighbour on something else.
HALVES = [at(0.6, 0.0, 0.8), at(0.6, 0.0, -0.8)]
LONE = [at(0.7, 0.71), at(0.0, 0.0, 0.0, 1.0)]


def test_two_halves_of_the_topic_beat_one_better_passage_only_when_read_together(tmp_path):
    with build(tmp_path / "h", [(f.unit("L"), [LONE]), (f.unit("H"), [HALVES])]) as ix:
        assert order(ranked(ix, ALONE)) == ["L-d0", "H-d0"]
        assert order(ranked(ix, TOGETHER)) == ["H-d0", "L-d0"]


def test_off_is_todays_search_whatever_the_weight(tmp_path):
    with build(tmp_path / "h", [(f.unit("L"), [LONE]), (f.unit("H"), [HALVES])]) as ix:
        today = ranked(ix, ALONE)
        for off in (dict(run_length=1, run_weight_pct=100), dict(run_length=3, run_weight_pct=0)):
            got = ranked(ix, replace(ALONE, **off))
            assert got.debates == today.debates and got.found == today.found
    assert SearchSettings().run_length == 1


def test_a_run_never_crosses_debates_or_a_removed_passage(tmp_path):
    other = at(0.1, 0.0, 0.0, 0.0, 0.99)
    units = [(f.unit("L"), [[LONE[0], LONE[0]]]), (f.unit("X"), [HALVES[:1], HALVES[1:]]),
             (f.unit("G"), [[HALVES[0], other, HALVES[1]]])]
    with build(tmp_path / "h", units, drop={"G-d0-p1"}) as ix:
        assert ix.debate("G-d0")[2][1].ordinal == 2   # the middle passage is gone
        assert order(ranked(ix, TOGETHER))[0] == "L-d0"


def test_what_matched_is_still_counted_passage_by_passage(tmp_path):
    with build(tmp_path / "h", [(f.unit("L"), [LONE]), (f.unit("H"), [HALVES])]) as ix:
        for settings in (ALONE, TOGETHER):
            got = {d.debate_id: (d.matched, d.total) for d in ranked(ix, settings).debates}
            assert got == {"L-d0": (1, 2), "H-d0": (2, 2)}


def test_the_weight_is_shared_between_a_passage_and_its_run(tmp_path):
    with build(tmp_path / "h", [(f.unit("L"), [LONE]), (f.unit("H"), [HALVES])]) as ix:
        got = {d.debate_id: d.score for d in ranked(ix, replace(TOGETHER, run_weight_pct=25)).debates}
    lone = 0.75 / (RRF_K + 1) + 0.25 / (RRF_K + 2)
    half = 0.75 / (RRF_K + 2) + 0.25 / (RRF_K + 1)
    assert got["L-d0"] == pytest.approx(1.0) and got["H-d0"] == pytest.approx(half / lone)


def test_a_quoted_phrase_may_have_its_neighbour_beside_it_but_only_it_is_ranked(tmp_path):
    texts = {("H", 0, 0): "free silver", ("L", 0, 0): "free silver"}
    with build(tmp_path / "h", [(f.unit("L"), [LONE]), (f.unit("H"), [HALVES]), (f.unit("N"), [HALVES])],
               texts=texts) as ix:
        got = ranked(ix, TOGETHER, '"free silver"')
        assert order(got) == ["H-d0", "L-d0"]
        opened, _ms = search_mod.open_page(ix, got, 0, 9)
        assert [[p.passage.passage_id for p in h.passages] for h in opened] == [["H-d0-p0"], ["L-d0-p0"]]


@pytest.mark.parametrize("weight", [0, 50, 100])
def test_every_passage_above_the_cutoff_is_still_found_at_any_weight(tmp_path, weight):
    with build(tmp_path / "h", [(f.unit(f"U{n}"), [HALVES]) for n in range(6)]) as ix:
        got = ranked(ix, replace(TOGETHER, candidates=2, run_weight_pct=weight))
        assert got.found == 6


def test_a_passage_the_table_does_not_hold_takes_no_runs_place():
    mat = quantize(np.array([HALVES[0], HALVES[1], LONE[0]], dtype=np.float32))
    q = quantize(Q).astype(np.float32).ravel()
    for gone in ([0, 0, 7], [0, 0, 0]):       # removed by another process since the shard was opened
        _own, _scores, runs = search_mod._run_scores(mat, None, np.array([4, 5, 6]), np.array(gone), q, 2, None)
        assert runs.tolist() == [6 * search_mod._RUN_CODE + 1] * (gone[2] > 0)


# ---- against a plain, slow reading of the same rules ----------------------------------------

def plain_runs(rows, run, k, chambers=None, required=None):
    """rows: {rowid: (debate, chamber, int8 vector)}."""
    q = quantize(Q).astype(float).ravel()
    stretches, last = [], None
    for rowid in sorted(rows):
        if last is None or rowid != last + 1 or rows[rowid][0] != rows[last][0]:
            stretches.append([])
        stretches[-1].append(rowid)
        last = rowid
    runs = []
    for s in stretches:
        if chambers and rows[s[0]][1] not in chambers:
            continue
        size = min(run, len(s))
        for i in range(len(s) - size + 1):
            some = s[i:i + size]
            if required is not None and not required & set(some):
                continue
            total = sum(rows[r][2].astype(float) for r in some)
            score = float(total @ q) / float(np.linalg.norm(total))
            if score > 0:
                runs.append((-score, some))
    out, taken = [], set()
    for _score, some in sorted(runs):
        if len(out) < k and not taken & set(some):
            taken |= set(some)
            out.append([r for r in some if required is None or r in required])
    return out


@pytest.mark.parametrize("block", [1, 7, 65536])
def test_the_same_as_a_plain_reading_of_the_rules(tmp_path, monkeypatch, block):
    monkeypatch.setattr(search_mod, "_SCAN_ROWS", block)
    monkeypatch.setattr(search_mod, "_RUN_ROWS", block)
    rng = np.random.default_rng(3)
    units, number = [], 0
    for u in range(12):
        debates = []
        for _ in range(rng.integers(1, 5)):
            v = rng.normal(size=(rng.integers(1, 9), 8)) + Q * rng.uniform(-1, 2)
            debates.append((v / np.linalg.norm(v, axis=1, keepdims=True)).tolist())
        units.append((f.unit(f"U{u}", chamber="house" if u % 3 else "senate"), debates))
    all_ids = [f"U{u}-d{d}-p{p}" for u, (_unit, ds) in enumerate(units) for d, vs in enumerate(ds) for p in range(len(vs))]
    drop = set(rng.choice(all_ids, 12, replace=False).tolist())
    with build(tmp_path / "h", units, drop=drop) as ix:
        table = ix.table()
        rows = {int(i): (*table.facts([int(i)])[int(i)], mat[n].copy()) for mat, ids in ix.vectors() for n, i in enumerate(ids)}
        assert len(rows) == len(all_ids) - 12
        some = np.zeros(max(rows) - 3, dtype=bool)          # shorter than the rowids, as a real one can be
        some[rng.choice(len(some), 25, replace=False)] = True
        for run in (2, 3, 5, 10):
            for k in (1, 4, 500):
                for chambers in (None, {"senate"}):
                    for required in (None, some):
                        got = search_mod._meaning(ix, Q, Filters(chambers=chambers), k, 60, table, required, run)
                        wanted = None if required is None else set(np.flatnonzero(required).tolist())
                        assert got[3] == plain_runs(rows, run, k, chambers, wanted)
                        alone = search_mod._meaning(ix, Q, Filters(chambers=chambers), k, 60, table, required)
                        assert got[:3] == alone[:3] and alone[3] == []
