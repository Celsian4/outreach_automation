from __future__ import annotations

from datetime import date

import numpy as np
import pytest

from crecsearch import search as search_mod
from crecsearch.embed import quantize
from crecsearch.index import Index
from crecsearch.search import Filters, SearchResult, SearchSettings, search
from tests.crecsearch import factories as f
from tests.crecsearch.fakes import FakeEmbedder

DIMS = 64
ALL = Filters(None, None, None, None)
SETTINGS = SearchSettings(meaning_pct=70, candidates=500, results=25, focus_pct=50, threshold_pct=60)


def filler(tag: str, i: int, n: int = 12) -> str:
    """Words no query uses, distinct per passage."""
    return " ".join(f"{tag}{i}w{j}" for j in range(n))


def build(home, units: list[tuple], emb: FakeEmbedder | None = None) -> Index:
    """Add (unit, [[passage texts per debate], ...]) items, flush, reopen read-only."""
    emb = emb or FakeEmbedder(DIMS)
    with Index(home) as ix:
        for u, debates in units:
            u, dps = f.unit_with(u, *debates)
            texts = [p.text for _, ps in dps for p in ps]
            ix.add(u, dps, quantize(emb.documents(texts)).reshape(len(texts), -1))
        ix.flush_shards()
    return Index(home, readonly=True)


@pytest.fixture
def emb():
    return FakeEmbedder(DIMS)


def ids(result: SearchResult) -> list[str]:
    return [h.debate.debate_id for h in result.debates]


def test_focused_debate_beats_single_strong_mention(tmp_path, emb):
    topic = "tariff duties on imported wool"
    a = [f"{topic} {filler('a', i, 6)}" for i in range(6)] + [filler("ax", i) for i in range(2)]
    b = [f"{topic} {topic} wool tariff"] + [filler("b", i) for i in range(19)]
    ix = build(tmp_path / "h", [(f.unit("A"), [a]), (f.unit("B"), [b])], emb)
    try:
        res = search(ix, emb, "wool tariff", filters=ALL, settings=SETTINGS)
        assert ids(res)[:2] == ["A-d0", "B-d0"]
        hit_a, hit_b = res.debates[:2]
        assert (hit_a.matched, hit_a.total) == (6, 8)
        assert hit_b.total == 20 and hit_b.matched >= 1
        assert hit_a.score > hit_b.score
        assert 1 <= len(hit_a.passages) <= 3
        assert hit_a.unit.unit_id == "A"
        # highlights are spans of query words (stemmed) in the excerpt
        p = hit_a.passages[0]
        words = {p.passage.text[s:e].lower() for s, e in p.highlight}
        assert words == {"wool", "tariff"}
    finally:
        ix.close()


def test_highlight_matches_stems(tmp_path, emb):
    ix = build(tmp_path / "h", [(f.unit("A"), [["The Tariffs were debated; tariff reform and DEBATING TARIFFS!"]])], emb)
    try:
        res = search(ix, emb, "tariff debate", filters=ALL, settings=SETTINGS)
        [hit] = res.debates
        p = hit.passages[0]
        assert [p.passage.text[s:e] for s, e in p.highlight] == ["Tariffs", "debated", "tariff", "DEBATING", "TARIFFS"]
    finally:
        ix.close()


class BlindEmbedder(FakeEmbedder):
    """Query vector matches nothing: only the keyword side can find anything."""

    def query(self, text: str) -> np.ndarray:
        return np.zeros(self.dims, dtype=np.float32)


def test_keyword_only_match_found(tmp_path, emb):
    ix = build(tmp_path / "h", [
        (f.unit("A"), [[filler("a", i) for i in range(5)]]),
        (f.unit("B"), [["the Posse Comitatus Act was cited", filler("b", 1)]]),
    ], emb)
    try:
        res = search(ix, BlindEmbedder(DIMS), "Posse Comitatus", filters=ALL, settings=SETTINGS)
        assert ids(res) == ["B-d0"]
        assert res.debates[0].matched == 1
    finally:
        ix.close()


def test_meaning_only_match_found(tmp_path, emb):
    ix = build(tmp_path / "h", [
        (f.unit("A"), [["silver coinage silver coinage"]]),
        (f.unit("B"), [[filler("b", 1)]]),
    ], emb)
    try:
        # meaning_pct 100: the keyword side has no weight, so the meaning side alone finds A
        res = search(ix, emb, "silver coinage", filters=ALL,
                     settings=SearchSettings(100, 500, 25, 50, 60))
        assert ids(res)[0] == "A-d0"
    finally:
        ix.close()


def _three_eras(tmp_path, emb):
    text = [["silver coinage and the gold standard"]]
    return build(tmp_path / "h", [
        (f.unit("A", day=date(1900, 1, 2), chamber="house", source="CRECB-scanned", edition="bound"), text),
        (f.unit("B", day=date(1950, 1, 2), chamber="senate", source="CRECB-digital", edition="bound"), text),
        (f.unit("C", day=date(2020, 1, 2), chamber="senate"), text),
    ], emb)


@pytest.mark.parametrize("meaning_pct", [0, 70, 100])
def test_filters_years_chamber_source(tmp_path, emb, meaning_pct):
    ix = _three_eras(tmp_path, emb)
    settings = SearchSettings(meaning_pct, 500, 25, 50, 60)

    def got(flt):
        return sorted(h.unit.unit_id for h in search(ix, emb, "silver coinage", filters=flt,
                                                      settings=settings).debates)
    try:
        assert got(ALL) == ["A", "B", "C"]
        assert got(Filters(1940, None, None, None)) == ["B", "C"]
        assert got(Filters(None, 1950, None, None)) == ["A", "B"]
        assert got(Filters(None, None, {"senate"}, None)) == ["B", "C"]
        assert got(Filters(None, None, None, {"CRECB-scanned", "CREC"})) == ["A", "C"]
        assert got(Filters(1940, None, {"house"}, None)) == []
        assert got(Filters(1940, 2000, {"senate"}, {"CRECB-digital"})) == ["B"]
    finally:
        ix.close()


def test_chamber_filter_overfetches_meaning_side(tmp_path, emb):
    """The 150 strongest meaning hits are House; the Senate ones still fill the candidates."""
    topic = "railroad rate regulation"
    house = (f.unit("H", chamber="house"), [[topic] for _ in range(150)])
    senate = [(f.unit(f"S{i}", chamber="senate"), [[f"{topic} {filler('s', i, 3)}"]]) for i in range(3)]
    ix = build(tmp_path / "h", [house] + senate, emb)
    meaning_only = SearchSettings(100, 5, 25, 50, 0)
    try:
        unfiltered = search(ix, emb, topic, filters=ALL, settings=meaning_only)
        assert {h.unit.unit_id for h in unfiltered.debates} == {"H"}
        res = search(ix, emb, topic, filters=Filters(None, None, {"senate"}, None), settings=meaning_only)
        assert sorted(h.unit.unit_id for h in res.debates) == ["S0", "S1", "S2"]
    finally:
        ix.close()


def test_dims_mismatch_is_an_error(tmp_path, emb):
    ix = build(tmp_path / "h", [(f.unit("A"), [["wool"]])], emb)
    try:
        with pytest.raises(ValueError, match="dims"):
            search(ix, FakeEmbedder(DIMS * 2), "wool", filters=ALL, settings=SETTINGS)
    finally:
        ix.close()


def test_results_and_candidates_limits(tmp_path, emb):
    units = [(f.unit(f"U{i}"), [[f"wool tariff {filler('u', i, 3)}"]]) for i in range(10)]
    ix = build(tmp_path / "h", units, emb)
    try:
        res = search(ix, emb, "wool tariff", filters=ALL, settings=SearchSettings(70, 500, 4, 50, 60))
        assert len(res.debates) == 4
        scores = [h.score for h in res.debates]
        assert scores == sorted(scores, reverse=True)
        res = search(ix, emb, "wool tariff", filters=ALL, settings=SearchSettings(70, 3, 25, 50, 0))
        assert 1 <= len(res.debates) <= 6  # at most 3 from each side
    finally:
        ix.close()


@pytest.mark.parametrize("query", ['"', "*", "AND", "NEAR(x y)", "(", "§ 1983", "42 U.S.C.",
                                   "🙂", "x" * 5000, "OR NOT", "col:val", "_", "a\"b*c", ""])
def test_query_syntax_is_plain_words(tmp_path, emb, query):
    ix = build(tmp_path / "h", [(f.unit("A"), [["42 U.S.C. § 1983 and NEAR the AND gate (x y)"]])], emb)
    try:
        res = search(ix, emb, query, filters=ALL, settings=SETTINGS)
        assert isinstance(res, SearchResult)
    finally:
        ix.close()


def test_query_words():
    assert search_mod.query_words('NEAR(x y) AND "wool" OR not § 1983 42 U.S.C. 🙂') == [
        "x", "y", "wool", "not", "1983", "42", "U", "S", "C"]
    assert search_mod.query_words("🙂 * (") == []
    assert len(search_mod.query_words(" ".join(f"w{i}" for i in range(100)))) == 64


def test_long_query_truncated(tmp_path, emb):
    seen = []

    class Spy(FakeEmbedder):
        def query(self, text):
            seen.append(text)
            return super().query(text)

    ix = build(tmp_path / "h", [(f.unit("A"), [["x"]])], emb)
    try:
        search(ix, Spy(DIMS), "x " * 3000, filters=ALL, settings=SETTINGS)
        assert len(seen[0]) == 2000
    finally:
        ix.close()


def test_empty_index_returns_no_results_and_coverage(tmp_path, emb):
    Index(tmp_path / "h").close()
    with Index(tmp_path / "h", readonly=True) as ix:
        res = search(ix, emb, "wool tariff", filters=ALL, settings=SETTINGS)
        assert res.debates == []
        assert res.coverage == {}


def test_coverage_reported(tmp_path, emb):
    ix = _three_eras(tmp_path, emb)
    try:
        res = search(ix, emb, "nothing matches zzz", filters=ALL, settings=SETTINGS)
        assert res.coverage == ix.coverage()
        assert res.coverage["CREC"] == {2020: 1}
    finally:
        ix.close()


def test_elapsed_ms_reported(tmp_path, emb, monkeypatch):
    ix = _three_eras(tmp_path, emb)
    ticks = iter([10.0, 10.25])
    monkeypatch.setattr(search_mod, "_now", lambda: next(ticks))
    try:
        res = search(ix, emb, "silver", filters=ALL, settings=SETTINGS)
        assert res.elapsed_ms == 250
    finally:
        ix.close()


def test_defaults():
    s = SearchSettings()
    assert (s.meaning_pct, s.candidates, s.results, s.focus_pct, s.threshold_pct) == (70, 500, 25, 50, 60)
    assert Filters() == ALL
