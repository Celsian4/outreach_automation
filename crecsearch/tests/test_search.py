from __future__ import annotations

from dataclasses import replace
from datetime import date

import numpy as np
import pytest

from crecsearch import search as search_mod
from crecsearch.embed import quantize
from crecsearch.index import Index
from crecsearch.search import (Filters, RankedDebate, SearchResult, SearchSettings, in_order, open_page, rank,
                               search)
from crecsearch.testing import factories as f
from crecsearch.testing.fakes import FakeEmbedder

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
    # A's on-topic passages share most words with the query, so their meaning scores clear 60% of the best
    a = [f"{topic} {filler('a', i, 1)}" for i in range(6)] + [filler("ax", i) for i in range(2)]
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
        # threshold 100: only rows tying the best meaning score extend the meaning ranking
        res = search(ix, emb, "wool tariff", filters=ALL, settings=SearchSettings(70, 3, 25, 50, 100))
        assert 1 <= len(res.debates) <= 6  # at most 3 from each side
        # threshold 0: every positive meaning row matches, so every debate is ranked
        res = search(ix, emb, "wool tariff", filters=ALL, settings=SearchSettings(70, 3, 25, 50, 0))
        assert len(res.debates) == 10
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
    # FTS operators, stopwords (any case) and one-character tokens are dropped
    assert search_mod.query_words('NEAR(x y) AND "wool" OR not § 1983 42 U.S.C. 🙂') == [
        "wool", "1983", "42"]
    assert search_mod.query_words("Debates on the tariff of 1890 in The Senate") == [
        "Debates", "tariff", "1890", "Senate"]
    assert search_mod.query_words("🙂 * (") == []
    assert search_mod.query_words("what is the a of on") == []
    assert len(search_mod.query_words(" ".join(f"w{i}" for i in range(100)))) == 64
    assert {"the", "on", "of", "and", "is", "what"} <= search_mod.STOPWORDS
    assert 100 <= len(search_mod.STOPWORDS) <= 140


def test_stopword_only_query_skips_keyword_side(tmp_path, emb, monkeypatch):
    ix = build(tmp_path / "h", [(f.unit("A"), [["the debate on the tariff of the day"]])], emb)
    calls = []
    real = ix.fts
    monkeypatch.setattr(ix, "fts", lambda *a, **k: calls.append(a) or real(*a, **k))
    try:
        search(ix, emb, "on the of a U S", filters=ALL, settings=SETTINGS)
        assert calls == []
        search(ix, emb, "on the tariff", filters=ALL, settings=SETTINGS)
        assert [c[0] for c in calls] == [["tariff"]]
    finally:
        ix.close()


def test_highlights_skip_stopwords_and_single_letters(tmp_path, emb):
    ix = build(tmp_path / "h", [(f.unit("A"), [["the tariff on wool in the U S market"]])], emb)
    try:
        res = search(ix, emb, "the tariff on U S wool", filters=ALL, settings=SETTINGS)
        p = res.debates[0].passages[0]
        assert [p.passage.text[s:e] for s, e in p.highlight] == ["tariff", "wool"]
    finally:
        ix.close()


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


class AxisEmbedder(FakeEmbedder):
    """Meaning scores set by the text: a passage "s70 ..." has cosine 0.70 with every query."""

    def _one(self, text: str) -> np.ndarray:
        v = np.zeros(self.dims, dtype=np.float32)
        tag = text.split()[0] if text.strip() else ""
        sim = int(tag[1:]) / 100 if tag[:1] == "s" and tag[1:].isdigit() else 0.0
        v[0], v[1] = sim, np.sqrt(1 - sim * sim)
        return v

    def query(self, text: str) -> np.ndarray:
        v = np.zeros(self.dims, dtype=np.float32)
        v[0] = 1.0
        return v


def _focus_corpus(tmp_path, emb):
    """F: 25 passages, 20 on topic (cosine .70), best ranked 50th. S: one stray #1 hit (.95) in 20.
    N0..N47: one .80 passage each in 20 (ranks 2-49)."""
    off = [f"s10 {filler('o', i, 3)}" for i in range(19)]
    units = [(f.unit("F"), [[f"s70 {filler('f', i, 3)}" for i in range(20)] + off[:5]]),
             (f.unit("S"), [["s95 stray mention"] + off])]
    units += [(f.unit(f"N{i}"), [[f"s80 {filler('n', i, 3)}"] + off]) for i in range(48)]
    return build(tmp_path / "h", units, emb)


@pytest.mark.parametrize("meaning_pct", [70, 100])
def test_focused_debate_beyond_candidates_beats_stray_top_hit(tmp_path, meaning_pct):
    emb = AxisEmbedder(DIMS)
    ix = _focus_corpus(tmp_path, emb)
    try:
        res = search(ix, emb, "topic", filters=ALL, settings=SearchSettings(meaning_pct, 10, 5, 50, 60))
        assert ids(res)[0] == "F-d0"
        top = res.debates[0]
        assert (top.matched, top.total) == (20, 25)
        assert [p.passage.text.split()[0] for p in top.passages] == ["s70"] * 3
        stray = next(h for h in res.debates if h.debate.debate_id == "S-d0")
        assert (stray.matched, stray.total) == (1, 20)
    finally:
        ix.close()


def test_matched_counts_whole_scan_against_best_meaning_score(tmp_path):
    emb = AxisEmbedder(DIMS)
    ix = _focus_corpus(tmp_path, emb)
    try:
        # threshold 80% of .95: .80 passes, .70 does not
        res = search(ix, emb, "topic", filters=ALL, settings=SearchSettings(100, 10, 100, 50, 80))
        got = {h.debate.debate_id: h.matched for h in res.debates}
        assert got.get("F-d0", 0) == 0 and got["S-d0"] == 1 and got["N7-d0"] == 1
        # threshold 5%: every positive passage counts
        res = search(ix, emb, "topic", filters=ALL, settings=SearchSettings(100, 10, 100, 50, 5))
        got = {h.debate.debate_id: (h.matched, h.total) for h in res.debates}
        assert got["F-d0"] == (25, 25) and got["S-d0"] == (20, 20)
    finally:
        ix.close()


def test_matched_respects_chamber_filter(tmp_path):
    emb = AxisEmbedder(DIMS)
    ix = build(tmp_path / "h", [
        (f.unit("H", chamber="house"), [["s95 house stray"]]),
        (f.unit("S", chamber="senate"), [["s50 a1 x", "s50 a2 x", "s10 a3 x"]]),
    ], emb)
    try:
        # best meaning score within the Senate is .50, so .50 passages clear 60% of it
        res = search(ix, emb, "topic", filters=Filters(None, None, {"senate"}, None),
                     settings=SearchSettings(100, 1, 25, 50, 60))
        assert [(h.debate.debate_id, h.matched, h.total) for h in res.debates] == [("S-d0", 2, 3)]
    finally:
        ix.close()


def test_kept_rows_capped(tmp_path, monkeypatch):
    emb = AxisEmbedder(DIMS)
    ix = _focus_corpus(tmp_path, emb)
    monkeypatch.setattr(search_mod, "MAX_KEPT_ROWS", 30)
    try:
        res = search(ix, emb, "topic", filters=ALL, settings=SearchSettings(100, 10, 100, 50, 60))
        got = {h.debate.debate_id: h.matched for h in res.debates}
        # the 30 best rows: S's .95, the 48 N's .80 trimmed to 29; F's .70 rows are past the cap
        assert sum(got.values()) == 30
        assert got.get("F-d0", 0) == 0
    finally:
        ix.close()


def test_keyword_only_settings_count_keyword_list(tmp_path, emb):
    ix = build(tmp_path / "h", [
        (f.unit("A"), [["wool tariff one", "wool tariff two", filler("a", 1)]]),
        (f.unit("B"), [["wool tariff three", filler("b", 1), filler("b", 2)]]),
    ], emb)
    try:
        res = search(ix, emb, "wool tariff", filters=ALL, settings=SearchSettings(0, 500, 25, 50, 60))
        assert [(h.debate.debate_id, h.matched, h.total) for h in res.debates] == [
            ("A-d0", 2, 3), ("B-d0", 1, 3)]
    finally:
        ix.close()


def test_top_k_ties_break_by_rowid():
    scores = np.array([5, 9, 5, 5, 7], dtype=np.int64)
    ids = np.array([40, 10, 30, 20, 50], dtype=np.int64)
    s, i = search_mod._top(scores, ids, 3)
    assert sorted(zip(i.tolist(), s.tolist())) == [(10, 9), (20, 5), (50, 7)]


# ---- rank once, open a slice, time each step -------------------------------------------------

def _nine(tmp_path, emb):
    units = [(f.unit(f"U{i}"), [[f"tariff {'wool ' * (i % 3)}{filler('n', i, 3 + i)}", filler("x", i)]])
             for i in range(9)]
    return build(tmp_path / "h", units, emb)


@pytest.mark.parametrize("meaning_pct", [0, 70, 100])
def test_rank_then_open_equals_search(tmp_path, emb, meaning_pct):
    ix = _nine(tmp_path, emb)
    try:
        s = SearchSettings(meaning_pct=meaning_pct, results=5)
        ranking = rank(ix, emb, "tariff wool", filters=ALL, settings=s)
        hits, ms = open_page(ix, ranking, 0, s.results)
        assert hits == search(ix, emb, "tariff wool", filters=ALL, settings=s).debates
        assert len(hits) == 5 and ms >= 0
        assert ranking.query == "tariff wool" and ranking.words == ("tariff", "wool")
    finally:
        ix.close()


def test_open_page_slices_join_up(tmp_path, emb):
    ix = _nine(tmp_path, emb)
    try:
        r = rank(ix, emb, "tariff", filters=ALL, settings=SETTINGS)
        whole = open_page(ix, r, 0, 9)[0]
        assert len(whole) == 9
        assert whole == open_page(ix, r, 0, 4)[0] + open_page(ix, r, 4, 5)[0]
        assert open_page(ix, r, 9, 5)[0] == []
        assert open_page(ix, r, -3, 2)[0] == whole[:2]
        assert open_page(ix, r, 0, 0)[0] == []
    finally:
        ix.close()


def test_keep_cuts_the_list_and_reports_how_many_were_found(tmp_path, emb):
    ix = _nine(tmp_path, emb)
    try:
        full = rank(ix, emb, "tariff", filters=ALL, settings=SETTINGS)
        cut = rank(ix, emb, "tariff", filters=ALL, settings=SETTINGS, keep=2)
        assert len(full.debates) == full.found == 9
        assert cut.debates == full.debates[:2] and cut.found == 9
        assert all(1 <= len(d.hits) <= 3 for d in full.debates)
    finally:
        ix.close()


def test_each_step_is_timed(tmp_path, emb, monkeypatch):
    ix = _nine(tmp_path, emb)
    ticks = iter(range(0, 100_000, 5))  # each look at the clock is 5 s later
    monkeypatch.setattr(search_mod, "_tick", lambda: next(ticks))
    try:
        res = search(ix, emb, "tariff", filters=ALL, settings=SETTINGS)
        t = res.timings
        assert min(t.embed, t.scan, t.lookup, t.keyword, t.group, t.open) >= 5000
        assert t.total == t.embed + t.scan + t.lookup + t.keyword + t.group + t.open
        both = t.plus(t)
        assert both.scan == 2 * t.scan and both.total == 2 * t.total
        off = search(ix, emb, "tariff", filters=ALL, settings=SearchSettings(meaning_pct=0)).timings
        assert off.embed == off.scan == off.lookup == 0 and off.keyword > 0  # a step that did not run
    finally:
        ix.close()


def test_rank_uses_a_vector_it_is_given(tmp_path, emb):
    class NoQuery(FakeEmbedder):
        def query(self, text):
            raise AssertionError("embedded again")

    ix = _nine(tmp_path, emb)
    try:
        r = rank(ix, NoQuery(DIMS), "tariff", filters=ALL, settings=SETTINGS, qvec=emb.query("tariff"))
        assert r.debates == rank(ix, emb, "tariff", filters=ALL, settings=SETTINGS).debates
        assert r.timings.embed == 0
    finally:
        ix.close()


def test_empty_query_ranks_nothing(tmp_path, emb):
    ix = _nine(tmp_path, emb)
    try:
        r = rank(ix, emb, "   ", filters=ALL, settings=SETTINGS)
        assert r.debates == () and r.found == 0 and open_page(ix, r, 0, 5)[0] == []
    finally:
        ix.close()


# ---- words in quotes: every result must have them ------------------------------------------------
@pytest.mark.parametrize("query, phrases, words", [
    ('"free silver" coinage', ["free silver"], ["coinage"]),
    ("\u201cfree silver\u201d and \u201cgold standard\u201d", ["free silver", "gold standard"], []),  # as a Mac types them
    ('"to be or not to be"', ["to be or not to be"], []),     # common words count inside quotes
    ('"tariff" wool', ["tariff"], ["wool"]),
    ('"Free  Silver" "free silver"', ["Free Silver"], []),    # said twice
    ('silver "coinage', [], ["silver", "coinage"]),           # a quote never closed
    ('"" "*" "_" wool', [], ["wool"]),                        # nothing to look for between them
    ('5" and 8" guns "free silver"', ["free silver"], ["guns"]),              # inches
    ('"foo \u201cfree silver\u201d baz" wool', ["foo \u201cfree silver\u201d baz"], ["wool"]),   # quotes in quotes
    ('\u201cfree silver" wool', ["free silver"], ["wool"]),   # one of each
    ('"wool\0tariff"', ["wool tariff"], []),
    ("Lincoln's 'free silver'", [], ["Lincoln", "free", "silver"]),
])
def test_quoted_phrases_are_read_from_the_query(query, phrases, words):
    assert search_mod.query_phrases(query) == phrases
    assert search_mod.loose_words(query) == words


@pytest.mark.parametrize("meaning_pct", [0, 70, 100])
def test_a_quoted_phrase_is_required_at_every_balance(tmp_path, meaning_pct):
    emb = FakeEmbedder(DIMS)
    s = SearchSettings(meaning_pct, 500, 25, 50, 60)
    ix = build(tmp_path / "h", [
        (f.unit("HAS"), [["the free silver coinage question", "silver coinage"]]),
        (f.unit("APART"), [["silver coinage is free"]]),
        (f.unit("BOTH"), [["free silver coinage against the gold standard"]])], emb)
    try:
        def found(query, flt=ALL):
            return search(ix, emb, query, filters=flt, settings=s).debates

        assert {h.debate.debate_id for h in found("free silver coinage")} == {"HAS-d0", "APART-d0", "BOTH-d0"}
        hits = found('"free silver" coinage')
        assert {h.debate.debate_id for h in hits} == {"HAS-d0", "BOTH-d0"}
        assert all("free silver" in p.passage.text for h in hits for p in h.passages)
        assert [h.debate.debate_id for h in found('"free silver" "gold standard"')] == ["BOTH-d0"]
        assert found('"silver gold" coinage') == []
        assert found('"free silver" coinage', Filters(None, None, {"house"}, None)) == []
    finally:
        ix.close()


def test_a_required_passage_is_found_however_far_down_the_meaning_list(tmp_path):
    emb = AxisEmbedder(DIMS)
    units = [(f.unit(f"N{i}"), [[f"s90 {filler('n', i, 3)}"]]) for i in range(30)]
    units.append((f.unit("RARE"), [["s20 a stray habeas corpus mention"]]))
    ix = build(tmp_path / "h", units, emb)
    try:
        s = SearchSettings(100, 5, 25, 50, 60)
        assert ids(search(ix, emb, '"habeas corpus" topic', filters=ALL, settings=s)) == ["RARE-d0"]
    finally:
        ix.close()


def test_a_phrase_nowhere_in_the_index_skips_the_model(tmp_path, emb):
    ix = build(tmp_path / "h", [(f.unit("A"), [["wool tariff"]])], emb)

    class NoQuery(FakeEmbedder):
        def query(self, text):
            raise AssertionError("not needed")

    try:
        r = rank(ix, NoQuery(DIMS), '"wool subsidy" tariff', filters=ALL, settings=SETTINGS)
        assert r.debates == () and r.found == 0 and r.phrases == ("wool subsidy",)
    finally:
        ix.close()


def test_a_phrase_lights_up_whole_and_its_words_alone_do_not(tmp_path, emb):
    text = "silver was free then; the Free Silver men wanted coinage"
    ix = build(tmp_path / "h", [(f.unit("A"), [[text]])], emb)
    try:
        p = search(ix, emb, '"free silver" coinage', filters=ALL, settings=SETTINGS).debates[0].passages[0]
        assert [text[a:b] for a, b in p.highlight] == ["Free Silver", "coinage"]
        assert [text[a:b] for a, b in p.phrases] == ["Free Silver"]
        assert search(ix, emb, "coinage", filters=ALL, settings=SETTINGS).debates[0].passages[0].phrases == []
    finally:
        ix.close()


# ---- the kept list in another order ---------------------------------------------------------

_SIX = {  # debate: (day, chamber, source)
    "A-d0": (date(1900, 5, 1), "senate", "CREC"),
    "B-d0": (date(1890, 1, 1), "house", "CREC"),
    "C-d0": (date(1870, 3, 3), "senate", "GLOBE"),
    "D-d0": (date(1870, 3, 3), "house", "GLOBE"),
    "E-d0": (date(1900, 5, 1), "house", "CREC"),
    "F-d0": (date(1895, 7, 4), "extensions", "CREC"),
}


def _six(tmp_path, emb):
    """Six one-passage debates on the wool tariff: three days, three chambers, two sources."""
    units = [(f.unit(name[0], source=source, day=day, chamber=chamber, edition="bound"),
              [[f"wool tariff {'wool ' * i}{filler('s', i, 2 + i)}"]])
             for i, (name, (day, chamber, source)) in enumerate(_SIX.items())]
    ix = build(tmp_path / "h", units, emb)
    ranking = rank(ix, emb, "wool tariff", filters=ALL, settings=SETTINGS)
    assert sorted(d.debate_id for d in ranking.debates) == sorted(_SIX)
    return ix, ranking


def _order(ranking) -> list[str]:
    return [d.debate_id for d in ranking.debates]


def _best_first(ranking, key) -> list[str]:
    """The ranking's debates by `key`, the ones level on it left best match first."""
    return sorted(_order(ranking), key=key)   # sorted() keeps the order of equals


def test_oldest_and_newest_first_leave_a_day_s_debates_best_match_first(tmp_path, emb):
    ix, r = _six(tmp_path, emb)
    try:
        oldest, newest = in_order(ix, r, ["oldest"]), in_order(ix, r, ["newest"])
        assert _order(oldest) == _best_first(r, lambda d: _SIX[d][0])
        assert _order(newest) == _best_first(r, lambda d: -_SIX[d][0].toordinal())
        assert [_SIX[d][0].year for d in _order(oldest)] == [1870, 1870, 1890, 1895, 1900, 1900]
        assert [_SIX[d][0].year for d in _order(newest)] == [1900, 1900, 1895, 1890, 1870, 1870]
        best = _order(r)   # the two of one day keep the order they were ranked in, either way round
        for order in (_order(oldest), _order(newest)):
            assert (order.index("C-d0") < order.index("D-d0")) == (best.index("C-d0") < best.index("D-d0"))
            assert (order.index("A-d0") < order.index("E-d0")) == (best.index("A-d0") < best.index("E-d0"))
    finally:
        ix.close()


def test_a_list_in_another_order_is_the_same_list_and_opens_the_same(tmp_path, emb):
    ix, r = _six(tmp_path, emb)
    try:
        oldest = in_order(ix, r, ["oldest"])
        assert set(oldest.debates) == set(r.debates) and len(oldest.debates) == 6
        assert replace(oldest, debates=r.debates) == r   # nothing else about the search changes
        as_ranked = {h.debate.debate_id: h for h in open_page(ix, r, 0, 6)[0]}
        opened = open_page(ix, oldest, 0, 4)[0] + open_page(ix, oldest, 4, 4)[0]
        assert [h.debate.debate_id for h in opened] == _order(oldest)
        assert all(h == as_ranked[h.debate.debate_id] for h in opened)
    finally:
        ix.close()


def test_chambers_and_sources_come_in_the_order_asked_for_then_by_name(tmp_path, emb):
    ix, r = _six(tmp_path, emb)
    try:
        by_chamber = in_order(ix, r, ["chamber"], chambers=("senate", "house"))
        assert [_SIX[d][1] for d in _order(by_chamber)] == ["senate"] * 2 + ["house"] * 3 + ["extensions"]
        assert _order(by_chamber) == _best_first(r, lambda d: ("senate", "house", "extensions").index(_SIX[d][1]))
        unnamed = in_order(ix, r, ["chamber"])   # no order given: by name
        assert [_SIX[d][1] for d in _order(unnamed)] == ["extensions"] + ["house"] * 3 + ["senate"] * 2
        by_source = in_order(ix, r, ["source"], sources=("GLOBE", "CREC"))
        assert [_SIX[d][2] for d in _order(by_source)] == ["GLOBE"] * 2 + ["CREC"] * 4
        assert _order(by_source) == _best_first(r, lambda d: _SIX[d][2] != "GLOBE")
    finally:
        ix.close()


def test_a_second_level_orders_the_debates_level_on_the_first(tmp_path, emb):
    ix, r = _six(tmp_path, emb)
    try:
        chambers = ("senate", "house", "extensions")
        chamber_then_oldest = in_order(ix, r, ["chamber", "oldest"], chambers=chambers)
        assert _order(chamber_then_oldest) == ["C-d0", "A-d0", "D-d0", "B-d0", "E-d0", "F-d0"]
        oldest_then_chamber = in_order(ix, r, ["oldest", "chamber"], chambers=chambers)
        assert _order(oldest_then_chamber) == ["C-d0", "D-d0", "B-d0", "F-d0", "A-d0", "E-d0"]
        source_then_newest = in_order(ix, r, ["source", "newest"], sources=("CREC", "GLOBE"))
        assert _order(source_then_newest)[:2] in (["A-d0", "E-d0"], ["E-d0", "A-d0"])
        assert _order(source_then_newest)[2:4] == ["F-d0", "B-d0"]
        assert set(_order(source_then_newest)[4:]) == {"C-d0", "D-d0"}
    finally:
        ix.close()


@pytest.mark.parametrize("by", [[], ["relevance"], ["no-such-order"], [""], ["relevance", "nonsense"]])
def test_no_order_asked_for_leaves_the_list_best_match_first(tmp_path, emb, by):
    ix, r = _six(tmp_path, emb)
    try:
        assert in_order(ix, r, by) is r
    finally:
        ix.close()


def test_names_that_are_no_order_are_passed_over(tmp_path, emb):
    ix, r = _six(tmp_path, emb)
    try:
        assert in_order(ix, r, ["relevance", "oldest", "?"]) == in_order(ix, r, ["oldest"])
    finally:
        ix.close()


def test_a_debate_gone_since_the_ranking_goes_last(tmp_path, emb):
    ix, r = _six(tmp_path, emb)
    try:
        gone = RankedDebate(debate_id="GONE-d0", score=2.0, matched=1, total=1, hits=((1.0, 10 ** 6),))
        with_gone = replace(r, debates=(gone, *r.debates))
        for by in (["oldest"], ["newest"], ["chamber"], ["source", "oldest"]):
            ordered = in_order(ix, with_gone, by)
            assert _order(ordered)[-1] == "GONE-d0" and _order(ordered)[:-1] == _order(in_order(ix, r, by))
        assert len(open_page(ix, in_order(ix, with_gone, ["oldest"]), 0, 10)[0]) == 6
    finally:
        ix.close()


def test_an_empty_list_has_no_order_to_change(tmp_path, emb):
    ix, r = _six(tmp_path, emb)
    try:
        none = rank(ix, emb, "", filters=ALL, settings=SETTINGS)
        assert in_order(ix, none, ["oldest"]).debates == ()
    finally:
        ix.close()
