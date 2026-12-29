"""The search's results, pinned to what the engine returned before `search` was split into `rank`
and `open_page` for the website (commit c5a894b). `fixtures/search-golden.json` was written by
that commit's code, from the corpus and the cases below; today's code must return the same.

To write the file again (only when a change of results is meant), run this file with the code
whose results are to be kept, for example:

    git worktree add /tmp/before c5a894b
    PYTHONPATH=/tmp/before/crecsearch/src python crecsearch/tests/test_search_golden.py

Vectors here are whole numbers made from a hash of each word, so the scan's sums are exact and
the file holds on any machine (the usual stand-in model's vectors go through floating point)."""
from __future__ import annotations

import hashlib
import json
import random
import sys
from datetime import date
from pathlib import Path

import numpy as np

from crecsearch import search as search_mod
from crecsearch.index import Index
from crecsearch.search import Filters, SearchSettings, search
from crecsearch.testing import factories as f

GOLDEN = Path(__file__).parent / "fixtures" / "search-golden.json"
DIMS = 48
TOPICS = {"tariff": "tariff duties imported wool protection manufactures".split(),
          "silver": "silver coinage mint dollar bullion ratio".split(),
          "rail": "railroad land grant pacific company route".split(),
          "pension": "pension soldiers widows invalid service arrears".split()}
COMMON = "senator committee bill amendment president question house vote motion report".split()
QUERIES = ["tariff wool", "tariff duties on imported wool", "silver coinage at the mint", "railroad land grant",
           "pension", "absentword", "committee report on the bill"]
FILTERS = [Filters(None, None, None, None), Filters(1870, 1900, None, None), Filters(None, None, {"senate"}, None),
           Filters(None, None, None, {"statutes"}), Filters(1860, None, {"house"}, {"CRECB-scanned", "globe"}),
           Filters(1990, None, None, None)]


def word_vector(word: str) -> np.ndarray:
    """A word's vector: whole numbers from -3 to 3, from a hash of the word."""
    raw = hashlib.blake2b(word.encode(), digest_size=DIMS).digest()
    return np.frombuffer(raw, dtype=np.uint8).astype(np.int64) % 7 - 3


def text_vector(text: str) -> np.ndarray:
    total = np.zeros(DIMS, dtype=np.int64)
    for word in text.lower().split():
        total += word_vector(word)
    return np.clip(total, -127, 127).astype(np.int8)


class Hashed:
    """Stands in for the search model: `quantize` turns what `query` gives back into `text_vector`."""
    dims = DIMS

    def query(self, text: str) -> np.ndarray:
        return (text_vector(text).astype(np.float32) / np.float32(127)).reshape(1, -1)


def corpus() -> list[tuple]:
    """36 units of three sources, two chambers or kinds each, 1850 to 1935; every passage mixes one
    topic's words with common ones and two words of its own."""
    rng = random.Random(11)
    kinds = [("CRECB-scanned", "senate", 1875, 60), ("CRECB-scanned", "house", 1876, 60), ("globe", "house", 1850, 20),
             ("globe", "senate", 1851, 20), ("statutes", "public-law", 1880, 50), ("statutes", "private-law", 1881, 50)]
    units = []
    for n in range(36):
        source, chamber, first, span = kinds[n % len(kinds)]
        day = date(first + rng.randrange(span), 1 + rng.randrange(12), 1 + rng.randrange(28))
        debates = []
        for d in range(1 + rng.randrange(3)):
            topic = TOPICS[rng.choice(sorted(TOPICS))]
            passages = []
            for p in range(2 + rng.randrange(6)):
                words = rng.choices(topic, k=rng.randrange(7)) + rng.choices(COMMON, k=4 + rng.randrange(8))
                rng.shuffle(words)
                passages.append(" ".join(words + [f"u{n}d{d}p{p}a", f"u{n}d{d}p{p}b"]))
            debates.append(passages)
        units.append((f.unit(f"G{n:02d}", source=source, day=day, chamber=chamber, edition="bound"), debates))
    return units


def build(home: Path) -> Index:
    with Index(home) as ix:
        for u, debates in corpus():
            u, dps = f.unit_with(u, *debates)
            ix.add(u, dps, np.stack([text_vector(p.text) for _, ps in dps for p in ps]))
        ix.flush_shards()
    return Index(home, readonly=True)


def cases() -> list[tuple[str, SearchSettings, Filters]]:
    """140 searches drawn (always the same way) from every mix of topic, settings and filter."""
    rng = random.Random(5)
    out = []
    for _ in range(140):
        s = SearchSettings(meaning_pct=rng.choice([0, 30, 70, 100]), candidates=rng.choice([5, 50, 500]),
                           results=rng.choice([3, 10]), focus_pct=rng.choice([0, 50, 100]),
                           threshold_pct=rng.choice([0, 60, 90]))
        out.append((rng.choice(QUERIES), s, FILTERS[rng.randrange(len(FILTERS))]))
    return out


def shown(hits) -> list:
    """Search results as plain lists: each debate's id, score, counts, and its passages with their
    scores and highlighted spans."""
    return [[h.debate.debate_id, h.unit.unit_id, h.score, h.matched, h.total,
             [[p.passage.passage_id, p.score, [list(span) for span in p.highlight]] for p in h.passages]]
            for h in hits]


def _index(tmp_path_factory):
    return build(tmp_path_factory.mktemp("golden") / "h")


def test_the_golden_cases_cover_the_ground():
    want = json.loads(GOLDEN.read_text())
    assert len(want) == len(cases()) == 140
    sizes = [len(debates) for debates in want]
    assert sizes.count(0) >= 10 and sizes.count(10) >= 20 and sizes.count(3) >= 20      # nothing, full pages
    assert sum(1 for debates in want for d in debates if len(d[5]) > 1) >= 50               # more than one passage shown
    assert sum(1 for debates in want for d in debates for p in d[5] if p[2]) >= 200         # highlighted words


def test_search_returns_what_it_did_before_the_split(tmp_path_factory):
    ix, want = _index(tmp_path_factory), json.loads(GOLDEN.read_text())
    try:
        for (q, s, flt), expected in zip(cases(), want):
            assert shown(search(ix, Hashed(), q, filters=flt, settings=s).debates) == expected, (q, s, flt)
    finally:
        ix.close()


def test_rank_then_open_returns_what_search_did_before_the_split(tmp_path_factory):
    # the website's way in: the words read once (qvec), the best `keep` kept, pages opened in slices
    ix, want, model = _index(tmp_path_factory), json.loads(GOLDEN.read_text()), Hashed()
    try:
        for (q, s, flt), expected in zip(cases(), want):
            ranking = search_mod.rank(ix, None, q, filters=flt, settings=s, keep=s.results, qvec=model.query(q))
            first, _ms = search_mod.open_page(ix, ranking, 0, 2)
            rest, _ms = search_mod.open_page(ix, ranking, 2, s.results)
            assert shown(first + rest) == expected, (q, s, flt)
            whole = search_mod.rank(ix, model, q, filters=flt, settings=s)          # nothing cut: every debate ranked
            assert shown(search_mod.open_page(ix, whole, 0, s.results)[0]) == expected, (q, s, flt)
            assert whole.found == len(whole.debates) >= len(ranking.debates) and ranking.found == whole.found
    finally:
        ix.close()


def test_ranking_reads_no_row_of_the_passages_table(tmp_path_factory):
    # the facts a ranking needs about a passage (its debate, chamber, source and year) come from the
    # passage table in memory; the rows of `passages`, where the text is, are read only to open results
    import re

    reads_rows = re.compile(r"\b(FROM|JOIN) passages\b(?!_)")
    ix, model = _index(tmp_path_factory), Hashed()
    try:
        ix.table()
        seen: list[str] = []
        ix.conn.set_trace_callback(seen.append)
        for q, s, flt in cases():
            del seen[:]
            ranking = search_mod.rank(ix, model, q, filters=flt, settings=s)
            assert [st for st in seen if reads_rows.search(st)] == [], (q, s, flt)
            assert ranking.found == 0 or any("passages_fts" in st or "shards" in st for st in seen)
    finally:
        ix.conn.set_trace_callback(None)
        ix.close()


if __name__ == "__main__":
    import tempfile

    with tempfile.TemporaryDirectory() as tmp:
        index = build(Path(tmp) / "h")
        try:
            results = [shown(search(index, Hashed(), q, filters=flt, settings=s).debates) for q, s, flt in cases()]
        finally:
            index.close()
    GOLDEN.write_text(json.dumps(results, separators=(",", ":")) + "\n")
    print(f"wrote {GOLDEN} with {len(results)} searches from {sys.modules['crecsearch'].__file__}")
