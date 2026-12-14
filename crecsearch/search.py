"""Hybrid search: meaning match (int8 vectors) + keyword match (FTS5), fused, ranked by debate focus.

A passage's fused score is reciprocal rank fusion, `w/(60+rank)` from the meaning ranking plus
`(1-w)/(60+rank)` from the keyword list (ranks from 1), divided by the best fused score in the
search (best passage = 1.0). The meaning ranking is the top `candidates` rows, extended by every
row that clears the match threshold. A debate scores
`focus * best_passage + (1 - focus) * matched / max(total, 3)`, where `matched` counts its
passages whose meaning score (int8 dot product) is at least `threshold_pct`% of the best meaning
score in the whole filtered scan, and `total` is all its passages. With the meaning side off
(meaning_pct 0) or empty, `matched` counts the debate's passages in the keyword list.
"""
from __future__ import annotations

import re
import sqlite3
import time
from dataclasses import dataclass, field

import numpy as np

from crecsearch.embed import quantize
from crecsearch.index import Index, IndexFilters, _match_expression
from crecsearch.model import Debate, Passage, Unit

MAX_QUERY_CHARS = 2000
MAX_QUERY_WORDS = 64
RRF_K = 60
_FTS_OPERATORS = {"AND", "OR", "NOT", "NEAR"}
_WORD = re.compile(r"\w+")
_MARK_ON, _MARK_OFF = "", ""  # private-use: never a word character
_SCAN_ROWS = 65536  # rows scored at a time, to bound memory on big shards
MAX_KEPT_ROWS = 200_000  # above-threshold meaning rows kept per search (best first), to bound memory

# Common English words left out of the keyword side and highlights (the meaning side sees the
# whole query). Compared case-insensitively.
STOPWORDS = frozenset("""
a about above after again against all also am an and any are as at be because been before being
below between both but by can could did do does doing down during each few for from further had
has have having he her here hers herself him himself his how i if in into is it its itself just
me more most my myself no nor not of off on once only or other our ours ourselves out over own
same she should so some such than that the their theirs them themselves then there these they
this those through to too under until up very was we were what when where which while who whom
why will with would you your yours yourself yourselves
""".split())

_now = time.perf_counter


@dataclass(frozen=True)
class Filters:
    """Restrictions on a search; None means no restriction."""
    year_from: int | None = None
    year_to: int | None = None
    chambers: set[str] | frozenset[str] | None = None
    sources: set[str] | frozenset[str] | None = None


@dataclass(frozen=True)
class SearchSettings:
    meaning_pct: int = 70
    candidates: int = 500
    results: int = 25
    focus_pct: int = 50       # provisional until tuned on real queries (Task 9 step 6)
    threshold_pct: int = 60   # provisional; a percentage of the search's best passage score


@dataclass(frozen=True)
class PassageHit:
    passage: Passage
    score: float  # fused score relative to the search's best passage (best = 1.0)
    highlight: list[tuple[int, int]]  # character spans of query words in passage.text


@dataclass(frozen=True)
class DebateHit:
    debate: Debate
    unit: Unit
    score: float
    matched: int
    total: int
    passages: list[PassageHit]  # best 1-3, best first


@dataclass
class SearchResult:
    debates: list[DebateHit] = field(default_factory=list)
    elapsed_ms: int = 0
    coverage: dict = field(default_factory=dict)


def query_words(query: str) -> list[str]:
    """Plain words for the keyword side and highlights: word characters only; no FTS operators,
    stopwords or one-character tokens; at most 64."""
    words = [w for w in _WORD.findall(query[:MAX_QUERY_CHARS])
             if len(w) > 1 and w not in _FTS_OPERATORS and w.lower() not in STOPWORDS]
    return words[:MAX_QUERY_WORDS]


def search(index: Index, embedder, query: str, *, filters: Filters, settings: SearchSettings) -> SearchResult:
    start = _now()
    query = query[:MAX_QUERY_CHARS]
    debates: list[DebateHit] = []
    if query.strip():
        debates = _rank(index, embedder, query, filters, settings)
    coverage = index.coverage()
    return SearchResult(debates=debates, elapsed_ms=int(round((_now() - start) * 1000)),
                        coverage=coverage)


def _rank(index: Index, embedder, query: str, filters: Filters, s: SearchSettings) -> list[DebateHit]:
    w = min(max(s.meaning_pct, 0), 100) / 100
    pct = min(max(s.threshold_pct, 0), 100)
    focus = min(max(s.focus_pct, 0), 100) / 100
    words = query_words(query)
    fused: dict[int, float] = {}
    facts: dict[int, tuple[str, str]] = {}
    matched: dict[str, int] = {}
    if w > 0:
        ranked, above, facts = _meaning(index, embedder.query(query), filters, s.candidates, pct)
        for rank, rowid in enumerate(ranked, 1):
            fused[rowid] = w / (RRF_K + rank)
        for rowid in above:
            debate_id = facts[rowid][0]
            matched[debate_id] = matched.get(debate_id, 0) + 1
    keyword: list[int] = []
    if w < 1 and words:
        flt = IndexFilters(filters.year_from, filters.year_to, filters.chambers, filters.sources)
        keyword = [rowid for rowid, _score in index.fts(words, flt, s.candidates)]
        for rank, rowid in enumerate(keyword, 1):
            fused[rowid] = fused.get(rowid, 0.0) + (1 - w) / (RRF_K + rank)
    if not fused:
        return []
    facts.update(index.passage_facts([r for r in fused if r not in facts]))
    if not matched:  # meaning side off or found nothing: the keyword list decides what matched
        for rowid in keyword:
            if rowid in facts:
                debate_id = facts[rowid][0]
                matched[debate_id] = matched.get(debate_id, 0) + 1
    best = max(fused.values())
    by_debate: dict[str, list[tuple[float, int]]] = {}
    for rowid, score in fused.items():
        if rowid in facts:
            by_debate.setdefault(facts[rowid][0], []).append((score / best, rowid))
    totals = index.debate_totals(list(by_debate))
    above_set = set(above) if w > 0 else set()

    scored = []
    for debate_id, hits in by_debate.items():
        hits.sort(key=lambda h: (-h[0], h[1]))
        m = matched.get(debate_id, 0)
        total = max(totals.get(debate_id, 0), m, len(hits))
        score = focus * hits[0][0] + (1 - focus) * m / max(total, 3)
        scored.append((score, hits[0][1], debate_id, m, total, hits))
    scored.sort(key=lambda d: (-d[0], d[1]))

    is_match = (lambda r: r in above_set) if above_set else (lambda r: True)
    out = []
    for score, _r, debate_id, m, total, hits in scored[:max(s.results, 0)]:
        try:
            debate, unit, _ps = index.debate(debate_id)
        except KeyError:
            continue  # deleted since the scan
        shown = hits[:1] + [h for h in hits[1:] if is_match(h[1])][:2]
        passages = index.passages([h[1] for h in shown])
        if len(passages) != len(shown):
            continue  # deleted since the scan
        spans = _highlights([p.text for p in passages], words)
        out.append(DebateHit(debate=debate, unit=unit, score=float(score), matched=m,
                             total=total, passages=[PassageHit(p, float(h[0]), sp)
                                                    for p, h, sp in zip(passages, shown, spans)]))
    return out


def _meaning(index: Index, qvec: np.ndarray, filters: Filters, k: int, pct: int
             ) -> tuple[list[int], list[int], dict[int, tuple[str, str]]]:
    """Exact int8 dot-product scan of the filtered shards; only positive scores count.

    Returns (ranking, above, facts): `above` is every row whose score is at least `pct`% of the
    best score (best first, at most MAX_KEPT_ROWS); `ranking` is the top-k rows extended by
    `above` (best first, ties by rowid); `facts` maps the rows of `above` to (debate_id, chamber).
    """
    q = quantize(qvec).astype(np.float32).ravel()
    empty = np.zeros(0, dtype=np.int64)
    if not q.any():
        return [], [], {}
    sources = None if filters.sources is None else sorted(filters.sources)
    best = 0
    top_s, top_i = empty, empty
    kept_s, kept_i = empty, empty
    for mat, ids in index.vectors(sources, filters.year_from, filters.year_to):
        if len(ids) == 0:
            continue
        if mat.shape[1] != len(q):
            raise ValueError(f"the index holds {mat.shape[1]}-dims vectors; the query has {len(q)} dims "
                             "(the search model's dims setting must match the index)")
        # float32 is exact here: |sum| <= 127*127*dims < 2**24 for dims <= 1040
        scores = np.concatenate([np.asarray(mat[i:i + _SCAN_ROWS], dtype=np.float32) @ q
                                 for i in range(0, len(ids), _SCAN_ROWS)]).astype(np.int64)
        keep = scores > 0
        scores, sids = scores[keep], np.asarray(ids, dtype=np.int64)[keep]
        if not len(scores):
            continue
        if filters.chambers is not None:
            ch_s, ch_i = _in_chambers(index, scores, sids, filters.chambers, max(k, 1))
        else:
            ch_s, ch_i = scores, sids
        if len(ch_s):
            best = max(best, int(ch_s.max()))
        if k > 0:
            top_s, top_i = _top(np.concatenate([top_s, ch_s]), np.concatenate([top_i, ch_i]), k)
        if best:
            # running best only grows, so this floor never drops a row the final threshold keeps
            floor = scores * 100 >= pct * best
            kept_s, kept_i = _top(np.concatenate([kept_s, scores[floor]]),
                                  np.concatenate([kept_i, sids[floor]]), MAX_KEPT_ROWS)
            still = kept_s * 100 >= pct * best  # re-filter earlier shards' rows against the new best
            kept_s, kept_i = kept_s[still], kept_i[still]
    if not best:
        return [], [], {}
    final = kept_s * 100 >= pct * best
    kept_s, kept_i = kept_s[final], kept_i[final]
    facts = index.passage_facts(kept_i.tolist())
    alive = np.array([int(i) in facts and (filters.chambers is None or facts[int(i)][1] in filters.chambers)
                      for i in kept_i], dtype=bool)
    kept_s, kept_i = kept_s[alive], kept_i[alive]
    order = np.lexsort((kept_i, -kept_s))
    above = [int(i) for i in kept_i[order]]
    merged = dict(zip(top_i.tolist(), top_s.tolist()))
    merged.update(zip(kept_i.tolist(), kept_s.tolist()))
    ranking = sorted(merged, key=lambda r: (-merged[r], r))
    return ranking, above, {r: facts[r] for r in above}


def _top(scores: np.ndarray, ids: np.ndarray, k: int) -> tuple[np.ndarray, np.ndarray]:
    """The k best (score, id) pairs, unordered; ties at the cut go to the lower id."""
    if len(scores) <= k:
        return scores, ids
    if k <= 0:
        return scores[:0], ids[:0]
    kth = np.partition(scores, len(scores) - k)[len(scores) - k]
    over = np.flatnonzero(scores > kth)
    tied = np.flatnonzero(scores == kth)
    tied = tied[np.argsort(ids[tied], kind="stable")[:k - len(over)]]
    sel = np.concatenate([over, tied])
    return scores[sel], ids[sel]


def _in_chambers(index: Index, scores: np.ndarray, ids: np.ndarray, chambers, k: int):
    """The shard's best k rows in the given chambers: look up chambers best-first, fetching more as needed."""
    order = np.lexsort((ids, -scores))
    kept: list[int] = []
    fetch, done = max(k * 2, 64), 0
    while len(kept) < k and done < len(order):
        batch = order[done:done + fetch]
        found = index.passage_facts(ids[batch].tolist())
        kept.extend(int(i) for i in batch if found.get(int(ids[i]), ("", ""))[1] in chambers)
        done += len(batch)
        fetch *= 2
    kept_arr = np.array(kept[:k], dtype=np.int64)
    return scores[kept_arr], ids[kept_arr]


def _highlights(texts: list[str], words: list[str]) -> list[list[tuple[int, int]]]:
    """Spans of query words in each text, matched the way the keyword index matches them.

    Uses an in-memory FTS5 table with the index's own tokenizer (Porter stemming, case and
    diacritics folded) and its highlight() function, so "tariffs" lights up for "tariff".
    """
    expr = _match_expression(words)
    if not expr or not texts:
        return [[] for _ in texts]
    conn = sqlite3.connect(":memory:")
    try:
        conn.execute("CREATE VIRTUAL TABLE t USING fts5(text, "
                     "tokenize='porter unicode61 remove_diacritics 2')")
        clean = [t.replace(_MARK_ON, " ").replace(_MARK_OFF, " ") for t in texts]
        conn.executemany("INSERT INTO t(rowid, text) VALUES (?, ?)", list(enumerate(clean)))
        marked = dict(conn.execute(
            "SELECT rowid, highlight(t, 0, ?, ?) FROM t WHERE t MATCH ?",
            (_MARK_ON, _MARK_OFF, expr)).fetchall())
    except sqlite3.Error:
        return [[] for _ in texts]
    finally:
        conn.close()
    return [_spans(marked.get(i, "")) for i in range(len(texts))]


def _spans(marked: str) -> list[tuple[int, int]]:
    spans, pos, open_at = [], 0, None
    for ch in marked:
        if ch == _MARK_ON:
            open_at = pos
        elif ch == _MARK_OFF:
            if open_at is not None:
                spans.append((open_at, pos))
            open_at = None
        else:
            pos += 1
    return spans
