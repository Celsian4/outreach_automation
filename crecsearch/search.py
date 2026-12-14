"""Hybrid search: meaning match (int8 vectors) + keyword match (FTS5), fused, ranked by debate focus.

A passage's fused score is reciprocal rank fusion, `w/(60+rank)` from the meaning list plus
`(1-w)/(60+rank)` from the keyword list (ranks from 1). Scores are then divided by the best
fused score in the search, so the best passage is 1.0 and the threshold is a percentage of it.
A debate scores `focus * best_passage + (1 - focus) * matched / max(total, 3)`, where
`matched` counts its passages at or above the threshold and `total` is all its passages.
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
    """Plain words for the keyword side: word characters only, no FTS operators, at most 64."""
    words = [w for w in _WORD.findall(query[:MAX_QUERY_CHARS]) if w not in _FTS_OPERATORS]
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
    words = query_words(query)
    fused: dict[int, float] = {}
    if w > 0:
        for rank, rowid in enumerate(_meaning(index, embedder.query(query), filters, s.candidates), 1):
            fused[rowid] = fused.get(rowid, 0.0) + w / (RRF_K + rank)
    if w < 1 and words:
        flt = IndexFilters(filters.year_from, filters.year_to, filters.chambers, filters.sources)
        for rank, (rowid, _score) in enumerate(index.fts(words, flt, s.candidates), 1):
            fused[rowid] = fused.get(rowid, 0.0) + (1 - w) / (RRF_K + rank)
    if not fused:
        return []
    best = max(fused.values())
    rel = {rowid: score / best for rowid, score in fused.items()}
    threshold = s.threshold_pct / 100
    focus = min(max(s.focus_pct, 0), 100) / 100

    by_debate: dict[str, list[tuple[float, int]]] = {}
    for rowid, (debate_id, _chamber) in index.passage_facts(list(rel)).items():
        by_debate.setdefault(debate_id, []).append((rel[rowid], rowid))

    scored = []
    for debate_id, hits in by_debate.items():
        hits.sort(key=lambda h: (-h[0], h[1]))
        total = len(index.passage_rowids(debate_id)) or len(hits)
        matched = sum(1 for h in hits if h[0] >= threshold)
        score = focus * hits[0][0] + (1 - focus) * matched / max(total, 3)
        scored.append((score, hits[0][1], debate_id, matched, total, hits))
    scored.sort(key=lambda d: (-d[0], d[1]))

    out = []
    for score, _r, debate_id, matched, total, hits in scored[:max(s.results, 0)]:
        try:
            debate, unit, _ps = index.debate(debate_id)
        except KeyError:
            continue  # deleted since the scan
        shown = [h for h in hits[:3] if h[0] >= threshold] or hits[:1]
        passages = index.passages([h[1] for h in shown])
        if len(passages) != len(shown):
            continue  # deleted since the scan
        spans = _highlights([p.text for p in passages], words)
        out.append(DebateHit(debate=debate, unit=unit, score=float(score), matched=matched,
                             total=total, passages=[PassageHit(p, float(h[0]), sp)
                                                    for p, h, sp in zip(passages, shown, spans)]))
    return out


def _meaning(index: Index, qvec: np.ndarray, filters: Filters, k: int) -> list[int]:
    """Top-k passage rowids by exact int8 dot product, best first; only positive scores."""
    if k <= 0:
        return []
    q = quantize(qvec).astype(np.int32).ravel()
    if not q.any():
        return []
    sources = None if filters.sources is None else sorted(filters.sources)
    best_scores = np.zeros(0, dtype=np.int64)
    best_ids = np.zeros(0, dtype=np.int64)
    for mat, ids in index.vectors(sources, filters.year_from, filters.year_to):
        if len(ids) == 0:
            continue
        if mat.shape[1] != len(q):
            raise ValueError(f"the index holds {mat.shape[1]}-dims vectors; the query has {len(q)} dims "
                             "(the search model's dims setting must match the index)")
        scores = np.concatenate([np.asarray(mat[i:i + _SCAN_ROWS], dtype=np.int32) @ q
                                 for i in range(0, len(ids), _SCAN_ROWS)]).astype(np.int64)
        keep = scores > 0
        scores, sids = scores[keep], np.asarray(ids)[keep]
        if filters.chambers is not None:
            scores, sids = _in_chambers(index, scores, sids, filters.chambers, k)
        best_scores, best_ids = _top(np.concatenate([best_scores, scores]),
                                     np.concatenate([best_ids, sids]), k)
    order = np.lexsort((best_ids, -best_scores))
    return [int(i) for i in best_ids[order]]


def _top(scores: np.ndarray, ids: np.ndarray, k: int) -> tuple[np.ndarray, np.ndarray]:
    if len(scores) <= k:
        return scores, ids
    part = np.argpartition(-scores, k - 1)[:k]
    return scores[part], ids[part]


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
