"""Hybrid search: meaning match (int8 vectors) + keyword match (FTS5), fused, ranked by debate focus.

A passage's fused score is reciprocal rank fusion, `w/(60+rank)` from the meaning ranking plus
`(1-w)/(60+rank)` from the keyword list (ranks from 1), divided by the best fused score in the
search (best passage = 1.0). The meaning ranking is the top `candidates` rows, extended by every
row that clears the match threshold. A debate scores
`focus * best_passage + (1 - focus) * matched / max(total, 3)`, where `matched` counts its
passages whose meaning score (int8 dot product) is at least `threshold_pct`% of the best meaning
score in the whole filtered scan, and `total` is all its passages. With the meaning side off
(meaning_pct 0) or empty, `matched` counts the debate's passages in the keyword list.

Words in quotes are required: only passages that have every quoted phrase are ranked, on both
sides, as if the index held no others (so the best meaning score is the best among them).
"""
from __future__ import annotations

import re
import sqlite3
import time
from dataclasses import dataclass, field, fields, replace
from typing import Sequence

import numpy as np

from crecsearch.embed import quantize
from crecsearch.index import Index, IndexFilters, _match_expression
from crecsearch.model import Debate, Passage, Unit
from crecsearch.table import PassageTable

MAX_QUERY_CHARS = 2000
MAX_QUERY_WORDS = 64
RRF_K = 60
SORTS = ("oldest", "newest", "chamber", "source")  # the orders `in_order` knows, beside best match first
_FTS_OPERATORS = {"AND", "OR", "NOT", "NEAR"}
_WORD = re.compile(r"\w+")
# What stands between two quotes: straight ones, else curly ones, else one of each. A mark right
# after a digit opens nothing: it is inches (5" guns).
_QUOTED = re.compile('(?<!\\d)(?:"([^"]*)"|[\u201c\u201e]([^\u201c\u201d\u201e]*)[\u201c\u201d]'
                     '|["\u201c\u201d\u201e]([^"\u201c\u201d\u201e]*)["\u201c\u201d\u201e])')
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
_tick = time.perf_counter  # the clock the step times read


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
    phrases: list[tuple[int, int]] = field(default_factory=list)  # the spans of its quoted phrases


@dataclass(frozen=True)
class DebateHit:
    debate: Debate
    unit: Unit
    score: float
    matched: int
    total: int
    passages: list[PassageHit]  # best 1-3, best first


@dataclass(frozen=True)
class Timings:
    """How long each step of a search took, in milliseconds (0 for a step that did not run)."""
    embed: float = 0.0    # turning the words into a vector
    scan: float = 0.0     # meaning match: scoring every passage
    lookup: float = 0.0   # meaning match: finding the matches' debates
    keyword: float = 0.0  # exact-word match
    group: float = 0.0    # grouping passages into debates and ranking them
    open: float = 0.0     # opening the results shown

    @property
    def total(self) -> float:
        return self.embed + self.scan + self.lookup + self.keyword + self.group + self.open

    def plus(self, other: "Timings") -> "Timings":
        return Timings(*(getattr(self, f.name) + getattr(other, f.name) for f in fields(self)))


@dataclass(frozen=True)
class RankedDebate:
    debate_id: str
    score: float
    matched: int
    total: int
    hits: tuple[tuple[float, int], ...]  # (score, passage rowid) to show: best first, at most 3


@dataclass(frozen=True)
class Ranking:
    """One search's ranked debates, without their text: `open_page` opens any slice of it."""
    query: str
    words: tuple[str, ...]
    debates: tuple[RankedDebate, ...]  # best first, at most `keep`
    found: int                         # debates ranked before the cut
    timings: Timings = Timings()
    phrases: tuple[str, ...] = ()      # what the query had in quotes: every passage ranked has them all


@dataclass
class SearchResult:
    debates: list[DebateHit] = field(default_factory=list)
    elapsed_ms: int = 0
    coverage: dict = field(default_factory=dict)
    timings: Timings = Timings()


def query_words(query: str) -> list[str]:
    """Plain words for the keyword side and highlights: word characters only; no FTS operators,
    stopwords or one-character tokens; at most 64."""
    words = [w for w in _WORD.findall(query[:MAX_QUERY_CHARS])
             if len(w) > 1 and w not in _FTS_OPERATORS and w.lower() not in STOPWORDS]
    return words[:MAX_QUERY_WORDS]


def query_phrases(query: str) -> list[str]:
    """What the query has in quotes, straight or curly, in order and once each: words every result
    must have, in a row. A quote that is never closed, or has no word in it, asks for nothing."""
    seen: dict[str, str] = {}
    for found in _QUOTED.findall(query[:MAX_QUERY_CHARS]):
        phrase = " ".join("".join(found).replace("\0", " ").split())  # SQLite ends a text at a NUL
        if any(ch.isalnum() for ch in phrase):
            seen.setdefault(phrase.lower(), phrase)
    return list(seen.values())


def loose_words(query: str) -> list[str]:
    """The query's plain words (`query_words`) outside its quotes."""
    return query_words(_QUOTED.sub(" ", query[:MAX_QUERY_CHARS]))


def highlight_terms(query: str) -> list[str]:
    """What to light up for a query: each quoted phrase whole, and the words outside quotes."""
    return query_phrases(query) + loose_words(query)


def search(index: Index, embedder, query: str, *, filters: Filters, settings: SearchSettings) -> SearchResult:
    start = _now()
    count = max(settings.results, 0)
    ranking = rank(index, embedder, query, filters=filters, settings=settings, keep=count)
    debates, open_ms = open_page(index, ranking, 0, count)
    coverage = index.coverage()
    return SearchResult(debates=debates, elapsed_ms=int(round((_now() - start) * 1000)),
                        coverage=coverage, timings=replace(ranking.timings, open=open_ms))


def _ms(since: float) -> float:
    return (_tick() - since) * 1000


def rank(index: Index, embedder, query: str, *, filters: Filters, settings: SearchSettings,
         keep: int | None = None, qvec: np.ndarray | None = None) -> Ranking:
    """Rank every debate with a matching passage; keep the best `keep` (None: all of them).

    `qvec`: the query's vector when the caller already has it (the model is then not asked)."""
    s = settings
    query = query[:MAX_QUERY_CHARS]
    words, phrases = loose_words(query), query_phrases(query)
    empty = Ranking(query=query, words=tuple(words), debates=(), found=0, phrases=tuple(phrases))
    if not query.strip():
        return empty
    w = min(max(s.meaning_pct, 0), 100) / 100
    pct = min(max(s.threshold_pct, 0), 100)
    focus = min(max(s.focus_pct, 0), 100) / 100
    fused: dict[int, float] = {}
    facts: dict[int, tuple[str, str]] = {}
    matched: dict[str, int] = {}
    embed_ms = scan_ms = lookup_ms = keyword_ms = 0.0
    above: list[int] = []
    # One table for the whole ranking: every step ranks from the same state of the index, and an
    # index that another process keeps changing is read once here, not once for each step.
    t = _tick()
    table = index.table()
    table_ms = _ms(t)
    required = None
    if phrases:
        t = _tick()
        rows = index.phrase_rows(phrases)
        keyword_ms = _ms(t)
        if not len(rows):
            return replace(empty, timings=Timings(keyword=keyword_ms + table_ms))
        required = np.zeros(int(rows[-1]) + 1, dtype=bool)
        required[rows] = True
    if w > 0:
        if qvec is None:
            t = _tick()
            qvec = embedder.query(query)
            embed_ms = _ms(t)
        ranked, above, facts, scan_ms, lookup_ms = _meaning(index, qvec, filters, s.candidates, pct, table,
                                                             required)
        scan_ms += table_ms
        for position, rowid in enumerate(ranked, 1):
            fused[rowid] = w / (RRF_K + position)
        for rowid in above:
            debate_id = facts[rowid][0]
            matched[debate_id] = matched.get(debate_id, 0) + 1
    keyword: list[int] = []
    if w < 1 and (words or phrases):
        t = _tick()
        flt = IndexFilters(filters.year_from, filters.year_to, filters.chambers, filters.sources)
        keyword = [rowid for rowid, _score in index.fts(words, flt, s.candidates, table=table, phrases=phrases)]
        keyword_ms += _ms(t) + (table_ms if w <= 0 else 0.0)
        for position, rowid in enumerate(keyword, 1):
            fused[rowid] = fused.get(rowid, 0.0) + (1 - w) / (RRF_K + position)
    timings = Timings(embed=embed_ms, scan=scan_ms, lookup=lookup_ms, keyword=keyword_ms)
    if not fused:
        return replace(empty, timings=timings)
    t = _tick()
    facts.update(table.facts([r for r in fused if r not in facts]))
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
    totals = table.totals([hits[0][1] for hits in by_debate.values()])
    above_set = set(above) if w > 0 else set()
    is_match = (lambda r: r in above_set) if above_set else (lambda r: True)

    scored = []
    for debate_id, hits in by_debate.items():
        hits.sort(key=lambda h: (-h[0], h[1]))
        m = matched.get(debate_id, 0)
        total = max(totals.get(debate_id, 0), m, len(hits))
        score = focus * hits[0][0] + (1 - focus) * m / max(total, 3)
        scored.append((score, hits[0][1], debate_id, m, total, hits))
    scored.sort(key=lambda d: (-d[0], d[1]))
    kept = scored if keep is None else scored[:max(keep, 0)]
    debates = tuple(
        RankedDebate(debate_id=debate_id, score=float(score), matched=m, total=total,
                     hits=tuple((float(h[0]), int(h[1]))
                                for h in hits[:1] + [h for h in hits[1:] if is_match(h[1])][:2]))
        for score, _r, debate_id, m, total, hits in kept)
    return Ranking(query=query, words=tuple(words), debates=debates, found=len(scored), phrases=tuple(phrases),
                   timings=replace(timings, group=_ms(t)))


def open_page(index: Index, ranking: Ranking, start: int, count: int) -> tuple[list[DebateHit], float]:
    """Open `count` debates of a ranking from position `start` (from 0): their text, citations and
    highlights. Returns them with the milliseconds it took. Debates deleted since the ranking was
    made are skipped."""
    t = _tick()
    start = max(start, 0)
    phrases = list(ranking.phrases)
    terms = phrases + list(ranking.words)
    out = []
    for rd in ranking.debates[start:start + max(count, 0)]:
        try:
            debate, unit, _ps = index.debate(rd.debate_id)
        except KeyError:
            continue  # deleted since the scan
        passages = index.passages([rowid for _score, rowid in rd.hits])
        if len(passages) != len(rd.hits):
            continue  # deleted since the scan
        texts = [p.text for p in passages]
        spans = highlights(texts, terms)
        quoted = highlights(texts, phrases)
        out.append(DebateHit(debate=debate, unit=unit, score=rd.score, matched=rd.matched,
                             total=rd.total, passages=[PassageHit(p, score, sp, qu) for p, (score, _rowid), sp, qu
                                                       in zip(passages, rd.hits, spans, quoted)]))
    return out, _ms(t)


def in_order(index: Index, ranking: Ranking, by: Sequence[str], *, chambers: Sequence[str] = (),
             sources: Sequence[str] = ()) -> Ranking:
    """`ranking` with its kept debates in another order, for `open_page` to open as before.

    `by`: what to order them by, the level that counts most first, each one of `SORTS`
    ("oldest", "newest", "chamber", "source"). Debates level on all of them stay best match
    first, and so does the whole list when `by` names none of them (the ranking itself comes
    back). `chambers` and `sources`: the order to put those in; the ones not named follow, by
    name. Debates deleted since the ranking was made go last (`open_page` skips them).

    Only the debates kept are put in order: nothing is searched again."""
    levels = [name for name in dict.fromkeys(by) if name in SORTS]
    if not levels or not ranking.debates:
        return ranking
    facts = index.debate_facts(d.debate_id for d in ranking.debates)
    places = {"chamber": {name: at for at, name in enumerate(dict.fromkeys(chambers))},
              "source": {name: at for at, name in enumerate(dict.fromkeys(sources))}}

    def key(debate: RankedDebate) -> tuple:
        known = facts.get(debate.debate_id)
        if known is None:
            return (1,)
        day, chamber, source = known
        named = {"chamber": chamber, "source": source}
        parts: list = []
        for level in levels:
            if level in named:
                parts.append((places[level].get(named[level], len(places[level])), named[level]))
            else:
                parts.append(day.toordinal() if level == "oldest" else -day.toordinal())
        return (0, *parts)

    return replace(ranking, debates=tuple(sorted(ranking.debates, key=key)))  # sorted() leaves equals as ranked


def _meaning(index: Index, qvec: np.ndarray, filters: Filters, k: int, pct: int, table: PassageTable,
             required: np.ndarray | None = None) -> tuple[list[int], list[int], dict[int, tuple[str, str]], float, float]:
    """Exact int8 dot-product scan of the filtered shards; only positive scores count.

    Returns (ranking, above, facts, scan_ms, lookup_ms): `above` is every row whose score is at
    least `pct`% of the best score (best first, at most MAX_KEPT_ROWS); `ranking` is the top-k
    rows extended by `above` (best first, ties by rowid); `facts` maps the rows of `above` to
    (debate_id, chamber); `required`, when given, is True at the rowid of each passage that may be
    ranked, and no other is scored; the two times are the scoring of every passage and the looking-up of
    the matches' debates.
    """
    started = _tick()
    q = quantize(qvec).astype(np.float32).ravel()
    empty = np.zeros(0, dtype=np.int64)
    if not q.any():
        return [], [], {}, _ms(started), 0.0
    sources = None if filters.sources is None else sorted(filters.sources)
    in_chambers = None if filters.chambers is None else table.passing(None, None, filters.chambers, None)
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
        if required is None:
            blocks = (mat[i:i + _SCAN_ROWS] for i in range(0, len(ids), _SCAN_ROWS))
        else:
            ids = np.asarray(ids, dtype=np.int64)
            at = np.flatnonzero(ids < len(required))
            at = at[required[ids[at]]]
            if not len(at):
                continue
            ids = ids[at]
            blocks = (mat[at[i:i + _SCAN_ROWS]] for i in range(0, len(at), _SCAN_ROWS))
        scores = np.concatenate([np.asarray(block, dtype=np.float32) @ q for block in blocks]).astype(np.int64)
        keep = scores > 0
        scores, sids = scores[keep], np.asarray(ids, dtype=np.int64)[keep]
        if not len(scores):
            continue
        if in_chambers is not None:
            wanted = in_chambers.of(sids)
            ch_s, ch_i = _top(scores[wanted], sids[wanted], max(k, 1))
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
        return [], [], {}, _ms(started), 0.0
    final = kept_s * 100 >= pct * best
    kept_s, kept_i = kept_s[final], kept_i[final]
    scan_ms = _ms(started)
    looking = _tick()
    facts = table.facts(kept_i)
    alive = np.array([int(i) in facts and (filters.chambers is None or facts[int(i)][1] in filters.chambers)
                      for i in kept_i], dtype=bool)
    kept_s, kept_i = kept_s[alive], kept_i[alive]
    lookup_ms = _ms(looking)
    sorting = _tick()
    order = np.lexsort((kept_i, -kept_s))
    above = [int(i) for i in kept_i[order]]
    merged = dict(zip(top_i.tolist(), top_s.tolist()))
    merged.update(zip(kept_i.tolist(), kept_s.tolist()))
    ranking = sorted(merged, key=lambda r: (-merged[r], r))
    return ranking, above, {r: facts[r] for r in above}, scan_ms + _ms(sorting), lookup_ms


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


def highlights(texts: list[str], words: list[str]) -> list[list[tuple[int, int]]]:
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
