"""Hybrid search: meaning match (int8 vectors) + keyword match (FTS5), fused, ranked by debate focus.

A passage's fused score is reciprocal rank fusion, `w/(60+rank)` from the meaning ranking plus
`(1-w)/(60+rank)` from the keyword list (ranks from 1), divided by the best fused score in the
search (best passage = 1.0). The meaning ranking is the top `candidates` rows, extended by every
row that clears the match threshold. A debate scores
`focus * best_passage + (1 - focus) * matched / max(total, 3)`, where `matched` counts its
passages whose meaning score (int8 dot product) is at least `threshold_pct`% of the best meaning
score in the whole filtered scan, and `total` is all its passages. With the meaning side off
(meaning_pct 0) or empty, `matched` counts the debate's passages in the keyword list.

With `run_length` above 1, neighbouring passages are also scored together, from the vectors the
index already has: every run of that many passages in a row within a debate (all of them when the
debate has fewer) gets the cosine of the average of its vectors with the query. The best
`candidates` runs, no two sharing a passage, make a third ranking, in which a passage stands where
its run does. It takes `run_weight_pct`% of the meaning weight: `w*(1-r)/(60+rank)` from the
passage's own meaning rank and `w*r/(60+rank)` from its run's. What counts as matched stays with
the passages' own scores.

Words in quotes are required: only passages that have every quoted phrase are ranked, on both
sides, as if the index held no others (so the best meaning score is the best among them). A run
then needs one such passage, and only those in it gain from it.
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
_RUN_ROWS = 2048    # the same when runs are scored: few enough to stay in the processor's cache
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

MAX_RUN_LENGTH = 10       # passages scored together, at most
_RUN_CODE = 16            # a run is kept as one number: its first rowid * 16 + its length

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
    run_length: int = 1       # neighbouring passages also scored together (1: each on its own only)
    run_weight_pct: int = 50  # the runs' share of the meaning weight, when run_length is above 1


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
    run = min(max(s.run_length, 1), MAX_RUN_LENGTH)
    run_w = w * min(max(s.run_weight_pct, 0), 100) / 100 if run > 1 else 0.0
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
        ranked, above, facts, runs, scan_ms, lookup_ms = _meaning(index, qvec, filters, s.candidates, pct, table,
                                                                  required, run if run_w > 0 else 1)
        scan_ms += table_ms
        for position, rowid in enumerate(ranked, 1):  # with all the weight on runs too: they were found
            fused[rowid] = (w - run_w) / (RRF_K + position)
        for position, rowids in enumerate(runs, 1):
            for rowid in rowids:
                fused[rowid] = fused.get(rowid, 0.0) + run_w / (RRF_K + position)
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
             required: np.ndarray | None = None, run: int = 1
             ) -> tuple[list[int], list[int], dict[int, tuple[str, str]], list[list[int]], float, float]:
    """Exact int8 dot-product scan of the filtered shards; only positive scores count.

    Returns (ranking, above, facts, runs, scan_ms, lookup_ms): `above` is every row whose score is at
    least `pct`% of the best score (best first, at most MAX_KEPT_ROWS); `ranking` is the top-k
    rows extended by `above` (best first, ties by rowid); `facts` maps the rows of `above` to
    (debate_id, chamber); `required`, when given, is True at the rowid of each passage that may be
    ranked, and no other is scored; `runs`, with `run` above 1, is the passages that gain from each
    of the best runs of `run` neighbours, best run first (see the module's text); the two times are the scoring of every passage and the looking-up of
    the matches' debates.
    """
    started = _tick()
    q = quantize(qvec).astype(np.float32).ravel()
    empty = np.zeros(0, dtype=np.int64)
    if not q.any():
        return [], [], {}, [], _ms(started), 0.0
    sources = None if filters.sources is None else sorted(filters.sources)
    in_chambers = None if filters.chambers is None else table.passing(None, None, filters.chambers, None)
    best = 0
    top_s, top_i = empty, empty
    kept_s, kept_i = empty, empty
    run_s, run_c = np.zeros(0, dtype=np.float64), empty
    enough = max(k, 0) * (2 * run - 1)  # a run shares passages with at most 2 * run - 2 others: k are left
    for mat, ids in index.vectors(sources, filters.year_from, filters.year_to):
        if len(ids) == 0:
            continue
        if mat.shape[1] != len(q):
            raise ValueError(f"the index holds {mat.shape[1]}-dims vectors; the query has {len(q)} dims "
                             "(the search model's dims setting must match the index)")
        ids = np.asarray(ids, dtype=np.int64)
        # float32 is exact here: |sum| <= 127*127*dims < 2**24 for dims <= 1040
        if required is None:
            at = None
        else:
            at = np.flatnonzero(ids < len(required))
            at = at[required[ids[at]]]
            if not len(at):
                continue
        if run > 1:
            near = at if at is None else _around(at, run - 1, len(ids))
            near_ids = ids if near is None else ids[near]
            scores, found_s, found_c = _run_scores(mat, near, near_ids, table.debate_rows(near_ids), q, run, required)
            if in_chambers is not None:
                wanted = in_chambers.of(found_c // _RUN_CODE)
                found_s, found_c = found_s[wanted], found_c[wanted]
            run_s, run_c = _top(np.concatenate([run_s, found_s]), np.concatenate([run_c, found_c]), enough)
            if near is not None:  # the neighbours were scored for their runs only
                scores = scores[np.isin(near, at, assume_unique=True)]
        else:
            scores = np.concatenate([_block(mat, at, i, i + _SCAN_ROWS) @ q
                                     for i in range(0, len(ids if at is None else at), _SCAN_ROWS)]).astype(np.int64)
        if at is not None:
            ids = ids[at]
        keep = scores > 0
        scores, sids = scores[keep], ids[keep]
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
    runs = _best_runs(run_s, run_c, k, required)
    if not best:
        return [], [], {}, runs, _ms(started), 0.0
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
    return ranking, above, {r: facts[r] for r in above}, runs, scan_ms + _ms(sorting), lookup_ms


def _block(mat: np.ndarray, at: np.ndarray | None, start: int, stop: int) -> np.ndarray:
    """Rows `start` to `stop` of `mat`, or of its rows `at`, as float32."""
    return np.asarray(mat[start:stop] if at is None else mat[at[start:stop]], dtype=np.float32)


def _around(at: np.ndarray, reach: int, rows: int) -> np.ndarray:
    """The rows `at` and those up to `reach` before or after one of them, ascending."""
    near = np.zeros(rows, dtype=bool)
    for step in range(-reach, reach + 1):
        moved = at + step
        near[moved[(moved >= 0) & (moved < rows)]] = True
    return np.flatnonzero(near)


def _run_scores(mat: np.ndarray, at: np.ndarray | None, ids: np.ndarray, debates: np.ndarray, q: np.ndarray,
                run: int, required: np.ndarray | None) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
    """Score one shard's rows (`at`: only those), and their runs of `run` neighbours.

    `ids` and `debates` are the rowid and the debate of each row scored. Returns (each row's int8
    dot product, the runs' scores, the runs as `_RUN_CODE` numbers); a run's score is the cosine of
    its average vector with `q`, times |q|, and only positive ones are returned. A passage that was
    removed from the index parts its neighbours: they are not in a row."""
    n = len(ids)
    scores = np.zeros(n, dtype=np.int64)
    together = np.zeros(max(n - run + 1, 0), dtype=np.float64)   # by the run's first row
    for i in range(0, n, _RUN_ROWS):
        block = _block(mat, at, i, i + _RUN_ROWS + run - 1)     # the last runs end in the next block
        dots = block @ q
        own = min(_RUN_ROWS, n - i)
        scores[i:i + own] = dots[:own]
        starts = len(block) - run + 1
        if starts > 0:
            total, dot = block[:starts].copy(), dots[:starts].astype(np.float64)
            for step in range(1, run):
                total += block[step:step + starts]
                dot += dots[step:step + starts]
            together[i:i + starts] = _cosine(dot, total)
    new = np.ones(n, dtype=bool)  # where a stretch of neighbours in one debate begins
    new[1:] = (debates[1:] != debates[:-1]) | (np.diff(ids) != 1)
    first = np.flatnonzero(new)
    size = np.diff(np.append(first, n))
    there = debates[first] > 0   # else the passage, or its debate, is gone
    first, size = first[there], size[there]
    whole = np.zeros(n + 1, dtype=np.int64)  # +1 where full-length runs begin to fit, -1 after the last one
    long = size >= run
    np.add.at(whole, first[long], 1)
    np.add.at(whole, first[long] + size[long] - run + 1, -1)
    starts = np.flatnonzero(np.cumsum(whole)[:len(together)] > 0)
    found = [(together[starts], starts, np.full(len(starts), run, dtype=np.int64))]
    for length in range(1, run):  # a debate too short for a full run is one run, all of it
        starts = first[size == length]
        for i in range(0, len(starts), _SCAN_ROWS):
            part = starts[i:i + _SCAN_ROWS]
            total = sum(_block(mat, part + step if at is None else at[part + step], 0, len(part))
                        for step in range(length))
            found.append((_cosine((total @ q).astype(np.float64), total), part, np.full(len(part), length)))
    got, starts, lengths = (np.concatenate(each) for each in zip(*found))
    good = got > 0
    if required is not None:  # a run counts when it has a passage that may be ranked
        before = np.concatenate([[0], np.cumsum(_allowed(ids, required))])
        good &= before[starts + lengths] > before[starts]
    return scores, got[good], ids[starts[good]] * _RUN_CODE + lengths[good]


def _cosine(dot: np.ndarray, total: np.ndarray) -> np.ndarray:
    length = np.sqrt(np.einsum("ij,ij->i", total, total, dtype=np.float32).astype(np.float64))
    return np.divide(dot, length, out=np.zeros(len(dot)), where=length > 0)


def _allowed(rowids: np.ndarray, required: np.ndarray) -> np.ndarray:
    out = np.zeros(len(rowids), dtype=bool)
    known = rowids < len(required)
    out[known] = required[rowids[known]]
    return out


def _best_runs(scores: np.ndarray, codes: np.ndarray, k: int, required: np.ndarray | None) -> list[list[int]]:
    """The passages of each of the k best runs, best run first, leaving out a run that shares a
    passage with a better one; only the passages that may be ranked are named."""
    out: list[list[int]] = []
    taken: set[int] = set()
    for code in codes[np.lexsort((codes, -scores))].tolist():
        if len(out) >= k:
            break
        first, length = divmod(code, _RUN_CODE)
        rowids = range(first, first + length)
        if taken.isdisjoint(rowids):
            taken.update(rowids)
            out.append([r for r in rowids if required is None or (r < len(required) and required[r])])
    return out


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
