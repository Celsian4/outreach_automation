"""The Record search page: the form, ranked results in tabs, paging, export and the whole debate.

No search logic lives here. A search is ranked once by ``crecsearch.search.rank``, one list per
group of sources (the debates; the Statutes), and the lists are kept in memory (``rankings``), so
another tab, "Show the next 25" or a reload opens more of them with ``open_page`` instead of
searching again. Every request opens the index afresh, read-only. Searches run in worker threads
(``def`` endpoints), so a slow one doesn't block other pages.
"""
from __future__ import annotations

import io
import logging
import os
import re
import sqlite3
import threading
import time
from dataclasses import dataclass, field, replace
from datetime import date
from pathlib import Path
from urllib.parse import quote, urlencode

import numpy as np
import openpyxl
from fastapi import Request
from fastapi.responses import JSONResponse, Response
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from markupsafe import Markup, escape
from starlette.exceptions import HTTPException

from crecsearch import joined as joined_mod
from crecsearch import search as search_mod
from crecsearch.config import DEFAULTS as INDEX_DEFAULTS
from crecsearch.embed import ModelNotInstalled
from crecsearch.groups import RECORD_CHAMBERS, RECORD_GROUP, Group, search_groups, source_info
from crecsearch.index import DB_NAME, Index, IndexMissing
from crecsearch.search import Filters, Ranking, SearchSettings, Timings
from crecsearch.sources import DEFAULT_REGISTRY

from . import db, history
from .rankings import KeptRankings

NOT_INDEXED = "The Record index isn't on this server yet. Run crecsearch sync from the Mac."
LOCAL_NOT_INDEXED = "No index found at {folder}. Start the site with --index and your index folder."
SCANNED_LABEL = "Scanned text: check the page before quoting."
MODEL_UNAVAILABLE = "The search model couldn't be loaded, so searching is unavailable. Try again later."
MODEL_NOT_INSTALLED = ("Search model not installed on this server, so searching is unavailable. "
                       "Whoever runs the site: see \"Search model\" in crecsearch/README.md.")
MODEL_MISMATCH = "The search model doesn't match the index, so searching is unavailable until the index is rebuilt."
SEARCH_FAILED = "The search hit an unexpected problem and couldn't finish. Try again, or tell whoever runs this site."
LOADING_MODEL = "Loading the search model"
WARM_UP_WORDS = "warm up"
NO_TOPIC = "Enter a topic to search for."
NOTHING_MATCHED = "Nothing matched. Try other words, more sources or wider years."
PHRASES_NOWHERE = "Nothing matched with {phrases} required. Take the quotes off, or widen what is searched."
PHRASES_REQUIRED = "Every passage has {phrases}."
MODEL_RETRY_SECONDS = 60
log = logging.getLogger("webapp")
MAX_QUERY = search_mod.MAX_QUERY_CHARS
MAX_PER = 200
PER_CHOICES = (25, 50, 100)
CHAMBERS = {"senate": "Senate", "house": "House", "extensions": "Extensions of Remarks",
            "digest": "Daily Digest"}
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
EXPORT_COLUMNS = ("Citation", "Heading", "Date", "Chamber", "Source", "Excerpt", "PDF link",
                  "govinfo link")
SEARCH_SETTINGS = tuple(name for name in db.DEFAULTS if name.startswith("search_"))
# The orders results can be put in, as the menus call them: best match first, or one of the search
# engine's orders (`crecsearch.search.SORTS`).
SORT_LABELS = {"relevance": "Best match", "oldest": "Oldest first", "newest": "Newest first",
               "chamber": "Chamber", "source": "Source"}
KIND_LABEL = "Kind of statute"   # what "chamber" is in a list that is not of debates
# What is shown of passages joined into one text (the setting `search_join_excerpt`), as Settings calls it.
JOIN_EXCERPTS = {"between": "everything from the first passage's excerpt to the last one's",
                 "matches": "only an excerpt of each passage"}
_ORDER_SAYS = {"oldest": "oldest first", "newest": "newest first", "chamber": "by chamber", "source": "by source"}
_BY_DAY = ("oldest", "newest")
_MONTHS = ("Jan.", "Feb.", "Mar.", "Apr.", "May", "June", "July", "Aug.", "Sept.", "Oct.", "Nov.", "Dec.")
_ORDINAL = {1: "1st", 2: "2d", 3: "3d"}
_SPACE = re.compile(r"\s")


class _Problem(Exception):
    """A request the page answers with a message (and this status) instead of results."""

    def __init__(self, message: str, status: int = 400):
        super().__init__(message)
        self.message, self.status = message, status


# ---- small formatting helpers ---------------------------------------------------------------

def chamber_label(chamber: str, labels: dict[str, str] | None = None) -> str:
    """A chamber, or a kind of statute (`labels`: the source's own names for its kinds)."""
    if labels and chamber in labels:
        return labels[chamber]
    return CHAMBERS.get(chamber, chamber.replace("-", " ").capitalize())


def long_date(d: date) -> str:
    return f"{_MONTHS[d.month - 1]} {d.day}, {d.year}"


def congress_label(congress: int, session: int) -> str:
    suffix = "th" if 10 <= congress % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(congress % 10, "th")
    named = "Spec." if session == 0 else _ORDINAL.get(session, f"{session}th")  # 0: a special session
    return f"{congress}{suffix} Cong., {named} Sess."


def marked(text: str, spans) -> Markup:
    """The text HTML-escaped, with <mark> around each highlight span."""
    out, pos = [], 0
    for start, end in sorted(spans):
        start, end = max(start, pos), min(end, len(text))
        if start >= end:
            continue
        out.append(escape(text[pos:start]))
        out.append(Markup("<mark>") + escape(text[start:end]) + Markup("</mark>"))
        pos = end
    out.append(escape(text[pos:]))
    return Markup("").join(out)


def phrases_text(phrases) -> str:
    """Quoted phrases as a sentence names them: \u201cfree silver\u201d, \u201cgold\u201d and \u201cspecie\u201d."""
    named = [f"\u201c{phrase}\u201d" for phrase in phrases]
    return " and ".join(filter(None, [", ".join(named[:-1]), named[-1]])) if named else ""


def window(text: str, spans, width: int, at: tuple[int, int] | None = None) -> tuple[int, int]:
    """Where at most `width` characters of `text` around its first marked word, or around `at`,
    begin and end, cut at word ends."""
    spans = sorted(spans)
    if len(text) <= width:
        return 0, len(text)
    first, first_end = at or (spans[0] if spans else (0, 0))
    start = min(max(first - width // 4, 0), len(text) - width)
    end = start + width
    if start > 0:  # begin at a word, unless that would pass the marked one
        gap = _SPACE.search(text, start - 1, max(first, start))
        if gap:
            start = gap.end()
    if end < len(text) and not text[end].isspace():  # end at a word's end, keeping the marked one
        floor = max(first_end, start)
        cut = max((m.start() for m in _SPACE.finditer(text, floor, end)), default=-1)
        if cut > floor:
            end = cut
    while start < end and text[start].isspace():
        start += 1
    while end > start and text[end - 1].isspace():
        end -= 1
    return start, end


def excerpt(text: str, spans, width: int, at: tuple[int, int] | None = None
            ) -> tuple[str, list[tuple[int, int]], bool, bool]:
    """At most `width` characters of `text` around its first marked word, or around `at`, cut at
    word ends:
    (the cut text, the spans moved with it, whether the start was cut, whether the end was)."""
    start, end = window(text, spans, width, at)
    return text[start:end], _within(spans, start, end), start > 0, end < len(text)


def _within(spans, start: int, end: int) -> list[tuple[int, int]]:
    """The spans of a text as spans of its part from `start` to `end`."""
    return [(max(a, start) - start, min(b, end) - start) for a, b in sorted(spans) if a < end and b > start]


def _cut_out(text: str, spans, start: int, end: int) -> Markup:
    """`text[start:end]` with its marks, and … where the text goes on."""
    return (Markup("…" if start > 0 else "") + marked(text[start:end], _within(spans, start, end))
            + Markup("…" if end < len(text) else ""))


def joined_excerpt(one, hits, width: int, how: str) -> Markup:
    """What a result shows of passages joined into one text (`one`, of the passage hits `hits`).
    Each passage has its excerpt as on its own, but taken from the part that is its own, after
    the paragraph it repeats from the passage before. "matches": those excerpts, the ones that
    meet as one, a blank line between the others. "between" (and anything else): everything
    from where the first one begins to where the last one ends."""
    parts: list[list[int]] = []
    for i, ph in enumerate(hits):
        own = one.own(i)
        marks = [(a - own, b - own) for a, b in ph.highlight if a >= own]
        phrases = [(a - own, b - own) for a, b in ph.phrases if a >= own]
        start, end = window(ph.passage.text[own:], marks, width, phrases[0] if phrases else None)
        start, end = one.place(i, own + start), one.place(i, own + end)
        if parts and (start <= parts[-1][1] or not one.text[parts[-1][1]:start].strip()):    # they meet: no word between
            parts[-1][1] = max(parts[-1][1], end)
        elif end > start:
            parts.append([start, end])
    if how != "matches" and parts:
        parts = [[parts[0][0], parts[-1][1]]]
    spans = one.marks([ph.highlight for ph in hits])
    return Markup("\n\n").join(_cut_out(one.text, spans, start, end) for start, end in parts)


def shown_runs(hit, count: int, join: bool) -> list[list]:
    """The passage hits a result shows (its best `count`) as the pieces it shows them in, best
    first: with `join`, those that follow each other in the debate are one piece, in reading order."""
    shown = hit.passages[:count]
    if not join:
        return [[ph] for ph in shown]
    by_id = {ph.passage.passage_id: ph for ph in shown}
    return [[by_id[p.passage_id] for p in run] for run in joined_mod.runs([ph.passage for ph in shown])]


def tab_slug(title: str) -> str:
    """A group of sources as it is named in the address: "debates" for the Record's."""
    if title == RECORD_GROUP:
        return "debates"
    return re.sub(r"[^a-z0-9]+", "-", title.lower()).strip("-")


def tab_label(title: str) -> str:
    return "Debates" if title == RECORD_GROUP else title


def seconds(ms: float) -> str:
    return f"{ms / 1000:.1f} s"


def steps_line(timings: Timings, mix: int) -> str:
    """How long each step of a fresh search took, in the page's words (steps that did not run
    for this balance of meaning and exact words are left out)."""
    steps = []
    if mix > 0:
        steps += [("reading your words", timings.embed), ("meaning", timings.scan),
                  ("looking up matches", timings.lookup)]
    if mix < 100:
        steps.append(("exact words", timings.keyword))
    steps += [("ranking", timings.group), ("opening results", timings.open)]
    return f"Took {seconds(timings.total)}: " + ", ".join(f"{name} {seconds(ms)}" for name, ms in steps) + "."


def results_line(shown: int, kept: int, found: int, order: str = "") -> str:
    """How many results are shown, of how many, and in what order when it is not best match
    first (`order_text`): "1 to 25 of the 500 best matches, oldest first"."""
    if kept == 1:
        return "1 match"
    line = f"1 to {shown:,} of the {kept:,} best matches" if found > kept else f"1 to {shown:,} of {kept:,} matches"
    return f"{line}, {order}" if order else line


def about_passages(n: int) -> str:
    """How many passages, as the status line says it: exact under a million, then rounded."""
    if n < 1_000_000:
        return f"{n:,}"
    return f"About {n / 1_000_000:.1f}".removesuffix(".0") + " million"


def ready_text(passages: int, span: tuple[int, int] | None) -> str:
    if not passages or span is None:
        return "Ready. Nothing is indexed yet"
    return f"Ready. {about_passages(passages)} passage{'' if passages == 1 else 's'}, {years_text(*span)}"


def years_text(first: int | None, last: int | None) -> str:
    if first and last:
        return str(first) if first == last else f"{first} to {last}"
    return f"From {first}" if first else f"Up to {last}" if last else "All years"


# ---- the index ------------------------------------------------------------------------------

def index_stamp(record_home: Path) -> tuple:
    """What tells one index from another at `record_home`: its database's inode, modified time
    and size. A kept list or a cached fact made under another stamp is never used."""
    try:
        st = os.stat(Path(record_home) / DB_NAME)
    except OSError:
        raise IndexMissing(NOT_INDEXED) from None
    return (st.st_ino, st.st_mtime_ns, st.st_size)


def _open(record_home: Path) -> Index:
    try:
        return Index(record_home, readonly=True)
    except (IndexMissing, sqlite3.DatabaseError):
        raise IndexMissing(NOT_INDEXED) from None


def index_settings(record_home: Path) -> list[tuple[str, str]] | None:
    """The index-build settings as stored, read-only; None when there is no index."""
    try:
        ix = _open(record_home)
    except IndexMissing:
        return None
    try:
        return [(name, ix.setting(name)) for name in INDEX_DEFAULTS]
    except sqlite3.DatabaseError:
        return None
    finally:
        ix.close()


def _nothing_there(filters: Filters, present: dict[str, frozenset[str]] | None) -> bool:
    """True when the index holds none of the chosen chambers in any of the chosen sources."""
    if present is None or filters.chambers is None:
        return False
    sources = present if filters.sources is None else filters.sources
    return not any(present.get(source, frozenset()) & filters.chambers for source in sources)


@dataclass(frozen=True)
class Facts:
    """What an index holds, read once per index stamp."""
    stamp: tuple
    coverage: dict[str, dict[int, int]]   # passages per source and year
    chambers: dict[str, frozenset[str]]   # the chambers (or kinds of statute) each source has
    table: object = None                  # the passage table of that index state, if it was in memory

    @property
    def passages(self) -> int:
        return sum(n for years in self.coverage.values() for n in years.values())

    @property
    def span(self) -> tuple[int, int] | None:
        years = [y for per in self.coverage.values() for y in per]
        return (min(years), max(years)) if years else None


class _Embedders:
    """One embedder per process, built on first use (rebuilt only if the index's model changes)."""

    def __init__(self, factory):
        self.factory = factory
        self._lock = threading.Lock()
        self._key = None
        self._embedder = None
        self._failed: tuple | None = None  # (key, monotonic time, not installed?) of the last failure
        self.query_lock = threading.Lock()  # one query embedding at a time (tokenizers aren't re-entrant)

    def get(self, index: Index):
        model, dims = index.setting("model"), int(index.setting("dims"))
        revision = index.setting("model_revision")
        key = (model, dims, revision)
        with self._lock:
            if self._embedder is None or self._key != key:
                if self._failed and self._failed[0] == key \
                        and time.monotonic() - self._failed[1] < MODEL_RETRY_SECONDS:
                    if self._failed[2]:
                        raise ModelNotInstalled(model)
                    raise RuntimeError("model load failed recently")
                factory = self.factory
                if factory is None:
                    from crecsearch.embed import Embedder
                    factory = Embedder
                try:
                    extra = {"revision": revision} if revision else {}
                    self._embedder, self._key = factory(model, dims, **extra), key
                except ModelNotInstalled as exc:
                    log.error("Record search: %s", exc)
                    self._failed = (key, time.monotonic(), True)
                    raise
                except Exception:
                    log.exception("Record search: the embedding model failed to load")
                    self._failed = (key, time.monotonic(), False)
                    raise
                self._failed = None
            return _Locked(self._embedder, self.query_lock)


class _Locked:
    """The embedder with its query method serialised across worker threads."""

    def __init__(self, embedder, lock):
        self._embedder, self._lock = embedder, lock

    def query(self, text):
        with self._lock:
            return self._embedder.query(text)

    def documents(self, texts):
        with self._lock:
            return self._embedder.documents(texts)

    def __getattr__(self, name):
        return getattr(self._embedder, name)


def _year(value: str, label: str) -> int | None:
    value = (value or "").strip()
    if not value:
        return None
    if not (value.isascii() and value.isdigit() and len(value) <= 4):
        raise _Problem(f"{label} must be a four-digit year, or blank.")
    return int(value)


def _whole(value, low: int, high: int) -> int | None:
    """A whole number from the address when it is one from `low` to `high`, else None."""
    text = (value or "").strip() if isinstance(value, str) else ""
    if not (text.isascii() and text.isdigit() and len(text) <= 9):
        return None
    number = int(text)
    return number if low <= number <= high else None


def can_follow(sort: str, then: str) -> bool:
    """Whether `then` can put in order the results that are level on `sort`: nothing is level on
    best match, and results of one day or one chamber cannot be told apart by it again."""
    return "relevance" not in (sort, then) and then != sort and not {sort, then} <= set(_BY_DAY)


def order_asked(params, s: dict[str, str]) -> tuple[str, str]:
    """The order of results an address asks for, (first, second): each from the address, else
    from the settings. A second that cannot apply is passed over (best match stands in)."""
    def named(name: str, setting: str) -> str:
        asked = params.get(name, "")
        return asked if asked in SORT_LABELS else s[setting] if s[setting] in SORT_LABELS else "relevance"

    sort, then = named("sort", "search_sort"), named("then", "search_sort_then")
    return sort, then if can_follow(sort, then) else "relevance"


def order_text(ask: "Ask", record: bool = True) -> str:
    """The order of the results as the results line says it: "by chamber, then oldest first"
    ("" for best match first). `record`: a list of debates, where the kinds are chambers."""
    says = _ORDER_SAYS if record else dict(_ORDER_SAYS, chamber="by " + KIND_LABEL.lower())
    return ", then ".join(says[name] for name in (ask.sort, ask.then) if name != "relevance")


def source_order(registry, coverage: dict[str, dict[int, int]]) -> list[str]:
    """The indexed sources in the order the pages list them: the debates' sources first, then
    by the first year each covers."""
    def place(name: str):
        info = source_info(registry, name)
        return info.group != RECORD_GROUP, min(coverage[name]), info.label

    return sorted(coverage, key=place)


@dataclass(frozen=True)
class Ask:
    """One request's search, read from the address with the site's settings filling the gaps."""
    q: str
    sources: tuple[str, ...]          # the indexed sources searched, sorted
    year_from: int | None
    year_to: int | None
    chamber: str                      # "" for all
    kinds: tuple[str, ...] | None     # kinds of statute named in the address; None: the default
    hide_index: bool
    mix: int                          # percent weight on meaning
    per: int                          # results at a time
    tab: str
    shown: int
    sort: str                         # the order of the results: a name in SORT_LABELS
    then: str                         # the order of results level on `sort` ("relevance": best match first)
    problem: _Problem | None = None   # what was wrong with the address, when something was


class RecordSearch:
    """The search behind the pages: the settings, the index's facts, the model and the kept lists."""

    def __init__(self, site, record_home: Path, embedder_factory=None, registry=DEFAULT_REGISTRY):
        self.site = site
        self.home = Path(record_home)
        self.registry = registry
        self.embedders = _Embedders(embedder_factory)
        self.kept = KeptRankings(lambda: int(self.settings()["search_kept_lists"]))
        self._facts: Facts | None = None
        self._facts_lock = threading.Lock()
        self.warm_thread: threading.Thread | None = None   # the warm-up, when one was started
        self._warming = False
        self.corrections = None                            # webapp.corrections.Corrections, once the site has one
        self.projects = None                               # webapp.projects.Projects, likewise
        self._model_problem: str | None = None             # what the last try at the model said, until one works

    # ---- settings and the index -------------------------------------------------------------
    def settings(self) -> dict[str, str]:
        conn = self.site.connect()
        try:
            return {name: db.get_setting(conn, name) for name in SEARCH_SETTINGS}
        finally:
            conn.close()

    @property
    def missing_text(self) -> str:
        return LOCAL_NOT_INDEXED.format(folder=self.home) if self.site.local else NOT_INDEXED

    def open(self) -> tuple[Index, tuple]:
        """The index, read-only, with the stamp of the database that was opened."""
        for attempt in range(3):
            before = index_stamp(self.home)
            ix = _open(self.home)
            try:
                after = index_stamp(self.home)
            except IndexMissing:
                ix.close()
                raise
            if before == after or attempt == 2:
                return ix, after
            ix.close()  # replaced, or written to, between the two looks: look again
        raise IndexMissing(NOT_INDEXED)  # not reached

    def facts(self, ix: Index, stamp: tuple) -> Facts:
        table = self._table_of(ix, stamp)
        with self._facts_lock:
            kept = self._facts
            if kept is not None and (kept.stamp == stamp or (table is not None and kept.table is table)):
                # the same table under another stamp: a correction changed texts, which these are not about
                if kept.stamp != stamp or kept.table is None:
                    kept = self._facts = replace(kept, stamp=stamp, table=table)
                return kept
        try:
            coverage = ix.coverage()
            chambers = {name: frozenset(found) for name, found in ix.chambers().items()}
        except sqlite3.DatabaseError:
            raise IndexMissing(NOT_INDEXED) from None
        facts = Facts(stamp=stamp, coverage=coverage, chambers=chambers,
                      table=table if self._table_of(ix, stamp) is table else None)
        with self._facts_lock:
            self._facts = facts
        return facts

    def _table_of(self, ix: Index, stamp: tuple):
        """The passage table in memory for the index state `stamp`; None if there is none, or if the
        index has moved on since."""
        table = ix.held_table()
        try:
            return table if index_stamp(self.home) == stamp else None
        except IndexMissing:
            return None

    def corrected_labels(self, passages) -> dict[str, str]:
        """{passage id: "Corrected by Ann, Dec. 29, 2026"} for those of `passages` that were."""
        return self.corrections.labels(passages) if self.corrections else {}

    def first_read(self, passages) -> dict[str, str]:
        """{passage id: its text as first read from the scan} for those of `passages` corrected since."""
        return self.corrections.first_read(passages) if self.corrections else {}

    def saved_labels(self, request: Request, groups) -> dict[tuple[str, ...], str]:
        """{passage ids: "Saved in Tariff brief"} for those of `groups` in the asker's projects: each
        a passage alone, as (passage,), or the passages of a joined text in order."""
        return self.projects.saved(request.state.user, groups) if self.projects else {}

    # ---- the status line and the warm-up ----------------------------------------------------
    def status(self) -> dict[str, str]:
        """What state the search is in, for the page's header and the script that watches it."""
        try:
            stamp = index_stamp(self.home)
            with self._facts_lock:
                facts = self._facts if self._facts is not None and self._facts.stamp == stamp else None
            if facts is None:
                ix, stamp = self.open()
                try:
                    facts = self.facts(ix, stamp)
                finally:
                    ix.close()
        except IndexMissing:
            return {"state": "missing", "text": self.missing_text}
        if self._warming:
            return {"state": "loading", "text": LOADING_MODEL}
        if self._model_problem:
            return {"state": "error", "text": self._model_problem}
        return {"state": "ready", "text": ready_text(facts.passages, facts.span)}

    def start_warm_up(self) -> threading.Thread:
        """Load the model and read the passage table in the background, so the first search waits for neither."""
        self._warming = True
        self.warm_thread = threading.Thread(target=self._warm_up, name="record-warm-up", daemon=True)
        self.warm_thread.start()
        return self.warm_thread

    def _warm_up(self) -> None:
        try:
            ix, stamp = self.open()
            try:
                self.facts(ix, stamp)
                try:
                    ix.table()   # each passage's debate, source, year and chamber: read here, so no search waits for it
                    self.facts(ix, stamp)   # tied to the table: a correction leaves both as they are
                except (sqlite3.DatabaseError, OSError):
                    log.exception("Record search: the passage table could not be read")
                embedder = self._embedder(ix)
                vector = embedder.query(WARM_UP_WORDS)
                width = next((mat.shape[1] for mat, ids in ix.vectors() if len(ids)), None)
                if width is not None and np.size(vector) != width:
                    self._model_problem = MODEL_MISMATCH  # the index holds another size of vector
            finally:
                ix.close()
        except (IndexMissing, _Problem):
            pass                                   # no index: the status says so; model trouble: already noted
        except Exception:
            log.exception("Record search: the warm-up failed")
            self._model_problem = self._model_problem or MODEL_UNAVAILABLE
        finally:
            self._warming = False

    def _embedder(self, ix: Index):
        """The query model for this index; its trouble is noted for the status line."""
        try:
            embedder = self.embedders.get(ix)
        except ModelNotInstalled:
            self._model_problem = MODEL_NOT_INSTALLED
            raise _Problem(MODEL_NOT_INSTALLED, 503) from None
        except Exception:
            self._model_problem = MODEL_UNAVAILABLE
            raise _Problem(MODEL_UNAVAILABLE, 503) from None
        return embedder

    # ---- reading the address ----------------------------------------------------------------
    def kinds(self, facts: Facts | None) -> tuple[list[tuple[str, str]], set[str]]:
        """The kinds of statute the index's sources have, as (kind, label), and the hidden ones."""
        if facts is None:
            return [], set()
        labels: dict[str, str] = {}
        hidden: set[str] = set()
        for group in search_groups(self.registry, facts.coverage):
            if group.title == RECORD_GROUP:
                continue
            hidden |= group.hidden
            for name in sorted(group.sources):
                own = source_info(self.registry, name).chamber_labels
                for kind in sorted(group.own, key=lambda k: (list(own).index(k) if k in own else len(own), k)):
                    labels.setdefault(kind, chamber_label(kind, own))
        return list(labels.items()), hidden

    def ask(self, params, s: dict[str, str], facts: Facts | None) -> Ask:
        """The address as a search. Numbers that make no sense fall back to the settings; a bad
        year, chamber or over-long topic is kept as `problem` and its field left at the default."""
        problem = None
        q = params.get("q", "")
        if len(q) > MAX_QUERY:
            problem = _Problem(f"That topic is too long: please use at most {MAX_QUERY:,} characters.")
            q = q[:MAX_QUERY]
        indexed = sorted(facts.coverage) if facts else []
        named = [name for name in params.getlist("source") if name in indexed]
        default = [name for name in s["search_default_sources"].split(",") if name in indexed]
        sources = tuple(sorted(set(named or default or indexed)))

        def year(name: str, label: str, setting: str) -> int | None:
            nonlocal problem
            if name not in params:
                return int(s[setting]) or None
            try:
                return _year(params.get(name), label)
            except _Problem as exc:
                problem = problem or exc
                return None

        low, high = year("from", "The first year", "search_year_from"), year("to", "The last year", "search_year_to")
        if low and high and low > high:
            low, high = high, low
        chamber = params.get("chamber", "")
        if chamber and chamber not in RECORD_CHAMBERS:
            problem = problem or _Problem("Choose Senate, House, or all chambers.")
            chamber = ""
        known = {kind for kind, _label in self.kinds(facts)[0]}
        kinds = tuple(sorted({k for k in params.getlist("kind") if k in known})) or None
        idx = (params.getlist("idx") or [""])[-1]
        hide_index = idx == "1" if idx in ("0", "1") else s["search_hide_index_pages"] == "1"
        mix = _whole(params.get("mix"), 0, 100)
        mix = int(s["search_meaning_pct"]) if mix is None else (mix + 2) // 5 * 5
        per = _whole(params.get("per"), 1, MAX_PER) or int(s["search_results"])
        keep = max(int(s["search_keep"]), per)
        shown = min(max(_whole(params.get("shown"), 1, 10 ** 8) or per, per), keep)
        sort, then = order_asked(params, s)
        return Ask(q=q.strip(), sources=sources, year_from=low, year_to=high, chamber=chamber, kinds=kinds,
                   hide_index=hide_index, mix=mix, per=per, tab=params.get("tab", ""), shown=shown,
                   sort=sort, then=then, problem=problem)

    def groups(self, ask: Ask, s: dict[str, str], facts: Facts) -> list[Group]:
        """The lists this search is ranked into: the debates narrowed by chamber, every other
        group by the kinds of statute chosen."""
        if not ask.sources:
            return []
        out = []
        for group in search_groups(self.registry, facts.coverage, sources=ask.sources,
                                   private=s["search_private_laws"] == "1", no_index_pages=ask.hide_index):
            if group.title == RECORD_GROUP:
                if ask.chamber:
                    group = replace(group, chambers=frozenset({ask.chamber}))
            elif ask.kinds:
                group = group.narrowed(ask.kinds) or group
            out.append(group)
        return out

    # ---- ranking and opening ----------------------------------------------------------------
    def rank_each(self, ix: Index, q: str, jobs: list[tuple[str, SearchSettings, Filters]], *, keep: int,
                  embed_on_each: bool = False, present: dict[str, frozenset[str]] | None = None) -> dict[str, Ranking]:
        """Rank `q` once per job, {name: ranked list}. The model reads the words once for all of
        them; that time goes on the first list (or on each that used it, with `embed_on_each`).

        `present`: the chambers each source has (`Facts.chambers`). A job that asks for chambers
        none of its sources has gets an empty list without a search."""
        qvec, embed_ms = None, 0.0
        empty = {name: Ranking(query=q[:MAX_QUERY], words=tuple(search_mod.loose_words(q)), debates=(), found=0,
                               phrases=tuple(search_mod.query_phrases(q)))
                 for name, _settings, filters in jobs if _nothing_there(filters, present)}
        jobs = [job for job in jobs if job[0] not in empty]
        by_meaning = any(settings.meaning_pct > 0 for _name, settings, _filters in jobs)
        if by_meaning:
            embedder = self._embedder(ix)
        ranked: dict[str, Ranking] = {}
        try:
            if by_meaning:
                started = time.perf_counter()
                qvec = embedder.query(q[:MAX_QUERY])
                embed_ms = (time.perf_counter() - started) * 1000
            for name, settings, filters in jobs:
                ranking = search_mod.rank(ix, None, q, settings=settings, keep=keep, qvec=qvec, filters=filters)
                if embed_ms and settings.meaning_pct > 0 and (embed_on_each or not ranked):
                    ranking = replace(ranking, timings=replace(ranking.timings, embed=embed_ms))
                ranked[name] = ranking
        except ValueError:  # model and index disagree (dims)
            log.exception("Record search: model and index disagree")
            self._model_problem = MODEL_MISMATCH
            raise _Problem(MODEL_MISMATCH, 503) from None
        except sqlite3.DatabaseError:
            log.exception("Record search: the index is unreadable")
            raise IndexMissing(NOT_INDEXED) from None
        except Exception:
            log.exception("Record search failed")
            raise _Problem(SEARCH_FAILED, 500) from None
        if qvec is not None:
            self._model_problem = None  # the model read these words and the index took them
        return {**ranked, **empty}

    def lists(self, ix: Index, facts: Facts, ask: Ask, s: dict[str, str]) -> tuple[list[Group], dict[str, Ranking], bool]:
        """(groups, {tab slug: ranked list}, whether they were ranked just now)."""
        groups = self.groups(ask, s, facts)
        candidates, focus, cutoff, run, run_weight = (
            int(s[n]) for n in ("search_candidates", "search_focus_pct", "search_match_threshold_pct",
                                "search_run_length", "search_run_weight_pct"))
        keep = max(int(s["search_keep"]), ask.per)
        key = (facts.stamp, ask.q, ask.year_from, ask.year_to, ask.mix, candidates, focus, cutoff, run, run_weight, keep,
               tuple((g.title, tuple(sorted(g.sources)), None if g.chambers is None else tuple(sorted(g.chambers)))
                     for g in groups))
        kept = self.kept.get(key)
        if kept is not None:
            return groups, kept, False
        settings = SearchSettings(meaning_pct=ask.mix, candidates=candidates, results=ask.per,
                                  focus_pct=focus, threshold_pct=cutoff, run_length=run,
                                  run_weight_pct=run_weight)
        ranked = self.rank_each(ix, ask.q, [(tab_slug(g.title), settings, self.filters(ask, g)) for g in groups],
                                keep=keep, present=facts.chambers)
        self.kept.put(key, ranked)
        return groups, ranked, True

    @staticmethod
    def filters(ask: Ask, group: Group) -> Filters:
        return Filters(ask.year_from, ask.year_to, group.chambers, group.sources)

    def in_order(self, ix: Index, facts: Facts, ask: Ask, ranking: Ranking) -> Ranking:
        """A kept list in the order asked for. Only the results kept are put in order, so nothing
        is searched again; best match first is the list as it was ranked. Chambers come as the
        form lists them (then the kinds of statute), sources as the Search in menu does."""
        by = [name for name in (ask.sort, ask.then) if name != "relevance"]
        if not by:
            return ranking
        chambers = [*RECORD_CHAMBERS, *(kind for kind, _label in self.kinds(facts)[0])]
        return search_mod.in_order(ix, ranking, by, chambers=chambers,
                                   sources=source_order(self.registry, facts.coverage))

    def answer(self, params, *, start: int | None = None, count: int | None = None) -> "Answer":
        """Run (or find kept) the search in the address and open the open tab's results:
        the first `shown` of them, or `count` from `start`."""
        s = self.settings()
        ix, stamp = self.open()
        try:
            facts = self.facts(ix, stamp)
            ask = self.ask(params, s, facts)
            if ask.problem:
                raise ask.problem
            if not ask.q:
                raise _Problem(NO_TOPIC, 200)
            groups, ranked, fresh = self.lists(ix, facts, ask, s)
            slugs = list(ranked)
            open_slug = ask.tab if ask.tab in ranked else next((t for t in slugs if ranked[t].debates),
                                                               slugs[0] if slugs else "")
            ranking = ranked.get(open_slug)
            group = next((g for g in groups if tab_slug(g.title) == open_slug), None)
            first, many = (0, ask.shown) if start is None else (start, count if count is not None else ask.per)
            try:
                started = time.perf_counter()
                if ranking:
                    ranking = self.in_order(ix, facts, ask, ranking)
                order_ms = (time.perf_counter() - started) * 1000
                hits, open_ms = search_mod.open_page(ix, ranking, first, many) if ranking else ([], 0.0)
                started = time.perf_counter()
                before, cutting = self.around(ix, hits, s)
                open_ms += (time.perf_counter() - started) * 1000
            except sqlite3.DatabaseError:
                raise IndexMissing(NOT_INDEXED) from None
        finally:
            ix.close()
        timings = Timings(open=open_ms + order_ms)  # putting the list in order is part of opening it
        if fresh:
            for each in ranked.values():
                timings = timings.plus(each.timings)
        return Answer(ask=ask, settings=s, facts=facts, groups=groups, ranked=ranked, fresh=fresh,
                      tab=open_slug, group=group, ranking=ranking, hits=hits, first=first, timings=timings,
                      before=before, cutting=cutting)

    @staticmethod
    def around(ix: Index, hits, s: dict[str, str]) -> tuple[dict, joined_mod.Cutting | None]:
        """What joining a result's passages needs from the index while it is open: the passage
        before each run of them ({the run's first passage id: that passage}), which says where
        the run's first passage began, and the settings the index was cut with."""
        if s["search_join_passages"] != "1":
            return {}, None
        before = {}
        for hit in hits:
            for run in shown_runs(hit, int(s["search_passages"]), True):
                first = run[0].passage
                if len(run) > 1 and first.ordinal > 0:
                    for found in ix.stretch(first.debate_id, first.ordinal - 1, first.ordinal - 1):
                        before[first.passage_id] = found
        return before, joined_mod.Cutting.of(ix.setting)


@dataclass(frozen=True)
class Answer:
    ask: Ask
    settings: dict
    facts: Facts
    groups: list
    ranked: dict            # {tab slug: Ranking}, each best match first
    fresh: bool             # ranked for this request (else found among the kept lists)
    tab: str                # the open tab's slug ("" when no source is indexed)
    group: Group | None
    ranking: Ranking | None  # the open tab's list, in the order asked for
    hits: list              # the open tab's opened results (DebateHit)
    first: int              # the position of hits[0] in the ranked list, from 0
    timings: Timings
    before: dict = field(default_factory=dict)   # {passage id: the passage before it}, for joining (`RecordSearch.around`)
    cutting: joined_mod.Cutting | None = None    # the index's cutting settings; None: passages are not joined


# ---- what the pages show --------------------------------------------------------------------

def address(path: str, params, **changes) -> str:
    """`path` with the request's own query, `changes` applied (None takes a name out)."""
    pairs = [(k, v) for k, v in params.multi_items() if k not in changes]
    pairs += [(k, str(v)) for k, v in changes.items() if v is not None]
    return f"{path}?{urlencode(pairs)}" if pairs else path


def compare_href(params) -> str:
    """The Compare settings page for the search in the address: its words and what it was
    narrowed to, without what the comparison sets for itself."""
    if not params.get("q", "").strip():
        return "/record/compare"
    return address("/record/compare", params, shown=None, start=None, mix=None, tab=None, sort=None, then=None)


def count_text(n: int) -> str:
    return f"{n:,} passage" + ("" if n == 1 else "s")


def mix_text(mix: int) -> str:
    """The balance of meaning and exact words as the page reads it out (record.js says the same)."""
    if mix <= 0:
        return "Exact words only"
    if mix >= 100:
        return "Meaning only"
    return f"Meaning {mix / 100:.2f}, exact words {(100 - mix) / 100:.2f}"


def _share(part: float, whole: float) -> str:
    """A share of the years strip as an SVG length: "34.62%"."""
    return f"{100 * part / whole:.2f}".rstrip("0").rstrip(".") + "%"


def years_strip(sources: list[dict], span: tuple[int, int] | None, year_from: int | None,
                year_to: int | None) -> dict | None:
    """The strip in the Years menu: where each source's years and the chosen years sit across
    the index's whole span, as SVG lengths. Each year is one slot, so a one-year source still
    shows; chosen years outside the span are cut to it."""
    if not span:
        return None
    first, last = span
    slots = last + 1 - first
    bars = [{"label": src["label"], "years": src["years"], "x": _share(src["first"] - first, slots),
             "w": _share(src["last"] + 1 - src["first"], slots)} for src in sources]
    low = min(max(year_from or first, first), last + 1)
    high = min(max((year_to or last) + 1, low), last + 1)
    # the years written under the strip: both ends, then each source's first and last year
    # where there is room (a label needs about a tenth of the strip to itself)
    placed = {first: 0.0, last: 100.0}
    edges = sorted({src["first"]: 100 * (src["first"] - first) / slots for src in sources}.items())
    edges += sorted({src["last"]: 100 * (src["last"] + 1 - first) / slots for src in sources}.items())
    for year, at in edges:
        if year not in placed and all(abs(at - other) >= 10 for other in placed.values()):
            placed[year] = at
    axis = [{"year": year, "x": f"{at:.2f}".rstrip("0").rstrip(".") + "%",
             "anchor": "start" if at == 0 else "end" if at == 100 else "middle"}
            for year, at in sorted(placed.items())]
    return {"first": first, "last": last, "bars": bars, "band_x": _share(low - first, slots),
            "band_w": _share(high - low, slots), "axis": axis}


def form_view(search: RecordSearch, ask: Ask, s: dict[str, str], facts: Facts | None) -> dict:
    """Everything the search form shows: the choices the index offers and what is chosen."""
    coverage = facts.coverage if facts else {}
    sources = []
    for name in source_order(search.registry, coverage):
        info = source_info(search.registry, name)
        years = coverage[name]
        sources.append({"name": name, "label": info.label, "about": info.about, "text_from": info.text_from,
                        "cite": info.cite, "group": info.group, "first": min(years), "last": max(years),
                        "years": years_text(min(years), max(years)), "count": sum(years.values()),
                        "count_text": count_text(sum(years.values())), "checked": name in ask.sources,
                        "index_pages": info.has_index_pages})
    chosen = sum(1 for src in sources if src["checked"])
    if not sources:
        source_summary = "No sources"
    elif chosen == len(sources):
        source_summary = sources[0]["label"] if chosen == 1 else f"All {chosen} sources"
    else:
        source_summary = f"{chosen} of {len(sources)} sources"
    present = set().union(*(facts.chambers.get(src["name"], ()) for src in sources
                            if src["group"] == RECORD_GROUP)) if sources else set()
    chambers = [("", "All")] + [(c, CHAMBERS[c]) for c in RECORD_CHAMBERS if c in present]
    kinds, hidden = search.kinds(facts)
    default_kinds = {k for k, _ in kinds} - (set() if s["search_private_laws"] == "1" else hidden)
    ticked = set(ask.kinds) if ask.kinds else default_kinds
    kind_rows = [{"value": k, "label": label, "checked": k in ticked} for k, label in kinds]
    if len(ticked) == len(kinds):
        kind_summary = "All kinds"
    elif ticked == {k for k, _ in kinds} - hidden and hidden == {"private-law"}:
        kind_summary = "All but private laws"
    else:
        kind_summary = f"{len(ticked)} of {len(kinds)} kinds"
    span = facts.span if facts else None
    picks = [{"label": "All years", "from": "", "to": ""}]
    picks += [{"label": f"{src['label']} years, {src['years']}", "from": src["first"], "to": src["last"]}
              for src in sources]
    more_open = (ask.mix != int(s["search_meaning_pct"]) or ask.per != int(s["search_results"])
                 or ticked != default_kinds or ask.hide_index != (s["search_hide_index_pages"] == "1"))
    # A new search from the form stays in the order of the results on the page: the form carries
    # whatever an address without it would not come to by the settings alone.
    carry = [("sort", ask.sort)] if ask.sort != order_asked({}, s)[0] else []
    if ask.then != order_asked({"sort": ask.sort}, s)[1]:
        carry.append(("then", ask.then))
    return {
        "carry": carry,
        "q": ask.q, "sources": sources, "source_summary": source_summary, "all_sources": chosen == len(sources),
        "from": ask.year_from or "", "to": ask.year_to or "", "year_summary": years_text(ask.year_from, ask.year_to),
        "span": span, "strip": years_strip(sources, span, ask.year_from, ask.year_to), "picks": picks,
        "chamber": ask.chamber, "chambers": chambers,
        "mix": ask.mix, "mix_text": mix_text(ask.mix),
        "per": ask.per, "per_choices": sorted({*PER_CHOICES, ask.per}),
        "kinds": kind_rows, "kind_summary": kind_summary,
        "has_index_pages": any(src["index_pages"] for src in sources), "hide_index": ask.hide_index,
        "more_open": more_open, "max_query": MAX_QUERY,
    }


def ask_summary(search: RecordSearch, ask: Ask, facts: Facts) -> str:
    """What a search was narrowed to, in a line for the list of past searches:
    "All sources, 1860 to 1880, Senate"."""
    labels = sorted(source_info(search.registry, name).label for name in ask.sources)
    if len(ask.sources) == len(facts.coverage):
        sources = "All sources"
    elif len(labels) <= 2:
        sources = " and ".join(labels)
    else:
        sources = f"{len(labels)} of {len(facts.coverage)} sources"
    years = years_text(ask.year_from, ask.year_to)
    parts = [sources, years[0].lower() + years[1:]]
    if ask.chamber:
        parts.append(CHAMBERS[ask.chamber])
    return ", ".join(parts)


def took_line(answer: Answer) -> str:
    """The results page's line on how long the search took: step by step when it was ranked just
    now, else that it came from the kept list."""
    if answer.fresh:
        return steps_line(answer.timings, answer.ask.mix)
    return f"Took {seconds(answer.timings.total)}, from the ranked list kept for this search."


def remember(search: RecordSearch, request: Request, answer: Answer) -> None:
    """Add this search to the asker's past searches. The address is kept without what only
    pages through one search or puts it in another order (`shown`, `tab`, `sort`, `then`), so a
    reload, the next results or a change of order adds nothing.
    Never fails the search: a list that cannot be written is logged and left."""
    params = urlencode([(k, v) for k, v in request.query_params.multi_items()
                        if k not in ("shown", "tab", "start", "sort", "then")])
    at = search.site.now()
    try:
        conn = search.site.connect()
        try:
            history.record(conn, request.state.user, at=at.timestamp() if hasattr(at, "timestamp") else float(at),
                           query=answer.ask.q, params=params, summary=ask_summary(search, answer.ask, answer.facts),
                           took_ms=answer.timings.total, steps=took_line(answer),
                           keep=int(answer.settings["search_history_keep"]))
        finally:
            conn.close()
    except sqlite3.Error:
        log.exception("could not add to the past searches")


def cards_view(search: RecordSearch, answer: Answer) -> list[dict]:
    """The opened results as the page shows them: numbered from their place in the list. Each
    shows its passages in pieces: one passage, or passages in a row joined into one text
    (`crecsearch.joined`). A piece is {"passage": what is cited and linked (a joined text as one
    passage: the first one's id and link, the whole text, one citation), "members": its passages
    as the index holds them, "ids": their ids (a tuple), "to": the last one's id when it is
    joined, "corrected", "excerpt"}."""
    count = int(answer.settings["search_passages"])
    width = int(answer.settings["search_excerpt_chars"])
    how = answer.settings["search_join_excerpt"]
    cards = []
    runs = [shown_runs(hit, count, answer.cutting is not None) for hit in answer.hits]
    told = [ph.passage for pieces in runs for run in pieces for ph in run]
    corrected = search.corrected_labels(told)
    first_read = search.first_read(told + list(answer.before.values())) if answer.cutting else {}
    for number, (hit, pieces) in enumerate(zip(answer.hits, runs), answer.first + 1):
        info = source_info(search.registry, hit.debate.source)
        passages = []
        for run in pieces:
            labels = list(dict.fromkeys(filter(None, (corrected.get(ph.passage.passage_id) for ph in run))))
            if len(run) == 1:
                ph = run[0]
                text, spans, before, after = excerpt(ph.passage.text, ph.highlight, width,
                                                     ph.phrases[0] if ph.phrases else None)
                passages.append({"passage": ph.passage, "members": (ph.passage,), "ids": (ph.passage.passage_id,), "to": None,
                                 "corrected": corrected.get(ph.passage.passage_id),
                                 "excerpt": Markup("…" if before else "") + marked(text, spans) + Markup("…" if after else "")})
                continue
            earlier = answer.before.get(run[0].passage.passage_id)
            one = joined_mod.join([ph.passage for ph in run], cutting=answer.cutting, originals=first_read,
                                  before=(first_read.get(earlier.passage_id) or earlier.text) if earlier else "",
                                  last=run[-1].passage.ordinal == hit.total - 1)
            passages.append({"passage": one.as_passage(), "members": tuple(ph.passage for ph in run), "ids": one.ids,
                             "to": one.ids[-1],
                             "corrected": "; ".join(labels) or None, "excerpt": joined_excerpt(one, run, width, how)})
        cards.append({
            "number": number, "hit": hit, "passages": passages, "source": info.label,
            "kind": chamber_label(hit.debate.chamber, info.chamber_labels),
            "whole": "Whole debate" if info.group == RECORD_GROUP else "Whole statute",
            "scanned": hit.unit.scanned or any(p["passage"].scanned for p in passages)})
    return cards


def shown_passages(cards: list[dict]) -> list[tuple]:
    """What the results show, as `RecordSearch.saved_labels` takes it."""
    return [shown["members"] for card in cards for shown in card["passages"]]


def is_record(group: Group | None) -> bool:
    """Whether a list is of debates (its kinds are chambers) and not, say, of statutes."""
    return group is None or group.title == RECORD_GROUP


def sort_menus(params, ask: Ask, tab: str, record: bool) -> list[dict]:
    """The menus that change the order of the results: "Sort by", and "then by" once the first
    is not best match. Each option is a link to the same search in that order, opened from its
    first results; a second order the address chose stays where it still applies."""
    labels = SORT_LABELS if record else dict(SORT_LABELS, chamber=KIND_LABEL)
    chosen = ask.then if params.get("then", "") in SORT_LABELS else None   # the address's own choice

    def link(sort: str, then: str | None) -> str:
        return address("/record/results", params, tab=tab, shown=None, sort=sort, then=then)

    def menu(what: str, now: str, options: list[tuple[str, str]]) -> dict:
        return {"what": what, "value": labels[now],
                "options": [{"label": labels[name], "href": href, "current": name == now} for name, href in options]}

    def kept_then(sort: str) -> str | None:
        if chosen is None or sort == "relevance":
            return None
        return chosen if chosen == "relevance" or can_follow(sort, chosen) else None

    menus = [menu("Sort by", ask.sort, [(name, link(name, kept_then(name))) for name in SORT_LABELS])]
    if ask.sort != "relevance":
        menus.append(menu("then by", ask.then, [(name, link(ask.sort, name)) for name in SORT_LABELS
                                                if name == "relevance" or can_follow(ask.sort, name)]))
    return menus


def results_view(search: RecordSearch, params, answer: Answer) -> dict:
    ask, ranking = answer.ask, answer.ranking
    kept = len(ranking.debates) if ranking else 0
    shown = min(ask.shown, kept)
    record = is_record(answer.group)
    cards = cards_view(search, answer)
    tabs = []
    if len(answer.ranked) > 1:
        for group in answer.groups:
            slug = tab_slug(group.title)
            listed = answer.ranked[slug]
            tabs.append({"slug": slug, "label": tab_label(group.title), "selected": slug == answer.tab,
                         "count": f"{len(listed.debates):,}" + ("+" if listed.found > len(listed.debates) else ""),
                         "href": address("/record/results", params, tab=slug, shown=None)})
    more = None
    if shown < kept:
        more = {"count": min(ask.per, kept - shown),
                "href": address("/record/results", params, tab=answer.tab, shown=shown + ask.per),
                "fragment": address("/record/more", params, tab=answer.tab, shown=None, start=None)}
    took = answer.timings.total
    quoted = phrases_text(ranking.phrases) if ranking else ""
    return {
        "tabs": tabs, "tab": answer.tab, "cards": cards, "kept": kept, "shown": shown, "per": ask.per,
        "line": results_line(shown, kept, ranking.found, order_text(ask, record)) if kept else None,
        "sort": sort_menus(params, ask, answer.tab, record) if kept > 1 else [],
        "steps": took_line(answer),
        "slow_note": (f"This search took {took / 1000:.1f} seconds."
                      if answer.fresh and took > int(answer.settings["search_slow_ms"]) else None),
        "more": more, "export": address("/record/export.xlsx", params, tab=answer.tab),
        "citations": [p["passage"].citation for card in cards for p in card["passages"]],
        "nothing": PHRASES_NOWHERE.format(phrases=quoted) if quoted else NOTHING_MATCHED,
        "required": PHRASES_REQUIRED.format(phrases=quoted) if quoted else None,
    }


def spreadsheet(title: str, columns, rows, filename: str) -> Response:
    """A one-sheet workbook of these rows of text, as a download."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title
    ws.append(list(columns))
    for row in rows:  # scanned OCR text is untrusted: no control characters openpyxl rejects
        ws.append([ILLEGAL_CHARACTERS_RE.sub("", value) for value in row])
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"  # never a formula, whatever the text starts with
    buf = io.BytesIO()
    wb.save(buf)
    return Response(buf.getvalue(), media_type=XLSX,
                    headers={"Content-Disposition": f'attachment; filename="{filename}"'})


def add_routes(app, *, site, render, record_home: Path, embedder_factory=None, warm: bool = False) -> RecordSearch:
    search = RecordSearch(site, record_home, embedder_factory)
    if warm and site.local:
        search.start_warm_up()

    @app.get("/record/status")
    def record_status():
        return JSONResponse(search.status())

    def form_page(request: Request, problem: str | None = None, status: int = 200):
        """The form without results: the blank page, a bad address, or no index."""
        s = search.settings()
        facts = None
        try:
            ix, stamp = search.open()
            try:
                facts = search.facts(ix, stamp)
            finally:
                ix.close()
        except IndexMissing:
            problem, status = search.missing_text, 200
        ask = search.ask(request.query_params, s, facts)
        return render(request, "record.html", {"form": form_view(search, ask, s, facts), "problem": problem,
                                               "results": None, "q": ask.q, "helpers": _Helpers,
                                               "pane_wide": s["search_pane_pct"],
                                               "compare_href": compare_href(request.query_params)}, status)

    def fragment_message(text: str, status: int = 200) -> Response:
        return Response(f'<p class="message error">{escape(text)}</p>', status_code=status, media_type="text/html")

    @app.get("/record")
    def record_form(request: Request):
        return form_page(request)

    @app.get("/record/results")
    def record_results(request: Request):
        try:
            answer = search.answer(request.query_params)
        except IndexMissing:
            return form_page(request, search.missing_text)
        except _Problem as exc:
            return form_page(request, exc.message, exc.status)
        remember(search, request, answer)
        results = results_view(search, request.query_params, answer)
        return render(request, "record.html", {
            "form": form_view(search, answer.ask, answer.settings, answer.facts), "problem": None,
            "results": results, "saved": search.saved_labels(request, shown_passages(results["cards"])), "q": answer.ask.q,
            "helpers": _Helpers, "compare_href": compare_href(request.query_params),
            "pane_wide": answer.settings["search_pane_pct"]})

    @app.get("/record/more")
    def record_more(request: Request):
        """The next results of the open tab, as cards to add to the page."""
        start = _whole(request.query_params.get("start"), 0, 10 ** 8)
        try:
            answer = search.answer(request.query_params, start=10 ** 9 if start is None else start)
        except IndexMissing:
            return fragment_message(search.missing_text)
        except _Problem as exc:
            return fragment_message(exc.message, exc.status)
        cards = cards_view(search, answer)
        response = render(request, "_record_results.html", {"cards": cards, "q": answer.ask.q,
                                                            "saved": search.saved_labels(request, shown_passages(cards)),
                                                            "helpers": _Helpers})
        kept = len(answer.ranking.debates) if answer.ranking else 0
        response.headers["X-Record-Total"] = str(kept)
        if kept:  # the results line once these cards are added, in the page's own words
            response.headers["X-Record-Line"] = results_line(min(answer.first + len(answer.hits), kept), kept,
                                                             answer.ranking.found,
                                                             order_text(answer.ask, is_record(answer.group)))
        return response

    @app.get("/record/export.xlsx")
    def record_export(request: Request):
        """The results shown in the open tab, as a spreadsheet."""
        try:
            answer = search.answer(request.query_params)
        except IndexMissing:
            return form_page(request, search.missing_text)
        except _Problem as exc:
            return form_page(request, exc.message, exc.status)
        rows = [(shown["passage"].citation, card["hit"].debate.heading, card["hit"].debate.date.isoformat(), card["kind"],
                 card["hit"].debate.source, shown["passage"].text, shown["passage"].pdf_url, card["hit"].unit.details_url)
                for card in cards_view(search, answer) for shown in card["passages"]]
        return spreadsheet("Record search", EXPORT_COLUMNS, rows, f"record-search-{site.now().date().isoformat()}.xlsx")

    @app.get("/record/debate/{debate_id}")
    def record_debate(request: Request, debate_id: str, q: str = ""):
        try:
            ix = _open(record_home)
        except IndexMissing:
            return form_page(request, search.missing_text)
        try:
            try:
                debate, unit, passages = ix.debate(debate_id)
            except KeyError:
                raise HTTPException(404) from None
            except sqlite3.DatabaseError:
                return form_page(request, search.missing_text)
        finally:
            ix.close()
        labels = search.corrected_labels(passages)
        if search.corrections:                       # one still on its way into the index reads right here already
            passages = search.corrections.as_corrected(passages)
        spans = search_mod.highlights([p.text for p in passages], search_mod.highlight_terms(q))
        info = source_info(search.registry, debate.source)
        return render(request, "record_debate.html",
                      {"debate": debate, "unit": unit, "passages": list(zip(passages, spans)),
                       "corrected": labels, "saved": search.saved_labels(request, [(p,) for p in passages]), "helpers": _Helpers, "scanned_label": SCANNED_LABEL, "source": info.label, "q": q[:MAX_QUERY],
                       "kind": chamber_label(debate.chamber, info.chamber_labels),
                       "record": info.group == RECORD_GROUP, "pane_wide": search.settings()["search_pane_pct"]})

    return search


def page_from(passage) -> str | None:
    """Who "See it on the page" will ask for this passage's page, or None when it shows text."""
    from webapp import pagepane   # pagepane builds on this module

    return pagepane.page_from(passage)


def link_label(url: str) -> str | None:
    """What to call a passage's stored link ("Open the PDF"), or None for one not to offer
    (record.js names the pane's link by the same rule)."""
    if not url.startswith("https://"):
        return None
    return "Open the PDF" if re.search(r"\.pdf(?:[#?]|$)", url, re.I) else "Open the page"


class _Helpers:
    """Formatting helpers the templates call."""

    page_from = staticmethod(page_from)
    link_label = staticmethod(link_label)
    date = staticmethod(long_date)
    congress = staticmethod(congress_label)
    marked = staticmethod(marked)
    quote = staticmethod(lambda s: quote(s, safe=""))
    scanned_label = SCANNED_LABEL
