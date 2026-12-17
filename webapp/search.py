"""The Record search page: form, results, spreadsheet export and per-debate passages.

No search logic lives here: it calls ``crecsearch.search.search`` against a fresh read-only
index per request and formats the answer. Searches run in worker threads (``def`` endpoints),
so a slow one doesn't block other pages.
"""
from __future__ import annotations

import io
import logging
import sqlite3
import threading
import time
from datetime import date
from pathlib import Path
from urllib.parse import quote

import openpyxl
from fastapi import Request
from fastapi.responses import Response
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from markupsafe import Markup, escape
from starlette.exceptions import HTTPException

from crecsearch import search as search_mod
from crecsearch.config import DEFAULTS as INDEX_DEFAULTS
from crecsearch.embed import ModelNotInstalled
from crecsearch.index import Index, IndexMissing
from crecsearch.search import Filters, SearchSettings, query_words

from . import db

NOT_INDEXED = "The Record index isn't on this server yet. Run crecsearch sync from the Mac."
SCANNED_LABEL = "Scanned text: check the PDF before quoting."
MODEL_UNAVAILABLE = "The search model couldn't be loaded, so searching is unavailable. Try again later."
MODEL_NOT_INSTALLED = ("Search model not installed on this server, so searching is unavailable. "
                       "Whoever runs the site: see \"Search model\" in docs/record-search.md.")
MODEL_MISMATCH = "The search model doesn't match the index, so searching is unavailable until the index is rebuilt."
SEARCH_FAILED = "The search hit an unexpected problem and couldn't finish. Try again, or tell whoever runs this site."
MODEL_RETRY_SECONDS = 60
log = logging.getLogger("webapp")
MAX_QUERY = search_mod.MAX_QUERY_CHARS
CHAMBERS = {"house": "House", "senate": "Senate", "extensions": "Extensions of Remarks"}
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
EXPORT_COLUMNS = ("Citation", "Heading", "Date", "Chamber", "Source", "Excerpt", "PDF link",
                  "govinfo link")
SEARCH_SETTINGS = ("search_meaning_pct", "search_candidates", "search_results", "search_focus_pct",
                   "search_match_threshold_pct", "search_year_from", "search_slow_ms")
_MONTHS = ("Jan.", "Feb.", "Mar.", "Apr.", "May", "June", "July", "Aug.", "Sept.", "Oct.", "Nov.", "Dec.")
_ORDINAL = {1: "1st", 2: "2d", 3: "3d"}


class _Problem(Exception):
    """A request the page answers with a message (and this status) instead of results."""

    def __init__(self, message: str, status: int = 400):
        super().__init__(message)
        self.message, self.status = message, status


def chamber_label(chamber: str) -> str:
    return CHAMBERS.get(chamber, chamber.capitalize())


def long_date(d: date) -> str:
    return f"{_MONTHS[d.month - 1]} {d.day}, {d.year}"


def congress_label(congress: int, session: int) -> str:
    suffix = "th" if 10 <= congress % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(congress % 10, "th")
    return f"{congress}{suffix} Cong., {_ORDINAL.get(session, f'{session}th')} Sess."


def focus_label(matched: int, total: int) -> str:
    share = matched / total if total else 0
    return "high" if share >= 0.5 else "medium" if share >= 0.2 else "low"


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


def _coverage_summary(coverage: dict) -> dict:
    years = sorted({y for per in coverage.values() for y in per})
    if not years:
        return {"first": None, "last": None, "missing": [], "more": 0, "sources": []}
    have = set(years)
    missing = [y for y in range(years[0], years[-1] + 1) if y not in have]
    return {"first": years[0], "last": years[-1], "missing": missing[:15],
            "more": max(len(missing) - 15, 0), "sources": sorted(coverage)}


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

    def __getattr__(self, name):
        return getattr(self._embedder, name)


def _year(value: str, label: str) -> int | None:
    value = (value or "").strip()
    if not value:
        return None
    if not (value.isascii() and value.isdigit() and len(value) <= 4):
        raise _Problem(f"{label} must be a four-digit year, or blank.")
    return int(value)


def add_routes(app, *, site, render, record_home: Path, embedder_factory=None) -> None:
    embedders = _Embedders(embedder_factory)

    def settings() -> tuple[SearchSettings, int, int]:
        conn = site.connect()
        try:
            n = {name: int(db.get_setting(conn, name)) for name in SEARCH_SETTINGS}
        finally:
            conn.close()
        return (SearchSettings(meaning_pct=n["search_meaning_pct"], candidates=n["search_candidates"],
                               results=n["search_results"], focus_pct=n["search_focus_pct"],
                               threshold_pct=n["search_match_threshold_pct"]),
                n["search_year_from"], n["search_slow_ms"])

    def parse(q, year_from, year_to, chamber, source) -> tuple[str, Filters, dict]:
        form = {"q": q or "", "from": (year_from or "").strip(), "to": (year_to or "").strip(),
                "chamber": chamber or "", "source": source or ""}
        if len(form["q"]) > MAX_QUERY:
            raise _Problem(f"That topic is too long: please use at most {MAX_QUERY:,} characters.")
        low, high = _year(year_from, "The first year"), _year(year_to, "The last year")
        if chamber and chamber not in CHAMBERS:
            raise _Problem("Choose House, Senate, Extensions of Remarks, or all chambers.")
        flt = Filters(year_from=low, year_to=high,
                      chambers={chamber} if chamber else None,
                      sources={source} if source else None)
        return form["q"].strip(), flt, form

    def page(request: Request, name: str, ctx: dict, status: int = 200):
        return render(request, name, ctx, status)

    def not_indexed(request: Request, form: dict | None = None):
        return page(request, "record.html", {"problem": NOT_INDEXED, "form": form or _blank(0),
                                             "cov": None, "result": None, "debates": [],
                                             "chambers": CHAMBERS})

    def _blank(year_from: int) -> dict:
        return {"q": "", "from": str(year_from) if year_from else "", "to": "", "chamber": "",
                "source": ""}

    def run(q: str, flt: Filters, s: SearchSettings):
        """Search a fresh read-only index; the results are plain data, so it can be closed at once."""
        ix = _open(record_home)
        try:
            try:
                emb = embedders.get(ix)
            except ModelNotInstalled:
                raise _Problem(MODEL_NOT_INSTALLED, 503) from None
            except Exception:
                raise _Problem(MODEL_UNAVAILABLE, 503) from None
            try:
                return search_mod.search(ix, emb, q, filters=flt, settings=s)
            except ValueError:  # model and index disagree (dims)
                log.exception("Record search: model and index disagree")
                raise _Problem(MODEL_MISMATCH, 503) from None
            except sqlite3.DatabaseError:
                log.exception("Record search: the index is unreadable")
                raise IndexMissing(NOT_INDEXED) from None
            except Exception:
                log.exception("Record search failed")
                raise _Problem(SEARCH_FAILED, 500) from None
        finally:
            ix.close()

    def results_context(request, q, year_from, year_to, chamber, source):
        s, default_from, slow_ms = settings()
        text, flt, form = parse(q, year_from, year_to, chamber, source)
        if not text:
            raise _Problem("Enter a topic to search for.", 200)
        res = run(text, flt, s)
        ctx = {"form": form, "result": res, "debates": res.debates, "problem": None,
               "cov": _coverage_summary(res.coverage), "chambers": CHAMBERS, "q": text,
               "slow_note": (f"This search took {res.elapsed_ms / 1000:.1f} seconds."
                             if res.elapsed_ms > slow_ms else None),
               "citations": [p.passage.citation for h in res.debates for p in h.passages],
               "helpers": _Helpers}
        return ctx

    @app.get("/record")
    def record_form(request: Request):
        s, default_from, _slow = settings()
        form = _blank(default_from)
        try:
            ix = _open(record_home)
        except IndexMissing:
            return not_indexed(request, form)
        try:
            cov = _coverage_summary(ix.coverage())
        except sqlite3.DatabaseError:
            return not_indexed(request, form)
        finally:
            ix.close()
        return page(request, "record.html", {"form": form, "cov": cov, "result": None,
                                             "debates": [], "problem": None, "chambers": CHAMBERS})

    def shared_error(request, exc: _Problem, form: dict | None):
        _s, default_from, _slow = settings()
        return page(request, "record.html",
                    {"form": form or _blank(default_from), "cov": None, "result": None,
                     "debates": [], "problem": exc.message, "chambers": CHAMBERS}, exc.status)

    @app.get("/record/results")
    def record_results(request: Request, q: str = "", chamber: str = "", source: str = ""):
        qp = request.query_params
        year_from, year_to = qp.get("from", ""), qp.get("to", "")
        try:
            ctx = results_context(request, q, year_from, year_to, chamber, source)
        except IndexMissing:
            return not_indexed(request, {"q": q, "from": year_from, "to": year_to,
                                         "chamber": chamber, "source": source})
        except _Problem as exc:
            return shared_error(request, exc, {"q": q, "from": year_from, "to": year_to,
                                               "chamber": chamber, "source": source})
        return page(request, "record.html", ctx)

    @app.get("/record/export.xlsx")
    def record_export(request: Request, q: str = "", chamber: str = "", source: str = ""):
        qp = request.query_params
        try:
            ctx = results_context(request, q, qp.get("from", ""), qp.get("to", ""), chamber, source)
        except IndexMissing:
            return not_indexed(request)
        except _Problem as exc:
            return shared_error(request, exc, None)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Record search"
        ws.append(list(EXPORT_COLUMNS))
        def clean(v):  # scanned OCR text is untrusted: no control characters openpyxl rejects
            return ILLEGAL_CHARACTERS_RE.sub("", v)

        for hit in ctx["debates"]:
            for ph in hit.passages:
                p = ph.passage
                ws.append([clean(v) for v in (
                    p.citation, hit.debate.heading, hit.debate.date.isoformat(),
                    chamber_label(hit.debate.chamber), hit.debate.source, p.text,
                    p.pdf_url, hit.unit.details_url)])
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.data_type = "s"  # never a formula, whatever the text starts with
        buf = io.BytesIO()
        wb.save(buf)
        name = f"record-search-{site.now().date().isoformat()}.xlsx"
        return Response(buf.getvalue(), media_type=XLSX,
                        headers={"Content-Disposition": f'attachment; filename="{name}"'})

    @app.get("/record/debate/{debate_id}")
    def record_debate(request: Request, debate_id: str, q: str = ""):
        try:
            ix = _open(record_home)
        except IndexMissing:
            return not_indexed(request)
        try:
            try:
                debate, unit, passages = ix.debate(debate_id)
            except KeyError:
                raise HTTPException(404) from None
            except sqlite3.DatabaseError:
                return not_indexed(request)
        finally:
            ix.close()
        words = query_words(q[:MAX_QUERY])
        spans = search_mod.highlights([p.text for p in passages], words) if words else [[] for _ in passages]
        shown = list(zip(passages, spans))
        return page(request, "record_debate.html",
                    {"debate": debate, "unit": unit, "passages": shown, "helpers": _Helpers,
                     "scanned_label": SCANNED_LABEL})


class _Helpers:
    """Formatting helpers the templates call."""

    chamber = staticmethod(chamber_label)
    date = staticmethod(long_date)
    congress = staticmethod(congress_label)
    focus = staticmethod(focus_label)
    marked = staticmethod(marked)
    quote = staticmethod(lambda s: quote(s, safe=""))
