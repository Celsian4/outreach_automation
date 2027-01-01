"""Correcting misread text: who may, saving a correction, undoing one, and the list of them all.

The record and the index work are `crecsearch.corrections`. A save or an undo is recorded first
and then written into the index at once; when the index can't be changed just then (an index run
has it), a thread tries again every half minute. On the search site on one's own computer the
same thread also puts corrections back after the index was rebuilt or replaced.

Saving asks for the account's permission (`users.can_correct`; the one person of a local site has
it), the page's form token, and the fingerprint of the text the editor was opened on.
"""
from __future__ import annotations

import logging
import re
import threading
from dataclasses import replace
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from typing import Sequence

from fastapi import Form, Request
from fastapi.responses import JSONResponse, RedirectResponse
from markupsafe import Markup, escape
from starlette.exceptions import HTTPException

from crecsearch import corrections as record
from crecsearch.index import IndexMissing
from crecsearch.model import Passage

from . import auth, db
from .history import _when
from .search import RecordSearch, index_stamp, long_date

log = logging.getLogger(__name__)

FILE_NAME = "corrections.db"
RETRY_SECONDS = 30
PER_PAGE = 50
NOT_ALLOWED = "Your account isn't set up to correct text. Ask whoever runs this site."
SAVED = "Saved. Searches now use the corrected text."
SAVED_WITH = "Saved, here and in {n} neighboring passage{s} that repeat{v} the same paragraph. Searches now use the corrected text."
SAVED_JOINED = "Saved in {n} passages. Searches now use the corrected text."
NOT_WHOLE = (" A change at a place where two passages meet could not be kept: the index doesn't record whether "
             "a new paragraph starts there.")
WAITING = "Not in the search index yet."
LEFT = "Not used: the index now holds a different reading of this passage."
GONE = "Not used: this passage isn't in the index now."
_WORD = re.compile(r"\s+|\S+\s*")


def changed(before: str, after: str) -> Markup:
    """The two texts as one, the words taken out in <del> and the words put in in <ins>."""
    a, b = _WORD.findall(before), _WORD.findall(after)
    out = []
    for tag, i1, i2, j1, j2 in SequenceMatcher(None, a, b, autojunk=len(a) > 1000).get_opcodes():
        if tag == "equal":
            out.append(escape("".join(a[i1:i2])))
            continue
        if i2 > i1:
            out.append(Markup("<del>") + escape("".join(a[i1:i2])) + Markup("</del>"))
        if j2 > j1:
            out.append(Markup("<ins>") + escape("".join(b[j1:j2])) + Markup("</ins>"))
    return Markup("").join(out)


class Corrections:
    def __init__(self, site, search: RecordSearch):
        self.site, self.search = site, search
        self.store = record.Store(Path(site.data_dir) / FILE_NAME)
        self._wake = threading.Event()
        self._thread: threading.Thread | None = None
        self._thread_lock = threading.Lock()
        self._apply_lock = threading.Lock()      # one pass at a time, with what it says of `_settled`
        self._settled: tuple | None = None       # the index state last found to hold every correction

    # ---- who ---------------------------------------------------------------------------------
    def allowed(self, request: Request) -> bool:
        if self.site.local:
            return True
        conn = self.site.connect()
        try:
            return auth.may_correct(conn, request.state.user)
        finally:
            conn.close()

    def name(self, request: Request) -> str:
        return self.search.settings()["search_corrector_name"] if self.site.local else request.state.user

    def now(self) -> float:
        now = self.site.now()
        return now.timestamp() if isinstance(now, datetime) else float(now)

    # ---- what passages say -------------------------------------------------------------------
    def effective(self, passage: Passage) -> record.Effective:
        return self.store.effective([passage])[passage.passage_id]

    def as_corrected(self, passages: Sequence[Passage]) -> list[Passage]:
        found = self.store.effective(passages)
        return [replace(p, text=found[p.passage_id].text) for p in passages]

    def first_read(self, passages: Sequence[Passage]) -> dict[str, str]:
        """{passage id: its text as first read from the scan} for those of `passages` corrected
        since: how passages meet is worked out from these (`crecsearch.joined.join`)."""
        found = self.store.effective(passages)
        return {pid: now.original for pid, now in found.items() if now.original is not None}

    def label(self, now: record.Effective) -> str | None:
        if now.who is None:
            return None
        said = f"Corrected by {now.who}, {long_date(datetime.fromtimestamp(now.at).date())}"
        return f"{said}. {WAITING}" if now.waiting else said

    def labels(self, passages: Sequence[Passage]) -> dict[str, str]:
        found = self.store.effective(passages)
        return {pid: label for pid, now in found.items() if (label := self.label(now))}

    # ---- the index ---------------------------------------------------------------------------
    def apply(self) -> record.Outcome:
        """Bring the index in line with the record now; if it can't be, keep trying."""
        with self._apply_lock:
            before = self._stamp()
            out = record.bring_in_line(self.store, self.search.home, self.search._embedder)
            # settled only when a pass found nothing to do in an index that stayed as it was; one
            # that wrote is looked over again by the thread
            self._settled = before if out.done and not out.changed and before == self._stamp() else None
            if self._settled is None:
                self.watch()
        return out

    def _stamp(self) -> tuple | None:
        try:
            return index_stamp(self.search.home)
        except IndexMissing:
            return None

    def watch(self) -> None:
        """Start the thread that puts right whatever the index doesn't hold yet."""
        with self._thread_lock:
            if self._thread is None:
                self._thread = threading.Thread(target=self._watch, name="record-corrections", daemon=True)
                self._thread.start()

    def _watch(self) -> None:
        while True:
            try:
                if self.store.path.exists() and index_stamp(self.search.home) != self._settled:
                    self.apply()
            except IndexMissing:
                pass
            except Exception:
                log.exception("corrections: the index could not be brought in line")
            self._wake.wait(RETRY_SECONDS)


def add_routes(app, *, site, render, require_csrf, search: RecordSearch, watch: bool = False) -> Corrections:
    mine = Corrections(site, search)
    search.corrections = mine
    if watch:
        mine.watch()

    @app.post("/record/correct")
    def correct(request: Request, csrf: str = Form(""), p: str = Form(""), to: str = Form(""), base: str = Form(""),
                text: str = Form("")):
        """`to`: the last of the passages in a row that `text` is the joined text of (the page
        pane's `to`); without it, `text` is the one passage `p`."""
        require_csrf(request, csrf)
        if not mine.allowed(request):
            return JSONResponse({"message": NOT_ALLOWED}, 403)
        try:
            ix, _stamp = search.open()
        except IndexMissing:
            raise HTTPException(404) from None
        try:
            if to and to != p:
                saved = record.correct_joined(mine.store, ix, p, to, base, text, who=mine.name(request), at=mine.now())
            else:
                saved = record.correct(mine.store, ix, p, base, text, who=mine.name(request), at=mine.now())
        except (KeyError, ValueError):
            raise HTTPException(404) from None
        except record.Refused as exc:
            return JSONResponse({"message": str(exc)}, 409)
        finally:
            ix.close()
        out = mine.apply()
        others = len(saved.passages) - 1
        if to and to != p:
            message = (SAVED_JOINED.format(n=others + 1) if others else SAVED) + ("" if saved.whole else NOT_WHOLE)
        else:
            message = SAVED if not others else SAVED_WITH.format(n=others, s="" if others == 1 else "s",
                                                                 v="s" if others == 1 else "")
        return JSONResponse({"message": message if out.done else out.reason, "applied": out.done,
                             "passages": list(saved.passages)})

    def page_of(request: Request, *, message: str | None = None, status: int = 200):
        number = request.query_params.get("page", "")
        number = max(1, int(number)) if number.isascii() and number.isdigit() and len(number) < 7 else 1
        rows = mine.store.listing(PER_PAGE + 1, (number - 1) * PER_PAGE)
        more, rows = len(rows) > PER_PAGE, rows[:PER_PAGE]
        stored: dict[str, Passage] = {}
        try:
            ix, _stamp = search.open()
            try:
                stored = {p.passage_id: p for r in rows if (p := ix.passage(r.passage_id)) is not None}
            finally:
                ix.close()
            there = True
        except IndexMissing:
            there = False
        found = mine.store.effective(list(stored.values()))
        latest = {max(r.id for r in rows if r.passage_id == pid) for pid in stored}
        entries = []
        for r in rows:
            state = None
            if there and r.passage_id not in stored:
                state = GONE
            elif there and found[r.passage_id].reading != r.reading:
                state = LEFT
            elif there and found[r.passage_id].waiting and r.id in latest:
                state = WAITING
            stamp, when = _when(r.at)
            undone = _when(r.undone_at) if r.undone_at is not None else None
            entries.append({"c": r, "text": changed(r.before, r.after), "stamp": stamp, "when": when, "undone": undone,
                            "state": state if r.undone_at is None or state == WAITING else None})
        return render(request, "record_corrections.html", {
            "entries": entries, "may": mine.allowed(request), "message": message, "page": number,
            "newer": number > 1, "older": more}, status)

    @app.get("/record/corrections")
    def corrections_page(request: Request):
        return page_of(request)

    @app.post("/record/corrections/undo")
    def undo(request: Request, csrf: str = Form(""), number: str = Form("")):
        require_csrf(request, csrf)
        if not mine.allowed(request):
            return page_of(request, message=NOT_ALLOWED, status=403)
        if not (number.isascii() and number.isdigit() and len(number) < 16):
            raise HTTPException(404)
        try:
            mine.store.undo(int(number), mine.name(request), mine.now())
        except record.CannotUndo as exc:
            return page_of(request, message=str(exc), status=409)
        mine.apply()
        return RedirectResponse("/record/corrections", status_code=303)

    return mine
