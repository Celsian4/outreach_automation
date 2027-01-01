"""See it on the page: the page a passage is printed on, beside the results.

`GET /record/pane` answers what the pane shows for one passage, as JSON; `GET /record/page.png`
is the picture. With `to`, the id of a later passage of the same debate, it answers for the
passages from the one to the other joined into one text (`crecsearch.joined`), on the first
one's page. What a passage gets depends on what its stored link names:

- a scanned passage with a GovInfo PDF link (the bound Record): the PDF page as a picture, with
  the passage's lines and the searcher's words placed on it from the PDF's own word positions;
- a scanned passage with an Internet Archive page link (the Globe): the page image, no highlight;
- anything else (the Statutes, whose text is not a scan; a link to another host): the text.

A page that has to be downloaded first can take a while, so the pane asks twice: `quick=1`
answers at once with the text (and `pending`, who the page is being asked of) unless the page is
already kept, and the second request waits for the download, at most the Settings' wait.

The only requests that leave the machine are for those two kinds of public page link, exactly
as stored in the index, with no key and none of the searcher's words. PDFs and images are kept
in `<site data folder>/page-cache`, never in the index folder. Whatever goes wrong on the way to
a picture (no network, no renderer, a file that isn't a PDF) ends as the text, never an error.
"""
from __future__ import annotations

import logging
import sqlite3
from dataclasses import replace
from pathlib import Path
from urllib.parse import quote

from fastapi import Request
from fastapi.responses import JSONResponse, Response
from starlette.exceptions import HTTPException

from crecsearch import corrections as record
from crecsearch import search as search_mod
from crecsearch.corrections import fingerprint
from crecsearch.index import IndexMissing
from crecsearch.locate import page_count, page_words, place
from crecsearch.model import Passage
from crecsearch.pagecache import PAGE_WIDTH, PageLink, PdfCache, can_render, page_link

from webapp.search import MAX_QUERY, RecordSearch, marked

log = logging.getLogger(__name__)

UNPLACED = "Couldn't place this passage on the page."
STARTS_BEFORE = "This passage starts on the page before."
CONTINUES = "This passage continues on the next page."
NO_IMAGE = "The page image couldn't be loaded, so here is the text."
NO_HIGHLIGHT = "This source's pages are shown without a highlight."
PICTURE_CACHE = "private, max-age=86400"
FROM = {"pdf": "GovInfo", "leaf": "the Internet Archive"}


def _link(passage: Passage) -> PageLink | None:
    """The page picture a passage can have: only a scanned passage has a page worth showing."""
    return page_link(passage.pdf_url) if passage.scanned else None


def page_from(passage: Passage) -> str | None:
    """Who the pane will ask for this passage's page ("GovInfo"), or None when it shows text."""
    link = _link(passage)
    return FROM[link.kind] if link else None


def _whole(value: str) -> int | None:
    return int(value) if value.isascii() and value.isdigit() and len(value) <= 6 else None


def picture_widths(sharpest: int) -> list[int]:
    """The widths, in pixels, a drawn page can be asked for: the standard picture, then half as
    wide again at a time, up to `sharpest`. A pane dragged wider asks for the next one up, so the
    page gets sharper and not only larger; a few fixed sizes keep the browser's kept copies useful
    and bound what one request can make the site draw."""
    return list(range(PAGE_WIDTH, max(PAGE_WIDTH, sharpest) + 1, PAGE_WIDTH // 2))


class PagePane:
    def __init__(self, search: RecordSearch, data_dir: Path, download=None, fetch=None):
        self.search = search
        made = {name: fn for name, fn in (("download", download), ("fetch", fetch)) if fn is not None}
        self.cache = PdfCache(Path(data_dir) / "page-cache", **made)

    def _cache(self) -> PdfCache:
        settings = self.search.settings()
        self.cache.limit = int(settings["search_page_cache_mb"]) * 1024 * 1024
        self.cache.wait = int(settings["search_page_wait_s"])
        return self.cache

    def widths(self) -> list[int]:
        return picture_widths(int(self.search.settings()["search_page_sharp_px"]))

    def passage(self, passage_id: str) -> Passage:
        """The passage with this id; 404 when there is none (or no index)."""
        if not passage_id:
            raise HTTPException(404)
        try:
            ix, _stamp = self.search.open()
        except IndexMissing:
            raise HTTPException(404) from None
        try:
            found = ix.passage(passage_id)
        except sqlite3.DatabaseError:
            raise HTTPException(404) from None
        finally:
            ix.close()
        if found is None:
            raise HTTPException(404)
        return found

    def row(self, passage_id: str, to: str) -> record.Row:
        """The passages from this one to the one with the id `to`, later in the same debate; 404
        when they are not that (or there is no index)."""
        try:
            ix, _stamp = self.search.open()
        except IndexMissing:
            raise HTTPException(404) from None
        try:
            return record.row(ix, passage_id, to)
        except (KeyError, sqlite3.DatabaseError):
            raise HTTPException(404) from None
        finally:
            ix.close()

    def answer(self, passage: Passage, q: str, page: str, quick: bool = False, original: str | None = None) -> dict:
        """What the pane shows. `quick`: don't download anything; when the page isn't kept yet,
        answer the text with `pending` naming who the page will be asked of (the pane shows the
        text, then asks again without `quick`). `original`: the text as it was misread, when
        `passage` holds the corrected one: the PDF's own words have the same misreadings, so the
        passage is looked for on the page by them."""
        spans = search_mod.highlights([passage.text], search_mod.highlight_terms(q))[0]
        link = passage.pdf_url if passage.pdf_url.startswith("https://") else None
        out = {"kind": "text", "citation": passage.citation, "pdf_url": link, "text": str(marked(passage.text, spans)),
               "page": None, "pages": None, "image": None, "bands": [], "marks": [], "note": None,
               "starts_before": False, "continues": False, "scanned": bool(passage.scanned), "pending": None,
               "widths": []}
        where = _link(passage)
        if where is None:
            return out
        wanted = _whole(page)
        shown = where.page if wanted is None else wanted
        picture = f"/record/page.png?p={quote(passage.passage_id, safe='')}&page={shown}"
        if where.kind == "leaf":
            if quick and not self._cache().leaf_kept(where.ident, shown):
                return {**out, "pending": FROM["leaf"]}
            try:
                self._cache().leaf_image(where.ident, shown)
            except Exception as exc:  # no network, not a picture, no room to keep it: the text
                log.info("page image for %s not loaded: %s", passage.passage_id, exc)
                return {**out, "note": NO_IMAGE}
            return {**out, "kind": "image", "page": shown, "image": picture, "note": NO_HIGHLIGHT}
        if not can_render():
            return out
        if quick and not self._cache().kept(where.url):
            return {**out, "pending": FROM["pdf"]}
        try:
            pdf = self._cache().get(where.url)
        except Exception as exc:
            log.info("PDF for %s not loaded: %s", passage.passage_id, exc)
            return {**out, "note": NO_IMAGE}
        try:
            pages = page_count(pdf)
            if not 0 <= shown < pages:
                return {**out, "note": NO_IMAGE}
            on_page, placed = page_words(pdf, shown), None
            if original is not None and original != passage.text:
                placed = place(original, search_mod.highlights([original], search_mod.highlight_terms(q))[0], on_page)
            placed = placed or place(passage.text, spans, on_page)
        except Exception as exc:  # not a PDF the renderer can read: don't keep it
            log.info("PDF for %s not read: %s", passage.passage_id, exc)
            self._forget(where.url)
            return {**out, "note": NO_IMAGE}
        out.update(kind="scan", page=shown, pages=pages, image=picture, widths=self.widths())
        if placed is None:
            return {**out, "note": UNPLACED}
        notes = [text for flag, text in ((placed.starts_before, STARTS_BEFORE), (placed.continues, CONTINUES)) if flag]
        return {**out, "bands": [[b.x0, b.y0, b.x1, b.y1] for b in placed.bands],
                "marks": [[b.x0, b.y0, b.x1, b.y1] for b in placed.marks], "note": " ".join(notes) or None,
                "starts_before": placed.starts_before, "continues": placed.continues}

    def _forget(self, url: str) -> None:
        try:
            self.cache.path(url).unlink(missing_ok=True)
        except (OSError, ValueError):
            pass

    def picture(self, passage: Passage, page: str, w: str = "") -> tuple[bytes, str]:
        """The page picture and its type; 404 when this passage has none for that page. `w`: one of
        the widths the pane's answer offered, for a page the site draws; anything else is 404."""
        where, shown = _link(passage), _whole(page)
        if where is None or shown is None:
            raise HTTPException(404)
        drawn = where.kind != "leaf" and can_render()
        if w and not (drawn and _whole(w) in self.widths()):
            raise HTTPException(404)
        try:
            if where.kind == "leaf":
                return self._cache().leaf_image(where.ident, shown), "image/jpeg"
            if not drawn:
                raise HTTPException(404)
            return self._cache().page_png(where.url, shown, width=_whole(w) or PAGE_WIDTH), "image/png"
        except HTTPException:
            raise
        except Exception as exc:
            log.info("page picture for %s not drawn: %s", passage.passage_id, exc)
            raise HTTPException(404) from None


def add_routes(app, *, search: RecordSearch, data_dir: Path, download=None, fetch=None, corrections=None,
               csrf=None) -> PagePane:
    """`corrections` (webapp.corrections.Corrections) and `csrf(request)`, the token its form
    sends: with them, the pane says what was corrected and offers to correct the text."""
    pane = PagePane(search, data_dir, download, fetch)

    @app.get("/record/pane")
    def record_pane(request: Request, p: str = "", to: str = "", q: str = "", page: str = "", quick: str = ""):
        if to and to != p:
            return JSONResponse(joined_pane(request, pane.row(p, to), q, page, quick == "1"))
        passage = pane.passage(p)
        if corrections is None:
            return JSONResponse(pane.answer(passage, q, page, quick == "1"))
        now = corrections.effective(passage)
        out = pane.answer(replace(passage, text=now.text), q, page, quick == "1", now.original)
        out["corrected"] = corrections.label(now)
        out["correct"] = None
        if passage.scanned and corrections.allowed(request):
            out["correct"] = {"text": now.text, "base": fingerprint(now.text), "csrf": csrf(request)}
        return JSONResponse(out)

    def joined_pane(request: Request, found: record.Row, q: str, page: str, quick: bool) -> dict:
        """The pane for passages in a row: their one text and citation, on the first one's page."""
        try:
            if corrections is None:
                return pane.answer(found.joined().as_passage(), q, page, quick)
            now = corrections.store.effective([p for p in (found.before, *found.passages) if p is not None])
            one = found.joined(now)
        except ValueError:      # no one citation covers them
            raise HTTPException(404) from None
        out = pane.answer(one.as_passage(), q, page, quick, found.as_read(now))
        said = dict.fromkeys(filter(None, (corrections.label(now[p.passage_id]) for p in found.passages)))
        out["corrected"] = "; ".join(said) or None
        out["correct"] = None
        if all(p.scanned for p in found.passages) and corrections.allowed(request):
            out["correct"] = {"text": one.text, "base": fingerprint(one.text), "csrf": csrf(request)}
        return out

    @app.get("/record/page.png")
    def record_page(request: Request, p: str = "", page: str = "", w: str = ""):
        data, kind = pane.picture(pane.passage(p), page, w)
        return Response(data, media_type=kind, headers={"Cache-Control": PICTURE_CACHE})

    return pane
