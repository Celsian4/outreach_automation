"""The Congressional Globe (1833-1873) from Internet Archive's public-domain microfilm scans.

Not on govinfo. Internet Archive's collection `pub_united-states-congress-congressional-globe`
holds about 2,500 items: one issue each (about 17 pages) to 1865, whole microfilm reels (300 to
1,300 pages, some named `..._index_N` though they hold debates) after that, and the Appendix.
Each item has Tesseract OCR with word boxes (`_chocr.html.gz`) and printed page numbers read by
Internet Archive (`_page_numbers.json`). Requests go through the govinfo client's `content`
(rate limits, retries, pause); its api key is only ever sent to api.govinfo.gov, so this source
needs no key (`needs_key`).

A unit is one item. Fetching downloads its word boxes, rebuilds each page's reading order
(`crecsearch.columns`: the plain OCR text mixes the columns) and keeps only the rebuilt text,
pages joined by "\\f", with each page's running head and Internet Archive's page number in the
summary.

The printed page of each scanned page (leaf) is agreed by votes: Internet Archive's number and
the numbers in the page's running head each vote for an offset (page - leaf), and a leaf takes
the offset that at least `PAGE_VOTES` leaves within `PAGE_WINDOW` of it agree on (a misread
number, or the year in the head, never gathers enough). Leaves with no agreed page (title
pages, the index's roman pages) are left out and logged, never cited with a guessed page.

Each page's date comes from its running head (`Feb. 25,` and `1852.`), carried forward from
page to page (the year rolls over from December to January); the Congress and session from
`crecsearch.sessions`. A page whose session can't be told is left out and logged. The chamber
is carried forward from `IN SENATE` / `HOUSE OF REPRESENTATIVES` lines and from appendix running
heads (`Senate`, `Ho. of Reps.`); "unknown" until one is seen.

Splitting is the scanned Record's (`ocr.clean`, `ocr.split_debates`, `make_passages`); every
passage is flagged scanned, cited `Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)` (appendix
items `Cong. Globe App., ...`) and linked to its leaf on archive.org. A unit is filed under
its item's year, the year its listing gave it.
"""
from __future__ import annotations

import gzip
import json
import logging
import re
import threading
from datetime import date
from typing import TYPE_CHECKING, Iterator
from urllib.parse import quote, urlencode

from crecsearch import columns, ocr
from crecsearch.model import Debate, Passage, Unit
from crecsearch.passages import make_passages
from crecsearch.sessions import session_label, session_of
from crecsearch.sources import RawUnit, UnitRef, register

if TYPE_CHECKING:
    from crecsearch.config import Config
    from crecsearch.govinfo import GovInfo

log = logging.getLogger(__name__)

NAME = "globe"
COLLECTION = "pub_united-states-congress-congressional-globe"
FIRST_YEAR, LAST_YEAR = 1833, 1873
ARCHIVE = "https://archive.org"
PAGE_WINDOW = 6
PAGE_VOTES = 3
_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]*")
_MONTHS = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6, "jul": 7, "aug": 8,
           "sep": 9, "oct": 10, "nov": 11, "dec": 12}
_DAY = re.compile(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?,?\s+(\d{1,2})\b")
_YEAR = re.compile(r"\b(1[78]\d\d)\b")
_NUMBER = re.compile(r"^\[?(\d{1,4})[.,;:\]]*$")
_SENATE = re.compile(r"^\s*(?:IN\s+(?:THE\s+)?SENATE|SENATE)\s*[.,]?\s*$")
_HOUSE = re.compile(r"^\s*(?:IN\s+THE\s+)?HOUSE\s+OF\s+REPRESENTATIVES\s*[.,]?\s*$")
_HEAD_SENATE = re.compile(r"\bSenate\b|\bSENATE\b")
_HEAD_HOUSE = re.compile(r"\bHo\.\s*of\s*Reps?\b|\bHouse\s+of\s+Rep", re.IGNORECASE)


# ---- page numbers, dates, chambers -----------------------------------------------------------
def head_numbers(head: list[str]) -> list[int]:
    """Numbers of 1 to 4 digits standing alone in running-head lines."""
    out = []
    for line in head:
        for tok in line.split():
            m = _NUMBER.match(tok)
            if m:
                out.append(int(m.group(1)))
    return out


def page_numbers(ia: list[str | None], heads: list[list[str]], *, window: int = PAGE_WINDOW,
                 need: int = PAGE_VOTES) -> list[int | None]:
    """The printed page of each leaf, by offset votes (see the module docstring); None where
    fewer than `need` leaves within `window` agree."""
    n = len(ia)
    votes: list[set[int]] = []
    for i in range(n):
        own = set()
        if ia[i] and ia[i].isdigit():
            own.add(int(ia[i]) - i)
        own.update(x - i for x in head_numbers(heads[i] if i < len(heads) else []))
        votes.append(own)
    out: list[int | None] = []
    for i in range(n):
        counts: dict[int, int] = {}
        for j in range(max(0, i - window), min(n, i + window + 1)):
            for off in votes[j]:
                counts[off] = counts.get(off, 0) + 1
        # an offset agreed by enough leaves; the leaf's own reading first, then the best supported
        good = [(off, k) for off, k in counts.items() if k >= need and i + off > 0]
        if not good:
            out.append(None)
            continue
        off = max(good, key=lambda ok: (ok[0] in votes[i], ok[1]))[0]
        # a leaf with no reading of its own needs readings on both sides (a title page before
        # the first numbered page gets none), or to be one of the last two leaves after them
        before = any(off in votes[j] for j in range(max(0, i - window), i))
        after = any(off in votes[j] for j in range(i + 1, min(n, i + window + 1)))
        last = max((j for j in range(n) if off in votes[j]), default=-1)
        if off in votes[i] or (before and (after or i - last <= 2)):
            out.append(i + off)
        else:
            out.append(None)
    return out


def head_date(lines: list[str], prev: date | None, fallback_year: int | None) -> date | None:
    """The date in a page's running head, if one reads as a day in a session near the last."""
    text = " ".join(lines)
    m = _DAY.search(text)
    if not m:
        return None
    month, day = _MONTHS[m.group(1).lower()[:3]], int(m.group(2))
    years = [int(y) for y in _YEAR.findall(text)]
    if years:
        year = years[0]
    elif prev is not None:
        year = prev.year + (1 if month < prev.month - 6 else 0)
    elif fallback_year is not None:
        year = fallback_year
    else:
        return None
    try:
        d = date(year, month, day)
        if session_of(d) is None:
            return None
    except ValueError:
        return None
    if prev is not None and not (prev.toordinal() - 3 <= d.toordinal() <= prev.toordinal() + 300):
        return None
    return d


def chamber_mark(line: str) -> str | None:
    if _SENATE.match(line):
        return "senate"
    if _HOUSE.match(line):
        return "house"
    return None


def head_chamber(head: list[str]) -> str | None:
    text = " ".join(head)
    if _HEAD_HOUSE.search(text):
        return "house"
    if _HEAD_SENATE.search(text):
        return "senate"
    return None


# ---- source ----------------------------------------------------------------------------------
def _item_date(item: dict) -> date | None:
    value = str(item.get("date") or "")
    m = re.match(r"(\d{4})(?:-(\d\d)-(\d\d))?", value)
    if not m:
        y = item.get("year")
        return date(int(y), 1, 1) if str(y or "").isdigit() else None
    if m.group(2):
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            pass
    return date(int(m.group(1)), 1, 1)


def _body(data: bytes) -> str:
    """chOCR text, whether the server sent the .gz file as is or decoded it."""
    if data[:2] == b"\x1f\x8b":
        data = gzip.decompress(data)
    return data.decode("utf-8", errors="replace")


class GlobeSource:
    needs_key = False
    chambers = ("senate", "house")

    def __init__(self, name: str = NAME, collection: str = COLLECTION):
        self.name = name
        self.collection = collection
        self.years = (FIRST_YEAR, LAST_YEAR)
        self.edition = "bound"
        self._items: list[dict] | None = None
        self._lock = threading.Lock()

    # -- listing ---------------------------------------------------------------------------
    def items(self, client: "GovInfo") -> list[dict]:
        """The collection's items (identifier, date, year, title, imagecount), read once."""
        with self._lock:
            if self._items is None:
                q = urlencode({"q": f"collection:{self.collection}",
                               "fl[]": ["identifier", "date", "year", "title", "imagecount", "volume"],
                               "rows": 20000, "output": "json"}, doseq=True)
                data = json.loads(client.content(f"{ARCHIVE}/advancedsearch.php?{q}"))
                docs = data.get("response", {}).get("docs") or []
                self._items = [d for d in docs if _ID.fullmatch(str(d.get("identifier", "")))]
            return self._items

    def list_units(self, client: "GovInfo", start: date, end: date) -> Iterator[UnitRef]:
        found = []
        for item in self.items(client):
            d = _item_date(item)
            if d is not None and start <= d <= end:
                found.append((d, item["identifier"]))
        for _, ident in sorted(found):
            yield UnitRef(self.name, ident, ident)

    def probe(self, client: "GovInfo", ref: UnitRef) -> None:
        client.content_head(f"{ARCHIVE}/metadata/{quote(ref.package_id)}/metadata")

    # -- fetching --------------------------------------------------------------------------
    def fetch(self, client: "GovInfo", ref: UnitRef) -> RawUnit:
        ident = ref.package_id
        if not _ID.fullmatch(ident):
            raise ValueError(f"not an archive.org identifier: {ident!r}")
        meta = json.loads(client.content(f"{ARCHIVE}/metadata/{quote(ident)}"))
        names = {f.get("name") for f in meta.get("files") or []}
        ocr_name = next((n for n in (f"{ident}_chocr.html.gz", f"{ident}_hocr.html") if n in names), None)
        if ocr_name is None:
            raise ValueError(f"{ident}: no word-box OCR file")
        pages = columns.parse_hocr(_body(client.content(f"{ARCHIVE}/download/{quote(ident)}/{quote(ocr_name)}")))
        ia: dict[int, str] = {}
        if f"{ident}_page_numbers.json" in names:
            pn = json.loads(client.content(f"{ARCHIVE}/download/{quote(ident)}/{quote(ident)}_page_numbers.json"))
            for p in pn.get("pages") or []:
                if isinstance(p.get("leafNum"), int):
                    ia[p["leafNum"]] = str(p.get("pageNumber") or "")
        texts, info = [], []
        for leaf, page in enumerate(pages):
            rebuilt = columns.rebuild(page)
            texts.append(rebuilt.text)
            info.append({"leaf": leaf, "ia": ia.get(leaf, ""), "head": list(rebuilt.head),
                         "columns": rebuilt.columns, "words": rebuilt.words,
                         "dropped": rebuilt.dropped})
        md = meta.get("metadata") or {}
        summary = {"identifier": ident, "title": str(md.get("title") or ident),
                   "date": str(md.get("date") or ""), "year": str(md.get("year") or ""),
                   "volume": str(md.get("volume") or ""), "pages": info}
        return RawUnit(ref, summary, "\f".join(texts).encode("utf-8"))

    # -- reading ---------------------------------------------------------------------------
    @staticmethod
    def appendix(summary: dict) -> bool:
        return "appendix" in summary["identifier"].lower() or "appendix" in summary["title"].lower()

    def _pages(self, raw: RawUnit) -> list[dict]:
        """Per leaf: printed page, date, starting chamber, text; only leaves with a page and a
        session (the others are logged)."""
        info = raw.summary["pages"]
        texts = raw.html.decode("utf-8").split("\f")
        if len(texts) != len(info):
            raise ValueError(f"{raw.ref.granule_id}: {len(texts)} pages of text for {len(info)}")
        numbers = page_numbers([p["ia"] for p in info], [p["head"] for p in info])
        item_day = _item_date(raw.summary)
        fallback_year = item_day.year if item_day else None
        out, day, chamber, skipped = [], None, None, []
        for p, number, text in zip(info, numbers, texts):
            lines = p["head"] + text.split("\n")[:3]
            day = head_date(lines, day, fallback_year) or day
            chamber = head_chamber(p["head"]) or chamber
            if number is None or day is None or session_of(day) is None:
                if text.strip():
                    skipped.append(p["leaf"])
                continue
            out.append({"leaf": p["leaf"], "page": number, "date": day, "chamber": chamber,
                        "text": text})
        if skipped:
            log.warning("%s: %d leaves left out (no agreed page number or session): %s",
                        raw.ref.granule_id, len(skipped), _ranges(skipped))
        return out

    def parse(self, raw: RawUnit) -> Unit:
        s = raw.summary
        pages = self._pages(raw)
        if not pages:
            raise ValueError(f"{raw.ref.granule_id}: no page with a page number and a session")
        first = pages[0]
        congress, session = session_of(first["date"])
        listed = _item_date(s)
        ident = s["identifier"]
        vol = re.match(r"\d+", s.get("volume") or "")
        return Unit(source=self.name, unit_id=ident, package_id=ident, date=first["date"],
                    congress=congress, session=session, chamber=first["chamber"] or "unknown",
                    edition="bound", volume=int(vol.group()) if vol else 0,
                    title=s["title"], pdf_url=f"{ARCHIVE}/details/{ident}",
                    details_url=f"{ARCHIVE}/details/{ident}", scanned=True,
                    pages=(str(pages[0]["page"]), str(pages[-1]["page"])),
                    volume_year=listed.year if listed and listed.year != first["date"].year else None)

    def split(self, unit: Unit, raw: RawUnit, cfg: "Config") -> list[tuple[Debate, list[Passage]]]:
        if unit.unit_id != raw.ref.granule_id:
            raise ValueError(f"unit {unit.unit_id!r} does not match {raw.ref.granule_id!r}")
        pages = self._pages(raw)
        if not pages:
            return []
        sections = {x.strip() for x in cfg.get("sections").split(",")}
        # pages are labelled by leaf while cleaning and splitting: a reel can hold two sessions,
        # each numbered from 1, so printed numbers repeat
        by_leaf = {str(p["leaf"]): p for p in pages}
        app = self.appendix(raw.summary)
        paras = ocr.clean("\f".join(_drop_number_lines(p["text"], p["page"]) for p in pages),
                          [str(p["leaf"]) for p in pages])
        # the chamber in force: the page's head, then IN SENATE / HOUSE OF REPRESENTATIVES lines
        # (split_debates keeps the text's order, so it is carried from debate to debate)
        chamber = None
        out = []
        for heading, group in ocr.split_debates(paras):
            if not group:
                continue
            first = by_leaf.get(group[0].page or "")
            if first is None:
                continue
            ch = chamber_mark(" ".join(group[0].text.split())) or chamber or first["chamber"]
            for para in group:
                chamber = chamber_mark(" ".join(para.text.split())) or chamber
            chamber = chamber or ch
            ch = ch or "unknown"
            if ch in ("senate", "house") and ch not in sections:
                continue
            ordinal = len(out)
            debate = Debate(source=unit.source, debate_id=f"{unit.unit_id}-d{ordinal}",
                            unit_id=unit.unit_id,
                            heading=heading or f"{unit.title} (page {first['page']})",
                            date=first["date"], chamber=ch, ordinal=ordinal)
            passages = []
            for i, (text, l0, l1) in enumerate(make_passages(group, cfg)):
                start, end = by_leaf[l0], by_leaf[l1]
                p0, p1 = str(start["page"]), str(end["page"])
                if session_of(end["date"]) != session_of(start["date"]) or int(p1) < int(p0):
                    p1 = p0  # a passage running into the next session cites its first page only
                passages.append(Passage(
                    source=unit.source, passage_id=f"{debate.debate_id}-p{i}",
                    debate_id=debate.debate_id, ordinal=i, text=text, page_start=p0, page_end=p1,
                    citation=cite(start["date"], p0, p1, appendix=app),
                    pdf_url=f"{ARCHIVE}/details/{unit.unit_id}/page/n{start['leaf']}/mode/1up",
                    scanned=True))
            if passages:
                out.append((debate, passages))
        return out


def _drop_number_lines(text: str, page: int) -> str:
    """The page's text without a line that is only its printed page number (in its first or
    last three lines: a page number the running-head strip missed)."""
    lines = text.split("\n")
    edge = set(range(min(3, len(lines)))) | set(range(max(0, len(lines) - 3), len(lines)))
    return "\n".join(x for k, x in enumerate(lines)
                     if not (k in edge and x.strip(" .,[]") == str(page)))


def cite(day: date, first: str, last: str, *, appendix: bool = False) -> str:
    """`Cong. Globe, 39th Cong., 1st Sess. 2544-2545 (1866)`; appendix: `Cong. Globe App., ...`"""
    found = session_of(day)
    if found is None:
        raise ValueError(f"no session on {day}")
    pages = first if first == last else f"{first}-{last}"
    return f"Cong. Globe{' App.' if appendix else ''}, {session_label(*found)} {pages} ({day.year})"


def _ranges(leaves: list[int]) -> str:
    out, start, prev = [], None, None
    for x in leaves:
        if start is None:
            start = prev = x
        elif x == prev + 1:
            prev = x
        else:
            out.append(f"{start}" if start == prev else f"{start}-{prev}")
            start = prev = x
    if start is not None:
        out.append(f"{start}" if start == prev else f"{start}-{prev}")
    return ", ".join(out)


register(GlobeSource())
