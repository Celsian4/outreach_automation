"""CRECB-scanned: the bound Record from SCANNED_FROM (1873) to DIGITAL_BOUND_FROM - 1 (1999).

govinfo holds these volumes as scans: packages `GPO-CRECB-<year>-pt<N>-v<vol>` up to 1940
and `GPO-CRECB-<year>-pt<N>` (no volume in the id) from 1941 on (collection CRECB on
`/published`, dated by the part's last day) with, per sitting day, a day-level
granule `<package>-<n>` ("March 4, 1873") and one granule per chamber `<package>-<n>-<m>`
("Senate: March 4, 1873"). Their only text is the PDF's OCR layer (Ruling F): each unit is
one chamber granule, fetched as its summary and its own PDF (`pdfLink`; never `zipLink`, the
whole volume), whose text (`pdftext.pdf_text`, pages joined by "\\f") is kept as the raw body.
A day-level granule duplicates its chamber granules, so it is a unit only on a day that has
none.

Parsing reads the date from the granule title, the chamber from the summary's
`CRECBgranuleClass` field, else the title's prefix, else the chamber of the opening found in
the text; the volume from the package (summary field, else the summary title's `Volume N`, and the id
when it has one; they must agree; a unit with no volume anywhere fails), congress and
session from the package summary (else from the date). The printed page of each PDF page
comes from the running headers (`ocr.page_map`, re-anchored at a plate or a skipped page); a
unit whose page numbers can't be read, or whose clear headers disagree in a way that doesn't
say which page is which, is refused rather than cited with a guessed page. Text shared with the neighbouring units on
the first and last PDF pages is trimmed (`ocr.trim`, once, with the chamber govinfo gives, so
parse and split agree), then split into debates at headings (`ocr.split_debates`) and
passages; every passage is flagged scanned and links to the PDF page it starts on. A
day-level granule holding several chambers gives debates of each chamber (the unit's chamber
is the first). Trim cuts, missing openings, undecided trims and page re-anchors are logged at
parse. The outage probe (`probe`) asks for the summary and the first bytes of the PDF.
"""
from __future__ import annotations

import logging
import re
import threading
from collections import OrderedDict
from dataclasses import dataclass
from datetime import date
from typing import TYPE_CHECKING, Callable, Iterator

from crecsearch import ocr
from crecsearch.citations import cite
from crecsearch.model import Debate, Passage, Unit
from crecsearch.passages import Para, clean_text, make_passages
from crecsearch.pdftext import pdf_text as _pdf_text
from crecsearch.sources import DIGITAL_BOUND_FROM, SCANNED_FROM, RawUnit, UnitRef, register
from crecsearch.sources.govinfo_articles import (PACKAGE_KEY, PUBLIC, ArticleSource, congress_of,
                                                 session_of)

if TYPE_CHECKING:
    from crecsearch.config import Config
    from crecsearch.govinfo import GovInfo

log = logging.getLogger(__name__)

COLLECTION = "CRECB"
PACKAGE_CACHE = 16
# `GPO-CRECB-1935-pt4-v79` (to 1940) and `GPO-CRECB-1945-pt8` (from 1941: no volume)
_PACKAGE = re.compile(r"^GPO-CRECB-(\d{4})-pt[0-9A-Za-z]+(?:-v(\d+))?$")
_DIGITAL = re.compile(r"^CRECB-\d{4}-")  # born-digital parts (`CRECB-2005-pt3`): CRECB-digital's
_TITLE_VOLUME = re.compile(r"\bVolume\s+(\d+)\b", re.IGNORECASE)
_SAFE_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]*")
_MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august",
           "september", "october", "november", "december")
_DATE = re.compile(r"\b(" + "|".join(_MONTHS) + r")\s+(\d{1,2}),\s*(\d{4})\b", re.IGNORECASE)
_CLASSES = {"SENATE": "senate", "HOUSE": "house", "EXTENSIONS": "extensions",
            "DAILYDIGEST": "digest"}
_PREFIXES = {"senate": "senate", "house of representatives": "house", "house": "house",
             "extensions of remarks": "extensions", "daily digest": "digest"}


def title_date(title: str) -> date | None:
    """The first `Month D, YYYY` in a title, None if none (or not a real day)."""
    m = _DATE.search(title or "")
    if not m:
        return None
    try:
        return date(int(m.group(3)), _MONTHS.index(m.group(1).lower()) + 1, int(m.group(2)))
    except ValueError:
        return None


def title_range(title: str) -> tuple[date, date] | None:
    """(first, last) day of a part from its title, `Volume 1, Part 1 (March 4, 1873 to March
    26, 1873)`; None unless two dates are found."""
    days = []
    for m in _DATE.finditer(title or ""):
        try:
            days.append(date(int(m.group(3)), _MONTHS.index(m.group(1).lower()) + 1, int(m.group(2))))
        except ValueError:
            return None
    return (min(days), max(days)) if len(days) >= 2 else None


def congress_for(day: date) -> int:
    """The Congress sitting on `day`: before 1935 Congresses began on March 4 of odd years
    (the 73rd, 1933, was the last), from then on January 3 (`congress_of`)."""
    if day >= date(1935, 1, 3):
        return congress_of(day)
    year = day.year - (1 if (day.month, day.day) < (3, 4) else 0)
    return (year - 1789) // 2 + 1


def _int(value) -> int | None:
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


def _day_parts(package_id: str, granule_id: str) -> tuple[str, str | None] | None:
    """(day number, chamber number or None) of `<package>-<n>[-<m>]`; None for other granules."""
    if not granule_id.startswith(package_id + "-"):
        return None
    m = re.fullmatch(r"(\d+)(?:-(\d+))?", granule_id[len(package_id) + 1:])
    return (m.group(1), m.group(2)) if m else None


def _granule_class(summary: dict) -> str | None:
    """The `CRECBgranuleClass` field (`fields` is one {name, value} or a list of them)."""
    fields = summary.get("fields")
    for f in fields if isinstance(fields, list) else [fields]:
        if isinstance(f, dict) and f.get("name") == "CRECBgranuleClass":
            return str(f.get("value") or "").upper() or None
    return None


@dataclass(frozen=True)
class _Own:
    """A unit's own text as read: the raw text, (chamber, paragraphs) per chamber section, the
    trim, the printed page of each PDF page (all None: refused), why the pages were refused
    (None: usable), the re-anchors made, and the PDF's page count."""
    text: str
    sections: list[tuple[str | None, list[Para]]]
    cut: ocr.Trim
    numbers: list[str | None]
    refused: str | None
    page_notes: tuple[str, ...]
    n_pages: int


class ScannedSource:
    """Bound Record volumes held as scans, one chamber granule per unit."""

    name = "CRECB-scanned"
    edition = "bound"
    years = (SCANNED_FROM, DIGITAL_BOUND_FROM - 1)
    # how the source describes itself to people searching (crecsearch.groups.source_info)
    label = "Congressional Record (bound volumes)"
    about = "The official record of what was said in Congress, as printed in the permanent bound volumes."
    text_from = "Text read from GovInfo's scans of the printed pages, so some words are misread."
    cite = "1 Cong. Rec. 5 (1873)"

    def __init__(self, *, today: Callable[[], date] = date.today):
        self.today = today
        self._packages: OrderedDict[str, dict] = OrderedDict()
        self._lock = threading.Lock()

    def __getstate__(self) -> dict:
        # (to a worker preparing units, crecsearch.prepare: no lock or package cache travels)
        return {"today": self.today}

    def __setstate__(self, state: dict) -> None:
        self.__init__(today=state["today"])

    # ---- listing and fetching (network, through GovInfo) ----------------------------------
    def _dated(self, client: "GovInfo", first: date,
               last: date) -> Iterator[tuple[str, list[tuple[str, date]]]]:
        """(package, [(granule, day)]) for each scanned part with sitting days in first..last:
        its dated granules in that range, a day-level granule only on a day with no chamber
        granule. Parts are asked of `/published` from a year before `first` to a year after
        `last` (a part is dated by its last day, and a session can span the new year); one
        whose title gives its days outside the range is not opened."""
        lo = date(first.year - 1, 1, 1)
        hi = min(date(last.year + 1, 12, 31), self.today())
        seen: set[str] = set()
        for entry in client.published(COLLECTION, lo, hi):
            package_id = str(entry.get("packageId") or "")
            if package_id in seen:
                continue
            seen.add(package_id)
            if not _PACKAGE.match(package_id):
                if _DIGITAL.match(package_id):  # born-digital parts are CRECB-digital's
                    log.debug("%s: a born-digital part, not scanned; skipped", package_id)
                else:  # never skipped silently: an id scheme this source doesn't know
                    log.warning("%s: package id not recognised as a scanned part "
                                "(GPO-CRECB-<year>-pt<N>[-v<volume>]); its units are not listed",
                                package_id)
                continue
            span = title_range(str(entry.get("title") or ""))
            if span is not None and (span[1] < first or span[0] > last):
                continue
            days: dict[str, list[tuple[str, date, bool]]] = {}
            for g in client.granules(package_id):
                granule_id = str(g.get("granuleId") or "")
                parts = _day_parts(package_id, granule_id)
                day = title_date(str(g.get("title") or ""))
                if parts is None or day is None or not first <= day <= last:
                    continue  # front matter, the index, other days
                days.setdefault(parts[0], []).append((granule_id, day, parts[1] is not None))
            out = []
            for granules in days.values():
                chambers = [(gid, d) for gid, d, chamber in granules if chamber]
                out += chambers or [(gid, d) for gid, d, _ in granules]
            if out:
                yield package_id, out

    def list_units(self, client: "GovInfo", start: date, end: date) -> Iterator[UnitRef]:
        for package_id, granules in self._dated(client, start, end):
            for granule_id, _ in granules:
                yield UnitRef(self.name, package_id, granule_id)

    def issue_parts(self, client: "GovInfo", year: int) -> dict[date, set[str]]:
        """{day of calendar `year`: the parts printing it}, the package ids `list_units` gives."""
        days: dict[date, set[str]] = {}
        last = min(date(year, 12, 31), self.today())
        for package_id, granules in self._dated(client, date(year, 1, 1), last):
            for _, day in granules:
                days.setdefault(day, set()).add(package_id)
        return days

    reads_pdfs = True  # fetch takes `pdf_text=` (the indexer's process pool), see indexer

    def fetch(self, client: "GovInfo", ref: UnitRef, *,
              pdf_text: Callable[[bytes], str] | None = None) -> RawUnit:
        """The unit's summary and its PDF's text layer, read by `pdf_text` (default: here, by
        `pdftext.pdf_text`; the indexer passes its PDF process pool's)."""
        summary = client.summary(ref.package_id, ref.granule_id)
        link = (summary.get("download") or {}).get("pdfLink")
        if not link:  # never the zipLink: that is the whole volume (280 MB for 1873)
            keys = ", ".join(sorted(summary.get("download") or {})) or "nothing"
            raise ValueError(f"{ref.granule_id}: no pdfLink in its summary (download has {keys})")
        text = (pdf_text or _pdf_text)(client.content(link))
        return RawUnit(ref, {**summary, PACKAGE_KEY: self._package(client, ref.package_id)},
                       text.encode("utf-8"))

    def probe(self, client: "GovInfo", ref: UnitRef) -> bytes:
        """A cheap request about a fetched unit, for the indexer's outage probe: its summary
        plus the first bytes of its PDF (a Range request down the same content path as
        `fetch`, never the whole PDF again: 18-28 MB for 1935)."""
        link = (client.summary(ref.package_id, ref.granule_id).get("download") or {}).get("pdfLink")
        if not link:
            raise ValueError(f"{ref.granule_id}: no pdfLink in its summary")
        return client.content_head(link)

    def _package(self, client: "GovInfo", package_id: str) -> dict:
        with self._lock:
            if package_id in self._packages:
                self._packages.move_to_end(package_id)
                return dict(self._packages[package_id])
        s = client.summary(package_id)
        fields = {k: str(s[k]) for k in ("volume", "congress", "session") if s.get(k) not in (None, "")}
        for f in s.get("fields") or []:
            if isinstance(f, dict) and f.get("name") == "volume" and f.get("value") not in (None, ""):
                fields.setdefault("volume", str(f["value"]))
        if "volume" not in fields:  # "Volume 91, Part 8 (October 1, 1945 to ...)"
            m = _TITLE_VOLUME.search(str(s.get("title") or ""))
            if m:
                fields["volume"] = m.group(1)
        with self._lock:  # (fetched from several download workers at once)
            self._packages[package_id] = fields
            while len(self._packages) > PACKAGE_CACHE:
                self._packages.popitem(last=False)
        return dict(fields)

    # ---- parsing and splitting (no network) -----------------------------------------------
    @staticmethod
    def _title_and_chamber(s: dict) -> tuple[str, str | None]:
        """The unit's title and its chamber as govinfo gives it (`CRECBgranuleClass`, else the
        title's prefix); None for a day-level granule, whose chambers come from its text."""
        title = " ".join(clean_text(str(s.get("title") or "")).split())
        chamber = _CLASSES.get(_granule_class(s) or "")
        if chamber is None and ":" in title:
            chamber = _PREFIXES.get(title.split(":", 1)[0].strip().lower())
        return title, chamber

    def _read(self, raw: RawUnit, chamber: str | None, day: date) -> _Own:
        """The unit's own text, trimmed once with the chamber govinfo gives (parse and split
        both read it so, so `unit.pages` and the passages agree), in chamber sections."""
        text = raw.html.decode("utf-8", errors="replace")  # (ocr strips controls, keeping \f)
        pages = ocr.page_map(text, day.year)
        numbers = pages.numbers
        cut = ocr.trim(text, chamber, day)
        words = ocr.vocabulary(cut.text, numbers)
        sections = [(ch or chamber, ocr.clean(seg, numbers, words=words)) for ch, seg in cut.segments]
        return _Own(text, sections, cut, numbers, pages.reason, pages.notes, text.count("\f") + 1)

    def _log(self, granule_id: str, chamber: str | None, day: date, own: _Own) -> None:
        cut, n = own.cut, own.n_pages
        if not cut.start_found:
            log.warning("%s: its opening (%s, %s) was not found; all its text is kept",
                        granule_id, chamber or "any chamber", day)
        if cut.end_page is None:
            log.info("%s: no next unit's opening found on its last pages; all its text to the "
                     "end is kept", granule_id)
        elif cut.end_page < n - 1:
            log.warning("%s: the next unit's opening found on PDF page %d of %d; %d lines cut, "
                        "more than its last page's tail", granule_id, cut.end_page + 1, n,
                        cut.end_lines)
        else:
            log.info("%s: the next unit's opening found on PDF page %d; %d lines cut", granule_id,
                     cut.end_page + 1, cut.end_lines)
        for note in cut.notes:
            log.warning("%s: %s", granule_id, note)
        for note in own.page_notes:
            log.warning("%s: %s", granule_id, note)

    def parse(self, raw: RawUnit) -> Unit:
        ref, s = raw.ref, raw.summary
        granule_id, package_id = ref.granule_id, ref.package_id
        for value in (granule_id, package_id):
            if not _SAFE_ID.fullmatch(value or ""):
                raise ValueError(f"not a usable govinfo id: {value!r}")
        if s.get("granuleId") not in (None, granule_id):
            raise ValueError(f"summary is for granule {s.get('granuleId')!r}, not {granule_id!r}")
        if s.get("packageId") not in (None, package_id):
            raise ValueError(f"summary is for package {s.get('packageId')!r}, not {package_id!r}")
        title, given = self._title_and_chamber(s)
        day = title_date(title)
        if day is None:
            raise ValueError(f"{granule_id}: no date in its title {title!r}")
        package = s.get(PACKAGE_KEY) or {}
        m = _PACKAGE.match(package_id)
        id_volume = int(m.group(2)) if m and m.group(2) else None  # none from 1941 on
        volume = _int(package.get("volume"))
        if volume is not None and id_volume is not None and volume != id_volume:
            raise ValueError(f"{granule_id}: volume {volume} in the package summary, "
                             f"{id_volume} in its id")
        volume = volume or id_volume
        if volume is None:
            raise ValueError(f"{granule_id}: no volume in the package summary or its id; "
                             f"not indexed rather than cited with a wrong volume")
        own = self._read(raw, given, day)
        chamber = given or own.cut.chamber
        if chamber is None:
            raise ValueError(f"{granule_id}: chamber unknown (no CRECBgranuleClass, title prefix "
                             f"or opening for {day} in the text)")
        if own.refused is not None:
            raise ValueError(f"{granule_id}: {own.refused}; not indexed rather than cited with a "
                             f"page that may be wrong")
        self._log(granule_id, given, day, own)
        paras = [p for _, ps in own.sections for p in ps]
        pages = (paras[0].page, paras[-1].page_end) if paras else None
        session = _int(package.get("session"))  # 0: a special session
        return Unit(  # unit_id is the ref's granule id (the summary's was checked above)
            source=self.name, unit_id=granule_id, package_id=package_id, date=day,
            congress=_int(package.get("congress")) or congress_for(day),
            session=session if session is not None else session_of(day),
            chamber=chamber, edition=self.edition, volume=volume, title=title or "Untitled",
            pdf_url=f"{PUBLIC}/content/pkg/{package_id}/pdf/{granule_id}.pdf",
            details_url=ArticleSource._details(s, package_id, granule_id), scanned=True,
            pages=pages)

    def split(self, unit: Unit, raw: RawUnit, cfg: "Config") -> list[tuple[Debate, list[Passage]]]:
        """Debates at headings (page-sized where there are none), cut into passages, each with
        the chamber of its section of the unit; none for a section turned off."""
        if unit.unit_id != raw.ref.granule_id or "/" in unit.unit_id:
            raise ValueError(f"unit {unit.unit_id!r} does not match granule {raw.ref.granule_id!r}")
        sections = {x.strip() for x in cfg.get("sections").split(",")}
        _, given = self._title_and_chamber(raw.summary)
        own = self._read(raw, given, unit.date)
        if own.refused is not None:
            raise ValueError(f"{unit.unit_id}: {own.refused}")
        out = []
        for chamber, paras in own.sections:
            chamber = chamber or unit.chamber
            if chamber not in sections:
                continue
            for heading, group in ocr.split_debates(paras):
                if not group:
                    continue
                ordinal = len(out)
                debate = Debate(source=unit.source, debate_id=f"{unit.unit_id}-d{ordinal}",
                                unit_id=unit.unit_id,
                                heading=heading or f"{unit.title} (page {group[0].page})",
                                date=unit.date, chamber=chamber, ordinal=ordinal)
                passages = [
                    Passage(source=unit.source, passage_id=f"{debate.debate_id}-p{i}",
                            debate_id=debate.debate_id, ordinal=i, text=text, page_start=first,
                            page_end=last, citation=cite(unit, first, last),
                            pdf_url=self._pdf_link(unit, first, own.numbers),
                            scanned=True)
                    for i, (text, first, last) in enumerate(make_passages(group, cfg))]
                if passages:
                    out.append((debate, passages))
        return out

    @staticmethod
    def _pdf_link(unit: Unit, page: str, numbers: list[str | None]) -> str:
        """The granule PDF, at the (first) PDF page holding printed page `page` when it has
        several."""
        if len(numbers) < 2 or page not in numbers:
            return unit.pdf_url
        return f"{unit.pdf_url}#page={numbers.index(page) + 1}"


CRECB_SCANNED = ScannedSource()
register(CRECB_SCANNED)
