"""Article-level sources: CREC (daily edition) and CRECB-digital (bound edition, born digital).

One govinfo granule is one unit and one debate, headed by the granule title. Units are listed
per package from `/published` and the package's granule list (front matter and whole-day
`ISSUE` granules, which have no page in their id, are not articles and are skipped). Daily
issues are listed by issue date; bound parts by the volume year in their id, from `/published`
up to today (a volume's last part is dated in the next year, and parts appear years later).
`issue_parts` tells the days a year each edition holds and the packages printing them, so the
indexer can prefer the bound edition (daily: the issues; bound: the parts' ISSUE granules). A unit is
fetched as its granule summary, its htm body, and the package's volume, congress and session
(stored in the summary under `_package`; the package summary is read once per package).

Metadata falls back when a field is missing: volume from the body's header or <title>;
congress and session from the date; chamber from the header or the id's page prefix; the page
range from the summary, else the header's `[Pages ...]`, else the page in the granule id;
title "Untitled". A bound unit's year (its citation year) is the volume's, from the package id
and the header, which must agree. Citations come only from this metadata and the body's page
markers.
"""
from __future__ import annotations

import re
import threading
from collections import OrderedDict
from datetime import date
from typing import TYPE_CHECKING, Callable, Iterable, Iterator

from crecsearch.citations import cite
from crecsearch.model import Debate, Passage, Unit
from crecsearch.passages import (Para, clean_text, html_to_paragraphs, make_passages,
                                 parse_page_range, read_header)
from crecsearch.sources import DAILY_FROM, DIGITAL_BOUND_FROM, RawUnit, UnitRef, register

if TYPE_CHECKING:
    from crecsearch.config import Config
    from crecsearch.govinfo import GovInfo

PUBLIC = "https://www.govinfo.gov"
PACKAGE_KEY = "_package"
PACKAGE_FIELDS = ("volume", "congress", "session")
PACKAGE_CACHE = 16
CLASSES = {"SENATE": "senate", "HOUSE": "house", "EXTENSIONS": "extensions", "DAILYDIGEST": "digest"}
_PREFIX_CHAMBER = {"S": "senate", "H": "house", "E": "extensions", "D": "digest"}
_PAGE_IN_ID = re.compile(r"-Pg([A-Z]?\d+)(?:-\d+)?$")
_DATE_IN_ID = re.compile(r"-(\d{4}-\d{2}-\d{2})(?=-|$)")
_YEAR_IN_PACKAGE = re.compile(r"[A-Z]+-(\d{4})-")  # `CRECB-2005-pt3`
_SAFE_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]*")


def _int(value) -> int | None:
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


def _day(value) -> date | None:
    try:
        return date.fromisoformat(str(value)[:10])
    except (TypeError, ValueError):
        return None


def congress_of(day: date) -> int:
    """The Congress sitting on `day` (Congresses begin on January 3 of odd years, 1935 on)."""
    year = day.year - 1 if day.year % 2 and (day.month, day.day) < (1, 3) else day.year
    return (year - 1789) // 2 + 1


def session_of(day: date) -> int:
    """1 in a Congress's first year, 2 in its second (special sessions aren't told apart)."""
    return 1 if day.year % 2 and (day.month, day.day) >= (1, 3) else 2


def page_in_id(granule_id: str) -> str | None:
    """`S6512` from `CREC-2025-09-10-pt1-PgS6512-3`, `2899` from `CRECB-2005-pt3-Pg2899-7`."""
    m = _PAGE_IN_ID.search(granule_id)
    return m.group(1) if m else None


class ArticleSource:
    """A govinfo collection whose granules are articles with htm text."""

    def __init__(self, name: str, collection: str, edition: str, years: tuple[int, int | None],
                 *, today: Callable[[], date] = date.today):
        self.name, self.collection, self.edition, self.years = name, collection, edition, years
        self.today = today
        self._packages: OrderedDict[str, dict] = OrderedDict()
        self._lock = threading.Lock()  # the cache is used by several download workers at once

    # ---- listing and fetching (network, through GovInfo) ----------------------------------
    def _package_ids(self, client: "GovInfo", start: date, end: date,
                     volume_years: Iterable[int] | None = None) -> Iterator[str]:
        """The collection's packages for start..end. Daily: issued in the range. Bound: the parts
        of `volume_years` (default start..end's years) by the year in their id, wherever their
        dateIssued falls from `start` to today: a volume's last part is dated in the next year
        (it ends with the session's last days) and a part may be published years later."""
        bound = self.edition == "bound"
        years = set(volume_years if volume_years is not None else range(start.year, end.year + 1))
        seen: set[str] = set()
        for entry in client.published(self.collection, start, max(end, self.today()) if bound else end):
            package_id = str(entry.get("packageId") or "")
            if not package_id.startswith(self.collection + "-") or package_id in seen:
                continue  # another collection's id scheme (e.g. scanned GPO-CRECB-... volumes)
            seen.add(package_id)
            if bound:
                m = _YEAR_IN_PACKAGE.match(package_id)
                if m:
                    if int(m.group(1)) not in years:
                        continue
                else:  # no year in the id: by its date, as the daily edition
                    day = _day(entry.get("dateIssued")) if entry.get("dateIssued") else None
                    if day is None or not start <= day <= end:
                        continue
            yield package_id

    def list_units(self, client: "GovInfo", start: date, end: date) -> Iterator[UnitRef]:
        for package_id in self._package_ids(client, start, end):
            for g in client.granules(package_id):
                granule_id = str(g.get("granuleId") or "")
                if g.get("granuleClass") == "ISSUE" or page_in_id(granule_id) is None:
                    continue
                yield UnitRef(self.name, package_id, granule_id)

    def issue_days(self, client: "GovInfo", year: int) -> set[date]:
        """The days of calendar `year` this edition has published (the keys of `issue_parts`)."""
        return set(self.issue_parts(client, year))

    def issue_parts(self, client: "GovInfo", year: int) -> dict[date, set[str]]:
        """{day of calendar `year`: the packages printing it}. Daily: its issues (one package a
        day). Bound: the parts whose ISSUE granules (one per day per part) name the day, from
        volumes year-1 (whose last part holds the first days of `year`) and `year`."""
        first, last = date(year, 1, 1), min(date(year, 12, 31), self.today())  # never the future
        days: dict[date, set[str]] = {}
        if self.edition == "daily":
            for package_id in self._package_ids(client, first, last):
                m = _DATE_IN_ID.search(package_id)
                day = _day(m.group(1)) if m else None
                if day is not None and day.year == year:
                    days.setdefault(day, set()).add(package_id)
            return days
        for package_id in self._package_ids(client, first, last, (year - 1, year)):
            for g in client.granules(package_id):
                if g.get("granuleClass") != "ISSUE":
                    continue
                m = _DATE_IN_ID.search(str(g.get("granuleId") or ""))
                day = _day(m.group(1) if m else g.get("dateIssued"))
                if day is not None and day.year == year:
                    days.setdefault(day, set()).add(package_id)
        return days

    def fetch(self, client: "GovInfo", ref: UnitRef) -> RawUnit:
        summary = client.summary(ref.package_id, ref.granule_id)
        links = summary.get("download") or {}
        link = links.get("htmLink") or links.get("txtLink")
        if not link:
            raise ValueError(f"{ref.granule_id}: no text link in its summary "
                             f"(download has {', '.join(sorted(links)) or 'nothing'})")
        html = client.content(link)
        return RawUnit(ref, {**summary, PACKAGE_KEY: self._package(client, ref.package_id)}, html)

    def _package(self, client: "GovInfo", package_id: str) -> dict:
        with self._lock:
            if package_id in self._packages:
                self._packages.move_to_end(package_id)
                return dict(self._packages[package_id])
        summary = client.summary(package_id)
        fields = {k: str(summary[k]) for k in PACKAGE_FIELDS if summary.get(k) not in (None, "")}
        with self._lock:
            self._packages[package_id] = fields
            while len(self._packages) > PACKAGE_CACHE:
                self._packages.popitem(last=False)
        return dict(fields)

    # ---- parsing and splitting (no network) -----------------------------------------------
    def parse(self, raw: RawUnit) -> Unit:
        ref, s = raw.ref, raw.summary
        granule_id, package_id = ref.granule_id, ref.package_id
        for value in (granule_id, package_id):
            if not _SAFE_ID.fullmatch(value or ""):
                raise ValueError(f"not a usable govinfo id: {value!r}")
        if s.get("granuleId") not in (None, granule_id):
            raise ValueError(f"summary is for {s.get('granuleId')!r}, not {granule_id!r}")
        if s.get("packageId") not in (None, package_id):
            raise ValueError(f"summary is for package {s.get('packageId')!r}, not {package_id!r}")
        header = read_header(raw.html)
        package = s.get(PACKAGE_KEY) or {}
        volume_year = self._volume_year(package_id, header.year, granule_id)
        day = self._date(s, granule_id, package_id, volume_year)
        if self.edition == "bound":
            volume_year = volume_year or day.year  # the debate's date, never dateIssued's
            if day.year not in (volume_year, volume_year + 1):
                raise ValueError(f"{granule_id}: dated {day}, outside volume year {volume_year}")
        volume = _int(package.get("volume")) or header.volume
        if volume is None:
            raise ValueError(f"{granule_id}: no volume in the package summary or the text")
        start = page_in_id(granule_id)
        chamber = (CLASSES.get(str(s.get("granuleClass") or "")) or header.chamber
                   or _PREFIX_CHAMBER.get((start or "")[:1]))
        if chamber is None:
            raise ValueError(f"{granule_id}: chamber unknown (no granuleClass, header or page prefix)")
        pages = (parse_page_range(s.get("pages")) or header.pages
                 or ((start, start) if start else None))
        return Unit(  # unit_id is the ref's granule id (the summary's was checked above)
            source=self.name, unit_id=granule_id, package_id=package_id, date=day,
            congress=_int(package.get("congress")) or congress_of(day),
            session=_int(package.get("session")) or session_of(day),
            chamber=chamber, edition=self.edition, volume=volume,
            title=" ".join(clean_text(str(s.get("title") or "")).split()) or "Untitled",
            pdf_url=f"{PUBLIC}/content/pkg/{package_id}/pdf/{granule_id}.pdf",
            details_url=self._details(s, package_id, granule_id),
            scanned=False, pages=pages,
            volume_year=volume_year if volume_year not in (None, day.year) else None)

    def _volume_year(self, package_id: str, header_year: int | None, granule_id: str) -> int | None:
        """A bound unit's volume year, from the package id (`CRECB-2005-pt3`) and the header
        (`Volume 151 (2005)`), which must agree; None for the daily edition or if neither has it."""
        if self.edition != "bound":
            return None
        m = _YEAR_IN_PACKAGE.match(package_id)
        id_year = int(m.group(1)) if m else None
        if id_year is not None and header_year is not None and id_year != header_year:
            raise ValueError(f"{granule_id}: volume year {header_year} in the text, "
                             f"{id_year} in the package id")
        return id_year if id_year is not None else header_year

    def _date(self, s: dict, granule_id: str, package_id: str, volume_year: int | None) -> date:
        # the daily edition is cited by its issue date; the bound edition by the day of the
        # debate. A bound granule's dateIssued is its part's date (2005-03-10 for a debate of
        # 2005-02-28; January of the next year for a late-December debate), so it is used only
        # as a last resort and only when it falls in the volume's year. legislativeDay is never
        # used: a Senate legislative day can be weeks before the calendar day.
        if self.edition == "daily":
            values = [s.get("dateIssued"), s.get("granuleDate")]
        else:
            values = [s.get("granuleDate")]
        values += [m.group(1) for m in (_DATE_IN_ID.search(granule_id), _DATE_IN_ID.search(package_id)) if m]
        for value in values:
            day = _day(value) if value else None
            if day is not None:
                return day
        if self.edition == "bound":
            day = _day(s.get("dateIssued")) if s.get("dateIssued") else None
            if day is not None and day.year == volume_year:
                return day
            raise ValueError(f"{granule_id}: no debate date in the summary or the id (dateIssued "
                             f"{s.get('dateIssued')!r} is the part's, not usable for volume year "
                             f"{volume_year})")
        raise ValueError(f"{granule_id}: no date in the summary or the id")

    @staticmethod
    def _details(s: dict, package_id: str, granule_id: str) -> str:
        link = str(s.get("detailsLink") or "")
        return link if link.startswith(PUBLIC + "/") else f"{PUBLIC}/app/details/{package_id}/{granule_id}"

    def split(self, unit: Unit, raw: RawUnit, cfg: "Config") -> list[tuple[Debate, list[Passage]]]:
        """One debate (the granule) with its passages; none when its section is turned off."""
        if unit.unit_id != raw.ref.granule_id or "/" in unit.unit_id:
            raise ValueError(f"unit {unit.unit_id!r} does not match granule {raw.ref.granule_id!r}")
        sections = {x.strip() for x in cfg.get("sections").split(",")}
        if unit.chamber not in sections:
            return []
        paras = html_to_paragraphs(raw.html)
        if not paras:
            return []
        if paras[0].page is None:  # no [Pages ...] header: the unit's first page until a marker
            if not unit.pages:
                raise ValueError(f"{unit.unit_id}: no page known for its first paragraphs")
            paras = [p if p.page is not None else Para(p.text, unit.pages[0], p.breaks) for p in paras]
        debate = Debate(source=unit.source, debate_id=unit.unit_id, unit_id=unit.unit_id,
                        heading=unit.title, date=unit.date, chamber=unit.chamber, ordinal=0)
        passages = [
            Passage(source=unit.source, passage_id=f"{debate.debate_id}-p{i}",
                    debate_id=debate.debate_id, ordinal=i, text=text, page_start=first,
                    page_end=last, citation=cite(unit, first, last), pdf_url=unit.pdf_url,
                    scanned=False)
            for i, (text, first, last) in enumerate(make_passages(paras, cfg))]
        return [(debate, passages)]


CREC = ArticleSource("CREC", "CREC", "daily", (DAILY_FROM, None))  # issues listed by date
CRECB_DIGITAL = ArticleSource("CRECB-digital", "CRECB", "bound", (DIGITAL_BOUND_FROM, None))
# how the sources describe themselves to people searching (crecsearch.groups.source_info)
CREC.label = "Congressional Record (daily edition)"
CREC.about = "The official record of what was said in Congress, as printed each day."
CREC.text_from = "GovInfo's digital text."
CREC.cite = "171 Cong. Rec. S7609 (daily ed. Sept. 3, 2025)"
CRECB_DIGITAL.label = "Congressional Record (bound volumes, digital)"
CRECB_DIGITAL.about = ("The official record of what was said in Congress, as printed in the "
                       "permanent bound volumes.")
CRECB_DIGITAL.text_from = "GovInfo's digital text."
CRECB_DIGITAL.cite = "151 Cong. Rec. 1234 (2005)"
register(CREC)
register(CRECB_DIGITAL)
