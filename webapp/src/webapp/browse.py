"""Browse sources: the index looked through by source, year and day, without a search.

Every page is a plain link from the one before it. The index is only read, and the search model
isn't needed. The debate or law itself opens on the search's own page (`/record/debate/...`),
which asks `place` for the trail back here and for what was printed before and after.
"""
from __future__ import annotations

import sqlite3
from datetime import date
from urllib.parse import quote, urlencode

from fastapi import Request
from starlette.exceptions import HTTPException

from crecsearch import browse
from crecsearch.groups import RECORD_CHAMBERS, RECORD_GROUP, source_info
from crecsearch.index import Index, IndexMissing
from crecsearch.model import Debate, Unit

LAWS_PER_PAGE = 100
STAND_INS = ((1, 1), (12, 31))   # a law dated outside its volume's years is stored under their first or last day
BEGINS = 180        # characters of an item's first words shown under its heading
ROOT = "/record/browse"
PAPERS = "index-pages"   # where a year's index and unnumbered pages are listed, in place of a day
MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
          "November", "December")
WEEKDAYS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
UNKNOWN = "unknown"      # a debate whose chamber the page didn't say (or a law printed among the debates)
OTHER = {"index": "Index and front matter", "unnumbered": "Unnumbered pages", UNKNOWN: "Chamber not marked"}


def url(source: str, year: int | None = None, day: date | str | None = None, **query) -> str:
    parts = [ROOT, quote(source, safe="")] + [str(p) for p in (year, day) if p is not None]
    query = {k: v for k, v in query.items() if v}
    return "/".join(parts) + (f"?{urlencode(query)}" if query else "")


def full_date(day: date) -> str:
    return f"{WEEKDAYS[day.weekday()]}, {MONTHS[day.month - 1]} {day.day}, {day.year}"


def short_date(day: date) -> str:
    return f"{MONTHS[day.month - 1]} {day.day}, {day.year}"


def debate_href(debate_id: str, q: str = "") -> str:
    return f"/record/debate/{quote(debate_id, safe='')}?" + urlencode({"q": q} if q else {"browse": "1"})


def _count(n: int, one: str, many: str | None = None) -> str:
    return f"{n:,} {one if n == 1 else many or one + 's'}"


def _begins(text: str) -> str:
    text = " ".join(text.split())
    return text if len(text) <= BEGINS else text[:BEGINS].rsplit(" ", 1)[0] + "\u2026"


def _trail(source: str, label: str, year: int | None = None, here: str | None = None) -> list[dict]:
    """The links above a page, from all sources down to the page before it."""
    out = [{"href": ROOT, "label": "All sources"}]
    if year is not None or here is not None:
        out.append({"href": url(source), "label": label})
    if here is not None:
        out.append({"href": url(source, year), "label": str(year)})
    return out


def place(ix: Index, registry, debate: Debate, unit: Unit, q: str = "") -> dict:
    """Where a debate or law sits among the sources: the trail to it, and its neighbours."""
    info = source_info(registry, debate.source)
    year = browse.year_of(debate, unit)
    by_day = info.group == RECORD_GROUP
    trail = _trail(debate.source, info.label, year, "")
    if not by_day:   # back to the page of the year's laws this one is on
        at = next((n for n, law in enumerate(browse.laws(ix, debate.source, year)) if law.unit_id == unit.unit_id), 0)
        trail[-1]["href"] = url(debate.source, year, start=at // LAWS_PER_PAGE * LAWS_PER_PAGE)
    if by_day and debate.chamber in browse.PAPERS:
        trail.append({"href": url(debate.source, year, PAPERS), "label": "Index and unnumbered pages"})
    elif by_day:
        trail.append({"href": url(debate.source, year, debate.date), "label": short_date(debate.date)})
    before, after = browse.around(ix, debate, unit, by_day=by_day)
    return {"trail": trail, "before": before and {"href": debate_href(before[0], q), "heading": before[1]},
            "after": after and {"href": debate_href(after[0], q), "heading": after[1]}}


def add_routes(app, *, render, search) -> None:
    from webapp.search import chamber_label

    def label_of(info, chamber: str) -> str:
        return info.chamber_labels.get(chamber) or OTHER.get(chamber) or chamber_label(chamber)

    def page(request: Request, name: str, build):
        """`build(ix, facts)` as the page `name`; the site's usual message when there is no index."""
        try:
            ix, stamp = search.open()
            try:
                view = build(ix, search.facts(ix, stamp))
            finally:
                ix.close()
        except (IndexMissing, sqlite3.DatabaseError):
            return render(request, "record_browse.html", {"problem": search.missing_text, "sources": [], "trail": []})
        return render(request, name, view)

    def years_of(facts, source: str) -> dict[int, int]:
        if source not in facts.coverage:
            raise HTTPException(404)
        return facts.coverage[source]

    def year_in(text: str) -> int:
        if not (text.isascii() and text.isdigit() and len(text) == 4):
            raise HTTPException(404)
        return int(text)

    def steps(options: list, at, href, label) -> tuple[dict | None, dict | None]:
        """Links to the options on either side of `at` (which need not be one of them)."""
        before, after = [o for o in options if o < at], [o for o in options if o > at]
        return ({"href": href(before[-1]), "label": label(before[-1])} if before else None,
                {"href": href(after[0]), "label": label(after[0])} if after else None)

    @app.get(ROOT)
    def browse_sources(request: Request):
        def build(ix, facts):
            rows = []
            for name, years in facts.coverage.items():
                info = source_info(search.registry, name)
                rows.append({"href": url(name), "info": info, "first": min(years), "last": max(years),
                             "count": _count(sum(years.values()), "passage")})
            rows.sort(key=lambda r: (r["info"].group != RECORD_GROUP, r["first"], r["info"].label))
            return {"problem": None, "sources": rows, "trail": []}
        return page(request, "record_browse.html", build)

    @app.get(ROOT + "/{source}")
    def browse_years(request: Request, source: str):
        def build(ix, facts):
            years = years_of(facts, source)
            info = source_info(search.registry, source)
            decades = []
            for start in range(min(years) // 10 * 10, max(years) + 1, 10):
                cells = [{"year": y, "href": url(source, y) if y in years else None,
                          "count": _count(years.get(y, 0), "passage")}
                         for y in range(start, start + 10) if min(years) <= y <= max(years)]
                if any(cell["href"] for cell in cells):
                    decades.append({"label": f"{start}s", "years": cells})
            return {"info": info, "decades": decades, "trail": _trail(source, info.label),
                    "gaps": any(not cell["href"] for d in decades for cell in d["years"])}
        return page(request, "record_browse_years.html", build)

    def choices(found: dict[str, int], chosen: str, info, href) -> list[dict]:
        """The chambers (or kinds of law) to narrow a page to, "All" first; none when there is one."""
        if len(found) < 2:
            return []
        rows = [{"label": "All", "count": f"{sum(found.values()):,}", "href": href(""), "on": not chosen}]
        return rows + [{"label": label_of(info, c), "count": f"{n:,}", "href": href(c), "on": c == chosen}
                       for c, n in found.items()]

    def ordered(found: dict[str, int], info) -> dict[str, int]:
        first = [*info.chamber_labels, *RECORD_CHAMBERS]
        return dict(sorted(found.items(), key=lambda kv: (first.index(kv[0]) if kv[0] in first else len(first), kv[0])))

    @app.get(ROOT + "/{source}/{year}")
    def browse_year(request: Request, source: str, year: str, chamber: str = "", start: str = ""):
        year = year_in(year)

        def head(facts):
            years = years_of(facts, source)
            if year not in years:
                raise HTTPException(404)
            info = source_info(search.registry, source)
            before, after = steps(sorted(years), year, lambda y: url(source, y, chamber=chamber), str)
            return info, {"info": info, "year": year, "trail": _trail(source, info.label, year),
                          "before": before, "after": after}

        def debates(ix, info, view):
            found, papers = browse.days(ix, source, year)
            totals: dict[str, int] = {}
            for counts in found.values():
                for c, n in counts.items():
                    totals[c] = totals.get(c, 0) + n
            totals = ordered(totals, info)
            only = chamber if chamber in totals else ""
            shown = {d: counts[only] if only else sum(counts.values()) for d, counts in found.items()
                     if not only or counts[only]}
            months = []
            for y, m in sorted({(d.year, d.month) for d in shown}):
                weeks = [[d and {"day": d.day, "count": shown.get(d), "href": url(source, year, d, chamber=only),
                                 "says": f"{full_date(d)}: {_count(shown.get(d, 0), 'debate')}"} for d in week]
                         for week in browse.weeks(y, m)]
                months.append({"label": f"{MONTHS[m - 1]} {y}", "weeks": weeks})
            return {**view, "months": months, "choices": choices(totals, only, info, lambda c: url(source, year, chamber=c)),
                    "line": f"{_count(sum(shown.values()), 'debate')} on {_count(len(shown), 'day')}",
                    "papers": papers and {"href": url(source, year, PAPERS), "count": papers}}

        def statutes(ix, info, view):
            listed = browse.laws(ix, source, year)
            totals: dict[str, int] = {}
            for law in listed:
                totals[law.kind] = totals.get(law.kind, 0) + 1
            totals = ordered(totals, info)
            only = chamber if chamber in totals else ""
            listed = [law for law in listed if not only or law.kind == only]
            at = int(start) if start.isascii() and start.isdigit() and len(start) < 7 else 0
            at = at // LAWS_PER_PAGE * LAWS_PER_PAGE if at < len(listed) else 0
            some = listed[at:at + LAWS_PER_PAGE]
            rows = [{"title": law.title, "kind": label_of(info, law.kind), "date": None if (law.date.month, law.date.day) in STAND_INS else short_date(law.date),
                     "first": first, "href": debate_href(first.debate_id), "begins": _begins(first.begins),
                     "parts": [{"href": debate_href(i), "heading": heading} for i, heading in parts]
                              if len(parts) > 1 else []}
                    for law, (first, parts) in zip(some, browse.law_items(ix, some)) if first]

            def other(first: int) -> str:
                return url(source, year, chamber=only, start=first)
            return {**view, "laws": rows, "choices": choices(totals, only, info, lambda c: url(source, year, chamber=c)),
                    "line": f"{at + 1:,} to {at + len(some):,} of {len(listed):,}, in printed order",
                    "earlier": other(at - LAWS_PER_PAGE) if at else None,
                    "later": other(at + LAWS_PER_PAGE) if at + LAWS_PER_PAGE < len(listed) else None}

        def build(ix, facts):
            info, view = head(facts)
            return (debates if info.group == RECORD_GROUP else statutes)(ix, info, view)
        return page(request, "record_browse_year.html", build)

    @app.get(ROOT + "/{source}/{year}/{day}")
    def browse_day(request: Request, source: str, year: str, day: str, chamber: str = ""):
        year = year_in(year)
        papers = day == PAPERS
        try:
            when = None if papers else date.fromisoformat(day)
        except ValueError:
            raise HTTPException(404) from None

        def build(ix, facts):
            info = source_info(search.registry, source)
            if year not in years_of(facts, source) or info.group != RECORD_GROUP:
                raise HTTPException(404)
            items = browse.paper_items(ix, source, year) if papers else browse.day_items(ix, source, year, when)
            if not items:
                raise HTTPException(404)
            totals: dict[str, int] = {}
            for item in items:
                totals[item.chamber] = totals.get(item.chamber, 0) + 1
            totals = ordered(totals, info)
            only = chamber if chamber in totals else ""
            sections: list[dict] = []
            for item in items:   # in printed order: a debate with no chamber marked stays where it was printed
                if only and item.chamber != only:
                    continue
                if not sections or item.chamber not in (sections[-1]["chamber"], UNKNOWN):
                    sections.append({"chamber": item.chamber, "label": label_of(info, item.chamber), "items": []})
                section = sections[-1]
                section["items"].append({
                    "item": item, "href": debate_href(item.debate_id), "begins": _begins(item.begins),
                    "count": _count(item.passages, "passage"),
                    "unmarked": item.chamber == UNKNOWN and section["chamber"] != UNKNOWN})
            before = after = None
            if not papers:
                found = [d for d, counts in browse.days(ix, source, year)[0].items() if not only or counts[only]]
                before, after = steps(found, when, lambda d: url(source, year, d, chamber=only), short_date)
            return {"info": info, "title": f"Index and unnumbered pages, {year}" if papers else full_date(when),
                    "trail": _trail(source, info.label, year, day), "sections": sections, "before": before, "after": after,
                    "choices": choices(totals, only, info, lambda c: url(source, year, day, chamber=c)),
                    "line": _count(sum(len(s["items"]) for s in sections), "item" if papers else "debate")}
        return page(request, "record_browse_day.html", build)
