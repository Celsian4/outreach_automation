"""Synthetic govinfo worlds for crecsearch's tests: daily issues, bound parts and scanned
parts, served through FakeTransport (shared by several test files)."""
from __future__ import annotations

from datetime import date

from crecsearch.govinfo import GovInfo, Response
from crecsearch.testing.fakes import FakeClock, FakeTransport, make_pdf, ok, page

TODAY = date(2026, 12, 15)
P73, G73 = "GPO-CRECB-1873-pt1-v1", "GPO-CRECB-1873-pt1-v1-2-1"


def _htm(header: str, title: str, text: str) -> bytes:
    return (f"<html><head><title>{title}</title></head><body><pre>\n{header}\n\n\n"
            f"                         {title}\n\n  {text}\n</pre></body></html>").encode()


class World:
    """A synthetic govinfo with daily issues and bound parts, served through FakeTransport."""

    def __init__(self) -> None:
        self.routes: dict = {}
        self.daily: dict[int, list[str]] = {}
        self.bound: list[tuple[str, date]] = []  # (package, dateIssued)

    def _article(self, pkg: str, gid: str, cls: str, summary: dict, html: bytes) -> dict:
        url = f"https://api.govinfo.gov/packages/{pkg}/granules/{gid}/htm"
        self.routes[f"/packages/{pkg}/granules/{gid}/summary"] = ok(
            dict(summary, granuleId=gid, packageId=pkg, granuleClass=cls,
                 download={"htmLink": url}))
        self.routes[f"/packages/{pkg}/granules/{gid}/htm"] = Response(200, {}, html)
        return {"granuleId": gid, "granuleClass": cls}

    def daily_issue(self, day: date) -> str:
        pkg, vol = f"CREC-{day.isoformat()}", day.year - 1854
        gid = f"{pkg}-pt1-PgS{day.timetuple().tm_yday}"
        self.daily.setdefault(day.year, []).append(pkg)
        header = (f"[Congressional Record Volume {vol}, Number 1 ({day:%A, %B} {day.day}, {day.year})]"
                  f"\n[Senate]\n[Page S{day.timetuple().tm_yday}]\n[From the U.S. Government "
                  f"Publishing Office, www.gpo.gov]")
        g = self._article(pkg, gid, "SENATE",
                          {"title": f"DAILY {day}", "dateIssued": day.isoformat()},
                          _htm(header, f"DAILY {day}", f"Mr. SMITH. Daily words of {day}."))
        self.routes[f"/packages/{pkg}/granules"] = ok({"granules": [g], "nextPage": None})
        self.routes[f"/packages/{pkg}/summary"] = ok({"volume": str(vol)})
        return gid

    def bound_part(self, vol_year: int, part: int, days: list[date], issued: date | None = None) -> list[str]:
        """Part `part` of the volume for `vol_year`: one ISSUE granule and one article per day."""
        pkg, vol = f"CRECB-{vol_year}-pt{part}", vol_year - 1854
        granules, gids = [], []
        for i, day in enumerate(days):
            granules.append({"granuleId": f"{pkg}-issue-{day.isoformat()}", "granuleClass": "ISSUE",
                             "dateIssued": day.isoformat()})
            page_no = 1000 * part + i
            gid = f"{pkg}-Pg{page_no}-1"
            header = (f"[Congressional Record (Bound Edition), Volume {vol} ({vol_year}), Part {part}]"
                      f"\n[Senate]\n[Page {page_no}]\n[From the U.S. Government Publishing Office, "
                      f"www.gpo.gov]")
            granules.append(self._article(
                pkg, gid, "SENATE", {"title": f"BOUND {day}", "granuleDate": day.isoformat(),
                                     "dateIssued": (issued or days[-1]).isoformat()},
                _htm(header, f"BOUND {day}", f"Mr. SMITH. Bound words of {day}.")))
            gids.append(gid)
        self.routes[f"/packages/{pkg}/granules"] = ok({"granules": granules, "nextPage": None})
        self.routes[f"/packages/{pkg}/summary"] = ok({"volume": str(vol)})
        self.bound.append((pkg, issued or days[-1]))
        return gids

    def transport(self, years) -> FakeTransport:
        routes = dict(self.routes)
        for y in years:
            routes[f"/published/{y}-01-01/{y}-12-31?collection=CREC"] = page(self.daily.get(y, []))
            routes[f"/published/{y}-01-01/{TODAY}?collection=CREC"] = page(self.daily.get(y, []))
            routes[f"/published/{y}-01-01/{TODAY}?collection=CRECB"] = page(
                [p for p, d in self.bound if d >= date(y, 1, 1)])
        return FakeTransport(routes)


def header(n: int, year: int = 1873, month: str = "MARCH 6,") -> str:
    """A running header as the bound Record prints it: the year left of odd pages, the date
    right of even ones."""
    return f"{year}. CONGRESSIONAL RECORD. {n}" if n % 2 else f"{n} CONGRESSIONAL RECORD. {month}"


def _client(routes: dict) -> tuple[GovInfo, FakeTransport]:
    t = FakeTransport(routes)
    clock = FakeClock()
    return GovInfo("k", transport=t, clock=clock, sleep=clock.sleep), t


def _g(gid: str, title: str) -> dict:
    return {"granuleId": gid, "granuleClass": "CONTENT", "title": title, "dateIssued": "1873-03-26"}


def _published(*entries) -> Response:
    return ok({"packages": [dict(packageId=p, dateIssued=d, **({"title": t} if t else {}))
                            for p, d, t in entries], "nextPage": None})


class ScannedWorld:
    """Scanned parts (one chamber granule per day, two PDF pages each) and daily issues."""

    def __init__(self) -> None:
        self.routes: dict = {}
        self.parts: list[tuple[str, date]] = []
        self.daily: dict[int, list[str]] = {}
        self.page = 1

    def part(self, vol: int, n: int, days: list[date], *, volume_in_id: bool = True,
             package_summary: dict | None = None) -> list[str]:
        """A part's routes; from 1941 on govinfo's ids carry no volume (`volume_in_id=False`:
        `GPO-CRECB-1945-pt8`); `package_summary` replaces the part's summary."""
        year = days[0].year
        pkg = f"GPO-CRECB-{year}-pt{n}" + (f"-v{vol}" if volume_in_id else "")
        granules, gids = [], []
        for k, day in enumerate(days, 1):
            title = f"Senate: {day:%B} {day.day}, {day.year}"
            gid = f"{pkg}-{k}-1"
            granules += [_g(f"{pkg}-{k}", f"{day:%B} {day.day}, {day.year}"), _g(gid, title)]
            first, self.page = self.page, self.page + 2
            label = f"{day:%B} {day.day},".upper()
            pages = [header(first, year, label) + f"\nSENATE\n{day:%A, %B} {day.day}, {day.year}".upper()
                     + f"\nPAYMENT OF PENSIONS\nMr. SMITH. Scanned words of {day}, the pension bill.",
                     header(first + 1, year, label) + "\nThe Senate adjourned."]
            url = f"https://api.govinfo.gov/packages/{pkg}/granules/{gid}/pdf"
            self.routes[f"/packages/{pkg}/granules/{gid}/summary"] = ok({
                "granuleId": gid, "packageId": pkg, "title": title, "granuleClass": "CONTENT",
                "fields": {"name": "CRECBgranuleClass", "value": "SENATE"},
                "dateIssued": days[-1].isoformat(), "download": {"pdfLink": url, "zipLink": "x"}})
            self.routes[f"/packages/{pkg}/granules/{gid}/pdf"] = Response(200, {}, make_pdf(pages))
            gids.append(gid)
        self.routes[f"/packages/{pkg}/granules"] = ok({"granules": granules, "nextPage": None})
        self.routes[f"/packages/{pkg}/summary"] = ok(
            package_summary if package_summary is not None else
            {"congress": "104", "session": "1", "fields": [{"name": "volume", "value": str(vol)}]})
        self.parts.append((pkg, days[-1]))
        return gids

    def daily_issue(self, day: date) -> None:

        w = World()
        w.daily_issue(day)
        self.routes.update(w.routes)
        self.daily.setdefault(day.year, []).extend(w.daily[day.year])

    def transport(self, years) -> FakeTransport:
        routes = dict(self.routes)
        for y in years:
            routes[f"/published/{y - 1}-01-01/{y + 1}-12-31?collection=CRECB"] = _published(
                *[(p, d.isoformat(), None) for p, d in self.parts if y - 1 <= d.year <= y + 1])
            routes[f"/published/{y}-01-01/{y}-12-31?collection=CREC"] = page(self.daily.get(y, []))
        return FakeTransport(routes)
