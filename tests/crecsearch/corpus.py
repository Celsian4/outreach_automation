"""A small synthetic corpus served through a FakeTransport-backed GovInfo, with fake sources.

Two sources over several years (so "newest year first" and several shards are exercised):
FAKEA 2019-2021 and FAKEB 2020-2021. Every listing, summary and body goes through GovInfo,
so the indexer's requests are real calls on the transport.
"""
from __future__ import annotations

import hashlib
from datetime import date
from typing import Iterator

from crecsearch.govinfo import BASE, GovInfo, Response
from crecsearch.model import Debate, Passage, Unit
from crecsearch.sources import RawUnit, Registry, UnitRef
from tests.crecsearch.fakes import FakeClock, FakeTransport, ok, page

YEARS = {"FAKEA": (2019, 2020, 2021), "FAKEB": (2020, 2021)}
PACKAGES = {"FAKEA": 2, "FAKEB": 1}
GRANULES = 2
START, END = date(2019, 1, 1), date(2021, 12, 31)
WORDS = ("tariff wheat railroad pension silver treaty canal harbor census navy army mail "
         "postage bridge river lighthouse customs revenue claims timber mining indian land "
         "homestead patent copyright bank currency gold coinage election contested seat "
         "appropriation deficiency court judge marshal prison immigration labor strike wage").split()


def _h(*parts) -> int:
    return int.from_bytes(hashlib.blake2b("|".join(map(str, parts)).encode(), digest_size=8).digest(),
                          "little")


def packages(name: str, year: int) -> list[str]:
    return [f"{name}-{year}-{k:02d}" for k in range(1, PACKAGES[name] + 1)]


def granules(package_id: str) -> list[str]:
    return [f"{package_id}-g{g}" for g in range(1, GRANULES + 1)]


def all_units() -> list[tuple[str, str, str, int]]:
    """(source, package_id, granule_id, year) for the whole corpus."""
    return [(name, p, g, y) for name, years in YEARS.items() for y in years
            for p in packages(name, y) for g in granules(p)]


def body(granule_id: str) -> str:
    """1-3 debates separated by '\\n===\\n', each with 1-3 paragraphs of 8-20 words."""
    debates = []
    for d in range(1 + _h(granule_id, "d") % 3):
        paras = []
        for p in range(1 + _h(granule_id, d, "p") % 3):
            n = 8 + _h(granule_id, d, p, "n") % 13
            paras.append(" ".join(WORDS[_h(granule_id, d, p, i) % len(WORDS)] for i in range(n)))
        debates.append("\n\n".join(paras))
    return "\n===\n".join(debates)


def _day(granule_id: str, year: int) -> date:
    return date(year, 1 + _h(granule_id, "m") % 12, 1 + _h(granule_id, "dd") % 28)


def transport(*, missing_summaries: tuple[str, ...] = ()) -> FakeTransport:
    """Static routes (repeatable across runs); a granule in `missing_summaries` answers 404."""
    routes: dict = {}
    by_year: dict[int, list[str]] = {}
    for name, years in YEARS.items():
        for y in years:
            by_year.setdefault(y, []).extend(packages(name, y))
    for y, pkgs in by_year.items():
        routes[f"/published/{y}-01-01/{y}-12-31"] = page(pkgs)
    for name, p, g, y in all_units():
        routes[f"/packages/{p}/granules"] = page(granules(p), key="granules")
        if g not in missing_summaries:
            routes[f"/packages/{p}/granules/{g}/summary"] = ok({
                "packageId": p, "granuleId": g, "title": f"Debate {g}",
                "dateIssued": _day(g, y).isoformat(),
                "download": {"txtLink": f"{BASE}/content/{g}.htm"}})
        routes[f"/content/{g}.htm"] = Response(200, {}, body(g).encode())
    return FakeTransport(routes)


def client(t=None) -> GovInfo:
    clock = FakeClock()
    return GovInfo("test-key", transport=t if t is not None else transport(),
                   clock=clock, sleep=clock.sleep)


class FakeSource:
    """A source whose units are this corpus's granules for one name."""

    def __init__(self, name: str, *, broken: tuple[str, ...] = ()):
        self.name = name
        self.years = (min(YEARS[name]), None)
        self.broken = set(broken)

    def list_units(self, client: GovInfo, start: date, end: date) -> Iterator[UnitRef]:
        for entry in client.published(self.name, start, end):
            pkg = entry["packageId"]
            if pkg.startswith(self.name + "-"):
                for g in client.granules(pkg):
                    yield UnitRef(self.name, pkg, g["granuleId"])

    def fetch(self, client: GovInfo, ref: UnitRef) -> RawUnit:
        summary = client.summary(ref.package_id, ref.granule_id)
        return RawUnit(ref, summary, client.content(summary["download"]["txtLink"]))

    def parse(self, raw: RawUnit) -> Unit:
        if raw.ref.granule_id in self.broken:
            raise ValueError(f"cannot parse {raw.ref.granule_id}")
        s = raw.summary
        day = date.fromisoformat(s["dateIssued"])
        return Unit(source=self.name, unit_id=s["granuleId"], package_id=s["packageId"], date=day,
                    congress=116, session=1, chamber="senate", edition="daily", volume=day.year - 1854,
                    title=s["title"], pdf_url=f"https://example.test/{s['granuleId']}.pdf",
                    details_url=f"https://example.test/{s['granuleId']}", scanned=False,
                    pages=("S1", "S9"))

    def split(self, unit: Unit, raw: RawUnit, cfg) -> list[tuple[Debate, list[Passage]]]:
        out = []
        for i, chunk in enumerate(raw.html.decode().split("\n===\n")):
            d = Debate(source=self.name, debate_id=f"{unit.unit_id}-d{i}", unit_id=unit.unit_id,
                       heading=f"HEADING {i}", date=unit.date, chamber=unit.chamber, ordinal=i)
            ps = [Passage(source=self.name, passage_id=f"{d.debate_id}-p{j}", debate_id=d.debate_id,
                          ordinal=j, text=t, page_start=f"S{j + 1}", page_end=f"S{j + 1}",
                          citation=f"{unit.volume} Cong. Rec. S{j + 1} (daily ed. {unit.date})",
                          pdf_url=unit.pdf_url, scanned=False)
                  for j, t in enumerate(chunk.split("\n\n"))]
            out.append((d, ps))
        return out


def registry(**broken: tuple[str, ...]) -> Registry:
    r = Registry()
    for name in YEARS:
        r.register(FakeSource(name, broken=broken.get(name, ())))
    return r
