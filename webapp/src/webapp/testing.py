"""Helpers for the website's tests: a fixed clock, a fake template adapter and a signed-in
test client (shared by several test files; needs httpx, from the dev extra)."""
from __future__ import annotations

import re
from datetime import datetime, timedelta, timezone

from fastapi.testclient import TestClient

from templatemerge.model import TemplateInfo

SECRET = "test-secret-" + "x" * 32
PW = "correct horse battery"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class Clock:
    def __init__(self):
        self.now = datetime(2026, 12, 3, 9, 0, 0, tzinfo=timezone.utc)

    def __call__(self):
        return self.now

    def advance(self, **kw):
        self.now += timedelta(**kw)


class AnyTemplateOutlook:
    """FakeOutlook-like adapter that reads any uploaded template that exists."""

    def read_template(self, path):
        if not path.is_file():
            raise RuntimeError("The file couldn't be opened")
        return TemplateInfo(path, "Hello {FirstName}", "<p>Hi {FirstName},</p>", True)

    def build(self, plan, out_path, fmt, drop_template_attachments):
        out_path.write_text(f"To: {'; '.join(plan.to)}\n\n{plan.html}", encoding="utf-8")
        return []


def new_client(app, client=("testclient", 50000)):
    return TestClient(app, base_url="https://testserver", follow_redirects=False, client=client)


def csrf_from(html):
    m = re.search(r'name="csrf" value="([^"]+)"', html)
    assert m, html
    return m.group(1)


def login(c, username="ann", password=PW, code=""):
    page = c.get("/login")
    return c.post("/login", data={"username": username, "password": password, "code": code,
                                  "csrf": csrf_from(page.text)})


def signed_in_client(app, username="ann", **kw):
    c = new_client(app, **kw)
    r = login(c, username)
    assert r.status_code == 303 and r.headers["location"] == "/", r.text
    return c


def token(c):
    return csrf_from(c.get("/").text)


def post(c, path, **data):
    return c.post(path, data={"csrf": token(c), **data})


# ---- small Record indexes for the search site's tests -------------------------------------

RECORD_DIMS = 16
TOPIC = "tariff duties on imported wool"


def fake_embedder_factory(model, dims, **kw):
    from crecsearch.testing.fakes import FakeEmbedder

    return FakeEmbedder(RECORD_DIMS)


def add_units(home, units) -> None:
    """Write (unit, [(debate, passages)]) pairs into the index at `home`, embedded by the fake model."""
    from crecsearch.embed import quantize
    from crecsearch.index import Index
    from crecsearch.testing.fakes import FakeEmbedder

    emb = FakeEmbedder(RECORD_DIMS)
    with Index(home) as ix:
        for unit, debates in units:
            texts = [p.text for _, passages in debates for p in passages]
            ix.add(unit, debates, quantize(emb.documents(texts)).reshape(len(texts), -1))
        ix.flush_shards()


def wool_unit(tag: str = "", *, scanned: bool = False):
    """One 1875 Senate unit of the bound Record: a two-passage debate on the wool tariff and a
    debate about nothing."""
    from datetime import date

    from crecsearch.testing import factories as f

    u = f.unit("U1" + tag, source="CRECB-digital", day=date(1875, 2, 3), edition="bound",
               chamber="senate", scanned=scanned, congress=43, session=2, volume=3)
    return f.unit_with(u, [f"{TOPIC} and the <b>wool</b> trade & more", "other words entirely here"],
                       ["nothing relevant at all"])


def globe_unit():
    from datetime import date

    from crecsearch.testing import factories as f

    u = f.unit("G1", source="globe", day=date(1866, 5, 10), edition="bound", chamber="house",
               congress=39, session=1, volume=36)
    return f.unit_with(u, ["the House took up the wool tariff and its duties"])


def statute_units():
    """A public law and a private law, both about the wool tariff."""
    from datetime import date

    from crecsearch.testing import factories as f

    public = f.unit("S1", source="statutes", day=date(1890, 10, 1), edition="bound", chamber="public-law",
                    congress=51, session=1, volume=26)
    private = f.unit("S2", source="statutes", day=date(1891, 3, 3), edition="bound", chamber="private-law",
                     congress=51, session=2, volume=26)
    return [f.unit_with(public, ["an act to reduce the tariff duties on imported wool"]),
            f.unit_with(private, ["an act for the relief of a wool merchant from tariff duties"])]


def many_units(count: int = 30):
    """`count` one-passage debates on the wool tariff, each in a unit of its own."""
    from datetime import date, timedelta

    from crecsearch.testing import factories as f

    out = []
    for i in range(count):
        u = f.unit(f"M{i:02d}", source="CRECB-digital", day=date(1880, 1, 5) + timedelta(days=i),
                   edition="bound", chamber="senate", congress=46, session=2, volume=10)
        out.append(f.unit_with(u, [f"wool tariff debate number {i} on the duties question"]))
    return out


def globe_paddle_units():
    """The newly read Globe: a debate, and an index page that mentions the same words."""
    from datetime import date

    from crecsearch.testing import factories as f

    debate = f.unit("P1", source="globe-paddle", day=date(1866, 5, 10), edition="bound", chamber="senate",
                    congress=39, session=1, volume=36)
    index = f.unit("P2", source="globe-paddle", day=date(1866, 5, 10), edition="bound", chamber="index",
                   congress=39, session=1, volume=36)
    return [f.unit_with(debate, ["the Senate debated the wool tariff at length"]),
            f.unit_with(index, ["wool tariff bill to amend 2544 2601 2710"])]


def long_unit():
    """One debate of three long passages; the searcher's words sit deep inside two of them
    and open the third."""
    from datetime import date

    from crecsearch.testing import factories as f

    filler = " ".join(f"filler{i}" for i in range(120))
    u = f.unit("L1", source="CRECB-digital", day=date(1876, 4, 1), edition="bound", chamber="senate",
               congress=44, session=1, volume=4)
    return f.unit_with(u, [f"{filler} the wool tariff question arose {filler}",
                           f"{filler} a second view of the wool tariff {filler}",
                           f"wool tariff opening words then {filler}"])
