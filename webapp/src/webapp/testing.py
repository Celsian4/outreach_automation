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


# unit: (day, chamber or kind of statute, source), for the tests of the order of results
SORT_FACTS = {
    "R1": ((1880, 1, 5), "senate", "CRECB-digital"),
    "R2": ((1876, 3, 1), "house", "CRECB-digital"),
    "R3": ((1880, 1, 5), "house", "CRECB-digital"),
    "R4": ((1879, 6, 6), "extensions", "CRECB-digital"),
    "G1": ((1866, 5, 10), "house", "globe"),
    "G2": ((1860, 2, 2), "senate", "globe"),
    "L1": ((1890, 10, 1), "public-law", "statutes"),
    "L2": ((1870, 7, 14), "private-law", "statutes"),
    "L3": ((1883, 3, 3), "public-law", "statutes"),
}


def sort_units():
    """Six debates and three statutes on the wool tariff (`SORT_FACTS`): two sources of debates,
    three chambers, two debates on one day, two kinds of statute. Each cites a page of its own."""
    from datetime import date

    from crecsearch.testing import factories as f

    out = []
    for n, (uid, (day, chamber, source)) in enumerate(SORT_FACTS.items()):
        u = f.unit(uid, source=source, day=date(*day), edition="bound", chamber=chamber, congress=46,
                   session=2, volume=10)
        d = f.debate(u, 0, heading=f"HEADING 0 OF {uid}")
        text = f"the wool tariff and its duties{' on wool' * (n % 4)}, matter {uid.lower()} of the day"
        out.append((u, [(d, [f.passage(d, 0, text, page=f"S{n + 10}")])]))
    return out


def off_topic_units():
    """Three debates with none of the wool tariff's words that the fake model still scores
    above nothing for "wool tariff": a search by meaning lists them, one by exact words does not."""
    from datetime import date, timedelta

    from crecsearch.testing import factories as f

    out = []
    for i, text in enumerate(["a bridge over the river at the harbor", "pensions for the widows of soldiers",
                              "the admission of a new State into the Union"]):
        u = f.unit(f"X{i}", source="CRECB-digital", day=date(1881, 3, 1) + timedelta(days=i), edition="bound",
                   chamber="house", congress=46, session=3, volume=11)
        out.append(f.unit_with(u, [text]))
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


# ---- the page pane ------------------------------------------------------------------------
# One short line of words per printed line: make_pdf writes each "\n" as a new line of the page.
PANE_PAGE = ("The duty on imported wool was raised by the tariff\n"
             "of that year and the growers of wool in the western\n"
             "States asked the Senate to keep the duty as it stood")
PANE_FILLER = ("Reports of committees were presented and referred\n"
               "and the journal of the day before was read and approved")
PANE_FIRST_HALF = ("Mr. President the question before the Senate today\n"
                   "is whether the seat of the member from that State\n"
                   "shall be declared vacant by a vote of this body")
PANE_SECOND_HALF = ("and whether the governor may then appoint another\n"
                    "person to hold the seat until the legislature meets\n"
                    "again in the month of January of the coming year")
PANE_PDF = "https://www.govinfo.gov/content/pkg/P/pdf/G.pdf"
PANE_SPLIT_PDF = "https://www.govinfo.gov/content/pkg/P/pdf/S.pdf"
PANE_LEAF = "https://archive.org/details/item_1/page/n7/mode/1up"
PANE_STATUTE = "https://www.govinfo.gov/content/pkg/STATUTE-26/pdf/STATUTE-26-Pg567.pdf"
PANE_BAD_LINKS = {"bad-http": "http://www.govinfo.gov/content/pkg/P/pdf/G.pdf#page=2",
                  "bad-host": "https://example.org/x.pdf#page=2",
                  "bad-kind": "https://www.govinfo.gov/content/pkg/P/html/G.htm",
                  "bad-page": PANE_PDF + "#page=0",
                  "bad-none": ""}
JPEG = b"\xff\xd8\xff\xe0" + b"0" * 32


def pane_pdf(url: str) -> bytes:
    """What GovInfo would send for the test index's two PDFs."""
    from crecsearch.testing.fakes import make_pdf

    if url == PANE_SPLIT_PDF:
        return make_pdf([PANE_FILLER + "\n" + PANE_FIRST_HALF, PANE_SECOND_HALF + "\n" + PANE_FILLER])
    return make_pdf([PANE_FILLER, PANE_PAGE])


def pane_units():
    """A scanned bound-Record unit, a Globe unit and a statute whose passages have known ids and
    stored links (what "See it on the page" works from)."""
    from dataclasses import replace
    from datetime import date

    from crecsearch.testing import factories as f

    def flat(text):
        return text.replace("\n", " ")

    def unit(uid, source, day, chamber, scanned, rows):
        u = f.unit(uid, source=source, day=day, edition="bound", chamber=chamber, scanned=scanned,
                   congress=43, session=2, volume=3)
        u, debates = f.unit_with(u, [text for _, text, _ in rows])
        d, passages = debates[0]
        return u, [(d, [replace(p, passage_id=pid, pdf_url=link, scanned=scanned, citation=f"3 Cong. Rec. {n + 5} (1875)")
                        for n, (p, (pid, _, link)) in enumerate(zip(passages, rows))])]

    record = [("rec-passage", flat(PANE_PAGE), PANE_PDF + "#page=2"),
              ("rec-other", "Something else entirely was said that day about the printing of public documents by the committee",
               PANE_PDF + "#page=2"),
              ("rec-split", flat(PANE_FIRST_HALF + " " + PANE_SECOND_HALF), PANE_SPLIT_PDF + "#page=1"),
              ("rec-first", flat(PANE_FILLER), PANE_PDF),
              ("rec-tags", "the <b>wool</b> duty & more", PANE_PDF + "#page=2")]
    record += [(pid, flat(PANE_PAGE) + f" {n}", link) for n, (pid, link) in enumerate(PANE_BAD_LINKS.items())]
    return [unit("REC", "CRECB-scanned", date(1875, 2, 3), "senate", True, record),
            unit("GLB", "globe", date(1866, 5, 10), "house", True,
                 [("globe-passage", "the House took up the wool tariff and its duties", PANE_LEAF)]),
            unit("STA", "statutes", date(1890, 10, 1), "public-law", False,
                 [("stat-passage", "an act to reduce the tariff duties on imported wool", PANE_STATUTE)])]


# ---- passages in a row ----------------------------------------------------------------------
JOINED_PDF = "https://www.govinfo.gov/content/pkg/P/pdf/J.pdf"


def words_of(n: int, tag: str, opening: str = "") -> str:
    """`n` words in sentences of twelve, each word its own (`tag` and a number); `opening`
    stands in place of the first words."""
    opened = opening.split()
    out = [opened[i] if i < len(opened) else f"{tag}{i}" for i in range(n)]
    return " ".join(w.capitalize() + ("" if (i + 1) % 12 and i + 1 < n else ".") if i % 12 == 0 else
                    w + ("" if (i + 1) % 12 and i + 1 < n else ".") for i, w in enumerate(out))


JOINED_ROW = [(words_of(120, "ab", "The wool tariff came up first"), "7"), (words_of(120, "cd"), "7"),
              (words_of(100, "ef", "Mr. ALLEN said the tariff on wool was too high"), "7"),
              (words_of(120, "gh"), "8"), (words_of(120, "ij", "Mr. BATES held that the wool tariff must stand"), "8"),
              (words_of(100, "kl", "The wool tariff was then put to the vote"), "9")]
JOINED_LONG = words_of(300, "mn", "Wool tariff speech one") + " " + words_of(300, "op", "Wool tariff speech two") + " " + \
    words_of(300, "qr", "Wool tariff speech three")
JOINED_GAP = [(words_of(250, "st", "The wool tariff petition was read"), "20"), (words_of(250, "uv"), "21"),
              (words_of(250, "wx", "The wool tariff petition was laid on the table"), "22")]


def joined_units():
    """A scanned Record unit whose debates were cut by the index's own rules. ROW: three passages,
    each ending with the paragraph that opens the next, all on the wool tariff. LONG: one paragraph
    of 900 words, so three passages that go on in mid-paragraph. GAP: three paragraphs too long to
    repeat, the middle one off the topic. PAGE: two short passages printed on the two pages of
    `pane_pdf(PANE_SPLIT_PDF)`."""
    import sqlite3
    from datetime import date

    from crecsearch.citations import cite
    from crecsearch.config import Config
    from crecsearch.model import Debate, Passage
    from crecsearch.passages import Para, make_passages
    from crecsearch.testing import factories as f

    u = f.unit("J1", source="CRECB-scanned", day=date(1906, 5, 1), edition="bound", chamber="senate", scanned=True,
               congress=59, session=1, volume=40)
    cfg = Config(sqlite3.connect(":memory:"))
    flat = lambda text: text.replace("\n", " ")  # noqa: E731
    made = {"ROW": make_passages([Para(text, page) for text, page in JOINED_ROW], cfg),
            "LONG": make_passages([Para(JOINED_LONG, "12")], cfg),
            "GAP": make_passages([Para(text, page) for text, page in JOINED_GAP], cfg),
            "PAGE": [(flat(PANE_FIRST_HALF), "30", "30"), (flat(PANE_SECOND_HALF), "31", "31")]}
    debates = []
    for n, (name, cut) in enumerate(made.items()):
        d = Debate(source=u.source, debate_id=f"J1-{name}", unit_id=u.unit_id, heading=f"THE {name} DEBATE", date=u.date,
                   chamber=u.chamber, ordinal=n)
        link = PANE_SPLIT_PDF + "#page=1" if name == "PAGE" else ""
        debates.append((d, [Passage(source=u.source, passage_id=f"{name}-{i}", debate_id=d.debate_id, ordinal=i, text=text,
                                    page_start=first, page_end=last, citation=cite(u, first, last), pdf_url=link,
                                    scanned=True) for i, (text, first, last) in enumerate(cut)]))
    return [(u, debates)]
