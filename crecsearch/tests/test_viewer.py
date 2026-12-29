"""`crecsearch inspect`: the trace of a unit (PDF page -> OCR lines -> paragraphs -> passages), the
source tree, the PDF cache, the local server and the command."""
from __future__ import annotations

import json
import sqlite3
import threading
import urllib.error
import urllib.request
from dataclasses import replace
from datetime import date
from pathlib import Path

import numpy as np
import pytest

from crecsearch import ocr
from crecsearch.cli import Deps, main
from crecsearch.config import Config
from crecsearch.index import Index
from crecsearch.indexer import PROGRESS_NAME, _write_raw
from crecsearch.progress import Progress
from crecsearch.sources import DEFAULT_REGISTRY, RawUnit, UnitRef
from crecsearch.sources.crecb_scanned import ScannedSource
from crecsearch.testing.fakes import make_pdf
from crecsearch.viewer.catalog import Catalog, package_label
from crecsearch.pagecache import PdfCache, can_render
from crecsearch.viewer.server import Viewer, load_words, make_server
from crecsearch.viewer.trace import WordCheck, joined_columns, trace

from crecsearch.testing.worlds import G73, P73

SRC = ScannedSource()
FIX = Path(__file__).parent / "fixtures"
P35, G35 = "GPO-CRECB-1935-pt4-v79", "GPO-CRECB-1935-pt4-v79-6-2"


def _raw(era: str, package: str, granule: str) -> RawUnit:
    """A real scanned unit as the indexer keeps it (fixtures/CRECB-1873, CRECB-1935)."""
    s = json.loads((FIX / era / f"{granule}.summary.json").read_text())
    p = json.loads((FIX / era / "package-summary.json").read_text())
    fields = {f["name"]: f["value"] for f in p["fields"]}
    s["_package"] = {"volume": fields["volume"], "congress": p["congress"], "session": p["session"]}
    return RawUnit(UnitRef("CRECB-scanned", package, granule), s,
                   (FIX / era / f"{granule}.pdf.txt").read_bytes())


def raw73() -> RawUnit:
    return _raw("CRECB-1873", P73, G73)


def raw35() -> RawUnit:
    return _raw("CRECB-1935", P35, G35)


def cfg(**settings) -> Config:
    c = Config(sqlite3.connect(":memory:", check_same_thread=False))
    for k, v in settings.items():
        c.set(k, v)
    return c


# ---- ocr: what the viewer needs to know about cuts and drops ---------------------------------
def test_edge_marks_say_why_each_line_is_dropped():
    lines = ["•", "4 CONGRESSIONAL RECORD. MARCH 6,", "text of the page", "more text",
             "LXXIX--255", "~"]
    assert ocr.edge_marks(lines, "4") == {0: "debris", 1: "running head", 4: "signature mark",
                                         5: "debris"}
    assert ocr.edge_marks(["12", "body"], "12") == {0: "page number"}
    assert ocr.edge_marks(["12", "body"], None) == {}


def test_trim_reports_where_the_units_text_begins_and_stops():
    raw = raw73()
    text = raw.html.decode()
    cut = ocr.trim(text, "senate", date(1873, 3, 6))
    pages = text.split("\f")
    begin_page, begin_line = cut.begin
    assert pages[begin_page].split("\n")[begin_line].strip().upper().startswith("IN THE SENATE")
    if cut.stop is not None:
        assert cut.end_found and cut.stop[0] == cut.end_page


# ---- the trace -------------------------------------------------------------------------------
@pytest.mark.parametrize("make", [raw73, raw35])
def test_kept_and_dropped_lines_are_exactly_the_trimmed_text(make):
    raw = make()
    t = trace(raw, SRC, cfg())
    own = SRC._read(raw, SRC._title_and_chamber(raw.summary)[1], date.fromisoformat(t.date))
    trimmed = ocr._strip_controls(own.cut.text).split("\f")
    assert len(t.pages) == len(trimmed) == own.n_pages
    for page, want in zip(t.pages, trimmed):
        got = [ln.text for ln in page.lines if ln.status in ("kept", "dropped")]
        assert got == (want.split("\n") if want else [])
        assert page.printed == own.numbers[page.index]


@pytest.mark.parametrize("make", [raw73, raw35])
def test_chunks_are_the_passages_split_makes(make):
    raw = make()
    t = trace(raw, SRC, cfg())
    unit = SRC.parse(raw)
    want = [p for _, ps in SRC.split(unit, raw, cfg()) for p in ps]
    assert t.chunks_from == "current code" and t.drift is None and t.error is None
    assert [c.text for c in t.chunks] == [p.text for p in want]
    assert [c.citation for c in t.chunks] == [p.citation for p in want]
    assert all(c.pdf_start is not None for c in t.chunks)
    _check_placed(t)
    # a passage's first part is on the PDF page of its printed first page (nearly always: a
    # passage starting with a page's last words can be cited from the page before)
    same = sum(t.pages[c.pdf_start].printed == c.page_start for c in t.chunks)
    assert same >= 0.9 * len(t.chunks)


def _words(text: str) -> list[str]:
    import re

    return re.findall(r"[0-9a-z]+", text.lower())


def _check_placed(t) -> None:
    """Every passage found in the OCR lines, split into parts page by page with no word lost,
    listed on each page it has words on, and named by the lines its words are on."""
    assert t.chunks and sum(c.aligned for c in t.chunks) >= 0.99 * len(t.chunks)
    for c in t.chunks:
        if not c.aligned:  # (a table whose cells OCR ran together differently): its first page
            assert [part["page"] for part in c.parts] == [c.pdf_start]
            continue
        pages = [part["page"] for part in c.parts]
        assert pages == sorted(set(pages)) and pages[0] == c.pdf_start and pages[-1] == c.pdf_end
        assert _words(" ".join(part["text"] for part in c.parts)) == _words(c.text)
        for pg in pages:
            assert c.number in t.pages[pg].chunks
            assert any(c.number in ln.chunks for ln in t.pages[pg].lines)
    for p in t.pages:
        assert p.chunks == sorted(p.chunks)
        for ln in p.lines:
            assert not ln.chunks or ln.status == "kept"


def test_paragraph_pieces_cover_every_paragraph_in_order():
    raw = raw73()
    t = trace(raw, SRC, cfg())
    seen = [x.paragraph for p in t.pages for x in p.pieces if not x.continued]
    assert seen == sorted(seen) and seen == list(range(len(seen)))
    assert any(x.heading for p in t.pages for x in p.pieces)


def test_overlap_marks_paragraphs_repeated_from_the_passage_before():
    t = trace(raw73(), SRC, cfg(overlap_paragraphs="1"))
    overlapping = [c for c in t.chunks if c.overlap]
    assert overlapping
    for c in overlapping:
        prev = t.chunks[c.number - 1]
        assert prev.debate_id == c.debate_id
        assert prev.text.endswith(c.text[:c.overlap])
    assert all(c.overlap == 0 for c in trace(raw73(), SRC, cfg(overlap_paragraphs="0")).chunks)


def test_stored_passages_are_shown_and_drift_from_current_code_is_reported():
    raw = raw73()
    unit = SRC.parse(raw)
    current = SRC.split(unit, raw, cfg())
    same = trace(raw, SRC, cfg(), stored=current)
    assert same.chunks_from == "index" and same.drift is None
    d, ps = current[0]
    older = [(d, [replace(ps[0], text="older text")] + list(ps[1:]))] + current[1:]
    t = trace(raw, SRC, cfg(), stored=older)
    assert t.chunks[0].text == "older text"
    assert t.drift and "older code" in t.drift


def test_a_refused_unit_still_shows_its_lines_and_a_draft_of_its_passages():
    masthead = "CONGRESSIONAL RECORD\nPROCEEDINGS AND DEBATES OF THE SEVENTY-FOURTH CONGRESS\n" \
               "The Senate met at 12 o'clock meridian.\nMr. ROBINSON. Mr. President, I move that " \
               "the Senate proceed to the consideration of executive business."
    raw = RawUnit(raw73().ref, raw73().summary, masthead.encode())
    t = trace(raw, SRC, cfg(), stage="failed", error="refused")
    assert t.refused and t.error == "refused"
    assert t.chunks_from.startswith("current code (draft")
    assert t.chunks and t.chunks[0].pdf_start == 0
    assert t.pages[0].printed is None and t.pages[0].pieces


def test_hyphens_joined_and_kept_are_marked():
    t = trace(raw73(), SRC, cfg())
    kinds = {ln.hyphen for p in t.pages for ln in p.lines}
    assert {"joined", "soft"} & kinds
    assert all(ln.status == "kept" for p in t.pages for ln in p.lines if ln.hyphen)


def test_summary_and_json():
    t = trace(raw35(), SRC, cfg())
    s = t.summary
    assert s["pages"] == len(t.pages) and s["passages"] == len(t.chunks)
    assert s["passage_words"]["max"] <= 400
    assert set(s["joined_pages"]) <= set(range(len(t.pages)))
    json.dumps(t.to_json())


def test_a_text_source_unit_is_traced_without_ocr():
    from crecsearch.testing import factories as f

    raw = RawUnit(UnitRef("CREC", "PKG", "U1"), {"title": "A daily article"}, b"one\ntwo\fthree")

    class Plain:
        def parse(self, raw):
            return f.unit("U1")

        def split(self, unit, raw, cfg):
            return f.unit_with(unit, ["first passage", "second passage"])[1]

    t = trace(raw, Plain(), cfg())
    assert not t.scanned and len(t.pages) == 2 and len(t.chunks) == 2
    assert t.pages[0].chunks == [0, 1]


# ---- quality checks --------------------------------------------------------------------------
def test_joined_columns_heuristic():
    normal = ["a line of ordinary width here"] * 30
    assert joined_columns(normal) == (False, 0.0)
    joined = normal[:20] + ["a line of ordinary width here and another column beside it"] * 10
    looks, share = joined_columns(joined)
    assert looks and share == pytest.approx(10 / 30, abs=1e-3)
    assert joined_columns(joined[:15]) == (False, 0.0)  # too few lines to judge


def test_word_check_shapes_and_word_list():
    shape = WordCheck()
    assert shape.suspicious("req11") and shape.suspicious("·man's") and shape.suspicious("1l")
    for fine in ("1873.", "$5,000", "H.R.1234", "2d", "73d", "S.5", "(Mr.", "Grant", "to-day"):
        assert not shape.suspicious(fine), fine
    listed = WordCheck({"consider", "suggest", "carry", "stop", "the"})
    assert not listed.suspicious("considered") and not listed.suspicious("suggesting")
    assert not listed.suspicious("carried") and not listed.suspicious("stopped")
    assert listed.suspicious("tbe") and not listed.suspicious("Tbe")  # capitals: names pass
    listed.extra = {"tbe"}
    assert not listed.suspicious("tbe")


def test_leader_rows_are_not_garbled_words():
    from crecsearch.viewer.trace import _bad_spans

    assert _bad_spans("Grant __________ -------------Iberia ______ •", WordCheck()) == []


def test_load_words(tmp_path):
    p = tmp_path / "w.txt"
    p.write_text("Apple\nbanana\n")
    assert load_words(str(p)) == {"apple", "banana"}
    with pytest.raises(OSError):
        load_words(str(tmp_path / "missing"))


# ---- the catalog -----------------------------------------------------------------------------
@pytest.fixture
def home(tmp_path) -> Path:
    """An index holding the 1873 unit (indexed) and the 1935 unit (failed, raw kept)."""
    h = tmp_path / "CRECSearch"
    r73, r35 = raw73(), raw35()
    with Index(h) as idx:
        unit = SRC.parse(r73)
        dps = SRC.split(unit, r73, idx.config)
        n = sum(len(ps) for _, ps in dps)
        idx.add(unit, dps, np.zeros((n, 8), dtype=np.int8))
        idx.flush_shards()
    for r in (r73, r35):
        _write_raw(h, r)
    with Progress(h / PROGRESS_NAME) as pr:
        pr.add_listed("CRECB-scanned", date(1873, 1, 1), date(1935, 12, 31),
                      [(G73, P73, 1873), (r35.ref.granule_id, r35.ref.package_id, 1935)])
        pr.mark_indexed([("CRECB-scanned", G73)], passages=n)
        for _ in range(5):
            pr.mark_failure("CRECB-scanned", r35.ref.granule_id, "refused: pages unreadable")
    return h


def test_package_labels():
    assert package_label("GPO-CRECB-1935-pt4-v79") == "Volume 79, Part 4"
    assert package_label("GPO-CRECB-1945-pt8", 91) == "Volume 91, Part 8"
    assert package_label("GPO-CRECB-1945-pt8") == "Part 8"
    assert package_label("STATUTE-36") == "Volume 36"
    assert package_label("CREC-2005-03-04") == "Daily issue 2005-03-04"


def test_tree_follows_source_year_part_day(home):
    cat = Catalog(home)
    assert cat.sources() == [{"source": "CRECB-scanned", "units": 2, "indexed": 1, "failed": 1}]
    assert [y["year"] for y in cat.years("CRECB-scanned")] == [1873, 1935]
    parts = cat.packages("CRECB-scanned", 1935)
    assert parts == [{"package_id": "GPO-CRECB-1935-pt4-v79", "label": "Volume 79, Part 4",
                      "units": 1, "indexed": 0, "failed": 1}]
    (failed,) = cat.units("CRECB-scanned", "GPO-CRECB-1935-pt4-v79")
    assert failed["stage"] == "failed" and failed["error"].startswith("refused")
    assert failed["date"] == "1935-03-19" and failed["chamber"] == "house"
    (ok,) = cat.units("CRECB-scanned", P73)
    assert ok["stage"] == "indexed" and ok["passages"] > 0 and ok["date"] == "1873-03-06"
    cat.close()


def test_find_by_passage_unit_citation_and_date(home):
    cat = Catalog(home)
    stored = cat.stored("CRECB-scanned", G73)
    p = stored[0][1][0]
    for q in (p.passage_id, stored[0][0].debate_id, G73, "1873-03-06",
              f"1 Cong. Rec. {p.page_start}"):
        assert [h["unit_id"] for h in cat.find(q)] == [G73], q
    assert [h["unit_id"] for h in cat.find(G35)] == [G35]
    assert cat.find("nothing like this") == []
    assert cat.random(stage="failed")["unit_id"] == G35
    assert cat.stored("CRECB-scanned", G35) is None
    cat.close()


def test_catalog_needs_an_index(tmp_path):
    with pytest.raises(FileNotFoundError):
        Catalog(tmp_path)


# ---- the PDF cache ---------------------------------------------------------------------------
URL = f"https://www.govinfo.gov/content/pkg/{P73}/pdf/{G73}.pdf"


def test_pdf_cache_downloads_once_and_refuses_other_hosts(tmp_path):
    calls = []
    pdf = make_pdf(["page one", "page two"])
    cache = PdfCache(tmp_path, download=lambda u: calls.append(u) or pdf)
    assert cache.get(URL) == pdf and cache.get(URL) == pdf
    assert calls == [URL]
    for bad in ("https://api.govinfo.gov/packages/x/pdf", "http://www.govinfo.gov/x.pdf",
                "https://example.com/x.pdf"):
        with pytest.raises(ValueError):
            cache.get(bad)


def test_pdf_cache_keeps_to_its_size(tmp_path):
    big = b"%PDF" + b"x" * 700_000
    cache = PdfCache(tmp_path, limit_mb=1, download=lambda u: big)
    cache.get(URL)
    cache.get(URL.replace(".pdf", "-b.pdf"))
    assert len(list(tmp_path.glob("*.pdf"))) == 1  # the older one went


@pytest.mark.skipif(not can_render(), reason="pypdfium2/pillow not installed")
def test_page_png(tmp_path):
    cache = PdfCache(tmp_path, download=lambda u: make_pdf(["page one", "page two"]))
    png = cache.page_png(URL, 1, width=300)
    assert png.startswith(b"\x89PNG")
    with pytest.raises(IndexError):
        cache.page_png(URL, 5)


# ---- the server ------------------------------------------------------------------------------
@pytest.fixture
def served(home, tmp_path):
    cat = Catalog(home)
    pdfs = PdfCache(tmp_path / "cache", download=lambda u: make_pdf(["p"] * 20))
    server = make_server(Viewer(cat, DEFAULT_REGISTRY, cfg(), pdfs), 0)
    t = threading.Thread(target=server.serve_forever, daemon=True)
    t.start()
    base = f"http://127.0.0.1:{server.server_address[1]}"
    yield base
    server.shutdown()
    server.server_close()
    cat.close()


def get(url: str):
    try:
        with urllib.request.urlopen(url) as r:
            return r.status, r.headers["Content-Type"], r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.headers["Content-Type"], e.read()


def test_the_page_is_never_cached(served):
    """An updated viewer must not run an hour-old copy of the page against its new API."""
    with urllib.request.urlopen(served + "/") as r:
        assert r.headers["Cache-Control"] == "no-store"


def test_server_page_and_api(served):
    code, ctype, body = get(served + "/")
    assert code == 200 and ctype.startswith("text/html") and b"crecsearch inspect" in body
    assert json.loads(get(served + "/api/sources")[2])[0]["source"] == "CRECB-scanned"
    years = json.loads(get(served + "/api/years?source=CRECB-scanned")[2])
    assert [y["year"] for y in years] == [1873, 1935]
    unit = json.loads(get(served + f"/api/unit?source=CRECB-scanned&unit={G73}")[2])
    assert unit["chunks_from"] == "index" and unit["pages"] and unit["chunks"]
    failed = json.loads(get(served + "/api/unit?source=CRECB-scanned&unit=GPO-CRECB-1935-pt4-v79-6-2")[2])
    assert failed["stage"] == "failed" and failed["chunks_from"] == "current code"
    code, ctype, body = get(served + f"/pdf?source=CRECB-scanned&unit={G73}")
    assert code == 200 and body.startswith(b"%PDF")
    code, _, body = get(served + "/api/unit?source=CRECB-scanned&unit=nope")
    assert code == 404 and "no unit" in json.loads(body)["error"]
    assert get(served + "/nothing")[0] == 404


@pytest.mark.skipif(not can_render(), reason="pypdfium2/pillow not installed")
def test_server_page_image(served):
    code, ctype, body = get(served + f"/page.png?source=CRECB-scanned&unit={G73}&page=2")
    assert code == 200 and ctype == "image/png" and body.startswith(b"\x89PNG")


# ---- the command -----------------------------------------------------------------------------
def test_inspect_command_opens_the_page(home, capsys):
    opened, served = [], []
    deps = Deps(env={}, open_url=opened.append, serve=served.append)
    assert main(["inspect", "--home", str(home), "--port", "0", G73], deps) == 0
    out = capsys.readouterr().out
    assert len(opened) == 1 and opened[0].startswith("http://127.0.0.1:")
    assert opened[0].endswith(f"#CRECB-scanned/{G73}/1") and "read-only" in out
    assert len(served) == 1


def test_inspect_command_errors(home, tmp_path, capsys):
    deps = Deps(env={}, open_url=lambda u: None, serve=lambda s: None)
    assert main(["inspect", "--home", str(tmp_path / "none"), "--no-browser"], deps) == 1
    assert "no index" in capsys.readouterr().err
    assert main(["inspect", "--home", str(home), "--port", "0", "no-such-unit"], deps) == 1
    assert "Nothing found" in capsys.readouterr().err


# ---- the Globe -------------------------------------------------------------------------------
GLOBE_ID = "sim_congressional-globe_1852-02-25_24_40"


_VOCAB = ("tariff wool railroad lands bounty pension canal harbor mail coinage territory treaty "
          "militia lighthouse revenue customs patent survey claim debt").split()


def _sentence(k: int, j: int) -> str:
    """Sentences that differ in more than their numbers, like real debate."""
    w = [_VOCAB[(k * 7 + j * 3 + i) % len(_VOCAB)] for i in range(4)]
    return (f"Mr. SMITH said the {w[0]} and {w[1]} clauses, numbers {k}a{j} {k}b{j} and {k}c{j}, "
            f"touch the {w[2]} {w[3]} question.")


def globe_raw() -> RawUnit:
    """A Globe issue: a title leaf (no page number: left out), then pages 633-636 whose heads
    give the page, date and session, each with a stray head line at the top of its text."""
    texts = ["THE CONGRESSIONAL GLOBE"]
    info = [{"leaf": 0, "ia": "", "head": [], "columns": 1, "words": 3, "dropped": 0}]
    for k in range(4):
        body = ["THE CONGRESSIONAL GLOBE."] + (["IN SENATE."] if k == 0 else []) + \
            [_sentence(k, j) for j in range(40)]
        texts.append("\n".join(body))
        info.append({"leaf": k + 1, "ia": str(633 + k), "columns": 2, "words": 600, "dropped": 2,
                     "head": [f"{633 + k}", "THE CONGRESSIONAL GLOBE.", "Feb. 25,", "1852."]})
    summary = {"identifier": GLOBE_ID, "title": "The Congressional Globe 1852-02-25: Vol 24 Iss 40",
               "date": "1852-02-25", "year": "1852", "volume": "24", "pages": info}
    return RawUnit(UnitRef("globe", GLOBE_ID, GLOBE_ID), summary, "\f".join(texts).encode())


def test_globe_passages_are_placed_on_their_own_leaves():
    from crecsearch.sources.globe import GlobeSource

    src = GlobeSource()
    t = trace(globe_raw(), src, cfg())
    assert t.scan == "archive" and t.date == "1852-02-25" and t.chunks_from == "current code"
    assert [p.printed for p in t.pages] == [None, "633", "634", "635", "636"]
    assert t.pages[0].label == "left out" and {ln.status for ln in t.pages[0].lines} == {"cut-before"}
    assert "32d Cong., 1st Sess." in t.pages[1].label and "1852-02-25" in t.pages[1].label
    p1 = t.pages[1].lines
    assert [ln.note for ln in p1[:5]] == ["running head (word boxes)"] * 4 + ["running head line"]
    _check_placed(t)
    assert len({c.pdf_start for c in t.chunks}) == 4  # passages start on every page, not page 1
    # each passage starts on the leaf its stored link names
    unit = src.parse(globe_raw())
    for c, p in zip(t.chunks, [p for _, ps in src.split(unit, globe_raw(), cfg()) for p in ps]):
        assert p.pdf_url.endswith(f"/page/n{c.pdf_start}/mode/1up")


def test_head_and_page_json():
    t = trace(globe_raw(), DEFAULT_REGISTRY.get("globe"), cfg())
    head = t.head_json()
    assert "lines" not in head["pages"][1] and "text" not in head["chunks"][0]
    page = t.page_json(2)
    assert page["index"] == 2 and page["lines"] and page["pieces"]
    assert {part["chunk"] for part in page["parts"]} == set(t.pages[2].chunks)
    assert all(part["page"] == 2 for part in page["parts"])
    json.dumps(head), json.dumps(page)


def test_statute_xml_is_shown_as_text():
    from crecsearch.testing import factories as f

    raw = RawUnit(UnitRef("statutes", "STATUTE-68", "STATUTE-68-PgA1"), {"title": "x"},
                  b"<pLaw><heading>AN ACT</heading><section><num>Sec. 1.</num>That the &amp; "
                  b"board shall</section></pLaw>")

    class Plain:
        def parse(self, raw):
            return f.unit("STATUTE-68-PgA1")

        def split(self, unit, raw, cfg):
            return f.unit_with(unit, ["That the board shall"])[1]

    t = trace(raw, Plain(), cfg())
    text = "\n".join(ln.text for ln in t.pages[0].lines)
    assert "<" not in text and "AN ACT" in text and "That the & board shall" in text


@pytest.fixture
def globe_home(tmp_path) -> Path:
    from crecsearch.sources.globe import GlobeSource

    h = tmp_path / "CRECSearch"
    raw = globe_raw()
    src = GlobeSource()
    with Index(h) as idx:
        unit = src.parse(raw)
        unit = replace(unit, date=date(1852, 2, 20))  # an OCR-read first date, not the issue's
        dps = src.split(unit, raw, idx.config)
        n = sum(len(ps) for _, ps in dps)
        idx.add(unit, dps, np.zeros((n, 8), dtype=np.int8))
        idx.flush_shards()
    _write_raw(h, raw)
    return h


def test_globe_items_are_listed_by_their_issue_date_and_title(globe_home):
    cat = Catalog(globe_home)
    (part,) = cat.packages("globe", 1852)
    assert part["label"] == "The Congressional Globe 1852-02-25: Vol 24 Iss 40"
    (row,) = cat.units("globe", GLOBE_ID)
    assert row["date"] == "1852-02-25" and row["dates"] == ["1852-02-25", "1852-02-25"]
    cat.close()


def test_server_globe_page_and_leaf_image(globe_home, tmp_path):
    jpeg = b"\xff\xd8\xff\xe0 fake"
    fetched = []
    cat = Catalog(globe_home)
    pdfs = PdfCache(tmp_path / "cache", fetch=lambda u: fetched.append(u) or jpeg)
    server = make_server(Viewer(cat, DEFAULT_REGISTRY, cfg(), pdfs), 0)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{server.server_address[1]}"
    try:
        head = json.loads(get(base + f"/api/unit?source=globe&unit={GLOBE_ID}")[2])
        assert head["scan"] == "archive" and len(head["pages"]) == 5
        page = json.loads(get(base + f"/api/page?source=globe&unit={GLOBE_ID}&page=3")[2])
        assert page["parts"] and page["lines"]
        code, ctype, body = get(base + f"/page.png?source=globe&unit={GLOBE_ID}&page=3")
        assert code == 200 and ctype == "image/jpeg" and body == jpeg
        get(base + f"/page.png?source=globe&unit={GLOBE_ID}&page=3")
        assert fetched == [f"https://archive.org/download/{GLOBE_ID}/page/n3.jpg"]  # cached
        assert get(base + f"/pdf?source=globe&unit={GLOBE_ID}")[0] == 404
    finally:
        server.shutdown()
        server.server_close()
        cat.close()


# ---- the AI OCR trial: imported Globe units, pages from a local folder of PDFs ----------------
TRIAL_ID = "congress-32-session-1-part-1"
TRIAL_URL = f"https://www.congress.gov/congressional-globe/{TRIAL_ID}.pdf"


def trial_raw(source: str = "globe-dots") -> RawUnit:
    """globe_raw's pages as import_ocr.py writes them: session, Appendix and PDF link named."""
    g = globe_raw()
    summary = dict(g.summary, identifier=TRIAL_ID, title="Congressional Globe, 32th Congress, session 1, part 1",
                   date="1851-12-01", year="1851", volume="", session=[32, 1], appendix=False,
                   pdf_url=TRIAL_URL)
    return RawUnit(UnitRef(source, TRIAL_ID, TRIAL_ID), summary, g.html)


def test_an_imported_globe_unit_gets_the_leaf_trace_and_local_scans():
    src = DEFAULT_REGISTRY.get("globe-dots")
    t = trace(trial_raw(), src, cfg())
    assert t.scan == "local" and t.pdf_url == TRIAL_URL
    # the first leaf has no page number: kept, apart from the debates, by its place in the PDF
    assert [p.printed for p in t.pages] == ["[PDF p. 1]", "633", "634", "635", "636"]
    assert "32d Cong., 1st Sess." in t.pages[1].label
    _check_placed(t)
    assert len({c.pdf_start for c in t.chunks}) == 4  # placed by the #page= links


def test_an_imported_unit_made_of_other_scans_is_placed_by_its_own_pages():
    raw = trial_raw()
    for i, page in enumerate(raw.summary["pages"]):  # leaf numbers that are nothing like the PDF's
        page["link"] = f"https://archive.org/details/sim_globe_{i // 2}/page/n{40 + i}"
    raw.summary["pdf_url"] = "https://archive.org/details/sim_globe_0"
    t = trace(raw, DEFAULT_REGISTRY.get("globe-dots"), cfg())
    assert t.scan == "local"
    _check_placed(t)
    assert len({c.pdf_start for c in t.chunks}) == 4


@pytest.fixture
def trial_home(tmp_path) -> Path:
    h = tmp_path / "CRECSearch-ocrtest"
    raw = trial_raw()
    _write_raw(h, raw)
    with Progress(h / PROGRESS_NAME) as p:
        p.add_listed("globe-dots", date(1851, 1, 1), date(1851, 12, 31), [(TRIAL_ID, TRIAL_ID, 1851)])
        p.mark_downloaded("globe-dots", TRIAL_ID)
    return h


@pytest.mark.skipif(not can_render(), reason="needs pypdfium2 and pillow")
def test_server_draws_imported_pages_from_the_local_pdf_folder(trial_home, tmp_path):
    pdfs_dir = tmp_path / "globe-pdfs"
    pdfs_dir.mkdir()
    (pdfs_dir / f"{TRIAL_ID}.pdf").write_bytes(make_pdf(["p"] * 5))
    cat = Catalog(trial_home)
    pdfs = PdfCache(tmp_path / "cache", local=pdfs_dir,
                    download=lambda u: pytest.fail("never downloaded"))
    server = make_server(Viewer(cat, DEFAULT_REGISTRY, cfg(), pdfs), 0)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{server.server_address[1]}"
    try:
        head = json.loads(get(base + f"/api/unit?source=globe-dots&unit={TRIAL_ID}")[2])
        assert head["scan"] == "local" and len(head["pages"]) == 5
        code, ctype, body = get(base + f"/page.png?source=globe-dots&unit={TRIAL_ID}&page=3&width=300")
        assert code == 200 and ctype == "image/png" and body[:4] == b"\x89PNG"
        assert get(base + f"/page.png?source=globe-dots&unit={TRIAL_ID}&page=9")[0] == 404
    finally:
        server.shutdown()
        server.server_close()
        cat.close()


def test_local_pdfs_only_from_the_folder(tmp_path):
    pdfs_dir = tmp_path / "globe-pdfs"
    pdfs_dir.mkdir()
    (tmp_path / "secret.pdf").write_bytes(make_pdf(["p"]))
    cache = PdfCache(tmp_path / "cache", local=pdfs_dir)
    for bad in ("../secret", "/etc/passwd", "a/b", ""):
        with pytest.raises(ValueError):
            cache.local_path(bad)
    with pytest.raises(FileNotFoundError, match="globe-pdfs"):
        cache.local_path("congress-33-session-1-part-1")
    with pytest.raises(ValueError, match="--pdfs"):
        PdfCache(tmp_path / "cache").local_path("congress-33-session-1-part-1")


def test_inspect_takes_a_pdf_folder(trial_home, tmp_path, capsys):
    served = []
    deps = Deps(env={}, open_url=lambda u: None, serve=served.append)
    (tmp_path / "globe-pdfs").mkdir()
    assert main(["inspect", "--home", str(trial_home), "--port", "0", "--no-browser",
                 "--pdfs", str(tmp_path / "globe-pdfs")], deps) == 0
    assert served[0].RequestHandlerClass.viewer.pdfs.local == tmp_path / "globe-pdfs"
    assert "globe-pdfs" in capsys.readouterr().out
    assert main(["inspect", "--home", str(trial_home), "--port", "0", "--no-browser",
                 "--pdfs", str(tmp_path / "none")], deps) == 1


# ---- Compare: the same printed page from each model and Internet Archive ----------------------
def _trial_unit(source: str, leaves: int | None = None) -> RawUnit:
    raw = trial_raw(source)
    if leaves is None:
        return raw
    summary = dict(raw.summary, pages=raw.summary["pages"][:leaves])
    texts = raw.html.decode().split("\f")[:leaves]
    return RawUnit(raw.ref, summary, "\f".join(texts).encode())


@pytest.fixture
def compare_homes(tmp_path, globe_home) -> tuple[Path, Path]:
    h = tmp_path / "CRECSearch-ocrtest"
    with Progress(h / PROGRESS_NAME) as p:
        for source, leaves in (("globe-paddle", None), ("globe-dots", 4)):  # dots lacks page 636
            _write_raw(h, _trial_unit(source, leaves))
            p.add_listed(source, date(1851, 1, 1), date(1851, 12, 31), [(TRIAL_ID, TRIAL_ID, 1851)])
            p.mark_downloaded(source, TRIAL_ID)
    return h, globe_home


def _comparer(compare_homes, tmp_path):
    from crecsearch.viewer.compare import Comparer

    h, ia = compare_homes
    main_v = Viewer(Catalog(h), DEFAULT_REGISTRY, cfg(), PdfCache(tmp_path / "c1"))
    ia_v = Viewer(Catalog(ia), DEFAULT_REGISTRY, cfg(), PdfCache(tmp_path / "c2"))
    return Comparer(main_v, ia_v)


def test_compare_lines_up_the_same_pdf_page_and_ia_by_printed_page(compare_homes, tmp_path):
    from crecsearch.viewer.compare import Anchor

    cmp = _comparer(compare_homes, tmp_path)
    assert cmp.anchors() == [Anchor(TRIAL_ID, n) for n in range(5)]
    got = cmp.compare(Anchor(TRIAL_ID, 2))
    assert got["label"] == f"{TRIAL_ID}, PDF page 3 · Cong. Globe, 32d Cong., 1st Sess. 634"
    assert [c["source"] for c in got["columns"]] == ["globe-paddle", "globe-dots", "globe"]
    for c in got["columns"]:
        assert c["leaf"] == 2 and c["lines"] and 0 <= c["garbled"] <= 1
        assert c["reads"] == "Cong. Globe, 32d Cong., 1st Sess. 634"
    assert got["columns"][2]["unit_id"] == GLOBE_ID
    assert got["scan"] == f"/page.png?source=globe-paddle&unit={TRIAL_ID}&page=2"
    assert got["prev"] == f"{TRIAL_ID}:1" and got["next"] == f"{TRIAL_ID}:3"
    # dots stopped after 4 pages: its column says so; the others still show
    last = cmp.compare(Anchor.parse(f"{TRIAL_ID}:4"))
    assert last["columns"][1]["missing"] and "no output" in last["columns"][1]["why"]
    assert not last["columns"][0].get("missing") and last["next"] is None


def test_a_page_the_models_number_differently_still_lines_up(compare_homes, tmp_path):
    from crecsearch.viewer.compare import Anchor

    h, ia = compare_homes
    raw = _trial_unit("globe-dots", 4)
    info = [dict(p) for p in raw.summary["pages"]]
    info[2]["head"] = ["THE CONGRESSIONAL GLOBE.", "Feb. 25,", "1852."]  # dots missed "634"
    _write_raw(h, RawUnit(raw.ref, dict(raw.summary, pages=info), raw.html))
    got = _comparer((h, ia), tmp_path).compare(Anchor(TRIAL_ID, 2))
    cols = {c["source"]: c for c in got["columns"]}
    assert not cols["globe-dots"].get("missing") and cols["globe-dots"]["leaf"] == 2
    # Internet Archive still found by the page the other model read
    assert cols["globe"]["reads"] == "Cong. Globe, 32d Cong., 1st Sess. 634"


def test_compare_without_internet_archive_and_title_leaves(compare_homes, tmp_path):
    from crecsearch.viewer.compare import Anchor, Comparer, PageKey

    h, _ = compare_homes
    cmp = Comparer(Viewer(Catalog(h), DEFAULT_REGISTRY, cfg(), PdfCache(tmp_path / "c1")), None)
    assert cmp.key_of("globe-dots", TRIAL_ID, 1) == PageKey((32, 1), False, 633)
    got = cmp.compare(Anchor(TRIAL_ID, 0))  # the title leaf has no page number
    assert [c["source"] for c in got["columns"]] == ["globe-paddle", "globe-dots"]
    assert got["label"].endswith("no page number read") and got["prev"] is None
    with pytest.raises(ValueError):
        Anchor.parse("nonsense")


def test_compare_tells_why_ia_has_nothing(compare_homes, tmp_path):
    from crecsearch.viewer.compare import Anchor

    got = _comparer(compare_homes, tmp_path).compare(Anchor(TRIAL_ID, 0))
    assert got["columns"][-1]["missing"] and "no model read a page number" in got["columns"][-1]["why"]


def test_server_compare_api(compare_homes, tmp_path):
    cmp = _comparer(compare_homes, tmp_path)
    server = make_server(cmp.viewer, 0, compare=cmp)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{server.server_address[1]}"
    try:
        info = json.loads(get(base + "/api/info")[2])
        assert info["compare"] is True
        code, _, body = get(base + f"/api/compare?source=globe-dots&unit={TRIAL_ID}&page=2")
        got = json.loads(body)
        assert code == 200 and got["key"] == f"{TRIAL_ID}:2" and len(got["columns"]) == 3
        got = json.loads(get(base + f"/api/compare?key={TRIAL_ID}:3")[2])
        assert got["key"] == f"{TRIAL_ID}:3"
        assert get(base + "/api/compare?key=bad")[0] == 404
        assert get(base + "/api/compare?key=no-such-pdf:1")[0] == 404
    finally:
        server.shutdown()
        server.server_close()


def test_inspect_compare_option(compare_homes, capsys):
    h, ia = compare_homes
    served = []
    deps = Deps(env={}, open_url=lambda u: None, serve=served.append)
    assert main(["inspect", "--home", str(h), "--port", "0", "--no-browser", "--compare", str(ia)], deps) == 0
    cmp = served[0].RequestHandlerClass.viewer.compare
    assert cmp is not None and cmp.ia is not None
    assert "Compare view" in capsys.readouterr().out
    assert main(["inspect", "--home", str(h), "--port", "0", "--no-browser",
                 "--compare", str(h.parent / "none")], deps) == 1
