"""scripts/import_ocr.py: the AI OCR trial's page JSON into a test index home."""
from __future__ import annotations

import importlib.util
import json
import sqlite3
import sys
from pathlib import Path

import pytest

from crecsearch.config import Config
from crecsearch.indexer import _read_raw
from crecsearch.sources import UnitRef, get

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
spec = importlib.util.spec_from_file_location("import_ocr", SCRIPTS / "import_ocr.py")
imp = importlib.util.module_from_spec(spec)
sys.modules["import_ocr"] = imp
spec.loader.exec_module(imp)

SPEECH = ("Mr. SMITH said that the bill for the relief of the settlers upon the public lands "
          "ought to pass, for the reasons which he had stated to the Senate at some length. ")


@pytest.mark.parametrize("stem,want", [
    ("congress-33-session-1-part-1", (33, 1, 1, False)),
    ("congress-25-session-2", (25, 2, None, False)),
    ("congress-33-session-1-appendix", (33, 1, None, True)),
    ("congress-33-session-1-appendix-part-2", (33, 1, 2, True)),
    ("congress-33-session-1-part-3-appendix", (33, 1, 3, True)),
    ("congress-30-session-1-debates", (30, 1, None, False)),  # where the plain name is the Appendix
    ("congress-35-special-session", (35, 0, None, False)),
    ("congress-35-senate-special-session-1", (35, 0, None, False)),
    # Congress.gov's own names, as downloaded; the 41st and 42d sat after their first sessions
    ("congress-39-SenateSpecialSession1", (39, 0, None, False)),
    ("congress-35-SenateSpecialSession2", (35, 0, None, False)),
    ("congress-41-SenateSpecialSession1", (41, 0, None, False)),
    ("congress-35-SenateSpecialSession3", None),
    ("congress-33-session-1-part-1 (1)", None),
    ("globe-index", None),
])
def test_file_names(stem, want):
    assert imp.parse_name(stem) == want


def test_page_record_puts_header_blocks_in_the_head_and_drops_footers():
    page = {"blocks": [
        {"label": "header", "bbox": [0, 0, 1, 1], "text": "633 THE CONGRESSIONAL GLOBE. February 25,"},
        {"label": "header", "bbox": [0, 0, 1, 1], "text": "1854."},
        {"label": "title", "bbox": [0, 0, 1, 1], "text": "IN SENATE."},
        {"label": "text", "bbox": [0, 0, 1, 1], "text": "Mr. CLAY said that the"},
        {"label": "text", "bbox": [0, 0, 1, 1], "text": "bill ought to pass."},
        {"label": "text", "bbox": [0, 0, 1, 1], "text": "Mr. CASS replied."},
        {"label": "footer", "bbox": [0, 0, 1, 1], "text": "40"},
    ]}
    head, body = imp.page_record(page)
    # a page number at either end of a head line stands on its own (the Globe reads it so)
    assert head == ["633", "THE CONGRESSIONAL GLOBE. February 25,", "1854."]
    # blocks are paragraphs, but a block ending mid-sentence runs on into a lower-case next one
    assert body == "IN SENATE.\n\nMr. CLAY said that the\nbill ought to pass.\n\nMr. CASS replied."
    assert "40" not in body


def _write_pages(out: Path, stem: str, engine: str, pages: dict[int, dict]) -> None:
    d = out / stem / engine
    d.mkdir(parents=True, exist_ok=True)
    for n, page in pages.items():
        (d / f"p{n:04d}.json").write_text(json.dumps({"page": n, "seconds": 2.0, **page}))


def _globe_page(number: int) -> dict:
    return {"blocks": [{"label": "header", "bbox": [0, 0, 1, 1], "text": f"{number}"},
                       {"label": "header", "bbox": [0, 0, 1, 1], "text": "THE CONGRESSIONAL GLOBE."},
                       {"label": "header", "bbox": [0, 0, 1, 1], "text": "Feb. 27, 1863."},
                       {"label": "text", "bbox": [0, 0, 1, 1], "text": SPEECH * 30}]}


def test_import_writes_downloaded_units_that_parse_with_the_session_from_the_name(tmp_path):
    out, home = tmp_path / "out", tmp_path / "home"
    stem = "congress-37-session-3-part-1"
    # page 3 failed on Colab: the unit still has a leaf for it, so leaves stay PDF pages
    _write_pages(out, stem, "paddle", {1: _globe_page(1301), 2: _globe_page(1302),
                                       4: _globe_page(1304), 5: _globe_page(1305)})
    _write_pages(out, "not-a-globe-file", "paddle", {1: _globe_page(1)})
    rows, refused = imp.import_engine(out, "paddle", home)
    assert refused == ["not-a-globe-file"]
    (row,) = rows
    assert row["file"] == stem and row["pages"] == 5 and row["ocr_pages"] == 4
    assert row["seconds_per_page"] == 2.0
    con = sqlite3.connect(home / "progress.db")
    assert con.execute("SELECT source, unit_id, package_id, year, stage FROM units").fetchall() == [
        ("globe-paddle", stem, stem, 1862, "downloaded")]
    raw = _read_raw(home, UnitRef("globe-paddle", stem, stem))
    assert raw.summary["session"] == [37, 3] and raw.summary["appendix"] is False
    assert raw.summary["pdf_url"] == f"https://www.congress.gov/congressional-globe/{stem}.pdf"
    assert len(raw.summary["pages"]) == 5 and len(raw.html.decode().split("\f")) == 5
    src = get("globe-paddle")
    unit = src.parse(raw)
    passages = [p for _, ps in src.split(unit, raw, Config(sqlite3.connect(":memory:"))) for p in ps]
    assert passages and all(p.citation.startswith("Cong. Globe, 37th Cong., 3d Sess. 130")
                            for p in passages)
    assert row["numbered_pages"] == 4 and 0 <= row["garbled_share"] < 0.5
    # running it again changes nothing and keeps one unit
    imp.import_engine(out, "paddle", home)
    assert con.execute("SELECT count(*) FROM units").fetchone() == (1,)


def test_the_summary_estimates_the_full_globe(tmp_path):
    out, home = tmp_path / "out", tmp_path / "home"
    _write_pages(out, "congress-37-session-3-part-1", "dots", {1: _globe_page(1301)})
    rows, _ = imp.import_engine(out, "dots", home)
    line = imp.estimate(rows, units_per_hour=2.0, pages=115_000)
    # 2 s a page, 115,000 pages: ~63.9 hours, 2 units an hour at $0.10 a unit
    assert line["hours"] == pytest.approx(63.9, abs=0.1)
    assert line["dollars"] == pytest.approx(12.78, abs=0.01)


def test_every_block_box_is_kept_with_where_its_text_sits_in_the_page_text():
    page = {"width": 2000, "height": 3000, "blocks": [
        {"label": "header", "bbox": [10, 5, 900, 40], "text": "633 THE CONGRESSIONAL GLOBE."},
        {"label": "text", "bbox": [10, 50, 900, 800], "text": "Mr. CLAY said that the", "group": 4},
        {"label": "text", "bbox": [1000, 50, 1900, 800], "text": "", "group": 4},  # merged away
        {"label": "text", "bbox": [1000, 820, 1900, 900], "text": "bill ought to pass."},
        {"label": "footer", "bbox": [900, 2950, 1000, 2990], "text": "40"},
    ]}
    head, body, boxes = imp.page_layout(page)
    assert (head, body) == imp.page_record(page)
    assert [b["label"] for b in boxes] == ["header", "text", "text", "text", "footer"]
    assert boxes[0]["span"] is None and boxes[0]["bbox"] == [10, 5, 900, 40]
    s, e = boxes[1]["span"]
    assert body[s:e] == "Mr. CLAY said that the" and boxes[1]["group"] == 4
    assert boxes[2]["span"] is None and boxes[2]["group"] == 4
    s, e = boxes[3]["span"]
    assert body[s:e] == "bill ought to pass."


def test_the_unit_keeps_each_pages_boxes_and_size(tmp_path):
    out, home = tmp_path / "out", tmp_path / "home"
    stem = "congress-37-session-3-part-1"
    page = _globe_page(1301)
    page.update(width=2000, height=3000)
    _write_pages(out, stem, "paddle", {1: page})
    imp.import_engine(out, "paddle", home)
    raw = _read_raw(home, UnitRef("globe-paddle", stem, stem))
    leaf = raw.summary["pages"][0]
    assert leaf["size"] == [2000, 3000] and len(leaf["boxes"]) == 4
    text = raw.html.decode()
    s, e = leaf["boxes"][3]["span"]
    assert text[s:e].startswith("Mr. SMITH said")


def test_progress_bar_counts_the_pages(tmp_path, capsys):
    out, home = tmp_path / "out", tmp_path / "home"
    _write_pages(out, "congress-37-session-3-part-1", "paddle", {1: _globe_page(1301), 2: _globe_page(1302)})
    imp.import_engine(out, "paddle", home, progress=True)
    assert "2/2" in capsys.readouterr().err


def _page(*heads, text=SPEECH * 30):
    return {"blocks": [*({"label": "header", "bbox": [0, 0, 1, 1], "text": h} for h in heads),
                       {"label": "text", "bbox": [0, 0, 1, 1], "text": text}]}


def _passages(home, stem):
    raw = _read_raw(home, UnitRef("globe-paddle", stem, stem))
    src = get("globe-paddle")
    unit = src.parse(raw)
    return unit, src.split(unit, raw, Config(sqlite3.connect(":memory:")))


def test_roman_and_unnumbered_pages_are_kept_apart_from_the_debates(tmp_path):
    out, home, stem = tmp_path / "out", tmp_path / "home", "congress-31-session-1-part-2"
    globe = "THE CONGRESSIONAL GLOBE."
    pages = {1: _page(text="THE CONGRESSIONAL GLOBE: CONTAINING THE DEBATES AND PROCEEDINGS")}
    pages |= {n: _page(globe, r) for n, r in zip(range(2, 6), ("LXXVII", "LXXVIII", "LXXIX", "LXXX"))}
    pages |= {n: _page(str(1009 + n), globe, "May 21, 1850.") for n in range(6, 12)}
    _write_pages(out, stem, "paddle", pages)
    (row,), _ = imp.import_engine(out, "paddle", home)
    assert (row["numbered_pages"], row["index_pages"], row["unnumbered_pages"]) == (6, 4, 1)
    unit, debates = _passages(home, stem)
    assert unit.pages == ("1015", "1020")
    by = {}
    for d, ps in debates:
        by.setdefault(d.chamber, []).extend(ps)
    assert by["index"][0].citation == "Cong. Globe, 31st Cong., 1st Sess. LXXVII-LXXVIII (1850)" \
        or by["index"][0].citation == "Cong. Globe, 31st Cong., 1st Sess. LXXVII (1850)"
    assert by["index"][0].pdf_url.endswith(f"{stem}.pdf#page=2")
    (title,) = by["unnumbered"]
    assert title.citation == "Cong. Globe, 31st Cong., 1st Sess. [PDF p. 1] (1850)"
    rest = [p for ch, ps in by.items() if ch not in ("index", "unnumbered") for p in ps]
    assert rest and all(p.page_start.isdigit() for p in rest)
    assert len({d.debate_id for d, _ in debates}) == len(debates)


def test_a_special_session_after_a_regular_one_gets_its_own_days(tmp_path):
    out, home, stem = tmp_path / "out", tmp_path / "home", "congress-35-SenateSpecialSession2"
    pages = {n: _page(str(3050 + n), "THE CONGRESSIONAL GLOBE.", "June 15, 1858.") for n in range(1, 5)}
    _write_pages(out, stem, "paddle", pages)
    imp.import_engine(out, "paddle", home)
    unit, debates = _passages(home, stem)
    assert unit.date.isoformat() == "1858-06-15" and unit.year == 1858
    assert debates[0][1][0].citation.startswith("Cong. Globe, 35th Cong., Spec. Sess. 305")


def test_the_impeachment_supplement_is_cited_as_one(tmp_path):
    out, home, stem = tmp_path / "out", tmp_path / "home", "congress-40-session-2"
    pages = {n: _page(str(n), "SUPPLEMENT TO" if n % 2 else "THE CONGRESSIONAL GLOBE.",
                      text=("MONDAY, March 30, 1868.\n\n" if n == 2 else "") + SPEECH * 30)
             for n in range(1, 11)}
    _write_pages(out, stem, "paddle", pages)
    imp.import_engine(out, "paddle", home)
    unit, debates = _passages(home, stem)
    cites = [p.citation for _, ps in debates for p in ps]
    assert cites and all(c.startswith("Cong. Globe, 40th Cong., 2d Sess. Supp. ") and c.endswith("(1868)")
                         for c in cites)


def test_runs_of_dashes_and_dots_are_cut_and_spans_still_fit():
    page = {"blocks": [{"label": "text", "bbox": [0, 0, 1, 1],
                        "text": "For the clerk's office." + " -" * 3000 + " 1,500 00"},
                       {"label": "text", "bbox": [0, 0, 1, 1], "text": "- - - - - - - - -"},
                       {"label": "text", "bbox": [0, 0, 1, 1], "text": "For labor ...... 300 00"}]}
    _, body, boxes = imp.page_layout(page)
    assert body == "For the clerk's office ... 1,500 00\n\nFor labor ... 300 00"
    a, b = boxes[2]["span"]
    assert body[a:b] == "For labor ... 300 00"


def test_pages_from_other_scans_link_to_their_own(tmp_path):
    """A PDF put together from the Internet Archive's scans isn't on Congress.gov: its
    .sources.json names each page's scan, and the passages link there."""
    out, home, pdfs = tmp_path / "out", tmp_path / "home", tmp_path / "pdfs"
    stem = "congress-30-session-1-part-1"
    pdfs.mkdir()
    _write_pages(out, stem, "paddle", {n: _page(str(900 + n), "THE CONGRESSIONAL GLOBE.", "June 15, 1848.")
                                       for n in range(1, 7)})
    scans = [f"https://archive.org/details/sim_globe_june-{k}/page/n{n}" for k, n in
             ((1, 7), (1, 8), (1, 9), (2, 0), (2, 1), (2, 2))]
    (pdfs / f"{stem}.sources.json").write_text(json.dumps({"pages": scans}))
    imp.import_engine(out, "paddle", home, pdfs=pdfs)
    unit, debates = _passages(home, stem)
    passages = [p for _, ps in debates for p in ps]
    assert unit.pdf_url == unit.details_url == "https://archive.org/details/sim_globe_june-1"
    links = [p.pdf_url for p in passages]
    assert links[0] == f"{scans[0]}/mode/1up" and links[-1] == f"{scans[5]}/mode/1up"
    assert set(links) <= {f"{x}/mode/1up" for x in scans}
    (pdfs / f"{stem}.sources.json").write_text(json.dumps({"pages": scans[:-1]}))
    with pytest.raises(SystemExit, match="names 5 pages; the PDF has 6"):
        imp.import_engine(out, "paddle", home, pdfs=pdfs)
    (pdfs / f"{stem}.sources.json").write_text(json.dumps({"pages": ["http://x.example/1"] * 6}))
    with pytest.raises(SystemExit, match="not a page of an Internet Archive"):
        imp.import_engine(out, "paddle", home, pdfs=pdfs)


def test_missing_pages_stop_a_pdf_and_resume_does_the_rest(tmp_path):
    out, home = tmp_path / "out", tmp_path / "home"
    a, b, c = "congress-37-session-1", "congress-37-session-3-part-1", "congress-38-session-1-part-1"
    for stem in (a, b):
        _write_pages(out, stem, "paddle", {n: _globe_page(1300 + n) for n in range(1, 6)})
    (out / b / "paddle" / "p0004.json").write_text("")  # a file Drive never finished
    expected, missing = {a: 5, b: 6, c: 3}, {}
    rows, _ = imp.import_engine(out, "paddle", home, expected=expected, missing=missing)
    assert [r["file"] for r in rows] == [a]
    assert missing == {b: "2 of 6 pages (4, 6)", c: "3 of 3 pages (1, 2, 3)"}
    _write_pages(out, b, "paddle", {4: _globe_page(1304), 6: _globe_page(1306)})
    _write_pages(out, c, "paddle", {n: _globe_page(n) for n in range(1, 4)})
    rows, _ = imp.import_engine(out, "paddle", home, expected=expected, missing=(missing := {}), resume=True)
    assert [r["file"] for r in rows] == [b, c] and not missing
