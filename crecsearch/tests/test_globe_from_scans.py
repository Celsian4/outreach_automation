"""scripts/globe_from_scans.py: one PDF for the Colab run out of the Internet Archive's scans."""
from __future__ import annotations

import importlib.util
import io
import json
import sys
from pathlib import Path

import pytest

pytest.importorskip("pypdfium2")
Image = pytest.importorskip("PIL.Image")
ImageDraw = pytest.importorskip("PIL.ImageDraw")
SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"


def _load(name):
    spec = importlib.util.spec_from_file_location(name, SCRIPTS / f"{name}.py")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


gs, ocr = _load("globe_from_scans"), _load("ocr_pdfs")


def film(strip: bool = True, border: int = 60, mark: int = 0):
    """A microfilm frame: black film round the page, and a strip of the facing page past the fold."""
    im = Image.new("L", (1000, 1300), 5)
    d = ImageDraw.Draw(im)
    if strip:
        d.rectangle([border, border, border + 40, 1300 - border], fill=215)
        for y in range(100, 1200, 20):
            d.line([border + 5, y, border + 35, y], fill=30, width=6)
    left = border + 60 if strip else border
    d.rectangle([left, border, 1000 - border, 1300 - border], fill=225)
    for y in range(120, 1200, 20):  # three columns of text
        for x in (left + 50, left + 320, left + 590):
            d.line([x, y, x + 230, y], fill=30, width=7)
    d.rectangle([left + 60, 90, left + 80 + 10 * mark, 100], fill=0)
    return im, (left, border, 1000 - border, 1300 - border)


@pytest.mark.parametrize("strip", [True, False])
def test_film_border_and_facing_page_are_cut_off(strip):
    im, page = film(strip)
    box = gs.page_box(im)
    assert all(abs(a - b) <= 12 for a, b in zip(box, page)), (box, page)


def test_a_clean_page_or_an_odd_one_is_left_whole():
    im = Image.new("L", (1000, 1300), 230)
    d = ImageDraw.Draw(im)
    for y in range(120, 1200, 20):
        for x in (60, 360, 660):
            d.line([x, y, x + 260, y], fill=30, width=7)
    assert gs.page_box(im) == (0, 0, 1000, 1300)
    assert gs.page_box(Image.new("L", (1000, 1300), 0)) == (0, 0, 1000, 1300)  # an unexposed frame


class Archive:
    """archive.org, as curl would see it."""

    def __init__(self, items):
        self.items, self.asked, self.cut = items, [], 0

    def __call__(self, url, path):
        self.asked.append(url)
        kind, _, rest = url.removeprefix("https://archive.org/").partition("/")
        item, _, name = rest.partition("/")
        data = self.items[item]
        if kind == "metadata":
            import hashlib
            path.write_text(json.dumps({"files": [
                {"name": f"{item}.pdf", "format": "Text PDF", "size": str(len(data["pdf"])),
                 "md5": hashlib.md5(data["pdf"]).hexdigest()}], "metadata": {"imagecount": str(data["n"])}}))
        elif name.endswith(".pdf"):
            body = data["pdf"]
            path.write_bytes(body[:50] if self.cut else body)
            self.cut = max(0, self.cut - 1)
        else:
            n = int(name.removeprefix("page/n").split("_")[0].split(".")[0])
            buf = io.BytesIO()
            film(mark=n)[0].save(buf, "JPEG")
            path.write_bytes(buf.getvalue()[:-40] if self.cut else buf.getvalue())
            self.cut = max(0, self.cut - 1)


def _gap():
    """Black film between two sheets, a sliver of the next page showing at its right edge."""
    im = Image.new("L", (1000, 1300), 8)
    im.paste(235, (840, 0, 1000, 1300))
    return im


def _pdf(pages, dark=(), gaps=()):
    buf = io.BytesIO()
    ims = [Image.new("L", (1000, 1300), 8) if k in dark else _gap() if k in gaps else film(mark=k)[0]
           for k in range(pages)]
    ims[0].save(buf, "PDF", save_all=True, append_images=ims[1:])
    return buf.getvalue()


@pytest.fixture
def archive(monkeypatch):
    a = Archive({"issue_1": {"pdf": _pdf(3), "n": 3}, "issue_2": {"pdf": _pdf(2), "n": 2},
                 "bound": {"pdf": b"", "n": 4}})
    monkeypatch.setattr(gs, "fetch", a)
    monkeypatch.setattr(gs, "PAUSE", 0)
    return a


def test_issues_become_one_pdf_the_ocr_reads_at_full_size(archive, tmp_path):
    archive.cut = 1  # the first download arrives cut short
    plan = {"congress-30-session-1-debates": ["issue_1", {"item": "issue_2", "skip": [0]}]}
    (tmp_path / "plan.json").write_text(json.dumps(plan))
    out = tmp_path / "pdfs"
    argv = [str(tmp_path / "plan.json"), str(out), "--cache", str(tmp_path / "cache"), "--width", "700"]
    assert gs.main(argv) == 0
    stem = "congress-30-session-1-debates"
    assert json.loads((out / f"{stem}.sources.json").read_text())["pages"] == [
        f"https://archive.org/details/{i}/page/n{n}" for i, n in
        (("issue_1", 0), ("issue_1", 1), ("issue_1", 2), ("issue_2", 1))]
    pdf = out / f"{stem}.pdf"
    assert ocr.page_count(pdf) == 4
    im = ocr.page_image(pdf, 3)
    assert im.width == 700 and im.mode == "L" and im.getpixel((3, 300)) > 150  # no film left
    asked = len(archive.asked)
    assert gs.main(argv) == 0 and len(archive.asked) == asked  # done already


def test_an_empty_frame_of_film_is_left_out(archive, tmp_path):
    archive.items["issue_3"] = {"pdf": _pdf(4, dark={3}), "n": 4}  # the reel's black end after the issue
    (tmp_path / "plan.json").write_text(json.dumps({"congress-30-session-1-debates": ["issue_3"]}))
    out = tmp_path / "pdfs"
    assert gs.main([str(tmp_path / "plan.json"), str(out), "--cache", str(tmp_path / "c"), "--width", "700"]) == 0
    got = json.loads((out / "congress-30-session-1-debates.sources.json").read_text())
    assert [x.rsplit("n", 1)[1] for x in got["pages"]] == ["0", "1", "2"]
    assert got["left_out_dark"] == ["issue_3 n3"]
    assert ocr.page_count(out / "congress-30-session-1-debates.pdf") == 3


def test_a_gap_between_sheets_with_a_sliver_of_page_is_left_out(archive, tmp_path):
    archive.items["issue_3"] = {"pdf": _pdf(4, gaps={2}), "n": 4}
    (tmp_path / "plan.json").write_text(json.dumps({"congress-30-session-1-debates": ["issue_3"]}))
    out = tmp_path / "pdfs"
    assert gs.main([str(tmp_path / "plan.json"), str(out), "--cache", str(tmp_path / "c"), "--width", "700"]) == 0
    got = json.loads((out / "congress-30-session-1-debates.sources.json").read_text())
    assert [x.rsplit("n", 1)[1] for x in got["pages"]] == ["0", "1", "3"]
    assert got["left_out_dark"] == ["issue_3 n2"]


def test_a_bound_volume_is_taken_page_by_page(archive, tmp_path):
    archive.cut = 1
    (tmp_path / "plan.json").write_text(json.dumps(
        {"congress-30-session-1-debates": [{"item": "bound", "images": True, "first": 1, "last": 3}]}))
    assert gs.main([str(tmp_path / "plan.json"), str(tmp_path / "pdfs"), "--cache", str(tmp_path / "c"),
                    "--width", "700"]) == 0
    got = json.loads((tmp_path / "pdfs" / "congress-30-session-1-debates.sources.json").read_text())["pages"]
    assert [x.rsplit("n", 1)[1] for x in got] == ["1", "2", "3"]


def test_a_name_the_import_cannot_read_is_refused_first(archive, tmp_path):
    (tmp_path / "plan.json").write_text(json.dumps({"globe volume 18": ["issue_1"]}))
    with pytest.raises(SystemExit, match="globe volume 18"):
        gs.main([str(tmp_path / "plan.json"), str(tmp_path / "pdfs"), "--cache", str(tmp_path / "c")])
    assert not archive.asked
