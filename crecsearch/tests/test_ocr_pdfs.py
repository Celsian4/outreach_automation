"""scripts/ocr_pdfs.py: PDF pages to labelled blocks, one JSON per page (Colab)."""
from __future__ import annotations

import importlib.util
import json
import sys
from pathlib import Path

import pytest
from PIL import Image

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
spec = importlib.util.spec_from_file_location("ocr_pdfs", SCRIPTS / "ocr_pdfs.py")
ocr = importlib.util.module_from_spec(spec)
sys.modules["ocr_pdfs"] = ocr
spec.loader.exec_module(ocr)


def _image_pdf(path: Path, pages: int, size=(1200, 1600)) -> Path:
    imgs = [Image.new("L", size, 255 - 20 * i) for i in range(pages)]
    imgs[0].save(path, "PDF", resolution=150, save_all=True, append_images=imgs[1:])
    return path


def _text_pdf(path: Path, lines: list[str]) -> Path:
    """A one-page PDF with real text (Helvetica), written by hand."""
    stream = "BT /F1 12 Tf 72 720 Td 14 TL " + " ".join(f"({x}) '" for x in lines) + " ET"
    objs = ["<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
            "/Resources << /Font << /F1 5 0 R >> >> >>",
            f"<< /Length {len(stream)} >>\nstream\n{stream}\nendstream",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    out, offsets = b"%PDF-1.4\n", []
    for i, body in enumerate(objs, 1):
        offsets.append(len(out))
        out += f"{i} 0 obj\n{body}\nendobj\n".encode()
    xref = len(out)
    out += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode()
    out += b"".join(f"{o:010d} 00000 n \n".encode() for o in offsets)
    out += f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()
    path.write_bytes(out)
    return path


# ---- labels ----------------------------------------------------------------------------------
def test_paddle_blocks_map_labels_and_put_a_top_page_number_in_the_head():
    res = {"res": {"parsing_res_list": [
        {"block_label": "number", "block_bbox": [900, 20, 980, 60], "block_content": "633", "block_order": None},
        {"block_label": "header", "block_bbox": [100, 20, 800, 60], "block_content": "THE CONGRESSIONAL GLOBE.", "block_order": None},
        {"block_label": "paragraph_title", "block_bbox": [100, 100, 500, 140], "block_content": "IN SENATE.", "block_order": 1},
        {"block_label": "text", "block_bbox": [100, 150, 500, 900], "block_content": "Mr. CLAY said", "block_order": 2},
        {"block_label": "vision_footnote", "block_bbox": [100, 1400, 500, 1450], "block_content": "* note", "block_order": 4},
        {"block_label": "number", "block_bbox": [500, 1550, 560, 1590], "block_content": "12", "block_order": None},
        {"block_label": "image", "block_bbox": [600, 150, 900, 400], "block_content": "", "block_order": 3},
        {"block_label": "table", "block_bbox": [600, 500, 900, 800], "block_content": "<table/>", "block_order": 5},
    ]}}
    blocks = ocr.paddle_blocks(res, height=1600)
    labels = [(b["label"], b["text"]) for b in blocks]
    assert labels[:2] == [("header", "633"), ("header", "THE CONGRESSIONAL GLOBE.")]
    assert ("title", "IN SENATE.") in labels and ("text", "Mr. CLAY said") in labels
    assert ("footnote", "* note") in labels and ("footer", "12") in labels
    assert ("other", "") in labels and ("table", "<table/>") in labels
    assert all(isinstance(b["bbox"], list) and len(b["bbox"]) == 4 for b in blocks)
    # reading order: heads first, then by block_order, unordered rest last
    assert [b["text"] for b in blocks if b["label"] in ("title", "text")] == ["IN SENATE.", "Mr. CLAY said"]


def test_dots_blocks_map_labels():
    reply = json.dumps([
        {"bbox": [1, 2, 3, 4], "category": "Page-header", "text": "THE CONGRESSIONAL GLOBE."},
        {"bbox": [1, 2, 3, 4], "category": "Section-header", "text": "## RAILROAD LANDS."},
        {"bbox": [1, 2, 3, 4], "category": "Text", "text": "Mr. CLAY said"},
        {"bbox": [1, 2, 3, 4], "category": "List-item", "text": "- first"},
        {"bbox": [1, 2, 3, 4], "category": "Footnote", "text": "* note"},
        {"bbox": [1, 2, 3, 4], "category": "Page-footer", "text": "12"},
        {"bbox": [1, 2, 3, 4], "category": "Picture"},
        {"bbox": [1, 2, 3, 4], "category": "Title", "text": "# THE GLOBE"},
    ])
    blocks, truncated = ocr.dots_blocks(reply)
    assert not truncated
    assert [(b["label"], b["text"]) for b in blocks] == [
        ("header", "THE CONGRESSIONAL GLOBE."), ("title", "RAILROAD LANDS."), ("text", "Mr. CLAY said"),
        ("text", "- first"), ("footnote", "* note"), ("footer", "12"), ("other", ""), ("title", "THE GLOBE")]


def test_a_truncated_dots_reply_keeps_the_complete_blocks():
    whole = json.dumps([{"bbox": [1, 2, 3, 4], "category": "Text", "text": "one"},
                        {"bbox": [1, 2, 3, 4], "category": "Text", "text": "two"}])
    blocks, truncated = ocr.dots_blocks(whole[:-30])
    assert truncated and [b["text"] for b in blocks] == ["one"]
    assert ocr.dots_blocks("not json at all") == ([], True)
    blocks, _ = ocr.dots_blocks(json.dumps({"layout": [{"bbox": [1, 2, 3, 4], "category": "Text", "text": "x"}]}))
    assert [b["text"] for b in blocks] == ["x"]


def test_smart_resize_keeps_multiples_of_28_within_bounds():
    h, w = ocr.smart_resize(5000, 3800)
    assert h % 28 == 0 and w % 28 == 0 and h * w <= 11289600
    assert abs((h / w) - (5000 / 3800)) < 0.02
    h, w = ocr.smart_resize(30, 40)
    assert h * w >= 3136


# ---- pages -----------------------------------------------------------------------------------
def test_an_image_only_page_is_read_at_native_resolution(tmp_path):
    pdf = _image_pdf(tmp_path / "a.pdf", 1, size=(1200, 1600))
    img = ocr.page_image(pdf, 0, dpi=72)
    assert img.size == (1200, 1600)


def test_the_text_layer_is_read(tmp_path):
    pdf = _text_pdf(tmp_path / "t.pdf", ["THE CONGRESSIONAL GLOBE.", "Mr. CLAY said"])
    assert ocr.text_layer(pdf, 0) == ["THE CONGRESSIONAL GLOBE.", "Mr. CLAY said"]
    assert ocr.text_layer(_image_pdf(tmp_path / "i.pdf", 1), 0) == []


class FakeEngine:
    name, model, version = "fake", "fake-model", "1"

    def __init__(self, fail=()):
        self.calls, self.fail = [], set(fail)

    def blocks(self, image):
        self.calls.append(image.size)
        if len(self.calls) in self.fail:
            raise RuntimeError("boom")
        return [{"label": "text", "bbox": [0, 0, 1, 1], "text": "x"}], False


def test_run_writes_one_json_per_page_resumes_and_retries_failures(tmp_path):
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _image_pdf(pdfs / "congress-33-session-1-part-1.pdf", 3)
    out = tmp_path / "out"
    eng = FakeEngine(fail={2})
    got = ocr.run(eng, pdfs, out, files=None, pages=None, dpi=200)
    d = out / "congress-33-session-1-part-1" / "fake"
    assert sorted(p.name for p in d.glob("*.json")) == ["p0001.json", "p0003.json"]
    assert got["congress-33-session-1-part-1"]["failed"] == [2]
    page = json.loads((d / "p0001.json").read_text())
    assert page["page"] == 1 and page["engine"] == "fake" and page["model"] == "fake-model"
    assert page["width"] == 1200 and page["blocks"][0]["text"] == "x" and page["truncated"] is False
    assert not list(d.glob("*.tmp"))
    eng2 = FakeEngine()
    ocr.run(eng2, pdfs, out, files=None, pages=None, dpi=200)
    assert len(eng2.calls) == 1  # only the failed page again
    assert (d / "p0002.json").exists()


def test_pages_and_files_limit_the_run(tmp_path):
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _image_pdf(pdfs / "a.pdf", 4)
    _image_pdf(pdfs / "b.pdf", 4)
    eng = FakeEngine()
    ocr.run(eng, pdfs, tmp_path / "out", files=["b.pdf"], pages=2, dpi=200)
    assert len(eng.calls) == 2
    assert not (tmp_path / "out" / "a").exists()
    with pytest.raises(SystemExit):
        ocr.run(eng, pdfs, tmp_path / "out", files=["missing.pdf"], pages=None, dpi=200)


def test_pdftext_engine_writes_the_text_layer(tmp_path):
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _text_pdf(pdfs / "t.pdf", ["ONE", "TWO"])
    ocr.run(ocr.PdfTextEngine(), pdfs, tmp_path / "out", files=None, pages=None, dpi=200)
    page = json.loads((tmp_path / "out" / "t" / "pdftext" / "p0001.json").read_text())
    assert [b["text"] for b in page["blocks"]] == ["ONE", "TWO"]


def test_paddle_blocks_keep_the_merge_group():
    # PaddleOCR-VL can merge blocks (even across columns): all the text goes on the first
    # block of the group, the rest keep only their boxes. The group id must survive.
    res = {"parsing_res_list": [
        {"block_label": "text", "block_bbox": [100, 150, 500, 900], "block_content": "left and right",
         "block_order": 1, "group_id": 7},
        {"block_label": "text", "block_bbox": [600, 150, 900, 900], "block_content": "",
         "block_order": 2, "group_id": 7},
        {"block_label": "text", "block_bbox": [600, 950, 900, 1000], "block_content": "alone",
         "block_order": 3},
    ]}
    blocks = ocr.paddle_blocks(res, height=1600)
    assert [b.get("group") for b in blocks] == [7, 7, None]


class RawEngine(FakeEngine):
    name = "rawfake"

    def blocks(self, image):
        self.last_raw = {"reply": "anything the model said"}
        self.last_unparsed = True
        return [], True


def test_run_keeps_the_raw_reply_beside_the_page_and_flags_an_unparsed_one(tmp_path):
    import gzip
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _image_pdf(pdfs / "congress-33-session-1-part-1.pdf", 1)
    out = tmp_path / "out"
    ocr.run(RawEngine(), pdfs, out, files=None, pages=None, dpi=200)
    base = out / "congress-33-session-1-part-1"
    page = json.loads((base / "rawfake" / "p0001.json").read_text())
    assert page["unparsed"] is True and page["blocks"] == []
    raw = json.loads(gzip.decompress((base / "rawfake-raw" / "p0001.json.gz").read_bytes()))
    assert raw == {"reply": "anything the model said"}
    # the plain fake engine has no raw reply and is never flagged
    ocr.run(FakeEngine(), pdfs, out, files=None, pages=None, dpi=200)
    assert json.loads((base / "fake" / "p0001.json").read_text())["unparsed"] is False
    assert not (base / "fake-raw").exists()


def test_a_truncated_dots_object_reply_keeps_its_complete_elements():
    one = {"bbox": [1, 2, 3, 4], "category": "Text", "text": "one {braced}"}
    two = {"bbox": [1, 2, 3, 4], "category": "Text", "text": "two"}
    whole = json.dumps({"layout": [one, two]})
    blocks, truncated = ocr.dots_blocks(whole[: whole.index('"two"')])
    assert truncated and [b["text"] for b in blocks] == ["one {braced}"]


class ConcurrentEngine:
    """read() for one page at a time, from several threads."""
    name, model, version = "conc", "conc-model", "1"

    def __init__(self):
        import threading
        self.lock, self.active, self.most, self.calls = threading.Lock(), 0, 0, 0

    def read(self, image):
        import time as _t
        with self.lock:
            self.active += 1
            self.calls += 1
            self.most = max(self.most, self.active)
        _t.sleep(0.05)
        with self.lock:
            self.active -= 1
        shade = image.getpixel((0, 0))
        return {"blocks": [{"label": "text", "bbox": [0, 0, 1, 1], "text": str(shade)}],
                "truncated": False, "raw": {"shade": shade}, "unparsed": False}


def test_workers_send_pages_at_once_and_each_page_keeps_its_own_result(tmp_path):
    import gzip
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _image_pdf(pdfs / "congress-33-session-1-part-1.pdf", 6)
    out = tmp_path / "out"
    eng = ConcurrentEngine()
    got = ocr.run(eng, pdfs, out, files=None, pages=None, dpi=200, workers=3)
    assert got["congress-33-session-1-part-1"]["done"] == 6 and eng.most == 3
    base = out / "congress-33-session-1-part-1"
    for n in range(1, 7):
        page = json.loads((base / "conc" / f"p{n:04d}.json").read_text())
        shade = 255 - 20 * (n - 1)
        assert page["page"] == n and page["blocks"][0]["text"] == str(shade)
        raw = json.loads(gzip.decompress((base / "conc-raw" / f"p{n:04d}.json.gz").read_bytes()))
        assert raw == {"shade": shade}


class BatchEngine(ConcurrentEngine):
    name = "batch"

    def __init__(self, bad_shade=None):
        super().__init__()
        self.sizes, self.bad = [], bad_shade

    def read_many(self, images):
        self.sizes.append(len(images))
        if self.bad is not None and any(im.getpixel((0, 0)) == self.bad for im in images):
            raise RuntimeError("one page in the batch is bad")
        return [self.read(im) for im in images]

    def read(self, image):
        if image.getpixel((0, 0)) == self.bad:
            raise RuntimeError("bad page")
        return super().read(image)


def test_a_batch_engine_gets_pages_in_batches_and_a_bad_page_fails_alone(tmp_path):
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _image_pdf(pdfs / "congress-33-session-1-part-1.pdf", 5)
    eng = BatchEngine()
    ocr.run(eng, pdfs, tmp_path / "out", files=None, pages=None, dpi=200, batch=2)
    assert eng.sizes == [2, 2, 1]
    eng = BatchEngine(bad_shade=255 - 20 * 2)  # page 3
    got = ocr.run(eng, pdfs, tmp_path / "out2", files=None, pages=None, dpi=200, batch=4)
    assert got["congress-33-session-1-part-1"]["failed"] == [3]
    assert got["congress-33-session-1-part-1"]["done"] == 4


def test_run_shows_a_progress_bar(tmp_path, capsys):
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _image_pdf(pdfs / "congress-33-session-1-part-1.pdf", 2)
    ocr.run(FakeEngine(), pdfs, tmp_path / "out", files=None, pages=None, progress=True)
    assert "2/2" in capsys.readouterr().err


def test_shards_split_the_pdfs_by_pages_without_overlap(tmp_path):
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    for name, n in (("a", 9), ("b", 5), ("c", 4), ("d", 3), ("e", 1)):
        _image_pdf(pdfs / f"{name}.pdf", n, size=(40, 40))
    shards = ocr.shard_files(pdfs, 2)
    assert sorted(sum(shards, [])) == ["a.pdf", "b.pdf", "c.pdf", "d.pdf", "e.pdf"]
    assert not set(shards[0]) & set(shards[1])
    sizes = [sum({"a": 9, "b": 5, "c": 4, "d": 3, "e": 1}[f[0]] for f in s) for s in shards]
    assert sum(sizes) == 22 and max(sizes) - min(sizes) <= 2  # about even
    assert ocr.shard_files(pdfs, 2) == shards  # the same split every time (resumable)
    with pytest.raises(SystemExit):
        ocr.main(["--engine", "pdftext", "--pdfs", str(pdfs), "--out", str(tmp_path / "o"),
                  "--shard", "3/2"])


def test_status_counts_pages_done_over_all_pdfs(tmp_path):
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _image_pdf(pdfs / "a.pdf", 3, size=(40, 40))
    _image_pdf(pdfs / "b.pdf", 2, size=(40, 40))
    out = tmp_path / "out"
    (out / "a" / "paddle").mkdir(parents=True)
    for n in (1, 2):
        (out / "a" / "paddle" / f"p{n:04d}.json").write_text("{}")
    assert ocr.status(pdfs, out, "paddle") == (2, 5)
    assert ocr.status(pdfs, out, "paddle", pages=1) == (1, 2)


def test_paddle_pages_are_saved_losslessly_without_needless_work(tmp_path):
    # colour copies and full PNG compression took longer than the model did, with the GPU idle
    from PIL import Image
    gray = Image.effect_noise((300, 400), 60)
    colour = Image.merge("RGB", [gray, gray.rotate(180), gray])
    seen = []

    class Pipe:
        def predict(self, paths, **kw):
            for p in paths:
                with Image.open(p) as im:
                    seen.append((im.mode, im.convert("RGB").tobytes()))
            return [type("R", (), {"json": {"res": {"parsing_res_list": []}}})() for _ in paths]

    engine = ocr.PaddleEngine.__new__(ocr.PaddleEngine)
    engine.pipe = Pipe()
    assert len(engine.read_many([gray, colour, gray.convert("RGBA")])) == 3
    assert [m for m, _ in seen] == ["L", "RGB", "RGB"]
    assert [b for _, b in seen] == [im.convert("RGB").tobytes() for im in (gray, colour, gray)]


def test_the_next_batch_is_drawn_while_the_model_reads(tmp_path, monkeypatch):
    import threading
    pdfs = tmp_path / "pdfs"
    pdfs.mkdir()
    _image_pdf(pdfs / "congress-33-session-1-part-1.pdf", 4)
    drawn, third = [], threading.Event()
    real = ocr.page_image

    def page_image(pdf, i, dpi=200):
        drawn.append(i)
        if i == 2:
            third.set()
        return real(pdf, i, dpi)
    monkeypatch.setattr(ocr, "page_image", page_image)
    ahead = []

    class Engine(BatchEngine):
        def read_many(self, images):
            if not ahead:  # the first batch is being read: page 3 must get drawn meanwhile
                ahead.append(third.wait(10))
            return [{"blocks": [], "truncated": False} for _ in images]

    summary = ocr.run(Engine(), pdfs, tmp_path / "out", None, None, batch=2)
    assert ahead == [True] and drawn == [0, 1, 2, 3]
    assert summary["congress-33-session-1-part-1"]["done"] == 4


def test_watch_opens_each_pdf_once(tmp_path, monkeypatch, capsys):
    # on Drive, opening every PDF again at each look competes with the run itself
    pdfs, out = tmp_path / "pdfs", tmp_path / "out"
    pdfs.mkdir()
    _image_pdf(pdfs / "a.pdf", 2)
    dest = out / "a" / "fake"
    dest.mkdir(parents=True)
    opened, looks = [], []
    real = ocr.page_count
    monkeypatch.setattr(ocr, "page_count", lambda p: opened.append(p.name) or real(p))

    def sleep(_):
        looks.append(1)
        (dest / f"p{len(looks):04d}.json").write_text("{}")
    monkeypatch.setattr(ocr.time, "sleep", sleep)
    ocr.watch(pdfs, out, "fake", None)
    assert opened == ["a.pdf"] and len(looks) == 2
    assert "All 2 pages written." in capsys.readouterr().out
