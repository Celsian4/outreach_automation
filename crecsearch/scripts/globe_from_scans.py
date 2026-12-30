"""Make PDFs for the Colab OCR run out of the Internet Archive's scans of the Globe, for sessions
Congress.gov has only half of.

    python crecsearch/scripts/globe_from_scans.py PLAN.json PDFS [--cache DIR] [--only NAME ...]
        [--width 2600] [--quality 65]

PLAN is {"congress-30-session-1-debates": [ITEM, ...], "congress-24-session-1-appendix": [...]}:
the PDF's name (as import_ocr.py reads it) and its items in order. An item is an archive.org id,
or {"item": id, "skip": [leaves], "first": n, "last": n, "images": true}; "images" takes the page
images one at a time instead of the item's PDF (for items whose PDF is a reduced copy).

Writes PDFS/<name>.pdf, one gray image a page, --width pixels wide, with the black film border and
the strip of the facing page cut off (empty, black frames are left out), and PDFS/<name>.sources.json, which says where each page's
scan is (the search results link there). Downloads are kept in --cache and checked (size and md5,
or a whole JPEG), so a stopped run carries on; a PDF already written is skipped. Uses curl, one
request at a time with a pause between them. Needs pypdfium2, pillow and numpy.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib.util
import io
import json
import re
import subprocess
import sys
import time
from pathlib import Path

import numpy as np

HERE = Path(__file__).resolve().parent
ARCHIVE = "https://archive.org"
PAUSE = 1.0   # seconds between requests
TRIES = 5
LOOK = 600    # pixels: the width of the copy the borders are looked for on


def fetch(url: str, path: Path) -> None:
    subprocess.run(["curl", "-fsSL", "--retry", "3", "--max-time", "1800", "-o", str(path), url], check=True)


def _get(url: str, path: Path, whole) -> Path:
    """`path`, downloaded unless it is there already; `whole(path)` says if it came complete."""
    if path.is_file():
        return path
    tmp = path.with_name(path.name + ".tmp")
    why = ""
    for n in range(TRIES):
        time.sleep(PAUSE * (1 if n == 0 else 10 * n))
        try:
            fetch(url, tmp)
        except subprocess.CalledProcessError as exc:
            why = f"curl exit code {exc.returncode}"
            continue
        if whole(tmp):
            tmp.replace(path)
            return path
        why = "it arrives incomplete"
    tmp.unlink(missing_ok=True)
    raise SystemExit(f"Could not download {url}: {why}. Run this again to carry on.")


def _is_json(path: Path) -> bool:
    try:
        return bool(json.loads(path.read_text()).get("files"))
    except ValueError:
        return False


def _whole_jpeg(path: Path) -> bool:
    data = path.read_bytes()
    return data[:2] == b"\xff\xd8" and data.rstrip(b"\0")[-2:] == b"\xff\xd9"


def page_box(image) -> tuple[int, int, int, int]:
    """(left, top, right, bottom) of the page in a microfilm frame: without the black film round
    it, nor the strip of the facing page beyond the fold. The whole image when that isn't clear."""
    w, h = image.size
    small = image.convert("L").resize((LOOK, max(1, round(h * LOOK / w))))
    a = np.asarray(small, dtype=float)
    paper = np.percentile(a, 90)
    whole = (0, 0, w, h)
    if paper < 90:
        return whole
    bright = a > 0.6 * paper

    def edge(line: np.ndarray, fold: bool) -> int:
        """How much of the start of `line` (each column's or row's share of paper) isn't page."""
        dark = line < 0.35
        reach = int(len(line) * 0.2)
        start = int(np.argmin(dark[:reach])) if not dark[:reach].all() else reach
        if fold:  # the fold: dark from top to bottom, a little way in
            near = np.flatnonzero(dark[start:start + int(len(line) * 0.12)])
            if len(near):
                start += int(near[-1]) + 1
        return start
    rows = bright.mean(axis=1)
    top, bottom = edge(rows, False), len(rows) - edge(rows[::-1], False)
    cols = bright[top:bottom].mean(axis=0) if bottom > top else bright.mean(axis=0)
    left, right = edge(cols, True), len(cols) - edge(cols[::-1], True)
    if right - left < 0.6 * len(cols) or bottom - top < 0.6 * len(rows):
        return whole
    k = w / LOOK
    return (round(left * k), round(top * k), min(w, round(right * k)), min(h, round(bottom * k)))


def unexposed(image) -> bool:
    """A frame with no page on it: the black end of a reel, the gap between two issues,
    or the gap between two sheets with only a sliver of a neighbouring page at its edge."""
    w, h = image.size
    small = image.convert("L").resize((150, max(1, round(h * 150 / w))))
    return bool(np.median(np.asarray(small, dtype=float)) < 90)


def _entry(item) -> dict:
    return {"item": item} if isinstance(item, str) else item


def leaves(entry: dict, cache: Path):
    """(leaf, page image) for each leaf of an item that is wanted."""
    from PIL import Image
    import pypdfium2 as pdfium

    item, skip = entry["item"], set(entry.get("skip", ()))
    meta = json.loads(_get(f"{ARCHIVE}/metadata/{item}", cache / f"{item}.json", _is_json).read_text())
    first = entry.get("first", 0)
    if entry.get("images"):
        last = entry.get("last", int(meta["metadata"]["imagecount"]) - 1)
        for n in range(first, last + 1):
            if n not in skip:
                path = _get(f"{ARCHIVE}/download/{item}/page/n{n}.jpg", cache / f"{item}-n{n}.jpg", _whole_jpeg)
                with Image.open(path) as im:
                    yield n, im.convert("L")
        return
    file = next((f for f in meta["files"] if f["name"].endswith(".pdf") and "PDF" in f.get("format", "")
                 and f["name"] == f"{item}.pdf"), None)
    if file is None:
        raise SystemExit(f"{item} has no PDF; give it \"images\": true")

    def whole(path: Path) -> bool:
        return (path.stat().st_size == int(file["size"])
                and hashlib.md5(path.read_bytes()).hexdigest() == file["md5"])
    doc = pdfium.PdfDocument(str(_get(f"{ARCHIVE}/download/{item}/{item}.pdf", cache / f"{item}.pdf", whole)))
    try:
        for n in range(first, min(entry.get("last", len(doc) - 1), len(doc) - 1) + 1):
            if n not in skip:
                page = doc[n]
                # drawn at 3,600 pixels, about what the film was scanned at, then cut and reduced
                yield n, page.render(scale=3600 / page.get_width(), grayscale=True).to_pil().convert("L")
                page.close()
    finally:
        doc.close()


def build(name: str, items: list, out: Path, cache: Path, *, width: int, quality: int, bar=None) -> int:
    """Write one PDF and its list of scans; returns its pages."""
    import pypdfium2 as pdfium

    doc, links, dark = pdfium.PdfDocument.new(), [], []
    for entry in map(_entry, items):
        for n, image in leaves(entry, cache):
            if unexposed(image):
                dark.append(f"{entry['item']} n{n}")
                continue
            image = image.crop(page_box(image))
            if image.width > width:
                image = image.resize((width, round(image.height * width / image.width)))
            buf = io.BytesIO()
            image.save(buf, "JPEG", quality=quality)
            picture = pdfium.PdfImage.new(doc)
            picture.load_jpeg(buf, inline=True)
            size = (612, 612 * image.height / image.width)
            picture.set_matrix(pdfium.PdfMatrix().scale(*size))
            page = doc.new_page(*size)
            page.insert_obj(picture)
            page.gen_content()
            page.close()
            links.append(f"{ARCHIVE}/details/{entry['item']}/page/n{n}")
            if bar:
                bar.update()
    if not links:
        raise SystemExit(f"{name}: no pages")
    tmp = out / f"{name}.pdf.tmp"
    doc.save(str(tmp))
    doc.close()
    (out / f"{name}.sources.json").write_text(json.dumps({"pages": links, "left_out_dark": dark}, indent=0))
    if dark:
        print(f"{name}: left out {len(dark)} empty frames of film", flush=True)
    tmp.replace(out / f"{name}.pdf")  # last: a PDF there is a PDF finished
    return len(links)


def _parse_name(stem: str):
    spec = importlib.util.spec_from_file_location("import_ocr", HERE / "import_ocr.py")
    mod = importlib.util.module_from_spec(spec)
    sys.modules["import_ocr"] = mod
    spec.loader.exec_module(mod)
    return mod.parse_name(stem)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("plan", type=Path)
    p.add_argument("out", type=Path, help="the folder for the PDFs")
    p.add_argument("--cache", type=Path, default=Path("globe-scans"), help="downloads (default ./globe-scans)")
    p.add_argument("--only", nargs="+", help="only these PDFs of the plan")
    p.add_argument("--width", type=int, default=2600, help="page width in pixels, at most (default 2600)")
    p.add_argument("--quality", type=int, default=65, help="JPEG quality (default 65)")
    a = p.parse_args(argv)
    plan = json.loads(a.plan.read_text())
    if a.only and (unknown := set(a.only) - set(plan)):
        raise SystemExit(f"not in the plan: {', '.join(sorted(unknown))}")
    if bad := [n for n in plan if _parse_name(n) is None]:
        raise SystemExit(f"names the import can't read: {', '.join(bad)}")
    if odd := [e["item"] for v in plan.values() for e in map(_entry, v)
               if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_.-]*", e["item"])]:
        raise SystemExit(f"not an archive.org id: {odd[0]!r}")
    a.out.mkdir(parents=True, exist_ok=True)
    a.cache.mkdir(parents=True, exist_ok=True)
    for name in a.only or plan:
        if (a.out / f"{name}.pdf").is_file():
            print(f"{name}: already there")
            continue
        bar = None
        if sys.stderr.isatty():
            try:
                from tqdm import tqdm
                bar = tqdm(desc=name, unit="page")
            except ImportError:
                pass
        pages = build(name, plan[name], a.out, a.cache, width=a.width, quality=a.quality, bar=bar)
        if bar:
            bar.close()
        print(f"{name}: {pages:,} pages, {(a.out / f'{name}.pdf').stat().st_size / 1e6:,.0f} MB", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
