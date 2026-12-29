"""OCR PDF pages with an AI reading model, one JSON file per page (run on Colab).

    python ocr_pdfs.py --engine paddle --pdfs DIR --out DIR [--files A.pdf B.pdf] [--pages 100]
    python ocr_pdfs.py --engine dots   --pdfs DIR --out DIR [--server http://127.0.0.1:8000]
    python ocr_pdfs.py --engine pdftext --pdfs DIR --out DIR     # the PDF's own text layer, if any

Writes OUT/<pdf name without .pdf>/<engine>/p0001.json for each page:
{"pdf", "page", "engine", "model", "model_version", "width", "height", "seconds", "truncated",
 "unparsed", "blocks": [{"label", "bbox": [x0, y0, x1, y1], "text"}]}, blocks in the model's reading order,
labels one of header, title, text, footnote, footer, table, other (Paddle blocks it merged
carry the same "group"; the text sits on the first). The model's own reply is kept beside it in
OUT/<pdf>/<engine>-raw/p0001.json.gz; "unparsed" marks a dots reply that wasn't JSON. A page already written is
skipped, so after a disconnect the same command carries on; a page that fails is logged and
tried again on the next run. A page that is one scanned image is read at the image's own
resolution; any other page is rendered at --dpi.

Needs only pypdfium2 and Pillow, plus the engine (nothing from crecsearch). The two engines'
packages clash: give each its own environment. On Colab, whose Python has no ensurepip:
    python -m venv --without-pip /content/vp && . /content/vp/bin/activate
    curl -sS https://bootstrap.pypa.io/get-pip.py | python

  PaddleOCR-VL: run alone, its model reads one block at a time and the GPU sits mostly idle.
  Faster: its vLLM server in its own environment (paddleocr install_genai_server_deps vllm;
  paddleocr genai_server --model_name PaddleOCR-VL-1.8-0.9B --backend vllm --port 8118), then
  this script with --paddle-server http://127.0.0.1:8118/v1 (8 pages a call by default).
  The pipeline itself (pip, then this script):
    pip install paddlepaddle-gpu==3.2.1 -i https://www.paddlepaddle.org.cn/packages/stable/cu126/
    pip install -U "paddleocr[doc-parser]>=3.4.0" pypdfium2 pillow
  dots.mocr (a vLLM server in a second terminal, then this script):
    pip install "vllm>=0.11.0" pypdfium2 pillow httpx
    vllm serve rednote-hilab/dots.mocr --trust-remote-code --gpu-memory-utilization 0.9 \
        --served-model-name model --port 8000
"""
from __future__ import annotations

import argparse
import base64
import gzip
import io
import json
import math
import os
import re
import sys
import tempfile
import time
import traceback
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

LABELS = ("header", "title", "text", "footnote", "footer", "table", "other")

# PaddleOCR-VL layout labels -> ours ("number" depends on where it sits: see paddle_blocks)
PADDLE_LABELS = {
    "header": "header", "header_image": "header",
    "footer": "footer", "footer_image": "footer",
    "doc_title": "title", "paragraph_title": "title", "title": "title",
    "text": "text", "content": "text", "abstract": "text", "list": "text", "reference": "text",
    "reference_content": "text", "formula": "text", "algorithm": "text", "figure_title": "text",
    "chart_title": "text", "table_title": "text",
    "footnote": "footnote", "vision_footnote": "footnote",
    "table": "table",
    "image": "other", "chart": "other", "seal": "other", "aside_text": "other",
}
# dots.mocr categories -> ours
DOTS_LABELS = {
    "Page-header": "header", "Page-footer": "footer", "Title": "title", "Section-header": "title",
    "Text": "text", "List-item": "text", "Caption": "text", "Formula": "text",
    "Footnote": "footnote", "Table": "table", "Picture": "other",
}
# the repository's prompt_layout_all_en (rednote-hilab/dots.mocr, dots_mocr/utils/prompts.py)
DOTS_PROMPT = """Please output the layout information from the PDF image, including each layout element's bbox, its category, and the corresponding text content within the bbox.

1. Bbox format: [x1, y1, x2, y2]

2. Layout Categories: The possible categories are ['Caption', 'Footnote', 'Formula', 'List-item', 'Page-footer', 'Page-header', 'Picture', 'Section-header', 'Table', 'Text', 'Title'].

3. Text Extraction & Formatting Rules:
    - Picture: For the 'Picture' category, the text field should be omitted.
    - Formula: Format its text as LaTeX.
    - Table: Format its text as HTML.
    - All Others (Text, Title, etc.): Format their text as Markdown.

4. Constraints:
    - The output text must be the original text from the image, with no translation.
    - All layout elements must be sorted according to human reading order.

5. Final Output: The entire output must be a single JSON object.
"""
TOP_SHARE = 0.12  # a page-number block in the top 12% of the page is part of the running head


# ---- blocks ------------------------------------------------------------------------------------
def _bbox(value) -> list[float]:
    try:
        vals = [float(x) for x in list(value)[:4]]
    except (TypeError, ValueError):
        return [0.0, 0.0, 0.0, 0.0]
    return vals if len(vals) == 4 else [0.0, 0.0, 0.0, 0.0]


def paddle_blocks(res: dict, height: int) -> list[dict]:
    """Blocks from a PaddleOCR-VL result (`res.json`, with or without its "res" wrapper): the
    running head first (header blocks, and page numbers near the top), then the ordered blocks
    by `block_order`, then any left unordered, in the order given."""
    items = (res.get("res", res) or {}).get("parsing_res_list") or []
    heads, ordered, rest = [], [], []
    for k, it in enumerate(items):
        raw = str(it.get("block_label") or "").lower()
        box = _bbox(it.get("block_bbox"))
        if raw == "number":
            label = "header" if box[1] < TOP_SHARE * height else "footer"
        else:
            label = PADDLE_LABELS.get(raw, "text")
        block = {"label": label, "bbox": box, "text": str(it.get("block_content") or "").strip()}
        if it.get("group_id") is not None:  # merged blocks: the text sits on the group's first
            block["group"] = it["group_id"]
        order = it.get("block_order")
        if label == "header":
            heads.append((k, block))
        elif isinstance(order, (int, float)):
            ordered.append((order, k, block))
        else:
            rest.append((k, block))
    return ([b for _, b in heads] + [b for _, _, b in sorted(ordered, key=lambda x: (x[0], x[1]))]
            + [b for _, b in rest])


def _strip_markdown(text: str, label: str) -> str:
    text = text.strip()
    if label == "title":
        text = re.sub(r"^#+\s*", "", text)
    return text


def _complete_elements(reply: str) -> list[dict]:
    """The whole {...} elements of a JSON list cut off part way (the model ran out of tokens);
    the list may sit inside an object, as in {"layout": [...]}."""
    base = 1 if reply.lstrip().startswith("{") else 0
    out, depth, start, in_str, esc = [], 0, None, False, False
    for i, ch in enumerate(reply):
        if in_str:
            if esc:
                esc = False
            elif ch == "\\":
                esc = True
            elif ch == '"':
                in_str = False
        elif ch == '"':
            in_str = True
        elif ch == "{":
            if depth == base:
                start = i
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == base and start is not None:
                try:
                    obj = json.loads(reply[start:i + 1])
                except ValueError:
                    obj = None
                if isinstance(obj, dict) and "category" in obj:
                    out.append(obj)
                start = None
    return out


def dots_blocks(reply: str) -> tuple[list[dict], bool]:
    """Blocks from a dots.mocr reply (a JSON list of {bbox, category, text}, or an object holding
    one); (blocks, truncated). A reply cut off part way keeps its complete elements."""
    truncated = False
    try:
        data = json.loads(reply)
    except ValueError:
        data, truncated = _complete_elements(reply), True
    if isinstance(data, dict):
        data = next((v for v in data.values() if isinstance(v, list)), [])
    blocks = []
    for it in data if isinstance(data, list) else []:
        if not isinstance(it, dict):
            continue
        label = DOTS_LABELS.get(str(it.get("category") or ""), "text")
        blocks.append({"label": label, "bbox": _bbox(it.get("bbox")),
                       "text": _strip_markdown(str(it.get("text") or ""), label)})
    return blocks, truncated


def smart_resize(height: int, width: int, factor: int = 28, min_pixels: int = 3136,
                 max_pixels: int = 11289600) -> tuple[int, int]:
    """The size dots.mocr's processor gives an image (sides multiples of `factor`, pixels within
    bounds), so the boxes it returns are in the same pixels as the image sent."""
    h = max(factor, round(height / factor) * factor)
    w = max(factor, round(width / factor) * factor)
    if h * w > max_pixels:
        beta = math.sqrt(height * width / max_pixels)
        h = max(factor, math.floor(height / beta / factor) * factor)
        w = max(factor, math.floor(width / beta / factor) * factor)
    elif h * w < min_pixels:
        beta = math.sqrt(min_pixels / (height * width))
        h = math.ceil(height * beta / factor) * factor
        w = math.ceil(width * beta / factor) * factor
    return h, w


# ---- pages -------------------------------------------------------------------------------------
def page_count(pdf: Path) -> int:
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(pdf))
    try:
        return len(doc)
    finally:
        doc.close()


def page_image(pdf: Path, index: int, dpi: int = 200):
    """Page `index` (from 0) as a PIL image: its one scanned image at that image's own
    resolution when the page is just that, else the page rendered at `dpi`."""
    import pypdfium2 as pdfium
    import pypdfium2.raw as pdfium_c
    doc = pdfium.PdfDocument(str(pdf))
    try:
        page = doc[index]
        images = list(page.get_objects(filter=[pdfium_c.FPDF_PAGEOBJ_IMAGE], max_depth=2))
        if len(images) == 1:
            try:
                img = images[0].get_bitmap(render=False).to_pil()
                if img.width >= 0.5 * page.get_width() * dpi / 72 / 2:
                    return img.convert("L") if img.mode in ("1", "P") else img.copy()
            except Exception:  # an image pdfium can't hand over as is: render the page
                pass
        return page.render(scale=dpi / 72, grayscale=True).to_pil()
    finally:
        doc.close()


def text_layer(pdf: Path, index: int) -> list[str]:
    """The page's own text, line by line ([] when it has none)."""
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(pdf))
    try:
        tp = doc[index].get_textpage()
        text = tp.get_text_range() or ""
    finally:
        doc.close()
    return [x.strip() for x in text.replace("\r", "\n").split("\n") if x.strip()]


def _save_page(image, path: str) -> None:
    """The page as a PNG, pixel for pixel, but uncompressed and gray when the scan is: these
    files live for seconds, and compressing a colour copy took longer than reading the page."""
    if image.mode not in ("L", "RGB"):
        image = image.convert("RGB")
    image.save(path, "PNG", compress_level=0)


def _draw(pdf: Path, indexes: list[int], dpi: int) -> list:
    """The page images, or the exception for a page that can't be drawn."""
    images = []
    for i in indexes:
        try:
            images.append(page_image(pdf, i, dpi))
        except Exception as exc:  # noqa: BLE001 - reported per page
            images.append(exc)
    return images


# ---- engines -----------------------------------------------------------------------------------
class PaddleEngine:
    name, model = "paddle", "PaddleOCR-VL"

    def __init__(self, server: str | None = None, concurrency: int | None = None):
        """`server`: a PaddleOCR-VL vLLM server (`paddleocr genai_server ... --backend vllm`),
        e.g. http://127.0.0.1:8118/v1; without one the model runs in this process, a page at a
        time, and the GPU sits mostly idle."""
        import paddleocr
        from paddleocr import PaddleOCRVL
        self.version = str(getattr(paddleocr, "__version__", ""))
        kw = {}
        if server:
            kw = {"vl_rec_backend": "vllm-server", "vl_rec_server_url": server}
            if concurrency:
                kw["vl_rec_max_concurrency"] = concurrency
        self.pipe = PaddleOCRVL(**kw)

    def _predict(self, paths: list[str]) -> list:
        try:  # merging can join blocks across columns and leave boxes without text
            return list(self.pipe.predict(paths, merge_layout_blocks=False))
        except TypeError:
            return list(self.pipe.predict(paths))

    @staticmethod
    def _data(res, tmp: str) -> dict:
        data = getattr(res, "json", None)
        if not isinstance(data, dict):
            sub = tempfile.mkdtemp(dir=tmp)
            res.save_to_json(save_path=sub)
            found = sorted(Path(sub).glob("*.json"))
            data = json.loads(found[0].read_text()) if found else {}
        return data

    def read_many(self, images: list) -> list[dict]:
        """Several pages in one call: Paddle sends their blocks to the model together."""
        with tempfile.TemporaryDirectory() as tmp:
            paths = [os.path.join(tmp, f"page{k:03d}.png") for k in range(len(images))]
            with ThreadPoolExecutor(max_workers=min(4, len(images))) as pool:
                list(pool.map(_save_page, images, paths))
            results = self._predict(paths)
            if len(results) != len(images):
                raise RuntimeError(f"{len(results)} results for {len(images)} pages")
            out = []
            for image, res in zip(images, results):
                data = self._data(res, tmp)
                out.append({"blocks": paddle_blocks(data, image.height), "truncated": False,
                            "raw": data, "unparsed": False})
            return out

    def read(self, image) -> dict:
        return self.read_many([image])[0]

    def blocks(self, image) -> tuple[list[dict], bool]:
        r = self.read(image)
        self.last_raw = r["raw"]
        return r["blocks"], False


class DotsEngine:
    name, model = "dots", "rednote-hilab/dots.mocr"

    def __init__(self, server: str = "http://127.0.0.1:8000", max_tokens: int = 24000):
        import httpx
        self.http = httpx.Client(timeout=600)
        self.server, self.max_tokens = server.rstrip("/"), max_tokens
        self.version = "vllm-server"

    def read(self, image) -> dict:
        """One page; safe from several threads at once (vLLM batches them on the GPU)."""
        h, w = smart_resize(image.height, image.width)
        img = image.convert("RGB").resize((w, h))
        buf = io.BytesIO()
        img.save(buf, "PNG")
        url = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
        body = {"model": "model", "temperature": 0.1, "top_p": 0.9, "max_tokens": self.max_tokens,
                "messages": [{"role": "user", "content": [
                    {"type": "image_url", "image_url": {"url": url}},
                    {"type": "text", "text": f"<|img|><|imgpad|><|endofimg|>{DOTS_PROMPT}"}]}]}
        r = self.http.post(f"{self.server}/v1/chat/completions", json=body)
        r.raise_for_status()
        choice = r.json()["choices"][0]
        reply = choice["message"]["content"] or ""
        raw = {"reply": reply, "finish_reason": choice.get("finish_reason"), "image_size": [w, h]}
        blocks, truncated = dots_blocks(reply)
        # boxes are in the resized image's pixels: back to the page image's
        sx, sy = image.width / w, image.height / h
        for b in blocks:
            b["bbox"] = [b["bbox"][0] * sx, b["bbox"][1] * sy, b["bbox"][2] * sx, b["bbox"][3] * sy]
        return {"blocks": blocks, "truncated": truncated or choice.get("finish_reason") == "length",
                "raw": raw, "unparsed": bool(reply.strip()) and not blocks}

    def blocks(self, image) -> tuple[list[dict], bool]:
        r = self.read(image)
        self.last_raw, self.last_unparsed = r["raw"], r["unparsed"]
        return r["blocks"], r["truncated"]


class PdfTextEngine:
    """The PDF's own text layer: one text block per line."""
    name, model, version = "pdftext", "pdf text layer", ""
    reads_pdf = True

    def page(self, pdf: Path, index: int) -> tuple[list[dict], bool, tuple[int, int]]:
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(str(pdf))
        try:
            size = tuple(int(x) for x in doc[index].get_size())
        finally:
            doc.close()
        return ([{"label": "text", "bbox": [0.0, 0.0, 0.0, 0.0], "text": t}
                 for t in text_layer(pdf, index)], False, size)



class _Bar:
    """tqdm when it is installed, else a plain line every few seconds (stderr)."""

    def __init__(self, total: int, desc: str, initial: int = 0, enabled: bool = True):
        self.total, self.desc, self.n, self.enabled = total, desc, initial, enabled
        self._tq, self._last = None, 0.0
        if not enabled:
            return
        try:
            from tqdm import tqdm
            self._tq = tqdm(total=total, initial=initial, desc=desc, unit="page", dynamic_ncols=True)
        except ImportError:
            pass

    def update(self, k: int = 1) -> None:
        self.n += k
        if self._tq is not None:
            self._tq.update(k)
        elif self.enabled and (time.time() - self._last > 3 or self.n >= self.total):
            self._last = time.time()
            print(f"{self.desc}: {self.n}/{self.total} pages", file=sys.stderr, flush=True)

    def write(self, text: str) -> None:
        if self._tq is not None:
            self._tq.write(text)
        else:
            print(text, flush=True)

    def close(self) -> None:
        if self._tq is not None:
            self._tq.close()


# ---- the run -----------------------------------------------------------------------------------
def _write_bytes(path: Path, data: bytes) -> None:
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def _write(path: Path, data: dict) -> None:
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False))
    os.replace(tmp, path)


def _read_one(engine, image) -> dict:
    """{"blocks", "truncated", "raw", "unparsed"} for one page image, from engine.read() (safe
    across threads), else engine.blocks() and its last_raw / last_unparsed."""
    if hasattr(engine, "read"):
        return engine.read(image)
    engine.last_raw, engine.last_unparsed = None, False
    blocks, truncated = engine.blocks(image)
    return {"blocks": blocks, "truncated": truncated, "raw": getattr(engine, "last_raw", None),
            "unparsed": getattr(engine, "last_unparsed", False)}


def _read_chunk(engine, images: list, workers: int, batch: int) -> list:
    """One result (or the exception) per image, in order: a batch engine's read_many for the
    lot (a failing batch is read again page by page, so one bad page fails alone), else
    `workers` pages at a time."""
    if batch > 1 and hasattr(engine, "read_many"):
        try:
            return list(engine.read_many(images))
        except Exception:
            pass

    def one(image):
        try:
            return _read_one(engine, image)
        except Exception as exc:  # noqa: BLE001 - reported per page
            return exc
    if workers > 1 and len(images) > 1:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            return list(pool.map(one, images))
    return [one(im) for im in images]


def run(engine, pdfs: Path, out: Path, files: list[str] | None, pages: int | None,
        dpi: int = 200, log=print, *, workers: int = 1, batch: int = 1,
        progress: bool = False) -> dict:
    """OCR every page (or the first `pages`) of each PDF in `pdfs` (or just `files`); per PDF:
    {"pages", "done", "failed": [page numbers], "seconds"}. `workers`: pages sent to the model
    at once (a server, such as dots on vLLM, batches them on the GPU); `batch`: pages per call
    of an engine that takes several (Paddle). A page's "seconds" is its share of its group's."""
    pdfs, out = Path(pdfs), Path(out)
    if files:
        paths = [pdfs / f for f in files]
        missing = [p.name for p in paths if not p.is_file()]
        if missing:
            raise SystemExit(f"not in {pdfs}: {', '.join(missing)}")
    else:
        paths = sorted(pdfs.glob("*.pdf"))
    group = max(1, workers, batch)
    summary = {}
    for pdf in paths:
        n = page_count(pdf)
        last = min(n, pages) if pages else n
        dest = out / pdf.stem / engine.name
        dest.mkdir(parents=True, exist_ok=True)
        todo = [i for i in range(last) if not (dest / f"p{i + 1:04d}.json").exists()]
        done, failed, spent = last - len(todo), [], 0.0
        bar = _Bar(last, pdf.stem, initial=done, enabled=progress)
        say = bar.write if progress else log
        reads_pdf = getattr(engine, "reads_pdf", False)
        # one thread draws the next group while the model reads this one (pdfium takes one at a time)
        drawer = ThreadPoolExecutor(max_workers=1)
        chunks = [todo[k:k + group] for k in range(0, len(todo), group)]
        ahead = drawer.submit(_draw, pdf, chunks[0], dpi) if chunks and not reads_pdf else None
        for c, chunk in enumerate(chunks):
            t = time.time()
            results, sizes = [], []
            if reads_pdf:
                for i in chunk:
                    try:
                        blocks, truncated, size = engine.page(pdf, i)
                        results.append({"blocks": blocks, "truncated": truncated})
                        sizes.append(size)
                    except Exception as exc:  # noqa: BLE001
                        results.append(exc)
                        sizes.append((0, 0))
            else:
                images = ahead.result()
                if c + 1 < len(chunks):
                    ahead = drawer.submit(_draw, pdf, chunks[c + 1], dpi)
                ok = [im for im in images if not isinstance(im, Exception)]
                read = iter(_read_chunk(engine, ok, workers, batch))
                for im in images:
                    results.append(im if isinstance(im, Exception) else next(read))
                    sizes.append((0, 0) if isinstance(im, Exception) else im.size)
            seconds = (time.time() - t) / len(chunk)
            for i, res, (width, height) in zip(chunk, results, sizes):
                bar.update()
                if isinstance(res, Exception):  # one bad page never stops the run
                    failed.append(i + 1)
                    say(f"{pdf.name} page {i + 1}: FAILED {type(res).__name__}: {res}")
                    say("".join(traceback.format_exception(type(res), res, res.__traceback__, limit=2)).rstrip())
                    continue
                spent += seconds
                if res.get("raw") is not None:  # the model's own reply, for anything the blocks lost
                    raw_dir = dest.with_name(engine.name + "-raw")
                    raw_dir.mkdir(exist_ok=True)
                    _write_bytes(raw_dir / f"p{i + 1:04d}.json.gz", gzip.compress(
                        json.dumps(res["raw"], ensure_ascii=False, default=str).encode()))
                _write(dest / f"p{i + 1:04d}.json", {
                    "pdf": pdf.name, "page": i + 1, "engine": engine.name, "model": engine.model,
                    "model_version": engine.version, "width": width, "height": height,
                    "seconds": round(seconds, 2), "truncated": bool(res.get("truncated")),
                    "unparsed": bool(res.get("unparsed")), "blocks": res["blocks"]})
                done += 1
            if not progress:
                log(f"{pdf.name}: {done}/{last} pages ({seconds:.1f} s a page lately)")
        drawer.shutdown()
        bar.close()
        summary[pdf.stem] = {"pages": last, "done": done, "failed": failed, "seconds": round(spent, 1)}
        log(f"{pdf.name}: done {done}/{last}, failed {len(failed)}, {spent:.0f} s")
    return summary


def shard_files(pdfs: Path, n: int) -> list[list[str]]:
    """The PDFs in `pdfs` split into `n` shards of about equal pages (biggest first, each to the
    lightest shard); the same split every time, so each copy of the run resumes its own."""
    sized = sorted(((page_count(p), p.name) for p in Path(pdfs).glob("*.pdf")), key=lambda x: (-x[0], x[1]))
    shards: list[list[str]] = [[] for _ in range(n)]
    load = [0] * n
    for pages, name in sized:
        k = min(range(n), key=lambda j: (load[j], j))
        shards[k].append(name)
        load[k] += pages
    return [sorted(x) for x in shards]


def page_totals(pdfs: Path, pages: int | None = None) -> dict[str, int]:
    """{pdf stem: pages to do} for every PDF in `pdfs`."""
    sizes = {p.stem: page_count(p) for p in sorted(Path(pdfs).glob("*.pdf"))}
    return {stem: min(n, pages) if pages else n for stem, n in sizes.items()}


def pages_done(totals: dict[str, int], out: Path, engine: str) -> int:
    done = 0
    for stem, n in totals.items():
        d = Path(out) / stem / engine
        if d.is_dir():
            done += sum(1 for f in d.glob("p*.json") if int(f.stem[1:]) <= n)
    return done


def status(pdfs: Path, out: Path, engine: str, pages: int | None = None) -> tuple[int, int]:
    """(pages written, pages to do) over every PDF in `pdfs`."""
    totals = page_totals(pdfs, pages)
    return pages_done(totals, out, engine), sum(totals.values())


def watch(pdfs: Path, out: Path, engine: str, pages: int | None, every: float = 15.0) -> None:
    """An overall progress bar for runs going on elsewhere (the shards), until all is done."""
    totals = page_totals(pdfs, pages)  # once: opening every PDF on Drive again is slow
    done, total = pages_done(totals, out, engine), sum(totals.values())
    bar = _Bar(total, f"all {engine}", initial=done)
    while done < total:
        time.sleep(every)
        now = pages_done(totals, out, engine)
        if now > done:
            bar.update(now - done)
            done = now
    bar.close()
    print(f"All {total} pages written.")


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    p.add_argument("--engine", required=True, choices=["paddle", "dots", "pdftext"])
    p.add_argument("--pdfs", required=True, type=Path, help="folder of PDFs")
    p.add_argument("--out", required=True, type=Path, help="folder for the page JSON files")
    p.add_argument("--files", nargs="+", help="only these PDF file names")
    p.add_argument("--pages", type=int, help="only the first N pages of each PDF")
    p.add_argument("--dpi", type=int, default=200, help="for pages that aren't one scan image (default 200)")
    p.add_argument("--server", default="http://127.0.0.1:8000", help="dots: the vLLM server")
    p.add_argument("--paddle-server", help="paddle: a PaddleOCR-VL vLLM server, e.g. "
                   "http://127.0.0.1:8118/v1 (without one the GPU sits mostly idle)")
    p.add_argument("--paddle-concurrency", type=int, help="paddle: requests to its server at once")
    p.add_argument("--workers", type=int, default=None,
                   help="pages sent at once (default: dots 16, others 1)")
    p.add_argument("--batch", type=int, default=None, help="pages per Paddle call (default: 8 with "
                   "--paddle-server, else 1)")
    p.add_argument("--shard", help="K/N: only the K-th of N shards of the PDFs (split by pages, "
                   "the same every time), for N copies of this script on one server")
    p.add_argument("--watch", action="store_true", help="only show an overall progress bar of the "
                   "pages written so far, until all are done (for shards running elsewhere)")
    p.add_argument("--left", action="store_true", help="only print how many pages aren't written yet")
    a = p.parse_args(argv)
    if a.left:
        done, total = status(a.pdfs, a.out, a.engine, a.pages)
        print(total - done)
        return 0
    if a.watch:
        watch(a.pdfs, a.out, a.engine, a.pages)
        return 0
    tag = ""
    if a.shard:
        m = re.fullmatch(r"(\d+)/(\d+)", a.shard)
        if not m or not 1 <= int(m.group(1)) <= int(m.group(2)):
            raise SystemExit(f"--shard {a.shard}: give K/N with 1 <= K <= N, like 1/4")
        if a.files:
            raise SystemExit("--shard and --files don't go together")
        a.files = shard_files(a.pdfs, int(m.group(2)))[int(m.group(1)) - 1]
        tag = f"-{m.group(1)}of{m.group(2)}"
        if not a.files:
            print("This shard has no PDFs.")
            return 0
    if a.engine == "paddle":
        engine = PaddleEngine(a.paddle_server, a.paddle_concurrency)
    elif a.engine == "dots":
        engine = DotsEngine(a.server)
    else:
        engine = PdfTextEngine()
    workers = a.workers or (16 if a.engine == "dots" else 1)
    batch = a.batch or (8 if a.engine == "paddle" and a.paddle_server else 1)
    summary = run(engine, a.pdfs, a.out, a.files, a.pages, a.dpi, workers=workers, batch=batch,
                  progress=sys.stderr.isatty())  # a shard writing to a log file: plain lines
    (a.out / f"summary-{a.engine}{tag}.json").write_text(json.dumps(summary, indent=1))
    failed = sum(len(s["failed"]) for s in summary.values())
    print(f"Finished: {sum(s['done'] for s in summary.values())} pages, {failed} failed"
          + (" (run the same command again to retry them)" if failed else ""))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
