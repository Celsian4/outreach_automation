# Globe AI OCR trial Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** OCR a few Congress.gov Globe PDFs with PaddleOCR-VL and dots.mocr on Colab, import each into a test index as a Globe-family source, and compare them with the Internet Archive text side by side in `crecsearch inspect`.

**Architecture:** A standalone script (`ocr_pdfs.py`, stdlib + pypdfium2 + Pillow + one engine) writes one JSON per PDF page; an import script turns those into Globe raw units; the Globe source and viewer learn about Globe-family sources, local PDFs and a compare view.

**Tech Stack:** Python 3.10+, pypdfium2, Pillow, paddleocr (PaddleOCR-VL), vLLM serving rednote-hilab/dots.mocr, httpx; pytest.

**Spec:** docs/superpowers/specs/2026-12-21-globe-ai-ocr-design.md

## Global Constraints

- `ocr_pdfs.py` imports nothing from crecsearch (Colab needs only the file and the engine).
- Page JSON: `{"pdf", "page", "engine", "model", "model_version", "width", "height", "seconds", "truncated", "blocks": [{"label", "bbox", "text"}]}`; labels only `header`, `title`, `text`, `footnote`, `footer`, `table`, `other`.
- Output path `OUT/<pdf stem>/<engine>/p%04d.json`, written `.tmp` then renamed; existing pages skipped.
- Never touch `~/CRECSearch` except read-only; failing test first; pytest green.

## Review Focus

- A model reply that is not valid JSON (dots truncated at max tokens): keep the blocks parsed so far, mark `truncated`, never crash the run.
- A page that fails in the engine: log it, write nothing, carry on; a re-run retries it.
- PDF pages that are a single scan image: OCR the image at native resolution, not a re-render.
- A page number block (Paddle `number`) at the top of the page: label `header`, since the Globe reads page numbers from the running head.
- File names outside `congress-C-session-S[-part-P|-appendix...].pdf`: import refuses and lists them.

---

### Task 1: `crecsearch/scripts/ocr_pdfs.py` (OCR on Colab)

**Files:** Create `crecsearch/scripts/ocr_pdfs.py`; Test `crecsearch/tests/test_ocr_pdfs.py`

**Interfaces (produces):** `page_image(pdf, index, dpi) -> PIL.Image`; `text_layer(pdf, index) -> list[str]`; `paddle_blocks(res: dict, height: int) -> list[dict]`; `dots_blocks(reply: str) -> tuple[list[dict], bool]`; `smart_resize(h, w, factor=28, min_pixels=3136, max_pixels=11289600) -> (h, w)`; `run(engine, pdfs, out, files, pages, dpi) -> dict` (per PDF: pages done, failed, seconds); CLI `--engine paddle|dots|pdftext --pdfs --out [--files] [--pages N] [--dpi 200] [--server URL]`.

- [ ] Tests: label maps (Paddle header/number-at-top/footer/doc_title/paragraph_title/text/footnote/table/image; dots Page-header/Page-footer/Section-header/Title/Text/List-item/Footnote/Table/Picture); truncated dots reply keeps complete elements and flags truncated; smart_resize multiples of 28 within pixel bounds; native image used for an image-only PDF page; text layer read from a text PDF; resume skips written pages and retries failed ones (fake engine); `--pages 2` stops at page 2.
- [ ] Implement; run `pytest crecsearch/tests/test_ocr_pdfs.py`; commit.

### Task 2: Globe-family sources and the file-name session

**Files:** Modify `crecsearch/src/crecsearch/sources/globe.py`; Test `crecsearch/tests/test_globe.py`

- [ ] Tests: `globe-paddle`, `globe-dots`, `globe-pdftext` registered, `needs_key False`, `list_units` empty, `fetch` raises "imported only"; a summary `"session": [37, 3]` wins over head votes that would give (37, 2); a summary `"appendix": true` makes runs without a readable title App.; a summary `"pdf_url"` gives passage links `<pdf_url>#page=<leaf+1>`.
- [ ] Implement (GlobeSource(name=...) with an `imported` flag); commit.

### Task 3: `crecsearch/scripts/import_ocr.py`

**Files:** Create `crecsearch/scripts/import_ocr.py`; Test `crecsearch/tests/test_import_ocr.py`

**Interfaces:** `parse_name(stem) -> (congress, session, part, appendix) | None`; `page_record(page_json) -> (head: list[str], body: str)`; `import_engine(out, engine, home, pdfs) -> list[dict]` (summary rows); uses `indexer._write_raw`-style helpers and Progress.

- [ ] Tests: names (`congress-33-session-1-part-1`, appendix and special-session forms from Carter's `ls`), unknown names refused and listed; header blocks become head, other blocks in order become body, footers dropped; unit written as stage downloaded and parses with GlobeSource to citations with the session from the name; summary rows (pages, pages with a page number, garbled share, s/page, full-Globe cost at $0.10/unit).
- [ ] Implement; commit.

### Task 4: Viewer: Globe family and local PDFs

**Files:** Modify `crecsearch/src/crecsearch/viewer/{catalog,trace,server,pdfcache}.py`, `cli.py`; Tests `crecsearch/tests/test_viewer.py`

- [ ] Tests: a `globe-dots` unit gets the Globe leaf trace; `inspect --pdfs DIR` renders page N of `<unit>.pdf` from DIR; a path outside DIR is refused.
- [ ] Implement; commit.

### Task 5: Viewer: Compare view

**Files:** Modify viewer `server.py`, `viewer.html`, new `viewer/compare.py`; `cli.py` (`--compare HOME`); Tests `test_viewer.py`

**Interfaces:** `PageKey(session: tuple[int,int], appendix: bool, page: int)`; `compare(key) -> {"scan": url|None, "columns": [{"source", "unit_id", "leaf", "lines", "garbled"}|{"source", "missing": True}]}`; IA page found via the compare home's passages whose citation names that session/page, then its unit traced (cached).

- [ ] Tests: the same page from two test units and an IA unit come back as three columns with garbled shares; a page absent from one source shows missing; previous/next keys.
- [ ] Implement API + a Compare tab in viewer.html; commit; PR into feature/templatemerge.
