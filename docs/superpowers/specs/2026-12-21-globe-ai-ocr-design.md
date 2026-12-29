# Globe AI OCR trial: design

Date: 2026-12-21. Status: draft for Carter's approval. Thread: "Add pre-1873 Congressional debates to search".

## Intent

The Congressional Globe in the index today comes from Internet Archive (IA): microfilm scans OCR'd by
Tesseract, with columns rebuilt from word boxes. Congress.gov serves the same Globe as per-session PDFs
(`congress-33-session-1-part-1.pdf`, ...) from much better scans; Carter is downloading them by hand-run
curl (20 s apart) into `globe-pdfs/` on his Mac, special sessions included. The aim is cleaner text, so
searches find what is there and passages read properly in a brief.

Before any full run, Carter wants a **small trial**: OCR 5 of the downloaded PDFs with **two AI reading
models** on Colab, and judge them **page by page in the existing viewer** (`crecsearch inspect`), with a
**side-by-side mode** that shows one printed page as each model read it and as IA read it. The final
OCR step must stay a **lightweight script built on an OCR library**.

## Goals

- A short Colab-run script that OCRs given PDFs (all pages, or the first N) with one named engine and
  writes each page's result to Drive; resumable page by page.
- The two engines: **PaddleOCR-VL** (best score per dollar on old printed books in the 2026 comparisons)
  and **dots.mocr** (best on two-column pages). Both return a page as labelled blocks in reading order
  (page header, title, text, footnote, ...) with positions.
- An import step on the Mac that turns each engine's output into units of a Globe-family source
  (`globe-paddle`, `globe-dots`) in a small test index `~/CRECSearch-ocrtest`, so the existing Globe
  reading logic gives printed pages, dates, sessions, App. flag, chambers, debates and passages, exactly
  as for IA.
- The viewer shows those units like the IA Globe (leaf-by-leaf trace, garbled-word share), with the page
  image from the local PDF.
- A side-by-side view: for one printed page (session, App. or not, page number): the scan, then the
  page's kept text from globe-paddle, globe-dots and IA (from the main index `~/CRECSearch`), in columns,
  each with its garbled-word share; previous/next page; "not found" where a source lacks that page.
- A per-PDF, per-engine summary printed by the import: pages, pages with an agreed printed page, share of
  garbled words, seconds per page on Colab, and the estimated cost and time of the full Globe (~115,000
  pages) with that engine.

## Non-goals

- No full-Globe OCR run, no embedding, no change to the Globe in `~/CRECSearch`.
- No word-by-word diff (Carter: not needed).
- No Tesseract or Apple Vision run in this trial (IA's Tesseract text is the baseline).
- Annals and Register of Debates: later.

## Anti-goals

- Any scripting around Congress.gov's bot check. The trial only reads PDFs already on disk.
- A heavy pipeline: the OCR script stays one file, an engine per small function.
- Touching `~/CRECSearch` (read-only, for the IA column).

## Constraints

- Colab (L4 by default; A100 if available), files via Google Drive, like the earlier embed runs.
- The Mac stays the place for the index and the viewer; the viewer opens indexes read-only.
- The Globe reading logic (`crecsearch.sources.globe`) needs per page a running head and the body text
  in reading order; page numbers come from votes over heads, sessions from votes over heads, title pages,
  days and years (rulings G1-G10 in docs/build-decisions.md).
- Failing test first for every behaviour; keep pytest green.
- Build on `feature/templatemerge`: it holds the Globe source exactly as it produced the IA baseline
  (PR 16 merged) and the viewer (PRs 18-20).
- The compare view's IA column needs the IA Globe embedded in `~/CRECSearch` (done on Colab on
  2026-12-20 and unpacked by Carter); a page it can't find shows "not found", never an error.

## Approaches considered

1. **Each engine as its own Globe-family source in a test index, viewed in the existing viewer.** Reuses
   all Globe reading code and the viewer. **Picked, with 2.**
2. **Plus a side-by-side compare view in the viewer** (scan and three texts in columns). Carter asked for
   it, without the word diff; a couple of hours. **Picked.**
3. Plain text output only (no blocks): lightest, but the models drop or misplace the running head, and
   page numbers and sessions would need new code. Rejected.

## Design

### 1. OCR script (Colab): `crecsearch/scripts/ocr_pdfs.py`

```
python ocr_pdfs.py --engine paddle|dots --pdfs DIR --out DIR [--files NAME ...] [--pages N] [--dpi 200]
```

- For each PDF (sorted, or `--files`), each page 1..N: render with pypdfium2. If the page is a single
  embedded scan image, use it at native resolution instead (no resampling); otherwise render at `--dpi`.
- Run the engine; write `OUT/<pdf stem>/<engine>/p0001.json` atomically (`.tmp` then rename); skip pages
  already written (resume after a Colab disconnect).
- Page JSON: `{"pdf", "page", "engine", "model", "model_version", "width", "height", "seconds",
  "blocks": [{"label", "bbox": [x0, y0, x1, y1], "text"}]}` with labels normalised to: `header`, `title`,
  `text`, `footnote`, `footer`, `table`, `other`, blocks in the engine's reading order.
- If the PDF already has a text layer, also write `OUT/<pdf stem>/pdftext/p0001.json` (same shape, one
  block per line, label `text`) as a third, free comparison.
- Engines: `paddle` (PaddleOCR-VL through the `paddleocr` package's VL pipeline) and `dots` (dots.mocr,
  layout-and-text prompt, run with vLLM or transformers). Exact package versions and model revisions are
  pinned in the script header and recorded in each page JSON.
- A short Colab notebook cell list in the script docstring (install, mount Drive, run), as for the embed
  notebook.

### 2. Import (Mac): `crecsearch/scripts/import_ocr.py`

```
python import_ocr.py OUT --pdfs ~/.../globe-pdfs --home ~/CRECSearch-ocrtest
```

- One unit per PDF per engine, source `globe-<engine>` (and `globe-pdftext` if present); unit id = PDF
  stem.
- Raw summary in the Globe shape: per page (leaf = PDF page - 1): `head` = the page's `header` blocks
  (and a block above all text blocks that reads like a running head), `ia` = "", body = the other blocks'
  text in reading order (footers and lone page numbers dropped by the existing code). Plus `"session":
  [congress, session]` and `"appendix"` from the file name. Names are parsed by one pattern
  (`congress-C-session-S-part-P.pdf` and the appendix and special-session forms, taken from an `ls` of
  Carter's `globe-pdfs/` before building); a name that doesn't match is refused and listed, never
  guessed. (Builder's call, marked.)
- Writes raw files and progress rows (stage `downloaded`) with the indexer's own helpers; no embedding.
- Links: each unit's PDF link is its Congress.gov URL (`https://www.congress.gov/congressional-globe/<stem>.pdf`,
  page `#page=N`); the viewer's page image comes from the local copy in `--pdfs`.
- Prints the summary table (Goals, last item). Cost uses Colab pay-as-you-go: compute units per hour
  for the GPU that ran (read from the run, or `--units-per-hour`) times $0.10 a unit, as the embed
  notebook does. (Builder's call, marked.)

### 3. Globe source changes

- `globe-paddle`, `globe-dots`, `globe-pdftext` registered as Globe-family sources (GlobeSource with
  another name; no listing or fetching: imported only), off by default.
- A session given in the summary (from the file name) is a strong vote (weight 10, like a title page);
  an appendix flag from the file name is the default for runs that show no title.

### 4. Viewer changes

- Globe-family sources get the Globe trace (today keyed on the name `globe`).
- Page images from a local PDF folder: `crecsearch inspect --pdfs DIR` (rendered with pypdfium2).
- Side-by-side: `crecsearch inspect --home ~/CRECSearch-ocrtest --compare ~/CRECSearch` adds a "Compare"
  view: pick a page in any Globe-family unit; columns = scan (local PDF), then each Globe-family source's
  kept text for the same (session, App., printed page), each with garbled-word share. The IA page is found
  through the main index's passages for that citation, then that unit is traced (cached per unit).
  Previous/next printed page. Read-only on both homes.

### 5. The trial

- Five PDFs spread over the years (builder's pick from what is downloaded: about 23d, 29th, 33d, 37th and
  42d Congresses, one of them an Appendix part), first 100 pages each, both engines; then the whole five
  files if Carter wants after seeing them.
- Estimated: Paddle well under an hour, dots 2-3 hours for the whole five on an L4 (to be measured).

## Left to the builder

- Which exact five files, the native-image check, label mapping per engine, the running-head heuristic
  for blocks the engine didn't label as header, the compare view's layout, and how the IA page is looked
  up (citation in record.db vs page maps), within the rules above.
