# Congressional Globe source: build plan (2026-12-20)

Design: the "Plan: pre-1873 Congressional debates in Record search" doc (Carter approved
2026-12-20, Internet Archive as the source) and its Phase 0 results. Annals and Register follow
later on the same pieces.

## What we build

A `globe` source (1833-1873) in `crecsearch.sources.globe`, registered like the others, that
reads Internet Archive's public-domain microfilm of the Globe (collection
`pub_united-states-congress-congressional-globe`, about 2,500 items, 115,000 pages).

- **Network:** through the existing `GovInfo` client's `content(url)` (rate limits, retries,
  back-off, pause, redirects; the api key is only ever sent to api.govinfo.gov, so archive.org
  never sees it). `govinfo.py` stays the only module that touches the network. No key is
  needed when only key-free sources run (`needs_key = False` on the source). The transport uses
  the system trust store through `truststore` when it is installed (the Mac's network inspects
  HTTPS; Python's bundled roots reject archive.org there).
- **Unit = one Internet Archive item** (an issue of ~17 pages, or a microfilm reel of up to
  ~1,300). `list_units` reads the collection once per run (advancedsearch, cached) and yields
  the items dated within the range. `fetch` downloads the item's `_chocr.html.gz` (word boxes)
  and `_page_numbers.json`, rebuilds each page's reading order, and keeps only the rebuilt text
  ("\f" between pages) plus per-page facts in the raw summary (~10 KB a page, not the 130 KB
  word-box file).
- **Column rebuild** (`crecsearch.columns`, from the Phase 0 script, rewritten with tests):
  parse chOCR (one span per character: whitespace between spans dropped); find column margins
  as peaks of where lines start (no equal-width assumption; this fixes Phase 0's one-column
  collapses); split a line where it crosses a margin at a gutter-sized gap or a printed rule
  ("|", "||", or a word ending in ! ) ] } near the margin); keep true full-width lines
  (headings) whole as band breaks; drop words left of the first margin (fused facing-page
  slivers) unless that would drop more than 10% of the page; running head first.
- **Printed page numbers** (`globe.page_numbers`): votes from Internet Archive's
  `page_numbers.json` and from digits in each page's running head, as offsets (page - leaf);
  each leaf takes the offset most of its neighbours (±6 leaves) agree on, with at least 3
  votes. Leaves with no agreed page (title pages, roman-numbered index pages) are left out and
  logged, never cited with a guess.
- **Dates, Congress and session** (`crecsearch.sessions`): the session table 1789-1875 from the
  House historian (history.house.gov/Institution/Session-Dates), a date between sessions after
  March 4 of an odd year being the Senate's special session (session 0, cited "Spec. Sess.").
  Each page's date comes from its running head (`Feb. 25,` / `1852.`), carried forward; the item's
  date is the fallback. The unit is filed under its first dated page's year.
- **Chamber**: carried forward from "IN SENATE" / "HOUSE OF REPRESENTATIVES" lines and appendix
  running heads ("Senate" / "Ho. of Reps."); "unknown" until one is seen.
- **Splitting:** `ocr.clean` with the agreed page numbers, `ocr.split_debates`,
  `make_passages`, as for the scanned Record. Each passage is flagged scanned.
- **Citation:** `Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)`; appendix items
  `Cong. Globe App., ...`; Bluebook ordinals (2d, 3d). Link: the Internet Archive page view
  of the leaf the passage starts on.

## Tasks (failing test first in each)

1. `sessions.py`: table, `session_of(day)`, `ordinal(n)`, special sessions.
2. `columns.py`: chOCR parser, margins, line splitting, slivers, bands; synthetic pages
   (1-3 columns, joined lines, rule glyphs, slivers, headings) read back in exact order.
3. Globe page numbers and running-head dates/chambers.
4. `GlobeSource`: list (cached search, year filter), fetch (rebuild, raw summary), parse,
   split, citations, links, probe; fake transport serving a synthetic item.
5. CLI: key optional when every selected source has `needs_key = False`; `truststore` in the
   transport when importable; README/source list; rulings in `docs/build-decisions.md`.
6. Full suite; PR into `feature/templatemerge`.
7. On the Mac (Carter): `index --source globe --only download`, then embed (Colab or Mac).

## Not in this build

Annals and Register (column-numbered: two numbers per page), a day-range search filter,
re-OCR of pages the rebuild can't fix, Congress.gov links.
