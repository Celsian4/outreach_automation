# Record Search Website Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Turn the website's existing Record search page into the approved search site: one command starts it on the Mac, results come as ranked Debates and Statutes tabs that can be paged through, and a bound-Record passage can be seen highlighted on its scanned page.

**Architecture:** Search logic stays in `crecsearch`: the engine is split into "rank once" and "open a slice", the keyword side ranks inside the FTS index before touching passage rows, and a new `locate` module places a passage on a PDF page from the PDF's own word positions. The website (`webapp`) only asks and formats: it keeps the last ranked lists in memory, renders the new page from Jinja templates with native inputs styled by its own CSS and enhanced by one script, and gains a local mode (no sign-in, loopback only) started by `python -m webapp.local`.

**Tech Stack:** Python 3.10+, SQLite FTS5, numpy, FastAPI + Jinja2 + uvicorn, vanilla JS and CSS, pypdfium2 + pillow (optional, for page images and word positions), pytest.

**Spec:** `docs/superpowers/specs/2026-12-28-record-search-website-design.md` (approved by Carter 2026-12-29: "Build as designed"). Look reference: the clickable mock-up, source in `/mnt/project-files/search-website/mockup/Main.dc.html` (colours, spacing, wording).

## Global Constraints

- The index is opened read-only (`Index(home, readonly=True)`); nothing is ever written under the index folder.
- The searcher's words and passage text never leave the machine. The only outside requests are for page images, to `https://www.govinfo.gov` and `https://archive.org` public links stored in the index, with no key and no search words.
- Fonts and scripts are served by the site. The CSP stays `default-src 'self'`: no inline `<script>`, no `style="…"` attributes in any template (sizes that depend on data go through SVG attributes, `<progress>`, or JS setting `element.style`).
- Search logic lives in `crecsearch`; `webapp` only asks and formats.
- Every default is a site setting (`webapp/db.py` `DEFAULTS`) editable on the Settings page, with the defaults in the spec's Settings table.
- Citations are shown exactly as stored (`Passage.citation`).
- No deploy file changes (`Dockerfile`, `deploy/`). Server mode keeps sign-in on every route; pypdfium2 and pillow stay optional there.
- A failing test first for every change; `python -m pytest` from the repo root stays green (baseline: 1,607 passed, 2 skipped).
- Look: navy `#16314f`, band `#eef3f8`, ink `#16202b`, muted `#44546a`, lines `#c9d5e2`, passage highlight `rgba(255, 214, 0, 0.32)`, word highlight `rgba(240, 90, 0, 0.45)`, `<mark>` `#fff3a8`; Source Serif 4 for headings and quoted text, Inter for controls; every control at least 44px tall and custom-styled.
- Rulings in `docs/build-decisions.md` stand, S5 in particular (the Record and the Statutes are ranked separately).
- Run tests with `/home/user/venv/bin/python -m pytest` in the cloud container; on the Mac it is `.venv/bin/python`.

## Review Focus

1. The index is replaced, or goes missing, while the site is running: a kept ranked list from the old index must never be served, and the page says the index is missing instead of erroring. (Tasks 8, 12)
2. GovInfo or the Internet Archive is slow or unreachable when "See it on the page" is clicked: the pane shows the passage's text with a plain note, and searching keeps working. (Task 10)
3. A stored link the pane cannot use: no `#page`, a page past the end of the PDF, another host, `http:`. It falls back to text and never fetches from a host outside the two allowed. (Tasks 4, 10)
4. Two searches at once (double click, two tabs): one query embedding at a time, kept lists stay consistent, both answers are right. (Task 8)
5. Back, Forward and Reload after "Show the next 25": the address's `shown` brings back exactly that many results, and a `shown` or `start` that is not a sensible number does not error. (Task 8)

## File Structure

`crecsearch/src/crecsearch/`
- `index.py` (modify): keyword ranking inside FTS; `passage_meta`, `passage`, `chambers`.
- `search.py` (modify): `Timings`, `RankedDebate`, `Ranking`, `rank`, `open_page`; `search` rebuilt on them.
- `groups.py` (new): which sources are ranked together (`Group`, `search_groups`) and how a source is described (`SourceInfo`, `source_info`).
- `sources/*.py` (modify): each source carries its own `label`, `about`, `text_from`, `cite`; Statutes also `chamber_labels`.
- `pagecache.py` (moved from `viewer/pdfcache.py`): PDF and leaf-image cache, renderer, plus `page_link`.
- `locate.py` (new): word positions of a PDF page, and placing a passage on them.
- `cli.py`, `viewer/server.py` (modify): import moves; `_search_groups` becomes a thin adapter.

`webapp/src/webapp/`
- `db.py`, `app.py` (modify): new settings, `searches` table, local mode in `_Guard` and `create_app`.
- `local.py` (new): the start command.
- `rankings.py` (new): the kept ranked lists.
- `search.py` (modify): parsing the address, groups and tabs, paging, timings, export, status and warm-up.
- `pagepane.py` (new): `/record/pane`, `/record/page.png`.
- `history.py` (new): past searches.
- `compare.py` (new): the Compare settings page.
- `templates/`: `record_base.html` (new), `record.html` (rewritten), `_record_results.html` (new), `record_debate.html` (rewritten), `record_history.html` (new), `record_compare.html` (new), `settings.html` (modify).
- `static/`: `record.css` (new), `record.js` (rewritten), `inter-latin.woff2`, `source-serif-4-latin.woff2`, `source-serif-4-latin-italic.woff2`, `FONTS-OFL.txt` (new; flat, so the existing `static/*` package-data glob ships them).

---

### Task 1: Keyword match ranks inside the keyword index first

**Files:**
- Modify: `crecsearch/src/crecsearch/index.py`
- Test: `crecsearch/tests/test_index.py`

**Interfaces:**
- Produces: `Index.fts(query_terms, filters, limit)` with the same signature and the same results as today; `Index.passage_meta(ids: Iterable[int]) -> dict[int, tuple[str, int, str]]` (source, year, chamber); `Index.passage(passage_id: str) -> Passage | None`; `Index.chambers() -> dict[str, set[str]]` (the chambers each source's debates have); module constant `_FTS_FETCH_MIN = 2000`.

- [ ] **Step 1: Write the failing tests**

```python
OLD_FTS = ("SELECT p.id, bm25(passages_fts) AS score FROM passages_fts "
           "JOIN passages p ON p.id = passages_fts.rowid WHERE passages_fts MATCH ?")

def reference_fts(ix, words, flt, limit):
    """The join query `fts` used before, kept here as the yardstick."""
    # the old body of Index.fts, verbatim, on ix.conn

FILTERS = [IndexFilters(), IndexFilters(year_from=1880), IndexFilters(year_to=1875),
           IndexFilters(chambers={"house"}), IndexFilters(sources={"statutes"}),
           IndexFilters(1870, 1890, {"senate"}, {"CRECB-scanned", "globe"})]

@pytest.mark.parametrize("flt", FILTERS)
@pytest.mark.parametrize("limit", [1, 3, 500])
def test_fts_matches_the_join_query(fts_corpus, flt, limit):
    for words in (["tariff"], ["tariff", "wool", "duty"], ["absentword"]):
        assert fts_corpus.fts(words, flt, limit) == reference_fts(fts_corpus, words, flt, limit)

def test_fts_fetches_again_when_filters_drop_rows(fts_corpus, monkeypatch):
    monkeypatch.setattr(index_mod, "_FTS_FETCH_MIN", 2)
    flt = IndexFilters(sources={"statutes"})
    assert fts_corpus.fts(["tariff"], flt, 5) == reference_fts(fts_corpus, ["tariff"], flt, 5)

def test_fts_ranks_without_joining_passages(fts_corpus):
    seen = []
    fts_corpus.conn.set_trace_callback(seen.append)
    fts_corpus.fts(["tariff"], None, 3)
    assert not any("JOIN passages" in s for s in seen)

def test_passage_meta_passage_and_chambers(fts_corpus):
    rowid, _ = fts_corpus.fts(["tariff"], None, 1)[0]
    p = fts_corpus.passages([rowid])[0]
    assert fts_corpus.passage_meta([rowid, 10**9]) == {rowid: (p.source, ANY_YEAR, ANY_CHAMBER)}  # exact values from the fixture
    assert fts_corpus.passage(p.passage_id) == p and fts_corpus.passage("nope") is None
    assert fts_corpus.chambers() == {"CRECB-scanned": {"senate", "house"}, "globe": {"house"}, "statutes": {"public-law"}}
```

`fts_corpus` is a read-only index of three sources (`CRECB-scanned` 1875 senate and 1885 house, `globe` 1860 house, `statutes` 1890 public-law), about 40 passages, where "tariff" appears in every source with differing counts so BM25 scores differ and some tie.

- [ ] **Step 2: Run them and see them fail** — `python -m pytest crecsearch/tests/test_index.py -k "fts or passage_meta" -q`; expected: `test_fts_ranks_without_joining_passages` and the `passage_meta` test fail (attribute missing / JOIN seen).

- [ ] **Step 3: Implement.** `fts` runs `SELECT rowid, bm25(passages_fts) AS score FROM passages_fts WHERE passages_fts MATCH ? ORDER BY score, rowid LIMIT ?` with a fetch size of `limit` when there are no filters, else `max(limit * 8, _FTS_FETCH_MIN)`; looks up `passage_meta` for the fetched rowids it has not looked up yet; keeps rows that exist and pass the filters; returns the first `limit`. When fewer than `limit` pass and the fetch came back full, it multiplies the fetch size by 8 and runs again. Rows whose passage is gone are dropped, as the join dropped them.

- [ ] **Step 4: Run the tests** — same command plus `crecsearch/tests/test_search.py`; expected: all pass.

- [ ] **Step 5: Commit** — `git commit -m "Rank keyword matches inside the keyword index before opening passages"`.

### Task 2: Rank once, open a slice, time each step

**Files:**
- Modify: `crecsearch/src/crecsearch/search.py`
- Test: `crecsearch/tests/test_search.py`

**Interfaces:**
- Consumes: Task 1's `Index.fts`.
- Produces:

```python
@dataclass(frozen=True)
class Timings:                 # milliseconds
    embed: float = 0.0         # turning the words into a vector
    scan: float = 0.0          # meaning match: scoring every passage
    lookup: float = 0.0        # meaning match: finding the matches' debates
    keyword: float = 0.0       # exact-word match
    group: float = 0.0         # grouping passages into debates and ranking them
    open: float = 0.0          # opening the results shown
    @property
    def total(self) -> float: ...
    def plus(self, other: "Timings") -> "Timings": ...   # field-wise sum

@dataclass(frozen=True)
class RankedDebate:
    debate_id: str
    score: float
    matched: int
    total: int
    hits: tuple[tuple[float, int], ...]   # (score, passage rowid) to show: best first, at most 3

@dataclass(frozen=True)
class Ranking:
    query: str
    words: tuple[str, ...]
    debates: tuple[RankedDebate, ...]     # best first, at most `keep`
    found: int                            # debates ranked before the cut
    timings: Timings

def rank(index, embedder, query, *, filters, settings, keep=None, qvec=None) -> Ranking
def open_page(index, ranking, start: int, count: int) -> tuple[list[DebateHit], float]   # hits, ms spent
```

`SearchResult` gains `timings: Timings`. `search()` keeps its signature and results: it is `rank(keep=settings.results)` then `open_page(0, settings.results)`, and still reports `coverage` and `elapsed_ms`.

- [ ] **Step 1: Write the failing tests**

```python
@pytest.mark.parametrize("meaning_pct", [0, 70, 100])
def test_rank_then_open_equals_search(tmp_path, emb, meaning_pct):
    ix = _three_eras(tmp_path, emb)
    s = SearchSettings(meaning_pct=meaning_pct)
    ranking = rank(ix, emb, "tariff wool", filters=ALL, settings=s)
    assert open_page(ix, ranking, 0, s.results)[0] == search(ix, emb, "tariff wool", filters=ALL, settings=s).debates

def test_open_page_slices_join_up(tmp_path, emb):      # corpus of 9 matching debates
    r = rank(ix, emb, "tariff", filters=ALL, settings=SETTINGS)
    whole = open_page(ix, r, 0, 9)[0]
    assert whole == open_page(ix, r, 0, 4)[0] + open_page(ix, r, 4, 5)[0]
    assert open_page(ix, r, 9, 5)[0] == [] and open_page(ix, r, -3, 2)[0] == whole[:2]

def test_keep_cuts_the_list_and_reports_how_many_were_found(tmp_path, emb):
    r = rank(ix, emb, "tariff", filters=ALL, settings=SETTINGS, keep=2)
    assert len(r.debates) == 2 and r.found == 9

def test_each_step_is_timed(tmp_path, emb, monkeypatch):
    ticks = iter(range(0, 10_000, 5))                    # each look at the clock is 5 s later
    monkeypatch.setattr(search_mod, "_now", lambda: next(ticks))
    res = search(ix, emb, "tariff", filters=ALL, settings=SETTINGS)
    t = res.timings
    assert min(t.embed, t.scan, t.lookup, t.keyword, t.group, t.open) > 0
    assert t.total == t.embed + t.scan + t.lookup + t.keyword + t.group + t.open

def test_rank_uses_a_vector_it_is_given(tmp_path, emb):
    class NoQuery(FakeEmbedder):
        def query(self, text): raise AssertionError("embedded again")
    r = rank(ix, NoQuery(DIMS), "tariff", filters=ALL, settings=SETTINGS, qvec=emb.query("tariff"))
    assert r.debates
```

- [ ] **Step 2: Run and see them fail** — `python -m pytest crecsearch/tests/test_search.py -q`; expected: ImportError on `rank`.

- [ ] **Step 3: Implement.** `_rank` becomes `rank`: everything up to the sorted `scored` list is unchanged, then each entry becomes a `RankedDebate` whose `hits` are `hits[:1] + [h for h in hits[1:] if is_match(h[1])][:2]`, and the list is cut at `keep` (None keeps all). `open_page` is the old loop over `scored[start:start + count]` (a negative `start` counts as 0), still skipping debates and passages deleted since the scan. `_meaning` returns its scan and lookup times: the `passage_facts` call on the kept rows and the `alive` filter are `lookup`, the rest is `scan`. A step that did not run is 0.

- [ ] **Step 4: Run** — `python -m pytest crecsearch/tests -q`; expected: all pass, including every existing search and CLI test unchanged.

- [ ] **Step 5: Commit** — `git commit -m "Split search into rank and open_page, and time each step"`.

### Task 3: Result groups and source descriptions

**Files:**
- Create: `crecsearch/src/crecsearch/groups.py`
- Modify: `crecsearch/src/crecsearch/cli.py` (`_search_groups`, `RECORD_GROUP`, `CHAMBERS`), `sources/crecb_scanned.py`, `sources/govinfo_articles.py`, `sources/globe.py`, `sources/statutes.py`
- Test: `crecsearch/tests/test_groups.py`

**Interfaces:**
- Produces:

```python
RECORD_GROUP = "Congressional Record"
RECORD_CHAMBERS = ("senate", "house", "extensions", "digest")

@dataclass(frozen=True)
class Group:
    title: str
    sources: frozenset[str]
    chambers: frozenset[str] | None      # None: no restriction
    own: frozenset[str]                  # every chamber, or kind of statute, its sources have
    hidden: frozenset[str]               # left out unless asked for (private laws)
    def narrowed(self, wanted: Iterable[str]) -> "Group | None"   # chambers = wanted & own; None when empty

def search_groups(registry, indexed: Iterable[str], *, sources: Iterable[str] | None = None,
                  private: bool = False, no_index_pages: bool = False) -> list[Group]

@dataclass(frozen=True)
class SourceInfo:
    name: str; label: str; about: str; text_from: str; cite: str
    group: str; chamber_labels: dict[str, str]; has_index_pages: bool

def source_info(registry, name: str) -> SourceInfo
```

`search_groups` returns the Record group first, exactly as `cli._search_groups` builds them today when no `--chamber` is given. `cli._search_groups` keeps its signature and return value: it calls `search_groups`, and with `--chamber` it replaces each group by `group.narrowed(args.chamber)`, dropping the empty ones.

Source wording (each source's own attributes; `source_info` reads them with `getattr` and falls back to `label = name`, empty strings, `group = RECORD_GROUP`):

| Source | `label` | `about` | `text_from` |
| --- | --- | --- | --- |
| `CRECB-scanned` | Congressional Record (bound volumes) | The official record of what was said in Congress, as printed in the permanent bound volumes. | Text read from GovInfo's scans of the printed pages, so some words are misread. |
| `CRECB-digital` | Congressional Record (bound volumes, digital) | The official record of what was said in Congress, as printed in the permanent bound volumes. | GovInfo's digital text. |
| `CREC` | Congressional Record (daily edition) | The official record of what was said in Congress, as printed each day. | GovInfo's digital text. |
| `globe` | Congressional Globe | Debates in Congress from 1833 to 1873, before the Congressional Record began. | Text read from Internet Archive scans of microfilm, so some words are misread. |
| `globe-paddle` and other imported Globe sources | Congressional Globe (new scan reading) | Debates in Congress from 1833 to 1873, before the Congressional Record began. | Text read by newer software from the Library of Congress's page scans. |
| `statutes` | Statutes at Large | Every law and resolution of Congress as officially printed, from 1789 on. | GovInfo's digital text. Not a scan. |

`cite` is one real citation in the source's own format, produced in the test by calling that source's own citation function. Statutes `chamber_labels`: `{"public-law": "Public laws", "private-law": "Private laws", "resolution": "Resolutions", "proclamation": "Proclamations", "treaty": "Treaties", "other": "Other"}`. `has_index_pages` is the source's `imported` flag.

- [ ] **Step 1: Write the failing tests** in `test_groups.py`:

```python
INDEXED = ["CRECB-scanned", "globe", "statutes"]

def test_record_first_and_statutes_apart():
    record, statutes = search_groups(DEFAULT_REGISTRY, INDEXED)
    assert record.title == RECORD_GROUP and record.sources == {"CRECB-scanned", "globe"} and record.chambers is None
    assert statutes.title == "Statutes at Large" and "private-law" not in statutes.chambers
    assert statutes.chambers == statutes.own - {"private-law"} and statutes.hidden == {"private-law"}

def test_private_and_chosen_sources():
    (statutes,) = search_groups(DEFAULT_REGISTRY, INDEXED, sources=["statutes"], private=True)
    assert statutes.chambers is None or "private-law" in statutes.chambers

def test_no_index_pages_only_narrows_groups_with_imported_sources():
    record, _ = search_groups(DEFAULT_REGISTRY, INDEXED + ["globe-paddle"], no_index_pages=True)
    assert record.chambers is not None and not {"index", "unnumbered"} & record.chambers and "unknown" in record.chambers

def test_narrowed():
    record, statutes = search_groups(DEFAULT_REGISTRY, INDEXED)
    assert record.narrowed({"senate"}).chambers == {"senate"} and record.narrowed({"treaty"}) is None
    assert statutes.narrowed({"private-law", "treaty"}).chambers == {"private-law", "treaty"}

@pytest.mark.parametrize("name", DEFAULT_REGISTRY.available())
def test_every_source_describes_itself(name):
    info = source_info(DEFAULT_REGISTRY, name)
    assert info.label and info.about and info.text_from and info.cite and info.label != name

def test_unknown_source_falls_back_to_its_name():
    assert source_info(DEFAULT_REGISTRY, "mystery").label == "mystery"
```

- [ ] **Step 2: Run and see them fail** — `python -m pytest crecsearch/tests/test_groups.py -q`; expected: ModuleNotFoundError.
- [ ] **Step 3: Implement** `groups.py`, the source attributes, and the `cli._search_groups` adapter (`cli.RECORD_GROUP` and `cli.CHAMBERS` become re-exports).
- [ ] **Step 4: Run** — `python -m pytest crecsearch/tests -q`; expected: all pass, `test_cli.py` unchanged.
- [ ] **Step 5: Commit** — `git commit -m "Move result grouping out of the CLI; sources describe themselves"`.

### Task 4: Page-image code both the viewer and the website can use

**Files:**
- Move: `crecsearch/src/crecsearch/viewer/pdfcache.py` to `crecsearch/src/crecsearch/pagecache.py` (`git mv`)
- Modify: `crecsearch/src/crecsearch/cli.py`, `viewer/server.py`, `crecsearch/tests/test_viewer.py` (imports only)
- Test: `crecsearch/tests/test_pagecache.py`

**Interfaces:**
- Produces: everything `pdfcache` exported, now from `crecsearch.pagecache`, plus:

```python
@dataclass(frozen=True)
class PageLink:
    kind: str        # "pdf": a GovInfo PDF; "leaf": an Internet Archive page image
    url: str         # the PDF's address without its fragment ("" for a leaf)
    page: int        # from 0: the PDF page, or the leaf
    ident: str = ""  # the Internet Archive item, for a leaf

def page_link(pdf_url: str) -> PageLink | None
```

- [ ] **Step 1: Write the failing tests**

```python
@pytest.mark.parametrize("url, want", [
    ("https://www.govinfo.gov/content/pkg/P/pdf/G.pdf#page=3", PageLink("pdf", "https://www.govinfo.gov/content/pkg/P/pdf/G.pdf", 2)),
    ("https://www.govinfo.gov/content/pkg/P/pdf/G.pdf", PageLink("pdf", "https://www.govinfo.gov/content/pkg/P/pdf/G.pdf", 0)),
    ("https://archive.org/details/some_item-1/page/n41/mode/1up", PageLink("leaf", "", 41, "some_item-1")),
    ("http://www.govinfo.gov/content/pkg/P/pdf/G.pdf", None),
    ("https://example.org/x.pdf#page=2", None),
    ("https://www.govinfo.gov/content/pkg/P/pdf/G.pdf#page=0", None),
    ("https://www.govinfo.gov/content/pkg/P/pdf/G.pdf#page=x", None),
    ("https://archive.org/details/some_item-1", None),
    ("", None),
])
def test_page_link(url, want):
    assert page_link(url) == want
```

- [ ] **Step 2: Run and see it fail** — `python -m pytest crecsearch/tests/test_pagecache.py -q`; expected: ModuleNotFoundError.
- [ ] **Step 3: Move the file, fix the three imports, add `PageLink` and `page_link`.** A link is a "pdf" only when its scheme is `https`, its host is in `ALLOWED_HOSTS` and its path ends in `.pdf`.
- [ ] **Step 4: Run** — `python -m pytest crecsearch/tests/test_pagecache.py crecsearch/tests/test_viewer.py crecsearch/tests/test_cli.py -q`; expected: all pass.
- [ ] **Step 5: Commit** — `git commit -m "Move the page cache where the website can share it; read page links"`.

### Task 5: Place a passage on its scanned page

**Files:**
- Create: `crecsearch/src/crecsearch/locate.py`
- Create: `crecsearch/tests/fixtures/CRECB-1873/GPO-CRECB-1873-pt1-v1-2-1.page3.pdf` (PDF page 3, printed page 5, cut from the public GovInfo PDF with pypdf; about 430 KB; add its name to that folder's `manifest.json` if the fixtures-present test lists files)
- Test: `crecsearch/tests/test_locate.py`

**Interfaces:**
- Produces:

```python
MIN_SHARE = 0.6   # of the passage's words inside the placed stretch that must be found on the page
MIN_WORDS = 8     # a shorter placed stretch is not trusted (a shorter passage must be found whole)
MIN_RUN = 3       # words in a row that must agree before a match counts

@dataclass(frozen=True)
class Word:  text: str; x0: float; y0: float; x1: float; y1: float    # fractions of the page, origin top-left
@dataclass(frozen=True)
class Box:   x0: float; y0: float; x1: float; y1: float

@dataclass(frozen=True)
class Placement:
    bands: tuple[Box, ...]     # the passage: one box per printed line, never across the gutter
    marks: tuple[Box, ...]     # the searcher's words inside it
    starts_before: bool        # the passage began on an earlier page
    continues: bool            # the passage runs on past this page

def page_count(pdf: bytes) -> int                       # needs pypdfium2, else RendererMissing
def page_words(pdf: bytes, page: int) -> list[Word]     # reading order; IndexError past the end
def place(text: str, spans: Sequence[tuple[int, int]], words: Sequence[Word]) -> Placement | None
```

- [ ] **Step 1: Write the failing tests.** A helper lays out words: `layout([["1873.", "CONGRESSIONAL", "RECORD."], ["The", "tariff", ...], ...], x=0.08)` gives one `Word` per token, lines 0.02 apart, each word 0.01 per character wide.

```python
def test_places_a_passage_and_marks_the_searchers_words():
    words = layout([HEAD, LINE1, LINE2, LINE3])
    text = " ".join(LINE1 + LINE2 + LINE3)
    at = text.index("wool")
    got = place(text, [(at, at + 4)], words)
    assert len(got.bands) == 3 and not got.starts_before and not got.continues
    assert [round(b.y0, 2) for b in got.bands] == [0.02, 0.04, 0.06]          # the head line is not in it
    assert got.marks == (box_of(words, "wool"),)

def test_a_word_broken_at_a_line_end_still_matches():
    words = layout([LINE1 + ["contin-"], ["ued"] + LINE2])
    assert len(place(" ".join(LINE1 + ["continued"] + LINE2), [], words).bands) == 2

def test_a_passage_that_runs_onto_the_next_page():
    first, second = layout([LINE1, LINE2]), layout([HEAD, LINE3, LINE4])
    text = " ".join(LINE1 + LINE2 + LINE3 + LINE4)
    assert place(text, [], first).continues and not place(text, [], first).starts_before
    assert place(text, [], second).starts_before and not place(text, [], second).continues

def test_columns_are_never_joined_across_the_gutter():
    words = layout([LINE1, LINE2], x=0.08) + layout([LINE3, LINE4], x=0.55)    # same heights, two columns
    got = place(" ".join(LINE1 + LINE2 + LINE3 + LINE4), [], words)
    assert len(got.bands) == 4 and all(b.x1 < 0.5 or b.x0 > 0.5 for b in got.bands)

def test_a_passage_that_is_not_on_the_page_is_not_placed():
    assert place("entirely different words about another subject altogether here", [], layout([LINE1, LINE2])) is None

def test_scattered_single_words_are_not_a_placement():
    assert place(" ".join(SHUFFLED_COMMON_WORDS), [], layout([LINE1, LINE2, LINE3])) is None

def test_a_misread_word_or_two_does_not_stop_it():     # 2 of 30 words differ
    assert place(text_with_two_misreads, [], words) is not None

@pytest.mark.skipif(not can_render(), reason="needs pypdfium2")
def test_real_page_words_and_placement():
    pdf = (FIXTURES / "CRECB-1873" / "GPO-CRECB-1873-pt1-v1-2-1.page3.pdf").read_bytes()
    assert page_count(pdf) == 1
    words = page_words(pdf, 0)
    assert len(words) > 1500 and all(0 <= w.x0 < w.x1 <= 1 and 0 <= w.y0 < w.y1 <= 1 for w in words)
    assert words[1].text == "CONGRESSIONAL" and words[1].y0 < 0.1                 # the running head, at the top
    passage = " ".join(w.text for w in words[400:520])                           # 120 words of the page itself
    got = place(passage, [], words)
    assert got and len(got.bands) >= 8 and all(b.x1 < 0.52 or b.x0 > 0.48 for b in got.bands)
    with pytest.raises(IndexError):
        page_words(pdf, 1)
```

- [ ] **Step 2: Run and see them fail** — `python -m pytest crecsearch/tests/test_locate.py -q`; expected: ModuleNotFoundError.

- [ ] **Step 3: Implement `locate.py`.** `page_words` uses pypdfium2's text page: `get_text_range()` for the characters and `get_charbox(i)` for each one's box; characters between whitespace form a word; boxes are divided by the page's width and height and flipped so y grows downward. `place`:

```python
def _tokens(s):                       # [(token, start, end)], lower-cased, letters and digits only
    return [(m.group().lower(), m.start(), m.end()) for m in re.finditer(r"[^\W_]+", s)]

# page tokens: each Word's tokens, mapped to its index. A word ending in "-" that is the last
# on its line (the next word starts further left or lower) is joined to the next word's first token.
# passage tokens: _tokens(text).
blocks = [b for b in SequenceMatcher(None, passage, page, autojunk=False).get_matching_blocks()
          if b.size >= MIN_RUN]
# stretch = passage tokens from the first kept block's start to the last kept block's end
# placed  = sum of the kept blocks' sizes
# None unless stretch >= min(MIN_WORDS, len(passage)) and placed / stretch >= MIN_SHARE
# starts_before = first kept block starts at passage token >= MIN_WORDS
# continues     = at least MIN_WORDS passage tokens follow the last kept block
# highlighted page words = every word from a kept block, plus the words between two neighbouring
#   kept blocks when at most 5 page words lie between them
# bands: walk the highlighted words in page order; start a new band when the word is on another
#   line (its vertical middle is outside the band) or more than 0.04 of the page width to the
#   right of the band's end; a band is the union of its words' boxes
# marks: passage tokens overlapping a span -> their page words (through the kept blocks) -> boxes
```

- [ ] **Step 4: Run** — `python -m pytest crecsearch/tests/test_locate.py crecsearch/tests/test_fixtures_present.py -q`; expected: all pass.
- [ ] **Step 5: Commit** — `git commit -m "Place a passage on its scanned page from the PDF's word positions"`.

### Task 6: Settings for everything the page defaults

**Files:**
- Modify: `webapp/src/webapp/db.py`, `webapp/src/webapp/app.py` (`SETTING_MAX`, `SETTING_MIN`, `SETTING_LABELS`, `_validate_settings`, `settings_page`), `templates/settings.html`
- Test: `webapp/tests/test_app.py` (settings tests), `webapp/tests/test_record_search.py`

**Interfaces:**
- Produces: these `db.DEFAULTS` entries, all on the Settings page; `app.SETTING_FLAGS` (rendered as checkboxes, stored "0"/"1") and `app.SETTING_TEXT`; `_validate_settings(form, names=None)` validates only `names` when given.

| Name | Default | Min | Max | Label |
| --- | --- | --- | --- | --- |
| `search_year_from` (changed) | `0` | 0 | 2100 | Record search: first year filled in on the form (0 = no limit) |
| `search_year_to` | `0` | 0 | 2100 | Record search: last year filled in on the form (0 = no limit) |
| `search_keep` | `500` | 1 | 5000 | Record search: most results kept for one search |
| `search_default_sources` (text) | `` | | | Record search: sources ticked to begin with, separated by commas (blank = all) |
| `search_hide_index_pages` (flag) | `1` | | | Record search: hide index and table pages |
| `search_private_laws` (flag) | `0` | | | Record search: include private laws |
| `search_history_keep` | `200` | 0 | 5000 | Record search: past searches remembered for each person |
| `search_kept_lists` | `20` | 1 | 200 | Record search: ranked lists kept in memory |
| `search_page_cache_mb` | `2000` | 50 | 100000 | Record search: space for page images (MB) |
| `search_passages` | `1` | 1 | 3 | Record search: passages shown for each result |
| `search_excerpt_chars` | `300` | 50 | 2000 | Record search: length of an excerpt (characters) |

`search_results` is relabelled "Record search: results shown at a time". `search_default_sources` accepts names of letters, digits, `.`, `_`, `-`, and is stored as `a,b` without spaces.

- [ ] **Step 1: Write the failing tests**: the defaults read back with the values above; posting the settings form with the flag boxes unticked stores `"0"` and ticked stores `"1"`; `search_default_sources=" globe , statutes "` is stored as `"globe,statutes"` and `"a b;c"` is refused with the label in the message; `search_passages=4` is refused; `_validate_settings(form, names={"search_keep"})` returns only that name and ignores a missing `batch_hours`.
- [ ] **Step 2: Run and see them fail** — `python -m pytest webapp/tests/test_app.py -k setting -q`.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** — `python -m pytest webapp/tests -q`; expected: all pass (update the one existing test that expects `search_year_from` to default to 1873 on the form).
- [ ] **Step 5: Commit** — `git commit -m "Add the search page's defaults to the site settings"`.

### Task 7: Local mode and the start command

**Files:**
- Modify: `webapp/src/webapp/app.py` (`_Site`, `_Guard`, `create_app`, `render`, settings routes)
- Create: `webapp/src/webapp/local.py`
- Modify: `crecsearch/README.md` (a "Search website on the Mac" section: the command, its options, where settings, past searches and page images are kept, what leaves the Mac)
- Test: `webapp/tests/test_local.py`

**Interfaces:**
- Produces: `create_app(..., local: bool = False, page_download=None, page_fetch=None, warm: bool = True)`; in templates, `local` (bool); in local mode `request.state.user == "local"`.
- `webapp.local.main(argv=None, *, serve=None, open_browser=None) -> int` with options `--index DIR` (default `~/CRECSearch`), `--data DIR` (default: the index path with `-site` added, so `~/CRECSearch-site`), `--port N` (default 8766), `--no-browser`. `serve` defaults to `uvicorn.run`, `open_browser` to `webbrowser.open`.

Local mode rules, in `_Guard`: a request is answered only when its client address is `127.0.0.1` or `::1` and its `Host` header names `127.0.0.1`, `localhost` or `[::1]`; anything else gets 403 "This site only answers on this computer." There is no session: the user is `"local"` and the CSRF token is one random value made at start. `/` redirects to `/record`; only `/record…`, `/settings` and `/static/…` exist, every other path is 404. The Settings page lists, validates and saves only the `search_…` settings and hides the "Record index" build table's Mac hint. Server mode is untouched.

- [ ] **Step 1: Write the failing tests** (`local_client` = `TestClient(app, base_url="http://127.0.0.1:8766", client=("127.0.0.1", 50000))`):

```python
def test_local_mode_needs_no_sign_in(local_client):
    r = local_client.get("/record")
    assert r.status_code == 200 and "Sign out" not in r.text and "Batches" not in r.text

def test_local_mode_only_has_search_and_settings(local_client):
    assert local_client.get("/").headers["location"] == "/record"
    for path in ("/login", "/starter.xlsx", "/batches/x"):
        assert local_client.get(path).status_code == 404

@pytest.mark.parametrize("client, host", [(("10.0.0.5", 1), "127.0.0.1:8766"), (("127.0.0.1", 1), "evil.example"),
                                         (("127.0.0.1", 1), "192.168.1.20:8766")])
def test_local_mode_refuses_other_addresses(local_app, client, host):
    c = TestClient(local_app, base_url=f"http://{host}", client=client)
    assert c.get("/record").status_code == 403 and c.get("/static/record.css").status_code == 403

def test_local_settings_are_the_search_settings_and_save(local_client):
    page = local_client.get("/settings")
    assert "search_keep" in page.text and "lockout_failures" not in page.text
    r = local_client.post("/settings", data={**search_form(page.text), "search_keep": "300", "csrf": csrf_from(page.text)})
    assert r.status_code == 303 and 'name="search_keep" type="number" min="1" max="5000" step="1" value="300"' in local_client.get("/settings").text

def test_start_command(tmp_path):
    served, opened = [], []
    home = tmp_path / "CRECSearch"; home.mkdir()
    code = local.main(["--index", str(home), "--port", "8799"], serve=lambda app, **kw: served.append(kw),
                      open_browser=opened.append)
    assert code == 0 and served == [{"host": "127.0.0.1", "port": 8799, "log_level": "warning"}]
    assert (tmp_path / "CRECSearch-site").is_dir() and not (home / "site.db").exists()
    assert opened == ["http://127.0.0.1:8799/record"]

def test_start_command_refuses_a_data_folder_inside_the_index(tmp_path, capsys):
    assert local.main(["--index", str(tmp_path), "--data", str(tmp_path / "site")], serve=fail, open_browser=fail) == 2
    assert "inside the index folder" in capsys.readouterr().err

def test_no_browser_flag(tmp_path): ...     # open_browser never called
def test_server_mode_still_asks_for_sign_in(data_dir, clock, indexed): ...   # /record -> 303 /login
```

- [ ] **Step 2: Run and see them fail** — `python -m pytest webapp/tests/test_local.py -q`.
- [ ] **Step 3: Implement.** `main` prints `Record search is running at http://127.0.0.1:<port>/record (Ctrl-C stops it).`, opens the browser one second after starting (a `threading.Timer`, which tests replace by calling `open_browser` directly when `serve` is injected), and turns `OSError` on a busy port into `Port <port> is in use. Is the site already running? Try --port.` with exit code 1. The secret is `secrets.token_urlsafe(32)`, new at each start.
- [ ] **Step 4: Run** — `python -m pytest webapp/tests -q`; expected: all pass.
- [ ] **Step 5: Commit** — `git commit -m "Add local mode and the one-command start for the search site"`.

### Task 8: The search behind the page: tabs, kept lists, paging, timings

**Files:**
- Create: `webapp/src/webapp/rankings.py`
- Modify: `webapp/src/webapp/search.py`
- Test: `webapp/tests/test_rankings.py`, `webapp/tests/test_record_search.py`

**Interfaces:**
- Consumes: `rank`, `open_page`, `Timings` (Task 2); `search_groups`, `source_info`, `RECORD_GROUP` (Task 3); `Index.chambers` (Task 1); settings (Task 6).
- Produces:

```python
class KeptRankings:                      # webapp/rankings.py; safe across threads
    def __init__(self, limit: Callable[[], int]): ...
    def get(self, key) -> dict | None    # the lists of one search, {tab slug: Ranking}; marks it used
    def put(self, key, lists: dict) -> None   # forgets the least recently used beyond limit()
```

In `search.py`: `index_stamp(record_home) -> tuple` (inode, modified time and size of `record.db`); `excerpt(text, spans, width) -> tuple[str, list[tuple[int, int]], bool, bool]` (the cut text, the spans moved with it, whether the start and the end were cut); `tab_slug(title) -> str` (`"debates"` for the Record group, else the title lower-cased with other characters as `-`, so `"statutes-at-large"`).

The address (all optional but `q`): `q`; `source` (repeatable; none means the default-sources setting, else all); `from`, `to`; `chamber` (one of the chambers the chosen Record sources have); `kind` (repeatable kinds of statute; none means all but private laws, or all when the private-laws setting is on); `idx` (`1` hide index and table pages, `0` show; absent means the setting); `mix` (0 to 100, rounded to the nearest 5; absent means the setting); `per` (1 to 200; absent means the setting); `tab` (a tab slug; absent means the first tab with results); `shown` (how many results are shown: at least `per`, at most the kept-results setting).

Routes: `GET /record` (blank form), `GET /record/results` (the page), `GET /record/more` (the same address plus `start=N`: an HTML fragment of the next `per` result cards from the open tab, with the header `X-Record-Total`), `GET /record/export.xlsx` (the results shown in the open tab), `GET /record/debate/{id}`.

A results request: read the settings; build the groups (`search_groups` with the chosen sources, `private` from the setting, `no_index_pages` from `idx`), narrow the Record group by `chamber` and each other group by `kind`; look the search up in `KeptRankings` under `(index_stamp, q, sources, from, to, chamber, kinds, idx, mix, candidates, focus, cutoff, keep)`; when it is not there, embed the query once and `rank` each group with `keep` from the setting, then keep the lists. The open tab's first `shown` results are opened with `open_page`. The step line is the groups' timings added up, in these words: `Took 3.6 s: reading your words 0.1 s, meaning 2.6 s, looking up matches 0.5 s, exact words 0.3 s, ranking 0.1 s, opening results 0.1 s.`; when the lists were already kept: `Took 0.1 s, from the ranked list kept for this search.` The results line reads `1 to 25 of the 500 best matches` (the second number is the open tab's list length; `of 312 matches` when fewer were found than are kept). There are tabs only when more than one group has sources chosen. The slow-search note stays: a search that took longer than `search_slow_ms` says so above the results.

Each card shows `search_passages` passages as excerpts of `search_excerpt_chars`, `{matched} of {total} passages are on your topic`, the source's label, and "Whole statute" in place of "Whole debate" outside the Record group. Copy all citations and the export cover what is shown in the open tab.

- [ ] **Step 1: Write the failing tests.** `test_rankings.py`: `put` then `get`; the least recently used list is forgotten beyond the limit, and a `get` counts as use; the limit is read at each `put`. In `test_record_search.py` (the helper index gains a `statutes` unit and 30 one-passage debates on the topic):

```python
def test_debates_and_statutes_are_two_tabs_each_ranked_alone(rec_both): ...
    # both tab links present; the Statutes tab's first result has score-independent rank 1; no statute in the Debates tab
def test_one_group_means_no_tabs(rec): assert 'role="tablist"' not in results(rec).text
def test_show_the_next_results_come_from_the_kept_list(rec_many, count_ranks):
    first = results(rec_many)
    assert first.text.count('class="result"') == 25 and "1 to 25 of 30 matches" in first.text
    more = rec_many.get("/record/more", params={"q": "wool tariff", "start": "25"})
    assert more.text.count('class="result"') == 5 and more.headers["X-Record-Total"] == "30"
    assert count_ranks() == 1                                   # ranked once, not again for "more"
def test_shown_in_the_address_restores_the_list(rec_many):
    assert results(rec_many, shown="50").text.count('class="result"') == 30
@pytest.mark.parametrize("params", [{"shown": "x"}, {"shown": "-5"}, {"start": "abc"}, {"start": "99999"}, {"per": "0"}, {"mix": "200"}])
def test_odd_numbers_in_the_address_do_not_error(rec_many, params): ...   # 200, sensible defaults or an empty fragment
def test_a_forgotten_list_is_ranked_again(rec_many, count_ranks): ...     # search_kept_lists = 1, another search in between
def test_a_replaced_index_never_serves_the_old_list(data_dir, clock, record_home): ...   # swap_in a new index; results come from it
def test_index_gone_while_running_says_so(rec, record_home): ...          # rmtree; page shows the not-indexed message, 200
def test_two_searches_at_once_both_answer(rec_many): ...                  # 2 threads, different queries; each gets its own results
def test_chamber_switch_lists_only_chambers_present(rec): ...             # no Extensions radio when no source has it
def test_private_laws_hidden_unless_ticked_or_set(rec_both): ...
def test_hide_index_pages_default_and_switch(rec_globe_paddle): ...
def test_mix_zero_never_calls_the_model(data_dir, clock, indexed): ...    # embedder whose query raises
def test_step_times_are_on_the_page(rec): assert re.search(r"Took \d+\.\d s: reading your words", results(rec).text)
def test_excerpt_and_passages_settings(rec_long): ...                     # 300 chars around the first marked word; 2 passages when set
def test_export_covers_what_is_shown_in_the_open_tab(rec_many): ...       # shown=50 -> 30 rows; tab=statutes-at-large -> statutes only
def test_excerpt_function(): ...   # window around the first span, cut at word ends, spans shifted, flags right; short text untouched
```

Existing tests in this file keep their intent; where they assert the old wording ("Debate focus", "passages match", "Show all passages of this debate") they take the new wording.

- [ ] **Step 2: Run and see them fail** — `python -m pytest webapp/tests/test_rankings.py webapp/tests/test_record_search.py -q`.
- [ ] **Step 3: Implement `rankings.py` and the new `search.py`** (templates from Task 9 may start as bare markup with the class names the tests use: `result`, `role="tablist"`). The coverage and chambers of the index are read once per `index_stamp` and reused. One query embedding at a time, as now (`_Embedders.query_lock`).
- [ ] **Step 4: Run** — `python -m pytest webapp/tests -q`; expected: all pass.
- [ ] **Step 5: Commit** — `git commit -m "Search page: tabs per result group, kept ranked lists, paging and step times"`.

### Task 9: The page itself

**Files:**
- Create: `templates/record_base.html`, `templates/_record_results.html`, `static/record.css`, the three font files and `static/FONTS-OFL.txt`
- Rewrite: `templates/record.html`, `templates/record_debate.html`, `static/record.js`
- Modify: `templates/base.html` (nothing but keeping its Record search link)
- Test: `webapp/tests/test_record_page.py`

**Interfaces:**
- Consumes: the context Task 8 builds. Produces the markup hooks Tasks 10 to 13 use: `#status` (status line), `#pane` (page pane container), `button.see-page[data-passage][data-citation]` on each passage, `#more` (the "Show the next N" link).

What the page holds, top to bottom (wording and layout as in the mock-up):
1. Top bar (navy): "Record search", the status line, Past searches, Settings; in server mode also Batches, the signed-in name and Sign out.
2. "What are you looking for?" with a 2,000-character textarea and Search. Enter searches, Shift+Enter makes a new line.
3. Filter row. **Search in**: a button showing "All 3 sources" or "2 of 3 sources" that opens a panel with an "All sources" tick box and one row per source (tick box, label, years, passage count); pointing at or tabbing to a row shows its `about`, `text_from` and `cite` beside the list. **Years**: a button showing "All years" or "1860 to 1880" that opens From and To boxes, quick picks ("All years" and one per source: "Congressional Globe years, 1833 to 1873"), and a strip (inline SVG) with one bar per source over the whole span and a band for the chosen years. **Chamber**: a segmented choice, All plus the chambers present. **More options / Fewer options**.
4. More options: **How to match**, a range input `mix` from 0 to 100 in steps of 5 with 21 tick marks, end labels "Exact words only", "Even", "Meaning only", and the readout "Meaning 0.70, exact words 0.30"; **Results at a time**, a segmented choice 25, 50, 100; **Kinds of statute**, a menu of tick boxes (only when a Statutes source is indexed); **Hide index and table pages** (only when a source with such pages is indexed); a "Compare settings" link.
5. Results: tabs, the results line and step line, Copy all citations, Export to Excel, the cards, "Show the next N", and the page pane beside the results from 1,100px wide, below them when narrower.

All of these are real form controls inside one GET form, so the page works without the script; `record.js` opens and closes the menus (Escape and a click outside close them), keeps the summaries and the readout current, makes "All sources" tick or untick every source, copies citations, and fetches `/record/more` to add cards and update the address with `history.replaceState`.

- [ ] **Step 1: Write the failing tests**

```python
PAGES = ["/record", "/record/results?q=wool+tariff", "/record/debate/{debate_id}?q=wool"]

@pytest.mark.parametrize("path", PAGES)
def test_pages_keep_to_the_content_security_policy(rec, path, debate_id):
    html = rec.get(path.format(debate_id=debate_id)).text
    assert not re.search(r"\sstyle\s*=", html) and not re.search(r"<script(?![^>]*\ssrc=)", html) and "<style" not in html
    assert not re.search(r'(src|href)="https?://(?!www\.govinfo\.gov|archive\.org|example\.test)', html)   # nothing loaded from elsewhere

def test_assets_are_served_by_the_site(rec):
    for name, kind in [("record.css", "text/css"), ("record.js", "javascript"), ("inter-latin.woff2", "font/woff2"),
                       ("source-serif-4-latin.woff2", "font/woff2")]:
        r = rec.get(f"/static/{name}")
        assert r.status_code == 200 and kind in r.headers["content-type"]
    assert "fonts.googleapis" not in rec.get("/static/record.css").text

def test_the_controls_are_real_form_fields(rec_both):
    html = rec_both.get("/record").text
    for field in ('name="q"', 'maxlength="2000"', 'name="source"', 'name="from"', 'name="to"', 'name="chamber"',
                  'type="range" name="mix" min="0" max="100" step="5"', 'name="per"', 'name="kind"'):
        assert field in html
    assert html.count('name="source"') == 3 and "Statutes at Large" in html and "Not a scan." in html

def test_form_shows_what_the_address_says(rec_both):
    html = rec_both.get("/record/results", params={"q": "wool", "source": ["globe"], "from": "1860", "mix": "35", "per": "50"}).text
    assert re.search(r'name="source" value="globe"[^>]*checked', html) and not re.search(r'name="source" value="statutes"[^>]*checked', html)
    assert 'value="1860"' in html and 'value="35"' in html and "Meaning 0.35, exact words 0.65" in html

def test_show_the_next_is_a_link_that_works_without_the_script(rec_many):
    html = results(rec_many).text
    assert re.search(r'id="more" href="/record/results\?[^"]*shown=50[^"]*"', html) and "Show the next 5" in html
```

- [ ] **Step 2: Run and see them fail** — `python -m pytest webapp/tests/test_record_page.py -q`.
- [ ] **Step 3: Build the templates, styles and script.** Fonts: the latin variable files of Inter and Source Serif 4 (roman and italic) from the `@fontsource-variable/inter` and `@fontsource-variable/source-serif-4` npm packages, with both projects' OFL notices in `FONTS-OFL.txt`.
- [ ] **Step 4: Run** — `python -m pytest webapp/tests -q`; expected: all pass.
- [ ] **Step 5: Look at it.** Start the site on a small test index (`python -m webapp.local --index <tmp index> --no-browser`) and take Playwright screenshots at 1360px and 390px wide of the blank page, the results with each menu open, and the Statutes tab; compare with the mock-up and fix what differs. No console errors, no CSP violations in the console.
- [ ] **Step 6: Commit** — `git commit -m "The new search page: menus, tabs, results, served fonts"`.

### Task 10: See it on the page

**Files:**
- Create: `webapp/src/webapp/pagepane.py`
- Modify: `webapp/src/webapp/app.py` (wire it; `_Guard` lets `/record/page.png` be cached privately), `static/record.js`, `static/record.css`, `templates/record_debate.html`, `webapp/pyproject.toml` (extra `pages = ["crecsearch[viewer]"]`)
- Test: `webapp/tests/test_pagepane.py`

**Interfaces:**
- Consumes: `PdfCache`, `page_link`, `can_render`, `RendererMissing` (Task 4); `page_count`, `page_words`, `place` (Task 5); `Index.passage` (Task 1); `search.highlights`, `query_words`; `create_app`'s `page_download` and `page_fetch` (Task 7).
- Produces:
  - `GET /record/pane?p=<passage_id>&q=<words>[&page=<n>]` answering JSON `{"kind", "citation", "pdf_url", "text", "page", "pages", "image", "bands", "marks", "note", "starts_before", "continues"}`. `kind` is `"scan"` (a GovInfo PDF page with word positions), `"image"` (an Internet Archive page, no highlight) or `"text"`. `text` is the passage as HTML with the searcher's words in `<mark>`. `page` is the page shown, from 0, and defaults to the page the stored link names; `pages` is the PDF's page count, or null. `image` is the address of the picture, or null. `bands` and `marks` are lists of `[x0, y0, x1, y1]` fractions.
  - `GET /record/page.png?p=<passage_id>&page=<n>`: the picture (PNG for a PDF page, JPEG for a leaf), `Cache-Control: private, max-age=86400`.
- Notes, word for word: `Couldn't place this passage on the page.`; `This passage starts on the page before.`; `This passage continues on the next page.`; `The page image couldn't be loaded, so here is the text.`; for an Internet Archive page: `This source's pages are shown without a highlight.`
- The cache is `PdfCache(<data_dir>/page-cache, limit_mb=<search_page_cache_mb>)`.

- [ ] **Step 1: Write the failing tests.** The test index has a `CRECB-scanned` unit whose passages link to `https://www.govinfo.gov/content/pkg/P/pdf/G.pdf#page=2`, a `globe` unit linking to `https://archive.org/details/item_1/page/n7/mode/1up`, and a `statutes` unit; `page_download` returns `make_pdf([filler, passage text])` and counts its calls.

```python
needs_renderer = pytest.mark.skipif(not can_render(), reason="needs pypdfium2 and pillow")

@needs_renderer
def test_a_bound_record_passage_is_placed_on_its_page(pane):
    j = pane("rec-passage", q="wool")
    assert j["kind"] == "scan" and j["page"] == 1 and j["pages"] == 2 and j["note"] is None
    assert j["bands"] and j["marks"] and all(0 <= v <= 1 for box in j["bands"] + j["marks"] for v in box)
    assert j["image"] == "/record/page.png?p=rec-passage&page=1" and "<mark>wool</mark>" in j["text"]
    png = pane.client.get(j["image"])
    assert png.content.startswith(b"\x89PNG") and png.headers["cache-control"] == "private, max-age=86400"

@needs_renderer
def test_a_passage_that_cannot_be_placed_gets_the_page_and_a_note(pane):      # the PDF's text differs
    j = pane("rec-other")
    assert j["kind"] == "scan" and j["bands"] == [] and j["note"] == "Couldn't place this passage on the page."

@needs_renderer
def test_another_page_of_the_same_pdf(pane):
    assert pane("rec-passage", page="0")["page"] == 0 and pane("rec-passage", page="9")["kind"] == "text"

def test_a_globe_passage_shows_its_page_image_without_a_highlight(pane): ...   # kind image; page.png is the fetched JPEG
def test_a_statute_shows_text_and_its_link(pane, downloads): ...               # kind text; no download made
def test_no_renderer_means_text(pane, monkeypatch): ...                        # can_render False -> kind text, no note of failure
def test_govinfo_down_means_text_and_a_note_and_search_still_works(pane_failing): ...
def test_only_the_two_hosts_are_ever_fetched(pane, downloads): ...             # http:, other hosts, no .pdf -> kind text; downloads == []
def test_the_page_cache_is_in_the_site_folder_not_the_index(pane, data_dir, record_home): ...
def test_unknown_passage_is_404(pane): ...
def test_the_pane_needs_sign_in_on_the_server(data_dir, clock, indexed): ...   # 303 /login, and 401 for page.png
```

- [ ] **Step 2: Run and see them fail** — `python -m pytest webapp/tests/test_pagepane.py -q`.
- [ ] **Step 3: Implement.** Every failure to get or draw a page (network, a bad PDF, no renderer, no writable cache folder) turns into the text answer, with the "couldn't be loaded" note when something actually failed. In `record.js`, "See it on the page" opens the pane, shows "Fetching this page from GovInfo" until the answer arrives, draws the picture with an SVG laid over it (`viewBox="0 0 1 1"`, one `<rect>` per band and mark), and offers the Page image and Text tabs, Previous page, Next page and Open the PDF.
- [ ] **Step 4: Run** — `python -m pytest webapp/tests -q`; expected: all pass.
- [ ] **Step 5: Look at it** with Playwright on the test index, with `page_download` serving the real fixture page from Task 5: the yellow bands sit on the passage's lines at 1360px and 390px.
- [ ] **Step 6: Commit** — `git commit -m "See it on the page: the scanned page beside the results, passage highlighted"`.

### Task 11: Past searches

**Files:**
- Create: `webapp/src/webapp/history.py`, `templates/record_history.html`
- Modify: `webapp/src/webapp/db.py` (table), `webapp/src/webapp/search.py` (record a search), `webapp/src/webapp/cli.py` (`remove-user` also removes that person's past searches)
- Test: `webapp/tests/test_history.py`

**Interfaces:**
- Produces: table `searches(id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL, at REAL NOT NULL, query TEXT NOT NULL, params TEXT NOT NULL, summary TEXT NOT NULL, took_ms INTEGER NOT NULL)` with index `(username, id)`; `history.record(conn, user, *, at, query, params, summary, took_ms, keep)`, `history.recent(conn, user) -> list[Row]` (newest first), `history.clear(conn, user) -> int`; routes `GET /record/history` and `POST /record/history/clear` (CSRF).
- A search is recorded by `/record/results` only, after it succeeded; `params` is the address without `shown` and `tab`; a search whose `params` equal that person's newest entry is not recorded again; entries beyond `keep` are deleted oldest first; `keep` 0 records nothing. `summary` reads like "All sources, 1860 to 1880, Senate".

- [ ] **Step 1: Write the failing tests**: a search appears once on `/record/history` with its words, summary and time taken, as a link that runs it again; reloading or paging adds nothing; ann's searches are not on bob's page; Clear empties only the asker's list and needs the CSRF token; `search_history_keep=2` keeps the newest two; `0` records nothing; in local mode the list belongs to `local`; `remove-user` deletes that person's entries.
- [ ] **Step 2: Run and see them fail** — `python -m pytest webapp/tests/test_history.py -q`.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** — `python -m pytest webapp/tests -q`; expected: all pass.
- [ ] **Step 5: Commit** — `git commit -m "Remember past searches for each person"`.

### Task 12: Status line and warm-up

**Files:**
- Modify: `webapp/src/webapp/search.py` (status, warm-up), `static/record.js`
- Test: `webapp/tests/test_record_status.py`

**Interfaces:**
- Produces: `GET /record/status` answering `{"state": "loading" | "ready" | "missing" | "error", "text": ...}`; `about_passages(n) -> str`; in the page context, `status` (the same dict) at load.
- Texts: `Loading the search model`; `Ready. About 5 million passages, 1789 to 2024`; missing, on the server: the existing `NOT_INDEXED`; missing, in local mode: `No index found at <folder>. Start the site with --index and your index folder.`; error: the existing model messages.
- `about_passages`: 5_012_345 gives "About 5 million", 3_607_207 gives "About 3.6 million", 792_628 gives "792,628".
- Warm-up runs only in local mode and only when `create_app(warm=True)`: a daemon thread opens the index, loads the model and embeds one short query; the state is `loading` until it ends. On the server the state is `ready` whenever the index opens (the model loads at the first search, as now).

- [ ] **Step 1: Write the failing tests**: `about_passages` cases; ready text with the fixture's counts and years; missing in both modes; loading then ready, with an embedder factory that waits on a `threading.Event`; a factory that raises gives `error` with the model message and the site keeps answering; after `swap_in` of a bigger index the ready text shows the new count (Review Focus 1).
- [ ] **Step 2: Run and see them fail** — `python -m pytest webapp/tests/test_record_status.py -q`.
- [ ] **Step 3: Implement.** The script asks `/record/status` every 2 seconds while the state is `loading`.
- [ ] **Step 4: Run** — `python -m pytest webapp/tests -q`; expected: all pass.
- [ ] **Step 5: Commit** — `git commit -m "Warm the model up at start and show the site's status"`.

### Task 13: Compare settings

**Files:**
- Create: `webapp/src/webapp/compare.py`, `templates/record_compare.html`
- Modify: `webapp/src/webapp/app.py` (wire it), `templates/settings.html` (a link)
- Test: `webapp/tests/test_compare.py`

**Interfaces:**
- Produces: `GET /record/compare` with `q`, `tab`, and for each side `a_…` and `b_…`: `cut` (match cutoff, 0 to 100), `mix` (0 to 100), `focus` (0 to 100), `cand` (candidates, 1 to 10,000). Left blank, side A is the current settings and side B the same with `cut` 90. `POST /record/compare/save` (CSRF; `side=a|b` and that side's four values) stores them as `search_match_threshold_pct`, `search_meaning_pct`, `search_focus_pct`, `search_candidates`, writes the audit line and returns to the comparison.
- The page ranks the chosen tab's group twice (never kept), opens the first "results at a time" of each, and shows two columns. Each row: place, heading, date, the best passage's citation, and either "also no. 4 in the other list" or "only in this list". Above: `7 of the top 10 are the same, 18 of the top 25.` and each side's step line.

- [ ] **Step 1: Write the failing tests**: equal settings give "10 of the top 10 are the same" (or all of them when fewer); `a_mix=0` against `b_mix=100` on a corpus where they disagree marks rows "only in this list" and shows a lower count; each side shows its step line; saving side B changes the four settings and the Settings page shows them; a bad number is refused with a message and nothing is ranked; saving needs the CSRF token.
- [ ] **Step 2: Run and see them fail** — `python -m pytest webapp/tests/test_compare.py -q`.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** — `python -m pytest webapp/tests -q`; expected: all pass.
- [ ] **Step 5: Commit** — `git commit -m "Compare two sets of search settings side by side"`.

### Task 14: Rulings, whole-suite run, push

**Files:**
- Modify: `docs/build-decisions.md` (the calls in the spec's "Calls I made" list, as rulings W1 to W12, plus the numbers this plan fixed: `MIN_SHARE`, `MIN_WORDS`, `MIN_RUN`, the FTS fetch size)

- [ ] **Step 1:** Add the rulings.
- [ ] **Step 2:** `python -m pytest -q` from the repo root; expected: every test passes, 2 skipped as before.
- [ ] **Step 3:** `git push -u origin feat/search-website`.

### Task 15: On the Mac, with the real index

Run through a Remote Control session in `~/Desktop/PersonalCode/amicus-outreach`, without touching that checkout or `~/CRECSearch`: `git fetch origin feat/search-website`, `git worktree add /tmp/search-website origin/feat/search-website`, and run with `PYTHONPATH=/tmp/search-website/webapp/src:/tmp/search-website/crecsearch/src:/tmp/search-website/templatemerge/src ~/Desktop/PersonalCode/amicus-outreach/.venv/bin/python`.

- [ ] **Step 1: Same results as the Terminal.** For ten questions (the timing test's sample searches if still on the Mac, otherwise ten written for the purpose across 1833 to 1940 and the Statutes), the site's first 25 Debates and first 25 Statutes equal `search()` with the same settings, debate for debate.
- [ ] **Step 2: Keyword match.** For the same questions, `Index.fts` equals the old join query (the reference from Task 1's test), and both times are recorded.
- [ ] **Step 3: Highlights.** For 30 bound-Record passages spread over 1873 to 1940, record how many are placed, and look at six of the page pictures with their bands (two each from the 1870s, 1900s and 1930s).
- [ ] **Step 4: Step times.** Record the step line for three warmed-up searches and one first search after start. Time the same three searches through `search()` as the Terminal runs it; the site's warmed-up search must not be slower.
- [ ] **Step 5: Nothing written to the index.** `find ~/CRECSearch -newer <a marker file made before the run>` lists nothing.
- [ ] **Step 6:** Report the numbers to Carter, with what failed if anything did.
