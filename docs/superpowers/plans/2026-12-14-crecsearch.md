# Congressional Record Topic Search Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A "Record search" page on the templatemerge website that ranks Congressional Record debates (1873 to today) by how focused they are on a topic described in plain English, using a local embedding model plus keyword search, with an indexer that runs first on Carter's Mac (pausable, resumable) and then nightly on the server.

**Architecture:** A new plain-Python package `crecsearch` holds everything except web code: a rate-limited govinfo client, pluggable record sources behind a registry (CRECB and CREC now; pre-1873 later), splitters that turn units into debates and passages with exact citations, a resumable staged indexer, an index (SQLite + FTS5 for text and keywords, int8 vector shards per source and year), and a ranker. `webapp` adds one page, its routes and search-time settings, and only reads the index. Docker Compose gains an `indexer` service for nightly updates; the bulk build runs on the Mac and is pushed to the server with `crecsearch sync`.

**Tech Stack:** Python 3.10+, httpx (govinfo client), lxml/html parsing via stdlib `html.parser`, sqlite3 + FTS5 (stdlib), numpy (vectors), sentence-transformers + torch (embedding; Mac uses MPS, server uses CPU), openpyxl (export, already a dependency), FastAPI/Jinja (existing), pytest.

**Spec:** `docs/superpowers/specs/2026-12-14-crecsearch-design.md` (repository copy of the approved Claude Doc https://claude.ai/artifact/JHEUVvYK7eydCA1f8SRYYj). Binding background: `docs/build-decisions.md`, `docs/superpowers/specs/2026-12-03-webapp-design.md`.

## Global Constraints

- Branch `feature/crecsearch` off `feature/webapp`. Python `>=3.10`; tests run on Linux and macOS with no network, no model download and no GPU.
- Failing test first for every piece; `python -m pytest -q` green after every task; every judgment call recorded in `docs/build-decisions.md` as `Search Task N: Ruling: ... — cost if wrong: ...`.
- Only `crecsearch/govinfo.py` makes network calls; only `crecsearch/embed.py` imports `sentence_transformers`/`torch`. Both have fakes in `tests/crecsearch/fakes.py`.
- `webapp` contains no search logic: it calls `crecsearch.search.search()` and formats its result. It opens the index read-only.
- Excerpts are always stored verbatim text; citations are built only from stored metadata and page markers, never from model output.
- Every default is a setting. Index-build settings live in the index's `meta` table, changed with `crecsearch config set NAME VALUE` (they're built on the Mac, not the server) and shown read-only on the website's Settings page; search-time settings are website settings in `webapp/db.py` `DEFAULTS`.
- Index-build defaults (`crecsearch/config.py` `DEFAULTS`): `sections = "house,senate,extensions"` (Daily Digest off), `keep_daily_where_bound = "0"`, `passage_words = "300"`, `passage_min_words = "200"`, `passage_max_words = "400"`, `overlap_paragraphs = "1"`, `model = "<EmbeddingGemma 2 text model id, confirmed in Task 2>"`, `dims = "256"`, `batch_passages = "1000"`, `batch_seconds = "60"`, `rate_share_pct = "80"`, `cpu_cores = "0"` (0 = all but 1), `keep_raw = "1"` on the Mac (`0` on the server).
- Search-time website defaults: `search_meaning_pct = "70"` (keyword = 100 − this), `search_candidates = "500"`, `search_results = "25"`, `search_focus_pct` and `search_match_threshold_pct` (values set in Task 9 after tuning; record them in build-decisions), `search_year_from = "1873"`, `search_slow_ms = "3000"`, `update_hour = "3"`.
- govinfo limits: 36,000 requests/hour, 1,200/minute, 40/second; the client stays under `rate_share_pct` of each and honours `Retry-After` on 429 and 503. The key comes from `$GOVINFO_API_KEY` only (never in the repo, never in Settings).
- Index location: `$TEMPLATEMERGE_DATA/record/current/` on the server (a directory swapped atomically by rename), `~/CRECSearch/` on the Mac by default (`--home DIR` / `$CRECSEARCH_HOME`).
- Citation formats, exact: bound `"{vol} Cong. Rec. {page}"` + `"-{end}"` when the passage spans pages + `" ({year})"`; daily `"{vol} Cong. Rec. {prefix}{page}"` + `"-{prefix}{end}"` when spanning + `" (daily ed. {Mon. D, YYYY})"` with Bluebook month abbreviations (Jan. Feb. Mar. Apr. May June July Aug. Sept. Oct. Nov. Dec.).
- Scanned-text label, exact: `Scanned text: check the PDF before quoting.`
- Not-yet-indexed message, exact: `The Record index isn't on this server yet. Run crecsearch sync from the Mac.`

## Review Focus

1. A scanned day with no recognisable headings or speaker lines (bad OCR, tables, roll calls): split into page-sized debates, every word kept, no crash (Task 5).
2. A granule summary with missing or odd fields (no members, no page range, title "Untitled", pages like `S7609-S7610`, a `pt2` granule): the unit still indexes and the citation falls back to the page parsed from the granule id (Task 4).
3. A run killed at any point, including mid-shard-write or mid-SQLite commit: no corrupt file, and resuming gives an index identical to an uninterrupted run (Tasks 6, 7).
4. Queries containing FTS5 syntax or odd characters (`"`, `*`, `AND`, `NEAR`, `(`, `§ 1983`, `42 U.S.C.`, emoji, 5,000 characters): no error; treated as plain words (Task 9).
5. A sync swapping the index while a search runs, or no index present: the search finishes on the old index or the page shows the not-yet-indexed message; never a 500 (Tasks 6, 10).

---

### Task 1: govinfo client

**Files:**
- Create: `crecsearch/__init__.py`, `crecsearch/govinfo.py`, `tests/crecsearch/__init__.py`, `tests/crecsearch/fakes.py`, `tests/crecsearch/test_govinfo.py`
- Modify: `pyproject.toml` (extras `search = ["httpx", "numpy", "sentence-transformers", "templatemerge[web]"]`; `dev` gains `numpy`, `httpx`; `packages` gains `"crecsearch"`; script `crecsearch = "crecsearch.cli:main"`)

**Interfaces:**
- Produces: `class GovInfo(key: str, *, transport: Transport | None = None, rate_share: float = 0.8, clock=time.monotonic, sleep=time.sleep)`; methods `published(collection: str, start: date, end: date) -> Iterator[dict]` (package entries), `granules(package_id: str) -> Iterator[dict]`, `summary(package_id: str, granule_id: str | None = None) -> dict`, `content(url: str) -> bytes`. `Transport = Callable[[str, dict], Response]` where `Response(status: int, headers: dict, body: bytes)`. `class GovInfoError(Exception)` with `.status`. `FakeTransport(routes: dict[str, Response | list[Response]])` in fakes, recording `calls`.

- [ ] **Step 1: Write the failing tests**

```python
def test_published_follows_offsetmark_pages():
    t = FakeTransport({"/published/1873-01-01/1873-12-31": [page(["CRECB-1873-pt1"], next="AAA"), page(["CRECB-1873-pt2"])]})
    ids = [p["packageId"] for p in GovInfo("k", transport=t).published("CRECB", date(1873,1,1), date(1873,12,31))]
    assert ids == ["CRECB-1873-pt1", "CRECB-1873-pt2"]
    assert t.calls[0][1]["offsetMark"] == "*" and t.calls[1][1]["offsetMark"] == "AAA"
    assert t.calls[0][1]["pageSize"] == 1000 and t.calls[0][1]["collection"] == "CRECB"

def test_key_sent_as_header_not_in_url(): ...   # X-Api-Key header; "api_key" never in params

def test_429_waits_retry_after_then_succeeds():
    sleeps = []
    t = FakeTransport({"/packages/X/summary": [Response(429, {"Retry-After": "7"}, b""), ok({"a": 1})]})
    assert GovInfo("k", transport=t, sleep=sleeps.append).summary("X") == {"a": 1}
    assert 7 in sleeps

def test_503_zip_pending_retries_and_gives_up_after_5(): ...  # raises GovInfoError(status=503)

def test_rate_share_caps_requests_per_second():
    # 80% of 40/s = 32: the 33rd request inside one second sleeps until the window frees
```

- [ ] **Step 2:** Run `python -m pytest tests/crecsearch/test_govinfo.py -q` — expect ImportError.
- [ ] **Step 3: Implement `GovInfo`** with httpx in the default transport, the key in the `X-Api-Key` header, three sliding windows (second, minute, hour) at `rate_share` of 40/1,200/36,000, exponential back-off (1, 2, 4, 8, 16 s) for 5xx and network errors when no `Retry-After`.
- [ ] **Step 4:** Run the file — PASS; run `python -m pytest -q` — all green.
- [ ] **Step 5:** Commit `crecsearch: rate-limited govinfo client`.

### Task 2: Record fixtures and corpus census (on Carter's Mac)

This build environment can't reach api.govinfo.gov, so real samples are recorded once on the Mac (Remote Control session, Carter's key in `$GOVINFO_API_KEY`).

**Files:**
- Create: `scripts/record_crec_fixtures.py`, `scripts/crec_census.py`, `tests/crecsearch/fixtures/` (recorded files), `tests/crecsearch/fixtures/README.md` (what each file is and when recorded)

**Interfaces:**
- Produces fixture set used by Tasks 4–5: for each of CRECB-1873 (scanned, a Senate section), CRECB-1935 (scanned, House section), CRECB-2005 (born digital, one article), CREC-2025 (daily, one Senate article with members, one with a `pt2`-style id): the package summary JSON, granules listing JSON (first page), granule summary JSON and granule `htm` body.

- [ ] **Step 1: Write the failing test** `tests/crecsearch/test_fixtures_present.py::test_every_era_has_summary_and_html` — asserts the four eras' files exist and each `.htm` contains at least 2,000 characters.
- [ ] **Step 2:** Run it — FAIL (no files).
- [ ] **Step 3:** Write `record_crec_fixtures.py` (uses `GovInfo`, writes exactly the files above) and `crec_census.py` (counts packages and granules per collection per decade via `/published` and `/granules`, and sums `htm` sizes for a 1% sample; prints a table and an extrapolated total of words and passages).
- [ ] **Step 4:** On the Mac: run both scripts. Commit the fixtures. Record in `docs/build-decisions.md`: the census table, the measured split year between scanned and born-digital CRECB, the page-marker format seen in each era's HTML, the exact Hugging Face id and license of the EmbeddingGemma 2 text model, and the expected index size on the server. **If the size estimate exceeds 30 GB, stop and tell Carter before continuing** (VPS-1 has 40 GB).
- [ ] **Step 5:** `python -m pytest -q` green; commit `crecsearch: recorded govinfo fixtures and corpus census`.

### Task 3: Records model, source interface and registry

**Files:**
- Create: `crecsearch/model.py`, `crecsearch/sources/__init__.py`, `crecsearch/config.py`, `tests/crecsearch/test_registry.py`, `tests/crecsearch/test_config.py`

**Interfaces:**
- Produces in `model.py` (frozen dataclasses):
  - `Unit(source: str, unit_id: str, package_id: str, date: date, congress: int, session: int, chamber: str, edition: Literal["bound","daily"], volume: int, title: str, pdf_url: str, details_url: str, scanned: bool, pages: tuple[str, str] | None)`
  - `Debate(source: str, debate_id: str, unit_id: str, heading: str, date: date, chamber: str, ordinal: int)`
  - `Passage(source: str, passage_id: str, debate_id: str, ordinal: int, text: str, page_start: str, page_end: str, citation: str, pdf_url: str, scanned: bool)`
- Produces in `sources/__init__.py`: `class Source(Protocol)`: `name: str`, `years: tuple[int, int | None]`, `list_units(client, start: date, end: date) -> Iterator[UnitRef]`, `fetch(client, ref: UnitRef) -> RawUnit`, `parse(raw: RawUnit) -> Unit`, `split(unit: Unit, raw: RawUnit, cfg: Config) -> list[tuple[Debate, list[Passage]]]`. `UnitRef(source, package_id, granule_id)`, `RawUnit(ref, summary: dict, html: bytes)`. `REGISTRY: dict[str, Source]`, `register(source)`, `get(name) -> Source`, `available() -> list[str]`.
- Produces in `config.py`: `DEFAULTS` (Global Constraints), `class Config` reading/writing the index `meta` table: `get(name) -> str`, `int(name)`, `set(name, value)` (validates: unknown name → `KeyError`; numbers must be whole and in range; `sections` a comma list from `house,senate,extensions,digest`), `sources_enabled` (JSON `{name: [from_year, to_year|null]}`, default CRECB-scanned, CRECB-digital and CREC over their full years) is stored in the same `meta` table and changed only through `crecsearch sources add/remove`; `REBUILD_SETTINGS = {"sections","keep_daily_where_bound","passage_words","passage_min_words","passage_max_words","overlap_paragraphs","model","dims"}`.

- [ ] **Step 1: Failing tests:** `test_register_and_get_by_name`, `test_duplicate_name_rejected`, `test_unknown_source_lists_available` (message names the available sources), `test_config_defaults_and_set_validates`, `test_unknown_setting_is_an_error`, `test_rebuild_settings_flagged`.
- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run — PASS; full suite green.
- [ ] **Step 5:** Commit `crecsearch: record model, source registry and index settings`.

### Task 4: Article-level sources (CREC daily, CRECB born-digital) and citations

**Files:**
- Create: `crecsearch/citations.py`, `crecsearch/passages.py`, `crecsearch/sources/govinfo_articles.py`, `tests/crecsearch/test_citations.py`, `tests/crecsearch/test_passages.py`, `tests/crecsearch/test_articles.py`

**Interfaces:**
- Produces: `citations.cite(unit: Unit, page_start: str, page_end: str) -> str`; `passages.html_to_paragraphs(html: bytes) -> list[Para]` where `Para(text: str, page: str | None)` (page = the page marker in force at that paragraph); `passages.make_passages(paras: list[Para], cfg: Config) -> list[tuple[str, str, str]]` returning `(text, page_start, page_end)`; sources registered as `"CREC"` (2018 → today, edition daily) and `"CRECB-digital"` (split year from Task 2 → 2017, edition bound). One granule = one debate; heading = granule title.

- [ ] **Step 1: Failing tests** with exact values:

```python
def test_bound_citation_single_and_span():
    assert cite(bound(vol=151, year=2005), "1234", "1234") == "151 Cong. Rec. 1234 (2005)"
    assert cite(bound(vol=151, year=2005), "1234", "1236") == "151 Cong. Rec. 1234-1236 (2005)"

def test_daily_citation_uses_prefix_and_bluebook_month():
    u = daily(vol=171, d=date(2025, 9, 3))
    assert cite(u, "S7609", "S7610") == "171 Cong. Rec. S7609-S7610 (daily ed. Sept. 3, 2025)"

def test_passages_respect_word_bounds_and_overlap(): ...   # every passage 200..400 words except a short last one; consecutive passages share exactly 1 paragraph
def test_passage_never_ends_mid_sentence(): ...
def test_page_markers_tracked_across_paragraphs(): ...      # from the CREC fixture: first and last page match the summary's page range
def test_crec_fixture_parses_to_one_debate_with_citation(): ...
def test_missing_page_range_falls_back_to_granule_id():    # Review Focus 2
    s = load("crec-2025-senate.summary.json"); s.pop("pages", None)
    unit = get("CREC").parse(RawUnit(ref, s, html))
    assert unit.pages == ("S7609", "S7609")
def test_untitled_and_no_members_still_index(): ...
def test_daily_digest_skipped_when_section_off(): ...
```

- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement. Paragraph splitting reads the `<pre>` text of the `htm` body; page markers are whatever Task 2 recorded (e.g. `[[Page S7609]]`). Passage cutting is greedy by paragraph to `passage_words`, never above `passage_max_words` unless one paragraph alone is longer (then split at sentence ends).
- [ ] **Step 4:** Run — PASS; suite green.
- [ ] **Step 5:** Commit `crecsearch: daily and born-digital bound sources with citations`.

### Task 5: Scanned bound edition source (1873 to the split year)

**Files:**
- Create: `crecsearch/sources/crecb_scanned.py`, `crecsearch/ocr.py`, `tests/crecsearch/test_scanned.py`

**Interfaces:**
- Consumes: `passages.make_passages`, `citations.cite`, `model.*`.
- Produces: source `"CRECB-scanned"`; `ocr.clean(text: str) -> list[Para]` (rejoins `word-\nword`, drops running headers/footers and page-number lines, keeps page markers); `ocr.split_debates(paras: list[Para]) -> list[tuple[str, list[Para]]]` (heading, paragraphs).

- [ ] **Step 1: Failing tests:**
  - `test_hyphenated_line_breaks_rejoined` (`"consti-\ntution"` → `"constitution"`; `"well-\nknown"` stays hyphenated only if `well-known` appears elsewhere in the unit, else joined — record the rule).
  - `test_running_headers_removed` (the 1873 fixture's repeated `CONGRESSIONAL RECORD—SENATE` lines gone).
  - `test_headings_start_debates`: from the 1873 fixture, at least 2 debates, each heading an all-caps line of 2–12 words not ending in a period-speaker pattern.
  - `test_speaker_lines_do_not_start_debates` (`"Mr. SUMNER."`, `"The VICE PRESIDENT."`).
  - `test_no_headings_falls_back_to_page_sized_debates` (Review Focus 1: a synthetic unit with no headings → one debate per page; `"".join` of all passage texts covers every original word).
  - `test_scanned_passages_flagged` (`passage.scanned is True`, citation `"1 Cong. Rec. 123 (1873)"`-shaped).
  - `test_pdf_link_carries_page_offset_when_known`.
- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run — PASS; suite green.
- [ ] **Step 5:** Commit `crecsearch: scanned bound-edition source`.

### Task 6: Index store

**Files:**
- Create: `crecsearch/index.py`, `tests/crecsearch/test_index.py`

**Interfaces:**
- Produces: `class Index(home: Path, *, readonly: bool = False)`. Layout: `home/record.db` (tables `meta`, `units`, `debates`, `passages`, FTS5 `passages_fts(text, content='passages')`), `home/vectors/<source>/<year>.npy` (int8, shape (n, dims)) with `home/vectors/<source>/<year>.ids.npy` (int64 passage rowids). Methods: `add(unit, debates_passages, vectors: np.ndarray)` (one transaction, no shard write); `flush_shards()` (writes pending vectors for each touched source/year to `<file>.tmp`, `os.replace` into place, then commits a `shards` row with the row count — the db row is the truth; a shard longer than its row count is truncated on open); `remove_source(name, years: tuple[int,int] | None = None)`; `replace_daily_with_bound(year)`; `coverage() -> dict[str, dict[int, int]]`; `vectors(sources, year_from, year_to) -> Iterator[tuple[np.ndarray, np.ndarray]]` (memory-mapped); `fts(query_terms: list[str], filters, limit) -> list[tuple[int, float]]`; `passages(ids) -> list[Passage]`; `debate(debate_id) -> tuple[Debate, Unit, list[Passage]]`.
- `swap_in(new_dir: Path, current: Path)`: rename `current` → `current.old-<ts>`, `new_dir` → `current`, remove the old one after 10 minutes (left to the nightly job).

- [ ] **Step 1: Failing tests:** `test_add_then_query_by_fts`, `test_vectors_filtered_by_year_and_source`, `test_remove_source_leaves_others_untouched` (counts and FTS hits for the other source unchanged), `test_remove_source_year_range`, `test_bound_replaces_daily_for_year` (with `keep_daily_where_bound=0`), `test_shard_longer_than_db_count_is_truncated` (simulated crash between `os.replace` and commit), `test_readonly_index_refuses_writes`, `test_reader_survives_swap` (open readonly, `swap_in` a new dir, finish reading the old handle without error).
- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement. FTS5 with `tokenize='porter unicode61 remove_diacritics 2'`.
- [ ] **Step 4:** Run — PASS; suite green.
- [ ] **Step 5:** Commit `crecsearch: SQLite + FTS5 + int8 vector shard index`.

### Task 7: Resumable staged indexer

**Files:**
- Create: `crecsearch/progress.py`, `crecsearch/indexer.py`, `crecsearch/embed.py`, `tests/crecsearch/test_indexer.py`, `tests/crecsearch/test_embed.py`
- Modify: `tests/crecsearch/fakes.py` (add `FakeEmbedder(dims)`: deterministic vectors from a hash of each word, normalised, so similar texts are near)

**Interfaces:**
- Produces: `progress.Progress(path: Path)` (SQLite `home/progress.db`, table `units(source, unit_id, package_id, stage, attempts, last_error, updated)`, `stage ∈ {"listed","downloaded","indexed","failed"}`); `Progress.counts() -> dict[str, dict[str, int]]` per source and decade.
- `embed.Embedder(model_id: str, dims: int, device: str | None = None)` with `.documents(texts: list[str]) -> np.ndarray` and `.query(text: str) -> np.ndarray` (float32, L2-normalised, truncated to `dims`, using the model's documented query/document prompts); `embed.quantize(v: np.ndarray) -> np.ndarray` (int8, `round(v * 127)`, clipped).
- `indexer.run(home: Path, client, embedder, *, sources: list[str], start: date, end: date, stop: threading.Event, on_status: Callable[[Status], None] | None = None) -> Status`. Stages run as two loops that can be paused independently (`--only download`, `--only embed`): download stores raw summary + html compressed in `home/raw/<source>/<package>/<granule>.json.gz|htm.gz` (when `keep_raw`) or in a bounded in-memory queue otherwise; embed parses, splits, embeds and calls `Index.add`, committing and flushing shards every `batch_passages` passages or `batch_seconds` seconds. Order: newest year first. A unit failing 3 times is marked `failed` and the run continues.
- Pause: a `home/PAUSE` file or SIGINT sets `stop`; the current batch completes and is saved; a second SIGINT exits immediately. On macOS the run holds a no-sleep assertion by running under `caffeinate -i -w <pid>` (spawned by the CLI, Task 8).

- [ ] **Step 1: Failing tests:**

```python
def test_interrupt_anywhere_then_resume_equals_uninterrupted(tmp_path):   # Review Focus 3
    full = build(tmp_path / "a")                      # uninterrupted run over the fixture set (FakeTransport + FakeEmbedder)
    for seed in range(20):
        home = tmp_path / f"b{seed}"
        build(home, crash_after=random.Random(seed).randint(1, 200))   # raises inside add/flush/download at that call
        build(home)                                    # resume
        assert snapshot(home) == snapshot(tmp_path / "a")   # same passages, citations, FTS rows, vector bytes

def test_stop_event_finishes_current_batch_and_saves(): ...
def test_batch_commits_every_n_passages_or_t_seconds(): ...   # fake clock
def test_failed_unit_retried_then_marked_failed_run_continues(): ...
def test_download_only_then_embed_only(): ...
def test_newest_year_first(): ...
def test_quantize_round_trip_cosine_close(): ...              # cosine(original, dequantized) > 0.99
def test_embedder_import_is_lazy(): ...                       # importing crecsearch.indexer doesn't import torch
```

- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run — PASS; suite green.
- [ ] **Step 5:** Commit `crecsearch: resumable indexer with saved progress`.

### Task 8: `crecsearch` command line

**Files:**
- Create: `crecsearch/cli.py`, `crecsearch/__main__.py`, `tests/crecsearch/test_cli.py`

**Interfaces:**
- Consumes: Tasks 3, 6, 7.
- Produces commands (all take `--home DIR`, default `$CRECSEARCH_HOME` or `~/CRECSearch`):
  - `index [--source NAME ...] [--from YEAR] [--to YEAR] [--only download|embed]` — runs/resumes; on macOS re-executes itself under `caffeinate -i`.
  - `pause` — creates `home/PAUSE`; `index` deletes it at start.
  - `status` — per source and decade: listed / downloaded / indexed / failed, passages per second over the last 10 minutes, estimated finish, the 10 most recent failures.
  - `sources` (list with enabled state and year ranges), `sources add NAME [--from Y --to Y]`, `sources remove NAME [--from Y --to Y]` (asks `Remove N passages from NAME? [y/N]` unless `--yes`).
  - `config`, `config set NAME VALUE` (a `REBUILD_SETTINGS` change prints `This changes how the index is built; run "crecsearch index --rebuild" to apply it.`).
  - `sync DEST` — `DEST` like `carter@merge.appellatehelper.com:/opt/templatemerge/data/record`; rsyncs `record.db`, `progress.db`, `meta`, `vectors/` (never `raw/`) to `DEST/incoming-<ts>/`, then runs `ssh … python -m crecsearch swap-in` on the server, which calls `Index.swap_in`. Refuses while `index` is running (lock file `home/RUNNING` with pid).
  - `update` (server nightly): `index --from <last indexed date>` for enabled sources with `keep_raw=0`.
- Exit codes: 0 ok, 1 error (message, no traceback), 2 usage; same convention as `templatemerge`'s CLI.

- [ ] **Step 1: Failing tests:** `test_pause_file_created`, `test_status_prints_counts_per_decade`, `test_sources_remove_needs_confirmation`, `test_config_set_rebuild_warning`, `test_sync_excludes_raw_and_refuses_while_running` (fake `run` for rsync/ssh records argv), `test_missing_api_key_message` (`Set GOVINFO_API_KEY to your api.data.gov key.`, exit 1).
- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement with argparse.
- [ ] **Step 4:** Run — PASS; suite green.
- [ ] **Step 5:** Commit `crecsearch: command line (index, pause, status, sources, config, sync)`.

### Task 9: Search and debate ranking

**Files:**
- Create: `crecsearch/search.py`, `tests/crecsearch/test_search.py`, `tests/crecsearch/quality_queries.toml` (5–10 real topics with expected debates, filled in on the Mac after the first real index)

**Interfaces:**
- Consumes: `Index`, `Embedder` (or `FakeEmbedder`).
- Produces: `search(index: Index, embedder, query: str, *, filters: Filters, settings: SearchSettings) -> SearchResult`. `Filters(year_from: int | None, year_to: int | None, chambers: set[str] | None, sources: set[str] | None)`. `SearchSettings(meaning_pct: int, candidates: int, results: int, focus_pct: int, threshold_pct: int)`. `SearchResult(debates: list[DebateHit], elapsed_ms: int, coverage: dict)`; `DebateHit(debate: Debate, unit: Unit, score: float, matched: int, total: int, passages: list[PassageHit])` (best 1–3); `PassageHit(passage: Passage, score: float, highlight: list[tuple[int, int]])`.
- Algorithm: meaning top-`candidates` by exact int8 dot product over the filtered shards; keyword top-`candidates` from FTS5 with the query reduced to plain words (each word quoted; FTS operators stripped); reciprocal rank fusion `w/(60+rank)` with `w = meaning_pct/100` and `1 − w`; debate score = `focus * best_passage + (1 − focus) * (matched / max(total, 3))` where `matched` counts the debate's passages whose fused score ≥ the threshold. Highlights = query words (Porter-stemmed) found in the excerpt.

- [ ] **Step 1: Failing tests:**
  - `test_focused_debate_beats_single_strong_mention` (fixture index: debate A has 6 of 8 passages on topic, debate B 1 strong passage of 20 → A first).
  - `test_keyword_only_match_found` (an exact phrase the fake embedder can't match still appears).
  - `test_filters_years_chamber_source`.
  - `test_query_syntax_is_plain_words` (Review Focus 4: each of `'"'`, `'*'`, `'AND'`, `'NEAR(x y)'`, `'('`, `'§ 1983'`, `'42 U.S.C.'`, `'🙂'`, `'x' * 5000` → no exception).
  - `test_empty_index_returns_no_results_and_coverage`.
  - `test_elapsed_ms_reported`.
- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run — PASS; suite green.
- [ ] **Step 5:** Commit `crecsearch: hybrid search with debate focus ranking`.
- [ ] **Step 6 (on the Mac, after Task 12's first real index of at least one decade):** fill `quality_queries.toml` with Carter, tune `focus_pct` and `threshold_pct` so every expected debate is in the top 10, set those as the website defaults, record the values and the timing of a full-range search on VPS-1 in build-decisions. If a full-range search takes over `search_slow_ms`, note it for an approximate-index follow-up; don't build one in this plan.

### Task 10: Website page, routes and settings

**Files:**
- Create: `webapp/search.py` (routes), `webapp/templates/record.html`, `tests/webapp/test_record_search.py`
- Modify: `webapp/app.py` (include the routes; header link "Record search"), `webapp/db.py` (`DEFAULTS` gain the search-time settings), `webapp/app.py` `SETTING_MAX` / `SETTING_LABELS`, `webapp/templates/base.html`, `webapp/templates/settings.html` (search settings editable; index settings read-only from `Config`, under "Record index (change with crecsearch config on the Mac)")

**Interfaces:**
- Consumes: `search.search`, `Index(readonly=True)`, `Embedder` (created once, lazily, behind a factory argument `embedder_factory` on `create_app` so tests pass `FakeEmbedder`), `Config`.
- Produces routes (all signed-in only, same CSRF and security headers as the rest of the site): `GET /record` (form + coverage), `GET /record/results?q=&from=&to=&chamber=&source=` (results page), `GET /record/export.xlsx?…same…` (columns: Citation, Heading, Date, Chamber, Source, Excerpt, PDF link, govinfo link), `GET /record/debate/{debate_id}` (all passages of one debate, for "show more").

- [ ] **Step 1: Failing tests:**
  - `test_record_requires_login`.
  - `test_results_show_citation_excerpt_and_links` (fixture index).
  - `test_scanned_result_shows_label` (exact copy `Scanned text: check the PDF before quoting.`).
  - `test_no_index_shows_message_not_500` (Review Focus 5; exact copy `The Record index isn't on this server yet. Run crecsearch sync from the Mac.`).
  - `test_index_swapped_mid_request_no_500`.
  - `test_export_xlsx_columns_and_rows`.
  - `test_copy_citations_text_present` (the page holds a plain-text block of the shown citations, one per line, for the Copy button).
  - `test_search_settings_editable_and_validated` (`search_meaning_pct` 0–100; others ≥1).
  - `test_index_settings_shown_read_only`.
  - `test_query_longer_than_2000_chars_rejected_with_message`.
- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement. Search runs in a thread pool so a slow search doesn't block other pages; the single-worker rule in the Dockerfile stays.
- [ ] **Step 4:** Run — PASS; suite green.
- [ ] **Step 5:** Commit `webapp: Record search page`.

### Task 11: Deployment

**Files:**
- Modify: `Dockerfile` (install CPU-only torch from the PyTorch CPU index, then `.[search]`; pre-download the model into the image at build time so the app never downloads at runtime), `deploy/requirements.lock`, `deploy/docker-compose.yml` (new `indexer` service: same image, `command: python -m crecsearch update --home /data/record/current`, `restart: "no"`, `cpus` from `$CRECSEARCH_CPUS` default `1`, env `GOVINFO_API_KEY`, same volume; app mounts `/data/record` read-only), `deploy/setup.sh` and `deploy/update.sh` (install the new timer; ask for the govinfo key once and write it to `.env`), `docs/web-setup.md` (key, VPS-1 disk check, SSH key for `sync`, running `crecsearch` on the Mac)
- Create: `deploy/crecsearch-update.service`, `deploy/crecsearch-update.timer` (`OnCalendar=*-*-* 03:00`, `Persistent=true`), `docs/record-search.md` (Mac guide: install, `export GOVINFO_API_KEY=…`, `crecsearch index`, `pause`, `status`, `sync`, adding/removing sources)
- Test: `tests/webapp/test_deploy_files.py` (extend)

- [ ] **Step 1: Failing tests:** extend `test_deploy_files.py`: compose has `indexer` with no published ports and the key from env; the app's record mount is read-only; timer exists and setup/update install it; `.env` template never contains a real key; Dockerfile installs the `search` extra.
- [ ] **Step 2:** Run — FAIL.
- [ ] **Step 3:** Implement. The nightly timer's update time comes from the `update_hour` setting at install time (record the ruling: changing it means re-running `update.sh`).
- [ ] **Step 4:** Run — PASS; suite green.
- [ ] **Step 5:** Commit `deploy: Record search indexer service and nightly update`.

### Task 12: First real run (Carter's Mac and server)

Manual, guided by `docs/record-search.md`; nothing here is automated in CI.

- [ ] **Step 1:** On the Mac: `crecsearch index --from 2015` (one decade, newest first). Check `crecsearch status`, pause and resume once, and check the passage count didn't change.
- [ ] **Step 2:** `crecsearch sync …` to the server; on the site, run three searches and check that the citations match the PDF pages.
- [ ] **Step 3:** Task 9 Step 6 (quality queries and tuning).
- [ ] **Step 4:** Start the full run: `crecsearch index`. Sync after each finished decade.
- [ ] **Step 5:** Record measured size, speed and search times in `docs/build-decisions.md`; open the PR `feature/crecsearch` → `feature/webapp`.
