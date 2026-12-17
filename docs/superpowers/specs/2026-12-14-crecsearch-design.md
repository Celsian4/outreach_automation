# Congressional Record topic search: design

Dec 14, 2026 · @Carter

A new Record search page on the templatemerge website finds the debates in the Congressional Record that are focused on a topic described in plain English, across every year from 1873 to today. It ranks passages by meaning, using a model that runs on the server, and it never sends the search wording to an outside service.

## Purpose and decisions

Carter builds legislative history for amicus briefs. They need to find where Congress discussed a topic or sub-topic, such as "whether the statute was meant to reach private actors", even when the debate never uses the words they would type. govinfo's own search only matches keywords.

Carter decided the following on 2026-12-14:

- **Purpose:** legislative history for briefs. Results are found by topic and focus. Who spoke is read on the page afterward, so there is no member-by-member search.
- **Output:** a ranked list of passages, each with an excerpt, an exact citation and a link to the page. It should be fast and cheap. An AI-written memo may come later and is out of scope now.
- **Coverage:** all years, indexed in advance (bound Record 1873 to 2017, daily Record after that). Earlier records (Annals of Congress, Register of Debates, Congressional Globe) will be added later.
- **Future sources (not built yet):** Annals of Congress, Register of Debates, Congressional Globe (pre-1873 debates); the House Journal and the Senate Journal, each as its own source so either can be turned on or off (added at Carter's request 2026-12-15).
- **Matching:** meaning matching with an embedding model on Carter's own server (approach B). Nothing leaves the server at search time.
- **Access:** Carter searches from the Mac at home. The work network blocks the site as a new domain, and that stays as it is.

## Goals, non-goals, anti-goals

**Goals**

- Find debates *focused* on a topic, ranked above passing mentions, across 1873 to today in one search.
- Every result can be cited as it stands: volume, page, date, chamber and edition, with a link to the PDF page.
- A search answers in a few seconds on the server, with no per-search cost.
- New issues of the Record are added automatically every night.
- Sources are pluggable, so the pre-1873 records can be added later without redesigning anything.

**Non-goals (for now)**

- AI-written summaries or memos.
- Searching or filtering by member, party or vote.
- Bills, committee reports and hearings (other govinfo collections).
- Reaching the site from the work network.

**Anti-goals (a failure even if it works)**

- An excerpt that is not the Record's exact text, or a citation that points to the wrong page. Excerpts are always verbatim stored text, never generated.
- Hiding that old text was machine-read from scans. Results from scanned years are labeled so Carter checks the PDF before quoting.
- Indexing work that slows down or breaks the merge tool on the same site.

## Approaches

Carter picked B. All three share the same download, passage splitting, debate grouping and keyword index. They differ only in how meaning is matched.

| Approach | How meaning is matched | Cost | Tradeoff | Status |
| --- | --- | --- | --- | --- |
| A. Hosted embeddings | Voyage AI embeds each passage and each query | about $25 to $40 once, then fractions of a cent per search | Best quality; search wording leaves the server | Not chosen |
| **B. Local embeddings** | A small open model on the server embeds passages and queries | $0 per use; bigger server | All in-house; somewhat weaker matching; first indexing takes days of CPU | **Chosen** |
| C. Keyword + query writing | Claude rewrites the question into many keyword variants | Cheapest | Only finds debates that use a guessed word | Not chosen |

B keeps queries about Carter's briefs in-house. Switching to A later only changes the embedding module and needs a re-index, because the model is a setting.

## The search page

A "Record search" link sits in the site header next to Batches, behind the same sign-in and authenticator code. One box takes the topic in plain words. Filters narrow it by years or Congresses, chamber (House, Senate, Extensions of Remarks) and edition. Results come back as debates, best first. The quote and citation in the sketch are made up for illustration.

```
Record search                                 Indexed: 1873-2026 (98%)  [Settings]
+--------------------------------------------------------------------------+
| whether Congress meant the act to reach private conduct, not just states |
+--------------------------------------------------------------------------+
Years [1866] to [1875]   Chamber [All v]   [Search]

1. CIVIL RIGHTS BILL -- Senate, Feb 3, 1875 (43rd Cong., 2d Sess.)
   Debate focus: high (14 of 22 passages match)            Scanned text: check PDF
   "...the bill would reach the conduct of individuals as well as of the
   States, and therein lies the objection..."
   3 Cong. Rec. 943 (1875)   [PDF page]  [govinfo]  [show 3 more passages]

2. ...
```

Each result shows:

- The debate's heading, chamber, date and Congress.
- How focused the debate is on the topic: how many of its passages match, not just one good line.
- Its best one to three passages, verbatim, with the words that best match highlighted.
- A citation in the form `<vol> Cong. Rec. <page> (<year>)`. The daily edition reads `<vol> Cong. Rec. <H/S/E page> (daily ed. <Mon. D, YYYY>)`.
- Links to the PDF page and to govinfo's details page.
- A "scanned text" label for years that come from scans.

A "Copy citations" button copies the shown results as plain text. An "Export" link downloads a spreadsheet of the results (citation, heading, date, excerpt, link) for Carter's notes. The page also shows indexing coverage, so Carter knows when a year isn't searchable yet.

## Sources and download

A separate indexer process downloads everything once, then adds new issues every night. It never runs inside the website process.

| Years | govinfo collection | Unit we fetch | Text | Speaker metadata |
| --- | --- | --- | --- | --- |
| 1873 to 1998 | CRECB (bound edition, Library of Congress scans) | a whole day's House, Senate or Extensions section | machine-read from scans; quality varies | none |
| 1999 to 2017 | CRECB (bound edition, born digital) | one article per debate or speech | clean | yes |
| 2018 to today | CREC (daily edition) | one article per debate or speech | clean | yes |
| before 1873 | not on govinfo (Library of Congress) | later, through the same source interface | scans | none |

- **Bound edition first.** Where both editions exist, the bound edition is used, because its page numbers are the ones briefs normally cite. When GPO publishes a new bound year, the nightly job swaps that year over and drops its daily-edition copy. Whether to keep both editions searchable is a setting, off by default.
- **API use:** the indexer lists packages per collection and date (`/published` and `/collections` with `offsetMark` paging), lists granules per package, and fetches each granule's HTML text and summary JSON. The summary gives the title, pages, chamber, members and cited bills. PDFs are linked, not stored.
- **Rate limit:** the api.data.gov key allows 36,000 requests an hour (and 1,200 a minute, 40 a second). The indexer keeps under a configurable 80% of that, backs off on HTTP 429 and 503 (honoring Retry-After), and resumes where it stopped after a restart.
- **The key** lives in the server's `.env` as `GOVINFO_API_KEY`, like the site secret, and never goes in the repo or in Settings.
- **Stored data:** raw HTML and summary JSON are kept compressed on disk, so splitting or the model can be redone without downloading again.
- **Pluggable sources, added and removed freely** (Carter, 2026-12-14). Each source (CRECB, CREC, later the Library of Congress debates or other records) implements one small interface: list units for a date range, fetch a unit's text and metadata, split it, and give its citation format. Sources are registered by name in a registry. The `crecsearch sources` command lists them, and `sources add` / `sources remove` turn one on or off, optionally for a year range. Removing a source deletes its passages, vectors and keyword entries from the index without touching the others, and its raw downloads stay on the Mac so re-adding it doesn't download again. Every passage carries its source name, results show it, and the search page can filter by source. Adding a source means writing one module plus fixtures and tests, with no changes to search, ranking or the page.

Facts above were checked on 2026-12-14 in the [govinfo API README](https://github.com/usgpo/api), [govinfo help for CREC](https://www.govinfo.gov/help/crec) and [for CRECB](https://www.govinfo.gov/help/crecb). The exact split year between scanned and born-digital bound volumes (1998 or 1999) is confirmed in task 1 of the build.

## Passages, debates and citations

Every indexed unit is split into **passages** of a few paragraphs, and passages are grouped into **debates**. A passage is what gets matched and quoted. A debate is what gets ranked.

- **Passage:** about 200 to 400 words (setting), cut on paragraph and speaker boundaries, never mid-sentence. It overlaps its neighbor by one paragraph (setting). Each passage records the page it starts on and the page it ends on, read from the page markers in the HTML text.
- **Debate, for article-level years:** one govinfo granule is one debate. Its heading is the granule title.
- **Debate, for scanned years:** the indexer splits each day's section itself. It starts a new debate at a heading line (the Record prints subject headings in capitals) and keeps consecutive passages under that heading together. Speaker turns ("Mr. SUMNER.", "The VICE PRESIDENT.") are split points but don't start a new debate. When no heading is found, the section is cut into page-sized debates so nothing is lost.
- **Citation:** built only from stored metadata and the page markers, never from model output. Bound: `<vol> Cong. Rec. <page>[-<page>] (<year>)`. Daily: `<vol> Cong. Rec. <H|S|E><page> (daily ed. <Mon. D, YYYY>)`. The format is plain text, so Carter can adjust it to the brief's citation style.
- **Links:** the PDF link points at the granule's PDF. For multi-page scanned sections it adds `#page=N` when the offset is known.
- **Text cleanup for scans:** hyphenated line breaks are rejoined and page headers and footers removed before splitting. Excerpts show the cleaned text, and the PDF link is always there for checking.

## Search and ranking

Each search runs a meaning match and a keyword match over passages, merges them, then ranks debates by how focused they are on the topic.

1. **Embed the query** with the same local model used for passages (about 0.1 s on CPU).
2. **Meaning match:** compare the query against every passage vector inside the filters and keep the top 500 (setting). Vectors are stored compactly (256 numbers per passage, one byte each), so the whole Record fits in roughly 2 GB and an exact scan stays in the low seconds. If measured search time passes 3 seconds (setting), the builder adds an approximate index.
3. **Keyword match:** SQLite full-text search (FTS5, BM25 ranking) over the same passages, top 500. This catches exact statutory phrases and names the model may blur.
4. **Merge:** reciprocal rank fusion of the two lists. The meaning-versus-keyword weight is a setting, default 0.7 to 0.3.
5. **Rank debates:** a debate's score combines its best passage's score with how many of its passages cleared a match threshold, relative to its length. A long debate mostly about the topic beats a single strong line in an unrelated debate. The balance and threshold are settings.
6. **Show** the top 25 debates (setting), each with its best 1 to 3 passages.

**Model (my call):** the text model of [EmbeddingGemma 2](https://ai.google.dev/gemma/docs/embeddinggemma) from Google. It has 270 million parameters, an Apache 2.0 license and an 8,192-token context, and its vectors can be cut to 256 numbers with little loss. It is small enough to embed queries on VPS-1. The model is a setting. Alternatives are Qwen3-Embedding-0.6B (Apache 2.0, somewhat higher English benchmark scores, about twice the size) and harrier-oss-v1 (MIT, newer and less proven). Models under non-commercial licenses (jina v5) are excluded. Changing the model means a full re-embed on the Mac.

**No reranker in version 1.** A second-pass reranking model would cost several seconds per search on CPU. It is left as a later setting if result quality needs it.

## Settings, server, deployment and testing

**Settings.** Every default below is a site setting on the Settings page, per the project rule. Settings that change how the index is built show a note that saving them starts a re-index.

| Setting | Default | Re-index? |
| --- | --- | --- |
| Sections included | House, Senate, Extensions (Daily Digest off) | yes |
| Keep daily edition where bound exists | off | yes |
| Passage length / overlap | 300 words / 1 paragraph | yes |
| Embedding model / vector size | EmbeddingGemma 2 (text) / 256 | yes |
| Meaning vs keyword weight | 0.7 / 0.3 | no |
| Candidates per matcher | 500 | no |
| Debate focus balance / match threshold | builder sets after tuning on test queries | no |
| Results per page | 25 | no |
| Default year range | all | no |
| Nightly update time | 03:00 site time | no |
| API share of rate limit | 80% | no |
| Indexer CPU cores | all but 1 | no |

**Size and server (estimates, measured in task 1).** The Record since 1873 is roughly 2 million pages, about 2 billion words and 6 to 7 million passages. Carter's current server is OVH VPS-1 (2 cores, 4 GB RAM, 40 GB disk). The plan is to start on VPS-1. The Mac keeps the raw downloads, and the server keeps only passage text, the keyword index and the vectors, which is estimated at 20 to 25 GB. Upgrade to VPS-3 (100 GB, $12.32 a month) only if the measured size or search speed doesn't fit. Prices from [OVH](https://us.ovhcloud.com/vps/), 2026-12-14.

**First indexing runs on Carter's Mac** (agreed 2026-12-14). The same `crecsearch` indexer command runs on the Mac. It downloads everything (about two days at the rate limit), splits and embeds it, and writes the finished index. A sync command then copies the index to the server over SSH. The Mac can use its GPU, so embedding is expected to take hours to a day or two rather than weeks. After that, the server's nightly job handles only new issues, a few hundred passages a day, which 2 cores can manage. Bulk re-indexing, such as a model change or adding pre-1873 records, also runs on the Mac.

**Pause, resume and saved progress** (Carter's requirement, 2026-12-14). A multi-day run must never lose more than a few minutes of work.

- **Work is tracked per unit.** A unit is one granule (one debate, or one day's section in scanned years). A progress database on the Mac records each unit's stage: listed, downloaded, split, embedded. Every stage is safe to repeat, so a unit half-done when the run stopped is simply redone.
- **Progress is saved in small batches.** Embedded vectors and the progress records are committed together every 1,000 passages or 60 seconds, whichever comes first (both settings). Vector files are written to a temporary name and renamed into place, so a crash or power cut can never leave a half-written file.
- **Pause:** `crecsearch index --pause` from another window, or Ctrl+C once. The indexer finishes the current batch, saves it and exits cleanly. A second Ctrl+C stops at once, losing only the unsaved batch.
- **Resume:** run the same `crecsearch index` command again. It picks up from the saved state, with no flags or bookkeeping.
- **Stages run independently.** Downloading can continue while embedding is paused, and the reverse. A failed download (network drop, govinfo error) is retried later and listed in the status, without stopping the run.
- **Status:** `crecsearch status` shows units done and remaining per stage and per decade, speed, an estimated finish time, and any units that keep failing.
- **The Mac stays awake** during a run (the indexer holds a macOS no-sleep assertion, like `caffeinate`). Closing the lid or a restart is handled as an unexpected stop and resumes normally.
- **Sync only copies finished work.** The server receives completed decades as they finish, so search coverage grows during the run.
- **Tested:** a test stops the indexer at random points, including mid-batch, then resumes it and checks the result is identical to an uninterrupted run.

**Deployment.** A new `indexer` service in the existing Docker Compose file runs alongside the app with a CPU limit, writing to its own `/data/record/` folder (a separate SQLite database plus the vector file). The website only reads it. Nightly runs are triggered by a systemd timer, like the existing cleanup timer. `docs/web-setup.md` gains the key setup and the server upgrade steps.

**Code layout.** A new `crecsearch` package (sources, govinfo client, splitter, citations, embedder, index, ranker) is plain Python with no web code. `webapp` adds only the page, routes and settings. Only `crecsearch/embed.py` imports the model library, and only `crecsearch/govinfo.py` makes network calls. Both have fakes in tests.

**Testing.** A failing test comes first for every piece, and pytest stays green. Tests use a fake govinfo client serving recorded fixtures: real CREC and CRECB granule JSON and HTML, including a scanned 1870s section. They are recorded once from the server or Mac, because this build environment can't reach api.govinfo.gov. A deterministic fake embedder keeps tests fast. Key cases: citations and page ranges, splitting scanned sections at headings and speakers, rank fusion and debate focus, resume after interruption, 429 back-off, and swapping bound for daily. A small set of real test queries with known answers checks result quality on the server. Rulings go in `docs/build-decisions.md` in the existing style.

## Open question and calls made

**Open for Carter**

- [ ] Server: start on VPS-1 and upgrade to VPS-3 only if the measured index doesn't fit. Carter to confirm.

**Calls made in this design (Carter to check)**

- Bound edition preferred where both exist, and daily copies dropped by default.
- Daily Digest left out by default (it summarizes floor action rather than recording debate).
- Results grouped by debate and ranked by focus, not as loose passages.
- "Copy citations" and spreadsheet export on the results page.
- EmbeddingGemma 2 (text) at 256 numbers per passage, with no reranker in version 1.
- Indexer as a separate service for nightly updates; raw downloads kept on the Mac, not the server.
- New `crecsearch` package on a new branch `feature/crecsearch` off `feature/webapp`.

**Left to the builder:** exact passage cut rules, the heading detector for scanned years, the debate focus formula and its tuning, and whether an approximate vector index is needed after timing real searches.

## Sources

- [govinfo API README (endpoints, rate limits)](https://github.com/usgpo/api)
- [govinfo help: Congressional Record (CREC)](https://www.govinfo.gov/help/crec)
- [govinfo help: bound Congressional Record (CRECB)](https://www.govinfo.gov/help/crecb)
- [GPO: digitization complete back to 1873](https://gpo.gov/who-we-are/news-media/news-and-press-releases/gpo-completes-digitization-of-the-historical-congressional-record)
- [usgpo/api issue 149 (member metadata in CREC granules)](https://www.github.com/usgpo/api/issues/149)
- [EmbeddingGemma paper](https://arxiv.org/abs/2509.20354)
- [OVH VPS plans](https://us.ovhcloud.com/vps/)
