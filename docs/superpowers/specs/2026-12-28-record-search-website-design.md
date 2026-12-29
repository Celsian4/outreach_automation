# Record search website: design

2026-12-28 · Carter

## What this is and why

A search page that runs on Carter's Mac and puts the whole index behind one box. You describe a topic, get ranked debates and statutes, and see each passage highlighted on its scanned page. It replaces typing `crecsearch search` commands in Terminal.

- **Who it's for:** Carter now. Carter's team later, once it moves to a server.
- **Why:** the search is for legislative history in briefs. A passage is only usable once it has been checked against the printed page, and today that means opening a PDF by hand and hunting for the text.
- **What it reads:** the index already on the Mac (`~/CRECSearch`). Nothing is re-embedded, re-dated or changed.
- **Mock-up:** https://claude.ai/artifact/UiQMCxrMmnAYHqjD79oST1 (clickable; the look Carter approved on 2026-12-28).

## What you will see

The mock-up is the reference for layout, colours and type (navy `#16314f`, pale blue-grey bands, yellow highlight, Source Serif 4 for headings and quoted text, Inter for controls). Every control below is custom-styled like the mock-up; none is a bare browser control.

1. **Top bar.** The name, a status line ("Loading the search model", "Ready. About 5 million passages, 1789 to 2024", or what is wrong), Past searches, Settings.
2. **Search box.** Plain words, up to 2,000 characters. Enter searches, Shift+Enter makes a new line.
3. **Search in.** A menu with "All sources" and one row per source in the index, each with a checkbox, its years and its passage count. Pointing at a row, or tabbing to it, shows what the source is, where its text comes from and how it is cited.
4. **Years.** A menu with From and To, quick picks ("All years" and one per source's coverage), and a strip showing which sources cover the chosen years.
5. **Chamber.** A switch: All, Senate, House. It applies to debates and lists the chambers the chosen sources actually have, so Extensions of Remarks appears only if the index gains the modern Record.
6. **More options.**
   - *How to match:* a slider from "Exact words only" (0) to "Meaning only" (1) that snaps every 0.05, with tick marks and a readout such as "Meaning 0.70, exact words 0.30".
   - *Results at a time:* 25, 50 or 100.
   - *Kinds of statute:* a checklist (public laws, resolutions, proclamations, treaties, other, private laws). Private laws start unticked. Shown only when the index holds the Statutes.
   - *Hide index and table pages:* shown only when the index holds a source that has such pages (the newly OCR'd Globe).
7. **Results.** Two tabs, Debates and Statutes, each ranked on its own. Above the list: "1 to 25 of the 500 best matches", how long each step took, Copy all citations, Export to Excel. Each result shows its heading, source, chamber, date and Congress, how much of the debate is on the topic ("9 of 14 passages are on your topic"), a caution when the text came from a scan, the best passage as a short excerpt with the searcher's words marked, the citation, Copy citation, See it on the page, and a link to the whole debate. "Show the next 25" adds more below.
8. **Page pane.** "See it on the page" opens the scanned page beside the results (below them in a narrow window) with the passage in yellow and the searcher's words in orange. It has Page image and Text tabs, previous and next page, and Open the PDF.
9. **Whole debate.** Every passage of one debate in order, words marked, each with See it on the page. This page exists today; it gains the page pane.
10. **Past searches.** The last 200 searches on this Mac with their filters, newest first. Clicking one runs it again. A button clears the list.
11. **Settings.** Every default in the table under "Settings" below.

## Goals, what is left out, and what would make it a failure

**Goals**
- One command starts it on the Mac and opens the page in the browser.
- Every filter and weighting the Terminal command has is reachable from the page. Its two display options (passages per result, excerpt length) become settings.
- A result from the bound Congressional Record can be checked on its scanned page, with the passage highlighted, in one click.
- A typical search takes about 5 seconds once the site is warmed up. This is a target to measure on the Mac, not a promise. The page shows the time of each step.
- The same code can later run on a server, behind the sign-in the website already has.

**Not in this build**
- Saving passages into lists (wanted later; Carter, 2026-12-28).
- Browsing a source page by page (wanted later; Carter, 2026-12-28).
- Hosting for the team, or any change to the server.
- Exact-phrase matching ("words in quotes"). It appeared in the first mock-up but would be a new search feature, so it is out.
- Adding, merging or re-indexing sources. The site shows whatever the index holds.
- Highlighting on Globe or Statutes pages (see "See it on the page").
- AI summaries or memos.

**It has failed if**
- it changes the index, or writes anything under the index folder;
- it sends the searcher's words, or any passage text, to another computer;
- it draws a highlight in the wrong place (no highlight plus a note is the correct behaviour when unsure);
- a citation differs from what `crecsearch search` prints for the same passage;
- a default cannot be changed in Settings;
- a warmed-up search is slower than the same search in the Terminal session.

## Ways to build it

| | A. Grow the website's existing Record page (picked) | B. Add search to the page viewer (`crecsearch inspect`) | C. A new, separate app |
| --- | --- | --- | --- |
| What exists | Search form, ranked results, Excel export, whole-debate page, settings, sign-in, tests. Never run on the real index. | Runs on the Mac with one command; shows scanned pages; browses by source, year, volume, day. | Nothing. |
| Work to reach the mock-up | New look, menus, paging, page pane, a local start command. | Add search, results, export, settings to a one-file page and a hand-written server. | Everything, plus a second toolchain. |
| Moving to a server for the team | Already built for it. | Would have to be rebuilt on the website. | Would need its own sign-in and hosting. |
| Main cost | Page-image code must be shared with the viewer rather than copied. | Fast now, thrown away later. | Most freedom in look, most to maintain. |

**Picked: A.** It reuses the most, and it is the only one that does not have to be redone when the team needs it. The viewer's page-image code (PDF cache and renderer) moves to a place both can use. Carter left the how to me; this is my call.

## How it works

**Starting it.** One command, for example `.venv/bin/python -m webapp.local`, starts the site and opens `http://127.0.0.1:<port>/record`. It takes the index folder (default `~/CRECSearch`) and a folder for the site's own data: settings, past searches and the page-image cache (default beside the index, never inside it).

**Local mode.** Started this way the site has no sign-in, listens only on the Mac itself (127.0.0.1) and refuses any other address. It shows Record search and Settings only, not the templatemerge pages.

**On the server.** This build is for local mode, and no deploy file changes. The server's next update will still pick up the new page, so it must be safe there: sign-in stays exactly as now, the page says the index isn't on the server (as today), and where page images can't be drawn (no renderer installed, or no writable cache) the pane falls back to the text and the Open the PDF link. Settings stay site-wide, as now. Past searches are kept per signed-in person; local mode has one local person.

**Warm-up.** The model starts loading as soon as the site starts, so the first search does not wait for it. The status line says when it is ready.

**A search, step by step**
1. The words are turned into a vector by the model on the Mac.
2. Meaning match: that vector is compared with every passage of the chosen sources and years.
3. Exact-word match: the keyword index ranks passages containing the words.
4. The two rankings are fused using the "How to match" weight.
5. Passages are grouped into debates, and debates are ranked by best passage and by how much of the debate is on the topic. This is today's ranking, unchanged.
6. The ranked list (ids and scores only) is kept in memory, cut at the "most results" setting (500).
7. The first 25 debates are opened: text, citation, marked words.
8. "Show the next 25" opens the next slice of the kept list. Nothing is searched again.

**Kept lists.** The site keeps the ranked lists of the last 20 searches. A list is a few megabytes at most (estimate, to be measured). If a list has been dropped, asking for more runs the search again.

**Two lists.** Debates and Statutes are ranked separately and shown as two tabs. This keeps an earlier ruling (S5 in `docs/build-decisions.md`): a match is judged against the best passage in its own search, so one mixed list would let one source crowd out the other. If only one group is selected there are no tabs.

**The address holds the search.** Words, sources, years, chamber, options, tab and how many results are shown all sit in the page address, as now. Back, forward and reload work, and a past search is just a link.

**Controls and what they drive**

| Control | Existing engine option | Default |
| --- | --- | --- |
| Search in | `Filters.sources` (`--source`) | all sources |
| Years | `Filters.year_from`, `year_to` (`--from`, `--to`) | all years |
| Chamber | `Filters.chambers` (`--chamber`) | all |
| Kinds of statute | `Filters.chambers` on the Statutes list (`--chamber`, `--private`) | all but private laws |
| Hide index and table pages | `--no-index-pages` | on |
| How to match | `SearchSettings.meaning_pct` (`--meaning`); 0.70 = 70 | 0.70 |
| Results at a time | page size of the kept list (replaces `SearchSettings.results`) | 25 |

**Source descriptions.** Each source's name, description, where its text comes from and a sample citation are written once in the source's own code, next to its parser. Years and passage counts are read from the index. A source added later shows up in the menu without touching the page.

**Copy and export.** "Copy all citations" and "Export to Excel" cover the results currently shown on the page, in the open tab.

**Passages per result.** Each result shows its best passage as an excerpt around the marked words. Two settings, matching the Terminal's `--passages` and `--width`, change how many passages (1 to 3) and how long the excerpt is.

**Past searches.** Saved in the site's own data folder with the time, filters and step timings. Nothing leaves the Mac.

## See it on the page

| Source | What the pane shows | Highlight in this build |
| --- | --- | --- |
| Congressional Record, 1873 to 1940 | The scanned page, from GovInfo's PDF of that day's section | Yes: passage and searcher's words |
| Congressional Globe (Internet Archive scans) | The page image from the Internet Archive | No. Page and text only |
| Statutes at Large | No scan. The text, and a link to GovInfo's PDF | Words marked in the text |
| Any other source, such as the newly OCR'd Globe if it joins the index | The text, and the passage's stored link | Words marked in the text |

**How the highlight is found (bound Record).**
- Each passage's stored link already names its PDF and the page inside it.
- The PDF is fetched from GovInfo's public link the first time any page of that section is viewed, then kept in a page cache in the site's data folder (2 GB by default, oldest dropped first). The cache and renderer are the viewer's existing code, moved where both can use it. The PDF tested was 7.5 MB.
- GovInfo's PDFs carry the position of every word. The passage's words are matched, in order, against the words on the page. The match must tolerate hyphen joins and dropped running heads.
- Matched words are merged into line-high bands per column. The searcher's words inside the passage get the second colour.
- If a passage runs onto the next page, the pane says so and the next page shows the rest.
- If too few of the passage's words can be placed, the pane shows the page with no highlight and says "Couldn't place this passage on the page". The cut-off is the builder's to set and test.

**What was checked.** One page: page 5 of volume 1 (Senate, March 6, 1873). All 2,084 words had positions and the highlight lined up with the scan. Not yet checked: other decades, long sections, and the 1930s pages where GovInfo's text joins the two columns.

**Waiting.** The first view of a section downloads its PDF, so the pane shows "Fetching this page from GovInfo". Later views of that section are immediate. Searching needs no internet; first views of pages do.

**The picture and the highlight are separate.** The page image is drawn once and cached. Highlight positions are sent as fractions of the page and drawn over the image by the browser.

## Speed

Measured on the Mac on 2026-12-28, whole index, data already in memory:

| Step | Time |
| --- | --- |
| Understanding the query | 0.1 s |
| Meaning match over about 5 million passages | 2.6 to 2.9 s |
| Looking up the matches | 0.6 to 1.1 s |
| Exact-word match, typical query | under 0.5 s |
| Opening and marking 25 results | under 0.1 s |

The first search after the site starts reads from disk and is much slower (lookups 14 to 21 s, a long question 64 s on the exact-word side).

**Fix 1, exact-word match: make it.** Today it opens the full record of every passage containing any of the words. Ranking inside the keyword index first, and opening only the top ones, gave identical results on the two searches compared. The build confirms that with a unit test on the small test index, and on the Mac with the real-index questions below.

**Fix 2, match cutoff: Carter decides.** The 60% cutoff counts about 99% of passages as matches, so every search looks up 200,000 of them. At 90% the speed problem goes away but only 2 to 8 of the top 10 stay the same. The build adds a **Compare settings** page: one query, two settings, results side by side. The cutoff stays at 60% until Carter picks.

**Step timings.** The search engine reports the time of each step, and the page shows them on every search.

**Two lists do not double the work.** The Statutes list scans only the Statutes' passages, and the Debates list only the debates'.

## Settings, rules it keeps, and testing

**Settings (all changeable on the Settings page)**

| Setting | Default |
| --- | --- |
| How to match | 0.70 |
| Results at a time | 25 |
| Most results kept per search | 500 |
| Match cutoff | 60% |
| Focus weight | 50% |
| Candidates from each side | 500 |
| Default sources | all |
| Default years | all (the old page defaulted to 1873 onward) |
| Hide index and table pages | on |
| Private laws | off |
| Searches remembered | 200 |
| Kept ranked lists | 20 |
| Page cache size | 2,000 MB |
| Passages shown per result | 1 |
| Excerpt length | 300 characters |
| Slow-search notice | 3 s |

**Rules it keeps**
- The index is opened read-only.
- The only outside requests are for page images: GovInfo's and the Internet Archive's public links, with no key and no search words.
- Fonts and scripts are served by the site itself. Nothing loads from Google or a CDN.
- Search logic stays in `crecsearch`; the website only asks and formats.
- A failing test comes first for every change, and the three test suites stay green.

**Testing**
- Ranking: for the same settings, the first 25 results match today's `search()` exactly.
- Paging: slices of the kept list, a dropped list, the 500 cap.
- Placing a passage on a page: one or two real pages cut from a public GovInfo PDF as fixtures, plus cases for hyphens, a passage across two pages, and a passage that cannot be placed.
- Website: every route in local mode and in server mode; local mode refuses a non-local address.
- On the Mac with the real index, run by the builder through a Remote Control session as in earlier work: about ten real questions compared with the Terminal's results, the old and new exact-word match compared, highlights spot-checked across decades, and step timings recorded. The questions are the timing test's sample searches if they are still on the Mac, plus any Carter supplies.

## Calls I made, for Carter to check

1. Build on the website's existing Record page, with a local start command.
2. No sign-in in local mode, and local mode listens only on the Mac.
3. Debates and Statutes are two tabs, not one mixed list. The first mock-up showed one list; the mock-up now shows the tabs.
4. Highlights for the bound Record only in this build.
5. No highlight, with a note, when a passage can't be placed confidently.
6. 25 at a time from the best 500. Copy and export cover what is shown.
7. The match cutoff stays at 60% until Carter compares.
8. Past searches are kept on the Mac (last 200) and can be cleared.
9. Default years become "all".
10. Exact-phrase matching is left out.
11. The Globe appears once per copy the index holds. If the newly OCR'd Globe joins the index beside the Internet Archive one, the same debate can appear twice; untick one in Search in, or drop it from the default sources. No de-duplication in this build.
12. The page-image cache sits in the site's data folder, not in the index folder.

**Later, in rough order:** saved passage lists; browsing sources (the viewer's tree is the starting point); Globe highlights; moving to a server for the team; exact phrases.

## Left to the builder

Route names, file layout, the command's name, how the kept lists are stored, the word-matching method and its cut-off, the JavaScript structure, and test fixtures.
