# Record search: building the index on the Mac

The website's **Record search** page ranks Congressional Record debates by how focused they
are on a topic you describe in plain English. It reads an *index* of the Record. The index is
built once on your Mac (a long job: leave the Mac plugged in; it can be paused and resumed),
copied to the server with `crecsearch sync`, and then the server keeps it current by itself
every night.

All commands below are typed in **Terminal** on the Mac. `~/CRECSearch` is where the index
lives unless you say otherwise.

## 1. Install

You need Python 3.10 or newer (`python3 --version`). In Terminal, from the project folder
(type `cd ` and drag the folder into the window, then press Return; the project folder is the
one that holds the `crecsearch`, `templatemerge` and `webapp` folders):

```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements-dev.txt -e "./crecsearch[embed]"
```

(Only the index, without the website and the tests: `pip install -e "./crecsearch[embed]"`.)

This takes a few minutes and downloads the embedding model's software (about 1-2 GB). Every
time you open a new Terminal window later, run `cd` to the project folder and
`source .venv/bin/activate` first; the prompt then starts with `(.venv)`.

Check it: `crecsearch --help` lists the commands.

## 2. Get and save your key

The Record comes from the government's govinfo service, which needs a free key.

1. Go to <https://api.data.gov/signup/> and ask for a key. It arrives by email.
2. Give it to `crecsearch` in one of two ways. Both start the same: select the key in the
   email and copy it (Command-C). The commands below take it from the clipboard (`pbpaste`),
   so the key never shows on screen and never lands in Terminal's history.

   **A. Save it in a file (once; every new window finds it by itself).**

   ```
   mkdir -p ~/.config/crecsearch
   (umask 077; pbpaste | tr -d '[:space:]' > ~/.config/crecsearch/govinfo_key)
   ```

   The file `~/.config/crecsearch/govinfo_key` is readable only by you. To check it's there
   without showing the key: `wc -c ~/.config/crecsearch/govinfo_key` (about 40 characters).

   **B. Only for this Terminal window** (lasts until you close it):

   ```
   export GOVINFO_API_KEY="$(pbpaste | tr -d '[:space:]')"
   ```

   If both are set, `GOVINFO_API_KEY` wins over the file.

Never put the key in the project folder or on the website's Settings page, and never send it
to anyone. (The server keeps its own copy as `GOVINFO_API_KEY` in `/opt/templatemerge/.env`;
`setup.sh` asks for it.)

## 3. Build the index

```
crecsearch index
```

It lists every issue, downloads each one, splits it into debates and passages and turns them
into the numbers the search uses. It prints a progress line as it goes. On a Mac it keeps the
Mac awake while it works. The first full build covers 1873 to today and takes many hours
(likely a day or more); you can stop and carry on any time.

Options, if you want less than everything (all optional):

* `crecsearch index --from 2000 --to 2010` only those years.
* `crecsearch index --source CREC` only one source (see *Sources* below).
* `crecsearch index --only download` or `--only embed` does just one of the two stages.
* `crecsearch index --rebuild` starts the splitting and embedding over from the saved raw
  files (needed after changing a build setting; see *Settings*).
* `crecsearch index --retry-failed` first gives the units listed as failed (`crecsearch
  status`) a fresh set of attempts: those whose raw files were kept are parsed again from them
  with no download (after an update that fixes how a page is read, say), the rest downloaded
  again. It then runs as usual; a pause keeps the fresh attempts for the next run. It takes
  `--source`, `--from` and `--to` to retry only those.

The embedding is the slow stage on a Mac (about 10 passages a second). Once the downloads
are done it can be moved to a rented Google GPU instead: see *9. Embedding on Colab (A100)*.

### Pause and resume

* `crecsearch pause` (in another Terminal window) asks the run to stop after its current
  batch. Nothing is lost; it prints "Paused".
* To resume, run the same `crecsearch index` command again. It picks up where it stopped.
* Closing the lid, quitting Terminal or a power cut is also safe: run the command again.

### Check progress

`crecsearch status` shows whether it's running, how many issues are done per source, how
many passages are saved, the speed, an estimate of the finish, and the most recent failures.

## Search from Terminal

```
crecsearch search "the tariff on imported wool"
```

prints the best debates, each with its date, chamber, heading, citation, the best passage and
a link to the page's PDF. It only reads the index, so it works while a build is running. Options:
`-n 25` (debates shown, default 10), `--from 1890 --to 1900`, `--chamber senate` (or house;
repeat for both), `--passages 3` (up to 3 passages per debate), `--width 600` (excerpt
length), `--meaning 40` (lean more on exact words; 100 is meaning only, 0 keywords only),
`--neighbors 3` (also score every 3 passages in a row as one, to find a stretch that stays on your
topic; `--neighbors-weight 50` is how much that counts).

Words in double quotes are required: only passages that have them, in that order, are listed
(endings aside, so "tariff" also finds "tariffs"). Terminal takes the outer quotes for itself, so
put single quotes around the whole search:
`crecsearch search '"interstate commerce" railroad rates'`.

In Terminal, Command-click a citation or a PDF link to open the page's PDF. The first search after opening Terminal loads the model and is slower.

With the Statutes at Large in the index, a search prints two lists, "Congressional Record:" and
"Statutes at Large:", each ranked on its own (`--source statutes` or `--source CRECB-scanned`
shows one). Private laws are left out unless you add `--private`. `--chamber` also takes the
statute kinds `public-law`, `private-law`, `resolution`, `proclamation`, `treaty`, `other`.

### Many searches with the model kept loaded

`crecsearch search` with no query loads the model once and then waits at a `search>` prompt:
each line you type is one search, answered without loading the model again.

```
crecsearch search --from 1890 --to 1940
search> the tariff on imported wool
search> "interstate commerce" railroad rates -n 25
search> child labor --chamber senate --from 1916
search> quit
```

A line takes the same options as `crecsearch search`. Options on a line apply to that search
only; options given when you start the session (`--from 1890 --to 1940` above) hold for every
line that doesn't give its own. Double quotes work as they are here: every passage listed for the
second search above has "interstate commerce" in it. The up and down arrows step through earlier searches. `help`
lists the options, Ctrl-C stops a search that is taking too long, and `quit` or Ctrl-D ends the
session. Each search reads the index afresh, so units a running build adds show up as you go.

To run a list of searches in one go, put one per line in a file and feed it in:
`crecsearch search < queries.txt > results.txt`.

## Search website on the Mac

```
.venv/bin/python -m webapp.local
```

starts the search page on this Mac and opens it in your browser at
`http://127.0.0.1:8766/record`. Leave the Terminal window open while you use it; Ctrl-C stops it.
There is no sign-in, because the site answers only this Mac's own browser: another computer on
the network gets "This site only answers on this computer." The search model is loaded once and
stays loaded until you stop the site.

Options: `--index DIR` (the index folder, default `~/CRECSearch`), `--data DIR` (the site's own
folder, default the index folder's name with `-site` added, so `~/CRECSearch-site`), `--port N`
(default 8766; use another if it says the port is in use) and `--no-browser`.

What is kept where:

- Corrections are kept in `corrections.db` in the site's own folder, with the original text. After
  an index rebuild the site puts them back by itself. Back that file up. The Corrections page
  lists them and can undo them.
- Your projects, with the passages saved to them and your notes, are kept in `projects.db` in the
  site's own folder. Each saved passage is a copy, so an index rebuild can't lose it. Back that
  file up too.
- The index folder is only read, with one exception: a correction of misread text ("Correct the
  text", beside the scanned page) is written into its passage. The site writes nothing else there, and it refuses to start if its own
  folder is inside the index folder.
- `~/CRECSearch-site` holds the site's settings and your past searches (`site.db`) and the page
  images it has shown (`page-cache`, kept under the size set on the Settings page). Deleting
  the folder resets all three, and deletes your corrections and projects with them; the index is
  untouched.
- Every default on the search page (years, sources, results at a time, how many results are kept
  for one search, the balance of exact words and meaning, and the rest) is on the page's Settings.
- "Neighboring passages also scored together" (off at 1) finds stretches that stay on your topic.
  At 3, every 3 passages in a row in a debate are also scored as one. Try it beside today's search
  on the Compare settings page before turning it on for every search.

What leaves the Mac: nothing you type. The words you search for and the passages found stay on
this Mac. The only outside requests are for page images when you click "See it on the page": the
page's public PDF from `www.govinfo.gov`, or its scan from `archive.org`, with no key and no
search words.

## Look at how a unit was read (PDF, OCR text, passages)

`crecsearch inspect` opens a page in your browser that shows, one PDF page at a time, the scan,
the OCR text as it was kept, and the paragraphs and passages made from it:

```
pip install -e "./crecsearch[viewer]"        # once: draws the PDF pages
crecsearch inspect                           # pick a unit from the tree
crecsearch inspect GPO-CRECB-1935-pt4-v79-6-2-d3-p1   # or open one: passage id, unit id,
crecsearch inspect "79 Cong. Rec. 3980"               # citation or date (1935-03-19)
```

- The tree on the left follows the index: source, year, volume and part, sitting day, chamber.
  Counts show units and how many were refused or failed; "Random refused" opens one of those.
- The OCR column marks every line: cut (before the unit's opening, or the next unit's text),
  dropped (running head, page number, signature mark, debris) or kept; line-end hyphens joined
  (green) or kept (red); words that look garbled (wavy red). A word list makes that check
  sharper; macOS has one at /usr/share/dict/words, used by default (`--words FILE` for another).
- The passages column shows every passage with words on the page (the part on that page), as
  the index holds them, the part repeated from the passage before (overlap) shaded. Each
  passage's words are matched to the OCR lines: kept lines carry a coloured bar and the
  passage's number where it starts; hovering a passage highlights its lines.
- The Globe is shown leaf by leaf, with each leaf's printed page, session and date, its running
  head, and leaves left out (no agreed page number or session) greyed. Its scans come from
  Internet Archive. Items are listed by their issue date, with the sittings they report beside it. A refused unit shows a draft of what the current code would
  cut. If the code has changed since the unit was indexed, a banner says how.
- The page strip colours each PDF page by its share of garbled words; red pages look like two
  columns read across (the to-do list's joined-columns check).
- Keys: left/right arrows change page, `c` shows or hides cut lines, `w` garbled-word marks,
  `p` passages or paragraphs, `z` a larger scan.

It only reads the index (a running build is not disturbed). The one thing it writes is the PDF
cache, `viewer-cache` in the index folder (2000 MB at most; `--cache-mb`). PDFs come from
govinfo's public links (Globe leaves from archive.org), so no key is used. Ctrl+C stops it.

## 4. Sources

* `crecsearch sources` lists the sources and the years each covers.
* `crecsearch sources add NAME --from 1990 --to 2000` turns a source on for those years
  (leave `--to` off for "to today"). Then run `crecsearch index` to fetch them.
* `statutes` is the Statutes at Large, 1789 on, from GovInfo's XML volumes (no key needed for
  the text; about 116,000 statutes, 567,000 passages). It is off until you add it:
  `crecsearch sources add statutes`. Its settings: `statute_group_words` (a statute longer than
  this, default 20000 words, is ranked by its titles), `statute_footnotes` (1 indexes the editors'
  footnotes of volumes 1-17), `statute_skip_parts` (volume parts left out, default the 1926 U.S.
  Code and the tables).
* `globe` is the Congressional Globe, 1833-1873, from Internet Archive's public-domain
  microfilm scans (about 2,500 items, 115,000 pages; no key needed). Each page's columns are put
  back in reading order from the OCR's word positions, and pages whose printed page number or
  session can't be told are left out (listed in index-warnings.log). Citations read
  `Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)` (`Cong. Globe App.` for the Appendix) and
  link to the page on archive.org. It is off until you add it: `crecsearch sources add globe`.
* `crecsearch sources remove NAME` deletes that source's passages from the index after asking
  you to confirm (`--yes` skips the question). `--from` and `--to` remove only some years.

## 5. Settings

`crecsearch config` lists the index settings; `crecsearch config set NAME VALUE` changes one,
for example `crecsearch config set batch_seconds 30`. If the change affects how the index is
built it says so; then run `crecsearch index --rebuild` to apply it. The website's Settings
page shows these settings but can't change them.

## 6. Copy the index to the server

One-time server preparation is in `docs/web-setup.md` ("Record search on the server"). When
that's done and the index has been built:

```
crecsearch sync ubuntu@203.0.113.10:/opt/templatemerge/data/record
```

`ubuntu@203.0.113.10` is the same server login and address as in `docs/web-setup.md`: use
yours. The one-time `sudoers` line from `docs/web-setup.md` names that same login (`ubuntu`
there); if you log in as someone else, both must say your login. It copies the index (not the big raw files) with
`rsync`, then tells the server to switch to the new copy in one step, so people searching
never see a half-copied index. First it checks the server has room for the copy: vector
files that haven't changed are hard-linked from the server's current index rather than
copied, the database file is always copied whole, and the old index is deleted right after
the switch. If the server is short of space it stops before copying anything and says how
much it needs (see "Disk" in `docs/web-setup.md`). It needs a full `rsync` (3.x, e.g.
`brew install rsync`): the space estimate reads rsync's `--stats`, and without it every
file is counted as copied. If the connection drops, run the same command again: it
carries on with the same copy. When it prints "Synced; the server is using the new index."
the Record search page works. You can sync again whenever you rebuild or add sources; after
that the server updates itself nightly.

You can't sync while an index run is going: pause it first.

## 7. When something goes wrong

* **"Set GOVINFO_API_KEY to your api.data.gov key."** The key isn't saved or exported: redo
  step 2.
* **"Another crecsearch process is writing this index"** (`IndexBusy`). Another `crecsearch`
  window is still using the index. Run `crecsearch status`; if it says running, wait or run
  `crecsearch pause`. If you're sure nothing is running (for example after a crash), close
  other Terminal windows and try again; if it persists, restart the Mac.
* **"An index run is in progress"** when syncing: `crecsearch pause`, wait for "Paused", then
  sync.
* **"The vector shard SOURCE/YEAR is damaged ..."** One year's saved numbers are broken
  (usually a disk problem or a file moved by hand). The message names the two files to
  delete; delete them, then run `crecsearch index --rebuild`. It rebuilds from the kept raw
  files, so it doesn't download everything again.
* **A run ends with "Finished, but not everything was indexed"** and a list of reasons
  (govinfo was busy or a file was missing). Run `crecsearch index` again to retry only those.
* **"The server has ... free ..., but this sync needs about ..."**: nothing was copied.
  Make room on the server (`docker image prune -a` removes unused images), then sync again.
* **"rsync failed" or "swapping it in failed"** when syncing: the message says which step.
  Check you can connect with `ssh ubuntu@203.0.113.10`, then run the same sync command again.
  "Swapping it in failed" means the copy is already on the server; the retry copies only
  what changed since and repeats the switch. A "sudo: a password is required" message means
  the one-time `sudoers` line from `docs/web-setup.md` is missing, or names another login
  than the one in your sync command.
* **"The nightly Record update is running on the server"** when syncing: the server is
  updating its index right now (it runs once a night and can take a while). Run the same
  sync command again later; check with `ssh ubuntu@203.0.113.10 systemctl is-active
  crecsearch-update.service` (it says `inactive` when done).
* **"Search model not installed"** on the website or in the nightly update's log: see
  *Search model* below.
* **The website says "The Record index isn't on this server yet."** Run `crecsearch sync`.
* **"This index was packed to be worked on elsewhere"**: the index was packed for Colab
  (section 9) and is locked until the Colab copy comes back with
  `crecsearch/scripts/unpack_from_colab.sh`. If you gave up on the Colab copy, delete the `MOVED` file
  in `~/CRECSearch` to work on the Mac's copy again.

## 8. Search model (on the server)

The server's website image carries the embedding model, downloaded once when the image is
built (`setup.sh`/`update.sh`); nothing downloads it later. It must be the same model the
index was built with: the `MODEL_ID` line in the `Dockerfile` must equal `DEFAULTS["model"]` in
`crecsearch/src/crecsearch/config.py` (and the index's `model` setting, `crecsearch config` on the Mac).

The model is Google's **EmbeddingGemma 2** (`google/embeddinggemma-2`, model card:
<https://ai.google.dev/gemma/docs/embeddinggemma/model_card_2>), loaded text-only (its 270M
text encoder; the image and audio encoders are left out) with its `SearchQuery` prompt for
searches and `Document` prompt for the Record's passages. Its license is Apache 2.0, and
Google's Gemma prohibited-use policy applies to how it is used.

**Pinning the version.** By default the index uses the model's latest files. To pin them
(recommended before a long index run, so the server's searches match the Mac's index), take
the commit hash from the model's "Files and versions" page on Hugging Face and, on the Mac,
`crecsearch config set model_revision HASH` before indexing; then set the same hash in the
`Dockerfile`'s `ARG MODEL_REVISION=` line (an empty line means the latest). Changing it later
means `crecsearch index --rebuild`. The `sentence-transformers` and `transformers` versions
are pinned in `deploy/requirements-search.txt` and `pyproject.toml` (keep them equal).

If the download fails, the website is still built and runs; the build prints one line
starting `WARNING: the Record search model MODEL_ID=...` and the Record search page (and the
nightly update's log) says **"Search model not installed"**. Usual causes and fixes:

* **The model is gated on Hugging Face** (only if its page asks you to accept its licence
  before downloading; otherwise no token is needed). Accept it with
  your Hugging Face account, create a *read* token at <https://huggingface.co/settings/tokens>,
  and add one line to `/opt/templatemerge/.env` on the server
  (`sudo nano /opt/templatemerge/.env`):

  ```
  HF_TOKEN=hf_...
  ```

  Then run `sudo bash /opt/templatemerge/src/deploy/update.sh`. The token is optional, read
  only by `setup.sh`/`update.sh`, and handed to the build as a BuildKit secret: it is never a
  build argument, never stored in the image, and never printed.
* **A wrong `MODEL_ID` or `MODEL_REVISION`.** Fix it in `crecsearch/src/crecsearch/config.py` (or the
  index's `model_revision`) and the `Dockerfile`, then `update.sh`.
* **No network during the build.** Run `update.sh` again later.

## 9. Embedding on Colab (A100)

**When.** After the downloads have finished (`crecsearch status` shows `listed 0` on every
line) and many passages are still waiting to be embedded (`downloaded` counts). The scanned
1873-1940 volumes are about 3.3 million passages: roughly four days at the Mac's ~10
passages/s, a few hours on a Colab A100. Colab only embeds; it never downloads (and needs no
govinfo key).

**One copy at a time.** From packing until the copy comes back, only the Colab copy may be
worked on. Packing marks the Mac's index as moved (a `MOVED` file): `crecsearch index`,
`update`, `sync` and `sources remove` refuse to change it, and `crecsearch status` shows a
`Moved:` line. Unpacking moves that copy aside as a backup.

**Steps.**

1. On the Mac: `crecsearch pause`, wait for "Paused", then

   ```
   crecsearch/scripts/pack_for_colab.sh "$HOME/Library/CloudStorage/GoogleDrive-<you>/My Drive/CRECSearch-colab"
   ```

   (any folder works, e.g. `~/Desktop/CRECSearch-colab`, then upload its four files to one
   Drive folder in the browser). It refuses while a run is going, warns and needs `--force` if
   downloads aren't finished, and writes `crecsearch-code.tar.gz` (the committed code: the
   repository is private, so Colab gets it from Drive, not GitHub), `CRECSearch.tar` (the
   whole index folder; never the govinfo key, which lives in `~/.config`), `SHA256SUMS` and
   `mac-settings.txt`. Wait until Drive has uploaded them.
2. In Colab: *File > Upload notebook* and pick `crecsearch/notebooks/crecsearch_colab_embed.ipynb`;
   *Runtime > Change runtime type > A100 GPU*; put the Drive folder in `DRIVE_FOLDER` in the
   first cell; run the cells in order. They check the GPU, check and unpack the files to the
   machine's own disk, install the pinned software (keeping Colab's PyTorch), set
   `embed_batch` for the GPU (128 A100, 64 L4, 32 T4; no rebuild needed), check that the GPU
   gives the same numbers as the Mac on ~200 passages the Mac already embedded (lowest cosine
   at least 0.99), time a 10-minute chunk and estimate the finish and cost, then embed in
   30-minute chunks, saving a copy to Drive after each. If Colab disconnects, run all cells
   again: it resumes from the newest copy on Drive. The last cell checks the index opens and
   searches, and writes `CRECSearch-final.tar` and its `.sha256` to Drive.
3. On the Mac, once Drive has the final files:

   ```
   crecsearch/scripts/unpack_from_colab.sh "$HOME/Library/CloudStorage/GoogleDrive-<you>/My Drive/CRECSearch-colab"
   ```

   It checks the SHA-256, moves `~/CRECSearch` aside to `~/CRECSearch.before-colab-<date>`
   (never deletes it), unpacks the Colab copy, puts the Mac's `embed_batch` and
   `embed_clear_every` back and shows `crecsearch status`. When search works, delete the
   backup and the Drive files.

**Costs.** An A100 uses about 5.4 Colab compute units an hour (about $0.54 an hour at $0.10 a unit;
set your own rate in the notebook's first cell). The notebook's timing step prints the
estimate for your run; checkpoints add a few minutes per chunk. Drive needs room for about
more than twice the index (the packed copy, two checkpoints without the raw files, and the final copy);
the 15 GB free Drive may not be enough.

### The Globe PDFs read by OCR: imported and embedded on Colab from Drive

`globe-paddle` is the Congressional Globe read again from Congress.gov's PDFs (`ocr_pdfs.py`). The
PDFs and the pages stay on Drive. In a Colab terminal, with Drive connected, run the command at the
top of `crecsearch/scripts/colab_globe_index.sh`: on a CPU runtime it imports the pages, and run again on an
L4 it embeds them (on an L4 alone it does both). It works inside tmux and carries on from the last
copy in `globe-index` on Drive. Then, on the Mac:

    crecsearch/scripts/unpack_from_colab.sh --home ~/CRECSearch-globe-ocr "<Drive>/globe-index"
    .venv/bin/python -m crecsearch search "tariff on wool" --home ~/CRECSearch-globe-ocr

This leaves the main index alone. To search both together, with nothing running on either:

    .venv/bin/python crecsearch/scripts/add_source_index.py ~/CRECSearch-globe-ocr ~/CRECSearch globe-paddle

PDFs found later go through `crecsearch/notebooks/globe_ocr_index_colab.ipynb`: put them in
`globe-added/pdfs` on Drive and run its three cells on an L4. It reads the pages, imports and
embeds them in one go. Then unpack `globe-added/index` to a folder of its own and add it the same
way; `add_source_index.py` leaves what is already there alone.

For some sessions Congress.gov has only the debates or only the Appendix. `globe_from_scans.py`
makes PDFs of the other half from the Internet Archive's scans (`congress-30-session-1-debates.pdf`,
with a `.sources.json` that names each page's scan); both files go in `globe-added/pdfs`.

Every page is kept. Roman-numbered pages (indexes, appropriations lists) have the chamber `index`
and pages with no readable number `unnumbered`; `search --no-index-pages` leaves both out.
`globe` (Internet Archive's scans) holds the same debates, so searching both sources shows many twice:
name one with `--source`.

A Globe passage is filed, and found by `--from`/`--to`, under the year of its own debate. An index
built before 2026-12-30 has them under the year the session began; this moves them, without
embedding anything (`--dry-run` only counts):

    .venv/bin/python crecsearch/scripts/refile_years.py ~/CRECSearch --dry-run

To keep the older text only where the newer has gaps, take out what is covered, page by page
(back up `~/CRECSearch` first; `--dry-run` only prints the table):

    .venv/bin/python crecsearch/scripts/drop_covered.py ~/CRECSearch globe globe-paddle --dry-run
