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
(type `cd ` and drag the folder into the window, then press Return):

```
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[search]"
```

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

### Pause and resume

* `crecsearch pause` (in another Terminal window) asks the run to stop after its current
  batch. Nothing is lost; it prints "Paused".
* To resume, run the same `crecsearch index` command again. It picks up where it stopped.
* Closing the lid, quitting Terminal or a power cut is also safe: run the command again.

### Check progress

`crecsearch status` shows whether it's running, how many issues are done per source, how
many passages are saved, the speed, an estimate of the finish, and the most recent failures.

## 4. Sources

* `crecsearch sources` lists the sources and the years each covers.
* `crecsearch sources add NAME --from 1990 --to 2000` turns a source on for those years
  (leave `--to` off for "to today"). Then run `crecsearch index` to fetch them.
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

## 8. Search model (on the server)

The server's website image carries the embedding model, downloaded once when the image is
built (`setup.sh`/`update.sh`); nothing downloads it later. It must be the same model the
index was built with: the `MODEL_ID` line in the `Dockerfile` must equal `DEFAULTS["model"]` in
`crecsearch/config.py` (and the index's `model` setting, `crecsearch config` on the Mac).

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
* **A wrong `MODEL_ID` or `MODEL_REVISION`.** Fix it in `crecsearch/config.py` (or the
  index's `model_revision`) and the `Dockerfile`, then `update.sh`.
* **No network during the build.** Run `update.sh` again later.
