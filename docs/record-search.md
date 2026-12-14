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
2. Save it where `crecsearch` finds it by itself:

   ```
   mkdir -p ~/.config/crecsearch
   echo 'PASTE-YOUR-KEY-HERE' > ~/.config/crecsearch/govinfo_key
   chmod 600 ~/.config/crecsearch/govinfo_key
   ```

   (Instead, you can type `export GOVINFO_API_KEY=PASTE-YOUR-KEY-HERE` in the window before
   a command; the variable `GOVINFO_API_KEY` wins over the file. It lasts until you close the
   window.)

Never put the key in the project folder or send it to anyone.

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
crecsearch sync carter@203.0.113.10:/opt/templatemerge/data/record
```

Use your own server login and address. It copies the index (not the big raw files) with
`rsync`, then tells the server to switch to the new copy in one step, so people searching
never see a half-copied index. If the connection drops, run the same command again: it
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
* **"rsync failed" or "swapping it in failed"** when syncing: the message says which step.
  Check you can connect with `ssh carter@203.0.113.10`, then run the same sync command again.
  "Swapping it in failed" means the copy is already on the server; the retry only repeats the
  switch. A "sudo: a password is required" message means the one-time `sudoers` line from
  `docs/web-setup.md` is missing.
* **The website says "The Record index isn't on this server yet."** Run `crecsearch sync`.
