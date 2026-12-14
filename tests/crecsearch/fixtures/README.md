# govinfo fixtures

Real samples recorded from api.govinfo.gov by `scripts/record_crec_fixtures.py`
(run on the Mac, Task 2 step 4). Not recorded yet: the folders below appear once
the script has been run, and `test_fixtures_present.py` starts running then.

One folder per era, each holding:

| File | What it is |
|---|---|
| `package-summary.json` | govinfo package summary of the sampled package |
| `granules.json` | first page (up to 1,000) of the package's granule listing |
| `<granule>.summary.json` | granule summary (title, pages, members, `download` links) |
| `<granule>.htm` | the granule body, from the HTML link (else the text link) |
| `manifest.json` | package, recording date, granules recorded, which link key was used |

| Era | Collection | Sample month | Granule chosen | Recorded |
|---|---|---|---|---|
| `CRECB-1873` | CRECB (scanned) | 1873-03 | a Senate section | TBD |
| `CRECB-1935` | CRECB (scanned) | 1935-03 | a House section | TBD |
| `CRECB-2005` | CRECB (born digital) | 2005-03 | one article | TBD |
| `CREC-2025` | CREC (daily) | 2025-09 | a Senate article with `members`; a `pt2` granule if one exists in the first 30 days (then also `package-summary.pt2.json`) | TBD |

Run from the repo root, no install needed (the scripts add the repo root to `sys.path`):

    GOVINFO_API_KEY=... python scripts/record_crec_fixtures.py
    GOVINFO_API_KEY=... python scripts/crec_census.py

The recorder keeps the largest body among the first 10 granules of the wanted class and
exits non-zero (3) if any era recorded no granule; the census exits non-zero (2) if a decade
was interrupted (its TOTAL line then says PARTIAL).

Old bound volumes (package ids `GPO-CRECB-<year>-pt<N>-v<vol>`) label every granule `CONTENT`, so the
recorder picks Senate/House/Extensions granules by title prefix; CREC-2025 tries up to 10 packages of
the month. If a granule summary has no html/text link the recorder prints the `download` keys, saves
the granule summaries and (last resort) the package-level body as `<package>.package.*`.

The API key is never written to these files. `scripts/crec_census.py` estimates
corpus size and is not a fixture source.
