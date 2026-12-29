# govinfo fixtures

Real samples recorded from api.govinfo.gov by `crecsearch/scripts/record_crec_fixtures.py`
(run on the Mac, Task 2 step 4). Not recorded yet: the folders below appear once
the script has been run, and `test_fixtures_present.py` starts running then.

One folder per era, each holding:

| File | What it is |
|---|---|
| `package-summary.json` | govinfo package summary of the sampled package |
| `granules.json` | first page (up to 1,000) of the package's granule listing |
| `<granule>.summary.json` | granule summary (title, pages, members, `download` links) |
| `<granule>.htm` | the granule body, from the HTML link (else the text link, else an `.htm`/`.txt` member of the granule zip) |
| `<granule>.pdf.txt` | eras with no htm/txt on govinfo (bound volumes 1873-1999): the PDF's text layer extracted with pypdf (`crecsearch/pdftext.py`), UTF-8, pages separated by a form feed (`\f`) |
| `<granule>.pdf` | the raw PDF, kept only when under 2 MB |
| `manifest.json` | package, recording date, granules recorded, and per granule: `link_keys` (download key used: `htmLink`, `txtLink`, `zipLink`, `pdfLink`), `extractors` (`direct`, `zip:<member>`, `pypdf`, `zip:<member>+pypdf`), `pdf_pages` (page count) and `pdf_saved` |

| Era | Collection | Sample month | Granule chosen | Recorded |
|---|---|---|---|---|
| `CRECB-1873` | CRECB (scanned) | 1873-03 | a Senate section | TBD |
| `CRECB-1935` | CRECB (scanned) | 1935-03 | a House section | TBD |
| `CRECB-2005` | CRECB (born digital) | 2005-03 | one article | TBD |
| `CREC-2025` | CREC (daily) | 2025-09 | a Senate article with `members`; a `pt2` granule if one exists in the first 30 days (then also `package-summary.pt2.json`) | TBD |

Run from the repo root, no install needed (the scripts add the repo root to `sys.path`):

    cd crecsearch
    GOVINFO_API_KEY=... python scripts/record_crec_fixtures.py
    GOVINFO_API_KEY=... python scripts/crec_census.py [--pdf-per-decade 3]

The recorder keeps the largest body among the first 10 granules of the wanted class and
exits non-zero (3) if any era recorded no granule; the census exits non-zero (2) if a decade
was interrupted (its TOTAL line then says PARTIAL).

Old bound volumes (package ids `GPO-CRECB-<year>-pt<N>-v<vol>`) label every granule `CONTENT`, so the
recorder picks Senate/House/Extensions granules by title prefix; CREC-2025 tries up to 10 packages of
the month. If a granule summary has no html/text link the recorder prints the `download` keys, saves
the granule summaries and (last resort) the package-level body as `<package>.package.*`.

Bound-volume granules and packages for 1873-1999 offer only `modsLink`, `pdfLink`, `premisLink` and
`zipLink` (seen on the Mac, fix round 3), so for those eras the recorder inspects the first candidate's
zip (`--no-zip` skips this): an `.htm`/`.txt` member is used if present; otherwise later candidates skip
the zip and the text comes from the PDF (the zip's PDF if it has one, else `pdfLink`). Its text layer
is OCR from the scans, so expect OCR errors. The census likewise measures `--pdf-per-decade` (default 3)
PDFs per decade for such granules and marks those rows `pdf-estimated`.

The API key is never written to these files. `scripts/crec_census.py` estimates
corpus size and is not a fixture source.

`CRECB-1933-1940-refused/refused42.tar.gz`: the 42 bound-Record sections of 1933-1940 that the
first Mac build (2026-12-17) refused for their page numbers, as the indexer saved them
(`CRECB-scanned/<package>/<granule>.htm.gz`, gzipped page text, pages split by `\f`) plus
`refused.tsv` (unit, source, package, refusal reason, attempts). Used by
`tests/test_refused_1933_1940.py`.
