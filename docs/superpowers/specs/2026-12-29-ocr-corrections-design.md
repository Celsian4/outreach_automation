# Correcting misread text: design

2026-12-29 · Carter approved the proposal the same day ("build it with permissions and add to accounts").

## What this is and why

Carter and other approved users can fix text the OCR misread, beside the scan it came from. An
approved user's version is taken as correct at once, with no review, and the passage is indexed
again so both exact-word and meaning search find the corrected words.

**Goals:** fix a passage from the page pane; the index follows within seconds; the original is
never lost; every change is listed with who and when, and can be undone; corrections survive an
index rebuild; only accounts allowed to correct can do it.

**Not in this build:** debate headings, dates, citations; the Statutes (not read from a scan);
hosting the site for others; joining the newly OCR'd Globe to the main index.

**It has failed if** a correction is lost, a wrong passage is overwritten, someone without the
permission changes text, or the index is damaged.

## Approaches

| | What | Trade-off |
| --- | --- | --- |
| **A. Own record, then into the index (picked)** | Corrections live in their own file, and are written into the index straight away | The site now writes to the index, in one narrow place |
| B. On screen only | Show corrected text over the index's | Search never finds the corrected words |
| C. Nightly batch | Save now, index later | A day's wait |

## What the user sees

- The page pane has **Correct the text** (scanned passages, for people allowed to). The text opens
  for editing under the scan, with Save and Cancel. Paging through the scan keeps the draft.
- After saving: the passage shows "Corrected by NAME, DATE" in the pane, the results and the debate.
- **Corrections** (in the top bar) lists every change with before, after, who, when, and Undo.

## Rules

1. The corrections file (`corrections.db` in the site's data folder, never in the index folder) is
   the truth; the index is brought in line with it after a save, at start, and when the index changes.
2. A correction is written over a passage only when the index holds the text the correction was
   made from (or another state of the same passage's own history). Anything else, such as a rebuild
   that cut or read the passage differently, is left alone and listed as "Not used". A new reading
   can be corrected afresh; its corrections and the old reading's are kept, and undone, apart.
3. Neighbouring passages of a debate can share a paragraph. A fix inside the shared part is made in
   the neighbour too, as one correction, undone together. An edit that runs across the edge of the
   shared part changes only the passage being edited.
4. Two people editing the same text: the second save is refused, and their draft is kept on screen.
5. Undo works on the latest correction of a passage; an earlier one says to undo the later one first.
6. While an index run, a sync or a packed-away index holds the index, the correction is saved and
   waits; the pane shows the corrected text meanwhile.
7. Permission is `can_correct` on each account, off by default, set by
   `python -m webapp.cli set-correct NAME on|off`. The site on one's own computer has no accounts:
   its user may correct, under the name in Settings (default "Carter").
8. The scan's highlight is placed with the original text, since the PDF's own words hold the same
   misreadings.

## Limits known now

- On the server the index folder is mounted read-only for the site, so corrections there would be
  saved but wait. Hosting for others has to change that mount.
- `redate_globe.py` compares stored text with a fresh parse, so it leaves a unit holding a
  corrected passage as it is and lists it.
