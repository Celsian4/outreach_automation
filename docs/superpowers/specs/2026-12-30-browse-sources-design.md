# Browsing the sources without a search: design

2026-12-30 · Carter: "I want to be able to poke through all of the sources on their own, without the search. This
should be a separate tab in the website." Built from that; the choices below are the builder's, for Carter to correct.

## What the user sees

Two tabs in the top bar, **Search** and **Browse sources**. Browsing narrows down one page at a time, each with its
own address, so the browser's Back button and bookmarks work:

1. **Sources.** Each indexed source: what it is, where its text comes from, its years and size.
2. **Years.** Every year of the source by decade. A year inside its span with nothing indexed is shown greyed.
3. **A year.** For debates, a calendar: the days with something printed are links. For the Statutes, the
   laws in printed order, a hundred at a time, narrowed by kind. The Globe's index and unnumbered pages, whose date
   says little, have a link of their own.
4. **A day.** Its debates in printed order, under Senate, House and so on: heading, citation, how the text begins. One whose
   chamber the scan didn't give stays where it was printed and says so.
5. **A debate or law.** The page the search already had, now with the trail back to its day and links to what was
   printed before and after it.

## Approaches

| | What | Trade-off |
| --- | --- | --- |
| **A. Pages by source, year, day (picked)** | Follows how the volumes are organised | Four clicks to a debate |
| B. The search form with an empty question | Little new code | Millions of rows with no order to them |
| C. The checking tool's tree (`crecsearch inspect`) | Exists | Made for checking OCR: file names, failures, stages |

## Rules

- Nothing is hidden: private laws and index pages can be browsed whatever the search settings say.
- A year here is the year the search files a passage under (`crecsearch.model.filed_year`).
- The index is only read. The search model isn't needed, so browsing works while it loads.
- No new setting: nothing here has a default worth changing beyond the hundred laws on a page (`LAWS_PER_PAGE`).

## Not in this build

Looking up a citation or a page number directly; browsing by volume or by speaker; the page picture on the day list.
