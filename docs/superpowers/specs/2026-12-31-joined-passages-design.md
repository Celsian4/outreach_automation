# Passages in a row as one text: design

2026-12-31 · Carter asked for it with a screenshot of one result that showed three passages, each
with its own excerpt and citation, the same sentence in two of them. The design below was sent to
Carter the same day and built on a branch; it is **not yet confirmed by Carter**.

## What this is and why

Carter: "integrate each passage seamlessly, so it shows as a singular piece of text (with respect
to the paragraph divisions that exist already in the congressional record)", and "treat the joined
thing like a singular package with a singular citation".

The index cuts a debate into passages of about 300 words, and each passage repeats the last
paragraph of the one before, so that a thought cut in two is found from either side. That repeat
is right for searching and wrong for reading: a result that shows three passages in a row shows
the repeated paragraphs twice and three citations for what is one stretch of the Record.

**Goals:** a result's passages that follow each other read as one text, the repeated paragraph
once, paragraphs as the Record has them; one citation over all its pages; one row of buttons;
See it on the page, Correct the text, Copy citation, Copy all citations, Export to Excel and Save
to project all treat it as one thing; a setting turns it off.

**Not in this build:** the Whole debate page (it still lists passages one by one); the terminal's
`crecsearch search`; scoring (that is `search_run_length`, a separate setting); recording in the
index whether a passage starts a paragraph.

**It has failed if** text is lost or shown twice in a joined text, a citation names pages the text
is not on, or a correction of a joined text damages a passage.

## Approaches

| | What | Trade-off |
| --- | --- | --- |
| **A. Join when shown (picked)** | The index is untouched. The site joins the passages a result shows, from their stored texts | Whether two passages that only touch are one paragraph has to be worked out (below) |
| B. Record it in the index | Store, for each passage, whether it starts a paragraph and how much it repeats | Exact, but every source has to be imported again, or the index rebuilt from the kept raw files |
| C. Trim on screen only | Keep three excerpts, cut the repeated words from the later ones | Still three pieces and three citations: not what was asked |

A is what the index can give today. B is the way to make the last few paragraph breaks exact; it
can be done later without changing what A shows.

## What the user sees

- A result that showed passages 41, 42 and 43 of a debate shows one text and
  `Cong. Globe, 34th Cong., 1st Sess. 734-735 (1856)`, with one Copy citation, See it on the page,
  Save to project and Open the PDF. Passages with others between them stay separate pieces.
- Paragraphs are separated by a blank line (the results, the page pane, the Whole debate page and
  projects showed them run together before).
- **See it on the page** highlights the whole joined text on the first passage's page, and says
  when it continues on the next. **Correct the text** opens the joined text; Save puts each change
  into the passages that hold the changed words, as one correction that is undone as one.
- Settings: "show passages that follow each other as one text with one citation" (on), and what
  to show of one: everything from the first passage's excerpt to the last one's (standard), or
  only an excerpt of each passage, the cut places marked "…".

## Rules

1. **Which passages go together** (`crecsearch.joined.runs`): those a result shows (its best 1 to
   3, the setting `search_passages`) whose numbers in the debate follow each other, as long as one
   citation can cover them. Pieces are listed in the order of their best passage.
2. **How two neighbours meet** (`meet`). Either the second opens with the end of the first (the
   repeated paragraph), or they only touch. Three words or more that end the first and open the
   second are the repeat when neither passage says them anywhere else. Everything else is worked
   out by cutting each reading again with the index's own rules (`passages._cut`, the loop of
   `make_passages`) and seeing which gives the two passages back: a word or two in common, words
   a list or a table says over and over, and passages that only touch, where the index does not
   keep whether the second starts a new paragraph or goes on in the first one's last (a paragraph
   longer than a passage, cut at a sentence end). When both of those readings give the passages
   back, nothing in the index tells them apart, and it is read as the same paragraph. When no
   reading gives them back, what the two have in common is taken for the repeat, so nothing is
   shown twice.
3. **The citation** (`citations.span`) is made from the two stored citations alone: they must
   read the same but for their pages, and the pages become first-to-last. A statute keeps its
   first page (`18 Stat. 470, 470-471`). When no one citation covers both (another section of a
   statute, an appendix, another session), the passages are not joined.
4. **Excerpts.** Each passage has its excerpt as before, but taken from the part that is its own,
   after the paragraph it repeats. "Between" shows from the first one's start to the last one's
   end; "matches" shows them alone, merged where they meet.
5. **Corrections stay per passage.** The joined text is split back at the places its passages
   start and end, each place carried through the edit (`edits.moved`); a change in a repeated
   paragraph goes to both passages; what is typed where two passages only touch goes to the first.
   The passages outside the text get the same fix when they repeat a changed paragraph, as before.
6. **How passages meet is worked out from the texts as first read**, kept by the corrections
   record, so a correction that changes how many words a passage has cannot move a paragraph break.
7. **When the two copies of a repeated paragraph no longer say the same** (one was corrected
   alone, which the Corrections rulings allow), the first passage's copy is the one shown. The
   second passage's copy is left out only as far as it is still that paragraph, and only if the
   first passage still says much the same: nothing typed is left out of the joined text unless
   the same words are shown from the other copy. Where a correction of the second passage runs
   on from the repeated paragraph into its own text, the whole correction is shown.

## What was measured

On the test fixtures, where the real paragraphs are known (1,900 places where two passages meet):
scanned Record 1,205 of 1,238 right (97.3%), Globe 45 of 45, modern Record 464 of 466, Statutes 150
of 151. Every repeated paragraph was found exactly, and all 180 debates join back into their own
words, none lost and none twice. 35 of the 36 misses are new paragraphs read as the same paragraph,
at places where both readings cut the same; one is a place read as a new paragraph that was not
(`Meeting.sure` says how a place was decided, it is not a promise). On made-up debates with odd
paragraphs (9,000, a quarter of them full of repeated words) no word was lost or shown twice. In
Carter's index (a sample of 120 debates a source, 2026-12-31, with the first version of these
rules) two passages in a row repeat a paragraph in 52% to 88% of places, are decided by cutting
again in 7% to 23%, and cannot be told apart in 5% to 25%, most often in the old Globe scans.

## Known limits

- A paragraph break at a place where two passages only touch is a reading, not a record; about
  one in five of the undecidable ones is wrong (a break shown as a space).
- A change typed exactly at such a place (a blank line added or taken out) cannot be saved, and
  the page says so.
- A result shows at most three passages, so a joined text is at most three passages long.
- A repeated paragraph corrected in the second passage alone shows the first passage's wording
  in the joined text until it is corrected there too.
- A stretch typed anew across the place two passages meet, with no word of the old text left to
  go by, goes whole to both passages.
