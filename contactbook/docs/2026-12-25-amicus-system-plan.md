# Attorney Sheets and Generated Emails Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Keep each case's outreach list in the Contact Book, write it as an attorney sheet or an email sheet, read either one back as reviewed changes, and generate the draft emails from the book.

**Architecture:** The case's list becomes part of the database: a `Listings` row says whether an amicus is on the list, which contacts were picked and how far it has got. Every sheet the book writes is also recorded cell by cell, so a returned sheet is compared three ways: what went out, what came back, what the book says now. Emails are built by TemplateMerge's own VBA engine, loaded into `Contact Book.xlsm` unchanged except for Task 10.

**Tech Stack:** Excel VBA, late-bound ADO with the Access engine, late-bound Outlook, headless LibreOffice for tests; Python for the TemplateMerge parity cases.

**Spec:** `contactbook/docs/2026-12-25-amicus-system-design.md` (and the core design, `2026-12-23-contactbook-design.md`, for everything it doesn't change)

**Execution:** task by task in one session, then one independent review of the whole branch, as for the core.

**Gates:** Task 1 starts only after `ContactBookSelfTest` passes on the work PC; fix whatever it finds first. `ContactBookOutlookCheck` decides one default in Task 12 (`generate_in`) and nothing else.

## Global Constraints

- Nothing is ever sent, nothing is left in Outlook, nothing leaves the PC.
- Files the person or the attorneys made are opened read-only and closed without saving. Every sheet the book writes is a new file; a path that exists is refused.
- `BackUp` runs before every apply. Each apply is one transaction: all of it or none.
- Every default is a row in Settings, overridable per row where the design says so.
- Only `CBAdoStore` touches ADO; only `CB_Excel` and `CB_Main` touch workbooks; only `TMClassicOutlook` touches Outlook.
- Module prefix `CB_`, classes `CB`. ASCII-only source. No early-bound references. No member named `Open`, `Close` or `EOF`. Read collections with `.Item(n)`. `CB_Schema.RowOf` takes at most four pairs (LibreOffice ignores extra ones silently, Excel won't compile them).
- A failing test first for every step, in made-up data. Each new test module is added to `CB_Tests.bas` and `MODULE_COUNT`. Run one with `source /tmp/run1.sh; run N` or everything with `contactbook/scripts/check_vba.sh`; expect `Passed <n>` with no `failed`.
- This repository is public: no real contact, sheet or book in it.
- Rulings go in `docs/build-decisions.md` under "Contact book".

**New settings (name = default):** `attorney_columns` = Organization;Contact;Role;Email;Status;Filing;Notes, `attorney_group` = Type, `attorney_notes` = blank (or book), `attorney_contacts` = picked (or all), `review_off_words` = no;remove;delete;drop;cut;take off;exclude, `counts_as_contacted` = sent (or generated), `generate_in` = contact book (or templatemerge). `export_records_contacted` goes away. Task 1 adds them all, so the book is upgraded once; the last two do nothing until Part 3, and their descriptions say so.

## Review Focus

1. An attorney writes "Yes" or "OK" in Status beside the ones to contact. The Status map reads "Yes" as Signed, which would be wrong before outreach: it is kept as a note (Task 7).
2. An attorney sorts the sheet by name or by email, so organizations land under the wrong sub-headers or above them all: the book must stop and ask, and be able to go on ignoring the sub-headers (Task 7).
3. An attorney copies a row and types over it, so two rows carry the same hidden IDs: the typed one is a new organization and the original is untouched (Task 7).
4. The List sheet was built before an attorney's changes were applied, and a button then saves it: it must not put back what the attorney removed (Task 2).
5. A second email sheet after review: a cell the person tailored by hand stays tailored, and nobody already drafted or contacted is emailed twice unless asked (Task 11).

## Files

| File in `contactbook/vba/` | Change |
| --- | --- |
| `CB_Schema.bas` | Version 2: tables `Sheets`, `SheetRows`; new columns; upgrade steps; settings |
| `CBAdoStore.cls` | Upgrades an older book on opening |
| `CB_Lists.bas` | The saved list: reading, building on it, saving, progress |
| `CB_Sheets.bas` (new) | The attorney sheet as a grid; the record of each sheet written |
| `CB_Compare.bas` (new) | A returned sheet against its record and the book: the Review rows |
| `CB_Changes.bas` (new) | Saving a reviewed return |
| `CB_Generate.bas` (new) | Template fields, the email sheet, edits to the last one, check and build |
| `CB_Import.bas`, `CB_Apply.bas`, `CB_Merge.bas`, `CB_Edit.bas`, `CB_Reports.bas` | Heading row, shared saving, picks through merges, new choices |
| `CB_Excel.bas`, `CBGrid.cls` | Strike-through and comments in; attorney layout and edited copies out |
| `CB_Flow.bas`, `CB_Main.bas`, `CB_Start.bas`, `CBForm.txt` | Buttons |
| `CBGenerateForm.txt` (new) | The Generate emails window |
| `tests/` | `CB_TestUpgrade`, `CB_TestSaved`, `CB_TestAttorney`, `CB_TestCompare`, `CB_TestChanges`, `CB_TestGenerate` |

Words used below: an **entry** is one amicus on a list, a `TMMap` with `Amicus` (row), `People` (picked, in order), `Mode` (cc or separate), `Category`, `Outcome`, `ListingID`, `Problems`. The **test list** is case C1001 `Doe v. Sample` with A10001 Example Rights League (P10001 Ann Poe, Legal Director, ann@example.org, then P10002 Cy Dunn, Staff Attorney, cy@example.org), A10002 Prof. Dee Lane (P10003, dee@example.edu), A10003 Sample Press Group (P10004 Gil Hart, gil@press.example), A10004 Test Policy Center (P10005 Ida Moss, ida@policy.example); the first and fourth under Advocacy Organizations, the second under Academics, the third under Press Organizations. Task 2 adds it to the tests as `CB_TestSaved.ListBook()`.

---

# Part 1: Saved lists

### Task 1: Version 2 of the book, and upgrading an older one

**Files:** Modify `vba/CB_Schema.bas`, `vba/CBAdoStore.cls`, `vba/tests/CBFakeAdo.cls`, `vba/tests/CB_TestAdo.bas`, `vba/tests/CB_SelfTest.bas`; create `vba/tests/CB_TestUpgrade.bas`.

**Interfaces:**
- Produces: `CB_Schema.BOOK_VERSION As Long = 2`; `CreateStatements(ByVal version As Long) As Collection`; `UpgradeSteps(ByVal fromVersion As Long) As Collection` of rows `Probe`, `Statement`; `SeedNew(store, ByVal fromVersion As Long)`.
- Columns added in version 2 are marked `+2` in `Spec` (`OnList:t+2`), so one list of columns serves both versions.
- New columns. Listings: `OnList:t` (yes, no; blank counts as yes), `Picked:m` (person IDs in order; `none` = nobody; blank = not chosen yet), `ExtraContacts:t`. Cases: `TemplatePath:m`, `AttachmentPaths:m` (`|` apart, which no Windows path can hold), `SheetFolder:m`.
- New tables. Sheets: `SheetID:n CaseID:n>Cases Kind:t FilePath:m WrittenOn:t`. SheetRows: `RowID:n SheetID:n>Sheets RowOrder:n AmicusID:n>Amici PersonIDs:m Category:t Cells:m`.
- The version is the `Counters` row named `(version)`; a book without it is version 1.

`Connect` opens the file, reads the version, and when it is older: `BackUp`, then each step whose `Probe` (`SELECT [OnList] FROM [Listings] WHERE 1 = 0`) fails, then in one transaction the counters of the new tables, `SeedNew` and the version. Probing makes an upgrade that was cut off finish at the next opening. `BackUp` closes and reopens the file through the private opening that `Connect` also uses, so it can't start an upgrade itself. `SeedNew` adds only what version 2 brought, so a heading or status the person deleted stays deleted; it removes `export_records_contacted`.

- [ ] **Step 1: Merge `origin/feature/templatemerge` into the branch**, or `origin/feature/email-viewer` (one commit on top of it) while the email viewer isn't merged; Part 3 uses it. `docs/build-decisions.md` conflicts: keep both sides' lines. Run `contactbook/scripts/check_vba.sh`; expected `Passed 537`. Commit.
- [ ] **Step 2: Failing tests** in `CB_TestUpgrade`
  - `Statements`: `CreateStatements(1)` has no `OnList` and no `[Sheets]`; `CreateStatements(2)` has both; `UpgradeSteps(1)` holds one statement per new column (Access adds one at a time), such as `ALTER TABLE [Listings] ADD COLUMN [OnList] VARCHAR(255)`, and one per new table; `UpgradeSteps(2)` is empty.
  - `UpgradesOnOpening`: a fake book with no version row logs, in order, close, copy, open, the steps, `begin`, the version, `commit`; the messages from `BackUp` tests still pass.
  - `HalfUpgraded`: when the probe for `OnList` succeeds, its `ALTER` isn't run and the others are.
  - `NewerBook`: version 3 is refused with `Book.accdb was made by a newer version of these macros. Install that version to open it.`
  - `SeedNewKeepsDeletions`: a book whose `Org Name` heading was deleted still lacks it afterwards, has `attorney_group` = `Type`, has `Drafted` in the Status map, and has no `export_records_contacted`.
- [ ] **Step 3: Run** module 16; the tests fail. **Implement**; they pass, and so do modules 2 and 11.
- [ ] **Step 4: Self-test.** `CB_SelfTest.DatabaseReport` also makes a version 1 file in its scratch folder, adds one listing, opens it with `Connect`, and reports `Upgrade: same as expected` when the listing is unchanged, the new tables answer, and the copy exists.
- [ ] **Step 5: Commit** `contact book: version 2 tables, upgraded on opening`.

### Task 2: The case's saved list

**Files:** Modify `vba/CB_Lists.bas`, `vba/CB_Merge.bas` (`OutcomeRank`), `vba/CB_Apply.bas` and `vba/CB_Edit.bas` (the outcome lists), `vba/CB_Flow.bas`; create `vba/tests/CB_TestSaved.bas`; modify `vba/tests/CB_TestLists.bas`, `CB_TestFlow.bas`.

**Interfaces:**
- Produces:
  - `CB_Lists.SavedList(store, caseId) As Collection` of entries on the list, in ID order. Contacts: `Picked`; when blank, the listing's `PersonIDs`; when blank, the one `ListRow` would tick. A pick who can't be written to is left out of `People` and named in `Problems`.
  - `CB_Lists.BuildList(store, rules, caseId) As TMMap`: as now, plus every amicus already on the saved list, with its saved picks. No rules is allowed when the case has a saved list.
  - `CB_Lists.ReadList(store, grid) As TMMap`: `Entries`, and `Off` (amicus IDs whose On list cell was cleared).
  - `CB_Lists.SaveList(store, list As TMMap, caseId) As String`, in one transaction.
  - `CB_Lists.SetProgress(store, caseId, amicusIds As Collection, outcome As String) As Long`: raises, never lowers; returns how many changed.
  - `CB_Lists.ListMark(store, caseId) As String`: a short checksum of the case's listings (IDs, OnList, Picked, ExtraContacts, Category, Outcome).
  - `CB_Flow.StampText(bookPath, caseId, mark)`.
- Outcomes, in rank order: Listed, Drafted, Contacted, No response, Interested, Declined, Signed. `Drafted` doesn't count as contacted in the track record.
- List sheet columns: On list, Amicus ID, Name, Category, Tags, Track record, Progress, Flags, Extra contacts, then Use 1, Contact 1 and so on. On list, Category, Progress, Extra contacts and Use can be edited.

Building doesn't save: rules are often narrowed after a first look, and every amicus a wide rule matched would stay on the list. An amicus taken off earlier that a rule matches again comes back with On list blank and the flag `taken off this list on 2026-12-28`.

- [ ] **Step 1: Failing tests** in `CB_TestSaved`
  - `SavedAndRead`: untick Ann, tick Cy, save; `SavedList` gives A10001 with only P10002, also after `BuildList` with the same rules.
  - `Order`: with Cy's x under Use 1 and Ann's under Use 2, Cy is first.
  - `NobodyPicked`: an entry saved with no x stays with nobody after building again; a listing never chosen gives the primary contact.
  - `TakenOff`: clearing On list for A10003 leaves its listing in the history with `OnList` = no and the date in `Notes`; it isn't in `SavedList`; building again shows it unticked with the flag.
  - `BuildDoesNotSave`: `BuildList` alone leaves `store.Dump()` unchanged.
  - `StaleSheet` (Review Focus 4): make the List sheet, take A10003 off through the store, then check the stamp: refused with `The list changed after this sheet was made. Press Show list on Home.`
  - `ProgressOnlyRises`: `SetProgress` to Drafted leaves a Signed amicus Signed and returns 0 for it; typing `Declined` under Progress and saving sets it, even from Signed.
  - `PickLeft`: a saved pick later marked Left isn't in `People`, and `Problems` says `Ann Poe is marked Left`.
- [ ] **Step 2: Run, implement, run** module 17, then 8 and 12.
- [ ] **Step 3: Commit** `contact book: each case keeps its list`.

### Task 3: Imports, merges and checks keep the picks

**Files:** Modify `vba/CB_Apply.bas` (`SaveListing`), `vba/CB_Merge.bas` (`MoveListings`, `MergePeople`), `vba/CB_Reports.bas`; tests in `CB_TestSaved`.

**Interfaces:**
- Consumes: `OnList`, `Picked` from Task 1.
- Produces: `CB_Apply.SaveReviewed(store, reviewed, caseId, sourceFile) As String`, the saving part of `Apply` without its backup and transaction (Task 8 uses it). `CB_Merge.SwapId(ids, fromId, intoId) As String`, keeping the order.

- [ ] **Step 1: Failing tests**
  - `ImportPicks`: importing the sample sheet gives Example Rights League the picks P10001, P10002 in the sheet's order; importing again after unticking Ann leaves her unticked.
  - `ImportPutsBack`: an amicus taken off, then imported again for the case, is back on, and its Reason said `was taken off this list on` with the date.
  - `MergePeopleKeepsPlace`: merging P10002 into P10001 turns the picks `10003;10002` into `10003;10001`, and `10001;10002` into `10001`.
  - `MergeAmici`: a listing on the list and its twin that was taken off become one that is on, with both sets of picks.
  - `ProfileShowsTakenOff`: the Outcome reads `Listed (taken off the list)`.
- [ ] **Step 2: Run, implement, run** modules 6, 7, 10, 13 and 17.
- [ ] **Step 3: Commit** `contact book: imports and merges keep a list's contacts`.

### Task 4: Buttons for the saved list

**Files:** Modify `vba/CB_Flow.bas`, `vba/CB_Main.bas`, `vba/CBForm.txt`, `docs/install.md`, `docs/smoke-test.md`; create `vba/CB_Sheets.bas` with the recording part; tests in `CB_TestFlow`, `CB_TestSaved`.

**Interfaces:**
- Produces:
  - `CB_Sheets.Record(store, caseId, kind, path, rows As Collection) As Long`: a Sheets row and its SheetRows. Each of `rows` has `AmicusID`, `PersonIDs`, `Category`, `Cells` (a `TMMap` of heading to text). `kind` is `attorney` or `email`.
  - `CB_Sheets.Latest(store, caseId, kind) As TMMap` or Nothing; `CB_Sheets.RowsOf(store, sheetId) As Collection`, with `Cells` unpacked and merged IDs replaced by what they were merged into.
  - `CB_Flow.AddToCase(store, amicusId, caseId) As String`; `CB_Flow.MarkSent(store, caseId) As TMMap` (`Ids`, `Question`); `CB_Flow.SaveListSheet(store, grid, caseId) As String`.
- Home rows: List rules, Build list, Show list, Save list / Export, Mark as sent.

Export and every later button that needs the list first save the List sheet when it shows this case and its stamp is current. Export no longer changes progress. It records both files. Mark as sent offers the amici that are Drafted, and the ones on the latest email sheet that are still Listed: `Mark the 12 organizations on "Doe v. Sample 2026-12-28 merge.xlsx" as Contacted? To mark only some, choose No and type Contacted under Progress on the List sheet.`

- [ ] **Step 1: Failing tests**
  - `RecordAndRead`: cells holding a tab, a line break, a backslash and 3,000 characters come back the same.
  - `ExportLeavesProgress`: after `ExportList` every amicus is still Listed, and the two files are recorded with their rows.
  - `MarkSent`: after the export and `MarkSent`, both picked amici are Contacted; one with nobody picked is still Listed; an amicus that is Declined isn't offered.
  - `AddToCase`: A10003 gives `Added A10003 Sample Press Group to C1001 Doe v. Sample.`; again gives `A10003 is already on this list.`; one marked Do not contact gives its reason and changes nothing.
- [ ] **Step 2: Run, implement, run.** The Find or edit window gets **Add to this case**, calling `AddToCase` with the case on Home.
- [ ] **Step 3: Docs and package.** Rewrite the button table; add **Updating** to `install.md`: make a fresh `Contact Book.xlsm` from the new zip, because the data is all in the `.accdb`. Add saved lists to the smoke test. Run `scripts/check_vba.sh` and `scripts/package.sh`.
- [ ] **Step 4: Commit** `contact book: buttons for the saved list`.

# Part 2: Attorney sheets

### Task 5: Writing the attorney sheet

**Files:** Modify `vba/CB_Sheets.bas`, `vba/CB_Excel.bas`, `vba/CB_Lists.bas` (`CaseSheetGrid` and `AddCaseRows` go); create `vba/tests/CB_TestAttorney.bas`; modify `vba/tests/CB_TestExcel.bas`, `CB_TestLists.bas`.

**Interfaces:**
- Consumes: `SavedList`, `Record`, `CB_Cases.ShowCase`.
- Produces:
  - `CB_Sheets.FilingText(store, amicusId, caseId) As String`
  - `CB_Sheets.AttorneyGrid(store, entries, caseId, ByRef outRows As Collection) As CBGrid`: the visible columns, then Amicus ID and Person ID. `outRows` is ready for `Record`.
  - `CB_Excel.WriteAttorneySheet(xl, path, grid, caseTitle, sheetMark)`
  - `CB_Flow.WriteAttorney(store, xl, caseId, folder) As String` (the path)
- File name: `<case> <yyyy-mm-dd hhnnss> attorney sheet.xlsx`, one tab named `Amici`. The hidden columns are followed by a hidden heading `Sheet S12`, which says which record the file belongs to.

Sub-headers: the listing's own Category; else the first tag it has in `attorney_group`, shown by its label in the Category map; else Uncategorized. Order: that tag group's order, then other categories as they first appear, then Uncategorized. Filing: `Filed in ` and the cases, newest year first and undated last, from listings that are `Filed amicus brief`, or `Listed by us` with outcome Signed, never the current case. It goes on an amicus's first row only. Status: blank for Listed and Drafted, otherwise the outcome.

- [ ] **Step 1: Failing tests** in `CB_TestAttorney`
  - `SevenColumns`: the test list gives the headings `Organization|Contact|Role|Email|Status|Filing|Notes|Amicus ID|Person ID`, then Advocacy Organizations, two Example Rights League rows, Test Policy Center, Academics, Prof. Dee Lane, Press Organizations, Sample Press Group, with sub-header rows bold.
  - `Filing`: cases Smith v. Example (Supreme Court, 2019) and Roe v. Sample (9th Cir., 2020) give `Filed in Roe v. Sample (9th Cir. 2020); Smith v. Example (2019)`; the second contact's row is blank.
  - `Status`: Drafted shows nothing, Declined shows `Declined`.
  - `Columns`: `attorney_columns` = `Organization;Email` gives those two and the IDs; an unknown column is refused by name when Settings are saved.
  - `BookNotes`: with `attorney_notes` = book the amicus's notes appear.
  - `EveryContact`: with `attorney_contacts` = all, a column Use comes after Contact, with x beside the picks, and unpicked current contacts are listed.
  - `NobodyPicked`: the organization still has a row, with no contact.
  - In `CB_TestExcel`, `AttorneyFile`: the written file has columns 8 to 10 hidden, a filled sub-header row, landscape, one page wide, a page header with the case name and date, and reads back cell for cell. Repeating the headings on each page can't be read back in LibreOffice, so the smoke test covers it.
- [ ] **Step 2: Run, implement, run** modules 18 and 9. A PC without a printer refuses page setup, so those lines may fail without stopping the file.
- [ ] **Step 3: Commit** `contact book: write the attorney sheet`.

### Task 6: Reading a returned file

**Files:** Modify `vba/CB_Excel.bas`, `vba/CBGrid.cls`, `vba/CB_Import.bas`, `vba/CB_Sheets.bas`; tests in `CB_TestAttorney`, `CB_TestExcel`, `CB_TestSheets`.

**Interfaces:**
- Produces:
  - `CBGrid.SetStruck(r, how)`, `Struck(r) As String` (`all`, `part` or blank), `SetComment(r, text)`, `Comment(r) As String`.
  - `CB_Excel.ReadReturned(xl, path) As TMMap`: `Kind` (`email` when the workbook has Settings and Recipients tabs, else `attorney`) and `Grid`. An attorney file is read from its `Amici` tab, else from its first tab that has a heading row.
  - `CB_Import.HeadingRow(store, grid) As Long`: the first of the first ten rows with a name heading and at least two other known headings, else 1. `ReadRows` starts below it and keeps true sheet row numbers.
  - `CB_Sheets.ContactGrid(store, emailGrid, ByRef sheetRows As Collection) As CBGrid`: an email sheet as Organization, Contact, Role, Email, Amicus ID, Person ID, one row per address in To and CC.

Comments come from `CommentsThreaded` (the text and its replies, each with its author) and from the older `Comments`, skipping a cell that already gave a threaded one, since Excel keeps a placeholder note there. `ContactGrid` compares headings through `TM_Util.NormaliseName` and also takes first, last, surname, name, contact, full name, company, firm, role and position. A CC address the organization's people have gives that person's name. With no organization column it stops: `The Recipients tab has no Organization column, so the book can't tell who the emails are for.`

- [ ] **Step 1: Failing tests**
  - `TitleAbove`: two title rows above the headings; rows read the same and `SheetRow` is the real one.
  - `Struck`: a row struck right through is `all`; one with only its Email struck is `part`.
  - `Comments`: a note on the Email cell is returned with its column: `Email: hello`.
  - `EmailSheetRows`: To ann, CC cy gives two rows for Example Rights League, Cy Dunn named from the book, both with that sheet row.
  - `HandMadeHeadings`: `Company`, `First`, `Last`, `To` read; no company column gives the message above.
- [ ] **Step 2: Run, implement, run** modules 4, 9 and 18.
- [ ] **Step 3: Commit** `contact book: read back strike-through, comments and email sheets`.

### Task 7: Comparing it with the copy that went out

**Files:** Create `vba/CB_Compare.bas`, `vba/tests/CB_TestCompare.bas`; modify `vba/CB_Apply.bas` (two more Review columns: Amicus ID, Person ID).

**Interfaces:**
- Consumes: `ReadRows`, `CB_Propose.Propose`, `RowsOf`, `Latest`.
- Produces:
  - `CB_Compare.SheetFor(store, grid, fileName, caseId, kind) As TMMap` or Nothing: by the hidden `Sheet S12`; else the recorded file whose name the returned name begins with; else the case's latest of that kind, but for an email sheet only when it has the Amicus ID column. One without it was made by hand, and comparing it with an unrelated sheet would propose taking organizations off. A stamp from another case stops with `This sheet was written for C1002 Roe v. Sample. Pick that case on Home.`
  - `CB_Compare.Compare(store, grid, sheet As TMMap, caseId, answers As TMMap) As TMMap`: `Rows` and `Categories` for the Review and Categories sheets, `Summary`, and `Question` with `QuestionId` (`missing` or `sorted`) when it has to stop. `answers` holds the questions already answered yes.

**Which row is which.** Each returned row takes the first unused record row that fits, in passes: (1) organization, contact and email the same; (2) organization the same, and contact or email; (3) contact and email the same, unless the new organization text is another amicus in the book; (4) organization the same, neither contact nor email, when it is the only one left on both sides or the hidden Person ID agrees. Anything else is an added row, whatever its hidden IDs say. A record row nobody took is a deleted row. Names compare through `NormalName` and `SamePerson`. A row whose only text is one of the record's sub-headers is a sub-header wherever it stands; other rows are told apart as an import does.

**What each difference proposes.** A column the returned sheet lacks isn't compared. A cell counts as changed only when it differs from what went out. When it differs from the book too, and the book has also moved on, it is a conflict.

| Found | Action | Shown in Differences or Reason |
| --- | --- | --- |
| Every row of an amicus deleted | `Take off` | its row was deleted |
| The same, but it is Contacted or further | `Decide` | already contacted on this case |
| One of its contacts' rows deleted, or its x cleared under Use | `Drop` | Cy Dunn won't be used on this case |
| Struck through, wholly or in part, or an off word in Status before outreach (Listed or Drafted) | `Decide` | type Take off or Keep |
| Organization, contact, role or email changed | `Update` | Email: ann@example.org to ann@new.example |
| Contact and email both changed | `Swap` | Bo Roe instead of Ann Poe |
| Moved to another sub-header | `Update`, and an `Add tag` row when the amicus lacks that tag | Sub-header: Academics to Press Organizations |
| Cases added in Filing | `Update` | in Past cases |
| Only a note or comment | `Note` | the text |
| Conflict | `Decide` | went out as X, the book now has Y, this sheet says Z |
| Added row | as an import proposes: New, Match, Possible, Decide | |
| Status before outreach that is exactly one of the book's outcomes | `Update` with the Outcome | Status: Signed |
| Any other Status before outreach, such as Yes or OK | `Note` | Status as written: Yes |
| Status after outreach started | `Update` with the Outcome, read through the Status map as in an import | |

A cleared cell, or a case removed from Filing, is mentioned in Reason and never acted on. Notes and comments ride along on whichever row the amicus has. An edit to an amicus that has been taken off since corrects the person but doesn't put it back, and Reason says so.

**Stopping.** `missing`: more than half of the recorded amici have no row left. `sorted`: at least three amici, and more than half of those that came back, are under another sub-header or none; or the Organization column, sub-headers included, now runs alphabetically (either way), the record's didn't, and any amicus moved. Answering yes goes on without the sub-headers. With no record at all, everything is proposed as an import and `Summary` says nothing will be taken off.

- [ ] **Step 1: Failing tests** in `CB_TestCompare`, each on the test list written, recorded and edited as a grid
  - `Untouched`: no rows, and `Summary` = `Nothing was changed on this sheet.`
  - One test per line of the table, with its exact Action and text.
  - `StatusYes` (Review Focus 1): `Yes` beside a Listed amicus gives a `Note` and no Outcome; `no` gives `Decide`; `Signed` gives the Outcome; `Yes` beside a Contacted one gives Signed.
  - `Sorted` (Review Focus 2): the test list sorted by Organization, where only two of the four change sub-header, and sorted by Email, where every sub-header drops to the bottom: both times `Question` starts `This sheet looks sorted`; with `sorted` answered, no rows. One organization moved by hand doesn't ask.
  - `WhichSheet`: found by `Sheet S12` after renaming; by the name `... attorney sheet (JD edits).xlsx` without the hidden column; a hand-made email sheet finds none though the case has a recorded one; a stamp from another case is refused.
  - `ColumnGone`: the Role and Filing columns deleted: no rows.
  - `CopiedRow` (Review Focus 3): Ann's row copied and typed over as Bright Line Forum, Hal Orr, hal@bright.example, hidden IDs unchanged: one `New` row and nothing for Example Rights League.
  - `OneOfTwo`: Cy's row deleted gives one `Drop` for P10002 and no `Take off`.
  - `NoIds`: the hidden columns removed: `Untouched` and each edit give the same as with them.
  - `HalfMissing`: three of four amici deleted asks; two of four doesn't.
  - `SecondAttorney`: after the first copy's change to ann@new.example is saved, a second copy with ann@example.org gives nothing for Ann; one with ann@third.example gives `Decide`.
  - `TypedOverWithKnown`: the organization cell changed to another amicus's name gives a `Match` row for that one and `Take off` for the first.
  - `RemovedMeanwhile`: a row for an amicus that is off the list now, unchanged on this sheet, gives nothing.
  - `EmailSheetBack`: an email sheet with a corrected To gives the same `Update` as an attorney sheet; a hand-made one with an unknown organization gives `New`.
- [ ] **Step 2: Run, implement, run** module 19.
- [ ] **Step 3: Commit** `contact book: compare a returned sheet with the copy that went out`.

### Task 8: Applying the changes

**Files:** Create `vba/CB_Changes.bas`, `vba/tests/CB_TestChanges.bas`.

**Interfaces:**
- Consumes: `SaveReviewed`, `CB_Apply.ReadReview`, `ChangeEmail`, `AddAlias`, `AddTags`, `TagIdsFor`, `SwapId`, `SetProgress`.
- Produces: `CB_Changes.Apply(store, reviewed, caseId, sourceFile) As String`: a summary such as `Took 1 off the list, updated 2, added 1.`

Rows with import actions go through `SaveReviewed`; the rest are saved here, all in one transaction after one `BackUp`. `Update` writes the row's own cells, so a conflict is settled by editing them. A corrected organization name keeps the old one as another name; a corrected contact is found by Person ID, not by name. `Swap` adds the person, or finds them at that amicus, and puts them in the old contact's place in the picks. The person who was replaced stays in the book as they were. `Take off` sets `OnList` = no and adds `Taken off in review, 2026-12-28 (file name)` to the listing's Notes. Notes and comments are added to the listing's Notes with the file name. An amicus an attorney added is on the list with the contact on its row picked. An action it doesn't know, or a `Decide` left over, stops with the row number and saves nothing.

- [ ] **Step 1: Failing tests** in `CB_TestChanges`: compare, read the Review grid back, apply, and look at the book
  - `TakeOff`, `Drop` (picks `10001`), `Swap` (Bo Roe first, Cy still second, Ann still Current), `Update` of an email (the old one in PreviousEmails, email check cleared), of a contact's surname, and of an organization name (old name in Aliases).
  - `Moved`: the listing's Category changes; the tag is added only when the `Add tag` row wasn't changed to Keep.
  - `Added`: a new amicus is in the book, on the list and picked.
  - `ConflictSettled`: `Decide` changed to `Update` writes the row's email; changed to `Keep` writes nothing.
  - `AllOrNone`: `FailOnInsert(2)` leaves `Dump()` as before.
  - `AppliedTwice`: comparing the same file again after applying gives `Nothing was changed on this sheet.`
- [ ] **Step 2: Run, implement, run** module 20, then 6 and 13.
- [ ] **Step 3: Commit** `contact book: apply an attorney's changes`.

### Task 9: Attorney sheet, Bring back a sheet, Apply

**Files:** Modify `vba/CB_Flow.bas`, `vba/CB_Main.bas`, `vba/tests/CB_SelfTest.bas`, `docs/install.md`, `docs/smoke-test.md`, `README.md`; tests in `CB_TestFlow`.

**Interfaces:** `CB_Flow.BringBack(store, back As TMMap, fileName, caseId, answers) As TMMap`; `CB_Flow.ApplyReview(store, review, categories, caseId, sourceFile, isReturn As Boolean) As String`.

Home rows: Attorney sheet, Bring back a sheet, Apply. **Apply** replaces Apply import and serves both; Home's lines say what is under review and for which case. A question is a Yes or No message, and Yes compares again with that answer. After applying, the List sheet is made again from the book, and the other kind of sheet is offered: `Write the email sheet now?` or `Write the attorney sheet now?` When there was nothing to review it is offered straight away, so a file goes in and the other kind comes out. Until Part 3, the email sheet is today's merge workbook.

- [ ] **Step 1: Failing tests**
  - `RoundTrip` through real files: write the attorney sheet, delete a row and correct an email in it with `xl`, bring it back, apply, export: the Recipients tab has the new email and not the deleted organization, and the attorneys' file is byte for byte what it was.
  - `EmailToAttorney`: a hand-made email workbook with one known and one unknown organization goes through review, and both are on the attorney sheet.
  - `ImportStillWorks`: the core import flow passes through `ApplyReview` with `isReturn` False.
- [ ] **Step 2: Run, implement, run.** Add write, bring back and apply to `CB_SelfTest.Scenario`, so the PC compares the Access file with the in-memory book.
- [ ] **Step 3: Docs, smoke test and package**, as in Task 4: include the action table for returned sheets, and that a PDF or Word mark-up can't be read.
- [ ] **Step 4: Commit** `contact book: attorney sheets out and back`.

# Part 3: Generate emails

### Task 10: TemplateMerge changes the book needs

**Files:** Modify `templatemerge/src/templatemerge/rowplan.py`, `build.py`, `templatemerge/tests/test_rowplan.py`, `templatemerge/scripts/export_vba_cases.py`, `templatemerge/vba/TM_RowPlan.bas`, `TM_Engine.bas` (the call), `TMClassicOutlook.cls` (comment), `TM_Main.bas` (`APP_VERSION`), `vba/tests/TM_Tests.bas`; `contactbook/scripts/check_vba.sh`, `package.sh`.

**Interfaces:**
- `unused_columns(headers, infos, file_name)` and `TM_RowPlan.UnusedColumns(headers, infos, fileName)`: fields in the File name setting count as used, and the columns `amicusid` and `personid` are never reported.
- Already there, from the email viewer: `TMReport.BuiltRows As Collection` (the Recipients row number of each file in `Built`, in the same order), `TM_View.SaveFields(report)`, `TM_View.OpenViewer(form, folder, ol)`.
- Both contact book scripts also take `TM_CellText, TM_Engine, TM_Excel, TM_Fonts, TM_Merge, TM_Overrides, TM_RowPlan, TM_Workbook, TM_View, TMBatch, TMClassicOutlook, TMEmail, TMProblem, TMRecipientEdit, TMReport, TMRow, TMRowPlan, TMSettings, TMSheet, TMTemplateInfo`, `tests/TMFakeOutlook.cls`, and `TM_Win` (its `lo-stubs` version for the tests, the real one for the PC). The zip also takes `TMViewForm.txt`. Not `TM_Main`, `TM_Start` or the TemplateMerge window.

- [ ] **Step 1: Failing pytest tests**: a column used only by the File name setting isn't reported; `Amicus ID` isn't; `notes` still is. Run `pytest templatemerge/tests/test_rowplan.py`; they fail. Implement in Python; they pass.
- [ ] **Step 2: Export the golden cases, then the VBA**: `templatemerge/scripts/check_vba.sh` fails on the new cases, then passes.
- [ ] **Step 3: Load the modules** in both contact book scripts; `contactbook/scripts/check_vba.sh` still passes.
- [ ] **Step 4: Ruling**: the adapter may now be given an Application that Excel obtained with `CreateObject`; `ContactBookOutlookCheck` is the evidence. **Commit** `templatemerge: ignore the contact book's ID columns`.

### Task 11: The email sheet

**Files:** Create `vba/CB_Generate.bas`, `vba/tests/CB_TestGenerate.bas`; modify `vba/CB_Excel.bas`, `vba/CB_Lists.bas` (`RecipientsGrid` goes), `CB_TestExcel`, `scripts/read_merge_workbook.py`.

**Interfaces:**
- Consumes: `SavedList`, `Record`, `RowsOf`, `Latest`; `TM_Merge.FieldSpellings`, `FindSections`, `SectionMarkersLeft`; `TM_RowPlan.IsReserved`.
- Produces:
  - `CB_Generate.FieldsOf(info As TMTemplateInfo) As Collection`: each field and section the template uses, as written, once.
  - `CB_Generate.EmailGrid(store, entries, caseId, fields, ByRef outRows) As CBGrid`
  - `CB_Generate.EmailEdits(oldGrid, oldRows, newGrid, newRows) As Collection` of `Op` (`set`, `delete`, `add`), `Row`, `Heading`, `Text`
  - `CB_Generate.AlreadyDone(store, entries) As Collection`: entries Drafted or further
  - `CB_Excel.WriteEmailSheet(xl, path, grid, settings As TMMap, attachments As Collection)`, and `CB_Excel.CopyEmailSheet(xl, fromPath, toPath, edits, settings, attachments)`
  - `CB_Flow.WriteEmailSheetFor(store, xl, caseId, fields, folder, leaveOut As Boolean) As String` (the path)

Columns: To, CC, Organization, then First name, Last name, Title, Prefix, then the template's own, then Amicus ID and Person ID. With a template, First name, Title and Prefix appear only if it uses them; Last name always, for the file name. Known fields: Name, Contact or Full name; Email; Phone; Affiliation; Case or Case name; Caption; Court; Docket or Docket number; Brief due or Due date, written `June 1, 2026`. A field the book doesn't know gets an empty column. Without a template (none chosen, or Outlook out of reach) the sheet has the standard columns, as the merge workbook does now.

A later email sheet is a copy of the last one, saved beside it so its relative paths still hold. Rows pair by Amicus ID (and Person ID when each contact gets their own email), else by email. A cell is set only when the book's value differs from what the book wrote last time. A row the person added by hand stays.

- [ ] **Step 1: Failing tests** in `CB_TestGenerate`
  - `Fields`: a template with `{First name}`, `{first name}`, `{Case}`, `{Why them}` and `[Press]...[/Press]` gives First name, Case, Why them, Press.
  - `Known`: Case is `Doe v. Sample`, Brief due `June 1, 2026`, and Why them and Press are blank columns.
  - `CcAndSeparate`: as the core's tests for `RecipientsGrid`.
  - `Tailored` (Review Focus 5): the old sheet has `Annie` typed under First name and text under Why them; after Ann's email changes, the only edit is `set` To; after Ann is swapped for Bo, To, First name, Last name and Person ID are set and Why them isn't.
  - `RowsGoAndCome`: an amicus taken off gives `delete`, a new one `add`; deletes run from the bottom up.
  - `NotTwice` (Review Focus 5): with A10002 Drafted, `AlreadyDone` returns it, and leaving it out gives a sheet without it.
  - In `CB_TestExcel`, `CopiedSheet`: a copy keeps a bold cell, a formula and the Attachments tab, and the original is unchanged.
- [ ] **Step 2: Run, implement, run** modules 21, 9 and 8; Python reads the written workbook.
- [ ] **Step 3: Commit** `contact book: email sheets that fit the template`.

### Task 12: Check, generate and progress

**Files:** Modify `vba/CB_Generate.bas`, `vba/CB_Flow.bas`; tests in `CB_TestGenerate`.

**Interfaces:**
- Produces:
  - `CB_Generate.Outlook() As Object`: a `TMClassicOutlook` on `CreateObject("Outlook.Application")`; on failure `Excel can't reach Outlook: ... Use Open in TemplateMerge instead.`
  - `CB_Generate.CheckSheet(path, ol, xl) As TMReport`
  - `CB_Generate.Build(store, caseId, path, ol, xl, nowStamp, progress) As TMMap`: `Report`, `Marked`, `Unknown`
  - `CB_Generate.HandOver(path)`: `SaveSetting "TemplateMerge", "Window", "Workbook", path`

`Build` runs `TM_Engine.RunBuild`, calls `TM_View.SaveFields` so the email viewer knows the batch, then raises the amici of `BuiltRows` to Drafted, or to Contacted when `counts_as_contacted` = generated. A row pairs with the list by Amicus ID, else by email; the ones that don't are counted in `Unknown`. If the records can't be saved, the message says the emails were built and where. `generate_in` = templatemerge turns off everything that touches Outlook. If `ContactBookOutlookCheck` came back refused or `ASKED`, make that the default.

- [ ] **Step 1: Failing tests** with `TMFakeOutlook`
  - `BuildMarks`: two of three rows build and one fails with `Disk full`: two Drafted, one still Listed, `Marked` = 2.
  - `CountsWhenGenerated`: with the setting changed, those two are Contacted.
  - `HandAdded`: a row with no ID and an unknown email builds, and `Unknown` = 1.
  - `CheckChangesNothing`: `Dump()` is the same and no file is written.
  - `Stopped`: cancelling after one email leaves one Drafted.
  - `ViewerData`: the build's folder has `viewer-data.txt`; if it can't be written, the two are still Drafted.
- [ ] **Step 2: Run, implement, run** module 21.
- [ ] **Step 3: Commit** `contact book: generate the emails`.

### Task 13: The window, the docs and the package

**Files:** Create `vba/CBGenerateForm.txt`; modify `vba/CB_Start.bas`, `vba/CB_Main.bas`, `vba/tests/CB_SelfTest.bas`, `docs/install.md`, `docs/smoke-test.md`, `README.md`, `scripts/package.sh`.

The window (UserForm `CBGenerate`) stays open while the email sheet is edited in Excel, so it is shown modeless. Top to bottom: the case; Template with Browse; Attachments with Add and Remove; Email sheet with New, Choose and Show; Check, Generate, Stop, Mark as sent, Open folder, View emails (the email viewer on the last folder), Open in TemplateMerge; the report. Template, attachments and folder are kept on the case. Check and Generate read the saved file, so with unsaved edits in the open sheet they say `Save the email sheet first`. New asks `3 organizations already have drafts or were contacted. Leave them out?`

- [ ] **Step 1: Write the window** with every rule in `CB_Flow` or `CB_Generate`; it only moves text. Home: Generate emails replaces Export.
- [ ] **Step 2: Self-test**: the scenario also writes an email sheet, builds it with `TMFakeOutlook` and marks it sent, on both stores.
- [ ] **Step 3: Docs**: the two new UserForms, `CBGenerate` and `TMViewForm`, in `install.md`; the whole route in the smoke test, from Add to this case to Mark as sent, with a made-up template; that nothing is sent.
- [ ] **Step 4: Full run**: `contactbook/scripts/check_vba.sh`, `templatemerge/scripts/check_vba.sh`, `pytest`. Package.
- [ ] **Step 5: Commit** `contact book: Generate emails window`.

## After the last task

One independent review of the branch from Task 1's merge, given this plan, the design and the Review Focus list. Fix what matters in one pass, each fix with a test that failed first. Only the work PC can show the window itself, real Outlook, real comments and page setup, and the upgrade of a real Access file: list those in the smoke test, and don't call the work finished until they have been seen there.
