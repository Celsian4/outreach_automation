# Contact Book (core) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A permanent, local database of amici, their people and their case history, that imports past-amicus sheets, merges duplicates, and builds outreach lists for templatemerge.

**Architecture:** VBA in `Contact Book.xlsm` on the work PC. All rules live in plain modules that work on in-memory rows; one class (`CBAdoStore`) reads and writes the .accdb, and an in-memory `CBFakeStore` with the same members stands in for it in tests. Sheets and the window only show rows and pass choices back.

**Tech Stack:** Excel VBA, late-bound ADO/ADOX with the Access engine, headless LibreOffice for tests.

**Spec:** `contactbook/docs/2026-12-23-contactbook-design.md`

**Not in this plan:** Supreme Court history (its own plan, after this one: it reuses Tasks 1-5), the ZeroBounce check itself (only its columns), the website version.

**Gate:** Task 9 needs a passing `ContactBookCheck` from the work PC (`docs/pc-check.md`). If the Access engine fails there, Task 9 becomes `CBSheetStore` with the same members and every other task stands.

## Global Constraints

- Never send email. Never save a workbook the user imports from: open read-only, close without saving.
- Exports always go to a new file; refuse a path that exists.
- Every default is a row in Settings (names and values below), overridable per row where the spec says so.
- IDs: amici and people from 10001, cases from 1001; shown as `A10023`, `P10458`, `C1007`; stored as whole numbers; never reused.
- Back up the database to `<name> yyyy-mm-dd hhnnss.accdb` beside it before every import apply and merge apply.
- Each apply is one transaction: all of it or none.
- SQL uses only plain tables, INTEGER, VARCHAR(255), DATETIME and long text; values always go in as parameters.
- Module prefix `CB_`, classes `CB`. ASCII-only source. No early-bound references. Members can't be named `Open`, `Close` or `EOF` (VBA keywords). Read collections with `.Item(n)` (LibreOffice).
- Only `CBAdoStore` touches ADO; only `CB_Excel` touches workbooks.
- A failing test first for every step. Tests: `contactbook/scripts/check_vba.sh`. Test sheets are made up, never real contacts.
- Rulings go in `docs/build-decisions.md` under "Contact book".

**Settings (name = default):** `match_threshold`=80, `stale_contact_days`=730, `historical_years`=5, `email_check_days`=180, `email_check_level`=warn, `extra_contacts`=cc (or separate), `export_records_contacted`=yes, `generic_domains`=gmail.com;yahoo.com;outlook.com;hotmail.com;aol.com;icloud.com;msn.com;comcast.net, `category_by_format`=yes.

## Review Focus

1. One lawyer or staffer is the contact for two different amici: the shared email must not fold the second amicus into the first (Task 4).
2. An amicus listed with no contact looks like a category row: it must be asked about, not swallowed as a category (Task 3).
3. The same sheet is imported twice, or again after rows were added above: nothing is added twice (Task 5).
4. Two professors share a university email domain: they are not proposed as duplicates (Tasks 2 and 6).
5. A merge into an amicus that was itself merged, or a loop (A into B, B into A): follow the chain, refuse the loop (Task 6).

## Files

| File in `contactbook/vba/` | Responsibility |
| --- | --- |
| `CB_Schema.bas` | Table and column names, CREATE statements, default settings, tags and maps |
| `CB_Text.bas` | Name normalising, similarity, person-name and email parsing |
| `CB_Import.bas` | Sheet grid to rows; matching; proposals; apply |
| `CB_Merge.bas` | Duplicate pairs; merging |
| `CB_Lists.bas` | Rules to list; list to export grids |
| `CB_Reports.bas` | Book check, profile, track record |
| `CB_Excel.bas` | Reading sheets, writing views and exports |
| `CB_Main.bas` | Button entry points |
| `CBAdoStore.cls` | The .accdb |
| `CBForm.txt` | Search-and-edit window (pasted, as TMForm) |
| `tests/CBFakeStore.cls`, `tests/CB_Tests.bas`, `tests/CB_SelfTest.bas` | Fake store, tests, work-PC self-test |

Rows are `TMMap` (column name to value), lists of rows are `Collection`. `TMMap.cls` and `TMSb.cls` are used from `templatemerge/vba` unchanged; `check_vba.sh` copies them with the modules into a temporary folder for LibreOffice.

---

### Task 1: Schema, IDs and the fake store

**Files:** Create `vba/CB_Schema.bas`, `vba/tests/CBFakeStore.cls`; modify `vba/tests/CB_Tests.bas`, `scripts/check_vba.sh`.

**Interfaces (every store has these members):**
- `Rows(table As String) As Collection` in ID order; `Find(table, id As Long) As TMMap` or Nothing
- `Insert(table, row As TMMap) As Long` assigns and returns the next ID when the row has none
- `Update(table, id, changes As TMMap)`; `Remove(table, id)` for link rows only
- `BeginChange()`, `CommitChange()`, `UndoChange()`
- `CB_Schema.CreateStatements() As Collection`, `SeedDefaults(store)`, `ShowId(table, id) As String`, `ReadId(text) As Long` (0 if not an ID), `Setting(store, name) As String`

**Tables:** Amici, People, Cases, Listings, Tags, CategoryMap, HeadingMap, StatusMap, ChangeLog, Settings with the spec's columns, plus three link tables: `AmicusTags` (AmicusID, TagID), `Aliases` (AmicusID, AliasName), `NotSame` (AmicusID1 < AmicusID2). Tags are linked by ID so that renaming a tag is one change. `Counters` (TableName, LastID) keeps IDs from being reused after a row is removed.

- [ ] **Step 1: Failing tests**
  - `FirstIds`: first amicus 10001, first person 10001, first case 1001; the next amicus 10002.
  - `IdNotReused`: insert, remove a Listing, insert again: the new ID is higher.
  - `UndoRestores`: BeginChange, insert, update, UndoChange: rows and counters as before.
  - `ShowAndRead`: `ShowId("Amici", 10023)` = `A10023`; `ReadId(" a10023 ")` = 10023; `ReadId("A12")` = 0.
  - `SeedTwice`: `SeedDefaults` twice leaves one row per setting and keeps a changed value.
- [ ] **Step 2: Run** `scripts/check_vba.sh`; the five fail.
- [ ] **Step 3: Implement**, then rerun; all pass.
- [ ] **Step 4: Commit** `contact book: tables, IDs and test store`.

### Task 2: Names, similarity and people

**Files:** Create `vba/CB_Text.bas`; tests in `CB_Tests.bas`.

**Interfaces:** `NormalName(s) As String`; `Similarity(a, b) As Long` 0-100; `SplitPerson(s) As TMMap` (Prefix, First, Last); `EmailsIn(s) As Collection`; `EmailDomain(s) As String`.

`NormalName`: lower case; `&` to `and`; punctuation to spaces; drop a leading `the`; drop trailing `inc, incorporated, llc, llp, pllc, pc, corp, corporation, co, company, ltd`; single spaces. A name made only of dropped words keeps them. `Similarity` on normal names is the larger of 200 x shared words / total words and 100 x (1 - edit distance / longer length), rounded down.

- [ ] **Step 1: Failing tests**
  - `The Example League, Inc.` and `Example League` have the same normal name; `Smith & Co.` gives `smith`; `The Company` keeps `company`.
  - `Similarity("Example Rights League", "Example Rights Leage")` >= 80; `("Center for Law", "Institute for Peace")` < 80.
  - `Prof. Dee van Lane` gives Prof. / Dee / van Lane; `Lane, Dee` gives Dee / Lane; `Cher` gives First `Cher`, Last empty.
  - `EmailsIn("Bo Roe <bo@example.org>; cy@example.org.")` gives the two addresses.
- [ ] **Step 2: Run, implement, run.**
- [ ] **Step 3: Commit** `contact book: name matching and parsing`.

### Task 3: Reading a past-amicus sheet

**Files:** Create `vba/CB_Import.bas`, `vba/CB_Excel.bas`; tests in `CB_Tests.bas`.

**Interfaces:**
- Grid: a `TMMap` with `rows`, `cols`, `t:<r>:<c>` (display text) and `f:<r>` (format key of the first cell: bold, fill colour, merged).
- `CB_Excel.ReadGrid(xl, path, sheetName) As TMMap`, using `TM_Excel`'s hidden, read-only, macros-off way of opening.
- `CB_Import.ReadRows(store, grid) As Collection` of rows: SheetRow, Kind (`amicus`, `person`, `category`, `ask`), Category, Name, Contact, Role, Email, Status, Filing, Notes, Unknown.

Default headings: Organization, Org Name, Amicus, Name to Name; Contact, Contact Name; Role, Title, Position; Email, E-mail, Email Address; Status; Filing, Filings; Notes, Note.

- [ ] **Step 1: Failing tests** on the spec's sample layout
  - Eight cells of the sample give: category, amicus, person (under Example Rights League), category, amicus, with the right Category on each.
  - A sheet headed `Name` instead of `Organization` gives the same rows.
  - `CategoryKnown`: a plain name-only row whose label is in CategoryMap is `category`.
  - `CategoryByFormat`: an unknown bold label among plain rows is `category`; with `category_by_format`=no it is `ask`.
  - `NameOnlyAsks`: an unknown plain name-only row is `ask`, and rows after it keep the earlier category.
  - Unknown heading `Phone 2` appears in Unknown and stops nothing. No Name heading at all: error `Row 1 has no Organization or Name heading.`
  - Rows before the first category have Category empty.
- [ ] **Step 2: Run, implement, run.**
- [ ] **Step 3: Commit** `contact book: read past-amicus sheets`.

### Task 4: Matching and proposals

**Files:** Modify `vba/CB_Import.bas`; tests.

**Interfaces:** `Propose(store, rows, caseId, sourceFile) As Collection`: each input row plus Action (`New`, `Match A10023`, `Possible A10023`, `Skip`, `Decide`), Reason, Tags, Differences, PastCase, ExtraEmails, AlreadyImported.

Order: `Amicus ID` column if the sheet has one; name or alias equal after normalising (`Match`); email known at an amicus whose name scores under `match_threshold` (`Possible`, Reason `same contact email, different name`), otherwise `Match`; similarity at or over the threshold (`Possible`); same non-generic email domain, organizations only (`Possible`); else `New`. A merged amicus resolves to its survivor. Rows of the same new amicus within one sheet share one proposal.

- [ ] **Step 1: Failing tests**, one per rule above, plus
  - `SharedContact` (Review Focus 1): Ann's email at Example Rights League, sheet row `Other Alliance` with Ann's email: `Possible`, never `Match`.
  - `ProfessorsSameDomain`: two individuals at `example.edu`: both `New`.
  - `Filing` = `Smith v. Example` gives PastCase; `see file` gives none and is kept as text.
  - Category `Advocacy Organizations` unknown: Tags suggestion empty, Reason names the unmapped category.
  - A known person with a new email: Differences `Email: ann@example.org to ann@new.example`.
- [ ] **Step 2: Run, implement, run.**
- [ ] **Step 3: Commit** `contact book: propose matches`.

### Task 5: Review and apply

**Files:** Modify `vba/CB_Import.bas`, `vba/CB_Excel.bas`; tests.

**Interfaces:** `CB_Excel.WriteReview(proposals, path)`, `ReadReview(path) As Collection`; `CB_Import.Apply(store, reviewed, caseId) As String` returning a summary line.

- [ ] **Step 1: Failing tests**
  - Applying the sample makes 2 amici, 3 people, 2 Listings with outcomes Signed and Declined, their tags, and ChangeLog rows.
  - An individual (tag Academic, name equal to the contact) gets Kind `Individual` and a person titled `Self` when Role is empty.
  - `StillPossible`: any row left `Possible` or `Decide` stops the apply: `3 rows still need a choice (rows 4, 9, 12). Nothing was saved.`
  - A changed email moves the old one to PreviousEmails and clears the five email check columns.
  - Confirmed categories are saved to CategoryMap, except those marked `this import only`.
  - `ImportTwice` and `ImportShifted` (Review Focus 3): the same case and amicus is never listed twice, whatever the row number; the Listing's outcome is updated instead.
  - `FailsHalfway`: a store that fails on the third insert leaves everything as it was.
- [ ] **Step 2: Run, implement, run.**
- [ ] **Step 3: Commit** `contact book: review and apply imports`.

### Task 6: Duplicates and merging

**Files:** Create `vba/CB_Merge.bas`; tests.

**Interfaces:** `FindDuplicates(store) As Collection` (AmicusID1, AmicusID2, Reason, Score); `MarkNotSame(store, a, b)`; `Survivor(store, id) As Long`; `MergeAmici(store, fromId, intoId)`; `MergePeople(store, fromId, intoId)`.

- [ ] **Step 1: Failing tests**
  - Pairs found by similar name, shared alias, shared website, non-generic domain, shared email; not for a NotSame pair, merged amici, or two individuals sharing only a domain.
  - A merge moves people (one row per email), Listings and tags, adds the old name as an alias, sets Status `Merged` and MergedInto, appends conflicting notes and website to Notes.
  - Both were listed on one case: one Listing stays, with the further outcome (Signed > Declined > Interested > No response > Contacted > Listed) and the other's text in its notes.
  - `MergeChain` and `MergeLoop` (Review Focus 5): merging into a merged amicus uses its survivor; a loop or self-merge raises `A10023 and A10458 already lead to the same amicus.`
- [ ] **Step 2: Run, implement, run.**
- [ ] **Step 3: Commit** `contact book: find and merge duplicates`.

### Task 7: Lists and export

**Files:** Create `vba/CB_Lists.bas`; modify `vba/CB_Excel.bas`; tests.

**Interfaces:** `BuildList(store, rules, caseId) As TMMap` (rows, left-out counts by reason); `RecipientsGrid(list, extraContacts) As TMMap`; `CaseSheetGrid(store, list, tagGroup) As TMMap`; `CB_Excel.WriteNewWorkbook(grids, path)`.

- [ ] **Step 1: Failing tests**
  - Each rule type in the spec's table; rules apply in order, so a later include brings back an excluded amicus.
  - `Do not contact`, `Defunct` and `Merged` never appear, even when included by ID; the count and reason do.
  - The primary contact is ticked; `Left`, `Bounced` and `Historical` people can't be; no usable contact is flagged.
  - Two ticked contacts: `cc` gives one row with the second in CC; `separate` gives two rows; a per-row choice wins.
  - The headers include To, CC, First name, Last name, Title, Prefix, Organization, Amicus ID, Person ID, and templatemerge's `read_workbook` accepts the exported file (pytest, from a file written by LibreOffice).
  - The case sheet, read back by Task 3, gives the same amici, matched by ID.
  - Export to an existing path is refused. With `export_records_contacted`=yes Listings become `Contacted`, but never overwrite a later outcome.
- [ ] **Step 2: Run, implement, run.**
- [ ] **Step 3: Commit** `contact book: lists and export`.

### Task 8: Book check and reports

**Files:** Create `vba/CB_Reports.bas`; tests.

**Interfaces:** `BookCheck(store) As Collection` (Where, Problem); `Profile(store, id) As TMMap`; `TrackRecord(store, id) As TMMap` (Contacted, Signed, Declined, LastCase).

- [ ] **Step 1: Failing tests:** one row per problem in the spec's Book check line (repeated or blank ID, person without amicus, bad email, no current contact); a contact confirmed 731 days ago is stale and 730 is not; the profile lists every case with outcome; track record counts across merged amici.
- [ ] **Step 2: Run, implement, run.**
- [ ] **Step 3: Commit** `contact book: check and reports`.

### Task 9: The Access database

**Files:** Create `vba/CBAdoStore.cls`, `vba/tests/CB_SelfTest.bas`; modify `CB_Tests.bas`.

**Interfaces:** the Task 1 store members, plus `Connect(path)`, `CreateNew(path)`, `BackUp() As String`, `Disconnect()`.

- [ ] **Step 1: Failing tests** through the PC check's stand-in objects: values are always parameters (a name with `'` and `;` arrives unchanged); empty text is stored as Null and read as ""; `BackUp` copies before the first change.
- [ ] **Step 2: Implement**, using the engine name `ContactBookCheck` reported.
- [ ] **Step 3: Write `ContactBookSelfTest`:** runs the store tests of Task 1 and one import, merge and list on a scratch .accdb and on the fake store, and reports any difference.
- [ ] **Step 4: Commit** `contact book: Access store`. Carter runs the self-test on the work PC; each failure becomes a failing test first.

### Task 10: Screens and install

**Files:** Create `vba/CB_Main.bas`, `vba/CBForm.txt`, `docs/install.md`, `docs/smoke-test.md`, `contactbook/README.md`.

Buttons on a Home sheet: New or open book, Find or edit, Import a sheet, Apply import, Find duplicates, Apply merges, Build list, Export, Book check, Settings. The window searches by name, alias, tag, person or email and edits one amicus with its people, tags and history. View sheets change nothing until their Apply button is pressed. The database path is asked for once and remembered (`SaveSetting`).

- [ ] **Step 1: Failing test** `MainFlowWithFakes`: import, apply, find duplicates, merge, list and export through `CB_Main` with the fake store and grids.
- [ ] **Step 2: Implement; write the install guide** (same steps as `templatemerge/docs/vba-install.md`) **and a smoke test** with a made-up sheet.
- [ ] **Step 3: Run** `scripts/check_vba.sh` and `python -m pytest templatemerge`.
- [ ] **Step 4: Commit** `contact book: screens and install guide`.
