<!-- Copy of the design Carter approved on 2026-12-23 (https://claude.ai/artifact/6iGtXKwRPLu1SH6dadvfLq), taken that day. The import section includes the sheet layout Carter described. -->

> **Since 2026-12-28** the macros run in Outlook, not in an Excel workbook: see [the move](2026-12-28-outlook-move.md). Where it says Contact Book.xlsm, read the Contact Book window in Outlook and the plain sheets workbook beside the database.

# Amicus contact book: draft design

Dec 17, 2026 · @Carter

## Summary

The contact book is a real database kept on the work PC, used through an Office macro, and built so it can later move to SQL Server or to the website without changing its IDs or history. Every amicus (organization or individual) gets a fixed 5-digit ID that never changes, so names can be fixed and duplicates merged without breaking history. The tool reads past-amicus sheets without changing them, shows a review of what it would add or match, and writes to the database only after you approve. From the database you pick tags or individual amici, choose the contacts, and get a ready Recipients workbook for the templatemerge macro.

It can also pull the amicus filings of past Supreme Court cases from the Court’s own docket, so the usual first step of a new case (who filed in the major cases on this issue, and which lawyer filed for them) is a search instead of an afternoon of reading.

**Decided (Carter, 2026-12-18):** the database is an Access file (.accdb) on the work PC, used from VBA. Microsoft Access itself isn’t installed, so the screens are an Excel workbook with macros, and the first build step is a test macro proving the Access engine is reachable from Excel.

Still open:

1. **A sample past-amicus sheet**, two or three if they differ, redacted if needed. The import mapping is designed from these.
2. **When an amicus has several chosen contacts**, whether they share one email (first in To, the rest in CC) or each gets their own. Proposed default: one email, the others in CC, changeable per row.
3. **Whether the work PC can reach supremecourt.gov from a macro.** If it can’t, the Supreme Court data is fetched on the Mac and brought over as a file.

## What it is for

Today each case starts a new outreach sheet from scratch, and what was learned on past cases (who signed, who the right contact is, what kind of group they are) stays scattered across old sheets. The contact book keeps that knowledge in one place that grows with every case, so a new case’s list takes minutes and starts from known contacts.

**Goals**

- Store each amicus once, with a permanent 5-digit ID, a kind (organization or individual) and any number of tags (type and interest area).
- Store any number of people per amicus; an individual amicus is one amicus row plus one person row with the role *Self*.
- Import past-amicus sheets of varying layouts, with category rows mapped to tags through an editable mapping table.
- Record every case an amicus was listed for, with the category it was listed under and the outcome.
- Find and merge duplicates safely, keeping all history and every old ID working.
- Build an outreach list from tags, interest areas or hand-picked amici, choose contacts, and export to templatemerge.
- Keep a place for email check results so validated addresses are known before a merge.

**Non-goals for the first version**

- Sending email (never, as with templatemerge).
- Scraping websites to find contacts. Addresses still come from you; the book stores them.
- A CRM-style activity log of every call and email. Only per-case outcomes are kept.

**Anti-goals (it fails if it does these, even when it works)**

- Changing a past-amicus sheet or any other file you import from.
- Silently merging two amici or silently overwriting an email. Every match and change is shown for review first.
- Reusing or renumbering an ID, which would break past case history.
- Locking the data inside a tool you can’t open at work. The book stays a workbook you can read and edit by hand.

## Where it lives

Chosen: an Access database file (.accdb) on the work PC, read and written from VBA through ADO, with the same tables and IDs later moved to SQL Server or to the website. Everything stays on the work PC for privacy, nothing needs installing, and the SQL is kept to what SQL Server and the website’s database also understand, so moving later is a copy of the tables, not a rewrite. The options considered were:

**Local database options**

| Option | What runs on the work PC | Needs | Trade-off |
| --- | --- | --- | --- |
| **1. Access file (.accdb) through ADO (recommended)** | One .accdb file in a folder you choose; the macro connects with the Access engine that ships inside Microsoft 365 | Nothing installed; a one-minute test macro confirms the engine is reachable from Excel or Outlook | Real tables, keys and SQL with no admin rights; handles tens of thousands of records; one user at a time is safest |
| 2. SQL Server Express or LocalDB | A SQL Server instance on the work PC | An install, which almost always needs admin rights or IT | The most robust, and the same VBA code works with a different connection string; worth it only if IT approves or already runs a SQL Server you may use |
| 3. Excel workbook as the store | Sheets in a workbook | Nothing | Simplest, but no enforced keys or links, and merges and imports are slower and easier to corrupt by hand |

VBA talks to SQL Server through ADO too, so option 1 is built so that switching to option 2 changes only the connection string and the setup script. That is why the design keeps the SQL portable: plain tables, whole-number IDs, text and date columns, no Access-only features such as lookup fields or attachment columns.

**Without Microsoft Access.** The Access app isn’t needed to use an .accdb file: the macro creates the file and its tables itself, and reads and writes it through the Access engine that Microsoft 365 installs for Excel’s own *Get Data from Access*. Microsoft documents that this engine works only from inside Office apps, which a macro is ([Microsoft](https://support.microsoft.com/en-nz/kb/2874601)). The first build step is a test macro that creates a scratch .accdb, writes a row and reads it back. If that fails on the work PC, the fallback is option 3 with the same tables as sheets, so nothing else in the design changes.

**Screens.** The screens are a *Contact Book.xlsm* workbook: a search-and-edit window (UserForm) for one amicus at a time, and sheets for the bulk steps (import review, duplicates, Supreme Court search, list picking). Sheets are views written by the macro from the database; edits on them take effect only when you press the sheet’s Apply button, so the database stays the single truth.

**Later, the website.** The website version is a Python engine over SQLite (as the site already uses) or Postgres, with the same tables and IDs. Moving is a one-time export from the work PC’s database to the site, with nothing renumbered. Until then nothing leaves the work PC.

**Build order (my call, changeable).** The VBA version comes first, since it is what you’ll use. Its matching and merging rules are pinned down by shared test cases written as plain data files, the way the templatemerge macro was tested, so the later Python website version has to pass the same cases and behaves the same. The database layer sits behind one VBA class, so tests run against a fake in-memory store; the real .accdb is checked on the work PC with a self-test macro, because the Access engine isn’t available on the Mac or in the cloud test setup.

## Data model

The database has one table per kind of record, linked by IDs. In the Excel fallback each table is a sheet. Amici, People and Cases each hold one row per thing; Listings holds one row per amicus per case.

| Table | One row per | Key columns |
| --- | --- | --- |
| Amici | Organization or individual amicus | Amicus ID, Name, Kind (Organization, Individual or Law firm), Tags, Also known as, Website, Email domains, Status (Active, Do not contact, Defunct, Merged), Merged into, Do-not-contact reason, Notes, Added, Updated |
| People | Contact person in a role at one amicus | Person ID, Amicus ID, Prefix, First, Last, Title, Affiliation, Email, Phone, Primary (yes or no), Status (Current, Left, Bounced), Previous emails, Last confirmed, email check columns (see *Email check hook*), Notes |
| Cases | Case we did outreach for | Case ID, Kind (Outreach or Supreme Court), Short name, Caption, Court, Docket, Stage (cert, merits, en banc), Our side, Brief due, Topic tags |
| Listings | Amicus listed on a case | Case ID, Amicus ID, Role (Listed by us or Filed amicus brief), Person IDs contacted, Counsel Person ID, Side supported, Brief link, Category as written, Outcome (Listed, Contacted, Interested, Declined, Signed, No response), Source file, Source row |
| Tags | Tag | Tag, Group (Type, Interest area, Other), Description |
| Category map | Label seen in past sheets | Label as written, Tags it maps to, Ignore (yes or no) |
| Heading map | Column heading seen in past sheets | Heading as written, Field it fills |
| Change log | Change the tools made | When, Action (import, merge, edit, rename), IDs, Before, After |
| Settings | Setting | Name, Value, Meaning |

**IDs (my calls, changeable)**

- Amicus IDs are 5 digits from 10001 up, shown with a letter so they can’t be mistaken for each other or lose leading zeros in Excel: amici `A10023`, people `P10458`, cases `C1007`.
- The tool assigns the next free number. A row you add by hand with a blank ID gets one at the next check.
- An ID is never reused or renumbered. A merged or deleted amicus keeps its row with Status *Merged* or *Defunct*, so old Listings and old exported sheets still resolve.

**Tags.** Type and interest area are both tags, told apart by the Group column on the Tags sheet, so “Non-profit” (Type) and “First Amendment” (Interest area) can sit on the same amicus. Tags on an amicus must exist in the Tags table; the check lists any that don’t. Renaming a tag is a tool action that updates every amicus and mapping at once.

**Individuals.** An academic amicus is an Amici row with Kind *Individual* and Name “Prof. Jane Doe”, plus one People row with Title *Self* and Affiliation “Yale Law School”. Affiliation is text, not a link, because individuals sign in their own name.

## Importing past-amicus sheets

An import is two steps with your review between them: the tool proposes, you correct the proposal in a review workbook, and only then does it write to the book. The past-amicus sheet is opened read-only and never saved.

The usual layout, which the import expects by default and which the made-up test sheets follow:

```
Organization            | Contact   | Role            | Email            | Status   | Filing            | Notes
Advocacy Organizations  |           |                 |                  |          |                   |
Example Rights League   | Ann Poe   | Legal Director  | ann@example.org  | Signed   | Smith v. Example  | Also try Bo Roe
                        | Cy Dunn   | Staff Attorney  | cy@example.org   |          |                   |
Academics               |           |                 |                  |          |                   |
Prof. Dee Lane          | Dee Lane  | Professor       | dee@example.edu  | Declined |                   |
```

| Heading | Goes to |
| --- | --- |
| Organization or Name | Amicus name |
| Contact | Person’s name, split into prefix, first and last |
| Role | Person’s title |
| Email | Person’s email |
| Status | Outcome on the case being imported, through an editable Status map |
| Filing | Kept word for word on the Listing. Usually “Filed in X v. Y (2019); A v. B (9th Cir. 2020)”: each case is proposed as a past case for that amicus, with its court and year; a year alone is the Supreme Court. Text that isn’t a case is flagged on the Review sheet |
| Notes | Notes on the amicus. An email address found here is proposed as another contact |

A row with a blank name but a contact is another person at the amicus above it. The same name on two rows is one amicus with two people.

1. **Pick** the sheet and the case it belongs to (an existing Case ID, or a new case with its name and court).
2. **Read headings.** Row 1 is matched against the Heading map (“Organization”, “Org Name” and “Amicus” can all mean Name). Case, spacing and punctuation are ignored. An unknown heading is shown for you to map or ignore.
3. **Sort rows.** A row with text only in its first cell is a category row, for example “Advocacy Organizations”. An amicus with no contact yet looks the same, so a name-only row is taken as a category only if its label is in the Category map or it is formatted differently from the rows around it (bold, filled or merged). Any other name-only row is marked for you to decide. Every row below it, until the next category row, gets that category. Blank rows are skipped. The rule for spotting category rows is a setting, and any row can be re-labelled in review.
4. **Map categories.** Each category label is looked up in the Category map (“Non-profits” and “Nonprofit organizations” both map to *Non-profit*; “First-amendment orgs” maps to *Non-profit; First Amendment*). Unknown labels get a suggested tag and are shown for you to confirm. What you confirm is saved to the Category map for every later import, unless you mark it as this import only.
5. **Match each row** against the book, strongest evidence first:
   1. Same person email as a person in the book: matched.
   2. Same name as an amicus or one of its “Also known as” names, after normalising (“The”, “Inc.”, “&” vs “and”, punctuation): matched.
   3. Similar name, or same website or email domain: *Possible match*, never applied without your say.
   4. Otherwise: *New*.
6. **Review.** The tool writes a review workbook, one row per imported row: proposed action (New, Match A10023, Possible A10023, Skip), the tags it would add, and any differences it found, such as a new title or a changed email for a known person. You change the Action column where it’s wrong and save.
7. **Apply.** The tool backs up the database, writes the new amici, people, tags and one Listing per row for that case, and adds each step to the Change log. A changed email is written to the person with the old address kept under Previous emails.

Re-importing the same sheet is safe: rows already recorded from that file and row are reported as already imported, not added twice. A sheet exported from the book (see *Building a list*) carries the IDs, so importing it back after the case, with outcomes filled in, needs no matching at all.

## Duplicates and merging

Duplicates are caught twice: at import (step 5 above) and by a *Find duplicates* report you can run any time on the whole book. Nothing is merged until you ask for it.

**Find duplicates** lists pairs of amici that look alike, with the reason: similar names, a shared “Also known as” name, the same website or email domain, or a person email that appears under both. A pair you mark *Not the same* is remembered and never proposed again. The same report lists likely duplicate people inside one amicus.

**Merging** is a two-step action: on the Duplicates sheet (or the amicus window) you enter the surviving ID in the *Merged into* column beside the duplicate (for example A10458 merged into A10023) and run *Apply merges*. The tool then:

- moves every person to the survivor, folding together people with the same email;
- moves every Listing, so the survivor’s case history includes both;
- takes the union of the tags and adds the duplicate’s name to the survivor’s “Also known as”, so a future import of the old name matches;
- keeps the duplicate’s row with Status *Merged*, so anything that still says A10458 resolves to A10023;
- records the merge in the Change log and backs up the database first, so a wrong merge can be undone from the backup.

Where the two rows disagree on a single-value field (website, notes), the survivor’s value wins and the other is appended to Notes, so nothing is lost. People are merged the same way, *from the People view*.

## Building a list and exporting to a merge

A list is a saved set of rules for one case, written as rows on a *List rules* sheet, which the tool turns into a *List* sheet where you pick the contacts. Rules are kept, so the list can be rebuilt after the book changes.

**Rules** (one per row, applied in order):

| Rule | Value | Effect |
| --- | --- | --- |
| Include tag | First Amendment | Adds every active amicus with that tag |
| Include tag (all of) | Non-profit; Press | Adds amici with every listed tag |
| Include amicus | A10023 | Adds one amicus by ID |
| Include past outcome | Signed, in cases tagged Privacy | Adds amici who signed on related cases |
| Exclude tag | Corporation | Removes amici with that tag |
| Exclude amicus | A10044 | Removes one amicus |

Amici marked *Do not contact*, *Defunct* or *Merged* are always left out; the List says how many and why. Amici already listed for this case are flagged, not dropped.

**Picking contacts.** The List sheet has one row per amicus and one Use column per contact. The primary contact is ticked by default; you tick others or untick it. A row with no usable contact (none ticked, or every email marked invalid by the email check) is flagged.

```
Amicus ID | Name                  | Tags                       | Contact 1          Use | Contact 2           Use
A10023    | Free Press Alliance   | Non-profit; First Amendment| J. Smith (Dir.)     x  | K. Lee (Counsel)
A10117    | Prof. Jane Doe        | Academic; Individual       | Jane Doe (Self)     x  |
```

**Export** writes two new files and never touches an existing one:

- a templatemerge workbook whose Recipients rows are filled from the chosen contacts: To, CC (other chosen contacts, by default), First name, Last name, Title, Prefix, Organization, plus Amicus ID and Person ID columns for the round trip. The website and the Outlook macro both read it as they do today.
- a case sheet in your usual layout (headings in row 1, category rows above each group, one row per amicus) with ID columns, to use in place of the sheet you now start by hand. Its category rows come from a tag group of your choice.

Export also records a Listing for each amicus on the case with outcome *Contacted* (a setting can turn this off). Importing the case sheet back after the case updates the outcomes by ID.

## Supreme Court amicus history

The book can load, for a Supreme Court case, every amicus that filed, the side it supported and the lawyer who filed for it, then list the prior amici across a set of cases. Three layers of the Court’s own records reach back in turn: structured docket data since late 2017, plain docket pages from about the early 2000s, and the list of amici printed in each decided case in the U.S. Reports, back to the 1800s. The macro picks the best layer each case has, and every layer goes through the same review before anything is saved.

| Layer | Years | What it gives | Gaps |
| --- | --- | --- | --- |
| 1. Docket data ([example, 25-566](https://www.supremecourt.gov/RSS/Cases/JSON/25-566.json)) | Late 2017 on | Each amicus brief with date and PDF link; counsel per amicus with name, organization, email, phone | None for these years |
| 2. Docket pages ([example, 06-939](https://www.supremecourt.gov/docketfiles/06-939.htm)) | About the early 2000s to 2017 (start year to confirm) | Each amicus brief entry with date; counsel per amicus with name, firm and address, no email | No PDFs; joint briefs often appear only as “Name, et al.” |
| 3. U.S. Reports amici list, through [CourtListener](https://wiki.free.law/c/courtlistener/help/api/rest/v4/case-law) | 1800s to about 2018 | The printed paragraph naming each amicus, its counsel and the side urged (“urging reversal were filed for ... by ...”), taken from Harvard’s scanned case reports | Decided, argued cases only (no cert-stage briefs); scanned text needs careful parsing; needs a free CourtListener account key |
| Supreme Court Database | All decided cases | An issue-area code per case, used as case types | Whether it matches Oyez’s case types is to be confirmed (Oyez’s own data, [checked](https://api.oyez.org/cases/2019/18-1150), has no issue field) |
| Oyez and SCOTUSblog | SCOTUSblog from about 2007 | Case summary; brief PDFs | Stored as links you open; not downloaded by the macro, out of respect for the sites’ terms |

For cases on layers 1 or 2 the macro also reads layer 3 when it exists, because the printed list names every member of an “et al.” joint brief.

**What gets stored**

- Each Supreme Court case is a row in Cases with Kind *Supreme Court*, docket number, term, issue areas (as tags), decided date, and Oyez and SCOTUSblog links. Our own outreach cases have Kind *Outreach*.
- Each amicus filing is a Listing with Role *Filed amicus brief*, stage (cert or merits), side supported (petitioner, respondent, neither), filed date, brief PDF link and the counsel’s Person ID.
- Counsel are People rows at their law firm, and the firm is an Amici row with Kind *Law firm*. So “who filed for them” is a lookup, and firms that often file in an area can be found too. Firms are left out of outreach lists unless a rule includes them.

**How you use it**

1. On the *Supreme Court* sheet, type docket numbers, or pick an issue area and a term range.
2. The macro fetches each docket’s data (the same web call the ZeroBounce check uses), with a pause between requests set in Settings.
3. The amici and counsel go through the same match-and-review step as a sheet import: known amici are matched by name or counsel email, new ones are proposed, and you approve before anything is written.
4. A list rule *Include filers in cases* (by issue area, docket list or side supported) adds prior amici to an outreach list. The List shows how many briefs each filed, on which side, their last counsel, and our own past outreach to them with the outcome.

**Limits and safeguards.**

- Counsel and contact details from older cases are history, not current contacts. People found only in cases more than a set number of years old (default 5) get Status *Historical*: they show on profiles and in “who filed for them”, but lists never pick them as recipients.
- Layer 3 text is free prose from scanned pages, so the matcher proposes and you confirm. A line it can’t split cleanly into amici and counsel is shown whole for you to fix, never guessed.
- Cert-stage amici before 2000s docket pages, and cases decided without argument, aren’t in any layer; add those by hand or by importing a sheet.
- The side supported comes from “in support of petitioners” (layers 1 and 2) or “urging reversal / affirmance” (layer 3), mapped to petitioner or respondent, and is left blank when the wording doesn’t say.
- If the work PC’s network blocks any of these sites, that layer is fetched on the Mac and brought over as a file the macro imports.

## Email check hook and further features

**Email check hook.** Each People row has five columns that the planned ZeroBounce email check fills and nothing else writes: Email status (valid, invalid, catch-all, unknown), Reason, Score, Checked on, Checked by (provider). This matches the one-record-per-address result the email check design already keeps, so a check run inside a merge or on its own can write back to the book. List building then shows the status beside each contact and, by default, warns (not blocks) on invalid or unchecked addresses and on checks older than a set number of days. Changing a person’s email clears those five columns.

**Further features I’d propose.** Each is small on this data model; tell me which to keep for version 1.

| Feature | What it gives you | Proposed for |
| --- | --- | --- |
| Book check | Lists blank or repeated IDs, people pointing to missing amici, unknown tags, bad email formats, amici with no current contact | Version 1 |
| Do not contact, with reason | Keeps an amicus out of every list without deleting its history | Version 1 |
| Amicus profile report | One page per amicus: tags, people, every case with outcome | Version 1 |
| Track record | Times contacted vs times signed per amicus, shown on the List to help prioritise | Version 1 |
| Stale contact flag | Marks people whose Last confirmed date is older than a setting (default 2 years) | Version 1 |
| Adverse-party flag | Flags an amicus that was a party or opposing amicus in a case, so it isn’t approached by mistake | Later, if useful |
| Website pages | The same import review and list picking in the browser | Phase 2 |
| Use the book from the Outlook macro directly | Pick a saved list in the macro window instead of exporting first | Phase 3 |

## Rules, settings and testing

**Standing rules carried over from templatemerge**

- Every default is a row in the Settings table, and the list and export options can be changed per row: match threshold, category-row rule, stale-contact age, email warning level, CC vs separate emails, whether export records *Contacted*.
- Files you import from are opened read-only and never saved. Before every import or merge the tool copies the database file to a dated backup beside it.
- Exports always go to new files, so earlier exports and merge workbooks are never overwritten.
- No email is ever sent, and nothing leaves the work PC until you choose to move to the website.
- Logic lives in plain VBA modules tested against a fake store with shared data-file test cases; each fix starts with a failing case, and the suite stays green. Only the one database class talks to ADO.
- Decisions made while building go in docs/build-decisions.md under a contact book section.

**Editing by hand.** You can edit any record in Access (if installed) or in the amicus window. A new row left without an ID gets one at the next check, and the Book check reports anything it can’t make sense of rather than guessing.

**Size.** A few thousand amici and people is tiny for an Access file, whose limit is 2 GB; nothing here needs a database server until several people share it.

## Open questions

- Two or three sample past-amicus sheets, redacted if needed.
- One email per amicus with extra contacts in CC, or one email per contact.
- Whether a macro on the work PC can reach supremecourt.gov (the test macro will check, as it does for the Access engine).
- Where the database file should live: a local folder, or your work OneDrive (still private to you, and backed up).
- Which of the further features to keep for version 1.
