# Contact book

A permanent, local database of amici (organizations and individuals), their people, tags and case
history. It imports past-amicus sheets, finds and merges duplicates, keeps an outreach list for each
case, writes that list as a sheet for attorneys and reads their edits back, and generates the draft
emails with TemplateMerge. It runs in classic Outlook's macro project on the work PC, beside
TemplateMerge, over an Access database file. Nothing needs installing, and it never sends email.

- [Install](docs/install.md), [first run](docs/smoke-test.md), [PC check](docs/pc-check.md)
- [Design](docs/2026-12-23-contactbook-design.md), [plan](docs/2026-12-23-contactbook-plan.md),
  [the move into Outlook](docs/2026-12-28-outlook-move.md),
  [attorney sheets and emails: design](docs/2026-12-25-amicus-system-design.md) and
  [plan](docs/2026-12-25-amicus-system-plan.md),
  rulings in [build decisions](../docs/build-decisions.md) under "Contact book"

**This repository is public. Never commit a real contact sheet, book or export.**

| In `vba/` | |
| --- | --- |
| `CBHome.txt`, `CB_Start`, `CB_Main` | The window with the buttons, the macro that opens it, and what each button does |
| `CBForm.txt` | The search-and-edit window |
| `CBGenerate.txt` | The window that makes email sheets and drafts |
| `CB_Ask` | Every question and file picker |
| `CB_Screens`, `CBSheetsFile` | The sheets you review, in a plain workbook beside the database |
| `CB_Flow`, `CB_Edit` | What each button and the window do, without the screen |
| `CB_Import`, `CB_Propose`, `CB_Apply`, `CBMatcher` | Reading a sheet, proposing, saving |
| `CBFinder` | The search as you type |
| `CB_People` | Merging two people, detail by detail |
| `CB_Merge`, `CB_Lists`, `CB_Reports` | Duplicates, each case's list, checks |
| `CB_Sheets`, `CB_Compare`, `CB_Changes` | The attorney sheet and the record of each sheet written; what changed on one that came back; saving that |
| `CB_Generate` | The email sheet for a template, the next one from the last, checking and building the drafts |
| `CB_Schema`, `CB_Text`, `CBGrid` | Tables and settings, names and emails, a sheet in memory |
| `CBAdoStore`, `CB_Excel` | The database; reading and writing other workbooks |
| `CB_PcCheck` | A two-minute check of what the work PC allows; works on its own |

`TM_Util`, `TM_Excel`, `TM_Win`, `TM_Look`, `TMMap`, `TMSb`, the merge engine and the email viewer come from [TemplateMerge](../templatemerge), which
sits in the same Outlook project.

Tests: `scripts/check_vba.sh` (needs LibreOffice, about six minutes). `scripts/package.sh OUT.zip`
collects the files for the PC. LibreOffice only stands in for Outlook and Excel and there is no Access
engine here, so the window's **Self-test** on the PC has the last word.
