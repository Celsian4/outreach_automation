# Contact book

A permanent, local database of amici (organizations and individuals), their people, tags and case
history. It imports past-amicus sheets, finds and merges duplicates, and builds outreach lists
that TemplateMerge reads. It runs in classic Outlook's macro project on the work PC, beside
TemplateMerge, over an Access database file. Nothing needs installing, and it never sends email.

- [Install](docs/install.md), [first run](docs/smoke-test.md), [PC check](docs/pc-check.md)
- [Design](docs/2026-12-23-contactbook-design.md), [plan](docs/2026-12-23-contactbook-plan.md),
  [the move into Outlook](docs/2026-12-28-outlook-move.md),
  rulings in [build decisions](../docs/build-decisions.md) under "Contact book"

**This repository is public. Never commit a real contact sheet, book or export.**

| In `vba/` | |
| --- | --- |
| `CBHome.txt`, `CB_Start`, `CB_Main` | The window with the buttons, the macro that opens it, and what each button does |
| `CBForm.txt` | The search-and-edit window |
| `CB_Ask` | Every question and file picker |
| `CB_Screens`, `CBSheetsFile` | The sheets you review, in a plain workbook beside the database |
| `CB_Flow`, `CB_Edit` | What each button and the window do, without the screen |
| `CB_Import`, `CB_Propose`, `CB_Apply`, `CBMatcher` | Reading a sheet, proposing, saving |
| `CBFinder` | The search as you type |
| `CB_People` | Merging two people, detail by detail |
| `CB_Merge`, `CB_Lists`, `CB_Reports` | Duplicates, lists and exports, checks |
| `CB_Schema`, `CB_Text`, `CBGrid` | Tables and settings, names and emails, a sheet in memory |
| `CBAdoStore`, `CB_Excel` | The database; reading and writing other workbooks |
| `CB_PcCheck` | A two-minute check of what the work PC allows; works on its own |

`TM_Util`, `TM_Excel`, `TM_Win`, `TMMap` and `TMSb` come from [TemplateMerge](../templatemerge), which
sits in the same Outlook project.

Tests: `scripts/check_vba.sh` (needs LibreOffice, about a minute). `scripts/package.sh OUT.zip`
collects the files for the PC. LibreOffice only stands in for Outlook and Excel and there is no Access
engine here, so the window's **Self-test** on the PC has the last word.
