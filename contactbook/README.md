# Contact book

A permanent, local database of amici (organizations and individuals), their people, tags and case
history. It imports past-amicus sheets, finds and merges duplicates, and builds outreach lists
that TemplateMerge reads. It runs in Excel on the work PC over an Access database file, with
nothing to install, and never sends email.

- [Install](docs/install.md), [first run](docs/smoke-test.md), [PC check](docs/pc-check.md)
- [Design](docs/2026-12-23-contactbook-design.md), [plan](docs/2026-12-23-contactbook-plan.md),
  rulings in [build decisions](../docs/build-decisions.md) under "Contact book"

**This repository is public. Never commit a real contact sheet, book or export.**

| In `vba/` | |
| --- | --- |
| `CB_Main`, `CB_Start`, `CBForm.txt` | Buttons and the window |
| `CB_Flow`, `CB_Edit` | What each button and the window do, without the screen |
| `CB_Import`, `CB_Propose`, `CB_Apply`, `CBMatcher` | Reading a sheet, proposing, saving |
| `CB_Merge`, `CB_Lists`, `CB_Reports` | Duplicates, lists and exports, checks |
| `CB_Schema`, `CB_Text`, `CBGrid` | Tables and settings, names and emails, a sheet in memory |
| `CBAdoStore`, `CB_Excel` | The only modules that touch the database and workbooks |
| `CB_PcCheck`, `CB_OutlookCheck` | One-minute checks of what the work PC allows; each works on its own |

Tests: `scripts/check_vba.sh` (needs LibreOffice, about 20 seconds). `scripts/package.sh OUT.zip`
collects the files for the PC. LibreOffice only stands in for Excel and there is no Access engine
here, so `ContactBookSelfTest` on the PC has the last word.
