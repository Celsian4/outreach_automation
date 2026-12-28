# Outlook Template Merge

Mail merge that stops before sending. `templatemerge` takes one Outlook email
template and a workbook of recipients, and builds a folder of ready-to-send
emails (`.oft` or `.msg`), one per row. Whoever sends them opens each file in
Outlook and clicks Send.

* Shared attachments set once; swap one for every email by changing one cell.
* `{Field}` placeholders filled from each row.
* `[Section] … [/Section]` blocks with standard text that any row can replace
  or remove.
* Per-row To, CC, BCC, Subject, Attachments and even a whole different template.
* The program **never sends anything** and never leaves anything in Outlook's
  Drafts.

---

## Requirements

* Windows with **classic Outlook** installed and signed in. New Outlook can't
  be automated, so it won't work.
* Python 3.10 or later ([python.org](https://www.python.org/downloads/); tick
  "Add python.exe to PATH" when installing).

## Install

From this folder (the `templatemerge` folder), in a Command Prompt:

```
python -m pip install .
```

This installs the program and its two helpers (openpyxl and pywin32).

---

## Quick start

1. **Write the standard email in classic Outlook.** Subject, body, signature,
   images and the standard CC. Put fields like `{FirstName}` where personal
   details go, and wrap parts that might be tailored in `[Intro]` … `[/Intro]`.
   Save it with *File > Save As > Outlook Template (.oft)* (a `.msg` works too).
2. **Create the workbook once:**
   ```
   templatemerge new-workbook "C:\Mail\Spring\Merge.xlsx"
   ```
   This writes `Merge.xlsx`, a `Templates` folder and `Build.bat` beside it.
3. **Fill in the workbook** (tabs described below) and **save it**.
4. **Check:** `templatemerge check Merge.xlsx` lists every problem without
   writing anything.
5. **Build:** double-click `Build.bat` (or run `templatemerge build Merge.xlsx`).
   Emails go into a new folder such as `Output\2026-11-30 0951\`, with a
   `report.txt`.
6. **Hand the folder over** to whoever sends the emails.
7. **To swap an attachment or change wording,** edit the cell or template, save,
   and build again. Earlier folders are never touched.

---

## Template syntax

```
Subject: Spring program proposal for {Company}

Hi {FirstName},

[Intro]
I hope things are going well at {Company}.
[/Intro]

Attached is our proposal for the spring program...
```

**Fields — `{Name}`**

* Replaced by the Recipients column of the same name. Case and spaces in the
  header are ignored (`First Name` matches `{FirstName}`).
* Work in the subject and body, and inside text typed into section cells.
* Names use letters, digits, underscores and spaces (`{First Name}` and
  `{FirstName}` are the same field). For a literal brace type `{{` or `}}`.
* Fields also work inside a link's address (`https://site.com/?id={ID}`); the
  value is web-encoded there. A field can also be the whole address (a link to
  `{Website}`): its value is used as it is and must start with `http://`,
  `https://` or `mailto:`, or that row is skipped. After `mailto:` (a link to
  `mailto:{Email}`) the `@` is kept.
* The reserved columns can be used as fields too, e.g. `{To}`.
* Anything that looks like a broken marker — `{First-Name}`, `[\Intro]`,
  `[/ Intro]` — stops the build, so it can never reach a reader.

**Sections — `[Name]` … `[/Name]`**

* Wrap the standard text. A row's `Name` cell decides what happens:
  blank keeps the standard text, `(none)` removes the section, anything else
  replaces it.
* *Inline:* both markers in the same paragraph — only that stretch of text changes.
* *Whole paragraphs:* each marker on its own line — the replacement becomes
  paragraphs styled like the first standard paragraph. A blank line in the cell
  starts a new paragraph.
* A section may appear more than once; every copy gets the same text.
* Text in brackets with no closing marker, like `[1]` or `[sic]`, is left alone
  (with a warning, in case you forgot the `[/Name]`).

**Text typed in cells** comes out in the surrounding font and can use
`**bold**`, `*italic*` and `[link text](https://address)` (`http`, `https` and
`mailto` links). For anything richer, give that row its own template.

---

## Workbook reference

### Settings

| Setting | Example | Meaning |
| --- | --- | --- |
| Template | `Templates\Standard.oft` | The base email (.oft or .msg) |
| Output folder | `Output` | Each build goes into a new dated subfolder here |
| Output format | `same as template` | `same as template` (each email is saved as `.oft` or `.msg` like its template), `oft` or `msg` |
| File name | `{LastName} - {Company}` | Pattern for each file name; fields allowed. Default `{To}` |
| Template attachments | `keep` | `keep` (default) adds the template's own attachments to every email (the report names them); `drop` removes them |
| Blank fields | `skip row` | `skip row` (default) doesn't build a row with an empty field; `allow` fills it with nothing |
| Font | `same as template` | `same as template` (default) keeps the template's fonts; a font name such as `Calibri`, `Arial` or `Times New Roman` sets one font for the whole email (sizes, bold and colours are kept). On the website, the batch page's Font box replaces this setting for that batch |

Paths can be relative to the workbook's folder, so the whole setup can move as
one folder.

### Attachments

One file path per row under a `File` header. Every email gets every file listed.

### Recipients

One row per email. Fully blank rows are skipped.

**One override rule covers every per-row column:**

| You type | What happens |
| --- | --- |
| nothing | keep the standard |
| text | replace the standard |
| `+` text | add to the standard (To, CC, BCC, Attachments) |
| `(none)` | remove it (CC, BCC, Attachments, sections) |

| Column | The standard it overrides | Notes |
| --- | --- | --- |
| To | Template's To | Required: a row whose To ends up empty isn't built |
| CC, BCC | Template's CC and BCC | Addresses separated by `;` |
| Attachments | Files on the Attachments tab | File paths separated by `;`. Text without `+`, or `(none)`, also leaves out the template's own attachments |
| Subject | Template's subject | Fields allowed |
| Template | Template in Settings | A different .oft/.msg for this row |
| Font | Font in Settings (or the website's Font box) | A font name, or `same as template` to keep this row's template fonts |
| A `[Section]` name | The section's standard text | Fields and cell formatting allowed |
| A `{Field}` name | — | A blank follows the Blank fields setting |

---

## What stops a build

**Nothing is written** if the workbook can't be read, a template or a file on
the Attachments tab is missing, a template isn't in HTML format, uses a
`{Field}` with no column, or has broken section markers.

**A single row is skipped** (and listed in the report) if its To is empty, a
field it uses is blank (with *Blank fields = skip row*), a cell shows an Excel
error such as `#N/A`, a file in its Attachments cell is missing, or it has
tailored text for a section its template doesn't have (that text would
otherwise be lost). Every other row is still built. Columns no template uses
(notes, for example) just get one warning.

Recipients from the template stay exactly as you picked them in Outlook; only
the To, CC or BCC lines a row overrides are changed.

Exit codes: `0` all good, `1` errors (see the report), `2` couldn't run at all.

---

## Troubleshooting

* **"Classic Outlook is required…" / "Server execution failed"** — classic
  Outlook isn't installed, or New Outlook is the one that opens. Install or
  switch to classic Outlook. Run the program as the same Windows user as
  Outlook (not "as administrator" unless Outlook is too).
* **"A program is trying to access e-mail address information"** — Outlook's
  security prompt, shown when antivirus isn't recognised. Choose *Allow*, or ask
  IT to check Outlook's Programmatic Access setting.
* **"isn't in HTML format"** — open the template, choose *Format Text > HTML*,
  and save it again.
* **Changes in the workbook don't show up** — save the workbook first. The
  report's first line shows when the workbook was last saved.
* **ZIP codes or IDs lose leading zeros** — format those columns as *Text* in
  Excel before typing them (or use a `00000` number format).
* **Images arrive as attachments** — the file was opened in New Outlook, which
  only partly supports .oft files. Open it in classic Outlook.
* **A .msg sends from the wrong account** — use `oft`, which always opens as a
  fresh message from whoever opens it.

## Website

The same merge also runs as a private, sign-in-only website (the `webapp` folder beside this
one): upload the workbook,
templates and attachments, check or build, and download the emails as a zip. It runs on a
small VPS with Docker Compose behind Caddy (automatic HTTPS). To put it online, follow
[docs/web-setup.md](../docs/web-setup.md); afterwards run the "Website" checks in
[docs/smoke-test.md](docs/smoke-test.md). Accounts are managed on the server with
`python -m webapp.cli` (`add-user`, `reset-password`, `set-totp`, `remove-user`, `cleanup`).

## Outlook macro (VBA)

For a PC that can't run Python, the same merge runs as a macro inside classic Outlook, with a
small window (Check, Build, View emails, Stop, New workbook, Open output folder, Self-test) on a
Quick Access Toolbar button. Same template syntax, workbook tabs, Settings and report; nothing
is sent. **View emails** opens a viewer that pages through the batch just built: each email on
the left, and on the right the filled-in cells of the workbook row it came from. The viewer is
only in the macro. The code is in `vba/`; install it with
[docs/vba-install.md](docs/vba-install.md) and check it with
[docs/vba-smoke-test.md](docs/vba-smoke-test.md).

---

## For developers

This folder is a standalone package (`src/templatemerge`, tests in `tests/`). From it:

```
python -m pip install -e ".[dev]"
python -m pytest
```

(From the repository root, `python -m pip install -r requirements-dev.txt` and
`python -m pytest` run all three folders' tests.)

Only `src/templatemerge/outlook.py` talks to Outlook; everything else is plain
Python and is tested on any OS against `templatemerge.testing.fakes`. The design and the
implementation plan are in `docs/`.

The VBA port treats the Python engine as the reference: `scripts/export_vba_cases.py` writes
golden cases to `vba/tests/cases.txt` and `TM_Tests.RunGolden` replays them. On Linux,
`scripts/check_vba.sh [python]` (from this folder) regenerates the cases, runs pytest, and
replays them in headless LibreOffice (VBA-compatibility mode); in Outlook the window's
Self-test runs them plus the Excel checks. The same script runs the two windows' own code
(`vba/TMForm.txt`, `vba/TMViewForm.txt`) in LibreOffice against stand-in controls
(`scripts/vba_forms_for_lo.py`, `vba/lo-stubs/`).
