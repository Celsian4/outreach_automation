# Outlook Template Merge – Design (repository copy)

The approved design lives in the user's Claude Doc "Outlook Template Merge – Design"
(https://claude.ai/artifact/AiqFuPZxtogQnig89jJbxt). This copy records its requirements
so reviewers can work from the repository.

## Why and what
A Python program takes one Outlook email template and a spreadsheet of recipients and
builds a folder of ready-to-send emails (.oft/.msg), one per person, which the user's boss
opens and sends from Outlook. Mail merge that stops before sending. Shared attachments set
once and swapped for all by changing one cell and rebuilding; tailored sections for people
with a history or specific organization contacts; real Outlook files. The core must be
reusable by a future desktop app.

**Design principle (user's):** don't assume people won't need a feature or customization.
Every default the program applies can be changed, in Settings for the whole batch or in a
row for one email.

## Goals
- One command builds the whole batch from the template and workbook.
- Swapping a shared attachment = edit one cell, rebuild.
- `{Field}` placeholders in subject and body filled from each row.
- Tailorable sections keep standard text; any row can override or remove them; any row can
  use its own template (full rewrite).
- To, CC, BCC, Subject and attachments settable per row with one override rule.
- Read templates from and write emails to both .oft and .msg.
- Engine separate from the command line.

## Non-goals (first version)
Sending email; a windowed app; New Outlook or Mac; editing already-built emails (any change
means a rebuild).

## Anti-goals (failures even if it technically works)
- An email reaches the boss with a leftover `{Placeholder}` or `[Section]` marker.
- One person's tailored text ends up in someone else's email.
- An email goes out with a missing or outdated attachment and nobody was warned.
- The program changes the template, workbook or attachment files.
- Anything gets sent, or left behind in Outlook's Drafts folder.

## Constraints
Windows + classic Outlook via COM (pywin32); Python 3.10+, pywin32, openpyxl; data from a
saved .xlsx; templates designed in Outlook (formatting, signature, inline images); the boss
should open files in classic Outlook; Outlook can't run in the dev environment.

## How it's used
1. Write the standard email in classic Outlook with fields and `[Intro]`…`[/Intro]`; save .oft/.msg.
2. `templatemerge new-workbook` writes a starter workbook (Settings, Attachments, Recipients).
3. Fill in the workbook; save.
4. `templatemerge check` lists every problem without writing files.
5. `templatemerge build` writes a new dated folder of emails plus a short report.
6. Hand the folder over. 7. To change anything, edit and build again; earlier folders untouched.
A `Build.bat` next to the workbook runs check+build on double-click.

## Template syntax
- Fields `{Name}`: replaced by the Recipients column of the same name (case and surrounding
  spaces in the header ignored). Work in subject and body, including inside section text and
  override text. Names: letters, digits, underscores. `{{` / `}}` give literal braces.
- Sections `[Name]` … `[/Name]` wrap standard text. Row's `Name` cell: text replaces
  everything between the markers; blank keeps the standard; `(none)` removes the section.
  Markers are always removed. Inline (both markers in one paragraph) swaps just that text;
  whole paragraphs (each marker on its own line) become paragraphs styled like the first
  standard paragraph; a blank line in the cell starts a new paragraph, a single line break
  stays a line break. Sections live in the body only and can't be nested.
- Text typed in cells comes out in the surrounding font and can mark `**bold**`, `*italic*`,
  `[link text](address)`. Anything richer needs a full-rewrite template.

## Workbook
Paths may be relative to the workbook's folder.

Settings: Template (base .oft/.msg); Output folder (each build in a new dated subfolder);
Output format `oft`|`msg`; File name pattern (fields allowed, default `{To}`);
Template attachments `keep` (default, adds the template's own attachments to every email) |
`drop` (removes them); Blank fields `skip row` (default, row not built) | `allow` (filled with nothing).

Attachments: one path per row in a `File` column; every email gets every file, in order.

Recipients: one row per email; fully blank rows skipped. One override rule for every per-row
column: blank keeps the standard; text replaces it; text starting with `+` adds to it (To, CC,
BCC, Attachments); `(none)` removes it (CC, BCC, Attachments, sections).

| Column | Standard it overrides | Notes |
| --- | --- | --- |
| To | Template's To | Required: a row whose To ends up empty isn't built |
| CC, BCC | Template's CC/BCC | `;`-separated |
| Attachments | Attachments tab files | `;`-separated paths |
| Subject | Template's subject | Fields allowed |
| Template | Template in Settings | Full rewrite for this row |
| `[Section]` name | Section's standard text | Fields and cell formatting allowed |
| `{Field}` name | None | Blank follows the Blank fields setting |

A column matching neither a field nor a section gets a warning (probably a typo). A name used
as both a field and a section stops the build.

## Build rules
Batch-level problems stop it before any file is written; row problems skip just that row; all
are listed in the report.

Whole batch stops if: a template (Settings or any row's) is missing, won't open in Outlook, or
isn't HTML; any Attachments-tab file is missing; a template uses a `{Field}` with no column or
has an unmatched `[Section]` marker; a setting is invalid.

A row is skipped if: To ends up empty, a field is blank while Blank fields = skip row, or a
file in the row's Attachments cell is missing; the row has text for a section its template
doesn't have; after merging any known `{Field}` or section marker remains (safety net).

For each email: open the row's template as a new unsaved item; keep the template's own
attachments by default (drop = remove them, keeping inline images, with a warning naming each);
add the row's attachments; set To/CC/BCC/Subject per the override rules; fill sections then
fields; save as .oft or .msg (Unicode) in the batch folder; close the item with discard.

Output: new folder `Output\YYYY-MM-DD HHMM\` with the emails and `report.txt` (what was built,
warnings, skipped rows). Duplicate file names become `Name (2)` with a warning. Earlier builds
never deleted or overwritten. Nothing sent or saved to Drafts.

## Risks noted for the builder
Outlook splits placeholders with spell-check spans; paragraph sections must leave HTML valid;
inline images are hidden attachments tied by content ID; check that a .msg sends from the
boss's account; CreateItemFromTemplate with .msg (fallback OpenSharedItem); Outlook security
prompts when reading address fields; "Server execution failed" when only New Outlook exists;
the program reads the last saved workbook and prints its saved time.
