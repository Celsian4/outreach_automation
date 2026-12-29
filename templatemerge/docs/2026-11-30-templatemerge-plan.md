# Outlook Template Merge Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A Python command-line tool, `templatemerge`, that builds one ready-to-send Outlook .oft/.msg per spreadsheet row from a base template, with shared attachments, `{Field}` placeholders, tailorable `[Section]` blocks and per-row overrides.

**Architecture:** A pure-Python engine (workbook reader, override rules, HTML merge, row planning, build orchestration) that never imports Outlook code, plus one adapter module (`outlook.py`) that drives classic Outlook through pywin32. The engine is tested anywhere against a fake adapter; the adapter is unit-tested against mocked COM objects and smoke-tested on the user's Windows PC.

**Tech Stack:** Python 3.10+, openpyxl, pywin32 (Windows only), pytest. Standard library only for HTML handling (`re`, `html`).

**Spec:** "Outlook Template Merge – Design" (Claude Doc, https://claude.ai/artifact/AiqFuPZxtogQnig89jJbxt). Read it with the Claude Docs connector before starting.

## Global Constraints

- Never send email, never save to Outlook's Drafts: every Outlook item is closed with `Close(1)` (olDiscard) after `SaveAs`.
- Never modify the template, workbook or attachment files. Each build writes into a new folder `<Output folder>\YYYY-MM-DD HHMM\` (append ` (2)`, ` (3)` if it exists); earlier builds are never deleted or overwritten.
- `SaveAs` types: `.oft` → `2` (olTemplate); `.msg` → `9` (olMSGUnicode).
- Only `templatemerge/outlook.py` may import `win32com` / `pywintypes`, and only inside functions/methods so the package imports on Linux.
- Paths in the workbook are resolved relative to the workbook's folder unless absolute.
- Marker syntax: fields `{Name}`; sections `[Name]` … `[/Name]`; `{{` / `}}` are literal braces. Names: `[A-Za-z0-9_]+`, matched to column headers case-insensitively after stripping spaces.
- One override rule for per-row columns: blank → keep standard; text → replace; text starting with `+` → add (To, CC, BCC, Attachments only); `(none)` → remove (CC, BCC, Attachments, sections only). List separator `;`.
- Settings defaults: `File name` = `{To}`, `Template attachments` = `keep`, `Blank fields` = `skip row`.
- Templates must be HTML (`BodyFormat == 2`); RTF/plain templates stop the batch.
- Cell text formatting: `**bold**`, `*italic*`, `[text](url)` only; everything else is HTML-escaped plain text.
- Reserved Recipients columns (casefolded): `to`, `cc`, `bcc`, `subject`, `template`, `attachments`.

## Review Focus

1. **Placeholders split by Outlook's spell-check spans**, e.g. `{<span class=SpellE>FirstName</span>}` → must be found and filled exactly like `{FirstName}`; the span's tags are kept after the value. Test in Task 3.
2. **Marker paragraphs carrying Outlook cruft**, e.g. `<p class=MsoNormal>[Intro]<o:p></o:p></p>` → still treated as a marker on its own line; no empty paragraph left behind. Test in Task 4.
3. **Override and field values containing HTML-special characters** (`AT&T <Legal>`) → escaped, never interpreted as markup; values never re-scanned for markers except `{Field}`s inside section override text. Tests in Tasks 2 and 3.
4. **Two rows producing the same or an illegal file name** (`a/b: "x"`) → sanitized and de-duplicated with ` (2)`, with a warning. Test in Task 6.
5. **Workbook quirks**: headers with odd case/spaces, trailing fully-blank rows, numeric and date cells → matched/skipped/rendered as Excel displays them. Test in Task 5.

---

## File Structure

```
pyproject.toml                 package metadata, deps, console script
templatemerge/__init__.py
templatemerge/__main__.py      `python -m templatemerge` → cli.main()
templatemerge/model.py         dataclasses shared by every module
templatemerge/overrides.py     the one override rule (pure)
templatemerge/celltext.py      cell text → HTML (escape + light formatting)
templatemerge/merge.py         fields and sections in subject/HTML (pure)
templatemerge/workbook.py      read the workbook; write the starter workbook + Build.bat
templatemerge/rowplan.py       turn (batch, row, template) into a RowPlan or problems; file names
templatemerge/build.py         run_check / run_build orchestration and the report
templatemerge/outlook.py       ClassicOutlook adapter (pywin32)
templatemerge/cli.py           check / build / new-workbook
tests/fakes.py                 FakeOutlook adapter
tests/test_*.py                one file per module
README.md                      setup and day-to-day use
```

---

### Task 1: Project skeleton, model and override rule

**Files:**
- Create: `pyproject.toml`, `templatemerge/__init__.py`, `templatemerge/model.py`, `templatemerge/overrides.py`, `.gitignore`
- Test: `tests/test_overrides.py`

**Interfaces:**
- Produces (`model.py`):
  - `Settings(template: Path, output_folder: Path, output_format: Literal["oft","msg"], file_name: str = "{To}", template_attachments: Literal["keep","drop"] = "keep", blank_fields: Literal["skip row","allow"] = "skip row")` (frozen dataclass)
  - `Row(number: int, values: dict[str, str])` — `number` is the Excel row number; `values` keys are casefolded, space-stripped headers; blank cells are `""`.
  - `Batch(workbook: Path, saved_at: datetime, settings: Settings, attachments: list[Path], headers: list[str], rows: list[Row])`
  - `TemplateInfo(path: Path, subject: str, html: str, is_html: bool, to: list[str], cc: list[str], bcc: list[str], attachment_names: list[str])` — `attachment_names` excludes inline images.
  - `RowPlan(row: int, template: Path, to: list[str], cc: list[str], bcc: list[str], subject: str, html: str, attachments: list[Path], file_name: str)`
  - `Problem(level: Literal["error","warning"], message: str, row: int | None = None)`
  - `RESERVED: frozenset[str] = {"to","cc","bcc","subject","template","attachments"}`
  - `NONE_TOKEN = "(none)"`
- Produces (`overrides.py`):
  - `split_list(text: str) -> list[str]` — split on `;`, strip, drop empties.
  - `apply_list(standard: list[str], cell: str, *, allow_add: bool, allow_none: bool) -> list[str]` — raises `OverrideError(str)` when `+`/`(none)` is used where not allowed.
  - `section_action(cell: str) -> Literal["keep","remove","replace"]`

- [ ] **Step 1: Write `pyproject.toml`** — name `templatemerge`, `requires-python = ">=3.10"`, dependencies `openpyxl>=3.1`, `pywin32>=306; sys_platform == 'win32'`, optional `dev = ["pytest"]`, console script `templatemerge = "templatemerge.cli:main"`. `.gitignore`: `__pycache__/`, `*.egg-info/`, `.pytest_cache/`.

- [ ] **Step 2: Write the failing tests**

```python
from templatemerge.overrides import split_list, apply_list, section_action, OverrideError
import pytest

STD = ["a@x.com", "b@x.com"]

def test_split_list():
    assert split_list(" a@x.com; ;b@x.com ;") == ["a@x.com", "b@x.com"]

def test_blank_keeps_standard():
    assert apply_list(STD, "  ", allow_add=True, allow_none=True) == STD

def test_text_replaces():
    assert apply_list(STD, "c@x.com", allow_add=True, allow_none=True) == ["c@x.com"]

def test_plus_adds():
    assert apply_list(STD, "+ c@x.com; d@x.com", allow_add=True, allow_none=True) == STD + ["c@x.com", "d@x.com"]

def test_none_removes():
    assert apply_list(STD, "(none)", allow_add=True, allow_none=True) == []
    assert apply_list(STD, " (None) ", allow_add=True, allow_none=True) == []

def test_none_not_allowed_for_to():
    with pytest.raises(OverrideError):
        apply_list(STD, "(none)", allow_add=True, allow_none=False)

def test_section_action():
    assert section_action("") == "keep"
    assert section_action("(none)") == "remove"
    assert section_action("Great to see you") == "replace"
```

- [ ] **Step 3: Run** `python -m pytest tests/test_overrides.py -v` — Expected: FAIL (module not found).
- [ ] **Step 4: Implement `model.py` and `overrides.py`** per the Interfaces block. `(none)` matching is case-insensitive after strip.
- [ ] **Step 5: Run** `python -m pytest tests/test_overrides.py -v` — Expected: 7 passed.
- [ ] **Step 6: Commit** `git add -A && git commit -m "feat: project skeleton, model, override rule"`

---

### Task 2: Cell text to HTML

**Files:**
- Create: `templatemerge/celltext.py`
- Test: `tests/test_celltext.py`

**Interfaces:**
- Produces:
  - `cell_to_inline_html(text: str) -> str` — strip, escape with `html.escape(..., quote=True)`, then `**x**` → `<b>x</b>`, `*x*` → `<i>x</i>`, `[t](u)` → `<a href="u">t</a>` (only `http://`, `https://`, `mailto:` URLs; others stay literal), every `\n` → `<br>`.
  - `cell_to_paragraphs(text: str) -> list[str]` — split on blank lines, strip each, drop empties, each part through `cell_to_inline_html`.

- [ ] **Step 1: Write the failing tests**

```python
from templatemerge.celltext import cell_to_inline_html, cell_to_paragraphs

def test_escapes_special_characters():
    assert cell_to_inline_html('AT&T <Legal> "x"') == "AT&amp;T &lt;Legal&gt; &quot;x&quot;"

def test_bold_italic_link():
    assert cell_to_inline_html("**Hi** *there* [site](https://a.com/?q=1&r=2)") == \
        '<b>Hi</b> <i>there</i> <a href="https://a.com/?q=1&amp;r=2">site</a>'

def test_unsafe_link_left_as_text():
    assert cell_to_inline_html("[x](javascript:alert(1))") == "[x](javascript:alert(1))"

def test_inline_newline_is_br():
    assert cell_to_inline_html("a\nb") == "a<br>b"

def test_paragraphs_split_on_blank_lines():
    assert cell_to_paragraphs("one\ntwo\n\n three ") == ["one<br>two", "three"]

def test_braces_untouched():
    assert cell_to_inline_html("Hi {FirstName}") == "Hi {FirstName}"
```

- [ ] **Step 2: Run** `python -m pytest tests/test_celltext.py -v` — Expected: FAIL.
- [ ] **Step 3: Implement** in `templatemerge/celltext.py` (regexes applied after escaping; link URL is matched on the escaped text, so `&amp;` is already correct inside `href`).
- [ ] **Step 4: Run** — Expected: 6 passed.
- [ ] **Step 5: Commit** `git commit -am "feat: cell text formatting"` (add new files first).

---

### Task 3: Fields in subject and HTML, tolerant of Outlook's tags

**Files:**
- Create: `templatemerge/merge.py`
- Test: `tests/test_merge_fields.py`

**Interfaces:**
- Produces:
  - `class TemplateSyntaxError(ValueError)`
  - `find_fields(text: str, *, is_html: bool) -> set[str]` — casefolded names.
  - `fill_fields(text: str, values: dict[str, str], *, is_html: bool) -> str` — `values` keyed by casefolded name; HTML-escapes values when `is_html`; names missing from `values` are left in place (row planning reports them); `{{`/`}}` → `{`/`}`.
  - `visible_text(html: str) -> tuple[str, list[int]]` — text with tags removed and, for each visible character, its index in `html`. Used by Task 4 too.

Algorithm (not determined by the tests): build `visible_text`; regex-match `(?<!\{)\{([A-Za-z0-9_]+)\}(?!\})` on the visible text; map match start/end back to HTML offsets; replace the HTML span with the value **followed by every tag that lay inside the span** (so `{<span class=SpellE>FirstName</span>}` becomes `Jane<span class=SpellE></span>` and the HTML stays balanced). Process matches right-to-left. Do not look inside `<style>`, `<script>` or HTML comments (`<!-- -->`): treat their whole content as tags.

- [ ] **Step 1: Write the failing tests**

```python
from templatemerge.merge import find_fields, fill_fields

V = {"firstname": "Jane", "company": "AT&T"}

def test_plain_subject():
    assert fill_fields("Proposal for {Company}", V, is_html=False) == "Proposal for AT&T"

def test_html_escapes_value():
    assert fill_fields("<p>{Company}</p>", V, is_html=True) == "<p>AT&amp;T</p>"

def test_spellcheck_span_inside_placeholder():
    html = "<p>Hi {<span class=SpellE>FirstName</span>},</p>"
    assert find_fields(html, is_html=True) == {"firstname"}
    assert fill_fields(html, V, is_html=True) == "<p>Hi Jane<span class=SpellE></span>,</p>"

def test_case_insensitive_names():
    assert fill_fields("{FIRSTNAME}", V, is_html=False) == "Jane"

def test_literal_braces():
    assert fill_fields("{{x}} {FirstName}", V, is_html=False) == "{x} Jane"
    assert find_fields("{{x}}", is_html=False) == set()

def test_unknown_field_left_in_place():
    assert fill_fields("{Missing}", V, is_html=False) == "{Missing}"

def test_style_block_ignored():
    html = "<style>p {margin:0}</style><p>{FirstName}</p>"
    assert find_fields(html, is_html=True) == {"firstname"}
```

- [ ] **Step 2: Run** `python -m pytest tests/test_merge_fields.py -v` — Expected: FAIL.
- [ ] **Step 3: Implement** in `templatemerge/merge.py`.
- [ ] **Step 4: Run** — Expected: 7 passed.
- [ ] **Step 5: Commit** `git commit -m "feat: tag-tolerant field merge"`

---

### Task 4: Sections

**Files:**
- Modify: `templatemerge/merge.py`
- Test: `tests/test_merge_sections.py`

**Interfaces:**
- Consumes: `visible_text` (Task 3); `cell_to_inline_html`, `cell_to_paragraphs` (Task 2); `section_action` (Task 1).
- Produces:
  - `find_sections(html: str) -> set[str]` — casefolded; raises `TemplateSyntaxError` naming the marker for an unmatched start/end, a nested section, or a name used twice.
  - `apply_sections(html: str, cells: dict[str, str]) -> str` — `cells` maps casefolded section name → raw cell text (missing key = blank). Markers are always removed.

Rules (spec, "Template syntax"):
- Markers are found in the visible text (tag-tolerant, as in Task 3).
- **Paragraph form:** the start marker's enclosing `<p>`/`<div>` has no other visible text (whitespace and `&nbsp;` ignored), and likewise the end marker's. Then: `keep` → delete both marker paragraphs; `remove` → delete from the start marker paragraph's open tag through the end marker paragraph's close tag; `replace` → same span replaced by one paragraph per `cell_to_paragraphs(cell)` item, each wrapped in a copy of the opening tag of the first paragraph between the markers (or of the start marker's paragraph if none) and its matching close tag.
- **Inline form:** both markers in the same paragraph: `keep` → remove the two marker strings; `remove` → remove marker-to-marker; `replace` → marker-to-marker becomes `cell_to_inline_html(cell)`. Tags that lay inside a removed span are kept after the inserted text (as in Task 3).
- A start marker in one paragraph with text beside it and the end marker in another → `TemplateSyntaxError("[Intro] must either share a paragraph with [/Intro] or both sit on their own lines")`.

- [ ] **Step 1: Write the failing tests**

```python
import pytest
from templatemerge.merge import find_sections, apply_sections, TemplateSyntaxError

P = ('<p class=MsoNormal>Hi,</p>'
     '<p class=MsoNormal>[Intro]<o:p></o:p></p>'
     '<p class=MsoNormal style="margin:0">Standard intro.</p>'
     '<p class=MsoNormal>[/Intro]</p>'
     '<p class=MsoNormal>Bye</p>')

def test_find_sections():
    assert find_sections(P) == {"intro"}

def test_paragraph_keep_removes_marker_lines():
    assert apply_sections(P, {}) == ('<p class=MsoNormal>Hi,</p>'
        '<p class=MsoNormal style="margin:0">Standard intro.</p><p class=MsoNormal>Bye</p>')

def test_paragraph_remove():
    assert apply_sections(P, {"intro": "(none)"}) == '<p class=MsoNormal>Hi,</p><p class=MsoNormal>Bye</p>'

def test_paragraph_replace_copies_style_and_escapes():
    out = apply_sections(P, {"intro": "Great to see you at A&B.\n\nSecond **para**."})
    assert out == ('<p class=MsoNormal>Hi,</p>'
        '<p class=MsoNormal style="margin:0">Great to see you at A&amp;B.</p>'
        '<p class=MsoNormal style="margin:0">Second <b>para</b>.</p>'
        '<p class=MsoNormal>Bye</p>')

def test_inline_replace():
    html = "<p>Thanks [Why]for your interest[/Why].</p>"
    assert apply_sections(html, {"why": "for meeting with us"}) == "<p>Thanks for meeting with us.</p>"
    assert apply_sections(html, {}) == "<p>Thanks for your interest.</p>"

def test_unmatched_marker():
    with pytest.raises(TemplateSyntaxError, match=r"\[Intro\]"):
        find_sections("<p>[Intro]</p><p>text</p>")

def test_override_text_keeps_field_markers_for_later_fill():
    assert apply_sections("<p>[A]x[/A]</p>", {"a": "Hi {FirstName}"}) == "<p>Hi {FirstName}</p>"
```

- [ ] **Step 2: Run** `python -m pytest tests/test_merge_sections.py -v` — Expected: FAIL.
- [ ] **Step 3: Implement** in `templatemerge/merge.py`.
- [ ] **Step 4: Run** `python -m pytest -v` — Expected: all tests pass.
- [ ] **Step 5: Commit** `git commit -m "feat: tailorable sections"`

---

### Task 5: Workbook reader and starter workbook

**Files:**
- Create: `templatemerge/workbook.py`
- Test: `tests/test_workbook.py`

**Interfaces:**
- Consumes: `Settings`, `Row`, `Batch` (Task 1).
- Produces:
  - `class WorkbookError(ValueError)`
  - `read_workbook(path: Path) -> Batch` — tabs `Settings` (columns `Setting`, `Value`), `Attachments` (column `File`), `Recipients` (row 1 = headers). Setting names matched case-insensitively. `saved_at` = file mtime. Raises `WorkbookError` for a missing tab, missing `Template`/`Output folder` setting, `Output format` not `oft`/`msg`, `Template attachments` not `keep`/`drop`, `Blank fields` not `skip row`/`allow`, or a duplicate header.
  - `cell_text(cell) -> str` — how a cell becomes text (below).
  - `write_starter(path: Path) -> None` — writes the three tabs with headers, the four required settings filled with examples (`Templates\Standard.oft`, `Output`, `oft`, `{To}`) plus `Template attachments = keep` and `Blank fields = skip row`, Recipients headers `To, CC, BCC, Subject, Attachments, Template, FirstName`; writes `Build.bat` next to it. Refuses to overwrite an existing file (`WorkbookError`).

`cell_text` rules: `None` → `""`; `str` → as is (strip only surrounding whitespace); `bool` → `TRUE`/`FALSE`; `int`, or `float` with `.is_integer()` and number format `General` → `str(int(v))`; other floats → format per `number_format` when it is `0.00` (2 dp) or `0%`, else `repr`-free `str(v)`; `datetime`/`date` → `m/d/yyyy` or `mm/dd/yyyy` formats → `11/30/2026`, `mmmm d, yyyy` → `November 30, 2026`, `d-mmm-yy` → `30-Nov-26`, anything else → `2026-11-30`. Rows whose every value is blank are dropped. Headers keyed as `"".join(header.split()).casefold()` (all whitespace removed, so `" First Name "` matches `{FirstName}`).

`Build.bat` content (exact):
```
@echo off
cd /d "%~dp0"
python -m templatemerge build "<workbook file name>"
pause
```
(`build` runs the check first and stops on batch errors, so one command suffices.)

- [ ] **Step 1: Write the failing tests** (build workbooks with openpyxl in `tmp_path`)

```python
def test_reads_settings_attachments_rows(tmp_path):  # paths resolved against tmp_path
    b = read_workbook(make_wb(tmp_path, settings={"Template": "t.oft", "Output folder": "Out", "Output format": "MSG"},
                              files=["a.pdf"], headers=[" First Name ", "TO"], rows=[["Jane", "j@x.com"], [None, None]]))
    assert b.settings.template == tmp_path / "t.oft"
    assert b.settings.output_format == "msg"
    assert b.settings.template_attachments == "keep" and b.settings.blank_fields == "skip row"
    assert b.attachments == [tmp_path / "a.pdf"]
    assert [r.values for r in b.rows] == [{"firstname": "Jane", "to": "j@x.com"}]
    assert b.rows[0].number == 2

def test_cell_text_numbers_and_dates(tmp_path): ...  # 2134 int → "2134"; 12.5 with "0.00" → "12.50";
                                                     # date with "mmmm d, yyyy" → "November 30, 2026"; with "yyyy-mm-dd" → "2026-11-30"
def test_bad_output_format(tmp_path): ...            # "pdf" → WorkbookError mentioning "Output format"
def test_duplicate_header(tmp_path): ...             # "Name" and "name " → WorkbookError
def test_starter_round_trips(tmp_path):
    p = tmp_path / "Merge.xlsx"; write_starter(p)
    b = read_workbook(p); assert b.settings.file_name == "{To}" and b.rows == []
    assert (tmp_path / "Build.bat").read_text().splitlines()[2] == 'python -m templatemerge build "Merge.xlsx"'
```
(`make_wb` is a small helper in the test file.)

- [ ] **Step 2: Run** `python -m pytest tests/test_workbook.py -v` — Expected: FAIL.
- [ ] **Step 3: Implement** `templatemerge/workbook.py`.
- [ ] **Step 4: Run** — Expected: 5 passed.
- [ ] **Step 5: Commit** `git commit -m "feat: workbook reader and starter"`

---

### Task 6: Row planning and file names

**Files:**
- Create: `templatemerge/rowplan.py`
- Test: `tests/test_rowplan.py`

**Interfaces:**
- Consumes: Tasks 1–5.
- Produces:
  - `template_problems(info: TemplateInfo, headers: list[str]) -> list[Problem]` — batch-level errors: not HTML; `TemplateSyntaxError` from `find_sections`; a used field with no column; a name that is both a field and a section.
  - `plan_row(batch: Batch, row: Row, info: TemplateInfo) -> tuple[RowPlan | None, list[Problem]]`
  - `make_file_name(pattern: str, values: dict[str, str], taken: set[str]) -> tuple[str, Problem | None]` — no extension; adds result to `taken` (casefolded).

`plan_row` order and rules:
1. `fields = find_fields(info.subject, is_html=False) | find_fields(info.html, is_html=True)`; `sections = find_sections(info.html)`.
2. Every non-reserved header that is in neither set → warning `Column "<header>" matches no field or section in <template name>` (returned with `row=None`; `build` de-duplicates).
3. Row: `to = apply_list(info.to, cell "to", allow_add=True, allow_none=False)`; empty → error "To is empty". `cc`, `bcc`, `attachments` with `allow_add=True, allow_none=True`; attachment paths resolved against the workbook folder; standard attachments = `batch.attachments`; any missing file → row error naming it. `OverrideError` → row error.
4. Blank field values: `blank_fields == "skip row"` → row error listing them; `allow` → `""`.
5. A section cell with text for a section the template doesn't have → row error.
6. `html = fill_fields(apply_sections(info.html, cells), values, is_html=True)`; `subject = fill_fields(cell "subject" or info.subject, values, is_html=False)` (reserved columns are also available as fields, so `{To}` works in the file name).
7. Safety net: if `find_fields` still finds a known field name, or the visible text still contains `[name]`/`[/name]` for a known section, in subject or html → row error "Leftover marker".
8. `file_name` from `batch.settings.file_name` via `make_file_name`.
Any row error → `(None, problems)`.

`make_file_name`: fill fields (plain); replace each of `<>:"/\|?*` and control chars with `_`; collapse whitespace; strip trailing dots/spaces; cut to 120 chars; empty → `Row <n>` is the caller's fallback (pass it as the pattern); duplicate (casefold) → append ` (2)`, ` (3)` … and return a warning `File name "<x>" used twice; saved as "<x> (2)"`.

- [ ] **Step 1: Write the failing tests** (use a `TemplateInfo` with subject `"Proposal for {Company}"`, html `'<p>Hi {FirstName},</p><p>[Intro]</p><p>Std.</p><p>[/Intro]</p>'`, `cc=["team@us.com"]`, and a `Batch` built in-test)

```python
def test_happy_path(): plan, probs = plan_row(batch, row(to="j@x.com", firstname="Jane", company="ACME"), info)
    # plan.subject == "Proposal for ACME"; plan.html == "<p>Hi Jane,</p><p>Std.</p>"; plan.cc == ["team@us.com"]
    # plan.attachments == batch.attachments; probs == []
def test_section_override_with_field(): intro="Hi again {FirstName}" → plan.html == "<p>Hi Jane,</p><p>Hi again Jane</p>"
def test_cc_plus_and_none(): cc="+ boss@us.com" → ["team@us.com","boss@us.com"]; cc="(none)" → []
def test_attachments_plus_missing_file(): attachments="+ missing.pdf" → plan None, error mentions "missing.pdf"
def test_blank_field_skip_and_allow(): firstname="" → error mentioning "FirstName"; with blank_fields="allow" → "<p>Hi ,</p>..."
def test_empty_to(): to="" and info.to == [] → error "To is empty"
def test_section_cell_for_missing_section(): row has column "outro" not in template → row error
def test_template_problems(): field "{Company}" with no column → error; rtf template (is_html False) → error
def test_file_names():
    taken = set()
    assert make_file_name('{Name}', {"name": 'a/b: "x"'}, taken) == ("a_b_ _x_", None)
    name, warn = make_file_name('{Name}', {"name": 'A/B: "X"'}, taken)
    assert name == "A_B_ _X_ (2)" and warn.level == "warning"
```

- [ ] **Step 2: Run** `python -m pytest tests/test_rowplan.py -v` — Expected: FAIL.
- [ ] **Step 3: Implement** `templatemerge/rowplan.py`.
- [ ] **Step 4: Run** `python -m pytest -v` — Expected: all pass.
- [ ] **Step 5: Commit** `git commit -m "feat: row planning and file names"`

---

### Task 7: Build orchestration, report and fake adapter

**Files:**
- Create: `templatemerge/build.py`, `tests/fakes.py`
- Test: `tests/test_build.py`

**Interfaces:**
- Consumes: Tasks 1–6.
- Produces:
  - `class OutlookAdapter(Protocol)`: `read_template(path: Path) -> TemplateInfo`; `build(plan: RowPlan, out_path: Path, fmt: str, drop_template_attachments: bool) -> list[str]` (returns names of template attachments it removed).
  - `Report(workbook: Path, saved_at: datetime, problems: list[Problem], built: list[Path], folder: Path | None)` with `ok: bool` (no errors that stopped the batch) and `to_text() -> str`.
  - `run_check(workbook: Path, adapter: OutlookAdapter) -> Report`
  - `run_build(workbook: Path, adapter: OutlookAdapter, now: datetime) -> Report`
- `tests/fakes.py`: `FakeOutlook(templates: dict[Path, TemplateInfo])` records `build` calls and writes a small text file to `out_path` so tests can see it.

Behavior:
- Read workbook (`WorkbookError` → batch error). Batch errors also for: missing template file (settings or any row's `Template`), missing Attachments-tab file, `template_problems` for each distinct template (read each once via `adapter.read_template`; an exception from it → batch error "Couldn't open <file> in Outlook: <msg>").
- Any batch error → stop; `run_build` writes nothing and creates no folder.
- Otherwise plan every row; `run_check` stops there. `run_build` creates the dated folder (Global Constraints), then for each successful plan calls `adapter.build(plan, folder / f"{plan.file_name}.{fmt}", fmt, settings.template_attachments == "drop")`; a returned non-empty list → one warning per template ("Removed attachment … from <template>"), de-duplicated. An exception from `adapter.build` → row error, continue.
- Write `report.txt` (UTF-8) into the folder with `to_text()`.
- `to_text()` first line: `Workbook: <name> (saved <YYYY-MM-DD HH:MM>)`; then `Built N of M emails into <folder>`; then `Errors:` and `Warnings:` sections, each line `Row <n>: <message>` or `<message>` when `row is None`.

- [ ] **Step 1: Write the failing tests** (workbook written with openpyxl into `tmp_path`, templates/attachments as empty files)

```python
def test_build_writes_folder_files_and_report(tmp_path): # 2 good rows
    r = run_build(wb, fake, now=datetime(2026, 11, 30, 9, 51))
    assert r.folder == tmp_path / "Output" / "2026-11-30 0951"
    assert sorted(p.name for p in r.built) == ["a@x.com.oft", "b@x.com.oft"]
    assert (r.folder / "report.txt").read_text(encoding="utf-8").startswith("Workbook: Merge.xlsx")
def test_second_build_same_minute_gets_suffix(tmp_path): # → "2026-11-30 0951 (2)"; first folder untouched
def test_missing_attachment_stops_batch(tmp_path): # r.ok is False, r.folder is None, fake.calls == []
def test_bad_row_skipped_others_built(tmp_path): # one row with blank To → 1 built, 1 error with row number
def test_check_writes_nothing(tmp_path): # run_check → no Output folder exists
def test_drop_warning_deduplicated(tmp_path): # fake returns ["old.pdf"] for each row, setting drop → exactly one warning
```

- [ ] **Step 2: Run** `python -m pytest tests/test_build.py -v` — Expected: FAIL.
- [ ] **Step 3: Implement** `templatemerge/build.py` and `tests/fakes.py`.
- [ ] **Step 4: Run** `python -m pytest -v` — Expected: all pass.
- [ ] **Step 5: Commit** `git commit -m "feat: build orchestration and report"`

---

### Task 8: Classic Outlook adapter

**Files:**
- Create: `templatemerge/outlook.py`
- Test: `tests/test_outlook.py` (mocked COM; runs on Linux)

**Interfaces:**
- Consumes: `TemplateInfo`, `RowPlan` (Task 1); `OutlookAdapter` protocol (Task 7).
- Produces: `class OutlookNotAvailable(RuntimeError)`; `class ClassicOutlook` implementing `OutlookAdapter`, constructor `ClassicOutlook(app=None)` — `app=None` → `win32com.client.Dispatch("Outlook.Application")` inside `__init__`; a `pywintypes.com_error` there → `OutlookNotAvailable("Classic Outlook is required and couldn't be started. New Outlook can't be automated.")`.

COM details (pin these):
- Open: `item = app.CreateItemFromTemplate(str(path))`; if that raises for a `.msg`, fall back to `app.Session.OpenSharedItem(str(path))`.
- `read_template`: `subject=item.Subject`, `html=item.HTMLBody`, `is_html = item.BodyFormat == 2`, `to/cc/bcc = split_list(item.To/CC/BCC)`, `attachment_names` = `att.FileName` for attachments that are **not** inline; then `item.Close(1)`.
- Inline test: `att.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F")` (content ID) non-empty, or `...0x7FFE000B` (hidden) true → inline. Treat a raised error from either read as "not set".
- `build`: open template; if `drop_template_attachments`, delete non-inline attachments iterating indexes from `Count` down to `1` (`item.Attachments.Item(i).Delete()`), collecting names; set `item.To/CC/BCC = "; ".join(...)`, `item.Subject`, `item.HTMLBody = plan.html`; `item.Attachments.Add(str(p))` for each; `item.SaveAs(str(out_path), 2 if fmt == "oft" else 9)`; always `item.Close(1)` in `finally`.

- [ ] **Step 1: Write the failing tests** with `unittest.mock.MagicMock` as `app`:

```python
def test_build_sets_fields_saves_and_discards(tmp_path):
    app, item = fake_app(attachments=[att("logo.png", cid="img1"), att("old.pdf")])
    removed = ClassicOutlook(app).build(plan, tmp_path / "x.msg", "msg", drop_template_attachments=True)
    assert removed == ["old.pdf"]
    assert item.To == "j@x.com" and item.CC == "a@us.com; b@us.com" and item.HTMLBody == plan.html
    item.Attachments.Add.assert_called_once_with(str(plan.attachments[0]))
    item.SaveAs.assert_called_once_with(str(tmp_path / "x.msg"), 9)
    item.Close.assert_called_once_with(1)
def test_keep_template_attachments_deletes_nothing(): # removed == [], no Delete() calls
def test_close_called_even_when_save_fails(): # SaveAs raises → exception propagates, Close(1) still called
def test_read_template_excludes_inline_images(): # attachment_names == ["old.pdf"], is_html True for BodyFormat 2
def test_oft_uses_type_2(): # SaveAs(..., 2)
```

- [ ] **Step 2: Run** `python -m pytest tests/test_outlook.py -v` — Expected: FAIL.
- [ ] **Step 3: Implement** `templatemerge/outlook.py` (imports of `win32com.client`/`pywintypes` inside functions only).
- [ ] **Step 4: Run** `python -m pytest -v` — Expected: all pass; `python -c "import templatemerge.outlook"` works on Linux.
- [ ] **Step 5: Commit** `git commit -m "feat: classic Outlook adapter"`

---

### Task 9: Command line, README

**Files:**
- Create: `templatemerge/cli.py`, `templatemerge/__main__.py`, `README.md`
- Test: `tests/test_cli.py`

**Interfaces:**
- Consumes: `run_check`, `run_build`, `Report` (Task 7); `write_starter`, `WorkbookError` (Task 5); `ClassicOutlook`, `OutlookNotAvailable` (Task 8).
- Produces: `main(argv: list[str] | None = None, adapter_factory: Callable[[], OutlookAdapter] = ClassicOutlook) -> int`.

Commands: `templatemerge new-workbook <path>` (default `Merge.xlsx`), `templatemerge check <workbook>`, `templatemerge build <workbook>`. Print `report.to_text()`. Exit code `0` if the batch ran and no row errors, `1` if any error, `2` for `OutlookNotAvailable` / usage errors (print its message, no traceback). `new-workbook` doesn't need Outlook.

README sections: Requirements (Windows, classic Outlook, Python 3.10+), Install (`pip install .` from the folder), Quick start (the seven steps from the spec's "How you use it"), Template syntax, Workbook reference (override rule table), Troubleshooting (security prompt, "Server execution failed", save the workbook first, format ZIP-code-like columns as Text).

- [ ] **Step 1: Write the failing tests**

```python
def test_new_workbook(tmp_path): assert main(["new-workbook", str(tmp_path / "M.xlsx")]) == 0 and (tmp_path / "Build.bat").exists()
def test_build_uses_adapter_and_returns_0(tmp_path, capsys): # good workbook + FakeOutlook → 0, stdout contains "Built 2 of 2"
def test_row_error_returns_1(tmp_path): ...
def test_outlook_missing_returns_2(tmp_path, capsys):
    def boom(): raise OutlookNotAvailable("Classic Outlook is required")
    assert main(["check", str(wb)], adapter_factory=boom) == 2
    assert "Classic Outlook is required" in capsys.readouterr().out
```

- [ ] **Step 2: Run** `python -m pytest tests/test_cli.py -v` — Expected: FAIL.
- [ ] **Step 3: Implement** `cli.py` (argparse), `__main__.py`, write `README.md`.
- [ ] **Step 4: Run** `python -m pytest -v` — Expected: all pass. Also `python -m templatemerge --help` prints the three commands.
- [ ] **Step 5: Commit** `git commit -m "feat: command line and README"`

---

### Task 10: Smoke test on Windows (user's PC)

No code beyond a fixture; this verifies what can't run in the dev environment.

**Files:**
- Create: `tests/fixtures/outlook_real.html` (from the user), `tests/test_real_html.py`

- [ ] **Step 1:** User creates `Standard.oft` in classic Outlook with `{FirstName}`, `{Company}`, an `[Intro]` paragraph section, an inline `[Why]` section, a signature image and a CC; runs `python -c "import win32com.client as w; i=w.Dispatch('Outlook.Application').CreateItemFromTemplate(r'<path>'); open('outlook_real.html','w',encoding='utf-8').write(i.HTMLBody); i.Close(1)"` and sends the file back.
- [ ] **Step 2: Add `test_real_html.py`**: `find_fields` == `{"firstname","company"}`, `find_sections` == `{"intro","why"}`, and after `apply_sections` + `fill_fields` no `{`/`[Intro` remains in `visible_text` and `html.count("<p") ` equals the original count minus 2 (marker paragraphs). Fix `merge.py` until it passes; commit.
- [ ] **Step 3:** User runs `templatemerge new-workbook`, fills two rows (one with an `Intro` override and `+` CC, one with `Attachments = (none)`), runs `Build.bat` for `oft`, then again with `Output format = msg`. Expected: two folders, 2 emails each, report with no errors; the signature image shows inline; nothing in Drafts.
- [ ] **Step 4:** User's boss opens one `.oft` and one `.msg` in classic Outlook and sends each to the user. Expected: both arrive **from the boss's account** with attachments and formatting intact. If the `.msg` comes from the wrong account, record it in the README's Troubleshooting and recommend `oft`.
