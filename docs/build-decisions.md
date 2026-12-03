# Build decisions (rulings, review fixes, deferred minors)
Setup: Ruling: work on branch feature/templatemerge in the fresh repo instead of a git worktree — repo was created for this project and has only the plan commit — cost if wrong: none, main is untouched.
Setup: spec is the Claude Doc "Outlook Template Merge – Design" (read via connector; content known from this session).
Pre-flight: T1→T2..T9 model/overrides names consistent. T3 visible_text → T4, T6 consistent. T2 cell_to_inline_html/cell_to_paragraphs → T4 consistent. T5 read_workbook/write_starter → T7, T9 consistent. T6 template_problems(info, headers)/plan_row/make_file_name → T7 consistent. T7 OutlookAdapter protocol → T8 build(plan,out_path,fmt,drop) consistent. T8 ClassicOutlook/OutlookNotAvailable → T9 consistent.
Pre-flight: Ruling: headers keyed with all whitespace removed (plan) vs spec "case and surrounding spaces ignored" — superset of the spec so "First Name" matches {FirstName} — cost if wrong: "First Name" and "FirstName" columns collide and are reported as a duplicate header.
Task 1: Ruling: added normalise_name() to model.py and two extra tests (plus-not-allowed, standard not mutated) — one shared header/marker key function avoids drift between workbook and merge — cost if wrong: none.
Task 1: complete (commits 6b9360e..f0fbe04, tests: python -m pytest -q → 9 passed in 0.02s)
Task 2: Ruling: added tests for mailto, lone asterisks, CRLF, whitespace-only blank lines; links are stashed before bold/italic so URLs are never altered — cost if wrong: none.
Task 2: complete (commits f0fbe04..4e08ec6, tests: python -m pytest -q → 19 passed in 0.02s)
Task 3: Ruling: in HTML, {{ / }} become &#123; / &#125;, and field values have { } [ ] entity-encoded and newlines turned into <br> — so a value or literal brace can never be re-read as a marker by the leftover-marker safety net, and multi-line cell values keep their line breaks — cost if wrong: none visible; Outlook renders the entities as plain characters.
Task 3: Ruling: added shared helpers html_span/tags_in/replace_spans to merge.py for reuse by sections — cost if wrong: none.
Task 3: complete (commits 4e08ec6..33cd3e5, tests: python -m pytest -q → 32 passed in 0.03s)
Task 4: Ruling: an opener like [1] or [sic] with no matching closer is plain text, not an error (plan's test_unmatched_marker changed); find_unclosed() reports such names so Task 6 can error when one matches a Recipients column (a likely forgotten [/Name]) — ordinary bracketed text in emails must not block a batch — cost if wrong: a forgotten closer whose name matches no column is silently left as text (still caught by nothing; low risk since the column would then also warn as unmatched).
Task 4: Ruling: the same section may appear more than once and every occurrence gets the row's text (plan said "name used twice" is an error) — follows the user's "don't assume" principle — cost if wrong: none.
Task 4: Ruling: block elements recognised for "own line" are p, div, li, h1-h6, td, blockquote — covers Outlook's paragraphs, lists and tables — cost if wrong: a marker alone in another element type is treated as inline-in-different-blocks and reported as a syntax error.
Task 4: complete (commits 33cd3e5..02fc897, tests: python -m pytest -q → 48 passed in 0.04s)
Task 5: Ruling: an unknown setting name on the Settings tab is an error (catches typos like "Outptu folder") — cost if wrong: someone adding their own notes rows in column A gets an error; the starter puts notes in column C instead.
Task 5: Ruling: values under a column with no header are an error; a blank header over an empty column is ignored — silent data loss otherwise — cost if wrong: none.
Task 5: Ruling: cell_text goes beyond the plan's list: any date format built from y/m/d tokens (with Excel locale prefixes like [$-409] stripped), all-zero formats like 00000 zero-pad (ZIP codes), #,##0 / 0.00 / 0% families — closer to "as Excel displays them" — cost if wrong: an exotic format falls back to plain number or ISO date text.
Task 5: Ruling: starter Settings tab has a third Notes column; if Build.bat already exists the launcher is written as "Build <workbook name>.bat" instead of overwriting — never clobber the user's files — cost if wrong: none.
Task 5: complete (commits 02fc897..ea6444d, tests: python -m pytest -q → 63 passed in 0.25s)
Task 6: Ruling: plan_row takes a keyword taken: set[str] (shared across rows) so file names de-duplicate across the batch — the plan's signature had no way to share it — cost if wrong: none.
Task 6: Ruling: unmatched-column warnings moved out of plan_row into unused_columns(headers, infos), computed once across all templates in the batch — a column used by one row's own template shouldn't warn — cost if wrong: none.
Task 6: Ruling: extra batch errors — a section named like a reserved column ([CC]) and an unclosed [Name] whose name matches a Recipients column; extra row errors — fields used only inside override text, Subject override or the File name pattern are checked for missing columns/blank values too — cost if wrong: a blank field used only in the file name skips the row under "skip row" (consistent with the setting).
Task 6: Ruling: text inserted from section cells has [ ] encoded as entities so it can't look like a leftover marker; the subject's leftover check is skipped when the subject uses literal {{ }} — cost if wrong: none visible.
Task 6: Ruling: a file name that comes out empty falls back to "Row <n>"; Windows device names (CON, NUL, COM1...) get "_" appended; names are cut to 120 characters — cost if wrong: none.
Task 6: Ruling: error messages name columns by their normalised key (e.g. "intro") because Batch.headers holds normalised keys per the plan — cost if wrong: messages show lower-case column names; cosmetic.
Task 6: Note: added merge.field_spellings / section_markers_left / bracket protection with their own tests watched RED (stash) then GREEN.
Task 6: complete (commits ea6444d..2e8f39f, tests: python -m pytest -q → 96 passed in 0.30s)
Task 7: Ruling: Report gained mode ("check"/"build"), rows_total, ready and stopped fields, plus has_errors; ok = not stopped — the plan's five fields can't produce the "Built N of M" / "Checked" lines — cost if wrong: none.
Task 7: Ruling: when no row can be built (or there are no rows), run_build creates no folder and no report.txt; the report is still returned/printed — avoids empty dated folders — cost if wrong: user looking for report.txt in that case finds none, but the console shows it.
Task 7: Ruling: test helper make_wb moved to tests/helpers.py and shared — cost if wrong: none.
Task 7: Ruling (Task 6 code): a blank To no longer also reports "blank value for {To}" when the default file name uses {To} — one error per cause — test_empty_to_reported_once_even_when_used_in_file_name RED→GREEN.
Task 7: complete (commits 2e8f39f..22bea15, tests: python -m pytest -q → 115 passed in 0.47s)
Task 8: Ruling: an attachment counts as an inline image only if it is hidden, or its content ID is actually referenced as cid:<id> in the template's HTML (plan: any content ID) — some regular attachments carry a content ID too — cost if wrong: an inline image whose cid Outlook writes differently would be treated as a regular attachment (listed/dropped).
Task 8: Ruling: tests use small hand-written fake COM classes instead of MagicMock — asserts on real state (remaining attachments, saved calls) rather than mock call records — cost if wrong: none.
Task 8: Ruling: missing pywin32 also raises OutlookNotAvailable with an install hint — cost if wrong: none.
Task 8: Ruling: CC/BCC are always written, even when empty, so (none) clears the template's CC — cost if wrong: none.
Task 8: complete (commits 22bea15..916b10c, tests: python -m pytest -q → 125 passed in 0.57s)
Task 9: Ruling: new-workbook also creates an empty Templates folder (the starter's Template setting points there) and refuses to overwrite with exit code 2 — cost if wrong: none.
Task 9: Ruling: the workbook path is resolved to an absolute path before use so SaveAs always gets absolute paths — cost if wrong: none.
Task 9: Ruling: unexpected exceptions (e.g. no permission to create the output folder) print "Something went wrong: <message>" and exit 1 instead of a traceback; running with no command prints help and exits 2 — cost if wrong: harder debugging of a genuine bug (message only, no traceback).
Task 9: Verified packaging builds a wheel offline (pip wheel --no-build-isolation).
Task 9: complete (commits 916b10c..dfe61ce, tests: python -m pytest -q → 136 passed in 0.75s)
Task 10: Ruling: steps needing the user's Windows PC can't run here. Did instead: a synthetic fixture imitating classic Outlook's HTML (style blocks, conditional comments, SpellE spans inside markers, o:p, &nbsp; lines, cid image) with tests that also pick up tests/fixtures/outlook_real.html automatically once captured; scripts/capture_template_html.py; docs/smoke-test.md checklist for steps 1, 3, 4 — cost if wrong: real Outlook HTML may differ from the imitation; the smoke test exists to catch that.
Task 10: open (pending user): run docs/smoke-test.md on Windows, including the boss sender check.
Task 10: complete (commits dfe61ce..b9d1e42, tests: python -m pytest -q → 141 passed in 0.79s)
Final: fixed #7 Excel error cells mailed as text — test_excel_error_cells_are_reported + test_excel_error_cell_skips_row RED→GREEN, suite 146/146 (test_excel_error_in_settings_is_a_workbook_error was written in the same step as its guard, not watched RED separately).
Final: fixed #8 Build.bat non-ASCII/% names (chcp 65001, %% escaping) — test_build_bat_handles_non_ascii_and_percent RED→GREEN, suite 146/146.
Final: fixed #9 General float noise (.15g) — test_general_numbers_have_no_float_noise RED→GREEN, suite 146/146.
Final: fixed #2 any extra column with text skipped every row — test_bookkeeping_column_with_text_does_not_skip_row + test_text_for_a_section_of_another_template_skips_row RED→GREEN, suite 148/148 (old test_text_for_column_the_template_does_not_use removed: it encoded the wrong behavior).
Final: fixed #3 template's own attachments added silently — test_kept_template_attachments_are_reported + test_row_replacing_attachments_drops_template_ones + test_row_attachment_override_decides_template_attachments RED→GREEN, suite 151/151. Ruling: an Attachments cell without + (replace or (none)) now also leaves out the template's own attachments — 'replace' means exactly these files — cost if wrong: a user expecting template attachments to survive a replace loses them (the warning names them).
Final: fixed #4 template To/CC/BCC copied as display names — test_recipient_edits_only_for_overridden_columns, test_untouched_recipient_lines_keep_resolved_entries, test_add_and_replace_recipients, test_cc_none_removes_only_cc, test_read_template_excludes_inline_images (now SMTP via Recipients) RED→GREEN, suite 155/155. Supersedes the Task 8 ruling 'CC/BCC always written': recipients are now changed through item.Recipients only for lines a row overrides.
Final: fixed #5 replaced paragraph sections lose the surrounding font — test_paragraph_replace_keeps_the_standard_text_font + test_paragraph_replace_without_standard_uses_marker_line_font RED→GREEN, suite 157/157.
Final: fixed #1 (Critical) near-miss placeholders/markers reaching the boss — test_field_names_may_contain_spaces, test_suspicious_markers, test_near_miss_markers_stop_the_batch, test_unclosed_bracket_text_gets_a_warning, test_near_miss_in_override_text_skips_row RED→GREEN, suite 162/162. {First Name} now works as a field; malformed {..}/[/..]/[\..] in a template stop the batch, in override text skip the row; an unclosed [Name] not matching a column now warns (amends the Task 4 ruling; test_unclosed_marker_not_matching_a_column_only_warns updated accordingly).
Final: fixed #6 {Field} inside link addresses/attributes neither filled nor detected — test_fields_in_link_addresses_and_attributes + test_attribute_fields_ignore_style_blocks RED→GREEN (the second passed on first run: style blocks were already excluded), suite 164/164. Link addresses (href/src) get URL-encoded values; other attributes HTML-escaped.
Final review: fresh reviewer (opus; fable unavailable — usage credits), 1 Critical + 8 Important, all fixed above.
Final: minor (deferred): removing/replacing an inline section keeps inner tags (a stray <br> or an <img> stays).
Final: minor (deferred): lists/tables inside a replaced paragraph section can leave orphan <li>/<td>.
Final: minor (deferred): "(none)" or "+" in Subject/section cells taken literally where not allowed.
Final: minor (deferred): a field value with braces used in the subject skips the row as a "leftover marker".
Final: minor (deferred): number/date formatting gaps (currency formats, round-half-even, "dddd \"the\" d").
Final: minor (deferred): if Close fails after SaveAs succeeded the row is reported "Couldn't save" though the file exists.
Final: minor (deferred): the CreateItemFromTemplate error is hidden when the OpenSharedItem fallback also fails.
Final: minor (deferred): paths pasted with surrounding quotes ("Copy as path") aren't stripped.
Final: minor (deferred): an unknown field in the File name pattern errors once per row instead of once per batch.
Final: minor (deferred): messages show lower-case column keys.
Web Task 1: Ruling: resolve_path and Resolver live in model.py (workbook re-exports resolve_path and keeps _resolve alias) because Batch.resolve's default needs them and workbook imports model — cost if wrong: trivial move/import change.
