# Windows smoke test (Task 10)

Run these on the PC with classic Outlook. Each step says what you should see.

1. **Install:** in this folder, `python -m pip install -e ".[dev]"`.
2. **Make a test template** in classic Outlook: a body like the one below, your
   signature with its logo, a colleague picked from the address book in CC,
   a non-default font (e.g. Arial 10) for the whole body, and a link whose
   address ends in `?ref={FirstName}`. Save it as
   `C:\Mail\Test\Templates\Standard.oft` (*File > Save As > Outlook Template*).

   ```
   Hi {FirstName},

   [Intro]
   I hope things are going well at {Company}.
   [/Intro]

   Thanks [Why]for your interest[/Why] in the spring program.
   ```
3. **Capture its HTML:** `python scripts\capture_template_html.py "C:\Mail\Test\Templates\Standard.oft"`,
   then `python -m pytest tests\test_real_html.py`. Expected: all pass, including
   the `outlook_real.html` cases. Send `tests\fixtures\outlook_real.html` back if anything fails.
4. **Starter workbook:** `templatemerge new-workbook "C:\Mail\Test\Merge.xlsx"`.
   Add `Company`, `Intro` and `Why` columns, put a small PDF on the Attachments tab, and fill two rows:
   * Row 2: your own address in To, `Intro` = `Great to see you last week, {FirstName}.`, CC = `+ ` another address of yours.
   * Row 3: your own address in To, `Attachments` = `(none)`.
5. **Check, then build:** `templatemerge check "C:\Mail\Test\Merge.xlsx"`, then double-click `Build.bat`.
   Expected: a dated folder with 2 `.oft` files and `report.txt` with no errors;
   nothing new in Outlook's Drafts folder.
6. **Open each .oft in classic Outlook.** Expected: logo shows inline (not as an
   attachment); the CC colleague is underlined/resolved with no "check names"
   prompt; row 2 has the tailored intro in the same font as the rest, both CCs
   and the PDF; row 3 has the standard intro and no PDF; the link ends in
   `?ref=` plus the first name. Also check that a non-ASCII subject (e.g. "Café")
   survives in the `.oft`.
7. **Repeat with `Output format` = `msg`** and build again. Expected: a second folder, `.msg` files.
8. **Sender check:** your boss opens one `.oft` and one `.msg` from the shared
   folder and sends each to you. Expected: both arrive **from your boss's
   account**, with attachments and formatting intact. If the `.msg` comes from
   the wrong account, use `oft` (already noted in the README's Troubleshooting).
