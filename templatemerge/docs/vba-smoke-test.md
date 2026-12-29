# Outlook macro smoke test (work PC)

Run these once after installing (docs/vba-install.md) on the PC with classic Outlook.
Each step says what you should see. If a step fails, note the step number and send the
`report.txt`, a screenshot, or the file involved.

1. **Self-test:** in the TemplateMerge window click **Self-test**. Expected: `failed 0` in the
   first line and `Office checks: passed 2; failed 0`.
2. **Make a test template** in classic Outlook: a new email with the body below, your
   signature with its logo, a colleague picked from the address book in CC, a non-default
   font (e.g. Arial 10) for the whole body, and a link whose address ends in
   `?ref={FirstName}`. Save it as `C:\Mail\Test\Templates\Standard.oft`
   (**File > Save As > Save as type: Outlook Template (*.oft)**), then close it without sending.

   ```
   Hi {FirstName},

   [Intro]
   I hope things are going well at {Company}.
   [/Intro]

   Thanks [Why]for your interest[/Why] in the spring program.
   ```
3. **New workbook:** click **New workbook...** and save it as `C:\Mail\Test\Merge.xlsx`.
   Expected: it opens in Excel with the Settings, Attachments and Recipients tabs.
   Add `Company`, `Intro` and `Why` columns on Recipients, put a small PDF's path on the
   Attachments tab, and fill three rows, each with a FirstName and (rows 2 and 3) a Company:
   * Row 2: your own address in To, `Intro` = `Great to see you last week, {FirstName}.`,
     CC = `+ ` another address of yours, Subject = `Café test {FirstName}`.
   * Row 3: your own address in To, `Attachments` = `(none)`.
   * Row 4: your own address in To, `Company` left empty.
   Save the workbook in Excel and leave it open.
4. **Check:** click **Check**. Expected: `Checked: 2 of 3 rows ready to build.` and an error
   for row 4 ("Blank value for {Company}"). Nothing new in Outlook's Drafts, Outbox or Sent Items.
5. **Unsaved changes are ignored:** in Excel change row 3's FirstName but don't save; click
   **Check** again. Expected: the same result as step 4 (the saved file is read). Then undo the
   change in Excel.
6. **Build:** fill row 4's Company, save, click **Build**. Expected: `Built 3 of 3 emails into
   C:\Mail\Test\Output\<date time>`, a folder with 3 `.oft` files, `report.txt` and
   `viewer-data.txt` (what the viewer reads, steps 12 to 19);
   **Open output folder** opens it. Drafts, Outbox and Sent Items are unchanged.
   Open Task Manager: no extra `EXCEL.EXE` is left running beyond your own Excel.
7. **Open each .oft in classic Outlook.** Expected: the logo shows inside the body (not as an
   attachment); the CC colleague is resolved (underlined, no "check names" prompt); row 2 has
   the tailored intro in the same font as the rest, both CCs, the PDF and the subject
   `Café test` plus the first name; row 3 has the standard intro and no PDF; the link ends in
   `?ref=` plus the first name. Close each without sending.
8. **.msg output:** set `Output format` to `msg` on the Settings tab, save, **Build** again.
   Expected: a second folder with `.msg` files that open as new, unsent emails.
9. **Font:** set `Font` to `Georgia`, save, **Build**, and open one email. Expected: all body
   text, including the signature and the tailored intro, is in Georgia; sizes, bold and the
   link are unchanged. Give one row `Font` = `same as template`: that email keeps Arial.
10. **Stop:** add rows until there are about 20, save, click **Build** and then **Stop** at once.
    Expected: the build ends early; the report says `Stopped by you after N of 20 emails.`
    and `report.txt` is in the folder.
11. **A broken workbook:** type a path that doesn't exist into the Workbook box and click
    **Check**. Expected: `Can't find the workbook ...` and no Excel left running in Task Manager.
12. **Viewer opens:** after a build of at least three rows, click **View emails**. Expected:
    the TemplateMerge window closes and a large window opens with `1 of 3`, the first email's
    To, Subject and Attachments at the top left, its body below them **with the signature's
    logo showing**, and on the right `Data entry fields (Recipients row 2)` with that row's
    filled-in cells under their column headings. Empty cells are not listed. The button at the
    top right of the email reads **Show plain text**. Say so if instead the body is plain text
    with no formatting (the PC refused the web view, or it couldn't load the page), if the body
    area is blank or white, if a yellow security bar or a script warning appears, or if the
    logo is a broken-picture icon.
13. **Paging:** click **Next >** twice, then press the left arrow key twice, then pick the
    last email in the list beside the buttons. Expected: the email, its fields and the count
    change together each time; the fields always belong to the email shown (compare To with
    the workbook row); nothing happens past the first or last email.
14. **Accents and long cells:** give one row a FirstName with an accent (`José`) and a cell
    with two lines (Alt+Enter), save, **Build**, **View emails**. Expected: both show correctly
    on the right, and the accented name is also right in the email's body and To/Subject lines
    on the left (not `JosÃ©`).
15. **Open in Outlook:** click **Open in Outlook**. Expected: that email opens as it does from
    File Explorer, in front, and can be closed without sending while the viewer stays open.
    Outlook's main window still responds while the viewer is open.
16. **Plain text and back:** click **Show plain text**. Expected: the body becomes plain text
    and the button reads **Show web view**; **Next >** still pages. Click **Show web view**.
    Expected: the formatted body of the email now shown comes back.
17. **A link in the body:** click the link in the email's body. Expected: it opens outside the
    viewer, and the viewer still shows the email. Say what opened it (Edge, Chrome, Internet
    Explorer) or that nothing happened.
18. **Nothing left behind:** close the viewer. Expected: Drafts, Outbox and Sent Items are
    unchanged; the batch folder holds the same files with the same dates as before viewing,
    plus `viewer-data.txt` from the build.
19. **An older batch:** click **TemplateMerge**, then **View emails**, then **Other batch...**
    and choose a folder built before this version. Expected: its emails show, and the right
    side says no data entry fields were saved.
20. **The look:** open the TemplateMerge window and the viewer. Expected: a navy band behind the top
    row, a white background, flat boxes, and flat buttons with a thin line around them and no
    raised edge; **Build** and **Next >** stand out. Greyed buttons are pale, and turn back to full
    color when a run ends. Send a screenshot of each window. If the buttons show a raised or cut-off
    edge, say so: `FLAT_BUTTONS` at the top of `TM_Look` can be set to `False` for plain colored ones.
21. **Keys still work:** in the TemplateMerge window press **Tab** several times. Expected: the focus
    moves through the buttons in order, you can see where it is, and **Space** or **Enter** presses
    the button. During a build of about 20 rows **Stop** still ends it. In the viewer, the arrow
    keys (step 13) and **Alt+N** and **Alt+P** still page. Say so if a press of **Tab** seems to land
    on nothing, if after a build one press of **Tab** doesn't bring the focus back to a button, or
    if the right arrow doesn't page right after the viewer opens, before any click.
22. **Sender check:** your boss opens one `.oft` and one `.msg` from a shared folder and sends
    each to you. Expected: both arrive from your boss's account with attachments and formatting
    intact. If the `.msg` comes from the wrong account, use `oft`.
