# Contact book: checking the work PC

About two minutes, in classic Outlook on the work PC, where TemplateMerge already runs. The macro
makes a scratch database in your Temp folder, uses it, deletes it, and opens one public page on
each of three court-record addresses. It sends no email and changes none of your files.

If you're partway through another change to the macros, such as adding the email viewer, save and
sign that first.

1. Save [`CB_PcCheck.bas`](../vba/CB_PcCheck.bas) to the PC (on GitHub: **Download raw file**).
2. In Outlook press **Alt+F11**. Click `Project1 (VbaProject.OTM)` in the Project pane, choose
   **File > Import File...** and pick `CB_PcCheck.bas`.
3. Double-click `CB_PcCheck` under **Modules**, click inside `Public Sub ContactBookCheck()`, and
   press **F5**. Slow sites can take a minute.
4. The results open in Notepad. Copy all of it and send it back.
5. Right-click `CB_PcCheck`, choose **Remove CB_PcCheck...**, and answer **No** to exporting. Don't
   save: if Outlook asks to save the project when it closes, choose **No**, and your signed macros
   stay as they were.

| Line | If it says FAIL |
| --- | --- |
| Create database, Open with ADO, Create tables | The Access engine isn't usable from Outlook. The book is kept in workbook sheets instead (option 3 in the design) |
| Write and read back, Refuse a person, Undo | The database works but not as the design needs. Send the line back |
| Supreme Court, CourtListener | That site is blocked for macros. Its data is fetched on the Mac and imported as a file |
