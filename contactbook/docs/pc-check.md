# Contact book: checking the work PC

About five minutes, in Excel on the work PC. The macro makes a scratch database in your Temp
folder, uses it, deletes it, and opens one public page on each of three court-record addresses.
It sends no email and changes none of your files.

1. Save [`CB_PcCheck.bas`](../vba/CB_PcCheck.bas) to the PC (on GitHub: **Download raw file**).
2. Open a new blank workbook in Excel and press **Alt+F11**.
3. Choose **File > Import File...** and pick `CB_PcCheck.bas`.
4. Press **Alt+F8** in Excel, choose **ContactBookCheck**, then **Run**. Slow sites can take a minute.
5. A new workbook opens with the results in column A. Copy them and send them back.
6. In the first workbook choose **File > Save As**, type **Excel Macro-Enabled Workbook (.xlsm)**.
   Close it, open it again, and run **ContactBookCheck** once more. Note whether Excel offers
   **Enable Content**, runs it straight away, or refuses.

| Line | If it says FAIL |
| --- | --- |
| Create database, Open with ADO, Create tables | The Access engine isn't usable from Excel. The book is kept in workbook sheets instead (option 3 in the design) |
| Write and read back, Refuse a person, Undo | The database works but not as the design needs. Send the line back |
| Supreme Court, CourtListener | That site is blocked for macros. Its data is fetched on the Mac and imported as a file |

If step 6 is refused, the workbook needs signing, as TemplateMerge did in Outlook.
