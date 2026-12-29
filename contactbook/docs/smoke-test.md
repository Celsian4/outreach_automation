# First run, with a made-up sheet

About ten minutes. Use a new, separate book (`Trial.accdb`) so nothing here mixes with real data.

Type this into a new workbook, make the two category rows bold, and save it as `Past sheet.xlsx`:

| Organization | Contact | Role | Email | Status | Filing | Notes |
| --- | --- | --- | --- | --- | --- | --- |
| **Advocacy Organizations** | | | | | | |
| Example Rights League | Ann Poe | Legal Director | ann@example.org | Signed | Filed in Smith v. Example (2019); Roe v. Sample (9th Cir. 2020) | Also try Bo Roe bo@example.org |
| | Cy Dunn | Staff Attorney | cy@example.org | | | |
| **Academics** | | | | | | |
| Prof. Dee Lane | Dee Lane | Professor | dee@example.edu | Declined | | |

| Do this | You should see |
| --- | --- |
| **Choose case**, type `Doe v. Sample`, **Yes** to add it, brief due `2026-06-01` | `C1001 Doe v. Sample` beside Case in the window |
| **Import a sheet**, **Yes**, pick `Past sheet.xlsx` | Excel comes to the front with the Review sheet and the next step in the bar at its bottom. Review: Category, New, With row 3, Category, New. Past cases on row 3 lists both cases |
| **Apply import**, then **Cases, tags, settings** | Cases also has Smith v. Example (Supreme Court, 2019) and Roe v. Sample (9th Cir., 2020). The import said `Added 2 amici and 4 people; matched 0; 2 newly listed ...` and a dated backup beside the book |
| **Import a sheet** again, then **Apply import** | `Added 0 amici and 0 people; matched 2; 0 newly listed ..., 2 already there` |
| **Find or edit**, type `poe` slowly | The list on the left changes at every letter and ends with A10001 Example Rights League. Click it: three people |
| Change Ann's title, **Save person**; add a new amicus `Exmaple Rights League` | `Saved P10001`, `Saved A10003` |
| **Find duplicates**, type `A10001` under Merged into, **Apply merges** | `Merged 1.` |
| **Find or edit**: add a person `Anne Po`, `ann@new.example` to A10001 and note the P ID; **Merge two people**, type `P10001` and that ID | The Merge people sheet, with first name, last name and email in bold |
| Under Keep beside Email type `ann@new.example`; **Apply people merge** | `P100.. is now part of P10001 Ann Poe` |
| Copy `Past sheet.xlsx`, change the heading Organization to `Group/Individual` and Email to `Address`; **Import a sheet**, pick the copy | The Columns sheet. Nothing on Review yet |
| Under Goes to type `Organization` and `Email` beside them; **Use these columns** | Review shows the same rows as before. Press **Apply import**: `matched 2` |
| **List rules**: `Include tag`, `Advocacy organization; Academic`; **Build list** | 2 amici, Ann and Dee ticked |
| **Export** to a folder | Two new files. TemplateMerge's **Check** reads the merge one once its Template is set |
| Open `Past sheet.xlsx` | Unchanged |

Then what only the real programs can show:

| Do this | You should see |
| --- | --- |
| **Import a sheet**, start typing in a cell on Review, and without pressing Enter click **Apply import** | `Excel is busy. Press Enter in the cell you're typing in, then try again.` (Outlook may first show its own message about waiting for another program) |
| Press Enter, close `Trial sheets.xlsx` without saving, click **Apply import** | The sheets open again and nothing is saved. A second click applies |
| **Book check**, type something in an empty cell of that sheet and don't save, leave Excel open, close and restart Outlook, open the Contact Book, **Show sheets** | The same workbook comes to the front with what you typed, not a second copy |
| Leave the window open and work in Outlook: open an email, switch folders | Outlook works normally |

If anything differs, send a screenshot of the sheet or message.
