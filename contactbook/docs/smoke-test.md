# First run, with a made-up sheet

About twenty minutes. Use a new, separate book (`Trial.accdb`) so nothing here mixes with real data.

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
| **Import a sheet**, **Yes**, pick `Past sheet.xlsx`, then type `2023` when it asks for the date added | Excel comes to the front with the Review sheet and the next step in the bar at its bottom. Review: Category, New, With row 3, Category, New. Past cases on row 3 lists both cases |
| **Apply review**, then **Cases, tags, settings** | Cases also has Smith v. Example (Supreme Court, 2019) and Roe v. Sample (9th Cir., 2020). The import said `Added 2 amici and 4 people; matched 0; 2 newly listed ...` and a dated backup beside the book |
| On the **Import dates** sheet type `2024-03-15` under New date, then **Save those sheets** | `Import dates: 1 changed, for 6 amici and people`. The sheet shows 2024-03-15 under Date added |
| **Import a sheet** again, keep today's date, then **Apply review** | `Added 0 amici and 0 people; matched 2; 0 newly listed ..., 2 already there` |
| **Find or edit**, type `poe` slowly | The list on the left changes at every letter and ends with A10001 Example Rights League. Click it: three people. Date added is 2024-03-15 for it and for each of them |
| Change Ann's title, **Save person**; add a new amicus `Exmaple Rights League` | `Saved P10001`, `Saved A10003` |
| Click `Example Rights League` in the list, **Merge this amicus**; find and click `Exmaple Rights League`, **Merge into A10001**, **Yes** | The button changes to `Merge into A10001` after the first press. Then `A10003 Exmaple Rights League is now part of A10001 Example Rights League.` |
| Add a new amicus `Examplle Rights League`, then **Find duplicates**; in Excel type `A10001` under Merged into; back in the window, **Apply merges** | `Merged 1.` The window stays open while you type in Excel |
| Add a person `Anne Po`, `ann@new.example` to A10001. Click Ann Poe, **Merge this person**; click Anne Po, **Merge into P10001** | Excel shows the Merge people sheet, with first name, last name and email in bold |
| Under Keep beside Email type `ann@new.example`; in the window, **Apply merges**, **Yes** | `P100.. is now part of P10001 Ann Poe`. Close the window |
| **Find or edit**: add a new amicus `Mistake Institute`, then **Delete amicus**, **No** | It is still there |
| **Delete amicus**, **Yes** | `Deleted A100.. Mistake Institute.` It is gone from the list on the left, and there is a new dated backup beside the book |
| Add a person `Una Wrong` to A10001, then **Delete person**, **Yes** | `Deleted P100.. Una Wrong.` The others are still there. Close the window |
| Copy `Past sheet.xlsx`, change the heading Organization to `Group/Individual` and Email to `Address`; **Import a sheet**, pick the copy, keep today's date | The Columns sheet. Nothing on Review yet |
| Under Goes to type `Organization` and `Email` beside them; **Use these columns** | Review shows the same rows as before. Press **Apply review**: `matched 2` |
| **List rules**: `Include tag`, `Advocacy organization; Academic`; **Build list** | 2 amici, Ann and Dee ticked |
| **Save list** | `Saved the list of C1001 Doe v. Sample: 2 amici.` |
| Open `Past sheet.xlsx` | Unchanged |

## The attorneys' sheet

| Do this | You should see |
| --- | --- |
| **Attorney sheet**, pick a folder, open the new file | Seven columns, a shaded row for each category, landscape in Print Preview. Filing beside Example Rights League lists both cases |
| Change Ann's role, strike through the whole row of Prof. Dee Lane, add a comment to a cell in Ann's row, add a row at the bottom: `Bright Line Forum`, `Hal Orr`, `Director`, `hal@bright.example`. Save it under another name and close it | |
| **Bring back a sheet**, pick that file | Review has one row for each of those: Update, Take off, Note and New |
| **Apply review**, then **No** to writing the email sheet | A summary with 1 taken off and 1 added. **Show list** has Example Rights League and Bright Line Forum |
| **Bring back a sheet** with a sheet you didn't change (write a new one first) | `Nothing was changed on this sheet.` |

## The drafts

Make a template first: a new email with the subject `Amicus in {Case}` and the text
`Dear {First name}, {Why them}`, saved from Outlook as **Outlook Template (.oft)**.

| Do this | You should see |
| --- | --- |
| **Generate emails** | A second window with the case at the top |
| **Browse** to the template | `Its fields: Case, First name, Why them.` |
| **Add** any small file | It is in the list |
| **New** | `(2 emails to build)` and `Fill in: Why them.` |
| **Show**, type something under Why them in both rows, don't save, **Check** | `Save the email sheet first` |
| Save the sheet, **Check** | No errors, `2` ready |
| **Generate** | `2 drafts saved in ...`, `Nothing was sent.` The two are Drafted on the List sheet |
| **View emails** | The viewer with both, each with its attachment. Nothing is in Outbox or Sent Items |
| **Mark as sent**, **Yes** | `... marked Contacted` |
| **Generate** again, **No** | It says who was contacted already, and makes nothing |
| Change Hal's email in **Find or edit**, then **New**, **No** to leaving anyone out | The new sheet has the new address, and what you typed under Why them |
| While the Generate emails window is open, choose another case in the Contact Book window | The case at the top of the second window changes too |

## What only the real programs can show


| Do this | You should see |
| --- | --- |
| **Import a sheet**, start typing in a cell on Review, and without pressing Enter click **Apply review** | `Excel is busy. Press Enter in the cell you're typing in, then try again.` (Outlook may first show its own message about waiting for another program) |
| Press Enter, close `Trial sheets.xlsx` without saving, click **Apply review** | The sheets open again and nothing is saved. A second click applies |
| **Book check**, type something in an empty cell of that sheet and don't save, leave Excel open, close and restart Outlook, open the Contact Book, **Show sheets** | The same workbook comes to the front with what you typed, not a second copy |
| Leave the window open and work in Outlook: open an email, switch folders | Outlook works normally |

If anything differs, send a screenshot of the sheet or message.
