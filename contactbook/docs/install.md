# Installing the Contact Book in Outlook

The Contact Book runs in classic Outlook, beside TemplateMerge. It has a window with the buttons, one
Access database file for the data (`Contact Book.accdb`), and one plain Excel workbook without macros
for the sheets you review (`Contact Book sheets.xlsx`, made beside the database). Microsoft Access
isn't needed, no Excel macro runs, everything stays on the PC, and it never sends email. Allow about
15 minutes.

**TemplateMerge has to be there first, in version 2026-12-29 or later**, because the Contact Book uses
some of its modules. The title bar of the TemplateMerge window shows the version. If yours is older,
[download this one](https://github.com/Celsian4/outreach_automation/archive/refs/heads/feature/window-look.zip)
and follow [its update steps](https://github.com/Celsian4/outreach_automation/blob/feature/window-look/templatemerge/docs/vba-install.md#updating-to-a-new-version).
If you do both in one sitting, sign once, at the end.

## 1. Get the files

Save `ContactBook.zip` to the PC, right-click it, choose **Properties**, tick **Unblock** if it's
there, and unzip it. You get `CBHome.txt`, `CBForm.txt` and a `modules` folder.

(From GitHub instead: **Code > Download ZIP** on the branch, then use `contactbook\vba` and
`contactbook\vba\tests`. Leave out `contactbook\vba\lo-stubs`.)

## 2. Put the code into Outlook

1. In Outlook press **Alt+F11** and click `Project1 (VbaProject.OTM)` in the Project pane. If
   `CB_PcCheck` is still there from the PC check, right-click it, choose **Remove CB_PcCheck...** and
   answer **No** to exporting.
2. **The two windows.** Choose **Insert > UserForm**. Press **F4** and change **(Name)** from
   `UserForm1` to `CBHome`. Press **F7**, select everything in the code pane, delete it, and paste
   the whole of `CBHome.txt` (open it in Notepad, **Ctrl+A**, **Ctrl+C**). Do the same again for a
   second form named `CBForm`, with `CBForm.txt`. Leave both empty in the designer.
3. **The modules.** Drag every file in the `modules` folder onto `Project1` in the Project pane. If
   dragging doesn't work, use **File > Import File...** once per file. There should then be
   11 class modules and 38 modules whose names start with `CB`.
4. Choose **Debug > Compile Project1**. No message means no errors. *User-defined type not defined*
   means a piece is missing or misnamed; the word after `As` on the highlighted line says which:

   | Word | Fix |
   | --- | --- |
   | `CBHome` or `CBForm` | Click that form, press **F4**, and set **(Name)** to exactly that |
   | `TMMap` or `TMSb` | TemplateMerge's modules aren't in this project. Install it first |
   | Another `CB...` name | Drag in the file with that name |
   | `MSForms....` | A window's code was pasted into a module. Paste it into a form made with **Insert > UserForm** |

   *Variable not defined* at `TM_Look`, or *Method or data member not found* on a line with `TM_Excel.`
   or `TM_Win.`, means TemplateMerge is older than 2026-12-29. *Ambiguous name detected*, or a module whose name ends in an extra `1`, means a file was imported
   twice: remove the copy. For any other message, send a screenshot of the highlighted line.
5. Press **Ctrl+S**, then sign the project as you did for TemplateMerge: **Tools > Digital
   Signature... > Choose...**, pick the certificate, **OK**, **Ctrl+S**. Restart Outlook.
6. Add the button: **File > Options > Quick Access Toolbar**, choose **Macros**, add
   `Project1.ContactBook`, and name it `Contact Book`.

## 3. Check it

Click **Contact Book**, then **Self-test**. It takes a few minutes, works only in a new folder in Temp,
and starts Excel out of sight. Outlook doesn't respond while it runs. The results open in Notepad: you
want `failed 0` on the Tests line and `Access file: same as expected`. Copy all of it and send it back.

## 4. Start using it

1. Click **New or open book**, **No** for a new one, and choose where to keep it. Use a folder on the
   PC that isn't shared or synced, such as `C:\Users\you\Contact Book`: one person at a time should
   use it, and syncing a database while it is open can damage it. On many work PCs Desktop and
   Documents are synced by OneDrive (a cloud or tick mark beside the files). For a backup, copy the
   `.accdb` to OneDrive while the Contact Book window is closed.
2. Work through [the first run](smoke-test.md) with the made-up sheet before importing a real one.

The window stays open while you work in Outlook and Excel. When a button makes a sheet, Excel comes to
the front with the next step in the bar at the bottom of its window. Edit the sheet, then go back to
the Contact Book window and press the next button. You don't have to save the sheet, but press
**Enter** first if you're typing in a cell. If you closed the sheets in between, the button opens
them again and does nothing else, so you can check them before you press it a second time.

## The buttons

| Button | What it does |
| --- | --- |
| New or open book | Makes or opens the `.accdb`. It is remembered |
| Choose case | The case that imports and lists are for. A new name adds the case, and asks when its amicus brief is due (you can leave that blank) |
| Find or edit | Search as you type, by name, other name, tag, person, email or ID; edit one amicus and its people |
| Import a sheet | Reads a past sheet (never changes it) and writes the **Columns**, **Review** and **Categories** sheets |
| Use these columns | Reads that past sheet again with the columns as you set them on the **Columns** sheet |
| Apply import | Backs up the book, then saves what the Review sheet says |
| Show sheets | Brings the sheets forward in Excel |
| Find duplicates | Lists pairs that look alike. Type the ID to keep, or *Not the same* |
| Apply merges | Backs up the book, then merges those pairs |
| Merge two people | Asks for two P IDs and shows both people side by side on the **Merge people** sheet |
| Apply people merge | Backs up the book, then makes them one person with what is under **Keep** |
| List rules | The case's rules for who to approach |
| Build list | Applies the rules and writes the **List** sheet, where you pick contacts with an x |
| Export | Writes a TemplateMerge workbook and a case sheet, and marks those amici Contacted |
| Cases, tags, settings | Opens the small tables as sheets you can edit |
| Save those sheets | Saves the edits |
| Book check | Lists problems: no current contact, mistyped email, contact not confirmed in two years |

**When a sheet has headings of its own**, such as *Address* for the email or *Group/Individual* for the
organization, use the Columns sheet. It has a row for each column of the past sheet, with its heading,
a few examples, and under **Goes to** where the book puts it. Type another field there, then press
**Use these columns** before you edit Review: Review and Categories are made again. One column must go
to Organization. *Ignore* leaves a column out, and *Notes* keeps it as a note. This is for that one
sheet: the usual headings, on the HeadingMap sheet of **Cases, tags, settings**, stay as they are.

**Merging two people.** Type the P ID that stays first (Find or edit shows the IDs). On the Merge
people sheet the details that differ are bold. Under **Keep**, type any text, or a P ID to take that
person's detail. The case history of both goes to the one that stays, and emails you don't keep are
remembered as earlier emails. If the two are listed under different amici, choose the amicus, and say
whether the amici should be merged too. **Find duplicates** also offers people of one amicus whose
names are spelled nearly the same.

**On the Review sheet**, the Action column decides each row:

| Action | Meaning |
| --- | --- |
| New | Add this amicus |
| New anyway | Add it although the book has one with the same name |
| Match A10023 | It is this one |
| Possible A10023 | Your choice is needed: change it to Match A10023 or New |
| Decide | Your choice is needed: Category, New, Match or Skip |
| With row 12 | Another contact of the amicus on row 12 |
| Category | This row heads the ones below it |
| Skip | Leave this row out |

**Past cases** on the Review sheet come from the Filing column: `Filed in Smith v. Example (2019);
Roe v. Sample (9th Cir. 2020)` is two cases. A year alone means the Supreme Court. Correct the
Past cases cell if it's wrong. Text that isn't a case name is kept with the listing, and the
Reason column shows it.

**Sheets belong to one book and case.** If you switch books or cases, a sheet made earlier is
refused and nothing changes; make it again with its button.

**When a case has no brief date**, the import can't tell whether its contact details are newer
than the book's, so Take changes starts at `no` for contacts already confirmed.

## Backups

Before every import and merge the book is copied beside itself as
`Contact Book 2026-12-23 141500.accdb`. To go back, open that copy with **New or open book**.
Delete old copies whenever you like.

## Updating to a new version

The data is untouched by an update. In the editor, right-click each module and class whose name starts
with `CB` and choose **Remove**, answering **No** to exporting. Keep the two forms, and paste the new
`CBHome.txt` and `CBForm.txt` over their code. Drag in the new `modules`, compile, save and sign. The
window's title bar shows the version.
