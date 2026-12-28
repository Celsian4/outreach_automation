# Installing the contact book on the work PC

The contact book is an Excel workbook with macros (`Contact Book.xlsm`: the screens) and one
Access database file (`Contact Book.accdb`: the data). Microsoft Access isn't needed. Everything
stays on the PC, and it never sends email. Allow about 15 minutes.

Run the [PC check](pc-check.md) first if you haven't.

## 1. Get the files

Save `ContactBook.zip` to the PC, right-click it, choose **Properties**, tick **Unblock** if it's
there, and unzip it. You get `CBForm.txt` and a `modules` folder.

(From GitHub instead: **Code > Download ZIP** on the branch, then use `contactbook\vba`,
`contactbook\vba\tests`, and `TMMap.cls`, `TMSb.cls` and `TM_Util.bas` from `templatemerge\vba`.)

## 2. Make the workbook

1. In Excel open a blank workbook. **File > Save As**, type **Excel Macro-Enabled Workbook
   (.xlsm)**, name `Contact Book.xlsm`.
2. Press **Alt+F11**. In the **Project** pane on the left, click `VBAProject (Contact Book.xlsm)`.
3. **The window.** Choose **Insert > UserForm**. Press **F4** and change **(Name)** from
   `UserForm1` to `CBForm`. Press **F7**, select everything in the code pane, delete it, and
   paste the whole of `CBForm.txt` (open it in Notepad, **Ctrl+A**, **Ctrl+C**).
4. **The modules.** Drag every file in the `modules` folder onto `VBAProject (Contact Book.xlsm)`
   in the Project pane. If dragging doesn't work, use **File > Import File...** once per file.
   The Project pane should then list 1 form (`CBForm`), 10 class modules and 35 modules.
5. Choose **Debug > Compile VBAProject**. No message means no errors. *User-defined type not
   defined* means a piece is missing or misnamed; the word after `As` on the highlighted line says
   which:

   | Word | Fix |
   | --- | --- |
   | `CBForm` | Click the form, press **F4**, and set **(Name)** to exactly `CBForm` |
   | `TMMap`, `TMSb` | Drag in `TMMap.cls`, `TMSb.cls` and `TM_Util.bas`. The copies in Outlook don't count: Excel needs its own |
   | Another `CB...` name | Drag in the file with that name |
   | `MSForms....` | `CBForm.txt` was pasted into a module. Paste it into a form made with **Insert > UserForm** |

   For any other message, send a screenshot of the highlighted line.
6. Press **Ctrl+S**. If Excel won't run the macros when you open the file again, sign it as you
   did for TemplateMerge: **Tools > Digital Signature... > Choose...**, then **Ctrl+S**.

## 3. Check it

1. Press **Alt+F8**, choose **ContactBookSelfTest**, **Run**. It takes a few minutes and works
   only in a new folder in Temp.
2. A new workbook opens. You want `failed 0` on the Tests line, and
   `Access file: same as expected`. Copy column A and send it back if either differs.
3. With Outlook open, press **Alt+F8**, choose **ContactBookOutlookCheck**, **Run**. It takes about a
   minute, writes one scratch email to your Temp folder and deletes it, and sends nothing. If
   Outlook asks whether to allow access, choose **Allow**. Copy column A and send it back: it
   decides whether the Contact Book can generate emails itself in the next version.

## 4. Start using it

1. Press **Alt+F8**, choose **ContactBookSetup**, **Run**. This makes the **Home** sheet with the
   buttons.
2. Press **New or open book**, **No** for a new one, and choose where to keep it. Use a folder on
   the PC or your work OneDrive, not a shared one: one person at a time should use it.
3. Work through [the first run](smoke-test.md) with the made-up sheet before importing a real one.

## The buttons

| Button | What it does |
| --- | --- |
| New or open book | Makes or opens the `.accdb`. It is remembered |
| Choose case | The case that imports and lists are for. A new name adds the case, and asks when its amicus brief is due (you can leave that blank) |
| Find or edit | Search by name, other name, tag, person, email or ID; edit one amicus and its people |
| Import a sheet | Reads a past sheet (never changes it) and writes the **Review** and **Categories** sheets |
| Apply import | Backs up the book, then saves what the Review sheet says |
| Find duplicates | Lists pairs that look alike. Type the ID to keep, or *Not the same* |
| Apply merges | Backs up the book, then merges those pairs |
| List rules | The case's rules for who to approach |
| Build list | Applies the rules and writes the **List** sheet, where you pick contacts with an x |
| Export | Writes a TemplateMerge workbook and a case sheet, and marks those amici Contacted |
| Cases, tags, settings | Opens the small tables as sheets you can edit |
| Save those sheets | Saves the edits |
| Book check | Lists problems: no current contact, mistyped email, contact not confirmed in two years |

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

The data is untouched by an update. In the editor, right-click each `CB...` and `TM...` module and choose
**Remove**, answering **No** to exporting; paste the new `CBForm.txt` over the old code; drag in
the new `modules`; compile and save.
