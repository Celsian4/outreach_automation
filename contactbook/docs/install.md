# Installing the Contact Book in Outlook

The Contact Book runs in classic Outlook, beside TemplateMerge. It has a window with the buttons, one
Access database file for the data (`Contact Book.accdb`), and one plain Excel workbook without macros
for the sheets you review (`Contact Book sheets.xlsx`, made beside the database). Microsoft Access
isn't needed, no Excel macro runs, everything stays on the PC, and it never sends email. Allow about
15 minutes.

**TemplateMerge has to be there first, in version 2026-12-29.3 or later**, because the Contact Book
uses some of its modules. The title bar of the TemplateMerge window shows the version. The simplest way
is the zip with both tools (`Outlook-tools`), whose `README.txt` has the steps for a clean install. The
steps below are for adding the Contact Book alone.

## 1. Get the files

Save `ContactBook.zip` to the PC, right-click it, choose **Properties**, tick **Unblock** if it's
there, and unzip it. You get `CBHome.txt`, `CBForm.txt`,
`CBGenerate.txt` and a `modules` folder.

(From GitHub instead: **Code > Download ZIP** on the branch, then use `contactbook\vba` and
`contactbook\vba\tests`. Leave out `contactbook\vba\lo-stubs`.)

## 2. Put the code into Outlook

1. In Outlook press **Alt+F11** and click `Project1 (VbaProject.OTM)` in the Project pane. If
   `CB_PcCheck` is still there from the PC check, right-click it, choose **Remove CB_PcCheck...** and
   answer **No** to exporting.
2. **The three windows.** Choose **Insert > UserForm**. Press **F4** and change **(Name)** from
   `UserForm1` to `CBHome`. Press **F7**, select everything in the code pane, delete it, and paste
   the whole of `CBHome.txt` (open it in Notepad, **Ctrl+A**, **Ctrl+C**). Do the same again for a
   second form named `CBForm`, with `CBForm.txt`, and a third named `CBGenerate`, with
   `CBGenerate.txt`. Leave all three empty in the designer.
3. **The modules.** Drag every file in the `modules` folder onto `Project1` in the Project pane. If
   dragging doesn't work, use **File > Import File...** once per file. There should then be
   11 class modules and 52 modules whose names start with `CB`.
4. Choose **Debug > Compile Project1**. No message means no errors. *User-defined type not defined*
   means a piece is missing or misnamed; the word after `As` on the highlighted line says which:

   | Word | Fix |
   | --- | --- |
   | `CBHome`, `CBForm` or `CBGenerate` | Click that form, press **F4**, and set **(Name)** to exactly that |
   | `TMMap` or `TMSb` | TemplateMerge's modules aren't in this project. Install it first |
   | Another `CB...` name | Drag in the file with that name |
   | `MSForms....` | A window's code was pasted into a module. Paste it into a form made with **Insert > UserForm** |

   *Variable not defined* at `TM_Look`, or *Method or data member not found* on a line with `TM_Excel.`
   or `TM_Win.`, means TemplateMerge is older than 2026-12-29.3. *Ambiguous name detected*, or a module whose name ends in an extra `1`, means a file was imported
   twice: remove the copy. For any other message, send a screenshot of the highlighted line.
5. Press **Ctrl+S**, then sign the project as you did for TemplateMerge: **Tools > Digital
   Signature... > Choose...**, pick the certificate, **OK**, **Ctrl+S**. Restart Outlook.
6. Add the button: **File > Options > Quick Access Toolbar**, choose **Macros**, add
   `Project1.ContactBook`, and name it `Contact Book`.

## 3. Check it

Click **Contact Book**, then **Self-test** (behind **More** once a book is open). It takes a few minutes, works only in a new folder in Temp,
and starts Excel out of sight. Outlook doesn't respond while it runs. The results open in Notepad: you
want `failed 0` on the Tests line and `same as expected` on both the Access file and the Upgrade line. Copy all of it and send it back.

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

**Use these columns** and **Apply review** are there only while a sheet is being imported or has come
back. **More** shows the buttons used less often: New or open book, Cases, tags, settings, Save those
sheets, Show sheets, Book check and Self-test.

| Button | What it does |
| --- | --- |
| New or open book | Makes or opens the `.accdb`. It is remembered |
| Choose case | The case that imports and lists are for. A new name adds the case, and asks when its amicus brief is due (you can leave that blank) |
| Find or edit | Search as you type, by name, other name, tag, person, email or ID; edit one amicus and its people; merge duplicates and delete entries (below) |
| Import a sheet | Reads a past sheet (never changes it) and writes the **Columns**, **Review** and **Categories** sheets. Asks for the date added (below) |
| Use these columns | Reads that past sheet again with the columns as you set them on the **Columns** sheet |
| Apply review | Backs up the book, then saves what the Review sheet says, for an import and for a sheet that came back |
| Show sheets | Brings the sheets forward in Excel |
| List rules | The case's rules for who to approach |
| Build list | Applies the rules and writes the **List** sheet, where you pick contacts with an x. Nothing is saved yet |
| Show list | The case's saved list on the List sheet |
| Save list | Saves the List sheet to the case: who is on it, the contacts picked, notes and progress |
| Attorney sheet | A new workbook of the case's list with sub-headers, for the attorneys |
| Bring back a sheet | Reads an attorney sheet or email sheet that was edited, and puts what changed on the **Review** sheet |
| Generate emails | Opens the window that makes the email sheet and the drafts (below) |
| Mark as sent | After you have sent the drafts: marks those amici Contacted |
| Cases, tags, settings | Opens the small tables as sheets you can edit |
| Save those sheets | Saves the edits |
| Book check | Lists problems: no current contact, mistyped email, contact that may be outdated |

**A list belongs to its case** and stays with it. In **Find or edit**, **Add to this case** puts one amicus
on it. To take someone off, clear On list beside them and press **Save list**. Building a list again
keeps the contacts you picked and leaves off the ones you took off.

**When a sheet has headings of its own**, such as *Address* for the email or *Group/Individual* for the
organization, use the Columns sheet. It has a row for each column of the past sheet, with its heading,
a few examples, and under **Goes to** where the book puts it. Type another field there, then press
**Use these columns** before you edit Review: Review and Categories are made again. One column must go
to Organization. *Ignore* leaves a column out, and *Notes* keeps it as a note. This is for that one
sheet: the usual headings, on the HeadingMap sheet of **Cases, tags, settings**, stay as they are.

**Date added.** Every amicus and every person has one.

- *At an import* you are asked for it, with today's date filled in. Press Enter to keep that, or type an
  older one if the sheet is from a while ago: `2024-03-15`, or just `2024` for January 1. It goes to the
  amici and people the sheet adds. Those already in the book keep theirs.
- *For a sheet you imported before*, press **More**, then **Cases, tags, settings**. The **Import dates**
  sheet has a row for each imported sheet. Type the date under **New date**, then press **Save those
  sheets**. It changes what that import added, but not entries you typed in yourself or whose date you
  changed one by one.
- *For one amicus or person*, change Date added in **Find or edit** and save.

**Contacts that may be outdated** are flagged on the List sheet and in **Book check**. A contact counts
from the date it was last confirmed, or from its date added if nobody has confirmed it since. The limit
is 730 days: `stale_contact_days` on the Settings sheet. An import counts the case's brief date as a
confirmation, but never a later one than the sheet's date added. **Confirmed today** in Find or edit, or
a new email address typed there, starts the count again. Seeing the same address on a newer sheet
doesn't, unless that sheet's case has a brief date.

**Merging** is in the **Find or edit** window.

- *Two amici.* Click the one to keep and press **Merge this amicus**. The button now says, for example,
  **Merge into A10001**. Search for its duplicate, click it, and press that button. After you say Yes
  the book is backed up and the two are one: the one you kept has the people, tags, notes, other names
  and case history of both. Press the button on the first one again to stop.
- *Two people.* The same with **Merge this person**. The two can be under different amici. Excel shows
  both side by side on the **Merge people** sheet, with the details that differ in bold. Under **Keep**,
  type any text, or a P ID to take that person's detail, then press **Apply merges** in the window and
  **Yes** (**No** clears the sheet and merges nothing). The case history of both goes to the one that stays, and emails you don't keep are remembered as earlier
  emails. If they are under different amici, choose the amicus, and say whether the amici should be
  merged too. Two individuals each with one person go this way as well, and become one in one go.
- **Find duplicates** lists pairs that look alike, both amici and people, on the **Duplicates** sheet.
  Type the ID to keep, or *Not the same*, then press **Apply merges**. If both sheets are waiting, the
  one you opened last is applied first, and the window says the other is waiting too.

Outlook itself waits while Find or edit is open. You can close it in the middle of filling in a merge
sheet: open it again later and press **Apply merges**.

**Deleting** is in the **Find or edit** window too. Click the entry and press **Delete amicus** or **Delete
person**. The window says what goes with it and asks first; Enter means No. The book is backed up before
anything is deleted.

- *An amicus* goes with its people, tags, other names, its record in every case, and any amici merged
  into it earlier. Its people's names are also taken out of other amici's records, for example as counsel.
- *A person* is taken off every case's list and record. If they were the only one you were going to
  write to on a case, that case then has nobody picked for the amicus, and you choose someone else.
- *To keep the history* and just stop writing to them, don't delete: set the amicus's Status to **Do not
  contact**, or the person's to **Left**. The book remembers that, and an import can't bring them back
  onto a list. After a deletion, importing an old sheet that has them adds them again.
- *What still has them:* the backup copies beside the book, sheets and drafts you made earlier, and one
  line in the book's change history with the names. **Generate emails** warns you when an email sheet
  still has someone who was deleted; **New** makes a sheet without them.
- *To undo a deletion*, open the backup made just before it, with **New or open book**. Anything you
  saved after that backup isn't in it. An ID is never used again.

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

## Attorney sheets

**Attorney sheet** writes a new Excel file: headings in row 1, a sub-header row for each category, and
seven columns: Organization, Contact, Role, Email, Status, Filing and Notes. Filing lists every past
case the book knows. The IDs are in hidden columns, so they can sort, delete and edit freely.

When it comes back, press **Bring back a sheet**. The book compares it with the copy that went out, and
only what changed goes on the Review sheet. It reads deleted rows, edits, rows and words struck through,
comments, moved rows and added rows. Check the Action column, then press **Apply review**:

| Action | Meaning |
| --- | --- |
| Update | Save the corrected detail |
| Swap | Another contact takes this one's place for the case |
| Drop | Don't use this contact for the case |
| Take off | Take the whole amicus off the case's list |
| New | Add this amicus to the book and the list |
| Note | Keep what they wrote as a note with the case |
| Keep | Leave the book as it is |
| Decide | Your choice is needed first |

"Yes" or "OK" in Status before you have contacted somebody is kept as a note, not as signed on. Words such
as *no*, *remove* or *cut* there mean Take off; the list of words is `review_off_words` in Settings.
Their file is never changed. Edits marked by hand on paper, in a PDF or in Word can't be read: make them
in the Excel file first. Two attorneys' copies can be brought back one after the other.

An email sheet you edited comes back the same way, and a workbook of your own with a Recipients sheet
does too. After applying, the book offers to write the other kind of sheet.

The columns and their order, the tag group used for the sub-headers, what Notes shows, and whether every
contact or only the picked ones appear are the `attorney_...` rows in Settings.

## Generating emails

**Generate emails** opens a second window that stays open while you work in Excel. Nothing is ever sent:
the drafts are files in a folder.

1. **Template**: **Browse** to the `.oft` or `.msg`. **Attachments**: **Add** files that go with every
   email. Both are remembered for the case.
2. **Email sheet**: **New** makes a workbook with a row for each email and a column for each `{Field}` and
   `[Section]` in the template. The book fills in what it knows, such as `{Case}`, `{Court}`, `{Docket}`
   and `{Brief due}`, and names the columns left for you. **Show** opens it in Excel. Save it there.
   **Choose** uses another workbook instead.
3. **Check** lists problems and makes nothing.
4. **Generate** saves the drafts in a new dated folder under `Output`, beside the email sheet, and marks
   those amici Drafted. **Stop** ends it after the draft it is on; what was made is kept.
5. **View emails** and **Open folder** show the last drafts.
6. **Mark as sent**, once they have gone out.

**The next sheet is a copy of your last one**, with only what changed in the book changed, so your wording,
formats and settings stay. Rows of amici no longer on the list go, new ones are added, and it asks
whether to leave out those who already have a draft or were contacted. The template and attachments also
stay as they are on that sheet, unless you chose others in the window since.

**Generate asks first** when the sheet has somebody who isn't on the case's list any more or who was
contacted already, or when you chose another template or attachments after the sheet was made.

An amicus counts as Contacted when you press **Mark as sent**. To count it as soon as its draft is made,
set `counts_as_contacted` to `generated` in Settings.

## Backups

Before every import and merge the book is copied beside itself as
`Contact Book 2026-12-23 141500.accdb`. To go back, open that copy with **New or open book**.
Delete old copies whenever you like.

## Updating to a new version

An update keeps your data. The first time this version opens a book from an older one, it makes a copy
beside it, adds the new tables and columns, and tells you the copy's name. The older version can't open
the book after that, but it can open the copy.

In the editor, right-click each module and class whose name starts
with `CB` and choose **Remove**, answering **No** to exporting. Keep the forms, and paste the new
`CBHome.txt`, `CBForm.txt` and `CBGenerate.txt` over their code (make the form `CBGenerate` if you don't
have it yet). Drag in the new `modules`, compile, save and sign. The
window's title bar shows the version.
