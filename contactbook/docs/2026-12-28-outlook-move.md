# Moving the Contact Book into Outlook

**Why:** the work PC doesn't run macros in Excel. Outlook's macro project already runs TemplateMerge
there. Carter chose the move on 2026-12-28.

**Spec:** the [core design](2026-12-23-contactbook-design.md) still holds. Only what the person
clicks and where the sheets live change. The database, the rules and the sheets' columns stay.

## Design

| Part | Before | Now |
| --- | --- | --- |
| Macros | `Contact Book.xlsm` | Outlook's `Project1`, beside TemplateMerge and the email viewer |
| Home sheet and buttons | A sheet with 14 buttons | `CBHome`, a window that doesn't block Outlook, with the same buttons, what is open, and the last result |
| Review, List and the other sheets | In `Contact Book.xlsm` | `<book> sheets.xlsx`, a plain workbook beside the `.accdb`, in an Excel of its own |
| Results and errors | Message boxes | The window's text box, so a long one isn't cut off |
| What Home remembered | Cells on Home | Windows user settings, as for TemplateMerge |
| File pickers | Excel's, in the same Excel | Excel's, through a hidden one, as in TemplateMerge |
| Self-test results | A new workbook | The window, and a text file opened in Notepad |

Rules for the sheets workbook (`CB_Screens`):

- The macro fills a sheet, saves the workbook, brings Excel forward and says the next step in Excel's
  status bar. The person edits and needn't save: the open sheet is what gets read.
- **A button never acts on a sheet that wasn't open.** If the workbook had been closed, unsaved edits
  are gone, so the button opens it again, changes nothing, and asks for another look.
- If Outlook restarted while Excel stayed open, the macro finds the open workbook again: in the Excel
  Windows names first, else through the file. A copy that only opened out of sight doesn't count.
- When Excel refuses after the database was saved, the answer says it is saved. The tables' sheets then
  can't be saved a second time until they are made again, because their new rows still lack IDs.
- If a cell is being edited, Excel refuses to answer: `Excel is busy. Press Enter in the cell you're
  typing in, then try again.`
- Stamps (book and case) are checked as before.

Shared with TemplateMerge, not copied: `TM_Util`, `TMMap`, `TMSb`, `TM_Excel`, `TM_Win`. So TemplateMerge
version 2026-12-28 or later goes in first, and the Contact Book zip holds only `CB` files.

`CB_OutlookCheck` goes: code inside Outlook uses Outlook's own trusted Application.

## Tasks

Each starts with a failing test and ends with `scripts/check_vba.sh` passing and a commit.

1. **`CB_Screens`** and `CB_TestScreens`: a sheet shown and read back; edits read without saving; the
   workbook closed in between (nothing done, asks again); a wrong stamp; a missing sheet; a second book
   gets its own workbook.
2. **`CB_Ask`** (every question and file picker, with stand-in answers) and **`CB_Main.Press(button)`**,
   which returns what to show. `CB_TestMain` presses the buttons through a whole case: new case, import,
   apply, duplicates, merges, rules, list, export, tables, check; cancelling at each question changes
   nothing.
3. **`CBHome`**, run in LibreOffice through TemplateMerge's stand-in controls: every button presses its
   action, buttons are off while one runs, errors are shown, the window can't close mid-action.
4. **Self-test, checks, scripts and docs:** results as text; `check_vba.sh` loads both tools together;
   `package.sh`; install, first run and README rewritten; the attorney-sheet plan updated.
5. **Independent review** of the move, then fixes.

Only the work PC can show the real windows, Excel coming forward, finding the open workbook again after
an Outlook restart, and the Access engine under Outlook.
