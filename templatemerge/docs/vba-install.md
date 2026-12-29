# Installing TemplateMerge in classic Outlook (VBA)

This puts TemplateMerge inside classic Outlook on Windows as a macro with a small window, and
a viewer for paging through the emails it built. Nothing needs installing and nothing is sent:
it only saves `.oft`/`.msg` files, a `report.txt` and the viewer's `viewer-data.txt` into a
dated folder. Apart from the viewer it works exactly like the Python version.

You need classic Outlook (not "New Outlook") and Excel on the same PC. Allow about 20 minutes
the first time.

## 1. Get the files

1. Open <https://github.com/Celsian4/outreach_automation> (sign in to GitHub),
   click **Code > Download ZIP**, and unzip it, for example to
   `Documents\TemplateMerge`.
   If you were sent a link to another branch (a version that isn't merged into this one yet,
   such as `feature/email-viewer` for the first version with the viewer), open that link
   instead and download its ZIP the same way.
2. You will use two folders from it: `templatemerge\vba` (the macro) and `templatemerge\vba\tests`
   (the self-test). (In a download of the older `feature/vba` branch they are `vba` and
   `vba\tests` at the top.)

## 2. Put the code into Outlook

1. In Outlook press **Alt+F11**. The Visual Basic editor opens. On the left is the
   **Project** pane with `Project1 (VbaProject.OTM)`; if it's missing, choose **View > Project Explorer**.
2. **Make the window.** Choose **Insert > UserForm**. Press **F4** to show **Properties** and
   change **(Name)** from `UserForm1` to `TMForm`. Press **F7** to open its code, select
   everything there, delete it, and paste the whole of `vba\TMForm.txt` (open it in Notepad,
   **Ctrl+A**, **Ctrl+C**). Inserting a UserForm also adds the "Microsoft Forms 2.0" library
   the window needs.
   **Make the viewer's window** the same way: **Insert > UserForm** again, name this one
   `TMViewForm`, and replace its code with the whole of `vba\TMViewForm.txt`. Leave both forms
   empty in the designer: the code adds the buttons and boxes when a window opens.
3. **Import the modules.** In File Explorer open the `vba` folder, select every `.bas` and
   `.cls` file (27 files), and drag them onto `Project1` in the Project pane. Do the same with
   the 17 `.bas`/`.cls` files in `vba\tests`. If dragging doesn't work on your PC, use
   **File > Import File...** (**Ctrl+M**) once per file.
   Don't import `TMForm.txt`, `TMViewForm.txt`, `cases.txt`, the `.xlsx`, the `.md` files or
   anything in `vba\lo-stubs` (that folder is only for the automated checks).
4. Choose **Debug > Compile Project1**. Nothing should happen (no message means no errors).
   If a line turns yellow or red, take a screenshot of it and send it back.
5. Press **Ctrl+S** to save.

## 3. Sign the macro so Outlook runs it

Your Outlook is set to "Notifications for digitally signed macros, all other macros disabled",
so the macro needs a signature. A self-made certificate is enough for your own PC.

1. Close the editor. In File Explorer open
   `C:\Program Files\Microsoft Office\root\Office16` and run **SELFCERT.EXE**
   (on some PCs it's under `C:\Program Files (x86)\Microsoft Office\root\Office16`).
   Type a name such as `TemplateMerge` and click **OK**.
2. Back in Outlook press **Alt+F11**, choose **Tools > Digital Signature... > Choose...**,
   pick `TemplateMerge`, click **OK** twice, then **Ctrl+S**.
3. Quit Outlook completely and start it again. The first time you click the TemplateMerge
   button (step 4), Outlook shows a security notice: choose
   **Trust all documents from this publisher**.

If your PC won't let you sign or trust it: **File > Options > Trust Center > Trust Center
Settings... > Macro Settings > Notifications for all macros**, then restart Outlook and choose
**Enable macros** when asked.

After any change to the code (an update), sign it again (step 3.2): Outlook drops the
signature when the code changes.

## 4. Add the button

1. In Outlook choose **File > Options > Quick Access Toolbar**.
2. Under **Choose commands from** pick **Macros**, select `Project1.TemplateMerge`, click
   **Add >>**, then **Modify...**: pick an icon and set the display name to `TemplateMerge`.
   Click **OK** twice.
3. If you don't see the Quick Access Toolbar, right-click the ribbon and choose
   **Show Quick Access Toolbar**.
4. Optional: add `Project1.TemplateMerge_Viewer` the same way, named `View emails`. It opens
   the viewer on the last batch you built without going through the TemplateMerge window.

## 5. Run the self-test

1. Click **TemplateMerge**. The window opens; its title bar shows the version, for example
   `TemplateMerge (version 2026-12-29.3)`. (A title of just `TemplateMerge` means code from before
   2026-12-23; the viewer came with 2026-12-28 and the navy-and-white look with 2026-12-29.)
2. Click **Self-test**. When it asks for `cases.txt`, pick the one in `vba\tests`.
   It takes about a minute and starts Excel hidden in the background.
   An empty Excel window comes to the front with the file picker on top; it closes by itself
   afterwards.
3. Expected in the report box, at the top:
   `Passed 894 of 894; failed 0; not wired 0` (the number may differ by version; what matters
   is `failed 0`) and further down `Office checks: passed 2; failed 0`.
   The full text is also in `vba\tests\results.txt`. If anything failed, send that file back.

## Updating to a new version

1. Download and unzip the new ZIP (step 1).
2. In the editor, right-click each `TM...` module and class under `Project1` (everything under
   **Modules** and **Class Modules** whose name starts with `TM`) and choose **Remove TM...**,
   answering **No** to "export before removing". Keep the forms: replace the code of `TMForm`
   with the new `TMForm.txt` and the code of `TMViewForm` with the new `TMViewForm.txt`
   (step 2.2, without inserting a new form). If there is no `TMViewForm` yet (code from before
   2026-12-28), make it now as step 2.2 says.
3. Import the new files (step 2.3), compile, save, and sign again (step 3.2).
4. Click **TemplateMerge** and check the version in the title bar, then run **Self-test**. If
   it asks for `cases.txt`, pick the one in the new folder: it no longer accepts another version's.
   (Versions up to 2026-12-29 used the old folder's file without asking, and showed failures that
   weren't there. Rename the old unzipped folder first there.)

## Using it

1. **New workbook...** writes a starter workbook where you choose and opens it in Excel. Its
   tabs are the same as the Python version's: Settings, Attachments, Recipients
   (see the README's Workbook reference).
2. Fill it in, **save it in Excel**, then in the window click **Check**. Only the saved file is
   read, so unsaved changes in Excel are not seen.
3. Click **Build**. The emails go into a new dated folder under the Output folder;
   **Open output folder** shows it. **Stop** ends a build after the current email; the
   emails saved so far stay, and `report.txt` says where it stopped.
4. Click **View emails** to page through what was built (next section).

## Viewing a batch

**View emails** closes the TemplateMerge window and opens the viewer on the batch you just
built. If you haven't built since opening the window, it opens the last batch built on this PC,
or asks for a folder of emails when there is none.

* The left side shows one email: To, CC, BCC, Subject and Attachments, and under them the body
  with its pictures. The right side shows the **data entry fields**: every filled-in cell of
  the Recipients row that email was built from, under its column heading, in the workbook's
  column order. Empty cells are left out.
* **< Previous** and **Next >** move through the emails in workbook order. The left and right
  arrow keys do the same while either button has the focus (it does when the viewer opens and
  after a click on either). The list beside them jumps straight to any email.
* **Open in Outlook** opens the email shown, as a double-click on its file does. The viewer is
  not a blocking window, so Outlook stays usable while it is open.
* **Other batch...** shows another folder of emails, for example an earlier build.
* **Show plain text** swaps the body for the email's plain text, and **Show web view** swaps
  it back. The viewer remembers which you last chose.

The viewer only reads. It can't send, and it never changes an email file, the workbook or the
template. Each email is opened in Outlook's memory and discarded, as Check does with the
template, so nothing appears in Drafts.

Three things to know:

* The body is drawn by Windows' web view, not by Outlook's own editor, so spacing and fonts can
  differ slightly from what Outlook shows. **Open in Outlook** shows the real thing. If the
  web view can't show an email, the viewer shows that email's plain text instead and tries the
  web view again on the next one. If the body area stays blank, click **Show plain text**. On
  a PC that doesn't allow the web view at all, the button reads **Plain text only**.
* The fields come from `viewer-data.txt`, which Build writes into the batch's folder beside
  `report.txt`. It holds the row values as they were at build time, so later changes to the
  workbook don't show. A batch built before the viewer was installed has no such file: its
  emails still show, without fields. If you rename an email file, its fields no longer show.
* `viewer-data.txt` is plain text holding every filled-in cell of the built rows, including
  columns that are only notes to yourself. Delete it before sharing a batch's folder with
  someone who shouldn't see those.
