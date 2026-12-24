# Installing TemplateMerge in classic Outlook (VBA)

This puts TemplateMerge inside classic Outlook on Windows as a macro with a small window.
Nothing needs installing and nothing is sent: it only saves `.oft`/`.msg` files and a
`report.txt` into a dated folder, exactly like the Python version.

You need classic Outlook (not "New Outlook") and Excel on the same PC. Allow about 20 minutes
the first time.

## 1. Get the files

1. Open <https://github.com/Celsian4/outreach_automation/tree/feature/templatemerge> (sign in to GitHub),
   click **Code > Download ZIP**, and unzip it, for example to
   `Documents\TemplateMerge`.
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
3. **Import the modules.** In File Explorer open the `vba` folder, select every `.bas` and
   `.cls` file (24 files), and drag them onto `Project1` in the Project pane. Do the same with
   the 16 `.bas`/`.cls` files in `vba\tests`. If dragging doesn't work on your PC, use
   **File > Import File...** (**Ctrl+M**) once per file.
   Don't import `TMForm.txt`, `cases.txt`, the `.xlsx`, the `.md` files or anything in
   `vba\lo-stubs` (that folder is only for the automated checks).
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

## 5. Run the self-test

1. Click **TemplateMerge**. The window opens; its title bar shows the version, for example
   `TemplateMerge (version 2026-12-23)`. (A title of just `TemplateMerge` means code from before
   2026-12-23.)
2. Click **Self-test**. The first time it asks for `cases.txt`: pick the one in `vba\tests`.
   It takes about a minute and starts Excel hidden in the background.
   An empty Excel window comes to the front with the file picker on top; it closes by itself
   afterwards.
3. Expected in the report box, at the top:
   `Passed 796 of 796; failed 0; not wired 0` (the number may differ by version; what matters
   is `failed 0`) and further down `Office checks: passed 2; failed 0`.
   The full text is also in `vba\tests\results.txt`. If anything failed, send that file back.

## Updating to a new version

1. Download and unzip the new ZIP (step 1).
2. In the editor, right-click each `TM...` module under `Project1` and choose
   **Remove TM...**, answering **No** to "export before removing". Keep `TMForm`, but replace
   its code with the new `TMForm.txt` (step 2.2, without inserting a new form).
3. Import the new files (step 2.3), compile, save, and sign again (step 3.2).

## Using it

1. **New workbook...** writes a starter workbook where you choose and opens it in Excel. Its
   tabs are the same as the Python version's: Settings, Attachments, Recipients
   (see the README's Workbook reference).
2. Fill it in, **save it in Excel**, then in the window click **Check**. Only the saved file is
   read, so unsaved changes in Excel are not seen.
3. Click **Build**. The emails go into a new dated folder under the Output folder;
   **Open output folder** shows it. **Stop** ends a build after the current email; the
   emails saved so far stay, and `report.txt` says where it stopped.
