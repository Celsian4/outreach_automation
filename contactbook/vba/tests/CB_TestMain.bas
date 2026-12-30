Attribute VB_Name = "CB_TestMain"
' Presses the window's buttons through a whole case, answering the questions, with the book in
' memory and the sheets workbook of CB_TestScreens.
Option Explicit

Private mAnswers As CBFakeAnswers
Private mStore As CBFakeStore

' Presses a button with these answers ("|" apart, nothing = Cancel) and returns what it says.
Private Function Press(ByVal button As String, ByVal answers As String) As String
    mAnswers.Give answers
    Press = CB_Main.Press(button)
    If mAnswers.Unused() > 0 And Len(answers) > 0 Then CB_T.Truth False, button & " left " & mAnswers.Unused() & " answers unused"
End Function

Private Sub Same(ByVal what As String, ByVal button As String, ByVal answers As String)
    Dim before As String
    before = mStore.Dump()
    CB_T.EqNote Press(button, answers), "Cancelled.", what
    CB_T.EqNote mStore.Dump(), before, what & " changes nothing"
End Sub

Private Function Past(ByVal folder As String, ByVal name As String) As String
    Dim grids As Collection, xl As Object
    Past = TM_Util.PathJoin(folder, name)
    Set grids = New Collection
    grids.Add CB_TestSheets.Sample("Organization")
    If name = "two sheets.xlsx" Then grids.Add CB_TestSheets.Sample("Name")
    Set xl = CB_Excel.NewHidden()
    If grids.Count = 1 Then
        CB_Excel.WriteNewWorkbook xl, Past, Array("Amici"), grids
    Else
        CB_Excel.WriteNewWorkbook xl, Past, Array("Old", "Amici"), grids
    End If
    CB_Excel.CloseHidden xl
End Function

Public Sub Run()
    RunPart 1
End Sub

' An attorney sheet out and back, in its own module since it takes long.
Public Sub RunReturns()
    RunPart 2
End Sub

' From a list to drafts, through the Generate emails window's buttons.
Public Sub RunDrafts()
    RunPart 3
End Sub

Private Sub RunPart(ByVal part As Long)
    Dim folder As String, files As String
    files = CB_TestExcel.TestFolder
    If Len(files) = 0 Then
        files = Environ("CB_TEST_DIR")            ' set by check_vba.sh
        If Len(files) = 0 Then Exit Sub
        Set CB_Excel.FakeExcel = Application
    End If
    On Error GoTo Failed
    CB_Main.Leave                         ' the self-test can run while a real book is open
    folder = CB_TestScreens.Begin()
    Set mAnswers = New CBFakeAnswers
    Set CB_Ask.Fake = mAnswers
    Set CB_Main.FakeState = New TMMap
    Set mStore = New CBFakeStore
    Set CB_Main.FakeStore = mStore
    If part = 1 Then
        Steps folder, files
    ElseIf part = 2 Then
        RoundTrip folder, files
    Else
        DraftSteps folder, files
    End If
    PutBack
    Exit Sub
Failed:
    CB_T.Stopped Err.Description
    PutBack
End Sub

Private Sub PutBack()
    CB_TestScreens.Finish
    CB_Main.Leave
    Set CB_Excel.FakeExcel = Nothing
    Set CB_Ask.Fake = Nothing
    Set CB_Main.FakeState = Nothing
    Set CB_Main.FakeStore = Nothing
    Set CB_Main.FakeOutlook = Nothing
    Set CB_Main.Progress = Nothing
    CB_Excel.FakeUnsaved = ""
End Sub

' Excel stops answering, as while a cell is being typed in: before a button has saved, and after.
Private Sub ExcelRefuses()
    Dim fake As Object, before As String, text As String, tables As Long
    Set fake = CB_Screens.SheetsFile
    tables = UBound(Split(CB_Edit.EDIT_TABLES, " ")) + 2       ' and Import dates
    CB_T.Start "ExcelRefuses"
    text = Press("Cases, tags, settings", "")
    CB_TestScreens.TypeIn "Cases", mStore.Rows("Cases").Count + 2, CB_Edit.TableGrid(mStore, "Cases").ColumnOf("ShortName"), "Poe v. City"
    before = mStore.Dump()
    fake.Allow = 0
    CB_T.Eq Press("Save those sheets", ""), "Excel is busy. Press Enter in the cell you're typing in, then try again."
    CB_T.EqNote mStore.Dump(), before, "nothing saved"

    fake.Allow = tables
    text = Press("Save those sheets", "")
    fake.Allow = -1
    CB_T.Has text, "Cases: 1 added"
    CB_T.Has text, "The changes are saved, but Excel couldn't refresh the sheets."
    CB_T.Truth Not CB_Main.Problem, "saved, so not a problem"
    before = mStore.Dump()
    CB_T.Has Press("Save those sheets", ""), "These sheets were saved already"
    CB_T.EqNote mStore.Dump(), before, "the new case isn't added twice"
    text = Press("Cases, tags, settings", "")
    CB_T.Has Press("Save those sheets", ""), "Cases: 0 added"

    mStore.Insert "Amici", CB_Schema.RowOf("AmicusName", "Prof. Dee Lnae", "Kind", "Individual", "Status", "Active")
    mStore.Insert "Amici", CB_Schema.RowOf("AmicusName", "Exmaple Rights League", "Kind", "Organization", "Status", "Active")
    text = Press("Find duplicates", "")
    CB_TestScreens.TypeIn "Duplicates", 2, 7, "Not the same"
    fake.Allow = 1
    text = Press("Apply merges", "")
    fake.Allow = -1
    CB_T.Truth Not CB_Main.Problem, "applied, so not a problem"
    CB_T.Has text, "Excel couldn't clear"
End Sub

' The only file in the folder whose name ends like this.
Private Function Written(ByVal text As String, ByVal folder As String) As String
    Dim at As Long, rest As String
    at = InStr(text, "Saved in " & folder & ":" & vbLf)
    If at = 0 Then Exit Function
    rest = Mid$(text, at + Len("Saved in " & folder & ":" & vbLf))
    Written = TM_Util.PathJoin(folder, Left$(rest, InStr(rest, ".xlsx") + 4))
End Function

Private Function Bytes(ByVal path As String) As String
    Dim n As Integer, b() As Byte, i As Long, sum As Double
    n = FreeFile
    Open path For Binary Access Read As #n
    ReDim b(0 To LOF(n) - 1)
    Get #n, , b
    Close #n
    For i = 0 To UBound(b)
        sum = sum * 3 + b(i)
        sum = sum - Int(sum / 1000003) * 1000003
    Next i
    Bytes = UBound(b) & ":" & sum
End Function

Private Sub RoundTrip(ByVal folder As String, ByVal files As String)
    Dim text As String, path As String, edited As String, xl As Object, wb As Object, ws As Object, before As String, g As CBGrid, grids As Collection, own As String, sum As String
    CB_Main.FakeState.Add "Book", TM_Util.PathJoin(folder, "Round.accdb")
    Set mStore = CB_TestAttorney.TwoPicked()
    Set CB_Main.FakeStore = mStore
    CB_T.Has Press("Choose case", "C1001"), "C1001"

    CB_T.Start "AttorneySheetPressed"
    Same "no folder", "Attorney sheet", ""
    text = Press("Attorney sheet", files)
    CB_T.Has text, "attorney sheet.xlsx (4 amici)"
    path = Written(text, files)
    CB_T.Truth TM_Util.FileExists(path), path

    CB_T.Start "RoundTrip"
    edited = Replace(path, ".xlsx", " (JD edits).xlsx")
    Set xl = CB_Excel.NewHidden()
    Set wb = xl.Workbooks.Open(path)
    Set ws = wb.Worksheets(1)
    ws.Cells(5, 4).Value = "ann@new.example"
    ws.Rows(7).Delete
    wb.SaveAs edited, 51
    wb.Close False
    CB_Excel.CloseHidden xl
    sum = Bytes(edited)
    Same "no file", "Bring back a sheet", ""
    before = mStore.Dump()
    text = Press("Bring back a sheet", edited)
    CB_T.Has text, "2 rows to review."
    CB_T.Has text, "Nothing is saved yet"
    CB_T.EqNote mStore.Dump(), before, "comparing saves nothing"
    CB_T.Eq CB_Main.State("ImportKind") & CB_Main.State("ImportCase"), "attorneyC1001 Doe v. Sample"
    CB_T.Eq CB_TestScreens.Cell("Review", 2, 3) & "|" & CB_TestScreens.Cell("Review", 3, 3), "Update|Take off"
    CB_T.Has Press("Use these columns", ""), "not an import"
    Same "keep it", "Bring back a sheet", "no"
    text = Press("Apply review", "yes|" & files)
    CB_T.Has text, "Took 1 off the list, updated 1."
    CB_T.Has mAnswers.Asked, "Write the email sheet now?"
    CB_T.EqNote Bytes(edited), sum, "the attorneys' file is as it was"
    CB_T.Eq CB_Main.State("ImportFile") & CB_Main.State("ImportKind"), ""
    Set xl = CB_Excel.NewHidden()
    Set g = CB_Excel.ReadGrid(xl, Written(text, files), "Recipients")
    CB_Excel.CloseHidden xl
    CB_T.EqNote g.RowCount() & g.Under(2, "To") & g.Under(2, "Organization"), "4ann@new.exampleExample Rights League", "three emails, the new address, without the deleted one"
    CB_T.Has Press("Bring back a sheet", edited & "|no"), "Nothing was changed on this sheet."

    CB_T.Start "EmailToAttorney"
    own = TM_Util.PathJoin(files, "my emails.xlsx")
    Set g = New CBGrid
    g.Init 4
    g.AddRow Array("Email", "Name", "Organization", "Docket")
    g.AddRow Array("hal@bright.example", "Hal Orr", "Bright Line Forum", "1")
    g.AddRow Array("ida@policy.example", "Ida Moss", "Test Policy Center", "1")
    Set grids = New Collection
    grids.Add g
    grids.Add CB_TestSheets.Sample("Organization")
    Set xl = CB_Excel.NewHidden()
    CB_Excel.WriteNewWorkbook xl, own, Array("Recipients", "Settings"), grids
    CB_Excel.CloseHidden xl
    CB_T.Has Press("Bring back a sheet", own), "2 rows to review. The book has no copy of this sheet"
    text = Press("Apply review", "yes|" & files)
    CB_T.Has text, "Added 2."
    CB_T.Has mAnswers.Asked, "Write the attorney sheet now?"
    CB_T.Has text, "attorney sheet.xlsx (5 amici)"

    CB_T.Start "WrongCaseSheet"
    CB_T.Has Press("Choose case", "Poe v. City|yes|"), "Poe v. City"
    CB_T.Has Press("Bring back a sheet", edited), "This sheet was written for C1001 Doe v. Sample. Choose that case first."
End Sub

' A made-up template file Outlook "has", with these markers.
Private Function OftFile(ByVal ol As TMFakeOutlook, ByVal files As String, ByVal name As String, ByVal html As String) As String
    Dim info As TMTemplateInfo
    OftFile = TM_Util.PathJoin(files, name)
    TM_Util.WriteUtf8File OftFile, "made up"
    Set info = CB_TestGenerate.Template("{Case}", html)
    info.Path = OftFile
    ol.Templates.Add OftFile, info
End Function

Private Function Recipients(ByVal path As String) As CBGrid
    Dim xl As Object
    Set xl = CB_Excel.NewHidden()
    Set Recipients = CB_Excel.ReadGrid(xl, path, "Recipients")
    CB_Excel.CloseHidden xl
End Function

Private Function TryDelete(ByVal amicusId As Long) As String
    On Error GoTo Failed
    TryDelete = CB_Main.DeleteAmicus(amicusId)
    Exit Function
Failed:
    TryDelete = "ERROR " & Err.Description
End Function

Private Function Outcome(ByVal amicusId As Long) As String
    Outcome = CB_Apply.FindListing(mStore, 1001, amicusId, "Listed by us").GetText("Outcome")
End Function

Private Sub DraftSteps(ByVal folder As String, ByVal files As String)
    Dim ol As TMFakeOutlook, one As String, two As String, note As String, text As String, first As String, second As String, d As TMMap, own As String, g As CBGrid, before As String, xl As Object, wb As Object, i As Long
    CB_Main.FakeState.Add "Book", TM_Util.PathJoin(folder, "Drafts.accdb")
    Set mStore = CB_TestSaved.ListBook()
    Set CB_Main.FakeStore = mStore
    Set ol = New TMFakeOutlook
    Set CB_Main.FakeOutlook = ol
    one = OftFile(ol, files, "One.oft", "<p>Dear {First name}, {Why them}</p>")
    two = OftFile(ol, files, "Two.oft", "<p>Dear {First name} of {Court}</p>")
    note = TM_Util.PathJoin(files, "Note.pdf")
    TM_Util.WriteUtf8File note, "made up"

    CB_T.Start "DraftsNeedACase"
    CB_T.Eq CB_Main.Drafts().GetText("Case"), ""
    CB_T.Has Press("Choose template", ""), "Choose the case first"
    CB_T.Has Press("Generate emails", "C1001"), "window is for C1001 Doe v. Sample."
    CB_T.Eq CB_Main.Drafts().GetText("Case"), "C1001 Doe v. Sample"
    CB_T.Has Press("Check emails", ""), "There is no email sheet yet. Press New"
    CB_T.Has Press("Open drafts folder", ""), "No drafts have been generated for C1001"

    CB_T.Start "TemplateAndFiles"
    Same "no template picked", "Choose template", ""
    text = Press("Choose template", one)
    CB_T.Has text, "is One.oft." & vbLf & "Its fields: Case, First name, Why them."
    Same "no file picked", "Add attachment", ""
    CB_T.Has Press("Add attachment", note), "Note.pdf goes with every email."
    CB_T.Has Press("Add attachment", note), "attached already"
    CB_Main.Choice = ""
    CB_T.Has Press("Remove attachment", ""), "Click the attachment to remove first."
    Set d = CB_Main.Drafts()
    CB_T.Eq d.GetText("Template") & "|" & TM_Util.JoinList(d.Item("Files"), ";") & "|" & d.GetText("Sheet"), one & "|" & note & "|"
    CB_T.EqNote CB_Edit.TableGrid(mStore, "Cases").ColumnOf("TemplatePath"), 0, "an old Cases sheet can't undo the choice"

    CB_T.Start "NewSheetForTemplate"
    Same "no folder", "New email sheet", ""
    text = Press("New email sheet", files)
    first = Written(text, files)
    CB_T.Has text, "Fill in: Why them."
    CB_T.EqNote mStore.Find("Cases", 1001).GetText("SheetFolder"), files, "kept with the case"
    CB_T.EqNote CB_Main.Drafts().GetText("Sheet"), first, "in use now"
    CB_T.Truth Recipients(first).ColumnOf("Why them") > 0, "a column for the template's own field"
    CB_T.Has Press("Show email sheet", ""), "save it there before"
    CB_T.Eq CB_Main.Opened, first

    CB_T.Start "SaveFirst"
    CB_Excel.FakeUnsaved = first
    If Not CB_TestScreens.OnReal() Then
        Same2 "Check emails", "Save the email sheet first"
        Same2 "Generate drafts", "Save the email sheet first"
        Same2 "New email sheet", "Save the email sheet first"
    End If
    CB_Excel.FakeUnsaved = ""

    CB_T.Start "CheckAndGenerate"
    before = mStore.Dump()
    text = Press("Check emails", "")
    CB_T.Has text, "Why them"
    CB_T.EqNote ol.Calls.Count & " " & (mStore.Dump() = before), "0 True", "checking makes nothing"
    text = Press("Generate drafts", "")
    CB_T.Has text, "No drafts were made."
    CB_T.EqNote mStore.Dump() = before, True, "blank fields stop every row"
    second = TM_Util.PathJoin(files, "filled.xlsx")
    Set xl = CB_Excel.NewHidden()
    Set wb = xl.Workbooks.Open(first)
    For i = 2 To 5
        wb.Worksheets("Recipients").Cells(i, Recipients(first).ColumnOf("Why them")).Value = "because"
    Next i
    wb.SaveAs second, 51
    wb.Close False
    CB_Excel.CloseHidden xl
    CB_T.Has Press("Choose email sheet", second), "now use filled.xlsx"
    text = Press("Generate drafts", "")
    CB_T.Has text, "4 drafts saved in "
    CB_T.Has text, "Nothing was sent."
    CB_T.Has text, "4 marked Drafted on the list."
    CB_T.EqNote mAnswers.Asked, "", "nothing to ask"
    CB_T.Eq ol.Calls.Count, 4
    CB_T.Eq Outcome(10001), "Drafted"
    CB_T.Has Press("Open drafts folder", ""), "Opening "
    CB_T.EqNote CB_Main.Opened, CB_Main.DraftsFolder(), "the new folder"
    CB_T.Truth TM_Util.FileExists(TM_Util.PathJoin(CB_Main.DraftsFolder(), "viewer-data.txt")), "for View emails"

    CB_T.Start "DraftedAndAgain"
    CB_T.Eq Press("Generate drafts", "no"), "Cancelled."
    CB_T.Has mAnswers.Asked, "They have a draft already, so this makes another: Example Rights League; "
    Same "everyone done", "New email sheet", "yes|no"
    CB_T.Has mAnswers.Asked, "Everyone on the list already has a draft or was contacted."

    CB_T.Start "SentAndAgain"
    CB_T.Has Press("Mark as sent", "yes"), "4 marked Contacted"
    CB_T.Eq Press("Generate drafts", "no"), "Cancelled."
    CB_T.Has mAnswers.Asked, "Contacted already: Example Rights League; "
    CB_T.EqNote ol.Calls.Count, 4, "nobody gets a second draft unasked"
    CB_Lists.TakeOff mStore, 1001, 10001, "self-test"
    CB_T.Has Press("Check emails", ""), "Not on the case's list: Example Rights League."

    CB_T.Start "ChangedAfterTheSheet"
    CB_TestSaved.SetAll mStore, "Listed"
    text = Press("Choose template", two)
    CB_Main.Choice = note
    CB_T.Has Press("Remove attachment", ""), "Note.pdf isn't attached any more."
    text = Press("Check emails", "")
    CB_T.Has text, "uses the template One.oft, not Two.oft"
    CB_T.Has text, "still has the old ones"

    CB_T.Start "SecondSheet"
    mStore.Update "Listings", CB_Apply.FindListing(mStore, 1001, 10002, "Listed by us").Item("ListingID"), CB_Schema.RowOf("Outcome", "Contacted")
    Same "not a copy of mine", "New email sheet", "no"
    CB_T.Has mAnswers.Asked, "not of filled.xlsx, which you chose"
    Same "no answer about the others", "New email sheet", "yes|"
    CB_T.Has mAnswers.Asked, "1 organization already has a draft or was contacted. Leave it out?"
    text = Press("New email sheet", "yes|yes")
    own = CB_Main.Drafts().GetText("Sheet")
    CB_T.Truth own <> first And own <> second, "a new file in use"
    CB_T.EqNote InStr(TM_Util.JoinList(Column(Recipients(own), "Organization"), "|"), "Example Rights League"), 0, "without the one off the list"
    CB_T.Truth Recipients(own).ColumnOf("Court") > 0, "a column for the new template"
    text = Press("Check emails", "")
    CB_T.EqNote InStr(text, "One.oft") + InStr(text, "old ones") + InStr(text, "Contacted already"), 0, "the new sheet has the new choice"

    CB_T.Start "GoneFiles"
    CB_T.Has Press("Choose email sheet", TM_Util.PathJoin(files, "filled.xlsx")), "now use"
    Kill second
    CB_T.Has Press("Check emails", ""), "The email sheet isn't there any more"
    Kill two
    CB_T.Has Press("New email sheet", "yes"), "The template isn't there any more"

    CB_T.Start "NotAnEmailSheet"
    text = Past(files, "not an email sheet.xlsx")
    Same2With "Choose email sheet", text, "has no Recipients sheet"
End Sub

Private Function Column(ByVal g As CBGrid, ByVal heading As String) As Collection
    Dim out As Collection, r As Long
    Set out = New Collection
    For r = 2 To g.RowCount()
        out.Add g.Under(r, heading)
    Next r
    Set Column = out
End Function

' Refused with this text, and nothing changes.
Private Sub Same2(ByVal button As String, ByVal text As String)
    Same2With button, "", text
End Sub

Private Sub Same2With(ByVal button As String, ByVal answers As String, ByVal text As String)
    Dim before As String
    before = mStore.Dump()
    CB_T.Has Press(button, answers), text
    CB_T.EqNote mStore.Dump() = before, True, button & " changes nothing"
End Sub

Private Sub Steps(ByVal folder As String, ByVal files As String)
    Dim book As String, one As String, two As String, text As String, sheets As Object, odd As String, grids As Collection, xl As Object, id As Long, before As String
    book = TM_Util.PathJoin(folder, "Main.accdb")
    one = Past(files, "past.xlsx")
    two = Past(files, "two sheets.xlsx")

    CB_T.Start "ButtonsNeedABook"
    CB_T.Eq Press("Find duplicates", ""), "Press New or open book first."
    CB_T.Truth CB_Main.Problem, "said as a problem"
    CB_T.Has Press("Nonsense", ""), "no button called Nonsense"

    CB_T.Start "OpenBook"
    CB_T.Eq Press("New or open book", ""), "Cancelled."
    CB_T.Eq Press("New or open book", "no|"), "Cancelled."
    CB_T.Eq Press("New or open book", "no|" & book), "The contact book is open: " & book
    CB_T.Truth Not CB_Main.Problem, "not a problem"
    CB_T.Eq CB_Main.State("Book"), book
    CB_Schema.SeedDefaults mStore
    CB_T.Start "SaysItUpgraded"
    mStore.CopyMade = "C:\Books\Main 2026-12-29.accdb"
    CB_T.Has Press("Find duplicates", ""), "brought up to date for this version. A copy from before is C:\Books\Main 2026-12-29.accdb."
    CB_T.EqNote Press("Find duplicates", ""), "No likely duplicates.", "said once"

    CB_T.Start "ChooseCase"
    Same "no name", "Choose case", ""
    Same "a new name, not added", "Choose case", "Doe v. Sample|no"
    CB_T.Eq Press("Choose case", "Doe v. Sample|yes|soon"), "The brief due date must be a date such as 2026-06-01, not ""soon"". Nothing was saved."
    CB_T.Eq Press("Choose case", "Doe v. Sample|yes|2026-06-01"), "The case is C1001 Doe v. Sample."
    CB_T.Eq CB_Main.State("Case"), "C1001 Doe v. Sample"
    CB_T.Eq Press("Choose case", "c1001"), "The case is C1001 Doe v. Sample."

    CB_T.Start "Import"
    CB_T.Has Press("Apply review", ""), "There is nothing to apply. Press Import a sheet or Bring back a sheet first."
    Same "not this case", "Import a sheet", "no"
    Same "no file", "Import a sheet", "yes|"
    Same "no sheet chosen", "Import a sheet", "yes|" & two & "|"
    CB_T.Has Press("Import a sheet", "yes|" & two & "|7"), "There is no sheet number 7."
    CB_T.Has mAnswers.Asked, "2  Amici"
    Same "no date", "Import a sheet", "yes|" & one & "|"
    text = Press("Import a sheet", "yes|" & one & "|soon|2024-03-15")
    CB_T.Has mAnswers.Asked, "not ""soon"""
    CB_T.Has mAnswers.Asked, "Date added for new amici and contacts from past.xlsx"
    CB_T.Has text, "will have the date added 2024-03-15"
    CB_T.Has text, "Nothing is saved yet"
    CB_T.Has text, "press Apply review"
    CB_T.Eq CB_Main.State("ImportFile") & " for " & CB_Main.State("ImportCase"), "past.xlsx for C1001 Doe v. Sample"
    Same "keep the first import", "Import a sheet", "no"
    CB_T.Has mAnswers.Asked, "The import of past.xlsx is still on the Review sheet"
    CB_T.Has Press("Apply review", ""), "Added 2 amici"
    CB_T.Eq mStore.Find("Amici", 10001).GetText("Added") & " " & mStore.Find("People", 10001).GetText("Added"), "2024-03-15 2024-03-15"
    CB_T.EqNote CB_Main.State("ImportFile") & CB_Main.State("ImportAdded"), "", "nothing left to apply"
    CB_T.Has Press("Apply review", ""), "There is nothing to apply"

    CB_T.Start "ColumnsPressed"
    odd = TM_Util.PathJoin(files, "odd.xlsx")
    Set grids = New Collection
    grids.Add CB_TestSheets.OddSample()
    Set xl = CB_Excel.NewHidden()
    CB_Excel.WriteNewWorkbook xl, odd, Array("Amici"), grids
    CB_Excel.CloseHidden xl
    CB_T.Has Press("Use these columns", ""), "There is no sheet being imported"
    CB_T.Has Press("Import a sheet", "yes|" & odd & "|2026-12-23"), "type Organization under Goes to"
    CB_T.Truth Not CB_Main.Problem, "not a problem, a question"
    CB_T.Has Press("Apply review", ""), "Say what the columns of odd.xlsx are first"
    CB_T.Has Press("Use these columns", ""), "exactly one column"
    CB_TestScreens.TypeIn "Columns", 2, 4, "Organization"
    CB_T.Has Press("Use these columns", ""), "Read again with your columns"
    CB_TestScreens.TypeIn "Columns", 4, 4, "Email"
    Same "keep the review", "Use these columns", "no"
    before = mStore.Dump()
    CB_T.Has Press("Apply review", ""), "The Columns sheet was changed after Review was made"
    CB_T.Eq mStore.Dump(), before
    CB_T.Has Press("Use these columns", "yes"), "then press Apply review"
    CB_T.Has Press("Apply review", ""), "matched 2"
    CB_T.Has Press("Use these columns", ""), "There is no sheet being imported"

    CB_T.Start "Merge"
    mStore.Insert "Amici", CB_Schema.RowOf("AmicusName", "Exmaple Rights League", "Kind", "Organization", "Status", "Active")
    CB_T.Has Press("Find duplicates", ""), "Merged into"
    CB_TestScreens.TypeIn "Duplicates", 2, 7, "A10001"
    CB_T.Eq Press("Apply merges", ""), "Merged 1."
    CB_T.Eq Press("Find duplicates", ""), "No likely duplicates."
    CB_T.Has Press("Apply merges", ""), "There is nothing to merge yet"

    CB_T.Start "TwoPeople"
    CB_T.Has Press("Apply merges", ""), "There is nothing to merge yet"
    id = mStore.Insert("People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Anne", "LastName", "Po", "Email", "ann@new.example"))
    before = mStore.Dump()
    CB_T.Has CB_Main.MergePeople(10001, id), "Nothing is merged yet"
    CB_T.Eq mStore.Dump(), before
    CB_TestScreens.TypeIn "Merge people", 8, 5, "ann@new.example"
    CB_T.Has Press("Apply merges", "yes"), "P" & id & " is now part of P10001 Ann Poe"
    CB_T.Has mAnswers.Asked, "Merge P" & id & " Anne Po into P10001 Ann Poe"
    CB_T.Truth CB_Main.Merged, "something was merged"
    CB_T.Eq mStore.Find("People", 10001).GetText("Email"), "ann@new.example"
    mStore.Update "People", 10001, CB_Schema.RowOf("Email", "ann@example.org")
    CB_T.Has Press("Apply merges", ""), "There is nothing to merge yet"

    CB_T.Start "BothMergeSheets"
    id = mStore.Insert("Amici", CB_Schema.RowOf("AmicusName", "Exmaple Rihgts League", "Kind", "Organization", "Status", "Active"))
    text = Press("Find duplicates", "")
    CB_T.EqNote Press("Apply merges", ""), "Nothing under Merged into on the Duplicates sheet is left to merge.", "and the sheet stays"
    text = CB_Main.MergePeople(10001, mStore.Insert("People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Annn", "LastName", "Poe", "Email", "annn@new.example")))
    CB_TestScreens.TypeIn "Duplicates", 2, 7, "A10001"
    before = mStore.Dump()
    CB_T.EqNote Press("Apply merges", ""), "Cancelled.", "asks first, since this sheet may have been forgotten"
    CB_T.EqNote mStore.Dump() & CB_Main.Merged, before & False, "still there to apply"
    text = Press("Apply merges", "yes")
    CB_T.Has text, "is now part of P10001"
    CB_T.EqNote mStore.Find("Amici", id).GetText("Status"), "Active", "one sheet at a time, the last one shown first"
    CB_T.Has text, "The Duplicates sheet is waiting too"
    CB_T.Eq Press("Apply merges", ""), "Merged 1."
    CB_T.Eq mStore.Find("Amici", id).GetText("Status"), "Merged"

    CB_T.Start "MergeSheetsPutAside"
    id = mStore.Insert("People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Anm", "LastName", "Poe", "Email", "anm@new.example"))
    text = CB_Main.MergePeople(10001, id)
    text = Press("Find duplicates", "")
    CB_T.Has text, "Merged into"
    text = Press("Apply merges", "")
    CB_T.Has text, "Nothing under Merged into on the Duplicates sheet"
    CB_T.EqNote CB_Main.Merged, False, "nothing to show again"
    CB_T.Has text, "The Merge people sheet is waiting too. Press Apply merges again"
    before = mStore.Dump()
    text = Press("Apply merges", "no")
    CB_T.Has text, "Nothing was merged, and the Merge people sheet is cleared."
    CB_T.Has text, "The Duplicates sheet is waiting too"
    CB_T.Eq mStore.Dump(), before
    CB_T.Has Press("Apply merges", ""), "Nothing under Merged into"
    text = CB_Main.MergePeople(10001, id)
    mStore.Update "People", id, CB_Schema.RowOf("Status", "Merged", "MergedInto", 10001)
    CB_T.Has Press("Apply merges", "yes"), "was merged into P10001 already"
    CB_T.Has Press("Apply merges", "no"), "is cleared"
    text = CB_Main.MergePeople(10001, 10002)
    CB_Screens.Wipe "Merge people"
    CB_T.Has Press("Apply merges", ""), "The Merge people sheet is empty"
    CB_T.Has Press("Apply merges", ""), "Nothing under Merged into"
    CB_Main.FakeState.Add "MergeSheets", ""

    CB_T.Start "TwoAmici"
    id = mStore.Insert("Amici", CB_Schema.RowOf("AmicusName", "E.R. League", "Kind", "Organization", "Status", "Do not contact", "DncReason", "Asked"))
    before = mStore.Dump()
    mAnswers.Give "no"
    CB_T.Eq CB_Main.MergeAmici(10001, id), "Cancelled."
    CB_T.Eq mStore.Dump(), before
    CB_T.Has mAnswers.Asked, "Stays: A10001 Example Rights League"
    CB_T.Has mAnswers.Asked, "Becomes part of it: A" & id & " E.R. League"
    CB_T.Has mAnswers.Asked, "asked not to be contacted, so lists will leave the merged amicus out"
    mAnswers.Give "yes"
    CB_T.Eq CB_Main.MergeAmici(10001, id), "A" & id & " E.R. League is now part of A10001 Example Rights League."
    CB_T.Eq mStore.Find("Amici", id).GetText("Status") & " " & mStore.Find("Amici", 10001).GetText("Status"), "Merged Do not contact"
    mStore.Update "Amici", 10001, CB_Schema.RowOf("Status", "Active", "DncReason", "")

    CB_T.Start "TwoIndividuals"
    id = mStore.Insert("Amici", CB_Schema.RowOf("AmicusName", "Prof. D. Lane", "Kind", "Individual", "Status", "Active"))
    before = "P" & mStore.Insert("People", CB_Schema.RowOf("AmicusID", id, "FirstName", "D.", "LastName", "Lane", "Email", "d@example.edu"))
    CB_T.Has CB_Main.MergeAmici(10002, id), "Nothing is merged yet"
    CB_T.Has Press("Apply merges", "yes"), before & " is now part of P" & mStore.RowsWith("People", "AmicusID", 10002).Item(1).GetText("PersonID")
    CB_T.EqNote mStore.Find("Amici", id).GetText("Status"), "Merged", "the person and the amicus in one go"

    CB_T.Start "BuildAndSaveList"
    CB_TestSaved.SetAll mStore, "Listed"
    CB_T.Eq CB_Main.State("ListCase"), ""
    CB_T.Has Press("Save list", ""), "There is no List sheet yet"
    CB_T.Has Press("Build list", ""), "There is no List rules sheet yet"
    CB_T.Has Press("List rules", ""), "press Build list"
    CB_TestScreens.TypeIn "List rules", 2, 1, "Include tag"
    CB_TestScreens.TypeIn "List rules", 2, 2, "Advocacy organization; Academic"
    text = mStore.Dump()
    CB_T.Has Press("Build list", ""), "2 amici on the list."
    CB_T.EqNote CB_Main.State("ListCase"), "C1001 Doe v. Sample", "whose list the sheet shows"
    CB_T.Has Press("Build list", ""), "2 amici on the list."
    CB_TestScreens.TypeIn "List", 2, 1, ""
    Same "keep what was typed", "Build list", "no"
    CB_T.Has mAnswers.Asked, "The List sheet of C1001 Doe v. Sample has changes that aren't saved."
    Same "keep it here too", "Show list", "no"
    CB_T.Eq Press("Save list", ""), "Saved the list of C1001 Doe v. Sample: 1 amicus; 1 taken off."
    CB_T.EqNote CB_Apply.FindListing(mStore, 1001, 10001, "Listed by us").GetText("OnList"), "no", "taken off"
    CB_T.Has Press("Show list", ""), "1 amicus on the list."
    CB_T.Eq Press("Save list", ""), "Saved the list of C1001 Doe v. Sample: 1 amicus."

    CB_T.Start "AddFromFind"
    CB_T.Has CB_Main.AddToCase(10001), "Added A10001 Example Rights League to C1001 Doe v. Sample."
    CB_T.EqNote CB_TestScreens.Cell("List", 2, 2), "A10001", "on the sheet at once"
    CB_TestScreens.TypeIn "List", 3, 1, ""
    CB_T.Has CB_Main.AddToCase(10001), "A10001 is already on the list"
    CB_T.EqNote CB_Apply.FindListing(mStore, 1001, 10002, "Listed by us").GetText("OnList"), "no", "what was typed is saved first"
    CB_T.Has CB_Main.AddToCase(10002), "Added A10002"

    CB_T.Start "DeleteFromFind"
    id = mStore.Insert("Amici", CB_Schema.RowOf("AmicusName", "Mistake Institute", "Kind", "Organization", "Status", "Active"))
    CB_T.Has CB_Main.AddToCase(id), "Added A" & id
    CB_TestScreens.TypeIn "List", 2, 4, "Friends"
    before = mStore.Dump()
    mAnswers.Give "no"
    CB_T.Eq CB_Main.DeleteAmicus(id), "Cancelled."
    CB_T.Eq mStore.Dump(), before
    mAnswers.Give "yes"
    text = CB_Main.DeleteAmicus(id)
    CB_T.Has text, "Saved the list of C1001 Doe v. Sample: 3 amici"
    CB_T.Has text, "Deleted A" & id & " Mistake Institute and its record in 1 case."
    CB_T.EqNote CB_Apply.FindListing(mStore, 1001, 10001, "Listed by us").GetText("Category"), "Friends", "what was typed is saved first"
    CB_T.EqNote CB_TestScreens.Cell("List", 4, 2), "", "off the sheet at once"
    CB_T.Eq Press("Save list", ""), "Saved the list of C1001 Doe v. Sample: 2 amici."
    CB_TestScreens.TypeIn "List", 2, 4, "Advocacy Organizations"
    CB_T.Has Press("Save list", ""), "2 amici"
    id = mStore.Insert("People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Una", "LastName", "Wrong", "Email", "una@wrong.example"))
    mAnswers.Give "yes"
    CB_T.EqNote CB_Main.DeletePerson(id), "Deleted P" & id & " Una Wrong.", "not on the sheet, so nothing about it"

    CB_T.Start "DeleteTakenOff"
    id = mStore.Insert("Amici", CB_Schema.RowOf("AmicusName", "Off Institute", "Kind", "Organization", "Status", "Active"))
    mStore.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", id, "Role", "Listed by us", "OnList", "no")
    CB_T.Has Press("Show list", ""), "This is the saved list"
    CB_TestScreens.TypeIn "List", 2, 4, "Friends"
    mAnswers.Give "yes"
    CB_T.Has CB_Main.DeleteAmicus(id), "Saved the list of C1001 Doe v. Sample: 2 amici"
    CB_T.EqNote CB_Apply.FindListing(mStore, 1001, 10001, "Listed by us").GetText("Category"), "Friends", "what was typed isn't lost, though the amicus wasn't on the sheet"
    CB_TestScreens.TypeIn "List", 2, 4, "Advocacy Organizations"
    CB_T.Has Press("Save list", ""), "2 amici"

    CB_T.Start "DeleteWithClosedSheets"
    id = mStore.Insert("Amici", CB_Schema.RowOf("AmicusName", "Closed Institute", "Kind", "Organization", "Status", "Active"))
    CB_T.Has CB_Main.AddToCase(id), "Added A" & id
    CB_TestScreens.TypeIn "List", 2, 4, "Friends"
    CB_Screens.SheetsFile.SaveFile
    CB_TestScreens.CloseUnsaved
    before = mStore.Dump()
    mAnswers.Give "yes"
    CB_T.Has TryDelete(id), "The sheets had been closed, so nothing was done."
    CB_T.Eq mStore.Dump(), before
    mAnswers.Give "yes"
    CB_T.EqNote Left$(TryDelete(id), 5), "Saved", "they're open again and checked"
    CB_TestScreens.TypeIn "List", 2, 4, "Advocacy Organizations"
    CB_T.Has Press("Save list", ""), "2 amici"

    CB_T.Start "DeleteWhileMergeWaits"
    id = mStore.Insert("People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Una", "LastName", "Twice"))
    CB_T.Has CB_Main.MergePeople(10001, id), "Nothing is merged yet"
    mAnswers.Give "yes"
    CB_T.Has CB_Main.DeletePerson(id), "Deleted P" & id
    CB_T.Has Press("Apply merges", ""), "P" & id & " was deleted from the book, so nothing was merged, and the Merge people sheet is cleared."
    CB_T.Eq mStore.Find("People", 10001).GetText("Status"), "Current"

    CB_T.Start "StaleListIsRefused"
    CB_TestScreens.TypeIn "List", 2, 4, "Friends"
    mStore.Update "Listings", CB_Apply.FindListing(mStore, 1001, 10002, "Listed by us").Item("ListingID"), CB_Schema.RowOf("Outcome", "Interested")
    text = mStore.Dump()
    CB_T.Has Press("Save list", ""), "The list changed after this sheet was made."
    CB_T.Has Press("New email sheet", ""), "The list changed after this sheet was made."
    CB_T.Eq mStore.Dump(), text
    CB_T.Has Press("Show list", "yes"), "2 amici on the list."
    CB_T.EqNote CB_TestScreens.Cell("List", 2, 4), "Advocacy Organizations", "without what was typed"
    mStore.Update "Listings", CB_Apply.FindListing(mStore, 1001, 10002, "Listed by us").Item("ListingID"), CB_Schema.RowOf("Outcome", "Listed")

    CB_T.Start "NewEmailSheet"
    Same "no folder", "New email sheet", ""
    CB_T.Has Press("New email sheet", files), "(2 emails to build)"
    text = Press("Show list", "")
    CB_TestScreens.TypeIn "List", 3, 1, ""
    text = Press("New email sheet", "")           ' beside the last one, so nothing to ask
    CB_T.Has text, "Saved the list of C1001 Doe v. Sample: 1 amicus; 1 taken off."
    CB_T.EqNote InStr(text, "(1 emails to build)") > 0 Or InStr(text, "(1 email to build)") > 0, True, "what was typed counts"
    CB_T.Has CB_Main.AddToCase(10002), "Added A10002"

    CB_T.Start "MarkAsSent"
    CB_T.Eq Press("Mark as sent", "no"), "Nobody was marked."
    CB_T.Has mAnswers.Asked, "Mark 1 amicus on the list of C1001 Doe v. Sample as Contacted?"
    CB_T.Eq Press("Mark as sent", "yes"), "1 marked Contacted on C1001 Doe v. Sample."
    CB_T.EqNote CB_TestScreens.Cell("List", 2, 7), "Contacted", "on the sheet too"
    CB_T.Has Press("Mark as sent", ""), "is waiting to be marked"

    CB_T.Start "ListsOfTwoCases"
    CB_T.Has Press("Choose case", "Roe v. Other|yes|"), "C1003"
    CB_T.Has Press("Save list", ""), "The List sheet was made for"
    CB_T.Has Press("New email sheet", ""), "Nobody is on the list of C1003 Roe v. Other yet."
    CB_T.Has Press("Show list", ""), "Nobody is on the list of C1003 Roe v. Other yet."
    CB_T.Has Press("Choose case", "c1001"), "C1001"

    CB_T.Start "TablesAndCheck"
    CB_T.Has Press("Cases, tags, settings", ""), "Save those sheets"
    CB_TestScreens.TypeIn "Cases", 2, CB_Edit.TableGrid(mStore, "Cases").ColumnOf("Court"), "9th Cir."
    CB_T.Has Press("Save those sheets", ""), "Cases: 0 added, 1 changed, 0 deleted"
    CB_T.Eq mStore.Find("Cases", 1001).GetText("Court"), "9th Cir."
    CB_T.Eq Press("Show sheets", ""), "The sheets are in Excel."
    CB_T.Has Press("Book check", ""), "problem"
    CB_Main.ShowProfile 10001
    Set sheets = CB_Screens.SheetsFile.Sheets()
    CB_T.Has CB_Excel.GridOfSheet(sheets.Item("Profile"), False).Text(2, 2) & CB_Excel.GridOfSheet(sheets.Item("Profile"), False).Text(1, 2), "Example Rights League"

    CB_T.Start "ImportDates"
    CB_T.Has Press("Cases, tags, settings", ""), "Import dates"
    CB_T.Eq CB_Excel.GridOfSheet(sheets.Item("Import dates"), False).Text(2, 3), "past.xlsx"
    CB_TestScreens.TypeIn "Import dates", 2, 8, "2021-06-01"
    CB_T.Has Press("Save those sheets", ""), "Import dates: 1 changed"
    CB_T.Eq mStore.Find("People", 10001).GetText("Added"), "2021-06-01"
    CB_T.EqNote CB_Excel.GridOfSheet(sheets.Item("Import dates"), False).Text(2, 7), "2021-06-01", "shown as saved"
    CB_T.Eq CB_Excel.GridOfSheet(sheets.Item("Import dates"), False).Text(2, 8), ""
    text = Press("Cases, tags, settings", "")
    sheets.Item("Import dates").Cells.ClearContents
    CB_T.Has Press("Save those sheets", ""), "Settings: 0 added"
    CB_T.Truth Not CB_Main.Problem, "sheets of an earlier version, without Import dates, are saved too"

    If Not CB_TestScreens.OnReal() Then ExcelRefuses

    CB_T.Start "ClosedSheetsAreNotApplied"
    text = Press("Import a sheet", "yes|" & one & "|2026-12-23")
    CB_TestScreens.CloseUnsaved
    text = mStore.Dump()
    CB_T.Has Press("Apply review", ""), "had been closed, so nothing was done"
    CB_T.EqNote mStore.Dump(), text, "nothing saved"
    CB_T.Has Press("Apply review", ""), "Added 0 amici"

    CB_T.Start "AnotherBookStartsClean"
    CB_T.Has Press("New or open book", "yes|" & TM_Util.PathJoin(folder, "Second.accdb")), "is open"
    CB_T.Eq CB_Main.State("Case") & CB_Main.State("ImportFile") & CB_Main.State("ListCase") & CB_Main.State("ListSum") & CB_Main.State("ListNew"), ""

    CB_T.Start "OpensTheLastBookAgain"
    CB_Main.Leave
    CB_T.Eq CB_Main.Book().Path(), TM_Util.PathJoin(folder, "Second.accdb")
End Sub
