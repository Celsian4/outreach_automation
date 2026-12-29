Attribute VB_Name = "CB_TestGenerate"
Option Explicit

Public Function Template(ByVal subject As String, ByVal html As String) As TMTemplateInfo
    Dim info As TMTemplateInfo
    Set info = New TMTemplateInfo
    info.Path = "C:\T\Standard.oft"
    info.Subject = subject
    info.Html = html
    info.IsHtml = True
    Set Template = info
End Function

Private Function Joined(ByVal c As Collection) As String
    Joined = TM_Util.JoinList(c, "|")
End Function

Public Function RowText(ByVal g As CBGrid, ByVal r As Long) As String
    Dim c As Long
    For c = 1 To g.ColCount()
        If c > 1 Then RowText = RowText & "|"
        RowText = RowText & g.Text(r, c)
    Next c
End Function

' The email sheet of the case's list, for a template with these fields ("" = no template).
Private Function Sheet(ByVal s As CBFakeStore, ByVal fields As String) As CBGrid
    Dim list As Collection
    Set list = Nothing
    If Len(fields) > 0 Then Set list = CB_Import.Parts(fields)
    Set Sheet = CB_Generate.EmailGrid(s, CB_Lists.SavedList(s, 1001), 1001, list)
End Function

Private Function Book() As CBFakeStore
    Dim s As CBFakeStore
    Set s = CB_TestSaved.ListBook()
    s.Update "Cases", 1001, CB_Schema.RowOf("Court", "9th Cir.", "Docket", "26-1234", "Caption", "Jane Doe v. Sample Corp.")
    Set Book = s
End Function

Private Sub Fields()
    Dim info As TMTemplateInfo
    CB_T.Start "Fields"
    Set info = Template("{Case} for {first name}", "<p>Dear {First name},</p><p>[Press]Our <b>press</b> note[/Press] {Why&nbsp;them} {Case}</p>")
    CB_T.Eq Joined(CB_Generate.FieldsOf(info)), "Case|first name|Why them|[Press]"
    CB_T.Eq Joined(CB_Generate.FieldsOf(Template("Hello", "<p>[Press]no end</p>"))), ""
    CB_T.Eq Joined(CB_Generate.FieldsOf(Template("Hello", "<p>[/Press]broken</p>"))), ""
End Sub

Private Sub Columns()
    Dim s As CBFakeStore, g As CBGrid
    CB_T.Start "NoTemplate"
    Set s = Book()
    Set g = Sheet(s, "")
    CB_T.Eq RowText(g, 1), "To|CC|Organization|First name|Last name|Title|Prefix|Amicus ID|Person ID"
    CB_T.Eq RowText(g, 2), "ann@example.org||Example Rights League|Ann|Poe|Legal Director||A10001|P10001"
    CB_T.Eq g.RowCount(), 5
    CB_T.Start "Known"
    Set g = Sheet(s, "FirstName;Case;Brief due;Why them;[Press];Contact;Court;Docket number;Caption;to;organization;Email")
    CB_T.Eq RowText(g, 1), "To|CC|Organization|First name|Last name|Case|Brief due|Why them|Press|Contact|Court|Docket number|Caption|Email|Amicus ID|Person ID"
    CB_T.Eq RowText(g, 2), "ann@example.org||Example Rights League|Ann|Poe|Doe v. Sample|June 1, 2026|||Ann Poe|9th Cir.|26-1234|Jane Doe v. Sample Corp.|ann@example.org|A10001|P10001"
    CB_T.Start "SectionsStayBlank"
    Set g = Sheet(s, "[Title];[Contact]")
    CB_T.Eq RowText(g, 1), "To|CC|Organization|Last name|Title|Contact|Amicus ID|Person ID"
    CB_T.Eq RowText(g, 2), "ann@example.org||Example Rights League|Poe|||A10001|P10001"
    CB_T.Start "CcAndSeparate"
    s.Update "Listings", 1, CB_Schema.RowOf("Picked", "10001;10002")
    Set g = Sheet(s, "")
    CB_T.Eq g.RowCount() & g.Under(2, "CC"), "5cy@example.org"
    s.Update "People", 10002, CB_Schema.RowOf("Email", "Ann@example.org")
    CB_T.EqNote Sheet(s, "").Under(2, "CC"), "", "the same address isn't written to twice"
    s.Update "People", 10002, CB_Schema.RowOf("Email", "cy@example.org")
    s.Update "Listings", 1, CB_Schema.RowOf("ExtraContacts", "separate")
    Set g = Sheet(s, "")
    CB_T.Eq g.RowCount() & g.Under(2, "To") & g.Under(2, "CC") & g.Under(3, "To") & g.Under(3, "Person ID"), "6ann@example.orgcy@example.orgP10002"
    CB_T.Start "Affiliation"
    s.Update "People", 10003, CB_Schema.RowOf("Affiliation", "Example Law School")
    CB_T.Eq Sheet(s, "").Under(4, "Organization"), "Example Law School"
End Sub

' What EmailEdits says, a line each.
Private Function Told(ByVal edits As Collection) As String
    Dim i As Long, e As TMMap, list As Collection, line As String
    Set list = New Collection
    For i = 1 To edits.Count
        Set e = edits.Item(i)
        line = e.GetText("Op")
        If e.GetText("Op") = "add" Then
            line = line & " " & e.Item("Cells").GetText("To")
        Else
            If e.Exists("Row") Then line = line & " " & e.GetText("Row")
            If e.Exists("Heading") Then line = line & " " & e.GetText("Heading")
            If e.Exists("Text") Then line = line & "=" & e.GetText("Text")
        End If
        list.Add line
    Next i
    Told = Joined(list)
End Function

Private Function Edits(ByVal s As CBFakeStore, ByVal old As CBGrid, ByVal wrote As CBGrid, ByVal fields As String) As String
    Edits = Told(CB_Generate.EmailEdits(old, CB_Sheets.RowsToRecord(wrote), Sheet(s, fields)))
End Function

Private Sub PutCell(ByVal g As CBGrid, ByVal r As Long, ByVal heading As String, ByVal text As String)
    g.SetCell r, g.ColumnOf(heading), text
End Sub

Private Function CopyOf(ByVal g As CBGrid) As CBGrid
    Dim out As CBGrid, r As Long
    Set out = New CBGrid
    out.Init g.ColCount()
    For r = 1 To g.RowCount()
        out.AddRow Split(RowText(g, r), "|")
    Next r
    Set CopyOf = out
End Function

Private Sub Tailored()
    Dim s As CBFakeStore, wrote As CBGrid, old As CBGrid, id As Long, f As String
    CB_T.Start "Tailored"
    f = "First name;Why them"
    Set s = Book()
    Set wrote = Sheet(s, f)
    Set old = CopyOf(wrote)
    PutCell old, 2, "First name", "Annie"
    PutCell old, 2, "Why them", "Because of Smith"
    CB_T.Eq Edits(s, old, wrote, f), ""
    s.Update "People", 10001, CB_Schema.RowOf("Email", "ann@new.example")
    CB_T.Eq Edits(s, old, wrote, f), "set 2 To=ann@new.example"
    id = s.Insert("People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Bo", "LastName", "Roe", "Email", "bo@example.org"))
    s.Update "People", id, CB_Schema.RowOf("Status", "Current")
    s.Update "Listings", 1, CB_Schema.RowOf("Picked", CStr(id))
    CB_T.EqNote Edits(s, old, wrote, f), "set 2 To=bo@example.org|set 2 First name=Bo|set 2 Last name=Roe|set 2 Person ID=P10006", "another contact"

    CB_T.Start "RowsGoAndCome"
    Set s = Book()
    Set wrote = Sheet(s, f)
    Set old = CopyOf(wrote)
    CB_Lists.TakeOff s, 1001, 10002, ""
    CB_Lists.TakeOff s, 1001, 10004, ""
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Bright Line Forum", "Kind", "Organization", "Status", "Active"))
    id = s.Insert("People", CB_Schema.RowOf("AmicusID", id, "FirstName", "Hal", "LastName", "Orr", "Email", "hal@bright.example"))
    s.Update "People", id, CB_Schema.RowOf("Status", "Current", "IsPrimary", "yes")
    CB_Lists.PutListing s, 1001, 10005, CB_Schema.RowOf("OnList", "yes")
    s.Update "People", 10004, CB_Schema.RowOf("LastName", "Harte")
    CB_T.Eq Edits(s, old, wrote, f), "set 4 Last name=Harte|delete 5|delete 3|add hal@bright.example"

    CB_T.Start "HandAdded"
    old.AddRow Array("me@mine.example", "", "Mine")
    CB_T.EqNote Edits(s, old, wrote, f), "set 4 Last name=Harte|delete 5|delete 3|add hal@bright.example", "a row typed in stays"
    old.AddRow Array("hal@bright.example", "", "Bright Line")
    CB_T.EqNote Edits(s, old, wrote, f), "set 4 Last name=Harte|set 7 First name=Hal|set 7 Last name=Orr|set 7 Amicus ID=A10005|set 7 Person ID=P10006|delete 5|delete 3", "typed in before it was on the list: filled in, not doubled"
    old.AddRow Split(RowText(old, 5), "|")
    CB_T.Has Edits(s, old, wrote, f), "|delete 8|delete 5|delete 3"
    PutCell old, 8, "Organization", "Another Center"
    CB_T.Truth InStr(Edits(s, old, wrote, f), "delete 8") = 0, "a copied row typed over as another organization stays"

    CB_T.Start "DeletedByHand"
    Set s = Book()
    Set wrote = Sheet(s, f)
    Set old = New CBGrid
    old.Init wrote.ColCount()
    old.AddRow Split(RowText(wrote, 1), "|")
    old.AddRow Split(RowText(wrote, 3), "|")
    old.AddRow Split(RowText(wrote, 4), "|")
    old.AddRow Split(RowText(wrote, 5), "|")
    CB_T.EqNote Edits(s, old, wrote, f), "add ann@example.org", "the list says who is on it"

    CB_T.Start "NoIds"
    Set old = CopyOf(wrote)
    old.SetCell 1, old.ColumnOf("Amicus ID"), "x"
    old.SetCell 1, old.ColumnOf("Person ID"), "y"
    s.Update "People", 10001, CB_Schema.RowOf("Title", "Counsel", "LastName", "Poe-Hart")
    CB_T.Has Edits(s, old, wrote, f), "set 2 Last name=Poe-Hart|"
    CB_T.Truth InStr(Edits(s, old, wrote, f), "add") = 0 And InStr(Edits(s, old, wrote, f), "delete") = 0, "found by address"

    CB_T.Start "OtherTemplate"
    Set s = Book()
    Set wrote = Sheet(s, f)
    Set old = CopyOf(wrote)
    PutCell old, 1, "First name", "FirstName"
    CB_T.Eq Edits(s, old, wrote, "First name;Docket;[Press]"), "column Docket|column Press|set 2 Docket=26-1234|set 3 Docket=26-1234|set 4 Docket=26-1234|set 5 Docket=26-1234"

    CB_T.Start "SeparateLater"
    Set s = Book()
    s.Update "Listings", 1, CB_Schema.RowOf("Picked", "10001;10002")
    Set wrote = Sheet(s, f)
    Set old = CopyOf(wrote)
    s.Update "Listings", 1, CB_Schema.RowOf("ExtraContacts", "separate")
    CB_T.Eq Edits(s, old, wrote, f), "set 2 CC=|add cy@example.org"
    Set wrote = Sheet(s, f)
    Set old = CopyOf(wrote)
    s.Update "Listings", 1, CB_Schema.RowOf("ExtraContacts", "cc")
    CB_T.Eq Edits(s, old, wrote, f), "set 2 CC=cy@example.org|delete 3"
End Sub

Private Sub Twice()
    Dim s As CBFakeStore, done As Collection
    CB_T.Start "NotTwice"
    Set s = Book()
    CB_T.Eq CB_Generate.AlreadyDone(CB_Lists.SavedList(s, 1001)).Count, 0
    s.Update "Listings", 2, CB_Schema.RowOf("Outcome", "Drafted")
    s.Update "Listings", 3, CB_Schema.RowOf("Outcome", "Declined")
    Set done = CB_Generate.AlreadyDone(CB_Lists.SavedList(s, 1001))
    CB_T.Eq done.Count & done.Item(1).Item("Amicus").GetText("AmicusID"), "210002"
    CB_T.Eq CB_Generate.StillToDo(CB_Lists.SavedList(s, 1001)).Count, 2
End Sub

' The written sheets, in folder.
Private Sub WrittenFiles(ByVal xl As Object, ByVal folder As String)
    Dim s As CBFakeStore, out As TMMap, first As String, wb As Object, ws As Object, g As CBGrid, before As String, settings As TMMap, files As Collection, batch As TMBatch, errText As String
    CB_T.Start "FirstSheet"
    Set s = Book()
    Set settings = CB_Schema.RowOf("Template", "C:\T\Standard.oft")
    Set files = New Collection
    files.Add "C:\T\brief.pdf"
    Set out = CB_Flow.WriteEmailSheetFor(s, xl, 1001, CB_Import.Parts("First name;Why them;[Press]"), folder, False, settings, files)
    first = out.GetText("Path")
    CB_T.Has first, " email sheet.xlsx"
    CB_T.Has out.GetText("Text"), "(4 emails to build)"
    CB_T.Has out.GetText("Text"), "Fill in: Why them."
    CB_T.Eq CB_Excel.ReadGrid(xl, first, "Settings").Text(2, 2), "C:\T\Standard.oft"
    CB_T.Eq CB_Excel.ReadGrid(xl, first, "Attachments").Text(2, 1), "C:\T\brief.pdf"
    CB_T.Eq CB_Sheets.RowsOf(s, 1).Item(1).Item("Cells").GetText("To"), "ann@example.org"

    CB_T.Start "CopiedSheet"
    Set wb = xl.Workbooks.Open(first)
    Set ws = wb.Worksheets("Recipients")
    ws.Cells(2, 4).Font.Bold = True
    ws.Cells(2, 4).Value = "Annie"
    ws.Cells(4, 6).NumberFormat = "General"
    ws.Cells(4, 6).Formula = "=1+1"
    first = TM_Util.PathJoin(folder, "tailored.xlsx")
    wb.SaveAs first, 51                 ' LibreOffice's stand-in for Save writes nothing
    wb.Close False
    s.Update "Sheets", 1, CB_Schema.RowOf("FilePath", first)
    before = RowText(CB_Excel.ReadGrid(xl, first, "Recipients"), 3)
    s.Update "People", 10001, CB_Schema.RowOf("Email", "ann@new.example")
    s.Update "Listings", 2, CB_Schema.RowOf("Outcome", "Drafted")
    CB_Schema.FixedToday = "2026-12-24"
    Set out = CB_Flow.WriteEmailSheetFor(s, xl, 1001, CB_Import.Parts("First name;Why them;[Press];Docket"), "C:\nowhere", True, New TMMap, Nothing)
    CB_Schema.FixedToday = "2026-12-23"
    CB_T.EqNote TM_Util.PathParent(out.GetText("Path")), TM_Util.PathParent(first), "beside the last one"
    CB_T.Has out.GetText("Text"), "(3 emails to build)"
    CB_T.Has out.GetText("Text"), "Your last email sheet was copied, so what you typed there is kept: 3 rows changed, 1 removed."
    Set g = CB_Excel.ReadGrid(xl, out.GetText("Path"), "Recipients")
    CB_T.Eq g.RowCount() & g.Text(2, 1) & g.Text(2, 4) & g.Under(2, "Docket"), "4ann@new.exampleAnnie26-1234"
    Set wb = xl.Workbooks.Open(out.GetText("Path"), 0, True)
    CB_T.Truth wb.Worksheets("Recipients").Cells(2, 4).Font.Bold, "formatting is kept"
    CB_T.Eq wb.Worksheets("Recipients").Cells(3, 6).Formula, "=1+1"
    wb.Close False
    CB_T.Eq CB_Excel.ReadGrid(xl, out.GetText("Path"), "Attachments").Text(2, 1), "C:\T\brief.pdf"
    CB_T.EqNote RowText(CB_Excel.ReadGrid(xl, first, "Recipients"), 3), before, "the last one is as it was"
    CB_T.Eq CB_Sheets.Latest(s, 1001, "email").GetText("FilePath"), out.GetText("Path")

    CB_T.Start "ReadByTemplateMerge"
    Set batch = TM_Excel.ReadWorkbook(xl, out.GetText("Path"), errText)
    CB_T.Eq errText, ""
    CB_T.Eq batch.Rows.Count & batch.Settings.FileName & batch.Settings.Template & batch.Attachments.Count, "3{Organization} {Last name}C:\T\Standard.oft1"

    CB_T.Start "NobodyLeft"
    CB_TestSaved.SetAll s, "Contacted"
    CB_T.Eq Refused(s, xl, folder), "Everyone on the list of C1001 Doe v. Sample (9th Cir.) already has a draft or was contacted, so there is nobody to put on a new email sheet."
End Sub

Private Function Outcomes(ByVal s As CBFakeStore) As String
    Dim all As Collection, i As Long
    Set all = CB_Lists.SavedList(s, 1001)
    For i = 1 To all.Count
        Outcomes = Outcomes & IIf(i > 1, " ", "") & all.Item(i).GetText("Outcome")
    Next i
End Function

' An email sheet of the first three amici of the test list, with its template, in folder.
Private Function ThreeRows(ByVal s As CBFakeStore, ByVal xl As Object, ByVal folder As String, ByVal ol As TMFakeOutlook) As String
    Dim info As TMTemplateInfo, settings As TMMap, path As String
    path = TM_Util.PathJoin(folder, "Test template.oft")
    If Not TM_Util.FileExists(path) Then TM_Util.WriteUtf8File path, "made up"
    Set info = Template("{Case}", "<p>Dear {First name},</p>")
    info.Path = path
    ol.Templates.Add path, info
    CB_Lists.TakeOff s, 1001, 10004, ""
    Set settings = CB_Schema.RowOf("Template", path, "Output folder", TM_Util.PathJoin(folder, "Output"))
    ThreeRows = CB_Flow.WriteEmailSheetFor(s, xl, 1001, CB_Generate.FieldsOf(info), folder, False, settings, Nothing).GetText("Path")
End Function

Private Sub Drafts(ByVal xl As Object, ByVal folder As String)
    Dim s As CBFakeStore, ol As TMFakeOutlook, path As String, before As String, report As TMReport, out As TMMap, g As CBGrid, grids As Collection, stopper As TMFakeProgress
    CB_T.Start "CheckChangesNothing"
    Set s = Book()
    Set ol = New TMFakeOutlook
    path = ThreeRows(s, xl, folder, ol)
    before = s.Dump()
    Set report = CB_Generate.CheckSheet(path, ol, xl)
    CB_T.Eq report.Ready & " " & report.Built.Count & " " & report.Problems.Count, "3 0 0"
    CB_T.Truth s.Dump() = before, "the book is as it was"
    CB_T.EqNote report.Folder, "", "no folder made"

    CB_T.Start "BuildMarks"
    ol.FailOn.Add "Prof. Dee Lane Lane", True
    Set out = CB_Generate.Build(s, 1001, path, ol, xl, DateSerial(2026, 12, 23), Nothing)
    Set report = out.Item("Report")
    CB_T.Eq report.Built.Count & " " & out.Item("Marked") & " " & out.Item("Unknown") & out.GetText("Failure"), "2 2 0"
    CB_T.Has report.ToText(), "Disk full"
    CB_T.Eq Outcomes(s), "Drafted Listed Drafted"
    CB_T.Eq s.Find("Listings", 1).GetText("PersonIDs"), "10001"
    CB_T.Start "ViewerData"
    CB_T.Truth TM_Util.FileExists(TM_Util.PathJoin(report.Folder, "viewer-data.txt")), "the viewer knows the batch"
    CB_T.Start "BuiltAgain"
    CB_TestSaved.SetAll s, "Interested"
    Set out = CB_Generate.Build(s, 1001, path, ol, xl, DateSerial(2026, 12, 23), Nothing)
    CB_T.EqNote out.Item("Marked") & Outcomes(s), "0Interested Interested Interested", "nobody goes back"

    CB_T.Start "CountsWhenGenerated"
    CB_TestSaved.SetAll s, "Listed"
    CB_TestAttorney.Change s, "counts_as_contacted", "generated"
    Set out = CB_Generate.Build(s, 1001, path, ol, xl, DateSerial(2026, 12, 23), Nothing)
    CB_T.Eq Outcomes(s), "Contacted Listed Contacted"
    CB_TestAttorney.Change s, "counts_as_contacted", "sent"

    CB_T.Start "Stopped"
    CB_TestSaved.SetAll s, "Listed"
    Set stopper = New TMFakeProgress
    stopper.CancelAfter = 1
    Set out = CB_Generate.Build(s, 1001, path, ol, xl, DateSerial(2026, 12, 23), stopper)
    CB_T.Eq out.Item("Marked") & Outcomes(s), "1Drafted Listed Listed"

    CB_T.Start "NotSaved"
    CB_TestSaved.SetAll s, "Listed"
    s.FailOnInsert 1
    Set out = CB_Generate.Build(s, 1001, path, ol, xl, DateSerial(2026, 12, 23), Nothing)
    CB_T.Has out.GetText("Failure"), "The progress wasn't saved."
    CB_T.EqNote out.Item("Report").Built.Count & Outcomes(s), "2Listed Listed Listed", "the emails are there all the same"
    s.FailOnInsert 0

    CB_T.Start "HandAddedEmail"
    Set g = New CBGrid
    g.Init 4
    g.AddRow Array("To", "First name", "Case", "Organization")
    g.AddRow Array("GIL@press.example", "Gil", "Doe", "Sample Press Group")
    g.AddRow Array("me@mine.example", "Me", "Doe", "Mine")
    path = TM_Util.PathJoin(folder, "by hand.xlsx")
    CB_Excel.WriteEmailSheet xl, path, g, CB_Schema.RowOf("Template", TM_Util.PathJoin(folder, "Test template.oft"), "Output folder", TM_Util.PathJoin(folder, "Output"), "File name", "{To}"), Nothing
    Set out = CB_Generate.Build(s, 1001, path, ol, xl, DateSerial(2026, 12, 23), Nothing)
    CB_T.EqNote out.Item("Report").Built.Count & " " & out.Item("Marked") & " " & out.Item("Unknown") & " " & Outcomes(s), "2 1 1 Listed Listed Drafted", "one found by address, one nobody knows"
End Sub

Private Function Refused(ByVal s As CBFakeStore, ByVal xl As Object, ByVal folder As String) As String
    Dim out As TMMap
    On Error GoTo Failed
    Set out = CB_Flow.WriteEmailSheetFor(s, xl, 1001, Nothing, folder, True, New TMMap, Nothing)
    Exit Function
Failed:
    Refused = Err.Description
End Function

Public Sub Run()
    Dim folder As String, xl As Object
    Fields
    Columns
    Tailored
    Twice
    folder = Environ("CB_TEST_DIR")
    If Len(CB_TestExcel.TestFolder) = 0 And Len(folder) = 0 Then Exit Sub
    If Len(CB_TestExcel.TestFolder) > 0 Then
        Set xl = CB_Excel.NewHidden()
        WrittenFiles xl, CB_TestExcel.TestFolder
        Drafts xl, CB_TestExcel.TestFolder
        CB_Excel.CloseHidden xl
    Else
        WrittenFiles Application, folder
        Drafts Application, folder
    End If
End Sub
