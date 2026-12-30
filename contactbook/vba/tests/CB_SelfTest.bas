Attribute VB_Name = "CB_SelfTest"
' The Self-test button, or the ContactBookSelfTest macro: every test with the real Excel, then the
' same work done on a scratch Access file and in memory, which must end up the same. Touches only
' its own new folder in Temp. The results also open in Notepad, to copy and send back.
Option Explicit

Public Sub ContactBookSelfTest()
    MsgBox Left$(SelfTest(), 900), vbInformation, "Contact book self-test"
End Sub

Public Function SelfTest() As String
    Dim folder As String, report As String, path As String
    folder = Environ$("LOCALAPPDATA") & "\Temp"           ' TEMP can be a short name (LONGNA~1), which Excel doesn't use
    If Not TM_Util.FolderExists(folder) Then folder = Environ$("TEMP")
    folder = folder & "\ContactBookSelfTest-" & Format$(Now, "yyyymmdd-hhnnss")
    MkDir folder
    CB_TestExcel.TestFolder = folder
    report = CB_Main.WindowTitle() & vbLf & Application.Name & " " & Application.Version & vbLf & _
             "Tests: " & CB_Tests.RunAll() & vbLf & "Access file: " & DatabaseReport(folder & "\Scratch.accdb") & vbLf & _
             "Upgrade: " & UpgradeReport(folder & "\Older.accdb")
    CB_TestExcel.TestFolder = ""
    path = folder & "\Results.txt"
    If CB_PcCheck.WriteReport(path, report) Then
        On Error Resume Next
        Shell "notepad.exe """ & path & """", vbNormalFocus
        On Error GoTo 0
        report = report & vbLf & vbLf & "The results are open in Notepad, and in " & path
    End If
    SelfTest = report
End Function

Private Function DatabaseReport(ByVal path As String) As String
    Dim s As CBAdoStore, got As String, wanted As String, different As String, started As Double, dateBefore As String, xl As Object, memory As CBFakeStore
    dateBefore = CB_Schema.FixedToday
    On Error GoTo Failed
    Set xl = CB_Excel.NewHidden()
    Set memory = New CBFakeStore
    wanted = Scenario(memory, xl, TM_Util.PathParent(path))
    started = Timer
    Set s = New CBAdoStore
    s.CreateNew path
    got = Scenario(s, xl, TM_Util.PathParent(path))
    CB_Excel.CloseHidden xl
    s.Disconnect
    s.Connect path                                ' still there after closing and opening again
    different = DifferentLines(got, wanted)
    If s.Rows("Amici").Count <> memory.Rows("Amici").Count Then different = different & "reopened file has " & s.Rows("Amici").Count & " amici" & vbLf
    s.Disconnect
    If Len(different) = 0 Then
        DatabaseReport = "same as expected, in " & Format$(Timer - started, "0.0") & " seconds"
    Else
        DatabaseReport = "DIFFERENT" & vbLf & different
    End If
    Exit Function
Failed:
    DatabaseReport = "STOPPED: " & Err.Description
    CB_Schema.FixedToday = dateBefore
    CB_Excel.CloseHidden xl
End Function

' Makes a book as version 1 made them, and opens it: nothing in it may change.
Private Function UpgradeReport(ByVal path As String) As String
    Dim s As CBAdoStore, id As Long, caseId As Long, before As TMMap, after As TMMap, i As Long, different As String
    On Error GoTo Failed
    Set s = New CBAdoStore
    s.MakeBook path, 1
    caseId = s.Insert("Cases", CB_Schema.RowOf("ShortName", "Doe v. Sample"))
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Example Rights League"))
    id = s.Insert("Listings", CB_Schema.RowOf("CaseID", caseId, "AmicusID", id, "Outcome", "Signed", "Notes", String$(3000, "z")))
    Set before = s.Find("Listings", id)
    s.Disconnect
    s.Connect path
    Set after = s.Find("Listings", id)
    For i = 1 To before.Count
        If after.GetText(before.KeyAt(i)) <> before.GetText(before.KeyAt(i)) Then different = different & before.KeyAt(i) & " changed" & vbLf
    Next i
    If before.Exists("OnList") Or Not after.Exists("OnList") Then different = different & "the new columns are wrong" & vbLf
    s.Update "Listings", id, CB_Schema.RowOf("OnList", "no", "Picked", "10001")
    If s.Find("Listings", id).GetText("OnList") <> "no" Then different = different & "OnList isn't kept" & vbLf
    If s.Insert("Sheets", CB_Schema.RowOf("CaseID", caseId, "Kind", "email")) <> 1 Then different = different & "the Sheets table is wrong" & vbLf
    If CB_Schema.Setting(s, "attorney_group") <> "Type" Then different = different & "the new settings are missing" & vbLf
    If Not TM_Util.FileExists(s.UpgradeCopy()) Then different = different & "no copy was made first" & vbLf
    s.Disconnect
    s.Connect path
    If Len(s.UpgradeCopy()) > 0 Then different = different & "upgraded a second time" & vbLf
    s.Disconnect
    If Len(different) = 0 Then UpgradeReport = "same as expected" Else UpgradeReport = "DIFFERENT" & vbLf & different
    Exit Function
Failed:
    UpgradeReport = "STOPPED: " & Err.Description
End Function

' The same work on any store: the odd values, a refused row, an undo, an import, a failed
' import, a merge and a list; with xl and a folder also drafts from an email sheet. Returns what
' each step said and everything in the book after it.
Public Function Scenario(ByVal store As Object, ByVal xl As Object, ByVal folder As String) As String
    Dim out As TMSb, reviewed As TMMap, p As TMMap, merges As Collection, rules As Collection, list As TMMap, ids As Collection, dateBefore As String
    dateBefore = CB_Schema.FixedToday
    CB_Schema.FixedToday = "2026-12-23"
    Set out = New TMSb
    If store.Rows("Settings").Count = 0 Then CB_Schema.SeedDefaults store
    store.Insert "Cases", CB_Schema.RowOf("ShortName", "Doe v. Sample", "Kind", "Outreach", "BriefDue", "2026-06-01")
    store.Insert "Tags", CB_Schema.RowOf("TagName", "Caf" & ChrW$(233) & " O'Brien; ""x"" " & ChrW$(8212), "Description", String$(3000, "y"))
    out.Add "any case: " & store.RowsWith("Tags", "TagName", "ACADEMIC").Count & vbLf
    out.Add "blank: " & store.RowsWith("Cases", "Court", "").Count & vbLf
    out.Add "refused: " & Refused(store) & vbLf
    store.BeginChange
    store.Insert "Tags", CB_Schema.RowOf("TagName", "Undo me")
    store.UndoChange
    store.Insert "Tags", CB_Schema.RowOf("TagName", "After undo")

    Set p = CB_Propose.Propose(store, CB_Import.ReadRows(store, CB_TestSheets.Sample("Organization")), 1001)
    Set reviewed = CB_Apply.ReadReview(CB_Apply.ReviewGrid(p), CB_Apply.CategoryGrid(p))
    out.Add CB_Apply.Apply(store, reviewed, 1001, "past.xlsx") & vbLf
    store.Insert "Amici", CB_Schema.RowOf("AmicusName", "Exmaple Rights League", "Kind", "Organization", "Status", "Active")
    out.Add "pairs: " & CB_Merge.FindDuplicates(store).Count & vbLf
    Set merges = New Collection
    merges.Add CB_Schema.RowOf("FromID", 10003, "IntoID", 10001)
    out.Add CB_Merge.ApplyMerges(store, merges) & vbLf
    Set rules = New Collection
    rules.Add CB_Schema.RowOf("RuleKind", "Include tag", "RuleValue", "Advocacy organization; Academic")
    Set list = CB_Lists.BuildList(store, rules, 1001)
    out.Add CB_Lists.SaveList(store, CB_Lists.ReadList(store, CB_Lists.ListGrid(list)), 1001) & vbLf
    out.Add "off: " & CB_Lists.TakeOff(store, 1001, 10002, "self-test") & vbLf
    out.Add "recorded: " & CB_Sheets.Record(store, 1001, "email", "C:\Lists\Doe v. Sample emails.xlsx", CB_Sheets.RowsToRecord(CB_Generate.EmailGrid(store, CB_Lists.SavedList(store, 1001), 1001, Nothing))) & vbLf
    out.Add "read back: " & CB_Sheets.RowsOf(store, CB_Sheets.Latest(store, 1001, "email").Item("SheetID")).Count & vbLf
    out.Add "came back: " & CameBack(store) & vbLf
    If xl Is Nothing Then
        store.Update "Listings", CB_Apply.FindListing(store, 1001, 10001, "Listed by us").Item("ListingID"), CB_Schema.RowOf("Outcome", "Drafted")
    Else
        out.Add "drafts: " & Drafted(store, xl, folder) & vbLf
    End If
    out.Add CB_Flow.MarkSent(store, 1001).GetText("Question") & vbLf
    Set ids = New Collection
    ids.Add 10001
    out.Add "contacted: " & CB_Lists.SetProgress(store, 1001, ids, "Contacted") & vbLf
    out.Add Everything(store)
    out.Add CB_Delete.DeletePerson(store, 10002) & vbLf
    out.Add CB_Delete.DeleteAmicus(store, 10001) & vbLf
    out.Add "problems: " & CB_Reports.BookCheck(store).Count & vbLf
    out.Add Everything(store)
    CB_Schema.FixedToday = dateBefore
    Scenario = out.Text()
End Function

' An email sheet of the list, built with a stand-in for Outlook.
Private Function Drafted(ByVal store As Object, ByVal xl As Object, ByVal folder As String) As String
    Dim ol As TMFakeOutlook, info As TMTemplateInfo, path As String, template As String, built As TMMap
    template = TM_Util.PathJoin(folder, "Scenario.oft")
    If Not TM_Util.FileExists(template) Then TM_Util.WriteUtf8File template, "made up"
    Set info = CB_TestGenerate.Template("{Case}", "<p>Dear {Last name},</p>")
    info.Path = template
    Set ol = New TMFakeOutlook
    ol.Templates.Add template, info
    path = TM_Util.PathJoin(folder, "Scenario.xlsx")
    If TM_Util.FileExists(path) Then Kill path
    CB_Excel.WriteEmailSheet xl, path, CB_Generate.EmailGrid(store, CB_Lists.SavedList(store, 1001), 1001, CB_Generate.FieldsOf(info)), CB_Schema.RowOf("Template", template, "Output folder", TM_Util.PathJoin(folder, "Scenario drafts")), Nothing
    Set built = CB_Generate.Build(store, 1001, path, ol, xl, DateSerial(2026, 12, 23), Nothing)
    Drafted = built.Item("Report").Built.Count & " built, " & built.Item("Marked") & " marked " & built.GetText("Outcome") & ", " & built.Item("Unknown") & " unknown " & built.GetText("Failure")
End Function

' An attorney sheet with a corrected address, another contact and an added amicus, applied.
Private Function CameBack(ByVal store As Object) As String
    Dim g As CBGrid, id As Long, back As TMMap, found As TMMap, r As Long, n As Long
    Set g = CB_Sheets.AttorneyGrid(store, CB_Lists.SavedList(store, 1001), 1001)
    id = CB_Sheets.Record(store, 1001, "attorney", "C:\Lists\Doe v. Sample attorney sheet.xlsx", CB_Sheets.RowsToRecord(g))
    For r = 2 To g.RowCount()
        If Len(g.Under(r, "Person ID")) > 0 Then
            n = n + 1
            g.SetCell r, g.ColumnOf("Email"), "new" & n & "@example.org"
            If n = 2 Then g.SetCell r, g.ColumnOf("Contact"), "Bo " & ChrW$(201) & "tienne"
            g.SetCell r, g.ColumnOf("Notes"), "Line one" & vbLf & "line two; tab" & vbTab & "\"
        End If
    Next r
    g.AddRow Array("Bright Line Forum", "Hal Orr", "Director", "hal@bright.example")
    Set back = CB_Schema.RowOf("Kind", "attorney", "Grid", g)
    Set found = CB_Flow.BringBack(store, back, "Doe v. Sample attorney sheet.xlsx", 1001, New TMMap)
    CameBack = found.GetText("Question") & found.GetText("Summary") & " " & CB_Flow.ApplyReview(store, found.Item("Review"), found.Item("Categories"), 1001, "back.xlsx", True, "")
End Function

Private Function Refused(ByVal store As Object) As String
    On Error GoTo Yes
    store.Insert "People", CB_Schema.RowOf("AmicusID", 55555, "Email", "x@example.org")
    Refused = "no"
    Exit Function
Yes:
    Refused = "yes"
End Function

Public Function Everything(ByVal store As Object) As String
    Dim names As Variant, i As Long, r As Collection, j As Long, cols As Variant, c As Long, s As TMSb
    Set s = New TMSb
    names = CB_Schema.Tables()
    For i = 0 To UBound(names)
        cols = CB_Schema.Columns(names(i))
        Set r = store.Rows(names(i))
        For j = 1 To r.Count
            s.Add names(i) & " "
            For c = 0 To UBound(cols)
                s.Add Replace(r.Item(j).GetText(CB_Schema.ColumnName(cols(c))), vbLf, "\n") & "|"
            Next c
            s.Add vbLf
        Next j
    Next i
    Everything = s.Text()
End Function

' "" when the same, else the first ten lines that differ.
Public Function DifferentLines(ByVal got As String, ByVal wanted As String) As String
    Dim a As Variant, b As Variant, i As Long, n As Long, x As String, y As String
    a = Split(got, vbLf)
    b = Split(wanted, vbLf)
    For i = 0 To IIf(UBound(a) > UBound(b), UBound(a), UBound(b))
        x = "(nothing)"
        y = "(nothing)"
        If i <= UBound(a) Then x = a(i)
        If i <= UBound(b) Then y = b(i)
        If x <> y Then
            n = n + 1
            If n <= 10 Then DifferentLines = DifferentLines & "line " & (i + 1) & ": database <" & Left$(x, 300) & ">, expected <" & Left$(y, 300) & ">" & vbLf
        End If
    Next i
End Function
