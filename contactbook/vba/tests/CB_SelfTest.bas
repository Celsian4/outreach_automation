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
             "Tests: " & CB_Tests.RunAll() & vbLf & "Access file: " & DatabaseReport(folder & "\Scratch.accdb")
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
    Dim s As CBAdoStore, got As String, wanted As String, different As String, started As Double, dateBefore As String
    dateBefore = CB_Schema.FixedToday
    wanted = Scenario(New CBFakeStore)
    On Error GoTo Failed
    started = Timer
    Set s = New CBAdoStore
    s.CreateNew path
    got = Scenario(s)
    s.Disconnect
    s.Connect path                                ' still there after closing and opening again
    different = DifferentLines(got, wanted)
    If s.Rows("Amici").Count <> 3 Then different = different & "reopened file has " & s.Rows("Amici").Count & " amici" & vbLf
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
End Function

' The same work on any store: the odd values, a refused row, an undo, an import, a failed
' import, a merge and a list. Returns what each step said and everything in the book after it.
Public Function Scenario(ByVal store As Object) As String
    Dim out As TMSb, reviewed As TMMap, p As TMMap, merges As Collection, rules As Collection, list As TMMap, picks As Collection, dateBefore As String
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
    Set picks = CB_Lists.ReadPicks(store, CB_Lists.ListGrid(list))
    out.Add "contacted: " & CB_Lists.RecordPicks(store, picks, 1001, "merge.xlsx") & vbLf
    out.Add "problems: " & CB_Reports.BookCheck(store).Count & vbLf
    out.Add Everything(store)
    CB_Schema.FixedToday = dateBefore
    Scenario = out.Text()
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
