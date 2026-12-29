Attribute VB_Name = "CB_TestCompare"
Option Explicit

' The attorney sheet of the test list, recorded as S1. Rows: 2 Academics, 3 Dee Lane, 4 Advocacy
' organizations, 5 Ann Poe, 6 Cy Dunn, 7 Ida Moss, 8 Press Organizations, 9 Gil Hart.
Public Function Recorded(ByVal s As CBFakeStore) As CBGrid
    Dim g As CBGrid, id As Long
    Set g = CB_TestAttorney.Attorney(s)
    id = CB_Sheets.Record(s, 1001, "attorney", "C:\out\Doe v. Sample attorney sheet.xlsx", CB_Sheets.RowsToRecord(g))
    Set Recorded = g
End Function

Public Function CompareWith(ByVal s As CBFakeStore, ByVal g As CBGrid, ByVal answered As String) As TMMap
    Dim answers As TMMap
    Set answers = New TMMap
    If Len(answered) > 0 Then answers.Add answered, True
    Set CompareWith = CB_Compare.CompareSheet(s, g, CB_Compare.SheetFor(s, g, "x.xlsx", 1001, "attorney"), 1001, answers)
End Function

' Each proposed row as "Action|Name|Differences|Reason", one per line; or the question.
Public Function Told(ByVal result As TMMap) As String
    Dim rows As Collection, i As Long, r As TMMap
    If Len(result.GetText("Question")) > 0 Then
        Told = "? " & result.GetText("QuestionId") & " " & result.GetText("Question")
        Exit Function
    End If
    Set rows = result.Item("Rows")
    For i = 1 To rows.Count
        Set r = rows.Item(i)
        If i > 1 Then Told = Told & vbLf
        Told = Told & r.GetText("Action") & "|" & r.GetText("Name") & "|" & r.GetText("Differences") & "|" & r.GetText("Reason")
    Next i
End Function

Public Function Without(ByVal g As CBGrid, ByVal gone As String) As CBGrid
    Dim out As CBGrid, r As Long, c As Long
    Set out = New CBGrid
    out.Init g.ColCount()
    For r = 1 To g.RowCount()
        If InStr(" " & gone & " ", " " & r & " ") = 0 Then
            out.AddRow Array("")
            For c = 1 To g.ColCount()
                out.SetCell out.RowCount(), c, g.Text(r, c)
            Next c
            out.SetFormat out.RowCount(), g.FormatKey(r)
        End If
    Next r
    Set Without = out
End Function

' The rows in another order, "1 3 2".
Private Function Ordered(ByVal g As CBGrid, ByVal order As String) As CBGrid
    Dim out As CBGrid, rows As Variant, i As Long, c As Long
    rows = Split(order, " ")
    Set out = New CBGrid
    out.Init g.ColCount()
    For i = 0 To UBound(rows)
        out.AddRow Array("")
        For c = 1 To g.ColCount()
            out.SetCell i + 1, c, g.Text(CLng(rows(i)), c)
        Next c
        out.SetFormat i + 1, g.FormatKey(CLng(rows(i)))
    Next i
    Set Ordered = out
End Function

Public Sub PutCell(ByVal g As CBGrid, ByVal r As Long, ByVal heading As String, ByVal text As String)
    g.SetCell r, g.ColumnOf(heading), text
End Sub

Private Function NoIdColumns(ByVal g As CBGrid) As CBGrid
    Dim out As CBGrid, r As Long, c As Long
    Set out = New CBGrid
    out.Init g.ColCount() - 2
    For r = 1 To g.RowCount()
        out.AddRow Array("")
        For c = 1 To g.ColCount() - 2
            out.SetCell r, c, g.Text(r, c)
        Next c
        out.SetFormat r, g.FormatKey(r)
        out.SetStruck r, g.Struck(r)
        out.SetComment r, g.Comment(r)
    Next r
    Set NoIdColumns = out
End Function

Private Function EditedRow(ByVal s As CBFakeStore, ByVal r As Long, ByVal heading As String, ByVal text As String) As String
    Dim g As CBGrid, found As String
    Set g = Recorded(s)
    PutCell g, r, heading, text
    found = Told(CompareWith(s, g, ""))
    EditedRow = found
    CB_T.EqNote Told(CompareWith(s, NoIdColumns(g), "")), found, "the same without the hidden IDs"
End Function

Private Function Book() As CBFakeStore
    Set Book = CB_TestAttorney.TwoPicked()
End Function

Private Sub SetOutcome(ByVal s As CBFakeStore, ByVal id As Long, ByVal outcome As String)
    s.Update "Listings", id, CB_Schema.RowOf("Outcome", outcome)
End Sub

Private Sub Table()
    Dim s As CBFakeStore, g As CBGrid, out As TMMap, row As TMMap
    CB_T.Start "Untouched"
    Set s = Book()
    Set g = Recorded(s)
    Set out = CompareWith(s, g, "")
    CB_T.Eq Told(out), ""
    CB_T.Eq out.GetText("Summary"), "Nothing was changed on this sheet."
    CB_T.EqNote Told(CompareWith(s, NoIdColumns(g), "")), "", "without the hidden IDs"

    CB_T.Start "TakeOff"
    CB_T.Eq Told(CompareWith(s, Without(g, "7"), "")), "Take off|Test Policy Center||its row was deleted"
    CB_T.Eq Told(CompareWith(s, Without(g, "5 6"), "")), "Take off|Example Rights League||its row was deleted"
    SetOutcome s, 4, "Contacted"
    CB_T.Eq Told(CompareWith(s, Without(g, "7"), "")), "Decide|Test Policy Center||its row was deleted, but it was already contacted on this case: type Take off or Keep"

    CB_T.Start "OneOfTwo"
    Set s = Book()
    Set g = Without(Recorded(s), "6")
    Set out = CompareWith(s, g, "")
    CB_T.Eq Told(out), "Drop|Example Rights League|Cy Dunn won't be used on this case|"
    CB_T.Eq out.Item("Rows").Item(1).GetText("PersonID"), "P10002"

    CB_T.Start "UseCleared"
    Set s = Book()
    CB_TestAttorney.Change s, "attorney_contacts", "all"
    s.Update "Listings", 1, CB_Schema.RowOf("Picked", "10001")
    Set g = Recorded(s)
    CB_T.Eq Told(CompareWith(s, g, "")), ""
    PutCell g, 5, "Use", ""
    PutCell g, 6, "Use", "x"
    CB_T.Eq Told(CompareWith(s, g, "")), "Drop|Example Rights League|Ann Poe won't be used on this case|" & vbLf & "Use|Example Rights League|Cy Dunn will be used on this case|"

    CB_T.Start "StruckRows"
    Set s = Book()
    Set g = Recorded(s)
    g.SetStruck 7, "all"
    CB_T.Eq Told(CompareWith(s, g, "")), "Decide|Test Policy Center||Struck through: type Take off or Keep"
    g.SetStruck 7, "part"
    CB_T.Eq Told(CompareWith(s, g, "")), "Decide|Test Policy Center||Partly struck through: type Take off or Keep"
    Set g = Recorded(s)
    g.SetStruck 6, "all"
    CB_T.Eq Told(CompareWith(s, g, "")), "Decide|Example Rights League||Struck through: type Take off, Drop for this contact alone, or Keep"
    g.SetStruck 5, "all"
    CB_T.EqNote Told(CompareWith(s, g, "")), "Decide|Example Rights League||Struck through: type Take off or Keep", "both rows, asked once"

    CB_T.Start "Corrected"
    CB_T.Eq EditedRow(Book(), 5, "Email", "Ann@new.example"), "Update|Example Rights League|Email: ann@example.org to ann@new.example|"
    CB_T.Eq EditedRow(Book(), 5, "Role", "General Counsel"), "Update|Example Rights League|Role: Legal Director to General Counsel|"
    CB_T.Eq EditedRow(Book(), 5, "Contact", "Ann Pole"), "Update|Example Rights League|Contact: Ann Poe to Ann Pole|"
    CB_T.Eq EditedRow(Book(), 7, "Organization", "Test Policy Centre"), "Update|Test Policy Centre|Organization: Test Policy Center to Test Policy Centre|"
    Set s = Book()
    Set g = Recorded(s)
    PutCell g, 5, "Role", "General Counsel"
    Set row = CompareWith(s, g, "").Item("Rows").Item(1)
    CB_T.EqNote row.GetText("Contact") & row.GetText("Email") & row.GetText("AmicusID") & row.GetText("PersonID"), "Ann Poeann@example.orgA10001P10001", "the rest of the row is the book's"
    CB_T.Start "Cleared"
    CB_T.Eq EditedRow(Book(), 5, "Role", ""), "Note|Example Rights League||Role was cleared on the sheet; the book keeps Legal Director"

End Sub

Private Sub TableTwo()
    Dim s As CBFakeStore, g As CBGrid, out As TMMap, row As TMMap
    CB_T.Start "SwapContact"
    Set s = Book()
    Set g = Recorded(s)
    PutCell g, 5, "Contact", "Bo Roe"
    PutCell g, 5, "Email", "bo@example.org"
    CB_T.Eq Told(CompareWith(s, g, "")), "Swap|Example Rights League|Bo Roe instead of Ann Poe|"
    CB_T.EqNote EditedRow(Book(), 5, "Contact", "Bo Roe"), "Swap|Example Rights League|Bo Roe instead of Ann Poe|", "a shared address"

    CB_T.Start "Moved"
    Set s = Book()
    Set g = Ordered(Recorded(s), "1 4 5 6 7 8 9 3 2")
    CB_T.Eq Told(CompareWith(s, g, "")), "Update|Prof. Dee Lane|Sub-header: Academics to Press Organizations|" & vbLf & "Add tag|Prof. Dee Lane|Tag: Press|goes with the new sub-header; Keep leaves the tags as they are"
    CB_T.Eq CompareWith(s, g, "").Item("Rows").Item(2).GetText("Category"), "Press"

    CB_T.Start "FilingAdded"
    CB_T.Eq EditedRow(Book(), 5, "Filing", "Filed in Smith v. Example (2019); ask Bo"), "Update|Example Rights League|Past case: Smith v. Example (2019)|not read as a past case: ""ask Bo"""
    CB_T.Start "NoteAndComment"
    Set s = Book()
    Set g = Recorded(s)
    PutCell g, 7, "Notes", "Ask Bo first"
    g.SetComment 7, "Email: JD: is this right?"
    Set out = CompareWith(s, g, "")
    CB_T.Eq Told(out), "Note|Test Policy Center||"
    CB_T.Eq out.Item("Rows").Item(1).GetText("Notes"), "Ask Bo first; Comment on Email: JD: is this right?"
    Set g = Recorded(s)
    g.SetComment 4, "Organization: JD: more of these"
    CB_T.Eq CompareWith(s, g, "").GetText("Summary"), "Nothing was changed on this sheet. Comment on row 4: Organization: JD: more of these."

    CB_T.Start "StatusYes"
    Set s = Book()
    Set g = Recorded(s)
    PutCell g, 7, "Status", "Yes"
    Set row = CompareWith(s, g, "").Item("Rows").Item(1)
    CB_T.Eq row.GetText("Action") & "|" & row.GetText("Outcome") & "|" & row.GetText("Notes"), "Note||Status as written: Yes"
    PutCell g, 7, "Status", "no"
    CB_T.Eq Told(CompareWith(s, g, "")), "Decide|Test Policy Center||Status says ""no"": type Take off or Keep"
    PutCell g, 7, "Status", "Signed"
    Set row = CompareWith(s, g, "").Item("Rows").Item(1)
    CB_T.Eq row.GetText("Action") & "|" & row.GetText("Outcome") & "|" & row.GetText("Differences"), "Update|Signed|Status: Signed"
    SetOutcome s, 4, "Contacted"
    PutCell g, 7, "Status", "Yes"
    Set row = CompareWith(s, g, "").Item("Rows").Item(1)
    CB_T.Eq row.GetText("Action") & "|" & row.GetText("Outcome"), "Update|Signed"
    PutCell g, 7, "Status", "no"
    CB_T.Eq CompareWith(s, g, "").Item("Rows").Item(1).GetText("Outcome"), "Declined"
End Sub

Private Function WhichError(ByVal s As CBFakeStore, ByVal g As CBGrid, ByVal name As String) As String
    Dim t As TMMap
    On Error GoTo Failed
    Set t = CB_Compare.SheetFor(s, g, name, 1001, "attorney")
    WhichError = "none"
    If Not t Is Nothing Then WhichError = "S" & t.GetText("SheetID")
    Exit Function
Failed:
    WhichError = Err.Description
End Function

Private Sub Whole()
    Dim s As CBFakeStore, g As CBGrid, x As CBGrid, out As TMMap, id As Long, text As String
    CB_T.Start "Sorted"
    Set s = Book()
    Set g = Recorded(s)
    ' By organization: Academics, Advocacy, Example, Example, Press, Prof., Sample, Test
    Set x = Ordered(g, "1 2 4 5 6 8 3 9 7")
    text = Told(CompareWith(s, x, ""))
    CB_T.Eq Left$(text, 32), "? sorted This sheet looks sorted"
    CB_T.Eq Told(CompareWith(s, x, "sorted")), ""
    Set x = Ordered(g, "1 5 6 3 9 7 2 4 8")            ' by email
    CB_T.Eq Left$(Told(CompareWith(s, x, "")), 32), "? sorted This sheet looks sorted"
    CB_T.Eq Told(CompareWith(s, x, "sorted")), ""

    CB_T.Start "WhichSheet"
    CB_T.Eq WhichError(s, g, "Doe v. Sample attorney sheet (JD edits).xlsx"), "S1"
    Set g = Recorded(s)
    CB_T.EqNote WhichError(s, g, "renamed.xlsx"), "S2", "the latest"
    Set x = New CBGrid
    x.Init 2
    x.AddRow Array("Organization", "Sheet S1")
    CB_T.Eq WhichError(s, x, "renamed.xlsx"), "S1"
    id = s.Insert("Cases", CB_Schema.RowOf("ShortName", "Roe v. Sample", "Kind", "Outreach"))
    id = s.Insert("Sheets", CB_Schema.RowOf("CaseID", 1002, "Kind", "attorney", "FilePath", "C:\out\Roe v. Sample attorney sheet.xlsx"))
    x.SetCell 1, 2, "Sheet S3"
    CB_T.Eq WhichError(s, x, "renamed.xlsx"), "This sheet was written for C1002 Roe v. Sample. Choose that case first."
    CB_T.Has WhichError(s, g, "roe v. sample attorney sheet edits.xlsx"), "written for C1002"

    CB_T.Start "ColumnGone"
    Set s = Book()
    Set g = Recorded(s)
    Set x = New CBGrid
    x.Init 5
    For id = 1 To g.RowCount()
        x.AddRow Array(g.Text(id, 1), g.Text(id, 2), g.Text(id, 4), g.Text(id, 8), g.Text(id, 9))
        x.SetFormat id, g.FormatKey(id)
    Next id
    CB_T.Eq Told(CompareWith(s, x, "")), ""

    CB_T.Start "CopiedRow"
    Set x = Ordered(g, "1 2 3 4 5 5 6 7 8 9")
    PutCell x, 6, "Organization", "Bright Line Forum"
    PutCell x, 6, "Contact", "Hal Orr"
    PutCell x, 6, "Email", "hal@bright.example"
    Set out = CompareWith(s, x, "")
    CB_T.Eq Told(out), "Category|Advocacy organizations||" & vbLf & "New|Bright Line Forum||"
    CB_T.Eq out.Item("Categories").Count & out.Item("Categories").Item(1).GetText("Tags"), "1Advocacy organization"
    CB_T.EqNote Told(CompareWith(s, Ordered(g, "1 2 3 4 5 5 6 7 8 9"), "")), "", "pasted twice"
    CB_T.Start "AddedStatus"
    PutCell x, 6, "Status", "Yes"
    CB_T.Eq CompareWith(s, x, "").Item("Rows").Item(2).GetText("Outcome") & CompareWith(s, x, "").Item("Rows").Item(2).GetText("Notes"), "Status as written: Yes"
    x.SetStruck 6, "all"
    CB_T.EqNote Told(CompareWith(s, x, "")), "", "added and struck through again"
    CB_T.Start "SecondContact"
    Set x = Ordered(g, "1 2 3 4 5 6 7 7 8 9")
    PutCell x, 8, "Contact", "Lu Park"
    PutCell x, 8, "Email", "lu@policy.example"
    CB_T.Eq Told(CompareWith(s, x, "")), "Category|Advocacy organizations||" & vbLf & "Match A10004|Test Policy Center|New contact|same name; already on this list; this adds the contact"

End Sub

Private Sub WholeTwo()
    Dim s As CBFakeStore, g As CBGrid, id As Long, text As String
    Set s = Book()
    Set g = Recorded(s)
    CB_T.Start "HalfMissing"
    CB_T.Eq Left$(Told(CompareWith(s, Without(g, "3 5 6 7"), "")), 26), "? missing 3 of the 4 amici"
    CB_T.Eq Told(CompareWith(s, Without(g, "3 7"), "")), "Take off|Prof. Dee Lane||its row was deleted" & vbLf & "Take off|Test Policy Center||its row was deleted"

    CB_T.Start "SecondAttorney"
    s.Update "People", 10001, CB_Schema.RowOf("Email", "ann@new.example", "PreviousEmails", "ann@example.org")
    CB_T.Eq Told(CompareWith(s, g, "")), ""
    PutCell g, 5, "Email", "ann@third.example"
    CB_T.Has Told(CompareWith(s, g, "")), "Decide|Example Rights League||Email went out as ann@example.org, the book now has ann@new.example, this sheet says ann@third.example"

    CB_T.Start "TypedOverWithKnown"
    Set s = Book()
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Bright Line Forum", "Kind", "Organization", "Status", "Active"))
    Set g = Recorded(s)
    PutCell g, 7, "Organization", "Bright Line Forum"
    text = Told(CompareWith(s, g, ""))
    CB_T.Has text, "Match A10005|Bright Line Forum|"
    CB_T.Has text, "Take off|Test Policy Center|"

    CB_T.Start "RemovedMeanwhile"
    Set s = Book()
    Set g = Recorded(s)
    s.Update "Listings", 4, CB_Schema.RowOf("OnList", "no")
    CB_T.Eq Told(CompareWith(s, g, "")), ""
    PutCell g, 7, "Role", "President"
    CB_T.Eq Told(CompareWith(s, g, "")), "Update|Test Policy Center|Role: Director to President|it is off this case's list now, and stays off"

    CB_T.Start "NoRecord"
    Set s = Book()
    Set g = CB_TestAttorney.Attorney(s)
    CB_T.Eq Told(CompareWith(s, Without(g, "7"), "")), ""
    CB_T.Has CompareWith(s, g, "").GetText("Summary"), "nothing will be taken off"

    CB_T.Start "ColumnsReordered"
    Set s = Book()
    CB_TestAttorney.Change s, "attorney_columns", "Email;Organization;Contact"
    Set g = Recorded(s)
    CB_T.Eq g.Text(2, 2) & Told(CompareWith(s, g, "")), "Academics"
End Sub

Private Function CompareEmail(ByVal s As CBFakeStore, ByVal g As CBGrid) As TMMap
    Dim answers As TMMap
    Set answers = New TMMap
    Set CompareEmail = CB_Compare.CompareSheet(s, g, CB_Compare.SheetFor(s, g, "x.xlsx", 1001, "email"), 1001, answers, "email")
End Function

Private Sub Emails()
    Dim s As CBFakeStore, g As CBGrid, id As Long, x As CBGrid
    CB_T.Start "EmailSheetBack"
    Set s = Book()
    Set g = CB_Generate.EmailGrid(s, CB_Lists.SavedList(s, 1001), 1001, Nothing)
    id = CB_Sheets.Record(s, 1001, "email", "C:\out\merge.xlsx", CB_Sheets.RowsToRecord(g))
    CB_T.Eq Told(CompareEmail(s, g)), ""
    PutCell g, 2, "To", "ann@new.example"
    CB_T.Eq Told(CompareEmail(s, g)), "Update|Example Rights League|Email: ann@example.org to ann@new.example|"
    PutCell g, 2, "To", "ann@example.org"
    PutCell g, 2, "CC", "new@example.org"
    CB_T.EqNote Told(CompareEmail(s, g)), "Swap|Example Rights League|new@example.org instead of Cy Dunn|", "another CC address"
    PutCell g, 2, "CC", ""
    CB_T.EqNote Told(CompareEmail(s, g)), "Drop|Example Rights League|Cy Dunn won't be used on this case|", "no CC"
    Set x = New CBGrid
    x.Init 4
    x.AddRow Array("Email", "Name", "Organization", "Docket")
    x.AddRow Array("hal@bright.example", "Hal Orr", "Bright Line Forum", "1")
    x.AddRow Array("ida@policy.example", "Ida Moss", "Test Policy Center", "1")
    CB_T.Truth CB_Compare.SheetFor(s, x, "mine.xlsx", 1001, "email") Is Nothing, "made by hand"
    CB_T.Eq Told(CompareEmail(s, x)), "New|Bright Line Forum||"
End Sub

' In parts, since each takes long in LibreOffice.
Public Sub Run(ByVal part As Long)
    Select Case part
    Case 1
        Table
    Case 2
        TableTwo
    Case 3
        Whole
    Case 4
        WholeTwo
        Emails
    End Select
End Sub
