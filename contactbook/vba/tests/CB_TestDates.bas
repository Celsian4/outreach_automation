Attribute VB_Name = "CB_TestDates"
' The date every amicus and person was added: asked at an import, changed for a past import or for one
' entry, and used to flag contacts that may be outdated.
Option Explicit

Private Function Import(ByVal s As CBFakeStore, ByVal g As CBGrid, ByVal added As String) As String
    Import = ImportFrom(s, g, added, "past.xlsx")
End Function

Private Function ImportFrom(ByVal s As CBFakeStore, ByVal g As CBGrid, ByVal added As String, ByVal fileName As String) As String
    Dim rev As TMMap
    On Error GoTo Failed
    Set rev = CB_TestApply.Reviewed(s, g)
    If Len(added) > 0 Then rev.Add "Added", added
    ImportFrom = CB_Apply.Apply(s, rev, 1001, fileName)
    Exit Function
Failed:
    ImportFrom = "ERROR " & Err.Description
End Function

' The dates of a table's entries, in the order of their IDs.
Private Function DatesOf(ByVal s As CBFakeStore, ByVal table As String) As String
    Dim c As Collection, i As Long
    Set c = s.Rows(table)
    For i = 1 To c.Count
        DatesOf = DatesOf & c.Item(i).GetText("Added") & " "
    Next i
End Function

Private Function BookWithCase() As CBFakeStore
    Dim s As CBFakeStore
    Set s = CB_TestSheets.SeededStore()
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Doe v. Sample", "Kind", "Outreach")
    Set BookWithCase = s
End Function

Private Function SaveGrid(ByVal s As CBFakeStore, ByVal g As CBGrid) As String
    Dim grids As TMMap, names As Variant, i As Long
    On Error GoTo Failed
    Set grids = New TMMap
    names = Split(CB_Edit.EDIT_TABLES, " ")
    For i = 0 To UBound(names)
        grids.Add names(i), CB_Edit.TableGrid(s, names(i))
    Next i
    grids.Add "Import dates", g
    SaveGrid = CB_Edit.SaveTables(s, grids)
    Exit Function
Failed:
    SaveGrid = "ERROR " & Err.Description
End Function

Private Function EditError(ByVal s As CBFakeStore, ByVal id As Long, ByVal f As TMMap, ByVal person As Boolean) As String
    On Error GoTo Failed
    If person Then
        CB_Edit.SavePerson s, id, 10001, f
    Else
        CB_Edit.SaveAmicus s, id, f
    End If
    Exit Function
Failed:
    EditError = Err.Description
End Function

' An import as an earlier version logged it: without the IDs it added.
Private Sub Forget(ByVal s As CBFakeStore)
    Dim c As Collection, i As Long
    Set c = s.RowsWith("ChangeLog", "ActionName", "imported")
    For i = c.Count To 1 Step -1
        s.Remove "ChangeLog", c.Item(i).Item("ChangeID")
    Next i
End Sub

' One more contact for the League, on a sheet of its own.
Private Function OneMore(ByVal contact As String, ByVal email As String) As CBGrid
    Dim g As CBGrid
    Set g = New CBGrid
    g.Init 3
    g.AddRow Array("Organization", "Contact", "Email")
    g.AddRow Array("Example Rights League", contact, email)
    Set OneMore = g
End Function

Private Function Confirmed(ByVal s As CBFakeStore) As String
    Dim c As Collection, i As Long
    Set c = s.Rows("People")
    For i = 1 To c.Count
        Confirmed = Confirmed & c.Item(i).GetText("LastConfirmed") & " "
    Next i
End Function

Private Function RowText(ByVal g As CBGrid, ByVal r As Long) As String
    Dim c As Long
    For c = 1 To g.ColCount()
        RowText = RowText & g.Text(r, c) & "|"
    Next c
End Function

Public Sub Run()
    Dim s As CBFakeStore, g As CBGrid, more As CBGrid, f As TMMap, saved As String, before As String, text As String, id As Long, p As TMMap
    saved = CB_Schema.FixedToday
    CB_T.Start "ReadDate"
    CB_T.Eq CB_Dates.ReadDate(" 2024-03-15 ") & " " & CB_Dates.ReadDate("2024") & " " & CB_Dates.ReadDate("March 5, 2024") & " " & CB_Dates.ReadDate("2026-12-23"), "2024-03-15 2024-01-01 2024-03-05 2026-12-23"
    CB_T.Has CB_Dates.Wrong("soon"), "not ""soon"""
    CB_T.Has CB_Dates.Wrong(""), "must be a date"
    CB_T.Has CB_Dates.Wrong("2026-12-24"), "later than today"
    CB_T.Has CB_Dates.Wrong("2027"), "later than today"
    CB_T.Has CB_Dates.Wrong("1889"), "before 1990"
    CB_T.Has CB_Dates.Wrong("12"), "must be a date"
    CB_T.Has CB_Dates.Wrong("2024-02-31"), "must be a date"
    CB_T.Has CB_Dates.Wrong("March 5"), "must be a date"
    CB_T.Has CB_Dates.Wrong("3/15"), "must be a date"
    CB_T.Has CB_Dates.Wrong("2026-12-22; 2026-12-23"), "must be a date"

    CB_T.Start "ImportKeepsToday"
    Set s = BookWithCase()
    CB_Schema.FixedToday = "2026-12-22"
    CB_T.Has Import(s, CB_TestSheets.Sample("Organization"), ""), "Added 2 amici and 4 people"
    CB_T.Eq DatesOf(s, "Amici"), "2026-12-22 2026-12-22 "
    CB_T.Eq DatesOf(s, "People"), "2026-12-22 2026-12-22 2026-12-22 2026-12-22 "

    Forget s

    CB_T.Start "PastImportDated"
    ' The day after: two entries by hand, one of them on the day of the import, and one date changed by itself.
    Set f = CB_Schema.RowOf("AmicusName", "By Hand Fund", "Kind", "Organization", "Status", "Active")
    id = CB_Edit.SaveAmicus(s, 0, f)
    id = CB_Edit.SavePerson(s, 0, 10001, CB_Schema.RowOf("LastName", "Handy", "Email", "handy@example.org", "Status", "Current"))
    CB_Schema.FixedToday = "2026-12-23"
    text = EditError(s, 10003, CB_Schema.RowOf("LastName", "Dunn", "Email", "cy@example.org", "Status", "Current", "Added", "2020-05-01"), True)
    CB_T.Eq text, ""
    Set g = CB_Dates.ImportsGrid(s)
    CB_T.Eq g.RowCount(), 2
    CB_T.Eq RowText(g, 2), "C1001|Doe v. Sample|past.xlsx|2026-12-22|2|3|2026-12-22||"
    before = s.Dump()
    CB_T.Has SaveGrid(s, g), "Import dates: 0 changed"
    CB_T.EqNote s.Dump(), before, "nothing changed"
    g.SetCell 2, 8, "someday"
    CB_T.Has SaveGrid(s, g), "ERROR Import dates sheet, row 2: Date added must be a date"
    CB_T.EqNote s.Dump(), before, "nothing saved"
    g.SetCell 2, 8, "2023-02-01"
    CB_T.Has SaveGrid(s, g), "Import dates: 1 changed, for 5 amici and people"
    CB_T.Eq DatesOf(s, "Amici"), "2023-02-01 2023-02-01 2026-12-22 "
    CB_T.EqNote DatesOf(s, "People"), "2023-02-01 2023-02-01 2020-05-01 2023-02-01 2026-12-22 ", "its own date and one typed in by hand stay"
    CB_T.EqNote RowText(CB_Dates.ImportsGrid(s), 2), "C1001|Doe v. Sample|past.xlsx|2026-12-22|2|3|2023-02-01||", "and can be changed again"

    CB_T.Start "SameSheetAgain"
    Set more = CB_TestSheets.Sample("Organization")
    more.AddRow Array("Late League", "Lou Fay", "Head", "lou@late.example", "")
    CB_T.Has Import(s, more, "2024-03-15"), "Added 1 amicus and 1 person"
    CB_T.EqNote DatesOf(s, "Amici"), "2023-02-01 2023-02-01 2026-12-22 2024-03-15 ", "those already in the book keep theirs"
    Set g = CB_Dates.ImportsGrid(s)
    CB_T.Eq RowText(g, 2), "C1001|Doe v. Sample|past.xlsx|2026-12-22; 2026-12-23|3|4|2023-02-01; 2024-03-15||"
    CB_T.Has SaveGrid(s, g), "Import dates: 0 changed"
    g.SetCell 2, 8, "2022"
    CB_T.Has SaveGrid(s, g), "Import dates: 1 changed, for 7 amici and people"
    CB_T.Eq DatesOf(s, "Amici"), "2022-01-01 2022-01-01 2026-12-22 2022-01-01 "

    CB_T.Start "DatedAtTheImport"
    Set s = BookWithCase()
    text = Import(s, CB_TestSheets.Sample("Organization"), "2024-03-15")
    CB_T.Eq DatesOf(s, "Amici") & DatesOf(s, "People"), "2024-03-15 2024-03-15 2024-03-15 2024-03-15 2024-03-15 2024-03-15 "
    CB_T.Eq RowText(CB_Dates.ImportsGrid(s), 2), "C1001|Doe v. Sample|past.xlsx|2026-12-23|2|4|2024-03-15||"
    CB_Merge.MergeAmici s, 10002, 10001
    CB_T.EqNote RowText(CB_Dates.ImportsGrid(s), 2), "C1001|Doe v. Sample|past.xlsx|2026-12-23|1|4|2024-03-15||", "after a merge"

    CB_T.Start "TwoSheetsOneCase"
    Set s = BookWithCase()
    text = ImportFrom(s, CB_TestSheets.Sample("Organization"), "2022-01-01", "first.xlsx")
    text = ImportFrom(s, OneMore("Zoe Kay", "zoe@example.org"), "2022-01-01", "second.xlsx")
    CB_T.Has text, "Added 0 amici and 1 person"
    Set g = CB_Dates.ImportsGrid(s)
    CB_T.Eq RowText(g, 2) & RowText(g, 3), "C1001|Doe v. Sample|first.xlsx|2026-12-23|2|4|2022-01-01||C1001|Doe v. Sample|second.xlsx|2026-12-23|0|1|2022-01-01||"
    g.SetCell 2, 8, "2020"
    CB_T.Has SaveGrid(s, g), "Import dates: 1 changed, for 6 amici and people"
    CB_T.EqNote s.Find("People", 10005).GetText("Added"), "2022-01-01", "the other sheet's contact"

    CB_T.Start "TwoSheetsOfAnEarlierVersion"
    Set s = BookWithCase()
    CB_Schema.FixedToday = "2026-12-21"
    text = ImportFrom(s, CB_TestSheets.Sample("Organization"), "", "first.xlsx")
    CB_Schema.FixedToday = "2026-12-22"
    text = ImportFrom(s, OneMore("Zoe Kay", "zoe@example.org"), "", "second.xlsx")
    CB_Schema.FixedToday = "2026-12-23"
    Forget s
    Set g = CB_Dates.ImportsGrid(s)
    CB_T.Eq RowText(g, 2) & RowText(g, 3), "C1001|Doe v. Sample|first.xlsx|2026-12-21|2|4|2026-12-21||C1001|Doe v. Sample|second.xlsx|2026-12-22|0|1|2026-12-22||"

    CB_T.Start "SheetLeftOpen"
    text = ImportFrom(s, OneMore("Yan Bell", "yan@example.org"), "", "first.xlsx")
    before = s.Dump()
    CB_T.Has SaveGrid(s, g), "Import dates: 0 changed"
    CB_T.EqNote s.Dump(), before, "a row nobody typed in changes nothing"

    CB_T.Start "ReplacedOnAReturnedSheet"
    id = CB_Apply.SaveNewContact(s, 10001, 10001, CB_Schema.RowOf("Contact", "Una Swap", "Email", "una@example.org"))
    CB_T.EqNote RowText(CB_Dates.ImportsGrid(s), 2), "C1001|Doe v. Sample|first.xlsx|2026-12-21; 2026-12-23|2|5|2026-12-21; 2026-12-23||", "not from the import"

    CB_T.Start "CaseWithABriefDate"
    Set s = BookWithCase()
    s.Update "Cases", 1001, CB_Schema.RowOf("BriefDue", "2027-02-01")
    text = Import(s, CB_TestSheets.Sample("Organization"), "")
    CB_T.EqNote Confirmed(s), "2026-12-23  2026-12-23 2026-12-23 ", "no later than the import"
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "2027-02-01")          ' as an earlier version saved it
    s.Update "People", 10004, CB_Schema.RowOf("LastConfirmed", "2026-12-20")          ' confirmed otherwise
    Set g = CB_Dates.ImportsGrid(s)
    g.SetCell 2, 8, "2021"
    text = SaveGrid(s, g)
    CB_T.Eq Confirmed(s), "2021-01-01  2021-01-01 2026-12-20 "
    CB_T.Eq CB_Dates.Outdated(s.Find("People", 10001), 730), "last confirmed 2021-01-01"
    Set g = CB_Dates.ImportsGrid(s)
    g.SetCell 2, 8, "2026-06-01"
    text = SaveGrid(s, g)
    CB_T.EqNote Confirmed(s), "2026-06-01  2026-06-01 2026-12-20 ", "and back"
    Set s = BookWithCase()
    s.Update "Cases", 1001, CB_Schema.RowOf("BriefDue", "2026-06-01")
    text = Import(s, CB_TestSheets.Sample("Organization"), "2022-01-01")
    CB_T.EqNote Confirmed(s), "2022-01-01  2022-01-01 2022-01-01 ", "the sheet is older than the brief"

    CB_T.Start "Outdated"
    Set s = CB_TestPropose.SmallBook()
    s.Update "People", 10001, CB_Schema.RowOf("Added", "2024-12-23")
    CB_T.EqNote CB_Dates.Outdated(s.Find("People", 10001), 730), "", "730 days is still fresh"
    s.Update "People", 10001, CB_Schema.RowOf("Added", "2024-12-22")
    CB_T.Eq CB_Dates.Outdated(s.Find("People", 10001), 730), "added 2024-12-22 and not confirmed since"
    CB_T.Eq CB_Reports.BookCheck(s).Item(1).GetText("Problem"), "may be outdated: added 2024-12-22 and not confirmed since"
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "2026-01-01")
    CB_T.EqNote CB_Dates.Outdated(s.Find("People", 10001), 730), "", "confirmed since"
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "", "Added", "")
    CB_T.EqNote CB_Dates.Outdated(s.Find("People", 10001), 730), "", "no date at all"

    CB_T.Start "OneEntry"
    s.Update "Amici", 10001, CB_Schema.RowOf("Added", "2026-12-01")
    Set f = CB_Schema.RowOf("AmicusName", "Example Rights League", "Kind", "Organization", "Status", "Active")
    CB_T.Eq EditError(s, 10001, f, False) & s.Find("Amici", 10001).GetText("Added"), "2026-12-01"
    f.Add "Added", "2021"
    CB_T.Eq EditError(s, 10001, f, False) & s.Find("Amici", 10001).GetText("Added"), "2021-01-01"
    before = s.Dump()
    f.Add "Added", "2030-01-01"
    CB_T.Has EditError(s, 10001, f, False), "later than today"
    CB_T.EqNote s.Dump(), before, "nothing saved"
    f.Add "Added", ""
    CB_T.Eq s.Find("Amici", CB_Edit.SaveAmicus(s, 0, f)).GetText("Added"), "2026-12-23"
    s.Update "People", 10001, CB_Schema.RowOf("Added", "2023-01-01")
    Set f = CB_Schema.RowOf("LastName", "Poe", "Email", "ann@example.org", "Status", "Current")
    CB_T.Eq EditError(s, 10001, f, True) & s.Find("People", 10001).GetText("LastConfirmed"), ""
    f.Add "Email", "ann@new.example"
    CB_T.Eq EditError(s, 10001, f, True) & s.Find("People", 10001).GetText("Added"), "2023-01-01"
    CB_T.EqNote s.Find("People", 10001).GetText("LastConfirmed"), "2026-12-23", "an address typed today is good as of today"
    f.Add "Added", "soon"
    CB_T.Has EditError(s, 10001, f, True), "must be a date"

    CB_T.Start "MergedDates"
    Set p = CB_Schema.RowOf("Email", "a@x.example", "Added", "2020-01-01")
    Set f = CB_Schema.RowOf("Email", "b@x.example", "Added", "2024-01-01")
    CB_T.Eq CB_Merge.DateOf("Added", p, f, "a@x.example") & " " & CB_Merge.DateOf("Added", p, f, "B@x.example") & " " & CB_Merge.DateOf("Added", p, f, "c@x.example"), "2020-01-01 2024-01-01 "
    f.Add "Email", "a@x.example"
    CB_T.EqNote CB_Merge.DateOf("Added", p, f, "a@x.example"), "2024-01-01", "both have it"
    Set s = CB_TestPropose.SmallBook()
    s.Update "Amici", 10001, CB_Schema.RowOf("Added", "2026-12-01")
    s.Update "Amici", 10002, CB_Schema.RowOf("Added", "2025-12-01")
    CB_Merge.MergeAmici s, 10002, 10001
    CB_T.EqNote s.Find("Amici", 10001).GetText("Added"), "2025-12-01", "in the book since the first of the two"
    CB_Schema.FixedToday = saved
End Sub
