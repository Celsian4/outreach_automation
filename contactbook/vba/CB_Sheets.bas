Attribute VB_Name = "CB_Sheets"
' The sheets the book writes for a case: a record of what each one held, cell by cell, so that a
' copy that comes back can be compared with what went out.
Option Explicit

' Remembers a file that was written. kind is "attorney" or "email". Each of rows has AmicusID,
' PersonIDs, Category and Cells (heading -> text). Returns the sheet's ID.
Public Function Record(ByVal store As Object, ByVal caseId As Long, ByVal kind As String, ByVal path As String, ByVal rows As Collection) As Long
    Dim i As Long, r As TMMap, row As TMMap, failure As String, id As Long
    store.BeginChange
    On Error GoTo Failed
    id = store.Insert("Sheets", CB_Schema.RowOf("CaseID", caseId, "Kind", kind, "FilePath", path, "WrittenOn", CB_Schema.Today()))
    For i = 1 To rows.Count
        Set r = rows.Item(i)
        Set row = CB_Schema.RowOf("SheetID", id, "RowOrder", i, "AmicusID", r.Item("AmicusID"), "PersonIDs", r.GetText("PersonIDs"))
        row.Add "Category", r.GetText("Category")
        row.Add "Cells", Packed(r.Item("Cells"))
        store.Insert "SheetRows", row
    Next i
    store.CommitChange
    Record = id
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Err.Raise CB_Schema.CB_ERROR, "CB_Sheets", failure
End Function

' The rows of a sheet the book made, with its own Amicus ID and Person ID columns, for Record.
Public Function RowsToRecord(ByVal g As CBGrid) As Collection
    Dim out As Collection, r As Long, c As Long, row As TMMap, cells As TMMap, person As Long
    Set out = New Collection
    For r = 2 To g.RowCount()
        If CB_Schema.ReadId("Amici", g.Under(r, "Amicus ID")) > 0 Then
            Set cells = New TMMap
            For c = 1 To g.ColCount()
                If Len(g.Text(1, c)) > 0 Then cells.Add g.Text(1, c), g.Text(r, c)
            Next c
            person = CB_Schema.ReadId("People", g.Under(r, "Person ID"))
            Set row = CB_Schema.RowOf("AmicusID", CB_Schema.ReadId("Amici", g.Under(r, "Amicus ID")), "PersonIDs", IIf(person > 0, CStr(person), ""), "Category", "")
            row.Add "Cells", cells
            out.Add row
        End If
    Next r
    Set RowsToRecord = out
End Function

' The newest sheet of that kind written for the case, or Nothing.
Public Function Latest(ByVal store As Object, ByVal caseId As Long, ByVal kind As String) As TMMap
    Dim all As Collection, i As Long
    Set Latest = Nothing
    Set all = store.RowsWith("Sheets", "CaseID", caseId)
    For i = 1 To all.Count
        If all.Item(i).GetText("Kind") = kind Then Set Latest = all.Item(i)
    Next i
End Function

' What a sheet held: AmicusID, PersonIDs, Category and Cells for each row, in order. Amici and
' people that were merged since answer to what they were merged into.
Public Function RowsOf(ByVal store As Object, ByVal sheetId As Long) As Collection
    Dim out As Collection, all As Collection, i As Long, r As TMMap, row As TMMap, ids As Collection, j As Long, people As String
    Set out = New Collection
    Set all = store.RowsWith("SheetRows", "SheetID", sheetId)
    For i = 1 To all.Count
        Set r = all.Item(i)
        people = ""
        Set ids = CB_Import.Parts(r.GetText("PersonIDs"))
        For j = 1 To ids.Count
            people = CB_Apply.WithId(people, StillPerson(store, CLng(ids.Item(j))))
        Next j
        Set row = CB_Schema.RowOf("AmicusID", CB_Merge.Survivor(store, r.Item("AmicusID")), "PersonIDs", people, "Category", r.GetText("Category"))
        row.Add "Cells", Unpacked(r.GetText("Cells"))
        out.Add row
    Next i
    Set RowsOf = out
End Function

Private Function StillPerson(ByVal store As Object, ByVal id As Long) As Long
    Dim p As TMMap, hops As Long
    StillPerson = id
    For hops = 1 To 50
        Set p = store.Find("People", StillPerson)
        If p Is Nothing Then Exit Function
        If p.Item("MergedInto") = 0 Then Exit Function
        StillPerson = p.Item("MergedInto")
    Next hops
End Function

' One line per filled cell: heading, tab, text, with \ before a backslash, tab or line break.
Private Function Packed(ByVal cells As TMMap) As String
    Dim i As Long, s As TMSb
    Set s = New TMSb
    For i = 1 To cells.Count
        If Len(cells.GetText(cells.KeyAt(i))) > 0 Then
            If Len(s.Text()) > 0 Then s.Add vbLf
            s.Add Escaped(cells.KeyAt(i)) & vbTab & Escaped(cells.GetText(cells.KeyAt(i)))
        End If
    Next i
    Packed = s.Text()
End Function

Private Function Escaped(ByVal s As String) As String
    Escaped = Replace(Replace(Replace(Replace(s, "\", "\\"), vbTab, "\t"), vbLf, "\n"), vbCr, "\r")
End Function

Private Function Plain(ByVal s As String) As String
    Dim p As Long, out As TMSb, from As Long
    Set out = New TMSb
    from = 1
    p = InStr(s, "\")
    Do While p > 0
        out.Add Mid$(s, from, p - from)
        Select Case Mid$(s, p + 1, 1)
        Case "t"
            out.Add vbTab
        Case "n"
            out.Add vbLf
        Case "r"
            out.Add vbCr
        Case Else
            out.Add "\"
        End Select
        from = p + 2
        p = InStr(from, s, "\")
    Loop
    out.Add Mid$(s, from)
    Plain = out.Text()
End Function

Private Function Unpacked(ByVal text As String) As TMMap
    Dim out As TMMap, lines As Variant, i As Long, p As Long
    Set out = New TMMap
    lines = Split(text, vbLf)
    For i = 0 To UBound(lines)
        p = InStr(lines(i), vbTab)
        If p > 0 Then out.Add Plain(Left$(lines(i), p - 1)), Plain(Mid$(lines(i), p + 1))
    Next i
    Set Unpacked = out
End Function
