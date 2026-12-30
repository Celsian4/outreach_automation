Attribute VB_Name = "CB_Dates"
' Date added: when the book got an amicus or a person, or the older date the person gave for the sheet
' they came from. An import asks for it, the Import dates sheet changes it for a past import, and Find
' or edit for one entry. A contact nobody confirmed since is as old as this date.
Option Explicit

Public Const SHEET_NAME As String = "Import dates"

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Dates", text
End Sub

' ---------------------------------------------------------------- reading a date

' What is wrong with a Date added, or "".
Public Function Wrong(ByVal text As String) As String
    Dim iso As String
    iso = Tidied(text)
    If Len(iso) = 0 Then
        Wrong = "Date added must be a date such as 2024-03-15, or a year, not """ & Trim$(text) & """."
    ElseIf iso > CB_Schema.Today() Then
        Wrong = "Date added can't be later than today, and " & Trim$(text) & " is."
    ElseIf iso < "1990-01-01" Then
        Wrong = "Date added can't be before 1990, and " & Trim$(text) & " is."
    End If
End Function

' The date as the book keeps it: 2024 is 2024-01-01.
Public Function ReadDate(ByVal text As String) As String
    If Len(Wrong(text)) > 0 Then Fail Wrong(text)
    ReadDate = Tidied(text)
End Function

Private Function Tidied(ByVal text As String) As String
    Dim s As String
    s = Trim$(text)
    If CB_Cases.IsYear(s) Then
        Tidied = s & "-01-01"
    ElseIf CB_Schema.IsIsoDate(s) Then
        Tidied = s
    ElseIf Len(s) > 4 And IsDate(s) Then
        Tidied = CB_Schema.IsoDate(CDate(s))
    End If
End Function

' ---------------------------------------------------------------- outdated contacts

' "" while the person's details are fresh, else since when they are not: limit is the setting
' stale_contact_days.
Public Function Outdated(ByVal p As TMMap, ByVal limit As Long) As String
    If Len(p.GetText("LastConfirmed")) > 0 Then
        If CB_Schema.DaysSince(p.GetText("LastConfirmed")) > limit Then Outdated = "last confirmed " & p.GetText("LastConfirmed")
    ElseIf CB_Schema.DaysSince(p.GetText("Added")) > limit Then
        Outdated = "added " & p.GetText("Added") & " and not confirmed since"
    End If
End Function

' ---------------------------------------------------------------- past imports

Private Function KeyOf(ByVal caseId As Long, ByVal fileName As String) As String
    KeyOf = caseId & "|" & LCase$(fileName)
End Function

' One row for each case and sheet that was imported, in the order they came: CaseID, File, On (the
' days it was imported), Dates (those its entries can have by now), Amici and People (IDs of what it
' added). An entry counts for the first sheet that put it on a case, unless it was typed in by hand or
' its date was changed on its own since.
Public Function Imports(ByVal store As Object) As Collection
    Dim out As Collection, byKey As TMMap, byHand As TMMap, all As Collection, i As Long, r As TMMap, one As TMMap, key As String, caseId As Long, dates As TMMap
    Set out = New Collection
    Set byKey = New TMMap
    Set byHand = New TMMap
    Set all = store.Rows("ChangeLog")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If r.GetText("ActionName") = "add" Then
            byHand.Add r.GetText("RecordIDs"), True
        ElseIf r.GetText("ActionName") = "import" Or r.GetText("ActionName") = "date added" Then
            caseId = CB_Schema.ReadId("Cases", r.GetText("RecordIDs"))
            key = KeyOf(caseId, r.GetText("BeforeText"))
            If Not byKey.Exists(key) Then
                Set one = CB_Schema.RowOf("CaseID", caseId, "File", r.GetText("BeforeText"), "On", "")
                one.Add "Dates", New TMMap
                one.Add "Amici", New Collection
                one.Add "People", New Collection
                byKey.Add key, one
                out.Add one
            End If
            Set one = byKey.Item(key)
            If r.GetText("ActionName") = "import" Then
                If InStr("; " & one.GetText("On") & ";", "; " & r.GetText("ChangedAt") & ";") = 0 Then one.Add "On", one.GetText("On") & IIf(Len(one.GetText("On")) > 0, "; ", "") & r.GetText("ChangedAt")
                Set dates = one.Item("Dates")
                dates.Add r.GetText("ChangedAt"), True
            Else
                Set dates = one.Item("Dates")
                dates.Add r.GetText("AfterText"), True
            End If
        End If
    Next i
    Collect store, byKey, byHand
    Set Imports = out
End Function

Private Sub Collect(ByVal store As Object, ByVal byKey As TMMap, ByVal byHand As TMMap)
    Dim ofAmicus As TMMap, ofPerson As TMMap, all As Collection, i As Long, j As Long, l As TMMap, ids As Collection, key As String, r As TMMap
    Set ofAmicus = New TMMap
    Set ofPerson = New TMMap
    Set all = store.Rows("Listings")
    For i = 1 To all.Count
        Set l = all.Item(i)
        key = KeyOf(l.Item("CaseID"), l.GetText("SourceFile"))
        If Not ofAmicus.Exists(l.GetText("AmicusID")) Then ofAmicus.Add l.GetText("AmicusID"), key
        Set ids = CB_Import.Parts(l.GetText("PersonIDs"))
        For j = 1 To ids.Count
            If Not ofPerson.Exists(ids.Item(j)) Then ofPerson.Add ids.Item(j), key
        Next j
    Next i
    Set all = store.Rows("Amici")
    For i = 1 To all.Count
        Set r = all.Item(i)
        CountIn byKey, byHand, ofAmicus.GetText(r.GetText("AmicusID")), "Amici", r
    Next i
    Set all = store.Rows("People")
    For i = 1 To all.Count
        Set r = all.Item(i)
        ' An address found in the notes is on no case itself: it came with its amicus.
        key = ofPerson.GetText(r.GetText("PersonID"))
        If Len(key) = 0 Then key = ofAmicus.GetText(r.GetText("AmicusID"))
        CountIn byKey, byHand, key, "People", r
    Next i
End Sub

Private Sub CountIn(ByVal byKey As TMMap, ByVal byHand As TMMap, ByVal key As String, ByVal table As String, ByVal r As TMMap)
    Dim id As Long, list As Collection, dates As TMMap
    If r.GetText("Status") = "Merged" Or Not byKey.Exists(key) Then Exit Sub
    id = r.Item(CB_Schema.IdColumn(table))
    Set dates = byKey.Item(key).Item("Dates")
    If byHand.Exists(CB_Schema.ShowId(table, id)) Or Not dates.Exists(r.GetText("Added")) Then Exit Sub
    Set list = byKey.Item(key).Item(table)
    list.Add id
End Sub

' The dates the import's entries have now, "; " apart: one, unless the sheet was imported twice.
Private Function DatesNow(ByVal store As Object, ByVal one As TMMap) As String
    Dim names As Variant, i As Long, j As Long, ids As Collection, d As String
    names = Array("Amici", "People")
    For i = 0 To 1
        Set ids = one.Item(names(i))
        For j = 1 To ids.Count
            d = store.Find(names(i), ids.Item(j)).GetText("Added")
            If InStr("; " & DatesNow & ";", "; " & d & ";") = 0 Then DatesNow = DatesNow & IIf(Len(DatesNow) > 0, "; ", "") & d
        Next j
    Next i
End Function

' ---------------------------------------------------------------- the Import dates sheet

Public Function ImportsGrid(ByVal store As Object) As CBGrid
    Dim g As CBGrid, all As Collection, i As Long, one As TMMap
    Set g = New CBGrid
    g.Init 7
    g.AddRow Array("CaseID", "Case", "Sheet", "Imported on", "Amici added", "People added", "Date added")
    Set all = Imports(store)
    For i = 1 To all.Count
        Set one = all.Item(i)
        If one.Item("Amici").Count + one.Item("People").Count > 0 And Not store.Find("Cases", one.Item("CaseID")) Is Nothing Then
            g.AddRow Array(CB_Schema.ShowId("Cases", one.Item("CaseID")), CB_Cases.ShowCase(store.Find("Cases", one.Item("CaseID"))), one.GetText("File"), one.GetText("On"), _
                           CStr(one.Item("Amici").Count), CStr(one.Item("People").Count), DatesNow(store, one))
        End If
    Next i
    Set ImportsGrid = g
End Function

' Saves the dates that were changed on the sheet. Call inside BeginChange.
Public Function SaveImports(ByVal store As Object, ByVal g As CBGrid) As String
    Dim all As Collection, i As Long, r As Long, one As TMMap, text As String, entries As Long, sheets As Long, key As String, present As String
    If g.ColumnOf("CaseID") = 0 Or g.ColumnOf("Sheet") = 0 Or g.ColumnOf("Date added") = 0 Then Fail "The " & SHEET_NAME & " sheet has lost its CaseID, Sheet or Date added column."
    Set all = Imports(store)
    For r = 2 To g.RowCount()
        text = g.Under(r, "Date added")
        key = KeyOf(CB_Schema.ReadId("Cases", g.Under(r, "CaseID")), g.Under(r, "Sheet"))
        For i = 1 To all.Count
            Set one = all.Item(i)
            If KeyOf(one.Item("CaseID"), one.GetText("File")) = key Then
                present = DatesNow(store, one)
                If Len(text) > 0 And text <> present Then
                    If Len(Wrong(text)) > 0 Then Fail SHEET_NAME & " sheet, row " & r & ": " & Wrong(text)
                    If ReadDate(text) <> present Then
                        entries = entries + SetDate(store, one, ReadDate(text))
                        sheets = sheets + 1
                    End If
                End If
            End If
        Next i
    Next r
    SaveImports = SHEET_NAME & ": " & sheets & " changed"
    If sheets > 0 Then SaveImports = SaveImports & ", for " & entries & IIf(entries = 1, " amicus or person", " amici and people")
End Function

Private Function SetDate(ByVal store As Object, ByVal one As TMMap, ByVal iso As String) As Long
    Dim names As Variant, i As Long, j As Long, ids As Collection
    names = Array("Amici", "People")
    For i = 0 To 1
        Set ids = one.Item(names(i))
        For j = 1 To ids.Count
            store.Update names(i), ids.Item(j), CB_Schema.RowOf("Added", iso)
            SetDate = SetDate + 1
        Next j
    Next i
    LogDate store, one.Item("CaseID"), one.GetText("File"), iso
End Function

' Imports goes by this row, so that the date can be changed again.
Public Sub LogDate(ByVal store As Object, ByVal caseId As Long, ByVal fileName As String, ByVal iso As String)
    CB_Schema.LogChange store, "date added", CB_Schema.ShowId("Cases", caseId), fileName, iso
End Sub
