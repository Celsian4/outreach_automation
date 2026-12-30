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
    Dim s As String, iso As String
    s = Trim$(text)
    If CB_Cases.IsYear(s) Then
        Tidied = s & "-01-01"
    ElseIf CB_Schema.IsIsoDate(s) Then
        ' 2024-02-31 would come out as 2024-03-02.
        iso = CB_Schema.IsoDate(DateSerial(CLng(Left$(s, 4)), CLng(Mid$(s, 6, 2)), CLng(Right$(s, 2))))
        If iso = s Then Tidied = s
    ElseIf HasYear(s) Then
        ' Without a year, 3/15 would quietly be this year's.
        If IsDate(s) Then Tidied = CB_Schema.IsoDate(CDate(s))
    End If
End Function

Private Function HasYear(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s) - 3
        If CB_Cases.IsYear(Mid$(s, i, 4)) Then HasYear = True
    Next i
End Function

Private Function Earlier(ByVal a As String, ByVal b As String) As String
    Earlier = a
    If b < a Then Earlier = b
End Function

' When a case's date (its brief was due) says its contacts were last good: "" without one, and never
' later than the date the sheet was given.
Public Function GoodOn(ByVal briefDue As String, ByVal added As String) As String
    If Len(briefDue) > 0 And Len(added) > 0 Then
        GoodOn = Earlier(briefDue, added)
    Else
        GoodOn = briefDue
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
' days it was imported), Dates (those its entries can have by now), Amici and People (the rows of what
' it added). An import logs the IDs it adds. Earlier versions didn't: there an entry counts for the
' sheet that put it on a case. What was typed in by hand, or had its own date changed since, counts
' for none.
Public Function Imports(ByVal store As Object) As Collection
    Dim out As Collection, byKey As TMMap, owner As TMMap, all As Collection, i As Long, r As TMMap, one As TMMap, key As String, action As String, dates As TMMap
    Set out = New Collection
    Set byKey = New TMMap
    Set owner = New TMMap                    ' "A10001" -> its import's key, "" = none
    Set all = store.Rows("ChangeLog")
    For i = 1 To all.Count
        Set r = all.Item(i)
        action = r.GetText("ActionName")
        If action = "add" Then
            owner.Add r.GetText("RecordIDs"), ""
        ElseIf action = "import" Or action = "imported" Or action = "date added" Then
            key = KeyOf(CB_Schema.ReadId("Cases", r.GetText("RecordIDs")), r.GetText("BeforeText"))
            If Not byKey.Exists(key) Then
                Set one = CB_Schema.RowOf("CaseID", CB_Schema.ReadId("Cases", r.GetText("RecordIDs")), "File", r.GetText("BeforeText"), "On", "")
                one.Add "Dates", New TMMap
                one.Add "Amici", New Collection
                one.Add "People", New Collection
                byKey.Add key, one
                out.Add one
            End If
            Set one = byKey.Item(key)
            Set dates = one.Item("Dates")
            If action = "import" Then
                If Not dates.Exists(r.GetText("ChangedAt")) Then one.Add "On", one.GetText("On") & IIf(Len(one.GetText("On")) > 0, "; ", "") & r.GetText("ChangedAt")
                dates.Add r.GetText("ChangedAt"), True
            ElseIf action = "imported" Then
                Own owner, r.GetText("AfterText"), key
            Else
                dates.Add r.GetText("AfterText"), True
            End If
        End If
    Next i
    Collect store, out, byKey, owner
    Set Imports = out
End Function

Private Sub Own(ByVal owner As TMMap, ByVal ids As String, ByVal key As String)
    Dim list As Variant, i As Long
    list = Split(ids, " ")
    For i = 0 To UBound(list)
        owner.Add CStr(list(i)), key
    Next i
End Sub

Private Sub Collect(ByVal store As Object, ByVal found As Collection, ByVal byKey As TMMap, ByVal owner As TMMap)
    Dim ofAmicus As TMMap, ofPerson As TMMap, all As Collection, i As Long, j As Long, l As TMMap, ids As Collection, key As String, r As TMMap
    Set ofAmicus = New TMMap                 ' amicus ID -> keys of the sheets that listed it
    Set ofPerson = New TMMap
    Set all = store.Rows("Listings")
    For i = 1 To all.Count
        Set l = all.Item(i)
        key = KeyOf(l.Item("CaseID"), l.GetText("SourceFile"))
        ofAmicus.Add l.GetText("AmicusID"), ofAmicus.GetText(l.GetText("AmicusID")) & key & vbLf
        Set ids = CB_Import.Parts(l.GetText("PersonIDs"))
        For j = 1 To ids.Count
            ofPerson.Add ids.Item(j), ofPerson.GetText(ids.Item(j)) & key & vbLf
        Next j
    Next i
    Set all = store.Rows("Amici")
    For i = 1 To all.Count
        Set r = all.Item(i)
        CountIn found, byKey, owner, ofAmicus.GetText(r.GetText("AmicusID")), "Amici", r
    Next i
    Set all = store.Rows("People")
    For i = 1 To all.Count
        Set r = all.Item(i)
        ' An address found in the notes is on no case itself: it came with its amicus.
        key = ofPerson.GetText(r.GetText("PersonID"))
        If Len(key) = 0 Then key = ofAmicus.GetText(r.GetText("AmicusID"))
        CountIn found, byKey, owner, key, "People", r
    Next i
End Sub

Private Sub CountIn(ByVal found As Collection, ByVal byKey As TMMap, ByVal owner As TMMap, ByVal keys As String, ByVal table As String, ByVal r As TMMap)
    Dim shown As String, one As TMMap, list As Collection
    If r.GetText("Status") = "Merged" Then Exit Sub
    shown = CB_Schema.ShowId(table, r.Item(CB_Schema.IdColumn(table)))
    Set one = Nothing
    If Not owner.Exists(shown) Then
        Set one = LikelyImport(found, byKey, keys, r.GetText("Added"))
    ElseIf byKey.Exists(owner.GetText(shown)) Then
        If byKey.Item(owner.GetText(shown)).Item("Dates").Exists(r.GetText("Added")) Then Set one = byKey.Item(owner.GetText(shown))
    End If
    If one Is Nothing Then Exit Sub
    Set list = one.Item(table)
    list.Add r
End Sub

' The first sheet that listed the entry and was imported on the day it was added. A contact that a
' second sheet added to an amicus stands under the first one: then any import for the case that day.
Private Function LikelyImport(ByVal found As Collection, ByVal byKey As TMMap, ByVal keys As String, ByVal added As String) As TMMap
    Dim list As Variant, i As Long, j As Long, one As TMMap
    Set LikelyImport = Nothing
    If Len(keys) = 0 Then Exit Function
    list = Split(keys, vbLf)
    For i = 0 To UBound(list) - 1
        If byKey.Exists(list(i)) Then
            If byKey.Item(list(i)).Item("Dates").Exists(added) Then
                Set LikelyImport = byKey.Item(list(i))
                Exit Function
            End If
        End If
    Next i
    For i = 0 To UBound(list) - 1
        For j = 1 To found.Count
            Set one = found.Item(j)
            If one.GetText("CaseID") = Left$(list(i), InStr(list(i), "|") - 1) And one.Item("Dates").Exists(added) Then
                Set LikelyImport = one
                Exit Function
            End If
        Next j
    Next i
End Function

' The dates the import's entries have now, "; " apart: one, unless the sheet was imported twice.
Private Function DatesNow(ByVal one As TMMap) As String
    Dim names As Variant, i As Long, j As Long, list As Collection, seen As TMMap, d As String
    Set seen = New TMMap
    names = Array("Amici", "People")
    For i = 0 To 1
        Set list = one.Item(names(i))
        For j = 1 To list.Count
            d = list.Item(j).GetText("Added")
            If Not seen.Exists(d) Then DatesNow = DatesNow & IIf(seen.Count > 0, "; ", "") & d
            seen.Add d, True
        Next j
    Next i
End Function

' ---------------------------------------------------------------- the Import dates sheet

Public Function ImportsGrid(ByVal store As Object) As CBGrid
    Dim g As CBGrid, all As Collection, i As Long, one As TMMap
    Set g = New CBGrid
    g.Init 8
    g.AddRow Array("CaseID", "Case", "Sheet", "Imported on", "Amici added", "People added", "Date added", "New date")
    Set all = Imports(store)
    For i = 1 To all.Count
        Set one = all.Item(i)
        If one.Item("Amici").Count + one.Item("People").Count > 0 And Not store.Find("Cases", one.Item("CaseID")) Is Nothing Then
            g.AddRow Array(CB_Schema.ShowId("Cases", one.Item("CaseID")), CB_Cases.ShowCase(store.Find("Cases", one.Item("CaseID"))), one.GetText("File"), one.GetText("On"), _
                           CStr(one.Item("Amici").Count), CStr(one.Item("People").Count), DatesNow(one), "")
        End If
    Next i
    Set ImportsGrid = g
End Function

' Saves what was typed under New date. Call inside BeginChange.
Public Function SaveImports(ByVal store As Object, ByVal g As CBGrid) As String
    Dim all As Collection, i As Long, r As Long, one As TMMap, text As String, entries As Long, sheets As Long, key As String, known As Boolean
    If g.ColumnOf("CaseID") = 0 Or g.ColumnOf("Sheet") = 0 Or g.ColumnOf("New date") = 0 Then Fail "The " & SHEET_NAME & " sheet has lost its CaseID, Sheet or New date column."
    Set all = Imports(store)
    For r = 2 To g.RowCount()
        text = Trim$(g.Under(r, "New date"))
        If Len(text) > 0 Then
            If Len(Wrong(text)) > 0 Then Fail SHEET_NAME & " sheet, row " & r & ": " & Wrong(text)
            key = KeyOf(CB_Schema.ReadId("Cases", g.Under(r, "CaseID")), g.Under(r, "Sheet"))
            known = False
            For i = 1 To all.Count
                Set one = all.Item(i)
                If KeyOf(one.Item("CaseID"), one.GetText("File")) = key Then
                    known = True
                    If ReadDate(text) <> DatesNow(one) Then
                        entries = entries + SetDate(store, one, ReadDate(text))
                        sheets = sheets + 1
                    End If
                End If
            Next i
            If Not known Then Fail SHEET_NAME & " sheet, row " & r & ": no import of that sheet for that case is in the book. Change only the New date column."
        End If
    Next r
    SaveImports = SHEET_NAME & ": " & sheets & " changed"
    If sheets > 0 Then SaveImports = SaveImports & ", for " & entries & IIf(entries = 1, " amicus or person", " amici and people")
End Function

Private Function SetDate(ByVal store As Object, ByVal one As TMMap, ByVal iso As String) As Long
    Dim names As Variant, i As Long, j As Long, list As Collection, r As TMMap, changes As TMMap, due As String, good As String
    due = store.Find("Cases", one.Item("CaseID")).GetText("BriefDue")
    names = Array("Amici", "People")
    For i = 0 To 1
        Set list = one.Item(names(i))
        For j = 1 To list.Count
            Set r = list.Item(j)
            If r.GetText("Added") <> iso Then
                Set changes = CB_Schema.RowOf("Added", iso)
                ' A person the import called good as of the brief's date can't be so after the sheet's.
                good = r.GetText("LastConfirmed")
                If names(i) = "People" And Len(good) > 0 Then
                    If good = due Or good = GoodOn(due, r.GetText("Added")) Then changes.Add "LastConfirmed", GoodOn(due, iso)
                End If
                store.Update names(i), r.Item(CB_Schema.IdColumn(names(i))), changes
                SetDate = SetDate + 1
            End If
        Next j
    Next i
    LogDate store, one.Item("CaseID"), one.GetText("File"), iso
End Function

' Imports goes by this row, so that the date can be changed again.
Public Sub LogDate(ByVal store As Object, ByVal caseId As Long, ByVal fileName As String, ByVal iso As String)
    CB_Schema.LogChange store, "date added", CB_Schema.ShowId("Cases", caseId), fileName, iso
End Sub

' The IDs an import added, "A10001 P10001", so that its sheet's date can be changed later.
Public Sub LogAdded(ByVal store As Object, ByVal caseId As Long, ByVal fileName As String, ByVal ids As String)
    If Len(ids) > 0 Then CB_Schema.LogChange store, "imported", CB_Schema.ShowId("Cases", caseId), fileName, Trim$(ids)
End Sub
