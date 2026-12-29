Attribute VB_Name = "CB_Changes"
' Saves what was approved of a sheet that came back: all of it or none of it. CB_Compare says what
' each action means. Rows with an import's actions are saved the way an import saves them.
Option Explicit

Private Const OWN_ACTIONS As String = "|update|swap|take off|drop|use|add tag|note|keep|"
Private Const IMPORT_ACTIONS As String = "|new|new anyway|match|with|skip|category|"

Private mPicks As TMMap        ' amicus ID -> Picked as it stood, or whom the list would have used
Private mOff As TMMap          ' amici that were off the list before
Private mFile As String

Public Function Apply(ByVal store As Object, ByVal reviewed As TMMap, ByVal caseId As Long, ByVal sourceFile As String) As String
    Dim rows As Collection, imports As TMMap, given As Collection, notes As Collection, i As Long, row As TMMap, problem As String, failure As String, atRow As String
    Dim taken As TMMap, updated As TMMap, added As TMMap, noted As TMMap, text As String, word As String, id As Long, summary As String
    Set rows = reviewed.Item("Rows")
    Set given = New Collection
    Set notes = New Collection
    For i = 1 To rows.Count
        If IsImport(rows.Item(i)) Then given.Add rows.Item(i)
    Next i
    Set imports = New TMMap
    imports.Add "Rows", given
    imports.Add "Categories", reviewed.Item("Categories")
    problem = Undecided(rows)
    If Len(problem) = 0 Then problem = CB_Apply.Unfinished(store, imports)
    If Len(problem) > 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Changes", problem
    If store.Find("Cases", caseId) Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Changes", "Choose the case first."

    Set taken = New TMMap
    Set updated = New TMMap
    Set added = New TMMap
    Set noted = New TMMap
    mFile = sourceFile
    RememberPicks store, caseId
    store.BackUp
    store.BeginChange
    On Error GoTo Failed
    For i = 1 To rows.Count
        Set row = rows.Item(i)
        If WordOf(row) = "take off" Then
            atRow = PlaceOf(row)
            id = AmicusOf(store, caseId, row)
            CB_Lists.PutListing store, caseId, id, CB_Schema.RowOf("OnList", "no")
            If Not taken.Exists(CStr(id)) Then AddCaseNote store, caseId, id, "Taken off in review, " & CB_Schema.Today()
            AddCaseNote store, caseId, id, row.GetText("Notes")
            taken.Add CStr(id), True
        End If
    Next i

    ' What was written on an added row is about this case, so it goes to the listing.
    For i = 1 To given.Count
        notes.Add given.Item(i).GetText("Notes")
        given.Item(i).Add "Notes", ""
    Next i
    atRow = ""
    If given.Count > 0 Then text = CB_Apply.SaveReviewed(store, imports, caseId, sourceFile, atRow)
    For i = 1 To given.Count
        Set row = given.Item(i)
        id = 0
        If row.Exists("SavedAmicus") Then id = row.Item("SavedAmicus")
        If id > 0 Then
            atRow = PlaceOf(row)
            If mPicks.Exists(CStr(id)) Then
                PickAlso store, caseId, id, row.Item("SavedPerson")
                updated.Add CStr(id), True
            Else
                If mOff.Exists(CStr(id)) Then PickOnly store, caseId, id, row.Item("SavedPerson")
                added.Add CStr(id), True
            End If
            AddCaseNote store, caseId, id, notes.Item(i)
        End If
    Next i

    For i = 1 To rows.Count
        Set row = rows.Item(i)
        word = WordOf(row)
        If InStr("|update|swap|drop|use|add tag|note|", "|" & word & "|") > 0 And Len(word) > 0 Then
            atRow = PlaceOf(row)
            id = AmicusOf(store, caseId, row)
            Select Case word
            Case "add tag"
                CB_Apply.AddTags store, id, CB_Apply.TagIdsFor(store, row.GetText("Category"))
            Case "drop"
                SetPicks store, caseId, id, Dropped(PicksOf(store, caseId, id), PersonOf(store, id, row, True))
            Case "use"
                PickAlso store, caseId, id, PersonOf(store, id, row, True)
            Case "swap"
                SwapContact store, caseId, id, row
                UpdateAmicus store, caseId, id, row
            Case "update"
                UpdateContact store, id, row
                UpdateAmicus store, caseId, id, row
            End Select
            AddCaseNote store, caseId, id, row.GetText("Notes")
            If word <> "note" Then
                updated.Add CStr(id), True
            ElseIf Len(row.GetText("Notes")) > 0 Then
                noted.Add CStr(id), True
            End If
        End If
    Next i
    atRow = ""
    For i = 1 To updated.Count
        If noted.Exists(updated.KeyAt(i)) Then noted.Remove updated.KeyAt(i)
    Next i
    summary = Sentence(taken.Count, updated.Count, added.Count, noted.Count)
    CB_Schema.LogChange store, "review", CB_Schema.ShowId("Cases", caseId), sourceFile, summary
    store.CommitChange
    Apply = summary
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    If Len(atRow) > 0 And IsNumeric(atRow) Then atRow = "Row " & atRow
    If Len(atRow) > 0 Then failure = atRow & ": " & failure
    Err.Raise CB_Schema.CB_ERROR, "CB_Changes", failure & " Nothing was saved."
End Function

' ---------------------------------------------------------------- checking the choices

Private Function WordOf(ByVal row As TMMap) As String
    WordOf = LCase$(Trim$(row.GetText("Action")))
End Function

Private Function IsImport(ByVal row As TMMap) As Boolean
    Dim s As String
    s = WordOf(row)
    If Left$(s, 6) = "match " Then s = "match"
    If Left$(s, 9) = "with row " Then s = "with"
    If Len(s) > 0 Then IsImport = InStr(IMPORT_ACTIONS, "|" & s & "|") > 0
End Function

' How to name a row to the person: a deleted one has no row on the sheet.
Private Function PlaceOf(ByVal row As TMMap) As String
    Dim s As String
    s = row.GetText("SheetRow")
    If Len(s) = 0 Then s = row.GetText("Name")
    PlaceOf = s
End Function

' What still stops the changes, or "".
Private Function Undecided(ByVal rows As Collection) As String
    Dim i As Long, n As Long, list As String, row As TMMap, outcome As String, s As String
    For i = 1 To rows.Count
        Set row = rows.Item(i)
        s = WordOf(row)
        If Not IsImport(row) Then
            If Len(s) = 0 Or InStr(OWN_ACTIONS, "|" & s & "|") = 0 Then
                n = n + 1
                If n > 1 And n <= 15 Then list = list & ", "
                If n <= 15 Then list = list & PlaceOf(row)
            ElseIf Len(row.GetText("Outcome")) > 0 Then
                outcome = CB_Lists.ProperOutcome(row.GetText("Outcome"))
                row.Add "Outcome", outcome
                If CB_Merge.OutcomeRank(outcome) = 0 And s <> "keep" Then
                    Undecided = "Row " & PlaceOf(row) & ": the outcome """ & outcome & """ must be " & CB_Merge.OutcomeNames() & ". Nothing was saved."
                    Exit Function
                End If
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    If n > 15 Then list = list & " and more"
    Undecided = n & IIf(n = 1, " row still needs", " rows still need") & " a choice: " & list & ". Nothing was saved."
End Function

' The amicus of a row, as it is now if it was merged since the sheet was compared.
Private Function AmicusOf(ByVal store As Object, ByVal caseId As Long, ByVal row As TMMap) As Long
    Dim id As Long
    id = CB_Schema.ReadId("Amici", row.GetText("AmicusID"))
    If id > 0 Then
        If store.Find("Amici", id) Is Nothing Then id = 0
    End If
    If id = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Changes", "the Amicus ID isn't one in the book."
    id = CB_Merge.Survivor(store, id)
    If CB_Apply.FindListing(store, caseId, id, "Listed by us") Is Nothing Then
        Err.Raise CB_Schema.CB_ERROR, "CB_Changes", store.Find("Amici", id).GetText("AmicusName") & " isn't on this case."
    End If
    AmicusOf = id
End Function

' The contact of a row, 0 when it names none and doesn't have to.
Private Function PersonOf(ByVal store As Object, ByVal amicusId As Long, ByVal row As TMMap, ByVal needed As Boolean) As Long
    Dim id As Long, p As TMMap, fits As Boolean
    If Len(row.GetText("PersonID")) = 0 And Not needed Then Exit Function
    id = CB_Schema.ReadId("People", row.GetText("PersonID"))
    If id > 0 Then
        id = CB_People.Survivor(store, id)
        Set p = store.Find("People", id)
        If Not p Is Nothing Then fits = (p.Item("AmicusID") = amicusId)
    End If
    If Not fits Then Err.Raise CB_Schema.CB_ERROR, "CB_Changes", "the Person ID isn't a contact of " & store.Find("Amici", amicusId).GetText("AmicusName") & "."
    PersonOf = id
End Function

' ---------------------------------------------------------------- whom to write to

' Contacts that were chosen are kept as chosen, even one the list can't write to just now.
Private Sub RememberPicks(ByVal store As Object, ByVal caseId As Long)
    Dim list As Collection, i As Long, all As Collection, l As TMMap
    Set mPicks = New TMMap
    Set mOff = New TMMap
    Set list = CB_Lists.SavedList(store, caseId)
    For i = 1 To list.Count
        mPicks.Add list.Item(i).Item("Amicus").GetText("AmicusID"), CB_Lists.PickedText(list.Item(i).Item("People"))
    Next i
    Set all = store.RowsWith("Listings", "CaseID", caseId)
    For i = 1 To all.Count
        Set l = all.Item(i)
        If l.GetText("Role") = "Listed by us" Then
            If CB_Lists.IsOff(l) Then
                mOff.Add l.GetText("AmicusID"), True
            ElseIf Len(l.GetText("Picked")) > 0 And mPicks.Exists(l.GetText("AmicusID")) Then
                mPicks.Add l.GetText("AmicusID"), l.GetText("Picked")
            End If
        End If
    Next i
End Sub

Private Function PicksOf(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long) As String
    Dim s As String
    s = CB_Apply.FindListing(store, caseId, amicusId, "Listed by us").GetText("Picked")
    If Len(s) = 0 Then s = mPicks.GetText(CStr(amicusId))
    If s = CB_Lists.NOBODY Then s = ""
    PicksOf = s
End Function

Private Sub SetPicks(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal ids As String)
    If Len(ids) = 0 Then ids = CB_Lists.NOBODY
    CB_Lists.PutListing store, caseId, amicusId, CB_Schema.RowOf("Picked", ids)
End Sub

Private Sub PickAlso(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal personId As Long)
    If personId > 0 Then SetPicks store, caseId, amicusId, CB_Apply.WithId(PicksOf(store, caseId, amicusId), personId)
End Sub

' The first contact added to an amicus that comes back on the list replaces the ones it had then.
Private Sub PickOnly(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal personId As Long)
    If personId = 0 Then Exit Sub
    If mOff.Item(CStr(amicusId)) Then
        mOff.Add CStr(amicusId), False
        SetPicks store, caseId, amicusId, CStr(personId)
    Else
        PickAlso store, caseId, amicusId, personId
    End If
End Sub

Private Function Dropped(ByVal ids As String, ByVal personId As Long) As String
    Dim list As Collection, i As Long, out As String
    Set list = CB_Import.Parts(ids)
    For i = 1 To list.Count
        If list.Item(i) <> CStr(personId) Then out = CB_Apply.WithId(out, CLng(list.Item(i)))
    Next i
    Dropped = out
End Function

' Puts the person on the row in the place of the one it went out with, who stays in the book as is.
Private Sub SwapContact(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal row As TMMap)
    Dim oldId As Long, newId As Long, ids As String
    If Len(row.GetText("Contact") & row.GetText("Email")) = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Changes", "Swap needs a contact or an email."
    oldId = PersonOf(store, amicusId, row, False)
    newId = CB_Apply.SaveNewContact(store, amicusId, oldId, row)
    ids = PicksOf(store, caseId, amicusId)
    If oldId > 0 And InStr(";" & ids & ";", ";" & oldId & ";") > 0 Then
        SetPicks store, caseId, amicusId, CB_Merge.SwapId(ids, oldId, newId)
    Else
        SetPicks store, caseId, amicusId, CB_Apply.WithId(ids, newId)
    End If
End Sub

' ---------------------------------------------------------------- corrections

' The row's own cells are what is saved; an empty one leaves the book as it is.
Private Sub UpdateContact(ByVal store As Object, ByVal amicusId As Long, ByVal row As TMMap)
    Dim id As Long, p As TMMap, changes As TMMap, before As String, after As String
    id = PersonOf(store, amicusId, row, False)
    If id = 0 Then Exit Sub
    Set p = store.Find("People", id)
    Set changes = New TMMap
    If Len(row.GetText("Contact")) > 0 And row.GetText("Contact") <> CB_Text.FullName(p) Then CB_Apply.CopyName row.GetText("Contact"), changes
    If Len(row.GetText("Email")) > 0 And LCase$(row.GetText("Email")) <> LCase$(p.GetText("Email")) Then
        CB_Apply.ChangeEmail p, LCase$(Trim$(row.GetText("Email"))), changes
        If p.GetText("Status") = "Bounced" Then changes.Add "Status", "Current"
    End If
    If Len(row.GetText("Role")) > 0 And row.GetText("Role") <> p.GetText("Title") Then changes.Add "Title", row.GetText("Role")
    If Len(row.GetText("Phone")) > 0 And row.GetText("Phone") <> p.GetText("Phone") Then changes.Add "Phone", row.GetText("Phone")
    If changes.Count = 0 Then Exit Sub
    before = Trim$(CB_Text.FullName(p) & " " & p.GetText("Email"))
    changes.Add "Updated", CB_Schema.Today()
    store.Update "People", id, changes
    Set p = store.Find("People", id)
    after = Trim$(CB_Text.FullName(p) & " " & p.GetText("Email"))
    If after <> before Then CB_Schema.LogChange store, "edit", CB_Schema.ShowId("People", id), before, after
End Sub

Private Sub UpdateAmicus(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal row As TMMap)
    Dim a As TMMap, changes As TMMap, l As TMMap, ids As Collection, i As Long, people As String
    Set a = store.Find("Amici", amicusId)
    Set changes = New TMMap
    ' Another row of the same amicus still has the old name in it, so only a name that differs from
    ' the one it was matched by is a correction.
    If Len(row.GetText("Name")) > 0 And row.GetText("Name") <> row.GetText("Matched") And row.GetText("Name") <> a.GetText("AmicusName") Then changes.Add "AmicusName", row.GetText("Name")
    If Len(row.GetText("Website")) > 0 And row.GetText("Website") <> a.GetText("Website") Then changes.Add "Website", row.GetText("Website")
    If changes.Count > 0 Then
        changes.Add "Updated", CB_Schema.Today()
        store.Update "Amici", amicusId, changes
        If changes.Exists("AmicusName") Then
            CB_Apply.AddAlias store, amicusId, a.GetText("AmicusName")
            CB_Schema.LogChange store, "edit", CB_Schema.ShowId("Amici", amicusId), a.GetText("AmicusName"), row.GetText("Name")
        End If
    End If
    Set changes = New TMMap
    If Len(row.GetText("Category")) > 0 Then changes.Add "Category", row.GetText("Category")
    If Len(row.GetText("Outcome")) > 0 Then
        changes.Add "Outcome", row.GetText("Outcome")
        If CB_Merge.OutcomeRank(row.GetText("Outcome")) > 1 Then
            ' From here on the case was taken up with the contacts it has.
            people = CB_Apply.FindListing(store, caseId, amicusId, "Listed by us").GetText("PersonIDs")
            Set ids = CB_Import.Parts(PicksOf(store, caseId, amicusId))
            For i = 1 To ids.Count
                people = CB_Apply.WithId(people, CLng(ids.Item(i)))
            Next i
            changes.Add "PersonIDs", people
        End If
    End If
    If changes.Count > 0 Then CB_Lists.PutListing store, caseId, amicusId, changes
    CB_Apply.SavePastCases store, amicusId, row, mFile
End Sub

' A note on the case's listing, with the file it came from.
Private Sub AddCaseNote(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal note As String)
    Dim l As TMMap
    If Len(Trim$(note)) = 0 Then Exit Sub
    Set l = CB_Apply.FindListing(store, caseId, amicusId, "Listed by us")
    If InStr(l.GetText("Notes"), note) > 0 And Left$(note, 12) <> "Taken off in" Then Exit Sub
    CB_Apply.AddNote store, "Listings", l.Item("ListingID"), note & " (" & mFile & ")"
End Sub

Private Function Sentence(ByVal taken As Long, ByVal updated As Long, ByVal added As Long, ByVal noted As Long) As String
    Dim s As String
    If taken > 0 Then s = "took " & taken & " off the list"
    s = Joined(s, updated, "updated")
    s = Joined(s, added, "added")
    s = Joined(s, noted, "wrote notes on")
    If Len(s) = 0 Then s = "nothing was changed"
    Sentence = UCase$(Left$(s, 1)) & Mid$(s, 2) & "."
End Function

Private Function Joined(ByVal s As String, ByVal n As Long, ByVal word As String) As String
    Joined = s
    If n = 0 Then Exit Function
    If Len(s) > 0 Then
        Joined = s & ", " & word & " " & n
    Else
        Joined = word & " " & n
    End If
End Function
