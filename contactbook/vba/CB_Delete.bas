Attribute VB_Name = "CB_Delete"
' Takes an amicus or a person out of the book for good, with everything that is theirs. Entries that
' were merged into them go too, because they would lead nowhere. An ID isn't used again.
Option Explicit

Private Const NAMES_SHOWN As Long = 2

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Delete", text
End Sub

' ---------------------------------------------------------------- what goes

' The IDs in ids, and those merged into them, however many steps back.
Private Sub AddMerged(ByVal all As Collection, ByVal idColumn As String, ByVal ids As TMMap)
    Dim i As Long, before As Long, r As TMMap
    Do
        before = ids.Count
        For i = 1 To all.Count
            Set r = all.Item(i)
            If r.Item("MergedInto") > 0 Then
                If ids.Exists(r.GetText("MergedInto")) Then ids.Add r.GetText(idColumn), True
            End If
        Next i
    Loop While ids.Count > before
End Sub

' What deleting an amicus takes away: Amici and People (IDs), Living (names of the people who weren't
' merged into others), Merged (the amici that were merged into it) Cases (their names)
' and Elsewhere (the cases in which another amicus's record names one of the people).
Private Function PartsOf(ByVal store As Object, ByVal amicusId As Long) As TMMap
    Dim out As TMMap, amici As TMMap, people As TMMap, all As Collection, i As Long, r As TMMap, living As Collection, merged As Collection, cases As Collection, seen As TMMap
    Set amici = New TMMap
    Set people = New TMMap
    Set living = New Collection
    Set merged = New Collection
    Set cases = New Collection
    Set seen = New TMMap
    amici.Add CStr(amicusId), True
    Set all = store.Rows("Amici")
    AddMerged all, "AmicusID", amici
    For i = 1 To all.Count
        Set r = all.Item(i)
        If amici.Exists(r.GetText("AmicusID")) And r.Item("AmicusID") <> amicusId Then merged.Add AmicusText(r)
    Next i
    Set all = store.Rows("People")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If amici.Exists(r.GetText("AmicusID")) Then
            people.Add r.GetText("PersonID"), True
            If r.GetText("Status") <> "Merged" Then living.Add PersonName(r)
        End If
    Next i
    AddMerged all, "PersonID", people
    Set all = store.Rows("Listings")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If amici.Exists(r.GetText("AmicusID")) And Not seen.Exists(r.GetText("CaseID")) Then
            seen.Add r.GetText("CaseID"), True
            cases.Add CaseName(store, r.Item("CaseID"))
        End If
    Next i
    Set out = New TMMap
    out.Add "Amici", amici
    out.Add "People", people
    out.Add "Living", living
    out.Add "Merged", merged
    out.Add "Cases", cases
    out.Add "Elsewhere", CasesNaming(store, people, amici)
    Set PartsOf = out
End Function

' ---------------------------------------------------------------- wording

Private Function AmicusText(ByVal a As TMMap) As String
    AmicusText = CB_Schema.ShowId("Amici", a.Item("AmicusID")) & " " & Short(a.GetText("AmicusName"))
End Function

Private Function PersonName(ByVal p As TMMap) As String
    PersonName = CB_Text.FullName(p)
    If Len(PersonName) = 0 Then PersonName = "no name"
End Function

Private Function PersonText(ByVal p As TMMap) As String
    PersonText = CB_Schema.ShowId("People", p.Item("PersonID")) & " " & Short(CB_Text.FullName(p))
    If Len(CB_Text.FullName(p)) = 0 Then PersonText = PersonText & Short(p.GetText("Email"))
End Function

Private Function CaseName(ByVal store As Object, ByVal caseId As Long) As String
    CaseName = CB_Cases.ShowCase(store.Find("Cases", caseId))
End Function

' A message box holds about 1,000 characters.
Private Function Short(ByVal name As String) As String
    Short = name
    If Len(name) > 60 Then Short = Left$(name, 57) & "..."
End Function

Private Function FirstFew(ByVal names As Collection) As String
    Dim i As Long
    For i = 1 To names.Count
        If i <= NAMES_SHOWN Then FirstFew = FirstFew & IIf(i > 1, "; ", "") & Short(names.Item(i))
    Next i
    If names.Count > NAMES_SHOWN Then FirstFew = FirstFew & "; and " & (names.Count - NAMES_SHOWN) & " more"
End Function

Private Function Counted(ByVal n As Long, ByVal one As String, ByVal many As String) As String
    Counted = n & " " & IIf(n = 1, one, many)
End Function

Private Function Living(ByVal store As Object, ByVal table As String, ByVal id As Long) As TMMap
    Dim r As TMMap
    Set r = store.Find(table, id)
    If r Is Nothing Then Fail "The book has no " & IIf(table = "Amici", "amicus ", "person ") & CB_Schema.ShowId(table, id) & "."
    If r.GetText("Status") = "Merged" Then Fail CB_Schema.ShowId(table, id) & " was merged into " & CB_Schema.ShowId(table, r.Item("MergedInto")) & ". Delete that one."
    Set Living = r
End Function

' ---------------------------------------------------------------- an amicus

' What to ask before deleting the amicus.
Public Function AmicusQuestion(ByVal store As Object, ByVal amicusId As Long) As String
    Dim a As TMMap, parts As TMMap, s As String
    Set a = Living(store, "Amici", amicusId)
    Set parts = PartsOf(store, amicusId)
    s = "Delete " & AmicusText(a) & " from the book for good?"
    If parts.Item("Living").Count + parts.Item("Cases").Count + parts.Item("Merged").Count + parts.Item("Elsewhere").Count > 0 Then s = s & vbLf & vbLf & "This goes with it:"
    If parts.Item("Living").Count > 0 Then s = s & vbLf & "- " & Counted(parts.Item("Living").Count, "person: ", "people: ") & FirstFew(parts.Item("Living"))
    If parts.Item("Cases").Count > 0 Then s = s & vbLf & "- its record in " & Counted(parts.Item("Cases").Count, "case: ", "cases: ") & FirstFew(parts.Item("Cases"))
    If parts.Item("Merged").Count > 0 Then s = s & vbLf & "- merged into it earlier: " & FirstFew(parts.Item("Merged"))
    If parts.Item("Elsewhere").Count > 0 Then s = s & vbLf & "- its people's names in other amici's records, in " & Counted(parts.Item("Elsewhere").Count, "case: ", "cases: ") & FirstFew(parts.Item("Elsewhere"))
    s = s & vbLf & vbLf & "The book is backed up first."
    If a.GetText("Status") = "Do not contact" Then
        s = s & " It is marked Do not contact, and the book forgets that too: an import could add it again. To keep it off your lists, press No."
    Else
        s = s & " To keep its record but leave it off your lists, press No and set its Status to Do not contact."
    End If
    AmicusQuestion = s
End Function

' Deletes the amicus, its people, tags, other names and record in every case, and what was merged into
' it. All of it or nothing. Returns what was deleted.
Public Function DeleteAmicus(ByVal store As Object, ByVal amicusId As Long) As String
    Dim a As TMMap, parts As TMMap, failure As String, said As String
    Set a = Living(store, "Amici", amicusId)
    Set parts = PartsOf(store, amicusId)
    said = "Deleted " & AmicusText(a)
    If parts.Item("Living").Count > 0 Then said = said & ", " & Counted(parts.Item("Living").Count, "person", "people")
    If parts.Item("Cases").Count > 0 Then said = said & " and its record in " & Counted(parts.Item("Cases").Count, "case", "cases")
    store.BackUp
    store.BeginChange
    On Error GoTo Failed
    CB_Schema.LogChange store, "delete", IdList("Amici", parts.Item("Amici")), a.GetText("AmicusName") & "; " & a.GetText("Kind") & "; " & a.GetText("Status") & "; people: " & AllOf(parts.Item("Living")) & "; cases: " & AllOf(parts.Item("Cases")) & IIf(parts.Item("Elsewhere").Count > 0, "; named for other amici in: " & AllOf(parts.Item("Elsewhere")), ""), ""
    DropRules store, parts.Item("Amici")
    ' The rows that point to an amicus first: the database refuses to leave them without one.
    DropRows store, "SheetRows", "AmicusID", "RowID", parts.Item("Amici")
    DropRows store, "Listings", "AmicusID", "ListingID", parts.Item("Amici")
    DropRows store, "AmicusTags", "AmicusID", "LinkID", parts.Item("Amici")
    DropRows store, "Aliases", "AmicusID", "LinkID", parts.Item("Amici")
    DropRows store, "NotSame", "AmicusID1", "LinkID", parts.Item("Amici")
    DropRows store, "NotSame", "AmicusID2", "LinkID", parts.Item("Amici")
    ForgetPeople store, parts.Item("People"), New TMMap
    DropRows store, "People", "PersonID", "PersonID", parts.Item("People")
    DropRows store, "Amici", "AmicusID", "AmicusID", parts.Item("Amici")
    store.CommitChange
    DeleteAmicus = said & "."
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure & " Nothing was deleted."
End Function

Private Function IdList(ByVal table As String, ByVal ids As TMMap) As String
    Dim i As Long
    For i = 1 To ids.Count
        IdList = IdList & IIf(i > 1, " ", "") & CB_Schema.ShowId(table, CLng(ids.KeyAt(i)))
    Next i
End Function

Private Function AllOf(ByVal names As Collection) As String
    Dim i As Long
    For i = 1 To names.Count
        AllOf = AllOf & IIf(i > 1, ", ", "") & names.Item(i)
    Next i
End Function

Private Sub DropRows(ByVal store As Object, ByVal table As String, ByVal column As String, ByVal idColumn As String, ByVal ids As TMMap)
    Dim all As Collection, i As Long
    Set all = store.Rows(table)
    For i = 1 To all.Count
        If ids.Exists(all.Item(i).GetText(column)) Then store.Remove table, all.Item(i).Item(idColumn)
    Next i
End Sub

' A list rule that names a deleted amicus would stop its case's list from being built.
Private Sub DropRules(ByVal store As Object, ByVal amici As TMMap)
    Dim all As Collection, i As Long, j As Long, list As Collection, left0 As String, r As TMMap, found As Collection, id As Long, gone As Boolean
    Set all = store.Rows("ListRules")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If Right$(LCase$(Trim$(r.GetText("RuleKind"))), 7) = " amicus" Then
            Set list = CB_Import.Parts(r.GetText("RuleValue"))
            left0 = ""
            For j = 1 To list.Count
                id = CB_Schema.ReadId("Amici", list.Item(j))
                If id = 0 Then
                    Set found = store.RowsWith("Amici", "AmicusName", list.Item(j))
                    If found.Count = 1 Then id = found.Item(1).Item("AmicusID")
                End If
                gone = amici.Exists(CStr(id))
                If Not gone Then left0 = left0 & IIf(Len(left0) > 0, "; ", "") & list.Item(j)
            Next j
            If Len(left0) = 0 And list.Count > 0 Then
                store.Remove "ListRules", r.Item("RuleID")
            ElseIf left0 <> AllRule(list) Then
                store.Update "ListRules", r.Item("RuleID"), CB_Schema.RowOf("RuleValue", left0)
            End If
        End If
    Next i
End Sub

Private Function AllRule(ByVal list As Collection) As String
    Dim j As Long
    For j = 1 To list.Count
        AllRule = AllRule & IIf(j > 1, "; ", "") & list.Item(j)
    Next j
End Function

' ---------------------------------------------------------------- a person

' The IDs without the ones in gone.
Private Function Without(ByVal ids As String, ByVal gone As TMMap) As String
    Dim list As Collection, i As Long, out As String
    Set list = CB_Import.Parts(ids)
    For i = 1 To list.Count
        If Not gone.Exists(list.Item(i)) Then out = out & IIf(Len(out) > 0, ";", "") & list.Item(i)
    Next i
    Without = out
End Function

Private Function Names(ByVal ids As String, ByVal gone As TMMap) As Boolean
    Dim list As Collection, i As Long
    Set list = CB_Import.Parts(ids)
    For i = 1 To list.Count
        If gone.Exists(list.Item(i)) Then Names = True
    Next i
End Function

' Takes the people out of every case's record. A list on which they were all that was picked then has
' nobody picked, so that nobody else is written to in their place without being asked. sole: the
' records in which nobody was picked by hand, and they were the ones to write to.
Private Sub ForgetPeople(ByVal store As Object, ByVal gone As TMMap, ByVal sole As TMMap)
    Dim all As Collection, i As Long, l As TMMap, r As TMMap, picked As String
    Set all = store.Rows("Listings")
    For i = 1 To all.Count
        Set l = all.Item(i)
        Set r = New TMMap
        If Names(l.GetText("PersonIDs"), gone) Then r.Add "PersonIDs", Without(l.GetText("PersonIDs"), gone)
        If Names(l.GetText("Picked"), gone) Then
            picked = Without(l.GetText("Picked"), gone)
            If Len(picked) = 0 Then picked = CB_Lists.NOBODY
            r.Add "Picked", picked
        ElseIf sole.Exists(l.GetText("ListingID")) Then
            r.Add "Picked", CB_Lists.NOBODY
        End If
        If gone.Exists(l.GetText("CounselPersonID")) Then r.Add "CounselPersonID", 0
        If r.Count > 0 Then store.Update "Listings", l.Item("ListingID"), r
    Next i
End Sub

' The records on which an email would go to these people and nobody else, though they weren't picked by
' hand. ListingID to CaseID.
Private Function SoleOn(ByVal store As Object, ByVal amicusId As Long, ByVal gone As TMMap) As TMMap
    Dim out As TMMap, all As Collection, i As Long, j As Long, k As Long, list As Collection, people As Collection, others0 As Boolean
    Set out = New TMMap
    Set all = store.RowsWith("Listings", "AmicusID", amicusId)
    For i = 1 To all.Count
        If all.Item(i).GetText("Role") = "Listed by us" And Len(all.Item(i).GetText("Picked")) = 0 And Not CB_Lists.IsOff(all.Item(i)) Then
            Set list = CB_Lists.SavedList(store, all.Item(i).Item("CaseID"))
            For j = 1 To list.Count
                If list.Item(j).Item("ListingID") = all.Item(i).Item("ListingID") Then
                    Set people = list.Item(j).Item("People")
                    others0 = (people.Count = 0)
                    For k = 1 To people.Count
                        If Not gone.Exists(people.Item(k).GetText("PersonID")) Then others0 = True
                    Next k
                    If Not others0 Then out.Add all.Item(i).GetText("ListingID"), all.Item(i).Item("CaseID")
                End If
            Next j
        End If
    Next i
    Set SoleOn = out
End Function

' Whether deleting the entry changes a record of the case.
Public Function Touches(ByVal store As Object, ByVal table As String, ByVal id As Long, ByVal caseId As Long) As Boolean
    Dim amici As TMMap, people As TMMap, all As Collection, i As Long, l As TMMap
    If table = "Amici" Then
        Set amici = PartsOf(store, id).Item("Amici")
        Set people = PartsOf(store, id).Item("People")
    Else
        Set amici = New TMMap
        amici.Add store.Find("People", id).GetText("AmicusID"), True
        Set people = PersonIds(store, id)
    End If
    Set all = store.RowsWith("Listings", "CaseID", caseId)
    For i = 1 To all.Count
        Set l = all.Item(i)
        If amici.Exists(l.GetText("AmicusID")) Or Names(l.GetText("PersonIDs"), people) Or Names(l.GetText("Picked"), people) Then Touches = True
    Next i
End Function

Private Function PersonIds(ByVal store As Object, ByVal personId As Long) As TMMap
    Dim ids As TMMap
    Set ids = New TMMap
    ids.Add CStr(personId), True
    AddMerged store.Rows("People"), "PersonID", ids
    Set PersonIds = ids
End Function

' The names of the cases that name one of the people as a contact, or as counsel, in the record of an
' amicus that isn't in except.
Private Function CasesNaming(ByVal store As Object, ByVal gone As TMMap, ByVal except As TMMap) As Collection
    Dim out As Collection, all As Collection, i As Long, l As TMMap, seen As TMMap
    Set out = New Collection
    Set seen = New TMMap
    Set all = store.Rows("Listings")
    For i = 1 To all.Count
        Set l = all.Item(i)
        If Not seen.Exists(l.GetText("CaseID")) And Not except.Exists(l.GetText("AmicusID")) Then
            If Names(l.GetText("PersonIDs"), gone) Or Names(l.GetText("Picked"), gone) Or gone.Exists(l.GetText("CounselPersonID")) Then
                seen.Add l.GetText("CaseID"), True
                out.Add CaseName(store, l.Item("CaseID"))
            End If
        End If
    Next i
    Set CasesNaming = out
End Function

' The amicus's other people, not counting those merged into someone.
Private Function Others(ByVal store As Object, ByVal amicusId As Long, ByVal personId As Long) As Collection
    Dim out As Collection, all As Collection, i As Long
    Set out = New Collection
    Set all = store.RowsWith("People", "AmicusID", amicusId)
    For i = 1 To all.Count
        If all.Item(i).Item("PersonID") <> personId And all.Item(i).GetText("Status") <> "Merged" Then out.Add all.Item(i)
    Next i
    Set Others = out
End Function

' What to ask before deleting the person.
Public Function PersonQuestion(ByVal store As Object, ByVal personId As Long) As String
    Dim p As TMMap, a As TMMap, cases As Collection, s As String
    Set p = Living(store, "People", personId)
    Set a = store.Find("Amici", p.Item("AmicusID"))
    Set cases = CasesNaming(store, PersonIds(store, personId), New TMMap)
    s = "Delete " & PersonText(p) & " (" & AmicusText(a) & ") from the book for good?" & vbLf
    If cases.Count > 0 Then s = s & vbLf & "The record of " & Counted(cases.Count, "case", "cases") & " will no longer name them: " & FirstFew(cases) & "."
    If Others(store, p.Item("AmicusID"), personId).Count = 0 Then s = s & vbLf & AmicusText(a) & " stays in the book with nobody to contact. To delete that too, press No and use Delete amicus."
    If a.GetText("Status") = "Do not contact" Then s = s & vbLf & "That amicus is marked Do not contact. Lists will no longer warn you when someone else has this person's address."
    PersonQuestion = s & vbLf & vbLf & "The book is backed up first. To keep them but stop writing to them, press No and set their Status to Left."
End Function

' Deletes the person and those merged into them, and takes them off every list and case record.
' All of it or nothing. Returns what was done, and what needs a look.
Public Function DeletePerson(ByVal store As Object, ByVal personId As Long) As String
    Dim p As TMMap, gone As TMMap, failure As String, said As String, all As Collection, i As Long, unpicked As Collection, rest As Collection, amicusId As Long, sole As TMMap
    Set p = Living(store, "People", personId)
    amicusId = p.Item("AmicusID")
    Set gone = PersonIds(store, personId)
    Set unpicked = New Collection
    Set all = store.Rows("Listings")
    For i = 1 To all.Count
        If Names(all.Item(i).GetText("Picked"), gone) And Len(Without(all.Item(i).GetText("Picked"), gone)) = 0 And Not CB_Lists.IsOff(all.Item(i)) Then unpicked.Add CaseName(store, all.Item(i).Item("CaseID"))
    Next i
    Set sole = SoleOn(store, amicusId, gone)
    For i = 1 To sole.Count
        unpicked.Add CaseName(store, sole.Item(sole.KeyAt(i)))
    Next i
    store.BackUp
    store.BeginChange
    On Error GoTo Failed
    CB_Schema.LogChange store, "delete", IdList("People", gone), PersonName(p) & "; " & p.GetText("Title") & "; " & p.GetText("Status") & "; of " & CB_Schema.ShowId("Amici", amicusId) & "; cases: " & AllOf(CasesNaming(store, gone, New TMMap)), ""
    ForgetPeople store, gone, sole
    DropRows store, "People", "PersonID", "PersonID", gone
    store.CommitChange
    On Error GoTo 0
    said = "Deleted " & PersonText(p) & "."
    Set rest = Others(store, amicusId, personId)
    If unpicked.Count > 0 Then said = said & " Nobody is picked for " & CB_Schema.ShowId("Amici", amicusId) & " now on: " & FirstFew(unpicked) & "."
    If rest.Count > 0 And CB_Schema.IsYes(p.GetText("IsPrimary")) Then said = said & " They were the primary contact, so tick Primary contact for someone else."
    DeletePerson = said
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure & " Nothing was deleted."
End Function
