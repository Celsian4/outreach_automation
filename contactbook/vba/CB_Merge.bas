Attribute VB_Name = "CB_Merge"
' Finds amici that look like the same one, and merges them.
Option Explicit

' How far an amicus got on a case, least first.
Public Const OUTCOMES As String = "Listed|Drafted|Contacted|No response|Interested|Declined|Signed"
Private Const SIMILAR_PERSON As Long = 85     ' how alike two names are, out of 100, to be offered as one person

' The amicus an ID answers to after any merges.
Public Function Survivor(ByVal store As Object, ByVal id As Long) As Long
    Dim r As TMMap, hops As Long
    Survivor = id
    For hops = 1 To 50
        Set r = store.Find("Amici", Survivor)
        If r Is Nothing Then Exit Function
        If r.Item("MergedInto") = 0 Then Exit Function
        Survivor = r.Item("MergedInto")
    Next hops
End Function

' ---------------------------------------------------------------- finding duplicates

' Pairs that look alike: AmicusID1, Name1, AmicusID2, Name2, Reason, Score. Each pair once,
' leaving out merged amici and pairs marked as not the same.
Public Function FindDuplicates(ByVal store As Object) As Collection
    Dim out As Collection, m As CBMatcher, all As Collection, i As Long, j As Long, pairs As TMMap, notSame As TMMap, r As TMMap
    Dim threshold As Long, found As TMMap, ids As Collection, byEmail As TMMap, byDomain As TMMap, generic As String, id As Long, list As Collection
    threshold = CB_Schema.NumberSetting(store, "match_threshold")
    generic = ";" & LCase$(Replace(CB_Schema.Setting(store, "generic_domains"), " ", "")) & ";"
    Set out = New Collection
    Set pairs = New TMMap
    Set notSame = New TMMap
    Set all = store.Rows("NotSame")
    For i = 1 To all.Count
        notSame.Add all.Item(i).GetText("AmicusID1") & "-" & all.Item(i).GetText("AmicusID2"), True
    Next i
    Set m = New CBMatcher
    m.Load store

    Set all = store.Rows("Amici")
    For i = 1 To all.Count
        If all.Item(i).GetText("Status") <> "Merged" Then
            Set found = m.Alike(all.Item(i).GetText("AmicusName"), threshold)
            Set ids = found.Keys()
            For j = 1 To ids.Count
                NotePair m, pairs, notSame, out, all.Item(i).Item("AmicusID"), CLng(ids.Item(j)), "similar name", found.Item(ids.Item(j))
            Next j
        End If
    Next i
    Set all = store.Rows("Aliases")
    For i = 1 To all.Count
        Set ids = m.WithName(all.Item(i).GetText("AliasName"))
        For j = 1 To ids.Count
            NotePair m, pairs, notSame, out, m.Resolve(all.Item(i).Item("AmicusID")), ids.Item(j), "shared other name", 100
        Next j
    Next i

    Set byEmail = New TMMap
    Set byDomain = New TMMap
    Set all = store.Rows("People")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If r.GetText("Status") <> "Merged" And Len(r.GetText("Email")) > 0 Then
            id = m.Resolve(r.Item("AmicusID"))
            Gather byEmail, LCase$(r.GetText("Email")), id
            If m.KindOf(id) <> "Individual" Then Gather byDomain, CB_Text.EmailDomain(r.GetText("Email")), id
        End If
    Next i
    Set all = store.Rows("Amici")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If r.GetText("Status") <> "Merged" And r.GetText("Kind") <> "Individual" Then
            Gather byDomain, CB_Text.SiteDomain(r.GetText("Website")), r.Item("AmicusID")
            Set list = CB_Import.Parts(r.GetText("Domains"))
            For j = 1 To list.Count
                Gather byDomain, LCase$(list.Item(j)), r.Item("AmicusID")
            Next j
        End If
    Next i
    PairUp m, byEmail, "", pairs, notSame, out, "same contact email"
    PairUp m, byDomain, generic, pairs, notSame, out, "same web or email domain"
    Set FindDuplicates = out
End Function

Private Sub Gather(ByVal map As TMMap, ByVal key As String, ByVal id As Long)
    Dim ids As Collection, i As Long
    If Len(key) = 0 Then Exit Sub
    If Not map.Exists(key) Then
        Set ids = New Collection
        map.Add key, ids
    End If
    Set ids = map.Item(key)
    For i = 1 To ids.Count
        If ids.Item(i) = id Then Exit Sub
    Next i
    ids.Add id
End Sub

' Pairs up the amici that share a key. A key more than four share (a law firm, a mail host)
' says nothing about any two of them.
Private Sub PairUp(ByVal m As CBMatcher, ByVal map As TMMap, ByVal skip As String, ByVal pairs As TMMap, ByVal notSame As TMMap, ByVal out As Collection, ByVal reason As String)
    Dim keys As Collection, k As Long, ids As Collection, i As Long, j As Long
    Set keys = map.Keys()
    For k = 1 To keys.Count
        Set ids = map.Item(keys.Item(k))
        If InStr(skip, ";" & keys.Item(k) & ";") = 0 And ids.Count <= 4 Then
            For i = 1 To ids.Count - 1
                For j = i + 1 To ids.Count
                    NotePair m, pairs, notSame, out, ids.Item(i), ids.Item(j), reason, 0
                Next j
            Next i
        End If
    Next k
End Sub

Private Sub NotePair(ByVal m As CBMatcher, ByVal pairs As TMMap, ByVal notSame As TMMap, ByVal out As Collection, ByVal a As Long, ByVal b As Long, ByVal reason As String, ByVal score As Long)
    Dim key As String, t As Long, r As TMMap
    If a = b Then Exit Sub
    If a > b Then
        t = a
        a = b
        b = t
    End If
    key = a & "-" & b
    If notSame.Exists(key) Then Exit Sub
    If pairs.Exists(key) Then
        Set r = pairs.Item(key)
        If InStr("; " & r.GetText("Reason") & ";", "; " & reason & ";") = 0 Then CB_Import.AppendTo r, "Reason", reason
        If score > r.Item("Score") Then r.Add "Score", score
        Exit Sub
    End If
    Set r = CB_Schema.RowOf("AmicusID1", a, "Name1", m.NameOf(a), "AmicusID2", b, "Name2", m.NameOf(b))
    r.Add "Reason", reason
    r.Add "Score", score
    pairs.Add key, r
    out.Add r
End Sub

' People inside one amicus who look like the same person: PersonID1, PersonID2, AmicusID, Reason.
Public Function FindDuplicatePeople(ByVal store As Object) As Collection
    Dim out As Collection, all As Collection, seen As TMMap, i As Long, r As TMMap, name As String, keyEmail As String, keyName As String
    Set out = New Collection
    Set seen = New TMMap
    Set all = store.Rows("People")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If r.GetText("Status") <> "Merged" Then
            name = CB_Text.NormalPerson(CB_Text.FullName(r))
            keyEmail = r.GetText("AmicusID") & "@" & LCase$(r.GetText("Email"))
            keyName = r.GetText("AmicusID") & "=" & name
            If Len(r.GetText("Email")) > 0 And seen.Exists(keyEmail) Then
                out.Add CB_Schema.RowOf("PersonID1", seen.Item(keyEmail), "PersonID2", r.Item("PersonID"), "AmicusID", r.Item("AmicusID"), "Reason", "same email")
            ElseIf Len(name) > 0 And seen.Exists(keyName) Then
                out.Add CB_Schema.RowOf("PersonID1", seen.Item(keyName), "PersonID2", r.Item("PersonID"), "AmicusID", r.Item("AmicusID"), "Reason", "same name")
            End If
            If Len(r.GetText("Email")) > 0 And Not seen.Exists(keyEmail) Then seen.Add keyEmail, r.Item("PersonID")
            If Len(name) > 0 And Not seen.Exists(keyName) Then seen.Add keyName, r.Item("PersonID")
        End If
    Next i
    AddSimilarPeople all, out
    Set FindDuplicatePeople = out
End Function

' A misspelled name: people of one amicus whose names are nearly the same, unless they were found already.
Private Sub AddSimilarPeople(ByVal all As Collection, ByVal out As Collection)
    Dim groups As TMMap, group As Collection, keys As Collection, found As TMMap, i As Long, j As Long, k As Long, a As TMMap, b As TMMap, x As String, y As String
    Set found = New TMMap
    For i = 1 To out.Count
        found.Add out.Item(i).GetText("PersonID2"), True
    Next i
    Set groups = New TMMap
    For i = 1 To all.Count
        Set a = all.Item(i)
        If a.GetText("Status") <> "Merged" And Not found.Exists(a.GetText("PersonID")) Then
            If Not groups.Exists(a.GetText("AmicusID")) Then
                Set group = New Collection
                groups.Add a.GetText("AmicusID"), group
            End If
            Set group = groups.Item(a.GetText("AmicusID"))
            group.Add a
        End If
    Next i
    Set keys = groups.Keys()
    For k = 1 To keys.Count
        Set group = groups.Item(keys.Item(k))
        For i = 1 To group.Count - 1
            Set a = group.Item(i)
            x = CB_Text.NormalPerson(CB_Text.FullName(a))
            For j = i + 1 To group.Count
                Set b = group.Item(j)
                y = CB_Text.NormalPerson(CB_Text.FullName(b))
                If Len(x) > 0 And Len(y) > 0 Then
                    If CB_Text.SpellingScore(x, y) >= SIMILAR_PERSON Then
                        out.Add CB_Schema.RowOf("PersonID1", a.Item("PersonID"), "PersonID2", b.Item("PersonID"), "AmicusID", a.Item("AmicusID"), "Reason", "similar name")
                    End If
                End If
            Next j
        Next i
    Next k
End Sub

Public Sub MarkNotSame(ByVal store As Object, ByVal a As Long, ByVal b As Long)
    Dim have As Collection, i As Long, t As Long
    If a > b Then
        t = a
        a = b
        b = t
    End If
    Set have = store.RowsWith("NotSame", "AmicusID1", a)
    For i = 1 To have.Count
        If have.Item(i).Item("AmicusID2") = b Then Exit Sub
    Next i
    store.Insert "NotSame", CB_Schema.RowOf("AmicusID1", a, "AmicusID2", b)
End Sub

' ---------------------------------------------------------------- merging

' Applies the choices in one go, all of them or none. Each row has FromID, IntoID and Kind:
' Amici (or nothing), People, or "not same" to stop offering that pair.
Public Function ApplyMerges(ByVal store As Object, ByVal merges As Collection) As String
    Dim i As Long, failure As String, at As String, r As TMMap, merged As Long, marked As Long, table As String
    If merges.Count = 0 Then
        ApplyMerges = "Nothing to merge."
        Exit Function
    End If
    store.BackUp
    store.BeginChange
    On Error GoTo Failed
    For i = 1 To merges.Count
        Set r = merges.Item(i)
        table = "Amici"
        If r.GetText("Kind") = "People" Then table = "People"
        at = CB_Schema.ShowId(table, r.Item("FromID")) & " into " & CB_Schema.ShowId(table, r.Item("IntoID"))
        If r.GetText("Kind") = "not same" Then
            MarkNotSame store, r.Item("FromID"), r.Item("IntoID")
            marked = marked + 1
        ElseIf table = "People" Then
            MergePeople store, r.Item("FromID"), r.Item("IntoID")
            CB_Schema.LogChange store, "merge", at, "", ""
            merged = merged + 1
        Else
            MergeAmici store, r.Item("FromID"), r.Item("IntoID")
            merged = merged + 1
        End If
    Next i
    store.CommitChange
    ApplyMerges = "Merged " & merged & "."
    If marked > 0 Then ApplyMerges = ApplyMerges & " Marked " & marked & " as not the same."
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Err.Raise CB_Schema.CB_ERROR, "CB_Merge", at & ": " & failure & " Nothing was merged."
End Function

' Moves everything fromId has to intoId (or to what that was merged into) and leaves fromId as
' a Merged row that points there. Call inside BeginChange.
Public Sub MergeAmici(ByVal store As Object, ByVal fromId As Long, ByVal intoId As Long)
    Dim a As Long, b As Long, gone As TMMap, kept As TMMap, all As Collection, i As Long, changes As TMMap, notes As String, tagIds As String
    If store.Find("Amici", fromId) Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Merge", "The book has no amicus " & CB_Schema.ShowId("Amici", fromId) & "."
    If store.Find("Amici", intoId) Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Merge", "The book has no amicus " & CB_Schema.ShowId("Amici", intoId) & "."
    a = Survivor(store, fromId)
    b = Survivor(store, intoId)
    If a = b Then
        Err.Raise CB_Schema.CB_ERROR, "CB_Merge", CB_Schema.ShowId("Amici", fromId) & " and " & CB_Schema.ShowId("Amici", intoId) & " already lead to the same amicus."
    End If
    Set gone = store.Find("Amici", a)
    Set kept = store.Find("Amici", b)

    MovePeople store, a, b
    MoveListings store, a, b
    Set all = store.RowsWith("AmicusTags", "AmicusID", a)
    For i = 1 To all.Count
        If Len(tagIds) > 0 Then tagIds = tagIds & ";"
        tagIds = tagIds & all.Item(i).GetText("TagID")
    Next i
    CB_Apply.AddTags store, b, tagIds
    CB_Apply.AddAlias store, b, gone.GetText("AmicusName")
    Set all = store.RowsWith("Aliases", "AmicusID", a)
    For i = 1 To all.Count
        CB_Apply.AddAlias store, b, all.Item(i).GetText("AliasName")
    Next i

    Set changes = New TMMap
    notes = kept.GetText("Notes")
    If Len(gone.GetText("Website")) > 0 Then
        If Len(kept.GetText("Website")) = 0 Then
            changes.Add "Website", gone.GetText("Website")
        ElseIf LCase$(gone.GetText("Website")) <> LCase$(kept.GetText("Website")) Then
            notes = Joined(notes, "Website of " & CB_Schema.ShowId("Amici", a) & ": " & gone.GetText("Website"), vbLf)
        End If
    End If
    If Len(gone.GetText("Notes")) > 0 And InStr(notes, gone.GetText("Notes")) = 0 Then
        notes = Joined(notes, "From " & CB_Schema.ShowId("Amici", a) & " " & gone.GetText("AmicusName") & ": " & gone.GetText("Notes"), vbLf)
    End If
    changes.Add "Notes", notes
    changes.Add "Domains", JoinedList(kept.GetText("Domains"), gone.GetText("Domains"))
    ' A request not to be contacted outlives the merge.
    If gone.GetText("Status") = "Do not contact" And kept.GetText("Status") <> "Do not contact" Then
        changes.Add "Status", "Do not contact"
        changes.Add "DncReason", gone.GetText("DncReason")
    End If
    ' The book has had the amicus since the first of the two.
    If Len(gone.GetText("Added")) > 0 And (gone.GetText("Added") < kept.GetText("Added") Or Len(kept.GetText("Added")) = 0) Then changes.Add "Added", gone.GetText("Added")
    changes.Add "Updated", CB_Schema.Today()
    store.Update "Amici", b, changes
    store.Update "Amici", a, CB_Schema.RowOf("Status", "Merged", "MergedInto", b, "Updated", CB_Schema.Today())
    CB_Schema.LogChange store, "merge", CB_Schema.ShowId("Amici", a) & " into " & CB_Schema.ShowId("Amici", b), gone.GetText("AmicusName"), kept.GetText("AmicusName")
End Sub

Private Function Joined(ByVal a As String, ByVal b As String, ByVal sep As String) As String
    Joined = a & b
    If Len(a) > 0 And Len(b) > 0 Then Joined = a & sep & b
End Function

Private Function JoinedList(ByVal a As String, ByVal b As String) As String
    Dim list As Collection, i As Long
    JoinedList = a
    Set list = CB_Import.Parts(b)
    For i = 1 To list.Count
        JoinedList = CB_Apply.WithPrevious(JoinedList, list.Item(i))
    Next i
End Function

Private Sub MovePeople(ByVal store As Object, ByVal a As Long, ByVal b As Long)
    Dim people As Collection, i As Long, p As TMMap, twin As TMMap, hasPrimary As Boolean, mine As Collection
    Set mine = store.RowsWith("People", "AmicusID", b)
    For i = 1 To mine.Count
        If CB_Schema.IsYes(mine.Item(i).GetText("IsPrimary")) And mine.Item(i).GetText("Status") = "Current" Then hasPrimary = True
    Next i
    Set people = store.RowsWith("People", "AmicusID", a)
    For i = 1 To people.Count
        Set p = people.Item(i)
        Set twin = Nothing
        If p.GetText("Status") <> "Merged" And Len(p.GetText("Email")) > 0 Then
            Set twin = CB_Propose.FindPerson(store, b, CB_Text.FullName(p), p.GetText("Email"))
            If Not twin Is Nothing Then
                If twin.Item("AmicusID") <> b Or twin.Item("PersonID") = p.Item("PersonID") Then Set twin = Nothing
            End If
        End If
        store.Update "People", p.Item("PersonID"), CB_Schema.RowOf("AmicusID", b)
        If Not twin Is Nothing Then
            MergePeople store, p.Item("PersonID"), twin.Item("PersonID")
        ElseIf hasPrimary And CB_Schema.IsYes(p.GetText("IsPrimary")) Then
            store.Update "People", p.Item("PersonID"), CB_Schema.RowOf("IsPrimary", "no")
        End If
    Next i
End Sub

' A date that belongs to an address (LastConfirmed, Added) when two people become one: that of whoever
' has the address that is kept, the later one when both do, "" when neither does.
Public Function DateOf(ByVal column As String, ByVal stays As TMMap, ByVal goes As TMMap, ByVal email As String) As String
    Dim ofStays As Boolean, ofGoes As Boolean
    ofStays = (LCase$(email) = LCase$(stays.GetText("Email")))
    ofGoes = (LCase$(email) = LCase$(goes.GetText("Email")))
    If Len(email) = 0 Or (ofStays And ofGoes) Then
        DateOf = IIf(stays.GetText(column) > goes.GetText(column), stays.GetText(column), goes.GetText(column))
    ElseIf ofStays Then
        DateOf = stays.GetText(column)
    ElseIf ofGoes Then
        DateOf = goes.GetText(column)
    End If
End Function

' One person listed twice: the kept row takes whatever it lacks, and case history follows.
Public Sub MergePeople(ByVal store As Object, ByVal fromId As Long, ByVal intoId As Long)
    Dim gone As TMMap, kept As TMMap, changes As TMMap, cols As Variant, i As Long, notes As String
    Set gone = store.Find("People", fromId)
    Set kept = store.Find("People", intoId)
    If gone Is Nothing Or kept Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Merge", "The book has no such person."
    If fromId = intoId Or gone.GetText("Status") = "Merged" Or kept.GetText("Status") = "Merged" Then
        Err.Raise CB_Schema.CB_ERROR, "CB_Merge", CB_Schema.ShowId("People", fromId) & " and " & CB_Schema.ShowId("People", intoId) & " can't be merged: they are the same or already merged."
    End If
    If gone.Item("AmicusID") <> kept.Item("AmicusID") Then Err.Raise CB_Schema.CB_ERROR, "CB_Merge", "These two belong to different amici. Use Merge this person in Find or edit."
    Set changes = New TMMap
    cols = Split("Title Affiliation Phone Email", " ")
    If Len(kept.GetText("FirstName") & kept.GetText("LastName")) = 0 Then cols = Split("Title Affiliation Phone Email Prefix FirstName LastName", " ")
    For i = 0 To UBound(cols)
        If Len(kept.GetText(cols(i))) = 0 And Len(gone.GetText(cols(i))) > 0 Then changes.Add cols(i), gone.GetText(cols(i))
    Next i
    notes = JoinedList(kept.GetText("PreviousEmails"), gone.GetText("PreviousEmails"))
    If Len(kept.GetText("Email")) > 0 And LCase$(gone.GetText("Email")) <> LCase$(kept.GetText("Email")) Then notes = CB_Apply.WithPrevious(notes, gone.GetText("Email"))
    changes.Add "PreviousEmails", notes
    If gone.GetText("LastConfirmed") > kept.GetText("LastConfirmed") Then changes.Add "LastConfirmed", gone.GetText("LastConfirmed")
    changes.Add "Added", DateOf("Added", kept, gone, IIf(changes.Exists("Email"), changes.GetText("Email"), kept.GetText("Email")))
    changes.Add "Updated", CB_Schema.Today()
    If gone.GetText("Status") = "Current" And kept.GetText("Status") <> "Current" And Len(kept.GetText("Status")) > 0 Then changes.Add "Status", "Current"
    store.Update "People", intoId, changes
    If changes.Exists("Status") Then CB_Apply.AddNote store, "People", intoId, "Was marked " & kept.GetText("Status") & " before a merge on " & CB_Schema.Today()
    CB_Apply.AddNote store, "People", intoId, gone.GetText("Notes")
    store.Update "People", fromId, CB_Schema.RowOf("Status", "Merged", "MergedInto", intoId, "IsPrimary", "no")
    If CB_Schema.IsYes(gone.GetText("IsPrimary")) Then EnsurePrimary store, kept.Item("AmicusID"), intoId

    PointListings store, fromId, intoId
End Sub

' Every case that named one person names the other instead.
Public Sub PointListings(ByVal store As Object, ByVal fromId As Long, ByVal intoId As Long)
    Dim all As Collection, i As Long, r As TMMap
    Set all = store.Rows("Listings")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If SwapId(r.GetText("PersonIDs"), fromId, intoId) <> r.GetText("PersonIDs") Or SwapId(r.GetText("Picked"), fromId, intoId) <> r.GetText("Picked") Then
            store.Update "Listings", r.Item("ListingID"), CB_Schema.RowOf("PersonIDs", SwapId(r.GetText("PersonIDs"), fromId, intoId), "Picked", SwapId(r.GetText("Picked"), fromId, intoId))
        End If
        If r.Item("CounselPersonID") = fromId Then store.Update "Listings", r.Item("ListingID"), CB_Schema.RowOf("CounselPersonID", intoId)
    Next i
End Sub

' A list of person IDs with one put in another's place, each person once.
Public Function SwapId(ByVal ids As String, ByVal fromId As Long, ByVal intoId As Long) As String
    Dim list As Collection, i As Long
    If InStr(";" & ids & ";", ";" & fromId & ";") = 0 Then
        SwapId = ids
        Exit Function
    End If
    Set list = CB_Import.Parts(ids)
    For i = 1 To list.Count
        If list.Item(i) = CStr(fromId) Then
            SwapId = CB_Apply.WithId(SwapId, intoId)
        Else
            SwapId = CB_Apply.WithId(SwapId, CLng(list.Item(i)))
        End If
    Next i
End Function

Private Sub EnsurePrimary(ByVal store As Object, ByVal amicusId As Long, ByVal personId As Long)
    Dim people As Collection, i As Long
    Set people = store.RowsWith("People", "AmicusID", amicusId)
    For i = 1 To people.Count
        If CB_Schema.IsYes(people.Item(i).GetText("IsPrimary")) And people.Item(i).GetText("Status") = "Current" Then Exit Sub
    Next i
    store.Update "People", personId, CB_Schema.RowOf("IsPrimary", "yes")
End Sub

' The further one wins when two listings become one; 0 for a word that isn't an outcome.
Public Function OutcomeRank(ByVal outcome As String) As Long
    Dim names As Variant, i As Long
    names = Split(OUTCOMES, "|")
    For i = 0 To UBound(names)
        If names(i) = outcome Then OutcomeRank = i + 1
    Next i
End Function

' "Listed, Drafted, ... or Signed", for messages.
Public Function OutcomeNames() As String
    OutcomeNames = Replace(OUTCOMES, "|", ", ")
    OutcomeNames = Left$(OutcomeNames, InStrRev(OutcomeNames, ",") - 1) & " or" & Mid$(OutcomeNames, InStrRev(OutcomeNames, ",") + 1)
End Function

Private Sub MoveListings(ByVal store As Object, ByVal a As Long, ByVal b As Long)
    Dim all As Collection, i As Long, l As TMMap, twin As TMMap, r As TMMap, cols As Variant, c As Long, ids As Collection
    Set all = store.RowsWith("Listings", "AmicusID", a)
    For i = 1 To all.Count
        Set l = all.Item(i)
        Set twin = CB_Apply.FindListing(store, l.Item("CaseID"), b, l.GetText("Role"))
        If twin Is Nothing Then
            store.Update "Listings", l.Item("ListingID"), CB_Schema.RowOf("AmicusID", b)
        Else
            Set r = New TMMap
            If OutcomeRank(l.GetText("Outcome")) > OutcomeRank(twin.GetText("Outcome")) Then r.Add "Outcome", l.GetText("Outcome")
            cols = Split("SideSupported Stage FiledOn BriefLink Category FilingText CounselPersonID", " ")
            For c = 0 To UBound(cols)
                If (twin.GetText(cols(c)) = "" Or twin.GetText(cols(c)) = "0") And Len(l.GetText(cols(c))) > 0 Then r.Add cols(c), l.GetText(cols(c))
            Next c
            r.Add "PersonIDs", twin.GetText("PersonIDs")
            Set ids = CB_Import.Parts(l.GetText("PersonIDs"))
            For c = 1 To ids.Count
                r.Add "PersonIDs", CB_Apply.WithId(r.GetText("PersonIDs"), CLng(ids.Item(c)))
            Next c
            If CB_Lists.IsOff(twin) And Not CB_Lists.IsOff(l) Then r.Add "OnList", "yes"
            r.Add "Picked", BothPicks(twin, l)
            r.Add "Notes", Joined(twin.GetText("Notes"), "Also listed as " & CB_Schema.ShowId("Amici", a) & ": " & l.GetText("Outcome") & " " & l.GetText("FilingText") & " " & l.GetText("Notes"), vbLf)
            store.Update "Listings", twin.Item("ListingID"), r
            store.Remove "Listings", l.Item("ListingID")
        End If
    Next i
End Sub

' The picks of two listings that become one. Where nobody was ever chosen for one of them, the
' other's stand; "nobody" gives way to somebody.
Private Function BothPicks(ByVal kept As TMMap, ByVal gone As TMMap) As String
    Dim a As String, b As String, list As Collection, i As Long
    a = kept.GetText("Picked")
    b = gone.GetText("Picked")
    If Len(b) = 0 Or b = CB_Lists.NOBODY Then
        BothPicks = IIf(Len(a) = 0, b, a)
        Exit Function
    End If
    If a <> CB_Lists.NOBODY Then BothPicks = a
    Set list = CB_Import.Parts(b)
    For i = 1 To list.Count
        BothPicks = CB_Apply.WithId(BothPicks, CLng(list.Item(i)))
    Next i
End Function
