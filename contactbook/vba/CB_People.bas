Attribute VB_Name = "CB_People"
' Merging two people the person picked: a sheet with both of them side by side and the value to
' keep for each detail, then one person with the case history of both.
Option Explicit

Private Const FIELD_NAMES As String = "Prefix|FirstName|LastName|Title|Affiliation|Email|Phone|Status|IsPrimary|Notes"
Private Const FIELD_LABELS As String = "Prefix|First name|Last name|Title|Affiliation|Email|Phone|Status|Main contact|Notes"
Private Const CHECKED_FIELDS As String = "EmailStatus|EmailReason|EmailScore|EmailChecked|EmailCheckedBy"
Private Const BOTH_AMICI As String = "Merge the amici too"
Private Const KEEP_COLUMN As Long = 5

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_People", text
End Sub

' ---------------------------------------------------------------- which two

' The person an ID answers to after any merges.
Public Function Survivor(ByVal store As Object, ByVal id As Long) As Long
    Dim p As TMMap, hops As Long, at As Long
    at = id
    For hops = 1 To 50
        Set p = store.Find("People", at)
        If p Is Nothing Then Exit For
        If p.GetText("Status") <> "Merged" Then Exit For
        at = p.Item("MergedInto")
    Next hops
    Survivor = at
End Function

Private Function LivePerson(ByVal store As Object, ByVal id As Long) As TMMap
    Dim p As TMMap
    Set p = store.Find("People", id)
    If p Is Nothing Then Fail "The book has no person " & CB_Schema.ShowId("People", id) & "."
    If p.GetText("Status") = "Merged" Then Fail CB_Schema.ShowId("People", id) & " was merged into " & CB_Schema.ShowId("People", Survivor(store, id)) & " already."
    Set LivePerson = p
End Function

' ---------------------------------------------------------------- the sheet

Private Function AmicusText(ByVal a As TMMap) As String
    AmicusText = CB_Schema.ShowId("Amici", a.Item("AmicusID")) & " " & a.GetText("AmicusName")
    If a.GetText("Status") = "Do not contact" Then AmicusText = AmicusText & " (Do not contact)"
End Function

Private Function IsCurrent(ByVal p As TMMap) As Boolean
    IsCurrent = (p.GetText("Status") = "Current" Or p.GetText("Status") = "")
End Function

Private Function Flat(ByVal text As String) As String
    Flat = LCase$(Replace(Replace(Replace(Replace(text, vbCr, ""), vbLf, ""), vbTab, ""), " ", ""))
End Function

Private Sub AddDetail(ByVal g As CBGrid, ByVal label As String, ByVal a As String, ByVal b As String, ByVal keep As String, ByVal meaning As String, ByVal look As Boolean)
    Dim differs As String
    If look Then differs = "yes"
    If Len(a) > 0 And Len(b) > 0 And Flat(a) <> Flat(b) Then differs = "yes"
    g.AddRow Array(label, a, b, differs, keep, meaning)
    If Len(differs) > 0 Then g.SetFormat g.RowCount(), "bold"
End Sub

Public Function MergeGrid(ByVal store As Object, ByVal staysId As Long, ByVal goesId As Long) As CBGrid
    Dim g As CBGrid, stays As TMMap, goes As TMMap, a As TMMap, b As TMMap, names As Variant, labels As Variant, i As Long
    Dim x As String, y As String, keep As String, meaning As String, oneWorks As Boolean, look As Boolean
    If staysId = goesId Then Fail "That is the same person twice."
    Set stays = LivePerson(store, staysId)
    Set goes = LivePerson(store, goesId)
    Set a = store.Find("Amici", stays.Item("AmicusID"))
    Set b = store.Find("Amici", goes.Item("AmicusID"))
    Set g = New CBGrid
    g.Init 6
    g.AddRow Array("Detail", CB_Schema.ShowId("People", staysId) & " (stays)", CB_Schema.ShowId("People", goesId) & " (goes)", "Differs", "Keep", "What to type under Keep")
    AddDetail g, "Amicus", AmicusText(a), AmicusText(b), AmicusText(a), "The amicus this person belongs to: one of these two", False
    If a.Item("AmicusID") <> b.Item("AmicusID") Then
        keep = "no"
        If a.GetText("Kind") = "Individual" And b.GetText("Kind") = "Individual" Then keep = "yes"
        AddDetail g, BOTH_AMICI, "", "", keep, "yes if the two amici are one and the same, no if they are different", True
    End If
    ' When only one of them is current, so is the person, and the other's address isn't suggested:
    ' it bounced or belongs to an old job.
    oneWorks = (IsCurrent(goes) <> IsCurrent(stays))
    names = Split(FIELD_NAMES, "|")
    labels = Split(FIELD_LABELS, "|")
    For i = 0 To UBound(names)
        x = stays.GetText(names(i))
        y = goes.GetText(names(i))
        meaning = "Any text. Blank leaves it empty"
        look = False
        If names(i) = "Status" Then
            If Len(x) = 0 Then x = "Current"
            If Len(y) = 0 Then y = "Current"
            meaning = Replace(CB_Edit.PERSON_STATUSES, "|", ", ")
        ElseIf names(i) = "IsPrimary" Then
            x = IIf(CB_Schema.IsYes(x), "yes", "no")
            y = IIf(CB_Schema.IsYes(y), "yes", "no")
            meaning = "yes or no"
        ElseIf names(i) = "Email" Then
            meaning = "One address. The others are kept as earlier emails"
        End If
        keep = x
        If Len(keep) = 0 Then keep = y
        If oneWorks And names(i) = "Status" Then keep = "Current"
        If oneWorks And names(i) = "Email" Then
            keep = IIf(IsCurrent(stays), x, y)
            If Len(keep) = 0 And Len(x & y) > 0 Then
                look = True
                meaning = "Left blank because the address is of someone marked " & IIf(IsCurrent(stays), goes.GetText("Status"), stays.GetText("Status")) & ". Type it if it works"
            End If
        End If
        If names(i) = "IsPrimary" And y = "yes" And a.Item("AmicusID") = b.Item("AmicusID") Then keep = "yes"
        If names(i) = "Notes" And Len(x) > 0 And Len(y) > 0 And InStr(x, y) = 0 Then keep = x & vbLf & y
        AddDetail g, labels(i), x, y, keep, meaning, look
    Next i
    Set MergeGrid = g
End Function

' ---------------------------------------------------------------- saving

' What is under Keep for each detail. P10044 there stands for that person's value.
Private Function Kept(ByVal g As CBGrid, ByVal now0 As CBGrid, ByVal staysId As Long, ByVal goesId As Long) As TMMap
    Dim out As TMMap, r As Long, at As Long, i As Long, label As String, text As String, id As Long
    Set out = New TMMap
    For r = 2 To now0.RowCount()
        label = now0.Text(r, 1)
        at = 0
        For i = 2 To g.RowCount()
            If Flat(g.Text(i, 1)) = Flat(label) Then at = i
        Next i
        If at = 0 Then Fail "The Merge people sheet has no " & label & " row. Merge them again in Find or edit."
        If Flat(g.Text(at, 2)) <> Flat(now0.Text(r, 2)) Or Flat(g.Text(at, 3)) <> Flat(now0.Text(r, 3)) Then
            Fail label & " of one of these people was changed in the book since the sheet was made. Nothing was merged. Merge them again in Find or edit."
        End If
        text = Trim$(g.Text(at, KEEP_COLUMN))
        id = 0
        If UCase$(Left$(text, 1)) = "P" Then id = CB_Schema.ReadId("People", text)
        If id = staysId Then text = now0.Text(r, 2)
        If id = goesId Then text = now0.Text(r, 3)
        If id > 0 And id <> staysId And id <> goesId Then Fail label & ": " & text & " is neither of these two people. Type the detail itself, or one of their two P IDs."
        out.Add label, text
    Next r
    Set Kept = out
End Function

Private Function YesNo(ByVal text As String, ByVal label As String) As Boolean
    If LCase$(text) <> "yes" And LCase$(text) <> "no" Then Fail label & " must be yes or no."
    YesNo = (LCase$(text) = "yes")
End Function

Private Function FirstWord(ByVal text As String) As String
    FirstWord = text
    If InStr(text, " ") > 0 Then FirstWord = Left$(text, InStr(text, " ") - 1)
End Function

Private Function OtherEmails(ByVal stays As TMMap, ByVal goes As TMMap, ByVal email As String) As String
    Dim all As Collection, i As Long, list As String
    Set all = CB_Import.Parts(stays.GetText("PreviousEmails") & ";" & stays.GetText("Email") & ";" & goes.GetText("PreviousEmails") & ";" & goes.GetText("Email"))
    For i = 1 To all.Count
        If LCase$(all.Item(i)) <> LCase$(email) Then list = CB_Apply.WithPrevious(list, all.Item(i))
    Next i
    OtherEmails = list
End Function

Private Function Later(ByVal a As String, ByVal b As String) As String
    Later = IIf(a > b, a, b)
End Function

' When the kept address was last confirmed; "" for one that neither of them had.
Private Function ConfirmedOn(ByVal stays As TMMap, ByVal goes As TMMap, ByVal email As String) As String
    Dim ofStays As Boolean, ofGoes As Boolean
    ofStays = (LCase$(email) = LCase$(stays.GetText("Email")))
    ofGoes = (LCase$(email) = LCase$(goes.GetText("Email")))
    If Len(email) = 0 Or (ofStays And ofGoes) Then
        ConfirmedOn = Later(stays.GetText("LastConfirmed"), goes.GetText("LastConfirmed"))
    ElseIf ofStays Then
        ConfirmedOn = stays.GetText("LastConfirmed")
    ElseIf ofGoes Then
        ConfirmedOn = goes.GetText("LastConfirmed")
    End If
End Function

' "Merge P10044 Anne Po into P10001 Ann Poe", from the names in the book.
' What to say when one of the two was deleted since the sheet was made, else "".
Public Function Gone(ByVal store As Object, ByVal g As CBGrid) As String
    Dim c As Long, id As Long
    For c = 3 To 2 Step -1
        id = CB_Schema.ReadId("People", FirstWord(g.Text(1, c)))
        If id > 0 Then
            If store.Find("People", id) Is Nothing Then Gone = CB_Schema.ShowId("People", id) & " was deleted from the book, so nothing was merged, and the Merge people sheet is cleared."
        End If
    Next c
End Function

Public Function PairText(ByVal store As Object, ByVal g As CBGrid) As String
    Dim staysId As Long, goesId As Long
    staysId = CB_Schema.ReadId("People", FirstWord(g.Text(1, 2)))
    goesId = CB_Schema.ReadId("People", FirstWord(g.Text(1, 3)))
    PairText = "Merge " & NameOf(store, goesId) & " into " & NameOf(store, staysId)
End Function

Private Function NameOf(ByVal store As Object, ByVal id As Long) As String
    Dim p As TMMap
    NameOf = "someone"
    If id = 0 Then Exit Function
    NameOf = CB_Schema.ShowId("People", id)
    Set p = store.Find("People", id)
    If Not p Is Nothing Then NameOf = Trim$(NameOf & " " & CB_Text.FullName(p))
End Function

' What else to ask before saving the sheet, or "": the person would leave an amicus that asked not to be
' contacted, and lists warn only about people who are under it.
Public Function Question(ByVal store As Object, ByVal g As CBGrid) As String
    Dim staysId As Long, goesId As Long, stays As TMMap, goes As TMMap, keep As TMMap, target As Long, other As Long, a As TMMap
    staysId = CB_Schema.ReadId("People", FirstWord(g.Text(1, 2)))
    goesId = CB_Schema.ReadId("People", FirstWord(g.Text(1, 3)))
    If staysId = 0 Or goesId = 0 Then Exit Function
    Set stays = LivePerson(store, staysId)
    Set goes = LivePerson(store, goesId)
    If stays.Item("AmicusID") = goes.Item("AmicusID") Then Exit Function
    Set keep = Kept(g, MergeGrid(store, staysId, goesId), staysId, goesId)
    If LCase$(keep.GetText(BOTH_AMICI)) = "yes" Then Exit Function
    target = CB_Schema.ReadId("Amici", FirstWord(keep.GetText("Amicus")))
    other = stays.Item("AmicusID")
    If other = target Then other = goes.Item("AmicusID")
    Set a = store.Find("Amici", other)
    If a.GetText("Status") <> "Do not contact" Then Exit Function
    Question = AmicusText(a) & " asked not to be contacted. After this merge the person counts for " & CB_Schema.ShowId("Amici", target) & " and lists can offer them. Is it all right to contact them there?"
End Function

' Saves the sheet: the first person takes what is under Keep, the second becomes a Merged row that
' points to them, and every case that named the second names the first. All of it or nothing.
Public Function Apply(ByVal store As Object, ByVal g As CBGrid) As String
    Dim staysId As Long, goesId As Long, stays As TMMap, goes As TMMap, keep As TMMap, changes As TMMap, names As Variant, labels As Variant
    Dim i As Long, email As String, target As Long, other As Long, bothAmici As Boolean, primary As Boolean, people As Collection, failure As String, said As String, demoted As String
    staysId = CB_Schema.ReadId("People", FirstWord(g.Text(1, 2)))
    goesId = CB_Schema.ReadId("People", FirstWord(g.Text(1, 3)))
    If staysId = 0 Or goesId = 0 Then Fail "The Merge people sheet has lost its headings. Merge them again in Find or edit."
    Set stays = LivePerson(store, staysId)
    Set goes = LivePerson(store, goesId)
    Set keep = Kept(g, MergeGrid(store, staysId, goesId), staysId, goesId)

    target = CB_Schema.ReadId("Amici", FirstWord(keep.GetText("Amicus")))
    If target = 0 Or (target <> stays.Item("AmicusID") And target <> goes.Item("AmicusID")) Then
        failure = CB_Schema.ShowId("Amici", stays.Item("AmicusID"))
        If goes.Item("AmicusID") <> stays.Item("AmicusID") Then failure = failure & " or " & CB_Schema.ShowId("Amici", goes.Item("AmicusID"))
        Fail "Amicus must be " & failure & "."
    End If
    If goes.Item("AmicusID") <> stays.Item("AmicusID") Then
        other = stays.Item("AmicusID")
        If other = target Then other = goes.Item("AmicusID")
        bothAmici = YesNo(keep.GetText(BOTH_AMICI), BOTH_AMICI)
    End If
    email = keep.GetText("Email")
    If Len(keep.GetText("First name") & keep.GetText("Last name") & email) = 0 Then Fail "The person needs a name or an email."
    If Len(email) > 0 And Not CB_Text.IsEmail(email) Then Fail """" & email & """ isn't an email address. Keep one address; the others are kept as earlier emails."
    primary = YesNo(keep.GetText("Main contact"), "Main contact")

    Set changes = New TMMap
    names = Split(FIELD_NAMES, "|")
    labels = Split(FIELD_LABELS, "|")
    For i = 0 To UBound(names)
        changes.Add names(i), keep.GetText(labels(i))
    Next i
    changes.Add "Status", CB_Edit.OneOf(keep.GetText("Status"), CB_Edit.PERSON_STATUSES, "Status")
    changes.Add "IsPrimary", IIf(primary, "yes", "no")
    changes.Add "AmicusID", target
    ' When it was last confirmed, and what an email check found, belong to the address.
    changes.Add "LastConfirmed", ConfirmedOn(stays, goes, email)
    If LCase$(email) <> LCase$(stays.GetText("Email")) Then
        CB_Apply.ChangeEmail stays, email, changes
        If Len(email) > 0 And LCase$(email) = LCase$(goes.GetText("Email")) Then
            names = Split(CHECKED_FIELDS, "|")
            For i = 0 To UBound(names)
                changes.Add names(i), goes.GetText(names(i))
            Next i
        End If
    End If
    changes.Add "PreviousEmails", OtherEmails(stays, goes, email)
    changes.Add "Updated", CB_Schema.Today()

    store.BackUp
    store.BeginChange
    On Error GoTo Failed
    store.Update "People", staysId, changes
    store.Update "People", goesId, CB_Schema.RowOf("Status", "Merged", "MergedInto", staysId, "IsPrimary", "no", "Updated", CB_Schema.Today())
    CB_Merge.PointListings store, goesId, staysId
    If primary Then
        Set people = store.RowsWith("People", "AmicusID", target)
        For i = 1 To people.Count
            If people.Item(i).Item("PersonID") <> staysId And CB_Schema.IsYes(people.Item(i).GetText("IsPrimary")) Then
                store.Update "People", people.Item(i).Item("PersonID"), CB_Schema.RowOf("IsPrimary", "no")
                If people.Item(i).Item("PersonID") <> goesId And people.Item(i).GetText("Status") <> "Merged" Then
                    demoted = demoted & " " & Trim$(CB_Schema.ShowId("People", people.Item(i).Item("PersonID")) & " " & CB_Text.FullName(people.Item(i))) & " is no longer the main contact of " & CB_Schema.ShowId("Amici", target) & "."
                End If
            End If
        Next i
    End If
    CB_Schema.LogChange store, "merge", CB_Schema.ShowId("People", goesId) & " into " & CB_Schema.ShowId("People", staysId), CB_Edit.PersonText(stays) & " | " & CB_Edit.PersonText(goes), CB_Edit.PersonText(store.Find("People", staysId))
    If bothAmici Then CB_Merge.MergeAmici store, other, target
    store.CommitChange
    On Error GoTo 0

    said = CB_Schema.ShowId("People", goesId) & " is now part of " & Trim$(CB_Schema.ShowId("People", staysId) & " " & CB_Text.FullName(changes)) & ", with the case history of both."
    If bothAmici Then
        said = said & " " & CB_Schema.ShowId("Amici", other) & " is now part of " & CB_Schema.ShowId("Amici", target) & "."
    ElseIf other > 0 Then
        If Not HasPeople(store, other) Then said = said & " " & AmicusText(store.Find("Amici", other)) & " has no other contact now."
    End If
    Apply = said & demoted
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure & " Nothing was merged."
End Function

Private Function HasPeople(ByVal store As Object, ByVal amicusId As Long) As Boolean
    Dim people As Collection, i As Long
    Set people = store.RowsWith("People", "AmicusID", amicusId)
    For i = 1 To people.Count
        If people.Item(i).GetText("Status") <> "Merged" Then HasPeople = True
    Next i
End Function
