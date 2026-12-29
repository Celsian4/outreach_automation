Attribute VB_Name = "CB_Propose"
' Compares the rows of a past-amicus sheet with the book and proposes what to do with each.
' Saves nothing. The result is a TMMap: "Rows" (the rows, each with an Action) and "Categories"
' (each category label with the tags it would give).
'
' Actions: New | Match A10023 | Possible A10023 | With row 3 | Category | Decide | Skip
Option Explicit

Public Function Propose(ByVal store As Object, ByVal rows As Collection, ByVal caseId As Long) As TMMap
    Dim out As TMMap, m As CBMatcher, i As Long, row As TMMap, lead As TMMap, seen As TMMap, key As String, threshold As Long
    Dim listed As TMMap, all As Collection, caseDate As String, theCase As TMMap
    threshold = CB_Schema.NumberSetting(store, "match_threshold")
    Set m = New CBMatcher
    m.Load store
    Set seen = New TMMap
    Set listed = New TMMap
    Set all = store.RowsWith("Listings", "CaseID", caseId)
    For i = 1 To all.Count
        If all.Item(i).GetText("Role") = "Listed by us" Then listed.Add all.Item(i).GetText("AmicusID"), all.Item(i)
    Next i
    Set theCase = store.Find("Cases", caseId)
    If theCase Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Propose", "Choose or add the case first."
    caseDate = theCase.GetText("BriefDue")

    For i = 1 To rows.Count
        Set row = rows.Item(i)
        row.Add "Action", ""
        row.Add "Reason", ""
        row.Add "Matched", ""
        row.Add "AmicusKind", ""
        row.Add "Outcome", ""
        row.Add "PastCases", ""
        row.Add "Differences", ""
        row.Add "TakeChanges", ""
        Select Case row.GetText("Kind")
        Case "category"
            row.Add "Action", "Category"
            Set lead = Nothing
        Case "ask"
            row.Add "Action", "Decide"
            row.Add "Reason", "A name alone: type Category if it heads the rows below, or New, Match or Skip if it's an amicus"
            row.Add "AmicusKind", GuessKind(row)
            row.Add "Outcome", "Listed"
            SuggestMatch m, row, threshold
            Set lead = row
        Case "person"
            If lead Is Nothing Then
                row.Add "Action", "Decide"
                row.Add "Reason", "No organization on this row or above it"
            Else
                row.Add "Action", "With row " & lead.GetText("SheetRow")
                ReadFiling row
                CompareContact store, m, row, LeadId(lead), caseDate
            End If
        Case Else
            key = CB_Text.NormalName(row.GetText("Name"))
            row.Add "AmicusKind", GuessKind(row)
            ReadStatus store, row
            ReadFiling row
            If Len(key) > 0 And seen.Exists(key) Then
                Set lead = seen.Item(key)
                row.Add "Action", "With row " & lead.GetText("SheetRow")
            Else
                MatchRow m, row, threshold
                Set lead = row
                If Len(key) > 0 Then seen.Add key, row
            End If
            If listed.Exists(CStr(LeadId(lead))) Then
                If CB_Lists.IsOff(listed.Item(CStr(LeadId(lead)))) Then
                    AddReason row, "was " & CB_Lists.OffText(listed.Item(CStr(LeadId(lead)))) & "; this puts it back"
                Else
                    AddReason row, "already on this case, so its outcome is updated"
                End If
            End If
            CompareContact store, m, row, LeadId(lead), caseDate
        End Select
    Next i
    Set out = New TMMap
    out.Add "Rows", rows
    out.Add "Categories", Categories(store, rows)
    Set Propose = out
End Function

Private Sub AddReason(ByVal row As TMMap, ByVal text As String)
    CB_Import.AppendTo row, "Reason", text
End Sub

' The amicus a row's Action names, or 0.
Public Function ActionId(ByVal action As String) As Long
    If InStr(Trim$(action), " ") > 0 Then ActionId = CB_Schema.ReadId("Amici", Mid$(Trim$(action), InStr(Trim$(action), " ") + 1))
End Function

Private Function LeadId(ByVal lead As TMMap) As Long
    If LCase$(Left$(lead.GetText("Action"), 9)) <> "with row " Then LeadId = ActionId(lead.GetText("Action"))
End Function

Private Sub SetMatch(ByVal m As CBMatcher, ByVal row As TMMap, ByVal word As String, ByVal id As Long, ByVal reason As String)
    row.Add "Action", word & " " & CB_Schema.ShowId("Amici", id)
    row.Add "Matched", m.NameOf(id)
    AddReason row, reason
End Sub

Private Sub MatchRow(ByVal m As CBMatcher, ByVal row As TMMap, ByVal threshold As Long)
    Dim id As Long, ids As Collection, i As Long, similar As TMMap
    If Len(row.GetText("AmicusID")) > 0 Then
        id = CB_Schema.ReadId("Amici", row.GetText("AmicusID"))
        If m.Knows(id) Then
            SetMatch m, row, "Match", m.Resolve(id), "same ID"
        Else
            row.Add "Action", "Decide"
            AddReason row, "The book has no amicus " & row.GetText("AmicusID")
        End If
        Exit Sub
    End If
    Set ids = m.WithName(row.GetText("Name"))
    If ids.Count = 1 Then
        SetMatch m, row, "Match", ids.Item(1), "same name"
        Exit Sub
    ElseIf ids.Count > 1 Then
        SetMatch m, row, "Possible", ids.Item(1), ids.Count & " amici have this name"
        Exit Sub
    End If
    Set ids = m.WithEmail(row.GetText("Email"))
    If ids.Count > 0 Then
        Set similar = m.Alike(row.GetText("Name"), threshold)
        For i = 1 To ids.Count
            If ids.Count = 1 And similar.Exists(CStr(ids.Item(i))) Then
                SetMatch m, row, "Match", ids.Item(i), "same contact email, similar name"
                Exit Sub
            End If
        Next i
        SetMatch m, row, "Possible", ids.Item(1), "same contact email, different name"
        Exit Sub
    End If
    SuggestMatch m, row, threshold
    If Len(row.GetText("Action")) = 0 Then
        If row.GetText("AmicusKind") <> "Individual" Then
            id = m.WithDomain(CB_Text.EmailDomain(row.GetText("Email")))
            If id = 0 Then id = m.WithDomain(CB_Text.SiteDomain(row.GetText("Website")))
        End If
        If id > 0 Then
            SetMatch m, row, "Possible", id, "same web or email domain"
        Else
            row.Add "Action", "New"
        End If
    End If
End Sub

' A similar name: "Possible" for an ordinary row, a hint for one still to be decided.
Private Sub SuggestMatch(ByVal m As CBMatcher, ByVal row As TMMap, ByVal threshold As Long)
    Dim id As Long, score As Long
    id = m.Closest(row.GetText("Name"), threshold, score)
    If id = 0 Then Exit Sub
    If row.GetText("Action") = "Decide" Then
        AddReason row, "The book has " & CB_Schema.ShowId("Amici", id) & " " & m.NameOf(id)
        row.Add "Matched", m.NameOf(id)
    Else
        SetMatch m, row, "Possible", id, "similar name (" & score & "%)"
    End If
End Sub

Private Function GuessKind(ByVal row As TMMap) As String
    Dim name As String
    name = row.GetText("Name")
    GuessKind = "Organization"
    If CB_Text.HasPrefix(name) Then
        GuessKind = "Individual"
    ElseIf Len(row.GetText("Contact")) > 0 Then
        If CB_Text.NormalPerson(name) = CB_Text.NormalPerson(row.GetText("Contact")) Then GuessKind = "Individual"
    End If
End Function

' A short entry such as "No" counts only on its own or before punctuation: "No, too busy", but not
' "No answer".
Public Function IsWhole(ByVal status As String, ByVal entry As String) As Boolean
    Dim after As String
    after = Mid$(Trim$(status), Len(entry) + 1, 1)
    IsWhole = (Len(after) = 0 Or InStr(",.;:-(!", after) > 0) And LCase$(Left$(Trim$(status), Len(entry))) = entry
End Function

' The outcome for a status as written: the Status map's entry, or the longest entry it starts with.
Public Sub ReadStatus(ByVal store As Object, ByVal row As TMMap)
    Dim all As Collection, i As Long, s As String, entry As String, best As Long
    s = CB_Text.PlainWords(row.GetText("Status"))
    row.Add "Outcome", ""
    If Len(s) = 0 Then Exit Sub
    Set all = store.Rows("StatusMap")
    For i = 1 To all.Count
        entry = CB_Text.PlainWords(all.Item(i).GetText("StatusText"))
        If Left$(s & " ", Len(entry) + 1) = entry & " " And Len(entry) > best And (Len(entry) > 3 Or IsWhole(row.GetText("Status"), entry)) Then
            best = Len(entry)
            row.Add "Outcome", all.Item(i).GetText("Outcome")
        End If
    Next i
    If best < Len(s) Then CB_Import.AppendTo row, "Notes", "Status as written: " & row.GetText("Status")
    If best > 0 And best < Len(s) Then AddReason row, "status """ & row.GetText("Status") & """ read as " & row.GetText("Outcome")
    If best = 0 Then
        row.Add "Outcome", "Listed"
        AddReason row, "the status """ & row.GetText("Status") & """ isn't in the Status map"
    End If
End Sub

' The past cases a row's Filing names, for the Review sheet, and a reason to look when some of the
' text isn't a case.
Private Sub ReadFiling(ByVal row As TMMap)
    Dim unread As String
    row.Add "PastCases", CB_Cases.CasesIn(row.GetText("Filing"), unread)
    If Len(unread) > 0 Then AddReason row, "not read as a past case: """ & unread & """"
End Sub

' The book's person this row's contact is: same email and a name that fits, else same name.
' Nothing when new; two people can share an office address.
Public Function FindPerson(ByVal store As Object, ByVal amicusId As Long, ByVal contact As String, ByVal email As String) As TMMap
    Dim people As Collection, i As Long, name As String, p As TMMap, hit As TMMap
    Set FindPerson = Nothing
    Set people = store.RowsWith("People", "AmicusID", amicusId)
    name = CB_Text.NormalPerson(contact)
    For i = 1 To people.Count
        Set p = people.Item(i)
        If p.GetText("Status") <> "Merged" And IsTheirs(p, contact, email, False) Then
            Set FindPerson = p
            Exit Function
        End If
    Next i
    For i = 1 To people.Count
        Set p = people.Item(i)
        If p.GetText("Status") <> "Merged" And Len(name) > 0 And CB_Text.NormalPerson(CB_Text.FullName(p)) = name Then
            Set FindPerson = p
            Exit Function
        End If
    Next i
    ' An address they used to have, and then whoever was merged into someone: a misspelled name in
    ' an old sheet leads to the person it was merged into, and isn't added again.
    For i = 1 To people.Count
        Set p = people.Item(i)
        If p.GetText("Status") <> "Merged" And IsTheirs(p, contact, email, True) Then
            Set FindPerson = p
            Exit Function
        End If
    Next i
    Set hit = MergedInto(store, people, contact, email)
    If hit Is Nothing Then Exit Function
    If hit.Item("AmicusID") = amicusId Then Set FindPerson = hit
End Function

' Whoever the person on the sheet was merged into, or Nothing.
Private Function MergedInto(ByVal store As Object, ByVal people As Collection, ByVal contact As String, ByVal email As String) As TMMap
    Dim i As Long, p As TMMap, hit As TMMap, name As String
    Set MergedInto = Nothing
    name = CB_Text.NormalPerson(contact)
    For i = 1 To people.Count
        Set p = people.Item(i)
        If p.GetText("Status") = "Merged" Then
            If IsTheirs(p, contact, email, True) Or (Len(name) > 0 And CB_Text.NormalPerson(CB_Text.FullName(p)) = name) Then
                Set hit = store.Find("People", CB_People.Survivor(store, p.Item("PersonID")))
                If Not hit Is Nothing Then
                    If hit.GetText("Status") <> "Merged" Then
                        Set MergedInto = hit
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function

' "P10001 Ann Poe of A10001" when the person was merged into someone of another amicus, or "".
' An import then adds them as a new contact of the amicus on the sheet, and Review says so.
Public Function MergedAway(ByVal store As Object, ByVal amicusId As Long, ByVal contact As String, ByVal email As String) As String
    Dim hit As TMMap
    Set hit = MergedInto(store, store.RowsWith("People", "AmicusID", amicusId), contact, email)
    If hit Is Nothing Then Exit Function
    If hit.Item("AmicusID") = amicusId Then Exit Function
    MergedAway = CB_Schema.ShowId("People", hit.Item("PersonID")) & " " & CB_Text.FullName(hit) & " of " & CB_Schema.ShowId("Amici", hit.Item("AmicusID"))
End Function

' The address is the person's (with earlier, also one they had before), and the names don't say otherwise.
Private Function IsTheirs(ByVal p As TMMap, ByVal contact As String, ByVal email As String, ByVal earlier As Boolean) As Boolean
    If Len(email) = 0 Then Exit Function
    If LCase$(p.GetText("Email")) <> LCase$(email) Then
        If Not earlier Then Exit Function
        If Not CB_Apply.IsEarlier(p, email) Then Exit Function
    End If
    IsTheirs = CB_Text.SamePerson(contact, CB_Text.FullName(p))
End Function

' What the sheet says about a known contact that the book doesn't. An older case's details
' aren't taken over newer ones unless you say so.
Private Sub CompareContact(ByVal store As Object, ByVal m As CBMatcher, ByVal row As TMMap, ByVal amicusId As Long, ByVal caseDate As String)
    Dim p As TMMap, d As String
    If amicusId = 0 Or Len(row.GetText("Contact") & row.GetText("Email")) = 0 Then Exit Sub
    Set p = FindPerson(store, m.Resolve(amicusId), row.GetText("Contact"), row.GetText("Email"))
    If p Is Nothing Then
        row.Add "Differences", "New contact"
        If Len(row.GetText("Email")) > 0 Then Set p = FindPerson(store, m.Resolve(amicusId), "", row.GetText("Email"))
        If Not p Is Nothing Then row.Add "Differences", "New contact (that email is also " & CB_Text.FullName(p) & "'s)"
        d = MergedAway(store, m.Resolve(amicusId), row.GetText("Contact"), row.GetText("Email"))
        If Len(d) > 0 Then row.Add "Differences", "New contact (merged earlier into " & d & ")"
        Exit Sub
    End If
    If CB_Apply.IsEarlier(p, row.GetText("Email")) Then AddReason row, row.GetText("Email") & " is an earlier address of " & Trim$(CB_Schema.ShowId("People", p.Item("PersonID")) & " " & CB_Text.FullName(p))
    If Not CB_Apply.IsEarlier(p, row.GetText("Email")) Then d = Difference("Email", p.GetText("Email"), row.GetText("Email"))
    d = d & _
        Difference("Role", p.GetText("Title"), row.GetText("Role")) & _
        Difference("Phone", p.GetText("Phone"), row.GetText("Phone"))
    If Len(d) = 0 Then Exit Sub
    row.Add "Differences", Left$(d, Len(d) - 2)
    row.Add "TakeChanges", "yes"
    If Len(caseDate) = 0 And Len(p.GetText("LastConfirmed")) > 0 Then
        row.Add "TakeChanges", "no"
        AddReason row, "this contact was confirmed on " & p.GetText("LastConfirmed") & " and this case has no BriefDue date"
    ElseIf Len(caseDate) > 0 And p.GetText("LastConfirmed") > caseDate Then
        row.Add "TakeChanges", "no"
        AddReason row, "this contact was confirmed later than this case"
    End If
End Sub

Private Function Difference(ByVal what As String, ByVal old As String, ByVal given As String) As String
    If Len(given) = 0 Or LCase$(old) = LCase$(given) Then Exit Function
    If Len(old) = 0 Then old = "(blank)"
    Difference = what & ": " & old & " to " & given & "; "
End Function

' ---------------------------------------------------------------- categories

' Each label once: Label, Tags (names, ";" apart), Known (yes/no), Remember (yes/no).
Private Function Categories(ByVal store As Object, ByVal rows As Collection) As Collection
    Dim out As Collection, seen As TMMap, i As Long, label As String, c As TMMap, map As TMMap, all As Collection, tags As TMMap, key As String
    Set out = New Collection
    Set seen = New TMMap
    Set map = New TMMap
    Set tags = New TMMap
    Set all = store.Rows("Tags")
    For i = 1 To all.Count
        tags.Add all.Item(i).GetText("TagID"), all.Item(i).GetText("TagName")
    Next i
    Set all = store.Rows("CategoryMap")
    For i = 1 To all.Count
        map.Add CB_Text.PlainWords(all.Item(i).GetText("Label")), all.Item(i)
    Next i
    For i = 1 To rows.Count
        If rows.Item(i).GetText("Kind") = "category" Or rows.Item(i).GetText("Kind") = "ask" Then
            label = rows.Item(i).GetText("Name")
            key = CB_Text.PlainWords(label)
            If Not seen.Exists(key) Then
                seen.Add key, True
                Set c = CB_Schema.RowOf("Label", label, "Tags", "", "Known", "no", "Remember", "yes")
                If map.Exists(key) Then
                    c.Add "Known", "yes"
                    If Not CB_Schema.IsYes(map.Item(key).GetText("IgnoreLabel")) Then
                        c.Add "Tags", TagNames(tags, map.Item(key).GetText("TagIDs"))
                    End If
                Else
                    c.Add "Tags", ClosestTag(tags, label)
                End If
                If rows.Item(i).GetText("Kind") = "category" Or c.GetText("Known") = "no" Then out.Add c
            End If
        End If
    Next i
    Set Categories = out
End Function

Public Function TagNames(ByVal tags As TMMap, ByVal ids As String) As String
    Dim list As Collection, i As Long, out As String
    Set list = CB_Import.Parts(ids)
    For i = 1 To list.Count
        If tags.Exists(list.Item(i)) Then
            If Len(out) > 0 Then out = out & "; "
            out = out & tags.GetText(list.Item(i))
        End If
    Next i
    TagNames = out
End Function

' An existing tag that reads almost like the label, else the label itself as a new tag.
Public Function ClosestTag(ByVal tags As TMMap, ByVal label As String) As String
    Dim ids As Collection, i As Long, score As Long, best As Long
    ClosestTag = label
    best = 74
    Set ids = tags.Keys()
    For i = 1 To ids.Count
        score = CB_Text.Similarity(label, tags.GetText(ids.Item(i)))
        If score > best Then
            best = score
            ClosestTag = tags.GetText(ids.Item(i))
        End If
    Next i
End Function
