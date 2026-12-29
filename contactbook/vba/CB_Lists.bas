Attribute VB_Name = "CB_Lists"
' A case's outreach list: built from its rules, kept in the case's listings (OnList, Picked,
' ExtraContacts, Category, Outcome), and shown on the List sheet to edit.
' Rules are rows of RuleKind and RuleValue, applied in order.
Option Explicit

Public Const RULE_KINDS As String = "Include tag|Include tag (all of)|Include amicus|Include past outcome|Exclude tag|Exclude amicus"
Public Const TAGGED As String = "in cases tagged "
Public Const NOBODY As String = "none"          ' Picked, when the person chose no contact
Private Const OFF_NOTE As String = "Taken off this list on "
Private Const FIXED_COLUMNS As Long = 9
Private Const NO_GROUP As String = "Uncategorized"

Private mAvoid As TMMap       ' addresses of amici marked Do not contact, while a list is built

' Rows of table by the text in column, each a Collection.
Public Function Grouped(ByVal store As Object, ByVal table As String, ByVal column As String) As TMMap
    Dim out As TMMap, all As Collection, i As Long, group As Collection, key As String
    Set out = New TMMap
    Set all = store.Rows(table)
    For i = 1 To all.Count
        key = all.Item(i).GetText(column)
        If Not out.Exists(key) Then
            Set group = New Collection
            out.Add key, group
        End If
        Set group = out.Item(key)
        group.Add all.Item(i)
    Next i
    Set Grouped = out
End Function

Private Function GroupOf(ByVal map As TMMap, ByVal key As String) As Collection
    If map.Exists(key) Then
        Set GroupOf = map.Item(key)
    Else
        Set GroupOf = New Collection
    End If
End Function

Private Sub Complain(ByVal n As Long, ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "Rule " & n & ": " & text
End Sub

' ---------------------------------------------------------------- rules to amici

' Email (lower case) -> the amicus marked Do not contact it belongs to.
Private Function AddressesToAvoid(ByVal amici As Collection, ByVal people As TMMap) As TMMap
    Dim out As TMMap, i As Long, j As Long, group As Collection
    Set out = New TMMap
    For i = 1 To amici.Count
        If amici.Item(i).GetText("Status") = "Do not contact" Then
            Set group = GroupOf(people, amici.Item(i).GetText("AmicusID"))
            For j = 1 To group.Count
                If Len(group.Item(j).GetText("Email")) > 0 Then out.Add LCase$(group.Item(j).GetText("Email")), amici.Item(i).GetText("AmicusName")
            Next j
        End If
    Next i
    Set AddressesToAvoid = out
End Function

' What building and reading a list look up again and again: TagLinks, People and Listings by
' amicus ID, TagNames, Amici.
Private Function Lookups(ByVal store As Object) As TMMap
    Dim out As TMMap, names As TMMap, all As Collection, i As Long
    Set out = New TMMap
    out.Add "TagLinks", Grouped(store, "AmicusTags", "AmicusID")
    out.Add "People", Grouped(store, "People", "AmicusID")
    out.Add "Listings", Grouped(store, "Listings", "AmicusID")
    out.Add "Amici", store.Rows("Amici")
    Set names = New TMMap
    Set all = store.Rows("Tags")
    For i = 1 To all.Count
        names.Add all.Item(i).GetText("TagID"), all.Item(i).GetText("TagName")
    Next i
    out.Add "TagNames", names
    Set mAvoid = AddressesToAvoid(out.Item("Amici"), out.Item("People"))
    Set Lookups = out
End Function

Private Function IsBlocked(ByVal a As TMMap) As Boolean
    IsBlocked = InStr("|Do not contact|Defunct|Merged|", "|" & a.GetText("Status") & "|") > 0
End Function

' The case's own listing among an amicus's listings, or Nothing.
Private Function OnCase(ByVal mine As Collection, ByVal caseId As Long) As TMMap
    Dim i As Long
    Set OnCase = Nothing
    For i = 1 To mine.Count
        If mine.Item(i).Item("CaseID") = caseId And mine.Item(i).GetText("Role") = "Listed by us" Then
            Set OnCase = mine.Item(i)
            Exit Function
        End If
    Next i
End Function

Public Function IsOff(ByVal l As TMMap) As Boolean
    IsOff = (l.GetText("OnList") = "no")
End Function

' Every amicus the rules match, and every one already on the case's list with its saved picks.
' Rows (one per amicus: AmicusID, Name, Category, Tags, Record, Progress, Flags, ExtraContacts,
' People, Ticked, OnList) and LeftOut (a line for each reason). Saves nothing.
Public Function BuildList(ByVal store As Object, ByVal rules As Collection, ByVal caseId As Long) As TMMap
    Dim chosen As TMMap, i As Long, a As TMMap, out As Collection, result As TMMap, key As String, look As TMMap, all As Collection, l As TMMap
    Dim blocked As TMMap, lines As Collection, listings As TMMap
    If store.Find("Cases", caseId) Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "Choose or add the case first."
    Set look = Lookups(store)
    Set all = look.Item("Amici")
    Set listings = look.Item("Listings")
    Set chosen = New TMMap
    For i = 1 To rules.Count
        ApplyRule store, rules.Item(i), i, all, look.Item("TagLinks"), listings, chosen
    Next i
    For i = 1 To all.Count
        key = all.Item(i).GetText("AmicusID")
        Set l = OnCase(GroupOf(listings, key), caseId)
        If Not l Is Nothing Then
            If Not IsOff(l) Then chosen.Add key, True
        End If
    Next i
    If rules.Count = 0 And chosen.Count = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "This case has no list rules yet, and nothing on its list. Add at least one Include rule."

    Set out = New Collection
    Set blocked = New TMMap
    For i = 1 To all.Count
        Set a = all.Item(i)
        If chosen.Exists(a.GetText("AmicusID")) Then
            If IsBlocked(a) Then
                NoteBlocked blocked, a
            Else
                out.Add ListRow(store, a, look, caseId)
            End If
        End If
    Next i
    Set lines = New Collection
    For i = 1 To blocked.Count
        lines.Add blocked.KeyAt(i) & ": " & blocked.Item(blocked.KeyAt(i))
    Next i
    MarkEmailChecks store, out, look.Item("People")
    Set result = New TMMap
    result.Add "Rows", out
    result.Add "LeftOut", lines
    Set BuildList = result
End Function

' The case's list as saved, in ID order. Each entry has Amicus (row), People (who to write to, in
' order), Mode (cc or separate), Category, Outcome, ListingID and Problems (why a saved pick is
' missing from People). An amicus that may not be contacted is never on it.
Public Function SavedList(ByVal store As Object, ByVal caseId As Long) As Collection
    Dim out As Collection, look As TMMap, all As Collection, i As Long, l As TMMap, e As TMMap, picks As TMMap, level As String, key As String
    level = LCase$(CB_Schema.Setting(store, "email_check_level"))
    Set look = Lookups(store)
    Set all = look.Item("Amici")
    Set out = New Collection
    For i = 1 To all.Count
        key = all.Item(i).GetText("AmicusID")
        Set l = OnCase(GroupOf(look.Item("Listings"), key), caseId)
        If Not l Is Nothing And Not IsBlocked(all.Item(i)) Then
            If Not IsOff(l) Then
                Set picks = Chosen(l, GroupOf(look.Item("People"), key), level)
                Set e = New TMMap
                e.Add "Amicus", all.Item(i)
                e.Add "People", picks.Item("People")
                e.Add "Problems", picks.GetText("Problems")
                e.Add "Mode", ModeOf(store, l.GetText("ExtraContacts"))
                e.Add "Category", l.GetText("Category")
                e.Add "Outcome", l.GetText("Outcome")
                e.Add "ListingID", l.Item("ListingID")
                out.Add e
            End If
        End If
    Next i
    Set SavedList = out
End Function

Private Function ModeOf(ByVal store As Object, ByVal text As String) As String
    ModeOf = LCase$(text)
    If Len(ModeOf) = 0 Then ModeOf = LCase$(CB_Schema.Setting(store, "extra_contacts"))
End Function

Private Sub NoteBlocked(ByVal blocked As TMMap, ByVal a As TMMap)
    Dim text As String, status As String
    status = a.GetText("Status")
    text = CB_Schema.ShowId("Amici", a.Item("AmicusID")) & " " & a.GetText("AmicusName")
    If status = "Do not contact" And Len(a.GetText("DncReason")) > 0 Then text = text & " (" & a.GetText("DncReason") & ")"
    If blocked.Exists(status) Then text = blocked.GetText(status) & "; " & text
    blocked.Add status, text
End Sub

Private Sub ApplyRule(ByVal store As Object, ByVal rule As TMMap, ByVal n As Long, ByVal amici As Collection, ByVal tagLinks As TMMap, ByVal listings As TMMap, ByVal chosen As TMMap)
    Dim kind As String, value As String, i As Long, key As String, wanted As TMMap, hit As Boolean, include As Boolean
    Dim outcomes As TMMap, cases As TMMap
    kind = LCase$(Trim$(rule.GetText("RuleKind")))
    value = Trim$(rule.GetText("RuleValue"))
    If Len(value) = 0 Then Complain n, "it needs a value."
    include = (Left$(kind, 7) = "include")
    Select Case kind
    Case "include tag", "include tag (all of)", "exclude tag"
        Set wanted = TagsNamed(store, value, n)
    Case "include amicus", "exclude amicus"
        Set wanted = AmiciNamed(store, value, n)
    Case "include past outcome"
        Set outcomes = New TMMap
        Set cases = New TMMap
        ReadPast store, value, n, outcomes, cases
    Case Else
        Complain n, "there is no rule """ & rule.GetText("RuleKind") & """. Use one of: " & Replace(RULE_KINDS, "|", ", ") & "."
    End Select
    For i = 1 To amici.Count
        key = amici.Item(i).GetText("AmicusID")
        Select Case kind
        Case "include tag", "exclude tag"
            hit = TagHits(GroupOf(tagLinks, key), wanted) > 0
        Case "include tag (all of)"
            hit = TagHits(GroupOf(tagLinks, key), wanted) = wanted.Count
        Case "include past outcome"
            hit = HasOutcome(GroupOf(listings, key), outcomes, cases)
        Case Else
            hit = wanted.Exists(key)
        End Select
        If hit And include Then
            chosen.Add key, True
        ElseIf hit And chosen.Exists(key) Then
            chosen.Remove key
        End If
    Next i
End Sub

Private Function TagsNamed(ByVal store As Object, ByVal names As String, ByVal n As Long) As TMMap
    Dim list As Collection, i As Long, found As Collection, out As TMMap
    Set out = New TMMap
    Set list = CB_Import.Parts(names)
    For i = 1 To list.Count
        Set found = store.RowsWith("Tags", "TagName", list.Item(i))
        If found.Count = 0 Then Complain n, "the book has no tag """ & list.Item(i) & """."
        out.Add found.Item(1).GetText("TagID"), True
    Next i
    Set TagsNamed = out
End Function

' IDs, or exact names. An ID that was merged away stands for the amicus it was merged into.
Private Function AmiciNamed(ByVal store As Object, ByVal names As String, ByVal n As Long) As TMMap
    Dim list As Collection, i As Long, id As Long, out As TMMap, found As Collection
    Set out = New TMMap
    Set list = CB_Import.Parts(names)
    For i = 1 To list.Count
        id = CB_Schema.ReadId("Amici", list.Item(i))
        If id = 0 Then
            Set found = store.RowsWith("Amici", "AmicusName", list.Item(i))
            If found.Count = 1 Then id = found.Item(1).Item("AmicusID")
            If found.Count > 1 Then Complain n, "more than one amicus is called """ & list.Item(i) & """. Use the ID, such as A10023."
        ElseIf store.Find("Amici", id) Is Nothing Then
            id = 0
        End If
        If id = 0 Then Complain n, "the book has no amicus """ & list.Item(i) & """."
        out.Add CStr(CB_Merge.Survivor(store, id)), True
    Next i
    Set AmiciNamed = out
End Function

Private Function TagHits(ByVal links As Collection, ByVal wanted As TMMap) As Long
    Dim i As Long, seen As TMMap
    Set seen = New TMMap
    For i = 1 To links.Count
        If wanted.Exists(links.Item(i).GetText("TagID")) Then seen.Add links.Item(i).GetText("TagID"), True
    Next i
    TagHits = seen.Count
End Function

' "Signed", "Signed; Interested" or "Signed, in cases tagged Privacy; Press".
Private Sub ReadPast(ByVal store As Object, ByVal value As String, ByVal n As Long, ByVal outcomes As TMMap, ByVal cases As TMMap)
    Dim p As Long, list As Collection, i As Long, tags As Collection, all As Collection, j As Long, t As Long, topics As Collection
    p = InStr(LCase$(value), TAGGED)
    Set tags = New Collection
    If p > 0 Then
        Set tags = CB_Import.Parts(Mid$(value, p + Len(TAGGED)))
        value = Trim$(Left$(value, p - 1))
        If Right$(value, 1) = "," Then value = Left$(value, Len(value) - 1)
    End If
    Set list = CB_Import.Parts(value)
    For i = 1 To list.Count
        If CB_Merge.OutcomeRank(ProperOutcome(list.Item(i))) = 0 Then
            Complain n, "there is no outcome """ & list.Item(i) & """. Use " & CB_Merge.OutcomeNames() & "."
        End If
        outcomes.Add ProperOutcome(list.Item(i)), True
    Next i
    If outcomes.Count = 0 Then Complain n, "it needs an outcome, such as Signed."
    Set all = store.Rows("Cases")
    For i = 1 To all.Count
        If tags.Count = 0 Then
            cases.Add all.Item(i).GetText("CaseID"), True
        Else
            Set topics = CB_Import.Parts(all.Item(i).GetText("TopicTags"))
            For j = 1 To topics.Count
                For t = 1 To tags.Count
                    If LCase$(topics.Item(j)) = LCase$(tags.Item(t)) Then cases.Add all.Item(i).GetText("CaseID"), True
                Next t
            Next j
        End If
    Next i
    If tags.Count > 0 And cases.Count = 0 Then Complain n, "no case in the book has that topic tag."
End Sub

Public Function ProperOutcome(ByVal s As String) As String
    ProperOutcome = UCase$(Left$(s, 1)) & LCase$(Mid$(s, 2))
End Function

Private Function HasOutcome(ByVal listings As Collection, ByVal outcomes As TMMap, ByVal cases As TMMap) As Boolean
    Dim i As Long
    For i = 1 To listings.Count
        If listings.Item(i).GetText("Role") = "Listed by us" And outcomes.Exists(listings.Item(i).GetText("Outcome")) _
           And Not (IsOff(listings.Item(i)) And listings.Item(i).GetText("Outcome") = "Listed") Then
            If cases.Exists(listings.Item(i).GetText("CaseID")) Then HasOutcome = True
        End If
    Next i
End Function

' ---------------------------------------------------------------- one amicus on the list

Private Function ListRow(ByVal store As Object, ByVal a As TMMap, ByVal look As TMMap, ByVal caseId As Long) As TMMap
    Dim row As TMMap, links As Collection, i As Long, key As String, mine As Collection, l As TMMap, picks As TMMap, ticked As TMMap, group As Collection, contacts As Collection, level As String, usable As Long
    key = a.GetText("AmicusID")
    level = LCase$(CB_Schema.Setting(store, "email_check_level"))
    Set row = CB_Schema.RowOf("AmicusID", a.Item("AmicusID"), "Name", a.GetText("AmicusName"), "Tags", "", "Flags", "")
    Set links = GroupOf(look.Item("TagLinks"), key)
    For i = 1 To links.Count
        CB_Import.AppendTo row, "Tags", look.Item("TagNames").GetText(links.Item(i).GetText("TagID"))
    Next i
    Set mine = GroupOf(look.Item("Listings"), key)
    row.Add "Record", CB_Reports.RecordText(CB_Reports.RecordOf(mine))
    Set l = OnCase(mine, caseId)
    row.Add "OnList", "x"
    If Not l Is Nothing Then
        row.Add "Category", l.GetText("Category")
        row.Add "Progress", l.GetText("Outcome")
        row.Add "ExtraContacts", l.GetText("ExtraContacts")
        If IsOff(l) Then
            row.Add "OnList", ""
            CB_Import.AppendTo row, "Flags", OffText(l)
        End If
    End If

    Set group = GroupOf(look.Item("People"), key)
    Set picks = Chosen(l, group, level)
    Set ticked = New TMMap
    Set contacts = New Collection
    For i = 1 To picks.Item("People").Count
        ticked.Add picks.Item("People").Item(i).GetText("PersonID"), True
        contacts.Add picks.Item("People").Item(i)
    Next i
    For i = 1 To group.Count                      ' then the primary contact, then the others
        If CB_Schema.IsYes(group.Item(i).GetText("IsPrimary")) And CanBeListed(group.Item(i)) And Not ticked.Exists(group.Item(i).GetText("PersonID")) Then contacts.Add group.Item(i)
    Next i
    For i = 1 To group.Count
        If Not CB_Schema.IsYes(group.Item(i).GetText("IsPrimary")) And CanBeListed(group.Item(i)) And Not ticked.Exists(group.Item(i).GetText("PersonID")) Then contacts.Add group.Item(i)
    Next i
    For i = 1 To contacts.Count
        If CanWriteTo(contacts.Item(i), level) Then usable = usable + 1
        NoteContact store, row, contacts.Item(i), level
    Next i
    If Len(picks.GetText("Problems")) > 0 Then CB_Import.AppendTo row, "Flags", picks.GetText("Problems")
    If usable = 0 Then
        CB_Import.AppendTo row, "Flags", "no usable contact"
    ElseIf ticked.Count = 0 Then
        CB_Import.AppendTo row, "Flags", IIf(picks.Item("Saved"), "nobody picked", "pick a contact")
    End If
    row.Add "People", contacts
    row.Add "Ticked", ticked
    Set ListRow = row
End Function

' Who to write to at an amicus: the saved picks in their order, else whoever the case lists, else
' the usual contact. People, Problems, and Saved (the person chose, even if it was nobody).
Private Function Chosen(ByVal l As TMMap, ByVal group As Collection, ByVal level As String) As TMMap
    Dim out As TMMap, people As Collection, ids As Collection, i As Long, p As TMMap, saved As Boolean, picked As String, why As String
    Set out = New TMMap
    Set people = New Collection
    If Not l Is Nothing Then picked = l.GetText("Picked")
    saved = (Len(picked) > 0)
    If saved And picked <> NOBODY Then
        Set ids = CB_Import.Parts(picked)
        For i = 1 To ids.Count
            Set p = PersonIn(group, ids.Item(i))
            If p Is Nothing Then
                CB_Import.AppendTo out, "Problems", CB_Schema.ShowId("People", CLng(ids.Item(i))) & " isn't a contact here any more"
            Else
                why = WhyNot(p, level)
                If Len(why) = 0 Then
                    people.Add p
                Else
                    CB_Import.AppendTo out, "Problems", ContactName(p) & " " & why
                End If
            End If
        Next i
    ElseIf Not saved Then
        If Not l Is Nothing Then
            Set ids = CB_Import.Parts(l.GetText("PersonIDs"))
            For i = 1 To ids.Count
                Set p = PersonIn(group, ids.Item(i))
                If Not p Is Nothing Then
                    If CanWriteTo(p, level) Then people.Add p
                End If
            Next i
        End If
        If people.Count = 0 Then
            Set p = UsualContact(group, level)
            If Not p Is Nothing Then people.Add p
        End If
    End If
    out.Add "People", people
    out.Add "Saved", saved
    Set Chosen = out
End Function

Private Function PersonIn(ByVal group As Collection, ByVal id As String) As TMMap
    Dim i As Long
    Set PersonIn = Nothing
    For i = 1 To group.Count
        If group.Item(i).GetText("PersonID") = id Then Set PersonIn = group.Item(i)
    Next i
End Function

' The primary contact, or the only one who can be written to; Nothing when the person must pick.
Private Function UsualContact(ByVal group As Collection, ByVal level As String) As TMMap
    Dim i As Long, usable As Long, last As TMMap
    Set UsualContact = Nothing
    For i = 1 To group.Count
        If CanWriteTo(group.Item(i), level) Then
            If CB_Schema.IsYes(group.Item(i).GetText("IsPrimary")) Then
                Set UsualContact = group.Item(i)
                Exit Function
            End If
            usable = usable + 1
            Set last = group.Item(i)
        End If
    Next i
    If usable = 1 Then Set UsualContact = last
End Function

Private Function CanWriteTo(ByVal p As TMMap, ByVal level As String) As Boolean
    CanWriteTo = (Len(WhyNot(p, level)) = 0 And Not mAvoid.Exists(LCase$(p.GetText("Email"))))
End Function

' "taken off this list on 2026-12-28", from the note TakeOff left.
Public Function OffText(ByVal l As TMMap) As String
    Dim p As Long
    OffText = "taken off this list"
    p = InStrRev(l.GetText("Notes"), OFF_NOTE)
    If p > 0 Then OffText = OffText & " on " & Mid$(l.GetText("Notes"), p + Len(OFF_NOTE), 10)
End Function

' Left, bounced, historical and merged people aren't shown on a list at all.
Private Function CanBeListed(ByVal p As TMMap) As Boolean
    CanBeListed = (p.GetText("Status") = "Current" Or p.GetText("Status") = "")
End Function

' Why this person can't be written to, or "".
Public Function WhyNot(ByVal p As TMMap, ByVal level As String) As String
    If Not CanBeListed(p) Then
        WhyNot = "is marked " & p.GetText("Status")
    ElseIf Len(p.GetText("Email")) = 0 Then
        WhyNot = "has no email"
    ElseIf Not CB_Text.IsEmail(p.GetText("Email")) Then
        WhyNot = "has a mistyped email: " & p.GetText("Email")
    ElseIf level = "block" And LCase$(p.GetText("EmailStatus")) = "invalid" Then
        WhyNot = "has an email the check found invalid"
    End If
End Function

Private Sub NoteContact(ByVal store As Object, ByVal row As TMMap, ByVal p As TMMap, ByVal level As String)
    Dim who As String, days As Long
    who = ContactName(p)
    If mAvoid.Exists(LCase$(p.GetText("Email"))) Then CB_Import.AppendTo row, "Flags", who & ": same email as " & mAvoid.GetText(LCase$(p.GetText("Email"))) & ", marked Do not contact"
    If Len(p.GetText("Email")) > 0 And Not CB_Text.IsEmail(p.GetText("Email")) Then CB_Import.AppendTo row, "Flags", who & ": mistyped email"
    If level <> "off" And LCase$(p.GetText("EmailStatus")) = "invalid" Then CB_Import.AppendTo row, "Flags", who & ": email checked and invalid"
    If Len(p.GetText("LastConfirmed")) > 0 Then
        days = CB_Schema.DaysSince(p.GetText("LastConfirmed"))
        If days > CB_Schema.NumberSetting(store, "stale_contact_days") Then
            CB_Import.AppendTo row, "Flags", who & ": last confirmed " & p.GetText("LastConfirmed")
        End If
    End If
End Sub

' Once any address in the book has been checked, the ones that weren't are worth pointing out.
Private Sub MarkEmailChecks(ByVal store As Object, ByVal rows As Collection, ByVal people As TMMap)
    Dim i As Long, j As Long, group As Collection, anyChecked As Boolean, p As TMMap, days As Long, limit As Long
    If LCase$(CB_Schema.Setting(store, "email_check_level")) = "off" Then Exit Sub
    For i = 1 To people.Count
        Set group = people.Item(people.KeyAt(i))
        For j = 1 To group.Count
            If Len(group.Item(j).GetText("EmailChecked")) > 0 Then anyChecked = True
        Next j
    Next i
    If Not anyChecked Then Exit Sub
    limit = CB_Schema.NumberSetting(store, "email_check_days")
    For i = 1 To rows.Count
        Set group = rows.Item(i).Item("People")
        For j = 1 To group.Count
            Set p = group.Item(j)
            If Len(p.GetText("Email")) > 0 Then
                days = CB_Schema.DaysSince(p.GetText("EmailChecked"))
                If Len(p.GetText("EmailChecked")) = 0 Then
                    CB_Import.AppendTo rows.Item(i), "Flags", ContactName(p) & ": email not checked"
                ElseIf days > limit Then
                    CB_Import.AppendTo rows.Item(i), "Flags", ContactName(p) & ": email last checked " & p.GetText("EmailChecked")
                End If
            End If
        Next j
    Next i
End Sub

Private Function ContactName(ByVal p As TMMap) As String
    ContactName = CB_Text.FullName(p)
    If Len(ContactName) = 0 Then ContactName = p.GetText("Email")
    If Len(ContactName) = 0 Then ContactName = CB_Schema.ShowId("People", p.Item("PersonID"))
End Function

' ---------------------------------------------------------------- the List sheet

Public Function ListGrid(ByVal list As TMMap) As CBGrid
    Dim g As CBGrid, rows As Collection, i As Long, j As Long, most As Long, people As Collection, cells() As String, row As TMMap, ticked As TMMap, p As TMMap, names As Variant
    Set rows = list.Item("Rows")
    For i = 1 To rows.Count
        Set people = rows.Item(i).Item("People")
        If people.Count > most Then most = people.Count
    Next i
    ReDim cells(0 To FIXED_COLUMNS - 1 + 2 * most)
    Set g = New CBGrid
    g.Init UBound(cells) + 1
    names = Array("On list", "Amicus ID", "Name", "Category", "Tags", "Track record", "Progress", "Flags", "Extra contacts")
    For j = 0 To UBound(names)
        cells(j) = names(j)
    Next j
    For j = 1 To most
        cells(FIXED_COLUMNS + 2 * j - 2) = "Use " & j
        cells(FIXED_COLUMNS + 2 * j - 1) = "Contact " & j
    Next j
    g.AddRow cells
    For i = 1 To rows.Count
        Set row = rows.Item(i)
        ReDim cells(0 To FIXED_COLUMNS - 1 + 2 * most)
        cells(0) = row.GetText("OnList")
        cells(1) = CB_Schema.ShowId("Amici", row.Item("AmicusID"))
        cells(2) = row.GetText("Name")
        cells(3) = row.GetText("Category")
        cells(4) = row.GetText("Tags")
        cells(5) = row.GetText("Record")
        cells(6) = row.GetText("Progress")
        cells(7) = row.GetText("Flags")
        cells(8) = row.GetText("ExtraContacts")
        Set people = row.Item("People")
        Set ticked = row.Item("Ticked")
        For j = 1 To people.Count
            Set p = people.Item(j)
            If ticked.Exists(p.GetText("PersonID")) Then cells(FIXED_COLUMNS + 2 * j - 2) = "x"
            cells(FIXED_COLUMNS + 2 * j - 1) = ContactCell(p)
        Next j
        g.AddRow cells
    Next i
    Set ListGrid = g
End Function

Private Function ContactCell(ByVal p As TMMap) As String
    ContactCell = CB_Schema.ShowId("People", p.Item("PersonID")) & " " & CB_Text.FullName(p)
    If Len(p.GetText("Title")) > 0 Then ContactCell = ContactCell & " (" & p.GetText("Title") & ")"
    ContactCell = Trim$(ContactCell) & " " & IIf(Len(p.GetText("Email")) > 0, p.GetText("Email"), "no email")
End Function

Private Sub BadRow(ByVal r As Long, ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": " & text
End Sub

Private Function IsNo(ByVal text As String) As Boolean
    IsNo = (Len(text) = 0 Or LCase$(text) = "no")
End Function

' The List sheet, checked against the book as it is now. Entries: for each amicus with an x under
' On list, Amicus (row), People (ticked, in the sheet's order), Mode, ExtraContacts, Category and
' Outcome (blank = as it was). Off: the IDs of those without one.
Public Function ReadList(ByVal store As Object, ByVal g As CBGrid) As TMMap
    Dim entries As Collection, off As Collection, r As Long, id As Long, a As TMMap, e As TMMap, seen As TMMap, out As TMMap, level As String, outcome As String, names As Variant, i As Long
    level = LCase$(CB_Schema.Setting(store, "email_check_level"))
    names = Array("On list", "Amicus ID", "Category", "Progress", "Extra contacts")
    For i = 0 To UBound(names)
        If g.ColumnOf(names(i)) = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "The List sheet has lost its " & names(i) & " heading. Press Show list to make it again."
    Next i
    Set entries = New Collection
    Set off = New Collection
    Set seen = New TMMap
    For r = 2 To g.RowCount()
        If Len(g.Under(r, "Amicus ID")) > 0 Then
            id = CB_Schema.ReadId("Amici", g.Under(r, "Amicus ID"))
            Set a = Nothing
            If id > 0 Then Set a = store.Find("Amici", id)
            If a Is Nothing Then BadRow r, "the book has no amicus " & g.Under(r, "Amicus ID") & "."
            If seen.Exists(CStr(id)) Then BadRow r, g.Under(r, "Amicus ID") & " is on the list twice."
            seen.Add CStr(id), True
            If IsNo(g.Under(r, "On list")) Then
                off.Add id
            Else
                If Not CB_Schema.IsYes(g.Under(r, "On list")) Then BadRow r, "On list must be x or blank, not """ & g.Under(r, "On list") & """."
                If IsBlocked(a) Then BadRow r, a.GetText("AmicusName") & " is now marked " & a.GetText("Status") & ". Clear its On list cell, or press Show list."
                Set e = New TMMap
                e.Add "Amicus", a
                e.Add "ExtraContacts", LCase$(g.Under(r, "Extra contacts"))
                e.Add "Mode", ModeOf(store, g.Under(r, "Extra contacts"))
                If e.GetText("Mode") <> "cc" And e.GetText("Mode") <> "separate" Then BadRow r, "Extra contacts must be cc or separate, not """ & e.GetText("Mode") & """."
                outcome = ProperOutcome(g.Under(r, "Progress"))
                If Len(outcome) > 0 And CB_Merge.OutcomeRank(outcome) = 0 Then BadRow r, "there is no outcome """ & g.Under(r, "Progress") & """. Under Progress use " & CB_Merge.OutcomeNames() & "."
                e.Add "Outcome", outcome
                e.Add "Category", g.Under(r, "Category")
                e.Add "People", TickedOn(store, g, r, a, level)
                entries.Add e
            End If
        End If
    Next r
    Set out = New TMMap
    out.Add "Entries", entries
    out.Add "Off", off
    Set ReadList = out
End Function

Private Function TickedOn(ByVal store As Object, ByVal g As CBGrid, ByVal r As Long, ByVal a As TMMap, ByVal level As String) As Collection
    Dim people As Collection, j As Long, tick As String, cell As String, p As TMMap, id As Long, why As String
    Set people = New Collection
    j = 1
    Do While g.ColumnOf("Use " & j) > 0
        tick = g.Under(r, "Use " & j)
        If Not IsNo(tick) Then
            If Not CB_Schema.IsYes(tick) Then BadRow r, "type x under Use " & j & " to pick the contact, or leave it blank."
            cell = g.Under(r, "Contact " & j)
            Set p = Nothing
            If InStr(cell, " ") > 0 Then cell = Left$(cell, InStr(cell, " ") - 1)
            id = CB_Schema.ReadId("People", cell)
            If id > 0 Then Set p = store.Find("People", id)
            If p Is Nothing Then BadRow r, "there is no contact beside the x under Use " & j & "."
            If p.Item("AmicusID") <> a.Item("AmicusID") Then BadRow r, cell & " isn't a contact of " & a.GetText("AmicusName") & "."
            why = WhyNot(p, level)
            If Len(why) > 0 Then BadRow r, ContactName(p) & " " & why & "."
            people.Add p
        End If
        j = j + 1
    Loop
    Set TickedOn = people
End Function

' ---------------------------------------------------------------- saving the list

' Saves what ReadList read, all of it or none, and says what was saved.
Public Function SaveList(ByVal store As Object, ByVal list As TMMap, ByVal caseId As Long) As String
    Dim entries As Collection, off As Collection, i As Long, failure As String, nobody As Long, gone As Long
    Set entries = list.Item("Entries")
    Set off = list.Item("Off")
    store.BeginChange
    On Error GoTo Failed
    For i = 1 To entries.Count
        SaveEntry store, entries.Item(i), caseId
        If entries.Item(i).Item("People").Count = 0 Then nobody = nobody + 1
    Next i
    For i = 1 To off.Count
        If TakeOff(store, caseId, off.Item(i), "") Then gone = gone + 1
    Next i
    SaveList = "Saved the list of " & CB_Schema.ShowId("Cases", caseId) & " " & CB_Cases.ShowCase(store.Find("Cases", caseId)) & ": " & entries.Count & IIf(entries.Count = 1, " amicus", " amici")
    If nobody > 0 Then SaveList = SaveList & ", " & nobody & " with nobody picked"
    If gone > 0 Then SaveList = SaveList & "; " & gone & " taken off"
    SaveList = SaveList & "."
    CB_Schema.LogChange store, "list", CB_Schema.ShowId("Cases", caseId), "", SaveList
    store.CommitChange
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Err.Raise CB_Schema.CB_ERROR, "CB_Lists", failure & " The list wasn't saved."
End Function

Private Sub SaveEntry(ByVal store As Object, ByVal e As TMMap, ByVal caseId As Long)
    Dim r As TMMap, l As TMMap
    Set r = CB_Schema.RowOf("OnList", "yes", "Picked", PickedText(e.Item("People")), "ExtraContacts", e.GetText("ExtraContacts"), "Category", e.GetText("Category"))
    If Len(e.GetText("Outcome")) > 0 Then r.Add "Outcome", e.GetText("Outcome")
    PutListing store, caseId, e.Item("Amicus").Item("AmicusID"), r
End Sub

Public Function PickedText(ByVal people As Collection) As String
    Dim i As Long
    For i = 1 To people.Count
        PickedText = CB_Apply.WithId(PickedText, people.Item(i).Item("PersonID"))
    Next i
    If people.Count = 0 Then PickedText = NOBODY
End Function

' Changes the amicus's listing on the case, or makes one. Leaves one that already says so alone.
Public Sub PutListing(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal changes As TMMap)
    Dim l As TMMap, i As Long, differs As Boolean
    Set l = CB_Apply.FindListing(store, caseId, amicusId, "Listed by us")
    If l Is Nothing Then
        changes.Add "CaseID", caseId
        changes.Add "AmicusID", amicusId
        changes.Add "Role", "Listed by us"
        If Not changes.Exists("Outcome") Then changes.Add "Outcome", "Listed"
        changes.Add "Updated", CB_Schema.Today()
        store.Insert "Listings", changes
        Exit Sub
    End If
    For i = 1 To changes.Count
        If changes.GetText(changes.KeyAt(i)) <> l.GetText(changes.KeyAt(i)) Then differs = True
    Next i
    If Not differs Then Exit Sub
    changes.Add "Updated", CB_Schema.Today()
    store.Update "Listings", l.Item("ListingID"), changes
End Sub

' Takes an amicus off the case's list; it stays in the book and in the case's history. Also for one
' that a rule matched and was never saved, so that the next build remembers. why is added in
' brackets. False when it was off already.
Public Function TakeOff(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal why As String) As Boolean
    Dim l As TMMap, note As String
    Set l = CB_Apply.FindListing(store, caseId, amicusId, "Listed by us")
    note = OFF_NOTE & CB_Schema.Today()
    If Len(why) > 0 Then note = note & " (" & why & ")"
    If Not l Is Nothing Then
        If IsOff(l) Then Exit Function
        If Len(l.GetText("Notes")) > 0 Then note = l.GetText("Notes") & vbLf & note
    End If
    PutListing store, caseId, amicusId, CB_Schema.RowOf("OnList", "no", "Notes", note)
    TakeOff = True
End Function

' Raises those amici to outcome on the case, never lowers one, and returns how many moved. From
' Drafted on, the picked contacts count as the ones the case was taken up with.
Public Function SetProgress(ByVal store As Object, ByVal caseId As Long, ByVal amicusIds As Collection, ByVal outcome As String) As Long
    Dim i As Long, j As Long, l As TMMap, n As Long, failure As String, r As TMMap, entries As Collection, people As TMMap, ids As String, who As Collection
    Set entries = SavedList(store, caseId)
    Set people = New TMMap
    For i = 1 To entries.Count
        people.Add entries.Item(i).Item("Amicus").GetText("AmicusID"), entries.Item(i).Item("People")
    Next i
    store.BeginChange
    On Error GoTo Failed
    For i = 1 To amicusIds.Count
        Set l = CB_Apply.FindListing(store, caseId, amicusIds.Item(i), "Listed by us")
        If Not l Is Nothing Then
            If CB_Merge.OutcomeRank(outcome) > CB_Merge.OutcomeRank(l.GetText("Outcome")) Then
                ids = l.GetText("PersonIDs")
                If people.Exists(CStr(amicusIds.Item(i))) Then
                    Set who = people.Item(CStr(amicusIds.Item(i)))
                    For j = 1 To who.Count
                        ids = CB_Apply.WithId(ids, who.Item(j).Item("PersonID"))
                    Next j
                End If
                Set r = CB_Schema.RowOf("Outcome", outcome, "PersonIDs", ids)
                PutListing store, caseId, amicusIds.Item(i), r
                n = n + 1
            End If
        End If
    Next i
    If n > 0 Then CB_Schema.LogChange store, "progress", CB_Schema.ShowId("Cases", caseId), "", n & " marked " & outcome
    store.CommitChange
    SetProgress = n
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Err.Raise CB_Schema.CB_ERROR, "CB_Lists", failure & " The progress wasn't saved."
End Function

' Changes whenever the case's list does, so that an older List sheet can be told apart.
Public Function ListMark(ByVal store As Object, ByVal caseId As Long) As String
    Dim all As Collection, i As Long, h As Long, text As String, l As TMMap
    Set all = store.RowsWith("Listings", "CaseID", caseId)
    h = 7
    For i = 1 To all.Count
        Set l = all.Item(i)
        text = l.GetText("ListingID") & "|" & l.GetText("AmicusID") & "|" & l.GetText("OnList") & "|" & l.GetText("Picked") & "|" & l.GetText("ExtraContacts") & "|" & l.GetText("Category") & "|" & l.GetText("Outcome") & "|"
        h = CB_Text.Checksum(text, h)
    Next i
    ListMark = CStr(h)
End Function

' ---------------------------------------------------------------- the two exports

' One row per email for templatemerge's Recipients sheet.
Public Function RecipientsGrid(ByVal picks As Collection) As CBGrid
    Dim g As CBGrid, i As Long, j As Long, people As Collection, cc As String, mails As TMMap
    Set g = New CBGrid
    g.Init 9
    g.AddRow Array("To", "CC", "First name", "Last name", "Title", "Prefix", "Organization", "Amicus ID", "Person ID")
    For i = 1 To picks.Count
        Set people = picks.Item(i).Item("People")
        If picks.Item(i).GetText("Mode") = "separate" Then
            For j = 1 To people.Count
                AddRecipient g, picks.Item(i).Item("Amicus"), people.Item(j), ""
            Next j
        ElseIf people.Count > 0 Then
            cc = ""
            Set mails = New TMMap
            mails.Add LCase$(people.Item(1).GetText("Email")), True
            For j = 2 To people.Count
                If Not mails.Exists(LCase$(people.Item(j).GetText("Email"))) Then
                    mails.Add LCase$(people.Item(j).GetText("Email")), True
                    If Len(cc) > 0 Then cc = cc & "; "
                    cc = cc & people.Item(j).GetText("Email")
                End If
            Next j
            AddRecipient g, picks.Item(i).Item("Amicus"), people.Item(1), cc
        End If
    Next i
    Set RecipientsGrid = g
End Function

Private Sub AddRecipient(ByVal g As CBGrid, ByVal a As TMMap, ByVal p As TMMap, ByVal cc As String)
    Dim org As String
    org = a.GetText("AmicusName")
    If a.GetText("Kind") = "Individual" And Len(p.GetText("Affiliation")) > 0 Then org = p.GetText("Affiliation")
    g.AddRow Array(p.GetText("Email"), cc, p.GetText("FirstName"), p.GetText("LastName"), p.GetText("Title"), p.GetText("Prefix"), org, _
                   CB_Schema.ShowId("Amici", a.Item("AmicusID")), CB_Schema.ShowId("People", p.Item("PersonID")))
End Sub

' The case sheet in the usual layout: headings, then category rows with their amici under them.
' The categories are the tags of one group (Type unless told otherwise).
Public Function CaseSheetGrid(ByVal store As Object, ByVal picks As Collection, ByVal caseId As Long, ByVal tagGroup As String) As CBGrid
    Dim g As CBGrid, tags As Collection, i As Long, t As Long, links As TMMap, mine As Collection, placed As TMMap, wrote As Boolean, key As String, j As Long, isIn As Boolean
    Set g = New CBGrid
    g.Init 10
    g.AddRow Array("Organization", "Contact", "Role", "Email", "Phone", "Status", "Filing", "Notes", "Amicus ID", "Person ID")
    Set tags = store.RowsWith("Tags", "TagGroup", tagGroup)
    If tags.Count = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "The book has no tags in the group """ & tagGroup & """."
    Set links = Grouped(store, "AmicusTags", "AmicusID")
    Set placed = New TMMap
    For t = 1 To tags.Count + 1
        wrote = False
        For i = 1 To picks.Count
            key = picks.Item(i).Item("Amicus").GetText("AmicusID")
            If Not placed.Exists(key) Then
                isIn = (t > tags.Count)
                If Not isIn Then
                    Set mine = GroupOf(links, key)
                    For j = 1 To mine.Count
                        If mine.Item(j).GetText("TagID") = tags.Item(t).GetText("TagID") Then isIn = True
                    Next j
                End If
                If isIn Then
                    If Not wrote Then
                        If t > tags.Count Then
                            g.AddRow Array(NO_GROUP)
                        Else
                            g.AddRow Array(LabelFor(store, tags.Item(t)))
                        End If
                        g.SetFormat g.RowCount(), "bold"
                        wrote = True
                    End If
                    placed.Add key, True
                    AddCaseRows store, g, picks.Item(i), caseId
                End If
            End If
        Next i
    Next t
    Set CaseSheetGrid = g
End Function

' The label the Category map already turns into just this tag, so the sheet reads back the same.
Private Function LabelFor(ByVal store As Object, ByVal tag As TMMap) As String
    Dim found As Collection
    Set found = store.RowsWith("CategoryMap", "TagIDs", tag.GetText("TagID"))
    LabelFor = tag.GetText("TagName")
    If found.Count > 0 Then LabelFor = found.Item(1).GetText("Label")
End Function

Private Sub AddCaseRows(ByVal store As Object, ByVal g As CBGrid, ByVal pick As TMMap, ByVal caseId As Long)
    Dim a As TMMap, people As Collection, j As Long, p As TMMap, l As TMMap, status As String, filing As String
    Set a = pick.Item("Amicus")
    Set l = CB_Apply.FindListing(store, caseId, a.Item("AmicusID"), "Listed by us")
    status = "Listed"
    If Not l Is Nothing Then
        status = l.GetText("Outcome")
        filing = l.GetText("FilingText")
    End If
    Set people = pick.Item("People")
    If people.Count = 0 Then
        g.AddRow Array(a.GetText("AmicusName"), "", "", "", "", status, filing, "", CB_Schema.ShowId("Amici", a.Item("AmicusID")), "")
    End If
    For j = 1 To people.Count
        Set p = people.Item(j)
        g.AddRow Array(a.GetText("AmicusName"), CB_Text.FullName(p), p.GetText("Title"), p.GetText("Email"), p.GetText("Phone"), _
                       status, filing, "", CB_Schema.ShowId("Amici", a.Item("AmicusID")), CB_Schema.ShowId("People", p.Item("PersonID")))
        filing = ""
    Next j
End Sub
