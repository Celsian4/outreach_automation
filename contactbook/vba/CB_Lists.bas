Attribute VB_Name = "CB_Lists"
' Turns a case's list rules into the amici to approach, and the picks on the List sheet into
' the two grids to export.
' Rules are rows of RuleKind and RuleValue, applied in order.
Option Explicit

Public Const RULE_KINDS As String = "Include tag|Include tag (all of)|Include amicus|Include past outcome|Exclude tag|Exclude amicus"
Public Const TAGGED As String = "in cases tagged "
Private Const FIXED_COLUMNS As Long = 6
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

' Rows (one per amicus: AmicusID, Name, Tags, Record, Flags, ExtraContacts, People, Ticked) and
' LeftOut (a line for each reason).
Public Function BuildList(ByVal store As Object, ByVal rules As Collection, ByVal caseId As Long) As TMMap
    Dim chosen As TMMap, i As Long, all As Collection, a As TMMap, out As Collection, result As TMMap, key As String
    Dim tagLinks As TMMap, people As TMMap, listings As TMMap, tagNames As TMMap, blocked As TMMap, lines As Collection
    If store.Find("Cases", caseId) Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "Choose or add the case first."
    If rules.Count = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "This case has no list rules yet. Add at least one Include rule."
    Set tagLinks = Grouped(store, "AmicusTags", "AmicusID")
    Set people = Grouped(store, "People", "AmicusID")
    Set listings = Grouped(store, "Listings", "AmicusID")
    Set tagNames = New TMMap
    Set all = store.Rows("Tags")
    For i = 1 To all.Count
        tagNames.Add all.Item(i).GetText("TagID"), all.Item(i).GetText("TagName")
    Next i

    Set chosen = New TMMap
    Set all = store.Rows("Amici")
    Set mAvoid = AddressesToAvoid(all, people)
    For i = 1 To rules.Count
        ApplyRule store, rules.Item(i), i, all, tagLinks, listings, chosen
    Next i

    Set out = New Collection
    Set blocked = New TMMap
    For i = 1 To all.Count
        Set a = all.Item(i)
        key = a.GetText("AmicusID")
        If chosen.Exists(key) Then
            Select Case a.GetText("Status")
            Case "Do not contact", "Defunct", "Merged"
                NoteBlocked blocked, a
            Case Else
                out.Add ListRow(store, a, tagLinks, tagNames, people, listings, caseId)
            End Select
        End If
    Next i
    Set lines = New Collection
    For i = 1 To blocked.Count
        lines.Add blocked.KeyAt(i) & ": " & blocked.Item(blocked.KeyAt(i))
    Next i
    MarkEmailChecks store, out, people
    Set result = New TMMap
    result.Add "Rows", out
    result.Add "LeftOut", lines
    Set BuildList = result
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
            Complain n, "there is no outcome """ & list.Item(i) & """. Use Listed, Contacted, No response, Interested, Declined or Signed."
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
        If listings.Item(i).GetText("Role") = "Listed by us" And outcomes.Exists(listings.Item(i).GetText("Outcome")) Then
            If cases.Exists(listings.Item(i).GetText("CaseID")) Then HasOutcome = True
        End If
    Next i
End Function

' ---------------------------------------------------------------- one amicus on the list

Private Function ListRow(ByVal store As Object, ByVal a As TMMap, ByVal tagLinks As TMMap, ByVal tagNames As TMMap, ByVal people As TMMap, ByVal listings As TMMap, ByVal caseId As Long) As TMMap
    Dim row As TMMap, links As Collection, i As Long, key As String, mine As Collection, contacts As Collection, p As TMMap, ticked As TMMap, usable As Long, lastUsable As String, level As String
    key = a.GetText("AmicusID")
    level = LCase$(CB_Schema.Setting(store, "email_check_level"))
    Set row = CB_Schema.RowOf("AmicusID", a.Item("AmicusID"), "Name", a.GetText("AmicusName"), "Tags", "", "Flags", "")
    Set links = GroupOf(tagLinks, key)
    For i = 1 To links.Count
        CB_Import.AppendTo row, "Tags", tagNames.GetText(links.Item(i).GetText("TagID"))
    Next i
    Set mine = GroupOf(listings, key)
    row.Add "Record", CB_Reports.RecordText(CB_Reports.RecordOf(mine))
    row.Add "ExtraContacts", ""
    For i = 1 To mine.Count
        If mine.Item(i).Item("CaseID") = caseId And mine.Item(i).GetText("Role") = "Listed by us" Then
            CB_Import.AppendTo row, "Flags", "already on this case: " & mine.Item(i).GetText("Outcome")
        End If
    Next i

    Set contacts = New Collection
    Set ticked = New TMMap
    Set mine = GroupOf(people, key)
    For i = 1 To mine.Count                       ' the primary contact first
        If CB_Schema.IsYes(mine.Item(i).GetText("IsPrimary")) And CanBeListed(mine.Item(i)) Then contacts.Add mine.Item(i)
    Next i
    For i = 1 To mine.Count
        If Not CB_Schema.IsYes(mine.Item(i).GetText("IsPrimary")) And CanBeListed(mine.Item(i)) Then contacts.Add mine.Item(i)
    Next i
    For i = 1 To contacts.Count
        Set p = contacts.Item(i)
        If Len(WhyNot(p, level)) = 0 And Not mAvoid.Exists(LCase$(p.GetText("Email"))) Then
            usable = usable + 1
            lastUsable = p.GetText("PersonID")
            If CB_Schema.IsYes(p.GetText("IsPrimary")) And ticked.Count = 0 Then ticked.Add lastUsable, True
        End If
        NoteContact store, row, p, level
    Next i
    If usable = 0 Then
        CB_Import.AppendTo row, "Flags", "no usable contact"
    ElseIf ticked.Count = 0 Then
        If usable = 1 Then
            ticked.Add lastUsable, True
        Else
            CB_Import.AppendTo row, "Flags", "pick a contact"
        End If
    End If
    row.Add "People", contacts
    row.Add "Ticked", ticked
    Set ListRow = row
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
    Dim g As CBGrid, rows As Collection, i As Long, j As Long, most As Long, people As Collection, cells() As String, row As TMMap, ticked As TMMap, p As TMMap
    Set rows = list.Item("Rows")
    For i = 1 To rows.Count
        Set people = rows.Item(i).Item("People")
        If people.Count > most Then most = people.Count
    Next i
    ReDim cells(0 To FIXED_COLUMNS - 1 + 2 * most)
    Set g = New CBGrid
    g.Init UBound(cells) + 1
    cells(0) = "Amicus ID"
    cells(1) = "Name"
    cells(2) = "Tags"
    cells(3) = "Track record"
    cells(4) = "Flags"
    cells(5) = "Extra contacts"
    For j = 1 To most
        cells(FIXED_COLUMNS + 2 * j - 2) = "Use " & j
        cells(FIXED_COLUMNS + 2 * j - 1) = "Contact " & j
    Next j
    g.AddRow cells
    For i = 1 To rows.Count
        Set row = rows.Item(i)
        ReDim cells(0 To FIXED_COLUMNS - 1 + 2 * most)
        cells(0) = CB_Schema.ShowId("Amici", row.Item("AmicusID"))
        cells(1) = row.GetText("Name")
        cells(2) = row.GetText("Tags")
        cells(3) = row.GetText("Record")
        cells(4) = row.GetText("Flags")
        cells(5) = row.GetText("ExtraContacts")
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

' The picks on the List sheet, checked against the book as it is now. Each has Amicus (row),
' People (ticked, in order) and Mode (cc or separate). Amici with nobody ticked come back too.
Public Function ReadPicks(ByVal store As Object, ByVal g As CBGrid) As Collection
    Dim out As Collection, r As Long, j As Long, id As Long, a As TMMap, people As Collection, p As TMMap, pick As TMMap, tick As String, why As String, mode As String, level As String, cell As String, seen As TMMap
    level = LCase$(CB_Schema.Setting(store, "email_check_level"))
    If g.ColumnOf("Amicus ID") = 0 Or g.ColumnOf("Extra contacts") = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "The List sheet has lost its headings. Build the list again."
    Set out = New Collection
    Set seen = New TMMap
    For r = 2 To g.RowCount()
        If Len(g.Under(r, "Amicus ID")) > 0 Then
            id = CB_Schema.ReadId("Amici", g.Under(r, "Amicus ID"))
            Set a = Nothing
            If id > 0 Then Set a = store.Find("Amici", id)
            If a Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": the book has no amicus " & g.Under(r, "Amicus ID") & "."
            Select Case a.GetText("Status")
            Case "Do not contact", "Defunct", "Merged"
                Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": " & a.GetText("AmicusName") & " is now marked " & a.GetText("Status") & ". Build the list again."
            End Select
            If seen.Exists(CStr(id)) Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": " & g.Under(r, "Amicus ID") & " is on the list twice."
            seen.Add CStr(id), True
            mode = LCase$(g.Under(r, "Extra contacts"))
            If Len(mode) = 0 Then mode = LCase$(CB_Schema.Setting(store, "extra_contacts"))
            If mode <> "cc" And mode <> "separate" Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": Extra contacts must be cc or separate, not """ & mode & """."
            Set people = New Collection
            j = 1
            Do While g.ColumnOf("Use " & j) > 0
                tick = g.Under(r, "Use " & j)
                If Len(tick) > 0 And LCase$(tick) <> "no" Then
                    If Not CB_Schema.IsYes(tick) Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": type x under Use " & j & " to pick the contact, or leave it blank."
                    cell = g.Under(r, "Contact " & j)
                    Set p = Nothing
                    If InStr(cell, " ") > 0 Then cell = Left$(cell, InStr(cell, " ") - 1)
                    id = CB_Schema.ReadId("People", cell)
                    If id > 0 Then Set p = store.Find("People", id)
                    If p Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": there is no contact beside the x under Use " & j & "."
                    If p.Item("AmicusID") <> a.Item("AmicusID") Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": " & cell & " isn't a contact of " & a.GetText("AmicusName") & "."
                    why = WhyNot(p, level)
                    If Len(why) > 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Lists", "List row " & r & ": " & ContactName(p) & " " & why & "."
                    people.Add p
                End If
                j = j + 1
            Loop
            Set pick = New TMMap
            pick.Add "Amicus", a
            pick.Add "People", people
            pick.Add "Mode", mode
            out.Add pick
        End If
    Next r
    Set ReadPicks = out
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

' Puts every pick on the case: Contacted for those written to (unless the setting is off), Listed
' for the rest. An outcome further along stays. Returns how many were newly marked Contacted.
Public Function RecordPicks(ByVal store As Object, ByVal picks As Collection, ByVal caseId As Long, ByVal sourceFile As String) As Long
    Dim i As Long, l As TMMap, a As TMMap, people As Collection, ids As String, j As Long, outcome As String, r As TMMap, n As Long, failure As String, record As Boolean
    record = CB_Schema.IsYes(CB_Schema.Setting(store, "export_records_contacted"))
    If Not record Then Exit Function
    store.BeginChange
    On Error GoTo Failed
    For i = 1 To picks.Count
        Set a = picks.Item(i).Item("Amicus")
        Set people = picks.Item(i).Item("People")
        outcome = "Listed"
        If people.Count > 0 Then outcome = "Contacted"
        Set l = CB_Apply.FindListing(store, caseId, a.Item("AmicusID"), "Listed by us")
        ids = ""
        If Not l Is Nothing Then ids = l.GetText("PersonIDs")
        For j = 1 To people.Count
            ids = CB_Apply.WithId(ids, people.Item(j).Item("PersonID"))
        Next j
        Set r = CB_Schema.RowOf("PersonIDs", ids, "Updated", CB_Schema.Today())
        If l Is Nothing Then
            r.Add "CaseID", caseId
            r.Add "AmicusID", a.Item("AmicusID")
            r.Add "Role", "Listed by us"
            r.Add "Outcome", outcome
            r.Add "SourceFile", sourceFile
            store.Insert "Listings", r
            If outcome = "Contacted" Then n = n + 1
        Else
            If CB_Merge.OutcomeRank(outcome) > CB_Merge.OutcomeRank(l.GetText("Outcome")) Then
                r.Add "Outcome", outcome
                If outcome = "Contacted" Then n = n + 1
            End If
            store.Update "Listings", l.Item("ListingID"), r
        End If
    Next i
    CB_Schema.LogChange store, "export", CB_Schema.ShowId("Cases", caseId), "", sourceFile & ": " & n & " marked Contacted"
    store.CommitChange
    RecordPicks = n
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Err.Raise CB_Schema.CB_ERROR, "CB_Lists", failure & " The case history wasn't updated."
End Function
