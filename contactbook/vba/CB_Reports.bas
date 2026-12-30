Attribute VB_Name = "CB_Reports"
' What the book knows about an amicus, and what is wrong with the book. Changes nothing.
Option Explicit

' Times contacted, signed and declined over the given listings, and the newest case ID.
Public Function RecordOf(ByVal listings As Collection) As TMMap
    Dim i As Long, l As TMMap, contacted As Long, signed As Long, declined As Long, last As Long
    For i = 1 To listings.Count
        Set l = listings.Item(i)
        If l.GetText("Role") = "Listed by us" Then
            If CB_Merge.OutcomeRank(l.GetText("Outcome")) >= CB_Merge.OutcomeRank("Contacted") Then contacted = contacted + 1
            If l.GetText("Outcome") = "Signed" Then signed = signed + 1
            If l.GetText("Outcome") = "Declined" Then declined = declined + 1
            If l.Item("CaseID") > last Then last = l.Item("CaseID")
        End If
    Next i
    Set RecordOf = CB_Schema.RowOf("Contacted", contacted, "Signed", signed, "Declined", declined, "LastCase", last)
End Function

Public Function TrackRecord(ByVal store As Object, ByVal amicusId As Long) As TMMap
    Set TrackRecord = RecordOf(store.RowsWith("Listings", "AmicusID", CB_Merge.Survivor(store, amicusId)))
End Function

' "signed 1 of 3", or "" for an amicus never contacted.
Public Function RecordText(ByVal record As TMMap) As String
    If record.Item("Contacted") > 0 Then RecordText = "signed " & record.Item("Signed") & " of " & record.Item("Contacted")
End Function

' ---------------------------------------------------------------- book check

' One row per problem: Where, Problem. Repeated IDs and people without an amicus can't occur:
' the database refuses them.
Public Function BookCheck(ByVal store As Object) As Collection
    Dim out As Collection, all As Collection, i As Long, r As TMMap, people As TMMap, amici As TMMap, tags As TMMap, tagIds As TMMap, group As Collection
    Dim j As Long, id As String, usable As Boolean, staleDays As Long, list As Collection, status As String, personIds As TMMap
    Set out = New Collection
    staleDays = CB_Schema.NumberSetting(store, "stale_contact_days")
    Set tags = New TMMap
    Set tagIds = New TMMap
    Set all = store.Rows("Tags")
    For i = 1 To all.Count
        If tags.Exists(LCase$(all.Item(i).GetText("TagName"))) Then AddProblem out, "Tag " & all.Item(i).GetText("TagName"), "listed twice"
        tags.Add LCase$(all.Item(i).GetText("TagName")), True
        tagIds.Add all.Item(i).GetText("TagID"), True
    Next i

    Set people = CB_Lists.Grouped(store, "People", "AmicusID")
    Set amici = New TMMap
    Set all = store.Rows("Amici")
    For i = 1 To all.Count
        amici.Add all.Item(i).GetText("AmicusID"), all.Item(i)
    Next i
    For i = 1 To all.Count
        Set r = all.Item(i)
        id = r.GetText("AmicusID")
        status = r.GetText("Status")
        If Len(CB_Text.NormalName(r.GetText("AmicusName"))) = 0 Then AddProblem out, Label("Amici", r), "has no name"
        If status = "Merged" Then
            If Not amici.Exists(r.GetText("MergedInto")) Then AddProblem out, Label("Amici", r), "is marked Merged but not into which amicus"
        ElseIf InStr("|Active||Do not contact|Defunct|", "|" & status & "|") = 0 Then
            AddProblem out, Label("Amici", r), "has the unknown status """ & status & """"
        ElseIf status <> "Defunct" And status <> "Do not contact" Then
            usable = False
            If people.Exists(id) Then
                Set group = people.Item(id)
                For j = 1 To group.Count
                    If Len(CB_Lists.WhyNot(group.Item(j), "warn")) = 0 Then usable = True
                Next j
            End If
            If Not usable Then AddProblem out, Label("Amici", r), "has no current contact with an email"
        End If
    Next i

    Set personIds = New TMMap
    Set all = store.Rows("People")
    For i = 1 To all.Count
        Set r = all.Item(i)
        personIds.Add r.GetText("PersonID"), True
        If r.GetText("Status") <> "Merged" Then
            If Len(r.GetText("Email")) > 0 And Not CB_Text.IsEmail(r.GetText("Email")) Then AddProblem out, Label("People", r), "has a mistyped email: " & r.GetText("Email")
            If InStr("|Current||Left|Bounced|Historical|", "|" & r.GetText("Status") & "|") = 0 Then AddProblem out, Label("People", r), "has the unknown status """ & r.GetText("Status") & """"
            If r.GetText("Status") = "Current" Or r.GetText("Status") = "" Then
                If Len(CB_Dates.Outdated(r, staleDays)) > 0 Then AddProblem out, Label("People", r), "may be outdated: " & CB_Dates.Outdated(r, staleDays)
            End If
        End If
    Next i

    Set all = store.Rows("Cases")
    For i = 1 To all.Count
        Set list = CB_Import.Parts(all.Item(i).GetText("TopicTags"))
        For j = 1 To list.Count
            If Not tags.Exists(LCase$(list.Item(j))) Then AddProblem out, Label("Cases", all.Item(i)), "has the unknown topic tag """ & list.Item(j) & """"
        Next j
    Next i
    Set all = store.Rows("CategoryMap")
    For i = 1 To all.Count
        Set list = CB_Import.Parts(all.Item(i).GetText("TagIDs"))
        For j = 1 To list.Count
            If Not tagIds.Exists(list.Item(j)) Then AddProblem out, "Category " & all.Item(i).GetText("Label"), "points to a tag that no longer exists"
        Next j
    Next i
    Set all = store.Rows("Listings")
    For i = 1 To all.Count
        Set list = CB_Import.Parts(all.Item(i).GetText("PersonIDs") & ";" & Replace(all.Item(i).GetText("Picked"), CB_Lists.NOBODY, ""))
        For j = 1 To list.Count
            If Not personIds.Exists(list.Item(j)) Then
                AddProblem out, CB_Schema.ShowId("Amici", all.Item(i).Item("AmicusID")) & " on " & CB_Schema.ShowId("Cases", all.Item(i).Item("CaseID")), "names a contact who isn't in the book: P" & list.Item(j)
            End If
        Next j
    Next i
    Set BookCheck = out
End Function

Private Sub AddProblem(ByVal out As Collection, ByVal where As String, ByVal problem As String)
    out.Add CB_Schema.RowOf("Where", where, "Problem", problem)
End Sub

Private Function Label(ByVal table As String, ByVal r As TMMap) As String
    Dim name As String
    Select Case table
    Case "Amici"
        name = r.GetText("AmicusName")
    Case "People"
        name = CB_Text.FullName(r)
        If Len(name) = 0 Then name = r.GetText("Email")
    Case Else
        name = CB_Cases.ShowCase(r)
    End Select
    Label = Trim$(CB_Schema.ShowId(table, r.Item(CB_Schema.IdColumn(table))) & " " & name)
End Function

' ---------------------------------------------------------------- profile

' Everything about one amicus: Amicus, Tags, Aliases, People, Cases (newest first: Case, Role,
' Outcome, Contacts, Updated) and Record.
Public Function Profile(ByVal store As Object, ByVal amicusId As Long) As TMMap
    Dim out As TMMap, id As Long, a As TMMap, all As Collection, i As Long, names As String, cases As Collection, l As TMMap, row As TMMap, list As Collection, j As Long, p As TMMap, who As String, tag As TMMap
    id = CB_Merge.Survivor(store, amicusId)
    Set a = store.Find("Amici", id)
    If a Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Reports", "The book has no amicus " & CB_Schema.ShowId("Amici", amicusId) & "."
    Set out = New TMMap
    out.Add "Amicus", a
    Set all = store.RowsWith("AmicusTags", "AmicusID", id)
    For i = 1 To all.Count
        Set tag = store.Find("Tags", all.Item(i).Item("TagID"))
        If i > 1 Then names = names & "; "
        names = names & tag.GetText("TagName")
    Next i
    out.Add "Tags", names
    names = ""
    Set all = store.RowsWith("Aliases", "AmicusID", id)
    For i = 1 To all.Count
        If i > 1 Then names = names & "; "
        names = names & all.Item(i).GetText("AliasName")
    Next i
    out.Add "Aliases", names
    out.Add "People", store.RowsWith("People", "AmicusID", id)
    Set cases = New Collection
    Set all = store.RowsWith("Listings", "AmicusID", id)
    For i = 1 To all.Count
        Set l = all.Item(i)
        who = ""
        Set list = CB_Import.Parts(l.GetText("PersonIDs"))
        For j = 1 To list.Count
            Set p = store.Find("People", CLng(list.Item(j)))
            If Not p Is Nothing Then
                If Len(who) > 0 Then who = who & "; "
                who = who & CB_Text.FullName(p)
            End If
        Next j
        Set row = CB_Schema.RowOf("Case", Label("Cases", store.Find("Cases", l.Item("CaseID"))), "Role", l.GetText("Role"), "Outcome", l.GetText("Outcome"), "Contacts", who)
        If CB_Lists.IsOff(l) Then row.Add "Outcome", l.GetText("Outcome") & " (taken off the list)"
        row.Add "Updated", l.GetText("Updated")
        row.Add "CaseID", l.Item("CaseID")
        For j = 1 To cases.Count
            If cases.Item(j).Item("CaseID") < l.Item("CaseID") Then Exit For
        Next j
        If j > cases.Count Then
            cases.Add row
        Else
            cases.Add row, , j
        End If
    Next i
    out.Add "Cases", cases
    out.Add "Record", RecordOf(all)
    Set Profile = out
End Function

Public Function ProfileGrid(ByVal p As TMMap) As CBGrid
    Dim g As CBGrid, a As TMMap, i As Long, list As Collection, r As TMMap
    Set g = New CBGrid
    g.Init 7
    Set a = p.Item("Amicus")
    g.AddRow Array(CB_Schema.ShowId("Amici", a.Item("AmicusID")), a.GetText("AmicusName"))
    g.AddRow Array("Kind", a.GetText("Kind"))
    g.AddRow Array("Status", Trim$(a.GetText("Status") & " " & a.GetText("DncReason")))
    g.AddRow Array("Tags", p.GetText("Tags"))
    g.AddRow Array("Other names", p.GetText("Aliases"))
    g.AddRow Array("Website", a.GetText("Website"))
    g.AddRow Array("Track record", RecordText(p.Item("Record")))
    g.AddRow Array("Notes", a.GetText("Notes"))
    g.AddRow Array("Date added", a.GetText("Added"))
    g.AddRow Array("")
    g.AddRow Array("Person ID", "Name", "Title", "Email", "Status", "Date added", "Last confirmed")
    g.SetFormat g.RowCount(), "bold"
    Set list = p.Item("People")
    For i = 1 To list.Count
        Set r = list.Item(i)
        g.AddRow Array(CB_Schema.ShowId("People", r.Item("PersonID")), CB_Text.FullName(r), r.GetText("Title"), r.GetText("Email"), r.GetText("Status"), r.GetText("Added"), r.GetText("LastConfirmed"))
    Next i
    g.AddRow Array("")
    g.AddRow Array("Case", "", "Role", "Outcome", "Contacts", "Updated")
    g.SetFormat g.RowCount(), "bold"
    Set list = p.Item("Cases")
    For i = 1 To list.Count
        Set r = list.Item(i)
        g.AddRow Array(r.GetText("Case"), "", r.GetText("Role"), r.GetText("Outcome"), r.GetText("Contacts"), r.GetText("Updated"))
    Next i
    Set ProfileGrid = g
End Function
