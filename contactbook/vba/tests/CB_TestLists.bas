Attribute VB_Name = "CB_TestLists"
Option Explicit

Private Function Person(ByVal s As CBFakeStore, ByVal amicusId As Long, ByVal first As String, ByVal email As String, ByVal status As String, ByVal primary As String) As Long
    Dim r As TMMap
    Set r = CB_Schema.RowOf("AmicusID", amicusId, "FirstName", first, "Email", email, "Status", status)
    r.Add "IsPrimary", primary
    r.Add "LastName", "Roe"
    Person = s.Insert("People", r)
End Function

' 10001 Example Rights League (tags 11 Advocacy.. none yet), 10002 Prof. Dee Lane, then four more.
Public Function ListBook() As CBFakeStore
    Dim s As CBFakeStore, i As Long, names As Variant
    Set s = CB_TestPropose.SmallBook()
    names = Array("Press Fund", "Quiet Group", "Gone Group", "Widget Corp")      ' 10003 to 10006
    For i = 0 To 3
        s.Insert "Amici", CB_Schema.RowOf("AmicusName", names(i), "Kind", "Organization", "Status", "Active")
    Next i
    s.Update "Amici", 10004, CB_Schema.RowOf("Status", "Do not contact", "DncReason", "asked")
    s.Update "Amici", 10005, CB_Schema.RowOf("Status", "Defunct")
    CB_Apply.AddTags s, 10001, CB_Apply.TagIdsFor(s, "Non-profit; First Amendment")
    CB_Apply.AddTags s, 10002, CB_Apply.TagIdsFor(s, "Academic")
    CB_Apply.AddTags s, 10003, CB_Apply.TagIdsFor(s, "Non-profit; Press")
    CB_Apply.AddTags s, 10004, CB_Apply.TagIdsFor(s, "Non-profit")
    CB_Apply.AddTags s, 10005, CB_Apply.TagIdsFor(s, "Non-profit")
    CB_Apply.AddTags s, 10006, CB_Apply.TagIdsFor(s, "Corporation; First Amendment")
    Set ListBook = s
End Function

Public Function Rules(ByVal text As String) As Collection
    Dim lines As Variant, i As Long, p As Long, out As Collection
    Set out = New Collection
    lines = Split(text, "|")
    For i = 0 To UBound(lines)
        p = InStr(lines(i), "=")
        out.Add CB_Schema.RowOf("RuleKind", Left$(lines(i), p - 1), "RuleValue", Mid$(lines(i), p + 1))
    Next i
    Set Rules = out
End Function

Private Function Ids(ByVal s As CBFakeStore, ByVal text As String) As String
    Dim l As TMMap, c As Collection, i As Long
    On Error GoTo Failed
    Set l = CB_Lists.BuildList(s, Rules(text), 1001)
    Set c = l.Item("Rows")
    For i = 1 To c.Count
        Ids = Ids & Right$(c.Item(i).GetText("AmicusID"), 1)
    Next i
    Set c = l.Item("LeftOut")
    For i = 1 To c.Count
        Ids = Ids & "/" & c.Item(i)
    Next i
    Exit Function
Failed:
    Ids = "ERROR " & Err.Description
End Function

Private Function RowFor(ByVal s As CBFakeStore, ByVal id As Long) As TMMap
    Set RowFor = CB_Lists.BuildList(s, Rules("Include amicus=" & id), 1001).Item("Rows").Item(1)
End Function

Private Function Picks(ByVal s As CBFakeStore, ByVal g As CBGrid) As String
    On Error GoTo Failed
    Picks = "read " & CB_Lists.ReadPicks(s, g).Count
    Exit Function
Failed:
    Picks = Err.Description
End Function

Public Sub Run()
    Dim s As CBFakeStore, g As CBGrid, out As CBGrid, p As Long, chosen As Collection, i As Long, rows As Collection
    CB_T.Start "Rules"
    Set s = ListBook()
    CB_T.Eq Ids(s, "Include tag=First Amendment"), "16"
    CB_T.Eq Ids(s, "Include tag=press; ACADEMIC"), "23"
    CB_T.Eq Ids(s, "Include tag (all of)=Non-profit; Press"), "3"
    CB_T.Eq Ids(s, "Include amicus=A10006; press fund"), "36"
    CB_T.Eq Ids(s, "Include tag=First Amendment|Exclude tag=Corporation"), "1"
    CB_T.Eq Ids(s, "Include tag=First Amendment|Exclude amicus=A10001"), "6"
    CB_T.Eq Ids(s, "Include tag=First Amendment|Exclude tag=Corporation|Include amicus=A10006"), "16"
    CB_T.Start "PastOutcome"
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Old v. Case", "TopicTags", "Privacy; Press")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002, "AmicusID", 10003, "Role", "Listed by us", "Outcome", "Signed")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", 10001, "Role", "Listed by us", "Outcome", "Signed")
    CB_T.Eq Ids(s, "Include past outcome=Signed"), "13"
    CB_T.Eq Ids(s, "Include past outcome=signed, in cases tagged Privacy"), "3"
    CB_T.Eq Ids(s, "Include past outcome=Declined"), ""
    CB_T.Start "NeverListed"
    CB_T.Eq Ids(s, "Include tag=Non-profit|Include amicus=A10004"), "13/Do not contact: A10004 Quiet Group (asked)/Defunct: A10005 Gone Group"
    CB_T.Start "BadRules"
    CB_T.Eq Ids(s, "Include tag=Nope"), "ERROR Rule 1: the book has no tag ""Nope""."
    CB_T.Eq Ids(s, "Include tag=Press|Include amicus=A19999"), "ERROR Rule 2: the book has no amicus ""A19999""."
    CB_T.Has Ids(s, "Add tag=Press"), "Rule 1: there is no rule ""Add tag"""
    CB_T.Has Ids(s, "Include tag="), "Rule 1: it needs a value"
    CB_T.Has Ids(s, "Include past outcome=Singed"), "there is no outcome ""Singed"""

    CB_T.Start "Flags"
    CB_T.Eq RowFor(s, 10001).GetText("Flags"), "already on this case: Signed"
    CB_T.Eq RowFor(s, 10001).GetText("Record"), "signed 1 of 1"
    CB_T.Eq RowFor(s, 10003).GetText("Flags"), "no usable contact"
    p = Person(s, 10003, "Lew", "lew@press.example", "Left", "yes")
    CB_T.Eq RowFor(s, 10003).GetText("Flags"), "no usable contact"
    CB_T.Eq RowFor(s, 10003).Item("People").Count, 0
    p = Person(s, 10003, "Kay", "kay@press.example", "Current", "no")               ' 10004
    CB_T.EqNote RowFor(s, 10003).Item("Ticked").KeyAt(1), "10004", "the only one who can be written to"
    p = Person(s, 10003, "Max", "max@press.example", "Current", "no")               ' 10005
    CB_T.Eq RowFor(s, 10003).GetText("Flags"), "pick a contact"
    CB_T.Start "Stale"
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "2024-12-23")
    CB_T.EqNote CB_Schema.DaysSince("2024-12-23"), 730, "exactly the limit"
    CB_T.Eq RowFor(s, 10001).GetText("Flags"), "already on this case: Signed"
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "2024-12-22")
    CB_T.Has RowFor(s, 10001).GetText("Flags"), "Ann Poe: last confirmed 2024-12-22"
    CB_T.Start "EmailCheck"
    s.Update "People", 10004, CB_Schema.RowOf("EmailStatus", "invalid", "EmailChecked", "2026-12-01")
    CB_T.Has RowFor(s, 10003).GetText("Flags"), "Kay Roe: email checked and invalid"
    CB_T.Has RowFor(s, 10003).GetText("Flags"), "Max Roe: email not checked"
    s.Update "Settings", s.RowsWith("Settings", "SettingName", "email_check_level").Item(1).Item("SettingID"), CB_Schema.RowOf("SettingValue", "block")
    CB_T.EqNote RowFor(s, 10003).Item("Ticked").KeyAt(1), "10005", "an invalid address is left out when set to block"

    CB_T.Start "Picks"
    Set s = ListBook()
    p = Person(s, 10001, "Bo", "bo@example.org", "Current", "no")                    ' 10003
    p = Person(s, 10006, "Wes", "wes@widget.example", "Current", "yes")              ' 10004
    Set g = CB_Lists.ListGrid(CB_Lists.BuildList(s, Rules("Include tag=First Amendment; Press"), 1001))
    CB_T.Eq g.Text(1, 7) & g.Text(1, 8) & g.Text(1, 10), "Use 1Contact 1Contact 2"
    CB_T.Eq g.Text(2, 7) & g.Text(2, 8), "xP10001 Ann Poe (Counsel) ann@example.org"
    CB_T.Eq g.Text(2, 9) & g.Text(2, 10), "P10003 Bo Roe bo@example.org"
    g.SetCell 2, 9, "x"
    Set chosen = CB_Lists.ReadPicks(s, g)
    CB_T.Eq chosen.Count, 3
    Set out = CB_Lists.RecipientsGrid(chosen)
    CB_T.Eq out.RowCount(), 3
    CB_T.Eq out.Text(2, 1) & "," & out.Text(2, 2) & "," & out.Text(2, 3) & "," & out.Text(2, 7) & "," & out.Text(2, 8) & "," & out.Text(2, 9), "ann@example.org,bo@example.org,Ann,Example Rights League,A10001,P10001"
    CB_T.Start "Separate"
    g.SetCell 2, 6, "separate"
    Set out = CB_Lists.RecipientsGrid(CB_Lists.ReadPicks(s, g))
    CB_T.Eq out.RowCount(), 4
    CB_T.Eq out.Text(3, 1) & out.Text(3, 2), "bo@example.org"
    g.SetCell 2, 6, "both"
    CB_T.Has Picks(s, g), "List row 2: Extra contacts must be cc or separate"
    g.SetCell 2, 6, ""
    CB_T.Start "ChangedSinceBuilt"
    s.Update "People", 10003, CB_Schema.RowOf("Status", "Left")
    CB_T.Eq Picks(s, g), "List row 2: Bo Roe is marked Left."
    s.Update "People", 10003, CB_Schema.RowOf("Status", "Current")
    s.Update "Amici", 10006, CB_Schema.RowOf("Status", "Do not contact")
    CB_T.Eq Picks(s, g), "List row 4: Widget Corp is now marked Do not contact. Build the list again."
    s.Update "Amici", 10006, CB_Schema.RowOf("Status", "Active")

    CB_T.Start "RecordPicks"
    Set chosen = CB_Lists.ReadPicks(s, g)
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", 10006, "Role", "Listed by us", "Outcome", "Signed")
    CB_T.Eq CB_Lists.RecordPicks(s, chosen, 1001, "merge.xlsx"), 1
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10001, "Listed by us").GetText("Outcome"), "Contacted"
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10001, "Listed by us").GetText("PersonIDs"), "10001;10003"
    CB_T.EqNote CB_Apply.FindListing(s, 1001, 10003, "Listed by us").GetText("Outcome"), "Listed", "nobody was written to"
    CB_T.EqNote CB_Apply.FindListing(s, 1001, 10006, "Listed by us").GetText("Outcome"), "Signed", "kept"
    CB_T.Start "RecordOff"
    Set s = ListBook()
    s.Update "Settings", s.RowsWith("Settings", "SettingName", "export_records_contacted").Item(1).Item("SettingID"), CB_Schema.RowOf("SettingValue", "no")
    CB_T.Eq CB_Lists.RecordPicks(s, chosen, 1001, "x"), 0
    CB_T.Eq s.Rows("Listings").Count, 0

    CB_T.Start "CaseSheetRoundTrip"
    Set s = ListBook()
    p = Person(s, 10001, "Bo", "bo@example.org", "Current", "no")
    p = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Untagged Union", "Kind", "Organization", "Status", "Active"))    ' 10007
    Set g = CB_Lists.ListGrid(CB_Lists.BuildList(s, Rules("Include tag=First Amendment; Press; Academic|Include amicus=A10007"), 1001))
    g.SetCell 2, 9, "x"
    Set out = CB_Lists.CaseSheetGrid(s, CB_Lists.ReadPicks(s, g), 1001, "Type")
    CB_T.Eq out.Text(2, 1), "Academics"
    CB_T.Eq out.Text(3, 9), "A10002"
    Set rows = CB_TestPropose.Proposal(s, out).Item("Rows")
    CB_T.Eq rows.Count, 10
    For i = 1 To rows.Count
        If rows.Item(i).GetText("Kind") = "category" Then
            CB_T.Eq rows.Item(i).GetText("Action"), "Category"
        ElseIf rows.Item(i).GetText("Contact") = "Bo Roe" Then
            CB_T.Has rows.Item(i).GetText("Action"), "With row "
        Else
            CB_T.Eq rows.Item(i).GetText("Action"), "Match " & rows.Item(i).GetText("AmicusID")
        End If
        CB_T.Eq rows.Item(i).GetText("Differences"), ""
    Next i
    p = s.Rows("AmicusTags").Count
    CB_T.Has CB_Apply.Apply(s, CB_TestApply.Reviewed(s, out), 1001, "case.xlsx"), "Added 0 amici and 0 people; matched 5; 5 newly listed"
    CB_T.EqNote s.Rows("AmicusTags").Count, p, "no tags gained"
End Sub
