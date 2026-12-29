Attribute VB_Name = "CB_TestPeople"
Option Explicit

' 10001 Ann Poe at 10001 Example Rights League, 10002 Dee Lane at 10002, and 10003 Anne Po,
' the same Ann misspelled, at the amicus asked for.
Private Function TwoAnns(ByVal amicusId As Long) As CBFakeStore
    Dim s As CBFakeStore, r As TMMap
    Set s = CB_TestPropose.SmallBook()
    s.Update "People", 10001, CB_Schema.RowOf("Phone", "555-0100", "Notes", "Likes calls", "LastConfirmed", "2026-01-05")
    Set r = CB_Schema.RowOf("AmicusID", amicusId, "FirstName", "Anne", "LastName", "Po", "Email", "ann@new.example")
    r.Add "Title", "Legal Director"
    r.Add "Affiliation", "Example Clinic"
    r.Add "Status", "Current"
    r.Add "Notes", "Met in May"
    r.Add "PreviousEmails", "ann@older.example"
    r.Add "LastConfirmed", "2025-02-01"
    s.Insert "People", r
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Two v. Three")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", 10001, "Role", "Listed by us", "PersonIDs", "10001")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002, "AmicusID", amicusId, "Role", "Listed by us", "PersonIDs", "10003")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002, "AmicusID", 10002, "Role", "Filed amicus brief", "CounselPersonID", 10003)
    Set TwoAnns = s
End Function

Private Function PairError(ByVal s As CBFakeStore, ByVal text As String) As String
    Dim p As TMMap
    On Error GoTo Failed
    Set p = CB_People.PairFrom(s, text)
    PairError = p.GetText("StaysID") & "+" & p.GetText("GoesID")
    Exit Function
Failed:
    PairError = Err.Description
End Function

Private Function Applied(ByVal s As CBFakeStore, ByVal g As CBGrid) As String
    On Error GoTo Failed
    Applied = CB_People.Apply(s, g)
    Exit Function
Failed:
    Applied = "ERROR " & Err.Description
End Function

Private Function RowFor(ByVal g As CBGrid, ByVal detail As String) As Long
    Dim r As Long
    For r = 2 To g.RowCount()
        If g.Text(r, 1) = detail Then RowFor = r
    Next r
End Function

Private Function Keeps(ByVal g As CBGrid, ByVal detail As String) As String
    Keeps = "no such row"
    If RowFor(g, detail) > 0 Then Keeps = g.Text(RowFor(g, detail), 5)
End Function

Private Sub Keep(ByVal g As CBGrid, ByVal detail As String, ByVal text As String)
    g.SetCell RowFor(g, detail), 5, text
End Sub

Public Sub Run()
    Dim s As CBFakeStore, g As CBGrid, p As TMMap, before As String, said As String, none As Boolean
    CB_T.Start "WhichTwo"
    Set s = TwoAnns(10001)
    CB_T.Eq PairError(s, "P10001 P10003"), "10001+10003"
    CB_T.Eq PairError(s, " p10003, and p10001 "), "10003+10001"
    CB_T.Eq PairError(s, "P10003;P10001"), "10003+10001"
    CB_T.Has PairError(s, "P10001"), "Type two P IDs"
    CB_T.Has PairError(s, "P10001 into P10003"), "Type two P IDs"
    CB_T.Has PairError(s, "A10001 P10003"), "Type two P IDs"
    CB_T.Has PairError(s, "P10001 P10001"), "the same person twice"
    CB_T.Has PairError(s, "P10001 P77777"), "no person P77777"

    CB_T.Start "PeopleSheet"
    Set g = CB_People.MergeGrid(s, 10001, 10003)
    CB_T.Eq g.Text(1, 2) & "|" & g.Text(1, 3) & "|" & g.Text(1, 5), "P10001 (stays)|P10003 (goes)|Keep"
    CB_T.Eq g.Text(RowFor(g, "Last name"), 2) & "|" & g.Text(RowFor(g, "Last name"), 3) & "|" & g.Text(RowFor(g, "Last name"), 4) & "|" & Keeps(g, "Last name"), "Poe|Po|yes|Poe"
    CB_T.Eq g.FormatKey(RowFor(g, "Last name")), "bold"
    CB_T.EqNote Keeps(g, "Affiliation"), "Example Clinic", "only one has it"
    CB_T.Eq g.Text(RowFor(g, "Affiliation"), 4), ""
    CB_T.Eq Keeps(g, "Email") & "|" & Keeps(g, "Phone") & "|" & Keeps(g, "Status") & "|" & Keeps(g, "Main contact"), "ann@example.org|555-0100|Current|yes"
    CB_T.Eq Keeps(g, "Notes"), "Likes calls" & vbLf & "Met in May"
    CB_T.EqNote Keeps(g, "Merge the amici too"), "no such row", "one amicus"

    CB_T.Start "PeopleMerged"
    Keep g, "Email", "p10003"
    Keep g, "First name", "Annie"
    Keep g, "Phone", ""
    said = Applied(s, g)
    CB_T.Has said, "P10003 is now part of P10001 Annie Poe"
    Set p = s.Find("People", 10001)
    CB_T.Eq p.GetText("FirstName") & "|" & p.GetText("LastName") & "|" & p.GetText("Title") & "|" & p.GetText("Affiliation"), "Annie|Poe|Counsel|Example Clinic"
    CB_T.Eq p.GetText("Email") & "|" & p.GetText("Phone") & "|" & p.GetText("IsPrimary"), "ann@new.example||yes"
    CB_T.Eq p.GetText("PreviousEmails"), "ann@example.org; ann@older.example"
    CB_T.EqNote p.GetText("LastConfirmed"), "2025-02-01", "the date goes with the email that was kept"
    CB_T.Eq s.Find("People", 10003).GetText("Status") & s.Find("People", 10003).GetText("MergedInto"), "Merged10001"
    CB_T.Eq CB_Apply.FindListing(s, 1002, 10001, "Listed by us").GetText("PersonIDs"), "10001"
    CB_T.Eq CB_Apply.FindListing(s, 1002, 10002, "Filed amicus brief").GetText("CounselPersonID"), "10001"
    CB_T.Eq s.BackUps, 1
    CB_T.Has Applied(s, g), "P10003 was merged into P10001"
    CB_T.Has PairError(s, "P10001 P10003"), "P10003 was merged into P10001"

    CB_T.Start "PeopleRefused"
    Set s = TwoAnns(10001)
    before = s.Dump()
    Set g = CB_People.MergeGrid(s, 10001, 10003)
    Keep g, "Email", "ann@example.org; ann@new.example"
    CB_T.Has Applied(s, g), "isn't an email address"
    Keep g, "Email", ""
    Keep g, "First name", ""
    Keep g, "Last name", ""
    CB_T.Has Applied(s, g), "needs a name or an email"
    Keep g, "Last name", "Poe"
    Keep g, "Status", "Gone"
    CB_T.Has Applied(s, g), "Status must be one of"
    Keep g, "Status", "Left"
    Keep g, "Amicus", "A10002"
    CB_T.Has Applied(s, g), "Amicus must be A10001"
    Keep g, "Amicus", "A10001"
    Keep g, "Main contact", "maybe"
    CB_T.Has Applied(s, g), "Main contact must be yes or no"
    Keep g, "Main contact", "no"
    g.SetCell RowFor(g, "Phone"), 1, "Fone"
    CB_T.Has Applied(s, g), "has no Phone row"
    g.SetCell RowFor(g, "Fone"), 1, "Phone"
    CB_T.EqNote s.Dump(), before, "nothing was changed"
    s.Update "People", 10003, CB_Schema.RowOf("Phone", "555-0199")
    CB_T.Has Applied(s, g), "changed in the book since"
    CB_T.Eq s.BackUps, 0

    CB_T.Start "BouncedStays"
    Set s = TwoAnns(10001)
    s.Update "People", 10001, CB_Schema.RowOf("Status", "Bounced")
    Set g = CB_People.MergeGrid(s, 10001, 10003)
    CB_T.EqNote Keeps(g, "Email") & "|" & Keeps(g, "Status"), "ann@new.example|Current", "the address that works"
    s.Update "People", 10003, CB_Schema.RowOf("Email", "")
    Set g = CB_People.MergeGrid(s, 10001, 10003)
    CB_T.EqNote Keeps(g, "Email") & "|" & Keeps(g, "Status") & "|" & g.FormatKey(RowFor(g, "Email")), "|Current|bold", "a bounced address doesn't come back as current"
    Set g = CB_People.MergeGrid(s, 10003, 10001)
    CB_T.Eq Keeps(g, "Email") & "|" & Keeps(g, "Status") & "|" & g.FormatKey(RowFor(g, "Email")), "|Current|bold"
    CB_T.Has g.Text(RowFor(g, "Email"), 6), "marked Bounced"
    CB_T.Has Applied(s, g), "is now part of"
    CB_T.Eq s.Find("People", 10003).GetText("Email") & "|" & s.Find("People", 10003).GetText("PreviousEmails"), "|ann@older.example; ann@example.org"

    CB_T.Start "ThirdValues"
    Set s = TwoAnns(10001)
    Set g = CB_People.MergeGrid(s, 10001, 10003)
    Keep g, "First name", "P10002"
    CB_T.Has Applied(s, g), "neither of these two"
    Keep g, "First name", "Ann"
    Keep g, "Email", "ann@third.example"
    CB_T.Has Applied(s, g), "is now part of"
    CB_T.EqNote s.Find("People", 10001).GetText("LastConfirmed"), "", "nobody has confirmed the new address"

    CB_T.Start "ImportedAgain"
    Set s = TwoAnns(10001)
    CB_T.Has Applied(s, CB_People.MergeGrid(s, 10001, 10003)), "is now part of"
    CB_T.EqNote CB_Propose.FindPerson(s, 10001, "Anne Po", "").Item("PersonID"), 10001, "the misspelled name"
    CB_T.EqNote CB_Propose.FindPerson(s, 10001, "Anne Po", "ann@new.example").Item("PersonID"), 10001, "with its address"
    CB_T.EqNote CB_Propose.FindPerson(s, 10001, "", "ANN@new.example").Item("PersonID"), 10001, "the address alone"
    none = CB_Propose.FindPerson(s, 10001, "Cy Dunn", "ann@new.example") Is Nothing
    CB_T.EqNote none, True, "someone else with that address"
    CB_T.Truth CB_Apply.IsEarlier(s.Find("People", 10001), "Ann@New.example"), "an earlier address isn't a change"
    Set g = CB_People.MergeGrid(s, 10002, 10001)
    Keep g, "Merge the amici too", "no"
    CB_T.Has Applied(s, g), "is now part of P10002"
    CB_T.Has PairError(s, "P10003 P10002"), "P10003 was merged into P10002"

    CB_T.Start "SheetOfTheOtherAmicus"
    Set s = TwoAnns(10002)
    Set g = CB_People.MergeGrid(s, 10001, 10003)
    CB_T.Has Applied(s, g), "is now part of P10001"
    none = CB_Propose.FindPerson(s, 10002, "Anne Po", "ann@new.example") Is Nothing
    CB_T.EqNote none, True, "their old amicus doesn't get someone else's contact"
    CB_T.Eq CB_Propose.MergedAway(s, 10002, "Anne Po", "ann@new.example"), "P10001 Ann Poe of A10001"
    CB_T.Eq CB_Propose.MergedAway(s, 10002, "Dee Lane", "dee@example.edu") & CB_Propose.MergedAway(s, 10001, "Anne Po", ""), ""

    CB_T.Start "TwoAmici"
    Set s = TwoAnns(10002)
    s.Update "People", 10002, CB_Schema.RowOf("IsPrimary", "yes", "Status", "Current")
    s.Update "Amici", 10002, CB_Schema.RowOf("Status", "Do not contact")
    Set g = CB_People.MergeGrid(s, 10001, 10003)
    CB_T.Eq g.Text(RowFor(g, "Amicus"), 3), "A10002 Prof. Dee Lane (Do not contact)"
    CB_T.Eq Keeps(g, "Amicus") & "|" & Keeps(g, "Merge the amici too"), "A10001 Example Rights League|no"
    CB_T.EqNote Keeps(g, "Main contact"), "yes", "Ann's own"
    CB_T.Has CB_People.Question(s, g), "A10002 Prof. Dee Lane (Do not contact) asked not to be contacted"
    Keep g, "Merge the amici too", "yes"
    CB_T.EqNote CB_People.Question(s, g), "", "the request goes along"
    Keep g, "Merge the amici too", "no"
    Keep g, "Amicus", "P10003"
    CB_T.EqNote CB_People.Question(s, g), "", "still under the one that asked"
    said = Applied(s, g)
    CB_T.Has said, "A10001 Example Rights League has no other contact"
    CB_T.Has said, "P10002 Dee Lane is no longer the main contact of A10002"
    CB_T.Eq s.Find("People", 10001).GetText("AmicusID"), "10002"
    CB_T.EqNote s.Find("People", 10002).GetText("IsPrimary"), "no", "one main contact"
    CB_T.EqNote CB_Apply.FindListing(s, 1001, 10001, "Listed by us").GetText("PersonIDs"), "10001", "the case stays with its amicus"
    CB_T.Eq s.Find("Amici", 10001).GetText("Status"), "Active"

    CB_T.Start "MainContactStays"
    Set s = TwoAnns(10002)
    s.Update "People", 10003, CB_Schema.RowOf("IsPrimary", "yes")
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Anne", "LastName", "Po")
    CB_T.EqNote Keeps(CB_People.MergeGrid(s, 10004, 10003), "Main contact"), "no", "P10001 is the main contact there"

    CB_T.Start "TwoAmiciMerged"
    Set s = CB_TestPropose.SmallBook()
    s.Insert "Amici", CB_Schema.RowOf("AmicusName", "Dee Lain", "Kind", "Individual", "Status", "Active")
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10003, "FirstName", "Dee", "LastName", "Lain", "Email", "dee@other.example")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", 10003, "Role", "Listed by us", "PersonIDs", "10003")
    Set g = CB_People.MergeGrid(s, 10002, 10003)
    CB_T.EqNote Keeps(g, "Merge the amici too"), "yes", "both are individuals"
    CB_T.Has Applied(s, g), "A10003 is now part of A10002"
    CB_T.Eq s.Find("Amici", 10003).GetText("Status") & s.Find("Amici", 10003).GetText("MergedInto"), "Merged10002"
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10002, "Listed by us").GetText("PersonIDs"), "10002"
    CB_T.Eq s.Find("People", 10002).GetText("LastName") & s.Find("People", 10002).GetText("Email"), "Lanedee@example.edu"

    CB_T.Start "SimilarNames"
    Set s = TwoAnns(10001)
    CB_T.Eq CB_Merge.FindDuplicatePeople(s).Count, 0
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Margaret", "LastName", "Holloway")
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Margaret", "LastName", "Holoway")
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10002, "FirstName", "Margaret", "LastName", "Holoway")
    CB_T.Eq CB_Merge.FindDuplicatePeople(s).Count, 1
    CB_T.Eq CB_Merge.FindDuplicatePeople(s).Item(1).GetText("PersonID1") & CB_Merge.FindDuplicatePeople(s).Item(1).GetText("PersonID2") & CB_Merge.FindDuplicatePeople(s).Item(1).GetText("Reason"), "1000410005similar name"
End Sub
