Attribute VB_Name = "CB_TestReports"
Option Explicit

Private Function Problems(ByVal s As CBFakeStore) As String
    Dim c As Collection, i As Long
    Set c = CB_Reports.BookCheck(s)
    For i = 1 To c.Count
        Problems = Problems & c.Item(i).GetText("Where") & " " & c.Item(i).GetText("Problem") & "|"
    Next i
End Function

Public Sub Run()
    Dim s As CBFakeStore, p As TMMap, r As TMMap, a As Long, g As CBGrid
    CB_T.Start "BookCheck"
    Set s = CB_TestPropose.SmallBook()
    CB_T.Eq Problems(s), ""
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "2024-12-23")
    CB_T.EqNote Problems(s), "", "730 days is still fresh"
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "2024-12-22")
    CB_T.Eq Problems(s), "P10001 Ann Poe may be outdated: last confirmed 2024-12-22|"
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "", "Email", "ann at example")
    CB_T.Eq Problems(s), "A10001 Example Rights League has no current contact with an email|P10001 Ann Poe has a mistyped email: ann at example|"
    s.Update "Amici", 10001, CB_Schema.RowOf("Status", "Do not contact")
    s.Update "People", 10001, CB_Schema.RowOf("Email", "")
    CB_T.EqNote Problems(s), "", "nobody to write to is fine when we won't"
    s.Update "Amici", 10001, CB_Schema.RowOf("Status", "Actve")
    CB_T.Has Problems(s), "has the unknown status ""Actve"""
    s.Update "Amici", 10001, CB_Schema.RowOf("Status", "Merged")
    CB_T.Has Problems(s), "is marked Merged but not into which amicus"
    Set s = CB_TestPropose.SmallBook()
    s.Update "Amici", 10002, CB_Schema.RowOf("AmicusName", "")
    s.Update "Cases", 1001, CB_Schema.RowOf("TopicTags", "privacy; Nope")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", 10001, "Role", "Listed by us", "PersonIDs", "10001;19999")
    s.Insert "CategoryMap", CB_Schema.RowOf("Label", "Odd", "TagIDs", "999")
    CB_T.Eq Problems(s), "A10002 has no name|C1001 Doe v. Sample has the unknown topic tag ""Nope""|Category Odd points to a tag that no longer exists|A10001 on C1001 names a contact who isn't in the book: P19999|"

    CB_T.Start "TrackRecordAfterMerge"
    Set s = CB_TestPropose.SmallBook()
    a = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "ERL East", "Status", "Active"))
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Two v. Three")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", 10001, "Role", "Listed by us", "Outcome", "Signed")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002, "AmicusID", a, "Role", "Listed by us", "Outcome", "Declined")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002, "AmicusID", 10001, "Role", "Filed amicus brief")
    CB_Merge.MergeAmici s, a, 10001
    Set r = CB_Reports.TrackRecord(s, a)
    CB_T.Eq r.GetText("Contacted") & r.GetText("Signed") & r.GetText("Declined") & r.GetText("LastCase"), "2111002"
    CB_T.Eq CB_Reports.RecordText(r), "signed 1 of 2"

    CB_T.Start "Profile"
    CB_Apply.AddTags s, 10001, "1;2"
    s.Update "People", 10001, CB_Schema.RowOf("Added", "2024-02-03", "LastConfirmed", "2025-02-03")
    Set p = CB_Reports.Profile(s, a)
    CB_T.Eq p.GetText("Tags"), "Academic; Advocacy organization"
    CB_T.Eq p.GetText("Aliases"), "ERL; ERL East"
    CB_T.Eq p.Item("Cases").Count, 3
    CB_T.Eq p.Item("Cases").Item(1).GetText("Case"), "C1002 Two v. Three"
    CB_T.Eq p.Item("Cases").Item(3).GetText("Outcome"), "Signed"
    Set g = CB_Reports.ProfileGrid(p)
    CB_T.Eq g.Text(1, 1) & g.Text(1, 2), "A10001Example Rights League"
    CB_T.Eq g.Text(12, 4), "ann@example.org"
    CB_T.Eq g.Text(11, 6) & " " & g.Text(12, 6) & " " & g.Text(11, 7) & " " & g.Text(12, 7), "Date added 2024-02-03 Last confirmed 2025-02-03"
    CB_T.Eq g.Text(g.RowCount(), 4), "Signed"
End Sub
