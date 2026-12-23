Attribute VB_Name = "CB_TestMerge"
Option Explicit

Private Function Pairs(ByVal s As CBFakeStore) As String
    Dim c As Collection, i As Long
    Set c = CB_Merge.FindDuplicates(s)
    For i = 1 To c.Count
        Pairs = Pairs & c.Item(i).GetText("AmicusID1") & "-" & c.Item(i).GetText("AmicusID2") & " " & c.Item(i).GetText("Reason") & "|"
    Next i
End Function

Private Function Amicus(ByVal s As CBFakeStore, ByVal name As String, ByVal kind As String, ByVal site As String) As Long
    Amicus = s.Insert("Amici", CB_Schema.RowOf("AmicusName", name, "Kind", kind, "Website", site, "Status", "Active"))
End Function

Private Function Merge(ByVal s As CBFakeStore, ByVal a As Long, ByVal b As Long) As String
    Dim c As Collection
    Set c = New Collection
    c.Add CB_Schema.RowOf("FromID", a, "IntoID", b)
    On Error GoTo Failed
    Merge = CB_Merge.ApplyMerges(s, c)
    Exit Function
Failed:
    Merge = "ERROR " & Err.Description
End Function

Public Sub Run()
    Dim s As CBFakeStore, a As Long, b As Long, c As Long, before As String, r As TMMap, l As TMMap, i As Long
    CB_T.Start "Pairs"
    Set s = CB_TestPropose.SmallBook()                                   ' 10001 Example Rights League, 10002 Dee Lane
    CB_T.Eq Pairs(s), ""
    a = Amicus(s, "Example Rights Leage", "Organization", "")            ' 10003
    CB_T.Eq Pairs(s), "10001-10003 similar name|"
    CB_Merge.MarkNotSame s, 10003, 10001
    CB_Merge.MarkNotSame s, 10001, 10003
    CB_T.Eq s.Rows("NotSame").Count, 1
    CB_T.Eq Pairs(s), ""
    b = Amicus(s, "Something Else", "Organization", "https://www.site.example/x")   ' 10004
    c = Amicus(s, "Quite Different", "Organization", "site.example")                ' 10005
    CB_T.Eq Pairs(s), "10004-10005 same web or email domain|"
    s.Insert "People", CB_Schema.RowOf("AmicusID", b, "Email", "ann@example.org", "FirstName", "Ann")
    CB_T.Has Pairs(s), "10001-10004 same contact email; same web or email domain|"

    CB_T.Start "TwoProfessors"
    Set s = CB_TestPropose.SmallBook()
    a = Amicus(s, "Prof. Al Mann", "Individual", "")
    s.Insert "People", CB_Schema.RowOf("AmicusID", a, "Email", "al@example.edu", "FirstName", "Al")
    CB_T.Eq Pairs(s), ""
    CB_T.Start "SharedMailHost"
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10001, "Email", "x@gmail.com")
    b = Amicus(s, "Unlike", "Organization", "")
    s.Insert "People", CB_Schema.RowOf("AmicusID", b, "Email", "y@gmail.com")
    CB_T.Eq Pairs(s), ""

    CB_T.Start "Merge"
    Set s = CB_TestPropose.SmallBook()
    a = Amicus(s, "E.R. League of Example", "Organization", "https://erl.example")
    s.Update "Amici", a, CB_Schema.RowOf("Notes", "Prefers phone")
    s.Update "Amici", 10001, CB_Schema.RowOf("Website", "https://example.org", "Notes", "Big")
    CB_Apply.AddTags s, a, "3;11"
    CB_Apply.AddTags s, 10001, "11"
    s.Insert "People", CB_Schema.RowOf("AmicusID", a, "Email", "ANN@example.org", "Phone", "555-0100", "Status", "Current")     ' 10003
    s.Insert "People", CB_Schema.RowOf("AmicusID", a, "Email", "bo@example.org", "IsPrimary", "yes", "Status", "Current")       ' 10004
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Two v. Three")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", 10001, "Role", "Listed by us", "Outcome", "Contacted")
    Set r = CB_Schema.RowOf("CaseID", 1001, "AmicusID", a, "Role", "Listed by us", "Outcome", "Signed")
    r.Add "PersonIDs", "10003;10004"
    r.Add "Notes", "by phone"
    s.Insert "Listings", r
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002, "AmicusID", a, "Role", "Listed by us", "Outcome", "Declined")
    CB_T.Eq Merge(s, a, 10001), "Merged 1."
    Set r = s.Find("Amici", a)
    CB_T.Eq r.GetText("Status") & r.GetText("MergedInto"), "Merged10001"
    CB_T.Eq s.RowsWith("Aliases", "AliasName", "E.R. League of Example").Item(1).Item("AmicusID"), 10001
    CB_T.Eq s.RowsWith("AmicusTags", "AmicusID", 10001).Count, 2
    Set r = s.Find("Amici", 10001)
    CB_T.Eq r.GetText("Website"), "https://example.org"
    CB_T.Eq r.GetText("Notes"), "Big" & vbLf & "Website of A10003: https://erl.example" & vbLf & "From A10003 E.R. League of Example: Prefers phone"
    CB_T.Eq s.Find("People", 10003).GetText("Status") & s.Find("People", 10003).GetText("MergedInto"), "Merged10001"
    CB_T.EqNote s.Find("People", 10001).GetText("Phone"), "555-0100", "the kept person takes what they lacked"
    CB_T.Eq s.Find("People", 10004).GetText("AmicusID") & s.Find("People", 10004).GetText("IsPrimary"), "10001no"
    CB_T.Eq s.RowsWith("Listings", "AmicusID", 10001).Count, 2
    Set l = CB_Apply.FindListing(s, 1001, 10001, "Listed by us")
    CB_T.Eq l.GetText("Outcome"), "Signed"
    CB_T.Eq l.GetText("PersonIDs"), "10004;10001"
    CB_T.Has l.GetText("Notes"), "by phone"
    CB_T.Eq s.BackUps, 1

    CB_T.Start "MergeChain"
    b = Amicus(s, "Late Comer", "Organization", "")
    CB_T.Eq Merge(s, b, a), "Merged 1."
    CB_T.Eq s.Find("Amici", b).Item("MergedInto"), 10001
    CB_T.Start "MergeLoop"
    before = s.Dump()
    CB_T.Eq Merge(s, 10001, a), "ERROR A10001 into A10003: A10001 and A10003 already lead to the same amicus. Nothing was merged."
    CB_T.Has Merge(s, 10001, 10001), "already lead to the same amicus"
    CB_T.Has Merge(s, 10001, 77777), "no amicus A77777"
    CB_T.Eq s.Dump(), before

    CB_T.Start "DoNotContactSurvives"
    a = Amicus(s, "Leave Us Alone", "Organization", "")
    s.Update "Amici", a, CB_Schema.RowOf("Status", "Do not contact", "DncReason", "asked in 2024")
    CB_T.Eq Merge(s, a, 10001), "Merged 1."
    CB_T.Eq s.Find("Amici", 10001).GetText("Status"), "Do not contact"
    CB_T.Eq s.Find("Amici", 10001).GetText("DncReason"), "asked in 2024"

    CB_T.Start "DuplicatePeople"
    Set s = CB_TestPropose.SmallBook()
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Ann", "LastName", "POE", "Email", "ann@old.example")
    CB_T.Eq CB_Merge.FindDuplicatePeople(s).Count, 1
    CB_T.Eq CB_Merge.FindDuplicatePeople(s).Item(1).GetText("Reason"), "same name"
    CB_Merge.MergePeople s, 10003, 10001
    CB_T.Eq s.Find("People", 10001).GetText("PreviousEmails"), "ann@old.example"
    CB_T.Eq CB_Merge.FindDuplicatePeople(s).Count, 0
End Sub
