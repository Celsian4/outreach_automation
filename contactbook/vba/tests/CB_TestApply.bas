Attribute VB_Name = "CB_TestApply"
Option Explicit

Private Function EmptyBook() As CBFakeStore
    Dim s As CBFakeStore
    Set s = CB_TestSheets.SeededStore()
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Doe v. Sample", "Kind", "Outreach", "BriefDue", "2026-06-01")
    Set EmptyBook = s
End Function

' Proposes, writes both review grids, reads them back.
Public Function Reviewed(ByVal s As CBFakeStore, ByVal g As CBGrid) As TMMap
    Dim p As TMMap
    Set p = CB_TestPropose.Proposal(s, g)
    Set Reviewed = CB_Apply.ReadReview(CB_Apply.ReviewGrid(p), CB_Apply.CategoryGrid(p))
End Function

Private Function ApplyText(ByVal s As CBFakeStore, ByVal rev As TMMap) As String
    On Error GoTo Failed
    ApplyText = CB_Apply.Apply(s, rev, 1001, "past.xlsx")
    Exit Function
Failed:
    ApplyText = "ERROR " & Err.Description
End Function

Private Function TagsOf(ByVal s As CBFakeStore, ByVal id As Long) As String
    Dim c As Collection, i As Long
    Set c = s.RowsWith("AmicusTags", "AmicusID", id)
    For i = 1 To c.Count
        TagsOf = TagsOf & s.Find("Tags", c.Item(i).Item("TagID")).GetText("TagName") & "|"
    Next i
End Function

Public Sub Run()
    Dim s As CBFakeStore, rev As TMMap, msg As String, before As String, g As CBGrid, r As TMMap, c As Collection, i As Long
    CB_T.Start "ApplySample"
    Set s = EmptyBook()
    msg = ApplyText(s, Reviewed(s, CB_TestSheets.Sample("Organization")))
    CB_T.Eq msg, "Added 2 amici and 4 people; matched 0; 2 newly listed on C1001 Doe v. Sample, 0 already there."
    CB_T.Eq s.Rows("Amici").Count, 2
    CB_T.Eq s.Find("Amici", 10001).GetText("Kind"), "Organization"
    CB_T.Eq TagsOf(s, 10001), "Advocacy organization|"
    CB_T.Eq TagsOf(s, 10002), "Academic|"
    CB_T.Eq s.BackUps, 1
    Set r = CB_Apply.FindListing(s, 1001, 10001, "Listed by us")
    CB_T.Eq r.GetText("Outcome"), "Signed"
    CB_T.Eq r.GetText("PersonIDs"), "10001;10003"
    CB_T.Eq r.GetText("Category"), "Advocacy Organizations"
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10002, "Listed by us").GetText("Outcome"), "Declined"
    CB_T.Truth Not CB_Apply.FindListing(s, CB_Cases.FindCase(s, "Smith vs. Example"), 10001, "Filed amicus brief") Is Nothing, "past case listed"
    Set r = s.Find("People", 10001)
    CB_T.Eq r.GetText("FirstName") & r.GetText("LastName") & r.GetText("Title") & r.GetText("IsPrimary"), "AnnPoeLegal Directoryes"
    CB_T.Eq r.GetText("LastConfirmed"), "2026-06-01"
    CB_T.EqNote s.Find("People", 10002).GetText("Email"), "bo@example.org", "address from the notes"
    CB_T.Eq s.Find("People", 10003).GetText("IsPrimary"), "no"
    CB_T.Eq s.Rows("ChangeLog").Count, 2
    CB_T.Eq s.Rows("ChangeLog").Item(2).GetText("ActionName") & " " & s.Rows("ChangeLog").Item(2).GetText("AfterText"), "imported A10001 P10001 P10002 P10003 A10002 P10004"

    CB_T.Start "ImportTwice"
    before = CStr(s.Rows("Listings").Count) & "," & s.Rows("People").Count & "," & s.Rows("Amici").Count & "," & s.Rows("Aliases").Count & "," & s.Rows("Cases").Count
    msg = ApplyText(s, Reviewed(s, CB_TestSheets.Sample("Organization")))
    CB_T.Has msg, "matched 2; 0 newly listed on C1001 Doe v. Sample, 2 already there"
    CB_T.Eq CStr(s.Rows("Listings").Count) & "," & s.Rows("People").Count & "," & s.Rows("Amici").Count & "," & s.Rows("Aliases").Count & "," & s.Rows("Cases").Count, before
    CB_T.Eq s.Find("Amici", 10001).GetText("Notes"), "Also try Bo Roe bo@example.org"

    CB_T.Start "ImportShifted"
    Set g = New CBGrid
    g.Init 5
    g.AddRow Array("Organization", "Contact", "Role", "Email", "Status")
    g.AddRow Array("Advocacy Organizations")
    g.AddRow Array("Added Above", "Al Fay", "Head", "al@added.example", "")
    g.AddRow Array("Example Rights League", "Ann Poe", "Legal Director", "ann@example.org", "Declined")
    msg = ApplyText(s, Reviewed(s, g))
    CB_T.Eq s.Rows("Amici").Count, 3
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10001, "Listed by us").GetText("Outcome"), "Declined"
    CB_T.Eq s.RowsWith("Listings", "CaseID", 1001).Count, 3
    CB_T.Start "BlankStatusKeepsOutcome"
    g.SetCell 4, 5, ""
    msg = ApplyText(s, Reviewed(s, g))
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10001, "Listed by us").GetText("Outcome"), "Declined"

    CB_T.Start "ChangedEmail"
    s.Update "People", 10001, CB_Schema.RowOf("EmailStatus", "valid", "EmailChecked", "2026-05-01")
    g.SetCell 4, 4, "ann@new.example"
    Set rev = Reviewed(s, g)
    msg = ApplyText(s, rev)
    Set r = s.Find("People", 10001)
    CB_T.Eq r.GetText("Email"), "ann@new.example"
    CB_T.Eq r.GetText("PreviousEmails"), "ann@example.org"
    CB_T.Eq r.GetText("EmailStatus") & r.GetText("EmailChecked"), ""
    CB_T.Start "ChangeRefused"
    g.SetCell 4, 4, "ann@older.example"
    Set rev = Reviewed(s, g)
    rev.Item("Rows").Item(3).Add "TakeChanges", "no"
    msg = ApplyText(s, rev)
    CB_T.Eq s.Find("People", 10001).GetText("Email"), "ann@new.example"
    CB_T.Eq s.Find("People", 10001).GetText("PreviousEmails"), "ann@example.org; ann@older.example"

    CB_T.Start "StillPossible"
    Set s = CB_TestPropose.SmallBook()
    Set g = New CBGrid
    g.Init 3
    g.AddRow Array("Organization", "Contact", "Email")
    g.AddRow Array("Example Rights Leage", "Al", "")
    g.AddRow Array("Lone Name")
    before = s.Dump()
    CB_T.Eq ApplyText(s, Reviewed(s, g)), "ERROR 2 rows still need a choice (rows 2, 3). Nothing was saved."
    CB_T.Eq s.Dump(), before
    Set rev = Reviewed(s, g)
    rev.Item("Rows").Item(1).Add "Action", "Match A10001"
    rev.Item("Rows").Item(2).Add "Action", "Match A77777"
    CB_T.Eq ApplyText(s, rev), "ERROR Row 3: the book has no amicus A77777."
    rev.Item("Rows").Item(2).Add "Action", "new"
    CB_T.Has ApplyText(s, rev), "Added 1 amicus and 1 person; matched 1"
    CB_T.EqNote s.RowsWith("Aliases", "AliasName", "Example Rights Leage").Count, 1, "the sheet's spelling is remembered"

    CB_T.Start "AppliedTwice"
    CB_T.Eq ApplyText(s, rev), "ERROR Row 3: the book already has Lone Name. Use Match A10003, or New anyway for a second one with that name."
    rev.Item("Rows").Item(2).Add "Action", "New anyway"
    CB_T.Has ApplyText(s, rev), "Added 1 amicus and 0 people"

    CB_T.Start "BadOutcome"
    Set rev = Reviewed(s, CB_TestSheets.Sample("Name"))
    rev.Item("Rows").Item(2).Add "Outcome", "Singed"
    CB_T.Has ApplyText(s, rev), "Row 3: the outcome ""Singed"" must be"

    CB_T.Start "MarkedCategory"
    Set s = EmptyBook()
    Set g = CB_TestSheets.Sample("Organization")
    g.AddRow Array("Veterans Groups")
    g.AddRow Array("Vets First", "Vi Orr", "", "vi@vets.example")
    Set rev = Reviewed(s, g)
    CB_T.Eq rev.Item("Rows").Item(6).GetText("Action"), "Decide"
    rev.Item("Rows").Item(6).Add "Action", "Category"
    msg = ApplyText(s, rev)
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10003, "Listed by us").GetText("Category"), "Veterans Groups"
    CB_T.Eq TagsOf(s, 10003), "Veterans Groups|"
    CB_T.EqNote s.RowsWith("CategoryMap", "Label", "Veterans Groups").Count, 1, "remembered"

    CB_T.Start "ReallyAnAmicus"
    Set s = EmptyBook()
    Set g = CB_TestSheets.Sample("Organization")
    g.AddRow Array("Veterans Groups")
    g.AddRow Array("Vets First", "Vi Orr", "", "vi@vets.example")
    g.SetFormat 7, "bold"
    Set rev = Reviewed(s, g)
    CB_T.Eq rev.Item("Rows").Item(6).GetText("Action"), "Category"
    rev.Item("Rows").Item(6).Add "Action", "New"
    msg = ApplyText(s, rev)
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10003, "Listed by us").GetText("Category"), "Academics"
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10004, "Listed by us").GetText("Category"), "Academics"
    CB_T.EqNote s.RowsWith("CategoryMap", "Label", "Veterans Groups").Count, 0, "not kept as a category"

    CB_T.Start "ThisImportOnly"
    Set s = EmptyBook()
    Set g = New CBGrid
    g.Init 2
    g.AddRow Array("Organization", "Contact")
    g.AddRow Array("Misc")
    g.AddRow Array("Prof. Al Mann", "")
    g.AddRow Array("Some League", "Bo Roe")
    Set rev = Reviewed(s, g)
    rev.Item("Categories").Item(1).Add "Remember", "no"
    rev.Item("Categories").Item(1).Add "Tags", "Academic; Privacy"
    rev.Item("Rows").Item(2).Add "Action", "New"
    msg = ApplyText(s, rev)
    CB_T.Eq s.RowsWith("CategoryMap", "Label", "Misc").Count, 0
    CB_T.Eq TagsOf(s, 10001), "Academic|Privacy|"
    CB_T.Start "IndividualGetsSelf"
    CB_T.Eq s.Find("Amici", 10001).GetText("Kind"), "Individual"
    CB_T.Eq s.Find("People", 10001).GetText("Title"), "Self"
    CB_T.Eq s.Find("People", 10001).GetText("LastName"), "Mann"

    CB_T.Start "SkippedWithItsPeople"
    Set s = EmptyBook()
    Set rev = Reviewed(s, CB_TestSheets.Sample("Organization"))
    rev.Item("Rows").Item(2).Add "Action", "Skip"
    msg = ApplyText(s, rev)
    CB_T.Eq s.Rows("Amici").Count, 1
    CB_T.Eq s.Rows("People").Count, 1

    CB_T.Start "FailsHalfway"
    Set s = EmptyBook()
    Set rev = Reviewed(s, CB_TestSheets.Sample("Organization"))
    before = s.Dump()
    s.FailOnInsert 5
    msg = ApplyText(s, rev)
    CB_T.Has msg, "The database stopped answering. Nothing was saved."
    CB_T.Eq s.Dump(), before
End Sub
