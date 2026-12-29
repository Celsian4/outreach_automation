Attribute VB_Name = "CB_TestReview"
' One test for each problem the independent review found.
Option Explicit

Private Function Sheet(ByVal heads As Variant) As CBGrid
    Dim g As CBGrid
    Set g = New CBGrid
    g.Init UBound(heads) + 1
    g.AddRow heads
    Set Sheet = g
End Function

Private Function Bring(ByVal s As CBFakeStore, ByVal rev As TMMap) As String
    On Error GoTo Failed
    Bring = CB_Apply.Apply(s, rev, 1001, "past.xlsx")
    Exit Function
Failed:
    Bring = "ERROR " & Err.Description
End Function

Private Function PeopleOf(ByVal s As CBFakeStore, ByVal id As Long) As String
    Dim c As Collection, i As Long
    Set c = s.RowsWith("People", "AmicusID", id)
    For i = 1 To c.Count
        PeopleOf = PeopleOf & CB_Text.FullName(c.Item(i)) & "," & c.Item(i).GetText("Title") & "," & c.Item(i).GetText("Email") & "|"
    Next i
End Function

Private Function StampError(ByVal g As CBGrid, ByVal mark As String) As String
    On Error GoTo Failed
    CB_Flow.CheckStamp g, mark, "Duplicates"
    Exit Function
Failed:
    StampError = Err.Description
End Function

Private Function SaveAll(ByVal s As CBFakeStore, ByVal grids As TMMap) As String
    On Error GoTo Failed
    SaveAll = CB_Edit.SaveTables(s, grids)
    Exit Function
Failed:
    SaveAll = "ERROR " & Err.Description
End Function

Private Function AllTables(ByVal s As CBFakeStore) As TMMap
    Dim out As TMMap, names As Variant, i As Long
    Set out = New TMMap
    names = Split(CB_Edit.EDIT_TABLES, " ")
    For i = 0 To UBound(names)
        out.Add names(i), CB_Edit.TableGrid(s, names(i))
    Next i
    Set AllTables = out
End Function

Private Function Rules(ByVal kind As String, ByVal value As String) As Collection
    Dim out As Collection
    Set out = New Collection
    out.Add CB_Schema.RowOf("RuleKind", kind, "RuleValue", value)
    Set Rules = out
End Function

Public Sub Run()
    Dim s As CBFakeStore, g As CBGrid, rev As TMMap, text As String, grids As TMMap, l As TMMap, r As TMMap, id As Long, id2 As Long, saved As String, c As Collection

    CB_T.Start "SheetFromAnotherBook"
    Set g = Sheet(Array("ID 1", "", CB_Flow.StampText("C:\Trial.accdb", "C1001")))
    CB_T.Eq StampError(g, CB_Flow.StampText("C:\Trial.accdb", "C1001")), ""
    CB_T.Has StampError(g, CB_Flow.StampText("C:\Real.accdb", "C1001")), "The Duplicates sheet was made for C:\Trial.accdb, C1001, not for C:\Real.accdb, C1001"
    CB_T.Has StampError(g, CB_Flow.StampText("C:\Trial.accdb", "C1002")), "not for C:\Trial.accdb, C1002"
    CB_T.Has StampError(Sheet(Array("ID 1")), CB_Flow.StampText("C:\Real.accdb", "")), "The Duplicates sheet is empty"

    CB_T.Start "SecondContactKeepsSigned"
    Set s = CB_TestPropose.SmallBook()
    Set g = Sheet(Array("Organization", "Contact", "Email", "Status"))
    g.AddRow Array("Example Rights League", "Ann Poe", "ann@example.org", "Signed")
    g.AddRow Array("Example Rights League", "Bo Roe", "bo@example.org", "Contacted")
    text = Bring(s, CB_TestApply.Reviewed(s, g))
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10001, "Listed by us").GetText("Outcome"), "Signed"
    g.SetCell 2, 4, "Interested"
    text = Bring(s, CB_TestApply.Reviewed(s, g))
    CB_T.EqNote CB_Apply.FindListing(s, 1001, 10001, "Listed by us").GetText("Outcome"), "Interested", "a later import still corrects it"

    CB_T.Start "SelfTestGivesTheDateBack"
    saved = CB_Schema.FixedToday
    CB_Schema.FixedToday = "2027-01-05"
    text = CB_SelfTest.Scenario(New CBFakeStore, Nothing, "")
    CB_T.Eq CB_Schema.FixedToday, "2027-01-05"
    CB_Schema.FixedToday = saved

    CB_T.Start "RenamedTag"
    Set s = CB_TestPropose.SmallBook()
    id = s.RowsWith("Tags", "TagName", "Press").Item(1).Item("TagID")
    s.Update "Cases", 1001, CB_Schema.RowOf("TopicTags", "Privacy; Press")
    s.Insert "ListRules", CB_Schema.RowOf("CaseID", 1001, "RuleOrder", 1, "RuleKind", "Include tag", "RuleValue", "Non-profit; Press")
    s.Insert "ListRules", CB_Schema.RowOf("CaseID", 1001, "RuleOrder", 2, "RuleKind", "Include past outcome", "RuleValue", "Signed, in cases tagged Press")
    s.Insert "ListRules", CB_Schema.RowOf("CaseID", 1001, "RuleOrder", 3, "RuleKind", "Include amicus", "RuleValue", "Press")
    Set grids = AllTables(s)
    grids.Item("Tags").SetCell id + 1, 2, "Media"
    text = SaveAll(s, grids)
    CB_T.Has text, "Tags: 0 added, 1 changed"
    CB_T.Eq s.RowsWith("Tags", "TagName", "Press").Count, 0
    CB_T.Eq s.RowsWith("CategoryMap", "Label", "Press organizations").Item(1).GetText("TagIDs"), CStr(id)
    CB_T.Eq s.Find("Cases", 1001).GetText("TopicTags"), "Privacy; Media"
    CB_T.Eq s.Find("ListRules", 1).GetText("RuleValue"), "Non-profit; Media"
    CB_T.Eq s.Find("ListRules", 2).GetText("RuleValue"), "Signed, in cases tagged Media"
    CB_T.EqNote s.Find("ListRules", 3).GetText("RuleValue"), "Press", "an amicus called Press"
    CB_T.Start "DeletedOrRepeatedTag"
    Set grids = AllTables(s)
    grids.Item("Tags").SetCell id + 1, 5, "x"
    saved = s.Dump()
    CB_T.Has SaveAll(s, grids), "the tag Media is still in the Category map"
    Set grids = AllTables(s)
    grids.Item("Cases").SetCell 2, 9, "Petitioner"
    grids.Item("Tags").AddRow Array("", "media", "Type", "")
    CB_T.Has SaveAll(s, grids), "there is already a tag called media"
    CB_T.EqNote s.Dump(), saved, "all the sheets or none"

    CB_T.Start "SkippedSecondContact"
    Set s = CB_TestPropose.SmallBook()
    Set g = Sheet(Array("Organization", "Contact", "Email"))
    g.AddRow Array("New League", "Al Fay; Bo Roe", "")
    g.AddRow Array("", "Cy Dunn", "cy@new.example")
    Set rev = CB_TestApply.Reviewed(s, g)
    rev.Item("Rows").Item(2).Add "Action", "Skip"
    text = Bring(s, rev)
    CB_T.Eq PeopleOf(s, 10003), "Al Fay,,|Cy Dunn,,cy@new.example|"

    CB_T.Start "SharedInbox"
    Set s = CB_TestPropose.SmallBook()
    Set g = Sheet(Array("Organization", "Contact", "Email", "Role"))
    g.AddRow Array("New League", "Al Fay", "info@new.example", "Staff")
    g.AddRow Array("", "Bo Roe", "info@new.example", "Chair")
    text = Bring(s, CB_TestApply.Reviewed(s, g))
    CB_T.Eq PeopleOf(s, 10003), "Al Fay,Staff,info@new.example|Bo Roe,Chair,info@new.example|"
    Set g = Sheet(Array("Organization", "Contact", "Email", "Role"))
    g.AddRow Array("New League", "Zed New", "info@new.example", "Director")
    Set rev = CB_TestApply.Reviewed(s, g)
    CB_T.Eq rev.Item("Rows").Item(1).GetText("Differences"), "New contact (that email is also Al Fay's)"
    g.SetCell 2, 2, "A. Fay"
    CB_T.EqNote CB_TestApply.Reviewed(s, g).Item("Rows").Item(1).GetText("Differences"), "Role: Staff to Director", "an initial is the same person"
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Other League", "Status", "Active"))
    s.Insert "People", CB_Schema.RowOf("AmicusID", id, "FirstName", "Di", "LastName", "Orr", "Email", "info@new.example")
    CB_Merge.MergeAmici s, id, 10003
    CB_T.Has PeopleOf(s, 10003), "Di Orr,,info@new.example|"
    CB_T.Eq s.Find("People", s.Rows("People").Count + 10000).GetText("Status"), ""

    CB_T.Start "TitleAfterComma"
    Set s = CB_TestPropose.SmallBook()
    Set g = Sheet(Array("Organization", "Contact", "Email"))
    g.AddRow Array("New League", "Al Fay, Legal Director", "al@new.example")
    g.AddRow Array("Next League", "van der Berg, Bo", "bo@next.example")
    Set rev = CB_TestApply.Reviewed(s, g)
    CB_T.Eq rev.Item("Rows").Item(1).GetText("Contact") & "/" & rev.Item("Rows").Item(1).GetText("Role"), "Al Fay/Legal Director"
    CB_T.Has rev.Item("Rows").Item(1).GetText("Notes"), "Contact as written: Al Fay, Legal Director"
    text = Bring(s, rev)
    CB_T.Eq s.Find("People", 10003).GetText("FirstName") & "/" & s.Find("People", 10003).GetText("LastName"), "Al/Fay"
    CB_T.Eq s.Find("People", 10004).GetText("FirstName") & "/" & s.Find("People", 10004).GetText("LastName"), "Bo/van der Berg"

    CB_T.Start "OutcomeInLowerCase"
    Set rev = CB_TestApply.Reviewed(s, g)
    rev.Item("Rows").Item(1).Add "Outcome", "no RESPONSE"
    text = Bring(s, rev)
    CB_T.Eq CB_Apply.FindListing(s, 1001, 10003, "Listed by us").GetText("Outcome"), "No response"

    CB_T.Start "NoAnswerIsNotDeclined"
    Set g = Sheet(Array("Organization", "Contact", "Email", "Status"))
    g.AddRow Array("Any League", "Al", "", "No answer")
    CB_T.Eq CB_TestApply.Reviewed(s, g).Item("Rows").Item(1).GetText("Outcome"), "No response"
    g.SetCell 2, 4, "No idea yet"
    CB_T.Eq CB_TestApply.Reviewed(s, g).Item("Rows").Item(1).GetText("Outcome"), "Listed"
    g.SetCell 2, 4, "No, too busy"
    CB_T.Eq CB_TestApply.Reviewed(s, g).Item("Rows").Item(1).GetText("Outcome"), "Declined"
    CB_T.Has CB_TestApply.Reviewed(s, g).Item("Rows").Item(1).GetText("Reason"), "status ""No, too busy"" read as Declined"

    CB_T.Start "UndatedCaseDoesntOverwrite"
    Set s = CB_TestPropose.SmallBook()
    s.Update "Cases", 1001, CB_Schema.RowOf("BriefDue", "")
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "2026-12-23")
    Set g = Sheet(Array("Organization", "Contact", "Email"))
    g.AddRow Array("Example Rights League", "Ann Poe", "ann@old.example")
    Set rev = CB_TestApply.Reviewed(s, g)
    CB_T.Eq rev.Item("Rows").Item(1).GetText("TakeChanges"), "no"
    CB_T.Has rev.Item("Rows").Item(1).GetText("Reason"), "this case has no BriefDue date"
    CB_T.Eq s.Find("Cases", CB_Flow.AddCase(s, "New v. Case", "June 1, 2027")).GetText("BriefDue"), "2027-06-01"

    CB_T.Start "DoNotContactElsewhere"
    Set s = CB_TestPropose.SmallBook()
    s.Update "Amici", 10002, CB_Schema.RowOf("Status", "Do not contact")
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Scholars Group", "Status", "Active"))
    s.Insert "People", CB_Schema.RowOf("AmicusID", id, "FirstName", "Dee", "LastName", "Lane", "Email", "DEE@example.edu")
    Set r = CB_Lists.BuildList(s, Rules("Include amicus", "A10003"), 1001).Item("Rows").Item(1)
    CB_T.Has r.GetText("Flags"), "Dee Lane: same email as Prof. Dee Lane, marked Do not contact"
    CB_T.EqNote r.Item("Ticked").Count, 0, "only picked by hand"

    CB_T.Start "CurrentContactSurvivesMerge"
    Set s = CB_TestPropose.SmallBook()
    s.Update "People", 10001, CB_Schema.RowOf("Status", "Left")
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "ERL Two", "Status", "Active"))
    id2 = s.Insert("People", CB_Schema.RowOf("AmicusID", id, "FirstName", "Ann", "LastName", "Poe", "Email", "ann@example.org"))
    s.Update "People", id2, CB_Schema.RowOf("Status", "Current")
    CB_Merge.MergeAmici s, id, 10001
    CB_T.Eq s.Find("People", 10001).GetText("Status"), "Current"
    CB_T.Has s.Find("People", 10001).GetText("Notes"), "Was marked Left before a merge"

    CB_T.Start "TwoNamesakesOnOneSheet"
    Set s = CB_TestPropose.SmallBook()
    Set g = Sheet(Array("Organization", "Contact", "Email"))
    g.AddRow Array("Justice Now", "Al Fay", "al@one.example")
    g.AddRow Array("Justice Now", "Bo Roe", "bo@two.example")
    Set rev = CB_TestApply.Reviewed(s, g)
    rev.Item("Rows").Item(2).Add "Action", "New anyway"
    CB_T.Has Bring(s, rev), "Added 2 amici and 2 people"

    CB_T.Start "RoleWithoutContact"
    Set s = CB_TestPropose.SmallBook()
    Set g = Sheet(Array("Organization", "Role", "Phone"))
    g.AddRow Array("Lone League", "General Counsel", "555-0100")
    text = Bring(s, CB_TestApply.Reviewed(s, g))
    CB_T.Eq s.Find("Amici", 10003).GetText("Notes"), "Contact without a name: General Counsel 555-0100"

    CB_T.Start "PrefixOnce"
    s.Update "People", 10001, CB_Schema.RowOf("Prefix", "Ms.")
    Set c = CB_Lists.ReadList(s, CB_Lists.ListGrid(CB_Lists.BuildList(s, Rules("Include amicus", "A10001"), 1001))).Item("Entries")
    CB_T.Eq CB_Sheets.AttorneyGrid(s, c, 1001).Text(3, 2), "Ms. Ann Poe"
End Sub
