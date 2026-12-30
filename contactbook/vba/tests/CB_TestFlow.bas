Attribute VB_Name = "CB_TestFlow"
Option Explicit

Private Function Try(ByVal what As String, ByVal s As CBFakeStore, ByVal g As CBGrid) As String
    On Error GoTo Failed
    Select Case what
    Case "duplicates"
        Try = CB_Flow.ApplyDuplicates(s, g)
    Case "list"
        Try = CB_Flow.ListSummary(CB_Flow.BuildFromRules(s, g, 1001))
    Case Else
        Try = CB_Edit.SaveTable(s, what, g)
    End Select
    Exit Function
Failed:
    Try = "ERROR " & Err.Description
End Function

Private Function EditError(ByVal s As CBFakeStore, ByVal id As Long, ByVal fields As TMMap, ByVal person As Boolean) As String
    On Error GoTo Failed
    If person Then
        CB_Edit.SavePerson s, id, 10001, fields
    Else
        CB_Edit.SaveAmicus s, id, fields
    End If
    Exit Function
Failed:
    EditError = Err.Description
End Function

Private Function Found(ByVal s As CBFakeStore, ByVal text As String) As String
    Dim c As Collection, i As Long
    Set c = CB_Edit.Search(s, text)
    For i = 1 To c.Count
        Found = Found & c.Item(i).GetText("AmicusID") & " " & c.Item(i).GetText("Why") & "|"
    Next i
End Function

Private Sub Edits()
    Dim s As CBFakeStore, f As TMMap, id As Long, p As TMMap, g As CBGrid, before As String, finder As CBFinder
    CB_T.Start "Search"
    Set s = CB_TestPropose.SmallBook()
    CB_Apply.AddTags s, 10002, "1"
    CB_T.Eq Found(s, "rights"), "10001 name|"
    CB_T.Eq Found(s, "erl"), "10001 also known as ERL|"
    CB_T.Eq Found(s, "ANN@"), "10001 contact Ann Poe ann@example.org|"
    CB_T.Eq Found(s, "academic"), "10002 tag Academic|"
    CB_T.Eq Found(s, "a10002"), "10002 ID|"
    CB_T.Eq Found(s, "P10001"), "10001 contact Ann Poe ann@example.org|"
    CB_T.Eq Found(s, "ann@example.org; "), "10001 contact Ann Poe ann@example.org|"
    CB_T.EqNote Found(s, ";"), "", "nothing left to look for"
    CB_T.EqNote Found(s, "acad"), "10002 tag Academic|", "a tag while it is typed"
    CB_T.EqNote Found(s, "demic"), "", "but only from its start"
    s.Insert "Amici", CB_Schema.RowOf("AmicusName", "Civil Copyrights Group", "Status", "Active")
    CB_T.EqNote Found(s, "right"), "10001 name|10003 name|", "words that start with it come first"
    s.Update "Amici", 10003, CB_Schema.RowOf("Status", "Merged", "MergedInto", 10002)
    CB_T.EqNote Found(s, "copyr"), "10002 name|", "the one it was merged into"
    CB_T.Eq Found(s, "A10003"), "10002 ID|"
    CB_T.Eq Found(s, "zzz") & Found(s, "") & Found(s, "A19999"), ""

    CB_T.Start "FinderReload"
    Set finder = New CBFinder
    finder.Load s
    s.Update "Amici", 10001, CB_Schema.RowOf("AmicusName", "Sample Fund")
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Newt", "Status", "Current")
    CB_T.Eq finder.Find("sample").Count & finder.Find("newt").Count, "00"
    finder.Reload s, 10001
    CB_T.Eq finder.Find("sample").Count & finder.Find("newt").Count & finder.Find("rights league").Count, "110"
    CB_T.Eq finder.Find("erl").Item(1).GetText("Name") & finder.Find("P10001").Item(1).GetText("Name"), "Sample FundSample Fund"
    Set s = CB_TestPropose.SmallBook()

    CB_T.Start "SaveAmicus"
    Set f = CB_Schema.RowOf("AmicusName", "Rights League of Example", "Kind", "organization", "Status", "Active", "Tags", "Press; Non-profit")
    f.Add "Aliases", "ERL; RLE"
    CB_T.Eq EditError(s, 10001, f, False), ""
    CB_T.EqNote CB_Reports.Profile(s, 10001).GetText("Aliases"), "ERL; RLE; Example Rights League", "the old name still finds it"
    CB_T.Has CB_Reports.Profile(s, 10001).GetText("Tags"), "Press"
    f.Add "Tags", "Press"
    f.Add "Aliases", "RLE"
    CB_T.Eq EditError(s, 10001, f, False), ""
    CB_T.Eq CB_Reports.Profile(s, 10001).GetText("Tags") & CB_Reports.Profile(s, 10001).GetText("Aliases"), "PressRLE"
    before = s.Dump()
    f.Add "Tags", "Pres"
    CB_T.Has EditError(s, 10001, f, False), "no tag ""Pres"""
    f.Add "Tags", ""
    f.Add "Status", "Merged"
    CB_T.Has EditError(s, 10001, f, False), "Status must be one of: Active, Do not contact, Defunct"
    f.Add "Status", "Active"
    f.Add "AmicusName", " "
    CB_T.Has EditError(s, 10001, f, False), "needs a name"
    CB_T.Eq s.Dump(), before
    f.Add "AmicusName", "Brand New"
    CB_T.Eq CB_Edit.SaveAmicus(s, 0, f), 10003

    CB_T.Start "SavePerson"
    s.Update "People", 10001, CB_Schema.RowOf("EmailStatus", "valid")
    Set f = CB_Schema.RowOf("FirstName", "Ann", "LastName", "Poe", "Email", "ann@new.example", "Status", "Current")
    f.Add "IsPrimary", "yes"
    f.Add "Confirmed", "yes"
    id = CB_Edit.SavePerson(s, 10001, 0, f)
    Set p = s.Find("People", 10001)
    CB_T.Eq p.GetText("Email") & p.GetText("PreviousEmails") & p.GetText("EmailStatus") & p.GetText("LastConfirmed"), "ann@new.exampleann@example.org2026-12-23"
    f.Add "FirstName", "Bo"
    f.Add "Email", "bo@example.org"
    id = CB_Edit.SavePerson(s, 0, 10001, f)
    CB_T.EqNote s.Find("People", 10001).GetText("IsPrimary"), "no", "one primary contact"
    CB_T.Eq s.Find("People", id).GetText("IsPrimary") & s.Find("People", id).GetText("AmicusID"), "yes10001"
    f.Add "Email", "bo at example"
    CB_T.Has EditError(s, id, f, True), "isn't an email address"

    CB_T.Start "Tables"
    Set s = CB_TestPropose.SmallBook()
    before = s.Dump()
    Set g = CB_Edit.TableGrid(s, "Cases")
    CB_T.Eq g.Text(2, 1), "C1001"
    CB_T.Eq Try("Cases", s, g), "Cases: 0 added, 0 changed, 0 deleted"
    CB_T.Eq s.Dump(), before
    g.SetCell 2, g.ColumnOf("Decided"), "June 5, 2026"
    CB_T.Eq Try("Cases", s, g), "Cases: 0 added, 1 changed, 0 deleted"
    CB_T.Eq s.Find("Cases", 1001).GetText("Decided"), "2026-06-05"
    g.SetCell 2, g.ColumnOf("Decided"), "soon"
    CB_T.Eq Try("Cases", s, g), "ERROR Cases sheet, row 2: Decided must be a date such as 2026-06-01, not ""soon"". Nothing was saved."
    Set g = CB_Edit.TableGrid(s, "Cases")
    g.SetCell 2, g.ColumnOf("Delete"), "x"
    CB_T.Has Try("Cases", s, g), "can't be deleted"
    Set g = CB_Edit.TableGrid(s, "CategoryMap")
    CB_T.Has g.Text(2, 3), "Academic"
    g.SetCell 2, 3, "Academic; Privacy"
    g.SetCell 3, g.ColumnOf("Delete"), "x"
    g.AddRow Array("", "Veterans", "Veterans group", "")
    CB_T.Eq Try("CategoryMap", s, g), "CategoryMap: 1 added, 1 changed, 1 deleted"
    CB_T.Eq s.RowsWith("Tags", "TagName", "Veterans group").Count, 1
    CB_Apply.AddTags s, 10001, "1"
    Set g = CB_Edit.TableGrid(s, "Tags")
    g.SetCell 2, g.ColumnOf("Delete"), "x"
    CB_T.Has Try("Tags", s, g), "still on some amici"
    Set g = CB_Edit.TableGrid(s, "Settings")
    g.SetCell 2, 3, "high"
    CB_T.Has Try("Settings", s, g), "match_threshold must be a number"
End Sub

Public Sub Run()
    Dim s As CBFakeStore, both As TMMap, g As CBGrid, list As TMMap, folder As String, text As String, review As CBGrid, r As Long
    CB_T.Start "MainFlowWithFakes"
    Set s = CB_TestSheets.SeededStore()
    CB_T.Eq CB_Flow.CaseFor(s, "Doe v. Sample"), 0
    CB_T.Eq CB_Flow.AddCase(s, "Doe v. Sample", ""), 1001
    CB_T.Eq CB_Flow.CaseFor(s, "doe vs sample") & CB_Flow.CaseFor(s, "c1001"), "10011001"
    Set both = CB_Flow.StartImport(s, CB_TestSheets.Sample("Organization"), 1001, CB_Import.GuessFields(s, CB_TestSheets.Sample("Organization")))
    Set review = both.Item("Review")
    text = CB_Flow.ApplyReview(s, review, both.Item("Categories"), 1001, "past.xlsx", False, "")
    CB_T.Has text, "Added 2 amici"
    s.Insert "Amici", CB_Schema.RowOf("AmicusName", "Exmaple Rights League", "Kind", "Organization", "Status", "Active")
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10001, "FirstName", "Cy", "LastName", "Dunn", "Email", "cy@other.example")

    Set g = CB_Flow.DuplicatesGrid(s)
    CB_T.Eq g.RowCount(), 3
    CB_T.Eq g.Text(2, 1) & g.Text(2, 3) & g.Text(3, 1) & g.Text(3, 3), "A10001A10003P10003P10005"
    g.SetCell 2, 7, "A10002"
    CB_T.Has Try("duplicates", s, g), "Duplicates row 2: Merged into must be A10001 or A10003"
    g.SetCell 2, 7, "a10001"
    g.SetCell 3, 7, "P10003"
    CB_T.Eq Try("duplicates", s, g), "Merged 2."
    CB_T.EqNote Try("duplicates", s, g), "Nothing to merge.", "pairs that are one already are passed over"
    CB_T.Eq s.Find("People", 10003).GetText("PreviousEmails"), "cy@other.example"
    CB_T.Eq CB_Flow.DuplicatesGrid(s).RowCount(), 1
    s.Insert "Amici", CB_Schema.RowOf("AmicusName", "Example Rights Leage", "Status", "Active")
    Set g = CB_Flow.DuplicatesGrid(s)
    g.SetCell 2, 7, "Not the same"
    CB_T.Eq Try("duplicates", s, g), "Merged 0. Marked 1 as not the same."
    CB_T.Eq CB_Flow.DuplicatesGrid(s).RowCount(), 1

    CB_T.Start "RulesAreKept"
    Set g = CB_Flow.RulesGrid(s, 1001)
    CB_T.EqNote Try("list", s, g), "2 amici on the list.", "no rules: just the ones on the case already"
    g.SetCell 2, 1, "Include tag"
    g.SetCell 2, 2, "Advocacy organization; Academic"
    CB_T.Eq Try("list", s, g), "2 amici on the list."
    CB_T.Eq CB_Flow.RulesGrid(s, 1001).Text(2, 2), "Advocacy organization; Academic"
    g.SetCell 3, 1, "Include tag"
    g.SetCell 3, 2, "Nope"
    CB_T.Has Try("list", s, g), "Rule 2: the book has no tag"
    CB_T.EqNote s.Rows("ListRules").Count, 1, "a broken rule doesn't replace the saved ones"
    g.SetCell 3, 1, ""
    g.SetCell 3, 2, ""
    Set list = CB_Flow.BuildFromRules(s, g, 1001)
    CB_T.Has CB_Flow.SaveListSheet(s, list.Item("List"), 1001), "Saved the list of C1001 Doe v. Sample: 2 amici"

    folder = Environ("CB_TEST_DIR")
    If Len(CB_TestExcel.TestFolder) = 0 And Len(folder) > 0 Then
        CB_T.Start "ExportLeavesProgress"
        CB_TestSaved.SetAll s, "Listed"
        text = CB_Flow.WriteEmailSheetFor(s, Application, 1001, Nothing, folder, False, New TMMap, Nothing).GetText("Text")
        CB_T.Has text, "(2 emails to build)"
        CB_T.Has text, "Doe v. Sample 20"
        CB_T.Eq CB_Lists.SavedList(s, 1001).Item(1).GetText("Outcome") & CB_Lists.SavedList(s, 1001).Item(2).GetText("Outcome"), "ListedListed"
        CB_T.Has CB_Sheets.Latest(s, 1001, "email").GetText("FilePath"), " email sheet.xlsx"
        CB_T.Eq CB_Sheets.RowsOf(s, 1).Item(1).Item("Cells").GetText("To"), "ann@example.org"
        CB_T.Eq CB_Flow.MarkSent(s, 1001).Item("Ids").Count, 2
    End If
    CB_T.Start "CheckGrid"
    CB_T.Eq CB_Flow.CheckGrid(s).Text(2, 2), "has no current contact with an email"
    Edits
End Sub
