Attribute VB_Name = "CB_TestPropose"
Option Explicit

' A one-row sheet: organization, contact, email.
Private Function OneRow(ByVal name As String, ByVal contact As String, ByVal email As String) As CBGrid
    Dim g As CBGrid
    Set g = New CBGrid
    g.Init 7
    g.AddRow Array("Organization", "Contact", "Email", "Status", "Filing", "Role", "Amicus ID")
    g.AddRow Array(name, contact, email)
    Set OneRow = g
End Function

Public Function Proposal(ByVal s As CBFakeStore, ByVal g As CBGrid) As TMMap
    Set Proposal = CB_Propose.Propose(s, CB_Import.ReadRows(s, g), 1001)
End Function

Private Function First(ByVal s As CBFakeStore, ByVal g As CBGrid) As TMMap
    Set First = Proposal(s, g).Item("Rows").Item(1)
End Function

' Example Rights League (A10001, Ann Poe), Prof. Dee Lane (A10002), case C1001.
Public Function SmallBook() As CBFakeStore
    Dim s As CBFakeStore, id As Long, r As TMMap
    Set s = CB_TestSheets.SeededStore()
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Doe v. Sample", "Kind", "Outreach", "BriefDue", "2026-06-01")
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Example Rights League", "Kind", "Organization", "Status", "Active"))
    Set r = CB_Schema.RowOf("AmicusID", id, "FirstName", "Ann", "LastName", "Poe", "Email", "ann@example.org")
    r.Add "Title", "Counsel"
    r.Add "Status", "Current"
    r.Add "IsPrimary", "yes"
    s.Insert "People", r
    s.Insert "Aliases", CB_Schema.RowOf("AmicusID", id, "AliasName", "ERL")
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Prof. Dee Lane", "Kind", "Individual", "Status", "Active"))
    s.Insert "People", CB_Schema.RowOf("AmicusID", id, "FirstName", "Dee", "LastName", "Lane", "Email", "dee@example.edu")
    Set SmallBook = s
End Function

Public Sub Run()
    Dim s As CBFakeStore, r As TMMap, g As CBGrid, before As String, p As TMMap, id As Long, i As Long, t As Single
    Set s = SmallBook()
    before = s.Dump()

    CB_T.Start "MatchByName"
    CB_T.Eq First(s, OneRow("The Example Rights League, Inc.", "", "new@example.org")).GetText("Action"), "Match A10001"
    CB_T.Eq First(s, OneRow("ERL", "Ann", "")).GetText("Action"), "Match A10001"
    CB_T.Start "PossibleByName"
    Set r = First(s, OneRow("Example Rights Leage", "Al", ""))
    CB_T.Eq r.GetText("Action"), "Possible A10001"
    CB_T.Eq r.GetText("Matched"), "Example Rights League"
    CB_T.Start "SharedContact"
    Set r = First(s, OneRow("Other Alliance", "Ann Poe", "ann@example.org"))
    CB_T.Eq r.GetText("Action"), "Possible A10001"
    CB_T.Eq r.GetText("Reason"), "same contact email, different name"
    CB_T.Start "SameContactSimilarName"
    CB_T.Eq First(s, OneRow("Example Rights Leage", "Ann Poe", "ann@example.org")).GetText("Action"), "Match A10001"
    CB_T.Start "DomainOnly"
    CB_T.Eq First(s, OneRow("Something Else", "Al", "al@example.org")).GetText("Action"), "Possible A10001"
    CB_T.Eq First(s, OneRow("Something Else", "Al", "al@gmail.com")).GetText("Action"), "New"
    CB_T.Start "ProfessorsSameDomain"
    Set r = First(s, OneRow("Prof. Al Mann", "Al Mann", "al@example.edu"))
    CB_T.Eq r.GetText("Action"), "New"
    CB_T.Eq r.GetText("AmicusKind"), "Individual"
    CB_T.EqNote First(s, OneRow("Campus Clinic", "Bo", "bo@example.edu")).GetText("Action"), "New", "a professor's domain says nothing about a clinic"

    CB_T.Start "ByID"
    Set g = OneRow("Renamed League", "", "")
    g.SetCell 2, 7, "A10001"
    CB_T.Eq First(s, g).GetText("Action"), "Match A10001"
    g.SetCell 2, 7, "A19999"
    CB_T.Eq First(s, g).GetText("Action"), "Decide"

    CB_T.Start "MergedAnswersAsSurvivor"
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Old Name Society", "Status", "Merged", "MergedInto", 10001))
    CB_T.Eq First(s, OneRow("Old Name Society", "x", "")).GetText("Action"), "Match A10001"
    Set s = SmallBook()

    CB_T.Start "Differences"
    Set g = OneRow("Example Rights League", "Ann Poe", "ann@new.example")
    g.SetCell 2, 6, "Legal Director"
    Set r = First(s, g)
    CB_T.Eq r.GetText("Differences"), "Email: ann@example.org to ann@new.example; Role: Counsel to Legal Director"
    CB_T.Eq r.GetText("TakeChanges"), "yes"
    CB_T.Eq First(s, OneRow("Example Rights League", "Bo Roe", "")).GetText("Differences"), "New contact"
    CB_T.Start "OlderCaseDoesntOverwrite"
    s.Update "People", 10001, CB_Schema.RowOf("LastConfirmed", "2026-09-01")
    CB_T.Eq First(s, g).GetText("TakeChanges"), "no"
    Set s = SmallBook()

    CB_T.Start "Filing"
    Set g = OneRow("New League", "x", "")
    g.SetCell 2, 5, "Smith v. Example; see file"
    CB_T.Eq First(s, g).GetText("PastCases"), "Smith v. Example"
    g.SetCell 2, 5, "see file"
    CB_T.Eq First(s, g).GetText("PastCases"), ""

    CB_T.Start "Status"
    g.SetCell 2, 4, "Signed"
    CB_T.Eq First(s, g).GetText("Outcome"), "Signed"
    CB_T.Eq First(s, g).GetText("Notes"), ""
    g.SetCell 2, 4, "No response as of 3/4"
    CB_T.Eq First(s, g).GetText("Outcome"), "No response"
    CB_T.Has First(s, g).GetText("Notes"), "Status as written: No response as of 3/4"
    g.SetCell 2, 4, "Not now"
    CB_T.EqNote First(s, g).GetText("Outcome"), "Listed", "Not isn't No"
    CB_T.Has First(s, g).GetText("Reason"), "isn't in the Status map"

    CB_T.Start "SampleProposal"
    Set p = Proposal(s, CB_TestSheets.Sample("Organization"))
    CB_T.Eq p.Item("Rows").Item(1).GetText("Action"), "Category"
    CB_T.Eq p.Item("Rows").Item(3).GetText("Action"), "With row 3"
    CB_T.Eq p.Item("Rows").Item(3).GetText("Differences"), "New contact"
    CB_T.Eq p.Item("Categories").Count, 2
    CB_T.Eq p.Item("Categories").Item(1).GetText("Tags"), "Advocacy organization"
    CB_T.Eq p.Item("Categories").Item(1).GetText("Known"), "yes"

    CB_T.Start "RepeatedName"
    Set g = OneRow("New League", "Al", "al@new.example")
    g.AddRow Array("New League", "Bo", "bo@new.example")
    Set p = Proposal(s, g)
    CB_T.Eq p.Item("Rows").Item(1).GetText("Action"), "New"
    CB_T.Eq p.Item("Rows").Item(2).GetText("Action"), "With row 2"

    CB_T.Start "UnknownCategory"
    Set g = New CBGrid
    g.Init 2
    g.AddRow Array("Organization", "Contact")
    g.AddRow Array("Veterans Groups")
    g.AddRow Array("Example Rights League", "Ann Poe")
    Set p = Proposal(s, g)
    CB_T.Eq p.Item("Categories").Item(1).GetText("Known"), "no"
    CB_T.Eq p.Item("Categories").Item(1).GetText("Tags"), "Veterans Groups"
    g.SetCell 2, 1, "Think Tanks"
    CB_T.Eq Proposal(s, g).Item("Categories").Item(1).GetText("Tags"), "Think tank"

    CB_T.Start "SavesNothing"
    CB_T.Eq s.Dump(), before
End Sub
