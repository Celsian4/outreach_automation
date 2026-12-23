Attribute VB_Name = "CB_TestCases"
' Past cases out of a Filing cell: "Filed in A v. B (2019); C v. D (9th Cir. 2020)".
Option Explicit

Private Function Bring(ByVal s As CBFakeStore, ByVal filing As String) As TMMap
    Dim g As CBGrid, rev As TMMap, text As String
    Set g = New CBGrid
    g.Init 3
    g.AddRow Array("Organization", "Contact", "Filing")
    g.AddRow Array("Example Rights League", "Ann Poe", filing)
    Set rev = CB_TestApply.Reviewed(s, g)
    text = CB_Apply.Apply(s, rev, 1001, "past.xlsx")
    Set Bring = rev.Item("Rows").Item(1)
End Function

Private Function Named(ByVal text As String) As String
    Dim unread As String
    Named = CB_Cases.CasesIn(text, unread)
End Function

' Every case but the first: name|court|decided|kind.
Private Function CasesOf(ByVal s As CBFakeStore) As String
    Dim c As Collection, i As Long
    Set c = s.Rows("Cases")
    For i = 2 To c.Count
        CasesOf = CasesOf & c.Item(i).GetText("ShortName") & "|" & c.Item(i).GetText("Court") & "|" & c.Item(i).GetText("Decided") & "|" & c.Item(i).GetText("Kind") & vbLf
    Next i
End Function

Private Function SavedYear(ByVal s As CBFakeStore) As String
    Dim g As CBGrid
    On Error GoTo Failed
    Set g = CB_Edit.TableGrid(s, "Cases")
    g.SetCell 2, g.ColumnOf("Decided"), "2019"
    SavedYear = CB_Edit.SaveTable(s, "Cases", g)
    SavedYear = s.Find("Cases", 1001).GetText("Decided")
    Exit Function
Failed:
    SavedYear = "ERROR " & Err.Description
End Function

Public Sub Run()
    Dim s As CBFakeStore, r As TMMap, text As String, id As Long

    CB_T.Start "CaseNames"
    CB_T.Eq Named("Filed in Smith v. Example (2019); Roe v. Sample (9th Cir. 2020); Poe v. City (D.C. Cir. 2021)"), _
            "Smith v. Example (2019); Roe v. Sample (9th Cir. 2020); Poe v. City (D.C. Cir. 2021)"
    CB_T.Eq Named("filed amicus briefs in: Smith v. Example (2019), Roe v. Sample (9th Cir. 2020), and Poe v. City (2021)."), _
            "Smith v. Example (2019); Roe v. Sample (9th Cir. 2020); Poe v. City (2021)"
    CB_T.Eq Named("Filed in In re Sample (3d Cir. 2018)"), "In re Sample (3d Cir. 2018)"
    CB_T.EqNote Named("Doe, Inc. v. Lane, Roe, and Poe (2018)"), "Doe, Inc. v. Lane, Roe, and Poe (2018)", "commas inside a name"
    CB_T.Eq Named("Filed in support; annual letter (2019)"), ""

    CB_T.Start "PartNotRead"
    Set s = CB_TestPropose.SmallBook()
    Set r = Bring(s, "Filed in Smith v. Example (2019); several others")
    CB_T.Eq r.GetText("PastCases"), "Smith v. Example (2019)"
    CB_T.Has r.GetText("Reason"), "not read as a past case: ""several others"""
    CB_T.Eq s.Rows("Listings").Item(1).GetText("FilingText"), "Filed in Smith v. Example (2019); several others"

    CB_T.Start "CourtAndYear"
    Set s = CB_TestPropose.SmallBook()
    Set r = Bring(s, "Filed in Smith v. Example (2019); Roe v. Sample (9th Cir. 2020)")
    text = "Smith v. Example|Supreme Court|2019|Past filing" & vbLf & "Roe v. Sample|9th Cir.|2020|Past filing" & vbLf
    CB_T.Eq CasesOf(s), text
    CB_T.EqNote r.GetText("Reason"), "same name", "nothing to check"
    Set r = Bring(s, "Filed in SMITH vs. Example (2019); Roe v. Sample (9th Cir. 2020)")
    CB_T.EqNote CasesOf(s), text, "again adds nothing"
    CB_T.Eq s.Rows("Listings").Count, 3
    Set r = Bring(s, "Smith v. Example (9th Cir. 2017)")
    CB_T.EqNote CasesOf(s), text & "Smith v. Example|9th Cir.|2017|Past filing" & vbLf, "an earlier stage is its own case"
    CB_T.Eq CB_Flow.CaseText(s, 1004), "C1004 Smith v. Example (9th Cir. 2017)"
    CB_T.Eq CB_Flow.CaseText(s, 1002), "C1002 Smith v. Example (2019)"

    CB_T.Start "KnownCase"
    Set s = CB_TestPropose.SmallBook()
    Set r = Bring(s, "Smith v. Example")
    CB_T.Eq CasesOf(s), "Smith v. Example|||Past filing" & vbLf
    Set r = Bring(s, "Smith v. Example (9th Cir. 2017)")
    CB_T.EqNote CasesOf(s), "Smith v. Example|9th Cir.|2017|Past filing" & vbLf, "blanks are filled in"
    Set r = Bring(s, "Doe v. Sample (2d Cir. 2025)")
    CB_T.EqNote s.Rows("Cases").Count, 3, "decided before the outreach case's brief was due"
    CB_T.Eq CB_Cases.FindCase(s, "Doe v. Sample"), 1001
    Set r = Bring(s, "Doe v. Sample (2026)")
    CB_T.EqNote s.Rows("Cases").Count, 3, "the outreach case itself"
    CB_T.EqNote s.Find("Cases", 1001).GetText("Court"), "", "left as Carter wrote it"
    s.Update "Cases", 1001, CB_Schema.RowOf("Court", "U.S. Supreme Court", "Decided", "2026-06-20")
    CB_T.Eq CB_Cases.FindCase(s, "Doe v. Sample (2026)"), 1001
    CB_T.Eq CB_Cases.FindCase(s, "Doe v. Sample (2024)"), 0

    CB_T.Start "AddedByHand"
    id = CB_Flow.AddCase(s, "Poe v. City (D.C. Cir. 2021)", "")
    CB_T.Eq CB_Flow.CaseText(s, id), CB_Schema.ShowId("Cases", id) & " Poe v. City (D.C. Cir. 2021)"
    CB_T.Eq CB_Flow.CaseFor(s, "Poe v. City"), id
    CB_T.Eq SavedYear(s), "2019"

    CB_T.Start "SecondContactsFiling"
    Set s = CB_TestPropose.SmallBook()
    Dim g As CBGrid
    Set g = New CBGrid
    g.Init 3
    g.AddRow Array("Organization", "Contact", "Filing")
    g.AddRow Array("Example Rights League", "Ann Poe", "Filed in Smith v. Example (2019)")
    g.AddRow Array("", "Bo Roe", "Filed in Roe v. Sample (9th Cir. 2020)")
    text = CB_Apply.Apply(s, CB_TestApply.Reviewed(s, g), 1001, "past.xlsx")
    CB_T.Eq CasesOf(s), "Smith v. Example|Supreme Court|2019|Past filing" & vbLf & "Roe v. Sample|9th Cir.|2020|Past filing" & vbLf
End Sub
