Attribute VB_Name = "CB_TestSchema"
Option Explicit

Private Function NewCase() As TMMap
    Set NewCase = CB_Schema.RowOf("ShortName", "Smith v. Example", "Kind", "Outreach")
End Function

Public Sub Run()
    Dim s As CBFakeStore, a As Long, c As Long, l1 As Long, l2 As Long, before As String, msg As String, r As TMMap, st As Collection, i As Long
    CB_T.Start "FirstIds"
    Set s = New CBFakeStore
    a = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Example League"))
    CB_T.Eq a, 10001
    CB_T.Eq s.Insert("People", CB_Schema.RowOf("AmicusID", a, "Email", "ann@example.org")), 10001
    c = s.Insert("Cases", NewCase())
    CB_T.Eq c, 1001
    CB_T.Eq s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Other")), 10002
    CB_T.Eq s.Find("Amici", a).GetText("AmicusName"), "Example League"
    CB_T.Truth s.Find("Amici", 99999) Is Nothing, "missing row is Nothing"
    CB_T.EqNote s.RowsWith("People", "Email", "ANN@example.org").Count, 1, "any letter case"

    CB_T.Start "IdNotReused"
    l1 = s.Insert("Listings", CB_Schema.RowOf("CaseID", c, "AmicusID", a))
    s.Remove "Listings", l1
    l2 = s.Insert("Listings", CB_Schema.RowOf("CaseID", c, "AmicusID", a))
    CB_T.Truth l2 > l1, "a new ID after removing the last row"

    CB_T.Start "RowsAreCopies"
    Set r = s.Find("Amici", a)
    r.Add "AmicusName", "Changed"
    CB_T.Eq s.Find("Amici", a).GetText("AmicusName"), "Example League"

    CB_T.Start "UndoRestores"
    before = s.Dump()
    s.BeginChange
    s.Insert "Amici", CB_Schema.RowOf("AmicusName", "Undo me")
    s.Update "Amici", a, CB_Schema.RowOf("AmicusName", "Undo me too")
    s.UndoChange
    CB_T.Eq s.Dump(), before
    s.BeginChange
    s.Update "Amici", a, CB_Schema.RowOf("Notes", "kept")
    s.CommitChange
    s.UndoChange
    CB_T.Eq s.Find("Amici", a).GetText("Notes"), "kept"

    CB_T.Start "RefusesBadRows"
    CB_T.Has InsertError(s, "People", CB_Schema.RowOf("AmicusID", 55555)), "No Amici row has the ID 55555"
    CB_T.Has InsertError(s, "Amici", CB_Schema.RowOf("Nmae", "x")), "no column Nmae"
    CB_T.Has InsertError(s, "Amici", CB_Schema.RowOf("AmicusName", String$(256, "x"))), "longer than 255"
    CB_T.Eq InsertError(s, "Amici", CB_Schema.RowOf("AmicusName", "Long note", "Notes", String$(3000, "x"))), ""

    CB_T.Start "ShowAndRead"
    CB_T.Eq CB_Schema.ShowId("Amici", 10023), "A10023"
    CB_T.Eq CB_Schema.ShowId("Amici", 0), ""
    CB_T.Eq CB_Schema.ReadId("Amici", " a10023 "), 10023
    CB_T.Eq CB_Schema.ReadId("Amici", "10023"), 10023
    CB_T.Eq CB_Schema.ReadId("Amici", "A12"), 0
    CB_T.EqNote CB_Schema.ReadId("Amici", "P10023"), 0, "a person's ID isn't an amicus"
    CB_T.Eq CB_Schema.ReadId("Amici", ""), 0

    CB_T.Start "SeedTwice"
    Set s = New CBFakeStore
    CB_Schema.SeedDefaults s
    CB_T.Eq CB_Schema.NumberSetting(s, "match_threshold"), 80
    s.Update "Settings", s.RowsWith("Settings", "SettingName", "match_threshold").Item(1).Item("SettingID"), CB_Schema.RowOf("SettingValue", "90")
    before = s.Dump()
    CB_Schema.SeedDefaults s
    CB_T.Eq s.Dump(), before
    CB_T.Eq CB_Schema.NumberSetting(s, "match_threshold"), 90

    CB_T.Start "CreateStatements"
    Set st = CB_Schema.CreateStatements(2)
    CB_T.Eq st.Count, 17
    CB_T.Has st.Item(2), "[AmicusID] INTEGER NOT NULL CONSTRAINT FK_People_AmicusID REFERENCES [Amici] ([AmicusID])"
    For i = 1 To st.Count
        CB_T.Truth InStr(st.Item(i), ">") = 0 And InStr(st.Item(i), "+") = 0, "no spec marks left"
    Next i

    CB_T.Start "Dates"
    CB_T.Eq CB_Schema.DaysSince("2026-12-22"), 1
    CB_T.Eq CB_Schema.DaysSince("2024-12-23"), 730
    CB_T.Eq CB_Schema.DaysSince(""), -1
    CB_T.Eq CB_Schema.DaysSince("2026-13-01"), -1
End Sub

Private Function InsertError(ByVal s As CBFakeStore, ByVal table As String, ByVal row As TMMap) As String
    On Error GoTo Failed
    s.Insert table, row
    Exit Function
Failed:
    InsertError = Err.Description
End Function
