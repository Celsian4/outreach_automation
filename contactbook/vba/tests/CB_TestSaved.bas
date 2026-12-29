Attribute VB_Name = "CB_TestSaved"
Option Explicit

Private Function Person(ByVal s As CBFakeStore, ByVal amicusId As Long, ByVal name As String, ByVal title As String, ByVal email As String, ByVal primary As String) As Long
    Dim r As TMMap
    Set r = CB_Schema.RowOf("AmicusID", amicusId, "Title", title, "Email", email, "Status", "Current")
    r.Add "FirstName", Left$(name, InStr(name, " ") - 1)
    r.Add "LastName", Mid$(name, InStr(name, " ") + 1)
    r.Add "IsPrimary", primary
    Person = s.Insert("People", r)
End Function

' The test list of the plan: C1001 Doe v. Sample with four amici on its list, nobody chosen yet,
' and rules that match them all.
Public Function ListBook() As CBFakeStore
    Dim s As CBFakeStore, names As Variant, tags As Variant, i As Long, id As Long
    Set s = CB_TestSheets.SeededStore()
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Doe v. Sample", "Kind", "Outreach", "BriefDue", "2026-06-01")
    names = Array("Example Rights League", "Prof. Dee Lane", "Sample Press Group", "Test Policy Center")
    tags = Array("Advocacy organization", "Academic", "Press", "Advocacy organization")
    For i = 0 To 3
        id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", names(i), "Kind", IIf(i = 1, "Individual", "Organization"), "Status", "Active"))
        CB_Apply.AddTags s, id, CB_Apply.TagIdsFor(s, tags(i))
        s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", id, "Role", "Listed by us", "Outcome", "Listed")
    Next i
    s.Update "Listings", 3, CB_Schema.RowOf("Category", "Press Organizations")
    id = Person(s, 10001, "Ann Poe", "Legal Director", "ann@example.org", "yes")
    id = Person(s, 10001, "Cy Dunn", "Staff Attorney", "cy@example.org", "no")
    id = Person(s, 10002, "Dee Lane", "Professor", "dee@example.edu", "yes")
    id = Person(s, 10003, "Gil Hart", "Editor", "gil@press.example", "yes")
    id = Person(s, 10004, "Ida Moss", "Director", "ida@policy.example", "yes")
    s.Insert "ListRules", CB_Schema.RowOf("CaseID", 1001, "RuleOrder", 1, "RuleKind", "Include tag", "RuleValue", "Advocacy organization; Academic; Press")
    Set ListBook = s
End Function

' Everyone on case C1001's list, back to an outcome.
Public Sub SetAll(ByVal s As CBFakeStore, ByVal outcome As String)
    Dim c As Collection, i As Long
    Set c = CB_Lists.SavedList(s, 1001)
    For i = 1 To c.Count
        s.Update "Listings", c.Item(i).Item("ListingID"), CB_Schema.RowOf("Outcome", outcome)
    Next i
End Sub

' The entries of the saved list: "10001:10001,10002(cc) 10002:..." with any problems.
Public Function Saved(ByVal s As CBFakeStore) As String
    Dim c As Collection, i As Long, j As Long, p As Collection
    Set c = CB_Lists.SavedList(s, 1001)
    For i = 1 To c.Count
        If i > 1 Then Saved = Saved & " "
        Saved = Saved & c.Item(i).Item("Amicus").GetText("AmicusID") & ":"
        Set p = c.Item(i).Item("People")
        For j = 1 To p.Count
            If j > 1 Then Saved = Saved & ","
            Saved = Saved & p.Item(j).GetText("PersonID")
        Next j
        If Len(c.Item(i).GetText("Problems")) > 0 Then Saved = Saved & "(" & c.Item(i).GetText("Problems") & ")"
    Next i
End Function

Private Function Grid(ByVal s As CBFakeStore, ByVal withRules As Boolean) As CBGrid
    Dim rules As Collection
    If withRules Then
        Set rules = s.Rows("ListRules")
    Else
        Set rules = New Collection
    End If
    Set Grid = CB_Lists.ListGrid(CB_Lists.BuildList(s, rules, 1001))
End Function

Private Function Save(ByVal s As CBFakeStore, ByVal g As CBGrid) As String
    On Error GoTo Failed
    Save = CB_Lists.SaveList(s, CB_Lists.ReadList(s, g), 1001)
    Exit Function
Failed:
    Save = "ERROR " & Err.Description
End Function

Private Sub PutCell(ByVal g As CBGrid, ByVal r As Long, ByVal heading As String, ByVal text As String)
    g.SetCell r, g.ColumnOf(heading), text
End Sub

Private Function Listing(ByVal s As CBFakeStore, ByVal amicusId As Long) As TMMap
    Set Listing = CB_Apply.FindListing(s, 1001, amicusId, "Listed by us")
End Function

Private Function Ids(ByVal a As Long, ByVal b As Long) As Collection
    Dim c As Collection
    Set c = New Collection
    c.Add a
    If b > 0 Then c.Add b
    Set Ids = c
End Function

Private Function StampError(ByVal g As CBGrid, ByVal mark As String) As String
    On Error GoTo Failed
    CB_Flow.CheckStamp g, mark, "List"
    Exit Function
Failed:
    StampError = Err.Description
End Function

Private Sub Lists()
    Dim s As CBFakeStore, g As CBGrid, before As String, mark As String, stamped As CBGrid, id As Long
    CB_T.Start "ListSheet"
    Set s = ListBook()
    CB_T.EqNote Saved(s), "10001:10001 10002:10003 10003:10004 10004:10005", "never chosen: the primary contact"
    Set g = Grid(s, True)
    CB_T.Eq Join(Array(g.Text(1, 1), g.Text(1, 2), g.Text(1, 3), g.Text(1, 4), g.Text(1, 5), g.Text(1, 6), g.Text(1, 7), g.Text(1, 8), g.Text(1, 9), g.Text(1, 10), g.Text(1, 11)), "|"), _
           "On list|Amicus ID|Name|Category|Tags|Track record|Progress|Flags|Extra contacts|Use 1|Contact 1"
    CB_T.Eq g.Text(4, 1) & "|" & g.Text(4, 2) & "|" & g.Text(4, 4) & "|" & g.Text(4, 7) & "|" & g.Text(4, 8), "x|A10003|Press Organizations|Listed|"

    CB_T.Start "BuildDoesNotSave"
    before = s.Dump()
    Set g = Grid(s, True)
    CB_T.Truth s.Dump() = before, "nothing written"

    CB_T.Start "SavedAndRead"
    PutCell g, 2, "Use 1", ""
    PutCell g, 2, "Use 2", "x"
    CB_T.Has Save(s, g), "Saved the list of C1001 Doe v. Sample: 4 amici."
    CB_T.Eq Left$(Saved(s), 11), "10001:10002"
    Set g = Grid(s, True)
    CB_T.EqNote g.Under(2, "Use 1") & Left$(g.Under(2, "Contact 1"), 6) & g.Under(2, "Use 2"), "xP10002", "the pick is kept, and comes first"
    before = s.Dump()
    CB_T.Has Save(s, g), "Saved"
    CB_T.EqNote Len(s.Dump()) - Len(before) < 200, True, "saving it unchanged adds only the log line"
    CB_T.Start "Order"
    PutCell g, 2, "Use 2", "x"
    CB_T.Has Save(s, g), "Saved"
    CB_T.Eq Left$(Saved(s), 17), "10001:10002,10001"
    CB_T.Start "NobodyPicked"
    Set g = Grid(s, True)
    PutCell g, 5, "Use 1", "no"
    CB_T.Has Save(s, g), "1 with nobody picked"
    CB_T.Eq Right$(Saved(s), 6), "10004:"
    Set g = Grid(s, True)
    CB_T.Eq g.Under(5, "On list") & g.Under(5, "Use 1") & g.Under(5, "Flags"), "xnobody picked"

    CB_T.Start "TakenOff"
    PutCell g, 4, "On list", ""
    CB_T.Has Save(s, g), "1 taken off"
    CB_T.Eq Listing(s, 10003).GetText("OnList") & "|" & Listing(s, 10003).GetText("Outcome") & "|" & Listing(s, 10003).GetText("Notes"), "no|Listed|Taken off this list on 2026-12-23"
    CB_T.EqNote InStr(Saved(s), "10003:"), 0, "off the list"
    Set g = Grid(s, True)
    CB_T.Eq g.Under(4, "Amicus ID") & g.Under(4, "On list") & "/" & g.Under(4, "Flags"), "A10003/taken off this list on 2026-12-23"
    CB_T.EqNote Grid(s, False).RowCount(), 4, "without rules, only the saved list"
    PutCell g, 4, "On list", "x"
    CB_T.Has Save(s, g), "Saved"
    CB_T.Has Saved(s), "10003:10004"
    CB_T.Start "NeverSaved"
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Quick Look Org", "Kind", "Organization", "Status", "Active"))
    CB_Apply.AddTags s, id, CB_Apply.TagIdsFor(s, "Press")
    Set g = Grid(s, True)
    CB_T.Eq g.Under(6, "Amicus ID") & g.Under(6, "On list") & g.Under(6, "Progress"), "A10005x"
    PutCell g, 6, "On list", "no"
    CB_T.Has Save(s, g), "1 taken off"
    CB_T.EqNote Grid(s, True).Under(6, "On list"), "", "a row cleared before it was ever saved stays off"

    CB_T.Start "Edits"
    Set g = Grid(s, True)
    PutCell g, 2, "Category", "Friends"
    PutCell g, 2, "Extra contacts", "Separate"
    CB_T.Has Save(s, g), "Saved"
    CB_T.Eq Listing(s, 10001).GetText("Category") & Listing(s, 10001).GetText("ExtraContacts"), "Friendsseparate"
    CB_T.Eq Grid(s, True).Under(2, "Extra contacts") & Grid(s, True).Under(2, "Category"), "separateFriends"
    CB_T.Eq CB_Lists.SavedList(s, 1001).Item(1).GetText("Mode") & CB_Lists.SavedList(s, 1001).Item(2).GetText("Mode"), "separatecc"
    PutCell g, 3, "On list", "maybe"
    CB_T.Has Save(s, g), "List row 3: On list must be x or blank"
    PutCell g, 3, "On list", "x"
    PutCell g, 3, "Progress", "Askd"
    CB_T.Has Save(s, g), "List row 3: there is no outcome ""Askd"""

    CB_T.Start "ProgressOnlyRises"
    Set s = ListBook()
    s.Update "Listings", 1, CB_Schema.RowOf("Outcome", "Signed")
    CB_T.Eq CB_Lists.SetProgress(s, 1001, Ids(10001, 0), "Drafted"), 0
    CB_T.Eq CB_Lists.SetProgress(s, 1001, Ids(10001, 10002), "Drafted"), 1
    CB_T.Eq Listing(s, 10001).GetText("Outcome") & Listing(s, 10002).GetText("Outcome") & Listing(s, 10002).GetText("PersonIDs"), "SignedDrafted10003"
    CB_T.EqNote CB_Reports.TrackRecord(s, 10002).Item("Contacted"), 0, "a draft isn't contact"
    Set g = Grid(s, True)
    PutCell g, 2, "Progress", "declined"
    CB_T.Has Save(s, g), "Saved"
    CB_T.Eq Listing(s, 10001).GetText("Outcome"), "Declined"

    CB_T.Start "PickLeft"
    Set s = ListBook()
    CB_T.Has Save(s, Grid(s, True)), "Saved"
    s.Update "People", 10001, CB_Schema.RowOf("Status", "Left")
    CB_T.Eq Left$(Saved(s), 30), "10001:(Ann Poe is marked Left)"
    CB_T.Has Grid(s, True).Under(2, "Flags"), "Ann Poe is marked Left"
    CB_T.Start "Blocked"
    s.Update "Amici", 10002, CB_Schema.RowOf("Status", "Do not contact")
    CB_T.EqNote InStr(Saved(s), "10002:"), 0, "never on a list again"
    CB_T.EqNote Grid(s, True).RowCount(), 4, "nor shown"

    CB_T.Start "StaleSheet"
    Set s = ListBook()
    mark = CB_Flow.StampText("Book", "C1001", CB_Lists.ListMark(s, 1001))
    Set stamped = New CBGrid
    stamped.Init 2
    stamped.AddRow Array("On list", mark)
    CB_T.Eq StampError(stamped, CB_Flow.StampText("Book", "C1001", CB_Lists.ListMark(s, 1001))), ""
    CB_Lists.TakeOff s, 1001, 10003, ""
    CB_T.Eq StampError(stamped, CB_Flow.StampText("Book", "C1001", CB_Lists.ListMark(s, 1001))), "The list changed after this sheet was made. Nothing was saved. Press Show list to get it as it is now."
    CB_T.Has StampError(stamped, CB_Flow.StampText("Book", "C1002", "5")), "was made for Book, C1001, not for Book, C1002."
End Sub

Private Function Import(ByVal s As CBFakeStore, ByVal g As CBGrid) As String
    Import = CB_Apply.Apply(s, CB_TestApply.Reviewed(s, g), 1001, "past.xlsx")
End Function

Private Sub Picks(ByVal s As CBFakeStore, ByVal listingId As Long, ByVal text As String)
    s.Update "Listings", listingId, CB_Schema.RowOf("Picked", text)
End Sub

Private Sub Imports()
    Dim s As CBFakeStore, g As CBGrid, text As String, r As Collection, id As Long, p As TMMap
    CB_T.Start "ImportPicks"
    Set s = CB_TestSheets.SeededStore()
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Doe v. Sample", "Kind", "Outreach", "BriefDue", "2026-06-01")
    text = Import(s, CB_TestSheets.Sample("Organization"))
    CB_T.EqNote Saved(s), "10001:10001,10003 10002:10004", "the sheet's contacts, in its order; not the address in the notes"
    CB_T.Eq Listing(s, 10001).GetText("OnList"), "yes"
    Set g = Grid(s, False)
    PutCell g, 2, "Use 1", ""
    CB_T.Has Save(s, g), "Saved"
    text = Import(s, CB_TestSheets.Sample("Organization"))
    CB_T.EqNote Saved(s), "10001:10003 10002:10004", "another import doesn't pick Ann again"
    CB_T.Start "ImportPutsBack"
    CB_Lists.TakeOff s, 1001, 10002, ""
    CB_T.Eq Saved(s), "10001:10003"
    Set r = CB_TestPropose.Proposal(s, CB_TestSheets.Sample("Organization")).Item("Rows")
    CB_T.Has r.Item(5).GetText("Reason"), "was taken off this list on 2026-12-23"
    text = Import(s, CB_TestSheets.Sample("Organization"))
    CB_T.Eq Saved(s), "10001:10003 10002:10004"

    CB_T.Start "SwapId"
    CB_T.Eq CB_Merge.SwapId("10003;10002", 10002, 10001), "10003;10001"
    CB_T.Eq CB_Merge.SwapId("10001;10002", 10002, 10001), "10001"
    CB_T.Eq CB_Merge.SwapId("10002;10001", 10002, 10001), "10001"
    CB_T.Eq CB_Merge.SwapId("none", 10002, 10001) & CB_Merge.SwapId("", 10002, 10001), "none"
    CB_T.Start "MergePeopleKeepsPlace"
    Set s = ListBook()
    id = Person(s, 10001, "Anne Poe", "", "anne@example.org", "no")            ' 10006
    Picks s, 1, "10002;10006"
    CB_Merge.MergePeople s, 10006, 10001
    CB_T.Eq Left$(Saved(s), 17), "10001:10002,10001"
    CB_T.Start "MergeAmici"
    Set s = ListBook()
    Picks s, 1, "10002"
    Picks s, 4, "10005"
    CB_Lists.TakeOff s, 1001, 10001, ""
    CB_Merge.MergeAmici s, 10004, 10001
    CB_T.EqNote Left$(Saved(s), 17), "10001:10002,10005", "on the list, with both sets of picks"
    Set s = ListBook()
    Picks s, 1, "none"
    CB_Merge.MergeAmici s, 10004, 10001
    CB_T.EqNote Left$(Saved(s), 13), "10001: 10002:", "nobody was a decision; the other had none"
    Picks s, 1, "none"
    Picks s, 2, "10003"
    CB_Merge.MergeAmici s, 10002, 10001
    CB_T.EqNote Left$(Saved(s), 12), "10001:10003 ", "nobody on one, someone on the other"

    CB_T.Start "ProfileShowsTakenOff"
    Set s = ListBook()
    CB_Lists.TakeOff s, 1001, 10003, ""
    CB_T.Eq CB_Reports.Profile(s, 10003).Item("Cases").Item(1).GetText("Outcome"), "Listed (taken off the list)"
    CB_T.Eq CB_Reports.Profile(s, 10001).Item("Cases").Item(1).GetText("Outcome"), "Listed"
    CB_T.Start "CheckFindsLostPick"
    s.Update "Listings", 1, CB_Schema.RowOf("Picked", "10001;19999")
    CB_T.Has CB_Flow.CheckGrid(s).Text(2, 2), "names a contact who isn't in the book: P19999"
End Sub

Private Function CellsOf(ByVal a As String, ByVal b As String) As TMMap
    Set CellsOf = CB_Schema.RowOf("Organization", a, "Notes", b)
End Function

Private Sub Records()
    Dim s As CBFakeStore, rows As Collection, r As TMMap, odd As String, id As Long, back As Collection
    CB_T.Start "RecordAndRead"
    Set s = ListBook()
    odd = "a" & vbTab & "b" & vbLf & "c\d\n" & vbCrLf & "\\t" & String$(3000, "x")
    Set rows = New Collection
    Set r = CB_Schema.RowOf("AmicusID", 10001, "PersonIDs", "10001", "Category", "Academics", "Cells", Nothing)
    r.Add "Cells", CellsOf("Example Rights League", odd)
    rows.Add r
    Set r = CB_Schema.RowOf("AmicusID", 10004, "PersonIDs", "10005", "Category", "Academics", "Cells", Nothing)
    r.Add "Cells", CellsOf("Test Policy Center", "")
    rows.Add r
    CB_T.EqNote CB_Sheets.Latest(s, 1001, "attorney") Is Nothing, True, "none yet"
    id = CB_Sheets.Record(s, 1001, "attorney", "C:\x\Doe attorney sheet.xlsx", rows)
    id = CB_Sheets.Record(s, 1001, "email", "C:\x\Doe emails.xlsx", rows)
    CB_T.Eq CB_Sheets.Latest(s, 1001, "attorney").GetText("FilePath"), "C:\x\Doe attorney sheet.xlsx"
    Set back = CB_Sheets.RowsOf(s, 1)
    CB_T.Eq back.Count, 2
    CB_T.EqNote back.Item(1).Item("Cells").GetText("Notes") = odd, True, "odd characters and long text come back"
    CB_T.Eq back.Item(2).Item("Cells").GetText("Organization") & back.Item(2).GetText("AmicusID") & back.Item(2).GetText("PersonIDs") & back.Item(2).GetText("Category"), "Test Policy Center1000410005Academics"
    CB_Merge.MergeAmici s, 10004, 10001
    CB_Merge.MergePeople s, 10005, 10001
    CB_T.EqNote CB_Sheets.RowsOf(s, 1).Item(2).GetText("AmicusID") & CB_Sheets.RowsOf(s, 1).Item(2).GetText("PersonIDs"), "1000110001", "what they were merged into"
End Sub

Private Sub Buttons()
    Dim s As CBFakeStore, before As String, m As TMMap, rows As Collection, r As TMMap, i As Long, id As Long
    CB_T.Start "AddToCase"
    Set s = ListBook()
    s.Remove "Listings", 3
    CB_T.Eq CB_Flow.AddToCase(s, 10003, 1001), "Added A10003 Sample Press Group to C1001 Doe v. Sample."
    CB_T.Has Saved(s), "10003:10004"
    before = s.Dump()
    CB_T.Eq CB_Flow.AddToCase(s, 10003, 1001), "A10003 is already on the list of C1001 Doe v. Sample."
    s.Update "Amici", 10002, CB_Schema.RowOf("Status", "Do not contact", "DncReason", "asked")
    CB_T.Has CB_Flow.AddToCase(s, 10002, 1001), "A10002 Prof. Dee Lane is marked Do not contact (asked), so it wasn't added."
    s.Update "Amici", 10002, CB_Schema.RowOf("Status", "Active", "DncReason", "")
    CB_T.Truth s.Dump() = before, "neither changed anything"
    CB_Lists.TakeOff s, 1001, 10003, ""
    CB_T.Has CB_Flow.AddToCase(s, 10003, 1001), "Added A10003"
    CB_T.Has Saved(s), "10003:10004"
    s.Update "People", 10005, CB_Schema.RowOf("Email", "")
    CB_Lists.TakeOff s, 1001, 10004, ""
    CB_T.Has CB_Flow.AddToCase(s, 10004, 1001), "It has no contact who can be written to yet."

    CB_T.Start "MarkSent"
    Set s = ListBook()
    CB_T.Has MarkError(s), "Nobody on the list of C1001 Doe v. Sample is waiting to be marked"
    s.Update "Listings", 1, CB_Schema.RowOf("Outcome", "Drafted")
    s.Update "Listings", 2, CB_Schema.RowOf("Outcome", "Declined")
    Picks s, 4, "none"
    Set rows = New Collection
    For i = 10001 To 10004
        Set r = CB_Schema.RowOf("AmicusID", i, "PersonIDs", "", "Category", "")
        r.Add "Cells", CellsOf("x", "")
        rows.Add r
    Next i
    id = CB_Sheets.Record(s, 1001, "email", "C:\x\Doe v. Sample emails.xlsx", rows)
    Set m = CB_Flow.MarkSent(s, 1001)
    CB_T.EqNote m.Item("Ids").Count & "," & m.Item("Ids").Item(1) & "," & m.Item("Ids").Item(2), "2,10001,10003", "not the one who declined, nor the one with nobody picked"
    CB_T.Has m.GetText("Question"), "Mark 2 amici on the list of C1001 Doe v. Sample as Contacted?"
    CB_T.Has m.GetText("Question"), """Doe v. Sample emails.xlsx"""
    CB_T.Eq CB_Lists.SetProgress(s, 1001, m.Item("Ids"), "Contacted"), 2
    CB_T.Eq Listing(s, 10001).GetText("Outcome") & Listing(s, 10003).GetText("Outcome") & Listing(s, 10004).GetText("Outcome"), "ContactedContactedListed"
End Sub

Private Function MarkError(ByVal s As CBFakeStore) As String
    Dim m As TMMap
    On Error GoTo Failed
    Set m = CB_Flow.MarkSent(s, 1001)
    Exit Function
Failed:
    MarkError = Err.Description
End Function

Public Sub Run()
    Lists
    Imports
    Records
    Buttons
End Sub
