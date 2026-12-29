Attribute VB_Name = "CB_TestDelete"
Option Explicit

' The test list with both of Example Rights League's contacts picked; 10005 "ER League" and its
' person P10006 merged into 10001 and P10001; P10007, once at 10003, merged into P10001 too; and a
' past case 1002 in which Ann Poe was counsel for 10003.
Private Function Book() As CBFakeStore
    Dim s As CBFakeStore, id As Long
    Set s = CB_TestAttorney.TwoPicked()
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Old v. Older", "Kind", "Past filing", "Decided", "2019")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002, "AmicusID", 10001, "Role", "Filed amicus brief", "PersonIDs", "10001")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002, "AmicusID", 10003, "Role", "Filed amicus brief", "CounselPersonID", 10001)
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "ER League", "Kind", "Organization", "Status", "Merged", "MergedInto", 10001))
    s.Insert "People", CB_Schema.RowOf("AmicusID", id, "FirstName", "Anne", "Status", "Merged", "MergedInto", 10001)
    s.Insert "People", CB_Schema.RowOf("AmicusID", 10003, "FirstName", "Ana", "Status", "Merged", "MergedInto", 10006)
    s.Insert "Aliases", CB_Schema.RowOf("AmicusID", 10001, "AliasName", "ERL")
    CB_Merge.MarkNotSame s, 10001, 10004
    CB_Merge.MarkNotSame s, 10002, 10003
    Set Book = s
End Function

Private Function Asked(ByVal s As CBFakeStore, ByVal table As String, ByVal id As Long) As String
    On Error GoTo Failed
    If table = "Amici" Then
        Asked = CB_Delete.AmicusQuestion(s, id)
    Else
        Asked = CB_Delete.PersonQuestion(s, id)
    End If
    Exit Function
Failed:
    Asked = "ERROR " & Err.Description
End Function

Private Function Deleted(ByVal s As CBFakeStore, ByVal table As String, ByVal id As Long) As String
    On Error GoTo Failed
    If table = "Amici" Then
        Deleted = CB_Delete.DeleteAmicus(s, id)
    Else
        Deleted = CB_Delete.DeletePerson(s, id)
    End If
    Exit Function
Failed:
    Deleted = "ERROR " & Err.Description
End Function

' The rows that still name an ID: "Table.Column" for each.
Private Function StillNamed(ByVal s As CBFakeStore, ByVal ids As String, ByVal columns As String) As String
    Dim names As Variant, i As Long, all As Collection, j As Long, c As Long, k As Long, cols As Variant, list As Variant
    names = CB_Schema.Tables()
    cols = Split(columns, " ")
    list = Split(ids, " ")
    For i = 0 To UBound(names)
        Set all = s.Rows(names(i))
        For j = 1 To all.Count
            For c = 0 To UBound(cols)
                For k = 0 To UBound(list)
                    If InStr(";" & all.Item(j).GetText(cols(c)) & ";", ";" & list(k) & ";") > 0 Then StillNamed = StillNamed & names(i) & "." & cols(c) & " "
                Next k
            Next c
        Next j
    Next i
End Function

Private Function PicksOf(ByVal s As CBFakeStore, ByVal amicusId As Long) As String
    PicksOf = CB_Apply.FindListing(s, 1001, amicusId, "Listed by us").GetText("Picked")
End Function

Private Sub Amici()
    Dim s As CBFakeStore, before As String, text As String, l As TMMap, i As Long, id As Long
    CB_T.Start "AskAmicus"
    Set s = Book()
    before = s.Dump()
    text = Asked(s, "Amici", 10001)
    CB_T.Has text, "Delete A10001 Example Rights League from the book for good?"
    CB_T.Has text, "- 2 people: Ann Poe; Cy Dunn" & vbLf
    CB_T.Has text, "- its record in 2 cases: Doe v. Sample; Old v. Older"
    CB_T.Has text, "- merged into it earlier: A10005 ER League"
    CB_T.Has text, "- its people's names in other amici's records, in 1 case: Old v. Older (2019)"
    CB_T.Has text, "The book is backed up first."
    CB_T.Has text, "set its Status to Do not contact"
    CB_T.Eq s.Dump(), before
    s.Update "Amici", 10004, CB_Schema.RowOf("Status", "Do not contact")
    CB_T.Has Asked(s, "Amici", 10004), "the book forgets that too"
    CB_T.Has Asked(s, "Amici", 10005), "was merged into A10001. Delete that one."
    CB_T.Has Asked(s, "Amici", 77777), "The book has no amicus A77777."

    CB_T.Start "LongNamesFit"
    s.Update "Amici", 10002, CB_Schema.RowOf("AmicusName", String$(200, "n"), "Status", "Do not contact")
    For i = 1 To 40
        id = s.Insert("People", CB_Schema.RowOf("AmicusID", 10002, "FirstName", String$(200, "f"), "LastName", "Q", "Status", "Current"))
        s.Insert "Cases", CB_Schema.RowOf("ShortName", String$(200, "c"))
        s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002 + i, "AmicusID", 10002, "Role", "Listed by us")
        s.Insert "Listings", CB_Schema.RowOf("CaseID", 1002 + i, "AmicusID", 10003, "Role", "Filed amicus brief", "CounselPersonID", id)
        s.Insert "Amici", CB_Schema.RowOf("AmicusName", String$(200, "a"), "Status", "Merged", "MergedInto", 10002)
    Next i
    text = Asked(s, "Amici", 10002)
    CB_T.Truth Len(text) < 1023, "a message box cuts off what is longer: " & Len(text)
    CB_T.Has text, "; and 38 more"
    CB_T.Has text, "an import could add it again. To keep it off your lists, press No."

    CB_T.Start "DeleteAmicus"
    Set s = Book()
    s.Insert "ListRules", CB_Schema.RowOf("CaseID", 1001, "RuleOrder", 2, "RuleKind", "Include amicus", "RuleValue", "A10001; A10003")
    s.Insert "ListRules", CB_Schema.RowOf("CaseID", 1001, "RuleOrder", 3, "RuleKind", "Exclude amicus", "RuleValue", "example rights league")
    s.Insert "ListRules", CB_Schema.RowOf("CaseID", 1001, "RuleOrder", 4, "RuleKind", "Exclude amicus", "RuleValue", "A10004;Prof. Dee Lane")
    CB_T.Eq Deleted(s, "Amici", 10001), "Deleted A10001 Example Rights League, 2 people and its record in 2 cases."
    CB_T.EqNote s.BackUps, 1, "backed up"
    CB_T.EqNote StillNamed(s, "10001 10005", "AmicusID AmicusID1 AmicusID2") & StillNamed(s, "10001 10002 10006 10007", "PersonID PersonIDs Picked CounselPersonID"), "", "nothing points to what is gone"
    CB_T.Eq s.Rows("Amici").Count & s.Rows("People").Count & s.Rows("NotSame").Count & s.Rows("Aliases").Count, "3310"
    CB_T.EqNote s.RowsWith("Listings", "AmicusID", 10003).Count, 2, "another's record stays"
    CB_T.Eq s.Rows("ListRules").Count, 3
    CB_T.Eq s.Rows("ListRules").Item(2).GetText("RuleValue"), "A10003"
    CB_T.EqNote s.Rows("ListRules").Item(3).GetText("RuleValue"), "A10004;Prof. Dee Lane", "left as it was"
    Set l = s.RowsWith("ChangeLog", "ActionName", "delete").Item(1)
    CB_T.Eq l.GetText("RecordIDs"), "A10001 A10005"
    CB_T.Has l.GetText("BeforeText"), "Example Rights League; Organization; Active; people: Ann Poe, Cy Dunn; cases: Doe v. Sample, Old v. Older (2019); named for other amici in: Old v. Older (2019)"
    CB_T.Eq CB_TestSaved.Saved(s), "10002:10003 10003:10004 10004:10005"
    CB_T.EqNote CB_Reports.BookCheck(s).Count, 0, "the book has no problems"
    CB_T.EqNote s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Newer")), 10006, "an ID isn't used again"

    CB_T.Start "NothingElse"
    Set s = CB_TestAttorney.TwoPicked()
    s.Insert "Amici", CB_Schema.RowOf("AmicusName", "Bare", "Kind", "Organization", "Status", "Active")
    CB_T.Truth InStr(Asked(s, "Amici", 10005), "goes with it") = 0, "nothing to name"
    CB_T.Eq Deleted(s, "Amici", 10005), "Deleted A10005 Bare."

    CB_T.Start "AllOrNothing"
    Set s = Book()
    before = s.Dump()
    s.FailOnRemove 6
    CB_T.Has Deleted(s, "Amici", 10001), "The database stopped answering. Nothing was deleted."
    CB_T.Eq s.Dump(), before
    s.FailOnRemove 2
    CB_T.Has Deleted(s, "People", 10001), "Nothing was deleted."
    CB_T.Eq s.Dump(), before
End Sub

Private Sub People()
    Dim s As CBFakeStore, text As String, before As String, id As Long
    CB_T.Start "AskPerson"
    Set s = Book()
    before = s.Dump()
    text = Asked(s, "People", 10001)
    CB_T.Has text, "Delete P10001 Ann Poe (A10001 Example Rights League) from the book for good?"
    CB_T.Has text, "The record of 2 cases will no longer name them: Doe v. Sample; Old v. Older (2019)."
    CB_T.Has text, "set their Status to Left"
    CB_T.Truth InStr(text, "nobody to contact") = 0, "Cy Dunn is left"
    CB_T.Has Asked(s, "People", 10005), "A10004 Test Policy Center stays in the book with nobody to contact. To delete that too, press No and use Delete amicus."
    CB_T.Has Asked(s, "People", 10006), "was merged into P10001. Delete that one."
    CB_T.Has Asked(s, "People", 77777), "The book has no person P77777."
    CB_T.Eq s.Dump(), before
    s.Update "Amici", 10001, CB_Schema.RowOf("Status", "Do not contact")
    CB_T.Has Asked(s, "People", 10001), "Lists will no longer warn you"

    CB_T.Start "DeletePerson"
    Set s = Book()
    CB_T.Eq Deleted(s, "People", 10001), "Deleted P10001 Ann Poe. They were the primary contact, so tick Primary contact for someone else."
    CB_T.Eq s.BackUps, 1
    CB_T.EqNote StillNamed(s, "10001 10006 10007", "PersonID PersonIDs Picked CounselPersonID"), "", "nor those merged into them"
    CB_T.EqNote PicksOf(s, 10001), "10002", "the other pick stays"
    CB_T.Eq s.Rows("Listings").Count & s.Rows("Amici").Count, "65"
    CB_T.Eq s.RowsWith("ChangeLog", "ActionName", "delete").Item(1).GetText("RecordIDs"), "P10001 P10006 P10007"
    CB_T.Eq Deleted(s, "People", 10002), "Deleted P10002 Cy Dunn. Nobody is picked for A10001 now on: Doe v. Sample."
    CB_T.EqNote PicksOf(s, 10001), "none", "nobody else steps in unasked"
    CB_T.Eq CB_TestSaved.Saved(s), "10001: 10002:10003 10003:10004 10004:10005"
    CB_T.EqNote PicksOf(s, 10002), "", "another amicus's list is left alone"

    CB_T.Start "DeleteUsualContact"
    Set s = Book()
    s.Update "Listings", CB_Apply.FindListing(s, 1001, 10001, "Listed by us").Item("ListingID"), CB_Schema.RowOf("Picked", "", "PersonIDs", "")
    CB_T.Eq Left$(CB_TestSaved.Saved(s), 11), "10001:10001"
    CB_T.Has Deleted(s, "People", 10001), "Nobody is picked for A10001 now on: Doe v. Sample. They were the primary contact"
    CB_T.EqNote Left$(CB_TestSaved.Saved(s), 7), "10001: ", "Cy Dunn isn't written to unasked"
    Set s = Book()
    s.Update "Listings", CB_Apply.FindListing(s, 1001, 10001, "Listed by us").Item("ListingID"), CB_Schema.RowOf("Picked", "", "PersonIDs", "")
    CB_T.EqNote Deleted(s, "People", 10002), "Deleted P10002 Cy Dunn.", "wasn't the one to write to"
    CB_T.Eq Left$(CB_TestSaved.Saved(s), 11), "10001:10001"

    CB_T.Start "NamelessPerson"
    id = s.Insert("People", CB_Schema.RowOf("AmicusID", 10002, "Email", "bo@example.org", "Status", "Current"))
    CB_T.Has Deleted(s, "People", id), "bo@example.org"
    CB_T.Truth InStr(s.Dump(), "bo@example.org") = 0, "the change history doesn't keep the address"
End Sub

' Sheets that were made before the deletion.
Private Sub Sheets()
    Dim s As CBFakeStore, g As CBGrid, out As TMMap, d As CBGrid
    CB_T.Start "SheetWithDeletedAmicus"
    Set s = Book()
    Set g = CB_TestCompare.Recorded(s)
    CB_T.Eq Left$(Deleted(s, "Amici", 10004), 7), "Deleted"
    CB_T.Eq CB_TestCompare.Told(CB_TestCompare.CompareWith(s, g, "")), "Category|Advocacy organizations||" & vbLf & "Skip|Test Policy Center||A10004 was deleted from the book. To add it again, type New"
    CB_T.EqNote CB_TestCompare.Told(CB_TestCompare.CompareWith(s, CB_TestCompare.Without(g, "7"), "")), "", "its row was deleted there too"
    CB_T.Eq Left$(Deleted(s, "Amici", 10001), 7), "Deleted"
    CB_T.EqNote CB_TestCompare.Told(CB_TestCompare.CompareWith(s, CB_TestCompare.Without(g, "7"), "")), "Category|Advocacy organizations||" & vbLf & "Skip|Example Rights League||A10001 was deleted from the book. To add it again, type New" & vbLf & "With row 5|Example Rights League||", "both its rows"

    CB_T.Start "SheetWithDeletedPerson"
    Set s = Book()
    Set g = CB_TestCompare.Recorded(s)
    CB_T.Eq Left$(Deleted(s, "People", 10002), 7), "Deleted"
    CB_T.EqNote CB_TestCompare.Told(CB_TestCompare.CompareWith(s, g, "")), "", "not proposed again"
    CB_TestCompare.PutCell g, 6, "Email", "cy@new.example"
    CB_T.Eq CB_TestCompare.Told(CB_TestCompare.CompareWith(s, g, "")), "Note|Example Rights League||Cy Dunn was deleted from the book, so what this row says about them isn't used"
    CB_TestCompare.PutCell g, 6, "Contact", "Bo Roe"
    CB_T.EqNote CB_TestCompare.Told(CB_TestCompare.CompareWith(s, g, "")), "Swap|Example Rights League|Bo Roe as the contact|", "someone else typed over them"

    CB_T.Start "DuplicatesSheet"
    Set s = Book()
    Set d = New CBGrid
    d.Init 3
    d.AddRow Array("ID 1", "ID 2", "Merged into")
    d.AddRow Array("A10003", "A10004", "A10004")
    d.AddRow Array("P10004", "P10005", "P10005")
    CB_T.Eq Left$(Deleted(s, "Amici", 10003), 7), "Deleted"
    CB_T.EqNote CB_Flow.ApplyDuplicates(s, d), "Nothing to merge.", "a pair with a deleted one is settled"
End Sub

' The next email sheet is made from the last one, which may still have a deleted amicus on it.
Private Sub EmailSheets()
    Dim s As CBFakeStore, xl As Object, folder As String, out As TMMap, g As CBGrid, r As Long, all As String, ran As Boolean, batch As TMBatch, errText As String, text As String
    folder = CB_TestExcel.TestFolder
    If Len(folder) = 0 Then folder = Environ("CB_TEST_DIR")
    If Len(folder) = 0 Then Exit Sub
    folder = TM_Util.PathJoin(folder, "deleted")
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    CB_T.Start "EmailSheetAfterDeleting"
    ran = (Len(CB_TestExcel.TestFolder) = 0)
    If ran Then Set CB_Excel.FakeExcel = Application
    Set xl = CB_Excel.NewHidden()
    Set s = Book()
    Set out = CB_Flow.WriteEmailSheetFor(s, xl, 1001, New Collection, folder, False, New TMMap, Nothing)
    CB_T.Eq Left$(Deleted(s, "Amici", 10003), 7), "Deleted"
    CB_T.Eq Left$(Deleted(s, "People", 10002), 7), "Deleted"
    Set batch = TM_Excel.ReadWorkbook(xl, out.GetText("Path"), errText)
    text = CB_Generate.Doubts(s, 1001, batch, "", Nothing)
    CB_T.Has text, "No longer in the book, but still on this sheet: "
    CB_T.Has text, "gil@press.example"
    CB_T.Has text, "cy@example.org (CC)"
    Set out = CB_Flow.WriteEmailSheetFor(s, xl, 1001, New Collection, folder, False, New TMMap, Nothing)
    CB_T.Has out.GetText("Text"), "removed"
    CB_T.Has out.GetText("Text"), "(3 emails to build)"
    Set g = CB_Excel.ReadGrid(xl, out.GetText("Path"), "Recipients")
    For r = 2 To g.RowCount()
        all = all & g.Under(r, "To") & " " & g.Under(r, "Cc") & " "
    Next r
    CB_T.Has all, "ann@example.org"
    CB_T.Truth InStr(all, "gil@press.example") = 0 And InStr(all, "cy@example.org") = 0, "nobody deleted is on it: " & all
    Set batch = TM_Excel.ReadWorkbook(xl, out.GetText("Path"), errText)
    CB_T.Eq errText & CB_Generate.Doubts(s, 1001, batch, "", Nothing), ""
    CB_T.Eq Left$(Deleted(s, "People", 10003), 7), "Deleted"
    CB_T.EqNote CB_Generate.Doubts(s, 1001, batch, "", Nothing), "No longer in the book, but still on this sheet: dee@example.edu. New makes a sheet without them." & vbLf, "before drafts are built from it"
    CB_Excel.CloseHidden xl
    If ran Then Set CB_Excel.FakeExcel = Nothing
End Sub

Public Sub Run()
    Amici
    People
    Sheets
    EmailSheets
End Sub
