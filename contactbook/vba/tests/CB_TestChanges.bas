Attribute VB_Name = "CB_TestChanges"
Option Explicit

' Compares an edited attorney sheet, passes the result through the review sheets, and applies it.
' choose is "" or "name of the row's action=what the person typed instead", e.g. "Decide=Update".
Private Function Applied(ByVal s As CBFakeStore, ByVal g As CBGrid, ByVal choose As String) As String
    Dim found As TMMap, review As CBGrid, r As Long, at As Long
    Set found = CB_TestCompare.CompareWith(s, g, "")
    Set review = CB_Apply.ReviewGrid(found)
    at = InStr(choose, "=")
    For r = 2 To review.RowCount()
        If at > 0 Then
            If review.Under(r, "Action") = Left$(choose, at - 1) Then review.SetCell r, review.ColumnOf("Action"), Mid$(choose, at + 1)
        End If
    Next r
    Applied = Saving(s, CB_Apply.ReadReview(review, CB_Apply.CategoryGrid(found)))
End Function

Private Function Saving(ByVal s As CBFakeStore, ByVal reviewed As TMMap) As String
    On Error GoTo Failed
    Saving = CB_Changes.Apply(s, reviewed, 1001, "back.xlsx")
    Exit Function
Failed:
    Saving = "ERROR " & Err.Description
End Function

Private Function Cell(ByVal s As CBFakeStore, ByVal table As String, ByVal id As Long, ByVal column As String) As String
    Cell = s.Find(table, id).GetText(column)
End Function

Private Function OneRow(ByVal row As TMMap) As TMMap
    Dim out As TMMap, rows As Collection
    Set out = New TMMap
    Set rows = New Collection
    rows.Add row
    out.Add "Rows", rows
    out.Add "Categories", New Collection
    Set OneRow = out
End Function

Private Function RowFrom(ByVal text As String) As TMMap
    Dim out As TMMap, parts As Variant, i As Long, at As Long
    Set out = New TMMap
    parts = Split(text, "|")
    For i = 0 To UBound(parts)
        at = InStr(parts(i), "=")
        out.Add Left$(parts(i), at - 1), Mid$(parts(i), at + 1)
    Next i
    Set RowFrom = out
End Function

Private Sub Several()
    Dim s As CBFakeStore, g As CBGrid, before As String, id As Long
    ' One sheet with most kinds of change at once.
    Set s = CB_TestAttorney.TwoPicked()
    Set g = CB_TestCompare.Recorded(s)
    CB_TestCompare.PutCell g, 5, "Contact", "Bo Roe"
    CB_TestCompare.PutCell g, 5, "Email", "bo@example.org"
    CB_TestCompare.PutCell g, 3, "Email", "dee@new.example"
    CB_TestCompare.PutCell g, 3, "Contact", "Dee Lane-Fox"
    CB_TestCompare.PutCell g, 9, "Organization", "Sample Press Club"
    CB_TestCompare.PutCell g, 9, "Notes", "Ask Gil first"
    CB_TestCompare.PutCell g, 9, "Filing", "Filed in Smith v. Example (2019)"
    Set g = CB_TestCompare.Without(g, "7")
    g.AddRow Array("Bright Line Forum", "Hal Orr", "", "hal@bright.example", "", "", "Knows Ann")
    before = s.Dump()
    s.FailOnInsert 2
    CB_T.Start "AllOrNone"
    CB_T.Has Applied(s, g, ""), "Nothing was saved."
    CB_T.Truth s.Dump() = before, "the book is as it was"
    s.FailOnInsert 0
    CB_T.Start "Several"
    CB_T.Eq Applied(s, g, ""), "Took 1 off the list, updated 3, added 1."
    CB_T.Start "TakeOff"
    CB_T.Eq Cell(s, "Listings", 4, "OnList"), "no"
    CB_T.Has Cell(s, "Listings", 4, "Notes"), "Taken off in review, " & CB_Schema.Today() & " (back.xlsx)"
    CB_T.Start "Swap"
    CB_T.EqNote Cell(s, "Listings", 1, "Picked"), "10007;10002", "Bo Roe first, Cy Dunn still second"
    CB_T.Eq CB_Text.FullName(s.Find("People", 10007)) & "|" & Cell(s, "People", 10007, "Email"), "Bo Roe|bo@example.org"
    CB_T.Eq Cell(s, "People", 10001, "Status") & "|" & Cell(s, "People", 10001, "Email"), "Current|ann@example.org"
    CB_T.Start "Update"
    CB_T.Eq Cell(s, "People", 10003, "Email") & "|" & Cell(s, "People", 10003, "PreviousEmails") & "|" & Cell(s, "People", 10003, "LastName"), "dee@new.example|dee@example.edu|Lane-Fox"
    CB_T.Eq Cell(s, "Amici", 10003, "AmicusName") & "|" & s.RowsWith("Aliases", "AmicusID", 10003).Item(s.RowsWith("Aliases", "AmicusID", 10003).Count).GetText("AliasName"), "Sample Press Club|Sample Press Group"
    CB_T.Eq Cell(s, "Listings", 3, "Notes"), "Ask Gil first (back.xlsx)"
    CB_T.EqNote Cell(s, "Amici", 10003, "Notes"), "", "a note about this case stays with the case"
    CB_T.Truth Not CB_Apply.FindListing(s, CB_Cases.FindCase(s, "Smith v. Example (2019)"), 10003, "Filed amicus brief") Is Nothing, "the past case"
    CB_T.Start "Added"
    id = CB_Apply.FindListing(s, 1001, 10005, "Listed by us").Item("ListingID")
    CB_T.Eq Cell(s, "Amici", 10005, "AmicusName") & "|" & Cell(s, "Listings", id, "OnList") & "|" & Cell(s, "Listings", id, "Picked"), "Bright Line Forum|yes|10006"
    CB_T.Eq Cell(s, "Listings", id, "Notes"), "Knows Ann (back.xlsx)"
    CB_T.Start "AppliedTwice"
    CB_T.Eq CB_TestCompare.CompareWith(s, g, "").GetText("Summary"), "Nothing was changed on this sheet."
End Sub

Private Sub Choices()
    Dim s As CBFakeStore, g As CBGrid, row As TMMap
    CB_T.Start "Undecided"
    Set s = CB_TestAttorney.TwoPicked()
    Set g = CB_TestCompare.Recorded(s)
    g.SetStruck 7, "all"
    CB_T.Eq Applied(s, g, ""), "ERROR 1 row still needs a choice: 7. Nothing was saved."
    CB_T.Eq Applied(s, g, "Decide=Keep"), "Nothing was changed."
    CB_T.Eq Applied(s, g, "Decide=Take of"), "ERROR 1 row still needs a choice: 7. Nothing was saved."
    CB_T.Start "ConflictSettled"
    s.Update "People", 10001, CB_Schema.RowOf("Email", "ann@new.example")
    Set g = CB_TestCompare.Recorded(CB_TestAttorney.TwoPicked())
    CB_TestCompare.PutCell g, 5, "Email", "ann@third.example"
    CB_T.Eq Applied(s, g, "Decide=Keep") & Cell(s, "People", 10001, "Email"), "Nothing was changed.ann@new.example"
    CB_T.Eq Applied(s, g, "Decide=Update") & Cell(s, "People", 10001, "Email"), "Updated 1.ann@third.example"

    ' One row at a time, as the Review sheet gives them.
    CB_T.Start "Drop"
    Set s = CB_TestAttorney.TwoPicked()
    CB_T.Eq Saving(s, OneRow(RowFrom("SheetRow=5|Action=Drop|AmicusID=A10001|PersonID=P10002"))), "Updated 1."
    CB_T.Eq Cell(s, "Listings", 1, "Picked"), "10001"
    CB_T.Eq Saving(s, OneRow(RowFrom("Action=drop|AmicusID=A10001|PersonID=P10001"))) & Cell(s, "Listings", 1, "Picked"), "Updated 1.none"
    CB_T.Start "Use"
    CB_T.Eq Saving(s, OneRow(RowFrom("Action=Use|AmicusID=A10001|PersonID=P10002"))) & Cell(s, "Listings", 1, "Picked"), "Updated 1.10002"
    CB_T.Start "Moved"
    Set row = RowFrom("Action=Update|AmicusID=A10002|PersonID=P10003|Category=Press Organizations")
    CB_T.Eq Saving(s, OneRow(row)) & Cell(s, "Listings", 2, "Category") & s.RowsWith("AmicusTags", "AmicusID", 10002).Count, "Updated 1.Press Organizations1"
    CB_T.Eq Saving(s, OneRow(RowFrom("Action=Add tag|AmicusID=A10002|Category=Press"))) & s.RowsWith("AmicusTags", "AmicusID", 10002).Count, "Updated 1.2"
    CB_T.Start "Outcome"
    Set row = RowFrom("SheetRow=7|Action=Update|AmicusID=A10004|PersonID=P10005|Outcome=signed")
    CB_T.Eq Saving(s, OneRow(row)) & Cell(s, "Listings", 4, "Outcome") & Cell(s, "Listings", 4, "PersonIDs"), "Updated 1.Signed10005"
    row.Add "Outcome", "Perhaps"
    CB_T.Has Saving(s, OneRow(row)), "ERROR Row 7: the outcome ""Perhaps"" must be Listed"
    CB_T.Start "SecondRowSameAmicus"
    s.Update "Amici", 10004, CB_Schema.RowOf("AmicusName", "Test Policy Centre")
    Set row = RowFrom("Action=Update|Name=Test Policy Center|Matched=Test Policy Center|AmicusID=A10004|PersonID=P10005")
    row.Add "Role", "President"
    CB_T.EqNote Saving(s, OneRow(row)) & Cell(s, "Amici", 10004, "AmicusName") & Cell(s, "People", 10005, "Title"), "Updated 1.Test Policy CentrePresident", "a name nobody edited isn't put back"
    CB_T.Start "BadIds"
    CB_T.Eq Saving(s, OneRow(RowFrom("SheetRow=4|Action=Update|Name=Nobody|AmicusID="))), "ERROR Row 4: the Amicus ID isn't one in the book. Nothing was saved."
    CB_T.Eq Saving(s, OneRow(RowFrom("SheetRow=4|Action=Drop|AmicusID=A10001|PersonID=P10005"))), "ERROR Row 4: the Person ID isn't a contact of Example Rights League. Nothing was saved."

    CB_T.Start "BouncedContact"
    s.Update "People", 10002, CB_Schema.RowOf("Status", "Bounced")
    Set row = RowFrom("Action=Swap|AmicusID=A10001|PersonID=P10001|Contact=Cy Dunn|Email=cy@example.org")
    CB_T.EqNote Saving(s, OneRow(row)) & Cell(s, "People", 10002, "Status"), "Updated 1.Bounced", "the address that bounced stays marked"
    Set row = RowFrom("Action=Update|AmicusID=A10001|PersonID=P10002|Email=cy@new.example")
    CB_T.Eq Saving(s, OneRow(row)) & Cell(s, "People", 10002, "Status") & Cell(s, "People", 10002, "Email"), "Updated 1.Currentcy@new.example"

    CB_T.Start "AddsContact"
    Set s = CB_TestAttorney.TwoPicked()
    Set row = RowFrom("SheetRow=8|Kind=amicus|Action=Match A10004|Name=Test Policy Center|Contact=Lu Park")
    row.Add "Email", "lu@policy.example"
    CB_T.Eq Saving(s, OneRow(row)) & Cell(s, "Listings", 4, "Picked"), "Updated 1.10005;10006"
    s.Update "Listings", 4, CB_Schema.RowOf("OnList", "no")
    CB_T.EqNote Saving(s, OneRow(row)) & Cell(s, "Listings", 4, "Picked") & Cell(s, "Listings", 4, "OnList"), "Added 1.10006yes", "back on the list with the contact on its row"
End Sub

Public Sub Run()
    Several
    Choices
End Sub
