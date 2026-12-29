Attribute VB_Name = "CB_TestAttorney"
Option Explicit

' Picks both of Example Rights League's contacts.
Public Function TwoPicked() As CBFakeStore
    Dim s As CBFakeStore
    Set s = CB_TestSaved.ListBook()
    s.Update "Listings", 1, CB_Schema.RowOf("Picked", "10001;10002")
    Set TwoPicked = s
End Function

Public Function Attorney(ByVal s As CBFakeStore) As CBGrid
    Set Attorney = CB_Sheets.AttorneyGrid(s, CB_Lists.SavedList(s, 1001), 1001)
End Function

Private Function RowText(ByVal g As CBGrid, ByVal r As Long) As String
    Dim c As Long
    For c = 1 To g.ColCount()
        If c > 1 Then RowText = RowText & "|"
        RowText = RowText & g.Text(r, c)
    Next c
End Function

Public Sub Change(ByVal s As CBFakeStore, ByVal name As String, ByVal value As String)
    s.Update "Settings", s.RowsWith("Settings", "SettingName", name).Item(1).Item("SettingID"), CB_Schema.RowOf("SettingValue", value)
End Sub

Private Function SaveSetting(ByVal s As CBFakeStore, ByVal name As String, ByVal value As String) As String
    Dim g As CBGrid, r As Long, text As String
    On Error GoTo Failed
    Set g = CB_Edit.TableGrid(s, "Settings")
    For r = 2 To g.RowCount()
        If g.Under(r, "SettingName") = name Then g.SetCell r, g.ColumnOf("SettingValue"), value
    Next r
    text = CB_Edit.SaveTable(s, "Settings", g)
    SaveSetting = CB_Schema.Setting(s, name)
    Exit Function
Failed:
    SaveSetting = "ERROR " & Err.Description
End Function

Private Sub Layout()
    Dim s As CBFakeStore, g As CBGrid, id As Long, i As Long, rows As Collection, before As Long, out As CBGrid
    CB_T.Start "SevenColumns"
    Set s = TwoPicked()
    Set g = Attorney(s)
    CB_T.Eq g.RowCount(), 9
    CB_T.Eq RowText(g, 1), "Organization|Contact|Role|Email|Status|Filing|Notes|Amicus ID|Person ID"
    CB_T.Eq RowText(g, 2), "Academics||||||||"
    CB_T.Eq RowText(g, 3), "Prof. Dee Lane|Dee Lane|Professor|dee@example.edu||||A10002|P10003"
    CB_T.Eq RowText(g, 4), "Advocacy organizations||||||||"
    CB_T.Eq RowText(g, 5), "Example Rights League|Ann Poe|Legal Director|ann@example.org||||A10001|P10001"
    CB_T.Eq RowText(g, 6), "Example Rights League|Cy Dunn|Staff Attorney|cy@example.org||||A10001|P10002"
    CB_T.Eq RowText(g, 7), "Test Policy Center|Ida Moss|Director|ida@policy.example||||A10004|P10005"
    CB_T.Eq RowText(g, 8), "Press Organizations||||||||"
    CB_T.Eq RowText(g, 9), "Sample Press Group|Gil Hart|Editor|gil@press.example||||A10003|P10004"
    CB_T.Eq g.FormatKey(2) & g.FormatKey(3) & g.FormatKey(4) & g.FormatKey(8), "boldboldbold"
    CB_T.Start "SubHeaders"
    s.Update "Listings", 2, CB_Schema.RowOf("Category", "Law professors")
    s.Update "Listings", 4, CB_Schema.RowOf("Category", "uncategorized")
    id = s.Insert("Amici", CB_Schema.RowOf("AmicusName", "Untagged Union", "Kind", "Organization", "Status", "Active"))
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1001, "AmicusID", id, "Role", "Listed by us", "Outcome", "Listed")
    Set g = Attorney(s)
    CB_T.EqNote g.Text(2, 1), "Law professors", "the case's own wording, in the place of the tag it stands for"
    CB_T.EqNote g.Text(4, 1) & "/" & g.Text(7, 1), "Advocacy organizations/Test Policy Center", "a label to ignore gives the tag's"
    CB_T.EqNote g.Text(10, 1) & "/" & g.Text(11, 1) & "/" & g.Text(11, 2), "Uncategorized/Untagged Union/", "last, and nobody to write to still has a row"

    CB_T.Start "Filing"
    Set s = TwoPicked()
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Smith v. Example", "Kind", "Past filing", "Court", "Supreme Court", "Decided", "2019")     ' 1002
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Roe v. Sample", "Kind", "Past filing", "Court", "9th Cir.", "Decided", "2020-05-01")
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Old v. Undated", "Kind", "Past filing")
    s.Insert "Cases", CB_Schema.RowOf("ShortName", "Poe v. City", "Kind", "Outreach")
    For i = 1002 To 1004
        s.Insert "Listings", CB_Schema.RowOf("CaseID", 2006 - i, "AmicusID", 10001, "Role", "Filed amicus brief")
    Next i
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1005, "AmicusID", 10001, "Role", "Listed by us", "Outcome", "Declined")
    s.Insert "Listings", CB_Schema.RowOf("CaseID", 1005, "AmicusID", 10002, "Role", "Listed by us", "Outcome", "Signed")
    s.Update "Listings", 1, CB_Schema.RowOf("Outcome", "Signed")
    Set g = Attorney(s)
    CB_T.Eq g.Under(5, "Filing"), "Filed in Roe v. Sample (9th Cir. 2020); Smith v. Example (2019); Old v. Undated"
    CB_T.Eq g.Under(6, "Filing"), ""
    CB_T.EqNote g.Under(3, "Filing"), "Filed in Poe v. City", "signed on in one of our own cases"

    CB_T.Start "Status"
    CB_T.Eq g.Under(5, "Status") & "/" & g.Under(6, "Status") & "/" & g.Under(7, "Status"), "Signed/Signed/"
    s.Update "Listings", 1, CB_Schema.RowOf("Outcome", "Drafted")
    s.Update "Listings", 4, CB_Schema.RowOf("Outcome", "Declined")
    Set g = Attorney(s)
    CB_T.Eq g.Under(5, "Status") & "/" & g.Under(7, "Status"), "/Declined"

    CB_T.Start "Columns"
    CB_T.Eq SaveSetting(s, "attorney_columns", "organization; EMAIL ;phone"), "Organization;Email;Phone"
    Set g = Attorney(s)
    CB_T.Eq RowText(g, 1), "Organization|Email|Phone|Amicus ID|Person ID"
    CB_T.Eq RowText(g, 5), "Example Rights League|ann@example.org||A10001|P10001"
    CB_T.Has SaveSetting(s, "attorney_columns", "Organization;Email;Fax"), "attorney_columns has ""Fax"", but each column must be one of: Organization, Contact"
    CB_T.Has SaveSetting(s, "attorney_columns", "Organization;Contact"), "must keep Organization and Email"
    CB_T.Has SaveSetting(s, "attorney_columns", "Organization;Email;email"), "Email twice"
    CB_T.Has SaveSetting(s, "attorney_group", "Typo"), "no tags in the group ""Typo"""
    CB_T.Has SaveSetting(s, "attorney_contacts", "some"), "attorney_contacts must be one of: picked, all"
    CB_T.Start "BookNotes"
    Set s = TwoPicked()
    s.Update "Amici", 10001, CB_Schema.RowOf("Notes", "Prefers phone")
    CB_T.Eq Attorney(s).Under(5, "Notes"), ""
    CB_T.Eq SaveSetting(s, "attorney_notes", "Book"), "book"
    CB_T.Eq Attorney(s).Under(5, "Notes") & Attorney(s).Under(6, "Notes"), "Prefers phone"
    CB_T.Start "EveryContact"
    Set s = CB_TestSaved.ListBook()
    s.Update "Listings", 1, CB_Schema.RowOf("Picked", "10002")
    s.Update "Listings", 3, CB_Schema.RowOf("Picked", "none")
    CB_T.Eq SaveSetting(s, "attorney_contacts", "all"), "all"
    Set g = Attorney(s)
    CB_T.Eq Left$(RowText(g, 1), 33), "Organization|Contact|Use|Role|Ema"
    CB_T.Eq g.Text(5, 2) & g.Text(5, 3) & "/" & g.Text(6, 2) & g.Text(6, 3) & "/" & g.Text(9, 2) & g.Text(9, 3), "Cy Dunnx/Ann Poe/Gil Hart"
    CB_T.Start "NobodyPicked"
    Change s, "attorney_contacts", "picked"
    Set g = Attorney(s)
    CB_T.Eq RowText(g, 8), "Sample Press Group|||||||A10003|"
    CB_T.EqNote CB_Sheets.RowsToRecord(g).Item(4).GetText("Category") & CB_Sheets.RowsToRecord(g).Item(4).GetText("AmicusID") & CB_Sheets.RowsToRecord(g).Item(4).GetText("PersonIDs"), "Press Organizations10003", "recorded under its sub-header"

    CB_T.Start "ImportsBackUnchanged"
    Set s = TwoPicked()
    Set out = Attorney(s)
    Set rows = CB_TestPropose.Proposal(s, out).Item("Rows")
    CB_T.Eq rows.Count, 8
    For i = 1 To rows.Count
        If rows.Item(i).GetText("Kind") = "category" Then
            CB_T.Eq rows.Item(i).GetText("Action"), "Category"
        ElseIf rows.Item(i).GetText("Contact") = "Cy Dunn" Then
            CB_T.Has rows.Item(i).GetText("Action"), "With row "
        Else
            CB_T.Eq rows.Item(i).GetText("Action"), "Match " & rows.Item(i).GetText("AmicusID")
        End If
        CB_T.Eq rows.Item(i).GetText("Differences"), ""
    Next i
    before = s.Rows("AmicusTags").Count
    CB_T.Has CB_Apply.Apply(s, CB_TestApply.Reviewed(s, out), 1001, "case.xlsx"), "Added 0 amici and 0 people; matched 4"
    CB_T.EqNote s.Rows("AmicusTags").Count, before, "no tags gained"
End Sub

Private Function GridError(ByVal s As CBFakeStore, ByVal g As CBGrid) As String
    Dim out As CBGrid, rows As Collection
    On Error GoTo Failed
    Set out = CB_Sheets.ContactGrid(s, g, rows)
    Exit Function
Failed:
    GridError = Err.Description
End Function

Private Sub EmailSheets()
    Dim s As CBFakeStore, g As CBGrid, out As CBGrid, rows As Collection
    CB_T.Start "EmailSheetRows"
    Set s = TwoPicked()
    Set g = CB_Generate.EmailGrid(s, CB_Lists.SavedList(s, 1001), 1001, Nothing)
    Set out = CB_Sheets.ContactGrid(s, g, rows)
    CB_T.Eq RowText(out, 2), "Example Rights League|Ann Poe|Legal Director|ann@example.org|A10001|P10001"
    CB_T.Eq RowText(out, 3), "Example Rights League|Cy Dunn|Staff Attorney|cy@example.org|A10001|P10002"
    CB_T.Eq RowText(out, 4), "Prof. Dee Lane|Dee Lane|Professor|dee@example.edu|A10002|P10003"
    CB_T.Eq rows.Item(1) & rows.Item(2) & rows.Item(3), "223"
    CB_T.Start "FullNameColumn"
    Set g = CB_Generate.EmailGrid(s, CB_Lists.SavedList(s, 1001), 1001, CB_Import.Parts("Contact;Case"))
    Set out = CB_Sheets.ContactGrid(s, g, rows)
    CB_T.EqNote RowText(out, 2), "Example Rights League|Ann Poe||ann@example.org|A10001|P10001", "Last name and Contact, without a First name column"
    CB_T.Start "HandMadeHeadings"
    Set g = New CBGrid
    g.Init 6
    g.AddRow Array("To", "First", "LAST", "Company", "Position", "cc")
    g.AddRow Array("ann@example.org", "Ann", "Poe", "Example Rights League", "Counsel", "cy@example.org; new@example.org")
    g.AddRow Array("", "", "", "", "", "")
    g.AddRow Array("hal@bright.example", "Hal", "Orr", "Bright Line Forum", "", "")
    Set out = CB_Sheets.ContactGrid(s, g, rows)
    CB_T.Eq out.RowCount(), 5
    CB_T.Eq RowText(out, 2), "Example Rights League|Ann Poe|Counsel|ann@example.org||"
    CB_T.Eq RowText(out, 3), "Example Rights League|Cy Dunn|Staff Attorney|cy@example.org||P10002"
    CB_T.Eq RowText(out, 4), "Example Rights League|||new@example.org||"
    CB_T.Eq RowText(out, 5) & rows.Item(4), "Bright Line Forum|Hal Orr||hal@bright.example||4"
    g.SetCell 1, 4, "Client"
    CB_T.Eq GridError(s, g), "The Recipients tab has no Organization column, so the book can't tell who the emails are for."
End Sub

Public Sub Run()
    Layout
    EmailSheets
End Sub
