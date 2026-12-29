Attribute VB_Name = "CB_TestSheets"
' Reading made-up past-amicus sheets in the layout the design gives.
Option Explicit

Private mSeeded As CBFakeStore

Public Function SeededStore() As CBFakeStore
    Dim s As CBFakeStore
    If mSeeded Is Nothing Then
        Set mSeeded = New CBFakeStore
        CB_Schema.SeedDefaults mSeeded
    End If
    Set s = New CBFakeStore
    s.CopyFrom mSeeded
    Set SeededStore = s
End Function

' The design's sample. firstHeading is "Organization" or "Name".
Public Function Sample(ByVal firstHeading As String) As CBGrid
    Dim g As CBGrid
    Set g = New CBGrid
    g.Init 7
    g.AddRow Array(firstHeading, "Contact", "Role", "Email", "Status", "Filing", "Notes")
    g.AddRow Array("Advocacy Organizations")
    g.AddRow Array("Example Rights League", "Ann Poe", "Legal Director", "ann@example.org", "Signed", "Smith v. Example", "Also try Bo Roe bo@example.org")
    g.AddRow Array("", "Cy Dunn", "Staff Attorney", "cy@example.org")
    g.AddRow Array("Academics")
    g.AddRow Array("Prof. Dee Lane", "Dee Lane", "Professor", "dee@example.edu", "Declined")
    Set Sample = g
End Function

Public Function Outline(ByVal rows As Collection) As String
    Dim i As Long, s As String
    For i = 1 To rows.Count
        s = s & rows.Item(i).GetText("SheetRow") & " " & rows.Item(i).GetText("Kind") & " " & rows.Item(i).GetText("Name") & _
            " [" & rows.Item(i).GetText("Category") & "] " & rows.Item(i).GetText("Contact") & " " & rows.Item(i).GetText("Email") & vbLf
    Next i
    Outline = s
End Function

Private Function ReadError(ByVal s As CBFakeStore, ByVal g As CBGrid) As String
    Dim r As Collection
    On Error GoTo Failed
    Set r = CB_Import.ReadRows(s, g)
    Exit Function
Failed:
    ReadError = Err.Description
End Function

Private Sub CopyRows(ByVal source As CBGrid, ByVal into As CBGrid)
    Dim r As Long, c As Long
    For r = 1 To source.RowCount()
        into.AddRow Array("")
        For c = 1 To source.ColCount()
            into.SetCell into.RowCount(), c, source.Text(r, c)
        Next c
    Next r
End Sub

' The sample with headings the book doesn't know, and a column of its own.
Public Function OddSample() As CBGrid
    Dim g As CBGrid
    Set g = New CBGrid
    g.Init 5
    g.AddRow Array("Group/Individual", "Contact", "Address", "Docket", "Status")
    g.AddRow Array("Advocacy Organizations")
    g.AddRow Array("Example Rights League", "Ann Poe", "ann@example.org", "12-3", "Signed")
    g.AddRow Array("Prof. Dee Lane", "Dee Lane", "dee@example.edu")
    Set OddSample = g
End Function

Private Function ChosenError(ByVal s As CBFakeStore, ByVal g As CBGrid, ByVal columns As CBGrid) As String
    Dim v As Variant
    On Error GoTo Failed
    v = CB_Import.FieldsChosen(s, g, columns)
    ChosenError = "none"
    Exit Function
Failed:
    ChosenError = Err.Description
End Function

Private Sub Columns()
    Dim s As CBFakeStore, g As CBGrid, x As CBGrid, r As Collection, before As String, i As Long, fields As Variant
    Set s = SeededStore()
    before = s.Dump()
    CB_T.Start "ColumnsSheet"
    Set g = OddSample()
    fields = CB_Import.GuessFields(s, g)
    CB_T.Truth Not CB_Import.HasName(fields), "no organization heading"
    Set x = CB_Import.ColumnsGrid(g, fields, 1)
    CB_T.Eq x.Text(2, 1) & "|" & x.Text(2, 2) & "|" & x.Text(2, 3) & "|" & x.Text(2, 4), "A|Group/Individual|Advocacy Organizations | Example Rights League | Prof. Dee Lane|Notes"
    CB_T.Eq x.Text(3, 4) & "|" & x.Text(4, 2) & "|" & x.Text(4, 4) & "|" & x.Text(6, 4), "Contact|Address|Notes|Status"
    CB_T.Eq x.Text(2, 6) & "|" & x.Text(13, 6) & "|" & x.Text(13, 1), "Organization|Ignore|"
    CB_T.Eq CB_Import.UnknownHeadings(g, fields, 1), "Group/Individual, Address, Docket"

    CB_T.Start "ColumnsChosen"
    CB_T.Has ChosenError(s, g, x), "Type Organization beside exactly one column"
    x.SetCell 2, 4, "organization"
    x.SetCell 4, 4, "EMAIL"
    fields = CB_Import.FieldsChosen(s, g, x)
    Set r = CB_Import.ReadRowsAs(s, g, fields)
    CB_T.Eq Outline(r), "2 category Advocacy Organizations []  " & vbLf & _
        "3 amicus Example Rights League [Advocacy Organizations] Ann Poe ann@example.org" & vbLf & _
        "4 amicus Prof. Dee Lane [Advocacy Organizations] Dee Lane dee@example.edu" & vbLf
    CB_T.Eq r.Item(2).GetText("Notes"), "Docket: 12-3"
    x.SetCell 5, 4, ""
    Set r = CB_Import.ReadRowsAs(s, g, CB_Import.FieldsChosen(s, g, x))
    CB_T.EqNote r.Item(2).GetText("Notes"), "", "blank means ignore"
    CB_T.EqNote s.Dump(), before, "the default headings are as they were"

    CB_T.Start "ColumnsRefused"
    x.SetCell 3, 4, "Organization"
    CB_T.Has ChosenError(s, g, x), "exactly one column"
    x.SetCell 3, 4, "Contcat"
    CB_T.Has ChosenError(s, g, x), "Column B goes to ""Contcat"", but it must be one of: Organization, Contact"
    x.SetCell 3, 4, "Contact"
    g.SetCell 1, 3, "Email"
    CB_T.Has ChosenError(s, g, x), "Column C of the past sheet is headed Email now, not Address"
    x.SetCell 4, 1, "Q"
    CB_T.Has ChosenError(s, g, x), "no row for column C (Email)"

    CB_T.Start "ColumnsUnchanged"
    Set g = Sample("Name")
    fields = CB_Import.GuessFields(s, g)
    Set x = CB_Import.ColumnsGrid(g, fields, 1)
    CB_T.Eq Outline(CB_Import.ReadRowsAs(s, g, CB_Import.FieldsChosen(s, g, x))), Outline(CB_Import.ReadRows(s, g))
    CB_T.Eq CB_Import.ReadRowsAs(s, g, CB_Import.FieldsChosen(s, g, x)).Item(2).GetText("Notes"), "Also try Bo Roe bo@example.org"
    CB_T.Start "ManyColumns"
    Set g = New CBGrid
    g.Init 28
    g.AddRow Array("Organization")
    g.SetCell 1, 28, "Email"
    g.AddRow Array("Example Rights League")
    Set x = CB_Import.ColumnsGrid(g, CB_Import.GuessFields(s, g), 1)
    CB_T.Eq x.Text(3, 1) & x.Text(3, 2), "ABEmail"
End Sub

Public Sub Run()
    Columns
    Rows
End Sub

Private Sub Rows()
    Dim s As CBFakeStore, g As CBGrid, r As Collection, want As String, x As CBGrid
    Set s = SeededStore()

    CB_T.Start "SampleSheet"
    want = "2 category Advocacy Organizations []  " & vbLf & _
           "3 amicus Example Rights League [Advocacy Organizations] Ann Poe ann@example.org" & vbLf & _
           "4 person  [Advocacy Organizations] Cy Dunn cy@example.org" & vbLf & _
           "5 category Academics [Advocacy Organizations]  " & vbLf & _
           "6 amicus Prof. Dee Lane [Academics] Dee Lane dee@example.edu" & vbLf
    Set r = CB_Import.ReadRows(s, Sample("Organization"))
    CB_T.Eq Outline(r), want
    CB_T.Eq r.Item(2).GetText("Role"), "Legal Director"
    CB_T.Eq r.Item(2).GetText("Status"), "Signed"
    CB_T.Eq r.Item(2).GetText("Filing"), "Smith v. Example"
    CB_T.Eq r.Item(2).GetText("ExtraEmails"), "bo@example.org"
    CB_T.Start "NameHeading"
    CB_T.Eq Outline(CB_Import.ReadRows(s, Sample("Name"))), want

    CB_T.Start "NameOnlyAsks"
    Set g = Sample("Organization")
    g.AddRow Array("Quiet Institute")
    g.AddRow Array("Loud Institute", "Al Roe")
    Set r = CB_Import.ReadRows(s, g)
    CB_T.Eq r.Item(6).GetText("Kind"), "ask"
    CB_T.Eq r.Item(7).GetText("Category"), "Academics"

    CB_T.Start "CategoryByFormat"
    g.SetFormat 7, "bold"
    CB_T.Eq CB_Import.ReadRows(s, g).Item(6).GetText("Kind"), "category"
    CB_T.Eq CB_Import.ReadRows(s, g).Item(7).GetText("Category"), "Quiet Institute"
    s.Update "Settings", s.RowsWith("Settings", "SettingName", "category_by_format").Item(1).Item("SettingID"), CB_Schema.RowOf("SettingValue", "no")
    CB_T.Eq CB_Import.ReadRows(s, g).Item(6).GetText("Kind"), "ask"
    Set s = SeededStore()
    g.SetFormat 8, "bold"
    CB_T.EqNote CB_Import.ReadRows(s, g).Item(6).GetText("Kind"), "ask", "a format that full rows use too says nothing"

    CB_T.Start "UnknownFirstCategory"
    Set g = New CBGrid
    g.Init 3
    g.AddRow Array("Organization", "Contact", "Phone 2")
    g.AddRow Array("Friends of the Court")
    g.AddRow Array("Example League", "Ann Poe", "555-0100")
    Set r = CB_Import.ReadRows(s, g)
    CB_T.Eq r.Item(1).GetText("Kind"), "category"
    CB_T.Eq r.Item(2).GetText("Category"), "Friends of the Court"
    CB_T.EqNote r.Item(2).GetText("Notes"), "Phone 2: 555-0100", "an unknown column is kept"

    CB_T.Start "NoNameHeading"
    Set g = New CBGrid
    g.Init 2
    g.AddRow Array("Contact", "Email")
    CB_T.Eq ReadError(s, g), "Row 1 has no Organization or Name heading."

    CB_T.Start "TitleAbove"
    Set g = New CBGrid
    g.Init 7
    g.AddRow Array("Doe v. Sample")
    g.AddRow Array("Amici, as of June 1", "Name")
    Set r = New Collection
    CopyRows Sample("Organization"), g
    CB_T.Eq CB_Import.HeadingRow(s, g), 3
    Set x = CB_Import.ColumnsGrid(g, CB_Import.GuessFields(s, g), 3)
    CB_T.EqNote x.Text(2, 2) & "|" & x.Text(2, 4), "Organization|Organization", "the Columns sheet reads the same row"
    CB_T.Eq CB_Import.ReadRowsAs(s, g, CB_Import.FieldsChosen(s, g, x)).Count, CB_Import.ReadRows(s, g).Count
    Set r = CB_Import.ReadRows(s, g)
    CB_T.Eq r.Count, 5
    CB_T.Eq r.Item(2).GetText("SheetRow") & r.Item(2).GetText("Name") & r.Item(2).GetText("Category"), "5Example Rights LeagueAdvocacy Organizations"
    CB_T.EqNote CB_Import.HeadingRow(s, CB_TestSheets.Sample("Name")), 1, "nothing above"

    CB_T.Start "NoCategories"
    Set g = New CBGrid
    g.Init 4
    g.AddRow Array("Organization", "Name", "E-Mail", "Role")
    g.AddRow Array("Example League", "Ann Poe; Bo Roe", "ann@example.org" & vbLf & "bo@example.org", "Counsel; Director")
    g.AddRow Array("")
    g.AddRow Array("Other League", "Cy Dunn <cy@example.net>", "", "")
    g.AddRow Array("Third League", "Di Fox", "di@example.net; office@example.net", "")
    g.AddRow Array("Fourth League", "Ed Gale", "see website", "")
    Set r = CB_Import.ReadRows(s, g)
    CB_T.Eq Outline(r), "2 amicus Example League [] Ann Poe ann@example.org" & vbLf & "2 person  [] Bo Roe bo@example.org" & vbLf & _
        "4 amicus Other League [] Cy Dunn cy@example.net" & vbLf & "5 amicus Third League [] Di Fox di@example.net" & vbLf & _
        "6 amicus Fourth League [] Ed Gale " & vbLf
    CB_T.Eq r.Item(2).GetText("Role"), "Director"
    CB_T.Eq r.Item(4).GetText("ExtraEmails"), "office@example.net"
    CB_T.Eq r.Item(5).GetText("Notes"), "Email as written: see website"
End Sub
