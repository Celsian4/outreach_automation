Attribute VB_Name = "CB_Import"
' Reads a past-amicus sheet: which column is which, and what each row is. Changes nothing.
' Rows come back as TMMaps: SheetRow, Kind (category, amicus, person, ask), Category, Name,
' Contact, Role, Email, Phone, Website, Status, Filing, Notes, AmicusID, PersonID, ExtraEmails.
' For a category row, Name is its label and Category the one it replaces.
Option Explicit

Private Const ROW_FIELDS As String = "Name Contact Role Email Phone Website Status Filing Notes AmicusID PersonID"

' What a column can be put to on the Columns sheet, and what each means.
Private Const CHOICES As String = "Organization=The amicus: an organization or an individual|Contact=The person to write to|Role=The contact's title|" & _
    "Email=Email address|Phone=Phone number|Website=Web address|Status=How this case went|Filing=Past cases they filed in|" & _
    "Notes=Kept as a note, with its heading|Amicus ID=The book's own ID, A10001|Person ID=The book's own ID, P10001|Ignore=Not read at all"

Public Function ReadRows(ByVal store As Object, ByVal grid As CBGrid) As Collection
    Dim none As TMMap
    Set none = New TMMap
    Set ReadRows = ReadRowsKnowing(store, grid, none)
End Function

' The same with each column's field given, as GuessFields and FieldsChosen return them.
Public Function ReadRowsAs(ByVal store As Object, ByVal grid As CBGrid, ByVal fields As Variant) As Collection
    Dim none As TMMap
    Set none = New TMMap
    Set ReadRowsAs = ReadWith(store, grid, fields, none)
End Function

' told says what some names standing alone on a row are: plain words -> "category" or "amicus".
Public Function ReadRowsKnowing(ByVal store As Object, ByVal grid As CBGrid, ByVal told As TMMap) As Collection
    Set ReadRowsKnowing = ReadWith(store, grid, FieldsOfColumns(store, grid), told)
End Function

Private Function ReadWith(ByVal store As Object, ByVal grid As CBGrid, ByVal fields As Variant, ByVal told As TMMap) As Collection
    Dim out As Collection, r As Long, row As TMMap, category As String, known As TMMap, usual As TMMap
    Dim label As String, seenData As Boolean, byFormat As Boolean, top As Long, alone As Boolean, asTold As String
    top = HeadingRow(store, grid)
    Set known = KnownCategories(store)
    Set usual = PopulatedFormats(grid, top)
    byFormat = CB_Schema.IsYes(CB_Schema.Setting(store, "category_by_format"))
    Set out = New Collection
    For r = top + 1 To grid.RowCount()
        If FilledCells(grid, r) > 0 Then
            Set row = ReadRow(grid, r, fields, top)
            row.Add "Category", category
            label = row.GetText("Name")
            alone = IsNameOnly(grid, r, fields)
            asTold = ""
            If alone Then asTold = told.GetText(CB_Text.PlainWords(label))
            If alone And asTold <> "amicus" Then
                If asTold = "category" Then
                    row.Add "Kind", "category"
                ElseIf known.Exists(CB_Text.PlainWords(label)) Then
                    row.Add "Kind", "category"
                ElseIf Not seenData Then
                    row.Add "Kind", "category"            ' the first row under the headings names a category
                ElseIf byFormat And usual.Count > 0 And Not usual.Exists(grid.FormatKey(r)) Then
                    row.Add "Kind", "category"
                Else
                    row.Add "Kind", "ask"
                End If
                If row.GetText("Kind") = "category" Then category = label
                out.Add row
            Else
                If Len(row.GetText("Name")) = 0 And Len(row.GetText("AmicusID")) = 0 Then
                    row.Add "Kind", "person"
                Else
                    row.Add "Kind", "amicus"
                End If
                AddWithContacts out, row
            End If
            seenData = True
        End If
    Next r
    Set ReadWith = out
End Function

' The fields the sheet has a column for.
Public Function FieldsPresent(ByVal store As Object, ByVal grid As CBGrid) As TMMap
    Dim fields As Variant, c As Long, out As TMMap
    Set out = New TMMap
    fields = FieldsOfColumns(store, grid)
    For c = 1 To grid.ColCount()
        If Len(fields(c)) > 0 And fields(c) <> "?" Then out.Add fields(c), True
    Next c
    Set FieldsPresent = out
End Function

Private Function Headings(ByVal store As Object) As TMMap
    Dim all As Collection, i As Long, out As TMMap
    Set out = New TMMap
    Set all = store.Rows("HeadingMap")
    For i = 1 To all.Count
        out.Add CB_Text.PlainWords(all.Item(i).GetText("Heading")), all.Item(i).GetText("FieldName")
    Next i
    Set Headings = out
End Function

' The row the headings are on: titles may stand above them. The first of the first ten rows with a
' name heading and two others the book knows, else row 1.
Public Function HeadingRow(ByVal store As Object, ByVal grid As CBGrid) As Long
    HeadingRow = FindHeadings(store, grid)
    If HeadingRow = 0 Then HeadingRow = 1
End Function

Public Function HasHeadings(ByVal store As Object, ByVal grid As CBGrid) As Boolean
    HasHeadings = (FindHeadings(store, grid) > 0)
End Function

Private Function FindHeadings(ByVal store As Object, ByVal grid As CBGrid) As Long
    Dim map As TMMap, r As Long, c As Long, others As Long, named As Boolean, field As String
    Set map = Headings(store)
    For r = 1 To 10
        others = 0
        named = False
        For c = 1 To grid.ColCount()
            field = map.GetText(CB_Text.PlainWords(grid.Text(r, c)))
            If field = "Name" Then
                named = True
            ElseIf Len(field) > 0 Then
                others = others + 1
            End If
        Next c
        If named And others >= 2 Then
            FindHeadings = r
            Exit Function
        End If
    Next r
End Function

Private Function FieldsOfColumns(ByVal store As Object, ByVal grid As CBGrid) As Variant
    Dim fields As Variant
    fields = GuessFields(store, grid)
    If Not HasName(fields) Then Err.Raise CB_Schema.CB_ERROR, "CB_Import", "Row " & HeadingRow(store, grid) & " has no Organization or Name heading."
    FieldsOfColumns = fields
End Function

Public Function HasName(ByVal fields As Variant) As Boolean
    Dim c As Long
    For c = 1 To UBound(fields)
        If fields(c) = "Name" Then HasName = True
    Next c
End Function

' The field each column fills by the HeadingMap: "" = ignore the column, "?" = unknown heading (kept in Notes).
Public Function GuessFields(ByVal store As Object, ByVal grid As CBGrid) As Variant
    Dim out() As String, c As Long, map As TMMap, key As String, top As Long
    Dim nameColumns As Long, plainName As Long, hasContact As Boolean
    ReDim out(1 To grid.ColCount())
    top = HeadingRow(store, grid)
    Set map = Headings(store)
    For c = 1 To grid.ColCount()
        key = CB_Text.PlainWords(grid.Text(top, c))
        out(c) = "?"
        If map.Exists(key) Then out(c) = map.GetText(key)
        If out(c) = "Ignore" Then out(c) = ""
        If out(c) = "Contact" Then hasContact = True
        If out(c) = "Name" Then
            nameColumns = nameColumns + 1
            If key = "name" Then plainName = c
        End If
    Next c
    ' "Organization" and "Name" side by side: Name is then the person.
    If nameColumns > 1 And plainName > 0 And Not hasContact Then out(plainName) = "Contact"
    GuessFields = out
End Function

' ---------------------------------------------------------------- the Columns sheet

Private Function ColumnLetter(ByVal c As Long) As String
    Dim s As String
    Do While c > 0
        s = Chr$(65 + (c - 1) Mod 26) & s
        c = (c - 1) \ 26
    Loop
    ColumnLetter = s
End Function

Private Function HeadingOf(ByVal grid As CBGrid, ByVal c As Long, ByVal top As Long) As String
    HeadingOf = OneLine(grid.Text(top, c))
    If Len(HeadingOf) = 0 Then HeadingOf = "(blank)"
End Function

' A few of the column's cells, to tell what it holds.
Private Function Examples(ByVal grid As CBGrid, ByVal c As Long, ByVal top As Long) As String
    Dim r As Long, n As Long, v As String, out As String
    For r = top + 1 To grid.RowCount()
        v = OneLine(grid.Text(r, c))
        If Len(v) > 40 Then v = Left$(v, 40) & "..."
        If Len(v) > 0 And n < 3 And InStr(" | " & out & " | ", " | " & v & " | ") = 0 Then
            If n > 0 Then out = out & " | "
            out = out & v
            n = n + 1
        End If
    Next r
    Examples = out
End Function

' What a field is called on the Columns sheet.
Private Function ChoiceOf(ByVal field As String) As String
    Select Case field
    Case "Name"
        ChoiceOf = "Organization"
    Case "?"
        ChoiceOf = "Notes"
    Case ""
        ChoiceOf = "Ignore"
    Case "AmicusID"
        ChoiceOf = "Amicus ID"
    Case "PersonID"
        ChoiceOf = "Person ID"
    Case Else
        ChoiceOf = field
    End Select
End Function

' The sheet on which the person says where each column of the past sheet goes. The choices are
' listed beside it. top is the row its headings are on.
Public Function ColumnsGrid(ByVal grid As CBGrid, ByVal fields As Variant, ByVal top As Long) As CBGrid
    Dim g As CBGrid, c As Long, list As Variant, i As Long, p As Long
    Set g = New CBGrid
    g.Init 7
    g.AddRow Array("Column", "Heading", "Examples", "Goes to", "", "You can type", "Meaning")
    For c = 1 To grid.ColCount()
        If HeadingOf(grid, c, top) <> "(blank)" Or Len(Examples(grid, c, top)) > 0 Then
            g.AddRow Array(ColumnLetter(c), HeadingOf(grid, c, top), Examples(grid, c, top), ChoiceOf(fields(c)))
        End If
    Next c
    list = Split(CHOICES, "|")
    For i = 0 To UBound(list)
        If g.RowCount() < i + 2 Then g.AddRow Array("")
        p = InStr(list(i), "=")
        g.SetCell i + 2, 6, Left$(list(i), p - 1)
        g.SetCell i + 2, 7, Mid$(list(i), p + 1)
    Next i
    Set ColumnsGrid = g
End Function

Private Sub Refuse(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Import", text
End Sub

' The fields as the person left them on the Columns sheet, for ReadRowsAs. The HeadingMap isn't
' touched.
Public Function FieldsChosen(ByVal store As Object, ByVal grid As CBGrid, ByVal columns As CBGrid) As Variant
    Dim out() As String, usual As Variant, c As Long, r As Long, i As Long, at As Long, said As String, list As Variant, one As String, names As Long, all As String, given As Boolean, top As Long
    top = HeadingRow(store, grid)
    usual = GuessFields(store, grid)
    list = Split(CHOICES, "|")
    For i = 0 To UBound(list)
        If i > 0 Then all = all & ", "
        all = all & Left$(list(i), InStr(list(i), "=") - 1)
    Next i
    ReDim out(1 To grid.ColCount())
    For c = 1 To grid.ColCount()
        at = 0
        For r = 2 To columns.RowCount()
            If UCase$(Trim$(columns.Under(r, "Column"))) = ColumnLetter(c) Then at = r
        Next r
        given = HeadingOf(grid, c, top) <> "(blank)" Or Len(Examples(grid, c, top)) > 0
        If given And at = 0 Then Refuse "The Columns sheet has no row for column " & ColumnLetter(c) & " (" & HeadingOf(grid, c, top) & "). Press Import a sheet again."
        If given Then
            If OneLine(columns.Under(at, "Heading")) <> HeadingOf(grid, c, top) Then Refuse "Column " & ColumnLetter(c) & " of the past sheet is headed " & HeadingOf(grid, c, top) & " now, not " & columns.Under(at, "Heading") & ". Press Import a sheet again."
            said = CB_Text.PlainWords(columns.Under(at, "Goes to"))
            If Len(said) = 0 Then said = "ignore"
            one = ""
            For i = 0 To UBound(list)
                If CB_Text.PlainWords(Left$(list(i), InStr(list(i), "=") - 1)) = said Then one = Left$(list(i), InStr(list(i), "=") - 1)
            Next i
            Select Case one
            Case ""
                Refuse "Column " & ColumnLetter(c) & " goes to """ & columns.Under(at, "Goes to") & """, but it must be one of: " & all & "."
            Case "Organization"
                out(c) = "Name"
                names = names + 1
            Case "Notes"
                out(c) = "?"                              ' keeps the heading with the text
                If usual(c) = "Notes" Then out(c) = "Notes"
            Case "Ignore"
                out(c) = ""
            Case Else
                out(c) = Replace(one, " ", "")
            End Select
        End If
    Next c
    If names <> 1 Then Refuse "Type Organization beside exactly one column on the Columns sheet: the one that names the amicus, whether a group or an individual."
    FieldsChosen = out
End Function

' The headings the book doesn't know, for a message: "Address, Docket".
Public Function UnknownHeadings(ByVal grid As CBGrid, ByVal fields As Variant, ByVal top As Long) As String
    Dim c As Long, out As String
    For c = 1 To grid.ColCount()
        If fields(c) = "?" And Len(Examples(grid, c, top)) > 0 Then
            If Len(out) > 0 Then out = out & ", "
            out = out & HeadingOf(grid, c, top)
        End If
    Next c
    UnknownHeadings = out
End Function

Private Function FilledCells(ByVal grid As CBGrid, ByVal r As Long) As Long
    Dim c As Long, n As Long
    For c = 1 To grid.ColCount()
        If Len(Trim$(grid.Text(r, c))) > 0 Then n = n + 1
    Next c
    FilledCells = n
End Function

Private Function IsNameOnly(ByVal grid As CBGrid, ByVal r As Long, ByVal fields As Variant) As Boolean
    Dim c As Long
    If FilledCells(grid, r) <> 1 Then Exit Function
    For c = 1 To grid.ColCount()
        If Len(Trim$(grid.Text(r, c))) > 0 Then IsNameOnly = (fields(c) = "Name")
    Next c
End Function

' Category labels the book knows, as plain words.
Private Function KnownCategories(ByVal store As Object) As TMMap
    Dim out As TMMap, all As Collection, i As Long
    Set out = New TMMap
    Set all = store.Rows("CategoryMap")
    For i = 1 To all.Count
        out.Add CB_Text.PlainWords(all.Item(i).GetText("Label")), all.Item(i)
    Next i
    Set KnownCategories = out
End Function

' How the rows with more than one filled cell are formatted.
Private Function PopulatedFormats(ByVal grid As CBGrid, ByVal top As Long) As TMMap
    Dim out As TMMap, r As Long
    Set out = New TMMap
    For r = top + 1 To grid.RowCount()
        If FilledCells(grid, r) > 1 Then out.Add grid.FormatKey(r), True
    Next r
    Set PopulatedFormats = out
End Function

Private Function ReadRow(ByVal grid As CBGrid, ByVal r As Long, ByVal fields As Variant, ByVal top As Long) As TMMap
    Dim row As TMMap, names As Variant, i As Long, c As Long, v As String, sep As String
    Set row = New TMMap
    row.Add "SheetRow", r
    names = Split(ROW_FIELDS, " ")
    For i = 0 To UBound(names)
        row.Add names(i), ""
    Next i
    row.Add "ExtraEmails", ""
    For c = 1 To grid.ColCount()
        v = Trim$(grid.Text(r, c))
        If Len(v) > 0 And fields(c) = "?" Then
            If Len(Trim$(grid.Text(top, c))) > 0 Then v = Trim$(grid.Text(top, c)) & ": " & v
            AppendTo row, "Notes", v
        ElseIf Len(v) > 0 And Len(fields(c)) > 0 Then
            AppendTo row, fields(c), v
        End If
    Next c
    row.Add "Name", OneLine(row.GetText("Name"))
    Set ReadRow = row
End Function

Private Function OneLine(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    OneLine = Trim$(s)
End Function

Public Sub AppendTo(ByVal row As TMMap, ByVal key As String, ByVal text As String)
    If Len(text) = 0 Then Exit Sub
    If Len(row.GetText(key)) > 0 Then
        row.Add key, row.GetText(key) & "; " & text
    Else
        row.Add key, text
    End If
End Sub

' Adds the row, and one more person row for each further contact in the same cell.
Private Sub AddWithContacts(ByVal out As Collection, ByVal row As TMMap)
    Dim people As Collection, emails As Collection, roles As Collection, i As Long, more As TMMap, rest As String
    Set people = Parts(row.GetText("Contact"))
    Set emails = CB_Text.EmailsIn(row.GetText("Email"))
    If emails.Count = 0 Then
        Set emails = CB_Text.EmailsIn(row.GetText("Contact"))      ' "Ann Poe <ann@example.org>"
    End If
    If Len(row.GetText("Email")) > 0 And emails.Count = 0 Then
        AppendTo row, "Notes", "Email as written: " & row.GetText("Email")
    End If
    Set roles = Parts(row.GetText("Role"))
    row.Add "Contact", ""
    If people.Count > 0 Then
        row.Add "Contact", WithoutEmails(people.Item(1))
        SplitTitle row
    End If
    row.Add "Email", ""
    If emails.Count > 0 Then row.Add "Email", emails.Item(1)
    If people.Count > 1 And roles.Count = people.Count Then row.Add "Role", roles.Item(1)
    out.Add row
    If people.Count > 1 Then
        For i = 2 To people.Count
            Set more = BlankPerson(row)
            more.Add "Contact", WithoutEmails(people.Item(i))
            If emails.Count = people.Count Then more.Add "Email", emails.Item(i)
            If roles.Count = people.Count Then more.Add "Role", roles.Item(i)
            SplitTitle more
            out.Add more
        Next i
    End If
    If emails.Count > 1 And emails.Count <> people.Count Then
        For i = 2 To emails.Count
            If Len(rest) > 0 Then rest = rest & "; "
            rest = rest & emails.Item(i)
        Next i
    End If
    Set emails = CB_Text.EmailsIn(row.GetText("Notes"))
    For i = 1 To emails.Count
        If emails.Item(i) <> row.GetText("Email") And InStr("; " & rest & ";", "; " & emails.Item(i) & ";") = 0 Then
            If Len(rest) > 0 Then rest = rest & "; "
            rest = rest & emails.Item(i)
        End If
    Next i
    row.Add "ExtraEmails", rest
End Sub

' "Ann Poe, Legal Director" as the contact: the title moves to Role, and Notes keep the cell.
Private Sub SplitTitle(ByVal row As TMMap)
    Dim contact As String, tail As String
    contact = row.GetText("Contact")
    tail = CB_Text.AfterName(contact)
    If Len(tail) = 0 Then Exit Sub
    AppendTo row, "Notes", "Contact as written: " & contact
    row.Add "Contact", Trim$(Left$(contact, InStr(contact, ",") - 1))
    If Len(row.GetText("Role")) = 0 Then row.Add "Role", tail
End Sub

Private Function BlankPerson(ByVal lead As TMMap) As TMMap
    Dim row As TMMap, names As Variant, i As Long
    Set row = New TMMap
    names = Split(ROW_FIELDS, " ")
    For i = 0 To UBound(names)
        row.Add names(i), ""
    Next i
    row.Add "SheetRow", lead.Item("SheetRow")
    row.Add "Kind", "person"
    row.Add "Category", lead.GetText("Category")
    row.Add "ExtraEmails", ""
    Set BlankPerson = row
End Function

' The pieces of a cell that lists several things, split at ";" and line breaks.
Public Function Parts(ByVal text As String) As Collection
    Dim out As Collection, words As Variant, i As Long
    Set out = New Collection
    words = Split(Replace(Replace(text, vbCr, ";"), vbLf, ";"), ";")
    For i = 0 To UBound(words)
        If Len(Trim$(words(i))) > 0 Then out.Add Trim$(words(i))
    Next i
    Set Parts = out
End Function

Private Function WithoutEmails(ByVal text As String) As String
    Dim words As Variant, i As Long, out As String
    words = Split(OneLine(text), " ")
    For i = 0 To UBound(words)
        If CB_Text.EmailsIn(words(i)).Count = 0 Then out = out & " " & words(i)
    Next i
    WithoutEmails = Trim$(out)
End Function
