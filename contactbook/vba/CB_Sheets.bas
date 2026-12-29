Attribute VB_Name = "CB_Sheets"
' The sheets the book writes for a case: a record of what each one held, cell by cell, so that a
' copy that comes back can be compared with what went out.
Option Explicit

Public Const COLUMNS As String = "Organization|Contact|Role|Email|Phone|Website|Status|Filing|Notes"
Public Const NO_GROUP As String = "Uncategorized"
Private Const USE_HEADING As String = "Use"

' Remembers a file that was written. kind is "attorney" or "email". Each of rows has AmicusID,
' PersonIDs, Category and Cells (heading -> text). Returns the sheet's ID.
Public Function Record(ByVal store As Object, ByVal caseId As Long, ByVal kind As String, ByVal path As String, ByVal rows As Collection) As Long
    Dim i As Long, r As TMMap, row As TMMap, failure As String, id As Long
    store.BeginChange
    On Error GoTo Failed
    id = store.Insert("Sheets", CB_Schema.RowOf("CaseID", caseId, "Kind", kind, "FilePath", path, "WrittenOn", CB_Schema.Today()))
    For i = 1 To rows.Count
        Set r = rows.Item(i)
        Set row = CB_Schema.RowOf("SheetID", id, "RowOrder", i, "AmicusID", r.Item("AmicusID"), "PersonIDs", r.GetText("PersonIDs"))
        row.Add "Category", r.GetText("Category")
        row.Add "Cells", Packed(r.Item("Cells"))
        store.Insert "SheetRows", row
    Next i
    store.CommitChange
    Record = id
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Err.Raise CB_Schema.CB_ERROR, "CB_Sheets", failure
End Function

' The rows of a sheet the book made, with its own Amicus ID and Person ID columns, for Record. A row
' without an amicus is a sub-header.
Public Function RowsToRecord(ByVal g As CBGrid) As Collection
    Dim out As Collection, r As Long, c As Long, row As TMMap, cells As TMMap, person As Long, category As String
    Set out = New Collection
    For r = 2 To g.RowCount()
        If CB_Schema.ReadId("Amici", g.Under(r, "Amicus ID")) > 0 Then
            Set cells = New TMMap
            For c = 1 To g.ColCount()
                If Len(g.Text(1, c)) > 0 Then cells.Add g.Text(1, c), g.Text(r, c)
            Next c
            person = CB_Schema.ReadId("People", g.Under(r, "Person ID"))
            Set row = CB_Schema.RowOf("AmicusID", CB_Schema.ReadId("Amici", g.Under(r, "Amicus ID")), "PersonIDs", IIf(person > 0, CStr(person), ""), "Category", category)
            row.Add "Cells", cells
            out.Add row
        Else
            category = g.Under(r, "Organization")
        End If
    Next r
    Set RowsToRecord = out
End Function

' The hidden heading that says which record a file belongs to.
Public Function SheetMark(ByVal sheetId As Long) As String
    SheetMark = "Sheet S" & sheetId
End Function

' Takes the record of a file that couldn't be written away again.
Public Sub Forget(ByVal store As Object, ByVal sheetId As Long)
    Dim all As Collection, i As Long
    Set all = store.RowsWith("SheetRows", "SheetID", sheetId)
    For i = 1 To all.Count
        store.Remove "SheetRows", all.Item(i).Item("RowID")
    Next i
    store.Remove "Sheets", sheetId
End Sub

' The newest sheet of that kind written for the case, or Nothing.
Public Function Latest(ByVal store As Object, ByVal caseId As Long, ByVal kind As String) As TMMap
    Dim all As Collection, i As Long
    Set Latest = Nothing
    Set all = store.RowsWith("Sheets", "CaseID", caseId)
    For i = 1 To all.Count
        If all.Item(i).GetText("Kind") = kind Then Set Latest = all.Item(i)
    Next i
End Function

' What a sheet held: AmicusID, PersonIDs, Category and Cells for each row, in order. Amici and
' people that were merged since answer to what they were merged into.
Public Function RowsOf(ByVal store As Object, ByVal sheetId As Long) As Collection
    Dim out As Collection, all As Collection, i As Long, r As TMMap, row As TMMap, ids As Collection, j As Long, people As String
    Set out = New Collection
    Set all = store.RowsWith("SheetRows", "SheetID", sheetId)
    For i = 1 To all.Count
        Set r = all.Item(i)
        people = ""
        Set ids = CB_Import.Parts(r.GetText("PersonIDs"))
        For j = 1 To ids.Count
            people = CB_Apply.WithId(people, StillPerson(store, CLng(ids.Item(j))))
        Next j
        Set row = CB_Schema.RowOf("AmicusID", CB_Merge.Survivor(store, r.Item("AmicusID")), "PersonIDs", people, "Category", r.GetText("Category"))
        row.Add "Cells", Unpacked(r.GetText("Cells"))
        out.Add row
    Next i
    Set RowsOf = out
End Function

Public Function StillPerson(ByVal store As Object, ByVal id As Long) As Long
    Dim p As TMMap, hops As Long
    StillPerson = id
    For hops = 1 To 50
        Set p = store.Find("People", StillPerson)
        If p Is Nothing Then Exit Function
        If p.Item("MergedInto") = 0 Then Exit Function
        StillPerson = p.Item("MergedInto")
    Next hops
End Function

' One line per filled cell: heading, tab, text, with \ before a backslash, tab or line break.
Private Function Packed(ByVal cells As TMMap) As String
    Dim i As Long, s As TMSb
    Set s = New TMSb
    For i = 1 To cells.Count
        If Len(cells.GetText(cells.KeyAt(i))) > 0 Then
            If Len(s.Text()) > 0 Then s.Add vbLf
            s.Add Escaped(cells.KeyAt(i)) & vbTab & Escaped(cells.GetText(cells.KeyAt(i)))
        End If
    Next i
    Packed = s.Text()
End Function

Private Function Escaped(ByVal s As String) As String
    Escaped = Replace(Replace(Replace(Replace(s, "\", "\\"), vbTab, "\t"), vbLf, "\n"), vbCr, "\r")
End Function

Private Function Plain(ByVal s As String) As String
    Dim p As Long, out As TMSb, from As Long
    Set out = New TMSb
    from = 1
    p = InStr(s, "\")
    Do While p > 0
        out.Add Mid$(s, from, p - from)
        Select Case Mid$(s, p + 1, 1)
        Case "t"
            out.Add vbTab
        Case "n"
            out.Add vbLf
        Case "r"
            out.Add vbCr
        Case Else
            out.Add "\"
        End Select
        from = p + 2
        p = InStr(from, s, "\")
    Loop
    out.Add Mid$(s, from)
    Plain = out.Text()
End Function

Private Function Unpacked(ByVal text As String) As TMMap
    Dim out As TMMap, lines As Variant, i As Long, p As Long
    Set out = New TMMap
    lines = Split(text, vbLf)
    For i = 0 To UBound(lines)
        p = InStr(lines(i), vbTab)
        If p > 0 Then out.Add Plain(Left$(lines(i), p - 1)), Plain(Mid$(lines(i), p + 1))
    Next i
    Set Unpacked = out
End Function

' ---------------------------------------------------------------- the attorney sheet

' The cases the amicus filed or signed on in, in the wording of a Filing cell: newest first, those
' without a year last. Never the case the sheet is for.
Public Function FilingText(ByVal store As Object, ByVal amicusId As Long, ByVal caseId As Long) As String
    Dim all As Collection, i As Long, l As TMMap, c As TMMap, names As Collection, years As Collection, seen As TMMap, at As Long, yearText As String
    Set names = New Collection
    Set years = New Collection
    Set seen = New TMMap
    Set all = store.RowsWith("Listings", "AmicusID", amicusId)
    For i = 1 To all.Count
        Set l = all.Item(i)
        If l.Item("CaseID") <> caseId And Not seen.Exists(l.GetText("CaseID")) And (l.GetText("Role") = "Filed amicus brief" Or l.GetText("Outcome") = "Signed") Then
            seen.Add l.GetText("CaseID"), True
            Set c = store.Find("Cases", l.Item("CaseID"))
            yearText = Left$(c.GetText("Decided"), 4)
            at = 1
            Do While at <= years.Count
                If years.Item(at) < yearText Then Exit Do
                at = at + 1
            Loop
            If at > years.Count Then
                years.Add yearText
                names.Add CB_Cases.ShowCase(c)
            Else
                years.Add yearText, , at
                names.Add CB_Cases.ShowCase(c), , at
            End If
        End If
    Next i
    For i = 1 To names.Count
        FilingText = FilingText & IIf(i = 1, "Filed in ", "; ") & names.Item(i)
    Next i
End Function

' The label the Category map already turns into just this tag, so the sheet reads back the same.
Private Function LabelFor(ByVal store As Object, ByVal tag As TMMap) As String
    Dim found As Collection
    Set found = store.RowsWith("CategoryMap", "TagIDs", tag.GetText("TagID"))
    LabelFor = tag.GetText("TagName")
    If found.Count > 0 Then LabelFor = found.Item(1).GetText("Label")
End Function

' Label (plain words) -> place of its first tag within the group, and 0 for labels to ignore.
Private Function LabelPlaces(ByVal store As Object, ByVal tags As Collection) As TMMap
    Dim out As TMMap, all As Collection, i As Long, t As Long, ids As String
    Set out = New TMMap
    For t = 1 To tags.Count
        out.Add CB_Text.PlainWords(tags.Item(t).GetText("TagName")), t
    Next t
    Set all = store.Rows("CategoryMap")
    For i = 1 To all.Count
        ids = ";" & all.Item(i).GetText("TagIDs") & ";"
        If CB_Schema.IsYes(all.Item(i).GetText("IgnoreLabel")) Then
            out.Add CB_Text.PlainWords(all.Item(i).GetText("Label")), 0
        Else
            For t = tags.Count To 1 Step -1
                If InStr(ids, ";" & tags.Item(t).GetText("TagID") & ";") > 0 Then out.Add CB_Text.PlainWords(all.Item(i).GetText("Label")), t
            Next t
        End If
    Next i
    Set LabelPlaces = out
End Function

' The entries under their sub-headers, each a map of Title, Place and Entries, in order: the tag
' group's own, then others as they first appear, then Uncategorized.
Private Function InGroups(ByVal store As Object, ByVal entries As Collection) As Collection
    Dim out As Collection, tags As Collection, places As TMMap, links As TMMap, found As TMMap, i As Long, j As Long, t As Long, title As String, place As Long, e As TMMap, g As TMMap, key As String, mine As Collection, at As Long, members As Collection
    Set tags = store.RowsWith("Tags", "TagGroup", CB_Schema.Setting(store, "attorney_group"))
    Set places = LabelPlaces(store, tags)
    Set links = CB_Lists.Grouped(store, "AmicusTags", "AmicusID")
    Set out = New Collection
    Set found = New TMMap
    For i = 1 To entries.Count
        Set e = entries.Item(i)
        title = e.GetText("Category")
        key = CB_Text.PlainWords(title)
        place = tags.Count + 1
        If places.Exists(key) Then place = places.Item(key)
        If Len(key) = 0 Or place = 0 Then
            title = NO_GROUP
            place = tags.Count + 2
            If links.Exists(e.Item("Amicus").GetText("AmicusID")) Then
                Set mine = links.Item(e.Item("Amicus").GetText("AmicusID"))
                For t = tags.Count To 1 Step -1
                    For j = 1 To mine.Count
                        If mine.Item(j).GetText("TagID") = tags.Item(t).GetText("TagID") Then
                            title = LabelFor(store, tags.Item(t))
                            place = t
                        End If
                    Next j
                Next t
            End If
            key = CB_Text.PlainWords(title)
        End If
        If Not found.Exists(key) Then
            Set g = CB_Schema.RowOf("Title", title, "Place", place)
            Set members = New Collection
            g.Add "Entries", members
            found.Add key, g
            at = 1
            Do While at <= out.Count
                If out.Item(at).Item("Place") > place Then Exit Do
                at = at + 1
            Loop
            If at > out.Count Then
                out.Add g
            Else
                out.Add g, , at
            End If
        End If
        Set members = found.Item(key).Item("Entries")
        members.Add e
    Next i
    Set InGroups = out
End Function

' The sub-header each amicus on the case's list stands under now: ID -> title.
Public Function Titles(ByVal store As Object, ByVal caseId As Long) As TMMap
    Dim out As TMMap, groups As Collection, members As Collection, i As Long, j As Long
    Set out = New TMMap
    Set groups = InGroups(store, CB_Lists.SavedList(store, caseId))
    For i = 1 To groups.Count
        Set members = groups.Item(i).Item("Entries")
        For j = 1 To members.Count
            out.Add members.Item(j).Item("Amicus").GetText("AmicusID"), groups.Item(i).GetText("Title")
        Next j
    Next i
    Set Titles = out
End Function

' The headings of the attorney sheet from the settings, then the two IDs the book reads it back by.
Private Function AttorneyHeadings(ByVal store As Object) As Collection
    Dim out As Collection, names As Collection, i As Long, marked As Boolean
    Set out = New Collection
    Set names = CB_Import.Parts(CB_Schema.Setting(store, "attorney_columns"))
    For i = 1 To names.Count
        out.Add names.Item(i)
        If LCase$(names.Item(i)) = "contact" And ShowsAll(store) Then
            out.Add USE_HEADING
            marked = True
        End If
    Next i
    If ShowsAll(store) And Not marked Then out.Add USE_HEADING
    out.Add "Amicus ID"
    out.Add "Person ID"
    Set AttorneyHeadings = out
End Function

Private Function ShowsAll(ByVal store As Object) As Boolean
    ShowsAll = (LCase$(CB_Schema.Setting(store, "attorney_contacts")) = "all")
End Function

' The list for attorneys: headings, then sub-headers with their amici beneath, a row per contact.
Public Function AttorneyGrid(ByVal store As Object, ByVal entries As Collection, ByVal caseId As Long) As CBGrid
    Dim g As CBGrid, heads As Collection, cells() As String, i As Long, j As Long, groups As Collection, members As Collection
    Set heads = AttorneyHeadings(store)
    Set g = New CBGrid
    g.Init heads.Count
    ReDim cells(0 To heads.Count - 1)
    For i = 1 To heads.Count
        cells(i - 1) = heads.Item(i)
    Next i
    g.AddRow cells
    Set groups = InGroups(store, entries)
    For i = 1 To groups.Count
        g.AddRow Array("")
        g.SetCell g.RowCount(), g.ColumnOf("Organization"), groups.Item(i).GetText("Title")
        g.SetFormat g.RowCount(), "bold"
        Set members = groups.Item(i).Item("Entries")
        For j = 1 To members.Count
            AddAmicus store, g, heads, members.Item(j), caseId
        Next j
    Next i
    Set AttorneyGrid = g
End Function

Private Sub AddAmicus(ByVal store As Object, ByVal g As CBGrid, ByVal heads As Collection, ByVal e As TMMap, ByVal caseId As Long)
    Dim values As TMMap, a As TMMap, people As Collection, picked As Collection, i As Long, all As Collection, picks As TMMap, p As TMMap
    Set a = e.Item("Amicus")
    Set picked = e.Item("People")
    Set people = New Collection
    Set picks = New TMMap
    For i = 1 To picked.Count
        people.Add picked.Item(i)
        picks.Add picked.Item(i).GetText("PersonID"), True
    Next i
    If ShowsAll(store) Then
        Set all = store.RowsWith("People", "AmicusID", a.Item("AmicusID"))
        For i = 1 To all.Count
            If all.Item(i).GetText("Status") = "Current" And Not picks.Exists(all.Item(i).GetText("PersonID")) Then people.Add all.Item(i)
        Next i
    End If
    Set values = CB_Schema.RowOf("organization", a.GetText("AmicusName"), "website", a.GetText("Website"), "amicus id", CB_Schema.ShowId("Amici", a.Item("AmicusID")))
    values.Add "filing", FilingText(store, a.Item("AmicusID"), caseId)
    If e.GetText("Outcome") <> "Listed" And e.GetText("Outcome") <> "Drafted" Then values.Add "status", e.GetText("Outcome")
    If LCase$(CB_Schema.Setting(store, "attorney_notes")) = "book" Then values.Add "notes", a.GetText("Notes")
    If people.Count = 0 Then AddLine g, heads, values
    For i = 1 To people.Count
        Set p = people.Item(i)
        values.Add "contact", CB_Text.FullName(p)
        values.Add "role", p.GetText("Title")
        values.Add "email", p.GetText("Email")
        values.Add "phone", p.GetText("Phone")
        values.Add "person id", CB_Schema.ShowId("People", p.Item("PersonID"))
        values.Add "use", IIf(picks.Exists(p.GetText("PersonID")), "x", "")
        AddLine g, heads, values
        values.Add "filing", ""
        values.Add "notes", ""
    Next i
End Sub

Private Sub AddLine(ByVal g As CBGrid, ByVal heads As Collection, ByVal values As TMMap)
    Dim cells() As String, i As Long
    ReDim cells(0 To heads.Count - 1)
    For i = 1 To heads.Count
        cells(i - 1) = values.GetText(LCase$(heads.Item(i)))
    Next i
    g.AddRow cells
End Sub

' ---------------------------------------------------------------- email sheets read as contacts

' An email sheet as Organization, Contact, Role, Email, Amicus ID and Person ID, with a row for
' each address in To and CC. sheetRows gets the row of the email sheet each came from. A CC address
' the organization's people have gets that person's name.
Public Function ContactGrid(ByVal store As Object, ByVal g As CBGrid, ByRef sheetRows As Collection) As CBGrid
    Dim out As CBGrid, r As Long, i As Long, org As Long, mails As Collection, extra As Collection, name As String, amicusId As Long, who As TMMap, m As CBMatcher, person As String, role As String, hasName As Boolean, hasRole As Boolean
    org = ColumnNamed(g, "organization|organisation|amicus|company|firm")
    If org = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Sheets", "The Recipients tab has no Organization column, so the book can't tell who the emails are for."
    Set m = New CBMatcher
    m.Load store
    Set sheetRows = New Collection
    Set out = New CBGrid
    out.Init 6
    hasName = ColumnNamed(g, "firstname|first|lastname|last|surname|name|contact|fullname") > 0
    hasRole = ColumnNamed(g, "title|role|position") > 0
    out.AddRow Array("Organization", IIf(hasName, "Contact", ""), IIf(hasRole, "Role", ""), "Email", "Amicus ID", "Person ID")
    For r = 2 To g.RowCount()
        Set mails = CB_Text.EmailsIn(Cell(g, r, "to|email|emailaddress"))
        Set extra = CB_Text.EmailsIn(Cell(g, r, "cc"))
        For i = 1 To extra.Count
            mails.Add extra.Item(i)
        Next i
        name = Trim$(g.Text(r, org))
        If Len(name) > 0 Or mails.Count > 0 Then
            person = Trim$(Cell(g, r, "firstname|first") & " " & Cell(g, r, "lastname|last|surname"))
            If Len(person) = 0 Then person = Cell(g, r, "name|contact|fullname")
            person = Trim$(Cell(g, r, "prefix") & " " & person)
            role = Cell(g, r, "title|role|position")
            If Len(name) = 0 Then name = person        ' a professor, say, with no organization filled in
            amicusId = AmicusOf(m, Cell(g, r, "amicusid"), name)
            If mails.Count = 0 Then mails.Add ""
            For i = 1 To mails.Count
                If i = 1 Then
                    out.AddRow Array(name, person, role, mails.Item(1), Cell(g, r, "amicusid"), Cell(g, r, "personid"))
                Else
                    Set who = PersonAt(store, amicusId, mails.Item(i))
                    If who Is Nothing Then
                        out.AddRow Array(name, "", "", mails.Item(i), Cell(g, r, "amicusid"), "")
                    Else
                        out.AddRow Array(name, IIf(hasName, CB_Text.FullName(who), ""), IIf(hasRole, who.GetText("Title"), ""), mails.Item(i), Cell(g, r, "amicusid"), CB_Schema.ShowId("People", who.Item("PersonID")))
                    End If
                End If
                sheetRows.Add r
            Next i
        End If
    Next r
    Set ContactGrid = out
End Function

' The first column with one of these headings, written without spaces and in small letters.
Private Function ColumnNamed(ByVal g As CBGrid, ByVal names As String) As Long
    Dim list As Variant, i As Long, c As Long
    list = Split(names, "|")
    For i = 0 To UBound(list)
        For c = 1 To g.ColCount()
            If ColumnNamed = 0 And TM_Util.NormaliseName(g.Text(1, c)) = list(i) Then ColumnNamed = c
        Next c
    Next i
End Function

Private Function Cell(ByVal g As CBGrid, ByVal r As Long, ByVal names As String) As String
    Cell = Trim$(g.Text(r, ColumnNamed(g, names)))
End Function

Private Function AmicusOf(ByVal m As CBMatcher, ByVal idText As String, ByVal name As String) As Long
    Dim id As Long, found As Collection
    id = CB_Schema.ReadId("Amici", idText)
    If id > 0 Then
        If m.Knows(id) Then AmicusOf = m.Resolve(id)
        Exit Function
    End If
    Set found = m.WithName(name)
    If found.Count = 1 Then AmicusOf = found.Item(1)
End Function

' The amicus's person with this address, now or before.
Private Function PersonAt(ByVal store As Object, ByVal amicusId As Long, ByVal email As String) As TMMap
    Dim people As Collection, i As Long
    Set PersonAt = Nothing
    If amicusId = 0 Then Exit Function
    Set people = store.RowsWith("People", "AmicusID", amicusId)
    For i = 1 To people.Count
        If people.Item(i).GetText("Status") <> "Merged" Then
            If LCase$(people.Item(i).GetText("Email")) = LCase$(email) Then
                Set PersonAt = people.Item(i)
                Exit Function
            End If
            If InStr("; " & LCase$(people.Item(i).GetText("PreviousEmails")) & ";", "; " & LCase$(email) & ";") > 0 And PersonAt Is Nothing Then Set PersonAt = people.Item(i)
        End If
    Next i
End Function
