Attribute VB_Name = "CB_Generate"
' The email sheet of a case (the TemplateMerge workbook with a row for each email): the columns its
' template asks for, what the book knows for them, and how the last sheet becomes the next one.
Option Explicit

' ---------------------------------------------------------------- the columns

' Each field and [section] the template uses, once, as it is first written there: subject, then body.
Public Function FieldsOf(ByVal info As TMTemplateInfo) As Collection
    Dim out As Collection, seen As TMMap, sections As TMMap, one As TMMap, i As Long, failure As String, marks As Collection
    Set out = New Collection
    Set seen = New TMMap
    AddFields out, seen, TM_Merge.FieldSpellings(info.Subject, False)
    AddFields out, seen, TM_Merge.FieldSpellings(info.Html, True)
    Set sections = TM_Merge.FindSections(info.Html, failure)
    If Not sections Is Nothing Then            ' a broken marker is for the check to report
        For i = 1 To sections.Count
            Set one = New TMMap
            one.Add sections.KeyAt(i), True
            Set marks = TM_Merge.SectionMarkersLeft(info.Html, one)
            If Not seen.Exists(sections.KeyAt(i)) Then
                If marks.Count > 0 Then
                    out.Add "[" & Clean(marks.Item(1)) & "]"
                Else
                    out.Add "[" & sections.KeyAt(i) & "]"
                End If
            End If
        Next i
    End If
    Set FieldsOf = out
End Function

Private Sub AddFields(ByVal out As Collection, ByVal seen As TMMap, ByVal spellings As TMMap)
    Dim i As Long, key As String, name As String
    For i = 1 To spellings.Count
        key = spellings.KeyAt(i)
        If Not seen.Exists(key) Then
            seen.Add key, True
            name = Clean(spellings.GetText(key))
            If TM_Util.NormaliseName(name) <> key Then name = key
            out.Add name
        End If
    Next i
End Sub

' A marker without its brackets and with plain spaces.
Private Function Clean(ByVal marker As String) As String
    Dim s As String
    s = Replace(marker, "&nbsp;", " ")
    s = Replace(Replace(Replace(Replace(s, "{", ""), "}", ""), "[", ""), "]", "")
    Clean = TM_Util.CollapseSpace(s)
End Function

Private Function IsSection(ByVal field As String) As Boolean
    IsSection = (Left$(field, 1) = "[")
End Function

' Heading (as shown) for each column, in order. fields is Nothing without a template.
Private Function Headings(ByVal fields As Collection) As Collection
    Dim out As Collection, seen As TMMap, used As TMMap, i As Long, names As Variant, key As String
    Set out = New Collection
    Set seen = New TMMap
    Set used = New TMMap
    If Not fields Is Nothing Then
        For i = 1 To fields.Count
            If Not IsSection(fields.Item(i)) Then used.Add TM_Util.NormaliseName(fields.Item(i)), True
        Next i
    End If
    names = Array("To", "CC", "Organization", "First name", "Last name", "Title", "Prefix")
    For i = 0 To UBound(names)
        key = TM_Util.NormaliseName(names(i))
        ' The last name is always there, for the file name.
        If i < 3 Or i = 4 Or fields Is Nothing Or used.Exists(key) Then
            seen.Add key, True
            out.Add names(i)
        End If
    Next i
    If Not fields Is Nothing Then
        For i = 1 To fields.Count
            key = TM_Util.NormaliseName(Clean(fields.Item(i)))
            If Not seen.Exists(key) And key <> "amicusid" And key <> "personid" Then
                seen.Add key, True
                out.Add fields.Item(i)
            End If
        Next i
    End If
    out.Add "Amicus ID"
    out.Add "Person ID"
    Set Headings = out
End Function

' ---------------------------------------------------------------- the rows

' One row per email for the entries of a saved list. Headings the book knows nothing about, and
' sections, get an empty column.
Public Function EmailGrid(ByVal store As Object, ByVal entries As Collection, ByVal caseId As Long, ByVal fields As Collection) As CBGrid
    Dim g As CBGrid, i As Long, j As Long, people As Collection, heads As Collection, cells() As String, c As TMMap
    Set c = store.Find("Cases", caseId)
    Set heads = Headings(fields)
    ReDim cells(0 To heads.Count - 1)
    For i = 1 To heads.Count
        cells(i - 1) = Clean(heads.Item(i))
    Next i
    Set g = New CBGrid
    g.Init heads.Count
    g.AddRow cells
    For i = 1 To entries.Count
        Set people = entries.Item(i).Item("People")
        If entries.Item(i).GetText("Mode") = "separate" Then
            For j = 1 To people.Count
                AddEmail g, heads, entries.Item(i).Item("Amicus"), people.Item(j), "", c
            Next j
        ElseIf people.Count > 0 Then
            AddEmail g, heads, entries.Item(i).Item("Amicus"), people.Item(1), CcOf(people), c
        End If
    Next i
    Set EmailGrid = g
End Function

' Everyone after the first, each address once.
Private Function CcOf(ByVal people As Collection) As String
    Dim mails As TMMap, j As Long, key As String
    Set mails = New TMMap
    mails.Add LCase$(people.Item(1).GetText("Email")), True
    For j = 2 To people.Count
        key = LCase$(people.Item(j).GetText("Email"))
        If Not mails.Exists(key) Then
            mails.Add key, True
            If Len(CcOf) > 0 Then CcOf = CcOf & "; "
            CcOf = CcOf & people.Item(j).GetText("Email")
        End If
    Next j
End Function

Private Sub AddEmail(ByVal g As CBGrid, ByVal heads As Collection, ByVal a As TMMap, ByVal p As TMMap, ByVal cc As String, ByVal c As TMMap)
    Dim cells() As String, i As Long
    ReDim cells(0 To heads.Count - 1)
    For i = 1 To heads.Count
        If Not IsSection(heads.Item(i)) Then cells(i - 1) = Known(TM_Util.NormaliseName(heads.Item(i)), a, p, cc, c)
    Next i
    g.AddRow cells
End Sub

' What the book has for a field, "" when it doesn't know it.
Private Function Known(ByVal key As String, ByVal a As TMMap, ByVal p As TMMap, ByVal cc As String, ByVal c As TMMap) As String
    Select Case key
    Case "to", "email"
        Known = p.GetText("Email")
    Case "cc"
        Known = cc
    Case "organization"
        Known = a.GetText("AmicusName")
        If a.GetText("Kind") = "Individual" And Len(p.GetText("Affiliation")) > 0 Then Known = p.GetText("Affiliation")
    Case "firstname"
        Known = p.GetText("FirstName")
    Case "lastname"
        Known = p.GetText("LastName")
    Case "title"
        Known = p.GetText("Title")
    Case "prefix"
        Known = p.GetText("Prefix")
    Case "name", "contact", "fullname"
        Known = CB_Text.FullName(p)
    Case "phone"
        Known = p.GetText("Phone")
    Case "affiliation"
        Known = p.GetText("Affiliation")
    Case "case", "casename"
        Known = c.GetText("ShortName")
    Case "caption"
        Known = c.GetText("Caption")
    Case "court"
        Known = c.GetText("Court")
    Case "docket", "docketnumber"
        Known = c.GetText("Docket")
    Case "briefdue", "duedate"
        Known = LongDate(c.GetText("BriefDue"))
    Case "amicusid"
        Known = CB_Schema.ShowId("Amici", a.Item("AmicusID"))
    Case "personid"
        Known = CB_Schema.ShowId("People", p.Item("PersonID"))
    End Select
End Function

' "June 1, 2026" for 2026-06-01.
Private Function LongDate(ByVal iso As String) As String
    LongDate = iso
    If CB_Schema.IsIsoDate(iso) Then LongDate = Format$(DateSerial(CLng(Left$(iso, 4)), CLng(Mid$(iso, 6, 2)), CLng(Mid$(iso, 9, 2))), "mmmm d, yyyy")
End Function

' Headings of the columns with nothing in them that the template needs filled in.
Public Function ToFill(ByVal g As CBGrid, ByVal fields As Collection) As String
    Dim i As Long, r As Long, col As Long, blank As Boolean
    If fields Is Nothing Then Exit Function
    For i = 1 To fields.Count
        If Not IsSection(fields.Item(i)) Then
            col = ColumnFor(g, fields.Item(i))
            blank = (col > 0)
            For r = 2 To g.RowCount()
                If blank Then blank = (Len(g.Text(r, col)) = 0)
            Next r
            If blank Then ToFill = ToFill & IIf(Len(ToFill) > 0, ", ", "") & g.Text(1, col)
        End If
    Next i
End Function

' ---------------------------------------------------------------- a second round

' The entries that already have a draft or got further.
Public Function AlreadyDone(ByVal entries As Collection) As Collection
    Set AlreadyDone = Split2(entries, True)
End Function

Public Function StillToDo(ByVal entries As Collection) As Collection
    Set StillToDo = Split2(entries, False)
End Function

Private Function Split2(ByVal entries As Collection, ByVal done As Boolean) As Collection
    Dim out As Collection, i As Long
    Set out = New Collection
    For i = 1 To entries.Count
        If (CB_Merge.OutcomeRank(entries.Item(i).GetText("Outcome")) > CB_Merge.OutcomeRank("Listed")) = done Then out.Add entries.Item(i)
    Next i
    Set Split2 = out
End Function

' ---------------------------------------------------------------- the last sheet made into the next

' The column with this heading, however its spaces and capitals are written; 0 when there is none.
Public Function ColumnFor(ByVal g As CBGrid, ByVal heading As String) As Long
    Dim c As Long, key As String
    key = TM_Util.NormaliseName(Clean(heading))
    For c = 1 To g.ColCount()
        If ColumnFor = 0 And TM_Util.NormaliseName(g.Text(1, c)) = key Then ColumnFor = c
    Next c
End Function

Private Function CellIn(ByVal g As CBGrid, ByVal r As Long, ByVal heading As String) As String
    Dim c As Long
    c = ColumnFor(g, heading)
    If c > 0 Then CellIn = Trim$(g.Text(r, c))
End Function

' What the book wrote under a heading, whose spelling may have changed since.
Private Function Wrote(ByVal cells As TMMap, ByVal heading As String) As String
    Dim i As Long
    For i = 1 To cells.Count
        If TM_Util.NormaliseName(cells.KeyAt(i)) = TM_Util.NormaliseName(heading) Then Wrote = cells.GetText(cells.KeyAt(i))
    Next i
End Function

Private Function EditOf(ByVal op As String, ByVal r As Long, ByVal heading As String, ByVal text As String) As TMMap
    Dim e As TMMap
    Set e = CB_Schema.RowOf("Op", op, "Row", r)
    If op = "set" Then
        e.Add "Heading", heading
        e.Add "Text", text
    End If
    Set EditOf = e
End Function

' How old, the last sheet as the person left it, becomes the sheet for now, which is what the book
' would write today. oldRows is what the book wrote on old. Only what the book itself has changed
' since is touched, so what was typed on it stays. In the order to do them: "column" (Heading, a new one at
' the end), "set" (Row, Heading, Text), "delete" (Row, from the bottom up), "add" (Cells).
Public Function EmailEdits(ByVal old As CBGrid, ByVal oldRows As Collection, ByVal now0 As CBGrid) As Collection
    Dim out As Collection, fileOf() As Long, recOf() As Long, rowOfRec() As Long, i As Long, r As Long, c As Long, fresh() As Boolean, e As TMMap, cells As TMMap
    Dim gone As TMMap, value As String, before As String, mine As String
    Set out = New Collection
    ReDim fresh(1 To now0.ColCount())
    For c = 1 To now0.ColCount()
        If ColumnFor(old, now0.Text(1, c)) = 0 Then
            fresh(c) = True
            out.Add CB_Schema.RowOf("Op", "column", "Heading", now0.Text(1, c))
        End If
    Next c
    FindFileRows old, oldRows, rowOfRec                       ' record -> row of old
    FindRecords oldRows, now0, recOf                         ' row of now0 -> record
    ReDim fileOf(1 To now0.RowCount())                      ' row of now0 -> row of old
    For r = 2 To now0.RowCount()
        If recOf(r) > 0 Then fileOf(r) = rowOfRec(recOf(r))
        If recOf(r) = 0 Then fileOf(r) = TypedIn(old, CellIn(now0, r, "To"), rowOfRec, fileOf)
    Next r

    For r = 2 To now0.RowCount()
        If fileOf(r) > 0 Then
            For c = 1 To now0.ColCount()
                value = now0.Text(r, c)
                mine = CellIn(old, fileOf(r), now0.Text(1, c))
                If fresh(c) Or recOf(r) = 0 Then
                    If Len(value) > 0 And Len(mine) = 0 Then out.Add EditOf("set", fileOf(r), now0.Text(1, c), value)
                Else
                    before = Wrote(oldRows.Item(recOf(r)).Item("Cells"), now0.Text(1, c))
                    If value <> before And value <> mine Then out.Add EditOf("set", fileOf(r), now0.Text(1, c), value)
                End If
            Next c
        End If
    Next r

    Set gone = RowsGone(old, oldRows, now0, rowOfRec, recOf, fileOf)
    For r = old.RowCount() To 2 Step -1
        If gone.Exists(CStr(r)) Then out.Add EditOf("delete", r, "", "")
    Next r
    For r = 2 To now0.RowCount()
        If fileOf(r) = 0 Then
            Set cells = New TMMap
            For c = 1 To now0.ColCount()
                If Len(now0.Text(r, c)) > 0 Then cells.Add now0.Text(1, c), now0.Text(r, c)
            Next c
            Set e = CB_Schema.RowOf("Op", "add")
            e.Add "Cells", cells
            e.Add "Known", (recOf(r) > 0)                   ' it was on the old sheet and its row was deleted
            out.Add e
        End If
    Next r
    Set EmailEdits = out
End Function

' out: for each recorded row, the row of the sheet it is now: by its IDs and address, then its IDs, then
' its amicus, then its address where the ID is gone. 0 when it was deleted.
Private Sub FindFileRows(ByVal g As CBGrid, ByVal records As Collection, ByRef out() As Long)
    Dim used() As Boolean, pass As Long, i As Long, r As Long, amicus As String, person As String, mail As String, fits As Boolean
    ReDim out(0 To records.Count)
    ReDim used(0 To g.RowCount())
    For pass = 1 To 4
        For i = 1 To records.Count
            If out(i) = 0 Then
                amicus = Wrote(records.Item(i).Item("Cells"), "Amicus ID")
                person = Wrote(records.Item(i).Item("Cells"), "Person ID")
                mail = LCase$(Wrote(records.Item(i).Item("Cells"), "To"))
                For r = 2 To g.RowCount()
                    If Not used(r) And out(i) = 0 Then
                        Select Case pass
                        Case 1
                            fits = (CellIn(g, r, "Amicus ID") = amicus And CellIn(g, r, "Person ID") = person And LCase$(CellIn(g, r, "To")) = mail)
                        Case 2
                            fits = (CellIn(g, r, "Amicus ID") = amicus And CellIn(g, r, "Person ID") = person)
                        Case 3
                            fits = (CellIn(g, r, "Amicus ID") = amicus And CellIn(g, r, "Person ID") = "")
                        Case Else
                            fits = (CellIn(g, r, "Amicus ID") = "" And LCase$(CellIn(g, r, "To")) = mail)
                        End Select
                        If fits Then
                            out(i) = r
                            used(r) = True
                        End If
                    End If
                Next r
            End If
        Next i
    Next pass
End Sub

' out: for each row of g, the record it follows: the same amicus and person, else the one record of that
' amicus nobody else took (another contact in the old one's place). 0 when it is new.
Private Sub FindRecords(ByVal oldRows As Collection, ByVal g As CBGrid, ByRef out() As Long)
    Dim used() As Boolean, r As Long, i As Long, k As Long, rec As Long, left0 As Long, others As Long
    ReDim out(0 To g.RowCount())
    ReDim used(0 To oldRows.Count)
    For r = 2 To g.RowCount()
        For i = 1 To oldRows.Count
            If out(r) = 0 And Not used(i) Then
                If AmicusIn(g, r) = oldRows.Item(i).Item("AmicusID") And CStr(PersonIn(g, r)) = oldRows.Item(i).GetText("PersonIDs") Then
                    out(r) = i
                    used(i) = True
                End If
            End If
        Next i
    Next r
    For r = 2 To g.RowCount()
        If out(r) = 0 Then
            left0 = 0
            others = 0
            For i = 1 To oldRows.Count
                If Not used(i) And oldRows.Item(i).Item("AmicusID") = AmicusIn(g, r) Then
                    left0 = left0 + 1
                    rec = i
                End If
            Next i
            For k = 2 To g.RowCount()
                If out(k) = 0 And AmicusIn(g, k) = AmicusIn(g, r) Then others = others + 1
            Next k
            If left0 = 1 And others = 1 Then
                out(r) = rec
                used(rec) = True
            End If
        End If
    Next r
End Sub

Private Function AmicusIn(ByVal g As CBGrid, ByVal r As Long) As Long
    AmicusIn = CB_Schema.ReadId("Amici", CellIn(g, r, "Amicus ID"))
End Function

Private Function PersonIn(ByVal g As CBGrid, ByVal r As Long) As Long
    PersonIn = CB_Schema.ReadId("People", CellIn(g, r, "Person ID"))
End Function

Private Function Holds(ByRef list() As Long, ByVal n As Long) As Boolean
    Dim i As Long
    For i = LBound(list) To UBound(list)
        If list(i) = n Then Holds = True
    Next i
End Function

' A row the person typed in with this address, before the amicus was on the list.
Private Function TypedIn(ByVal g As CBGrid, ByVal mail As String, ByRef recorded() As Long, ByRef taken() As Long) As Long
    Dim r As Long
    For r = 2 To g.RowCount()
        If TypedIn = 0 And LCase$(CellIn(g, r, "To")) = LCase$(mail) Then
            If Not Holds(recorded, r) And Not Holds(taken, r) Then TypedIn = r
        End If
    Next r
End Function

' The rows of old whose email isn't wanted any more, and copies of them for the same organization.
Private Function RowsGone(ByVal old As CBGrid, ByVal oldRows As Collection, ByVal now0 As CBGrid, ByRef rowOfRec() As Long, ByRef recOf() As Long, ByRef fileOf() As Long) As TMMap
    Dim out As TMMap, i As Long, r As Long, cells As TMMap, still As Boolean
    Set out = New TMMap
    For i = 1 To oldRows.Count
        If Not Holds(recOf, i) Then
            If rowOfRec(i) > 0 Then out.Add CStr(rowOfRec(i)), True
            still = False
            For r = 2 To now0.RowCount()
                If AmicusIn(now0, r) = oldRows.Item(i).Item("AmicusID") Then still = True
            Next r
            Set cells = oldRows.Item(i).Item("Cells")
            For r = 2 To old.RowCount()
                If Not still And Not Holds(rowOfRec, r) And Not Holds(fileOf, r) Then
                    If CellIn(old, r, "Amicus ID") = Wrote(cells, "Amicus ID") And CellIn(old, r, "Organization") = Wrote(cells, "Organization") Then out.Add CStr(r), True
                End If
            Next r
        End If
    Next i
    Set RowsGone = out
End Function

' ---------------------------------------------------------------- the drafts

' TemplateMerge's check of a saved email sheet. Writes nothing.
Public Function CheckSheet(ByVal path As String, ByVal ol As Object, ByVal xl As Object) As TMReport
    Set CheckSheet = TM_Main.CheckWorkbook(path, ol, xl)
End Function

' Builds the drafts of an email sheet into a new dated folder, then raises the amici they are for to
' Drafted, or to Contacted when the settings count that as contacted. Report, Marked (how many were
' raised) and Outcome (to what), Unknown (emails for nobody on the case's list) and Failure (why the marking wasn't saved).
Public Function Build(ByVal store As Object, ByVal caseId As Long, ByVal path As String, ByVal ol As Object, ByVal xl As Object, ByVal nowStamp As Date, ByVal progress As Object) As TMMap
    Dim out As TMMap, report As TMReport, ids As Collection, off As Collection, outcome As String, built As TMMap, i As Long
    outcome = IIf(LCase$(CB_Schema.Setting(store, "counts_as_contacted")) = "generated", "Contacted", "Drafted")
    Set report = TM_Main.BuildWorkbook(path, ol, xl, nowStamp, progress)
    Set out = CB_Schema.RowOf("Marked", 0, "Unknown", 0, "Failure", "", "Outcome", outcome)
    out.Add "Report", report
    Set Build = out
    If report.Built.Count = 0 Then Exit Function
    On Error GoTo Failed
    Set built = New TMMap
    For i = 1 To report.BuiltRows.Count
        built.Add CStr(report.BuiltRows.Item(i)), True
    Next i
    Set off = New Collection
    Set ids = AmiciOn(store, caseId, report.Batch, built, off)
    out.Add "Unknown", off.Count
    If ids.Count > 0 Then out.Add "Marked", CB_Lists.SetProgress(store, caseId, ids, outcome)
    Exit Function
Failed:
    out.Add "Failure", Err.Description
End Function

' The amici on the case's list that these rows of an email sheet are for, each once. only holds the
' row numbers that count, Nothing for all. off gets who the other rows are for.
Private Function AmiciOn(ByVal store As Object, ByVal caseId As Long, ByVal batch As TMBatch, ByVal only As TMMap, ByVal off As Collection) As Collection
    Dim out As Collection, seen As TMMap, onList As TMMap, mails As TMMap, entries As Collection, i As Long, j As Long, row As TMRow, id As Long, people As Collection, counts As Boolean, who As String
    Set out = New Collection
    Set seen = New TMMap
    Set onList = New TMMap
    Set mails = New TMMap
    Set entries = CB_Lists.SavedList(store, caseId)
    For i = 1 To entries.Count
        id = entries.Item(i).Item("Amicus").Item("AmicusID")
        onList.Add CStr(id), True
        Set people = store.RowsWith("People", "AmicusID", id)
        For j = 1 To people.Count
            If people.Item(j).GetText("Status") <> "Merged" Then mails.Add LCase$(people.Item(j).GetText("Email")), id
        Next j
    Next i
    For i = 1 To batch.Rows.Count
        Set row = batch.Rows.Item(i)
        counts = True
        If Not only Is Nothing Then counts = only.Exists(CStr(row.Number))
        If counts Then
            id = AmicusOf(store, row, mails)
            If Not onList.Exists(CStr(id)) Then
                who = row.Values.GetText("organization")
                If Len(who) = 0 Then who = row.Values.GetText("to")
                off.Add who
            ElseIf Not seen.Exists(CStr(id)) Then
                seen.Add CStr(id), True
                out.Add id
            End If
        End If
    Next i
    Set AmiciOn = out
End Function

' By its ID; in a row typed by hand, by the address. 0 when the book can't tell.
Private Function AmicusOf(ByVal store As Object, ByVal row As TMRow, ByVal mails As TMMap) As Long
    Dim id As Long, found As Collection
    id = CB_Schema.ReadId("Amici", row.Values.GetText("amicusid"))
    If id > 0 Then
        If Not store.Find("Amici", id) Is Nothing Then AmicusOf = CB_Merge.Survivor(store, id)
        Exit Function
    End If
    Set found = CB_Text.EmailsIn(row.Values.GetText("to"))
    If found.Count = 0 Then Exit Function
    If mails.Exists(LCase$(found.Item(1))) Then AmicusOf = mails.Item(LCase$(found.Item(1)))
End Function

' What the person should know before drafts are built from this sheet, a line each, or "".
' template and files are what was chosen in the window since the sheet was made ("" and Nothing
' when nothing was).
Public Function Doubts(ByVal store As Object, ByVal caseId As Long, ByVal batch As TMBatch, ByVal template As String, ByVal files As Collection) As String
    Dim off As Collection, ids As Collection, i As Long, sent As Collection, drafted As Collection, rank As Long, l As TMMap, out As String, gone As Collection
    If Len(template) > 0 And LCase$(template) <> LCase$(batch.Settings.Template) Then
        out = "This sheet uses the template " & TM_Util.PathName(batch.Settings.Template) & ", not " & TM_Util.PathName(template) & ", which you chose after it was made. New makes a sheet with your choice." & vbLf
    End If
    If Not files Is Nothing Then
        If LCase$(TM_Util.JoinList(files, vbLf)) <> LCase$(TM_Util.JoinList(batch.Attachments, vbLf)) Then
            out = out & "You changed the attachments after this sheet was made, and it still has the old ones. New makes a sheet with your choice." & vbLf
        End If
    End If
    Set off = New Collection
    Set sent = New Collection
    Set drafted = New Collection
    Set ids = AmiciOn(store, caseId, batch, Nothing, off)
    For i = 1 To ids.Count
        Set l = CB_Apply.FindListing(store, caseId, ids.Item(i), "Listed by us")
        rank = CB_Merge.OutcomeRank(l.GetText("Outcome"))
        If rank >= CB_Merge.OutcomeRank("Contacted") Then
            sent.Add store.Find("Amici", ids.Item(i)).GetText("AmicusName")
        ElseIf rank >= CB_Merge.OutcomeRank("Drafted") Then
            drafted.Add store.Find("Amici", ids.Item(i)).GetText("AmicusName")
        End If
    Next i
    Set gone = GoneFrom(store, caseId, batch)
    If gone.Count > 0 Then out = out & "No longer in the book, but still on this sheet: " & FirstFew(gone) & ". New makes a sheet without them." & vbLf
    If off.Count > 0 Then out = out & "Not on the case's list: " & FirstFew(off) & "." & vbLf
    If drafted.Count > 0 Then out = out & "They have a draft already, so this makes another: " & FirstFew(drafted) & "." & vbLf
    If sent.Count > 0 Then out = out & "Contacted already: " & FirstFew(sent) & "." & vbLf
    Doubts = out
End Function

' The addresses on an email sheet that the book had when a sheet was made for the case, and hasn't
' now. An address someone typed under CC isn't one of them.
Private Function GoneFrom(ByVal store As Object, ByVal caseId As Long, ByVal batch As TMBatch) As Collection
    Dim out As Collection, given As TMMap, has As TMMap, said As TMMap, all As Collection, i As Long, j As Long, id As Long, ccs As Collection, key As String, name As String
    Set out = New Collection
    Set given = CcsGiven(store, caseId)
    Set has = New TMMap
    Set said = New TMMap
    Set all = store.Rows("People")
    For i = 1 To all.Count
        If all.Item(i).GetText("Status") <> "Merged" Then has.Add LCase$(all.Item(i).GetText("Email")), True
    Next i
    For i = 1 To batch.Rows.Count
        id = CB_Schema.ReadId("People", batch.Rows.Item(i).Values.GetText("personid"))
        If id > 0 Then
            If store.Find("People", id) Is Nothing Then out.Add batch.Rows.Item(i).Values.GetText("to")
        End If
        Set ccs = CB_Text.EmailsIn(batch.Rows.Item(i).Values.GetText("cc"))
        For j = 1 To ccs.Count
            name = ccs.Item(j)
            key = LCase$(name)
            If given.Exists(key) And Not has.Exists(key) And Not said.Exists(key) Then
                said.Add key, True
                out.Add name & " (CC)"
            End If
        Next j
    Next i
    Set GoneFrom = out
End Function

' Every address that an email sheet made for the case had under CC.
Private Function CcsGiven(ByVal store As Object, ByVal caseId As Long) As TMMap
    Dim out As TMMap, sheets As Collection, rows As Collection, cells As TMMap, ccs As Collection, i As Long, j As Long, k As Long, n As Long
    Set out = New TMMap
    Set sheets = store.RowsWith("Sheets", "CaseID", caseId)
    For i = 1 To sheets.Count
        If sheets.Item(i).GetText("Kind") = "email" Then
            Set rows = CB_Sheets.RowsOf(store, sheets.Item(i).Item("SheetID"))
            For j = 1 To rows.Count
                Set cells = rows.Item(j).Item("Cells")
                For k = 1 To cells.Count
                    If TM_Util.NormaliseName(cells.KeyAt(k)) = "cc" Then
                        Set ccs = CB_Text.EmailsIn(cells.GetText(cells.KeyAt(k)))
                        For n = 1 To ccs.Count
                            out.Add LCase$(ccs.Item(n)), True
                        Next n
                    End If
                Next k
            Next j
        End If
    Next i
    Set CcsGiven = out
End Function

Private Function FirstFew(ByVal names As Collection) As String
    Dim i As Long
    For i = 1 To names.Count
        If i <= 10 Then FirstFew = FirstFew & IIf(i > 1, "; ", "") & names.Item(i)
    Next i
    If names.Count > 10 Then FirstFew = FirstFew & "; and " & (names.Count - 10) & " more"
End Function
