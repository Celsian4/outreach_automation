Attribute VB_Name = "CB_Compare"
' Compares a sheet that came back with the copy that went out, and proposes what to do about each
' difference. Saves nothing. What is written on a row counts for more than its hidden IDs, because
' people copy rows and type over them.
'
' Actions besides an import's: Update | Swap | Take off | Drop | Use | Add tag | Note | Keep | Decide
Option Explicit

Private mCase As Long
Private mEmail As Boolean      ' an email sheet, not an attorney sheet
Private mHeads As Boolean      ' whether the sub-headers mean anything
Private mHas As TMMap          ' fields the returned sheet has a column for
Private mHad As TMMap          ' fields the copy that went out had a column for
Private mPicks As TMMap        ' amicus ID -> ";10001;10002;", for those on the list now
Private mTitles As TMMap       ' amicus ID -> its sub-header now
Private mSaid As TMMap         ' what was already proposed for an amicus from another of its rows
Private mMarks As TMMap        ' amicus ID -> how many of its rows aren't marked to go

' ---------------------------------------------------------------- which sheet it is

' The record of the sheet this file is a copy of, or Nothing. kind is "attorney" or "email".
Public Function SheetFor(ByVal store As Object, ByVal grid As CBGrid, ByVal fileName As String, ByVal caseId As Long, ByVal kind As String) As TMMap
    Dim out As TMMap, all As Collection, i As Long, stem As String, one As String, best As Long, elsewhere As TMMap, bestElsewhere As Long
    Set out = Nothing
    Set elsewhere = Nothing
    i = MarkedId(grid)
    If i > 0 Then Set out = store.Find("Sheets", i)
    If Not out Is Nothing Then
        If out.Item("CaseID") <> caseId Then WrongCase store, out
        Set SheetFor = out
        Exit Function
    End If
    stem = StemOf(fileName)
    Set all = store.Rows("Sheets")
    For i = 1 To all.Count
        one = StemOf(TM_Util.PathName(all.Item(i).GetText("FilePath")))
        If all.Item(i).GetText("Kind") = kind And Len(one) > 0 And Left$(stem, Len(one)) = one Then
            If all.Item(i).Item("CaseID") = caseId Then
                If Len(one) >= best Then Set out = all.Item(i)
                If Len(one) > best Then best = Len(one)
            Else
                If Len(one) >= bestElsewhere Then Set elsewhere = all.Item(i)
                If Len(one) > bestElsewhere Then bestElsewhere = Len(one)
            End If
        End If
    Next i
    If bestElsewhere > best Then WrongCase store, elsewhere
    If out Is Nothing Then
        If kind <> "email" Or HasIds(grid) Then Set out = CB_Sheets.Latest(store, caseId, kind)
    End If
    Set SheetFor = out
End Function

Private Sub WrongCase(ByVal store As Object, ByVal sheet As TMMap)
    Err.Raise CB_Schema.CB_ERROR, "CB_Compare", "This sheet was written for " & CB_Flow.CaseText(store, sheet.Item("CaseID")) & ". Choose that case first."
End Sub

' The number in a heading such as "Sheet S12", or 0.
Private Function MarkedId(ByVal grid As CBGrid) As Long
    Dim r As Long, c As Long, s As String
    For r = 1 To 10
        For c = 1 To grid.ColCount()
            s = Trim$(grid.Text(r, c))
            If MarkedId = 0 And Left$(s, 7) = "Sheet S" And Val(Mid$(s, 8)) > 0 Then MarkedId = CLng(Val(Mid$(s, 8)))
        Next c
    Next r
End Function

Private Function HasIds(ByVal grid As CBGrid) As Boolean
    Dim c As Long
    For c = 1 To grid.ColCount()
        If TM_Util.NormaliseName(grid.Text(1, c)) = "amicusid" Then HasIds = True
    Next c
End Function

Private Function StemOf(ByVal fileName As String) As String
    Dim s As String
    s = LCase$(fileName)
    If InStrRev(s, ".") > 1 Then s = Left$(s, InStrRev(s, ".") - 1)
    StemOf = s
End Function

' ---------------------------------------------------------------- the two sides

' The recorded rows as a sheet again. places gets the record's number for each row of it.
Private Function GridOfRecord(ByVal records As Collection, ByVal places As TMMap) As CBGrid
    Dim g As CBGrid, columns As TMMap, i As Long, c As Long, cells As TMMap, category As String, k As String
    Set columns = New TMMap
    columns.Add "Organization", 1
    For i = 1 To records.Count
        Set cells = records.Item(i).Item("Cells")
        For c = 1 To cells.Count
            If Not columns.Exists(cells.KeyAt(c)) Then columns.Add cells.KeyAt(c), columns.Count + 1
        Next c
    Next i
    Set g = New CBGrid
    g.Init columns.Count
    g.AddRow Array("Organization")
    For c = 1 To columns.Count
        g.SetCell 1, c, columns.KeyAt(c)
    Next c
    For i = 1 To records.Count
        If Not mEmail And records.Item(i).GetText("Category") <> category Then
            category = records.Item(i).GetText("Category")
            g.AddRow Array(category)
            g.SetFormat g.RowCount(), "bold"
        End If
        g.AddRow Array("")
        places.Add CStr(g.RowCount()), i
        Set cells = records.Item(i).Item("Cells")
        For c = 1 To cells.Count
            k = cells.KeyAt(c)
            g.SetCell g.RowCount(), columns.Item(k), cells.GetText(k)
        Next c
    Next i
    Set GridOfRecord = g
End Function

' The rows of either side. Each also gets Struck, Comment and Use, and a row without an
' organization has the name of the one above it.
Private Function SideRows(ByVal store As Object, ByVal grid As CBGrid, ByVal told As TMMap, ByRef has As TMMap) As Collection
    Dim g As CBGrid, at As Collection, rows As Collection, i As Long, row As TMMap, above As String, r As Long, useColumn As Long, names As TMMap, out As Collection
    Set names = told
    Set g = grid
    If mEmail Then
        Set g = CB_Sheets.ContactGrid(store, grid, at)
        Set names = New TMMap
        For i = 2 To g.RowCount()
            names.Add CB_Text.PlainWords(g.Text(i, 1)), "amicus"
        Next i
    Else
        r = CB_Import.HeadingRow(store, grid)
        For i = 1 To grid.ColCount()
            If CB_Text.PlainWords(grid.Text(r, i)) = "use" Then useColumn = i
        Next i
    End If
    Set has = CB_Import.FieldsPresent(store, g)
    If useColumn > 0 Then has.Add "Use", True
    Set rows = CB_Import.ReadRowsKnowing(store, g, names)
    Set out = New Collection
    For i = 1 To rows.Count
        Set row = rows.Item(i)
        r = row.Item("SheetRow")
        If mEmail Then r = at.Item(r - 1)
        row.Add "SheetRow", r
        row.Add "Struck", grid.Struck(r)
        row.Add "Comment", grid.Comment(r)
        row.Add "Use", ""
        If useColumn > 0 Then row.Add "Use", Trim$(grid.Text(r, useColumn))
        If row.GetText("Kind") = "category" Then
            above = ""
        Else
            If Len(row.GetText("Name")) = 0 Then row.Add "Name", above
            If row.GetText("Kind") = "person" And (mEmail Or Len(row.GetText("Name")) > 0) Then row.Add "Kind", "amicus"
            above = row.GetText("Name")
        End If
        row.Add "OrgKey", CB_Text.NormalName(row.GetText("Name"))
        row.Add "ManKey", CB_Text.NormalPerson(row.GetText("Contact"))
        out.Add row
    Next i
    Set SideRows = out
End Function

' ---------------------------------------------------------------- which row is which

' For each returned row, the number of the recorded row it is, 0 when it was added.
Private Function Paired(ByVal store As Object, ByVal went As Collection, ByVal back As Collection) As Variant
    Dim pair() As Long, used() As Boolean, pass As Long, i As Long, j As Long, m As CBMatcher
    ReDim pair(0 To back.Count)
    ReDim used(0 To went.Count)
    Set m = New CBMatcher
    m.Load store
    For pass = 1 To 5
        For i = 1 To back.Count
            If pair(i) = 0 And back.Item(i).GetText("Kind") <> "category" Then
                For j = 1 To went.Count
                    If pair(i) = 0 And Not used(j) Then
                        If Fits(m, pass, went.Item(j), back.Item(i)) Then
                            If pass < 5 Then
                                pair(i) = j
                            ElseIf OnlyOne(went, used, back, pair, back.Item(i).GetText("OrgKey")) Then
                                pair(i) = j
                            End If
                            If pair(i) = j Then used(j) = True
                        End If
                    End If
                Next j
            End If
        Next i
    Next pass
    Paired = pair
End Function

Private Function Fits(ByVal m As CBMatcher, ByVal pass As Long, ByVal w As TMMap, ByVal n As TMMap) As Boolean
    Dim org As Boolean, man As Boolean, mail As Boolean, ids As Collection, i As Long
    org = (w.GetText("OrgKey") = n.GetText("OrgKey"))
    If org = (pass = 3) Then Exit Function
    man = (w.GetText("ManKey") = n.GetText("ManKey"))
    mail = (w.GetText("Email") = n.GetText("Email"))
    Select Case pass
    Case 1
        Fits = man And mail
    Case 2
        If Len(w.GetText("Email")) > 0 And mail Then
            Fits = True
        ElseIf Len(w.GetText("ManKey")) > 0 And Len(n.GetText("ManKey")) > 0 Then
            Fits = CB_Text.SamePerson(w.GetText("Contact"), n.GetText("Contact"))
        End If
    Case 3
        If man And mail And Len(w.GetText("ManKey") & w.GetText("Email")) > 0 Then
            Fits = True
            Set ids = m.WithName(n.GetText("Name"))
            For i = 1 To ids.Count
                If ids.Item(i) <> w.Item("Amicus") Then Fits = False
            Next i
        End If
    Case 4
        If w.Item("Person") > 0 Then Fits = (CB_Schema.ReadId("People", n.GetText("PersonID")) = w.Item("Person"))
    Case 5
        Fits = True
    End Select
End Function

' Whether one row of that organization is left on each side.
Private Function OnlyOne(ByVal went As Collection, ByRef used() As Boolean, ByVal back As Collection, ByRef pair() As Long, ByVal key As String) As Boolean
    Dim i As Long, a As Long, b As Long
    For i = 1 To went.Count
        If Not used(i) And went.Item(i).GetText("OrgKey") = key Then a = a + 1
    Next i
    For i = 1 To back.Count
        If pair(i) = 0 And back.Item(i).GetText("Kind") <> "category" And back.Item(i).GetText("OrgKey") = key Then b = b + 1
    Next i
    OnlyOne = (a = 1 And b = 1)
End Function

' ---------------------------------------------------------------- comparing

' Rows and Categories for the Review and Categories sheets, and Summary; or a Question with its
' QuestionId when the sheet looks wrong. answers holds the questions already answered yes. sheet
' is what SheetFor gave: Nothing proposes everything as an import would.
Public Function CompareSheet(ByVal store As Object, ByVal grid As CBGrid, ByVal sheet As TMMap, ByVal caseId As Long, ByVal answers As TMMap, Optional ByVal kind As String = "attorney") As TMMap
    Dim out As TMMap, records As Collection, went As Collection, back As Collection, places As TMMap, told As TMMap, i As Long, g As CBGrid, w As TMMap, r As Long
    Dim pair As Variant, seen As TMMap, rows As Collection, added As TMMap, categories As Collection, question As String, list As Collection, id As String, noRecord As Boolean
    noRecord = (sheet Is Nothing)
    mCase = caseId
    mEmail = (kind = "email")
    mHeads = Not mEmail And Not answers.Exists("sorted")
    Set mSaid = New TMMap
    Set mMarks = New TMMap
    Set mPicks = New TMMap
    Set list = CB_Lists.SavedList(store, caseId)
    For i = 1 To list.Count
        mPicks.Add list.Item(i).Item("Amicus").GetText("AmicusID"), ";" & CB_Lists.PickedText(list.Item(i).Item("People")) & ";"
    Next i
    Set mTitles = CB_Sheets.Titles(store, caseId)

    Set told = New TMMap
    Set went = New Collection
    Set mHad = New TMMap
    If Not sheet Is Nothing Then
        Set records = CB_Sheets.RowsOf(store, sheet.Item("SheetID"))
        For i = 1 To records.Count
            told.Add CB_Text.PlainWords(records.Item(i).Item("Cells").GetText("Organization")), "amicus"
        Next i
        For i = 1 To records.Count
            If Len(records.Item(i).GetText("Category")) > 0 Then told.Add CB_Text.PlainWords(records.Item(i).GetText("Category")), "category"
        Next i
        Set places = New TMMap
        Set g = GridOfRecord(records, places)
        Set list = SideRows(store, g, told, mHad)
        For i = 1 To list.Count
            Set w = list.Item(i)
            If places.Exists(w.GetText("SheetRow")) Then
                r = places.Item(w.GetText("SheetRow"))
                w.Add "Amicus", CLng(records.Item(r).Item("AmicusID"))
                If mEmail Then
                    w.Add "Person", CB_Sheets.StillPerson(store, CB_Schema.ReadId("People", w.GetText("PersonID")))
                Else
                    w.Add "Person", CLng(Val(records.Item(r).GetText("PersonIDs")))
                End If
                If w.Item("Person") > 0 Then
                    If store.Find("People", w.Item("Person")) Is Nothing Then       ' deleted since
                        w.Add "Person", 0
                        w.Add "Deleted", True
                    End If
                End If
                If Not store.Find("Amici", w.Item("Amicus")) Is Nothing Then went.Add w
            End If
        Next i
    End If
    Set back = SideRows(store, grid, told, mHas)
    pair = Paired(store, went, back)

    Set out = New TMMap
    Set rows = New Collection
    Set categories = New Collection
    out.Add "Rows", rows
    out.Add "Categories", categories
    out.Add "Summary", ""
    out.Add "Question", ""
    out.Add "QuestionId", ""
    If Not answers.Exists("missing") Then
        question = MissingQuestion(went, back, pair)
        If Len(question) > 0 Then out.Add "QuestionId", "missing"
    End If
    If Len(question) = 0 And mHeads Then
        question = SortedQuestion(went, back, pair)
        If Len(question) > 0 Then out.Add "QuestionId", "sorted"
    End If
    If Len(question) > 0 Then
        out.Add "Question", question
        Set CompareSheet = out
        Exit Function
    End If

    Set seen = New TMMap
    For i = 1 To back.Count
        If pair(i) > 0 Then
            id = went.Item(pair(i)).GetText("Amicus")
            seen.Add id, True
            If Not mMarks.Exists(id) Then mMarks.Add id, 0
            If Len(GoingBy(store, went.Item(pair(i)), back.Item(i))) = 0 Then mMarks.Add id, mMarks.Item(id) + 1
        End If
    Next i
    Set added = AddedRows(store, back, pair, out)
    For i = 1 To back.Count
        If pair(i) > 0 Then
            PairRow store, rows, went.Item(pair(i)), back.Item(i)
        ElseIf added.Exists(CStr(i)) Then
            rows.Add added.Item(CStr(i))
            If Left$(back.Item(i).GetText("Action"), 6) = "Match " Then seen.Add CStr(CB_Propose.ActionId(back.Item(i).GetText("Action"))), True
        End If
    Next i
    DeletedRows store, rows, went, pair, seen
    out.Add "Summary", SummaryOf(rows, grid, back, noRecord)
    Set CompareSheet = out
End Function

Private Function MissingQuestion(ByVal went As Collection, ByVal back As Collection, ByVal pair As Variant) As String
    Dim all As TMMap, here As TMMap, i As Long, gone As Long
    Set all = New TMMap
    Set here = New TMMap
    For i = 1 To went.Count
        all.Add went.Item(i).GetText("Amicus"), True
    Next i
    For i = 1 To back.Count
        If pair(i) > 0 Then here.Add went.Item(pair(i)).GetText("Amicus"), True
    Next i
    gone = all.Count - here.Count
    If gone * 2 > all.Count Then MissingQuestion = gone & " of the " & all.Count & " amici on the copy that went out aren't on this sheet. Is it the right file, and should the missing ones come off the list?"
End Function

Private Function SortedQuestion(ByVal went As Collection, ByVal back As Collection, ByVal pair As Variant) As String
    Dim all As TMMap, moved As TMMap, i As Long, before As Collection, after As Collection, category As String, w As TMMap
    Set all = New TMMap
    Set moved = New TMMap
    Set before = New Collection
    Set after = New Collection
    For i = 1 To went.Count
        If went.Item(i).GetText("Category") <> category Then
            category = went.Item(i).GetText("Category")
            before.Add category
        End If
        before.Add went.Item(i).GetText("Name")
    Next i
    If Len(category) = 0 Then Exit Function
    For i = 1 To back.Count
        after.Add back.Item(i).GetText("Name")
        If pair(i) > 0 Then
            Set w = went.Item(pair(i))
            all.Add w.GetText("Amicus"), True
            If CB_Text.PlainWords(w.GetText("Category")) <> CB_Text.PlainWords(back.Item(i).GetText("Category")) Then moved.Add w.GetText("Amicus"), True
        End If
    Next i
    If all.Count < 3 Or moved.Count = 0 Then Exit Function
    If moved.Count * 2 > all.Count Or (InOrder(after) And Not InOrder(before)) Then
        SortedQuestion = "This sheet looks sorted, so the sub-headers no longer say which category a row belongs to. Go on without them? Every category then stays as it is in the book."
    End If
End Function

Private Function InOrder(ByVal names As Collection) As Boolean
    Dim i As Long, up As Boolean, down As Boolean
    up = True
    down = True
    For i = 2 To names.Count
        If LCase$(names.Item(i - 1)) > LCase$(names.Item(i)) Then up = False
        If LCase$(names.Item(i - 1)) < LCase$(names.Item(i)) Then down = False
    Next i
    InOrder = up Or down
End Function

Private Function SummaryOf(ByVal rows As Collection, ByVal grid As CBGrid, ByVal back As Collection, ByVal noRecord As Boolean) As String
    Dim onRows As TMMap, i As Long, s As String
    If rows.Count = 0 Then
        s = "Nothing was changed on this sheet."
    ElseIf rows.Count = 1 Then
        s = "1 row to review."
    Else
        s = rows.Count & " rows to review."
    End If
    If noRecord Then s = s & " The book has no copy of this sheet as it went out, so nothing will be taken off the list."
    Set onRows = New TMMap
    For i = 1 To back.Count
        If back.Item(i).GetText("Kind") <> "category" Then onRows.Add back.Item(i).GetText("SheetRow"), True
    Next i
    For i = 1 To grid.RowCount() + 200         ' also below the last row
        If Len(grid.Comment(i)) > 0 And Not onRows.Exists(CStr(i)) Then s = s & " Comment on row " & i & ": " & grid.Comment(i) & "."
    Next i
    SummaryOf = s
End Function

' ---------------------------------------------------------------- one row that came back

Private Function ListingOf(ByVal store As Object, ByVal amicusId As Long) As TMMap
    Set ListingOf = CB_Apply.FindListing(store, mCase, amicusId, "Listed by us")
End Function

Private Function Early(ByVal l As TMMap) As Boolean
    Early = True
    If Not l Is Nothing Then Early = (l.GetText("Outcome") = "Listed" Or l.GetText("Outcome") = "Drafted" Or Len(l.GetText("Outcome")) = 0)
End Function

Private Function IsPicked(ByVal amicusId As Long, ByVal personId As Long) As Boolean
    If personId > 0 Then IsPicked = InStr(mPicks.GetText(CStr(amicusId)), ";" & personId & ";") > 0
End Function

' Why the row looks as if the amicus should come off the list, or "".
Private Function GoingBy(ByVal store As Object, ByVal w As TMMap, ByVal n As TMMap) As String
    Dim words As Collection, i As Long, status As String
    If Not mPicks.Exists(w.GetText("Amicus")) Then Exit Function
    If n.GetText("Struck") = "all" Then
        GoingBy = "Struck through"
    ElseIf n.GetText("Struck") = "part" Then
        GoingBy = "Partly struck through"
    ElseIf Early(ListingOf(store, w.Item("Amicus"))) Then
        status = n.GetText("Status")
        If Len(status) = 0 Or status = w.GetText("Status") Then Exit Function
        Set words = CB_Import.Parts(CB_Schema.Setting(store, "review_off_words"))
        For i = 1 To words.Count
            If CB_Propose.IsWhole(status, LCase$(words.Item(i))) Then GoingBy = "Status says """ & status & """"
        Next i
    End If
End Function

Private Sub Tell(ByVal row As TMMap, ByVal key As String, ByVal text As String)
    CB_Import.AppendTo row, key, text
End Sub

Private Function Flat(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Flat = Trim$(s)
End Function

Private Function OrBlank(ByVal s As String) As String
    OrBlank = s
    If Len(s) = 0 Then OrBlank = "(blank)"
End Function

' One cell against the copy that went out and the book. The row's cell gets the sheet's text when
' that is news and the book's own when it isn't, so that saving the whole row is safe.
Private Function News(ByVal row As TMMap, ByVal label As String, ByVal field As String, ByVal w As TMMap, ByVal n As TMMap, ByVal book As String) As String
    Dim was As String, said As String
    row.Add field, book
    If Not mHas.Exists(field) Then Exit Function
    said = Flat(n.GetText(field))
    was = Flat(book)
    If mHad.Exists(field) Then was = Flat(w.GetText(field))
    If said = was Or said = Flat(book) Then Exit Function
    If field = "Email" And said = LCase$(book) Then Exit Function
    If Len(said) = 0 Then
        Tell row, "Reason", label & " was cleared on the sheet; the book keeps " & Flat(book)
        Exit Function
    End If
    row.Add field, n.GetText(field)
    If was = Flat(book) Or (field = "Email" And was = LCase$(book)) Then
        Tell row, "Differences", label & ": " & OrBlank(Flat(book)) & " to " & said
        News = "news"
    Else
        Tell row, "Reason", label & " went out as " & OrBlank(was) & ", the book now has " & OrBlank(Flat(book)) & ", this sheet says " & said
        News = "clash"
    End If
End Function

' Whether two names share a word, as a corrected spelling or a new surname leaves one.
Private Function ShareWord(ByVal a As String, ByVal b As String) As Boolean
    Dim words As Collection, i As Long
    Set words = CB_Text.DifferentWords(a)
    For i = 1 To words.Count
        If InStr(" " & b & " ", " " & words.Item(i) & " ") > 0 Then ShareWord = True
    Next i
End Function

' Whether the row now names another person than the one it went out with.
Private Function IsOther(ByVal w As TMMap, ByVal n As TMMap) As Boolean
    Dim manMoved As Boolean, mailMoved As Boolean
    If Len(n.GetText("ManKey") & n.GetText("Email")) = 0 Then Exit Function
    If w.Item("Person") = 0 And Not w.Exists("Deleted") Then
        IsOther = True
        Exit Function
    End If
    manMoved = mHas.Exists("Contact") And n.GetText("ManKey") <> w.GetText("ManKey")
    mailMoved = mHas.Exists("Email") And n.GetText("Email") <> w.GetText("Email") And Len(n.GetText("Email")) > 0
    If Len(n.GetText("ManKey")) = 0 Then
        IsOther = mEmail And manMoved And mailMoved          ' another CC address, by nobody's name
    ElseIf manMoved And mailMoved Then
        IsOther = Not CB_Text.SamePerson(w.GetText("Contact"), n.GetText("Contact")) Or Len(w.GetText("ManKey")) = 0
    ElseIf manMoved And Len(w.GetText("ManKey")) > 0 Then
        IsOther = Not ShareWord(w.GetText("ManKey"), n.GetText("ManKey"))
    End If
End Function

Private Function BlankRow(ByVal store As Object, ByVal amicusId As Long, ByVal personId As Long, ByVal sheetRow As String) As TMMap
    Dim row As TMMap, a As TMMap
    Set a = store.Find("Amici", amicusId)
    Set row = CB_Schema.RowOf("SheetRow", sheetRow, "Kind", "amicus", "Name", a.GetText("AmicusName"), "Matched", a.GetText("AmicusName"))
    row.Add "AmicusKind", a.GetText("Kind")
    row.Add "AmicusID", CB_Schema.ShowId("Amici", amicusId)
    If personId > 0 Then row.Add "PersonID", CB_Schema.ShowId("People", personId)
    Set BlankRow = row
End Function

Private Function PersonName(ByVal p As TMMap) As String
    If p Is Nothing Then Exit Function
    PersonName = CB_Text.FullName(p)
    If Len(PersonName) = 0 Then PersonName = p.GetText("Email")
End Function

' Whether this is the first of the amicus's rows to say it.
Private Function FirstToSay(ByVal amicusId As Long, ByVal what As String) As Boolean
    FirstToSay = Not mSaid.Exists(amicusId & " " & what)
    mSaid.Add amicusId & " " & what, True
End Function

' Whether the sheet has something else in a cell than went out.
Private Function Typed(ByVal w As TMMap, ByVal n As TMMap, ByVal field As String) As Boolean
    If mHas.Exists(field) And mHad.Exists(field) Then Typed = Len(n.GetText(field)) > 0 And Flat(n.GetText(field)) <> Flat(w.GetText(field))
End Function

Private Sub PairRow(ByVal store As Object, ByVal rows As Collection, ByVal w As TMMap, ByVal n As TMMap)
    Dim id As Long, personId As Long, a As TMMap, p As TMMap, other As TMMap, l As TMMap, row As TMMap, going As String, clash As Boolean, swap As Boolean, tagRow As TMMap, text As String, onList As Boolean, extra As TMMap
    id = w.Item("Amicus")
    personId = w.Item("Person")
    Set a = store.Find("Amici", id)
    Set l = ListingOf(store, id)
    Set p = Nothing
    If personId > 0 Then Set p = store.Find("People", personId)
    onList = mPicks.Exists(CStr(id))
    Set row = BlankRow(store, id, personId, n.GetText("SheetRow"))
    Set tagRow = Nothing

    If IsOther(w, n) Then
        Set other = CB_Propose.FindPerson(store, id, n.GetText("Contact"), n.GetText("Email"))
        swap = True
        If Not other Is Nothing Then swap = Not (IsPicked(id, other.Item("PersonID")) And Not IsPicked(id, personId))
        If swap Then
            row.Add "Contact", n.GetText("Contact")
            row.Add "Role", n.GetText("Role")
            row.Add "Email", n.GetText("Email")
            row.Add "Phone", n.GetText("Phone")
            text = n.GetText("Contact")
            If Len(text) = 0 Then text = n.GetText("Email")
            If p Is Nothing Then
                Tell row, "Differences", text & " as the contact"
            Else
                Tell row, "Differences", text & " instead of " & PersonName(p)
                If ShareWord(w.GetText("ManKey"), n.GetText("ManKey")) Then Tell row, "Reason", "if this is the same person, type Update"
            End If
        End If
    ElseIf Not p Is Nothing Then
        If News(row, "Contact", "Contact", w, n, CB_Text.FullName(p)) = "clash" Then clash = True
        If News(row, "Role", "Role", w, n, p.GetText("Title")) = "clash" Then clash = True
        If News(row, "Email", "Email", w, n, p.GetText("Email")) = "clash" Then clash = True
        If News(row, "Phone", "Phone", w, n, p.GetText("Phone")) = "clash" Then clash = True
    ElseIf w.Exists("Deleted") Then
        If Typed(w, n, "Contact") Or Typed(w, n, "Role") Or Typed(w, n, "Email") Or Typed(w, n, "Phone") Then
            text = w.GetText("Contact")
            If Len(text) = 0 Then text = w.GetText("Email")
            Tell row, "Reason", text & " was deleted from the book, so what this row says about them isn't used"
        End If
    End If
    If FirstToSay(id, "name " & n.GetText("Name")) Then
        If News(row, "Organization", "Name", w, n, a.GetText("AmicusName")) = "clash" Then clash = True
    End If
    If FirstToSay(id, "website " & n.GetText("Website")) Then
        If News(row, "Website", "Website", w, n, a.GetText("Website")) = "clash" Then clash = True
    End If
    If CompareCategory(store, row, w, n, id, tagRow) Then clash = True
    CompareFiling store, row, w, n, id
    If CompareStatus(store, row, w, n, l) Then clash = True
    CompareNotes row, w, n, l

    going = GoingBy(store, w, n)
    If Len(going) > 0 Then
        If mMarks.Item(CStr(id)) = 0 Then
            If FirstToSay(id, "going") Then
                going = going & ": type Take off or Keep"
            Else
                going = ""
            End If
        Else
            going = going & ": type Take off, Drop for this contact alone, or Keep"
        End If
    End If
    If Len(going) > 0 Then
        If Len(row.GetText("Differences")) > 0 Then going = going & ", or " & IIf(swap, "Swap", "Update") & " to take its changes"
        If Not Early(l) Then going = going & "; already contacted on this case"
        Tell row, "Reason", going
        row.Add "Action", "Decide"
    ElseIf clash Then
        Tell row, "Reason", "type Update to save this row's cells as they stand, or Keep"
        row.Add "Action", "Decide"
    ElseIf swap Then
        row.Add "Action", "Swap"
    ElseIf Len(row.GetText("Differences")) > 0 Then
        row.Add "Action", "Update"
    ElseIf Len(row.GetText("Notes") & row.GetText("Reason")) > 0 Then
        row.Add "Action", "Note"
    End If
    If Len(row.GetText("Action")) > 0 Then
        If Not onList Then Tell row, "Reason", "it is off this case's list now, and stays off"
        rows.Add row
    End If
    If Not tagRow Is Nothing Then rows.Add tagRow

    If mHas.Exists("Use") And mHad.Exists("Use") And onList And Not swap And Not p Is Nothing Then
        If Len(n.GetText("Use")) = 0 And Len(w.GetText("Use")) > 0 And IsPicked(id, personId) Then
            rows.Add DropRow(store, id, p, n.GetText("SheetRow"))
        ElseIf Len(n.GetText("Use")) > 0 And Len(w.GetText("Use")) = 0 And Not IsPicked(id, personId) Then
            Set extra = BlankRow(store, id, personId, n.GetText("SheetRow"))
            extra.Add "Action", "Use"
            extra.Add "Contact", PersonName(p)
            extra.Add "Differences", PersonName(p) & " will be used on this case"
            rows.Add extra
        End If
    End If
End Sub

Private Function DropRow(ByVal store As Object, ByVal id As Long, ByVal p As TMMap, ByVal sheetRow As String) As TMMap
    Dim row As TMMap
    Set row = BlankRow(store, id, p.Item("PersonID"), sheetRow)
    row.Add "Action", "Drop"
    row.Add "Contact", PersonName(p)
    row.Add "Differences", PersonName(p) & " won't be used on this case"
    Set DropRow = row
End Function

' True for a clash.
Private Function CompareCategory(ByVal store As Object, ByVal row As TMMap, ByVal w As TMMap, ByVal n As TMMap, ByVal id As Long, ByRef tagRow As TMMap) As Boolean
    Dim was As String, said As String, book As String, tags As String
    If Not mHeads Then Exit Function
    was = w.GetText("Category")
    said = n.GetText("Category")
    book = was
    If mTitles.Exists(CStr(id)) Then book = mTitles.GetText(CStr(id))
    If CB_Text.PlainWords(said) = CB_Text.PlainWords(was) Or CB_Text.PlainWords(said) = CB_Text.PlainWords(book) Then Exit Function
    If Not FirstToSay(id, "category " & CB_Text.PlainWords(said)) Then Exit Function
    If Len(said) = 0 Then
        Tell row, "Reason", "it stands under no sub-header now; the book keeps " & book
        Exit Function
    End If
    row.Add "Category", said
    If CB_Text.PlainWords(was) = CB_Text.PlainWords(book) Then
        Tell row, "Differences", "Sub-header: " & was & " to " & said
    Else
        Tell row, "Reason", "Sub-header went out as " & was & ", the book now has " & book & ", this sheet says " & said
        CompareCategory = True
    End If
    tags = MissingTags(store, id, said)
    If Len(tags) > 0 Then
        Set tagRow = BlankRow(store, id, 0, n.GetText("SheetRow"))
        tagRow.Add "Action", "Add tag"
        tagRow.Add "Category", tags
        tagRow.Add "Differences", "Tag: " & tags
        tagRow.Add "Reason", "goes with the new sub-header; Keep leaves the tags as they are"
    End If
End Function

' The names of the tags a category label stands for that the amicus doesn't have.
Private Function MissingTags(ByVal store As Object, ByVal amicusId As Long, ByVal label As String) As String
    Dim all As Collection, i As Long, names As TMMap, ids As String, found As Boolean, have As String, list As Collection, out As String, one As String
    Set names = New TMMap
    Set all = store.Rows("Tags")
    For i = 1 To all.Count
        names.Add all.Item(i).GetText("TagID"), all.Item(i).GetText("TagName")
    Next i
    Set all = store.Rows("CategoryMap")
    For i = 1 To all.Count
        If CB_Text.PlainWords(all.Item(i).GetText("Label")) = CB_Text.PlainWords(label) Then
            If CB_Schema.IsYes(all.Item(i).GetText("IgnoreLabel")) Then Exit Function
            ids = all.Item(i).GetText("TagIDs")
            found = True
        End If
    Next i
    If found Then
        Set list = CB_Import.Parts(CB_Propose.TagNames(names, ids))
    Else
        Set list = CB_Import.Parts(CB_Propose.ClosestTag(names, label))
    End If
    have = ";"
    Set all = store.RowsWith("AmicusTags", "AmicusID", amicusId)
    For i = 1 To all.Count
        have = have & LCase$(names.GetText(all.Item(i).GetText("TagID"))) & ";"
    Next i
    For i = 1 To list.Count
        one = list.Item(i)
        If InStr(have, ";" & LCase$(one) & ";") = 0 Then
            If Len(out) > 0 Then out = out & "; "
            out = out & one
        End If
    Next i
    MissingTags = out
End Function

' Whether the book already has the amicus filing or signing on in this case.
Private Function HasFiled(ByVal store As Object, ByVal amicusId As Long, ByVal caseText As String) As Boolean
    Dim caseId As Long, l As TMMap
    caseId = CB_Cases.FindCase(store, caseText)
    If caseId = 0 Then Exit Function
    HasFiled = Not CB_Apply.FindListing(store, caseId, amicusId, "Filed amicus brief") Is Nothing
    Set l = CB_Apply.FindListing(store, caseId, amicusId, "Listed by us")
    If Not l Is Nothing Then HasFiled = HasFiled Or l.GetText("Outcome") = "Signed"
End Function

Private Sub CompareFiling(ByVal store As Object, ByVal row As TMMap, ByVal w As TMMap, ByVal n As TMMap, ByVal id As Long)
    Dim fresh As Collection, before As Collection, i As Long, unread As String, oldUnread As String, wasText As String, saidText As String
    If Not mHas.Exists("Filing") Or n.GetText("Filing") = w.GetText("Filing") Then Exit Sub
    saidText = CB_Cases.CasesIn(n.GetText("Filing"), unread)
    wasText = CB_Cases.CasesIn(w.GetText("Filing"), oldUnread)
    Set fresh = CB_Import.Parts(saidText)
    Set before = CB_Import.Parts(wasText)
    For i = 1 To fresh.Count
        If InStr("; " & LCase$(wasText) & ";", "; " & LCase$(fresh.Item(i)) & ";") = 0 Then
            If Not HasFiled(store, id, fresh.Item(i)) And FirstToSay(id, "case " & LCase$(fresh.Item(i))) Then
                Tell row, "PastCases", fresh.Item(i)
                Tell row, "Differences", "Past case: " & fresh.Item(i)
            End If
        End If
    Next i
    For i = 1 To before.Count
        If InStr("; " & LCase$(saidText) & ";", "; " & LCase$(before.Item(i)) & ";") = 0 Then Tell row, "Reason", before.Item(i) & " was removed from Filing; the book keeps it"
    Next i
    If Len(unread) > 0 And unread <> oldUnread Then Tell row, "Reason", "not read as a past case: """ & unread & """"
End Sub

' True for a clash. Before outreach only the book's own words for an outcome count as one: an
' attorney's "Yes" means the amicus is fine to contact.
Private Function CompareStatus(ByVal store As Object, ByVal row As TMMap, ByVal w As TMMap, ByVal n As TMMap, ByVal l As TMMap) As Boolean
    Dim was As String, said As String, outcome As String, book As String
    was = w.GetText("Status")
    said = n.GetText("Status")
    If l Is Nothing Or Not mHas.Exists("Status") Or said = was Then Exit Function
    If Len(said) = 0 Then
        If FirstToSay(l.Item("AmicusID"), "no status") Then Tell row, "Reason", "Status was cleared on the sheet; the book keeps " & l.GetText("Outcome")
        Exit Function
    End If
    If Len(GoingBy(store, w, n)) > 0 And n.GetText("Struck") = "" Then Exit Function
    book = l.GetText("Outcome")
    outcome = OutcomeOf(store, said, Early(l))
    If Not FirstToSay(l.Item("AmicusID"), "status " & said) Then Exit Function
    If Len(outcome) = 0 Then
        Tell row, "Notes", "Status as written: " & said
    ElseIf outcome <> book Then
        row.Add "Outcome", outcome
        If Len(was) > 0 And was <> book Then
            Tell row, "Reason", "Status went out as " & was & ", the book now has " & book & ", this sheet says " & said
            CompareStatus = True
        Else
            Tell row, "Differences", "Status: " & outcome
            If LCase$(outcome) <> LCase$(said) Then Tell row, "Notes", "Status as written: " & said
        End If
    End If
End Function

' The outcome a status stands for, or "".
Private Function OutcomeOf(ByVal store As Object, ByVal status As String, ByVal isEarly As Boolean) As String
    Dim one As TMMap
    If CB_Merge.OutcomeRank(CB_Lists.ProperOutcome(status)) > 0 Then
        OutcomeOf = CB_Lists.ProperOutcome(status)
    ElseIf Not isEarly Then
        Set one = CB_Schema.RowOf("Status", status, "Notes", "", "Reason", "")
        CB_Propose.ReadStatus store, one
        If InStr(one.GetText("Reason"), "isn't in the Status map") = 0 Then OutcomeOf = one.GetText("Outcome")
    End If
End Function

Private Sub CompareNotes(ByVal row As TMMap, ByVal w As TMMap, ByVal n As TMMap, ByVal l As TMMap)
    Dim said As String, was As String, mails As Collection, i As Long, have As String
    was = w.GetText("Notes")
    said = n.GetText("Notes")
    If said = was Then said = ""
    If Len(was) > 0 And Left$(said, Len(was)) = was Then said = Trim$(Mid$(said, Len(was) + 1))
    If Left$(said, 1) = ";" Then said = Trim$(Mid$(said, 2))
    Tell row, "Notes", said
    Set mails = CB_Text.EmailsIn(n.GetText("ExtraEmails"))
    For i = 1 To mails.Count
        If InStr(LCase$(n.GetText("Notes") & w.GetText("ExtraEmails")), mails.Item(i)) = 0 Then Tell row, "Notes", "Also on the row: " & mails.Item(i)
    Next i
    If Len(n.GetText("Comment")) > 0 Then
        If FirstToSay(w.Item("Amicus"), "comment " & n.GetText("SheetRow")) Then Tell row, "Notes", "Comment on " & n.GetText("Comment")
    End If
    If Not l Is Nothing Then have = l.GetText("Notes")
    If Len(row.GetText("Notes")) > 0 And InStr(have, row.GetText("Notes")) > 0 Then row.Add "Notes", ""
End Sub

' ---------------------------------------------------------------- added and deleted rows

' The added rows and the sub-headers they need, by their number among the returned rows, as an
' import would propose them.
Private Function AddedRows(ByVal store As Object, ByVal back As Collection, ByVal pair As Variant, ByVal out As TMMap) As TMMap
    Dim kept As TMMap, given As Collection, i As Long, row As TMMap, proposal As TMMap, gone As TMMap, lead As String, wanted As TMMap, id As Long, found As Boolean
    Set kept = New TMMap
    Set given = New Collection
    For i = 1 To back.Count
        Set row = back.Item(i)
        If row.GetText("Kind") = "category" Then
            If mHeads Then given.Add row
        ElseIf pair(i) = 0 Then
            id = CB_Schema.ReadId("Amici", row.GetText("AmicusID"))
            If id > 0 Then
                If store.Find("Amici", id) Is Nothing Then row.Add "Deleted", CB_Schema.ShowId("Amici", id)
            End If
            row.Add "AmicusID", ""
            row.Add "PersonID", ""
            row.Add "Said", row.GetText("Status")
            row.Add "Status", ""
            If Not mHeads Then row.Add "Category", ""
            given.Add row
            found = True
        End If
    Next i
    Set AddedRows = kept
    If Not found Then Exit Function
    Set proposal = CB_Propose.Propose(store, given, mCase)
    Set gone = New TMMap
    Set wanted = New TMMap
    For i = 1 To back.Count
        Set row = back.Item(i)
        If pair(i) = 0 And row.GetText("Kind") <> "category" Then
            If row.Exists("Deleted") And (row.GetText("Action") = "New" Or row.GetText("Action") = "Decide") Then
                row.Add "Action", "Skip"
                row.Add "Reason", row.GetText("Deleted") & " was deleted from the book. To add it again, type New"
            End If
            lead = ""
            If Left$(row.GetText("Action"), 9) = "With row " Then lead = Mid$(row.GetText("Action"), 10)
            If Len(lead) > 0 And gone.Exists(lead) Then
                row.Add "Action", gone.GetText(lead)             ' the row it went with isn't used
                gone.Add lead, "With row " & row.GetText("SheetRow")
                lead = ""
            End If
            id = LeadOf(given, row)
            FinishAdded store, row, id
            If row.GetText("Struck") = "all" Then
                If Len(lead) = 0 And Not gone.Exists(row.GetText("SheetRow")) Then gone.Add row.GetText("SheetRow"), row.GetText("Action")
            ElseIf IsKnownAlready(store, row, id) Then
                If Len(lead) = 0 Then gone.Add row.GetText("SheetRow"), row.GetText("Action")
            Else
                kept.Add CStr(i), row
                wanted.Add CB_Text.PlainWords(row.GetText("Category")), True
            End If
        End If
    Next i
    For i = 1 To back.Count
        If back.Item(i).GetText("Kind") = "category" And mHeads Then
            If wanted.Exists(CB_Text.PlainWords(back.Item(i).GetText("Name"))) Then kept.Add CStr(i), back.Item(i)
        End If
    Next i
    If kept.Count > 0 Then out.Add "Categories", WantedOnly(proposal.Item("Categories"), wanted)
End Function

Private Function WantedOnly(ByVal categories As Collection, ByVal wanted As TMMap) As Collection
    Dim out As Collection, i As Long
    Set out = New Collection
    For i = 1 To categories.Count
        If wanted.Exists(CB_Text.PlainWords(categories.Item(i).GetText("Label"))) Then out.Add categories.Item(i)
    Next i
    Set WantedOnly = out
End Function

' The amicus an added row belongs to, its own or that of the row it goes with; 0 when not settled.
Private Function LeadOf(ByVal given As Collection, ByVal row As TMMap) As Long
    Dim i As Long, action As String, lead As String
    action = row.GetText("Action")
    If Left$(action, 9) = "With row " Then
        lead = Mid$(action, 10)
        action = ""
        For i = given.Count To 1 Step -1
            If given.Item(i).GetText("SheetRow") = lead And Left$(given.Item(i).GetText("Action"), 9) <> "With row " Then action = given.Item(i).GetText("Action")
        Next i
    End If
    If Left$(action, 6) = "Match " Then LeadOf = CB_Propose.ActionId(action)
End Function

Private Sub FinishAdded(ByVal store As Object, ByVal row As TMMap, ByVal id As Long)
    Dim outcome As String, said As String, l As TMMap
    Set l = Nothing
    If id > 0 Then Set l = ListingOf(store, id)
    row.Add "Reason", Replace(row.GetText("Reason"), "already on this case, so its outcome is updated", "already on this list; this adds the contact")
    said = row.GetText("Said")
    row.Add "Outcome", ""
    If Len(said) > 0 Then
        outcome = OutcomeOf(store, said, Early(l))
        row.Add "Outcome", outcome
        If LCase$(outcome) <> LCase$(said) Then Tell row, "Notes", "Status as written: " & said
    End If
    If row.GetText("Struck") = "part" Then
        Tell row, "Reason", "partly struck through"
        row.Add "Action", "Decide"
    End If
    If Len(row.GetText("Comment")) > 0 Then Tell row, "Notes", "Comment on " & row.GetText("Comment")
End Sub

' An added row that says nothing the book and the list don't have, such as a row pasted twice or a
' sheet brought back again.
Private Function IsKnownAlready(ByVal store As Object, ByVal row As TMMap, ByVal id As Long) As Boolean
    Dim p As TMMap, l As TMMap, i As Long, names As Collection
    If id = 0 Or row.GetText("Action") = "Decide" Then Exit Function
    If Not mPicks.Exists(CStr(id)) Or Len(row.GetText("Differences")) > 0 Then Exit Function
    If Len(row.GetText("Contact") & row.GetText("Email")) > 0 Then
        Set p = CB_Propose.FindPerson(store, id, row.GetText("Contact"), row.GetText("Email"))
        If p Is Nothing Then Exit Function
        If Not IsPicked(id, p.Item("PersonID")) Then Exit Function
    End If
    Set l = ListingOf(store, id)
    If Len(row.GetText("Outcome")) > 0 And row.GetText("Outcome") <> l.GetText("Outcome") Then Exit Function
    If Len(row.GetText("Notes")) > 0 And InStr(l.GetText("Notes"), row.GetText("Notes")) = 0 Then Exit Function
    Set names = CB_Import.Parts(row.GetText("PastCases"))
    For i = 1 To names.Count
        If Not HasFiled(store, id, names.Item(i)) Then Exit Function
    Next i
    IsKnownAlready = True
End Function

' Recorded rows that didn't come back: seen holds the amici that still have a row.
Private Sub DeletedRows(ByVal store As Object, ByVal rows As Collection, ByVal went As Collection, ByVal pair As Variant, ByVal seen As TMMap)
    Dim used As TMMap, i As Long, w As TMMap, id As Long, row As TMMap, wasUsed As Boolean
    Set used = New TMMap
    For i = 1 To UBound(pair)
        used.Add CStr(pair(i)), True
    Next i
    For i = 1 To went.Count
        Set w = went.Item(i)
        id = w.Item("Amicus")
        If Not used.Exists(CStr(i)) And mPicks.Exists(CStr(id)) Then
            If Not seen.Exists(CStr(id)) Then
                If FirstToSay(id, "deleted") Then
                    Set row = BlankRow(store, id, 0, "")
                    row.Add "Action", "Take off"
                    row.Add "Reason", "its row was deleted"
                    If Not Early(ListingOf(store, id)) Then
                        row.Add "Action", "Decide"
                        row.Add "Reason", "its row was deleted, but it was already contacted on this case: type Take off or Keep"
                    End If
                    rows.Add row
                End If
            Else
                wasUsed = Not mHad.Exists("Use") Or Len(w.GetText("Use")) > 0
                If wasUsed And IsPicked(id, w.Item("Person")) And FirstToSay(id, "drop " & w.GetText("Person")) Then rows.Add DropRow(store, id, store.Find("People", w.Item("Person")), "")
            End If
        End If
    Next i
End Sub
