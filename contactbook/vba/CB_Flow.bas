Attribute VB_Name = "CB_Flow"
' What each button does, from grid to grid, with no questions or sheets, so the whole path
' can be tested. CB_Main puts these on screen.
Option Explicit

Private Const STAMP_START As String = "Sheet made for "
Private Const LIST_MARK As String = ", list "

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Flow", text
End Sub

' The case for an ID or a name; a name the book doesn't have gives 0.
Public Function CaseFor(ByVal store As Object, ByVal text As String) As Long
    Dim id As Long
    id = CB_Schema.ReadId("Cases", text)
    If id > 0 Then
        If Not store.Find("Cases", id) Is Nothing Then CaseFor = id
    End If
    If CaseFor = 0 Then CaseFor = CB_Cases.FindCase(store, text)
End Function

' What a sheet is made for: the book, the case ("" when the sheet isn't about one), and for the
' List sheet CB_Lists.ListMark. CB_Screens writes it as an extra heading, so a sheet left over from
' another book or case, or from before the list changed, can't be applied.
Public Function StampText(ByVal bookPath As String, ByVal caseId As String, Optional ByVal mark As String = "") As String
    StampText = STAMP_START & bookPath
    If Len(caseId) > 0 Then StampText = StampText & ", " & caseId
    If Len(mark) > 0 Then StampText = StampText & LIST_MARK & mark
End Function

Private Function WithoutMark(ByVal stamp As String) As String
    WithoutMark = stamp
    If InStr(stamp, LIST_MARK) > 0 Then WithoutMark = Left$(stamp, InStr(stamp, LIST_MARK) - 1)
End Function

Private Function StampOn(ByVal g As CBGrid) As String
    Dim c As Long
    For c = 1 To g.ColCount()
        If Left$(g.Text(1, c), Len(STAMP_START)) = STAMP_START Then StampOn = g.Text(1, c)
    Next c
End Function

' True when the sheet was made for the mark's book and case, whatever has changed since.
Public Function IsFor(ByVal g As CBGrid, ByVal mark As String) As Boolean
    IsFor = (WithoutMark(StampOn(g)) = WithoutMark(mark))
End Function

' What is written on a sheet, without its stamp, as a short number that shows whether it changed.
Public Function SheetSum(ByVal g As CBGrid) As String
    Dim r As Long, c As Long, h As Long
    h = 7
    For r = 1 To g.RowCount()
        For c = 1 To g.ColCount()
            If Len(g.Text(r, c)) > 0 And Not (r = 1 And Left$(g.Text(r, c), Len(STAMP_START)) = STAMP_START) Then
                h = CB_Text.Checksum(r & "|" & c & "|" & g.Text(r, c) & "|", h)
            End If
        Next c
    Next r
    SheetSum = CStr(h)
End Function

Public Sub CheckStamp(ByVal g As CBGrid, ByVal mark As String, ByVal sheetName As String)
    Dim found As String
    found = StampOn(g)
    If Len(found) = 0 Then Fail "The " & sheetName & " sheet is empty or has lost its headings. Make it again with its button."
    If WithoutMark(found) <> WithoutMark(mark) Then
        Fail "The " & sheetName & " sheet was made for " & Mid$(WithoutMark(found), Len(STAMP_START) + 1) & ", not for " & Mid$(WithoutMark(mark), Len(STAMP_START) + 1) & _
             ". Nothing was changed. Make it again with its button."
    End If
    If found <> mark Then Fail "The list changed after this sheet was made. Nothing was saved. Press Show list to get it as it is now."
End Sub

Public Function AddCase(ByVal store As Object, ByVal name As String, ByVal briefDue As String) As Long
    Dim row As TMMap, c As TMMap
    Set c = CB_Cases.ReadCase(name)
    Set row = CB_Schema.RowOf("ShortName", c.GetText("CaseName"), "Kind", "Outreach", "BriefDue", Trim$(briefDue))
    row.Add "Court", c.GetText("Court")
    row.Add "Decided", c.GetText("Year")
    If Len(row.GetText("BriefDue")) > 0 And Not IsDate(row.GetText("BriefDue")) Then
        Fail "The brief due date must be a date such as 2026-06-01, not """ & row.GetText("BriefDue") & """. Nothing was saved."
    End If
    CB_Edit.TidyDate row, "BriefDue"
    AddCase = store.Insert("Cases", row)
End Function

Public Function CaseText(ByVal store As Object, ByVal caseId As Long) As String
    CaseText = CB_Schema.ShowId("Cases", caseId) & " " & CB_Cases.ShowCase(store.Find("Cases", caseId))
End Function

' ---------------------------------------------------------------- import

' Two grids: Review and Categories.
Public Function StartImport(ByVal store As Object, ByVal sheet As CBGrid, ByVal caseId As Long, ByVal fields As Variant) As TMMap
    Dim p As TMMap, out As TMMap
    Set p = CB_Propose.Propose(store, CB_Import.ReadRowsAs(store, sheet, fields), caseId)
    Set out = New TMMap
    out.Add "Review", CB_Apply.ReviewGrid(p)
    out.Add "Categories", CB_Apply.CategoryGrid(p)
    Set StartImport = out
End Function

' Compares a sheet that came back with the copy that went out. back is what CB_Excel.ReadReturned
' gave, answers the questions already answered yes. Question and QuestionId when it has to ask
' first, else Review, Categories, Count and Summary.
Public Function BringBack(ByVal store As Object, ByVal back As TMMap, ByVal fileName As String, ByVal caseId As Long, ByVal answers As TMMap) As TMMap
    Dim g As CBGrid, sheet As TMMap, found As TMMap, out As TMMap
    Set g = back.Item("Grid")
    Set sheet = CB_Compare.SheetFor(store, g, fileName, caseId, back.GetText("Kind"))
    Set found = CB_Compare.CompareSheet(store, g, sheet, caseId, answers, back.GetText("Kind"))
    Set out = CB_Schema.RowOf("Question", found.GetText("Question"), "QuestionId", found.GetText("QuestionId"), "Summary", found.GetText("Summary"))
    If Len(found.GetText("Question")) = 0 Then
        out.Add "Count", found.Item("Rows").Count
        out.Add "Review", CB_Apply.ReviewGrid(found)
        out.Add "Categories", CB_Apply.CategoryGrid(found)
    End If
    Set BringBack = out
End Function

' Saves what the Review sheet says: an import, or the changes of a sheet that came back. added is the
' date for new entries, "" for today.
Public Function ApplyReview(ByVal store As Object, ByVal review As CBGrid, ByVal categories As CBGrid, ByVal caseId As Long, ByVal sourceFile As String, ByVal isReturn As Boolean, ByVal added As String) As String
    Dim reviewed As TMMap
    Set reviewed = CB_Apply.ReadReview(review, categories)
    If reviewed.Item("Rows").Count = 0 Then Fail "The Review sheet is empty. Press " & IIf(isReturn, "Bring back a sheet", "Import a sheet") & " first."
    If Len(added) > 0 Then reviewed.Add "Added", added
    If isReturn Then
        ApplyReview = CB_Changes.Apply(store, reviewed, caseId, sourceFile)
    Else
        ApplyReview = CB_Apply.Apply(store, reviewed, caseId, sourceFile)
    End If
End Function

' ---------------------------------------------------------------- duplicates

Public Function DuplicatesGrid(ByVal store As Object) As CBGrid
    Dim g As CBGrid, all As Collection, i As Long, r As TMMap
    Set g = New CBGrid
    g.Init 7
    g.AddRow Array("ID 1", "Name 1", "ID 2", "Name 2", "Why", "Likeness", "Merged into")
    Set all = CB_Merge.FindDuplicates(store)
    For i = 1 To all.Count
        Set r = all.Item(i)
        g.AddRow Array(CB_Schema.ShowId("Amici", r.Item("AmicusID1")), r.GetText("Name1"), CB_Schema.ShowId("Amici", r.Item("AmicusID2")), r.GetText("Name2"), _
                       r.GetText("Reason"), IIf(r.Item("Score") > 0, r.GetText("Score"), ""), "")
    Next i
    Set all = CB_Merge.FindDuplicatePeople(store)
    For i = 1 To all.Count
        Set r = all.Item(i)
        g.AddRow Array(CB_Schema.ShowId("People", r.Item("PersonID1")), PersonCell(store, r.Item("PersonID1")), CB_Schema.ShowId("People", r.Item("PersonID2")), PersonCell(store, r.Item("PersonID2")), _
                       r.GetText("Reason") & ", at " & store.Find("Amici", r.Item("AmicusID")).GetText("AmicusName"), "", "")
    Next i
    Set DuplicatesGrid = g
End Function

Private Function PersonCell(ByVal store As Object, ByVal id As Long) As String
    Dim p As TMMap
    Set p = store.Find("People", id)
    PersonCell = Trim$(CB_Text.FullName(p) & " " & p.GetText("Email"))
End Function

Private Function SameNow(ByVal store As Object, ByVal table As String, ByVal a As Long, ByVal b As Long) As Boolean
    If table = "People" Then
        SameNow = (CB_People.Survivor(store, a) = CB_People.Survivor(store, b))
    Else
        SameNow = (CB_Merge.Survivor(store, a) = CB_Merge.Survivor(store, b))
    End If
End Function

' "Merged into" holds the ID to keep (one of the pair), "Not the same", or nothing.
Public Function ApplyDuplicates(ByVal store As Object, ByVal g As CBGrid) As String
    Dim r As Long, choice As String, merges As Collection, table As String, a As Long, b As Long, keep As Long, row As TMMap
    Set merges = New Collection
    For r = 2 To g.RowCount()
        choice = g.Under(r, "Merged into")
        If Len(choice) > 0 Then
            table = "Amici"
            If Left$(UCase$(g.Under(r, "ID 1")), 1) = "P" Then table = "People"
            a = CB_Schema.ReadId(table, g.Under(r, "ID 1"))
            b = CB_Schema.ReadId(table, g.Under(r, "ID 2"))
            If a = 0 Or b = 0 Then Fail "Duplicates row " & r & ": the IDs aren't readable. Find duplicates again."
            Set row = New TMMap
            If CB_Text.PlainWords(choice) = "not the same" Then
                If table = "People" Then Fail "Duplicates row " & r & ": leave people who aren't the same blank."
                row.Add "Kind", "not same"
                row.Add "FromID", a
                row.Add "IntoID", b
            Else
                keep = CB_Schema.ReadId(table, choice)
                If keep = 0 Or (keep <> a And keep <> b) Then
                    Fail "Duplicates row " & r & ": Merged into must be " & g.Under(r, "ID 1") & " or " & g.Under(r, "ID 2") & " (the one to keep), or Not the same."
                End If
                row.Add "Kind", table
                row.Add "FromID", IIf(keep = a, b, a)
                row.Add "IntoID", keep
            End If
            ' Two that were made one since, with the buttons or a row above, need nothing more, nor
            ' does a pair one of which was deleted.
            If Not store.Find(table, a) Is Nothing And Not store.Find(table, b) Is Nothing Then
                If row.GetText("Kind") = "not same" Or Not SameNow(store, table, a, b) Then merges.Add row
            End If
        End If
    Next r
    ApplyDuplicates = CB_Merge.ApplyMerges(store, merges)
End Function

' ---------------------------------------------------------------- lists

' The case's saved rules, with the rules you can use beside them.
Public Function RulesGrid(ByVal store As Object, ByVal caseId As Long) As CBGrid
    Dim g As CBGrid, all As Collection, i As Long, help As Variant, examples As Variant, most As Long, a As String, b As String
    help = Split(CB_Lists.RULE_KINDS, "|")
    examples = Array("First Amendment; Press (any of them)", "Non-profit; Press (every one of them)", "A10023; A10044", "Signed, in cases tagged Privacy", "Corporation", "A10044")
    Set all = store.RowsWith("ListRules", "CaseID", caseId)
    most = all.Count
    If most < UBound(help) + 1 Then most = UBound(help) + 1
    Set g = New CBGrid
    g.Init 5
    g.AddRow Array("Rule", "Value", "", "Rules you can use", "Example value")
    For i = 1 To most
        a = ""
        b = ""
        If i <= all.Count Then
            a = all.Item(i).GetText("RuleKind")
            b = all.Item(i).GetText("RuleValue")
        End If
        If i <= UBound(help) + 1 Then
            g.AddRow Array(a, b, "", help(i - 1), examples(i - 1))
        Else
            g.AddRow Array(a, b)
        End If
    Next i
    Set RulesGrid = g
End Function

' Builds the list from the Rules sheet, then keeps the rules for the case. Rows, LeftOut and the
' List grid.
Public Function BuildFromRules(ByVal store As Object, ByVal rulesSheet As CBGrid, ByVal caseId As Long) As TMMap
    Dim rules As Collection, r As Long, list As TMMap, old As Collection, i As Long, row As TMMap, failure As String
    Set rules = New Collection
    For r = 2 To rulesSheet.RowCount()
        If Len(rulesSheet.Under(r, "Rule") & rulesSheet.Under(r, "Value")) > 0 Then
            rules.Add CB_Schema.RowOf("RuleKind", rulesSheet.Under(r, "Rule"), "RuleValue", rulesSheet.Under(r, "Value"))
        End If
    Next r
    Set list = CB_Lists.BuildList(store, rules, caseId)
    store.BeginChange
    On Error GoTo Failed
    Set old = store.RowsWith("ListRules", "CaseID", caseId)
    For i = 1 To old.Count
        store.Remove "ListRules", old.Item(i).Item("RuleID")
    Next i
    For i = 1 To rules.Count
        Set row = rules.Item(i)
        row.Add "CaseID", caseId
        row.Add "RuleOrder", i
        store.Insert "ListRules", row
    Next i
    store.CommitChange
    list.Add "List", CB_Lists.ListGrid(list)
    Set BuildFromRules = list
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure
End Function

' How the list came out, in words.
Public Function ListSummary(ByVal list As TMMap) As String
    Dim i As Long, unpicked As Long, rows As Collection, lines As Collection
    Set rows = list.Item("Rows")
    For i = 1 To rows.Count
        If rows.Item(i).Item("Ticked").Count = 0 Then unpicked = unpicked + 1
    Next i
    ListSummary = rows.Count & IIf(rows.Count = 1, " amicus", " amici") & " on the list."
    If unpicked > 0 Then ListSummary = ListSummary & vbLf & unpicked & " with nobody picked (see Flags)."
    Set lines = list.Item("LeftOut")
    For i = 1 To lines.Count
        ListSummary = ListSummary & vbLf & "Left out, " & lines.Item(i)
    Next i
End Function

' One amicus onto the case's list, from the Find or edit window. Says what happened.
Public Function AddToCase(ByVal store As Object, ByVal amicusId As Long, ByVal caseId As Long) As String
    Dim a As TMMap, l As TMMap, name As String, failure As String, saved As Collection, i As Long, people As Long
    Set a = store.Find("Amici", amicusId)
    name = CB_Schema.ShowId("Amici", amicusId) & " " & a.GetText("AmicusName")
    If a.GetText("Status") <> "Active" And Len(a.GetText("Status")) > 0 Then
        AddToCase = name & " is marked " & a.GetText("Status") & IIf(Len(a.GetText("DncReason")) > 0, " (" & a.GetText("DncReason") & ")", "") & ", so it wasn't added."
        Exit Function
    End If
    Set l = CB_Apply.FindListing(store, caseId, amicusId, "Listed by us")
    If Not l Is Nothing Then
        If Not CB_Lists.IsOff(l) Then
            AddToCase = CB_Schema.ShowId("Amici", amicusId) & " is already on the list of " & CaseText(store, caseId) & "."
            Exit Function
        End If
    End If
    store.BeginChange
    On Error GoTo Failed
    CB_Lists.PutListing store, caseId, amicusId, CB_Schema.RowOf("OnList", "yes")
    CB_Schema.LogChange store, "list", CB_Schema.ShowId("Cases", caseId) & " " & CB_Schema.ShowId("Amici", amicusId), "", "added"
    store.CommitChange
    On Error GoTo 0
    AddToCase = "Added " & name & " to " & CaseText(store, caseId) & "."
    Set saved = CB_Lists.SavedList(store, caseId)
    For i = 1 To saved.Count
        If saved.Item(i).Item("Amicus").Item("AmicusID") = amicusId Then people = saved.Item(i).Item("People").Count
    Next i
    If people = 0 Then AddToCase = AddToCase & " " & NoContact(store, amicusId)
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure
End Function

Private Function NoContact(ByVal store As Object, ByVal amicusId As Long) As String
    Dim all As Collection, i As Long
    NoContact = "It has no contact who can be written to yet."
    Set all = store.RowsWith("People", "AmicusID", amicusId)
    For i = 1 To all.Count
        If Len(CB_Lists.WhyNot(all.Item(i), "warn")) = 0 Then NoContact = "Pick its contact on the List sheet (press Show list)."
    Next i
End Function

' Who can be marked Contacted now that the emails have gone out: the ones whose email was
' generated, and the ones on the case's latest email sheet that are still Listed. Ids and Question.
Public Function MarkSent(ByVal store As Object, ByVal caseId As Long) As TMMap
    Dim out As TMMap, ids As Collection, saved As Collection, i As Long, sheet As TMMap, onSheet As TMMap, rows As Collection, e As TMMap, fromSheet As Boolean
    Set onSheet = New TMMap
    Set sheet = CB_Sheets.Latest(store, caseId, "email")
    If Not sheet Is Nothing Then
        Set rows = CB_Sheets.RowsOf(store, sheet.Item("SheetID"))
        For i = 1 To rows.Count
            onSheet.Add rows.Item(i).GetText("AmicusID"), True
        Next i
    End If
    Set ids = New Collection
    Set saved = CB_Lists.SavedList(store, caseId)
    For i = 1 To saved.Count
        Set e = saved.Item(i)
        If e.GetText("Outcome") = "Drafted" Then
            ids.Add e.Item("Amicus").Item("AmicusID")
        ElseIf e.GetText("Outcome") = "Listed" And e.Item("People").Count > 0 And onSheet.Exists(e.Item("Amicus").GetText("AmicusID")) Then
            ids.Add e.Item("Amicus").Item("AmicusID")
            fromSheet = True
        End If
    Next i
    If ids.Count = 0 Then Fail "Nobody on the list of " & CaseText(store, caseId) & " is waiting to be marked: no email has been generated, and nobody on the latest email sheet is still Listed."
    Set out = New TMMap
    out.Add "Ids", ids
    out.Add "Question", "Mark " & ids.Count & IIf(ids.Count = 1, " amicus", " amici") & " on the list of " & CaseText(store, caseId) & " as Contacted?" & vbLf & vbLf & _
            "They are the ones whose email was generated" & IIf(fromSheet, " or who are on """ & TM_Util.PathName(LatestPath(sheet)) & """", "") & _
            ". To mark only some, answer No and type Contacted under Progress on the List sheet."
    Set MarkSent = out
End Function

Private Function LatestPath(ByVal sheet As TMMap) As String
    If Not sheet Is Nothing Then LatestPath = sheet.GetText("FilePath")
End Function

' The case's list as it is saved, for the List sheet.
Public Function SavedGrid(ByVal store As Object, ByVal caseId As Long) As TMMap
    Dim list As TMMap
    NeedList store, caseId
    Set list = CB_Lists.BuildList(store, New Collection, caseId)
    list.Add "List", CB_Lists.ListGrid(list)
    Set SavedGrid = list
End Function

' Stops with what to do when nobody is on the case's list.
Public Sub NeedList(ByVal store As Object, ByVal caseId As Long)
    If CB_Lists.SavedList(store, caseId).Count = 0 Then Fail EmptyList(store, caseId)
End Sub

Private Function EmptyList(ByVal store As Object, ByVal caseId As Long) As String
    EmptyList = "Nobody is on the list of " & CaseText(store, caseId) & " yet. Press List rules and Build list, then Save list, or add amici one at a time from Find or edit."
End Function

Public Function SaveListSheet(ByVal store As Object, ByVal listSheet As CBGrid, ByVal caseId As Long) As String
    SaveListSheet = CB_Lists.SaveList(store, CB_Lists.ReadList(store, listSheet), caseId)
End Function

' A name for a new file about the case: "Doe v. Sample 2026-12-29 101500".
Private Function FileStem(ByVal store As Object, ByVal caseId As Long) As String
    FileStem = SafeName(store.Find("Cases", caseId).GetText("ShortName")) & " " & CB_Schema.IsoDate(Now) & " " & Format$(Now, "hhnnss")
End Function

' Writes the attorney sheet of the case's saved list into folder, remembers what it held, and
' returns its path.
Public Function WriteAttorney(ByVal store As Object, ByVal xl As Object, ByVal caseId As Long, ByVal folder As String) As String
    Dim g As CBGrid, id As Long, failure As String, path As String
    NeedList store, caseId
    Set g = CB_Sheets.AttorneyGrid(store, CB_Lists.SavedList(store, caseId), caseId)
    path = NewPath(store, caseId, folder, "attorney sheet")
    id = CB_Sheets.Record(store, caseId, "attorney", path, CB_Sheets.RowsToRecord(g))
    On Error GoTo Failed
    CB_Excel.WriteAttorneySheet xl, path, g, CB_Cases.ShowCase(store.Find("Cases", caseId)) & ", " & CB_Schema.Today(), CB_Sheets.SheetMark(id)
    WriteAttorney = path
    Exit Function
Failed:
    failure = Err.Description
    CB_Sheets.Forget store, id
    Fail failure
End Function

' The case's latest email sheet if its file is still there, else Nothing. The next one is made
' from it.
Public Function LastEmailSheet(ByVal store As Object, ByVal caseId As Long) As TMMap
    Dim last As TMMap
    Set last = CB_Sheets.Latest(store, caseId, "email")
    If Not last Is Nothing Then
        If Not TM_Util.FileExists(last.GetText("FilePath")) Then Set last = Nothing
    End If
    Set LastEmailSheet = last
End Function

' Writes the case's email sheet: a copy of its last one with what has changed since, saved beside
' it, or a new one in folder. fields are the template's (Nothing without one). leaveOut leaves out
' everyone who already has a draft. settings and attachments go on the sheet; on a copy, none and
' Nothing leave what it has. Nobody's progress changes. Returns Path and Text (what to say).
Public Function WriteEmailSheetFor(ByVal store As Object, ByVal xl As Object, ByVal caseId As Long, ByVal fields As Collection, ByVal folder As String, _
                                   ByVal leaveOut As Boolean, ByVal settings As TMMap, ByVal attachments As Collection) As TMMap
    Dim entries As Collection, all As Collection, g As CBGrid, path As String, i As Long, nobody As Long, failure As String, problems As String, id As Long, out As TMMap, last As TMMap, edits As Collection, text As String, emails As Long, old As CBGrid
    NeedList store, caseId
    Set all = CB_Lists.SavedList(store, caseId)
    Set entries = all
    If leaveOut Then Set entries = CB_Generate.StillToDo(all)
    If entries.Count = 0 Then Fail "Everyone on the list of " & CaseText(store, caseId) & " already has a draft or was contacted, so there is nobody to put on a new email sheet."
    Set g = CB_Generate.EmailGrid(store, entries, caseId, fields)
    If g.RowCount() < 2 Then Fail "Nobody is picked on the list of " & CaseText(store, caseId) & ". Type x beside at least one contact on the List sheet."
    emails = g.RowCount() - 1
    Set last = LastEmailSheet(store, caseId)
    If last Is Nothing Then
        path = NewPath(store, caseId, folder, "email sheet")
        CB_Excel.WriteEmailSheet xl, path, g, settings, attachments
    Else
        path = NewPath(store, caseId, TM_Util.PathParent(last.GetText("FilePath")), "email sheet")
        CB_Excel.NeedSaved last.GetText("FilePath")
        Set old = CB_Excel.ReadGrid(xl, last.GetText("FilePath"), "Recipients")
        Set edits = CB_Generate.EmailEdits(old, WithDeleted(store, old, CB_Sheets.RowsOf(store, last.Item("SheetID"))), g)
        CB_Excel.CopyEmailSheet xl, last.GetText("FilePath"), path, edits, settings, attachments
        text = EditsText(old, edits, emails)
    End If
    On Error GoTo NotRecorded
    id = CB_Sheets.Record(store, caseId, "email", path, CB_Sheets.RowsToRecord(g))
    On Error GoTo 0
    text = "Saved in " & TM_Util.PathParent(path) & ":" & vbLf & TM_Util.PathName(path) & " (" & emails & IIf(emails = 1, " email", " emails") & " to build)" & text
    If Len(CB_Generate.ToFill(g, fields)) > 0 Then text = text & vbLf & "Fill in: " & CB_Generate.ToFill(g, fields) & "."
    For i = 1 To entries.Count
        If entries.Item(i).Item("People").Count = 0 Then nobody = nobody + 1
        If Len(entries.Item(i).GetText("Problems")) > 0 Then problems = problems & vbLf & entries.Item(i).Item("Amicus").GetText("AmicusName") & ": " & entries.Item(i).GetText("Problems") & "."
    Next i
    If nobody > 0 Then text = text & vbLf & nobody & " with nobody picked aren't on it."
    If entries.Count < all.Count Then text = text & vbLf & "Left out, because they already have a draft or were contacted: " & (all.Count - entries.Count) & "."
    Set out = CB_Schema.RowOf("Path", path, "Text", text & problems)
    Set WriteEmailSheetFor = out
    Exit Function
NotRecorded:
    failure = Err.Description
    Fail TM_Util.PathName(path) & " was saved in " & TM_Util.PathParent(path) & ", but: " & failure
End Function

' The record of the last email sheet, and its rows for amici that were deleted from the book since:
' their record went with them, and without one those rows would pass for ones typed by hand.
Private Function WithDeleted(ByVal store As Object, ByVal old As CBGrid, ByVal records As Collection) As Collection
    Dim r As Long, c As Long, id As Long, column As Long, row As TMMap, cells As TMMap
    column = CB_Generate.ColumnFor(old, "Amicus ID")
    If column > 0 Then
        For r = 2 To old.RowCount()
            id = CB_Schema.ReadId("Amici", old.Text(r, column))
            If id > 0 Then
                If store.Find("Amici", id) Is Nothing Then
                    Set cells = New TMMap
                    For c = 1 To old.ColCount()
                        If Len(old.Text(1, c)) > 0 Then cells.Add old.Text(1, c), old.Text(r, c)
                    Next c
                    Set row = CB_Schema.RowOf("AmicusID", id, "PersonIDs", "")
                    row.Add "Cells", cells
                    records.Add row
                End If
            End If
        Next r
    End If
    Set WithDeleted = records
End Function

' What was done to a copied sheet. emails gets the number of rows it has now.
Private Function EditsText(ByVal old As CBGrid, ByVal edits As Collection, ByRef emails As Long) As String
    Dim i As Long, e As TMMap, changed As TMMap, added As Long, removed As Long, back As String, rows As Long, r As Long, c As Long, filled As Boolean, list As String, hand As Long
    Set changed = New TMMap
    For i = 1 To edits.Count
        Set e = edits.Item(i)
        Select Case e.GetText("Op")
        Case "set"
            changed.Add e.GetText("Row"), True
        Case "delete"
            removed = removed + 1
        Case "add"
            added = added + 1
            If e.Item("Known") Then back = back & IIf(Len(back) > 0, "; ", "") & e.Item("Cells").GetText("Organization")
        End Select
    Next i
    For r = 2 To old.RowCount()
        filled = False
        For c = 1 To old.ColCount()
            If Len(old.Text(r, c)) > 0 Then filled = True
        Next c
        If filled Then rows = rows + 1
    Next r
    hand = rows + added - removed - emails
    emails = rows + added - removed
    If changed.Count > 0 Then list = changed.Count & IIf(changed.Count = 1, " row", " rows") & " changed"
    If added > 0 Then list = list & IIf(Len(list) > 0, ", ", "") & added & " added"
    If removed > 0 Then list = list & IIf(Len(list) > 0, ", ", "") & removed & " removed"
    If Len(list) = 0 Then list = "nothing in the book had changed"
    EditsText = vbLf & "Your last email sheet was copied, so what you typed there is kept: " & list & "."
    If hand > 0 Then EditsText = EditsText & vbLf & "Rows you added by hand are still on it: " & hand & "."
    If Len(back) > 0 Then EditsText = EditsText & vbLf & "Their rows had been deleted there, but they are still on the list, so they are back: " & back & ". To leave someone out, take them off the list."
End Function

' A path in folder that isn't taken.
Private Function NewPath(ByVal store As Object, ByVal caseId As Long, ByVal folder As String, ByVal what As String) As String
    Dim stem As String, n As Long
    stem = TM_Util.PathJoin(folder, FileStem(store, caseId) & " " & what)
    NewPath = stem & ".xlsx"
    n = 2
    Do While TM_Util.FileExists(NewPath)
        NewPath = stem & " (" & n & ").xlsx"
        n = n + 1
    Loop
End Function

Private Function SafeName(ByVal name As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(name)
        ch = Mid$(name, i, 1)
        If InStr("\/:*?""<>|", ch) > 0 Or AscW(ch) < 32 And AscW(ch) >= 0 Then ch = " "
        SafeName = SafeName & ch
    Next i
    SafeName = Trim$(Left$(Trim$(SafeName), 80))
    If Len(SafeName) = 0 Then SafeName = "List"
End Function

' ---------------------------------------------------------------- book check

Public Function CheckGrid(ByVal store As Object) As CBGrid
    Set CheckGrid = CB_Apply.GridOf(CB_Reports.BookCheck(store), "Where|Problem", "Where|Problem")
End Function
