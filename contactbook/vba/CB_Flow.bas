Attribute VB_Name = "CB_Flow"
' What each button does, from grid to grid, with no questions or sheets, so the whole path
' can be tested. CB_Main puts these on screen.
Option Explicit

Private Const STAMP_START As String = "Sheet made for "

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

' What a sheet is made for: the book, and the case ("" when the sheet isn't about one). CB_Screens
' writes it as an extra heading, so a sheet left over from another book or case can't be applied.
Public Function StampText(ByVal bookPath As String, ByVal caseId As String) As String
    StampText = STAMP_START & bookPath
    If Len(caseId) > 0 Then StampText = StampText & ", " & caseId
End Function

Public Sub CheckStamp(ByVal g As CBGrid, ByVal mark As String, ByVal sheetName As String)
    Dim c As Long, found As String
    For c = 1 To g.ColCount()
        If Left$(g.Text(1, c), Len(STAMP_START)) = STAMP_START Then found = g.Text(1, c)
    Next c
    If Len(found) = 0 Then Fail "The " & sheetName & " sheet is empty or has lost its headings. Make it again with its button."
    If found <> mark Then
        Fail "The " & sheetName & " sheet was made for " & Mid$(found, Len(STAMP_START) + 1) & ", not for " & Mid$(mark, Len(STAMP_START) + 1) & _
             ". Nothing was changed. Make it again with its button."
    End If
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

Public Function ApplyImport(ByVal store As Object, ByVal review As CBGrid, ByVal categories As CBGrid, ByVal caseId As Long, ByVal sourceFile As String) As String
    Dim reviewed As TMMap
    Set reviewed = CB_Apply.ReadReview(review, categories)
    If reviewed.Item("Rows").Count = 0 Then Fail "The Review sheet is empty. Press Import a sheet first."
    ApplyImport = CB_Apply.Apply(store, reviewed, caseId, sourceFile)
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
            merges.Add row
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

' Writes the merge workbook and the case sheet into folder and records who is being contacted.
Public Function ExportList(ByVal store As Object, ByVal xl As Object, ByVal listSheet As CBGrid, ByVal caseId As Long, ByVal folder As String, ByVal tagGroup As String) As String
    Dim picks As Collection, recipients As CBGrid, caseGrid As CBGrid, grids As Collection, stem As String, mergePath As String, casePath As String, n As Long, i As Long, nobody As Long, failure As String
    Set picks = CB_Lists.ReadPicks(store, listSheet)
    If picks.Count = 0 Then Fail "The List sheet is empty. Press Build list first."
    Set recipients = CB_Lists.RecipientsGrid(picks)
    If recipients.RowCount() < 2 Then Fail "Nobody is picked on the List sheet. Type x beside at least one contact."
    Set caseGrid = CB_Lists.CaseSheetGrid(store, picks, caseId, tagGroup)
    stem = SafeName(store.Find("Cases", caseId).GetText("ShortName")) & " " & CB_Schema.IsoDate(Now) & " " & Format$(Now, "hhnnss")
    mergePath = TM_Util.PathJoin(folder, stem & " merge.xlsx")
    casePath = TM_Util.PathJoin(folder, stem & " amici.xlsx")
    CB_Excel.WriteMergeWorkbook xl, mergePath, recipients
    Set grids = New Collection
    grids.Add caseGrid
    CB_Excel.WriteNewWorkbook xl, casePath, Array("Amici"), grids
    On Error GoTo NotRecorded
    n = CB_Lists.RecordPicks(store, picks, caseId, TM_Util.PathName(mergePath))
    On Error GoTo 0
    For i = 1 To picks.Count
        If picks.Item(i).Item("People").Count = 0 Then nobody = nobody + 1
    Next i
    ExportList = "Saved in " & folder & ":" & vbLf & TM_Util.PathName(mergePath) & " (" & (recipients.RowCount() - 1) & " emails to build)" & vbLf & TM_Util.PathName(casePath) & vbLf & _
                 n & " newly marked Contacted on " & CaseText(store, caseId) & "."
    If nobody > 0 Then ExportList = ExportList & vbLf & nobody & " with nobody picked are only on the case sheet."
    Exit Function
NotRecorded:
    failure = Err.Description
    Fail "The two files were saved in " & folder & ", but: " & failure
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
