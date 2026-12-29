Attribute VB_Name = "CB_Edit"
' Finding and changing one amicus or person at a time, and editing the small tables (cases, tags,
' maps, settings) as sheets. The window and the sheets only pass text in and out.
Option Explicit

Public Const KINDS As String = "Organization|Individual|Law firm"
Public Const AMICUS_STATUSES As String = "Active|Do not contact|Defunct"
Public Const PERSON_STATUSES As String = "Current|Left|Bounced|Historical"
Public Const EDIT_TABLES As String = "Cases Tags CategoryMap HeadingMap StatusMap Settings"
Private Const MOST_RESULTS As Long = 200

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Edit", text
End Sub

' ---------------------------------------------------------------- search

' Amici that match by ID, name, other name, tag, or a person's name or email: AmicusID, Name, Why.
Public Function Search(ByVal store As Object, ByVal text As String) As Collection
    Dim out As Collection, seen As TMMap, m As CBMatcher, all As Collection, i As Long, id As Long, words As String, r As TMMap, tagIds As TMMap, plain As String
    Set out = New Collection
    Set seen = New TMMap
    Set m = New CBMatcher
    m.Load store
    words = CB_Text.PlainWords(text)
    plain = LCase$(Trim$(text))
    id = CB_Schema.ReadId("Amici", text)
    If id > 0 Then If m.Knows(id) Then AddResult out, seen, m, id, "ID"
    id = CB_Schema.ReadId("People", text)
    If id > 0 Then
        Set r = store.Find("People", id)
        If Not r Is Nothing Then AddResult out, seen, m, r.Item("AmicusID"), "contact " & CB_Text.FullName(r)
    End If
    If Len(words) = 0 Then
        Set Search = out
        Exit Function
    End If
    Set all = store.Rows("Amici")
    For i = 1 To all.Count
        If InStr(CB_Text.PlainWords(all.Item(i).GetText("AmicusName")), words) > 0 Then AddResult out, seen, m, all.Item(i).Item("AmicusID"), "name"
    Next i
    Set all = store.Rows("Aliases")
    For i = 1 To all.Count
        If InStr(CB_Text.PlainWords(all.Item(i).GetText("AliasName")), words) > 0 Then AddResult out, seen, m, all.Item(i).Item("AmicusID"), "also known as " & all.Item(i).GetText("AliasName")
    Next i
    Set all = store.Rows("People")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If r.GetText("Status") <> "Merged" Then
            If InStr(CB_Text.PlainWords(CB_Text.FullName(r)), words) > 0 Or (Len(plain) > 0 And InStr(LCase$(r.GetText("Email")), plain) > 0) Then
                AddResult out, seen, m, r.Item("AmicusID"), "contact " & Trim$(CB_Text.FullName(r) & " " & r.GetText("Email"))
            End If
        End If
    Next i
    Set tagIds = New TMMap
    Set all = store.Rows("Tags")
    For i = 1 To all.Count
        If CB_Text.PlainWords(all.Item(i).GetText("TagName")) = words Then tagIds.Add all.Item(i).GetText("TagID"), all.Item(i).GetText("TagName")
    Next i
    If tagIds.Count > 0 Then
        Set all = store.Rows("AmicusTags")
        For i = 1 To all.Count
            If tagIds.Exists(all.Item(i).GetText("TagID")) Then AddResult out, seen, m, all.Item(i).Item("AmicusID"), "tag " & tagIds.GetText(all.Item(i).GetText("TagID"))
        Next i
    End If
    Set Search = out
End Function

Private Sub AddResult(ByVal out As Collection, ByVal seen As TMMap, ByVal m As CBMatcher, ByVal id As Long, ByVal why As String)
    id = m.Resolve(id)
    If seen.Exists(CStr(id)) Or out.Count >= MOST_RESULTS Then Exit Sub
    seen.Add CStr(id), True
    out.Add CB_Schema.RowOf("AmicusID", id, "Name", m.NameOf(id), "Why", why)
End Sub

' ---------------------------------------------------------------- one amicus

Private Function OneOf(ByVal value As String, ByVal choices As String, ByVal what As String) As String
    Dim list As Variant, i As Long
    list = Split(choices, "|")
    For i = 0 To UBound(list)
        If LCase$(list(i)) = LCase$(Trim$(value)) Then
            OneOf = list(i)
            Exit Function
        End If
    Next i
    Fail what & " must be one of: " & Replace(choices, "|", ", ") & "."
End Function

' Saves an amicus (0 = a new one) from AmicusName, Kind, Status, DncReason, Website, Notes, Tags
' and Aliases (both ";" apart), and returns its ID. A name that changed is kept as another name.
Public Function SaveAmicus(ByVal store As Object, ByVal id As Long, ByVal fields As TMMap) As Long
    Dim old As TMMap, r As TMMap, names As Variant, i As Long, tagIds As Collection, failure As String, found As Collection, list As Collection, oldName As String
    If Len(CB_Text.NormalName(fields.GetText("AmicusName"))) = 0 Then Fail "The amicus needs a name."
    Set r = New TMMap
    r.Add "AmicusName", Trim$(fields.GetText("AmicusName"))
    r.Add "Kind", OneOf(fields.GetText("Kind"), KINDS, "Kind")
    r.Add "Status", OneOf(fields.GetText("Status"), AMICUS_STATUSES, "Status")
    names = Split("DncReason Website Notes", " ")
    For i = 0 To UBound(names)
        r.Add names(i), Trim$(fields.GetText(names(i)))
    Next i
    r.Add "Updated", CB_Schema.Today()
    Set tagIds = New Collection
    Set list = CB_Import.Parts(fields.GetText("Tags"))
    For i = 1 To list.Count
        Set found = store.RowsWith("Tags", "TagName", list.Item(i))
        If found.Count = 0 Then Fail "The book has no tag """ & list.Item(i) & """. Add it on the Tags sheet first."
        tagIds.Add found.Item(1).GetText("TagID")
    Next i
    If id > 0 Then
        Set old = store.Find("Amici", id)
        If old Is Nothing Then Fail "The book has no amicus " & CB_Schema.ShowId("Amici", id) & "."
        If old.GetText("Status") = "Merged" Then Fail CB_Schema.ShowId("Amici", id) & " was merged into " & CB_Schema.ShowId("Amici", CB_Merge.Survivor(store, id)) & ". Edit that one."
        oldName = old.GetText("AmicusName")
    End If

    store.BeginChange
    On Error GoTo Failed
    If id = 0 Then
        r.Add "Added", CB_Schema.Today()
        id = store.Insert("Amici", r)
        CB_Schema.LogChange store, "add", CB_Schema.ShowId("Amici", id), "", r.GetText("AmicusName")
    Else
        store.Update "Amici", id, r
        CB_Schema.LogChange store, "edit", CB_Schema.ShowId("Amici", id), Described(old), Described(r)
    End If
    MatchLinks store, "AmicusTags", "TagID", id, tagIds
    MatchLinks store, "Aliases", "AliasName", id, CB_Import.Parts(fields.GetText("Aliases"))
    If Len(oldName) > 0 Then CB_Apply.AddAlias store, id, oldName
    store.CommitChange
    SaveAmicus = id
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure
End Function

Private Function Described(ByVal r As TMMap) As String
    Described = r.GetText("AmicusName") & "; " & r.GetText("Kind") & "; " & r.GetText("Status") & "; " & r.GetText("Website") & "; " & r.GetText("Notes")
End Function

' Makes the amicus's rows in a link table hold just the wanted values.
Private Sub MatchLinks(ByVal store As Object, ByVal table As String, ByVal column As String, ByVal amicusId As Long, ByVal wanted As Collection)
    Dim have As Collection, i As Long, seen As TMMap, want As TMMap
    Set want = New TMMap
    For i = 1 To wanted.Count
        want.Add LCase$(wanted.Item(i)), True
    Next i
    Set seen = New TMMap
    Set have = store.RowsWith(table, "AmicusID", amicusId)
    For i = 1 To have.Count
        If want.Exists(LCase$(have.Item(i).GetText(column))) Then
            seen.Add LCase$(have.Item(i).GetText(column)), True
        Else
            store.Remove table, have.Item(i).Item("LinkID")
        End If
    Next i
    For i = 1 To wanted.Count
        If Not seen.Exists(LCase$(wanted.Item(i))) Then
            store.Insert table, CB_Schema.RowOf("AmicusID", amicusId, column, wanted.Item(i))
            seen.Add LCase$(wanted.Item(i)), True
        End If
    Next i
End Sub

' ---------------------------------------------------------------- one person

' Saves a person (0 = a new one) of the amicus and returns the ID. Fields: Prefix, FirstName,
' LastName, Title, Affiliation, Email, Phone, Status, IsPrimary, Confirmed (yes = today), Notes.
Public Function SavePerson(ByVal store As Object, ByVal id As Long, ByVal amicusId As Long, ByVal fields As TMMap) As Long
    Dim old As TMMap, r As TMMap, names As Variant, i As Long, email As String, failure As String, all As Collection
    email = Trim$(fields.GetText("Email"))
    If Len(Trim$(fields.GetText("FirstName") & fields.GetText("LastName") & email)) = 0 Then Fail "The person needs a name or an email."
    If Len(email) > 0 And Not CB_Text.IsEmail(email) Then Fail """" & email & """ isn't an email address."
    Set r = New TMMap
    names = Split("Prefix FirstName LastName Title Affiliation Phone Notes", " ")
    For i = 0 To UBound(names)
        r.Add names(i), Trim$(fields.GetText(names(i)))
    Next i
    r.Add "Status", OneOf(fields.GetText("Status"), PERSON_STATUSES, "Status")
    r.Add "IsPrimary", "no"
    If CB_Schema.IsYes(fields.GetText("IsPrimary")) Then r.Add "IsPrimary", "yes"
    r.Add "Updated", CB_Schema.Today()
    If CB_Schema.IsYes(fields.GetText("Confirmed")) Then r.Add "LastConfirmed", CB_Schema.Today()
    If id > 0 Then
        Set old = store.Find("People", id)
        If old Is Nothing Then Fail "The book has no person " & CB_Schema.ShowId("People", id) & "."
        If old.GetText("Status") = "Merged" Then Fail CB_Schema.ShowId("People", id) & " was merged into " & CB_Schema.ShowId("People", old.Item("MergedInto")) & ". Edit that one."
        amicusId = old.Item("AmicusID")
        If LCase$(email) <> LCase$(old.GetText("Email")) Then CB_Apply.ChangeEmail old, email, r
    Else
        r.Add "Email", email
    End If

    store.BeginChange
    On Error GoTo Failed
    If r.GetText("IsPrimary") = "yes" Then
        Set all = store.RowsWith("People", "AmicusID", amicusId)
        For i = 1 To all.Count
            If all.Item(i).Item("PersonID") <> id And CB_Schema.IsYes(all.Item(i).GetText("IsPrimary")) Then
                store.Update "People", all.Item(i).Item("PersonID"), CB_Schema.RowOf("IsPrimary", "no")
            End If
        Next i
    End If
    If id = 0 Then
        r.Add "AmicusID", amicusId
        r.Add "Added", CB_Schema.Today()
        id = store.Insert("People", r)
        CB_Schema.LogChange store, "add", CB_Schema.ShowId("People", id), "", PersonText(r)
    Else
        store.Update "People", id, r
        CB_Schema.LogChange store, "edit", CB_Schema.ShowId("People", id), PersonText(old), PersonText(store.Find("People", id))
    End If
    store.CommitChange
    SavePerson = id
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure
End Function

Private Function PersonText(ByVal r As TMMap) As String
    PersonText = CB_Text.FullName(r) & "; " & r.GetText("Title") & "; " & r.GetText("Email") & "; " & r.GetText("Phone") & "; " & r.GetText("Status")
End Function

' ---------------------------------------------------------------- small tables as sheets

' Every row of one of EDIT_TABLES, with a Delete column. Tag IDs in the Category map show as names.
Public Function TableGrid(ByVal store As Object, ByVal table As String) As CBGrid
    Dim g As CBGrid, cols As Variant, cells() As String, all As Collection, i As Long, c As Long, tags As TMMap, tagRows As Collection
    cols = CB_Schema.Columns(table)
    Set g = New CBGrid
    g.Init UBound(cols) + 2
    ReDim cells(0 To UBound(cols) + 1)
    For c = 0 To UBound(cols)
        cells(c) = CB_Schema.ColumnName(cols(c))
    Next c
    cells(UBound(cells)) = "Delete"
    g.AddRow cells
    Set tags = New TMMap
    Set tagRows = store.Rows("Tags")
    For i = 1 To tagRows.Count
        tags.Add tagRows.Item(i).GetText("TagID"), tagRows.Item(i).GetText("TagName")
    Next i
    Set all = store.Rows(table)
    For i = 1 To all.Count
        ReDim cells(0 To UBound(cols) + 1)
        For c = 0 To UBound(cols)
            cells(c) = all.Item(i).GetText(CB_Schema.ColumnName(cols(c)))
            If CB_Schema.ColumnName(cols(c)) = "TagIDs" Then cells(c) = CB_Propose.TagNames(tags, cells(c))
        Next c
        If table = "Cases" Then cells(0) = CB_Schema.ShowId("Cases", all.Item(i).Item("CaseID"))
        g.AddRow cells
    Next i
    Set TableGrid = g
End Function

' One table's sheet on its own, all of it or none.
Public Function SaveTable(ByVal store As Object, ByVal table As String, ByVal g As CBGrid) As String
    Dim failure As String
    store.BeginChange
    On Error GoTo Failed
    SaveTable = SaveRows(store, table, g)
    store.CommitChange
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure & " Nothing was saved."
End Function

' Saves what changed on the sheet: a row without an ID is new; x under Delete removes a row. Rows
' left off the sheet stay in the book. Call inside BeginChange.
Private Function SaveRows(ByVal store As Object, ByVal table As String, ByVal g As CBGrid) As String
    Dim r As Long, failure As String, added As Long, changed As Long, removed As Long, id As Long, row As TMMap, old As TMMap, changes As TMMap, cols As Variant, c As Long, name As String, filled As Boolean, idText As String
    cols = CB_Schema.Columns(table)
    For c = 0 To UBound(cols)
        If g.ColumnOf(CB_Schema.ColumnName(cols(c))) = 0 Then Fail "The " & table & " sheet has lost its " & CB_Schema.ColumnName(cols(c)) & " column."
    Next c
    On Error GoTo Failed
    For r = 2 To g.RowCount()
        Set row = New TMMap
        filled = False
        For c = 1 To UBound(cols)
            name = CB_Schema.ColumnName(cols(c))
            row.Add name, g.Under(r, name)
            If Len(row.GetText(name)) > 0 Then filled = True
        Next c
        idText = g.Under(r, CB_Schema.ColumnName(cols(0)))
        If filled Or Len(idText) > 0 Then
            Tidy store, table, row, CB_Schema.ReadId(table, idText)
            If Len(idText) = 0 Then
                store.Insert table, row
                added = added + 1
            Else
                id = CB_Schema.ReadId(table, idText)
                Set old = Nothing
                If id > 0 Then Set old = store.Find(table, id)
                If old Is Nothing Then Fail "there is no " & idText & " in the book."
                If CB_Schema.IsYes(g.Under(r, "Delete")) Then
                    RemoveRow store, table, id, old
                    removed = removed + 1
                Else
                    Set changes = New TMMap
                    For c = 1 To UBound(cols)
                        name = CB_Schema.ColumnName(cols(c))
                        If row.GetText(name) <> old.GetText(name) Then changes.Add name, row.GetText(name)
                    Next c
                    If changes.Count > 0 Then
                        store.Update table, id, changes
                        changed = changed + 1
                    End If
                End If
            End If
        End If
    Next r
    If added + changed + removed > 0 Then CB_Schema.LogChange store, "edit table", table, "", added & " added, " & changed & " changed, " & removed & " deleted"
    SaveRows = table & ": " & added & " added, " & changed & " changed, " & removed & " deleted"
    Exit Function
Failed:
    failure = Err.Description
    Fail table & " sheet, row " & r & ": " & failure
End Function

' Saves every table's sheet (table name -> grid), all of them or none. A renamed tag is renamed
' wherever its name is written: the Category map and Cases sheets being saved, and saved rules.
Public Function SaveTables(ByVal store As Object, ByVal grids As TMMap) As String
    Dim names As Variant, i As Long, renamed As TMMap, failure As String, out As String
    names = Split("Tags " & Replace(EDIT_TABLES, "Tags ", ""), " ")
    Set renamed = RenamedTags(store, grids.Item("Tags"))
    RenameInGrid grids.Item("CategoryMap"), "TagIDs", renamed
    RenameInGrid grids.Item("Cases"), "TopicTags", renamed
    store.BeginChange
    On Error GoTo Failed
    For i = 0 To UBound(names)
        out = out & SaveRows(store, names(i), grids.Item(names(i))) & vbLf
    Next i
    RenameInRules store, renamed
    store.CommitChange
    SaveTables = out
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    Fail failure & " Nothing was saved."
End Function

' Old name in lower case -> new name.
Private Function RenamedTags(ByVal store As Object, ByVal g As CBGrid) As TMMap
    Dim out As TMMap, r As Long, id As Long, old As TMMap
    Set out = New TMMap
    For r = 2 To g.RowCount()
        id = CB_Schema.ReadId("Tags", g.Under(r, "TagID"))
        If id > 0 And Len(g.Under(r, "TagName")) > 0 Then
            Set old = store.Find("Tags", id)
            If Not old Is Nothing Then
                If old.GetText("TagName") <> g.Under(r, "TagName") Then out.Add LCase$(old.GetText("TagName")), g.Under(r, "TagName")
            End If
        End If
    Next r
    Set RenamedTags = out
End Function

Private Function WithNewNames(ByVal text As String, ByVal renamed As TMMap) As String
    Dim list As Collection, i As Long, one As String, hit As Boolean
    WithNewNames = text
    Set list = CB_Import.Parts(text)
    For i = 1 To list.Count
        one = list.Item(i)
        If renamed.Exists(LCase$(one)) Then
            one = renamed.GetText(LCase$(one))
            hit = True
        End If
        If i = 1 Then
            text = one
        Else
            text = text & "; " & one
        End If
    Next i
    If hit Then WithNewNames = text
End Function

Private Sub RenameInGrid(ByVal g As CBGrid, ByVal heading As String, ByVal renamed As TMMap)
    Dim r As Long, c As Long
    c = g.ColumnOf(heading)
    If c = 0 Or renamed.Count = 0 Then Exit Sub
    For r = 2 To g.RowCount()
        g.SetCell r, c, WithNewNames(g.Text(r, c), renamed)
    Next r
End Sub

Private Sub RenameInRules(ByVal store As Object, ByVal renamed As TMMap)
    Dim all As Collection, i As Long, value As String, p As Long, changed As String
    If renamed.Count = 0 Then Exit Sub
    Set all = store.Rows("ListRules")
    For i = 1 To all.Count
        value = all.Item(i).GetText("RuleValue")
        changed = value
        p = InStr(LCase$(value), CB_Lists.TAGGED)
        If p > 0 Then
            changed = Left$(value, p + Len(CB_Lists.TAGGED) - 1) & WithNewNames(Mid$(value, p + Len(CB_Lists.TAGGED)), renamed)
        ElseIf InStr(LCase$(all.Item(i).GetText("RuleKind")), " tag") > 0 Then
            changed = WithNewNames(value, renamed)
        End If
        If changed <> value Then store.Update "ListRules", all.Item(i).Item("RuleID"), CB_Schema.RowOf("RuleValue", changed)
    Next i
End Sub

Private Sub Tidy(ByVal store As Object, ByVal table As String, ByVal row As TMMap, ByVal id As Long)
    Dim same As Collection, i As Long
    Select Case table
    Case "Cases"
        If Len(row.GetText("ShortName")) = 0 Then Fail "a case needs a ShortName."
        TidyDate row, "BriefDue"
        If Not CB_Cases.IsYear(row.GetText("Decided")) Then TidyDate row, "Decided"      ' a year alone is enough
    Case "Tags"
        If Len(row.GetText("TagName")) = 0 Then Fail "a tag needs a TagName."
        If InStr(row.GetText("TagName"), ";") > 0 Then Fail "a tag's name can't have a semicolon."
        Set same = store.RowsWith("Tags", "TagName", row.GetText("TagName"))
        For i = 1 To same.Count
            If same.Item(i).Item("TagID") <> id Then Fail "there is already a tag called " & row.GetText("TagName") & "."
        Next i
    Case "CategoryMap"
        If Len(row.GetText("Label")) = 0 Then Fail "a category needs a Label."
        row.Add "TagIDs", CB_Apply.TagIdsFor(store, row.GetText("TagIDs"))
        If Len(row.GetText("IgnoreLabel")) = 0 Then row.Add "IgnoreLabel", "no"
    Case "HeadingMap"
        row.Add "FieldName", OneOf(row.GetText("FieldName"), "Name|Contact|Role|Email|Phone|Website|Status|Filing|Notes|AmicusID|PersonID|Ignore", "FieldName")
    Case "StatusMap"
        row.Add "Outcome", OneOf(row.GetText("Outcome"), CB_Merge.OUTCOMES, "Outcome")
    Case "Settings"
        Select Case row.GetText("SettingName")
        Case "match_threshold", "stale_contact_days", "historical_years", "email_check_days"
            If Not IsNumeric(row.GetText("SettingValue")) Then Fail row.GetText("SettingName") & " must be a number."
        Case "extra_contacts"
            row.Add "SettingValue", LCase$(OneOf(row.GetText("SettingValue"), "cc|separate", "extra_contacts"))
        Case "email_check_level"
            row.Add "SettingValue", LCase$(OneOf(row.GetText("SettingValue"), "warn|block|off", "email_check_level"))
        Case "attorney_columns"
            TidyColumns row
        Case "attorney_group"
            If store.RowsWith("Tags", "TagGroup", row.GetText("SettingValue")).Count = 0 Then Fail "the book has no tags in the group """ & row.GetText("SettingValue") & """, so attorney_group can't be that."
        Case "attorney_notes"
            row.Add "SettingValue", LCase$(OneOf(row.GetText("SettingValue"), "blank|book", "attorney_notes"))
        Case "attorney_contacts"
            row.Add "SettingValue", LCase$(OneOf(row.GetText("SettingValue"), "picked|all", "attorney_contacts"))
        Case "counts_as_contacted"
            row.Add "SettingValue", LCase$(OneOf(row.GetText("SettingValue"), "sent|generated", "counts_as_contacted"))
        End Select
    End Select
End Sub

Private Sub TidyColumns(ByVal row As TMMap)
    Dim names As Collection, i As Long, name As String, out As String
    Set names = CB_Import.Parts(row.GetText("SettingValue"))
    For i = 1 To names.Count
        name = OneOf(names.Item(i), CB_Sheets.COLUMNS, "attorney_columns has """ & names.Item(i) & """, but each column")
        If InStr(";" & out & ";", ";" & name & ";") > 0 Then Fail "attorney_columns has " & name & " twice."
        out = out & IIf(Len(out) > 0, ";", "") & name
    Next i
    If InStr(";" & out & ";", ";Organization;") = 0 Or InStr(";" & out & ";", ";Email;") = 0 Then Fail "attorney_columns must keep Organization and Email, which the book needs to read the sheet back."
    row.Add "SettingValue", out
End Sub

' Accepts any date Excel or a person writes and keeps it as yyyy-mm-dd.
Public Sub TidyDate(ByVal row As TMMap, ByVal column As String)
    Dim s As String
    s = row.GetText(column)
    If Len(s) = 0 Or CB_Schema.IsIsoDate(s) Then Exit Sub
    If Not IsDate(s) Then Fail column & " must be a date such as 2026-06-01, not """ & s & """."
    row.Add column, CB_Schema.IsoDate(CDate(s))
End Sub

Private Sub RemoveRow(ByVal store As Object, ByVal table As String, ByVal id As Long, ByVal old As TMMap)
    Dim all As Collection, i As Long
    Select Case table
    Case "CategoryMap", "HeadingMap", "StatusMap"
        store.Remove table, id
    Case "Tags"
        If store.RowsWith("AmicusTags", "TagID", id).Count > 0 Then Fail "the tag " & old.GetText("TagName") & " is still on some amici, so it can't be deleted. Rename it instead."
        Set all = store.Rows("CategoryMap")
        For i = 1 To all.Count
            If InStr(";" & all.Item(i).GetText("TagIDs") & ";", ";" & id & ";") > 0 Then
                Fail "the tag " & old.GetText("TagName") & " is still in the Category map, beside " & all.Item(i).GetText("Label") & ", so it can't be deleted yet."
            End If
        Next i
        store.Remove table, id
    Case Else
        Fail "rows of " & table & " can't be deleted, because other records depend on them."
    End Select
End Sub
