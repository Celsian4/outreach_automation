Attribute VB_Name = "CB_Apply"
' Saves a reviewed import: all of it or none of it. Also turns a proposal into the two review
' grids and reads them back.
Option Explicit

Private Const REVIEW_HEADINGS As String = "Sheet row|Read as|Action|Name|Matched|Reason|Category|Kind|Contact|Role|Email|Phone|Website|Outcome|Filing|Past cases|Notes|Other emails|Differences|Take changes|Amicus ID|Person ID"
Private Const REVIEW_KEYS As String = "SheetRow|Kind|Action|Name|Matched|Reason|Category|AmicusKind|Contact|Role|Email|Phone|Website|Outcome|Filing|PastCases|Notes|ExtraEmails|Differences|TakeChanges|AmicusID|PersonID"

Private mAddedAmici As Long
Private mAddedPeople As Long
Private mAddedIds As String          ' " A10001 P10001"
Private mMatched As Long
Private mListed As Long
Private mAlready As Long
Private mTouched As TMMap      ' amici whose listing this import has already written
Private mNewLists As TMMap     ' amici this import put on the case: its contacts become the picks

Public Function ReviewGrid(ByVal proposal As TMMap) As CBGrid
    Set ReviewGrid = GridOf(proposal.Item("Rows"), REVIEW_HEADINGS, REVIEW_KEYS)
End Function

Public Function CategoryGrid(ByVal proposal As TMMap) As CBGrid
    Set CategoryGrid = GridOf(proposal.Item("Categories"), "Category|Tags|Known|Remember", "Label|Tags|Known|Remember")
End Function

Public Function GridOf(ByVal rows As Collection, ByVal headings As String, ByVal keys As String) As CBGrid
    Dim g As CBGrid, h As Variant, k As Variant, i As Long, c As Long, cells() As String
    Set g = New CBGrid
    h = Split(headings, "|")
    k = Split(keys, "|")
    g.Init UBound(h) + 1
    g.AddRow h
    ReDim cells(0 To UBound(k))
    For i = 1 To rows.Count
        For c = 0 To UBound(k)
            cells(c) = rows.Item(i).GetText(k(c))
        Next c
        g.AddRow cells
    Next i
    Set GridOf = g
End Function

Private Function RowsOf(ByVal g As CBGrid, ByVal headings As String, ByVal keys As String) As Collection
    Dim out As Collection, h As Variant, k As Variant, r As Long, c As Long, row As TMMap, filled As Boolean
    Set out = New Collection
    h = Split(headings, "|")
    k = Split(keys, "|")
    For c = 0 To UBound(h)
        If g.ColumnOf(h(c)) = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Apply", "The review sheet has lost its """ & h(c) & """ column. Read the sheet again."
    Next c
    For r = 2 To g.RowCount()
        Set row = New TMMap
        filled = False
        For c = 0 To UBound(h)
            row.Add k(c), g.Under(r, h(c))
            If Len(row.GetText(k(c))) > 0 Then filled = True
        Next c
        If filled Then out.Add row
    Next r
    Set RowsOf = out
End Function

' The review as it stands on the two sheets, in the shape Apply takes.
Public Function ReadReview(ByVal review As CBGrid, ByVal categories As CBGrid) As TMMap
    Dim out As TMMap
    Set out = New TMMap
    out.Add "Rows", RowsOf(review, REVIEW_HEADINGS, REVIEW_KEYS)
    out.Add "Categories", RowsOf(categories, "Category|Tags|Known|Remember", "Label|Tags|Known|Remember")
    Set ReadReview = out
End Function

' ---------------------------------------------------------------- checking the choices

Private Function ActionWord(ByVal action As String) As String
    Dim s As String
    s = LCase$(Trim$(action))
    If Left$(s, 9) = "with row " Then
        ActionWord = "with"
    ElseIf InStr(s, " ") > 0 Then
        ActionWord = Left$(s, InStr(s, " ") - 1)
    Else
        ActionWord = s
    End If
End Function

' What still stops the import, or "".
Public Function Unfinished(ByVal store As Object, ByVal reviewed As TMMap) As String
    Dim rows As Collection, i As Long, undecided As String, n As Long, word As String, id As Long, leads As TMMap, row As TMMap, known As TMMap, all As Collection
    Set rows = reviewed.Item("Rows")
    Set known = New TMMap
    Set all = store.Rows("Amici")
    For i = 1 To all.Count
        If all.Item(i).GetText("Status") <> "Merged" Then known.Add CB_Text.NormalName(all.Item(i).GetText("AmicusName")), all.Item(i).Item("AmicusID")
    Next i
    Set leads = New TMMap
    For i = 1 To rows.Count
        Set row = rows.Item(i)
        word = ActionWord(row.GetText("Action"))
        Select Case word
        Case "new", "match"
            If word = "match" Then
                id = CB_Propose.ActionId(row.GetText("Action"))
                If id = 0 Then
                    Unfinished = "Row " & row.GetText("SheetRow") & ": Match needs an ID, such as Match A10023."
                    Exit Function
                ElseIf store.Find("Amici", id) Is Nothing Then
                    Unfinished = "Row " & row.GetText("SheetRow") & ": the book has no amicus " & CB_Schema.ShowId("Amici", id) & "."
                    Exit Function
                End If
            ElseIf Len(CB_Text.NormalName(row.GetText("Name"))) = 0 Then
                Unfinished = "Row " & row.GetText("SheetRow") & ": a new amicus needs a name."
                Exit Function
            ElseIf known.Exists(CB_Text.NormalName(row.GetText("Name"))) And LCase$(Trim$(row.GetText("Action"))) <> "new anyway" Then
                ' Also stops a review that was already applied from being applied again.
                id = known.Item(CB_Text.NormalName(row.GetText("Name")))
                Unfinished = "Row " & row.GetText("SheetRow") & ": the book already has " & row.GetText("Name") & ". Use Match " & CB_Schema.ShowId("Amici", id) & ", or New anyway for a second one with that name."
                Exit Function
            End If
            If Not leads.Exists(row.GetText("SheetRow")) Then leads.Add row.GetText("SheetRow"), True
        Case "skip"
            If Not leads.Exists(row.GetText("SheetRow")) Then leads.Add row.GetText("SheetRow"), True
        Case "with"
            If Not leads.Exists(Trim$(Mid$(Trim$(row.GetText("Action")), 10))) Then
                Unfinished = "Row " & row.GetText("SheetRow") & ": there is no amicus above it on row " & Trim$(Mid$(Trim$(row.GetText("Action")), 10)) & "."
                Exit Function
            End If
        Case "category"
            ' nothing to check
        Case Else
            n = n + 1
            If n > 1 Then undecided = undecided & ", "
            If n <= 15 Then undecided = undecided & row.GetText("SheetRow")
        End Select
        If Len(row.GetText("Outcome")) > 0 Then row.Add "Outcome", CB_Lists.ProperOutcome(row.GetText("Outcome"))
        If Len(row.GetText("Outcome")) > 0 And CB_Merge.OutcomeRank(row.GetText("Outcome")) = 0 Then
            Unfinished = "Row " & row.GetText("SheetRow") & ": the outcome """ & row.GetText("Outcome") & """ must be " & CB_Merge.OutcomeNames() & "."
            Exit Function
        End If
    Next i
    If n = 1 Then
        Unfinished = "1 row still needs a choice (row " & undecided & "). Nothing was saved."
    ElseIf n > 1 Then
        If n > 15 Then undecided = Left$(undecided, InStr(undecided & ", ,", ", ,") - 1) & " and more"
        Unfinished = n & " rows still need a choice (rows " & undecided & "). Nothing was saved."
    End If
End Function

' ---------------------------------------------------------------- saving

' Saves the reviewed rows under the case, all or none, and returns a one-line summary.
Public Function Apply(ByVal store As Object, ByVal reviewed As TMMap, ByVal caseId As Long, ByVal sourceFile As String) As String
    Dim problem As String, failure As String, atRow As String
    problem = Unfinished(store, reviewed)
    If Len(problem) > 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Apply", problem
    If store.Find("Cases", caseId) Is Nothing Then Err.Raise CB_Schema.CB_ERROR, "CB_Apply", "Choose or add the case first."
    store.BackUp
    store.BeginChange
    On Error GoTo Failed
    Apply = SaveReviewed(store, reviewed, caseId, sourceFile, atRow)
    store.CommitChange
    Exit Function
Failed:
    failure = Err.Description
    store.UndoChange
    If Len(atRow) > 0 Then failure = "Row " & atRow & ": " & failure
    Err.Raise CB_Schema.CB_ERROR, "CB_Apply", failure & " Nothing was saved."
End Function

' The saving itself, for a caller that has checked the rows and begun a change. atRow says which
' row was being saved when something failed. Rows that were saved get SavedAmicus and SavedPerson.
' reviewed can hold Added, the date for what is new; without it that is today.
Public Function SaveReviewed(ByVal store As Object, ByVal reviewed As TMMap, ByVal caseId As Long, ByVal sourceFile As String, ByRef atRow As String) As String
    Dim theCase As TMMap
    mAddedAmici = 0
    mAddedPeople = 0
    mAddedIds = ""
    mMatched = 0
    mListed = 0
    mAlready = 0
    Set mTouched = New TMMap
    Set mNewLists = New TMMap
    Set theCase = store.Find("Cases", caseId)
    SaveRows store, reviewed, theCase, sourceFile, atRow
    SaveReviewed = "Added " & Counted(mAddedAmici, "amicus", "amici") & " and " & Counted(mAddedPeople, "person", "people") & "; matched " & mMatched & _
            "; " & mListed & " newly listed on " & CB_Schema.ShowId("Cases", caseId) & " " & theCase.GetText("ShortName") & ", " & mAlready & " already there."
    CB_Schema.LogChange store, "import", CB_Schema.ShowId("Cases", caseId), sourceFile, SaveReviewed
    CB_Dates.LogAdded store, caseId, sourceFile, mAddedIds
    If AddedOn(reviewed) <> CB_Schema.Today() And mAddedAmici + mAddedPeople > 0 Then CB_Dates.LogDate store, caseId, sourceFile, AddedOn(reviewed)
End Function

Private Function AddedOn(ByVal from As TMMap) As String
    AddedOn = from.GetText("Added")
    If Len(AddedOn) = 0 Then AddedOn = CB_Schema.Today()
End Function

Private Function Counted(ByVal n As Long, ByVal one As String, ByVal many As String) As String
    Counted = n & " " & many
    If n = 1 Then Counted = "1 " & one
End Function

Private Sub SaveRows(ByVal store As Object, ByVal reviewed As TMMap, ByVal theCase As TMMap, ByVal sourceFile As String, ByRef atRow As String)
    Dim rows As Collection, i As Long, row As TMMap, word As String, category As String, tagIds As TMMap, leads As TMMap
    Dim replaceFrom As String, replaceTo As String, replacing As Boolean, amicusId As Long, personId As Long, key As String, names As TMMap
    Set tagIds = SaveCategories(store, reviewed.Item("Categories"), reviewed.Item("Rows"))
    Set rows = reviewed.Item("Rows")
    Set leads = New TMMap                    ' sheet row -> amicus ID, 0 = skipped
    Set names = New TMMap                    ' normal name -> amicus made in this import
    For i = 1 To rows.Count
        Set row = rows.Item(i)
        atRow = row.GetText("SheetRow")
        row.Add "Added", AddedOn(reviewed)
        word = ActionWord(row.GetText("Action"))
        category = row.GetText("Category")
        If replacing And category = replaceFrom Then category = replaceTo
        If word = "category" Then
            ' A row marked Category by hand heads the rows below it.
            replacing = (row.GetText("Kind") <> "category")
            replaceFrom = row.GetText("Category")
            replaceTo = row.GetText("Name")
        Else
            If row.GetText("Kind") = "category" Then
                ' Read as a category but really an amicus: the rows below keep the category before it.
                replacing = True
                replaceFrom = row.GetText("Name")
                replaceTo = category
            End If
            amicusId = 0
            Select Case word
            Case "new"
                key = CB_Text.NormalName(row.GetText("Name"))
                If names.Exists(key) And LCase$(Trim$(row.GetText("Action"))) <> "new anyway" Then
                    amicusId = names.Item(key)
                Else
                    amicusId = AddAmicus(store, row)
                    names.Add key, amicusId
                End If
            Case "match"
                amicusId = CB_Merge.Survivor(store, CB_Propose.ActionId(row.GetText("Action")))
                mMatched = mMatched + 1
                AddAlias store, amicusId, row.GetText("Name")
            Case "with"
                amicusId = leads.Item(Trim$(Mid$(Trim$(row.GetText("Action")), 10)))
            End Select
            ' A further contact from the same cell shares its row number, and skipping them skips
            ' only them.
            If word <> "with" And Not (word = "skip" And row.GetText("Kind") = "person") Then leads.Add row.GetText("SheetRow"), amicusId
            If amicusId > 0 Then
                If tagIds.Exists(CB_Text.PlainWords(category)) Then AddTags store, amicusId, tagIds.GetText(CB_Text.PlainWords(category))
                personId = SaveContact(store, amicusId, row, CB_Dates.GoodOn(theCase.GetText("BriefDue"), AddedOn(row)))
                SaveExtraEmails store, amicusId, row
                If row.GetText("Kind") = "person" And personId > 0 Then
                    AddNote store, "People", personId, row.GetText("Notes")
                Else
                    AddNote store, "Amici", amicusId, row.GetText("Notes")
                End If
                FillBlank store, "Amici", amicusId, "Website", row.GetText("Website")
                SaveListing store, theCase.Item("CaseID"), amicusId, personId, category, row, sourceFile
                SavePastCases store, amicusId, row, sourceFile
                row.Add "SavedAmicus", amicusId
                row.Add "SavedPerson", personId
            End If
        End If
    Next i
    atRow = ""
End Sub

' Makes new tags, remembers the labels marked to be, and returns label -> tag IDs. Only labels
' in use as categories count: one left over from a row that turned out to be an amicus doesn't.
Private Function SaveCategories(ByVal store As Object, ByVal categories As Collection, ByVal rows As Collection) As TMMap
    Dim out As TMMap, i As Long, c As TMMap, ids As String, found As Collection, used As TMMap, j As Long, r As TMMap, known As TMMap, all As Collection
    Set out = New TMMap
    Set used = New TMMap
    For i = 1 To rows.Count
        If ActionWord(rows.Item(i).GetText("Action")) = "category" Then used.Add CB_Text.PlainWords(rows.Item(i).GetText("Name")), True
    Next i
    Set known = New TMMap
    Set all = store.Rows("CategoryMap")
    For i = 1 To all.Count
        known.Add CB_Text.PlainWords(all.Item(i).GetText("Label")), all.Item(i).Item("MapID")
    Next i
    For i = 1 To categories.Count
        Set c = categories.Item(i)
        If used.Exists(CB_Text.PlainWords(c.GetText("Label"))) Then
            ids = TagIdsFor(store, c.GetText("Tags"))
            out.Add CB_Text.PlainWords(c.GetText("Label")), ids
            If CB_Schema.IsYes(c.GetText("Remember")) Then
                Set r = CB_Schema.RowOf("Label", c.GetText("Label"), "TagIDs", ids, "IgnoreLabel", "no")
                If Len(ids) = 0 Then r.Add "IgnoreLabel", "yes"
                If known.Exists(CB_Text.PlainWords(c.GetText("Label"))) Then
                    r.Remove "Label"
                    store.Update "CategoryMap", known.Item(CB_Text.PlainWords(c.GetText("Label"))), r
                Else
                    known.Add CB_Text.PlainWords(c.GetText("Label")), store.Insert("CategoryMap", r)
                End If
            End If
        End If
    Next i
    Set SaveCategories = out
End Function

' The IDs of the named tags, ";" apart, adding tags the book doesn't have.
Public Function TagIdsFor(ByVal store As Object, ByVal names As String) As String
    Dim list As Collection, i As Long, found As Collection, id As Long, out As String
    Set list = CB_Import.Parts(names)
    For i = 1 To list.Count
        Set found = store.RowsWith("Tags", "TagName", list.Item(i))
        If found.Count > 0 Then
            id = found.Item(1).Item("TagID")
        Else
            id = store.Insert("Tags", CB_Schema.RowOf("TagName", list.Item(i), "TagGroup", "Other"))
        End If
        If Len(out) > 0 Then out = out & ";"
        out = out & id
    Next i
    TagIdsFor = out
End Function

Public Sub AddTags(ByVal store As Object, ByVal amicusId As Long, ByVal ids As String)
    Dim list As Collection, i As Long, j As Long, have As Collection, seen As String
    Set have = store.RowsWith("AmicusTags", "AmicusID", amicusId)
    seen = ";"
    For j = 1 To have.Count
        seen = seen & have.Item(j).GetText("TagID") & ";"
    Next j
    Set list = CB_Import.Parts(ids)
    For i = 1 To list.Count
        If InStr(seen, ";" & list.Item(i) & ";") = 0 Then
            store.Insert "AmicusTags", CB_Schema.RowOf("AmicusID", amicusId, "TagID", CLng(list.Item(i)))
            seen = seen & list.Item(i) & ";"
        End If
    Next i
End Sub

Private Function AddAmicus(ByVal store As Object, ByVal row As TMMap) As Long
    Dim r As TMMap, kind As String, id As Long
    kind = "Organization"
    If LCase$(row.GetText("AmicusKind")) = "individual" Then kind = "Individual"
    If LCase$(row.GetText("AmicusKind")) = "law firm" Then kind = "Law firm"
    Set r = CB_Schema.RowOf("AmicusName", row.GetText("Name"), "Kind", kind, "Status", "Active", "Added", AddedOn(row))
    r.Add "Updated", CB_Schema.Today()
    id = store.Insert("Amici", r)
    AddAmicus = id
    mAddedAmici = mAddedAmici + 1
    mAddedIds = mAddedIds & " " & CB_Schema.ShowId("Amici", id)
End Function

' Keeps a name the book didn't have for this amicus, so it matches next time.
Public Sub AddAlias(ByVal store As Object, ByVal amicusId As Long, ByVal name As String)
    Dim have As Collection, i As Long, key As String
    key = CB_Text.NormalName(name)
    If Len(key) = 0 Then Exit Sub
    If CB_Text.NormalName(store.Find("Amici", amicusId).GetText("AmicusName")) = key Then Exit Sub
    Set have = store.RowsWith("Aliases", "AmicusID", amicusId)
    For i = 1 To have.Count
        If CB_Text.NormalName(have.Item(i).GetText("AliasName")) = key Then Exit Sub
    Next i
    store.Insert "Aliases", CB_Schema.RowOf("AmicusID", amicusId, "AliasName", name)
End Sub

Public Sub AddNote(ByVal store As Object, ByVal table As String, ByVal id As Long, ByVal note As String)
    Dim old As String
    If Len(note) = 0 Then Exit Sub
    old = store.Find(table, id).GetText("Notes")
    If InStr(old, note) > 0 Then Exit Sub
    If Len(old) > 0 Then note = old & vbLf & note
    store.Update table, id, CB_Schema.RowOf("Notes", note)
End Sub

Private Sub FillBlank(ByVal store As Object, ByVal table As String, ByVal id As Long, ByVal column As String, ByVal value As String)
    If Len(value) = 0 Then Exit Sub
    If Len(store.Find(table, id).GetText(column)) = 0 Then store.Update table, id, CB_Schema.RowOf(column, value)
End Sub

' ---------------------------------------------------------------- people

Private Function HasPrimary(ByVal store As Object, ByVal amicusId As Long) As Boolean
    Dim people As Collection, i As Long
    Set people = store.RowsWith("People", "AmicusID", amicusId)
    For i = 1 To people.Count
        If CB_Schema.IsYes(people.Item(i).GetText("IsPrimary")) And people.Item(i).GetText("Status") = "Current" Then HasPrimary = True
    Next i
End Function

Private Function AddPerson(ByVal store As Object, ByVal amicusId As Long, ByVal contact As String, ByVal title As String, ByVal email As String, ByVal phone As String, ByVal confirmed As String, ByVal added As String) As Long
    Dim r As TMMap, id As Long
    Set r = CB_Text.SplitPerson(contact)
    r.Add "AmicusID", amicusId
    r.Add "Title", title
    r.Add "Email", email
    r.Add "Phone", phone
    r.Add "Status", "Current"
    r.Add "IsPrimary", "yes"
    If HasPrimary(store, amicusId) Then r.Add "IsPrimary", "no"
    r.Add "LastConfirmed", confirmed
    r.Add "Added", added
    r.Add "Updated", CB_Schema.Today()
    id = store.Insert("People", r)
    AddPerson = id
    mAddedPeople = mAddedPeople + 1
    mAddedIds = mAddedIds & " " & CB_Schema.ShowId("People", id)
End Function

' Adds or updates the row's contact and returns its Person ID, 0 when the row has none.
Private Function SaveContact(ByVal store As Object, ByVal amicusId As Long, ByVal row As TMMap, ByVal caseDate As String) As Long
    Dim p As TMMap, contact As String, title As String, changes As TMMap
    contact = row.GetText("Contact")
    title = row.GetText("Role")
    If store.Find("Amici", amicusId).GetText("Kind") = "Individual" And row.GetText("Kind") <> "person" Then
        If Len(contact) = 0 Then contact = row.GetText("Name")
        If Len(title) = 0 And CB_Text.NormalPerson(contact) = CB_Text.NormalPerson(row.GetText("Name")) Then title = "Self"
    End If
    If Len(contact & row.GetText("Email")) = 0 Then
        If Len(title & row.GetText("Phone")) > 0 Then AddNote store, "Amici", amicusId, "Contact without a name: " & Trim$(title & " " & row.GetText("Phone"))
        Exit Function
    End If
    Set p = CB_Propose.FindPerson(store, amicusId, contact, row.GetText("Email"))
    If p Is Nothing Then
        SaveContact = AddPerson(store, amicusId, contact, title, row.GetText("Email"), row.GetText("Phone"), caseDate, AddedOn(row))
        Exit Function
    End If
    SaveContact = p.Item("PersonID")
    Set changes = New TMMap
    If Len(row.GetText("Email")) > 0 And LCase$(row.GetText("Email")) <> LCase$(p.GetText("Email")) And Not IsEarlier(p, row.GetText("Email")) Then
        If Len(p.GetText("Email")) = 0 Or CB_Schema.IsYes(row.GetText("TakeChanges")) Then
            ChangeEmail p, row.GetText("Email"), changes
        Else
            changes.Add "PreviousEmails", WithPrevious(p.GetText("PreviousEmails"), row.GetText("Email"))
        End If
    End If
    If title <> "Self" Then TakeText p, "Title", title, row, changes
    TakeText p, "Phone", row.GetText("Phone"), row, changes
    If Len(p.GetText("FirstName") & p.GetText("LastName")) = 0 And Len(contact) > 0 Then CopyName contact, changes
    If caseDate > p.GetText("LastConfirmed") Then changes.Add "LastConfirmed", caseDate
    If changes.Count > 0 Then
        changes.Add "Updated", CB_Schema.Today()
        store.Update "People", SaveContact, changes
        If changes.Exists("Email") Then CB_Schema.LogChange store, "edit", CB_Schema.ShowId("People", SaveContact), p.GetText("Email"), changes.GetText("Email")
    End If
End Function

' The person named on a row who takes the place of oldId: found at the amicus, or added.
Public Function SaveNewContact(ByVal store As Object, ByVal amicusId As Long, ByVal oldId As Long, ByVal row As TMMap) As Long
    Dim p As TMMap, id As Long, email As String, changes As TMMap
    email = LCase$(Trim$(row.GetText("Email")))
    Set p = CB_Propose.FindPerson(store, amicusId, row.GetText("Contact"), email)
    If Not p Is Nothing Then id = p.Item("PersonID")
    If id = 0 Or id = oldId Then
        ' An address both use finds the one who is replaced.
        id = AddPerson(store, amicusId, row.GetText("Contact"), row.GetText("Role"), email, row.GetText("Phone"), "", CB_Schema.Today())
        CB_Schema.LogChange store, "add", CB_Schema.ShowId("People", id), "", Trim$(row.GetText("Contact") & " " & email)
    Else
        Set changes = New TMMap
        If Len(email) > 0 And email <> LCase$(p.GetText("Email")) Then
            NewEmail p, email, changes
            If p.GetText("Status") <> "Current" Then changes.Add "Status", "Current"
        End If
        If Len(row.GetText("Role")) > 0 And row.GetText("Role") <> p.GetText("Title") Then changes.Add "Title", row.GetText("Role")
        If Len(row.GetText("Phone")) > 0 And row.GetText("Phone") <> p.GetText("Phone") Then changes.Add "Phone", row.GetText("Phone")
        If changes.Count > 0 Then
            changes.Add "Updated", CB_Schema.Today()
            store.Update "People", id, changes
        End If
    End If
    SaveNewContact = id
End Function

Public Sub CopyName(ByVal contact As String, ByVal changes As TMMap)
    Dim n As TMMap
    Set n = CB_Text.SplitPerson(contact)
    changes.Add "Prefix", n.GetText("Prefix")
    changes.Add "FirstName", n.GetText("FirstName")
    changes.Add "LastName", n.GetText("LastName")
End Sub

Private Sub TakeText(ByVal p As TMMap, ByVal column As String, ByVal value As String, ByVal row As TMMap, ByVal changes As TMMap)
    If Len(value) = 0 Or value = p.GetText(column) Then Exit Sub
    If Len(p.GetText(column)) = 0 Or CB_Schema.IsYes(row.GetText("TakeChanges")) Then changes.Add column, value
End Sub

' The same for an address that somebody gives today, by hand or on a reviewed sheet.
Public Sub NewEmail(ByVal p As TMMap, ByVal email As String, ByVal changes As TMMap)
    ChangeEmail p, email, changes
    If Len(email) > 0 Then changes.Add "LastConfirmed", CB_Schema.Today()
End Sub

' A new address: the old one is kept, and what was checked about it no longer applies.
Public Sub ChangeEmail(ByVal person As TMMap, ByVal email As String, ByVal changes As TMMap)
    changes.Add "Email", email
    If Len(person.GetText("Email")) > 0 Then changes.Add "PreviousEmails", WithPrevious(person.GetText("PreviousEmails"), person.GetText("Email"))
    changes.Add "EmailStatus", ""
    changes.Add "EmailReason", ""
    changes.Add "EmailScore", ""
    changes.Add "EmailChecked", ""
    changes.Add "EmailCheckedBy", ""
End Sub

' An address the person had before the one they have now: a sheet that still shows it is old.
Public Function IsEarlier(ByVal person As TMMap, ByVal email As String) As Boolean
    If Len(email) = 0 Or Len(person.GetText("Email")) = 0 Then Exit Function
    IsEarlier = InStr("; " & LCase$(person.GetText("PreviousEmails")) & ";", "; " & LCase$(email) & ";") > 0
End Function

Public Function WithPrevious(ByVal previous As String, ByVal email As String) As String
    WithPrevious = previous
    If Len(email) = 0 Or InStr("; " & LCase$(previous) & ";", "; " & LCase$(email) & ";") > 0 Then Exit Function
    If Len(previous) > 0 Then WithPrevious = previous & "; "
    WithPrevious = WithPrevious & email
End Function

' Addresses found beside the contact's own become contacts without a name, never the primary one
' while there is another.
Private Sub SaveExtraEmails(ByVal store As Object, ByVal amicusId As Long, ByVal row As TMMap)
    Dim list As Collection, i As Long, id As Long
    Set list = CB_Text.EmailsIn(row.GetText("ExtraEmails"))
    For i = 1 To list.Count
        If CB_Propose.FindPerson(store, amicusId, "", list.Item(i)) Is Nothing Then
            id = AddPerson(store, amicusId, "", "", list.Item(i), "", "", AddedOn(row))
            AddNote store, "People", id, "Address found in the notes of an imported sheet"
        End If
    Next i
End Sub

' ---------------------------------------------------------------- case history

' The amicus's listing on a case in one role, or Nothing.
Public Function FindListing(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal role As String) As TMMap
    Dim all As Collection, i As Long
    Set FindListing = Nothing
    Set all = store.RowsWith("Listings", "AmicusID", amicusId)
    For i = 1 To all.Count
        If all.Item(i).Item("CaseID") = caseId And all.Item(i).GetText("Role") = role Then
            Set FindListing = all.Item(i)
            Exit Function
        End If
    Next i
End Function

Public Function WithId(ByVal ids As String, ByVal id As Long) As String
    WithId = ids
    If id = 0 Or InStr(";" & ids & ";", ";" & id & ";") > 0 Then Exit Function
    If Len(ids) > 0 Then WithId = ids & ";"
    WithId = WithId & id
End Function

Private Sub SaveListing(ByVal store As Object, ByVal caseId As Long, ByVal amicusId As Long, ByVal personId As Long, ByVal category As String, ByVal row As TMMap, ByVal sourceFile As String)
    Dim l As TMMap, r As TMMap, better As Boolean
    Set l = FindListing(store, caseId, amicusId, "Listed by us")
    Set r = New TMMap
    If l Is Nothing Then
        r.Add "CaseID", caseId
        r.Add "AmicusID", amicusId
        r.Add "Role", "Listed by us"
        r.Add "Category", category
        r.Add "Outcome", "Listed"
        If Len(row.GetText("Outcome")) > 0 Then r.Add "Outcome", row.GetText("Outcome")
        r.Add "FilingText", row.GetText("Filing")
        r.Add "SourceFile", sourceFile
        r.Add "SourceRow", row.GetText("SheetRow")
        r.Add "PersonIDs", WithId("", personId)
        r.Add "OnList", "yes"
        r.Add "Picked", WithId("", personId)
        r.Add "Updated", CB_Schema.Today()
        store.Insert "Listings", r
        mListed = mListed + 1
        mNewLists.Add CStr(amicusId), True
    Else
        If row.GetText("Kind") <> "person" And ActionWord(row.GetText("Action")) <> "with" Then mAlready = mAlready + 1
        If Len(row.GetText("Outcome")) > 0 And row.GetText("Outcome") <> l.GetText("Outcome") Then
            ' A later sheet corrects the outcome; another contact's row on this one only raises it.
            better = CB_Merge.OutcomeRank(row.GetText("Outcome")) > CB_Merge.OutcomeRank(l.GetText("Outcome"))
            If better Or (row.GetText("Outcome") <> "Listed" And Not mTouched.Exists(CStr(amicusId))) Then r.Add "Outcome", row.GetText("Outcome")
        End If
        If WithId(l.GetText("PersonIDs"), personId) <> l.GetText("PersonIDs") Then r.Add "PersonIDs", WithId(l.GetText("PersonIDs"), personId)
        If mNewLists.Exists(CStr(amicusId)) And WithId(l.GetText("Picked"), personId) <> l.GetText("Picked") Then r.Add "Picked", WithId(l.GetText("Picked"), personId)
        If CB_Lists.IsOff(l) Then r.Add "OnList", "yes"
        If Len(row.GetText("Filing")) > 0 And InStr(l.GetText("FilingText"), row.GetText("Filing")) = 0 Then
            r.Add "FilingText", Trim$(l.GetText("FilingText") & " " & row.GetText("Filing"))
        End If
        If Len(l.GetText("Category")) = 0 And Len(category) > 0 Then r.Add "Category", category
        If r.Count > 0 Then
            r.Add "Updated", CB_Schema.Today()
            store.Update "Listings", l.Item("ListingID"), r
        End If
    End If
    mTouched.Add CStr(amicusId), True
End Sub

Public Sub SavePastCases(ByVal store As Object, ByVal amicusId As Long, ByVal row As TMMap, ByVal sourceFile As String)
    Dim names As Collection, i As Long, id As Long, r As TMMap
    Set names = CB_Import.Parts(row.GetText("PastCases"))
    For i = 1 To names.Count
        id = CB_Cases.PastCase(store, names.Item(i))
        If FindListing(store, id, amicusId, "Filed amicus brief") Is Nothing Then
            Set r = CB_Schema.RowOf("CaseID", id, "AmicusID", amicusId, "Role", "Filed amicus brief", "SourceFile", sourceFile)
            r.Add "SourceRow", row.GetText("SheetRow")
            r.Add "Updated", CB_Schema.Today()
            store.Insert "Listings", r
        End If
    Next i
End Sub
