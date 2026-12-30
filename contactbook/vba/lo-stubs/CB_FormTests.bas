Attribute VB_Name = "CB_FormTests"
' Tests of the Find or edit window's own code (vba/CBForm.txt), for LibreOffice only, on
' templatemerge's stand-in controls. Never import this file into Outlook.
Option Explicit

Private mForm As CBForm
Private mStore As CBFakeStore
Private mAnswers As CBFakeAnswers
Private mZed As Long

Public Function RunForm() As String
    CB_T.Reset
    CB_Schema.FixedToday = "2026-12-23"
    On Error GoTo Failed
    Set mStore = CB_TestPropose.SmallBook()
    Set mAnswers = New CBFakeAnswers
    Set CB_Ask.Fake = mAnswers
    Set CB_Main.FakeState = New TMMap
    CB_Main.FakeState.Add "Book", "/books/Main.accdb"
    Set CB_Main.FakeStore = mStore
    Set CB_Excel.FakeExcel = Application
    CB_TestScreens.Begin
    Set mForm = New CBForm
    Look
    Fits
    Typing
    Saving
    MergingAmici
    MergingPeople
    Duplicates
    Deleting
    RunForm = CB_T.Summary()
    Exit Function
Failed:
    CB_T.Stopped Err.Description
    RunForm = CB_T.Summary()
End Function

Private Sub TypeText(ByVal text As String)
    mForm.Ctl("txtSearch").Text = text
    mForm.txtSearch_Change
End Sub

Private Function Found() As String
    Dim l As Object, i As Long, s As String
    Set l = mForm.Ctl("lstFound")
    For i = 0 To l.ListCount - 1
        s = s & l.Cell(i, 0) & " " & l.Cell(i, 1) & "|"
    Next i
    Found = s
End Function

Private Function Said() As String
    Said = mForm.Ctl("lblStatus").Caption
End Function

Private Sub Look()
    Dim names As Variant, i As Long, fr As Object
    CB_T.Start "Look"
    names = Split("btnNew 10 404 90|btnDuplicates 106 404 96|btnApplyMerges 208 404 86|btnSave 310 204 78|btnMergeAmicus 569 204 100|btnDeleteAmicus 674 204 80|btnNewPerson 310 434 78|btnMergePerson 474 434 100|btnDeletePerson 579 434 80|btnClose 674 434 80", "|")
    For i = 0 To UBound(names)
        Set fr = mForm.Ctl(Split(names(i), " ")(0)).Parent
        CB_T.Eq Mid$(fr.Name, 4) & " " & fr.Left & " " & fr.Top & " " & fr.Width & " " & fr.Height, names(i) & " 22"
    Next i
    CB_T.Eq Hex$(mForm.Ctl("btnSave").BackColor) & " " & Hex$(mForm.Ctl("btnSavePerson").BackColor) & " " & Hex$(mForm.Ctl("btnNew").BackColor), "4F3116 4F3116 FFFFFF"
    CB_T.Eq Hex$(mForm.Host.BackColor) & " " & Hex$(mForm.Ctl("lblBand").BackColor) & " " & mForm.Ctl("lblBand").Height, "FFFFFF 4F3116 32"
    CB_T.EqNote Hex$(mForm.Ctl("lblFind10x10").ForeColor) & " " & Hex$(mForm.Ctl("lblName310x10").BackColor), "FFFFFF 4F3116", "readable on the band"
    CB_T.Eq mForm.Ctl("lstFound").BorderStyle & " " & mForm.Ctl("chkPrimary").SpecialEffect & " " & mForm.Ctl("cboKind").Font.Name, "1 0 Segoe UI"
    CB_T.EqNote mForm.Ctl("lstFound").IntegralHeight & " " & mForm.Ctl("lstPeople").Font.Size, "False 8", "lists keep their height and nearly all their rows"
End Sub

Private Sub Typing()
    CB_T.Start "ReadOnceAtTheStart"
    mStore.Insert "Aliases", CB_Schema.RowOf("AmicusID", 10002, "AliasName", "Quux")
    TypeText "quux"
    CB_T.EqNote Found(), "", "the book isn't read at every letter"

    CB_T.Start "Typing"
    TypeText "e"
    CB_T.Has Found(), "A10001 Example Rights League|"
    TypeText "leag"
    CB_T.Eq Found(), "A10001 Example Rights League|"
    CB_T.Eq Said(), "1 found."
    TypeText "dee@"
    CB_T.Eq Found(), "A10002 Prof. Dee Lane|"
    TypeText "zz"
    CB_T.Eq Found() & Said(), "0 found."
    TypeText ""
    CB_T.Eq Found() & Said(), ""

    CB_T.Start "UnsavedTextStays"
    TypeText "poe"
    mForm.Ctl("lstFound").ListIndex = 0
    mForm.lstFound_Click
    CB_T.Eq mForm.Ctl("txtAmicusName").Text & "|" & mForm.Ctl("txtLastName").Text, "Example Rights League|Poe"
    mForm.Ctl("txtNotes").Text = "half typed"
    TypeText "lane"
    CB_T.Eq mForm.Ctl("txtAmicusName").Text & "|" & mForm.Ctl("txtNotes").Text, "Example Rights League|half typed"
End Sub

Private Sub Saving()
    CB_T.Start "FoundAfterASave"
    mForm.Ctl("txtNotes").Text = ""
    mForm.Ctl("cboKind").Text = "Organization"
    mForm.Ctl("cboStatus").Text = "Active"
    mForm.Ctl("txtAmicusName").Text = "Sample Liberty Fund"
    TypeText "sample"
    CB_T.Eq Found(), ""
    mForm.btnSave_Click
    CB_T.Eq Said(), "Saved A10001."
    CB_T.EqNote Found(), "A10001 Sample Liberty Fund|", "without typing again"
    CB_T.Eq mStore.Find("Amici", 10001).GetText("AmicusName"), "Sample Liberty Fund"

    CB_T.Start "DateAdded"
    mForm.Ctl("txtAdded").Text = "2024-03-15"
    mForm.btnSave_Click
    CB_T.Eq mStore.Find("Amici", 10001).GetText("Added"), "2024-03-15"
    Pick "lstPeople", "P10001"
    mForm.Ctl("cboPersonStatus").Text = "Current"        ' the stand-in list doesn't show what was chosen for it
    mForm.Ctl("txtPersonAdded").Text = "2023"
    mForm.btnSavePerson_Click
    CB_T.Eq Said(), "Saved P10001."
    CB_T.Eq mStore.Find("People", 10001).GetText("Added") & " " & mForm.Ctl("txtPersonAdded").Text, "2023-01-01 2023-01-01"
    mForm.btnNewPerson_Click
    CB_T.EqNote mForm.Ctl("txtPersonAdded").Text, "2026-12-23", "today for a new one"
End Sub

Private Sub Fits()
    Dim items As Collection, i As Long, j As Long, c As Object, d As Object
    CB_T.Start "Fits"
    Set items = mForm.Host.Controls.Items
    For i = 1 To items.Count
        Set c = items.Item(i)
        If InPlace(c) Then CB_T.Truth c.Left >= 0 And c.Left + c.Width <= mForm.Host.InsideWidth() And c.Top >= 0 And c.Top + c.Height <= mForm.Host.InsideHeight() + 6, c.Name & " fits in the window"
        For j = i + 1 To items.Count
            Set d = items.Item(j)
            If InPlace(c) And InPlace(d) Then If c.Left < d.Left + d.Width And d.Left < c.Left + c.Width And c.Top < d.Top + d.Height And d.Top < c.Top + c.Height Then CB_T.Truth False, c.Name & " covers " & d.Name
        Next j
    Next i
End Sub

Private Function InPlace(ByVal c As Object) As Boolean
    InPlace = c.Name <> "lblBand" And Left$(c.Name, 3) <> "btn"
End Function

Private Sub Pick(ByVal listName As String, ByVal id As String)
    Dim l As Object, i As Long
    Set l = mForm.Ctl(listName)
    For i = 0 To l.ListCount - 1
        If l.Cell(i, 0) = id Then
            l.ListIndex = i
            CallByName mForm, listName & "_Click", VbMethod
            Exit Sub
        End If
    Next i
    CB_T.Truth False, id & " isn't in " & listName
End Sub

Private Sub MergingAmici()
    Dim id As Long, before As String
    CB_T.Start "MergingAmici"
    mZed = mStore.Insert("Amici", CB_Schema.RowOf("AmicusName", "Zed Clinic", "Kind", "Organization", "Status", "Active"))
    mStore.Insert "People", CB_Schema.RowOf("AmicusID", mZed, "FirstName", "Anne", "LastName", "Po", "Email", "ann@new.example")
    id = mStore.Insert("Amici", CB_Schema.RowOf("AmicusName", "Smaple Liberty Fund", "Kind", "Organization", "Status", "Active"))
    mForm.btnNew_Click
    mForm.btnMergeAmicus_Click
    CB_T.EqNote Said(), "Choose the amicus to keep first.", "a new one can't be merged"
    TypeText "lib"
    Pick "lstFound", "A10001"
    mForm.btnMergeAmicus_Click
    CB_T.Eq mForm.Ctl("btnMergeAmicus").Caption, "Merge into A10001"
    CB_T.Has Said(), "A10001 stays. Click its duplicate in the list"
    mForm.btnMergeAmicus_Click
    CB_T.EqNote Said() & mForm.Ctl("btnMergeAmicus").Caption, "Merge cancelled.Merge this amicus", "pressed on the same one"

    mForm.btnMergeAmicus_Click
    mForm.btnNew_Click
    mForm.Ctl("txtAmicusName").Text = "Smaple Lib Fund"
    mForm.btnSave_Click
    TypeText "lib"
    Pick "lstFound", "A" & (id + 1)
    CB_T.EqNote mForm.Ctl("btnMergeAmicus").Caption, "Merge into A10001", "searching and choosing keep it"
    before = mStore.Dump()
    mAnswers.Give "no"
    mForm.btnMergeAmicus_Click
    CB_T.Eq mStore.Dump() & Said(), before & "Cancelled."
    CB_T.EqNote mForm.Ctl("btnMergeAmicus").Caption, "Merge into A10001", "to pick another"
    mAnswers.Give "yes"
    mForm.btnMergeAmicus_Click
    CB_T.Has Said(), "is now part of A10001"
    CB_T.EqNote mForm.Ctl("txtAmicusName").Text & "|" & mForm.Ctl("btnMergeAmicus").Caption, "Sample Liberty Fund|Merge this amicus", "the one that stays is shown"
    CB_T.Has mForm.Ctl("txtAliases").Text, "Smaple Lib Fund"
    CB_T.EqNote Found(), "A10001 Sample Liberty Fund|A" & id & " Smaple Liberty Fund|", "the list is as the book is now"
End Sub

Private Sub MergingPeople()
    Dim id As Long, two As Long
    CB_T.Start "MergingPeople"
    two = mZed
    id = mStore.RowsWith("People", "AmicusID", two).Item(1).Item("PersonID")
    mForm.btnSave_Click
    mForm.btnNewPerson_Click
    mForm.btnMergePerson_Click
    CB_T.Eq Said(), "Choose the person to keep first."
    Pick "lstPeople", "P10001"
    mForm.btnMergePerson_Click
    CB_T.Eq mForm.Ctl("btnMergePerson").Caption, "Merge into P10001"
    CB_T.Has Said(), "They can be under another amicus"
    mForm.btnMergePerson_Click
    CB_T.Eq Said() & mForm.Ctl("btnMergePerson").Caption, "Merge cancelled.Merge this person"
    mForm.btnMergePerson_Click
    mForm.btnMergeAmicus_Click
    CB_T.EqNote mForm.Ctl("btnMergePerson").Caption & "|" & mForm.Ctl("btnMergeAmicus").Caption, "Merge this person|Merge into A10001", "one at a time"
    mForm.btnMergeAmicus_Click
    mForm.btnMergePerson_Click
    mAnswers.Give "yes"
    mForm.btnDuplicates_Click
    TypeText "zed"
    Pick "lstFound", "A" & two
    Pick "lstPeople", "P" & id
    mForm.btnMergePerson_Click
    CB_T.EqNote Said(), "Nothing is merged yet. In Excel, type what to keep under Keep, then press Apply merges here.", "with no message box behind Excel"
    CB_T.EqNote mForm.Ctl("btnMergePerson").Caption, "Merge this person", "the sheet has both now"
    mAnswers.Give "yes"
    mForm.btnApplyMerges_Click
    CB_T.Has Said() & mAnswers.Told, "P" & id & " is now part of P10001 Ann Poe"
    CB_T.Eq mStore.Find("People", id).GetText("Status"), "Merged"
    CB_T.EqNote mForm.Ctl("lstPeople").ListCount, 0, "gone from the amicus shown"
End Sub

Private Sub Duplicates()
    Dim shownNow As String
    CB_T.Start "Duplicates"
    CB_Main.FakeState.Add "MergeSheets", ""
    mForm.btnApplyMerges_Click
    CB_T.Has Said() & mAnswers.Told, "There is nothing to merge yet"
    mStore.Insert "Amici", CB_Schema.RowOf("AmicusName", "Zed Clinik", "Kind", "Organization", "Status", "Active")
    TypeText "zed"
    shownNow = mForm.Ctl("txtAmicusName").Text
    mForm.btnDuplicates_Click
    CB_T.EqNote Said(), "In Excel, type the ID to keep under Merged into, or Not the same. Then press Apply merges here.", "with no message box behind Excel"
    CB_T.EqNote mForm.Ctl("txtAmicusName").Text, shownNow, "what is shown stays"
    mForm.Ctl("txtNotes").Text = "half typed"
    mForm.btnApplyMerges_Click
    CB_T.Has Said(), "Nothing under Merged into"
    CB_T.EqNote mForm.Ctl("txtNotes").Text, "half typed", "nothing was merged, so nothing is read again"
End Sub

Private Sub Deleting()
    Dim id As Long, two As Long, before As String
    CB_T.Start "DeletingPeople"
    mForm.btnNew_Click
    mForm.btnDeleteAmicus_Click
    CB_T.Eq Said(), "Choose the amicus to delete first."
    mForm.btnDeletePerson_Click
    CB_T.Eq Said(), "Choose the person to delete first."
    mForm.Ctl("txtNotes").Text = ""
    mForm.Ctl("txtAmicusName").Text = "Mistake Institute"
    mForm.btnSave_Click
    id = mStore.Rows("Amici").Item(mStore.Rows("Amici").Count).Item("AmicusID")
    two = mStore.Insert("People", CB_Schema.RowOf("AmicusID", id, "FirstName", "Una", "LastName", "Wrong", "Email", "una@wrong.example"))
    mStore.Insert "People", CB_Schema.RowOf("AmicusID", id, "FirstName", "Ray", "LastName", "Right", "Email", "ray@right.example")
    TypeText "mistake"
    Pick "lstFound", "A" & id
    Pick "lstPeople", "P" & two
    before = mStore.Dump()
    mAnswers.Give "no"
    mForm.btnDeletePerson_Click
    CB_T.Eq mStore.Dump() & Said(), before & "Cancelled."
    CB_T.EqNote mForm.Ctl("txtLastName").Text, "Wrong", "still shown"
    mForm.btnMergePerson_Click
    mForm.Ctl("txtNotes").Text = "half typed"
    mAnswers.Give "yes"
    mForm.btnDeletePerson_Click
    CB_T.Has mAnswers.Asked, "Delete P" & two & " Una Wrong"
    CB_T.Eq Said(), "Deleted P" & two & " Una Wrong."
    CB_T.EqNote mForm.Ctl("lstPeople").ListCount & mForm.Ctl("txtLastName").Text & "|" & mForm.Ctl("txtNotes").Text, "1Right|half typed", "the next person, and what was typed stays"
    CB_T.EqNote mForm.Ctl("btnMergePerson").Caption, "Merge this person", "they were to be kept in a merge"
    TypeText "una"
    CB_T.Eq Found(), ""

    CB_T.Start "DeletingAmici"
    TypeText "mistake"
    mForm.btnMergeAmicus_Click
    mAnswers.Give "yes"
    mForm.btnDeleteAmicus_Click
    CB_T.Eq Said() & mAnswers.Told, "Deleted A" & id & " Mistake Institute, 1 person." & mAnswers.Told
    CB_T.EqNote Found() & mForm.Ctl("txtAmicusName").Text & mForm.Ctl("lstPeople").ListCount & mForm.Ctl("btnMergeAmicus").Caption, "0Merge this amicus", "blank, ready for the next"
    CB_T.Truth mStore.Find("Amici", id) Is Nothing, "gone"
End Sub
