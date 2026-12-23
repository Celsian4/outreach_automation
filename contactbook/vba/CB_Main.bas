Attribute VB_Name = "CB_Main"
' The buttons on the Home sheet. Each one asks what it needs, calls CB_Flow or CB_Edit, and shows
' the answer. Run ContactBookSetup once to make the Home sheet.
Option Explicit

Private Const APP As String = "ContactBook"
Private Const HOME_SHEET As String = "Home"

Private mStore As CBAdoStore

' ---------------------------------------------------------------- Home sheet

Public Sub ContactBookSetup()
    Dim ws As Object, i As Long
    On Error GoTo Failed
    Set ws = SheetNamed(HOME_SHEET)
    For i = ws.Buttons.Count To 1 Step -1
        ws.Buttons(i).Delete
    Next i
    ws.Cells(1, 1).Value = "Contact Book"
    ws.Cells(1, 1).Font.Size = 16
    ws.Cells(1, 1).Font.Bold = True
    ws.Columns(1).ColumnWidth = 20
    ws.Columns(2).ColumnWidth = 60
    ws.Range("B2:B7").NumberFormat = "@"
    ws.Cells(2, 1).Value = "Book"
    ws.Cells(3, 1).Value = "Case"
    ws.Cells(4, 1).Value = "Import under review"
    ws.Cells(5, 1).Value = "  for case"
    ws.Cells(6, 1).Value = "List is for case"
    AddButton ws, 1, 1, "New or open book", "CB_Main.OpenBook"
    AddButton ws, 1, 2, "Choose case", "CB_Main.ChooseCase"
    AddButton ws, 1, 3, "Find or edit", "CB_Start.ContactBookWindow"
    AddButton ws, 2, 1, "Import a sheet", "CB_Main.ImportSheet"
    AddButton ws, 2, 2, "Apply import", "CB_Main.ApplyImport"
    AddButton ws, 3, 1, "Find duplicates", "CB_Main.FindDuplicates"
    AddButton ws, 3, 2, "Apply merges", "CB_Main.ApplyMerges"
    AddButton ws, 4, 1, "List rules", "CB_Main.ShowRules"
    AddButton ws, 4, 2, "Build list", "CB_Main.BuildList"
    AddButton ws, 4, 3, "Export", "CB_Main.ExportList"
    AddButton ws, 5, 1, "Cases, tags, settings", "CB_Main.ShowTables"
    AddButton ws, 5, 2, "Save those sheets", "CB_Main.SaveTables"
    AddButton ws, 5, 3, "Book check", "CB_Main.CheckBook"
    ws.Activate
    Exit Sub
Failed:
    Complain
End Sub

Private Sub AddButton(ByVal ws As Object, ByVal line As Long, ByVal place As Long, ByVal text As String, ByVal macro As String)
    Dim b As Object
    Set b = ws.Buttons.Add(10 + (place - 1) * 150, 125 + (line - 1) * 34, 140, 26)
    b.Caption = text
    b.OnAction = macro
End Sub

Private Function SheetNamed(ByVal name As String) As Object
    Dim ws As Object
    For Each ws In ThisWorkbook.Worksheets
        If LCase$(ws.Name) = LCase$(name) Then
            Set SheetNamed = ws
            Exit Function
        End If
    Next ws
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = name
    Set SheetNamed = ws
End Function

' Shows a grid, marked in the heading after its last column with the book (and case) it is for.
Private Sub ShowGrid(ByVal name As String, ByVal g As CBGrid, ByVal caseId As Long)
    Dim ws As Object
    Set ws = SheetNamed(name)
    CB_Excel.PutGrid ws, g
    ws.Cells(1, g.ColCount() + 2).NumberFormat = "@"
    ws.Cells(1, g.ColCount() + 2).Value = CB_Flow.StampText(Book().Path(), CB_Schema.ShowId("Cases", caseId))
    ws.Activate
End Sub

' Reads a sheet back; refuses one made for another book or case.
Private Function GridFrom(ByVal name As String, ByVal caseId As Long) As CBGrid
    Dim g As CBGrid
    Set g = CB_Excel.GridOfSheet(SheetNamed(name), False)
    CB_Flow.CheckStamp g, CB_Flow.StampText(Book().Path(), CB_Schema.ShowId("Cases", caseId)), name
    Set GridFrom = g
End Function

Private Sub ClearSheet(ByVal name As String)
    SheetNamed(name).Cells.ClearContents
End Sub

Private Function HomeText(ByVal line As Long) As String
    HomeText = Trim$(CStr(SheetNamed(HOME_SHEET).Cells(line, 2).Value))
End Function

Private Sub SetHome(ByVal line As Long, ByVal text As String)
    SheetNamed(HOME_SHEET).Cells(line, 2).Value = text
End Sub

Private Sub GoHome()
    SheetNamed(HOME_SHEET).Activate
End Sub

Private Sub Complain()
    MsgBox Err.Description, vbExclamation, "Contact book"
End Sub

Private Sub Tell(ByVal text As String)
    MsgBox text, vbInformation, "Contact book"
End Sub

' ---------------------------------------------------------------- the book

' The open book, opening the one used last if need be.
Public Function Book() As CBAdoStore
    Dim path As String
    If Not mStore Is Nothing Then
        If Len(mStore.Path()) > 0 Then
            Set Book = mStore
            Exit Function
        End If
    End If
    path = GetSetting(APP, "Paths", "Book", "")
    If Len(path) = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Main", "Press New or open book first."
    Set mStore = New CBAdoStore
    mStore.Connect path
    SetHome 2, path
    Set Book = mStore
End Function

Public Sub OpenBook()
    Dim answer As Long, path As Variant, s As CBAdoStore
    On Error GoTo Failed
    answer = MsgBox("Open a contact book you already have?" & vbLf & vbLf & "Yes = open one, No = make a new one", vbYesNoCancel + vbQuestion, "Contact book")
    If answer = vbCancel Then Exit Sub
    Set s = New CBAdoStore
    If answer = vbYes Then
        path = Application.GetOpenFilename("Contact book (*.accdb),*.accdb", , "Open the contact book")
        If VarType(path) = vbBoolean Then Exit Sub
        s.Connect CStr(path)
    Else
        path = Application.GetSaveAsFilename("Contact Book.accdb", "Contact book (*.accdb),*.accdb", , "Where to keep the new contact book")
        If VarType(path) = vbBoolean Then Exit Sub
        s.CreateNew CStr(path)
    End If
    Set mStore = s
    SaveSetting APP, "Paths", "Book", CStr(path)
    SetHome 2, CStr(path)
    ' Anything on the sheets belongs to the book that was open before.
    SetHome 3, ""
    SetHome 4, ""
    SetHome 5, ""
    SetHome 6, ""
    Tell "The contact book is open: " & path
    Exit Sub
Failed:
    Complain
End Sub

Private Function CurrentCase() As Long
    If Len(HomeText(3)) > 0 Then CurrentCase = CaseIn(HomeText(3))
    If CurrentCase = 0 Then
        AskForCase
        If Len(HomeText(3)) > 0 Then CurrentCase = CaseIn(HomeText(3))
    End If
End Function

' The case a Home line names: "C1001 Doe v. Sample".
Private Function CaseIn(ByVal text As String) As Long
    If InStr(text, " ") > 0 Then CaseIn = CB_Flow.CaseFor(Book(), Left$(text, InStr(text, " ") - 1))
    If CaseIn = 0 Then CaseIn = CB_Flow.CaseFor(Book(), text)
End Function

Private Sub AskForCase()
    Dim text As String, id As Long
    text = Trim$(InputBox("Which case? Type its name or its ID (C1001). A new name adds the case.", "Contact book"))
    If Len(text) = 0 Then Exit Sub
    id = CB_Flow.CaseFor(Book(), text)
    If id = 0 Then
        If MsgBox("The book has no case """ & text & """. Add it?", vbYesNo + vbQuestion, "Contact book") <> vbYes Then Exit Sub
        id = CB_Flow.AddCase(Book(), text, InputBox("When was or is its amicus brief due, such as 2026-06-01? Imports use the date to tell older contact details from newer ones. Leave it blank if you don't know.", "Contact book"))
    End If
    SetHome 3, CB_Flow.CaseText(Book(), id)
End Sub

Public Sub ChooseCase()
    On Error GoTo Failed
    AskForCase
    Exit Sub
Failed:
    Complain
End Sub

' ---------------------------------------------------------------- import

Public Sub ImportSheet()
    Dim path As Variant, xl As Object, names As Collection, sheetName As String, g As CBGrid, both As TMMap, caseId As Long, failure As String
    On Error GoTo Failed
    If Len(HomeText(4)) > 0 Then
        If MsgBox("The import of " & HomeText(4) & " is still on the Review sheet and hasn't been applied. Replace it?", vbYesNo + vbQuestion, "Contact book") <> vbYes Then Exit Sub
    End If
    caseId = CurrentCase()
    If caseId = 0 Then Exit Sub
    If MsgBox("Import a past sheet for " & CB_Flow.CaseText(Book(), caseId) & "?", vbOKCancel + vbQuestion, "Contact book") <> vbOK Then Exit Sub
    path = Application.GetOpenFilename("Excel workbooks (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , "Choose the past-amicus sheet")
    If VarType(path) = vbBoolean Then Exit Sub
    Application.Cursor = 2                      ' xlWait
    Set xl = CB_Excel.NewHidden()
    Set names = CB_Excel.SheetNames(xl, CStr(path))
    sheetName = ""
    If names.Count > 1 Then
        Application.Cursor = -4143              ' xlDefault
        sheetName = PickSheet(names)
        If Len(sheetName) = 0 Then
            CB_Excel.CloseHidden xl
            Exit Sub
        End If
    ElseIf names.Count = 1 Then
        sheetName = names.Item(1)
    End If
    Set g = CB_Excel.ReadGrid(xl, CStr(path), sheetName)
    CB_Excel.CloseHidden xl
    Set both = CB_Flow.StartImport(Book(), g, caseId)
    ShowGrid "Categories", both.Item("Categories"), caseId
    ShowGrid "Review", both.Item("Review"), caseId
    SetHome 4, TM_Util.PathName(CStr(path))
    SetHome 5, CB_Flow.CaseText(Book(), caseId)
    Application.Cursor = -4143
    Tell "Nothing is saved yet. Check the Action column on the Review sheet and the Tags on the Categories sheet, then press Apply import on Home."
    Exit Sub
Failed:
    failure = Err.Description
    CB_Excel.CloseHidden xl
    Application.Cursor = -4143
    MsgBox failure, vbExclamation, "Contact book"
End Sub

Private Function PickSheet(ByVal names As Collection) As String
    Dim text As String, i As Long, answer As String
    For i = 1 To names.Count
        text = text & i & "  " & names.Item(i) & vbLf
    Next i
    answer = Trim$(InputBox("Which sheet? Type its number." & vbLf & vbLf & text, "Contact book", "1"))
    If Len(answer) = 0 Then Exit Function
    If IsNumeric(answer) Then
        If CLng(answer) >= 1 And CLng(answer) <= names.Count Then
            PickSheet = names.Item(CLng(answer))
            Exit Function
        End If
    End If
    Err.Raise CB_Schema.CB_ERROR, "CB_Main", "There is no sheet number " & answer & "."
End Function

Public Sub ApplyImport()
    Dim text As String, caseId As Long
    On Error GoTo Failed
    If Len(HomeText(4)) = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Main", "There is no import to apply. Press Import a sheet first."
    caseId = CaseIn(HomeText(5))
    text = CB_Flow.ApplyImport(Book(), GridFrom("Review", caseId), GridFrom("Categories", caseId), caseId, HomeText(4))
    SetHome 4, ""
    SetHome 5, ""
    ClearSheet "Review"
    ClearSheet "Categories"
    GoHome
    Tell text
    Exit Sub
Failed:
    Complain
End Sub

' ---------------------------------------------------------------- duplicates

Public Sub FindDuplicates()
    Dim g As CBGrid
    On Error GoTo Failed
    Set g = CB_Flow.DuplicatesGrid(Book())
    If g.RowCount() < 2 Then
        Tell "No likely duplicates."
        Exit Sub
    End If
    ShowGrid "Duplicates", g, 0
    Tell "For each pair, type the ID to keep under Merged into, or Not the same. Leave it blank to decide later. Then press Apply merges on Home."
    Exit Sub
Failed:
    Complain
End Sub

Public Sub ApplyMerges()
    Dim text As String
    On Error GoTo Failed
    text = CB_Flow.ApplyDuplicates(Book(), GridFrom("Duplicates", 0))
    ClearSheet "Duplicates"
    GoHome
    Tell text
    Exit Sub
Failed:
    Complain
End Sub

' ---------------------------------------------------------------- lists

Public Sub ShowRules()
    Dim caseId As Long
    On Error GoTo Failed
    caseId = CurrentCase()
    If caseId = 0 Then Exit Sub
    ShowGrid "List rules", CB_Flow.RulesGrid(Book(), caseId), caseId
    SetHome 6, CB_Flow.CaseText(Book(), caseId)
    ClearSheet "List"
    Exit Sub
Failed:
    Complain
End Sub

Public Sub BuildList()
    Dim list As TMMap, caseId As Long
    On Error GoTo Failed
    If Len(HomeText(6)) = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Main", "Press List rules first, and write at least one rule."
    caseId = CaseIn(HomeText(6))
    Set list = CB_Flow.BuildFromRules(Book(), GridFrom("List rules", caseId), caseId)
    ShowGrid "List", list.Item("List"), caseId
    Tell CB_Flow.ListSummary(list) & vbLf & vbLf & "Type or clear x beside the contacts to use, then press Export on Home."
    Exit Sub
Failed:
    Complain
End Sub

Public Sub ExportList()
    Dim fd As Object, xl As Object, text As String, failure As String, group As String, caseId As Long, picked As CBGrid
    On Error GoTo Failed
    If Len(HomeText(6)) = 0 Then Err.Raise CB_Schema.CB_ERROR, "CB_Main", "Build a list first."
    caseId = CaseIn(HomeText(6))
    Set picked = GridFrom("List", caseId)
    group = Trim$(InputBox("Group the case sheet by which tag group? (Type, Interest area, or one of your own)", "Contact book", "Type"))
    If Len(group) = 0 Then Exit Sub
    Set fd = Application.FileDialog(4)          ' msoFileDialogFolderPicker
    fd.Title = "Where to save the two new files"
    If fd.Show <> -1 Then Exit Sub
    Application.Cursor = 2
    Set xl = CB_Excel.NewHidden()
    text = CB_Flow.ExportList(Book(), xl, picked, caseId, CStr(fd.SelectedItems(1)), group)
    CB_Excel.CloseHidden xl
    Application.Cursor = -4143
    Tell text
    Exit Sub
Failed:
    failure = Err.Description
    CB_Excel.CloseHidden xl
    Application.Cursor = -4143
    MsgBox failure, vbExclamation, "Contact book"
End Sub

' ---------------------------------------------------------------- small tables and check

Public Sub ShowTables()
    Dim names As Variant, i As Long
    On Error GoTo Failed
    names = Split(CB_Edit.EDIT_TABLES, " ")
    For i = UBound(names) To 0 Step -1
        ShowGrid names(i), CB_Edit.TableGrid(Book(), names(i)), 0
    Next i
    Exit Sub
Failed:
    Complain
End Sub

Public Sub SaveTables()
    Dim names As Variant, i As Long, text As String, grids As TMMap
    On Error GoTo Failed
    names = Split(CB_Edit.EDIT_TABLES, " ")
    Set grids = New TMMap
    For i = 0 To UBound(names)
        grids.Add names(i), GridFrom(names(i), 0)
    Next i
    text = CB_Edit.SaveTables(Book(), grids)
    For i = 0 To UBound(names)
        ShowGrid names(i), CB_Edit.TableGrid(Book(), names(i)), 0        ' new rows now show their IDs
    Next i
    GoHome
    Tell text
    Exit Sub
Failed:
    Complain
End Sub

Public Sub CheckBook()
    Dim g As CBGrid
    On Error GoTo Failed
    Set g = CB_Flow.CheckGrid(Book())
    If g.RowCount() < 2 Then
        Tell "No problems found."
    Else
        ShowGrid "Book check", g, 0
    End If
    Exit Sub
Failed:
    Complain
End Sub

Public Sub ShowProfile(ByVal amicusId As Long)
    ShowGrid "Profile", CB_Reports.ProfileGrid(CB_Reports.Profile(Book(), amicusId)), 0
End Sub
