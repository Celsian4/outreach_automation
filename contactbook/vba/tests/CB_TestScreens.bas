Attribute VB_Name = "CB_TestScreens"
' The sheets the person edits: with CBFakeSheetsFile in LibreOffice, and in the self-test with a
' real workbook in a hidden Excel.
Option Explicit

' Gives CB_Screens a sheets file to use. Returns the folder to pretend the book is in.
Public Function Begin() As String
    Dim f As CBSheetsFile
    CB_Screens.LetGo
    Begin = CB_TestExcel.TestFolder
    If Len(Begin) > 0 Then
        Set f = New CBSheetsFile
        f.Quiet = True
        Set CB_Screens.SheetsFile = f
    Else
        Begin = "/books"
        Set CB_Screens.SheetsFile = New CBFakeSheetsFile
    End If
End Function

Public Sub Finish()
    If Not CB_Screens.SheetsFile Is Nothing Then CB_Screens.SheetsFile.CloseFile
    CB_Screens.LetGo
End Sub

Public Function OnReal() As Boolean
    OnReal = (Len(CB_TestExcel.TestFolder) > 0)
End Function

' What the person types: straight into the open sheet, not saved.
Public Sub TypeIn(ByVal sheetName As String, ByVal r As Long, ByVal c As Long, ByVal text As String)
    CB_Screens.SheetsFile.Sheets().Item(sheetName).Cells(r, c).Value = text
End Sub

Public Function Cell(ByVal sheetName As String, ByVal r As Long, ByVal c As Long) As String
    Cell = CB_Screens.SheetsFile.Sheets().Item(sheetName).Cells(r, c).Value
End Function

' Closes the workbook without saving, as a person can.
Public Sub CloseUnsaved()
    Dim wb As Object
    If OnReal() Then
        Set wb = CB_Screens.SheetsFile.Sheets().Item(1).Parent
        wb.Close False
    Else
        CB_Screens.SheetsFile.Forget
    End If
End Sub

Private Function ReadError(ByVal name As String, ByVal mark As String) As String
    Dim g As CBGrid
    On Error GoTo Failed
    Set g = CB_Screens.ReadBack(name, mark)
    Exit Function
Failed:
    ReadError = Err.Description
End Function

Private Function SamePlace(ByVal fullName As String, ByVal path As String) As Boolean
    Dim f As CBSheetsFile
    Set f = New CBSheetsFile
    SamePlace = f.SamePlace(fullName, path)
End Function

Private Function Small(ByVal word As String) As CBGrid
    Dim g As CBGrid
    Set g = New CBGrid
    g.Init 2
    g.AddRow Array("Action", "Name")
    g.AddRow Array("New", word)
    Set Small = g
End Function

Public Sub Run()
    Dim folder As String, book As String, mark As String, fake As Object
    On Error GoTo Failed
    CB_T.Start "SheetsNeedABook"
    folder = Begin()
    CB_T.Eq ReadError("Review", "x"), "Press New or open book first."

    CB_T.Start "SheetsWorkbook"
    book = TM_Util.PathJoin(folder, "Trial.accdb")
    mark = CB_Flow.StampText(book, "C1001")
    CB_Screens.UseBook book
    CB_T.Eq CB_Screens.PathFor(book), TM_Util.PathJoin(folder, "Trial sheets.xlsx")
    CB_T.Eq ReadError("Review", mark), "There is no Review sheet yet. Make it with its button."
    CB_Screens.Show "Review", Small("Example Rights League"), mark, "Check the Action column."
    CB_T.Eq CB_Screens.ReadBack("review", mark).Text(2, 2), "Example Rights League"
    If OnReal() Then
        CB_T.Truth TM_Util.FileExists(TM_Util.PathJoin(folder, "Trial sheets.xlsx")), "saved beside the book"
    Else
        Set fake = CB_Screens.SheetsFile
        CB_T.Truth fake.IsSaved("/books/Trial sheets.xlsx"), "saved beside the book"
        CB_T.Eq fake.Fronted, "Review|Check the Action column."
        fake.Busy = True
        CB_T.Has ReadError("Review", mark), "Excel is busy"
        fake.Busy = False
    End If

    CB_T.Start "SameWorkbook"
    CB_T.Truth SamePlace("C:\Work\Contact Book sheets.xlsx", "c:\work\contact book sheets.xlsx"), "same path"
    CB_T.Truth Not SamePlace("D:\Work\Contact Book sheets.xlsx", "C:\Work\Contact Book sheets.xlsx"), "another drive"
    CB_T.Truth SamePlace("https://firm-my.sharepoint.com/personal/x/Documents/Work/Contact Book sheets.xlsx", "C:\Users\x\OneDrive - Firm\Work\Contact Book sheets.xlsx"), "on OneDrive"
    CB_T.Truth Not SamePlace("https://firm-my.sharepoint.com/personal/x/Documents/Old/Contact Book sheets.xlsx", "C:\Users\x\OneDrive - Firm\Work\Contact Book sheets.xlsx"), "another OneDrive folder"

    CB_T.Start "EditsCountWithoutSaving"
    TypeIn "Review", 2, 1, "Skip"
    CB_T.Eq CB_Screens.ReadBack("Review", mark).Under(2, "Action"), "Skip"

    CB_T.Start "WrongStamp"
    CB_T.Has ReadError("Review", CB_Flow.StampText(book, "C1002")), "The Review sheet was made for " & book & ", C1001, not for"

    CB_T.Start "ShownAgain"
    CB_Screens.Show "Review", Small("Sample Press Group"), mark, ""
    CB_Screens.Show "List", Small("x"), mark, ""
    CB_T.Eq CB_Screens.ReadBack("Review", mark).Text(2, 1) & CB_Screens.ReadBack("Review", mark).Text(2, 2), "NewSample Press Group"
    CB_Screens.Wipe "List"
    CB_T.Has ReadError("List", mark), "The List sheet is empty"

    CB_T.Start "ClosedInBetween"
    TypeIn "Review", 2, 1, "Skip"
    CloseUnsaved
    CB_T.Has ReadError("Review", mark), "had been closed, so nothing was done"
    CB_T.EqNote CB_Screens.ReadBack("Review", mark).Text(2, 1), "New", "open again as last saved"

    CB_T.Start "OneWorkbookPerBook"
    TypeIn "Review", 2, 1, "Skip"
    CB_Screens.UseBook TM_Util.PathJoin(folder, "Other.accdb")
    CB_T.Has ReadError("Review", mark), "There is no Review sheet yet"
    CB_Screens.UseBook book
    CB_T.Has ReadError("Review", mark), "had been closed"
    CB_T.EqNote CB_Screens.ReadBack("Review", mark).Text(2, 1), "Skip", "saved when the other book was opened"

    If OnReal() Then
        CB_T.Start "FoundAgainInExcel"            ' as after Outlook restarts
        TypeIn "Review", 2, 1, "Match A10001"
        FindAgain book
        CB_T.Eq CB_Screens.ReadBack("Review", mark).Text(2, 1), "Match A10001"
    End If
    Finish
    Exit Sub
Failed:
    CB_T.Stopped Err.Description
    Finish
End Sub

' A new CBSheetsFile knows nothing of the workbook that is still open. Excel stays alive only
' while something holds it, so the old one is kept until the new one has it.
Private Sub FindAgain(ByVal book As String)
    Dim old As Object, f As CBSheetsFile
    Set old = CB_Screens.SheetsFile
    Set f = New CBSheetsFile
    f.Quiet = True
    f.OpenFile CB_Screens.PathFor(book)
    Set CB_Screens.SheetsFile = f
End Sub
