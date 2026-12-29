Attribute VB_Name = "CB_Screens"
' The sheets the person edits (Review, List and the others), in one plain workbook beside the
' contact book. The macro in Outlook fills them and reads them back as they stand, saved or not.
' The workbook holds no macros.
Option Explicit

Public SheetsFile As Object      ' a CBSheetsFile, or the tests' stand-in

Private mPath As String

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Screens", text
End Sub

' "Contact Book.accdb" keeps its sheets in "Contact Book sheets.xlsx" beside it.
Public Function PathFor(ByVal bookPath As String) As String
    PathFor = TM_Util.PathJoin(TM_Util.PathParent(bookPath), TM_Util.PathStem(bookPath) & " sheets.xlsx")
End Function

' The contact book whose sheets these are. Another book's are saved and closed.
Public Sub UseBook(ByVal bookPath As String)
    If PathFor(bookPath) = mPath Then Exit Sub
    If Not SheetsFile Is Nothing Then SheetsFile.CloseFile
    mPath = PathFor(bookPath)
End Sub

' When the window closes: Excel stays as it is.
Public Sub LetGo()
    If Not SheetsFile Is Nothing Then SheetsFile.Forget
    Set SheetsFile = Nothing
    mPath = ""
End Sub

' True when the sheets were already open.
Private Function MakeSureOpen() As Boolean
    If Len(mPath) = 0 Then Fail "Press New or open book first."
    If SheetsFile Is Nothing Then Set SheetsFile = New CBSheetsFile
    MakeSureOpen = SheetsFile.OpenFile(mPath)
End Function

Private Function FindSheet(ByVal name As String) As Object
    Dim ws As Object
    For Each ws In SheetsFile.Sheets()
        If LCase$(ws.Name) = LCase$(name) Then
            Set FindSheet = ws
            Exit Function
        End If
    Next ws
End Function

' Fills a sheet and brings it to the front with the next step in Excel's status bar.
Public Sub Show(ByVal name As String, ByVal g As CBGrid, ByVal mark As String, ByVal nextStep As String)
    Fill name, g, mark
    Front name, nextStep
End Sub

' Saves the sheets and brings one that is already filled to the front.
Public Sub Front(ByVal name As String, ByVal nextStep As String)
    SheetsFile.SaveFile
    SheetsFile.Front name, nextStep
End Sub

' Fills a sheet, marked in the heading after its last column with the book (and case) it is for.
' When a button fills several, only the last one is shown.
Public Sub Fill(ByVal name As String, ByVal g As CBGrid, ByVal mark As String)
    Dim ws As Object, all As Object
    MakeSureOpen
    Set ws = FindSheet(name)
    If ws Is Nothing Then
        Set all = SheetsFile.Sheets()
        Set ws = all.Add(After:=all.Item(all.Count))
        ws.Name = name
    End If
    CB_Excel.PutGrid ws, g
    ws.Cells(1, g.ColCount() + 2).NumberFormat = "@"
    ws.Cells(1, g.ColCount() + 2).Value = mark
End Sub

' Reads a sheet as it stands on the screen. Refuses one made for another book or case, and one
' that wasn't open: anything typed there since it was last saved is gone, so it needs another look.
Public Function ReadBack(ByVal name As String, ByVal mark As String) As CBGrid
    Dim ws As Object, wasOpen As Boolean, g As CBGrid
    wasOpen = MakeSureOpen()
    Set ws = FindSheet(name)
    If ws Is Nothing Then Fail "There is no " & name & " sheet yet. Make it with its button."
    If Not wasOpen Then HadBeenClosed name
    Set g = CB_Excel.GridOfSheet(ws, False)
    CB_Flow.CheckStamp g, mark, name
    Set ReadBack = g
End Function

Public Sub HadBeenClosed(ByVal name As String)
    SheetsFile.Front name, "Check this sheet, then press the button in Outlook again."
    Fail "The sheets had been closed, so nothing was done. They're open again as they were last saved. Check the " & name & " sheet, then press the button again."
End Sub

' A sheet as it stands, or Nothing when there is none for the mark's book and case. wasOpen is
' False when it had to be opened, as it was last saved.
Public Function ReadFor(ByVal name As String, ByVal mark As String, ByRef wasOpen As Boolean) As CBGrid
    Dim ws As Object, g As CBGrid
    Set ReadFor = Nothing
    wasOpen = MakeSureOpen()
    Set ws = FindSheet(name)
    If ws Is Nothing Then Exit Function
    Set g = CB_Excel.GridOfSheet(ws, False)
    If CB_Flow.IsFor(g, mark) Then Set ReadFor = g
End Function

' Empties a sheet that has been dealt with.
Public Sub Wipe(ByVal name As String)
    Dim ws As Object
    MakeSureOpen
    Set ws = FindSheet(name)
    If ws Is Nothing Then Exit Sub
    ws.Cells.ClearContents
    SheetsFile.SaveFile
    SheetsFile.Status ""
End Sub

' The Show sheets button.
Public Sub Look()
    MakeSureOpen
    SheetsFile.Front "", ""
End Sub
