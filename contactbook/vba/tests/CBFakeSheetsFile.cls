VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBFakeSheetsFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' CBSheetsFile without files, for LibreOffice: real sheets in a scratch document, and a "disk"
' that keeps what was last saved under each path. Same members and rules as CBSheetsFile.
Option Explicit

Public Fronted As String         ' the last sheet brought forward, and what was said with it
Public Busy As Boolean
Public Allow As Long             ' how many more times the sheets answer before Excel refuses; -1 = always

Private mDisk As TMMap           ' path -> TMMap of sheet name -> CBGrid
Private mBook As Object
Private mPath As String

Private Sub Class_Initialize()
    Set mDisk = New TMMap
    Allow = -1
End Sub

Public Function IsOpen() As Boolean
    If Busy Then Err.Raise CB_Schema.CB_ERROR, "CBFakeSheetsFile", "Excel is busy. Press Enter in the cell you're typing in, then try again."
    IsOpen = Not (mBook Is Nothing)
End Function

Public Function OpenFile(ByVal path As String) As Boolean
    Dim saved As TMMap, i As Long, ws As Object, xl As Object
    If path = mPath Then OpenFile = IsOpen()
    If OpenFile Then Exit Function
    mPath = path
    Set xl = Application                 ' LibreOffice's; Outlook's has no Workbooks, so it wouldn't compile there
    Set mBook = xl.Workbooks.Add
    mBook.Worksheets(1).Name = "Contact Book"
    If Not mDisk.Exists(path) Then
        SaveFile
        Exit Function
    End If
    Set saved = mDisk.Item(path)
    For i = 1 To saved.Count()
        If saved.KeyAt(i) <> "Contact Book" Then
            Set ws = mBook.Worksheets.Add(After:=mBook.Worksheets(mBook.Worksheets.Count))
            ws.Name = saved.KeyAt(i)
            CB_Excel.PutGrid ws, saved.Item(saved.KeyAt(i))
        End If
    Next i
End Function

Public Function Sheets() As Object
    If Allow = 0 Then Err.Raise &H800AC472, "Excel", "Automation error"
    If Allow > 0 Then Allow = Allow - 1
    Set Sheets = mBook.Worksheets
End Function

Public Sub SaveFile()
    Dim saved As TMMap, ws As Object
    Set saved = New TMMap
    For Each ws In mBook.Worksheets
        saved.Add CStr(ws.Name), CB_Excel.GridOfSheet(ws, False)
    Next ws
    mDisk.Add mPath, saved
End Sub

Public Function IsSaved(ByVal path As String) As Boolean
    IsSaved = mDisk.Exists(path)
End Function

Public Sub CloseFile()
    If IsOpen() Then SaveFile
    Forget
End Sub

Public Sub Forget()
    Set mBook = Nothing
    mPath = ""
End Sub

Public Sub Front(ByVal sheetName As String, ByVal nextStep As String)
    Fronted = sheetName & "|" & nextStep
End Sub

Public Sub Status(ByVal text As String)
End Sub
