VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBSheetsFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The workbook CB_Screens fills, open in an Excel of its own that stays open when the macro ends.
' Only this class opens, saves and closes it. Tests use CBFakeSheetsFile, with the same members.
Option Explicit

Private Const FRONT_SHEET As String = "Contact Book"

Public Quiet As Boolean      ' the self-test keeps Excel hidden

Private mExcel As Object
Private mBook As Object
Private mPath As String

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CBSheetsFile", text
End Sub

' Excel refuses every call while a cell is being typed in.
Private Function IsBusy(ByVal errorNumber As Long) As Boolean
    IsBusy = (errorNumber = &H800AC472 Or errorNumber = &H80010001 Or errorNumber = &H8001010A)
End Function

' Excel still has the workbook. Looked up by name: on OneDrive its full name is a web address.
Public Function IsOpen() As Boolean
    Dim wb As Object, number As Long
    If mExcel Is Nothing Or Len(mPath) = 0 Then Exit Function
    On Error Resume Next
    For Each wb In mExcel.Workbooks
        If LCase$(wb.Name) = LCase$(TM_Util.PathName(mPath)) Then IsOpen = True
    Next wb
    number = Err.Number
    On Error GoTo 0
    If IsBusy(number) Then Fail "Excel is busy. Press Enter in the cell you're typing in, then try again."
    If number <> 0 Then IsOpen = False
End Function

' Opens the workbook, making it the first time. True when Excel already had it open.
Public Function OpenFile(ByVal path As String) As Boolean
    If path = mPath Then OpenFile = IsOpen()
    If OpenFile Then Exit Function
    Set mBook = Nothing
    mPath = path
    If Not TM_Util.FileExists(path) Then
        MakeNew
    ElseIf InUse(path) Then
        FindInExcel
        OpenFile = True
    Else
        StartExcel
        Set mBook = mExcel.Workbooks.Open(path, 0)
    End If
End Function

Private Sub StartExcel()
    Dim n As Long, alive As Boolean
    If Not mExcel Is Nothing Then
        On Error Resume Next
        n = mExcel.Workbooks.Count
        alive = (Err.Number = 0)
        On Error GoTo 0
    End If
    If Not alive Then Set mExcel = CreateObject("Excel.Application")
    If Quiet Then
        mExcel.DisplayAlerts = False
    Else
        mExcel.Visible = True
        mExcel.UserControl = True        ' it stays open when the macro lets go of it
    End If
End Sub

Private Sub MakeNew()
    Dim failure As String
    On Error GoTo Failed
    StartExcel
    Set mBook = mExcel.Workbooks.Add
    mBook.Worksheets(1).Name = FRONT_SHEET
    mBook.Worksheets(1).Cells(1, 1).Value = "These sheets belong to the Contact Book. Edit them here, then go back to the Contact Book window in Outlook."
    mBook.SaveAs mPath, 51               ' .xlsx
    Exit Sub
Failed:
    failure = Err.Description
    On Error Resume Next
    mBook.Close False
    On Error GoTo 0
    Set mBook = Nothing
    Fail "Couldn't make " & TM_Util.PathName(mPath) & ": " & failure
End Sub

' Another program has the file open, or Excel has had it open since before Outlook restarted.
Private Function InUse(ByVal path As String) As Boolean
    Dim n As Integer
    On Error GoTo Failed
    n = FreeFile
    Open path For Binary Access Read Write Lock Read Write As #n
    Close #n
    Exit Function
Failed:
    InUse = (Err.Number = 70)            ' permission denied; anything else is for Excel to explain
End Function

Private Sub FindInExcel()
    On Error GoTo Failed
    Set mBook = GetObject(mPath)
    Set mExcel = mBook.Application
    Exit Sub
Failed:
    Set mBook = Nothing
    Fail TM_Util.PathName(mPath) & " is open somewhere the macro can't reach. Close it, then try again."
End Sub

Public Function Sheets() As Object
    Set Sheets = mBook.Worksheets
End Function

' What counts is the open sheet, so a save that fails isn't an error: Excel offers to save when
' the person closes it.
Public Sub SaveFile()
    On Error Resume Next
    mBook.Save
End Sub

' Saves and closes. If it can't be saved it stays open, so nothing typed is lost.
Public Sub CloseFile()
    If IsOpen() Then
        On Error Resume Next
        mBook.Save
        If Err.Number = 0 Then
            mBook.Close False
            If mExcel.Workbooks.Count = 0 Then mExcel.Quit
        End If
        On Error GoTo 0
    End If
    Forget
End Sub

' Lets go of Excel and leaves it as it is; OpenFile finds the workbook again.
Public Sub Forget()
    Set mBook = Nothing
    Set mExcel = Nothing
    mPath = ""
End Sub

' Brings a sheet to the front, "" for the one showing, with the next step in Excel's status bar
' ("" clears it).
Public Sub Front(ByVal sheetName As String, ByVal nextStep As String)
    On Error Resume Next
    If Len(sheetName) > 0 Then mBook.Worksheets(sheetName).Activate
    Status nextStep
    If Not Quiet Then TM_Win.BringToFront mExcel.Hwnd
End Sub

Public Sub Status(ByVal text As String)
    On Error Resume Next
    If Len(text) > 0 Then
        mExcel.StatusBar = "Contact Book: " & text
    Else
        mExcel.StatusBar = False
    End If
End Sub
