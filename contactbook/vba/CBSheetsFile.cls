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

' Excel still has the workbook. Looked up afresh each time: the person may have closed it and
' opened it again. (By number, because after a failed For Each VBA goes on into the loop.)
Public Function IsOpen() As Boolean
    Dim number As Long
    If mExcel Is Nothing Or Len(mPath) = 0 Then Exit Function
    IsOpen = FindIn(mExcel, number)
    If Not IsOpen And CB_Excel.IsBusy(number) Then Fail CB_Excel.Explain(number, "")
End Function

' Points mBook at the workbook if this Excel has it. number is the last error it gave.
Private Function FindIn(ByVal xl As Object, ByRef number As Long) As Boolean
    Dim books As Object, wb As Object, i As Long, n As Long, found As String
    On Error Resume Next
    Set books = xl.Workbooks
    n = books.Count
    number = Err.Number
    For i = 1 To n
        Err.Clear
        found = ""
        Set wb = books.Item(i)
        found = wb.FullName
        If Err.Number <> 0 Then number = Err.Number
        If SamePlace(found, mPath) Then
            Set mBook = wb
            FindIn = True
        End If
    Next i
End Function

' The same file. In a OneDrive folder Excel gives a web address, so there the last folder and the
' file name must agree.
Public Function SamePlace(ByVal fullName As String, ByVal path As String) As Boolean
    Dim a As String, b As String, parts As Variant, n As Long
    a = LCase$(fullName)
    b = LCase$(path)
    If Left$(a, 4) = "http" Then
        parts = Split(b, "\")
        n = UBound(parts)
        If n < 1 Then Exit Function
        b = "/" & parts(n - 1) & "/" & parts(n)
        SamePlace = (Right$(Replace(a, "%20", " "), Len(b)) = b)
    Else
        SamePlace = (Len(a) > 0 And a = b)
    End If
End Function

' Opens the workbook, making it the first time. True when Excel already had it open.
Public Function OpenFile(ByVal path As String) As Boolean
    If path = mPath Then OpenFile = IsOpen()
    If OpenFile Then Exit Function
    Set mBook = Nothing
    mPath = path
    If Not TM_Util.FileExists(path) Then
        MakeNew
    ElseIf InRunningExcel() Then
        OpenFile = True
    ElseIf InUse(path) Then
        FindByFile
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

' The Excel that Windows names first has it, as after Outlook restarted. On OneDrive this is the
' only way to tell: the file isn't locked there.
Private Function InRunningExcel() As Boolean
    Dim xl As Object, number As Long
    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    On Error GoTo 0
    If xl Is Nothing Then Exit Function
    InRunningExcel = FindIn(xl, number)
    If InRunningExcel Then Set mExcel = xl
End Function

' Somebody has this file open in Excel with changes that aren't saved.
Public Function HasUnsaved(ByVal path As String) As Boolean
    Dim xl As Object, number As Long, found As Boolean
    Forget
    mPath = path
    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    On Error GoTo 0
    If Not xl Is Nothing Then found = FindIn(xl, number)
    If Not found And CB_Excel.IsBusy(number) Then Fail CB_Excel.Explain(number, "")
    If Not found Then
        If InUse(path) Then
            FindByFile
            found = True
        End If
    End If
    If found Then HasUnsaved = Not mBook.Saved
    Forget
End Function

' Something has the file open for writing. (Programs that only read it, such as a virus scan or a
' backup, don't count.)
Private Function InUse(ByVal path As String) As Boolean
    Dim n As Integer
    On Error GoTo Failed
    n = FreeFile
    Open path For Binary Access Read Write Shared As #n
    Close #n
    Exit Function
Failed:
    InUse = (Err.Number = 70)            ' permission denied; anything else is for Excel to explain
End Function

' Another Excel has it. When none can be reached, GetObject opens the saved file itself, out of
' sight; what is in that isn't what is on somebody's screen, so it is closed again.
Private Sub FindByFile()
    Dim wb As Object, xl As Object, unseen As Boolean
    On Error GoTo Failed
    Set wb = GetObject(mPath)
    Set xl = wb.Application
    unseen = (Not wb.Windows(1).Visible) And wb.Saved
    If Not unseen Then
        Set mBook = wb
        Set mExcel = xl
        Exit Sub
    End If
    wb.Close False
    If xl.Workbooks.Count = 0 And Not xl.Visible Then xl.Quit
Failed:
    On Error GoTo 0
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
