Attribute VB_Name = "TM_Excel"
' The only module that touches Excel. Reads the control workbook in a hidden Excel, read-only,
' links not updated and its macros disabled, and closes it without saving on every path.
' Cell text is what Excel shows (Range.Text after AutoFit, in memory only); text cells are trimmed.
Option Explicit

Private Const ERROR_TEXTS As String = "|#N/A|#REF!|#VALUE!|#DIV/0!|#NAME?|#NUM!|#NULL!|#SPILL!|#CALC!|#GETTING_DATA|#FIELD!|#BLOCKED!|#CONNECT!|#BUSY!|#UNKNOWN!|"

' A fresh, hidden Excel that shows no alerts. Never reuses the person's own Excel.
Public Function NewHiddenExcel() As Object
    Dim xl As Object
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    On Error Resume Next
    xl.AutomationSecurity = 3      ' msoAutomationSecurityForceDisable: the workbook's macros never run
    xl.EnableEvents = False
    On Error GoTo 0
    Set NewHiddenExcel = xl
End Function

' Closes every workbook without saving and quits. Safe to call with Nothing or twice.
Public Sub CloseExcel(ByRef xl As Object)
    Dim i As Long
    If xl Is Nothing Then Exit Sub
    On Error Resume Next
    For i = xl.Workbooks.Count To 1 Step -1
        xl.Workbooks(i).Close False
    Next i
    xl.Quit
    On Error GoTo 0
    Set xl = Nothing
End Sub

' Excel's file picker for one workbook, starting at startPath; "" when cancelled.
Public Function PickWorkbook(ByVal xl As Object, ByVal startPath As String) As String
    Dim fd As Object
    Set fd = xl.FileDialog(3)       ' msoFileDialogFilePicker
    fd.Title = "Choose the TemplateMerge workbook"
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add "Excel workbooks", "*.xlsx;*.xlsm;*.xls"
    If Len(startPath) > 0 Then fd.InitialFileName = startPath
    If fd.Show = -1 Then PickWorkbook = fd.SelectedItems(1)
End Function

' A value Excel reports as an error. LibreOffice (the quick test stand-in) gives errors as
' numbers that only display as #N/A etc., so the display text is checked too.
Private Function IsErrorCell(ByVal v As Variant, ByVal shown As String) As Boolean
    If IsError(v) Then
        IsErrorCell = True
    ElseIf Not IsEmpty(v) And VarType(v) <> vbString Then
        IsErrorCell = (InStr(ERROR_TEXTS, "|" & shown & "|") > 0)
    End If
End Function

' One worksheet as display text, from A1 to the last used cell.
Public Function ReadSheet(ByVal ws As Object) As TMSheet
    Dim sheet As New TMSheet, used As Object, lastRow As Long, lastCol As Long, rng As Object
    Dim values As Variant, r As Long, c As Long, v As Variant, shown As String, isErr As Boolean
    Set used = ws.UsedRange
    lastRow = used.Row + used.Rows.Count - 1
    lastCol = used.Column + used.Columns.Count - 1
    If lastRow = 1 And lastCol = 1 Then
        If IsEmpty(ws.Cells(1, 1).Value) Then
            sheet.Init ws.Name, 0, 0
            Set ReadSheet = sheet
            Exit Function
        End If
    End If
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
    rng.Columns.AutoFit                       ' so numbers show in full, never ####; never saved
    sheet.Init ws.Name, lastRow, lastCol
    If lastRow = 1 And lastCol = 1 Then
        ReDim values(1 To 1, 1 To 1)
        values(1, 1) = rng.Value
    Else
        values = rng.Value
    End If
    For r = 1 To lastRow
        For c = 1 To lastCol
            v = values(r, c)
            isErr = False
            If IsEmpty(v) Then
                shown = ""
            ElseIf VarType(v) = vbString Then
                shown = TM_Util.StripPy(CStr(v))
            Else
                shown = CStr(rng.Cells(r, c).Text)
                isErr = IsErrorCell(v, shown)
            End If
            sheet.SetCell r, c, shown, isErr
        Next c
    Next r
    Set ReadSheet = sheet
End Function

' Every worksheet of the workbook at path, opened read-only in xl and closed again.
' Returns Nothing with err set when the file can't be opened.
Public Function ReadSheets(ByVal xl As Object, ByVal path As String, ByRef errMsg As String) As Collection
    Dim wb As Object, ws As Object, sheets As New Collection, failure As String
    On Error GoTo OpenFailed
    Set wb = xl.Workbooks.Open(path, 0, True)     ' UpdateLinks:=0, ReadOnly:=True
    On Error GoTo ReadFailed
    For Each ws In wb.Worksheets
        sheets.Add ReadSheet(ws)
    Next ws
    wb.Close False
    Set ReadSheets = sheets
    Exit Function
OpenFailed:
    errMsg = "Can't open " & TM_Util.PathName(path) & " as an Excel workbook (.xlsx): " & Err.Description
    Exit Function
ReadFailed:
    failure = Err.Description
    On Error Resume Next
    wb.Close False
    errMsg = "Can't read " & TM_Util.PathName(path) & ": " & failure
End Function

' The whole workbook as a TMBatch, or Nothing with err set (workbook.WorkbookError messages).
Public Function ReadWorkbook(ByVal xl As Object, ByVal path As String, ByRef err As String) As TMBatch
    Dim sheets As Collection, batch As TMBatch
    err = ""
    If Not TM_Util.FileExists(path) Then
        err = "Can't find the workbook " & path & "."
        Exit Function
    End If
    Set sheets = ReadSheets(xl, path, err)
    If sheets Is Nothing Then Exit Function
    Set batch = TM_Workbook.BatchFromSheets(path, sheets, err)
    If batch Is Nothing Then Exit Function
    batch.SavedAt = FileDateTime(path)
    Set ReadWorkbook = batch
End Function

' ReadWorkbook in a fresh hidden Excel that is always quit afterwards, whatever happens.
Public Function ReadWorkbookFresh(ByVal path As String, ByRef errMsg As String) As TMBatch
    Dim xl As Object
    errMsg = ""
    On Error GoTo Failed
    Set xl = NewHiddenExcel()
    Set ReadWorkbookFresh = ReadWorkbook(xl, path, errMsg)
    CloseExcel xl
    Exit Function
Failed:
    If xl Is Nothing Then
        errMsg = "Couldn't start Excel to read " & TM_Util.PathName(path) & ": " & Err.Description
    Else
        errMsg = "Excel stopped while reading " & TM_Util.PathName(path) & ": " & Err.Description
    End If
    Set ReadWorkbookFresh = Nothing
    CloseExcel xl
End Function
