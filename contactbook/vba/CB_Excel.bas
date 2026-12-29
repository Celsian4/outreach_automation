Attribute VB_Name = "CB_Excel"
' The only module that touches workbooks: sheets to grids, grids to sheets and new files.
' A sheet to import is opened read-only and closed without saving.
Option Explicit

Public FakeExcel As Object       ' tests put a stand-in here; otherwise a new Excel is started

' A fresh, hidden Excel with macros off, never the person's own. Quit it with CloseHidden.
Public Function NewHidden() As Object
    If FakeExcel Is Nothing Then
        Set NewHidden = TM_Excel.NewHiddenExcel()
    Else
        Set NewHidden = FakeExcel
    End If
End Function

Public Sub CloseHidden(ByRef xl As Object)
    If FakeExcel Is Nothing Then TM_Excel.CloseExcel xl
    Set xl = Nothing
End Sub

' What to tell the person about an error: Excel refuses every call while a cell is being typed in,
' with one of these numbers and a message that says nothing.
Public Function Explain(ByVal number As Long, ByVal description As String) As String
    Explain = description
    If IsBusy(number) Then Explain = "Excel is busy. Press Enter in the cell you're typing in, then try again."
End Function

Public Function IsBusy(ByVal number As Long) As Boolean
    IsBusy = (number = &H800AC472 Or number = &H80010001 Or number = &H8001010A)
End Function

' The names of the workbook's visible sheets.
Public Function SheetNames(ByVal xl As Object, ByVal path As String) As Collection
    Dim wb As Object, ws As Object, out As Collection
    Set out = New Collection
    Set wb = OpenToRead(xl, path)
    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then out.Add CStr(ws.Name)
    Next ws
    wb.Close False
    Set SheetNames = out
End Function

Private Function OpenToRead(ByVal xl As Object, ByVal path As String) As Object
    Dim failure As String
    If Not TM_Util.FileExists(path) Then Err.Raise CB_Schema.CB_ERROR, "CB_Excel", "Can't find " & path & "."
    On Error GoTo Failed
    ' The dummy password makes a locked workbook fail at once instead of asking out of sight.
    Set OpenToRead = xl.Workbooks.Open(path, 0, True, , "~ContactBook~")
    Exit Function
Failed:
    failure = Err.Description
    Err.Raise CB_Schema.CB_ERROR, "CB_Excel", "Can't open " & TM_Util.PathName(path) & ": " & failure & " (if it needs a password to open, save a copy without one)"
End Function

' One sheet of a workbook file, "" = the first.
Public Function ReadGrid(ByVal xl As Object, ByVal path As String, ByVal sheetName As String) As CBGrid
    Dim wb As Object, failure As String
    Set wb = OpenToRead(xl, path)
    On Error GoTo Failed
    If Len(sheetName) = 0 Then
        Set ReadGrid = GridOfSheet(wb.Worksheets(1), True)
    Else
        Set ReadGrid = GridOfSheet(wb.Worksheets(sheetName), True)
    End If
    wb.Close False
    Exit Function
Failed:
    failure = Err.Description
    On Error Resume Next
    wb.Close False
    On Error GoTo 0
    Err.Raise CB_Schema.CB_ERROR, "CB_Excel", "Can't read " & TM_Util.PathName(path) & ": " & failure
End Function

' A sheet's cells as text. Numbers and dates come as they are shown.
Public Function GridOfSheet(ByVal ws As Object, ByVal withFormats As Boolean) As CBGrid
    Dim g As CBGrid, used As Object, lastRow As Long, lastCol As Long, r As Long, c As Long, v As Variant, one As Variant, cells() As String, first As Long
    Set used = ws.UsedRange
    lastRow = used.Row + used.Rows.Count - 1
    lastCol = used.Column + used.Columns.Count - 1
    v = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value
    If lastRow = 1 And lastCol = 1 Then
        one = v
        ReDim v(1 To 1, 1 To 1)
        v(1, 1) = one
    End If
    Set g = New CBGrid
    g.Init lastCol
    For r = 1 To lastRow
        ReDim cells(0 To lastCol - 1)
        first = 0
        For c = 1 To lastCol
            If IsError(v(r, c)) Then
                cells(c - 1) = ""
            ElseIf VarType(v(r, c)) = vbString Then
                cells(c - 1) = Trim$(v(r, c))
            ElseIf Not IsEmpty(v(r, c)) Then
                cells(c - 1) = Trim$(CStr(ws.Cells(r, c).Text))
                If Left$(cells(c - 1), 1) = "#" Then cells(c - 1) = CStr(v(r, c))     ' a column too narrow to show it
            End If
            If first = 0 And Len(cells(c - 1)) > 0 Then first = c
        Next c
        g.AddRow cells
        If withFormats And first > 0 Then g.SetFormat r, FormatOf(ws.Cells(r, first))
    Next r
    Set GridOfSheet = g
End Function

Private Function FormatOf(ByVal cell As Object) As String
    Dim s As String
    On Error Resume Next
    If cell.Font.Bold Then s = "bold"
    s = s & "|" & cell.Interior.Color & "|" & cell.Font.Size
    If cell.MergeCells Then s = s & "|merged"
    FormatOf = s
End Function

' Fills a sheet from a grid, every cell as plain text, so nothing turns into a formula or a date.
Public Sub PutGrid(ByVal ws As Object, ByVal g As CBGrid)
    Dim v() As Variant, r As Long, c As Long, target As Object
    ws.Cells.ClearContents
    ws.Cells.Font.Bold = False
    ReDim v(1 To g.RowCount(), 1 To g.ColCount())
    For r = 1 To g.RowCount()
        For c = 1 To g.ColCount()
            v(r, c) = g.Text(r, c)
        Next c
    Next r
    Set target = ws.Range(ws.Cells(1, 1), ws.Cells(g.RowCount(), g.ColCount()))
    target.NumberFormat = "@"
    target.Value = v
    ws.Range(ws.Cells(1, 1), ws.Cells(1, g.ColCount())).Font.Bold = True
    For r = 2 To g.RowCount()
        If g.FormatKey(r) = "bold" Then ws.Range(ws.Cells(r, 1), ws.Cells(r, g.ColCount())).Font.Bold = True
    Next r
    For c = 1 To g.ColCount()
        ws.Columns(c).ColumnWidth = WidthFor(g, c)
    Next c
End Sub

Private Function WidthFor(ByVal g As CBGrid, ByVal c As Long) As Long
    Dim r As Long, widest As Long
    For r = 1 To g.RowCount()
        If Len(g.Text(r, c)) > widest Then widest = Len(g.Text(r, c))
    Next r
    WidthFor = widest + 2
    If WidthFor < 8 Then WidthFor = 8
    If WidthFor > 50 Then WidthFor = 50
End Function

' Writes a new .xlsx with one sheet per grid; refuses a path that exists.
Public Sub WriteNewWorkbook(ByVal xl As Object, ByVal path As String, ByVal names As Variant, ByVal grids As Collection)
    WriteBook xl, path, names, grids, "", ""
End Sub

' With a sheetMark, the one grid is dressed as an attorney sheet.
Private Sub WriteBook(ByVal xl As Object, ByVal path As String, ByVal names As Variant, ByVal grids As Collection, ByVal caseTitle As String, ByVal sheetMark As String)
    Dim wb As Object, ws As Object, i As Long, failure As String
    If TM_Util.FileExists(path) Then Err.Raise CB_Schema.CB_ERROR, "CB_Excel", TM_Util.PathName(path) & " already exists. Choose another name."
    On Error GoTo Failed
    Set wb = xl.Workbooks.Add
    Do While wb.Worksheets.Count < grids.Count
        wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    Loop
    Do While wb.Worksheets.Count > grids.Count
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    For i = 1 To grids.Count
        Set ws = wb.Worksheets(i)
        ws.Name = names(LBound(names) + i - 1)
        PutGrid ws, grids.Item(i)
    Next i
    If Len(sheetMark) > 0 Then
        DressSheet wb.Worksheets(1), grids.Item(1), sheetMark
        SetUpPages wb, caseTitle
    End If
    wb.SaveAs path, 51                 ' .xlsx
    wb.Close False
    Exit Sub
Failed:
    failure = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    On Error GoTo 0
    Err.Raise CB_Schema.CB_ERROR, "CB_Excel", "Couldn't write " & TM_Util.PathName(path) & ": " & failure
End Sub

' The attorney sheet: grid's last two columns are the IDs, which are hidden, with sheetMark in a
' hidden heading after them. caseTitle goes at the top of each printed page.
Public Sub WriteAttorneySheet(ByVal xl As Object, ByVal path As String, ByVal g As CBGrid, ByVal caseTitle As String, ByVal sheetMark As String)
    Dim grids As Collection
    Set grids = New Collection
    grids.Add g
    WriteBook xl, path, Array("Amici"), grids, caseTitle, sheetMark
End Sub

Private Sub DressSheet(ByVal ws As Object, ByVal g As CBGrid, ByVal sheetMark As String)
    Dim r As Long, c As Long, shown As Long, all As Object
    shown = g.ColCount() - 2
    ws.Cells(1, shown + 3).NumberFormat = "@"
    ws.Cells(1, shown + 3).Value = sheetMark
    For c = 1 To shown
        ws.Columns(c).ColumnWidth = AttorneyWidth(g.Text(1, c))
    Next c
    Set all = ws.Range(ws.Cells(1, 1), ws.Cells(g.RowCount(), shown))
    all.WrapText = True
    all.VerticalAlignment = -4160      ' xlTop
    all.Borders.LineStyle = 1          ' xlContinuous
    all.Borders.Color = RGB(191, 191, 191)
    ws.Range(ws.Cells(1, 1), ws.Cells(1, shown)).Interior.Color = RGB(31, 56, 100)
    ws.Range(ws.Cells(1, 1), ws.Cells(1, shown)).Font.Color = RGB(255, 255, 255)
    For r = 2 To g.RowCount()
        If g.FormatKey(r) = "bold" Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, shown)).Interior.Color = RGB(221, 230, 242)
            ws.Cells(r, 1).WrapText = False            ' a long one runs on over the empty cells beside it
        End If
    Next r
    all.Rows.AutoFit
    For c = shown + 1 To shown + 3
        ws.Columns(c).Hidden = True
    Next c
End Sub

Private Function AttorneyWidth(ByVal heading As String) As Double
    Select Case LCase$(heading)
    Case "organization", "email"
        AttorneyWidth = 30
    Case "filing"
        AttorneyWidth = 44
    Case "notes"
        AttorneyWidth = 34
    Case "use"
        AttorneyWidth = 6
    Case "status"
        AttorneyWidth = 14
    Case Else
        AttorneyWidth = 20
    End Select
End Function

' Landscape, one page wide, headings on each page and kept in view on the screen. A PC without a
' printer refuses some of these; the sheet is fine without them.
Private Sub SetUpPages(ByVal wb As Object, ByVal caseTitle As String)
    Dim ps As Object
    On Error Resume Next
    Set ps = wb.Worksheets(1).PageSetup
    ps.Orientation = 2                 ' xlLandscape
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = False
    ps.PrintTitleRows = "$1:$1"
    ps.CenterHeader = Replace(caseTitle, "&", "&&")
    ps.CenterFooter = "Page &P of &N"
    wb.Windows(1).SplitColumn = 0
    wb.Windows(1).SplitRow = 1
    wb.Windows(1).FreezePanes = True
End Sub

' The merge workbook: templatemerge's Settings and Attachments sheets as its own starter has
' them, and the Recipients.
Public Sub WriteMergeWorkbook(ByVal xl As Object, ByVal path As String, ByVal recipients As CBGrid)
    Dim grids As Collection, s As CBGrid, a As CBGrid
    Set s = New CBGrid
    s.Init 3
    s.AddRow Array("Setting", "Value", "Notes")
    s.AddRow Array("Template", "Templates\Standard.oft", "The base email (.oft or .msg)")
    s.AddRow Array("Output folder", "Output", "Each build goes into a new dated subfolder here")
    s.AddRow Array("Output format", "same as template", "same as template, oft or msg")
    s.AddRow Array("File name", "{Organization} {Last name}", "Pattern for each email's file name; fields allowed")
    s.AddRow Array("Template attachments", "keep", "keep or drop")
    s.AddRow Array("Blank fields", "skip row", "skip row doesn't build a row with an empty field; allow fills it with nothing")
    s.AddRow Array("Font", "same as template", "same as template, or one font for the whole email")
    Set a = New CBGrid
    a.Init 1
    a.AddRow Array("File")
    Set grids = New Collection
    grids.Add s
    grids.Add a
    grids.Add recipients
    WriteNewWorkbook xl, path, Array("Settings", "Attachments", "Recipients"), grids
End Sub
