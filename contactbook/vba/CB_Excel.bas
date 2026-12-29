Attribute VB_Name = "CB_Excel"
' The only module that touches workbooks: sheets to grids, grids to sheets and new files.
' A sheet to import is opened read-only and closed without saving.
Option Explicit

Public FakeExcel As Object       ' tests put a stand-in here; otherwise a new Excel is started
Public FakeUnsaved As String     ' and the path of a file that counts as open with unsaved changes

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

' The macro reads the saved file, so what is still only on the screen would be left out.
Public Sub NeedSaved(ByVal path As String)
    Dim f As CBSheetsFile, unsaved As Boolean
    If FakeExcel Is Nothing Then
        Set f = New CBSheetsFile
        unsaved = f.HasUnsaved(path)
    Else
        unsaved = (Len(path) > 0 And path = FakeUnsaved)
    End If
    If unsaved Then Err.Raise CB_Schema.CB_ERROR, "CB_Excel", "Save the email sheet first: " & TM_Util.PathName(path) & " is open in Excel with changes that aren't saved."
End Sub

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

' A file that comes back from review, only read. Kind is "email" for a merge workbook (its
' Recipients tab is read) or "attorney"; Grid also says which rows are struck through or have
' comments.
Public Function ReadReturned(ByVal xl As Object, ByVal path As String, ByVal store As Object) As TMMap
    Dim wb As Object, ws As Object, names As TMMap, out As TMMap, g As CBGrid, failure As String, kind As String
    Set wb = OpenToRead(xl, path)
    On Error GoTo Failed
    Set names = New TMMap
    For Each ws In wb.Worksheets
        names.Add LCase$(ws.Name), True
    Next ws
    kind = "attorney"
    If names.Exists("settings") And names.Exists("recipients") Then
        kind = "email"
        Set ws = wb.Worksheets("Recipients")
    ElseIf names.Exists("amici") Then
        Set ws = wb.Worksheets("Amici")
    Else
        Set ws = FirstWithHeadings(wb, store)
    End If
    Set g = GridOfSheet(ws, True)
    AddStruck ws, g
    AddComments ws, g, IIf(kind = "email", 1, CB_Import.HeadingRow(store, g))
    wb.Close False
    Set out = CB_Schema.RowOf("Kind", kind)
    out.Add "Grid", g
    Set ReadReturned = out
    Exit Function
Failed:
    failure = Err.Description
    On Error Resume Next
    wb.Close False
    On Error GoTo 0
    Err.Raise CB_Schema.CB_ERROR, "CB_Excel", "Can't read " & TM_Util.PathName(path) & ": " & failure
End Function

Private Function FirstWithHeadings(ByVal wb As Object, ByVal store As Object) As Object
    Dim ws As Object, g As CBGrid
    Set FirstWithHeadings = wb.Worksheets(1)
    For Each ws In wb.Worksheets
        Set g = GridOfSheet(ws, False)
        If CB_Import.HasHeadings(store, g) Then
            Set FirstWithHeadings = ws
            Exit Function
        End If
    Next ws
End Function

' Looks at the whole sheet first, then at rows, then at cells: most sheets have nothing struck.
Private Sub AddStruck(ByVal ws As Object, ByVal g As CBGrid)
    Dim r As Long, c As Long, filled As Long, whole As Long, some As Long, shown() As Boolean, how As Variant
    If IsOff(StruckIn(ws.Range(ws.Cells(1, 1), ws.Cells(g.RowCount(), g.ColCount())))) Then Exit Sub
    ReDim shown(1 To g.ColCount())
    For c = 1 To g.ColCount()
        shown(c) = Not ws.Columns(c).Hidden
    Next c
    For r = 1 To g.RowCount()
        If Not IsOff(StruckIn(ws.Range(ws.Cells(r, 1), ws.Cells(r, g.ColCount())))) Then
            filled = 0
            whole = 0
            some = 0
            For c = 1 To g.ColCount()
                If shown(c) And Len(g.Text(r, c)) > 0 Then
                    filled = filled + 1
                    how = StruckIn(ws.Cells(r, c))
                    If IsNull(how) Then
                        some = some + 1
                    ElseIf how Then
                        whole = whole + 1
                    End If
                End If
            Next c
            If filled > 0 And whole = filled Then
                g.SetStruck r, "all"
            ElseIf whole + some > 0 Then
                g.SetStruck r, "part"
            End If
        End If
    Next r
End Sub

' True, False, or Null when only some of it is.
Private Function StruckIn(ByVal target As Object) As Variant
    StruckIn = target.Font.Strikethrough
End Function

Private Function IsOff(ByVal how As Variant) As Boolean
    If Not IsNull(how) Then IsOff = Not CBool(how)
End Function

' Comments with their replies, then the older notes. Excel keeps a placeholder note under each
' comment, so a cell that had a comment isn't read twice.
Private Sub AddComments(ByVal ws As Object, ByVal g As CBGrid, ByVal top As Long)
    Dim seen As TMMap, all As Object, i As Long, j As Long, n As Long, text As String, cell As Object, one As Object
    Set seen = New TMMap
    On Error Resume Next                ' an older Excel has no CommentsThreaded
    Set all = ws.CommentsThreaded
    If Err.Number = 0 Then n = all.Count
    On Error GoTo 0
    For i = 1 To n
        Set one = all.Item(i)
        text = one.Author.Name & ": " & one.Text
        For j = 1 To one.Replies.Count
            text = text & " / " & one.Replies.Item(j).Author.Name & ": " & one.Replies.Item(j).Text
        Next j
        NoteComment g, one.Parent, text, top
        seen.Add one.Parent.Row & "," & one.Parent.Column, True
    Next i
    n = ws.Comments.Count
    For i = 1 To g.RowCount() + 20              ' a note can sit just below or right of the table
        For j = 1 To g.ColCount() + 5
            If n = 0 Then Exit Sub
            Set cell = ws.Cells(i, j)
            Set one = cell.Comment
            If Not one Is Nothing Then
                n = n - 1
                If Not seen.Exists(i & "," & j) Then NoteComment g, cell, one.Text, top
            End If
        Next j
    Next i
End Sub

Private Sub NoteComment(ByVal g As CBGrid, ByVal cell As Object, ByVal text As String, ByVal top As Long)
    Dim r As Long
    r = cell.Row
    text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
    If Len(g.Text(top, cell.Column)) > 0 Then text = g.Text(top, cell.Column) & ": " & text
    If Len(g.Comment(r)) > 0 Then text = g.Comment(r) & "; " & text
    g.SetComment r, text
End Sub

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
    For r = 1 To g.RowCount()
        For c = 1 To g.ColCount()
            ' Some versions of Excel show ##### for more than 255 characters formatted as text.
            If Len(g.Text(r, c)) > 255 And InStr("=+-@", Left$(g.Text(r, c), 1)) = 0 Then ws.Cells(r, c).NumberFormat = "General"
        Next c
    Next r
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

' The email sheet: templatemerge's Settings and Attachments tabs as its own starter has them, with
' the given settings (name -> value) and files (Nothing = none) filled in, and the Recipients.
Public Sub WriteEmailSheet(ByVal xl As Object, ByVal path As String, ByVal recipients As CBGrid, ByVal settings As TMMap, ByVal attachments As Collection)
    Dim grids As Collection, s As CBGrid, a As CBGrid, i As Long, r As Long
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
    For r = 2 To s.RowCount()
        If settings.Exists(s.Text(r, 1)) Then s.SetCell r, 2, settings.GetText(s.Text(r, 1))
    Next r
    Set a = New CBGrid
    a.Init 1
    a.AddRow Array("File")
    If Not attachments Is Nothing Then
        For i = 1 To attachments.Count
            a.AddRow Array(attachments.Item(i))
        Next i
    End If
    Set grids = New Collection
    grids.Add s
    grids.Add a
    grids.Add recipients
    WriteNewWorkbook xl, path, Array("Settings", "Attachments", "Recipients"), grids
End Sub

' A copy of an email sheet with CB_Generate.EmailEdits done to its Recipients tab; everything else
' on it stays. settings are changed as given; attachments replaces the list unless it is Nothing.
Public Sub CopyEmailSheet(ByVal xl As Object, ByVal fromPath As String, ByVal toPath As String, ByVal edits As Collection, ByVal settings As TMMap, ByVal attachments As Collection)
    Dim wb As Object, ws As Object, i As Long, j As Long, e As TMMap, cells As TMMap, bottom As Long, failure As String, places As TMMap, lastColumn As Long
    If TM_Util.FileExists(toPath) Then Err.Raise CB_Schema.CB_ERROR, "CB_Excel", TM_Util.PathName(toPath) & " already exists. Choose another name."
    Set wb = OpenToRead(xl, fromPath)
    On Error GoTo Failed
    Set ws = wb.Worksheets("Recipients")
    Set places = HeadingPlaces(ws)
    lastColumn = LastUsed(ws, False)
    For i = 1 To edits.Count
        Set e = edits.Item(i)
        Select Case e.GetText("Op")
        Case "column"
            lastColumn = lastColumn + 1
            PutText ws, 1, lastColumn, e.GetText("Heading")
            places.Add TM_Util.NormaliseName(e.GetText("Heading")), lastColumn
        Case "set"
            PutText ws, e.Item("Row"), PlaceOf(places, e.GetText("Heading")), e.GetText("Text")
        Case "delete"
            ws.Rows(e.Item("Row")).Delete
            bottom = 0
        Case "add"
            If bottom = 0 Then bottom = LastUsed(ws, True)     ' once, since it reads the whole sheet
            bottom = bottom + 1
            Set cells = e.Item("Cells")
            For j = 1 To cells.Count
                PutText ws, bottom, PlaceOf(places, cells.KeyAt(j)), cells.GetText(cells.KeyAt(j))
            Next j
        End Select
    Next i
    If settings.Count > 0 Then PutSettings wb.Worksheets("Settings"), settings
    If Not attachments Is Nothing Then PutFiles wb.Worksheets("Attachments"), attachments
    wb.SaveAs toPath, 51
    wb.Close False
    Exit Sub
Failed:
    failure = Err.Description
    On Error Resume Next
    wb.Close False
    On Error GoTo 0
    Err.Raise CB_Schema.CB_ERROR, "CB_Excel", "Couldn't copy " & TM_Util.PathName(fromPath) & ": " & failure
End Sub

Private Sub PutText(ByVal ws As Object, ByVal r As Long, ByVal c As Long, ByVal text As String)
    ws.Cells(r, c).NumberFormat = "@"
    ws.Cells(r, c).Value = text
End Sub

' The last row (or column) with anything in it; deleted rows still count in UsedRange. Read in one
' go: asking Excel for each cell takes minutes on a long sheet.
Private Function LastUsed(ByVal ws As Object, ByVal byRow As Boolean) As Long
    Dim used As Object, r As Long, c As Long, v As Variant, top As Long, first As Long
    Set used = ws.UsedRange
    top = used.Row
    first = used.Column
    If used.Rows.Count = 1 And used.Columns.Count = 1 Then
        If Len(used.Formula) > 0 Then LastUsed = IIf(byRow, top, first)
        Exit Function
    End If
    v = used.Formula
    For r = LBound(v, 1) To UBound(v, 1)
        For c = LBound(v, 2) To UBound(v, 2)
            If Len(v(r, c)) > 0 Then
                If byRow Then
                    LastUsed = top + r - LBound(v, 1)
                ElseIf first + c - LBound(v, 2) > LastUsed Then
                    LastUsed = first + c - LBound(v, 2)
                End If
            End If
        Next c
    Next r
End Function

' The column of each heading in row 1, the first where one is there twice.
Private Function HeadingPlaces(ByVal ws As Object) As TMMap
    Dim out As TMMap, c As Long, last As Long, key As String
    Set out = New TMMap
    last = LastUsed(ws, False)
    For c = 1 To last
        key = TM_Util.NormaliseName(CStr(ws.Cells(1, c).Text))
        If Not out.Exists(key) Then out.Add key, c
    Next c
    Set HeadingPlaces = out
End Function

Private Function PlaceOf(ByVal places As TMMap, ByVal heading As String) As Long
    Dim key As String
    key = TM_Util.NormaliseName(heading)
    If Not places.Exists(key) Then Err.Raise CB_Schema.CB_ERROR, "CB_Excel", "the Recipients tab has no " & heading & " column"
    PlaceOf = places.Item(key)
End Function

Private Sub PutSettings(ByVal ws As Object, ByVal settings As TMMap)
    Dim i As Long, r As Long, last As Long, found As Long
    last = LastUsed(ws, True)
    For i = 1 To settings.Count
        found = 0
        For r = 2 To last
            If TM_Util.NormaliseName(CStr(ws.Cells(r, 1).Text)) = TM_Util.NormaliseName(settings.KeyAt(i)) Then found = r
        Next r
        If found = 0 Then
            last = last + 1
            found = last
            PutText ws, found, 1, settings.KeyAt(i)
        End If
        PutText ws, found, 2, settings.GetText(settings.KeyAt(i))
    Next i
End Sub

Private Sub PutFiles(ByVal ws As Object, ByVal files As Collection)
    Dim c As Long, r As Long, last As Long
    c = PlaceOf(HeadingPlaces(ws), "File")
    last = LastUsed(ws, True)
    For r = 2 To last
        ws.Cells(r, c).ClearContents
    Next r
    For r = 1 To files.Count
        PutText ws, r + 1, c, files.Item(r)
    Next r
End Sub
