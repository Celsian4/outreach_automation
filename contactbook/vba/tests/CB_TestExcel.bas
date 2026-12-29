Attribute VB_Name = "CB_TestExcel"
' Writes and reads real files: with LibreOffice standing in for Excel, or in the self-test with a
' hidden Excel.
Option Explicit

Public TestFolder As String

Private Function Message(ByVal xl As Object, ByVal path As String, ByVal grids As Collection) As String
    On Error GoTo Failed
    CB_Excel.WriteNewWorkbook xl, path, Array("One"), grids
    Exit Function
Failed:
    Message = Err.Description
End Function

Public Sub Run()
    Dim g As CBGrid, back As CBGrid, path As String, grids As Collection, r As Long, c As Long, xl As Object, recipients As CBGrid
    path = TestFolder
    If Len(path) > 0 Then
        Set xl = CB_Excel.NewHidden()
    Else
        path = Environ("CB_TEST_DIR")             ' set by check_vba.sh
        If Len(path) = 0 Then Exit Sub
        Set xl = Application
    End If
    CB_T.Start "WriteAndRead"
    Set g = CB_TestSheets.Sample("Organization")
    g.SetCell 3, 7, "=1+1"
    g.SetCell 4, 7, "3/4"
    g.SetCell 5, 7, "00123"
    g.SetFormat 2, "bold"
    Set grids = New Collection
    grids.Add g
    CB_T.Eq Message(xl, TM_Util.PathJoin(path, "case.xlsx"), grids), ""
    CB_T.Eq Message(xl, TM_Util.PathJoin(path, "case.xlsx"), grids), "case.xlsx already exists. Choose another name."
    Set back = CB_Excel.ReadGrid(xl, TM_Util.PathJoin(path, "case.xlsx"), "One")
    CB_T.Eq back.RowCount(), g.RowCount()
    For r = 1 To g.RowCount()
        For c = 1 To g.ColCount()
            CB_T.Eq back.Text(r, c), g.Text(r, c)
        Next c
    Next r
    CB_T.Truth back.FormatKey(2) <> back.FormatKey(3), "a bold row reads as different"
    CB_T.Eq CB_Excel.SheetNames(xl, TM_Util.PathJoin(path, "case.xlsx")).Item(1), "One"
    CB_T.Start "MergeWorkbook"
    Set recipients = New CBGrid
    recipients.Init 9
    recipients.AddRow Array("To", "CC", "Organization", "First name", "Last name", "Title", "Prefix", "Amicus ID", "Person ID")
    recipients.AddRow Array("ann@example.org", "bo@example.org; cy@example.org", "Example Rights League", "Ann", "Poe", "Counsel", "Ms.", "A10001", "P10001")
    CB_Excel.WriteEmailSheet xl, TM_Util.PathJoin(path, "merge.xlsx"), recipients, New TMMap, Nothing
    CB_T.Eq CB_Excel.ReadGrid(xl, TM_Util.PathJoin(path, "merge.xlsx"), "Recipients").Text(2, 3), "Example Rights League"
    AttorneyFile xl, path
    If Len(TestFolder) > 0 Then CB_Excel.CloseHidden xl
End Sub

Private Sub AttorneyFile(ByVal xl As Object, ByVal folder As String)
    Dim g As CBGrid, path As String, back As CBGrid, r As Long, c As Long, wb As Object, ws As Object
    CB_T.Start "AttorneyFile"
    Set g = CB_TestAttorney.Attorney(CB_TestAttorney.TwoPicked())
    path = TM_Util.PathJoin(folder, "attorney.xlsx")
    CB_Excel.WriteAttorneySheet xl, path, g, "Doe & Roe v. Sample, 2026-12-23", "Sheet S12"
    Set back = CB_Excel.ReadGrid(xl, path, "Amici")
    CB_T.Eq back.RowCount() & "," & back.ColCount(), g.RowCount() & "," & (g.ColCount() + 1)
    For r = 1 To g.RowCount()
        For c = 1 To g.ColCount()
            If back.Text(r, c) <> g.Text(r, c) Then CB_T.Eq back.Text(r, c), g.Text(r, c)
        Next c
    Next r
    CB_T.Eq back.Text(1, 10), "Sheet S12"
    Set wb = xl.Workbooks.Open(path, 0, True)
    Set ws = wb.Worksheets(1)
    CB_T.Truth ws.Columns(8).Hidden And ws.Columns(9).Hidden And ws.Columns(10).Hidden And Not ws.Columns(7).Hidden, "the IDs are hidden, Notes isn't"
    CB_T.Truth ws.Cells(2, 1).Interior.Color <> ws.Cells(3, 1).Interior.Color, "a sub-header is shaded"
    CB_T.Truth ws.Cells(3, 6).WrapText, "long cells wrap"
    CB_T.Eq ws.PageSetup.Orientation, 2
    CB_T.Eq ws.PageSetup.FitToPagesWide, 1
    CB_T.Has ws.PageSetup.CenterHeader, "Doe && Roe v. Sample, 2026-12-23"
    wb.Close False
    Returned xl, folder, path
End Sub

' What a review leaves on the file, and which tab of a file is read.
Private Sub Returned(ByVal xl As Object, ByVal folder As String, ByVal path As String)
    Dim wb As Object, ws As Object, back As TMMap, g As CBGrid, edited As String, grids As Collection
    CB_T.Start "Struck"
    edited = TM_Util.PathJoin(folder, "attorney edited.xlsx")
    Set wb = xl.Workbooks.Open(path)
    Set ws = wb.Worksheets(1)
    ws.Range(ws.Cells(3, 1), ws.Cells(3, 7)).Font.Strikethrough = True
    ws.Cells(5, 4).Font.Strikethrough = True
    ws.Cells(6, 4).AddComment "hello"
    ws.Cells(12, 2).AddComment "below"
    wb.SaveAs edited, 51
    wb.Close False
    Set back = CB_Excel.ReadReturned(xl, edited, CB_TestSheets.SeededStore())
    CB_T.Eq back.GetText("Kind"), "attorney"
    Set g = back.Item("Grid")
    CB_T.Eq g.Struck(3) & "/" & g.Struck(5) & "/" & g.Struck(6) & "/" & g.Struck(1), "all/part//"
    CB_T.Start "Comments"
    CB_T.Has g.Comment(6), "Email: "
    CB_T.Has g.Comment(6), "hello"
    CB_T.Eq g.Comment(5), ""
    CB_T.Has g.Comment(12), "below"
    CB_T.Eq g.Text(6, 2), "Cy Dunn"
    CB_T.Start "LongCells"
    Set g = New CBGrid
    g.Init 2
    g.AddRow Array("Filing", "Notes")
    g.AddRow Array(String$(300, "x"), "=" & String$(300, "y"))
    Set grids = New Collection
    grids.Add g
    CB_Excel.WriteNewWorkbook xl, TM_Util.PathJoin(folder, "long.xlsx"), Array("Long"), grids
    Set wb = xl.Workbooks.Open(TM_Util.PathJoin(folder, "long.xlsx"), 0, True)
    CB_T.Eq wb.Worksheets(1).Cells(2, 1).NumberFormat & wb.Worksheets(1).Cells(2, 2).NumberFormat & wb.Worksheets(1).Cells(1, 1).NumberFormat, "General@@"
    CB_T.Eq Len(wb.Worksheets(1).Cells(2, 1).Value) & Left$(wb.Worksheets(1).Cells(2, 2).Value, 2), "300=y"
    wb.Close False

    CB_T.Start "WhichTab"
    Set back = CB_Excel.ReadReturned(xl, TM_Util.PathJoin(folder, "merge.xlsx"), CB_TestSheets.SeededStore())
    CB_T.Eq back.GetText("Kind") & back.Item("Grid").Text(2, 1), "emailann@example.org"
    Set g = New CBGrid
    g.Init 1
    g.AddRow Array("Instructions")
    Set grids = New Collection
    grids.Add g
    grids.Add CB_TestSheets.Sample("Organization")
    CB_Excel.WriteNewWorkbook xl, TM_Util.PathJoin(folder, "own.xlsx"), Array("Read me", "Our list"), grids
    Set back = CB_Excel.ReadReturned(xl, TM_Util.PathJoin(folder, "own.xlsx"), CB_TestSheets.SeededStore())
    CB_T.Eq back.GetText("Kind") & back.Item("Grid").Text(3, 1), "attorneyExample Rights League"
End Sub
