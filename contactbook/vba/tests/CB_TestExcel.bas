Attribute VB_Name = "CB_TestExcel"
' Uses this host's own Application: Excel, or LibreOffice standing in for it.
Option Explicit

Private Function Message(ByVal path As String, ByVal grids As Collection) As String
    On Error GoTo Failed
    CB_Excel.WriteNewWorkbook Application, path, Array("One"), grids
    Exit Function
Failed:
    Message = Err.Description
End Function

Public Sub Run()
    Dim g As CBGrid, back As CBGrid, path As String, grids As Collection, r As Long, c As Long, xl As Object, recipients As CBGrid
    Set xl = Application
    path = Environ("CB_TEST_DIR")
    If Len(path) = 0 Then Exit Sub                ' check_vba.sh sets it
    CB_T.Start "WriteAndRead"
    Set g = CB_TestSheets.Sample("Organization")
    g.SetCell 3, 7, "=1+1"
    g.SetCell 4, 7, "3/4"
    g.SetCell 5, 7, "00123"
    g.SetFormat 2, "bold"
    Set grids = New Collection
    grids.Add g
    CB_T.Eq Message(path & "/case.xlsx", grids), ""
    CB_T.Eq Message(path & "/case.xlsx", grids), "case.xlsx already exists. Choose another name."
    Set back = CB_Excel.ReadGrid(xl, path & "/case.xlsx", "One")
    CB_T.Eq back.RowCount(), g.RowCount()
    For r = 1 To g.RowCount()
        For c = 1 To g.ColCount()
            CB_T.Eq back.Text(r, c), g.Text(r, c)
        Next c
    Next r
    CB_T.Truth back.FormatKey(2) <> back.FormatKey(3), "a bold row reads as different"
    CB_T.Eq CB_Excel.SheetNames(xl, path & "/case.xlsx").Item(1), "One"
    CB_T.Start "MergeWorkbook"
    Set recipients = New CBGrid
    recipients.Init 9
    recipients.AddRow Array("To", "CC", "First name", "Last name", "Title", "Prefix", "Organization", "Amicus ID", "Person ID")
    recipients.AddRow Array("ann@example.org", "bo@example.org; cy@example.org", "Ann", "Poe", "Counsel", "Ms.", "Example Rights League", "A10001", "P10001")
    CB_Excel.WriteMergeWorkbook xl, path & "/merge.xlsx", recipients
    CB_T.Eq CB_Excel.ReadGrid(xl, path & "/merge.xlsx", "Recipients").Text(2, 7), "Example Rights League"
End Sub
