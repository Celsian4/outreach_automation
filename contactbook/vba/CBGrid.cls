VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBGrid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A sheet's text cells in memory, with a note of how each row's first filled cell is formatted.
' Everything read from or written to Excel passes through one, so the rules never touch Excel.
Option Explicit

Private mCells() As String     ' (column, row), so rows can be added
Private mFormats() As String
Private mRows As Long
Private mCols As Long
Private mMarks As TMMap        ' "struck 5" and "comment 5" for the few rows that have them

Public Sub Init(ByVal colCount As Long)
    mCols = colCount
    If mCols < 1 Then mCols = 1
    mRows = 0
    ReDim mCells(1 To mCols, 1 To 16)
    ReDim mFormats(1 To 16)
End Sub

' Adds a row from an Array(...) of values; extra values are an error, missing ones are blank.
Public Sub AddRow(ByVal values As Variant)
    Dim i As Long
    mRows = mRows + 1
    If mRows > UBound(mFormats) Then
        ReDim Preserve mCells(1 To mCols, 1 To mRows * 2)
        ReDim Preserve mFormats(1 To mRows * 2)
    End If
    For i = LBound(values) To UBound(values)
        mCells(i - LBound(values) + 1, mRows) = CStr(values(i))
    Next i
End Sub

Public Sub SetCell(ByVal r As Long, ByVal c As Long, ByVal value As String)
    mCells(c, r) = value
End Sub

' "" outside the grid.
Public Function Text(ByVal r As Long, ByVal c As Long) As String
    If r >= 1 And r <= mRows And c >= 1 And c <= mCols Then Text = mCells(c, r)
End Function

Public Sub SetFormat(ByVal r As Long, ByVal key As String)
    mFormats(r) = key
End Sub

Public Function FormatKey(ByVal r As Long) As String
    If r >= 1 And r <= mRows Then FormatKey = mFormats(r)
End Function

Public Function RowCount() As Long
    RowCount = mRows
End Function

Public Function ColCount() As Long
    ColCount = mCols
End Function

' The column whose heading in row 1 is this one, or 0.
Public Function ColumnOf(ByVal heading As String) As Long
    Dim c As Long
    For c = 1 To mCols
        If LCase$(Trim$(Text(1, c))) = LCase$(heading) Then
            ColumnOf = c
            Exit Function
        End If
    Next c
End Function

' The cell under a heading, trimmed; "" when there is no such column.
Public Function Under(ByVal r As Long, ByVal heading As String) As String
    Under = Trim$(Text(r, ColumnOf(heading)))
End Function

' "all" when everything shown on the row is struck through, "part" when some of it is.
Public Sub SetStruck(ByVal r As Long, ByVal how As String)
    SetMark "struck " & r, how
End Sub

Public Function Struck(ByVal r As Long) As String
    Struck = Mark("struck " & r)
End Function

' The Excel comments on a row's cells: "Email: hello".
Public Sub SetComment(ByVal r As Long, ByVal text As String)
    SetMark "comment " & r, text
End Sub

Public Function Comment(ByVal r As Long) As String
    Comment = Mark("comment " & r)
End Function

Private Sub SetMark(ByVal key As String, ByVal text As String)
    If mMarks Is Nothing Then Set mMarks = New TMMap
    mMarks.Add key, text
End Sub

Private Function Mark(ByVal key As String) As String
    If Not mMarks Is Nothing Then Mark = mMarks.GetText(key)
End Function
