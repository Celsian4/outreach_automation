VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMSheet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One worksheet as Excel shows it: display text per cell and which cells hold errors.
Option Explicit

Public Name As String
Private mRows As Long
Private mCols As Long
Private mText() As String
Private mErr() As Boolean

Public Sub Init(ByVal sheetName As String, ByVal rowCount As Long, ByVal colCount As Long)
    Name = sheetName
    mRows = rowCount
    mCols = colCount
    If mRows > 0 And mCols > 0 Then
        ReDim mText(1 To mRows, 1 To mCols)
        ReDim mErr(1 To mRows, 1 To mCols)
    End If
End Sub

Public Function RowCount() As Long
    RowCount = mRows
End Function

Public Function ColCount() As Long
    ColCount = mCols
End Function

Public Sub SetCell(ByVal r As Long, ByVal c As Long, ByVal text As String, ByVal isError As Boolean)
    mText(r, c) = text
    mErr(r, c) = isError
End Sub

' "" outside the sheet.
Public Function Text(ByVal r As Long, ByVal c As Long) As String
    If r >= 1 And r <= mRows And c >= 1 And c <= mCols Then Text = mText(r, c)
End Function

Public Function IsErr(ByVal r As Long, ByVal c As Long) As Boolean
    If r >= 1 And r <= mRows And c >= 1 And c <= mCols Then IsErr = mErr(r, c)
End Function
