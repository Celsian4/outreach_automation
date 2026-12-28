VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The outcome of a check or build (build.Report). SavedAt is Empty when unknown; Folder "" when none.
Option Explicit

Public Workbook As String
Public SavedAt As Variant
Public Mode As String            ' "check" or "build"
Public Problems As Collection    ' of TMProblem
Public Built As Collection       ' of file paths
Public BuiltRows As Collection   ' the Recipients row number of each file in Built, in the same order
Public Batch As TMBatch          ' the workbook as read; Nothing when it couldn't be
Public Folder As String
Public RowsTotal As Long
Public Ready As Long
Public Stopped As Boolean

Private Sub Class_Initialize()
    Set Problems = New Collection
    Set Built = New Collection
    Set BuiltRows = New Collection
End Sub

Public Function HasErrors() As Boolean
    Dim p As TMProblem
    For Each p In Problems
        If p.Level = "error" Then
            HasErrors = True
            Exit Function
        End If
    Next p
End Function

' Problems of one level: batch-level ones first, then by row (stable, like Python's sorted).
Private Function Sorted(ByVal level As String) As Collection
    Dim items() As TMProblem, n As Long, i As Long, j As Long, p As TMProblem, t As TMProblem
    Dim out As New Collection
    For Each p In Problems
        If p.Level = level Then
            n = n + 1
            ReDim Preserve items(1 To n)
            Set items(n) = p
        End If
    Next p
    For i = 2 To n
        Set t = items(i)
        j = i - 1
        Do While j >= 1
            If Not Before(t, items(j)) Then Exit Do
            Set items(j + 1) = items(j)
            j = j - 1
        Loop
        Set items(j + 1) = t
    Next i
    For i = 1 To n
        out.Add items(i)
    Next i
    Set Sorted = out
End Function

' True when a sorts strictly before b.
Private Function Before(ByVal a As TMProblem, ByVal b As TMProblem) As Boolean
    If IsEmpty(a.Row) Then
        Before = Not IsEmpty(b.Row)
    ElseIf IsEmpty(b.Row) Then
        Before = False
    Else
        Before = (CLng(a.Row) < CLng(b.Row))
    End If
End Function

Public Function ToText() As String
    Dim lines As New Collection, saved As String, folderText As String, levels As Variant, titles As Variant
    Dim i As Long, items As Collection, p As TMProblem
    If Not IsEmpty(SavedAt) Then saved = " (saved " & TM_Util.DateStamp(SavedAt, ":") & ")"
    lines.Add "Workbook: " & TM_Util.PathName(Workbook) & saved
    If Stopped Then
        lines.Add "Stopped before building anything: fix the errors below and run again."
    ElseIf RowsTotal = 0 Then
        lines.Add "No rows to build on the Recipients tab."
    ElseIf Mode = "check" Then
        lines.Add "Checked: " & Ready & " of " & RowsTotal & " rows ready to build."
    Else
        folderText = Folder
        If Len(folderText) = 0 Then folderText = "None"   ' as Python prints it
        lines.Add "Built " & Built.Count & " of " & RowsTotal & " emails into " & folderText
    End If
    levels = Array("error", "warning")
    titles = Array("Errors:", "Warnings:")
    For i = 0 To 1
        Set items = Sorted(CStr(levels(i)))
        If items.Count > 0 Then
            lines.Add ""
            lines.Add CStr(titles(i))
            For Each p In items
                If IsEmpty(p.Row) Then
                    lines.Add "  " & p.Message
                Else
                    lines.Add "  Row " & p.Row & ": " & p.Message
                End If
            Next p
        End If
    Next i
    ToText = TM_Util.JoinList(lines, vbLf) & vbLf
End Function
