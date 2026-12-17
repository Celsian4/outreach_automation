Attribute VB_Name = "TM_Overrides"
' The one override rule used by every per-row column (overrides.py):
'   blank -> keep the standard; text -> replace it; "+" text -> add to it (lists only);
'   "(none)" -> remove it.
Option Explicit

Public Const NONE_TOKEN As String = "(none)"

Public Function IsNoneToken(ByVal cell As String) As Boolean
    IsNoneToken = (TM_Util.Casefold(TM_Util.StripPy(cell)) = NONE_TOKEN)
End Function

' A ";"-separated cell's non-empty, stripped parts.
Public Function SplitList(ByVal text As String) As Collection
    Dim out As New Collection, parts() As String, i As Long, part As String
    parts = Split(text, ";")
    For i = LBound(parts) To UBound(parts)
        part = TM_Util.StripPy(parts(i))
        If part <> "" Then out.Add part
    Next i
    Set SplitList = out
End Function

' The rule for a list value (To, CC, BCC, Attachments). Sets errMsg (and returns a copy
' of standard) when the cell uses "+" or "(none)" where the column doesn't allow it.
Public Function ApplyList(ByVal standard As Collection, ByVal cell As String, ByVal allowAdd As Boolean, _
                          ByVal allowNone As Boolean, ByRef errMsg As String) As Collection
    Dim text As String, out As Collection, item As Variant
    errMsg = ""
    text = TM_Util.StripPy(cell)
    If text = "" Then
        Set ApplyList = TM_Util.CopyList(standard)
    ElseIf IsNoneToken(text) Then
        If Not allowNone Then
            errMsg = "(none) can't be used in this column"
            Set ApplyList = TM_Util.CopyList(standard)
        Else
            Set ApplyList = New Collection
        End If
    ElseIf Left$(text, 1) = "+" Then
        If Not allowAdd Then
            errMsg = "'+' can't be used in this column"
            Set ApplyList = TM_Util.CopyList(standard)
        Else
            Set out = TM_Util.CopyList(standard)
            For Each item In SplitList(Mid$(text, 2))
                out.Add item
            Next item
            Set ApplyList = out
        End If
    Else
        Set ApplyList = SplitList(text)
    End If
End Function

' What a section cell asks for: "keep", "remove" or "replace".
Public Function SectionAction(ByVal cell As String) As String
    If TM_Util.StripPy(cell) = "" Then
        SectionAction = "keep"
    ElseIf IsNoneToken(cell) Then
        SectionAction = "remove"
    Else
        SectionAction = "replace"
    End If
End Function
