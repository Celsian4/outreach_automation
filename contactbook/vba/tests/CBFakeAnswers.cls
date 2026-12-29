VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBFakeAnswers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Answers CB_Ask's questions in tests, in the order given, and keeps what was asked.
Option Explicit

Public Asked As String           ' every question so far, one per line
Public Told As String            ' the last message that only needs OK
Private mAnswers As Collection

Private Sub Class_Initialize()
    Set mAnswers = New Collection
End Sub

' The answers to come, "|" apart: text, yes, no, a path, or nothing for Cancel.
Public Sub Give(ByVal answers As String)
    Dim parts As Variant, i As Long
    Asked = ""
    Set mAnswers = New Collection
    If Len(answers) = 0 Then
        mAnswers.Add ""              ' Split would give no answer at all
        Exit Sub
    End If
    parts = Split(answers, "|")
    For i = 0 To UBound(parts)
        mAnswers.Add CStr(parts(i))
    Next i
End Sub

Public Function NextAnswer(ByVal question As String) As String
    Asked = Asked & question & vbLf
    If mAnswers.Count = 0 Then Err.Raise 1000, "CBFakeAnswers", "No answer was given for: " & question
    NextAnswer = mAnswers.Item(1)
    mAnswers.Remove 1
End Function

Public Function Unused() As Long
    Unused = mAnswers.Count
End Function
