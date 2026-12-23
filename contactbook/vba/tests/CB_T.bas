Attribute VB_Name = "CB_T"
' The test helpers: each check names the test it belongs to in the report.
Option Explicit

Private mOut As String
Private mPassed As Long
Private mFailed As Long
Private mName As String

Public Sub Reset()
    mOut = ""
    mPassed = 0
    mFailed = 0
End Sub

Public Sub Start(ByVal testName As String)
    mName = testName
End Sub

Public Sub Truth(ByVal ok As Boolean, ByVal note As String)
    If ok Then
        mPassed = mPassed + 1
    Else
        mFailed = mFailed + 1
        mOut = mOut & "FAILED " & mName & ": " & note & vbLf
    End If
End Sub

Public Sub Eq(ByVal got As Variant, ByVal want As Variant)
    EqNote got, want, ""
End Sub

Public Sub EqNote(ByVal got As Variant, ByVal want As Variant, ByVal note As String)
    Dim ok As Boolean
    ok = (CStr(got) = CStr(want))
    Truth ok, note & " got <" & CStr(got) & "> want <" & CStr(want) & ">"
End Sub

Public Sub Has(ByVal text As String, ByVal part As String)
    Dim ok As Boolean
    ok = (InStr(text, part) > 0)
    Truth ok, "no <" & part & "> in <" & text & ">"
End Sub

Public Sub Stopped(ByVal description As String)
    Truth False, "stopped with an error: " & description
End Sub

Public Function Summary() As String
    Summary = "Passed " & mPassed & "; failed " & mFailed & vbLf & mOut
End Function
