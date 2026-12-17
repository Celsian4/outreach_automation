VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMSb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A string builder: appending is amortised O(1), unlike "&" in a loop.
Option Explicit

Private mBuf As String
Private mLen As Long

Public Sub Add(ByVal s As String)
    Dim need As Long, size As Long
    If Len(s) = 0 Then Exit Sub
    need = mLen + Len(s)
    size = Len(mBuf)
    If need > size Then
        If size < 64 Then size = 64
        Do While size < need
            size = size * 2
        Loop
        mBuf = Left$(mBuf, mLen) & Space$(size - mLen)
    End If
    Mid$(mBuf, mLen + 1, Len(s)) = s
    mLen = need
End Sub

Public Function Text() As String
    Text = Left$(mBuf, mLen)
End Function

Public Function Length() As Long
    Length = mLen
End Function
