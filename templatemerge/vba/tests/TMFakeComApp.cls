VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComApp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for Outlook's Application (tests/test_outlook.py FakeApp).
Option Explicit

Public NextItem As Object
Public CreateError As String       ' "" = CreateItemFromTemplate works
Public Created As Collection
Public SharedPaths As Collection
Private mSession As TMFakeComSession

Private Sub Class_Initialize()
    Set Created = New Collection
    Set SharedPaths = New Collection
End Sub

Public Function Session() As Object
    If mSession Is Nothing Then
        Set mSession = New TMFakeComSession
        Set mSession.App = Me
    End If
    Set Session = mSession
End Function

Public Function CreateItemFromTemplate(ByVal path As String) As Object
    Created.Add path
    If Len(CreateError) > 0 Then Err.Raise 1004, "TMFakeComApp", CreateError
    Set CreateItemFromTemplate = NextItem
End Function
