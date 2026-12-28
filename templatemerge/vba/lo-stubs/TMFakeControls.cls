VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeControls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' LibreOffice stand-in for a UserForm's Controls. Never import this file into Outlook.
Option Explicit

Public Items As Collection       ' of TMFakeControl, in the order added

Private Sub Class_Initialize()
    Set Items = New Collection
End Sub

' Fails for the control type named in TM_FormTests.RefuseControl, as a PC that blocks it would.
Public Function Add(ByVal progId As String, ByVal controlName As String, ByVal isVisible As Boolean) As TMFakeControl
    Dim c As New TMFakeControl
    If progId = TM_FormTests.RefuseControl Then Err.Raise 438, "TMFakeControls", "Invalid class string"
    c.ProgId = progId
    c.Name = controlName
    c.Visible = isVisible
    Items.Add c
    Set Add = c
End Function

Public Function Named(ByVal controlName As String) As TMFakeControl
    Dim c As TMFakeControl
    For Each c In Items
        If c.Name = controlName Then
            Set Named = c
            Exit Function
        End If
    Next c
    Err.Raise 5, "TMFakeControls", "No control named " & controlName
End Function
