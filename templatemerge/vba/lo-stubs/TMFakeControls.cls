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
Public Owner As Object           ' the window or frame these are on
Public Window As TMFakeControls  ' for a frame's: the window's, which lists them too, as the real one does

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
    Set c.Parent = Owner
    If progId = "Forms.Frame.1" Then
        Set c.Controls = New TMFakeControls
        Set c.Controls.Owner = c
        Set c.Controls.Window = Me
    End If
    Items.Add c
    If Not Window Is Nothing Then Window.Items.Add c
    Set Add = c
End Function

Public Function Count() As Long
    Count = Items.Count
End Function

' Counts from 0, as the real one does.
Public Function Item(ByVal index As Long) As TMFakeControl
    Set Item = Items.Item(index + 1)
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
