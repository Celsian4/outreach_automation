VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComProps"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for PropertyAccessor: a missing property raises, like Outlook.
Option Explicit

Public Props As TMMap
Public Broken As Boolean

Private Sub Class_Initialize()
    Set Props = New TMMap
End Sub

Public Function GetProperty(ByVal name As String) As Variant
    If Broken Or Not Props.Exists(name) Then Err.Raise 1004, "TMFakeComProps", "property not found"
    GetProperty = Props.Item(name)
End Function
