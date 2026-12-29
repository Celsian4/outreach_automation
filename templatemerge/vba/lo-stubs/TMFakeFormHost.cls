VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeFormHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' LibreOffice stand-in for a UserForm: scripts/vba_forms_for_lo.py turns "Me." in a window's code
' into "Host.", so the code runs against this. Never import this file into Outlook.
Option Explicit

Public Caption As String
Public Width As Single
Public Height As Single
Public StartUpPosition As Long
Public BackColor As Long
Public Controls As TMFakeControls
Public Hidden As Boolean
Public ShownAs As Long           ' what Show was given: 0 not blocking, 1 blocking; -1 never shown
Public Unloaded As Boolean

Private Sub Class_Initialize()
    Set Controls = New TMFakeControls
    Set Controls.Owner = Me
    ShownAs = -1
    Width = 240
    Height = 180
End Sub

' A window's borders and title bar take about this much.
Public Function InsideWidth() As Single
    InsideWidth = Width - 12
End Function

Public Function InsideHeight() As Single
    InsideHeight = Height - 30
End Function

Public Sub Hide()
    Hidden = True
End Sub
