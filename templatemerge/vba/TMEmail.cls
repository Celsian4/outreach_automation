VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMEmail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One saved email as the viewer shows it. Images maps a lower-case content ID to the name of the
' picture file TMClassicOutlook.ReadEmail put in the viewer's temporary folder.
Option Explicit

Public Info As TMTemplateInfo
Public Body As String            ' the plain-text body
Public Images As TMMap

Private Sub Class_Initialize()
    Set Info = New TMTemplateInfo
    Set Images = New TMMap
End Sub
