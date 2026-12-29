VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One Recipients row (model.Row). Values and CellErrors map normalised header -> text.
Option Explicit

Public Number As Long
Public Values As TMMap
Public CellErrors As TMMap

Private Sub Class_Initialize()
    Set Values = New TMMap
    Set CellErrors = New TMMap
End Sub
