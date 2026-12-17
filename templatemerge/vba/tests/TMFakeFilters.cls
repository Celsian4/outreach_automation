VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeFilters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A stand-in for FileDialog.Filters.
Option Explicit

Public Count As Long

Public Sub Clear()
    Count = 0
End Sub

Public Sub Add(ByVal description As String, ByVal extensions As String)
    Count = Count + 1
End Sub
