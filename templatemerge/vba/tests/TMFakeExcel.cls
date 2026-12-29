VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeExcel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A stand-in for Excel.Application with just what the file pickers use.
Option Explicit

Public Visible As Boolean
Public Caption As String
Public Hwnd As Long
Public Dialog As TMFakeFileDialog

Private Sub Class_Initialize()
    Caption = "Excel"
    Hwnd = 4242
    Set Dialog = New TMFakeFileDialog
End Sub

Public Function FileDialog(ByVal kind As Long) As TMFakeFileDialog
    Dialog.Kind = kind
    Set Dialog.Owner = Me
    Set FileDialog = Dialog
End Function
