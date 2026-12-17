VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMRecipientEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' How a row changes one recipient line (model.RecipientEdit): Mode "add" or "replace".
Option Explicit

Public Mode As String
Public Addresses As Collection

Private Sub Class_Initialize()
    Set Addresses = New Collection
End Sub
