VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMRowPlan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Everything needed to write one email file (model.RowPlan). RecipientEdits maps "to"/"cc"/"bcc" -> TMRecipientEdit.
Option Explicit

Public Row As Long
Public Template As String
Public ToList As Collection
Public CcList As Collection
Public BccList As Collection
Public Subject As String
Public Html As String
Public Attachments As Collection
Public FileName As String
Public DropTemplateAttachments As Boolean
Public RecipientEdits As TMMap

Private Sub Class_Initialize()
    Set ToList = New Collection
    Set CcList = New Collection
    Set BccList = New Collection
    Set Attachments = New Collection
    Set RecipientEdits = New TMMap
End Sub
