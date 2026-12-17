VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMTemplateInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What the engine needs to know about a template (model.TemplateInfo).
Option Explicit

Public Path As String
Public Subject As String
Public Html As String
Public IsHtml As Boolean
Public ToList As Collection
Public CcList As Collection
Public BccList As Collection
Public AttachmentNames As Collection

Private Sub Class_Initialize()
    Set ToList = New Collection
    Set CcList = New Collection
    Set BccList = New Collection
    Set AttachmentNames = New Collection
End Sub
