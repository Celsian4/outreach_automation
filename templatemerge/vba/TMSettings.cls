VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The Settings tab (model.Settings), with the Python defaults.
Option Explicit

Public Template As String
Public OutputFolder As String
Public OutputFormat As String
Public FileName As String
Public TemplateAttachments As String
Public BlankFields As String
Public Font As String

Private Sub Class_Initialize()
    OutputFormat = "same as template"
    FileName = "{To}"
    TemplateAttachments = "keep"
    BlankFields = "skip row"
    Font = ""
End Sub
