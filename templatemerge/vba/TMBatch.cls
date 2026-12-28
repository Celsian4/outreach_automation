VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMBatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The whole workbook (model.Batch). SavedAt is Empty when unknown.
Option Explicit

Public Workbook As String
Public SavedAt As Variant
Public Settings As TMSettings
Public Attachments As Collection
Public Headers As Collection     ' normalised, in column order
Public HeaderLabels As TMMap     ' normalised header -> the header as typed
Public Rows As Collection

Private Sub Class_Initialize()
    Set Settings = New TMSettings
    Set Attachments = New Collection
    Set Headers = New Collection
    Set HeaderLabels = New TMMap
    Set Rows = New Collection
End Sub
