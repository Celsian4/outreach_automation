VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMProblem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A problem for the report (model.Problem). Row is Empty for batch-level problems.
Option Explicit

Public Level As String       ' "error" or "warning"
Public Message As String
Public Row As Variant
