VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeKey"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' LibreOffice stand-in for the key a KeyDown event passes (MSForms.ReturnInteger).
' Never import this file into Outlook.
Option Explicit

Public Value As Long
