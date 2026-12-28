Attribute VB_Name = "CB_SelfTest"
' LibreOffice stand-in for the self-test, which needs Excel and Access. Never import this file
' into Outlook.
Option Explicit

Public Function SelfTest() As String
    Err.Raise 1000, "CB_SelfTest", "Excel is missing"
End Function
