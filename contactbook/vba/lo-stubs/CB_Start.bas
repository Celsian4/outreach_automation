Attribute VB_Name = "CB_Start"
' LibreOffice stand-in for vba/CB_Start.bas, which opens real windows. Never import this file
' into Outlook.
Option Explicit

Public Answer As String          ' what FindWindow says
Public Opened As Long

' Tries, while the Contact Book window is busy, what a person could: another button, closing.
Public Function FindWindow() As String
    Opened = Opened + 1
    CB_HomeTests.TryWhileBusy
    FindWindow = Answer
End Function
