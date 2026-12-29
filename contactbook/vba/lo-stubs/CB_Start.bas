Attribute VB_Name = "CB_Start"
' LibreOffice stand-in for vba/CB_Start.bas, which opens real windows. Never import this file
' into Outlook.
Option Explicit

Public Answer As String          ' what FindWindow says
Public Opened As Long
Public GenerateOpen As Boolean
Public Refuses As Boolean        ' the Generate emails window is working
Public Did As String             ' which windows were opened, closed or told of the case

' Tries, while the Contact Book window is busy, what a person could: another button, closing.
Public Function FindWindow() As String
    Opened = Opened + 1
    CB_HomeTests.TryWhileBusy
    FindWindow = Answer
End Function

Public Function GenerateWindow() As String
    Did = Did & "generate "
    GenerateOpen = True
    GenerateWindow = Answer
End Function

Public Function CloseGenerate() As Boolean
    If Refuses Then Exit Function
    Did = Did & "closed "
    GenerateOpen = False
    CloseGenerate = True
End Function

Public Function CaseShown() As Boolean
    If GenerateOpen Then Did = Did & "case "
    CaseShown = GenerateOpen
End Function

Public Sub ViewEmails(ByVal folder As String)
    Did = Did & "view " & folder & " "
End Sub
