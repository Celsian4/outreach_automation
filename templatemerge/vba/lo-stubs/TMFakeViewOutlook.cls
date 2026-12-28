VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeViewOutlook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' LibreOffice stand-in for TMClassicOutlook.ReadEmail in the window tests: every email reads as
' text made from its file name. Never import this file into Outlook.
Option Explicit

Public Calls As Collection       ' of "file name|prefix"
Public FailOn As TMMap           ' file names that can't be opened

Private Sub Class_Initialize()
    Set Calls = New Collection
    Set FailOn = New TMMap
End Sub

Public Function ReadEmail(ByVal path As String, ByVal pagesFolder As String, ByVal prefix As String) As TMEmail
    Dim email As New TMEmail, nm As String
    nm = TM_Util.PathName(path)
    Calls.Add nm & "|" & prefix
    If FailOn.Exists(nm) Then Err.Raise 1004, "TMFakeViewOutlook", "locked"
    email.Info.Path = path
    email.Info.Subject = "Subject of " & nm
    email.Info.IsHtml = True
    email.Info.Html = "<html><head></head><body>Body of " & nm & " <img src=""cid:logo""></body></html>"
    email.Info.ToList.Add "to-" & TM_Util.PathStem(path) & "@x.com"
    email.Body = "Plain body of " & nm
    email.Images.Add "logo", prefix & "-1.png"
    Set ReadEmail = email
End Function
