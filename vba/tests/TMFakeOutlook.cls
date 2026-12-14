VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeOutlook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A stand-in for Outlook so the engine can be tested anywhere (tests/fakes.py FakeOutlook).
' Same contract as TMClassicOutlook: ReadTemplate and BuildEmail.
Option Explicit

Public Templates As TMMap     ' path -> TMTemplateInfo
Public Removed As Collection  ' names "removed" when asked to drop template attachments
Public FailOn As TMMap        ' file names whose build fails with "Disk full"
Public Unreadable As TMMap    ' template paths that can't be opened
Public Calls As Collection    ' of Collection(plan, outPath, fmt, drop)
Public Reads As Collection    ' template paths read, in order

Private Sub Class_Initialize()
    Set Templates = New TMMap
    Set Removed = New Collection
    Set FailOn = New TMMap
    Set Unreadable = New TMMap
    Set Calls = New Collection
    Set Reads = New Collection
End Sub

Public Function ReadTemplate(ByVal path As String) As TMTemplateInfo
    Reads.Add path
    If Unreadable.Exists(path) Or Not Templates.Exists(path) Then
        Err.Raise 1004, "TMFakeOutlook", "The file couldn't be opened"
    End If
    Set ReadTemplate = Templates.Item(path)
End Function

Public Function BuildEmail(ByVal plan As TMRowPlan, ByVal outPath As String, ByVal fmt As String, _
                           ByVal dropTemplateAttachments As Boolean) As Collection
    Dim call1 As New Collection
    If FailOn.Exists(plan.FileName) Then Err.Raise 1004, "TMFakeOutlook", "Disk full"
    call1.Add plan
    call1.Add outPath
    call1.Add fmt
    call1.Add dropTemplateAttachments
    Calls.Add call1
    TM_Util.WriteUtf8File outPath, "To: " & TM_Util.JoinList(plan.ToList, "; ") & vbLf & "Subject: " & plan.Subject & _
                                   vbLf & vbLf & plan.Html
    If dropTemplateAttachments Then
        Set BuildEmail = TM_Util.CopyList(Removed)
    Else
        Set BuildEmail = New Collection
    End If
End Function
