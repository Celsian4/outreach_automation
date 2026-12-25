Attribute VB_Name = "CB_OutlookCheck"
' Checks whether Excel may write email files through Outlook on this PC, which decides where the
' Contact Book can generate emails. Run ContactBookOutlookCheck in Excel with Outlook open.
' It makes one scratch email to someone@example.org, saves it as two files in the Temp folder,
' reads it back and deletes the files. It never sends, and leaves nothing in Outlook.
' This file works on its own: it needs no other module.
Option Explicit

Private Const OL_MAIL As Long = 0
Private Const OL_DISCARD As Long = 1
Private Const OL_TEMPLATE As Long = 2
Private Const OL_MSG_UNICODE As Long = 9
Private Const MARK As String = "Contact Book check"
Private Const ADDRESS As String = "someone@example.org"

' Tests put a stand-in here; on the PC it stays Nothing and the real Outlook is used.
Public OutlookFactory As Object

Private mLines As String
Private mPassed As Long
Private mFailed As Long
Private mStarted As Double

Public Sub ContactBookOutlookCheck()
    Dim report As String, asked As Boolean, ws As Object, parts() As String, i As Long
    If MsgBox("Have Outlook open first. This writes one scratch email to two files in your Temp folder, reads it back and deletes it. Nothing is sent." & vbLf & vbLf & _
              "Watch whether Outlook shows a message asking to allow a program access. If it does, choose Allow.", _
              vbOKCancel + vbInformation, "Outlook check") <> vbOK Then Exit Sub
    report = "Excel " & Application.Version & vbLf & RunOutlookCheck(Environ$("TEMP") & "\ContactBookOutlookCheck-" & Format$(Now, "yyyymmdd-hhnnss"))
    asked = (MsgBox("Did Outlook show a message asking whether to allow a program access?", vbYesNo + vbQuestion, "Outlook check") = vbYes)
    parts = Split(report & vbLf & WarningLine(asked), vbLf)
    Set ws = Workbooks.Add.Worksheets(1)
    ws.Columns(1).NumberFormat = "@"
    For i = 0 To UBound(parts)
        ws.Cells(i + 1, 1).Value = parts(i)
    Next i
    ws.Columns(1).ColumnWidth = 120
    MsgBox "Done. The results are in the new workbook. Copy column A and send it back.", vbInformation, "Outlook check"
End Sub

Public Function WarningLine(ByVal asked As Boolean) As String
    If asked Then
        WarningLine = "ASKED Outlook showed a message asking to allow access"
    Else
        WarningLine = "OK    Outlook showed no message asking to allow access"
    End If
End Function

' Runs the steps in order, stopping at the first that fails, and returns a line for each with
' the seconds it took, then the totals. stem: where the scratch files go, without an extension.
Public Function RunOutlookCheck(ByVal stem As String) As String
    Dim app As Object
    mLines = ""
    mPassed = 0
    mFailed = 0
    mStarted = Timer
    If Reach(app) Then
        If WriteTemplate(app, stem & ".oft") Then ReadTemplate app, stem & ".oft", stem & ".msg"
    End If
    RemoveScratch stem & ".oft"
    RemoveScratch stem & ".msg"
    RunOutlookCheck = mLines & "Passed " & mPassed & "; failed " & mFailed
End Function

Private Function Reach(ByRef app As Object) As Boolean
    On Error GoTo Failed
    If OutlookFactory Is Nothing Then
        Set app = CreateObject("Outlook.Application")
    Else
        Set app = OutlookFactory.Make("Outlook.Application")
    End If
    Note True, "Reach Outlook from Excel", "version " & app.Version
    Reach = True
    Exit Function
Failed:
    Note False, "Reach Outlook from Excel", Err.Description
End Function

Private Function WriteTemplate(ByVal app As Object, ByVal path As String) As Boolean
    Dim mail As Object, doing As String
    On Error GoTo Failed
    doing = "Write an email's text and address"
    Set mail = app.CreateItem(OL_MAIL)
    mail.Subject = MARK
    mail.HTMLBody = "<html><body><p>" & MARK & "</p></body></html>"
    mail.Recipients.Add ADDRESS
    mail.Recipients.ResolveAll
    Note True, doing, ""
    doing = "Save it as a template"
    mail.SaveAs path, OL_TEMPLATE
    Note Exists(path), doing, IIf(Exists(path), "", "no file was written")
    WriteTemplate = Exists(path)
    Discard mail
    Exit Function
Failed:
    Note False, doing, Err.Description
    Discard mail
End Function

Private Sub ReadTemplate(ByVal app As Object, ByVal path As String, ByVal messagePath As String)
    Dim mail As Object, doing As String, html As String, sendTo As String
    On Error GoTo Failed
    doing = "Open the template and read it back"
    Set mail = app.CreateItemFromTemplate(path)
    html = mail.HTMLBody
    If mail.Recipients.Count > 0 Then sendTo = mail.Recipients.Item(1).Address
    If InStr(html, MARK) = 0 Then
        Note False, doing, "the text came back as """ & Left$(html, 80) & """"
    ElseIf InStr(1, sendTo, ADDRESS, vbTextCompare) = 0 Then
        Note False, doing, "the address came back as """ & sendTo & """"
    Else
        Note True, doing, ""
        doing = "Save it as a message"
        mail.SaveAs messagePath, OL_MSG_UNICODE
        Note Exists(messagePath), doing, IIf(Exists(messagePath), "", "no file was written")
    End If
    Discard mail
    Exit Sub
Failed:
    Note False, doing, Err.Description
    Discard mail
End Sub

' Closes without saving, so nothing stays in Outlook. Close is a VBA keyword, so a stand-in
' can't have a member with that name.
Private Sub Discard(ByVal mail As Object)
    If mail Is Nothing Then Exit Sub
    On Error Resume Next
    If OutlookFactory Is Nothing Then
        mail.Close OL_DISCARD
    Else
        mail.CloseIt
    End If
End Sub

Private Sub Note(ByVal ok As Boolean, ByVal what As String, ByVal detail As String)
    Dim s As String, seconds As Double
    seconds = Timer - mStarted
    If seconds < 0 Then seconds = 0                       ' past midnight
    If ok Then
        mPassed = mPassed + 1
        s = "OK    "
    Else
        mFailed = mFailed + 1
        s = "FAIL  "
    End If
    s = s & what
    If Len(detail) > 0 Then s = s & ": " & Trim$(Replace(Replace(detail, vbCr, " "), vbLf, " "))
    mLines = mLines & s & " (" & Format$(seconds, "0.0") & " s)" & vbLf
    mStarted = Timer
End Sub

Private Function Exists(ByVal path As String) As Boolean
    If OutlookFactory Is Nothing Then
        Exists = Len(Dir$(path)) > 0
    Else
        Exists = OutlookFactory.HasFile(path)
    End If
End Function

Private Sub RemoveScratch(ByVal path As String)
    On Error Resume Next
    If Not OutlookFactory Is Nothing Then
        OutlookFactory.RemoveFile path
    ElseIf Len(Dir$(path)) > 0 Then
        Kill path
    End If
End Sub
