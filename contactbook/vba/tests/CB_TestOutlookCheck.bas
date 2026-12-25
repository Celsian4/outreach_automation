Attribute VB_Name = "CB_TestOutlookCheck"
' Tests for the Outlook check, with a stand-in for Outlook.
Option Explicit

Private Function Check(ByVal f As CBFakeMail) As String
    Set CB_OutlookCheck.OutlookFactory = f
    Check = CB_OutlookCheck.RunOutlookCheck("C:\Temp\check")
    Set CB_OutlookCheck.OutlookFactory = Nothing
End Function

Public Sub Run()
    Dim f As CBFakeMail, r As String

    CB_T.Start "OutlookCheck good"
    Set f = New CBFakeMail
    r = Check(f)
    CB_T.Has r, "OK    Reach Outlook from Excel: version 16.0.0.1"
    CB_T.Has r, "OK    Write an email's text and address"
    CB_T.Has r, "OK    Save it as a template"
    CB_T.Has r, "OK    Open the template and read it back"
    CB_T.Has r, "OK    Save it as a message"
    CB_T.Has r, "Passed 5; failed 0"
    CB_T.EqNote f.Closed, 2, "both emails closed"
    CB_T.EqNote f.Files, "|", "no scratch files left"
    CB_T.EqNote f.Sent, 0, "nothing sent"

    CB_T.Start "OutlookCheck no Outlook"
    Set f = New CBFakeMail
    f.Missing = True
    r = Check(f)
    CB_T.Has r, "FAIL  Reach Outlook from Excel: ActiveX component can't create object"
    CB_T.Has r, "Passed 0; failed 1"

    CB_T.Start "OutlookCheck refused"
    Set f = New CBFakeMail
    f.Refuses = True
    r = Check(f)
    CB_T.Has r, "FAIL  Write an email's text and address: Application-defined"
    CB_T.Has r, "Passed 1; failed 1"
    CB_T.EqNote f.Closed, 1, "closed after the error"

    CB_T.Start "OutlookCheck can't save"
    Set f = New CBFakeMail
    f.RefusesSaving = True
    r = Check(f)
    CB_T.Has r, "FAIL  Save it as a template: The operation failed."
    CB_T.EqNote f.Closed, 1, "closed after the error"

    CB_T.Start "OutlookCheck body lost"
    Set f = New CBFakeMail
    f.LosesBody = True
    r = Check(f)
    CB_T.Has r, "FAIL  Open the template and read it back: the text came back as """""
    CB_T.EqNote f.Files, "|", "no scratch files left"

    CB_T.Start "OutlookCheck answer"
    CB_T.Eq CB_OutlookCheck.WarningLine(True), "ASKED Outlook showed a message asking to allow access"
    CB_T.Eq CB_OutlookCheck.WarningLine(False), "OK    Outlook showed no message asking to allow access"
End Sub
