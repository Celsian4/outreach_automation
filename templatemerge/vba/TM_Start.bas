Attribute VB_Name = "TM_Start"
' TemplateMerge opens the window; TemplateMerge_Viewer opens the last batch's emails. Put either on
' the Quick Access Toolbar.
' It names the UserForms directly, so it lives apart from TM_Main and is not loaded by the
' LibreOffice check (scripts/check_vba.sh), which has no form. (VBA.UserForms.Add("TMForm") gave
' "Object required" in Outlook.)
Option Explicit

Private mViewer As TMViewForm    ' the open viewer; it stays open beside Outlook

Public Sub TemplateMerge()
    Dim f As TMForm
    Set f = New TMForm
    f.Caption = TM_Main.WindowTitle()
    TM_View.NextFolder = ""
    f.Show
    If Len(TM_View.NextFolder) = 0 Then Exit Sub
    Unload f                     ' View emails only hid it
    ShowViewer TM_View.NextFolder
End Sub

' Opens the viewer on the last batch built, without the TemplateMerge window.
Public Sub TemplateMerge_Viewer()
    Dim folder As String
    folder = TM_Main.FolderToView("")
    If Len(folder) > 0 Then ShowViewer folder
End Sub

' The contact book opens it too.
Public Sub ShowViewer(ByVal folder As String)
    On Error Resume Next
    If Not mViewer Is Nothing Then Unload mViewer
    On Error GoTo Failed
    Set mViewer = New TMViewForm
    TM_View.OpenViewer mViewer, folder, TM_Main.OutlookAdapter()
    Exit Sub
Failed:
    MsgBox "The viewer couldn't open " & folder & ": " & Err.Description & " (error " & Err.Number & ").", _
           vbExclamation, "TemplateMerge viewer"
End Sub
