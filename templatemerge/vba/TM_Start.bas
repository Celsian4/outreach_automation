Attribute VB_Name = "TM_Start"
' TemplateMerge: opens the window. Put this macro on the Quick Access Toolbar.
' It names the TMForm UserForm directly, so it lives apart from TM_Main and is not loaded by the
' LibreOffice check (scripts/check_vba.sh), which has no form. (VBA.UserForms.Add("TMForm") gave
' "Object required" in Outlook.)
Option Explicit

Public Sub TemplateMerge()
    Dim f As TMForm
    Set f = New TMForm
    f.Caption = TM_Main.WindowTitle()
    f.Show
End Sub
