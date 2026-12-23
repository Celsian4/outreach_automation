Attribute VB_Name = "CB_Start"
' Opens the search-and-edit window. It names the CBForm UserForm, so it lives apart from CB_Main
' and isn't loaded by scripts/check_vba.sh, which has no form.
Option Explicit

Public Sub ContactBookWindow()
    Dim f As CBForm
    On Error GoTo Failed
    CB_Main.Book
    Set f = New CBForm
    f.Show
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Contact book"
End Sub
