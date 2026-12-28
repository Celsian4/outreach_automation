Attribute VB_Name = "CB_Start"
' ContactBook opens the Contact Book window. Put it on the Quick Access Toolbar.
' It names the windows directly, so it lives apart from CB_Main, and the LibreOffice checks use
' vba/lo-stubs/CB_Start.bas instead.
Option Explicit

Private mHome As CBHome          ' it stays open beside Outlook and Excel

Public Sub ContactBook()
    If CB_Main.IsBusy() Then Exit Sub
    On Error Resume Next
    If Not mHome Is Nothing Then Unload mHome
    On Error GoTo Failed
    Set mHome = New CBHome
    mHome.Show 0                 ' vbModeless: Outlook and Excel stay usable
    Exit Sub
Failed:
    MsgBox "The Contact Book window couldn't open: " & Err.Description & " (error " & Err.Number & ").", vbExclamation, "Contact book"
End Sub

' The search-and-edit window, on top until it is closed. Returns what went wrong, or "".
Public Function FindWindow() As String
    Dim f As CBForm
    On Error GoTo Failed
    CB_Main.Book
    Set f = New CBForm
    f.Show
    Exit Function
Failed:
    FindWindow = Err.Description
End Function
