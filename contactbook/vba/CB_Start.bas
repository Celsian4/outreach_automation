Attribute VB_Name = "CB_Start"
' ContactBook opens the Contact Book window. Put it on the Quick Access Toolbar.
' It names the windows directly, so it lives apart from CB_Main, and the LibreOffice checks use
' vba/lo-stubs/CB_Start.bas instead.
Option Explicit

Public GenerateOpen As Boolean   ' the Generate emails window is open

Private mHome As CBHome          ' it stays open beside Outlook and Excel
Private mGenerate As CBGenerate  ' and so does this one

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
    If CB_Main.IsBusy() Then
        FindWindow = "Still working on the last button."
        Exit Function
    End If
    On Error GoTo Failed
    CB_Main.Book
    Set f = New CBForm
    f.Show
    Exit Function
Failed:
    FindWindow = Err.Description
End Function

' Opens the Generate emails window beside the others. Returns what went wrong, or "".
Public Function GenerateWindow() As String
    If Not CloseGenerate() Then Exit Function      ' it is working, and still open
    On Error GoTo Failed
    Set mGenerate = New CBGenerate
    mGenerate.Show 0             ' vbModeless: the email sheet can be edited meanwhile
    GenerateOpen = True
    Exit Function
Failed:
    GenerateWindow = "The Generate emails window couldn't open: " & Err.Description
End Function

' (Functions, so that they aren't offered as macros.) False when it is working and stays open.
Public Function CloseGenerate() As Boolean
    On Error Resume Next
    If GenerateOpen Then Unload mGenerate      ' which clears GenerateOpen unless it refuses
    If GenerateOpen Then Exit Function
    Set mGenerate = Nothing
    CloseGenerate = True
End Function

' After a button in the Contact Book window: the case may be another one now.
Public Function CaseShown() As Boolean
    On Error Resume Next
    If GenerateOpen Then mGenerate.ShowCase
    CaseShown = GenerateOpen
End Function

' TemplateMerge's viewer on a folder of drafts.
Public Sub ViewEmails(ByVal folder As String)
    TM_Start.ShowViewer folder
End Sub
