Attribute VB_Name = "CB_Ask"
' Every question the contact book asks, and its file pickers. Cancel is always "". Tests put a
' CBFakeAnswers in Fake.
Option Explicit

Public Fake As Object

Private Const TITLE As String = "Contact book"

' A line of text; "" for Cancel or nothing typed.
Public Function Ask(ByVal question As String, ByVal suggested As String) As String
    If Fake Is Nothing Then
        Ask = Trim$(InputBox(question, TITLE, suggested))
    Else
        Ask = Fake.NextAnswer(question)
    End If
End Function

' careful = Enter means No.
Public Function Confirm(ByVal question As String, Optional ByVal careful As Boolean = False) As Boolean
    If Fake Is Nothing Then
        Confirm = (MsgBox(question, vbYesNo + IIf(careful, vbExclamation + vbDefaultButton2, vbQuestion), TITLE) = vbYes)
    Else
        Confirm = (Fake.NextAnswer(question) = "yes")
    End If
End Function

' "yes", "no" or "".
Public Function YesNoCancel(ByVal question As String) As String
    If Fake Is Nothing Then
        Select Case MsgBox(question, vbYesNoCancel + vbQuestion, TITLE)
        Case vbYes
            YesNoCancel = "yes"
        Case vbNo
            YesNoCancel = "no"
        End Select
    Else
        YesNoCancel = Fake.NextAnswer(question)
    End If
End Function

' Something to read, with only OK to press.
Public Sub Tell(ByVal text As String, Optional ByVal problem As Boolean = False)
    If Fake Is Nothing Then
        MsgBox text, IIf(problem, vbExclamation, vbInformation), TITLE
    Else
        Fake.Told = text
    End If
End Sub

' Outlook has no file pickers, so xl, a hidden Excel, shows its own and is hidden again.
' filters is Excel's form: "Contact book (*.accdb),*.accdb".
Public Function PickOpen(ByVal xl As Object, ByVal title As String, ByVal filters As String) As String
    Dim picked As Variant
    If Not Fake Is Nothing Then
        PickOpen = Fake.NextAnswer(title)
        Exit Function
    End If
    TM_Excel.ShowForDialog xl
    picked = xl.GetOpenFilename(filters, , title)
    xl.Visible = False
    If VarType(picked) <> vbBoolean Then PickOpen = CStr(picked)
End Function

Public Function PickSave(ByVal xl As Object, ByVal title As String, ByVal filters As String, ByVal suggested As String) As String
    Dim picked As Variant
    If Not Fake Is Nothing Then
        PickSave = Fake.NextAnswer(title)
        Exit Function
    End If
    TM_Excel.ShowForDialog xl
    picked = xl.GetSaveAsFilename(suggested, filters, , title)
    xl.Visible = False
    If VarType(picked) <> vbBoolean Then PickSave = CStr(picked)
End Function

Public Function PickFolder(ByVal xl As Object, ByVal title As String, Optional ByVal startFolder As String = "") As String
    If Fake Is Nothing Then
        PickFolder = TM_Excel.PickFolder(xl, title, startFolder)
        xl.Visible = False
    Else
        PickFolder = Fake.NextAnswer(title)
    End If
End Function
