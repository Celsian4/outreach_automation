Attribute VB_Name = "CB_FormTests"
' Tests of the Find or edit window's own code (vba/CBForm.txt), for LibreOffice only, on
' templatemerge's stand-in controls. Never import this file into Outlook.
Option Explicit

Private mForm As CBForm
Private mStore As CBFakeStore

Public Function RunForm() As String
    CB_T.Reset
    CB_Schema.FixedToday = "2026-12-23"
    On Error GoTo Failed
    Set mStore = CB_TestPropose.SmallBook()
    Set CB_Main.FakeState = New TMMap
    CB_Main.FakeState.Add "Book", "/books/Main.accdb"
    Set CB_Main.FakeStore = mStore
    Set CB_Excel.FakeExcel = Application
    CB_TestScreens.Begin
    Set mForm = New CBForm
    Typing
    Saving
    RunForm = CB_T.Summary()
    Exit Function
Failed:
    CB_T.Stopped Err.Description
    RunForm = CB_T.Summary()
End Function

Private Sub TypeText(ByVal text As String)
    mForm.Ctl("txtSearch").Text = text
    mForm.txtSearch_Change
End Sub

Private Function Found() As String
    Dim l As Object, i As Long, s As String
    Set l = mForm.Ctl("lstFound")
    For i = 0 To l.ListCount - 1
        s = s & l.Cell(i, 0) & " " & l.Cell(i, 1) & "|"
    Next i
    Found = s
End Function

Private Function Said() As String
    Said = mForm.Ctl("lblStatus").Caption
End Function

Private Sub Typing()
    CB_T.Start "ReadOnceAtTheStart"
    mStore.Insert "Aliases", CB_Schema.RowOf("AmicusID", 10002, "AliasName", "Quux")
    TypeText "quux"
    CB_T.EqNote Found(), "", "the book isn't read at every letter"

    CB_T.Start "Typing"
    TypeText "e"
    CB_T.Has Found(), "A10001 Example Rights League|"
    TypeText "leag"
    CB_T.Eq Found(), "A10001 Example Rights League|"
    CB_T.Eq Said(), "1 found."
    TypeText "dee@"
    CB_T.Eq Found(), "A10002 Prof. Dee Lane|"
    TypeText "zz"
    CB_T.Eq Found() & Said(), "0 found."
    TypeText ""
    CB_T.Eq Found() & Said(), ""

    CB_T.Start "UnsavedTextStays"
    TypeText "poe"
    mForm.Ctl("lstFound").ListIndex = 0
    mForm.lstFound_Click
    CB_T.Eq mForm.Ctl("txtAmicusName").Text & "|" & mForm.Ctl("txtLastName").Text, "Example Rights League|Poe"
    mForm.Ctl("txtNotes").Text = "half typed"
    TypeText "lane"
    CB_T.Eq mForm.Ctl("txtAmicusName").Text & "|" & mForm.Ctl("txtNotes").Text, "Example Rights League|half typed"
End Sub

Private Sub Saving()
    CB_T.Start "FoundAfterASave"
    mForm.Ctl("txtNotes").Text = ""
    mForm.Ctl("cboKind").Text = "Organization"
    mForm.Ctl("cboStatus").Text = "Active"
    mForm.Ctl("txtAmicusName").Text = "Sample Liberty Fund"
    TypeText "sample"
    CB_T.Eq Found(), ""
    mForm.btnSave_Click
    CB_T.Eq Said(), "Saved A10001."
    CB_T.EqNote Found(), "A10001 Sample Liberty Fund|", "without typing again"
    CB_T.Eq mStore.Find("Amici", 10001).GetText("AmicusName"), "Sample Liberty Fund"
End Sub
