Attribute VB_Name = "CB_GenerateTests"
' Tests of the Generate emails window's own code (vba/CBGenerate.txt), for LibreOffice only, on
' templatemerge's stand-in controls. Never import this file into Outlook.
Option Explicit

Private Const BUTTONS As String = "btnBrowse|btnAdd|btnRemove|btnNew|btnChoose|btnShow|btnCheck|btnGenerate|btnView|btnFolder|btnMarkSent|btnClose"

Private mForm As CBGenerate
Private mAnswers As CBFakeAnswers
Private mStore As CBFakeStore

Public Function RunGenerate() As String
    CB_T.Reset
    CB_Schema.FixedToday = "2026-12-23"
    On Error GoTo Failed
    Set mAnswers = New CBFakeAnswers
    Set mStore = CB_TestSaved.ListBook()
    Set CB_Ask.Fake = mAnswers
    Set CB_Main.FakeState = New TMMap
    CB_Main.FakeState.Add "Book", "/books/Main.accdb"
    Set CB_Main.FakeStore = mStore
    Set CB_Main.FakeOutlook = New TMFakeOutlook
    Set CB_Excel.FakeExcel = Application
    CB_TestScreens.Begin
    Layout
    Presses
    Working
    RunGenerate = CB_T.Summary()
    Exit Function
Failed:
    CB_T.Stopped Err.Description
    RunGenerate = CB_T.Summary()
End Function

Private Function Said() As String
    Said = mForm.Ctl("txtReport").Text
End Function

Private Sub Click(ByVal button As String, ByVal answers As String)
    mAnswers.Give answers
    CallByName mForm, button & "_Click", VbMethod
End Sub

Private Function InPlace(ByVal c As Object) As Boolean
    InPlace = c.Name <> "lblBand" And Left$(c.Name, 3) <> "btn"
End Function

Private Sub Layout()
    Dim c As Object, d As Object, i As Long, j As Long, items As Collection, names As Variant
    CB_T.Start "GenerateLayout"
    Set mForm = New CBGenerate
    Set items = mForm.Host.Controls.Items
    For i = 1 To items.Count
        Set c = items.Item(i)
        If InPlace(c) Then CB_T.Truth c.Left >= 0 And c.Left + c.Width <= mForm.Host.InsideWidth() And c.Top >= 0 And c.Top + c.Height <= mForm.Host.InsideHeight(), c.Name & " fits in the window"
        For j = i + 1 To items.Count
            Set d = items.Item(j)
            If InPlace(c) And InPlace(d) Then If c.Left < d.Left + d.Width And d.Left < c.Left + c.Width And c.Top < d.Top + d.Height And d.Top < c.Top + c.Height Then CB_T.Truth False, c.Name & " covers " & d.Name
        Next j
    Next i
    names = Split(BUTTONS & "|btnStop", "|")
    For i = 0 To UBound(names)
        CB_T.EqNote mForm.Ctl(names(i)).Parent.Name, "fra" & names(i), "in its own frame"
    Next i
    CB_T.Truth Not mForm.Ctl("btnStop").Enabled, "nothing to stop yet"
    CB_T.Eq mForm.Ctl("lblCase").Caption, "none: press Choose case in the Contact Book window"
End Sub

Private Sub Presses()
    Dim names As Variant, i As Long, note As String
    CB_T.Start "GenerateButtons"
    names = Split(BUTTONS, "|")
    For i = 0 To UBound(names) - 1
        Click names(i), ""
        CB_T.EqNote Len(Said()) > 0, True, names(i) & " says something"
        If names(i) = "btnCheck" Then CB_T.Has Said(), "Choose the case first"
        CB_T.Truth mForm.Ctl(names(i)).Enabled, names(i) & " is on again"
    Next i
    CB_T.Start "ShowsTheCase"
    CB_Main.FakeState.Add "Case", "C1001 Doe v. Sample"
    mForm.ShowCase
    CB_T.Eq mForm.Ctl("lblCase").Caption & "|" & mForm.Ctl("txtTemplate").Text & "|" & mForm.Ctl("txtSheet").Text, "C1001 Doe v. Sample|none chosen yet|none yet: press New"
    Click "btnAdd", "/files/One.pdf"
    Click "btnAdd", "/files/Two.pdf"
    CB_T.Eq mForm.Ctl("lblStatus").Caption, "Add attachment:"
    CB_T.Eq mForm.Ctl("lstFiles").Listed.Count, 2
    Click "btnRemove", ""
    CB_T.Eq mForm.Ctl("lblStatus").Caption, "Remove attachment couldn't be done:"
    mForm.Ctl("lstFiles").ListIndex = 1
    Click "btnRemove", ""
    CB_T.Has Said(), "Two.pdf isn't attached any more."
    CB_T.Eq mForm.Ctl("lstFiles").Listed.Count & mForm.Ctl("lstFiles").Listed.Item(1), "1/files/One.pdf"
    CB_Start.Did = ""
    Click "btnView", ""
    CB_T.Eq CB_Start.Did & Said(), "No drafts have been generated for this case yet, or their folder was moved."
End Sub

' Drafts made from the window.
Private Sub Working()
    Dim ol As TMFakeOutlook, info As TMTemplateInfo, files As String, path As String, cancelIt As Integer
    files = Environ("CB_TEST_DIR")
    If Len(files) = 0 Then Exit Sub
    CB_T.Start "GenerateFromTheWindow"
    Set ol = CB_Main.FakeOutlook
    path = TM_Util.PathJoin(files, "Window.oft")
    TM_Util.WriteUtf8File path, "made up"
    Set info = CB_TestGenerate.Template("{Case}", "<p>Dear {First name},</p>")
    info.Path = path
    ol.Templates.Add path, info
    Click "btnBrowse", path
    CB_T.Eq mForm.Ctl("txtTemplate").Text, path
    mForm.Ctl("lstFiles").ListIndex = 0
    Click "btnRemove", ""
    Click "btnNew", files
    CB_T.Has mForm.Ctl("txtSheet").Text, " email sheet"
    Click "btnGenerate", ""
    CB_T.Has Said(), "4 drafts saved in "
    CB_T.Eq mForm.Ctl("lblStatus").Caption, "Generate drafts:"
    CB_T.Truth CB_Main.Progress Is Nothing, "the build lets go of the window"
    CB_T.Truth Not mForm.Ctl("btnStop").Enabled, "Stop is off again"
    Click "btnView", ""
    CB_T.Eq CB_Start.Did, "view " & CB_Main.DraftsFolder() & " "

    CB_T.Start "StopFromTheWindow"
    mForm.Update 1, 4
    CB_T.Eq mForm.Ctl("lblStatus").Caption & mForm.Ctl("btnStop").Enabled, "Saving draft 1 of 4...True"
    mForm.btnStop_Click
    CB_T.EqNote mForm.Cancelled(), False, "Stop does nothing when nothing runs"

    CB_T.Start "ClosingGenerate"
    CB_Start.GenerateOpen = True
    mForm.UserForm_QueryClose cancelIt, 0
    CB_T.Eq cancelIt & CB_Start.GenerateOpen, "0False"
    mForm.btnClose_Click
    CB_T.Truth mForm.Host.Unloaded, "Close closes it"
End Sub
