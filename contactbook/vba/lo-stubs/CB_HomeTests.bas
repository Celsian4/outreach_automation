Attribute VB_Name = "CB_HomeTests"
' Tests of the Contact Book window's own code (vba/CBHome.txt), for LibreOffice only, on
' templatemerge's stand-in controls. How it looks and behaves for real is in docs/smoke-test.md.
' Never import this file into Outlook.
Option Explicit

Private Const BUTTONS As String = "btnOpenBook|btnChooseCase|btnFind|btnImport|btnColumns|btnApplyReview|btnShowSheets|btnCheck|btnRules|btnList|btnShowList|btnSaveList|btnGenerate|btnMarkSent|btnAttorney|btnBringBack|btnTables|btnSaveTables"

Private mHome As CBHome
Private mAnswers As CBFakeAnswers
Private mStore As CBFakeStore
Private mSeen As String

Public Function RunHome() As String
    CB_T.Reset
    CB_Schema.FixedToday = "2026-12-23"
    On Error GoTo Failed
    Set mAnswers = New CBFakeAnswers
    Set mStore = New CBFakeStore
    CB_Schema.SeedDefaults mStore
    Set CB_Ask.Fake = mAnswers
    Set CB_Main.FakeState = New TMMap
    Set CB_Main.FakeStore = mStore
    Set CB_Excel.FakeExcel = Application
    CB_TestScreens.Begin
    Set mHome = New CBHome
    Layout "as it opens without a book"
    More
    Look
    Presses
    RunHome = CB_T.Summary()
    Exit Function
Failed:
    CB_T.Stopped Err.Description
    RunHome = CB_T.Summary()
End Function

Private Function Said() As String
    Said = mHome.Ctl("txtResult").Text
End Function

Private Sub Click(ByVal button As String, ByVal answers As String)
    mAnswers.Give answers
    CallByName mHome, button & "_Click", VbMethod
End Sub

Private Sub Layout(ByVal note As String)
    Dim c As Object, d As Object, i As Long, j As Long, items As Collection
    CB_T.Start "Layout " & note
    CB_T.Has mHome.Host.Caption, "Contact Book (version "
    Set items = mHome.Host.Controls.Items
    For i = 1 To items.Count
        Set c = items.Item(i)
        If InPlace(c) Then CB_T.Truth c.Left >= 0 And c.Left + c.Width <= mHome.Host.InsideWidth() And c.Top >= 0 And c.Top + c.Height <= mHome.Host.InsideHeight(), c.Name & " fits in the window"
        For j = i + 1 To items.Count
            Set d = items.Item(j)
            If InPlace(c) And InPlace(d) Then If c.Left < d.Left + d.Width And d.Left < c.Left + c.Width And c.Top < d.Top + d.Height And d.Top < c.Top + c.Height Then CB_T.Truth False, c.Name & " covers " & d.Name
        Next j
    Next i
    CB_T.Truth mHome.Ctl("txtResult").Locked And mHome.Ctl("txtResult").MultiLine, "the answers can be read and copied, not changed"
End Sub

' A button is checked by its frame, and the band lies behind the labels on purpose.
Private Function InPlace(ByVal c As Object) As Boolean
    InPlace = c.Name <> "lblBand" And Left$(c.Name, 3) <> "btn" And c.Visible
End Function

Private Function Shown() As String
    Dim names As Variant, i As Long, b As Object
    names = Split(BUTTONS & "|btnSelfTest", "|")
    For i = 0 To UBound(names)
        Set b = mHome.Ctl(names(i))
        If b.Visible <> b.Parent.Visible Then Shown = Shown & "(" & names(i) & " differs from its frame) "
        If Not b.Visible Then Shown = Shown & Mid$(names(i), 4) & " "
    Next i
End Function

Private Sub More()
    Dim tall As Single
    CB_T.Start "More"
    CB_T.EqNote Shown(), "Columns ApplyReview ", "without a book, New or open book is in sight"
    tall = mHome.Host.Height
    mHome.btnMore_Click
    CB_T.EqNote Shown(), "OpenBook Columns ApplyReview ShowSheets Check Tables SaveTables SelfTest ", "hidden"
    CB_T.Truth mHome.Host.Height < tall And mHome.Ctl("btnMore").Caption = "More", "a shorter window"
    Layout "without More"
    mHome.btnMore_Click
    CB_T.Eq mHome.Host.Height & " " & mHome.Ctl("btnMore").Caption, tall & " Less"
End Sub

Private Sub Look()
    Dim names As Variant, i As Long, b As Object, places As String
    CB_T.Start "Look"
    names = Split(BUTTONS & "|btnSelfTest|btnClose", "|")
    For i = 0 To UBound(names)
        Set b = mHome.Ctl(names(i))
        CB_T.EqNote b.Parent.Name, "fra" & names(i), "in its own frame"
        CB_T.Truth b.Left < 0 And b.Top < 0 And b.Left + b.Width > b.Parent.Width And b.Top + b.Height > b.Parent.Height, names(i) & " hides its edge"
    Next i
    Set b = mHome.Ctl("btnList").Parent
    CB_T.EqNote b.Left & " " & b.Top & " " & b.Width & " " & b.Height, "141 162 121 24", "in its row"
    CB_T.Eq Hex$(mHome.Ctl("btnList").BackColor) & " " & Hex$(mHome.Ctl("btnRules").BackColor), "4F3116 FFFFFF"
    CB_T.Eq Hex$(mHome.Host.BackColor) & " " & Hex$(mHome.Ctl("lblBand").BackColor) & " " & mHome.Ctl("lblBand").Height, "FFFFFF 4F3116 84"
    CB_T.EqNote Hex$(mHome.Ctl("lblBook").ForeColor) & " " & Hex$(mHome.Ctl("lblBook").BackColor), "FFFFFF 4F3116", "readable on the band"
    CB_T.Eq mHome.Ctl("lblStatus").Font.Name & " " & mHome.Ctl("txtResult").Font.Name, "Georgia Segoe UI"
End Sub

Private Sub Presses()
    Dim names As Variant, i As Long, cancelIt As Integer
    CB_T.Start "NothingOpen"
    CB_T.Eq mHome.Ctl("lblBook").Caption, "none yet: press New or open book"
    CB_T.Eq mHome.Ctl("lblCase").Caption & "|" & mHome.Ctl("lblImport").Caption & "|" & mHome.Ctl("lblList").Caption, "none|none|none"

    CB_T.Start "EveryButton"
    names = Split(BUTTONS, "|")
    For i = 0 To UBound(names)
        CB_Start.Answer = "Press New or open book first."
        Click names(i), ""
        If names(i) = "btnOpenBook" Then
            CB_T.Eq Said(), "Cancelled."
        Else
            CB_T.EqNote Said(), "Press New or open book first.", names(i)
        End If
        CB_T.Truth mHome.Ctl(names(i)).Enabled, names(i) & " is on again"
    Next i

    CB_T.Start "ShowsWhatIsOpen"
    Click "btnOpenBook", "yes|/books/Main.accdb"
    CB_T.Eq Said(), "The contact book is open: /books/Main.accdb"
    CB_T.Eq mHome.Ctl("lblStatus").Caption, "New or open book:"
    CB_T.Eq mHome.Ctl("lblBook").Caption, "/books/Main.accdb"
    Click "btnChooseCase", "Doe v. Sample|yes|"
    CB_T.Eq mHome.Ctl("lblCase").Caption, "C1001 Doe v. Sample"
    Click "btnRules", ""
    CB_T.EqNote mHome.Ctl("lblList").Caption, "none", "only the rules yet"

    CB_T.Start "ImportButtons"
    CB_Main.FakeState.Add "ImportPath", "/x/Past sheet.xlsx"
    CB_Main.FakeState.Add "ImportCase", "C1001 Doe v. Sample"
    Click "btnChooseCase", "Doe v. Sample"
    CB_T.EqNote Shown(), "", "both, while an import waits"
    Layout "with an import"
    CB_Main.FakeState.Add "ImportFile", "Past sheet.xlsx"
    CB_Main.FakeState.Add "ImportKind", "attorney"
    Click "btnChooseCase", "Doe v. Sample"
    CB_T.EqNote Shown(), "Columns ", "a sheet that came back has no columns to choose"
    CB_Main.FakeState.Add "ImportPath", ""
    CB_Main.FakeState.Add "ImportFile", ""
    CB_Main.FakeState.Add "ImportKind", ""
    CB_Main.FakeState.Add "ImportCase", ""

    CB_T.Start "LinesAndProblems"
    Click "btnApplyReview", ""
    CB_T.Eq mHome.Ctl("lblStatus").Caption, "Apply review couldn't be done:"
    CB_T.Eq Said(), "There is nothing to apply. Press Import a sheet or Bring back a sheet first."
    CB_TestScreens.TypeIn "List rules", 2, 1, "Include tag"
    CB_TestScreens.TypeIn "List rules", 2, 2, "Academic"
    Click "btnList", ""
    CB_T.Has Said(), "0 amici on the list." & vbCrLf & vbCrLf & "In Excel"
    CB_T.Eq mHome.Ctl("lblList").Caption, "C1001 Doe v. Sample"

    CB_T.Start "BusyWhileItWorks"
    mSeen = ""
    CB_Start.Answer = ""
    Click "btnFind", ""
    CB_T.Eq mSeen, "Generate off, still open, still open"
    CB_T.Eq Said(), ""

    CB_T.Start "GenerateWindow"
    CB_Start.Did = ""
    CB_Start.Answer = "No such window."
    Click "btnGenerate", ""
    CB_T.EqNote CB_Start.Did & Said(), "generate case No such window.", "opened, and what went wrong is said"
    CB_T.Eq mHome.Ctl("lblStatus").Caption, "Generate emails couldn't be done:"
    CB_Start.Answer = ""
    Click "btnGenerate", ""
    CB_T.Has Said(), "is for C1001 Doe v. Sample."
    CB_Start.Did = ""
    Click "btnChooseCase", "Doe v. Sample"
    CB_T.EqNote CB_Start.Did, "case ", "the other window is told"

    CB_T.Start "SelfTestStops"
    Click "btnSelfTest", ""
    CB_T.Has Said(), "Excel is missing"
    CB_T.Truth mHome.Ctl("btnSelfTest").Enabled, "on again"

    CB_T.Start "Closing"
    CB_Start.Refuses = True
    cancelIt = 0
    mHome.UserForm_QueryClose cancelIt, 0
    CB_T.EqNote cancelIt <> 0, True, "stays while the other window works"
    CB_Start.Refuses = False
    cancelIt = 0
    mHome.UserForm_QueryClose cancelIt, 0
    CB_T.Eq cancelIt, 0
    CB_T.Eq mStore.Path(), ""
    CB_T.Has CB_Start.Did, "closed"
    CB_T.Truth CB_Screens.SheetsFile Is Nothing, "lets go of Excel"
    mHome.btnClose_Click
    CB_T.Truth mHome.Host.Unloaded, "Close closes it"
End Sub

' Called by the stand-in for the search window while Find or edit runs.
Public Sub TryWhileBusy()
    Dim cancelIt As Integer
    mSeen = "Generate " & IIf(mHome.Ctl("btnGenerate").Enabled, "on", "off") & IIf(mHome.Ctl("btnGenerate").Parent.Enabled, " but not its frame", "")
    mHome.UserForm_QueryClose cancelIt, 0
    mSeen = mSeen & IIf(cancelIt <> 0, ", still open", ", closed")
    mHome.btnClose_Click
    mSeen = mSeen & IIf(mHome.Host.Unloaded, ", closed", ", still open")
End Sub
