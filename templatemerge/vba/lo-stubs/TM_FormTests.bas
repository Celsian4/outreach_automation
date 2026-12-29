Attribute VB_Name = "TM_FormTests"
' Tests of the windows' own code (vba/TMForm.txt and vba/TMViewForm.txt), for LibreOffice only.
' scripts/vba_forms_for_lo.py turns each window into a class on fake controls (the TMFake...
' classes in this folder) and scripts/check_vba.sh runs RunFormTests. What they can't show is how
' the real controls look and behave: docs/vba-smoke-test.md covers that on the PC.
' Never import this file into Outlook.
Option Explicit

Public RefuseControl As String   ' a control type TMFakeControls.Add refuses, "" for none

Private mPassed As Long
Private mFailed As Long
Private mFailures As String

Private Sub T(ByVal name As String, ByVal ok As Boolean, ByVal detail As String)
    TM_Tests.Check name, ok, detail, mPassed, mFailed, mFailures
End Sub

Public Function RunFormTests() As String
    mPassed = 0
    mFailed = 0
    mFailures = ""
    Guarded "Layout"
    Guarded "Browse"
    Guarded "Unreadable"
    Guarded "Empty"
    Guarded "NoWebView"
    Guarded "Switch"
    Guarded "MergeWindow"
    Guarded "Look"
    Guarded "LookWithoutFrames"
    RunFormTests = "Window checks: passed " & mPassed & "; failed " & mFailed & vbLf & mFailures
End Function

Private Sub Guarded(ByVal group As String)
    RefuseControl = ""
    TM_Win.StubScreenW = 0
    TM_Win.StubScreenH = 0
    Set TM_View.FakeChoices = New TMMap      ' nothing remembered, and nothing kept on this machine
    On Error GoTo Failed
    Select Case group
    Case "Layout": TestLayout
    Case "Browse": TestBrowse
    Case "Unreadable": TestUnreadable
    Case "Empty": TestEmpty
    Case "NoWebView": TestNoWebView
    Case "Switch": TestSwitch
    Case "MergeWindow": TestMergeWindow
    Case "Look": TestLook
    Case "LookWithoutFrames": TestLookWithoutFrames
    End Select
    RemoveScratch
    Set TM_View.FakeChoices = Nothing
    Exit Sub
Failed:
    T "Window" & group, False, "stopped with error " & Err.Number & ": " & Err.Description
    RemoveScratch
    Set TM_View.FakeChoices = Nothing
End Sub

' ---------------------------------------------------------------- a made-up batch

Private Function Scratch() As String
    Scratch = TM_Util.PathJoin(TM_Tests.TempFolder(), "TemplateMerge window test")
End Function

Private Function EmptyFolder() As String
    EmptyFolder = TM_Util.PathJoin(TM_Tests.TempFolder(), "TemplateMerge window test empty")
End Function

Private Sub RemoveScratch()
    Dim nm As Variant
    On Error Resume Next
    For Each nm In Array("a.msg", "b.msg", "c.oft", "viewer-data.txt")
        Kill TM_Util.PathJoin(Scratch(), CStr(nm))
    Next nm
    RmDir Scratch()
    RmDir EmptyFolder()
End Sub

' Three emails; the data file knows the first two (Recipients rows 2 and 3).
Private Function MakeBatch() As String
    Dim nm As Variant, t As String
    RemoveScratch
    TM_Util.MakeFolder Scratch()
    For Each nm In Array("a.msg", "b.msg", "c.oft")
        TM_Util.WriteUtf8File TM_Util.PathJoin(Scratch(), CStr(nm)), "x"
    Next nm
    t = vbTab
    TM_Util.WriteUtf8File TM_Util.PathJoin(Scratch(), "viewer-data.txt"), "TemplateMerge viewer data 1" & vbLf & _
        "Email" & t & "a.msg" & t & "2" & vbLf & "Field" & t & "To" & t & "a@x.com" & vbLf & _
        "Field" & t & "First Name" & t & "Ann" & vbLf & _
        "Email" & t & "b.msg" & t & "3" & vbLf & "Field" & t & "To" & t & "b@x.com" & vbLf
    MakeBatch = Scratch()
End Function

Private Function Viewer(ByVal folder As String, ByRef ol As TMFakeViewOutlook) As TMViewForm
    Dim f As New TMViewForm
    Set ol = New TMFakeViewOutlook
    Set f.Ctl("cboJump").Watcher = f
    f.ShowBatch folder, ol
    Set Viewer = f
End Function

' What the window named the nth email it read: its pictures start with this, and so does its page.
Private Function Prefix(ByVal ol As TMFakeViewOutlook, ByVal n As Long) As String
    Dim c As String
    If n > ol.Calls.Count Then Exit Function
    c = ol.Calls.Item(n)
    Prefix = Mid$(c, InStr(c, "|") + 1)
End Function

Private Function Page(ByVal ol As TMFakeViewOutlook, ByVal n As Long) As String
    Page = TM_Util.PathJoin(TM_View.PagesFolder(), Prefix(ol, n) & ".htm")
End Function

Private Function ReadNames(ByVal ol As TMFakeViewOutlook) As String
    Dim c As Variant
    For Each c In ol.Calls
        ReadNames = ReadNames & Left$(CStr(c), InStr(CStr(c), "|") - 1) & ","
    Next c
End Function

' "web" or "text", whichever shows, then the switch's caption.
Private Function HasControl(ByVal host As TMFakeFormHost, ByVal controlName As String) As Boolean
    Dim c As TMFakeControl
    For Each c In host.Controls.Items
        If c.Name = controlName Then HasControl = True
    Next c
End Function

' The controls that came with the window's layout: not the colored band, nor the frames that hold
' the buttons.
Private Function OwnCount(ByVal host As TMFakeFormHost) As Long
    Dim c As TMFakeControl
    For Each c In host.Controls.Items
        If c.Name <> "lblBand" And Left$(c.Name, 3) <> "fra" Then OwnCount = OwnCount + 1
    Next c
End Function

' On a frame, which is checked in its place; or the band, which lies behind others on purpose.
Private Function NotInLayout(ByVal c As TMFakeControl) As Boolean
    NotInLayout = (c.Name = "lblBand") Or Not (c.Parent.Controls.Window Is Nothing)
End Function

Private Function BodyState(ByVal f As TMViewForm) As String
    If f.Ctl("txtBody").Visible Then BodyState = "text" Else BodyState = "web"
    If HasControl(f.Host, "webBody") Then
        If f.Ctl("webBody").Visible = f.Ctl("txtBody").Visible Then BodyState = "both or neither"
    End If
    BodyState = BodyState & " / " & f.Ctl("btnMode").Caption
End Function

Private Function ListText(ByVal c As TMFakeControl) As String
    ListText = TM_Util.JoinList(c.Listed, "|")
End Function

' ---------------------------------------------------------------- the viewer's layout

' Every control inside the window, and none over another (the text body and the web view share
' one place on purpose). A button in a frame counts as its frame.
Private Function LayoutFaults(ByVal host As TMFakeFormHost) As String
    Dim a As TMFakeControl, b As TMFakeControl, i As Long, j As Long, n As Long
    n = host.Controls.Items.Count
    For i = 1 To n
        Set a = host.Controls.Items.Item(i)
        If NotInLayout(a) Then GoTo NextControl
        If a.Left < 0 Or a.Top < 0 Or a.Width <= 0 Or a.Height <= 0 Or a.Left + a.Width > host.InsideWidth() + 0.01 Or _
           a.Top + a.Height > host.InsideHeight() + 0.01 Then
            LayoutFaults = LayoutFaults & a.Name & " is outside the window; "
        End If
        For j = i + 1 To n
            Set b = host.Controls.Items.Item(j)
            If Not NotInLayout(b) And a.Left < b.Left + b.Width And b.Left < a.Left + a.Width And _
               a.Top < b.Top + b.Height And b.Top < a.Top + a.Height Then
                If Not ((a.Name = "txtBody" And b.Name = "webBody") Or (a.Name = "webBody" And b.Name = "txtBody")) Then
                    LayoutFaults = LayoutFaults & a.Name & " overlaps " & b.Name & "; "
                End If
            End If
        Next j
NextControl:
    Next i
End Function

Private Sub LayoutAt(ByVal name As String, ByVal screenW As Single, ByVal screenH As Single, _
                     ByVal wantW As Single, ByVal wantH As Single)
    Dim f As TMViewForm, faults As String
    TM_Win.StubScreenW = screenW
    TM_Win.StubScreenH = screenH
    Set f = New TMViewForm
    faults = LayoutFaults(f.Host)
    T "ViewerLayout" & name, Len(faults) = 0 And OwnCount(f.Host) = 12, faults & OwnCount(f.Host) & " controls"
    T "ViewerSize" & name, Abs(f.Host.Width - wantW) < 0.5 And Abs(f.Host.Height - wantH) < 0.5, _
      f.Host.Width & " x " & f.Host.Height
    T "ViewerFieldsPanelWidth" & name, f.Ctl("txtFields").Width >= 200 And f.Ctl("txtFields").Width <= 340, _
      "fields panel " & f.Ctl("txtFields").Width
End Sub

Private Sub TestLayout()
    Dim f As TMViewForm, body As TMFakeControl, fields As TMFakeControl
    LayoutAt "Laptop", 1152, 606, 1082.88, 557.52       ' 1920 x 1080 at 125%
    LayoutAt "Small", 600, 380, 600, 380                ' never larger than the screen
    ' The list is narrow there, so it opens wider than it is.
    Set f = New TMViewForm
    T "ViewerNarrowListOpensWide", f.Ctl("cboJump").Width < 300 And f.Ctl("cboJump").ListWidth = 300, _
      "list " & f.Ctl("cboJump").Width & ", opens " & f.Ctl("cboJump").ListWidth
    LayoutAt "Medium", 660, 420, 640, 400               ' never smaller than this where it fits
    LayoutAt "Large", 2880, 1560, 1300, 960             ' never larger than this
    TM_Win.StubScreenW = 0
    TM_Win.StubScreenH = 0
    Set f = New TMViewForm
    Set body = f.Ctl("webBody")
    Set fields = f.Ctl("txtFields")
    T "ViewerPanelsSideBySide", fields.Left >= body.Left + body.Width And body.Width > 2 * fields.Width And _
      fields.Width >= 200 And body.Height > 380, "body " & body.Width & " x " & body.Height & ", fields " & fields.Width
    T "ViewerOpensMidScreen", f.Host.StartUpPosition = 2, "StartUpPosition " & f.Host.StartUpPosition
    T "ViewerStartsWithWebView", body.ProgId = "Shell.Explorer.2" And body.Silent And f.Ctl("btnMode").Enabled And _
      BodyState(f) = "web / Show plain text", BodyState(f)
    T "ViewerTextBoxesReadOnly", f.Ctl("txtHeader").Locked And fields.Locked And f.Ctl("txtBody").Locked And _
      fields.MultiLine And fields.ScrollBars = 2, "locked " & fields.Locked
End Sub

' ---------------------------------------------------------------- moving through a batch

Private Sub TestBrowse()
    Dim f As TMViewForm, ol As TMFakeViewOutlook, web As TMFakeControl, key As New TMFakeKey, page1 As String
    Dim folder As String, calls As Long, navs As Long
    folder = MakeBatch()
    Set f = Viewer(folder, ol)
    Set web = f.Ctl("webBody")
    T "ViewerTitleNamesBatch", f.Host.Caption = "TemplateMerge viewer - TemplateMerge window test", f.Host.Caption
    T "ViewerListsEmails", ListText(f.Ctl("cboJump")) = "Row 2 - a|Row 3 - b|c" And f.Ctl("cboJump").ListIndex = 0 And _
      f.Ctl("cboJump").Style = 2, ListText(f.Ctl("cboJump"))
    T "ViewerShowsFirstEmail", f.Ctl("lblPosition").Caption = "1 of 3" And f.Ctl("txtHeader").Text = "To: to-a@x.com" & _
      vbCrLf & "Subject: Subject of a.msg" & vbCrLf & "Attachments: (none)", f.Ctl("lblPosition").Caption & " / " & _
      f.Ctl("txtHeader").Text
    T "ViewerShowsRowFields", f.Ctl("lblFields").Caption = "Data entry fields (Recipients row 2)" And _
      f.Ctl("txtFields").Text = "To:" & vbCrLf & "    a@x.com" & vbCrLf & vbCrLf & "First Name:" & vbCrLf & "    Ann", _
      f.Ctl("lblFields").Caption & " / " & f.Ctl("txtFields").Text

    ' The web view is only given a page once the window is on screen.
    T "ViewerWaitsForWindow", web.Navigated.Count = 0, "navigated " & web.Navigated.Count
    f.UserForm_Activate
    page1 = TM_View.ReadTextFile(Page(ol, 1))
    T "ViewerLoadsPage", TM_Util.JoinList(web.Navigated, "|") = Page(ol, 1) And InStr(page1, "Body of a.msg") > 0 And _
      InStr(page1, "<img src=""" & Prefix(ol, 1) & "-1.png"">") > 0 And ReadNames(ol) = "a.msg,", _
      TM_Util.JoinList(web.Navigated, "|") & " / " & page1
    ' Page and picture files start with "view" (what closing the window removes) and a number that
    ' differs from one window to the next, so the web view never shows an older window's copy.
    T "ViewerPageNames", Left$(Prefix(ol, 1), 4) = "view" And Right$(Prefix(ol, 1), 2) = "-1" And Len(Prefix(ol, 1)) > 6 And _
      IsNumeric(Mid$(Prefix(ol, 1), 5, Len(Prefix(ol, 1)) - 6)), Prefix(ol, 1)
    T "ViewerFocusOnNext", f.Ctl("btnNext").FocusCount = 1 And f.Ctl("btnNext").Parent.FocusCount = 1, "focus set " & f.Ctl("btnNext").FocusCount
    f.Started
    T "ViewerStartsOnce", web.Navigated.Count = 1, "navigated " & web.Navigated.Count

    f.btnNext_Click
    ' Moving on also moves the list's choice, which raises its Change: the email is still read once.
    T "ViewerReadsEachEmailOnce", ReadNames(ol) = "a.msg,b.msg," And Prefix(ol, 2) <> Prefix(ol, 1), _
      TM_Util.JoinList(ol.Calls, ",")
    T "ViewerNext", f.Ctl("lblPosition").Caption = "2 of 3" And f.Ctl("cboJump").ListIndex = 1 And _
      web.Navigated.Item(2) = Page(ol, 2) And InStr(f.Ctl("txtHeader").Text, "Subject of b.msg") > 0 And _
      f.Ctl("txtFields").Text = "To:" & vbCrLf & "    b@x.com", f.Ctl("lblPosition").Caption & " / " & f.Ctl("txtFields").Text
    f.btnNext_Click
    T "ViewerEmailWithoutSavedFields", f.Ctl("lblPosition").Caption = "3 of 3" And _
      f.Ctl("lblFields").Caption = "Data entry fields" And Left$(f.Ctl("txtFields").Text, 31) = "No data entry fields were saved", _
      f.Ctl("lblFields").Caption & " / " & f.Ctl("txtFields").Text
    calls = ol.Calls.Count
    f.btnNext_Click
    T "ViewerStopsAtLast", f.Ctl("lblPosition").Caption = "3 of 3" And ol.Calls.Count = calls, f.Ctl("lblPosition").Caption

    f.btnOpen_Click
    T "ViewerOpensShownEmail", TM_Win.LastOpened = TM_Util.PathJoin(folder, "c.oft"), TM_Win.LastOpened

    key.Value = 37
    f.btnNext_KeyDown key, 0
    T "ViewerLeftArrow", f.Ctl("lblPosition").Caption = "2 of 3" And key.Value = 0, f.Ctl("lblPosition").Caption & " key " & key.Value
    key.Value = 39
    f.btnPrev_KeyDown key, 0
    T "ViewerRightArrow", f.Ctl("lblPosition").Caption = "3 of 3" And key.Value = 0, f.Ctl("lblPosition").Caption & " key " & key.Value
    key.Value = 9
    f.btnPrev_KeyDown key, 0
    T "ViewerOtherKeysLeftAlone", f.Ctl("lblPosition").Caption = "3 of 3" And key.Value = 9, f.Ctl("lblPosition").Caption & " key " & key.Value

    calls = ol.Calls.Count
    f.Ctl("cboJump").ListIndex = 0                    ' as choosing the first line of the list does
    T "ViewerJump", f.Ctl("lblPosition").Caption = "1 of 3" And InStr(f.Ctl("txtHeader").Text, "Subject of a.msg") > 0 And _
      ol.Calls.Count = calls + 1, f.Ctl("lblPosition").Caption & ", read " & (ol.Calls.Count - calls)
    f.btnPrev_Click
    T "ViewerStopsAtFirst", f.Ctl("lblPosition").Caption = "1 of 3", f.Ctl("lblPosition").Caption

    ' Other batch with no folder picked (there is no Excel here to ask) changes nothing.
    f.btnNext_Click
    calls = ol.Calls.Count
    f.btnOther_Click
    T "ViewerOtherBatchNothingPicked", f.Ctl("lblPosition").Caption = "2 of 3" And ol.Calls.Count = calls And _
      InStr(f.Ctl("txtHeader").Text, "Subject of b.msg") > 0, f.Ctl("lblPosition").Caption & " / " & f.Ctl("txtHeader").Text

    ' Another batch in the same window starts again at its first email, on a page with a new name.
    navs = web.Navigated.Count
    f.ShowBatch folder, ol
    T "ViewerShowsAnotherBatch", f.Ctl("lblPosition").Caption = "1 of 3" And ListText(f.Ctl("cboJump")) = "Row 2 - a|Row 3 - b|c", _
      f.Ctl("lblPosition").Caption & " / " & ListText(f.Ctl("cboJump"))
    T "ViewerAnotherBatchLoadsANewPage", web.Navigated.Count = navs + 1 And web.Navigated.Item(web.Navigated.Count) = _
      Page(ol, ol.Calls.Count) And Page(ol, ol.Calls.Count) <> Page(ol, 1) And ol.Calls.Count = calls + 1, _
      "navigated " & (web.Navigated.Count - navs) & " to " & web.Navigated.Item(web.Navigated.Count)

    f.UserForm_QueryClose 0, 0
    T "ViewerRemovesItsPagesOnClosing", Len(Dir$(TM_Util.PathJoin(TM_View.PagesFolder(), "view*"))) = 0, _
      "left: " & Dir$(TM_Util.PathJoin(TM_View.PagesFolder(), "view*"))

    ' How TM_Start opens it: shown without blocking, then told it is on screen. One page load.
    Set f = New TMViewForm
    Set ol = New TMFakeViewOutlook
    TM_View.OpenViewer f, folder, ol
    T "OpenViewerShowsWithoutBlocking", f.Host.ShownAs = 0 And f.Ctl("lblPosition").Caption = "1 of 3" And _
      TM_Util.JoinList(f.Ctl("webBody").Navigated, "|") = Page(ol, 1) And BodyState(f) = "web / Show plain text", _
      "shown as " & f.Host.ShownAs & ", navigated " & f.Ctl("webBody").Navigated.Count & ", " & BodyState(f)
    f.UserForm_QueryClose 0, 0
End Sub

Private Sub TestUnreadable()
    Dim f As TMViewForm, ol As TMFakeViewOutlook
    Set f = Viewer(MakeBatch(), ol)
    f.UserForm_Activate
    ol.FailOn.Add "b.msg", True
    f.btnNext_Click
    T "ViewerSaysEmailCantOpen", f.Ctl("lblPosition").Caption = "2 of 3" And f.Ctl("txtHeader").Text = "Couldn't open b.msg: locked" _
      And InStr(TM_View.ReadTextFile(f.Ctl("webBody").Navigated.Item(2)), "This email couldn&#x27;t be opened.") > 0 And _
      f.Ctl("txtFields").Text = "To:" & vbCrLf & "    b@x.com", f.Ctl("txtHeader").Text
    f.btnNext_Click
    T "ViewerGoesOnAfterUnreadable", f.Ctl("lblPosition").Caption = "3 of 3" And _
      InStr(f.Ctl("txtHeader").Text, "Subject of c.oft") > 0, f.Ctl("lblPosition").Caption & " / " & f.Ctl("txtHeader").Text
    f.UserForm_QueryClose 0, 0
End Sub

Private Sub TestEmpty()
    Dim f As TMViewForm, ol As TMFakeViewOutlook
    TM_Util.MakeFolder EmptyFolder()
    Set f = Viewer(EmptyFolder(), ol)
    f.UserForm_Activate
    T "ViewerEmptyFolder", f.Ctl("lblPosition").Caption = "0 of 0" And Not f.Ctl("btnNext").Enabled And _
      Not f.Ctl("btnPrev").Enabled And Not f.Ctl("btnOpen").Enabled And f.Ctl("btnOther").Enabled And _
      f.Ctl("txtHeader").Text = "There are no .oft or .msg files in " & EmptyFolder() And f.Ctl("txtFields").Text = "", _
      f.Ctl("lblPosition").Caption & " / " & f.Ctl("txtHeader").Text
    TM_Win.LastOpened = ""
    f.btnNext_Click
    f.btnPrev_Click
    f.btnOpen_Click
    T "ViewerEmptyFolderButtonsDoNothing", f.Ctl("lblPosition").Caption = "0 of 0" And ol.Calls.Count = 0 And _
      Len(TM_Win.LastOpened) = 0, f.Ctl("lblPosition").Caption & " opened " & TM_Win.LastOpened
    f.UserForm_QueryClose 0, 0
End Sub

Private Sub TestNoWebView()
    Dim f As TMViewForm, ol As TMFakeViewOutlook, web As TMFakeControl, folder As String
    folder = MakeBatch()

    ' A PC that refuses the web view: the plain text shows in its place, and the switch says so.
    RefuseControl = "Shell.Explorer.2"
    Set f = Viewer(folder, ol)
    f.UserForm_Activate
    T "ViewerWithoutWebView", f.Ctl("txtBody").Text = "Plain body of a.msg" And OwnCount(f.Host) = 11 And _
      BodyState(f) = "text / Plain text only" And Not f.Ctl("btnMode").Enabled, BodyState(f) & ": " & f.Ctl("txtBody").Text
    f.btnMode_Click
    T "ViewerWithoutWebViewSwitchDoesNothing", BodyState(f) = "text / Plain text only" And _
      Len(TM_View.Choice("Body")) = 0, BodyState(f) & ", remembered """ & TM_View.Choice("Body") & """"
    f.btnNext_Click
    T "ViewerWithoutWebViewNext", f.Ctl("txtBody").Text = "Plain body of b.msg" And f.Ctl("lblPosition").Caption = "2 of 3", _
      f.Ctl("txtBody").Text
    f.UserForm_QueryClose 0, 0
    RefuseControl = ""

    ' A web view that is there but won't take a page: the text shows for that email, and each
    ' later email tries the web view again.
    Set f = Viewer(folder, ol)
    Set web = f.Ctl("webBody")
    web.NavigateError = "blocked"
    f.UserForm_Activate
    T "ViewerWebViewThatFails", f.Ctl("txtBody").Text = "Plain body of a.msg" And BodyState(f) = "text / Show web view", BodyState(f)
    f.btnNext_Click
    T "ViewerWebViewThatFailsNext", f.Ctl("txtBody").Text = "Plain body of b.msg" And web.Navigated.Count = 0 And _
      BodyState(f) = "text / Show web view", BodyState(f) & ": " & f.Ctl("txtBody").Text
    web.NavigateError = ""
    f.btnNext_Click
    T "ViewerWebViewComesBack", TM_Util.JoinList(web.Navigated, "|") = Page(ol, 3) And BodyState(f) = "web / Show plain text", _
      BodyState(f) & ", navigated " & web.Navigated.Count
    f.UserForm_QueryClose 0, 0

    ' The switch gives the web view another try on the same email.
    Set f = Viewer(folder, ol)
    Set web = f.Ctl("webBody")
    web.NavigateError = "blocked"
    f.UserForm_Activate
    f.btnMode_Click
    T "ViewerRetryThatFails", BodyState(f) = "text / Show web view" And web.Navigated.Count = 0 And _
      TM_View.Choice("Body") = "web", BodyState(f) & ", remembered " & TM_View.Choice("Body")
    web.NavigateError = ""
    f.btnMode_Click
    T "ViewerRetryThatWorks", BodyState(f) = "web / Show plain text" And TM_Util.JoinList(web.Navigated, "|") = Page(ol, 1) And _
      TM_View.Choice("Body") = "web", BodyState(f) & ", navigated " & web.Navigated.Count
    f.UserForm_QueryClose 0, 0

    ' A web view that isn't ready when the window first shows gets its page when TM_Start says
    ' the window is on screen.
    Set f = Viewer(folder, ol)
    Set web = f.Ctl("webBody")
    web.NavigateError = "not ready"
    f.UserForm_Activate
    web.NavigateError = ""
    f.Started
    T "ViewerStartedTriesAgain", BodyState(f) = "web / Show plain text" And TM_Util.JoinList(web.Navigated, "|") = Page(ol, 1), _
      BodyState(f) & ", navigated " & web.Navigated.Count
    f.Started
    T "ViewerStartedAgainLoadsNothing", web.Navigated.Count = 1, "navigated " & web.Navigated.Count
    f.UserForm_QueryClose 0, 0
End Sub

' ---------------------------------------------------------------- web view or plain text

Private Sub TestSwitch()
    Dim f As TMViewForm, ol As TMFakeViewOutlook, web As TMFakeControl, folder As String
    Dim f2 As TMViewForm, ol2 As TMFakeViewOutlook, web2 As TMFakeControl
    folder = MakeBatch()
    Set f = Viewer(folder, ol)
    Set web = f.Ctl("webBody")
    f.UserForm_Activate
    f.btnMode_Click
    T "ViewerSwitchToText", BodyState(f) = "text / Show web view" And f.Ctl("txtBody").Text = "Plain body of a.msg" And _
      TM_View.Choice("Body") = "text", BodyState(f) & ", remembered " & TM_View.Choice("Body")
    f.btnNext_Click
    T "ViewerTextChosenLoadsNoPage", web.Navigated.Count = 1 And f.Ctl("txtBody").Text = "Plain body of b.msg" And _
      BodyState(f) = "text / Show web view", BodyState(f) & ", navigated " & web.Navigated.Count

    ' The next window on this PC starts the same way.
    Set f2 = Viewer(folder, ol2)
    Set web2 = f2.Ctl("webBody")
    f2.UserForm_Activate
    T "ViewerRemembersPlainText", BodyState(f2) = "text / Show web view" And web2.Navigated.Count = 0 And _
      f2.Ctl("txtBody").Text = "Plain body of a.msg", BodyState(f2) & ", navigated " & web2.Navigated.Count
    f2.btnMode_Click
    T "ViewerSwitchBackToWebView", BodyState(f2) = "web / Show plain text" And TM_View.Choice("Body") = "web" And _
      TM_Util.JoinList(web2.Navigated, "|") = Page(ol2, 1), BodyState(f2) & ", navigated " & web2.Navigated.Count
    f2.btnMode_Click
    f2.btnMode_Click
    T "ViewerSwitchKeepsTheLoadedPage", BodyState(f2) = "web / Show plain text" And web2.Navigated.Count = 1, _
      BodyState(f2) & ", navigated " & web2.Navigated.Count

    ' Back in the first window the email shown is the second one: the switch loads that page.
    f.btnMode_Click
    T "ViewerSwitchLoadsTheShownEmail", BodyState(f) = "web / Show plain text" And web.Navigated.Count = 2 And _
      web.Navigated.Item(2) = Page(ol, 2), BodyState(f) & ", navigated " & web.Navigated.Count
    f.UserForm_QueryClose 0, 0
End Sub

' ---------------------------------------------------------------- the TemplateMerge window

Private Sub TestMergeWindow()
    Dim f As New TMForm, faults As String, view As TMFakeControl
    faults = LayoutFaults(f.Host)
    T "MergeWindowLayout", Len(faults) = 0, faults
    Set view = f.Ctl("btnView")
    T "MergeWindowHasViewEmails", view.Caption = "View emails" And view.Enabled And view.Parent.Top = f.Ctl("btnBuild").Parent.Top And _
      view.Parent.Left > f.Ctl("btnBuild").Parent.Left, view.Caption & " enabled " & view.Enabled
    ' Nothing built yet, nothing remembered and no folder picked (there is no Excel here to ask).
    TM_View.NextFolder = ""
    f.btnView_Click
    T "MergeWindowViewWithoutBatch", Not f.Host.Hidden And Len(TM_View.NextFolder) = 0 And _
      Left$(f.Ctl("lblStatus").Caption, 16) = "No batch chosen.", f.Ctl("lblStatus").Caption
End Sub

' ---------------------------------------------------------------- the look (TM_Look)

' A flat button: the real one lies in a frame at the layout's place and size, and reaches past the
' frame on every side, so its raised edge doesn't show.
Private Function FlatFault(ByVal b As TMFakeControl, ByVal x As Single, ByVal y As Single, ByVal w As Single) As String
    Dim fr As TMFakeControl
    If b.Parent.Controls.Window Is Nothing Then
        FlatFault = b.Name & " isn't in a frame; "
        Exit Function
    End If
    Set fr = b.Parent
    If fr.Left <> x Or fr.Top <> y Or fr.Width <> w Or fr.Height <> 24 Then FlatFault = b.Name & " has moved; "
    If fr.BorderStyle <> 1 Or fr.SpecialEffect <> 0 Or Len(fr.Caption) > 0 Then FlatFault = FlatFault & fr.Name & " isn't a plain line; "
    If b.Left >= 0 Or b.Top >= 0 Or b.Left + b.Width <= fr.InsideWidth() Or b.Top + b.Height <= fr.InsideHeight() Then
        FlatFault = FlatFault & b.Name & " shows its edge; "
    End If
End Function

Private Function Colors(ByVal b As TMFakeControl) As String
    Colors = Hex$(b.BackColor) & " " & Hex$(b.ForeColor) & " " & Hex$(b.Parent.BorderColor)
End Function

Private Sub TestLook()
    Dim f As New TMForm, v As New TMViewForm, faults As String, band As TMFakeControl, box As TMFakeControl, quiet As String
    Const NAVY As String = "4F3116"          ' #16314F, which VBA writes blue first
    faults = FlatFault(f.Ctl("btnBrowse"), 430, 25, 86) & FlatFault(f.Ctl("btnCheck"), 12, 60, 62) & _
             FlatFault(f.Ctl("btnBuild"), 78, 60, 62) & FlatFault(f.Ctl("btnView"), 144, 60, 78) & _
             FlatFault(f.Ctl("btnOpenFolder"), 226, 60, 106) & FlatFault(f.Ctl("btnNewWorkbook"), 336, 60, 96) & _
             FlatFault(f.Ctl("btnStop"), 436, 60, 80) & FlatFault(f.Ctl("btnSelfTest"), 12, 352, 80) & _
             FlatFault(f.Ctl("btnClose"), 436, 352, 80) & FlatFault(v.Ctl("btnPrev"), 8, 8, 70) & FlatFault(v.Ctl("btnNext"), 82, 8, 70)
    faults = faults & FlatFault(v.Ctl("btnMode"), v.Ctl("txtHeader").Width - 80, 8, 88) & FlatFault(v.Ctl("btnOpen"), v.Ctl("txtFields").Left, 8, 100) & _
             FlatFault(v.Ctl("btnOther"), v.Ctl("txtFields").Left + 104, 8, 90)
    T "LookButtonsFlatInPlace", Len(faults) = 0, faults

    Set band = f.Ctl("lblBand")
    T "LookBandBehindTopRow", f.Host.BackColor = 16777215 And Hex$(band.BackColor) = NAVY And band.ZOrdered = 1 And band.Left = 0 And _
      band.Top = 0 And band.Width >= f.Host.InsideWidth() And band.Height = 54, Hex$(band.BackColor) & ", " & band.Width & " x " & band.Height
    T "LookViewerBand", v.Host.BackColor = 16777215 And v.Ctl("lblBand").Height = 36 And v.Ctl("lblBand").ZOrdered = 1, "height " & v.Ctl("lblBand").Height

    Set box = f.Ctl("txtReport")
    T "LookBoxesFlat", box.SpecialEffect = 0 And box.BorderStyle = 1 And Hex$(box.BorderColor) = "B09B8A" And box.Font.Name = "Consolas" And _
      box.Font.Size = 9 And v.Ctl("cboJump").SpecialEffect = 0 And v.Ctl("cboJump").BorderStyle = 1, box.Font.Name & " " & box.Font.Size
    T "LookFonts", f.Ctl("txtWorkbook").Font.Name = "Segoe UI" And f.Ctl("txtWorkbook").Font.Size = 9 And f.Ctl("btnCheck").Font.Name = "Segoe UI" And _
      v.Ctl("txtFields").Font.Size = 10 And v.Ctl("cboJump").Font.Size = 9 And v.Ctl("lblFields").Font.Name = "Georgia" And v.Ctl("lblFields").Font.Bold, _
      f.Ctl("txtWorkbook").Font.Name & ", " & v.Ctl("txtFields").Font.Size & ", " & v.Ctl("lblFields").Font.Name
    ' A label's own background has to match what is behind it.
    T "LookLabels", Hex$(f.Ctl("lblWorkbook").BackColor) = NAVY And f.Ctl("lblWorkbook").ForeColor = 16777215 And _
      Hex$(v.Ctl("lblPosition").BackColor) = NAVY And v.Ctl("lblPosition").ForeColor = 16777215 And f.Ctl("lblStatus").BackColor = 16777215 And _
      v.Ctl("lblFields").BackColor = 16777215 And Hex$(v.Ctl("lblFields").ForeColor) = NAVY, Hex$(f.Ctl("lblWorkbook").BackColor)

    quiet = "FFFFFF " & NAVY & " " & NAVY
    T "LookMainButtons", Colors(f.Ctl("btnBuild")) = NAVY & " FFFFFF " & NAVY And Colors(f.Ctl("btnCheck")) = quiet And _
      Colors(v.Ctl("btnNext")) = "FFFFFF " & NAVY & " FFFFFF" And Left$(Colors(v.Ctl("btnPrev")), 13) = NAVY & " FFFFFF", _
      Colors(f.Ctl("btnBuild")) & " / " & Colors(v.Ctl("btnPrev"))
    ' Stop and Open output folder start greyed; a run greys the others and lights Stop.
    T "LookGreyedAtStart", Not f.Ctl("btnStop").Enabled And Colors(f.Ctl("btnStop")) <> quiet And _
      Colors(f.Ctl("btnOpenFolder")) = Colors(f.Ctl("btnStop")), Colors(f.Ctl("btnStop"))
    TM_Look.SetEnabled f.Ctl("btnBuild"), False
    TM_Look.SetEnabled f.Ctl("btnStop"), True
    T "LookFollowsEnabled", Not f.Ctl("btnBuild").Enabled And Colors(f.Ctl("btnBuild")) = Colors(f.Ctl("btnOpenFolder")) And _
      f.Ctl("btnStop").Enabled And Colors(f.Ctl("btnStop")) = quiet, Colors(f.Ctl("btnBuild")) & " / " & Colors(f.Ctl("btnStop"))
    ' A greyed button's frame is off too, or Tab would stop on it with nothing to show.
    T "LookTabSkipsGreyed", Not f.Ctl("btnBuild").Parent.Enabled And f.Ctl("btnStop").Parent.Enabled And _
      Not f.Ctl("btnOpenFolder").Parent.Enabled, "frame enabled " & f.Ctl("btnBuild").Parent.Enabled
    TM_Look.SetEnabled f.Ctl("btnBuild"), True
    T "LookComesBack", f.Ctl("btnBuild").Enabled And f.Ctl("btnBuild").Parent.Enabled And _
      Colors(f.Ctl("btnBuild")) = NAVY & " FFFFFF " & NAVY, Colors(f.Ctl("btnBuild"))
End Sub

' A PC that won't make a frame still gets every button, colored, in its place on the window.
Private Sub TestLookWithoutFrames()
    Dim f As TMForm, b As TMFakeControl
    RefuseControl = "Forms.Frame.1"
    Set f = New TMForm
    Set b = f.Ctl("btnBuild")
    T "LookWithoutFrames", b.Left = 78 And b.Top = 60 And b.Width = 62 And b.Height = 24 And b.Enabled And b.Caption = "Build" And _
      Hex$(b.BackColor) = "4F3116" And f.Host.BackColor = 16777215, b.Left & "," & b.Top & " " & Hex$(b.BackColor)
    T "LookWithoutFramesLayout", Len(LayoutFaults(f.Host)) = 0, LayoutFaults(f.Host)
End Sub
