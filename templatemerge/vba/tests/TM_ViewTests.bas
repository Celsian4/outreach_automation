Attribute VB_Name = "TM_ViewTests"
' Tests of the email viewer's workings (TM_View, TMClassicOutlook.ReadEmail and what a build
' saves for it). Run with the rest of the self-test by TM_Tests.RunGolden. They use made-up
' files in a scratch folder under the temporary folder and remove them again.
Option Explicit

Private mPassed As Long
Private mFailed As Long
Private mFailures As String

Private Sub T(ByVal name As String, ByVal ok As Boolean, ByVal detail As String)
    TM_Tests.Check name, ok, detail, mPassed, mFailed, mFailures
End Sub

Public Sub RunViewTests(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    mPassed = 0
    mFailed = 0
    mFailures = ""
    Guarded "BuildRecordsRows"
    Guarded "FieldsFile"
    Guarded "Batches"
    Guarded "PanelText"
    Guarded "Pages"
    Guarded "ReadEmail"
    Guarded "Choosing"
    Guarded "PageFiles"
    passed = passed + mPassed
    failed = failed + mFailed
    failures = failures & mFailures
End Sub

' One group of tests; an error in it is one failure, and the others still run.
Private Sub Guarded(ByVal group As String)
    On Error GoTo Failed
    Select Case group
    Case "BuildRecordsRows": TestBuildRecordsRows
    Case "FieldsFile": TestFieldsFile
    Case "Batches": TestBatches
    Case "PanelText": TestPanelText
    Case "Pages": TestPages
    Case "ReadEmail": TestReadEmail
    Case "Choosing": TestChoosing
    Case "PageFiles": TestPageFiles
    End Select
    Exit Sub
Failed:
    T "View" & group, False, "stopped with error " & Err.Number & ": " & Err.Description
    TM_Util.FakeFsOff
End Sub

Private Function Tabbed(ParamArray parts() As Variant) As String
    Dim i As Long
    For i = LBound(parts) To UBound(parts)
        If i > LBound(parts) Then Tabbed = Tabbed & vbTab
        Tabbed = Tabbed & CStr(parts(i))
    Next i
    Tabbed = Tabbed & vbLf
End Function

' ---------------------------------------------------------------- what a build saves

' Three rows (2, 3, 4); row 3's email can't be saved. Notes is blank on row 2 and has a tab, a
' backslash and two lines on row 4.
Private Function BuiltReport(ByRef written As TMMap) As TMReport
    Dim files As New Collection, batch As TMBatch, ol As TMFakeOutlook, row As TMRow, report As TMReport
    files.Add "/wb/t.oft"
    Set batch = TM_Tests.UnitBatch(3)
    batch.HeaderLabels.Add "to", "To"
    batch.HeaderLabels.Add "firstname", "First Name"
    batch.Headers.Add "notes"
    For Each row In batch.Rows
        row.Values.Add "notes", ""
    Next row
    Set row = batch.Rows.Item(3)
    row.Values.Add "notes", "line 1" & vbLf & "a\b" & vbTab & "end"
    Set ol = TM_Tests.UnitOutlook()
    ol.FailOn.Add "p2@x.com", True
    TM_Util.FakeFsOn files
    Set report = TM_Engine.BuildFromBatch(batch, ol, DateSerial(2026, 11, 30) + TimeSerial(9, 51, 0), Nothing)
    TM_View.SaveFields report
    Set written = TM_Util.FakeWritten()
    TM_Util.FakeFsOff
    Set BuiltReport = report
End Function

Private Sub TestBuildRecordsRows()
    Dim report As TMReport, written As TMMap
    Set report = BuiltReport(written)
    T "BuiltRowsMatchBuilt", report.Built.Count = 2 And TM_Util.JoinList(report.BuiltRows, ",") = "2,4", _
      "built " & report.Built.Count & ", rows " & TM_Util.JoinList(report.BuiltRows, ",")
    T "ReportKeepsBatch", Not report.Batch Is Nothing, "report.Batch is Nothing"
End Sub

Private Sub TestFieldsFile()
    Dim report As TMReport, written As TMMap, want As String, path As String, got As String, empty1 As New TMReport
    Dim noFiles As New Collection, before As Long, problem As TMProblem
    Set report = BuiltReport(written)
    want = "TemplateMerge viewer data 1" & vbLf & _
           Tabbed("Email", "p1@x.com.oft", "2") & Tabbed("Field", "To", "p1@x.com") & Tabbed("Field", "First Name", "P1") & _
           Tabbed("Email", "p3@x.com.oft", "4") & Tabbed("Field", "To", "p3@x.com") & Tabbed("Field", "First Name", "P3") & _
           Tabbed("Field", "notes", "line 1\na\\b\tend")
    got = TM_View.FieldsFile(report)
    T "FieldsFileListsFilledCells", got = want, got
    path = "/wb/Output/2026-11-30 0951/viewer-data.txt"
    If written.Exists(path) Then got = written.Item(path) Else got = "(not written)"
    T "SaveFieldsWritesBesideEmails", got = want, got

    ' A check, or a build that stopped before its folder was made, saves nothing and doesn't fail.
    TM_Util.FakeFsOn noFiles
    TM_View.SaveFields empty1
    T "SaveFieldsNeedsABuild", TM_Util.FakeWritten().Count() = 0 And empty1.Problems.Count = 0, _
      "written " & TM_Util.FakeWritten().Count()
    TM_Util.FakeFsOff

    ' The data file can't be written (here: a folder has its name): a warning, and the build stands.
    report.Folder = TM_Util.PathJoin(TM_Tests.TempFolder(), "TemplateMerge self-test no data")
    TM_Util.MakeFolder report.Folder
    TM_Util.MakeFolder TM_Util.PathJoin(report.Folder, "viewer-data.txt")
    before = report.Problems.Count
    TM_View.SaveFields report
    On Error Resume Next
    RmDir TM_Util.PathJoin(report.Folder, "viewer-data.txt")
    RmDir report.Folder
    On Error GoTo 0
    If report.Problems.Count = before + 1 Then
        Set problem = report.Problems.Item(report.Problems.Count)
        got = problem.Level & ": " & problem.Message
    Else
        got = (report.Problems.Count - before) & " problems added"
    End If
    T "SaveFieldsFailureIsAWarning", Left$(got, 68) = "warning: The viewer can't show the data entry fields for this build:", got
End Sub

' ---------------------------------------------------------------- reading a batch back

Private Function Scratch() As String
    Scratch = TM_Util.PathJoin(TM_Tests.TempFolder(), "TemplateMerge self-test viewer")
End Function

Private Sub RemoveFile(ByVal path As String)
    On Error Resume Next
    Kill path
End Sub

Private Sub RemoveScratch()
    Dim nm As Variant
    For Each nm In Array("b.msg", "a.oft", "extra.MSG", "~$a.oft", "report.txt", "viewer-data.txt")
        RemoveFile TM_Util.PathJoin(Scratch(), CStr(nm))
    Next nm
    On Error Resume Next
    RmDir Scratch()
End Sub

Private Function Titles(ByVal entries As Collection) As String
    Dim e As Variant, one As TMMap
    For Each e In entries
        Set one = e
        Titles = Titles & TM_View.EntryTitle(one) & "|"
    Next e
End Function

Private Sub TestBatches()
    Dim folder As String, data As String, entries As Collection, e As TMMap, odd As String, nm As Variant
    folder = Scratch()
    RemoveScratch
    TM_Util.MakeFolder folder
    For Each nm In Array("b.msg", "a.oft", "extra.MSG", "~$a.oft", "report.txt")
        TM_Util.WriteUtf8File TM_Util.PathJoin(folder, CStr(nm)), "x"
    Next nm
    ' An accented letter, a letter beyond the basic plane (two UTF-16 units) and a euro sign.
    odd = "Jos" & ChrW(233) & " " & ChrW(55357) & ChrW(56832) & " " & ChrW(8364)
    data = "TemplateMerge viewer data 1" & vbLf & _
           Tabbed("Email", "b.msg", "2") & Tabbed("Field", "To", "b@x.com") & Tabbed("Field", "Notes", "one\ntwo\\n\tend") & _
           Tabbed("Email", "damaged line") & Tabbed("Field", "To", "nobody@x.com") & _
           Tabbed("Email", "A.OFT", "3") & Tabbed("Field", "First Name", odd) & Tabbed("Field", "Odd", "a\qb\") & _
           Tabbed("Email", "gone.msg", "4") & Tabbed("Field", "To", "gone@x.com") & _
           Tabbed("Email", "b.msg", "9") & Tabbed("Field", "To", "twice@x.com") & _
           "a line this version doesn't know" & vbLf
    TM_Util.WriteUtf8File TM_Util.PathJoin(folder, "viewer-data.txt"), data

    Set entries = TM_View.LoadBatch(folder)
    T "LoadBatchOrder", Titles(entries) = "Row 2 - b|Row 3 - a|extra|", Titles(entries)
    If entries.Count = 3 Then
        Set e = entries.Item(1)
        T "LoadBatchFields", TM_Util.JoinList(e.Item("Labels"), "|") = "To|Notes" And _
          TM_Util.JoinList(e.Item("Values"), "|") = "b@x.com|one" & vbLf & "two\n" & vbTab & "end", _
          TM_Util.JoinList(e.Item("Labels"), "|") & " / " & TM_Util.JoinList(e.Item("Values"), "|")
        T "LoadBatchFieldsTitle", TM_View.FieldsTitle(e) = "Data entry fields (Recipients row 2)", TM_View.FieldsTitle(e)
        Set e = entries.Item(2)
        T "LoadBatchUsesNameOnDisk", e.Item("Path") = TM_Util.PathJoin(folder, "a.oft"), e.Item("Path")
        ' A field under a damaged Email line belongs to no email. An escape this version doesn't
        ' know gives its letter, and a backslash at the very end stays.
        T "LoadBatchReadsUtf8", TM_Util.JoinList(e.Item("Labels"), "|") = "First Name|Odd" And _
          TM_Util.JoinList(e.Item("Values"), "|") = odd & "|aqb\", TM_Util.JoinList(e.Item("Values"), "|")
        Set e = entries.Item(3)
        T "LoadBatchFileWithoutData", e.Item("Row") = "" And e.Item("Labels").Count = 0 And _
          e.Item("Path") = TM_Util.PathJoin(folder, "extra.MSG") And TM_View.FieldsTitle(e) = "Data entry fields", _
          e.Item("Path") & " row """ & e.Item("Row") & """"
    End If

    ' A file that starts with a byte-order mark (Notepad adds one when it saves) reads the same.
    TM_Util.WriteUtf8File TM_Util.PathJoin(folder, "viewer-data.txt"), ChrW(65279) & "TemplateMerge viewer data 1" & vbLf & _
                          Tabbed("Email", "b.msg", "2")
    T "LoadBatchByteOrderMark", Titles(TM_View.LoadBatch(folder)) = "Row 2 - b|a|extra|", Titles(TM_View.LoadBatch(folder))

    ' Data in a layout this version doesn't know, or an empty file: the emails still show.
    TM_Util.WriteUtf8File TM_Util.PathJoin(folder, "viewer-data.txt"), "TemplateMerge viewer data 2" & vbLf & _
                          Tabbed("Email", "b.msg", "2")
    T "LoadBatchUnknownData", Titles(TM_View.LoadBatch(folder)) = "a|b|extra|", Titles(TM_View.LoadBatch(folder))
    TM_Util.WriteUtf8File TM_Util.PathJoin(folder, "viewer-data.txt"), ""
    T "LoadBatchEmptyData", Titles(TM_View.LoadBatch(folder)) = "a|b|extra|", Titles(TM_View.LoadBatch(folder))
    RemoveFile TM_Util.PathJoin(folder, "viewer-data.txt")
    T "LoadBatchWithoutData", Titles(TM_View.LoadBatch(folder)) = "a|b|extra|", Titles(TM_View.LoadBatch(folder))

    RemoveScratch
    T "LoadBatchMissingFolder", TM_View.LoadBatch(folder).Count = 0, "entries " & TM_View.LoadBatch(folder).Count
End Sub

' ---------------------------------------------------------------- what the window shows

Private Function Entry(ByVal rowText As String, ParamArray pairs() As Variant) As TMMap
    Dim e As New TMMap, labels As New Collection, values As New Collection, i As Long
    For i = LBound(pairs) To UBound(pairs) Step 2
        labels.Add CStr(pairs(i))
        values.Add CStr(pairs(i + 1))
    Next i
    e.Add "Path", "/out/Smith, Jane.msg"
    e.Add "Row", rowText
    e.Add "Labels", labels
    e.Add "Values", values
    Set Entry = e
End Function

Private Function SampleEmail() As TMEmail
    Dim email As New TMEmail
    email.Info.Subject = "Brief in Doe v. Sample"
    email.Info.IsHtml = True
    email.Info.ToList.Add "a@x.com"
    email.Info.ToList.Add "b@x.com"
    email.Info.BccList.Add "me@us.com"
    email.Info.AttachmentNames.Add "Brief.pdf"
    email.Info.AttachmentNames.Add "Letter.docx"
    Set SampleEmail = email
End Function

Private Sub TestPanelText()
    Dim got As String, email As TMEmail
    got = TM_View.FieldsText(Entry("5", "To", "a@x.com", "Notes", "line 1" & vbLf & "line 2"))
    T "FieldsTextIndentsValues", got = "To:" & vbCrLf & "    a@x.com" & vbCrLf & vbCrLf & "Notes:" & vbCrLf & _
      "    line 1" & vbCrLf & "    line 2", got
    got = TM_View.FieldsText(Entry(""))
    T "FieldsTextSaysWhyEmpty", Left$(got, 47) = "No data entry fields were saved for this email.", got
    T "EntryTitle", TM_View.EntryTitle(Entry("5")) = "Row 5 - Smith, Jane" And TM_View.EntryTitle(Entry("")) = "Smith, Jane", _
      TM_View.EntryTitle(Entry("5"))

    Set email = SampleEmail()
    got = TM_View.HeaderText(email)
    T "HeaderTextLists", got = "To: a@x.com; b@x.com" & vbCrLf & "BCC: me@us.com" & vbCrLf & _
      "Subject: Brief in Doe v. Sample" & vbCrLf & "Attachments: Brief.pdf; Letter.docx", got
    Set email = New TMEmail
    email.Info.Subject = "S"
    email.Info.CcList.Add "c@x.com"
    got = TM_View.HeaderText(email)
    T "HeaderTextShowsWhatIsMissing", got = "To: (none)" & vbCrLf & "CC: c@x.com" & vbCrLf & "Subject: S" & vbCrLf & _
      "Attachments: (none)", got
End Sub

Private Sub TestPages()
    Dim email As TMEmail, got As String, start As String, extra As String
    start = ChrW(65279) & "<!-- saved from url=(0014)about:internet -->" & vbCrLf
    extra = "<meta http-equiv=""X-UA-Compatible"" content=""IE=edge""><base target=""_blank"">"

    Set email = SampleEmail()
    email.Info.Html = "<html><HEAD lang=""en""><title>t</title></head><body><img src=""cid:img1""><img src='cid:IMG2@01DB.ABC'>" & _
                      "<img src=cid:three@host width=1><img src=""cid:other""><a href=""https://x.example/"">x</a>" & _
                      "<p>acid: x and cid: y</p></body></html>"
    email.Images.Add "img1", "view3-1.png"
    email.Images.Add "img2@01db.abc", "view3-2.jpg"
    email.Images.Add "three@host", "view3-3.gif"
    got = TM_View.PageHtml(email)
    T "PageShowsPictures", got = start & "<html><HEAD lang=""en"">" & extra & "<title>t</title></head><body>" & _
      "<img src=""view3-1.png""><img src='view3-2.jpg'><img src=view3-3.gif width=1><img src=""cid:other"">" & _
      "<a href=""https://x.example/"">x</a><p>acid: x and cid: y</p></body></html>", got

    Set email = SampleEmail()
    email.Info.Html = "<html><header>h</header><p>no head</p></html>"
    got = TM_View.PageHtml(email)
    T "PageWithoutHead", got = start & extra & "<html><header>h</header><p>no head</p></html>", got

    Set email = SampleEmail()
    email.Info.IsHtml = False
    email.Info.Html = "<p>ignored</p>"
    email.Body = "a < b & c" & vbCrLf & "line 2"
    got = TM_View.PageHtml(email)
    T "PagePlainTextIsEscaped", got = start & "<html><head>" & extra & "</head><body>" & _
      "<pre style=""white-space:pre-wrap;font-family:Consolas"">a &lt; b &amp; c" & vbCrLf & "line 2</pre></body></html>", got
End Sub

' ---------------------------------------------------------------- the Outlook adapter

Private Function SavedPaths(ByVal item As TMFakeComItem) As String
    Dim i As Long, a As TMFakeComAttachment
    For i = 1 To item.Attachments.Count
        Set a = item.Attachments.Item(i)
        SavedPaths = SavedPaths & a.FileName & "=" & a.SavedAs & "|"
    Next i
End Function

Private Function ImagesText(ByVal email As TMEmail) As String
    Dim k As Variant
    For Each k In email.Images.Keys()
        ImagesText = ImagesText & k & "=" & email.Images.GetText(CStr(k)) & "|"
    Next k
End Function

Private Function PictureItem() As TMFakeComItem
    Dim item As TMFakeComItem
    Set item = TM_Tests.ComItem("logo.png|img1||0", "old.pdf|||0", "Sig.JPG|SIG2@01DB||0", "blob|img3||0", "unused.png|img9||0")
    item.HTMLBody = "<p>x</p><img src=""cid:img1""><img src=""cid:sig2@01db""><img src=""CID:img3"">"
    item.Body = "plain text"
    Set PictureItem = item
End Function

Private Sub TestReadEmail()
    Dim item As TMFakeComItem, email As TMEmail, e As String, a As TMFakeComAttachment
    Set item = PictureItem()
    Set email = TM_Tests.ComAdapter(item).ReadEmail("/out/a.msg", "/pages", "view7")
    T "ReadEmailFields", email.Info.Path = "/out/a.msg" And email.Info.Subject = "S" And email.Body = "plain text" And _
      email.Info.IsHtml And email.Info.Html = item.HTMLBody And TM_Util.JoinList(email.Info.ToList, ",") = "jane@us.com" And _
      TM_Util.JoinList(email.Info.CcList, ",") = "team@us.com,b@us.com", _
      email.Info.Subject & " / " & email.Body & " / " & TM_Util.JoinList(email.Info.ToList, ",")
    T "ReadEmailListsRealAttachments", TM_Util.JoinList(email.Info.AttachmentNames, ",") = "old.pdf,unused.png", _
      TM_Util.JoinList(email.Info.AttachmentNames, ",")
    T "ReadEmailSavesBodyPictures", ImagesText(email) = "img1=view7-1.png|sig2@01db=view7-3.jpg|img3=view7-4.img|" And _
      SavedPaths(item) = "logo.png=/pages/view7-1.png|old.pdf=|Sig.JPG=/pages/view7-3.jpg|blob=/pages/view7-4.img|unused.png=|", _
      ImagesText(email) & " / " & SavedPaths(item)
    ' The rule for everything that opens an email: discard it, and never save, send or show it.
    T "ReadEmailOnlyReads", TM_Util.JoinList(item.ClosedModes, ",") = "1" And item.Saved.Count = 0 And item.OtherCalls = 0 And _
      item.Attachments.Count = 5 And item.Attachments.Added.Count = 0 And item.Recipients.Count = 3, _
      "closed " & TM_Util.JoinList(item.ClosedModes, ",") & ", saved " & item.Saved.Count & ", other calls " & item.OtherCalls

    ' A picture that can't be saved is left out; the email still shows.
    Set item = PictureItem()
    Set a = item.Attachments.Item(1)
    a.SaveError = "disk full"
    Set email = TM_Tests.ComAdapter(item).ReadEmail("/out/a.msg", "/pages", "view8")
    T "ReadEmailSkipsUnsavedPicture", ImagesText(email) = "sig2@01db=view8-3.jpg|img3=view8-4.img|", ImagesText(email)

    ' So is one whose file name can't be read (an embedded object); the email still shows.
    Set item = PictureItem()
    Set a = item.Attachments.Item(4)
    a.NameError = "no file name"
    e = ""
    On Error Resume Next
    Set email = Nothing
    Set email = TM_Tests.ComAdapter(item).ReadEmail("/out/a.msg", "/pages", "view8")
    e = Err.Description
    On Error GoTo 0
    If email Is Nothing Then
        T "ReadEmailSkipsUnnamedPicture", False, "error: " & e
    Else
        T "ReadEmailSkipsUnnamedPicture", ImagesText(email) = "img1=view8-1.png|sig2@01db=view8-3.jpg|", ImagesText(email)
    End If

    ' An email that can't be read is still closed (discarded).
    Set item = PictureItem()
    Set item.Attachments = Nothing
    On Error Resume Next
    Set email = Nothing
    Set email = TM_Tests.ComAdapter(item).ReadEmail("/out/a.msg", "/pages", "view9")
    e = Err.Description
    On Error GoTo 0
    T "ReadEmailClosesItemOnFailure", email Is Nothing And Len(e) > 0 And TM_Util.JoinList(item.ClosedModes, ",") = "1" And _
      item.Saved.Count = 0 And item.OtherCalls = 0, "error """ & e & """ closed " & TM_Util.JoinList(item.ClosedModes, ",")
End Sub

' ---------------------------------------------------------------- choosing a batch, and page files

Private Sub TestChoosing()
    Dim xl As New TMFakeExcel, picked As String, noFiles As New Collection
    xl.Dialog.Answer = "C:\Mail\Output\2026-12-28 0930"
    picked = TM_Excel.PickFolder(xl, "Choose a folder of built emails", "C:\Mail\Output")
    T "PickFolderUsesFolderPicker", picked = "C:\Mail\Output\2026-12-28 0930" And xl.Dialog.Kind = 4 And _
      xl.Dialog.Title = "Choose a folder of built emails" And xl.Dialog.OwnerVisibleAtShow And _
      CStr(xl.Dialog.FrontAtShow) = "4242", "picked " & picked & " kind " & xl.Dialog.Kind & " front " & CStr(xl.Dialog.FrontAtShow)
    ' The separator at the end makes the picker open inside the folder, not on the one above it.
    T "PickFolderOpensInsideStartFolder", xl.Dialog.InitialFileName = "C:\Mail\Output\", xl.Dialog.InitialFileName
    Set xl = New TMFakeExcel
    T "PickFolderCancelled", TM_Excel.PickFolder(xl, "t", "") = "" And xl.Dialog.InitialFileName = "", "not empty"

    TM_Util.FakeFsOn noFiles
    TM_Util.MakeFolder "/wb/Output/2026-11-30 0951"
    picked = TM_Main.FolderToView("/wb/Output/2026-11-30 0951")
    TM_Util.FakeFsOff
    T "ViewsTheBatchJustBuilt", picked = "/wb/Output/2026-11-30 0951", picked
End Sub

Private Sub TestPageFiles()
    Dim folder As String, keep As String, left1 As String, nm As Variant, removed As Long
    folder = TM_View.PagesFolder()
    TM_Util.MakeFolder folder
    keep = TM_Util.PathJoin(folder, "someone else's file.txt")
    For Each nm In Array("view1.htm", "view1-1.png", "view12.htm")
        TM_Util.WriteUtf8File TM_Util.PathJoin(folder, CStr(nm)), "x"
    Next nm
    TM_Util.WriteUtf8File keep, "x"
    removed = TM_View.ClearPages()
    For Each nm In Array("view1.htm", "view1-1.png", "view12.htm")
        If TM_Util.FileExists(TM_Util.PathJoin(folder, CStr(nm))) Then left1 = left1 & nm & " "
    Next nm
    T "ClearPagesRemovesOnlyItsOwn", Len(left1) = 0 And removed >= 3 And TM_Util.FileExists(keep), "left: " & left1 & _
      "; removed " & removed & "; other file kept: " & TM_Util.FileExists(keep)
    RemoveFile keep
End Sub
