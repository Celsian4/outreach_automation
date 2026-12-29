Attribute VB_Name = "TM_Tests"
' Self-test: replays vba/tests/cases.txt (written by scripts/export_vba_cases.py from the
' Python engine) against the VBA modules, plus a few tests of VBA-only parts.
Option Explicit

' Which cases.txt belongs to this version; tests/test_vba_cases.py says when to change it.
Private Const CASES_MARK As String = "329771-13184206"

Private mNotWired As Boolean
Private mCasesFolder As String

' ---------------------------------------------------------------- case file codec

Public Function ReadUtf16File(ByVal path As String) As String
    Dim f As Integer, b() As Byte, s As String
    f = FreeFile
    Open path For Binary Access Read As #f
    If LOF(f) <= 2 Then
        Close #f
        Exit Function
    End If
    ReDim b(0 To LOF(f) - 1)
    Get #f, , b
    Close #f
    s = b
    If Len(s) > 0 Then
        If (AscW(Left$(s, 1)) And &HFFFF&) = &HFEFF& Then s = Mid$(s, 2)
    End If
    ReadUtf16File = s
End Function

' The length and a running sum of a cases file, "" when it can't be read.
Public Function MarkOf(ByVal path As String) As String
    Dim b() As Byte, f As Integer, i As Long, total As Long, last As Long
    On Error GoTo Unreadable
    If Not TM_Util.FileExists(path) Then Exit Function
    f = FreeFile
    Open path For Binary Access Read As #f
    last = LOF(f) - 1
    If last < 3 Then
        Close #f
        Exit Function
    End If
    ReDim b(0 To last)
    Get #f, , b
    Close #f
    For i = 2 To last - 1 Step 2         ' after the byte-order mark
        total = (total * 31 + b(i) + 256& * b(i + 1)) Mod 16777213
    Next i
    MarkOf = ((last - 1) \ 2) & "-" & total
    Exit Function
Unreadable:
    On Error Resume Next
    Close #f
    MarkOf = ""
End Function

' True for the cases.txt that came with this version. One from an older version, still in the folder
' the last self-test used, would show failures that aren't there (Carter's work PC, 2026-12-29).
Public Function CasesMatch(ByVal path As String) As Boolean
    CasesMatch = (MarkOf(path) = CASES_MARK)
End Function

' Splits the items of a record into a map key -> kind & text (kind "s", "l" or "r").
Public Function RawItems(ByVal text As String) As TMMap
    Dim out As New TMMap, pos As Long, colon As Long, nl As Long, n As Long
    Dim key As String, kind As String
    pos = 1
    Do While pos <= Len(text)
        colon = InStr(pos, text, ":")
        nl = InStr(colon, text, vbLf)
        key = Mid$(text, pos, colon - pos)
        kind = Mid$(text, colon + 1, 1)
        n = CLng(Mid$(text, colon + 2, nl - colon - 2))
        out.Add key, kind & Mid$(text, nl + 1, n)
        pos = nl + 1 + n + 1
    Loop
    Set RawItems = out
End Function

' Raw (kind & text) -> String, Collection (list) or TMMap (record).
Public Function DecodeRaw(ByVal raw As String) As Variant
    Dim kind As String, items As TMMap, i As Long, out As Collection
    kind = Left$(raw, 1)
    If kind = "s" Then
        DecodeRaw = Mid$(raw, 2)
        Exit Function
    End If
    Set items = RawItems(Mid$(raw, 2))
    If kind = "r" Then
        Dim rec As New TMMap
        For i = 1 To items.Count
            rec.Add items.KeyAt(i), DecodeRaw(items.Item(items.KeyAt(i)))
        Next i
        Set DecodeRaw = rec
    Else
        Set out = New Collection
        For i = 1 To items.Count
            out.Add DecodeRaw(items.Item(items.KeyAt(i)))
        Next i
        Set DecodeRaw = out
    End If
End Function

Public Function EncItem(ByVal key As String, ByVal raw As String) As String
    EncItem = key & ":" & Left$(raw, 1) & CStr(Len(raw) - 1) & vbLf & Mid$(raw, 2) & vbLf
End Function

' A value's raw form (kind & text), matching vba_cases.encode_value.
Public Function EncRaw(ByVal v As Variant) As String
    Dim i As Long, s As String, item As Variant, c As Collection, m As TMMap, o As Object
    If IsObject(v) Then
        Set o = v
        If TypeOf o Is Collection Then
            Set c = o
            i = 0
            For Each item In c
                s = s & EncItem(CStr(i), EncRaw(item))
                i = i + 1
            Next item
            EncRaw = "l" & s
        ElseIf TypeOf o Is TMMap Then
            Set m = o
            For i = 1 To m.Count
                s = s & EncItem(m.KeyAt(i), EncRaw(m.Item(m.KeyAt(i))))
            Next i
            EncRaw = "r" & s
        Else
            EncRaw = EncObject(o)
        End If
    ElseIf VarType(v) = vbBoolean Then
        If v Then EncRaw = "s1" Else EncRaw = "s0"
    Else
        EncRaw = "s" & CStr(v)
    End If
End Function

' Engine objects in the shape export_vba_cases writes them (filled in by later tasks).
Private Function EncObject(ByVal v As Object) As String
    Dim p As TMProblem, plan As TMRowPlan, ed As TMRecipientEdit, s As String
    If TypeOf v Is TMProblem Then
        Set p = v
        s = EncItem("level", EncRaw(p.Level)) & EncItem("message", EncRaw(p.Message))
        If IsEmpty(p.Row) Then
            s = s & EncItem("row", "s")
        Else
            s = s & EncItem("row", EncRaw(CStr(p.Row)))
        End If
        EncObject = "r" & s
    ElseIf TypeOf v Is TMRecipientEdit Then
        Set ed = v
        EncObject = "r" & EncItem("mode", EncRaw(ed.Mode)) & EncItem("addresses", EncRaw(ed.Addresses))
    ElseIf TypeOf v Is TMRowPlan Then
        Set plan = v
        s = EncItem("row", EncRaw(CStr(plan.Row))) & EncItem("template", EncRaw(plan.Template))
        s = s & EncItem("to", EncRaw(plan.ToList)) & EncItem("cc", EncRaw(plan.CcList)) & EncItem("bcc", EncRaw(plan.BccList))
        s = s & EncItem("subject", EncRaw(plan.Subject)) & EncItem("html", EncRaw(plan.Html))
        s = s & EncItem("attachments", EncRaw(plan.Attachments)) & EncItem("file_name", EncRaw(plan.FileName))
        s = s & EncItem("drop_template_attachments", EncRaw(plan.DropTemplateAttachments))
        s = s & EncItem("recipient_edits", EncRaw(plan.RecipientEdits))
        EncObject = "r" & s
    Else
        Err.Raise 5, "TM_Tests", "can't encode " & TypeName(v)
    End If
End Function

' ---------------------------------------------------------------- engine objects from case records

Public Function BuildInfo(ByVal rec As TMMap) As TMTemplateInfo
    Dim info As New TMTemplateInfo
    info.Path = rec.Item("path")
    info.Subject = rec.Item("subject")
    info.Html = rec.Item("html")
    info.IsHtml = Flag(rec.Item("is_html"))
    Set info.ToList = rec.Item("to")
    Set info.CcList = rec.Item("cc")
    Set info.BccList = rec.Item("bcc")
    Set BuildInfo = info
End Function

Public Function BuildInfos(ByVal recs As Collection) As Collection
    Dim out As New Collection, rec As Variant, m As TMMap
    For Each rec In recs
        Set m = rec
        out.Add BuildInfo(m)
    Next rec
    Set BuildInfos = out
End Function

Public Function BuildBatch(ByVal rec As TMMap) As TMBatch
    Dim b As New TMBatch, st As TMMap, row As Variant, m As TMMap
    b.Workbook = rec.Item("workbook")
    If rec.Exists("saved_at") Then b.SavedAt = StampOf(rec.Item("saved_at"))
    Set st = rec.Item("settings")
    b.Settings.Template = st.GetText("template")
    b.Settings.OutputFolder = st.GetText("output_folder")
    b.Settings.OutputFormat = st.GetText("output_format", "same as template")
    b.Settings.FileName = st.Item("file_name")
    b.Settings.TemplateAttachments = st.GetText("template_attachments", "keep")
    b.Settings.BlankFields = st.Item("blank_fields")
    b.Settings.Font = st.Item("font")
    Set b.Attachments = rec.Item("attachments")
    Set b.Headers = rec.Item("headers")
    If rec.Exists("rows") Then
        For Each row In rec.Item("rows")
            Set m = row
            b.Rows.Add BuildRow(m)
        Next row
    End If
    Set BuildBatch = b
End Function

' "yyyy-mm-dd hh:nn" -> Date; "" -> Empty.
Public Function StampOf(ByVal text As String) As Variant
    If Len(text) = 0 Then
        StampOf = Empty
    Else
        StampOf = DateSerial(CInt(Mid$(text, 1, 4)), CInt(Mid$(text, 6, 2)), CInt(Mid$(text, 9, 2))) + _
                  TimeSerial(CInt(Mid$(text, 12, 2)), CInt(Mid$(text, 15, 2)), 0)
    End If
End Function

Public Function BuildInfoFull(ByVal rec As TMMap) As TMTemplateInfo
    Dim info As TMTemplateInfo
    Set info = BuildInfo(rec)
    If rec.Exists("attachment_names") Then Set info.AttachmentNames = rec.Item("attachment_names")
    Set BuildInfoFull = info
End Function

Public Function BuildReport(ByVal rec As TMMap) As TMReport
    Dim r As New TMReport, p As Variant, m As TMMap
    r.Workbook = rec.Item("workbook")
    r.SavedAt = StampOf(rec.Item("saved_at"))
    r.Mode = rec.Item("mode")
    For Each p In rec.Item("problems")
        Set m = p
        If Len(m.Item("row")) = 0 Then
            r.Problems.Add TM_RowPlan.NewProblem(m.Item("level"), m.Item("message"))
        Else
            r.Problems.Add TM_RowPlan.NewProblem(m.Item("level"), m.Item("message"), CLng(m.Item("row")))
        End If
    Next p
    Set r.Built = rec.Item("built")
    r.Folder = rec.Item("folder")
    r.RowsTotal = CLng(rec.Item("rows_total"))
    r.Ready = CLng(rec.Item("ready"))
    r.Stopped = Flag(rec.Item("stopped"))
    Set BuildReport = r
End Function

Public Function BuildSheets(ByVal recs As Collection) As Collection
    Dim out As New Collection, rec As Variant, m As TMMap, sheet As TMSheet, rows As Collection, r As Long, c As Long
    Dim cols As Long, row As Variant, cells As Collection, errs As TMMap
    For Each rec In recs
        Set m = rec
        Set rows = m.Item("rows")
        Set errs = ListToSet(m.Item("errors"))
        cols = 0
        For Each row In rows
            Set cells = row
            If cells.Count > cols Then cols = cells.Count
        Next row
        Set sheet = New TMSheet
        If cols = 0 Then
            sheet.Init m.Item("name"), 0, 0
        Else
            sheet.Init m.Item("name"), rows.Count, cols
        End If
        r = 0
        For Each row In rows
            r = r + 1
            Set cells = row
            For c = 1 To cells.Count
                sheet.SetCell r, c, cells.Item(c), errs.Exists(r & "," & c)
            Next c
        Next row
        out.Add sheet
    Next rec
    Set BuildSheets = out
End Function

Private Function SheetRecord(ByVal sheet As TMSheet) As TMMap
    Dim m As New TMMap, rows As New Collection, errs As New Collection, r As Long, c As Long, cells As Collection
    For r = 1 To sheet.RowCount()
        Set cells = New Collection
        For c = 1 To sheet.ColCount()
            cells.Add sheet.Text(r, c)
            If sheet.IsErr(r, c) Then errs.Add r & "," & c
        Next c
        rows.Add cells
    Next r
    m.Add "name", sheet.Name
    m.Add "rows", rows
    m.Add "errors", errs
    Set SheetRecord = m
End Function

Private Function BatchRecord(ByVal b As TMBatch) As TMMap
    Dim m As New TMMap, st As New TMMap, rows As New Collection, row As TMRow, rm As TMMap
    m.Add "workbook", b.Workbook
    m.Add "saved_at", ""
    st.Add "template", b.Settings.Template
    st.Add "output_folder", b.Settings.OutputFolder
    st.Add "output_format", b.Settings.OutputFormat
    st.Add "file_name", b.Settings.FileName
    st.Add "template_attachments", b.Settings.TemplateAttachments
    st.Add "blank_fields", b.Settings.BlankFields
    st.Add "font", b.Settings.Font
    m.Add "settings", st
    m.Add "attachments", b.Attachments
    m.Add "headers", b.Headers
    For Each row In b.Rows
        Set rm = New TMMap
        rm.Add "number", CStr(row.Number)
        rm.Add "values", row.Values
        rm.Add "cell_errors", row.CellErrors
        rows.Add rm
    Next row
    m.Add "rows", rows
    Set BatchRecord = m
End Function

Private Function ReportRecord(ByVal r As TMReport) As TMMap
    Dim m As New TMMap
    m.Add "text", r.ToText()
    m.Add "problems", r.Problems
    m.Add "built", r.Built
    m.Add "folder", r.Folder
    m.Add "rows_total", CStr(r.RowsTotal)
    m.Add "ready", CStr(r.Ready)
    m.Add "stopped", r.Stopped
    Set ReportRecord = m
End Function

Private Function EngineResult(ByVal a As TMMap) As TMMap
    Dim ol As New TMFakeOutlook, rec As Variant, info As TMTemplateInfo, m As TMMap, progress As New TMFakeProgress
    Dim batch As TMBatch, report As TMReport, plans As Collection, out As New TMMap, calls As New Collection
    Dim c As Variant, call1 As Collection, one As Collection, plan As TMRowPlan, pc As New Collection, parts As Variant
    Dim written As New Collection, k As Variant, pair As Collection, folder As Variant
    For Each rec In a.Item("templates")
        Set m = rec
        Set info = BuildInfoFull(m)
        ol.Templates.Add info.Path, info
    Next rec
    Set ol.Removed = a.Item("removed")
    Set ol.FailOn = ListToSet(a.Item("fail_on"))
    Set ol.Unreadable = ListToSet(a.Item("unreadable"))
    TM_Util.FakeFsOn a.Item("files")
    For Each folder In a.Item("folders")
        TM_Util.FakeFolders().Add CStr(folder), True
    Next folder
    Set batch = BuildBatch(a.Item("batch"))
    If a.Item("mode") = "check" Then
        Set report = TM_Engine.PrepareBatch(batch, ol, "check", plans)
    Else
        Set report = TM_Engine.BuildFromBatch(batch, ol, DateSerial(2026, 11, 30) + TimeSerial(9, 51, 0), progress)
    End If
    For Each c In ol.Calls
        Set call1 = c
        Set plan = call1.Item(1)
        Set one = New Collection
        one.Add plan.FileName
        one.Add call1.Item(2)
        one.Add call1.Item(3)
        one.Add call1.Item(4)
        calls.Add one
    Next c
    For Each c In progress.Calls
        parts = Split(CStr(c), "/")
        Set one = New Collection
        one.Add CStr(parts(0))
        one.Add CStr(parts(1))
        pc.Add one
    Next c
    For Each k In TM_Util.SortedList(TM_Util.FakeWritten().Keys())
        Set pair = New Collection
        pair.Add CStr(k)
        pair.Add TM_Util.FakeWritten().Item(CStr(k))
        written.Add pair
    Next k
    TM_Util.FakeFsOff
    out.Add "report", ReportRecord(report)
    out.Add "calls", calls
    out.Add "reads", ol.Reads
    out.Add "progress", pc
    out.Add "written", written
    Set EngineResult = out
End Function

' An Excel Application for the workbook tests: this host's own when it is Excel (or LibreOffice),
' else a hidden one. owned tells the caller to close it.
Private Function TestExcel(ByRef owned As Boolean) As Object
    Dim n As Long
    owned = False
    On Error Resume Next
    n = Application.Workbooks.Count
    If Err.Number = 0 Then
        On Error GoTo 0
        Set TestExcel = Application
        Exit Function
    End If
    On Error GoTo 0
    Set TestExcel = TM_Excel.NewHiddenExcel()
    owned = True
End Function

Private Function ExcelSheets(ByVal file As String, ByRef e As String) As Collection
    Dim xl As Object, owned As Boolean, sheets As Collection, out As New Collection, sheet As TMSheet
    Set xl = TestExcel(owned)
    Set sheets = TM_Excel.ReadSheets(xl, TM_Util.PathJoin(mCasesFolder, file), e)
    If owned Then TM_Excel.CloseExcel xl
    If sheets Is Nothing Then Exit Function
    For Each sheet In sheets
        out.Add SheetRecord(sheet)
    Next sheet
    Set ExcelSheets = out
End Function

Public Function BuildRow(ByVal rec As TMMap) As TMRow
    Dim r As New TMRow
    r.Number = CLng(rec.Item("number"))
    Set r.Values = rec.Item("values")
    Set r.CellErrors = rec.Item("cell_errors")
    Set BuildRow = r
End Function

Private Function MakeFileNamesResult(ByVal calls As Collection) As TMMap
    Dim taken As New TMMap, results As New Collection, c As Variant, one As Collection, vals As TMMap
    Dim rec As TMMap, warn As TMProblem, warnings As Collection, out As New TMMap, name As String
    For Each c In calls
        Set one = c
        Set vals = one.Item(2)
        name = TM_RowPlan.MakeFileName(one.Item(1), vals, taken, warn)
        Set rec = New TMMap
        rec.Add "name", name
        Set warnings = New Collection
        If Not warn Is Nothing Then warnings.Add warn
        rec.Add "warning", warnings
        results.Add rec
    Next c
    out.Add "results", results
    out.Add "taken", TM_Util.SortedList(taken.Keys())
    Set MakeFileNamesResult = out
End Function

Private Function PlanRowResult(ByVal a As TMMap) As TMMap
    Dim taken As TMMap, problems As Collection, plan As TMRowPlan, out As New TMMap, plans As New Collection
    Set taken = ListToSet(a.Item("taken"))
    TM_Util.FakeFsOn a.Item("files")
    Set plan = TM_RowPlan.PlanRow(BuildBatch(a.Item("batch")), BuildRow(a.Item("row")), BuildInfo(a.Item("info")), _
                                  taken, ListToSet(a.Item("batch_sections")), problems)
    TM_Util.FakeFsOff
    If Not plan Is Nothing Then plans.Add plan
    out.Add "plan", plans
    out.Add "problems", problems
    out.Add "taken", TM_Util.SortedList(taken.Keys())
    Set PlanRowResult = out
End Function

Public Function Flag(ByVal s As String) As Boolean
    Flag = (s = "1")
End Function

' ---------------------------------------------------------------- dispatch

' Runs one case's function into r. Sets e (and leaves r) when the Python raised.
Private Sub Dispatch(ByVal fn As String, ByVal a As TMMap, ByRef r As Variant, ByRef e As String)
    Select Case fn
    Case "normalise_name"
        r = TM_Util.NormaliseName(a.Item("name"))
    Case "resolve_path"
        r = TM_Util.ResolvePath(a.Item("folder"), a.Item("text"))
    Case "split_list"
        Set r = TM_Overrides.SplitList(a.Item("text"))
    Case "apply_list"
        Dim std As Collection
        Set std = a.Item("standard")
        Set r = TM_Overrides.ApplyList(std, a.Item("cell"), Flag(a.Item("allow_add")), Flag(a.Item("allow_none")), e)
    Case "section_action"
        r = TM_Overrides.SectionAction(a.Item("cell"))
    Case "cell_to_inline_html"
        r = TM_CellText.CellToInlineHtml(a.Item("text"))
    Case "cell_to_paragraphs"
        Set r = TM_CellText.CellToParagraphs(a.Item("text"))
    Case "visible_text"
        Set r = VisibleTextResult(a.Item("html"))
    Case "find_fields"
        Set r = TM_Util.SortedList(TM_Merge.FindFields(a.Item("text"), Flag(a.Item("is_html"))).Keys())
    Case "fill_fields"
        Dim vals As TMMap
        Set vals = a.Item("values")
        r = TM_Merge.FillFields(a.Item("text"), vals, Flag(a.Item("is_html")))
    Case "field_spellings"
        Set r = TM_Merge.FieldSpellings(a.Item("text"), Flag(a.Item("is_html")))
    Case "link_address_fields"
        Set r = TM_Merge.LinkAddressFields(a.Item("html"))
    Case "suspicious_markers"
        Set r = TM_Merge.SuspiciousMarkers(a.Item("text"), Flag(a.Item("is_html")))
    Case "find_sections"
        Set r = SortedKeysOrError(TM_Merge.FindSections(a.Item("html"), e))
    Case "find_unclosed"
        Set r = SortedKeysOrError(TM_Merge.FindUnclosed(a.Item("html"), e))
    Case "apply_sections"
        Dim cells As TMMap
        Set cells = a.Item("cells")
        r = TM_Merge.ApplySections(a.Item("html"), cells, e)
    Case "section_markers_left"
        Set r = TM_Merge.SectionMarkersLeft(a.Item("html"), ListToSet(a.Item("names")))
    Case "parse_font"
        Dim isNone As Boolean, fontName As String, pair As Collection
        fontName = TM_Fonts.ParseFont(a.Item("text"), isNone, e)
        Set pair = New Collection
        If isNone Then
            pair.Add "1"
        Else
            pair.Add "0"
        End If
        pair.Add fontName
        Set r = pair
    Case "apply_font"
        r = TM_Fonts.ApplyFont(a.Item("html"), a.Item("font"))
    Case "template_problems"
        Set r = TM_RowPlan.TemplateProblems(BuildInfo(a.Item("info")), a.Item("headers"))
    Case "unused_columns"
        Set r = TM_RowPlan.UnusedColumns(a.Item("headers"), BuildInfos(a.Item("infos")), a.Item("file_name"))
    Case "make_file_names"
        Set r = MakeFileNamesResult(a.Item("calls"))
    Case "leftover_markers"
        Set r = TM_RowPlan.LeftoverMarkers(a.Item("subject"), a.Item("html"), ListToSet(a.Item("sections")))
    Case "plan_row"
        Set r = PlanRowResult(a)
    Case "report_text"
        r = BuildReport(a).ToText()
    Case "batch_from_sheets"
        Dim fromSheets As TMBatch
        Set fromSheets = TM_Workbook.BatchFromSheets(a.Item("path"), BuildSheets(a.Item("sheets")), e)
        If Not fromSheets Is Nothing Then Set r = BatchRecord(fromSheets)
    Case "engine"
        Set r = EngineResult(a)
    Case "excel_sheets"
        Dim sheetList As Collection
        Set sheetList = ExcelSheets(a.Item("file"), e)
        If Not sheetList Is Nothing Then Set r = sheetList
    Case "write_starter"
        Dim starter As Collection
        Set starter = StarterSheets(e)
        If Not starter Is Nothing Then Set r = starter
    Case Else
        mNotWired = True
    End Select
End Sub

Private Function SortedKeysOrError(ByVal m As TMMap) As Collection
    If m Is Nothing Then
        Set SortedKeysOrError = New Collection
    Else
        Set SortedKeysOrError = TM_Util.SortedList(m.Keys())
    End If
End Function

Public Function ListToSet(ByVal c As Collection) As TMMap
    Dim out As New TMMap, item As Variant
    For Each item In c
        out.Add CStr(item), True
    Next item
    Set ListToSet = out
End Function

' [visible text, [0-based html offsets]] like merge.visible_text.
Private Function VisibleTextResult(ByVal html As String) As Collection
    Dim idx() As Long, text As String, out As New Collection, offsets As New Collection, i As Long
    text = TM_Merge.VisibleText(html, idx)
    For i = 1 To Len(text)
        offsets.Add CStr(idx(i) - 1)
    Next i
    out.Add text
    out.Add offsets
    Set VisibleTextResult = out
End Function

' ---------------------------------------------------------------- VBA-only tests

Public Sub Check(ByVal name As String, ByVal ok As Boolean, ByVal detail As String, _
                  ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    If ok Then
        passed = passed + 1
    Else
        failed = failed + 1
        failures = failures & "FAIL " & name & vbLf & "  " & Shown(detail) & vbLf
    End If
End Sub

Private Sub RunUnitTests(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim secs As Double
    secs = PerfFillFields()
    Check "PerfFillFields", secs <= 2, "took " & Format$(secs, "0.00") & " s (limit 2 s)", passed, failed, failures
    secs = PerfApplyFont()
    Check "PerfApplyFont", secs <= 2, "took " & Format$(secs, "0.00") & " s (limit 2 s)", passed, failed, failures
    UnitStopButton passed, failed, failures
    UnitRunCheckReadsWorkbook passed, failed, failures
    UnitOutlookAdapter passed, failed, failures
    MainFlowWithFakes passed, failed, failures
    UnitRewriteTruncates passed, failed, failures
    UnitProtectedSheetReads passed, failed, failures
    UnitStarterRefusesToOverwrite passed, failed, failures
    UnitPickerShowsExcel passed, failed, failures
    TM_ViewTests.RunViewTests passed, failed, failures
    Check "CasesMatchOwn", CasesMatch(TM_Util.PathJoin(mCasesFolder, "cases.txt")), "mark " & _
          MarkOf(TM_Util.PathJoin(mCasesFolder, "cases.txt")), passed, failed, failures
    Check "CasesMatchNoOther", Not CasesMatch(TM_Util.PathJoin(mCasesFolder, "workbook-fixture.xlsx")) And _
          Not CasesMatch(TM_Util.PathJoin(mCasesFolder, "no such file.txt")), "took another file for its own", passed, failed, failures
    Check "WindowTitleNamesVersion", TM_Main.WindowTitle() = "TemplateMerge (version 2026-12-29.3)", _
          TM_Main.WindowTitle(), passed, failed, failures
End Sub

' Browse: a picker owned by a hidden Excel opens out of sight (Carter's work PC, 2026-12-16), so
' Excel must be visible when the dialog is shown.
Private Sub UnitPickerShowsExcel(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim xl As New TMFakeExcel, picked As String
    TM_Win.LastFront = Empty
    xl.Dialog.Answer = "C:\Mail\Merge.xlsx"
    picked = TM_Excel.PickWorkbook(xl, "")
    Check "PickerShowsExcel", xl.Dialog.Shown And xl.Dialog.OwnerVisibleAtShow And picked = "C:\Mail\Merge.xlsx", _
          "shown=" & xl.Dialog.Shown & " visible=" & xl.Dialog.OwnerVisibleAtShow & " picked=" & picked, _
          passed, failed, failures
    ' Visible alone wasn't enough on the work PC (2026-12-23): Windows let the picker open behind
    ' other windows, so Excel's window is also brought to the front before the picker shows.
    Check "PickerBringsExcelToFront", CStr(xl.Dialog.FrontAtShow) = "4242", _
          "brought forward: " & CStr(xl.Dialog.FrontAtShow), passed, failed, failures
End Sub

' The window's Build path: the fixture workbook read through Excel, a fake Outlook, and a
' progress object that asks to stop after 1 of the 3 buildable rows (row 4 holds only an Excel error).
Private Sub MainFlowWithFakes(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim files As New Collection, xl As Object, owned As Boolean, ol As New TMFakeOutlook, info As New TMTemplateInfo
    Dim progress As New TMFakeProgress, report As TMReport, path As String, text As String, reportPath As String
    Dim viewerPath As String, viewerData As String, viewerStart As String
    path = TM_Util.PathJoin(mCasesFolder, "workbook-fixture.xlsx")
    info.Path = TM_Util.PathJoin(mCasesFolder, "t.oft")
    info.Subject = "Hello {FirstName}"
    info.Html = "<p>Hi {FirstName}</p>"
    info.IsHtml = True
    ol.Templates.Add info.Path, info
    files.Add path
    files.Add info.Path
    files.Add TM_Util.PathJoin(mCasesFolder, "a.pdf")
    progress.CancelAfter = 1
    Set xl = TestExcel(owned)
    TM_Util.FakeFsOn files
    Set report = TM_Main.BuildWorkbook(path, ol, xl, DateSerial(2026, 11, 30) + TimeSerial(9, 51, 0), progress)
    reportPath = TM_Util.PathJoin(report.Folder, "report.txt")
    If TM_Util.FakeWritten().Exists(reportPath) Then text = TM_Util.FakeWritten().Item(reportPath)
    viewerPath = TM_Util.PathJoin(report.Folder, "viewer-data.txt")
    If TM_Util.FakeWritten().Exists(viewerPath) Then viewerData = TM_Util.FakeWritten().Item(viewerPath)
    TM_Util.FakeFsOff
    If owned Then TM_Excel.CloseExcel xl
    ' The viewer's data: the one email built, its row, and the row's cells under the headers as typed.
    viewerStart = "TemplateMerge viewer data 1" & vbLf & "Email" & vbTab & "a@x.com.oft" & vbTab & "2" & vbLf & _
                  "Field" & vbTab & "To" & vbTab & "a@x.com" & vbLf & "Field" & vbTab & "FirstName" & vbTab & "Jos" & _
                  ChrW(233) & vbLf
    Check "MainFlowSavesViewerData", Left$(viewerData, Len(viewerStart)) = viewerStart And _
          InStr(viewerData, "Field" & vbTab & "Zip" & vbTab & "00501" & vbLf) > 0 And InStr(viewerData, "b@x.com") = 0 And _
          InStr(viewerData, vbTab & "Err" & vbTab) = 0, viewerData, passed, failed, failures
    Check "MainFlowStopsAfterOne", report.Built.Count = 1 And report.RowsTotal = 4 And ol.Calls.Count = 1, _
          TM_Main.ReportForDisplay(report), passed, failed, failures
    Check "MainFlowWritesReportWithStop", InStr(text, "Stopped by you after 1 of 3 emails.") > 0, "report.txt: " & text, _
          passed, failed, failures
    If ol.Calls.Count > 0 Then
        Check "MainFlowUsesExcelText", ol.Calls.Item(1).Item(1).Html = _
              "<style>body, p, div, span, td, th, li, a, font, h1, h2, h3, h4, h5, h6 {font-family:""Arial"";}</style>" & _
              "<p>Hi Jos" & ChrW(233) & "</p>", ol.Calls.Item(1).Item(1).Html, passed, failed, failures
    End If
End Sub

' Writing a shorter text over a file leaves nothing of the old one (results.txt is rewritten each run).
Private Sub UnitRewriteTruncates(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim p As String, f As Integer, got As String, b() As Byte
    p = TM_Util.PathJoin(TempFolder(), "TemplateMerge self-test rewrite.txt")
    TM_Util.WriteUtf8File p, "a long first text"
    TM_Util.WriteUtf8File p, "short"
    f = FreeFile
    Open p For Binary Access Read As #f
    ReDim b(0 To LOF(f) - 1)
    Get #f, , b
    Close #f
    Kill p
    got = StrConv(b, vbUnicode)
    Check "RewriteTruncates", got = "short", got, passed, failed, failures
End Sub

' A protected sheet (no column formatting allowed) still reads.
Private Sub UnitProtectedSheetReads(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim xl As Object, owned As Boolean, wb As Object, ws As Object, sheet As TMSheet, e As String
    Set xl = TestExcel(owned)
    On Error Resume Next
    Set wb = xl.Workbooks.Add
    Set ws = wb.Worksheets(1)
    ws.Cells(1, 1).Value = "To"
    ws.Cells(2, 1).Value = 12345
    ws.Protect
    Err.Clear
    Set sheet = TM_Excel.ReadSheet(ws)
    e = Err.Description
    wb.Close False
    On Error GoTo 0
    If owned Then TM_Excel.CloseExcel xl
    If sheet Is Nothing Then
        Check "ProtectedSheetReads", False, "error " & e, passed, failed, failures
    Else
        Check "ProtectedSheetReads", sheet.Text(2, 1) = "12345", sheet.Text(2, 1), passed, failed, failures
    End If
End Sub

Private Sub UnitStarterRefusesToOverwrite(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim e As String, ok As Boolean
    ok = TM_Excel.WriteStarter(Nothing, TM_Util.PathJoin(mCasesFolder, "workbook-fixture.xlsx"), e)
    Check "StarterRefusesToOverwrite", Not ok And e = "workbook-fixture.xlsx already exists; choose another name or move it first.", _
          e, passed, failed, failures
End Sub

' ---------------------------------------------------------------- Outlook adapter (tests/test_outlook.py)

' FakeItem with the TEAM recipients and the given attachments ("name|cid|hidden|broken" each).
Public Function ComItem(ParamArray atts() As Variant) As TMFakeComItem
    Dim item As New TMFakeComItem, i As Long, parts As Variant
    item.Recipients.AddExisting "Team Inbox", "/o=ExchangeLabs/cn=Recipients/cn=team", 2, "team@us.com", ""
    item.Recipients.AddExisting "Bob Smith", "b@us.com", 2, "", ""
    item.Recipients.AddExisting "Jane Doe", "/o=ExchangeLabs/cn=jane", 1, "", "jane@us.com"
    For i = LBound(atts) To UBound(atts)
        parts = Split(CStr(atts(i)), "|")
        item.Attachments.AddExisting CStr(parts(0)), CStr(parts(1)), CStr(parts(2)), (CStr(parts(3)) = "1")
    Next i
    Set ComItem = item
End Function

Private Function ComItemAtts() As TMFakeComItem
    Set ComItemAtts = ComItem("logo.png|img1||0", "old.pdf|||0", "other.png|unused||0")
End Function

Public Function ComAdapter(ByVal item As TMFakeComItem) As TMClassicOutlook
    Dim app As New TMFakeComApp, ol As New TMClassicOutlook
    Set app.NextItem = item
    ol.InitForTests app
    Set ComAdapter = ol
End Function

' make_plan: To replaced with j@x.com unless edits are given as "kind=mode:a,b;..." ("" = none).
Private Function ComPlan(Optional ByVal edits As String = "to=replace:j@x.com") As TMRowPlan
    Dim plan As New TMRowPlan, part As Variant, kv As Variant, ed As TMRecipientEdit, addr As Variant, ma As Variant
    plan.Row = 2
    plan.Template = "/t/t.oft"
    plan.ToList.Add "j@x.com"
    plan.Subject = "Hello Jane"
    plan.Html = "<p>Hi Jane</p>"
    plan.Attachments.Add "/t/a.pdf"
    plan.FileName = "j"
    If Len(edits) > 0 Then
        For Each part In Split(edits, ";")
            kv = Split(CStr(part), "=")
            ma = Split(CStr(kv(1)), ":")
            Set ed = New TMRecipientEdit
            ed.Mode = CStr(ma(0))
            If Len(CStr(ma(1))) > 0 Then
                For Each addr In Split(CStr(ma(1)), ",")
                    ed.Addresses.Add CStr(addr)
                Next addr
            End If
            plan.RecipientEdits.Add CStr(kv(0)), ed
        Next part
    End If
    Set ComPlan = plan
End Function

' "Name:type,..." of the item's recipients.
Private Function ComRecipients(ByVal item As TMFakeComItem) As String
    Dim r As TMFakeComRecipient, s As String
    For Each r In item.Recipients.Items
        If Len(s) > 0 Then s = s & ","
        s = s & r.Name & ":" & r.RecipientType
    Next r
    ComRecipients = s
End Function

Private Function ComAttachmentNames(ByVal item As TMFakeComItem) As String
    Dim a As TMFakeComAttachment, s As String
    For Each a In item.Attachments.Items
        If Len(s) > 0 Then s = s & ","
        s = s & a.FileName
    Next a
    ComAttachmentNames = s
End Function

Private Sub UnitOutlookAdapter(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim item As TMFakeComItem, removed As Collection, info As TMTemplateInfo, app As TMFakeComApp
    Dim ol As TMClassicOutlook, e As String

    Set item = ComItemAtts()
    Set removed = ComAdapter(item).BuildEmail(ComPlan(), "/t/x.msg", "msg", True)
    Check "OutlookBuildRemoves", TM_Util.JoinList(removed, ",") = "old.pdf,other.png" And _
          ComAttachmentNames(item) = "logo.png", TM_Util.JoinList(removed, ",") & " / " & ComAttachmentNames(item), _
          passed, failed, failures
    Check "OutlookBuildRecipients", ComRecipients(item) = "Team Inbox:2,Bob Smith:2,j@x.com:1" And item.Recipients.Resolved, _
          ComRecipients(item), passed, failed, failures
    Check "OutlookBuildFields", item.Subject = "Hello Jane" And item.HTMLBody = "<p>Hi Jane</p>" And _
          TM_Util.JoinList(item.Attachments.Added, ",") = "/t/a.pdf", item.Subject & " / " & item.HTMLBody, _
          passed, failed, failures
    Check "OutlookBuildSavesMsgAndDiscards", TM_Util.JoinList(item.Saved, ",") = "/t/x.msg|9" And _
          TM_Util.JoinList(item.ClosedModes, ",") = "1" And item.OtherCalls = 0, _
          TM_Util.JoinList(item.Saved, ",") & " closed " & TM_Util.JoinList(item.ClosedModes, ","), passed, failed, failures

    Set item = ComItemAtts()
    Set removed = ComAdapter(item).BuildEmail(ComPlan(), "/t/x.oft", "oft", False)
    Check "OutlookKeepDeletesNothing", removed.Count = 0 And item.Attachments.Count = 3, ComAttachmentNames(item), _
          passed, failed, failures
    Check "OutlookOftUsesType2", TM_Util.JoinList(item.Saved, ",") = "/t/x.oft|2", TM_Util.JoinList(item.Saved, ","), _
          passed, failed, failures

    ' Review Focus 4: a failed save still closes (discards) the item and never saves, sends or shows it.
    Set item = ComItem()
    item.SaveError = "disk full"
    On Error Resume Next
    ComAdapter(item).BuildEmail ComPlan(), "/t/x.oft", "oft", False
    e = Err.Description
    On Error GoTo 0
    Check "BuildClosesItemOnSaveFailure", e = "disk full" And TM_Util.JoinList(item.ClosedModes, ",") = "1" And _
          item.Saved.Count = 0 And item.OtherCalls = 0, "error """ & e & """ closed " & _
          TM_Util.JoinList(item.ClosedModes, ","), passed, failed, failures

    Set item = ComItem("sig.png||1|0", "broken.pdf|||1")
    Set removed = ComAdapter(item).BuildEmail(ComPlan(), "/t/x.oft", "oft", True)
    Check "OutlookHiddenFlagCountsAsInline", TM_Util.JoinList(removed, ",") = "broken.pdf", TM_Util.JoinList(removed, ","), _
          passed, failed, failures

    Set item = ComItemAtts()
    Set info = ComAdapter(item).ReadTemplate("/t/t.oft")
    Check "OutlookReadTemplate", info.Path = "/t/t.oft" And TM_Util.JoinList(info.AttachmentNames, ",") = "old.pdf,other.png" _
          And info.IsHtml And info.Subject = "S" And info.Html = item.HTMLBody, _
          info.Path & " / " & TM_Util.JoinList(info.AttachmentNames, ","), passed, failed, failures
    Check "OutlookReadTemplateRecipients", TM_Util.JoinList(info.ToList, ",") = "jane@us.com" And _
          TM_Util.JoinList(info.CcList, ",") = "team@us.com,b@us.com" And info.BccList.Count = 0, _
          TM_Util.JoinList(info.ToList, ",") & " / " & TM_Util.JoinList(info.CcList, ","), passed, failed, failures
    Check "OutlookReadTemplateDiscards", TM_Util.JoinList(item.ClosedModes, ",") = "1" And item.Saved.Count = 0, _
          TM_Util.JoinList(item.ClosedModes, ","), passed, failed, failures

    Set item = ComItem()
    item.BodyFormat = 3
    Check "OutlookReadTemplateNonHtml", Not ComAdapter(item).ReadTemplate("/t/t.oft").IsHtml, "", passed, failed, failures

    Set item = ComItem()
    Set app = New TMFakeComApp
    Set app.NextItem = item
    app.CreateError = "not a template"
    Set ol = New TMClassicOutlook
    ol.InitForTests app
    Set info = ol.ReadTemplate("/t/t.msg")
    Check "OutlookFallsBackToOpenSharedItem", TM_Util.JoinList(app.SharedPaths, ",") = "/t/t.msg" And info.Subject = "S", _
          TM_Util.JoinList(app.SharedPaths, ","), passed, failed, failures

    Set item = ComItem()
    ComAdapter(item).BuildEmail ComPlan(""), "/t/x.oft", "oft", False
    Check "OutlookUntouchedLinesKeepEntries", ComRecipients(item) = "Team Inbox:2,Bob Smith:2,Jane Doe:1" And _
          Not item.Recipients.Resolved, ComRecipients(item), passed, failed, failures

    Set item = ComItem()
    ComAdapter(item).BuildEmail ComPlan("cc=add:boss@us.com;to=replace:a@x.com,b@x.com;bcc=replace:"), "/t/x.oft", "oft", False
    Check "OutlookAddAndReplaceRecipients", _
          ComRecipients(item) = "Team Inbox:2,Bob Smith:2,boss@us.com:2,a@x.com:1,b@x.com:1", ComRecipients(item), _
          passed, failed, failures

    Set item = ComItem()
    ComAdapter(item).BuildEmail ComPlan("cc=replace:"), "/t/x.oft", "oft", False
    Check "OutlookCcNoneRemovesOnlyCc", ComRecipients(item) = "Jane Doe:1", ComRecipients(item), passed, failed, failures
End Sub

' ---------------------------------------------------------------- Office-only checks

' Checks that need a real Excel beside the host (Outlook or Excel on Windows): run by
' TemplateMerge_SelfTest, skipped in LibreOffice. fixtureFolder holds workbook-fixture.xlsx.
Public Function RunOfficeTests(ByVal fixtureFolder As String) As String
    Dim passed As Long, failed As Long, failures As String
    OfficeExcelQuitsOnError fixtureFolder, passed, failed, failures
    OfficeReadsSavedVersionWhileOpen fixtureFolder, passed, failed, failures
    RunOfficeTests = "Office checks: passed " & passed & "; failed " & failed & vbLf & failures
End Function

Private Function ExcelProcessCount() As Long
    Dim wmi As Object
    On Error Resume Next
    Set wmi = GetObject("winmgmts:")
    If wmi Is Nothing Then
        ExcelProcessCount = -1
    Else
        ExcelProcessCount = wmi.ExecQuery("select * from Win32_Process where Name='EXCEL.EXE'").Count
    End If
End Function

' Excel takes a moment to exit after Quit: wait up to 10 s for the count to fall back.
Private Function WaitForExcelCount(ByVal wanted As Long) As Long
    Dim t As Single
    t = Timer
    Do
        WaitForExcelCount = ExcelProcessCount()
        If WaitForExcelCount <= wanted Or Timer - t > 10 Or Timer < t Then Exit Function
        DoEvents
    Loop
End Function

Public Function TempFolder() As String
    TempFolder = Environ$("TEMP")
    If Len(TempFolder) = 0 Then TempFolder = Environ$("TMPDIR")
    If Len(TempFolder) = 0 Then TempFolder = "/tmp"
End Function

' The starter workbook TM_Main's New workbook writes, read back as sheets.
Private Function StarterSheets(ByRef e As String) As Collection
    Dim xl As Object, owned As Boolean, path As String, sheets As Collection, out As New Collection, sheet As TMSheet
    path = TM_Util.PathJoin(TempFolder(), "TemplateMerge self-test starter.xlsx")
    If TM_Util.FileExists(path) Then Kill path
    Set xl = TestExcel(owned)
    If TM_Excel.WriteStarter(xl, path, e) Then
        Set sheets = TM_Excel.ReadSheets(xl, path, e)
        Kill path
    End If
    If owned Then TM_Excel.CloseExcel xl
    If sheets Is Nothing Then Exit Function
    For Each sheet In sheets
        out.Add SheetRecord(sheet)
    Next sheet
    Set StarterSheets = out
End Function

' Review Focus 3: a workbook that can't be read must not leave a hidden Excel running.
Private Sub OfficeExcelQuitsOnError(ByVal folder As String, ByRef passed As Long, ByRef failed As Long, _
                                    ByRef failures As String)
    Dim junk As String, before As Long, after As Long, e As String, batch As TMBatch, f As Integer
    junk = TM_Util.PathJoin(TempFolder(), "TemplateMerge self-test not a workbook.xlsx")
    f = FreeFile
    Open junk For Output As #f
    Print #f, "this is not a workbook"
    Close #f
    before = ExcelProcessCount()
    Set batch = TM_Excel.ReadWorkbookFresh(junk, e)
    after = WaitForExcelCount(before)
    Kill junk
    Check "ExcelQuitsOnError", batch Is Nothing And Len(e) > 0 And after = before, _
          "error """ & e & """, Excel processes before " & before & ", after " & after, passed, failed, failures
End Sub

' Review Focus 5: a workbook open with unsaved changes in the person's Excel is read as saved.
Private Sub OfficeReadsSavedVersionWhileOpen(ByVal folder As String, ByRef passed As Long, ByRef failed As Long, _
                                             ByRef failures As String)
    Dim copyPath As String, xlUser As Object, wb As Object, batch As TMBatch, e As String, got As String
    copyPath = TM_Util.PathJoin(TempFolder(), "TemplateMerge self-test open.xlsx")
    FileCopy TM_Util.PathJoin(folder, "workbook-fixture.xlsx"), copyPath
    Set xlUser = TM_Excel.NewHiddenExcel()
    Set wb = xlUser.Workbooks.Open(copyPath)
    wb.Worksheets("Recipients").Range("B2").Value = "Changed but not saved"
    Set batch = TM_Excel.ReadWorkbookFresh(copyPath, e)
    If Not batch Is Nothing Then got = batch.Rows.Item(1).Values.GetText("firstname")
    wb.Close False
    TM_Excel.CloseExcel xlUser
    Kill copyPath
    Check "ReadsSavedVersionWhileOpen", got = "Jos" & ChrW(233), "got """ & got & """, error """ & e & """", _
          passed, failed, failures
End Sub

' A small batch for engine unit tests: rows of [to, first name], template /wb/t.oft.
Public Function UnitBatch(ByVal n As Long) As TMBatch
    Dim b As New TMBatch, i As Long, row As TMRow
    b.Workbook = "/wb/Merge.xlsx"
    b.Settings.Template = "/wb/t.oft"
    b.Settings.OutputFolder = "/wb/Output"
    b.Settings.OutputFormat = "oft"
    b.Headers.Add "to"
    b.Headers.Add "firstname"
    For i = 1 To n
        Set row = New TMRow
        row.Number = i + 1
        row.Values.Add "to", "p" & i & "@x.com"
        row.Values.Add "firstname", "P" & i
        b.Rows.Add row
    Next i
    Set UnitBatch = b
End Function

Public Function UnitOutlook() As TMFakeOutlook
    Dim ol As New TMFakeOutlook, info As New TMTemplateInfo
    info.Path = "/wb/t.oft"
    info.Subject = "Hello {FirstName}"
    info.Html = "<p>Hi {FirstName},</p>"
    info.IsHtml = True
    ol.Templates.Add info.Path, info
    Set UnitOutlook = ol
End Function

' Stop in the window: the build ends between emails, keeps what was built, warns, and still
' writes report.txt.
Private Sub UnitStopButton(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim files As New Collection, progress As New TMFakeProgress, report As TMReport, text As String, ol As TMFakeOutlook
    files.Add "/wb/t.oft"
    TM_Util.FakeFsOn files
    progress.CancelAfter = 1
    Set ol = UnitOutlook()
    Set report = TM_Engine.BuildFromBatch(UnitBatch(3), ol, DateSerial(2026, 11, 30) + TimeSerial(9, 51, 0), progress)
    If TM_Util.FakeWritten().Exists("/wb/Output/2026-11-30 0951/report.txt") Then
        text = TM_Util.FakeWritten().Item("/wb/Output/2026-11-30 0951/report.txt")
    End If
    TM_Util.FakeFsOff
    Check "StopButtonBuildsOnlyWhatWasDone", report.Built.Count = 1 And ol.Calls.Count = 1, _
          "built " & report.Built.Count & ", calls " & ol.Calls.Count, passed, failed, failures
    Check "StopButtonWarnsInReport", InStr(text, "Warnings:" & vbLf & "  Stopped by you after 1 of 3 emails.") > 0 And _
          InStr(text, "Built 1 of 3 emails into /wb/Output/2026-11-30 0951") > 0, "report.txt: " & text, _
          passed, failed, failures
    Check "StopButtonProgress", TM_Util.JoinList(progress.Calls, ",") = "0/3,1/3", _
          "progress " & TM_Util.JoinList(progress.Calls, ","), passed, failed, failures
End Sub

' RunCheck reads the fixture workbook through Excel (or LibreOffice) and stops at its missing template.
Private Sub UnitRunCheckReadsWorkbook(ByRef passed As Long, ByRef failed As Long, ByRef failures As String)
    Dim xl As Object, owned As Boolean, report As TMReport, path As String, want As String
    path = TM_Util.PathJoin(mCasesFolder, "workbook-fixture.xlsx")
    want = "Template not found: " & TM_Util.PathJoin(mCasesFolder, "t.oft")
    Set xl = TestExcel(owned)
    Set report = TM_Engine.RunCheck(path, UnitOutlook(), xl)
    If owned Then TM_Excel.CloseExcel xl
    Check "RunCheckReadsWorkbook", report.Stopped And report.Problems.Count = 2 And Not IsEmpty(report.SavedAt), _
          report.ToText(), passed, failed, failures
    If report.Problems.Count > 0 Then
        Check "RunCheckReadsWorkbookMessage", report.Problems.Item(1).Message = want, _
              report.Problems.Item(1).Message & " <> " & want, passed, failed, failures
    End If
End Sub

' Review Focus 2: a ~200 KB Outlook-like body with 5 fields per block must fill quickly.
' A ~116 KB Outlook-style body. Timed best of three: LibreOffice's Timer only counts whole seconds.
Private Function PerfBody() As String
    Dim sb As New TMSb, i As Long
    For i = 1 To 600
        sb.Add "<p class=MsoNormal><span style='font-family:""Calibri"",sans-serif'>Dear {<span class=SpellE>FirstName</span>}, "
        sb.Add "thanks from {Company} &amp; team. Ref {ID} for {To} / {Co}.<o:p></o:p></span></p>" & vbCrLf
    Next i
    PerfBody = sb.Text
End Function

Private Function PerfFillFields() As Double
    Dim html As String, values As New TMMap, t As Double, out As String, run As Long, best As Double
    html = PerfBody()
    values.Add "firstname", "Jane"
    values.Add "company", "AT&T"
    values.Add "id", "42"
    values.Add "to", "j@x.com"
    values.Add "co", "X"
    best = 99
    For run = 1 To 3
        t = Timer
        out = TM_Merge.FillFields(html, values, True)
        If Timer - t < best Then best = Timer - t
        If InStr(out, "{") > 0 Then best = 99
        If best = 99 Then Exit For
    Next run
    PerfFillFields = best
End Function

Private Function PerfApplyFont() As Double
    Dim html As String, t As Double, out As String, run As Long, best As Double
    html = PerfBody()
    best = 99
    For run = 1 To 3
        t = Timer
        out = TM_Fonts.ApplyFont(html, "Arial")
        If Timer - t < best Then best = Timer - t
        If InStr(out, "Calibri") > 0 Then best = 99
        If best = 99 Then Exit For
    Next run
    PerfApplyFont = best
End Function

' ---------------------------------------------------------------- runner

Private Function Shown(ByVal s As String) As String
    s = Replace(s, vbLf, "\n")
    If Len(s) > 300 Then s = Left$(s, 300) & "..."
    Shown = s
End Function

' Replays every case in the file; returns the report (first line = summary).
Public Function RunGolden(ByVal path As String) As String
    Dim text As String, pos As Long, nl As Long, endPos As Long, colon As Long, n As Long
    Dim name As String, rec As TMMap, args As TMMap
    Dim got As String, want As String, passed As Long, failed As Long, unwired As Long
    Dim failures As String, unwiredFns As New TMMap
    text = ReadUtf16File(path)
    mCasesFolder = TM_Util.PathParent(path)
    pos = 1
    Do While pos <= Len(text)
        nl = InStr(pos, text, vbLf)
        name = Mid$(text, pos + 1, nl - pos - 1)
        endPos = nl + 1
        Do While Mid$(text, endPos, 1) <> "."
            colon = InStr(endPos, text, ":")
            n = CLng(Mid$(text, colon + 2, InStr(colon, text, vbLf) - colon - 2))
            endPos = InStr(colon, text, vbLf) + 1 + n + 1
        Loop
        Set rec = RawItems(Mid$(text, nl + 1, endPos - nl - 1))
        pos = endPos + 2

        Set args = DecodeRaw(rec.Item("args"))
        mNotWired = False
        got = RunOne(Mid$(rec.Item("fn"), 2), args)
        If mNotWired Then
            unwired = unwired + 1
            unwiredFns.Add Mid$(rec.Item("fn"), 2), True
        Else
            If rec.Exists("error") Then
                want = "!" & Mid$(rec.Item("error"), 2)
            Else
                want = rec.Item("expect")
            End If
            If got = want Then
                passed = passed + 1
            Else
                failed = failed + 1
                failures = failures & "FAIL " & name & vbLf & "  want: " & Shown(want) & vbLf & "  got:  " & Shown(got) & vbLf
            End If
        End If
    Loop
    RunUnitTests passed, failed, failures
    Dim summary As String, i As Long
    summary = "Passed " & passed & " of " & (passed + failed) & "; failed " & failed & "; not wired " & unwired
    If unwiredFns.Count > 0 Then
        summary = summary & " ("
        For i = 1 To unwiredFns.Count
            If i > 1 Then summary = summary & ", "
            summary = summary & unwiredFns.KeyAt(i)
        Next i
        summary = summary & ")"
    End If
    RunGolden = summary & vbLf & failures
End Function

' Runs a wired case for real and returns its raw result, or "!" & error message.
Private Function RunOne(ByVal fn As String, ByVal args As TMMap) As String
    Dim errMsg As String, v As Variant
    On Error GoTo Failed
    Dispatch fn, args, v, errMsg
    If errMsg <> "" Then
        RunOne = "!" & errMsg
    Else
        RunOne = EncRaw(v)
    End If
    Exit Function
Failed:
    RunOne = "!VBA error " & Err.Number & ": " & Err.Description
End Function
