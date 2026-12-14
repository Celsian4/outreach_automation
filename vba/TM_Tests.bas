Attribute VB_Name = "TM_Tests"
' Self-test: replays vba/tests/cases.txt (written by scripts/export_vba_cases.py from the
' Python engine) against the VBA modules, plus a few tests of VBA-only parts.
Option Explicit

Private mNotWired As Boolean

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
    Dim b As New TMBatch, st As TMMap
    b.Workbook = rec.Item("workbook")
    Set st = rec.Item("settings")
    b.Settings.FileName = st.Item("file_name")
    b.Settings.BlankFields = st.Item("blank_fields")
    b.Settings.Font = st.Item("font")
    Set b.Attachments = rec.Item("attachments")
    Set b.Headers = rec.Item("headers")
    Set BuildBatch = b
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
        Set r = TM_RowPlan.UnusedColumns(a.Item("headers"), BuildInfos(a.Item("infos")))
    Case "make_file_names"
        Set r = MakeFileNamesResult(a.Item("calls"))
    Case "leftover_markers"
        Set r = TM_RowPlan.LeftoverMarkers(a.Item("subject"), a.Item("html"), ListToSet(a.Item("sections")))
    Case "plan_row"
        Set r = PlanRowResult(a)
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

Private Sub Check(ByVal name As String, ByVal ok As Boolean, ByVal detail As String, _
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
