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
    Err.Raise 5, "TM_Tests", "can't encode " & TypeName(v)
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
    Case Else
        mNotWired = True
    End Select
End Sub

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
