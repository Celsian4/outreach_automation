Attribute VB_Name = "TM_RowPlan"
' Turn one Recipients row plus its template into a TMRowPlan or problems (templatemerge/rowplan.py).
' Nothing here touches Outlook or the disk, apart from checking that attachment files exist.
Option Explicit

Public Const MAX_FILE_NAME As Long = 120

' ---------------------------------------------------------------- small helpers

Public Function IsReserved(ByVal key As String) As Boolean
    Select Case key
    Case "to", "cc", "bcc", "subject", "template", "attachments", "font"
        IsReserved = True
    End Select
End Function

Private Function ReservedDisplay(ByVal key As String) As String
    Select Case key
    Case "to": ReservedDisplay = "To"
    Case "cc": ReservedDisplay = "CC"
    Case "bcc": ReservedDisplay = "BCC"
    Case "subject": ReservedDisplay = "Subject"
    Case "template": ReservedDisplay = "Template"
    Case "attachments": ReservedDisplay = "Attachments"
    Case "font": ReservedDisplay = "Font"
    End Select
End Function

Public Function NewProblem(ByVal level As String, ByVal message As String, Optional ByVal row As Variant) As TMProblem
    Dim p As New TMProblem
    p.Level = level
    p.Message = message
    If IsMissing(row) Then
        p.Row = Empty
    Else
        p.Row = row
    End If
    Set NewProblem = p
End Function

' Set-like TMMap of a collection's strings.
Private Function SetOf(ByVal c As Collection) As TMMap
    Dim m As New TMMap, item As Variant
    For Each item In c
        m.Add CStr(item), True
    Next item
    Set SetOf = m
End Function

Private Function SortedKeys(ByVal m As TMMap) As Collection
    Set SortedKeys = TM_Util.SortedList(m.Keys())
End Function

Private Function AddAll(ByVal target As Collection, ByVal more As Collection) As Collection
    Dim item As Variant
    For Each item In more
        target.Add item
    Next item
    Set AddAll = target
End Function

' Field key -> spelling as written, subject first, then HTML (rowplan._template_fields).
Private Function TemplateFields(ByVal info As TMTemplateInfo) As TMMap
    Dim spellings As TMMap, html As TMMap, k As Variant
    Set spellings = TM_Merge.FieldSpellings(info.Subject, False)
    Set html = TM_Merge.FieldSpellings(info.Html, True)
    For Each k In html.Keys()
        If Not spellings.Exists(CStr(k)) Then spellings.Add CStr(k), html.Item(CStr(k))
    Next k
    Set TemplateFields = spellings
End Function

' Python's ", ".join(list).
Private Function CommaJoin(ByVal c As Collection) As String
    CommaJoin = TM_Util.JoinList(c, ", ")
End Function

' ---------------------------------------------------------------- template-level checks

' Problems with a template that stop the whole batch.
Public Function TemplateProblems(ByVal info As TMTemplateInfo, ByVal headers As Collection) As Collection
    Dim problems As New Collection, name As String, sections As TMMap, err As String, token As Variant
    Dim fields As TMMap, headerSet As TMMap, k As Variant, written As String, unclosed As TMMap
    Dim one As New TMMap, key As String
    name = TM_Util.PathName(info.Path)
    Set TemplateProblems = problems
    If Not info.IsHtml Then
        problems.Add NewProblem("error", name & " isn't in HTML format. Open it in Outlook, choose " & _
                                "Format Text > HTML, and save it again.")
        Exit Function
    End If
    Set sections = TM_Merge.FindSections(info.Html, err)
    If sections Is Nothing Then
        problems.Add NewProblem("error", name & ": " & err)
        Exit Function
    End If

    For Each token In AddAll(TM_Merge.SuspiciousMarkers(info.Subject, False), TM_Merge.SuspiciousMarkers(info.Html, True))
        problems.Add NewProblem("error", name & " contains " & token & ", which looks like a field or section marker " & _
            "but isn't one. Fields are written {Name}, section ends [/Name]; for literal braces type {{ and }}.")
    Next token

    Set fields = TemplateFields(info)
    Set headerSet = SetOf(headers)
    For Each k In fields.Keys()
        If Not headerSet.Exists(CStr(k)) Then
            written = fields.Item(CStr(k))
            problems.Add NewProblem("error", name & " uses " & written & ", but the Recipients tab has no " & _
                                    Mid$(written, 2, Len(written) - 2) & " column.")
        End If
    Next k
    For Each k In SortedKeys(sections)
        If fields.Exists(CStr(k)) Then
            written = fields.Item(CStr(k))
            problems.Add NewProblem("error", name & " uses " & Mid$(written, 2, Len(written) - 2) & _
                " as both a {field} and a [section]; give one of them another name.")
        End If
    Next k
    For Each k In SortedKeys(sections)
        If IsReserved(CStr(k)) Then
            problems.Add NewProblem("error", name & " has a [" & ReservedDisplay(CStr(k)) & "] section, but " & _
                ReservedDisplay(CStr(k)) & " is a reserved column; give the section another name.")
        End If
    Next k
    Set unclosed = TM_Merge.FindUnclosed(info.Html, err)
    If unclosed Is Nothing Then Set unclosed = New TMMap
    For Each k In SortedKeys(unclosed)
        key = CStr(k)
        Set one = New TMMap
        one.Add key, True
        written = TM_Merge.SectionMarkersLeft(info.Html, one).Item(1)
        written = Mid$(written, 2, Len(written) - 2)
        If headerSet.Exists(key) And Not IsReserved(key) Then
            problems.Add NewProblem("error", name & " has [" & written & "] with no matching [/" & written & _
                                    "] to end the section.")
        Else
            problems.Add NewProblem("warning", name & " has [" & written & "] with no [/" & written & _
                                    "], so it is left in the email as text.")
        End If
    Next k
End Function

' Warn about columns that no template in the batch uses (probably typos).
Public Function UnusedColumns(ByVal headers As Collection, ByVal infos As Collection, ByVal fileName As String) As Collection
    Dim used As New TMMap, info As Variant, ti As TMTemplateInfo, k As Variant, sections As TMMap, err As String
    Dim out As New Collection, h As Variant
    ' The contact book reads its own sheets back by these.
    used.Add "amicusid", True
    used.Add "personid", True
    For Each k In TM_Merge.FieldSpellings(fileName, False).Keys()
        used.Add CStr(k), True
    Next k
    For Each info In infos
        Set ti = info
        For Each k In TemplateFields(ti).Keys()
            used.Add CStr(k), True
        Next k
        Set sections = TM_Merge.FindSections(ti.Html, err)
        If Not sections Is Nothing Then
            For Each k In sections.Keys()
                used.Add CStr(k), True
            Next k
        End If
    Next info
    For Each h In headers
        If Not IsReserved(CStr(h)) And Not used.Exists(CStr(h)) Then
            out.Add NewProblem("warning", "Column """ & h & """ matches no field or section in the templates, so it is ignored.")
        End If
    Next h
    Set UnusedColumns = out
End Function

' ---------------------------------------------------------------- file names

Private Function IsWindowsReserved(ByVal stem As String) As Boolean
    Select Case stem
    Case "con", "prn", "aux", "nul", "com1", "com2", "com3", "com4", "com5", "com6", "com7", "com8", "com9", _
         "lpt1", "lpt2", "lpt3", "lpt4", "lpt5", "lpt6", "lpt7", "lpt8", "lpt9"
        IsWindowsReserved = True
    End Select
End Function

' A safe, unique file name (without extension) from pattern. The chosen name is added to taken
' (compared case-insensitively). An empty result is returned as "" and not added.
Public Function MakeFileName(ByVal pattern As String, ByVal values As TMMap, ByVal taken As TMMap, _
                             ByRef warning As TMProblem) As String
    Dim name As String, sb As New TMSb, i As Long, ch As String, c As Long, n As Long, newName As String, dot As Long
    Set warning = Nothing
    name = TM_Merge.FillFields(pattern, values, False)
    For i = 1 To Len(name)
        ch = Mid$(name, i, 1)
        c = TM_Util.CodeOf(ch)
        If c < 32 Or InStr("<>:""/\|?*", ch) > 0 Then
            sb.Add "_"
        Else
            sb.Add ch
        End If
    Next i
    name = TM_Util.CollapseSpace(sb.Text())
    name = TM_Util.RStripChars(TM_Util.LeftCodePoints(name, MAX_FILE_NAME), " .")
    If Len(name) = 0 Then Exit Function
    dot = InStr(name, ".")
    If dot > 0 Then
        If IsWindowsReserved(TM_Util.Casefold(Left$(name, dot - 1))) Then name = name & "_"
    ElseIf IsWindowsReserved(TM_Util.Casefold(name)) Then
        name = name & "_"
    End If
    If taken.Exists(TM_Util.Casefold(name)) Then
        n = 2
        Do While taken.Exists(TM_Util.Casefold(name & " (" & n & ")"))
            n = n + 1
        Loop
        newName = name & " (" & n & ")"
        Set warning = NewProblem("warning", "File name """ & name & """ used twice; saved as """ & newName & """.")
        name = newName
    End If
    taken.Add TM_Util.Casefold(name), True
    MakeFileName = name
End Function

' Markers still present after merging (a last safety net).
Public Function LeftoverMarkers(ByVal subject As String, ByVal html As String, ByVal sections As TMMap) As Collection
    Dim left As New Collection, k As Variant, m As TMMap, w As String
    Set m = TM_Merge.FieldSpellings(subject, False)
    For Each k In m.Keys()
        left.Add m.Item(CStr(k))
    Next k
    Set m = TM_Merge.FieldSpellings(html, True)
    For Each k In m.Keys()
        w = m.Item(CStr(k))
        If Not TM_Util.ListContains(left, w) Then left.Add w
    Next k
    Set LeftoverMarkers = AddAll(left, TM_Merge.SectionMarkersLeft(html, sections))
End Function

' ---------------------------------------------------------------- one row

Private Function ListOverride(ByVal row As TMRow, ByVal key As String, ByVal standard As Collection, _
                              ByVal allowNone As Boolean, ByVal errors As Collection) As Collection
    Dim msg As String, out As Collection
    Set out = TM_Overrides.ApplyList(standard, row.Values.GetText(key), True, allowNone, msg)
    If Len(msg) > 0 Then errors.Add ReservedDisplay(key) & ": " & msg & "."
    Set ListOverride = out
End Function

' Work out one email. Returns Nothing (with error problems) when the row can't be built; warnings
' for a built row are added to problems too.
Public Function PlanRow(ByVal batch As TMBatch, ByVal row As TMRow, ByVal info As TMTemplateInfo, _
                        ByVal taken As TMMap, ByVal batchSections As TMMap, ByRef problems As Collection) As TMRowPlan
    Dim errors As New Collection, warnings As New Collection, folder As String, k As Variant, key As String
    Dim fontErr As String, isNone As Boolean, rowFont As String, font As String
    Dim toL As Collection, ccL As Collection, bccL As Collection, attachments As New Collection, item As Variant
    Dim path As String, sections As TMMap, err As String, cells As New TMMap, html As String
    Dim subjectSource As String, pattern As String, used As TMMap, more As TMMap, templateNames As TMMap
    Dim linkValue As String
    Dim values As New TMMap, missing As New Collection, blank As New Collection, subject As String
    Dim nearMisses As Collection, leftOver As Collection, fileName As String, warning As TMProblem
    Dim plan As TMRowPlan, edit As TMRecipientEdit, text As String, kinds As Variant, i As Long
    Dim attachmentsCell As String, m As Variant, stdAttachments As Collection

    Set problems = New Collection
    For Each k In row.CellErrors.Keys()
        errors.Add "Column """ & k & """ shows the Excel error " & row.CellErrors.Item(CStr(k)) & _
                   "; fix the formula or the cell."
    Next k
    folder = TM_Util.PathParent(batch.Workbook)

    rowFont = TM_Fonts.ParseFont(row.Values.GetText("font"), isNone, fontErr)
    If Len(fontErr) > 0 Then
        errors.Add "Font: " & fontErr & "."
        isNone = True
    End If
    If isNone Then font = batch.Settings.Font Else font = rowFont

    Set toL = ListOverride(row, "to", info.ToList, False, errors)
    If toL.Count = 0 And errors.Count = 0 Then
        errors.Add "To is empty: give this row a To address (the template has none)."
    End If
    Set ccL = ListOverride(row, "cc", info.CcList, True, errors)
    Set bccL = ListOverride(row, "bcc", info.BccList, True, errors)

    Set stdAttachments = TM_Util.CopyList(batch.Attachments)
    For Each item In ListOverride(row, "attachments", stdAttachments, True, errors)
        path = TM_Util.ResolvePath(folder, CStr(item))
        If Not TM_Util.ListContains(attachments, path) Then attachments.Add path
    Next item
    For Each item In attachments
        If Not TM_Util.FileExists(CStr(item)) Then errors.Add "Attachment not found: " & item
    Next item

    ' Sections first: override text may itself contain {Fields}.
    Set sections = TM_Merge.FindSections(info.Html, err)
    If sections Is Nothing Then Set sections = New TMMap
    For Each k In sections.Keys()
        cells.Add CStr(k), row.Values.GetText(CStr(k))
    Next k
    html = TM_Merge.ApplySections(info.Html, cells, err)
    subjectSource = TM_Util.CollapseSpace(row.Values.GetText("subject"))
    If Len(subjectSource) = 0 Then subjectSource = info.Subject
    pattern = batch.Settings.FileName

    Set used = TM_Merge.FieldSpellings(subjectSource, False)
    For i = 1 To 2
        If i = 1 Then
            Set more = TM_Merge.FieldSpellings(html, True)
        Else
            Set more = TM_Merge.FieldSpellings(pattern, False)
        End If
        For Each k In more.Keys()
            If Not used.Exists(CStr(k)) Then used.Add CStr(k), more.Item(CStr(k))
        Next k
    Next i

    ' Tailored text for a section this row's template doesn't have would be lost.
    Set templateNames = New TMMap
    For Each k In sections.Keys()
        templateNames.Add CStr(k), True
    Next k
    For Each k In TemplateFields(info).Keys()
        templateNames.Add CStr(k), True
    Next k
    For Each k In used.Keys()
        templateNames.Add CStr(k), True
    Next k
    For Each k In batch.Headers
        key = CStr(k)
        If batchSections.Exists(key) And Not templateNames.Exists(key) Then
            If Len(TM_Util.StripPy(row.Values.GetText(key))) > 0 Then
                errors.Add "Column """ & key & """ has tailored text, but " & TM_Util.PathName(info.Path) & _
                           " has no [" & key & "] section, so it would be lost."
            End If
        End If
    Next k

    For Each k In row.Values.Keys()
        values.Add CStr(k), row.Values.Item(CStr(k))
    Next k
    values.Add "to", TM_Util.JoinList(toL, "; ")
    values.Add "cc", TM_Util.JoinList(ccL, "; ")
    values.Add "bcc", TM_Util.JoinList(bccL, "; ")

    For Each k In used.Keys()
        key = CStr(k)
        If Not values.Exists(key) Then
            missing.Add used.Item(key)
        ElseIf Len(TM_Util.StripPy(values.Item(key))) = 0 And Not (key = "to" And toL.Count = 0) Then
            blank.Add used.Item(key)
        End If
    Next k
    If missing.Count > 0 Then errors.Add CommaJoin(missing) & " has no matching column on the Recipients tab."
    If blank.Count > 0 And batch.Settings.BlankFields = "skip row" Then
        errors.Add "Blank value for " & CommaJoin(blank) & " (set Blank fields to allow to build it anyway)."
    End If

    ' A value that is a whole link address goes into the email as it is: it must be one.
    Set more = TM_Merge.LinkAddressFields(html)
    For Each k In more.Keys()
        key = CStr(k)
        linkValue = ""
        If values.Exists(key) Then linkValue = TM_Util.StripPy(CStr(values.Item(key)))
        If Len(linkValue) > 0 And LCase$(Left$(linkValue, 7)) <> "http://" And _
           LCase$(Left$(linkValue, 8)) <> "https://" And LCase$(Left$(linkValue, 7)) <> "mailto:" Then
            errors.Add more.Item(key) & " is a link address in " & TM_Util.PathName(info.Path) & _
                       ", so its value must start with http://, https:// or mailto: (this row has """ & _
                       linkValue & """)."
        End If
    Next k

    If errors.Count > 0 Then
        For Each m In errors
            problems.Add NewProblem("error", CStr(m), row.Number)
        Next m
        Exit Function
    End If

    html = TM_Merge.FillFields(html, values, True)
    subject = TM_Util.CollapseSpace(TM_Merge.FillFields(subjectSource, values, False))

    Set nearMisses = AddAll(TM_Merge.SuspiciousMarkers(subjectSource, False), TM_Merge.SuspiciousMarkers(html, True))
    If nearMisses.Count > 0 Then
        problems.Add NewProblem("error", CommaJoin(nearMisses) & " looks like a field or section marker but isn't one.", _
                                row.Number)
        Exit Function
    End If

    ' A subject with literal {{braces}} legitimately keeps braces after filling.
    If InStr(subjectSource, "{{") > 0 Or InStr(subjectSource, "}}") > 0 Then
        Set leftOver = LeftoverMarkers("", html, sections)
    Else
        Set leftOver = LeftoverMarkers(subject, html, sections)
    End If
    If leftOver.Count > 0 Then
        problems.Add NewProblem("error", "Leftover marker " & CommaJoin(leftOver) & " after merging.", row.Number)
        Exit Function
    End If

    html = TM_Fonts.ApplyFont(html, font)   ' after every check: only markup changes, never text
    fileName = MakeFileName(pattern, values, taken, warning)
    If Len(fileName) = 0 Then fileName = MakeFileName("Row " & row.Number, New TMMap, taken, warning)
    If Not warning Is Nothing Then problems.Add NewProblem(warning.Level, warning.Message, row.Number)

    Set plan = New TMRowPlan
    plan.Row = row.Number
    plan.Template = info.Path
    Set plan.ToList = toL
    Set plan.CcList = ccL
    Set plan.BccList = bccL
    plan.Subject = subject
    plan.Html = html
    Set plan.Attachments = attachments
    plan.FileName = fileName
    kinds = Array("to", "cc", "bcc")
    For i = 0 To 2
        key = kinds(i)
        text = TM_Util.StripPy(row.Values.GetText(key))
        If Left$(text, 1) = "+" Then
            Set edit = New TMRecipientEdit
            edit.Mode = "add"
            Set edit.Addresses = TM_Overrides.SplitList(Mid$(text, 2))
            plan.RecipientEdits.Add key, edit
        ElseIf Len(text) > 0 Then
            Set edit = New TMRecipientEdit
            edit.Mode = "replace"
            Select Case key
            Case "to": Set edit.Addresses = TM_Util.CopyList(toL)
            Case "cc": Set edit.Addresses = TM_Util.CopyList(ccL)
            Case Else: Set edit.Addresses = TM_Util.CopyList(bccL)
            End Select
            plan.RecipientEdits.Add key, edit
        End If
    Next i
    attachmentsCell = TM_Util.StripPy(row.Values.GetText("attachments"))
    plan.DropTemplateAttachments = (Len(attachmentsCell) > 0 And Left$(attachmentsCell, 1) <> "+")
    Set PlanRow = plan
End Function
