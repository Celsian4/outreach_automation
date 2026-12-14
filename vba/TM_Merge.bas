Attribute VB_Name = "TM_Merge"
' Fill {Field} placeholders and [Section] blocks in a template (merge.py).
'
' Outlook's HTML is messy: spell-check wraps unknown words in <span class=SpellE>, so
' {FirstName} often arrives as {<span class=SpellE>FirstName</span>}. Every search runs
' on the visible text of the HTML (tags removed), and each match is mapped back to the
' HTML. When a match is replaced, tags inside it are kept right after the new text.
' Hand-written scanners stand in for the Python regular expressions (VBA's RegExp has
' no lookbehind); each scanner's comment gives the pattern it implements.
Option Explicit

Private Const KIND_PLAIN As Long = 0
Private Const KIND_COMMENT As Long = 1
Private Const KIND_BLOCK As Long = 2   ' <style> or <script> with its body

' ---------------------------------------------------------------- tags

' TAG_RE = <!--.*?-->|<(style|script)\b[^>]*>.*?</\1\s*>|<[^>]*>   (DOTALL, IGNORECASE)
' At position p: the position just after the tag, or 0 when no tag starts there.
' lhtml is LCase$(html).
Private Function TagEnd(ByVal html As String, ByVal lhtml As String, ByVal p As Long, ByRef kind As Long) As Long
    Dim q As Long, r As Long, c As Long, e As Long, i As Long, nm As String, nx As String
    If Mid$(html, p, 1) <> "<" Then Exit Function
    If Mid$(html, p, 4) = "<!--" Then
        q = InStr(p + 4, html, "-->")
        If q > 0 Then
            kind = KIND_COMMENT
            TagEnd = q + 3
            Exit Function
        End If
    End If
    For i = 1 To 2
        If i = 1 Then nm = "style" Else nm = "script"
        If Mid$(lhtml, p + 1, Len(nm)) = nm Then
            nx = Mid$(html, p + 1 + Len(nm), 1)
            If nx = "" Or Not TM_Util.IsWordChar(nx) Then
                q = InStr(p + 1 + Len(nm), html, ">")
                If q > 0 Then
                    r = q + 1
                    Do
                        c = InStr(r, lhtml, "</" & nm)
                        If c = 0 Then Exit Do
                        e = c + 2 + Len(nm)
                        Do While e <= Len(html)
                            If Not TM_Util.IsSpace(Mid$(html, e, 1)) Then Exit Do
                            e = e + 1
                        Loop
                        If Mid$(html, e, 1) = ">" Then
                            kind = KIND_BLOCK
                            TagEnd = e + 1
                            Exit Function
                        End If
                        r = c + 1
                    Loop
                End If
            End If
        End If
    Next i
    q = InStr(p + 1, html, ">")
    If q > 0 Then
        kind = KIND_PLAIN
        TagEnd = q + 1
    End If
End Function

' Text of html with tags removed; idx(i) is the html position of visible character i
' (both 1-based).
Public Function VisibleText(ByVal html As String, ByRef idx() As Long) As String
    Dim lh As String, n As Long, p As Long, q As Long, e As Long, k As Long, kind As Long
    Dim count As Long, sb As New TMSb
    lh = LCase$(html)
    n = Len(html)
    ReDim idx(1 To n + 1)
    p = 1
    Do While p <= n
        q = InStr(p, html, "<")
        If q = 0 Then q = n + 1
        If q > p Then
            sb.Add Mid$(html, p, q - p)
            For k = p To q - 1
                count = count + 1
                idx(count) = k
            Next k
            p = q
        End If
        If p > n Then Exit Do
        e = TagEnd(html, lh, p, kind)
        If e > 0 Then
            p = e
        Else
            sb.Add "<"
            count = count + 1
            idx(count) = p
            p = p + 1
        End If
    Loop
    VisibleText = sb.Text
End Function

' All tags (and hidden blocks) inside an HTML fragment, in order.
Public Function TagsIn(ByVal fragment As String) As String
    Dim lh As String, p As Long, e As Long, kind As Long, sb As New TMSb
    lh = LCase$(fragment)
    p = InStr(1, fragment, "<")
    Do While p > 0
        e = TagEnd(fragment, lh, p, kind)
        If e > 0 Then
            sb.Add Mid$(fragment, p, e - p)
            p = InStr(e, fragment, "<")
        Else
            p = InStr(p + 1, fragment, "<")
        End If
    Loop
    TagsIn = sb.Text
End Function

' Replaces visible-text spans with new HTML, keeping the tags found inside them.
' spans: Collection of Array(start, endExclusive, replacement) in visible positions,
' ascending and not overlapping.
Public Function ReplaceSpans(ByVal html As String, ByRef idx() As Long, ByVal spans As Collection) As String
    Dim sb As New TMSb, pos As Long, span As Variant, hStart As Long, hEnd As Long
    pos = 1
    For Each span In spans
        hStart = idx(span(0))
        hEnd = idx(span(1) - 1) + 1
        sb.Add Mid$(html, pos, hStart - pos)
        sb.Add span(2)
        sb.Add TagsIn(Mid$(html, hStart, hEnd - hStart))
        pos = hEnd
    Next span
    sb.Add Mid$(html, pos)
    ReplaceSpans = sb.Text
End Function

' ---------------------------------------------------------------- field tokens

' (?:\s|&nbsp;)* from q
Private Function SkipGaps(ByVal s As String, ByVal q As Long) As Long
    Do While q <= Len(s)
        If TM_Util.IsSpace(Mid$(s, q, 1)) Then
            q = q + 1
        ElseIf Mid$(s, q, 6) = "&nbsp;" Then
            q = q + 6
        Else
            Exit Do
        End If
    Loop
    SkipGaps = q
End Function

Private Function SkipName(ByVal s As String, ByVal q As Long) As Long
    Do While q <= Len(s)
        If Not TM_Util.IsNameChar(Mid$(s, q, 1)) Then Exit Do
        q = q + 1
    Loop
    SkipName = q
End Function

' _FIELD_TOKEN = \{\{|\}\}|\{GAP*(NAME(?:GAP+NAME)*)GAP*\}  at p.
' Returns the token length (0 = none); name = group 1 ("" for {{ and }}).
Private Function MatchFieldToken(ByVal s As String, ByVal p As Long, ByRef name As String) As Long
    Dim q As Long, g As Long, nameStart As Long, nameEnd As Long
    name = ""
    If Mid$(s, p, 2) = "{{" Or Mid$(s, p, 2) = "}}" Then
        MatchFieldToken = 2
        Exit Function
    End If
    If Mid$(s, p, 1) <> "{" Then Exit Function
    q = SkipGaps(s, p + 1)
    If Not TM_Util.IsNameChar(Mid$(s, q, 1)) Then Exit Function
    nameStart = q
    q = SkipName(s, q)
    nameEnd = q
    Do
        g = SkipGaps(s, q)
        If g > q And TM_Util.IsNameChar(Mid$(s, g, 1)) Then
            q = SkipName(s, g)
            nameEnd = q
        Else
            Exit Do
        End If
    Loop
    g = SkipGaps(s, q)
    If Mid$(s, g, 1) <> "}" Then Exit Function
    name = Mid$(s, nameStart, nameEnd - nameStart)
    MatchFieldToken = g - p + 1
End Function

' Normalised field name; {First Name} and {FirstName} are the same field.
Public Function FieldKey(ByVal name As String) As String
    FieldKey = TM_Util.NormaliseName(Replace(name, "&nbsp;", " "))
End Function

' The visible text to search: tags removed for HTML.
Private Function SearchText(ByVal text As String, ByVal isHtml As Boolean) As String
    Dim idx() As Long
    If isHtml Then SearchText = VisibleText(text, idx) Else SearchText = text
End Function

' Normalised names of every {Field} in a subject or HTML body (keys of the map).
Public Function FindFields(ByVal text As String, ByVal isHtml As Boolean) As TMMap
    Dim out As TMMap, k As Variant, attrs As TMMap
    Set out = FieldSpellings(text, isHtml)
    Set FindFields = out
End Function

' Each field's normalised name -> how it is first written, e.g. {FirstName}.
Public Function FieldSpellings(ByVal text As String, ByVal isHtml As Boolean) As TMMap
    Dim out As New TMMap, s As String, p As Long, n As Long, name As String, key As String
    Dim attrs As TMMap, i As Long
    s = SearchText(text, isHtml)
    p = InStr(1, s, "{")
    Do While p > 0
        n = MatchFieldToken(s, p, name)
        If n > 0 Then
            If name <> "" Then
                key = FieldKey(name)
                If Not out.Exists(key) Then out.Add key, Mid$(s, p, n)
            End If
            p = p + n
        Else
            p = p + 1
        End If
        p = NextBrace(s, p)
    Loop
    If isHtml Then
        Set attrs = AttributeFields(text)
        For i = 1 To attrs.Count
            key = attrs.KeyAt(i)
            If Not out.Exists(key) Then out.Add key, attrs.Item(key)
        Next i
    End If
    Set FieldSpellings = out
End Function

' Next position at or after p holding "{" or "}" (0 = none).
Private Function NextBrace(ByVal s As String, ByVal p As Long) As Long
    Dim a As Long, b As Long
    If p > Len(s) Then Exit Function
    a = InStr(p, s, "{")
    b = InStr(p, s, "}")
    If a = 0 Then
        NextBrace = b
    ElseIf b = 0 Then
        NextBrace = a
    ElseIf a < b Then
        NextBrace = a
    Else
        NextBrace = b
    End If
End Function

' Replace {Field} with values(normalised name). Names missing from values are left
' as they are. {{ and }} become literal braces (HTML entities in HTML, so they can't be
' mistaken for a leftover marker later).
Public Function FillFields(ByVal text As String, ByVal values As TMMap, ByVal isHtml As Boolean) As String
    Dim s As String, idx() As Long, spans As New Collection, p As Long, n As Long
    Dim name As String, key As String, newText As String, token As String
    Dim sb As TMSb, pos As Long, span As Variant
    If isHtml Then s = VisibleText(text, idx) Else s = text
    p = NextBrace(s, 1)
    Do While p > 0
        n = MatchFieldToken(s, p, name)
        If n > 0 Then
            token = Mid$(s, p, n)
            If token = "{{" Then
                If isHtml Then
                    newText = "&#123;"
                Else
                    newText = "{"
                End If
                spans.Add Array(p, p + n, newText)
            ElseIf token = "}}" Then
                If isHtml Then
                    newText = "&#125;"
                Else
                    newText = "}"
                End If
                spans.Add Array(p, p + n, newText)
            Else
                key = FieldKey(name)
                If values.Exists(key) Then
                    If isHtml Then
                        spans.Add Array(p, p + n, EscapeValue(CStr(values.Item(key))))
                    Else
                        spans.Add Array(p, p + n, CStr(values.Item(key)))
                    End If
                End If
            End If
            p = p + n
        Else
            p = p + 1
        End If
        p = NextBrace(s, p)
    Loop
    If Not isHtml Then
        Set sb = New TMSb
        pos = 1
        For Each span In spans
            sb.Add Mid$(text, pos, span(0) - pos)
            sb.Add span(2)
            pos = span(1)
        Next span
        sb.Add Mid$(text, pos)
        FillFields = sb.Text
        Exit Function
    End If
    FillFields = FillAttributes(ReplaceSpans(text, idx, spans), values)
End Function

' A field value as HTML that can never be read as markup or a marker.
Public Function EscapeValue(ByVal value As String) As String
    Dim e As String
    e = TM_CellText.HtmlEscape(value, False)
    e = Replace(e, "{", "&#123;")
    e = Replace(e, "}", "&#125;")
    e = Replace(e, "[", "&#91;")
    e = Replace(e, "]", "&#93;")
    e = Replace(e, vbCr & vbLf, vbLf)
    EscapeValue = Replace(e, vbLf, "<br>")
End Function

' urllib.parse.quote(value, safe=""): UTF-8, everything but A-Za-z0-9_.-~ percent-encoded.
Public Function UrlQuote(ByVal value As String) As String
    Dim b As Variant, i As Long, c As Long, sb As New TMSb
    If Len(value) = 0 Then Exit Function
    b = TM_Util.Utf8Bytes(value)
    For i = LBound(b) To UBound(b)
        c = b(i)
        If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Or c = 95 Or c = 46 Or c = 45 Or c = 126 Then
            sb.Add Chr$(c)
        Else
            sb.Add "%" & Right$("0" & Hex$(c), 2)
        End If
    Next i
    UrlQuote = sb.Text
End Function

' ---------------------------------------------------------------- fields in attributes

' _ATTRIBUTE = ([A-Za-z_:][\w:.-]*)(\s*=\s*)("[^"]*"|'[^']*'|[^\s"'>]+)  at p of tag.
Private Function MatchAttribute(ByVal tag As String, ByVal p As Long, ByRef aName As String, _
                                ByRef eq As String, ByRef raw As String) As Long
    Dim c As String, q As Long, e As Long, closeAt As Long, r As Long
    c = Mid$(tag, p, 1)
    If c = "" Then Exit Function
    If Not ((c >= "A" And c <= "Z") Or (c >= "a" And c <= "z") Or c = "_" Or c = ":") Then Exit Function
    q = p + 1
    Do While q <= Len(tag)
        c = Mid$(tag, q, 1)
        If Not (TM_Util.IsWordChar(c) Or c = ":" Or c = "." Or c = "-") Then Exit Do
        q = q + 1
    Loop
    e = q
    Do While e <= Len(tag)
        If Not TM_Util.IsSpace(Mid$(tag, e, 1)) Then Exit Do
        e = e + 1
    Loop
    If Mid$(tag, e, 1) <> "=" Then Exit Function
    e = e + 1
    Do While e <= Len(tag)
        If Not TM_Util.IsSpace(Mid$(tag, e, 1)) Then Exit Do
        e = e + 1
    Loop
    c = Mid$(tag, e, 1)
    If c = """" Or c = "'" Then
        closeAt = InStr(e + 1, tag, c)
        If closeAt = 0 Then Exit Function
        r = closeAt + 1
    ElseIf c = "" Or c = ">" Or TM_Util.IsSpace(c) Then
        Exit Function
    Else
        r = e
        Do While r <= Len(tag)
            c = Mid$(tag, r, 1)
            If c = """" Or c = "'" Or c = ">" Or TM_Util.IsSpace(c) Then Exit Do
            r = r + 1
        Loop
    End If
    aName = Mid$(tag, p, q - p)
    eq = Mid$(tag, q, e - q)
    raw = Mid$(tag, e, r - e)
    MatchAttribute = r - p
End Function

' Where to try the next attribute after none matched at p: when p holds a name start,
' every later start inside the same [\w:.-] run reaches the same end and fails the same way.
Private Function SkipFailedName(ByVal tag As String, ByVal p As Long) As Long
    Dim c As String, q As Long
    c = Mid$(tag, p, 1)
    If Not ((c >= "A" And c <= "Z") Or (c >= "a" And c <= "z") Or c = "_" Or c = ":") Then
        SkipFailedName = p + 1
        Exit Function
    End If
    q = p
    Do While q <= Len(tag)
        c = Mid$(tag, q, 1)
        If Not (TM_Util.IsWordChar(c) Or c = ":" Or c = "." Or c = "-") Then Exit Do
        q = q + 1
    Loop
    If q = p Then q = p + 1
    SkipFailedName = q
End Function

' _ATTRIBUTE_FIELD = \{([A-Za-z0-9_]+)\}|%7b([A-Za-z0-9_]+)%7d  (IGNORECASE) at p.
Private Function MatchAttributeField(ByVal raw As String, ByVal p As Long, ByRef name As String) As Long
    Dim q As Long
    If Mid$(raw, p, 1) = "{" Then
        q = SkipName(raw, p + 1)
        If q > p + 1 And Mid$(raw, q, 1) = "}" Then
            name = Mid$(raw, p + 1, q - p - 1)
            MatchAttributeField = q - p + 1
        End If
    ElseIf LCase$(Mid$(raw, p, 3)) = "%7b" Then
        q = SkipName(raw, p + 3)
        If q > p + 3 And LCase$(Mid$(raw, q, 3)) = "%7d" Then
            name = Mid$(raw, p + 3, q - p - 3)
            MatchAttributeField = q - p + 3
        End If
    End If
End Function

' Ordinary tags (not comments, conditional markup, <style> or <script> blocks):
' Collection of Array(start, endExclusive).
Private Function PlainTags(ByVal html As String) As Collection
    Dim out As New Collection, lh As String, p As Long, e As Long, kind As Long
    lh = LCase$(html)
    p = InStr(1, html, "<")
    Do While p > 0
        e = TagEnd(html, lh, p, kind)
        If e > 0 Then
            If kind = KIND_PLAIN And Mid$(html, p, 2) <> "<!" Then out.Add Array(p, e)
            p = InStr(e, html, "<")
        Else
            p = InStr(p + 1, html, "<")
        End If
    Loop
    Set PlainTags = out
End Function

' Fields written inside tag attributes, e.g. a link href: name -> as written.
Public Function AttributeFields(ByVal html As String) As TMMap
    Dim out As New TMMap, t As Variant, tag As String, p As Long, n As Long, q As Long, m As Long
    Dim aName As String, eq As String, raw As String, name As String, key As String
    For Each t In PlainTags(html)
        tag = Mid$(html, t(0), t(1) - t(0))
        p = 1
        ' A tag without "{" or "%7" can't hold a field.
        If InStr(tag, "{") = 0 And InStr(LCase$(tag), "%7") = 0 Then p = Len(tag) + 1
        Do While p <= Len(tag)
            n = MatchAttribute(tag, p, aName, eq, raw)
            If n > 0 Then
                q = 1
                Do While q <= Len(raw)
                    m = MatchAttributeField(raw, q, name)
                    If m > 0 Then
                        key = TM_Util.NormaliseName(name)
                        If Not out.Exists(key) Then out.Add key, "{" & name & "}"
                        q = q + m
                    Else
                        q = q + 1
                    End If
                Loop
                p = p + n
            Else
                p = SkipFailedName(tag, p)
            End If
        Loop
    Next t
    Set AttributeFields = out
End Function

' Fill fields inside attributes; link addresses get URL-encoded values.
Private Function FillAttributes(ByVal html As String, ByVal values As TMMap) As String
    Dim sb As New TMSb, pos As Long, t As Variant, tag As String
    pos = 1
    For Each t In PlainTags(html)
        tag = Mid$(html, t(0), t(1) - t(0))
        If InStr(tag, "{") > 0 Or InStr(LCase$(tag), "%7") > 0 Then
            sb.Add Mid$(html, pos, t(0) - pos)
            sb.Add FillTagAttributes(tag, values)
            pos = t(1)
        End If
    Next t
    sb.Add Mid$(html, pos)
    FillAttributes = sb.Text
End Function

Private Function FillTagAttributes(ByVal tag As String, ByVal values As TMMap) As String
    Dim sb As New TMSb, p As Long, n As Long, aName As String, eq As String, raw As String
    Dim isUrl As Boolean, ln As String
    p = 1
    Do While p <= Len(tag)
        n = MatchAttribute(tag, p, aName, eq, raw)
        If n > 0 Then
            ln = LCase$(aName)
            isUrl = (ln = "href" Or ln = "src" Or ln = "action" Or ln = "background")
            sb.Add aName & eq & FillRaw(raw, values, isUrl)
            p = p + n
        Else
            n = SkipFailedName(tag, p)
            sb.Add Mid$(tag, p, n - p)
            p = n
        End If
    Loop
    FillTagAttributes = sb.Text
End Function

Private Function FillRaw(ByVal raw As String, ByVal values As TMMap, ByVal isUrl As Boolean) As String
    Dim sb As New TMSb, q As Long, m As Long, name As String, key As String, v As String
    q = 1
    Do While q <= Len(raw)
        m = MatchAttributeField(raw, q, name)
        If m > 0 Then
            key = TM_Util.NormaliseName(name)
            If values.Exists(key) Then
                v = CStr(values.Item(key))
                If isUrl Then v = UrlQuote(v)
                sb.Add TM_CellText.HtmlEscape(v, True)
            Else
                sb.Add Mid$(raw, q, m)
            End If
            q = q + m
        Else
            sb.Add Mid$(raw, q, 1)
            q = q + 1
        End If
    Loop
    FillRaw = sb.Text
End Function

' ---------------------------------------------------------------- near-miss markers

' _SUSPECT_FIELD = (?<!\{)\{(?!\{)[^{}\n]{1,40}(?<!\})\}(?!\})  at p.
Private Function MatchSuspectField(ByVal s As String, ByVal p As Long) As Long
    Dim q As Long, c As String
    If Mid$(s, p, 1) <> "{" Then Exit Function
    If p > 1 Then
        If Mid$(s, p - 1, 1) = "{" Then Exit Function
    End If
    If Mid$(s, p + 1, 1) = "{" Then Exit Function
    q = p + 1
    Do While q <= Len(s)
        c = Mid$(s, q, 1)
        If c = "{" Or c = "}" Or c = vbLf Then Exit Do
        q = q + 1
    Loop
    If q - p - 1 < 1 Or q - p - 1 > 40 Then Exit Function
    If Mid$(s, q, 1) <> "}" Then Exit Function
    If Mid$(s, q + 1, 1) = "}" Then Exit Function
    MatchSuspectField = q - p + 1
End Function

' _SUSPECT_CLOSER = \[GAP*[/\\][^\[\]\n]{0,40}\]  at p.
Private Function MatchSuspectCloser(ByVal s As String, ByVal p As Long) As Long
    Dim q As Long, r As Long, c As String
    If Mid$(s, p, 1) <> "[" Then Exit Function
    q = SkipGaps(s, p + 1)
    c = Mid$(s, q, 1)
    If c <> "/" And c <> "\" Then Exit Function
    r = q + 1
    Do While r <= Len(s)
        c = Mid$(s, r, 1)
        If c = "[" Or c = "]" Or c = vbLf Then Exit Do
        r = r + 1
    Loop
    If r - q - 1 > 40 Then Exit Function
    If Mid$(s, r, 1) <> "]" Then Exit Function
    MatchSuspectCloser = r - p + 1
End Function

' \[/[A-Za-z0-9_]+\]  as the whole token
Private Function IsValidCloser(ByVal token As String) As Boolean
    If Left$(token, 2) <> "[/" Or Right$(token, 1) <> "]" Or Len(token) < 4 Then Exit Function
    IsValidCloser = (SkipName(token, 3) = Len(token))
End Function

' Text that looks like a field or section marker but isn't valid, in order:
' e.g. {First-Name}, [\Intro] or [/ Intro].
Public Function SuspiciousMarkers(ByVal text As String, ByVal isHtml As Boolean) As Collection
    Dim s As String, p As Long, n As Long, token As String, name As String
    Dim fields As New Collection, closers As New Collection, out As New Collection
    Dim i As Long, j As Long
    s = SearchText(text, isHtml)
    p = InStr(1, s, "{")
    Do While p > 0
        n = MatchSuspectField(s, p)
        If n > 0 Then
            token = Mid$(s, p, n)
            If MatchFieldToken(token, 1, name) <> Len(token) Then fields.Add Array(p, token)
            p = InStr(p + n, s, "{")
        Else
            p = InStr(p + 1, s, "{")
        End If
    Loop
    p = InStr(1, s, "[")
    Do While p > 0
        n = MatchSuspectCloser(s, p)
        If n > 0 Then
            token = Mid$(s, p, n)
            If Not IsValidCloser(token) Then closers.Add Array(p, token)
            p = InStr(p + n, s, "[")
        Else
            p = InStr(p + 1, s, "[")
        End If
    Loop
    ' Merge the two position-ordered lists.
    i = 1
    j = 1
    Do While i <= fields.Count Or j <= closers.Count
        If j > closers.Count Then
            out.Add fields(i)(1)
            i = i + 1
        ElseIf i > fields.Count Then
            out.Add closers(j)(1)
            j = j + 1
        ElseIf fields(i)(0) < closers(j)(0) Then
            out.Add fields(i)(1)
            i = i + 1
        Else
            out.Add closers(j)(1)
            j = j + 1
        End If
    Loop
    Set SuspiciousMarkers = out
End Function
