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

' How a field at position q of a link attribute's raw value is used: "address" when the value
' starts with it (href="{Website}": the cell holds the whole address), "mailto" right after
' mailto:, else "part".
Private Function LinkRole(ByVal raw As String, ByVal q As Long) As String
    Dim before As String
    before = Left$(raw, q - 1)
    If Left$(before, 1) = """" Or Left$(before, 1) = "'" Then before = Mid$(before, 2)
    If Len(before) = 0 Then
        LinkRole = "address"
    ElseIf LCase$(before) = "mailto:" Then
        LinkRole = "mailto"
    Else
        LinkRole = "part"
    End If
End Function

Private Function IsUrlAttribute(ByVal aName As String) As Boolean
    Dim ln As String
    ln = LCase$(aName)
    IsUrlAttribute = (ln = "href" Or ln = "src" Or ln = "action" Or ln = "background")
End Function

' Fields that are a whole link address, e.g. href="{Website}": name -> as written.
Public Function LinkAddressFields(ByVal html As String) As TMMap
    Dim out As New TMMap, t As Variant, tag As String, p As Long, n As Long, q As Long, m As Long
    Dim aName As String, eq As String, raw As String, name As String, key As String
    For Each t In PlainTags(html)
        tag = Mid$(html, t(0), t(1) - t(0))
        p = 1
        If InStr(tag, "{") = 0 And InStr(LCase$(tag), "%7") = 0 Then p = Len(tag) + 1
        Do While p <= Len(tag)
            n = MatchAttribute(tag, p, aName, eq, raw)
            If n > 0 Then
                q = 1
                Do While q <= Len(raw) And IsUrlAttribute(aName)
                    m = MatchAttributeField(raw, q, name)
                    If m > 0 Then
                        key = TM_Util.NormaliseName(name)
                        If LinkRole(raw, q) = "address" Then
                            If Not out.Exists(key) Then out.Add key, "{" & name & "}"
                        End If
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
    Set LinkAddressFields = out
End Function

' urllib.parse.quote(value, safe="@"): UrlQuote, but "@" stays.
Private Function UrlQuoteKeepAt(ByVal value As String) As String
    Dim parts() As String, i As Long
    If Len(value) = 0 Then Exit Function
    parts = Split(value, "@")
    For i = LBound(parts) To UBound(parts)
        parts(i) = UrlQuote(parts(i))
    Next i
    UrlQuoteKeepAt = Join(parts, "@")
End Function

' Fill fields inside attributes. In a link address a value is URL-encoded, except where the
' field is the whole address (the value goes in as it is) and right after mailto: ("@" is kept).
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
    p = 1
    Do While p <= Len(tag)
        n = MatchAttribute(tag, p, aName, eq, raw)
        If n > 0 Then
            sb.Add aName & eq & FillRaw(raw, values, IsUrlAttribute(aName))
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
                If isUrl Then
                    Select Case LinkRole(raw, q)
                    Case "mailto"
                        v = UrlQuoteKeepAt(v)
                    Case "part"
                        v = UrlQuote(v)
                    End Select
                End If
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

' ---------------------------------------------------------------- sections: [Name] ... [/Name]
' A marker is Array(start, endExclusive, closing, normalisedName, textAsWritten) in visible
' positions. A block is Array(openStart, openEnd, closeStart, closeEnd, lowerTag) in HTML
' positions (ends exclusive). A pair is Array(name, opener, closer, paragraphForm,
' startBlock, endBlock); a missing block is Empty.

' _MARKER = \[(/?)([A-Za-z0-9_]+)\]  at p: length (0 = none).
Private Function MatchMarker(ByVal s As String, ByVal p As Long, ByRef closing As Boolean, ByRef name As String) As Long
    Dim q As Long, r As Long
    If Mid$(s, p, 1) <> "[" Then Exit Function
    q = p + 1
    closing = (Mid$(s, q, 1) = "/")
    If closing Then q = q + 1
    r = SkipName(s, q)
    If r = q Or Mid$(s, r, 1) <> "]" Then Exit Function
    name = Mid$(s, q, r - q)
    MatchMarker = r - p + 1
End Function

' _BLOCK_TAG = <(/?)(p|div|li|h[1-6]|td|blockquote)\b[^>]*>  as the whole tag (IGNORECASE).
Private Function IsBlockTag(ByVal tag As String, ByRef closing As Boolean, ByRef name As String) As Boolean
    Dim q As Long, i As Long, nm As String, nx As String, names As Variant
    If Left$(tag, 1) <> "<" Or Right$(tag, 1) <> ">" Then Exit Function
    If InStr(2, tag, ">") < Len(tag) Then Exit Function
    q = 2
    closing = (Mid$(tag, q, 1) = "/")
    If closing Then q = q + 1
    names = Array("p", "div", "li", "h1", "h2", "h3", "h4", "h5", "h6", "td", "blockquote")
    For i = LBound(names) To UBound(names)
        nm = names(i)
        If LCase$(Mid$(tag, q, Len(nm))) = nm Then
            nx = Mid$(tag, q + Len(nm), 1)
            If Not TM_Util.IsWordChar(nx) Then
                name = nm
                IsBlockTag = True
                Exit Function
            End If
        End If
    Next i
End Function

' The innermost p/div/li/... element containing HTML position hpos, or Empty.
Private Function EnclosingBlock(ByVal html As String, ByVal lh As String, ByVal hpos As Long) As Variant
    Dim names() As String, starts() As Long, ends() As Long, sp As Long, i As Long
    Dim p As Long, e As Long, kind As Long, closing As Boolean, nm As String, depth As Long
    Dim oName As String, oStart As Long, oEnd As Long
    ReDim names(1 To 16)
    ReDim starts(1 To 16)
    ReDim ends(1 To 16)
    EnclosingBlock = Empty
    p = InStr(1, html, "<")
    Do While p > 0 And p < hpos
        e = TagEnd(html, lh, p, kind)
        If e > 0 Then
            If IsBlockTag(Mid$(html, p, e - p), closing, nm) Then
                If Not closing Then
                    sp = sp + 1
                    If sp > UBound(names) Then
                        ReDim Preserve names(1 To sp * 2)
                        ReDim Preserve starts(1 To sp * 2)
                        ReDim Preserve ends(1 To sp * 2)
                    End If
                    names(sp) = nm
                    starts(sp) = p
                    ends(sp) = e
                Else
                    For i = sp To 1 Step -1
                        If names(i) = nm Then
                            sp = i - 1
                            Exit For
                        End If
                    Next i
                End If
            End If
            p = InStr(e, html, "<")
        Else
            p = InStr(p + 1, html, "<")
        End If
    Loop
    If sp = 0 Then Exit Function
    oName = names(sp)
    oStart = starts(sp)
    oEnd = ends(sp)
    p = InStr(hpos, html, "<")
    Do While p > 0
        e = TagEnd(html, lh, p, kind)
        If e > 0 Then
            If IsBlockTag(Mid$(html, p, e - p), closing, nm) Then
                If nm = oName Then
                    If Not closing Then
                        depth = depth + 1
                    ElseIf depth = 0 Then
                        EnclosingBlock = Array(oStart, oEnd, p, e, oName)
                        Exit Function
                    Else
                        depth = depth - 1
                    End If
                End If
            End If
            p = InStr(e, html, "<")
        Else
            p = InStr(p + 1, html, "<")
        End If
    Loop
End Function

Private Function SameBlock(ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim i As Long
    If IsEmpty(a) Or IsEmpty(b) Then
        SameBlock = (IsEmpty(a) And IsEmpty(b))
        Exit Function
    End If
    For i = 0 To 4
        If a(i) <> b(i) Then Exit Function
    Next i
    SameBlock = True
End Function

' The block holds nothing visible but the marker (and spaces / &nbsp; / &#160;).
Private Function AloneInBlock(ByVal html As String, ByVal block As Variant, ByVal markerText As String) As Boolean
    Dim inner As String, idx() As Long, sb As New TMSb, i As Long, ch As String
    inner = VisibleText(Mid$(html, block(1), block(2) - block(1)), idx)
    i = 1
    Do While i <= Len(inner)
        If Mid$(inner, i, 6) = "&nbsp;" Or Mid$(inner, i, 6) = "&#160;" Then
            i = i + 6
        Else
            ch = Mid$(inner, i, 1)
            If Not TM_Util.IsSpace(ch) Then sb.Add ch
            i = i + 1
        End If
    Loop
    AloneInBlock = (sb.Text = markerText)
End Function

' Finds section pairs (in order) and the names of openers with no closer.
' Sets err (TemplateSyntaxError's message) instead when the markers break the rules.
Private Sub ParseSections(ByVal html As String, ByRef idx() As Long, ByRef pairs As Collection, _
                          ByRef unclosed As TMMap, ByRef err As String)
    Dim visible As String, lh As String, p As Long, n As Long, closing As Boolean, name As String
    Dim key As String, openers As New TMMap, stack As Collection, raw As New Collection
    Dim marker As Variant, opener As Variant, closer As Variant, prev As Variant
    Dim i As Long, j As Long, sorted() As Variant, t As Variant, startBlock As Variant, endBlock As Variant
    Dim paragraphForm As Boolean, k As Long

    err = ""
    Set pairs = New Collection
    Set unclosed = New TMMap
    visible = VisibleText(html, idx)
    lh = LCase$(html)
    p = InStr(1, visible, "[")
    Do While p > 0
        n = MatchMarker(visible, p, closing, name)
        If n > 0 Then
            key = TM_Util.NormaliseName(name)
            marker = Array(p, p + n, closing, key, Mid$(visible, p, n))
            If Not closing Then
                If Not openers.Exists(key) Then openers.Add key, New Collection
                Set stack = openers.Item(key)
                stack.Add marker
            Else
                If openers.Exists(key) Then Set stack = openers.Item(key) Else Set stack = New Collection
                If stack.Count = 0 Then
                    err = marker(4) & " has no matching [" & name & "] before it."
                    Exit Sub
                End If
                raw.Add Array(stack(stack.Count), marker)
                stack.Remove stack.Count
            End If
            p = InStr(p + n, visible, "[")
        Else
            p = InStr(p + 1, visible, "[")
        End If
    Loop

    For k = 1 To openers.Count
        Set stack = openers.Item(openers.KeyAt(k))
        If stack.Count > 0 Then unclosed.Add openers.KeyAt(k), True
    Next k

    ' Sort the raw pairs by opener start (insertion sort; starts are unique).
    If raw.Count > 0 Then
        ReDim sorted(1 To raw.Count)
        For i = 1 To raw.Count
            sorted(i) = raw(i)
        Next i
        For i = 2 To raw.Count
            t = sorted(i)
            j = i - 1
            Do While j >= 1
                If sorted(j)(0)(0) <= t(0)(0) Then Exit Do
                sorted(j + 1) = sorted(j)
                j = j - 1
            Loop
            sorted(j + 1) = t
        Next i
    End If

    prev = Empty
    For i = 1 To raw.Count
        opener = sorted(i)(0)
        closer = sorted(i)(1)
        If Not IsEmpty(prev) Then
            If opener(0) < prev(1)(1) Then
                err = opener(4) & " is inside " & prev(0)(4) & "; sections can't be nested."
                Exit Sub
            End If
        End If
        prev = sorted(i)
        startBlock = EnclosingBlock(html, lh, idx(opener(0)))
        endBlock = EnclosingBlock(html, lh, idx(closer(0)))
        If SameBlock(startBlock, endBlock) Then
            paragraphForm = False
        ElseIf IsEmpty(startBlock) Or IsEmpty(endBlock) Then
            err = opener(4) & " must either share a paragraph with " & closer(4) & " or both must sit on their own lines."
            Exit Sub
        ElseIf AloneInBlock(html, startBlock, opener(4)) And AloneInBlock(html, endBlock, closer(4)) Then
            paragraphForm = True
        Else
            err = opener(4) & " must either share a paragraph with " & closer(4) & " or both must sit on their own lines."
            Exit Sub
        End If
        pairs.Add Array(opener(3), opener, closer, paragraphForm, startBlock, endBlock)
    Next i
End Sub

' Normalised names of every complete section (keys). Nothing and err set on a syntax error.
Public Function FindSections(ByVal html As String, ByRef err As String) As TMMap
    Dim idx() As Long, pairs As Collection, unclosed As TMMap, out As New TMMap, pr As Variant
    ParseSections html, idx, pairs, unclosed, err
    If err <> "" Then Exit Function
    For Each pr In pairs
        out.Add pr(0), True
    Next pr
    Set FindSections = out
End Function

' Names written like [Name] with no [/Name] (left as plain text).
Public Function FindUnclosed(ByVal html As String, ByRef err As String) As TMMap
    Dim idx() As Long, pairs As Collection, unclosed As TMMap
    ParseSections html, idx, pairs, unclosed, err
    If err <> "" Then Exit Function
    Set FindUnclosed = unclosed
End Function

' _INLINE_WRAPPER = \s*<(span|b|i|u|strong|em|font)\b[^>]*>   (IGNORECASE), repeated from pos.
' Returns the opening tags (stripped); closeTags gets the matching closing tags.
Private Function LeadingWrappers(ByVal html As String, ByVal pos As Long, ByRef closeTags As String) As String
    Dim names As Variant, i As Long, q As Long, r As Long, nm As String, found As String
    Dim opens As String, closes As String
    names = Array("span", "b", "i", "u", "strong", "em", "font")
    closeTags = ""
    Do
        q = pos
        Do While q <= Len(html)
            If Not TM_Util.IsSpace(Mid$(html, q, 1)) Then Exit Do
            q = q + 1
        Loop
        If Mid$(html, q, 1) <> "<" Then Exit Do
        found = ""
        For i = LBound(names) To UBound(names)
            nm = names(i)
            If LCase$(Mid$(html, q + 1, Len(nm))) = nm Then
                If Not TM_Util.IsWordChar(Mid$(html, q + 1 + Len(nm), 1)) Then
                    found = nm
                    Exit For
                End If
            End If
        Next i
        If found = "" Then Exit Do
        r = InStr(q + 1 + Len(found), html, ">")
        If r = 0 Then Exit Do
        opens = opens & Mid$(html, q, r - q + 1)
        closes = "</" & found & ">" & closes
        pos = r + 1
    Loop
    closeTags = closes
    LeadingWrappers = opens
End Function

' First opening block tag in html between positions startPos and endPos (tag start < endPos):
' returns True and its text, lower-case name and end position.
Private Function FirstBlockBetween(ByVal html As String, ByVal startPos As Long, ByVal endPos As Long, _
                                   ByRef tagText As String, ByRef name As String, ByRef tagEndPos As Long) As Boolean
    Dim lh As String, p As Long, e As Long, kind As Long, closing As Boolean
    lh = LCase$(html)
    p = InStr(startPos, html, "<")
    Do While p > 0
        e = TagEnd(html, lh, p, kind)
        If e > 0 Then
            If IsBlockTag(Mid$(html, p, e - p), closing, name) Then
                If p >= endPos Then Exit Function
                If Not closing Then
                    tagText = Mid$(html, p, e - p)
                    tagEndPos = e
                    FirstBlockBetween = True
                    Exit Function
                End If
            End If
            p = InStr(e, html, "<")
        Else
            p = InStr(p + 1, html, "<")
        End If
    Loop
End Function

' Inserted text can't contain section markers: encode square brackets.
Private Function ProtectBrackets(ByVal fragment As String) As String
    ProtectBrackets = Replace(Replace(fragment, "[", "&#91;"), "]", "&#93;")
End Function

' Fill every section from cells (normalised name -> raw cell text). Blank keeps the
' standard text, (none) removes the section, other text replaces it; markers always go.
' Sets err (and returns "") on a template syntax error.
Public Function ApplySections(ByVal html As String, ByVal cells As TMMap, ByRef err As String) As String
    Dim idx() As Long, pairs As Collection, unclosed As TMMap, out As String, i As Long
    Dim pr As Variant, cell As String, action As String, spans As Collection, sbk As Variant, ebk As Variant
    Dim openTag As String, tag As String, innerStart As Long, wrapOpen As String, wrapClose As String
    Dim para As Variant, sb As TMSb
    ParseSections html, idx, pairs, unclosed, err
    If err <> "" Then Exit Function
    out = html
    For i = pairs.Count To 1 Step -1
        pr = pairs(i)
        cell = cells.GetText(pr(0), "")
        action = TM_Overrides.SectionAction(cell)
        If Not pr(3) Then
            Set spans = New Collection
            If action = "keep" Then
                spans.Add Array(pr(1)(0), pr(1)(1), "")
                spans.Add Array(pr(2)(0), pr(2)(1), "")
            ElseIf action = "remove" Then
                spans.Add Array(pr(1)(0), pr(2)(1), "")
            Else
                spans.Add Array(pr(1)(0), pr(2)(1), ProtectBrackets(TM_CellText.CellToInlineHtml(cell)))
            End If
            out = ReplaceSpans(out, idx, spans)
        Else
            sbk = pr(4)
            ebk = pr(5)
            If action = "keep" Then
                out = Left$(out, ebk(0) - 1) & Mid$(out, ebk(3))
                out = Left$(out, sbk(0) - 1) & Mid$(out, sbk(3))
            ElseIf action = "remove" Then
                out = Left$(out, sbk(0) - 1) & Mid$(out, ebk(3))
            Else
                If Not FirstBlockBetween(out, sbk(3), ebk(0), openTag, tag, innerStart) Then
                    openTag = Mid$(out, sbk(0), sbk(1) - sbk(0))
                    tag = sbk(4)
                    innerStart = sbk(1)
                End If
                wrapOpen = LeadingWrappers(out, innerStart, wrapClose)
                Set sb = New TMSb
                For Each para In TM_CellText.CellToParagraphs(cell)
                    sb.Add openTag & wrapOpen & ProtectBrackets(CStr(para)) & wrapClose & "</" & tag & ">"
                Next para
                out = Left$(out, sbk(0) - 1) & sb.Text & Mid$(out, ebk(3))
            End If
        End If
    Next i
    ApplySections = out
End Function

' Any [Name] / [/Name] still visible for the given section names (keys of names).
Public Function SectionMarkersLeft(ByVal html As String, ByVal names As TMMap) As Collection
    Dim out As New Collection, idx() As Long, s As String, p As Long, n As Long, closing As Boolean, name As String
    s = VisibleText(html, idx)
    p = InStr(1, s, "[")
    Do While p > 0
        n = MatchMarker(s, p, closing, name)
        If n > 0 Then
            If names.Exists(TM_Util.NormaliseName(name)) Then out.Add Mid$(s, p, n)
            p = InStr(p + n, s, "[")
        Else
            p = InStr(p + 1, s, "[")
        End If
    Loop
    Set SectionMarkersLeft = out
End Function
