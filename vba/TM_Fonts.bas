Attribute VB_Name = "TM_Fonts"
' Change the font of an email's HTML (templatemerge/fonts.py): the Font setting and column.
' Only markup changes: font-family (and mso-ascii/mso-hansi) declarations in <style> blocks
' and style attributes, <font face>, plus one added base rule. Text is never touched and
' @font-face definitions are kept. Hand-written scanners stand in for the Python regexes.
Option Explicit

Public Const SAME_AS_TEMPLATE As String = "same as template"
Public Const MAX_FONT_NAME As Long = 64
Public Const BASE_SELECTORS As String = "body, p, div, span, td, th, li, a, font, h1, h2, h3, h4, h5, h6"

' ---------------------------------------------------------------- parse_font

' One character of a font name after the first: Python's [\w .\-].
' Non-ASCII is stricter than TM_Util.IsWordChar: punctuation, symbols, private use and
' surrogates (emoji) are refused, as Python's \w refuses them.
Private Function IsFontChar(ByVal ch As String) As Boolean
    Dim c As Long
    c = TM_Util.CodeOf(ch)
    If c < &H80& Then
        IsFontChar = TM_Util.IsNameChar(ch)
        Exit Function
    End If
    Select Case c
    Case &H2000& To &H2BFF&, &H3000& To &H3004&, &H3008& To &H3020&, &HD800& To &HF8FF&, _
         &HFE30& To &HFE4F&, &HFF00& To &HFF0F&, &HFF1A& To &HFF20&, &HFF3B& To &HFF40&, &HFF5B& To &HFF65&
        IsFontChar = False
    Case Else
        IsFontChar = TM_Util.IsWordChar(ch)
    End Select
End Function

' The first `count` code points of s (a surrogate pair counts once).
Private Function LeftCodePoints(ByVal s As String, ByVal count As Long) As String
    Dim i As Long, n As Long, c As Long
    i = 1
    Do While i <= Len(s) And n < count
        c = TM_Util.CodeOf(Mid$(s, i, 1))
        If c >= &HD800& And c <= &HDBFF& And i < Len(s) Then
            i = i + 2
        Else
            i = i + 1
        End If
        n = n + 1
    Loop
    LeftCodePoints = Left$(s, i - 1)
End Function

' Blank -> isNone True (use the standard). "same as template" -> "". Else the font name.
' A bad name sets err and returns "".
Public Function ParseFont(ByVal text As String, ByRef isNone As Boolean, ByRef err As String) As String
    Dim name As String, i As Long, ok As Boolean, ch As String
    isNone = False
    name = TM_Util.CollapseSpace(text)
    If Len(name) = 0 Then
        isNone = True
        Exit Function
    End If
    If TM_Util.Casefold(name) = SAME_AS_TEMPLATE Then Exit Function
    ok = (Len(name) <= MAX_FONT_NAME)
    If ok Then
        ch = Left$(name, 1)
        ok = IsFontChar(ch) And ch <> "_"
    End If
    If ok Then
        For i = 2 To Len(name)
            ch = Mid$(name, i, 1)
            If Not (IsFontChar(ch) Or ch = " " Or ch = "." Or ch = "-") Then
                ok = False
                Exit For
            End If
        Next i
    End If
    If Not ok Then
        err = """" & LeftCodePoints(TM_Util.StripPy(text), 80) & """ isn't a font name; write one font such as " & _
              "Calibri or Times New Roman (letters, digits, spaces, dots and hyphens, at most " & _
              CStr(MAX_FONT_NAME) & " characters), or " & SAME_AS_TEMPLATE
        Exit Function
    End If
    ParseFont = name
End Function

' ---------------------------------------------------------------- scanning helpers

' Case-insensitive ASCII literal at position p (1-based).
Private Function LitAt(ByVal s As String, ByVal p As Long, ByVal lit As String) As Boolean
    If p < 1 Or p + Len(lit) - 1 > Len(s) Then Exit Function
    LitAt = (LCase$(Mid$(s, p, Len(lit))) = lit)
End Function

' (?<![\w-]) at position p.
Private Function FreeBefore(ByVal s As String, ByVal p As Long) As Boolean
    Dim ch As String
    If p <= 1 Then
        FreeBefore = True
    Else
        ch = Mid$(s, p - 1, 1)
        FreeBefore = Not (TM_Util.IsWordChar(ch) Or ch = "-")
    End If
End Function

Private Function SkipSpaces(ByVal s As String, ByVal p As Long) As Long
    Do While p <= Len(s)
        If Not TM_Util.IsSpace(Mid$(s, p, 1)) Then Exit Do
        p = p + 1
    Loop
    SkipSpaces = p
End Function

' Python's \w+ followed by ";" (an entity body after "&" or "&#"): position after ";" or 0.
Private Function EntityEnd(ByVal s As String, ByVal p As Long) As Long
    Dim q As Long
    q = p
    If q <= Len(s) Then
        If Mid$(s, q, 1) = "#" Then q = q + 1
    End If
    If q > Len(s) Then Exit Function
    If Not TM_Util.IsWordChar(Mid$(s, q, 1)) Then Exit Function
    Do While q <= Len(s)
        If Not TM_Util.IsWordChar(Mid$(s, q, 1)) Then Exit Do
        q = q + 1
    Loop
    If q <= Len(s) Then
        If Mid$(s, q, 1) = ";" Then EntityEnd = q + 1
    End If
End Function

' A declaration value (fonts._VALUE) starting at p: the position after it, or p when none.
Private Function ValueEnd(ByVal s As String, ByVal p As Long) As Long
    Dim ch As String, q As Long, k As Long
    q = p
    Do While q <= Len(s)
        ch = Mid$(s, q, 1)
        If ch = """" Or ch = "'" Then
            k = QuoteEnd(s, q, ch)
            If k = 0 Then Exit Do
            q = k
        ElseIf ch = "&" Then
            k = EntityEnd(s, q + 1)
            If k > 0 Then q = k Else q = q + 1
        ElseIf ch = ";" Or ch = "}" Or ch = "<" Or ch = ">" Then
            Exit Do
        Else
            q = q + 1
        End If
    Loop
    ValueEnd = q
End Function

' A quoted name starting at q ("[^"<>=]*"): the position after its closing quote, or 0.
Private Function QuoteEnd(ByVal s As String, ByVal q As Long, ByVal quote As String) As Long
    Dim k As Long, c As String
    For k = q + 1 To Len(s)
        c = Mid$(s, k, 1)
        If c = quote Then
            QuoteEnd = k + 1
            Exit Function
        End If
        If c = "<" Or c = ">" Or c = "=" Then Exit Function
    Next k
End Function

' After "name" + \s* ":" at p (pointing just past the colon): the value span, with Python's
' backtracking of \s* when the value would otherwise be empty. Returns False when no value.
Private Function ValueAfterColon(ByVal s As String, ByVal afterColon As Long, _
                                 ByRef vStart As Long, ByRef vEnd As Long) As Boolean
    Dim q As Long
    q = SkipSpaces(s, afterColon)
    vEnd = ValueEnd(s, q)
    If vEnd > q Then
        vStart = q
        ValueAfterColon = True
    ElseIf q > afterColon Then
        ' \s* gives back one whitespace character, which the value then matches.
        vStart = q - 1
        vEnd = q
        ValueAfterColon = True
    End If
End Function

' "!\s*important\s*$" at the end of a value.
Private Function EndsImportant(ByVal v As String) As Boolean
    Dim t As String, q As Long
    t = v
    Do While Len(t) > 0
        If Not TM_Util.IsSpace(Right$(t, 1)) Then Exit Do
        t = Left$(t, Len(t) - 1)
    Loop
    If LCase$(Right$(t, 9)) <> "important" Then Exit Function
    t = Left$(t, Len(t) - 9)
    Do While Len(t) > 0
        If Not TM_Util.IsSpace(Right$(t, 1)) Then Exit Do
        t = Left$(t, Len(t) - 1)
    Loop
    EndsImportant = (Right$(t, 1) = "!")
End Function

' ---------------------------------------------------------------- declarations

' Remove mso-ascii-theme-font / mso-hansi-theme-font declarations.
Private Function RemoveThemeFonts(ByVal s As String) As String
    Dim sb As New TMSb, p As Long, last As Long, q As Long, ch As String
    last = 1
    p = InStr(1, s, "mso-", vbTextCompare)
    Do While p > 0
        q = 0
        If FreeBefore(s, p) Then
            If LitAt(s, p, "mso-ascii-theme-font") Or LitAt(s, p, "mso-hansi-theme-font") Then
                q = SkipSpaces(s, p + 20)
                If q <= Len(s) Then
                    If Mid$(s, q, 1) = ":" Then
                        q = SkipSpaces(s, q + 1)
                        Do While q <= Len(s)
                            ch = Mid$(s, q, 1)
                            If ch = ";" Or ch = """" Or ch = "'" Or ch = "}" Or ch = "<" Or ch = ">" Then Exit Do
                            q = q + 1
                        Loop
                        If q <= Len(s) Then
                            If Mid$(s, q, 1) = ";" Then q = q + 1
                        End If
                    Else
                        q = 0
                    End If
                Else
                    q = 0
                End If
            End If
        End If
        If q > 0 Then
            sb.Add Mid$(s, last, p - last)
            last = q
            p = InStr(q, s, "mso-", vbTextCompare)
        Else
            p = InStr(p + 1, s, "mso-", vbTextCompare)
        End If
    Loop
    If last = 1 Then
        RemoveThemeFonts = s
    Else
        sb.Add Mid$(s, last)
        RemoveThemeFonts = sb.Text()
    End If
End Function

' Replace font-family (and mso-ascii/hansi-font-family) values with quoted.
Private Function ReplaceFamilies(ByVal s As String, ByVal quoted As String) As String
    Dim sb As New TMSb, p As Long, last As Long, nameEnd As Long, q As Long
    Dim vStart As Long, vEnd As Long, important As String, matched As Boolean, start As Long
    last = 1
    p = 1
    Do While p <= Len(s)
        p = NextFamilyCandidate(s, p)
        If p = 0 Then Exit Do
        matched = False
        nameEnd = 0
        start = p
        If FreeBefore(s, p) Then
            If LitAt(s, p, "mso-ascii-font-family") Or LitAt(s, p, "mso-hansi-font-family") Then
                nameEnd = p + 21
            ElseIf LitAt(s, p, "font-family") Then
                nameEnd = p + 11
            End If
        End If
        If nameEnd > 0 Then
            q = SkipSpaces(s, nameEnd)
            If q <= Len(s) Then
                If Mid$(s, q, 1) = ":" Then
                    If ValueAfterColon(s, q + 1, vStart, vEnd) Then matched = True
                End If
            End If
        End If
        If matched Then
            If EndsImportant(Mid$(s, vStart, vEnd - vStart)) Then important = " !important" Else important = ""
            sb.Add Mid$(s, last, vStart - last)
            sb.Add quoted & important
            last = vEnd
            p = vEnd
        Else
            p = start + 1
        End If
    Loop
    If last = 1 Then
        ReplaceFamilies = s
    Else
        sb.Add Mid$(s, last)
        ReplaceFamilies = sb.Text()
    End If
End Function

' The next position at or after p where "font-family" or "mso-" starts (case-insensitive), or 0.
Private Function NextFamilyCandidate(ByVal s As String, ByVal p As Long) As Long
    Dim a As Long, b As Long
    a = InStr(p, s, "font-family", vbTextCompare)
    b = InStr(p, s, "mso-", vbTextCompare)
    If a = 0 Then
        NextFamilyCandidate = b
    ElseIf b = 0 Then
        NextFamilyCandidate = a
    Else
        If a < b Then NextFamilyCandidate = a Else NextFamilyCandidate = b
    End If
End Function

' After each "font:" shorthand, add ";font-family:" & quoted.
Private Function FollowShorthands(ByVal s As String, ByVal quoted As String) As String
    Dim sb As New TMSb, p As Long, last As Long, q As Long, vStart As Long, vEnd As Long, matched As Boolean
    last = 1
    p = InStr(1, s, "font", vbTextCompare)
    Do While p > 0
        matched = False
        If FreeBefore(s, p) Then
            q = SkipSpaces(s, p + 4)
            If q <= Len(s) Then
                If Mid$(s, q, 1) = ":" Then matched = ValueAfterColon(s, q + 1, vStart, vEnd)
            End If
        End If
        If matched Then
            sb.Add Mid$(s, last, vEnd - last)
            sb.Add ";font-family:" & quoted
            last = vEnd
            If vEnd > Len(s) Then Exit Do
            p = InStr(vEnd, s, "font", vbTextCompare)
        Else
            p = InStr(p + 1, s, "font", vbTextCompare)
        End If
    Loop
    If last = 1 Then
        FollowShorthands = s
    Else
        sb.Add Mid$(s, last)
        FollowShorthands = sb.Text()
    End If
End Function

Private Function Declarations(ByVal text As String, ByVal quoted As String) As String
    text = RemoveThemeFonts(text)
    text = ReplaceFamilies(text, quoted)
    Declarations = FollowShorthands(text, quoted)
End Function

' A <style> block's CSS: declarations changed everywhere except inside @font-face rules.
Private Function StyleBlock(ByVal css As String, ByVal quoted As String) As String
    Dim sb As New TMSb, p As Long, last As Long, q As Long, closeAt As Long
    last = 1
    p = InStr(1, css, "@font-face", vbTextCompare)
    Do While p > 0
        closeAt = 0
        q = SkipSpaces(css, p + 10)
        If q <= Len(css) Then
            If Mid$(css, q, 1) = "{" Then closeAt = InStr(q + 1, css, "}")
        End If
        If closeAt > 0 Then
            sb.Add Declarations(Mid$(css, last, p - last), quoted)
            sb.Add Mid$(css, p, closeAt - p + 1)
            last = closeAt + 1
            p = InStr(last, css, "@font-face", vbTextCompare)
        Else
            p = InStr(p + 1, css, "@font-face", vbTextCompare)
        End If
    Loop
    sb.Add Declarations(Mid$(css, last), quoted)
    StyleBlock = sb.Text()
End Function

' A <font> tag's face="..." values set to the font (fonts._FACE).
Private Function ReplaceFaces(ByVal tag As String, ByVal font As String) As String
    Dim sb As New TMSb, p As Long, last As Long, q As Long, vEnd As Long, ch As String, k As Long
    last = 1
    p = InStr(1, tag, "face", vbTextCompare)
    Do While p > 0
        vEnd = 0
        If p > 1 Then
            If TM_Util.IsSpace(Mid$(tag, p - 1, 1)) Then
                q = SkipSpaces(tag, p + 4)
                If q <= Len(tag) Then
                    If Mid$(tag, q, 1) = "=" Then
                        q = SkipSpaces(tag, q + 1)
                        If q <= Len(tag) Then
                            ch = Mid$(tag, q, 1)
                            If ch = """" Or ch = "'" Then
                                k = InStr(q + 1, tag, ch)
                                If k > 0 Then vEnd = k + 1
                            End If
                            If vEnd = 0 Then
                                k = q
                                Do While k <= Len(tag)
                                    ch = Mid$(tag, k, 1)
                                    If ch = ">" Or TM_Util.IsSpace(ch) Then Exit Do
                                    k = k + 1
                                Loop
                                If k > q Then vEnd = k
                            End If
                            If vEnd > 0 Then
                                sb.Add Mid$(tag, last, q - last)
                                sb.Add """" & font & """"
                                last = vEnd
                            End If
                        End If
                    End If
                End If
            End If
        End If
        If vEnd > 0 Then
            If vEnd > Len(tag) Then Exit Do
            p = InStr(vEnd, tag, "face", vbTextCompare)
        Else
            p = InStr(p + 1, tag, "face", vbTextCompare)
        End If
    Loop
    If last = 1 Then
        ReplaceFaces = tag
    Else
        sb.Add Mid$(tag, last)
        ReplaceFaces = sb.Text()
    End If
End Function

Private Function IsAsciiLetter(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = TM_Util.CodeOf(ch)
    IsAsciiLetter = (c >= 65 And c <= 90) Or (c >= 97 And c <= 122)
End Function

' Position of the "</style\s*>" closing a style block searched from p, with its end in closeEnd; 0 if none.
Private Function StyleClose(ByVal html As String, ByVal p As Long, ByRef closeEnd As Long) As Long
    Dim q As Long, k As Long
    q = InStr(p, html, "</style", vbTextCompare)
    Do While q > 0
        k = SkipSpaces(html, q + 7)
        If k <= Len(html) Then
            If Mid$(html, k, 1) = ">" Then
                closeEnd = k + 1
                StyleClose = q
                Exit Function
            End If
        End If
        q = InStr(q + 1, html, "</style", vbTextCompare)
    Loop
End Function

' html with every font set to font (a name from ParseFont); "" changes nothing.
Public Function ApplyFont(ByVal html As String, ByVal font As String) As String
    Dim sb As New TMSb, inCss As String, inAttr As String, p As Long, last As Long
    Dim gt As Long, closeAt As Long, closeEnd As Long, tag As String, nextCh As String, rule As String
    Dim q As Long, done As Boolean
    If Len(font) = 0 Then
        ApplyFont = html
        Exit Function
    End If
    inCss = """" & font & """"
    inAttr = "&quot;" & font & "&quot;"
    last = 1
    p = InStr(1, html, "<")
    Do While p > 0
        done = False
        gt = InStr(p + 1, html, ">")
        If gt = 0 Then Exit Do                 ' no tag can close any more
        If LitAt(html, p, "<style") Then
            nextCh = Mid$(html, p + 6, 1)
            If Not TM_Util.IsWordChar(nextCh) Then
                closeAt = StyleClose(html, gt + 1, closeEnd)
                If closeAt > 0 Then
                    sb.Add Mid$(html, last, gt + 1 - last)
                    sb.Add StyleBlock(Mid$(html, gt + 1, closeAt - gt - 1), inCss)
                    sb.Add Mid$(html, closeAt, closeEnd - closeAt)
                    last = closeEnd
                    done = True
                End If
            End If
        End If
        If Not done And IsAsciiLetter(Mid$(html, p + 1, 1)) Then
            tag = Declarations(Mid$(html, p, gt - p + 1), inAttr)
            If LCase$(Left$(tag, 5)) = "<font" Then
                nextCh = Mid$(tag, 6, 1)
                If Not (TM_Util.IsWordChar(nextCh) And nextCh <> "_") Then tag = ReplaceFaces(tag, font)
            End If
            sb.Add Mid$(html, last, p - last)
            sb.Add tag
            last = gt + 1
            done = True
        End If
        If done Then
            If last > Len(html) Then Exit Do
            p = InStr(last, html, "<")
        Else
            p = InStr(p + 1, html, "<")
        End If
    Loop
    sb.Add Mid$(html, last)
    html = sb.Text()

    rule = "<style>" & BASE_SELECTORS & " {font-family:" & inCss & ";}</style>"
    q = InStr(1, html, "</head", vbTextCompare)
    Do While q > 0
        p = SkipSpaces(html, q + 6)
        If p <= Len(html) Then
            If Mid$(html, p, 1) = ">" Then
                ApplyFont = Left$(html, q - 1) & rule & Mid$(html, q)
                Exit Function
            End If
        End If
        q = InStr(q + 1, html, "</head", vbTextCompare)
    Loop
    q = InStr(1, html, "<body", vbTextCompare)
    Do While q > 0
        If Not TM_Util.IsWordChar(Mid$(html, q + 5, 1)) Then
            ApplyFont = Left$(html, q - 1) & rule & Mid$(html, q)
            Exit Function
        End If
        q = InStr(q + 1, html, "<body", vbTextCompare)
    Loop
    ApplyFont = rule & html
End Function
