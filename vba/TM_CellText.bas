Attribute VB_Name = "TM_CellText"
' Text typed into a spreadsheet cell -> safe HTML (celltext.py).
' Everything is HTML-escaped; **bold**, *italic* and [link text](address) are recognised,
' where the address must start with http://, https:// or mailto:.
Option Explicit

Private Const STASH As String = "#"   ' joined with ChrW(0) on both sides

' html.escape(s, quote)
Public Function HtmlEscape(ByVal s As String, Optional ByVal quote As Boolean = True) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    If quote Then
        s = Replace(s, """", "&quot;")
        s = Replace(s, "'", "&#x27;")
    End If
    HtmlEscape = s
End Function

Private Function NormaliseNewlines(ByVal s As String) As String
    NormaliseNewlines = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
End Function

Private Function IsSafeUrl(ByVal url As String) As Boolean
    Dim u As String
    u = TM_Util.Casefold(url)
    IsSafeUrl = TM_Util.StartsWith(u, "http://") Or TM_Util.StartsWith(u, "https://") Or TM_Util.StartsWith(u, "mailto:")
End Function

' \[([^\[\]\n]+)\]\(([^()\s]+)\) at p: returns the match length (0 = none) and its parts.
Private Function MatchLink(ByVal s As String, ByVal p As Long, ByRef text As String, ByRef url As String) As Long
    Dim i As Long, ch As String, closeBracket As Long
    If Mid$(s, p, 1) <> "[" Then Exit Function
    i = p + 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = "]" Then Exit Do
        If ch = "[" Or ch = vbLf Then Exit Function
        i = i + 1
    Loop
    If i > Len(s) Or i = p + 1 Then Exit Function
    closeBracket = i
    If Mid$(s, i + 1, 1) <> "(" Then Exit Function
    i = i + 2
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = ")" Then Exit Do
        If ch = "(" Or TM_Util.IsSpace(ch) Then Exit Function
        i = i + 1
    Loop
    If i > Len(s) Or i = closeBracket + 2 Then Exit Function
    text = Mid$(s, p + 1, closeBracket - p - 1)
    url = Mid$(s, closeBracket + 2, i - closeBracket - 2)
    MatchLink = i - p + 1
End Function

' \*\*(?=\S)(.+?)(?<=\S)\*\* at p: match length (0 = none); inner = the bold text.
Private Function MatchBold(ByVal s As String, ByVal p As Long, ByRef inner As String) As Long
    Dim e As Long, ch As String
    If Mid$(s, p, 2) <> "**" Then Exit Function
    ch = Mid$(s, p + 2, 1)
    If ch = "" Or TM_Util.IsSpace(ch) Then Exit Function
    For e = p + 3 To Len(s) - 1
        ch = Mid$(s, e - 1, 1)
        If ch = vbLf Then Exit Function
        If Mid$(s, e, 2) = "**" And Not TM_Util.IsSpace(ch) Then
            inner = Mid$(s, p + 2, e - p - 2)
            MatchBold = e - p + 2
            Exit Function
        End If
    Next e
End Function

' (?<!\*)\*(?=\S)([^*\n]+?)(?<=\S)\*(?!\*) at p.
Private Function MatchItalic(ByVal s As String, ByVal p As Long, ByRef inner As String) As Long
    Dim e As Long, ch As String
    If Mid$(s, p, 1) <> "*" Then Exit Function
    If p > 1 Then
        If Mid$(s, p - 1, 1) = "*" Then Exit Function
    End If
    ch = Mid$(s, p + 1, 1)
    If ch = "" Or ch = "*" Or TM_Util.IsSpace(ch) Then Exit Function
    For e = p + 2 To Len(s)
        ch = Mid$(s, e, 1)
        If ch = vbLf Then Exit Function
        If ch = "*" Then
            If TM_Util.IsSpace(Mid$(s, e - 1, 1)) Then Exit Function
            If Mid$(s, e + 1, 1) = "*" Then Exit Function
            inner = Mid$(s, p + 1, e - p - 1)
            MatchItalic = e - p + 1
            Exit Function
        End If
    Next e
End Function

' Escaped, lightly formatted HTML for use inside a paragraph.
Public Function CellToInlineHtml(ByVal text As String) As String
    Dim out As String, sb As New TMSb, p As Long, n As Long, a As String, b As String
    Dim links As New Collection, marker As String, i As Long

    out = HtmlEscape(TM_Util.StripPy(NormaliseNewlines(text)), True)

    ' Links first, kept out of the way of the bold/italic patterns.
    p = 1
    Do While p <= Len(out)
        n = MatchLink(out, p, a, b)
        If n > 0 Then
            If IsSafeUrl(b) Then
                links.Add "<a href=""" & b & """>" & a & "</a>"
                sb.Add ChrW(0) & CStr(links.Count - 1) & ChrW(0)
            Else
                sb.Add Mid$(out, p, n)
            End If
            p = p + n
        Else
            sb.Add Mid$(out, p, 1)
            p = p + 1
        End If
    Loop
    out = sb.Text

    out = ReplaceAll(out, True)
    out = ReplaceAll(out, False)

    For i = links.Count To 1 Step -1
        marker = ChrW(0) & CStr(i - 1) & ChrW(0)
        out = Replace(out, marker, links(i))
    Next i
    CellToInlineHtml = Replace(out, vbLf, "<br>")
End Function

' One left-to-right pass of the bold (or italic) pattern, like re.sub.
Private Function ReplaceAll(ByVal s As String, ByVal bold As Boolean) As String
    Dim sb As New TMSb, p As Long, n As Long, inner As String
    p = 1
    Do While p <= Len(s)
        If bold Then n = MatchBold(s, p, inner) Else n = MatchItalic(s, p, inner)
        If n > 0 Then
            If bold Then
                sb.Add "<b>" & inner & "</b>"
            Else
                sb.Add "<i>" & inner & "</i>"
            End If
            p = p + n
        Else
            sb.Add Mid$(s, p, 1)
            p = p + 1
        End If
    Loop
    ReplaceAll = sb.Text
End Function

' Split on blank lines; each paragraph's inner HTML (empty paragraphs dropped).
Public Function CellToParagraphs(ByVal text As String) As Collection
    Dim out As New Collection, s As String, i As Long, j As Long, start As Long, part As String
    s = NormaliseNewlines(text)
    start = 1
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) = vbLf Then
            j = i + 1
            Do While j <= Len(s)
                If Mid$(s, j, 1) <> " " And Mid$(s, j, 1) <> vbTab Then Exit Do
                j = j + 1
            Loop
            If Mid$(s, j, 1) = vbLf Then
                AddParagraph out, Mid$(s, start, i - start)
                start = j + 1
                i = j + 1
            Else
                i = i + 1
            End If
        Else
            i = i + 1
        End If
    Loop
    AddParagraph out, Mid$(s, start)
    Set CellToParagraphs = out
End Function

Private Sub AddParagraph(ByVal out As Collection, ByVal part As String)
    part = TM_Util.StripPy(part)
    If part <> "" Then out.Add CellToInlineHtml(part)
End Sub
