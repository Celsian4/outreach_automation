Attribute VB_Name = "CB_Cases"
' Case names: reading them out of a Filing cell, and telling cases with the same parties apart by
' court and year. Written "Smith v. Example (2019)" for the Supreme Court, or
' "Smith v. Example (9th Cir. 2019)" for any other court.
Option Explicit

Private Const SUPREME As String = "Supreme Court"

' "Smith v. Example (9th Cir. 2019)" -> CaseName, Court, Year. A year alone is the Supreme Court.
' Brackets that hold neither a year nor a circuit stay in the name.
Public Function ReadCase(ByVal text As String) As TMMap
    Dim out As TMMap, p As Long, inside As String, court As String, yearText As String
    text = Trim$(text)
    Set out = New TMMap
    out.Add "CaseName", text
    out.Add "Court", ""
    out.Add "Year", ""
    Set ReadCase = out
    p = InStrRev(text, "(")
    If p < 2 Or Right$(text, 1) <> ")" Then Exit Function
    inside = Trim$(Mid$(text, p + 1, Len(text) - p - 1))
    If IsYear(Right$(inside, 4)) And (Len(inside) = 4 Or Mid$(" " & inside, Len(inside) - 3, 1) = " ") Then
        yearText = Right$(inside, 4)
        court = Trim$(Left$(inside, Len(inside) - 4))
        If Right$(court, 1) = "," Then court = Left$(court, Len(court) - 1)
        If Len(court) = 0 Then court = SUPREME
    ElseIf InStr(LCase$(inside), " cir") > 0 Then
        court = inside
    Else
        Exit Function
    End If
    out.Add "CaseName", Trim$(Left$(text, p - 1))
    out.Add "Court", court
    out.Add "Year", yearText
End Function

Public Function IsYear(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) <> 4 Then Exit Function
    For i = 1 To 4
        If InStr("0123456789", Mid$(s, i, 1)) = 0 Then Exit Function
    Next i
    IsYear = (CLng(s) >= 1700 And CLng(s) <= 2199)
End Function

' The cases named in a Filing cell, "; " apart. unread gets the parts that aren't cases.
Public Function CasesIn(ByVal text As String, ByRef unread As String) As String
    Dim pieces As Collection, i As Long, one As String, out As String
    unread = ""
    Set pieces = CB_Import.Parts(CutAfterYears(text))
    For i = 1 To pieces.Count
        one = WithoutLeadIn(pieces.Item(i))
        If Right$(one, 2) = ")." Or Right$(one, 2) = ")," Then one = Left$(one, Len(one) - 1)
        If LooksLikeCase(one) Then
            If Len(out) > 0 Then out = out & "; "
            out = out & one
        ElseIf Len(one) > 0 Then
            If Len(unread) > 0 Then unread = unread & "; "
            unread = unread & one
        End If
    Next i
    CasesIn = out
End Function

' "A v. B (2019), and C v. D (2020)": a comma or "and" after a year ends a case, as ";" does.
Private Function CutAfterYears(ByVal text As String) As String
    Dim p As Long, rest As String, trimmed As String
    p = InStr(text, ")")
    Do While p > 0
        If p > 5 Then
            If IsYear(Mid$(text, p - 4, 4)) Then
                rest = Mid$(text, p + 1)
                trimmed = Trim$(rest)
                If Left$(trimmed, 1) = "," Or LCase$(Left$(trimmed, 4)) = "and " Or Left$(trimmed, 2) = "& " Then
                    If Left$(trimmed, 1) = "," Then trimmed = Mid$(trimmed, 2)
                    text = Left$(text, p) & ";" & trimmed
                End If
            End If
        End If
        p = InStr(p + 1, text, ")")
    Loop
    CutAfterYears = text
End Function

' Drops "Filed in", "Filed amicus briefs in:" and a leading "and".
Private Function WithoutLeadIn(ByVal s As String) As String
    Dim starts As Variant, i As Long, again As Boolean
    starts = Split("and |& |also |filed |an |amicus |amici |briefs |brief |in: |in ", "|")
    s = Trim$(s)
    WithoutLeadIn = s
    If LCase$(Left$(s, 4)) = "and " Then s = Trim$(Mid$(s, 5))
    If Left$(s, 2) = "& " Then s = Trim$(Mid$(s, 3))
    If LCase$(Left$(s, 5)) = "also " Then s = Trim$(Mid$(s, 6))
    If LCase$(Left$(s, 6)) = "filed:" Then s = "filed in " & Mid$(s, 7)
    If LCase$(Left$(s, 6)) <> "filed " Then
        WithoutLeadIn = s
        Exit Function
    End If
    Do
        again = False
        For i = 0 To UBound(starts)
            If LCase$(Left$(s, Len(starts(i)))) = starts(i) Then
                s = Trim$(Mid$(s, Len(starts(i)) + 1))
                If Left$(starts(i), 2) = "in" Then
                    WithoutLeadIn = s
                    Exit Function
                End If
                again = True
            End If
        Next i
    Loop While again
End Function

Private Function LooksLikeCase(ByVal text As String) As Boolean
    Dim s As String
    If Len(text) > 200 Then Exit Function
    s = " " & LCase$(text) & " "
    If InStr(s, " v. ") > 0 Or InStr(s, " v ") > 0 Or InStr(s, " vs. ") > 0 Or InStr(s, " vs ") > 0 Then
        LooksLikeCase = True
    ElseIf Left$(s, 7) = " in re " Or Left$(s, 10) = " ex parte " Or Left$(s, 11) = " matter of " Then
        LooksLikeCase = Len(ReadCase(text).GetText("Court")) > 0
    End If
End Function

' "Smith v. Example" and "Smith vs Example" are one case.
Private Function CaseKey(ByVal name As String) As String
    CaseKey = Trim$(Replace(" " & CB_Text.PlainWords(name) & " ", " vs ", " v "))
End Function

Private Function CourtKey(ByVal court As String) As String
    CourtKey = CB_Text.PlainWords(court)
    Select Case CourtKey
    Case "us", "us supreme court", "supreme court of the united states", "united states supreme court", "scotus", "s ct", "us s ct"
        CourtKey = "supreme court"
    End Select
End Function

' The book's case with this name, and with this court and year where both sides give them; 0 when
' none. Of several, the one that agrees on most, then one of our own cases.
Public Function FindCase(ByVal store As Object, ByVal text As String) As Long
    Dim all As Collection, i As Long, wanted As TMMap, points As Long, best As Long
    Set wanted = ReadCase(text)
    Set all = store.Rows("Cases")
    For i = 1 To all.Count
        points = Agreement(all.Item(i), wanted)
        If points > best Then
            best = points
            FindCase = all.Item(i).Item("CaseID")
        End If
    Next i
End Function

' 0 when they can't be one case.
Private Function Agreement(ByVal row As TMMap, ByVal wanted As TMMap) As Long
    Dim own As TMMap, court As String, yearText As String, points As Long
    Set own = ReadCase(row.GetText("ShortName"))
    If CaseKey(own.GetText("CaseName")) <> CaseKey(wanted.GetText("CaseName")) Then Exit Function
    points = 1
    If row.GetText("Kind") = "Outreach" Then points = 2
    court = row.GetText("Court")
    If Len(court) = 0 Then court = own.GetText("Court")
    yearText = Left$(row.GetText("Decided"), 4)
    If Len(yearText) = 0 Then yearText = own.GetText("Year")
    If Len(court) > 0 And Len(wanted.GetText("Court")) > 0 Then
        If CourtKey(court) <> CourtKey(wanted.GetText("Court")) Then Exit Function
        points = points + 2
    End If
    If Len(wanted.GetText("Year")) > 0 Then
        If Len(yearText) > 0 Then
            If yearText <> wanted.GetText("Year") Then Exit Function
            points = points + 2
        ElseIf wanted.GetText("Year") < Left$(row.GetText("BriefDue"), 4) Then
            Exit Function                             ' decided before our brief was due: an earlier stage
        End If
    End If
    Agreement = points
End Function

' Finds a past case or adds it. A past case known only by name gets its court and year; one of our
' own cases is left as written.
Public Function PastCase(ByVal store As Object, ByVal text As String) As Long
    Dim c As TMMap, r As TMMap, row As TMMap
    Set c = ReadCase(text)
    PastCase = FindCase(store, text)
    If PastCase = 0 Then
        PastCase = store.Insert("Cases", CB_Schema.RowOf("ShortName", c.GetText("CaseName"), "Kind", "Past filing", "Court", c.GetText("Court"), "Decided", c.GetText("Year")))
        Exit Function
    End If
    Set row = store.Find("Cases", PastCase)
    If row.GetText("Kind") <> "Past filing" Then Exit Function
    Set r = New TMMap
    If Len(row.GetText("Court")) = 0 And Len(c.GetText("Court")) > 0 Then r.Add "Court", c.GetText("Court")
    If Len(row.GetText("Decided")) = 0 And Len(c.GetText("Year")) > 0 Then r.Add "Decided", c.GetText("Year")
    If r.Count > 0 Then store.Update "Cases", PastCase, r
End Function

' "Smith v. Example (9th Cir. 2019)"; "Smith v. Example (2019)" for the Supreme Court.
Public Function ShowCase(ByVal row As TMMap) As String
    Dim inside As String
    ShowCase = row.GetText("ShortName")
    If CourtKey(row.GetText("Court")) <> "supreme court" Then inside = row.GetText("Court")
    inside = Trim$(inside & " " & Left$(row.GetText("Decided"), 4))
    If Len(inside) > 0 Then ShowCase = ShowCase & " (" & inside & ")"
End Function
