Attribute VB_Name = "CB_Text"
' Comparing names, and reading people and email addresses out of cells.
Option Explicit

Private Const FAMILY_STARTS As String = " van von de del della der di da la le st saint "

Private Const COMPANY_WORDS As String = " inc incorporated llc llp pllc pc corp corporation co company ltd "
Private Const PREFIXES As String = " prof professor dr mr mrs ms mx hon honorable judge justice rev reverend dean gen col sen rep amb "
Private Const DROPPED_SUFFIXES As String = " esq esquire phd jd md llm "
Private Const KEPT_SUFFIXES As String = " jr sr ii iii iv "
' Plain letters for the Latin-1 letters from code 192 to 255, in order.
Private Const PLAIN_LETTERS As String = "aaaaaaaceeeeiiiidnooooo ouuuuytsaaaaaaaceeeeiiiidnooooo ouuuuyty"

' A name with the differences that don't matter taken out: letter case, accents, punctuation,
' "&" for "and", a leading "The" and trailing company words.
Public Function NormalName(ByVal text As String) As String
    Dim words As Variant, first As Long, last As Long, i As Long, out As String
    words = Split(PlainWords(text), " ")
    last = UBound(words)
    If last < 0 Then Exit Function
    If words(0) = "the" And last > 0 Then first = 1
    Do While last > first
        If InStr(COMPANY_WORDS, " " & words(last) & " ") = 0 Then Exit Do
        last = last - 1
    Loop
    If last > first And words(last) = "and" Then last = last - 1      ' "Smith & Co."
    For i = first To last
        If Len(out) > 0 Then out = out & " "
        out = out & words(i)
    Next i
    NormalName = out
End Function

' Lower-case words of letters and digits, one space apart.
Public Function PlainWords(ByVal text As String) As String
    Dim i As Long, code As Long, ch As String, out As String, gap As Boolean
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        code = AscW(ch) And &HFFFF&
        If code >= 65 And code <= 90 Then
            ch = LCase$(ch)
        ElseIf (code >= 97 And code <= 122) Or (code >= 48 And code <= 57) Then
            ' kept as it is
        ElseIf code >= 192 And code <= 255 Then
            ch = Mid$(PLAIN_LETTERS, code - 191, 1)
        ElseIf ch = "&" Then
            ch = " and "
        ElseIf ch = "." Or ch = "'" Or code = 8216 Or code = 8217 Then
            ch = ""                                   ' U.S. is us, Women's is womens
        ElseIf code > 255 And (code < 8192 Or code > 12351) Then
            ch = LCase$(ch)                           ' letters of other scripts
        Else
            ch = " "
        End If
        out = out & ch
    Next i
    Do While InStr(out, "  ") > 0
        out = Replace(out, "  ", " ")
    Loop
    PlainWords = Trim$(out)
End Function

' How alike two normal names are, 0 to 100: the better of shared words and spelling.
Public Function Similarity(ByVal a As String, ByVal b As String) As Long
    Dim byWords As Long, bySpelling As Long
    a = NormalName(a)
    b = NormalName(b)
    If Len(a) = 0 Or Len(b) = 0 Then Exit Function
    byWords = WordScore(SharedWords(a, b), WordCount(a), WordCount(b))
    bySpelling = SpellingScore(a, b)
    Similarity = byWords
    If bySpelling > byWords Then Similarity = bySpelling
End Function

Public Function WordScore(ByVal common As Long, ByVal countA As Long, ByVal countB As Long) As Long
    If countA + countB > 0 Then WordScore = (200 * common) \ (countA + countB)
End Function

' How many different words a normal name has.
Public Function WordCount(ByVal s As String) As Long
    WordCount = DifferentWords(s).Count
End Function

Public Function DifferentWords(ByVal s As String) As Collection
    Dim words As Variant, i As Long, seen As String, out As Collection
    Set out = New Collection
    words = Split(s, " ")
    seen = " "
    For i = 0 To UBound(words)
        If InStr(seen, " " & words(i) & " ") = 0 Then
            out.Add words(i)
            seen = seen & words(i) & " "
        End If
    Next i
    Set DifferentWords = out
End Function

Private Function SharedWords(ByVal a As String, ByVal b As String) As Long
    Dim words As Collection, i As Long, n As Long
    Set words = DifferentWords(a)
    For i = 1 To words.Count
        If InStr(" " & b & " ", " " & words.Item(i) & " ") > 0 Then n = n + 1
    Next i
    SharedWords = n
End Function

' 100 less the share of letters that must change to turn one name into the other.
Public Function SpellingScore(ByVal a As String, ByVal b As String) As Long
    Dim la As Long, lb As Long, i As Long, j As Long, prev() As Long, cur() As Long, best As Long, longer As Long, chA As String
    la = Len(a)
    lb = Len(b)
    longer = la
    If lb > la Then longer = lb
    If longer = 0 Then Exit Function
    ReDim prev(0 To lb)
    ReDim cur(0 To lb)
    For j = 0 To lb
        prev(j) = j
    Next j
    For i = 1 To la
        cur(0) = i
        chA = Mid$(a, i, 1)
        For j = 1 To lb
            best = prev(j - 1)
            If chA <> Mid$(b, j, 1) Then best = best + 1
            If prev(j) + 1 < best Then best = prev(j) + 1
            If cur(j - 1) + 1 < best Then best = cur(j - 1) + 1
            cur(j) = best
        Next j
        For j = 0 To lb
            prev(j) = cur(j)
        Next j
    Next i
    SpellingScore = (100 * (longer - prev(lb))) \ longer
End Function

' ---------------------------------------------------------------- people

Private Function Bare(ByVal word As String) As String
    Bare = " " & LCase$(Replace(Replace(word, ".", ""), ",", "")) & " "
End Function

' "Prof. Dee van Lane, Esq." as Prefix, First and Last. "Lane, Dee" is turned round.
Public Function SplitPerson(ByVal text As String) As TMMap
    Dim s As String, p As Long, tail As String, words As Variant, i As Long, first As Long, last As Long
    Dim prefix As String, given As String, family As String, suffix As String
    s = Trim$(Replace(Replace(Replace(text, vbCr, " "), vbLf, " "), vbTab, " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    p = InStr(s, ",")
    Do While p > 0
        tail = Trim$(Mid$(s, p + 1))
        If IsSuffixList(tail) Then
            If InStr(KEPT_SUFFIXES, Bare(tail)) > 0 Then suffix = " " & tail
            s = Trim$(Left$(s, p - 1))
            p = 0
        ElseIf InStr(tail, ",") > 0 Then
            s = Trim$(Left$(s, p - 1)) & " " & tail       ' several commas: read left to right
            p = InStr(s, ",")
        ElseIf IsFamilyName(Left$(s, p - 1)) Then
            s = tail & " " & Trim$(Left$(s, p - 1))
            p = 0
        Else
            s = Trim$(Left$(s, p - 1))                    ' "Ann Poe, Legal Director"; see AfterName
            p = 0
        End If
    Loop
    words = Split(s, " ")
    last = UBound(words)
    Do While first < last
        If InStr(PREFIXES, Bare(words(first))) = 0 Then Exit Do
        If Len(prefix) > 0 Then prefix = prefix & " "
        prefix = prefix & words(first)
        first = first + 1
    Loop
    Do While last > first
        If InStr(DROPPED_SUFFIXES, Bare(words(last))) = 0 Then Exit Do
        last = last - 1
    Loop
    If last >= first Then given = words(first)
    For i = first + 1 To last
        If i < last And Len(family) = 0 And (Len(Replace(words(i), ".", "")) = 1) Then
            given = given & " " & words(i)                ' a middle initial
        Else
            If Len(family) > 0 Then family = family & " "
            family = family & words(i)
        End If
    Next i
    Set SplitPerson = CB_Schema.RowOf("Prefix", prefix, "FirstName", given, "LastName", family & suffix)
End Function

' Whether the words before a comma are only a last name: one word, or "van der Berg".
Private Function IsFamilyName(ByVal s As String) As Boolean
    s = Trim$(s)
    IsFamilyName = (InStr(s, " ") = 0)
    If Not IsFamilyName Then IsFamilyName = InStr(FAMILY_STARTS, Bare(Left$(s, InStr(s, " ") - 1))) > 0
End Function

' What follows a full name and a comma when it isn't part of the name: the "Legal Director" of
' "Ann Poe, Legal Director".
Public Function AfterName(ByVal text As String) As String
    Dim p As Long, tail As String
    p = InStr(text, ",")
    If p = 0 Then Exit Function
    tail = Trim$(Mid$(text, p + 1))
    If InStr(tail, ",") > 0 Or IsSuffixList(tail) Or IsFamilyName(Left$(text, p - 1)) Then Exit Function
    AfterName = tail
End Function

' Whether two names can be one person: the same, one with less of the name, or the same last name
' with a matching initial.
Public Function SamePerson(ByVal a As String, ByVal b As String) As Boolean
    Dim x As Variant, y As Variant
    a = NormalPerson(a)
    b = NormalPerson(b)
    If Len(a) = 0 Or Len(b) = 0 Or a = b Then
        SamePerson = True
        Exit Function
    End If
    If InStr(" " & a & " ", " " & b & " ") > 0 Or InStr(" " & b & " ", " " & a & " ") > 0 Then
        SamePerson = True
        Exit Function
    End If
    x = Split(a, " ")
    y = Split(b, " ")
    If x(UBound(x)) <> y(UBound(y)) Then Exit Function
    If Len(x(0)) = 1 Or Len(y(0)) = 1 Then
        SamePerson = (Left$(x(0), 1) = Left$(y(0), 1))
    Else
        SamePerson = (x(0) = y(0))
    End If
End Function

Private Function IsSuffixList(ByVal s As String) As Boolean
    Dim words As Variant, i As Long
    words = Split(Trim$(Replace(s, ",", " ")), " ")
    If UBound(words) < 0 Then
        IsSuffixList = True
        Exit Function
    End If
    For i = 0 To UBound(words)
        If Len(words(i)) > 0 And InStr(DROPPED_SUFFIXES & KEPT_SUFFIXES, Bare(words(i))) = 0 Then Exit Function
    Next i
    IsSuffixList = True
End Function

' Prefix, first and last name together, as shown in lists.
Public Function FullName(ByVal person As TMMap) As String
    FullName = Trim$(Trim$(person.GetText("Prefix") & " " & person.GetText("FirstName")) & " " & person.GetText("LastName"))
End Function

' A person's name without prefix or suffix, for comparing.
Public Function NormalPerson(ByVal text As String) As String
    Dim p As TMMap
    Set p = SplitPerson(text)
    NormalPerson = PlainWords(p.GetText("FirstName") & " " & p.GetText("LastName"))
End Function

Public Function HasPrefix(ByVal text As String) As Boolean
    HasPrefix = Len(SplitPerson(text).GetText("Prefix")) > 0
End Function

' ---------------------------------------------------------------- email addresses

' Every email address in the text, lower case, each once.
Public Function EmailsIn(ByVal text As String) As Collection
    Dim out As Collection, words As Variant, i As Long, s As String, seen As String, one As String
    Set out = New Collection
    s = LCase$(text)
    For i = 1 To Len("<>()[]{}"";,:|" & vbCr & vbLf & vbTab)
        s = Replace(s, Mid$("<>()[]{}"";,:|" & vbCr & vbLf & vbTab, i, 1), " ")
    Next i
    s = Replace(s, ChrW$(160), " ")
    words = Split(s, " ")
    seen = " "
    For i = 0 To UBound(words)
        one = words(i)
        Do While Right$(one, 1) = "." Or Right$(one, 1) = "'"
            one = Left$(one, Len(one) - 1)
        Loop
        If IsEmail(one) And InStr(seen, " " & one & " ") = 0 Then
            out.Add one
            seen = seen & one & " "
        End If
    Next i
    Set EmailsIn = out
End Function

Public Function IsEmail(ByVal s As String) As Boolean
    Dim p As Long, domain As String
    p = InStr(s, "@")
    If p < 2 Or InStr(p + 1, s, "@") > 0 Or InStr(s, " ") > 0 Then Exit Function
    domain = Mid$(s, p + 1)
    If Left$(domain, 1) = "." Or Right$(domain, 1) = "." Or InStr(s, "..") > 0 Then Exit Function
    IsEmail = InStr(domain, ".") > 0
End Function

Public Function EmailDomain(ByVal email As String) As String
    If InStr(email, "@") > 0 Then EmailDomain = LCase$(Mid$(email, InStr(email, "@") + 1))
End Function

' The host of a web address, without www.
Public Function SiteDomain(ByVal url As String) As String
    Dim s As String, i As Long
    s = LCase$(Trim$(url))
    If InStr(s, "://") > 0 Then s = Mid$(s, InStr(s, "://") + 3)
    For i = 1 To Len(s)
        If InStr("/?#:", Mid$(s, i, 1)) > 0 Then
            s = Left$(s, i - 1)
            Exit For
        End If
    Next i
    If Left$(s, 4) = "www." Then s = Mid$(s, 5)
    If InStr(s, ".") > 0 Then SiteDomain = s
End Function

' A short number that changes when the text does. start = the checksum of the text before it.
Public Function Checksum(ByVal text As String, Optional ByVal start As Long = 7) As Long
    Dim i As Long
    Checksum = start
    For i = 1 To Len(text)
        Checksum = (Checksum * 131 + (AscW(Mid$(text, i, 1)) And &HFFFF&)) Mod 15485863
    Next i
End Function
