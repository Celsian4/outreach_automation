Attribute VB_Name = "TM_Util"
' Small helpers shared by every module: Python-compatible text rules, a string
' builder, path handling and file checks (with a fake file system for tests).
Option Explicit

Private mFake As Boolean
Private mFakeFiles As TMMap
Private mFakeFolders As TMMap
Private mFakeWritten As TMMap

' ---------------------------------------------------------------- characters

' The character's UTF-16 code unit as a positive number (AscW can be negative).
Public Function CodeOf(ByVal ch As String) As Long
    CodeOf = AscW(ch) And &HFFFF&
End Function

' The first `count` code points of s (a surrogate pair counts once).
Public Function LeftCodePoints(ByVal s As String, ByVal count As Long) As String
    Dim i As Long, n As Long, c As Long
    i = 1
    Do While i <= Len(s) And n < count
        c = CodeOf(Mid$(s, i, 1))
        If c >= &HD800& And c <= &HDBFF& And i < Len(s) Then
            i = i + 2
        Else
            i = i + 1
        End If
        n = n + 1
    Loop
    LeftCodePoints = Left$(s, i - 1)
End Function

' "yyyy-mm-dd hh" & sep & "mm" for a date (Format$ minutes codes differ between hosts).
Public Function DateStamp(ByVal d As Date, ByVal sep As String) As String
    DateStamp = Year(d) & "-" & Right$("0" & Month(d), 2) & "-" & Right$("0" & Day(d), 2) & " " & _
                Right$("0" & Hour(d), 2) & sep & Right$("0" & Minute(d), 2)
End Function

' A file's last-saved time, or Empty. Uses FileSystemObject first: VBA's FileDateTime only
' handles names in the PC's ANSI code page.
Public Function FileModified(ByVal p As String) As Variant
    Dim f As Object
    FileModified = Empty
    On Error Resume Next
    Set f = Fso()
    If Not f Is Nothing Then FileModified = f.GetFile(p).DateLastModified
    If IsEmpty(FileModified) Then
        Err.Clear
        FileModified = FileDateTime(p)
        If Err.Number <> 0 Then FileModified = Empty
    End If
    Err.Clear
End Function

' Python's str.isspace() for one character.
Public Function IsSpace(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = CodeOf(ch)
    Select Case c
    Case 9 To 13, 28 To 32, &H85&, &HA0&, &H1680&, &H2000& To &H200A&, &H2028&, &H2029&, &H202F&, &H205F&, &H3000&
        IsSpace = True
    End Select
End Function

' Python's \w for one character (ASCII letters, digits, "_", and letters beyond Latin-1 symbols).
Public Function IsWordChar(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = CodeOf(ch)
    Select Case c
    Case 48 To 57, 65 To 90, 97 To 122, 95
        IsWordChar = True
    Case &HAA&, &HB2&, &HB3&, &HB5&, &HB9&, &HBA&, &HBC& To &HBE&
        IsWordChar = True
    Case &HD7&, &HF7&
        IsWordChar = False
    Case Is >= &HC0&
        IsWordChar = Not IsSpace(ch)
    End Select
End Function

Public Function IsAsciiAlnum(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = CodeOf(ch)
    IsAsciiAlnum = (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122)
End Function

' [A-Za-z0-9_]
Public Function IsNameChar(ByVal ch As String) As Boolean
    IsNameChar = IsAsciiAlnum(ch) Or ch = "_"
End Function

' ---------------------------------------------------------------- text like Python

' " ".join(s.split())
Public Function CollapseSpace(ByVal s As String) As String
    Dim sb As New TMSb, i As Long, ch As String, pending As Boolean
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If IsSpace(ch) Then
            pending = (sb.Length() > 0)
        Else
            If pending Then sb.Add " "
            pending = False
            sb.Add ch
        End If
    Next i
    CollapseSpace = sb.Text
End Function

' s.strip()
Public Function StripPy(ByVal s As String) As String
    Dim a As Long, b As Long
    a = 1
    b = Len(s)
    Do While a <= b
        If Not IsSpace(Mid$(s, a, 1)) Then Exit Do
        a = a + 1
    Loop
    Do While b >= a
        If Not IsSpace(Mid$(s, b, 1)) Then Exit Do
        b = b - 1
    Loop
    StripPy = Mid$(s, a, b - a + 1)
End Function

' s.rstrip(chars)
Public Function RStripChars(ByVal s As String, ByVal chars As String) As String
    Dim b As Long
    b = Len(s)
    Do While b >= 1
        If InStr(1, chars, Mid$(s, b, 1), vbBinaryCompare) = 0 Then Exit Do
        b = b - 1
    Loop
    RStripChars = Left$(s, b)
End Function

' str.casefold() (LCase covers every case the engine meets; see build-decisions).
Public Function Casefold(ByVal s As String) As String
    Casefold = LCase$(s)
End Function

' model.normalise_name: all whitespace removed, case folded.
Public Function NormaliseName(ByVal s As String) As String
    Dim sb As New TMSb, i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not IsSpace(ch) Then sb.Add ch
    Next i
    NormaliseName = Casefold(sb.Text)
End Function

Public Function StartsWith(ByVal s As String, ByVal prefix As String) As Boolean
    StartsWith = (Left$(s, Len(prefix)) = prefix)
End Function

Public Function EndsWith(ByVal s As String, ByVal suffix As String) As Boolean
    If Len(suffix) > Len(s) Then Exit Function
    EndsWith = (Right$(s, Len(suffix)) = suffix)
End Function

' Items of c joined with sep.
Public Function JoinList(ByVal c As Collection, ByVal sep As String) As String
    Dim sb As New TMSb, item As Variant, first As Boolean
    first = True
    For Each item In c
        If Not first Then sb.Add sep
        sb.Add CStr(item)
        first = False
    Next item
    JoinList = sb.Text
End Function

Public Function CopyList(ByVal c As Collection) As Collection
    Dim out As New Collection, item As Variant
    For Each item In c
        out.Add item
    Next item
    Set CopyList = out
End Function

Public Function ListContains(ByVal c As Collection, ByVal s As String) As Boolean
    Dim item As Variant
    For Each item In c
        If CStr(item) = s Then
            ListContains = True
            Exit Function
        End If
    Next item
End Function

' A new list of text values sorted by code unit (Python's sorted() for these strings).
Public Function SortedList(ByVal c As Collection) As Collection
    Dim a() As String, n As Long, i As Long, j As Long, t As String, item As Variant
    Dim out As New Collection
    n = c.Count
    If n = 0 Then
        Set SortedList = out
        Exit Function
    End If
    ReDim a(1 To n)
    i = 0
    For Each item In c
        i = i + 1
        a(i) = CStr(item)
    Next item
    For i = 2 To n
        t = a(i)
        j = i - 1
        Do While j >= 1
            If StrComp(a(j), t, vbBinaryCompare) <= 0 Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next i
    For i = 1 To n
        out.Add a(i)
    Next i
    Set SortedList = out
End Function

' ---------------------------------------------------------------- paths

Public Function IsSep(ByVal ch As String) As Boolean
    IsSep = (ch = "\" Or ch = "/")
End Function

Private Function LastSep(ByVal p As String) As Long
    Dim i As Long
    For i = Len(p) To 1 Step -1
        If IsSep(Mid$(p, i, 1)) Then
            LastSep = i
            Exit Function
        End If
    Next i
End Function

' The separator a path uses: "/" when it has only forward slashes, else "\".
Public Function SepOf(ByVal p As String) As String
    If InStr(p, "/") > 0 And InStr(p, "\") = 0 Then SepOf = "/" Else SepOf = "\"
End Function

' Path(p).name
Public Function PathName(ByVal p As String) As String
    PathName = Mid$(p, LastSep(p) + 1)
End Function

' str(Path(p).parent) for the paths the engine meets.
Public Function PathParent(ByVal p As String) As String
    Dim i As Long
    i = LastSep(p)
    If i = 0 Then
        PathParent = "."
    ElseIf i = 1 Then
        PathParent = Left$(p, 1)
    ElseIf i = 3 And Mid$(p, 2, 1) = ":" Then
        PathParent = Left$(p, 3)
    Else
        PathParent = Left$(p, i - 1)
    End If
End Function

' Path(p).suffix, lower-cased.
Public Function PathSuffixLower(ByVal p As String) As String
    Dim nm As String, i As Long
    nm = PathName(p)
    i = InStrRev(nm, ".")
    If i <= 1 Or i = Len(nm) Then Exit Function
    PathSuffixLower = LCase$(Mid$(nm, i))
End Function

' Path(p).stem
Public Function PathStem(ByVal p As String) As String
    Dim nm As String, suffixLen As Long
    nm = PathName(p)
    suffixLen = Len(PathSuffixLower(p))
    PathStem = Left$(nm, Len(nm) - suffixLen)
End Function

Public Function IsAbsolutePath(ByVal p As String) As Boolean
    If Len(p) = 0 Then Exit Function
    If IsSep(Left$(p, 1)) Then
        IsAbsolutePath = True
    ElseIf Len(p) >= 3 Then
        IsAbsolutePath = (Mid$(p, 2, 1) = ":" And IsSep(Mid$(p, 3, 1)))
    End If
End Function

' basePath / part, with basePath's separator.
Public Function PathJoin(ByVal basePath As String, ByVal part As String) As String
    Dim sep As String
    sep = SepOf(basePath)
    If Len(basePath) = 0 Then
        PathJoin = part
    ElseIf IsSep(Right$(basePath, 1)) Then
        PathJoin = basePath & part
    Else
        PathJoin = basePath & sep & part
    End If
End Function

' model.resolve_path: absolute paths stay; others are joined to folder part by part
' (either separator; "." and empty parts dropped).
Public Function ResolvePath(ByVal folder As String, ByVal text As String) As String
    Dim i As Long, part As String, out As String, ch As String
    If IsAbsolutePath(text) Then
        ResolvePath = text
        Exit Function
    End If
    out = folder
    For i = 1 To Len(text) + 1
        If i <= Len(text) Then ch = Mid$(text, i, 1) Else ch = "/"
        If IsSep(ch) Then
            If part <> "" And part <> "." Then out = PathJoin(out, part)
            part = ""
        Else
            part = part & ch
        End If
    Next i
    ResolvePath = out
End Function

' ---------------------------------------------------------------- files

' Tests: from now on only these paths exist (files: list of paths; folders are implied).
Public Sub FakeFsOn(ByVal files As Collection)
    Dim item As Variant
    mFake = True
    Set mFakeFiles = New TMMap
    Set mFakeFolders = New TMMap
    Set mFakeWritten = New TMMap
    For Each item In files
        mFakeFiles.Add CStr(item), True
    Next item
End Sub

Public Sub FakeFsOff()
    mFake = False
End Sub

' Text written through WriteUtf8File while the fake file system is on (path -> text).
Public Function FakeWritten() As TMMap
    Set FakeWritten = mFakeWritten
End Function

Public Function FakeFolders() As TMMap
    Set FakeFolders = mFakeFolders
End Function

Private Function Fso() As Object
    On Error Resume Next
    Set Fso = CreateObject("Scripting.FileSystemObject")
    Err.Clear
End Function

Public Function FileExists(ByVal p As String) As Boolean
    Dim f As Object, attr As Long
    If mFake Then
        FileExists = mFakeFiles.Exists(p)
        Exit Function
    End If
    Set f = Fso()
    If Not f Is Nothing Then
        FileExists = f.FileExists(p)
        Exit Function
    End If
    On Error Resume Next
    attr = GetAttr(p)
    If Err.Number = 0 Then FileExists = ((attr And vbDirectory) = 0)
    Err.Clear
End Function

Public Function FolderExists(ByVal p As String) As Boolean
    Dim f As Object, attr As Long
    If mFake Then
        FolderExists = mFakeFolders.Exists(p)
        Exit Function
    End If
    Set f = Fso()
    If Not f Is Nothing Then
        FolderExists = f.FolderExists(p)
        Exit Function
    End If
    On Error Resume Next
    attr = GetAttr(p)
    If Err.Number = 0 Then FolderExists = ((attr And vbDirectory) <> 0)
    Err.Clear
End Function

' Creates p and any missing parents.
Public Sub MakeFolder(ByVal p As String)
    Dim parent As String, f As Object
    If FolderExists(p) Then Exit Sub
    parent = PathParent(p)
    If parent <> p And parent <> "." And Len(parent) > 0 Then
        If Not FolderExists(parent) Then MakeFolder parent
    End If
    If mFake Then
        mFakeFolders.Add p, True
        Exit Sub
    End If
    Set f = Fso()
    If Not f Is Nothing Then
        f.CreateFolder p
    Else
        MkDir p
    End If
End Sub

' UTF-8 bytes of s (no byte-order mark).
Public Function Utf8Bytes(ByVal s As String) As Variant
    Dim out() As Byte, n As Long, i As Long, c As Long, c2 As Long
    ReDim out(0 To Len(s) * 3 + 1)
    i = 1
    Do While i <= Len(s)
        c = CodeOf(Mid$(s, i, 1))
        If c >= &HD800& And c <= &HDBFF& And i < Len(s) Then
            c2 = CodeOf(Mid$(s, i + 1, 1))
            If c2 >= &HDC00& And c2 <= &HDFFF& Then
                c = &H10000 + (c - &HD800&) * &H400& + (c2 - &HDC00&)
                i = i + 1
            End If
        End If
        If c < &H80& Then
            out(n) = c
            n = n + 1
        ElseIf c < &H800& Then
            out(n) = &HC0& Or (c \ &H40&)
            out(n + 1) = &H80& Or (c And &H3F&)
            n = n + 2
        ElseIf c < &H10000 Then
            out(n) = &HE0& Or (c \ &H1000&)
            out(n + 1) = &H80& Or ((c \ &H40&) And &H3F&)
            out(n + 2) = &H80& Or (c And &H3F&)
            n = n + 3
        Else
            out(n) = &HF0& Or (c \ &H40000)
            out(n + 1) = &H80& Or ((c \ &H1000&) And &H3F&)
            out(n + 2) = &H80& Or ((c \ &H40&) And &H3F&)
            out(n + 3) = &H80& Or (c And &H3F&)
            n = n + 4
        End If
        i = i + 1
    Loop
    If n = 0 Then
        ReDim out(0 To 0)
        Utf8Bytes = out
        Exit Function
    End If
    ReDim Preserve out(0 To n - 1)
    Utf8Bytes = out
End Function

' Writes text as UTF-8; falls back to UTF-16 through FileSystemObject when VBA's own
' file statements can't open the path (names outside the Windows code page).
Public Sub WriteUtf8File(ByVal p As String, ByVal text As String)
    Dim f As Integer, b() As Byte, fs As Object, ts As Object
    If mFake Then
        mFakeWritten.Add p, text
        Exit Sub
    End If
    b = Utf8Bytes(text)
    On Error GoTo Fallback
    If FileExists(p) Then Kill p          ' Binary writes don't truncate an existing file
    f = FreeFile
    Open p For Binary Access Write As #f
    If Len(text) > 0 Then Put #f, , b
    Close #f
    Exit Sub
Fallback:
    On Error GoTo 0
    Set fs = Fso()
    If fs Is Nothing Then Err.Raise 75, "TM_Util", "Couldn't write " & p
    Set ts = fs.CreateTextFile(p, True, True)
    ts.Write text
    ts.Close
End Sub
