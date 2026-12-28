Attribute VB_Name = "TM_View"
' The email viewer's workings, apart from its window (TMViewForm) and from Outlook
' (TMClassicOutlook.ReadEmail). It needs no other window: a caller builds, calls SaveFields with
' the report, and shows a TMViewForm on the report's folder.
' A build leaves viewer-data.txt beside its emails: which row each email came from and that row's
' filled-in cells as they were then, so the viewer never reads the workbook again and an old
' batch still shows the values it was built from.
Option Explicit

Private Const DATA_FILE As String = "viewer-data.txt"
Private Const FIRST_LINE As String = "TemplateMerge viewer data 1"

Public NextFolder As String      ' the batch TMForm wants shown once it has closed ("" = none)
Public FakeChoices As TMMap      ' tests set this, so the viewer's remembered choices stay off the PC

' ---------------------------------------------------------------- what a build saves

' Backslash, tab and line breaks written as \\ \t \r \n, so every value stays on its line.
Private Function Escaped(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, vbTab, "\t")
    s = Replace(s, vbCr, "\r")
    Escaped = Replace(s, vbLf, "\n")
End Function

Private Function Unescaped(ByVal s As String) As String
    Dim out As New TMSb, i As Long, slash As Long
    i = 1
    Do
        slash = InStr(i, s, "\")
        If slash = 0 Or slash = Len(s) Then Exit Do
        out.Add Mid$(s, i, slash - i)
        Select Case Mid$(s, slash + 1, 1)
        Case "t": out.Add vbTab
        Case "r": out.Add vbCr
        Case "n": out.Add vbLf
        Case Else: out.Add Mid$(s, slash + 1, 1)
        End Select
        i = slash + 2
    Loop
    out.Add Mid$(s, i)
    Unescaped = out.Text()
End Function

' viewer-data.txt for a finished build: each email's file name and row, then the row's non-blank
' cells in the workbook's column order, under the headers as typed.
Public Function FieldsFile(ByVal report As TMReport) As String
    Dim out As New TMSb, rowsByNumber As New TMMap, row As TMRow, i As Long, key As Variant, value As String
    out.Add FIRST_LINE & vbLf
    For Each row In report.Batch.Rows
        rowsByNumber.Add CStr(row.Number), row
    Next row
    For i = 1 To report.Built.Count
        Set row = rowsByNumber.Item(CStr(report.BuiltRows.Item(i)))
        out.Add "Email" & vbTab & Escaped(TM_Util.PathName(report.Built.Item(i))) & vbTab & row.Number & vbLf
        For Each key In report.Batch.Headers
            value = row.Values.GetText(CStr(key))
            If Len(TM_Util.StripPy(value)) > 0 Then
                out.Add "Field" & vbTab & Escaped(report.Batch.HeaderLabels.GetText(CStr(key), CStr(key))) & _
                        vbTab & Escaped(value) & vbLf
            End If
        Next key
    Next i
    FieldsFile = out.Text()
End Function

' Writes viewer-data.txt into the build's folder. A failure is only a warning in the report: the
' emails themselves are already saved.
Public Sub SaveFields(ByVal report As TMReport)
    If Len(report.Folder) = 0 Or report.Batch Is Nothing Then Exit Sub
    On Error GoTo Failed
    TM_Util.WriteUtf8File TM_Util.PathJoin(report.Folder, DATA_FILE), FieldsFile(report)
    Exit Sub
Failed:
    report.Problems.Add TM_RowPlan.NewProblem("warning", "The viewer can't show the data entry fields for this " & _
                                              "build: " & Err.Description)
End Sub

' ---------------------------------------------------------------- reading a batch back

' UTF-8 bytes 0..last as text (a byte-order mark is dropped).
Private Function FromUtf8(ByRef b() As Byte, ByVal last As Long) As String
    Dim out As New TMSb, i As Long, k As Long, c As Long, more As Long
    If last >= 2 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then i = 3
    End If
    Do While i <= last
        c = b(i)
        If c < &H80 Then
            more = 0
        ElseIf c < &HE0 Then
            more = 1
            c = c And &H1F
        ElseIf c < &HF0 Then
            more = 2
            c = c And &HF
        Else
            more = 3
            c = c And &H7
        End If
        For k = 1 To more
            If i + k <= last Then c = c * 64 + (b(i + k) And &H3F)
        Next k
        i = i + 1 + more
        If c < &H10000 Then
            out.Add ChrW$(c)
        Else
            c = c - &H10000
            out.Add ChrW$(&HD800& + c \ &H400&) & ChrW$(&HDC00& + (c And &H3FF&))
        End If
    Loop
    FromUtf8 = out.Text()
End Function

' A file TM_Util.WriteUtf8File wrote: UTF-8, or UTF-16 where VBA couldn't open the path.
Public Function ReadTextFile(ByVal p As String) As String
    Dim f As Integer, b() As Byte, last As Long, fs As Object, ts As Object
    On Error GoTo Fallback
    f = FreeFile
    Open p For Binary Access Read As #f
    last = LOF(f) - 1
    If last >= 0 Then
        ReDim b(0 To last)
        Get #f, , b
    End If
    Close #f
    If last >= 0 Then ReadTextFile = FromUtf8(b, last)
    Exit Function
Fallback:
    Close #f                             ' no error when it never opened
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set ts = fs.OpenTextFile(p, 1, False, -1)
    ReadTextFile = ts.ReadAll
    ts.Close
End Function

' Names of the .oft and .msg files in folder, sorted. FileSystemObject first: Dir$ can't give
' names outside the Windows code page.
Private Function EmailFiles(ByVal folder As String) As Collection
    Dim names As New Collection, fs As Object, file As Object, nm As String
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    Err.Clear
    On Error GoTo 0
    If Not fs Is Nothing Then
        For Each file In fs.GetFolder(folder).Files
            If IsEmailName(file.Name) Then names.Add CStr(file.Name)
        Next file
    Else
        nm = Dir$(TM_Util.PathJoin(folder, "*"))
        Do While Len(nm) > 0
            If IsEmailName(nm) Then names.Add nm
            nm = Dir$()
        Loop
    End If
    Set EmailFiles = TM_Util.SortedList(names)
End Function

' Outlook and Office leave "~$name" lock files beside files that are open.
Private Function IsEmailName(ByVal nm As String) As Boolean
    Dim suffix As String
    If Left$(nm, 2) = "~$" Then Exit Function
    suffix = TM_Util.PathSuffixLower(nm)
    IsEmailName = (suffix = ".oft" Or suffix = ".msg")
End Function

Private Sub AddField(ByVal entry As TMMap, ByVal label As String, ByVal value As String)
    Dim labels As Collection, values As Collection
    Set labels = entry.Item("Labels")
    Set values = entry.Item("Values")
    labels.Add label
    values.Add value
End Sub

' viewer-data.txt of folder with plain line feeds; "" when it is missing or can't be read.
Private Function DataText(ByVal folder As String) As String
    Dim path As String
    path = TM_Util.PathJoin(folder, DATA_FILE)
    If Not TM_Util.FileExists(path) Then Exit Function
    On Error Resume Next
    DataText = Replace(ReadTextFile(path), vbCr, "")
End Function

Private Function NewEntry(ByVal path As String, ByVal rowText As String) As TMMap
    Dim e As New TMMap
    e.Add "Path", path
    e.Add "Row", rowText
    e.Add "Labels", New Collection
    e.Add "Values", New Collection
    Set NewEntry = e
End Function

' The emails in folder: those of viewer-data.txt that are still there, in workbook order, then any
' other .oft/.msg by name (Row "" and no fields). Each entry: Path, Row, Labels, Values.
Public Function LoadBatch(ByVal folder As String) As Collection
    Dim out As New Collection, files As Collection, onDisk As New TMMap, listed As New TMMap, nm As Variant
    Dim lines As Variant, parts As Variant, i As Long, entry As TMMap, key As String, text As String
    Set LoadBatch = out
    If Not TM_Util.FolderExists(folder) Then Exit Function
    Set files = EmailFiles(folder)
    For Each nm In files
        onDisk.Add TM_Util.Casefold(CStr(nm)), CStr(nm)
    Next nm
    text = DataText(folder)
    If Left$(text, Len(FIRST_LINE) + 1) = FIRST_LINE & vbLf Then
        lines = Split(text, vbLf)
        For i = 1 To UBound(lines)
            parts = Split(lines(i), vbTab)
            If UBound(parts) >= 0 Then
                If parts(0) = "Email" Then
                    ' The fields that follow belong to this email, or to none when the line is damaged.
                    Set entry = Nothing
                    If UBound(parts) = 2 Then
                        ' A file that has gone, or is named twice, gets an entry that is never shown.
                        key = TM_Util.Casefold(Unescaped(parts(1)))
                        Set entry = NewEntry(TM_Util.PathJoin(folder, Unescaped(parts(1))), CStr(parts(2)))
                        If onDisk.Exists(key) And Not listed.Exists(key) Then
                            listed.Add key, True
                            entry.Add "Path", TM_Util.PathJoin(folder, onDisk.Item(key))
                            out.Add entry
                        End If
                    End If
                ElseIf parts(0) = "Field" And UBound(parts) = 2 Then
                    If Not entry Is Nothing Then AddField entry, Unescaped(parts(1)), Unescaped(parts(2))
                End If
            End If
        Next i
    End If
    For Each nm In files
        If Not listed.Exists(TM_Util.Casefold(CStr(nm))) Then out.Add NewEntry(TM_Util.PathJoin(folder, CStr(nm)), "")
    Next nm
End Function

' ---------------------------------------------------------------- what the window shows

Private Function WindowsLines(ByVal s As String) As String
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    WindowsLines = Replace(s, vbLf, vbCrLf)
End Function

' The email's name in the list: "Row 5 - jane@firm.com".
Public Function EntryTitle(ByVal entry As TMMap) As String
    EntryTitle = TM_Util.PathStem(entry.Item("Path"))
    If Len(entry.Item("Row")) > 0 Then EntryTitle = "Row " & entry.Item("Row") & " - " & EntryTitle
End Function

Public Function FieldsTitle(ByVal entry As TMMap) As String
    FieldsTitle = "Data entry fields"
    If Len(entry.Item("Row")) > 0 Then FieldsTitle = FieldsTitle & " (Recipients row " & entry.Item("Row") & ")"
End Function

' The side panel: each filled-in column's header with its value indented below it.
Public Function FieldsText(ByVal entry As TMMap) As String
    Dim out As New TMSb, i As Long, labels As Collection, values As Collection
    Set labels = entry.Item("Labels")
    Set values = entry.Item("Values")
    If labels.Count = 0 Then
        FieldsText = "No data entry fields were saved for this email. They are saved when a batch is built, so " & _
                     "batches built before the viewer was installed, and files added or renamed since, don't " & _
                     "have them. Build again to see them."
        Exit Function
    End If
    For i = 1 To labels.Count
        If i > 1 Then out.Add vbCrLf & vbCrLf
        out.Add labels.Item(i) & ":" & vbCrLf & "    " & _
                Replace(WindowsLines(values.Item(i)), vbCrLf, vbCrLf & "    ")
    Next i
    FieldsText = out.Text()
End Function

Private Sub AddLine(ByVal out As TMSb, ByVal label As String, ByVal values As Collection)
    If values.Count > 0 Then out.Add label & TM_Util.JoinList(values, "; ") & vbCrLf
End Sub

' The lines above the body. To and Attachments always show, so a missing one is noticed.
Public Function HeaderText(ByVal email As TMEmail) As String
    Dim out As New TMSb
    If email.Info.ToList.Count > 0 Then
        AddLine out, "To: ", email.Info.ToList
    Else
        out.Add "To: (none)" & vbCrLf
    End If
    AddLine out, "CC: ", email.Info.CcList
    AddLine out, "BCC: ", email.Info.BccList
    out.Add "Subject: " & email.Info.Subject & vbCrLf
    If email.Info.AttachmentNames.Count > 0 Then
        out.Add "Attachments: " & TM_Util.JoinList(email.Info.AttachmentNames, "; ")
    Else
        out.Add "Attachments: (none)"
    End If
    HeaderText = out.Text()
End Function

' html with each cid: address replaced by its picture's file name. An unknown one is left as it is
' (it shows as a missing picture, as it would in Outlook).
Private Function WithPictures(ByVal html As String, ByVal images As TMMap) As String
    Dim out As New TMSb, lower As String, pos As Long, at As Long, stopAt As Long, id As String
    lower = LCase$(html)
    pos = 1
    Do
        at = InStr(pos, lower, "cid:")
        If at = 0 Then Exit Do
        stopAt = at + 4
        Do While stopAt <= Len(html)
            If InStr("""'()<> " & vbTab & vbCr & vbLf, Mid$(html, stopAt, 1)) > 0 Then Exit Do
            stopAt = stopAt + 1
        Loop
        id = Mid$(lower, at + 4, stopAt - at - 4)
        If images.Exists(id) Then
            out.Add Mid$(html, pos, at - pos) & images.GetText(id)
        Else
            out.Add Mid$(html, pos, stopAt - pos)
        End If
        pos = stopAt
    Loop
    out.Add Mid$(html, pos)
    WithPictures = out.Text()
End Function

' The email as a page for the web view. The byte-order mark makes it UTF-8 whatever charset the
' email names. The "saved from" line makes Windows treat the page as one from the internet, not as
' a trusted file on this PC, so nothing in an email can do more than a web page could. (Windows
' ignores that line in the rare case TM_Util.WriteUtf8File has to fall back to UTF-16: a temporary
' folder whose path has characters outside the PC's code page.) The added head lines choose the
' newest page engine and open links outside the viewer.
Public Function PageHtml(ByVal email As TMEmail) As String
    Dim html As String, at As Long, close1 As Long, extra As String
    extra = "<meta http-equiv=""X-UA-Compatible"" content=""IE=edge""><base target=""_blank"">"
    If email.Info.IsHtml Then
        html = WithPictures(email.Info.Html, email.Images)
    Else
        html = "<html><head></head><body><pre style=""white-space:pre-wrap;font-family:Consolas"">" & _
               TM_CellText.HtmlEscape(email.Body) & "</pre></body></html>"
    End If
    at = HeadTag(LCase$(html))
    If at > 0 Then close1 = InStr(at, html, ">")
    PageHtml = ChrW$(65279) & "<!-- saved from url=(0014)about:internet -->" & vbCrLf & _
               Left$(html, close1) & extra & Mid$(html, close1 + 1)
End Function

' Where <head ...> starts in lower-case html (not <header>); 0 when there is none.
Private Function HeadTag(ByVal lower As String) As Long
    Dim at As Long, nextChar As String
    at = InStr(lower, "<head")
    Do While at > 0
        nextChar = Mid$(lower, at + 5, 1)
        If nextChar = ">" Or TM_Util.IsSpace(nextChar) Then
            HeadTag = at
            Exit Function
        End If
        at = InStr(at + 5, lower, "<head")
    Loop
End Function

' ---------------------------------------------------------------- temporary pages

' Where the shown page and its pictures go; emptied when the viewer opens and closes.
Public Function PagesFolder() As String
    Dim temp As String
    temp = Environ$("TEMP")
    If Len(temp) = 0 Then temp = Environ$("TMPDIR")
    If Len(temp) = 0 Then temp = "/tmp"
    PagesFolder = TM_Util.PathJoin(temp, "TemplateMerge viewer")
End Function

' Deletes the viewer's own files (their names start with "view") and returns how many it found.
' A file still in use stays. (A Function, so it isn't offered in Outlook's list of macros.)
Public Function ClearPages() As Long
    Dim nm As String, names As New Collection, item As Variant
    On Error Resume Next
    nm = Dir$(TM_Util.PathJoin(PagesFolder(), "view*"))
    Do While Len(nm) > 0
        names.Add nm
        nm = Dir$()
    Loop
    For Each item In names
        Kill TM_Util.PathJoin(PagesFolder(), CStr(item))
    Next item
    ClearPages = names.Count
End Function

' ---------------------------------------------------------------- choosing a batch

' Asks for a folder of built emails with Excel's folder picker (Outlook has none), opened inside
' startFolder; "" when cancelled.
Public Function PickFolder(ByVal startFolder As String) As String
    Dim xl As Object
    On Error GoTo Done
    Set xl = TM_Excel.NewHiddenExcel()
    PickFolder = TM_Excel.PickFolder(xl, "Choose a folder of built emails", startFolder)
Done:
    TM_Excel.CloseExcel xl
End Function

' ---------------------------------------------------------------- opening the window, and its choices

' Shows a TMViewForm on folder. form is a new TMViewForm; ol a TMClassicOutlook that has been
' given its Application. The window doesn't block: Outlook and an email opened from it stay usable.
Public Sub OpenViewer(ByVal form As Object, ByVal folder As String, ByVal ol As Object)
    form.ShowBatch folder, ol
    form.Show 0                      ' vbModeless
    form.Started                     ' the web view loads its page once the window is on screen
End Sub

' A choice the viewer remembers on this PC ("" when never made).
Public Function Choice(ByVal key As String) As String
    If Not FakeChoices Is Nothing Then
        Choice = FakeChoices.GetText(key)
        Exit Function
    End If
    On Error Resume Next
    Choice = GetSetting("TemplateMerge", "Viewer", key, "")
End Function

Public Sub SetChoice(ByVal key As String, ByVal value As String)
    If Not FakeChoices Is Nothing Then
        FakeChoices.Add key, value
        Exit Sub
    End If
    On Error Resume Next
    SaveSetting "TemplateMerge", "Viewer", key, value
End Sub
