Attribute VB_Name = "CB_PcCheck"
' Contact book, step 1: checks what this PC allows, before anything is built on it.
' Run ContactBookCheck in Outlook (or Excel). It makes one scratch database in the Temp folder,
' uses it, deletes it, and asks three public court-record sites for one public page each. The
' results open in Notepad. It sends no email and no information about you, and changes no
' existing file.
Option Explicit

Private Const AD_INTEGER As Long = 3
Private Const AD_WCHAR As Long = 202
Private Const AD_PARAM_INPUT As Long = 1
Private Const AD_CMD_TEXT As Long = 1
Private Const DAO_VERSION_120 As Long = 128
Private Const DAO_LOCALE As String = ";LANGID=0x0409;CP=1252;COUNTRY=0"

' Tests put a stand-in here; on the PC it stays Nothing and the real objects are used.
Public CheckFactory As Object

Private mLines As String
Private mPassed As Long
Private mFailed As Long

Public Sub ContactBookCheck()
    Dim report As String, path As String, parts() As String, stem As String
    stem = Environ$("TEMP") & "\ContactBookCheck-" & Format$(Now, "yyyymmdd-hhnnss")
    report = Application.Name & " " & Application.Version & ", " & OfficeBits() & vbLf & RunPcCheck(stem & ".accdb")
    parts = Split(report, vbLf)
    path = stem & ".txt"
    If Not WriteReport(path, report) Then
        MsgBox Left$(report, 1000), vbInformation, "Contact book check"
        Exit Sub
    End If
    On Error Resume Next
    Shell "notepad.exe """ & path & """", vbNormalFocus
    On Error GoTo 0
    MsgBox "Done. " & parts(UBound(parts)) & "." & vbLf & vbLf & "The results are open in Notepad. Copy all of it and send it back." & _
        vbLf & "They are also in " & path, vbInformation, "Contact book check"
End Sub

' Writes the results as a text file; False when it can't.
Public Function WriteReport(ByVal path As String, ByVal report As String) As Boolean
    Dim n As Integer
    On Error GoTo Failed
    n = FreeFile
    Open path For Output As #n
    Print #n, Replace(report, vbLf, vbCrLf)
    Close #n
    WriteReport = True
    Exit Function
Failed:
End Function

' Runs every check and returns one line for each, then the totals.
Public Function RunPcCheck(ByVal dbPath As String) As String
    Dim cn As Object
    mLines = ""
    mPassed = 0
    mFailed = 0
    If CreateDatabase(dbPath) Then
        If OpenDatabase(dbPath, cn) Then CheckDatabase cn
        CloseQuietly cn
    End If
    RemoveScratch dbPath
    CheckSite "Supreme Court docket data (2017 on)", _
        "https://www.supremecourt.gov/RSS/Cases/JSON/25-566.json", "ProceedingsandOrder"
    CheckSite "Supreme Court older docket pages", _
        "https://www.supremecourt.gov/docketfiles/06-939.htm", "06-939"
    CheckSite "CourtListener", "https://www.courtlistener.com/api/rest/v4/", "courtlistener.com/api/rest"
    RunPcCheck = mLines & "Passed " & mPassed & "; failed " & mFailed
End Function

Private Sub Note(ByVal ok As Boolean, ByVal what As String, Optional ByVal detail As String = "")
    Dim s As String
    If ok Then
        mPassed = mPassed + 1
        s = "OK    "
    Else
        mFailed = mFailed + 1
        s = "FAIL  "
    End If
    s = s & what
    If Len(detail) > 0 Then s = s & ": " & OneLine(detail)
    mLines = mLines & s & vbLf
End Sub

Private Function OneLine(ByVal s As String) As String
    OneLine = Trim$(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " "))
End Function

Private Function NewObject(ByVal progId As String) As Object
    If CheckFactory Is Nothing Then
        Set NewObject = CreateObject(progId)
    Else
        Set NewObject = CheckFactory.Make(progId)
    End If
End Function

' Open, Close and EOF are VBA keywords, so a stand-in class can't have members with those names.
Private Sub OpenConnection(ByVal cn As Object, ByVal connectText As String)
    If CheckFactory Is Nothing Then
        cn.Open connectText
    Else
        cn.OpenIt connectText
    End If
End Sub

Private Sub OpenRequest(ByVal http As Object, ByVal url As String)
    If CheckFactory Is Nothing Then
        http.Open "GET", url, False
    Else
        http.OpenIt url
    End If
End Sub

Private Sub CloseObject(ByVal o As Object)
    If CheckFactory Is Nothing Then o.Close Else o.CloseIt
End Sub

Private Function AtEnd(ByVal rs As Object) As Boolean
    If CheckFactory Is Nothing Then AtEnd = rs.EOF Else AtEnd = rs.IsEnd
End Function

Private Function Provider(ByVal version As Long) As String
    Provider = "Microsoft.ACE.OLEDB." & version & ".0"
End Function

Private Function ConnectText(ByVal version As Long, ByVal dbPath As String) As String
    ConnectText = "Provider=" & Provider(version) & ";Data Source=" & dbPath & ";"
End Function

' Makes the empty database: ADOX with either engine name, then DAO.
Private Function CreateDatabase(ByVal dbPath As String) As Boolean
    Dim why As String
    If CreateWithAdox(16, dbPath, why) Then
        Note True, "Create database", "ADOX, " & Provider(16)
    ElseIf CreateWithAdox(12, dbPath, why) Then
        Note True, "Create database", "ADOX, " & Provider(12)
    ElseIf CreateWithDao(dbPath, why) Then
        Note True, "Create database", "DAO"
    Else
        Note False, "Create database", why
        Exit Function
    End If
    CreateDatabase = True
End Function

Private Function CreateWithAdox(ByVal version As Long, ByVal dbPath As String, ByRef why As String) As Boolean
    Dim cat As Object
    On Error GoTo Failed
    Set cat = NewObject("ADOX.Catalog")
    cat.Create ConnectText(version, dbPath)
    On Error Resume Next
    CloseObject cat.ActiveConnection
    Set cat = Nothing
    CreateWithAdox = True
    Exit Function
Failed:
    why = why & "[ADOX " & version & "] " & Err.Description & " "
End Function

Private Function CreateWithDao(ByVal dbPath As String, ByRef why As String) As Boolean
    Dim db As Object
    On Error GoTo Failed
    Set db = NewObject("DAO.DBEngine.120").CreateDatabase(dbPath, DAO_LOCALE, DAO_VERSION_120)
    CloseObject db
    CreateWithDao = True
    Exit Function
Failed:
    why = why & "[DAO] " & Err.Description
End Function

Private Function OpenDatabase(ByVal dbPath As String, ByRef cn As Object) As Boolean
    Dim why As String
    If OpenWith(16, dbPath, cn, why) Then
        Note True, "Open with ADO", Provider(16)
    ElseIf OpenWith(12, dbPath, cn, why) Then
        Note True, "Open with ADO", Provider(12)
    Else
        Note False, "Open with ADO", why
        Exit Function
    End If
    OpenDatabase = True
End Function

Private Function OpenWith(ByVal version As Long, ByVal dbPath As String, ByRef cn As Object, ByRef why As String) As Boolean
    On Error GoTo Failed
    Set cn = NewObject("ADODB.Connection")
    OpenConnection cn, ConnectText(version, dbPath)
    OpenWith = True
    Exit Function
Failed:
    why = why & "[" & version & "] " & Err.Description & " "
    Set cn = Nothing
End Function

Private Sub CheckDatabase(ByVal cn As Object)
    Dim accented As String
    Dim why As String
    Dim got As String
    accented = "Caf" & ChrW$(233) & " O'Brien " & ChrW$(8212) & " Test"

    If Not RunSql(cn, "CREATE TABLE Amici (AmicusID INTEGER NOT NULL CONSTRAINT PK_Amici PRIMARY KEY, AmicusName VARCHAR(255) NOT NULL)", why) Then
        Note False, "Create tables", why
        Exit Sub
    End If
    If Not RunSql(cn, "CREATE TABLE People (PersonID INTEGER NOT NULL CONSTRAINT PK_People PRIMARY KEY, AmicusID INTEGER NOT NULL CONSTRAINT FK_People_Amici REFERENCES Amici (AmicusID))", why) Then
        Note False, "Create tables", why
        Exit Sub
    End If
    Note True, "Create tables"

    If AddAmicus(cn, 10001, accented, why) Then
        got = ReadName(cn, 10001, why)
        If got = accented Then
            Note True, "Write and read back a name with accents"
        Else
            Note False, "Write and read back a name with accents", "read '" & got & "' " & why
        End If
    Else
        Note False, "Write and read back a name with accents", why
    End If

    why = ""
    Note Not RunSql(cn, "INSERT INTO People (PersonID, AmicusID) VALUES (10001, 99999)", why), _
        "Refuse a person whose amicus doesn't exist"

    CheckUndo cn
End Sub

' A half-finished import must be able to leave no trace.
Private Sub CheckUndo(ByVal cn As Object)
    Dim why As String
    Dim added As Boolean
    On Error GoTo Failed
    cn.BeginTrans
    added = AddAmicus(cn, 10002, "Undo me", why)
    cn.RollbackTrans
    If Not added Then
        Note False, "Undo an unfinished change", why
    Else
        Note Len(ReadName(cn, 10002, why)) = 0, "Undo an unfinished change", why
    End If
    Exit Sub
Failed:
    Note False, "Undo an unfinished change", Err.Description
End Sub

Private Function RunSql(ByVal cn As Object, ByVal sql As String, ByRef why As String) As Boolean
    On Error GoTo Failed
    cn.Execute sql
    RunSql = True
    Exit Function
Failed:
    why = Err.Description
End Function

Private Function AddAmicus(ByVal cn As Object, ByVal id As Long, ByVal amicusName As String, ByRef why As String) As Boolean
    Dim cmd As Object
    On Error GoTo Failed
    Set cmd = NewObject("ADODB.Command")
    Set cmd.ActiveConnection = cn
    cmd.CommandType = AD_CMD_TEXT
    cmd.CommandText = "INSERT INTO Amici (AmicusID, AmicusName) VALUES (?, ?)"
    cmd.Parameters.Append cmd.CreateParameter("id", AD_INTEGER, AD_PARAM_INPUT, 4, id)
    cmd.Parameters.Append cmd.CreateParameter("name", AD_WCHAR, AD_PARAM_INPUT, 255, amicusName)
    cmd.Execute
    AddAmicus = True
    Exit Function
Failed:
    why = Err.Description
End Function

' The stored name, or "" when there is no such row.
Private Function ReadName(ByVal cn As Object, ByVal id As Long, ByRef why As String) As String
    Dim rs As Object
    On Error GoTo Failed
    Set rs = cn.Execute("SELECT AmicusName FROM Amici WHERE AmicusID = " & id)
    If Not AtEnd(rs) Then ReadName = rs.Fields(0).Value
    CloseObject rs
    Exit Function
Failed:
    why = Err.Description
    ReadName = "(could not read)"
End Function

Private Sub CloseQuietly(ByVal cn As Object)
    If cn Is Nothing Then Exit Sub
    On Error Resume Next
    CloseObject cn
End Sub

Private Sub RemoveScratch(ByVal dbPath As String)
    On Error Resume Next
    If Len(Dir$(dbPath)) > 0 Then Kill dbPath
    If Len(Dir$(dbPath)) > 0 Then mLines = mLines & "Note  Still in use, safe to delete later: " & dbPath & vbLf
End Sub

' MSXML2.XMLHTTP uses the same proxy settings as the browser. A network block page can answer
' "200 OK", so the reply must also hold text only the real page has.
Private Sub CheckSite(ByVal what As String, ByVal url As String, ByVal marker As String)
    Dim http As Object
    Dim body As String
    On Error GoTo Failed
    Set http = NewObject("MSXML2.XMLHTTP.6.0")
    OpenRequest http, url
    http.send
    body = http.responseText
    If InStr(1, body, marker, vbTextCompare) > 0 Then
        Note True, what, "status " & http.Status
    Else
        Note False, what, "status " & http.Status & ", not the expected page; it starts: " & Left$(body, 150)
    End If
    Exit Sub
Failed:
    Note False, what, Err.Description
End Sub

Private Function OfficeBits() As String
    #If Win64 Then
        OfficeBits = "64-bit"
    #Else
        OfficeBits = "32-bit"
    #End If
End Function
