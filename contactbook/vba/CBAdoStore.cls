VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBAdoStore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The contact book in an Access database file, through ADO. The only module that touches ADO.
' Values always go in as parameters. Empty text is stored as Null and read back as "".
Option Explicit

Private Const AD_INTEGER As Long = 3
Private Const AD_TEXT As Long = 202              ' adVarWChar
Private Const AD_LONG_TEXT As Long = 203         ' adLongVarWChar
Private Const AD_INPUT As Long = 1
Private Const AD_CMD_TEXT As Long = 1
Private Const DAO_VERSION_120 As Long = 128
Private Const DAO_LOCALE As String = ";LANGID=0x0409;CP=1252;COUNTRY=0"

' Tests put a stand-in here; on the PC it stays Nothing and the real objects are used.
Public Factory As Object

Private mConn As Object
Private mPath As String
Private mChanging As Boolean
Private mVersion As Long                         ' of the open book: CB_Schema.BOOK_VERSION, or older while it is upgraded
Private mUpgradeCopy As String

Private Function NewObject(ByVal progId As String) As Object
    If Factory Is Nothing Then
        Set NewObject = CreateObject(progId)
    Else
        Set NewObject = Factory.Make(progId)
    End If
End Function

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CBAdoStore", text
End Sub

' ---------------------------------------------------------------- the file

Public Function Path() As String
    Path = mPath
End Function

' Version 16 or 12 of the engine. Pooling is off so that closing really lets go of the file.
Private Function ConnectText(ByVal version As Long, ByVal dbPath As String) As String
    ConnectText = "Provider=Microsoft.ACE.OLEDB." & version & ".0;Data Source=" & dbPath & ";OLE DB Services=-2;"
End Function

' Opens a book. An older one is copied and then brought up to date first.
Public Sub Connect(ByVal dbPath As String)
    Dim failure As String
    mUpgradeCopy = ""
    OpenBook dbPath
    If mVersion = CB_Schema.BOOK_VERSION Then Exit Sub
    On Error GoTo Failed
    Upgrade
    Exit Sub
Failed:
    failure = Err.Description
    On Error GoTo 0
    Disconnect
    If Len(mUpgradeCopy) > 0 Then failure = "Couldn't bring " & TM_Util.PathName(dbPath) & " up to date: " & failure & " A copy from before is " & mUpgradeCopy & "."
    Fail failure
End Sub

' Where the copy went when Connect brought an older book up to date, or "".
Public Function UpgradeCopy() As String
    UpgradeCopy = mUpgradeCopy
End Function

Private Sub OpenBook(ByVal dbPath As String)
    Dim why As String
    If Not TM_Util.FileExists(dbPath) Then Fail "Can't find the contact book " & dbPath & "."
    Disconnect
    If Not TryConnect(16, dbPath, why) Then
        If Not TryConnect(12, dbPath, why) Then Fail "Can't open the contact book " & dbPath & ": " & why
    End If
    mPath = dbPath
    mVersion = ReadVersion()
    If mVersion > 0 And mVersion <= CB_Schema.BOOK_VERSION Then Exit Sub
    Disconnect
    If mVersion = 0 Then Fail TM_Util.PathName(dbPath) & " is a database, but not a contact book."
    Fail TM_Util.PathName(dbPath) & " was made by a newer version of these macros. Install that version to open it."
End Sub

' 0 when the file isn't a contact book. The first version kept no version row.
Private Function ReadVersion() As Long
    Dim counters As Collection, i As Long, version As Long
    On Error GoTo Missing
    Set counters = Fetch("SELECT * FROM [Counters]", New Collection, "")
    If counters.Count = 0 Then Exit Function
    version = 1
    For i = 1 To counters.Count
        If counters.Item(i).GetText("TableName") = CB_Schema.VERSION_ROW Then version = CLng(counters.Item(i).Item("LastID"))
    Next i
    ReadVersion = version
    Exit Function
Missing:
    ReadVersion = 0
End Function

' Tables and columns first, each only if it isn't there yet; then, together, what goes in them and
' the version. If it is cut off, the version is still the old one, and opening the book again
' does the rest.
Private Sub Upgrade()
    Dim steps As Collection, i As Long, fromVersion As Long
    fromVersion = mVersion
    mUpgradeCopy = BackUp()
    Set steps = CB_Schema.UpgradeSteps(fromVersion)
    For i = 1 To steps.Count
        If Not Answers(steps.Item(i).GetText("Probe")) Then mConn.Execute steps.Item(i).GetText("Statement")
    Next i
    mVersion = CB_Schema.BOOK_VERSION
    BeginChange
    AddCounters fromVersion, mVersion
    CB_Schema.SeedNew Me, fromVersion
    WriteVersion fromVersion > 1
    CommitChange
End Sub

Private Function Answers(ByVal probe As String) As Boolean
    Dim rs As Object
    On Error GoTo No
    Set rs = mConn.Execute(probe)
    CloseObject rs
    Answers = True
No:
End Function

' A counter for each table that came after fromVersion.
Private Sub AddCounters(ByVal fromVersion As Long, ByVal version As Long)
    Dim names As Variant, i As Long
    names = CB_Schema.Tables()
    For i = 0 To UBound(names)
        If CB_Schema.TableVersion(names(i)) > fromVersion And CB_Schema.TableVersion(names(i)) <= version Then
            Run "INSERT INTO [Counters] ([TableName], [LastID]) VALUES (?, ?)", Args2(names(i), CB_Schema.FirstId(names(i)) - 1)
        End If
    Next i
End Sub

Private Sub WriteVersion(ByVal hasRow As Boolean)
    If hasRow Then
        Run "UPDATE [Counters] SET [LastID] = ? WHERE [TableName] = ?", Args2(mVersion, CB_Schema.VERSION_ROW)
    ElseIf mVersion > 1 Then
        Run "INSERT INTO [Counters] ([TableName], [LastID]) VALUES (?, ?)", Args2(CB_Schema.VERSION_ROW, mVersion)
    End If
End Sub

Private Function TryConnect(ByVal version As Long, ByVal dbPath As String, ByRef why As String) As Boolean
    Dim cn As Object
    On Error GoTo Failed
    Set cn = NewObject("ADODB.Connection")
    If Factory Is Nothing Then
        cn.Open ConnectText(version, dbPath)
    Else
        cn.OpenIt ConnectText(version, dbPath)
    End If
    Set mConn = cn
    TryConnect = True
    Exit Function
Failed:
    why = why & "[" & version & "] " & Err.Description & " "
End Function

' A new, empty book with its starting tags, maps and settings. Refuses a file that exists.
Public Sub CreateNew(ByVal dbPath As String)
    MakeBook dbPath, CB_Schema.BOOK_VERSION
End Sub

' A book of an older version is only for the self-test, to see it upgraded.
Public Sub MakeBook(ByVal dbPath As String, ByVal version As Long)
    Dim why As String, statements As Collection, i As Long, failure As String
    If TM_Util.FileExists(dbPath) Then Fail TM_Util.PathName(dbPath) & " already exists. Open it instead, or choose another name."
    Disconnect
    If Not TryCreate(16, dbPath, why) Then
        If Not TryCreate(12, dbPath, why) Then
            If Not TryDao(dbPath, why) Then Fail "Can't make a database at " & dbPath & ": " & why
        End If
    End If
    On Error GoTo Failed
    If Not TryConnect(16, dbPath, why) Then
        If Not TryConnect(12, dbPath, why) Then Fail why
    End If
    mPath = dbPath
    mVersion = version
    mUpgradeCopy = ""
    Set statements = CB_Schema.CreateStatements(version)
    For i = 1 To statements.Count
        mConn.Execute statements.Item(i)
    Next i
    BeginChange
    AddCounters 0, version
    WriteVersion False
    CB_Schema.SeedDefaults Me, version
    CommitChange
    Exit Sub
Failed:
    failure = Err.Description
    On Error Resume Next
    UndoChange
    Disconnect
    Kill dbPath                       ' the half-made file this call just created
    On Error GoTo 0
    Fail "Couldn't set up the new contact book: " & failure
End Sub

Private Function TryCreate(ByVal version As Long, ByVal dbPath As String, ByRef why As String) As Boolean
    Dim cat As Object
    On Error GoTo Failed
    Set cat = NewObject("ADOX.Catalog")
    ' The plain text that the work-PC check proves; the pooling option is only for opening.
    cat.Create "Provider=Microsoft.ACE.OLEDB." & version & ".0;Data Source=" & dbPath & ";"
    On Error Resume Next
    CloseObject cat.ActiveConnection
    Set cat = Nothing
    TryCreate = True
    Exit Function
Failed:
    why = why & "[ADOX " & version & "] " & Err.Description & " "
End Function

Private Function TryDao(ByVal dbPath As String, ByRef why As String) As Boolean
    Dim db As Object
    On Error GoTo Failed
    Set db = NewObject("DAO.DBEngine.120").CreateDatabase(dbPath, DAO_LOCALE, DAO_VERSION_120)
    CloseObject db
    TryDao = True
    Exit Function
Failed:
    why = why & "[DAO] " & Err.Description
End Function

Private Sub CloseObject(ByVal o As Object)
    If Factory Is Nothing Then
        o.Close
    Else
        o.CloseIt
    End If
End Sub

Public Sub Disconnect()
    If mConn Is Nothing Then Exit Sub
    On Error Resume Next
    If mChanging Then mConn.RollbackTrans
    mChanging = False
    CloseObject mConn
    Set mConn = Nothing
End Sub

Private Sub Class_Terminate()
    Disconnect
End Sub

' Copies the file beside itself, dated, and returns the copy's path. The connection is closed
' for the copy, so everything is in the file and nothing holds it.
Public Function BackUp() As String
    Dim stem As String, target As String, n As Long, failure As String
    If mChanging Then Fail "Can't back up in the middle of a change."
    stem = Left$(mPath, Len(mPath) - Len(TM_Util.PathSuffixLower(mPath))) & " " & CB_Schema.IsoDate(Now) & " " & Format$(Now, "hhnnss")
    target = stem & ".accdb"
    n = 1
    Do While TM_Util.FileExists(target)
        n = n + 1
        target = stem & " (" & n & ").accdb"
    Loop
    Disconnect
    On Error GoTo Failed
    CopyBook mPath, target
    On Error GoTo 0
    OpenBook mPath
    BackUp = target
    Exit Function
Failed:
    failure = Err.Description
    On Error GoTo 0
    OpenBook mPath
    Fail "Couldn't back up the contact book, so nothing was changed: " & failure
End Function

Private Sub CopyBook(ByVal source As String, ByVal target As String)
    If Factory Is Nothing Then
        FileCopy source, target
    Else
        Factory.CopyBook source, target
    End If
End Sub

' ---------------------------------------------------------------- statements

Private Function Args2(ByVal a As Variant, ByVal b As Variant) As Collection
    Dim out As Collection
    Set out = New Collection
    out.Add a
    out.Add b
    Set Args2 = out
End Function

' Whole numbers go in as Long, everything else as text; "" as Null.
Private Function Command(ByVal sql As String, ByVal args As Collection) As Object
    Dim cmd As Object, i As Long, v As Variant
    If mConn Is Nothing Then Fail "Open the contact book first."
    Set cmd = NewObject("ADODB.Command")
    Set cmd.ActiveConnection = mConn
    cmd.CommandType = AD_CMD_TEXT
    cmd.CommandText = sql
    For i = 1 To args.Count
        v = args.Item(i)
        If VarType(v) = vbString Then
            If Len(v) = 0 Then
                cmd.Parameters.Append cmd.CreateParameter("p" & i, AD_TEXT, AD_INPUT, 1, Null)
            ElseIf Len(v) <= 255 Then
                cmd.Parameters.Append cmd.CreateParameter("p" & i, AD_TEXT, AD_INPUT, 255, v)
            Else
                cmd.Parameters.Append cmd.CreateParameter("p" & i, AD_LONG_TEXT, AD_INPUT, Len(v), v)
            End If
        Else
            cmd.Parameters.Append cmd.CreateParameter("p" & i, AD_INTEGER, AD_INPUT, 4, CLng(v))
        End If
    Next i
    Set Command = cmd
End Function

Private Sub Run(ByVal sql As String, ByVal args As Collection)
    Dim cmd As Object
    Set cmd = Command(sql, args)
    cmd.Execute
End Sub

' The rows as TMMaps. table "" takes the columns as they come.
Private Function Fetch(ByVal sql As String, ByVal args As Collection, ByVal table As String) As Collection
    Dim out As Collection, cmd As Object, rs As Object, row As TMMap, i As Long, n As Long, names() As String, v As Variant, isNumber() As Boolean, cols As Variant
    Set out = New Collection
    Set cmd = Command(sql, args)
    Set rs = cmd.Execute
    n = rs.Fields.Count
    ReDim names(0 To n)
    ReDim isNumber(0 To n)
    For i = 0 To n - 1
        names(i) = rs.Fields(i).Name
    Next i
    If Len(table) > 0 Then
        cols = CB_Schema.Columns(table)
        For i = 0 To n - 1
            isNumber(i) = InStr(" " & Join(cols, " "), " " & names(i) & ":n") > 0
        Next i
    End If
    Do While Not AtEnd(rs)
        Set row = New TMMap
        For i = 0 To n - 1
            v = rs.Fields(i).Value
            If IsNull(v) Then
                If isNumber(i) Then
                    v = CLng(0)
                Else
                    v = ""
                End If
            ElseIf isNumber(i) Then
                v = CLng(v)
            End If
            row.Add names(i), v
        Next i
        out.Add row
        rs.MoveNext
    Loop
    CloseObject rs
    Set Fetch = out
End Function

Private Function AtEnd(ByVal rs As Object) As Boolean
    If Factory Is Nothing Then
        AtEnd = rs.EOF
    Else
        AtEnd = rs.IsEnd
    End If
End Function

' ---------------------------------------------------------------- the store members

Private Function SelectText(ByVal table As String) As String
    CB_Schema.Columns table                      ' an unknown table is an error here
    SelectText = "SELECT * FROM [" & table & "]"
End Function

Private Function Order(ByVal table As String) As String
    Order = " ORDER BY [" & CB_Schema.IdColumn(table) & "]"
End Function

Public Function Rows(ByVal table As String) As Collection
    Set Rows = Fetch(SelectText(table) & Order(table), New Collection, table)
End Function

Public Function RowsWith(ByVal table As String, ByVal column As String, ByVal value As Variant) As Collection
    Dim args As Collection, probe As TMMap
    ' Through CleanRow: an unknown column is an error, and a number column gets a number.
    Set probe = CB_Schema.CleanRow(table, CB_Schema.RowOf(column, value), False)
    Set args = New Collection
    If VarType(probe.Item(column)) = vbString And Len(probe.GetText(column)) = 0 Then
        Set RowsWith = Fetch(SelectText(table) & " WHERE [" & column & "] IS NULL" & Order(table), args, table)
    Else
        args.Add probe.Item(column)
        Set RowsWith = Fetch(SelectText(table) & " WHERE [" & column & "] = ?" & Order(table), args, table)
    End If
End Function

Public Function Find(ByVal table As String, ByVal id As Long) As TMMap
    Dim found As Collection, args As Collection
    Set args = New Collection
    args.Add id
    Set found = Fetch(SelectText(table) & " WHERE [" & CB_Schema.IdColumn(table) & "] = ?", args, table)
    Set Find = Nothing
    If found.Count > 0 Then Set Find = found.Item(1)
End Function

Public Function Insert(ByVal table As String, ByVal given As TMMap) As Long
    Dim row As TMMap, id As Long, last As Long, args As Collection, keys As Collection, i As Long, names As String, marks As String, mine As Boolean, failure As String
    Set row = CB_Schema.OnlyColumnsOf(table, CB_Schema.CleanRow(table, given, True), mVersion)
    mine = Not mChanging                         ' the ID and the row are saved together
    If mine Then BeginChange
    On Error GoTo Failed
    Set args = New Collection
    args.Add table
    last = CLng(Fetch("SELECT [LastID] FROM [Counters] WHERE [TableName] = ?", args, "").Item(1).Item("LastID"))
    id = row.Item(CB_Schema.IdColumn(table))
    If id = 0 Then id = last + 1
    If id > last Then Run "UPDATE [Counters] SET [LastID] = ? WHERE [TableName] = ?", Args2(id, table)
    row.Add CB_Schema.IdColumn(table), id
    Set args = New Collection
    Set keys = row.Keys()
    For i = 1 To keys.Count
        If i > 1 Then
            names = names & ", "
            marks = marks & ", "
        End If
        names = names & "[" & keys.Item(i) & "]"
        marks = marks & "?"
        args.Add row.Item(keys.Item(i))
    Next i
    Run "INSERT INTO [" & table & "] (" & names & ") VALUES (" & marks & ")", args
    If mine Then CommitChange
    Insert = id
    Exit Function
Failed:
    failure = Err.Description
    If mine Then UndoChange
    Fail "Couldn't add to " & table & ": " & failure
End Function

Public Sub Update(ByVal table As String, ByVal id As Long, ByVal given As TMMap)
    Dim changes As TMMap, keys As Collection, i As Long, sets As String, args As Collection
    If Find(table, id) Is Nothing Then Fail "No " & table & " row has the ID " & id & "."
    Set changes = CB_Schema.CleanRow(table, given, False)
    Set keys = changes.Keys()
    Set args = New Collection
    For i = 1 To keys.Count
        If keys.Item(i) <> CB_Schema.IdColumn(table) Then
            If Len(sets) > 0 Then sets = sets & ", "
            sets = sets & "[" & keys.Item(i) & "] = ?"
            args.Add changes.Item(keys.Item(i))
        End If
    Next i
    If args.Count = 0 Then Exit Sub
    args.Add id
    Run "UPDATE [" & table & "] SET " & sets & " WHERE [" & CB_Schema.IdColumn(table) & "] = ?", args
End Sub

Public Sub Remove(ByVal table As String, ByVal id As Long)
    Dim args As Collection
    Set args = New Collection
    args.Add id
    Run "DELETE FROM [" & table & "] WHERE [" & CB_Schema.IdColumn(table) & "] = ?", args
End Sub

Public Sub BeginChange()
    If mConn Is Nothing Then Fail "Open the contact book first."
    If mChanging Then Fail "A change is already under way."
    mConn.BeginTrans
    mChanging = True
End Sub

Public Sub CommitChange()
    If Not mChanging Then Exit Sub
    mConn.CommitTrans
    mChanging = False
End Sub

Public Sub UndoChange()
    If Not mChanging Then Exit Sub
    mChanging = False
    mConn.RollbackTrans
End Sub
