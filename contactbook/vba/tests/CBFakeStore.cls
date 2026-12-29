VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBFakeStore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The contact book in memory: same members and rules as CBAdoStore, for tests.
Option Explicit

Private mTables As TMMap       ' table name -> TMMap of ID text -> row
Private mLast As TMMap         ' table name -> last ID given out
Private mSavedTables As TMMap
Private mSavedLast As TMMap
Private mFailRemove As Long
Private mFailAfter As Long
Private mPath As String
Public BackUps As Long
Public CopyMade As String         ' as if opening had brought an older book up to date

Private Sub Class_Initialize()
    Dim names As Variant, i As Long, empt As TMMap
    Set mTables = New TMMap
    Set mLast = New TMMap
    names = CB_Schema.Tables()
    For i = 0 To UBound(names)
        Set empt = New TMMap
        mTables.Add names(i), empt
        mLast.Add names(i), CB_Schema.FirstId(names(i)) - 1
    Next i
End Sub

' Nothing is opened: only the path is kept.
Public Function Path() As String
    Path = mPath
End Function

Public Sub Connect(ByVal dbPath As String)
    mPath = dbPath
End Sub

Public Sub CreateNew(ByVal dbPath As String)
    mPath = dbPath
End Sub

Public Sub Disconnect()
    mPath = ""
End Sub

Public Function UpgradeCopy() As String
    UpgradeCopy = CopyMade
End Function

' The nth insert from now raises an error, like a lost connection.
Public Sub FailOnInsert(ByVal n As Long)
    mFailAfter = n
End Sub

' The nth removal from now raises one too.
Public Sub FailOnRemove(ByVal n As Long)
    mFailRemove = n
End Sub

Private Function CopyRow(ByVal row As TMMap) As TMMap
    Dim out As TMMap, k As Collection, i As Long
    Set out = New TMMap
    Set k = row.Keys()
    For i = 1 To k.Count
        out.Add k.Item(i), row.Item(k.Item(i))
    Next i
    Set CopyRow = out
End Function

Private Function Table(ByVal name As String) As TMMap
    If Not mTables.Exists(name) Then Err.Raise CB_Schema.CB_ERROR, , "There is no table named " & name & "."
    Set Table = mTables.Item(name)
End Function

Public Function Rows(ByVal tableName As String) As Collection
    Set Rows = Matching(tableName, "", "")
End Function

Public Function RowsWith(ByVal tableName As String, ByVal column As String, ByVal value As Variant) As Collection
    Set RowsWith = Matching(tableName, column, LCase$(CStr(value)))
End Function

' Copies of the rows with that value in column ("" = every row), in ID order.
Private Function Matching(ByVal tableName As String, ByVal column As String, ByVal value As String) As Collection
    Dim out As Collection, t As TMMap, k As Collection, i As Long, id As Long, last As Long, row As TMMap, j As Long, wanted As Boolean
    Set out = New Collection
    Set t = Table(tableName)
    Set k = t.Keys()
    For i = 1 To k.Count
        Set row = t.Item(k.Item(i))
        wanted = (Len(column) = 0)
        If Not wanted Then wanted = (LCase$(row.GetText(column)) = value)
        If wanted Then
            id = CLng(k.Item(i))
            If id > last Then
                out.Add CopyRow(row)
                last = id
            Else                                    ' given its ID by hand, out of order
                For j = 1 To out.Count
                    If out.Item(j).Item(CB_Schema.IdColumn(tableName)) > id Then Exit For
                Next j
                out.Add CopyRow(row), , j
            End If
        End If
    Next i
    Set Matching = out
End Function

Public Function Find(ByVal tableName As String, ByVal id As Long) As TMMap
    Set Find = Nothing
    If Table(tableName).Exists(CStr(id)) Then Set Find = CopyRow(Table(tableName).Item(CStr(id)))
End Function

Private Sub CheckLinks(ByVal tableName As String, ByVal row As TMMap)
    Dim cols As Variant, i As Long, ref As String, name As String
    cols = CB_Schema.Columns(tableName)
    For i = 0 To UBound(cols)
        ref = CB_Schema.ColumnRef(cols(i))
        name = CB_Schema.ColumnName(cols(i))
        If Len(ref) > 0 And row.Exists(name) Then
            If Not Table(ref).Exists(row.GetText(name)) Then
                Err.Raise CB_Schema.CB_ERROR, , "No " & ref & " row has the ID " & row.GetText(name) & "."
            End If
        End If
    Next i
End Sub

Public Function Insert(ByVal tableName As String, ByVal given As TMMap) As Long
    Dim row As TMMap, id As Long
    If mFailAfter > 0 Then
        mFailAfter = mFailAfter - 1
        If mFailAfter = 0 Then Err.Raise CB_Schema.CB_ERROR, , "The database stopped answering."
    End If
    Set row = CB_Schema.CleanRow(tableName, given, True)
    CheckLinks tableName, row
    id = row.Item(CB_Schema.IdColumn(tableName))
    If id = 0 Then id = mLast.Item(tableName) + 1
    If Table(tableName).Exists(CStr(id)) Then Err.Raise CB_Schema.CB_ERROR, , "The ID " & id & " is already used."
    If id > mLast.Item(tableName) Then mLast.Add tableName, id
    row.Add CB_Schema.IdColumn(tableName), id
    Table(tableName).Add CStr(id), row
    Insert = id
End Function

Public Sub Update(ByVal tableName As String, ByVal id As Long, ByVal given As TMMap)
    Dim row As TMMap, changes As TMMap, k As Collection, i As Long
    If Not Table(tableName).Exists(CStr(id)) Then Err.Raise CB_Schema.CB_ERROR, , "No " & tableName & " row has the ID " & id & "."
    Set changes = CB_Schema.CleanRow(tableName, given, False)
    CheckLinks tableName, changes
    Set row = Table(tableName).Item(CStr(id))
    Set k = changes.Keys()
    For i = 1 To k.Count
        If k.Item(i) <> CB_Schema.IdColumn(tableName) Then row.Add k.Item(i), changes.Item(k.Item(i))
    Next i
End Sub

' Refused, as Access does, while another row points to it.
Public Sub Remove(ByVal tableName As String, ByVal id As Long)
    Dim names As Variant, i As Long, cols As Variant, c As Long
    If mFailRemove > 0 Then
        mFailRemove = mFailRemove - 1
        If mFailRemove = 0 Then Err.Raise CB_Schema.CB_ERROR, , "The database stopped answering."
    End If
    names = CB_Schema.Tables()
    For i = 0 To UBound(names)
        cols = CB_Schema.Columns(names(i))
        For c = 0 To UBound(cols)
            If CB_Schema.ColumnRef(cols(c)) = tableName Then
                If RowsWith(names(i), CB_Schema.ColumnName(cols(c)), id).Count > 0 Then Err.Raise CB_Schema.CB_ERROR, , "The record can't be deleted because table " & names(i) & " has related records."
            End If
        Next c
    Next i
    Table(tableName).Remove CStr(id)
End Sub

Private Function CopyAll(ByVal src As TMMap) As TMMap
    Dim out As TMMap, names As Collection, i As Long, t As TMMap, ids As Collection, j As Long, copied As TMMap
    Set out = New TMMap
    Set names = src.Keys()
    For i = 1 To names.Count
        Set t = src.Item(names.Item(i))
        Set copied = New TMMap
        Set ids = t.Keys()
        For j = 1 To ids.Count
            copied.Add ids.Item(j), CopyRow(t.Item(ids.Item(j)))
        Next j
        out.Add names.Item(i), copied
    Next i
    Set CopyAll = out
End Function

' Makes this book a copy of another. Quicker than filling a new one for every test.
Public Sub CopyFrom(ByVal other As CBFakeStore)
    Set mTables = CopyAll(other.AllTables())
    Set mLast = CopyRow(other.LastIds())
End Sub

Public Function AllTables() As TMMap
    Set AllTables = mTables
End Function

Public Function LastIds() As TMMap
    Set LastIds = mLast
End Function

Public Sub BackUp()
    BackUps = BackUps + 1
End Sub

Public Sub BeginChange()
    If Not mSavedTables Is Nothing Then Err.Raise CB_Schema.CB_ERROR, , "A change is already under way."
    Set mSavedTables = CopyAll(mTables)
    Set mSavedLast = CopyRow(mLast)
End Sub

Public Sub CommitChange()
    Set mSavedTables = Nothing
    Set mSavedLast = Nothing
End Sub

Public Sub UndoChange()
    If mSavedTables Is Nothing Then Exit Sub
    Set mTables = mSavedTables
    Set mLast = mSavedLast
    CommitChange
End Sub

' Everything in the book as text, to compare before and after.
Public Function Dump() As String
    Dim names As Variant, i As Long, r As Collection, j As Long, k As Collection, c As Long, s As TMSb
    Set s = New TMSb
    names = CB_Schema.Tables()
    For i = 0 To UBound(names)
        s.Add "[" & names(i) & " last " & mLast.Item(names(i)) & "]" & vbLf
        Set r = Rows(names(i))
        For j = 1 To r.Count
            Set k = r.Item(j).Keys()
            For c = 1 To k.Count
                s.Add r.Item(j).GetText(k.Item(c)) & "|"
            Next c
            s.Add vbLf
        Next j
    Next i
    Dump = s.Text()
End Function
