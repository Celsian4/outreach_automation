VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBFakeAdo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Stands in for CreateObject and for ADO's objects under CBAdoStore: writes down every statement
' with its values and answers a SELECT with the rows queued for it.
Option Explicit

Public Owner As CBFakeAdo         ' the factory; Nothing in the factory itself
Public Kind As String
Public Log As String              ' factory: one line per event
Public Answers As Collection      ' factory: a Collection of TMMap for each SELECT to come
Public NoAce16 As Boolean
Public NoCopy As Boolean
Public Has As String              ' factory: "[Column] FROM [Table]" for what an older book already has

Public ActiveConnection As Object
Public CommandType As Long
Public CommandText As String
Public Name As String
Public Value As Variant
Private mArgs As String
Private mRows As Collection
Private mAt As Long

Private Sub Class_Initialize()
    Set Answers = New Collection
    Set mRows = New Collection
End Sub

Public Function Make(ByVal progId As String) As Object
    Dim o As CBFakeAdo
    Set o = New CBFakeAdo
    Set o.Owner = Me
    o.Kind = progId
    Set Make = o
End Function

Public Sub Note(ByVal text As String)
    Log = Log & text & vbLf
End Sub

Public Sub CopyBook(ByVal source As String, ByVal target As String)
    If NoCopy Then Err.Raise 70, , "Permission denied"
    Note "copy " & source
End Sub

' ---- connection and catalog

Public Sub OpenIt(ByVal text As String)
    If Owner.NoAce16 And InStr(text, "OLEDB.16.0") > 0 Then Err.Raise 3706, , "Provider cannot be found."
    Owner.Note "open " & text
End Sub

Public Sub Create(ByVal text As String)
    Owner.Note "create"
    Set ActiveConnection = Me
End Sub

Public Sub CloseIt()
    If Kind = "ADODB.Connection" Then Owner.Note "close"
End Sub

Public Sub BeginTrans()
    Owner.Note "begin"
End Sub

Public Sub CommitTrans()
    Owner.Note "commit"
End Sub

Public Sub RollbackTrans()
    Owner.Note "undo"
End Sub

' ---- command

Public Property Get Parameters() As Object
    Set Parameters = Me
End Property

Public Function CreateParameter(ByVal n As String, ByVal t As Long, ByVal d As Long, ByVal size As Long, ByVal v As Variant) As Variant
    If IsNull(v) Then
        CreateParameter = t & "/Null"
    Else
        CreateParameter = t & "/" & v
    End If
End Function

Public Sub Append(ByVal v As Variant)
    mArgs = mArgs & " <" & v & ">"
End Sub

Public Function Execute(Optional ByVal sql As String = "") As Object
    Dim rs As CBFakeAdo, text As String
    text = CommandText
    If Kind <> "ADODB.Command" Then text = sql
    If Right$(text, 12) = " WHERE 1 = 0" Then             ' a probe: an error when the column isn't there
        If InStr(Owner.Has, Mid$(text, 8, Len(text) - 19)) = 0 Then Err.Raise -2147217904, , "No value given for one or more required parameters."
        Set Execute = New CBFakeAdo
        Exit Function
    End If
    Owner.Note text & mArgs
    Set rs = New CBFakeAdo
    Set rs.Owner = Owner
    rs.Kind = "Recordset"
    If Left$(text, 6) = "SELECT" Then
        If Owner.Answers.Count > 0 Then
            rs.Load Owner.Answers.Item(1)
            Owner.Answers.Remove 1
        ElseIf Left$(text, 15) = "SELECT [LastID]" Then
            rs.LoadOne CB_Schema.RowOf("LastID", 100)
        End If
    End If
    Set Execute = rs
End Function

' ---- recordset, its Fields and each field

Public Sub Load(ByVal rowsGiven As Collection)
    Set mRows = rowsGiven
    mAt = 1
End Sub

Public Sub LoadOne(ByVal row As TMMap)
    Dim c As Collection
    Set c = New Collection
    c.Add row
    Load c
End Sub

Public Function IsEnd() As Boolean
    IsEnd = (mRows.Count = 0 Or mAt > mRows.Count)
End Function

Public Sub MoveNext()
    mAt = mAt + 1
End Sub

Public Function Count() As Long
    If mRows.Count > 0 Then Count = mRows.Item(1).Count
End Function

Public Function Fields(Optional ByVal i As Variant) As Object
    Dim f As CBFakeAdo, at As Long
    If IsMissing(i) Then
        Set Fields = Me
        Exit Function
    End If
    Set f = New CBFakeAdo
    f.Name = mRows.Item(1).KeyAt(i + 1)
    at = mAt
    If at > mRows.Count Then at = mRows.Count
    f.Value = mRows.Item(at).Item(f.Name)
    Set Fields = f
End Function
