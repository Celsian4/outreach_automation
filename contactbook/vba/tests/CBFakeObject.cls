VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBFakeObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One fake COM object: plays the catalog, engine, connection, command, recordset or web request.
Option Explicit

Public Owner As Object
Public Kind As String
Public ActiveConnection As Object
Public CommandType As Long
Public CommandText As String
Public Status As Long
Public responseText As String
Public IsEnd As Boolean
Public Value As Variant
Private mArgs As Collection

Public Sub Init(ByVal f As Object, ByVal k As String)
    Set Owner = f
    Kind = k
    Set mArgs = New Collection
End Sub

Public Sub Create(ByVal connectText As String)
    CheckEngine connectText
    Owner.Created = connectText
    Set ActiveConnection = Me
End Sub

Private Sub CheckEngine(ByVal connectText As String)
    If Owner.NoEngine Or (Owner.NoAce16 And InStr(connectText, "OLEDB.16.0") > 0) Then
        Err.Raise 3706, , "Provider cannot be found." & vbCrLf & "It may not be properly installed."
    End If
End Sub

Public Function CreateDatabase(ByVal path As String, ByVal locale As String, ByVal version As Long) As Object
    Owner.Created = "DAO " & path
    Set CreateDatabase = Me
End Function

Public Sub OpenIt(ByVal a As String)
    If Kind = "ADODB.Connection" Then CheckEngine a
End Sub

Public Sub CloseIt()
    Owner.Closed = Owner.Closed + 1
End Sub

Public Sub BeginTrans()
    Owner.Saved = Owner.Names
End Sub

Public Sub RollbackTrans()
    If Not Owner.NoRollback Then Owner.Names = Owner.Saved
End Sub

Public Property Get Parameters() As Object
    Set Parameters = Me
End Property

Public Function CreateParameter(ByVal n As String, ByVal t As Long, ByVal d As Long, ByVal size As Long, ByVal v As Variant) As Variant
    CreateParameter = v
End Function

Public Sub Append(ByVal v As Variant)
    mArgs.Add v
End Sub

Public Function Execute(Optional ByVal sql As String = "") As Object
    Dim r As CBFakeObject
    Dim p As Long
    Dim key As String
    Dim s As String
    If Kind = "ADODB.Command" Then
        s = mArgs.Item(2)
        If Owner.LosesAccents Then s = Replace(s, ChrW$(8212), "?")
        Owner.Names = Owner.Names & "|" & mArgs.Item(1) & "=" & s & "|"
    ElseIf Left$(sql, 18) = "INSERT INTO People" Then
        If Not Owner.NoForeignKeys Then Err.Raise 3201, , "a related record is required"
    ElseIf Left$(sql, 6) = "SELECT" Then
        Set r = New CBFakeObject
        r.Init Owner, "Recordset"
        key = "|" & Mid$(sql, InStrRev(sql, " ") + 1) & "="
        p = InStr(Owner.Names, key)
        r.IsEnd = (p = 0)
        If p > 0 Then
            s = Mid$(Owner.Names, p + Len(key))
            r.Value = Left$(s, InStr(s, "|") - 1)
        End If
        Set Execute = r
    End If
End Function

Public Function Fields(ByVal i As Long) As Object
    Set Fields = Me
End Function

Public Sub send()
    If Owner.Offline Then Err.Raise 5, , "The connection with the server was terminated"
    Status = 200
    If Owner.BlockPage Then
        responseText = "<html><title>Web Page Blocked</title>"
    Else
        responseText = "ProceedingsandOrder 06-939 https://www.courtlistener.com/api/rest/v4/search/"
    End If
End Sub
