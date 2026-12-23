VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBFakeFactory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Stands in for CreateObject in the PC check. Each switch makes one thing go wrong.
Option Explicit

Public NoAce16 As Boolean
Public NoAdox As Boolean
Public NoEngine As Boolean
Public NoForeignKeys As Boolean
Public NoRollback As Boolean
Public LosesAccents As Boolean
Public BlockPage As Boolean
Public Offline As Boolean
Public Created As String
Public Closed As Long
Public Names As String      ' "|10001=name|..."
Public Saved As String

Public Function Make(ByVal progId As String) As Object
    Dim o As CBFakeObject
    If NoAdox And progId = "ADOX.Catalog" Then Err.Raise 429, , "ActiveX component can't create object"
    If NoEngine And progId = "DAO.DBEngine.120" Then Err.Raise 429, , "ActiveX component can't create object"
    Set o = New CBFakeObject
    o.Init Me, progId
    Set Make = o
End Function
