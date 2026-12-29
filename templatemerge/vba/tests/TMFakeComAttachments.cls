VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComAttachments"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for Attachments (FakeAttachments).
Option Explicit

Public Items As Collection
Public Added As Collection

Private Sub Class_Initialize()
    Set Items = New Collection
    Set Added = New Collection
End Sub

Public Function Count() As Long
    Count = Items.Count
End Function

Public Function Item(ByVal i As Long) As Object
    Set Item = Items.Item(i)
End Function

Public Function Add(ByVal path As String) As Object
    Added.Add path
    Set Add = Nothing
End Function

' cid "" = none; hidden: "" none, "1" True, "0" False; broken: every property read fails.
Public Function AddExisting(ByVal name As String, ByVal cid As String, ByVal hidden As String, _
                            ByVal broken As Boolean) As TMFakeComAttachment
    Dim a As New TMFakeComAttachment
    Set a.Parent = Me
    a.FileName = name
    If Len(cid) > 0 Then a.PropertyAccessor.Props.Add "http://schemas.microsoft.com/mapi/proptag/0x3712001F", cid
    If Len(hidden) > 0 Then a.PropertyAccessor.Props.Add "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B", (hidden = "1")
    a.PropertyAccessor.Broken = broken
    Items.Add a
    Set AddExisting = a
End Function

Public Sub RemoveItem(ByVal a As TMFakeComAttachment)
    Dim i As Long
    For i = 1 To Items.Count
        If Items.Item(i) Is a Then
            Items.Remove i
            Exit Sub
        End If
    Next i
End Sub
