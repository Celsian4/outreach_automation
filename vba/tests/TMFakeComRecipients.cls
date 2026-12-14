VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComRecipients"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for Recipients (FakeRecipients).
Option Explicit

Public Items As Collection
Public Resolved As Boolean

Private Sub Class_Initialize()
    Set Items = New Collection
End Sub

Public Function Count() As Long
    Count = Items.Count
End Function

Public Function Item(ByVal i As Long) As Object
    Set Item = Items.Item(i)
End Function

' A recipient as the template had it: name (display), address, type, SMTP property, Exchange SMTP.
Public Function AddExisting(ByVal name As String, ByVal address As String, ByVal kind As Long, _
                            ByVal smtpProp As String, ByVal exchangeSmtp As String) As TMFakeComRecipient
    Dim r As New TMFakeComRecipient
    Set r.Parent = Me
    r.Name = name
    If Len(address) > 0 Then r.Address = address Else r.Address = name
    r.RecipientType = kind
    If Len(smtpProp) > 0 Then r.PropertyAccessor.Props.Add "http://schemas.microsoft.com/mapi/proptag/0x39FE001E", smtpProp
    r.AddressEntry.Smtp = exchangeSmtp
    Items.Add r
    Set AddExisting = r
End Function

Public Function Add(ByVal name As String) As Object
    Set Add = AddExisting(name, "", 1, "", "")
End Function

Public Sub ResolveAll()
    Resolved = True
End Sub

Public Sub RemoveItem(ByVal r As TMFakeComRecipient)
    Dim i As Long
    For i = 1 To Items.Count
        If Items.Item(i) Is r Then
            Items.Remove i
            Exit Sub
        End If
    Next i
End Sub
