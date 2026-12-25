VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBFakeMail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Stands in for Outlook in the Outlook check: plays the application, an email, its recipients and
' one recipient. Each switch on the application makes one thing go wrong.
Option Explicit

Public Missing As Boolean         ' Outlook can't be reached
Public Refuses As Boolean         ' Outlook refuses other programs
Public RefusesSaving As Boolean
Public LosesBody As Boolean
Public Files As String            ' "|path|path|"
Public Removed As Long
Public Closed As Long
Public Sent As Long

Public App As Object
Public Version As String
Public Subject As String
Private mHtml As String
Private mAddress As String

Public Function Make(ByVal progId As String) As Object
    If Missing Or progId <> "Outlook.Application" Then Err.Raise 429, , "ActiveX component can't create object"
    Set App = Me
    Version = "16.0.0.1"
    Files = "|"
    Set Make = Me
End Function

Private Function NewMail(ByVal html As String, ByVal address As String) As Object
    Dim m As CBFakeMail
    Set m = New CBFakeMail
    m.Fill Me, html, address
    Set NewMail = m
End Function

Public Sub Fill(ByVal owner As Object, ByVal html As String, ByVal address As String)
    Set App = owner
    mHtml = html
    mAddress = address
End Sub

Public Function CreateItem(ByVal kind As Long) As Object
    Set CreateItem = NewMail("", "")
End Function

Public Function CreateItemFromTemplate(ByVal path As String) As Object
    If InStr(Files, "|" & path & "|") = 0 Then Err.Raise 53, , "File not found"
    If LosesBody Then
        Set CreateItemFromTemplate = NewMail("", "someone@example.org")
    Else
        Set CreateItemFromTemplate = NewMail("<html><p>Contact Book check</p></html>", "someone@example.org")
    End If
End Function

Private Sub Guard()
    If App.Refuses Then Err.Raise 287, , "Application-defined or object-defined error"
End Sub

Public Property Get HTMLBody() As String
    Guard
    HTMLBody = mHtml
End Property

Public Property Let HTMLBody(ByVal text As String)
    Guard
    mHtml = text
End Property

Public Property Get Recipients() As Object
    Guard
    Set Recipients = Me
End Property

Public Function Add(ByVal address As String) As Object
    mAddress = address
    Set Add = Me
End Function

Public Function ResolveAll() As Boolean
    ResolveAll = True
End Function

Public Property Get Count() As Long
    If Len(mAddress) > 0 Then Count = 1
End Property

Public Function Item(ByVal i As Long) As Object
    Set Item = Me
End Function

Public Property Get Address() As String
    Address = mAddress
End Property

Public Sub SaveAs(ByVal path As String, ByVal kind As Long)
    Guard
    If App.RefusesSaving Then Err.Raise 5, , "The operation failed."
    App.Files = App.Files & path & "|"
End Sub

Public Sub CloseIt()
    App.Closed = App.Closed + 1
End Sub

Public Sub Send()
    App.Sent = App.Sent + 1
End Sub

Public Function HasFile(ByVal path As String) As Boolean
    HasFile = InStr(Files, "|" & path & "|") > 0
End Function

Public Sub RemoveFile(ByVal path As String)
    If Not HasFile(path) Then Exit Sub
    Files = Replace(Files, "|" & path & "|", "|")
    Removed = Removed + 1
End Sub
