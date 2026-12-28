VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for a MailItem (FakeItem). Close is a VBA keyword, so the adapter calls
' CloseItem on fakes; it also counts Save, Send and Display, which must never be called.
Option Explicit

Public IsTMFake As Boolean
Public Subject As String
Public HTMLBody As String
Public Body As String
Public BodyFormat As Long
Public Recipients As TMFakeComRecipients
Public Attachments As TMFakeComAttachments
Public Saved As Collection          ' of "path|kind"
Public ClosedModes As Collection
Public SaveError As String
Public OtherCalls As Long           ' Save, Send, Display

Private Sub Class_Initialize()
    IsTMFake = True
    Subject = "S"
    HTMLBody = "<p>x</p><img src=""cid:img1"">"
    Body = "x"
    BodyFormat = 2
    Set Recipients = New TMFakeComRecipients
    Set Attachments = New TMFakeComAttachments
    Set Saved = New Collection
    Set ClosedModes = New Collection
End Sub

Public Sub SaveAs(ByVal path As String, ByVal kind As Long)
    If Len(SaveError) > 0 Then Err.Raise 1004, "TMFakeComItem", SaveError
    Saved.Add path & "|" & kind
End Sub

Public Sub CloseItem(ByVal mode As Long)
    ClosedModes.Add mode
End Sub

Public Sub Save()
    OtherCalls = OtherCalls + 1
End Sub

Public Sub Send()
    OtherCalls = OtherCalls + 1
End Sub

Public Sub Display()
    OtherCalls = OtherCalls + 1
End Sub
