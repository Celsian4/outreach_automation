VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComAttachment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for an Attachment (FakeAttachment).
Option Explicit

Public Parent As TMFakeComAttachments
Public NameError As String       ' when set, reading FileName fails with this (an embedded object)
Public PropertyAccessor As TMFakeComProps
Public SavedAs As String         ' where SaveAsFile was asked to put it
Public SaveError As String
Private mFileName As String

Private Sub Class_Initialize()
    Set PropertyAccessor = New TMFakeComProps
End Sub

Public Property Get FileName() As String
    If Len(NameError) > 0 Then Err.Raise 1004, "TMFakeComAttachment", NameError
    FileName = mFileName
End Property

Public Property Let FileName(ByVal value As String)
    mFileName = value
End Property

Public Sub SaveAsFile(ByVal path As String)
    If Len(SaveError) > 0 Then Err.Raise 1004, "TMFakeComAttachment", SaveError
    SavedAs = path
End Sub

Public Sub Delete()
    Parent.RemoveItem Me
End Sub
