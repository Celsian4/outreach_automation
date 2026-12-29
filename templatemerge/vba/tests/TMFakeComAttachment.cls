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
Public FileName As String
Public PropertyAccessor As TMFakeComProps

Private Sub Class_Initialize()
    Set PropertyAccessor = New TMFakeComProps
End Sub

Public Sub Delete()
    Parent.RemoveItem Me
End Sub
