VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' LibreOffice stand-in for any control on a UserForm (button, label, text box, list, web view).
' It has only members the real controls have, so a misspelt one fails here too.
' Never import this file into Outlook.
Option Explicit

Public ProgId As String
Public Name As String
Public Left As Single
Public Top As Single
Public Width As Single
Public Height As Single
Public Visible As Boolean
Public Enabled As Boolean
Public Caption As String
Public Accelerator As String
Public Text As String
Public MultiLine As Boolean
Public WordWrap As Boolean
Public ScrollBars As Long
Public Locked As Boolean
Public SelStart As Long
Public Style As Long
Public ListWidth As Single
Public Font As TMFakeFont
Public Silent As Boolean
Public Listed As Collection      ' the texts given to AddItem
Public Navigated As Collection   ' the addresses given to Navigate
Public NavigateError As String
Public FocusCount As Long
Public Watcher As Object         ' the window, told of a Change as the real control tells it
Private mListIndex As Long

Private Sub Class_Initialize()
    Enabled = True
    mListIndex = -1
    Set Font = New TMFakeFont
    Set Listed = New Collection
    Set Navigated = New Collection
End Sub

Public Property Get ListIndex() As Long
    ListIndex = mListIndex
End Property

' As with the real list, choosing another line raises Change even when code does the choosing.
Public Property Let ListIndex(ByVal n As Long)
    If n = mListIndex Then Exit Property
    mListIndex = n
    If Not Watcher Is Nothing Then CallByName Watcher, Name & "_Change", VbMethod
End Property

Public Sub Clear()
    Set Listed = New Collection
    ListIndex = -1
End Sub

Public Sub AddItem(ByVal text As String)
    Listed.Add text
End Sub

Public Sub SetFocus()
    If Not Enabled Then Err.Raise 2110, "TMFakeControl", "Can't move focus to the control because it is disabled"
    FocusCount = FocusCount + 1
End Sub

Public Sub Navigate(ByVal address As String)
    If Len(NavigateError) > 0 Then Err.Raise 1004, "TMFakeControl", NavigateError
    Navigated.Add address
End Sub
