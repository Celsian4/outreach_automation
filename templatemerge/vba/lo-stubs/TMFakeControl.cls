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
Public BackColor As Long
Public ForeColor As Long
Public BorderColor As Long
Public BorderStyle As Long
Public SpecialEffect As Long
Public Tag As String
Public IntegralHeight As Boolean ' a real list trims its own height to whole rows when this is on
Public ZOrdered As Long          ' what ZOrder was given (1 = to the back), -1 for never
Public Parent As Object          ' the window or frame it is on
Public Controls As TMFakeControls   ' of a frame only
Public Silent As Boolean
Public Listed As Collection      ' the texts given to AddItem
Public Navigated As Collection   ' the addresses given to Navigate
Public NavigateError As String
Public FocusCount As Long
Public Watcher As Object         ' the window, told of a Change as the real control tells it
Public EnterKeyBehavior As Boolean
Public ColumnCount As Long
Public ColumnWidths As String
Public Value As Variant
Private mListIndex As Long
Private mCells As Collection     ' the texts given to List(row, 1 and up), by "row,column"

Private Sub Class_Initialize()
    Enabled = True
    mListIndex = -1
    ZOrdered = -1
    IntegralHeight = True
    SpecialEffect = 2             ' sunken, as text boxes start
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
    Set mCells = Nothing
    ListIndex = -1
End Sub

Public Sub AddItem(ByVal text As String)
    Listed.Add text
End Sub

Public Sub ZOrder(ByVal position As Long)
    ZOrdered = position
End Sub

' A frame's room inside its border.
Public Function InsideWidth() As Single
    InsideWidth = Width - 1.5 * BorderStyle
End Function

Public Function InsideHeight() As Single
    InsideHeight = Height - 1.5 * BorderStyle
End Function

Public Sub SetFocus()
    If Not Enabled Then Err.Raise 2110, "TMFakeControl", "Can't move focus to the control because it is disabled"
    FocusCount = FocusCount + 1
End Sub

Public Sub Navigate(ByVal address As String)
    If Len(NavigateError) > 0 Then Err.Raise 1004, "TMFakeControl", NavigateError
    Navigated.Add address
End Sub

' A list's cells. The real List(row, column) is a property with arguments, which LibreOffice can't
' call on an object, so the contact book's check_vba.sh turns it into these two.
Public Property Get ListCount() As Long
    ListCount = Listed.Count
End Property

Public Sub SetCell(ByVal row As Long, ByVal column As Long, ByVal text As String)
    If mCells Is Nothing Then Set mCells = New Collection
    mCells.Add Array(row, column, text)
End Sub

Public Function Cell(ByVal row As Long, Optional ByVal column As Long = 0) As String
    Dim one As Variant
    If column = 0 Then
        Cell = Listed.Item(row + 1)
        Exit Function
    End If
    If mCells Is Nothing Then Exit Function
    For Each one In mCells
        If one(0) = row And one(1) = column Then Cell = one(2)
    Next one
End Function
