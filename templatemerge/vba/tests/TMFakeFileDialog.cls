VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeFileDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A stand-in for Excel's FileDialog: records whether Excel was visible when it was shown.
Option Explicit

Public Kind As Long
Public Owner As TMFakeExcel
Public Title As String
Public AllowMultiSelect As Boolean
Public InitialFileName As String
Public Filters As TMFakeFilters
Public Answer As String          ' the path the person "picks"; "" = Cancel
Public Shown As Boolean
Public OwnerVisibleAtShow As Boolean
Public FrontAtShow As Variant   ' the window TM_Win had brought forward when Show ran

Private Sub Class_Initialize()
    Set Filters = New TMFakeFilters
End Sub

Public Function Show() As Long
    Shown = True
    OwnerVisibleAtShow = Owner.Visible
    FrontAtShow = TM_Win.LastFront
    If Len(Answer) > 0 Then Show = -1 Else Show = 0
End Function

Public Function SelectedItems(ByVal i As Long) As String
    SelectedItems = Answer
End Function
