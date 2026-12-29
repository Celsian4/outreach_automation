VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Records progress calls; asks to stop once CancelAfter emails are done (0 = never).
Option Explicit

Public Calls As Collection   ' of "done/total"
Public CancelAfter As Long
Private mDone As Long

Private Sub Class_Initialize()
    Set Calls = New Collection
End Sub

Public Sub Update(ByVal done As Long, ByVal total As Long)
    mDone = done
    Calls.Add done & "/" & total
End Sub

Public Function Cancelled() As Boolean
    Cancelled = (CancelAfter > 0 And mDone >= CancelAfter)
End Function
