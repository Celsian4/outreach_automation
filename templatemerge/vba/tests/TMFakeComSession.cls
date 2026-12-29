VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for Outlook's NameSpace (FakeSession).
Option Explicit

Public App As TMFakeComApp

Public Function OpenSharedItem(ByVal path As String) As Object
    App.SharedPaths.Add path
    Set OpenSharedItem = App.NextItem
End Function
