Attribute VB_Name = "CB_Merge"
' Finds amici that look like the same one, and merges them.
Option Explicit

' The amicus an ID answers to after any merges.
Public Function Survivor(ByVal store As Object, ByVal id As Long) As Long
    Dim r As TMMap, hops As Long
    Survivor = id
    For hops = 1 To 50
        Set r = store.Find("Amici", Survivor)
        If r Is Nothing Then Exit Function
        If r.Item("MergedInto") = 0 Then Exit Function
        Survivor = r.Item("MergedInto")
    Next hops
End Function
