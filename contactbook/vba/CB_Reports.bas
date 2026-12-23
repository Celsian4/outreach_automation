Attribute VB_Name = "CB_Reports"
' What the book knows about an amicus, and what is wrong with the book. Changes nothing.
Option Explicit

' Times contacted, signed and declined over the given listings, and the newest case ID.
Public Function RecordOf(ByVal listings As Collection) As TMMap
    Dim i As Long, l As TMMap, contacted As Long, signed As Long, declined As Long, last As Long
    For i = 1 To listings.Count
        Set l = listings.Item(i)
        If l.GetText("Role") = "Listed by us" Then
            If CB_Merge.OutcomeRank(l.GetText("Outcome")) >= CB_Merge.OutcomeRank("Contacted") Then contacted = contacted + 1
            If l.GetText("Outcome") = "Signed" Then signed = signed + 1
            If l.GetText("Outcome") = "Declined" Then declined = declined + 1
            If l.Item("CaseID") > last Then last = l.Item("CaseID")
        End If
    Next i
    Set RecordOf = CB_Schema.RowOf("Contacted", contacted, "Signed", signed, "Declined", declined, "LastCase", last)
End Function

Public Function TrackRecord(ByVal store As Object, ByVal amicusId As Long) As TMMap
    Set TrackRecord = RecordOf(store.RowsWith("Listings", "AmicusID", CB_Merge.Survivor(store, amicusId)))
End Function

' "signed 1 of 3", or "" for an amicus never contacted.
Public Function RecordText(ByVal record As TMMap) As String
    If record.Item("Contacted") > 0 Then RecordText = "signed " & record.Item("Signed") & " of " & record.Item("Contacted")
End Function
