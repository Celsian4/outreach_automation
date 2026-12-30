Attribute VB_Name = "CB_Tests"
' Runs every test module. An error in one module is reported and the next still runs.
Option Explicit

Public Const MODULE_COUNT As Long = 30

Public Function RunAll() As String
    RunAll = RunSome("")
End Function

' One module by number, or every one for "". check_vba.sh runs them side by side.
Public Function RunSome(ByVal only As String) As String
    Dim i As Long
    CB_T.Reset
    CB_Schema.FixedToday = "2026-12-23"
    For i = 1 To MODULE_COUNT
        If only = "" Or only = CStr(i) Then RunModule i
        TM_Util.FakeFsOff                   ' in case a test stopped before turning it off
    Next i
    CB_Schema.FixedToday = ""
    RunSome = CB_T.Summary()
End Function

Private Sub RunModule(ByVal n As Long)
    On Error GoTo Failed
    Select Case n
    Case 1
        CB_TestPcCheck.Run
    Case 2
        CB_TestSchema.Run
    Case 3
        CB_TestText.Run
    Case 4
        CB_TestSheets.Run
    Case 5
        CB_TestPropose.Run
    Case 6
        CB_TestApply.Run
    Case 7
        CB_TestMerge.Run
    Case 8
        CB_TestLists.Run
    Case 9
        CB_TestExcel.Run
    Case 10
        CB_TestReports.Run
    Case 11
        CB_TestAdo.Run
    Case 12
        CB_TestFlow.Run
    Case 13
        CB_TestReview.Run
    Case 14
        CB_TestCases.Run
    Case 15
        CB_TestScreens.Run
    Case 16
        CB_TestMain.Run
    Case 17
        CB_TestUpgrade.Run
    Case 18
        CB_TestSaved.Run
    Case 19
        CB_TestAttorney.Run
    Case 20
        CB_TestCompare.Run 1
    Case 21
        CB_TestPeople.Run
    Case 22
        CB_TestChanges.Run
    Case 23
        CB_TestCompare.Run 2
    Case 24
        CB_TestCompare.Run 3
    Case 25
        CB_TestCompare.Run 4
    Case 26
        CB_TestMain.RunReturns
    Case 27
        CB_TestGenerate.Run
    Case 28
        CB_TestMain.RunDrafts
    Case 29
        CB_TestDelete.Run
    Case 30
        CB_TestDates.Run
    End Select
    Exit Sub
Failed:
    CB_T.Stopped Err.Description
End Sub
