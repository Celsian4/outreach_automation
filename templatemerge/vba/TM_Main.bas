Attribute VB_Name = "TM_Main"
' The window's actions and the self-test entry. TemplateMerge (in TM_Start) opens the window;
' TemplateMerge_SelfTest replays the golden cases.
' Nothing here sends email: the Outlook adapter only saves files and discards every item.
Option Explicit

Private Const APP_NAME As String = "TemplateMerge"
' Shown in the window's title bar, so you can tell which code is installed. Change it with every
' change people are asked to re-import.
Private Const APP_VERSION As String = "2026-12-29.3"

Public Function WindowTitle() As String
    WindowTitle = APP_NAME & " (version " & APP_VERSION & ")"
End Function

' ---------------------------------------------------------------- entry macros

Public Sub TemplateMerge_SelfTest()
    MsgBox SelfTestSummary(RunSelfTest()), vbInformation, APP_NAME & " self-test"
End Sub

' ---------------------------------------------------------------- remembered values

Public Function Remembered(ByVal key As String) As String
    On Error Resume Next
    Remembered = GetSetting(APP_NAME, "Window", key, "")
End Function

Public Sub Remember(ByVal key As String, ByVal value As String)
    On Error Resume Next
    SaveSetting APP_NAME, "Window", key, value
End Sub

' ---------------------------------------------------------------- the window's actions

' The real Outlook adapter, on Outlook's own trusted Application.
Public Function OutlookAdapter() As Object
    Dim ol As New TMClassicOutlook
    ol.Init Application
    Set OutlookAdapter = ol
End Function

' Check: xl Nothing reads the workbook in a fresh hidden Excel.
Public Function CheckWorkbook(ByVal path As String, ByVal ol As Object, ByVal xl As Object) As TMReport
    Set CheckWorkbook = TM_Engine.RunCheck(path, ol, xl)
End Function

' Build: progress is the window (Update / Cancelled), or Nothing. Also saves the viewer's data.
Public Function BuildWorkbook(ByVal path As String, ByVal ol As Object, ByVal xl As Object, _
                              ByVal nowStamp As Date, ByVal progress As Object) As TMReport
    Dim report As TMReport
    Set report = TM_Engine.RunBuild(path, ol, xl, nowStamp, progress)
    TM_View.SaveFields report
    Set BuildWorkbook = report
End Function

' The batch to view: the one just built, else the last one built on this PC, else one the person
' picks ("" when they cancel).
Public Function FolderToView(ByVal justBuilt As String) As String
    FolderToView = justBuilt
    If TM_Util.FolderExists(FolderToView) Then Exit Function
    FolderToView = Remembered("LastFolder")
    If TM_Util.FolderExists(FolderToView) Then Exit Function
    FolderToView = TM_View.PickFolder("")
End Function

' The report as the window shows it (Windows line breaks).
Public Function ReportForDisplay(ByVal report As TMReport) As String
    ReportForDisplay = Replace(report.ToText(), vbLf, vbCrLf)
End Function

' Choose a workbook with Excel's file picker (Outlook has none). "" when cancelled.
Public Function BrowseForWorkbook(ByVal startPath As String) As String
    Dim xl As Object
    On Error GoTo Done
    Set xl = TM_Excel.NewHiddenExcel()
    BrowseForWorkbook = TM_Excel.PickWorkbook(xl, startPath)
Done:
    TM_Excel.CloseExcel xl
End Function

' Ask where to save a new starter workbook and write it there. Returns its path, or "" when
' cancelled; errMsg is set when it couldn't be written.
Public Function NewWorkbook(ByVal startFolder As String, ByRef errMsg As String) As String
    Dim xl As Object, target As Variant
    errMsg = ""
    On Error GoTo Failed
    Set xl = TM_Excel.NewHiddenExcel()
    TM_Excel.ShowForDialog xl
    target = xl.GetSaveAsFilename(TM_Util.PathJoin(startFolder, "TemplateMerge.xlsx"), "Excel workbook (*.xlsx), *.xlsx")
    xl.Visible = False
    If VarType(target) = vbString Then
        If TM_Excel.WriteStarter(xl, CStr(target), errMsg) Then NewWorkbook = CStr(target)
    End If
    TM_Excel.CloseExcel xl
    Exit Function
Failed:
    errMsg = "Couldn't make a new workbook: " & Err.Description
    TM_Excel.CloseExcel xl
End Function

' Opens a folder in File Explorer.
Public Sub OpenFolder(ByVal folder As String)
    If Len(folder) = 0 Then Exit Sub
    Shell "explorer.exe """ & folder & """", vbNormalFocus
End Sub

' ---------------------------------------------------------------- self-test

' Runs the golden cases and the Office checks; writes results.txt beside cases.txt.
' Asks for cases.txt (Excel's picker) the first time, and when the one in the remembered folder
' isn't this version's; then remembers its folder.
Public Function RunSelfTest() As String
    Dim folder As String, casesPath As String, report As String
    folder = Remembered("TestsFolder")
    casesPath = TM_Util.PathJoin(folder, "cases.txt")
    If Len(folder) = 0 Or Not TM_Tests.CasesMatch(casesPath) Then
        casesPath = BrowseForCases()
        If Len(casesPath) = 0 Then
            RunSelfTest = "Self-test cancelled: cases.txt wasn't chosen."
            Exit Function
        End If
        If Not TM_Tests.CasesMatch(casesPath) Then
            RunSelfTest = "Self-test not run: that file isn't the cases.txt that came with this version. " & _
                          "Press Self-test again and choose the one from the ZIP you installed."
            Exit Function
        End If
        folder = TM_Util.PathParent(casesPath)
        Remember "TestsFolder", folder
    End If
    report = TM_Tests.RunGolden(casesPath) & vbLf & TM_Tests.RunOfficeTests(folder)
    On Error Resume Next
    TM_Util.WriteUtf8File TM_Util.PathJoin(folder, "results.txt"), report
    RunSelfTest = report
End Function

Private Function BrowseForCases() As String
    Dim xl As Object, fd As Object
    On Error GoTo Done
    Set xl = TM_Excel.NewHiddenExcel()
    Set fd = xl.FileDialog(3)
    fd.Title = "Find the cases.txt that came with this version"
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add "Self-test cases (cases.txt)", "*.txt"
    TM_Excel.ShowForDialog xl
    If fd.Show = -1 Then BrowseForCases = fd.SelectedItems(1)
Done:
    TM_Excel.CloseExcel xl
End Function

' The first line of each part, for a message box.
Public Function SelfTestSummary(ByVal report As String) As String
    Dim lines As Variant, i As Long, out As String
    lines = Split(report, vbLf)
    For i = 0 To UBound(lines)
        If Left$(lines(i), 6) = "Passed" Or Left$(lines(i), 13) = "Office checks" Or Left$(lines(i), 9) = "Self-test" Then
            out = out & lines(i) & vbCrLf
        End If
    Next i
    If InStr(report, "FAIL ") > 0 Then out = out & vbCrLf & "Details are in results.txt beside cases.txt."
    SelfTestSummary = out
End Function
