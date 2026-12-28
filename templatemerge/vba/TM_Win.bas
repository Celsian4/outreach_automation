Attribute VB_Name = "TM_Win"
' Brings a window to the front. Excel's file pickers belong to the Excel that TemplateMerge
' starts; Windows only lets a program take the foreground when the program that has it allows
' that, so without this the picker could open behind Outlook and every other window.
' Outlook has the foreground when its button is clicked, so it grants it and sets it itself.
' (The LibreOffice check uses vba/lo-stubs/TM_Win.bas instead: these calls only exist on Windows.)
Option Explicit

Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function AllowSetForegroundWindow Lib "user32" (ByVal dwProcessId As Long) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function BringWindowToTop Lib "user32" (ByVal hWnd As LongPtr) As Long

Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long

Private Const ASFW_ANY As Long = -1
Private Const SW_RESTORE As Long = 9
Private Const SM_CXFULLSCREEN As Long = 16
Private Const SM_CYFULLSCREEN As Long = 17
Private Const LOGPIXELSX As Long = 88

Public LastFront As Variant      ' the last window asked for (the self-test checks it)

Public Sub BringToFront(ByVal hwnd As Variant)
    Dim h As LongPtr
    LastFront = hwnd
    On Error Resume Next
    AllowSetForegroundWindow ASFW_ANY   ' lets Excel bring its own picker forward too
    h = CLngPtr(hwnd)
    If h = 0 Then Exit Sub
    ShowWindow h, SW_RESTORE
    BringWindowToTop h
    SetForegroundWindow h
End Sub

' The main screen's free area (without the taskbar) in points, the unit windows are sized in.
Public Sub ScreenPoints(ByRef w As Single, ByRef h As Single)
    Dim dc As LongPtr, perInch As Long
    dc = GetDC(0)
    perInch = GetDeviceCaps(dc, LOGPIXELSX)
    ReleaseDC 0, dc
    If perInch <= 0 Then perInch = 96
    w = GetSystemMetrics(SM_CXFULLSCREEN) * 72 / perInch
    h = GetSystemMetrics(SM_CYFULLSCREEN) * 72 / perInch
End Sub

' Opens a file the way a double-click on it does (an email opens in Outlook).
Public Sub OpenFile(ByVal path As String)
    Shell "explorer.exe """ & path & """", vbNormalFocus
End Sub
