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

Private Const ASFW_ANY As Long = -1
Private Const SW_RESTORE As Long = 9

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
