Attribute VB_Name = "TM_Win"
' LibreOffice stand-in for vba/TM_Win.bas (Windows API calls can't run there): it only records
' the window it was asked to bring forward. scripts/check_vba.sh loads it after vba/, replacing
' the real module. Never import this file into Outlook.
Option Explicit

Public LastFront As Variant
Public StubScreenW As Single
Public StubScreenH As Single
Public LastOpened As String      ' the last file OpenFile was asked for

Public Sub BringToFront(ByVal hwnd As Variant)
    LastFront = hwnd
End Sub

' The screen the window tests pretend to have; unset, a 1920 x 1080 screen at 125%.
Public Sub ScreenPoints(ByRef w As Single, ByRef h As Single)
    w = StubScreenW
    h = StubScreenH
    If w = 0 Then w = 1152
    If h = 0 Then h = 606
End Sub

Public Sub OpenFile(ByVal path As String)
    LastOpened = path
End Sub
