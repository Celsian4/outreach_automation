Attribute VB_Name = "TM_Win"
' LibreOffice stand-in for vba/TM_Win.bas (Windows API calls can't run there): it only records
' the window it was asked to bring forward. scripts/check_vba.sh loads it after vba/, replacing
' the real module. Never import this file into Outlook.
Option Explicit

Public LastFront As Variant

Public Sub BringToFront(ByVal hwnd As Variant)
    LastFront = hwnd
End Sub
