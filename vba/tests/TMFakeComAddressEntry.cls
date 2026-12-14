VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComAddressEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for AddressEntry: GetExchangeUser is Nothing unless Smtp is set.
Option Explicit

Public Smtp As String

Public Function GetExchangeUser() As Object
    Dim u As TMFakeComExchangeUser
    If Len(Smtp) > 0 Then
        Set u = New TMFakeComExchangeUser
        u.PrimarySmtpAddress = Smtp
        Set GetExchangeUser = u
    End If
End Function
