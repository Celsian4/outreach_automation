VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMFakeComRecipient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Test stand-in for a Recipient (FakeRecipient): Name is a display name, Address may be an
' Exchange DN. Type is a VBA keyword, so the adapter reads RecipientType on fakes.
Option Explicit

Public IsTMFake As Boolean
Public Parent As TMFakeComRecipients
Public Name As String
Public Address As String
Public RecipientType As Long
Public PropertyAccessor As TMFakeComProps
Public AddressEntry As TMFakeComAddressEntry

Private Sub Class_Initialize()
    IsTMFake = True
    Set PropertyAccessor = New TMFakeComProps
    Set AddressEntry = New TMFakeComAddressEntry
End Sub

Public Sub Delete()
    Parent.RemoveItem Me
End Sub
