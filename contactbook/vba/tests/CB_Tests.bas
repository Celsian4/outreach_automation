Attribute VB_Name = "CB_Tests"
' Tests for the PC check, run in LibreOffice by contactbook/scripts/check_vba.sh.
Option Explicit

Private mOut As String
Private mPassed As Long
Private mFailed As Long

Public Function RunAll(ByVal unused As String) As String
    Dim f As CBFakeFactory
    Dim r As String
    mOut = ""
    mPassed = 0
    mFailed = 0

    Set f = New CBFakeFactory
    r = Check(f)
    Has "all good", r, "Passed 9; failed 0"
    Has "all good engine", r, "OK    Open with ADO: Microsoft.ACE.OLEDB.16.0"
    Truth "closes what it opens", f.Closed >= 2

    Set f = New CBFakeFactory
    f.NoAce16 = True
    r = Check(f)
    Has "older engine name", r, "OK    Open with ADO: Microsoft.ACE.OLEDB.12.0"
    Has "older engine passes", r, "failed 0"

    Set f = New CBFakeFactory
    f.NoAdox = True
    Has "DAO fallback", Check(f), "OK    Create database: DAO"

    Set f = New CBFakeFactory
    f.NoEngine = True
    r = Check(f)
    Has "no engine", r, "FAIL  Create database: [ADOX 16] Provider cannot be found.  It may"
    Has "no engine still checks sites", r, "Passed 3; failed 1"

    Set f = New CBFakeFactory
    f.NoForeignKeys = True
    Has "no links enforced", Check(f), "FAIL  Refuse a person"

    Set f = New CBFakeFactory
    f.NoRollback = True
    Has "no undo", Check(f), "FAIL  Undo an unfinished change"

    Set f = New CBFakeFactory
    f.LosesAccents = True
    Has "accents lost", Check(f), "FAIL  Write and read back a name with accents: read 'Caf"

    Set f = New CBFakeFactory
    f.BlockPage = True
    r = Check(f)
    Has "block page isn't a pass", r, "FAIL  CourtListener: status 200, not the expected page; it starts: <html><title>Web Page Blocked"
    Has "block page counts", r, "Passed 6; failed 3"

    Set f = New CBFakeFactory
    f.Offline = True
    Has "offline", Check(f), "FAIL  CourtListener: The connection with the server"

    Set CheckFactory = Nothing
    RunAll = "Passed " & mPassed & "; failed " & mFailed & vbLf & mOut
End Function

Private Function Check(ByVal f As CBFakeFactory) As String
    Set CheckFactory = f
    Check = RunPcCheck("/tmp/no-such-contactbook.accdb")
End Function

Private Sub Has(ByVal what As String, ByVal text As String, ByVal part As String)
    Truth what, InStr(text, part) > 0, text
End Sub

Private Sub Truth(ByVal what As String, ByVal ok As Boolean, Optional ByVal text As String = "")
    If ok Then
        mPassed = mPassed + 1
    Else
        mFailed = mFailed + 1
        mOut = mOut & "FAILED " & what & vbLf & text & vbLf
    End If
End Sub
