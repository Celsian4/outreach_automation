Attribute VB_Name = "CB_TestPcCheck"
' Tests for the PC check.
Option Explicit

Public Sub Run()
    Dim f As CBFakeFactory
    Dim r As String
    Set f = New CBFakeFactory
    r = Check(f)
    Has "all good", r, "Passed 9; failed 0"
    Has "all good engine", r, "OK    Open with ADO: Microsoft.ACE.OLEDB.16.0"
    CB_T.Truth f.Closed >= 2, "closes what it opens"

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
    ReportFile
End Sub

' The report goes to a text file, so the check runs the same in Outlook and in Excel.
Private Sub ReportFile()
    Dim path As String, n As Integer, first As String, second As String
    path = Environ$("CB_TEST_DIR") & "/check.txt"
    CB_T.Start "PcCheck report file"
    CB_T.Truth CB_PcCheck.WriteReport(path, "Outlook 16.0" & vbLf & "Passed 9; failed 0"), "says it was written"
    n = FreeFile
    Open path For Input As #n
    Line Input #n, first
    Line Input #n, second
    Close #n
    CB_T.Eq first, "Outlook 16.0"
    CB_T.Eq second, "Passed 9; failed 0"
    CB_T.Truth Not CB_PcCheck.WriteReport(Environ$("CB_TEST_DIR"), "x"), "says when it can't be"
End Sub

Private Function Check(ByVal f As CBFakeFactory) As String
    Set CheckFactory = f
    Check = RunPcCheck("/tmp/no-such-contactbook.accdb")
End Function

Private Sub Has(ByVal what As String, ByVal text As String, ByVal part As String)
    CB_T.Start "PcCheck " & what
    CB_T.Has text, part
End Sub
