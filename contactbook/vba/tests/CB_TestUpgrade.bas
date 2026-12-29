Attribute VB_Name = "CB_TestUpgrade"
Option Explicit

Private Const BOOK As String = "/made/up/Book.accdb"

Private Function Steps(ByVal c As Collection) As String
    Dim i As Long
    For i = 1 To c.Count
        Steps = Steps & c.Item(i).GetText("Statement") & vbLf
    Next i
End Function

Private Function All(ByVal c As Collection) As String
    Dim i As Long
    For i = 1 To c.Count
        All = All & c.Item(i) & vbLf
    Next i
End Function

' What Connect logged for a book of that version (0 = no version row, as in version 1), or its error.
Private Function Opening(ByVal f As CBFakeAdo, ByVal version As Long) As String
    Dim s As CBAdoStore, c As Collection, times As Long
    For times = 1 To 2                             ' once on opening, once after the copy
        Set c = New Collection
        c.Add CB_Schema.RowOf("TableName", "Amici", "LastID", 10000)
        If version > 0 Then c.Add CB_Schema.RowOf("TableName", "(version)", "LastID", version)
        f.Answers.Add c
    Next times
    Set s = New CBAdoStore
    Set s.Factory = f
    On Error GoTo Failed
    s.Connect BOOK
    Opening = f.Log
    Exit Function
Failed:
    Opening = Err.Description
End Function

' The kinds of lines in a log, each run of the same kind once.
Private Function Shape(ByVal log As String) As String
    Dim lines As Variant, i As Long, word As String, last As String
    lines = Split(log, vbLf)
    For i = 0 To UBound(lines) - 1
        word = lines(i)
        If InStr(word, " ") > 0 Then word = Left$(word, InStr(word, " ") - 1)
        If word <> last Then Shape = Shape & word & " "
        last = word
    Next i
End Function

Public Sub Run()
    Dim f As CBFakeAdo, s As CBFakeStore, files As Collection, log As String, st As String, n As Long
    CB_T.Start "Statements"
    st = All(CB_Schema.CreateStatements(1))
    CB_T.EqNote InStr(st, "OnList") + InStr(st, "[Sheets]") + InStr(st, "TemplatePath"), 0, "version 1 has none of the new ones"
    st = All(CB_Schema.CreateStatements(2))
    CB_T.Has st, "[OnList] VARCHAR(255), [Picked] LONGTEXT, [ExtraContacts] VARCHAR(255))"
    CB_T.Has st, "CREATE TABLE [Sheets] ([SheetID] INTEGER NOT NULL"
    CB_T.Eq CB_Schema.UpgradeSteps(1).Count, 8
    st = Steps(CB_Schema.UpgradeSteps(1))
    CB_T.Has st, "ALTER TABLE [Listings] ADD COLUMN [OnList] VARCHAR(255)" & vbLf
    CB_T.Has st, "ALTER TABLE [Cases] ADD COLUMN [TemplatePath] LONGTEXT" & vbLf
    CB_T.Has st, "[SheetID] INTEGER NOT NULL CONSTRAINT FK_SheetRows_SheetID REFERENCES [Sheets] ([SheetID])"
    CB_T.Eq CB_Schema.UpgradeSteps(2).Count, 0

    Set files = New Collection
    files.Add BOOK
    TM_Util.FakeFsOn files
    CB_T.Start "UpgradesOnOpening"
    Set f = New CBFakeAdo
    log = Opening(f, 0)
    CB_T.EqNote Left$(Shape(log), 74), "open SELECT close copy open SELECT ALTER CREATE begin INSERT SELECT UPDATE", "backed up, then changed"
    CB_T.Has log, "INSERT INTO [Counters] ([TableName], [LastID]) VALUES (?, ?) <202/Sheets> <3/0>"
    CB_T.Has log, "INSERT INTO [Counters] ([TableName], [LastID]) VALUES (?, ?) <202/(version)> <3/2>" & vbLf & "commit" & vbLf
    CB_T.Has log, "<202/attorney_group> <202/Type>"
    CB_T.Start "HalfUpgraded"
    Set f = New CBFakeAdo
    f.Has = "[OnList] FROM [Listings]; [SheetID] FROM [Sheets]"
    log = Opening(f, 1)
    CB_T.EqNote InStr(log, "[OnList]") + InStr(log, "CREATE TABLE [Sheets]"), 0, "already there"
    CB_T.Has log, "ALTER TABLE [Listings] ADD COLUMN [Picked]"
    CB_T.Has log, "CREATE TABLE [SheetRows]"
    CB_T.Start "UpToDate"
    Set f = New CBFakeAdo
    CB_T.Eq Shape(Opening(f, 2)), "open SELECT "
    CB_T.Start "NewerBook"
    Set f = New CBFakeAdo
    CB_T.Eq Opening(f, 3), "Book.accdb was made by a newer version of these macros. Install that version to open it."
    CB_T.EqNote Right$(f.Log, 6), "close" & vbLf, "and let go of"
    CB_T.Start "NoCopyNoUpgrade"
    Set f = New CBFakeAdo
    f.NoCopy = True
    CB_T.Eq Opening(f, 1), "Couldn't back up the contact book, so nothing was changed: Permission denied"
    CB_T.EqNote InStr(f.Log, "ALTER"), 0, "no copy, no change"
    CB_T.EqNote Right$(f.Log, 6), "close" & vbLf, "and let go of"
    TM_Util.FakeFsOff

    CB_T.Start "SeedNewKeepsDeletions"
    Set s = New CBFakeStore
    CB_Schema.SeedDefaults s, 1
    CB_T.Eq s.RowsWith("Settings", "SettingName", "export_records_contacted").Count, 1
    CB_T.Eq s.RowsWith("Settings", "SettingName", "attorney_group").Count, 0
    s.Remove "HeadingMap", s.RowsWith("HeadingMap", "Heading", "Org Name").Item(1).Item("MapID")
    n = s.Rows("HeadingMap").Count
    CB_Schema.SeedNew s, 1
    CB_T.EqNote s.Rows("HeadingMap").Count, n + 1, "only Use, which is new"
    CB_T.Eq s.RowsWith("HeadingMap", "Heading", "Org Name").Count & s.RowsWith("HeadingMap", "Heading", "Use").Count, "01"
    CB_T.Eq CB_Schema.Setting(s, "attorney_group"), "Type"
    CB_T.Eq s.RowsWith("StatusMap", "StatusText", "Drafted").Item(1).GetText("Outcome"), "Drafted"
    CB_T.Eq s.RowsWith("Settings", "SettingName", "export_records_contacted").Count, 0
    CB_T.Start "NewBookSettings"
    Set s = New CBFakeStore
    CB_Schema.SeedDefaults s
    CB_T.Eq CB_Schema.Setting(s, "counts_as_contacted"), "sent"
    CB_T.Eq s.RowsWith("Settings", "SettingName", "export_records_contacted").Count, 0
End Sub
