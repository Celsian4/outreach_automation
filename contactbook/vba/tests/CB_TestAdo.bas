Attribute VB_Name = "CB_TestAdo"
Option Explicit

Private Sub Answer(ByVal f As CBFakeAdo, ByVal row As TMMap)
    Dim c As Collection
    Set c = New Collection
    If Not row Is Nothing Then c.Add row
    f.Answers.Add c
End Sub

Private Function Opened(ByVal f As CBFakeAdo, ByVal path As String) As CBAdoStore
    Dim s As CBAdoStore
    Set s = New CBAdoStore
    Set s.Factory = f
    Answer f, CB_Schema.RowOf("TableName", "(version)", "LastID", 2)
    s.Connect path
    f.Log = ""
    Set Opened = s
End Function

Private Function ConnectError(ByVal f As CBFakeAdo, ByVal path As String) As String
    Dim s As CBAdoStore
    Set s = New CBAdoStore
    Set s.Factory = f
    On Error GoTo Failed
    s.Connect path
    Exit Function
Failed:
    ConnectError = Err.Description
End Function

Private Function BackUpError(ByVal s As CBAdoStore) As String
    On Error GoTo Failed
    s.BackUp
    Exit Function
Failed:
    BackUpError = Err.Description
End Function

Public Sub Run()
    Dim f As CBFakeAdo, s As CBAdoStore, path As String, n As Long, r As TMMap, files As Collection
    path = "/made/up/Book.accdb"
    Set files = New Collection
    files.Add path
    TM_Util.FakeFsOn files

    CB_T.Start "ValuesAreParameters"
    Set f = New CBFakeAdo
    Set s = Opened(f, path)
    Answer f, CB_Schema.RowOf("LastID", 10007)
    n = s.Insert("Aliases", CB_Schema.RowOf("AmicusID", 10001, "AliasName", "O'Brien; ""x"" -- DROP"))
    CB_T.Eq n, 10008
    CB_T.Has f.Log, "INSERT INTO [Aliases] ([LinkID], [AmicusID], [AliasName]) VALUES (?, ?, ?) <3/10008> <3/10001> <202/O'Brien; ""x"" -- DROP>"
    CB_T.Has f.Log, "UPDATE [Counters] SET [LastID] = ? WHERE [TableName] = ? <3/10008> <202/Aliases>"
    CB_T.EqNote Left$(f.Log, 5) & Right$(f.Log, 7), "begin" & "commit" & vbLf, "ID and row saved together"
    CB_T.Start "EmptyAndLongText"
    f.Log = ""
    Answer f, CB_Schema.RowOf("TagID", 1)
    s.Update "Tags", 1, CB_Schema.RowOf("TagName", "", "Description", String$(300, "x"))
    CB_T.Has f.Log, "UPDATE [Tags] SET [TagName] = ?, [Description] = ? WHERE [TagID] = ? <202/Null> <203/xxx"
    Set r = CB_Schema.RowOf("TagID", Null, "TagName", Null, "TagGroup", "Type")
    Answer f, r
    Set r = s.Find("Tags", 1)
    CB_T.Eq r.GetText("TagName") & r.GetText("TagID") & r.GetText("TagGroup"), "0Type"
    CB_T.Start "RowsWith"
    f.Log = ""
    CB_T.Eq s.RowsWith("People", "AmicusID", "10001").Count, 0
    CB_T.Eq s.RowsWith("People", "Email", "").Count, 0
    CB_T.Eq f.Log, "SELECT * FROM [People] WHERE [AmicusID] = ? ORDER BY [PersonID] <3/10001>" & vbLf & "SELECT * FROM [People] WHERE [Email] IS NULL ORDER BY [PersonID]" & vbLf

    CB_T.Start "BackUp"
    f.Log = ""
    Answer f, CB_Schema.RowOf("TableName", "(version)", "LastID", 2)
    CB_T.Has s.BackUp(), "/made/up/Book 2"
    CB_T.EqNote Left$(f.Log, InStr(f.Log, "open") - 1), "close" & vbLf & "copy " & path & vbLf, "closed first, then copied, then opened"
    CB_T.Start "BackUpFails"
    f.NoCopy = True
    Answer f, CB_Schema.RowOf("TableName", "(version)", "LastID", 2)
    CB_T.Eq BackUpError(s), "Couldn't back up the contact book, so nothing was changed: Permission denied"
    s.BeginChange
    CB_T.Eq BackUpError(s), "Can't back up in the middle of a change."
    s.UndoChange

    CB_T.Start "Connect"
    Set f = New CBFakeAdo
    f.NoAce16 = True
    Answer f, CB_Schema.RowOf("TableName", "(version)", "LastID", 2)
    CB_T.Eq ConnectError(f, path), ""
    CB_T.Has f.Log, "OLEDB.12.0"
    CB_T.Eq ConnectError(New CBFakeAdo, path), "Book.accdb is a database, but not a contact book."
    CB_T.Eq ConnectError(New CBFakeAdo, "/made/up/Gone.accdb"), "Can't find the contact book /made/up/Gone.accdb."
    TM_Util.FakeFsOff

    CB_T.Start "Scenario"
    CB_T.Eq CB_SelfTest.DifferentLines(CB_SelfTest.Scenario(New CBFakeStore, Nothing, ""), CB_SelfTest.Scenario(New CBFakeStore, Nothing, "")), ""
    CB_T.Has CB_SelfTest.Scenario(New CBFakeStore, Nothing, ""), "Merged 1."
    CB_T.Has CB_SelfTest.Scenario(New CBFakeStore, Nothing, ""), "Deleted A10001 Example Rights League"
    If Len(Environ("CB_TEST_DIR")) > 0 Then CB_T.Has CB_SelfTest.Scenario(New CBFakeStore, Application, Environ("CB_TEST_DIR")), "drafts: 2 built, 1 marked Drafted, 0 unknown "
    CB_T.Eq CB_SelfTest.DifferentLines("a" & vbLf & "b", "a" & vbLf & "c"), "line 2: database <b>, expected <c>" & vbLf
End Sub
