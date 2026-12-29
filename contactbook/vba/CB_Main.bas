Attribute VB_Name = "CB_Main"
' What each button in the Contact Book window does. Press runs one: it asks what it needs through
' CB_Ask, calls CB_Flow or CB_Edit, shows sheets through CB_Screens, and returns what to say.
Option Explicit

Private Const APP As String = "ContactBook"
Private Const APP_VERSION As String = "2026-12-28"       ' change it with every new install file
Private Const CANCELLED As String = "Cancelled."
Private Const EDITED As String = "Edit the sheets in Excel, then press Save those sheets."

Public Problem As Boolean        ' the last answer from Press was an error
Public FakeState As TMMap        ' tests keep the settings here instead of in Windows
Public FakeStore As Object       ' and the book here, a CBFakeStore

Private mStore As Object         ' the open book, a CBAdoStore
Private mExcel As Object         ' the hidden Excel of the button being run
Private mBusy As Boolean
Private mToldCopy As String      ' the upgrade copy the person has been told about

Private Sub Fail(ByVal text As String)
    Err.Raise CB_Schema.CB_ERROR, "CB_Main", text
End Sub

Public Function WindowTitle() As String
    WindowTitle = "Contact Book (version " & APP_VERSION & ")"
End Function

Public Function IsBusy() As Boolean
    IsBusy = mBusy
End Function

' Runs the button with this caption and returns what to say.
Public Function Press(ByVal button As String) As String
    If mBusy Then
        Press = "Still working on the last button."
        Exit Function
    End If
    On Error GoTo Failed
    mBusy = True
    Problem = False
    Press = RunButton(button) & UpgradeNote()
    CB_Excel.CloseHidden mExcel
    mBusy = False
    Exit Function
Failed:
    Press = CB_Excel.Explain(Err.Number, Err.Description)
    Problem = True
    mBusy = False
    On Error Resume Next
    CB_Excel.CloseHidden mExcel
End Function

' Once, after a book from an older version was opened.
Private Function UpgradeNote() As String
    If mStore Is Nothing Then Exit Function
    If mStore.UpgradeCopy() = "" Or mStore.UpgradeCopy() = mToldCopy Then Exit Function
    mToldCopy = mStore.UpgradeCopy()
    UpgradeNote = vbLf & vbLf & "This book was brought up to date for this version. A copy from before is " & mToldCopy & "."
End Function

Private Function RunButton(ByVal button As String) As String
    Select Case button
    Case "New or open book"
        RunButton = OpenBook()
    Case "Choose case"
        RunButton = ChooseCase()
    Case "Import a sheet"
        RunButton = ImportSheet()
    Case "Apply import"
        RunButton = ApplyImport()
    Case "Show sheets"
        CB_Main.Book
        CB_Screens.Look
        RunButton = "The sheets are in Excel."
    Case "Find duplicates"
        RunButton = FindDuplicates()
    Case "Apply merges"
        RunButton = ApplyMerges()
    Case "List rules"
        RunButton = ShowRules()
    Case "Build list"
        RunButton = BuildList()
    Case "Show list"
        RunButton = ShowList()
    Case "Save list"
        RunButton = SaveList()
    Case "Export"
        RunButton = ExportList()
    Case "Mark as sent"
        RunButton = MarkAsSent()
    Case "Cases, tags, settings"
        RunButton = ShowTables()
    Case "Save those sheets"
        RunButton = SaveTables()
    Case "Book check"
        RunButton = CheckBook()
    Case Else
        Fail "There is no button called " & button & "."
    End Select
End Function

' ---------------------------------------------------------------- what is remembered

' Book, Case, ImportFile, ImportCase and TablesSaved, and about the List sheet its case (ListCase),
' what was on it when it was filled (ListSum) and whether that is still to be saved (ListNew). Kept
' in Windows' settings for this user, so an import under review outlasts a restart.
Public Function State(ByVal name As String) As String
    If FakeState Is Nothing Then
        State = GetSetting(APP, "State", name, "")
    Else
        State = FakeState.GetText(name)
    End If
End Function

Private Sub Remember(ByVal name As String, ByVal text As String)
    If FakeState Is Nothing Then
        SaveSetting APP, "State", name, text
    Else
        FakeState.Add name, text
    End If
End Sub

Private Function Hidden() As Object
    If mExcel Is Nothing Then Set mExcel = CB_Excel.NewHidden()
    Set Hidden = mExcel
End Function

' ---------------------------------------------------------------- the book

' The open book, opening the one used last if need be.
Public Function Book() As Object
    Dim path As String, s As Object
    If Not mStore Is Nothing Then
        If Len(mStore.Path()) > 0 Then
            CB_Screens.UseBook mStore.Path()
            Set Book = mStore
            Exit Function
        End If
    End If
    path = State("Book")
    If Len(path) = 0 Then Fail "Press New or open book first."
    Set s = NewStore()
    s.Connect path
    Set mStore = s
    CB_Screens.UseBook path
    Set Book = mStore
End Function

Private Function NewStore() As Object
    If FakeStore Is Nothing Then
        Set NewStore = New CBAdoStore
    Else
        Set NewStore = FakeStore
    End If
End Function

' When the window closes: lets go of the database and of Excel, which stays open.
Public Sub Leave()
    If Not mStore Is Nothing Then mStore.Disconnect
    Set mStore = Nothing
    CB_Screens.LetGo
End Sub

Private Function OpenBook() As String
    Dim answer As String, path As String, s As Object, old As Object
    OpenBook = CANCELLED
    answer = CB_Ask.YesNoCancel("Open a contact book you already have?" & vbLf & vbLf & "Yes = open one, No = make a new one")
    If Len(answer) = 0 Then Exit Function
    If answer = "yes" Then
        path = CB_Ask.PickOpen(Hidden(), "Open the contact book", "Contact book (*.accdb),*.accdb")
        If Len(path) = 0 Then Exit Function
        Set s = NewStore()
        s.Connect path
    Else
        path = CB_Ask.PickSave(Hidden(), "Where to keep the new contact book", "Contact book (*.accdb),*.accdb", "Contact Book.accdb")
        If Len(path) = 0 Then Exit Function
        Set s = NewStore()
        s.CreateNew path
    End If
    Set old = mStore
    Set mStore = s
    If Not old Is Nothing And Not old Is s Then old.Disconnect
    If path <> State("Book") Then
        ' The case, the import and the list belong to the book that was open before.
        Remember "Case", ""
        Remember "ImportFile", ""
        Remember "ImportCase", ""
        Remember "ListCase", ""
        Remember "ListSum", ""
        Remember "ListNew", ""
        Remember "TablesSaved", ""
    End If
    Remember "Book", path
    CB_Screens.UseBook path
    OpenBook = "The contact book is open: " & path
End Function

' ---------------------------------------------------------------- the case

' The case chosen last, or the one the person names now; 0 when they cancel.
Private Function CurrentCase() As Long
    CurrentCase = CaseIn(State("Case"))
    If CurrentCase = 0 Then CurrentCase = AskForCase()
End Function

' The case a remembered line names: "C1001 Doe v. Sample".
Private Function CaseIn(ByVal text As String) As Long
    If Len(text) = 0 Then Exit Function
    If InStr(text, " ") > 0 Then CaseIn = CB_Flow.CaseFor(Book(), Left$(text, InStr(text, " ") - 1))
    If CaseIn = 0 Then CaseIn = CB_Flow.CaseFor(Book(), text)
End Function

Private Function AskForCase() As Long
    Dim text As String, id As Long, due As String
    text = CB_Ask.Ask("Which case? Type its name or its ID (C1001). A new name adds the case.", "")
    If Len(text) = 0 Then Exit Function
    id = CB_Flow.CaseFor(Book(), text)
    If id = 0 Then
        If Not CB_Ask.Confirm("The book has no case """ & text & """. Add it?") Then Exit Function
        due = CB_Ask.Ask("When was or is its amicus brief due, such as 2026-06-01? Imports use the date to tell older contact details from newer ones. Leave it blank if you don't know.", "")
        id = CB_Flow.AddCase(Book(), text, due)
    End If
    Remember "Case", CB_Flow.CaseText(Book(), id)
    AskForCase = id
End Function

Private Function ChooseCase() As String
    Dim id As Long
    CB_Main.Book
    id = AskForCase()
    If id = 0 Then
        ChooseCase = CANCELLED
    Else
        ChooseCase = "The case is " & CB_Flow.CaseText(Book(), id) & "."
    End If
End Function

' ---------------------------------------------------------------- sheets

Private Function MarkFor(ByVal caseId As Long) As String
    MarkFor = CB_Flow.StampText(Book().Path(), CB_Schema.ShowId("Cases", caseId))
End Function

Private Function SheetFor(ByVal name As String, ByVal caseId As Long) As CBGrid
    Set SheetFor = CB_Screens.ReadBack(name, MarkFor(caseId))
End Function

' Clears sheets whose contents are now in the book. Excel may refuse; what was saved stands.
Private Function Cleared(ByVal names As String) As String
    Dim list As Variant, i As Long
    On Error GoTo Failed
    list = Split(names, "|")
    For i = 0 To UBound(list)
        CB_Screens.Wipe list(i)
    Next i
    Exit Function
Failed:
    Cleared = vbLf & vbLf & "This is saved, but Excel couldn't clear the " & Replace(names, "|", " and ") & " sheet. You can ignore what is on it."
End Function

' ---------------------------------------------------------------- import

Private Function ImportSheet() As String
    Dim path As String, names As Collection, sheetName As String, g As CBGrid, both As TMMap, caseId As Long
    ImportSheet = CANCELLED
    CB_Main.Book
    If Len(State("ImportFile")) > 0 Then
        If Not CB_Ask.Confirm("The import of " & State("ImportFile") & " is still on the Review sheet and hasn't been applied. Replace it?") Then Exit Function
    End If
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    If Not CB_Ask.Confirm("Import a past sheet for " & CB_Flow.CaseText(Book(), caseId) & "? To import it for another case, answer No and press Choose case.") Then Exit Function
    path = CB_Ask.PickOpen(Hidden(), "Choose the past-amicus sheet", "Excel workbooks (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls")
    If Len(path) = 0 Then Exit Function
    Set names = CB_Excel.SheetNames(Hidden(), path)
    If names.Count > 1 Then
        sheetName = PickSheet(names)
        If Len(sheetName) = 0 Then Exit Function
    ElseIf names.Count = 1 Then
        sheetName = names.Item(1)
    End If
    Set g = CB_Excel.ReadGrid(Hidden(), path, sheetName)
    Set both = CB_Flow.StartImport(Book(), g, caseId)
    CB_Screens.Fill "Categories", both.Item("Categories"), MarkFor(caseId)
    CB_Screens.Show "Review", both.Item("Review"), MarkFor(caseId), "check the Action column here and the Tags on the Categories sheet, then press Apply import in Outlook."
    Remember "ImportFile", TM_Util.PathName(path)
    Remember "ImportCase", CB_Flow.CaseText(Book(), caseId)
    ImportSheet = "Nothing is saved yet. In Excel, check the Action column on the Review sheet and the Tags on the Categories sheet, then press Apply import."
End Function

Private Function PickSheet(ByVal names As Collection) As String
    Dim text As String, i As Long, answer As String
    For i = 1 To names.Count
        text = text & i & "  " & names.Item(i) & vbLf
    Next i
    answer = CB_Ask.Ask("Which sheet? Type its number." & vbLf & vbLf & text, "1")
    If Len(answer) = 0 Then Exit Function
    For i = 1 To names.Count
        If answer = CStr(i) Then PickSheet = names.Item(i)
    Next i
    If Len(PickSheet) = 0 Then Fail "There is no sheet number " & answer & "."
End Function

Private Function ApplyImport() As String
    Dim caseId As Long, review As CBGrid, categories As CBGrid
    CB_Main.Book
    If Len(State("ImportFile")) = 0 Then Fail "There is no import to apply. Press Import a sheet first."
    caseId = CaseIn(State("ImportCase"))
    Set review = SheetFor("Review", caseId)
    Set categories = SheetFor("Categories", caseId)
    ApplyImport = CB_Flow.ApplyImport(Book(), review, categories, caseId, State("ImportFile"))
    Remember "ImportFile", ""
    Remember "ImportCase", ""
    ApplyImport = ApplyImport & Cleared("Review|Categories")
End Function

' ---------------------------------------------------------------- duplicates

Private Function FindDuplicates() As String
    Dim g As CBGrid
    Set g = CB_Flow.DuplicatesGrid(Book())
    If g.RowCount() < 2 Then
        FindDuplicates = "No likely duplicates."
        Exit Function
    End If
    CB_Screens.Show "Duplicates", g, MarkFor(0), "fill in Merged into, then press Apply merges in Outlook."
    FindDuplicates = "In Excel, for each pair on the Duplicates sheet, type the ID to keep under Merged into, or Not the same. Leave it blank to decide later. Then press Apply merges."
End Function

Private Function ApplyMerges() As String
    ApplyMerges = CB_Flow.ApplyDuplicates(Book(), SheetFor("Duplicates", 0))
    ApplyMerges = ApplyMerges & Cleared("Duplicates")
End Function

' ---------------------------------------------------------------- lists

Private Function ShowRules() As String
    Dim caseId As Long
    ShowRules = CANCELLED
    CB_Main.Book
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    CB_Screens.Show "List rules", CB_Flow.RulesGrid(Book(), caseId), MarkFor(caseId), "write the rules in the first two columns, then press Build list in Outlook."
    ShowRules = "In Excel, write the rules for " & CB_Flow.CaseText(Book(), caseId) & " in the first two columns of the List rules sheet, then press Build list."
End Function

Private Function BuildList() As String
    Dim list As TMMap, caseId As Long, rules As CBGrid
    BuildList = CANCELLED
    CB_Main.Book
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    Set rules = SheetFor("List rules", caseId)
    If Not MayReplaceList() Then Exit Function
    Set list = CB_Flow.BuildFromRules(Book(), rules, caseId)
    PutList caseId, list.Item("List"), True
    BuildList = CB_Flow.ListSummary(list) & vbLf & vbLf & "In Excel, check the contacts marked x, and clear On list beside any amicus to leave out. Then press Save list."
End Function

Private Function ShowList() As String
    Dim list As TMMap, caseId As Long
    ShowList = CANCELLED
    CB_Main.Book
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    Set list = CB_Flow.SavedGrid(Book(), caseId)
    If Not MayReplaceList() Then Exit Function
    PutList caseId, list.Item("List"), False
    ShowList = CB_Flow.ListSummary(list) & vbLf & vbLf & "This is the saved list of " & CB_Flow.CaseText(Book(), caseId) & ". If you change it in Excel, press Save list."
End Function

Private Function SaveList() As String
    Dim caseId As Long, g As CBGrid
    SaveList = CANCELLED
    CB_Main.Book
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    Set g = CB_Screens.ReadBack("List", ListMarkFor(caseId))
    SaveList = CB_Flow.SaveListSheet(Book(), g, caseId) & Refreshed(caseId)
End Function

Private Function ListMarkFor(ByVal caseId As Long) As String
    ListMarkFor = CB_Flow.StampText(Book().Path(), CB_Schema.ShowId("Cases", caseId), CB_Lists.ListMark(Book(), caseId))
End Function

' Fills the List sheet. isNew = it holds amici the book hasn't got on the case's list yet.
Private Sub PutList(ByVal caseId As Long, ByVal g As CBGrid, ByVal isNew As Boolean)
    Dim wasOpen As Boolean
    CB_Screens.Show "List", g, ListMarkFor(caseId), "check the contacts marked x, and clear On list for any to leave out, then press Save list in Outlook."
    Remember "ListCase", CB_Flow.CaseText(Book(), caseId)
    Remember "ListNew", IIf(isNew, "yes", "")
    Remember "ListSum", CB_Flow.SheetSum(CB_Screens.ReadFor("List", MarkFor(caseId), wasOpen))
End Sub

' False when the person keeps what they typed on the List sheet.
Private Function MayReplaceList() As Boolean
    Dim g As CBGrid, wasOpen As Boolean
    MayReplaceList = True
    If Len(State("ListCase")) = 0 Then Exit Function
    Set g = CB_Screens.ReadFor("List", MarkFor(CaseIn(State("ListCase"))), wasOpen)
    If g Is Nothing Then Exit Function
    If CB_Flow.SheetSum(g) = State("ListSum") Then Exit Function
    MayReplaceList = CB_Ask.Confirm("The List sheet of " & State("ListCase") & " has changes that aren't saved. Go on without them?")
End Function

' The List sheet when it is this case's and holds something the book doesn't, else Nothing.
Private Function UnsavedList(ByVal caseId As Long) As CBGrid
    Dim g As CBGrid, wasOpen As Boolean
    Set UnsavedList = Nothing
    If Len(State("ListCase")) = 0 Then Exit Function
    If CaseIn(State("ListCase")) <> caseId Then Exit Function
    Set g = CB_Screens.ReadFor("List", MarkFor(caseId), wasOpen)
    If g Is Nothing Then Exit Function
    If CB_Flow.SheetSum(g) = State("ListSum") And State("ListNew") <> "yes" Then Exit Function
    If Not wasOpen Then CB_Screens.HadBeenClosed "List"
    CB_Flow.CheckStamp g, ListMarkFor(caseId), "List"
    Set UnsavedList = g
End Function

' Saves the List sheet first when it holds something the book doesn't, and says so.
Private Function SaveShownList(ByVal caseId As Long) As String
    Dim g As CBGrid
    Set g = UnsavedList(caseId)
    If Not g Is Nothing Then SaveShownList = CB_Flow.SaveListSheet(Book(), g, caseId) & Refreshed(caseId) & vbLf & vbLf
End Function

' Shows the case's list again after it changed, when it is the one on the List sheet. The change
' itself is saved, so a busy Excel only gets a note.
Private Function Refreshed(ByVal caseId As Long) As String
    If Len(State("ListCase")) = 0 Then Exit Function
    If CaseIn(State("ListCase")) <> caseId Then Exit Function
    On Error GoTo Failed
    If CB_Lists.SavedList(Book(), caseId).Count = 0 Then
        CB_Screens.Wipe "List"
        Remember "ListCase", ""
    Else
        PutList caseId, CB_Flow.SavedGrid(Book(), caseId).Item("List"), False
    End If
    Exit Function
Failed:
    Refreshed = vbLf & "This is saved, but Excel couldn't refresh the List sheet. Press Show list before you change it again."
End Function

Private Function ExportList() As String
    Dim group As String, folder As String, caseId As Long, saved As String
    ExportList = CANCELLED
    CB_Main.Book
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    If UnsavedList(caseId) Is Nothing Then CB_Flow.NeedList Book(), caseId
    group = CB_Ask.Ask("Group the case sheet by which tag group? (Type, Interest area, or one of your own)", "Type")
    If Len(group) = 0 Then Exit Function
    folder = CB_Ask.PickFolder(Hidden(), "Where to save the two new files")
    If Len(folder) = 0 Then Exit Function
    saved = SaveShownList(caseId)
    ExportList = saved & CB_Flow.ExportList(Book(), Hidden(), caseId, folder, group)
End Function

Private Function MarkAsSent() As String
    Dim caseId As Long, who As TMMap, saved As String, n As Long
    MarkAsSent = CANCELLED
    CB_Main.Book
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    saved = SaveShownList(caseId)
    Set who = CB_Flow.MarkSent(Book(), caseId)
    If CB_Ask.Confirm(who.GetText("Question")) Then
        n = CB_Lists.SetProgress(Book(), caseId, who.Item("Ids"), "Contacted")
        MarkAsSent = saved & n & " marked Contacted on " & CB_Flow.CaseText(Book(), caseId) & "." & Refreshed(caseId)
    Else
        MarkAsSent = saved & "Nobody was marked."
    End If
End Function

' From the Find or edit window: onto the list of the case chosen in the Contact Book window.
Public Function AddToCase(ByVal amicusId As Long) As String
    Dim caseId As Long, saved As String
    caseId = CaseIn(State("Case"))
    If caseId = 0 Then Fail "Choose the case first: close this window and press Choose case."
    saved = SaveShownList(caseId)
    AddToCase = CB_Flow.AddToCase(Book(), amicusId, caseId) & Refreshed(caseId)
End Function

' ---------------------------------------------------------------- small tables and check

Private Sub PutTables()
    Dim names As Variant, i As Long
    names = Split(CB_Edit.EDIT_TABLES, " ")
    For i = 1 To UBound(names)
        CB_Screens.Fill names(i), CB_Edit.TableGrid(Book(), names(i)), MarkFor(0)
    Next i
    CB_Screens.Show names(0), CB_Edit.TableGrid(Book(), names(0)), MarkFor(0), "edit these sheets, then press Save those sheets in Outlook."
    Remember "TablesSaved", ""
End Sub

Private Function ShowTables() As String
    PutTables
    ShowTables = "There is a sheet each for " & Replace(CB_Edit.EDIT_TABLES, " ", ", ") & ". " & EDITED
End Function

Private Function SaveTables() As String
    Dim names As Variant, i As Long, grids As TMMap
    CB_Main.Book
    If State("TablesSaved") = "yes" Then Fail "These sheets were saved already. Press Cases, tags, settings to get them as they are now, then edit."
    names = Split(CB_Edit.EDIT_TABLES, " ")
    Set grids = New TMMap
    For i = 0 To UBound(names)
        grids.Add names(i), SheetFor(names(i), 0)
    Next i
    SaveTables = CB_Edit.SaveTables(Book(), grids)
    ' Until the sheets show the IDs of their new rows, saving them again would add those rows twice.
    Remember "TablesSaved", "yes"
    On Error GoTo Failed
    PutTables
    Exit Function
Failed:
    SaveTables = SaveTables & vbLf & "The changes are saved, but Excel couldn't refresh the sheets. Press Cases, tags, settings before you edit them again."
End Function

Private Function CheckBook() As String
    Dim g As CBGrid
    Set g = CB_Flow.CheckGrid(Book())
    If g.RowCount() < 2 Then
        CheckBook = "No problems found."
        Exit Function
    End If
    CB_Screens.Show "Book check", g, MarkFor(0), ""
    CheckBook = (g.RowCount() - 1) & IIf(g.RowCount() = 2, " problem", " problems") & " found. See the Book check sheet in Excel."
End Function

' From the Find or edit window.
Public Sub ShowProfile(ByVal amicusId As Long)
    CB_Screens.Show "Profile", CB_Reports.ProfileGrid(CB_Reports.Profile(Book(), amicusId)), MarkFor(0), ""
End Sub
