Attribute VB_Name = "CB_Main"
' What each button in the Contact Book window does. Press runs one: it asks what it needs through
' CB_Ask, calls CB_Flow or CB_Edit, shows sheets through CB_Screens, and returns what to say.
Option Explicit

Private Const APP As String = "ContactBook"
Private Const APP_VERSION As String = "2026-12-30"       ' change it with every new install file
Private Const CANCELLED As String = "Cancelled."
Private Const REVIEW_NEXT As String = "Nothing is saved yet. In Excel, check the Action column on the Review sheet and the Tags on the Categories sheet, then press Apply review."
Private Const RETURN_NEXT As String = "Nothing is saved yet. In Excel, check the Action column on the Review sheet, then press Apply review. You can type another action there: Update, Swap (another contact in this one's place), Drop (don't use this contact), Take off (the whole amicus), Note, or Keep to leave the book as it is."
Private Const EDITED As String = "Edit the sheets in Excel, then press Save those sheets."

Public Problem As Boolean        ' the last answer from Press was an error
Public Merged As Boolean         ' the last Apply merges merged something
Public FakeState As TMMap        ' tests keep the settings here instead of in Windows
Public FakeStore As Object       ' and the book here, a CBFakeStore
Public FakeOutlook As Object     ' and Outlook here, a TMFakeOutlook
Public Opened As String          ' with FakeState: the file or folder that would have been opened
Public Progress As Object        ' the Generate emails window, told how far a build is
Public Choice As String          ' the attachment picked in that window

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
    Case "Use these columns"
        RunButton = UseColumns()
    Case "Apply review"
        RunButton = ApplyReview()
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
    Case "Generate emails"
        RunButton = StartDrafts()
    Case "Choose template"
        RunButton = ChooseTemplate()
    Case "Add attachment"
        RunButton = AddAttachment()
    Case "Remove attachment"
        RunButton = RemoveAttachment()
    Case "New email sheet"
        RunButton = NewEmailSheet()
    Case "Choose email sheet"
        RunButton = ChooseEmailSheet()
    Case "Show email sheet"
        RunButton = ShowEmailSheet()
    Case "Check emails"
        RunButton = CheckEmails()
    Case "Generate drafts"
        RunButton = GenerateDrafts()
    Case "Open drafts folder"
        RunButton = OpenDrafts()
    Case "Attorney sheet"
        RunButton = AttorneySheet()
    Case "Bring back a sheet"
        RunButton = BringBack()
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

' Book, Case, ImportFile, ImportPath, ImportTab, ImportChoices, ImportCase, ImportKind (what a sheet
' that came back is, "attorney" or "email"; nothing for an import) and TablesSaved, and about
' the List sheet its case (ListCase), what was on it when it was filled (ListSum) and whether that is
' still to be saved (ListNew). Kept in Windows' settings for this user, so an import under review
' outlasts a restart. ImportFile is only set once there is a Review sheet; ImportPath as soon as there
' is a Columns sheet.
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
        Remember "ImportPath", ""
        Remember "ImportChoices", ""
        Remember "ImportCase", ""
        Remember "ImportAdded", ""
        Remember "ImportKind", ""
        Remember "ListCase", ""
        Remember "ListSum", ""
        Remember "ListNew", ""
        Remember "TablesSaved", ""
        Remember "MergeSheets", ""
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

Private Function MayReplaceReview() As Boolean
    MayReplaceReview = True
    If Len(State("ImportFile")) = 0 Then Exit Function
    MayReplaceReview = CB_Ask.Confirm(IIf(Len(State("ImportKind")) > 0, "What changed on ", "The import of ") & State("ImportFile") & " is still on the Review sheet and hasn't been applied. Replace it?")
End Function

Private Function ImportSheet() As String
    Dim path As String, names As Collection, sheetName As String, g As CBGrid, both As TMMap, caseId As Long, fields As Variant, unknown As String, top As Long, added As String
    ImportSheet = CANCELLED
    Set both = Nothing
    CB_Main.Book
    If Not MayReplaceReview() Then Exit Function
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
    added = AskDate(TM_Util.PathName(path))
    If Len(added) = 0 Then Exit Function
    Set g = CB_Excel.ReadGrid(Hidden(), path, sheetName)
    fields = CB_Import.GuessFields(Book(), g)
    top = CB_Import.HeadingRow(Book(), g)
    ForgetReview
    If CB_Import.HasName(fields) Then Set both = CB_Flow.StartImport(Book(), g, caseId, fields)
    CB_Screens.Fill "Columns", CB_Import.ColumnsGrid(g, fields, top), MarkFor(caseId)
    Remember "ImportPath", path
    Remember "ImportTab", sheetName
    Remember "ImportCase", CB_Flow.CaseText(Book(), caseId)
    ' Today's date is that of the day the review is applied.
    Remember "ImportAdded", IIf(added = CB_Schema.Today(), "", added)
    If both Is Nothing Then
        CB_Screens.Wipe "Review"
        CB_Screens.Wipe "Categories"
        CB_Screens.Front "Columns", "under Goes to, type Organization beside the column that names the amicus, check the others, then press Use these columns in Outlook."
        ImportSheet = "None of the headings in row 1 is one the book knows for the organization. In Excel, on the Columns sheet, type Organization under Goes to beside the column that names the amicus, check the others, then press Use these columns."
        Exit Function
    End If
    PutReview both, path, caseId, ChoicesOn(CB_Import.ColumnsGrid(g, fields, top))
    ImportSheet = REVIEW_NEXT & vbLf & vbLf & "What this sheet adds will have the date added " & added & "."
    unknown = CB_Import.UnknownHeadings(g, fields, top)
    If Len(unknown) > 0 Then ImportSheet = ImportSheet & vbLf & vbLf & "The book doesn't know these headings, so what is under them went to Notes: " & unknown & "."
    ImportSheet = ImportSheet & vbLf & vbLf & "If a column went to the wrong place, change it on the Columns sheet and press Use these columns before you edit Review."
End Function

' The Date added for what the sheet adds, asked until it is a date; "" when cancelled.
Private Function AskDate(ByVal fileName As String) As String
    Dim question As String, text As String
    question = "Date added for new amici and contacts from " & fileName & ":" & vbLf & vbLf & "Keep today's date, or type an older one if the sheet is from a while ago, such as 2024-03-15 or just 2024. Contacts that nobody has confirmed since a date long ago are flagged as maybe outdated."
    text = CB_Ask.Ask(question, CB_Schema.Today())
    Do While Len(text) > 0
        If Len(CB_Dates.Wrong(text)) = 0 Then
            AskDate = CB_Dates.ReadDate(text)
            Exit Function
        End If
        text = CB_Ask.Ask(CB_Dates.Wrong(text) & vbLf & vbLf & question, CB_Schema.Today())
    Loop
End Function

' What is under Goes to on a Columns sheet, to see later whether it was changed.
Private Function ChoicesOn(ByVal columns As CBGrid) As String
    Dim r As Long, list As String
    For r = 2 To columns.RowCount()
        If Len(columns.Under(r, "Column")) > 0 Then list = list & columns.Under(r, "Column") & "=" & CB_Text.PlainWords(columns.Under(r, "Goes to")) & ";"
    Next r
    ChoicesOn = list
End Function

' Review is made with the columns as they were; a change made since would be lost without a word.
Private Sub CheckColumns(ByVal caseId As Long)
    Dim now0 As String
    If Len(State("ImportChoices")) = 0 Then Exit Sub
    On Error GoTo Unreadable
    now0 = ChoicesOn(SheetFor("Columns", caseId))
    On Error GoTo 0
    If now0 <> State("ImportChoices") Then Fail "The Columns sheet was changed after Review was made, so nothing was saved. Press Use these columns to make Review again with the change, or put the Columns sheet back as it was."
    Exit Sub
Unreadable:
    If InStr(Err.Description, "There is no Columns sheet") = 0 Then Fail Err.Description
End Sub

Private Sub PutReview(ByVal both As TMMap, ByVal path As String, ByVal caseId As Long, ByVal choices As String)
    CB_Screens.Fill "Categories", both.Item("Categories"), MarkFor(caseId)
    CB_Screens.Show "Review", both.Item("Review"), MarkFor(caseId), "check the Action column here and the Tags on the Categories sheet, then press Apply review in Outlook."
    Remember "ImportChoices", choices
    Remember "ImportFile", TM_Util.PathName(path)
End Sub

Private Function HasTab(ByVal path As String, ByVal tabName As String) As Boolean
    Dim names As Collection, i As Long
    If Not TM_Util.FileExists(path) Then Exit Function
    Set names = CB_Excel.SheetNames(Hidden(), path)
    For i = 1 To names.Count
        If names.Item(i) = tabName Then HasTab = True
    Next i
End Function

' Reads the past sheet again with the columns as the person set them on the Columns sheet.
Private Function UseColumns() As String
    Dim caseId As Long, columns As CBGrid, g As CBGrid, path As String, fields As Variant
    CB_Main.Book
    path = State("ImportPath")
    If Len(State("ImportKind")) > 0 Then Fail "The Review sheet holds what changed on " & State("ImportFile") & ", not an import, so there are no columns to choose. Press Apply review."
    If Len(path) = 0 And Len(State("ImportFile")) > 0 Then Fail "The import of " & State("ImportFile") & " was started with an earlier version, which had no Columns sheet. Press Apply review to save it as it is, or Import a sheet to start it again."
    If Len(path) = 0 Then Fail "There is no sheet being imported. Press Import a sheet first."
    caseId = CaseIn(State("ImportCase"))
    Set columns = SheetFor("Columns", caseId)
    If Not HasTab(path, State("ImportTab")) Then Fail TM_Util.PathName(path) & " was moved or its sheet was renamed. Press Import a sheet and choose it again."
    Set g = CB_Excel.ReadGrid(Hidden(), path, State("ImportTab"))
    fields = CB_Import.FieldsChosen(Book(), g, columns)
    If Len(State("ImportFile")) > 0 Then
        If Not CB_Ask.Confirm("Read " & TM_Util.PathName(path) & " again with these columns? Anything you changed on the Review and Categories sheets is replaced.") Then
            UseColumns = CANCELLED
            Exit Function
        End If
    End If
    PutReview CB_Flow.StartImport(Book(), g, caseId, fields), path, caseId, ChoicesOn(columns)
    UseColumns = "Read again with your columns. The book's usual headings are as they were." & vbLf & vbLf & REVIEW_NEXT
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

Private Function ApplyReview() As String
    Dim caseId As Long, review As CBGrid, categories As CBGrid, kind As String, saved As String
    CB_Main.Book
    kind = State("ImportKind")
    If Len(State("ImportFile")) = 0 And Len(State("ImportPath")) > 0 Then Fail "Say what the columns of " & TM_Util.PathName(State("ImportPath")) & " are first: on the Columns sheet in Excel, then press Use these columns."
    If Len(State("ImportFile")) = 0 Then Fail "There is nothing to apply. Press Import a sheet or Bring back a sheet first."
    caseId = CaseIn(State("ImportCase"))
    Set review = SheetFor("Review", caseId)
    Set categories = SheetFor("Categories", caseId)
    If Len(kind) = 0 Then
        CheckColumns caseId
    Else
        saved = SaveShownList(caseId)
    End If
    ApplyReview = saved & CB_Flow.ApplyReview(Book(), review, categories, caseId, State("ImportFile"), Len(kind) > 0, State("ImportAdded"))
    ForgetReview
    ApplyReview = ApplyReview & Cleared("Review|Categories|Columns")
    If Len(kind) > 0 Then ApplyReview = ApplyReview & Refreshed(caseId) & OfferOther(caseId, kind)
End Function

Private Sub ForgetReview()
    Remember "ImportFile", ""
    Remember "ImportPath", ""
    Remember "ImportChoices", ""
    Remember "ImportCase", ""
    Remember "ImportAdded", ""
    Remember "ImportKind", ""
End Sub

' ---------------------------------------------------------------- attorney sheets

Private Function AttorneySheet() As String
    Dim folder As String, caseId As Long, saved As String
    AttorneySheet = CANCELLED
    CB_Main.Book
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    If UnsavedList(caseId) Is Nothing Then CB_Flow.NeedList Book(), caseId
    folder = FolderFor(caseId, "attorney")
    If Len(folder) = 0 Then Exit Function
    saved = SaveShownList(caseId)
    AttorneySheet = saved & WrittenAttorney(caseId, folder)
End Function

Private Function WrittenAttorney(ByVal caseId As Long, ByVal folder As String) As String
    Dim path As String, n As Long
    path = CB_Flow.WriteAttorney(Book(), Hidden(), caseId, folder)
    n = CB_Lists.SavedList(Book(), caseId).Count
    WrittenAttorney = "Saved in " & folder & ":" & vbLf & TM_Util.PathName(path) & " (" & n & IIf(n = 1, " amicus)", " amici)") & vbLf & _
                      "When it comes back, press Bring back a sheet. Deleted rows, edits, strike-through and comments are all read."
End Function

Private Function BringBack() As String
    Dim path As String, caseId As Long, back As TMMap, answers As TMMap, found As TMMap, saved As String, fileName As String, text As String
    BringBack = CANCELLED
    CB_Main.Book
    If Not MayReplaceReview() Then Exit Function
    caseId = CurrentCase()
    If caseId = 0 Then Exit Function
    path = CB_Ask.PickOpen(Hidden(), "Choose the sheet that came back for " & CB_Flow.CaseText(Book(), caseId), "Excel workbooks (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls")
    If Len(path) = 0 Then Exit Function
    fileName = TM_Util.PathName(path)
    Set back = CB_Excel.ReadReturned(Hidden(), path, Book())
    saved = SaveShownList(caseId)
    Set answers = New TMMap
    Do
        Set found = CB_Flow.BringBack(Book(), back, fileName, caseId, answers)
        If Len(found.GetText("Question")) = 0 Then Exit Do
        If answers.Exists(found.GetText("QuestionId")) Then Fail found.GetText("Question")
        If Not CB_Ask.Confirm(found.GetText("Question")) Then
            If Len(saved) > 0 Then BringBack = saved & CANCELLED
            Exit Function
        End If
        answers.Add found.GetText("QuestionId"), True
    Loop
    ForgetReview
    If found.Item("Count") = 0 Then
        text = Cleared("Review|Categories|Columns")
        BringBack = saved & fileName & ": " & found.GetText("Summary") & text & OfferOther(caseId, back.GetText("Kind"))
        Exit Function
    End If
    CB_Screens.Wipe "Columns"
    CB_Screens.Fill "Categories", found.Item("Categories"), MarkFor(caseId)
    CB_Screens.Show "Review", found.Item("Review"), MarkFor(caseId), "check the Action column, then press Apply review in Outlook."
    Remember "ImportCase", CB_Flow.CaseText(Book(), caseId)
    Remember "ImportKind", back.GetText("Kind")
    Remember "ImportFile", fileName
    BringBack = saved & fileName & ": " & found.GetText("Summary") & vbLf & vbLf & RETURN_NEXT
End Function

' After an attorney sheet the email sheet comes next, and the other way round. What was applied
' is saved, so a problem here only gets a note.
Private Function OfferOther(ByVal caseId As Long, ByVal kind As String) As String
    Dim folder As String, other As String, written As String
    On Error GoTo Failed
    If CB_Lists.SavedList(Book(), caseId).Count = 0 Then Exit Function
    other = IIf(kind = "email", "attorney", "email")
    If Not CB_Ask.Confirm("Write the " & other & " sheet now?") Then Exit Function
    folder = FolderFor(caseId, other)
    If Len(folder) = 0 Then Exit Function
    If other = "email" Then
        written = MakeEmailSheet(caseId, folder)
    Else
        written = WrittenAttorney(caseId, folder)
    End If
    If Len(written) > 0 Then OfferOther = vbLf & vbLf & written
    Exit Function
Failed:
    OfferOther = vbLf & vbLf & "The " & other & " sheet wasn't written: " & CB_Excel.Explain(Err.Number, Err.Description)
End Function

' ---------------------------------------------------------------- merging, from the Find or edit window

' Which merge sheets wait to be applied, the one shown last first: "Merge people|Duplicates".
Private Sub KeepWaiting(ByVal name As String, ByVal waits As Boolean)
    Dim list As Variant, i As Long, text As String
    If waits Then text = name
    list = Split(State("MergeSheets"), "|")
    For i = 0 To UBound(list)
        If list(i) <> name Then text = text & IIf(Len(text) > 0, "|", "") & list(i)
    Next i
    Remember "MergeSheets", text
End Sub

Private Function FindDuplicates() As String
    Dim g As CBGrid
    Set g = CB_Flow.DuplicatesGrid(Book())
    If g.RowCount() < 2 Then
        KeepWaiting "Duplicates", False
        FindDuplicates = "No likely duplicates."
        Exit Function
    End If
    CB_Screens.Show "Duplicates", g, MarkFor(0), "fill in Merged into (blank decides later), then press Apply merges in the Find or edit window."
    KeepWaiting "Duplicates", True
    FindDuplicates = "In Excel, type the ID to keep under Merged into, or Not the same. Then press Apply merges here."
End Function

Private Function ApplyMerges() As String
    Dim name As String, rest As String, g As CBGrid
    Merged = False
    CB_Main.Book
    name = State("MergeSheets")
    If Len(name) = 0 Then Fail "There is nothing to merge yet. Press Find duplicates, or choose an entry and press Merge this amicus or Merge this person."
    If InStr(name, "|") > 0 Then
        rest = Mid$(name, InStr(name, "|") + 1)
        name = Left$(name, InStr(name, "|") - 1)
    End If
    Set g = WaitingSheet(name)
    If name = "Duplicates" Then
        ApplyMerges = CB_Flow.ApplyDuplicates(Book(), g)
        Merged = (ApplyMerges <> "Nothing to merge.")
        If Not Merged Then
            ApplyMerges = "Nothing under Merged into on the Duplicates sheet is left to merge."
            If Len(rest) > 0 Then KeepWaiting rest, True      ' its turn
        End If
    Else
        ApplyMerges = ApplyPeople(g)
        If ApplyMerges = CANCELLED Then Exit Function
    End If
    If Merged Or name <> "Duplicates" Then
        KeepWaiting name, False
        ApplyMerges = ApplyMerges & Cleared(name)
    End If
    If Len(rest) > 0 Then ApplyMerges = ApplyMerges & vbLf & vbLf & "The " & rest & " sheet is waiting too. Press Apply merges again for that one."
End Function

' A sheet that was deleted or emptied by hand no longer waits, or it would be in the way for good.
Private Function WaitingSheet(ByVal name As String) As CBGrid
    Dim number As Long, text As String
    On Error GoTo Failed
    Set WaitingSheet = SheetFor(name, 0)
    Exit Function
Failed:
    number = Err.Number
    text = Err.Description
    If InStr(text, "There is no " & name & " sheet") > 0 Or InStr(text, name & " sheet is empty") > 0 Then KeepWaiting name, False
    Err.Raise number, "CB_Main", text
End Function

' Always asks: the sheet may have been left there days ago. No puts it aside.
Private Function ApplyPeople(ByVal g As CBGrid) As String
    Dim question As String
    ApplyPeople = CB_People.Gone(Book(), g)
    If Len(ApplyPeople) > 0 Then Exit Function
    ApplyPeople = CANCELLED
    Select Case CB_Ask.YesNoCancel(CB_People.PairText(Book(), g) & ", with what is under Keep on the Merge people sheet?" & vbLf & vbLf & "Yes = merge them" & vbLf & "No = don't, and clear the sheet" & vbLf & "Cancel = leave the sheet for later")
    Case "yes"
        question = CB_People.Question(Book(), g)
        If Len(question) > 0 Then
            If Not CB_Ask.Confirm(question) Then Exit Function
        End If
        ApplyPeople = CB_People.Apply(Book(), g)
        Merged = True
    Case "no"
        ApplyPeople = "Nothing was merged, and the Merge people sheet is cleared."
    End Select
End Function

' Puts two people side by side on the Merge people sheet.
Public Function MergePeople(ByVal staysId As Long, ByVal goesId As Long) As String
    CB_Screens.Show "Merge people", CB_People.MergeGrid(Book(), staysId, goesId), MarkFor(0), "the details that differ are bold; type what to keep under Keep, then press Apply merges in the Find or edit window."
    KeepWaiting "Merge people", True
    MergePeople = "Nothing is merged yet. In Excel, type what to keep under Keep, then press Apply merges here."
End Function

' Makes two amici one, after asking. Two individuals are one person twice, so they go on the Merge
' people sheet, which merges both the people and the amici.
Public Function MergeAmici(ByVal staysId As Long, ByVal goesId As Long) As String
    Dim stays As TMMap, goes As TMMap, question As String, one As Long, other As Long, merges As Collection, names As String
    Set stays = Book().Find("Amici", staysId)
    Set goes = Book().Find("Amici", goesId)
    If stays.GetText("Kind") = "Individual" And goes.GetText("Kind") = "Individual" Then
        one = OnlyPerson(staysId)
        other = OnlyPerson(goesId)
        If one > 0 And other > 0 Then
            MergeAmici = MergePeople(one, other)
            Exit Function
        End If
    End If
    names = CB_Schema.ShowId("Amici", goesId) & " " & goes.GetText("AmicusName")
    question = "Merge these two amici?" & vbLf & vbLf & "Stays: " & CB_Schema.ShowId("Amici", staysId) & " " & stays.GetText("AmicusName") & vbLf & "Becomes part of it: " & names & vbLf & vbLf
    question = question & "The one that stays gets the people, tags, notes, other names and case history of both. The book is backed up first."
    If goes.GetText("Status") = "Do not contact" And stays.GetText("Status") <> "Do not contact" Then question = question & vbLf & vbLf & CB_Schema.ShowId("Amici", goesId) & " asked not to be contacted, so lists will leave the merged amicus out."
    If Not CB_Ask.Confirm(question) Then
        MergeAmici = CANCELLED
        Exit Function
    End If
    Set merges = New Collection
    merges.Add CB_Schema.RowOf("Kind", "Amici", "FromID", goesId, "IntoID", staysId)
    CB_Merge.ApplyMerges Book(), merges
    MergeAmici = names & " is now part of " & CB_Schema.ShowId("Amici", staysId) & " " & stays.GetText("AmicusName") & "."
End Function

' From the Find or edit window: takes an amicus out of the book, after asking.
Public Function DeleteAmicus(ByVal amicusId As Long) As String
    DeleteAmicus = Deleting("Amici", amicusId, CB_Delete.AmicusQuestion(Book(), amicusId))
End Function

' The same for a person.
Public Function DeletePerson(ByVal personId As Long) As String
    DeletePerson = Deleting("People", personId, CB_Delete.PersonQuestion(Book(), personId))
End Function

Private Function Deleting(ByVal table As String, ByVal id As Long, ByVal question As String) As String
    Dim caseId As Long, saved As String, failure As String
    Problem = False
    If Not CB_Ask.Confirm(question, True) Then
        Deleting = CANCELLED
        Exit Function
    End If
    caseId = CaseShowing(table, id)
    If caseId > 0 Then saved = SaveShownList(caseId)
    On Error GoTo Failed
    If table = "Amici" Then
        Deleting = saved & CB_Delete.DeleteAmicus(Book(), id)
    Else
        Deleting = saved & CB_Delete.DeletePerson(Book(), id)
    End If
    On Error GoTo 0
    If caseId > 0 Then Deleting = Deleting & Refreshed(caseId)
    Exit Function
Failed:
    failure = Err.Description
    Fail saved & failure
End Function

' The case of the List sheet when deleting this entry changes that case's list, else 0. What was typed
' there has to be saved first: afterwards the sheet would be out of date, and couldn't be.
Private Function CaseShowing(ByVal table As String, ByVal id As Long) As Long
    Dim g As CBGrid, wasOpen As Boolean, caseId As Long, r As Long, c As Long, touched As Boolean, name As String
    If Len(State("ListCase")) = 0 Then Exit Function
    caseId = CaseIn(State("ListCase"))
    If caseId = 0 Then Exit Function
    Set g = CB_Screens.ReadFor("List", MarkFor(caseId), wasOpen)
    If g Is Nothing Then Exit Function
    touched = CB_Delete.Touches(Book(), table, id, caseId)
    name = CB_Schema.ShowId(table, id) & " "
    For r = 2 To g.RowCount()
        For c = 1 To g.ColCount()
            If Left$(g.Text(r, c) & " ", Len(name)) = name Then touched = True
        Next c
    Next r
    If Not touched Then Exit Function
    If Not wasOpen And (CB_Flow.SheetSum(g) <> State("ListSum") Or State("ListNew") = "yes") Then CB_Screens.HadBeenClosed "List"
    CaseShowing = caseId
End Function

' The one person of an amicus, or 0 when it has none or several.
Private Function OnlyPerson(ByVal amicusId As Long) As Long
    Dim people As Collection, i As Long, found As Long
    Set people = Book().RowsWith("People", "AmicusID", amicusId)
    For i = 1 To people.Count
        If people.Item(i).GetText("Status") <> "Merged" Then
            If found > 0 Then Exit Function
            found = people.Item(i).Item("PersonID")
        End If
    Next i
    OnlyPerson = found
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

' ---------------------------------------------------------------- generating emails

' A note about a case that isn't in the book: Sheet (an email sheet the person chose instead of the
' latest), Changed (template, files: chosen in the window since the latest sheet was made) and Folder
' (the last build). Kept with the book's path, since another book has other cases with these IDs.
Private Function CaseNote(ByVal caseId As Long, ByVal name As String) As String
    Dim text As String, book0 As String
    text = State(name & " " & CB_Schema.ShowId("Cases", caseId))
    book0 = Book().Path() & "|"
    If Left$(text, Len(book0)) = book0 Then CaseNote = Mid$(text, Len(book0) + 1)
End Function

Private Sub KeepNote(ByVal caseId As Long, ByVal name As String, ByVal text As String)
    Remember name & " " & CB_Schema.ShowId("Cases", caseId), Book().Path() & "|" & text
End Sub

Private Function Outlook0() As Object
    If FakeOutlook Is Nothing Then
        Set Outlook0 = TM_Main.OutlookAdapter()
    Else
        Set Outlook0 = FakeOutlook
    End If
End Function

Private Sub OpenOnScreen(ByVal path As String)
    If FakeState Is Nothing Then
        TM_Main.OpenFolder path          ' File Explorer opens files too, each with its own program
    Else
        Opened = path
    End If
End Sub

' What the Generate emails window shows: Case, Template, Files (a Collection), Sheet and Folder.
Public Function Drafts() As TMMap
    Dim out As TMMap, caseId As Long, c As TMMap
    Set out = CB_Schema.RowOf("Case", "", "Template", "", "Sheet", "", "Folder", "")
    out.Add "Files", New Collection
    Set Drafts = out
    On Error GoTo NoBook                 ' the buttons say what is wrong
    caseId = CaseIn(State("Case"))
    If caseId = 0 Then Exit Function
    Set c = Book().Find("Cases", caseId)
    out.Add "Case", CB_Flow.CaseText(Book(), caseId)
    out.Add "Template", c.GetText("TemplatePath")
    out.Add "Files", FilesOf(c)
    out.Add "Sheet", SheetInUse(caseId)
    out.Add "Folder", CaseNote(caseId, "Folder")
NoBook:
End Function

Private Function FilesOf(ByVal c As TMMap) As Collection
    Dim out As Collection, parts As Variant, i As Long
    Set out = New Collection
    parts = Split(c.GetText("AttachmentPaths"), vbLf)
    For i = 0 To UBound(parts)
        If Len(parts(i)) > 0 Then out.Add CStr(parts(i))
    Next i
    Set FilesOf = out
End Function

' The email sheet the person chose, else the case's latest; "" when there is none.
Private Function SheetInUse(ByVal caseId As Long) As String
    Dim last As TMMap
    SheetInUse = CaseNote(caseId, "Sheet")
    If Len(SheetInUse) > 0 Then Exit Function
    Set last = CB_Sheets.Latest(Book(), caseId, "email")
    If Not last Is Nothing Then SheetInUse = last.GetText("FilePath")
End Function

Private Function ThisCase() As Long
    CB_Main.Book
    ThisCase = CaseIn(State("Case"))
    If ThisCase = 0 Then Fail "Choose the case first: press Choose case in the Contact Book window."
End Function

Private Function StartDrafts() As String
    Dim caseId As Long
    CB_Main.Book
    caseId = CurrentCase()
    If caseId = 0 Then
        StartDrafts = CANCELLED
    Else
        StartDrafts = "The Generate emails window is for " & CB_Flow.CaseText(Book(), caseId) & "."
    End If
End Function

Private Sub KeepChoice(ByVal caseId As Long, ByVal column As String, ByVal text As String, ByVal what As String)
    Dim changed As String
    Book().Update "Cases", caseId, CB_Schema.RowOf(column, text)
    changed = CaseNote(caseId, "Changed")
    If InStr(changed, what) = 0 Then KeepNote caseId, "Changed", Trim$(changed & " " & what)
End Sub

Private Function ReadTemplate(ByVal path As String) As TMTemplateInfo
    If Not TM_Util.FileExists(path) Then Fail "The template isn't there any more: " & path & ". Press Browse and choose it again."
    On Error GoTo Failed
    Set ReadTemplate = Outlook0().ReadTemplate(path)
    Exit Function
Failed:
    Fail "Couldn't open " & TM_Util.PathName(path) & " in Outlook: " & Err.Description
End Function

Private Function ChooseTemplate() As String
    Dim caseId As Long, path As String, fields As Collection
    ChooseTemplate = CANCELLED
    caseId = ThisCase()
    path = CB_Ask.PickOpen(Hidden(), "Choose the email template", "Outlook templates (*.oft;*.msg),*.oft;*.msg")
    If Len(path) = 0 Then Exit Function
    Set fields = CB_Generate.FieldsOf(ReadTemplate(path))
    KeepChoice caseId, "TemplatePath", path, "template"
    ChooseTemplate = "The template for " & CB_Flow.CaseText(Book(), caseId) & " is " & TM_Util.PathName(path) & "." & vbLf & _
                     IIf(fields.Count = 0, "It has no fields to fill in.", "Its fields: " & TM_Util.JoinList(fields, ", ") & ".") & NewNext()
End Function

Private Function NewNext() As String
    NewNext = vbLf & vbLf & "Press New to make an email sheet with this."
End Function

Private Function AddAttachment() As String
    Dim caseId As Long, path As String, files As Collection, i As Long
    AddAttachment = CANCELLED
    caseId = ThisCase()
    path = CB_Ask.PickOpen(Hidden(), "Choose a file to attach to every email", "All files (*.*),*.*")
    If Len(path) = 0 Then Exit Function
    Set files = FilesOf(Book().Find("Cases", caseId))
    For i = 1 To files.Count
        If LCase$(files.Item(i)) = LCase$(path) Then Fail TM_Util.PathName(path) & " is attached already."
    Next i
    files.Add path
    KeepChoice caseId, "AttachmentPaths", TM_Util.JoinList(files, vbLf), "files"
    AddAttachment = TM_Util.PathName(path) & " goes with every email." & NewNext()
End Function

Private Function RemoveAttachment() As String
    Dim caseId As Long, files As Collection, kept As Collection, i As Long
    caseId = ThisCase()
    Set files = FilesOf(Book().Find("Cases", caseId))
    Set kept = New Collection
    For i = 1 To files.Count
        If files.Item(i) <> Choice Then kept.Add files.Item(i)
    Next i
    If kept.Count = files.Count Then Fail "Click the attachment to remove first."
    KeepChoice caseId, "AttachmentPaths", TM_Util.JoinList(kept, vbLf), "files"
    RemoveAttachment = TM_Util.PathName(Choice) & " isn't attached any more." & NewNext()
End Function

' Where a new sheet of the case goes. A new email sheet goes beside the last one, so that is only
' asked the first time.
Private Function FolderFor(ByVal caseId As Long, ByVal kind As String) As String
    Dim last As TMMap, before As String
    If kind = "email" Then
        Set last = CB_Flow.LastEmailSheet(Book(), caseId)
        If Not last Is Nothing Then FolderFor = TM_Util.PathParent(last.GetText("FilePath"))
        If Len(FolderFor) > 0 Then Exit Function
    End If
    before = Book().Find("Cases", caseId).GetText("SheetFolder")
    If Not TM_Util.FolderExists(before) Then before = ""
    FolderFor = CB_Ask.PickFolder(Hidden(), "Where to save the new file", before)
    If Len(FolderFor) > 0 And FolderFor <> before Then Book().Update "Cases", caseId, CB_Schema.RowOf("SheetFolder", FolderFor)
End Function

Private Function NewEmailSheet() As String
    Dim folder As String, caseId As Long, saved As String, chosen As String, last As TMMap
    NewEmailSheet = CANCELLED
    caseId = ThisCase()
    If UnsavedList(caseId) Is Nothing Then CB_Flow.NeedList Book(), caseId
    chosen = CaseNote(caseId, "Sheet")
    Set last = CB_Flow.LastEmailSheet(Book(), caseId)
    If Len(chosen) > 0 And Not last Is Nothing Then
        If Not CB_Ask.Confirm("New makes a copy of the last sheet the book wrote, " & TM_Util.PathName(last.GetText("FilePath")) & ", not of " & TM_Util.PathName(chosen) & ", which you chose. Go on?") Then Exit Function
    End If
    folder = FolderFor(caseId, "email")
    If Len(folder) = 0 Then Exit Function
    saved = SaveShownList(caseId)
    NewEmailSheet = MakeEmailSheet(caseId, folder)
    If Len(NewEmailSheet) = 0 Then NewEmailSheet = CANCELLED
    NewEmailSheet = saved & NewEmailSheet
End Function

' Writes the case's next email sheet with the template and attachments chosen for the case.
' "" when the person cancels.
Private Function MakeEmailSheet(ByVal caseId As Long, ByVal folder As String) As String
    Dim c As TMMap, template As String, settings As TMMap, files As Collection, fields As Collection, changed As String, isFirst As Boolean, done As Long, answer As String, last As TMMap, all As Collection, text As String
    Set c = Book().Find("Cases", caseId)
    template = c.GetText("TemplatePath")
    Set fields = Nothing
    If Len(template) > 0 Then Set fields = CB_Generate.FieldsOf(ReadTemplate(template))
    Set all = CB_Lists.SavedList(Book(), caseId)
    done = CB_Generate.AlreadyDone(all).Count
    If done > 0 And done < all.Count Then
        answer = CB_Ask.YesNoCancel(done & IIf(done = 1, " organization already has a draft or was contacted. Leave it out?", " organizations already have drafts or were contacted. Leave them out?"))
        If Len(answer) = 0 Then Exit Function
    ElseIf done > 0 Then
        If Not CB_Ask.Confirm("Everyone on the list already has a draft or was contacted. Make a sheet for all of them again?") Then Exit Function
    End If
    ' The last sheet's own template and attachments carry over, unless new ones were chosen since.
    Set last = CB_Flow.LastEmailSheet(Book(), caseId)
    isFirst = (last Is Nothing)
    changed = CaseNote(caseId, "Changed")
    Set settings = New TMMap
    Set files = Nothing
    If Len(template) > 0 And (isFirst Or InStr(changed, "template") > 0) Then settings.Add "Template", template
    If isFirst Or InStr(changed, "files") > 0 Then Set files = FilesOf(c)
    text = CB_Flow.WriteEmailSheetFor(Book(), Hidden(), caseId, fields, folder, answer = "yes", settings, files).GetText("Text")
    KeepNote caseId, "Changed", ""
    KeepNote caseId, "Sheet", ""
    If Len(template) = 0 Then
        text = text & vbLf & vbLf & "No template is chosen for this case yet. Choose one in the Generate emails window, then press New there, so the sheet gets a column for each of its fields."
    Else
        text = text & vbLf & vbLf & "Press Show to look it over in Excel, save it there if you change it, then press Check."
    End If
    MakeEmailSheet = text
End Function

Private Function ChooseEmailSheet() As String
    Dim caseId As Long, path As String, names As Collection, i As Long, found As Boolean
    ChooseEmailSheet = CANCELLED
    caseId = ThisCase()
    path = CB_Ask.PickOpen(Hidden(), "Choose the email sheet", "Excel workbooks (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls")
    If Len(path) = 0 Then Exit Function
    Set names = CB_Excel.SheetNames(Hidden(), path)
    For i = 1 To names.Count
        If LCase$(names.Item(i)) = "recipients" Then found = True
    Next i
    If Not found Then Fail TM_Util.PathName(path) & " has no Recipients sheet, so it isn't an email sheet."
    KeepNote caseId, "Sheet", path
    ChooseEmailSheet = "Check and Generate now use " & TM_Util.PathName(path) & ", with the template and attachments named in it."
End Function

' The email sheet in use, which must be there.
Private Function NeedSheet(ByVal caseId As Long) As String
    NeedSheet = SheetInUse(caseId)
    If Len(NeedSheet) = 0 Then Fail "There is no email sheet yet. Press New to make one from the case's list."
    If Not TM_Util.FileExists(NeedSheet) Then Fail "The email sheet isn't there any more: " & NeedSheet & ". Press Choose to find it, or New to make another."
End Function

Private Function ShowEmailSheet() As String
    Dim path As String
    path = NeedSheet(ThisCase())
    OpenOnScreen path
    ShowEmailSheet = TM_Util.PathName(path) & " is opening in Excel. If you change it, save it there before you press Check or Generate."
End Function

Private Function DoubtsAbout(ByVal caseId As Long, ByVal batch As TMBatch) As String
    Dim changed As String, template As String, files As Collection, c As TMMap
    Set files = Nothing
    changed = CaseNote(caseId, "Changed")
    Set c = Book().Find("Cases", caseId)
    If InStr(changed, "template") > 0 Then template = c.GetText("TemplatePath")
    If InStr(changed, "files") > 0 Then Set files = FilesOf(c)
    DoubtsAbout = CB_Generate.Doubts(Book(), caseId, batch, template, files)
End Function

Private Function CheckEmails() As String
    Dim caseId As Long, path As String, report As TMReport, notes As String
    caseId = ThisCase()
    path = NeedSheet(caseId)
    CB_Excel.NeedSaved path
    Set report = CB_Generate.CheckSheet(path, Outlook0(), Hidden())
    If Not report.Batch Is Nothing Then notes = DoubtsAbout(caseId, report.Batch)
    If Len(notes) > 0 Then notes = notes & vbLf
    CheckEmails = notes & report.ToText()
End Function

Private Function GenerateDrafts() As String
    Dim caseId As Long, path As String, saved As String, batch As TMBatch, notes As String, failure As String, out As TMMap, report As TMReport, text As String
    caseId = ThisCase()
    path = NeedSheet(caseId)
    CB_Excel.NeedSaved path
    saved = SaveShownList(caseId)
    Set batch = TM_Excel.ReadWorkbook(Hidden(), path, failure)
    If Not batch Is Nothing Then notes = DoubtsAbout(caseId, batch)      ' the build itself reports a bad sheet
    If Len(notes) > 0 Then
        If Not CB_Ask.Confirm(notes & vbLf & "Generate the drafts from this sheet as it is?") Then
            GenerateDrafts = saved & CANCELLED
            Exit Function
        End If
    End If
    Set out = CB_Generate.Build(Book(), caseId, path, Outlook0(), Hidden(), Now, Progress)
    Set report = out.Item("Report")
    If Len(report.Folder) > 0 Then
        KeepNote caseId, "Folder", report.Folder
        If FakeState Is Nothing Then TM_Main.Remember "LastFolder", report.Folder
    End If
    If report.Built.Count = 0 Then
        text = "No drafts were made."
    Else
        text = report.Built.Count & IIf(report.Built.Count = 1, " draft", " drafts") & " saved in " & report.Folder & ". Nothing was sent."
        If Len(out.GetText("Failure")) > 0 Then
            text = text & vbLf & "The book couldn't be updated, so nobody was marked: " & out.GetText("Failure")
        Else
            text = text & vbLf & out.Item("Marked") & " marked " & out.GetText("Outcome") & " on the list." & Refreshed(caseId)
            If out.Item("Unknown") > 0 Then text = text & vbLf & out.Item("Unknown") & IIf(out.Item("Unknown") = 1, " draft is", " drafts are") & " for somebody who isn't on the list, so nothing was marked for them."
        End If
        text = text & vbLf & "Once you have sent them, press Mark as sent."
    End If
    GenerateDrafts = saved & text & vbLf & vbLf & report.ToText()
End Function

' The folder of the case's last drafts; "" when there is none.
Public Function DraftsFolder() As String
    DraftsFolder = Drafts().GetText("Folder")
    If Not TM_Util.FolderExists(DraftsFolder) Then DraftsFolder = ""
End Function

Private Function OpenDrafts() As String
    Dim folder As String, caseId As Long
    caseId = ThisCase()
    folder = DraftsFolder()
    If Len(folder) = 0 Then Fail "No drafts have been generated for " & CB_Flow.CaseText(Book(), caseId) & " yet, or their folder was moved."
    OpenOnScreen folder
    OpenDrafts = "Opening " & folder & "."
End Function

' ---------------------------------------------------------------- small tables and check

Private Sub PutTables()
    Dim names As Variant, i As Long
    names = Split(CB_Edit.EDIT_TABLES, " ")
    For i = 1 To UBound(names)
        CB_Screens.Fill names(i), CB_Edit.TableGrid(Book(), names(i)), MarkFor(0)
    Next i
    CB_Screens.Fill CB_Dates.SHEET_NAME, CB_Dates.ImportsGrid(Book()), MarkFor(0)
    CB_Screens.Show names(0), CB_Edit.TableGrid(Book(), names(0)), MarkFor(0), "edit these sheets, then press Save those sheets in Outlook."
    Remember "TablesSaved", ""
End Sub

Private Function ShowTables() As String
    PutTables
    ShowTables = "There is a sheet each for " & Replace(CB_Edit.EDIT_TABLES, " ", ", ") & " and " & CB_Dates.SHEET_NAME & " (when the entries of each imported sheet were added; type another date under New date). " & EDITED
End Function

Private Function SaveTables() As String
    Dim names As Variant, i As Long, grids As TMMap, dates As CBGrid, wasOpen As Boolean
    CB_Main.Book
    If State("TablesSaved") = "yes" Then Fail "These sheets were saved already. Press Cases, tags, settings to get them as they are now, then edit."
    names = Split(CB_Edit.EDIT_TABLES, " ")
    Set grids = New TMMap
    For i = 0 To UBound(names)
        grids.Add names(i), SheetFor(names(i), 0)
    Next i
    ' Sheets that an earlier version put out don't have this one.
    Set dates = CB_Screens.ReadFor(CB_Dates.SHEET_NAME, MarkFor(0), wasOpen)
    If Not dates Is Nothing Then grids.Add CB_Dates.SHEET_NAME, dates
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
