Attribute VB_Name = "CB_Schema"
' The contact book's tables: names, columns, first IDs and the rows a new book starts with.
' A store (CBAdoStore, or CBFakeStore in tests) has these members:
'   Rows(table), RowsWith(table, column, value), Find(table, id), Insert(table, row),
'   Update(table, id, changes), Remove(table, id), BeginChange, CommitChange, UndoChange,
'   BackUp
' A row is a TMMap of column name to value. Dates are text, yyyy-mm-dd, so they sort and move
' to another database unchanged.
Option Explicit

Public Const TABLE_NAMES As String = "Amici People Cases Listings Tags AmicusTags Aliases NotSame CategoryMap HeadingMap StatusMap ListRules ChangeLog Settings Sheets SheetRows"
Public Const BOOK_VERSION As Long = 2           ' goes up when a table or column is added; see UpgradeSteps
Public Const VERSION_ROW As String = "(version)"
Public Const CB_ERROR As Long = -2147220991      ' vbObjectError + 513

Private Const OLD_EXPORT_SETTING As String = "export_records_contacted"       ' version 1 only

Public FixedToday As String

' Each column is name:type. n = whole number, t = text up to 255, m = long text. n>X must be an
' ID in table X. The first column is the table's ID. +2 = added in version 2 of the book.
Private Function Spec(ByVal table As String) As String
    Select Case table
    Case "Amici"
        Spec = "AmicusID:n AmicusName:t Kind:t Website:t Domains:m Status:t MergedInto:n DncReason:m Notes:m Added:t Updated:t"
    Case "People"
        Spec = "PersonID:n AmicusID:n>Amici Prefix:t FirstName:t LastName:t Title:t Affiliation:t Email:t Phone:t IsPrimary:t " & _
               "Status:t PreviousEmails:m LastConfirmed:t EmailStatus:t EmailReason:t EmailScore:t EmailChecked:t EmailCheckedBy:t " & _
               "MergedInto:n Notes:m Added:t Updated:t"
    Case "Cases"
        Spec = "CaseID:n Kind:t ShortName:t Caption:m Court:t Docket:t Term:t Stage:t OurSide:t BriefDue:t Decided:t " & _
               "TopicTags:m OyezLink:m ScotusblogLink:m Notes:m TemplatePath:m+2 AttachmentPaths:m+2 SheetFolder:m+2"
    Case "Listings"
        Spec = "ListingID:n CaseID:n>Cases AmicusID:n>Amici Role:t PersonIDs:m CounselPersonID:n SideSupported:t Stage:t FiledOn:t " & _
               "BriefLink:m Category:t Outcome:t FilingText:m SourceFile:t SourceRow:n Notes:m Updated:t OnList:t+2 Picked:m+2 ExtraContacts:t+2"
    Case "Tags"
        Spec = "TagID:n TagName:t TagGroup:t Description:m"
    Case "AmicusTags"
        Spec = "LinkID:n AmicusID:n>Amici TagID:n>Tags"
    Case "Aliases"
        Spec = "LinkID:n AmicusID:n>Amici AliasName:t"
    Case "NotSame"
        Spec = "LinkID:n AmicusID1:n>Amici AmicusID2:n>Amici"
    Case "CategoryMap"
        Spec = "MapID:n Label:t TagIDs:t IgnoreLabel:t"
    Case "HeadingMap"
        Spec = "MapID:n Heading:t FieldName:t"
    Case "StatusMap"
        Spec = "MapID:n StatusText:t Outcome:t"
    Case "ListRules"
        Spec = "RuleID:n CaseID:n>Cases RuleOrder:n RuleKind:t RuleValue:t"
    Case "ChangeLog"
        Spec = "ChangeID:n ChangedAt:t ActionName:t RecordIDs:m BeforeText:m AfterText:m"
    Case "Settings"
        Spec = "SettingID:n SettingName:t SettingValue:m Meaning:m"
    Case "Sheets"
        Spec = "SheetID:n CaseID:n>Cases Kind:t FilePath:m WrittenOn:t"
    Case "SheetRows"
        Spec = "RowID:n SheetID:n>Sheets RowOrder:n AmicusID:n>Amici PersonIDs:m Category:t Cells:m"
    Case Else
        Err.Raise CB_ERROR, "CB_Schema", "There is no table named " & table & "."
    End Select
End Function

Public Function Tables() As Variant
    Tables = Split(TABLE_NAMES, " ")
End Function

' The columns as "name:type" texts, ID first.
Public Function Columns(ByVal table As String) As Variant
    Columns = Split(Spec(table), " ")
End Function

Public Function ColumnName(ByVal col As String) As String
    ColumnName = Left$(col, InStr(col, ":") - 1)
End Function

Public Function ColumnType(ByVal col As String) As String
    ColumnType = Mid$(col, InStr(col, ":") + 1, 1)
End Function

' The table a number column points to, or "".
Public Function ColumnRef(ByVal col As String) As String
    If InStr(col, ">") > 0 Then ColumnRef = Mid$(col, InStr(col, ">") + 1)
End Function

' The version of the book that brought a column, or a table.
Private Function ColumnVersion(ByVal col As String) As Long
    ColumnVersion = 1
    If InStr(col, "+") > 0 Then ColumnVersion = CLng(Mid$(col, InStr(col, "+") + 1))
End Function

Public Function TableVersion(ByVal table As String) As Long
    TableVersion = 1
    If table = "Sheets" Or table = "SheetRows" Then TableVersion = 2
End Function

Public Function IdColumn(ByVal table As String) As String
    Dim cols As Variant
    cols = Columns(table)
    IdColumn = ColumnName(cols(0))
End Function

Public Function FirstId(ByVal table As String) As Long
    Select Case table
    Case "Amici", "People"
        FirstId = 10001
    Case "Cases"
        FirstId = 1001
    Case Else
        FirstId = 1
    End Select
End Function

' A full row for table from the given values: every column present, numbers as Long, and an
' error for an unknown column or text too long to store. Both stores call this before saving.
Public Function CleanRow(ByVal table As String, ByVal given As TMMap, ByVal wholeRow As Boolean) As TMMap
    Dim cols As Variant, i As Long, name As String, out As TMMap, known As Long, v As String
    cols = Columns(table)
    Set out = New TMMap
    For i = 0 To UBound(cols)
        name = ColumnName(cols(i))
        If given.Exists(name) Then
            known = known + 1
            If ColumnType(cols(i)) = "n" Then
                out.Add name, CLng(Val(given.GetText(name)))
            Else
                v = given.GetText(name)
                If ColumnType(cols(i)) = "t" And Len(v) > 255 Then
                    Err.Raise CB_ERROR, "CB_Schema", name & " is longer than 255 characters: " & Left$(v, 60) & "..."
                End If
                out.Add name, v
            End If
        ElseIf wholeRow Then
            If ColumnType(cols(i)) = "n" Then
                out.Add name, CLng(0)
            Else
                out.Add name, ""
            End If
        End If
    Next i
    If known < given.Count Then
        For i = 1 To given.Count
            If InStr(" " & Spec(table), " " & given.KeyAt(i) & ":") = 0 Then
                Err.Raise CB_ERROR, "CB_Schema", "The " & table & " table has no column " & given.KeyAt(i) & "."
            End If
        Next i
    End If
    Set CleanRow = out
End Function

' The statements that make every table of that version of the book (names in brackets, so none can
' clash with an SQL word), in an order that suits the links between them.
Public Function CreateStatements(ByVal version As Long) As Collection
    Dim out As Collection, names As Variant, i As Long
    Set out = New Collection
    names = Tables()
    For i = 0 To UBound(names)
        If TableVersion(names(i)) <= version Then out.Add CreateTable(names(i), version)
    Next i
    out.Add "CREATE TABLE [Counters] ([TableName] VARCHAR(255) NOT NULL CONSTRAINT PK_Counters PRIMARY KEY, [LastID] INTEGER NOT NULL)"
    Set CreateStatements = out
End Function

Private Function CreateTable(ByVal table As String, ByVal version As Long) As String
    Dim cols As Variant, j As Long, s As String
    cols = Columns(table)
    s = "CREATE TABLE [" & table & "] ("
    For j = 0 To UBound(cols)
        If ColumnVersion(cols(j)) <= version Then
            If j > 0 Then s = s & ", "
            s = s & "[" & ColumnName(cols(j)) & "]" & SqlType(cols(j))
            If j = 0 Then s = s & " NOT NULL CONSTRAINT PK_" & table & " PRIMARY KEY"
            If Len(ColumnRef(cols(j))) > 0 Then
                s = s & " NOT NULL CONSTRAINT FK_" & table & "_" & ColumnName(cols(j)) & _
                    " REFERENCES [" & ColumnRef(cols(j)) & "] ([" & IdColumn(ColumnRef(cols(j))) & "])"
            End If
        End If
    Next j
    CreateTable = s & ")"
End Function

Private Function SqlType(ByVal col As String) As String
    Select Case ColumnType(col)
    Case "n"
        SqlType = " INTEGER"
    Case "t"
        SqlType = " VARCHAR(255)"
    Case Else
        SqlType = " LONGTEXT"
    End Select
End Function

' What brings a book of an older version up to this one, in order. Each step has a Probe, which
' fails while the step is still needed, so an upgrade that was cut off can be finished.
Public Function UpgradeSteps(ByVal fromVersion As Long) As Collection
    Dim out As Collection, names As Variant, cols As Variant, i As Long, j As Long
    Set out = New Collection
    names = Tables()
    For i = 0 To UBound(names)
        cols = Columns(names(i))
        If TableVersion(names(i)) > fromVersion Then
            out.Add RowOf("Probe", ProbeFor(names(i), cols(0)), "Statement", CreateTable(names(i), BOOK_VERSION))
        Else
            For j = 0 To UBound(cols)
                If ColumnVersion(cols(j)) > fromVersion Then
                    out.Add RowOf("Probe", ProbeFor(names(i), cols(j)), "Statement", _
                                  "ALTER TABLE [" & names(i) & "] ADD COLUMN [" & ColumnName(cols(j)) & "]" & SqlType(cols(j)))
                End If
            Next j
        End If
    Next i
    Set UpgradeSteps = out
End Function

Private Function ProbeFor(ByVal table As String, ByVal col As String) As String
    ProbeFor = "SELECT [" & ColumnName(col) & "] FROM [" & table & "] WHERE 1 = 0"
End Function

' A row without the columns that a book of that version doesn't have yet.
Public Function OnlyColumnsOf(ByVal table As String, ByVal row As TMMap, ByVal version As Long) As TMMap
    Dim cols As Variant, i As Long
    cols = Columns(table)
    For i = 0 To UBound(cols)
        If ColumnVersion(cols(i)) > version And row.Exists(ColumnName(cols(i))) Then row.Remove ColumnName(cols(i))
    Next i
    Set OnlyColumnsOf = row
End Function

' ---------------------------------------------------------------- shown IDs

Private Function IdLetter(ByVal table As String) As String
    Select Case table
    Case "Amici"
        IdLetter = "A"
    Case "People"
        IdLetter = "P"
    Case "Cases"
        IdLetter = "C"
    End Select
End Function

Public Function ShowId(ByVal table As String, ByVal id As Long) As String
    If id > 0 Then ShowId = IdLetter(table) & CStr(id)
End Function

' The number in a shown ID such as "A10023" (or 10023 on its own); 0 when it isn't one of
' that table's IDs.
Public Function ReadId(ByVal table As String, ByVal text As String) As Long
    Dim s As String, i As Long
    s = UCase$(Trim$(text))
    If Len(IdLetter(table)) > 0 And Left$(s, 1) = IdLetter(table) Then s = Mid$(s, 2)
    If Len(s) = 0 Or Len(s) > 9 Then Exit Function
    For i = 1 To Len(s)
        If InStr("0123456789", Mid$(s, i, 1)) = 0 Then Exit Function
    Next i
    If CLng(s) >= FirstId(table) Then ReadId = CLng(s)
End Function

' ---------------------------------------------------------------- settings and starting rows

Public Function Setting(ByVal store As Object, ByVal name As String) As String
    Dim found As Collection
    Set found = store.RowsWith("Settings", "SettingName", name)
    If found.Count = 0 Then Err.Raise CB_ERROR, "CB_Schema", "There is no setting named " & name & "."
    Setting = found.Item(1).GetText("SettingValue")
End Function

' A whole-number setting; an entry that isn't a number is reported, not read as 0.
Public Function NumberSetting(ByVal store As Object, ByVal name As String) As Long
    Dim s As String
    s = Trim$(Setting(store, name))
    If Not IsNumeric(s) Then
        Err.Raise CB_ERROR, "CB_Schema", "The setting " & name & " must be a number, not """ & s & """."
    End If
    NumberSetting = CLng(s)
End Function

Public Function IsYes(ByVal text As String) As Boolean
    IsYes = InStr("|yes|y|true|1|x|", "|" & LCase$(Trim$(text)) & "|") > 0
End Function

' Adds whatever a new book needs and leaves anything already there alone. A version below the
' current one is only for the self-test, which upgrades such a book.
Public Sub SeedDefaults(ByVal store As Object, Optional ByVal version As Long = BOOK_VERSION)
    SeedSetting store, "match_threshold", "80", "How alike two names must be (0-100) to be offered as a possible match"
    SeedSetting store, "stale_contact_days", "730", "A contact not confirmed for this many days, or never confirmed and added that long ago, is marked as maybe outdated"
    SeedSetting store, "historical_years", "5", "Counsel found only in cases older than this are kept as history, never as recipients"
    SeedSetting store, "email_check_days", "180", "An email check older than this many days counts as old"
    SeedSetting store, "email_check_level", "warn", "warn = lists mark invalid or unchecked emails; block = leaves invalid ones out; off = says nothing"
    SeedSetting store, "extra_contacts", "cc", "Several contacts for one amicus: cc = one email, the others in CC; separate = one email each"
    If version = 1 Then SeedSetting store, OLD_EXPORT_SETTING, "yes", "yes = exporting a list records each amicus as Contacted on the case"
    SeedSetting store, "generic_domains", "gmail.com;yahoo.com;outlook.com;hotmail.com;aol.com;icloud.com;msn.com;comcast.net;me.com;live.com;protonmail.com;verizon.net", "Email domains that say nothing about which organization a person is with"
    SeedSetting store, "category_by_format", "yes", "yes = a name alone on a row that is bold, filled or merged unlike its neighbours is a category"

    SeedList store, "HeadingMap", "Heading", "FieldName", _
        "Organization=Name|Organisation=Name|Org Name=Name|Organization Name=Name|Amicus=Name|Name=Name|" & _
        "Contact=Contact|Contact Name=Contact|Contact Person=Contact|Role=Role|Title=Role|Position=Role|" & _
        "Email=Email|E-mail=Email|Email Address=Email|Phone=Phone|Phone Number=Phone|Status=Status|" & _
        "Filing=Filing|Filings=Filing|Notes=Notes|Note=Notes|Comments=Notes|Website=Website|" & _
        "Amicus ID=AmicusID|Person ID=PersonID"
    SeedList store, "StatusMap", "StatusText", "Outcome", _
        "Listed=Listed|To contact=Listed|Contacted=Contacted|Emailed=Contacted|Sent=Contacted|Reached out=Contacted|" & _
        "No response=No response|No answer=No response|No reply=No response|Interested=Interested|Maybe=Interested|Considering=Interested|" & _
        "Declined=Declined|No=Declined|Passed=Declined|Signed=Signed|Signed on=Signed|Joined=Signed|Yes=Signed|Confirmed=Signed|Filed=Signed"

    SeedTag store, "Type", "Academic|Advocacy organization|Corporation|Government|Law firm|Non-profit|Religious organization|Trade association|Think tank"
    SeedTag store, "Interest area", "Civil rights|Criminal justice|Education|Environment|First Amendment|Press|Privacy|Technology"
    SeedCategory store, "Academics|Professors|Law professors|Scholars", "Academic"
    SeedCategory store, "Advocacy organizations|Advocacy groups", "Advocacy organization"
    SeedCategory store, "Non-profits|Nonprofit organizations", "Non-profit"
    SeedCategory store, "First-amendment organizations|First Amendment groups|First-amendment orgs", "Non-profit;First Amendment"
    SeedCategory store, "Corporations|Companies|Businesses", "Corporation"
    SeedCategory store, "Trade associations|Industry groups", "Trade association"
    SeedCategory store, "Press organizations|Media organizations", "Press"
    If Not HasRow(store, "CategoryMap", "Label", "Uncategorized") Then store.Insert "CategoryMap", RowOf("Label", "Uncategorized", "IgnoreLabel", "yes")
    If version > 1 Then SeedNew store, 1
End Sub

' Only what the versions after fromVersion brought, so a heading, status or tag the person
' deleted from an older book stays deleted.
Public Sub SeedNew(ByVal store As Object, ByVal fromVersion As Long)
    Dim found As Collection
    If fromVersion >= 2 Then Exit Sub
    SeedSetting store, "attorney_columns", "Organization;Contact;Role;Email;Status;Filing;Notes", "The columns of the attorney sheet, in order. Phone and Website can be added; Organization and Email must stay"
    SeedSetting store, "attorney_group", "Type", "The tag group whose tags make the sub-headers of the attorney sheet"
    SeedSetting store, "attorney_notes", "blank", "blank = Notes on the attorney sheet is empty for the attorneys to use; book = it shows the book's notes about each amicus"
    SeedSetting store, "attorney_contacts", "picked", "picked = the attorney sheet shows the contacts picked for the case; all = every current contact, with the picks marked"
    SeedSetting store, "review_off_words", "no;remove;delete;drop;cut;take off;exclude", "Words in Status on a returned attorney sheet that mean: take this one off the list"
    SeedSetting store, "counts_as_contacted", "sent", "sent = an amicus counts as Contacted when you press Mark as sent; generated = as soon as its email is generated"
    SeedList store, "StatusMap", "StatusText", "Outcome", "Drafted=Drafted"
    SeedList store, "HeadingMap", "Heading", "FieldName", "Use=Ignore"
    Set found = store.RowsWith("Settings", "SettingName", OLD_EXPORT_SETTING)
    If found.Count > 0 Then store.Remove "Settings", found.Item(1).Item("SettingID")
End Sub

Private Function HasRow(ByVal store As Object, ByVal table As String, ByVal column As String, ByVal value As String) As Boolean
    HasRow = store.RowsWith(table, column, value).Count > 0
End Function

Private Sub SeedSetting(ByVal store As Object, ByVal name As String, ByVal value As String, ByVal meaning As String)
    If HasRow(store, "Settings", "SettingName", name) Then Exit Sub
    store.Insert "Settings", RowOf("SettingName", name, "SettingValue", value, "Meaning", meaning)
End Sub

Private Sub SeedList(ByVal store As Object, ByVal table As String, ByVal fromColumn As String, ByVal toColumn As String, ByVal pairs As String)
    Dim parts As Variant, i As Long, p As Long
    parts = Split(pairs, "|")
    For i = 0 To UBound(parts)
        p = InStr(parts(i), "=")
        If Not HasRow(store, table, fromColumn, Left$(parts(i), p - 1)) Then
            store.Insert table, RowOf(fromColumn, Left$(parts(i), p - 1), toColumn, Mid$(parts(i), p + 1))
        End If
    Next i
End Sub

Private Sub SeedTag(ByVal store As Object, ByVal group As String, ByVal names As String)
    Dim parts As Variant, i As Long
    parts = Split(names, "|")
    For i = 0 To UBound(parts)
        If Not HasRow(store, "Tags", "TagName", parts(i)) Then
            store.Insert "Tags", RowOf("TagName", parts(i), "TagGroup", group)
        End If
    Next i
End Sub

Private Sub SeedCategory(ByVal store As Object, ByVal labels As String, ByVal tagNames As String)
    Dim parts As Variant, i As Long, tags As Variant, ids As String, found As Collection
    tags = Split(tagNames, ";")
    For i = 0 To UBound(tags)
        Set found = store.RowsWith("Tags", "TagName", tags(i))
        If found.Count = 0 Then Exit Sub                ' the person removed or renamed that tag
        If Len(ids) > 0 Then ids = ids & ";"
        ids = ids & found.Item(1).GetText("TagID")
    Next i
    parts = Split(labels, "|")
    For i = 0 To UBound(parts)
        If Not HasRow(store, "CategoryMap", "Label", parts(i)) Then
            store.Insert "CategoryMap", RowOf("Label", parts(i), "TagIDs", ids, "IgnoreLabel", "no")
        End If
    Next i
End Sub

' A row from up to four column/value pairs.
Public Function RowOf(ByVal k1 As String, ByVal v1 As Variant, Optional ByVal k2 As String = "", Optional ByVal v2 As Variant = "", _
                      Optional ByVal k3 As String = "", Optional ByVal v3 As Variant = "", _
                      Optional ByVal k4 As String = "", Optional ByVal v4 As Variant = "") As TMMap
    Dim m As TMMap
    Set m = New TMMap
    m.Add k1, v1
    If Len(k2) > 0 Then m.Add k2, v2
    If Len(k3) > 0 Then m.Add k3, v3
    If Len(k4) > 0 Then m.Add k4, v4
    Set RowOf = m
End Function

' Today's date as the book stores it. Tests set FixedToday.
Public Function Today() As String
    If Len(FixedToday) > 0 Then Today = FixedToday Else Today = IsoDate(Now)
End Function

Public Function IsoDate(ByVal d As Date) As String
    IsoDate = Year(d) & "-" & Right$("0" & Month(d), 2) & "-" & Right$("0" & Day(d), 2)
End Function

' Days from an ISO date to today; -1 when the text isn't a date.
Public Function DaysSince(ByVal iso As String) As Long
    DaysSince = -1
    If Not IsIsoDate(iso) Then Exit Function
    DaysSince = CLng(ToDate(Today()) - ToDate(iso))
End Function

Private Function ToDate(ByVal iso As String) As Date
    ToDate = DateSerial(CInt(Left$(iso, 4)), CInt(Mid$(iso, 6, 2)), CInt(Mid$(iso, 9, 2)))
End Function

Public Function IsIsoDate(ByVal s As String) As Boolean
    If Len(s) <> 10 Then Exit Function
    If Mid$(s, 5, 1) <> "-" Or Mid$(s, 8, 1) <> "-" Then Exit Function
    If Not (IsNumeric(Left$(s, 4)) And IsNumeric(Mid$(s, 6, 2)) And IsNumeric(Mid$(s, 9, 2))) Then Exit Function
    If CInt(Mid$(s, 6, 2)) < 1 Or CInt(Mid$(s, 6, 2)) > 12 Then Exit Function
    IsIsoDate = (CInt(Mid$(s, 9, 2)) >= 1 And CInt(Mid$(s, 9, 2)) <= 31)
End Function

Public Sub LogChange(ByVal store As Object, ByVal action As String, ByVal ids As String, ByVal before As String, ByVal after As String)
    Dim r As TMMap
    Set r = RowOf("ChangedAt", Today(), "ActionName", action, "RecordIDs", ids, "BeforeText", before)
    r.Add "AfterText", after
    store.Insert "ChangeLog", r
End Sub
