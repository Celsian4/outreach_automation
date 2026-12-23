VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBMatcher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Finds the amicus a name, email address or web domain belongs to. Loads the book once, so
' matching a whole sheet doesn't read the database again and again. A merged amicus answers as
' the one it was merged into.
Option Explicit

Private mSurvivor As TMMap      ' amicus ID -> the ID it answers to
Private mNames As TMMap         ' amicus ID -> its name
Private mKinds As TMMap         ' amicus ID -> its kind
Private mExact As TMMap         ' normal name -> Collection of IDs
Private mWords As TMMap         ' word -> Collection of entry numbers
Private mEmails As TMMap        ' email -> Collection of IDs
Private mDomains As TMMap       ' domain -> Collection of IDs
Private mGeneric As String
Private mEntryId() As Long
Private mEntryName() As String
Private mEntryWords() As Long
Private mEntries As Long

Public Sub Load(ByVal store As Object)
    Dim all As Collection, i As Long, id As Long, r As TMMap, domains As Collection, d As Long
    Set mSurvivor = New TMMap
    Set mNames = New TMMap
    Set mKinds = New TMMap
    Set mExact = New TMMap
    Set mWords = New TMMap
    Set mEmails = New TMMap
    Set mDomains = New TMMap
    mEntries = 0
    ReDim mEntryId(1 To 64)
    ReDim mEntryName(1 To 64)
    ReDim mEntryWords(1 To 64)
    mGeneric = ";" & LCase$(Replace(CB_Schema.Setting(store, "generic_domains"), " ", "")) & ";"

    Set all = store.Rows("Amici")
    For i = 1 To all.Count
        mSurvivor.Add all.Item(i).GetText("AmicusID"), all.Item(i).Item("MergedInto")
        mNames.Add all.Item(i).GetText("AmicusID"), all.Item(i).GetText("AmicusName")
        mKinds.Add all.Item(i).GetText("AmicusID"), all.Item(i).GetText("Kind")
    Next i
    For i = 1 To all.Count
        Set r = all.Item(i)
        id = Resolve(r.Item("AmicusID"))
        AddName r.GetText("AmicusName"), id
        AddDomain CB_Text.SiteDomain(r.GetText("Website")), id
        Set domains = CB_Import.Parts(r.GetText("Domains"))
        For d = 1 To domains.Count
            AddDomain domains.Item(d), id
        Next d
    Next i
    Set all = store.Rows("Aliases")
    For i = 1 To all.Count
        AddName all.Item(i).GetText("AliasName"), Resolve(all.Item(i).Item("AmicusID"))
    Next i
    Set all = store.Rows("People")
    For i = 1 To all.Count
        Set r = all.Item(i)
        If r.GetText("Status") <> "Merged" And Len(r.GetText("Email")) > 0 Then
            id = Resolve(r.Item("AmicusID"))
            AddTo mEmails, LCase$(r.GetText("Email")), id
            AddDomain CB_Text.EmailDomain(r.GetText("Email")), id
        End If
    Next i
End Sub

' Follows merges to the amicus that is left. A loop (which merging refuses to make) ends too.
Public Function Resolve(ByVal id As Long) As Long
    Dim hops As Long, nextId As Long
    Resolve = id
    For hops = 1 To 50
        If Not mSurvivor.Exists(CStr(Resolve)) Then Exit Function
        nextId = mSurvivor.Item(CStr(Resolve))
        If nextId = 0 Then Exit Function
        Resolve = nextId
    Next hops
End Function

Public Function Knows(ByVal id As Long) As Boolean
    Knows = mSurvivor.Exists(CStr(id))
End Function

Public Function NameOf(ByVal id As Long) As String
    NameOf = mNames.GetText(CStr(id))
End Function

Public Function KindOf(ByVal id As Long) As String
    KindOf = mKinds.GetText(CStr(id))
End Function

Private Sub AddTo(ByVal map As TMMap, ByVal key As String, ByVal id As Long)
    Dim ids As Collection, i As Long
    If Len(key) = 0 Then Exit Sub
    If Not map.Exists(key) Then
        Set ids = New Collection
        map.Add key, ids
    End If
    Set ids = map.Item(key)
    For i = 1 To ids.Count
        If ids.Item(i) = id Then Exit Sub
    Next i
    ids.Add id
End Sub

Private Sub AddDomain(ByVal domain As String, ByVal id As Long)
    If InStr(mGeneric, ";" & LCase$(domain) & ";") = 0 Then AddTo mDomains, LCase$(domain), id
End Sub

Private Sub AddName(ByVal text As String, ByVal id As Long)
    Dim s As String, words As Collection, i As Long, entries As Collection
    s = CB_Text.NormalName(text)
    If Len(s) = 0 Then Exit Sub
    AddTo mExact, s, id
    mEntries = mEntries + 1
    If mEntries > UBound(mEntryId) Then
        ReDim Preserve mEntryId(1 To mEntries * 2)
        ReDim Preserve mEntryName(1 To mEntries * 2)
        ReDim Preserve mEntryWords(1 To mEntries * 2)
    End If
    Set words = CB_Text.DifferentWords(s)
    mEntryId(mEntries) = id
    mEntryName(mEntries) = s
    mEntryWords(mEntries) = words.Count
    For i = 1 To words.Count
        If Not mWords.Exists(words.Item(i)) Then
            Set entries = New Collection
            mWords.Add words.Item(i), entries
        End If
        Set entries = mWords.Item(words.Item(i))
        entries.Add mEntries
    Next i
End Sub

Private Function IdsAt(ByVal map As TMMap, ByVal key As String) As Collection
    Dim none As Collection
    If map.Exists(key) Then
        Set IdsAt = map.Item(key)
    Else
        Set none = New Collection
        Set IdsAt = none
    End If
End Function

Public Function WithName(ByVal text As String) As Collection
    Set WithName = IdsAt(mExact, CB_Text.NormalName(text))
End Function

Public Function WithEmail(ByVal email As String) As Collection
    Set WithEmail = IdsAt(mEmails, LCase$(email))
End Function

' The one organization known by this domain; 0 when none or several are (a shared host or law
' firm), or when it's an individual (two professors at one university aren't the same).
Public Function WithDomain(ByVal domain As String) As Long
    Dim ids As Collection
    Set ids = IdsAt(mDomains, LCase$(domain))
    If ids.Count <> 1 Then Exit Function
    If KindOf(ids.Item(1)) <> "Individual" Then WithDomain = ids.Item(1)
End Function

' Every amicus whose name is at least threshold alike, as ID text -> score.
Public Function Alike(ByVal text As String, ByVal threshold As Long) As TMMap
    Dim out As TMMap, s As String, words As Collection, i As Long, j As Long, common() As Long, entries As Collection
    Dim score As Long, spelling As Long, la As Long, lb As Long, key As String
    Set out = New TMMap
    s = CB_Text.NormalName(text)
    If Len(s) > 0 And mEntries > 0 Then
        ReDim common(1 To mEntries)
        Set words = CB_Text.DifferentWords(s)
        For i = 1 To words.Count
            If mWords.Exists(words.Item(i)) Then
                Set entries = mWords.Item(words.Item(i))
                For j = 1 To entries.Count
                    common(entries.Item(j)) = common(entries.Item(j)) + 1
                Next j
            End If
        Next i
        la = Len(s)
        For i = 1 To mEntries
            score = CB_Text.WordScore(common(i), words.Count, mEntryWords(i))
            If score < threshold And (common(i) > 0 Or Left$(mEntryName(i), 1) = Left$(s, 1)) Then
                lb = Len(mEntryName(i))
                ' Names too different in length can't reach the threshold; skip the slow comparison.
                If 100 * Abs(la - lb) <= (100 - threshold) * MaxOf(la, lb) Then
                    spelling = CB_Text.SpellingScore(s, mEntryName(i))
                    If spelling > score Then score = spelling
                End If
            End If
            If score >= threshold Then
                key = CStr(mEntryId(i))
                If Not out.Exists(key) Then
                    out.Add key, score
                ElseIf out.Item(key) < score Then
                    out.Add key, score
                End If
            End If
        Next i
    End If
    Set Alike = out
End Function

Private Function MaxOf(ByVal a As Long, ByVal b As Long) As Long
    MaxOf = a
    If b > a Then MaxOf = b
End Function

' The most alike amicus, or 0; score is set to how alike.
Public Function Closest(ByVal text As String, ByVal threshold As Long, ByRef score As Long) As Long
    Dim found As TMMap, ids As Collection, i As Long
    score = 0
    Set found = Alike(text, threshold)
    Set ids = found.Keys()
    For i = 1 To ids.Count
        If found.Item(ids.Item(i)) > score Then
            score = found.Item(ids.Item(i))
            Closest = CLng(ids.Item(i))
        End If
    Next i
End Function
