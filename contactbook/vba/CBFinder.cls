VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBFinder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Searches the book at every letter typed. Load reads the names, other names, people and tags once;
' Find then only looks through memory. Reload
' reads one amicus again after a save.
Option Explicit

Private Const MOST_RESULTS As Long = 200
Private Const KIND_NONE As Long = 0      ' not searched: a merged person, or read again since
Private Const KIND_NAME As Long = 1
Private Const KIND_ALIAS As Long = 2
Private Const KIND_PERSON As Long = 3
Private Const KIND_TAG As Long = 4

Private mNames As TMMap          ' AmicusID -> name
Private mTags As TMMap           ' TagID -> name
Private mInto As TMMap           ' AmicusID of a merged one -> the ID it was merged into
Private mPeople As TMMap         ' PersonID -> its place in the arrays
Private mCount As Long
Private mKind() As Long
Private mAmicus() As Long
Private mWords() As String       ' the plain words, with a space before the first
Private mEmail() As String
Private mShown() As String

Public More As Boolean           ' the last Find had more than it returned

Private Sub Note(ByVal kind As Long, ByVal amicusId As Long, ByVal words As String, ByVal email As String, ByVal shown As String)
    mCount = mCount + 1
    If mCount > UBound(mKind) Then
        ReDim Preserve mKind(1 To 2 * mCount)
        ReDim Preserve mAmicus(1 To 2 * mCount)
        ReDim Preserve mWords(1 To 2 * mCount)
        ReDim Preserve mEmail(1 To 2 * mCount)
        ReDim Preserve mShown(1 To 2 * mCount)
    End If
    mKind(mCount) = kind
    mAmicus(mCount) = Living(amicusId)
    mWords(mCount) = " " & CB_Text.PlainWords(words)
    mEmail(mCount) = LCase$(email)
    mShown(mCount) = shown
End Sub

' The amicus an ID answers to after any merges.
Private Function Living(ByVal id As Long) As Long
    Dim hops As Long, at As Long
    at = id
    For hops = 1 To 50
        If Not mInto.Exists(CStr(at)) Then Exit For
        at = mInto.Item(CStr(at))
    Next hops
    Living = at
End Function

Public Sub Load(ByVal store As Object)
    Dim all As Collection, r As TMMap
    Set mPeople = New TMMap
    Set mNames = New TMMap
    Set mInto = New TMMap
    Set mTags = New TMMap
    mCount = 0
    ReDim mKind(1 To 500)
    ReDim mAmicus(1 To 500)
    ReDim mWords(1 To 500)
    ReDim mEmail(1 To 500)
    ReDim mShown(1 To 500)
    Set all = store.Rows("Tags")
    For Each r In all
        mTags.Add r.GetText("TagID"), r.GetText("TagName")
    Next r
    Set all = store.Rows("Amici")
    For Each r In all
        mNames.Add r.GetText("AmicusID"), r.GetText("AmicusName")
        If r.GetText("Status") = "Merged" Then mInto.Add r.GetText("AmicusID"), r.Item("MergedInto")
    Next r
    NoteRows all, store.Rows("Aliases"), store.Rows("People"), store.Rows("AmicusTags")
End Sub

Private Sub NoteRows(ByVal amici As Collection, ByVal aliases As Collection, ByVal people As Collection, ByVal tags As Collection)
    Dim r As TMMap, name As String
    For Each r In amici
        Note KIND_NAME, r.Item("AmicusID"), r.GetText("AmicusName"), "", "name"
    Next r
    For Each r In aliases
        Note KIND_ALIAS, r.Item("AmicusID"), r.GetText("AliasName"), "", "also known as " & r.GetText("AliasName")
    Next r
    For Each r In people
        name = CB_Text.FullName(r)
        If r.GetText("Status") = "Merged" Then
            Note KIND_NONE, r.Item("AmicusID"), "", "", "contact " & name
        Else
            Note KIND_PERSON, r.Item("AmicusID"), name, r.GetText("Email"), "contact " & Trim$(name & " " & r.GetText("Email"))
        End If
        mPeople.Add r.GetText("PersonID"), mCount
    Next r
    For Each r In tags
        name = mTags.GetText(r.GetText("TagID"))
        Note KIND_TAG, r.Item("AmicusID"), name, "", "tag " & name
    Next r
End Sub

' After a save: reads just this amicus again.
Public Sub Reload(ByVal store As Object, ByVal amicusId As Long)
    Dim i As Long, all As Collection, a As TMMap
    For i = 1 To mCount
        If mAmicus(i) = amicusId Then mKind(i) = KIND_NONE
    Next i
    Set a = store.Find("Amici", amicusId)
    If a Is Nothing Then Exit Sub
    mNames.Add CStr(amicusId), a.GetText("AmicusName")
    Set all = New Collection
    all.Add a
    NoteRows all, store.RowsWith("Aliases", "AmicusID", amicusId), store.RowsWith("People", "AmicusID", amicusId), store.RowsWith("AmicusTags", "AmicusID", amicusId)
End Sub

' Amici that match by ID, name, other name, the start of a tag, or a person's name or email:
' AmicusID, Name, Why. Those where a word starts with what was typed come first.
Public Function Find(ByVal text As String) As Collection
    Dim out As Collection, seen As TMMap, id As Long, words As String, plain As String, pass As Long, i As Long, hit As Boolean, at As Long
    Set out = New Collection
    Set seen = New TMMap
    More = False
    id = CB_Schema.ReadId("Amici", text)
    If id > 0 Then
        If mNames.Exists(CStr(id)) Then AddResult out, seen, id, "ID"
    End If
    id = CB_Schema.ReadId("People", text)
    If id > 0 Then
        If mPeople.Exists(CStr(id)) Then
            at = mPeople.Item(CStr(id))
            AddResult out, seen, mAmicus(at), mShown(at)
        End If
    End If
    words = CB_Text.PlainWords(text)
    plain = LCase$(Trim$(text))
    Do While Len(plain) > 0 And InStr(";,>", Right$(plain, 1)) > 0      ' a pasted address
        plain = Trim$(Left$(plain, Len(plain) - 1))
    Loop
    If Len(words) > 0 Then
        For pass = 1 To 2
            For i = 1 To mCount
                If mKind(i) > 0 Then
                    If pass = 1 Then
                        hit = InStr(mWords(i), " " & words) > 0
                        If mKind(i) = KIND_TAG Then hit = (Left$(mWords(i), Len(words) + 1) = " " & words)
                        If Not hit And mKind(i) = KIND_PERSON Then hit = (Left$(mEmail(i), Len(plain)) = plain)
                    ElseIf mKind(i) = KIND_TAG Then
                        hit = False
                    Else
                        hit = InStr(mWords(i), words) > 0
                        If Not hit And mKind(i) = KIND_PERSON Then hit = InStr(mEmail(i), plain) > 0
                    End If
                    If hit Then AddResult out, seen, mAmicus(i), mShown(i)
                    If More Then Exit For
                End If
            Next i
            If More Then Exit For
        Next pass
    End If
    Set Find = out
End Function

Private Sub AddResult(ByVal out As Collection, ByVal seen As TMMap, ByVal id As Long, ByVal why As String)
    id = Living(id)
    If seen.Exists(CStr(id)) Then Exit Sub
    If out.Count >= MOST_RESULTS Then
        More = True
        Exit Sub
    End If
    seen.Add CStr(id), True
    out.Add CB_Schema.RowOf("AmicusID", id, "Name", mNames.GetText(CStr(id)), "Why", why)
End Sub
