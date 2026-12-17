VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An insertion-ordered map from text keys to values (text, numbers or objects).
' Keys are case-sensitive. A small hash table on arrays: no Collection key lookups
' and no error trapping, so it behaves the same in every VBA host.
Option Explicit

Private mKeys() As String
Private mVals() As Variant
Private mNext() As Long       ' next slot in the same bucket chain, 0 = end
Private mLive() As Boolean
Private mBuckets() As Long    ' first slot of each chain, 0 = empty
Private mUsed As Long         ' slots used (live or removed)
Private mCount As Long        ' live entries
Private mBucketCount As Long

Private Sub Class_Initialize()
    mBucketCount = 61
    ReDim mBuckets(0 To mBucketCount - 1)
    ReDim mKeys(1 To 8)
    ReDim mVals(1 To 8)
    ReDim mNext(1 To 8)
    ReDim mLive(1 To 8)
End Sub

Private Function Hash(ByVal key As String) As Long
    Dim i As Long, h As Long
    For i = 1 To Len(key)
        h = (h * 33 + (AscW(Mid$(key, i, 1)) And &HFFFF&)) Mod 1048573
    Next i
    Hash = h Mod mBucketCount
End Function

Private Function Slot(ByVal key As String) As Long
    Dim i As Long
    i = mBuckets(Hash(key))
    Do While i <> 0
        If mLive(i) Then
            If mKeys(i) = key Then
                Slot = i
                Exit Function
            End If
        End If
        i = mNext(i)
    Loop
    Slot = 0
End Function

Private Sub Rehash()
    Dim i As Long, b As Long
    mBucketCount = mBucketCount * 4 + 1
    ReDim mBuckets(0 To mBucketCount - 1)
    For i = 1 To mUsed
        mNext(i) = 0
    Next i
    For i = mUsed To 1 Step -1
        If mLive(i) Then
            b = Hash(mKeys(i))
            mNext(i) = mBuckets(b)
            mBuckets(b) = i
        End If
    Next i
End Sub

Public Function Exists(ByVal key As String) As Boolean
    Exists = (Slot(key) <> 0)
End Function

Public Sub Add(ByVal key As String, ByVal value As Variant)
    Dim i As Long, b As Long
    i = Slot(key)
    If i = 0 Then
        If mUsed = UBound(mKeys) Then
            ReDim Preserve mKeys(1 To mUsed * 2)
            ReDim Preserve mVals(1 To mUsed * 2)
            ReDim Preserve mNext(1 To mUsed * 2)
            ReDim Preserve mLive(1 To mUsed * 2)
        End If
        mUsed = mUsed + 1
        i = mUsed
        mKeys(i) = key
        mLive(i) = True
        mCount = mCount + 1
        b = Hash(key)
        mNext(i) = mBuckets(b)
        mBuckets(b) = i
        If mCount > mBucketCount * 2 Then Rehash
    End If
    If IsObject(value) Then
        Set mVals(i) = value
    Else
        mVals(i) = value
    End If
End Sub

Public Function Item(ByVal key As String) As Variant
    Dim i As Long
    i = Slot(key)
    If i = 0 Then Err.Raise 5, "TMMap", "No entry for key """ & key & """"
    If IsObject(mVals(i)) Then
        Set Item = mVals(i)
    Else
        Item = mVals(i)
    End If
End Function

' The value for key as text, or fallback when the key is missing.
Public Function GetText(ByVal key As String, Optional ByVal fallback As String = "") As String
    Dim i As Long
    i = Slot(key)
    If i = 0 Then GetText = fallback Else GetText = CStr(mVals(i))
End Function

Public Sub Remove(ByVal key As String)
    Dim i As Long
    i = Slot(key)
    If i = 0 Then Exit Sub
    mLive(i) = False
    mVals(i) = Empty
    mCount = mCount - 1
End Sub

Public Function Count() As Long
    Count = mCount
End Function

' The key at position n (1-based, insertion order, removed keys skipped).
Public Function KeyAt(ByVal n As Long) As String
    Dim i As Long, seen As Long
    For i = 1 To mUsed
        If mLive(i) Then
            seen = seen + 1
            If seen = n Then
                KeyAt = mKeys(i)
                Exit Function
            End If
        End If
    Next i
    Err.Raise 9, "TMMap", "Position " & n & " is out of range"
End Function

' A copy of the keys, in insertion order.
Public Function Keys() As Collection
    Dim out As New Collection, i As Long
    For i = 1 To mUsed
        If mLive(i) Then out.Add mKeys(i)
    Next i
    Set Keys = out
End Function
