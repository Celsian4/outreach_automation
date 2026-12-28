Attribute VB_Name = "TM_Workbook"
' The control workbook's rules (templatemerge/workbook.py), applied to sheets already read as
' display text (TMSheet). TM_Excel does the reading; this module is plain VBA.
' Errors come back in err with Python's WorkbookError messages; the function then returns Nothing.
Option Explicit

Private Function SettingDisplay(ByVal key As String) As String
    Select Case key
    Case "template": SettingDisplay = "Template"
    Case "outputfolder": SettingDisplay = "Output folder"
    Case "outputformat": SettingDisplay = "Output format"
    Case "filename": SettingDisplay = "File name"
    Case "templateattachments": SettingDisplay = "Template attachments"
    Case "blankfields": SettingDisplay = "Blank fields"
    Case "font": SettingDisplay = "Font"
    End Select
End Function

' "A".."Z", "AA".. for a 1-based column number.
Public Function ColumnLetter(ByVal n As Long) As String
    Dim s As String
    Do While n > 0
        s = Chr$(65 + ((n - 1) Mod 26)) & s
        n = (n - 1) \ 26
    Loop
    ColumnLetter = s
End Function

Private Function FindSheet(ByVal sheets As Collection, ByVal name As String, ByRef err As String) As TMSheet
    Dim s As TMSheet
    For Each s In sheets
        If TM_Util.Casefold(TM_Util.StripPy(s.Name)) = TM_Util.Casefold(name) Then
            Set FindSheet = s
            Exit Function
        End If
    Next s
    err = "The workbook has no """ & name & """ tab."
End Function

' A choice setting: "" -> default; else one of allowed (lower case) or an error.
Private Function Choice(ByVal raw As TMMap, ByVal key As String, ByVal allowed As Variant, _
                        ByVal default As String, ByRef err As String) As String
    Dim text As String, i As Long, options As String, n As Long
    text = TM_Util.Casefold(TM_Util.CollapseSpace(raw.GetText(key)))
    If Len(text) = 0 Then
        Choice = default
        Exit Function
    End If
    n = UBound(allowed) - LBound(allowed) + 1
    For i = LBound(allowed) To UBound(allowed)
        If text = allowed(i) Then
            Choice = text
            Exit Function
        End If
    Next i
    If n > 2 Then
        For i = LBound(allowed) To UBound(allowed) - 1
            If i > LBound(allowed) Then options = options & ", "
            options = options & allowed(i)
        Next i
        options = options & " or " & allowed(UBound(allowed))
    Else
        options = allowed(LBound(allowed)) & " or " & allowed(UBound(allowed))
    End If
    err = "Setting """ & SettingDisplay(key) & """ must be " & options & ", not """ & raw.GetText(key) & """."
End Function

Private Function ReadSettings(ByVal ws As TMSheet, ByVal folder As String, ByRef err As String) As TMSettings
    Dim raw As New TMMap, r As Long, name As String, value As String, key As String, st As New TMSettings
    Dim fontErr As String, isNone As Boolean, font As String, keys As Variant, i As Long
    For r = 2 To ws.RowCount()
        name = ws.Text(r, 1)
        value = ws.Text(r, 2)
        If Len(name) > 0 Then
            If ws.ColCount() > 1 And ws.IsErr(r, 2) Then
                err = "Setting """ & name & """ shows the Excel error " & value & "."
                Exit Function
            End If
            key = TM_Util.NormaliseName(name)
            If Len(SettingDisplay(key)) = 0 Then
                err = "Unknown setting """ & name & """ on the Settings tab."
                Exit Function
            End If
            raw.Add key, value
        End If
    Next r
    keys = Array("template", "outputfolder")
    For i = 0 To 1
        If Len(raw.GetText(CStr(keys(i)))) = 0 Then
            err = "Setting """ & SettingDisplay(CStr(keys(i))) & """ is missing on the Settings tab."
            Exit Function
        End If
    Next i
    font = TM_Fonts.ParseFont(raw.GetText("font"), isNone, fontErr)
    If Len(fontErr) > 0 Then
        err = "Setting ""Font"": " & fontErr & "."
        Exit Function
    End If
    st.Template = TM_Util.ResolvePath(folder, raw.Item("template"))
    st.OutputFolder = TM_Util.ResolvePath(folder, raw.Item("outputfolder"))
    st.OutputFormat = Choice(raw, "outputformat", Array("same as template", "oft", "msg"), "same as template", err)
    If Len(err) > 0 Then Exit Function
    st.FileName = raw.GetText("filename")
    If Len(st.FileName) = 0 Then st.FileName = "{To}"
    st.TemplateAttachments = Choice(raw, "templateattachments", Array("keep", "drop"), "keep", err)
    If Len(err) > 0 Then Exit Function
    st.BlankFields = Choice(raw, "blankfields", Array("skip row", "allow"), "skip row", err)
    If Len(err) > 0 Then Exit Function
    st.Font = font
    Set ReadSettings = st
End Function

Private Function ReadAttachments(ByVal ws As TMSheet, ByVal folder As String, ByRef err As String) As Collection
    Dim col As Long, c As Long, r As Long, text As String, files As New Collection
    For c = 1 To ws.ColCount()
        If TM_Util.NormaliseName(ws.Text(1, c)) = "file" Then
            col = c
            Exit For
        End If
    Next c
    If col = 0 Or ws.RowCount() = 0 Then
        err = "The Attachments tab needs a ""File"" header in row 1."
        Exit Function
    End If
    For r = 2 To ws.RowCount()
        If ws.IsErr(r, col) Then
            err = "The Attachments tab shows the Excel error " & ws.Text(r, col) & "."
            Exit Function
        End If
        text = ws.Text(r, col)
        If Len(text) > 0 Then files.Add TM_Util.ResolvePath(folder, text)
    Next r
    Set ReadAttachments = files
End Function

' Fills batch.Headers and batch.Rows. Returns False with err set on a problem.
Private Function ReadRecipients(ByVal ws As TMSheet, ByVal batch As TMBatch, ByRef err As String) As Boolean
    Dim c As Long, r As Long, header As String, key As String, seen As New TMMap, columns As New Collection
    Dim row As TMRow, anyValue As Boolean, i As Long, text As String, hasValues As Boolean
    For c = 1 To ws.ColCount()
        header = ws.Text(1, c)
        If Len(header) = 0 Then
            hasValues = False
            For r = 2 To ws.RowCount()
                If Len(ws.Text(r, c)) > 0 Then
                    hasValues = True
                    Exit For
                End If
            Next r
            If hasValues Then
                err = "Recipients column " & ColumnLetter(c) & " has values but no header."
                Exit Function
            End If
        Else
            key = TM_Util.NormaliseName(header)
            If seen.Exists(key) Then
                err = "Recipients has two columns named """ & seen.Item(key) & """ and """ & header & """; " & _
                      "headers must be different (case and spaces are ignored)."
                Exit Function
            End If
            seen.Add key, header
            batch.Headers.Add key
            batch.HeaderLabels.Add key, header
            columns.Add c
        End If
    Next c
    For r = 2 To ws.RowCount()
        Set row = New TMRow
        row.Number = r
        anyValue = False
        For i = 1 To columns.Count
            key = batch.Headers.Item(i)
            text = ws.Text(r, columns.Item(i))
            row.Values.Add key, text
            If ws.IsErr(r, columns.Item(i)) Then row.CellErrors.Add key, text
            If Len(text) > 0 Then anyValue = True
        Next i
        If anyValue Then batch.Rows.Add row
    Next r
    ReadRecipients = True
End Function

' The whole workbook as a TMBatch, or Nothing with err set.
Public Function BatchFromSheets(ByVal path As String, ByVal sheets As Collection, ByRef err As String) As TMBatch
    Dim batch As New TMBatch, folder As String, ws As TMSheet, st As TMSettings, files As Collection
    err = ""
    folder = TM_Util.PathParent(path)
    batch.Workbook = path
    Set ws = FindSheet(sheets, "Settings", err)
    If ws Is Nothing Then Exit Function
    Set st = ReadSettings(ws, folder, err)
    If st Is Nothing Then Exit Function
    Set batch.Settings = st
    Set ws = FindSheet(sheets, "Attachments", err)
    If ws Is Nothing Then Exit Function
    Set files = ReadAttachments(ws, folder, err)
    If files Is Nothing Then Exit Function
    Set batch.Attachments = files
    Set ws = FindSheet(sheets, "Recipients", err)
    If ws Is Nothing Then Exit Function
    If Not ReadRecipients(ws, batch, err) Then Exit Function
    Set BatchFromSheets = batch
End Function
