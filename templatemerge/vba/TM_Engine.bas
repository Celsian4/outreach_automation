Attribute VB_Name = "TM_Engine"
' Check and build a batch (templatemerge/build.py).
' 1. Read the workbook. 2. Make sure every template and Attachments-tab file exists, open each
' template once through the Outlook adapter and check its markers. 3. Plan every row.
' A problem in steps 1-2 stops the batch before anything is written; a problem with one row skips
' that row only. Building writes each planned email into a new dated folder, plus report.txt.
' The Outlook adapter (TMClassicOutlook, or TMFakeOutlook in tests) is held As Object:
'   ReadTemplate(path) As TMTemplateInfo, BuildEmail(plan, outPath, fmt, drop) As Collection.
Option Explicit

Private Function RowTemplate(ByVal batch As TMBatch, ByVal row As TMRow) As String
    Dim text As String
    text = TM_Util.StripPy(row.Values.GetText("template"))
    If Len(text) > 0 Then
        RowTemplate = TM_Util.ResolvePath(TM_Util.PathParent(batch.Workbook), text)
    Else
        RowTemplate = batch.Settings.Template
    End If
End Function

Private Sub StopWith(ByVal report As TMReport, ByVal message As String)
    report.Problems.Add TM_RowPlan.NewProblem("error", message)
    report.Stopped = True
End Sub

' Steps 2-3 for a batch already read. plans receives the buildable rows' TMRowPlans.
Public Function PrepareBatch(ByVal batch As TMBatch, ByVal ol As Object, ByVal mode As String, _
                             ByRef plans As Collection) As TMReport
    Dim report As New TMReport, templateForRow As New TMMap, templates As New Collection, row As TMRow
    Dim path As Variant, rows As Collection, where As String, k As Variant, infos As New TMMap
    Dim info As TMTemplateInfo, problem As TMProblem, failure As String, batchSections As New TMMap
    Dim taken As New TMMap, plan As TMRowPlan, problems As Collection, p As Variant, err As String
    Dim sections As TMMap, infoList As New Collection

    Set plans = New Collection
    Set report.Batch = batch
    report.Workbook = batch.Workbook
    report.SavedAt = batch.SavedAt
    report.Mode = mode
    Set PrepareBatch = report
    report.RowsTotal = batch.Rows.Count

    ' Which template each row uses.
    templates.Add batch.Settings.Template
    For Each row In batch.Rows
        templateForRow.Add CStr(row.Number), RowTemplate(batch, row)
        If Not TM_Util.ListContains(templates, templateForRow.Item(CStr(row.Number))) Then
            templates.Add templateForRow.Item(CStr(row.Number))
        End If
    Next row

    For Each path In templates
        If Not TM_Util.FileExists(CStr(path)) Then
            Set rows = New Collection
            For Each k In templateForRow.Keys()
                If templateForRow.Item(CStr(k)) = path Then rows.Add k
            Next k
            where = ""
            If rows.Count > 0 And path <> batch.Settings.Template Then
                where = " (used by row " & TM_Util.JoinList(rows, ", ") & ")"
            End If
            StopWith report, "Template not found: " & path & where
        End If
    Next path
    For Each path In batch.Attachments
        If Not TM_Util.FileExists(CStr(path)) Then
            StopWith report, "Attachment on the Attachments tab not found: " & path
        End If
    Next path
    If report.Stopped Then Exit Function

    For Each path In templates
        Set info = Nothing
        failure = ReadOne(ol, CStr(path), info)
        If Len(failure) > 0 Then
            StopWith report, "Couldn't open " & TM_Util.PathName(CStr(path)) & " in Outlook: " & failure
        Else
            infos.Add CStr(path), info
            infoList.Add info
            For Each problem In TM_RowPlan.TemplateProblems(info, batch.Headers)
                If problem.Level = "error" Then
                    StopWith report, problem.Message
                Else
                    report.Problems.Add problem
                End If
            Next problem
        End If
    Next path
    If report.Stopped Then Exit Function

    For Each problem In TM_RowPlan.UnusedColumns(batch.Headers, infoList, batch.Settings.FileName)
        report.Problems.Add problem
    Next problem
    If batch.Settings.TemplateAttachments = "keep" Then
        For Each info In infoList
            If info.AttachmentNames.Count > 0 Then
                report.Problems.Add TM_RowPlan.NewProblem("warning", TM_Util.PathName(info.Path) & _
                    " has its own attachment(s) " & TM_Util.JoinList(info.AttachmentNames, ", ") & "; every " & _
                    "email built from it includes them (set Template attachments to drop, or give a row " & _
                    "an Attachments value without +, to leave them out).")
            End If
        Next info
    End If
    For Each info In infoList
        Set sections = TM_Merge.FindSections(info.Html, err)
        If Not sections Is Nothing Then
            For Each k In sections.Keys()
                batchSections.Add CStr(k), True
            Next k
        End If
    Next info

    For Each row In batch.Rows
        Set plan = TM_RowPlan.PlanRow(batch, row, infos.Item(templateForRow.Item(CStr(row.Number))), taken, _
                                      batchSections, problems)
        For Each p In problems
            report.Problems.Add p
        Next p
        If Not plan Is Nothing Then plans.Add plan
    Next row
    report.Ready = plans.Count
End Function

' Reads one template through the adapter; returns "" or the failure message.
Private Function ReadOne(ByVal ol As Object, ByVal path As String, ByRef info As TMTemplateInfo) As String
    On Error GoTo Failed
    Set info = ol.ReadTemplate(path)
    Exit Function
Failed:
    ReadOne = Err.Description
    If Len(ReadOne) = 0 Then ReadOne = "error " & Err.Number
End Function

' Builds one email through the adapter; returns "" or the failure message.
Private Function BuildOne(ByVal ol As Object, ByVal plan As TMRowPlan, ByVal outPath As String, ByVal fmt As String, _
                          ByVal drop As Boolean, ByRef names As Collection) As String
    On Error GoTo Failed
    Set names = ol.BuildEmail(plan, outPath, fmt, drop)
    Exit Function
Failed:
    BuildOne = Err.Description
    If Len(BuildOne) = 0 Then BuildOne = "error " & Err.Number
End Function

' A report for a workbook that couldn't be read.
Private Function UnreadableReport(ByVal workbookPath As String, ByVal mode As String, ByVal message As String) As TMReport
    Dim report As New TMReport
    report.Workbook = workbookPath
    report.Mode = mode
    report.SavedAt = TM_Util.FileModified(workbookPath)
    StopWith report, message
    Set UnreadableReport = report
End Function

' The workbook as a batch: read in xl, or (xl Nothing) in a fresh hidden Excel that is then quit.
Private Function ReadBatch(ByVal xl As Object, ByVal workbookPath As String, ByRef err As String) As TMBatch
    If xl Is Nothing Then
        Set ReadBatch = TM_Excel.ReadWorkbookFresh(workbookPath, err)
    Else
        Set ReadBatch = TM_Excel.ReadWorkbook(xl, workbookPath, err)
    End If
End Function

' Check everything without writing any files. xl: an Excel Application, or Nothing for a fresh one.
Public Function RunCheck(ByVal workbookPath As String, ByVal ol As Object, ByVal xl As Object) As TMReport
    Dim batch As TMBatch, err As String, plans As Collection
    Set batch = ReadBatch(xl, workbookPath, err)
    If batch Is Nothing Then
        Set RunCheck = UnreadableReport(workbookPath, "check", err)
    Else
        Set RunCheck = PrepareBatch(batch, ol, "check", plans)
    End If
End Function

' Check, then write every buildable email into a new dated folder.
Public Function RunBuild(ByVal workbookPath As String, ByVal ol As Object, ByVal xl As Object, _
                         ByVal nowStamp As Date, ByVal progress As Object) As TMReport
    Dim batch As TMBatch, err As String
    Set batch = ReadBatch(xl, workbookPath, err)
    If batch Is Nothing Then
        Set RunBuild = UnreadableReport(workbookPath, "build", err)
    Else
        Set RunBuild = BuildFromBatch(batch, ol, nowStamp, progress)
    End If
End Function

' The file format for one email: forced by the setting, else its template's own.
Public Function FormatFor(ByVal setting As String, ByVal templatePath As String) As String
    If setting <> "same as template" Then
        FormatFor = setting
    ElseIf TM_Util.PathSuffixLower(templatePath) = ".msg" Then
        FormatFor = "msg"
    Else
        FormatFor = "oft"
    End If
End Function

' A new folder "yyyy-mm-dd hhnn" (or "... (2)" etc.) under outputFolder, created.
Public Function NewFolder(ByVal outputFolder As String, ByVal nowStamp As Date) As String
    Dim baseName As String, folder As String, n As Long
    baseName = TM_Util.PathJoin(outputFolder, TM_Util.DateStamp(nowStamp, ""))
    folder = baseName
    n = 2
    Do While TM_Util.FolderExists(folder)
        folder = baseName & " (" & n & ")"
        n = n + 1
    Loop
    TM_Util.MakeFolder folder
    NewFolder = folder
End Function

' Step 4 for a batch already read. progress (or Nothing) gets Update done, total and is asked
' Cancelled() before each email; stopping keeps what was built and still writes report.txt.
Public Function BuildFromBatch(ByVal batch As TMBatch, ByVal ol As Object, ByVal nowStamp As Date, _
                               ByVal progress As Object) As TMReport
    Dim report As TMReport, plans As Collection, drop As Boolean, folder As String, removed As New TMMap
    Dim total As Long, done As Long, plan As TMRowPlan, fmt As String, outPath As String, names As Collection
    Dim failure As String, bucket As Collection, nm As Variant, k As Variant
    Set report = PrepareBatch(batch, ol, "build", plans)
    Set BuildFromBatch = report
    If report.Stopped Or plans.Count = 0 Then Exit Function

    drop = (batch.Settings.TemplateAttachments = "drop")
    folder = NewFolder(batch.Settings.OutputFolder, nowStamp)
    report.Folder = folder
    total = plans.Count
    If Not progress Is Nothing Then progress.Update 0, total
    For Each plan In plans
        If Not progress Is Nothing Then
            If progress.Cancelled() Then
                report.Problems.Add TM_RowPlan.NewProblem("warning", "Stopped by you after " & done & " of " & _
                                                          total & " emails.")
                Exit For
            End If
        End If
        done = done + 1
        fmt = FormatFor(batch.Settings.OutputFormat, plan.Template)
        outPath = TM_Util.PathJoin(folder, plan.FileName & "." & fmt)
        Set names = Nothing
        failure = BuildOne(ol, plan, outPath, fmt, drop Or plan.DropTemplateAttachments, names)
        If Len(failure) > 0 Then
            report.Problems.Add TM_RowPlan.NewProblem("error", "Couldn't save " & TM_Util.PathName(outPath) & ": " & _
                                                      failure, plan.Row)
        Else
            report.Built.Add outPath
            report.BuiltRows.Add plan.Row
            If drop Then
                If Not removed.Exists(plan.Template) Then removed.Add plan.Template, New Collection
                Set bucket = removed.Item(plan.Template)
                For Each nm In names
                    If Not TM_Util.ListContains(bucket, CStr(nm)) Then bucket.Add CStr(nm)
                Next nm
            End If
        End If
        If Not progress Is Nothing Then progress.Update done, total
    Next plan

    For Each k In removed.Keys()
        Set bucket = removed.Item(CStr(k))
        If bucket.Count > 0 Then
            report.Problems.Add TM_RowPlan.NewProblem("warning", "Removed " & TM_Util.JoinList(bucket, ", ") & _
                " that came attached to " & TM_Util.PathName(CStr(k)) & " (Template attachments is set to drop).")
        End If
    Next k

    TM_Util.WriteUtf8File TM_Util.PathJoin(folder, "report.txt"), report.ToText()
End Function
