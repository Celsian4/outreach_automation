# Running the VBA self-test in Excel on a Mac

The pure modules (everything except `TMClassicOutlook.cls`, `TM_Main.bas` and
`TMForm.frm`) run in Excel too, so they can be tested on a Mac before the work PC.

## One-time setup

1. In Excel, open **Excel > Preferences > Security** and tick
   **Trust access to the VBA project object model**.
2. Create a new blank workbook, open **Tools > Macro > Visual Basic Editor**,
   choose **Insert > Module**, and paste the code below.
3. Save it as `TMTestHost.xlsm` in the `vba/tests` folder of the repository.

```vb
Option Explicit

' Removes every TM* module, imports the current ones from ../ and ./ and runs the self-test.
Public Sub LoadAndRun()
    Dim proj As Object, comp As Object, i As Long, folder As String, f As String, skip As String
    Dim report As String, n As Integer, pass As Integer
    skip = "|TM_Main.bas|TMForm.frm|"
    Set proj = ThisWorkbook.VBProject
    For i = proj.VBComponents.Count To 1 Step -1
        Set comp = proj.VBComponents(i)
        If Left$(comp.Name, 2) = "TM" Then proj.VBComponents.Remove comp
    Next i
    For pass = 1 To 2
        If pass = 1 Then folder = ThisWorkbook.Path & "/../" Else folder = ThisWorkbook.Path & "/"
        f = Dir(folder & "*.*")
        Do While f <> ""
            If (Right$(f, 4) = ".bas" Or Right$(f, 4) = ".cls") And InStr(skip, "|" & f & "|") = 0 Then
                proj.VBComponents.Import folder & f
            End If
            f = Dir()
        Loop
    Next pass
    report = Application.Run("TM_Tests.RunGolden", ThisWorkbook.Path & "/cases.txt")
    n = FreeFile
    Open ThisWorkbook.Path & "/results.txt" For Output As #n
    Print #n, report
    Close #n
End Sub
```

## Each run

Run `LoadAndRun` (Tools > Macro > Macros), then read `vba/tests/results.txt`.
The first line is the summary, for example `Passed 120 of 120; failed 0; not wired 0`.
Close the workbook without saving so the imported modules aren't kept in it.
