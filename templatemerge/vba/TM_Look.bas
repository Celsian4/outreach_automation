Attribute VB_Name = "TM_Look"
' The look of every window: a navy band behind the top row, white below it, flat boxes and flat
' buttons, Segoe UI, and Georgia for headings, after the Record search site. Only looks: nothing
' here moves, resizes or renames a control. A window makes its buttons with AddButton, calls Dress
' at the end of UserForm_Initialize, and greys buttons with SetEnabled so their colors follow.
' Controls are told apart by how their names start: txt, cbo, lst, chk, lbl.
Option Explicit

' False gives plain colored buttons, with the raised edge Windows draws around them.
Private Const FLAT_BUTTONS As Boolean = True
' How far a button reaches past its frame on each side: enough to hide its raised edge.
Private Const EDGE As Single = 2.25

Public Function White() As Long
    White = RGB(255, 255, 255)
End Function

Public Function Navy() As Long
    Navy = RGB(22, 49, 79)
End Function

Private Function Ink() As Long
    Ink = RGB(22, 32, 43)
End Function

Private Function Muted() As Long
    Muted = RGB(68, 84, 106)
End Function

Private Function BoxLine() As Long
    BoxLine = RGB(138, 155, 176)
End Function

' ---------------------------------------------------------------- buttons

' Adds a button to a window's Controls. kind: "quiet" for an ordinary one, "main" for the window's main
' action; on the band "band" and "bandmain". A CommandButton always draws a raised edge, so it is
' put in a frame of the button's size and reaches past it on every side: the frame cuts the edge
' off and draws the thin line instead. It stays a real button, with its keys and events.
Public Function AddButton(ByVal ctls As Object, ByVal controlName As String, ByVal text As String, ByVal x As Single, _
                          ByVal y As Single, ByVal w As Single, ByVal h As Single, Optional ByVal kind As String = "quiet") As Object
    Dim fr As Object, b As Object
    If FLAT_BUTTONS Then Set fr = FrameFor(ctls, "fra" & controlName, x, y, w, h)
    If fr Is Nothing Then
        Set b = ctls.Add("Forms.CommandButton.1", controlName, True)
        b.Left = x
        b.Top = y
        b.Width = w
        b.Height = h
        b.Tag = kind
    Else
        Set b = fr.Controls.Add("Forms.CommandButton.1", controlName, True)
        b.Left = -EDGE
        b.Top = -EDGE
        b.Width = w + 2 * EDGE
        b.Height = h + 2 * EDGE
        b.Tag = kind & "/framed"
    End If
    b.Caption = text
    SetFont b, "Segoe UI", 9
    If Right$(kind, 4) = "main" Then b.Font.Name = "Segoe UI Semibold"
    Paint b
    Set AddButton = b
End Function

' Nothing where the PC won't make one: the button then goes straight on the window.
Private Function FrameFor(ByVal ctls As Object, ByVal frameName As String, ByVal x As Single, ByVal y As Single, _
                          ByVal w As Single, ByVal h As Single) As Object
    Dim fr As Object
    On Error GoTo NoFrame
    Set fr = ctls.Add("Forms.Frame.1", frameName, True)
    fr.Caption = ""
    fr.Left = x
    fr.Top = y
    fr.Width = w
    fr.Height = h
    fr.SpecialEffect = 0                 ' fmSpecialEffectFlat
    fr.BorderStyle = 1                   ' fmBorderStyleSingle
    Set FrameFor = fr
    Exit Function
NoFrame:
    HideQuietly fr
    Set FrameFor = Nothing
End Function

Private Sub HideQuietly(ByVal fr As Object)
    On Error Resume Next
    fr.Visible = False
End Sub

Public Sub SetEnabled(ByVal b As Object, ByVal ready As Boolean)
    b.Enabled = ready
    If InStr(b.Tag, "/framed") > 0 Then b.Parent.Enabled = ready   ' or Tab would stop on the empty-looking frame
    Paint b
End Sub

' Shows or hides a button together with its frame.
Public Sub SetShown(ByVal b As Object, ByVal shown As Boolean)
    On Error Resume Next
    b.Visible = shown
    If InStr(b.Tag, "/framed") > 0 Then b.Parent.Visible = shown
End Sub

' The colors never stop a window from working, so an error here is passed over.
Private Sub Paint(ByVal b As Object)
    Dim fill As Long, words As Long, edgeLine As Long, kind As String, slash As Long
    On Error Resume Next
    kind = b.Tag
    slash = InStr(kind, "/")
    If slash > 0 Then kind = Left$(kind, slash - 1)
    fill = White()
    words = Navy()
    edgeLine = Navy()
    If Not b.Enabled Then
        fill = RGB(244, 246, 249)
        words = BoxLine()
        edgeLine = RGB(213, 222, 232)
    ElseIf kind = "main" Then
        fill = Navy()
        words = White()
    ElseIf kind = "band" Then
        fill = Navy()
        words = White()
        edgeLine = RGB(185, 199, 216)
    ElseIf kind = "bandmain" Then
        edgeLine = White()
    End If
    b.BackColor = fill
    b.ForeColor = words
    If slash > 0 Then
        b.Parent.BackColor = fill
        b.Parent.BorderColor = edgeLine
    End If
End Sub

' ---------------------------------------------------------------- everything else

' Colors a window's other controls and lays the band behind the top bandHeight points. Set the
' window's own BackColor to TM_Look.White beside this call. A box given Consolas or Segoe UI
' beforehand keeps its font and size.
Public Sub Dress(ByVal ctls As Object, ByVal windowWidth As Single, ByVal bandHeight As Single)
    Dim c As Object, i As Long
    On Error Resume Next
    For i = 0 To ctls.Count - 1
        Set c = ctls.Item(i)
        Select Case Left$(c.Name, 3)
        Case "txt", "cbo", "lst"
            If Left$(c.Name, 3) = "lst" Then
                c.IntegralHeight = False     ' or the list trims its height to fit the new font
                SetFont c, "Segoe UI", 8     ' about as many rows as before
            ElseIf c.Font.Name <> "Consolas" And c.Font.Name <> "Segoe UI" Then
                SetFont c, "Segoe UI", 9
            End If
            c.BackColor = White()
            c.ForeColor = Ink()
            c.SpecialEffect = 0          ' flat, then a single line: in this order
            c.BorderStyle = 1
            c.BorderColor = BoxLine()
        Case "chk"
            SetFont c, "Segoe UI", 9
            c.BackColor = White()
            c.ForeColor = Ink()
            c.SpecialEffect = 0          ' fmButtonEffectFlat
        Case "lbl"
            SetFont c, "Segoe UI", 9
            If c.Top + c.Height / 2 < bandHeight Then
                c.BackColor = Navy()
                c.ForeColor = RGB(201, 213, 226)
            Else
                c.BackColor = White()
                c.ForeColor = Muted()
            End If
        End Select
    Next i
    Set c = Nothing
    Set c = ctls.Add("Forms.Label.1", "lblBand", True)
    c.Caption = ""
    c.Left = 0
    c.Top = 0
    c.Width = windowWidth
    c.Height = bandHeight
    c.BackColor = Navy()
    c.ZOrder 1                           ' fmBottom: behind everything already there
End Sub

' A label on the band that should stand out. Call after Dress.
Public Sub Strong(ByVal lbl As Object)
    lbl.Font.Name = "Segoe UI Semibold"
    lbl.ForeColor = White()
End Sub

' A label that heads a part of the window. Call after Dress.
Public Sub Heading(ByVal lbl As Object)
    SetFont lbl, "Georgia", 10
    lbl.Font.Bold = True
    lbl.ForeColor = Navy()
End Sub

Private Sub SetFont(ByVal c As Object, ByVal fontName As String, ByVal points As Single)
    c.Font.Name = fontName
    c.Font.Size = points
    c.Font.Bold = False
End Sub
