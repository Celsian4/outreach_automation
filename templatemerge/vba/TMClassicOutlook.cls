VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TMClassicOutlook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The only module that touches Outlook (templatemerge/outlook.py; ReadEmail is only here). Init with Outlook's own
' built-in Application, which is trusted: no security prompts. Never CreateObject("Outlook.Application").
' Nothing here ever sends a message: every item is closed with discard after it has been saved to a
' file, so nothing is left behind in Outlook, not even in Drafts.
Option Explicit

Private Const CONTENT_ID As String = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"   ' PR_ATTACH_CONTENT_ID
Private Const HIDDEN As String = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"       ' PR_ATTACHMENT_HIDDEN
Private Const SMTP_ADDRESS As String = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E" ' PR_SMTP_ADDRESS
Private Const OL_DISCARD As Long = 1
Private Const OL_FORMAT_HTML As Long = 2
Private Const OL_TEMPLATE As Long = 2
Private Const OL_MSG_UNICODE As Long = 9
Private Const IMAGE_TYPES As String = "|.png|.jpg|.jpeg|.gif|.bmp|.svg|.webp|.emf|.wmf|.ico|"

Private mApp As Object
Private mTesting As Boolean

Public Sub Init(ByVal app As Object)
    Set mApp = app
    mTesting = False
End Sub

' For the self-test's fake Outlook objects (Close and Type are VBA keywords, so fakes name them
' CloseItem and RecipientType).
Public Sub InitForTests(ByVal app As Object)
    Set mApp = app
    mTesting = True
End Sub

' ---------------------------------------------------------------- small helpers

Private Function IsFake(ByVal o As Object) As Boolean
    If Not mTesting Then Exit Function
    On Error Resume Next
    IsFake = CallByName(o, "IsTMFake", VbGet)
End Function

Private Sub CloseItem(ByVal item As Object)
    If IsFake(item) Then
        CallByName item, "CloseItem", VbMethod, OL_DISCARD
    Else
        item.Close OL_DISCARD
    End If
End Sub

Private Function TypeOfRecipient(ByVal r As Object) As Long
    If IsFake(r) Then
        TypeOfRecipient = CallByName(r, "RecipientType", VbGet)
    Else
        TypeOfRecipient = r.Type
    End If
End Function

Private Sub SetTypeOfRecipient(ByVal r As Object, ByVal kind As Long)
    If IsFake(r) Then
        CallByName r, "RecipientType", VbLet, kind
    Else
        r.Type = kind
    End If
End Sub

Private Function KindNumber(ByVal kind As String) As Long
    Select Case kind
    Case "to": KindNumber = 1
    Case "cc": KindNumber = 2
    Case "bcc": KindNumber = 3
    End Select
End Function

' A MAPI property, or Empty when it isn't set ("property not set" raises an error).
Private Function Prop(ByVal o As Object, ByVal name As String) As Variant
    On Error Resume Next
    Prop = o.PropertyAccessor.GetProperty(name)
    If Err.Number <> 0 Then Prop = Empty
    Err.Clear
End Function

' Inline images are part of the body, never "attachments" to drop or list.
Private Function IsInline(ByVal attachment As Object, ByVal html As String) As Boolean
    Dim v As Variant, cid As String
    v = Prop(attachment, HIDDEN)
    If VarType(v) = vbBoolean Then
        If v Then
            IsInline = True
            Exit Function
        End If
    End If
    v = Prop(attachment, CONTENT_ID)
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    cid = CStr(v)
    If Len(cid) > 0 Then IsInline = (InStr(1, LCase$(html), LCase$("cid:" & cid), vbBinaryCompare) > 0)
End Function

' Index and file name of every non-inline attachment, as two lists (indexes are 1-based).
Private Sub RegularAttachments(ByVal item As Object, ByRef indexes As Collection, ByRef names As Collection)
    Dim html As String, i As Long, attachment As Object
    Set indexes = New Collection
    Set names = New Collection
    html = NzText(item.HTMLBody)
    For i = 1 To item.Attachments.Count
        Set attachment = item.Attachments.Item(i)
        If Not IsInline(attachment, html) Then
            indexes.Add i
            names.Add CStr(attachment.FileName)
        End If
    Next i
End Sub

Private Function NzText(ByVal v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then NzText = "" Else NzText = CStr(v)
End Function

' The recipient's email address. Name is only a display name and Exchange users have an X.500
' Address, so try the SMTP property and the Exchange user before falling back.
Private Function SmtpAddress(ByVal r As Object) As String
    Dim address As String, smtp As Variant, user As Object
    address = NzText(r.Address)
    If InStr(address, "@") > 0 Then
        SmtpAddress = address
        Exit Function
    End If
    smtp = Prop(r, SMTP_ADDRESS)
    If Len(NzText(smtp)) > 0 Then
        SmtpAddress = CStr(smtp)
        Exit Function
    End If
    On Error Resume Next
    Set user = r.AddressEntry.GetExchangeUser()
    If Err.Number = 0 And Not user Is Nothing Then
        If Len(NzText(user.PrimarySmtpAddress)) > 0 Then
            SmtpAddress = CStr(user.PrimarySmtpAddress)
            Exit Function
        End If
    End If
    Err.Clear
    On Error GoTo 0
    If Len(address) > 0 Then SmtpAddress = address Else SmtpAddress = NzText(r.Name)
End Function

Private Function RecipientsOf(ByVal item As Object, ByVal kind As String) As Collection
    Dim out As New Collection, i As Long, wanted As Long, r As Object
    wanted = KindNumber(kind)
    For i = 1 To item.Recipients.Count
        Set r = item.Recipients.Item(i)
        If TypeOfRecipient(r) = wanted Then out.Add SmtpAddress(r)
    Next i
    Set RecipientsOf = out
End Function

' Change only the recipient lines the row overrides; leave the rest resolved.
Private Sub ApplyRecipientEdits(ByVal item As Object, ByVal plan As TMRowPlan)
    Dim k As Variant, edit As TMRecipientEdit, wanted As Long, i As Long, r As Object, address As Variant
    If plan.RecipientEdits.Count = 0 Then Exit Sub
    For Each k In plan.RecipientEdits.Keys()
        Set edit = plan.RecipientEdits.Item(CStr(k))
        wanted = KindNumber(CStr(k))
        If edit.Mode = "replace" Then
            For i = item.Recipients.Count To 1 Step -1
                Set r = item.Recipients.Item(i)
                If TypeOfRecipient(r) = wanted Then r.Delete
            Next i
        End If
        For Each address In edit.Addresses
            Set r = item.Recipients.Add(CStr(address))
            SetTypeOfRecipient r, wanted
        Next address
    Next k
    item.Recipients.ResolveAll          ' unresolved plain addresses still send fine
End Sub

' CreateItemFromTemplate, or OpenSharedItem for .msg files that need it.
Private Function OpenItem(ByVal path As String) As Object
    Dim item As Object
    On Error Resume Next
    Set item = mApp.CreateItemFromTemplate(path)
    If Err.Number <> 0 Or item Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Set item = mApp.Session.OpenSharedItem(path)
    End If
    Set OpenItem = item
End Function

Private Sub FillInfo(ByVal item As Object, ByVal path As String, ByVal info As TMTemplateInfo)
    Dim indexes As Collection, names As Collection
    info.Path = path
    info.Subject = NzText(item.Subject)
    info.Html = NzText(item.HTMLBody)
    info.IsHtml = (item.BodyFormat = OL_FORMAT_HTML)
    Set info.ToList = RecipientsOf(item, "to")
    Set info.CcList = RecipientsOf(item, "cc")
    Set info.BccList = RecipientsOf(item, "bcc")
    RegularAttachments item, indexes, names
    Set info.AttachmentNames = names
End Sub

' The file name for a saved picture: its own type when that is a picture type, so the viewer's
' page can show it.
Private Function PictureName(ByVal prefix As String, ByVal n As Long, ByVal fileName As String) As String
    Dim suffix As String
    suffix = TM_Util.PathSuffixLower(fileName)
    If Len(suffix) = 0 Or InStr(IMAGE_TYPES, "|" & suffix & "|") = 0 Then suffix = ".img"
    PictureName = prefix & "-" & n & suffix
End Function

' Saves the pictures the body shows by content ID (the same test as IsInline). One that can't be
' saved shows as a missing picture.
Private Sub SavePictures(ByVal item As Object, ByVal email As TMEmail, ByVal folder As String, ByVal prefix As String)
    Dim i As Long, attachment As Object, cid As String, picture As String, html As String
    html = LCase$(email.Info.Html)
    For i = 1 To item.Attachments.Count
        Set attachment = item.Attachments.Item(i)
        cid = LCase$(NzText(Prop(attachment, CONTENT_ID)))
        If Len(cid) > 0 And InStr(html, "cid:" & cid) > 0 Then
            picture = ""
            On Error Resume Next
            picture = PictureName(prefix, i, NzText(attachment.FileName))
            If Len(picture) > 0 Then attachment.SaveAsFile TM_Util.PathJoin(folder, picture)
            If Err.Number = 0 And Len(picture) > 0 Then email.Images.Add cid, picture
            Err.Clear
            On Error GoTo 0
        End If
    Next i
End Sub

' ---------------------------------------------------------------- the adapter contract

Public Function ReadTemplate(ByVal path As String) As TMTemplateInfo
    Dim item As Object, info As New TMTemplateInfo
    Dim errNumber As Long, errSource As String, errText As String
    Set item = OpenItem(path)
    On Error GoTo Cleanup
    FillInfo item, path, info
    CloseItem item
    Set ReadTemplate = info
    Exit Function
Cleanup:
    errNumber = Err.Number
    errSource = Err.Source
    errText = Err.Description
    On Error Resume Next
    CloseItem item
    On Error GoTo 0
    Err.Raise errNumber, errSource, errText
End Function

' A saved email for the viewer: what ReadTemplate reads, the plain text, and the body's pictures
' saved into pagesFolder as prefix-1.png and so on. The email file is only read.
Public Function ReadEmail(ByVal path As String, ByVal pagesFolder As String, ByVal prefix As String) As TMEmail
    Dim item As Object, email As New TMEmail
    Dim errNumber As Long, errSource As String, errText As String
    Set item = OpenItem(path)
    On Error GoTo Cleanup
    FillInfo item, path, email.Info
    email.Body = NzText(item.Body)
    SavePictures item, email, pagesFolder, prefix
    CloseItem item
    Set ReadEmail = email
    Exit Function
Cleanup:
    errNumber = Err.Number
    errSource = Err.Source
    errText = Err.Description
    On Error Resume Next
    CloseItem item
    On Error GoTo 0
    Err.Raise errNumber, errSource, errText
End Function

' Writes one email file; returns the names of template attachments it removed.
Public Function BuildEmail(ByVal plan As TMRowPlan, ByVal outPath As String, ByVal fmt As String, _
                           ByVal dropTemplateAttachments As Boolean) As Collection
    Dim item As Object, removed As New Collection, indexes As Collection, names As Collection, i As Long
    Dim attachment As Variant, errNumber As Long, errSource As String, errText As String
    Set item = OpenItem(plan.Template)
    On Error GoTo Cleanup
    If dropTemplateAttachments Then
        RegularAttachments item, indexes, names
        For i = indexes.Count To 1 Step -1      ' delete from the end so indexes stay valid
            item.Attachments.Item(indexes.Item(i)).Delete
        Next i
        Set removed = names
    End If
    ApplyRecipientEdits item, plan
    item.Subject = plan.Subject
    item.HTMLBody = plan.Html
    For Each attachment In plan.Attachments
        item.Attachments.Add CStr(attachment)
    Next attachment
    If fmt = "msg" Then
        item.SaveAs outPath, OL_MSG_UNICODE
    Else
        item.SaveAs outPath, OL_TEMPLATE
    End If
    CloseItem item
    Set BuildEmail = removed
    Exit Function
Cleanup:
    errNumber = Err.Number
    errSource = Err.Source
    errText = Err.Description
    On Error Resume Next
    CloseItem item
    On Error GoTo 0
    Err.Raise errNumber, errSource, errText
End Function
