' ============================================================
' Outlook VBA: Auto-Billing Prompt on Outgoing Email
' ============================================================
' INSTALLATION:
'   1. In Outlook, press Alt+F11 to open the VBA Editor
'   2. In the Project pane, expand "Project1" > "Microsoft Outlook Objects"
'   3. Double-click "ThisOutlookSession"
'   4. Paste this entire code into the code window
'   5. Save and restart Outlook
'   6. You may need to set macro security: File > Options > Trust Center >
'      Trust Center Settings > Macro Settings > "Notifications for all macros"
' ============================================================

Option Explicit

' -----------------------------------------------
' Constants - UPDATE THESE FOR YOUR ENVIRONMENT
' -----------------------------------------------

' If you set up a Zapier webhook to create Clio time entries automatically,
' paste the webhook URL here. Leave empty ("") to skip auto-creation.
Private Const ZAPIER_WEBHOOK_URL As String = ""

' Your Clio user name (for the time entry "user" field)
Private Const CLIO_USER As String = ""

' -----------------------------------------------
' Main Event: Fires before each email is sent
' -----------------------------------------------
Private Sub Application_ItemSend(ByVal Item As Object, Cancel As Boolean)

    On Error GoTo ErrHandler

    ' Only process mail items
    If Not TypeOf Item Is Outlook.MailItem Then Exit Sub

    Dim mail As Outlook.MailItem
    Set mail = Item

    ' --- Step 1: Ask for Matter Number ---
    Dim matterNumber As String
    matterNumber = Trim(InputBox( _
        "Enter the Matter Number for this email:" & vbCrLf & vbCrLf & _
        "To: " & mail.To & vbCrLf & _
        "Subject: " & mail.Subject & vbCrLf & vbCrLf & _
        "(Leave blank and click OK to send without billing)", _
        "Matter Number"))

    ' If user clicked Cancel, abort the send
    If StrPtr(matterNumber) = 0 Then
        Cancel = True
        MsgBox "Email send cancelled.", vbInformation, "Cancelled"
        Exit Sub
    End If

    ' If left blank, send without billing
    If matterNumber = "" Then
        Exit Sub
    End If

    ' --- Step 2: Check for attachments and ask about billing ---
    Dim hasAttachments As Boolean
    hasAttachments = (mail.Attachments.Count > 0)

    Dim emailHours As String
    Dim attachmentHours As String
    Dim billingDescription As String

    If hasAttachments Then
        ' Has attachments - ask for email time AND attachment drafting time
        emailHours = Trim(InputBox( _
            "This email has " & mail.Attachments.Count & " attachment(s)." & vbCrLf & vbCrLf & _
            "How much time (in hours) to bill for the EMAIL itself?" & vbCrLf & _
            "Examples: 0.25 (15 min), 0.5 (30 min), 1.0 (1 hour)" & vbCrLf & vbCrLf & _
            "(Enter 0 if no time for the email)", _
            "Email Time - Matter " & matterNumber, "0.25"))

        If StrPtr(emailHours) = 0 Then
            Cancel = True
            MsgBox "Email send cancelled.", vbInformation, "Cancelled"
            Exit Sub
        End If

        attachmentHours = Trim(InputBox( _
            "How much time (in hours) to bill for DRAFTING the attachment(s)?" & vbCrLf & _
            "Examples: 0.5 (30 min), 1.0, 2.5" & vbCrLf & vbCrLf & _
            "Attachments:" & vbCrLf & ListAttachments(mail) & vbCrLf & vbCrLf & _
            "(Enter 0 if no time for attachments)", _
            "Attachment Drafting Time - Matter " & matterNumber, "0.5"))

        If StrPtr(attachmentHours) = 0 Then
            Cancel = True
            MsgBox "Email send cancelled.", vbInformation, "Cancelled"
            Exit Sub
        End If
    Else
        ' No attachments - just ask for email time
        emailHours = Trim(InputBox( _
            "How much time (in hours) to bill for this email?" & vbCrLf & _
            "Examples: 0.25 (15 min), 0.5 (30 min), 1.0 (1 hour)", _
            "Email Time - Matter " & matterNumber, "0.25"))

        If StrPtr(emailHours) = 0 Then
            Cancel = True
            MsgBox "Email send cancelled.", vbInformation, "Cancelled"
            Exit Sub
        End If

        attachmentHours = "0"
    End If

    ' Validate numeric inputs
    If Not IsNumeric(emailHours) Then emailHours = "0"
    If Not IsNumeric(attachmentHours) Then attachmentHours = "0"

    Dim totalHours As Double
    totalHours = CDbl(emailHours) + CDbl(attachmentHours)

    ' --- Step 3: Tag the email with the matter number ---
    ' Store billing info in email categories and user properties
    mail.Categories = "Matter:" & matterNumber

    ' Store detailed billing info in hidden user properties
    Dim props As Outlook.UserProperties
    Set props = mail.UserProperties

    props.Add("MatterNumber", olText, True).Value = matterNumber
    props.Add("EmailHours", olText, True).Value = emailHours
    props.Add("AttachmentHours", olText, True).Value = attachmentHours
    props.Add("TotalHours", olText, True).Value = CStr(totalHours)

    ' --- Step 4: Build description for Clio ---
    billingDescription = "Email to " & mail.To & " re: " & mail.Subject

    If CDbl(attachmentHours) > 0 Then
        billingDescription = billingDescription & _
            " (includes " & attachmentHours & " hrs drafting attachments: " & _
            ListAttachments(mail) & ")"
    End If

    ' --- Step 5: Show confirmation ---
    Dim confirmMsg As String
    confirmMsg = "BILLING SUMMARY" & vbCrLf & _
        String(30, "-") & vbCrLf & _
        "Matter: " & matterNumber & vbCrLf & _
        "Email time: " & emailHours & " hrs" & vbCrLf

    If hasAttachments Then
        confirmMsg = confirmMsg & _
            "Attachment drafting time: " & attachmentHours & " hrs" & vbCrLf
    End If

    confirmMsg = confirmMsg & _
        "TOTAL: " & totalHours & " hrs" & vbCrLf & _
        String(30, "-") & vbCrLf & _
        "Description: " & billingDescription & vbCrLf & vbCrLf

    If ZAPIER_WEBHOOK_URL <> "" Then
        confirmMsg = confirmMsg & "A Clio time entry will be created automatically." & vbCrLf & vbCrLf
    End If

    confirmMsg = confirmMsg & "Send email and log billing?"

    Dim result As VbMsgBoxResult
    result = MsgBox(confirmMsg, vbYesNoCancel + vbQuestion, "Confirm Billing")

    If result = vbCancel Then
        Cancel = True
        MsgBox "Email send cancelled.", vbInformation, "Cancelled"
        Exit Sub
    ElseIf result = vbNo Then
        ' Send email but don't bill
        ' Clear the category tag
        mail.Categories = ""
        Exit Sub
    End If

    ' --- Step 6: Create Clio time entry via webhook (if configured) ---
    If ZAPIER_WEBHOOK_URL <> "" And totalHours > 0 Then
        Dim success As Boolean
        success = SendToZapierWebhook(matterNumber, CStr(totalHours), _
            billingDescription, Format(Now, "yyyy-mm-dd"))

        If success Then
            MsgBox "Clio time entry created successfully!" & vbCrLf & _
                totalHours & " hours billed to Matter " & matterNumber, _
                vbInformation, "Billing Logged"
        Else
            MsgBox "Email will send, but Clio entry failed." & vbCrLf & _
                "Please create the time entry manually:" & vbCrLf & _
                "Matter: " & matterNumber & vbCrLf & _
                "Hours: " & totalHours & vbCrLf & _
                "Description: " & billingDescription, _
                vbExclamation, "Webhook Error"
        End If
    ElseIf ZAPIER_WEBHOOK_URL = "" And totalHours > 0 Then
        MsgBox "Billing tagged on email." & vbCrLf & _
            "Tell Claude: 'Create a Clio time entry for matter " & matterNumber & _
            ", " & totalHours & " hours, for: " & billingDescription & "'", _
            vbInformation, "Billing Tagged"
    End If

    Exit Sub

ErrHandler:
    MsgBox "Error in billing macro: " & Err.Description, vbExclamation, "Error"
    ' Don't cancel the send on error - let the email go through
    Resume Next
End Sub

' -----------------------------------------------
' Helper: List attachment names
' -----------------------------------------------
Private Function ListAttachments(mail As Outlook.MailItem) As String
    Dim i As Long
    Dim result As String

    For i = 1 To mail.Attachments.Count
        If i > 1 Then result = result & ", "
        result = result & mail.Attachments(i).FileName
    Next i

    ListAttachments = result
End Function

' -----------------------------------------------
' Helper: Send billing data to Zapier webhook
' -----------------------------------------------
Private Function SendToZapierWebhook(matterNumber As String, _
    hours As String, description As String, billDate As String) As Boolean

    On Error GoTo WebhookError

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")

    ' Build JSON payload
    Dim jsonPayload As String
    jsonPayload = "{" & _
        """matter_number"": """ & EscapeJson(matterNumber) & """," & _
        """hours"": """ & hours & """," & _
        """description"": """ & EscapeJson(description) & """," & _
        """date"": """ & billDate & """," & _
        """user"": """ & EscapeJson(CLIO_USER) & """" & _
        "}"

    http.Open "POST", ZAPIER_WEBHOOK_URL, False
    http.setRequestHeader "Content-Type", "application/json"
    http.Send jsonPayload

    SendToZapierWebhook = (http.Status >= 200 And http.Status < 300)

    Set http = Nothing
    Exit Function

WebhookError:
    SendToZapierWebhook = False
End Function

' -----------------------------------------------
' Helper: Escape special characters for JSON
' -----------------------------------------------
Private Function EscapeJson(text As String) As String
    Dim result As String
    result = text
    result = Replace(result, "\", "\\")
    result = Replace(result, """", "\""")
    result = Replace(result, vbCr, "")
    result = Replace(result, vbLf, " ")
    result = Replace(result, vbTab, " ")
    EscapeJson = result
End Function
