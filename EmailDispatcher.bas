
' =============================================================================
' Module: EmailDispatcher
' Description: Sends personalized bilingual (English/French) emails to mentors
'              via Outlook, using data from Sheet1. Each row contains a recipient's
'              name, ID, email, language preference, and a unique registration URL.
' Author: Anastasia Lacrice
' =============================================================================

' =============================================================================
' Main entry point: validates data then dispatches all emails
' =============================================================================
Sub SendMentorEmails()

    Dim dataSheet           As Worksheet
    Dim outlookApp          As Object
    Dim emailBody           As String
    Dim signature           As String
    Dim language            As String
    Dim lastRow             As Long
    Dim rowIndex            As Long
    Dim hasValidationErrors As Boolean

    ' Setup
    Set dataSheet = ThisWorkbook.Sheets("Sheet1")

    ' Validate all rows before sending anything   highlights invalid cells in red
    hasValidationErrors = ValidateSheetData(dataSheet)

    If hasValidationErrors Then
        MsgBox "Some cells are highlighted in red and contain invalid data." & vbNewLine & _
               "Please correct them and try again.", vbExclamation, "Validation Error"
        Exit Sub
    End If

    ' Outlook initialization
    Set outlookApp = CreateOutlookApp()
    signature = "" ' Optional: add a shared email signature string here

    ' Email dispatch loop
    lastRow = dataSheet.Cells(dataSheet.Rows.Count, "C").End(xlUp).Row

    ' Disable screen updating for performance during bulk send
    Application.ScreenUpdating = False

    For rowIndex = 2 To lastRow
        language = dataSheet.Cells(rowIndex, 4).Value
        emailBody = BuildEmailBody( _
                        language, _
                        dataSheet.Cells(rowIndex, 1).Value, _
                        dataSheet.Cells(rowIndex, 5).Value _
                    )
        DispatchEmail outlookApp, dataSheet.Cells(rowIndex, 3).Value, emailBody & signature, language
    Next rowIndex

    ' Cleanup
    Application.ScreenUpdating = True
    Set outlookApp = Nothing

    MsgBox "All emails have been sent successfully!", vbInformation, "Done"

End Sub


' =============================================================================
' Validates all data rows in the sheet.
' Clears previous highlights first, then flags invalid cells in red.
' Returns TRUE if any errors were found, FALSE if all data is valid.
' =============================================================================
Function ValidateSheetData(dataSheet As Worksheet) As Boolean

    Dim lastRow     As Long
    Dim rowIndex    As Long
    Dim errorFound  As Boolean

    ' Clear all previous highlights before re-validating
    dataSheet.Cells.Interior.ColorIndex = -4142
    errorFound = False

    lastRow = dataSheet.Cells(dataSheet.Rows.Count, "C").End(xlUp).Row

    For rowIndex = 2 To lastRow

        ' Column A: Recipient name must not be empty
        If Trim(dataSheet.Cells(rowIndex, 1).Value) = "" Then
            dataSheet.Cells(rowIndex, 1).Interior.Color = RGB(255, 0, 0)
            errorFound = True
        End If

        ' Column B: ID/reference must not be empty
        If Trim(dataSheet.Cells(rowIndex, 2).Value) = "" Then
            dataSheet.Cells(rowIndex, 2).Interior.Color = RGB(255, 0, 0)
            errorFound = True
        End If

        ' Column C: Must be a valid email address format
        If Trim(dataSheet.Cells(rowIndex, 3).Value) = "" Or _
           Not IsValidEmail(dataSheet.Cells(rowIndex, 3).Value) Then
            dataSheet.Cells(rowIndex, 3).Interior.Color = RGB(255, 0, 0)
            errorFound = True
        End If

        ' Column D: Must be "English" or "French"
        If Not IsValidLanguage(dataSheet.Cells(rowIndex, 4).Value) Then
            dataSheet.Cells(rowIndex, 4).Interior.Color = RGB(255, 0, 0)
            errorFound = True
        End If

        ' Column E: Must be a valid URL (http/https/ftp)
        If Trim(dataSheet.Cells(rowIndex, 5).Value) = "" Or _
           Not IsValidURL(dataSheet.Cells(rowIndex, 5).Value) Then
            dataSheet.Cells(rowIndex, 5).Interior.Color = RGB(255, 0, 0)
            errorFound = True
        End If

    Next rowIndex

    ValidateSheetData = errorFound

End Function


' =============================================================================
' Creates and returns a new Outlook Application object.
' Separated into its own function for testability and reuse.
' =============================================================================
Function CreateOutlookApp() As Object
    Set CreateOutlookApp = CreateObject("Outlook.Application")
End Function


' =============================================================================
' Builds and returns the full HTML email body based on the recipient's language.
' Parameters:
'   language      -"English" or "French"
'   recipientName - First name or full name of the mentor
'   uniqueLink    - Personalized Technologia assessment URL for this recipient
' =============================================================================
Function BuildEmailBody(language As String, recipientName As String, uniqueLink As String) As String

    Dim emailHtml   As String
    Dim surveyLink  As String

    ' Shared survey link (same for all recipients)
    surveyLink = "https://nam.dcv.ms/8xxxxx000xx"

    Select Case UCase(Trim(language))

        Case "ENGLISH"
            emailHtml = "<html><body style='font-size:14px;'>" & _
                "Hello " & recipientName & ",<p>" & _
                "I hope you are doing well and thank you for the impact you continue to have as a volunteer mentor. " & _
                "In collaboration with our partner, Technologia Inc., we are introducing our new mentoring style assessment. " & _
                "Discover your mentoring style today by completing your Mentoring Style Assessment and a short survey.<p>" & _
                "These insights will support our Mentoring Team in creating better-aligned matches, combining human expertise with thoughtful tools " & _
                "to foster meaningful and rewarding mentoring relationships.<p>" & _
                "<strong>What's in it for you?</strong><br>" & _
                "&#x2728; Better-aligned matches<br>" & _
                "&#x1F4C8; Committed and engaged entrepreneurs<br>" & _
                "&#x1F4AC; Fulfilling mentoring experiences</p>" & _
                "Most importantly, our Mentoring Team remains at the heart of every match, supporting you and your entrepreneur every step of the way.<p>" & _
                "Please follow the two steps below:<p>" & _
                "<strong>Step 1:</strong> Update your mentor profile (less than 2 minute): <a href='" & surveyLink & "'>HERE</a><br>" & _
                "<strong>Step 2:</strong> Take your Mentoring Style Assessment (~20 minutes total): <a href='" & uniqueLink & "'>HERE</a><p>" & _
                "You'll be redirected to our platform, to complete the assessment. " & _
                "Once completed, you'll receive a personalized report by email from our platform, " & _
                "with insights into your collaboration and communication style to support your mentoring relationships.<p>" & _
                "Thank you for your time and ongoing support! " & _
                "And don't hesitate to reach out if you have any questions regarding your journey as a mentor.<p>" & _
                "Kind Regards," & _
                "</body></html>"

Case "FRENCH"
            emailHtml = "<html><body style='font-family:Aptos, sans-serif; font-size:14px;'>" & _
                "Bonjour " & recipientName & ",<p>" & _
                "J'esp re que vous allez bien et je vous remercie pour l'impact que vous continuez   avoir en tant que mentor.e b n vole. " & _
                "Avec le soutien de notre partenaire, Technologia Inc., nous lan ons un nouvel outil d' valuation du style de mentorat, " & _
                "qui combine intelligence humaine et technologie intelligente pour optimiser le jumelage des mentor.e.s et entrepreneur.e.s " & _
                "selon leurs styles de mentorat et de communication, leurs exp riences et forces en mentorat, " & _
                "afin de favoriser des relations plus suivies et gratifiantes.<p>" & _
                "<strong>Qu'est-ce que cela signifie pour vous ?</strong><br>" & _
                "&#x2728; Des jumelages mieux align s<br>" & _
                "&#x1F4C8; Des entrepreneur.e.s engag .e.s et motiv .e.s<br>" & _
                "&#x1F4AC; Des exp riences de mentorat enrichissantes</p>" & _
                "Le plus important, c'est que notre  quipe de mentorat reste au c ur de chaque jumelage, " & _
                "vous soutenant, vous et l'entrepreneur.e,   chaque  tape du parcours.<p>" & _
                "Merci de suivre les deux  tapes ci-dessous:<p>" & _
                "<strong> tape 1 :</strong> Mettre   jour votre profil de mentor.e (moins de 2 minutes): <a href='" & surveyLink & "'>ICI</a><br>" & _
                "<strong> tape 2 :</strong> Compl ter votre  valuation du style de mentorat (~20 minutes): <a href='" & uniqueLink & "'>ICI</a> (en partenariat avec Technologia)<p>" & _
                "Vous serez dirig .e vers la plateforme Technologia pour compl ter l' valuation. " & _
                "Une fois celle-ci termin e, veuillez surveiller votre bo te courriel car vous recevrez un rapport d taill  " & _
                "provenant de <strong>""Mentoring Platform""</strong>, " & _
                "qui vous permettra d'en apprendre davantage sur votre style de mentorat.<p>" & _
                "Merci pour votre temps et votre soutien continu ! " & _
                "N'h sitez pas   nous contacter si vous avez la moindre question concernant votre parcours en tant que mentor.e.<p>" & _
                "Cordialement," & _
                "</body></html>"


        Case Else
            ' Language not recognized - return empty string, email will be skipped
            emailHtml = ""

    End Select

    BuildEmailBody = emailHtml

End Function


' =============================================================================
' Sends a single email via the provided Outlook application object.
' Parameters:
'   outlookApp   - Active Outlook.Application COM object
'   toAddress    - Recipient email address
'   htmlBody     - Full HTML email body (including optional signature)
'   language     - Used to set the correct subject line
' =============================================================================
Sub DispatchEmail(outlookApp As Object, toAddress As String, htmlBody As String, language As String)

    Dim outlookMail As Object
    Dim subjectLine As String

    ' Set subject line based on language (case-insensitive)
    Select Case UCase(Trim(language))
        Case "ENGLISH"
            subjectLine = "Company name - Your action is needed - Register on the new platform"
        Case "FRENCH"
            subjectLine = "Nom de l'entreprise - Votre action est requise - Inscrivez vous sur notre nouvelle platforme"
        Case Else
            subjectLine = "Company name"
    End Select

    Set outlookMail = outlookApp.CreateItem(0)

    With outlookMail
        .Display                                        ' Required to load the default Outlook signature before overriding
        .SentOnBehalfOfName = "marketing@companyname.ca"
        .To = toAddress
        .Subject = subjectLine
        .htmlBody = htmlBody & .htmlBody                ' Prepend custom body; preserve any Outlook default signature
        .Send
    End With

    Set outlookMail = Nothing

End Sub


' =============================================================================
' Returns TRUE if the input is a valid-looking URL (http, https, or ftp).
' Uses VBScript.RegExp for pattern matching.
' =============================================================================
Function IsValidURL(url As String) As Boolean

    Dim regexEngine As Object
    Set regexEngine = CreateObject("VBScript.RegExp")

    regexEngine.Pattern = "^(https?|ftp)://[^\s/$.?#].[^\s]*$"
    regexEngine.IgnoreCase = True
    regexEngine.Global = True

    IsValidURL = regexEngine.Test(Trim(url))

    Set regexEngine = Nothing

End Function


' =============================================================================
' Returns TRUE if the input matches a standard email address format.
' Uses VBScript.RegExp for pattern matching.
' =============================================================================
Function IsValidEmail(emailAddress As String) As Boolean

    Dim regexEngine As Object
    Set regexEngine = CreateObject("VBScript.RegExp")

    regexEngine.Pattern = "^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
    regexEngine.IgnoreCase = True
    regexEngine.Global = False

    IsValidEmail = regexEngine.Test(Trim(emailAddress))

    Set regexEngine = Nothing

End Function


' =============================================================================
' Returns TRUE if the language value is "English" or "French".
' Comparison is case-insensitive (e.g. "ENGLISH", "french", "French" all pass).
' =============================================================================
Function IsValidLanguage(language As String) As Boolean
    Dim normalized As String
    normalized = UCase(Trim(language))
    IsValidLanguage = (normalized = "ENGLISH" Or normalized = "FRENCH")
End Function



