Private WithEvents Inspectors As Outlook.Inspectors

Private Sub Application_Startup()
    Set Inspectors = Application.Inspectors
End Sub

Private Sub Inspectors_NewInspector(ByVal Inspector As Inspector)
    Dim mail As Outlook.MailItem
    On Error Resume Next
    Set mail = Inspector.CurrentItem
    On Error GoTo 0

    If mail Is Nothing Then Exit Sub
    If mail.Class <> olMail Then Exit Sub

    ' Only act if subject is still empty
    If mail.Subject <> "" Then Exit Sub

    Dim acc As Outlook.Account
    Set acc = mail.SendUsingAccount

    If acc Is Nothing Then Exit Sub

    Select Case LCase(acc.SmtpAddress)
        Case "first@mycompany.de"
            mail.Subject = "mycompany GmbH // THEMA // KD: KDNUMMER // Standort: "
        
        Case "second@mycompany.de"
            mail.Subject = "mycompany GmbH [license no.] // THEMA // Standort: "

        Case "third@mycompany.de"
            mail.Subject = "mycompany GmbH [license no.]  // THEMA // KD: KDNUMMER // Standort: "

        Case "fourth@mycompany.de"
            mail.Subject = "mycompany GmbH [license no.] // THEMA // KD: KDNUMMER // Standort: "
            
    End Select
End Sub

Private Function GetDefaultAccount() As Outlook.Account
    Dim acc As Outlook.Account
    For Each acc In Application.Session.Accounts
        If acc.SmtpAddress <> "" Then
            Set GetDefaultAccount = acc
            Exit Function
        End If
    Next
End Function
