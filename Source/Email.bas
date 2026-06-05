Attribute VB_Name = "Email"
Option Explicit

Public Sub SendSafeEmail(ByVal TempTO As String, ByVal TempCC As String, ByVal TempBCC As String, ByVal TempSubject As String, ByVal TempBody As String, ByVal TempAttachment1 As String, ByVal TempAttachment2 As String, ByVal OpenSendSave As String, SendAsStatements As Boolean)

Dim IsOutlookRunning As Object
Dim OutlookItem As Object
Dim SafeItem As Object
Dim MailItem As Object
Dim DraftsFolder As Object
Dim LoopCount As Long

'IS OUTLOOK RUNNING?
'If DBUser <> "SEJ" Then
'On Error Resume Next
'Set IsOutlookRunning = GetObject(, "Outlook.Application")
'If Err.Number <> 0 Then
'MsgBox "EMAIL ERROR!" & Chr(10) & Chr(10) & "Your email client needs to be running before you can send anything." & Chr(10) & Chr(10) & _
'       "Please start Outlook and try again.", vbExclamation, "Please note...."
'Exit Sub
'End If
'Err.Clear
'End If

On Error GoTo CheckError

Screen.MousePointer = 11
DoEvents

'ATTACHMENT 1 ###############################################################################################################################################################################
LoopCount = 0

If Len(Trim(TempAttachment1)) = 0 Then GoTo ItWasThereButItsNotAnyMore1
IsItThereYet1:

        LoopCount = LoopCount + 1
        If LoopCount >= 5000 Then
        'Sleep (2000)
        Response = MsgBox("EMAIL WARNING!" & Chr(10) & Chr(10) & "There seems to be a problem finding the PDF statement to attach, would you like to retry or cancel printing?" & Chr(10) & Chr(10) & Trim(TempAttachment2), vbQuestion + vbRetryCancel, "Please note....")
            If Response = vbCancel Then
            Screen.MousePointer = 1
            DoEvents
            Exit Sub
            Else
                LoopCount = 0
            End If
        End If

Sleep (1000)

If Dir(Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\" & TempAttachment1 & ".pdf") <> "" Then
TempAttachment1 = Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\" & TempAttachment1 & ".pdf"
'If Len(Dir("i:\Terms & Conditions.pdf")) <> 0 Then TempAttachment2 = "i:\Terms & Conditions.pdf"
DoEvents
GoTo ItWasThereButItsNotAnyMore1
Else
    DoEvents
    GoTo IsItThereYet1
End If
ItWasThereButItsNotAnyMore1:

'ATTACHMENT 2 ###############################################################################################################################################################################
LoopCount = 0

If Len(Trim(TempAttachment2)) = 0 Then GoTo ItWasThereButItsNotAnyMore2
IsItThereYet2:

        LoopCount = LoopCount + 1
        If LoopCount >= 1000 Then
        'Sleep (2000)
        Response = MsgBox("EMAIL WARNING!" & Chr(10) & Chr(10) & "There seems to be a problem finding the PDF remittance to attach, would you like to retry or cancel printing?" & Chr(10) & Chr(10) & Trim(TempAttachment2), vbQuestion + vbRetryCancel, "Please note....")
            If Response = vbCancel Then
            Screen.MousePointer = 1
            DoEvents
            Exit Sub
            Else
                LoopCount = 0
            End If
        End If

Sleep (1000)

If Dir(Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\" & TempAttachment2 & ".pdf") <> "" Then
TempAttachment2 = Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\" & TempAttachment2 & ".pdf"

'REMITTANCE IS NOT EXCLUDED FROM THE EMAIL
'TempAttachment2 = Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\" & TempAttachment2 & ".pdf"
'If Len(Dir("i:\Terms & Conditions.pdf")) <> 0 Then TempAttachment2 = "i:\Terms & Conditions.pdf"

DoEvents
GoTo ItWasThereButItsNotAnyMore2
Else
    DoEvents
    GoTo IsItThereYet2
End If
ItWasThereButItsNotAnyMore2:

'debug.print TempBody
'TempBody = TempBody

Set OutlookItem = CreateObject("Outlook.Application")

Set DraftsFolder = OutlookItem.Session.GetDefaultFolder(16)
Set MailItem = DraftsFolder.Items.Add
Set SafeItem = MailItem
'Set SafeItem = CreateObject("Redemption.SafeMailItem")
'SafeItem.Item = MailItem

If UCase(Trim(DBUser)) = "LYM" Then
SafeItem.To = "lornemulley@taylor.maxwell.co.uk"
SafeItem.CC = TempCC
SafeItem.BCC = TempBCC
Else
    SafeItem.To = TempTO
    SafeItem.CC = TempCC
    SafeItem.BCC = TempBCC
End If
SafeItem.Subject = TempSubject

'CAN WE SEND FROM THIS EMAIL ADDRESS?
If SendAsStatements = True Then SafeItem.SentOnBehalfOfName = "statements@taylor.maxwell.co.uk"

If Len(Trim(TempAttachment1)) > 0 Then MailItem.Attachments.Add (TempAttachment1)

'REMITTANCE IS NOW REMOVED FROM THE EMAIL
'If Len(Trim(TempAttachment2)) > 0 Then MailItem.Attachments.Add (TempAttachment2)

MailItem.HTMLBody = TempBody
'SafeItem.HTMLBody = TempBody

Select Case UCase(Trim(OpenSendSave))
    Case "OPEN"
        MailItem.Display
    Case "SEND"
        MailItem.send
    Case "SAVE"
        MailItem.Save
    Case Else
        MailItem.Open
End Select

'DELETE THE PDF
If Len(Trim(TempAttachment1)) > 0 Then Kill TempAttachment1 '(Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\Testing.pdf")


'REMITTANCE IS NOW REMOVED FROM THE EMAIL
If Len(Trim(TempAttachment2)) > 0 Then Kill TempAttachment2

DoEvents

Screen.MousePointer = 1
DoEvents

Exit Sub

CheckError:

MsgBox ERR & " - " & ERR.Description

End Sub

Public Sub SetPrinterToBullzip()
On Error GoTo CheckError

Dim x As Printer

Screen.MousePointer = 11
DoEvents

For Each x In Printers
If UCase(Trim(x.DeviceName)) = "BULLZIP PDF PRINTER" Then
Set Printer = x
GoTo foundprinter
End If
Next
Screen.MousePointer = 1
DoEvents
MsgBox "EMAIL ERROR" & Chr(10) & Chr(10) & "You are unable to email from invoicing at this time, please contact IT.", vbExclamation, "Please note...."
Exit Sub
foundprinter:
  
Screen.MousePointer = 1
DoEvents

Exit Sub

CheckError:
MsgBox ERR & " - " & ERR.Description

End Sub

Public Sub SetupBullzip(ByVal TempFilePath As String, ByVal TempFileName As String)

On Error GoTo ErrorTrap

Dim PDFFilePath As String
Dim PDFFileName As String

If UCase(Trim(Printer.DeviceName)) = "BULLZIP PDF PRINTER" Then
Dim myobject As New Bullzip.PDFPrinterSettings
    If TempFilePath = "" Then
    PDFFilePath = Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\"
    Else
        PDFFilePath = TempFilePath
    End If
PDFFileName = TempFileName
If LCase(Right(PDFFileName, 4)) <> ".pdf" Then PDFFileName = PDFFileName & ".pdf"
myobject.SetValue "output", PDFFilePath & PDFFileName

        GlobalFilePath = PDFFilePath
        GlobalFileName = PDFFileName

myobject.SetValue "showpdf", "no"
myobject.SetValue "confirmoverwrite", "no"
myobject.SetValue "showsaveas", "never"
myobject.SetValue "showsettings", "never"
myobject.SetValue "showprogress", "no"
myobject.SetValue "showprogressfinished", "no"
myobject.SetValue "openfolder", "no"
myobject.WriteSettings (True)
DoEvents
End If

Exit Sub
ErrorTrap:
If ERR.Number = "440" Then
    Resume
Else
    MsgBox ERR.Description, vbOKOnly, ERR.Number
End If
End Sub

Public Sub SetPaperPrinter(ByVal TempPrinter As String)
On Error GoTo CheckError

Dim x As Printer

Screen.MousePointer = 11
DoEvents

For Each x In Printers
If x.DeviceName = TempPrinter Then
Set Printer = x
GoTo foundprinter
End If
Next
Screen.MousePointer = 1
DoEvents
MsgBox "EMAIL ERROR" & Chr(10) & Chr(10) & "You are unable to email from SOP at this time, please contact IT.", vbExclamation, "Please note...."
Exit Sub
foundprinter:
  
Screen.MousePointer = 1
DoEvents

Exit Sub

CheckError:
MsgBox ERR & " - " & ERR.Description

End Sub

Public Function GetEmailAddress(ByVal TempCustomer As String, ByVal TempType As Integer) As String

Dim rsEmailAddress As ADODB.Recordset
Dim SQL As String

Set rsEmailAddress = New ADODB.Recordset
Set rsEmailAddress.ActiveConnection = TMBConnection
rsEmailAddress.CursorLocation = adUseClient
SQL = "SELECT Email_Recipient FROM RM00106"
SQL = SQL & " WHERE CUSTNMBR = '" & TempCustomer & "'"
SQL = SQL & " AND Email_Type = " & TempType
SQL = SQL & " AND Email_Recipient LIKE '%@%'"
SQL = SQL & " ORDER BY CUSTNMBR"
rsEmailAddress.Open SQL, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText

GetEmailAddress = ""

Do While Not rsEmailAddress.EOF
    If Trim(llun(GetEmailAddress)) = "" Then
    GetEmailAddress = Trim(llun(rsEmailAddress!Email_Recipient))
    Else
        GetEmailAddress = GetEmailAddress & "; " & Trim(llun(rsEmailAddress!Email_Recipient))
    End If
rsEmailAddress.MoveNext
Loop

rsEmailAddress.Close

End Function

Public Function GetEmailAddressV(ByVal TempCustomer As String, ByVal TempType As Integer) As String

Dim rsEmailAddress As ADODB.Recordset
Dim SQL As String

Set rsEmailAddress = New ADODB.Recordset
Set rsEmailAddress.ActiveConnection = TMVConnection
rsEmailAddress.CursorLocation = adUseClient
SQL = "SELECT Email_Recipient FROM RM00106"
SQL = SQL & " WHERE CUSTNMBR = '" & TempCustomer & "'"
SQL = SQL & " AND Email_Type = " & TempType
SQL = SQL & " AND Email_Recipient LIKE '%@%'"
SQL = SQL & " ORDER BY CUSTNMBR"
rsEmailAddress.Open SQL, gstrTMVConnection, adOpenStatic, adLockReadOnly, adCmdText

GetEmailAddressV = ""

Do While Not rsEmailAddress.EOF
    If Trim(llun(GetEmailAddressV)) = "" Then
    GetEmailAddressV = Trim(llun(rsEmailAddress!Email_Recipient))
    Else
        GetEmailAddressV = GetEmailAddressV & "; " & Trim(llun(rsEmailAddress!Email_Recipient))
    End If
rsEmailAddress.MoveNext
Loop

rsEmailAddress.Close

End Function

Public Function GetUserEmail() As String

Dim rsEmailAddress As ADODB.Recordset
Dim SQL As String

Set rsEmailAddress = New ADODB.Recordset
Set rsEmailAddress.ActiveConnection = TMBConnection
rsEmailAddress.CursorLocation = adUseClient
SQL = "SELECT COUNTRY FROM RM00301"
SQL = SQL & " WHERE SLPRSNID = '" & DBUser & "'"
rsEmailAddress.Open SQL, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText

GetUserEmail = ""

Do While Not rsEmailAddress.EOF
    If Trim(llun(GetUserEmail)) = "" Then
    GetUserEmail = Trim(llun(rsEmailAddress!country))
    Else
        GetUserEmail = GetUserEmail & "; " & Trim(llun(rsEmailAddress!country))
    End If
rsEmailAddress.MoveNext
Loop

rsEmailAddress.Close
DoEvents

End Function

Public Function EmailPerInvoice(customer As String)

'"BALFOU0001" removed as now EDI customer

'###################################################################################
Dim rsRM00101 As ADODB.Recordset

EmailPerInvoice = False

Set rsRM00101 = New ADODB.Recordset
Set rsRM00101.ActiveConnection = TMBConnection
rsRM00101.CursorLocation = adUseClient
qsql = "SELECT CPRCSTNM FROM RM00101 "
qsql = qsql & " WHERE CUSTNMBR = '" & customer & "'"
qsql = qsql & " ORDER BY CUSTNMBR "
rsRM00101.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

If rsRM00101.BOF And rsRM00101.EOF Then Exit Function

Select Case Trim(rsRM00101!CPRCSTNM)
    Case "BAMGRO0001", "CALAGR0001", "JEWSON0001", "ORBITH0001", "DURKAN0101", "GLEESO0001", "SEDDON0501", "LAWTEC0001", "GALLIF0101", "STEDWA0001", "BERKEL0101", "METALT0001", "BOUYGU0001", "BEARDE0001", "COCKGA0001", "LEEMAR0001", "BULLOC0101", "HUWSGR0001"
        EmailPerInvoice = True
        Exit Function
End Select

'###################################################################################

Dim rsCustGroups As ADODB.Recordset

Set rsCustGroups = New ADODB.Recordset
Set rsCustGroups.ActiveConnection = TMBInvConnection
rsCustGroups.CursorLocation = adUseClient
qsql = "SELECT GROUPNMBR FROM customer_groups "
qsql = qsql & " WHERE CUSTNMBR = '" & customer & "'"
qsql = qsql & " ORDER BY CUSTNMBR "
rsCustGroups.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

If rsCustGroups.BOF And rsCustGroups.EOF Then Exit Function

Select Case Trim(rsCustGroups!GROUPNMBR)
    Case "MIDASG9999"
        EmailPerInvoice = True
        Exit Function
End Select
'###################################################################################

End Function

Public Sub SendCDOEmail(ByVal TempTO As String, ByVal TempCC As String, ByVal TempBCC As String, ByVal TempSubject As String, ByVal TempBody As String, ByVal TempAttachment1 As String, ByVal TempAttachment2 As String, ByVal TempAttachment3 As String)

On Error GoTo CheckError

Dim TempFrom As String

'If Command <> "AUTO_WKYANTINC" Then TempFrom = GetEmailAddresses(DBUser)
'DoEvents

If TempFrom = "" Then
    If Command = "AUTO_WKYANTINC" Then
    TempFrom = "hub@taylor.maxwell.co.uk"
    Else
        MsgBox "EMAIL ADDRESS ERROR!" * Chr(10) & Chr(10) & "Unable to find an email address for " & DBUser & ", please email it@brickabilitygroupplc.com.", vbCritical, "Please note...."
        Exit Sub
    End If
Else
    'BCC to the sender for their records
    'TempBCC = TempFrom
End If

If Trim(TempTO) = "" Then
TempTO = InputBox("Please enter the email address to send this email to.", "Please note....", "")
    If Trim(TempTO) = "" Then
    MsgBox "No email address entered!!", vbCritical
    Exit Sub
    'Else
    '    TempTO = Trim(frmQuotes.txtContactName) & " <" & Trim(TempTO) & ">"
    End If
End If

If Trim(TempBody) = "" Then
'TempBody = InputBox("Please enter any message you would like to go into the body of the email.", "Please note....", "")
    'If Trim(TempBody) = "" Then
    'Exit Sub
    'Else
    '    TempTO = Trim(frmQuotes.txtContactName) & " <" & Trim(TempTO) & ">"
    'End If
End If

Dim cdoConfig As Object 'Configuration file
Dim ObjSendMail As Object 'Message

Set cdoConfig = CreateObject("CDO.Configuration")

'This section provides the configuration information for the remote SMTP server.
cdoConfig.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
cdoConfig.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = "smtp.office365.com" '"pod51049.outlook.com"
cdoConfig.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpconnectiontimeout") = 90
cdoConfig.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = 25 '587
cdoConfig.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 1
cdoConfig.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendusername") = "it@brickabilitygroupplc.com" '"helpdesk@taylor.maxwell.co.uk"
cdoConfig.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendpassword") = "Dyrham_20"
cdoConfig.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = True
cdoConfig.Fields.Update

'New message
Set ObjSendMail = CreateObject("CDO.Message")
Set ObjSendMail.Configuration = cdoConfig
DoEvents

'Message details
ObjSendMail.To = TempTO
ObjSendMail.CC = TempCC
ObjSendMail.BCC = TempBCC
ObjSendMail.From = TempFrom
ObjSendMail.Subject = TempSubject
ObjSendMail.TextBody = TempBody
If TempAttachment1 <> "" Then ObjSendMail.AddAttachment TempAttachment1
If TempAttachment2 <> "" Then ObjSendMail.AddAttachment TempAttachment2
If TempAttachment3 <> "" Then ObjSendMail.AddAttachment TempAttachment3
'ObjSendMail.HTMLBody = tempBody
DoEvents

ObjSendMail.send
DoEvents

Exit Sub

CheckError:

If Left(ERR.Description, 79) = "The process cannot access the file because it is being used by another process." Then
ERR.Clear
Resume
Else
    If Trim(ERR.Number) = "-2147220973" Then ' Can't connect to mail server
    MsgBox "Message failed to send" & vbNewLine & "Trying to re-send....", vbOKOnly Or vbExclamation, "Please note...."
    ERR.Clear
    Resume
    Else
        If Trim(ERR.Number) = "-2147220975" Then ' Can't connect to mail server
        MsgBox "Message failed to send" & vbNewLine & "Trying to re-send....", vbOKOnly Or vbExclamation, "Please note...."
        ERR.Clear
        Resume
        Else
            MsgBox "CDO error " & ERR.Number & vbNewLine & ERR.Description, vbOKOnly Or vbExclamation, "Please note...."
        End If
    End If
End If

End Sub
