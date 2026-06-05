VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form SPInvPrint 
   Caption         =   "Print SP Invoices"
   ClientHeight    =   7410
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4995
   Icon            =   "SPInvPrint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7410
   ScaleWidth      =   4995
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   255
      Left            =   360
      TabIndex        =   6
      Top             =   960
      Visible         =   0   'False
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid Grid 
      Height          =   5745
      Left            =   120
      TabIndex        =   5
      Top             =   1560
      Width           =   4785
      _ExtentX        =   8440
      _ExtentY        =   10134
      _Version        =   393216
      Rows            =   0
      Cols            =   3
      FixedRows       =   0
      FixedCols       =   0
   End
   Begin VB.CheckBox chksingleShot 
      Alignment       =   1  'Right Justify
      Caption         =   "Single Shot Invoices:"
      Height          =   255
      Left            =   90
      TabIndex        =   4
      Top             =   510
      Width           =   2160
   End
   Begin VB.ComboBox cmblive 
      Height          =   315
      Left            =   2085
      TabIndex        =   3
      Top             =   120
      Width           =   2805
   End
   Begin VB.CommandButton btnPrint 
      Caption         =   "&Print"
      Height          =   315
      Left            =   2085
      TabIndex        =   1
      Top             =   840
      Width           =   1335
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   3525
      TabIndex        =   2
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Print Invoices From Batch:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   3015
   End
End
Attribute VB_Name = "SPInvPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload SPInvPrint
End Sub

Private Sub btnPrint_Click()

Dim print_another As Boolean
Dim firstinvoice As Boolean
Dim PrinterSelected As Boolean
Dim StorePaperPrinter As String
Dim StoreCustomer As String
Dim StoreEmail As String
Dim StoreInvoice As String
Dim StoreInvoiceList As String
Dim CheckEmailList As String
Dim WhichRow As Long
Dim TempBody As String
Dim StoreAnotherEmail As String

print_another = True
is_CopyInvoice = False
PrinterSelected = False
StorePaperPrinter = ""
StoreCustomer = ""
StoreEmail = ""
StoreInvoiceList = ""

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

StorePaperPrinter = Printer.DeviceName

CheckEmailList = ""

Screen.MousePointer = 11
DoEvents

'Initialise Invoice
Printer.Orientation = vbPRORPortrait

'Populate rsSiHead with all invoices in the batch
Call getInvoicesForBatch(cmblive)
If OK Then
Else
    GoTo SetPrintFlag
End If

rsSiHead.MoveLast
rsSiHead.MoveFirst
firstinvoice = True

StoreCustomer = ""
Grid.Clear
Grid.Rows = 0

Do While Not rsSiHead.EOF

Call getCustomer(Trim(rsSiHead!customer))
If UCase(Trim(llun(rsCustomer!BANKNAME))) = "EDI" Then
GoTo SkipEDIInvoice
End If


    'EMAIL *********************************************************************************************************************************************************
    StoreEmail = ""
    DoEvents
    
    StoreEmail = Trim(GetEmailAddress(Trim(rsSiHead!customer), 2))
    DoEvents
    
    If StoreEmail <> "" And InStr(1, StoreEmail, "@") <> 0 Then
        Grid.AddItem Trim(rsSiHead!TMInvoiceNo) & Chr(9) & Trim(rsSiHead!customer) & Chr(9) & StoreEmail
        StoreInvoiceList = StoreInvoiceList & Chr(10) & Trim(rsSiHead!TMInvoiceNo) & " (" & Trim(rsSiHead!customer) & ") - " & Trim(StoreEmail)
        DoEvents
    Else
        If firstinvoice Then
            firstinvoice = False
        Else
            Printer.NewPage
        End If
        DoEvents
        Call InvoicePrint(Trim(rsSiHead!TMInvoiceNo), chksingleShot.value, print_another)
        DoEvents
    End If
    '***************************************************************************************************************************************************************
    
    'Call InvoicePrint(Trim(rsSiHead!TMInvoiceNo), chksingleShot.value, print_another)
    'DoEvents 'Make sure all printing & processing complete before we process another
SkipEDIInvoice:
rsSiHead.MoveNext
Loop

Printer.EndDoc
Sleep (3000)

'EMAIL *************************************************************************************************************************************************************
'If the grid has no rows then no need to email
If Grid.Rows = 0 Then
GoTo SetPrintFlag
Else
    'Sort the grid by email address
    Grid.Col = 2
    Grid.Sort = 5 'flexSortStringNoCaseAsending
    DoEvents
    'Set the printer to Bullzip.
    Call SetPrinterToBullzip
    DoEvents
    'Set up Bullzip so it doesn't come up onscreen.
    Call SetupBullzip("", "Invoice(s) " & Format(Now, "DD-MM-YYYY"))
    DoEvents
End If

StoreEmail = Grid.TextMatrix(0, 2)
WhichRow = 0
PageNo = 0

'**** HTML EMAIL FORMATTING ****
TempBody = "<link href='\\tmavdfslgx.file.core.windows.net\tmfileshares\Logos\Email.css' rel='stylesheet' type='text/css' /> <p> Dear Valued Customer, <br> <br> Please find attached your latest invoice(s) that have been posted to your account. <br> <br> Please note our updated bank details on the attached invoice/statements.</p>"
'TempBody = "<link href='\\192.168.10.5\Intranet\Logos\Email.css' rel='stylesheet' type='text/css' /> <p> Dear Valued Customer, <br> <br> Please find attached your latest invoice(s) that have been posted to your account. <br> <br> <br> </p>"
'TempBody = TempBody & "<p> Kind Regards, <br> <br> <strong>" & UserFullName & " </strong> <br> <br> <img src= 'www.taylormaxwell.co.uk/banners/EmailSignature.gif'> <br> <br> <strong> T\ </strong> 0117 9737888 <br> <strong> F\ </strong> 0117 9466039 </p>"
'TempBody = TempBody & "<p> Kind Regards, <br> <br> <strong>" & UserFullName & " </strong> <br> <br> <img src= '\\192.168.10.5\Intranet\Logos\Email Signature.gif'> <br> <br> <strong> T\ </strong> 0117 9737888 <br> <strong> F\ </strong> 0117 9466039 </p>"
DoEvents

If gstrBranchNumber = "30" Then
    StoreAnotherEmail = "jeannettelooker@taylor.maxwell.co.uk"
Else
    StoreAnotherEmail = ""
End If
DoEvents

GridLoop:

'If it's the last row then send the last email.
If WhichRow = Grid.Rows Then
    Printer.EndDoc
    'Call SetupBullzip("", "Invoice(s) " & Format(Now, "DD-MM-YYYY"))
    'DoEvents
    'Call SendSafeEmail("simonjanes@taylor.maxwell.co.uk", "", "", "Taylor Maxwell Invoice(s)", StoreEmail, "Invoice(s) " & Format(Now, "DD-MM-YYYY"), "", "SEND")
    Call SendSafeEmail(StoreEmail, "", StoreAnotherEmail, "Taylor Maxwell Invoice(s)", TempBody, "Invoice(s) " & Format(Now, "DD-MM-YYYY"), "", "SAVE", False)
    DoEvents
    GoTo GridLoopEnd
End If

'If it's still on the same customer then keep adding to the PDF.
If Grid.TextMatrix(WhichRow, 2) = StoreEmail Then
    PageNo = PageNo + 1
    Call GetInvoices(Grid.TextMatrix(WhichRow, 0))
    DoEvents
    
    If PageNo > 1 Then Printer.NewPage
    
    'debug.print Printer.DeviceName
    
    Call InvoicePrint(Grid.TextMatrix(WhichRow, 0), chksingleShot.value, print_another)
    DoEvents
    StoreEmail = Grid.TextMatrix(WhichRow, 2)
    If EmailPerInvoice(Grid.TextMatrix(WhichRow, 1)) Then
        WhichRow = WhichRow + 1
    Else
        WhichRow = WhichRow + 1
        GoTo GridLoop
    End If
'Else
'    'When the customer changes send the email.
'    Printer.EndDoc
'    PageNo = 0
'    'Call SendSafeEmail("simonjanes@taylor.maxwell.co.uk", "", "", "Taylor Maxwell Invoice(s)", StoreEmail, "Invoice(s) " & Format(Now, "DD-MM-YYYY"), "", "SEND")
'    Call SendSafeEmail(StoreEmail, "", StoreAnotherEmail, "Taylor Maxwell Invoice(s)", TempBody, "Invoice(s) " & Format(Now, "DD-MM-YYYY"), "", "SAVE", False)
'    DoEvents
'    Call SetupBullzip("", "Invoice(s) " & Format(Now, "DD-MM-YYYY"))
'    DoEvents
'    StoreEmail = Grid.TextMatrix(WhichRow, 2)
End If

'When the customer changes send the email.
Printer.EndDoc
PageNo = 0

'Check if one email per invoice
Select Case UCase(Trim(llun(rsCustomer!CPRCSTNM)))
    Case "MIDSAC0001", "ORBITH0001", "ASDBUI0001"
        Call SendSafeEmail(StoreEmail, "", StoreAnotherEmail, "Invoice", TempBody, "Invoice(s) " & Format(Now, "DD-MM-YYYY"), "", "SAVE", False)
    Case Else
        'Call SendSafeEmail("simonjanes@taylor.maxwell.co.uk", "", "", "Taylor Maxwell Invoice(s)", StoreEmail, "Invoice(s) " & Format(Now, "DD-MM-YYYY"), "", "SEND")
        Call SendSafeEmail(StoreEmail, "", StoreAnotherEmail, "Taylor Maxwell Invoice(s)", TempBody, "Invoice(s) " & Format(Now, "DD-MM-YYYY"), "", "SAVE", False)
End Select
DoEvents
Call SetupBullzip("", "Invoice(s) " & Format(Now, "DD-MM-YYYY"))
DoEvents
If WhichRow < Grid.Rows Then
    StoreEmail = Grid.TextMatrix(WhichRow, 2)
Else
    GoTo GridLoopEnd
End If

GoTo GridLoop
GridLoopEnd:

'Set the printer back whatever it was before the emailing started.
If Printer.DeviceName <> StorePaperPrinter Then
    Call SetPaperPrinter(StorePaperPrinter)
    DoEvents
End If

'Notify the user that there emails to be sent from their drafts folder.
If Len(Trim(StoreInvoiceList)) > 0 Then
MsgBox "EMAIL INVOICES!" & Chr(10) & Chr(10) & "The following invoices are ready to email to the customer(s), they have been saved in your Outlook drafts folder until you are ready to do so." & Chr(10) & StoreInvoiceList
StoreInvoiceList = ""
End If

CheckEmailList = ""
DoEvents
'*******************************************************************************************************************************************************************

SetPrintFlag:

TSQL = "UPDATE dbo_spbatches SET printed=1 WHERE spbatchno='" + Trim(cmblive) + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Screen.MousePointer = 1
DoEvents

If DBUser <> "SEJ" Then
Unload Me
End If

End Sub

Private Sub Command1_Click()
Dim rsTempInv As adodb.Recordset
Dim customer As String
Dim CustomerName As String
Dim firstinvoice As Boolean

Set rsTempInv = New adodb.Recordset
Set rsTempInv.ActiveConnection = TMBInvConnection
rsTempInv.CursorLocation = adUseClient
qsql = "SELECT Customer, TMInvoiceNo "
qsql = qsql & "FROM sihead "
qsql = qsql & "WHERE CreatdDt >= '10/11/2018' "
qsql = qsql & "AND Printed = 0 "
qsql = qsql & "ORDER BY Customer, TMInvoiceNo "
'MsgBox qsql

rsTempInv.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

Grid.Clear
Grid.Rows = 0
customer = ""

'Populate grid with all invoices that aren't EDI customers
With rsTempInv
    Do Until .EOF
        Call getCustomer(Trim(!customer))
        If UCase(Trim(llun(rsCustomer!BANKNAME))) = "EDI" Then
            GoTo SkipInvoice
        End If
        Grid.Rows = Grid.Rows + 1
        Grid.Row = Grid.Rows - 1
        Grid.TextMatrix(Grid.Row, 0) = Trim(!customer)
        Grid.TextMatrix(Grid.Row, 1) = Trim(!TMInvoiceNo)
        Grid.TextMatrix(Grid.Row, 2) = Trim(rsCustomer!custname)
SkipInvoice:
        .MoveNext
    Loop
End With

    
'Group all the customers invoices into one PDF file for each customer code
For i = 0 To Grid.Rows - 1
    'Check 1st record
    If customer = "" Then
        customer = Grid.TextMatrix(i, 0)
        CustomerName = Grid.TextMatrix(i, 2)
        'Set the printer to Bullzip.
        Call SetPrinterToBullzip
        DoEvents
        'Set up Bullzip so it doesn't come up onscreen.
        Call SetupBullzip("C:\Users\CIM\Desktop\InvReprint\", customer & CustomerName)
        DoEvents
        Sleep (10)
        firstinvoice = True
    End If
    'If customer has changed then print the PDF ready for next customer
    If customer <> Grid.TextMatrix(i, 0) Then
        Printer.EndDoc
        customer = Grid.TextMatrix(i, 0)
        CustomerName = Grid.TextMatrix(i, 2)
        'Set the printer to Bullzip.
        Call SetPrinterToBullzip
        DoEvents
        'Set up Bullzip so it doesn't come up onscreen.
        Call SetupBullzip("C:\Users\CIM\Desktop\InvReprint\", customer & CustomerName)
        DoEvents
        Sleep (10)
        firstinvoice = True
    End If
    If firstinvoice Then
        firstinvoice = False
    Else
        Printer.NewPage
    End If
    Call getSiHead(Grid.TextMatrix(i, 1))
    Call InvoicePrint(Grid.TextMatrix(i, 1), False, True)
Next i
    
MsgBox "DONE"

End Sub

Private Sub Form_Load()
qsql = "SELECT spbatchno from dbo_spbatches WHERE printed=0 ORDER BY batchdate desc"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSPBatches.BOF = False And rsSPBatches.EOF = False Then
    rsSPBatches.MoveFirst
    Do While Not rsSPBatches.EOF
        If Mid(rsSPBatches!spbatchno, 4, 2) = gstrBranchNumber Then
            cmblive.AddItem rsSPBatches!spbatchno
        End If
        rsSPBatches.MoveNext
    Loop
End If

If DBUser = "SEJ" Or DBUser = "CIM" Then
Me.Height = 7875
Else
    Me.Height = 1755
End If
DoEvents

'Original_Invoices = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSiHead = Nothing
Set rsSiDet = Nothing
Set rsSPBatches = Nothing
Screen.MousePointer = vbNormal
End Sub
