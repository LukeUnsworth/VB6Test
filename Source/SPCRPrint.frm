VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form SPCRPrint 
   Caption         =   "Print SP Credit Notes"
   ClientHeight    =   7410
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4995
   Icon            =   "SPCRPrint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7410
   ScaleWidth      =   4995
   StartUpPosition =   1  'CenterOwner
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
   Begin MSFlexGridLib.MSFlexGrid Grid 
      Height          =   5745
      Left            =   120
      TabIndex        =   4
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
   Begin VB.Label Label1 
      Caption         =   "Print Credit From Batch:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   3015
   End
End
Attribute VB_Name = "SPCRPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload SPCRPrint
End Sub

Private Sub btnPrint_Click()

Dim firstCredit As Boolean

Dim print_another As Boolean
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

is_CopyInvoice = False

' initialise credit note
Printer.Orientation = vbPRORPortrait

' Populate rsSiHead with selected credit notes

Call getCreditNotesForBatch(cmblive)

rsSiHead.MoveLast
rsSiHead.MoveFirst
firstCredit = True

Do While Not rsSiHead.EOF

    If firstCredit Then
      firstCredit = False
    Else
      Printer.NewPage
    End If
    
    Call getCreditNoteDetailLines(rsSiHead!TMInvoiceNo)
    If Not OK Then
        MsgBox "Printing aborted", , "Problem with detail lines"
        Exit Sub
    End If
    rsSiDet.MoveLast
    rsSiDet.MoveFirst
 
    'THIS WILL EVENTUALLY BE REPLACED WITH PDF/EMAIL AUTOMATION
    Select Case UCase(Trim(llun(rsSiHead!customer)))
        Case "JESSEL0037"
            MsgBox "EMAIL REQUIRED!" & Chr(10) & Chr(10) & "Credit note " & Trim(llun(rsSiHead!TMInvoiceNo)) & " for Jessella Ltd (JESSEL0037) needs to be emailed instead of posted." & Chr(10) & Chr(10) & "Please print it to PDF so this can be done!", vbExclamation, "Please note...."
        Case "SAFRAN0037"
            MsgBox "EMAIL REQUIRED!" & Chr(10) & Chr(10) & "Credit note " & Trim(llun(rsSiHead!TMInvoiceNo)) & " for Safran Homes Ltd (SAFRAN0037) needs to be emailed instead of posted." & Chr(10) & Chr(10) & "Please print it to PDF so this can be done!", vbExclamation, "Please note...."
        Case "STRATT0037"
            MsgBox "EMAIL REQUIRED!" & Chr(10) & Chr(10) & "Credit note " & Trim(llun(rsSiHead!TMInvoiceNo)) & " for Stratton & Hesler Ltd (STRATT0037) needs to be emailed instead of posted." & Chr(10) & Chr(10) & "Please print it to PDF so this can be done!", vbExclamation, "Please note...."
    End Select
 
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
        If firstCredit Then
        firstCredit = False
        Else
            Printer.NewPage
        End If
        DoEvents
        CreditPrint (Trim(rsSiHead!TMInvoiceNo))
        DoEvents
    End If
    '***************************************************************************************************************************************************************
 
    'CreditPrint (Trim(rsSiHead!TMInvoiceNo))
    
    rsSiHead.MoveNext
Loop

TSQL = "UPDATE dbo_spCRbatches SET bchprinted=1 WHERE bchnum='" + Trim(cmblive) + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Printer.EndDoc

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
    'Call SetupBullzip("", "Credit(s) " & Format(Now, "DD-MM-YYYY"))
    Call SetupBullzip("", "Credit(s)  " & Grid.TextMatrix(0, 1) & " " & Format(Now, "DD-MM-YYYY"))
    DoEvents
End If

StoreEmail = Grid.TextMatrix(0, 2)
WhichRow = 0
PageNo = 0

'**** HTML EMAIL FORMATTING ****
TempBody = "<link href='\\tmavdfslgx.file.core.windows.net\tmfileshares\Logos\Email.css' rel='stylesheet' type='text/css' /> <p> Dear Valued Customer, <br> <br> Please find attached your latest credit note(s) that have been posted to your account. </p>"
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
    Call SendSafeEmail(StoreEmail, "creditcontrol@taylor.maxwell.co.uk", StoreAnotherEmail, "Taylor Maxwell Credit Note(s)", TempBody, "Credit(s)  " & Grid.TextMatrix(WhichRow - 1, 1) & " " & Format(Now, "DD-MM-YYYY"), "", "SAVE", False)
    DoEvents
    GoTo GridLoopEnd
End If

'If it's still on the same customer then keep adding to the PDF.
If Grid.TextMatrix(WhichRow, 2) = StoreEmail Then
    PageNo = PageNo + 1
    Call GetCredits(Grid.TextMatrix(WhichRow, 0))
    DoEvents
    
    If PageNo > 1 Then Printer.NewPage
    
    Call CreditPrint(Grid.TextMatrix(WhichRow, 0))
    DoEvents
    StoreEmail = Grid.TextMatrix(WhichRow, 2)
    If EmailPerInvoice(Grid.TextMatrix(WhichRow, 1)) Then
        WhichRow = WhichRow + 1
    Else
        WhichRow = WhichRow + 1
        GoTo GridLoop
    End If
End If

'When the customer changes send the email.
Printer.EndDoc
PageNo = 0

If UCase(Trim(llun(rsCustomer!CPRCSTNM))) = "MIDASC0001" Then
Call SendSafeEmail(StoreEmail, "creditcontrol@taylor.maxwell.co.uk", StoreAnotherEmail, "Taylor Maxwell Credit Note(s)", TempBody, "Credit(s)  " & Grid.TextMatrix(WhichRow - 1, 1) & " " & Format(Now, "DD-MM-YYYY"), "", "SAVE", False)
Else
    Call SendSafeEmail(StoreEmail, "creditcontrol@taylor.maxwell.co.uk", StoreAnotherEmail, "Taylor Maxwell Credit Note(s)", TempBody, "Credit(s)  " & Grid.TextMatrix(WhichRow - 1, 1) & " " & Format(Now, "DD-MM-YYYY"), "", "SAVE", False)
End If
DoEvents
'Call SetupBullzip("", "Credit(s) " & Format(Now, "DD-MM-YYYY"))
Call SetupBullzip("", "Credit(s)  " & Grid.TextMatrix(WhichRow, 1) & " " & Format(Now, "DD-MM-YYYY"))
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
MsgBox "EMAIL CREDIT NOTES!" & Chr(10) & Chr(10) & "The following credit notes are ready to email to the customer(s), they have been saved in your Outlook drafts folder until you are ready to do so." & Chr(10) & StoreInvoiceList
StoreInvoiceList = ""
End If

CheckEmailList = ""
DoEvents
'*******************************************************************************************************************************************************************

SetPrintFlag:

Screen.MousePointer = 1
DoEvents

Unload SPCRPrint

End Sub

Private Sub Form_Load()
qsql = "SELECT bchnum from dbo_spCRbatches WHERE bchprinted=0 ORDER BY bchdate desc"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSPBatches.BOF = False And rsSPBatches.EOF = False Then
    rsSPBatches.MoveFirst
    Do While Not rsSPBatches.EOF
        If Mid(rsSPBatches!bchnum, 4, 2) = gstrBranchNumber Then
            cmblive.AddItem rsSPBatches!bchnum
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

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSiHead = Nothing
Set rsSiDet = Nothing
Set rsSPBatches = Nothing
End Sub
