VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form BPEDIInbox 
   Appearance      =   0  'Flat
   Caption         =   "EDI Inbox"
   ClientHeight    =   10530
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   15090
   Icon            =   "BPEDIFailures.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   10530
   ScaleWidth      =   15090
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtUpdateRow 
      Height          =   315
      Left            =   8910
      TabIndex        =   14
      Top             =   105
      Width           =   315
   End
   Begin VB.ComboBox cboBranch 
      Height          =   315
      Left            =   1095
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   150
      Width           =   2070
   End
   Begin VB.CheckBox chkJumpOut 
      Caption         =   "Debug New Routine"
      Height          =   345
      Left            =   13155
      TabIndex        =   11
      Top             =   135
      Width           =   2625
   End
   Begin VB.CheckBox chkUseNew 
      Caption         =   "Validate With The New Routine"
      Height          =   345
      Left            =   10140
      TabIndex        =   10
      Top             =   135
      Width           =   2640
   End
   Begin VB.CommandButton cmdPrint 
      Appearance      =   0  'Flat
      Caption         =   "Print Invoice For Manual Input && Delete"
      Height          =   315
      Left            =   6705
      TabIndex        =   1
      Top             =   1125
      Visible         =   0   'False
      Width           =   3105
   End
   Begin VB.ComboBox cboSupplier 
      Height          =   315
      Left            =   4530
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   150
      Width           =   2070
   End
   Begin ComctlLib.ProgressBar Progress 
      Height          =   300
      Left            =   165
      TabIndex        =   6
      Top             =   10080
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   529
      _Version        =   327682
      Appearance      =   1
   End
   Begin MSFlexGridLib.MSFlexGrid Grid 
      Height          =   6870
      Left            =   150
      TabIndex        =   5
      Top             =   585
      Width           =   14805
      _ExtentX        =   26114
      _ExtentY        =   12118
      _Version        =   393216
      ScrollTrack     =   -1  'True
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin VB.CommandButton cmdValidate 
      BackColor       =   &H000080FF&
      Caption         =   "STEP 1: Validate"
      Height          =   315
      Left            =   11295
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   10050
      Width           =   1755
   End
   Begin VB.CommandButton cmdImport 
      BackColor       =   &H0000C000&
      Caption         =   "STEP 2: Import"
      Height          =   315
      Left            =   13170
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   10050
      Width           =   1755
   End
   Begin VB.ListBox lstInvoice 
      Height          =   5130
      Left            =   150
      TabIndex        =   0
      Top             =   585
      Width           =   5700
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Refresh"
      Height          =   315
      Left            =   6915
      TabIndex        =   4
      Top             =   150
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdResults 
      Height          =   2385
      Left            =   150
      TabIndex        =   9
      Top             =   7560
      Width           =   14805
      _ExtentX        =   26114
      _ExtentY        =   4207
      _Version        =   393216
   End
   Begin VB.Label Label2 
      Caption         =   "Office Filter:"
      Height          =   285
      Left            =   180
      TabIndex        =   13
      Top             =   195
      Width           =   1290
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier Filter:"
      Height          =   285
      Left            =   3450
      TabIndex        =   8
      Top             =   195
      Width           =   1290
   End
   Begin VB.Menu mnuRightClickoptions 
      Caption         =   "Right Click Options"
      Visible         =   0   'False
      Begin VB.Menu mnuValidateThisInvoice 
         Caption         =   "Validate This Invoice"
      End
      Begin VB.Menu mnuImportThisInvoice 
         Caption         =   "Import This Invoice"
      End
      Begin VB.Menu mnuUpdateInvoice 
         Caption         =   "Update Failed Invoice"
      End
      Begin VB.Menu mnuNewQuery 
         Caption         =   "Raise An Invoice Query"
      End
      Begin VB.Menu mnuPrintAndDeleteThisInvoice 
         Caption         =   "Print && Delete This Invoice"
      End
   End
End
Attribute VB_Name = "BPEDIInbox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public WhichRow As Long
Public WhichCol As Long

Public Sub EdiInHeaders()

'Dim WhichRow As Long
'Dim WhichCol As Long

With Grid
    .Clear
    .Rows = 2
    .FixedRows = 1
    .Rows = 1
    DoEvents
    
    .FixedCols = 0
    .Cols = 15
    
    WhichRow = 0
    WhichCol = 0
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = ""
    WhichCol = 1
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Branch"
    WhichCol = 2
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Supplier"
    WhichCol = 3
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Number"
    WhichCol = 4
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Date"
    WhichCol = 5
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Order"
    WhichCol = 6
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Call Off"
    WhichCol = 7
    .ColWidth(WhichCol) = 500 '1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Lines"
    WhichCol = 8
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Net"
    WhichCol = 9
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "VAT"
    WhichCol = 10
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Gross"
    WhichCol = 11
    .ColWidth(WhichCol) = 1750
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Status"
    WhichCol = 12
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Sort"
    WhichCol = 13
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "AdviceNote"
    WhichCol = 14
    .ColWidth(WhichCol) = 800
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Query No"
    
    'Grid.Width = 14565 + 240
    'Me.Width = Grid.Width + 405
End With 'Grid
DoEvents

End Sub

Public Sub GetMoreEdiDetails(ByVal Supplier As String, ByVal Invoice As String, ByRef Order As String, ByRef TaxPointDate As String, ByRef TaxableTotal As Currency, ByRef TaxTotal As Currency, _
ByRef GrossPayableTotal As Currency, ByRef BuyersCallOffNumber As String, ByRef LineCount As Long)

Dim rsGetMoreEdiDetails As Recordset

TaxPointDate = ""
TaxableTotal = 0
TaxTotal = 0
GrossPayableTotal = 0
DoEvents

BuyersCallOffNumber = ""
LineCount = 0
DoEvents

'HEADER DETAILS ##############################################################################################################################################################################
If cboBranch = "TESTING" Then
    qsql = "SELECT TaxPointDate, TaxableTotal, TaxTotal, GrossPayableTotal FROM dbo_EDI_in_Invoice_Head_TEST"
Else
    qsql = "SELECT TaxPointDate, TaxableTotal, TaxTotal, GrossPayableTotal FROM dbo_EDI_in_Invoice_Head"
End If
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & Supplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & Invoice & "'"
Set rsGetMoreEdiDetails = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

If rsGetMoreEdiDetails.EOF And rsGetMoreEdiDetails.BOF Then
TaxPointDate = ""
TaxableTotal = 0
TaxTotal = 0
GrossPayableTotal = 0
Else
    TaxPointDate = Format(rsGetMoreEdiDetails!TaxPointDate, "DD/MM/YYYY")
    TaxableTotal = LlunNo(rsGetMoreEdiDetails!TaxableTotal)
    TaxTotal = LlunNo(rsGetMoreEdiDetails!TaxTotal)
    GrossPayableTotal = LlunNo(rsGetMoreEdiDetails!GrossPayableTotal)
End If
DoEvents

Set rsGetMoreEdiDetails = Nothing
DoEvents

'LINE DETAILS ################################################################################################################################################################################
If cboBranch = "TESTING" Then
    qsql = "SELECT DISTINCT BuyersCallOffNumber FROM dbo_EDI_in_Invoice_Line_TEST"
Else
    qsql = "SELECT DISTINCT BuyersCallOffNumber FROM dbo_EDI_in_Invoice_Line"
End If
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & Supplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & Invoice & "'"
'qsql = qsql & " AND BuyersOrderNumber = '" & Order & "'"
Set rsGetMoreEdiDetails = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

If rsGetMoreEdiDetails.EOF And rsGetMoreEdiDetails.BOF Then
BuyersCallOffNumber = ""
Else
    Do While Not rsGetMoreEdiDetails.EOF
        If BuyersCallOffNumber = "" Then
        BuyersCallOffNumber = LlunNo(rsGetMoreEdiDetails!BuyersCallOffNumber)
        Else
            BuyersCallOffNumber = BuyersCallOffNumber & ", " & LlunNo(rsGetMoreEdiDetails!BuyersCallOffNumber)
        End If
        rsGetMoreEdiDetails.MoveNext
    Loop
End If
DoEvents

Set rsGetMoreEdiDetails = Nothing
DoEvents

'LINE COUNT ##################################################################################################################################################################################
If cboBranch = "TESTING" Then
    qsql = "SELECT BuyersCallOffNumber FROM dbo_EDI_in_Invoice_Line_TEST"
Else
    qsql = "SELECT BuyersCallOffNumber FROM dbo_EDI_in_Invoice_Line"
End If
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & Supplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & Invoice & "'"
Set rsGetMoreEdiDetails = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

If rsGetMoreEdiDetails.EOF And rsGetMoreEdiDetails.BOF Then
LineCount = 0
Else
    rsGetMoreEdiDetails.MoveLast
    rsGetMoreEdiDetails.MoveFirst
    LineCount = rsGetMoreEdiDetails.RecordCount
End If
DoEvents

Set rsGetMoreEdiDetails = Nothing
DoEvents

End Sub

Public Function IsPassOrFail(ByVal wrkSuppCode As String, ByVal wrkSuppInv As String) As String

Dim rsIsPassOrFail As ADODB.Recordset

Set rsIsPassOrFail = New ADODB.Recordset
Set rsIsPassOrFail.ActiveConnection = TMBInvConnection
qsql = "SELECT Status, ModifiedDate FROM EDI_in_Results"
qsql = qsql & " WHERE Supplier = '" & wrkSuppCode & "'"
qsql = qsql & " AND InvNo = '" & wrkSuppInv & "'"
rsIsPassOrFail.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents
 
If rsIsPassOrFail.EOF And rsIsPassOrFail.BOF Then
IsPassOrFail = ""
Else
    If Trim(Left(rsIsPassOrFail!Status, 4)) = "PASS" Then
    IsPassOrFail = "Passed (" & Format(rsIsPassOrFail!ModifiedDate, "DD/MM/YYYY") & ")"
    'IsPassOrFail = "  |  Passed (" & Format(rsIsPassOrFail!ModifiedDate, "DD/MM/YYYY") & ")"
    Else
        If Trim(rsIsPassOrFail!Status) = "FAIL" Then
        IsPassOrFail = "Failed (" & Format(rsIsPassOrFail!ModifiedDate, "DD/MM/YYYY") & ")"
        'IsPassOrFail = "  |  Failed (" & Format(rsIsPassOrFail!ModifiedDate, "DD/MM/YYYY") & ")"
        Else
            If Trim(rsIsPassOrFail!Status) = "RETRY" Then
            IsPassOrFail = "Retry (" & Format(rsIsPassOrFail!ModifiedDate, "DD/MM/YYYY") & ")"
            'IsPassOrFail = "  |  Retry (" & Format(rsIsPassOrFail!ModifiedDate, "DD/MM/YYYY") & ")"
            Else
                IsPassOrFail = Trim(rsIsPassOrFail!Status) & " (" & Format(rsIsPassOrFail!ModifiedDate, "DD/MM/YYYY") & ")"
            End If
        End If
    End If
End If

End Function

Private Sub cboBranch_Click()

If cboBranch = "All Offices" Then
gstrBranchLetters = "HQ"
gstrBranchNumber = "01"
gstrBranchName = "All Branches"
Else
    If cboBranch = "Stock Purchases" Then
    gstrBranchLetters = "TS"
    gstrBranchNumber = "61"
    gstrBranchName = "Stock Purchases"
    Else
        If cboBranch = "TESTING" Then
        gstrBranchLetters = "TE"
        gstrBranchNumber = "99"
        gstrBranchName = "TESTING"
        Else
            gstrBranchLetters = Left(cboBranch, 2)
            gstrBranchNumber = Right(cboBranch, 2)
            gstrBranchName = Mid(cboBranch, 6, Len(cboBranch) - 5 - 5)
        End If
    End If
End If
DoEvents

'If cboBranch = "All Offices" Or cboBranch = "Stock Purchases" Then
'gstrBranchLetters = BackupBranchLetters
'gstrBranchNumber = BackupBranchNumber
'gstrBranchName = BackupBranchName
'Else
'    gstrBranchLetters = Left(cboBranch, 2)
'    gstrBranchNumber = Right(cboBranch, 2)
'    gstrBranchName = Mid(cboBranch, 6, Len(cboBranch) - 5 - 5)
'End If
'DoEvents

End Sub

Private Sub cmdImport_Click()

Call SelectPrinter
If PrintOK = False Then Exit Sub

gboolValidateOnly = False

' if you change IMPORT in next statement change the select statement in EDIHeaderPrint

Call EDIInvoiceCheck("IMPORT", "", "")

cmdRefresh_Click

End Sub

Private Sub cmdPrint_Click()

Dim storTMSupplierCode As String
Dim storSuppliersInvoiceNumber As String * 15

If lstInvoice.ListIndex = -1 Then
MsgBox "Please select an invoice", , "Print Invoice"
Exit Sub
End If

storTMSupplierCode = Left(lstInvoice, 10)
storSuppliersInvoiceNumber = Trim(Mid(lstInvoice, 15, 18)) 'Trim(Mid(lstInvoice, 15, 15))
DoEvents

If Not IsNumeric(storSuppliersInvoiceNumber) Then
    If Left(Trim(storSuppliersInvoiceNumber), 9) <> "AVONMOUTH" And Left(Trim(storSuppliersInvoiceNumber), 8) <> "LOANHEAD" And Left(Trim(storSuppliersInvoiceNumber), 10) <> "MOTHERWELL" Then
    storSuppliersInvoiceNumber = Trim(Left(storSuppliersInvoiceNumber, 13))
    End If
End If

'Print the invoice
'If you change PRINT in next statement change the select statement in EDIHeaderPrint
Call printEDIinvoice(storTMSupplierCode, storSuppliersInvoiceNumber, "PRINT")
Printer.EndDoc

'Delete the invoice
Call EDIInvoiceDelete(storTMSupplierCode, storSuppliersInvoiceNumber)

'Force list box to redisplay if an invoice has been deleted
Form_Activate

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdRefresh_Click()

'Dim WhichRow As Long
'Dim WhichCol As Long

Dim TaxPointDate As String
Dim TaxableTotal As Currency
Dim TaxTotal As Currency
Dim GrossPayableTotal As Currency

Dim BuyersCallOffNumber As String
Dim LineCount As Long

Dim WhichColour As String
Dim ColourCol As Long

Dim SortOne As String
Dim SortTwo As String
Dim SortThree As String

Dim TestExt As String

Screen.MousePointer = 11
DoEvents

'lstInvoice.Clear
'lstInvoice.Visible = True
Call EdiInHeaders
DoEvents

'Update invoices from IRIS
'If cboBranch = "TESTING" Then
Call updateInvoices

grdResults.Clear
grdResults.Rows = 0
DoEvents

'Have to select from dbo_EDI_in_Invoice_line because dbo_EDI_in_Invoice_Head doesn't contain branch letters

If cboBranch = "TESTING" Then
TestExt = "_TEST"
Else
    TestExt = ""
End If

qsql = "SELECT DISTINCT dbo_EDI_in_Invoice_line" & TestExt & ".BuyersCodeForsupplier, dbo_EDI_in_Invoice_line" & TestExt & ".SuppliersInvoiceNumber, dbo_EDI_in_Invoice_line" & TestExt & ".BuyersOrderNumber, dbo_EDI_in_Invoice_Head" & TestExt & ".AdviceNote FROM dbo_EDI_in_Invoice_line" & TestExt
qsql = qsql & " INNER JOIN dbo_EDI_in_Invoice_Head" & TestExt & " ON dbo_EDI_in_Invoice_line" & TestExt & ".BuyersCodeForSupplier = dbo_EDI_in_Invoice_Head" & TestExt & ".BuyersCodeForSupplier AND dbo_EDI_in_Invoice_line" & TestExt & ".SuppliersInvoiceNumber = dbo_EDI_in_Invoice_Head" & TestExt & ".SuppliersInvoiceNumber"

'If cboBranch <> "TESTING" Then
'qsql = "SELECT DISTINCT dbo_EDI_in_Invoice_line.BuyersCodeForsupplier, dbo_EDI_in_Invoice_line.SuppliersInvoiceNumber, dbo_EDI_in_Invoice_line.BuyersOrderNumber, dbo_EDI_in_Invoice_Head.AdviceNote FROM dbo_EDI_in_Invoice_line"
'qsql = qsql & " INNER JOIN dbo_EDI_in_Invoice_Head ON dbo_EDI_in_Invoice_line.BuyersCodeForSupplier = dbo_EDI_in_Invoice_Head.BuyersCodeForSupplier AND dbo_EDI_in_Invoice_line.SuppliersInvoiceNumber = dbo_EDI_in_Invoice_Head.SuppliersInvoiceNumber"
'Else
'    qsql = "SELECT DISTINCT dbo_EDI_in_Invoice_line" & TestExt & ".BuyersCodeForsupplier, dbo_EDI_in_Invoice_line" & TestExt & ".SuppliersInvoiceNumber, dbo_EDI_in_Invoice_line" & TestExt & ".BuyersOrderNumber, dbo_EDI_in_Invoice_Head" & TestExt & ".AdviceNote FROM dbo_EDI_in_Invoice_line" & TestExt
'    qsql = qsql & " INNER JOIN dbo_EDI_in_Invoice_Head" & TestExt & " ON dbo_EDI_in_Invoice_line" & TestExt & ".BuyersCodeForSupplier = dbo_EDI_in_Invoice_Head" & TestExt & ".BuyersCodeForSupplier AND dbo_EDI_in_Invoice_line" & TestExt & ".SuppliersInvoiceNumber = dbo_EDI_in_Invoice_Head" & TestExt & ".SuppliersInvoiceNumber"
'End If

'If ShowEDIStockInbox = True Then
'Me.Caption = "EDI Inbox (Stock Purchases)"
'qsql = qsql & " WHERE (LEFT(BUYERSORDERNUMBER,2) = 'TS'"
'qsql = qsql & " OR LEFT(BUYERSORDERNUMBER,3) = 'TMS')"
'Else
'    If gboolShowAll Then
'    Me.Caption = "EDI Inbox (All Branches)"
'    qsql = qsql & " WHERE LEFT(BUYERSORDERNUMBER,2) <> '__'"
'    Else
'        Me.Caption = "EDI Inbox (" & gstrBranchName & ")"
'        qsql = qsql & " WHERE LEFT(BUYERSORDERNUMBER,2) = '" & gstrBranchLetters & "'"
'    End If
'End If

If cboBranch = "Stock Purchases" Then
Me.Caption = "EDI Inbox (Stock Purchases)"
qsql = qsql & " WHERE (LEFT(dbo_EDI_in_Invoice_line" & TestExt & ".BUYERSORDERNUMBER,2) = 'TS'"
qsql = qsql & " OR LEFT(dbo_EDI_in_Invoice_line" & TestExt & ".BUYERSORDERNUMBER,3) = 'TMS')"
Else
    If cboBranch = "All Offices" Or cboBranch = "TESTING" Then
    Me.Caption = "EDI Inbox (All Branches)"
    qsql = qsql & " WHERE LEFT(dbo_EDI_in_Invoice_line" & TestExt & ".BUYERSORDERNUMBER,2) <> '__'"
    Else
        Me.Caption = "EDI Inbox (" & Trim(Left(cboBranch, Len(cboBranch) - 4)) & ")"
        qsql = qsql & " WHERE LEFT(dbo_EDI_in_Invoice_line" & TestExt & ".BUYERSORDERNUMBER,2) = '" & Left(cboBranch, 2) & "'"
    End If
End If

If cboSupplier <> "ALL" Then
qsql = qsql & " AND dbo_EDI_in_Invoice_line" & TestExt & ".BuyersCodeForSupplier = '" & cboSupplier & "'"
End If

'THIS SECTION IGNORES INVOICES BEING USED FOR TESTING
'If DBUser <> "SEJ" Then
'qsql = qsql & " AND BuyersCodeForsupplier <> 'IBSTOC0001' AND SuppliersInvoiceNumber <> '5568449'"
'End If

qsql = qsql & " ORDER BY dbo_EDI_in_Invoice_line" & TestExt & ".BuyersCodeForSupplier, dbo_EDI_in_Invoice_line" & TestExt & ".SuppliersInvoiceNumber, dbo_EDI_in_Invoice_line" & TestExt & ".BuyersOrderNumber"
Set rsEDIInvoiceHead = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

With rsEDIInvoiceHead
    If .BOF And .EOF Then
    MsgBox "Inbox is empty", , "EDI"
    GoTo prog_end
    End If
    
    BPEDIInbox.Enabled = False
    Grid.Redraw = False
    DoEvents
    
    .MoveLast
    .MoveFirst
    DoEvents
    
    Progress.Min = 0
    Progress.Max = rsEDIInvoiceHead.RecordCount
    Progress.value = 0
    DoEvents
    
    Do Until .EOF
    
        Progress.value = Progress.value + 1
        DoEvents
    
        'lstInvoice.AddItem Trim(!BuyersCodeForsupplier) & "  |  " & Trim(!SuppliersInvoiceNumber) & "  |  " & Trim(!BuyersOrderNumber) & IsPassOrFail(Trim(!BuyersCodeForsupplier), Trim(!SuppliersInvoiceNumber))
            
        TaxPointDate = ""
        TaxableTotal = 0
        TaxTotal = 0
        GrossPayableTotal = 0
        DoEvents
        
        BuyersCallOffNumber = ""
        LineCount = 0
        DoEvents
        
        Grid.Rows = Grid.Rows + 1
        WhichRow = Grid.Rows - 1
        WhichCol = 0
        Grid.TextMatrix(WhichRow, WhichCol) = GetBranchNumberFromLetters(Trim(Left(!BuyersOrderNumber, 2)))
        WhichCol = 1
        Grid.TextMatrix(WhichRow, WhichCol) = GetBranchNameFromLetters(Trim(Left(!BuyersOrderNumber, 2)))
        WhichCol = 2
        Grid.TextMatrix(WhichRow, WhichCol) = Trim(!BuyersCodeForSupplier)
        WhichCol = 3
        Grid.TextMatrix(WhichRow, WhichCol) = Trim(!SuppliersInvoiceNumber)
        
        Call GetMoreEdiDetails(Trim(!BuyersCodeForSupplier), Trim(!SuppliersInvoiceNumber), Trim(!BuyersOrderNumber), TaxPointDate, TaxableTotal, TaxTotal, GrossPayableTotal, BuyersCallOffNumber, LineCount)
        
        WhichCol = 4
        Grid.TextMatrix(WhichRow, WhichCol) = TaxPointDate
        WhichCol = 5
        Grid.TextMatrix(WhichRow, WhichCol) = Trim(!BuyersOrderNumber)
        WhichCol = 6
        Grid.TextMatrix(WhichRow, WhichCol) = BuyersCallOffNumber
        WhichCol = 7
        Grid.TextMatrix(WhichRow, WhichCol) = LineCount
        WhichCol = 8
        Grid.TextMatrix(WhichRow, WhichCol) = Format(TaxableTotal, "£#,###0.00")
        WhichCol = 9
        Grid.TextMatrix(WhichRow, WhichCol) = Format(TaxTotal, "£#,###0.00")
        WhichCol = 10
        Grid.TextMatrix(WhichRow, WhichCol) = Format(GrossPayableTotal, "£#,###0.00")
        WhichCol = 11
        Grid.TextMatrix(WhichRow, WhichCol) = IsPassOrFail(Trim(!BuyersCodeForSupplier), Trim(!SuppliersInvoiceNumber))
        WhichCol = 12
        If Grid.TextMatrix(WhichRow, 1) = "" Then SortOne = "." Else SortOne = Grid.TextMatrix(WhichRow, 1)
        If Grid.TextMatrix(WhichRow, 2) = "" Then SortTwo = "." Else SortTwo = Grid.TextMatrix(WhichRow, 2)
        If Grid.TextMatrix(WhichRow, 3) = "" Then SortThree = "." Else SortThree = Grid.TextMatrix(WhichRow, 3)
        Grid.TextMatrix(WhichRow, WhichCol) = SortOne & SortTwo & SortThree
        WhichCol = 13
        Grid.TextMatrix(WhichRow, WhichCol) = Trim(!AdviceNote)
        WhichCol = 14
        Grid.TextMatrix(WhichRow, WhichCol) = getInvoiceQuery(Trim(!AdviceNote), Trim(!SuppliersInvoiceNumber))
        DoEvents
        
        'Colour the row text
        If Left(Grid.TextMatrix(WhichRow, 11), 4) = "Pass" Then
        WhichColour = vbBlue
        Else
            If Left(Grid.TextMatrix(WhichRow, 11), 4) = "Fail" Then
            WhichColour = vbRed
            Else
                WhichColour = vbBlack
            End If
        End If
        DoEvents
        
        For ColourCol = 0 To Grid.Cols - 1
            Grid.Row = WhichRow
            Grid.Col = ColourCol
            Grid.CellForeColor = WhichColour
        Next ColourCol
        DoEvents
        
        .MoveNext
    Loop

End With 'rsEDIInvoiceHead

Grid.Col = 12
Grid.Sort = 1
DoEvents

BPEDIInbox.Enabled = True
Grid.Redraw = True
DoEvents

Screen.MousePointer = 1
DoEvents

Exit Sub

prog_end:

'lstInvoice.Visible = False
Call EdiInHeaders
DoEvents

BPEDIInbox.Enabled = True
Grid.Redraw = True
DoEvents

Screen.MousePointer = 1
DoEvents

End Sub



Private Sub updateInvoices()

Dim CoffNo As String
Dim Orderno As String
Dim customer As String
Dim DelAddress As String

Dim NewLineValue As Currency
Dim NewLineUnitPrice As Currency
Dim SurchargeValue As Currency
Dim SurchargeUnit As Currency

'Get all invoice headers
If cboBranch <> "TESTING" Then
qsql = "SELECT DISTINCT BuyersCodeForsupplier,SuppliersInvoiceNumber, Address1, AdviceNote, SourceFile, VATCode, DocType FROM dbo_EDI_in_Invoice_Head"
Else
    qsql = "SELECT DISTINCT BuyersCodeForsupplier,SuppliersInvoiceNumber, Address1, AdviceNote, SourceFile, VATCode, DocType FROM dbo_EDI_in_Invoice_Head_TEST"
End If
qsql = qsql & " ORDER BY BuyersCodeForsupplier,SuppliersInvoiceNumber"
'MsgBox qsql
Set rsEDIInvoiceHead = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)

With rsEDIInvoiceHead
    Do Until .EOF
        'Loop through invoice headers
        If Trim(llun(!ADDRESS1)) = "" Then
           Call getThisOrderCOFFNo(Trim(!SuppliersInvoiceNumber), Orderno, CoffNo)
           If Orderno = "" Then
               MsgBox "Order No not found for " & Trim(!SuppliersInvoiceNumber)
               GoTo NextRecord
           Else
               'Get site address details for this order
               Call getOrderDeliveryAddress(Orderno, customer, DelAddress)
               If DelAddress = "" Or customer = "" Then
                   MsgBox "Delivery address or customer not found for " & Trim(Orderno)
                   GoTo NextRecord
               Else
                   'Call getCustomerAddress(Customer, DelAddress)
                   Call getCustAddress(customer, DelAddress)
                   If cboBranch <> "TESTING" Then
                       qsql = "UPDATE dbo_EDI_in_Invoice_Head SET"
                   Else
                       qsql = "UPDATE dbo_EDI_in_Invoice_Head_TEST SET"
                   End If
                   qsql = qsql & " BuyersCallOffNumber = '" & CoffNo & "',"
                   qsql = qsql & " Address1 = '" & llun(rsCustAddr!CNTCPRSN) & "',"
                   qsql = qsql & " Address2 = '" & llun(rsCustAddr!ADDRESS1) & "',"
                   qsql = qsql & " Address3 = '" & llun(rsCustAddr!ADDRESS2) & "',"
                   qsql = qsql & " City = '" & llun(rsCustAddr!City) & "',"
                   qsql = qsql & " PostCode = '" & llun(rsCustAddr!Zip) & "'"
                   qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(!SuppliersInvoiceNumber) & "'"
                   'debug.print qsql
                   dbCM.Execute qsql, dbSeeChanges
               End If
           End If
        End If
        'Check Source File is populated
        If Trim(llun(!SourceFile)) = "" Then
            If cboBranch <> "TESTING" Then
                qsql = "UPDATE dbo_EDI_in_Invoice_Head SET"
            Else
                qsql = "UPDATE dbo_EDI_in_Invoice_Head_TEST SET"
            End If
            qsql = qsql & " SourceFile = 'IRIS IMPORT " & Format(Now, "dd/mm/yyyy") & "'"
            qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(!SuppliersInvoiceNumber) & "'"
            'debug.print qsql
            dbCM.Execute qsql, dbSeeChanges
        End If
        'Check VAT Code is populated
        If Trim(llun(!VATCode)) = "" Then
            If cboBranch <> "TESTING" Then
                qsql = "UPDATE dbo_EDI_in_Invoice_Head SET"
            Else
                qsql = "UPDATE dbo_EDI_in_Invoice_Head_TEST SET"
            End If
            qsql = qsql & " VATCode = '" & getSupplierVATNo(!BuyersCodeForSupplier) & "'"
            qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(!SuppliersInvoiceNumber) & "'"
            'debug.print qsql
            dbCM.Execute qsql, dbSeeChanges
        End If
        'Check advice note number
        If InStr(1, !AdviceNote, "/") Then
            'debug.print Mid(!AdviceNote, InStr(1, !AdviceNote, "/") + 1)
            If cboBranch <> "TESTING" Then
                qsql = "UPDATE dbo_EDI_in_Invoice_Head SET"
            Else
                qsql = "UPDATE dbo_EDI_in_Invoice_Head_TEST SET"
            End If
            qsql = qsql & " AdviceNote = '" & Mid(!AdviceNote, InStr(1, !AdviceNote, "/") + 1) & "'"
            qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(!SuppliersInvoiceNumber) & "'"
            'debug.print qsql
            dbCM.Execute qsql, dbSeeChanges
        End If
        'Check document type is populated
        If Trim(llun(!doctype)) = "" Then
            If cboBranch <> "TESTING" Then
                qsql = "UPDATE dbo_EDI_in_Invoice_Head SET"
            Else
                qsql = "UPDATE dbo_EDI_in_Invoice_Head_TEST SET"
            End If
            qsql = qsql & " DocType = 'I'"
            qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(!SuppliersInvoiceNumber) & "'"
            'debug.print qsql
            dbCM.Execute qsql, dbSeeChanges
        End If
NextRecord:
        .MoveNext
    Loop
End With

'Get all invoice headers
If cboBranch <> "TESTING" Then
    qsql = "SELECT DISTINCT BuyersCodeForsupplier,SuppliersInvoiceNumber, BuyersOrderNumber, BuyersOrderLineNumber,"
    qsql = qsql & " BuyersCallOffNumber, SuppliersDescription, Qty, Per, SuppliersLineNumber, LineChecked, SizeShape, BP FROM dbo_EDI_in_Invoice_Line"
Else
    qsql = "SELECT DISTINCT BuyersCodeForsupplier,SuppliersInvoiceNumber, BuyersOrderNumber, BuyersOrderLineNumber, "
    qsql = qsql & " BuyersCallOffNumber, SuppliersDescription, Qty, Per, SuppliersLineNumber, LineChecked, SizeShape, BP FROM dbo_EDI_in_Invoice_Line_TEST"
End If
qsql = qsql & " ORDER BY BuyersCodeForsupplier,SuppliersInvoiceNumber"
'MsgBox qsql
Set rsEDIInvoiceLine = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)

With rsEDIInvoiceLine
    Do Until .EOF
        Select Case Trim(!BuyersCodeForSupplier)
            Case "FORTIC0001", "KEVING0001", "IBSTOC0001", "PDBRIC0001", "VOBSTE0001", "MARSHA0001"
                If !LineChecked = False And Trim(!BuyersOrderLineNumber) <> "0" Then
                    'If Trim(!BuyersOrderNumber) = "LH12224" Then MsgBox "GOT IT"
                    'Get call off line info
                    Call getCallOffLine(Trim(!BuyersCallOffNumber), Trim(!BuyersOrderNumber), Trim(!BuyersOrderLineNumber))
                    If OK = False Then
                    Else
                        If cboBranch <> "TESTING" Then
                            qsql = "UPDATE dbo_EDI_in_Invoice_Line SET"
                        Else
                            qsql = "UPDATE dbo_EDI_in_Invoice_Line_TEST SET"
                        End If
                        qsql = qsql & " BuyersOrderLineNumber = '" & Trim(rsSopCoffLine!Line) & "', "
                        qsql = qsql & " LineChecked = 1"
                        qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(!SuppliersInvoiceNumber) & "'"
                        qsql = qsql & " AND BuyersOrderNumber = '" & Trim(!BuyersOrderNumber) & "'"
                        qsql = qsql & " AND BuyersCallOffNumber = '" & Trim(!BuyersCallOffNumber) & "'"
                        qsql = qsql & " AND BuyersOrderLineNumber = " & Trim(!BuyersOrderLineNumber)
                        'Debug.Print qsql
                        dbCM.Execute qsql, dbSeeChanges
                    End If
                End If
                'Check for ibstock surcharge line
                If Trim(!BuyersCodeForSupplier) = "IBSTOC0001" Or Trim(!BuyersCodeForSupplier) = "FORTIC0001" Then
                    'Skip this if the line has already been checked, or the buyer's order number is blank
                    If !LineChecked Or Trim(!BuyersOrderLineNumber) = "0" Then
                        'If the surcharge already exists on the invoice
                        If Not getThisInvoiceSurcharge(Trim(!SuppliersInvoiceNumber)) Then
                            'Call ProcessSurcharge(rsEDIInvoiceLine)
                        End If
                    End If
                    
                    'Check the invoice date is between 1st April and 31st September 2022
                    Dim InvoiceDate As Date
                    InvoiceDate = getThisInvoiceDate(!SuppliersInvoiceNumber)
                    If InvoiceDate >= "01/06/2026" Then
                        'Check if surcharge exists on invoice, if it doesn't then add the surcharge line
                        If getThisInvoiceSurcharge(Trim(!SuppliersInvoiceNumber)) = False Then
                            Dim originalLineBP As Currency
                            Dim surchargeUnitDec As Currency
                            surchargeUnitDec = 0.03
                            
                            'Calculate Original Line BP - The price of a special has been increased by 8%, we need to work out the original value before the increase, so the line can be split correctly.
                            'Work out 1% of the new number and then multiply by 100 to get the original number
                            originalLineBP = !BP / (1 + surchargeUnitDec)
                            
                            'Calculate the new line value - 8% of original line price
                            SurchargeUnit = (originalLineBP * surchargeUnitDec)
                            SurchargeValue = price(!qty, CDbl(SurchargeUnit), !Per)
                            
                            'Calculate the exisiting line value, minus surcharge
                            NewLineUnitPrice = !BP - (originalLineBP * surchargeUnitDec) 'SurchargeUnit
                            NewLineValue = price(!qty, CDbl(NewLineUnitPrice), !Per)
                            
                            'Update the line with the updated value and unit price
                            If cboBranch <> "TESTING" Then
                                qsql = "UPDATE dbo_EDI_in_Invoice_Line SET"
                            Else
                                qsql = "UPDATE dbo_EDI_in_Invoice_Line_TEST SET"
                            End If
                            qsql = qsql & " BP = '" & Format(NewLineUnitPrice, "0.00") & "', "
                            qsql = qsql & " BPLineVal = '" & Format(NewLineValue, "0.00") & "', "
                            qsql = qsql & " GoodsTheoLineGBP = '" & Format(NewLineValue, "0.00") & "', "
                            qsql = qsql & " SupplierTheoLineGBP = '" & Format(NewLineValue, "0.00") & "' "
                            qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(!SuppliersInvoiceNumber) & "'"
                            qsql = qsql & " AND SuppliersLineNumber = " & Trim(!SuppliersLineNumber)
                            qsql = qsql & " AND BuyersOrderNumber = '" & Trim(!BuyersOrderNumber) & "'"
                            qsql = qsql & " AND BuyersCallOffNumber = '" & Trim(!BuyersCallOffNumber) & "'"
                            qsql = qsql & " AND BuyersOrderLineNumber = " & Trim(!BuyersOrderLineNumber)
                            'Debug.Print qsql
                            dbCM.Execute qsql, dbSeeChanges
                            
                            'Add the surcharge line
                            Call createEDIInvoiceLine(Trim(!BuyersCodeForSupplier), Trim(!SuppliersInvoiceNumber), 999, Trim(!BuyersOrderNumber), Trim(!BuyersOrderLineNumber), !BuyersCallOffNumber, "ZSURCHARGE", "", "", "ZSURCHARGE", "Energy Surcharge", 1, SurchargeValue, !Per, SurchargeValue, 0, 0, 0, "", 0, "")
                        End If
                    End If
                End If
            Case "WIENER0001"
                'Special check for certain corium products to update qty to square meters (sqm)
                If (InStr(1, UCase(!SuppliersDescription), "CORIUM") Or InStr(1, UCase(!SuppliersDescription), "PROTRUDING HEADER") Or InStr(1, UCase(!SuppliersDescription), "MAGNELIS") Or InStr(1, UCase(!SuppliersDescription), "STAINLESS")) And Trim(!Per) <> "sqm" Then
                    Dim QtyM2 As Currency
                    If InStr(1, UCase(!SuppliersDescription), "TILE") Or InStr(1, UCase(!SuppliersDescription), "PROTRUDING HEADER") Then
                        QtyM2 = (!qty / 960) * 16
                    ElseIf InStr(1, UCase(!SuppliersDescription), "RAIL") Or InStr(1, UCase(!SuppliersDescription), "MAGNELIS") Or InStr(1, UCase(!SuppliersDescription), "STAINLESS") Then
                        QtyM2 = (!qty / 90) * 16.204
                    Else
                        GoTo nextline
                    End If
                    If cboBranch <> "TESTING" Then
                        qsql = "UPDATE dbo_EDI_in_Invoice_Line SET"
                    Else
                        qsql = "UPDATE dbo_EDI_in_Invoice_Line_TEST SET"
                    End If
                    qsql = qsql & " Qty = '" & Format(QtyM2, "0.00") & "',"
                    qsql = qsql & " Per = 'sqm'"
                    qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(!SuppliersInvoiceNumber) & "'"
                    qsql = qsql & " AND SuppliersLineNumber = " & Trim(!SuppliersLineNumber)
                    
                    'debug.print qsql
                    dbCM.Execute qsql, dbSeeChanges
                End If
        End Select
nextline:
        .MoveNext
    Loop
End With

End Sub


Public Sub ProcessSurcharge(rsEDI As Recordset)
    Dim InvoiceDate As Date
    InvoiceDate = getThisInvoiceDate(rsEDI!SuppliersInvoiceNumber)
    'Get the surcharge header. If it doesn't exist, skip.
    Dim surchargeAmt As String
    surchargeAmt = GetSurchargeAmount(rsEDI!BuyersOrderNo, rsEDI!BuyersCodeForSupplier, InvoiceDate)
    'If an empty string is returned then no surcharge is active.
    If Len(surchargeAmt) = 0 Then Exit Sub
    
    
    Dim surchargeSplit() As String
    surchargeSplit = Split(surchargeAmt, "/")
    Dim surchargeAmount As String
    Dim surchargeType As String
    Dim surchargeDescription As String
    surchargeAmount = CDec(surchargeSplit(0))
    surchargeType = surchargeSplit(1)
    surchargeDescription = surchargeSplit(2)
    
    Dim surchargeUnitDec As Currency
    Dim NewLineValue As Currency
    Dim NewLineUnitPrice As Currency
    Dim SurchargeValue As Currency
    Dim SurchargeUnit As Currency
    Dim originalLineBP As Currency
    
    If surchargeType = "%" Then
        surchargeDescription = surchargeDescription & " - " & Str(surchargeAmount) & "%"
        surchargeUnitDec = surchargeAmount / 100

        'Calculate Original Line BP - The price of a special has been increased by x%, we need to work out the original value before the increase, so the line can be split correctly.
        'Work out 1% of the new number and then multiply by 100 to get the original number
        originalLineBP = rsEDI!BP / (1 + surchargeUnitDec)
        
        'Calculate the new line value - x% of original line price
        SurchargeUnit = (originalLineBP * surchargeUnitDec)
        SurchargeValue = price(rsEDI!qty, CDbl(SurchargeUnit), rsEDI!Per)
        
        'Calculate the exisiting line value, minus surcharge
        NewLineUnitPrice = rsEDI!BP - (originalLineBP * surchargeUnitDec) 'SurchargeUnit
        NewLineValue = price(rsEDI!qty, CDbl(NewLineUnitPrice), rsEDI!Per)
    Else
        SurchargeValue = price(rsEDI!qty, CDbl(surchargeAmount), rsEDI!Per)
                            
        'Calculate the exisiting line value, minus surcharge
        NewLineUnitPrice = rsEDI!BP - surchargeAmount
        NewLineValue = price(rsEDI!qty, CDbl(NewLineUnitPrice), rsEDI!Per)
    End If
    
    'Update the line with the updated value and unit price
    If cboBranch <> "TESTING" Then
        qsql = "UPDATE dbo_EDI_in_Invoice_Line SET"
    Else
        qsql = "UPDATE dbo_EDI_in_Invoice_Line_TEST SET"
    End If
    qsql = qsql & " BP = '" & Format(NewLineUnitPrice, "0.00") & "', "
    qsql = qsql & " BPLineVal = '" & Format(NewLineValue, "0.00") & "', "
    qsql = qsql & " GoodsTheoLineGBP = '" & Format(NewLineValue, "0.00") & "', "
    qsql = qsql & " SupplierTheoLineGBP = '" & Format(NewLineValue, "0.00") & "' "
    qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(rsEDI!SuppliersInvoiceNumber) & "'"
    qsql = qsql & " AND SuppliersLineNumber = " & Trim(rsEDI!SuppliersLineNumber)
    qsql = qsql & " AND BuyersOrderNumber = '" & Trim(rsEDI!BuyersOrderNumber) & "'"
    qsql = qsql & " AND BuyersCallOffNumber = '" & Trim(rsEDI!BuyersCallOffNumber) & "'"
    qsql = qsql & " AND BuyersOrderLineNumber = " & Trim(rsEDI!BuyersOrderLineNumber)

    dbCM.Execute qsql, dbSeeChanges
    
    'Add the surcharge line
    Call createEDIInvoiceLine(Trim(rsEDI!BuyersCodeForSupplier), Trim(rsEDI!SuppliersInvoiceNumber), 999, Trim(rsEDI!BuyersOrderNumber), Trim(rsEDI!BuyersOrderLineNumber), rsEDI!BuyersCallOffNumber, "ZSURCHARGE", "", "", "ZSURCHARGE", surchargeDescription, rsEDI!qty, SurchargeUnit, rsEDI!Per, Format(SurchargeValue, "0.00"), 0, 0, 0, "", 0, "")
    
End Sub

Public Function GetSurchargeAmount(Orderno As String, suppliercode As String, InvoiceDate As Date) As String
    Dim rsTemp As ADODB.Recordset

    Set rsTemp = New ADODB.Recordset
    Set rsTemp.ActiveConnection = TMBInvConnection
    
    Dim SQL As String
    SQL = "SELECT * FROM sop_lines"
    SQL = SQL & " INNER JOIN SurchargeHeaders ON SurchargeHeaders.Supplier = '" & UCase(suppliercode) & "'"
    SQL = SQL & " WHERE sop_lines.orderno = '" & Trim(Orderno) & "'"
    SQL = SQL & " AND SurchargeHeaders.EffectiveDate <= '" + InvoiceDate + "'"
    SQL = SQL & " AND SurchargeHeaders.Archived = 0"
    SQL = SQL & " AND sop_lines.CommentType = 'I'"
    SQL = SQL & " AND UPPER(sop_lines.description1) LIKE '%SURCHARGE%'"
    SQL = SQL & " ORDER BY SurchargeHeaders.EffectiveDate Desc"
    rsTemp.Open qsql, TMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText

    If rsTemp.BOF Or rsTemp.EOF Then
        GetSurchargeAmount = ""
        Return
    End If
    
    rsTemp.MoveFirst
    
    GetSurchargeAmount = Trim(Str(rsTemp!Increase)) + "/" + rsTemp!Type + "/" + Trim(rsTemp!surchargeDescription)

    Set rsTemp = Nothing
End Function

Public Sub createEDIInvoiceLine(BuyersCodeForSupplier As String, SuppliersInvoiceNumber As String, SuppliersLineNumber As Integer, BuyersOrderNumber As String, BuyersOrderLineNumber As Integer, BuyersCallOffNumber As String, ProductCodeSupplier As String, EANCode As String, BuyersProductCode As String, sizeshape As String, SuppliersDecsription As String, qty As Currency, BP As Currency, Per As String, BPLineVal As Currency, BPDiscountPercent As Currency, BPDiscVal As Currency, SPGBP As Currency, SPPer As String, lineVAT As Currency, salesperson As String)
On Error GoTo error_handler:

Dim RecordsAffected As Integer

FRED:

If cboBranch <> "TESTING" Then
qsql = "INSERT INTO EDI_in_Invoice_Line ("
Else
    qsql = "INSERT INTO EDI_in_Invoice_Line_TEST ("
End If

qsql = qsql & "BuyersCodeForSupplier,SuppliersInvoiceNumber,SuppliersLineNumber,BuyersOrderNumber,BuyersOrderLineNumber,BuyersCallOffNumber,"
qsql = qsql & "SuppliersProductCode,BuyersProductCode,EANCode,SizeShape,SuppliersDescription,"
qsql = qsql & "Qty,BP,Per,BPLineVal,BPDiscountPercent,BPDiscVal,revisionNo,"
qsql = qsql & "GoodsTheoLineGBP,BandTheoLineGBP,CraneTheoLineGBP,SupplierTheoLineGBP,HaulierTheoLineGBp,BPLineUnderChargeGBP,"
qsql = qsql & "SPGBP,SPPer,LineVAT,Salesperson)"

qsql = qsql & "VALUES ('" & UCase(BuyersCodeForSupplier) & "',"
qsql = qsql & "'" & UCase(SuppliersInvoiceNumber) & "',"
qsql = qsql & SuppliersLineNumber & ","
qsql = qsql & "'" & Left(UCase(convertOrderNumber(BuyersOrderNumber)), 7) & "',"
qsql = qsql & BuyersOrderLineNumber & ","

BuyersCallOffNumber = Trim(Replace(Replace(BuyersCallOffNumber, "replacements", ""), "C", ""))
'If InStr(1, Trim(BuyersCallOffNumber), " ") <> 0 Then
'Debug.Print "[" & Trim(Left(BuyersCallOffNumber, InStr(1, Trim(BuyersCallOffNumber), " "))) & "]"
'qsql = qsql & "'" & UCase(Trim(Left(BuyersCallOffNumber, InStr(1, Trim(BuyersCallOffNumber), " ")))) & "',"
'Else
    qsql = qsql & "'" & Left(UCase(BuyersCallOffNumber), 15) & "',"
'End If

' ProductCodeSupplier is used to save confusion with global gstrSuppliersProductCode

qsql = qsql & "'" & UCase(ProductCodeSupplier) & "',"
qsql = qsql & "'" & UCase(BuyersProductCode) & "',"
qsql = qsql & "'" & UCase(EANCode) & "',"
qsql = qsql & "'" & UCase(Trim(Left(sizeshape, 12))) & "',"
qsql = qsql & "'" & UCase(SuppliersDecsription) & "',"

qsql = qsql & Str(qty) & ","
qsql = qsql & Str(BP) & ","
qsql = qsql & "'" & Per & "',"
qsql = qsql & Str(BPLineVal) & ","
qsql = qsql & Str(BPDiscountPercent) & ","
qsql = qsql & Str(BPDiscVal) & ","
qsql = qsql & "999,"

' The following fields and BuyersOrderLineNumber above are only used for our Yards.

' For normal suppliers they will be completed with blanks and zeroes here but will then be
' overwritten in invoicing when the correct order is located

'If InStr(UCase(gstrSuppliersDescription), UCase(gconstHaulageIdentifier)) > 0 Then
'    ' Haulage
'    qsql = qsql & "0,"
'    qsql = qsql & "0,"
'    qsql = qsql & "0,"
'    qsql = qsql & "0,"
'    ' may need to multiply SP to give BP in next line
'    qsql = qsql & Str(BPLineVal) & ","
'    qsql = qsql & "0,"
'Else
    ' regular products
    qsql = qsql & Str(BPLineVal) & ","
    qsql = qsql & "0,"
    qsql = qsql & "0,"
    qsql = qsql & Str(BPLineVal) & ","
    qsql = qsql & "0,"
    qsql = qsql & "0,"
'End If

qsql = qsql & SPGBP & ","
qsql = qsql & "'" & SPPer & "',"
qsql = qsql & lineVAT & ","
qsql = qsql & "'" & salesperson & "')"
'rsTemp.open qsql, TMBInvConnectionString, adOpenStatic, adLockOptimistic, adCmdText
'FRED:

'MsgBox qsql

'MsgBox (Len(BuyersCallOffNumber))

TMBInvConnection.Execute qsql, RecordsAffected



DoEvents ' make sure that the record has been rewritten
If RecordsAffected = 0 Then
   If CreateRecordError("CreateEDIInvoiceLine", SuppliersInvoiceNumber) = vbRetry Then GoTo FRED
End If
Exit Sub
error_handler:
MsgBox ERR, , "SQL error in CreateEDIInvoiceLine"
Resume Next

End Sub

Private Function getThisInvoiceSurcharge(SuppInvNo As String)

Dim rsTemp As ADODB.Recordset

Set rsTemp = New ADODB.Recordset
Set rsTemp.ActiveConnection = TMBInvConnection
'qsql = "SELECT DISTINCT BuyersOrderNumber FROM " & Mid(EDILinesTable, 5)
If cboBranch <> "TESTING" Then
qsql = "SELECT DISTINCT BuyersOrderNumber, BuyersCallOffNumber FROM EDI_in_Invoice_Line"
Else
    qsql = "SELECT DISTINCT BuyersOrderNumber, BuyersCallOffNumber  FROM EDI_in_Invoice_Line_TEST"
End If
qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & UCase(SuppInvNo) & "'"
qsql = qsql & " AND SuppliersProductCode = 'ZSURCHARGE'"
rsTemp.Open qsql, TMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText

If rsTemp.BOF Or rsTemp.EOF Then
    getThisInvoiceSurcharge = False
Else
    getThisInvoiceSurcharge = True
End If

Set rsTemp = Nothing


End Function

Private Function getThisInvoiceDate(SuppInvNo As String)

Dim rsTemp As ADODB.Recordset

Set rsTemp = New ADODB.Recordset
Set rsTemp.ActiveConnection = TMBInvConnection
'qsql = "SELECT DISTINCT BuyersOrderNumber FROM " & Mid(EDILinesTable, 5)
If cboBranch <> "TESTING" Then
qsql = "SELECT DISTINCT TaxPointDate FROM EDI_in_Invoice_Head"
Else
    qsql = "SELECT DISTINCT TaxPointDate FROM EDI_in_Invoice_Head_TEST"
End If
qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & UCase(SuppInvNo) & "'"
rsTemp.Open qsql, TMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText

If rsTemp.BOF Or rsTemp.EOF Then
    getThisInvoiceDate = "01/01/1990"
Else
    getThisInvoiceDate = Format(rsTemp!TaxPointDate, "dd/mm/yyyy")
End If

Set rsTemp = Nothing


End Function

Private Sub getThisOrderCOFFNo(SuppInvNo As String, ByRef Orderno As String, ByRef CoffNo As String)

Dim rsTemp As ADODB.Recordset

Set rsTemp = New ADODB.Recordset
Set rsTemp.ActiveConnection = TMBInvConnection
'qsql = "SELECT DISTINCT BuyersOrderNumber FROM " & Mid(EDILinesTable, 5)
If cboBranch <> "TESTING" Then
qsql = "SELECT DISTINCT BuyersOrderNumber, BuyersCallOffNumber FROM EDI_in_Invoice_Line"
Else
    qsql = "SELECT DISTINCT BuyersOrderNumber, BuyersCallOffNumber  FROM EDI_in_Invoice_Line_TEST"
End If
qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & UCase(SuppInvNo) & "'"
rsTemp.Open qsql, TMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText

If rsTemp.BOF Or rsTemp.EOF Then
    Orderno = ""
    CoffNo = ""
Else
    Orderno = Trim(rsTemp!BuyersOrderNumber)
    CoffNo = Trim(rsTemp!BuyersCallOffNumber)
End If

Set rsTemp = Nothing


End Sub

Private Function getSupplierVATNo(suppliercode As String)

Dim rsSupplier As Recordset

qsql = "SELECT TXRGNNUM FROM PM00200 WHERE VENDORID = '" & Trim(suppliercode) & "'"
Set rsSupplier = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSupplier.BOF And rsSupplier.EOF Then
    getSupplierVATNo = ""
Else
    getSupplierVATNo = "GB" & Trim(rsSupplier!Txrgnnum)
End If


End Function

Sub getOrderDeliveryAddress(Orderno, ByRef customer As String, ByRef DelAddress As String)

qsql = "SELECT * FROM dbo_sop_header WHERE orderno='" & Trim(Orderno) & "'"
Set rsOrdHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsOrdHead.BOF And rsOrdHead.EOF Then
    customer = ""
    DelAddress = ""
Else
    customer = Trim(rsOrdHead!customer)
    DelAddress = Trim(rsOrdHead!DelAddrCode)
End If


End Sub

Private Sub cmdValidate_Click()

'If DBUser = "SEJ" Then
Call SetPrinterToBullzip
DoEvents
Call SetupBullzip("", gstrBranchLetters & "_EDI_Inv_Val_" & Format(Now, "YYYYMMDDHHMMSS"))
DoEvents
'Else
'    Call SelectPrinter
'    If PrintOK = False Then Exit Sub
'End If
'DoEvents

gboolValidateOnly = True
menu.txtProgress.Visible = True

' if you change VALIDATION in next statement change the select statement in EDIHeaderPrint

Call EDIInvoiceCheck(gconstVALIDATION, "", "")

MsgBox "VALIDATION COMPLETE" & Chr(10) & Chr(10) & "Your validation results have been emailed to you, if you are unable to find them please contact IT immediately." & Chr(10) & Chr(10) & "You can now carry on to step 2 and import." & Chr(10) & Chr(10) & "Any validation failures will need to be resolved according to the email and re-imported using this screen.", vbInformation, "Please note...."

'MsgBox "Completed OK", , "EDI Invoice Validation"
menu.txtProgress.Visible = False
Screen.MousePointer = 1
DoEvents

cmdRefresh_Click

'cmdImport.BackColor = &H80FF80
cmdImport.Enabled = True
DoEvents

End Sub

Private Sub Form_Activate()

cmdRefresh_Click

End Sub

Private Sub Form_Load()

Dim rsBranch As ADODB.Recordset
Dim wrkListIndex As Long

BackupBranchLetters = gstrBranchLetters
BackupBranchNumber = gstrBranchNumber
BackupBranchName = gstrBranchName
DoEvents

Set rsBranch = New ADODB.Recordset
Set rsBranch.ActiveConnection = TMBInvConnection
qsql = "SELECT branchcd, branchname, tmBranchLetters FROM BranchNEW"
qsql = qsql & " WHERE InUse <> 0"
qsql = qsql & " AND Active <> 0"

qsql = qsql & " OR (branchcd = '40'"
qsql = qsql & " OR branchcd = '37'"
qsql = qsql & " OR branchcd = '42'"
qsql = qsql & " OR branchcd = '44'"
qsql = qsql & " OR branchcd = '30'"
qsql = qsql & " OR branchcd = '47')"

qsql = qsql & " ORDER BY branchname"
rsBranch.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

cboBranch.Clear
cboBranch.AddItem "All Offices"
cboBranch.AddItem "Stock Purchases"
DoEvents

wrkListIndex = -1
DoEvents

Do While Not rsBranch.EOF
    cboBranch.AddItem Trim(Replace(rsBranch!tmbranchletters, "RE", "WN")) & " - " & Trim(rsBranch!branchname) & " - " & Trim(rsBranch!branchcd)
    If ShowEDIStockInbox = False And gboolShowAll = False Then
        If Trim(rsBranch!branchcd) = gstrBranchNumber Then
        wrkListIndex = cboBranch.ListCount - 1
        End If
    End If
    rsBranch.MoveNext
Loop
DoEvents

Select Case DBUser
    Case "SEJ", "CIM", "VLW", "EJP"
        cboBranch.AddItem ""
        cboBranch.AddItem "TESTING"
        DoEvents
End Select

If ShowEDIStockInbox = True Then
cboBranch.ListIndex = 1
Else
    If gboolShowAll Then
    cboBranch.ListIndex = 0
    Else
        cboBranch.ListIndex = wrkListIndex
    End If
End If
DoEvents

cboSupplier.Clear
cboSupplier.AddItem "ALL"
cboSupplier.AddItem "FORTER0001"
cboSupplier.AddItem "IBSTOC0001"
cboSupplier.AddItem "MICHEL0001"
cboSupplier.AddItem "TAYLOR0001"
cboSupplier.AddItem "WIENER0001"
DoEvents

cboSupplier.ListIndex = 0
DoEvents

cmdValidate.Visible = True
cmdValidate.Enabled = True
DoEvents

cmdImport.Visible = True
cmdImport.Enabled = False
DoEvents

'If DBUser = "SEJ" Or DBUser = "EJP" Or DBUser = "VLW" Then
mnuPrintAndDeleteThisInvoice.Visible = True
'Else
'    mnuPrintAndDeleteThisInvoice.Visible = False
'End If
DoEvents

If DBUser = "SEJ" Then
chkUseNew.Enabled = True
chkUseNew.value = 1
chkJumpOut.Enabled = True
chkJumpOut.value = 0
Else
    chkUseNew.Enabled = True 'False
    chkUseNew.value = 1 '0
    chkJumpOut.Enabled = False
    chkJumpOut.value = 0
End If
DoEvents

End Sub

Private Sub Form_Unload(Cancel As Integer)

gstrBranchLetters = BackupBranchLetters
gstrBranchNumber = BackupBranchNumber
gstrBranchName = BackupBranchName
DoEvents

End Sub

Private Sub Grid_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

'Dim WhichRow As Long
'Dim WhichCol As Long

'VISIBILITY FOR mnuPrintAndDeleteThisInvoice IS SET IN THE FORM LOAD

If Grid.MouseRow = 0 Then Exit Sub

WhichRow = Grid.MouseRow
DoEvents

If WhichRow = 0 Then Exit Sub

Grid.Row = Grid.MouseRow
Grid.Col = 0
Grid.ColSel = Grid.Cols - 1
DoEvents

WhichCol = 11
If Left(Grid.TextMatrix(WhichRow, WhichCol), 4) = "Pass" Then
mnuValidateThisInvoice.Enabled = False
If gboolShowAll = False Then
mnuImportThisInvoice.Enabled = True
End If
mnuPrintAndDeleteThisInvoice.Enabled = False
mnuUpdateInvoice.Enabled = False
Me.mnuNewQuery.Enabled = False
Else
    If Left(Grid.TextMatrix(WhichRow, WhichCol), 4) = "Fail" Or Left(Grid.TextMatrix(WhichRow, WhichCol), 2) = "UC" Or Left(Grid.TextMatrix(WhichRow, WhichCol), 6) = "CREDIT" Then
    mnuValidateThisInvoice.Enabled = True
    mnuImportThisInvoice.Enabled = False
    mnuPrintAndDeleteThisInvoice.Enabled = True
    mnuUpdateInvoice.Enabled = True
    Me.mnuNewQuery.Enabled = True
    Else
        mnuValidateThisInvoice.Enabled = True
        mnuImportThisInvoice.Enabled = False
        mnuPrintAndDeleteThisInvoice.Enabled = False
        mnuUpdateInvoice.Enabled = False
        Me.mnuNewQuery.Enabled = False
    End If
End If
DoEvents

Dim rsResults As ADODB.Recordset

grdResults.Clear
grdResults.Rows = 2
grdResults.FixedRows = 0
grdResults.Rows = 0
grdResults.Cols = 2
grdResults.FixedCols = 0
DoEvents

Set rsResults = New ADODB.Recordset
Set rsResults.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM EDI_in_Results"
qsql = qsql & " WHERE Supplier = '" & Grid.TextMatrix(WhichRow, 2) & "'"
qsql = qsql & " AND InvNo = '" & Grid.TextMatrix(WhichRow, 3) & "'"
rsResults.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText

If rsResults.EOF And rsResults.BOF Then Exit Sub

Do While Not rsResults.EOF
    grdResults.Rows = grdResults.Rows + 1
    
    If grdResults.Rows = 1 Then
    grdResults.ColAlignment(0) = 1
    grdResults.ColWidth(0) = 0
    grdResults.ColAlignment(1) = 1
    grdResults.ColWidth(1) = grdResults.Width - 350
    End If
    
    
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = "Result:  " & Trim(llun(rsResults!Result)) & "ED on " & Format(rsResults!CreatedDate, "DD/MM/YYYY HH:MM:SS") & " by " & Trim(llun(rsResults!CreatedBy))
    grdResults.Rows = grdResults.Rows + 1
    
    If Trim(llun(rsResults!Status)) = "PASS_NEW" Then
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = "Status:  PASSED (NEW) on " & Format(rsResults!ModifiedDate, "DD/MM/YYYY HH:MM:SS") & " by " & Trim(llun(rsResults!ModifiedBy))
    Else
        grdResults.TextMatrix(grdResults.Rows - 1, 1) = "Status:  " & Trim(llun(rsResults!Status)) & "ED on " & Format(rsResults!ModifiedDate, "DD/MM/YYYY HH:MM:SS") & " by " & Trim(llun(rsResults!ModifiedBy))
    End If
    
    grdResults.Rows = grdResults.Rows + 1
    
    If Trim(llun(rsResults!Failure1)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure1))
    End If
    
    If Trim(llun(rsResults!Failure2)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure2))
    End If
    
    If Trim(llun(rsResults!Failure3)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure3))
    End If
    
    If Trim(llun(rsResults!Failure4)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure4))
    End If
    
    If Trim(llun(rsResults!Failure5)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure5))
    End If
    
    If Trim(llun(rsResults!Failure6)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure6))
    End If
    
    If Trim(llun(rsResults!Failure7)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure7))
    End If
    
    If Trim(llun(rsResults!Failure8)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure8))
    End If
    
    If Trim(llun(rsResults!Failure9)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure9))
    End If
    
    If Trim(llun(rsResults!Failure10)) <> "" Then
    grdResults.Rows = grdResults.Rows + 1
    grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure10))
    End If

    DoEvents
    rsResults.MoveNext
Loop
DoEvents

DoEvents

End Sub

Private Sub Grid_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)

If Grid.MouseRow = 0 Then Exit Sub

Select Case Button
    Case 2 'RIGHT CLICK - show pop up menu
        
        BPEDIInbox.PopupMenu mnuRightClickoptions
    Case 1 'LEFT CLICK - show results in bottom grid
'        Dim rsResults As ADODB.Recordset
'
'        grdResults.Clear
'        grdResults.Rows = 2
'        grdResults.FixedRows = 0
'        grdResults.Rows = 0
'        grdResults.Cols = 2
'        grdResults.FixedCols = 0
'        DoEvents
'
'        Set rsResults = New ADODB.Recordset
'        Set rsResults.ActiveConnection = TMBInvConnection
'        qsql = "SELECT * FROM EDI_in_Results"
'        qsql = qsql & " WHERE Supplier = '" & Grid.TextMatrix(WhichRow, 2) & "'"
'        qsql = qsql & " AND InvNo = '" & Grid.TextMatrix(WhichRow, 3) & "'"
'        rsResults.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
'
'        If rsResults.EOF And rsResults.BOF Then Exit Sub
'
'        Do While Not rsResults.EOF
'            grdResults.Rows = grdResults.Rows + 1
'
'            If grdResults.Rows = 1 Then
'            grdResults.ColAlignment(0) = 1
'            grdResults.ColWidth(0) = 0
'            grdResults.ColAlignment(1) = 1
'            grdResults.ColWidth(1) = grdResults.Width - 350
'            End If
'
'
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = "Result:  " & Trim(llun(rsResults!Result)) & "ED on " & Format(rsResults!CreatedDate, "DD/MM/YYYY HH:MM:SS") & " by " & Trim(llun(rsResults!CreatedBy))
'            grdResults.Rows = grdResults.Rows + 1
'
'            If Trim(llun(rsResults!Status)) = "PASS_NEW" Then
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = "Status:  PASSED (NEW) on " & Format(rsResults!ModifiedDate, "DD/MM/YYYY HH:MM:SS") & " by " & Trim(llun(rsResults!ModifiedBy))
'            Else
'                grdResults.TextMatrix(grdResults.Rows - 1, 1) = "Status:  " & Trim(llun(rsResults!Status)) & "ED on " & Format(rsResults!ModifiedDate, "DD/MM/YYYY HH:MM:SS") & " by " & Trim(llun(rsResults!ModifiedBy))
'            End If
'
'            grdResults.Rows = grdResults.Rows + 1
'
'            If Trim(llun(rsResults!Failure1)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure1))
'            End If
'
'            If Trim(llun(rsResults!Failure2)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure2))
'            End If
'
'            If Trim(llun(rsResults!Failure3)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure3))
'            End If
'
'            If Trim(llun(rsResults!Failure4)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure4))
'            End If
'
'            If Trim(llun(rsResults!Failure5)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure5))
'            End If
'
'            If Trim(llun(rsResults!Failure6)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure6))
'            End If
'
'            If Trim(llun(rsResults!Failure7)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure7))
'            End If
'
'            If Trim(llun(rsResults!Failure8)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure8))
'            End If
'
'            If Trim(llun(rsResults!Failure9)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure9))
'            End If
'
'            If Trim(llun(rsResults!Failure10)) <> "" Then
'            grdResults.Rows = grdResults.Rows + 1
'            grdResults.TextMatrix(grdResults.Rows - 1, 1) = Trim(llun(rsResults!Failure10))
'            End If
'
'            DoEvents
'            rsResults.MoveNext
'        Loop
'        DoEvents
End Select

End Sub



Private Sub mnuImportThisInvoice_Click()

Dim wrkSupplier As String
Dim wrkInvoice As String

wrkSupplier = Grid.TextMatrix(Grid.Row, 2)
wrkInvoice = Grid.TextMatrix(Grid.Row, 3)
DoEvents

Call SelectPrinter
If PrintOK = False Then Exit Sub

gboolValidateOnly = False

'If you change IMPORT in next statement change the select statement in EDIHeaderPrint
Call EDIInvoiceCheck("IMPORT", wrkSupplier, wrkInvoice)

cmdRefresh_Click

End Sub

Private Sub mnuNewQuery_Click()
On Error GoTo CheckError

Dim rsSalespersonSearch As ADODB.Recordset
Dim rsTwinSearch As ADODB.Recordset
Dim rsSupplierSearch As ADODB.Recordset

Dim wrkSalesperson As String
Dim wrkCustomer As String
Dim wrkSupplier As String
Dim WhichListIndex As Long

frmQueries.txtOrder = Grid.TextMatrix(WhichRow, 5)
frmQueries.txtLine = ""
frmQueries.txtRev = ""

If Grid.TextMatrix(WhichRow, 5) <> "" Then
wrkSalesperson = SalespersonFromOrder(Grid.TextMatrix(WhichRow, 5))
wrkSupplier = SupplierFromOrder(Grid.TextMatrix(WhichRow, 5))
Else
    wrkSalesperson = ""
    wrkSupplier = ""
End If
DoEvents

'SALESPERSON
Set rsSalespersonSearch = New ADODB.Recordset
Set rsSalespersonSearch.ActiveConnection = TMBConnection
qsql = "SELECT SLPRSNID, ADDRESS3, VENDORID FROM RM00301"
qsql = qsql & " WHERE SLPRSNID = '" & wrkSalesperson & "'"
rsSalespersonSearch.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

frmQueries.cboSalesperson.ListIndex = -1
For WhichListIndex = 0 To frmQueries.cboSalesperson.ListCount - 1
    If Right(frmQueries.cboSalesperson.List(WhichListIndex), 3) = wrkSalesperson Then
    frmQueries.cboSalesperson.ListIndex = WhichListIndex
    Exit For
    End If
Next WhichListIndex
'frmQueries.cboSalesperson = Trim(llun(rsOrderSearch!Salesperson1))

If frmQueries.cboSalesperson.ListIndex < 0 Then
frmQueries.cboSalesperson.AddItem Trim(llun(rsSalespersonSearch!ADDRESS3)) & " - " & Trim(llun(rsSalespersonSearch!SLPRSNID))
frmQueries.cboSalesperson = Trim(llun(rsSalespersonSearch!ADDRESS3)) & " - " & Trim(llun(rsSalespersonSearch!SLPRSNID))
DoEvents
End If


'ADMINISTRATOR
Set rsTwinSearch = New ADODB.Recordset
Set rsTwinSearch.ActiveConnection = TMBConnection
qsql = "SELECT SLPRSNID, ADDRESS3 FROM RM00301"
qsql = qsql & " WHERE SLPRSNID = '" & Trim(llun(rsSalespersonSearch!vendorID)) & "'"
rsTwinSearch.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

frmQueries.cboAdmin.ListIndex = -1
For WhichListIndex = 0 To frmQueries.cboAdmin.ListCount - 1
    If Right(frmQueries.cboAdmin.List(WhichListIndex), 3) = Trim(llun(rsSalespersonSearch!vendorID)) Then
    frmQueries.cboAdmin.ListIndex = WhichListIndex
    Exit For
    End If
Next WhichListIndex

If frmQueries.cboAdmin.ListIndex < 0 Then
frmQueries.cboAdmin.AddItem Trim(llun(rsTwinSearch!ADDRESS3)) & " - " & Trim(llun(rsTwinSearch!SLPRSNID))
frmQueries.cboAdmin = Trim(llun(rsTwinSearch!ADDRESS3)) & " - " & Trim(llun(rsTwinSearch!SLPRSNID))
DoEvents
End If
''SALESPERSON
'If txtOrder <> "" Then
'wrkSalesperson = SalespersonFromOrder(txtOrder)
'frmQueries.cboSalesperson = wrkSalesperson
'Else
'    frmQueries.cboSalesperson.ListIndex = -1
'End If
'DoEvents
'
''ADMINISTRATOR
'If wrkSalesperson <> "" Then
'Set rsTwinSearch = New ADODB.Recordset
'Set rsTwinSearch.ActiveConnection = TMBConnection
'qsql = "SELECT VENDORID FROM RM00301"
'qsql = qsql & " WHERE SLPRSNID = '" & wrkSalesperson & "'"
'rsTwinSearch.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
'DoEvents
'
'frmQueries.cboAdmin.ListIndex = -1
'    For WhichListIndex = 0 To frmQueries.cboAdmin.ListCount - 1
'        If Right(frmQueries.cboAdmin.List(WhichListIndex), 3) = Trim(llun(rsTwinSearch!vendorID)) Then
'        frmQueries.cboAdmin.ListIndex = WhichListIndex
'        Exit For
'        End If
'    Next WhichListIndex
'End If

frmQueries.txtCallOff = Grid.TextMatrix(WhichRow, 6)
frmQueries.txtSuffix = ""
DoEvents

frmQueries.txtInvoiceNo = Grid.TextMatrix(WhichRow, 3)
frmQueries.txtAdvice = Grid.TextMatrix(WhichRow, 13)
frmQueries.dtpDelDate.value = Grid.TextMatrix(WhichRow, 4)
frmQueries.dtpInvDate.value = Grid.TextMatrix(WhichRow, 4)
frmQueries.dtpRecDate.value = Format(Now, "DD/MM/YYYY")
DoEvents

'CUSTOMER
If Grid.TextMatrix(WhichRow, 3) <> "" Then
wrkCustomer = CustomerFromOrder(Grid.TextMatrix(WhichRow, 5))
frmQueries.txtCustomer = wrkCustomer
Else
    frmQueries.txtCustomer = ""
End If
DoEvents

'SUPPLIER
If wrkSupplier <> "" Then
    frmQueries.cboSupplier.ListIndex = -1
    For WhichListIndex = 0 To frmQueries.cboSupplier.ListCount - 1
        'debug.print Right(frmQueries.cboSupplier.List(WhichListIndex), 10)
        If Right(frmQueries.cboSupplier.List(WhichListIndex), 10) = wrkSupplier Then
        frmQueries.cboSupplier.ListIndex = WhichListIndex
        Exit For
        End If
    Next WhichListIndex
Else
    frmQueries.cboSupplier.ListIndex = -1
End If
DoEvents

If frmQueries.cboSupplier.ListIndex = -1 Then
frmQueries.cboSupplier.AddItem wrkSupplier
frmQueries.cboSupplier.ListIndex = frmQueries.cboSupplier.ListCount - 1
frmQueries.cboSupplier.Enabled = True
MsgBox "RESELECT SUPPLIER NOW!"
End If
DoEvents
'wrkSupplier = SupplierFromOrder(txtOrder)
'frmQueries.txtSupplier = wrkSupplier

frmQueries.txtQueryNo = "NEW"
frmQueries.txtBranch = gstrBranchNumber
DoEvents

Call mnuValidateThisInvoice_Click

frmQueries.Show vbModal

Exit Sub

CheckError:

If ERR = 383 Then
ERR.Clear
frmQueries.cboSalesperson.AddItem wrkSalesperson
frmQueries.cboSalesperson = wrkSalesperson
Resume Next
Else
    MsgBox ERR & " - " & ERR.Description
End If

End Sub

Private Sub mnuPrintAndDeleteThisInvoice_Click()

Dim wrkSupplier As String
Dim wrkInvoice As String
Dim wrkResult As String

wrkSupplier = Grid.TextMatrix(Grid.Row, 2)
wrkInvoice = Grid.TextMatrix(Grid.Row, 3)
DoEvents

If Not IsNumeric(wrkInvoice) Then
    If Left(Trim(wrkInvoice), 9) <> "AVONMOUTH" And Left(Trim(wrkInvoice), 8) <> "LOANHEAD" And Left(Trim(wrkInvoice), 10) <> "MOTHERWELL" And Left(Trim(wrkInvoice), 11) <> "CUMBERNAULD" Then
    wrkInvoice = Trim(Left(wrkInvoice, 13))
    End If
End If

'Print the invoice
'If you change PRINT in next statement change the select statement in EDIHeaderPrint
Call printEDIinvoice(wrkSupplier, wrkInvoice, "PRINT")
Printer.EndDoc

'Delete the invoice
Call EDIInvoiceDelete(wrkSupplier, wrkInvoice)

wrkResult = "PRINT"
Call UpdateResultsTable(wrkSupplier, "", wrkInvoice, "", "", 0, "", "", wrkResult, "", "", "", "", "", "", "", "", "", "", "", True)

If Grid.Rows > 2 Then
Grid.RemoveItem (Grid.Row)
Else
    Grid.Rows = Grid.Rows + 1
    Grid.RemoveItem (Grid.Row)
End If
DoEvents

'cmdRefresh_Click

End Sub

Private Sub mnuUpdateInvoice_Click()

'OPENED UP TO ALL AS PER TORI MCFADDEN 13/11/2019
'If DBUser <> "SEJ" And DBUser <> "VLW" And DBUser <> "EJP" And DBUser <> "CIM" Then
'MsgBox "AUTHORISATION ERROR!" & Chr(10) & Chr(10) & "You do not currently have authorisation for this, please speak to IT.", vbExclamation, "Please note...."
'Exit Sub
'End If

txtUpdateRow = WhichRow
DoEvents

BPEDIUpdate.Show vbModal
DoEvents

End Sub

Private Sub mnuValidateThisInvoice_Click()

Dim wrkBranch As String
Dim wrkSupplier As String
Dim wrkInvoice As String

wrkBranch = GetBranchLettersFromNumber(Grid.TextMatrix(Grid.Row, 0))
wrkSupplier = Grid.TextMatrix(Grid.Row, 2)
wrkInvoice = Grid.TextMatrix(Grid.Row, 3)
DoEvents

Call SetPrinterToBullzip
DoEvents
Call SetupBullzip("", wrkBranch & "_EDI_Inv_Val_" & Format(Now, "YYYYMMDDHHMMSS"))
DoEvents

gboolValidateOnly = True
menu.txtProgress.Visible = True

'If you change VALIDATION in next statement change the select statement in EDIHeaderPrint
Call EDIInvoiceCheck(gconstVALIDATION, wrkSupplier, wrkInvoice)

MsgBox "VALIDATION COMPLETE" & Chr(10) & Chr(10) & "Your validation results have been emailed to you, if you are unable to find them please contact IT immediately." & Chr(10) & Chr(10) & "You can now carry on to step 2 and import." & Chr(10) & Chr(10) & "Any validation failures will need to be resolved according to the email and re-imported using this screen.", vbInformation, "Please note...."

menu.txtProgress.Visible = False
Screen.MousePointer = 1
DoEvents

cmdRefresh_Click

End Sub


