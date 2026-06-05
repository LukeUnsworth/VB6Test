VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSComCt2.ocx"
Begin VB.Form menu 
   Caption         =   "Taylor Maxwell Brick Invoicing System"
   ClientHeight    =   9165
   ClientLeft      =   225
   ClientTop       =   870
   ClientWidth     =   19785
   Icon            =   "menu.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9165
   ScaleWidth      =   19785
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command11 
      Caption         =   "Delivery Export Report"
      Height          =   1215
      Left            =   8040
      TabIndex        =   46
      Top             =   5880
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Printing PDF"
      Height          =   720
      Left            =   13500
      TabIndex        =   45
      Top             =   6075
      Visible         =   0   'False
      Width           =   2280
   End
   Begin VB.Frame fraInvCrCount 
      BorderStyle     =   0  'None
      Height          =   3270
      Left            =   45
      TabIndex        =   28
      Top             =   2205
      Visible         =   0   'False
      Width           =   15000
      Begin VB.CommandButton cmdInvCrCountExcel 
         Caption         =   "Excel"
         Height          =   300
         Left            =   8370
         TabIndex        =   41
         Top             =   105
         Width           =   1335
      End
      Begin VB.CommandButton cmdInvCrCountClose 
         Caption         =   "X"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   14685
         TabIndex        =   40
         Top             =   105
         Width           =   300
      End
      Begin VB.CommandButton cmdMore 
         Caption         =   ">"
         Height          =   300
         Left            =   14265
         TabIndex        =   39
         Top             =   105
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.CommandButton cmdWhat 
         Caption         =   "?"
         Height          =   300
         Left            =   13965
         TabIndex        =   38
         Top             =   105
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.CommandButton cmdLess 
         Caption         =   "<"
         Height          =   300
         Left            =   13665
         TabIndex        =   37
         Top             =   105
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.ComboBox cboInvCrCount 
         Height          =   315
         Left            =   735
         Style           =   2  'Dropdown List
         TabIndex        =   35
         Top             =   105
         Width           =   2505
      End
      Begin MSComCtl2.DTPicker dtpInvCrCountFrom 
         Height          =   315
         Left            =   3795
         TabIndex        =   31
         Top             =   105
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   146276353
         CurrentDate     =   41443
      End
      Begin MSFlexGridLib.MSFlexGrid grdInvCrCount 
         Height          =   7800
         Left            =   120
         TabIndex        =   30
         Top             =   660
         Width           =   14895
         _ExtentX        =   26273
         _ExtentY        =   13758
         _Version        =   393216
      End
      Begin VB.CommandButton cmdInvCrCountRefresh 
         Caption         =   "Refresh"
         Height          =   300
         Left            =   6930
         TabIndex        =   29
         Top             =   105
         Width           =   1335
      End
      Begin MSComCtl2.DTPicker dtpInvCrCountTo 
         Height          =   315
         Left            =   5505
         TabIndex        =   32
         Top             =   105
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   146276353
         CurrentDate     =   41443
      End
      Begin VB.Label lblEDI 
         Caption         =   "Numbers OUTSIDE [ ] are totals, numbers INSIDE [ ] are the EDI part of the totals"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   9960
         TabIndex        =   42
         Top             =   165
         Width           =   4770
      End
      Begin VB.Label lblFromTo 
         Caption         =   "From"
         Height          =   285
         Index           =   2
         Left            =   3330
         TabIndex        =   36
         Top             =   165
         Width           =   705
      End
      Begin VB.Label lblFromTo 
         Alignment       =   2  'Center
         Caption         =   "To"
         Height          =   285
         Index           =   1
         Left            =   4965
         TabIndex        =   34
         Top             =   165
         Width           =   675
      End
      Begin VB.Label lblFromTo 
         Caption         =   "Show"
         Height          =   285
         Index           =   0
         Left            =   210
         TabIndex        =   33
         Top             =   165
         Width           =   705
      End
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Import Euler IDs"
      Height          =   735
      Left            =   12360
      TabIndex        =   43
      Top             =   720
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ListBox lstUnprintedSP 
      Height          =   2790
      Left            =   2115
      TabIndex        =   24
      Top             =   4155
      Width           =   1515
   End
   Begin VB.ListBox lstUnpostedBP 
      Height          =   2595
      Left            =   5865
      TabIndex        =   23
      Top             =   570
      Width           =   1515
   End
   Begin VB.ListBox lstUnpostedSP 
      Height          =   2595
      Left            =   2115
      TabIndex        =   22
      Top             =   570
      Width           =   1515
   End
   Begin VB.CommandButton cmdUnprinted 
      Caption         =   "Click HERE to refresh the list of UNPRINTED SP batches"
      Height          =   300
      Left            =   135
      TabIndex        =   21
      Top             =   3735
      Width           =   7095
   End
   Begin VB.CommandButton cmdUnposted 
      Caption         =   "Click HERE to refresh the list of branches that have UNPOSTED SP and BP batches"
      Height          =   300
      Left            =   150
      TabIndex        =   20
      Top             =   150
      Width           =   7230
   End
   Begin VB.TextBox txtSlEndDate 
      Height          =   315
      Left            =   4725
      Locked          =   -1  'True
      TabIndex        =   8
      Top             =   7560
      Width           =   1335
   End
   Begin VB.PictureBox picLogo 
      Height          =   315
      Left            =   4695
      ScaleHeight     =   255
      ScaleWidth      =   255
      TabIndex        =   19
      Top             =   3300
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Change NON TRADE VAT codes"
      Height          =   615
      Left            =   9840
      TabIndex        =   18
      Top             =   6480
      Visible         =   0   'False
      Width           =   2655
   End
   Begin VB.CommandButton cmdincome 
      Appearance      =   0  'Flat
      Caption         =   "Income"
      Height          =   615
      Left            =   5160
      TabIndex        =   17
      Top             =   5760
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Create BPExpectedFromAgent"
      Height          =   1095
      Left            =   8640
      TabIndex        =   16
      Top             =   480
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Command6"
      Height          =   1215
      Left            =   9960
      TabIndex        =   15
      Top             =   1800
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.CommandButton Command5 
      Caption         =   "XMLtest"
      Height          =   495
      Left            =   9720
      TabIndex        =   14
      Top             =   4440
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdXMLTest 
      Caption         =   "Dont use"
      Height          =   615
      Left            =   9720
      TabIndex        =   13
      Top             =   3600
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtProgress 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      Height          =   615
      Left            =   4560
      TabIndex        =   12
      Top             =   1560
      Visible         =   0   'False
      Width           =   3975
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Find first Call-off for an Order"
      Height          =   495
      Left            =   4680
      TabIndex        =   11
      Top             =   2400
      Visible         =   0   'False
      Width           =   2655
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Show Invoice Date"
      Height          =   315
      Left            =   11670
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   7545
      Width           =   1650
   End
   Begin VB.TextBox txtSLPeriod1EndDate 
      Height          =   315
      Left            =   3420
      TabIndex        =   9
      Top             =   7560
      Width           =   1335
   End
   Begin VB.TextBox txtSLStartDate 
      Height          =   315
      Left            =   2115
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   7560
      Width           =   1335
   End
   Begin VB.TextBox txtPLEndDate 
      Height          =   315
      Left            =   9990
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   7560
      Width           =   1335
   End
   Begin VB.TextBox txtPLStartDate 
      Height          =   315
      Left            =   8685
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   7560
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog CmDialog1 
      Left            =   11160
      Top             =   0
      _ExtentX        =   688
      _ExtentY        =   688
      _Version        =   393216
   End
   Begin VB.ListBox lstInvoice 
      Appearance      =   0  'Flat
      Height          =   420
      Left            =   5715
      TabIndex        =   2
      Top             =   3585
      Visible         =   0   'False
      Width           =   2235
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Change Salesperson to Director"
      Height          =   492
      Left            =   4560
      TabIndex        =   1
      Top             =   960
      Visible         =   0   'False
      Width           =   2532
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Test trnlogbp find"
      Height          =   492
      Left            =   4560
      TabIndex        =   0
      Top             =   360
      Visible         =   0   'False
      Width           =   2532
   End
   Begin VB.CommandButton cmdInvoiceQueries 
      BackColor       =   &H000000FF&
      Caption         =   "Invoice Queries"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   150
      Style           =   1  'Graphical
      TabIndex        =   44
      Top             =   7065
      Width           =   7200
   End
   Begin VB.Label lblUnprintedSP 
      Caption         =   "UNPRINTED SP Batches:"
      Height          =   675
      Left            =   150
      TabIndex        =   27
      Top             =   4200
      Width           =   2250
   End
   Begin VB.Label lblUnpostedBP 
      Caption         =   "UNPOSTED BP Batches:"
      Height          =   675
      Left            =   3945
      TabIndex        =   26
      Top             =   600
      Width           =   2250
   End
   Begin VB.Label lblUnpostedSP 
      Caption         =   "UNPOSTED SP Batches:"
      Height          =   675
      Left            =   150
      TabIndex        =   25
      Top             =   600
      Width           =   2250
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Sales Ledger Open Dates:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   7605
      Width           =   2175
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Purchase Ledger Open Dates:"
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   6405
      TabIndex        =   5
      Top             =   7605
      Width           =   2535
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuExit 
         Caption         =   "E&xit"
      End
      Begin VB.Menu mnulogin 
         Caption         =   "&Login"
      End
      Begin VB.Menu mnuSwBr 
         Caption         =   "&Switch Branch"
      End
   End
   Begin VB.Menu mnuspi 
      Caption         =   "&SP Invoicing"
      Begin VB.Menu mnuraisespinv 
         Caption         =   "&Raise SP Invoice"
      End
      Begin VB.Menu mnuSPSPInvMain 
         Caption         =   "Raise SP Price Addendum Invoice"
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuSPMumpSumInvoice 
         Caption         =   "R&aise SP Lump Sum Invoice"
      End
      Begin VB.Menu mnuPostSPInvoices 
         Caption         =   "&Create SP Invoice Batch (Post)"
      End
      Begin VB.Menu mnuPrintInv 
         Caption         =   "Pr&int SP Invoice Batch"
      End
      Begin VB.Menu rprint 
         Caption         =   "R&eprint SP Invoice Batch"
      End
      Begin VB.Menu mnuInvReprint 
         Caption         =   "Reprint an invoice"
      End
      Begin VB.Menu mnuInvoiceSummary 
         Caption         =   "Print Summary Invoices"
         Visible         =   0   'False
      End
      Begin VB.Menu wiqqi 
         Caption         =   "-"
      End
      Begin VB.Menu rspfiv 
         Caption         =   "Raise Pr&o Forma Invoice"
      End
      Begin VB.Menu reviewproforma 
         Caption         =   "Review Pro Forma Invoices"
      End
      Begin VB.Menu printproforma 
         Caption         =   "Print Pro Forma Invoice"
      End
      Begin VB.Menu mnuProFormaInvRep 
         Caption         =   "Pro Forma Invoice Report"
      End
      Begin VB.Menu qeewqff 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSPFreeform 
         Caption         =   "Enter Freeform &SP Invoice"
      End
      Begin VB.Menu mnuPrintFreeSPInv 
         Caption         =   "Print Freeform SP Invoice"
      End
      Begin VB.Menu mnuReprintFreeInv 
         Caption         =   "Reprint Freeform SP Invoice"
      End
      Begin VB.Menu b53542 
         Caption         =   "-"
      End
      Begin VB.Menu mnuOpenCoff 
         Caption         =   "Open &Call Offs"
      End
      Begin VB.Menu mnuPrintSummInv 
         Caption         =   "Print SP Summary"
      End
   End
   Begin VB.Menu mnuBPInv 
      Caption         =   "&BP Invoicing"
      Begin VB.Menu mnuEnterBPInvoice 
         Caption         =   "&Enter BP Invoice"
      End
      Begin VB.Menu PostBPInvoices 
         Caption         =   "&Create BP Invoice Batch (Post)"
      End
      Begin VB.Menu mnuAddenInvEnt 
         Caption         =   "Enter Supplier Invoice against &Undercharge"
      End
      Begin VB.Menu mnuSuppChgInvoice 
         Caption         =   "Enter &Haulier Invoice"
      End
      Begin VB.Menu mnuBPAddSvcInv 
         Caption         =   "Enter Haulier Invoice against Undercharge"
      End
      Begin VB.Menu mnju554421ee 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFFBPInv 
         Caption         =   "Enter &Freeform BP Invoice"
      End
      Begin VB.Menu mnuSEJLine 
         Caption         =   "-"
      End
      Begin VB.Menu mnuUndercharge 
         Caption         =   "Create Undercharge"
      End
      Begin VB.Menu dsa 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSupplrContact 
         Caption         =   "&Supplier Contacts"
      End
   End
   Begin VB.Menu mnuSPCredits 
      Caption         =   "SP &Credits"
      Begin VB.Menu mnuEnterSPCredit 
         Caption         =   "Enter SP Credit Note from &Invoice"
      End
      Begin VB.Menu mnuEnterSPOrderCredit 
         Caption         =   "Enter SP Credit Note from &Order"
      End
      Begin VB.Menu mnuPostSPCredits 
         Caption         =   "&Create SP Credit Note Batch (Post)"
      End
      Begin VB.Menu mnuPrintSPCreditNotes 
         Caption         =   "P&rint SP Credit Notes"
      End
      Begin VB.Menu mnuReprintSPCredits 
         Caption         =   "Repr&int SP Credit Notes"
      End
      Begin VB.Menu mnu65 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFFSSPC 
         Caption         =   "Enter Freefrorm SP Credit Note"
      End
      Begin VB.Menu mnuPrintFFSPC 
         Caption         =   "Print Freeform SP Credit Note"
      End
      Begin VB.Menu mnuReprintSPFFc 
         Caption         =   "Reprint Freeform SP Credit Note"
      End
   End
   Begin VB.Menu mnuBPCredits 
      Caption         =   "BP C&redits"
      Begin VB.Menu mnubpcreditnote 
         Caption         =   "Enter BP &Credit Note"
      End
      Begin VB.Menu mnuFFBPCR 
         Caption         =   "Enter &Freeform BP Credit Note"
      End
      Begin VB.Menu mnuBreak7482 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEnterDebitNote 
         Caption         =   "Create BP Debit Note from &Invoice"
      End
      Begin VB.Menu mnuEnterDebitNoteOrder 
         Caption         =   "Create BP Debit Note from &Order"
      End
      Begin VB.Menu mnuMoneyHeldDebitNote 
         Caption         =   "Create &Money Held Debit Note"
      End
      Begin VB.Menu mnuExtraDiscDebitNote 
         Caption         =   "Create E&xtra Discount Debit Note"
      End
      Begin VB.Menu rqrwq42 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPrintBPDB 
         Caption         =   "&Print BP Debit Note"
      End
      Begin VB.Menu mnureprintBPDB 
         Caption         =   "R&eprint BP Debit Note"
      End
      Begin VB.Menu ewrrew33 
         Caption         =   "-"
      End
      Begin VB.Menu mnuReverseBPDebitNote 
         Caption         =   "Debit Note refused by supplier"
      End
   End
   Begin VB.Menu mnuBranchInvoiceOptions 
      Caption         =   "&Invoice Options"
      Begin VB.Menu mnuBranchRaiseProFormaInvoice 
         Caption         =   "Raise Pro Forma Invoice"
      End
      Begin VB.Menu mnuBranchReviewProFormaInvoices 
         Caption         =   "Review Pro Forma Invoices"
      End
      Begin VB.Menu mnuBranchProFormaInvRep 
         Caption         =   "Pro Forma Invoice Report"
      End
   End
   Begin VB.Menu mnuBranch 
      Caption         =   "&Print Options"
      Begin VB.Menu mnuOneInvoice 
         Caption         =   "Reprint an invoice"
      End
      Begin VB.Menu mnuOneCredit 
         Caption         =   "Reprint a Credit Note"
      End
      Begin VB.Menu mnuBranchInvoices 
         Caption         =   "R&eprint SP Invoice Batch"
      End
      Begin VB.Menu mnuBranchCredits 
         Caption         =   "Repr&int SP Credit Note Batch"
      End
      Begin VB.Menu mnuBranchPrintProForma 
         Caption         =   "Print Pro-Forma Invoice"
      End
      Begin VB.Menu mnuFindMeAnInvoiceBatch 
         Caption         =   "Find a batch for an invoice"
      End
      Begin VB.Menu mnuFindMeACreditNoteBatch 
         Caption         =   "Find a batch for a Credit Note"
      End
      Begin VB.Menu mnuFindSupplierInfo 
         Caption         =   "Find Invoice Information"
      End
   End
   Begin VB.Menu mnuSupervisor 
      Caption         =   "Supervisor Options"
      Begin VB.Menu mnuResetPrintStatus 
         Caption         =   "Reset print status options"
         Begin VB.Menu mnuresetSPInv 
            Caption         =   "Reset Invoice Batch to Originals"
         End
         Begin VB.Menu mnuresetCR 
            Caption         =   "Reset Credit Note Batch to Originals"
         End
         Begin VB.Menu mnuresetSPFFInv 
            Caption         =   "Reset Freeform Invoice to Original"
         End
         Begin VB.Menu mnuresetSPFFCR 
            Caption         =   "Reset Freeform Credit Note to Original"
         End
      End
      Begin VB.Menu mnuFindOptions 
         Caption         =   "Find Options"
         Begin VB.Menu mnuUnprintedInvoices 
            Caption         =   "Find Unprinted Invoice Batches"
         End
         Begin VB.Menu mnuFindABatch 
            Caption         =   "Find the batch to which an invoice belongs"
         End
         Begin VB.Menu mnufred 
            Caption         =   "Find the batch to which a credit note belongs"
         End
      End
      Begin VB.Menu mnuPrintOptions 
         Caption         =   "Special Print Options"
         Begin VB.Menu mnuInvoiceX 
            Caption         =   "Print all invoices between 2 dates"
         End
      End
      Begin VB.Menu mnuDeleteOptions 
         Caption         =   "Delete Options"
         Begin VB.Menu delbpuc 
            Caption         =   "&Delete Pending Undercharge "
         End
         Begin VB.Menu mnuDeleteSiDetPend 
            Caption         =   "Delete BP awaited where no supplier invoice received"
         End
         Begin VB.Menu mnuDeleteSiDetPendHaul 
            Caption         =   "Delete Haulage awaited where no Haulier invoice received"
         End
         Begin VB.Menu mnuDeleteBPDebit 
            Caption         =   "Delete old Debit Note "
         End
      End
      Begin VB.Menu mnuCountInvoics 
         Caption         =   "Count Invoices"
      End
      Begin VB.Menu mnuAdjustBP 
         Caption         =   "Adjust theoretical BPs"
      End
      Begin VB.Menu mnuCallOffDeduct 
         Caption         =   "Deduct an SP Batch from Call-Offs"
      End
      Begin VB.Menu mnuITProblems 
         Caption         =   "IT Troubleshooting"
         Begin VB.Menu mnuMissingSPInvoices 
            Caption         =   "Find missing SP invoice numbers"
         End
         Begin VB.Menu mnuBPNoSP 
            Caption         =   "Find BPs with no SP"
         End
      End
      Begin VB.Menu mnuHaulagePending 
         Caption         =   "Recreate SP Pending Haulier Invoice"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuMoveInvoiceSpacer 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMoveInvoice 
         Caption         =   "Move Invoice From Call-Off To Call-Off"
      End
   End
   Begin VB.Menu mnuStatementOptions 
      Caption         =   "Email Statements"
      Begin VB.Menu mnuPrintStatements 
         Caption         =   "Facades"
      End
      Begin VB.Menu mnuPrintStatementsV 
         Caption         =   "Vobster"
      End
   End
   Begin VB.Menu mnuAgents 
      Caption         =   "Agents"
      Begin VB.Menu mnuAgentsMakeSchedule 
         Caption         =   "Create Schedule"
      End
      Begin VB.Menu mnuAgentsPrintSchedule 
         Caption         =   "Print Schedule"
      End
      Begin VB.Menu mnuAgentsDeleteSchedule 
         Caption         =   "Uninvoiced Schedules awaiting Agent Invoice"
      End
      Begin VB.Menu mnuAgentPrintAccruals 
         Caption         =   "Print Accruals for all branches"
      End
      Begin VB.Menu mnuAgentInvoiceList 
         Caption         =   "List Agents Invoices"
      End
   End
   Begin VB.Menu mnuRemoveHolds 
      Caption         =   "Remove Holds"
   End
   Begin VB.Menu mnuReports 
      Caption         =   "Reports"
      Begin VB.Menu mnuCorium1 
         Caption         =   "Corium"
         Begin VB.Menu mnuCoriumOrders 
            Caption         =   "Orders"
         End
         Begin VB.Menu mnuCoriumInvoices 
            Caption         =   "Invoices"
         End
      End
      Begin VB.Menu mnuJohnNolan 
         Caption         =   "John Nolan"
         Begin VB.Menu mnuJohnNolanOrders 
            Caption         =   "Orders"
         End
         Begin VB.Menu mnuJohnNolanInvoices 
            Caption         =   "Invoices"
         End
      End
      Begin VB.Menu mnuWolseley 
         Caption         =   "Wolseley"
      End
      Begin VB.Menu mnuYardStock 
         Caption         =   "Yard Stock"
      End
      Begin VB.Menu mnuPackagingWaste 
         Caption         =   "Packaging Waste"
      End
      Begin VB.Menu mnuInsurance 
         Caption         =   "Insurance"
         Begin VB.Menu mnuInsuranceHaulierSpreadsheet 
            Caption         =   "Sales delivered by Haulier"
         End
         Begin VB.Menu mnuInsuranceWorksSpreadsheet 
            Caption         =   "Sales delivered by works"
         End
         Begin VB.Menu mnuInsuranceCollectedSpreadsheet 
            Caption         =   "Sales Collected "
         End
         Begin VB.Menu mnuInsuranceYardDeliveriespreadsheet 
            Caption         =   "Deliveries from our Yards"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuInsuranceTotals 
            Caption         =   "Totals for Turnover numbers"
         End
         Begin VB.Menu mnuInsuranceExports 
            Caption         =   "Exports"
         End
      End
      Begin VB.Menu mnuDeliveryPerformance 
         Caption         =   "Delivery Performance"
      End
      Begin VB.Menu mnuDifferentMonths 
         Caption         =   "SP && BP In Different Months"
      End
      Begin VB.Menu mnuMissing 
         Caption         =   "Missing Customer email addresses"
         Begin VB.Menu mnuMissingEmailAddresses 
            Caption         =   "Invoice and payment email addresses"
         End
         Begin VB.Menu mnuMissingStatementEmailAddresses 
            Caption         =   "Statement emal addresses"
         End
         Begin VB.Menu mnuMissingInvoiceEmailAddresses 
            Caption         =   "Invoice email addresses"
         End
      End
      Begin VB.Menu mnuSalespersonSplits 
         Caption         =   "Inter Branch Transfers - Salesperson Splits"
      End
      Begin VB.Menu mnuManRet 
         Caption         =   "Managers Return"
      End
   End
   Begin VB.Menu mnuDailySalesReport 
      Caption         =   "Daily Sales Repor&t"
   End
   Begin VB.Menu mnuSearches 
      Caption         =   "Searches"
      Begin VB.Menu mnuFindOrderNumbers 
         Caption         =   "Find the order numbers on an invoice"
      End
      Begin VB.Menu mnuCallOffSearch 
         Caption         =   "Call-Off Search"
      End
   End
   Begin VB.Menu mnu_EDI 
      Caption         =   "EDI"
      Begin VB.Menu mnuShowEDIInboxes 
         Caption         =   "EDI Inbox"
         Begin VB.Menu mnuEDIview 
            Caption         =   "This Office"
         End
         Begin VB.Menu mnuEDIInboxAll 
            Caption         =   "All Offices"
         End
         Begin VB.Menu mnuEDIInboxTS 
            Caption         =   "Stock Purchases"
         End
      End
      Begin VB.Menu mnuPrintFailedInvoices 
         Caption         =   "Validate Invoices in the Inbox"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuEDI_Invoices_In 
         Caption         =   "Import Invoices from Inbox"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuEDIinPrintAndDelete 
         Caption         =   "Print Invoices and delete from Inbox"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuTSInboxSpacer 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnudash2 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnutmpInvoice 
         Caption         =   "Print tmp invoice"
         Visible         =   0   'False
      End
      Begin VB.Menu mnudash3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEDI 
         Caption         =   "EDI Outbox"
         Begin VB.Menu mnuEDIGLADED0001 
            Caption         =   "Avant Homes"
         End
         Begin VB.Menu mnuEDIBALFOU0001 
            Caption         =   "Balfour Beatty"
         End
         Begin VB.Menu mnuEDIBAMGRO0001 
            Caption         =   "BAM Nuttall "
         End
         Begin VB.Menu mnuEDIBELLWA0201 
            Caption         =   "Bellway Homes"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuEDIBEWLEY0001 
            Caption         =   "Bewley Homes"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuEDIBLOORJ0001 
            Caption         =   "Bloor Homes"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuEDICALAGR0001 
            Caption         =   "Cala Homes"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuEDIDENBUR0001 
            Caption         =   "Denbury Homes"
         End
         Begin VB.Menu mnuEDICAREYP0001 
            Caption         =   "Carey Group *** TESTING ***"
         End
         Begin VB.Menu mnuEDIGALLIF0001 
            Caption         =   "Galliford Group"
         End
         Begin VB.Menu mnuEDIGRANTS0001 
            Caption         =   "Grant && Stone"
         End
         Begin VB.Menu mnuEDIHIGGIN0001 
            Caption         =   "Higgins Construction"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuEDIHIGGIN0101 
            Caption         =   "Higgins Homes"
         End
         Begin VB.Menu mnuEDIMURPHY0001 
            Caption         =   "J Murphy & Sons Ltd"
         End
         Begin VB.Menu mnuEDISISKJO0001 
            Caption         =   "John Sisk && Son Ltd"
         End
         Begin VB.Menu mnuEDIKEEPMO0001 
            Caption         =   "Keepmoat Homes"
         End
         Begin VB.Menu mnuEDIKIERGR0001 
            Caption         =   "Kier Group"
         End
         Begin VB.Menu mnuEDILOVELL9999 
            Caption         =   "Lovell Partnership"
         End
         Begin VB.Menu mnuEDIMCCART1801 
            Caption         =   "McCarthy & Stone"
            Enabled         =   0   'False
            Visible         =   0   'False
         End
         Begin VB.Menu mnuEDIMCLAUG0001 
            Caption         =   "McLaughlin and Harvey"
         End
         Begin VB.Menu mnuEDIMORGAN1301 
            Caption         =   "Morgan Ashurst "
         End
         Begin VB.Menu mnuEDINORTHM0001 
            Caption         =   "North Midland Group"
         End
         Begin VB.Menu mnuEDITHOMAS0015 
            Caption         =   "Thomas Alexander Homes"
         End
         Begin VB.Menu mnuEDIWILLMO0102 
            Caption         =   "Willmott Dixon Construction"
         End
         Begin VB.Menu mnuEDIVINCIC0001 
            Caption         =   "Vinci Construction"
         End
         Begin VB.Menu mnuEDIINTEGR0401 
            Caption         =   "Integrated Health Projects JV"
         End
         Begin VB.Menu mnuMasterlink 
            Caption         =   "Prepare Jewson EDI Invoices"
            Enabled         =   0   'False
         End
      End
   End
   Begin VB.Menu mnuUtilities 
      Caption         =   "Utilities"
      Visible         =   0   'False
   End
   Begin VB.Menu mnuExit2 
      Caption         =   "Exit"
   End
End
Attribute VB_Name = "menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Public Function DeliveredByOurYard(Supplier, Method) As Boolean

DeliveredByOurYard = False

If Trim(Supplier) <> "TAYLOR0001" Then Exit Function


If Trim(Method) <> "DELIVERED" Then Exit Function


DeliveredByOurYard = True

End Function


Private Sub cmdInvCrCountClose_Click()

fraInvCrCount.Visible = False
DoEvents

End Sub

Private Sub cmdInvCrCountExcel_Click()

Call ExportGridToExcel(cboInvCrCount & " Created Between " & Format(dtpInvCrCountFrom.value, "DD/MM/YYYY") & " And " & Format(dtpInvCrCountTo.value, "DD/MM/YYYY"), "Numbers OUTSIDE [ ] are totals, numbers INSIDE [ ] are the EDI part of the totals", "", grdInvCrCount, "")

End Sub

Private Sub cmdInvCrCountRefresh_Click()

Dim rsInvCount As DAO.Recordset
Dim rsCrCount As DAO.Recordset
Dim rsDates As DAO.Recordset

Dim WhichRow As Integer
Dim WhichCol As Integer
Dim WhichRowTotal As Integer
Dim WhichColTotal As Integer
Dim StoreRow As Integer

Dim RowTotal As Currency
Dim ColTotal As Currency
Dim RowTotalEDI As Currency
Dim ColTotalEDI As Currency

Dim TempDate As Date
Dim wrkDateFrom As String
Dim wrkDateTo As String
Dim wrkMonthWanted As Integer

If Trim(cboInvCrCount) = "" Then
MsgBox "SELECTION ERROR!" & Chr(10) & Chr(10) & "You must select an option from the list.", vbExclamation, "Please note...."
cboInvCrCount.SetFocus
Exit Sub
End If

Screen.MousePointer = 11
DoEvents

grdInvCrCount.Rows = 3
DoEvents

'COUNT *****************************************************************************************************************************************************
TempDate = DateValue(dtpInvCrCountFrom)
WhichRow = 1

qsql = "SELECT DISTINCT CreatdDt FROM dbo_sihead "
qsql = qsql & " WHERE TMInvoiceDate >= #" & Format(TempDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMInvoiceDate < #" & Format(DateAdd("d", 1, dtpInvCrCountTo), "mm/dd/yyyy") & "#"
qsql = qsql & " ORDER BY CreatdDt ASC"
Set rsDates = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)

rsDates.MoveFirst
wrkDateFrom = Format(rsDates!CreatdDt, "DD/MM/YYYY")

rsDates.MoveLast
wrkDateTo = Format(rsDates!CreatdDt, "DD/MM/YYYY")

wrkMonthWanted = Month(TempDate)

rsDates.MoveFirst

Do While Not rsDates.EOF
    'debug.print Format(rsDates!CreatdDt, "DD/MM/YYYY")
    If Weekday(rsDates!CreatdDt) <> 1 And Weekday(rsDates!CreatdDt) <> 7 Then
    grdInvCrCount.Rows = grdInvCrCount.Rows + 1
    grdInvCrCount.TextMatrix(grdInvCrCount.Rows - 1, 1) = Format(rsDates!CreatdDt, "DD/MM/YYYY")
    End If
    rsDates.MoveNext
Loop
'Do While DateValue(TempDate) <= DateValue(dtpInvCrCountTo)
'    If Weekday(TempDate) <> 1 And Weekday(TempDate) <> 7 Then
'    grdInvCrCount.Rows = grdInvCrCount.Rows + 1
'    grdInvCrCount.TextMatrix(grdInvCrCount.Rows - 1, 1) = Format(TempDate, "DD/MM/YYYY")
'    End If
'    TempDate = TempDate + 1
'Loop
grdInvCrCount.Rows = grdInvCrCount.Rows + 1
grdInvCrCount.TextMatrix(grdInvCrCount.Rows - 1, 1) = "Total COUNT"
DoEvents

For WhichCol = 2 To grdInvCrCount.Cols - 1
ColTotal = 0
ColTotalEDI = 0
    For WhichRow = 3 To grdInvCrCount.Rows - 1
        If WhichRow = grdInvCrCount.Rows - 1 Then
        grdInvCrCount.TextMatrix(WhichRow, WhichCol) = Format(ColTotal, "0") & "    [" & Format(ColTotalEDI, "0") & "]"
        Else
            Select Case cboInvCrCount
                Case "Invoices"
                    'NOT EDI
                    qsql = "SELECT COUNT(NETVALUE) AS InvCrCount FROM dbo_sihead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    Set rsInvCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    If LlunNo(rsInvCount!InvCrCount) <> 0 Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = Format(LlunNo(rsInvCount!InvCrCount), "0")
                    ColTotal = ColTotal + LlunNo(rsInvCount!InvCrCount)
                    End If
                    Set rsInvCount = Nothing
                    DoEvents
                    'EDI
                    qsql = "SELECT COUNT(NETVALUE) AS InvCrCount FROM dbo_sihead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    qsql = qsql & " AND CreatdBy = 'EDI'"
                    Set rsInvCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    If Trim(grdInvCrCount.TextMatrix(WhichRow, WhichCol)) <> "" Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = grdInvCrCount.TextMatrix(WhichRow, WhichCol) & "    [ " & Format(LlunNo(rsInvCount!InvCrCount), "0") & " ]"
                    ColTotalEDI = ColTotalEDI + LlunNo(rsInvCount!InvCrCount)
                    End If
                    Set rsInvCount = Nothing
                    DoEvents
                Case "Credits"
                    'NOT EDI
                    qsql = "SELECT COUNT(NETVALUE) AS InvCrCount FROM dbo_spcrhead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    Set rsCrCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    If LlunNo(rsCrCount!InvCrCount) <> 0 Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = Format(LlunNo(rsCrCount!InvCrCount), "0")
                    ColTotal = ColTotal + LlunNo(rsCrCount!InvCrCount)
                    End If
                    Set rsCrCount = Nothing
                    DoEvents
                    'EDI
                    qsql = "SELECT COUNT(NETVALUE) AS InvCrCount FROM dbo_spcrhead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    qsql = qsql & " AND CreatdBy = 'EDI'"
                    Set rsCrCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    If Trim(grdInvCrCount.TextMatrix(WhichRow, WhichCol)) <> "" Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = grdInvCrCount.TextMatrix(WhichRow, WhichCol) & "    [ " & Format(LlunNo(rsCrCount!InvCrCount), "0") & " ]"
                    ColTotalEDI = ColTotalEDI + LlunNo(rsCrCount!InvCrCount)
                    End If
                    Set rsCrCount = Nothing
                    DoEvents
                Case "Invoices & Credits"
                    'NOT EDI
                    'Invoices
                    qsql = "SELECT COUNT(NETVALUE) AS InvCrCount FROM dbo_sihead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    'debug.print Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy")
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    'debug.print Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy")
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    Set rsInvCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    'Credits
                    qsql = "SELECT COUNT(NETVALUE) AS InvCrCount FROM dbo_spcrhead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    Set rsCrCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    If LlunNo(rsInvCount!InvCrCount) <> 0 Or LlunNo(rsCrCount!InvCrCount) <> 0 Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = Format(CCur(LlunNo(rsInvCount!InvCrCount)) + CCur(LlunNo(rsCrCount!InvCrCount)), "0")
                    ColTotal = ColTotal + CCur(LlunNo(rsInvCount!InvCrCount)) + CCur(LlunNo(rsCrCount!InvCrCount))
                    End If
                    Set rsInvCount = Nothing
                    Set rsCrCount = Nothing
                    DoEvents
                    'EDI
                    'Invoices
                    qsql = "SELECT COUNT(NETVALUE) AS InvCrCount FROM dbo_sihead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    qsql = qsql & " AND CreatdBy = 'EDI'"
                    Set rsInvCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    'Credits
                    qsql = "SELECT COUNT(NETVALUE) AS InvCrCount FROM dbo_spcrhead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    qsql = qsql & " AND CreatdBy = 'EDI'"
                    Set rsCrCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    If Trim(grdInvCrCount.TextMatrix(WhichRow, WhichCol)) <> "" Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = grdInvCrCount.TextMatrix(WhichRow, WhichCol) & "    [ " & Format(CCur(LlunNo(rsInvCount!InvCrCount)) + CCur(LlunNo(rsCrCount!InvCrCount)), "0") & " ]"
                    ColTotalEDI = ColTotalEDI + CCur(LlunNo(rsInvCount!InvCrCount)) + CCur(LlunNo(rsCrCount!InvCrCount))
                    End If
                    Set rsInvCount = Nothing
                    Set rsCrCount = Nothing
                    DoEvents
            End Select
        End If
    Next WhichRow
Next WhichCol
DoEvents

RowTotal = 0
RowTotalEDI = 0

For WhichRowTotal = 3 To grdInvCrCount.Rows - 1
    For WhichColTotal = 2 To grdInvCrCount.Cols - 1
        RowTotal = RowTotal + LlunNo(Left(grdInvCrCount.TextMatrix(WhichRowTotal, WhichColTotal), 4))
        'debug.print LlunNo(Replace(Replace(Right(grdInvCrCount.TextMatrix(WhichRowTotal, WhichColTotal), 6), "[", ""), "]", ""))
        RowTotalEDI = RowTotalEDI + LlunNo(Replace(Replace(Right(grdInvCrCount.TextMatrix(WhichRowTotal, WhichColTotal), 6), "[", ""), "]", ""))
    Next WhichColTotal
    grdInvCrCount.TextMatrix(WhichRowTotal, grdInvCrCount.Cols - 1) = Format(RowTotal, "0") & "    [" & Format(RowTotalEDI, "0") & "]"
    RowTotal = 0
    RowTotalEDI = 0
    DoEvents
Next WhichRowTotal
DoEvents

Set rsInvCount = Nothing
Set rsCrCount = Nothing
DoEvents

'TURNOVER **************************************************************************************************************************************************
TempDate = DateValue(dtpInvCrCountFrom)
grdInvCrCount.Rows = grdInvCrCount.Rows + 2
WhichRow = grdInvCrCount.Rows - 1
StoreRow = grdInvCrCount.Rows

rsDates.MoveFirst
Do While Not rsDates.EOF
    'debug.print Format(rsDates!CreatdDt, "DD/MM/YYYY")
    If Weekday(rsDates!CreatdDt) <> 1 And Weekday(rsDates!CreatdDt) <> 7 Then
    grdInvCrCount.Rows = grdInvCrCount.Rows + 1
    grdInvCrCount.TextMatrix(grdInvCrCount.Rows - 1, 1) = Format(rsDates!CreatdDt, "DD/MM/YYYY")
    End If
    rsDates.MoveNext
Loop
'Do While DateValue(TempDate) <= DateValue(dtpInvCrCountTo)
'    If Weekday(TempDate) <> 1 And Weekday(TempDate) <> 7 Then
'    grdInvCrCount.Rows = grdInvCrCount.Rows + 1
'    grdInvCrCount.TextMatrix(grdInvCrCount.Rows - 1, 1) = Format(TempDate, "DD/MM/YYYY")
'    End If
'    TempDate = TempDate + 1
'Loop
grdInvCrCount.Rows = grdInvCrCount.Rows + 1
grdInvCrCount.TextMatrix(grdInvCrCount.Rows - 1, 1) = "Total T/O"
DoEvents

For WhichCol = 2 To grdInvCrCount.Cols - 1
ColTotal = 0
    For WhichRow = StoreRow To grdInvCrCount.Rows - 1
        If WhichRow = grdInvCrCount.Rows - 1 Then
        grdInvCrCount.TextMatrix(WhichRow, WhichCol) = Format(ColTotal, "£#,###0")
        Else
            Select Case cboInvCrCount
                Case "Invoices"
                    qsql = "SELECT SUM(NETVALUE) AS InvCrCount FROM dbo_sihead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    Set rsInvCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    
                    If LlunNo(rsInvCount!InvCrCount) <> 0 Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = Format(rsInvCount!InvCrCount, "£#,###0")
                    ColTotal = ColTotal + LlunNo(rsInvCount!InvCrCount)
                    DoEvents
                    End If
                    DoEvents
                    Set rsInvCount = Nothing
                    DoEvents
                Case "Credits"
                    qsql = "SELECT SUM(NETVALUE) AS InvCrCount FROM dbo_spcrhead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    Set rsCrCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)
                    
                    If LlunNo(rsCrCount!InvCrCount) <> 0 Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = "-" & Format(rsCrCount!InvCrCount, "£#,###0")
                    ColTotal = ColTotal - LlunNo(rsCrCount!InvCrCount)
                    DoEvents
                    End If
                    DoEvents
                    Set rsCrCount = Nothing
                    DoEvents
                Case "Invoices & Credits"
                    qsql = "SELECT SUM(NETVALUE) AS InvCrCount FROM dbo_sihead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    Set rsInvCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)

                    qsql = "SELECT SUM(NETVALUE) AS InvCrCount FROM dbo_spcrhead "
                    qsql = qsql & " WHERE Branch = '" & grdInvCrCount.TextMatrix(1, WhichCol) & "'"
                    qsql = qsql & " AND CreatdDt >= #" & Format(grdInvCrCount.TextMatrix(WhichRow, 1), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND CreatdDt < #" & Format(DateAdd("d", 1, grdInvCrCount.TextMatrix(WhichRow, 1)), "mm/dd/yyyy") & "#"
                    qsql = qsql & " AND MONTH(TMInvoiceDate) = " & wrkMonthWanted
                    Set rsCrCount = dbCM.OpenRecordset(qsql, dbOpenSnapshot, dbSQLPassThrough)

                    If LlunNo(rsInvCount!InvCrCount) <> 0 Or LlunNo(rsCrCount!InvCrCount) <> 0 Then
                    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = Format(LlunNo(rsInvCount!InvCrCount) - LlunNo(rsCrCount!InvCrCount), "£#,###0")
                    ColTotal = ColTotal + LlunNo(rsInvCount!InvCrCount) - LlunNo(rsCrCount!InvCrCount)
                    DoEvents
                    End If
                    DoEvents
                    Set rsInvCount = Nothing
                    Set rsCrCount = Nothing
                    DoEvents
            End Select
        End If
    Next WhichRow
Next WhichCol
DoEvents

RowTotal = 0

For WhichRowTotal = StoreRow To grdInvCrCount.Rows - 1
    For WhichColTotal = 2 To grdInvCrCount.Cols - 1
        RowTotal = RowTotal + LlunNo(grdInvCrCount.TextMatrix(WhichRowTotal, WhichColTotal))
    Next WhichColTotal
    grdInvCrCount.TextMatrix(WhichRowTotal, grdInvCrCount.Cols - 1) = Format(RowTotal, "£#,###0")
    RowTotal = 0
    DoEvents
Next WhichRowTotal
DoEvents

Set rsInvCount = Nothing
Set rsCrCount = Nothing
DoEvents

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!", vbInformation, "Please note...."

End Sub

Private Sub cmdUnposted_Click()

Dim rsUnposted As Recordset

Screen.MousePointer = 11
DoEvents

'UNPOSTED SP'S
UnpostedSPs:

lstUnpostedSP.Clear
DoEvents

qsql = "SELECT DISTINCT dbo_branchNEW.branchname FROM dbo_branchNEW, dbo_siheadtmp"
qsql = qsql & " WHERE dbo_siheadtmp.Branch = dbo_branchNEW.branchcd"
qsql = qsql & " ORDER BY dbo_branchNEW.branchname"
Set rsUnposted = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsUnposted.EOF And rsUnposted.BOF Then
GoTo UnpostedBPs
End If

Do While Not rsUnposted.EOF
    lstUnpostedSP.AddItem Trim(llun(rsUnposted!branchname))
rsUnposted.MoveNext
Loop

Set rsUnposted = Nothing

'UNPOSTED BP'S
UnpostedBPs:

lstUnpostedBP.Clear
DoEvents

qsql = "SELECT DISTINCT dbo_branchNEW.branchname FROM dbo_branchNEW, dbo_piheadtmp"
qsql = qsql & " WHERE dbo_piheadtmp.Branch = dbo_branchNEW.branchcd"
qsql = qsql & " ORDER BY dbo_branchNEW.branchname"
Set rsUnposted = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsUnposted.EOF And rsUnposted.BOF Then
GoTo NoMoreUnposted
End If

Do While Not rsUnposted.EOF
    lstUnpostedBP.AddItem Trim(llun(rsUnposted!branchname))
rsUnposted.MoveNext
Loop

Set rsUnposted = Nothing

NoMoreUnposted:

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub cmdUnprinted_Click()

Dim rsUnprinted As Recordset
Dim StoreBatchNo As String

Screen.MousePointer = 11
DoEvents

'UNPRINTED SP'S
UnprintedSPs:

lstUnprintedSP.Clear
DoEvents

qsql = "SELECT DISTINCT dbo_branchNEW.branchname FROM dbo_branchNEW, dbo_spbatches"
qsql = qsql & " WHERE MID(dbo_spbatches.SPBatchNo, 4, 2) = dbo_branchNEW.branchcd"
qsql = qsql & " AND Printed = 0"
qsql = qsql & " ORDER BY dbo_branchNEW.branchname"
Set rsUnprinted = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsUnprinted.EOF And rsUnprinted.BOF Then
GoTo NoMoreUnprinted
End If

Do While Not rsUnprinted.EOF
    lstUnprintedSP.AddItem Trim(llun(rsUnprinted!branchname))
rsUnprinted.MoveNext
Loop

Set rsUnprinted = Nothing

NoMoreUnprinted:

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub Command1_Click()
Dim curWork As Currency
curWork = 0
courier (10)
qsql = "SELECT dbo_sop_header.orderno,customercodeoriginal,DelAddrCode,TMInvoiceDate,TMInvoiceNo,SPLineValGBP FROM dbo_sop_header,dbo_trnlogsp"
qsql = qsql & " WHERE dbo_sop_header.orderno = dbo_trnlogsp.orderno"
qsql = qsql & " AND dbo_sop_header.Contractor = 'WATESC0430'"
qsql = qsql & " ORDER BY dbo_sop_header.orderno,TMInvoiceDate"
Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTrnLogSP.EOF And rsTrnLogSP.BOF Then
    MsgBox "No records"
Else
    rsTrnLogSP.MoveLast
    rsTrnLogSP.MoveFirst
    
    Do Until rsTrnLogSP.EOF
    'MsgBox "records=" & rsTrnLogSP.RecordCount, , "Total=" & (rsTrnLogSP!Goods + rsTrnLogSP!Crane + rsTrnLogSP!band + rsTrnLogSP!haul)
    
    Printer.Print rsTrnLogSP!customercodeoriginal;
    Printer.CurrentX = 2000
    Printer.Print rsTrnLogSP!Orderno;
    Printer.CurrentX = 4000
    Printer.Print rsTrnLogSP!TMInvoiceDate;
    Printer.CurrentX = 6000
    Printer.Print rsTrnLogSP!TMInvoiceNo;
    Printer.CurrentX = 8000
    Printer.Print rsTrnLogSP!SPLineValGBP;
    Printer.CurrentX = 10000
    If Trim(rsTrnLogSP!DelAddrCode) <> "FROMHEADER" Then Printer.Print rsTrnLogSP!DelAddrCode;
    Printer.Print
    
    curWork = curWork + rsTrnLogSP!SPLineValGBP
    
    rsTrnLogSP.MoveNext
    Loop
    
End If
Printer.Print
Printer.CurrentX = 8000
Printer.Print curWork
Printer.EndDoc
End Sub

Private Sub cmdWhat_Click()

MsgBox grdInvCrCount.ColWidth(1)

End Sub

Private Sub cmdMore_Click()

grdInvCrCount.ColWidth(1) = grdInvCrCount.ColWidth(1) + 10
'grdInvCrCount.ColWidth(2) = grdInvCrCount.ColWidth(2) + 10
'grdInvCrCount.ColWidth(3) = grdInvCrCount.ColWidth(3) + 10
'grdInvCrCount.ColWidth(4) = grdInvCrCount.ColWidth(4) + 10
'grdInvCrCount.ColWidth(5) = grdInvCrCount.ColWidth(5) + 10
'grdInvCrCount.ColWidth(6) = grdInvCrCount.ColWidth(6) + 10
'grdInvCrCount.ColWidth(7) = grdInvCrCount.ColWidth(7) + 10
'grdInvCrCount.ColWidth(8) = grdInvCrCount.ColWidth(8) + 10
'grdInvCrCount.ColWidth(9) = grdInvCrCount.ColWidth(9) + 10
'grdInvCrCount.ColWidth(10) = grdInvCrCount.ColWidth(10) + 10
'grdInvCrCount.ColWidth(11) = grdInvCrCount.ColWidth(11) + 10
'grdInvCrCount.ColWidth(12) = grdInvCrCount.ColWidth(12) + 10

End Sub

Private Sub cmdInvoiceQueries_Click()

frmQueryEnq.Show 'vbModal

End Sub

Private Sub Command10_Click()

Printer.Print "page 1"
'Printer.NewPage
ShellExecute 0&, "Print", "c:\users\sej\desktop\tcs.docx", "", vbNullString, -1
Printer.EndDoc
DoEvents

End Sub

Private Sub Command2_Click()
Dim dteXXX As Date
gstrWork = InputBox("Enter delivery date")
If Len(Trim(gstrWork)) = 0 Then Exit Sub
dteXXX = CDate(gstrWork)
MsgBox setInvoiceDate(dteXXX), , "Invoice Date"

End Sub

Private Sub Command3_Click()
Dim salesperson As String
Dim qsql As String

salesperson = InputBox(" ", "Salesperson initials")
If salesperson = "" Then Exit Sub

qsql = "SELECT * FROM dbo_sop_header WHERE salesperson1 = '" & salesperson & "'"
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenDynaset)
If rsTemp.BOF And rsTemp.EOF Then
 MsgBox "No sop_header records for " & salesperson
 
 
 Exit Sub
End If
rsTemp.MoveLast
rsTemp.MoveFirst
MsgBox rsTemp.RecordCount, , "header records for " & salesperson

qsql = "UPDATE dbo_sop_header SET SALESPERSON1 = 'MJS' WHERE salesperson1 = '" & salesperson & "'"
dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough

qsql = "UPDATE dbo_sop_header SET SALESPERSON2 = 'MJS' WHERE salesperson2 = '" & salesperson & "'"
dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough

qsql = "UPDATE dbo_sop_header SET SALESPERSON2 = 'MJS' WHERE salesperson3 = '" & salesperson & "'"
dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough

'qsql = "UPDATE dbo_trnlogsp SET SALESPERSON1 = 'PXB' WHERE salesperson1 = '" & salesperson & "'"
'dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough

'qsql = "UPDATE dbo_trnlogsp SET SALESPERSON2 = 'PXB' WHERE salesperson2 = '" & salesperson & "'"
'dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough

MsgBox "Changed OK", , "salesperson " & salesperson

End Sub

Private Sub Command4_Click()
gstrWork = InputBox("Enter Order Number", , "ND70530")
If Len(Trim(gstrWork)) = 0 Then Exit Sub
Call getFirstCoffLineForOrder("*", UCase(gstrWork), "", "5036352058135", "STD")
If OK Then
    MsgBox rsCoffLine!coff_no & " " & rsCoffLine!date_tm_rev, , "First Call-Off for " & gstrWork
Else
    MsgBox "Damn it, Cant find any Call-Offs", vbCritical, "Order " & gstrWork
End If
End Sub










Public Sub createXMLindenttest(Nodename As String, Nodetext As String)

' create an attribute
Set xmlNode3 = xmlInvoiceBatch.createNode(2, "Fred", "Bill")
'Set xmlNode3 = xmlInvoiceBatch.createElement("FRED")
'xmlNode3 = xmlInvoiceBatch.createAttribute("tom")
If Len(Nodetext) <> 0 Then xmlNode3.Text = Nodetext




End Sub
Private Sub Command5_Click()
 
    ' Set XML version, create and write it as first line of the xml model in memory
    Set Version = xmlInvoiceBatch.createProcessingInstruction("xml", "version=""1.0""")
    xmlInvoiceBatch.appendChild Version

    ' Creates InvoiceBatch as Root element - only one allowed
    Set xmlNewElement = xmlInvoiceBatch.createElement("InvoiceBatch")
    Set xmlInvoiceBatch.documentElement = xmlNewElement
    
    gcurBatchInvoiceCount = 0
    gcurBatchInvoiceNet = 0
    gcurBatchInvoiceSettlement = 0
    gcurBatchInvoiceVAT = 0
    gcurBatchInvoiceTaxRate = -1

    ' now choose and process all invoices for this customer
    
    gstrEDIGroupCode = "MORGAN1301"
    gstrEDIVANCode = "TRADEX"

    gstrWork = "3246425"
    Call createXMLInvoice(gstrWork)

    gstrWork = "3757368"
    Call createXMLInvoice(gstrWork)
    
    gstrWork = "3757373"
    Call createXMLInvoice(gstrWork)
    
    ' now write the batch totals
    
    Call createXMLindent1("TaxBatchTrailer", "")
        Call createXMLindent2("TaxRate", Str(gcurBatchInvoiceTaxRate))
         Call createXMLAttribute2("Code", "S")
        Call createXMLindent2("NumberOfItemsAtRate", Str(gcurBatchInvoiceCount))
        Call createXMLindent2("TaxCurrency", "GBP")
        
    Call createXMLindent1("InvoiceBatchTrailer", "")
        Call createXMLindent2("NumberOfInvoices", Str(gcurBatchInvoiceCount))
        Call createXMLindent2("LineValueTotal", Str(gcurBatchInvoiceNet))
        Call createXMLindent2("SettlementDiscountTotal", Str(gcurBatchInvoiceSettlement))
        Call createXMLindent2("TaxableTotal", gcurBatchInvoiceNet - gcurBatchInvoiceSettlement)
        Call createXMLindent2("TaxTotal", Str(gcurBatchInvoiceVAT))
        Call createXMLindent2("NetPaymentTotal", gcurBatchInvoiceNet + gcurBatchInvoiceVAT - gcurBatchInvoiceSettlement)
        Call createXMLindent2("GrossPaymentTotal", gcurBatchInvoiceNet + gcurBatchInvoiceVAT)
        Call getSysNos("EDI_OUT" & gstrEDIGroupCode)
        Call createXMLindent2("BatchNumber", rsSysNos!numval)
        Call incrementSysNos("EDI_OUT" & gstrEDIGroupCode)
        Call createXMLindent2("InvoiceCurrency", "GBP")
    
    ' the xml document is still in memory at this point
    ' delete the destination file and save the new XML document in its place
    
    gstrWork = "\\tmavdfslgx.file.core.windows.net\tmfileshares\edi\Out\"
    gstrWork = gstrWork & Trim(gstrEDIGroupCode)
    gstrWork = gstrWork & "\Test.xml"
    Kill gstrWork
    xmlInvoiceBatch.Save (gstrWork)
    
    MsgBox gstrWork & " has been created", , "EDI Batch for Morgan Sindall group"
    
proc_exit:

End Sub

Private Sub Command6_Click()

' get all trnlogsp records

qsql = "SELECT OriginCountry,SupplierCodeAmended, works FROM dbo_trnlogsp "
qsql = qsql & " WHERE TMInvoiceDate > #03/31/2009#"
qsql = qsql & " AND TMInvoiceDate < #04/01/2010#"

Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenDynaset)
If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then Exit Sub

With rsTrnLogSP
Do Until .EOF
    .Edit
    !OriginCountry = CountryOfOrigin(!OriginCountry, !SupplierCodeAmended, !works)
    .Update
    .MoveNext
Loop
End With

MsgBox "Done"

End Sub

Private Sub Command7_Click()

Dim curTheoBPIncludingAgents As Currency

'MsgBox "You must select the correct branch"

StartAgain:

tmpSuppInvNo = InputBox("Please enter the Taylor Maxwell SP invoice number:", "Please note....")

If Trim(tmpSuppInvNo) = "" Then Exit Sub

If gstrBranchNumber <> Left(Trim(tmpSuppInvNo), 2) Then
MsgBox "INVOICE NUMBER ERROR!" & Chr(10) & Chr(10) & "Invoice " & Trim(tmpSuppInvNo) & " is not valid for " & gstrBranchName & ".", vbExclamation, "Please note...."
GoTo StartAgain
End If

'tmpSuppInvNo = "4744916"

qsql = "SELECT * FROM dbo_sihead WHERE tminvoiceno='" & tmpSuppInvNo & "'"
Set rsSIHeadtmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSIHeadtmp.EOF Or rsSIHeadtmp.BOF Then
    MsgBox "a"
End If

' is it a freeform invoice ?
qsql = "SELECT * FROM dbo_sidet WHERE tminvoiceno='" & tmpSuppInvNo & "'"
Set rsSIDettmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSIDettmp.EOF Or rsSIDettmp.BOF Then
    MsgBox "b"
End If




  
With rsSIDettmp
    .MoveFirst
    Do Until .EOF
        Call getOrderHeader(!Orderno)
        ' get the sop line
        Call getOrderLineByLine(!Orderno, !Line)
        If Not OK Then
            MsgBox "No order line"
        End If
        i = 0
        ' Does a licence fee apply for this line ?
            
            gcurLicense = 0
            If Trim(rsSopLine!LicenseSupplierCode) = "NONE" Then GoTo licence_done
            
            ' calculate licence fee
            
            gcurLicense = Format(price(!qty, CDbl(rsSopLine!LicenseGBP), Trim(rsSopLine!LicensePer)), "#########0.00")
            
                        
licence_done:
            
            ' Does an agent fee apply to this line ?
            
            gcurAgent = 0
            If Trim(rsSopHeadeR!Agent) = "NONE" Then GoTo agent_done
            
            ' calculate agent fee
                       
            gcurAgent = Format(price(!qty, CDbl(rsSopLine!AgentGBP), Trim(rsSopLine!AgentPer)), "#########0.00")
            
agent_done:
            ' Add license and agents commissions to the theoretical BP
           
            curTheoBPIncludingAgents = rsSIDettmp!BPTheoLineValGBP + gcurAgent + gcurLicense
            
            If gcurLicense <> 0 Then
                Call createAgentBPExpected(rsSopLine!LicenseSupplierCode, rsSIHeadtmp!TMInvoiceDate, rsSIHeadtmp!DeliveryDate, !TMInvoiceNo, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, !seqno, !customer, rsSopHeadeR!Supplier, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, !SPGBP, !SPordercurncyID, !SPEUR, !Per, !qty, curTheoBPIncludingAgents, rsSopLine!LicenseGBP, rsSopLine!LicenseOrderCurncyID, rsSopLine!LicenseEUR, rsSopLine!LicensePer, gcurLicense, !SPLineValGBP, !splinevalcurn, !SPLineValEUR, !SPdisc, !SPDiscValGBP, !spdiscvalcurn, !spDiscValEUR, !spcurrency, 1, !DorE, "", "", !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, !shipmthd, !OriginCountry, !VehicleType, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, DBUser, 0)
            End If
            
            If gcurAgent <> 0 Then
                Call createAgentBPExpected(rsSopHeadeR!Agent, rsSIHeadtmp!TMInvoiceDate, rsSIHeadtmp!DeliveryDate, !TMInvoiceNo, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, !seqno, !customer, rsSopHeadeR!Supplier, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, !SPGBP, !SPordercurncyID, !SPEUR, !Per, !qty, curTheoBPIncludingAgents, rsSopLine!AgentGBP, rsSopLine!AgentOrderCurncyID, rsSopLine!AgentEUR, rsSopLine!AgentPer, gcurAgent, !SPLineValGBP, !splinevalcurn, !SPLineValEUR, !SPdisc, !SPDiscValGBP, !spdiscvalcurn, !spDiscValEUR, !spcurrency, 1, !DorE, "", "", !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, !shipmthd, !OriginCountry, !VehicleType, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, DBUser, 0)
            End If
        
        .MoveNext
    Loop
End With

MsgBox "UPDATE THEORETICAL BP!" & Chr(10) & Chr(10) & "Please update the theoretical BP in trnlogsp if you haven't already done so.", vbExclamation, "Please note...."

GoTo StartAgain

End Sub





Private Sub Command8_Click()

gstrWork = "UKINPUT17.5%"

qsql = "SELECT * FROM PM00200 WHERE VNDCLSid = 'NON TRADE'"
qsql = qsql & " ORDER BY VENDORID"
Set rsAllSuppliers = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsAllSuppliers
.MoveFirst
txtProgress.Visible = True
DoEvents
Do Until .EOF
    txtProgress = !vendorID
    DoEvents
    .Edit
    !taxschid = gstrWork
    .Update
    ' get all address records for this account
    qsql = "SELECT * FROM PM00300 WHERE VENDORid = '" & !vendorID & "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
    rsTemp.MoveFirst
    Do Until rsTemp.EOF
        rsTemp.Edit
        rsTemp!taxschid = gstrWork
        rsTemp.Update
        rsTemp.MoveNext
    Loop
    .MoveNext
Loop
End With
End Sub

Private Sub cmdLess_Click()

grdInvCrCount.ColWidth(1) = grdInvCrCount.ColWidth(1) - 10
'grdInvCrCount.ColWidth(2) = grdInvCrCount.ColWidth(2) - 10
'grdInvCrCount.ColWidth(3) = grdInvCrCount.ColWidth(3) - 10
'grdInvCrCount.ColWidth(4) = grdInvCrCount.ColWidth(4) - 10
'grdInvCrCount.ColWidth(5) = grdInvCrCount.ColWidth(5) - 10
'grdInvCrCount.ColWidth(6) = grdInvCrCount.ColWidth(6) - 10
'grdInvCrCount.ColWidth(7) = grdInvCrCount.ColWidth(7) - 10
'grdInvCrCount.ColWidth(8) = grdInvCrCount.ColWidth(8) - 10
'grdInvCrCount.ColWidth(9) = grdInvCrCount.ColWidth(9) - 10
'grdInvCrCount.ColWidth(10) = grdInvCrCount.ColWidth(10) - 10
'grdInvCrCount.ColWidth(11) = grdInvCrCount.ColWidth(11) - 10
'grdInvCrCount.ColWidth(12) = grdInvCrCount.ColWidth(12) - 10

End Sub

Private Sub Command9_Click()

gstrSpreadSheetName = "C:\data\EulerIDs.xls"

'If CheckFileExists(gstrSpreadSheetName) Then Kill gstrSpreadSheetName

Set dbSpreadsheet = OpenDatabase(gstrSpreadSheetName, False, False, "Excel 8.0;HDR=NO;")

dbSpreadsheet.TableDefs.Refresh

Set rsTemp = dbSpreadsheet.OpenRecordset("data$")

With rsTemp
    .MoveFirst
    .MoveNext ' headings

    Do Until .EOF
    If IsNull(.Fields(2)) Then GoTo next_rec
    'MsgBox .Fields(2)
    Call getCustomer(.Fields(2))
    If Not OK Then
        MsgBox .Fields(2), , "Cant find " & .Fields(1)
    End If
next_rec:
    .MoveNext
    Loop
    MsgBox "Finished OK"
End With


End Sub

Private Sub delbpuc_Click()
DelBPUCPend.Show vbModal
End Sub

Private Sub Form_Activate()




'EDI UNDERCHARGES - START #####################################################################################################################################################################

'MsgBox "THIS IS A TEST VERSION AND SHOULD NOT BE USED UNLESS INSTRUCTED TO DO SO BY IT", vbCritical, "Please note...."

'EDI UNDERCHARGES - END #######################################################################################################################################################################



With menu

' set menu options visible by user class

If Trim(DBUser) = "ADZ" Or Trim(DBUser) = "SEJ" Then
    .mnuUtilities.Visible = True
    .mnuBranch.Visible = True
    GoTo test_user
End If

Select Case Trim(gstrUSRCLASS)
    Case gconstADMINMANAGER, gconstCOMMERCIAL, gconstHW, gconstPOSTORDER, _
         gconstPREORDER, gconstSALES, gconstSALESMANAGER, gconstSTOCK
        .mnuspi.Visible = False
        .mnuBPInv.Visible = False
        .mnuSPCredits.Visible = False
        .mnuBPCredits.Visible = False
        .mnuDailySalesReport.Visible = False
        .mnuRemoveHolds.Visible = False
        .mnu_EDI.Visible = False
        .mnuBranch.Visible = True
        .mnuBranchPrintProForma.Visible = True
        mnuBranchInvoiceOptions.Visible = True
        mnuAgents.Visible = False
        mnuReports.Visible = False
        mnuStatementOptions.Visible = False
    Case gconstCREDIT
        .mnuspi.Visible = False
        .mnuBPInv.Visible = False
        .mnuSPCredits.Visible = False
        .mnuBPCredits.Visible = False
        .mnuDailySalesReport.Visible = False
        .mnuRemoveHolds.Visible = False
        .mnu_EDI.Visible = False
        .mnuBranch.Visible = True
        .mnuBranchPrintProForma.Visible = True
        mnuBranchInvoiceOptions.Visible = True
        mnuPrintStatements.Visible = True
        mnuAgents.Visible = False
        mnuReports.Visible = False
    Case gconstDIRECTOR
        .mnuspi.Visible = False
        .mnuBPInv.Visible = False
        .mnuSPCredits.Visible = False
        .mnuBPCredits.Visible = False
        .mnuDailySalesReport.Visible = True
        .mnuRemoveHolds.Visible = False
        .mnu_EDI.Visible = False
        .mnuBranch.Visible = True
        .mnuBranchInvoiceOptions.Visible = False
        mnuAgents.Visible = False
        mnuStatementOptions.Visible = False
    Case gconstACCOUNTS, gconstIT
        mnuBranchInvoiceOptions.Visible = False
End Select

test_user:

' set specific supervisor options by username

mnuEDIInboxAll.Visible = True
'.mnu_EDI.Visible = True
mnuSupervisor.Visible = False
mnuYardStock.Visible = False
mnuDailySalesReport.Visible = False

'MICHELLE AND SARAH HAS ACCESS TO RUN FACADES STATEMENTS
If Trim(DBUser) = "MXF" Or Trim(DBUser) = "SLM" Then
    .mnuPrintStatements.Visible = True
    GoTo EMLSTMTS:
End If

If Trim(gstrUSRCLASS) <> gconstCREDIT Then mnuPrintStatements.Visible = False

EMLSTMTS:

Select Case Trim(DBUser)
    Case "LYM", "CIM", "RXG", "TXM", "EJP", "JZM"
        mnuSupervisor.Visible = True
        mnuYardStock.Visible = True
        mnuDailySalesReport.Visible = True
        mnuPrintStatements.Visible = True
    Case "RMG" 'NEEDED FOR MONTH END REPORTS
        mnuDailySalesReport.Visible = True
End Select

End With

cmdUnposted_Click
cmdUnprinted_Click

End Sub

Private Sub Form_DblClick()

'MsgBox DateDiff("d", "01/04/2020", Format(Now, "DD/MM/YYYY"))

'MsgBox DBUser

End Sub

Private Sub Form_Load()

HQVersion = True
DoEvents

'If App.PrevInstance Then
'
' MsgBox "Sorry, you already have Invoicing running once"
' End
'End If

    '1.1.90 - BINV/400 Problem on pallet invoices if len(advicenote)=2
    '1.1.91 - Added PM_Trxent to replace PM_Trnent and INTERID to DBName for upgrade (GJT)
    '1.1.92 - GJT changed deal number generation to comply with trimmed strings on sql 7.0
             'was bombing out on every run. read product code into a temp string variable
             'then extract from that. SQL 7.0 seems much happier doing this than fiddling about
             'with INSTR function.
    
             'PreprintedPaper flag tested by ADD on regular invoices only
             
    '1.1.93 - GJT to work on SQL 7.0.Problem reported where flex grids not populating. Linked to
             'cmbProducts.  Was set to return a trimmed string. Now Padded it to return a full 60 chars
             'and changed deal no generation in the following - BPInvMain, SPInvMain, BPDebitNote, SPCreditNote
    '7.1.0 - GJT  New version for SQL 7.0 data + server
    '7.1.1 ' includes
    ' BINV/404  Summary Invoices now use RM00101.TXRGNNUM - The Tax Registration box
    ' BINV/414  Haulage Pending records are now created for TAYLOR000* brickyards - they were being suppressed wrongly
    ' BINV/411  Settlement Discount was being screwed up if Pallet line was involved
    '7.1.2  post disabled on menu for BP and SP posting screens
    '7.1.3  cmbproducts line changed to accept long order numbers (increased from 6 to 7 characters)
    '7.1.4  posting amount fields corrected to ###.00 from ###.##
    '7.1.5  changed credit note printing to IF NOT PREPRINTED PAPER THEN call logos.logo1(***)
    '7.1.6  rev to cater for 6/7 char inv nos.
    '7.2.1  ** DailySR.frm ** Daily Sales Report added to print to screen. GJT 11/08/2000
    '7.2.2  accomodate 7 digit order numbers - problem reported by CLM 14/08/2000
    '7.2.3  includes mods to date sequence in Daily Sales report to Return data where TMInvoiceDate > [TMInvoiceDate -1] and < [TMInvoiceDate +1]
    '7.2.4  Mods to Daily Sales Report
    '7.2.5  Mods to Daily Sales Report (set to zero where .eof + .bof)
    '7.2.6  BINV/419 More summary invoice types now allowed
    '       LEB/1491 Logo prints again on copy invoices
    '       BINV/416  Autogenerate BP invoices now working again
    '       BINV/417  Raise BP Debit Note shows each product correctly
    '7.2.7  BINV/420 Winchester customer a/cs not shown for Reading SP Credit Notes
    '       Further work on daily sales report during cut-off period
    '       Logo changed to say "Cladding Materials"
    '7.2.8  Further work for BINV/420 to include Bournemouth
    '       preprinted flag set off
    '7.2.9  BINV/420 again for Barnet/Kingston, preprinted on
    '7.3.0  Daily sales report now totals current month to chosen day only rather
    '       than to the first of next month
    '       Option added to menu to find an invoice batch if you know the invoice number
    '7.3.1  Creatddt is now tested in the daily sales report
    '7.3.2  Cladding now spelt properly
    '7.3.3  22/12/2000 NOT YET ISSUED Another BINV/420 mod into spCreditOrdMain
    '7.3.4  8/1/01 GJT  changed cmdAddr to style property 0 (as was set read only at run/design time)
    '7.3.5  24/1/01 ADD Main invoice screen shows "Delivery on" in Call-Off drop down box
    '       Revisions now show effective from 01/01/1990 OK, and sort by effective_date
    '       BINV/425 SP Credit Notes never set goodsmoved to -1 in spcrdettmp
    '       BINV/426 Raise SP Credit Note now warns if a Credit Notes already exists for the invoice
    '7.3.6  Enter BP invoice against Undercharge now shows undercharges correctly
    '7.3.7  Screen added to delete SPs awaiting a BP from sidetpend and siheadpend
    '       2/3/2001 problem in raise SP credits for branches 30 and 37 when daft customer codes exist in Dynamics
    '7.3.8  6/3/2001 hour now accepted as uofm
    '       7/3/2001 login changed to open eEnterprise so SY01400 opens OK
    '       BINV/428 9/3/2001 print and reprint bp debit notes now show same order in selection listbox
    '       BINV/427 all revisions are now shown for BP selection. Previously if
    '       there were 2 revisions effective on the same day only the latest one was shown
    '7.3.9  Daily sales report includes branch 42 = Scotland
    '7.4.0  Mods to Debit Note reversals
    '       New screen (deletehaulpend) to delete Haulier BPs awaited
    '7.4.1  Selects Customers for Credit Notes by Salsterr instead of last 2 chars of customer code
    '       llun wrapped around printing delivery addresses from coff_header 29/03/01
    '       Freeform BP Credit now writes salessplit and analysiscode to trnlogsp
    '7.4.2  Summary Invoice now selects by salsterr and prints correct branch address
    '7.4.3  Summary Invoices - SUMMARYLAST6 created for Bett Homes
    '       BINV/431  THIS IS NOT A VAT INVOICE no longer prints on summary continuation pages
    '       BINV/432 trnlogsp!splinevalgbp now set to 0 in Freeform BP Invoicing
    '       BINV/433 trnlogsp!qty and splinevalgbp now intialised to 0 in Freeform BP Credits- 15/5/01
    '       BINV/434 Summary Invoice totals use sidet instead of sihead
    '       BINV/435 2nd set of copy invoices no longer produced for some offices
    '7.4.4  BINV/438 Credit Note not printing customer name when a site code used
    '7.4.5  New screens SPAdjust* for adding records for BP adjustments to trnlogsp
    '7.4.6  llun wrapped around sitepostcode when printing Credit Notes
    '7.4.7  final adjustments to BP Freeform Invoices and Credits
    '7.4.8  income column added to daily sales report
    '       Summary Invoice now shows an "Invoice Number"
    '7.4.9  Freeform SP Invoice now uses Territory instead of a/c number
    'rev_no = "7.5.0"    ' 1/8/01
    ' BINV/439  Quantity Overcharge SP Credit Notes not updating Call-Offs properly
    ' BINV/440  Members of eEnterprise group BRANCH can now search for & reprint invoices
    ' Order of branches changed in Daily Sales Report
    'rev_no = "7.5.0a" ' 4/9/01
    ' more offices having only 1 automatic copy invoice
    'rev_no = "7.5.1a" ' 20/9/01
    ' Settlement Discount was being ignored by Daily Sales Report when calculating Income
    'rev_no = "7.5.1b" ' 2/10/01
    ' Birmingham only get 1 copy invoice
    'rev_no = "7.5.1c" ' 12/10/01
    ' Vat or No Vat can be chosen in Extra Discount Invoice
    'rev_no = "7.5.2a" ' 10/12/01
    ' Northern Division 44 included in Daily Sales Report & Kingston dropped
    ' 14/12 only 1 copy invoice for Northern Division
    'rev_no = "8.0.0" ' 15/1/01
    ' some Michael Douglas changes made to demonstrate to Christine
    'rev_no = "8.0.1" ' 29/1/01
    ' Members of eEnterprise group CREDIT can print copy invoices like BRANCH
    'rev_no = "8.1.0" ' 8/2/01
    ' Jewson EDI introduced
    ' Cancel button now available when printing single-shot invoices
    ' further Michael Douglas mods
    'rev_no = "8.1.1"
    ' SP invoicing was not showing customer name
    'rev_no = "8.1.2" ' 13/2/02
    ' TMD SP invoices may include a mix of bricks collected from works and sites
    ' EOM_FOLLOWING, EOM _FOLLOWING and EOM FOLLOWING for TMD are now all allowed as terms
    'rev_no = "8.1.3" ' 15/2/02
    ' TMB and TMD dont now look for a works but use the supplier name from the first order on the invoice
    'rev_no = "8.1.4" ' 18/2/2
    ' EDI Invoice Type now recognised
    'rev_no = "8.2.0" ' 20/2/2
    ' Michael Douglas need unit SP to 3 decimal places
    'rev_no = "8.2.1" ' 7/3/2
    ' new TMB logo and changes to logo handling to match sop32
    'rev_no = "8.2.1a" ' 11/3/2
    ' summary invoice was printing wrong customer name
    'rev_no = "8.2.2" ' 14/3/02
    ' Site address printed on invoices now uses deladdrcode from coff_header instead of site1,site2 etc
    'rev_no = "8.2.2a" ' 15/3/02
    ' ditto credit notes
    'rev_no = "8.2.2b" ' 18/3/02
    ' debit note header prints properly
    'rev_no = "8.2.2c" ' 26/3/02
    ' credit note print didnt allow for credit from order where no call-off header exists
    ' invoices can now be printed between 2 tax point dates
    'rev_no = "8.2.2d" ' 28/3/02
    ' Vat no etc now printed on bottom of Copy invoices too
    'rev_no = "8.2.2e" ' 1/5/02
    ' final Jewson EDI mods
    'rev_no = "8.2.2f" ' 20/5/02
    ' Unimer ("UNITED") now included in EDI list
    ' CXB allowed to use invoicing
    
    ' search for 9/4/2002 to find a Debit Note Refused problem needing testing
    
    'rev_no = "v9.00"   ' 4/10/02 start of the Euro mods
    ' new button added to spinvpost to post a missing batch
    'rev_no = "v9.00a"  ' 8/10/02 no second copies printed for any offices
    'rev_no = "v9.01"   ' 9/10/02 all directors can now use invoicing
    'rev_no = "v9.01a"  ' 30/10/02 loads of changes
                        ' BPDebitMain :
                        ' SaveDebitNote has different SQL to find trnlogbp record quicker
                        ' SaveDebitNote button is now disabled to prevent staccato
                        ' BPDebitSize2
                        ' now sets IntInvNo in tmp_brcrdb for BPDebitMain SQL speed up
                        ' BPCreditMain
                        ' SaveCreditNote rewritten to use correct tax rate when reversing E and H types
                        ' SetSuppressOff for SOP_Header (and suppress ignored)
    'rev_no = "v9.01b"  ' SUMMARYFIRST6 introduced for Bramall Construction Summary Invoices
    'rev_no = "v9.01c"  ' Undercharge deletion program now presente oldest first and ignores supplier
    'rev_no = "v9.01d"  ' GKB,DEB,PAE added as supervisors
    'rev_no = "v9.02"   ' 4/4/03 Daily Sales Report rearranged
                        ' regionname now tests branch number to establish region for printing
    'rev_no = "v9.03"   ' 22/4/03 getCreditorActIndx now ignores branch number to align with timber
    'rev_no = "v9.03a"  ' 28/5/03 Daily Sales Report search string for totals amended to include branch
    'rev_no = "v9.03b"  ' 20/6/03 getTaxActIndx changed to only read tx00201 record
                        '         Free format Credit Note now uses createRMSalesWork
                        '         printer.newpage implemented in Invoice and CN print to work with pdfmail
    'rev_no = "v9.03c"  ' 21/10/03 Negative amount cannot be entered for money held debit note
                        '          Lots of changes for EDI
                        ' 12/7/04 branch number now prefaced to gstrInternalSPInvoiceno when creating an invoice
                        '         to guard against 2 operators getting same gstrInternalSPInvoiceno
    'rev_no = "9.04"    ' 13/7/04 Wolseley report added
    
    ' version 10 created for Dynamics v7.5
    
   ' rev_no = "10.01"   ' 24/9/2004 SPInvPost compiles at last with option explicit - SP Invoice tested
    'rev_no = "10.02"   ' 27/9/2004 SPCRPost compiled and tested
    'rev_no = "10.03"   ' 28/9/2004 SPFreeInvMain and SPFreeCreditMain tested OK
    'rev_no = "10.04"   ' 29/9/2004 BPFreeInvMain and BPFreeCreditMain
    'rev_no = "10.06"   ' 1/10/2004 BPInvPost tested Ok
    'rev_no = "10.07"   ' 4/10/2004 modified at home
    'rev_no = "10.08"   ' 7/10/2004 all Dynamics batches now created thru routines in Dynamics.bas
    'rev_no = "10.09"   ' 8/10/2004 mods for RM Discounts
   ' rev_no = "10.10"   ' 18/10/2004 mods to Remove Holds after Gemma testing
    'rev_no = "10.11"   ' 29/10/2004 Commodity Codes for Intrastat replaced
    'rev_no = "10.12"   ' 3/11/2004 SP Credit Note writes Spdiscval as negative to trnlogsp
                        '           Extra Discount Debit Note writes trnlogbp!SupplierInvoiceDate
    'rev_no = "10.13"   ' 4/11/2004 getTaxActIndx now gets values from arrays
   ' rev_no = "10.14"   ' 12/11/2004 changed txtdtlid to gstrTaxDtlID
    'rev_no = "10.15"   '            !TAXDTLID changed to !TXDTLID in spinvpost createRmTax
    'rev_no = "10.16a"  ' 24/11/2004 Remove Holds only accessible by DEAL and ACCOUNTS
                        '             Remove Holds not called modally so other screens can be used to enquire at same time
                        '             Problem fixed in create Money Held Debit Note
    'rev_no = "10.16b"  ' 24/11/2004 Cant change haulier after date fields gotfocus in Enter Haulier Invoice
    'rev_no = "10.17"   ' 30/11/2004 Added SEJ to when setting permission when activating "menu"
                        '             Reverse Money Held Debit Note amended to calculate zero VAT properly
                        '             SPInvPost now processes Zero SP invoices fully
    'rev_no = "10.17a"  ' 06/12/2004 DIRECTOR group now able to see DAILY SALES REPORT
                        '            For DIRECTOR group only the branch select screen has Head Office on it to save confusion.
    'rev_no = "10.18a"  ' 09/12/2004 Blank pages now eliminated from Credit Note and EDI invoice printing
                        '            Prepare EDI Invoices now shows a listbox for approval
    'rev_no = "10.18b"  ' 15/12/2004 Supplier name now prints on Keepmoat invoices
                        '            Duplicate invoice reference allowed in BPInvPost as long as supplier is different
    'rev_no = "10.18c"  ' 21/12/2004 Small changes to Masterlink batch production
    'rev_no = "10.18d"  ' 4/1/2005   applto changed to applyto in SPCRPost"
                        '           batch header wasnt being updated in SPCRPost
    'rev_no = "10.18e"  ' 1/2/2005   ucase(txtsupplierinvoiceno) applied in Enter haulier Invoice
    'rev_no = "10.19"   ' 4/2/2005   SpInvPost and SPInvPrint modified for new field CustCoff_no in CoffHeader
    'rev_no = "10.20"   ' 8/2/2005   A duplicate BP Document number can now be changed
    'rev_no = "10.21"   ' 10/2/2005  Lockclad logo changed to Cladding
    'rev_no = "10.21a"  ' 16/03/2005 SEJ - Added north east into region names to print on invoices etc.
                        '            SEJ - North east added to daily sales report.
    'rev_no = "10.22"   ' 5/4/2005   ADD Discount error 2 no longer reported
    'rev_no = "11.00"   ' 20/4/2005   Version changed because linktmb changed to included extra note fields in sopHeader
                        '             Print Customer VAT no on invoice if rscustomer!TXRGNNUM not empty
                        '             New note pad implemented
                        '             Enter haulier invoice now restarts after save
    'rev_no = "11.01"   ' 21/4/2005   Haulier invoice restart improved on operator suggestion
    'rev_no = "11.01a"  ' 22/4/2005   Misedit introduced yesterday into BPInvMain removed
    'rev_no = "11.01b"  ' 27/4/2005   Remove Holds screen layout changed so big values can be seen
    'rev_no = "11.01c"  ' 06/06/2005  Create undercharge added (SEJ).
    'rev_no = "11.01d"  ' 27/06/2005  VoucherNo displays properly in RemoveHolds and Sorts work more logically
    'rev_no = "11.01e"  ' 19/07/2005  Search for orders relating to call-offs added to cmd button when entering an SP invoice.
    'rev_no = "11.01f"  ' 19/07/2005  Elite Homes invoices now show supplier name like Keepmoat
    'rev_no = "11.01g"  ' 27/10/2005  Create undercharge now has the option of supplier or haulier.
    'rev_no = "11.02a"  ' 30/11/2005  Duplicate invoice problems in p/l so ucase wrapped around p/l invoice numbers
    'rev_no = "11.02b"  ' 20/12/2005  SEJ - Display of notes criteria changed.
    'rev_no = "11.02c"  ' 20/12/2005  SEJ - NYB added to supervisor options as per MDC 16/02/2006.
    'rev_no = "11.02d"  ' 28/3/2006   VAT no etc now printed as footer on TMD invoices
    'rev_no = "11.02e"  ' 18/04/2006  SEJ - RLP added to supervisor options as per MDC 13/04/2006.
    'rev_no = "11.02f"  ' 23/05/2006  ADD enhancement - Masterlink output folder moved from Citrix to Main in line with new EDI version
    'rev_no = "11.02g"  ' 23/05/2006  ADD enhancement - - Masterlink output folder moved to Main\Programs\Atlas\TM Invoice for new Atlas Windows EDI version
    'rev_no = "11.02h"  ' 23/06/2006  See JWP email in Atlas Folder. csv output format change for new AtlasMX layout
    'rev_no = "12.00"   ' 18/07/2006 SEJ - Upgraded to VB6
    'rev_no = "12.01"   ' 29/01/2007 SEJ - Stock report added for Scotland only.
    'rev_no = "12.01a"  ' 30/01/2007 SEJ - Quantity field on stock report shows 2 decimal places for applicable quantities.
    'rev_no = "12.01b"  ' 22/03/2007 (Simon Janes) - Stock report now prints all fields including RMS and Invoice figures.
    'rev_no = "14.00"   ' 14/02/2007 ADD - New version to import Hanson EDI Invoices
                        ' 23/02/2207 SEJ - Modified the yard stock report to include completed but uninvoiced call-offs.
    'rev_no = "14.01"   ' 27/02/2007 ADD - Continuation of EDI development
    'rev_no = "14.02"   ' 23/03/2007 ADD - Continuation of EDI development
    'rev_no = "14.02g"  ' 5/4/07 ADD - First true production version for EDI
    'rev_no = "14.02h"  ' 10/04/2007 SEJ - Yard Stock report amended.
    'rev_no = "14.02i"  ' 11/04/2007 SEJ - M3 added to the units of measure calculations.
    'rev_no = "14.02j"  ' 17/04/2007 SEJ - Yard Stock report modified.
    'rev_no = "14.02k"  ' 18/04/2007 ADD - ConvertEANCode now looks for brick codes on the order instead of using works number
    'rev_no = "14.02m"  ' 20/04/2007 ADD - Call-Offs now being closed correctly in EDI
    'rev_no = "14.03"   ' 25/04/2007 ADD - Time for a new version
    'rev_no = "14.03a"  ' 27/04/2007 ADD - EDI now writes xml source file name into piheadtmp
    'rev_no = "14.03b"  ' 1/5/2007 ADD -
    'rev_no = "14.03c"  ' 4/5/2007 ADD - createtrnlogbp1 inserted into BPInvPost
                        '              - rsOrdHead replaced by getOrderHeader and rsSopHeader in SPInvMain
    'rev_no = "14.03d"  ' 08/05/2007 SEJ - NotesNew (form) was still looking for rsOrdHead instead of rsOrderHeader
    'rev_no = "14.04"   ' 17/05/2007 ADD - New version to allow major changes to EDI SP Invoice discount calcs after invoice 3748911 problem
    'rev_no = "14.04a"  ' 29/06/2007 ADD - New version with 4dp lots of places in SpinvDet for Yard single brick prices
    'rev_no = "14.04b"  ' 03/7/2007 ADD - 4dp now for SP in SpInvDet
    'rev_no = "14.04c"  ' 06/7/2007 ADD - test button to guess next Call-Off for Terca EDI invoices
    'rev_no = "14.04d"  ' 10/7/2007 SEJ - Made the above test button invisible.
                        '               - Increased settlement discount in 0.25 increments up to 20 (as with SOP and COFF).
                        '               - Stopped invoicing of cancelled call-offs.
                        '               - Stopped invoicing of undelivered yard call-offs (Scotland only).
    'rev_no = "14.04e"  ' 11/7/2007 SEJ - Apparently the test button is used by accounts so it is now visible again.
    'rev_no = "14.04f"  ' 17/7/2007 ADD - trnlogbp1 and 2 calls introduced into BPDebitRevMain ready for upgrade
    'rev_no = "14.04g"  ' 17/7/2007 SEJ - Yard stock report was looking at RMS price instead of RMS cost.
    'rev_no = "14.04h"  ' 19/7/2007 MDC - EDI problem. Theoretical BP was double on Pallet invoice. See BrickInvoicing file
    'rev_no = "14.04j"  ' 27/7/2007 ADD - First tranche of work to process Terca EDI invoices - 15 of 19 processed.
    'rev_no = "14.04k"  ' 31/7/2007 SEJ - Could not handle order lines over 1000.
    'rev_no = "14.04m"  ' 2/8/2007 ADD - More EDI development for Terca invoices
    'rev_no = "14.04n"  ' 6/8/2007 ADD - More EDI refinement to search all lines on an Terca Order in case the product code occurs on more than 1 line
    'rev_no = "14.04o"  ' 10/8/2007 ADD - More fine tuning to Terca guess the Call-Off number routine to use EAN or Suppliers Code
    'rev_no = "14.04p"  ' 20/8/2007 ADD - More EDI refinement to use Coff_header revised date when guessing Terca Call-Off number
    'rev_no = "14.05"   ' 6/9/2007 EJS bug reported by screen-dump print in Invoicing file.
                        ' EDI generated haulier Haulage line not being rounded to 2dp caused "Invoice doesnt add up error"
    'rev_no = "15.00"   ' 26/9/2007 ADD - New work for EDI from Edinburgh Yard
    'rev_no = "15.00a"  ' 27/9/2007 SEJ - A couple of subtle changes to the yard stock report.
    'rev_no = "15.00b"  ' 2/10/2007 ADD - More work for EDI from Edinburgh yard so
    'rev_no = "15.00c"  ' 3/10/2007 ADD - EDI Undercharge no longer printed on invoice and undercharge line limit changed from £10 to £100
    'rev_no = "15.00d"  ' 8/10/2007 ADD - First Ibstock EDI parallel run batch
    'rev_no = "15.02"   ' 8/10/2007 ADD - EDI Ibstock Palletisation added to convertsuppliercode
    'rev_no = "15.02a"  ' 17/10/2007 ADD - EDI More conversions added to convertsuppliercode
    'rev_no = "15.02b"  ' 18/10/07 - ADD EDI Printed Undercharge warning message reinstated only when importing, not validation
    'rev_no = "15.02c"  ' 30/10/07 - ADD EDI Ibstock invoice rejected if order has > 1 cutandstick line
    'rev_no = "15.02d"  ' 3/11/07 - ADD EDI £0SP lines werent being written to trnlogsp and call-offs werent being updated with invoice number etc
                        '             searching for haulage lines modified to ignore cancelled haulage lines
    'rev_no = "15.02e"  ' 7/11/07 - ADD EDI Terca invoices rejected if same brick in on 2 lines of the order
    'rev_no = "15.02f"  ' 7/11/07 - ADD Mods for Till Sales
    'rev_no = "15.03"   ' 11/11/07 - ADD Attempt to error on more than 1 haulage line on an Ibstock invoice
                        '                 EDI_Invoice_line is always updated, even by validation
    'rev_no = "15.03a"  ' 12/11/07 - ADD EDI BATCH POST AND TRY AGAIN now printed instead of FAILED message where appropriate
    'rev_no = "15.03b"  ' 22/11/07 - ADD Last bit of Yard jigsaw - Haulage lines now update BPtheoLinevalGBP in trnlogsp
    'rev_no = "15.03c"  ' 28/11/07 - ADD £0 SP line mod of 3/11/07 only applied to works haulage. Second mod to include external haulage
    'rev_no = "15.03d"  ' 29/11/07 - ADD Test for a Till Sales test for supplier = "TAYLOR0001" in addition to Call-Off=0
    'rev_no = "15.03e"  ' 30/11/07 - ADD Duplicate Order number SCYARDL allowed in same input batch
    'rev_no = "15.03f"  ' 28/12/07 - ADD More mods to EDIInvoiceCheck to catch duplicate Ibstock Haulage charges
    'rev_no = "15.04"   ' 11/1/08
    'rev_no = "15.05"   ' 15/01/2008 (Andy Downes, Jim Paige)
                        ' - Username and password removed from the log in screen (head office version only).
    'rev_no = "15.05a"  ' 17/01/2008 (Margaret Coombs)
                        ' - All letters were signed off sa rather than the users name.
    'rev_no = "15.05b"   ' 17/01/2008 ADD Alterations to allow Pro Forma invoice - nevery yet been used !!!!
    'rev_no = "15.05c"   ' 6/2/2008 ADD Add TRADE C as a valid haulier classification to Input Haulier Invoice
    'rev_no = "15.05d"   ' 7/2/2008 ADD Bug fixed in SPInvMain. Line numbers > 32600 cannot be invoiced
    'rev_no = "15.05e"   ' 15/2/2008 ADD bug fixed Only Haulage lines where D_OR_E = "D" in Call_Off_lines are allowed are accepted by EDI
    'rev_no = "15.06"    ' 06/03/2008 (Simon Janes)
                        ' - Archibalds added to the Atlas EDI routines identically to Jewson (Jewson want to recieve one batch of all invoices).
    'rev_no = "15.06a"   ' 02/04/08 Bug fixed in EDIInvoiceCheck. Same brick code on more than 1 line of a Terca order was not being rejected
    'rev_no = "15.06b"   ' 10/04/08 Final modes for changing Terca/ Optiroc tests to Wienerberger
    'rev_no = "15.06c"   ' 1/5/08 ADD BPDebitMain couldnt handle line numbers > 999. ItemData introduced to PopulateProductCombo
    'rev_no = "15.07"    ' 16/05/2008 (Jim Paige)
                        ' SP posting now updates the new supply chain , buying office and contractor fields in trnlogsp.
                        ' Added Sarah Lake (SLL) to supervisor options.
                        ' Removed Rachel Pearce (RLP) from supervisor options.
    'rev_no = "15.08"    ' 04/06/2008 (Andy Downes)
                        ' Customer selection is now restricted to ACTIVE customers only.
    'rev_no = "15.08a"   ' 05/06/2008 (Margaret Coombs)
                        ' Daily sales report totals excludes branch 01.
    'rev_no = "15.08b"   ' 15/07/2008 (Margaret Coombs & Amy Jordan)
                        ' When EDI creates a sidetpendhaul record it now uses 1 as the quantity as it was using the combined quantity for all haulage lines on the order.
                        ' DelAddrCode in trnlogsp is now updated with the DelAddrCode in sop_header.
    'rev_no = "15.08c"   ' 16/07/2008 (Simon Janes)
                        ' SP invoice posting now deals with occasions where the customer or contractor (usually the contractor) has been deleted.
    'rev_no = "15.08d"   ' 18/07/2008 (Andy Downes)
                        ' Wienerberger EDI no longer guesses the call-off number, it uses the one supplied by them.
    'rev_no = "15.08e"   ' 23/07/2008 (Simon Janes)
                        ' Added the printer selection option when validating EDI invoices.
    'rev_no = "15.08f"   ' 06/08/2008 (Andy Downes)
                        ' MDC/MAP request for each branch to have own series of Credit Note numbers
    'rev_no = "15.08g"   ' 01/09/2008 (Amy Jordan)
                        ' Added mtrrun and no to the price calculations.
    'rev_no = "15.08h"   ' 04/09/2008 (Emma Symons)
                        ' SPCrList added back into the project as it was required when raising an SP credit from invoice.
    'rev_no = "15.09"    ' 09/09/2008 (Andy Downes)
                        ' If the suppliers haulage quantity exceeds the call-off haulage quantity then the EDI invoice fails.
                        ' 09/09/2008 (Simon Janes)
                        ' Another attampt to solve the haulage quantity problems from v15.08b
    'rev_no = "15.09a"   ' 16/09/2008 (Sarah Lake)
                        ' Change password function now works accessing SQL directly.
    'rev_no = "15.09b"   ' 16/09/2008 (Mark Phillips)
                        ' Delete Debit Note changed to just reverse the Debit Note in dbo_bpdbcrdet
                        ' and moved to Delete Options within Supervisor Options.
                        ' Needs testing when first real Delete becomes available - may also need to delete from trnlogbp.
    'rev_no = "15.09c"   ' 30/09/2008 (Andy Downes)
                        ' Failed EDI messages changed in an attempt to clarify them.
    'rev_no = "15.09d"   ' 09/10/2008 (Amy Jordan)
                        ' Stock EDI advice note numbers changed from 'L TILL ###' to 'L T ######' as once the transaction numbers reached 1000 it was trying to process them all as 100 thus using duplicate numbers.
    'rev_no = "15.09e"   ' 07/11/2008 (Sarah Lake)
                        ' Raising credit notes would only select the last three digits of a line number but needed to be four.
    'rev_no = "15.09.06" ' 10/11/2008 (Jim Paige)
                        ' EDI invoice/validation messages updated to continue the filtering process.
    'rev_no = "15.09.07" ' 26/11/2008 (Andy Downes)
                        ' Print summary invoice option disabled in anticipation of a VAT rate change.
    'rev_no = "16.00.00" ' 27/11/2008 (Andy Downes) Changes to VAT processing reday for 15% VAT
    'rev_no = "16.01.00" ' 28/11/2008 (Andy Downes) Changes continued
    'rev_no = "16.01.01" ' 1/12/2008 (Andy Downes) Autogenerate bug fixed
    'rev_no = "16.01.02" ' 1/12/2008 (Andy Downes) Added a dummy Cmdbutton to SPInvMain to stop "Please
                        ' enter delivery date" message when txtdealno get focus- DONT KNOW WHY ITS NEEDED !
    'rev_no = "16.01.03" ' 08/12/2008 (Sarah Lake)
                        ' Added '100.00' to the pricing function .
    'rev_no = "16.01.04" ' 10/12/2008 (Andy Downes) VATCodeIsValid called before every Save to check code is valid for PM,RM series
    'rev_no = "16.01.05" ' 11/12/2008 (Andy Downes) Fixed bug introduced yesterday in BPDebitMain
    'rev_no = "16.01.06" ' 11/12/2008 (Andy Downes) BPDebitMain now sets VAT code equal to invoice
    'rev_no = "16.01.07" ' 23/12/2008 (Andy Downes) BPCreditMain has separate fields for Credit Note and Debit Note VAT
    'rev_no = "16.01.08" ' 07/01/2009 (Andy Downes) Function VATRateIsReasonable introduced to warn when the chosen VAT code looks wrong
                        ' Operator can now change the VAT code in Enter Supplier Invoice Against UnderCharge
    'rev_no = "16.01.09" ' 08/01/2009 (Simon Janes)
                        ' Function VATRateIsReasonable amended to set 'VATRateIsReasonable' as boolean instead of 'ok'
    'rev_no = "16.01.10" ' 12/01/2009 (Margaret Coombs)
                        ' Atlas EDI set to coninue using "UKOUTPUT17.5" as the Atlas software only uses this to map it to there code which remains the same but the rate changes.
                        ' 12/01/2009 (Amy Jordan)
                        ' Print SP summary finction now selectes the month and year correctly.
                        ' 12/01/2009 (Sarah Lake)
                        ' BP debit note screen no longer has problems with multiple rows in the grid.
    'rev_no = "16.01.11" ' 28/01/2009 (Amy Jordan)
                        ' Pro Forma SP invoice was checking the VAT rate instead of the VAT code.
    'rev_no = "16.01.12" ' 05/02/2009 (Amy Jordan)
                        ' Added suppliers haulage code 5050246008310 to translate as HB (FORTER0001)
    'rev_no = "16.01.13" ' 10/02/2009 (Andy Downes)
                        ' New form PackagingWaste added to Reports.
    'rev_no = "16.02.00" ' 18/02/2009 (Mandy Davis & Amy Jordan)
                        ' 21 day account customers now have text automatically printed on SP invoices.
    'rev_no = "16.02.01" ' 20/02/2009 (Branch Visits)
                        ' Order notes clarified.
                        ' 20/02/2009 (Andy Downes)
                        ' Latest version of Packaging Waste included
    'rev_no = "16.03.00" ' 24/02/2009 (Margaret Coombs)
                        ' First attempt at stopping the ODBC error after saving an SP credit note and before creating a BP debit note.
    'rev_no = "16.03.01" ' 24/02/2009 (Claire McIntyre)
                        ' Added the word 'screen(s)' to the notes to clarify where exactly the notes will be visible.
    'rev_no = "16.03.02" ' 04/03/2009 (Amy Jordan)
                        ' Reinstated the HQ Notes notepad.
    'rev_no = "16.03.03" ' 26/03/2009 (Margaret Coombs, Mandy Davis & Amy Jordan)
                        ' EDI invoices now fail when the undercharge is greater than £100 (it used to create an undercharge record).
    'rev_no = "16.03.04" ' 31/03/2009 (Robert Guilfoyle)
                        ' When an intrstat record is created it now adds "A" to the ARRDISP field so that the GP reports work.
                        ' 03/04/2009 (Sarah Lake)
                        ' Undercharge check for > £100 has been moved up the EDI checking as it wasn't catching early enough.
    'rev_no = "16.03.05" ' 06/04/2009 (Amy Jordan)
                        ' EDI validation updated so that the line number is used from the correct database.
                        ' 06/04/2009 (Simon Janes)
                        ' Added import and validate buttons to the EDI inbox window.
    'rev_no = "16.03.06" ' 07/04/2009 (Amy Jordan)
                        ' NE no longer converts to ND.
    'rev_no = "16.03.07" ' 11/06/2009 (Andy Downes)
                        ' Creating XML Invoice added
    'rev_no = "16.04.00" ' 24/06/2009 (Sarah Lake)
                        ' Can no longer add two orders to an invoice if they are for different customers.
    'rev_no = "16.05.00" ' 28/09/2009 (Andy Downes)
                        ' XML Invoice for Morgan Ashurst. Development continued by ADD. Test sent to Tradex
    'rev_no = "16.05.01" ' 15/12/2009 (Andy Downes)
                        ' XML Invoice for Morgan Ashurst ongoing development by ADD. See Tradex emails for details
    'rev_no = "16.05.02" ' 05/01/2010 (Andy Downes)
                        ' AmendBPVATcode and AmendSPVATCode modified for change of VAT to 17.5% from 1/1/2010
    'rev_no = "16.05.03" ' 07/01/2010 (Andy Downes)
                        ' AmendBPVATcode now called in BPInvMain, BPAddInvMain, BPSvcInvMain, BPAddSvcInvMain
    'rev_no = "16.05.04" ' 08/01/2010 (Andy Downes)
                        ' Trim wrapped around AmendBPVATcode in BPSvcInvMain
    'rev_no = "16.05.05" ' 11/01/2010 (Andy Downes)
                        ' BPSvcInvMain amended so that txtinvoicedate_Keypress sets focus to txtinvoiceDuedate
    'rev_no = "16.05.06" ' 12/01/2010 (Andy Downes)
                        ' AmenSPVatCode no longer changes code back to 15% for delivery dates prior to 1/1/2010
    'rev_no = "16.05.07" ' 15/01/2010 (Sarah Lake)
                        ' "I attach a copy of the above...." text removed from the overcharge letters.
    'rev_no = "16.06.08" ' 15/01/2010 (Andy Downes)
                        ' mnuEDITradex_Click brought from test to operational level
    'rev_no = "16.06.09" ' 05/02/2010 (Andy Downes)
                        ' final mods for Tradex and Morgan Ashurst gone live today
    'rev_no = "16.06.10" ' 08/02/2010 (Andy Downes)
                        ' More Uofms added to function SetBASDAPer for Tradex
    'rev_no = "16.06.11" ' 25/02/2010 (Andy Downes)
                        ' DailySR amended to include a Commission column
    'rev_no = "16.06.12" ' 1/3/2010 (Andy Downes)
                        ' DailySR rearranged so rows match Daily Spreadsheet and total commission provided
                        ' Packaging Waste Suppliers now taken from new SQL table instead of spreadsheet
    'rev_no = "17.00.00" ' New version for Agents and Licence Commissions
    'rev_no = "17.01.00" ' 1/4/2010 Invoice to Agents tested
    'rev_no = "17.02.00" ' 7/4/2010 Creation of trnlogsp in SPCRPost now sets Goodsmoved for reason=0 as well as reason=3
                         ' Live running
    'rev_no = "17.02.01" ' 16/4/2010 More development of Agents module completed
    'rev_no = "17.02.02" ' 22/4/2010 Agent Invoice Number now created as "0"
    'rev_no = "17.02.03" ' 7/5/2010 More development to Agent programs
    'rev_no = "17.02.04" ' 10/5/2010 Agents Schedule now Landscape and shows Site
    'rev_no = "17.02.05" ' 14/5/2010 More development to Agent programs
    'rev_no = "17.02.06" ' 17/5/2010 Agent programs - first live invoice posted to MIDLAN0004
    'rev_no = "17.02.07" ' 21/5/2010 BAM Nuttall now available for EDI out
                        '           Goodsmoved flag set to 0 for Agents BP invoices
    'rev_no = "17.02.08" ' 25/5/2010 More changes tom EDI out invoices after feedback from Tradex
    'rev_no = "17.02.09" ' 26/5/2010 New screen added to list Agent invoices
    'rev_no = "17.02.10" ' 27/5/2010 Bug fixed
    'rev_no = "17.02.11" ' Requested By: Jan Unwin (##/##/##), Implemented By: Simon Janes (25/06/2010)
                        ' Added 'PrintOrderLineComment' which prints invoice specific comments from the order.
    'rev_no = "17.02.12" ' Requested By: Sarah Lake, Implemented By: Andy Downes (30/06/2010)
                        ' Schedule Numbers are now prefaced by Branch Letters and a branch can only schedule and invoice its own
                        ' Schedule Print now shows TMOrderNo
    'rev_no = "17.03.00" ' Requested By: Andy Downes (02/07/2010), Implemented By: Simon Janes (06/07/2010)
                        ' Added the reference to 'GPConn.dll' and implemented it into 'LoginVerified'.
    'rev_no = "17.03.01" ' Requested By: Margaret Coombs (07/07/2010), Implemented By: Simon Janes (07/07/2010)
                        ' Invoice comments added after the last product now print.
    'rev_no = "17.03.02" ' Requested By: Robert Guilfoyle (07/07/2010), Implemented By: Simon Janes (07/07/2010)
                        ' Added RXG to the list of users to have the supervisor options.
    'rev_no = "17.03.03" ' Requested By: Jan Unwin (08/07/2010), Implemented By: Simon Janes (08/07/2010)
                        ' Order comments now print correctly as per rev_no 17.02.11
    'rev_no = "17.03.04" ' DailySR screen amended so Commission column can show commission for each salesperson
    'rev_no = "17.03.05" ' DailySR amended again
    'rev_no = "17.03.06" ' Requested By: MDC(14/07/2010), Implemented By: Andy Downes (15/07/2010)
                        ' Users ELM and EJP can run DailySR
    'rev_no = "17.03.07" ' Requested By: RXG/CWP(27/07/2010), Implemented By: Andy Downes (28/07/2010)
                        ' Enhancements to Agents screens and new Accruals report
    'rev_no = "17.03.08" ' Requested By: Andy Downes, Implemented By: Andy Downes (29/07/2010)
                        ' Bug fixes in Agents screens and experiment with SP Credit Note from Agents system
    'rev_no = "17.03.09" ' Requested By: Andy Downes, Implemented By: Andy Downes (11/08/2010)
                        ' Agents SP Credit Note now live
                        ' Agents section moved from Supervisor menu option to main menu
                        ' New fields CreditNoteDate, Customer and VATCode added to table dbo_spffcredit
                        ' AgentSPCredit and SPFreeCreditMain both share new ADO routine createSPFreeFormCredit
    'rev_no = "17.03.10" ' Requested By: Directors, Implemented By: Andy Downes (11/08/2010)
                        ' New Corium report created
    'rev_no = "17.03.11" ' Requested By: Margaret Coombs (19/08/2010), Implemented By: Simon Janes (19/08/2010)
                        ' Emma May (ELM) added to supervisor options.
    'rev_no = "17.03.12" ' Requested By: Adam Casey (24/08/2010), Implemented By: Simon Janes (24/08/2010)
                         ' MANAGER user class now lets users log in.
    'rev_no = "17.03.13" ' Requested By: Martyn Wright (08/09/2010), Implemented By: Simon Janes (08/09/2010)
                        ' Printing of order comments on invoices has been removed as it does not do what it intended....more work required.
    'rev_no = "17.04.01" ' ADD Major changes to SPInvMain so an existing SP invoice in tmp files can only be deleted
                        ' instead of amended.  All its associated SP and BP tables are deleted with it
    rev_no = "17.04.02" ' ADD New Report Delivery Performance created for ISO9001 audit
    rev_no = "17.04.03" ' ADD 11/11/10 Corium Invoice Report amended to allow end date to be entered
    rev_no = "17.04.04" ' ADD 23/11/10 Delete Button added to AgentSchedule for RXG only to delete lines
    rev_no = "17.05.00" ' ADD 26/11/10 Major changes completed so an Sp invoice that has been entered thru SPInvMain but not batch posted
                        ' can be deleted together with any BP Invoices, Undercharges and Debit Notes provided BP Batch Posting hasnt yet been run
    rev_no = "17.05.03" ' ADD 30/11/10 BPAddInvDet and BPAddSvcInvDet modified to populate pidettmp!SPInvNo with original pidet!SPInvno
                        ' AgentSchedule modified to show Commission instead of m2 for Wienerberger
    rev_no = "17.05.04" ' Requested By: Amy Jordan (07/12/2010), Implemented By: Simon Janes (08/12/2010)
                        ' RSH (Rivka Hanoman) added to users of the daily sales report.
    rev_no = "17.05.05" ' Requested By: Jan Unwin (16/11/2010), Implemented By: Simon Janes (05/01/2011)
                        ' The 'Plot' field is now printed as a 4th description line. Plot is brought across from SOP and COFF (PlotNotes).
    rev_no = "17.05.06" ' Required for VAT rate change to 20% on 4/1/2011, Implemented By: Andy Downes (07/01/2011)
                        ' AmendBPVATCode and AmendSPVatCode changed
    rev_no = "17.05.07" ' Required for VAT rate change to 20% on 4/1/2011, Implemented By: Andy Downes (12/01/2011)
                        ' AmendSPVatCode changed after cutoff so no more 17.5% invoices can be produced
    rev_no = "17.05.08" ' Requested By: Amy Jordan (24/01/2011), Implemented By: Andy Downes (26/01/2011)
                        ' EDI Outbox moved out of Supervisor sub-menu into EDI sub-menu
    rev_no = "17.05.09" ' Requested By: Janet Smith (27/01/2011), Implemented By: Simon Janes (26/01/2011)
                        ' Proforma invoices no longer save 'Text1' into the database for empty fields.
                        ' Proforma invoices no longer print blank description lines.
    rev_no = "17.05.10" ' Requested By: Andy Downes (02/02/2011), Implemented By: Andy Downes (02/02/2011)
                        ' Small changes to headings in Corium Invoice Report
    rev_no = "17.05.11" ' Requested By: Amy Jordan (18/02/2011), Implemented By: Simon Janes (22/02/2011)
                        ' The freeform invoice screen has been modified to make it easier to select the right product.
    rev_no = "17.05.12" ' Requested By: Amy Jordan (23/02/2011), Implemented By: Simon Janes (23/02/2011)
                        ' Wrapped llun around the SP invoice number when adding lines to BP invoice against undercharge (invalid use of null).
    rev_no = "17.05.13" ' Requested By: Mandy Davis (24/02/2011), Implemented By: Simon Janes (03/03/2011)
                        ' Users are warned when printing SP invoices and credits for SAFRAN0037 that they need emailing.
    rev_no = "17.05.14" ' Requested By: Sarah Lake (03/02/2011), Implemented By: Simon Janes (03/03/2011)
                        ' Users are warned when printing SP invoices and credits for JESSEL0037 and STRATT0037 that they need emailing.
    rev_no = "17.05.15" ' Requested By: Emma Partridge (16/03/2011), Implemented By: Andy Downes(23/03/2011)
                        ' Delete button added to Agent Schedule so lines for which an invoie will never be received can now be deleted
                        ' Note that this makes no adjustments to trnlogsp or Managers Returns etc
    rev_no = "17.05.16" ' Requested By: Amy Jordan (01/04/2011), Implemented By: Simon Janes (01/04/2011)
                        ' Kerrie Sheppard (KAS) has been added to the daily sales reports users.
    rev_no = "17.05.17" ' Requested By: Emma May (05/04/2011), Implemented By: Simon Janes (05/04/2011)
                        ' The suppliers invoice number stored when importing EDI is now 17 chars rather then 15 as it was cutting off the Motherwell number.
    rev_no = "17.06.00" ' Requested By: Robert Guilfoyle (15/04/2011), Implemented By: Simon Janes (19/04/2011)
                        ' New report to show invoices where the BP was posted in a different date to the SP.
    rev_no = "17.06.01" ' Requested By: Sarah Lake (05/05/2011), Implemented By: Simon Janes (05/05/2011)
                        ' Tweaked the print & delete button on the EDI inbox screen (further to v17.05.17)
    rev_no = "17.06.02" ' Requested By: Andy Downes (25/03/2011), Implemented By: Simon Janes (10/05/2011)
                        ' Statements can now be emailed to customers.
                        ' Requested By: Andy Downes (18/04/2011), Implemented By: Simon Janes (10/05/2011)
                        ' JTS, TJB, BXC, LFB and SWD can now print pro-forma invoices.
    rev_no = "17.06.03" ' Requested By: Andy Downes (18/04/2011), Implemented By: Simon Janes (10/05/2011)
                        ' JTS, TJB, BXC, LFB and SWD can now create pro-forma invoices.
    rev_no = "17.06.04" ' Requested By: Amy Jordan (03/03/2011), Implemented By: Simon Janes (18/05/2011)
                        ' Invoices can now be automatically invoiced during the print routine (AXJ only for testing).
    rev_no = "17.06.05" ' Requested By: Amy Jordan (23/05/2011), Implemented By: Simon Janes (23/05/2011)
                        ' If the last invoice is an email one then it should still work now.
    rev_no = "17.06.06" ' Requested By: Robert Guilfoyle (25/05/2011), Implemented By: Simon Janes (26/05/2011)
                        ' All branch users can now create and print pro-forma invoices.
    rev_no = "17.06.07" ' Requested By: Andy Downes (26/05/2011), Implemented By: Simon Janes (27/05/2011)
                        ' Modified v17.06.06 slightly to allow only people that ask for it so we have more control.
    rev_no = "17.06.08" ' Requested By: Janet Smith (07/06/2011), Implemented By: Simon Janes (07/06/2011)
                        ' The pro-forma routines referenced 'settlementdiscount' which was incorrect, should have been 'spdisc'.
    rev_no = "17.06.09" ' Requested By: Simon Janes (03/06/2011), Implemented By: Simon Janes (09/06/2011)
                        ' The email statements now use the statement tables RM30701 and RM30702 that are created from Dynamics.
    rev_no = "17.06.10" ' Requested By: Robert Guilfoyle (07/06/2011), Implemented By: Simon Janes (15/06/2011)
                        ' Added a warning to the user whan a zero value SP invoice is saved.
                        ' All freeform options now have the new product drop downs.
    rev_no = "17.07.00" ' Requested By: Andy Downes (13/01/2011), Implemented By: Simon Janes (16/06/2011)
                        ' Users are warned to tell IT when invoices are posted for customers on stop. This will eventually be replaced with automated emailing.
    rev_no = "17.07.01" ' Requested By: Jeannette Looker (16/06/2011), Implemented By: Simon Janes (16/06/2011)
                        ' Modified the BP freeform invoice/credit windows to save properly with the new salesperson drop downs.
    rev_no = "17.07.02" ' Requested By: Jeannette Looker (17/06/2011), Implemented By: Simon Janes (17/06/2011)
                        ' Tweaked the freeform windows to warn user when not all products options are selected.
    rev_no = "17.07.03" ' Requested By: Lorraine Blackburn (22/06/2011), Implemented By: Simon Janes (22/06/2011)
                        ' Username for branch logins (eg REB, SCB etc) have been removed so user must enter their own.
    rev_no = "17.08.00" ' Requested By: Martyn Wright (09/06/2011), Implemented By: Simon Janes (22/06/2011)
                        ' The emailed statements now send automatically after a successfull test in June 2011.
    rev_no = "17.08.01" ' Requested By: Lorraine Blackburn (23/06/2011), Implemented By: Simon Janes (23/06/2011)
                        ' The pro-forma comments that are saved with the invoice now print (was checking 'sidetcmt' instead of 'pfsidetcmt').
    rev_no = "17.08.02" ' Requested By: Andy Downes (13/01/2011), Implemented By: Simon Janes (24/06/2011)
                        ' The change made in v17.07.00 has been changed from a message box to an automated email to the relevant RMD.
    rev_no = "17.08.03" ' Requested by Amy Jordan (29/06/2011), Implemented By: Simon Janes (29/06/2011)
                        ' Tweaked the invoice email routine so it no longer clears the email address before trying to send.
                        ' Released the invoice email function to everyone, not just AXJ.
    rev_no = "17.08.04" ' Requested By: Martin Rudge (29/06/2011), Implemented By: Simon Janes (30/06/2011)
                        ' Removed Martin Rudge as a recipient for the invoice/hold warning email, replaced with Amy Jordan.
                        ' Requested By: Andy Downes (30/06/2011), Implemented By: Simon Janes (30/06/2011)
                        ' Added the last 5 credit control notes to the invoice/hold warning.
    rev_no = "17.08.05" ' Requested By: Andy Downes (01/07/2011), Implemented By: Simon Janes (01/07/2011)
                        ' Added the invoice value to the automated invoice/stop email.
    rev_no = "17.08.06" ' Requested By: Amy Jordan (06/07/2011), Implemented By: Andy Downes (06/07/2011)
                        ' Temporary fix in SPInvPrint so an email address type 3 in RM00106 is ignored and a paper invoice is printed
    rev_no = "17.08.07" ' Requested By: Amy Jordan (06/07/2011), Implemented By: Simon Janes (11/07/2011)
                        ' Invoice email address is now stored as 'Email_Type' 2 rather than 3.
    rev_no = "17.08.08" ' Requested By: Amy Jordan (06/07/2011), Implemented By: Simon Janes (11/07/2011)
                        ' Users are now warned when an invoice is automatically emailed.
                        ' Zero value SP invoices are always printed even if an email address is found.
    rev_no = "17.08.09" ' Requested By: Credit Control Meeting (12/07/2011), Implemented By: Simon Janes (13/07/2011)
                        ' Only email addresses that include an '@' are selected, this gets round 'NO' being entered in the Dynamics email field.
    rev_no = "17.08.10" ' Requested By: Robert Guilfoyle (13/07/2011), Implemented By: Simon Janes (13/07/2011)
                        ' Invoices to be emailed now get saved in the users Outlook drafts folder to be sent the following day instead of instantly sending.
    rev_no = "17.08.11" ' Requested By: Sarah Lake (02/08/2011), Implemented By: Simon Janes (02/08/2011)
                        ' Printing Motherwell EDI invoices now works (invoice number too long).
    rev_no = "17.08.12" ' Requested By: Robert Guilfoyle (09/08/2011), Implemented By: Simon Janes (10/08/2011)
                        ' The Corium deliveries report no longer restricts the license fees to tiles, all products are included.
    rev_no = "17.08.13" ' Requested By: Rivka Hanoman (12/09/2011), Implemented By: Simon Janes (14/09/2011)
                        ' Reading autmated emails were accidentally missed off the list, these now go to Amy as the other branched do.
    rev_no = "17.08.14" ' Requested By: Mark Phillips (15/09/2011), Implemented By: Simon Janes (15/09/2011)
                        ' Added 'markphillips@taylor.maxwell.co.uk' to the CC option for on stop invoice warning.
    rev_no = "17.08.15" ' Requested By: Andy Downes (30/09/2011), Implemented By: Andy Downes (30/09/2011)
                        ' Chimneys button introduced to PakagingWaste screen
    rev_no = "17.08.16" ' Requested By: Sarah Lake (10/11/2011), Implemented By: Simon Janes (10/11/2011)
                        ' The summary SP invoice was still calculating the VAT at 17.%, it is now set to 20%.
    rev_no = "17.08.17" ' Requested By: Kerrie Shepherd (15/11/2011), Implemented By: Simon Janes (15/11/2011)
                        ' 'BPDebitSize2' was selecting the order quantity based on call-off and line which caused problems as no branch was defined....sorted!
    rev_no = "17.08.18" ' Requested By: Bam Nuttall, Implemented By: Andy Downes (21/11/2011)
                        ' Invoiceprint amended so no paper invoice is produced for BAMNUT0001 group
    rev_no = "17.08.19" ' Requested By: Robert Guilfoyle (28/11/2011), Implemented By: Simon Janes (28/11/2011)
                        ' Users are warned when attempting to invoice 'STOCKA0047' (Avonmouth stock of steel rails).
    rev_no = "17.08.20" ' Requested By: Amy Jordan (29/11/2011), Implemented By: Simon Janes (29/11/2011)
                        ' Added EJP to the list of user that see the 'Supervisor Options'.
    rev_no = "18.00.00" ' Requested By: Simon Janes (17/11/2011), Implemented By: Simon Janes (17/11/2011)
                        ' Implemented the new logo and font.
                        ' Requested By: Robert Guilfoyle (28/11/2011), Implemented By: Simon Janes (28/11/2011)
                        ' All print buttons now ask the user to select a printer.
    rev_no = "18.00.01" ' Requested By: Martyn Wright (01/12/2011), Implemented By: Simon Janes (01/12/2011)
                        ' Reprinting an invoice asked for the printer to be selected twice, it now only asks one time.
                        ' Logos moved from '\\192.168.10.4\New TM Logo\Logos\TMB\' to '\\192.168.10.3\Intranet\Logos\TMB\' (everyone has access).
    rev_no = "18.00.02" ' Requested By: Martyn Wright (01/12/2011), Implemented By: Simon Janes (01/12/2011)
                        ' The first description line no longer prints in uppercase (looks better and whole line fits in).
    rev_no = "18.00.03" ' Requested By: Robert Guilfoyle (06/12/2011), Implemented By: Simon Janes (06/12/2011)
                        ' Added the bank details on pro-forma invoices.
    rev_no = "18.00.04" ' Requested By: Mandy Davis (07/12/2011), Implemented By: Simon Janes (07/12/2011)
                        ' Logos now print for the branch on the document rather than the branch currently logged into.
    rev_no = "18.00.05" ' Requested By: Simon Janes (15/12/2011), Implemented By: Simon Janes (15/12/2011)
                        ' The freeform invoices and credits now save a zero in CraneLinevalGBP, BandLinevaGBP and HaulLinevalGBP instead of leaving them as nulls.
    rev_no = "18.00.06" ' Requested By: Jeannette Looker (19/12/2011), Implemented By: Simon Janes (19/12/2011)
                        ' Tweaked changes made in v18.00.05 as it failed to post properly due to a syntax error.
    rev_no = "18.00.07" ' Requested By: Robert Guilfoyle (05/01/2012), Implemented By: Simon Janes (05/01/2012)
                        ' The commission on the daily sales report wasn't calculating properly when run for all salesperson initials as it was set at 50%.
                        ' It now uses the percentage stored on the salesperson card.
    rev_no = "18.00.08" ' Requested By: Kerrie Shepherd (23/01/2012), Implemented By: Simon Janes (23/01/2012)
                        ' The customer VAT number was not printing properly on debit notes as the recordset was not created before it was being accessed.
    rev_no = "18.00.09" ' Requested By: Rivka Hanoman (24/01/2012), Implemented By: Simon Janes (24/01/2012)
                        ' The changes made in v18.00.08 copied to every print routine as some were going wrong.
    rev_no = "18.00.10" ' Requested By: Amy Jordan (25/01/2012), Implemented By: Simon Janes (25/01/2012)
                        ' The changes made in v18.00.09 somehow didn't work on debit notes so this has been corrected.
    rev_no = "18.00.11" ' Requested By: Rivka Hanoman (30/01/2012), Implemented By: Simon Janes (31/01/2012)
                        ' EDI invoices where the suppliers quantity is greater than the call-off quantity now fail.
    rev_no = "18.00.12" ' Requested By: Kerrie Shepherd (01/02/2012), Implemented By: Simon Janes (01/02/2012)
                        ' Tweaked the changes in v18.00.11 as till sales don't have a call-off.
    rev_no = "18.00.13" ' Requested By: Amy Jordan (01/02/2012), Implemented By: Andy Downes (09/02/2012)
                        ' AgentInvoiceInput!cmdSave button amended to temporarily reject invoice if supplier invoice amount <> sum of lines
    rev_no = "18.00.14" ' Requested By Nick Stubbs (09/02/2012), Implemented By Simon Janes (20/02/2012)
                        ' The email statements/remittances now print the currency (£, € and $) according to the customer card.
    rev_no = "18.00.15" ' Requested By Amy Jordan (13/02/2012), Implemented By Simon Janes (21/02/2012)
                        ' Removed Emma May (ELM) and Sarah Lake (SLL) from the supervisore options.
    rev_no = "18.00.16" ' Requested By Robert Guilfoyle (27/02/2012), Implemented By Simon Janes (27/02/2012)
                        ' Added the 'payment by credit card....' statement to the pro forma invoices.
    rev_no = "18.00.17" ' Requested By Simon Janes (28/02/2012), Implemented By Simon Janes (27/02/2012)
                        ' Tidied and updated the 'Adjust Theoretical BP' screens.
    rev_no = "18.00.18" ' Requested By Rivka Hanoman (05/03/2012), Implemented By Simon Janes (28/02/2012)
                        ' The quantity test when importing EDI has been moved above the pidettmp creation. Resolves part posted transactions.
    rev_no = "18.00.19" ' Requested By Craig Powis (14/03/2012), Implemented By Simon Janes (14/03/2012)
                        ' The BP theoretical adjustment screen can now change credits too.
    rev_no = "18.01.00" ' Requested By Robert Guilfoyle (08/03/2012), Implemented By Simon Janes (26/03/2012)
                        ' Changed the VAT wording to be printed on invoices and credits.
    rev_no = "18.01.01" ' Requested By Amy Jordan (28/03/2012), Implemented By Simon Janes (28/03/2012)
                        ' Printing freeform SP invoices now works again after changes in v18.01.00.
    rev_no = "18.01.02" ' Requested By Amy Jordan (28/03/2012), Implemented By Andy Downes (03/04/2012)
                        ' Agents invoices with total not matching the schedule can now be processed. Any undercharge amount OK but only overcharge < £10 accepted
                        ' Extra line for under/overcharge amount is inserted into dbo_pidettmp
    rev_no = "18.01.03" ' Requested By Amy Jordan (28/03/2012), Implemented By Andy Downes (04/04/2012)
                        ' BPInvPost.btnpost - test for zero pidettmp record replaced so records created in 18.01.02 arent ignored
                        ' BPInvPost.btnpost - SQL code for removal of matching sidetpend record now checks for supplier so agent invoice doesnt remove BP supplier
    rev_no = "18.01.04" ' Requested By Andy Downes (04/04/2012), Implemented By Andy Downes (20/04/2012)
                        ' Removal of SIHEADPEND records if no matching SIDETPEND are found reinstated to BPINVPOST.
    rev_no = "18.01.05" ' Requested By Amy Jordan (16/05/2012), Implemented By Andy Downes (16/05/2012)
                        ' SLL added to list of Supervisors
    rev_no = "18.01.06" ' Requested By Robert Guilfoyle (30/05/2012), Implemented By Simon Janes (30/05/2012)
                        ' TLB and SED added to Reading users with permission to raise and print pro forma invoices.
    rev_no = "18.01.07" ' Requested By Amy Jordan (25/05/2012), Implemented By Simon Janes (31/05/2012)
                        ' Added Amy Everett (AXE) to the daily sales report options.
    rev_no = "18.01.08" ' Requested By Emma Partridge (31/05/2012), Implemented By Simon Janes (31/05/2012)
                        ' Printing paper/email invoices will now work properly.
    rev_no = "18.01.09" ' Requested By Robert Guilfoyle (27/06/2012), Implemented By Simon Janes (28/05/2012)
                        ' All branch users now have access to raise and print pro forma invoices.
    rev_no = "18.01.10" ' Requested By Higgins via Tradex (27/06/2012), Implemented By Andy Downes (02/07/2012)
                        ' Higgins Homes and Higgins Construction added to Tradex EDI out customers
    rev_no = "18.01.11" ' Requested By Robert Guilfoyle (03/07/2012), Implemented By Simon Janes (03/07/2012)
                        ' robertguilfoyle@taylor.maxwell.co.uk has been added to the list of people who receive invoice warnings.
    rev_no = "18.01.12" ' Requested By Amy Everett (04/07/2012), Implemented By Simon Janes (04/07/2012)
                        ' Wrapped lunno around the invoiced qty field on the call-off table when posting credit notes due to null error.
    rev_no = "18.01.13" ' Requested By Robert Guilfoyle (17/07/2012), Implemented By Simon Janes (17/07/2012)
                        ' When saving agent invoices it now checks open periods to avoid posting errors.
    rev_no = "18.01.14" ' Requested by Rivka Hanoman (20/07/2012), Implemented by Andy Downes (24/07/2012)
                        ' SpInvpost.btnpost amended so we dont create a pallet invoice with zero value (see 42128054)
    rev_no = "18.01.15" ' Requested By Higgins via Tradex (27/06/2012), Implemented By Andy Downes (02/08/2012)
                        ' Invoiceprint amended so HIGGIN0001 and HIGGIN0101 invoices will no longer be printed in a batch. Print Copy Invoice still works
    rev_no = "18.01.16" ' Requested By Sarah Lake (13/09/2012), Implemented By Simon Janes (13/09/2012)
                        ' Modified the SP invoice email code as 1 or 2 invoices got sent to the wrong customer. Looks impossible but it happened.
    rev_no = "18.01.17" ' Requested By Sarah Lake (14/09/2012), Implemented By Simon Janes (13/09/2012)
                        ' 18.01.14 removed as zero SP invoices need to be cretaed in trnlogsp for Invoice Register reports to show the BP and to update the Call-Off
    rev_no = "18.01.18" ' Requested By Sarah Lake & Emma Partridge (19/09/2012), Implemented By Simon Janes (19/09/2012)
                        ' Stopped emailing SP invoices automatically due to incorrect email address being selected - needs testing in controlled environment.
    rev_no = "18.01.19" ' Requested By Simon Janes (17/10/2012), Implemented By Simon Janes (17/10/2012)
                        ' Added Avonmouth to all yard code.
    rev_no = "18.01.20" ' Requested By Sarah Lake (22/10/2012), Implemented By Simon Janes (23/10/2012)
                        ' The SP invoice delivery date cannot be later than the invoice date.
    rev_no = "18.02.00" ' Requested By Sarah Lake & Emma Partridge (22/10/2012), Implemented By Simon Janes (01/11/2012)
                        ' Reinstated the emailing of SP invoices after improving the routines used.
                        ' Accounts have been warned that they MUST check all invoice emails before sending.
    rev_no = "18.02.01" ' Requested By Sarah Lake (14/11/2012), Implemented By Simon Janes (15/11/2012)
                        ' The BP invoice date cannot be later than 'today'.
                        ' Requested By Emma Partridge (15/11/2012), Implemented By Simon Janes (15/11/2012)
                        ' Wrapped LLUN around the addres in the EDI routines.
    rev_no = "18.02.02" ' Requested By Amy Everett (05/12/2012), Implemented By Simon Janes (05/12/2012)
                        ' Stopped the SP invoices being emailed automatically.
    rev_no = "18.02.03" ' Requested By Tim Manning (07/01/2013), Implemented By Andy Downes(07/01/2013)
                        ' Dates updated in static text fields on PackagingWaste
    rev_no = "18.02.04" ' Requested By Emma Partridge (16/01/2013), Implemented By Andy Downes(16/01/2013)
                        ' SPInvDet and SPPFInvDet have had the max length removed from the plot fields.
    rev_no = "18.02.05" ' Requested By Amy Everett (05/12/2012), Implemented By Simon Janes (19/02/2013)
                        ' Added a check during SP invoice printing that emails 'simonjanes@taylor.maxwell.co.uk'.
    rev_no = "18.02.06" ' Requested By Amy Everett (05/12/2012), Implemented By Simon Janes (22/02/2013)
                        ' Tweaked the change in v18.02.05 as it was picking up statement email addresses as well as invoice ones.
    rev_no = "18.02.07" ' Requested By Amy Everett (05/12/2012), Implemented By Simon Janes (22/02/2013)
                        ' Tweaked the change in v18.02.05 as it failing during the print routine.
    rev_no = "18.02.08" ' Requested By Amy Everett (05/12/2012), Implemented By Simon Janes (03/04/2013)
                        ' Moved the email invoice testing to the next stage, entire email will be sent to SEJ rather than just the details.
    rev_no = "18.02.09" ' Requested By Sarah Lake (05/04/2013), Implemented By Simon Janes (08/04/2013)
                        ' Removed 'documents@taylor.maxwell.co.uk' from the BCC option on emails as it no longer exists.
    rev_no = "18.02.10" ' Requested By Amy Everett (05/12/2012), Implemented By Simon Janes (08/04/2013)
                        ' Email invoicing has been released to users for testing, they will all be asked to check the draft emails before sending.
    rev_no = "18.02.11" ' Requested By Rivka Hanoman (10/04/2013), Implemented By Simon Janes (10/04/2013)
                        ' Multiple invoices to the customer now print on seperate pages rather than overprinting.
    rev_no = "18.03.00" ' Requested By Martin Rudge (14/03/2013), Implemented By Simon Janes (12/04/2013)
                        ' Both Reading and Winchester branches are available to select now.
    rev_no = "18.03.01" ' Requested By Sarah Lake (17/04/2013), Implemented By Simon Janes (17/04/2013)
                        ' Added a 28 -> 30 conversion into the BranchNumber routine to allow WN EDI.
    rev_no = "18.03.02" ' Requested By Rivka Hanoman (18/04/2013), Implemented By Simon Janes (18/04/2013)
                        ' Emailed invoices (random ones) no longer start with a blank page.
    rev_no = "18.03.03" ' Requested By Robert Guilfoyle (09/04/2013), Implemented By Simon Janes (19/04/2013)
                        ' The main screen now has information about unposted and unprinted invoices/batches.
    rev_no = "18.03.04" ' Requested By Robert Guilfoyle (19/04/2013), Implemented By Simon Janes (24/04/2013)
                        ' The unposted and unprinted info has been reduced to just branch names.
    rev_no = "18.03.05" ' Requested By Sarah Lake (23/04/2013), Implemented By Simon Janes (25/04/2013)
                        ' Pro-forma and haulage screens now use gstrBranchLetters for the onscreen order prefix box.
    rev_no = "18.03.06" ' Requested By Andy Downes (23/04/2013), Implemented By Andy Downes (29/04/2013)
                        ' Changes to Insurance reports to split categories
    rev_no = "18.03.07" ' Requested By Sarah Lake (24/05/2013), Implemented By Andy Downes (24/05/2013)
                        ' Updated the holds screen to work for both RE and WN order numbers.
    rev_no = "18.03.08" ' Requested By Robert Guilfoyle (17/06/2013), Implemented By Simon Janes (18/06/2013)
                        ' The invoice count report has been updated to run on-screen, export to Excel and include credit notes.
    rev_no = "18.03.09" ' Requested By Amy Jordan (26/06/2013), Implemented By Simon Janes (26/06/2013)
                        ' amyjordan@taylor.maxwell.co.uk has been replaced with sarahlake@taylor.maxwell.co.uk
    rev_no = "18.03.10" ' Requested By Simon Janes (19/08/2013), Implemented By Simon Janes (19/08/2013)
                        ' All ex-works haulage invoices were being posted as 'HF' instead of getting the haulage code (HB, HC etc.) from the order/invoice.
    rev_no = "18.03.11" ' Requested By Robert Guilfoyle (07/10/2013), Implemented By Simon Janes (07/10/2013)
                        ' The options to delete sidetpend and sidetpendhaul records has been updated to ignore an 'I' if it exists in the invoice number.
    rev_no = "18.03.12" ' Requested By Sarah Lake (04/10/2013), Implemented By Simon Janes (07/10/2013)
                        ' sarahlake@taylor.maxwell.co.uk has been replaced with emmapartridge@taylor.maxwell.co.uk
    rev_no = "18.04.00" ' Requested By EDAG Meeting (12/06/2013), Implemented By Simon Janes (14/10/2013)
                        ' Invoices now pick up the line specific buyers order number from the order when being processed.
    rev_no = "18.04.01" ' Requested By Emma Partridge (15/10/2013), Implemented By Simon Janes (15/10/2013)
                        ' Tweaked changes in v18.04.00 by wrapping llun around the buyers_order_line in the INSERT.
    rev_no = "18.04.02" ' Requested By Emma Partridge (16/10/2013), Implemented By Simon Janes (16/10/2013)
                        ' Added Keely Pearce (KMP) to users able to see the Daily Sales Report.
    rev_no = "18.04.03" ' Requested By Robert Guilfoyle (26/06/2013), Implemented By Simon Janes (17/10/2013)
                        ' Replicated the 'Reports' -> 'Corium' reports but for John Nolan (JXN) in 'Reports' -> 'John Nolan'
    rev_no = "18.04.04" ' Requested By Robert Guilfoyle (29/10/2013), Implemented By Simon Janes (05/11/2013)
                        ' The freeform BP screen now has the specifer on it to allow selection when Corium.
    rev_no = "18.04.05" ' Requested By Sarah Lake (06/11/2013), Implemented By Simon Janes (06/11/2013)
                        ' The EDI posting now copies the actual into the pi temp tables instead of calculating the theo(?).
    rev_no = "18.04.06" ' Requested By Simon Janes (19/12/2013), Implemented By Simon Janes (19/12/2013)
                        ' Added a function to the supervisor options to allow the moving of an invoice from one call-off to another.
    rev_no = "18.04.07" ' Requested By Simon Janes (02/01/2014), Implemented By Simon Janes (02/01/2014)
                        ' The correct modified date is used for changes in v18.04.06
    rev_no = "18.04.08" ' Requested By Jeannette Looker (10/01/2014), Implemented By Simon Janes (10/01/2014)
                        ' JAL can now email statements.
    rev_no = "18.04.09" ' Requested By Nick Stubbs (30/01/2014), Implemented By Chris Moss (31/01/2014)
                        ' NHS can now email statements.
    rev_no = "18.04.10" ' Requested By Robert Guilfoyle (20/02/2014), Implemented By Simon Janes (20/02/2014)
                        ' Tidied up access to the supervisor options.
                        ' Moved the email statements option out of supervisor options.
    rev_no = "18.04.11" ' Requested By Credit Control Meeting (26/02/2014), Implemented By Simon Janes (20/03/2014)
                        ' When invoices are reprinted they now get the buyers order number from the order rather than what is saved on the invoice line.
    rev_no = "18.04.12" ' Requested By Credit Control Meeting (26/02/2014), Implemented By Simon Janes (25/03/2014)
                        ' When credits are reprinted they now get the buyers order number from the order rather than what is saved on the invoice line.
    rev_no = "18.04.13" ' Requested By Accounts Department (11/04/2014), Implemented By Simon Janes (24/03/2014)
                        ' The agent invoices now post the actual BP as well as the Theoretical one.
    rev_no = "18.04.14" ' Requested By Emma Partridge (07/05/2014), Implemented By Simon Janes (08/05/2014)
                        ' When rasing an SP invoice it now shows all revisions rather than those within the last 2 years.
    rev_no = "18.04.15" ' Requested By Emma Partridge (21/05/2014), Implemented By Simon Janes (21/05/2014)
                        ' The sp invoice layout has been revised by adding more checks for the bottom of the page.
    rev_no = "18.04.16" ' Requested By Martin Rudge (13/06/2014), Implemented By Simon Janes (16/06/2014)
                        ' A new 'Cladding Income' column has been added to the Daily Sales Report.
                        ' To accomidate the ablove better the format has been changed to a grid.
    rev_no = "18.04.17" ' Requested By Emma Partridge (17/06/2014), Implemented By Simon Janes (17/06/2014)
                        ' The holds screen grid has been increased in size and font for clearer reading.
    rev_no = "18.04.18" ' Requested By Sarah Lake (02/07/2014), Implemented By Simon Janes (03/07/2014)
                        ' The daily sales report now culculates the number of invoices correctly.
    rev_no = "18.04.19" ' Requested By Emma Partridge (17/07/2014), Implemented By Simon Janes (17/07/2014)
                        ' Tegan Bowers now has access to the daily sales report screen.
    rev_no = "18.04.20" ' Requested By Martin Etchells (18/07/2014), Implemented By Simon Janes (18/07/2014)
                        ' Added square yard unit of measure (sqy).
    rev_no = "18.04.21" ' Requested By Nick Stubbs (23/07/2014), Implemented By Simon Janes (23/07/2014)
                        ' Added Alison Moss (AGM) to the user who can see the email statements option.
    rev_no = "18.04.22" ' Requested By Martyn Wright (08/08/2014), Implemented By Simon Janes (08/08/2014)
                        ' Plot numbers printed on invoices are now fetched from the order header.
    rev_no = "18.04.23" ' Requested By Emma Partridge (19/08/2014), Implemented By Simon Janes (19/08/2014)
                        ' The invoice count report now shows a seperate number for EDI.
    rev_no = "18.04.24" ' Requested By Tim Manning (19/09/2014), Implemented By Simon Janes (19/09/2014)
                        ' The automated emails for invoices now have an HTML formatted body including a pretty good effort on a signature.
    rev_no = "18.04.25" ' Requested By Emma Partridge (29/09/2014), Implemented By Simon Janes (29/09/2014)
                        ' The remove holds screen has been modified to make more room for the 'Show All Branches' option.
    rev_no = "18.04.26" ' Requested By Adam Casey (29/09/2014), Implemented By Andy Downes (21/10/2014)
                        ' Lovell Partenership added to EDI customers
    rev_no = "18.04.27" ' Requested By Robert Guilfoyle (30/09/2014), Implemented By Simon Janes (27/10/2014)
                        ' Louise Cameron (LZC) can now see the daily sales report.
                        ' Requested By Robert Guilfoyle (27/10/2014), Implemented By Simon Janes (27/10/2014)
                        ' Email address not containing '@' are ignored to accomodate a date being entered in the email field to show they have requestd not to have emails sent.
    rev_no = "18.04.28" ' Requested By Tegan Bowers (10/11/2014), Implemented By Simon Janes (10/11/2014)
                        ' The move call-off routine now checks the following:   the from and to call-offs are not the same.
                        '                                                       the first call-off must be invoiced.
                        '                                                       the second call-off must not be invoiced.
    rev_no = "18.04.29" ' Requested By Tim Manning (11/12/2014), Implemented By Simon Janes (11/12/2014)
                        ' The commission on the daily sales report has been modifed to use the correct percentages.
    rev_no = "18.04.30" ' Requested By Tim Manning (12/12/2014), Implemented By Simon Janes (12/12/2014)
                        ' Further improvements to v18.04.29
    rev_no = "18.04.31" ' Requested By Credit Control Meeting (26/11/2014), Implemented By Andy Downes (18/12/2014)
                        ' New report created "Missing Statement email addresses"
    rev_no = "18.04.32" ' Requested By Martin Rudge (04/12/2014), Implemented By Andy Downes (23/12/2014)
                        ' Invoices for TAYLOR0004 and works GRAHAMPEVETT no longer have BP or haulage pending records set up.
    rev_no = "18.04.33" ' Requested By Credit Control Meeting (26/11/2014), Implemented By Andy Downes (6/1/2015)
                        ' Missing statement and invoice addresses can now be reported
    rev_no = "18.04.34" ' Requested By Rob Guilfoyle (07/01/2015), Implemented By Andy Downes (7/1/2015)
                        ' Report produced in 18.04.33 now shows last invoice/credit note date
    rev_no = "18.04.35" ' Requested By Rob Guilfoyle (07/01/2015), Implemented By Andy Downes (7/1/2015)
                        ' 18.04.34 mod enhanced again to show contents of email address field Email_Recipient if not an email address
    rev_no = "18.04.36" ' Requested By Tegan Bowers (30/01/2015), Implemented By Simon Janes (02/02/2015)
                        ' Line unit and total BP values now round to 2 decimal places instead of 3 due to overcharge errors.
                        ' If it needs reversing search for this rev_no (18.04.36)
    rev_no = "18.04.37" ' Requested By Emma Partridge (02/02/2015), Implemented By Andy Downes (03/02/2015)
                        ' Lovells EDI now live and tested via group code in RM00101!CPRCSTNM rather than RM00101!BANKNAME
    rev_no = "18.04.38" ' Requested By Emma Partridge (02/02/2015), Implemented By Simon Janes (20/02/2015)
                        ' Replaced DOMDocument40 with DOMDocument60 to resolve ActiveX errors when doing EDI out.
    rev_no = "18.04.39" ' Requested By Tegan Bowers (17/02/2015), Implemented By Simon Janes (24/02/2015)
                        ' Reversed the changes made in v18.04.36
    rev_no = "18.04.40" ' Requested By Laveena Chana (26/02/2015), Implemented By Simon Janes (26/02/2015)
                        ' The SP invoice print routine now ignores customers where the BANKNAME = EDI or the Printed flag <> 0.
    rev_no = "18.04.41" ' Requested By Tim Manning (03/03/2015), Implemented By Simon Janes (03/03/2015)
                        ' Pakaging Waste Brick report updated. Hanson Measham no longer excluded.
    rev_no = "19.01.01" ' Requested By Andy Downes (29/01/2015), Implemented By Simon Janes (08/04/2015)
                        ' New version to incorporate new HMRC rules for settlemnet discount from 1/4/2015
    rev_no = "19.01.02" ' Requested By Emma Partridge (14/04/2015), Implemented By Simon Janes (14/04/2015)
                        ' LXM now has access to the daily sales report.
    rev_no = "19.01.03" ' Requested By Rob guilfoyle (24/02/2015), Implemented By Simon Janes (15/04/2015)
                        ' A warning that Lovell undercharges should be approved by a manager has been added.
                        ' All Lovell EDI undercharges will fail so that they can be entered/approved manually.
    rev_no = "19.01.04" ' Requested By Lovell EDI (13/04/2015), Implemented By Simon Janes (16/04/2015)
                        ' Changes made to the EDI out routines as the XML format was inconsistent.
    rev_no = "19.01.05" ' Requested By Emma Partridge (20/04/2015), Implemented By Simon Janes (20/04/2015)
                        ' Added Cladding to the daily sales report.
    rev_no = "19.01.06" ' Requested By Rob Guilfoyle (14/05/2015), Implemented By Andy Downes (14/05/2015)
                        ' Missing email address report allows selection of last date printed
    rev_no = "19.01.07" ' Requested By Rob Guilfoyle (26/05/2015), Implemented By Andy Downes (14/05/2015)
                        ' New report to print customers with statement printed since a date but no email address for the statement
    rev_no = "19.01.08" ' Requested By Rob Guilfoyle (26/05/2015), Implemented By Andy Downes (08/06/2015)
                        ' New report to print customers with o/s balance but no email address for the invoice
    rev_no = "19.01.09" ' Requested By Simon Janes (12/06/2015), Implemented By Simon Janes (12/06/2015)
                        ' Adding Cladding to the automated email when invoices are raised for customers on stop.
    rev_no = "19.01.10" ' Requested By Emma Partridge (06/07/2015), Implemented By Simon Janes (06/07/2015)
                        ' The suppliers product code should now work correctly when matching theirs to ours in EDI.
    rev_no = "19.01.11" ' Requested By Emma Partridge (09/07/2015), Implemented By Simon Janes (10/07/2015)
                        ' Added more supplier haulage codes to the EDI product matching routine.
    rev_no = "19.01.12" ' Requested By Emma Partridge (09/07/2015), Implemented By Andy Downes (16/07/2015)
                        ' EDI - Any EDI invoice with CallOff line where D/E = "D" and BP=0 is rejected for manual input as no EDI invoice line will ever be received
    rev_no = "19.01.13" ' Requested By Emma Partridge (21/08/2015), Implemented By Simon Janes (25/08/2015)
                        ' Cladding has been added to the Invoice Count report.
    rev_no = "19.01.14" ' Requested By Rob Guilfoyle (04/09/2015), Implemented By Simon Janes (04/09/2015)
                        ' The invoice count report has been modified to count inv + cr properly.
    rev_no = "19.01.15" ' Requested By Chris Moss (18/09/2015), Implemented By Simon Janes (18/09/2015)
                        ' Changed the email signature log from 192.168.10.3 to the website.
    rev_no = "19.01.16" ' Requested By Robert Guilfoyle (29/09/2015), Implemented By Simon Janes (29/09/2015)
                        ' Updated the statement and invoice email address reports to new format and additioanl information.
    rev_no = "19.01.17" ' Requested By Emma Partridge (22/01/2016), Implemented By Simon Janes (25/01/2016)
                        ' Improved the checks for ensuring the suppliers invoice number is unique and warning the user (search: SUPP INV NO UNIQUE).
    rev_no = "19.01.18" ' Requested By Simon Janes (21/03/2016), Implemented By Simon Janes (21/03/2016)
                        ' The email signature has been adjusted as this is now handled by Exclaimer.
    rev_no = "19.02.00" ' Requested By Simon Janes (24/03/2016), Implemented By Chris Moss (24/03/2016)
                        ' Multi Currency invoicing added
    rev_no = "19.02.01" ' Requested By Gary Bushe (08/04/2016), Implemented By Chris Moss (19/04/2016)
                        ' Customers with BD customer class are now excluded from the missing email address report
    rev_no = "19.02.02" ' Requested By Lisa Corrigan (20/04/2016), Implemented By Chris Moss (20/04/2016)
                        ' Currency is now picked up when auto generating BP from SPInvMain
    rev_no = "19.02.03" ' Requested By Hannah Reid (25/04/2016), Implemented By Chris Moss (25/04/2016)
                        ' Bug fixes in creating undercharges and posting pallet invoices
    rev_no = "19.02.04" ' Requested By Tegan Bowers (04/05/2016), Implemented By Chris Moss (04/05/2016)
                        ' The GoodsBP on the BP invoice has been changed from currency to double to allow for more than 4 decimal places.
                        ' Search for SEJ 04/05/2016
    rev_no = "19.02.05" ' Requested By Chris Moss (21/05/2016), Implemented By Chris Moss (21/05/2016)
                        ' Head office IP address change.
    rev_no = "19.02.06" ' Requested By Commercial Meeting (19/04/2016), Implemented By Simon Janes (25/05/2016)
                        ' Changed the fax number to creditcontrol@taylor.maxwell.co.uk on the bottom of SP invoices.
    rev_no = "19.02.07" ' Requested By Jeannette Looker (24/05/2016), Implemented By Simon Janes (26/05/2016)
                        ' jeannettelooker@taylor.maxwell.co.uk has been added to the BCC field when emailing Winchester invoices.
    rev_no = "19.02.08" ' Requested By Tim Manning (13/07/2016), Implemented By Simon Janes (15/07/2016)
                        ' Stock EDI now picks up the BP from the stock item instead of the order.
    rev_no = "19.02.09" ' Requested By Various (25/07/2016), Implemented By Chris Moss (25/07/2016)
                        ' EDI Out disabled for GALLIF0001, GALLIF0101, GALLIF0011, KEEPMO0001, BEWLEY0001, BELLWA0201 & WILLMO0102
    rev_no = "19.02.10" ' Requested By Andy Downes (28/07/2016), Implemented By Andy Downes (28/07/2016)
                        ' Mods to Insurance reports
    rev_no = "19.02.11" ' Requested By Simon Janes (11/08/2016), Implemented By Simon Janes (11/08/2016)
                        ' Keepmoat EDI live.
    rev_no = "19.03.00" ' Requested By Tina Walsh (12/08/2016), Implemented By Chris Moss (12/08/2016)
                        ' SP Invoices  with different haulage and goods currency rates can now be processed
    rev_no = "19.03.01" ' Requested By Emma Partridge (17/08/2016), Implemented By Chris Moss (17/08/2016)
                        ' The date restriction on the Keepmoat EDI had the day and month round the wrong way, now sorted and working.
    rev_no = "19.03.02" ' Requested By Gary Bushe (23/08/2016), Implemented By Chris Moss (23/08/2016)
                        ' The notes on automatic email for when customer is on stop have been updated
    rev_no = "19.03.03" ' Requested By Andy Downes (23/08/2016), Implemented By Andy ownes(30/08/2016)
                        ' Mods to make Insurance reports easdier to use
    rev_no = "19.03.04" ' Requested By Simon Janes (13/09/2016), Implemented By Simon Janes (13/09/2016)
                        ' Bewley Homes EDI live.
    rev_no = "20.00.00" ' Requested By: Martin Rudge (10/08/2016), Implemented By: Seb Ciechanowski (30/09/2016)
                        ' 3rd salesperson is live.
    rev_no = "20.00.01" ' Requested By: Emma Partridge (06/10/2016), Implemented By: Simon Janes (06/10/2016)
                        ' Non-live EDI customers are now hidden from users <> SEJ to save any confusion.
    rev_no = "20.00.02" ' Requested By: Simon Janes (07/10/2016), Implemented By: Simon Janes (07/10/2016)
                        ' Willmott Dixon EDI live.
    rev_no = "20.00.03" ' Requested By: Tim Manning (11/10/2016), Implemented By: Chris Moss (11/10/2016)
                        ' TM Irish VAT number now printed for Irish invoices
    rev_no = "20.00.04" ' Requested By: Simon Janes (17/10/2016), Implemented By: Simon Janes (17/10/2016)
                        ' Bewley Homes NOT live....too eager! They're looking to go live early November.
    rev_no = "20.00.05" ' Requested By: Simon Janes (17/10/2016), Implemented By: Chris Moss (25/10/2016)
                        ' frmPrinters no longer used. Common dialog now used instead
    rev_no = "20.00.06" ' Requested By: Simon Janes (25/10/2016), Implemented By: Simon Janes (25/10/2016)
                        ' Keepmoat EDI outputs the invoice and delivery dates with different tags.
    rev_no = "20.01.00" ' Requested By: Tim Manning (27/10/2016), Implemented By: Chris Moss (27/10/2016)
                        ' Haulage cost now stored in EUR & GBP for pending haulage records
    rev_no = "20.01.01" ' Requested By: Tim Manning (27/10/2016), Implemented By: Chris Moss (28/10/2016)
                        ' BPSvcInvMain/Det now can handle multi currency
    rev_no = "20.01.02" ' Requested By: Tim Manning (27/10/2016), Implemented By: Chris Moss (01/11/2016)
                        ' For multi currency SP invoices the GBP amount is no longer checked to make sure it adds up. The original currency is still checked
                        ' Sarah Meek can now see daily sales report
    rev_no = "20.01.03" ' Requested By: Tim Manning (02/11/2016), Implemented By: Chris Moss (02/11/2016)
                        ' SP Credits are now possible in multi currency
    rev_no = "20.01.04" ' Requested By: Tim Manning (02/11/2016), Implemented By: Chris Moss (02/11/2016)
                        ' SP Credits can now be printed in multi currency
    rev_no = "20.01.05" ' Requested By: Martyn Wright (07/11/2016), Implemented By: Chris Moss (07/11/2016)
                        ' New credit control users now able to email statements
    rev_no = "20.01.06" ' Requested By: Tim Manning (07/11/2016), Implemented By: Chris Moss (07/11/2016)
                        ' Invoice revisions now pick up multi currency
    rev_no = "20.01.07" ' Requested By: Alexis Marshall (16/11/2016), Implemented By: Chris Moss (16/11/2016)
                        ' Printing of pro-forma invoices from a quote now print the address correctly
    rev_no = "20.01.08" ' Requested By: Emma Partridge (16/11/2016), Implemented By: Chris Moss (21/11/2016)
                        ' Tegan Bowers given supervisor options
    rev_no = "20.01.09" ' Requested By: Tim Manning (23/11/2016), Implemented By: Chris Moss (23/11/2016)
                        ' EDI checks for multi currency orders and fails for manual input
    rev_no = "20.01.10" ' Requested By: Rob Guilfoyle (08/12/2016), Implemented By: Simon Janes (12/12/2016)
                        ' The email statements now get sent from statements@taylor.maxwell.co.uk
                        ' The email statements now have the cuatomer account code in the subject
    rev_no = "20.01.10" ' Requested By: Rob Guilfoyle (14/12/2016), Implemented By: Chris Moss (14/12/2016)
                        ' SendSafeEmail only sends from statements@taylor.maxwell.co.uk when emailing statements
    rev_no = "20.01.11" ' Requested By: Emma Partridge (21/12/2016), Implemented By: Chris Moss (21/12/2016)
                        ' Bug fixed when printing free form invoice footer
    rev_no = "20.01.12" ' Requested By: Simon Janes (06/01/2017), Implemented By: Chris Moss (06/01/2017)
                        ' EDI Import for Wienerberger now checks second code in brick table, because Wienerberger have 2 codes for the same brick
    rev_no = "20.02.00" ' Requested By: Janet Smith (13/01/2017), Implemented By: Chris Moss (13/01/2017)
                        ' Only active line revisions are displayed on all screens
    rev_no = "20.02.01" ' Requested By: Tegan Bowers (18/01/2017), Implemented By: Chris Moss (18/01/2017)
                        ' Displaying bottom grid BP prices in SPInvMain now changes for currency on order
    rev_no = "20.02.02" ' Requested By: Emma Partridge (03/02/2017), Implemented By: Chris Moss (03/02/2017)
                        ' EmailPerInvoice function added to emailing of SP invoices, as certain customers want 1 invoice per email
    rev_no = "20.02.03" ' Requested By: Simon Janes (10/02/2017), Implemented By: Simon Janes (10/02/2017)
                        ' Added North Midland Brick (NORTHM0001) to the EDI out.
    rev_no = "20.02.04" ' Requested By: Tim Manning (27/02/2017), Implemented By: Chris Moss (27/02/2017)
                        ' Print option added to packaging waste screen
    rev_no = "20.02.05" ' Requested By: Simon Janes (06/03/2017), Implemented By: Chris Moss (06/03/2017)
                        ' When searching by supplierref fields for EDI only now checks for active bricks
    rev_no = "20.02.06" ' Requested By: Emma Partridge (06/03/2017), Implemented By: Simon Janes (06/03/2017)
                        ' The EDI output now includes description 3 as well as 1 and 2.
    rev_no = "20.02.07" ' Requested By: Rob Guilfoyle (06/03/2017), Implemented By: Chris Moss (09/03/2017)
                        ' Email address on statements changed to creditcontrol@taylor.maxwell.co.uk
    rev_no = "20.03.00" ' Requested By: Martin Rudge (07/04/2017), Implemented By: Chris Moss (07/04/2017)
                        ' HANSON0002 changed to FORTER0001
    rev_no = "20.03.01" ' Requested By: Robert Guilfoyle (06/04/2017), Implemented By: Simon Janes (10/04/2017)
                        ' Removed the regions from the daily sales report
                        ' North East added to Northern in the daily sales report
                        ' Extra check added to EDI validation for Call Off dates
                        ' Bug fixed when printing free form credit footer
    rev_no = "20.03.02" ' Requested By: Emma Partridge (13/04/2017), Implemented By: Chris Moss (13/04/2017)
                        ' Extra check added to EDI validation for Call Off dates modified
    rev_no = "20.03.03" ' Requested By: Lisa Moyo (02/05/2017), Implemented By: Chris Moss (02/05/2017)
                        ' LZM and WXR given access to email statements
    rev_no = "20.03.04" ' Requested By: Emma Partridge (11/05/2017), Implemented By: Chris Moss (11/05/2017)
                        ' Daily Sales Report now ordering branches by their admin centre
    rev_no = "20.03.05" ' Requested By: Simon Janes (15/05/2017), Implemented By: Simon Janes (15/05/2017)
                        ' BALFOU0001 live on EDI
                        ' NORTHM0001 live on EDI
    rev_no = "20.03.06" ' Requested By: Hannah Reid (02/06/2017), Implemented By: Chris Moss (02/06/2017)
                        ' BALFOU0001 now removed from EmailPerInvoice routine
    rev_no = "20.03.07" ' Requested By: Emma Partridge (19/06/2017), Implemented By: Chris Moss (19/06/2017)
                        ' HXR now has admin access
    rev_no = "20.03.08" ' Requested By: Mandy Davis (11/07/2017), Implemented By: Chris Moss (11/07/2017)
                        ' EDI Out for Keepmoat now adds plot to the description line
    rev_no = "20.03.09" ' Requested By: Lisa McLafferty (23/06/2017), Implemented By: Simon Janes (12/07/2017)
                        ' BALFOU0842 has been excluded from BALFOU0001 edi as it is their Euro account and is manually sent via email.
    rev_no = "20.03.10" ' Requested By: Laveena Chana (11/07/2017), Implemented By: Simon Janes (12/07/2017)
                        ' Pro formas from TM Projects now print even with missing data.
    rev_no = "20.03.11" ' Requested By: Simon Janes (31/07/2017), Implemented By: Simon Janes (31/07/2017)
                        ' Galliford now live on EDI.
    rev_no = "20.03.12" ' Requested By: Emma Partridge (09/08/2017), Implemented By: Simon Janes (09/08/2017)
                        ' MIDASC0001 added to email per invoice.
    rev_no = "20.03.13" ' Requested By: Steve Barrow (10/08/2017), Implemented By: Simon Janes (10/08/2017)
                        ' MIDASC0001 doesn't contain all of the accounts in the Midas Group and as usual Credit Control can't change it so using customer_groups instead (MIDASG9999).
    rev_no = "20.03.14" ' Requested By: Simon Janes (15/08/2017), Implemented By: Simon Janes (15/08/2017)
                        ' Removed spaces, \ and / from Galliford BONs on EDI.
                        ' Combined Galliford manu buttons for GALLIF0001, GALLIF0011 and GALLIF0101 into one.
    rev_no = "20.03.15" ' Requested By: Jeannette Looker (16/08/2017), Implemented By: Simon Janes (17/08/2017)
                        ' Added a pro forma invoice report.
    rev_no = "20.03.16" ' Requested By: Emma Partridge (04/09/2017), Implemented By: Seb Ciechanowski (04/09/2017)
                        ' Fixed Invalid Use of Null error on Daily Sales Report.
    rev_no = "20.03.17" ' Requested By: Nina Hammond (04/10/2017), Implemented By: Simon Janes (04/10/2017)
                        ' Redemption removed from sending emails - this is still kind of testing - seems to work though.
                        ' Added a loop count on the invoice attachment.
    rev_no = "20.03.18" ' Requested By: Hannah Reid (23/10/2017), Implemented By: Simon Janes (23/10/2017)
                        ' LINDEN0001, LINDEN0701, LINDEN0937, LINDEN0031, LINDEN1331, GRANGE0230 and EVOLUT0151 added to Galliford EDI.
    rev_no = "20.03.19" ' Requested By: Hannah Reid (08/11/2017), Implemented By: Simon Janes (08/11/2017)
                        ' The Galliford EDI now checks the customer for the OU number and NOT the spec office.
    rev_no = "20.03.20" ' Requested By: Emma Partridge (10/11/2017), Implemented By: Chris Moss (10/11/2017)
                        ' Lisa McLafferty added as supervisor
    rev_no = "20.03.21" ' Requested By: Emma Partridge (10/11/2017), Implemented By: Chris Moss (10/11/2017)
                        ' Harron Homes (HARRON0001) invoices now have a plot sub-total.
    rev_no = "20.03.22" ' Requested By: Emma Partridge (12/01/2018), Implemented By: Simon Janes (13/01/2018)
                        ' Added 10/DEC to the BASDA translator.
    rev_no = "20.03.23" ' Requested By: Emma Partridge (15/01/2018), Implemented By: Simon Janes (15/01/2018)
                        ' The new invoice query system is ready for testing.
    rev_no = "20.03.24" ' Requested By: Lisa McLafferty (17/01/2018), Implemented By: Simon Janes (17/01/2018)
                        ' The save path of the scanned image on the new query screen now replaces special characters with "_"
    rev_no = "20.03.25" ' Requested By: Emma Partridge (19/01/2018), Implemented By: Simon Janes (20/01/2018)
                        ' The new invoice query process is now live.
    rev_no = "20.03.26" ' Requested By: Catherine Scarlett & Rob Guilfoyle (26/01/2018), Implemented By: Simon Janes (29/01/2018)
                        ' The invoice query screens have been updated with the following changes:
                        ' Scanning of multiple pages
                        ' Grid display speeded up
                        ' Added salesperson initials
                        ' Added the invoice recieved date
                        ' Resolution can only be selected in HQ
                        ' Filters by salesperson and colour
                        ' Added the supplier and customer to the enquiry screen
                        ' When a query is updated the query number is displayed
    rev_no = "20.03.27" ' Requested By: Nina Hammond (19/01/2018), Implemented By: Simon Janes (01/02/2018)
                        ' JONESH0344 have been added to the plot invoice thing.
    rev_no = "20.03.28" ' Requested By: Janet Smith (02/02/2018), Implemented By: Simon Janes (02/02/2018)
                        ' The invoice queries can now be used by branch users, dependant on the SY01400 table being correct.
    rev_no = "20.03.29" ' Requested By: Catherine Scarlett (16/02/2018), Implemented By: Simon Janes (19/02/2018)
                        ' Improvements made to the invoice queries.
    rev_no = "20.03.30" ' Requested By: Christine Davis (19/02/2018), Implemented By: Simon Janes (19/02/2018)
                        ' Added EVOLUT0001 to the Galliford EDI.
    rev_no = "21.00.00" ' Requested By: Catherine Scarlett (22/03/2018), Implemented By: Simon Janes (27/03/2018)
                        ' The invoice query enquiry now only enables the controller drop down for managers.
    rev_no = "21.00.01" ' Requested By: Emma Partridge (04/04/2018), Implemented By: Simon Janes (04/04/2018)
                        ' New branches on query screen.
    rev_no = "21.00.02" ' Requested By: Emma Partridge (05/04/2018), Implemented By: Simon Janes (05/04/2018)
                        ' New branches and nominal codes checked.
    rev_no = "21.00.03" ' Requested By: Emma Partridge (19/04/2018), Implemented By: Simon Janes (20/04/2018)
                        ' The daily sales report now works out the new branches (splits the old based on salesperson 1).
    rev_no = "21.00.04" ' Requested By: Emma Partridge (24/04/2018), Implemented By: Simon Janes (24/04/2018)
                        ' First column on daily sales report was not invoice count as previously labelled but is in fact invoice turnover.
    rev_no = "21.00.05" ' Requested By: Emma Partridge (24/04/2018), Implemented By: Simon Janes (24/04/2018)
                        ' Daily sales report turnover, income, cladding and commission columns follow the on screen date selector.
    rev_no = "21.00.06" ' Requested By: Emma Partridge (26/04/2018), Implemented By: Simon Janes (26/04/2018)
                        ' Added last years daily invoiced turnover to the daily sales report.
    rev_no = "21.00.07" ' Requested By: Emma Partridge (26/04/2018), Implemented By: Simon Janes (29/04/2018)
                        ' Nominal codes splitting added. Search for SPLIT NOMINAL CODE HERE
    rev_no = "21.00.08" ' Requested By: Nina Hammond (03/05/2018), Implemented By: Simon Janes (04/05/2018)
                        ' Solved an issue where the query window could not open from the SP invoice screen.
    rev_no = "21.00.09" ' Requested By: Kimberley Ashley (06/04/2018), Implemented By: Simon Janes (06/05/2018)
                        ' Modified overcharge debvit note print so the text does not overlap with the new logo.
    rev_no = "21.00.10" ' Requested By: Cally Wawman (09/05/2018), Implemented By: Simon Janes (09/05/2018)
                        ' Added a Reopen button to the invoice query window.
    rev_no = "21.00.11" ' Requested By: Catherine Scarlett (31/05/2018), Implemented By: Simon Janes (04/06/2018)
                        ' Added a new administrator option to the invoice queries.
    rev_no = "21.00.12" ' Requested By: Emma Partridge (05/06/2018), Implemented By: Simon Janes (05/06/2018)
                        ' Tweaked the dailt sales report.
                        ' Requested By: Tory Ward (05/06/2018), Implemented By: Simon Janes (05/06/2018)
                        ' Updated the logo.
    rev_no = "21.00.13" ' Requested By: Emma Partridge (13/06/2018), Implemented By: Simon Janes (13/06/2018)
                        ' Winchester added to Leatherhead on the DSR.
    rev_no = "21.00.14" ' Requested By: Janet Smith (21/06/2018), Implemented By: Simon Janes (25/06/2018)
                        ' Branch admin managers can now see all the branches on the invoice queries.
    rev_no = "21.00.15" ' Requested By: Nina Hammond (29/06/2018), Implemented By: Simon Janes (29/06/2018)
                        ' The invoice queries are now more rigid with the branch number, example: logged in as SC changing ED queries caused it to change from SC to ED.
    rev_no = "21.00.16" ' Requested By: Cally Wawman (04/07/2018), Implemented By: Simon Janes (05/07/2018)
                        ' The auto selection of the saleperson and admin twin on the invoice query should work much better now.
    rev_no = "21.00.17" ' Requested By: Invoicing Review Meeting (??/06/2018), Implemented By: Simon Janes (09/07/2018)
                        ' Added the anticipated income to the daily sales report.
    rev_no = "21.00.18" ' Requested By: Cally Wawman (10/07/2018), Implemented By: Chris Moss (10/07/2018)
                        ' Branch no now set when opening frmQueries from a BP invoice
    rev_no = "21.00.19" ' Requested By: Emma Partridge (11/07/2018), Implemented By: Simon Janes (11/07/2018)
                        ' The daily sales report now shows the anticipated for the whole month not just up to the current day.
    rev_no = "21.00.20" ' Requested By: EDI (17/07/2018), Implemented By: Simon Janes (18/07/2018)
                        ' Added a new Michelmersh haulage code (SC-9010-HAUL-XX-X-XX).
    rev_no = "21.00.21" ' Requested By: Invoicing Review Meeting (13/07/2018), Implemented By: Simon Janes (18/07/2018)
                        ' Added a message box when splitting the branch for the nominal code doesn't work, it's going to be a bit of trial and error to find the reason.
                        ' The default dates on invoice queries are set to now, user warned if not changed.
                        ' The scan and attach buttons on invoice queries are seperate and HQ can now do both.
                        ' New option on invoice queries to postpone it whilst waiting for a credit.
    rev_no = "21.00.22" ' Requested By: Chris Moss (26/07/2018), Implemented By: Simon Janes (27/07/2018)
                        ' Pro formas can now be raised from a quote number as well as order number.
    rev_no = "21.00.23" ' Requested By: Christine Davis (09/08/2018), Implemented By: Chris Moss (09/08/2018)
                        ' LINDEN1412 added to EDI Out
    rev_no = "21.00.24" ' Requested By Simon Janes (13/08/2018), Implemented By Simon Janes (13/08/2018)
                        ' Bewley Homes EDI live.
    rev_no = "21.00.25" ' Requested By Emma Partridge (10/08/2018), Implemented By Simon Janes (15/08/2018)
                        ' The anticipated element of the daily sales report now prints
                        ' The anticipated element of the daily sales report now works for the previous month option.
    rev_no = "21.00.26" ' Requested By Emma Partridge (16/08/2018), Implemented By Simon Janes (16/08/2018)
                        ' Queries - added new resolutions for awaiting full/part credit, these will eventually replace postponed.
                        ' Queries - added new invoice number and invoice value boxes.
    rev_no = "21.00.27" ' Requested By Emma Partridge (22/08/2018), Implemented By Simon Janes (23/08/2018)
                        ' Removed the postpone option from queries.
    rev_no = "21.00.28" ' Requested By Emma Partridge (23/08/2018), Implemented By Simon Janes (23/08/2018)
                        ' Changed all query resolutions to porper case.
                        ' Added a new resolution 'Credit Received'.
    rev_no = "21.00.29" ' Requested By Catherine Scarlett (22/08/2018), Implemented By Simon Janes (24/08/2018)
                        ' New type and date filters added to the query enquiry (moved objects round a bit to make space).
    rev_no = "21.01.00" ' Requested By Simon Janes (31/08/2018), Implemented By Chris Moss (31/08/2018)
                        ' Avant homes EDI made live
    rev_no = "21.01.01" ' Requested By EDI (05/09/2018), Implemented By Chris Moss (06/09/2018)
                        ' Added a new Ibstock haulage EDI code.
    rev_no = "21.01.02" ' Requested By Will Rees (11/09/2018), Implemented By Simon Janes (06/09/2018)
                        ' Moved the sleep function on send email routine to stop error with statements.
                        ' Requested By EDI (12/09/2018), Implemented By Simon Janes (12/09/2018)
                        ' Problem with Avant EDI invoices not being picked up, it was only looking between 2 dates instead of everything after 01/09/2018
    rev_no = "21.01.03" ' Requested By Mandy Davis (20/09/2018), Implemented By Chris Moss (20/09/2018)
                        ' Bett Homes group code added into Avant EDI
    rev_no = "21.01.04" ' Requested By Robert Guilfoyle (24/09/2018), Implemented By Simon Janes (24/09/2018)
                        ' The invoice count report now includes the new branches and has been improved to show these dynamically.
    rev_no = "21.01.05" ' Requested By: Rebecca Pearce (26/09/2018), Implemented By: Chris Moss (26/09/2018)
                        ' Jones Homes (JONESH0001) invoices now have a plot sub-total.
    rev_no = "21.01.06" ' Requested By: Catherine Scarlett (08/10/2018), Implemented By: Chris Moss (08/10/2018)
                        ' Extra check added when selecting a coff when creating sp invoice that it hasn't been used in an un-posted batch.
    rev_no = "21.01.07" ' Requested By: Robert Guilfoyle (10/10/2018), Implemented By: Simon Janes (10/10/2018)
                        ' Updated the invoice count to match the daily sales report - Scotland and Northern regions still out by £10k and £2k respectively.
    rev_no = "21.01.08" ' Requested By: Invoicing Review Meeting (16/08/2018), Implemented By: Simon Janes (10/10/2018)
                        ' There is now a general search on the invoice query screen.
    rev_no = "21.01.09" ' Requested By: Invoicing Review Meeting (11/08/2018), Implemented By: Simon Janes (11/10/2018)
                        ' LINDEN0530, 0537 and 0552 now excluded from eDI and PDF emailed via Outlook.
    rev_no = "21.01.10" ' Requested By: Rob Guilfoyle (11/08/2018), Implemented By: Chris Moss (11/10/2018)
                        ' Bank details and customer code added to invoices
    rev_no = "21.01.11" ' Requested By: Mandy Davis (11/08/2018), Implemented By: Chris Moss (12/10/2018)
                        ' Plot information for EDI invoices now taken from the order line
    rev_no = "21.01.12" ' Requested By: Tim Manning (30/10/2018), Implemented By: Chris Moss (30/10/2018)
                        ' Daily invoice count for daily sales report now calculating correctly
    rev_no = "21.01.12" ' Requested By: Emma Partridge (05/11/2018), Implemented By: Chris Moss (05/11/2018)
                        ' Previous change reversed
    rev_no = "21.01.13" ' Requested By: Lorne Mulley (05/11/2018), Implemented By: Chris Moss (05/11/2018)
                        ' References to 192.168.10.4 replaced by 192.168.10.3
    rev_no = "21.01.14" ' Requested By: Lorne Mulley (06/11/2018), Implemented By: Simon Janes (05/11/2018)
                        ' The edi supplier product codes from wienerger now only use the righ 15 characters as they have gone from 7 to 10 leading zeros.
    rev_no = "21.01.15" ' Requested By: Robert Guilfoyle (12/11/2018), Implemented By: Simon Janes (14/11/2018)
                        ' A new report has been added to the invoice query enquiry screen.
    rev_no = "21.01.16" ' Requested By: Lorne Mulley (19/11/2018), Implemented By: Chris Moss (19/11/2018)
                        ' Extra haulage charge included for Ibstock EDI
    rev_no = "21.01.17" ' Requested By: Invoicing Review Meeting (??/??/2018), Implemented By: Simon Janes (29/11/2018)
                        ' The EDI inbox screen has been changed to force validation before import.
                        ' Removed the ability to print and delete failed EDI invoices, they must go through the import.
                        ' On validation all invoices are emailed to the user and Simon Janes for records.
    rev_no = "21.01.18" ' Requested By: Lucy McHale (30/11/2018), Implemented By: Simon Janes (30/11/2018)
                        ' Added an EDI inbox option for TS transactions.
    rev_no = "21.01.19" ' Requested By: Simon Janes (04/12/2018), Implemented By: Simon Janes (05/12/2018)
                        ' Changed the BP EDI inbox screen to have a grid instead of a list box.
                        ' Added to the new grid loads more information in seperate columns.
                        ' Added right click options to validate, import and delete individual invoices (delete only for EJP).
    rev_no = "21.01.20" ' Requested By: Simon Janes (06/12/2018), Implemented By: Simon Janes (06/12/2018)
                        ' Added EDI results to the body of the validation emails as a summary and so they can be easily searched.
    rev_no = "21.01.21" ' Requested By: Rachel Burke (12/12/2018), Implemented By: Chris Moss (12/12/2018)
                        ' Pro-forma invoices now pick up the correct pricing based on the revision date
    rev_no = "21.01.22" ' Requested By: Simon Janes (14/12/2018), Implemented By: Simon Janes (14/12/2018)
                        ' Further testing and improvements to EDI in.
                        ' Screen changes to the edi inbox, added results and tick options for new routine and debug.
    rev_no = "21.01.23" ' Requested By: Robert Guilfoyle (19/12/2018), Implemented By: Simon Janes (19/12/2018)
                        ' The holds screen now highlights any invoices with an open query.
    rev_no = "21.01.24" ' Requested By: Robert Guilfoyle (19/12/2018), Implemented By: Simon Janes (19/12/2018)
                        ' Added TAYLOR0001 to the EDI inbox filter.
                        ' When printing a failed EDI invoice it removes the row instead of refreshing the grid.
    rev_no = "21.01.25" ' Requested By: Tim Manning (04/01/2019), Implemented By: Simon Janes (04/01/2019)
                        ' Locked the supplier drop down on bp credit main as soon as an order is selected.
    rev_no = "21.01.26" ' Requested By: Lucy McHale (07/01/2019), Implemented By: Simon Janes (07/01/2019)
                        ' Coloured holds screen rows now work when the doc number does not have a /
    rev_no = "21.01.27" ' Requested By: Simon Janes (14/01/2019), Implemented By: Simon Janes (14/01/2019)
                        ' The new EDI routine is now live to everyone.
    rev_no = "21.01.28" ' Requested By: Simon Janes (15/01/2019), Implemented By: Simon Janes (15/01/2019)
                        ' Improvements to the EDI processing.
                        ' Requested By: Emma Partridge (15/01/2019), Implemented By: Simon Janes (15/01/2019)
                        ' Tori Ward (VLW) now has the ability to print failed EDI.
    rev_no = "21.01.29" ' Requested By: Invoicing Review Meeting (??/??/201?), Implemented By: Simon Janes (04/02/2019)
                        ' The invoice query screen now has many more mandatory fields.
                        ' New option on the invoice query for escalation and status.
    rev_no = "21.01.30" ' Requested By: Invoicing Team - Various (05/02/2019), Implemented By: Simon Janes (05/02/2019)
                        ' Saving a comment before a header now triggers the save header routine.
                        ' Requested By: Tori McFadden (05/02/2019), Implemented By: Simon Janes (05/02/2019)
                        ' Manchester now shows BM admin, Northern shows ND and BM admin.
    rev_no = "21.01.31" ' Requested By: Tori Ward (15/02/2019), Implemented By: Chris Moss (15/02/2019)
                        ' Key press on invoice date now jumps to order no field on sp invoice screen. Had been disabled?
    rev_no = "21.01.32" ' Requested By: Lucy McHale (18/02/2019), Implemented By: Simon Janes (18/02/2019)
                        ' The invoice, delivered and recieved dates should be showing correctly on existing queries now.
    rev_no = "21.01.33" ' Requested By: Tori McFadden (21/02/2019), Implemented By: Simon Janes (21/02/2019)
                        ' The auto closing of queries now works after adding extra code to fill salesperson and admin drop downs.
                        ' Requested By: Judith Pilsworth (21/02/2019), Implemented By: Chris Moss (21/02/2019)
                        ' Judith Pilsworth now has access to email statements
    rev_no = "21.01.34" ' Requested By: Kimberley Ashley (26/02/2019), Implemented By: Chris Moss (26/02/2019)
                        ' Remove hold now clears the grid to remove any formatting
    rev_no = "21.01.35" ' Requested By: Rob Guilfoyle (28/02/2019), Implemented By: Chris Moss (28/02/2019)
                        ' Company address now printed on SP invoices
    rev_no = "21.01.36" ' Requested By: Simon Janes (13/03/2019), Implemented By: Simon Janes (13/03/2019)
                        ' Tweaks to the Forterra EDI import.
    rev_no = "21.01.37" ' Requested By: Simon Janes (14/03/2019), Implemented By: Simon Janes (14/03/2019)
                        ' EDI import and verify now work for all branches at the same time.
    rev_no = "21.01.38" ' Requested By: Invoiving Meeting (10/01/2019), Implemented By: Simon Janes (14/03/2019)
                        ' Various reports added to the query screen.
                        ' Added project references and components to Crystal Reports, run from the query screen.
                        ' THIS VERSION MAY NEED A WIZARD RUN SO USE WITH CAUTION!!!!
    rev_no = "21.01.39" ' Requested By: Emma Partridge (18/03/2019), Implemented By: Chris Moss (18/03/2019)
                        ' When posting sp invoices the seperate pallet invoice option defaults to being unticked.
    rev_no = "21.01.40" ' Requested By: Various (19/03/2019), Implemented By: Simon Janes (19/03/2019)
                        ' The SP invoice creating with EDI now works out the header and lines the same.
                        ' It was related to a multi branch changed I made in 21.01.37.
                        ' An external haulage line search was omitting the branch therefore finding haulage lines from other branches ith the same coff no.
    rev_no = "21.01.41" ' Requested By: Simon Janes (25/03/2019), Implemented By: Simon Janes (25/03/2019)
                        ' The ability to work with EDI in a test environment has been added, uses EDI tables ending in _TEST.
    rev_no = "21.01.42" ' Requested By: Lucy McHale (01/11/2018), Implemented By: Simon Janes (25/03/2019)
                        ' Added the BP value to the SP invoice screen.
    rev_no = "21.01.43" ' Requested By: Louise Shortman (26/03/2019), Implemented By: Simon Janes (26/03/2019)
                        ' Forterra product code and sizeshape error resolved.
    rev_no = "21.01.44" ' Requested By: Invoicing Meeting (20/03/2019), Implemented By: Simon Janes (26/03/2019)
                        ' Invoices with a query cannot have the hold removed.
    rev_no = "21.01.45" ' Requested By: Louise Shortman (03/04/2019), Implemented By: Chris Moss (03/04/2019)
                        ' When creating piheadtmp records for agent invoices the branch number wasn't being passed through. Relates to 21.01.40 as they share the same routine
    rev_no = "21.01.46" ' Requested By: Janet Smith (12/04/2019), Implemented By: Chris Moss (12/04/2019)
                        ' Pro forma invoice print now shows payment reference number
    rev_no = "21.01.47" ' Requested By: Kim Ashley (15/04/2019), Implemented By: Chris Moss (15/04/2019)
                        ' Invoice query salesperson drop down now shows all active salespeople
    rev_no = "21.01.48" ' Requested By: Lindnen Homes (23/04/2019), Implemented By: Simon Janes (23/04/2019)
                        ' LINDEN0412 and LINDEN1140 ready to be excluded from EDI and PDF emailed via Outlook.
                        ' NOT IMPLEMENTED  UNTIL 01/05/2019, SEARCH FOR THE CODES ABOVE AND DE-COMMENT.
    rev_no = "21.01.49" ' Requested By: Louise Shortman (30/04/2019), Implemented By: Chris Moss (30/04/2019)
                        ' Bug fixed validating Forterra EDI.
    rev_no = "21.01.50" ' Requested By: Simon Janes (20/05/2019), Implemented By: Simon Janes (20/05/2019)
                        ' Removed myself from the edi validation failures email.
    rev_no = "21.01.51" ' Requested By: Catherine Scarlett (21/05/2019), Implemented By: Chris Moss (21/05/2019)
                        ' Extra option added to invoice query escalation option
    rev_no = "21.01.52" ' Requested By: Invoicing Meeting (20/03/2019), Implemented By: Simon Janes (30/05/2019)
                        ' Added undercharge creation to the EDI invoices - NEEDS TESTING.
                        ' Search for EDI UNDERCHARGE - START and uncomment to activate and test.
    rev_no = "21.01.53" ' Requested By: Lucy McHale (23/05/2019), Implemented By: Simon Janes (03/06/2019)
                        ' Stock EDI should now quote the right order number on the results emails.
    rev_no = "21.01.54" ' Requested By: Emma Partridge (06/06/2019), Implemented By: Simon Janes (06/06/2019)
                        ' Additional check to make sure the selected EDI out customer group and sihead customer match before processing EDI invoice out.
                        ' Requested By: Lucy McHale (06/06/2019), Implemented By: Simon Janes (06/06/2019)
                        ' 3021 validation error on stock order number resolved.
    rev_no = "21.01.55" ' Requested By: Emma Partridge (06/06/2019), Implemented By: Chris Moss (06/06/2019)
                        ' Bug fix to additional check to make sure the selected EDI out customer group and sihead customer match before processing EDI invoice out.
    rev_no = "21.01.56" ' Requested By: Emma Partridge (14/06/2019), Implemented By: Chris Moss (14/06/2019)
                        ' Restriction removed on printing failed EDI invoices from the inbox
    rev_no = "21.01.57" ' Requested By: Emma Partridge (01/07/2019), Implemented By: Simon Janes (01/07/2019)
                        ' Removed the DorE check from getRevisionsNew as it caused an error during EDI validation.
    rev_no = "21.01.58" ' Requested By: Christine Davis (01/08/2019), Implemented By: Chris Moss (01/08/2019)
                        ' WESTBR0001 added to the EDI OUT screen as it is part of the Galiford group.
                        ' Requested By: Kimberley Ashley (01/08/2019), Implemented By: Chris Moss (01/08/2019)
                        ' Extra check added when deleting EDI invoices from tables after being imported
    rev_no = "21.01.59" ' Requested By: Zoe Humber (05/08/2019), Implemented By: Simon Janes (05/08/2019)
                        ' Option to not reassign an invoice query when adding a comment.
    rev_no = "21.01.60" ' Requested By: Lucy McHale (06/08/2019), Implemented By: Simon Janes (06/08/2019)
                        ' The invoice queries now select administrator flagged as ST (stock) as well as Y (telesales)
    rev_no = "21.01.61" ' Requested By: Zoe Humber (09/08/2019), Implemented By: Chris Moss (09/08/2019)
                        ' VLW now has access to the supervisor options screen.
    rev_no = "21.01.62" ' Requested By: Kimberley Ashley (14/08/2019), Implemented By: Chris Moss (14/08/2019)
                        ' BAM Nuttall EDI OUT now uses their group code.
    rev_no = "21.01.63" ' Requested By: Sarah Meek (20/08/2019), Implemented By: Chris Moss (20/08/2019)
                        ' Invoice queries full and part credit totals are now filtered based on the users search criteria.
    rev_no = "21.01.64" ' Requested By: Simon Janes (11/09/2019), Implemented By: Simon Janes (11/09/2019)
                        ' Added an automated email when an EDI undercharge is found that is under £100.
                        ' This is testing if I have it right before allowing the system to create an undercharge and pass the invoice.
    rev_no = "21.01.65" ' Requested By: Simon Janes (16/09/2019), Implemented By: Simon Janes (16/09/2019)
                        ' Added a new screen to update the failed EDI invoices with correct call off, order, advice numbers etc.
                        ' Invoice queries can now be raised via the right click options on the EDI inbox.
    rev_no = "21.01.66" ' Requested By: Simon Janes (20/09/2019), Implemented By: Simon Janes (25/09/2019)
                        ' Added location of data for non SEJ users for new update failed EDI screen.
    rev_no = "21.01.67" ' Requested By: Mandy Davis (25/09/2019), Implemented By: Simon Janes (01/10/2019)
                        ' The WILLMO0102 EDI out invoices should now show Taylor Maxwell & Co. Ltd instead of Taylor Maxwell.
    rev_no = "21.01.68" ' Requested By: Zoe Humber (04/10/2019), Implemented By: Simon Janes (04/10/2019)
                        ' Credit notes can now be emailed.
    rev_no = "21.01.69" ' Requested By: Zoe Humber (10/10/2019), Implemented By: Chris Moss (10/10/2019)
                        ' VLW now can see EDI test box
    rev_no = "21.01.70" ' Requested By: Tori McFadden (08/10/2019), Implemented By: Simon Janes (12/10/2019)
                        ' Changed creditcontrol@taylor.maxwell.co.uk to Credit Control as invoicing were getting errors in Outlook when senind from drafts.
    rev_no = "21.01.71" ' Requested By: Tori McFadden (15/10/2019), Implemented By: Simon Janes (17/10/2019)
                        ' Reveresed 21.01.70
    rev_no = "21.01.72" ' Requested By Emma Partridge (17/10/2019), Implemented By Chris Moss (17/10/2019)
                        ' emmapartridge@taylor.maxwell.co.uk has been replaced with torimcfadden@taylor.maxwell.co.uk
    rev_no = "21.01.73" ' Requested By Tori Ward (25/10/2019), Implemented By Chris Moss (25/10/2019)
                        ' Twin on new invoice query should be picked up from the order header.
    rev_no = "21.01.74" ' Requested By Tori Ward (30/10/2019), Implemented By Chris Moss (30/10/2019)
                        ' TRADE I suppliers now included on cboSupplier on invoice query scree.
    rev_no = "21.01.75" ' Requested By Tori Ward (06/11/2019), Implemented By Chris Moss (06/11/2019)
                        ' EDI check routine updated to handle invoices received from IRIS
                        ' EDI check routine wrkQty changed to Currency to handle decimal places for stone
    rev_no = "21.01.76" ' Requested By Tori McFadden (13/11/2019), Implemented By Simon Janes (13/11/2019)
                        ' The update failed edi invoice option is now avsailable to all.
    rev_no = "21.01.77" ' Requested By Tori McFadden (14/11/2019), Implemented By Chris Moss (14/11/2019)
                        ' GATESH0115 & EUROPA0021 added to EDI out for Galliford
    rev_no = "21.01.78" ' Requested By Zoe Humber (21/11/2019), Implemented By Simon Janes (21/11/2019)
                        ' SP invoices where a PF number exists on the coff_header now states 'RELATES TO PRO-FORMA INVOICE...."
    rev_no = "21.01.79" ' Requested By Zoe Humber (25/11/2019), Implemented By Simon Janes (25/11/2019)
                        ' The daily sales report can now be exported to excel.
    rev_no = "21.01.80" ' Requested By Zoe Humber (25/11/2019), Implemented By Simon Janes (04/12/2019)
                        ' TESTING THE EDI UNDERCHARGES....BEWARE OF ERRORS!
    rev_no = "21.01.81" ' Requested By Simon Janes (05/12/2019), Implemented By Simon Janes (05/12/2019)
                        ' Tweaked when an undercharge is created. If total undercharge value matches then create undercharge per line.
    rev_no = "21.01.82" ' Requested By Emma Partridge (12/12/2019), Implemented By Chris Moss (16/12/2019)
                        ' EJP added to see test EDI inbox
    rev_no = "21.01.83" ' Requested By Christine Davis (20/12/2019), Implemented By Chris Moss (20/12/2019)
                        ' LINDEN0031 removed from EDI out routines.
    rev_no = "21.01.84" ' Requested By Alison Starr (02/01/2020), Implemented By Chris Moss (02/01/2020)
                        ' wrkcoffno, wrkorderno and wrklineno now populated
    rev_no = "21.01.85" ' Requested By Lucy McHale (21/01/2020), Implemented By Chris Moss (21/01/2020)
                        ' Extra infor added to failure message in CreateEDIUndercharge to help track error.
    rev_no = "21.01.86" ' Requested By Simon Janes (22/01/2020), Implemented By Simon Janes (22/01/2020)
                        ' Stopped the undercharge emails sending to me.
    rev_no = "21.01.87" ' Requested By Alsion Starr (23/01/2020), Implemented By Chris Moss (23/01/2020)
                        ' Bug fixed in REVISION BP CHECK section of EDI invoicing
    rev_no = "21.01.88" ' Requested By Tori McFadden (28/01/2020), Implemented By Chris Moss (28/01/2020)
                        ' EDI invoicing updateInvoices routine modified to include extra check for IRIS invoices
    rev_no = "21.01.89" ' Requested By Christine Davis (29/01/2020), Implemented By Simon Janes (29/01/2020)
                        ' Added GALLIF0829 to the EDI out, seperate from the parent as joint venture.
    rev_no = "21.01.90" ' Requested By Tori Ward (30/01/2020), Implemented By Chris Moss (30/01/2020)
                        ' UpdateResultsTable routine now passed zero on call off number when an EDI invoice is deleted
    rev_no = "21.01.91" ' Requested By Chris Moss (30/01/2020), Implemented By Simon Janes (30/01/2020)
                        ' UpdateResultsTable now accepts the call off number as a string (changed back from long)
    rev_no = "21.01.92" ' Requested By Tori McFadden (31/01/2020), Implemented By Simon Janes (31/01/2020)
                        ' The EDI inbox now uses the advice note number correctly when creating an invoice query.
    rev_no = "21.01.93" ' Requested By Tori McFadden (04/02/2020), Implemented By Chris Moss (04/02/2020)
                        ' Coff suffix no longer used in the CreateEDIUndercharge routine
    rev_no = "21.01.94" ' Requested By Invoicing Meeting (10/12/2019), Implemented By Simon Janes (10/02/2020)
                        ' Changed the pro forma lookup on the invoice from custcoffno to proformano
    rev_no = "21.01.95" ' Requested By Alison Starr (19/02/2020), Implemented By Simon Janes (19/02/2020)
                        ' Resolved a null error on missing supplier product codes on edi invoices.
    rev_no = "21.01.96" ' Requested By Tori McFadden (20/02/2020), Implemented By Simon Janes (20/02/2020)
                        ' VANDER0001 is now treated the same as FORTER0001 where it skips the EAN number check.
    rev_no = "21.01.97" ' Requested By Tori McFadden (03/03/2020), Implemented By Chris Moss (03/03/2020)
                        ' Each line number checked for IRIS EDI routine
    rev_no = "21.01.98" ' Requested By Simon Janes (06/03/2020), Implemented By Simon Janes (07/03/2020)
                        ' EDI undercharge failures not reated as failures as we are choosing to do this NOT the supplier.
    rev_no = "21.01.99" ' Requested By Tim Manning (09/03/2020), Implemented By Chris Moss (09/03/2020)
                        ' IsDelivered check added back into SPInvMain for stock tickets.
    rev_no = "21.01.100" ' Requested By Sarah Meek (10/03/2020), Implemented By Lorne Mulley (10/03/2020)
                         ' Allowed UC to be printed and deleted on EDI screen.
    rev_no = "21.01.101" ' Requested By Tori Ward (12/03/2020), Implemented By Chris Moss (12/03/2020)
                         ' Extra check on EDI invoices to make sure the supplier matches our order
    rev_no = "21.01.102" ' Requested By Simon Janes (18/03/2020), Implemented By Simon Janes (18/03/2020)
                         ' Added the user log update.
    rev_no = "21.01.103" ' Requested By Mandy Davis (24/03/2020), Implemented By Simon Janes (26/03/2020)
                         ' Bewley have gone back to PDF invoices during COVID-19.
    rev_no = "21.01.104" ' Requested By Simon Janes (27/03/2020), Implemented By Chris Moss (27/03/2020)
                         ' TEMPTMB is copied to users documents folder and opended from here for TS users
    rev_no = "21.01.105" ' Requested By Tim Manning (27/03/2020), Implemented By Simon Janes (30/03/2020)
                         ' getPurchActIndx and getCreditorActIndx now include a date, this needs testing but is to change barnet to LB nominal codes from 1st april.
    rev_no = "21.01.106" ' Requested By Louise Cameron-Ward (25/02/2020), Implemented By Chris Moss (31/03/2020)
                         ' Bottom page buffer updated for pro forma invoices.
    rev_no = "21.01.107" ' Requested By Mandy Davis (08/04/2020), Implemented By Chris Moss (08/04/2020)
                         ' Branch restriction removed when printing pro forma invoices.
    rev_no = "21.01.108" ' Requested By Simon JAnes (14/04/2020), Implemented By Simon Janes (14/04/2020)
                         ' The weekly anticipated report has been improved and added 3 months to one report which exports to excel correctly.
    rev_no = "21.01.109" ' Requested By Simon JAnes (14/04/2020), Implemented By Simon Janes (14/04/2020)
                         ' Added the delivered flag in the coff_line table, search for NEW DELIVERED FLAG
                         ' THIS IS NOT READY FOR GOING LIVE YET....UNTESTED!!!!
    rev_no = "21.01.110" ' Requested By Tori McFadden (17/04/2020), Implemented By Chris Moss (17/04/2020)
                         ' When displaying EDI inbox if the suppliers VAT no is blank it is populated from our supplier card
                         ' If the order line number is already populated when GoFindTheLineFromCoffAndOrder is run in EDI verification, it no longer tries to match to a different line
                         ' Function added to SP invoice posting called isCOFFDelivered, checks how delivered field in coff_line should be updated
    rev_no = "21.01.111" ' Requested By Simon Janes (17/04/2020), Implemented By Simon Janes (17/04/2020)
                         ' The nominal change for 17 to 36 is now in place for purchases and sales.
    rev_no = "21.01.112" ' Requested By Amy Jordan (20/04/2020), Implemented By Chris Moss (20/04/2020)
                         ' Bug fixed when posting SP invoices
                         ' wrkcoffno updated within checkEDI function because it wasn't being updated when looping in lines
    rev_no = "21.01.113" ' Requested By Simon Janes (22/04/2020), Implemented By Simon Janes (22/04/2020)
                         ' The proforma report screen has been updated with new filters.
    rev_no = "21.01.114" ' Requested By Simon Janes (30/04/2020), Implemented By Simon Janes (30/04/2020)
                         ' Added the gross anticipated income to the weekly report.
                         ' Tweaked the weekly dates too as if the last day of the month was on a weekend the result was incorrect.
    rev_no = "21.01.115" ' Requested By Tori McFadden (18/05/2020), Implemented By Chris Moss (18/05/2020)
                         ' Conversion added to m2 for EDI routine for corium products
    rev_no = "21.01.116" ' Requested By Tori McFadden (26/05/2020), Implemented By Chris Moss (26/05/2020)
                         ' Conversion added to m2 for EDI routine for corium products - extra check added to only do this once.
                         ' Magnelis rails adder to m2 conversion for EDI routine for corium products
    rev_no = "21.01.117" ' Requested By Emma Partridge (27/05/2020), Implemented By Simon Janes (27/05/2020)
                         ' Amended the daily sales report to cater for LN orders with LB salesperson.
    rev_no = "21.01.118" ' Requested By Tori McFadden (01/06/2020), Implemented By Chris Moss (01/06/2020)
                         ' Stainless steel rails added to m2 conversion for EDI routine for corium products
    rev_no = "21.01.119" ' Requested By Tori McFadden (09/06/2020), Implemented By Chris Moss (09/06/2020)
                         ' Protruded headers added to m2 conversion for EDI routine for corium products
    rev_no = "21.01.120" ' Requested By Tori McFadden (26/06/2020), Implemented By Chris Moss (26/06/2020)
                         ' Salesperson checks for LN orders now includes London Bridge.
    rev_no = "21.02.00" ' Requested By Invoicing Review Meeting (21/04/2020), Implemented By Simon Janes (29/06/2020)
                        ' The ability to remove holds by reading a supplier statement on the holds screen is ready for testing.
    rev_no = "21.02.01" ' Requested By Tori McFadden (16/07/2020), Implemented By Chris Moss (16/07/2020)
                        ' Extra check added to EDI screen for line conversion from IRIS.
    rev_no = "21.02.02" ' Requested By Rory McGuigan (13/07/2020), Implemented By Simon Janes (17/07/2020)
                        ' Added a vobster option under the email statements menu, also a new vobster module to hold additional routines
    rev_no = "21.02.03" ' Requested By Tori Mcfadden (20/07/2020), Implemented By Lorne Mulley (20/07/2020)
                        ' Declared rsBranch in Remove Holds screen.
    rev_no = "21.02.04" ' Requested By Tori Mcfadden (20/07/2020), Implemented By Chris Moss (20/07/2020)
                        ' Pro forma printing now uses getbranch function
    rev_no = "21.02.05" ' Requested By Tori Mcfadden (21/07/2020), Implemented By Chris Moss (21/07/2020)
                        ' Credit and debit note printing now uses getbranch function
    rev_no = "21.02.06" ' Requested By Rory McGuigan (21/07/2020), Implemented By Simon Janes (21/07/2020)
                        ' Tweaked the statmenets printing so it actually works now.
    rev_no = "21.02.07" ' Requested By Tori McFadden (28/07/2020), Implemented By Chris Moss (28/07/2020)
                        ' setSuppressOff converted to ADO
    rev_no = "21.02.08" ' Requested By: Lucy McHale (31/07/2020), Implemented By: Chris Moss (31/07/2020)
                        ' LINDEN1412 removed from EDI Out
    rev_no = "21.02.09" ' Requested By: Simon Janes (13/08/2020), Implemented By: Chris Moss (13/08/2020)
                        ' Added alternative email address to automation to monitor.
    rev_no = "21.02.10" ' Requested By: Tori McFadden (17/08/2020), Implemented By: Chris Moss (17/08/2020)
                        ' EDI import PDF files now get stored automatically to sharepoint.
    rev_no = "21.02.11" ' Requested By: Tori McFadden (18/08/2020), Implemented By: Chris Moss (18/08/2020)
                        ' Bug fixed when EDI import PDF files now get stored automatically to sharepoint, for multiple files.
    rev_no = "21.02.12" ' Requested By: Tori McFadden (18/08/2020), Implemented By: Chris Moss (18/08/2020)
                        ' Marshals, PD Edenhall and Vobster added to edi checking routine.
    rev_no = "21.02.13" ' Requested By: Tori McFadden (18/08/2020), Implemented By: Chris Moss (18/08/2020)
                        ' Bug fixed when EDI import PDF files now get stored automatically to sharepoint, for domain users.
    rev_no = "21.02.14" ' Requested By: Tori McFadden (24/08/2020), Implemented By: Lorne Mulley (24/08/2020)
                        ' Limited the Call Off Number text field to 10 characters to match database.
    rev_no = "21.02.15" ' Requested By: Tori McFadden (26/08/2020), Implemented By: Chris Moss (26/08/2020)
                        ' Bug fixed in isCOFFDelivered when the call off qty is zero
    rev_no = "21.02.16" ' Requested By: Cat Scarlett (28/08/2020), Implemented By: Chris Moss (28/08/2020)
                        ' Individual credit notes can now be printed.
    rev_no = "21.02.17" ' Requested By: Simon Janes (30/08/2020), Implemented By: Simon Janes (30/08/2020)
                        ' Removed the alternative email address which was added in 21.02.09.
    rev_no = "21.02.18" ' Requested By: Simon Janes (31/08/2020), Implemented By: Simon Janes (31/08/2020)
                        ' Added the computer name to the automated weekly anticipated income report email.
    rev_no = "21.03.00" ' Requested By: Simon Janes (04/09/2020), Implemented By: Chris Moss (04/09/2020)
                        ' EDI price check updated because haulage was mismatching lines, particulary for special bricks.
                        ' EDI routine now checks for lines with the same line matched to it
    rev_no = "21.03.01" ' Requested By: Jackie Sims (16/09/2020), Implemented By: Lorne Mulley (16/09/2020)
                        ' Given Jackie access to email Facade statements.
    rev_no = "21.03.02" ' Requested By: Tori McFadden (17/09/2020), Implemented By: Chris Moss (17/09/2020)
                        ' Query no nows on EDI Inbox
    rev_no = "21.03.03" ' Requested By: Mandy Davis (30/09/2020), Implemented By: Chris Moss (30/09/2020)
                        ' EDIOut invoices now pick up the plot details from the order.
    rev_no = "21.03.04" ' Requested By: Mandy Davis (01/10/2020), Implemented By: Simon Janes (01/10/2020)
                        ' Bewley have gone back to Tradex EDI after stopping it during lockdown.
    rev_no = "21.03.05" ' Requested By: Tori Mcfadden (01/10/2020), Implemented By: Lorne Mulley (01/10/2020)
                        ' Updated the shrinkwrapping product code.
    rev_no = "21.03.06" ' Requested By: Lucy Mchale (01/10/2020), Implemented By: Lorne Mulley (01/10/2020)
                        ' Given Lucy access to Facades email statements.
    rev_no = "21.03.07" ' Requested By: Board Meeting (02/09/2020), Implemented By: Simon Janes (02/10/2020)
                        ' Split salesperson branch transfers report added.
    rev_no = "21.03.08" ' Requested By Zoe Humber (08/10/2020), Implemented By Chris Moss (08/10/2020)
                        ' SP invoices where a PF number exists on the coff_header now states 'RELATES TO PRO-FORMA INVOICE...." regardless of the PF prefix
    rev_no = "21.03.09" ' Requested By Tori McFadden (12/10/2020), Implemented By Chris Moss (12/10/2020)
                        ' Pause added when printing SP invoice batches. When paper copy being printed the invoices are mismatched when bullzip is the default printer.
    rev_no = "21.03.10" ' Requested By Lucy McHale (23/10/2020), Implemented By Chris Moss (23/10/2020)
                        ' Vistry accounts removed from EDI Out routines
    rev_no = "21.03.11" ' Requested By Tim Manning (02/11/2020), Implemented By Chris Moss (02/11/2020)
                        ' Vistry accounts removed from EDI Out routines
    rev_no = "21.03.12" ' Requested By Tori McFadden (05/11/2020), Implemented By Lorne Mulley (05/11/2020)
                        ' When calculating theo BP on SP inv BP exchange rate is taken from the order.
    rev_no = "21.03.13" ' Requested By Simon Janes (09/11/2020), Implemented By Simon Janes (09/11/2020)
                        ' The weekly anticipated report was not working out the last week of December correctly, it is now.
    rev_no = "21.03.14" ' Requested By Rachel Burke (02/12/2020), Implemented By Chris Moss (02/12/2020)
                        ' Bug fixed not choosing the correct revision on pro forma invoices
    rev_no = "21.03.15" ' Requested By Tori McFadden (20/11/2020), Implemented By Simon Janes (17/12/2020)
                        ' Added a new cladding split report.
                        ' The cladding income and commission figures on the daily sales report have been changed to work to the correct dates.
    rev_no = "21.03.16" ' Requested By Lucy McHale (17/02/2021), Implemented By Chris Moss (17/02/2021)
                        ' LINDEN1331 & LINDEN0937 removed as an EDI customer
    rev_no = "21.03.17" ' Requested By Adam Casey (13/01/2021), Implemented By Simon Janes (18/02/2021)
                        ' Kier Group now live on EDI out.
    rev_no = "21.03.18" ' Requested By Simon Janes (12/03/2021), Implemented By Simon Janes (19/03/2021)
                        ' dbo_branch updated to dbo_branchNEW to accomodate the new St Albans office.
    rev_no = "21.03.19" ' Requested By Tori McFadden (12/04/2021), Implemented By Chris Moss (13/04/2021)
                        ' Check for queries on edi inbox, now also checks the supplier invoice no.
    rev_no = "21.03.20" ' Requested By Simon Janes (19/04/2021), Implemented By Chris Moss (19/04/2021)
                        ' getBranch routine now checks BranchNEW.
    rev_no = "21.03.21" ' Requested By Will Rees (19/05/2021), Implemented By Lorne Mulley (21/05/2021)
                        ' Added a new find invoice information screen in print options menu.
    rev_no = "21.03.22" ' Requested By Tori McFadden (01/06/2021), Implemented By Chris Moss (01/06/2021)
                        ' Agent credit option added. Needs to be tested with an example.
    rev_no = "21.03.23" ' Requested By Tori McFadden (23/06/2021), Implemented By Lorne Mulley (23/06/2021)
                        ' Raise query screen now checks for CL orders then assigns the correct Admin Twin.
    rev_no = "21.03.24" ' Requested By Invoicing Meeting (??/??/2020), Implemented By Simon Janes (01/07/2021)
                        ' Added the managers return to the reports menu.
    rev_no = "21.03.25" ' Requested By Invoicing Meeting (??/??/2020), Implemented By Simon Janes (05/07/2021)
                        ' The import statement and print remittance is available to all for testing.
    rev_no = "21.03.26" ' Requested By Tori McFadden (08/07/2021), Implemented By Chris Moss (08/07/2021)
                        ' EDI imports now save correctly on IRIS
    rev_no = "21.03.27" ' Requested By Tori McFadden (08/07/2021), Implemented By Simon Janes (08/07/2021)
                        ' Account reference removed from the new remittance print (statement import on remove holds)
    rev_no = "21.03.28" ' Requested By Tori McFadden (29/07/2021), Implemented By Chris Moss (09/07/2021)
                        ' When raising an invoice query from an invoice line, it now picks the admin twin from the order header.
    rev_no = "21.03.29" ' Requested By Amy Jordan (09/08/2021), Implemented By Chris Moss (09/08/2021)
                        ' Query number now prints on failed EDI validation and email.
    rev_no = "21.03.30" ' Requested By Tori McFadden (12/08/2021), Implemented By Chris Moss (12/08/2021)
                        ' When checking for open call off lines for E haulage, invoicing now uses the same field as hub.
    rev_no = "21.03.31" ' Requested By Tori McFadden (13/08/2021), Implemented By Chris Moss (13/08/2021)
                        ' EDI credit notes are now handled and set so they can be printed.
    rev_no = "21.03.32" ' Requested By Tori McFadden (23/08/2021), Implemented By Chris Moss (31/08/2021)
                        ' Credits can now be raised agents.
    rev_no = "21.03.33" ' Requested By Alex Moffat (04/10/2021), Implemented By Simon Janes (04/10/2021)
                        ' Removed Hammond and Phillips from email circulations.
    rev_no = "21.04.00" ' Requested By Rob Guilfoyle (06/10/2021), Implemented By Chris Moss (06/10/2021)
                        ' Bank details changed to new Barclays details.
    rev_no = "22.00.00" ' Requested By Simon Janes (07/10/2021), Implemented By Chris Moss (07/10/2021)
                        ' Release for Azure
    rev_no = "22.00.01" ' Requested By Amy Jordan (18/10/2021), Implemented By Chris Moss (18/10/2021)
                        ' Bug fixed in saving of haulage invoices.
    rev_no = "22.00.02" ' Requested By Tori McFadden (20/10/2021), Implemented By Chris Moss (20/10/2021)
                        ' Export path for EDI files now point to invoicing sharepoint folder.
    rev_no = "22.00.03" ' Requested By Tori McFadden (21/10/2021), Implemented By Chris Moss (21/10/2021)
                        ' Temp databases now points to users documents folder.
    rev_no = "22.00.04" ' Requested By Tori McFadden (26/10/2021), Implemented By Chris Moss (26/10/2021)
                        ' Check removed for invoicing program to be running multiple times.
    rev_no = "22.00.05" ' Requested By Janet Smith (27/10/2021), Implemented By Chris Moss (29/10/2021)
                        ' Jo Egginton and Kirsty Legg added and Rachel Burke removed from the automated anticipated income.
    rev_no = "22.00.06" ' Requested By Vinci (14/10/2021), Implemented By Simon Janes (29/10/2021)
                        ' Vinci and Integrated HEalth added to EDI out.
    rev_no = "22.00.07" ' Requested By Tori McFadden (17/11/2021), Implemented By Chris Moss (17/11/2021)
                        ' Extra check added to EDI routine, to check the call off is in the same month as the delivery date.
    rev_no = "22.00.08" ' Requested By Ian Chamberlain (15/12/2021), Implemented By Lorne Mulley (15/12/2021)
                        ' ISE staff are now administrators in the queries screen.
    rev_no = "22.00.09" ' Requested By Zoe Humber (13/01/2022), Implemented By Chris Moss (16/01/2022)
                        ' Full company name added in party field in EDI XML field.
    rev_no = "22.00.10" ' Requested By Azure (21/01/2022), Implemented By Chris Moss (21/01/2022)
                        ' All references to 10.5 removed
    rev_no = "22.00.11" ' Requested By VLW (28/01/2022), Implemented By Lorne Mulley (28/01/2022)
                        ' Do not re-assign button now works on new queries.
    rev_no = "22.00.12" ' Requested By EDI (11/02/2022), Implemented By Chris Moss (11/02/2022)
                        ' Bloor Homes now use EDI out.
    rev_no = "22.00.13" ' Requested By EDI (11/02/2022), Implemented By Chris Moss (11/02/2022)
                        ' Bloor Homes now use EDI out.
    rev_no = "22.00.14" ' Requested By Zoe Humber (16/02/2022), Implemented By Lorne Mulley (21/02/2022)
                        ' Invoice footer now references the currency ID to determine which banking details to display on invoice (GBP/EUR).
    rev_no = "22.00.15" ' Requested By Zoe Humber (16/02/2022), Implemented By Chris Moss (03/03/2022)
                        ' Bug fixed printing currency specific footer for debit notes
                        ' Requested By Tori McFadden (03/03/2022), Implemented By Chris Moss (03/03/2022)
                        ' Single invoice per email for Orbit homes.
    rev_no = "22.00.16" ' Requested By Tori McFadden (03/03/2022), Implemented By Chris Moss (07/03/2022)
                        ' Single invoice per email for ADS Build.
    rev_no = "22.00.17" ' Requested By Tori McFadden (10/03/2022), Implemented By Chris Moss (10/03/2022)
                        ' Do not reassign tick box now defaults to 'H' for new invoice queries if ticked.
    rev_no = "22.00.18" ' Requested By Zoe Humber (10/03/2022), Implemented By Lorne Mulley (10/03/2022)
                        ' Zoe how has access to Daily Sales screen.
    rev_no = "22.01.00" ' Requested By Zoe Humber (08/04/2022), Implemented By Chris Moss (11/04/2022)
                        ' Extra checks added for Ibstock fuel surcharges.
    rev_no = "22.01.01" ' Requested By Tori McFadden (20/04/2022), Implemented By Lorne Mulley (20/04/2022)
                        ' EDI validation emails now go to Emma.
    rev_no = "22.01.02" ' Requested By Zoe Humber (27/04/2022), Implemented By Chris Moss (27/04/2022)
                        ' KIERLI0001 & KIERPA0001 have now been removed from EDI out.
    rev_no = "22.01.03" ' Requested By Zoe Humber (27/04/2022), Implemented By Chris Moss (27/04/2022)
                        ' Orbit homes added to EmailPerInvoice function
    rev_no = "22.01.04" ' Requested By Zoe Humber (08/06/2022), Implemented By Lorne Mulley (08/06/2022)
                        ' Amy Jordan now has access to supervisor options.
    rev_no = "22.01.05" ' Requested By Zoe Humber (14/06/2022), Implemented By Chris Moss (21/06/2022)
                        ' MCCART1801 added to EDI out
    rev_no = "22.01.06" ' Requested By Zoe Humber (15/06/2022), Implimented By Lorne Mulley (23/06/2022)
                        ' Removed remittance pdf from email.
    rev_no = "22.01.07" ' Requested By Janet Smith (01/07/2022), Implimented By Chris Moss (01/07/2022)
                        ' Updated Ibstock surcharge prices updated.
    rev_no = "22.01.08" ' Requested By Emma Partridge (05/07/2022), Implimented By Chris Moss (05/07/2022)
                        ' Customer account code added to PDF file name for credit prints.
    rev_no = "22.01.09" ' Requested By Emma Partridge (08/07/2022), Implimented By Chris Moss (08/07/2022)
                        ' Rounding updated in the split routine for Ibstock surcharges on EDI.
    rev_no = "22.01.10" ' Requested By Emma Partridge (15/07/2022), Implimented By Chris Moss (15/07/2022)
                        ' Alison Starr (ABS) given access to the daily sales screen.
    rev_no = "22.01.11" ' Requested By User Access Review (20/07/2022), Implimented By Chris Moss (20/07/2022)
                        ' User logins now reference user class from SY01400
    rev_no = "22.01.12" ' Requested By Zoe Humber (25/07/2022), Implimented By Chris Moss (25/07/2022)
                        ' getCallOffExternalHaulage now excludes ZSURCHARGE
    rev_no = "22.01.13" ' Requested By Rob Guilfoyle (02/08/2022), Implimented By Chris Moss (04/08/2022)
                        ' Emma Harris & Tim Manning added to weekly anticipated email.
    rev_no = "22.01.14" ' Requested By Cat Scarlett (01/09/2022), Implimented By Chris Moss (01/09/2022)
                        ' Chloe Gleddon added to weekly anticipated email.
    rev_no = "22.01.15" ' Requested By Adam Casey (02/09/2022), Implimented By Chris Moss (02/09/2022)
                        ' Cala homes now live on EDI
    rev_no = "22.01.16" ' Requested By Amy Jordan (16/12/2022), Implimented By Lorne Mulley (20/12/2022)
                        ' Product line text box now picks up the end 5 characters instead of 4.
    rev_no = "22.01.17" ' Requested By Kenny Hirst Sewell(11/01/2023), Implimented By Lorne Mulley (16/01/2023)
                        ' Moved Kenny from "BCC" to "TO" in Weekly Anticipated Income.
    rev_no = "22.01.18" ' Requested By Kimberly Ashley (13/03/2023), Implimented By Lorne Mulley (13/03/2023)
                        ' Set Durkan Ltd to recieve one invoice per email.
    rev_no = "22.01.19" ' Requested By Kenny Hirst-Sewell (14/04/2023), Implimented By Lorne Mulley (14/04/2023)
                        ' Removed Debbie French from the Weekly Anticipated Income report.
    rev_no = "22.01.20" ' Requested By Lorne Mulley (17/04/2023), Implimented By Lorne Mulley (17/04/2023)
                        ' Program now checks for Taylor Maxwell and Brickability organizations when saving EDI invoices to folder.
    rev_no = "22.01.21" ' Requested By Emma Partridge (28/04/2023), Implimented By Lorne Mulley (28/04/2023)
                        ' J Murphy & Sons added to EDI
                        ' Morgan Sindall added to EDI
    rev_no = "22.01.22" ' Requested By Rachel Gately (02/05/2023), Implimented By Lorne Mulley (02/05/2023)
                        ' Rachel Gatley now has access to Daily Sales menu.
    rev_no = "22.01.23" ' Requested By Emma Partridge (28/04/2023), Implimented By Chris Moss (04/05/2023)
                        ' J Murphy & Sons added to EDI out menu and start date set to 1st May
    rev_no = "22.01.24" ' Requested By Mike McGrath (25/05/2023), Implimented By Lorne Mulley (25/05/2023)
                        ' helpdesk@taylor.maxwell.co.uk updated to it@brickabilitygroupplc.com
    rev_no = "22.01.25" ' Requested By Jackie Sims (23/05/2023), Implimented By Lorne Mulley (01/06/2023)
                        ' Denbury Homes added to EDI for testing. Code is in place but the button isn't visible.
    rev_no = "22.01.26" ' Requested By Lorne Mulley (02/06/2023), Implimented By Lorne Mulley (02/06/2023)
                        ' Processed EDI invoices now go to the Brickability Group Plc OneDrive ONLY.
    rev_no = "22.01.27" ' Requested By Emma Partridge (08/06/2023), Implimented By Lorne Mulley (12/06/2023)
                        ' Invoice date on SP invoice screen is now view only. text box cannot be edited.
    rev_no = "22.01.28" ' Requested By Jackie Sims (19/07/2023), Implimented By Lorne Mulley (24/07/2023)
                        ' Denbury Homes will go live on Tradex - 26/07/2023
    rev_no = "22.01.29" ' Requested By Alison Starr (14/08/2023), Implimented By Lorne Mulley (14/08/2023)
                        ' Higgins Construction removed from EDI Outbox.
    rev_no = "22.01.30" ' Requested By Kimberley Ashley (06/09/2023), Implimented By Lorne Mulley (11/09/2023)
                        ' KIERRE0231 added to EDI Outbox.
    rev_no = "22.01.30" ' Requested By Emma Partridge (12/10/2023), Implimented By Lorne Mulley (12/10/2023)
                        ' MCLAUG0001 added to EDI Outbox.
    rev_no = "23.00.01" ' Requested By Lorne Mulley (18/10/2023), Implimented By Lorne Mulley (18/10/2023)
                        ' OneDrive file location updated to point to users OneDrives.
    rev_no = "23.00.02" ' Requested By Lorne Mulley (29/11/2023), Implimented By Lorne Mulley (29/11/2023)
                        ' Temp save location changed to desktop on Weekly Ant Income report.
    rev_no = "23.00.03" ' Requested By Christine Davis (03/01/2024), Implimented By Lorne Mulley (03/01/2024)
                        ' Buyers Order number limit now increased to 11 characters when producing .xml files
    rev_no = "23.00.04" ' Implimented By GXN (18/01/2024)
                        ' Added Hub Invoicing autorun calls (Login)
    rev_no = "23.00.05" ' Requested By Emma Partridge (07/03/2024), Implimented By Lorne Mulley (14/03/2024)
                        ' Michelle Filer and Sarah Meek now have access to the Facades statements window.
    rev_no = "23.00.06" ' Requested By Emma Partridge (27/03/2024), Implimented By Lorne Mulley (27/03/2024)
                        ' Single invoice per email for ORBITH0031, GLEESO0115, GLEESO0118, GLEESO0221
    rev_no = "23.00.07" ' Requested By Emma Partridge (27/03/2024), Implimented By Lorne Mulley (28/03/2024)
                        ' Grant & Stone added to EDI Outbox.
    rev_no = "23.00.08" ' Requested By Rob Guilfoyle (05/04/2024), Implimented By Chris Moss (05/04/2024)
                        ' Daily anticipated income now sends to M365 distribution list.
    rev_no = "23.00.09" ' Requested By Emma Partridge (10/04/2024), Implimented By Chris Moss (10/04/2024)
                        ' GLEESO0001 & SEDDON0501 added to EmailPerInvoice routine
    rev_no = "23.00.09" ' Requested By Emma Partridge (16/04/2024), Implimented By Lorne Mulley (16/04/2024)
                        ' LAWTEC0064 added to EmailPerInvoice routine
    rev_no = "23.00.10" ' Requested By Emma Partridge (17/04/2024), Implimented By Lorne Mulley (17/04/2024)
                        ' STEDWA0022,BERKEL0952,BERKEL0652,BERKEL1136 added to EmailPerInvoice routine
    rev_no = "23.00.11" ' Requested By Alison Starr (09/05/2024), Implimented By Lorne Mulley (09/05/2024)
                        ' METALT0001 added to EmailPerInvoice routine
    rev_no = "23.00.12" ' Requested By Lorne Mulley (07/06/2024), Implimented By Lorne Mulley (07/06/2024)
                        ' Updated EDI routine to include parent code for John Sisk.
    rev_no = "20.00.13" ' Requested by Chris Moss (15/07/2024), Implemented by Luke Unsworth.
                        ' Added program parameter to handle re-point of EDI Inbox from Hub Invoicing development.
    rev_no = "23.00.14" ' Requested By Judith Pilsworth (30/07/2024), Implimented By Lorne Mulley (30/07/2024)
                        ' BOUYGU0001 added to EmailPerInvoice routine
    rev_no = "23.00.15" ' Requested By Sarah Meek (12/09/2024), Implimented By Lorne Mulley (12/09/2024)
                        ' BEARDE0052 added to EmailPerInvoice routine
    rev_no = "23.00.16" ' Requested By Sarah Meek (26/09/2024), Implimented By Lorne Mulley (26/09/2024)
                        ' COCKGA0001 added to EmailPerInvoice routine
    rev_no = "23.00.17" ' Requested By Hevar Khalil (10/09/2024), Implimented By Lorne Mulley (10/09/2024)
                        ' statementscopy@taylor.maxwell.co.uk is now BCC'd into all statements.
    rev_no = "23.00.18" ' Requested By Sarah Meek (30/10/2024), Implemented By Luke Unsworth (01/11/2024)
                        ' Added LEEMAR group to customers receiving one invoice per PDF.
    rev_no = "23.00.19" ' Requested By Mike McGrath (01/11/2024), Implemented By Luke Unsworth (08/11/2024)
                        ' Changed all references to OneDrive file location to FSLogix fileshare.
    rev_no = "23.00.20" ' Requested By Emma Partridge (14/11/2024), Implemented By Chris Moss (14/11/2024)
                        ' When auto running the EDIInbox "H_INV_EDI_IN_SUPPLIER" from Hub Invoicing. BranchSelect form needs to be run to populate the branch arrays.
    rev_no = "23.00.21" ' Requested By Mandy Davis (18/12/2024), Implemented By Lorne Mulley (18/12/2024)
                        ' BULLOC0101 added to EmailPerInvoice routine.
    rev_no = "23.00.22" ' Requested By Emma Partridge (05/02/2025), Implemented By Lorne Mulley (05/02/2025)
                        ' Column width not set when printing validation when opening direct from Hub
    rev_no = "23.00.23" ' Requested By Mandy Davis (04/03/2025), Implemented By Lorne Mulley (04/03/2025)
                        ' HUWSGR0001 added to EmailPerInvoice routine.
    rev_no = "23.00.24" ' Requested By Judith Pilsworth (06/03/2025), Implemented By Lorne Mulley (06/03/2025)
                        ' McCarthy & Stone made inactive on EDI Outbox.
    rev_no = "23.00.25" ' Requested By Graham Noble (02/04/2025), Implemented by Luke Unsworth (02/04/2025)
                        ' Fixed error in EDI BP calculation.
    rev_no = "23.00.26" ' Requested By Chris Moss (03/09/2025), Implemented by Luke Unsworth (03/09/2025)
                        ' Updated EDI Output directory to new file structure (EDIPrintInvoice)
    rev_no = "23.00.27" ' Requested By Emma Partridge (07/09/2025), Implemented by Luke Unsworth (17/09/2025)
                        ' Updating an Invoice Query to an "Awaiting" resolution adds a hold to the invoice.
    rev_no = "23.00.28" ' Requested By Chris Moss (17/10/2025), Implemented by Luke Unsworth (17/10/2025)
                        ' Fixed issue with adding holds if invoice hasn't been master posted.
    rev_no = "23.00.29" ' Requested By Alison Star (17/10/2025), Implemented by Luke Unsworth (20/10/2025)
                        ' Fixed flex grid error with EDI Update screen.
    rev_no = "23.00.30" ' Requested By Emma Partridge (07/11/2025), Implemented by Luke Unsworth (12/11/2025)
                        ' Cala Group no longer EDI customer.
    rev_no = "23.00.31" ' Requested By Emma Partridge (12/11/2025), Implemented by Luke Unsworth (22/01/2026)
                        ' Jessica Morley granted access to Daily Sales Report screen.
    rev_no = "23.00.32" ' Requested By Rob Guilfoyle (19/03/2026), Implemented by Chris Barrow (19/03/2026)
                        ' GB added to InsuranceExportRate.
    rev_no = "23.00.33" ' Requested By Emma Partridge (17/04/2026), Implemented by Luke Unsworth (17/04/2026)
                        ' Added branch redirect to GetBranchNumberFromLetters following closure of St. Albans.
    rev_no = "23.00.34" ' Requested By Emma Partridge (19/05/2026), Implemented by Lorne Mulley (26/05/2026)
                        ' Jessica Morley granted access to the Supervisor Options menu.
    rev_no = "24.00.00" ' Requested by Kirsty Legg (20/05/26), implemented by Luke Unsworth (20/05/26).
                        ' Reactivated Ibstock surcharge split in EDI Inbox.
    rev_no = "24.00.01" ' Requested by Sarah Meek (03/06/26), implemented by Luke Unsworth (03/06/26).
                        ' Fixed calculation issues with surcharge splitting, also removed the rogue Forterra reference
                        ' added incorrectly.
    rev_no = "24.00.02" ' Requested by Sarah Meek (03/06/26), implemented by Chris Barrow (04/06/26).
                        ' Removed the Len(Dir$(FileLocation)) = 0 check, so EDI import step works
                        
'GUESS CALL-OFF

rev_nos:

'MsgBox "STOP 1"

DBPath = "c:\brickinvoicing\"
mnuEDIBELLWA0201.Visible = False
DoEvents

menu.Caption = "Invoicing " + rev_no
mnuSupervisor.Visible = False
PRINTING_PROBLEM = False

'MsgBox "STOP 2"

If Trim(UCase(Command)) = "/B" Then 'BRANCH VERSION SO ONLY DISPLAY PRINT OPTIONS
'    mnuBranch.Visible = True
'    mnuspi.Visible = False
'    mnuBPInv.Visible = False
'   mnuSPCredits.Visible = False
'    mnuBPCredits.Visible = False
'    mnuSupervisor.Visible = False
Else 'HEAD OFFICE VERSION SO DISPLAY ALL MENUS
    mnuBranch.Visible = False
    mnuspi.Visible = True
    mnuBPInv.Visible = True
    mnuSPCredits.Visible = True
    mnuBPCredits.Visible = True
    mnuSupervisor.Visible = True
End If

'MsgBox "STOP 3"

'menu.Show
gboolCancelled = False

'MsgBox "STOP 4"

Login.Show vbModal

'MsgBox "STOP 9"

If gboolCancelled = False Then
BranchSelect.Show vbModal
Else
    End
End If

Select Case Trim(gstrUSRCLASS)
    Case gconstACCOUNTS
        cmdInvoiceQueries.Visible = True
        HQVersion = True
    Case gconstADMINMANAGER, gconstPOSTORDER
        cmdInvoiceQueries.Visible = True
        HQVersion = False
    Case Else
        cmdInvoiceQueries.Visible = False
        HQVersion = False
End Select

If DBUser = "SEJ" Or DBUser = "CIM" Or DBUser = "STC" Or DBUser = "RXG" Or DBUser = "LYM" Then
HQVersion = True
cmdInvoiceQueries.Visible = True
Else
    If DBUser = "RXB" Or DBUser = "REP" Or DBUser = "AXM" Or DBUser = "CZS" Or DBUser = "JTS" Then
    HQVersion = True
    cmdInvoiceQueries.Visible = True
    End If
End If

'If DBUser = "SEJ" Or DBUser = "EJP" Or DBUser = "LXM" Then
'cmdInvoiceQueries.Visible = True
'Else
'    cmdInvoiceQueries.Visible = False
'End If
DoEvents

'MsgBox "STOP 10"

End Sub

Private Sub Form_Unload(Cancel As Integer)

On Error Resume Next


Call UpdateUserLog("OUT")


' 24/11/04 removeholds is the only form not loaded modally
Unload RemoveHolds

If DBName = "" Then Exit Sub

' Dont give warnings to branch users
Select Case Trim(gstrUSRCLASS)
Case gconstCREDIT, gconstADMINMANAGER, gconstCOMMERCIAL, gconstHW, gconstPOSTORDER, _
         gconstPREORDER, gconstSALES, gconstSALESMANAGER, gconstSTOCK, gconstCREDIT, gconstDIRECTOR
    Exit Sub
End Select

qsql = "SELECT branch FROM dbo_siheadtmp WHERE branch='" + gstrBranchNumber + "'"
Set rsSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsSP.BOF And rsSP.EOF) Then
    If MsgBox("There are unposted SP invoices. Do you still wish to exit", vbYesNo, "Warning") = vbNo Then
        Cancel = 1
        Exit Sub
    End If
End If

qsql = "SELECT branch FROM dbo_piheadtmp WHERE branch='" + gstrBranchNumber + "'"
Set rsSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsSP.BOF And rsSP.EOF) Then
    If MsgBox("There are unposted BP invoices. Do you still wish to exit", vbYesNo, "Warning") = vbNo Then
        Cancel = 1
        Exit Sub
    End If
End If

If PRINTING_PROBLEM = True Then
    MsgBox "There was a problem with printing during this session - a message must have been displayed!" & vbCrLf & _
        "Please notify IT with all of the details of the problem immediately!", 4112, "A SERIOUS ERROR HAS OCCURED!"
    Cancel = True
End If
End Sub

Private Sub mnu_EDI_Click()

' set columns for printing invoices

Column1 = 2000
Column4 = Column1 + 5000
Column5 = Column4 + 2000
End Sub

Private Sub mnuAddenInvEnt_Click()
BPCalledFromSP = False
BPAddInvMain.Show vbModal
End Sub

Private Sub mnuAdjustBP_Click()

BPAdjustMain.Show vbModal

End Sub

Private Sub mnuAgentInvoiceList_Click()
AgentInvoiceList.Show vbModal
End Sub

Private Sub mnuAgentPrintAccruals_Click()

Dim storBranch As String * 2

Dim storQuarterNo As Integer

Dim TotalBranchVal As Currency
Dim TotalQuarterVal As Currency
Dim TotalGrandVal As Currency

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

' get all records for which a supplier invoice hasnt been received
Call getAgentAccruals

With rsAgentScheduleLines
    If .EOF Then
        MsgBox "No Accruals found"
        Exit Sub
    End If
    If Not printwanted(vbPRORPortrait) Then Exit Sub
    courier (8)
    Column1 = 500
    Column2 = Column1 + 1000
    Column3 = Column2 + 1200
    Column4 = Column3 + 1200
    Column5 = Column4 + 1000
    Column6 = Column5 + 1000
    Column7 = Column6 + 1000
    column8 = Column7 + 1000
    Column9 = column8 + 1100
    TotalGrandVal = 0
    
    Printer.CurrentX = Column1
    Printer.Print "Agents commissions and Licence Fees accrued at " & Format(Now, "dd/mm/yyyy")
    Printer.Print
    
    Printer.CurrentX = Column1
    Printer.Print "Order";
    Printer.CurrentX = Column2
    Printer.Print "Agent";
    Printer.CurrentX = Column3
    Printer.Print "TM Invoice";
    Printer.CurrentX = Column4
    Printer.Print "Schedule";
    Printer.CurrentX = Column6
    Printer.Print "Value";
    Printer.CurrentX = Column7
    Printer.Print "TM Invoice Date";
    Printer.Print
    Printer.Print
    
branch_loop:
    
    If .EOF Then GoTo proc_term
    ' branch init
    storBranch = Left(!Orderno, 2)
    TotalBranchVal = 0
quarter_loop:
    If .EOF Then GoTo branch_term
    If Left(!Orderno, 2) <> storBranch Then GoTo branch_term
    ' quarter init
    storQuarterNo = CInt(Format(!TMInvoiceDate, "yyyy") & Format(!TMInvoiceDate, "q"))
    TotalQuarterVal = 0
record_loop:
    If .EOF Then GoTo quarter_term
    If Left(!Orderno, 2) <> storBranch Then GoTo quarter_term
    If CInt(Format(!TMInvoiceDate, "yyyy") & Format(!TMInvoiceDate, "q")) <> storQuarterNo Then GoTo quarter_term
    
    Printer.CurrentX = Column1
    Printer.Print !Orderno;
    Printer.CurrentX = Column2
    Printer.Print !Agent;
    Printer.CurrentX = Column3
    Printer.Print !TMInvoiceNo;
    Printer.CurrentX = Column4
    Printer.Print !Schedule;
    Printer.CurrentX = Column6
    Printer.Print !AgentLineValGBP;
    Printer.CurrentX = Column7
    Printer.Print Format(!TMInvoiceDate, "dd/mm/yy");
    Printer.Print
    
    TotalBranchVal = TotalBranchVal + !AgentLineValGBP
    TotalQuarterVal = TotalQuarterVal + !AgentLineValGBP
    TotalGrandVal = TotalGrandVal + !AgentLineValGBP
    
    .MoveNext
    GoTo record_loop
    
quarter_term:
    Printer.CurrentX = Column1
    
    If Right(storQuarterNo, 1) = "1" Then
        Printer.Print Val(Left(storQuarterNo, 4)) - 1;
        Printer.Print " Quarter ";
        Printer.Print "4";
    Else
        Printer.Print " " & Left(storQuarterNo, 4);
        Printer.Print " Quarter ";
        Printer.Print Val(Right(storQuarterNo, 1)) - 1;
    End If
    Printer.Print " sub-total ";
    Printer.CurrentX = Column6
    Printer.Print TotalQuarterVal
    GoTo quarter_loop
    
branch_term:
    Printer.Print
    Printer.CurrentX = Column1
    Printer.Print storBranch & " Total";
    Printer.CurrentX = Column6
    Printer.Print TotalBranchVal
    Printer.Print
    GoTo branch_loop
    
End With

proc_term:
    Printer.Print
    Printer.CurrentX = Column1
    Printer.Print " Grand Total";
    Printer.CurrentX = Column6
    Printer.Print TotalGrandVal
    Printer.Print
    Printer.EndDoc

End Sub

Private Sub mnuAgentsDeleteSchedule_Click()

AgentUninvoicedSchedules.Show vbModal

End Sub

Private Sub mnuAgentsMakeSchedule_Click()
AgentSchedule.Show vbModal
End Sub

Private Sub mnuAgentsPrintSchedule_Click()

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

gstrWork = InputBox("Input Schedule No", "Print Schedule", "10001")

If Trim(gstrWork) = "" Then Exit Sub

Call AgentSchedule.printSchedule(gstrWork)

End Sub

Private Sub mnuBPAddSvcInv_Click()
BPAddSvcInvMain.Show vbModal
End Sub

Private Sub mnubpcreditnote_Click()
BPCreditMain.Show vbModal
End Sub

Private Sub mnuDeleteDebitNote_Click()
BPDebitDeleteMain.Show vbModal
End Sub


Private Sub mnuBPNoSP_Click()
Dim lngInvoice As Long
Dim lngLastInvoice As Long

gstrWork = InputBox("Search will start from 00.01 on ", "Please enter the start date", Format("1/8/10", gconstDDMMYYYY))
If Not IsDate(gstrWork) Then
    MsgBox "Not a valid date"
    GoTo proc_term
End If
gdteStartDate = DateAdd("d", -1, CDate(gstrWork))



gstrWork = InputBox("List will end at midnight on ", "Please enter the end date", Format(Now, gconstDDMMYYYY))
If Not IsDate(gstrWork) Then
    MsgBox "Not a valid date"
    GoTo proc_term
End If
gdteEndDate = DateAdd("d", 1, CDate(gstrWork))

qsql = "SELECT * FROM dbo_trnlogbp WHERE Branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND SupplierInvoiceDate > #" & Format(gdteStartDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND SupplierInvoiceDate < #" & Format(gdteEndDate, "mm/dd/yyyy") & "#"
qsql = qsql & " ORDER BY SupplierInvoiceDate DESC"
Set rsTrnLogBP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTrnLogBP.BOF And rsTrnLogBP.EOF Then
    MsgBox "No records found"
    Exit Sub
End If

Printer.Print "TRnlogsp records are missing for following BPs at " & gstrBranchName
Printer.Print
txtProgress.Visible = True

With rsTrnLogBP
        
    Do Until .EOF
        
            txtProgress = Format(!SupplierInvoiceDate, "dd/mm/yyyy")
            DoEvents
            
            If Trim(!AdviceNote) = "LE1299396" Then
              '  MsgBox "got im"
            End If
            
            Call getTrnlogSPsMatchingBP(!AdviceNote, !Orderno, !Line)
            If Not OK Then
                ' try again in case this is a pallet line
                Call getTrnlogSPsMatchingBP(Right(Trim(!AdviceNote) & "/P", 9), !Orderno, !Line)
                If Not OK Then
                    Call getTrnlogSPsMatchingBP(Right(Trim(!AdviceNote) & "/P", 10), !Orderno, !Line)
                    If Not OK Then
                        Printer.Print Format(!SupplierInvoiceDate, "dd/mm/yyyy") & "  ";
                        Printer.Print !suppliercodeoriginal & " ";
                        Printer.Print Trim(!Orderno) & " / " & !Line & "  ";
                        Printer.Print !AdviceNote & " ";
                        Call getOrderLineByLine(!Orderno, !Line)
                        If OK Then Printer.Print Trim(rsSopLine!description1) & " ";
                        Printer.Print !Comments & " ";
                        Printer.Print
                    End If
                End If
            End If
            
        
next_rec:
        
        
        .MoveNext
    Loop
proc_end:
    Printer.EndDoc
    MsgBox "Finished OK"
End With
proc_term:
    txtProgress.Visible = True
    DoEvents
End Sub

Private Sub mnuBranchCredits_Click()
mnuReprintSPCredits_Click
End Sub

Private Sub mnuBranchInvoices_Click()
rprint_Click
End Sub

Private Sub mnuBranchPrintProForma_Click()

printproforma_Click

End Sub

Private Sub mnuBranchRaiseProFormaInvoice_Click()

rspfiv_Click

End Sub

Private Sub mnuBranchReviewProFormaInvoices_Click()

reviewproforma_Click

End Sub

Private Sub mnuCallOffDeduct_Click()

' 4/1/2000 - run OK on SPB36/221 but .update commented out again

Dim batchno As String
Dim dum As String
Dim inv_count As Integer
Dim UpdateCallOff As Boolean

batchno = InputBox("Enter number in full (SPB12/123)", "SPB Batch to delete")
If batchno = "" Then Exit Sub
batchno = UCase(batchno)

' next question is useful if a batch has been duplicated

dum = InputBox("Think thru any pallet invoices", "How many invoices in the batch ?")
If dum = "" Then Exit Sub
If Not IsNumeric(dum) Then Exit Sub
inv_count = CInt(dum)

UpdateCallOff = False
Response = MsgBox("Click NO just to get the report", vbYesNo + 256, "Do you want to subtract quantities from the Call-Off records")
If Response = vbYes Then UpdateCallOff = True

Screen.MousePointer = 11
DoEvents

' find all trnlogsp records for this batch
TSQL = "SELECT * from  dbo_trnlogsp"
TSQL = TSQL & " WHERE DynBchNum = '" & Trim(batchno) & "'"
TSQL = TSQL & " ORDER BY TMINVOICENO"
Set rsTemp = Nothing
Set rsTemp = dbCM.OpenRecordset(TSQL, dbOpenDynaset)
DBEngine.Idle dbFreeLocks

With rsTemp

If .BOF And .EOF Then
 Screen.MousePointer = 1
' txtProgress.Visible = False
 MsgBox "No records found"
 GoTo prog_term
End If

Printer.Print "Batch " & batchno
Printer.Print
Printer.Print Tab(23); "Invoice  Call-Off Difference"
Printer.Print Tab(27); "qty       qty        qty"
Printer.Print

rsTemp.MoveLast
rsTemp.MoveFirst
'MsgBox rstemp.RecordCount, , "Records selected"

' process all trnlogsp records
loop1:

If .EOF Then GoTo loop1_end
'txtProgress = !TMinvoiceNo
DoEvents
If Not !Goodsmoved Then
 Printer.Print "No correction required ", , "Goods not moved on " & !TMInvoiceNo
 GoTo next_record
End If

' print audit trail
Printer.Print !TMInvoiceNo & " ";
Printer.Print !coff_no & "/" & !COFF_Suffix & " ";
Call AlignRight(suppressdecimals(!qty), 10)

' now get the call-off line for this trnlogsp record

TSQL$ = "SELECT * FROM dbo_coff_line"
TSQL = TSQL & " WHERE BRANCH = '" & Mid(batchno, 4, 2) & "'"
TSQL = TSQL & " AND COFF_NO = " & !coff_no
TSQL = TSQL$ & " AND COFF_SUFFIX = " & !COFF_Suffix
Set rsCoffLine = dbCM.OpenRecordset(TSQL, dbOpenDynaset)
DBEngine.Idle dbFreeLocks
If rsCoffLine.EOF And rsCoffLine.BOF Then
 Printer.Print
 MsgBox "Cant find Call Off" & !coff_no & "/" & !COFF_Suffix, , "Invoice !tminvoiceno"
 Exit Sub
End If
Call AlignRight(suppressdecimals(rsCoffLine!qty_invoiced), 10)
Call AlignRight(suppressdecimals(rsCoffLine!qty_invoiced - !qty), 10)

' subtract invoice qty from call-off & rewrite

rsCoffLine.Edit

' following lines could be requested by inputbox but are likely to be correct
' if the batch has simply been duplicated

'rsCoffLine!advice = "SPB DELETE"
'rsCoffLine!del_date = !del_date
'rsCoffLine!invoiced = !invoiced
'rsCoffLine!inv_date = !tminvoicedate

rsCoffLine!qty_invoiced = rsCoffLine!qty_invoiced - !qty

If Not UpdateCallOff Then GoTo FRED

If Trim(rsCoffLine!first_invoice) = Trim(!TMInvoiceNo) Then
 ' new invoice is on call-off so request original invoice number
 rsCoffLine!first_invoice = InputBox("Please confirm replacement with ", "Replace Invoice Number " & Trim(!TMInvoiceNo), Trim(!TMInvoiceNo - inv_count))
Else
 ' invoice being removed doesnt match what is on the call-off as latest
 ' so we probably want to keep the existing
 rsCoffLine!first_invoice = InputBox("Please enter original ", "Replace Invoice Number " & Trim(!TMInvoiceNo), Trim(rsCoffLine!first_invoice))
End If

FRED:

' print the replacement invoice number on the audit trail
Call AlignRight(rsCoffLine!first_invoice, 10)
Printer.Print
rsCoffLine!invoice_line_sp = rsCoffLine!invoice_line_sp - !SPLineValGBP
' datestamp call off so it will be sent to branch tomorrow
rsCoffLine!ModifDt = Now
rsCoffLine!RecordChanged = 2

If UpdateCallOff Then
' MsgBox rsCoffLine!coff_no & "/" & rsCoffLine!coff_suffix, , "updating"
 rsCoffLine.Update
End If

' get next trnlogsp record
next_record:
.MoveNext
GoTo loop1

loop1_end:

' now delete the trnlogsp lines with Access

MsgBox batchno, , "Now use Access to delete lines from trnlogsp for"

Printer.EndDoc

prog_term:
Screen.MousePointer = 1

End With
End Sub

Private Sub mnuCallOffSearch_Click()

Dim CallOffNo As String
Dim rsCallOffNoEnq As Recordset
Dim Message As String

EnterCallOffNumber:

CallOffNo = InputBox("Please enter the Taylor Maxwell call-off number:", "Please note....")
If Len(Trim(CallOffNo)) = 0 Then Exit Sub

If Not IsNumeric(CallOffNo) Then
MsgBox "The number you entered is not numeric. Please try again.", vbInformation, "Please note...."
GoTo EnterCallOffNumber
End If

qsql = "SELECT DISTINCT ORDERNO FROM dbo_coff_line "
qsql = qsql & " WHERE COFF_NO = " & CallOffNo
qsql = qsql & " ORDER BY ORDERNO"
Set rsCallOffNoEnq = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks
DoEvents

If rsCallOffNoEnq.EOF And rsCallOffNoEnq.BOF Then
MsgBox "No orders could be found that reference call-off " & CallOffNo & ". Please try another number.", vbInformation, "Please note...."
Set rsCallOffNoEnq = Nothing
GoTo EnterCallOffNumber
Else
    rsCallOffNoEnq.MoveLast
    rsCallOffNoEnq.MoveFirst
    'MsgBox "Found " & rsCallOffNoEnq.RecordCount & " orders that reference call-off " & CallOffNo & "."
End If

If rsCallOffNoEnq.RecordCount <> 0 Then
Message = Trim(rsCallOffNoEnq!Orderno)
loop1:
If rsCallOffNoEnq.EOF Then GoTo Loop1End
Message = Message & Chr(10) & Trim(rsCallOffNoEnq!Orderno)
rsCallOffNoEnq.MoveNext
GoTo loop1
Loop1End:
MsgBox rsCallOffNoEnq.RecordCount & " orders found for call-off " & CallOffNo & ":" & Chr(10) & Chr(10) & Message, , "Please note...."
End If

Set rsCallOffNoEnq = Nothing
End Sub

Private Sub mnuCoriumInvoices_Click()

' print all invoices including tiles and sundries

Dim storQuarterNo As Integer
Dim monthLicenceTilesQty As Currency
Dim monthAllTilesQty As Currency
Dim monthTileAccrual As Currency
Dim monthSP As Currency
Dim monthIncome As Currency
Dim lcurAccrual As Currency

eggTimer

gdteStartDate = InputBox("Please enter the START date:", "Start Date", Date)
gdteEndDate = InputBox("Please enter the END date:", "End Date", Date)

Call getTrnlogSPsDateOrder("*", "SYH", gdteStartDate, gdteEndDate)
If Not OK Then
MsgBox "Cant find any Corium Invoices"
Exit Sub
End If

If Not printwanted(vbPRORLandscape) Then Exit Sub

courier (8)
Printer.Print "Corium Invoice report for invoices and credits produced up to " & Format(gdteEndDate, gconstDDMMYYYY)
Printer.Print
Printer.Print "Invoices are incluced in this report if specifier was 'SYH' at time invoice produced"
Printer.Print

Column1 = 500
Column2 = Column1 + 1500
Column3 = Column2 + 1500
Column4 = Column3 + 1500
Column5 = Column4 + 1500
Column6 = Column5 + 1500
Column7 = Column6 + 1500
column8 = Column7 + 1500
Column9 = column8 + 1500
Column10 = Column9 + 1500
Column11 = Column10 + 1500

Printer.CurrentX = Column2
Printer.Print "TM Invoice";
Printer.CurrentX = Column3
Printer.Print "TM Order";
Printer.CurrentX = Column4
Printer.Print "Supplier";
Printer.CurrentX = Column5
Printer.Print "Product";
Printer.CurrentX = Column6
Printer.Print "Tile m2";
Printer.CurrentX = Column7
Printer.Print "£ Licence";
Printer.CurrentX = column8
Printer.Print "£ SP";
Printer.CurrentX = Column9
Printer.Print "£ BP incl ";
Printer.CurrentX = Column10
Printer.Print "£ Sett Disc";
Printer.CurrentX = Column11
Printer.Print "£ Nett";
Printer.Print
Printer.CurrentX = Column7
Printer.Print " Accrued";
Printer.CurrentX = Column9
Printer.Print "  accrual ";
Printer.CurrentX = Column11
Printer.Print "£ Income";
Printer.Print
Printer.Print

With rsTrnlogSPs
month_loop:
    If .EOF Then GoTo proc_end
    storQuarterNo = CInt(Format(!TMInvoiceDate, "yyyy") & Format(!TMInvoiceDate, "q"))
    monthLicenceTilesQty = 0
    monthAllTilesQty = 0
    monthTileAccrual = 0
    monthSP = 0
    monthIncome = 0

record_loop:
    If .EOF Then GoTo month_end
    If YYYYQ(!TMInvoiceDate) <> storQuarterNo Then GoTo month_end
    Printer.CurrentX = Column1
    Printer.Print Format(!TMInvoiceDate, "dd/mm/yy");
    Printer.CurrentX = Column2
    
    If Trim(!TMInvoiceNo) = "4748332" Then
    MsgBox "SIMON"
    End If
    
    Printer.Print !TMInvoiceNo;
    Printer.CurrentX = Column3
    Printer.Print Trim(!Orderno) & "/" & !Line;
    Printer.CurrentX = Column4
    Printer.Print !SupplierCodeAmended;
    Printer.CurrentX = Column5
    Printer.Print rsTrnlogSPs("AnalysisCode");
    
    lcurAccrual = 0
    
    If Trim(rsTrnlogSPs("AnalysisCode")) = "LCTILES" Then
    Printer.CurrentX = Column6
    Printer.Print rsTrnlogSPs!qty;
    monthAllTilesQty = monthAllTilesQty + rsTrnlogSPs!qty
    End If
    'Recovery
    Call getAgentLineByTMInvoice(!TMInvoiceNo, !seqno)
        If OK Then
        Printer.Print " @ £" & rsAgentScheduleLines!AgentGBP;
        Printer.CurrentX = Column7
        lcurAccrual = rsAgentScheduleLines!AgentLineValGBP
        Printer.Print lcurAccrual;
        monthLicenceTilesQty = monthLicenceTilesQty + rsTrnlogSPs!qty
        monthTileAccrual = monthTileAccrual + lcurAccrual
        Else
            Printer.Print " No Licence";
        End If
    'End If
    
    Printer.CurrentX = column8
    Printer.Print !SPLineValGBP;
    Printer.CurrentX = Column9
    Printer.Print !BPTheoLineValGBP;
    Printer.CurrentX = Column10
    Printer.Print Format(!SPDiscValGBP, "0.00");
    Printer.CurrentX = Column11
    gcurWork = !SPLineValGBP - !BPTheoLineValGBP - !SPDiscValGBP
    Printer.Print gcurWork;
    Printer.Print
    
    monthSP = monthSP + !SPLineValGBP
    monthIncome = monthIncome + gcurWork
    
    .MoveNext
    GoTo record_loop
month_end:
    ' print monthly totals
    Printer.Print
    Printer.CurrentX = Column2
    Printer.Print TMQuarter(storQuarterNo) & " totals";
    Printer.CurrentX = Column6
    Printer.Print monthLicenceTilesQty;
    Printer.CurrentX = Column7
    Printer.Print Format(monthTileAccrual, £dp0);
    Printer.CurrentX = column8
    Printer.Print Format(monthSP, £dp0);
    Printer.CurrentX = Column9
    'Printer.Print monthSP;
    Printer.CurrentX = Column10
    'Printer.Print monthSP;
    Printer.CurrentX = Column11
    Printer.Print Format(monthIncome, £dp0);
    Printer.Print
    Printer.CurrentX = Column6
    Printer.Print monthAllTilesQty
    Printer.Print
    GoTo month_loop
    
End With
proc_end:
' grand totals here
Printer.EndDoc
Arrow
End Sub


Private Sub mnuCoriumOrders_Click()

' this report list orders with specifier set to "SYH"
' it also looks for all invoice lines for each order and checks that they too have specifier set to SYH

Call getSOPHeaders("SYH")
If Not OK Then
    MsgBox "Cant find any Corium Invoices"
    Exit Sub
End If

If Not printwanted(vbPRORPortrait) Then Exit Sub

Printer.Print "Corium Order report for Orders with specifier = 'SYH'"
Printer.Print

Column1 = 500
Column2 = Column1 + 1500
Column3 = Column2 + 1500
Column4 = Column3 + 1500
Column5 = Column4 + 1500
Column6 = Column5 + 2000
Column7 = Column6 + 1500


With rsSOPHeaders
    Do Until .EOF
    
    Printer.CurrentX = Column1
    Printer.Print !Orderno;
    
    ' are there any invoices for this order ?
    
    Call getTrnlogSPsDateOrder(!Orderno, "*", CDate(gconst1900), CDate(gconst1900))
    If OK Then
        ' invoices found
        ' Does each invoice have specifier set to SYH ?
        With rsTrnlogSPs
            .MoveFirst
            Do Until .EOF
                If IsNull(!TMSpecifier) Or Trim(!TMSpecifier) <> "SYH" Then Printer.Print " " & !TMInvoiceNo & " Invoice specifier not SYH";
                .MoveNext
            Loop
                
        End With
    End If
    
    Printer.Print
    .MoveNext
    Loop
End With
Printer.EndDoc

End Sub

Private Sub mnuCountInvoics_Click()

Dim rsCountBranch As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long

fraInvCrCount.Top = 0
fraInvCrCount.Left = 0
fraInvCrCount.Width = 15150
fraInvCrCount.Height = 8580
DoEvents

cboInvCrCount.Clear
cboInvCrCount.AddItem "Invoices"
cboInvCrCount.AddItem "Credits"
cboInvCrCount.AddItem "Invoices & Credits"
cboInvCrCount.ListIndex = 0

dtpInvCrCountFrom.value = "01/" & Format(DateAdd("m", -1, Now), "MM/YYYY")
dtpInvCrCountTo.value = DateAdd("d", -1, "01/" & Format(Now, "MM/YYYY"))

grdInvCrCount.Clear
DoEvents

'SET UP GRID
grdInvCrCount.Rows = 4
grdInvCrCount.FixedRows = 3
grdInvCrCount.RowHeight(1) = 0
grdInvCrCount.Cols = 2
grdInvCrCount.FixedCols = 0
DoEvents

WhichRow = 2
DoEvents

'EMPTY COLUMN
WhichCol = 0
grdInvCrCount.ColWidth(WhichCol) = 0
grdInvCrCount.ColAlignment(WhichCol) = 1
grdInvCrCount.TextMatrix(WhichRow - 2, WhichCol) = ""
grdInvCrCount.TextMatrix(WhichRow - 1, WhichCol) = ""
grdInvCrCount.TextMatrix(WhichRow, WhichCol) = ""

'DAY COLUMN
WhichCol = 1
grdInvCrCount.ColWidth(WhichCol) = 1350
grdInvCrCount.ColAlignment(WhichCol) = 1
grdInvCrCount.TextMatrix(WhichRow - 2, WhichCol) = ""
grdInvCrCount.TextMatrix(WhichRow - 1, WhichCol) = "Day"
grdInvCrCount.TextMatrix(WhichRow, WhichCol) = ""

'BRANCH COLUMNS
Set rsCountBranch = New ADODB.Recordset
qsql = "SELECT branchcd, REPLACE(branchname,'Reading','Winchester') AS branchname, REPLACE(tmBranchLetters,'RE','WN') AS tmBranchLetters FROM BranchNEW"
qsql = qsql & " WHERE Active <> 0"
qsql = qsql & " AND branchcd <> '61'"
'qsql = qsql & " AND branchcd <> '51'"
qsql = qsql & " ORDER BY branchname"
rsCountBranch.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText

Do While Not rsCountBranch.EOF
    grdInvCrCount.Cols = grdInvCrCount.Cols + 1
    WhichCol = grdInvCrCount.Cols - 1
    grdInvCrCount.ColWidth(WhichCol) = 1200
    grdInvCrCount.ColAlignment(WhichCol) = 7
    grdInvCrCount.TextMatrix(WhichRow - 2, WhichCol) = Trim(rsCountBranch!branchname)
    grdInvCrCount.TextMatrix(WhichRow - 1, WhichCol) = Trim(rsCountBranch!branchcd)
    grdInvCrCount.TextMatrix(WhichRow, WhichCol) = "(" & Trim(rsCountBranch!tmbranchletters) & ")"
    rsCountBranch.MoveNext
Loop

'grdInvCrCount.ColWidth(2) = 1200
'grdInvCrCount.ColAlignment(2) = 7
'grdInvCrCount.TextMatrix(0, 2) = "Bristol"
'grdInvCrCount.TextMatrix(1, 2) = "12"
'
'grdInvCrCount.ColWidth(3) = 1200
'grdInvCrCount.ColAlignment(3) = 7
'grdInvCrCount.TextMatrix(0, 3) = "Cladding" '"Exeter"
'grdInvCrCount.TextMatrix(1, 3) = "40" '"32"
'
'grdInvCrCount.ColWidth(4) = 1200
'grdInvCrCount.ColAlignment(4) = 7
'grdInvCrCount.TextMatrix(0, 4) = "London"
'grdInvCrCount.TextMatrix(1, 4) = "37"
'
'grdInvCrCount.ColWidth(5) = 1200
'grdInvCrCount.ColAlignment(5) = 7
'grdInvCrCount.TextMatrix(0, 5) = "Midlands"
'grdInvCrCount.TextMatrix(1, 5) = "47"
'
'grdInvCrCount.ColWidth(6) = 1200
'grdInvCrCount.ColAlignment(6) = 7
'grdInvCrCount.TextMatrix(0, 6) = "Northern"
'grdInvCrCount.TextMatrix(1, 6) = "44"
'
'grdInvCrCount.ColWidth(7) = 1200
'grdInvCrCount.ColAlignment(7) = 7
'grdInvCrCount.TextMatrix(0, 7) = "North East"
'grdInvCrCount.TextMatrix(1, 7) = "51"
'
'grdInvCrCount.ColWidth(8) = 1200
'grdInvCrCount.ColAlignment(8) = 7
'grdInvCrCount.TextMatrix(0, 8) = "Scotland"
'grdInvCrCount.TextMatrix(1, 8) = "42"
'
'grdInvCrCount.ColWidth(9) = 1200
'grdInvCrCount.ColAlignment(9) = 7
'grdInvCrCount.TextMatrix(0, 9) = "Wales"
'grdInvCrCount.TextMatrix(1, 9) = "14"
'
'grdInvCrCount.ColWidth(10) = 1200
'grdInvCrCount.ColAlignment(10) = 7
'grdInvCrCount.TextMatrix(0, 10) = "Winchester"
'grdInvCrCount.TextMatrix(1, 10) = "30"
'
'grdInvCrCount.ColWidth(11) = 1200
'grdInvCrCount.ColAlignment(11) = 7
'grdInvCrCount.TextMatrix(0, 11) = "Witham"
'grdInvCrCount.TextMatrix(1, 11) = "31"

'TOTAL COLUMN
grdInvCrCount.Cols = grdInvCrCount.Cols + 1
WhichCol = grdInvCrCount.Cols - 1

grdInvCrCount.ColWidth(WhichCol) = 1200
grdInvCrCount.ColAlignment(WhichCol) = 7
grdInvCrCount.TextMatrix(0, WhichCol) = "Totals"
grdInvCrCount.TextMatrix(1, WhichCol) = ""

fraInvCrCount.Visible = True
DoEvents

End Sub

Private Sub mnuDailySalesReport_Click()

DailySR.Show vbModal

End Sub

Private Sub mnuDeleteBPDebit_Click()
BPDebitDeleteMain.Show vbModal
End Sub



Private Sub mnuDeleteSiDetPend_Click()
DeleteSuppPend.Show vbModal

End Sub

Private Sub mnuDeleteSiDetPendHaul_Click()
DeleteHaulPend.Show vbModal
End Sub


Private Sub mnuDeliveryPerformance_Click()

Dim lintInSpec As Integer
Dim lintEarly As Integer
Dim lintLate As Integer
Dim lboolBricksOnly As Boolean

gstrWork = InputBox("Search will start from 00.01 on ", "Please enter the start date", Format("1/9/10", gconstDDMMYYYY))
If Not IsDate(gstrWork) Then
    MsgBox "Not a valid date"
    Exit Sub
End If
gdteStartDate = DateAdd("d", -1, CDate(gstrWork))



gstrWork = InputBox("List will end at midnight on ", "Please enter the end date", Format(Now, gconstDDMMYYYY))
If Not IsDate(gstrWork) Then
    MsgBox "Not a valid date"
    Exit Sub
End If
gdteEndDate = DateAdd("d", 1, CDate(gstrWork))

gboolSupplyChain = False
If MsgBox("Supply Chain only ?", vbYesNo, "Which customers do you want") = vbYes Then gboolSupplyChain = True

lboolBricksOnly = False
If MsgBox("Bricks only ?", vbYesNo, "Which products do you want") = vbYes Then lboolBricksOnly = True


txtProgress.Visible = True


Set rsCoffLines = New ADODB.Recordset
qsql = "SELECT * FROM coff_header, coff_line WHERE coff_header.branch = coff_line.branch"
qsql = qsql & " AND coff_header.coff_no = coff_line.coff_no"
qsql = qsql & " AND coff_header.branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_line.del_date > '" & Format(gdteStartDate, "mm/dd/yyyy") & "'"
qsql = qsql & " AND coff_line.del_date < '" & Format(gdteEndDate, "mm/dd/yyyy") & "'"
qsql = qsql & " ORDER BY coff_line.del_date DESC"
rsCoffLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsCoffLines.BOF And rsCoffLines.EOF Then
    MsgBox "No records found"
    Exit Sub
End If


Column1 = 700
Column2 = Column1 + 1200
Column3 = Column2 + 1200
Column4 = Column3 + 1200
Column5 = Column4 + 1200
Column6 = Column5 + 1200
Column7 = Column6 + 500
column8 = Column7 + 1000
Column9 = column8 + 600

Printer.Print
Printer.CurrentX = Column1
Printer.Print "Delivery performance at " & gstrBranchName;
Printer.Print " from " & gdteStartDate;
Printer.Print " to " & gdteEndDate;
If gboolSupplyChain Then
    Printer.Print " Supply Chain only ";
Else
    Printer.Print " All Customers ";
End If
If lboolBricksOnly Then
    Printer.Print " Bricks only ";
Else
    Printer.Print " All Products ";
End If
Printer.Print
Printer.Print

Printer.CurrentX = Column1
Printer.Print "Call-Off";
Printer.CurrentX = Column2
Printer.Print "Order";
Printer.CurrentX = Column3
Printer.Print "Date";
Printer.CurrentX = Column4
Printer.Print "Date";
Printer.CurrentX = Column5
Printer.Print "Customer";
Printer.CurrentX = Column6
Printer.Print "Supply"

Printer.CurrentX = Column1
Printer.Print "No";
Printer.CurrentX = Column3
Printer.Print "Delivered";
Printer.CurrentX = Column4
Printer.Print "Indicated";
Printer.CurrentX = Column6
Printer.Print "Chain"

Printer.Print

lintInSpec = 0
lintEarly = 0
lintLate = 0

With rsCoffLines
    Do Until .EOF
    
    txtProgress = ![del_date]
    DoEvents
    
    Call getCustomer(!cust_code)
    If Not OK Then
        MsgBox !cust_code, , "Cant find customer"
        GoTo next_rec
    End If
    
    If gboolSupplyChain Then
        If Mid(rsCustomer!GOVINDID, 2, 1) <> "1" Then GoTo next_rec
    End If
    
    ' only get sop_line if bricks only has been specified
    If lboolBricksOnly Then
        Call getOrderLineByLine(!Orderno, !Line)
        If OK Then
            If Left(rsSopLine!analysiscode, 1) = "B" Then
            Else
                GoTo next_rec
            End If
        End If
    End If
    
    Printer.CurrentX = Column1
    Printer.Print ![coff_no];
    Printer.CurrentX = Column2
    Printer.Print !Orderno;
    Printer.CurrentX = Column3
    Printer.Print ![del_date];
    Printer.CurrentX = Column4
    Printer.Print ![date_current];
    Printer.Print ![xdate_current];
    Printer.CurrentX = Column5
    Printer.Print !cust_code;
    
    Printer.CurrentX = Column6
    If Mid(rsCustomer!GOVINDID, 2, 1) = "1" Then Printer.Print "  Y";
    
    If ![coff_no] = 136036 Then
     '   MsgBox "got im"
    End If
    
    
    
    Select Case Trim(![xdate_current])
    Case "B"
        If ![del_date] <= ![date_current] Then
            Printer.CurrentX = Column7
            
        Else
            Printer.CurrentX = Column9
        End If
    Case "C"
        Printer.CurrentX = Column7
        If ![del_date] < ![date_current] Then Printer.CurrentX = column8
        If ![del_date] > DateAdd("d", 4, ![date_current]) Then Printer.CurrentX = Column9
    Case "D"
        If ![del_date] < ![date_current] Then Printer.CurrentX = column8
        If ![del_date] > ![date_current] Then Printer.CurrentX = Column9
        If ![del_date] = ![date_current] Then Printer.CurrentX = Column7
        If ![del_date] = DateAdd("d", 1, ![date_current]) Then Printer.CurrentX = Column7
        If ![del_date] = DateAdd("d", -1, ![date_current]) Then Printer.CurrentX = Column7
    Case "U" ' urgent
        Printer.CurrentX = Column7
        'MsgBox DatePart("w", ![date_current], 1), , ![date_current]
        If DatePart("w", ![date_current], 1) = 1 Then
            gdteWork = DateAdd("d", 4, ![date_current]) ' monday
            Printer.Print "*";
        Else
            gdteWork = DateAdd("d", 6, ![date_current]) ' all other days need weekend added
        End If
        If ![del_date] > gdteWork Then Printer.CurrentX = Column9 ' after
    End Select
    
    If Printer.CurrentX = Column7 Then
        Printer.Print "On time";
        lintInSpec = lintInSpec + 1
    End If
    If Printer.CurrentX = column8 Then
        Printer.Print "Early";
        lintEarly = lintEarly + 1
    End If
    If Printer.CurrentX = Column9 Then
        Printer.Print "Late  ";
        Call getADOCoffWorks(gstrBranchNumber, ![coff_no], !works)
        If OK Then
        
            Printer.Print rsACoffWorks!Supplier;
            If Trim(UCase(rsACoffWorks!Haulier)) = gconstWORKS Then
                Printer.Print "/WORKS";
            Else
                Printer.Print "/" & rsACoffWorks!Haulier;
            End If
        End If
        lintLate = lintLate + 1
    End If
    Printer.Print
next_rec:
    
    
    .MoveNext
    
    
Loop
    
    ' show number in each column
    
    Printer.Print
    Printer.CurrentX = Column7
    Printer.Print lintInSpec;
    Printer.CurrentX = column8
    Printer.Print lintEarly;
    Printer.CurrentX = Column9
    Printer.Print lintLate
    Printer.Print
    
    ' now calculate and show percentages
    
    gintwork = lintInSpec + lintEarly + lintLate
    Printer.CurrentX = Column7
    Printer.Print Format(100 * (lintInSpec / gintwork), "0") & "%";
    Printer.CurrentX = column8
    Printer.Print Format(100 * lintEarly / gintwork, "0") & "%";
    Printer.CurrentX = Column9
    Printer.Print Format(100 * lintLate / gintwork, "0") & "%"
    Printer.EndDoc
    MsgBox "Finished OK"
End With
txtProgress.Visible = False
End Sub

Private Sub mnuDifferentMonths_Click()

Dim rsADOTrnLogSP As ADODB.Recordset
Dim rsADOTrnLogBP As ADODB.Recordset

Dim WorkString As String
Dim StartDate As Date
Dim EndDate As Date
Dim BranchNo As String
Dim StoreBranch As String
Dim suppliercode As String
Dim StoreSupplier As String
Dim SupplierTotal As Currency
Dim BranchTotal As Currency
Dim GrandTotal As Currency
Dim PageNo As Long

EnterStartDate:
WorkString = InputBox("Please enter the START DATE in the format DD/MM/YYYY:", "Please note....", Format(DateAdd("d", 0, DateSerial(Year(Now), Month(Now), 1))))
If Not IsDate(WorkString) Then
MsgBox "START DATE ERROR!" & Chr(10) & Chr(10) & "'" & WorkString & "' is not a valid date, please try again.", vbExclamation, "Please note...."
GoTo EnterStartDate
End If
StartDate = CDate(WorkString)

EnterEndDate:
WorkString = InputBox("Please enter the END DATE in the format DD/MM/YYYY:", "Please note....", Format(Now, "DD/MM/YYYY"))
If Not IsDate(WorkString) Then
MsgBox "END DATE ERROR!" & Chr(10) & Chr(10) & "'" & WorkString & "' is not a valid date, please try again.", vbExclamation, "Please note...."
GoTo EnterEndDate
End If
EndDate = CDate(WorkString)

EnterBranchNo:
WorkString = InputBox("Please enter the two digit BRANCH NUMBER (leave blank for all branches):", "Please note....", "")
If Trim(WorkString) = "" Then
WorkString = "%"
Else
    If Not IsNumeric(WorkString) Then
    MsgBox "BRANCH NUMBER ERROR!" & Chr(10) & Chr(10) & "'" & WorkString & "' is not numeric, please try again.", vbExclamation, "Please note...."
    GoTo EnterBranchNo
    End If
End If
BranchNo = Trim(WorkString)

EnterSupplierCode:
WorkString = InputBox("Please enter the ten digit SUPPLIER CODE (leave blank for all suppliers):", "Please note....", "")
If Trim(WorkString) = "" Then
WorkString = "%"
End If
suppliercode = Trim(WorkString)

Screen.MousePointer = 11
DoEvents

Set rsADOTrnLogSP = New ADODB.Recordset
qsql = "SELECT Branch, TMInvoiceNo, TMInvoiceDate, AdviceNote, OrderNo, Line, Seqno, TrxType, SupplierCodeAmended FROM trnlogsp "
qsql = qsql & " WHERE TMInvoiceDate >= '" & Format(StartDate, "mm/dd/yyyy") & "'"
qsql = qsql & " AND TMInvoiceDate <= '" & Format(EndDate, "mm/dd/yyyy") & "'"
If BranchNo <> "%" Then
qsql = qsql & " AND Branch = '" & BranchNo & "'"
End If
If suppliercode <> "%" Then
qsql = qsql & " AND SupplierCodeAmended = '" & suppliercode & "'"
End If
qsql = qsql & " ORDER BY Branch, SupplierCodeAmended, TMInvoiceNo, Seqno, OrderNo, Line"
rsADOTrnLogSP.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

If rsADOTrnLogSP.EOF And rsADOTrnLogSP.BOF Then
MsgBox "SALES INVOICE ERROR!" & Chr(10) & Chr(10) & "No sales invoices found to match your criteria.", vbExclamation, "Please note...."
GoTo FinishItOffNicely
End If

PageNo = 1

Printer.CurrentY = 500
Printer.CurrentX = 500
Printer.FontBold = True
Printer.Print "Invoices Where The BP Is In A Different Month To The SP (Page " & PageNo & ")"
Printer.Print
Printer.Print
Printer.CurrentX = 500
Printer.Print "Invoice Number";
Printer.CurrentX = 2500
Printer.Print "Order Number";
Printer.CurrentX = 4500
Printer.Print "SP Invoice Date";
Printer.CurrentX = 6500
Printer.Print "BP Invoice Date";
Printer.CurrentX = 8500
Printer.Print "BP Value"
Printer.Print
Printer.FontBold = False

StoreBranch = ""
StoreSupplier = ""
SupplierTotal = 0
BranchTotal = 0
GrandTotal = 0

Do While Not rsADOTrnLogSP.EOF

If Printer.CurrentY >= 15250 Then
Printer.NewPage
PageNo = PageNo + 1
Printer.CurrentY = 500
Printer.CurrentX = 500
Printer.FontBold = True
Printer.Print "Invoices Where The BP Is In A Different Month To The SP (Page " & PageNo & ")"
Printer.Print
Printer.Print
Printer.CurrentX = 500
Printer.Print "Invoice Number";
Printer.CurrentX = 2500
Printer.Print "Order Number";
Printer.CurrentX = 4500
Printer.Print "SP Invoice Date";
Printer.CurrentX = 6500
Printer.Print "BP Invoice Date";
Printer.CurrentX = 8500
Printer.Print "BP Value"
Printer.Print
Printer.FontBold = False
End If

Set rsADOTrnLogBP = New ADODB.Recordset
qsql = "SELECT GoodsLinevalGBP, CraneLinevalGBP, BandLinevaGBP, HaulLinevalGBP, SupplierInvoiceDate FROM trnlogbp "
qsql = qsql & " WHERE Branch = '" & Trim(rsADOTrnLogSP!branch) & "'"
qsql = qsql & " AND AdviceNote = '" & rsADOTrnLogSP!AdviceNote & "'"
qsql = qsql & " AND OrderNo = '" & rsADOTrnLogSP!Orderno & "'"
qsql = qsql & " AND Line = " & rsADOTrnLogSP!Line
qsql = qsql & " AND TrxType = " & rsADOTrnLogSP!TrxType
qsql = qsql & " ORDER BY OrderNo, Line"
rsADOTrnLogBP.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

If rsADOTrnLogBP.EOF And rsADOTrnLogBP.BOF Then GoTo NextRecordPlease
If Month(rsADOTrnLogSP!TMInvoiceDate) = Month(rsADOTrnLogBP!SupplierInvoiceDate) And Year(rsADOTrnLogSP!TMInvoiceDate) = Year(rsADOTrnLogBP!SupplierInvoiceDate) Then GoTo NextRecordPlease

                If StoreBranch = "" Then
                StoreBranch = Trim(rsADOTrnLogSP!branch)
                Call getBranch(Trim(rsADOTrnLogSP!branch))
                Printer.FontBold = True
                Printer.CurrentX = 500
                Printer.Print UCase(Trim(rsBranch!branchname))
                Printer.FontBold = False
                End If
If Trim(rsADOTrnLogSP!SupplierCodeAmended) <> StoreSupplier Then
    If StoreSupplier = "" Then
    StoreSupplier = Trim(rsADOTrnLogSP!SupplierCodeAmended)
    Call getSupplier(Trim(rsADOTrnLogSP!SupplierCodeAmended))
    Printer.FontBold = True
    Printer.CurrentX = 500
    Printer.Print Trim(rsSupplier!VENDNAME) & " (" & Trim(rsADOTrnLogSP!SupplierCodeAmended) & ")"
    Printer.FontBold = False
    GoTo JustDoneFirstSupplier
    End If
StoreSupplier = Trim(rsADOTrnLogSP!SupplierCodeAmended)
Printer.FontBold = True
Printer.CurrentX = 8500
Printer.Print Format(SupplierTotal, "£#,###0.00")
Printer.FontBold = False
Printer.Print
                If Trim(rsADOTrnLogSP!branch) <> StoreBranch Then
                StoreBranch = Trim(rsADOTrnLogSP!branch)
                Printer.FontBold = True
                Printer.CurrentX = 500
                Printer.Print UCase(Trim(rsBranch!branchname)) & " Total:";
                Printer.CurrentX = 8500
                Printer.Print Format(BranchTotal, "£#,###0.00")
                Printer.FontBold = False
                Printer.Print
                Printer.Print
                Call getBranch(Trim(rsADOTrnLogSP!branch))
                Printer.FontBold = True
                Printer.CurrentX = 500
                Printer.Print UCase(Trim(rsBranch!branchname))
                Printer.FontBold = False
                BranchTotal = 0
                End If
Call getSupplier(Trim(rsADOTrnLogSP!SupplierCodeAmended))
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print Trim(rsSupplier!VENDNAME) & " (" & Trim(rsADOTrnLogSP!SupplierCodeAmended) & ")"
Printer.FontBold = False
SupplierTotal = 0
End If
JustDoneFirstSupplier:

If Printer.CurrentY >= 15250 Then
Printer.NewPage
PageNo = PageNo + 1
Printer.CurrentY = 500
Printer.CurrentX = 500
Printer.FontBold = True
Printer.Print "Invoices Where The BP Is In A Different Month To The SP (Page " & PageNo & ")"
Printer.Print
Printer.Print
Printer.CurrentX = 500
Printer.Print "Invoice Number";
Printer.CurrentX = 2500
Printer.Print "Order Number";
Printer.CurrentX = 4500
Printer.Print "SP Invoice Date";
Printer.CurrentX = 6500
Printer.Print "BP Invoice Date";
Printer.CurrentX = 8500
Printer.Print "BP Value"
Printer.Print
Printer.FontBold = False
End If

Printer.CurrentX = 500
Printer.Print Trim(llun(rsADOTrnLogSP!TMInvoiceNo)) & " / " & Format(llun(rsADOTrnLogSP!seqno), "00");
Printer.CurrentX = 2500
Printer.Print Trim(llun(rsADOTrnLogSP!Orderno)) & " / " & Format(llun(rsADOTrnLogSP!Line), "00");
Printer.CurrentX = 4500
Printer.Print Format(rsADOTrnLogSP!TMInvoiceDate, "DD/MM/YYYY");
Printer.CurrentX = 6500
Printer.Print Format(rsADOTrnLogBP!SupplierInvoiceDate, "DD/MM/YYYY");
Printer.CurrentX = 8500
Printer.Print Format(rsADOTrnLogBP!Goodslinevalgbp + rsADOTrnLogBP!cranelinevalgbp + rsADOTrnLogBP!bandlinevagbp + rsADOTrnLogBP!haullinevalgbp, "£#,###0.00")
SupplierTotal = SupplierTotal + rsADOTrnLogBP!Goodslinevalgbp + rsADOTrnLogBP!cranelinevalgbp + rsADOTrnLogBP!bandlinevagbp + rsADOTrnLogBP!haullinevalgbp
BranchTotal = BranchTotal + rsADOTrnLogBP!Goodslinevalgbp + rsADOTrnLogBP!cranelinevalgbp + rsADOTrnLogBP!bandlinevagbp + rsADOTrnLogBP!haullinevalgbp
GrandTotal = GrandTotal + rsADOTrnLogBP!Goodslinevalgbp + rsADOTrnLogBP!cranelinevalgbp + rsADOTrnLogBP!bandlinevagbp + rsADOTrnLogBP!haullinevalgbp

NextRecordPlease:

rsADOTrnLogBP.Close

rsADOTrnLogSP.MoveNext
Loop

If Printer.CurrentY >= 15250 Then
Printer.NewPage
PageNo = PageNo + 1
Printer.CurrentY = 500
Printer.CurrentX = 500
Printer.FontBold = True
Printer.Print "Invoices Where The BP Is In A Different Month To The SP (Page " & PageNo & ")"
Printer.Print
Printer.Print
Printer.CurrentX = 500
Printer.Print "Invoice Number";
Printer.CurrentX = 2500
Printer.Print "Order Number";
Printer.CurrentX = 4500
Printer.Print "SP Invoice Date";
Printer.CurrentX = 6500
Printer.Print "BP Invoice Date";
Printer.CurrentX = 8500
Printer.Print "BP Value"
Printer.Print
Printer.FontBold = False
End If

If SupplierTotal <> 0 Then
Printer.FontBold = True
Printer.CurrentX = 8500
Printer.Print Format(SupplierTotal, "£#,###0.00")
Printer.FontBold = False
End If

If BranchTotal <> 0 Then
Printer.Print
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print UCase(Trim(rsBranch!branchname)) & " Total:"
Printer.CurrentX = 8500
Printer.Print Format(BranchTotal, "£#,###0.00")
Printer.FontBold = False
End If

If GrandTotal <> 0 Then
Printer.Print
Printer.Print
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print "GRAND Total:";
Printer.CurrentX = 8500
Printer.Print Format(GrandTotal, "£#,###0.00")
Printer.FontBold = False
End If

Printer.EndDoc

FinishItOffNicely:

rsADOTrnLogSP.Close

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub mnuEDI_Invoices_In_Click()

Call SelectPrinter
If PrintOK = False Then Exit Sub

gboolValidateOnly = False

' if you change IMPORT in next statement change the select statement in EDIHeaderPrint

Call EDIInvoiceCheck("IMPORT", "", "")

End Sub

Public Sub mnuEDIBALFOU0001_Click()

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "BALFOU0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "BALFOU0001"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIBAMGRO0001_Click()

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "BAMNUT0001"
gstrEDICustomerCode = "*"

'gstrEDIGroupCode = "*"
'gstrEDICustomerCode = "BAMNUT*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "BAMNUT"

frmEDIOut.Show vbModal
End Sub

Private Sub mnuEDIBELLWA0201_Click()

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "BELLWA0201"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "BELLWA0201"

frmEDIOut.Show vbModal

End Sub

Private Sub mnuEDIBEWLEY0001_Click()

'MsgBox "EDI DISABLED!" & Chr(10) & Chr(10) & "EDI for Bewley has been disabled as they have asked for PDF copies during the COVID-19 pandemic.", vbInformation, "Please note...."
'Exit Sub

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced
gstrEDIGroupCode = "BEWLEY0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "BEWLEY0001"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIBLOORJ0001_Click()
' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

' This also picks up MAXPLA0001

gstrEDIGroupCode = "BLOORJ0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "BLOORJ0001"

frmEDIOut.Show vbModal
End Sub

Public Sub mnuEDICALAGR0001_Click()
' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

' This also picks up MAXPLA0001

gstrEDIGroupCode = "CALAGR0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "CALAGR0001"

frmEDIOut.Show vbModal
End Sub
Private Sub mnuEDIMCLAUG0001_Click()
' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

' This also picks up MAXPLA0001

gstrEDIGroupCode = "MCLAUG0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "MCLAUG0001"

frmEDIOut.Show vbModal
End Sub

Public Sub mnuEDICAREYP0001_Click()

' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

' This also picks up MAXPLA0001

gstrEDIGroupCode = "CAREYP0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "CAREYP0001"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIDENBUR0001_Click()

' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "DENBUR0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "DENBUR0001"

frmEDIOut.Show vbModal

End Sub
Public Sub mnuEDISISKJO0001_Click()

' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "SISKJO0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "SISKJO0001"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIMURPHY0001_Click()

' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "MURPHY0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "MURPHY0001"

frmEDIOut.Show vbModal

End Sub
Public Sub mnuEDIGRANTS0001_Click()

' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "GRANTS0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "GRANTS0001"

frmEDIOut.Show vbModal

End Sub

Private Sub mnuEDIMORGAN0001_Click()

' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "MORGAN0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "MORGAN0001"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIGALLIF0001_Click()

' any customer added here must also be added to print_inv_routines.InvoicePrint to stop a paper invoice being produced

'THIS OPTION ALSO COVERS GALLIF0001, GALLIF0011, GALLIF0101
'THIS OPTION ALSO COVERS LINDEN0001, LINDEN0701
'THIS OPTION ALSO COVERS LINDEN1331, LINDEN0031, LINDEN0937
'THIS OPTION ALSO COVERS GRANGE0230
'THIS OPTION ALSO COVERS EVOLUT0001
'WESTBR0047
'REMOVED EXTRA MENU BUTTONS TO MAKE IT EASIER

'TUNGSTEN CEASED ON 21/05/2018
'gstrEDIGroupCode = "GALLIF0001"
'gstrEDICustomerCode = "*"
'gstrEDIVANCode = "TUNGSTEN"
'gstrEDISystemKey = "GALLIF0001"

'REPLACED BY TRADEX ON 21/05/2018
gstrEDIGroupCode = "GALLIF0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "GALLIF0001"

frmEDIOut.Show vbModal

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIGLADED0001_Click()

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "GLADED0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "COINS"
gstrEDISystemKey = "GLADED0001"

frmEDIOut.Show vbModal

End Sub

'Private Sub mnuEDIHIGGIN0001_Click()
'
'' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced
'
'gstrEDIGroupCode = "HIGGIN0001"
'gstrEDICustomerCode = "*"
'gstrEDIVANCode = "TRADEX"
'gstrEDISystemKey = "HIGGIN0001"
'
'frmEDIOut.Show vbModal
'
'End Sub

Public Sub mnuEDIHIGGIN0101_Click()

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "HIGGIN0101"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "HIGGIN0101"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIInboxAll_Click()

gboolShowAll = True
ShowEDIStockInbox = False

BPEDIInbox.Show vbModal

End Sub

Public Sub mnuEDIInboxTS_Click()

gboolShowAll = False
ShowEDIStockInbox = True

BPEDIInbox.Show vbModal

End Sub

Private Sub mnuEDIinPrintAndDelete_Click()
gstrProgName = "Print Invoices for manual input"

If MsgBox("Are you sure ?", vbYesNo + vbDefaultButton2, gstrProgName) = vbNo Then
    Exit Sub
End If

Screen.MousePointer = 11
DoEvents

' next call populates rstemp with a list of supplier/invoice numbers
' from dbo_EDI_in_lines

Call getEDIInvoices
If Not OK Then
    MsgBox "No invoices found", , gstrProgName
    GoTo prog_term
End If

With rsTemp
.MoveFirst
Do Until .EOF
    
    ' print each invoice
    
    ' get the proper invoice header into rsEDIInvoiceHead
    
    Call getEDIinHeader(!BuyersCodeForsupplier, !SuppliersInvoiceNumber)
    If Not OK Then
      MsgBox !SuppliersInvoiceNumber & " / " & !BuyersCodeForsupplier, , " Invoice not found"
      
      GoTo prog_term
    End If
    
    Call printEDIinvoice(!BuyersCodeForsupplier, !SuppliersInvoiceNumber, "MANUAL")
    
    ' now delete the invoice and lines
    
    Call EDIInvoiceDelete(!BuyersCodeForsupplier, !SuppliersInvoiceNumber)
    
    .MoveNext
Loop
End With

prog_term:
Screen.MousePointer = 1
DoEvents
Printer.EndDoc
End Sub

Public Sub mnuEDIINTEGR0401_Click()


gstrEDIGroupCode = "INTEGR0401"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "INTEGR0401"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIKEEPMO0001_Click()

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "KEEPMO0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "COINS"
gstrEDISystemKey = "KEEPMO0001"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIKIERGR0001_Click()

gstrEDIGroupCode = "KIERGR0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "KIERGR0001"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDILOVELL9999_Click()

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "LOVELL0601"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "COINS"
gstrEDISystemKey = "LOVELL0601"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIMCCART1801_Click()

gstrEDIGroupCode = "MCCART1801"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "MCCART1801"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIMORGAN1301_Click()


gstrEDIGroupCode = "MORGAN1301"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "MORGAN1301"

frmEDIOut.Show vbModal

End Sub

Private Sub mnuEDITradex_Click()

End Sub


Public Sub mnuEDINORTHM0001_Click()

gstrEDIGroupCode = "NORTHM0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "NORTHM0001"

frmEDIOut.Show vbModal

End Sub
Public Sub mnuEDITHOMAS0015_Click()

' any customer added here must also be added to print_inv_routines!InvoicePrint to stop a paper invoice being produced

gstrEDIGroupCode = "THOMAS0015"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "COINS"
gstrEDISystemKey = "THOMAS0015"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIview_Click()

gboolShowAll = False
ShowEDIStockInbox = False

BPEDIInbox.Show vbModal

End Sub

Public Sub mnuEDIVINCIC0001_Click()


gstrEDIGroupCode = "VINCIC0001"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "VINCIC0001"

frmEDIOut.Show vbModal

End Sub

Public Sub mnuEDIWILLMO0102_Click()


gstrEDIGroupCode = "WILLMO0102"
gstrEDICustomerCode = "*"
gstrEDIVANCode = "TRADEX"
gstrEDISystemKey = "WILLMO0102"

frmEDIOut.Show vbModal

End Sub

Private Sub mnuExit2_Click()

Unload Me

End
End Sub

Private Sub mnuFindOrderNumbers_Click()
Dim Invoice As String
Invoice = InputBox("Invoice number ?", "Find Order Numbers on  an invoice")
If Len(Invoice) = 0 Then Exit Sub

Call getSiDet(Invoice, "")
If Not OK Then
    MsgBox "No invoice found"
    Exit Sub
End If

With rsSiDet
gstrWork = !Orderno
MsgBox !Orderno, , "Invoice " & Invoice

Do Until .EOF
    If Trim(!Orderno) = Trim(gstrWork) Then
    Else
        gstrWork = !Orderno
        MsgBox !Orderno, , "Invoice " & Invoice
    End If
    .MoveNext
Loop
End With
End Sub

Private Sub mnuFindSupplierInfo_Click()

Dim strInvoice As String
Dim strSupplierInfo As String
Dim strAdviceNote As String

'Get invoice number
strInvoice = InputBox("Invoice number ?")

'Check for valid invoice number
If Len(Trim(strInvoice)) = 0 Then Exit Sub

'Get invoice info from trnlogsp
qsql = "SELECT * FROM dbo_trnlogsp WHERE tminvoiceno='" & Trim(strInvoice) & "'"

Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

'Checking for trnlogsp record
If rsTrnLogSP.EOF Or rsTrnLogSP.BOF Then
    MsgBox "Can't find SP invoice number " & Trim(strInvoice)
        
Else

    'Display invoice information
    strSupplierInfo = "Supplier: " & Trim(rsTrnLogSP!SupplierCodeAmended) & vbCrLf & vbCrLf & "Order Number: " & Trim(rsTrnLogSP!Orderno) & vbCrLf & vbCrLf & "Call Off Number: " & Trim(rsTrnLogSP!coff_no)

    'Get invoice info from trnlogbp
    qsql = "SELECT * FROM dbo_trnlogbp WHERE AdviceNote='" & Trim(rsTrnLogSP!AdviceNote) & "'"
    Set rsTrnLogBP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    
    'Checking for trnlogbp record
    If rsTrnLogBP.EOF Or rsTrnLogBP.BOF Then
    Else
        strSupplierInfo = strSupplierInfo & vbCrLf & vbCrLf & "Supplier Invoice Number: " & Trim(rsTrnLogBP!SupplierInvoiceNo) & vbCrLf & vbCrLf & "Advice Note Number: " & Trim(rsTrnLogBP!AdviceNote)
    End If

    
    'Display message box
    MsgBox strSupplierInfo
    
End If

End Sub

Public Sub mnuInsuranceExports_Click()

' produces a spreadsheet for all exports which have to be identified by customer code

' includes back-to-back and sales from stock

' function InsuranceExportRate sets the rates

Dim m3GrandTotal As Currency
Dim BPGrandTotal As Currency
Dim m3invoiceTotal As Currency
Dim BPInvoiceTotal As Currency
Dim BPInvoice As Currency

Dim boolStockFlag As Boolean
Dim curReportTotVal As Currency

Dim intcolumn As Integer
Dim strProductCode As String

curReportTotVal = 0

Column1 = 0
Column2 = Column1 + 1500
Column3 = Column2 + 1500
Column4 = Column3 + 1500
Column5 = Column4 + 1500
Column6 = Column5 + 2000
Column7 = Column6 + 1500


gstrWork = InputBox("List will start from 00.00 on ", "Please enter the start date", "1/4/2015")

If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteStartDate = CDate(gstrWork)

gstrWork = InputBox("List will end at midnight on ", "Please enter the end date", "31/3/2016")
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteEndDate = CDate(gstrWork)
Screen.MousePointer = 11

txtProgress.Visible = True
txtProgress = "Getting records"
Screen.MousePointer = 11
DoEvents

' get all trnlogbp records between the 2 dates

Call getTrnLogSPExportsDateRange(gdteStartDate, gdteEndDate, True)
If Not OK Then
    MsgBox "No sales found"
    Screen.MousePointer = 1
    DoEvents
    Exit Sub
End If

' make up the target path and filename

Call getSysKey("INSURPATH")
If Not OK Then Exit Sub

gstrSpreadSheetName = Trim(rsSysKeys!keyval) & "\InsuranceBrickExports.xls"

'debug.print gstrSpreadSheetName
gstrSpreadSheetName = Replace(gstrSpreadSheetName, "USER", DBUser)
'debug.print gstrSpreadSheetName

If CheckFileExists(gstrSpreadSheetName) Then Kill gstrSpreadSheetName

Set dbSpreadsheet = OpenDatabase(gstrSpreadSheetName, False, False, "Excel 8.0;HDR=NO;")
dbSpreadsheet.TableDefs.Refresh

' create the headings sheet as a new tabledef
gstrSheetName = "Sales"
Set gnewTableDef = dbSpreadsheet.CreateTableDef(gstrSheetName)

' Create the column Headings as fields in the tabledef
Set gNewField = gnewTableDef.CreateField("Date", dbDate)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Supplier", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("To Country", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Customer", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("TM Order", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Advice Note", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Product", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("INCO Term", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Value", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Rate", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Contingent", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Full", dbCurrency)
gnewTableDef.Fields.Append gNewField

' Add the new sheet to the spreadsheet
dbSpreadsheet.TableDefs.Append gnewTableDef

' now populate the rows of this sheet
Set rsTemp = dbSpreadsheet.OpenRecordset(gstrSheetName & "$")

With rsTrnLogSP

.MoveFirst

invoice_loop:

If .EOF Then GoTo prog_term

init_invoice:

m3invoiceTotal = 0
BPInvoiceTotal = 0
gstrAdviceNote = !AdviceNote
txtProgress = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
DoEvents

line_loop:

    If .EOF Then GoTo invoice_term
    If Trim(!AdviceNote) <> Trim(gstrAdviceNote) Then GoTo invoice_term
   
    
    gdteWork = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
    gstrSupplier = rsTrnLogSP!SupplierCodeAmended
    gstrCustomer = rsTrnLogSP!customercodeoriginal
    
    gstrCountry = rsTrnLogSP!country
    boolStockFlag = False
      
    strProductCode = !analysiscode
    
    gstrOrder = !Orderno
        
    ' get order header for incoterm
    'Call getOrderHeader(gstrOrder)
    'If Not OK Then
    '    MsgBox gstrOrder, , "Cannot find ordhead"
    '    Exit Sub
    'End If
    
    ' trnlogsp!shipmthd just has DELIVERED or COLLECTED
    
    gstrIncoTerm = Trim(!shipmthd)
    
    ' add into totals
    
    BPInvoiceTotal = BPInvoiceTotal + !BPTheoLineValGBP
    BPGrandTotal = BPGrandTotal + !BPTheoLineValGBP

    .MoveNext

GoTo line_loop:

invoice_term:

    If BPInvoiceTotal = 0 Then GoTo invoice_term_end

    rsTemp.AddNew
         
        rsTemp.Fields(0) = gdteWork
        rsTemp.Fields(1) = gstrSupplier
        rsTemp.Fields(2) = gstrCountry
        rsTemp.Fields(3) = gstrCustomer
        rsTemp.Fields(4) = gstrOrder
        rsTemp.Fields(5) = gstrAdviceNote
        rsTemp.Fields(6) = strProductCode
        rsTemp.Fields(7) = gstrIncoTerm
        rsTemp.Fields(8) = Format(BPInvoiceTotal, "0")
        gcurWork = Format(InsuranceExportRate(gstrCountry, gstrIncoTerm, boolStockFlag, intcolumn), ".0000")
        If gcurWork <> 0 Then rsTemp.Fields(9) = gcurWork
        
        ' Add 10% to all our costs to arrive at the insurance cost
        
        If intcolumn = 1 Then
            rsTemp.Fields(10) = Format(BPInvoiceTotal * 1.1 * gcurWork / 100, "#,###.00")
        End If
        If intcolumn = 2 Then
            rsTemp.Fields(11) = Format(BPInvoiceTotal * 1.1 * gcurWork / 100, "#,###.00")
        End If
        
    rsTemp.Update
    
invoice_term_end:
    
GoTo invoice_loop:

End With ' rstrnlogsp records

prog_term:

dbSpreadsheet.Close
MsgBox gstrSpreadSheetName, , "Created OK"
Screen.MousePointer = 1
txtProgress.Visible = False
DoEvents
End Sub

Public Sub mnuInsuranceHaulierSpreadsheet_Click()

' produces a spreadsheet for all sales whre D_or_E = E and goods were DELIVERED
' so we are the owners of the goods whilst in transit

' includes back-to-back and sales from stock

' function InsuranceBackToBackRate sets the rates

' basis of valuation is our invoice price to customer

Dim m3GrandTotal As Currency
Dim BPGrandTotal As Currency
Dim m3invoiceTotal As Currency
Dim BPInvoiceTotal As Currency
Dim BPInvoice As Currency
Dim Column7Total As Currency
Dim Column8Total As Currency
Dim Column9Total As Currency
Dim Column10Total As Currency
Dim column11Total As Currency
'Dim boolOurGoods As Boolean
Dim curReportTotVal As Currency

Dim intcolumn As Integer

gboolShowAll = False
If MsgBox("Include Detail lines ?", vbYesNo + 256, "Haulier Spreadsheet") = vbYes Then gboolShowAll = True

curReportTotVal = 0
Column7Total = 0
Column8Total = 0
Column9Total = 0
Column10Total = 0
column11Total = 0




Call getSysKey("INSURSTART")
If Not OK Then Exit Sub
gstrWork = InputBox("List will start from 00.00 on ", "Please enter the start date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteStartDate = CDate(gstrWork)

Call getSysKey("INSUREND")
If Not OK Then Exit Sub
gstrWork = InputBox("List will end at 23:59 on ", "Please enter the end date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteEndDate = CDate(gstrWork)
Screen.MousePointer = 11

gboolFullyInsureUKHauliers = True

txtProgress.Visible = True
txtProgress = "Getting records"
Screen.MousePointer = 11
DoEvents

' get all trnlogsp records between the 2 dates

Call getTrnLogSPHaulierDateRange("*", gdteStartDate, gdteEndDate, True, 2)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If

' make up the target path and filename
Call getSysKey("INSURPATH")
If Not OK Then Exit Sub

gstrSpreadSheetName = Trim(rsSysKeys!keyval) & "\InsuranceBrickHaulier.xls"

'debug.print gstrSpreadSheetName
gstrSpreadSheetName = Replace(gstrSpreadSheetName, "USER", DBUser)
'debug.print gstrSpreadSheetName



'TESTING
'If DBUser = "SEJ" Then
'gdteStartDate = "01/04/2020"
'gdteEndDate = "31/12/2020"
'gstrSpreadSheetName = "C:\Users\SEJ\Desktop\Insurance2020\InsuranceBrickHaulier.xls"
'End If



If CheckFileExists(gstrSpreadSheetName) Then
    Kill gstrSpreadSheetName
End If

Set dbSpreadsheet = OpenDatabase(gstrSpreadSheetName, False, False, "Excel 8.0;HDR=NO;")
dbSpreadsheet.TableDefs.Refresh

' create the headings sheet as a new tabledef
gstrSheetName = "BrickHaulierDeliveries"
Set gnewTableDef = dbSpreadsheet.CreateTableDef(gstrSheetName)

' Create the column Headings as fields in the tabledef
Set gNewField = gnewTableDef.CreateField("Date", dbDate)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Supplier", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("OriginCountry", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("D or E", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("TM Order", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Advice Note", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("INCO Term", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Shipment", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Contingent Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Full Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Imported Shipment", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Imported Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField

' Add the new sheet to the spreadsheet
dbSpreadsheet.TableDefs.Append gnewTableDef

' now populate the rows of this sheet
Set rsTemp = dbSpreadsheet.OpenRecordset(gstrSheetName & "$")

With rsTrnLogSP

.MoveFirst

invoice_loop:

If .EOF Then GoTo prog_term

init_invoice:

m3invoiceTotal = 0
BPInvoiceTotal = 0
gstrAdviceNote = !AdviceNote
txtProgress = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
DoEvents

line_loop:

    If .EOF Then GoTo invoice_term
    If Trim(!AdviceNote) <> Trim(gstrAdviceNote) Then GoTo invoice_term
   
    
    gdteWork = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
    gstrSupplier = rsTrnLogSP!SupplierCodeAmended
    gstrCustomer = rsTrnLogSP!DorE
    
    ' country is country of origin
    
    gstrCountry = rsTrnLogSP!OriginCountry
    
   
       
    gstrOrder = !Orderno
        
    ' get order header for incoterm
    'Call getOrderHeader(gstrOrder)
    'If Not OK Then
    '    MsgBox gstrOrder, , "Cannot find ordhead"
    '    Exit Sub
    'End If
    
    ' trnlogsp!shipmthd just has DELIVERED or COLLECTED
    
    gstrIncoTerm = Trim(!shipmthd)
    
    ' add into totals
    
    BPInvoiceTotal = BPInvoiceTotal + !SPLineValGBP
    BPGrandTotal = BPGrandTotal + !SPLineValGBP

    .MoveNext

GoTo line_loop:

invoice_term:

    If BPInvoiceTotal = 0 Then GoTo invoice_term_end
    
    

    rsTemp.AddNew
         
        rsTemp.Fields(0) = gdteWork
        rsTemp.Fields(1) = gstrSupplier
        rsTemp.Fields(2) = gstrCountry
        rsTemp.Fields(3) = gstrCustomer
        rsTemp.Fields(4) = gstrOrder
        rsTemp.Fields(5) = gstrAdviceNote
        rsTemp.Fields(6) = gstrIncoTerm
        gboolUKOrigin = setUKOriginFlag(gstrCountry)
        
        If intcolumn = 0 Then intcolumn = 1
        If gboolUKOrigin Then
            rsTemp.Fields(7) = Format(BPInvoiceTotal, "0")
            Column7Total = Column7Total + BPInvoiceTotal
            ' get rate for contingent insurance
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, False, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            rsTemp.Fields(8) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            Column8Total = Column8Total + rsTemp.Fields(8)
            ' get rate for full insurance
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, True, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            rsTemp.Fields(9) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            Column9Total = Column9Total + rsTemp.Fields(9)
        Else
            rsTemp.Fields(10) = Format(BPInvoiceTotal, "0")
            Column10Total = Column10Total + BPInvoiceTotal
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, True, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            
            Debug.Print gstrAdviceNote
            
            rsTemp.Fields(11) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            column11Total = column11Total + rsTemp.Fields(11)
            
        End If
        
    If Not gboolShowAll Then GoTo invoice_term_end
        
    rsTemp.Update
    
invoice_term_end:
    
GoTo invoice_loop:

End With ' rstrnlogsp records

prog_term:

rsTemp.AddNew
rsTemp.Update

rsTemp.AddNew

rsTemp.Fields(1) = "TOTAL Line 1800"
rsTemp.Fields(7) = Format(Column7Total, dp0)
rsTemp.Fields(8) = Column8Total
rsTemp.Fields(9) = Column9Total
rsTemp.Update
rsTemp.AddNew
rsTemp.Fields(1) = "TOTAL Line 4300"
rsTemp.Fields(10) = Format(Column10Total, dp0)
rsTemp.Fields(11) = column11Total

rsTemp.Update



dbSpreadsheet.Close
MsgBox "Delivered by Hauliers  " & Format((Column7Total + Column10Total), £dp0) & " - created OK ", , gstrSpreadSheetName
Screen.MousePointer = 1
txtProgress.Visible = False
DoEvents
End Sub
Public Sub mnuInsuranceCollectedSpreadsheet_Click()

' produces a spreadsheet for all sales that are not made by WORKS transport and are not COLLECTED from a WORKS

' so we are the owners of the goods whilst in transit

' includes back-to-back and sales from stock

' function InsuranceBackToBackRate sets the rates

' basis of valuation is our invoice price to customer

' we don't own the goods until they are signed for on site so no need to insure

' however we p4roduce

Dim m3GrandTotal As Currency
Dim BPGrandTotal As Currency
Dim m3invoiceTotal As Currency
Dim BPInvoiceTotal As Currency
Dim BPInvoice As Currency
Dim Column7Total As Currency
Dim Column8Total As Currency
Dim Column9Total As Currency
Dim Column10Total As Currency
Dim column11Total As Currency

Dim curReportTotVal As Currency

Dim intcolumn As Integer

curReportTotVal = 0
Column7Total = 0
Column8Total = 0
Column9Total = 0
Column10Total = 0
column11Total = 0

gboolShowAll = False
If MsgBox("Include Detail lines ?", vbYesNo + 256, "Collected Spreadsheet") = vbYes Then gboolShowAll = True



Call getSysKey("INSURSTART")
If Not OK Then Exit Sub
gstrWork = InputBox("List will start from 00.00 on ", "Please enter the start date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteStartDate = CDate(gstrWork)

Call getSysKey("INSUREND")
If Not OK Then Exit Sub
gstrWork = InputBox("List will end at 23:59 on ", "Please enter the end date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteEndDate = CDate(gstrWork)
Screen.MousePointer = 11

txtProgress.Visible = True
txtProgress = "Getting records"
Screen.MousePointer = 11
DoEvents

' get all "COLLECTED" trnlogsp records between the 2 dates

Call getTrnLogSPHaulierDateRange("*", gdteStartDate, gdteEndDate, True, 3)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If



' make up the target path and filename
Call getSysKey("INSURPATH")
If Not OK Then Exit Sub

gstrSpreadSheetName = Trim(rsSysKeys!keyval) & "\InsuranceBrickCollected.xls"

'debug.print gstrSpreadSheetName
gstrSpreadSheetName = Replace(gstrSpreadSheetName, "USER", DBUser)
'debug.print gstrSpreadSheetName



'TESTING
'If DBUser = "SEJ" Then
'gdteStartDate = "01/04/2020"
'gdteEndDate = "31/12/2020"
'gstrSpreadSheetName = "C:\Users\SEJ\Desktop\Insurance2020\InsuranceBrickCollected.xls"
'End If



If CheckFileExists(gstrSpreadSheetName) Then
    Kill gstrSpreadSheetName
End If

Set dbSpreadsheet = OpenDatabase(gstrSpreadSheetName, False, False, "Excel 8.0;HDR=NO;")
dbSpreadsheet.TableDefs.Refresh

' create the headings sheet as a new tabledef
gstrSheetName = "BricksCollected"
Set gnewTableDef = dbSpreadsheet.CreateTableDef(gstrSheetName)

' Create the column Headings as fields in the tabledef
Set gNewField = gnewTableDef.CreateField("Date", dbDate)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Supplier", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("OriginCountry", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("D or E", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("TM Order", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Advice Note", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("INCO Term", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Shipment", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Contingent Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Full Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Imported Shipment", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Imported Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField


' Add the new sheet to the spreadsheet
dbSpreadsheet.TableDefs.Append gnewTableDef

' now populate the rows of this sheet
Set rsTemp = dbSpreadsheet.OpenRecordset(gstrSheetName & "$")


With rsTrnLogSP

.MoveFirst

invoice_loop:

If .EOF Then GoTo prog_term

init_invoice:

m3invoiceTotal = 0
BPInvoiceTotal = 0
gstrAdviceNote = !AdviceNote
txtProgress = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
DoEvents

line_loop:

    If .EOF Then GoTo invoice_term
    If Trim(!AdviceNote) <> Trim(gstrAdviceNote) Then GoTo invoice_term
   
    
    gdteWork = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
    gstrSupplier = rsTrnLogSP!SupplierCodeAmended
    gstrCustomer = rsTrnLogSP!CustomerCodeAmended
    
    ' country is country of origin
    
    gstrCountry = rsTrnLogSP!OriginCountry
    
       
    gstrOrder = !Orderno
        
    ' get order header for incoterm
    'Call getOrderHeader(gstrOrder)
    'If Not OK Then
    '    MsgBox gstrOrder, , "Cannot find ordhead"
    '    Exit Sub
    'End If
    
    ' trnlogsp!shipmthd just has DELIVERED or COLLECTED
    
    gstrIncoTerm = Trim(!shipmthd)
    
    ' add into totals
    
    BPInvoiceTotal = BPInvoiceTotal + !SPLineValGBP
    BPGrandTotal = BPGrandTotal + !SPLineValGBP
    
next_record:
    .MoveNext

GoTo line_loop



invoice_term:

    If BPInvoiceTotal = 0 Then GoTo invoice_term_end
    
    

    rsTemp.AddNew
         
        rsTemp.Fields(0) = gdteWork
        rsTemp.Fields(1) = gstrSupplier
        rsTemp.Fields(2) = gstrCountry
        rsTemp.Fields(3) = gstrCustomer
        rsTemp.Fields(4) = gstrOrder
        rsTemp.Fields(5) = gstrAdviceNote
        rsTemp.Fields(6) = gstrIncoTerm
        gboolUKOrigin = setUKOriginFlag(gstrCountry)
        
        If intcolumn = 0 Then intcolumn = 1
        If gboolUKOrigin Then
            rsTemp.Fields(7) = Format(BPInvoiceTotal, "0")
            Column7Total = Column7Total + BPInvoiceTotal
            ' get rate for contingent insurance
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, False, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            rsTemp.Fields(8) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            Column8Total = Column8Total + rsTemp.Fields(8)
            ' get rate for full insurance
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, True, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            rsTemp.Fields(9) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            Column9Total = Column9Total + rsTemp.Fields(9)
        Else
            rsTemp.Fields(10) = Format(BPInvoiceTotal, "0")
            Column10Total = Column10Total + BPInvoiceTotal
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, True, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            
            rsTemp.Fields(11) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            column11Total = column11Total + rsTemp.Fields(11)
            
        End If
        
    If Not gboolShowAll Then GoTo invoice_term_end
        
    rsTemp.Update
    
invoice_term_end:
GoTo invoice_loop:

End With ' rstrnlogsp records
prog_term:

rsTemp.AddNew
' blank line
rsTemp.Update

rsTemp.AddNew
rsTemp.Fields(1) = "TOTAL Line 1600"
rsTemp.Fields(7) = Format(Column7Total, £dp0)

rsTemp.Update


dbSpreadsheet.Close
MsgBox "|Collected  " & Format((Column7Total + Column10Total), £dp0) & " - created OK ", , gstrSpreadSheetName
Screen.MousePointer = 1
txtProgress.Visible = False
DoEvents
End Sub
Public Sub mnuInsuranceWorksSpreadsheet_Click()

' produces a spreadsheet for all sales where DorE = "D"


' includes back-to-back and sales from stock

' function InsuranceBackToBackRate sets the rates

' basis of valuation is our invoice price to customer wqhich includes haulage charged by manufacturer

Dim m3GrandTotal As Currency
Dim BPGrandTotal As Currency
Dim m3invoiceTotal As Currency
Dim BPInvoiceTotal As Currency
Dim BPInvoice As Currency
Dim Column7Total As Currency
Dim Column8Total As Currency
Dim Column9Total As Currency
Dim Column10Total As Currency
Dim column11Total As Currency
Dim boolStockFlag As Boolean
Dim curReportTotVal As Currency

Dim intcolumn As Integer

curReportTotVal = 0

gboolShowAll = False
If MsgBox("Include Detail lines ?", vbYesNo + 256, "Haulier Spreadsheet") = vbYes Then gboolShowAll = True

curReportTotVal = 0
Column7Total = 0
Column8Total = 0
Column9Total = 0
Column10Total = 0
column11Total = 0

Call getSysKey("INSURSTART")
If Not OK Then Exit Sub
gstrWork = InputBox("List will start from 00.00 on ", "Please enter the start date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteStartDate = CDate(gstrWork)
Call getSysKey("INSUREND")
If Not OK Then Exit Sub
gstrWork = InputBox("List will end at 23:59 on ", "Please enter the end date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteEndDate = CDate(gstrWork)
Screen.MousePointer = 11

txtProgress.Visible = True
txtProgress = "Getting records"
Screen.MousePointer = 11
DoEvents

' get all trnlogsp records between the 2 dates

Call getTrnLogSPHaulierDateRange("*", gdteStartDate, gdteEndDate, True, 1)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If

' make up the target path and filename
Call getSysKey("INSURPATH")
If Not OK Then Exit Sub

gstrSpreadSheetName = Trim(rsSysKeys!keyval) & "\InsuranceBrickWorks.xls"

'debug.print gstrSpreadSheetName
gstrSpreadSheetName = Replace(gstrSpreadSheetName, "USER", DBUser)
'debug.print gstrSpreadSheetName



'TESTING
'If DBUser = "SEJ" Then
'gdteStartDate = "01/04/2020"
'gdteEndDate = "31/12/2020"
'gstrSpreadSheetName = "C:\Users\SEJ\Desktop\Insurance2020\InsuranceBrickWorks.xls"
'End If



If CheckFileExists(gstrSpreadSheetName) Then
    Kill gstrSpreadSheetName
End If

Set dbSpreadsheet = OpenDatabase(gstrSpreadSheetName, False, False, "Excel 8.0;HDR=NO;")
dbSpreadsheet.TableDefs.Refresh

' create the headings sheet as a new tabledef
gstrSheetName = "BrickWorksDeliveries"
Set gnewTableDef = dbSpreadsheet.CreateTableDef(gstrSheetName)

' Create the column Headings as fields in the tabledef
Set gNewField = gnewTableDef.CreateField("Date", dbDate)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Supplier", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("OriginCountry", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Customer", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("TM Order", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Advice Note", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("INCO Term", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Value", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Contingent Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("UK Full Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Imported Value", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Imported Premium", dbCurrency)
gnewTableDef.Fields.Append gNewField

' Add the new sheet to the spreadsheet
dbSpreadsheet.TableDefs.Append gnewTableDef

' now populate the rows of this sheet
Set rsTemp = dbSpreadsheet.OpenRecordset(gstrSheetName & "$")

With rsTrnLogSP

.MoveFirst

invoice_loop:

If .EOF Then GoTo prog_term

init_invoice:

m3invoiceTotal = 0
BPInvoiceTotal = 0
gstrAdviceNote = !AdviceNote
txtProgress = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
DoEvents

line_loop:

    If .EOF Then GoTo invoice_term
    If Trim(!AdviceNote) <> Trim(gstrAdviceNote) Then GoTo invoice_term
   
    
    gdteWork = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
    gstrSupplier = rsTrnLogSP!SupplierCodeAmended
    gstrCustomer = rsTrnLogSP!CustomerCodeAmended
    
    ' country is country of origin
    
    gstrCountry = rsTrnLogSP!OriginCountry
    boolStockFlag = False
    
       
    gstrOrder = !Orderno
        
    ' get order header for incoterm
    'Call getOrderHeader(gstrOrder)
    'If Not OK Then
    '    MsgBox gstrOrder, , "Cannot find ordhead"
    '    Exit Sub
    'End If
    
    ' trnlogsp!shipmthd just has DELIVERED or COLLECTED
    
    gstrIncoTerm = Trim(!shipmthd)
    
    ' add into totals
    
    BPInvoiceTotal = BPInvoiceTotal + !SPLineValGBP
    BPGrandTotal = BPGrandTotal + !SPLineValGBP

    .MoveNext

GoTo line_loop:

invoice_term:

    If BPInvoiceTotal = 0 Then GoTo invoice_term_end

    rsTemp.AddNew
         
        rsTemp.Fields(0) = gdteWork
        rsTemp.Fields(1) = gstrSupplier
        rsTemp.Fields(2) = gstrCountry
        rsTemp.Fields(3) = gstrCustomer
        rsTemp.Fields(4) = gstrOrder
        rsTemp.Fields(5) = gstrAdviceNote
        rsTemp.Fields(6) = gstrIncoTerm
        gboolUKOrigin = setUKOriginFlag(gstrCountry)
        If gboolUKOrigin Then
            rsTemp.Fields(7) = Format(BPInvoiceTotal, "0")
            Column7Total = Column7Total + BPInvoiceTotal
            ' get rate for contingent insurance
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, False, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            rsTemp.Fields(8) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            Column8Total = Column8Total + rsTemp.Fields(8)
            ' get rate for full insurance
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, True, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            'rsTemp.Fields(9) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            'Column9Total = Column9Total + rsTemp.Fields(9)
        Else
            rsTemp.Fields(10) = Format(BPInvoiceTotal, "0")
            Column10Total = Column10Total + BPInvoiceTotal
            gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, True, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
            
            rsTemp.Fields(11) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
            column11Total = column11Total + rsTemp.Fields(11)
            
        End If
        
    If Not gboolShowAll Then GoTo invoice_term_end
    rsTemp.Update
    
invoice_term_end:
    
GoTo invoice_loop:

End With ' rstrnlogsp records

prog_term:

rsTemp.AddNew
rsTemp.Fields(1) = "TOTAL Line 1100"
rsTemp.Fields(7) = Format(Column7Total, dp0)
rsTemp.Fields(8) = Format(Column8Total, dp0)


rsTemp.Update

rsTemp.AddNew
rsTemp.Fields(1) = "TOTAL Line 4100"

rsTemp.Fields(10) = Format(Column10Total, dp0)
rsTemp.Fields(11) = Format(column11Total, dp0)

rsTemp.Update


'MsgBox "SP value " & Format(BPGrandTotal, "0,000"), , "Works lines"

' now get WORKS, COLLECTED and Haulage lines to reconcile Total Turnover

Call getTrnLogSPDateRange("*", gdteStartDate, gdteEndDate, True)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If


rsTrnLogSP.MoveFirst

'MsgBox "SP value # check" & Format(rsTrnLogSP!totalsp, "0,000"), , "All  SP lines"

dbSpreadsheet.Close
MsgBox "Delivered by Works  " & Format((Column7Total + Column10Total), £dp0) & " - created OK ", , gstrSpreadSheetName
Screen.MousePointer = 1
txtProgress.Visible = False
DoEvents
End Sub
Public Sub mnuInsuranceTotals_Click()
' produces a spreadsheet for all sales
' includes back-to-back and sales from stock
' function InsuranceBackToBackRate sets the rates

' basis of valuation is our invoice price to customer

Dim m3GrandTotal As Currency
Dim BPGrandTotal As Currency
Dim m3invoiceTotal As Currency
Dim BPInvoiceTotal As Currency
Dim BPInvoice As Currency

Dim boolStockFlag As Boolean
Dim curReportTotVal As Currency

Dim intcolumn As Integer

curReportTotVal = 0

Column1 = 0
Column2 = Column1 + 1500
Column3 = Column2 + 1500
Column4 = Column3 + 1500
Column5 = Column4 + 1500
Column6 = Column5 + 2000
Column7 = Column6 + 1500

Call getSysKey("INSURSTART")
If Not OK Then Exit Sub
gstrWork = InputBox("List will start from 00.00 on ", "Please enter the start date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteStartDate = CDate(gstrWork)

Call getSysKey("INSUREND")
If Not OK Then Exit Sub
gstrWork = InputBox("List will end at 23:59 on ", "Please enter the end date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteEndDate = CDate(gstrWork)


txtProgress.Visible = True
txtProgress = "Getting records"
Screen.MousePointer = 11
DoEvents

' get all trnlogsp records between the 2 dates including haulage and credit notes etc
' obviously we dont have to insure haulage but this enables a reconciliation to anual accounts

Call getTrnLogSPTotalsDateRange("*", gdteStartDate, gdteEndDate, True)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If
MsgBox Format(rsTrnLogSP!totalsp, "0,000"), , "Total sales including Goodsmoved = true"

GoTo prog_end

' get all trnlogsp records between the 2 dates including haulage EXCLUDING credit notes etc
' obviously we dont have to insure haulage but this enables a reconciliation to anual accounts

Call getTrnLogSPTotalsDateRange("*", gdteStartDate, gdteEndDate, False)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If
MsgBox Format(rsTrnLogSP!totalsp, "0,000"), , "Total sales including Goodsmoved = false"

' now get only the WORKS and COLLECTED lines where we have no liability for insurance

Call getTrnLogSPWorksDateRange("*", gdteStartDate, gdteEndDate, True)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If
MsgBox Format(rsTrnLogSP!totalsp, "0,000"), , "SP value of Works & Collected and Works Haulage lines"

prog_end:
Screen.MousePointer = 1
txtProgress.Visible = False
DoEvents
End Sub

Private Sub mnuInsuranceYardDeliveriespreadsheet_Click()
' produces a spreadsheet for all sales that are not made by WORKS transport and are not COLLECTED from a WORKS

' so we are the owners of the goods whilst in transit

' includes back-to-back and sales from stock

' function InsuranceBackToBackRate sets the rates

' basis of valuation is our invoice price to customer

Dim m3GrandTotal As Currency
Dim BPGrandTotal As Currency
Dim m3invoiceTotal As Currency
Dim BPInvoiceTotal As Currency
Dim BPInvoice As Currency

Dim boolStockFlag As Boolean
Dim curReportTotVal As Currency

Dim intcolumn As Integer

curReportTotVal = 0

Column1 = 0
Column2 = Column1 + 1500
Column3 = Column2 + 1500
Column4 = Column3 + 1500
Column5 = Column4 + 1500
Column6 = Column5 + 2000
Column7 = Column6 + 1500

Call getSysKey("INSURSTART")
If Not OK Then Exit Sub
gstrWork = InputBox("List will start from 00.00 on ", "Please enter the start date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteStartDate = CDate(gstrWork)

Call getSysKey("INSUREND")
If Not OK Then Exit Sub
gstrWork = InputBox("List will end at 23:59 on ", "Please enter the end date", Trim(rsSysKeys!keyval))
If Not IsDate(gstrWork) Then
  MsgBox "Not a valid date"
  Exit Sub
End If
gdteEndDate = CDate(gstrWork)
Screen.MousePointer = 11

txtProgress.Visible = True
txtProgress = "Getting records"
Screen.MousePointer = 11
DoEvents

' get all "COLLECTED" trnlogsp records between the 2 dates into rstrnLogSP

Call getTrnLogSPHaulierDateRange("*", gdteStartDate, gdteEndDate, True, 3)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If

' make up the target path and filename
Call getSysKey("INSURPATH")
If Not OK Then Exit Sub

gstrSpreadSheetName = Trim(rsSysKeys!keyval) & "InsuranceYardDeliveries.xls"

'debug.print gstrSpreadSheetName
gstrSpreadSheetName = Replace(gstrSpreadSheetName, "USER", DBUser)
'debug.print gstrSpreadSheetName

If CheckFileExists(gstrSpreadSheetName) Then
    Kill gstrSpreadSheetName
End If

Set dbSpreadsheet = OpenDatabase(gstrSpreadSheetName, False, False, "Excel 8.0;HDR=NO;")
dbSpreadsheet.TableDefs.Refresh

' create the headings sheet as a new tabledef
gstrSheetName = "Sales"
Set gnewTableDef = dbSpreadsheet.CreateTableDef(gstrSheetName)

' Create the column Headings as fields in the tabledef
Set gNewField = gnewTableDef.CreateField("Date", dbDate)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Supplier", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("OriginCountry", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Customer", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("TM Order", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Advice Note", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("INCO Term", dbText)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Delivered by SC yard", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Collected", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Rate", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Contingent", dbCurrency)
gnewTableDef.Fields.Append gNewField
Set gNewField = gnewTableDef.CreateField("Full", dbCurrency)
gnewTableDef.Fields.Append gNewField

' Add the new sheet to the spreadsheet
dbSpreadsheet.TableDefs.Append gnewTableDef

' now populate the rows of this sheet
Set rsTemp = dbSpreadsheet.OpenRecordset(gstrSheetName & "$")

With rsTrnLogSP

.MoveFirst

invoice_loop:

If .EOF Then GoTo prog_term

init_invoice:

m3invoiceTotal = 0
BPInvoiceTotal = 0
gstrAdviceNote = !AdviceNote
txtProgress = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
DoEvents

line_loop:

    If .EOF Then GoTo invoice_term
    If Trim(!AdviceNote) <> Trim(gstrAdviceNote) Then GoTo invoice_term
   
    
    gdteWork = Format(rsTrnLogSP!TMInvoiceDate, "dd/mm/yyyy")
    gstrSupplier = rsTrnLogSP!SupplierCodeAmended
    gstrCustomer = rsTrnLogSP!CustomerCodeAmended
    
    ' country is country of origin
    
    gstrCountry = rsTrnLogSP!OriginCountry
    
    boolStockFlag = False
    
       
    gstrOrder = !Orderno
        
    ' get order header for incoterm
    'Call getOrderHeader(gstrOrder)
    'If Not OK Then
    '    MsgBox gstrOrder, , "Cannot find ordhead"
    '    Exit Sub
    'End If
    
    ' trnlogsp!shipmthd just has DELIVERED or COLLECTED
    
    gstrIncoTerm = Trim(!shipmthd)
    
    ' restrict to our stock  deliveries only
    
    If Not DeliveredByOurYard(gstrSupplier, !shipmthd) Then GoTo next_record
    
       
    boolStockFlag = True
    ' add into totals
    
    BPInvoiceTotal = BPInvoiceTotal + !SPLineValGBP
    BPGrandTotal = BPGrandTotal + !SPLineValGBP
next_record:
    .MoveNext

GoTo line_loop:

invoice_term:

    If BPInvoiceTotal = 0 Then GoTo invoice_term_end

    rsTemp.AddNew
         
        rsTemp.Fields(0) = gdteWork
        rsTemp.Fields(1) = gstrSupplier
        rsTemp.Fields(2) = gstrCountry
        rsTemp.Fields(3) = gstrCustomer
        rsTemp.Fields(4) = gstrOrder
        rsTemp.Fields(5) = gstrAdviceNote
        rsTemp.Fields(6) = gstrIncoTerm
        gcurWork = Format(InsuranceBackToBackRate(gstrCountry, gstrIncoTerm, boolStockFlag, intcolumn, gstrSupplier, gstrAdviceNote), ".0000")
        If intcolumn = 1 Then
            rsTemp.Fields(7) = Format(BPInvoiceTotal, "0")
        Else
            rsTemp.Fields(8) = Format(BPInvoiceTotal, "0")
        End If
        If gcurWork <> 0 Then rsTemp.Fields(9) = gcurWork
        If intcolumn = 1 Then
            rsTemp.Fields(10) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
        End If
        If intcolumn = 2 Then
            rsTemp.Fields(11) = Format(BPInvoiceTotal * gcurWork / 100, "#,###.00")
        End If
        
    rsTemp.Update
    
invoice_term_end:
    
GoTo invoice_loop:

End With ' rstrnlogsp records

prog_term:

MsgBox " SP Value" & Format(BPGrandTotal, "0,000"), , "Yard Deliveries"

' now get WORKS, COLLECTED and Haulage lines in 1 total line to reconcile Total Turnover using these dates

Call getTrnLogSPWorksDateRange("*", gdteStartDate, gdteEndDate, True)
If Not OK Then
    MsgBox "No sales found"
    Exit Sub
End If


rsTrnLogSP.MoveFirst

MsgBox "SP value # check" & Format(rsTrnLogSP!totalsp, "0,000"), , "All Works and Collected lines"

dbSpreadsheet.Close
MsgBox gstrSpreadSheetName, , "Created OK"
Screen.MousePointer = 1
txtProgress.Visible = False
DoEvents
End Sub

Private Sub mnuJohnNolanInvoices_Click()

'Print all invoices including tiles and sundries

Dim storQuarterNo As Integer
Dim monthLicenceTilesQty As Currency
Dim monthAllTilesQty As Currency
Dim monthTileAccrual As Currency
Dim monthSP As Currency
Dim monthIncome As Currency
Dim lcurAccrual As Currency

eggTimer

gdteStartDate = InputBox("Please enter the START date:", "Start Date", Date)
gdteEndDate = InputBox("Please enter the END date:", "End Date", Date)

Call getTrnlogSPsDateOrder("*", "JXN", gdteStartDate, gdteEndDate)
If Not OK Then
MsgBox "Cant find any Corium Invoices"
Exit Sub
End If

If Not printwanted(vbPRORLandscape) Then Exit Sub

courier (8)
Printer.Print "John Nolan report for invoices and credits produced up to " & Format(gdteEndDate, gconstDDMMYYYY)
Printer.Print
Printer.Print "Invoices are included in this report if specifier was 'JXN' at time invoice produced"
Printer.Print

Column1 = 500
Column2 = Column1 + 1500
Column3 = Column2 + 1500
Column4 = Column3 + 1500
Column5 = Column4 + 1500
Column6 = Column5 + 1500
Column7 = Column6 + 1500
column8 = Column7 + 1500
Column9 = column8 + 1500
Column10 = Column9 + 1500
Column11 = Column10 + 1500

Printer.CurrentX = Column2
Printer.Print "TM Invoice";
Printer.CurrentX = Column3
Printer.Print "TM Order";
Printer.CurrentX = Column4
Printer.Print "Supplier";
Printer.CurrentX = Column5
Printer.Print "Product";
Printer.CurrentX = Column6
Printer.Print "Tile m2";
Printer.CurrentX = Column7
Printer.Print "£ Licence";
Printer.CurrentX = column8
Printer.Print "£ SP";
Printer.CurrentX = Column9
Printer.Print "£ BP incl ";
Printer.CurrentX = Column10
Printer.Print "£ Sett Disc";
Printer.CurrentX = Column11
Printer.Print "£ Nett";
Printer.Print
Printer.CurrentX = Column7
Printer.Print " Accrued";
Printer.CurrentX = Column9
Printer.Print "  accrual ";
Printer.CurrentX = Column11
Printer.Print "£ Income";
Printer.Print
Printer.Print

With rsTrnlogSPs
month_loop:
    If .EOF Then GoTo proc_end
    storQuarterNo = CInt(Format(!TMInvoiceDate, "yyyy") & Format(!TMInvoiceDate, "q"))
    monthLicenceTilesQty = 0
    monthAllTilesQty = 0
    monthTileAccrual = 0
    monthSP = 0
    monthIncome = 0

record_loop:
    If .EOF Then GoTo month_end
    If YYYYQ(!TMInvoiceDate) <> storQuarterNo Then GoTo month_end
    Printer.CurrentX = Column1
    Printer.Print Format(!TMInvoiceDate, "dd/mm/yy");
    Printer.CurrentX = Column2
    
    Printer.Print !TMInvoiceNo;
    Printer.CurrentX = Column3
    Printer.Print Trim(!Orderno) & "/" & !Line;
    Printer.CurrentX = Column4
    Printer.Print !SupplierCodeAmended;
    Printer.CurrentX = Column5
    Printer.Print rsTrnlogSPs("AnalysisCode");
    
    lcurAccrual = 0
    
    If Trim(rsTrnlogSPs("AnalysisCode")) = "LCTILES" Then
    Printer.CurrentX = Column6
    Printer.Print rsTrnlogSPs!qty;
    monthAllTilesQty = monthAllTilesQty + rsTrnlogSPs!qty
    End If
    'Recovery
    Call getAgentLineByTMInvoice(!TMInvoiceNo, !seqno)
        If OK Then
        Printer.Print " @ £" & rsAgentScheduleLines!AgentGBP;
        Printer.CurrentX = Column7
        lcurAccrual = rsAgentScheduleLines!AgentLineValGBP
        Printer.Print lcurAccrual;
        monthLicenceTilesQty = monthLicenceTilesQty + rsTrnlogSPs!qty
        monthTileAccrual = monthTileAccrual + lcurAccrual
        Else
            Printer.Print " No Licence";
        End If
    'End If
    
    Printer.CurrentX = column8
    Printer.Print !SPLineValGBP;
    Printer.CurrentX = Column9
    Printer.Print !BPTheoLineValGBP;
    Printer.CurrentX = Column10
    Printer.Print Format(!SPDiscValGBP, "0.00");
    Printer.CurrentX = Column11
    gcurWork = !SPLineValGBP - !BPTheoLineValGBP - !SPDiscValGBP
    Printer.Print gcurWork;
    Printer.Print
    
    monthSP = monthSP + !SPLineValGBP
    monthIncome = monthIncome + gcurWork
    
    .MoveNext
    GoTo record_loop
month_end:
    ' print monthly totals
    Printer.Print
    Printer.CurrentX = Column2
    Printer.Print TMQuarter(storQuarterNo) & " totals";
    Printer.CurrentX = Column6
    Printer.Print monthLicenceTilesQty;
    Printer.CurrentX = Column7
    Printer.Print Format(monthTileAccrual, £dp0);
    Printer.CurrentX = column8
    Printer.Print Format(monthSP, £dp0);
    Printer.CurrentX = Column9
    'Printer.Print monthSP;
    Printer.CurrentX = Column10
    'Printer.Print monthSP;
    Printer.CurrentX = Column11
    Printer.Print Format(monthIncome, £dp0);
    Printer.Print
    Printer.CurrentX = Column6
    Printer.Print monthAllTilesQty
    Printer.Print
    GoTo month_loop
    
End With
proc_end:
' grand totals here
Printer.EndDoc
Arrow

End Sub

Private Sub mnuJohnNolanOrders_Click()

'This report list orders with specifier set to "JXN"
'It also looks for all invoice lines for each order and checks that they too have specifier set to JXN

Call getSOPHeaders("JXN")
If Not OK Then
MsgBox "REPORT ERROR!" & Chr(10) & Chr(10) & "Can't find any John Nolan orders", vbCritical, "Please note...."
Exit Sub
End If

If Not printwanted(vbPRORPortrait) Then Exit Sub

Printer.Print "John Nolan report for orders with specifier = 'JXN'"
Printer.Print

Screen.MousePointer = 11
DoEvents

Column1 = 500
Column2 = Column1 + 1500
Column3 = Column2 + 1500
Column4 = Column3 + 1500
Column5 = Column4 + 1500
Column6 = Column5 + 2000
Column7 = Column6 + 1500


With rsSOPHeaders
    Do Until .EOF
        Printer.CurrentX = Column1
        Printer.Print !Orderno;
    
        'Are there any invoices for this order ?
        Call getTrnlogSPsDateOrder(!Orderno, "*", CDate(gconst1900), CDate(gconst1900))
        If OK Then
        'Invoices found
        'Does each invoice have specifier set to SYH ?
            With rsTrnlogSPs
                .MoveFirst
                Do Until .EOF
                    If IsNull(!TMSpecifier) Or Trim(!TMSpecifier) <> "JXN" Then Printer.Print " " & !TMInvoiceNo & " Invoice specifier not JXN";
                    .MoveNext
                Loop
            End With
        End If
    Printer.Print
    DoEvents
    .MoveNext
    Loop
End With

Printer.EndDoc
DoEvents

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub mnuManRet_Click()

frmManagersReturn.Show vbModal

End Sub

Private Sub mnuMasterlink_Click()

On Error GoTo error_handler

Dim outputFile As String

' last changed 23/6/06 for Windows AtlasMX layout instead of old DOS version

outputFile = "\\Main\Programs\Atlas\TM Invoice\invoice.csv"
'outputFile = "C:\invoice.csv"
'outputFile = "\\Main\Programs\Edilink\invoice.csv"
'outputFile = "\\Tm01581\Edilink\invoice.csv"
'MsgBox Error(52)

Dim TLR_LVLT As Currency
Dim TLR_QYDT As Currency
Dim TLR_VLDT As Currency
Dim TLR_SURT As Currency
Dim TLR_EVLT As Currency
Dim TLR_SEDT As Currency
Dim TLR_ASDT As Currency
Dim TLR_TVAT As Currency
Dim TLR_TPSE As Currency
Dim TLR_TPSI As Currency


' check that the output file doesnt already exist
' it will be deleted by Masterlink software after a successful transmission

If Dir(outputFile) <> "" Then
  MsgBox "There is a file of invoices waiting to be transmitted", vbCritical, "Program cannot start"
  Exit Sub
End If

FRED:

' Populate rsSiHead with unprinted invoices for this customer

' Invoices with a zero value are ignored. May have been entered just
' to get a haulage BP thru etc

Screen.MousePointer = 11
DoEvents

qsql = "SELECT * FROM dbo_sihead INNER JOIN RM00101 on dbo_sihead.customer=RM00101.CUSTNMBR WHERE ("
qsql = qsql & " CUSTOMER LIKE 'JEWSON*'"
' if you add to these look at field 4 in HDR record
qsql = qsql & " OR CUSTOMER LIKE 'ARCHIB*'"
qsql = qsql & " OR CUSTOMER LIKE 'UNITED*')"
qsql = qsql & " AND BANKNAME = 'EDI'"
'qsql = qsql & " AND TMINVOICENO = '4291521'"
qsql = qsql & " AND PRINTED = 0"
qsql = qsql & " AND val(GROSSVALUE) <> 0"
qsql = qsql & " ORDER BY tminvoiceno"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
If rsSiHead.EOF Or rsSiHead.BOF Then
    MsgBox "There are no invoices to send", vbOKOnly, "Masterlink EDI Customers"
    Screen.MousePointer = 1
    Exit Sub
End If

rsSiHead.MoveLast
rsSiHead.MoveFirst

' 10/12/2004 - display invoices in drop-down
lstInvoice.Top = 360
lstInvoice.Left = 120
lstInvoice.Height = 5880
lstInvoice.Width = 4092
DoEvents

lstInvoice.Visible = True
lstInvoice.Clear
Do Until rsSiHead.EOF
    Call getInvoiceDetailLines(rsSiHead!TMInvoiceNo) ' normally only one
    If Not OK Then
        MsgBox "Please ask IT to investigate", , "Invoice with no lines " & rsSiHead!TMInvoiceNo
        Exit Sub
    End If
    rsSiDet.MoveFirst
    'Do Until rsSiDet.EOF
    '    workText = rsSiHead!TMInvoiceNo
    '    workText = workText & "    " & Trim(rsSiDet!BuyersOrder)
    '    lstInvoice.AddItem workText
    '    rsSiDet.MoveNext
    'Loop
    gstrWork = Trim(rsSiHead!TMInvoiceNo) & " " & Trim(rsSiHead!TMInvoiceDate)
    lstInvoice.AddItem gstrWork
next_header:
    rsSiHead.MoveNext
Loop

rsSiHead.MoveFirst
andy:
If MsgBox("Continue ?", vbOKCancel, rsSiHead.RecordCount & " Masterlink invoices") = vbCancel Then
  lstInvoice.Visible = False
  Screen.MousePointer = 1
  Exit Sub
End If
lstInvoice.Visible = False

' open the output file

Open outputFile For Output As #1

' now process every invoice

Do While Not rsSiHead.EOF

    '   get all detail lines for this invoice

    Call getInvoiceDetailLines(rsSiHead!TMInvoiceNo)
    If Not OK Then
        MsgBox "There are no lines on invoice '" & rsSiHead!TMInvoiceNo & "'. Printing aborted", vbOKOnly, "Printing problem"
        GoTo next_invoice
    End If
    rsSiDet.MoveLast
    rsSiDet.MoveFirst
    
    ' we have a good invoice so off we go
    
    TLR_LVLT = 0
    TLR_QYDT = 0
    TLR_VLDT = 0
    TLR_SURT = 0
    TLR_EVLT = 0
    TLR_SEDT = 0
    TLR_ASDT = 0
    TLR_TVAT = 0
    TLR_TPSE = 0
    TLR_TPSI = 0
    
    ' get the customer record for name etc
    
    Call getCustomer(rsSiHead!customer)
    If Not OK Then
      MsgBox "Cannot find customer address " & rsSiHead!customer, , "Invoice " & rsSiHead!TMInvoiceNo
      Exit Sub
    End If
    
    ' some info has to be taken from the first detail line - logically incorrect !
    
    ' get the order header for customer order number, date etc
    
    Call getOrderHeader(rsSiDet!Orderno)
    If Not OK Then
        MsgBox "Cannot find order " & rsSiDet!Orderno, , "Invoice " & rsSiHead!TMInvoiceNo
        Exit Sub
    End If
    
    ' is site address a Dynamics address or taken from Call-Off Header ?
    
    Call get_coffHeader(rsSiDet!branch, rsSiDet!coff_no)
    If OK Then
      With rsCoffHeader
        If Trim(!DelAddrCode) = gconstFROMHEADER Then
            gstrSite1 = llun(!site1)
            gstrSite2 = llun(!site2)
            gstrSite3 = llun(!site3)
            gstrSite4 = llun(!site4)
            gstrSite5 = llun(!site5)
            gstrSitePostCode = llun(!sitepostcode)
        Else
            gstrSite1 = rsCustomer!custname
            ' get the delivery address
            Call get_custAddress(!cust_code, !DelAddrCode)
            If Not OK Then
                MsgBox "Cannot find address for customer '" & Trim(!cust_code) & "' address code '" + Trim(!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Invoice " & rsSiHead!TMInvoiceNo
                Exit Sub
            End If
        End If
      End With
    Else
        ' no call-off header found so use order header instead
        If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
        ' order header has already been read
        ' global site variables are still correct
        Else
        ' get a real Dynamics delivery address into rscustaddr
            Call get_custAddress(Trim(rsSiHead!customer), Trim(rsSiHead!customer))
            If Not OK Then
                MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Invoice " & rsSiHead!TMInvoiceNo
                Exit Sub
            End If
        End If
    End If
    
    Write #1, "HDR",
    Write #1, ,
    Write #1, ,
    ' For Jewsons leave next field empty
    ' For Unimer this needs to be the Unimer location code for the builders merchant
    '   and the site could be another site if we have delivered direct to their customer
    Select Case Left(rsSiHead!customer, 6)
        Case "UNITED"
            Write #1, Trim(rsSiHead!invaddrcode),
        Case "JEWSON", "ARCHIB"
            Write #1, Trim(rsSiHead!customer),
        Case Else
            Write #1, ,
    End Select
    Write #1, Trim(rsCustomer!custname),
    
    ' 6
    Write #1, ,
    Write #1, ,
    Write #1, "Taylor Maxwell & Co Ltd", ' column H
    Write #1, ,                                             ' column I
    ' For Jewsons next field is branch number
    ' For others leave empty                                column J
    Select Case Left(rsSiHead!customer, 6)
        Case "UNITED"
            Write #1, ,
        Case "JEWSON", "ARCHIB"
            If Len(Trim(rsSopHeadeR!buyers_order)) = 9 Then
                Write #1, Left(Trim(rsSopHeadeR!buyers_order), 3),
            Else
                Write #1, Left(Trim(rsSopHeadeR!buyers_order), 4),
            End If
        Case Else
            Write #1, ,
    End Select
    
    ' 11
    Write #1, rsSiHead!DelAddrCode,                         'column K
    Write #1, Trim(gstrSite1),
    Write #1, Trim(gstrSite2),
    Write #1, Trim(gstrSite3),
    Write #1, Trim(gstrSite4),
    ' 16
    Write #1, Trim(gstrSite5),                              ' column P
    Write #1, Left(Trim(gstrSitePostCode), 8),
    Write #1, Trim(rsSiHead!TMInvoiceNo),
    Write #1, Format(rsSiHead!TMInvoiceDate, "dd-mm-yy"),
    Write #1, Format(Now, "dd-mm-yy"),
    ' 21
    Write #1, Format(Now, "hh:mm"),                         ' Column U
    Write #1, ,
    Write #1, Trim(rsSopHeadeR!buyers_order),               ' field 23 column W
    Write #1, Format(rsSopHeadeR!date_order, "dd-mm-yy"),
    Write #1, Trim(rsSiDet!Orderno),
    ' 26
    Write #1, Format(rsSopHeadeR!CreatdDt, "dd-mm-yy"),
    Write #1, Trim(rsSiHead!AdviceNote),
    Write #1, Format(rsSiHead!DeliveryDate, "dd-mm-yy"),
    Write #1, Trim(rsSiHead!AdviceNote),
    Write #1, Format(rsSiHead!DeliveryDate, "dd-mm-yy"),
    ' 31
    Write #1, Trim(rsCustomer!PYMTRMID),
    Write #1, Format(paymentdate(rsCustomer!PYMTRMID, rsSiHead!TMInvoiceDate), "dd-mm-yy"),
    Write #1, Val(rsSiHead!DiscPerc),
    Write #1, DateDiff("d", rsSiHead!TMInvoiceDate, paymentdate(rsCustomer!PYMTRMID, rsSiHead!TMInvoiceDate)),
    Write #1, Val(rsSiHead!DiscPerc)
    
    
    
    
    
    Do While Not rsSiDet.EOF
    
        ' get the order line for order qty, uofm etc
        
        ' Call get_sopline(rsSiDet!orderno, rsSiDet!Line)
        'If Not OK Then
        '  MsgBox rsSiDet!orderno & "/" & rsSiDet!Line, , "Cannot find order line"
        '  Exit Sub
        'End If
        
' write the invoice detail lines - ILD
        
        Write #1, "ILD",
        Write #1, ,
        Write #1, ,
        Write #1, ,
        If rsSiDet!qty - Int(rsSiDet!qty) = 0 Then
           Write #1, Int(rsSiDet!qty),
        Else
           Write #1, rsSiDet!qty,
        End If
        ' 6 unit of ordering
        
        ' not available on the order
        ' 7 Unit of Measure changed 23/3/07
        Select Case Trim(UCase(rsSiDet!Per))
        Case "SQM"
            Write #1, "1",
            Write #1, "M2",
        Case Else
            Write #1, "no",
            Write #1, ,
        End Select
        Write #1, Left(llun(Trim(rsSiDet!Desc1)), 40),
        Write #1, Left(llun(Trim(rsSiDet!Desc2)), 40),
        Write #1, Val(rsSiDet!SPGBP),
        ' 11
        Write #1, Val(rsSiDet!SPLineValGBP),
        'THE BELOW WAS MANUALLY CHANGED BY SEJ ON 12/01/2009.
        'ATLAS MX ONLY ACCEPTS VAT CODES ALREADY EXISTING, THIS MAPPING ALLOWS OUR INVOICES TO PROCEED AT 15%.
        'ATLAS MX MAPS 'UKOUTPUT17.5' TO THERE CODE 'S' WHICH IS SET TO THE CURRENT VAT RATE.
        Write #1, "UKOUTPUT17.5", 'Trim(rsSiHead!TXDTLID),
        Write #1, Val(rsSiHead!TxDtlPerc),
        Write #1, Val(rsSiDet!SPGBP),
        Write #1, 0,
        Write #1, 0
        
        Dim lineVatgbp As Currency
        lineVatgbp = CCur(Format((Val(rsSiDet!SPLineValGBP) - Val(rsSiDet!SPDiscValGBP)) * (rsSiHead!TxDtlPerc / 100), "#########0.00"))
           
        ' add into invoice accumulators
        TLR_LVLT = TLR_LVLT + rsSiDet!SPLineValGBP
        'TLR_QYDT = TLR_QYDT + 0 ' no qty discount
        'TLR_VLDT = TLR_VLDT + 0 ' no value discount
        'TLR_SURT = tlr_surt + 0 ' no surcharge
        TLR_EVLT = TLR_EVLT + rsSiDet!SPLineValGBP
        TLR_SEDT = TLR_SEDT + rsSiDet!SPDiscValGBP
        TLR_ASDT = TLR_EVLT - TLR_SEDT
        TLR_TVAT = TLR_TVAT + lineVatgbp
        TLR_TPSE = TLR_EVLT + TLR_TVAT
        TLR_TPSI = TLR_TPSE - TLR_SEDT
 
next_invoice_line:
        rsSiDet.MoveNext
    Loop
    
' write the VAT records for this invoice - we will only have one

        Write #1, "STL",
        'THE BELOW WAS MANUALLY CHANGED BY SEJ ON 12/01/2009.
        'ATLAS MX ONLY ACCEPTS VAT CODES ALREADY EXISTING, THIS MAPPING ALLOWS OUR INVOICES TO PROCEED AT 15%.
        'ATLAS MX MAPS 'UKOUTPUT17.5' TO THERE CODE 'S' WHICH IS SET TO THE CURRENT VAT RATE.
        Write #1, "UKOUTPUT17.5", 'Trim(rsSiHead!TXDTLID),
        Write #1, Val(rsSiHead!TxDtlPerc),
        Write #1, TLR_LVLT,
        Write #1, 0,
        ' 6
        Write #1, 0,
        Write #1, 0,
        Write #1, TLR_LVLT,
        Write #1, TLR_SEDT,
        Write #1, TLR_LVLT - TLR_SEDT,
        ' 11
        Write #1, TLR_TVAT,
        Write #1, TLR_LVLT + TLR_TVAT,
        Write #1, TLR_LVLT + TLR_TVAT - TLR_SEDT
    
    
' write the invoice trailer
    
        Write #1, "TLR",
        Write #1, TLR_LVLT,
        Write #1, TLR_QYDT,
        Write #1, TLR_VLDT,
        Write #1, TLR_SURT,
        Write #1, TLR_EVLT,
        Write #1, TLR_SEDT,
        Write #1, TLR_ASDT,
        Write #1, TLR_TVAT,
        Write #1, TLR_TPSE,
        Write #1, TLR_TPSI
        
next_invoice:
    rsSiHead.MoveNext
Loop

' now write the batch trailer

' now close the output file
Close #1

' set the printed flag in sihead

'QSQL = "UPDATE dbo_sihead SET PRINTED = 1"
'QSQL = QSQL & " WHERE CUSTOMER LIKE '" & "JEWSON*" & "'"
'QSQL = QSQL & " AND PRINTED = 0"
'dbCM.Execute QSQL, dbSeeChanges '+ dbSQLPassThrough

' this saves testing for specific customers again
rsSiHead.MoveFirst
Do While Not rsSiHead.EOF
  rsSiHead.Edit
  rsSiHead!printed = 1
  rsSiHead.Update
  rsSiHead.MoveNext
Loop

prog_term:

MsgBox rsSiHead.RecordCount & " invoices", , "Masterlink invoice batch created OK"
Screen.MousePointer = 1

Exit Sub

error_handler:

If ERR = 52 Then
    MsgBox "User cannot see file " & outputFile, , "Program aborting"
    Exit Sub
End If
  
MsgBox Error(ERR), , "Error " & ERR

End Sub







Private Sub mnuEnterBPInvoice_Click()
BPCalledFromSP = False
BPInvMain.Show vbModal
End Sub

Private Sub mnuEnterDebitNote_Click()
bpDebitScreenCalled = False
BPDBCalled = False
DebitFromSvc = False
    
BPDebitMain.Show vbModal
End Sub

Private Sub mnuEnterDebitNoteOrder_Click()
bpDebitScreenCalled = False
BPDBCalled = False
DebitFromSvc = False
    
BPDebitOrdMain.Show vbModal
End Sub

Private Sub mnuEnterSPCredit_Click()
SPCreditMain.Show vbModal
End Sub

Private Sub mnuEnterSPOrderCredit_Click()
SPCreditOrdMain.Show vbModal
End Sub

Private Sub mnuExit_Click()
Unload Me
End
End Sub

Private Sub mnuExtraDiscDebitNote_Click()
'NEXT LINE ADDED BY MJB TO SET THE VALUE OF THE VARIABLE TO TRUE SO THAT THE FEATURE IS AGAIN
'AVAILABLE - 09/02/2000
EDOK = True
If EDOK = False Then
    MsgBox "Cannot access, please update your Link and Temp databases", vbOKOnly, "New feature"
    Exit Sub
End If

BPDebitDiscountMain.Show vbModal
End Sub

Private Sub mnuFFBPCR_Click()
BPFreeCRMain.Show vbModal
End Sub

Private Sub mnuFFBPInv_Click()
BPFreeInvMain.Show vbModal
End Sub

Private Sub mnuFFSSPC_Click()
SPFreeCreditMain.Show vbModal
End Sub


Private Sub mnuFindABatch_Click()
mnuFindMeAnInvoiceBatch_Click
End Sub

Private Sub mnuFindMeACreditNoteBatch_Click()
Dim inv As String
inv = InputBox("Enter our Credit Note number")
inv = UCase(Trim(inv))
If Left(inv, 2) <> "CR" Then inv = "CR" & inv
qsql = "SELECT * FROM dbo_spcrhead WHERE tminvoiceno='" & Trim(inv) & "'"

Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
    MsgBox inv, vbOKOnly, "Credit Note doesnt exist"
    Exit Sub
End If

rsSiHead.MoveFirst
MsgBox rsSiHead!spbatchno, , "Batch is"
Set rsSiHead = Nothing
End Sub

Private Sub mnuFindMeAnInvoiceBatch_Click()
Dim inv As String
inv = InputBox("Enter an invoice number")
inv = Trim(inv)
qsql = "SELECT * FROM dbo_sihead WHERE tminvoiceno='" & inv & "'"

Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
    MsgBox inv, vbOKOnly, "Invoice doesnt exist"
    Exit Sub
End If

rsSiHead.MoveFirst
MsgBox rsSiHead!spbatchno, , "Batch is"
Set rsSiHead = Nothing

End Sub

Private Sub mnufred_Click()
mnuFindMeACreditNoteBatch_Click
End Sub

Private Sub mnuInvoiceSummary_Click()

SPInvSumm.Show vbModal

End Sub

Private Sub mnuInvReprint_Click()
Dim print_another As Boolean
Dim Invoice As String

print_another = True

' Can only print copies thru here
is_CopyInvoice = True

start:
Invoice = InputBox("Invoice number ?", "Print an invoice")
If Len(Invoice) = 0 Then Exit Sub

'Call SelectPrinter

'Is this an ordinary invoice ?
qsql = "SELECT * FROM dbo_sihead WHERE tminvoiceno='" & Trim(Invoice) & "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
Else
    Call InvoicePrint(Trim(rsSiHead!TMInvoiceNo), 1, print_another)
    DoEvents
    Printer.EndDoc
    GoTo start
End If

' is it a freeform invoice ?
qsql = "SELECT * FROM dbo_spffinv WHERE tminvoiceno='" + Trim(Invoice) + "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
Else
  SPFFInvoicePrint (Trim(rsSiHead!TMInvoiceNo))
  DoEvents
  Printer.EndDoc
  GoTo start
End If

MsgBox Invoice, vbOKOnly, "No invoice exists with number"
GoTo start

End Sub

Private Sub mnulogin_Click()
gboolCancelled = False
Login.Show vbModal
If gboolCancelled = False Then
    BranchSelect.Show vbModal
End If
End Sub

Private Sub mnuMissingEmailAddresses_Click()

Dim rsEmailAddresses As ADODB.Recordset
Dim intGoodAddresses As Integer
Dim intBadAddresses As Integer
Dim intWhichDate As Integer
Dim intWhichEmail As Integer

intGoodAddresses = 0
intBadAddresses = 0

gstrWork = InputBox("Enter 2 for Invoices, 3 for Statements", "Choose which missing email addresses you want", 3)
If Not IsNumeric(gstrWork) Then GoTo invalid_entry
intWhichEmail = CInt(gstrWork)
Select Case intWhichEmail
Case 2
    
    GoTo wanted
Case 3
    
    GoTo wanted
Case Else
End Select

invalid_entry:
    MsgBox "Invalid number " & gstrWork, , "Choose number"
    Exit Sub

wanted:

gstrWork = InputBox("Enter 1 for Payment 2 for Invoices, 3 for statements", "Choose which date to print", 3)
If Not IsNumeric(gstrWork) Then GoTo invalid_entry
intWhichDate = CInt(gstrWork)
If intWhichDate > 4 Or intWhichDate < 1 Then
    MsgBox "Must be 1,2 or 3", , "Date to print"
    Exit Sub
End If



    If Not printwanted(vbPRORPortrait) Then Exit Sub
    eggTimer

    courier (8)
    Printer.Print gstrBranchName & " active Accounts with no email address for ";
    Select Case intWhichEmail
      Case 2
        Printer.Print "Invoices";
        
      Case 3
        Printer.Print "Statements";
      Case Else
    End Select
    
    Printer.Print " showing last ";
    Select Case intWhichDate
        Case 1
            Printer.Print "payment";
        Case 2
            Printer.Print "invoice";
        Case 3
            Printer.Print "statement";
        End Select
    Printer.Print " date"
    Printer.Print

' process all customer accounts

With rsAllCustomers
    .MoveFirst
    Do Until .EOF
    
        If Trim(!salsterr) <> Trim(gstrBranchNumber) Then GoTo next_customer
        If Trim(!CUSTCLAS) = "MC" Then GoTo next_customer ' Main Contractor
        If Trim(!CUSTCLAS) = "PBD" Then GoTo next_customer
        If Trim(!CUSTCLAS) = "BD" Then GoTo next_customer
    
        ' does this customer have an email record in RM00106
        
        Set rsEmailAddresses = New ADODB.Recordset
        Set rsEmailAddresses.ActiveConnection = TMBConnection
        rsEmailAddresses.CursorLocation = adUseClient
        qsql = "SELECT * from RM00106 "
        qsql = qsql & " WHERE RM00106.Email_Type = " & intWhichEmail
        qsql = qsql & " AND CUSTNMBR = '" & !CUSTNMBR & "'"
        'qsql = qsql & " AND RM00106.Email_Recipient LIKE '%@%'"
        qsql = qsql & " ORDER BY CUSTNMBR ASC"
        rsEmailAddresses.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        
        If rsEmailAddresses.BOF And rsEmailAddresses.EOF Then
            ' no email record so we want to print this customer
        Else
            ' a record exists but what does it contain ?
            If InStr(1, rsEmailAddresses!Email_Recipient, "@") Then
                ' its an email address Ok
                intGoodAddresses = intGoodAddresses + 1
                GoTo customer_end
            End If
            'If Trim(rsEmailAddresses!Email_recipient) = "NO" Then
            '    GoTo print_it
            'End If
            'GoTo customer_end
        End If
        
print_it:
        intBadAddresses = intBadAddresses + 1
                
        ' 07/01/2015 Get last date of interest from RM00103 record
        
        gdteWork = LastRM00103Date(!CUSTNMBR, intWhichDate)
        If gdteWork = CDate("31/12/1900") Then
            MsgBox !CUSTNMBR, , "Cant find RM00103"
            Exit Sub
        End If
        
        Printer.Print !CUSTNMBR & " " & !custname;
         
        Printer.Print " " & Format(gdteWork, gconstDDMMYY);
        If rsEmailAddresses.BOF And rsEmailAddresses.EOF Then
        Else
            Printer.Print "   " & Trim(rsEmailAddresses!Email_Recipient);
        End If
        Printer.Print
        
customer_end:
        rsEmailAddresses.Close
next_customer:
    .MoveNext
    Loop
End With

Printer.Print
Printer.Print intGoodAddresses & " email addresses found"
Printer.Print intBadAddresses & " without email address " & 100 * Format(intBadAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"

Screen.MousePointer = 1
DoEvents
MsgBox "Report completed", , "Missing emails"
Printer.EndDoc

End Sub

Private Sub mnuMissingInvoiceEmailAddresses_Click()

Dim rsEmailAddresses As ADODB.Recordset

Dim intGoodAddresses As Integer
Dim intBadAddresses As Integer
Dim intBlankAddresses As Integer
Dim intEDIAddresses As Integer
Dim intDateAddresses As Integer

Dim BranchGoodAddr As Integer
Dim BranchBadAddr As Integer
Dim BranchBlankAddr As Integer
Dim BranchEDIAddr As Integer
Dim BranchDateAddr As Integer

Dim intWhichDate As Integer
Dim intWhichEmail As Integer
Dim dteLastTransaction As Date
Dim StoreBranch As String

intGoodAddresses = 0
intBadAddresses = 0
intBlankAddresses = 0
intEDIAddresses = 0
intDateAddresses = 0
DoEvents

gstrWork = InputBox("First date of month as 01/mm/yyyy", "Enter last transaction date", "01/" & Month(Date) & "/" & Year(Date) - 1)
If Not IsDate(gstrWork) Then
    MsgBox "Not a valid date", , "Statement Date " & gstrWork
    Exit Sub
End If
dteLastTransaction = CDate(gstrWork)
DoEvents

Call getCustomersWithABalance(dteLastTransaction)
If Not OK Then
    MsgBox "Cant find any customers", , "Transactions since" & dteLastTransaction
    Arrow
    Exit Sub
End If

If Not printwanted(vbPRORPortrait) Then Exit Sub
    
Screen.MousePointer = 11
DoEvents

Helvetica (10)
Printer.CurrentY = 500
Printer.CurrentX = 500
Printer.Print "Taylor Maxwell & Co Ltd"
Printer.CurrentX = 500
Printer.Print "Active Accounts With No Email Address For Invoices Produced Since " & dteLastTransaction
Printer.Print
Printer.Print
    
' process all customers statements on chosen date

StoreBranch = ""

With rsRM00103
    .MoveFirst
    Do Until .EOF
        If Trim(llun(rsRM00103!salsterr)) <> StoreBranch Then
            If Printer.CurrentY >= 16000 Then
            Printer.NewPage
            Printer.CurrentY = 500
            DoEvents
            End If
        Printer.FontBold = True
            If StoreBranch <> "" Then
            'Printer.Print
            Printer.CurrentX = 500
            Printer.Print BranchGoodAddr & " emails";
            Printer.CurrentX = 2500
            Printer.Print 100 * Format(BranchGoodAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            Printer.CurrentX = 500
            Printer.Print BranchEDIAddr & " EDI";
            Printer.CurrentX = 2500
            Printer.Print 100 * Format(BranchEDIAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            Printer.CurrentX = 500
            Printer.Print BranchDateAddr & " rejections";
            Printer.CurrentX = 2500
            Printer.Print 100 * Format(BranchDateAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            Printer.CurrentX = 500
            Printer.Print BranchBlankAddr & " empties";
            Printer.CurrentX = 2500
            Printer.Print 100 * Format(BranchBlankAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            'Printer.CurrentX = 500
            'Printer.Print BranchBadAddr & " without email address " & 100 * Format(BranchBadAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            Printer.Print
            Printer.Print
            DoEvents
            End If
        Printer.CurrentX = 500
        Printer.Print GetBranchName(Trim(llun(rsRM00103!salsterr)))
        StoreBranch = Trim(llun(rsRM00103!salsterr))
        BranchGoodAddr = 0
        BranchBadAddr = 0
        BranchBlankAddr = 0
        BranchEDIAddr = 0
        BranchDateAddr = 0
        Printer.FontBold = False
        DoEvents
        End If
    
        If Trim(!CUSTCLAS) = "MC" Then GoTo next_customer ' Main Contractor
        If Trim(!CUSTCLAS) = "PBD" Then GoTo next_customer
        If Trim(!CUSTCLAS) = "BD" Then GoTo next_customer
    
        ' does this customer have an email record in RM00106
        Set rsEmailAddresses = New ADODB.Recordset
        Set rsEmailAddresses.ActiveConnection = TMBConnection
        rsEmailAddresses.CursorLocation = adUseClient
        qsql = "SELECT * from RM00106 "
        qsql = qsql & " WHERE RM00106.Email_Type = 2"
        qsql = qsql & " AND CUSTNMBR = '" & Trim(!CUSTNMBR) & "'"
        qsql = qsql & " ORDER BY CUSTNMBR ASC"
        rsEmailAddresses.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        DoEvents
        
        If rsEmailAddresses.BOF And rsEmailAddresses.EOF Then
        'No email address so don't print
        'Blank
        intBlankAddresses = intBlankAddresses + 1
        BranchBlankAddr = BranchBlankAddr + 1
        Else
            If UCase(Trim(llun(!BANKNAME))) = "EDI" Then
            'EDI customer so don't print
            intBadAddresses = intBadAddresses + 1
            BranchBadAddr = BranchBadAddr + 1
            intEDIAddresses = intEDIAddresses + 1
            BranchEDIAddr = BranchEDIAddr + 1
            GoTo customer_end
            Else
                If InStr(1, rsEmailAddresses!Email_Recipient, "@") Then
                'Email address exists so don't print
                intGoodAddresses = intGoodAddresses + 1
                BranchGoodAddr = BranchGoodAddr + 1
                GoTo customer_end
                Else
                    If Trim(llun(rsEmailAddresses!Email_Recipient)) = "" Then
                    'Blank
                    intBlankAddresses = intBlankAddresses + 1
                    BranchBlankAddr = BranchBlankAddr + 1
                    Else
                        If Trim(llun(rsEmailAddresses!Email_Recipient)) <> "" Then
                        'Something else
                        intDateAddresses = intDateAddresses + 1
                        BranchDateAddr = BranchDateAddr + 1
                        End If
                    End If
                End If
            End If
        End If
        DoEvents
        
print_it:
        intBadAddresses = intBadAddresses + 1
        BranchBadAddr = BranchBadAddr + 1
        DoEvents
        
        If Printer.CurrentY >= 16000 Then
        Printer.NewPage
        Printer.CurrentY = 500
        DoEvents
        End If
        
        If rsEmailAddresses.BOF And rsEmailAddresses.EOF Then
        Printer.CurrentX = 500
        Printer.Print !CUSTNMBR;
        Printer.CurrentX = 2500
        Printer.Print !custname
        DoEvents
        Else
            Printer.CurrentX = 500
            Printer.Print !CUSTNMBR;
            Printer.CurrentX = 2500
            Printer.Print !custname;
            Printer.CurrentX = 6000
            Printer.Print llun(rsEmailAddresses!Email_Recipient)
            DoEvents
        End If
        
customer_end:

        rsEmailAddresses.Close
next_customer:

    .MoveNext
    Loop

If Printer.CurrentY >= 16000 Then
Printer.NewPage
Printer.CurrentY = 500
DoEvents
End If

'DON'T FORGET THE LAST BRANCH
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print BranchGoodAddr & " emails";
Printer.CurrentX = 2500
Printer.Print 100 * Format(BranchGoodAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print BranchEDIAddr & " EDI";
Printer.CurrentX = 2500
Printer.Print 100 * Format(BranchEDIAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print BranchDateAddr & " rejections";
Printer.CurrentX = 2500
Printer.Print 100 * Format(BranchDateAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print BranchBlankAddr & " empties";
Printer.CurrentX = 2500
Printer.Print 100 * Format(BranchBlankAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
'Printer.CurrentX = 500
'Printer.Print BranchBadAddr & " without email address " & 100 * Format(BranchBadAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
Printer.Print
Printer.Print
End With
Printer.CurrentX = 500
Printer.Print intGoodAddresses & " emails";
Printer.CurrentX = 2500
Printer.Print 100 * Format(intGoodAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print intEDIAddresses & " EDI";
Printer.CurrentX = 2500
Printer.Print 100 * Format(intEDIAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print intDateAddresses & " rejections";
Printer.CurrentX = 2500
Printer.Print 100 * Format(intDateAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print intBlankAddresses & " empties";
Printer.CurrentX = 2500
Printer.Print 100 * Format(intBlankAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
'Printer.CurrentX = 500
'Printer.Print intBadAddresses & " without email address " & 100 * Format(intBadAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
Printer.FontBold = False
DoEvents

Screen.MousePointer = 1
DoEvents

MsgBox "Report completed", , "Missing emails"

Printer.EndDoc

End Sub

Private Sub mnuMissingSPInvoices_Click()
Dim lngInvoice As Long
Dim lngLastInvoice As Long

gstrWork = InputBox("Search will start from 00.01 on ", "Please enter the start date", Format("1/8/10", gconstDDMMYYYY))
If Not IsDate(gstrWork) Then
    MsgBox "Not a valid date"
    Exit Sub
End If
gdteStartDate = DateAdd("d", -1, CDate(gstrWork))



gstrWork = InputBox("List will end at midnight on ", "Please enter the end date", Format(Now, gconstDDMMYYYY))
If Not IsDate(gstrWork) Then
    MsgBox "Not a valid date"
    Exit Sub
End If
gdteEndDate = DateAdd("d", 1, CDate(gstrWork))

txtProgress.Visible = True

qsql = "SELECT * FROM dbo_sihead WHERE left(tminvoiceno,2)='" & gstrBranchNumber & "'"
qsql = qsql & " AND TMInvoiceDate > #" & Format(gdteStartDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMInvoiceDate < #" & Format(gdteEndDate, "mm/dd/yyyy") & "#"
qsql = qsql & " ORDER BY TMInvoiceNo"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.BOF And rsSiHead.EOF Then
    MsgBox "No records found"
    Exit Sub
End If

Printer.Print "Missing invoice numbers in sihead at " & gstrBranchName
Printer.Print


With rsSiHead
    i = 0
    
    ' set first invoice number in lnginvoice
    .MoveLast
    lngLastInvoice = Mid(!TMInvoiceNo, 3)
    .MoveFirst
    lngInvoice = Mid(!TMInvoiceNo, 3)
invoice_loop:
    ' look for every invoice
    lngInvoice = lngInvoice + 1
    If lngInvoice = 118306 Then
      '  MsgBox "got im"
    End If
    If lngInvoice > lngLastInvoice Then GoTo proc_end
    txtProgress = gstrBranchNumber & Trim(Str(lngInvoice))
    DoEvents
    Call getSiHead(gstrBranchNumber & Trim(Str(lngInvoice)))
    If OK Then
        ' INVOICE FOUND ok
        ' store date so we know approx date for missing ones
        gdteWork = rsSiHead!TMInvoiceDate
    Else
        ' invoice missing, does it have any trnlogsps ?
        Call getTrnlogSPsByInvoice(gstrBranchNumber & Trim(Str(lngInvoice)))
            If Not OK Then
                Printer.Print (gstrBranchNumber & Trim(Str(lngInvoice))) & " missing about " & Format(gdteWork, "dd/mm/yyyy") & " no trnlogsps"
            Else
                If rsTrnlogSPs!suppliercodeoriginal = "TAYLOR0001" Then GoTo invoice_loop ' yard sale
                ' this invoice is not in sihead but has records in trnlogsp
                Printer.Print (gstrBranchNumber & Trim(Str(lngInvoice))) & " " & Format(gdteWork, "dd/mm/yyyy") & " trnlogsps exist for " & rsTrnlogSPs!suppliercodeoriginal
            
            End If
    End If
    
    GoTo invoice_loop
    
proc_end:
    Printer.EndDoc
    MsgBox "Finished OK"
End With
txtProgress.Visible = False
End Sub


Private Sub mnuMissingStatementEmailAddresses_Click()

Dim rsEmailAddresses As ADODB.Recordset

Dim intGoodAddresses As Integer
Dim intBadAddresses As Integer
Dim intBlankAddresses As Integer
Dim intEDIAddresses As Integer
Dim intDateAddresses As Integer

Dim BranchGoodAddr As Integer
Dim BranchBadAddr As Integer
Dim BranchBlankAddr As Integer
Dim BranchEDIAddr As Integer
Dim BranchDateAddr As Integer

Dim intWhichDate As Integer
Dim intWhichEmail As Integer
Dim dteLastStatement As Date
Dim StoreBranch As String

intGoodAddresses = 0
intBadAddresses = 0
DoEvents

gstrWork = InputBox("First date of month as 01/mm/yyyy", "Enter last statement date", "01/" & Month(Date) & "/" & Year(Date))
If Not IsDate(gstrWork) Then
    MsgBox "Not a valid date", , "Statement Date " & gstrWork
    Exit Sub
End If
dteLastStatement = CDate(gstrWork)
DoEvents

Call getCustomersWithStatementProducedSince(dteLastStatement)
If Not OK Then
    MsgBox "Cant find any statements", , "Statements since" & dteLastStatement
    Exit Sub
End If
DoEvents

If Not printwanted(vbPRORPortrait) Then Exit Sub
    
Screen.MousePointer = 11
DoEvents

Helvetica (10)
Printer.CurrentY = 500
Printer.CurrentX = 500
Printer.Print "Taylor Maxwell & Co Ltd"
Printer.CurrentX = 500
Printer.Print "Active Accounts With No Email Address For Statements Produced Since " & dteLastStatement
Printer.Print
Printer.Print
    
' process all customers statements on chosen date

StoreBranch = ""

With rsRM00103
    .MoveFirst
    Do Until .EOF
        If Trim(llun(rsRM00103!salsterr)) <> StoreBranch Then
            If Printer.CurrentY >= 16000 Then
            Printer.NewPage
            Printer.CurrentY = 500
            DoEvents
            End If
        Printer.FontBold = True
            If StoreBranch <> "" Then
            'Printer.Print
            Printer.CurrentX = 500
            Printer.Print BranchGoodAddr & " emails";
            Printer.CurrentX = 2500
            Printer.Print 100 * Format(BranchGoodAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            'Printer.CurrentX = 500
            'Printer.Print BranchEDIAddr & " EDI";
            'Printer.CurrentX = 2500
            'Printer.Print 100 * Format(BranchEDIAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            Printer.CurrentX = 500
            Printer.Print BranchDateAddr & " rejections";
            Printer.CurrentX = 2500
            Printer.Print 100 * Format(BranchDateAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            Printer.CurrentX = 500
            Printer.Print BranchBlankAddr & " empties";
            Printer.CurrentX = 2500
            Printer.Print 100 * Format(BranchBlankAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            'Printer.CurrentX = 500
            'Printer.Print BranchBadAddr & " without email address " & 100 * Format(BranchBadAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
            Printer.Print
            Printer.Print
            DoEvents
            End If
        Printer.CurrentX = 500
        Printer.Print GetBranchName(Trim(llun(rsRM00103!salsterr)))
        StoreBranch = Trim(llun(rsRM00103!salsterr))
        BranchGoodAddr = 0
        BranchBadAddr = 0
        BranchBlankAddr = 0
        BranchEDIAddr = 0
        BranchDateAddr = 0
        Printer.FontBold = False
        DoEvents
        End If
    
        If Trim(!CUSTCLAS) = "MC" Then GoTo next_customer ' Main Contractor
        If Trim(!CUSTCLAS) = "PBD" Then GoTo next_customer
        If Trim(!CUSTCLAS) = "BD" Then GoTo next_customer
    
        ' does this customer have an email record in RM00106
        Set rsEmailAddresses = New ADODB.Recordset
        Set rsEmailAddresses.ActiveConnection = TMBConnection
        rsEmailAddresses.CursorLocation = adUseClient
        qsql = "SELECT * from RM00106 "
        qsql = qsql & " WHERE RM00106.Email_Type = 3"
        qsql = qsql & " AND CUSTNMBR = '" & Trim(!CUSTNMBR) & "'"
        qsql = qsql & " ORDER BY CUSTNMBR ASC"
        rsEmailAddresses.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        DoEvents
       
        If rsEmailAddresses.BOF And rsEmailAddresses.EOF Then
        'No email address so don't print
        'Blank
        intBlankAddresses = intBlankAddresses + 1
        BranchBlankAddr = BranchBlankAddr + 1
        Else
            'If UCase(Trim(llun(!BANKNAME))) = "EDI" Then
            ''EDI customer so don't print
            'intBadAddresses = intBadAddresses + 1
            'BranchBadAddr = BranchBadAddr + 1
            'intEDIAddresses = intEDIAddresses + 1
            'BranchEDIAddr = BranchEDIAddr + 1
            'GoTo customer_end
            'Else
                If InStr(1, rsEmailAddresses!Email_Recipient, "@") Then
                'Email address exists so don't print
                intGoodAddresses = intGoodAddresses + 1
                BranchGoodAddr = BranchGoodAddr + 1
                GoTo customer_end
                Else
                    If Trim(llun(rsEmailAddresses!Email_Recipient)) = "" Then
                    'Blank
                    intBlankAddresses = intBlankAddresses + 1
                    BranchBlankAddr = BranchBlankAddr + 1
                    Else
                        If Trim(llun(rsEmailAddresses!Email_Recipient)) <> "" Then
                        'Something else
                        intDateAddresses = intDateAddresses + 1
                        BranchDateAddr = BranchDateAddr + 1
                        End If
                    End If
                End If
            'End If
        End If
        DoEvents
        
print_it:
        intBadAddresses = intBadAddresses + 1
        BranchBadAddr = BranchBadAddr + 1
        DoEvents
        
        If Printer.CurrentY >= 16000 Then
        Printer.NewPage
        Printer.CurrentY = 500
        DoEvents
        End If
        
        If rsEmailAddresses.BOF And rsEmailAddresses.EOF Then
        Printer.CurrentX = 500
        Printer.Print !CUSTNMBR;
        Printer.CurrentX = 2500
        Printer.Print !custname
        DoEvents
        Else
            Printer.CurrentX = 500
            Printer.Print !CUSTNMBR;
            Printer.CurrentX = 2500
            Printer.Print !custname;
            Printer.CurrentX = 6000
            Printer.Print llun(rsEmailAddresses!Email_Recipient)
            DoEvents
        End If
        
customer_end:

        rsEmailAddresses.Close
next_customer:

    .MoveNext
    Loop

If Printer.CurrentY >= 16000 Then
Printer.NewPage
Printer.CurrentY = 500
DoEvents
End If

'DON'T FORGET THE LAST BRANCH
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print BranchGoodAddr & " emails";
Printer.CurrentX = 2500
Printer.Print 100 * Format(BranchGoodAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
'Printer.CurrentX = 500
'Printer.Print BranchEDIAddr & " EDI";
'Printer.CurrentX = 2500
'Printer.Print 100 * Format(BranchEDIAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print BranchDateAddr & " rejections";
Printer.CurrentX = 2500
Printer.Print 100 * Format(BranchDateAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print BranchBlankAddr & " empties";
Printer.CurrentX = 2500
Printer.Print 100 * Format(BranchBlankAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
'Printer.CurrentX = 500
'Printer.Print BranchBadAddr & " without email address " & 100 * Format(BranchBadAddr / (BranchGoodAddr + BranchBadAddr), "0.00") & "%"
Printer.Print
Printer.Print
End With
Printer.CurrentX = 500
Printer.Print intGoodAddresses & " emails";
Printer.CurrentX = 2500
Printer.Print 100 * Format(intGoodAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
'Printer.CurrentX = 500
'Printer.Print intEDIAddresses & " EDI";
'Printer.CurrentX = 2500
'Printer.Print 100 * Format(intEDIAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print intDateAddresses & " rejections";
Printer.CurrentX = 2500
Printer.Print 100 * Format(intDateAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
Printer.CurrentX = 500
Printer.Print intBlankAddresses & " empties";
Printer.CurrentX = 2500
Printer.Print 100 * Format(intBlankAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
'Printer.CurrentX = 500
'Printer.Print intBadAddresses & " without email address " & 100 * Format(intBadAddresses / (intGoodAddresses + intBadAddresses), "0.00") & "%"
Printer.FontBold = False
DoEvents

Screen.MousePointer = 1
DoEvents

MsgBox "Report completed", , "Missing emails"

Printer.EndDoc

End Sub

Private Sub mnuMoneyHeldDebitNote_Click()
BPDebitMoneyMain.Show vbModal
End Sub

Private Sub mnuMoveInvoice_Click()

Dim rsFromCallOff As Recordset
Dim rsToCallOff As Recordset
Dim FromCallOff As Variant
Dim ToCallOff As Variant
Dim IsInvoiced As Boolean

Response = MsgBox("MOVE CALL-OFF?" & Chr(10) & Chr(10) & "Do not use this function if two or more invoices have been raised on one call-off, you will have to speak to IT instead." & Chr(10) & Chr(10) & "Would you like to continue?", vbExclamation + vbYesNo, "Please note....")
If Response = vbNo Then
Exit Sub
End If

EnterFromCallOff:

FromCallOff = InputBox("Please enter the call-off number that the invoice needs to move FROM:", "Please note....", "")

If Not IsNumeric(FromCallOff) Then
Response = MsgBox("CALL-OFF NUMBER ERROR!" & Chr(10) & Chr(10) & "The call-off number must be numeric, would you like to try again?", vbExclamation + vbYesNo, "Please note....")
    If Response = vbYes Then
    GoTo EnterFromCallOff
    Else
        GoTo FinishItOffNicely
    End If
End If

'THIS CALL-OFF MUST BE INVOICED
qsql = "SELECT invoiced FROM dbo_coff_line"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_no = " & FromCallOff
Set rsFromCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

IsInvoiced = False

Do While Not rsFromCallOff.EOF
    If rsFromCallOff!invoiced <> 0 Then
    IsInvoiced = True
    End If
rsFromCallOff.MoveNext
Loop

If IsInvoiced = False Then
Response = MsgBox("CALL-OFF ERROR!" & Chr(10) & Chr(10) & "This call-off must be invoiced and it is not, would you like to enter another?", vbExclamation + vbYesNo, "Please note....")
    If Response = vbYes Then
    GoTo EnterFromCallOff
    Else
        Exit Sub
    End If
End If


EnterToCallOff:

ToCallOff = InputBox("Please enter the call-off number that the invoice needs to move TO:", "Please note....", "")

If Not IsNumeric(ToCallOff) Then
Response = MsgBox("CALL-OFF NUMBER ERROR!" & Chr(10) & Chr(10) & "The call-off number must be numeric, would you like to try again?", vbExclamation + vbYesNo, "Please note....")
    If Response = vbYes Then
    GoTo EnterToCallOff
    Else
        GoTo FinishItOffNicely
    End If
End If

If ToCallOff = FromCallOff Then
MsgBox "CALL-OFF ERROR!" & Chr(10) & Chr(10) & "The two call-off numbers cannot be the same.", vbCritical, "Please note...."
Exit Sub
End If

'THIS CALL-OFF MUST NOT BE INVOICED
qsql = "SELECT invoiced FROM dbo_coff_line"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_no = " & ToCallOff
Set rsFromCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

IsInvoiced = True

Do While Not rsFromCallOff.EOF
    If rsFromCallOff!invoiced = 0 Then
    IsInvoiced = False
    End If
rsFromCallOff.MoveNext
Loop

If IsInvoiced = True Then
Response = MsgBox("CALL-OFF ERROR!" & Chr(10) & Chr(10) & "This call-off must not be invoiced and it is, would you like to enter another?", vbExclamation + vbYesNo, "Please note....")
    If Response = vbYes Then
    GoTo EnterToCallOff
    Else
        Exit Sub
    End If
End If

Screen.MousePointer = 11
DoEvents

'RECORDSET OF FROM CALL-OFF
qsql = "SELECT * FROM dbo_coff_line"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_no = " & FromCallOff
Set rsFromCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents
rsFromCallOff.MoveLast
rsFromCallOff.MoveFirst

'RECORDSET OF TO CALL-OFF
qsql = "SELECT * FROM dbo_coff_line"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_no = " & ToCallOff
Set rsToCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents
rsToCallOff.MoveLast
rsToCallOff.MoveFirst

If rsFromCallOff.RecordCount <> rsToCallOff.RecordCount Then
MsgBox "CALL-OFF ERROR!" & Chr(10) & Chr(10) & "There are a different number of lines on the call-offs you have entered, please speak to IT.", vbCritical, "Please note...."
GoTo FinishItOffNicely
End If

'UPDATE NEW LINES
Do While Not rsFromCallOff.EOF
    qsql = "SELECT * FROM dbo_coff_line"
    qsql = qsql & " WHERE branch = '" & rsFromCallOff!branch & "'"
    qsql = qsql & " AND coff_no = " & ToCallOff
    qsql = qsql & " AND coff_suffix = " & rsFromCallOff!COFF_Suffix
    Set rsToCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
    rsToCallOff.Edit
    rsToCallOff!invoiced = rsFromCallOff!invoiced
    rsToCallOff!qty_invoiced = rsFromCallOff!qty_invoiced
    rsToCallOff!first_invoice = rsFromCallOff!first_invoice
    rsToCallOff!invoice_unit_sp = rsFromCallOff!invoice_unit_sp
    rsToCallOff!price_per = rsFromCallOff!price_per
    rsToCallOff!invoice_line_sp = rsFromCallOff!invoice_line_sp
    rsToCallOff!inv_date = rsFromCallOff!inv_date
    rsToCallOff!del_date = rsFromCallOff!del_date
    rsToCallOff!invoiced_by = rsFromCallOff!invoiced_by
    rsToCallOff!vat_code = rsFromCallOff!vat_code
    rsToCallOff!Advice = rsFromCallOff!Advice
    rsToCallOff!ModifDt = Format(Now, "DD/MM/YYYY")
    rsToCallOff!Complete = rsFromCallOff!Complete
    rsToCallOff!RecordChanged = 2
    
    'NEW DELIVERED FLAG
    rsToCallOff!Delivered = 0
    
    rsToCallOff.Update
    DoEvents
rsFromCallOff.MoveNext
Loop
Set rsToCallOff = Nothing
DoEvents

rsFromCallOff.MoveFirst
DoEvents

'UPDATE OLD LINES
Do While Not rsFromCallOff.EOF
    rsFromCallOff.Edit
    rsFromCallOff!invoiced = 0
    rsFromCallOff!qty_invoiced = 0
    rsFromCallOff!first_invoice = ""
    rsFromCallOff!invoice_unit_sp = 0
    rsFromCallOff!price_per = ""
    rsFromCallOff!invoice_line_sp = 0
    rsFromCallOff!inv_date = "01/01/1990"
    rsFromCallOff!del_date = "01/01/1990"
    rsFromCallOff!invoiced_by = ""
    rsFromCallOff!vat_code = 0
    rsFromCallOff!Advice = ""
    rsFromCallOff!ModifDt = Format(Now, "DD/MM/YYYY")
    rsFromCallOff!Complete = 0
    rsFromCallOff!RecordChanged = 2
    
    'NEW DELIVERED FLAG
    rsFromCallOff!Delivered = 0
    
    rsFromCallOff.Update
    DoEvents
rsFromCallOff.MoveNext
Loop

'UPDATE HEADER
qsql = "SELECT * FROM dbo_coff_header"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_no = " & FromCallOff
Set rsFromCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

qsql = "SELECT * FROM dbo_coff_header"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_no = " & ToCallOff
Set rsToCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

rsToCallOff.Edit
rsToCallOff!Complete = rsFromCallOff!Complete
rsToCallOff!ModifDt = Format(Now, "DD/MM/YYYY")
rsToCallOff!RecordChanged = 2
rsToCallOff.Update
DoEvents

rsFromCallOff.Edit
rsFromCallOff!Complete = 0
rsFromCallOff!ModifDt = Format(Now, "DD/MM/YYYY")
rsFromCallOff!RecordChanged = 2
rsFromCallOff.Update
DoEvents

'UPDATE PIDET
qsql = "SELECT Coff_No FROM dbo_pidet"
qsql = qsql & " WHERE Branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND Coff_No = " & FromCallOff
Set rsFromCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

Do While Not rsFromCallOff.EOF
rsFromCallOff.Edit
rsFromCallOff!coff_no = ToCallOff
rsFromCallOff.Update
DoEvents
rsFromCallOff.MoveNext
Loop

'UPDATE SIDET
qsql = "SELECT Coff_No FROM dbo_sidet"
qsql = qsql & " WHERE Branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND Coff_No = " & FromCallOff
Set rsFromCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

Do While Not rsFromCallOff.EOF
rsFromCallOff.Edit
rsFromCallOff!coff_no = ToCallOff
rsFromCallOff.Update
rsFromCallOff.MoveNext
Loop

'UPDATE SIDETPENDHAUL
qsql = "SELECT Coff_No FROM dbo_sidetpendhaul"
qsql = qsql & " WHERE Branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND Coff_No = " & FromCallOff
Set rsFromCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

Do While Not rsFromCallOff.EOF
rsFromCallOff.Edit
rsFromCallOff!coff_no = ToCallOff
rsFromCallOff.Update
rsFromCallOff.MoveNext
Loop

'UPDATE SIDETPEND
qsql = "SELECT Coff_No FROM dbo_sidetpend"
qsql = qsql & " WHERE Branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND Coff_No = " & FromCallOff
Set rsFromCallOff = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
DoEvents

Do While Not rsFromCallOff.EOF
rsFromCallOff.Edit
rsFromCallOff!coff_no = ToCallOff
rsFromCallOff.Update
rsFromCallOff.MoveNext
Loop

FinishItOffNicely:

Screen.MousePointer = 1
DoEvents

MsgBox "INVOICE MOVED!" & Chr(10) & Chr(10) & "The branch will now need to complete a download from Head Office", vbInformation, "Please note...."

End Sub

Private Sub mnuOneCredit_Click()
'mnuReprintSPCredits_Click
Dim CreditNoteNo As String

CreditNoteNo = InputBox("Please enter credit note number", "Credit Note Print")

If Len(Trim(CreditNoteNo)) = 0 Then
    MsgBox "Please enter a valid credit note number"
    Exit Sub
End If

'Format credit note
CreditNoteNo = UCase(Trim(CreditNoteNo))

'Check credit exists
Call GetCredits(CreditNoteNo)
If Not OK Then
    MsgBox "Printing aborted", , "Credit note not found"
    Exit Sub
End If

'Check credit lines exists
Call getCreditNoteDetailLines(CreditNoteNo)
If Not OK Then
    MsgBox "Printing aborted", , "Credit note not found"
    Exit Sub
End If

Call CreditPrint(CreditNoteNo)

Printer.EndDoc

End Sub

Private Sub mnuOneInvoice_Click()
mnuInvReprint_Click
End Sub

Private Sub mnuOpenCoff_Click()
CoffStatusChange.Show vbModal
End Sub

Private Sub mnuPackagingWaste_Click()
PackagingWaste.Show vbModal
End Sub

Private Sub mnuPostSPCredits_Click()
SPCRPost.Show vbModal
End Sub

Private Sub mnuPostSPInvoices_Click()
SPInvPost.Show vbModal
End Sub



Private Sub mnuPrintBPDB_Click()

BPDBPrint.Show vbModal

End Sub


Private Sub mnuPrintFailedInvoices_Click()

Call SelectPrinter
If PrintOK = False Then Exit Sub

gboolValidateOnly = True
txtProgress.Visible = True

' if you change VALIDATION in next statement change the select statement in EDIHeaderPrint

Call EDIInvoiceCheck(gconstVALIDATION, "", "")

MsgBox "Completed OK", , "EDI Invoice Validation"
txtProgress.Visible = False
Screen.MousePointer = 1
DoEvents

End Sub


Private Sub mnuPrintFFSPC_Click()

FFInvMode = "O"
SPFreeCreditPrint.Show vbModal

End Sub

Private Sub mnuPrintFreeSPInv_Click()

FFInvMode = "O"

SPFreeInvPrint.Show vbModal

End Sub

Private Sub mnuPrintInv_Click()

SPInvPrint.Show vbModal

End Sub

Private Sub mnuPrintSPCreditNotes_Click()

SPCRPrint.Show vbModal

End Sub

Public Sub mnuPrintStatements_Click()

StatementCompany = "TMB"
DoEvents

frmStatements.Show vbModal

StatementCompany = ""
DoEvents

End Sub

Public Sub mnuPrintStatementsV_Click()

StatementCompany = "TMV"
DoEvents

frmStatements.Show vbModal

StatementCompany = ""
DoEvents

End Sub

Private Sub mnuPrintSummInv_Click()

SPInvSumm.Show vbModal

End Sub

Private Sub mnuProFormaInvRep_Click()

frmProFormaReport.Show vbModal

End Sub

Private Sub mnuBranchProFormaInvRep_Click()

frmProFormaReport.Show vbModal

End Sub

Private Sub mnuraisespinv_Click()
gboolLumpSumInvoice = False
SPInvMain.Show vbModal
End Sub


Private Sub mnuRemoveHolds_Click()

RemoveHolds.Show ' vbModal

End Sub

Private Sub mnureprintBPDB_Click()

Screen.MousePointer = 11
BPDBRePrint.Show vbModal

End Sub

Private Sub mnuReprintFreeInv_Click()

FFInvMode = "C"
SPFreeInvPrint.Show vbModal

End Sub

Private Sub mnuReprintSPCredits_Click()

SPCRrePrint.Show vbModal

End Sub

Private Sub mnuReprintSPFFc_Click()

FFInvMode = "C"
SPFreeCreditPrint.Show vbModal

End Sub

Private Sub mnuresetCR_Click()

gstrBatchNumber = Trim(InputBox("Enter Credit Note batch number e.g. SPB" & gstrBranchNumber & "/122", "Reset Credit Note Batch", "SPB" & gstrBranchNumber & "/"))
If gstrBatchNumber = "" Then Exit Sub

qsql = "SELECT * FROM dbo_spcrBatches WHERE bchNum = '" & gstrBatchNumber & "'"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)

If rsSPBatches.BOF And rsSPBatches.EOF Then
    MsgBox "SP Credit Note Batch Number " & gstrBatchNumber & " cannot be found!", vbCritical, "Cannot Find Batch"
    Exit Sub
End If
rsSPBatches.MoveLast
rsSPBatches.MoveFirst
If rsSPBatches.RecordCount <> 1 Then
    MsgBox "Multiple records have been found for SP Credit Note Batch Number " & gstrBatchNumber & "!" & _
        vbCrLf & "Please contact IT immediately", vbCritical, "Multiple Batch Records"
    Exit Sub
End If

rsSPBatches.Edit
rsSPBatches!bchprinted = False
rsSPBatches.Update

Set rsSPBatches = Nothing

MsgBox "Batch " & gstrBatchNumber & " has been set to produce original Credit Notes"
End Sub

Private Sub mnuresetSPFFCR_Click()

gstrBatchNumber = Trim(InputBox("Enter FreeForm Credit Note number e.g. CR1583", "Reset FreeForm Credit NOte", "CR"))
If gstrBatchNumber = "" Then Exit Sub

qsql = "SELECT * FROM dbo_spffcredit WHERE TMCreditNo = '" & gstrBatchNumber & "'"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)

If rsSPBatches.BOF And rsSPBatches.EOF Then
    MsgBox "SP FreeForm Credit Note " & gstrBatchNumber & " cannot be found!", vbCritical, "Cannot Find Credit Note"
    Exit Sub
End If
rsSPBatches.MoveLast
rsSPBatches.MoveFirst
If rsSPBatches.RecordCount <> 1 Then
    MsgBox "Multiple records have been found for SP FreeForm Credit Note " & gstrBatchNumber & "!" & _
        vbCrLf & "Please contact IT immediately", vbCritical, "Multiple Credit Note Records"
    Exit Sub
End If

rsSPBatches.Edit
rsSPBatches!printed = False
rsSPBatches.Update

Set rsSPBatches = Nothing

MsgBox "Credit Note " & gstrBatchNumber & " has been set to produce original Freeform Credit Notes"
End Sub

Private Sub mnuresetSPFFInv_Click()

gstrBatchNumber = Trim(InputBox("Enter FreeForm Invoice number e.g. " & gstrBranchNumber & "10000", "Reset FreeForm Invoice", gstrBranchNumber))
If gstrBatchNumber = "" Then Exit Sub

qsql = "SELECT * FROM dbo_spffinv WHERE TMInvoiceNo = '" & gstrBatchNumber & "'"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)

If rsSPBatches.BOF And rsSPBatches.EOF Then
    MsgBox "SP FreeForm Invoice " & gstrBatchNumber & " cannot be found!", vbCritical, "Cannot Find Invoice"
    Exit Sub
End If
rsSPBatches.MoveLast
rsSPBatches.MoveFirst
If rsSPBatches.RecordCount <> 1 Then
    MsgBox "Multiple records have been found for SP FreeForm Invoice " & gstrBatchNumber & "!" & _
        vbCrLf & "Please contact IT immediately", vbCritical, "Multiple Invoice Records"
    Exit Sub
End If

rsSPBatches.Edit
rsSPBatches!printed = False
rsSPBatches.Update

Set rsSPBatches = Nothing

MsgBox "Invoice " & gstrBatchNumber & " has been set to produce original Freeform Invoices"
End Sub

Private Sub mnuresetSPInv_Click()

gstrBatchNumber = Trim(InputBox("Enter Invoice batch number e.g. SPB" & gstrBranchNumber & "/122", "Reset Invoice Batch", "SPB" & gstrBranchNumber & "/"))
If gstrBatchNumber = "" Then Exit Sub

qsql = "SELECT * FROM dbo_spBatches WHERE SPBatchNo = '" & gstrBatchNumber & "'"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)

If rsSPBatches.BOF And rsSPBatches.EOF Then
    MsgBox "SP Invoice Batch Number " & gstrBatchNumber & " cannot be found!", vbCritical, "Cannot Find Batch"
    Exit Sub
End If
rsSPBatches.MoveLast
rsSPBatches.MoveFirst
If rsSPBatches.RecordCount <> 1 Then
    MsgBox "Multiple records have been found for SP Invoice Batch Number " & gstrBatchNumber & "!" & _
        vbCrLf & "Please contact IT immediately", vbCritical, "Multiple Batch Records"
    Exit Sub
End If

rsSPBatches.Edit
rsSPBatches!printed = False
rsSPBatches.Update

Set rsSPBatches = Nothing

MsgBox "Batch " & gstrBatchNumber & " has been set to produce original Invoices"
End Sub
Private Sub mnuReverseBPDebitNote_Click()
BPDebitRevMain.Show vbModal
End Sub

Private Sub mnuSalespersonSplits_Click()

frmSalespersonSplits.Show vbModal

End Sub

Private Sub mnuSPFreeform_Click()

SPFreeInvMain.Show vbModal

End Sub

Private Sub mnuSPMumpSumInvoice_Click()
gboolLumpSumInvoice = True
SPInvMain.Show vbModal
End Sub

Private Sub mnuSPSPInvMain_Click()
If Trim(DBUser) <> "GJT" Then
    MsgBox "This feature is still under development", vbOKOnly, "Not ready yet"
Else
    SPSPInvMain.Show vbModal
End If

End Sub

Private Sub mnuSuppChgInvoice_Click()
BPSvcInvMain.Show vbModal
End Sub

Private Sub mnuSupplrContact_Click()
BPContacts.Show vbModal
End Sub

Private Sub mnuSwBr_Click()
BranchSelect.Show vbModal
End Sub



Private Sub mnutmpInvoice_Click()

Dim print_another As Boolean
Dim Invoice As String

print_another = True

' Can only print copies thru here
is_CopyInvoice = True

start:
Invoice = InputBox("Invoice number ?", "Print an invoice")
If Len(Invoice) = 0 Then Exit Sub

' Is this an ordinary invoice ?
qsql = "SELECT * FROM dbo_siheadtmp WHERE tminvoiceno='" + Trim(Invoice) + "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
Else

  Call tmpInvoicePrint(Trim(rsSiHead!TMInvoiceNo), 1, print_another)
  DoEvents
  Printer.EndDoc
  GoTo start
End If

' is it a freeform invoice ?
qsql = "SELECT * FROM dbo_spffinv WHERE tminvoiceno='" + Trim(Invoice) + "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
Else
  SPFFInvoicePrint (Trim(rsSiHead!TMInvoiceNo))
  DoEvents
  Printer.EndDoc
  GoTo start
End If

MsgBox Invoice, vbOKOnly, "No invoice exists with number"
GoTo start

End Sub




Private Sub mnuUndercharge_Click()

Undercharge.Show vbModal

End Sub

Private Sub mnuUnprintedInvoices_Click()

qsql = "SELECT * FROM dbo_spbatches WHERE not printed "
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTemp.BOF And rsTemp.EOF Then
    MsgBox "No unprinted invoice batches"
    Exit Sub
End If
    
MsgBox "There are unprinted Invoice batches - find them on your printer"
Screen.MousePointer = 11
Printer.Print "UNPRINTED INVOICE BATCHES at " & Format(Now, "dd/mm/yyyy hh:mm")
Printer.Print
rsTemp.MoveFirst

loop1:
If rsTemp.EOF Then GoTo loop1_end
Printer.Print rsTemp!spbatchno & "  " & rsTemp!BatchDate
rsTemp.MoveNext
GoTo loop1
loop1_end:
Printer.EndDoc
Screen.MousePointer = 1
Set rsTemp = Nothing
End Sub

Private Sub mnuUtilities_Click()

Utilities.Show vbModal
End Sub

Private Sub mnuWolseley_Click()
Dim boolShowPrices As Boolean
Dim totBranch As Currency
Dim totGrand As Currency

' get all wolseley branches

Screen.MousePointer = 11
DoEvents

Call getWolseleyBranches
If Not OK Then
    MsgBox "No Wolseley branches found", , "Wolseley Report"
    Exit Sub
End If
rsWolseleyBranches.MoveFirst

' get all Wolseley invoices, not all fields are selected

Call getWolseleyInvoices(gconstAsterisk, DateSerial(2004, 1, 1))
If Not OK Then
    MsgBox "No Wolseley invoices found", , "Wolseley Report"
    Exit Sub
End If

If Not printwanted(vbPRORPortrait) Then Exit Sub
boolShowPrices = False
If MsgBox("Print our SP ?", vbYesNo, "Wolseley Branch Report") = vbYes Then boolShowPrices = True
times (10)
Printer.Print "All Wolseley branches followed by Taylor Maxwell orders invoiced to each branch since 1/1/2004"
Printer.Print

' process each branch

Do Until rsWolseleyBranches.EOF

    ' print the branch name and code
    Printer.Print rsWolseleyBranches!branchname;
    Printer.CurrentX = 2500
    Printer.Print rsWolseleyBranches!BranchCode

    totBranch = 0

    With rsTrnLogSP

    ' process all invoices, looking for this branch
    
    .MoveFirst
    Do Until .EOF
        If InStr(UCase(!BuyersOrder), Trim(rsWolseleyBranches!BranchCode)) <> 0 Then
            
            If Left(!analysiscode, 1) = "H" Then GoTo next_invoice
            If !SPLineValGBP = 0 Then GoTo next_invoice
            
            Printer.CurrentX = 2000
            Printer.Print !Orderno;
            Printer.CurrentX = 3000
            Printer.Print !TMInvoiceDate;
            Printer.CurrentX = 4000
            Printer.Print !SupplierCodeAmended;
            Printer.CurrentX = 5500
            
            Printer.Print Format(!qty, dp0);
            'Printer.CurrentX = 6500
            Printer.Print "no ";
            Printer.Print !Desc1;
            
            If boolShowPrices Then
                Printer.CurrentX = 10300
                Printer.Print Format(!SPLineValGBP - !SPDiscValGBP, £dp0)
                totBranch = totBranch + !SPLineValGBP - !SPDiscValGBP
                totGrand = totGrand + !SPLineValGBP - !SPDiscValGBP
            End If
            
            
        End If
        
next_invoice:
        
    .MoveNext
    Loop
        
    End With
If boolShowPrices And totBranch <> 0 Then
    Printer.Print
    Printer.CurrentX = 2000
    Printer.Print "Branch Total";
    Printer.CurrentX = 10300
    Printer.Print Format(totBranch, £dp0)
    Printer.Print
End If
next_branch:

rsWolseleyBranches.MoveNext
Loop

If boolShowPrices Then
    Printer.Print
    Printer.CurrentX = 2000
    Printer.Print "Grand Total";
    Printer.CurrentX = 10300
    Printer.Print Format(totGrand, £dp0)
End If

' now look for invoices with buyers order numbers where we can't find a branch

Printer.NewPage
Printer.Print "Wolseley invoices with unrecognisable buyers order"
Printer.Print
Printer.Print "Date";
Printer.CurrentX = 1000
Printer.Print "Our order";
Printer.CurrentX = 2000
Printer.Print "Buyers Order"
Printer.Print

' process every invoice

With rsTrnLogSP
.MoveFirst
Do Until .EOF
    ' look for every branch in the buyers order field
    rsWolseleyBranches.MoveFirst
    Do Until rsWolseleyBranches.EOF
        If InStr(UCase(!BuyersOrder), Trim(rsWolseleyBranches!BranchCode)) <> 0 Then GoTo next_unknown
        rsWolseleyBranches.MoveNext
    Loop
    ' No branch number found so report the invoice
    Printer.Print Format(!TMInvoiceDate, gconstDDMMYYYY);
    Printer.CurrentX = 1000
    Printer.Print !Orderno;
    Printer.CurrentX = 2000
    Printer.Print !BuyersOrder;
    Printer.Print
next_unknown:
.MoveNext
Loop
End With


Screen.MousePointer = 1
Printer.EndDoc

End Sub

Private Sub mnuYardStock_Click()

frmYardStock.Show vbModal

End Sub

Private Sub PostBPInvoices_Click()
BPInvPost.Show vbModal
End Sub

Private Sub printproforma_Click()

SPPFInvPrint.Show vbModal

End Sub

Private Sub reviewproforma_Click()
PFCustCode = ""
CustChoose.Show vbModal
If Trim(PFCustCode) <> "" Then
    SPPFReview.Show vbModal
End If
End Sub

Private Sub rprint_Click()

SPInvRePrint.Show vbModal

End Sub

Private Sub rspfiv_Click()

PFViewOnly = False
SPPFInvMain.Show vbModal
End Sub

