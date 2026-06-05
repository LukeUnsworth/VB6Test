VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPDebitOrdMain 
   Caption         =   "Raise BP Debit Note - From Order"
   ClientHeight    =   7065
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11175
   Icon            =   "BPDebitOrdMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   11175
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtAdviceNote 
      Height          =   285
      Left            =   1200
      MaxLength       =   10
      TabIndex        =   40
      TabStop         =   0   'False
      Top             =   840
      Width           =   1815
   End
   Begin VB.TextBox txtNetvalue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H0080FFFF&
      Enabled         =   0   'False
      Height          =   285
      Left            =   6480
      TabIndex        =   33
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1440
      Width           =   1215
   End
   Begin VB.TextBox txtTaxvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   8100
      TabIndex        =   32
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1440
      Width           =   1095
   End
   Begin VB.TextBox txtGrossvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   9675
      TabIndex        =   31
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1440
      Width           =   1395
   End
   Begin VB.TextBox txtDiscPerc 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3660
      TabIndex        =   30
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1440
      Width           =   615
   End
   Begin VB.TextBox txtDiscValue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5040
      TabIndex        =   29
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1440
      Width           =   975
   End
   Begin VB.TextBox txtOrigNetval 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1920
      TabIndex        =   28
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton btnComments 
      Caption         =   "&Edit Comments to Supplier"
      Height          =   375
      Left            =   6840
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   3720
      Width           =   2055
   End
   Begin VB.TextBox txtTaxCode 
      Height          =   285
      Left            =   3600
      TabIndex        =   25
      Text            =   "Text2"
      Top             =   6240
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtTaxRate 
      Height          =   285
      Left            =   2400
      TabIndex        =   24
      Text            =   "Text1"
      Top             =   6240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton btnDelLine 
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   9000
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   3720
      Width           =   2055
   End
   Begin VB.ComboBox cmbProducts 
      Height          =   315
      Left            =   5760
      Style           =   2  'Dropdown List
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   4320
      Width           =   3375
   End
   Begin VB.TextBox txtProdLine 
      Height          =   285
      Left            =   9720
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   4320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtdealno 
      Height          =   285
      Left            =   9960
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   4320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cmbOrders 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   4320
      Width           =   2535
   End
   Begin VB.ComboBox cmbReasons 
      Height          =   315
      ItemData        =   "BPDebitOrdMain.frx":0442
      Left            =   1140
      List            =   "BPDebitOrdMain.frx":0455
      Style           =   2  'Dropdown List
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   480
      Width           =   4575
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save and Post Debit Note"
      Height          =   495
      Left            =   9000
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   6480
      Width           =   2055
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   315
      Left            =   1140
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   120
      Width           =   4575
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10080
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   855
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   255
      Left            =   7920
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdDebit 
      Height          =   1815
      Left            =   120
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1800
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdBPInv 
      Height          =   1455
      Left            =   120
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   4680
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   2566
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSMask.MaskEdBox txtCalcNet 
      Height          =   255
      Left            =   1320
      TabIndex        =   17
      Top             =   6600
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtCalcTax 
      Height          =   255
      Left            =   4320
      TabIndex        =   18
      Top             =   6600
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtCalcGross 
      Height          =   255
      Left            =   7200
      TabIndex        =   19
      Top             =   6600
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin VB.Label Label6 
      Caption         =   "Nett"
      Height          =   255
      Left            =   1560
      TabIndex        =   39
      Top             =   1440
      Width           =   495
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   255
      Left            =   7740
      TabIndex        =   38
      Top             =   1440
      Width           =   375
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   255
      Left            =   9240
      TabIndex        =   37
      Top             =   1440
      Width           =   495
   End
   Begin VB.Label Label15 
      Caption         =   "Dsc %"
      Height          =   255
      Left            =   3180
      TabIndex        =   36
      Top             =   1440
      Width           =   495
   End
   Begin VB.Label Label17 
      Caption         =   "Discount"
      Height          =   255
      Left            =   4320
      TabIndex        =   35
      Top             =   1440
      Width           =   735
   End
   Begin VB.Label Label19 
      Caption         =   "Total"
      Height          =   255
      Left            =   6060
      TabIndex        =   34
      Top             =   1440
      Width           =   615
   End
   Begin VB.Label Label9 
      Caption         =   "Advice Note"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label13 
      Caption         =   "Total Gross:"
      Height          =   255
      Left            =   6240
      TabIndex        =   22
      Top             =   6600
      Width           =   1095
   End
   Begin VB.Label Label12 
      Caption         =   "Total VAT:"
      Height          =   255
      Left            =   3360
      TabIndex        =   21
      Top             =   6600
      Width           =   1095
   End
   Begin VB.Label Label11 
      Caption         =   "Total Goods:"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   6600
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "Product Line"
      Height          =   255
      Left            =   4560
      TabIndex        =   16
      Top             =   4320
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Order Number."
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   4320
      Width           =   1575
   End
   Begin VB.Label Label10 
      Caption         =   "Reason"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   480
      Width           =   735
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   11040
      Y1              =   4200
      Y2              =   4200
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label3 
      Caption         =   "Debit Note Date"
      Height          =   255
      Left            =   6600
      TabIndex        =   8
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Debit Note Values:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1440
      Width           =   2055
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   1320
      Y2              =   1320
   End
End
Attribute VB_Name = "BPDebitOrdMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub btncancel_Click()
Unload BPDebitOrdMain
End Sub

Private Sub btnComments_Click()
NoteMustBeDone = False
BPDebitComments.Show vbModal
End Sub

Private Sub btnDelLine_Click()
If rsDebits.BOF And rsDebits.EOF Then Exit Sub
txtCalcNet = Format(0, "########0.00")
txtCalcTax = Format(0, "########0.00")
txtCalcGross = Format(0, "########0.00")
rsDebits.MoveLast
rsDebits.Delete
rsDebits.MoveFirst
PopulateDebitGrid
End Sub

Private Sub btnsave_Click()

' top grid contains order lines requiring a debit note
' Saves records to trnlogbp per line,bpdbcrdet per line,bpdbcrhead one
' a Dynamics batch is created only if type = Extra Discount

Dim DebitNoteDesc As String
Dim strTrxReason As String
Dim DNLineVal As Currency
Dim Goodsmoved As Integer
Dim rsa As Recordset
Dim TotalRowsAffected As Integer


If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid date", vbOKOnly, "Bad Data"
    txtDocDate.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtNetValue) Or Not IsNumeric(txtTaxvalue) Or Not IsNumeric(txtGrossValue) Then
    MsgBox "A numeric field has non numeric data inside", vbOKOnly, "Bad data"
    Exit Sub
End If

If rsDebits.EOF And rsDebits.BOF Then
    MsgBox "Please enter a line", vbOKOnly, "Required Data"
    Exit Sub
End If

If txtNetValue - txtCalcNet <> 0 Then
    MsgBox "The Nett does not equal the total goods, cannot save", vbOKOnly, "Uneven debit note"
    Exit Sub
End If

If txtGrossValue - txtCalcGross <> 0 Then
    MsgBox "The Gross does not equal the total Gross, cannot save", vbOKOnly, "Uneven debit note"
    Exit Sub
End If

If txtTaxvalue - txtCalcTax <> 0 Then
    MsgBox "The VAT does not equal the total VAT, cannot save", vbOKOnly, "Uneven debit note"
    Exit Sub
End If

If CCur(txtTaxvalue) + CCur(txtNetValue) + CCur(txtGrossValue) = 0 Then
    MsgBox "Cannot save with no value", vbOKOnly, "Required data"
    Exit Sub
End If


    If Format(txtDocDate, gconstDDMMYYYY) > PLEndDate Then
        MsgBox "The debit note date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
        Exit Sub
    End If
    
    If Format(txtDocDate, gconstDDMMYYYY) < PLStartDate Then
        If MsgBox("This old debit note date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
            txtDocDate = PLStartDate
        Else
            Exit Sub
        End If
    End If
    
' check VAT code is valid
If Not VATCodeIsValid(txtTaxRate, "PM") Then
    MsgBox txtTaxRate, , "Invalid VAT Code"
    Exit Sub
End If
        
NoteMustBeDone = True
BPDebitComments.Show vbModal

btnsave.Enabled = False

rsDebits.MoveFirst

' Get next Debit Note number - one series independent of branch
Call getSysNos("BPDB")
Call incrementSysNos("BPDB")
IntInvNo = "DN" & gstrBranchNumber & Trim(Str(rsSysNos!numval))
gstrNewDebitNoteNo = Trim(rsDebits!Orderno) + "/" + Trim(IntInvNo)

' check new Debit Note number is unique
Call getPMMstrCNTRLNUM(gstrNewDebitNoteNo)
If OK Then
    MsgBox "The debit note number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If

' set reason flag and goodsmoved from drop down chosen
Goodsmoved = 0
Select Case UCase(Left(cmbReasons, 5))
Case Is = "PRICE"
    strTrxReason = "P"
Case Is = "EXTRA"
    strTrxReason = "E"
Case Is = "QUALI"
    strTrxReason = "Q"
Case Is = "RETUR"
    strTrxReason = "M"
    Goodsmoved = -1
Case Is = "QUANT"
    strTrxReason = "N"
    Goodsmoved = -1
Case Is = "OVERC"
    strTrxReason = "L"
Case Is = "MONEY"
    strTrxReason = "H"
Case Else
    strTrxReason = "O"
End Select

' set description
Select Case UCase(Left(cmbReasons, 5))
Case Is = "PRICE"
    DebitNoteDesc = "Price Overcharge - Inv:" + Trim(rsDebits!DebitRef)
Case Is = "EXTRA"
    DebitNoteDesc = "More Margin - Inv:" + Trim(rsDebits!DebitRef)
Case Is = "QUALI"
    DebitNoteDesc = "Quality - Inv:" + Trim(rsDebits!DebitRef)
Case Is = "RETUR"
    DebitNoteDesc = "Goods Returned - Inv:" + Trim(rsDebits!DebitRef)
Case Is = "QUANT"
    DebitNoteDesc = "Quantity Overcharge - Inv:" + Trim(rsDebits!DebitRef)
Case Is = "OVERC"
    DebitNoteDesc = "Overcharge Letter - Inv:" + Trim(rsDebits!DebitRef)
Case Is = "MONEY"
    DebitNoteDesc = "Money Held - Inv:" + Trim(rsDebits!DebitRef)
Case Else
    DebitNoteDesc = "For Inv:" + Trim(rsDebits!DebitRef)
End Select

gstrDocnumbr = Trim(rsDebits!Orderno) + "/" + Trim(rsDebits!AdviceNote) + "/" + gstrNewDebitNoteNo
' check that this document number doesnt already exist
Call getPMMstrDOCNUMBR(gstrDocnumbr)
If OK Then
    MsgBox "Docnumbr already exists " & gstrDocnumbr, , "Cannot save"
    Exit Sub
End If

' Create Dynamics Debit Note only if debit note is for Extra Discount
If Trim(strTrxReason) <> "E" Then GoTo DynamicsDone

' Get next BP batch number
Call getSysNos("BPBN" & gstrBranchNumber)
Call incrementSysNos("BPBN" & gstrBranchNumber)
gstrBatchNumber = "BPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))

' setIntrastat sets gintECTRX to 0 or 1
Call setIntrastat(rsSupplier!Txrgnnum, Left(cmbSupplier, 10))
' override the intrastat flag so no intrastat ever created for a credit note
' because we never return goods
gintECTRX = 0

gstrTaxDtlID = Trim(rsSupplier!taxschid)

' currency is held in the rsDebitNoteHead record
' get the currency record for this header to get CURRNIDX which is used
' by all distribution records below, even gbp

gstrCURNCYID = rsDebitNoteHead!BPCurncyID
Call getCurrency(gstrCURNCYID)
            
gcurnetgbp = Format(txtNetValue, "0.00")
gcurtaxgbp = Format(txtTaxvalue, "#########0.00")
gcurgrossgbp = Format(txtGrossValue, "#########0.00")
If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
    MsgBox "Invoice doesn't add up", , "Cant create Dynamics reversal " & Trim(rsReverse!IntInvNo)
    GoTo DynamicsDone
End If
        
gcurNetCurncy = gcurnetgbp
gcurTaxCurncy = gcurtaxgbp
gcurGrossCurncy = gcurgrossgbp
If gcurNetCurncy + gcurTaxCurncy <> gcurGrossCurncy Then
    MsgBox "Invoice currency doesn't add up", , "Cant save " & Trim(rsReverse!IntInvNo)
    GoTo DynamicsDone
End If

gdtmTaxDate = CDate(Format(txtDocDate, gconstDDMMYYYY))
gdtmDueDate = CDate(Format(txtDocDate, gconstDDMMYYYY))

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkOrderNumber As String
Dim wrkSalespersonCode As String
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkOrderNumber = grdDebit.TextMatrix(1, 1)
        wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
        wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPDebitOrdMain.btnsave_Click" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
        wrkSalesTerritory = Trim(gstrBranchNumber)
        End If
        
    Case Else
        wrkSalesTerritory = gstrBranchNumber
End Select
Call getPurchActIndx(wrkSalesTerritory, gdtmTaxDate)
Call getCreditorActIndx(wrkSalesTerritory, gdtmTaxDate)
'#######################################################################

'Call getPurchActIndx(gstrBranchNumber)
'Call getCreditorActIndx(gstrBranchNumber)
Call getTaxActIndx(gstrTaxDtlID)
    
'**********************************************************************************************

' Remember that a Dynamics batch is only created for an Extra Discount Debit Note
    
'BATCH_HEADERS Record
Call createBatchHeader(Now, gconstPMSource, gstrBatchNumber, gconstPMSeries, "LCA", 1, gcurgrossgbp)

' PM_KEY_MSTR Record
Call createPMkeyMstr(gstrNewDebitNoteNo, gconstPMdoctypeDebitNote, Left(cmbSupplier, 10), gstrDocnumbr, gdtmTaxDate)
    
' PM_TRANSACTION_WORK Record
Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, gstrNewDebitNoteNo, DebitNoteDesc, Left(cmbSupplier, 10), gstrDocnumbr, gconstPMdoctypeDebitNote, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)

' PM_DISTRIBUTION_WORK_OPEN Purchase Value Record
glngSequenceNumber = 0
Call createPMDistribution(DBName, gstrNewDebitNoteNo, gcurnetgbp, 0, gcurNetCurncy, 0, PurchActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)
    
' PM_DISTRIBUTION_WORK_OPEN Purchase Tax Record
Call createPMDistribution(DBName, gstrNewDebitNoteNo, gcurtaxgbp, 0, gcurTaxCurncy, 0, glngTaxActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)
    
' PM_DISTRIBUTION_WORK_OPEN Creditor Balance Record
Call createPMDistribution(DBName, gstrNewDebitNoteNo, 0, gcurgrossgbp, 0, gcurGrossCurncy, CreditorActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)
  
' PM_TAX_WORK Record
Call createPMTax(gstrNewDebitNoteNo, gconstPMdoctypeDebitNote, Left(cmbSupplier, 10), gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)

'**********************************************************************************************

DynamicsDone:

' Create new Debit Note Header

TSQL = "INSERT INTO dbo_bpdbcrhead (Printed,IntInvNo,InvoiceDate" & _
    ",Supplier,Branch,NetValue,TaxValue,GrossValue,BPCurncyID,TxDtlID,TxDtlPerc,CreatdDt," & _
    "CreatdBy,ModifDt,ModifBy,TrxType,Frozen,Reason,DocType,Notes,supplrinvno) VALUES (" & _
    "0,'" + IntInvNo + "'," & _
    "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
    "'" + Left(cmbSupplier, 10) + "'," & _
    "'" + gstrBranchNumber + "'," & _
    Format(txtNetValue, "#########0.00") + "," & _
    Format(txtTaxvalue, "#########0.00") + "," & _
    Format(txtGrossValue, "#########0.00") + "," & _
    "''," & _
    "'" + Trim(txtTaxCode) + "',"
TSQL = TSQL + Format(txtTaxRate, "######0.00") + "," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',5,0," & _
    "'" + strTrxReason + "'," & _
    "'D'," + """" + Trim(BPDBComments) + """" + ",'" + rsDebits!DebitRef + "')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
' Create Detail lines and trnlogbp
rsDebits.MoveFirst
Do While Not rsDebits.EOF
    
    'Determine comment
        
    TSQL = "UPDATE tmp_bpcrdb SET intinvno='" + IntInvNo + "'"
    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' copy from tmp to permanent table
    TSQL = "INSERT INTO dbo_bpdbcrdet SELECT * FROM tmp_bpcrdb"
    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' set gintSalesSplit (% to salesperson1)
    Call setSalesSplit(Trim(rsDebits!Orderno))
        
    TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsDebits!Orderno) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    TSQL = "INSERT INTO dbo_trnlogbp (SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
    "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
    "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
    "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
    "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
    "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
    ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
    ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
    ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
    ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
    ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments) VALUES ("
    TSQL = TSQL + "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
    Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
    "'" + Trim(rsDebits!branch) + "'," & _
    "'" + rsDebits!OrderType + "'," & _
    "'" + Trim(IntInvNo) + "'," & _
    "'" + rsDebits!Orderno + "/" + rsDebits!AdviceNote + "'," & _
    "'" + Trim(rsDebits!AdviceNote) + "'," & _
    "'" + Trim(rsDebits!Orderno) + "'," & _
    Trim(Str(rsDebits!Line)) + "," & _
    "'" + Trim(rsDebits!Rev) + "',"
    TSQL = TSQL + Trim(Str(rsDebits!coff_no)) + "," & _
    Trim(Str(rsDebits!Coff_suffix)) + "," & _
    Trim(Str(rsDebits!seqno)) + "," & _
    "5," & _
    "'" + Trim(rsDebits!customer) + "'," & _
    "'" + Trim(rsDebits!customer) + "'," & _
    "'" + Trim(rsDebits!Supplier) + "'," & _
    "'" + Trim(rsDebits!Supplier) + "'," & _
    "'" + Trim(rsDebits!works) + "'," & _
    Trim(Str(rsDebits!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsDebits!prodcode), "", Trim(rsDebits!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsDebits!sizeshape), "", Trim(rsDebits!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsDebits!analysiscode), "", Trim(rsDebits!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsDebits!Desc1), "", Trim(rsDebits!Desc1)) + """" + "," & _
    """" + IIf(IsNull(rsDebits!Desc2), "", Trim(rsDebits!Desc2)) + """" + "," & _
    """" + IIf(IsNull(rsDebits!Desc3), "", Trim(rsDebits!Desc3)) + """" + "," & _
    Format(rsDebits!GoodsGBP, "#########0.00") + "," + Format(rsDebits!GoodsOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsDebits!CraneGBP, "#########0.00") + "," + Format(rsDebits!CraneOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsDebits!BandGBP, "#########0.00") + "," + Format(rsDebits!BandOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsDebits!HaulGBP, "#########0.00") + "," + Format(rsDebits!HaulOrderCurncyID, "#########0.00") + ",0,"
    TSQL = TSQL + "'" + Trim(rsDebits!BPper) + "'," & _
    "'" + Trim(rsDebits!HaulPer) + "'," & _
    Str(-rsDebits!qty) + "," & _
    Format(0, "#########0.00") + "," & _
    Format(-rsDebits!Goodslinevalgbp, "#########0.00") + "," + Format(-rsDebits!goodslinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsDebits!cranelinevalgbp, "#########0.00") + "," + Format(-rsDebits!cranelinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsDebits!bandlinevalgbp, "#########0.00") + "," + Format(-rsDebits!bandlinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsDebits!haullinevalgbp, "#########0.00") + "," + Format(-rsDebits!haullinevalordercurncyid, "#########0.00") + ",0," & _
    Str(Goodsmoved) + "," & _
    "'" + rsDebits!DorE + "'," & _
    """" + IIf(IsNull(rsDebits!Plot), "", Trim(rsDebits!Plot)) + """" + "," & _
    "'" + IIf(IsNull(rsDebits!LiftStage), "", Trim(rsDebits!LiftStage)) + "'," & _
    "'" + IIf(IsNull(rsDebits!BuyersOrder), "", Trim(rsDebits!BuyersOrder)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Salesperson1), "", Trim(rsDebits!Salesperson1)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Salesperson2), "", Trim(rsDebits!Salesperson2)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Salesperson3), "", Trim(rsDebits!Salesperson3)) + "'," & _
    "'" + IIf(IsNull(rsDebits!TMSpecifier), "", Trim(rsDebits!TMSpecifier)) + "'," & _
    "0," & _
    "'" + IIf(IsNull(rsDebits!shipmthd), "", Trim(rsDebits!shipmthd)) + "'," & _
    "'" + IIf(IsNull(rsDebits!OriginCountry), "", Trim(rsDebits!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsDebits!VehicleType), "", Trim(rsDebits!VehicleType)) + "'," & _
    "''," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
    TSQL = TSQL + "'" + strTrxReason + "'," & _
    "'" + rsDebits!DebitRef + "'," & _
    "'" + DebitNoteDesc + "')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    'If any SP credit notes exist for this unique line, update the theoretical
    'BP of the trnlogsp row to the bp debit note line value, also update any
    'unposted records in spcrdettmp
    DNLineVal = Format(rsDebits!Goodslinevalgbp + rsDebits!cranelinevalgbp + rsDebits!bandlinevalgbp + rsDebits!haullinevalgbp, "#########0.00")
    qsql = "SELECT branch FROM dbo_trnlogsp WHERE " & _
        "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) + " AND " & _
        "trxtype=7 AND advicenote='" + Trim(rsDebits!AdviceNote) + "' AND seqno=" + Str(rsDebits!seqno)
    Set rsa = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsa.EOF And rsa.BOF) Then
        rsa.MoveLast
        rsa.MoveFirst
        If rsa.RecordCount > 1 Then
            MsgBox "There is more than one credit note for advice note '" + Trim(rsDebits!AdviceNote) + "', please ask I.T. to update theoretical line value with £" + Format(DNLineVal, "########0.00"), vbOKOnly, "PLEASE RECORD THIS MESSAGE CAREFULLY"
            GoTo no_Updates
        End If
    End If
    TSQL = "UPDATE dbo_trnlogsp SET BPTheoLinevalGBP=" + Format(-DNLineVal, "#########0.00") & _
        ",modifdt='" + Str(Now()) + "' WHERE " & _
        "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) + " AND " & _
        "trxtype=7 AND advicenote='" + Trim(rsDebits!AdviceNote) + "' AND seqno=" + Str(rsDebits!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TotalRowsAffected = dbCM.RecordsAffected
    TSQL = "UPDATE dbo_spcrdettmp SET BPTheoLinevalGBP=" + Format(-DNLineVal, "#########0.00") + ", modifdt='" + Str(Now()) + "' WHERE " & _
        "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) & _
        " AND advicenote='" + Trim(rsDebits!AdviceNote) + "' AND seqno=" + Str(rsDebits!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
    'If the above updates affect no rows and this is a pallett line,
    'then search for advicenote with /P suffix (old standard)
    If TotalRowsAffected = 0 And Left(rsDebits!analysiscode, 4) = Left(gconstZPALLETS, 4) Then
        TSQL = "UPDATE dbo_trnlogsp SET BPTheoLinevalGBP=" + Format(-DNLineVal, "#########0.00") & _
        ",modifdt='" + Str(Now()) + "' WHERE " & _
        "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) + " AND " & _
        "trxtype=7 AND advicenote='" + Trim(rsDebits!AdviceNote) + "/P' AND seqno=" + Str(rsDebits!seqno)
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
        TSQL = "UPDATE dbo_spcrdettmp SET BPTheoLinevalGBP=" + Format(-DNLineVal, "#########0.00") + ", modifdt='" + Str(Now()) + "' WHERE " & _
            "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
            "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
            "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) & _
            " AND advicenote='" + Trim(rsDebits!AdviceNote) + "/P' AND seqno=" + Str(rsDebits!seqno)
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
        'If the above updates affect no rows and this is a pallett line,
        'then search for mid(advicenote,3) with /P suffix (new standard)
        If TotalRowsAffected = 0 Then
            TSQL = "UPDATE dbo_trnlogsp SET BPTheoLinevalGBP=" + Format(-DNLineVal, "#########0.00") & _
            ",modifdt='" + Str(Now()) + "' WHERE " & _
            "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
            "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
            "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) + " AND " & _
            "trxtype=7 AND advicenote='" + Mid(rsDebits!AdviceNote, 3) + "/P' AND seqno=" + Str(rsDebits!seqno)
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
            TSQL = "UPDATE dbo_spcrdettmp SET BPTheoLinevalGBP=" + Format(-DNLineVal, "#########0.00") + ", modifdt='" + Str(Now()) + "' WHERE " & _
                "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
                "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
                "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) & _
                " AND advicenote='" + Mid(rsDebits!AdviceNote, 3) + "/P' AND seqno=" + Str(rsDebits!seqno)
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
        End If
    End If
    
    If TotalRowsAffected = 0 And (UCase(Trim(cmbReasons.Text)) <> "OVERCHARGE LETTER") Then
        'DON'T DISPLAY MESSAGE IF OVERCHARGE LETTER - NO SP CREDIT ROW WOULD EXIST!
        MsgBox "Cannot find any SP credit rows to update for advicenote '" + Trim(rsDebits!AdviceNote) + "'. Cannot update theoretical BP value", vbOKOnly, "PLEASE RECORD THIS MESSAGE CAREFULLY"
    End If
    
no_Updates:
    rsDebits.MoveNext
Loop

Unload BPDebitOrdMain

End Sub

Private Sub cmbOrders_Click()
clearBPGrid
PopulateInvList
End Sub

Private Sub cmbOrders_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cmbProducts.SetFocus

End Sub

Private Sub cmbProducts_Click()
Dim strTempLine As String
If Trim(cmbProducts) = "" Then Exit Sub
txtProdLine = Trim(Right(cmbProducts, 3))
strTempLine = Mid(cmbProducts, 61)
txtdealno = Trim(Left(Trim(strTempLine), 9))
populateBPgrid
End Sub

Private Sub cmbProducts_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If cmbSupplier.Enabled = True Then
    cmbSupplier.SetFocus
Else
    txtDocDate.SetFocus
End If

End Sub

Private Sub cmbReasons_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If txtAdviceNote.Enabled = True Then
    txtAdviceNote.SetFocus
Else
    txtDocDate.SetFocus
End If

End Sub

Private Sub cmbSupplier_Click()

Screen.MousePointer = 11

Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then
    MsgBox "cant find supplier"
    Exit Sub
End If

' get his tax rate and fill as many variables as you can !
Call getTaxActIndx(rsSupplier!taxschid)
txtTaxRate = gcurTXDTLPCT
SupplierTaxcode = rsSupplier!taxschid
txtTaxCode = Trim(rsSupplier!taxschid)
debittc = Trim(rsSupplier!taxschid)

' Populate supplier order recordset with all orders for this branch

qsql = "SELECT orderno FROM dbo_sop_header WHERE supplier='" + Left(cmbSupplier, 10) + "' AND " & _
    "branch='" + gstrBranchNumber + "'"
Set rsOrdHeaders = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsOrdHeaders.BOF And rsOrdHeaders.EOF Then
    MsgBox "There are no Orders on file for this supplier", vbOKOnly, "No data"
    Screen.MousePointer = 1
    Exit Sub
End If

' populate the orders combo
rsOrdHeaders.MoveFirst
cmbOrders.Clear
Do Until rsOrdHeaders.EOF
    cmbOrders.AddItem rsOrdHeaders!Orderno
    rsOrdHeaders.MoveNext
Loop
Screen.MousePointer = 1

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If cmbReasons.Enabled = True Then
    cmbReasons.SetFocus
Else
    txtDocDate.SetFocus
End If

End Sub

Private Sub Form_Load()
BPDBReady = False
BPDBComments = ""

If BPDBCalled = True Then
    cmbSupplier.AddItem SPCRSupplr
    cmbSupplier.AddItem SPCRHaulier
Else
    If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
        rsAllSuppliers.MoveFirst
        Do While Not rsAllSuppliers.EOF
            cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
            rsAllSuppliers.MoveNext
        Loop
    End If
End If

grdBPInv.Cols = 8
grdBPInv.Rows = 1
grdDebit.Cols = 8
grdDebit.Rows = 1

RestartForm
qsql = "SELECT * FROM tmp_bpcrdb"
Set rsDebits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

If bpDebitScreenCalled = True Then
    cmbSupplier = BPInvMain.cmbSupplier
    cmbReasons = "Overcharge Letter"
    cmbReasons.Enabled = False
    txtDocDate = Format(Now(), gconstDDMMYYYY)
    txtNetValue = ovcNet
    txtTaxvalue = ovcTax
    txtGrossValue = ovcGross
    txtNetValue.Enabled = False
    txtTaxvalue.Enabled = False
    txtGrossValue.Enabled = False
    cmbSupplier.Enabled = False
    cmbSupplier_Click
    cmbOrders.AddItem BPInvMain.txtAdviceNote
    cmbOrders = BPInvMain.txtAdviceNote
    cmbOrders_Click
End If

If DebitFromSvc = True Then
cmbSupplier = BPSvcInvMain.cmbSupplier
    cmbReasons = "Overcharge Letter"
    cmbReasons.Enabled = False
    txtDocDate = Format(Now(), gconstDDMMYYYY)
    txtNetValue = ovcNet
    txtTaxvalue = ovcTax
    txtGrossValue = ovcGross
    txtNetValue.Enabled = False
    txtTaxvalue.Enabled = False
    txtGrossValue.Enabled = False
    cmbSupplier.Enabled = False
    cmbSupplier_Click
    cmbOrders.AddItem rsBPInv!AdviceNote
    cmbOrders = rsBPInv!AdviceNote
    cmbOrders_Click
End If

If BPDBCalled = True Then
    txtDocDate = Format(Now(), gconstDDMMYYYY)
    Select Case SPCreditOrdMain.cmbCRReasons.ListIndex
    Case 0
        cmbReasons = SPCRReason0
    Case 1
        cmbReasons = SPCRReason1
    Case 2
        cmbReasons = SPCRReason2
    Case 3
        cmbReasons = SPCRReason3
    End Select
    cmbSupplier = Trim(SPCRSupplr)
    cmbSupplier_Click
    txtAdviceNote = Trim(SPCreditOrdMain.txtAdviceNote)
    For i = 1 To cmbOrders.ListCount
        If Trim(cmbOrders.List(i)) = Trim(SPCreditOrdMain.txtOrderPrefix) + Trim(SPCreditOrdMain.txtSPInvNo) Then
            cmbOrders = cmbOrders.List(i)
            Exit For
        End If
    Next i
    cmbOrders_Click
End If

BPDBReady = True

End Sub

Private Sub Form_Unload(Cancel As Integer)

Set rsDebits = Nothing

Set rsInvProdList = Nothing
Set rsInvSizeList = Nothing
End Sub

Private Sub grdBPInv_DblClick()

If Trim(cmbReasons = "") Then
    MsgBox "Please select a reason", vbOKOnly, "Required data"
    cmbReasons.SetFocus
    Exit Sub
End If

If Trim(txtAdviceNote) = "" Then
    MsgBox "Please enter an advice note number", vbOKOnly, "Required Data"
    txtAdviceNote.SetFocus
    Exit Sub
End If

rsInvSizeList.MoveFirst
rsInvSizeList.Move grdBPInv.Row - 1
BPDBSeqno = BPDBSeqno + 1
bpDBAdd = True
cmbSupplier.Enabled = False
cmbReasons.Enabled = False
txtDocDate.Enabled = False
txtAdviceNote.Enabled = False


BPDebitOrdSize2.Show vbModal
PopulateDebitGrid
End Sub


Sub RestartForm()

txtDocDate = Now()
TSQL = "DELETE * FROM tmp_bpcrdb"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
cmbSupplier.Enabled = True
cmbReasons.Enabled = True
txtDocDate.Enabled = True
txtAdviceNote.Enabled = True

BPDBSeqno = 0
txtDiscValue = 0
txtDiscPerc = 0
txtOrigNetval = 0
txtTaxvalue = 0
txtNetValue = 0
txtGrossValue = 0

Temp_BP_Db_No = "DBTmp"
btnsave.Enabled = True
End Sub
Sub PopulateInvList()

If Trim(cmbOrders) = "" Then Exit Sub

' Populate product list
qsql = "SELECT DISTINCT orderno,line,description1 FROM dbo_sop_lines WHERE " & _
    " orderno='" + Trim(cmbOrders) + "' AND comment_no=0 AND branch='" + gstrBranchNumber + "'"
Set rsInvProdList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        
cmbProducts.Clear
rsInvProdList.MoveLast
rsInvProdList.MoveFirst
Do While Not rsInvProdList.EOF
    cmbProducts.AddItem rsInvProdList!description1 + "  " + Trim(rsInvProdList!Orderno) + "        " + Trim(Str(rsInvProdList!Line))
    rsInvProdList.MoveNext
Loop

End Sub
Sub populateBPgrid()

Dim CallOffStr As String

CallOffStr = "9" + Trim(Str(DatePart("yyyy", Now()))) + Trim(Str(DatePart("m", Now()))) + Trim(Str(DatePart("d", Now())))
glngCallOffNo = Val(CallOffStr)

clearBPGrid

qsql = "SELECT dbo_sop_lines.*,dbo_sop_header.ordertype,dbo_sop_header.supplier, " & _
        "dbo_sop_header.works,dbo_sop_header.spcurncyid,dbo_sop_header.buyers_order, " & _
        "dbo_sop_header.salesperson1,dbo_sop_header.salesperson2,dbo_sop_header.salesperson3, " & _
        "dbo_sop_header.shipmthd,dbo_sop_header.origincountry,dbo_sop_header.vehicletype, " & _
        "dbo_sop_header.customer FROM dbo_sop_lines,dbo_sop_header WHERE " & _
        "dbo_sop_lines.orderno='" + Trim(cmbOrders) + "' AND " & _
        "dbo_sop_lines.line=" + txtProdLine + " AND comment_no=0 AND " & _
        "dbo_sop_lines.orderno=dbo_sop_header.orderno" & _
        " ORDER BY dbo_sop_lines.line"
Set rsInvSizeList = dbCM.OpenRecordset(qsql, dbOpenSnapshot) 'dbSQLPassThrough
    
If rsInvSizeList.BOF And rsInvSizeList.EOF Then Exit Sub
rsInvSizeList.MoveLast

If rsInvSizeList.RecordCount > 0 Then
    grdBPInv.AllowUserResizing = flexResizeColumns
    grdBPInv.Rows = rsInvSizeList.RecordCount + 1
    grdBPInv.FixedRows = 1
    grdBPInv.Cols = 9
    grdBPInv.ColWidth(0) = 1000
    grdBPInv.ColWidth(1) = 1000
    grdBPInv.ColWidth(2) = 1000
    grdBPInv.ColWidth(3) = 1000
    grdBPInv.ColWidth(4) = 1000
    grdBPInv.ColWidth(5) = 1000
    grdBPInv.ColWidth(6) = 1000
    grdBPInv.ColWidth(7) = 1000
    grdBPInv.ColWidth(8) = 1000
    grdBPInv.Row = 0
    grdBPInv.Col = 0
    grdBPInv.Text = "Order No"
    grdBPInv.Col = 1
    grdBPInv.Text = "Call Off"
    grdBPInv.Col = 2
    grdBPInv.Text = "Qty"
    grdBPInv.Col = 3
    grdBPInv.Text = "Goods"
    grdBPInv.Col = 4
    grdBPInv.Text = "Crane"
    grdBPInv.Col = 5
    grdBPInv.Text = "Banding"
    grdBPInv.Col = 6
    grdBPInv.Text = "Per"
    grdBPInv.Col = 7
    grdBPInv.Text = "Haulage"
    grdBPInv.Col = 8
    grdBPInv.Text = "Per"
    
    grdBPInv.Row = 0
    rsInvSizeList.MoveFirst
    Do While Not rsInvSizeList.EOF
        grdBPInv.Row = grdBPInv.Row + 1
        
        grdBPInv.Col = 0
        grdBPInv.Text = Trim(rsInvSizeList!Orderno)
        grdBPInv.Col = 1
        grdBPInv.Text = Trim(CallOffStr)
        grdBPInv.Col = 2
        grdBPInv.Text = Format(rsInvSizeList!qty, "########0.000")
        grdBPInv.Col = 3
        grdBPInv.Text = Format(rsInvSizeList!GoodsGBP, "########0.00")
        grdBPInv.Col = 4
        grdBPInv.Text = Format(rsInvSizeList!CraneGBP, "########0.00")
        grdBPInv.Col = 5
        grdBPInv.Text = Format(rsInvSizeList!BandGBP, "########0.00")
        grdBPInv.Col = 6
        grdBPInv.Text = Trim(rsInvSizeList!BPper)
        grdBPInv.Col = 7
        grdBPInv.Text = Format(rsInvSizeList!HaulGBP, "########0.00")
        grdBPInv.Col = 8
        grdBPInv.Text = Trim(rsInvSizeList!HaulPer)
        rsInvSizeList.MoveNext
    Loop
End If

End Sub

Sub clearBPGrid()

If grdBPInv.Rows > 0 Then
    grdBPInv.FixedRows = 0
End If
grdBPInv.Rows = 0
grdBPInv.Cols = 0

End Sub

Sub PopulateDebitGrid()
Dim totalNet As Currency

clearDebitGrid

qsql = "SELECT * FROM tmp_bpcrdb "
Set rsDebits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
If rsDebits.EOF And rsDebits.BOF Then Exit Sub

rsDebits.MoveLast
rsDebits.MoveFirst

grdDebit.AllowUserResizing = flexResizeColumns
grdDebit.Rows = rsDebits.RecordCount + 1
grdDebit.FixedRows = 1
grdDebit.Cols = 10
grdDebit.ColWidth(0) = 1000
grdDebit.ColWidth(1) = 1000
grdDebit.ColWidth(2) = 1000
grdDebit.ColWidth(3) = 1000
grdDebit.ColWidth(4) = 1000
grdDebit.ColWidth(5) = 1000
grdDebit.ColWidth(6) = 1000
grdDebit.ColWidth(7) = 1000
grdDebit.ColWidth(8) = 1000
grdDebit.ColWidth(9) = 1200
grdDebit.Row = 0
grdDebit.Col = 0
grdDebit.Text = "Advice Note"
grdDebit.Col = 1
grdDebit.Text = "Order No"
grdDebit.Col = 2
grdDebit.Text = "Call Off"
grdDebit.Col = 3
grdDebit.Text = "Plot"
grdDebit.Col = 4
grdDebit.Text = "Qty"
grdDebit.Col = 5
grdDebit.Text = "Goods"
grdDebit.Col = 6
grdDebit.Text = "Crane"
grdDebit.Col = 7
grdDebit.Text = "Banding"
grdDebit.Col = 8
grdDebit.Text = "Haulage"
grdDebit.Col = 9
grdDebit.Text = "Total"


txtCalcNet = Format(0, "########0.00")
txtCalcTax = Format(0, "########0.00")
txtCalcGross = Format(0, "########0.00")

totalNet = 0#

rsDebits.MoveFirst
Do While Not rsDebits.EOF
    grdDebit.Row = grdDebit.Row + 1
    
    grdDebit.Col = 0
    grdDebit.Text = Trim(rsDebits!AdviceNote)
    grdDebit.Col = 1
    grdDebit.Text = Trim(rsDebits!Orderno)
    grdDebit.Col = 2
    grdDebit.Text = Trim(Str(rsDebits!coff_no))
    grdDebit.Col = 3
    grdDebit.Text = IIf(IsNull(rsDebits!Plot), "", rsDebits!Plot)
    grdDebit.Col = 4
    grdDebit.Text = Format(rsDebits!qty, "#########0.000")
    grdDebit.Col = 5
    grdDebit.Text = Format(rsDebits!Goodslinevalgbp, "#########0.00")
    grdDebit.Col = 6
    grdDebit.Text = Format(rsDebits!cranelinevalgbp, "#########0.00")
    grdDebit.Col = 7
    grdDebit.Text = Format(rsDebits!bandlinevalgbp, "#########0.00")
    grdDebit.Col = 8
    grdDebit.Text = Format(rsDebits!haullinevalgbp, "#########0.00")
    grdDebit.Col = 9
    grdDebit.Text = Format(rsDebits!Goodslinevalgbp + rsDebits!cranelinevalgbp + rsDebits!bandlinevalgbp + rsDebits!haullinevalgbp, "#########0.00")
    
    totalNet = totalNet + CCur(grdDebit.Text)
   
    rsDebits.MoveNext
Loop

txtCalcNet = Format(totalNet, "#########0.00")
txtCalcTax = Format(CCur(totalNet) * (CCur(txtTaxRate) / 100), "########0.00")
txtCalcGross = Format(CCur(txtCalcNet) + CCur(txtCalcTax), "########0.00")

End Sub

Sub clearDebitGrid()

If grdDebit.Rows > 0 Then
    grdDebit.FixedRows = 0
End If
grdDebit.Rows = 0
grdDebit.Cols = 0

End Sub

Sub SaveDebitNote()


End Sub

Private Sub txtAdviceNote_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtDocDate.SetFocus

End Sub

Private Sub txtAdviceNote_LostFocus()
txtAdviceNote = UCase(txtAdviceNote)
End Sub

Private Sub txtDocDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtOrigNetval.SetFocus

End Sub

Private Sub txtOrigNetval_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtDiscPerc.SetFocus

End Sub

Private Sub txtOrigNetval_LostFocus()
If Not IsNumeric(txtOrigNetval) Then
    txtOrigNetval = 0
End If

RecalcInvvals
End Sub
Private Sub txtDiscPerc_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtDiscValue.SetFocus

End Sub

Private Sub txtDiscPerc_LostFocus()
If Not IsNumeric(txtDiscPerc) Then
    txtDiscPerc = 0
End If

RecalcInvvals

End Sub

Private Sub txtDiscValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If txtNetValue.Enabled = True Then
    txtNetValue.SetFocus
Else
    txtTaxvalue.SetFocus
End If

End Sub

Private Sub txtDiscValue_LostFocus()
If Not IsNumeric(txtDiscValue) Then
    txtDiscValue = 0
End If

txtNetValue = CCur(txtOrigNetval) - txtDiscValue

End Sub
Private Sub txtNetValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtTaxvalue.SetFocus

End Sub

Private Sub txtNetValue_LostFocus()
If Val(txtNetValue) = 0 Then
    txtNetValue = 0
End If
End Sub

Private Sub txtTaxValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtGrossValue.SetFocus

End Sub

Private Sub txtTaxValue_LostFocus()
If Val(txtTaxvalue) = 0 Then
    txtTaxvalue = 0
End If
End Sub

Private Sub txtGrossValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
cmbOrders.SetFocus

End Sub

Private Sub txtGrossvalue_LostFocus()
If Val(txtGrossValue) = 0 Then
    txtGrossValue = 0
End If

If Not IsNumeric(txtNetValue) Then
    MsgBox "Please enter a figure for Nett Value", vbOKOnly, "Required data"
    txtNetValue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtTaxvalue) Then
    MsgBox "Please enter a figure for VAT Value", vbOKOnly, "Required data"
    txtTaxvalue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtGrossValue) Then
    MsgBox "Please enter a figure for Gross Value", vbOKOnly, "Required data"
    txtGrossValue.SetFocus
    Exit Sub
End If

If CCur(txtNetValue) + CCur(txtTaxvalue) <> CCur(txtGrossValue) Then
    MsgBox "The supplier's net plus tax values do not equal the gross value entered. The transaction cannot be saved like this.", vbOKOnly, "Bad Data"
    Exit Sub
End If

End Sub

Sub RecalcInvvals()

txtDiscValue = Format(CCur(txtOrigNetval) * (CCur(txtDiscPerc) / 100), "########0.00")
txtNetValue = Format(CCur(txtOrigNetval) - CCur(txtDiscValue), "########0.00")

End Sub

