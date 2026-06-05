VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPFreeCRMain 
   Caption         =   "Enter Freeform BP Credit"
   ClientHeight    =   7620
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6255
   Icon            =   "BPFreeCRMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   6255
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtSalesSplit2 
      Height          =   315
      Left            =   1380
      TabIndex        =   42
      Top             =   5535
      Width           =   1695
   End
   Begin VB.ComboBox cmbSalesperson3 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   40
      Top             =   4755
      Width           =   4770
   End
   Begin VB.ComboBox cmbSalesperson2 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   4455
      Width           =   4770
   End
   Begin VB.ComboBox cmbSalesperson1 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   4155
      Width           =   4770
   End
   Begin VB.ComboBox cboProductCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   37
      Top             =   2280
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cboProductCategoryCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   38
      Top             =   1980
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cboProductName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   2280
      Width           =   1695
   End
   Begin VB.ComboBox cboProductCategoryName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   1980
      Width           =   1695
   End
   Begin VB.ComboBox cboProductGroupCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   39
      Top             =   1680
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cboProductGroupName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1680
      Width           =   1695
   End
   Begin VB.TextBox txtCreditNoteNo 
      Height          =   315
      Left            =   1380
      MaxLength       =   10
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
   Begin VB.TextBox txtSalesSplit 
      Height          =   315
      Left            =   1380
      TabIndex        =   14
      Top             =   5235
      Width           =   1695
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   4800
      TabIndex        =   19
      Top             =   7185
      Width           =   1335
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Save && Post"
      Height          =   315
      Left            =   3360
      TabIndex        =   18
      Top             =   7185
      Width           =   1335
   End
   Begin VB.TextBox txtGrossValue 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   17
      Top             =   6750
      Width           =   1695
   End
   Begin VB.TextBox txtVATValue 
      Height          =   315
      Left            =   1380
      TabIndex        =   16
      Top             =   6450
      Width           =   1695
   End
   Begin VB.TextBox txtNetValue 
      Height          =   315
      Left            =   1380
      TabIndex        =   15
      Top             =   6150
      Width           =   1695
   End
   Begin VB.TextBox txtDescription3 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   11
      Top             =   3720
      Width           =   4770
   End
   Begin VB.TextBox txtDescription2 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   10
      Top             =   3420
      Width           =   4770
   End
   Begin VB.TextBox txtDescription1 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   9
      Top             =   3120
      Width           =   4770
   End
   Begin VB.TextBox txtAnalysisCode 
      Height          =   315
      Left            =   4440
      MaxLength       =   10
      TabIndex        =   21
      Top             =   2700
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtProductCode 
      Height          =   315
      Left            =   1380
      MaxLength       =   12
      TabIndex        =   8
      Top             =   2700
      Width           =   1695
   End
   Begin VB.TextBox txtTaxRate 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4440
      TabIndex        =   4
      Top             =   1110
      Width           =   1695
   End
   Begin VB.ComboBox cmbTaxes 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1110
      Width           =   1695
   End
   Begin VB.TextBox txtTMInvoiceNo 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   20
      Top             =   120
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cmbSuppliers 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   690
      Width           =   4770
   End
   Begin MSMask.MaskEdBox txtCreditNoteDate 
      Height          =   315
      Left            =   4440
      TabIndex        =   1
      Top             =   120
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.TextBox txtAddressCode 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4455
      TabIndex        =   36
      Top             =   690
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label16 
      Caption         =   "Sales Split 2(%):"
      Height          =   255
      Left            =   120
      TabIndex        =   43
      Top             =   5580
      Width           =   1200
   End
   Begin VB.Label Label2 
      Caption         =   "Salesperson 3:"
      Height          =   255
      Left            =   120
      TabIndex        =   41
      Top             =   4800
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "Supplier Credit:"
      Height          =   255
      Left            =   120
      TabIndex        =   35
      Top             =   165
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Sales Split (%):"
      Height          =   255
      Left            =   120
      TabIndex        =   34
      Top             =   5280
      Width           =   1035
   End
   Begin VB.Line Line3 
      X1              =   -120
      X2              =   10000
      Y1              =   6000
      Y2              =   6000
   End
   Begin VB.Line Line2 
      X1              =   -120
      X2              =   10000
      Y1              =   1545
      Y2              =   1545
   End
   Begin VB.Line Line1 
      X1              =   -120
      X2              =   10000
      Y1              =   555
      Y2              =   555
   End
   Begin VB.Label Label13 
      Caption         =   "Gross Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   33
      Top             =   6795
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "VAT Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   32
      Top             =   6495
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Salesperson 2:"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   4500
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Salesperson 1:"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   4200
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Net Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   6195
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description:"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   3165
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Brick Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   2745
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Product Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   1725
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Rate:"
      Height          =   255
      Left            =   3390
      TabIndex        =   25
      Top             =   1155
      Width           =   615
   End
   Begin VB.Label Label4 
      Caption         =   "Tax Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   24
      Top             =   1155
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Credit Date:"
      Height          =   255
      Left            =   3390
      TabIndex        =   23
      Top             =   165
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier:"
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   735
      Width           =   735
   End
End
Attribute VB_Name = "BPFreeCRMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub btnAdd_Click()

' Creates
'   Dynamics BP credit note in its own batch
'   Trnlogbp record
'   trnlogsp record for zero SP

If Not Is_OK Then Exit Sub
    
' suffix supplier code to make the suppliers credit note number unique
txtCreditNoteNo = UCase(txtCreditNoteNo) ' 30/11/05
gconstCREDITNoteNo = Trim(txtCreditNoteNo) & Left(cmbSuppliers, 5)
Call getPMMstrCNTRLNUM(gconstCREDITNoteNo)
If OK Then
    MsgBox "Voucher " & Trim(gconstCREDITNoteNo) & " already exists", , "Cannot create credit note"
    Exit Sub
End If

btnAdd.Enabled = False
Screen.MousePointer = 11

gstrDocnumbr = gstrBranchLetters + "/" + Trim(txtCreditNoteNo)
' check that the new  docnumbr is unique
Call getPMMstrDOCNUMBR(gstrDocnumbr)
If OK Then
    MsgBox "Docnumbr " & Trim(gstrDocnumbr) & " already exists", , "Cannot create credit note"
    Exit Sub
End If

' get next Batch number for this branch
Call getSysNos("BPBN" & gstrBranchNumber)
gstrBatchNumber = "BPB" + gstrBranchNumber + "/" + Trim(Str(rsSysNos!numval))
Call incrementSysNos("BPBN" & gstrBranchNumber)
   
' getsupplier was called by supplier_click
gstrTaxDtlID = Trim(cmbTaxes)

' set gintECTRX
Call setIntrastat(rsSupplier!Txrgnnum, Left(cmbSuppliers, 10))
' override the intrastat flag so no intrastat ever created for a credit note
' because we never return goods
gintECTRX = 0

gstrCURNCYID = "GBP"
Call getCurrency(gstrCURNCYID)

' round and apply last check
gcurnetgbp = CCur(Format(txtNetValue, "########0.00"))
gcurtaxgbp = CCur(Format(txtVATValue, "########0.00"))
gcurgrossgbp = CCur(Format(txtGrossValue, "########0.00"))
If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
    MsgBox "Invoice GBP doesn't add up", , "Cant save"
    Exit Sub
End If
gcurNetCurncy = gcurnetgbp
gcurTaxCurncy = gcurtaxgbp
gcurGrossCurncy = gcurgrossgbp
If gcurNetCurncy + gcurTaxCurncy <> gcurGrossCurncy Then
    MsgBox "Invoice Currency doesn't add up", , "Cant save"
    Exit Sub
End If

gdtmTaxDate = CDate(Format(txtCreditNoteDate, gconstDDMMYYYY))
' set due date
gdtmDueDate = gdtmTaxDate

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkOrderNumber As String
Dim wrkSalespersonCode As String
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkOrderNumber = ""
        wrkSalespersonCode = cmbSalesperson1
        wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPFreeCRMain.btnAdd_Click" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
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

' BATCH_HEADER Record
Call createBatchHeader(Now, gconstPMSource, gstrBatchNumber, gconstPMSeries, "LCA", 1, gcurgrossgbp)

'PM_KEY_MSTR Record
Call createPMkeyMstr(gconstCREDITNoteNo, gconstPMdoctypeCreditNote, Left(cmbSuppliers, 10), gstrDocnumbr, gdtmTaxDate)

'PM_TRANSACTION_WORK Record
Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, gconstCREDITNoteNo, "Freeform Credit Note", Left(cmbSuppliers, 10), gstrDocnumbr, gconstPMdoctypeCreditNote, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)

glngSequenceNumber = 0
'PM_DISTRIBUTION_WORK_OPEN Purchase Value Record
Call createPMDistribution(DBName, gconstCREDITNoteNo, gcurnetgbp, 0, gcurNetCurncy, 0, PurchActIndx, Left(cmbSuppliers, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)

'PM_DISTRIBUTION_WORK_OPEN Purchase Tax Record
Call createPMDistribution(DBName, gconstCREDITNoteNo, gcurtaxgbp, 0, gcurTaxCurncy, 0, glngTaxActIndx, Left(cmbSuppliers, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)

'PM_DISTRIBUTION_WORK_OPEN Creditor Balance Record
Call createPMDistribution(DBName, gconstCREDITNoteNo, 0, gcurgrossgbp, 0, gcurGrossCurncy, CreditorActIndx, Left(cmbSuppliers, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)

'PM_TAX_WORK Record
Call createPMTax(gconstCREDITNoteNo, gconstPMdoctypeCreditNote, Left(cmbSuppliers, 10), gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)


'VAT_INTRA_WORK Record

'**********************************************************************************************

' create a new line in trnlogbp

TSQL = "INSERT INTO dbo_trnlogbp (DynBchNum,SupplierInvoiceNo,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
"OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
"CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
"ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
"GoodsEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments" & _
",CraneLinevalGBP, BandLinevaGBP, HaulLinevalGBP) VALUES (" & _
"'" + gstrBatchNumber + "'," & _
"'" + Trim(txtCreditNoteNo) + "','" + Format(txtCreditNoteDate, gconstDDMMYYYY) + "',"
TSQL = TSQL + Str(txtSalesSplit) + "," + Str(txtSalesSplit2) + "," & _
"'" + Trim(gstrBranchNumber) + "'," & _
"'X'," & _
"'" + Trim(gconstCREDITNoteNo) + "'," & _
"'" + Trim(gstrDocnumbr) + "'," & _
"'" + Trim(gconstCREDITNoteNo) + "'," & _
"'" + gstrDummyOrder + "'," & _
Trim(Str(0)) + "," & _
"'0',0,0,0,"
TSQL = TSQL + "7," & _
"''," & _
"''," & _
"'" + Trim(Left(cmbSuppliers, 10)) + "'," & _
"'" + Trim(Left(cmbSuppliers, 10)) + "'," & _
"''," & _
"0," & _
"'" + txtProductCode + "'," & _
"''," & _
"'" + txtAnalysisCode + "'," & _
"""" + txtdescription1 + """" + "," & _
"'" + txtdescription2 + "'," & _
"'" + txtdescription3 + "'," & _
Format(txtNetValue, "#########0.00") + "," + Format(txtNetValue, "#########0.00") + ",0,"
TSQL = TSQL + "'l/sum'," & _
"'l/sum'," & _
Str(-1) + "," & _
Format(0, "#########0.00") + "," & _
Format(-txtNetValue, "#########0.00") + "," + Format(-txtNetValue, "#########0.00") + ",0," & _
Str(0) + "," & _
"''," & _
"''," & _
"''," & _
"''," & _
"'" + Left(cmbSalesperson1, 3) + "'," & _
"'" + Left(cmbSalesperson2, 3) + "'," & _
"'" + Left(cmbSalesperson3, 3) + "'," & _
"''," & _
"0," & _
"''," & _
"''," & _
"''," & _
"''," & _
"'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
TSQL = TSQL + "''," & _
"''," & _
"'Freeform Credit Note'," & _
"0," & _
"0," & _
"0)"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' create a new line in trnlogsp

Dim TempInvoiceNumber As String
Dim TempCustBO As String
Dim TempCustSC As String
Dim TempContO As String
Dim TempContA As String
Dim TempContBO As String
Dim TempContSC As String
Dim TempDelAddrCode As String
'Call NewDataForTrnlogsp(gstrDummyOrder, "0", TempCustBO, TempCustSC, TempContO, TempContA, TempContBO, TempContSC)

'NEW TRNLOGSP FIELDS
 TSQL$ = "INSERT INTO dbo_trnlogsp ( "
 TSQL$ = TSQL$ & "BRANCH,ORDERTYPE,TMINVOICENO,TMINVOICEDATE,DELIVERYDATE,"
 TSQL$ = TSQL$ & "ADVICENOTE,ORDERNO,LINE,REV,COFF_NO,"
 TSQL$ = TSQL$ & "COFF_SUFFIX,SEQNO,TRXTYPE,CUSTOMERCODEORIGINAL,CUSTOMERCODEAMENDED,"
 TSQL$ = TSQL$ & "CustomerBuyingOffice,CustomerSupplyChain,ContractorOriginal,ContractorAmended,ContractorBuyingOffice,ContractorSupplyChain,DelAddrcode,"
 TSQL$ = TSQL$ & "SUPPLIERCODEORIGINAL,SUPPLIERCODEAMENDED,WORKS,TMBRICKYARD,PRODCODE,"
 TSQL$ = TSQL$ & "SIZESHAPE,ANALYSISCODE,DESC1,DESC2,DESC3,"
 TSQL$ = TSQL$ & "SPGBP,SPORDERCURNCYID,SPEUR,PER,QTY,"
 TSQL$ = TSQL$ & "BPTHEOLINEVALGBP,SPLINEVALGBP,SPLINEVALCURN,SPLINEVALEUR,SPDISC,"
 TSQL$ = TSQL$ & "SPDISCVALGBP,SPDISCVALCURN,SPDISCVALEUR,SPCURRENCY,GOODSMOVED,"
 TSQL$ = TSQL$ & "DORE,PLOT,LIFTSTAGE,BUYERSORDER,SALESPERSON1,"
 TSQL$ = TSQL$ & "SALESPERSON2,SALESPERSON3,TMSPECIFIER,WEIGHTINKG,SHIPMTHD,ORIGINCOUNTRY,"
 TSQL$ = TSQL$ & "VEHICLETYPE,CREATDDT,CREATDBY,MODIFDT,MODIFBY,"
 TSQL$ = TSQL$ & "CREDITREASON,CREDITTMINVOICENO,SALESSPLIT,SALESSPLIT2,DYNBCHNUM)"
 
 TSQL$ = TSQL$ & " VALUES ("
 
 TSQL$ = TSQL$ & "'" & gstrBranchNumber & "'," ' branch
 TSQL$ = TSQL$ & "'X',"
 TSQL$ = TSQL$ & "'" & Trim(gconstCREDITNoteNo) & "'," ' tminvoiceno
 TSQL$ = TSQL$ & "'" & Format(txtCreditNoteDate, gconstDDMMYYYY) & "'," ' tminvoicedate
 TSQL$ = TSQL$ & "'" & Format(txtCreditNoteDate, gconstDDMMYYYY) & "'," ' delivery date
 
 TSQL$ = TSQL$ & "'" & Trim(gconstCREDITNoteNo) & "'," ' advicenote
 TSQL$ = TSQL$ & "'" & gstrDummyOrder & "',"
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "'999',"
 TSQL$ = TSQL$ & "0,"
 
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "11," ' trxtype
 TSQL$ = TSQL$ & "''," ' customercodeoriginal
 TSQL$ = TSQL$ & "''," ' customercodeamended
 
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'',"
 
 TSQL$ = TSQL$ & "'" & Left(cmbSuppliers, 10) & "'," ' suppliercodeoriginal
 TSQL$ = TSQL$ & "'" & Left(cmbSuppliers, 10) & "'," ' suppliercodeamended
 TSQL$ = TSQL$ & "'',"                              ' works
 TSQL$ = TSQL$ & "false,"                           ' tmbrickyard
 TSQL$ = TSQL$ & "'',"                              ' productcode
  
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'" & txtAnalysisCode & "',"
 TSQL$ = TSQL$ & "'" & txtdescription1 & "',"
 TSQL$ = TSQL$ & "'" & txtdescription2 & "',"
 TSQL$ = TSQL$ & "'" & txtdescription3 & "',"
 
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "'l/sum',"
 TSQL$ = TSQL$ & "0," ' qty
 
 TSQL$ = TSQL$ & Format(-txtNetValue, "########0.00") & "," ' bptheolinevalgbp
 TSQL$ = TSQL$ & "0," ' splinevalgbp
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "0,"
 
 TSQL$ = TSQL$ & "0," ' spdiscvalgbp
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "0,"
 TSQL$ = TSQL$ & "'GBP'," ' SPcurrency
 TSQL$ = TSQL$ & "false," ' goodsmoved
 
 TSQL$ = TSQL$ & "'D',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "'" & Trim(Left(cmbSalesperson1, 3)) & "',"
 
 TSQL$ = TSQL$ & "'" & Trim(Left(cmbSalesperson2, 3)) & "',"
 TSQL$ = TSQL$ & "'" & Trim(Left(cmbSalesperson3, 3)) & "',"
 TSQL$ = TSQL$ & "'',"
 TSQL$ = TSQL$ & "0," ' weightinkg
 TSQL$ = TSQL$ & "''," ' shipmthd
 TSQL$ = TSQL$ & "'UNITED KINGDOM',"
 
 TSQL$ = TSQL$ & "'ARTIC',"
 TSQL$ = TSQL$ & "'" & Now & "',"
 TSQL$ = TSQL$ & "'" & DBUser & "',"
 TSQL$ = TSQL$ & "'" & Now & "',"
 TSQL$ = TSQL$ & "'" & DBUser & "',"
 
 TSQL$ = TSQL$ & "4,"
 TSQL$ = TSQL$ & "''," ' credittminvoiceno
 TSQL$ = TSQL$ & txtSalesSplit & "," & txtSalesSplit2 & ","
 TSQL$ = TSQL$ & "'" & gstrBatchNumber & "'" ' dynbchnum
 
 TSQL$ = TSQL$ & ")"

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

MsgBox "Credit Note Posted in Batch number:" + Trim(gstrBatchNumber), vbOKOnly, "Posting Complete"

Screen.MousePointer = 1
Unload BPFreeCRMain
End Sub

Private Sub btncancel_Click()
Unload BPFreeCRMain
End Sub


Private Sub cboProductCategoryName_Click()

Dim rsProducts As Recordset

cboProductCategoryCode.ListIndex = cboProductCategoryName.ListIndex
DoEvents

cboProductCode.Clear
cboProductName.Clear

qsql = "SELECT prodLetter, prodAnalCode, prodAnalName FROM dbo_ProductAnalysisCodes"
qsql = qsql & " WHERE prodGroup = " & cboProductCategoryCode
qsql = qsql & " ORDER BY prodLetter, prodAnalCode"
Set rsProducts = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
Do While Not rsProducts.EOF
cboProductCode.AddItem Trim(rsProducts!prodLetter) & Trim(rsProducts!prodAnalCode)
cboProductName.AddItem Trim(rsProducts!prodAnalName)
rsProducts.MoveNext
Loop
Set rsProducts = Nothing

If cboProductName.ListCount = 0 Then
    Select Case cboProductGroupName & "/" & cboProductCategoryName
        Case "BRICKS/Bricks"
            cboProductCode.AddItem "B"
            cboProductName.AddItem "Bricks"
        Case "BRICKS/Other"
            cboProductCode.AddItem "B"
            cboProductName.AddItem "Other Bricks"
        Case "CLADDING/Other"
            cboProductCode.AddItem "L"
            cboProductName.AddItem "Other Cladding"
        Case "ROOFING/Other"
            cboProductCode.AddItem "T"
            cboProductName.AddItem "Other Roofing"
        Case "WEATHERBOARD/Other"
            cboProductCode.AddItem "W"
            cboProductName.AddItem "Other Weatherboard"
        Case "TIMBER/Other"
            cboProductCode.AddItem "E"
            cboProductName.AddItem "Other Timber"
    End Select
End If

If cboProductName.ListCount = 1 Then
cboProductName.ListIndex = 0
Else
    cboProductName.ListIndex = -1
End If

End Sub

Private Sub cboProductGroupName_Click()

Dim rsProductCategories As Recordset
Dim TempProductCategoryCode As Long

cboProductGroupCode.ListIndex = cboProductGroupName.ListIndex
DoEvents

cboProductCategoryCode.Clear
cboProductCategoryName.Clear

cboProductCode.Clear
cboProductName.Clear

TempProductCategoryCode = cboProductGroupCode + 100

'NEW PRODUCT CODES
qsql = "SELECT Code, Description FROM dbo_SalesAnalysisCodes"
qsql = qsql & " WHERE Code > " & cboProductGroupCode
qsql = qsql & " AND Code < " & TempProductCategoryCode
qsql = qsql & " ORDER BY Code"
Set rsProductCategories = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
Do While Not rsProductCategories.EOF
cboProductCategoryCode.AddItem Trim(rsProductCategories!Code)
cboProductCategoryName.AddItem Trim(rsProductCategories!Description)
rsProductCategories.MoveNext
Loop
Set rsProductCategories = Nothing

End Sub

Private Sub cboProductName_Click()

cboProductCode.ListIndex = cboProductName.ListIndex
DoEvents

txtAnalysisCode = cboProductCode

If cboProductName = "Bricks" Then
txtProductCode.Enabled = True
Else
    txtProductCode.Enabled = False
End If

End Sub

Private Sub cmbSalesperson1_Click()

If cmbSalesperson2.ListIndex < 0 Then  'temporary
cmbSalesperson2.ListIndex = cmbSalesperson1.ListIndex
cmbSalesperson3.ListIndex = cmbSalesperson1.ListIndex
txtSalesSplit = "100"
txtSalesSplit2 = "0"
DoEvents
End If

'cmbSalesperson2.ListIndex = cmbSalesperson1.ListIndex
'cmbSalesperson3.ListIndex = cmbSalesperson1.ListIndex

End Sub

Private Sub cmbSalesperson2_Click()

If cmbSalesperson3.ListIndex < 0 Then  'temporary
cmbSalesperson3.ListIndex = cmbSalesperson2.ListIndex
txtSalesSplit = "100"
txtSalesSplit2 = "0"
DoEvents
End If


End Sub

Private Sub cmbSuppliers_Click()
If Trim(cmbSuppliers) = "" Then Exit Sub

Call getSupplier(Left(cmbSuppliers, 10))
cmbTaxes = Trim(rsSupplier!taxschid)
txtAddressCode = Trim(rsSupplier!vadcdtro)

' now display the taxrate for this schedule
Call getTaxActIndx(Trim(rsSupplier!taxschid))
txtTaxRate = gcurTXDTLPCT


End Sub


Private Sub cmbTaxes_Click()
Call getTaxActIndx(cmbTaxes)
If Not OK Then Exit Sub
txtTaxRate = gcurTXDTLPCT

RecalcVals
End Sub

Private Sub Form_Load()

Dim rsProductGroups As Recordset

qsql = "SELECT slprsnid,slprsnfn,sprsnsln FROM RM00301"
qsql = qsql & " WHERE SALSTERR <> '01'"
qsql = qsql & " ORDER BY slprsnid"
Set rsSalesPeople = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSalesPeople.EOF And rsSalesPeople.BOF Then
    cmbSalesperson1.AddItem "<None>"
    cmbSalesperson1 = "<None>"
    cmbSalesperson2.AddItem "<None>"
    cmbSalesperson2 = "<None>"
    cmbSalesperson3.AddItem "<None>"
    cmbSalesperson3 = "<None>"
Else
    'cmbSalesperson1.AddItem "<None>"
    'cmbSalesperson1 = "<None>"
    'cmbSalesperson2.AddItem "<None>"
    'cmbSalesperson2 = "<None>"
    'rsSalesPeople.MoveLast
    'rsSalesPeople.MoveFirst
    Do While Not rsSalesPeople.EOF
        cmbSalesperson1.AddItem Trim(rsSalesPeople!SLPRSNID) + "  " + Trim(rsSalesPeople!slprsnfn) + " " + Trim(rsSalesPeople!sprsnsln)
        cmbSalesperson2.AddItem Trim(rsSalesPeople!SLPRSNID) + "  " + Trim(rsSalesPeople!slprsnfn) + " " + Trim(rsSalesPeople!sprsnsln)
        cmbSalesperson3.AddItem Trim(rsSalesPeople!SLPRSNID) + "  " + Trim(rsSalesPeople!slprsnfn) + " " + Trim(rsSalesPeople!sprsnsln)
        rsSalesPeople.MoveNext
    Loop
End If

txtNetValue = Format(0, "##0.00")
txtVATValue = Format(0, "##0.00")
txtGrossValue = Format(0, "##0.00")
txtSalesSplit = Format(100, "#####0")
txtSalesSplit2 = Format(0, "#####0")

' populate the suppliers combo
If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSuppliers.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        rsAllSuppliers.MoveNext
    Loop
End If

txtCreditNoteDate = Format(Now, gconstDDMMYYYY)

' populate the tax rates combo

' 11/08/10 populate cmbtaxes with all tax codes

For i = 1 To UBound(garrTaxCodes)
    If Trim(garrTaxCodes(i)) = "UKOUTPUT17.5" Then GoTo next_code ' replaced by UKOUTPUT17.5%
    If garrTXDTLTYP(i) <> 2 Then GoTo next_code
    cmbTaxes.AddItem Trim(garrTaxCodes(i))
    ' store the index for this tax rate so we can find the rate and actindex later
    cmbTaxes.ItemData(cmbTaxes.NewIndex) = i
next_code:
  
Next i

'NEW PRODUCT CODES
qsql = "SELECT Code, Description FROM dbo_SalesAnalysisCodes"
qsql = qsql & " WHERE Code LIKE '*00*'"
qsql = qsql & " ORDER BY Code"
Set rsProductGroups = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'qsql = "SELECT prodLetter, prodAnalCode, prodAnalName FROM dbo_ProductAnalysisCodes"
'qsql = qsql & " ORDER BY prodLetter, prodAnalCode"
'Set rsProductGroups = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
Do While Not rsProductGroups.EOF
cboProductGroupCode.AddItem Trim(rsProductGroups!Code)
cboProductGroupName.AddItem Trim(rsProductGroups!Description)
rsProductGroups.MoveNext
Loop
Set rsProductGroups = Nothing

End Sub


Private Sub txtCreditNoteNo_LostFocus()
txtCreditNoteNo = UCase(Trim(txtCreditNoteNo))
End Sub


Private Sub txtNetValue_GotFocus()

ActiveControl.SelStart = 0
ActiveControl.SelLength = Len(ActiveControl)

End Sub

Private Sub txtNetValue_LostFocus()

RecalcVals

End Sub

Sub RecalcVals()
If IsNumeric(txtNetValue) And IsNumeric(txtVATValue) Then
    txtNetValue = Format(txtNetValue, "#########0.00")
    txtVATValue = Format(txtVATValue, "#########0.00")
    txtGrossValue = Format(CCur(txtNetValue) + CCur(txtVATValue), "#########0.00")
Else
    txtGrossValue = Format(0, "######0.00")
End If

End Sub

Function Is_OK()

RecalcVals

Is_OK = False

If CheckSalesperson(Trim(Left(cmbSalesperson1, 3)), CInt(gstrBranchNumber)) = False Then
MsgBox "Salesperson 1 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
cmbSalesperson1.SetFocus
Is_OK = False
Exit Function
ElseIf OtherBranch = True Then
If MsgBox("Salesperson1 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
"There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
cmbSalesperson1.SetFocus
Is_OK = False
Exit Function
End If
End If

If CheckSalesperson(Trim(Left(cmbSalesperson2, 3)), CInt(gstrBranchNumber)) = False Then
MsgBox "Salesperson 2 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
cmbSalesperson2.SetFocus
Is_OK = False
Exit Function
ElseIf OtherBranch = True Then
If MsgBox("Salesperson2 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
"There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
cmbSalesperson2.SetFocus
Is_OK = False
Exit Function
End If
End If

If CheckSalesperson(Trim(Left(cmbSalesperson3, 3)), CInt(gstrBranchNumber)) = False Then
MsgBox "Salesperson 3 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
cmbSalesperson3.SetFocus
Is_OK = False
Exit Function
ElseIf OtherBranch = True Then
If MsgBox("Salesperson3 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
"There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
cmbSalesperson3.SetFocus
Is_OK = False
Exit Function
End If
End If

If verify_string(Trim(txtdescription1), Me.Caption) = False Then
txtdescription1.SetFocus
Is_OK = False
Exit Function
End If

If verify_string(Trim(txtdescription2), Me.Caption) = False Then
txtdescription2.SetFocus
Is_OK = False
Exit Function
End If

If verify_string(Trim(txtdescription3), Me.Caption) = False Then
txtdescription3.SetFocus
Is_OK = False
Exit Function
End If

If Not IsDate(txtCreditNoteDate) Then
MsgBox "Please enter a valid Credit Note Date", vbOKOnly, "Required Data"
txtCreditNoteDate.SetFocus
Is_OK = False
Exit Function
End If

If Trim(cmbSuppliers) = "" Then
MsgBox "Please select a supplier", vbOKOnly, "Required Data"
cmbSuppliers.SetFocus
Is_OK = False
Exit Function
End If

If Trim(cmbTaxes) = "" Then
MsgBox "Please select a Tax Code", vbOKOnly, "Required Data"
cmbTaxes.SetFocus
Is_OK = False
Exit Function
End If

If Not IsNumeric(txtSalesSplit) Then
MsgBox "Please enter a valid Sales Split value", vbOKOnly, "Required Data"
txtSalesSplit.SetFocus
Is_OK = False
Exit Function
End If

If Int(txtSalesSplit) < 0 Or Int(txtSalesSplit) > 100 Then
MsgBox "Please enter a figure between 0 and 100 for Sales Split", vbOKOnly, "Invalid input"
txtSalesSplit.SetFocus
Is_OK = False
Exit Function
End If

If Not IsNumeric(txtSalesSplit2) Then
MsgBox "Please enter a valid Sales Split 2 value", vbOKOnly, "Required Data"
txtSalesSplit2.SetFocus
Is_OK = False
Exit Function
End If

If (Int(txtSalesSplit) + Int(txtSalesSplit2)) <= 0 Or (Int(txtSalesSplit) + Int(txtSalesSplit2)) > 100 Then
MsgBox "Sum of Sales Split and Sales Split 2 cannot be bigger than 100 or lower than 0", vbOKOnly, "Invalid input"
txtSalesSplit2.SetFocus
Is_OK = False
Exit Function
End If

If Not IsNumeric(txtNetValue) Then
MsgBox "Please enter a valid Nett Value", vbOKOnly, "Required Data"
txtNetValue.SetFocus
Is_OK = False
Exit Function
End If

If CCur(txtGrossValue) = 0 Then
MsgBox "This invoice has zero value", vbOKOnly, "Cannot Save"
txtNetValue.SetFocus
Is_OK = False
Exit Function
End If

If Trim(txtCreditNoteNo) = "" Then
MsgBox "The credit note number must be entered", vbOKOnly, "Required Data"
txtCreditNoteNo.SetFocus
Is_OK = False
Exit Function
End If

If Format(txtCreditNoteDate, gconstDDMMYYYY) > PLEndDate Then
MsgBox "The credit note date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
Exit Function
End If
If Format(txtCreditNoteDate, gconstDDMMYYYY) < PLStartDate Then
If MsgBox("This old credit note date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
txtCreditNoteDate = PLStartDate
Else
Exit Function
End If
End If

' check VAT code is valid
If Not VATCodeIsValid(cmbTaxes, "PM") Then
MsgBox cmbTaxes, , "Invalid VAT Code"
Is_OK = False
Exit Function
End If

'PRODUCT GROUP
If cboProductGroupName.ListIndex < 0 Then
MsgBox "PRODUCT GROUP ERROR!" & Chr(10) & Chr(10) & "You need to select a product group before continuing.", vbExclamation, "Please note...."
cboProductGroupName.SetFocus
Exit Function
End If

'PRODUCT SUB-GROUP
If cboProductCategoryName.ListIndex < 0 Then
MsgBox "PRODUCT GROUP ERROR!" & Chr(10) & Chr(10) & "You need to select a product category before continuing.", vbExclamation, "Please note...."
cboProductCategoryName.SetFocus
Exit Function
End If

'PRODUCT
If cboProductName.ListIndex < 0 Then
MsgBox "PRODUCT GROUP ERROR!" & Chr(10) & Chr(10) & "You need to select a product before continuing.", vbExclamation, "Please note...."
cboProductName.SetFocus
Exit Function
End If

'ANALYSIS CODE
If Len(Trim(txtAnalysisCode)) = 0 Then
MsgBox "PRODUCT ERROR!" & Chr(10) & Chr(10) & "You must select an option from each of the product boxes before continuing.", vbExclamation, "Please note...."
cboProductGroupName.SetFocus
Exit Function
End If

'BRICK CODE
If UCase(Trim(cboProductGroupName)) = "BRICKS" And UCase(Trim(cboProductCategoryName)) = "BRICKS" Then
    If Len(Trim(txtProductCode)) = 0 Then
    MsgBox "BRICK CODE ERROR!" & Chr(10) & Chr(10) & "You must enter a brick code before continuing.", vbExclamation, "Please note...."
    txtProductCode.SetFocus
    Exit Function
    End If
End If

Is_OK = True

End Function

Private Sub txtSalesSplit_GotFocus()

ActiveControl.SelStart = 0
ActiveControl.SelLength = Len(ActiveControl)

End Sub

Private Sub txtSalesSplit_LostFocus()

If IsNumeric(txtSalesSplit) Then
    txtSalesSplit = Format(txtSalesSplit, "#######0")
End If
    
End Sub

Private Sub txtSalesSplit2_GotFocus()

ActiveControl.SelStart = 0
ActiveControl.SelLength = Len(ActiveControl)

End Sub

Private Sub txtSalesSplit2_LostFocus()

If IsNumeric(txtSalesSplit2) Then
    txtSalesSplit2 = Format(txtSalesSplit2, "#######0")
End If
    
End Sub

Private Sub txtVATValue_GotFocus()

ActiveControl.SelStart = 0
ActiveControl.SelLength = Len(ActiveControl)

End Sub

Private Sub txtVATValue_LostFocus()

RecalcVals

End Sub
