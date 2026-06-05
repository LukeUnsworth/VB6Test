VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form SPFreeCreditMain 
   Caption         =   "Enter Freeform SP Credit"
   ClientHeight    =   8805
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6255
   Icon            =   "SPFreeCreditMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8805
   ScaleWidth      =   6255
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtSalesSplit2 
      Height          =   315
      Left            =   1380
      TabIndex        =   46
      Top             =   6735
      Width           =   1695
   End
   Begin VB.ComboBox cmbSalesperson3 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   44
      Top             =   6015
      Width           =   4770
   End
   Begin VB.ComboBox cboProductCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   41
      Top             =   3540
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cboProductCategoryCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   42
      Top             =   3240
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cboProductGroupCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   43
      Top             =   2940
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cboProductName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   3540
      Width           =   1695
   End
   Begin VB.ComboBox cboProductCategoryName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   3240
      Width           =   1695
   End
   Begin VB.ComboBox cboProductGroupName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   2940
      Width           =   1695
   End
   Begin VB.ComboBox cmbCRReasons 
      Height          =   315
      ItemData        =   "SPFreeCreditMain.frx":0442
      Left            =   1380
      List            =   "SPFreeCreditMain.frx":0452
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   540
      Width           =   4770
   End
   Begin VB.ComboBox cmbTMInvoiceNo 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   2370
      Width           =   1695
   End
   Begin VB.ComboBox cmbSalesperson2 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   5715
      Width           =   4770
   End
   Begin VB.ComboBox cmbSalesperson1 
      Height          =   315
      ItemData        =   "SPFreeCreditMain.frx":04C3
      Left            =   1380
      List            =   "SPFreeCreditMain.frx":04C5
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   5415
      Width           =   4770
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      ItemData        =   "SPFreeCreditMain.frx":04C7
      Left            =   1380
      List            =   "SPFreeCreditMain.frx":04C9
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1530
      Width           =   4770
   End
   Begin VB.TextBox txtSalesSplit 
      Height          =   315
      Left            =   1380
      TabIndex        =   17
      Top             =   6435
      Width           =   1695
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   4800
      TabIndex        =   22
      Top             =   8355
      Width           =   1335
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Save && Post"
      Height          =   315
      Left            =   3360
      TabIndex        =   21
      Top             =   8355
      Width           =   1335
   End
   Begin VB.TextBox txtGrossValue 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   20
      Top             =   7920
      Width           =   1695
   End
   Begin VB.TextBox txtVATValue 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   19
      Top             =   7620
      Width           =   1695
   End
   Begin VB.TextBox txtNetValue 
      Height          =   315
      Left            =   1380
      TabIndex        =   18
      Top             =   7320
      Width           =   1695
   End
   Begin VB.TextBox txtDescription3 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   14
      Top             =   4980
      Width           =   4770
   End
   Begin VB.TextBox txtDescription2 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   13
      Top             =   4680
      Width           =   4770
   End
   Begin VB.TextBox txtDescription1 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   12
      Top             =   4380
      Width           =   4770
   End
   Begin VB.TextBox txtAnalysisCode 
      Height          =   315
      Left            =   4425
      MaxLength       =   10
      TabIndex        =   23
      Top             =   3960
      Width           =   1695
   End
   Begin VB.TextBox txtProductCode 
      Height          =   315
      Left            =   1380
      MaxLength       =   12
      TabIndex        =   11
      Top             =   3960
      Width           =   1695
   End
   Begin VB.TextBox txtTaxRate 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4440
      TabIndex        =   6
      Top             =   1950
      Width           =   1695
   End
   Begin VB.ComboBox cmbTaxes 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1950
      Width           =   1695
   End
   Begin VB.TextBox txtTMCreditNo 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
   Begin VB.ComboBox cmbCustomers 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   3
      Top             =   1110
      Width           =   4770
   End
   Begin MSMask.MaskEdBox txtTMCreditDate 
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
   Begin VB.Label Label18 
      Caption         =   "Sales Split 2 (%):"
      Height          =   255
      Left            =   105
      TabIndex        =   47
      Top             =   6765
      Width           =   1170
   End
   Begin VB.Label Label7 
      Caption         =   "Salesperson 3:"
      Height          =   255
      Left            =   105
      TabIndex        =   45
      Top             =   6060
      Width           =   1215
   End
   Begin VB.Label lblBrickCode 
      Caption         =   "Brick Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   40
      Top             =   4005
      Width           =   1215
   End
   Begin VB.Line Line2 
      X1              =   -120
      X2              =   10120
      Y1              =   2805
      Y2              =   2805
   End
   Begin VB.Line Line1 
      X1              =   -120
      X2              =   10000
      Y1              =   975
      Y2              =   975
   End
   Begin VB.Label Label17 
      Caption         =   "Reason:"
      Height          =   255
      Left            =   120
      TabIndex        =   39
      Top             =   585
      Width           =   735
   End
   Begin VB.Label Label16 
      Caption         =   "TM Invoice No."
      Height          =   255
      Left            =   120
      TabIndex        =   38
      Top             =   2415
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "Address:"
      Height          =   255
      Left            =   120
      TabIndex        =   37
      Top             =   1575
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Sales Split (%):"
      Height          =   255
      Left            =   105
      TabIndex        =   36
      Top             =   6480
      Width           =   1170
   End
   Begin VB.Line Line3 
      X1              =   -135
      X2              =   9985
      Y1              =   7170
      Y2              =   7170
   End
   Begin VB.Label Label13 
      Caption         =   "Gross Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   35
      Top             =   7965
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "VAT Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   34
      Top             =   7665
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Salesperson 2:"
      Height          =   255
      Left            =   105
      TabIndex        =   33
      Top             =   5760
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Salesperson 1:"
      Height          =   255
      Left            =   105
      TabIndex        =   32
      Top             =   5460
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Net Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   7365
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description:"
      Height          =   255
      Left            =   105
      TabIndex        =   30
      Top             =   4425
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Product Code:"
      Height          =   255
      Left            =   105
      TabIndex        =   29
      Top             =   2985
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Rate:"
      Height          =   255
      Left            =   3390
      TabIndex        =   28
      Top             =   1995
      Width           =   615
   End
   Begin VB.Label Label4 
      Caption         =   "Tax Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   1995
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Credit Number:"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   165
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Credit Date:"
      Height          =   255
      Left            =   3390
      TabIndex        =   25
      Top             =   165
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Customer:"
      Height          =   255
      Left            =   120
      TabIndex        =   24
      Top             =   1155
      Width           =   735
   End
End
Attribute VB_Name = "SPFreeCreditMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub btnAdd_Click()

Dim PYMTRMID As String
Dim cSalesperson1 As String
Dim cSalesperson2 As String
Dim cSalesperson3 As String

' Creates
'   Dynamics Credit Note in its own batch
'   Trnlogsp record
'   1 SPFFCredit record which contains Header and detail info

If Not Is_OK Then Exit Sub

btnAdd.Enabled = False

If Len(Trim(txtAnalysisCode)) = 0 Then
MsgBox "PRODUCT ERROR!" & Chr(10) & Chr(10) & "You must select a product before saving this invoice.", vbExclamation, "Please note...."
cboProductGroupName.SetFocus
Exit Sub
End If

If cboProductName = "Bricks" And Len(Trim(txtProductCode)) = 0 Then
MsgBox "BRICK CODE ERROR!" & Chr(10) & Chr(10) & "You must enter a brick code before saving this invoice.", vbExclamation, "Please note...."
txtProductCode.SetFocus
Exit Sub
End If

If Trim(cmbSalesperson1) = "<None>" Then
    cSalesperson1 = ""
Else
    cSalesperson1 = Trim(Left(cmbSalesperson1, 4))
End If

If Trim(cmbSalesperson2) = "<None>" Then
    cSalesperson2 = ""
Else
    cSalesperson2 = Trim(Left(cmbSalesperson2, 4))
End If

If Trim(cmbSalesperson3) = "<None>" Then
    cSalesperson3 = ""
Else
    cSalesperson3 = Trim(Left(cmbSalesperson3, 4))
End If

' round fields and apply last ditch checks
gcurnetgbp = CCur(Format(txtNetValue, "########0.00"))
gcurtaxgbp = CCur(Format(txtVATValue, "########0.00"))
gcurgrossgbp = CCur(Format(txtGrossValue, "########0.00"))

gcurNetCurncy = gcurnetgbp
gcurTaxCurncy = gcurtaxgbp
gcurGrossCurncy = gcurgrossgbp

If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
    MsgBox "Invoice doesn't add up", , "Cant save"
    Exit Sub
End If

gdtmTaxDate = CDate(Format(txtTMCreditDate, gconstDDMMYYYY))
gdtmDueDate = gdtmTaxDate

' Get & update batch number
    
Call getSysNos("SPBN" & Trim(gstrBranchNumber))
gstrBatchNumber = "SPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))
Call incrementSysNos("SPBN" & Trim(gstrBranchNumber))

' Get and increment next credit note number
' system key is shared by all branches so make
' unique by sticking the branch in front as well

Set_Credit_Note_Number:
Call getSysNos(gconstSPCR & gstrBranchNumber)
If Not OK Then Exit Sub
Call incrementSysNos(gconstSPCR & gstrBranchNumber)
txtTMCreditNo = "CR" & Trim(rsSysNos!numval)
If Not SPInvoiceIsUnique(txtTMCreditNo) Then
'The Invoice Number was NOT unique - set again and check again
    GoTo Set_Credit_Note_Number
End If

' set these
gstrDocnumbr = gstrDummyOrder + "/" + Trim(txtTMCreditNo) + "/" + Trim(cmbTMInvoiceNo)
gstrDocumentDescriptionText = "Credit for " & Trim(cmbTMInvoiceNo)

' get customer here if required
' believe PYMTRMID is not required for a credit note ?

PYMTRMID = ""

' get the currency record for this header to get CURRNIDX which is used
' by all distribution records below, even gbp

gstrCURNCYID = "GBP"
Call getCurrency(gstrCURNCYID)
    
' temporarily set ectrx flag
    
gintECTRX = 0

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkSalesTerritory = GetSalespersonTerr(Left(cmbSalesperson1, 3))
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: SPFreeCreditMain.btnAdd_Click" & Chr(10) & "Order: " & gstrDummyOrder + "/" + Trim(txtTMCreditNo) + "/" + Trim(cmbTMInvoiceNo) & Chr(10) & "Salesperson: " & Left(cmbSalesperson1, 3) & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
        wrkSalesTerritory = Trim(gstrBranchNumber)
        End If
        
    Case Else
        wrkSalesTerritory = gstrBranchNumber
End Select
Call getSalesActIndx(wrkSalesTerritory, gdtmTaxDate)     ' sets SalesActIndx
Call getDebtorActIndx(wrkSalesTerritory, gdtmTaxDate)    ' sets DebtorActIndx
'#######################################################################

'Call getSalesActIndx(gstrBranchNumber)   ' sets SalesActIndx
'Call getDebtorActIndx(gstrBranchNumber)  ' sets DebtorActIndx
Call getTaxActIndx(cmbTaxes)    ' sets glngTaxActIndx

'MsgBox "Dynamics not created"
'GoTo create_SPFFCredit

' DYNAMICS stuff

'Insert batch header, only 1 document in the batch so set values now
Call createBatchHeader(Now, gconstRMSource, gstrBatchNumber, gconstRMSeries, "LCA", 1, gcurgrossgbp)

Call createRMKeyMstr(txtTMCreditNo, gconstRMdtypalCreditNote, Left(cmbCustomers, 10), gdtmTaxDate)

Call createRMSalesWork(gconstRMdoctypeCreditNote, gconstRMdtypalCreditNote, txtTMCreditNo, gdtmTaxDate, gstrBatchNumber, Left(cmbCustomers, 10), Trim(cmbAddress), "DELIVERED", gstrDocnumbr, cmbTaxes, gcurnetgbp, 0, 0, gcurtaxgbp, 1, gcurgrossgbp, 0, PYMTRMID, gstrCURNCYID, gstrDocumentDescriptionText, gdtmTaxDate, 0, gdtmTaxDate, 0, 0, gdtmTaxDate, gintECTRX)

' Create Sales distribution
glngSequenceNumber = 0
Call createRMDistribution(txtTMCreditNo, gconstRMdtypalCreditNote, gconstRMdisttypeCreditNote, Left(cmbCustomers, 10), 0, gcurnetgbp, 0, gcurNetCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)

' Create VAT distribution
Call createRMDistribution(txtTMCreditNo, gconstRMdtypalCreditNote, gconstRMdisttypeTaxes, Left(cmbCustomers, 10), 0, gcurtaxgbp, 0, gcurTaxCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngTaxActIndx)

' Create Debtor control value distribution
Call createRMDistribution(txtTMCreditNo, gconstRMdtypalCreditNote, gconstRMdisttypeDebtors, Left(cmbCustomers, 10), gcurgrossgbp, 0, gcurGrossCurncy, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, DebtorActIndx)

' Create RM_Tax_Work record
Call createRMTax(gstrBatchNumber, gconstRMdtypalCreditNote, txtTMCreditNo, Left(cmbCustomers, 10), cmbTaxes, glngTaxActIndx, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, 0, 0, rsCurrency!CURRNIDX)

Dim TempInvoiceNumber As String
Dim TempCustBO As String
Dim TempCustSC As String
Dim TempContO As String
Dim TempContA As String
Dim TempContBO As String
Dim TempContSC As String
Dim TempDelAddrCode As String
'Call NewDataForTrnlogsp(gstrDummyOrder, "0", TempCustBO, TempCustSC, TempContO, TempContA, TempContBO, TempContSC)

' subsequent records need to be amended for multicurrency

' TRNLOGSP record

'NEW TRNLOGSP FIELDS
TSQL = "INSERT INTO dbo_trnlogsp (DynBchNum,CreditTMInvoiceNo,CreditReason,DeliveryDate,SupplierCodeOriginal,SupplierCodeAmended," & _
    "SPLineValEUR,SPEUR,BPTheoLineValGBP,SPDisc,SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,DorE," & _
    "WeightInKG,OriginCountry,branch,TMinvoiceno,TMInvoicedate,Advicenote,Orderno," & _
    "Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,CustomerCodeAmended," & _
    "CustomerBuyingOffice,CustomerSupplyChain,ContractorOriginal,ContractorAmended,ContractorBuyingOffice,ContractorSupplyChain,DelAddrCode," & _
    "Prodcode,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,Per,Qty,SPLineValGBP," & _
    "SPLineValCurn,SPCurrency,Salesperson1,Salesperson2,Salesperson3,Creatddt,CreatdBy,ModifDt,ModifBy,OrderType,TMBrickYard,GoodsMoved,SalesSplit,SalesSplit2) VALUES ("
TSQL = TSQL + "'" + gstrBatchNumber + "'," & _
    "'" + Trim(gstrDocumentDescriptionText) + "'," + Trim(Str(cmbCRReasons.ListIndex)) + "," & _
    "'" + Format(txtTMCreditDate, gconstDDMMYYYY) + "'," & _
    "'COMMIS0001','COMMIS0001',0,0,0,0,0,0,0,'D',0,'UNITED KINGDOM',"
TSQL = TSQL + "'" + gstrBranchNumber + "'," & _
    "'" + Trim(txtTMCreditNo) + "'," & _
    "'" + Format(txtTMCreditDate, gconstDDMMYYYY) + "'," & _
    "'" + Trim(txtTMCreditNo) + "'," & _
    "'" + gstrDummyOrder + "'," & _
    "0,'0',0,0,0,7," & _
    "'" + Left(cmbCustomers, 10) + "'," & _
    "'" + Left(cmbCustomers, 10) + "'," & _
    "''," & _
    "''," & _
    "''," & _
    "''," & _
    "''," & _
    "''," & _
    "''," & _
    "'" + Trim(txtProductCode) + "'," & _
    "'" + Trim(txtAnalysisCode) + "'," & _
    "'" + Trim(txtDescription1) + "','" + Trim(txtDescription2) + "','" + Trim(txtDescription3) + "'," & _
    Str(txtNetValue) + "," + Str(txtNetValue) + "," & _
    "'l/sum',-1," + Str(-txtNetValue) + "," + Str(-txtNetValue) + "," & _
    "'GBP','" + Trim(cSalesperson1) + "','" + IIf(Trim(cSalesperson2) = "", Trim(cSalesperson1), Trim(cSalesperson2)) + "','" + IIf(Trim(cSalesperson3) = "", Trim(cSalesperson2), Trim(cSalesperson3)) + "'," & _
    "'" + Str(Now) + "','" + DBUser + "'," & _
    "'" + Str(Now) + "','" + DBUser + "','X',0,0," + Format(txtSalesSplit, "#####0.00") + "," + Format(txtSalesSplit2, "#####0.00") + ")"

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

create_SPFFCredit:

' create SPFFCredit record using ADO

Call createSPFreeFormCredit(Left(cmbCustomers, 10), Trim(cmbAddress), txtTMCreditNo, gdtmTaxDate, gcurnetgbp, gcurtaxgbp, gcurgrossgbp, cmbTaxes, txtTaxRate, Trim(cmbTMInvoiceNo))
'TSQL = "INSERT INTO dbo_spffcredit (Branch,Advicenote,Orderno,Printed,Creatddt) VALUES (" & _
    "'" + Trim(cmbAddress) + "'," & _
    "'" + gstrBranchNumber + "'," & _
    "'" + txtTMCreditNo + "'," & _
    "'" + txtTMCreditNo + "'," & _
    "'" + gstrDummyOrder + "',0,'" + Str(Now) + "'," & _
    Format(txtNetValue, "#########0.00") + "," & _
    Format(txtVATValue, "#########0.00") + "," & _
    Format(txtGrossValue, "#########0.00") + "," & _
    Format(txtTaxRate, "#####0.00") + "," & _
    "'" + gstrDocumentDescriptionText + "')"

'dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

MsgBox "Credit Note " & Trim(txtTMCreditNo) & " Posted in Batch number:" & Trim(gstrBatchNumber), vbOKOnly, "Posting Complete"

Unload Me
End Sub

Private Sub btncancel_Click()
Unload SPFreeCreditMain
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

Private Sub cmbAddress_Click()
Call getCustAddress(Left(cmbCustomers, 10), cmbAddress)
If Not OK Then
End If

cmbTaxes = Trim(rsCustAddr!taxschid)
Call getTaxActIndx(Trim(rsCustAddr!taxschid))


txtTaxRate = gcurTXDTLPCT
End Sub


Private Sub cmbCustomers_Click()
If Trim(cmbCustomers) = "" Then Exit Sub

' get customer record for tax schedule
    
    Call getCustomer(Left(cmbCustomers, 10))
    If Not OK Then
        MsgBox Left(cmbCustomers, 10), , "Cannot find customer"
        Exit Sub
    End If
    ' display tax schedule
    cmbTaxes = Trim(rsCustomer!taxschid)
    
' now display the taxrate for this schedule
    Call getTaxActIndx(Trim(rsCustomer!taxschid))
    txtTaxRate = gcurTXDTLPCT
    
' select all addresses for this customer and display in drop-down
    cmbAddress.Clear
    Call getCustAddresses(Left(cmbCustomers, 10))
    If Not OK Then
        MsgBox "There are no addresses for this customer", vbOKOnly, "No Data"
        Exit Sub
    End If
    
    rsCustAddr.MoveFirst
    Do While Not rsCustAddr.EOF
        cmbAddress.AddItem Trim(rsCustAddr!adrscode)
        rsCustAddr.MoveNext
    Loop
    
' set the address to the one in the customer record ( normally statement)
    cmbAddress = Trim(rsCustomer!adrscode)
    
    
    
    PopulateTMInvoiceList
    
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

Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37"
        wrkSalesTerritory = GetSalespersonTerr(Left(cmbSalesperson1, 3))
        If wrkSalesTerritory <> "17" And wrkSalesTerritory <> "52" Then
        MsgBox "SALES TERRITORY ERROR!" & Chr(10) & Chr(10) & "You must select the first salesperson from either Barnet (17) or Leatherhead (52) in order to allocate this to the correct nominal code.", vbExclamation, "Please note...."
        Exit Sub
        End If
    Case "42"
        wrkSalesTerritory = GetSalespersonTerr(Left(cmbSalesperson1, 3))
        If wrkSalesTerritory <> "25" And wrkSalesTerritory <> "29" Then
        MsgBox "SALES TERRITORY ERROR!" & Chr(10) & Chr(10) & "You must select the first salesperson from either Edinburgh (29) or Glasgow (25) in order to allocate this to the correct nominal code.", vbExclamation, "Please note...."
        Exit Sub
        End If
    Case "44"
        wrkSalesTerritory = GetSalespersonTerr(Left(cmbSalesperson1, 3))
        If wrkSalesTerritory <> "15" And wrkSalesTerritory <> "18" Then
        MsgBox "SALES TERRITORY ERROR!" & Chr(10) & Chr(10) & "You must select the first salesperson from either Leeds (15) or Manchester (18) in order to allocate this to the correct nominal code.", vbExclamation, "Please note...."
        Exit Sub
        End If
    Case "47"
        wrkSalesTerritory = GetSalespersonTerr(Left(cmbSalesperson1, 3))
        If wrkSalesTerritory <> "21" And wrkSalesTerritory <> "22" Then
        MsgBox "SALES TERRITORY ERROR!" & Chr(10) & Chr(10) & "You must select the first salesperson from either Birmingham (22) or Nottingham (21) in order to allocate this to the correct nominal code.", vbExclamation, "Please note...."
        Exit Sub
        End If
    Case Else
        wrkSalesTerritory = gstrBranchNumber
End Select
DoEvents

If wrkSalesTerritory = "" Then
MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: SPFreeCreditMain.cmbSalesperson1_Click" & Chr(10) & "Order: N/A" & Chr(10) & "Salesperson: " & Left(cmbSalesperson1, 3) & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
wrkSalesTerritory = Trim(gstrBranchNumber)
End If

End Sub

Private Sub cmbSalesperson2_Click()

If cmbSalesperson3.ListIndex < 0 Then  'temporary
cmbSalesperson3.ListIndex = cmbSalesperson2.ListIndex
txtSalesSplit = "100"
txtSalesSplit2 = "0"
DoEvents
End If


End Sub

Private Sub cmbTaxes_Click()
If Trim(cmbTaxes) <> "" Then
    Call getTaxActIndx(Trim(cmbTaxes))
    
    txtTaxRate = gcurTXDTLPCT
    RecalcVals
End If
End Sub

Private Sub cmbTMInvoiceNo_Click()

Dim cs1 As String, cs2 As String, cs3 As String

'Get details for screen fields from trnlogsp
qsql = "SELECT * FROM dbo_trnlogsp WHERE tminvoiceno='" + Trim(Left(cmbTMInvoiceNo, 10)) + "' AND " & _
        "branch='" + gstrBranchNumber + "'"
Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTrnLogSP.EOF And rsTrnLogSP.BOF Then
    MsgBox "Cannot find that invoice in TrnLogSP", vbOKOnly, "No Data"
    Exit Sub
End If

'Get Invoice Values from spffinv
qsql = "SELECT sum(SPLinevalGBP) as netValue FROM dbo_trnlogsp WHERE tminvoiceno='" + Trim(Left(cmbTMInvoiceNo, 10)) + "' AND " & _
        "branch='" + gstrBranchNumber + "'"
Set rsSPffInv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSPffInv.EOF And rsSPffInv.BOF Then
    MsgBox "Cannot find that invoice in SPffInv", vbOKOnly, "No Data"
    Exit Sub
End If

txtProductCode = IIf(IsNull(rsTrnLogSP!prodcode), "", rsTrnLogSP!prodcode)
txtAnalysisCode = IIf(IsNull(rsTrnLogSP!analysiscode), "", rsTrnLogSP!analysiscode)
txtDescription1 = IIf(IsNull(rsTrnLogSP!Desc1), "", rsTrnLogSP!Desc1)
txtDescription2 = IIf(IsNull(rsTrnLogSP!Desc2), "", rsTrnLogSP!Desc2)
txtDescription3 = IIf(IsNull(rsTrnLogSP!Desc3), "", rsTrnLogSP!Desc3)

cs1 = IIf(IsNull(rsTrnLogSP!Salesperson1), "<None>", Trim(rsTrnLogSP!Salesperson1))
cs2 = IIf(IsNull(rsTrnLogSP!Salesperson2), "<None>", Trim(rsTrnLogSP!Salesperson2))
cs3 = IIf(IsNull(rsTrnLogSP!Salesperson3), "<None>", Trim(rsTrnLogSP!Salesperson3))
If SalesPInList(cmbSalesperson1, cs1) = 0 Then
    MsgBox "Salesperson '" + cs1 + "' on the invoice does not exist", vbOKOnly, "Missing Data"
Else
    cmbSalesperson1 = cmbSalesperson1.List(SalesPInList(cmbSalesperson1, cs1))
End If
If SalesPInList(cmbSalesperson2, cs2) = 0 Then
    MsgBox "Salesperson '" + cs2 + "' on the invoice does not exist", vbOKOnly, "Missing Data"
Else
    cmbSalesperson2 = cmbSalesperson2.List(SalesPInList(cmbSalesperson2, cs2))
End If
If SalesPInList(cmbSalesperson3, cs3) = 0 Then
    MsgBox "Salesperson '" + cs3 + "' on the invoice does not exist", vbOKOnly, "Missing Data"
Else
    cmbSalesperson3 = cmbSalesperson3.List(SalesPInList(cmbSalesperson3, cs3))
End If

txtSalesSplit = IIf(IsNull(rsTrnLogSP!Salessplit), 0, Format(rsTrnLogSP!Salessplit, "#####0.00"))
txtSalesSplit2 = IIf(IsNull(rsTrnLogSP!Salessplit2), 0, Format(rsTrnLogSP!Salessplit2, "#####0.00"))
txtNetValue = Format(rsSPffInv!netValue, "########0.00")
txtVATValue = Format(rsSPffInv!netValue * (LlunNo(txtTaxRate) / 100), "########0.00")
txtGrossValue = Format(txtNetValue + txtVATValue, "########0.00")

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

If Not rsAllCustomers.BOF Or Not rsAllCustomers.EOF Then
    rsAllCustomers.MoveFirst
    Do While Not rsAllCustomers.EOF
        'v7.4.9 20/7/01
        'If Right(Trim(rsAllCustomers!custnmbr), 2) = gstrBranchNumber Then
        If Trim(rsAllCustomers!salsterr) = Trim(gstrBranchNumber) Then
            cmbCustomers.AddItem (rsAllCustomers!CUSTNMBR + "  " + rsAllCustomers!custname)
        End If
        rsAllCustomers.MoveNext
    Loop
End If

'15/7/99 DS BINV141 - do not auto set date
'txttmcreditdate = Format(Now(), gconstddmmyyyy)

' 11/08/10 populate cmbtaxes with all tax codes

For i = 1 To UBound(garrTaxCodes)
    If Trim(garrTaxCodes(i)) = "UKOUTPUT17.5" Then GoTo next_code ' replaced by UKOUTPUT17.5%
    If garrTXDTLTYP(i) <> 1 Then GoTo next_code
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

Private Sub txtNetValue_GotFocus()

ActiveControl.SelStart = 0
ActiveControl.SelLength = Len(ActiveControl)

End Sub

Private Sub txtNetValue_LostFocus()

RecalcVals

End Sub



Sub RecalcVals()
If IsNumeric(txtNetValue) And IsNumeric(txtTaxRate) Then
    txtNetValue = Format(txtNetValue, "#########0.00")
    txtVATValue = Format((CCur(txtTaxRate) / 100) * CCur(txtNetValue), "########0.00")
    txtGrossValue = Format(CCur(txtNetValue) + CCur(txtVATValue), "#########0.00")
Else
    txtVATValue = Format(0, "###0.00")
    txtGrossValue = Format(0, "###0.00")
End If

End Sub

Function Is_OK()

RecalcVals

Is_OK = False

If CheckSalesperson(Left(Trim(cmbSalesperson1.Text), 3), CInt(gstrBranchNumber)) = False Then
    MsgBox "Salesperson 1 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
    cmbSalesperson1.SetFocus
'    Is_OK = False
    Exit Function
ElseIf OtherBranch = True Then
    If MsgBox("Salesperson1 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
        "There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
        cmbSalesperson1.SetFocus
'        Is_OK = False
        Exit Function
    End If
End If

If CheckSalesperson(Left(Trim(cmbSalesperson2.Text), 3), CInt(gstrBranchNumber)) = False Then
    MsgBox "Salesperson 2 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
    cmbSalesperson2.SetFocus
'    Is_OK = False
    Exit Function
ElseIf OtherBranch = True Then
    If MsgBox("Salesperson2 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
        "There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
        cmbSalesperson2.SetFocus
'        Is_OK = False
        Exit Function
    End If
End If

If CheckSalesperson(Left(Trim(cmbSalesperson3.Text), 3), CInt(gstrBranchNumber)) = False Then
    MsgBox "Salesperson 3 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
    cmbSalesperson3.SetFocus
'    Is_OK = False
    Exit Function
ElseIf OtherBranch = True Then
    If MsgBox("Salesperson3 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
        "There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
        cmbSalesperson3.SetFocus
'        Is_OK = False
        Exit Function
    End If
End If

If verify_string(Trim(txtDescription1), Me.Caption) = False Then
    txtDescription1.SetFocus
'    Is_OK = False
    Exit Function
End If
If verify_string(Trim(txtDescription2), Me.Caption) = False Then
    txtDescription2.SetFocus
'    Is_OK = False
    Exit Function
End If
If verify_string(Trim(txtDescription3), Me.Caption) = False Then
    txtDescription3.SetFocus
'    Is_OK = False
    Exit Function
End If

If Not IsDate(txtTMCreditDate) Then
    MsgBox "Please enter a valid Credit Note Date", vbOKOnly, "Required Data"
    txtTMCreditDate.SetFocus
'    Is_OK = False
    Exit Function
End If


    If Format(txtTMCreditDate, gconstDDMMYYYY) > gdteSLPeriod2EndDate Or Format(txtTMCreditDate, gconstDDMMYYYY) < gdteSLPeriod1StartDate Then
        MsgBox "The credit note date must be between " + Str(gdteSLPeriod1StartDate) + " and " + Str(gdteSLPeriod2EndDate), vbOKOnly, "Invalid Date"
        txtTMCreditDate.SetFocus
'        Is_OK = False
        Exit Function
    End If


If Trim(cmbCRReasons) = "" Then
    MsgBox "Please select a reason for this credit note", vbOKOnly, "Required Data"
    cmbCRReasons.SetFocus
'    Is_OK = False
    Exit Function
End If

If Trim(cmbCustomers) = "" Then
    MsgBox "Please select a customer", vbOKOnly, "Required Data"
    cmbCustomers.SetFocus
'    Is_OK = False
    Exit Function
End If

If Trim(cmbAddress) = "" Then
    MsgBox "Please select an address", vbOKOnly, "Required Data"
    cmbAddress.SetFocus
'    Is_OK = False
    Exit Function
End If

If Trim(cmbTaxes) = "" Then
    MsgBox "Please select a Tax Code", vbOKOnly, "Required Data"
    cmbTaxes.SetFocus
'    Is_OK = False
    Exit Function
End If

If Not IsNumeric(txtSalesSplit) Then
    MsgBox "Please enter a valid Sales Split value", vbOKOnly, "Required Data"
    txtSalesSplit.SetFocus
'    Is_OK = False
    Exit Function
End If

If Int(txtSalesSplit) < 0 Or Int(txtSalesSplit) > 100 Then
    MsgBox "Please enter a figure between 0 and 100 for Sales Split", vbOKOnly, "Invalid input"
    txtSalesSplit.SetFocus
'    Is_OK = False
    Exit Function
End If

If Not IsNumeric(txtSalesSplit2) Then
    MsgBox "Please enter a valid Sales Split 2 value", vbOKOnly, "Required Data"
    txtSalesSplit2.SetFocus
'    Is_OK = False
    Exit Function
End If

If (Int(txtSalesSplit) + Int(txtSalesSplit2)) <= 0 Or (Int(txtSalesSplit) + Int(txtSalesSplit2)) > 100 Then
    MsgBox "Sum of Sales Split and Sales Split 2 cannot be bigger than 100 or lower than 0", vbOKOnly, "Invalid input"
    txtSalesSplit2.SetFocus
'    Is_OK = False
    Exit Function
End If

If Not IsNumeric(txtNetValue) Then
    MsgBox "Please enter a valid Nett Value", vbOKOnly, "Required Data"
    txtNetValue.SetFocus
'    Is_OK = False
    Exit Function
End If

If CCur(txtGrossValue) = 0 Then
    MsgBox "This credit note has zero value", vbOKOnly, "Cannot Save"
    txtNetValue.SetFocus
'    Is_OK = False
    Exit Function
End If

' check VAT code is valid
If Not VATCodeIsValid(cmbTaxes, "RM") Then
    MsgBox cmbTaxes, , "Invalid VAT Code"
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


Sub PopulateTMInvoiceList()

cmbTMInvoiceNo.Clear
qsql = "SELECT tminvoiceno,tminvoicedate FROM dbo_trnlogsp "
If Left(cmbCustomers, 10) = "CASHSL0001" Then
    qsql = qsql & " WHERE orderno='EDYARDL' AND "
Else
    qsql = qsql & " WHERE orderno='" + gstrDummyOrder + "' AND "
End If
qsql = qsql & "customercodeamended='" + Trim(Left(cmbCustomers, 10)) + "' AND " & _
    "branch='" + gstrBranchNumber + "' AND trxtype=1 ORDER BY tminvoiceno"
Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTrnLogSP.EOF And rsTrnLogSP.BOF Then
    MsgBox "No freeform invoices found to credit against for this customer", vbOKOnly, "No Data"
    Exit Sub
End If
rsTrnLogSP.MoveLast
rsTrnLogSP.MoveFirst
Do While Not rsTrnLogSP.EOF
    cmbTMInvoiceNo.AddItem Trim(rsTrnLogSP!TMInvoiceNo) + "        " + Format(rsTrnLogSP!TMInvoiceDate, gconstDDMMYYYY)
    rsTrnLogSP.MoveNext
Loop

End Sub
