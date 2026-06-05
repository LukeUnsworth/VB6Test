VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form SPFreeInvMain 
   Caption         =   "Enter Freeform SP Invoice"
   ClientHeight    =   8070
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6255
   Icon            =   "SPFreeInvMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8070
   ScaleWidth      =   6255
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbSalesperson3 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   42
      Top             =   5160
      Width           =   4770
   End
   Begin VB.TextBox txtSalesSplit2 
      Height          =   315
      Left            =   1380
      TabIndex        =   40
      Top             =   5940
      Width           =   1695
   End
   Begin VB.ComboBox cboProductName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   37
      Top             =   2700
      Width           =   1695
   End
   Begin VB.ComboBox cboProductCategoryName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   39
      Top             =   2400
      Width           =   1695
   End
   Begin VB.ComboBox cboProductCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   35
      Top             =   2700
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cboProductCategoryCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   38
      Top             =   2400
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cmbSalesperson2 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   33
      Top             =   4860
      Width           =   4770
   End
   Begin VB.ComboBox cmbSalesperson1 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   32
      Top             =   4560
      Width           =   4770
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1110
      Width           =   4770
   End
   Begin VB.TextBox txtSalesSplit 
      Height          =   315
      Left            =   1380
      TabIndex        =   11
      Top             =   5640
      Width           =   1695
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   4800
      TabIndex        =   16
      Top             =   7665
      Width           =   1335
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Save && Post"
      Height          =   315
      Left            =   3360
      TabIndex        =   15
      Top             =   7665
      Width           =   1335
   End
   Begin VB.TextBox txtGrossValue 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   14
      Top             =   7155
      Width           =   1695
   End
   Begin VB.TextBox txtVATValue 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   13
      Top             =   6855
      Width           =   1695
   End
   Begin VB.TextBox txtNetValue 
      Height          =   315
      Left            =   1380
      TabIndex        =   12
      Top             =   6555
      Width           =   1695
   End
   Begin VB.TextBox txtDescription3 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   10
      Top             =   4140
      Width           =   4770
   End
   Begin VB.TextBox txtDescription2 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   9
      Top             =   3840
      Width           =   4770
   End
   Begin VB.TextBox txtDescription1 
      Height          =   315
      Left            =   1380
      MaxLength       =   60
      TabIndex        =   8
      Top             =   3540
      Width           =   4770
   End
   Begin VB.TextBox txtAnalysisCode 
      Height          =   315
      Left            =   4440
      MaxLength       =   10
      TabIndex        =   7
      Top             =   3120
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtProductCode 
      Height          =   315
      Left            =   1380
      MaxLength       =   12
      TabIndex        =   6
      Top             =   3120
      Width           =   1680
   End
   Begin VB.TextBox txtTaxRate 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4440
      TabIndex        =   5
      Top             =   1560
      Width           =   1695
   End
   Begin VB.ComboBox cmbTaxes 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1530
      Width           =   1695
   End
   Begin VB.TextBox txtTMInvoiceNo 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1380
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
   Begin VB.ComboBox cmbCustomers 
      Height          =   315
      Left            =   1380
      TabIndex        =   2
      Top             =   690
      Width           =   4770
   End
   Begin MSMask.MaskEdBox txtTMInvoiceDate 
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
   Begin VB.ComboBox cboProductGroupCode 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   34
      Top             =   2100
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cboProductGroupName 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   36
      Top             =   2100
      Width           =   1695
   End
   Begin VB.Label label17 
      Caption         =   "Salesperson 3:"
      Height          =   255
      Left            =   120
      TabIndex        =   43
      Top             =   5205
      Width           =   1215
   End
   Begin VB.Label Label16 
      Caption         =   "Sales Split 2 (%):"
      Height          =   255
      Left            =   120
      TabIndex        =   41
      Top             =   5985
      Width           =   1335
   End
   Begin VB.Label Label15 
      Caption         =   "Address:"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   1155
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Sales Split (%):"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   5685
      Width           =   1335
   End
   Begin VB.Line Line3 
      X1              =   -120
      X2              =   10000
      Y1              =   6420
      Y2              =   6420
   End
   Begin VB.Line Line2 
      X1              =   -120
      X2              =   10000
      Y1              =   1965
      Y2              =   1965
   End
   Begin VB.Line Line1 
      X1              =   10000
      X2              =   -120
      Y1              =   555
      Y2              =   555
   End
   Begin VB.Label Label13 
      Caption         =   "Gross Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   7200
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "VAT Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   6900
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Salesperson 2:"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   4905
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Salesperson 1:"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   4605
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Net Value:"
      Height          =   255
      Left            =   120
      TabIndex        =   25
      Top             =   6600
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description:"
      Height          =   255
      Left            =   120
      TabIndex        =   24
      Top             =   3585
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Product Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   23
      Top             =   2145
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Brick Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   3165
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Rate:"
      Height          =   255
      Left            =   3375
      TabIndex        =   21
      Top             =   1575
      Width           =   615
   End
   Begin VB.Label Label4 
      Caption         =   "Tax Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   1575
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Invoice Number:"
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   165
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Invoice Date:"
      Height          =   255
      Left            =   3390
      TabIndex        =   18
      Top             =   165
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Customer:"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   735
      Width           =   1125
   End
End
Attribute VB_Name = "SPFreeInvMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()

Dim cSalesperson1 As String, cSalesperson2 As String, cSalesperson3 As String

' Creates
'   Dynamics Sales Invoice in its own batch of 1
'   Trnlogsp record
'   1 SPFFInv record containing both header and detail info

' validate the screen fields
If Not ValidateScreenFields Then Exit Sub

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

' round and apply last check
gcurnetgbp = CCur(Format(txtNetValue, "########0.00"))
gcurtaxgbp = CCur(Format(txtVATValue, "########0.00"))
gcurgrossgbp = CCur(Format(txtGrossValue, "########0.00"))
If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
    MsgBox "Invoice doesn't add up", , "Cant save"
    Exit Sub
End If
gdtmTaxDate = CDate(Format(txtTMInvoiceDate, gconstDDMMYYYY))

' set batch number in gstrBatchNumber
    
Call getSysNos("SPBN" & Trim(gstrBranchNumber))
gstrBatchNumber = "SPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))
Call incrementSysNos("SPBN" & Trim(gstrBranchNumber))

' set new invoice number

Set_Invoice_Number:
Call getSysNos("SPIV" + Trim(gstrBranchNumber))
Call incrementSysNos("SPIV" + Trim(gstrBranchNumber))
txtTMInvoiceNo = gstrBranchNumber & Trim(rsSysNos!numval)
If Not SPInvoiceIsUnique(txtTMInvoiceNo) Then
'The Invoice Number is NOT unique - set again and check again
    GoTo Set_Invoice_Number
End If

' set order number and invoice
gstrDocnumbr = gstrDummyOrder + "/" + Trim(txtTMInvoiceNo)

' Get Customer's payment term ID to calculate due date

Call getCustomer(Left(cmbCustomers, 10))
If rsCustomer.BOF And rsCustomer.EOF Then
    MsgBox "Can't find customer record for '" + Left(cmbCustomers, 10) + "'. Posting aborted", vbOKOnly, "Posting Problem"
    Screen.MousePointer = 1
    Exit Sub
End If

' calculate invoice due date

gdtmDueDate = RMDueDate(gdtmTaxDate, rsCustomer!PYMTRMID)

' get the currency record for this header to get CURRNIDX which is used
' by all distribution records below, even gbp

gstrCURNCYID = "GBP"
Call getCurrency(gstrCURNCYID)
gcurNetCurncy = gcurnetgbp
gcurTaxCurncy = gcurtaxgbp
gcurGrossCurncy = gcurgrossgbp
    
' temporarily set ectrx flag
    
gintECTRX = 0

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkSalesTerritory = GetSalespersonTerr(Left(cmbSalesperson1, 3))
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: SPFreeInvMain.btnAdd_Click" & Chr(10) & "Order: " & gstrDocnumbr & Chr(10) & "Salesperson: " & Left(cmbSalesperson1, 3) & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
        wrkSalesTerritory = Trim(gstrBranchNumber)
        End If
        
    Case Else
        wrkSalesTerritory = gstrBranchNumber
End Select
Call getSalesActIndx(wrkSalesTerritory, gdtmTaxDate)     ' sets SalesActIndx
Call getDebtorActIndx(wrkSalesTerritory, gdtmTaxDate)    ' sets DebtorActIndx
'#######################################################################

'Call getSalesActIndx(gstrBranchNumber)     ' sets SalesActIndx
'Call getDebtorActIndx(gstrBranchNumber)    ' sets DebtorActIndx
Call getTaxActIndx(cmbTaxes)               ' sets glngTaxActIndx

' Create Dynamics batch header
Call createBatchHeader(Now, gconstRMSource, gstrBatchNumber, gconstRMSeries, "LCA", 1, gcurnetgbp)
    
' Create RM_Keys_Master record
Call createRMKeyMstr(txtTMInvoiceNo, gconstRMdtypalInvoice, Left(cmbCustomers, 10), CDate(txtTMInvoiceDate))

' Create RM_Sales_Work record
Call createRMSalesWork(gconstRMdoctypeInvoice, gconstRMdtypalInvoice, txtTMInvoiceNo, gdtmTaxDate, gstrBatchNumber, Left(cmbCustomers, 10), "STATEMENT", "DELIVERED", gstrDocnumbr, Trim(cmbTaxes), gcurnetgbp, 0, 0, gcurtaxgbp, 1, gcurgrossgbp, 0, rsCustomer!PYMTRMID, gstrCURNCYID, "Freeform Invoice", gdtmDueDate, 0, gdtmDueDate, 0, 0, gdtmDueDate, gintECTRX)

glngSequenceNumber = 0
'Sales Value Distribution
Call createRMDistribution(txtTMInvoiceNo, gconstRMdtypalInvoice, gconstRMdisttypeSales, Left(cmbCustomers, 10), gcurnetgbp, 0, gcurNetCurncy, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)

' VAT value distribution
Call createRMDistribution(txtTMInvoiceNo, gconstRMdtypalInvoice, gconstRMdisttypeTaxes, Left(cmbCustomers, 10), gcurtaxgbp, 0, gcurTaxCurncy, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngTaxActIndx)

' Debtor control value distribution
Call createRMDistribution(txtTMInvoiceNo, gconstRMdtypalInvoice, gconstRMdisttypeDebtors, Left(cmbCustomers, 10), 0, gcurgrossgbp, 0, gcurGrossCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, DebtorActIndx)

' RM Tax
Call createRMTax(gstrBatchNumber, gconstRMdtypalInvoice, txtTMInvoiceNo, Left(cmbCustomers, 10), Trim(cmbTaxes), glngTaxActIndx, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, 0, 0, rsCurrency!CURRNIDX)

'TRNLOGSP record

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
TSQL = "INSERT INTO dbo_trnlogsp (DynBchNum,DeliveryDate,SupplierCodeOriginal,SupplierCodeAmended," & _
    "SPLineValEUR,SPEUR,BPTheoLineValGBP,SPDisc,SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,DorE," & _
    "WeightInKG,OriginCountry,branch,TMinvoiceno,TMInvoicedate,Advicenote,Orderno," & _
    "Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,CustomerCodeAmended," & _
    "CustomerBuyingOffice,CustomerSupplyChain,ContractorOriginal,ContractorAmended,ContractorBuyingOffice,ContractorSupplyChain,DelAddrCode," & _
    "Prodcode,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,Per,Qty,SPLineValGBP," & _
    "SPLineValCurn,SPCurrency,Salesperson1,Salesperson2,Salesperson3,CreatdDt,CreatdBy,ModifDt,ModifBy,OrderType,TMBrickYard,GoodsMoved,SalesSplit,SalesSplit2) VALUES ("
TSQL = TSQL & "'" + gstrBatchNumber & "'," & _
    "'" & Format(gdtmTaxDate, gconstDDMMYYYY) & "'," & _
    "'COMMIS0001','COMMIS0001',0,0,0,0,0,0,0,'D',0,'UNITED KINGDOM',"
TSQL = TSQL + "'" & gstrBranchNumber & "'," & _
    "'" & Trim(txtTMInvoiceNo) & "'," & _
    "'" & Format(gdtmTaxDate, gconstDDMMYYYY) & "'," & _
    "'" + Trim(txtTMInvoiceNo) + "'," & _
    "'" + gstrDummyOrder + "'," & _
    "0,'0',0,0,0,1," & _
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
    Str(gcurnetgbp) & "," & Str(gcurNetCurncy) & "," & _
    "'l/sum',1," & Str(gcurnetgbp) & "," & Str(gcurNetCurncy) & "," & _
    "'GBP','" + Trim(cSalesperson1) + "','" + IIf(Trim(cSalesperson2) = "", Trim(cSalesperson1), Trim(cSalesperson2)) + "','" + IIf(Trim(cSalesperson3) = "", Trim(cSalesperson2), Trim(cSalesperson3)) + "'," & _
    "'" + Str(Now) + "','" + DBUser + "'," & _
    "'" + Str(Now) + "','" + DBUser + "','X',0,0," + Format(txtSalesSplit, "#####0.00") + "," + Format(txtSalesSplit2, "#####0.00") + ")"

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'SPFFInv record
TSQL = "INSERT INTO dbo_spffinv (InvAddrCode,Branch,TMInvoiceno,Advicenote,Orderno,Printed,Creatddt,NetValue,TaxValue,GrossValue,TxDtlPerc) VALUES (" & _
    "'" & Trim(cmbAddress) & "'," & _
    "'" & gstrBranchNumber & "'," & _
    "'" & txtTMInvoiceNo & "'," & _
    "'" & txtTMInvoiceNo & "'," & _
    "'" & gstrDummyOrder & "',0,'" & Str(Now) & "'," & _
    Str(gcurnetgbp) & "," & _
    Str(gcurtaxgbp) & "," & _
    Str(gcurgrossgbp) & "," & _
    Format(txtTaxRate, "#####0.00") & ")"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

MsgBox "Invoice Posted in Batch number:" + Trim(gstrBatchNumber), vbOKOnly, "Posting Complete"

Unload SPFreeInvMain

End Sub

Private Sub btncancel_Click()
Unload SPFreeInvMain
End Sub

Private Sub cboProductCategoryCode_Click()

cboProductCategoryName.ListIndex = cboProductCategoryCode.ListIndex
DoEvents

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

Private Sub cboProductCode_Click()

cboProductName.ListIndex = cboProductCode.ListIndex
DoEvents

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
If Trim(cmbCustomers) <> "" Then
    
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
MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: SPFreeInvMain.cmbSalesperson1_Click" & Chr(10) & "Order: N/A" & Chr(10) & "Salesperson: " & Left(cmbSalesperson1, 3) & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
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
       ' v7.4.9 20/7/01
       ' If Right(Trim(rsAllCustomers!custnmbr), 2) = gstrBranchNumber Then
        If Trim(rsAllCustomers!salsterr) = Trim(gstrBranchNumber) Then
            cmbCustomers.AddItem (rsAllCustomers!CUSTNMBR & "  " & Trim(rsAllCustomers!custname))
        End If
        rsAllCustomers.MoveNext
    Loop
End If

'15/7/99 DS BINV141 - do not auto set date
'txtTMInvoiceDate = Format(Now(), gconstddmmyyyy)

' populate the tax schedule drop-down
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

Function ValidateScreenFields()

ValidateScreenFields = False

RecalcVals

If CheckSalesperson(Left(Trim(cmbSalesperson1.Text), 3), CInt(gstrBranchNumber)) = False Then
    MsgBox "Salesperson 1 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
    cmbSalesperson1.SetFocus
    ValidateScreenFields = False
    Exit Function
ElseIf OtherBranch = True Then
    If MsgBox("Salesperson1 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
        "There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
        cmbSalesperson1.SetFocus
        ValidateScreenFields = False
        Exit Function
    End If
End If

If CheckSalesperson(Left(Trim(cmbSalesperson2.Text), 3), CInt(gstrBranchNumber)) = False Then
    MsgBox "Salesperson 2 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
    cmbSalesperson2.SetFocus
    ValidateScreenFields = False
    Exit Function
ElseIf OtherBranch = True Then
    If MsgBox("Salesperson2 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
        "There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
        cmbSalesperson2.SetFocus
        ValidateScreenFields = False
        Exit Function
    End If
End If

If CheckSalesperson(Left(Trim(cmbSalesperson3.Text), 3), CInt(gstrBranchNumber)) = False Then
    MsgBox "Salesperson 3 is not a valid Salesperson for this Branch", vbOKOnly, "Invalid Data"
    cmbSalesperson3.SetFocus
    ValidateScreenFields = False
    Exit Function
ElseIf OtherBranch = True Then
    If MsgBox("Salesperson3 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
        "There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
        cmbSalesperson3.SetFocus
        ValidateScreenFields = False
        Exit Function
    End If
End If

If verify_string(Trim(txtDescription1), Me.Caption) = False Then
    txtDescription1.SetFocus
    ValidateScreenFields = False
    Exit Function
End If
If verify_string(Trim(txtDescription2), Me.Caption) = False Then
    txtDescription2.SetFocus
    ValidateScreenFields = False
    Exit Function
End If
If verify_string(Trim(txtDescription3), Me.Caption) = False Then
    txtDescription3.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If Not IsDate(txtTMInvoiceDate) Then
    MsgBox "Please enter a valid Invoice Date", vbOKOnly, "Required Data"
    txtTMInvoiceDate.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

'If SetOpenPeriodDates("SALES") Then
    If Format(txtTMInvoiceDate, gconstDDMMYYYY) > gdteSLPeriod2EndDate Or Format(txtTMInvoiceDate, gconstDDMMYYYY) < gdteSLPeriod1StartDate Then
        MsgBox "The invoice date must be between " + Str(gdteSLPeriod1StartDate) + " and " + Str(gdteSLPeriod2EndDate), vbOKOnly, "Invalid Date"
        txtTMInvoiceDate.SetFocus
        ValidateScreenFields = False
        Exit Function
    End If
'Else
'    Exit Function
'End If

If Trim(cmbCustomers) = "" Then
    MsgBox "Please select a customer", vbOKOnly, "Required Data"
    cmbCustomers.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If Trim(cmbAddress) = "" Then
    MsgBox "Please select an address", vbOKOnly, "Required Data"
    cmbAddress.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If Trim(cmbTaxes) = "" Then
    MsgBox "Please select a Tax Code", vbOKOnly, "Required Data"
    cmbTaxes.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If Not IsNumeric(txtSalesSplit) Then
    MsgBox "Please enter a valid Sales Split value", vbOKOnly, "Required Data"
    txtSalesSplit.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If Int(txtSalesSplit) < 0 Or Int(txtSalesSplit) > 100 Then
    MsgBox "Please enter a figure between 0 and 100 for Sales Split", vbOKOnly, "Invalid input"
    txtSalesSplit.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If Not IsNumeric(txtSalesSplit2) Then
    MsgBox "Please enter a valid Sales Split 2 value", vbOKOnly, "Required Data"
    txtSalesSplit2.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If (Int(txtSalesSplit) + Int(txtSalesSplit2)) <= 0 Or (Int(txtSalesSplit) + Int(txtSalesSplit2)) > 100 Then
    MsgBox "Sum of Sales Split and Sales Split 2 cannot be bigger than 100 or lower than 0", vbOKOnly, "Invalid input"
    txtSalesSplit2.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If Not IsNumeric(txtNetValue) Then
    MsgBox "Please enter a valid Nett Value", vbOKOnly, "Required Data"
    txtNetValue.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

If CCur(txtGrossValue) = 0 Then
    MsgBox "This invoice has zero value", vbOKOnly, "Cannot Save"
    txtNetValue.SetFocus
    ValidateScreenFields = False
    Exit Function
End If

' check VAT code is valid
If Not VATCodeIsValid(cmbTaxes, "RM") Then
    MsgBox cmbTaxes, , "Invalid VAT Code"
    ValidateScreenFields = False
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

ValidateScreenFields = True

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
