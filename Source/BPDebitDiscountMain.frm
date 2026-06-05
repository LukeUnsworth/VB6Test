VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPDebitDiscountMain 
   Caption         =   "Extra Discount Debit Note"
   ClientHeight    =   6510
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11100
   Icon            =   "BPDebitDiscountMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   11100
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save and Post Debit Note"
      Height          =   495
      Left            =   8940
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   6000
      Width           =   2055
   End
   Begin VB.CommandButton btnDelLine 
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   8940
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   3180
      Width           =   2055
   End
   Begin VB.TextBox txtTaxRate 
      Height          =   285
      Left            =   2340
      TabIndex        =   14
      Text            =   "Text1"
      Top             =   5700
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtTaxCode 
      Height          =   285
      Left            =   3540
      TabIndex        =   13
      Text            =   "Text2"
      Top             =   5700
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton btnComments 
      Caption         =   "&Edit Comments to Supplier"
      Height          =   375
      Left            =   6780
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   3180
      Width           =   2055
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10140
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   60
      Width           =   855
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   288
      Left            =   900
      TabIndex        =   0
      TabStop         =   0   'False
      Text            =   "cmbSupplier"
      Top             =   60
      Width           =   4572
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   255
      Left            =   7440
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
   Begin MSMask.MaskEdBox txtNetValue 
      Height          =   255
      Left            =   2820
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   780
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtTaxValue 
      Height          =   255
      Left            =   5880
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   780
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtGrossValue 
      Height          =   255
      Left            =   8940
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   780
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdDebit 
      Height          =   1815
      Left            =   60
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   1260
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
      Height          =   1815
      Left            =   60
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   3780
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
   Begin MSMask.MaskEdBox txtCalcNet 
      Height          =   255
      Left            =   1260
      TabIndex        =   19
      Top             =   6060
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
      Left            =   4260
      TabIndex        =   20
      Top             =   6060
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
      Left            =   7140
      TabIndex        =   21
      Top             =   6060
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin VB.Line Line2 
      X1              =   60
      X2              =   10980
      Y1              =   3660
      Y2              =   3660
   End
   Begin VB.Label Label11 
      Caption         =   "Total Goods:"
      Height          =   255
      Left            =   60
      TabIndex        =   24
      Top             =   6060
      Width           =   1575
   End
   Begin VB.Label Label12 
      Caption         =   "Total VAT:"
      Height          =   255
      Left            =   3300
      TabIndex        =   23
      Top             =   6060
      Width           =   1095
   End
   Begin VB.Label Label13 
      Caption         =   "Total Gross:"
      Height          =   255
      Left            =   6180
      TabIndex        =   22
      Top             =   6060
      Width           =   1095
   End
   Begin VB.Line Line1 
      X1              =   60
      X2              =   10980
      Y1              =   600
      Y2              =   600
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   255
      Left            =   8280
      TabIndex        =   11
      Top             =   780
      Width           =   735
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   255
      Left            =   5520
      TabIndex        =   10
      Top             =   780
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "Nett"
      Height          =   255
      Left            =   2220
      TabIndex        =   9
      Top             =   780
      Width           =   735
   End
   Begin VB.Label Label5 
      Caption         =   "Debit Note Values:"
      Height          =   255
      Left            =   60
      TabIndex        =   8
      Top             =   780
      Width           =   2055
   End
   Begin VB.Label Label3 
      Caption         =   "Debit Note Date"
      Height          =   255
      Left            =   6120
      TabIndex        =   4
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   735
   End
End
Attribute VB_Name = "BPDebitDiscountMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub btncancel_Click()
Unload BPDebitDiscountMain
End Sub

Private Sub btnComments_Click()
NoteMustBeDone = False
BPDebitComments.Show vbModal
End Sub

Private Sub btnDelLine_Click()
If rsDiscHead.RecordCount = 0 Then
    MsgBox "Nothing to delete", vbOKOnly, "No Data"
    Exit Sub
End If

rsDiscHead.MoveLast
TSQL = "DELETE FROM tmp_bpdischead WHERE dyndocno='" + Trim(rsDiscHead!DynDocNo) + "'"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "DELETE FROM tmp_bpdiscdet WHERE dyndocno='" + Trim(rsDiscHead!DynDocNo) + "'"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
PopulateDebitGrid
    
End Sub

Private Sub btnsave_Click()

Dim strListOfInvoices As String         ' we build a list of orders as usual but need to build up
                                        ' invoices too for trnlogbp text fields
Dim strSupplierInvoiceNumber As String  ' used for suppliers invoice number, not ours


' Creates
'   new debit note detail line in trnlogbp for each line with extra discount
'   new debit note detail line in dbo_bpdbcrdet for each line with extra discount
'   new debit note header in dbo_bpdbcrhead
'   Dynamics batch of one Debit Note
'txtDocDate = "18/09/2004"
If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid date", vbOKOnly, "Bad Data"
    txtDocDate.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtNetValue) Or Not IsNumeric(txtTaxvalue) Or Not IsNumeric(txtGrossValue) Then
    MsgBox "A numeric field has non numeric data inside", vbOKOnly, "Bad data"
    Exit Sub
End If

If CCur(txtNetValue) - CCur(txtCalcNet) <> 0 Then
    MsgBox "The Nett does not equal the total goods, cannot save", vbOKOnly, "Uneven debit note"
    Exit Sub
End If

If CCur(txtGrossValue) - CCur(txtTaxvalue) - CCur(txtNetValue) <> 0 Then
    MsgBox "The Gross does not equal the goods plus VAT, cannot save", vbOKOnly, "Uneven debit note"
    Exit Sub
End If

'If txtGrossvalue - txtCalcGross <> 0 Then
'    MsgBox "The Gross does not equal the total Gross, cannot save", vbOKOnly, "Uneven debit note"
'    Exit Sub
'End If

'If txtTaxvalue - txtCalcTax <> 0 Then
'    MsgBox "The VAT does not equal the total VAT, cannot save", vbOKOnly, "Uneven debit note"
'    Exit Sub
'End If

If CCur(txtTaxvalue) + CCur(txtNetValue) + CCur(txtGrossValue) = 0 Then
    MsgBox "Cannot save with no value", vbOKOnly, "Required data"
    Exit Sub
End If

' Force document date into current periods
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

btnsave.Enabled = False
NoteMustBeDone = True
' get comments for this debit note
BPDebitComments.Show vbModal

strListOfInvoices = ""

' rsDiscHead is a set of all invoice headers selected for this debit note - normally only one

rsDiscHead.MoveLast
If rsDiscHead.RecordCount = 1 Then
    strSupplierInvoiceNumber = rsDiscHead!voucherno
Else
    strSupplierInvoiceNumber = "Many"
End If
rsDiscHead.MoveFirst

' Get next Debit Note Number - (only one series, branch is ignored)
Call getSysNos("BPDB")
gstrNewDebitNoteNo = "DN" & gstrBranchNumber & Trim(Str(rsSysNos!numval))
Call incrementSysNos("BPDB")

' check that this Debit Note number will be unique
Call getPMMstrCNTRLNUM(gstrNewDebitNoteNo)
If OK Then
    MsgBox "The debit note number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If
   
' tmp_bpdiscdet is a set of all invoice lines for all invoices selected for this debit note
' including some that may not have any extra discount allocated so can be ignored
    
' get order number from first invoice detail line with discount allocated
    
qsql = "SELECT orderno FROM tmp_bpdiscdet where ALLOCATION > 0"
Set rsDiscDet = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
If rsDiscDet.BOF And rsDiscDet.EOF Then
    MsgBox "No discount detail lines found", , "Debit Note cannot be saved"
    Exit Sub
Else
    rsDiscDet.MoveFirst
    gstrDocnumbr = Trim(rsDiscDet!Orderno) & "/" & Trim(gstrNewDebitNoteNo)
End If

' check that the new  docnumbr is unique
Call getPMMstrDOCNUMBR(gstrDocnumbr)
If OK Then
    MsgBox "Docnumbr " & Trim(gstrDocnumbr) & " already exists", , "Cannot create invoice"
    Exit Sub
End If

' Get next Batch number and increment

Call getSysNos("BPBN" & gstrBranchNumber)
gstrBatchNumber = "BPB" + gstrBranchNumber + "/" & Trim(Str(rsSysNos!numval))
Call incrementSysNos("BPBN" & gstrBranchNumber)

' getSupplier was called in cmbSupplier_Click

' get taxdtlid from the screen
gstrTaxDtlID = Trim(txtTaxCode)

' setintrastat sets gintectrx to 0 or 1
Call setIntrastat(rsSupplier!Txrgnnum, Left(cmbSupplier, 10))
' override the intrastat flag so no intrastat ever created for a credit note
' because we never return goods
gintECTRX = 0

gstrCURNCYID = "GBP"
Call getCurrency(gstrCURNCYID)

' round and apply last check
gcurnetgbp = CCur(Format(txtNetValue, "########0.00"))
gcurtaxgbp = CCur(Format(txtTaxvalue, "########0.00"))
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

gdtmTaxDate = CDate(Format(txtDocDate, gconstDDMMYYYY))
' set due date
gdtmDueDate = gdtmTaxDate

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
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPDebitDiscountMain.btnsave_Click" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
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

' process each invoice selected for extra discount, normally only one

Do While Not rsDiscHead.EOF
    
    ' make up string of invoice numbers ie 12077APEXB
    If Trim(strListOfInvoices) = "" Then
        strListOfInvoices = Trim(rsDiscHead!voucherno)
    Else
        strListOfInvoices = Trim(strListOfInvoices) & "," & Trim(rsDiscHead!voucherno)
    End If
    
    ' get all invoice detail lines for this selected invoice
    
    qsql = "SELECT * FROM tmp_bpdiscdet WHERE dyndocno='" + Trim(rsDiscHead!DynDocNo) + "'"
    Set rsDiscDet = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
    If rsDiscDet.EOF And rsDiscDet.BOF Then GoTo nextInvoiceHeader
    rsDiscDet.MoveLast
    rsDiscDet.MoveFirst
    
    ' process all invoice lines for this invoice
    
    Do While Not rsDiscDet.EOF
    
        ' if none of the extra discount has been allocated to this line ignore the record
        If rsDiscDet!Allocation = 0 Then GoTo nextInvoiceDetailLine
        
        ' Call up the original trnlogbp sales invoice for this line as some details are required from it
        
        qsql = "SELECT * FROM dbo_trnlogbp WHERE trxtype=1 AND dyndocno='" + Trim(rsDiscHead!DynDocNo) + "' AND " & _
        "suppliercodeamended='" + Trim(rsDiscHead!Supplier) + "' AND orderno='" + Trim(rsDiscDet!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDiscDet!Line))
        Set rsTrnLogBP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsTrnLogBP.EOF And rsTrnLogBP.BOF Then GoTo nextInvoiceDetailLine
        
        ' set gintSalesSplit (% to salesperson1)
        Call setSalesSplit(Trim(rsDiscDet!Orderno))
        
        TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsDiscDet!Orderno) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        ' Create new debit note detail line in trnlogbp
        
        TSQL = "INSERT INTO dbo_trnlogbp (SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
        "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
        "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
        "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
        "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
        "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
        ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
        ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
        ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
        ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
        ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments,SupplierInvoiceDate) VALUES (" & _
        Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
        "'" + Trim(rsTrnLogBP!branch) + "'," & _
        "'" + rsTrnLogBP!OrderType + "'," & _
        "'" + Trim(gstrNewDebitNoteNo) + "'," & _
        "'" + rsDiscDet!DynDocNo + "'," & _
        "'" + Trim(rsTrnLogBP!AdviceNote) + "'," & _
        "'" + Trim(rsDiscDet!Orderno) + "'," & _
        Trim(Str(rsDiscDet!Line)) + "," & _
        "'" + Trim(rsTrnLogBP!Rev) + "',"
        TSQL = TSQL + Trim(Str(rsTrnLogBP!coff_no)) + "," & _
        Trim(Str(rsTrnLogBP!Coff_suffix)) + "," & _
        Trim(Str(rsTrnLogBP!seqno)) + "," & _
        "5," & _
        "'" + Trim(rsTrnLogBP!customercodeoriginal) + "'," & _
        "'" + Trim(rsTrnLogBP!CustomerCodeAmended) + "'," & _
        "'" + Trim(rsTrnLogBP!suppliercodeoriginal) + "'," & _
        "'" + Trim(rsTrnLogBP!SupplierCodeAmended) + "'," & _
        "'" + Trim(rsTrnLogBP!works) + "'," & _
        Trim(Str(rsTrnLogBP!TMBRickYard)) + "," & _
        "'" + IIf(IsNull(rsTrnLogBP!prodcode), "", Trim(rsTrnLogBP!prodcode)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!sizeshape), "", Trim(rsTrnLogBP!sizeshape)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!analysiscode), "", Trim(rsTrnLogBP!analysiscode)) + "'," & _
        """" + IIf(IsNull(rsTrnLogBP!Desc1), "", Trim(rsTrnLogBP!Desc1)) + """" + "," & _
        "'" + IIf(IsNull(rsTrnLogBP!Desc2), "", Trim(rsTrnLogBP!Desc2)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!Desc3), "", Trim(rsTrnLogBP!Desc3)) + "'," & _
        Format(rsDiscDet!Allocation, "#########0.00") + "," + Format(rsDiscDet!Allocation, "#########0.00") + ",0," & _
        Format(0, "#########0.00") + "," + Format(0, "#########0.00") + ",0," & _
        Format(0, "#########0.00") + "," + Format(0, "#########0.00") + ",0," & _
        Format(0, "#########0.00") + "," + Format(0, "#########0.00") + ",0,"
        TSQL = TSQL + "'l/sum'," & _
        "'l/sum'," & _
        Str(-1) + "," & _
        Format(0, "#########0.00") + "," & _
        Format(-rsDiscDet!Allocation, "#########0.00") + "," + Format(-rsDiscDet!Allocation, "#########0.00") + ",0," & _
        Format(0, "#########0.00") + "," + Format(0, "#########0.00") + ",0," & _
        Format(0, "#########0.00") + "," + Format(0, "#########0.00") + ",0," & _
        Format(0, "#########0.00") + "," + Format(0, "#########0.00") + ",0," & _
        Str(0) + "," & _
        "'" + rsTrnLogBP!DorE + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!Plot), "", Trim(rsTrnLogBP!Plot)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!LiftStage), "", Trim(rsTrnLogBP!LiftStage)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!BuyersOrder), "", Trim(rsTrnLogBP!BuyersOrder)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!Salesperson1), "", Trim(rsTrnLogBP!Salesperson1)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!Salesperson2), "", Trim(rsTrnLogBP!Salesperson2)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!Salesperson3), "", Trim(rsTrnLogBP!Salesperson3)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!TMSpecifier), "", Trim(rsTrnLogBP!TMSpecifier)) + "'," & _
        "0," & _
        "'" + IIf(IsNull(rsTrnLogBP!shipmthd), "", Trim(rsTrnLogBP!shipmthd)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!OriginCountry), "", Trim(rsTrnLogBP!OriginCountry)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!VehicleType), "", Trim(rsTrnLogBP!VehicleType)) + "'," & _
        "''," & _
        "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
        TSQL = TSQL + "'E'," & _
        "'" + rsDiscHead!voucherno + "'," & _
        "'" + "Extra Discount - Inv:" + Trim(rsDiscHead!voucherno) + "',"
        TSQL = TSQL & "'" & Format(gdtmTaxDate, gconstDDMMYYYY) & "')"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        ' create new debit note detail line in dbo_bpdbcrdet
        
        TSQL = "INSERT INTO dbo_bpdbcrdet (Branch,OrderType,IntInvNo,AdviceNote,OrderNo,Line,Rev,Coff_No" & _
        ",Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
        ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
        "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer," & _
        "HaulPer,Qty,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP" & _
        ",CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID," & _
        "BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE," & _
        "Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd," & _
        "OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,ucamt,reversed,debitref) VALUES ("
        TSQL = TSQL + "'" + gstrBranchNumber + "'," & _
        "'" + Trim(rsTrnLogBP!OrderType) + "'," & _
        "'" + gstrNewDebitNoteNo + "'," & _
        "'" + Trim(rsTrnLogBP!AdviceNote) + "'," & _
        "'" + Trim(rsDiscDet!Orderno) + "'," & _
        Trim(Str(rsDiscDet!Line)) + "," & _
        "'" + Trim(rsTrnLogBP!Rev) + "'," & _
        Str(rsTrnLogBP!coff_no) + "," & _
        Trim(Str(rsTrnLogBP!Coff_suffix)) + "," & _
        Trim(Str(rsTrnLogBP!seqno)) + "," & _
        "'" + Trim(rsTrnLogBP!CustomerCodeAmended) + "'," & _
        "'" + Trim(Left(BPDebitDiscountMain.cmbSupplier, 10)) + "'," & _
        "'" + Trim(rsTrnLogBP!works) + "'," & _
        Trim(Str(rsTrnLogBP!TMBRickYard)) + "," & _
        "'" + IIf(IsNull(rsTrnLogBP!prodcode), "", Trim(rsTrnLogBP!prodcode)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!sizeshape), "", Trim(rsTrnLogBP!sizeshape)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!analysiscode), "", Trim(rsTrnLogBP!analysiscode)) + "'," & _
        """" + IIf(IsNull(rsTrnLogBP!Desc1), "", Trim(rsTrnLogBP!Desc1)) + """" + "," & _
        "'" + IIf(IsNull(rsTrnLogBP!Desc2), "", Trim(rsTrnLogBP!Desc2)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!Desc3), "", Trim(rsTrnLogBP!Desc3)) + "',"
        TSQL = TSQL + Trim(Str(rsDiscDet!Allocation)) + "," & _
        Trim(Str(rsDiscDet!Allocation)) + "," & _
        "0," & _
        Trim(Str(0)) + "," & _
        Trim(Str(0)) + "," & _
        "0," & _
        Trim(Str(0)) + "," & _
        Trim(Str(0)) + "," & _
        "0," & _
        Trim(Str(0)) + "," & _
        Trim(Str(0)) + "," & _
        "0,"
        TSQL = TSQL + "'l/sum'," & _
        "'l/sum'," & _
        Trim(Str(1)) + "," & _
        Format(rsDiscDet!Allocation, "#########0.00") + "," & _
        Format(rsDiscDet!Allocation, "#########0.00") + "," & _
        "0," & _
        Format(0, "#########0.00") + "," & _
        Format(0, "#########0.00") + "," & _
        "0," & _
        Format(0, "#########0.00") + "," & _
        Format(0, "#########0.00") + "," & _
        "0," & _
        Format(0, "#########0.00") + "," & _
        Format(0, "#########0.00") + "," & _
        "0,"
        TSQL = TSQL + "0," & _
        "'" + Trim(rsTrnLogBP!DorE) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!Plot), "", rsTrnLogBP!Plot) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!LiftStage), "", rsTrnLogBP!LiftStage) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!BuyersOrder), "", rsTrnLogBP!BuyersOrder) + "'," & _
        "'" + Trim(rsTrnLogBP!Salesperson1) + "'," & _
        "'" + Trim(rsTrnLogBP!Salesperson2) + "'," & _
        "'" + Trim(rsTrnLogBP!Salesperson3) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!TMSpecifier), "", Trim(rsTrnLogBP!TMSpecifier)) + "'," & _
        Trim(Str(rsTrnLogBP!weightinkg)) + "," & _
        "'" + IIf(IsNull(rsTrnLogBP!shipmthd), "", Trim(rsTrnLogBP!shipmthd)) + "',"
        TSQL = TSQL + "'" + IIf(IsNull(rsTrnLogBP!OriginCountry), "", Trim(rsTrnLogBP!OriginCountry)) + "'," & _
        "'" + IIf(IsNull(rsTrnLogBP!VehicleType), "", Trim(rsTrnLogBP!VehicleType)) + "'," & _
        "'" + Str(Now()) + "'," & _
        "'" + Trim(DBUser) + "'," & _
        "'" + Str(Now()) + "'," & _
        "'" + Trim(DBUser) + "'," & _
        Trim(Str(0)) + "," & _
        Trim(Str(0)) + ",0,'" + rsDiscHead!voucherno + "')"
        dbCM.Execute TSQL, dbSeeChanges

nextInvoiceDetailLine:

        rsDiscDet.MoveNext
    Loop
    
nextInvoiceHeader:
    rsDiscHead.MoveNext
Loop

' all detail lines have been processed for this debit note
' so create the header in bpdbcrhead

'Create bpdbcrhead record

gstrDocumentDescriptionText = "Ext Disc :" + Trim(strListOfInvoices)

TSQL = "INSERT INTO dbo_bpdbcrhead (Printed,IntInvNo,InvoiceDate" & _
    ",Supplier,Branch,NetValue,TaxValue,GrossValue,BPCurncyID,TxDtlID,TxDtlPerc,CreatdDt," & _
    "CreatdBy,ModifDt,ModifBy,TrxType,Frozen,Reason,DocType,Notes,supplrInvNo,dynnote) VALUES (" & _
    "0,'" + gstrNewDebitNoteNo + "'," & _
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
    "'E'," & _
    "'D'," + """" + Trim(BPDBComments) + """" + ",'" + strSupplierInvoiceNumber + "','" + strListOfInvoices + "')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'***********************************************************************************************

' BATCH_HEADERS Record
Call createBatchHeader(Now, gconstPMSource, gstrBatchNumber, gconstPMSeries, "LCA", 1, gcurgrossgbp)

' PM_KEY_MSTR Record
Call createPMkeyMstr(gstrNewDebitNoteNo, gconstPMdoctypeDebitNote, Left(cmbSupplier, 10), gstrDocnumbr, gdtmTaxDate)

' PM_TRANSACTION_WORK Record
Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, gstrNewDebitNoteNo, gstrDocumentDescriptionText, Left(cmbSupplier, 10), gstrDocnumbr, gconstPMdoctypeDebitNote, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)

' PM_DISTRIBUTION_WORK_OPEN Purchase Value Record
glngSequenceNumber = 0
Call createPMDistribution(DBName, gstrNewDebitNoteNo, gcurnetgbp, 0, gcurNetCurncy, 0, PurchActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)

' PM_DISTRIBUTION_WORK_OPEN Purchase Tax Record
Call createPMDistribution(DBName, gstrNewDebitNoteNo, gcurtaxgbp, 0, gcurTaxCurncy, 0, glngTaxActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)

' PM_DISTRIBUTION_WORK_OPEN Creditor Balance Record
Call createPMDistribution(DBName, gstrNewDebitNoteNo, 0, gcurgrossgbp, 0, gcurGrossCurncy, CreditorActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)

' PM_TAX_WORK Record
Call createPMTax(gstrNewDebitNoteNo, gconstPMdoctypeDebitNote, Left(cmbSupplier, 10), gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)

'***********************************************************************************************

Unload BPDebitDiscountMain

End Sub

Private Sub cmbSupplier_Click()

' Get supplier record and tax details

Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then Exit Sub
Call getTaxActIndx(rsSupplier!taxschid)
If Not OK Then Exit Sub

txtTaxCode = Trim(rsSupplier!taxschid)
txtTaxRate = gcurTXDTLPCT

' populate rsInvHead and show all invoice for this supplier in bottom grid
PopulateInvoiceGrid

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtDocDate.SetFocus

End Sub

Private Sub Form_Load()
BPDBReady = False

If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        rsAllSuppliers.MoveNext
    Loop
End If

RestartForm

BPDBReady = True
End Sub

Sub RestartForm()
txtDocDate = Now()
TSQL = "DELETE * FROM tmp_bpdiscdet"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "DELETE * FROM tmp_bpdischead"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
qsql = "SELECT * FROM tmp_bpdischead ORDER BY seqno"
Set rsDiscHead = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

cmbSupplier.Enabled = True
txtDocDate.Enabled = True
BPDBComments = ""
BPDBSeqno = 1

Temp_BP_Db_No = "DBtmp"
btnsave.Enabled = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsInvHead = Nothing
Set rsInvDet = Nothing
End Sub

Private Sub grdBPInv_DblClick()

rsInvHead.MoveFirst
rsInvHead.Move grdBPInv.Row - 1

' check if this invoice is already in the top grid
qsql = "SELECT supplier FROM tmp_bpdischead WHERE dyndocno='" + Trim(rsInvHead!docnumbr) + "'"
Set rsTemp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsTemp.EOF And rsTemp.BOF) Then
    MsgBox "That invoice has already been added", vbOKOnly, "Cannot add"
    Exit Sub
End If

' supplier and document date cannot now be changed
txtDocDate.Enabled = False
cmbSupplier.Enabled = False


' get all original invoice lines for this invoice from trnlogbp
qsql = "SELECT dyndocno,line,orderno,desc1,goodslinevalgbp,cranelinevalgbp,bandlinevagbp,haullinevalgbp FROM dbo_trnlogbp"
qsql = qsql & " WHERE dyndocno='" + Trim(rsInvHead!docnumbr) + "'"
qsql = qsql & " AND trxtype=1"
qsql = qsql & " ORDER BY dyndocno,orderno,line"
Set rsInvDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsInvDet.EOF And rsInvDet.BOF Then
    MsgBox "Cannot find any TrnlogBP lines for this invoice. Cannot continue.", vbOKOnly, "Missing Data"
    Exit Sub
End If
rsInvDet.MoveLast
rsInvDet.MoveFirst
Do While Not rsInvDet.EOF
    ' populate tmp_bpdiscdet with trnlogbp records
    TSQL = "INSERT INTO tmp_bpdiscdet (DynDocNo,Orderno,Line,Desc1,Lineval,Allocation) VALUES (" & _
        "'" + Trim(rsInvDet!DynDocNo) + "'," & _
        "'" + Trim(rsInvDet!Orderno) + "'," & _
        Str(rsInvDet!Line) + "," & _
        """" + Trim(rsInvDet!Desc1) + """" + "," & _
        Format(CCur(rsInvDet!Goodslinevalgbp) + CCur(rsInvDet!cranelinevalgbp) + CCur(rsInvDet!bandlinevagbp) + CCur(rsInvDet!haullinevalgbp), "########0.00") + "," & _
        Format(0, "##0.00") + ")"
    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    rsInvDet.MoveNext
Loop
        
' now read the records again into rsinvdet !!!!
qsql = "SELECT * FROM tmp_bpdiscdet WHERE dyndocno='" + Trim(rsInvHead!docnumbr) + "' ORDER BY orderno,line"
Set rsInvDet = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
If rsInvDet.EOF And rsInvDet.BOF Then
    MsgBox "Cannot find any TrnlogBP lines for this invoice. Cannot continue.", vbOKOnly, "Missing Data"
    Exit Sub
End If

rsInvDet.MoveLast
rsInvDet.MoveFirst

BPDebitDiscountDet.Show vbModal
PopulateDebitGrid
Set rsInvDet = Nothing
End Sub

Private Sub txtDocDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtNetValue.SetFocus

End Sub

Private Sub txtNetValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtTaxvalue.SetFocus

End Sub

Private Sub txtNetValue_LostFocus()
If BPDBReady = True Then
    If Not IsNumeric(txtNetValue) Then
        txtNetValue = 0
    End If
    If IsNumeric(txtTaxvalue) Then
'        txtGrossValue = CCur(txtNetValue) + CCur(txtTaxValue)
    End If
End If
End Sub

Private Sub txtTaxValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
'If cmbSupplier.Enabled = True Then
'    cmbSupplier.SetFocus
'Else
    txtGrossValue.SetFocus
'End If

End Sub

Sub PopulateInvoiceGrid()

grdBPInv.Rows = 1
grdBPInv.FixedRows = 0
grdBPInv.Rows = 0
grdBPInv.Clear

qsql = "SELECT vchrnmbr,docnumbr,docdate,prchamnt,taxamnt,docamnt FROM pm_transaction_open" & _
    " WHERE vendorid='" + Left(cmbSupplier, 10) + "'"
    
qsql = qsql & " AND DOCNUMBR LIKE '" & Trim(gstrBranchLetters) & "*'"
qsql = qsql & " AND doctype=1 ORDER BY docdate DESC"
Set rsInvHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsInvHead.EOF And rsInvHead.BOF Then
    MsgBox "There are no unpaid invoices for this supplier", vbOKOnly, "No data for this branch"
    Exit Sub
End If

rsInvHead.MoveLast
rsInvHead.MoveFirst
grdBPInv.Rows = rsInvHead.RecordCount + 1
grdBPInv.FixedRows = 1
grdBPInv.Cols = 6
grdBPInv.FixedCols = 0
grdBPInv.AllowUserResizing = flexResizeColumns
grdBPInv.SelectionMode = flexSelectionByRow
grdBPInv.ColWidth(0) = 1800
grdBPInv.ColWidth(1) = 1800
grdBPInv.ColWidth(2) = 1300
grdBPInv.ColWidth(3) = 1300
grdBPInv.ColWidth(4) = 1300
grdBPInv.ColWidth(5) = 1300

grdBPInv.Row = 0
grdBPInv.Col = 0
grdBPInv.Text = "Supplier's Invoice No."
grdBPInv.Col = 1
grdBPInv.Text = "TM Document Ref."
grdBPInv.Col = 2
grdBPInv.Text = "Invoice Date"
grdBPInv.Col = 3
grdBPInv.Text = "Net Value"
grdBPInv.Col = 4
grdBPInv.Text = "Tax Value"
grdBPInv.Col = 5
grdBPInv.Text = "Gross Value"

Do While Not rsInvHead.EOF
    grdBPInv.Row = grdBPInv.Row + 1
    grdBPInv.Col = 0
    grdBPInv.CellAlignment = 0
    grdBPInv.Text = rsInvHead!VCHRNMBR
    grdBPInv.Col = 1
    grdBPInv.CellAlignment = 0
    grdBPInv.Text = rsInvHead!docnumbr
    grdBPInv.Col = 2
    grdBPInv.CellAlignment = 0
    grdBPInv.Text = Format(rsInvHead!docdate, gconstDDMMYYYY)
    grdBPInv.Col = 3
    grdBPInv.CellAlignment = 7
    grdBPInv.Text = Format(rsInvHead!prchamnt, "#########0.00")
    grdBPInv.Col = 4
    grdBPInv.CellAlignment = 7
    grdBPInv.Text = Format(rsInvHead!taxamnt, "#########0.00")
    grdBPInv.Col = 5
    grdBPInv.CellAlignment = 7
    grdBPInv.Text = Format(rsInvHead!docamnt, "#########0.00")
    rsInvHead.MoveNext
Loop
End Sub

Private Sub txtTaxValue_LostFocus()
If BPDBReady = True Then
    If Not IsNumeric(txtTaxvalue) Then
        txtTaxvalue = 0
    End If
    If IsNumeric(txtNetValue) Then
'        txtGrossvalue = CCur(txtNetvalue) + CCur(txtTaxvalue)
    End If
End If
End Sub

Sub PopulateDebitGrid()
Dim bldnet As Currency

txtCalcNet = Format(0, "########0.00")
txtCalcTax = Format(0, "########0.00")
txtCalcGross = Format(0, "########0.00")

qsql = "SELECT * FROM tmp_bpdischead ORDER BY seqno"
Set rsDiscHead = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

grdDebit.Rows = 1
grdDebit.FixedRows = 0
grdDebit.Rows = 0
grdDebit.Clear
If rsDiscHead.EOF And rsDiscHead.BOF Then
    Exit Sub
End If

rsDiscHead.MoveLast
rsDiscHead.MoveFirst
grdDebit.Rows = rsDiscHead.RecordCount + 1
grdDebit.Cols = 6
grdDebit.FixedCols = 0
grdDebit.FixedRows = 1
grdDebit.ColWidth(0) = 1800
grdDebit.ColWidth(1) = 1800
grdDebit.ColWidth(2) = 1300
grdDebit.ColWidth(3) = 1300
grdDebit.ColWidth(4) = 1300
grdDebit.ColWidth(5) = 1300
grdDebit.Col = 0
grdDebit.Row = 0
grdDebit.Text = "TM Document Ref"
grdDebit.Col = 1
grdDebit.Text = "Supplier's Invoice No"
grdDebit.Col = 2
grdDebit.Text = "Invoice Date"
grdDebit.Col = 3
grdDebit.Text = "Invoice Nett Value"
grdDebit.Col = 4
grdDebit.Text = "Discount %"
grdDebit.Col = 5
grdDebit.Text = "Discount Value"
bldnet = 0
Do While Not rsDiscHead.EOF
    grdDebit.Row = grdDebit.Row + 1
    grdDebit.Col = 0
    grdDebit.Text = Trim(rsDiscHead!DynDocNo)
    grdDebit.Col = 1
    grdDebit.Text = Trim(rsDiscHead!voucherno)
    grdDebit.Col = 2
    grdDebit.Text = Format(rsDiscHead!bpinvdate, gconstDDMMYYYY)
    grdDebit.Col = 3
    grdDebit.Text = Format(rsDiscHead!invcval, "########0.00")
    grdDebit.Col = 4
    grdDebit.Text = Format(rsDiscHead!dscperc, "####0.00")
    grdDebit.Col = 5
    grdDebit.Text = Format(rsDiscHead!Val, "########0.00")
    bldnet = bldnet + rsDiscHead!Val
    rsDiscHead.MoveNext
Loop

txtCalcNet = Format(bldnet, "########0.00")
Response = MsgBox("Do you want VAT on this Debit Note", vbYesNo)
If Response = vbYes Then
  txtCalcTax = Format(bldnet * (CCur(txtTaxRate) / 100), "########0.00")
Else
  txtCalcTax = 0
End If
txtCalcGross = CCur(txtCalcNet) + CCur(txtCalcTax)

End Sub


