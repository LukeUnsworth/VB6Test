VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPAddSvcInvMain 
   Caption         =   "Enter Haulier Invoice against Undercharge"
   ClientHeight    =   7545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14265
   Icon            =   "BPAddSvcInvMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7545
   ScaleWidth      =   14265
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtPayterms 
      Height          =   285
      Left            =   2100
      TabIndex        =   32
      Text            =   "Text1"
      Top             =   7020
      Visible         =   0   'False
      Width           =   795
   End
   Begin VB.TextBox txtTaxID 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8040
      Locked          =   -1  'True
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   840
      Width           =   1335
   End
   Begin VB.CommandButton btnDelLine 
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   9000
      TabIndex        =   30
      TabStop         =   0   'False
      Top             =   3600
      Width           =   2055
   End
   Begin VB.ComboBox cmbAddType 
      Height          =   315
      ItemData        =   "BPAddSvcInvMain.frx":0442
      Left            =   5160
      List            =   "BPAddSvcInvMain.frx":044C
      Style           =   2  'Dropdown List
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   840
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtBPNet 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   6480
      Width           =   1095
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save Invoice"
      Height          =   495
      Left            =   9000
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   6960
      Width           =   2055
   End
   Begin VB.TextBox txtTaxRate 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   9480
      Locked          =   -1  'True
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   840
      Width           =   735
   End
   Begin VB.TextBox txtBPTax 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   7440
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   6480
      Width           =   1095
   End
   Begin VB.TextBox txtBPGross 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   9600
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   6480
      Width           =   1455
   End
   Begin VB.TextBox txtAdviceNote 
      Height          =   285
      Left            =   1920
      MaxLength       =   10
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   840
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   288
      Left            =   1200
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   4575
   End
   Begin VB.TextBox txtSupplrInvoiceNo 
      Height          =   285
      Left            =   1920
      MaxLength       =   10
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   480
      Width           =   1815
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10200
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   240
      Width           =   855
   End
   Begin VB.TextBox txtNetvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   2880
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   1320
      Width           =   2055
   End
   Begin VB.TextBox txtTaxvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5880
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   1320
      Width           =   2055
   End
   Begin VB.TextBox txtGrossvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   9000
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   1320
      Width           =   1935
   End
   Begin MSMask.MaskEdBox txtInvoiceDate 
      Height          =   255
      Left            =   8040
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtInvoiceDueDate 
      Height          =   255
      Left            =   8040
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   480
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdBPInvoice 
      Height          =   1815
      Left            =   120
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   1680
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
   Begin MSFlexGridLib.MSFlexGrid grdOrder 
      Height          =   2055
      Left            =   120
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   4140
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   3625
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   11040
      Y1              =   4080
      Y2              =   4080
   End
   Begin VB.Label Label17 
      Caption         =   "Addendum Type"
      Height          =   255
      Left            =   3840
      TabIndex        =   29
      Top             =   840
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label Label15 
      Caption         =   "Total Goods"
      Height          =   255
      Left            =   360
      TabIndex        =   28
      Top             =   6480
      Width           =   1695
   End
   Begin VB.Label Label14 
      Caption         =   "Tax Rate"
      Height          =   255
      Left            =   5040
      TabIndex        =   27
      Top             =   6480
      Width           =   735
   End
   Begin VB.Label Label12 
      Caption         =   "Total VAT"
      Height          =   255
      Left            =   6600
      TabIndex        =   26
      Top             =   6480
      Width           =   1695
   End
   Begin VB.Label Label13 
      Caption         =   "Total Gross"
      Height          =   255
      Left            =   8640
      TabIndex        =   25
      Top             =   6480
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Haulier"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Haulier's Invoice No."
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   480
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Invoice Date"
      Height          =   255
      Left            =   6720
      TabIndex        =   15
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Due Date"
      Height          =   255
      Left            =   6720
      TabIndex        =   14
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Haulier's Invoice Values:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   1320
      Width           =   2055
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   1200
      Y2              =   1200
   End
   Begin VB.Label Label6 
      Caption         =   "Nett"
      Height          =   255
      Left            =   2280
      TabIndex        =   12
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   255
      Left            =   5400
      TabIndex        =   11
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   255
      Left            =   8400
      TabIndex        =   10
      Top             =   1320
      Width           =   735
   End
End
Attribute VB_Name = "BPAddSvcInvMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload BPAddSvcInvMain
End Sub

Private Sub btnDelPendUC_Click()
 qsql = "SELECT sizekey FROM bpucpend WHERE supplier='" + Left(cmbSupplier, 10) + "'"
Set rspend = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rspend.BOF And rspend.EOF Then
    Exit Sub
End If
DelBPUCPend.Show vbModal
End Sub

Private Sub btnDelLine_Click()
If rsBPInv.BOF And rsBPInv.EOF Then
    MsgBox "Nothing to delete", vbOKOnly, "Cannot Delete"
    Exit Sub
End If

rsBPInv.MoveLast
rsBPInv.Delete

grdBPInvoice.Rows = 0
PopulateBPInvoiceGrid

RecalcTotals

End Sub

Private Sub btnsave_Click()
Dim OrderList As String, OldInvoiceDate As Date, rsUCPend As Recordset, cDealstr As String

OrderList = ""

If IsNull(cmbSupplier) Or Trim(cmbSupplier) = "" Then
    MsgBox "Please identify the haulier", vbOKOnly, "Required data"
    cmbSupplier.SetFocus
    Exit Sub
End If
    
If IsNull(txtSupplrInvoiceNo) Or Trim(txtSupplrInvoiceNo) = "" Then
    MsgBox "Please enter the haulier's invoice number", vbOKOnly, "Required data"
    txtSupplrInvoiceNo.SetFocus
    Exit Sub
End If
    
If IsNull(txtInvoiceDate) Or Trim(txtInvoiceDate) = "" Then
    MsgBox "Please enter the haulier's invoice date", vbOKOnly, "Required data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If
    
If Not IsDate(txtInvoiceDate) Then
    MsgBox "The invoice date is not a valid date", vbOKOnly, "Bad data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If
    
If IsNull(txtInvoiceDueDate) Or Trim(txtInvoiceDueDate) = "" Then
    MsgBox "Please enter the invoice due date", vbOKOnly, "Required data"
    txtInvoiceDueDate.SetFocus
    Exit Sub
End If

If Not IsDate(txtInvoiceDueDate) Then
    MsgBox "The invoice due date is not a valid date", vbOKOnly, "Bad data"
    txtInvoiceDueDate.SetFocus
    Exit Sub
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
    MsgBox "The haulier's net plus tax values do not equal the gross value entered. The transaction cannot be saved like this.", vbOKOnly, "Bad Data"
    Exit Sub
End If

' check VAT code is valid
If Not VATCodeIsValid(txtTaxID, "PM") Then
    MsgBox txtVATCode, , "Invalid VAT Code"
    Exit Sub
End If

' check selected VAT rate matches values on supplier invoice
If Not VATRateIsReasonable(CCur(txtNetValue), CCur(txtTaxvalue), CCur(txtTaxRate)) Then
    MsgBox "Save aborted", , "VAT rate looks wrong"
    Exit Sub
End If

If rsBPInv.BOF And rsBPInv.EOF Then
    MsgBox "Cannot save with no lines", vbOKOnly, "Required data"
    Exit Sub
End If

If txtNetValue - txtBPNet <> 0 Then
    MsgBox "Total goods must equal haulier's invoice nett value", vbOKOnly, "Cannot save"
    Exit Sub
End If

OldInvoiceDate = txtInvoiceDate
SpecialBPNote = "BP Invoice Date:" + Format(OldInvoiceDate, gconstDDMMYYYY)


    If Format(txtInvoiceDate, gconstDDMMYYYY) > PLEndDate Then
        MsgBox "The invoice date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
        Exit Sub
    End If
    
    If Format(txtInvoiceDate, gconstDDMMYYYY) < PLStartDate Then
        If MsgBox("This old invoice date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
            txtInvoiceDate = PLStartDate
        Else
            Exit Sub
        End If
    End If

txtSupplrInvoiceNo = UCase(txtSupplrInvoiceNo)
txtSupplrInvoiceNo.MaxLength = 16
txtSupplrInvoiceNo = Trim(txtSupplrInvoiceNo) + Left(cmbSupplier, 5)

'Check that SupplrInvoiceNo is now unique accross the ledger
qsql = "SELECT cntrlnum FROM pm_key_mstr WHERE cntrlnum='" + Trim(txtSupplrInvoiceNo) + "'"
Set rsunq = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsunq.EOF And rsunq.BOF) Then
    MsgBox "The haulier's invoice number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If
qsql = "SELECT supplrinvno FROM dbo_pihead WHERE supplrinvno='" + Trim(txtSupplrInvoiceNo) + "'"
Set rsunq = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsunq.EOF And rsunq.BOF) Then
    MsgBox "The haulier's invoice number has already been used", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If
btnsave.Enabled = False

'Create list of deal numbers referenced by this purchase invoice
rsBPInv.MoveFirst
cDealstr = ""
Do While Not rsBPInv.EOF
    If InStr(1, cDealstr, Trim(rsBPInv!Orderno)) = 0 Then
        If cDealstr = "" Then
            cDealstr = Trim(rsBPInv!Orderno)
        Else
            cDealstr = cDealstr + "," + Trim(rsBPInv!Orderno)
        End If
    End If
    rsBPInv.MoveNext
Loop

cDealstr = Left(cDealstr, 15 - Len(txtAdviceNote)) + "/" + Trim(txtAdviceNote) + "/UC"

' Check if DynDocNo or Voucher No has already been used
cDealstr = CheckDynDocNo(cDealstr)
tmpSuppInvNo = MakePMVoucherUnique(Trim(txtSupplrInvoiceNo.Text))
If tmpSuppInvNo <> "" Then
    txtSupplrInvoiceNo.Text = tmpSuppInvNo
Else
    MsgBox "Sorry, the Supplier's Invoice Number is NOT unique in Dynamics and I am unable to change it automatically!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If
    
If bpScrMode <> "A" Then
    'The old invoice header must be deleted
    TSQL = "DELETE FROM dbo_piheadtmp WHERE intinvno='" + Trim(gstrInternalBPInvoiceno) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    'And lines for it - don't panic, they get saved below
    TSQL = "DELETE FROM dbo_pidettmp WHERE intinvno='" + Trim(gstrInternalBPInvoiceno) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If
        
TSQL = "INSERT INTO dbo_piheadtmp (IntInvNo,SupplrInvNo,InvoiceDate," & _
"InvoiceDueDate,Supplier,Branch,NetValue,TaxValue,GrossValue,BPCurncyID," & _
"TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,DynDocNo,DynNote,TrxType,Frozen) VALUES (" & _
"'" + Trim(gstrInternalBPInvoiceno) + "'," & _
"'" + Trim(txtSupplrInvoiceNo) + "'," & _
"'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
"'" + Format(txtInvoiceDueDate, gconstDDMMYYYY) + "'," & _
"'" + Left(cmbSupplier, 10) + "'," & _
"'" + gstrBranchNumber + "'," & _
Str(txtNetValue) + "," & _
Str(txtTaxvalue) + "," & _
Str(txtGrossValue) + "," & _
"'GBP'," & _
"'" + Trim(txtTaxID) + "'," & _
Str(txtTaxRate) + "," & _
"'" + Str(Now()) + "'," & _
"'" + DBUser + "'," & _
"'" + Str(Now()) + "'," & _
"'" + DBUser + "'," & _
"'" + cDealstr + "'," & _
"'" + SpecialBPNote + "',4,0)"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

TSQL = "INSERT INTO dbo_pidettmp SELECT * FROM tmp_pidettmp"
dbTMP.Execute TSQL, dbSeeChanges
    
'Need to locate original undercharge line in trnlogbp, and reverse it.
rsBPInv.MoveFirst
Do While Not rsBPInv.EOF
    qsql = "SELECT UcNo,supplrinvno FROM dbo_bpucpend WHERE branch='" + gstrBranchNumber + "' AND " & _
        "supplier='" + rsBPInv!Supplier + "' AND " & _
        "orderno='" + rsBPInv!Orderno + "' AND " & _
        "line=" + Str(rsBPInv!Line) + " AND " & _
        "rev='" + rsBPInv!Rev + "' AND " & _
        "coff_no=" + Str(rsBPInv!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsBPInv!Coff_suffix) + " AND " & _
        "seqno=" + Str(rsBPInv!seqno) + " AND " & _
        "advicenote='" + Trim(rsBPInv!origadvnt) + "'"
    Set rsUCPend = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsUCPend.EOF And rsUCPend.BOF Then
        MsgBox "Couldn't find Trnlogbp record for undercharge. Cannot create undercharge record.", vbOKOnly, "Missing Data"
    Else
        qsql = "SELECT * FROM dbo_trnlogbp WHERE branch='" + gstrBranchNumber + "' AND " & _
            "suppliercodeamended='" + rsBPInv!Supplier + "' AND " & _
            "orderno='" + rsBPInv!Orderno + "' AND " & _
            "line=" + Str(rsBPInv!Line) + " AND " & _
            "rev='" + rsBPInv!Rev + "' AND " & _
            "coff_no=" + Str(rsBPInv!coff_no) + " AND " & _
            "coff_suffix=" + Str(rsBPInv!Coff_suffix) + " AND " & _
            "seqno=" + Str(rsBPInv!seqno) + " AND " & _
            "trxtype=2"
        'qsql=qsql & " AND supplierinvoiceno='" + Trim(rsUCPend!SupplrInvNo) + "'"
        qsql = qsql & " AND IntInvNo='" + Trim(rsUCPend!UCNo) + "'"
        Set rsbpwh = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsbpwh.BOF And rsbpwh.EOF Then
            MsgBox "Couldn't find Trnlogbp record for original undercharge. Cannot create undercharge reversal in Trnlogbp", vbOKOnly, "Missing Data"
        Else
            DynNote = "Undercharge Invoiced"
            ' set gintSalesSplit (% to salesperson1)
            Call setSalesSplit(Trim(rsbpwh!Orderno))
            
            
            TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsbpwh!Orderno) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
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
            ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy) VALUES (" & _
            Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
            "'" + Trim(rsbpwh!branch) + "'," & _
            "'" + rsbpwh!OrderType + "'," & _
            "'" + gstrInternalBPInvoiceno + "'," & _
            "'" + Trim(rsbpwh!DynDocNo) + "'," & _
            "'" + Trim(txtAdviceNote) + "'," & _
            "'" + Trim(rsbpwh!Orderno) + "'," & _
            Trim(Str(rsbpwh!Line)) + "," & _
            "'" + Trim(rsbpwh!Rev) + "',"
            TSQL = TSQL + Str(rsbpwh!coff_no) + "," & _
            Trim(Str(rsbpwh!Coff_suffix)) + "," & _
            Trim(Str(rsbpwh!seqno)) + "," & _
            "3," & _
            "'" + Trim(rsbpwh!customercodeoriginal) + "'," & _
            "'" + Trim(rsbpwh!CustomerCodeAmended) + "'," & _
            "'" + Trim(rsbpwh!suppliercodeoriginal) + "'," & _
            "'" + Trim(rsbpwh!SupplierCodeAmended) + "'," & _
            "'" + Trim(rsbpwh!works) + "'," & _
            Trim(Str(rsbpwh!TMBRickYard)) + "," & _
            "'" + IIf(IsNull(rsbpwh!prodcode), "", Trim(rsbpwh!prodcode)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!sizeshape), "", Trim(rsbpwh!sizeshape)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!analysiscode), "", Trim(rsbpwh!analysiscode)) + "'," & _
            """" + IIf(IsNull(rsbpwh!Desc1), "", Trim(rsbpwh!Desc1)) + """" + "," & _
            "'" + IIf(IsNull(rsbpwh!Desc2), "", Trim(rsbpwh!Desc2)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!Desc3), "", Trim(rsbpwh!Desc3)) + "'," & _
            Format(-rsbpwh!GoodsGBP, "#########0.00") + "," + Format(-rsbpwh!GoodsOrderCurncyID, "#########0.00") + ",0," & _
            Format(-rsbpwh!CraneGBP, "#########0.00") + "," + Format(-rsbpwh!CraneOrderCurncyID, "#########0.00") + ",0," & _
            Format(-rsbpwh!BandGBP, "#########0.00") + "," + Format(-rsbpwh!BandOrderCurncyID, "#########0.00") + ",0," & _
            Format(-rsbpwh!HaulGBP, "#########0.00") + "," + Format(-rsbpwh!HaulOrderCurncyID, "#########0.00") + ",0,"
            TSQL = TSQL + "'" + Trim(rsbpwh!BPper) + "'," & _
            "'" + Trim(rsbpwh!HaulPer) + "'," & _
            Str(-rsbpwh!qty) + "," & _
            Format(-rsbpwh!BPTheoLineValGBP, "#########0.00") + "," & _
            Format(-rsbpwh!Goodslinevalgbp, "#########0.00") + "," + Format(-rsbpwh!goodslinevalordercurncyid, "#########0.00") + ",0," & _
            Format(-rsbpwh!cranelinevalgbp, "#########0.00") + "," + Format(-rsbpwh!cranelinevalordercurncyid, "#########0.00") + ",0," & _
            Format(-rsbpwh!bandlinevagbp, "#########0.00") + "," + Format(-rsbpwh!bandlinevalordercurncyid, "#########0.00") + ",0," & _
            Format(-rsbpwh!haullinevalgbp, "#########0.00") + "," + Format(-rsbpwh!haullinevalordercurncyid, "#########0.00") + ",0," & _
            Str(rsbpwh!Goodsmoved) + "," & _
            "'" + rsbpwh!DorE + "'," & _
            "'" + IIf(IsNull(rsbpwh!Plot), "", Trim(rsbpwh!Plot)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!LiftStage), "", Trim(rsbpwh!LiftStage)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!BuyersOrder), "", Trim(rsbpwh!BuyersOrder)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!Salesperson1), "", Trim(rsbpwh!Salesperson1)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!Salesperson2), "", Trim(rsbpwh!Salesperson2)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!Salesperson3), "", Trim(rsbpwh!Salesperson3)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!TMSpecifier), "", Trim(rsbpwh!TMSpecifier)) + "'," & _
            "0," & _
            "'" + IIf(IsNull(rsbpwh!shipmthd), "", Trim(rsbpwh!shipmthd)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!OriginCountry), "", Trim(rsbpwh!OriginCountry)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!VehicleType), "", Trim(rsbpwh!VehicleType)) + "'," & _
            "'" + IIf(IsNull(rsbpwh!DynNote), "", Trim(rsbpwh!DynNote)) + "'," & _
            "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
    End If
    rsBPInv.MoveNext
Loop

'Now need to delete BPUCPend records addressed by new invoice lines
rsBPInv.MoveFirst
Do While Not rsBPInv.EOF
    TSQL = "DELETE FROM dbo_bpucpend WHERE branch='" + gstrBranchNumber + "' AND " & _
        "supplier='" + rsBPInv!Supplier + "' AND " & _
        "orderno='" + rsBPInv!Orderno + "' AND " & _
        "line=" + Str(rsBPInv!Line) + " AND " & _
        "rev='" + rsBPInv!Rev + "' AND " & _
        "coff_no=" + Str(rsBPInv!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsBPInv!Coff_suffix) + " AND " & _
        "seqno=" + Str(rsBPInv!seqno) + " AND " & _
        "advicenote='" + Trim(rsBPInv!origadvnt) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    rsBPInv.MoveNext
Loop

'Create new BPUCPend records and TRNLOGBP U/C pending records for
'each row where outstanding amount > 1.00
rsBPInv.MoveFirst
Do While Not rsBPInv.EOF
    If CCur(rsBPInv!UcAmt) > 1 Then
        If MsgBox("Create another undercharge record for £" + Format(rsBPInv!UcAmt, "########0.00") + "?", vbYesNo, "Create Undercharge?") = vbYes Then
            CreateUCPend
        End If
    End If
    rsBPInv.MoveNext
Loop

btncancel_Click

End Sub

Private Sub cmbProd_Click()
txtProdLine = Right(cmbProd, 1)
PopulateOrderGrid

End Sub

Private Sub cmbAddType_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtNetValue.SetFocus

End Sub

Private Sub cmbSupplier_Click()

PopulateOrderGrid
End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtSupplrInvoiceNo.SetFocus

End Sub

Private Sub cmbSupplier_LostFocus()

Call getSupplier(cmbSupplier)
If Not OK Then Exit Sub

txtPayTerms = Trim(rsSupplier!PYMTRMID)

End Sub

Private Sub Form_Load()
bp_drawn = False

If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        If Trim(rsAllSuppliers!vndclsid) = "TRADE H" Or Trim(rsAllSuppliers!vndclsid) = "TRADE B" Then
            cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        End If
        rsAllSuppliers.MoveNext
    Loop
End If

' get next internal PL invoice number
Call getSysNos("TMPBPIV")
Call incrementSysNos("TMPBPIV")
gstrInternalBPInvoiceno = Trim(gstrBranchNumber) & Trim(Str(rsSysNos!numval))

TSQL = "DELETE * FROM tmp_pidettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' make an empty recordset
qsql = "SELECT * FROM tmp_pidettmp"
Set rsBPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

bp_drawn = True
End Sub


Sub RestartForm()
cmbSupplier.Enabled = True
txtSupplrInvoiceNo = ""
txtAdviceNote = ""
txtInvoiceDate = ""
txtInvoiceDueDate = ""
txtNetValue = ""
txtTaxvalue = ""
txtGrossValue = ""
bpScrMode = "A"
btnsave.Enabled = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsUnderchg = Nothing
Set rspend = Nothing
Set rsbpwh = Nothing
Set rsbpvat = Nothing
Set rs1 = Nothing
Set rsBPInv = Nothing
Set rsOrdHead = Nothing
Set rsOrdProdList = Nothing
End Sub

Private Sub grdBPInvoice_DblClick()
'bpDetMode = "E"

'allok
'If OK = False Then Exit Sub

'rsBPInv.MoveFirst
'rsBPInv.Move grdBPInvoice.Row - 1

'BPAddInvDet.Show vbModal
'PopulateBPInvoiceGrid

End Sub

Private Sub grdOrder_DblClick()
Dim pl As String, sl As String, cl As String, lastpl As String
bpDetMode = "A"

allok
If OK = False Then Exit Sub

rsUnderchg.MoveFirst
rsUnderchg.Move grdOrder.Row - 1

txtAdviceNote = rsUnderchg!AdviceNote

BPAddSvcInvDet.Show vbModal
PopulateBPInvoiceGrid
cmbAddType.Enabled = False

End Sub

Private Sub txtDealno_LostFocus()
txtdealno = UCase(txtdealno)
If Trim(txtdealno) = "" Then
    cmbProd.Clear
    clearordergrid
    Exit Sub
End If

clearordergrid

qsql = "SELECT * FROM ordhead WHERE " & _
        "ordhead.orderno='" & txtdealno & _
        "'"
Set rsOrdHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If Not rsOrdHead.BOF And Not rsOrdHead.EOF Then
    rsOrdHead.MoveLast
    rsOrdHead.MoveFirst
    
    If rsOrdHead!Supplier <> Left(cmbSupplier, 10) Then
        MsgBox "The deal number you entered is for a different supplier", vbOKOnly, "Cannot add from deal"
        cmbProd.Clear
        grdOrder.Clear
        Exit Sub
    End If
    
    qsql = "SELECT productline,productdesc FROM ordprod WHERE " & _
        "orderno='" + rsOrdHead!Orderno + "' ORDER BY productline"
    Set rsOrdProdList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
          
    cmbProd.Clear
    rsOrdProdList.MoveLast
    rsOrdProdList.MoveFirst
    Do While Not rsOrdProdList.EOF
        cmbProd.AddItem rsOrdProdList!productdesc + "  " + Trim(rsOrdProdList!productline)
        rsOrdProdList.MoveNext
    Loop
    
    '*
    qsql = "SELECT pm00200.taxschid,tx00201.txdtlpct FROM pm00200,tx00201" & _
    " WHERE pm00200.vendorid='" + Left(cmbSupplier, 10) + "' AND " & _
    " tx00201.taxdtlid=pm00200.taxschid"
    Set rsbpvat = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsbpvat.EOF And rsbpvat.BOF Then
        txtTaxRate = Format(0, "#########0.00")
        MsgBox "Cannot find supplier's vat code", vbOKOnly, "Warning"
    Else
        txtTaxRate = Format(rsbpvat!txdtlpct, "##########0.00")
    End If
    '*
    
    cmbSupplier.Enabled = False
    
    qsql = "SELECT sizekey FROM bpucpend WHERE supplier='" + Left(cmbSupplier, 10) + "'"
    Set rspend = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rspend.BOF And rspend.EOF Then
        Exit Sub
    End If
    DelBPUCPend.Show vbModal
Else
    MsgBox "The deal number entered does not exist.", vbOKOnly, "Cannot find deal"
    cmbProd.Clear
    clearordergrid
End If

End Sub

Private Sub txtAdviceNote_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtInvoiceDate.SetFocus

End Sub

Private Sub txtAdviceNote_LostFocus()
txtAdviceNote = Trim(txtAdviceNote)
End Sub

Private Sub txtGrossValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
If cmbSupplier.Enabled Then
    cmbSupplier.SetFocus
Else
    txtSupplrInvoiceNo.SetFocus
End If

End Sub

Private Sub txtInvoiceDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtInvoiceDueDate.SetFocus

End Sub

Private Sub txtInvoiceDate_LostFocus()
Dim InvDuedate As Date

If Not IsDate(txtInvoiceDate) And Not txtInvoiceDate = "" Then
    Beep
    txtInvoiceDate.SetFocus
    Exit Sub
End If

txtTaxID = amendBPVATCode(rsSupplier!taxschid, CDate(txtInvoiceDate))
Call getTaxActIndx(txtTaxID)
txtTaxRate = gcurTXDTLPCT
   

If Not IsDate(txtInvoiceDueDate) And IsDate(txtInvoiceDate) Then
    Select Case Trim(txtPayTerms)
    Case "BOE60"
        txtInvoiceDueDate = DateAdd("d", 60, Format(txtInvoiceDate, gconstDDMMYYYY))
    Case "BOE75"
        txtInvoiceDueDate = DateAdd("d", 75, Format(txtInvoiceDate, gconstDDMMYYYY))
    Case "BOE90"
        txtInvoiceDueDate = DateAdd("d", 90, Format(txtInvoiceDate, gconstDDMMYYYY))
    Case "NETT30"
        txtInvoiceDueDate = DateAdd("d", 30, Format(txtInvoiceDate, gconstDDMMYYYY))
    Case "PBD"
        txtInvoiceDueDate = txtInvoiceDate
    Case "EOM_FOLLOWING", "EOM _FOLLOWING", "EOM FOLLOWING"
        InvDuedate = DateAdd("m", 1, txtInvoiceDate)
        Select Case Month(InvDuedate)
        Case 1, 3, 5, 7, 8, 10, 12
            ctmp = "31/" + Trim(Str(Month(InvDuedate))) + "/" + Trim(Str(Year(InvDuedate)))
        Case 4, 6, 9, 11
            ctmp = "30/" + Trim(Str(Month(InvDuedate))) + "/" + Trim(Str(Year(InvDuedate)))
        Case 2
            'MJB changed next bit of code as it wasn't handling leap years at all...
            '12/01/2000 - version 1.1.7
            If Year(InvDuedate) Mod 4 = 0 Then 'Leap Year so 29 February is last day
                ctmp = "29/" + Trim(Str(Month(InvDuedate))) + "/" + Trim(Str(Year(InvDuedate)))
            Else
                ctmp = "28/" + Trim(Str(Month(InvDuedate))) + "/" + Trim(Str(Year(InvDuedate)))
            End If
        Case Else
            ctmp = Now()
        End Select
        txtInvoiceDueDate = ctmp
    Case Else
        txtInvoiceDueDate = txtInvoiceDate
    End Select
End If
End Sub

Private Sub txtInvoiceDueDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
If cmbAddType.Enabled = True And cmbAddType.Visible = True Then
    cmbAddType.SetFocus
Else
    txtNetValue.SetFocus
End If

End Sub

Private Sub txtInvoiceDueDate_LostFocus()
If Not IsDate(txtInvoiceDueDate) And Not txtInvoiceDueDate = "" Then
    Beep
    txtInvoiceDueDate.SetFocus
End If
End Sub

Private Sub txtNetValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtTaxvalue.SetFocus

End Sub

Private Sub txtNetValue_LostFocus()
If Not IsNumeric(txtNetValue) And Not txtNetValue = "" Then
    Beep
    txtNetValue.SetFocus
End If
End Sub

Private Sub txtProdLine_Change()

End Sub

Private Sub txtSupplrInvoiceNo_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtSupplrInvoiceNo = UCase(txtSupplrInvoiceNo)
txtInvoiceDate.SetFocus

End Sub

Private Sub txtTaxValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtGrossValue.SetFocus

End Sub

Private Sub txtTaxValue_LostFocus()
If Not IsNumeric(txtTaxvalue) And Not txtTaxvalue = "" Then
    Beep
    txtTaxvalue.SetFocus
End If

End Sub

Sub clearordergrid()

grdOrder.Clear

End Sub

Sub PopulateOrderGrid()

grdOrder.Clear

Dim SQL As String, TotalRecords As Long, grdrow As Long

qsql = "SELECT dbo_bpucpend.ucamt AS u2,supplrinvno,ucdate,dbo_pidet.* FROM dbo_bpucpend,dbo_pidet WHERE dbo_bpucpend.supplier='" + Left(cmbSupplier, 10) & _
    "' AND dbo_pidet.intinvno=dbo_bpucpend.intinvno AND dbo_pidet.seqno=dbo_bpucpend.seqno AND " & _
    " dbo_bpucpend.branch='" + gstrBranchNumber + "'"
    
Set rsUnderchg = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsUnderchg.BOF And rsUnderchg.EOF Then
    MsgBox "No undercharges pending for this supplier", vbOKOnly, "No data"
    Exit Sub
End If
rsUnderchg.MoveLast
rsUnderchg.MoveFirst

grdOrder.AllowUserResizing = flexResizeColumns
grdOrder.Rows = rsUnderchg.RecordCount + 1
grdOrder.FixedRows = 1
grdOrder.Cols = 7
grdOrder.ColWidth(0) = 900
grdOrder.ColWidth(1) = 900
grdOrder.ColWidth(2) = 900
grdOrder.ColWidth(3) = 1200
grdOrder.ColWidth(4) = 1200
grdOrder.ColWidth(5) = 2500
grdOrder.ColWidth(6) = 1300

grdOrder.Row = 0
grdOrder.Text = "Order No"
grdOrder.Col = 1
grdOrder.Text = "Call Off"
grdOrder.Col = 2
grdOrder.Text = "Advice Note"
grdOrder.Col = 3
grdOrder.Text = "Supplr Inv"
grdOrder.Col = 4
grdOrder.Text = "Date Processed"
grdOrder.Col = 5
grdOrder.Text = "Description"
grdOrder.Col = 6
grdOrder.Text = "Amount"

grdrow = 0
Do While Not rsUnderchg.EOF
    grdrow = grdrow + 1
    grdOrder.Row = grdrow
    grdOrder.Col = 0
    grdOrder.CellAlignment = 1
    grdOrder.Text = Trim(rsUnderchg!Orderno)
    grdOrder.Col = 1
    grdOrder.CellAlignment = 1
    grdOrder.Text = Trim(Str(rsUnderchg!coff_no))
    grdOrder.Col = 2
    grdOrder.CellAlignment = 1
    grdOrder.Text = Trim(rsUnderchg!AdviceNote)
    grdOrder.Col = 3
    grdOrder.CellAlignment = 1
    grdOrder.Text = Trim(rsUnderchg!SupplrInvNo)
    grdOrder.Col = 4
    grdOrder.CellAlignment = 1
    grdOrder.Text = Format(rsUnderchg!UCDate, gconstDDMMYYYY)
    grdOrder.Col = 5
    grdOrder.CellAlignment = 1
    grdOrder.Text = Trim(rsUnderchg!Desc1)
    grdOrder.Col = 6
    grdOrder.CellAlignment = 1
    grdOrder.Text = Format(rsUnderchg!u2, "#########0.00")
    rsUnderchg.MoveNext
Loop

End Sub
Sub allok()

OK = True
If Trim(cmbSupplier) = "" Then
    MsgBox "Please identify supplier", vbOKOnly, "Required Data"
    cmbSupplier.SetFocus
    OK = False
    Exit Sub
End If

If Trim(txtSupplrInvoiceNo) = "" Then
    MsgBox "Please enter invoice no", vbOKOnly, "Required Data"
    txtSupplrInvoiceNo.SetFocus
    OK = False
    Exit Sub
End If

'If Trim(txtAdviceNote) = "" Then
'    MsgBox "Please enter advice note no", vbOKOnly, "Required Data"
'    OK = False
'    txtAdviceNote.SetFocus
'    Exit Sub
'End If

If Trim(txtInvoiceDate) = "" Or Not IsDate(txtInvoiceDate) Then
    MsgBox "Please enter invoice date", vbOKOnly, "Required Data"
    OK = False
    txtInvoiceDate.SetFocus
    Exit Sub
End If

If Trim(txtInvoiceDueDate) = "" Or Not IsDate(txtInvoiceDueDate) Then
    MsgBox "Please enter invoice due date", vbOKOnly, "Required Data"
    OK = False
    txtInvoiceDueDate.SetFocus
    Exit Sub
End If

'If Trim(cmbAddType) = "" Then
'    MsgBox "Please indicate the addendum type", vbOKOnly, "Required data"
'    OK = False
'    cmbAddType.SetFocus
'    Exit Sub
'End If

End Sub

Sub PopulateBPInvoiceGrid()

' This sub populates grdBPInvoice from records placed into tmp_pidet
' by BPaddInvSize save routine

qsql = "SELECT * FROM tmp_pidettmp"
Set rsBPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

If rsBPInv.BOF And rsBPInv.EOF Then Exit Sub

rsBPInv.MoveLast
rsBPInv.MoveFirst
    
grdBPInvoice.AllowUserResizing = flexResizeColumns
grdBPInvoice.Rows = rsBPInv.RecordCount + 1
grdBPInvoice.FixedRows = 1
grdBPInvoice.Cols = 11
grdBPInvoice.ColWidth(0) = 800
grdBPInvoice.ColWidth(1) = 2500
grdBPInvoice.ColWidth(2) = 600
grdBPInvoice.ColWidth(3) = 800
grdBPInvoice.ColWidth(4) = 700
grdBPInvoice.ColWidth(5) = 900
grdBPInvoice.ColWidth(6) = 900
grdBPInvoice.ColWidth(7) = 900
grdBPInvoice.ColWidth(8) = 900
grdBPInvoice.ColWidth(9) = 900
grdBPInvoice.ColWidth(10) = 900

grdBPInvoice.Row = 0
grdBPInvoice.Col = 0
grdBPInvoice.Text = "Advice"
grdBPInvoice.Col = 1
grdBPInvoice.Text = "Description"
grdBPInvoice.Col = 2
grdBPInvoice.Text = "Works"
grdBPInvoice.Col = 3
grdBPInvoice.Text = "Plot"
grdBPInvoice.Col = 4
grdBPInvoice.Text = "Qty"
grdBPInvoice.Col = 5
grdBPInvoice.Text = "Goods"
grdBPInvoice.Col = 6
grdBPInvoice.Text = "Crane"
grdBPInvoice.Col = 7
grdBPInvoice.Text = "Banding"
grdBPInvoice.Col = 8
grdBPInvoice.Text = "Haulage"
grdBPInvoice.Col = 9
grdBPInvoice.Text = "Total"
grdBPInvoice.Col = 10
grdBPInvoice.Text = "Theoretical Total"


Do While Not rsBPInv.EOF
    grdBPInvoice.Row = grdBPInvoice.Row + 1
    grdBPInvoice.Col = 0
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!AdviceNote
    grdBPInvoice.Col = 1
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!Desc1
    grdBPInvoice.Col = 2
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!works
    grdBPInvoice.Col = 3
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = IIf(IsNull(rsBPInv!Plot), "", rsBPInv!Plot)
    grdBPInvoice.Col = 4
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Trim(Str(rsBPInv!qty))
    grdBPInvoice.Col = 5
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Format(rsBPInv!Goodslinevalgbp, "#########0.00")
    grdBPInvoice.Col = 6
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Format(rsBPInv!cranelinevalgbp, "########0.00")
    grdBPInvoice.Col = 7
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Format(rsBPInv!bandlinevalgbp, "########0.00")
    grdBPInvoice.Col = 8
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Format(rsBPInv!haullinevalgbp, "########0.00")
    grdBPInvoice.Col = 9
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Format(rsBPInv!Goodslinevalgbp + rsBPInv!cranelinevalgbp + rsBPInv!bandlinevalgbp + rsBPInv!haullinevalgbp, "########0.00")
    grdBPInvoice.Col = 10
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Format(rsBPInv!BPTheoLineValGBP, "########0.00")
    rsBPInv.MoveNext
Loop

RecalcTotals

End Sub

Sub RecalcTotals()

txtBPNet = Format(0, "##########0.00")
txtBPTax = Format(0, "########0.00")
txtBPGross = Format(0, "########0.00")
For x = 1 To grdBPInvoice.Rows - 1
    grdBPInvoice.Row = x
    grdBPInvoice.Col = 9
    txtBPNet = txtBPNet + CCur(grdBPInvoice.Text)
    txtBPNet = Format(txtBPNet, "##########0.00")
    txtBPTax = Format(txtBPNet * (txtTaxRate / 100), "##########0.00")
    txtBPGross = Format(Val(txtBPNet) + Val(txtBPTax), "##########0.00")
Next x

If BPAddSvcInvMain.Visible = True Then
    txtSupplrInvoiceNo.SetFocus
End If

End Sub

Sub CreateUCPend()
'Get and increment next undercharge number
 qsql = "SELECT numval from dbo_sysnos WHERE numcode='BPUC'"
 Set rsdd4 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
 If rsdd4.BOF And rsdd4.EOF Then
     MsgBox "Cannot fin SYSNOS record for 'BPUC', cannot create undercharges", vbOKOnly, "Setup Problem"
     Exit Sub
 End If
 TSQL = "UPDATE dbo_sysnos SET numval=" + Str(rsdd4!numval + 1) + " WHERE " & _
     "numcode='BPUC'"
 dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
 
 cDealstr = Trim(rsBPInv!Orderno) + "/" + Trim(rsBPInv!AdviceNote)
 
 TSQL = "INSERT INTO dbo_BPUCPend (UcNo,Branch,IntInvNo,Supplier,SupplrInvNo,AdviceNote," & _
 "OrderNo,Line,Rev,coff_no,Coff_Suffix,Seqno,UCDate,UCAmt,CreatdDt,CreatdBy,ModifDt,ModifBy) VALUES (" & _
 "'UC" + Trim(Str(rsdd4!numval)) + "'," & _
 "'" + gstrBranchNumber + "'," & _
 "'" + rsBPInv!IntInvNo + "'," & _
 "'" + Left(cmbSupplier, 10) + "'," & _
 "'" + Trim(txtSupplrInvoiceNo) + "'," & _
 "'" + Trim(rsBPInv!AdviceNote) + "'," & _
 "'" + Trim(rsBPInv!Orderno) + "'," & _
 Trim(Str(rsBPInv!Line)) + "," & _
 "'" + Trim(rsBPInv!Rev) + "'," & _
 Str(rsBPInv!coff_no) + "," & _
 Trim(Str(rsBPInv!Coff_suffix)) + "," & _
 Trim(Str(rsBPInv!seqno)) + "," & _
 "'" + Format(Now(), gconstDDMMYYYY) + "'," & _
 Str(rsBPInv!UcAmt) + "," & _
 "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "')"
 dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
 
 'Create trnlogbp record
 ' set gintSalesSplit (% to salesperson1)
 Call setSalesSplit(Trim(rsBPInv!Orderno))
 
 
 TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsBPInv!Orderno) + "'"
 dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
     
 TSQL = "INSERT INTO dbo_trnlogbp (Supplierinvoiceno,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote,OrderNo,Line" & _
 ",Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,CustomerCodeAmended," & _
 "SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
 ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
 "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer" & _
 ",Qty,BPTheoLineValGBP,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR," & _
 "CraneLinevalGBP,CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevaGBP," & _
 "BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID," & _
 "HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3," & _
 "TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType,DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy) VALUES (" & _
 "'" + Trim(txtSupplrInvoiceNo) + "',"
 TSQL = TSQL + "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + ",'" + gstrBranchNumber + "'," & _
 "'" + rsBPInv!OrderType + "'," & _
 "'UC" + Trim(Str(rsdd4!numval)) + "'," & _
 "'" + cDealstr + "'," & _
 "'" + rsBPInv!AdviceNote + "'," & _
 "'" + rsBPInv!Orderno + "'," & _
 Str(rsBPInv!Line) + "," & _
 "'" + rsBPInv!Rev + "'," & _
 Str(rsBPInv!coff_no) + "," & _
 Str(rsBPInv!Coff_suffix) + "," & _
 Str(rsBPInv!seqno) + "," & _
 "2," & _
 "'" + rsBPInv!customer + "','" + rsBPInv!customer + "'," & _
 "'" + rsBPInv!Supplier + "','" + rsBPInv!Supplier + "'," & _
 "'" + rsBPInv!works + "'," & _
 Str(rsBPInv!TMBRickYard) + "," & _
 "'" + IIf(IsNull(rsBPInv!prodcode), "", rsBPInv!prodcode) + "'," & _
 "'" + IIf(IsNull(rsBPInv!sizeshape), "", rsBPInv!sizeshape) + "',"
 TSQL = TSQL + "'" + IIf(IsNull(rsBPInv!analysiscode), "", rsBPInv!analysiscode) + "'," & _
 """" + IIf(IsNull(rsBPInv!Desc1), "", rsBPInv!Desc1) + """" + "," & _
 "'" + IIf(IsNull(rsBPInv!Desc2), "", rsBPInv!Desc2) + "'," & _
 "'" + IIf(IsNull(rsBPInv!Desc3), "", rsBPInv!Desc3) + "'," & _
 Str(rsBPInv!UcAmt) + "," + Str(rsBPInv!UcAmt) + ",0," & _
 "0,0,0,0,0,0,0,0,0," & _
 "'l/sum','l/sum',1," & _
 "0," & _
 Str(rsBPInv!UcAmt) + "," + Str(rsBPInv!UcAmt) + ",0," & _
 "0,0,0,0,0,0,0,0,0," & _
 "0,'" + rsBPInv!DorE + "'," & _
 "'" + IIf(IsNull(rsBPInv!Plot), "", rsBPInv!Plot) + "'," & _
 "'" + IIf(IsNull(rsBPInv!LiftStage), "", rsBPInv!LiftStage) + "'," & _
 "'" + IIf(IsNull(rsBPInv!BuyersOrder), "", rsBPInv!BuyersOrder) + "'," & _
 "'" + IIf(IsNull(rsBPInv!Salesperson1), "", rsBPInv!Salesperson1) + "'," & _
 "'" + IIf(IsNull(rsBPInv!Salesperson2), "", rsBPInv!Salesperson2) + "'," & _
 "'" + IIf(IsNull(rsBPInv!Salesperson3), "", rsBPInv!Salesperson3) + "'," & _
 "'" + IIf(IsNull(rsBPInv!TMSpecifier), "", rsBPInv!TMSpecifier) + " ',"
 TSQL = TSQL + "0," & _
 "'" + IIf(IsNull(rsBPInv!shipmthd), "", rsBPInv!shipmthd) + "'," & _
 "'" + IIf(IsNull(rsBPInv!OriginCountry), "", rsBPInv!OriginCountry) + "'," & _
 "'" + IIf(IsNull(rsBPInv!VehicleType), "", rsBPInv!VehicleType) + "'," & _
 "'','" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "')"
 
 dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub
