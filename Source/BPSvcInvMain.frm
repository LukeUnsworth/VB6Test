VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPSvcInvMain 
   Caption         =   "Enter Haulier Invoice"
   ClientHeight    =   7605
   ClientLeft      =   360
   ClientTop       =   870
   ClientWidth     =   12795
   Icon            =   "BPSvcInvMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7605
   ScaleWidth      =   12795
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtBPCurncyID 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   6240
      TabIndex        =   35
      TabStop         =   0   'False
      Top             =   120
      Width           =   735
   End
   Begin VB.TextBox txtPayTerms 
      Height          =   285
      Left            =   3180
      TabIndex        =   34
      Text            =   "Text1"
      Top             =   6720
      Visible         =   0   'False
      Width           =   915
   End
   Begin VB.TextBox txtOrderPrefix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   33
      Text            =   "Text1"
      Top             =   3840
      Width           =   495
   End
   Begin VB.TextBox txtTheoNet 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   6960
      Width           =   1095
   End
   Begin VB.ComboBox cmbTaxes 
      Height          =   315
      Left            =   4080
      Style           =   2  'Dropdown List
      TabIndex        =   30
      Top             =   480
      Width           =   2055
   End
   Begin VB.CommandButton btndel 
      Cancel          =   -1  'True
      Caption         =   "&Delete last item"
      Height          =   375
      Left            =   9480
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox txtDealno 
      Height          =   285
      Left            =   1740
      TabIndex        =   8
      Top             =   3840
      Width           =   1215
   End
   Begin VB.TextBox txtBPNet 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   6600
      Width           =   1095
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save Invoice"
      Height          =   495
      Left            =   8880
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   7080
      Width           =   2055
   End
   Begin VB.TextBox txtTaxRate 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   6240
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   480
      Width           =   735
   End
   Begin VB.TextBox txtBPTax 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   7320
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   6600
      Width           =   1095
   End
   Begin VB.TextBox txtBPGross 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   9480
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   6600
      Width           =   1455
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4935
   End
   Begin VB.TextBox txtSupplrInvoiceNo 
      Height          =   285
      Left            =   1980
      MaxLength       =   10
      TabIndex        =   1
      Top             =   480
      Width           =   1815
   End
   Begin VB.CommandButton btncancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10200
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   240
      Width           =   855
   End
   Begin VB.TextBox txtNetvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   2880
      TabIndex        =   4
      Top             =   960
      Width           =   2055
   End
   Begin VB.TextBox txtTaxvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5880
      TabIndex        =   5
      Top             =   960
      Width           =   2055
   End
   Begin VB.TextBox txtGrossvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   9000
      TabIndex        =   7
      Top             =   960
      Width           =   1935
   End
   Begin MSMask.MaskEdBox txtInvoiceDate 
      Height          =   255
      Left            =   8760
      TabIndex        =   2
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
      Left            =   8760
      TabIndex        =   3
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
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   1320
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
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   4320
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
   Begin VB.Label Label10 
      Caption         =   "Theoretical Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   32
      Top             =   6960
      Width           =   1695
   End
   Begin VB.Label Label9 
      Caption         =   "Order Number"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   3840
      Width           =   1215
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   11040
      Y1              =   3720
      Y2              =   3720
   End
   Begin VB.Label Label15 
      Caption         =   "Total Goods"
      Height          =   255
      Left            =   480
      TabIndex        =   27
      Top             =   6600
      Width           =   1695
   End
   Begin VB.Label Label14 
      Caption         =   "Tax Rate"
      Height          =   255
      Left            =   4920
      TabIndex        =   26
      Top             =   6600
      Width           =   735
   End
   Begin VB.Label Label12 
      Caption         =   "Total VAT"
      Height          =   255
      Left            =   6480
      TabIndex        =   25
      Top             =   6600
      Width           =   1695
   End
   Begin VB.Label Label13 
      Caption         =   "Total Gross"
      Height          =   255
      Left            =   8520
      TabIndex        =   24
      Top             =   6600
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Haulier"
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Haulier's Invoice No."
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   480
      Width           =   1695
   End
   Begin VB.Label Label3 
      Caption         =   "Invoice Date"
      Height          =   255
      Left            =   7560
      TabIndex        =   14
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Due Date"
      Height          =   255
      Left            =   7560
      TabIndex        =   13
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Haulier's Invoice Values:"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   960
      Width           =   2055
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label6 
      Caption         =   "Nett"
      Height          =   255
      Left            =   2280
      TabIndex        =   11
      Top             =   960
      Width           =   735
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   255
      Left            =   5400
      TabIndex        =   10
      Top             =   960
      Width           =   735
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   255
      Left            =   8400
      TabIndex        =   9
      Top             =   960
      Width           =   735
   End
End
Attribute VB_Name = "BPSvcInvMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload BPSvcInvMain
End Sub



Private Sub btndel_Click()
If rsBPInv.EOF And rsBPInv.BOF Then
    MsgBox "Nothing to delete", vbOKOnly, "No data"
    Exit Sub
End If

rsBPInv.MoveLast
rsBPInv.Delete
grdBPInvoice.Clear
grdBPInvoice.Rows = 1
PopulateBPInvoiceGrid
RecalcTotals

End Sub

Private Sub btnsave_Click()
Dim OrderList As String, frozen As Integer, cDealstr As String
Dim wrkInvoiceUnderchargeGBP As Currency    ' undercharge in GBP, positive if undercharge
Dim wrkLineUnderchargeGBP As Currency

frozen = 0
OrderList = ""

' check haulier code

If IsNull(cmbSupplier) Or Trim(cmbSupplier) = "" Then
    MsgBox "Please identify the supplier", vbOKOnly, "Required data"
    cmbSupplier.SetFocus
    Exit Sub
End If
Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then
    MsgBox cmbSupplier, , "Cannot find supplier"
    Exit Sub
End If

    
If IsNull(txtSupplrInvoiceNo) Or Trim(txtSupplrInvoiceNo) = "" Then
    MsgBox "Please enter the supplier's invoice number", vbOKOnly, "Required data"
    txtSupplrInvoiceNo.SetFocus
    Exit Sub
End If
    
If IsNull(txtInvoiceDate) Or Trim(txtInvoiceDate) = "" Then
    MsgBox "Please enter the supplier's invoice date", vbOKOnly, "Required data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If
    
If Not IsDate(txtInvoiceDate) Then
    MsgBox "The invoice date is not a valid date", vbOKOnly, "Bad data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If
    
CreateUCPend = False
    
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
    MsgBox "The supplier's net plus tax values do not equal the gross value entered. The transaction cannot be saved like this.", vbOKOnly, "Bad Data"
    Exit Sub
End If

If rsBPInv.BOF And rsBPInv.EOF Then
    MsgBox "Cannot save with no lines", vbOKOnly, "Required data"
    Exit Sub
End If

If txtNetValue - txtBPNet <> 0 Then
    MsgBox "Total goods must equal supplier's invoice nett value", vbOKOnly, "Cannot save"
    Exit Sub
End If

gdtmTaxDate = CDate(Format(txtInvoiceDate, gconstDDMMYYYY))
SpecialBPNote = "BP Invoice Date:" & Format(gdtmTaxDate, gconstDDMMYYYY)

If gdtmTaxDate > PLEndDate Then
        MsgBox "The invoice date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
        Exit Sub
End If
    
If gdtmTaxDate < PLStartDate Then
        If MsgBox("This old invoice date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
            gdtmTaxDate = PLStartDate
        Else
            Exit Sub
        End If
End If

' check VAT code is valid
If Not VATCodeIsValid(cmbTaxes, "PM") Then
    MsgBox cmbTaxes, , "Invalid VAT Code"
    Exit Sub
End If

' check selected VAT rate matches values on supplier invoice
If Not VATRateIsReasonable(CCur(txtNetValue), CCur(txtTaxvalue), CCur(txtTaxRate)) Then
    MsgBox "Save aborted", , "VAT rate looks wrong"
    Exit Sub
End If

' Check that SupplrInvoiceNo is now unique accross the ledger
txtSupplrInvoiceNo = UCase(txtSupplrInvoiceNo)
Call getPMMstrCNTRLNUM(txtSupplrInvoiceNo)
If OK Then
    MsgBox "The supplier's invoice number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If


' Work out what needs doing

wrkInvoiceUnderchargeGBP = (txtTheoNet - txtBPNet) / gcurXCHGRATE

If Not bpOverChg = True Then
    Select Case wrkInvoiceUnderchargeGBP 'CCur(txtTheoNet) - CCur(txtBPNet)
    
    Case Is > 10  'Undercharge
        If Trim(txtBPCurncyID) = gconstGBP Then
            Response = MsgBox("Undercharge= " + Format(wrkInvoiceUnderchargeGBP, "#########0.00") + " - Do you wish to raise a dummy BP for this amount?", vbYesNoCancel, "BP Invoice Undercharge")
        Else
            Response = MsgBox("Undercharge = " & Format(txtTheoNet - txtBPNet, "#,###") & Trim(txtBPCurncyID) & ",  " + Format(wrkInvoiceUnderchargeGBP, "#########0.00") + "GBP - Do you wish to raise a dummy BP for this amount?", vbYesNoCancel, "BP Invoice Undercharge")
        End If
        If Response = vbCancel Then Exit Sub
        If Response = vbYes Then
            SaveBPInvoice = True
            DeleteSPPend = True
            SpecialBPNote = "Ucharge expected " & Format(wrkInvoiceUnderchargeGBP, "#########0.00")
            ProcessDebitNote = False
            CreateUCPend = True
            frozen = 1
        Else
            SaveBPInvoice = True
            DeleteSPPend = True
            SpecialBPNote = "Undercharge OK"
            ProcessDebitNote = False
            CreateUCPend = False
        End If
    Case Is < -10   'Overcharge
        Response = MsgBox("This is an overcharge, are you raising a debit note?", vbYesNoCancel, "BP Invoice Overcharge")
        If Response = vbCancel Then Exit Sub
        If Response = vbYes Then
            SaveBPInvoice = True
            DeleteSPPend = True
            CreateUCPend = False
            ProcessDebitNote = True
            ovcNet = Format(CCur(txtBPNet) - CCur(txtTheoNet), "#########0.00")
            ovcTax = Format(CCur(ovcNet) * (txtTaxRate / 100), "#########0.00")
            ovcGross = Format(CCur(ovcTax) + CCur(ovcNet), "#########0.00")
            frozen = 1
        Else
            If MsgBox("Are you sure, this will decrease deal margin?", vbYesNo, "Confirm Overcharge Acceptance") = vbYes Then
                SaveBPInvoice = True
                DeleteSPPend = True
                SpecialBPNote = "Overcharge OK"
                ProcessDebitNote = False
                bpOverChg = True
                CreateUCPend = False
                ovcNet = Format(CCur(txtBPNet) - CCur(txtTheoNet), "#########0.00")
                ovcTax = Format(CCur(ovcNet) * (txtTaxRate / 100), "#########0.00")
                ovcGross = Format(CCur(ovcTax) + CCur(ovcNet), "#########0.00")
            Else
                Exit Sub
            End If
        End If
    Case Else  'Fine
        SaveBPInvoice = True
        DeleteSPPend = True
        ProcessDebitNote = False
        CreateUCPend = False
    End Select
Else
    SaveBPInvoice = True
    DeleteSPPend = True
    SpecialBPNote = "Overcharge OK"
    ProcessDebitNote = False
    CreateUCPend = False
End If

' Process actions required using flags set above

BPInvTrap = False
BPIntInvno = gstrInternalBPInvoiceno
txtSupplrInvoiceNo.MaxLength = 20
txtSupplrInvoiceNo = Trim(txtSupplrInvoiceNo) + Left(cmbSupplier, 5)

btnsave.Enabled = False
If SaveBPInvoice = True And BPInvTrap = False Then
    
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
    
    rsBPInv.MoveFirst
    cDealstr = Left(cDealstr, (19 - Len(Trim(rsBPInv!AdviceNote))))
    cDealstr = cDealstr + "/" + Trim(rsBPInv!AdviceNote)
    
    ' Check if DynDocNo or Voucher No has already been used
    cDealstr = CheckDynDocNo(cDealstr)
    tmpSuppInvNo = MakePMVoucherUnique(Trim(txtSupplrInvoiceNo.Text))
    If tmpSuppInvNo <> "" Then
        txtSupplrInvoiceNo.Text = tmpSuppInvNo
    Else
        MsgBox "Sorry, the Supplier's Invoice Number is NOT unique in Dynamics and I am unable to change it automatically!", vbOKOnly, "Voucher Number Integrity"
        Exit Sub
    End If
    
    If CreateUCPend = True Or ProcessDebitNote = True Then
        frozen = 1
    End If
    
    TSQL = "INSERT INTO dbo_piheadtmp (IntInvNo,SupplrInvNo,InvoiceDate," & _
    "InvoiceDueDate,Supplier,Branch,NetValue,TaxValue,GrossValue,BPCurncyID," & _
    "TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,DynDocNo,DynNote,TrxType,Frozen,BPexchRate,BPexchDate,BPexchTime,BPRateType,BPRateID) VALUES (" & _
    "'" + Trim(gstrInternalBPInvoiceno) + "'," & _
    "'" + Trim(txtSupplrInvoiceNo) + "'," & _
    "'" + Format(gdtmTaxDate, gconstDDMMYYYY) + "'," & _
    "'" + Format(txtInvoiceDueDate, gconstDDMMYYYY) + "'," & _
    "'" + Left(cmbSupplier, 10) + "'," & _
    "'" + gstrBranchNumber + "'," & _
    Str(txtNetValue) + "," & _
    Str(txtTaxvalue) + "," & _
    Str(txtGrossValue) + "," & _
    "'" & txtBPCurncyID & "'," & _
    "'" + Trim(cmbTaxes) + "'," & _
    Str(txtTaxRate) + "," & _
    "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    "'" + cDealstr + "'," & _
    "'" + SpecialBPNote + "',1," + Str(frozen) + ","
    If txtBPCurncyID <> gconstGBP Then
        TSQL = TSQL & Str(gcurXCHGRATE) + ","
        TSQL = TSQL & "'" + Str(gdtmEXCHDATE) + "',"
        TSQL = TSQL & "'" + Str(gdtmTIME1) + "',"
        TSQL = TSQL & "'" + gstrExRateType + "',"
        TSQL = TSQL & "'" + Trim(gstrEXGTBLID) + "')"
    Else
        TSQL = TSQL & "0,"
        TSQL = TSQL & "'01/01/1900',"
        TSQL = TSQL & "'01/01/1900',"
        TSQL = TSQL & "'',"
        TSQL = TSQL & "'')"
    End If
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' create the record in dbo_pidettmp
    
    TSQL = "INSERT INTO dbo_pidettmp SELECT * FROM tmp_pidettmp"
    dbTMP.Execute TSQL, dbSeeChanges
    
    ' 26/11/2010 Delete from sidetpendhaul, siheadpendhaul is empty
    
    'TMBInvCmd.CommandText = "DELETE FROM sidetpendhaul WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'"
    'TMBInvCmd.Execute
    
    TMBInvConnection.Execute ("DELETE FROM sidetpendhaul WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'")
    
    
    
End If
    
If CreateUCPend = True And BPInvTrap = False Then
    rsBPInv.MoveFirst
    Do While Not rsBPInv.EOF
    
        If CCur(rsBPInv!UcAmt) > 10 Then
        
        'Get and increment next undercharge number
        Call getSysNos("BPUC")
        Call incrementSysNos("BPUC")
        
                
        TSQL = "INSERT INTO dbo_BPUCPend (UcNo,Branch,IntInvNo,Supplier,SupplrInvNo,AdviceNote," & _
        "OrderNo,Line,Rev,coff_no,Coff_Suffix,Seqno,UCDate,UCAmt,CreatdDt,CreatdBy,ModifDt,ModifBy) VALUES (" & _
        "'UC" + Trim(Str(rsSysNos!numval)) + "'," & _
        "'" + gstrBranchNumber + "'," & _
        "'" + rsBPInv!IntInvNo + "'," & _
        "'" + Left(cmbSupplier, 10) + "'," & _
        "'" + Trim(txtSupplrInvoiceNo) + "'," & _
        "'" + Trim(rsBPInv!AdviceNote) + "'," & _
        "'" + Trim(rsBPInv!Orderno) + "'," & _
        Trim(Str(rsBPInv!Line)) + "," & _
        "'" + Trim(rsBPInv!Rev) + "'," & _
        "'" + Trim(Str(rsBPInv!coff_no)) + "'," & _
        Trim(Str(rsBPInv!COFF_Suffix)) + "," & _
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
        
        TSQL = "INSERT INTO dbo_trnlogbp (SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote,OrderNo,Line" & _
        ",Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,CustomerCodeAmended," & _
        "SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
        ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
        "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer" & _
        ",Qty,BPTheoLineValGBP,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR," & _
        "CraneLinevalGBP,CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevaGBP," & _
        "BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID," & _
        "HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3," & _
        "TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType,DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy) VALUES ("
        TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + ",'" + gstrBranchNumber + "'," & _
        "'" + rsBPInv!OrderType + "'," & _
        "'UC" + Trim(Str(rsSysNos!numval)) + "'," & _
        "'" + cDealstr + "'," & _
        "'" + rsBPInv!AdviceNote + "'," & _
        "'" + rsBPInv!Orderno + "'," & _
        Str(rsBPInv!Line) + "," & _
        "'" + rsBPInv!Rev + "'," & _
        Str(rsBPInv!coff_no) + "," & _
        Str(rsBPInv!COFF_Suffix) + "," & _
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
            
        End If
        rsBPInv.MoveNext
    Loop
End If

UCFailed:

If ProcessDebitNote = True And BPInvTrap = False Then
    DebitFromSvc = True
    bpDebitScreenCalled = False
    BPDBCalled = False
    rsBPInv.MoveFirst
    BPDebitMain.Show vbModal
End If

prog_end:

If MsgBox("Add another Haulier Invoice?", vbYesNo, "Continue?") = vbYes Then
    RestartForm
    cmbSupplier.SetFocus
Else
    Unload BPSvcInvMain
End If
    
End Sub



Private Sub cmbSupplier_Click()

If Trim(cmbSupplier = "") Then Exit Sub

' 28/11/2008 VAT code cannot be set until Delivery date is known so just get the supplier
' record. VAT code is set in txtAdviceNote


Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then
    MsgBox Left(cmbSupplier, 10), , "Cant find supplier"
End If
'txtPayTerms = Trim(rsSupplier!PYMTRMID)


'If Not BPCalledFromSP Then
      txtBPCurncyID = Trim(rsSupplier!CurncyID)
      If Trim(rsSupplier!CurncyID) = gconstGBP Then
      
        txtBPCurncyID.Enabled = False
        txtBPCurncyID.Locked = True
      Else
        MsgBox txtBPCurncyID, , "Please make sure that the currency box is correct"
        txtBPCurncyID.Enabled = True
        txtBPCurncyID.Locked = False
        'txtSupplrInvoiceNo.SetFocus
      End If

txtSupplrInvoiceNo.SetFocus


End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtSupplrInvoiceNo.SetFocus

End Sub

Private Sub cmbSupplier_LostFocus()
If cmbSupplier.ListIndex = -1 Then Exit Sub

Call getSupplier(cmbSupplier)
txtPayTerms = Trim(rsSupplier!PYMTRMID)

End Sub

Private Sub cmbTaxes_Click()


Call getTaxActIndx(cmbTaxes)
txtTaxRate = gcurTXDTLPCT

' tax rate may have changed so recalculate totals
RecalcTotals

End Sub

Private Sub Form_Load()

bp_drawn = False

txtOrderPrefix = gstrBranchLetters
'qsql = "SELECT tmbranchletters FROM dbo_branchNEW WHERE branchcd='" + gstrBranchNumber + "'"
'Set rsb = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'If Not (rsb.BOF And rsb.EOF) Then
'txtOrderPrefix = Trim(rsb!tmbranchletters)
'Else
'    txtOrderPrefix = ""
'End If

' 11/08/10 populate cmbtaxes with all tax codes

For i = 1 To UBound(garrTaxCodes)
    If Trim(garrTaxCodes(i)) = "UKOUTPUT17.5" Then GoTo next_code ' replaced by UKOUTPUT17.5%
    If garrTXDTLTYP(i) <> 2 Then GoTo next_code
    cmbTaxes.AddItem Trim(garrTaxCodes(i))
    ' store the index for this tax rate so we can find the rate and actindex later
    cmbTaxes.ItemData(cmbTaxes.NewIndex) = i
next_code:
  
Next i


' populate suppliers
If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        Select Case Trim(rsAllSuppliers!vndclsid)
        Case "TRADE H", "TRADE B", "TRADE C"
            cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        End Select
        rsAllSuppliers.MoveNext
    Loop
End If

' get next internal invoice number and reset all screen fields
Call RestartForm

bp_drawn = True

End Sub


Sub RestartForm()

TSQL = "DELETE * FROM tmp_pidettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

qsql = "SELECT * FROM tmp_pidettmp"
Set rsBPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

' internal invoice number must be set here so that BPSvcInvDEt can use when called
' set next internal invoice number
Call getSysNos("TMPBPIV")
Call incrementSysNos("TMPBPIV")
gstrInternalBPInvoiceno = Trim(gstrBranchNumber) & Trim(Str(rsSysNos!numval))

grdOrder.Cols = 14
grdOrder.Rows = 2
grdOrder.FixedCols = 0
grdOrder.FixedRows = 1
grdOrder.AllowUserResizing = flexResizeColumns
grdOrder.Rows = 1
grdOrder.SelectionMode = flexSelectionByRow
grdOrder.ColWidth(0) = 1000
grdOrder.ColWidth(1) = 1000
grdOrder.ColWidth(2) = 1000
grdOrder.ColWidth(3) = 800
grdOrder.ColWidth(4) = 3000
grdOrder.ColWidth(5) = 1000
grdOrder.ColWidth(6) = 750
grdOrder.ColWidth(7) = 1200
grdOrder.ColWidth(8) = 900
grdOrder.ColWidth(9) = 0
grdOrder.ColWidth(10) = 0
grdOrder.ColWidth(11) = 0
grdOrder.ColWidth(12) = 0
grdOrder.ColWidth(13) = 1000
grdOrder.Row = 0
grdOrder.Col = 0
grdOrder.Text = "Order No"
grdOrder.Col = 1
grdOrder.Text = "Advice Note"
grdOrder.Col = 2
grdOrder.Text = "SP Invoice No"
grdOrder.Col = 3
grdOrder.Text = "Call Off"
grdOrder.Col = 4
grdOrder.Text = "Description"
grdOrder.Col = 5
grdOrder.Text = "Works"
grdOrder.Col = 6
grdOrder.Text = "Plot"
grdOrder.Col = 7
grdOrder.Text = "Haulage Undiscounted"
grdOrder.Col = 8
grdOrder.Text = "Per"
grdOrder.Col = 13
grdOrder.Text = "Delivered"


' set all screen fields blank

cmbSupplier.Enabled = True
cmbSupplier.ListIndex = -1
txtSupplrInvoiceNo = ""
txtSupplrInvoiceNo.MaxLength = 10
txtAdviceNote = gconstEmptyString
txtInvoiceDate = gconstEmptyString
txtInvoiceDueDate = gconstEmptyString
txtNetValue = gconstEmptyString
txtTaxvalue = gconstEmptyString
txtGrossValue = gconstEmptyString

txtdealno = gconstEmptyString

grdBPInvoice.Clear
grdOrder.Clear

txtBPNet = gconstEmptyString
txtTheoNet = gconstEmptyString
txtTaxRate = gconstEmptyString
txtBPTax = gconstEmptyString
txtBPGross = gconstEmptyString
' cmbTaxes.listindex = -1

' enable save button
btnsave.Enabled = True
cmbSupplier.Locked = False

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rspend = Nothing
Set rsdd4 = Nothing
Set rsbpvat = Nothing
Set rst = Nothing
Set rsivno = Nothing
Set rsspl = Nothing
Set rsBPInv = Nothing
Set rsSiDet = Nothing
Set rsSopRevision = Nothing

End Sub

Private Sub grdOrder_DblClick()

Dim FindTMInvoiceNo As String, FindSeqno As Long
Dim FindOrderno As String, FindLine As Long, FindRev As String

grdOrder.Col = 0
FindOrderno = Trim(grdOrder.Text)
grdOrder.Col = 12
FindLine = Val(grdOrder.Text)
grdOrder.Col = 11
FindRev = Trim(grdOrder.Text)
grdOrder.Col = 9
FindTMInvoiceNo = Trim(grdOrder.Text)
grdOrder.Col = 10
FindSeqno = Val(grdOrder.Text)

qsql = "SELECT * FROM dbo_sidetpendhaul WHERE tminvoiceno='" + FindTMInvoiceNo + "' AND " & _
    "seqno=" + Str(FindSeqno) + " AND line=" + Str(FindLine)
Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiDet.EOF And rsSiDet.BOF Then Exit Sub

gstrInternalSPInvoiceno = rsSiDet!TMInvoiceNo
    
If Trim(rsSiDet!Supplier) <> Left(cmbSupplier, 10) Then
    MsgBox "Selected row has '" + Trim(rsSiDet!Supplier) + "' as the suggested supplier", vbOKOnly, "Warning"
End If
    
qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + FindOrderno + "' AND " & _
    "line=" + Str(FindLine) + " AND rev='" + FindRev + "' AND comment_no=0 AND Inactive = 0"
Set rsSopRevision = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopRevision.BOF And rsSopRevision.EOF Then
    qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + FindOrderno + "' AND " & _
        "line=" + Str(FindLine) + " AND comment_no=0"
    Set rsSopRevision = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSopRevision.BOF And rsSopRevision.EOF Then Exit Sub
End If

allok
If OK = False Then Exit Sub

cmbSupplier.Enabled = False

BPSvcInvDet.Show vbModal
PopulateBPInvoiceGrid

End Sub

Private Sub txtDealno_GotFocus()
txtdealno.Tag = txtdealno
End Sub

Private Sub txtDealno_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If cmbSupplier.Enabled Then
    cmbSupplier.SetFocus
Else
    txtSupplrInvoiceNo.SetFocus
End If
End Sub

Private Sub txtDealno_LostFocus()

' haulier cannot now be changed
cmbSupplier.Locked = True

If txtdealno.Tag = txtdealno Then Exit Sub


If Not IsDate(txtInvoiceDate) Then
    MsgBox "Please enter the invoice date first", vbOKOnly, "Required Data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If

txtdealno = UCase(txtdealno)
If Trim(txtdealno) = "" Then
    clearordergrid
    Exit Sub
End If

qsql = "SELECT intinvno FROM dbo_pidet WHERE supplier='" + Left(cmbSupplier, 10) + "' AND " & _
    "orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "'"
Set rs3 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rs3.BOF And rs3.EOF) Then
    MsgBox "This supplier has already sent an invoice for this order number", vbOKOnly, "Warning"
End If

qsql = "SELECT intinvno FROM dbo_pidettmp WHERE supplier='" + Left(cmbSupplier, 10) + "' AND " & _
    "orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "'"
Set rs3 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rs3.BOF And rs3.EOF) Then
    MsgBox "This supplier has already sent an invoice for this order number", vbOKOnly, "Warning"
End If

Call getOrderHeader(Trim(txtOrderPrefix) & Trim(txtdealno))

'***********************************************************************
' Currently override rate type setting on supplier record with AVERAGE
' which is the only rate that we are using

gstrExRateType = gconstAVERAGE
    
'***********************************************************************

If Trim(txtBPCurncyID) <> gconstGBP Then
    ' BP invoice in a foreign currency
    
    ' if BP and SP are in same currency then assume floating currency and use current rate
    ' if BP and SP are different then we have bought ahead so use conversion rate from order
    
    If Trim(rsSopHeadeR!HaulCurnCyID) = Trim(rsSopHeadeR!spCurncyID) Then
        ' find the exchange rate that applied on invoice date
        Call getExchRate(txtBPCurncyID, gstrExRateType, CDate(txtInvoiceDate))
        If Not OK Then
            MsgBox "Cant find " & Trim(gstrExRateType) & " exchange rate for " & txtInvoiceDate, , "Cant save BP Invoice in " & txtBPCurncyID
            Exit Sub
        End If
        gcurXCHGRATE = rsExchRate!xchgrate
        gdtmEXCHDATE = rsExchRate!exchdate
        gdtmTIME1 = rsExchRate!TIME1
        gstrEXGTBLID = rsExchRate!exgtblid
    Else
        ' use exchange rate from the order header
        
        gcurXCHGRATE = rsSopHeadeR!HaulCurnCyID
        gdtmEXCHDATE = gconst1900
        gdtmTIME1 = gconst1900
        Select Case Trim(gstrExRateType)
        Case gconstBUY
            gstrEXGTBLID = Trim(txtBPCurncyID) & "-BUY"
        Case gconstSELL
            gstrEXGTBLID = Trim(txtBPCurncyID) & "-SELL"
        Case gconstAVERAGE
            gstrEXGTBLID = Trim(txtBPCurncyID) & "-AVG"
        End Select
    End If
Else
    gcurXCHGRATE = 1 ' for GBP
End If

PopulateOrderGrid

End Sub

Private Sub txtGrossValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtdealno.SetFocus

End Sub

Private Sub txtGrossvalue_LostFocus()
If Trim(txtGrossValue) = "" Then Exit Sub
If Not IsNumeric(txtGrossValue) Then
    Beep
    txtGrossValue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtTaxvalue) Then
    Beep
    txtTaxvalue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtNetValue) Then
    Beep
    txtNetValue.SetFocus
    Exit Sub
End If

If CCur(txtNetValue) + CCur(txtTaxvalue) <> CCur(txtGrossValue) Then
    MsgBox "Gross does not equal Nett + VAT. The transaction cannot be saved like this.", vbOKOnly, "Values must match"
End If

End Sub

Private Sub txtInvoiceDate_GotFocus()
' haulier cannot now be changed
cmbSupplier.Locked = True
End Sub

Private Sub txtInvoiceDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtInvoiceDueDate.SetFocus

End Sub

Private Sub txtInvoiceDate_LostFocus()
Dim InvDuedate As Date

If Not IsDate(txtInvoiceDate) And Not txtInvoiceDate = "" Then
    MsgBox "Not a proper date", , "Please try again"
    txtInvoiceDate.SetFocus
    Exit Sub
End If

' set VAT code and rate
cmbTaxes = Trim(amendBPVATCode(rsSupplier!taxschid, CDate(txtInvoiceDate)))

' txtTaxRate is set in last line by cmbTaxes_click
'Call getTaxActIndx(cmbTaxes)
'txtTaxRate = gcurTXDTLPCT

If Not IsDate(txtInvoiceDueDate) And IsDate(txtInvoiceDate) Then
        Select Case Trim(txtPayTerms)
        Case "BOE60"
            txtInvoiceDueDate = DateAdd("d", 60, txtInvoiceDate)
        Case "BOE75"
            txtInvoiceDueDate = DateAdd("d", 75, txtInvoiceDate)
        Case "BOE90"
            txtInvoiceDueDate = DateAdd("d", 90, txtInvoiceDate)
        Case "NETT30"
            txtInvoiceDueDate = DateAdd("d", 30, txtInvoiceDate)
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

Private Sub txtInvoiceDueDate_GotFocus()
' haulier cannot now be changed
cmbSupplier.Locked = True
End Sub

Private Sub txtInvoiceDueDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtNetValue.SetFocus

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

Private Sub txtSupplrInvoiceNo_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtSupplrInvoiceNo = UCase(txtSupplrInvoiceNo)
txtInvoiceDate.SetFocus

End Sub

Private Sub txtSupplrInvoiceNo_LostFocus()
txtSupplrInvoiceNo = UCase(txtSupplrInvoiceNo)
qsql = "SELECT intinvno FROM dbo_pihead WHERE supplrinvno='" + Trim(txtSupplrInvoiceNo) + "'"
    
Set rs2 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rs2.EOF And rs2.BOF) Then
    MsgBox "This invoice number has already been used, cannot use again", vbOKOnly, "Duplicate Invoice"
    Exit Sub
End If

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

Dim Level0Price As Currency, Level1Price As Currency, Level2Price As Currency, Level3Price As Currency

grdOrder.Rows = 1

grdOrder.Cols = 14
grdOrder.Rows = 2
grdOrder.FixedCols = 0
grdOrder.FixedRows = 1
grdOrder.AllowUserResizing = flexResizeColumns
grdOrder.Rows = 1
grdOrder.SelectionMode = flexSelectionByRow
grdOrder.ColWidth(0) = 1000
grdOrder.ColWidth(1) = 1000
grdOrder.ColWidth(2) = 1000
grdOrder.ColWidth(3) = 800
grdOrder.ColWidth(4) = 3000
grdOrder.ColWidth(5) = 1000
grdOrder.ColWidth(6) = 750
grdOrder.ColWidth(7) = 1200
grdOrder.ColWidth(8) = 900
grdOrder.ColWidth(9) = 0
grdOrder.ColWidth(10) = 0
grdOrder.ColWidth(11) = 0
grdOrder.ColWidth(12) = 0
grdOrder.ColWidth(13) = 1000
grdOrder.Row = 0
grdOrder.Col = 0
grdOrder.Text = "Order No"
grdOrder.Col = 1
grdOrder.Text = "Advice Note"
grdOrder.Col = 2
grdOrder.Text = "SP Invoice No"
grdOrder.Col = 3
grdOrder.Text = "Call Off"
grdOrder.Col = 4
grdOrder.Text = "Description"
grdOrder.Col = 5
grdOrder.Text = "Works"
grdOrder.Col = 6
grdOrder.Text = "Plot"
grdOrder.Col = 7
grdOrder.Text = "Haulage Undiscounted"
grdOrder.Col = 8
grdOrder.Text = "Per"
grdOrder.Col = 13
grdOrder.Text = "Delivered"


'QSQL = "SELECT  dbo_sidet.*,dbo_sihead.deliverydate AS dd FROM dbo_sidet,dbo_sihead " & _
'    "WHERE DorE='E' AND orderno='" + Trim(txtOrderPrefix) + Trim(txtDealNo) + "' AND " & _
'    "dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
'Set rsSiDet = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
'If rsSiDet.BOF And rsSiDet.EOF Then
'    MsgBox "Cannot find any SP invoiced lines for that order", vbOKOnly, "No data to display"
'    Exit Sub
'End If

qsql = "SELECT * FROM dbo_sidetpendhaul WHERE branch='" + gstrBranchNumber + "' AND orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "'"
Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiDet.BOF And rsSiDet.EOF Then
    MsgBox "Cannot find any SP invoice lines pending BP for that order", vbOKOnly, "No data to display"
    Exit Sub
End If

'Check sop_header haulier or supplier matches given one
'QSQL = "SELECT orderno FROM dbo_sop_header WHERE haulier='" + Left(cmbSupplier, 10) + "' OR " & _
'    "supplier='" + Left(cmbSupplier, 10) + "'"
'Set rso = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
'If rso.BOF And rso.EOF Then
'    MsgBox "Charge invoices must come from the Haulier or Supplier on the order", vbOKOnly, "Cannot enter invoice"
'    Exit Sub
'End If

rsSiDet.MoveLast
rsSiDet.MoveFirst
TSQL = "DELETE FROM tmp_sop_revisions"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
Do While Not rsSiDet.EOF
    HLSource = ""
    
    qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(rsSiDet!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsSiDet!Line)) + " AND comment_no=0"
    Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsTmp.EOF And rsTmp.BOF Then
        MsgBox "Cannot find sop_lines record for orderno'" + Trim(rsSiDet!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsSiDet!Line)) + " AND comment_no=0", vbOKOnly, "Missing Data"
        Exit Sub
    End If
    qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(rsSiDet!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsSiDet!Line)) + " AND comment_no=0 AND Inactive = 0 ORDER BY date_effective,rev DESC"
    Set rsAltRevs = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsAltRevs.EOF And rsAltRevs.BOF) Then
        rsAltRevs.MoveLast
        rsAltRevs.MoveFirst
    End If
    If rsTmp.RecordCount + rsAltRevs.RecordCount > 1 Then
        RevisionHLChoose.Show vbModal
    Else
        HLSource = "T"
    End If
    
    If HLSource = "T" Then
        TSQL = "INSERT INTO tmp_sop_revisions (rev,prodcode,orderno,line" & _
        ",description1,description2,description3,d_or_e,spgbp,spordercurncyid,speur," & _
        "spper,spdisc,sizeshape,analysiscode,goodsgbp,goodsdisc1,goodsdisc2,goodsdisc3," & _
        "cranegbp,cranedisc1,cranedisc2,cranedisc3,bandgbp,banddisc1,banddisc2,banddisc3," & _
        "haulgbp,hauldisc1,hauldisc2,hauldisc3,bpper,haulper) VALUES (" & _
        "'" + Trim(rsTmp!Rev) + "'," & _
        "'" + IIf(IsNull(rsTmp!prodcode), "", Trim(rsTmp!prodcode)) + "'," & _
        "'" + Trim(rsTmp!Orderno) + "'," & _
         Str(rsTmp!Line) + "," & _
        """" + Trim(rsTmp!description1) + """" + "," & _
        "'" + IIf(IsNull(rsTmp!description2), "", Trim(rsTmp!description2)) + "'," & _
        "'" + IIf(IsNull(rsTmp!description3), "", Trim(rsTmp!description3)) + "'," & _
        "'" + rsTmp!D_OR_E + "'," & _
        IIf(IsNull(rsTmp!SPGBP), "0", Format(rsTmp!SPGBP, "########0.00")) + "," & _
        IIf(IsNull(rsTmp!SPordercurncyID), "0", Format(rsTmp!SPordercurncyID, "########0.00")) + "," & _
        IIf(IsNull(rsTmp!SPEUR), "0", Format(rsTmp!SPEUR, "########0.00")) + "," & _
        "'" + IIf(IsNull(rsTmp!SPPer), "", rsTmp!SPPer) + "'," & _
        Str(rsTmp!SPdisc) + ","
    
        TSQL = TSQL + "'" + IIf(IsNull(rsTmp!sizeshape), "", rsTmp!sizeshape) + "'," & _
        "'" + IIf(IsNull(rsTmp!analysiscode), "", rsTmp!analysiscode) + "'," & _
        Str(rsTmp!GoodsGBP) + "," + Str(rsTmp!goodsdisc1) + "," + Str(rsTmp!goodsdisc2) + "," + Str(rsTmp!goodsdisc3) + "," & _
        Str(rsTmp!CraneGBP) + "," + Str(rsTmp!cranedisc1) + "," + Str(rsTmp!cranedisc2) + "," + Str(rsTmp!cranedisc3) + "," & _
        Str(rsTmp!BandGBP) + "," + Str(rsTmp!banddisc1) + "," + Str(rsTmp!banddisc2) + "," + Str(rsTmp!banddisc3) + "," & _
        Str(rsTmp!HaulGBP) + "," + Str(rsTmp!hauldisc1) + "," + Str(rsTmp!hauldisc2) + "," + Str(rsTmp!hauldisc3) + "," & _
        "'" + rsTmp!BPper + "','" + rsTmp!HaulPer + "')"
        dbTMP.Execute TSQL, dbSeeChanges
    Else
        TSQL = "INSERT INTO tmp_sop_revisions (rev,prodcode,orderno,line" & _
        ",description1,description2,description3,d_or_e,spgbp,spordercurncyid,speur," & _
        "spper,spdisc,sizeshape,analysiscode,goodsgbp,goodsdisc1,goodsdisc2,goodsdisc3," & _
        "cranegbp,cranedisc1,cranedisc2,cranedisc3,bandgbp,banddisc1,banddisc2,banddisc3," & _
        "haulgbp,hauldisc1,hauldisc2,hauldisc3,bpper,haulper) VALUES (" & _
        "'" + Trim(rsAltRevs!Rev) + "'," & _
        "'" + IIf(IsNull(rsAltRevs!prodcode), "", Trim(rsAltRevs!prodcode)) + "'," & _
        "'" + Trim(rsAltRevs!Orderno) + "'," & _
         Str(rsAltRevs!Line) + "," & _
        """" + Trim(rsAltRevs!description1) + """" + "," & _
        "'" + IIf(IsNull(rsAltRevs!description2), "", Trim(rsAltRevs!description2)) + "'," & _
        "'" + IIf(IsNull(rsAltRevs!description3), "", Trim(rsAltRevs!description3)) + "'," & _
        "'" + rsAltRevs!D_OR_E + "'," & _
        IIf(IsNull(rsAltRevs!SPGBP), "0", Format(rsAltRevs!SPGBP, "########0.00")) + "," & _
        IIf(IsNull(rsAltRevs!SPordercurncyID), "0", Format(rsAltRevs!SPordercurncyID, "########0.00")) + "," & _
        IIf(IsNull(rsAltRevs!SPEUR), "0", Format(rsAltRevs!SPEUR, "########0.00")) + "," & _
        "'" + IIf(IsNull(rsAltRevs!SPPer), "", rsAltRevs!SPPer) + "'," & _
        Str(rsAltRevs!SPdisc) + ","

        TSQL = TSQL + "'" + IIf(IsNull(rsAltRevs!sizeshape), "", rsAltRevs!sizeshape) + "'," & _
        "'" + IIf(IsNull(rsAltRevs!analysiscode), "", rsAltRevs!analysiscode) + "'," & _
        Str(rsAltRevs!GoodsGBP) + "," + Str(rsAltRevs!goodsdisc1) + "," + Str(rsAltRevs!goodsdisc2) + "," + Str(rsAltRevs!goodsdisc3) + "," & _
        Str(rsAltRevs!CraneGBP) + "," + Str(rsAltRevs!cranedisc1) + "," + Str(rsAltRevs!cranedisc2) + "," + Str(rsAltRevs!cranedisc3) + "," & _
        Str(rsAltRevs!BandGBP) + "," + Str(rsAltRevs!banddisc1) + "," + Str(rsAltRevs!banddisc2) + "," + Str(rsAltRevs!banddisc3) + "," & _
        Str(rsAltRevs!HaulGBP) + "," + Str(rsAltRevs!hauldisc1) + "," + Str(rsAltRevs!hauldisc2) + "," + Str(rsAltRevs!hauldisc3) + "," & _
        "'" + rsAltRevs!BPper + "','" + rsAltRevs!HaulPer + "')"
        
        dbTMP.Execute TSQL, dbSeeChanges
    End If
    
    'New revision code ends here
    '****************************************
    
    'Add row to grid
    grdOrder.Rows = grdOrder.Rows + 1
    grdOrder.Row = grdOrder.Rows - 1
    grdOrder.Col = 0
    grdOrder.Text = Trim(rsSiDet!Orderno)
    grdOrder.Col = 1
    grdOrder.Text = Trim(rsSiDet!AdviceNote)
    grdOrder.Col = 2
    grdOrder.Text = Trim(rsSiDet!TMInvoiceNo)
    grdOrder.Col = 3
    grdOrder.Text = Trim(Str(rsSiDet!coff_no))
    grdOrder.Col = 4
    If HLSource = "T" Then
        grdOrder.Text = Trim(rsTmp!description1)
    Else
        grdOrder.Text = Trim(rsAltRevs!description1)
    End If
    grdOrder.Col = 5
    grdOrder.Text = rsSiDet!works
    grdOrder.Col = 6
    grdOrder.Text = IIf(IsNull(rsSiDet!Plot), "", Trim(rsSiDet!Plot))
    grdOrder.Col = 7
    Select Case txtBPCurncyID
        Case "GBP"
            If HLSource = "T" Then
                grdOrder.Text = Format(rsTmp!HaulGBP, "#########0.00")
            Else
                grdOrder.Text = Format(rsAltRevs!HaulGBP, "########0.00")
            End If
        Case "EUR"
            If HLSource = "T" Then
                grdOrder.Text = Format(rsTmp!HaulEUR, "#########0.00")
            Else
                grdOrder.Text = Format(rsAltRevs!HaulEUR, "########0.00")
            End If
    End Select
    grdOrder.Col = 8
    grdOrder.CellAlignment = 0
    If HLSource = "T" Then
        grdOrder.Text = Format(rsTmp!HaulPer, "#########0.00")
    Else
        grdOrder.Text = Format(rsAltRevs!HaulPer, "#########0.00")
    End If
    grdOrder.Col = 9
    grdOrder.Text = Trim(rsSiDet!TMInvoiceNo)
    grdOrder.Col = 10
    grdOrder.Text = Trim(Str(rsSiDet!seqno))
    grdOrder.Col = 11
    If HLSource = "T" Then
        grdOrder.Text = Trim(rsTmp!Rev)
    Else
        grdOrder.Text = Trim(rsAltRevs!Rev)
    End If
    grdOrder.Col = 12
    grdOrder.Text = Trim(Str(rsSiDet!Line))
    grdOrder.Col = 13
    grdOrder.Text = Format(rsSiDet!DeliveryDate, gconstDDMMYYYY)
SkipRecord:
    rsSiDet.MoveNext
Loop

qsql = "SELECT * FROM tmp_sop_revisions"
Set rsSopRevision = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

End Sub
Sub allok()

OK = True
If Trim(cmbSupplier) = "" Then
    MsgBox "Please identify supplier", vbOKOnly, "Required Data"
    OK = False
    Exit Sub
End If

If Trim(txtSupplrInvoiceNo) = "" Then
    MsgBox "Please enter invoice no", vbOKOnly, "Required Data"
    OK = False
    Exit Sub
End If

If Trim(txtInvoiceDate) = "" Or Not IsDate(txtInvoiceDate) Then
    MsgBox "Please enter invoice date", vbOKOnly, "Required Data"
    OK = False
    Exit Sub
End If

If Trim(txtInvoiceDueDate) = "" Or Not IsDate(txtInvoiceDueDate) Then
    MsgBox "Please enter invoice date", vbOKOnly, "Required Data"
    OK = False
    Exit Sub
End If

End Sub

Sub PopulateBPInvoiceGrid()

qsql = "SELECT * FROM tmp_pidettmp"
Set rsBPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

If rsBPInv.BOF And rsBPInv.EOF Then Exit Sub

rsBPInv.MoveLast
rsBPInv.MoveFirst
    
grdBPInvoice.AllowUserResizing = flexResizeColumns
grdBPInvoice.Rows = rsBPInv.RecordCount + 1
grdBPInvoice.FixedRows = 1
grdBPInvoice.Cols = 11
grdBPInvoice.ColWidth(0) = 1000
grdBPInvoice.ColWidth(1) = 1000
grdBPInvoice.ColWidth(2) = 2500
grdBPInvoice.ColWidth(3) = 600
grdBPInvoice.ColWidth(4) = 800
grdBPInvoice.ColWidth(5) = 700
grdBPInvoice.ColWidth(6) = 900
grdBPInvoice.ColWidth(7) = 900
grdBPInvoice.ColWidth(8) = 900
grdBPInvoice.ColWidth(9) = 900
grdBPInvoice.ColWidth(10) = 900

grdBPInvoice.Row = 0
grdBPInvoice.Col = 0
grdBPInvoice.Text = "Advice"
grdBPInvoice.Col = 1
grdBPInvoice.Text = "SP Invoice"
grdBPInvoice.Col = 2
grdBPInvoice.Text = "Description"
grdBPInvoice.Col = 3
grdBPInvoice.Text = "Works"
grdBPInvoice.Col = 4
grdBPInvoice.Text = "Plot"
grdBPInvoice.Col = 5
grdBPInvoice.Text = "Qty"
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
    grdBPInvoice.Text = rsBPInv!SPInvNo
    grdBPInvoice.Col = 2
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!Desc1
    grdBPInvoice.Col = 3
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!works
    grdBPInvoice.Col = 4
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = IIf(IsNull(rsBPInv!Plot), "", rsBPInv!Plot)
    grdBPInvoice.Col = 5
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Trim(Str(rsBPInv!qty))
    Select Case BPSvcInvMain.txtBPCurncyID
        Case "GBP"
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
        Case "EUR"
            grdBPInvoice.Col = 6
            grdBPInvoice.CellAlignment = 7
            grdBPInvoice.Text = Format(rsBPInv!CraneLinevalEUR, "########0.00")
            grdBPInvoice.Col = 7
            grdBPInvoice.CellAlignment = 7
            grdBPInvoice.Text = Format(rsBPInv!BandLinevalEUR, "########0.00")
            grdBPInvoice.Col = 8
            grdBPInvoice.CellAlignment = 7
            grdBPInvoice.Text = Format(rsBPInv!HaulLinevalEUR, "########0.00")
            grdBPInvoice.Col = 9
            grdBPInvoice.CellAlignment = 7
            grdBPInvoice.Text = Format(rsBPInv!GoodsLinevalEUR + rsBPInv!CraneLinevalEUR + rsBPInv!BandLinevalEUR + rsBPInv!HaulLinevalEUR, "########0.00")
    End Select
    grdBPInvoice.Col = 10
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Format(rsBPInv!BPTheoLineValGBP, "########0.00")
    rsBPInv.MoveNext
Loop

RecalcTotals

End Sub

Sub RecalcTotals()

txtBPNet = Format(0, "##########0.00")
txtBPTax = Format(0, "##########0.00")
txtBPGross = Format(0, "##########0.00")
txtTheoNet = Format(0, "##########0.00")

For x = 1 To grdBPInvoice.Rows - 1
    grdBPInvoice.Row = x
    grdBPInvoice.Col = 8
    txtBPNet = txtBPNet + Val(grdBPInvoice.Text)
    txtBPNet = Format(txtBPNet, "##########0.00")
    txtBPTax = Format(txtBPNet * (txtTaxRate / 100), "##########0.00")
    txtBPGross = Format(Val(txtBPNet) + Val(txtBPTax), "##########0.00")
    grdBPInvoice.Col = 10
    txtTheoNet = txtTheoNet + Val(grdBPInvoice.Text)
    txtTheoNet = Format(txtTheoNet, "#########0.00")
Next x

If BPSvcInvMain.txtSupplrInvoiceNo.Enabled = True Then
'    txtSupplrInvoiceNo.SetFocus
End If

End Sub
