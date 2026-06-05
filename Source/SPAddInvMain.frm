VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form SPAddInvMain 
   Caption         =   "Raise SP Price Addendum Invoice"
   ClientHeight    =   7380
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11145
   Icon            =   "SPAddInvMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   11145
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtInvGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin VB.TextBox txtDiscPerc 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   7020
      Width           =   1335
   End
   Begin VB.TextBox txtDiscVal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3840
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtTaxRoot 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   4560
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   7020
      Width           =   1335
   End
   Begin VB.TextBox txtCRTax 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   6120
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtVatRate 
      Enabled         =   0   'False
      Height          =   285
      Left            =   9360
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   480
      Width           =   735
   End
   Begin VB.TextBox txtVatCode 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   3360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton btnDel 
      Cancel          =   -1  'True
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   9480
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   3360
      Width           =   1575
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save Credit Note"
      Height          =   495
      Left            =   9060
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1995
   End
   Begin VB.TextBox txtSPInvNo 
      Height          =   285
      Left            =   1920
      MaxLength       =   10
      TabIndex        =   12
      Top             =   3960
      Width           =   1815
   End
   Begin VB.ComboBox cmbProducts 
      Height          =   315
      Left            =   5880
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   3960
      Width           =   3735
   End
   Begin VB.TextBox txtProdLine 
      Height          =   285
      Left            =   9720
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton btnListInv 
      Height          =   280
      Left            =   3840
      Picture         =   "SPAddInvMain.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   3960
      Width           =   280
   End
   Begin VB.TextBox txtdealno 
      Height          =   285
      Left            =   10440
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      ItemData        =   "SPAddInvMain.frx":09EC
      Left            =   7440
      List            =   "SPAddInvMain.frx":09F9
      Style           =   2  'Dropdown List
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   480
      Width           =   1815
   End
   Begin VB.CommandButton btncancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10200
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   120
      Width           =   855
   End
   Begin VB.ComboBox cmbCustomers 
      Height          =   315
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4575
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   255
      Left            =   7440
      TabIndex        =   2
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdNewSPInv 
      Height          =   2295
      Left            =   120
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   960
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   4048
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdOldSPInv 
      Height          =   2295
      Left            =   120
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   4320
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   4048
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.Label Label14 
      Caption         =   "Total Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   6720
      Width           =   1695
   End
   Begin VB.Label Label6 
      Caption         =   "Discount %"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   7080
      Width           =   1695
   End
   Begin VB.Label Label7 
      Caption         =   "Discount Value"
      Height          =   255
      Left            =   2700
      TabIndex        =   27
      Top             =   6780
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label8 
      Caption         =   "Discounted Goods Value"
      Height          =   255
      Left            =   2700
      TabIndex        =   26
      Top             =   7080
      Width           =   2175
   End
   Begin VB.Label Label11 
      Caption         =   "Tax Value"
      Height          =   255
      Left            =   5280
      TabIndex        =   25
      Top             =   6720
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   10920
      Y1              =   3840
      Y2              =   3840
   End
   Begin VB.Label Label9 
      Caption         =   "SP Invoice No"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   3960
      Width           =   1695
   End
   Begin VB.Label Label4 
      Caption         =   "Product Line"
      Height          =   255
      Left            =   4680
      TabIndex        =   13
      Top             =   3960
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Address"
      Height          =   255
      Left            =   6120
      TabIndex        =   6
      Top             =   480
      Width           =   1215
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label3 
      Caption         =   "Invoice Date"
      Height          =   255
      Left            =   6120
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Customer"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "SPAddInvMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload SPAddInvMain
End Sub

Private Sub btnComments_Click()
NoteMustBeDone = False
SPCRCom.Show vbModal
End Sub

Private Sub btndel_Click()
If rsNewSPInv.BOF And rsNewSPInv.EOF Then
    MsgBox "Nothing to Delete"
    Exit Sub
End If

rsNewSPInv.MoveLast
rsNewSPInv.Delete
populateNewSPGrid
End Sub

Private Sub btnListInv_Click()
gboolCancelled = False
'MJB ADDED FOLLOWING 21/12/99
WHAT_CREDIT_LIST = "SPADDINVMAIN"
SPCrList.Show vbModal
If gboolCancelled = True Then Exit Sub
txtSPInvNo_LostFocus
End Sub

Private Sub btnsave_Click()
If rsNewSPInv.BOF And rsNewSPInv.EOF Then
    MsgBox "Cannot save with no data", vbOKOnly, "No Credits!"
    Exit Sub
End If

If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid date", vbOKOnly, "Bad data"
    txtDocDate.SetFocus
    Exit Sub
End If

If Trim(cmbCRReasons) = "" Then
    MsgBox "Please select a reason", vbOKOnly, "Missing data"
    cmbCRReasons.SetFocus
    Exit Sub
End If


    If Format(txtDocDate, gconstDDMMYYYY) > gdteSLPeriod2EndDate Or Format(txtDocDate, gconstDDMMYYYY) < gdteSLPeriod1StartDate Then
        MsgBox "The credit note date must be between " + Str(gdteSLPeriod1StartDate) + " and " + Str(gdteSLPeriod2EndDate), vbOKOnly, "Invalid Date"
        Exit Sub
    End If


NoteMustBeDone = True
SPCRCom.Show vbModal
btnsave.Enabled = False
rsNewSPInv.MoveFirst

Set_Credit_Note_Number:
SPInvoiceUnique = False

'Set next credit note number
Call getSysNos(gconstSPCR & gstrBranchNumber)
If Not OK Then Exit Sub
Call incrementSysNos(gconstSPCR & gstrBranchNumber)
Temp_SP_Cr_No = "CR" & rsSysNos!numval

If Not SPInvoiceIsUnique(Temp_SP_Cr_No) Then  'The Credit Note Number was NOT unique - set again and check again
    GoTo Set_Credit_Note_Number
End If

txtDiscVal = Format((CCur(txtDiscPerc) / 100) * CCur(txtInvGoods), "########0.00")
txtTaxRoot = Format(CCur(txtInvGoods) - CCur(txtDiscVal), "########0.00")
txtCRTax = Format(CCur(txtTaxRoot) * (CCur(txtVatRate) / 100), "########0.00")

'Create SPCRHeadtmp record
TSQL = "INSERT INTO dbo_SPCRHeadtmp (Branch,TMInvoiceNo,AdviceNote,TMInvoiceDate," & _
    "DeliveryDate,Customer,DelAddrCode,InvAddrCode,NetValue,NonDiscValue,TaxValue," & _
    "GrossValue,Printed,TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,SPBatchNo" & _
    ",Reason,crdiscperc,crdiscval) VALUES (" & _
    "'" + gstrBranchNumber + "'," & _
    "'" + Temp_SP_Cr_No + "'," & _
    "'" + rsNewSPInv!AdviceNote + "'," & _
    "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
    "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
    "'" + Left(cmbCustomers, 10) + "'," & _
    "'" + Trim(cmbAddress) + "'," & _
    "'" + Trim(cmbAddress) + "'," & _
    Format(txtInvGoods, "########0.00") + "," & _
    Format(txtInvGoods, "########0.00") + "," & _
    Format(txtCRTax, "#########0.00") + "," & _
    Format(CCur(txtCRTax) + CCur(txtTaxRoot), "#########0.00") + ","
TSQL = TSQL + "0," & _
    "'" + txtVatCode + "'," & _
    Str(txtVatRate) + "," & _
    "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    "''," & _
    Str(cmbCRReasons.ListIndex) + "," & _
    Format(txtDiscPerc, "########0.00") + "," & _
    Format(txtDiscVal, "########0.00") + ")"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
'Create SPCRDettmp records
TSQL = "UPDATE tmp_spcrdettmp SET tminvoiceno='" + Temp_SP_Cr_No + "'"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "INSERT INTO dbo_spcrdettmp SELECT * FROM tmp_spcrdettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'Create SPCRComments record
If Trim(SPCRComments) = "" Then
Else
    TSQL = "INSERT INTO dbo_SPCRComments (tminvoiceno,comments) VALUES (" & _
           "'" + Trim(Temp_SP_Cr_No) + "'," & _
           """" + Trim(SPCRComments) + """" + ")"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If
    
If MsgBox("Raise BP Debit Note now?", vbYesNo, "Raise BP Debit?") = vbYes Then
    BPDBCalled = True
    bpDebitScreenCalled = False
    DebitFromSvc = False
    
    rsNewSPInv.MoveFirst
    SPCRSupplr = rsNewSPInv!Supplier
    qsql = "SELECT haulier FROM dbo_sop_header WHERE orderno='" + Trim(rsNewSPInv!Orderno) + "'"
    Set rshaulier = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rshaulier.BOF And rshaulier.EOF Then
        SPCRHaulier = ""
    Else
        If IsNull(rshaulier!Haulier) Then
            SPCRHaulier = ""
        Else
            SPCRHaulier = Trim(rshaulier!Haulier)
        End If
    End If
    
    BPDebitMain.Show vbModal
End If


Unload SPCreditMain
End Sub

Private Sub cmbAddress_Click()
If Trim(cmbAddress) = "" Then Exit Sub

qsql = "SELECT TX00201.txdtlpct,TX00201.taxdtlid FROM RM00102,TX00102,TX00201 WHERE " & _
            "RM00102.custnmbr='" + Left(cmbCustomers, 10) + "' AND " & _
            "RM00102.adrscode='" + Trim(cmbAddress) + "' AND " & _
            "TX00102.taxschid=RM00102.taxschid AND " & _
            "TX00201.taxdtlid=TX00102.taxdtlid"
Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not rsTmp.EOF Then
    txtVatRate = Format(rsTmp!txdtlpct, "#######0.00")
    txtVatCode = Trim(rsTmp!TAXDTLID)
Else
    'Can't find address, get customer's default
    qsql = "SELECT TX00201.txdtlpct,TX00201.taxdtlid FROM RM00101,TX00102,TX00201 WHERE " & _
            "RM00101.custnmbr='" + Left(cmbCustomers, 10) + "' AND " & _
            "TX00102.taxschid=RM00101.taxschid AND " & _
            "TX00201.taxdtlid=TX00102.taxdtlid"
    Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not rsTmp.EOF Then
        txtVatRate = Format(rsTmp!txdtlpct, "#######0.00")
        txtVatCode = Trim(rsTmp!TAXDTLID)
    End If
End If
End Sub

Private Sub cmbAddress_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtSPInvNo.SetFocus

End Sub

Private Sub cmbCRReasons_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtDocDate.SetFocus

End Sub

Private Sub cmbCustomers_Click()
If Trim(cmbCustomers) = "" Then Exit Sub
qsql = "SELECT adrscode FROM RM00101 WHERE custnmbr='" + Left(cmbCustomers, 10) + "'"
Set rsdfltadrscode = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

qsql = "SELECT adrscode FROM RM00102 WHERE custnmbr='" + Left(cmbCustomers, 10) + "' ORDER BY adrscode"
Set rsDeliveryAddress = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
cmbAddress.Clear
rsDeliveryAddress.MoveLast
rsDeliveryAddress.MoveFirst
Do While Not rsDeliveryAddress.EOF
    cmbAddress.AddItem rsDeliveryAddress!adrscode
    rsDeliveryAddress.MoveNext
Loop
cmbAddress = rsdfltadrscode!adrscode

End Sub

Private Sub cmbCustomers_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If cmbCRReasons.Enabled Then
    cmbCRReasons.SetFocus
Else
    txtDocDate.SetFocus
End If

End Sub

Private Sub cmbProducts_Click()
Dim strTempLine As String
    If Trim(cmbProducts) = "" Then Exit Sub
    
    txtProdLine = Trim(Right(cmbProducts, 3))
    strTempLine = Trim(Mid(cmbProducts, 61))
    txtdealno = Trim(Left(Trim(strTempLine), 9))
    
    populateOldSPGrid
End Sub

Private Sub cmbProducts_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If cmbCustomers.Enabled Then
    cmbCustomers.SetFocus
Else
    If cmbCRReasons.Enabled Then
        cmbCRReasons.SetFocus
    Else
        txtDocDate.SetFocus
    End If
End If
    
End Sub

Private Sub Combo1_Change()

End Sub

Private Sub Form_Load()

SPCRComments = ""

If Not rsAllCustomers.BOF Or Not rsAllCustomers.EOF Then
    rsAllCustomers.MoveFirst
    Do While Not rsAllCustomers.EOF
        If Right(Trim(rsAllCustomers!custnmbr), 2) = gstrBranchNumber Then
            cmbCustomers.AddItem (rsAllCustomers!custnmbr + "  " + rsAllCustomers!custname)
        End If
        rsAllCustomers.MoveNext
    Loop
End If

qsql = "SELECT * FROM tmp_spcrdettmp ORDER BY applyto,seqno"
Set rsNewSPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

RestartForm

End Sub
Sub RestartForm()

SPCRComments = ""
txtDiscPerc = Format(0, "########0.00")
txtDiscVal = Format(0, "########0.00")
txtTaxRoot = Format(0, "########0.00")
txtDocDate = Format(Now(), gconstDDMMYYYY)
cmbCustomers.Enabled = True
cmbCRReasons.Enabled = True
TSQL = "DELETE * FROM tmp_spcrdettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Temp_SP_Cr_No = "CRtmp"
btnsave.Enabled = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsTmp = Nothing
Set rsdfltadrscode = Nothing
Set rsDeliveryAddress = Nothing
Set rsNewSPInv = Nothing
Set rsCRNo = Nothing
Set rsInvProdList = Nothing
Set rsInvSizeList = Nothing
End Sub

Private Sub grdNewSPInv_DblClick()
'SPCRMode = "E"
'rsNewSPInv.MoveFirst
'rsNewSPInv.Move grdNewSPInv.Row - 1
'SPCRDet.Show vbModal
'populateNewSPGrid

End Sub

Private Sub grdOldSPInv_DblClick()

SPCRMode = "A"
grdOldSPInv.Col = 1
rsInvSizeList.MoveFirst
rsInvSizeList.Move grdOldSPInv.Row - 1

'Check/set discount percent field against invoice line's discount
qsql = "SELECT * FROM tmp_sidettmp WHERE branch='" + gstrBranchNumber + "' ORDER BY seqno"
Set rsNewSPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
qsql = "SELECT spdisc FROM dbo_sop_header WHERE orderno='" + Trim(rsInvSizeList!Orderno) + "'"
Set rsOD = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsOD.EOF And rsOD.BOF Then
    MsgBox "Cannot find the order header", vbOKOnly, "Missing Data"
    Exit Sub
End If

If rsNewSPInv.EOF And rsNewSPInv.BOF Then
    'There are no rows on the credit note, so set txtDiscPerc
    txtDiscPerc = Format(rsOD!spdisc, "######0.00")
    If Val(txtDiscPerc) <> 0 Then
        MsgBox "The deal for this row has settlement discount at " + Format(txtDiscPerc, "####0.00") + "%"
    End If
Else
    'There are rows on the credit note, so check txtDiscPerc against sop_header.spdisc
    If CCur(txtDiscPerc) <> CCur(rsOD!spdisc) Then
        MsgBox "You have already added rows with " + txtDiscPerc + "% discount, you cannot add rows with a different discount level.", vbOKOnly, "Cannot add row"
        Exit Sub
    End If
End If

SPCRDet.Show vbModal
cmbCRReasons.Enabled = False
populateNewSPGrid
End Sub

Private Sub txtDocDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cmbAddress.SetFocus

End Sub

Private Sub txtSPInvNo_GotFocus()
txtSPInvNo.Tag = txtSPInvNo.Text
End Sub

Private Sub txtSPInvNo_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cmbProducts.SetFocus

End Sub

Private Sub txtSPInvNo_LostFocus()
    If txtSPInvNo.Tag <> txtSPInvNo.Text Then
        PopulateProductList
    End If
End Sub

Sub PopulateProductList()
cmbCustomers.Enabled = False
cmbProducts.Clear
grdOldSPInv.Clear

'Set address code
qsql = "SELECT invaddrcode FROM dbo_sihead WHERE " & _
    "tminvoiceno='" + txtSPInvNo + "'"
Set rsih = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsih.EOF And rsih.BOF Then
    MsgBox "Could not find invoice", vbOKOnly, "Invoice not found"
    Exit Sub
End If

If Trim(rsih!invaddrcode) = gconstFROMHEADER Then
    cmbAddress.Clear
    rsDeliveryAddress.MoveLast
    rsDeliveryAddress.MoveFirst
    Do While Not rsDeliveryAddress.EOF
        cmbAddress.AddItem rsDeliveryAddress!adrscode
        rsDeliveryAddress.MoveNext
    Loop
    cmbAddress.AddItem gconstFROMHEADER
    cmbAddress = gconstFROMHEADER
Else
    cmbAddress.AddItem (Trim(rsih!invaddrcode))
    cmbAddress = Trim(rsih!invaddrcode)
End If
    
' Populate product list
qsql = "SELECT DISTINCT orderno,line,desc1 FROM dbo_sidet WHERE " & _
    "customer='" + Left(cmbCustomers, 10) + "' AND " & _
    "tminvoiceno='" + txtSPInvNo + "' AND branch='" + gstrBranchNumber + "'" & _
    " ORDER BY desc1"
Set rsInvProdList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        
If rsInvProdList.BOF And rsInvProdList.EOF Then
    MsgBox "Couldn't find any lines for this invoice", vbOKOnly, "Missing Data"
    Exit Sub
End If

cmbProducts.Clear
rsInvProdList.MoveLast
rsInvProdList.MoveFirst
Do While Not rsInvProdList.EOF
    cmbProducts.AddItem rsInvProdList!Desc1 + "  " + Trim(rsInvProdList!Orderno) + "        " + Trim(Str(rsInvProdList!Line))
    rsInvProdList.MoveNext
Loop


End Sub

Sub populateOldSPGrid()

grdOldSPInv.Clear

qsql = "SELECT dbo_sidet.* FROM dbo_sidet WHERE " & _
        "dbo_sidet.branch='" + gstrBranchNumber + "' AND " & _
        "dbo_sidet.tminvoiceno='" + Trim(txtSPInvNo) + "' AND " & _
        "dbo_sidet.line=" + txtProdLine + " AND " & _
        "dbo_sidet.orderno='" + Trim(txtdealno) + "' " & _
        "ORDER BY dbo_sidet.seqno"
Set rsInvSizeList = dbCM.OpenRecordset(qsql, dbOpenSnapshot) 'dbSQLPassThrough
    
If rsInvSizeList.BOF And rsInvSizeList.EOF Then Exit Sub
rsInvSizeList.MoveLast

If rsInvSizeList.RecordCount > 0 Then
    grdOldSPInv.AllowUserResizing = flexResizeColumns
    grdOldSPInv.Rows = rsInvSizeList.RecordCount + 1
    grdOldSPInv.FixedRows = 1
    grdOldSPInv.Cols = 7
    grdOldSPInv.ColWidth(0) = 1000
    grdOldSPInv.ColWidth(1) = 1000
    grdOldSPInv.ColWidth(2) = 1000
    grdOldSPInv.ColWidth(3) = 1000
    grdOldSPInv.ColWidth(4) = 1300
    grdOldSPInv.ColWidth(5) = 1000
    grdOldSPInv.ColWidth(6) = 1300
    
    grdOldSPInv.Row = 0
    grdOldSPInv.Col = 0
    grdOldSPInv.Text = "Order No"
    grdOldSPInv.Col = 1
    grdOldSPInv.Text = "Call Off"
    grdOldSPInv.Col = 2
    grdOldSPInv.Text = "Plot"
    grdOldSPInv.Col = 3
    grdOldSPInv.CellAlignment = 0
    grdOldSPInv.Text = "Qty"
    grdOldSPInv.Col = 4
    grdOldSPInv.Text = "SP Unit Price"
    grdOldSPInv.Col = 5
    grdOldSPInv.Text = "Per"
    grdOldSPInv.Col = 6
    grdOldSPInv.Text = "SP Line Value"

    grdrow = 0
    rsInvSizeList.MoveFirst
    Do While Not rsInvSizeList.EOF
        grdrow = grdrow + 1
        grdOldSPInv.Row = grdrow
        grdOldSPInv.Col = 0
        grdOldSPInv.Text = Trim(rsInvSizeList!Orderno)
        grdOldSPInv.Col = 1
        grdOldSPInv.Text = Trim(Str(rsInvSizeList!coff_no))
        grdOldSPInv.Col = 2
        grdOldSPInv.Text = IIf(IsNull(rsInvSizeList!Plot), "", (rsInvSizeList!Plot))
        grdOldSPInv.Col = 3
        grdOldSPInv.Text = Format(rsInvSizeList!qty, "######0.000")
        grdOldSPInv.Col = 4
        grdOldSPInv.Text = Format(rsInvSizeList!SPGBP, "########0.00")
        grdOldSPInv.Col = 5
        grdOldSPInv.Text = Trim(rsInvSizeList!Per)
        grdOldSPInv.Col = 6
        grdOldSPInv.Text = Format(rsInvSizeList!SPLineValGBP, "########0.00")
        
        rsInvSizeList.MoveNext
    Loop

End If

End Sub


Sub populateNewSPGrid()

Dim nval As Currency

nval = 0

grdNewSPInv.Clear

qsql = "SELECT * FROM tmp_sidettmp WHERE branch='" + gstrBranchNumber + "' ORDER BY seqno"
Set rsNewSPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
    
If rsNewSPInv.BOF And rsNewSPInv.EOF Then
Else
    rsNewSPInv.MoveLast
    
    If rsNewSPInv.RecordCount > 0 Then
        grdNewSPInv.AllowUserResizing = flexResizeColumns
        grdNewSPInv.SelectionMode = flexSelectionByRow
        grdNewSPInv.Rows = rsNewSPInv.RecordCount + 1
        grdNewSPInv.FixedRows = 1
        grdNewSPInv.Cols = 9
        grdNewSPInv.ColWidth(0) = 1000
        grdNewSPInv.ColWidth(1) = 1000
        grdNewSPInv.ColWidth(2) = 1000
        grdNewSPInv.ColWidth(3) = 1000
        grdNewSPInv.ColWidth(4) = 1000
        grdNewSPInv.ColWidth(5) = 1200
        grdNewSPInv.ColWidth(6) = 1000
        grdNewSPInv.ColWidth(7) = 1200
        grdNewSPInv.ColWidth(8) = 1200
        
        grdNewSPInv.Row = 0
        grdNewSPInv.Col = 0
        grdNewSPInv.Text = "TM Invoice No"
        grdNewSPInv.Col = 1
        grdNewSPInv.Text = "Order No"
        grdNewSPInv.Col = 2
        grdNewSPInv.Text = "Call Off"
        grdNewSPInv.Col = 3
        grdNewSPInv.Text = "Plot"
        grdNewSPInv.Col = 4
        grdNewSPInv.CellAlignment = 0
        grdNewSPInv.Text = "Qty"
        grdNewSPInv.Col = 5
        grdNewSPInv.Text = "SP Unit Price"
        grdNewSPInv.Col = 6
        grdNewSPInv.Text = "Per"
        grdNewSPInv.Col = 7
        grdNewSPInv.Text = "SP Line Value"
    
        grdrow = 0
        rsNewSPInv.MoveFirst
        Do While Not rsNewSPInv.EOF
            grdrow = grdrow + 1
            grdNewSPInv.Row = grdrow
            grdNewSPInv.Col = 0
            grdNewSPInv.Text = Trim(rsNewSPInv!applyto)
            grdNewSPInv.Col = 1
            grdNewSPInv.Text = Trim(rsNewSPInv!Orderno)
            grdNewSPInv.Col = 2
            grdNewSPInv.Text = Trim(Str(rsNewSPInv!coff_no))
            grdNewSPInv.Col = 3
            grdNewSPInv.Text = IIf(IsNull(rsNewSPInv!Plot), "", rsNewSPInv!Plot)
            grdNewSPInv.Col = 4
            grdNewSPInv.Text = Format(rsNewSPInv!qty, "######0.000")
            grdNewSPInv.Col = 5
            grdNewSPInv.Text = Format(rsNewSPInv!SPGBP, "########0.00")
            grdNewSPInv.Col = 6
            grdNewSPInv.Text = Trim(rsNewSPInv!Per)
            grdNewSPInv.Col = 7
            grdNewSPInv.Text = Format(rsNewSPInv!SPLineValGBP, "########0.00")
            nval = nval + CCur(Format(rsNewSPInv!SPLineValGBP, "#########0.00"))
            rsNewSPInv.MoveNext
        Loop
    
    End If
End If

txtInvGoods = Format(nval, "##########0.00")
txtDiscVal = Format((CCur(txtDiscPerc) / 100) * CCur(txtInvGoods), "########0.00")
txtTaxRoot = Format(CCur(txtInvGoods) - CCur(txtDiscVal), "########0.00")

End Sub
