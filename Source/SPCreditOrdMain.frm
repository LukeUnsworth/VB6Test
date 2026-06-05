VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form SPCreditOrdMain 
   Caption         =   "Enter SP Credit Note - from Order"
   ClientHeight    =   7350
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11145
   Icon            =   "SPCreditOrdMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7350
   ScaleWidth      =   11145
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtCRTax 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   5520
      TabIndex        =   34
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
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   7020
      Width           =   1335
   End
   Begin VB.TextBox txtDiscVal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3840
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtDiscPerc 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   7020
      Width           =   1335
   End
   Begin VB.TextBox txtOrderPrefix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1260
      TabIndex        =   27
      Text            =   "Text1"
      Top             =   4140
      Width           =   495
   End
   Begin VB.TextBox txtAdviceNote 
      Height          =   285
      Left            =   1140
      MaxLength       =   10
      TabIndex        =   8
      Top             =   840
      Width           =   1815
   End
   Begin VB.TextBox txtVatRate 
      Enabled         =   0   'False
      Height          =   285
      Left            =   9360
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   480
      Width           =   735
   End
   Begin VB.TextBox txtVatCode 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   3540
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton btnDel 
      Cancel          =   -1  'True
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   9480
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   3540
      Width           =   1575
   End
   Begin VB.CommandButton btnComments 
      Caption         =   "&Edit Comments to Customer"
      Height          =   495
      Left            =   7020
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1875
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save Credit Note"
      Height          =   495
      Left            =   9000
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   6720
      Width           =   2055
   End
   Begin VB.TextBox txtInvGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin VB.TextBox txtSPInvNo 
      Height          =   285
      Left            =   1740
      MaxLength       =   10
      TabIndex        =   15
      Top             =   4140
      Width           =   1335
   End
   Begin VB.ComboBox cmbProducts 
      Height          =   315
      Left            =   5880
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   4140
      Width           =   3735
   End
   Begin VB.TextBox txtProdLine 
      Height          =   285
      Left            =   9720
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   4140
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton btnListInv 
      Height          =   280
      Left            =   3180
      Picture         =   "SPCreditOrdMain.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4140
      Width           =   280
   End
   Begin VB.TextBox txtdealno 
      Height          =   285
      Left            =   10440
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   4140
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      ItemData        =   "SPCreditOrdMain.frx":09EC
      Left            =   7440
      List            =   "SPCreditOrdMain.frx":09F9
      Style           =   2  'Dropdown List
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   480
      Width           =   1815
   End
   Begin VB.ComboBox cmbCRReasons 
      Height          =   315
      ItemData        =   "SPCreditOrdMain.frx":0A28
      Left            =   1140
      List            =   "SPCreditOrdMain.frx":0A38
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   480
      Width           =   4635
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
      Height          =   288
      Left            =   1140
      TabIndex        =   0
      Top             =   120
      Width           =   4635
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
   Begin MSFlexGridLib.MSFlexGrid grdCredit 
      Height          =   2175
      Left            =   120
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1260
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   3836
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdSPInv 
      Height          =   2115
      Left            =   120
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   4500
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   3731
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.Label Label11 
      Caption         =   "Tax Value"
      Height          =   255
      Left            =   4560
      TabIndex        =   35
      Top             =   6720
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label8 
      Caption         =   "Discounted Goods Value"
      Height          =   255
      Left            =   2700
      TabIndex        =   32
      Top             =   7080
      Width           =   2175
   End
   Begin VB.Label Label7 
      Caption         =   "Discount Value"
      Height          =   255
      Left            =   2700
      TabIndex        =   30
      Top             =   6780
      Visible         =   0   'False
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
   Begin VB.Label Label5 
      Caption         =   "Advice Note"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label14 
      Caption         =   "Total Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   6720
      Width           =   1695
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   10920
      Y1              =   4020
      Y2              =   4020
   End
   Begin VB.Label Label9 
      Caption         =   "Order Number"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   4140
      Width           =   1695
   End
   Begin VB.Label Label4 
      Caption         =   "Product Line"
      Height          =   255
      Left            =   4680
      TabIndex        =   16
      Top             =   4140
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Address"
      Height          =   255
      Left            =   6120
      TabIndex        =   9
      Top             =   480
      Width           =   1215
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   1170
      Y2              =   1170
   End
   Begin VB.Label Label10 
      Caption         =   "Reason"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   480
      Width           =   735
   End
   Begin VB.Label Label3 
      Caption         =   "Credit Note Date"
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
Attribute VB_Name = "SPCreditOrdMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload SPCreditOrdMain
End Sub

Private Sub btnComments_Click()
NoteMustBeDone = False
SPCRCom.Show vbModal
End Sub

Private Sub btndel_Click()
If rsCredits.BOF And rsCredits.EOF Then
    MsgBox "Nothing to Delete"
    Exit Sub
End If

rsCredits.MoveLast
rsCredits.Delete
PopulateCreditGrid
End Sub

Private Sub btnListInv_Click()
gboolCancelled = False
SPCrOList.Show vbModal
If gboolCancelled = True Then Exit Sub
txtSPInvNo_LostFocus
End Sub

Private Sub btnsave_Click()
If rsCredits.BOF And rsCredits.EOF Then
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

'If SetOpenPeriodDates("SALES") Then
    If Format(txtDocDate, gconstDDMMYYYY) > gdteSLPeriod2EndDate Or Format(txtDocDate, gconstDDMMYYYY) < gdteSLPeriod1StartDate Then
        MsgBox "The credit note date must be between " + Str(gdteSLPeriod1StartDate) + " and " + Str(gdteSLPeriod2EndDate), vbOKOnly, "Invalid Date"
        Exit Sub
    End If
'Else
'    Exit Sub
'End If

' check VAT code is valid
If Not VATCodeIsValid(txtVATCode, "PM") Then
    MsgBox txtVATCode, , "Invalid VAT Code"
    Exit Sub
End If

NoteMustBeDone = True
SPCRCom.Show vbModal
If Clicked_Cancel = True Then
    MsgBox "Save has been cancelled."
    Exit Sub
End If
btnsave.Enabled = False
rsCredits.MoveFirst

Set_Credit_Note_Number:
SPInvoiceUnique = False

' Get next credit note number

Call getSysNos(gconstSPCR & gstrBranchNumber)
If Not OK Then Exit Sub
Call incrementSysNos(gconstSPCR & gstrBranchNumber)
Temp_SP_Cr_No = "CR" & rsSysNos!numval

If Not SPInvoiceIsUnique(Temp_SP_Cr_No) Then 'The Credit Note Number was NOT unique - set again and check again
    GoTo Set_Credit_Note_Number
End If

txtDiscVal = Format((CCur(txtDiscPerc) / 100) * CCur(txtInvGoods), "########0.00")
txtTaxRoot = Format(CCur(txtInvGoods) - CCur(txtDiscVal), "########0.00")
txtCRTax = Format(CCur(txtTaxRoot) * (CCur(txtVATRate) / 100), "########0.00")

'Create SPCRHeadtmp record
TSQL = "INSERT INTO dbo_SPCRHeadtmp (Branch,TMInvoiceNo,AdviceNote,TMInvoiceDate," & _
    "DeliveryDate,Customer,DelAddrCode,InvAddrCode,NetValue,NonDiscValue,TaxValue," & _
    "GrossValue,Printed,TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,SPBatchNo" & _
    ",Reason,CRDiscPerc,CRDiscVal) VALUES (" & _
    "'" + gstrBranchNumber + "'," & _
    "'" + Temp_SP_Cr_No + "'," & _
    "'" + rsCredits!AdviceNote + "'," & _
    "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
    "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
    "'" + Left(cmbCustomers, 10) + "'," & _
    "'" + Trim(cmbAddress) + "'," & _
    "'" + Trim(cmbAddress) + "'," & _
    Format(txtInvGoods, "########0.00") + "," & _
    Format(txtInvGoods, "########0.00") + "," & _
    Format(txtCRTax, "#########0.00") + "," & _
    Format(CCur(txtCRTax) + CCur(txtInvGoods), "#########0.00") + ","
'    Format(CCur(txtCRTax) + CCur(txtTaxRoot), "#########0.00") + ","
TSQL = TSQL + "0," & _
    "'" + txtVATCode + "'," & _
    Str(txtVATRate) + "," & _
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
    
    rsCredits.MoveFirst
    SPCRSupplr = rsCredits!Supplier
    qsql = "SELECT haulier FROM dbo_sop_header WHERE orderno='" + Trim(rsCredits!Orderno) + "'"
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
    
    BPDebitOrdMain.Show vbModal
End If


Unload SPCreditOrdMain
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
    txtVATRate = Format(rsTmp!txdtlpct, "#######0.00")
    txtVATCode = Trim(rsTmp!TAXDTLID)
Else
    'Can't find address, get customer's default
    qsql = "SELECT TX00201.txdtlpct,TX00201.taxdtlid FROM RM00101,TX00102,TX00201 WHERE " & _
            "RM00101.custnmbr='" + Left(cmbCustomers, 10) + "' AND " & _
            "TX00102.taxschid=RM00101.taxschid AND " & _
            "TX00201.taxdtlid=TX00102.taxdtlid"
    Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not rsTmp.EOF Then
        txtVATRate = Format(rsTmp!txdtlpct, "#######0.00")
        txtVATCode = Trim(rsTmp!TAXDTLID)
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

txtAdviceNote.SetFocus

End Sub

Private Sub cmbCustomers_Click()
If Trim(cmbCustomers) = "" Then Exit Sub
qsql = "SELECT adrscode FROM RM00101 WHERE custnmbr='" + Left(cmbCustomers, 10) + "'"
Set rsDfltAdrsCode = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

qsql = "SELECT adrscode FROM RM00102 WHERE custnmbr='" + Left(cmbCustomers, 10) + "' ORDER BY adrscode"
Set rsDeliveryAddress = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
cmbAddress.Clear
rsDeliveryAddress.MoveLast
rsDeliveryAddress.MoveFirst
Do While Not rsDeliveryAddress.EOF
    cmbAddress.AddItem rsDeliveryAddress!adrscode
    rsDeliveryAddress.MoveNext
Loop
cmbAddress = rsDfltAdrsCode!adrscode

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
    populateSPgrid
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
          If Trim(rsAllCustomers!salsterr) = Trim(gstrBranchNumber) Then
            cmbCustomers.AddItem (rsAllCustomers!CUSTNMBR + "  " + rsAllCustomers!custname)
          End If
    rsAllCustomers.MoveNext
    Loop
End If

qsql = "SELECT * FROM tmp_spcrdettmp ORDER BY applyto,seqno"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

RestartForm

End Sub
Sub RestartForm()

SPCRSeqno = 0
SPCRComments = ""
txtDocDate = Format(Now(), gconstDDMMYYYY)
txtDiscPerc = Format(0, "########0.00")
txtDiscVal = Format(0, "########0.00")
txtTaxRoot = Format(0, "########0.00")
cmbCRReasons.Enabled = True
txtAdviceNote.Enabled = True
cmbCustomers.Enabled = True

TSQL = "DELETE * FROM tmp_spcrdettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'Set dealno prefix
qsql = "SELECT tmbranchletters FROM dbo_branchNEW WHERE branchcd='" + gstrBranchNumber + "'"
Set rsb = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsb.BOF And rsb.EOF) Then
    txtOrderPrefix = Trim(rsb!tmbranchletters)
Else
    txtOrderPrefix = ""
End If

Temp_SP_Cr_No = "CROtmp"
btnsave.Enabled = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsTmp = Nothing
Set rsDfltAdrsCode = Nothing
Set rsDeliveryAddress = Nothing
Set rsCredits = Nothing
Set rsCRNo = Nothing
Set rsInvProdList = Nothing
Set rsInvSizeList = Nothing
End Sub

Private Sub grdCredit_DblClick()
'SPCRMode = "E"
'rsCredits.MoveFirst
'rsCredits.Move grdCredit.Row - 1
'SPCRDet.Show vbModal
'PopulateCreditGrid

End Sub

Private Sub grdSPInv_DblClick()
If Trim(cmbCRReasons) = "" Then
    MsgBox "Please select a reason first", vbOKOnly, "Required data"
    cmbCRReasons.SetFocus
    Exit Sub
End If
If Trim(txtAdviceNote) = "" Then
    MsgBox "Please enter an advice note number first", vbOKOnly, "Required Data"
    txtAdviceNote.SetFocus
    Exit Sub
End If
SPCRMode = "A"
grdSPInv.Col = 1
rsInvSizeList.MoveFirst
rsInvSizeList.Move grdSPInv.Row - 1
SPCRSeqno = SPCRSeqno + 1
SPCROrdDet.Show vbModal
cmbCRReasons.Enabled = False
txtAdviceNote.Enabled = False
cmbCustomers.Enabled = False
PopulateCreditGrid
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
Dim rsOD As Recordset
cmbCustomers.Enabled = False
cmbProducts.Clear
grdSPInv.Clear

'Check/set discount percent field against order discount
qsql = "SELECT * FROM tmp_spcrdettmp ORDER BY applyto,seqno"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
qsql = "SELECT spdisc FROM dbo_sop_header WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtSPInvNo) + "'"
Set rsOD = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsOD.EOF And rsOD.BOF Then
    MsgBox "Cannot find the order header", vbOKOnly, "Missing Data"
    Exit Sub
End If
If rsCredits.EOF And rsCredits.BOF Then
    'There are no rows on the credit note, so set txtDiscPerc
    txtDiscPerc = Format(rsOD!SPdisc, "######0.00")
    If Val(txtDiscPerc) <> 0 Then
        MsgBox "This deal has settlement discount at " + Format(txtDiscPerc, "####0.00") + "%"
    End If
Else
    'There are rows on the credit note, so check txtDiscPerc against sop_header.spdisc
    If CCur(txtDiscPerc) <> CCur(rsOD!SPdisc) Then
        MsgBox "You have already added rows with " + txtDiscPerc + "% discount, you cannot add rows with a different discount level.", vbOKOnly, "Cannot add row"
        Exit Sub
    End If
End If

'Populate product list
qsql = "SELECT DISTINCT dbo_sop_header.orderno,line,description1 FROM dbo_sop_lines,dbo_sop_header WHERE " & _
    "dbo_sop_lines.orderno=dbo_sop_header.orderno AND " & _
    "customer='" + Left(cmbCustomers, 10) + "' AND " & _
    "comment_no=0 AND " & _
    "dbo_sop_header.orderno='" + Trim(txtOrderPrefix) + Trim(txtSPInvNo) + "' AND dbo_sop_header.branch='" + gstrBranchNumber + "'" & _
    " ORDER BY description1"
Set rsInvProdList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        
If rsInvProdList.BOF And rsInvProdList.EOF Then
    MsgBox "Couldn't find any lines for this order", vbOKOnly, "Missing Data"
    Exit Sub
End If

cmbProducts.Clear
rsInvProdList.MoveLast
rsInvProdList.MoveFirst
Do While Not rsInvProdList.EOF
    cmbProducts.AddItem rsInvProdList!description1 + "  " + Trim(rsInvProdList!Orderno) + "        " + Trim(Str(rsInvProdList!Line))
    rsInvProdList.MoveNext
Loop


End Sub

Sub populateSPgrid()

Dim CallOffStr As String

CallOffStr = "9" + Trim(Str(DatePart("yyyy", Now()))) + Trim(Str(DatePart("m", Now()))) + Trim(Str(DatePart("d", Now())))
glngCallOffNo = Val(CallOffStr)

grdSPInv.Clear

qsql = "SELECT dbo_sop_lines.*,dbo_sop_header.ordertype,dbo_sop_header.supplier, " & _
        "dbo_sop_header.works,dbo_sop_header.spcurncyid,dbo_sop_header.buyers_order, " & _
        "dbo_sop_header.salesperson1,dbo_sop_header.salesperson2,dbo_sop_header.salesperson3, " & _
        "dbo_sop_header.shipmthd,dbo_sop_header.origincountry,dbo_sop_header.vehicletype " & _
        " FROM dbo_sop_lines,dbo_sop_header WHERE " & _
        "dbo_sop_lines.orderno='" + Trim(txtOrderPrefix) + Trim(txtSPInvNo) + "' AND " & _
        "dbo_sop_lines.line=" + txtProdLine + " AND comment_no=0 AND " & _
        "dbo_sop_lines.orderno=dbo_sop_header.orderno" & _
        " ORDER BY dbo_sop_lines.line"
Set rsInvSizeList = dbCM.OpenRecordset(qsql, dbOpenSnapshot) 'dbSQLPassThrough
    
If rsInvSizeList.BOF And rsInvSizeList.EOF Then Exit Sub
rsInvSizeList.MoveLast

If rsInvSizeList.RecordCount > 0 Then
    grdSPInv.AllowUserResizing = flexResizeColumns
    grdSPInv.Rows = rsInvSizeList.RecordCount + 1
    grdSPInv.FixedRows = 1
    grdSPInv.Cols = 6
    grdSPInv.ColWidth(0) = 1000
    grdSPInv.ColWidth(1) = 1200
    grdSPInv.ColWidth(2) = 1000
    grdSPInv.ColWidth(3) = 1200
    grdSPInv.ColWidth(4) = 1000
    grdSPInv.ColWidth(5) = 1400
    
    grdSPInv.Row = 0
    grdSPInv.Col = 0
    grdSPInv.Text = "Order No"
    grdSPInv.Col = 1
    grdSPInv.Text = "Call Off"
    grdSPInv.Col = 2
    grdSPInv.CellAlignment = 0
    grdSPInv.Text = "Qty"
    grdSPInv.Col = 3
    grdSPInv.Text = "SP Unit Price"
    grdSPInv.Col = 4
    grdSPInv.Text = "Per"
    grdSPInv.Col = 5
    grdSPInv.Text = "SP Line Value"

    grdRow = 0
    rsInvSizeList.MoveFirst
    Do While Not rsInvSizeList.EOF
        grdRow = grdRow + 1
        grdSPInv.Row = grdRow
        grdSPInv.Col = 0
        grdSPInv.Text = Trim(rsInvSizeList!Orderno)
        grdSPInv.Col = 1
        grdSPInv.Text = Trim(CallOffStr)
        grdSPInv.Col = 2
        grdSPInv.Text = Format(rsInvSizeList!qty, "######0.000")
        grdSPInv.Col = 3
        grdSPInv.Text = Format(rsInvSizeList!SPGBP, "########0.00")
        grdSPInv.Col = 4
        grdSPInv.Text = Trim(rsInvSizeList!SPPer)
        grdSPInv.Col = 5
        grdSPInv.Text = Format(price(rsInvSizeList!qty, rsInvSizeList!SPGBP, rsInvSizeList!SPPer), "########0.00")
        
        rsInvSizeList.MoveNext
    Loop

End If

End Sub


Sub PopulateCreditGrid()

Dim nval As Currency

nval = 0

grdCredit.Clear

qsql = "SELECT * FROM tmp_spcrdettmp ORDER BY applyto,seqno"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
    
If rsCredits.BOF And rsCredits.EOF Then
Else
    rsCredits.MoveLast
    
    If rsCredits.RecordCount > 0 Then
        grdCredit.AllowUserResizing = flexResizeColumns
        grdCredit.SelectionMode = flexSelectionByRow
        grdCredit.Rows = rsCredits.RecordCount + 1
        grdCredit.FixedRows = 1
        grdCredit.Cols = 8
        grdCredit.ColWidth(0) = 1000
        grdCredit.ColWidth(1) = 1000
        grdCredit.ColWidth(2) = 1000
        grdCredit.ColWidth(3) = 1000
        grdCredit.ColWidth(4) = 1000
        grdCredit.ColWidth(5) = 1200
        grdCredit.ColWidth(6) = 1000
        grdCredit.ColWidth(7) = 1200
        
        grdCredit.Row = 0
        grdCredit.Col = 0
        grdCredit.Text = "TM Invoice No"
        grdCredit.Col = 1
        grdCredit.Text = "Order No"
        grdCredit.Col = 2
        grdCredit.Text = "Call Off"
        grdCredit.Col = 3
        grdCredit.Text = "Plot"
        grdCredit.Col = 4
        grdCredit.CellAlignment = 0
        grdCredit.Text = "Qty"
        grdCredit.Col = 5
        grdCredit.Text = "SP Unit Price"
        grdCredit.Col = 6
        grdCredit.Text = "Per"
        grdCredit.Col = 7
        grdCredit.Text = "SP Line Value"
    
        grdRow = 0
        rsCredits.MoveFirst
        Do While Not rsCredits.EOF
            grdRow = grdRow + 1
            grdCredit.Row = grdRow
            grdCredit.Col = 0
            grdCredit.Text = Trim(rsCredits!applyto)
            grdCredit.Col = 1
            grdCredit.Text = Trim(rsCredits!Orderno)
            grdCredit.Col = 2
            grdCredit.Text = Trim(Str(rsCredits!coff_no))
            grdCredit.Col = 3
            grdCredit.Text = IIf(IsNull(rsCredits!Plot), "", rsCredits!Plot)
            grdCredit.Col = 4
            grdCredit.Text = Format(rsCredits!qty, "######0.000")
            grdCredit.Col = 5
            grdCredit.Text = Format(rsCredits!SPGBP, "########0.00")
            grdCredit.Col = 6
            grdCredit.Text = Trim(rsCredits!Per)
            grdCredit.Col = 7
            grdCredit.Text = Format(rsCredits!SPLineValGBP, "########0.00")
            nval = nval + CCur(Format(rsCredits!SPLineValGBP, "#########0.00"))
            rsCredits.MoveNext
        Loop
    
    End If
End If

txtInvGoods = Format(nval, "##########0.00")
txtDiscVal = Format((CCur(txtDiscPerc) / 100) * CCur(txtInvGoods), "########0.00")
txtTaxRoot = Format(CCur(txtInvGoods) - CCur(txtDiscVal), "########0.00")

End Sub

