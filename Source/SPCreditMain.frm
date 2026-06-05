VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form SPCreditMain 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Enter SP Credit Note - from Invoice"
   ClientHeight    =   7380
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13290
   Icon            =   "SPCreditMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   13290
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtSPCurncyID 
      Appearance      =   0  'Flat
      Height          =   288
      Left            =   4200
      Locked          =   -1  'True
      TabIndex        =   35
      TabStop         =   0   'False
      Top             =   3360
      Width           =   492
   End
   Begin VB.TextBox txtSettlementDiscount 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   2280
      TabIndex        =   34
      Top             =   3360
      Width           =   975
   End
   Begin VB.TextBox txtSupplierCode 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   240
      TabIndex        =   33
      Top             =   3360
      Width           =   1815
   End
   Begin VB.TextBox txtInvGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin VB.TextBox txtDiscPerc 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   7020
      Width           =   1335
   End
   Begin VB.TextBox txtDiscVal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3840
      TabIndex        =   25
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
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   7020
      Width           =   1335
   End
   Begin VB.TextBox txtCRTax 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   6120
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtVatRate 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   11400
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   3960
      Width           =   735
   End
   Begin VB.TextBox txtVatCode 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Left            =   9720
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   3960
      Width           =   1575
   End
   Begin VB.CommandButton btnDel 
      Cancel          =   -1  'True
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   11520
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   3360
      Width           =   1575
   End
   Begin VB.CommandButton btnComments 
      Caption         =   "&Edit Comments to Customer"
      Height          =   495
      Left            =   9480
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1515
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save Credit Note"
      Height          =   495
      Left            =   11040
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1995
   End
   Begin VB.TextBox txtSPInvNo 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1920
      MaxLength       =   10
      TabIndex        =   14
      Top             =   3960
      Width           =   1815
   End
   Begin VB.ComboBox cmbProducts 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   5895
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   3960
      Width           =   3735
   End
   Begin VB.TextBox txtProdLine 
      Height          =   285
      Left            =   7800
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   6720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton btnListInv 
      Height          =   280
      Left            =   3840
      Picture         =   "SPCreditMain.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3960
      Width           =   280
   End
   Begin VB.TextBox txtdealno 
      Height          =   285
      Left            =   8760
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   6720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      ItemData        =   "SPCreditMain.frx":09EC
      Left            =   7440
      List            =   "SPCreditMain.frx":09F9
      Style           =   2  'Dropdown List
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   480
      Width           =   1815
   End
   Begin VB.ComboBox cmbCRReasons 
      Height          =   315
      ItemData        =   "SPCreditMain.frx":0A28
      Left            =   960
      List            =   "SPCreditMain.frx":0A38
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   480
      Width           =   4575
   End
   Begin VB.CommandButton btncancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   12120
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   120
      Width           =   855
   End
   Begin VB.ComboBox cmbCustomers 
      Appearance      =   0  'Flat
      Height          =   288
      Left            =   960
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4572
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
      Height          =   2295
      Left            =   120
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   960
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   4048
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdSPInv 
      Height          =   2295
      Left            =   120
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   4320
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   4048
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.Label Label5 
      Caption         =   "Currency"
      Height          =   255
      Left            =   3360
      TabIndex        =   36
      Top             =   3360
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Total Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   32
      Top             =   6720
      Width           =   1695
   End
   Begin VB.Label Label6 
      Caption         =   "Discount %"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   7080
      Width           =   1695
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
   Begin VB.Label Label8 
      Caption         =   "Discounted Goods Value"
      Height          =   255
      Left            =   2700
      TabIndex        =   29
      Top             =   7080
      Width           =   2175
   End
   Begin VB.Label Label11 
      Caption         =   "Tax Value"
      Height          =   255
      Left            =   5280
      TabIndex        =   28
      Top             =   6720
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   13080
      Y1              =   3840
      Y2              =   3840
   End
   Begin VB.Label Label9 
      Caption         =   "SP Invoice No"
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   3960
      Width           =   1695
   End
   Begin VB.Label Label4 
      Caption         =   "Product Line"
      Height          =   255
      Left            =   4680
      TabIndex        =   15
      Top             =   3960
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Address"
      Height          =   255
      Left            =   6120
      TabIndex        =   8
      Top             =   480
      Width           =   1215
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   840
      Y2              =   840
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
Attribute VB_Name = "SPCreditMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload SPCreditMain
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
'MJB ADDED FOLLOWING 21/12/99
WHAT_CREDIT_LIST = "SPCREDITMAIN"
SPCrList.Show vbModal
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


    If Format(txtDocDate, gconstDDMMYYYY) > gdteSLPeriod2EndDate Or Format(txtDocDate, gconstDDMMYYYY) < gdteSLPeriod1StartDate Then
        MsgBox "The credit note date must be between " + Str(gdteSLPeriod1StartDate) + " and " + Str(gdteSLPeriod2EndDate), vbOKOnly, "Invalid Date"
        Exit Sub
    End If
    
' check VAT code is valid
If Not VATCodeIsValid(txtVATCode, "RM") Then
    MsgBox txtVATCode, , "Invalid VAT Code"
    Exit Sub
End If


NoteMustBeDone = True
SPCRCom.Show vbModal
btnsave.Enabled = False
rsCredits.MoveFirst

Set_Credit_Note_Number:
    Call getSysNos(gconstSPCR & gstrBranchNumber)
    If Not OK Then Exit Sub
    Call incrementSysNos(gconstSPCR & gstrBranchNumber)
    Temp_SP_Cr_No = "CR" & rsSysNos!numval
    If Not SPInvoiceIsUnique(Temp_SP_Cr_No) Then
        GoTo Set_Credit_Note_Number
    End If

' PPD2015
txtDiscVal = Format((CCur(txtDiscPerc) / 100) * CCur(txtInvGoods), "########0.00")
txtTaxRoot = Format(CCur(txtInvGoods) - CCur(txtDiscVal), "########0.00")
txtCRTax = Format(CCur(txtTaxRoot) * (CCur(txtVATRate) / 100), "########0.00")

'Create SPCRHeadtmp record
TSQL = "INSERT INTO dbo_SPCRHeadtmp (Branch,TMInvoiceNo,AdviceNote,TMInvoiceDate," & _
    "DeliveryDate,Customer,DelAddrCode,InvAddrCode,NetValue,NonDiscValue,TaxValue," & _
    "GrossValue,Printed,TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,SPBatchNo" & _
    ",Reason,crdiscperc,crdiscval,SPCurncyID,SPexchRate,SPexchDate,SPexchTime1,SPRateType,SPRateID) VALUES (" & _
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
    Format(txtDiscVal, "########0.00") + "," & _
    "'" & txtSPCurncyID & "',"
    If Trim(txtSPCurncyID) <> gconstGBP Then
            TSQL = TSQL & "'" & rsExchRate!xchgrate & "','" & rsExchRate!exchdate & "','" & rsExchRate!TIME1 & "','" & gstrExRateType & "','" & rsExchRate!exgtblid & "')"
    Else
            TSQL = TSQL & "' ',' ',' ',' ',' ')"
    End If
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
    
If MsgBox("Raise BP - now?", vbYesNo, "Raise BP Debit?") = vbYes Then
    BPDBCalled = True
    bpDebitScreenCalled = False
    DebitFromSvc = False
    DoEvents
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
    BPDebitMain.Show vbModal
End If


Unload SPCreditMain
End Sub

Private Sub cmbAddress_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
btnListInv_Click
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
Set rsDfltAdrsCode = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

qsql = "SELECT adrscode FROM RM00102 WHERE custnmbr='" + Left(cmbCustomers, 10) + "' ORDER BY adrscode"
Set rsDeliveryAddress = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
cmbAddress.Clear
'rsDeliveryAddress.MoveLast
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
    
    'MsgBox Trim(cmbProducts)
    
    txtProdLine = Trim(Right(cmbProducts, 5))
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
            cmbCustomers.AddItem Trim(rsAllCustomers!CUSTNMBR) & "  " & Trim(rsAllCustomers!custname)
          End If
    rsAllCustomers.MoveNext
    Loop
End If

qsql = "SELECT * FROM tmp_spcrdettmp ORDER BY applyto,seqno"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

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
SPCRMode = "A"
grdSPInv.Col = 1
rsInvSizeList.MoveFirst
rsInvSizeList.Move grdSPInv.Row - 1

'Check/set discount percent field against invoice line's order discount
' PPD2015
qsql = "SELECT * FROM tmp_spcrdettmp ORDER BY applyto,seqno"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
qsql = "SELECT spdisc FROM dbo_sop_header WHERE orderno='" + Trim(rsInvSizeList!Orderno) + "'"
Set rsOD = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsOD.EOF And rsOD.BOF Then
    MsgBox "Cannot find the order header", vbOKOnly, "Missing Data"
    Exit Sub
End If
If rsCredits.EOF And rsCredits.BOF Then
    'There are no rows on the credit note, so set txtDiscPerc
    txtDiscPerc = Format(rsOD!SPdisc, "######0.00")
    If Val(txtDiscPerc) <> 0 Then
        MsgBox "The deal for this row has settlement discount at " + Format(txtDiscPerc, "####0.00") + "%", vbInformation
    End If
Else
    'There are rows on the credit note, so check txtDiscPerc against sop_header.spdisc
    If CCur(txtDiscPerc) <> CCur(rsOD!SPdisc) Then
        MsgBox "You have already added rows with " + txtDiscPerc + "% discount, you cannot add rows with a different discount level.", vbOKOnly, "Cannot add row"
        Exit Sub
    End If
End If

SPCRDet.Show vbModal
cmbCRReasons.Enabled = False
PopulateCreditGrid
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

    If cmbCRReasons.ListIndex = -1 Then
        MsgBox "Please choose a reason for the Credit Note", , "Cannot proceed"
        cmbCRReasons.SetFocus
        txtSPInvNo.Tag = ""
        Exit Sub
    End If
     
    If txtSPInvNo.Tag <> txtSPInvNo.Text Then
        PopulateProductList
    End If

' Warn if Credit Notes already exist for this Invoice

    Set rsTmp = Nothing
    qsql = "SELECT TMINVOICENO FROM dbo_spcrdet WHERE APPLYTO = '" & Trim(txtSPInvNo) & " '"
    Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsTmp.BOF And rsTmp.EOF Then Exit Sub
    rsTmp.MoveFirst
loop1:
    If rsTmp.EOF Then Exit Sub
        MsgBox Trim(rsTmp!TMInvoiceNo), , "This invoice already has credit note "
        rsTmp.MoveNext
    GoTo loop1
    
End Sub

Sub PopulateProductList()
Dim LongString As String * 60
Dim strLong As String * 60
cmbCustomers.Enabled = False
cmbProducts.Clear
grdSPInv.Rows = 0
grdSPInv.Clear

' Get the invoice header record

Call getSiHead(txtSPInvNo)
If Not OK Then GoTo clear_invoice

If Len(Trim(txtSPCurncyID)) = 0 Then
  ' first invoice being clicked
  txtSPCurncyID = rsSiHead!spCurncyID
Else
  ' check currencies match
  If Trim(txtSPCurncyID) <> Trim(rsSiHead!spCurncyID) Then
    MsgBox rsSiHead!spCurncyID, , "You cant select an invoice in a different currency"
    Exit Sub
  End If
End If

' foreign currency credit note ?
If Trim(txtSPCurncyID) <> gconstGBP Then

    ' find the exchange rate that applied on invoice date
    'gstrExRateType = Trim(rsCustomer!RATETPID)

    '***********************************************************************
    ' Always override rate type setting on customer record with average
    gstrExRateType = gconstAVERAGE
    '***********************************************************************
  
    ' get=ExchRate will return ok=false if the document date falls outside any exchange rate record
    Call getExchRate(txtSPCurncyID, gstrExRateType, CDate(txtDocDate))
    If Not OK Then Exit Sub
  
End If

' Invoice may have been entered manually - check that the invoice is for correct customer
If Left(cmbCustomers, 10) <> Trim(rsSiHead!customer) Then
  MsgBox "Invoice " & txtSPInvNo & " is for a different customer", , "Please choose another invoice"
  GoTo clear_invoice
End If

' Dont know supplier code at this stage

' check that the settlement discount is the same as invoices already selected
' as only 1 applies to whole credit note

If Len(Trim(txtSettlementDiscount)) = 0 Then
  ' first invoice being clicked so store it
  txtSettlementDiscount = rsSiHead!DiscPerc
Else
  ' check same settlement discount
  If Trim(txtSettlementDiscount) <> Trim(rsSiHead!DiscPerc) Then
    MsgBox rsSiHead!settdiscperc, , "You cant select an invoice with a different settlement discount"
    GoTo clear_invoice
  End If
End If

' Populate VAT Code & Rate OR check VAT Code is the same as the first invoice

If Len(Trim(txtVATCode)) = 0 Then
  ' first invoice being clicked so populate VAT boxes
  ' from 27/11/2008 the VAT code always matches the invoice
  txtVATCode = rsSiHead!TXDTLID
  txtVATRate = getVatRate(txtVATCode)
Else
  ' check VAT codes match
  If Trim(txtVATCode) <> Trim(rsSiHead!TXDTLID) Then
    MsgBox rsSiHead!TXDTLID, , "You cant select an invoice with a different VAT Code"
    GoTo clear_invoice
  End If
End If

' rsDeliveryAddress was populated in customer_click
If Trim(rsSiHead!invaddrcode) = gconstFROMHEADER Then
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
    cmbAddress.AddItem (Trim(rsSiHead!invaddrcode))
    cmbAddress = Trim(rsSiHead!invaddrcode)
End If
    
' Populate product list for this invoice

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
    
    LongString = rsInvProdList!Desc1
    strLong = LongString
    cmbProducts.AddItem strLong + "  " + Trim(rsInvProdList!Orderno) + "        " + Trim(Str(rsInvProdList!Line))
    rsInvProdList.MoveNext
Loop

Exit Sub

clear_invoice:

' clear out all boxes populate for this invoice
cmbProducts.Clear
txtSPInvNo.Tag = gconstEmptyString
txtSPInvNo = gconstEmptyString

End Sub

Sub populateSPgrid()

grdSPInv.Clear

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
    grdSPInv.AllowUserResizing = flexResizeColumns
    grdSPInv.Rows = rsInvSizeList.RecordCount + 1
    grdSPInv.FixedRows = 1
    grdSPInv.Cols = 7
    grdSPInv.ColWidth(0) = 1000
    grdSPInv.ColWidth(1) = 1000
    grdSPInv.ColWidth(2) = 1000
    grdSPInv.ColWidth(3) = 1000
    grdSPInv.ColWidth(4) = 1300
    grdSPInv.ColWidth(5) = 1000
    grdSPInv.ColWidth(6) = 1400
    
    grdSPInv.Row = 0
    grdSPInv.Col = 0
    grdSPInv.Text = "Order No"
    grdSPInv.Col = 1
    grdSPInv.Text = "Call Off"
    grdSPInv.Col = 2
    grdSPInv.Text = "Plot"
    grdSPInv.Col = 3
    grdSPInv.CellAlignment = 0
    grdSPInv.Text = "Qty"
    grdSPInv.Col = 4
    grdSPInv.Text = "SP Unit Price (" & getCurrencySymbol(txtSPCurncyID) & ")"
    grdSPInv.Col = 5
    grdSPInv.Text = "Per"
    grdSPInv.Col = 6
    grdSPInv.Text = "SP Line Value (" & getCurrencySymbol(txtSPCurncyID) & ")"

    grdRow = 0
    rsInvSizeList.MoveFirst
    Do While Not rsInvSizeList.EOF
        grdRow = grdRow + 1
        grdSPInv.Row = grdRow
        grdSPInv.Col = 0
        grdSPInv.Text = Trim(rsInvSizeList!Orderno)
        grdSPInv.Col = 1
        grdSPInv.Text = Trim(Str(rsInvSizeList!coff_no))
        grdSPInv.Col = 2
        grdSPInv.Text = IIf(IsNull(rsInvSizeList!Plot), "", (rsInvSizeList!Plot))
        grdSPInv.Col = 3
        grdSPInv.Text = Format(rsInvSizeList!qty, "######0.000")
        grdSPInv.Col = 4
        If txtSPCurncyID = gconstGBP Then
            grdSPInv.Text = Format(rsInvSizeList!SPGBP, "########0.00")
        Else
            grdSPInv.Text = Format(rsInvSizeList!SPEUR, "########0.00")
        End If
        grdSPInv.Col = 5
        grdSPInv.Text = Trim(rsInvSizeList!Per)
        grdSPInv.Col = 6
        If txtSPCurncyID = gconstGBP Then
            grdSPInv.Text = Format(rsInvSizeList!SPLineValGBP, "########0.00")
        Else
            grdSPInv.Text = Format(rsInvSizeList!SPLineValEUR, "########0.00")
        End If
        
        rsInvSizeList.MoveNext
    Loop

End If

End Sub


Sub PopulateCreditGrid()

Dim nval As Currency

nval = 0

grdCredit.Clear

qsql = "SELECT * FROM tmp_spcrdettmp WHERE branch='" + gstrBranchNumber + "' ORDER BY applyto,seqno"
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
        grdCredit.ColWidth(0) = 1200
        grdCredit.ColWidth(1) = 1000
        grdCredit.ColWidth(2) = 1000
        grdCredit.ColWidth(3) = 1000
        grdCredit.ColWidth(4) = 1000
        grdCredit.ColWidth(5) = 1300
        grdCredit.ColWidth(6) = 1000
        grdCredit.ColWidth(7) = 1400
        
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
        grdCredit.Text = "SP Unit Price (" & getCurrencySymbol(txtSPCurncyID) & ")"
        grdCredit.Col = 6
        grdCredit.Text = "Per"
        grdCredit.Col = 7
        grdCredit.Text = "SP Line Value (" & getCurrencySymbol(txtSPCurncyID) & ")"
    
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
            If txtSPCurncyID = "GBP" Then
                grdCredit.Text = Format(rsCredits!SPGBP, "########0.00")
            Else
                grdCredit.Text = Format(rsCredits!SPEUR, "########0.00")
            End If
            grdCredit.Col = 6
            grdCredit.Text = Trim(rsCredits!Per)
            grdCredit.Col = 7
            If txtSPCurncyID = "GBP" Then
                grdCredit.Text = Format(rsCredits!SPLineValGBP, "########0.00")
                nval = nval + CCur(Format(rsCredits!SPLineValGBP, "#########0.00"))
            Else
                grdCredit.Text = Format(rsCredits!SPLineValEUR, "########0.00")
                nval = nval + CCur(Format(rsCredits!SPLineValEUR, "#########0.00"))
            End If
            rsCredits.MoveNext
        Loop
    
    End If
End If

txtInvGoods = Format(nval, "##########0.00")
' PPD2015
txtDiscVal = Format((CCur(txtDiscPerc) / 100) * CCur(txtInvGoods), "########0.00")
txtTaxRoot = Format(CCur(txtInvGoods) - CCur(txtDiscVal), "########0.00")

End Sub
