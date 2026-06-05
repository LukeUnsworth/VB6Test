VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPDebitDeleteMain 
   Caption         =   "Delete Old Debit Note"
   ClientHeight    =   6810
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11550
   Icon            =   "BPDebitDeleteMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6810
   ScaleWidth      =   11550
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbTaxes 
      Height          =   315
      Left            =   4980
      Style           =   2  'Dropdown List
      TabIndex        =   34
      TabStop         =   0   'False
      Top             =   480
      Visible         =   0   'False
      Width           =   1755
   End
   Begin VB.TextBox txtNetvalue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H0080FFFF&
      Height          =   285
      Left            =   6360
      TabIndex        =   28
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtTaxvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   8040
      TabIndex        =   27
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtGrossvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   9795
      TabIndex        =   26
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtDiscPerc 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3240
      TabIndex        =   25
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtDiscValue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   4680
      TabIndex        =   24
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtOrigNetval 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1440
      TabIndex        =   23
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton btnDelLine 
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   9480
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   3360
      Width           =   2055
   End
   Begin VB.TextBox txtTaxCode 
      Height          =   285
      Left            =   4320
      TabIndex        =   20
      Text            =   "Text1"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox txtTaxRate 
      Height          =   285
      Left            =   2280
      TabIndex        =   19
      Text            =   "Text1"
      Top             =   6480
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox txtCreditNoteNo 
      Height          =   285
      Left            =   1980
      MaxLength       =   10
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   480
      Visible         =   0   'False
      Width           =   2115
   End
   Begin VB.ComboBox cmbDeals 
      Height          =   315
      Left            =   840
      Style           =   2  'Dropdown List
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   3360
      Width           =   2655
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10200
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   120
      Width           =   855
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save and post transaction"
      Height          =   495
      Left            =   9480
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   6240
      Width           =   2055
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   315
      Left            =   1980
      Style           =   2  'Dropdown List
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   4755
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   255
      Left            =   8400
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdDebits 
      Height          =   1815
      Left            =   120
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   3960
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdCredits 
      Height          =   1815
      Left            =   120
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   1560
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSMask.MaskEdBox txtCredNet 
      Height          =   255
      Left            =   3840
      TabIndex        =   11
      Top             =   5880
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtCredTax 
      Height          =   255
      Left            =   6600
      TabIndex        =   12
      Top             =   5880
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtCredGross 
      Height          =   255
      Left            =   9480
      TabIndex        =   13
      Top             =   5880
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin VB.Label Label5 
      Caption         =   "Tax Code"
      Height          =   255
      Left            =   4140
      TabIndex        =   35
      Top             =   540
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "Nett"
      Height          =   255
      Left            =   1080
      TabIndex        =   22
      Top             =   960
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   255
      Left            =   7680
      TabIndex        =   33
      Top             =   960
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   255
      Left            =   9240
      TabIndex        =   32
      Top             =   960
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label15 
      Caption         =   "Dsc %"
      Height          =   255
      Left            =   2760
      TabIndex        =   31
      Top             =   960
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label17 
      Caption         =   "Discount"
      Height          =   255
      Left            =   3960
      TabIndex        =   30
      Top             =   960
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label19 
      Caption         =   "Total"
      Height          =   255
      Left            =   5880
      TabIndex        =   29
      Top             =   960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label12 
      Caption         =   "Supplier's Credit Note No"
      Height          =   255
      Left            =   60
      TabIndex        =   18
      Top             =   540
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Label Label11 
      Caption         =   "Values Generated:"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   5880
      Width           =   1575
   End
   Begin VB.Label Label10 
      Caption         =   "Nett"
      Height          =   255
      Left            =   3240
      TabIndex        =   16
      Top             =   5880
      Width           =   735
   End
   Begin VB.Label Label9 
      Caption         =   "VAT"
      Height          =   255
      Left            =   6240
      TabIndex        =   15
      Top             =   5880
      Width           =   735
   End
   Begin VB.Label Label4 
      Caption         =   "Gross"
      Height          =   255
      Left            =   8880
      TabIndex        =   14
      Top             =   5880
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Order No"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   3360
      Width           =   735
   End
   Begin VB.Line Line3 
      X1              =   120
      X2              =   11520
      Y1              =   1320
      Y2              =   1320
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   11520
      Y1              =   3840
      Y2              =   3840
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11520
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label3 
      Caption         =   "Deletion Date"
      Height          =   255
      Left            =   7080
      TabIndex        =   6
      Top             =   180
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   0
      TabIndex        =   5
      Top             =   180
      Width           =   735
   End
End
Attribute VB_Name = "BPDebitDeleteMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload BPDebitDeleteMain
End Sub

Private Sub btnDelLine_Click()
If rsCredits.BOF And rsCredits.EOF Then Exit Sub
txtCredNet = Format(0, "########0.00")
txtCredTax = Format(0, "########0.00")
txtCredGross = Format(0, "########0.00")
txtOrigNetval = Format(txtCredNet, "########0.00")
txtDiscPerc = Format(0, "######0.00")
txtDiscValue = Format(0, "########0.00")
txtNetValue = Format(txtCredNet, "########0.00")
txtTaxvalue = Format(txtCredTax, "#########0.00")
txtGrossValue = Format(txtCredGross, "########0.00")

rsCredits.MoveLast
rsCredits.Delete
rsCredits.MoveFirst
grdCredits.Clear
PopulateCreditGrid
End Sub

Private Sub btnsave_Click()

' 22/9/2008 Routine fundamentally changed to become a housekeeping routine only

' Normally expected to be run months/years after the Debit Note has been processed thru Dynamics

' Only job now is to mark the Debit Note as reversed in dbo_bpdbcrdet.

' rscredits is the recordset of debit notes in the top combo

rsCredits.MoveFirst
Do While Not rsCredits.EOF
        
        
    TSQL = "UPDATE dbo_bpdbcrdet SET reversed=1 WHERE " & _
        "branch='" + rsCredits!branch + "' AND " & _
        "intinvno='" + rsCredits!DebitRef + "' AND " & _
        "advicenote='" + rsCredits!AdviceNote + "' AND " & _
        "orderno='" + rsCredits!Orderno + "' AND " & _
        "line=" + Str(rsCredits!Line) + " AND " & _
        "rev='" + rsCredits!Rev + "' AND " & _
        "coff_no=" + Str(rsCredits!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsCredits!COFF_Suffix) + " AND " & _
        "seqno=" + Str(rsCredits!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

    rsCredits.MoveNext
Loop

RestartForm
cmbDeals.Clear

Exit Sub

'*********************************************************************************************

If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid date", vbOKOnly, "Bad Data"
    txtDocDate.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtNetValue) Or Not IsNumeric(txtTaxvalue) Or Not IsNumeric(txtGrossValue) Then
    MsgBox "A numeric field has non numeric data inside", vbOKOnly, "Bad data"
    Exit Sub
End If

If Format(txtNetValue, "########0.00") - Format(txtCredNet, "########0.00") <> 0 Then
    MsgBox "The Nett does not equal the total goods, cannot save", vbOKOnly, "Uneven debit note"
    txtNetValue.SetFocus
    Exit Sub
End If

If CCur(txtTaxvalue) + CCur(txtNetValue) + CCur(txtGrossValue) = 0 Then
    MsgBox "Cannot save with no value", vbOKOnly, "Required data"
    Exit Sub
End If

If Trim(cmbTaxes) = "" Then
    MsgBox "There is no tax code selected", vbOKOnly, "Required data"
    cmbTaxes.SetFocus
    Exit Sub
End If

OldInvoiceDate = txtDocDate


    If Format(txtDocDate, gconstDDMMYYYY) > PLEndDate Then
        MsgBox "The credit note date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
        Exit Sub
    End If
    
    If Format(txtDocDate, gconstDDMMYYYY) < PLStartDate Then
        If MsgBox("This old credit note date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
            txtDocDate = PLStartDate
        Else
            Exit Sub
        End If
    End If
        
qsql = "SELECT numval FROM dbo_sysnos WHERE numcode='TMPBPCR'"
Set rsNos = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsNos.BOF And rsNos.EOF Then
    MsgBox "Cannot find SYSNOS record for TMPBPCR. Cannot create Credit Notes", vbOKOnly, "Setup Problem"
    Exit Sub
Else
    Temp_BP_Cr_No = "DCR" + Trim(Str(rsNos!numval))
    txtCreditNoteNo = Temp_BP_Cr_No
    TSQL = "UPDATE dbo_sysnos SET numval=" + Str(rsNos!numval + 1) + " WHERE numcode='TMPBPCR'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If

qsql = "SELECT numval FROM dbo_sysnos WHERE numcode='BPRV'"
Set rsNos = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsNos.BOF And rsNos.EOF Then
    MsgBox "Cannot find SYSNOS record for BPRV. Cannot create Reversals", vbOKOnly, "Setup Problem"
    Exit Sub
Else
    gstrNewDebitNoteNo = "RV" + Trim(Str(rsNos!numval))
    TSQL = "UPDATE dbo_sysnos SET numval=" + Str(rsNos!numval + 1) + " WHERE numcode='BPRV'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If

' 11/08/10 populate cmbtaxes with all tax codes

For i = 1 To UBound(garrTaxCodes)
    If Trim(garrTaxCodes(i)) = "UKOUTPUT17.5" Then GoTo next_code ' replaced by UKOUTPUT17.5%
    If garrTXDTLTYP(i) <> 2 Then GoTo next_code
    cmbTaxes.AddItem Trim(garrTaxCodes(i))
    ' store the index for this tax rate so we can find the rate and actindex later
    cmbTaxes.ItemData(cmbTaxes.NewIndex) = i
next_code:
  
Next i

'Save record
txtCreditNoteNo.MaxLength = 16
txtCreditNoteNo = Trim(txtCreditNoteNo) + Left(cmbSupplier, 5)
btnsave.Enabled = False
retry_Dupecheck:
'Check if credit note number is now unique accross ledger
qsql = "SELECT cntrlnum FROM pm_key_mstr WHERE cntrlnum='" + Trim(txtCreditNoteNo) + "'"
Set rsunq = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsunq.EOF And rsunq.BOF) Then
    txtCreditNoteNo.MaxLength = 25
    txtCreditNoteNo = "x" + txtCreditNoteNo
    GoTo retry_Dupecheck
End If

ProcessDeletion
Unload BPDebitDeleteMain

End Sub

Private Sub chkFreeform_Click()
If chkFreeform.value = 0 Then
    cmbDeals.Enabled = True
    grdDebits.Enabled = True
Else
    cmbDeals.Enabled = False
    grdDebits.Enabled = False
End If

End Sub

Private Sub cmbDeals_Click()

qsql = "SELECT dbo_bpdbcrdet.*,invoicedate,reason FROM dbo_bpdbcrdet,dbo_bpdbcrhead WHERE " & _
    "dbo_bpdbcrhead.intinvno=dbo_bpdbcrdet.intinvno AND dbo_bpdbcrhead.supplier='" & _
    Left(cmbSupplier, 10) + "' AND reversed=0 and orderno='" + Trim(cmbDeals) + "'" & _
    " and doctype='D' AND reason<>'E' " & _
    "ORDER BY dbo_bpdbcrdet.intinvno,orderno,line,coff_no,coff_suffix"
    
Set rsDebits = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsDebits.BOF And rsDebits.EOF Then
    MsgBox "There are no outstanding debit notes for this deal", vbOKOnly, "No debit notes available"
    grdDebits.Clear
Else
    PopulateDebitGrid
End If
End Sub

Private Sub cmbDeals_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
cmbSupplier.SetFocus

End Sub

Private Sub cmbSupplier_Click()

If Trim(cmbSupplier) <> "" Then

    PopulateDealList
    
    
    
    If Len(Trim(txtDocDate)) = 0 Then txtDocDate = Format(Now, "dd/mm/yyyy")
    txtDocDate.SetFocus
End If

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtDocDate.SetFocus

End Sub

Private Sub cmbTaxes_Click()

Dim rsTaxes As Recordset
qsql = "SELECT txdtlpct FROM tx00201 WHERE taxdtlid='" + Trim(cmbTaxes) + "'"
Set rsTaxes = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTaxes.EOF And rsTaxes.BOF Then
    MsgBox "Cannot find details for that tax schedule!", vbOKOnly, "Missing Data"
    Exit Sub
End If
txtTaxRate = Format(rsTaxes!txdtlpct, "##########0.00")
txtTaxCode = Trim(cmbTaxes)
txtCredTax = CCur(txtCredNet) * (CCur(txtTaxRate) / 100)
txtCredGross = CCur(txtCredNet) + CCur(txtCredTax)
txtOrigNetval = Format(txtCredNet, "########0.00")
txtDiscPerc = Format(0, "######0.00")
txtDiscValue = Format(0, "########0.00")
txtNetValue = Format(txtCredNet, "########0.00")
txtTaxvalue = Format(txtCredTax, "#########0.00")
txtGrossValue = Format(txtCredGross, "########0.00")


End Sub

Private Sub cmbTaxes_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
cmbDeals.SetFocus

End Sub

Private Sub Form_Load()

If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        rsAllSuppliers.MoveNext
    Loop
End If
RestartForm

End Sub
Sub PopulateDebitGrid()
rsDebits.MoveLast
rsDebits.MoveFirst

grdDebits.SelectionMode = flexSelectionByRow
grdDebits.AllowUserResizing = flexResizeColumns
grdDebits.Rows = rsDebits.RecordCount + 1
grdDebits.FixedRows = 1
grdDebits.Cols = 12
grdDebits.ColWidth(0) = 900
grdDebits.ColWidth(1) = 1000
grdDebits.ColWidth(2) = 1000
grdDebits.ColWidth(3) = 900
grdDebits.ColWidth(4) = 1000
grdDebits.ColWidth(5) = 1000
grdDebits.ColWidth(6) = 1000
grdDebits.ColWidth(7) = 900
grdDebits.ColWidth(8) = 900
grdDebits.ColWidth(9) = 900
grdDebits.ColWidth(10) = 900
grdDebits.ColWidth(11) = 1000

grdDebits.Row = 0
grdDebits.Col = 0
grdDebits.Text = "Debit Note No"
grdDebits.Col = 1
grdDebits.Text = "Order No"
grdDebits.Col = 2
grdDebits.Text = "Advice Note"
grdDebits.Col = 3
grdDebits.Text = "Call Off"
grdDebits.Col = 4
grdDebits.Text = "BP Invoice No"
grdDebits.Col = 5
grdDebits.Text = "DN Date"
grdDebits.Col = 6
grdDebits.Text = "Reason"
grdDebits.Col = 7
grdDebits.Text = "Goods"
grdDebits.Col = 8
grdDebits.Text = "Crane"
grdDebits.Col = 9
grdDebits.Text = "Banding"
grdDebits.Col = 10
grdDebits.Text = "Haulage"
grdDebits.Col = 11
grdDebits.Text = "Total"

x = 0
Do While Not rsDebits.EOF
    x = x + 1
    grdDebits.Row = x
    grdDebits.Col = 0
    grdDebits.Text = rsDebits!IntInvNo
    grdDebits.Col = 1
    grdDebits.Text = rsDebits!AdviceNote
    grdDebits.Col = 2
    grdDebits.Text = rsDebits!Orderno
    grdDebits.Col = 3
    grdDebits.Text = Trim(Str(rsDebits!coff_no))
    grdDebits.Col = 4
    grdDebits.Text = rsDebits!DebitRef
    grdDebits.Col = 5
    grdDebits.Text = Format(rsDebits!InvoiceDate, gconstDDMMYYYY)
    grdDebits.Col = 6
    Select Case rsDebits!reason
        Case "P"
            grdDebits.Text = "Price Overcharge"
        Case "Q"
            grdDebits.Text = "Quality"
        Case "E"
            grdDebits.Text = "Extra Discount"
        Case "C"
            grdDebits.Text = "Credit on Statement"
        Case "M"
            grdDebits.Text = "Quantity Overcharge"
        Case "L"
            grdDebits.Text = "Overcharge Letter"
        Case "N"
            grdDebits.Text = "Returned Bricks"
        Case "H"
            grdDebits.Text = "Money Held"
        Case "O"
            grdDebits.Text = "Unknown reason"
    End Select
    grdDebits.Col = 7
    grdDebits.Text = Format(rsDebits!Goodslinevalgbp, "########0.00")
    grdDebits.Col = 8
    grdDebits.Text = Format(rsDebits!cranelinevalgbp, "########0.00")
    grdDebits.Col = 9
    grdDebits.Text = Format(rsDebits!bandlinevalgbp, "########0.00")
    grdDebits.Col = 10
    grdDebits.Text = Format(rsDebits!haullinevalgbp, "########0.00")
    grdDebits.Col = 11
    grdDebits.Text = Format(CCur(Format(rsDebits!Goodslinevalgbp, "########0.00")) + CCur(Format(rsDebits!cranelinevalgbp, "########0.00")) + CCur(Format(rsDebits!bandlinevalgbp, "########0.00")) + CCur(Format(rsDebits!haullinevalgbp, "########0.00")), "#########0.00")
    rsDebits.MoveNext
Loop


End Sub

Sub PopulateDealList()

qsql = "SELECT DISTINCT orderno FROM dbo_bpdbcrdet,dbo_bpdbcrhead WHERE reversed=0 AND " & _
        " doctype='D' AND dbo_bpdbcrhead.supplier='" + Left(cmbSupplier, 10) + "' " & _
        " AND reason<>'E' AND dbo_bpdbcrdet.branch='" + gstrBranchNumber + "' AND " & _
        " dbo_bpdbcrdet.intinvno=dbo_bpdbcrhead.intinvno ORDER BY orderno"
Set rsdeallist = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsdeallist.BOF And rsdeallist.EOF Then
    MsgBox "There are no outstanding debit notes for this supplier", vbOKOnly, "No Data"
    Exit Sub
End If

cmbDeals.Clear
rsdeallist.MoveLast
rsdeallist.MoveFirst
Do While Not rsdeallist.EOF
    cmbDeals.AddItem rsdeallist!Orderno
    rsdeallist.MoveNext
Loop

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsDebits = Nothing
Set rsbpvat = Nothing
Set rsdeallist = Nothing
Set rsCredits = Nothing
Set rsNos = Nothing
Set rsReverse = Nothing
Set rsSupCntry = Nothing
Set rsCntry = Nothing
Set rsBPBN = Nothing
Set rstxd = Nothing
Set rsTgl = Nothing
Set rsSkVal = Nothing
Set rsValGL = Nothing
End Sub

Private Sub grdCredits_DblClick()
bpCRAdd = False
rsCredits.MoveFirst
rsCredits.Move grdCredits.Row - 1
BPCreditSize.Show vbModal
PopulateCreditGrid
End Sub

Private Sub grdDebits_DblClick()
Dim SQLCrit As String

If rsDebits.BOF And rsDebits.EOF Then Exit Sub

If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid date first", vbOKOnly, "Required Data"
    txtDocDate.SetFocus
    Exit Sub
End If

rsDebits.MoveFirst
rsDebits.Move grdDebits.Row - 1

Select Case CR_Rsn
Case Is = ""
    If rsDebits!reason = "H" Then
        CR_Rsn = "H"
    Else
        CR_Rsn = "S"
    End If
Case Is = "S"
    If rsDebits!reason = "H" Then
        MsgBox "This deletion is already dealing with standard debit notes, and you cannot mix 'Money Held' debit notes", vbOKOnly, "Cannot add line"
        Exit Sub
    End If
Case Is = "H"
    If rsDebits!reason <> "H" Then
        MsgBox "This deletion is already dealing with 'Money Held' debit notes, and you cannot mix standard debit notes", vbOKOnly, "Cannot add line"
        Exit Sub
    End If
End Select

Load BPDebitDeleteDet
BPDebitDeleteDet.btnAdd_Click

PopulateCreditGrid

End Sub

Private Sub txtCreditNoteNo_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
cmbTaxes.SetFocus


End Sub

Private Sub txtCreditNoteNo_LostFocus()
txtCreditNoteNo = UCase(txtCreditNoteNo)
End Sub

Private Sub txtDocDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
cmbDeals.SetFocus

End Sub

Private Sub txtDocDate_LostFocus()
If Not IsDate(txtDocDate) Then
    Beep
End If

End Sub



Sub RestartForm()

Dim rsTaxes As Recordset

TSQL = "DELETE * FROM tmp_bpcrdb"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
qsql = "SELECT * FROM tmp_bpcrdb"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

CR_Rsn = ""

txtCreditNoteNo.MaxLength = 10
txtDocDate = ""
txtDiscValue = 0#
txtDiscPerc = 0#
txtOrigNetval = 0#
txtNetValue = 0#
txtTaxvalue = 0#
txtGrossValue = 0#
txtCredNet = 0#
txtCredTax = 0#
txtCredGross = 0#
grdDebits.Clear
grdDebits.Rows = 0
grdCredits.Clear
grdCredits.Rows = 0

btnsave.Enabled = True
End Sub

Sub PopulateCreditGrid()
txtCredNet = 0

qsql = "SELECT * FROM tmp_bpcrdb"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
If rsCredits.BOF And rsCredits.EOF Then Exit Sub

rsCredits.MoveLast
rsCredits.MoveFirst

grdCredits.SelectionMode = flexSelectionByRow
grdCredits.AllowUserResizing = flexResizeColumns
grdCredits.Rows = rsCredits.RecordCount + 1
grdCredits.FixedRows = 1
grdCredits.Cols = 12
grdCredits.ColWidth(0) = 900
grdCredits.ColWidth(1) = 1000
grdCredits.ColWidth(2) = 1000
grdCredits.ColWidth(3) = 900
grdCredits.ColWidth(4) = 1000
grdCredits.ColWidth(5) = 0
grdCredits.ColWidth(6) = 0
grdCredits.ColWidth(7) = 900
grdCredits.ColWidth(8) = 900
grdCredits.ColWidth(9) = 900
grdCredits.ColWidth(10) = 900
grdCredits.ColWidth(11) = 1000

grdCredits.Row = 0
grdCredits.Col = 0
grdCredits.Text = "Debit Note No"
grdCredits.Col = 1
grdCredits.Text = "Order No"
grdCredits.Col = 2
grdCredits.Text = "Advice Note"
grdCredits.Col = 3
grdCredits.Text = "Call Off"
grdCredits.Col = 4
grdCredits.Text = "BP Invoice No"
grdCredits.Col = 5
grdCredits.Text = "DN Date"
grdCredits.Col = 6
grdCredits.Text = "Reason"
grdCredits.Col = 7
grdCredits.Text = "Goods"
grdCredits.Col = 8
grdCredits.Text = "Crane"
grdCredits.Col = 9
grdCredits.Text = "Banding"
grdCredits.Col = 10
grdCredits.Text = "Haulage"
grdCredits.Col = 11
grdCredits.Text = "Total"

x = 0
Do While Not rsCredits.EOF
    x = x + 1
    grdCredits.Row = x
    grdCredits.Col = 0
    grdCredits.Text = rsCredits!DebitRef
    grdCredits.Col = 1
    grdCredits.Text = rsCredits!AdviceNote
    grdCredits.Col = 2
    grdCredits.Text = rsCredits!Orderno
    grdCredits.Col = 3
    grdCredits.Text = Trim(Str(rsCredits!coff_no))
    grdCredits.Col = 4
    grdCredits.Text = rsCredits!ApplyTo
    
    grdCredits.Col = 7
    grdCredits.Text = Format(rsCredits!Goodslinevalgbp, "########0.00")
    grdCredits.Col = 8
    grdCredits.Text = Format(rsCredits!cranelinevalgbp, "########0.00")
    grdCredits.Col = 9
    grdCredits.Text = Format(rsCredits!bandlinevalgbp, "########0.00")
    grdCredits.Col = 10
    grdCredits.Text = Format(rsCredits!haullinevalgbp, "########0.00")
    grdCredits.Col = 11
    grdCredits.Text = Format(CCur(Format(rsCredits!Goodslinevalgbp, "########0.00")) + CCur(Format(rsCredits!cranelinevalgbp, "########0.00")) + CCur(Format(rsCredits!bandlinevalgbp, "########0.00")) + CCur(Format(rsCredits!haullinevalgbp, "########0.00")), "#########0.00")
    txtCredNet = txtCredNet + CCur(grdCredits.Text)
    rsCredits.MoveNext
Loop

'txtCredTax = CCur(txtCredNet) * (CCur(txtTaxRate) / 100)
'txtCredGross = CCur(txtCredNet) + CCur(txtCredTax)

'txtOrigNetval = Format(txtCredNet, "########0.00")
'txtDiscPerc = Format(0, "######0.00")
'txtDiscValue = Format(0, "########0.00")
'txtNetvalue = Format(txtCredNet, "########0.00")
'txtTaxvalue = Format(txtCredTax, "#########0.00")
'txtGrossvalue = Format(txtCredGross, "########0.00")

End Sub

Sub ProcessDeletion()

Dim OrderList As String, RevList As String, bldnet As Currency, bldtax As Currency, bldgross As Currency
Dim SupplierInvoiceDate As Date
RevList = ""
bldnet = 0
bldtax = 0
bldgross = 0
OrderList = ""

'Several jobs to do here:
'-Mark associated debit notes as reversed
'-Raise debit note reversal in trnlogbp
'-Create credit note record in trnlogbp
'-Create dynamics data for credit note
'-If 'Extra Discount' or 'Money Held' type, create Dynamics debit note reversal

rsCredits.MoveLast
rsCredits.MoveFirst
Do While Not rsCredits.EOF
    If Trim(OrderList) = "" Then
        OrderList = Trim(rsCredits!Orderno)
    Else
        If InStr(1, OrderList, Trim(rsCredits!Orderno)) = 0 Then
            OrderList = OrderList + "," + Trim(rsCredits!Orderno)
        End If
    End If
    rsCredits.MoveNext
Loop
    
OrderList = Left(OrderList, (19 - Len(Trim(txtCreditNoteNo))))
OrderList = OrderList + "/" + Trim(txtCreditNoteNo)

'Check if DynDocNo will conlflict
qsql = "SELECT docnumbr FROM pm_key_mstr WHERE docnumbr='" + Trim(OrderList) + "'"
Set rsPMkeyMstr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPMkeyMstr.EOF And rsPMkeyMstr.BOF Then
    'OK, no duplication
Else
    MsgBox "The deal/credit no. on this transaction is a duplicate of an existing document number, please amend the credit note number", vbOKOnly, "Duplicate Document Number"
    Exit Sub
End If

'Batch number obtain and increment
qsql = "SELECT numval FROM dbo_sysnos WHERE numcode='BPBN" + gstrBranchNumber + "'"
Set rsBPBN = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsBPBN.BOF And rsBPBN.BOF Then
    MsgBox "Cannot find SYSNOS record for BPBN" + gstrBranchNumber + ". Can't save to Dynamics", vbOKOnly, "Setup problem"
    Exit Sub
End If
bpbatchno = "BPB" + gstrBranchNumber + "/" + Trim(Str(rsBPBN!numval))
TSQL = "UPDATE dbo_sysnos SET numval=" + Trim(Str(rsBPBN!numval + 1)) + " WHERE numcode='BPBN" + gstrBranchNumber + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'First, take care of marking,reversals and trnlogbp
rsCredits.MoveLast
rsCredits.MoveFirst
Do While Not rsCredits.EOF
    If InStr(1, RevList, Trim(rsCredits!DebitRef)) = 0 Then
        If Trim(RevList) = "" Then
            RevList = Trim(rsCredits!DebitRef)
        Else
            RevList = RevList + "," + Trim(rsCredits!DebitRef)
        End If
    End If
    
    bldnet = bldnet + Format(rsCredits!Goodslinevalgbp + rsCredits!cranelinevalgbp + rsCredits!bandlinevalgbp + rsCredits!haullinevalgbp, "#########0.00")

    'Mark bpdbcrdet record as reversed
    TSQL = "UPDATE dbo_bpdbcrdet SET reversed=1 WHERE " & _
        "branch='" + rsCredits!branch + "' AND " & _
        "intinvno='" + rsCredits!DebitRef + "' AND " & _
        "advicenote='" + rsCredits!AdviceNote + "' AND " & _
        "orderno='" + rsCredits!Orderno + "' AND " & _
        "line=" + Str(rsCredits!Line) + " AND " & _
        "rev='" + rsCredits!Rev + "' AND " & _
        "coff_no=" + Str(rsCredits!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsCredits!COFF_Suffix) + " AND " & _
        "seqno=" + Str(rsCredits!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    'Create trnlogbp record for debit note reversal - not if 'Money held'
    
    qsql = "SELECT reason FROM dbo_bpdbcrhead WHERE intinvno='" + Trim(rsCredits!DebitRef) + "'"
    Set rsi = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    
    qsql = "SELECT * FROM dbo_bpdbcrdet WHERE " & _
        "branch='" + rsCredits!branch + "' AND " & _
        "intinvno='" + rsCredits!DebitRef + "' AND " & _
        "advicenote='" + rsCredits!AdviceNote + "' AND " & _
        "orderno='" + rsCredits!Orderno + "' AND " & _
        "line=" + Str(rsCredits!Line) + " AND " & _
        "rev='" + rsCredits!Rev + "' AND " & _
        "coff_no=" + Str(rsCredits!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsCredits!COFF_Suffix) + " AND " & _
        "seqno=" + Str(rsCredits!seqno)
    Set rsReverse = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsReverse.EOF And rsReverse.BOF Then
        MsgBox "Cannot create Trnlogbp record for debit note reversal"
        GoTo loopfail
    Else
        If rsi!reason <> "H" Then
        
            ' set gintSalesSplit (% to salesperson1)
            Call setSalesSplit(Trim(rsReverse!Orderno))
            
            
            TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsReverse!Orderno) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
            'Get Supplier Invoice Date from original credit note record
            qsql = "SELECT SupplierInvoiceDate FROM dbo_trnlogbp WHERE " & _
            "branch='" + rsCredits!branch + "' AND " & _
            "intinvno='" + rsCredits!DebitRef + "' AND " & _
            "advicenote='" + rsCredits!AdviceNote + "' AND " & _
            "orderno='" + rsCredits!Orderno + "' AND " & _
            "line=" + Str(rsCredits!Line) + " AND " & _
            "rev='" + rsCredits!Rev + "' AND " & _
            "coff_no=" + Str(rsCredits!coff_no) + " AND " & _
            "coff_suffix=" + Str(rsCredits!COFF_Suffix) + " AND " & _
            "seqno=" + Str(rsCredits!seqno)
            Set rsTrnLogBP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsTrnLogBP.EOF And rsTrnLogBP.BOF Then
                SupplierInvoiceDate = Format(#1/1/1900#, gconstDDMMYYYY)
            Else
                SupplierInvoiceDate = Format(rsTrnLogBP!SupplierInvoiceDate, gconstDDMMYYYY)
            End If
            'Check that credit note supplier invoice date is in open period
            
                If Format(SupplierInvoiceDate, gconstDDMMYYYY) < Format(PLStartDate, gconstDDMMYYYY) Then
                    SupplierInvoiceDate = Format(PLStartDate, gconstDDMMYYYY)
                Else
                    SupplierInvoiceDate = Format(SupplierInvoiceDate, gconstDDMMYYYY)
                End If
            
        
            TSQL = "INSERT INTO dbo_trnlogbp (dynbchnum,SupplierInvoiceNo,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
            "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
            "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
            "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
            "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
            "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
            ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
            ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
            ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
            ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
            ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments) VALUES (" & _
            "''," & _
            "'" + Trim(txtCreditNoteNo) + "','" + Format(SupplierInvoiceDate, gconstDDMMYYYY) + "',"
            TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
            "'" + Trim(rsReverse!branch) + "'," & _
            "'" + rsReverse!OrderType + "'," & _
            "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsReverse!Orderno) + "'," & _
            "'" + Trim(rsReverse!Orderno) + "/" + Trim(rsReverse!AdviceNote) + "'," & _
            "'" + Trim(rsReverse!AdviceNote) + "'," & _
            "'" + Trim(rsReverse!Orderno) + "'," & _
            Trim(Str(rsReverse!Line)) + "," & _
            "'" + Trim(rsReverse!Rev) + "',"
            TSQL = TSQL + Str(rsReverse!coff_no) + "," & _
            Trim(Str(rsReverse!COFF_Suffix)) + "," & _
            Trim(Str(rsReverse!seqno)) + "," & _
            "6," & _
            "'" + Trim(rsReverse!customer) + "'," & _
            "'" + Trim(rsReverse!customer) + "'," & _
            "'" + Trim(rsReverse!Supplier) + "'," & _
            "'" + Trim(rsReverse!Supplier) + "'," & _
            "'" + Trim(rsReverse!works) + "'," & _
            Trim(Str(rsReverse!TMBRickYard)) + "," & _
            "'" + IIf(IsNull(rsReverse!prodcode), "", Trim(rsReverse!prodcode)) + "'," & _
            "'" + IIf(IsNull(rsReverse!sizeshape), "", Trim(rsReverse!sizeshape)) + "'," & _
            "'" + IIf(IsNull(rsReverse!analysiscode), "", Trim(rsReverse!analysiscode)) + "'," & _
            """" + IIf(IsNull(rsReverse!Desc1), "", Trim(rsReverse!Desc1)) + """" + "," & _
            "'" + IIf(IsNull(rsReverse!Desc2), "", Trim(rsReverse!Desc2)) + "'," & _
            "'" + IIf(IsNull(rsReverse!Desc3), "", Trim(rsReverse!Desc3)) + "'," & _
            Format(rsReverse!GoodsGBP, "#########0.00") + "," + Format(rsReverse!GoodsOrderCurncyID, "#########0.00") + ",0," & _
            Format(rsReverse!CraneGBP, "#########0.00") + "," + Format(rsReverse!CraneOrderCurncyID, "#########0.00") + ",0," & _
            Format(rsReverse!BandGBP, "#########0.00") + "," + Format(rsReverse!BandOrderCurncyID, "#########0.00") + ",0," & _
            Format(rsReverse!HaulGBP, "#########0.00") + "," + Format(rsReverse!HaulOrderCurncyID, "#########0.00") + ",0,"
            TSQL = TSQL + "'" + Trim(rsReverse!BPper) + "'," & _
            "'" + Trim(rsReverse!HaulPer) + "'," & _
            Str(rsReverse!qty) + "," & _
            Format(0, "#########0.00") + "," & _
            Format(rsReverse!Goodslinevalgbp, "#########0.00") + "," + Format(rsReverse!goodslinevalordercurncyid, "#########0.00") + ",0," & _
            Format(rsReverse!cranelinevalgbp, "#########0.00") + "," + Format(rsReverse!cranelinevalordercurncyid, "#########0.00") + ",0," & _
            Format(rsReverse!bandlinevalgbp, "#########0.00") + "," + Format(rsReverse!bandlinevalordercurncyid, "#########0.00") + ",0," & _
            Format(rsReverse!haullinevalgbp, "#########0.00") + "," + Format(rsReverse!haullinevalordercurncyid, "#########0.00") + ",0," & _
            Str(rsReverse!Goodsmoved) + "," & _
            "'" + rsReverse!DorE + "'," & _
            "'" + IIf(IsNull(rsReverse!Plot), "", Trim(rsReverse!Plot)) + "'," & _
            "'" + IIf(IsNull(rsReverse!LiftStage), "", Trim(rsReverse!LiftStage)) + "'," & _
            "'" + IIf(IsNull(rsReverse!BuyersOrder), "", Trim(rsReverse!BuyersOrder)) + "'," & _
            "'" + IIf(IsNull(rsReverse!Salesperson1), "", Trim(rsReverse!Salesperson1)) + "'," & _
            "'" + IIf(IsNull(rsReverse!Salesperson2), "", Trim(rsReverse!Salesperson2)) + "'," & _
            "'" + IIf(IsNull(rsReverse!Salesperson3), "", Trim(rsReverse!Salesperson3)) + "'," & _
            "'" + IIf(IsNull(rsReverse!TMSpecifier), "", Trim(rsReverse!TMSpecifier)) + "'," & _
            "0," & _
            "'" + IIf(IsNull(rsReverse!shipmthd), "", Trim(rsReverse!shipmthd)) + "'," & _
            "'" + IIf(IsNull(rsReverse!OriginCountry), "", Trim(rsReverse!OriginCountry)) + "'," & _
            "'" + IIf(IsNull(rsReverse!VehicleType), "", Trim(rsReverse!VehicleType)) + "'," & _
            "''," & _
            "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
            TSQL = TSQL + "'R'," & _
            "'" + rsReverse!DebitRef + "'," & _
            "'" + "Reversal - " + Trim(rsReverse!DebitRef) + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
    End If
    'Create trnlogbp record for credit note
    
    ' set gintSalesSplit (% to salesperson1)
    Call setSalesSplit(Trim(rsCredits!Orderno))
    
    
    TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsCredits!Orderno) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    TSQL = "INSERT INTO dbo_trnlogbp (DynBchNum,SupplierInvoiceNo,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
    "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
    "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
    "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
    "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
    "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
    ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
    ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
    ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
    ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
    ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments) VALUES (" & _
    "'" + bpbatchno + "'," & _
    "'" + Trim(txtCreditNoteNo) + "','" + Format(txtDocDate, gconstDDMMYYYY) + "',"
    TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
    "'" + Trim(rsCredits!branch) + "'," & _
    "'" + rsCredits!OrderType + "'," & _
    "'" + Trim(rsCredits!IntInvNo) + "'," & _
    "'" + Trim(rsCredits!Orderno) + "/" + rsCredits!AdviceNote + "'," & _
    "'" + Trim(rsCredits!AdviceNote) + "'," & _
    "'" + Trim(rsCredits!Orderno) + "'," & _
    Trim(Str(rsCredits!Line)) + "," & _
    "'" + Trim(rsCredits!Rev) + "',"
    TSQL = TSQL + Str(rsCredits!coff_no) + "," & _
    Trim(Str(rsCredits!COFF_Suffix)) + "," & _
    Trim(Str(rsCredits!seqno)) + "," & _
    "7," & _
    "'" + Trim(rsCredits!customer) + "'," & _
    "'" + Trim(rsCredits!customer) + "'," & _
    "'" + Trim(rsCredits!Supplier) + "'," & _
    "'" + Trim(rsCredits!Supplier) + "'," & _
    "'" + Trim(rsCredits!works) + "'," & _
    Trim(Str(rsCredits!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsCredits!prodcode), "", Trim(rsCredits!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsCredits!sizeshape), "", Trim(rsCredits!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsCredits!analysiscode), "", Trim(rsCredits!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsCredits!Desc1), "", Trim(rsCredits!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsCredits!Desc2), "", Trim(rsCredits!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsCredits!Desc3), "", Trim(rsCredits!Desc3)) + "'," & _
    Format(rsCredits!GoodsGBP, "#########0.00") + "," + Format(rsCredits!GoodsOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsCredits!CraneGBP, "#########0.00") + "," + Format(rsCredits!CraneOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsCredits!BandGBP, "#########0.00") + "," + Format(rsCredits!BandOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsCredits!HaulGBP, "#########0.00") + "," + Format(rsCredits!HaulOrderCurncyID, "#########0.00") + ",0,"
    TSQL = TSQL + "'" + Trim(rsCredits!BPper) + "'," & _
    "'" + Trim(rsCredits!HaulPer) + "'," & _
    Str(-rsCredits!qty) + "," & _
    Format(0, "#########0.00") + "," & _
    Format(-rsCredits!Goodslinevalgbp, "#########0.00") + "," + Format(-rsCredits!goodslinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsCredits!cranelinevalgbp, "#########0.00") + "," + Format(-rsCredits!cranelinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsCredits!bandlinevalgbp, "#########0.00") + "," + Format(-rsCredits!bandlinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsCredits!haullinevalgbp, "#########0.00") + "," + Format(-rsCredits!haullinevalordercurncyid, "#########0.00") + ",0," & _
    Str(rsCredits!Goodsmoved) + "," & _
    "'" + rsCredits!DorE + "'," & _
    "'" + IIf(IsNull(rsCredits!Plot), "", Trim(rsCredits!Plot)) + "'," & _
    "'" + IIf(IsNull(rsCredits!LiftStage), "", Trim(rsCredits!LiftStage)) + "'," & _
    "'" + IIf(IsNull(rsCredits!BuyersOrder), "", Trim(rsCredits!BuyersOrder)) + "'," & _
    "'" + IIf(IsNull(rsCredits!Salesperson1), "", Trim(rsCredits!Salesperson1)) + "'," & _
    "'" + IIf(IsNull(rsCredits!Salesperson2), "", Trim(rsCredits!Salesperson2)) + "'," & _
    "'" + IIf(IsNull(rsCredits!Salesperson3), "", Trim(rsCredits!Salesperson3)) + "'," & _
    "'" + IIf(IsNull(rsCredits!TMSpecifier), "", Trim(rsCredits!TMSpecifier)) + "'," & _
    "0," & _
    "'" + IIf(IsNull(rsCredits!shipmthd), "", Trim(rsCredits!shipmthd)) + "'," & _
    "'" + IIf(IsNull(rsCredits!OriginCountry), "", Trim(rsCredits!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsCredits!VehicleType), "", Trim(rsCredits!VehicleType)) + "'," & _
    "''," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
    TSQL = TSQL + "'" + rsDebits!reason + "'," & _
    "'" + rsCredits!ApplyTo + "'," & _
    "'" + "Credit Note - " + Trim(rsCredits!ApplyTo) + "')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
loopfail:
    rsCredits.MoveNext
Loop

bldtax = Format(CCur(bldnet) * (CCur(txtTaxRate) / 100), "#########0.00")
bldgross = Format(CCur(bldnet) + CCur(bldtax), "#########0.00")

rsCredits.MoveFirst

'Create credit note in Dynamics
'Supplier Intrastat stuff
qsql = "SELECT txrgnnum FROM PM00200 WHERE vendorid='" + Left(cmbSupplier, 10) + "'"
Set rsSupCntry = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSupCntry.BOF And rsSupCntry.EOF Then
    intraCntry = ""
    intraMake = False
Else
    If Trim(rsSupCntry!Txrgnnum) = "" Then
        intraCntry = ""
        intraMake = False
    Else
        If Left(rsSupCntry!Txrgnnum, 2) = "GB" Then
            intraCntry = "GB"
            intraMake = False
        Else
            qsql = "SELECT ecflag FROM vat10001 WHERE ccode='" + Left(rsSupCntry!Txrgnnum, 2) + "'"
            Set rsCntry = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsCntry.BOF And rsCntry.EOF Then
                intraCntry = ""
                intraMake = False
            Else
                If rsCntry!ecflag = 1 Then
                    intraCntry = Left(rsSupCntry!Txrgnnum, 2)
                    intraMake = True
                Else
                    intraCntry = Left(rsSupCntry!Txrgnnum, 2)
                    intraMake = False
                End If
            End If
        End If
    End If
End If

'Supplier's tax code obtain
qsql = "SELECT taxschid FROM PM00200 WHERE vendorid='" + Left(cmbSupplier, 10) + "'"
Set rstxd = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rstxd.BOF And rstxd.EOF Then
    MsgBox "Cannot find tax details for vendor '" + Left(cmbSupplier, 10) + "'. Can't save", vbOKOnly, "Setup problem"
    Exit Sub
End If
If IsNull(rstxd!taxschid) Then
    MsgBox "Cannot find tax details for vendor '" + Left(cmbSupplier, 10) + "'. Can't save", vbOKOnly, "Setup problem"
    Exit Sub
End If
gstrTaxDtlID = Trim(txtTaxCode)

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkOrderNumber As String
Dim wrkSalespersonCode As String
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkOrderNumber = grdCredits.TextMatrix(1, 1)
        wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
        wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPDebitDeleteMain.General_ProcessDeletion (1)" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
        wrkSalesTerritory = Trim(gstrBranchNumber)
        End If
        
    Case Else
        wrkSalesTerritory = gstrBranchNumber
End Select

Call getPurchActIndx(wrkSalesTerritory, Format(txtDocDate, gconstDDMMYYYY))
Call getCreditorActIndx(wrkSalesTerritory, Format(txtDocDate, gconstDDMMYYYY))
'#######################################################################

'Call getPurchActIndx(gstrBranchNumber)
'Call getCreditorActIndx(gstrBranchNumber)
Call getTaxActIndx(gstrTaxDtlID)

rsCredits.MoveFirst

'BATCH_HEADERS Record
TSQL = "INSERT INTO batch_headers (GLPOSTDT , BCHSOURC, BACHNUMB, SERIES," & _
"BACHFREQ , MODIFDT, CREATDDT, BCHSTTUS, ORIGIN,CHEKBKID,NUMOFTRX,BCHTOTAL) VALUES (" & _
"'" + Format(Now(), gconstDDMMYYYY) + "'," & _
"'PM_Trxent'," & _
"'" + bpbatchno + "'," & _
"4,1," & _
"'" + Format(Now(), gconstDDMMYYYY) + "'," & _
"'" + Format(Now(), gconstDDMMYYYY) + "'," & _
"0,1,'LCA',1," + Str(txtGrossValue) + ")"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'PM_TRANSACTION_WORK Record
TSQL = "INSERT INTO pm_transaction_work (BACHNUMB, BCHSOURC, VCHNUMWK,TRXDSCRN," & _
"VENDORID, DOCNUMBR, DOCTYPE, DOCAMNT, DOCDATE,DUEDATE,PRCHAMNT," & _
"CHRGAMNT,CURTRXAM,MODIFDT,MDFUSRID,TAXAMNT,VCHRNMBR,CURNCYID,TAXSCHID,PSTGDATE,PORDNMBR) VALUES (" & _
"'" + bpbatchno + "'," & _
"'PM_Trxent'," & _
"'" + Trim(txtCreditNoteNo) + "'," & _
"'Dummy Credit note'," & _
"'" + Left(cmbSupplier, 10) + "'," & _
"'" + Trim(OrderList) + "'," & _
"5," + Str(txtGrossValue) + "," & _
"'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
"'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
Str(txtNetValue) + "," + Str(txtGrossValue) + "," + Str(txtGrossValue) + "," & _
"'" + Format(Now(), gconstDDMMYYYY) + "'," & _
"'" + DBUser + "'," & _
Str(txtTaxvalue) + ",'" + Trim(txtCreditNoteNo) + "'," & _
"'GBP'," & _
"'" + txtTaxCode + "'," & _
"'" + Format(txtDocDate, gconstDDMMYYYY) & _
"','NOT AVAILABLE')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'PM_KEY_MSTR Record
TSQL = "INSERT INTO pm_key_mstr (CNTRLNUM , CNTRLTYP, DCSTATUS, DOCTYPE," & _
"VENDORID, DOCNUMBR, DUEDATE, DOCDATE,BCHSOURC) VALUES (" & _
"'" + Trim(txtCreditNoteNo) + "',0,1,5," & _
"'" + Left(cmbSupplier, 10) + "'," & _
"'" + Trim(OrderList) + "'," & _
"'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
"'" + Format(txtDocDate, gconstDDMMYYYY) + "','PM_Trxent')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'PM_TAX_WORK Record
TSQL = "INSERT INTO pm_tax_work (VCHRNMBR, DOCTYPE, VENDORID," & _
"BACHNUMB, TAXDTLID, TAXAMNT, ACTINDX, TDTTXPUR, TXDTTPUR) VALUES (" & _
"'" + Trim(txtCreditNoteNo) + "',5," & _
"'" + Left(cmbSupplier, 10) + "'," & _
"'" + bpbatchno + "'," & _
"'" + gstrTaxDtlID + "'," & _
Str(txtTaxvalue) + "," & _
Str(glngTaxActIndx) + "," & _
Str(txtNetValue) + "," & _
Str(txtNetValue) + ")"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'PM_DISTRIBUTION_WORK_OPEN Purchase Value Record
TSQL = "INSERT INTO pm_distribution_work_open (INTERID, VCHRNMBR, CNTRLTYP, CRDTAMNT," & _
"DEBITAMT, ORCRDAMT, ORDBTAMT, DSTINDX, DSTSQNUM, DISTTYPE, PSTGSTUS," & _
"VENDORID,curncyid) VALUES (" & _
"'" + DBName + "'," & _
"'" + Trim(txtCreditNoteNo) + "',0," & _
Str(txtNetValue) + ",0," + Str(txtNetValue) + ",0," & _
Str(PurchActIndx) + "," & _
"16384,6,3," & _
"'" + Left(cmbSupplier, 10) + "','GBP')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'PM_DISTRIBUTION_WORK_OPEN Purchase Tax Record
TSQL = "INSERT INTO pm_distribution_work_open (INTERID, VCHRNMBR, CNTRLTYP, CRDTAMNT," & _
"DEBITAMT, ORCRDAMT, ORDBTAMT, DSTINDX, DSTSQNUM, DISTTYPE, PSTGSTUS," & _
"VENDORID,curncyid) VALUES (" & _
"'" + DBName + "'," & _
"'" + Trim(txtCreditNoteNo) + "',0," & _
Str(txtTaxvalue) + ",0," + Str(txtTaxvalue) + ",0," & _
Str(glngTaxActIndx) + "," & _
"32768,10,3," & _
"'" + Left(cmbSupplier, 10) + "','GBP')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'PM_DISTRIBUTION_WORK_OPEN Creditor Balance Record
TSQL = "INSERT INTO pm_distribution_work_open (INTERID, VCHRNMBR, CNTRLTYP, CRDTAMNT," & _
"DEBITAMT, ORCRDAMT, ORDBTAMT, DSTINDX, DSTSQNUM, DISTTYPE, PSTGSTUS," & _
"VENDORID,curncyid) VALUES (" & _
"'" + DBName + "'," & _
"'" + Trim(txtCreditNoteNo) + "',0," & _
"0," + Str(txtGrossValue) + ",0," + Str(txtGrossValue) + "," & _
Str(CreditorActIndx) + "," & _
"49152,2,3," & _
"'" + Left(cmbSupplier, 10) + "','GBP')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough



'VAT_INTRA_WORK Record
If intraMake = True Then
    TSQL = "INSERT INTO vat_intra_work (series,doctype,docnumbr,sqncline,custnmbr,ccode," & _
    "txrgnnum,tcc,tmcode,transnature,valbasiscode,protypecode,goodsvalue,taxamnt," & _
    "docdate,orgdsval,ortaxamt,tradref,arrdisp) VALUES (" & _
    "4,5,'" + Trim(txtCreditNoteNo) + "',16384,'" + Left(cmbSupplier, 10) + "'," & _
    "'" + Trim(intraCntry) + "','" + rsSupCntry!Txrgnnum + "','44071099 ',1,16,'DDP','N/A'," & _
    Str(txtNetValue) + "," + Str(txtTaxvalue) + ",'" + Str(CDate(txtDocDate)) + "'," & _
    Str(txtNetValue) + "," + Str(txtTaxvalue) + ",'" + Left(cmbSupplier, 10) + ",A" + "')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If

rsCredits.MoveFirst
'Check if this is crediting an 'Extra Discount' or 'Money Held' debit note
qsql = "SELECT reason FROM dbo_bpdbcrhead WHERE intinvno='" + Trim(rsCredits!DebitRef) + "'"
Set rsi = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsi.EOF And rsi.BOF) Then
    If rsi!reason = "E" Or rsi!reason = "H" Then
        'Create dynamics debit note reversal
        'Supplier's tax code obtain
        gstrTaxDtlID = Trim(txtTaxCode)
        
        'SPLIT NOMINAL CODE HERE ###############################################
        'Dim wrkOrderNumber As String 'Declared above in similar section
        'Dim wrkSalespersonCode As String 'Declared above in similar section
        'Dim wrkSalesTerritory As String 'Declared above in similar section
        Select Case gstrBranchNumber
            Case "37", "42", "44", "47"
                wrkOrderNumber = grdCredits.TextMatrix(1, 1)
                wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
                wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
                
                If wrkSalesTerritory = "" Then
                MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPDebitDeleteMain.General_ProcessDeletion (2)" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
                wrkSalesTerritory = Trim(gstrBranchNumber)
                End If
        
            Case Else
                wrkSalesTerritory = gstrBranchNumber
        End Select
        Call getPurchActIndx(wrkSalesTerritory, Str(CDate(txtDocDate)))
        Call getCreditorActIndx(wrkSalesTerritory, Str(CDate(txtDocDate)))
        '#######################################################################
        
        'Call getPurchActIndx(gstrBranchNumber)
        'Call getCreditorActIndx(gstrBranchNumber)
        Call getTaxActIndx(gstrTaxDtlID)

        'Batch number obtain and increment
        qsql = "SELECT numval FROM dbo_sysnos WHERE numcode='BPBN" + gstrBranchNumber + "'"
        Set rsBPBN = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsBPBN.BOF And rsBPBN.BOF Then
            MsgBox "Cannot find SYSNOS record for BPBN" + gstrBranchNumber + ". Can't save", vbOKOnly, "Setup problem"
            Exit Sub
        End If
        bpbatchno = "BPB" + gstrBranchNumber + "/" + Trim(Str(rsBPBN!numval))
        TSQL = "UPDATE dbo_sysnos SET numval=" + Trim(Str(rsBPBN!numval + 1)) + " WHERE numcode='BPBN" + gstrBranchNumber + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'Collate data for DYNAMICS
        SpecialBPNote = "Reversal - :" + Trim(RevList)
        rsCredits.MoveFirst
        qsql = "SELECT * FROM dbo_sop_header WHERE orderno='" + Trim(rsCredits!Orderno) + "'"
        Set rsOrders = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsOrders.BOF And rsOrders.EOF Then
            MsgBox "Cannot find Order record!", vbOKOnly, "Unexpected error"
            Exit Sub
        End If
            
        bldtax = Format(CCur(bldnet) * (CCur(txtTaxRate) / 100), "#########0.00")
        bldgross = Format(CCur(bldnet) + CCur(bldtax), "#########0.00")
            
        'PM_TRANSACTION_WORK Record
        TSQL = "INSERT INTO pm_transaction_work (BACHNUMB, BCHSOURC, VCHNUMWK,TRXDSCRN," & _
        "VENDORID, DOCNUMBR, DOCTYPE, DOCAMNT, DOCDATE,DUEDATE,PRCHAMNT," & _
        "CHRGAMNT,CURTRXAM,MODIFDT,MDFUSRID,TAXAMNT,VCHRNMBR,CURNCYID,TAXSCHID,PSTGDATE,PORDNMBR) VALUES (" & _
        "'" + bpbatchno + "'," & _
        "'PM_Trxent'," & _
        "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsCredits!Orderno) + "'," & _
        "'" + SpecialBPNote + "'," & _
        "'" + Left(cmbSupplier, 10) + "'," & _
        "'" + Trim(rsCredits!Orderno) + "/" + Trim(rsCredits!AdviceNote) + "/" + Trim(rsCredits!IntInvNo) + "'," & _
        "3," + Str(bldgross) + "," & _
        "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
        "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
        Str(bldnet) + "," + Str(bldgross) + "," + Str(bldgross) + "," & _
        "'" + Format(Now(), gconstDDMMYYYY) + "'," & _
        "'" + DBUser + "'," & _
        Str(bldtax) + ",'" + Trim(rsCredits!IntInvNo) + "'," & _
        "'GBP'," & _
        "'" + gstrTaxDtlID + "'," & _
        "'" + Format(txtDocDate, gconstDDMMYYYY) & _
        "','NOT AVAILABLE')"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'PM_KEY_MSTR Record
        TSQL = "INSERT INTO pm_key_mstr (CNTRLNUM , CNTRLTYP, DCSTATUS, DOCTYPE," & _
        "VENDORID, DOCNUMBR, DUEDATE, DOCDATE,BCHSOURC) VALUES (" & _
        "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsCredits!Orderno) + "',0,1,3," & _
        "'" + Left(cmbSupplier, 10) + "'," & _
        "'" + Trim(rsCredits!Orderno) + "/" + Trim(rsCredits!AdviceNote) + "/" + Trim(rsCredits!IntInvNo) + "'," & _
        "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
        "'" + Format(txtDocDate, gconstDDMMYYYY) + "','PM_Trxent')"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'PM_TAX_WORK Record
        TSQL = "INSERT INTO pm_tax_work (VCHRNMBR, DOCTYPE, VENDORID," & _
        "BACHNUMB, TAXDTLID, TAXAMNT, ACTINDX, TDTTXPUR, TXDTTPUR) VALUES (" & _
        "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsCredits!Orderno) + "',3," & _
        "'" + Left(cmbSupplier, 10) + "'," & _
        "'" + bpbatchno + "'," & _
        "'" + gstrTaxDtlID + "'," & _
        Str(bldtax) + "," & _
        Str(glngTaxActIndx) + "," & _
        Str(bldnet) + "," & _
        Str(bldnet) + ")"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'PM_DISTRIBUTION_WORK_OPEN Purchase Value Record
        TSQL = "INSERT INTO pm_distribution_work_open (INTERID, VCHRNMBR, CNTRLTYP, CRDTAMNT," & _
        "DEBITAMT, ORCRDAMT, ORDBTAMT, DSTINDX, DSTSQNUM, DISTTYPE, PSTGSTUS," & _
        "VENDORID,curncyid) VALUES (" & _
        "'" + DBName + "'," & _
        "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsCredits!Orderno) + "',0," & _
        "0," + Str(bldnet) + ",0," + Str(bldnet) + "," & _
        Str(PurchActIndx) + "," & _
        "16384,6,3," & _
        "'" + Left(cmbSupplier, 10) + "','GBP')"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'PM_DISTRIBUTION_WORK_OPEN Purchase Tax Record
        TSQL = "INSERT INTO pm_distribution_work_open (INTERID, VCHRNMBR, CNTRLTYP, CRDTAMNT," & _
        "DEBITAMT, ORCRDAMT, ORDBTAMT, DSTINDX, DSTSQNUM, DISTTYPE, PSTGSTUS," & _
        "VENDORID,curncyid) VALUES (" & _
        "'" + DBName + "'," & _
        "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsCredits!Orderno) + "',0," & _
        "0," + Str(bldtax) + ",0," + Str(bldtax) + "," & _
        Str(glngTaxActIndx) + "," & _
        "32768,10,3," & _
        "'" + Left(cmbSupplier, 10) + "','GBP')"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'PM_DISTRIBUTION_WORK_OPEN Creditor Balance Record
        TSQL = "INSERT INTO pm_distribution_work_open (INTERID, VCHRNMBR, CNTRLTYP, CRDTAMNT," & _
        "DEBITAMT, ORCRDAMT, ORDBTAMT, DSTINDX, DSTSQNUM, DISTTYPE, PSTGSTUS," & _
        "VENDORID,curncyid) VALUES (" & _
        "'" + DBName + "'," & _
        "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsCredits!Orderno) + "',0," & _
        Str(bldgross) + ",0," + Str(bldgross) + ",0," & _
        Str(CreditorActIndx) + "," & _
        "49152,2,3," & _
        "'" + Left(cmbSupplier, 10) + "','GBP')"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
                       
        'BATCH_HEADERS Record
        TSQL = "INSERT INTO batch_headers (GLPOSTDT , BCHSOURC, BACHNUMB, SERIES," & _
        "BACHFREQ , MODIFDT, CREATDDT, BCHSTTUS, ORIGIN,CHEKBKID,NUMOFTRX,BCHTOTAL) VALUES (" & _
        "'" + Format(Now(), gconstDDMMYYYY) + "'," & _
        "'PM_Trxent'," & _
        "'" + bpbatchno + "'," & _
        "4,1," & _
        "'" + Format(Now(), gconstDDMMYYYY) + "'," & _
        "'" + Format(Now(), gconstDDMMYYYY) + "'," & _
        "0,1,'LCA',1," + Str(bldgross) + ")"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                
    End If
End If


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

txtNetValue.SetFocus

End Sub

Private Sub txtDiscValue_LostFocus()
If Not IsNumeric(txtDiscValue) Then
    txtDiscValue = 0
End If

txtNetValue = CCur(txtOrigNetval) - txtDiscValue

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
