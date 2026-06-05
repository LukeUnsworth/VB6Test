VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPDebitMain 
   Caption         =   "Raise BP Debit Note - From Invoice"
   ClientHeight    =   7065
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11175
   Icon            =   "BPDebitMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   11175
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnComments 
      Caption         =   "&Edit Comments to Supplier"
      Height          =   375
      Left            =   6840
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   3360
      Width           =   2055
   End
   Begin VB.TextBox txtTaxCode 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   6360
      Locked          =   -1  'True
      TabIndex        =   31
      Top             =   480
      Width           =   1455
   End
   Begin VB.TextBox txtTaxRate 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   7920
      Locked          =   -1  'True
      TabIndex        =   30
      Top             =   480
      Width           =   1335
   End
   Begin VB.CommandButton btnDelLine 
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   9000
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   3360
      Width           =   2055
   End
   Begin VB.ComboBox cmbProducts 
      Height          =   315
      Left            =   5760
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   3960
      Width           =   3375
   End
   Begin VB.TextBox txtProdLine 
      Height          =   285
      Left            =   9720
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtdealno 
      Height          =   285
      Left            =   9960
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cmbadvicenote 
      Height          =   315
      Left            =   1560
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   3960
      Width           =   2535
   End
   Begin VB.ComboBox cmbReasons 
      Appearance      =   0  'Flat
      Height          =   288
      ItemData        =   "BPDebitMain.frx":0442
      Left            =   960
      List            =   "BPDebitMain.frx":0455
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   480
      Width           =   4575
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save and Post Debit Note"
      Height          =   495
      Left            =   9000
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   6480
      Width           =   2055
   End
   Begin VB.ComboBox cmbSupplier 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   960
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   4575
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10080
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   855
   End
   Begin MSMask.MaskEdBox txtNetValue 
      Height          =   255
      Left            =   2880
      TabIndex        =   4
      Top             =   1080
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   255
      Left            =   7920
      TabIndex        =   2
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtTaxValue 
      Height          =   255
      Left            =   5760
      TabIndex        =   5
      Top             =   1080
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
      Left            =   9000
      TabIndex        =   6
      Top             =   1080
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdDebit 
      Height          =   1815
      Left            =   120
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   1440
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
      Left            =   120
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   4320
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
      Left            =   1320
      TabIndex        =   23
      Top             =   6600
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
      Left            =   4320
      TabIndex        =   24
      Top             =   6600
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
      Left            =   7200
      TabIndex        =   25
      Top             =   6600
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin VB.Label Label13 
      Caption         =   "Total Gross:"
      Height          =   255
      Left            =   6240
      TabIndex        =   28
      Top             =   6600
      Width           =   1095
   End
   Begin VB.Label Label12 
      Caption         =   "Total VAT:"
      Height          =   255
      Left            =   3360
      TabIndex        =   27
      Top             =   6600
      Width           =   1095
   End
   Begin VB.Label Label11 
      Caption         =   "Total Goods:"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   6600
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "Product Line"
      Height          =   255
      Left            =   4560
      TabIndex        =   22
      Top             =   3960
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Advice Note No."
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   3960
      Width           =   1575
   End
   Begin VB.Label Label10 
      Caption         =   "Reason"
      Height          =   255
      Left            =   120
      TabIndex        =   18
      Top             =   480
      Width           =   735
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   11040
      Y1              =   3840
      Y2              =   3840
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label3 
      Caption         =   "Debit Note Date"
      Height          =   255
      Left            =   6600
      TabIndex        =   14
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Debit Note Values:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   1080
      Width           =   2055
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label Label6 
      Caption         =   "Nett"
      Height          =   255
      Left            =   2280
      TabIndex        =   12
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   255
      Left            =   5400
      TabIndex        =   11
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   255
      Left            =   8400
      TabIndex        =   10
      Top             =   1080
      Width           =   735
   End
End
Attribute VB_Name = "BPDebitMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub btncancel_Click()
Unload BPDebitMain
End Sub

Private Sub btnComments_Click()
NoteMustBeDone = False
BPDebitComments.Show vbModal
End Sub

Private Sub btnDelLine_Click()
If rsDebits.BOF And rsDebits.EOF Then Exit Sub
txtCalcNet = Format(0, "########0.00")
txtCalcTax = Format(0, "########0.00")
txtCalcGross = Format(0, "########0.00")
rsDebits.MoveLast
rsDebits.Delete
rsDebits.MoveFirst
PopulateDebitGrid
End Sub

Private Sub btnsave_Click()

Dim Goodsmoved As Currency
Dim SupplierInvoiceDate As Date
Dim TrxReason As String
Dim TotalRowsAffected As Long
Dim DNLineVal As Currency

' Create a BP Debit Note by specifying invoice(s)
' Saves records to trnlogbp per line,bpdbcrdet per line,bpdbcrhead one

' A regular debit note doesn't create any Dynamics records in this Form
' but E and H types do in other Forms

' if we can find just one SP credit note line in trnlogsp matching one of the new debit note
' lines then we subtract the new debit note value the from theoreticalBP already in the line.
' If this doesn't update any lines then we look for pallet lines to update instead.


If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid date", vbOKOnly, "Bad Data"
    txtDocDate.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtNetValue) Or Not IsNumeric(txtTaxvalue) Or Not IsNumeric(txtGrossValue) Then
    MsgBox "A numeric field has non numeric data inside", vbOKOnly, "Bad data"
    Exit Sub
End If

If txtNetValue - txtCalcNet <> 0 Then
    MsgBox "The Nett does not equal the total goods, cannot save", vbOKOnly, "Uneven debit note"
    Exit Sub
End If

If txtGrossValue - txtCalcGross <> 0 Then
    MsgBox "The Gross does not equal the total Gross, cannot save", vbOKOnly, "Uneven debit note"
    Exit Sub
End If

If txtTaxvalue - txtCalcTax <> 0 Then
    MsgBox "The VAT does not equal the total VAT, cannot save", vbOKOnly, "Uneven debit note"
    Exit Sub
End If

If CCur(txtTaxvalue) + CCur(txtNetValue) + CCur(txtGrossValue) = 0 Then
    MsgBox "Cannot save with no value", vbOKOnly, "Required data"
    Exit Sub
End If

' check document date valid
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
    
' check VAT code is valid
If Not VATCodeIsValid(txtTaxCode, "PM") Then
    MsgBox txtTaxCode, , "Invalid VAT Code"
    Exit Sub
End If

btnsave.Enabled = False

NoteMustBeDone = True
BPDebitComments.Show vbModal

' rsdebits is the debit note lines in the top window and is table tmp_bpcrdb
' holding one line for each product line being debitted

TotalRowsAffected = 0

' Get next Debit Note Number - (only one series, branch is ignored)
Call getSysNos("BPDB")
IntInvNo = "DN" & gstrBranchNumber & Trim(Str(rsSysNos!numval))
Call incrementSysNos("BPDB")

' position to first debit note product detail line
rsDebits.MoveFirst

' only one reason code can apply to this debit note and one suppliers invoice number
' is used to make up a description. (This is logically incorrect but again we only
' expect 1 supplier invoice per debitnote)

' rsDebits!debitref holds the supplier invoice number

' set goodsmoved flag too

Goodsmoved = 0
Select Case UCase(Left(cmbReasons, 5))
Case Is = "QUANT"
    TrxReason = "N"
    gstrDocumentDescriptionText = "Quantity Overcharge - Inv:" + Trim(rsDebits!DebitRef)
    Goodsmoved = -1
Case Is = "PRICE"
    TrxReason = "P"
    gstrDocumentDescriptionText = "Price Overcharge - Inv:" + Trim(rsDebits!DebitRef)
Case Is = "QUALI"
    TrxReason = "Q"
    gstrDocumentDescriptionText = "Quality - Inv:" + Trim(rsDebits!DebitRef)
Case Is = "RETUR"
    TrxReason = "M"
    gstrDocumentDescriptionText = "Goods Returned - Inv:" + Trim(rsDebits!DebitRef)
    Goodsmoved = -1
Case Is = "OVERC"
    TrxReason = "L"
    gstrDocumentDescriptionText = "Overcharge Letter - Inv:" + Trim(rsDebits!DebitRef)
Case Else
    MsgBox "Please inform IT", , "Illegal Debit Note type"
    TrxReason = "O"
    gstrDocumentDescriptionText = "For Inv:" + Trim(rsDebits!DebitRef)
End Select

' Create a Debit Note Header in dbo_bpdbcrhead

TSQL = "INSERT INTO dbo_bpdbcrhead (Printed,IntInvNo,InvoiceDate" & _
    ",Supplier,Branch,NetValue,TaxValue,GrossValue,BPCurncyID,TxDtlID,TxDtlPerc,CreatdDt," & _
    "CreatdBy,ModifDt,ModifBy,TrxType,Frozen,Reason,DocType,Notes,supplrinvno) VALUES (" & _
    "0,'" + IntInvNo + "'," & _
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
    "'" + TrxReason + "'," & _
    "'D'," + """" + Trim(BPDBComments) + """" + ",'" + rsDebits!DebitRef + "')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
' Save each Debit Note Detail line into trnlogbp

rsDebits.MoveFirst
Do While Not rsDebits.EOF

    ' rsdebits has most of the data we want to create a line in trnlogbp
    ' except salessplit & supplierinvoicedate
    
    ' Normally we are raising this debit note as the BP invoice is posted so
    ' Post BP Invoices hasnt been run and the trnlogbp record hasnt yet been created
    ' so we use pihead or piheadtmp instead
    
    ' try the latter first as the most likely, smallest and therefore quickest
    
    qsql = "SELECT InvoiceDate FROM dbo_piheadtmp"
    qsql = qsql & " WHERE INTINVNO = '" & rsDebits!IntInvNo & "'"
    Set rsPiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsPiHead.BOF And rsPiHead.EOF Then
    Else
      SupplierInvoiceDate = rsPiHead!InvoiceDate
      GoTo got_it
    End If
    
    qsql = "SELECT InvoiceDate FROM dbo_pihead"
    qsql = qsql & " WHERE INTINVNO = '" & rsDebits!IntInvNo & "'"
    Set rsPiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsPiHead.BOF And rsPiHead.EOF Then
    Else
      SupplierInvoiceDate = rsPiHead!InvoiceDate
      GoTo got_it
    End If
    
    MsgBox rsDebits!IntInvNo, , "Cant find the pihead or piheadtmp for "
    SupplierInvoiceDate = #1/1/1900#
    
got_it:
    
    ' set gintSalesSplit (% to salesperson1)
    Call setSalesSplit(Trim(rsDebits!Orderno))
      
    
tom:
    
    Call setSuppressOff(rsDebits!Orderno)
        
    ' SuppliersInvoiceDate has been obtained from pihead or piheadtmp
    
    ' Check it is in open period, if not then set to first open day

    If Format(SupplierInvoiceDate, gconstDDMMYYYY) < Format(PLStartDate, gconstDDMMYYYY) Then
    SupplierInvoiceDate = Format(PLStartDate, gconstDDMMYYYY)
    Else
        SupplierInvoiceDate = Format(SupplierInvoiceDate, gconstDDMMYYYY)
    End If

    ' Create a debit note record in trnlogbp
    
    TSQL = "INSERT INTO dbo_trnlogbp (DynBchNum,SupplierInvoiceNo,SupplierInvoiceDate," & _
    "SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
    "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
    "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
    "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
    "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
    "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
    ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
    ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
    ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
    ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
    ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments) VALUES ("
    TSQL = TSQL + "'N/A','" + Trim(rsDebits!DebitRef) + "'," & _
    "'" + Format(SupplierInvoiceDate, gconstDDMMYYYY) + "'," & _
    Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
    "'" + Trim(rsDebits!branch) + "'," & _
    "'" + rsDebits!OrderType + "'," & _
    "'" + Trim(IntInvNo) + "'," & _
    "'" + rsDebits!Orderno + "/" + rsDebits!AdviceNote + "'," & _
    "'" + Trim(rsDebits!AdviceNote) + "'," & _
    "'" + Trim(rsDebits!Orderno) + "'," & _
    Trim(Str(rsDebits!Line)) + "," & _
    "'" + Trim(rsDebits!Rev) + "',"
    TSQL = TSQL + Trim(Str(rsDebits!coff_no)) + "," & _
    Trim(Str(rsDebits!Coff_suffix)) + "," & _
    Trim(Str(rsDebits!seqno)) + "," & _
    "5," & _
    "'" + Trim(rsDebits!customer) + "'," & _
    "'" + Trim(rsDebits!customer) + "'," & _
    "'" + Trim(rsDebits!Supplier) + "'," & _
    "'" + Trim(rsDebits!Supplier) + "'," & _
    "'" + Trim(rsDebits!works) + "'," & _
    Trim(Str(rsDebits!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsDebits!prodcode), "", Trim(rsDebits!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsDebits!sizeshape), "", Trim(rsDebits!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsDebits!analysiscode), "", Trim(rsDebits!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsDebits!Desc1), "", Trim(rsDebits!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsDebits!Desc2), "", Trim(rsDebits!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Desc3), "", Trim(rsDebits!Desc3)) + "'," & _
    Format(rsDebits!GoodsGBP, "#########0.00") + "," + Format(rsDebits!GoodsOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsDebits!CraneGBP, "#########0.00") + "," + Format(rsDebits!CraneOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsDebits!BandGBP, "#########0.00") + "," + Format(rsDebits!BandOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsDebits!HaulGBP, "#########0.00") + "," + Format(rsDebits!HaulOrderCurncyID, "#########0.00") + ",0,"
    TSQL = TSQL + "'" + Trim(rsDebits!BPper) + "'," & _
    "'" + Trim(rsDebits!HaulPer) + "'," & _
    Str(-rsDebits!qty) + "," & _
    Format(0, "#########0.00") + "," & _
    Format(-rsDebits!Goodslinevalgbp, "#########0.00") + "," + Format(-rsDebits!goodslinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsDebits!cranelinevalgbp, "#########0.00") + "," + Format(-rsDebits!cranelinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsDebits!bandlinevalgbp, "#########0.00") + "," + Format(-rsDebits!bandlinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsDebits!haullinevalgbp, "#########0.00") + "," + Format(-rsDebits!haullinevalordercurncyid, "#########0.00") + ",0," & _
    Str(Goodsmoved) + "," & _
    "'" + rsDebits!DorE + "'," & _
    "'" + IIf(IsNull(rsDebits!Plot), "", Trim(rsDebits!Plot)) + "'," & _
    "'" + IIf(IsNull(rsDebits!LiftStage), "", Trim(rsDebits!LiftStage)) + "'," & _
    "'" + IIf(IsNull(rsDebits!BuyersOrder), "", Trim(rsDebits!BuyersOrder)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Salesperson1), "", Trim(rsDebits!Salesperson1)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Salesperson2), "", Trim(rsDebits!Salesperson2)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Salesperson3), "", Trim(rsDebits!Salesperson3)) + "'," & _
    "'" + IIf(IsNull(rsDebits!TMSpecifier), "", Trim(rsDebits!TMSpecifier)) + "'," & _
    "0," & _
    "'" + IIf(IsNull(rsDebits!shipmthd), "", Trim(rsDebits!shipmthd)) + "'," & _
    "'" + IIf(IsNull(rsDebits!OriginCountry), "", Trim(rsDebits!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsDebits!VehicleType), "", Trim(rsDebits!VehicleType)) + "'," & _
    "''," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
    TSQL = TSQL + "'" + TrxReason + "'," & _
    "'" + rsDebits!DebitRef + "'," & _
    "'" + gstrDocumentDescriptionText + "')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Old method prior to 9/2010 - If any SP credit notes exist for this unique line, update the theoretical
    ' BP of the trnlogsp row by subtracting the bp debit note line value, also update any
    ' unposted records in spcrdettmp
    
    ' Old method was flawed because a Debit Note could be raised this period for a trnlogsp that was entered last period
    ' or last year and would then be "lost".
    
    ' From 9/2010, if a record alredy exists in trnlogsp create a new record in trnlogsp with 0SP and the BP being Debited to the supplier
        
    ' look for a matching SP Credit Note line in trnlogsp
    
    DNLineVal = Format(rsDebits!Goodslinevalgbp + rsDebits!cranelinevalgbp + rsDebits!bandlinevalgbp + rsDebits!haullinevalgbp, "#########0.00")
    qsql = "SELECT branch FROM dbo_trnlogsp WHERE " & _
        "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) + " AND " & _
        "trxtype=7 AND advicenote='" + Trim(rsDebits!AdviceNote) + "' AND seqno=" + Str(rsDebits!seqno)
    Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsTrnLogSP.EOF And rsTrnLogSP.BOF) Then
        rsTrnLogSP.MoveLast
        rsTrnLogSP.MoveFirst
        If rsTrnLogSP.RecordCount > 1 Then
            MsgBox "There is more than one credit note for advice note '" + Trim(rsDebits!AdviceNote) + "', please ask I.T. to update theoretical line value with £" + Format(DNLineVal, "########0.00"), vbOKOnly, "PLEASE RECORD THIS MESSAGE CAREFULLY"
            GoTo no_Updates
        End If
    End If
    
    ' old method - subtract debit note line value from theoreticalBP on this trnlogsp line
    
    ' new method - create a new trnlogsp record here

    TSQL = "UPDATE dbo_trnlogsp SET BPTheoLinevalGBP = BPTheoLinevalGBP + " & Format(-DNLineVal, "#########0.00") & _
        ",modifdt='" + Str(Now()) + "' WHERE " & _
        "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) + " AND " & _
        "trxtype=7 AND advicenote='" + Trim(rsDebits!AdviceNote) + "' AND seqno=" + Str(rsDebits!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TotalRowsAffected = dbCM.RecordsAffected
    
    ' try to subtract debit note line value from theoreticalBP on a credit not line awaiting posting
    ' this should really only be necessary if no trnlogsp line was found
    
    TSQL = "UPDATE dbo_spcrdettmp SET BPTheoLinevalGBP = BPTheoLinevalGBP + " & Format(-DNLineVal, "#########0.00") + ", modifdt='" + Str(Now()) + "' WHERE " & _
        "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) & _
        " AND advicenote='" + Trim(rsDebits!AdviceNote) + "' AND seqno=" + Str(rsDebits!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
    
    ' If the last 2 updates affected no rows this could be a pallet line,
    ' so search for advicenote with /P suffix (old standard)
    
    If TotalRowsAffected = 0 And Left(rsDebits!analysiscode, 4) = Left(gconstZPALLETS, 4) Then
    
        ' it is a pallet line, try to set its theoreticalBP in trnlogsp as before
        
        TSQL = "UPDATE dbo_trnlogsp SET BPTheoLinevalGBP = BPTheoLinevalGBP + " & Format(-DNLineVal, "#########0.00") & _
        ",modifdt='" + Str(Now()) + "' WHERE " & _
        "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) + " AND " & _
        "trxtype=7 AND advicenote='" + Trim(rsDebits!AdviceNote) + "/P' AND seqno=" + Str(rsDebits!seqno)
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
        
        ' subtract debit note line value from theoreticalBP on a credit not line awaiting posting
        ' this should really only be necessary if no trnlogsp line was found
        
        TSQL = "UPDATE dbo_spcrdettmp SET BPTheoLinevalGBP = BPTheoLinevalGBP + " & Format(-DNLineVal, "#########0.00") + ", modifdt='" + Str(Now()) + "' WHERE " & _
            "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
            "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
            "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) & _
            " AND advicenote='" + Trim(rsDebits!AdviceNote) + "/P' AND seqno=" + Str(rsDebits!seqno)
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
        
        ' If the above updates affect no rows and this is a pallet line,
        ' then try to update mid(advicenote,3) with /P suffix (new standard)
        
        If TotalRowsAffected = 0 Then
            TSQL = "UPDATE dbo_trnlogsp SET BPTheoLinevalGBP = BPTheoLinevalGBP + " & Format(-DNLineVal, "#########0.00") & _
            ",modifdt='" + Str(Now()) + "' WHERE " & _
            "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
            "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
            "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) + " AND " & _
            "trxtype=7 AND advicenote='" + Mid(rsDebits!AdviceNote, 3) + "/P' AND seqno=" + Str(rsDebits!seqno)
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
            
            ' same again
            
            TSQL = "UPDATE dbo_spcrdettmp SET BPTheoLinevalGBP = BPTheoLinevalGBP + " & Format(-DNLineVal, "#########0.00") + ", modifdt='" + Str(Now()) + "' WHERE " & _
                "branch='" + gstrBranchNumber + "' AND orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
                "line=" + Trim(Str(rsDebits!Line)) + " AND rev='" + Trim(rsDebits!Rev) + "' AND " & _
                "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND coff_suffix=" + Trim(Str(rsDebits!Coff_suffix)) & _
                " AND advicenote='" + Mid(rsDebits!AdviceNote, 3) + "/P' AND seqno=" + Str(rsDebits!seqno)
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            TotalRowsAffected = TotalRowsAffected + dbCM.RecordsAffected
        End If
    End If
    
    If TotalRowsAffected = 0 And (UCase(Trim(cmbReasons.Text)) <> "OVERCHARGE LETTER") Then
        
        'DON'T DISPLAY MESSAGE IF OVERCHARGE LETTER - NO SP CREDIT ROW WOULD EXIST!
        
        MsgBox "Cannot find any SP credit rows to update for advicenote '" + Trim(rsDebits!AdviceNote) + "'. Cannot update theoretical BP value", vbOKOnly, "PLEASE RECORD THIS MESSAGE CAREFULLY"
    End If
    
no_Updates:
    rsDebits.MoveNext
Loop

MsgBox IntInvNo, , "Created New Debit Note"

' Put the new debit note number into all product records in the temp table now
' and copy them to the permanent table dbo_bpdbcrdet

TSQL = "UPDATE tmp_bpcrdb SET intinvno='" + IntInvNo + "'"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "INSERT INTO dbo_bpdbcrdet SELECT * FROM tmp_bpcrdb"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Unload BPDebitMain

End Sub

Private Sub cmbAdvicenote_Click()

' clear the bottom grid

clearBPGrid

' populate product combo with line description

PopulateProductCombo

End Sub

Private Sub cmbProducts_Click()
Dim strTempLine As String
If Trim(cmbProducts) = "" Then Exit Sub

' 1/5/08 itemdata now used to cope with line number > 1000
'txtProdLine = Trim(Right(cmbProducts, 3))
txtProdLine = cmbProducts.ItemData(cmbProducts.ListIndex)
strTempLine = Mid(cmbProducts, 61)
txtdealno = Trim(Left(Trim(strTempLine), 9))

populateBPgrid
End Sub

Private Sub cmbSupplier_Click()


Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then Exit Sub

' 11/12/2008 VAT code and rate are now picked up from the invoice being debitted rather than Supplier
'Call getTaxActIndx(rsSupplier!taxschid)
'If Not OK Then Exit Sub
'txtTaxCode = rsSupplier!taxschid
'txtTaxRate = Str(gcurTXDTLPCT)

'Populate supplier advice note  list

cmbadvicenote.Clear

If bpDebitScreenCalled = True Then
    qsql = "SELECT DISTINCT dbo_pidettmp.advicenote FROM dbo_piheadtmp,dbo_pidettmp WHERE " & _
        "dbo_pidettmp.intinvno=dbo_piheadtmp.intinvno AND dbo_pidettmp.branch='" + gstrBranchNumber + "' AND " & _
        " dbo_piheadtmp.branch='" + gstrBranchNumber + "' AND dbo_piheadtmp.supplier='" & _
        Left(cmbSupplier, 10) + "' ORDER BY advicenote"
    Set rsPiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
Else
    qsql = "SELECT DISTINCT dbo_pidet.advicenote FROM dbo_pihead,dbo_pidet WHERE " & _
        "dbo_pidet.intinvno=dbo_pihead.intinvno AND dbo_pidet.branch='" + gstrBranchNumber + "' AND " & _
        "dbo_pihead.supplier='" + Left(cmbSupplier, 10) + "' ORDER BY advicenote"
    Set rsPiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    DoEvents
End If

If rsPiHead.BOF And rsPiHead.EOF Then
    MsgBox "There are no BP invoices on file for this supplier", vbOKOnly, "No data"
    Exit Sub
End If

rsPiHead.MoveLast
rsPiHead.MoveFirst

Do While Not rsPiHead.EOF
    cmbadvicenote.AddItem rsPiHead!AdviceNote
    rsPiHead.MoveNext
Loop



End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtDocDate.SetFocus
End Sub

Private Sub Form_Load()
BPDBReady = False
BPDBComments = ""

If BPDBCalled = True Then
    cmbSupplier.AddItem SPCRSupplr
    cmbSupplier.AddItem SPCRHaulier
Else
    If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
        rsAllSuppliers.MoveFirst
        Do While Not rsAllSuppliers.EOF
            cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
            rsAllSuppliers.MoveNext
        Loop
    End If
End If

grdBPInv.Cols = 8
grdBPInv.Rows = 1
grdDebit.Cols = 8
grdDebit.Rows = 1

RestartForm
qsql = "SELECT * FROM tmp_bpcrdb"
Set rsDebits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

If bpDebitScreenCalled = True Then
    cmbSupplier = BPInvMain.cmbSupplier
    cmbReasons = "Overcharge Letter"
    cmbReasons.Enabled = False
    txtDocDate = Format(Now(), gconstDDMMYYYY)
    txtNetValue = ovcNet
    txtTaxvalue = ovcTax
    txtGrossValue = ovcGross
    txtGrossValue.Enabled = False
    cmbSupplier.Enabled = False
    cmbSupplier_Click
    cmbadvicenote.AddItem BPInvMain.txtAdviceNote
    cmbadvicenote = BPInvMain.txtAdviceNote
    cmbAdvicenote_Click
End If

If DebitFromSvc = True Then
    cmbSupplier = BPSvcInvMain.cmbSupplier
    cmbReasons = "Overcharge Letter"
    cmbReasons.Enabled = False
    txtDocDate = Format(Now(), gconstDDMMYYYY)
    txtNetValue = ovcNet
    txtTaxvalue = ovcTax
    txtGrossValue = ovcGross
    txtNetValue.Enabled = False
    txtTaxvalue.Enabled = False
    txtGrossValue.Enabled = False
    cmbSupplier.Enabled = False
    cmbSupplier_Click
    cmbadvicenote.AddItem rsBPInv!AdviceNote
    cmbadvicenote = rsBPInv!AdviceNote
    cmbAdvicenote_Click
End If

If BPDBCalled = True Then
    txtDocDate = Format(Now(), gconstDDMMYYYY)
    Select Case SPCreditMain.cmbCRReasons.ListIndex
    Case 0
        cmbReasons = SPCRReason0
    Case 1
        cmbReasons = SPCRReason1
    Case 2
        cmbReasons = SPCRReason2
    Case 3
        cmbReasons = SPCRReason3
    End Select
    txtNetValue = SPCreditMain.txtInvGoods
    cmbSupplier = SPCRSupplr
    cmbSupplier_Click
    
    
End If
    

BPDBReady = True

End Sub

Private Sub Form_Unload(Cancel As Integer)


Set rsDebits = Nothing

Set rsInvProdList = Nothing
Set rsInvSizeList = Nothing
End Sub

Private Sub grdBPInv_DblClick()

If Trim(cmbReasons = "") Then
    MsgBox "Please select a reason", vbOKOnly, "Required data"
    cmbReasons.SetFocus
    Exit Sub
End If


' rsInvSizeList is the temp recordset of all pidet lines (with a few added pihead fields)
' for the chosen Advice Note/Product called from cmbProducts_click
' position to the record corresponding to the chosen row
rsInvSizeList.MoveFirst
rsInvSizeList.Move grdBPInv.Row - 1

' Check that the chosen invoice isnt already in the top grid

qsql = "SELECT branch FROM tmp_bpcrdb WHERE branch='" + Trim(rsInvSizeList!branch) + "' AND " & _
    "ordertype='" + rsInvSizeList!OrderType + "'  AND " & _
    "advicenote='" + rsInvSizeList!AdviceNote + "' AND orderno='" + rsInvSizeList!Orderno + "' AND " & _
    "line=" + Str(rsInvSizeList!Line) + " AND rev='" + rsInvSizeList!Rev + "' AND " & _
    "coff_no=" + Str(rsInvSizeList!coff_no) + " AND coff_suffix=" + Str(rsInvSizeList!Coff_suffix) + " AND " & _
    "seqno=" + Str(rsInvSizeList!seqno)
Set rsTemp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsTemp.EOF And rsTemp.BOF) Then
    MsgBox "You cannot add the same line twice", vbOKOnly, "Cannot add row"
    Exit Sub
End If

' is the VAT code and rate already set for this Debit Note by a previous line ?
If Len(Trim(txtTaxCode)) = 0 Then
    ' first invoice line being clicked so set the VAT code and rate for the Debit Note
    txtTaxCode = rsInvSizeList!TXDTLID
    Call getTaxActIndx(txtTaxCode)
    txtTaxRate = gcurTXDTLPCT
Else
    ' check VAT code on new line matches code already set for the Debit Note
    If Trim(txtTaxCode) <> Trim(rsInvSizeList!TXDTLID) Then
        MsgBox "VAT Code is set to " & txtTaxCode & " for previous invoices", , "You cant select an invoice with a different VAT code"
        Exit Sub
    End If
End If
    
bpDBAdd = True
cmbSupplier.Enabled = False
cmbReasons.Enabled = False

' call the screen to display the invoice line and allow changes to qty, price etc for the Debit Note
' Saved records are added  to table tmp_bpcrdb
BPDebitSize2.Show vbModal

' read tmp_bpcrdb into recordset rsdebits and dispplay in top grid grdDebit
PopulateDebitGrid

End Sub

Private Sub txtNetValue_Change()
If BPDBReady = True Then
    If Not IsNumeric(txtNetValue) Then
        Beep
        Exit Sub
    End If
    If IsNumeric(txtTaxvalue) Then
        txtGrossValue = CCur(txtNetValue) + CCur(txtTaxvalue)
    End If
End If
End Sub

Private Sub txtNetValue_LostFocus()
If BPDBReady = True Then
    If Not IsNumeric(txtNetValue) Then
        txtNetValue = 0
        Exit Sub
    End If
    If IsNumeric(txtTaxvalue) Then
        txtGrossValue = CCur(txtNetValue) + CCur(txtTaxvalue)
    End If
End If
End Sub

Private Sub txtTaxValue_Change()
If BPDBReady = True Then
    If Not IsNumeric(txtTaxvalue) Then
        Beep
        Exit Sub
    End If
    If IsNumeric(txtNetValue) Then
        txtGrossValue = CCur(txtNetValue) + CCur(txtTaxvalue)
    End If
End If
End Sub

Private Sub txtTaxValue_LostFocus()
If BPDBReady = True Then
    If Not IsNumeric(txtTaxvalue) Then
        txtTaxvalue = 0
        Exit Sub
    End If
    If IsNumeric(txtNetValue) Then
        txtGrossValue = CCur(txtNetValue) + CCur(txtTaxvalue)
    End If
End If
End Sub

Sub RestartForm()

txtDocDate = Now()
TSQL = "DELETE * FROM tmp_bpcrdb"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
cmbSupplier.Enabled = True
cmbReasons.Enabled = True
txtDocDate.Enabled = True
btnsave.Enabled = True
Temp_BP_Db_No = "DBtmp"

End Sub
Sub PopulateProductCombo()
Dim LongString As String * 60
Dim strLong As String * 60

If Trim(cmbadvicenote) = "" Then Exit Sub

' Populate product list

If bpDebitScreenCalled = True Or DebitFromSvc = True Then
    qsql = "SELECT DISTINCT orderno,line,desc1 FROM dbo_piheadtmp,dbo_pidettmp WHERE " & _
        "dbo_pidettmp.supplier='" + Left(cmbSupplier, 10) + "' AND " & _
        "dbo_pidettmp.advicenote='" + Left(cmbadvicenote, 10) & _
        "' ORDER BY desc1"
    Set rsInvProdList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
Else
    qsql = "SELECT DISTINCT orderno,line,desc1 FROM dbo_pihead,dbo_pidet WHERE " & _
        "dbo_pidet.supplier='" + Left(cmbSupplier, 10) + "' AND " & _
        "dbo_pidet.advicenote='" + Left(cmbadvicenote, 10) & _
        "' ORDER BY desc1"
    Set rsInvProdList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
End If

cmbProducts.Clear
If rsInvProdList.EOF Then Exit Sub
rsInvProdList.MoveLast
rsInvProdList.MoveFirst
Do While Not rsInvProdList.EOF
' BINV/417
    LongString = rsInvProdList!Desc1
    strLong = LongString
        
    cmbProducts.AddItem strLong + "  " + Trim(rsInvProdList!Orderno) + "        " + Trim(Str(rsInvProdList!Line))
    cmbProducts.ItemData(cmbProducts.NewIndex) = rsInvProdList!Line
    rsInvProdList.MoveNext
Loop

End Sub
Sub populateBPgrid()

' populate recordset rsInvSizeList with the invoice lines for this Advice Note/Product
' then display the new recordset in the bottom grid

clearBPGrid

If bpDebitScreenCalled = True Or DebitFromSvc = True Then
    qsql = "SELECT dbo_pidettmp.*,dbo_piheadtmp.TxDtlID FROM dbo_pidettmp,dbo_piheadtmp"
    qsql = qsql & " WHERE dbo_pidettmp.IntInvNo = dbo_piheadtmp.IntInvNo"
    qsql = qsql & " AND dbo_pidettmp.supplier = '" & Left(cmbSupplier, 10) & "'"
    qsql = qsql & " AND advicenote = '" & cmbadvicenote & "'"
    qsql = qsql & " AND line = " & Trim(Str(txtProdLine))
    qsql = qsql & " AND orderno= '" & Trim(txtdealno) & "'"
    qsql = qsql & " ORDER BY seqno"
Else
    qsql = "SELECT dbo_pidet.*,dbo_pihead.TxDtlID FROM dbo_pidet,dbo_pihead"
    qsql = qsql & " WHERE dbo_pidet.IntInvNo = dbo_pihead.IntInvNo"
    qsql = qsql & " AND dbo_pidet.supplier = '" & Left(cmbSupplier, 10) & "'"
    qsql = qsql & " AND advicenote = '" & cmbadvicenote & "'"
    qsql = qsql & " AND line = " & Trim(Str(txtProdLine))
    qsql = qsql & " AND orderno= '" & Trim(txtdealno) & "'"
    qsql = qsql & " ORDER BY seqno"
End If
Set rsInvSizeList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    
If rsInvSizeList.BOF And rsInvSizeList.EOF Then
    MsgBox "Product has no lines"
    Exit Sub
End If

rsInvSizeList.MoveLast
rsInvSizeList.MoveFirst

'If rsInvSizeList.RecordCount > 0 Then
    grdBPInv.AllowUserResizing = flexResizeColumns
    grdBPInv.Rows = rsInvSizeList.RecordCount + 1
    grdBPInv.FixedRows = 1
    grdBPInv.Cols = 10
    grdBPInv.ColWidth(0) = 1000
    grdBPInv.ColWidth(1) = 1000
    grdBPInv.ColWidth(2) = 1000
    grdBPInv.ColWidth(3) = 1000
    grdBPInv.ColWidth(4) = 1000
    grdBPInv.ColWidth(5) = 1000
    grdBPInv.ColWidth(6) = 1000
    grdBPInv.ColWidth(7) = 1000
    grdBPInv.ColWidth(8) = 1000
    grdBPInv.ColWidth(9) = 1200
    grdBPInv.Row = 0
    grdBPInv.Col = 0
    grdBPInv.Text = "Advice Note"
    grdBPInv.Col = 1
    grdBPInv.Text = "Order No"
    grdBPInv.Col = 2
    grdBPInv.Text = "Call Off"
    grdBPInv.Col = 3
    grdBPInv.Text = "Plot"
    grdBPInv.Col = 4
    grdBPInv.Text = "Qty"
    grdBPInv.Col = 5
    grdBPInv.Text = "Goods"
    grdBPInv.Col = 6
    grdBPInv.Text = "Crane"
    grdBPInv.Col = 7
    grdBPInv.Text = "Banding"
    grdBPInv.Col = 8
    grdBPInv.Text = "Haulage"
    grdBPInv.Col = 9
    grdBPInv.Text = "Total"
    
    grdBPInv.Row = 0
    rsInvSizeList.MoveFirst
    Do Until rsInvSizeList.EOF
        grdBPInv.Row = grdBPInv.Row + 1
        grdBPInv.Col = 0
        grdBPInv.Text = Trim(rsInvSizeList!AdviceNote)
        grdBPInv.Col = 1
        grdBPInv.Text = Trim(rsInvSizeList!Orderno)
        grdBPInv.Col = 2
        grdBPInv.Text = Trim(Str(rsInvSizeList!coff_no))
        grdBPInv.Col = 3
        grdBPInv.Text = IIf(IsNull(rsInvSizeList!Plot), "", rsInvSizeList!Plot)
        grdBPInv.Col = 4
        grdBPInv.Text = Format(rsInvSizeList!qty, "########0.000")
        grdBPInv.Col = 5
        grdBPInv.Text = Format(rsInvSizeList!Goodslinevalgbp, "########0.00")
        grdBPInv.Col = 6
        grdBPInv.Text = Format(rsInvSizeList!cranelinevalgbp, "########0.00")
        grdBPInv.Col = 7
        grdBPInv.Text = Format(rsInvSizeList!bandlinevalgbp, "########0.00")
        grdBPInv.Col = 8
        grdBPInv.Text = Format(rsInvSizeList!haullinevalgbp, "########0.00")
        grdBPInv.Col = 9
        grdBPInv.Text = Format(CCur(Format(rsInvSizeList!Goodslinevalgbp, "########0.00")) + CCur(Format(rsInvSizeList!cranelinevalgbp, "########0.00")) + CCur(Format(rsInvSizeList!bandlinevalgbp, "########0.00")) + CCur(Format(rsInvSizeList!haullinevalgbp, "########0.00")), "#########0.00")
        rsInvSizeList.MoveNext
    Loop
'End If

End Sub

Sub clearBPGrid()

If grdBPInv.Rows > 0 Then
    grdBPInv.FixedRows = 0
End If
grdBPInv.Rows = 0
grdBPInv.Cols = 0

End Sub

Sub PopulateDebitGrid()

Dim totalNet As Currency
Dim totaltax As Currency
Dim totalgrs As Currency

clearDebitGrid

qsql = "SELECT * FROM tmp_bpcrdb "
Set rsDebits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
If rsDebits.EOF And rsDebits.BOF Then Exit Sub

rsDebits.MoveLast
rsDebits.MoveFirst

grdDebit.AllowUserResizing = flexResizeColumns
grdDebit.Rows = rsDebits.RecordCount + 1
grdDebit.FixedRows = 1
grdDebit.Cols = 10
grdDebit.ColWidth(0) = 1000
grdDebit.ColWidth(1) = 1000
grdDebit.ColWidth(2) = 1000
grdDebit.ColWidth(3) = 1000
grdDebit.ColWidth(4) = 1000
grdDebit.ColWidth(5) = 1000
grdDebit.ColWidth(6) = 1000
grdDebit.ColWidth(7) = 1000
grdDebit.ColWidth(8) = 1000
grdDebit.ColWidth(9) = 1200
grdDebit.Row = 0
grdDebit.Col = 0
grdDebit.Text = "Advice Note"
grdDebit.Col = 1
grdDebit.Text = "Order No"
grdDebit.Col = 2
grdDebit.Text = "Call Off"
grdDebit.Col = 3
grdDebit.Text = "Plot"
grdDebit.Col = 4
grdDebit.Text = "Qty"
grdDebit.Col = 5
grdDebit.Text = "Goods"
grdDebit.Col = 6
grdDebit.Text = "Crane"
grdDebit.Col = 7
grdDebit.Text = "Banding"
grdDebit.Col = 8
grdDebit.Text = "Haulage"
grdDebit.Col = 9
grdDebit.Text = "Total"

grdDebit.Row = 0
txtCalcNet = Format(0, "########0.00")
txtCalcTax = Format(0, "########0.00")
txtCalcGross = Format(0, "########0.00")

totalNet = 0#
totaltax = 0#
totalgrs = 0#
rsDebits.MoveFirst
Do While Not rsDebits.EOF
    grdDebit.Row = grdDebit.Row + 1
    
    grdDebit.Col = 0
    grdDebit.Text = Trim(rsDebits!AdviceNote)
    grdDebit.Col = 1
    grdDebit.Text = Trim(rsDebits!Orderno)
    grdDebit.Col = 2
    grdDebit.Text = Trim(Str(rsDebits!coff_no))
    grdDebit.Col = 3
    grdDebit.Text = IIf(IsNull(rsDebits!Plot), "", rsDebits!Plot)
    grdDebit.Col = 4
    grdDebit.Text = Format(rsDebits!qty, "#########0.000")
    grdDebit.Col = 5
    grdDebit.Text = Format(rsDebits!Goodslinevalgbp, "#########0.00")
    grdDebit.Col = 6
    grdDebit.Text = Format(rsDebits!cranelinevalgbp, "#########0.00")
    grdDebit.Col = 7
    grdDebit.Text = Format(rsDebits!bandlinevalgbp, "#########0.00")
    grdDebit.Col = 8
    grdDebit.Text = Format(rsDebits!haullinevalgbp, "#########0.00")
    grdDebit.Col = 9
    grdDebit.Text = Format(rsDebits!Goodslinevalgbp + rsDebits!cranelinevalgbp + rsDebits!bandlinevalgbp + rsDebits!haullinevalgbp, "#########0.00")

    totalNet = totalNet + CCur(grdDebit.Text)
   
    rsDebits.MoveNext
Loop

txtCalcNet = Format(totalNet, "#########0.00")
txtCalcTax = Format(CCur(totalNet) * (CCur(txtTaxRate) / 100), "########0.00")
txtCalcGross = Format(CCur(txtCalcNet) + CCur(txtCalcTax), "########0.00")

End Sub

Sub clearDebitGrid()

If grdDebit.Rows > 0 Then
    grdDebit.FixedRows = 0
End If
grdDebit.Rows = 0
grdDebit.Cols = 0

End Sub



