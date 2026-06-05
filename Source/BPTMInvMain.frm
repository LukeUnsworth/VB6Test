VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPTMInvMain 
   Caption         =   "Confirm Taylor Maxwell Stockyard Prices"
   ClientHeight    =   4995
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12195
   Icon            =   "BPTMInvMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4995
   ScaleWidth      =   12195
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox cmbsupplier 
      Enabled         =   0   'False
      Height          =   285
      Left            =   840
      MaxLength       =   10
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   60
      Width           =   1815
   End
   Begin VB.TextBox txtBPNet 
      Alignment       =   1  'Right Justify
      BackColor       =   &H0080FFFF&
      Enabled         =   0   'False
      Height          =   285
      Left            =   8580
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   4680
      Width           =   1335
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save and Post Transaction"
      Height          =   495
      Left            =   10020
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   4440
      Width           =   2175
   End
   Begin MSFlexGridLib.MSFlexGrid grdBPInvoice 
      Height          =   3795
      Left            =   120
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   540
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   6694
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSMask.MaskEdBox txtInvoiceDate 
      Height          =   255
      Left            =   4260
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   60
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtInvoiceDueDate 
      Height          =   255
      Left            =   10620
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   60
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   12180
      Y1              =   420
      Y2              =   420
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label3 
      Caption         =   "Invoice Date"
      Height          =   255
      Left            =   2940
      TabIndex        =   7
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Due Date"
      Height          =   255
      Left            =   10560
      TabIndex        =   6
      Top             =   60
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Total Goods"
      Height          =   255
      Left            =   7380
      TabIndex        =   3
      Top             =   4680
      Width           =   1695
   End
End
Attribute VB_Name = "BPTMInvMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnsave_Click()

Dim cDealstr As String, txtNetValue As Currency
Dim txtTaxvalue As Currency, txtGrossValue As Currency, rs1 As Recordset
Dim rsNos As Recordset, bpbatchno As String
Dim rssppend As Recordset, JrnEntryNo As Long, GLTrxType As String
Dim StockGLCode As String, StockGLIndex As Long, rsGLStk As Recordset
Dim PurchGLCode As String, rsGLPur As Recordset
Dim se1 As String, se2 As String, se3 As String, se4 As String, se5 As String

MsgBox "BP TM INVOICE MAIN ERROR!" & Chr(10) & Chr(10) & "This function should not be used, if you're sure it is please speak to IT about setting up the split nominal codes first.", vbCritical, "Please note...."
Exit Sub

'Need to create a GL journal, PIHead, PIDet and TrnlogBP records
btnsave.Enabled = False
'Get Syskey for stock GL account
qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='STKVALGL'"
Set rsNos = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsNos.EOF And rsNos.BOF Then
    MsgBox "No SYSKEYS record found for 'STKVALGL', cannot create journal", vbOKOnly, "Setup Problem"
    Exit Sub
End If
StockGLCode = rsNos!keyval
se1 = Mid(Trim(rsNos!keyval), 1, 3)
se2 = Mid(Trim(rsNos!keyval), 5, 3)
'se3 = Mid(Trim(rsNos!keyval), 9, 2)
'se4 = Mid(Trim(rsNos!keyval), 12, 1)
'se5 = Mid(Trim(rsNos!keyval), 14, 2)
'13/11/23 segment3 changed to 3 digits, segment4 changed to 2 digits, so segments 3,4 & 5 need to change
se3 = Mid(Trim(rsNos!keyval), 9, 3)
se4 = Mid(Trim(rsNos!keyval), 13, 2)
se5 = Mid(Trim(rsNos!keyval), 16, 2)
'13/11/23 end

qsql = "SELECT actindx FROM GL_Account_Mstr WHERE " & _
        "actnumbr_1='" + se1 + "' AND " & _
        "actnumbr_2='" + se2 + "' AND " & _
        "actnumbr_3='" + se3 + "' AND " & _
        "actnumbr_4='" + se4 + "' AND " & _
        "actnumbr_5='" + se5 + "'"
Set rsGLStk = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsGLStk.BOF And rsGLStk.EOF Then
    MsgBox "Cannot find Dynamics GL account for Stock value GL Distribution. Cannot create journal", vbOKOnly, "Setup Problem"
    Exit Sub
End If
StockGLIndex = rsGLStk!actindx

'Get Syskey for purchases GL account
'SPLIT NOMINAL CODE HERE - SEE ABOVE AS DOESN'T LOOK LIKE THIS IS USED ANY MORE
Call getPurchActIndx(gstrBranchNumber, Format(txtInvoiceDate, gconstDDMMYYYY))
'##############################################################################

'Get Syskey for journal type
qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='GLINTTYPE'"
Set rsNos = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsNos.EOF And rsNos.BOF Then
    MsgBox "No SYSKEYS record found for 'GLINTTYPE', cannot create journal", vbOKOnly, "Setup Problem"
    Exit Sub
End If
GLTrxType = Trim(rsNos!keyval)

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

'Check if DynDocNo will conlflict
retry_Dupecheck:
qsql = "SELECT docnumbr FROM pm_key_mstr WHERE docnumbr='" + Trim(cDealstr) + "'"
Set rsPMkeyMstr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPMkeyMstr.EOF And rsPMkeyMstr.BOF Then
    'OK, no duplication
Else
    cDealstr = "A" + cDealstr
    GoTo retry_Dupecheck
End If

'Set save vars
txtNetValue = Format(txtBPNet, "########0.00")
txtTaxvalue = Format(0, "#######0.00")
txtGrossValue = Format(txtBPNet, "#########0.00")

'Get next invoice number
Call getSysNos("TMPBPIV")
Call incrementSysNos("TMPBPIV")
gstrInternalBPInvoiceno = Trim(gstrBranchNumber) & Trim(Str(rsSysNos!numval))

'Get next GL batch number
Call getSysNos("GLBN" & gstrBranchNumber)
Call incrementSysNos("GLBN" & gstrBranchNumber)
bpbatchno = "GLBN" + gstrBranchNumber + "/" + Trim(Str(rsNos!numval))

TSQL = "INSERT INTO dbo_pihead (BPBatchNo,IntInvNo,SupplrInvNo,InvoiceDate," & _
"InvoiceDueDate,Supplier,Branch,NetValue,TaxValue,GrossValue,BPCurncyID," & _
"TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,DynDocNo,DynNote,TrxType,Frozen) VALUES (" & _
"'" + bpbatchno + "'," & _
"'" + Trim(gstrInternalBPInvoiceno) + "'," & _
"'TMGROUP'," & _
"'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
"'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
"'" + Left(cmbsupplier, 10) + "'," & _
"'" + gstrBranchNumber + "'," & _
Str(txtNetValue) + "," & _
Str(txtTaxvalue) + "," & _
Str(txtGrossValue) + "," & _
"'GBP'," & _
"'N/A'," & _
Str(0) + "," & _
"'" + Str(Now()) + "'," & _
"'" + DBUser + "'," & _
"'" + Str(Now()) + "'," & _
"'" + DBUser + "'," & _
"'" + cDealstr + "'," & _
"'TM Internal Invoice',9," + Str(0) + ")"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

TSQL = "UPDATE tmp_pidettmp SET intinvno='" + Trim(gstrInternalBPInvoiceno) + "'"
dbTMP.Execute TSQL, dbSeeChanges

TSQL = "INSERT INTO dbo_pidettmp SELECT * FROM tmp_pidettmp"
dbTMP.Execute TSQL, dbSeeChanges

rsBPInv.MoveFirst
Do While Not rsBPInv.EOF
    
    ' gcurwork is a hash total to see if any fields hold a value
    gcurWork = rsBPInv!GoodsGBP + rsBPInv!GoodsOrderCurncyID + rsBPInv!GoodsEUR + rsBPInv!CraneGBP + rsBPInv!CraneOrderCurncyID + rsBPInv!CraneEUR + rsBPInv!BandGBP + rsBPInv!BandOrderCurncyID + rsBPInv!BandEUR + rsBPInv!HaulGBP + rsBPInv!HaulOrderCurncyID + rsBPInv!HaulEUR + rsBPInv!Goodslinevalgbp + rsBPInv!goodslinevalordercurncyid + rsBPInv!GoodsLinevalEUR + rsBPInv!cranelinevalgbp + rsBPInv!cranelinevalordercurncyid + rsBPInv!CraneLinevalEUR + rsBPInv!bandlinevalgbp + rsBPInv!bandlinevalordercurncyid + rsBPInv!BandLinevalEUR + rsBPInv!haullinevalgbp + rsBPInv!haullinevalordercurncyid + rsBPInv!HaulLinevalEUR
    If gcurWork = 0 Then GoTo SkipThisBPLine

    ' set gintSalesSplit (% to salesperson1)
    Call setSalesSplit(Trim(rsBPInv!Orderno))
    
    ' update the sop_header to show that the order has been changed
    
    TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsBPInv!Orderno) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    'Create trnlogbp record for each detail line for invoice
    
    TSQL = "INSERT INTO dbo_trnlogbp (SupplierInvoiceNo,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
    "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
    "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
    "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
    "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
    "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
    ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
    ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
    ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
    ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
    ",comments,CreatdDt,CreatdBy,ModifDt,ModifBy,DynBchNum) VALUES ("
    TSQL = TSQL + "'TMGROUP'," & _
    "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
    Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
    "'" + Trim(rsBPInv!branch) + "'," & _
    "'" + rsBPInv!OrderType + "'," & _
    "'" + Trim(rsBPInv!IntInvNo) + "'," & _
    "'" + Trim(cDealstr) + "'," & _
    "'" + Trim(rsBPInv!AdviceNote) + "'," & _
    "'" + Trim(rsBPInv!Orderno) + "'," & _
    Trim(Str(rsBPInv!Line)) + "," & _
    "'" + Trim(rsBPInv!Rev) + "',"
    TSQL = TSQL + Str(rsBPInv!coff_no) + "," & _
    Trim(Str(rsBPInv!COFF_Suffix)) + "," & _
    Trim(Str(rsBPInv!seqno)) + "," & _
    "9," & _
    "'" + Trim(rsBPInv!customer) + "'," & _
    "'" + Trim(rsBPInv!customer) + "'," & _
    "'" + Trim(rsBPInv!Supplier) + "'," & _
    "'" + Trim(rsBPInv!Supplier) + "'," & _
    "'" + Trim(rsBPInv!works) + "'," & _
    "1," & _
    "'" + IIf(IsNull(rsBPInv!prodcode), "", Trim(rsBPInv!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!sizeshape), "", Trim(rsBPInv!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!analysiscode), "", Trim(rsBPInv!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsBPInv!Desc1), "", Trim(rsBPInv!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsBPInv!Desc2), "", Trim(rsBPInv!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!Desc3), "", Trim(rsBPInv!Desc3)) + "'," & _
    Format(rsBPInv!GoodsGBP, "#########0.00") + "," + Format(rsBPInv!GoodsOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsBPInv!CraneGBP, "#########0.00") + "," + Format(rsBPInv!CraneOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsBPInv!BandGBP, "#########0.00") + "," + Format(rsBPInv!BandOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsBPInv!HaulGBP, "#########0.00") + "," + Format(rsBPInv!HaulOrderCurncyID, "#########0.00") + ",0,"
    TSQL = TSQL + "'" + Trim(rsBPInv!BPper) + "'," & _
    "'" + Trim(rsBPInv!HaulPer) + "'," & _
    Str(rsBPInv!qty) + "," & _
    Format(rsBPInv!BPTheoLineValGBP, "#########0.00") + "," & _
    Format(rsBPInv!Goodslinevalgbp, "#########0.00") + "," + Format(rsBPInv!goodslinevalordercurncyid, "#########0.00") + ",0," & _
    Format(rsBPInv!cranelinevalgbp, "#########0.00") + "," + Format(rsBPInv!cranelinevalordercurncyid, "#########0.00") + ",0," & _
    Format(rsBPInv!bandlinevalgbp, "#########0.00") + "," + Format(rsBPInv!bandlinevalordercurncyid, "#########0.00") + ",0," & _
    Format(rsBPInv!haullinevalgbp, "#########0.00") + "," + Format(rsBPInv!haullinevalordercurncyid, "#########0.00") + ",0," & _
    Str(rsBPInv!Goodsmoved) + "," & _
    "'" + rsBPInv!DorE + "'," & _
    "'" + IIf(IsNull(rsBPInv!Plot), "", Trim(rsBPInv!Plot)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!LiftStage), "", Trim(rsBPInv!LiftStage)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!BuyersOrder), "", Trim(rsBPInv!BuyersOrder)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!Salesperson1), "", Trim(rsBPInv!Salesperson1)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!Salesperson2), "", Trim(rsBPInv!Salesperson2)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!Salesperson3), "", Trim(rsBPInv!Salesperson3)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!TMSpecifier), "", Trim(rsBPInv!TMSpecifier)) + "'," & _
    "0," & _
    "'" + IIf(IsNull(rsBPInv!shipmthd), "", Trim(rsBPInv!shipmthd)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!OriginCountry), "", Trim(rsBPInv!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsBPInv!VehicleType), "", Trim(rsBPInv!VehicleType)) + "'," & _
    "'TM Internal Invoice'," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "','" + Trim(bpbatchno) + "')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Remove the sidetpend record so a second BP can't be posted
    
    TSQL = "DELETE FROM dbo_sidetpend WHERE " & _
    "branch='" + Trim(rsBPInv!branch) + "' AND " & _
    "ordertype='" + Trim(rsBPInv!OrderType) + "' AND " & _
    "advicenote='" + Trim(rsBPInv!AdviceNote) + "' AND " & _
    "orderno='" + Trim(rsBPInv!Orderno) + "' AND " & _
    "line=" + Trim(rsBPInv!Line) + " AND " & _
    "coff_no=" + Str(rsBPInv!coff_no) + " AND " & _
    "coff_suffix=" + Trim(rsBPInv!COFF_Suffix) + " AND " & _
    "seqno=" + Trim(Str(rsBPInv!seqno))
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
    'See if any sidetpend lines still exist for this advicenote
    'and supplier. If not, then it's safe to remove
    'the siheadpend record
    
    qsql = "SELECT tminvoiceno FROM dbo_sidetpend WHERE supplier='" + Trim(rsBPInv!Supplier) + "' AND " & _
    " advicenote='" + Trim(rsBPInv!AdviceNote) + "'"
    Set rssppend = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rssppend.BOF And rssppend.EOF Then
        TSQL = "DELETE FROM dbo_siheadpend WHERE advicenote='" + Trim(rsBPInv!AdviceNote) + "' AND " & _
        "customer='" + Trim(rsBPInv!customer) + "'"
    End If
SkipThisBPLine:
    rsBPInv.MoveNext
Loop

rsBPInv.MoveFirst

'Create DYNAMICS data
'Get and increment next journal number
qsql = "SELECT njrnlent FROM GL_SETP"
Set rsNos = dbCM.OpenRecordset(qsql, dbOpenDynaset)
JrnEntryNo = rsNos!njrnlent
rsNos.Edit
rsNos!njrnlent = JrnEntryNo + 1
rsNos.Update

TSQL = "INSERT INTO BATCH_HEADERS (bchsourc,bachnumb,series," & _
    "numoftrx,bachfreq,bchcomnt,bchtotal,creatddt,bchsttus," & _
    "origin,cntrltrx,cntrltot) VALUES ('GL_Normal','" + Trim(bpbatchno) + "'," & _
    "2,1,1,'From BrickInvoicing System'," + Format(txtBPNet, "########0.00") + "," & _
    "'" + Format(Now(), gconstDDMMYYYY) + "',0,1,1," + Format(txtBPNet, "########0.00") + ")"
dbCM.Execute TSQL, dbSeeChanges

TSQL = "INSERT INTO GL_TRX_HDR_WORK (bachnumb,bchsourc,jrnentry," & _
    "sourcdoc,refrence,trxtype,trxdate,lastuser,lstdtedt," & _
    "series,curncyid,pstgstus) VALUES ('" + Trim(bpbatchno) + "','GL_Normal'," & _
    Trim(Str(JrnEntryNo)) + ",'" + Trim(GLTrxType) + "'," & _
    "'" + Trim(rsBPInv!IntInvNo) + "/" + Trim(cDealstr) + "',0," & _
    "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "','" + DBUser + "'," & _
    "'" + Format(Now(), gconstDDMMYYYY) + "',2,'GBP',1)"
dbCM.Execute TSQL, dbSeeChanges
    
'Create credit for stock and debit for branch purchases
TSQL = "INSERT INTO GL_TRX_LINE_WORK (jrnentry,bachnumb,sqncline," & _
    "actindx,trxamnt,interid) VALUES (" + Trim(Str(JrnEntryNo)) + "," & _
    "'" + Trim(bpbatchno) + "',500," + Trim(Str(StockGLIndex)) + "," & _
    Format(-txtBPNet, "########0.00") + ",'" + DBName + "')"
dbCM.Execute TSQL, dbSeeChanges
TSQL = "INSERT INTO GL_TRX_LINE_WORK (jrnentry,bachnumb,sqncline," & _
    "actindx,trxamnt,interid) VALUES (" + Trim(Str(JrnEntryNo)) + "," & _
    "'" + Trim(bpbatchno) + "',1000," + Trim(Str(PurchActIndx)) + "," & _
    Format(txtBPNet, "########0.00") + ",'" + DBName + "')"
dbCM.Execute TSQL, dbSeeChanges

MsgBox "Journal created in Dynamics. Batch number:" + Trim(bpbatchno), vbOKOnly, "Posting Complete"
Unload BPTMInvMain

End Sub

Private Sub Form_Activate()
If KillScreen = True Then
    Unload BPTMInvMain
End If
End Sub

Private Sub Form_Load()
qsql = "SELECT * FROM tmp_pidettmp ORDER BY seqno"
Set rsBPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
If rsBPInv.EOF And rsBPInv.BOF Then
    KillScreen = True
    Exit Sub
End If
rsBPInv.MoveLast
rsBPInv.MoveFirst

cmbsupplier = Trim(rsBPInv!Supplier)
txtInvoiceDate = Format(SPInvMain.txtInvoiceDate, gconstDDMMYYYY)
txtInvoiceDueDate = Format(SPInvMain.txtInvoiceDate, gconstDDMMYYYY)

grdBPInvoice.AllowUserResizing = flexResizeColumns
grdBPInvoice.Cols = 10
grdBPInvoice.FixedCols = 0
grdBPInvoice.Rows = rsBPInv.RecordCount + 1
grdBPInvoice.FixedRows = 1
grdBPInvoice.Row = 0
grdBPInvoice.Col = 0
grdBPInvoice.ColWidth(0) = 1000
grdBPInvoice.Text = "Advicenote"
grdBPInvoice.Col = 1
grdBPInvoice.ColWidth(1) = 850
grdBPInvoice.Text = "Order"
grdBPInvoice.Col = 2
grdBPInvoice.ColWidth(2) = 900
grdBPInvoice.Text = "Call Off"
grdBPInvoice.Col = 3
grdBPInvoice.ColWidth(3) = 1200
grdBPInvoice.Text = "Works"
grdBPInvoice.Col = 4
grdBPInvoice.ColWidth(4) = 1000
grdBPInvoice.Text = "Plot"
grdBPInvoice.Col = 5
grdBPInvoice.ColWidth(5) = 3250
grdBPInvoice.Text = "Description"
grdBPInvoice.Col = 6
grdBPInvoice.ColWidth(6) = 900
grdBPInvoice.Text = "BP Price"
grdBPInvoice.Col = 7
grdBPInvoice.ColWidth(7) = 600
grdBPInvoice.Text = "Per"
grdBPInvoice.Col = 8
grdBPInvoice.ColWidth(8) = 900
grdBPInvoice.Text = "Qty"
grdBPInvoice.Col = 9
grdBPInvoice.ColWidth(9) = 1000
grdBPInvoice.Text = "Line Price"

PopulateGrid

End Sub

Sub PopulateGrid()

Dim BPNet As Currency
BPNet = 0

rsBPInv.MoveFirst
grdBPInvoice.Row = 0
Do While Not rsBPInv.EOF
    BPNet = BPNet + CCur(Format(rsBPInv!Goodslinevalgbp, "#########0.00"))
    grdBPInvoice.Row = grdBPInvoice.Row + 1
    grdBPInvoice.Col = 0
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!AdviceNote
    grdBPInvoice.Col = 1
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!Orderno
    grdBPInvoice.Col = 2
    grdBPInvoice.CellAlignment = 6
    grdBPInvoice.Text = rsBPInv!coff_no
    grdBPInvoice.Col = 3
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!works
    grdBPInvoice.Col = 4
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!Plot
    grdBPInvoice.Col = 5
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!Desc1
    grdBPInvoice.Col = 6
    grdBPInvoice.CellAlignment = 6
    grdBPInvoice.Text = Format(rsBPInv!GoodsGBP, "#########0.00")
    grdBPInvoice.Col = 7
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!BPper
    grdBPInvoice.Col = 8
    grdBPInvoice.CellAlignment = 6
    grdBPInvoice.Text = Format(rsBPInv!qty, "#######0.00")
    grdBPInvoice.Col = 9
    grdBPInvoice.CellAlignment = 6
    grdBPInvoice.Text = Format(rsBPInv!Goodslinevalgbp, "##########0.00")
    rsBPInv.MoveNext
Loop

txtBPNet = Format(BPNet, "#########0.00")

End Sub

Private Sub grdBPInvoice_DblClick()
rsBPInv.MoveFirst
rsBPInv.Move grdBPInvoice.Row - 1
BPTMInvDet.Show vbModal
PopulateGrid
End Sub

Private Sub txtSupplrInvoiceNo_Change()

End Sub
