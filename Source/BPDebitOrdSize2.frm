VERSION 5.00
Begin VB.Form BPDebitOrdSize2 
   Caption         =   "Debit Note line details"
   ClientHeight    =   5790
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6915
   Icon            =   "BPDebitOrdSize2.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5790
   ScaleWidth      =   6915
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtORband 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   41
      Text            =   "Text1"
      Top             =   2880
      Width           =   1575
   End
   Begin VB.TextBox txtORcrane 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   40
      Text            =   "Text1"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.TextBox txtORtotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   39
      Text            =   "Text1"
      Top             =   4560
      Width           =   1575
   End
   Begin VB.TextBox txtORhaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   38
      Text            =   "Text1"
      Top             =   4080
      Width           =   1575
   End
   Begin VB.TextBox txtORhaul 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   37
      Text            =   "Text1"
      Top             =   3720
      Width           =   1575
   End
   Begin VB.TextBox txtORper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   36
      Text            =   "Text1"
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox txtORgoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   35
      Text            =   "Text1"
      Top             =   2160
      Width           =   1575
   End
   Begin VB.TextBox txtORqty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   34
      Text            =   "Text1"
      Top             =   1680
      Width           =   1575
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   5160
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   0
      Width           =   495
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3480
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   0
      Width           =   1095
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2160
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   0
      Width           =   615
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   600
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   0
      Width           =   1095
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add to Debit Note"
      Height          =   615
      Left            =   4800
      TabIndex        =   8
      Top             =   5040
      Width           =   975
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   5880
      TabIndex        =   9
      Top             =   5040
      Width           =   975
   End
   Begin VB.TextBox txtseqno 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6360
      TabIndex        =   14
      Text            =   "Text1"
      Top             =   0
      Width           =   375
   End
   Begin VB.TextBox txtDesc3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   13
      Top             =   960
      Width           =   5535
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   12
      Top             =   720
      Width           =   5535
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   11
      Top             =   480
      Width           =   5535
   End
   Begin VB.TextBox txtDBqty 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5280
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   1680
      Width           =   1575
   End
   Begin VB.TextBox txtDBgoods 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5280
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   2160
      Width           =   1575
   End
   Begin VB.TextBox txtDBcrane 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5280
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.TextBox txtDBbanding 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5280
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   2880
      Width           =   1575
   End
   Begin VB.TextBox txtDBper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   5280
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox txtDBhaulage 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5280
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   3720
      Width           =   1575
   End
   Begin VB.TextBox txtDBhaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   5280
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   4080
      Width           =   1575
   End
   Begin VB.TextBox txtDBtotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   5280
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   4560
      Width           =   1575
   End
   Begin VB.TextBox txtBPTheo 
      Height          =   285
      Left            =   1440
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   5100
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label Label17 
      Alignment       =   1  'Right Justify
      Caption         =   "BP Order"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1440
      TabIndex        =   42
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   6840
      Y1              =   360
      Y2              =   360
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off"
      Height          =   255
      Left            =   2880
      TabIndex        =   33
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   4680
      TabIndex        =   32
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   1800
      TabIndex        =   31
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "SP Line"
      Height          =   255
      Left            =   5760
      TabIndex        =   29
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Ordered"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Debit Note"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5280
      TabIndex        =   26
      Top             =   1320
      Width           =   1575
   End
   Begin VB.Label Label9 
      Caption         =   "Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   25
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Crane"
      Height          =   255
      Left            =   120
      TabIndex        =   24
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "Banding"
      Height          =   255
      Left            =   120
      TabIndex        =   23
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Per"
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Haulage"
      Height          =   255
      Left            =   120
      TabIndex        =   21
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "Per"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Label Label16 
      Caption         =   "Total"
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Line Line2 
      X1              =   1200
      X2              =   6840
      Y1              =   4440
      Y2              =   4440
   End
End
Attribute VB_Name = "BPDebitOrdSize2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAdd_Click()

Dim SupplrInvNo As String

RecalcDB

SupplrInvNo = "UNAVAILABLE"

'Put new record into tmp_bpcrdb
TSQL = "INSERT INTO tmp_bpcrdb (Branch,OrderType,IntInvNo,AdviceNote,OrderNo,Line,Rev,Coff_No" & _
    ",Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
    ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
    "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer," & _
    "HaulPer,Qty,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP" & _
    ",CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID," & _
    "BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE," & _
    "Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd," & _
    "OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,ucamt,reversed,debitref) VALUES ("
    
    TSQL = TSQL + "'" + gstrBranchNumber + "'," & _
    "'" + Trim(rsInvSizeList!OrderType) + "'," & _
    "'" + Temp_BP_Db_No + "'," & _
    "'" + Trim(BPDebitOrdMain!txtAdviceNote) + "'," & _
    "'" + Trim(rsInvSizeList!Orderno) + "'," & _
    Trim(Str(rsInvSizeList!Line)) + "," & _
    "'" + Trim(rsInvSizeList!Rev) + "'," & _
    Str(glngCallOffNo) + "," & _
    Trim(Str("999")) + "," & _
    Trim(Str(BPDBSeqno)) + "," & _
    "'" + Trim(rsInvSizeList!customer) + "'," & _
    "'" + Trim(Left(BPDebitOrdMain!cmbSupplier, 10)) + "'," & _
    "'" + Trim(rsInvSizeList!works) + "'," & _
    Trim(Str(0)) + "," & _
    "'" + IIf(IsNull(rsInvSizeList!prodcode), "", Trim(rsInvSizeList!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!sizeshape), "", Trim(rsInvSizeList!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!analysiscode), "", Trim(rsInvSizeList!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsInvSizeList!description1), "", Trim(rsInvSizeList!description1)) + """" + "," & _
    "'" + IIf(IsNull(rsInvSizeList!description2), "", Trim(rsInvSizeList!description2)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!description3), "", Trim(rsInvSizeList!description3)) + "',"
    
    TSQL = TSQL + Trim(Str(txtDBGoods)) + "," & _
    Trim(Str(txtDBGoods)) + "," & _
    "0," & _
    Trim(Str(txtDBcrane)) + "," & _
    Trim(Str(txtDBcrane)) + "," & _
    "0," & _
    Trim(Str(txtDBbanding)) + "," & _
    Trim(Str(txtDBbanding)) + "," & _
    "0," & _
    Trim(Str(txtDBhaulage)) + "," & _
    Trim(Str(txtDBhaulage)) + "," & _
    "0,"
    
    TSQL = TSQL + "'" + Trim(txtDBper) + "'," & _
    "'" + Trim(txtDBHaulper) + " '," & _
    Trim(Str(txtDBqty)) + "," & _
    Format(price(CCur(txtDBqty), CCur(txtDBGoods), Trim(txtDBper)), "#########0.00") + "," & _
    Format(price(CCur(txtDBqty), CCur(txtDBGoods), Trim(txtDBper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtDBqty), CCur(txtDBcrane), Trim(txtDBper)), "#########0.00") + "," & _
    Format(price(CCur(txtDBqty), CCur(txtDBcrane), Trim(txtDBper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtDBqty), CCur(txtDBbanding), Trim(txtDBper)), "#########0.00") + "," & _
    Format(price(CCur(txtDBqty), CCur(txtDBbanding), Trim(txtDBper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtDBqty), CCur(txtDBhaulage), Trim(txtDBHaulper)), "#########0.00") + "," & _
    Format(price(CCur(txtDBqty), CCur(txtDBhaulage), Trim(txtDBHaulper)), "#########0.00") + "," & _
    "0,"
    
    TSQL = TSQL + IIf(UCase(Left(BPDebitOrdMain.cmbReasons, 5)) = "QUANT", "1", "0") + "," & _
    "'" + Trim(rsInvSizeList!D_OR_E) + "'," & _
    "''," & _
    "''," & _
    "''," & _
    "'" + Trim(rsInvSizeList!Salesperson1) + "'," & _
    "'" + Trim(rsInvSizeList!Salesperson2) + "'," & _
    "'" + Trim(rsInvSizeList!Salesperson3) + "'," & _
    "''," & _
    Trim(Str(0)) + "," & _
    "'',"
    
    TSQL = TSQL + "'" + IIf(IsNull(rsInvSizeList!OriginCountry), "", Trim(rsInvSizeList!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!VehicleType), "", Trim(rsInvSizeList!VehicleType)) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    Trim(Str(0)) + "," & _
    Trim(Str(0)) + ",0,'" + SupplrInvNo + "')"
    
    dbTMP.Execute TSQL, dbSeeChanges
    Unload BPDebitOrdSize2
End Sub

Private Sub btncancel_Click()
Unload BPDebitOrdSize2
End Sub

Private Sub Form_Load()

Dim rsCL As Recordset, rsSL As Recordset
Dim hval As Currency, gval As Currency
Dim i1 As Currency

ScreenReady = False

txtOrder = rsInvSizeList!Orderno
txtCallOff = glngCallOffNo
txtLine = rsInvSizeList!Line
txtSuffix = "999"
txtseqno = BPDBSeqno
txtDesc1 = IIf(IsNull(rsInvSizeList!description1), "", rsInvSizeList!description1)
txtDesc2 = IIf(IsNull(rsInvSizeList!description2), "", rsInvSizeList!description2)
txtDesc3 = IIf(IsNull(rsInvSizeList!description3), "", rsInvSizeList!description3)
txtORqty = rsInvSizeList!qty
level1 = rsInvSizeList!GoodsGBP - (rsInvSizeList!GoodsGBP * (rsInvSizeList!goodsdisc1 / 100))
level2 = level1 - (level1 * (rsInvSizeList!goodsdisc2 / 100))
level3 = level2 - (level2 * (rsInvSizeList!goodsdisc3 / 100))
txtORgoods = Format(level3, "#########0.000000")
level1 = rsInvSizeList!CraneGBP - (rsInvSizeList!CraneGBP * (rsInvSizeList!cranedisc1 / 100))
level2 = level1 - (level1 * (rsInvSizeList!cranedisc2 / 100))
level3 = level2 - (level2 * (rsInvSizeList!cranedisc3 / 100))
txtORcrane = Format(level3, "#########0.000000")
level1 = rsInvSizeList!BandGBP - (rsInvSizeList!BandGBP * (rsInvSizeList!banddisc1 / 100))
level2 = level1 - (level1 * (rsInvSizeList!banddisc2 / 100))
level3 = level2 - (level2 * (rsInvSizeList!banddisc3 / 100))
txtORband = Format(level3, "#########0.000000")
level1 = rsInvSizeList!HaulGBP - (rsInvSizeList!HaulGBP * (rsInvSizeList!hauldisc1 / 100))
level2 = level1 - (level1 * (rsInvSizeList!hauldisc2 / 100))
level3 = level2 - (level2 * (rsInvSizeList!hauldisc3 / 100))
txtORhaul = Format(level3, "#########0.000000")
txtORper = rsInvSizeList!BPper
txtORhaulper = Format(rsInvSizeList!HaulPer, "########0.00")
gval = Format(price(CCur(txtORqty), CCur(txtORgoods) + CCur(txtORcrane) + CCur(txtORband), txtORper), "#########0.00")
hval = Format(price(CCur(txtORqty), CCur(txtORhaul), txtORhaulper), "########0.00")
txtORtotal = Format(gval + hval, "#########0.00")
txtBPqty = Format(0, "########0.000")
txtBPgoods = Format(0, "########0.000000")
txtBPcrane = Format(0, "########0.000000")
txtBPbanding = Format(0, "########0.000000")
txtBPper = rsInvSizeList!BPper
txtBPhaulage = Format(0, "########0.000000")
txtBPhaulper = rsInvSizeList!HaulPer
txtBPtotal = Format(0, "########0.00")
txtDBqty = Format(0, "########0.000")
If CCur(txtBPgoods) = 0 Then
    txtDBGoods = Format(0, "######0.00")
Else
    txtDBGoods = IIf(CCur(txtORgoods) = CCur(txtBPgoods), Format(0, "########0.000000"), Format(CCur(txtBPgoods) - CCur(txtORgoods), "########0.000000"))
End If
txtDBcrane = Format(0, "###0.00")
txtDBbanding = Format(0, "###0.00")
If CCur(txtBPhaulage) > 0 Then
    txtDBhaulage = IIf(CCur(txtORhaul) = CCur(txtBPhaulage), Format(0, "########0.000000"), Format(CCur(txtBPhaulage) - CCur(txtorhaulage), "#######0.000000"))
Else
    txtDBhaulage = Format(0, "###0.00")
End If
txtDBper = txtBPper
txtDBHaulper = txtBPhaulper
gval = Format(price(CCur(txtDBqty), CCur(txtDBGoods) + CCur(txtDBcrane) + CCur(txtDBbanding), txtDBper), "#########0.00")
hval = Format(price(CCur(txtDBqty), CCur(txtDBhaulage), txtDBHaulper), "########0.00")
'txtDBtotal = Format(gval + hval, "#########0.00")

txtDBtotal = Format(0, "#########0.00")
    
ScreenReady = True

End Sub

Sub RecalcDB()

Dim gval As Currency, hval As Currency
If ScreenReady = True Then
    'Called when a value is changed in the debit side
    gval = Format(price(CCur(txtDBqty), CCur(txtDBGoods) + CCur(txtDBcrane) + CCur(txtDBbanding), txtDBper), "#########0.00")
    hval = Format(price(CCur(txtDBqty), CCur(txtDBhaulage), txtDBHaulper), "########0.00")
    txtDBtotal = Format(gval + hval, "#########0.00")
End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rssivno = Nothing
Set rsCL = Nothing
Set rsSL = Nothing
End Sub

Private Sub txtDBbanding_LostFocus()
If Not IsNumeric(txtDBbanding) Then
    txtDBbanding = 0
End If
RecalcDB
End Sub

Private Sub txtDBcrane_LostFocus()
If Not IsNumeric(txtDBcrane) Then
    txtDBcrane = 0
End If
RecalcDB
End Sub

Private Sub txtDBgoods_LostFocus()
If Not IsNumeric(txtDBGoods) Then
    txtDBGoods = 0
End If
RecalcDB
End Sub

Private Sub txtDBhaulage_LostFocus()
If Not IsNumeric(txtDBhaulage) Then
    txtDBhaulage = 0
End If
RecalcDB
End Sub

Private Sub txtDBqty_LostFocus()
If Not IsNumeric(txtDBqty) Then
    txtDBqty = 0
End If
RecalcDB
End Sub

