VERSION 5.00
Begin VB.Form BPDebitSize2 
   Caption         =   "Debit Note line details"
   ClientHeight    =   5790
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6915
   Icon            =   "BPDebitSize2.frx":0000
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
      TabIndex        =   50
      Text            =   "Text1"
      Top             =   2880
      Width           =   1575
   End
   Begin VB.TextBox txtORcrane 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   49
      Text            =   "Text1"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.TextBox txtORtotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   48
      Text            =   "Text1"
      Top             =   4560
      Width           =   1575
   End
   Begin VB.TextBox txtORhaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   47
      Text            =   "Text1"
      Top             =   4080
      Width           =   1575
   End
   Begin VB.TextBox txtORhaul 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   46
      Text            =   "Text1"
      Top             =   3720
      Width           =   1575
   End
   Begin VB.TextBox txtORper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   45
      Text            =   "Text1"
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox txtORgoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   44
      Text            =   "Text1"
      Top             =   2160
      Width           =   1575
   End
   Begin VB.TextBox txtORqty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   43
      Text            =   "Text1"
      Top             =   1680
      Width           =   1575
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   5160
      TabIndex        =   26
      Text            =   "Text1"
      Top             =   0
      Width           =   495
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3480
      TabIndex        =   25
      Text            =   "Text1"
      Top             =   0
      Width           =   1095
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2160
      TabIndex        =   24
      Text            =   "Text1"
      Top             =   0
      Width           =   615
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   600
      TabIndex        =   23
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
      TabIndex        =   22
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
      TabIndex        =   21
      Top             =   960
      Width           =   5535
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   20
      Top             =   720
      Width           =   5535
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   19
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
   Begin VB.TextBox txtBPqty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   1680
      Width           =   1575
   End
   Begin VB.TextBox txtBPGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   2160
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
   Begin VB.TextBox txtBPper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   3240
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
   Begin VB.TextBox txtBPhaulage 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   3720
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
   Begin VB.TextBox txtBPHaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   14
      Text            =   "Text1"
      Top             =   4080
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
   Begin VB.TextBox txtBPtotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   4560
      Width           =   1575
   End
   Begin VB.TextBox txtDBtotal 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5280
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   4560
      Width           =   1575
   End
   Begin VB.TextBox txtBPcrane 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.TextBox txtBPbanding 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   2880
      Width           =   1575
   End
   Begin VB.TextBox txtBPTheo 
      Height          =   285
      Left            =   3240
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   5160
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
      TabIndex        =   51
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
      TabIndex        =   42
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   4680
      TabIndex        =   41
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   1800
      TabIndex        =   40
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   120
      TabIndex        =   39
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "SP Line"
      Height          =   255
      Left            =   5760
      TabIndex        =   38
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   37
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered"
      Height          =   255
      Left            =   120
      TabIndex        =   36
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
      TabIndex        =   35
      Top             =   1320
      Width           =   1575
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "BP Invoice"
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
      Left            =   3480
      TabIndex        =   34
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label9 
      Caption         =   "Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   33
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Crane"
      Height          =   255
      Left            =   120
      TabIndex        =   32
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "Banding"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Per"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Haulage"
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "Per"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Label Label16 
      Caption         =   "Total"
      Height          =   255
      Left            =   120
      TabIndex        =   27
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
Attribute VB_Name = "BPDebitSize2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAdd_Click()

Dim SupplrInvNo As String, Goodsmoved As Currency

Goodsmoved = 0


RecalcDB

'Get purchase invoice header for supplier's invoice number
'If bpDebitScreenCalled = True Then
'    QSQL = "SELECT supplrinvno FROM dbo_piheadtmp WHERE intinvno='" + Trim(rsInvSizeList!IntInvNo) + "'"
'    Set rssivno = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
'Else
'    QSQL = "SELECT supplrinvno FROM dbo_pihead WHERE intinvno='" + Trim(rsInvSizeList!IntInvNo) + "'"
'    Set rssivno = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
'End If
'If rssivno.BOF And rssivno.EOF Then
' 30/12/99 testing full stop intead of null for default - see BINV/309
'    SupplrInvNo = "."
'Else
'    SupplrInvNo = Trim(rssivno!SupplrInvNo)
'End If

Temp_BP_Db_No = Trim(rsInvSizeList!IntInvNo)

' 30/12/99 - add - alternative search for suppliers invoice number
    qsql = "SELECT supplrinvno FROM dbo_piheadtmp WHERE intinvno='" + Trim(rsInvSizeList!IntInvNo) + "'"
    Set rssivno = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rssivno.BOF And rssivno.EOF Then GoTo add_1
      SupplrInvNo = Trim(rssivno!SupplrInvNo)
      GoTo add_end
add_1:
    qsql = "SELECT supplrinvno FROM dbo_pihead WHERE intinvno='" + Trim(rsInvSizeList!IntInvNo) + "'"
    Set rssivno = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rssivno.BOF And rssivno.EOF Then GoTo add_3
      SupplrInvNo = Trim(rssivno!SupplrInvNo)
      GoTo add_end
add_3:
' cannot find invoice so ask operator for it
    SupplrInvNo = InputBox("What was original invoice being creditted ?")
    If IsNull(SupplrInvNo) Then GoTo add_3
    
add_end:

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
    
    TSQL = TSQL + "'" + Trim(rsInvSizeList!branch) + "'," & _
    "'" + Trim(rsInvSizeList!OrderType) + "'," & _
    "'" + Temp_BP_Db_No + "'," & _
    "'" + Trim(rsInvSizeList!AdviceNote) + "'," & _
    "'" + Trim(rsInvSizeList!Orderno) + "'," & _
    Trim(Str(rsInvSizeList!Line)) + "," & _
    "'" + Trim(rsInvSizeList!Rev) + "'," & _
    Str(rsInvSizeList!coff_no) + "," & _
    Trim(Str(rsInvSizeList!Coff_suffix)) + "," & _
    Trim(Str(rsInvSizeList!seqno)) + "," & _
    "'" + Trim(rsInvSizeList!customer) + "'," & _
    "'" + Trim(Left(BPDebitMain.cmbSupplier, 10)) + "'," & _
    "'" + Trim(rsInvSizeList!works) + "'," & _
    Trim(Str(rsInvSizeList!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsInvSizeList!prodcode), "", Trim(rsInvSizeList!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!sizeshape), "", Trim(rsInvSizeList!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!analysiscode), "", Trim(rsInvSizeList!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsInvSizeList!Desc1), "", Trim(rsInvSizeList!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsInvSizeList!Desc2), "", Trim(rsInvSizeList!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!Desc3), "", Trim(rsInvSizeList!Desc3)) + "',"
    
    TSQL = TSQL + Trim(Str(txtDBgoods)) + "," & _
    Trim(Str(txtDBgoods)) + "," & _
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
    
'    TSQL = TSQL + "'" + Trim(txtDBper) + "'," & _
'    "'" + Trim(txtDBHaulper) + " '," & _
'    Trim(Str(txtDBqty)) + "," & _
'    Format(price(CCur(txtDBqty), CCur(txtDBGoods), Trim(txtDBper)), "#########0.00") + "," & _
'    Format(price(CCur(txtDBqty), CCur(txtDBGoods), Trim(txtDBper)), "#########0.00") + "," & _
'    "0," & _
'    Format(price(CCur(txtDBqty), CCur(txtDBcrane), Trim(txtDBper)), "#########0.00") + "," & _
'    Format(price(CCur(txtDBqty), CCur(txtDBcrane), Trim(txtDBper)), "#########0.00") + "," & _
'    "0," & _
'    Format(price(CCur(txtDBqty), CCur(txtDBbanding), Trim(txtDBper)), "#########0.00") + "," & _
'    Format(price(CCur(txtDBqty), CCur(txtDBbanding), Trim(txtDBper)), "#########0.00") + "," & _
'    "0," & _
'    Format(price(CCur(txtDBqty), CCur(txtDBhaulage), Trim(txtDBHaulper)), "#########0.00") + "," & _
'    Format(price(CCur(txtDBqty), CCur(txtDBhaulage), Trim(txtDBHaulper)), "#########0.00") + "," & _
'    "0,"
    
    'The above was commented out by MJB (10/02/2000) and replaced with the following to help
    'combat penny differences on debit notes
    Dim store_goods As Currency
    Dim store_crane As Currency
    Dim store_banding As Currency
    Dim store_haulage As Currency
    TSQL = TSQL + "'" + Trim(txtDBper) + "','" + Trim(txtDBhaulper) + " '," + Trim(Str(txtDBqty)) + ","
    
    store_goods = Format(price(CCur(txtDBqty), CCur(txtDBgoods), Trim(txtDBper)), "#,##0.000")
    TSQL = TSQL & Format(store_goods, "###0.00") + "," & Format(store_goods, "###0.00") + "," & "0,"
    
    store_crane = Format(price(CCur(txtDBqty), CCur(txtDBcrane), Trim(txtDBper)), "#,##0.000")
    TSQL = TSQL & Format(store_crane, "###0.00") + "," & Format(store_crane, "###0.00") + "," & "0,"
    
    store_banding = Format(price(CCur(txtDBqty), CCur(txtDBbanding), Trim(txtDBper)), "#,##0.000")
    TSQL = TSQL & Format(store_banding, "###0.00") + "," & Format(store_banding, "###0.00") + "," & "0,"
    
    store_haulage = Format(price(CCur(txtDBqty), CCur(txtDBhaulage), Trim(txtDBhaulper)), "#,##0.000")
    TSQL = TSQL & Format(store_haulage, "###0.00") + "," & Format(store_haulage, "###0.00") + "," & "0,"

    
    TSQL = TSQL + IIf(UCase(Left(BPDebitMain.cmbReasons, 5)) = "QUANT" Or UCase(Left(BPDebitMain.cmbReasons, 5)) = "RETUR", "1", "0") + "," & _
    "'" + Trim(rsInvSizeList!DorE) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!Plot), "", rsInvSizeList!Plot) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!LiftStage), "", rsInvSizeList!LiftStage) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!BuyersOrder), "", rsInvSizeList!BuyersOrder) + "'," & _
    "'" + Trim(rsInvSizeList!Salesperson1) + "'," & _
    "'" + Trim(rsInvSizeList!Salesperson2) + "'," & _
    "'" + Trim(rsInvSizeList!Salesperson3) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!TMSpecifier), "", Trim(rsInvSizeList!TMSpecifier)) + "'," & _
    Trim(Str(rsInvSizeList!weightinkg)) + "," & _
    "'" + IIf(IsNull(rsInvSizeList!shipmthd), "", Trim(rsInvSizeList!shipmthd)) + "',"
    
    TSQL = TSQL + "'" + IIf(IsNull(rsInvSizeList!OriginCountry), "", Trim(rsInvSizeList!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!VehicleType), "", Trim(rsInvSizeList!VehicleType)) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    Trim(Str(0)) + "," & _
    Trim(Str(0)) + ",0,'" + SupplrInvNo + "')"
    
    dbTMP.Execute TSQL, dbSeeChanges
    Unload BPDebitSize2
End Sub

Private Sub btncancel_Click()
Unload BPDebitSize2
End Sub

Private Sub Form_Load()

Dim rsCL As Recordset, rsSL As Recordset
Dim hval As Currency, gval As Currency
Dim i1 As Currency

ScreenReady = False

'Look up coff_line for qty
qsql = "SELECT qty_current FROM dbo_coff_line"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_no = " & Str(rsInvSizeList!coff_no)
qsql = qsql & " AND coff_suffix = " & Str(rsInvSizeList!Coff_suffix)
Set rsCL = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'qsql = "SELECT qty_current FROM dbo_coff_line WHERE " & _
'    "coff_no=" + Str(rsInvSizeList!Coff_no) + " AND " & _
'    "coff_suffix=" + Str(rsInvSizeList!Coff_suffix)
'Set rsCL = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

qsql = "SELECT * FROM dbo_sop_revisions"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND orderno = '" & rsInvSizeList!Orderno & "'"
qsql = qsql & " AND line = " & Str(rsInvSizeList!Line)
qsql = qsql & " AND rev = '" & Trim(rsInvSizeList!Rev) & "'"
qsql = qsql & " AND Inactive = 0"
Set rsSL = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'qsql = "SELECT * FROM " & _
'    "dbo_sop_revisions WHERE " & _
'    "orderno='" + rsInvSizeList!OrderNo + "' AND " & _
'    "line=" + Str(rsInvSizeList!Line) + " AND " & _
'    "rev='" + Trim(rsInvSizeList!Rev) + "'"
'Set rsSL = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSL.EOF And rsSL.BOF Then
qsql = "SELECT * FROM dbo_sop_lines"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND orderno = '" & rsInvSizeList!Orderno & "'"
qsql = qsql & " AND line = " & Str(rsInvSizeList!Line)
qsql = qsql & " AND commenttype = 'P'"
Set rsSL = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
End If
'If rsSL.EOF And rsSL.BOF Then
'    qsql = "SELECT * FROM " & _
'    "dbo_sop_lines WHERE " & _
'    "orderno='" + rsInvSizeList!OrderNo + "' AND " & _
'    "line=" + Str(rsInvSizeList!Line) + " AND " & _
'    "commenttype='P'"
'    Set rsSL = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'End If

txtOrder = rsInvSizeList!Orderno
txtCallOff = Trim(Str(rsInvSizeList!coff_no))
txtLine = rsInvSizeList!Line
txtSuffix = rsInvSizeList!Coff_suffix
txtseqno = rsInvSizeList!seqno
txtDesc1 = IIf(IsNull(rsInvSizeList!Desc1), "", rsInvSizeList!Desc1)
txtDesc2 = IIf(IsNull(rsInvSizeList!Desc2), "", rsInvSizeList!Desc2)
txtDesc3 = IIf(IsNull(rsInvSizeList!Desc3), "", rsInvSizeList!Desc3)
txtORqty = rsCL!qty_current
level1 = rsSL!GoodsGBP - (rsSL!GoodsGBP * (rsSL!goodsdisc1 / 100))
level2 = level1 - (level1 * (rsSL!goodsdisc2 / 100))
level3 = level2 - (level2 * (rsSL!goodsdisc3 / 100))
txtORgoods = Format(level3, "#########0.000000")
level1 = rsSL!CraneGBP - (rsSL!CraneGBP * (rsSL!cranedisc1 / 100))
level2 = level1 - (level1 * (rsSL!cranedisc2 / 100))
level3 = level2 - (level2 * (rsSL!cranedisc3 / 100))
txtORcrane = Format(level3, "#########0.000000")
level1 = rsSL!BandGBP - (rsSL!BandGBP * (rsSL!banddisc1 / 100))
level2 = level1 - (level1 * (rsSL!banddisc2 / 100))
level3 = level2 - (level2 * (rsSL!banddisc3 / 100))
txtORband = Format(level3, "#########0.000000")
level1 = rsSL!HaulGBP - (rsSL!HaulGBP * (rsSL!hauldisc1 / 100))
level2 = level1 - (level1 * (rsSL!hauldisc2 / 100))
level3 = level2 - (level2 * (rsSL!hauldisc3 / 100))
txtORhaul = Format(level3, "#########0.000000")
txtORper = rsSL!BPper
txtORhaulper = Format(rsSL!HaulPer, "########0.00")
gval = Format(price(CCur(txtORqty), CCur(txtORgoods) + CCur(txtORcrane) + CCur(txtORband), txtORper), "#########0.00")
hval = Format(price(CCur(txtORqty), CCur(txtORhaul), txtORhaulper), "########0.00")
txtORtotal = Format(gval + hval, "#########0.00")
txtBPqty = Format(rsInvSizeList!qty, "########0.000")
txtBPGoods = Format(rsInvSizeList!GoodsGBP, "########0.000000")
txtBPcrane = Format(rsInvSizeList!CraneGBP, "########0.000000")
txtBPbanding = Format(rsInvSizeList!BandGBP, "########0.000000")
txtBPper = rsInvSizeList!BPper
txtBPhaulage = Format(rsInvSizeList!HaulGBP, "########0.000000")
txtBPHaulper = rsInvSizeList!HaulPer
txtBPtotal = Format(rsInvSizeList!Goodslinevalgbp + rsInvSizeList!bandlinevalgbp + rsInvSizeList!cranelinevalgbp + rsInvSizeList!haullinevalgbp, "########0.00")
txtDBqty = Format(txtBPqty, "########0.000")
If CCur(txtBPGoods) = 0 Then
    txtDBgoods = Format(0, "######0.00")
Else
    txtDBgoods = IIf(CCur(txtORgoods) = CCur(txtBPGoods), Format(0, "########0.000000"), Format(CCur(txtBPGoods) - CCur(txtORgoods), "########0.000000"))
End If
txtDBcrane = Format(0, "###0.00")
txtDBbanding = Format(0, "###0.00")
If CCur(txtBPhaulage) > 0 Then
    txtDBhaulage = IIf(CCur(txtORhaul) = CCur(txtBPhaulage), Format(0, "########0.000000"), Format(CCur(txtBPhaulage) - CCur(txtorhaulage), "#######0.000000"))
Else
    txtDBhaulage = Format(0, "###0.00")
End If
txtDBper = txtBPper
txtDBhaulper = txtBPHaulper
gval = Format(price(CCur(txtDBqty), CCur(txtDBgoods) + CCur(txtDBcrane) + CCur(txtDBbanding), txtDBper), "#########0.00")
hval = Format(price(CCur(txtDBqty), CCur(txtDBhaulage), txtDBhaulper), "########0.00")
'txtDBtotal = Format(gval + hval, "#########0.00")

i1 = rsInvSizeList!Goodslinevalgbp + rsInvSizeList!cranelinevalgbp + rsInvSizeList!bandlinevalgbp + rsInvSizeList!haullinevalgbp

txtDBtotal = Format(i1 - rsInvSizeList!BPTheoLineValGBP, "#########0.00")
If CCur(txtDBgoods) > 0 Then
    txtDBgoods = Format(unitprice(txtDBqty, CCur(txtDBtotal), txtBPper), "########0.000000")
Else
    txtDBhaulage = Format(unitprice(txtDBqty, CCur(txtDBtotal), txtBPHaulper), "########0.000000")
End If
    
ScreenReady = True
RecalcDB

End Sub

Sub RecalcDB()

Dim gval As Currency, hval As Currency
If ScreenReady = True Then
    'Called when a value is changed in the debit side
    gval = Format(price(CCur(txtDBqty), CCur(txtDBgoods) + CCur(txtDBcrane) + CCur(txtDBbanding), txtDBper), "#########0.000")
    gval = Format(gval, "#,##0.00")
    hval = Format(price(CCur(txtDBqty), CCur(txtDBhaulage), txtDBhaulper), "########0.00")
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
If Not IsNumeric(txtDBgoods) Then
    txtDBgoods = 0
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

Private Sub txtDBtotal_LostFocus()
Dim GoodsTotal As Double

If Not IsNumeric(txtDBtotal) Then
    txtDBtotal = 0
End If
If Not IsNumeric(txtDBgoods) Then
    txtDBgoods = 0
End If
If Not IsNumeric(txtDBhaulage) Then
    txtDBhaulage = 0
End If

txtDBgoods = Format(unitprice(txtDBqty, txtDBtotal, txtDBper), "#########0.000000")
'txtDBGoods = unitprice(txtDBqty, txtDBtotal, txtDBper)

End Sub
