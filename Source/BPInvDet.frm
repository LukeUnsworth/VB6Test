VERSION 5.00
Begin VB.Form BPInvDet 
   Caption         =   "Invoice Line Details"
   ClientHeight    =   6045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9030
   Icon            =   "BPInvDet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6045
   ScaleWidth      =   9030
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.TextBox txtBPGrossGoods 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   2940
      TabIndex        =   59
      Text            =   "Text1"
      Top             =   2400
      Width           =   1575
   End
   Begin VB.TextBox txtBPGrossCrane 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   2940
      TabIndex        =   58
      Text            =   "Text1"
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtBPGrossBanding 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   2940
      TabIndex        =   57
      Text            =   "Text1"
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtBPGrossHaulage 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   2940
      TabIndex        =   56
      Text            =   "Text1"
      Top             =   3960
      Width           =   1575
   End
   Begin VB.TextBox txtBPTheo 
      Height          =   285
      Left            =   2880
      TabIndex        =   55
      Text            =   "Text1"
      Top             =   5400
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtSPbanding 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   54
      Text            =   "Text1"
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtSPcrane 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   53
      Text            =   "Text1"
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtBPtotal 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   7290
      TabIndex        =   52
      Text            =   "Text1"
      Top             =   4800
      Width           =   1575
   End
   Begin VB.TextBox txtHaulDisc3 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   6315
      TabIndex        =   51
      Text            =   "Text1"
      Top             =   3960
      Width           =   735
   End
   Begin VB.TextBox txtHaulDisc2 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5460
      TabIndex        =   50
      Text            =   "Text1"
      Top             =   3960
      Width           =   735
   End
   Begin VB.TextBox txtHaulDisc1 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4620
      TabIndex        =   49
      Text            =   "Text1"
      Top             =   3960
      Width           =   735
   End
   Begin VB.TextBox txtBandDisc3 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   6315
      TabIndex        =   48
      Text            =   "Text1"
      Top             =   3120
      Width           =   735
   End
   Begin VB.TextBox txtBandDisc2 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5460
      TabIndex        =   47
      Text            =   "Text1"
      Top             =   3120
      Width           =   735
   End
   Begin VB.TextBox txtBandDisc1 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4620
      TabIndex        =   46
      Text            =   "Text1"
      Top             =   3120
      Width           =   735
   End
   Begin VB.TextBox txtCraneDisc3 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   6315
      TabIndex        =   45
      Text            =   "Text1"
      Top             =   2760
      Width           =   735
   End
   Begin VB.TextBox txtCraneDisc2 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5460
      TabIndex        =   44
      Text            =   "Text1"
      Top             =   2760
      Width           =   735
   End
   Begin VB.TextBox txtCraneDisc1 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4620
      TabIndex        =   43
      Text            =   "Text1"
      Top             =   2760
      Width           =   735
   End
   Begin VB.TextBox txtGoodsDisc3 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   6315
      TabIndex        =   42
      Text            =   "Text1"
      Top             =   2400
      Width           =   735
   End
   Begin VB.TextBox txtGoodsDisc2 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5460
      TabIndex        =   41
      Text            =   "Text1"
      Top             =   2400
      Width           =   735
   End
   Begin VB.TextBox txtGoodsDisc1 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4620
      TabIndex        =   40
      Text            =   "Text1"
      Top             =   2400
      Width           =   735
   End
   Begin VB.TextBox txtSPtotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   37
      Text            =   "Text1"
      Top             =   4800
      Width           =   1575
   End
   Begin VB.TextBox txtBPhaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   7290
      TabIndex        =   35
      Text            =   "Text1"
      Top             =   4320
      Width           =   1575
   End
   Begin VB.TextBox txtSPHaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   34
      Text            =   "Text1"
      Top             =   4320
      Width           =   1575
   End
   Begin VB.TextBox txtBPhaulage 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   7290
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   3960
      Width           =   1575
   End
   Begin VB.TextBox txtSPhaulage 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   32
      Text            =   "Text1"
      Top             =   3960
      Width           =   1575
   End
   Begin VB.TextBox txtBPper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   7290
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   3480
      Width           =   1575
   End
   Begin VB.TextBox txtSPper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   30
      Text            =   "Text1"
      Top             =   3480
      Width           =   1575
   End
   Begin VB.TextBox txtBPbanding 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   7290
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtBPcrane 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   7290
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtBPgoods 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   7290
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   2400
      Width           =   1575
   End
   Begin VB.TextBox txtSPGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   26
      Text            =   "Text1"
      Top             =   2400
      Width           =   1575
   End
   Begin VB.TextBox txtSPqty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   22
      Text            =   "Text1"
      Top             =   1920
      Width           =   1575
   End
   Begin VB.TextBox txtBPqty 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   7290
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   1905
      Width           =   1575
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   20
      Top             =   720
      Width           =   7590
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   19
      Top             =   960
      Width           =   7590
   End
   Begin VB.TextBox txtDesc3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   18
      Top             =   1200
      Width           =   7590
   End
   Begin VB.TextBox txtseqno 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6840
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   120
      Width           =   375
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   7875
      TabIndex        =   7
      Top             =   5190
      Width           =   975
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add to Invoice"
      Height          =   615
      Left            =   6795
      TabIndex        =   6
      Top             =   5190
      Width           =   975
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   720
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   120
      Width           =   1215
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   4320
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   120
      Width           =   615
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2640
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   120
      Width           =   1215
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   5520
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   120
      Width           =   615
   End
   Begin VB.Label Label18 
      Alignment       =   1  'Right Justify
      Caption         =   "BP Gross"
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
      Left            =   3060
      TabIndex        =   60
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Line Line2 
      X1              =   2835
      X2              =   8835
      Y1              =   4680
      Y2              =   4680
   End
   Begin VB.Label Label17 
      Alignment       =   1  'Right Justify
      Caption         =   "Discounts"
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
      Left            =   5040
      TabIndex        =   39
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label16 
      Caption         =   "Total"
      Height          =   255
      Left            =   0
      TabIndex        =   38
      Top             =   4800
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "Per"
      Height          =   255
      Left            =   0
      TabIndex        =   36
      Top             =   4320
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Haulage"
      Height          =   255
      Left            =   0
      TabIndex        =   33
      Top             =   3960
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Per"
      Height          =   255
      Left            =   0
      TabIndex        =   31
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "Banding"
      Height          =   255
      Left            =   0
      TabIndex        =   29
      Top             =   3120
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Crane"
      Height          =   255
      Left            =   0
      TabIndex        =   28
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Goods"
      Height          =   255
      Left            =   0
      TabIndex        =   27
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "SP Invoice"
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
      Left            =   1200
      TabIndex        =   25
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Label Label6 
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
      Left            =   7275
      TabIndex        =   24
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered"
      Height          =   255
      Left            =   0
      TabIndex        =   23
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   21
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "SP Line"
      Height          =   255
      Left            =   6240
      TabIndex        =   17
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   3960
      TabIndex        =   14
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   5040
      TabIndex        =   13
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off"
      Height          =   255
      Left            =   2040
      TabIndex        =   12
      Top             =   120
      Width           =   855
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   8895
      Y1              =   480
      Y2              =   480
   End
End
Attribute VB_Name = "BPInvDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Sub btnAdd_Click()

Dim UcAmt As Currency
'SEJ 04/05/2016
Dim GoodsGBP As Double 'Currency
Dim CraneGBP As Currency
Dim BandGBP As Currency
Dim HaulGBP As Currency
Dim GoodsLineGBP As Currency
Dim CraneLineGBP As Currency
Dim BandLineGBP As Currency
Dim HaulLineGBP As Currency
Dim GoodsEUR As Currency
Dim CraneEUR As Currency
Dim BandEUR As Currency
Dim HaulEUR As Currency
Dim GoodsLineEUR As Currency
Dim CraneLineEUR As Currency
Dim BandLineEUR As Currency
Dim HaulLineEUR As Currency


GoodsGBP = 0
CraneGBP = 0
BandGBP = 0
HaulGBP = 0
GoodsEUR = 0
CraneEUR = 0
BandEUR = 0
HaulEUR = 0


If Val(txtBPTheo) - Val(txtBPtotal) > 0 Then
    ' line is undercharged
    UcAmt = Val(txtBPTheo) - Val(txtBPtotal)
Else
    ' line is correct or overcharged
    UcAmt = 0
End If

'Convert Prices for foreign currency
Select Case BPInvMain.txtBPCurncyID
Case "GBP"
    'SEJ 04/05/2016
    GoodsGBP = Format(txtBPgoods, "#########0.000000##")
    CraneGBP = Format(txtBPcrane, "#########0.00##")
    BandGBP = Format(txtBPbanding, "#########0.00##")
    HaulGBP = Format(txtBPhaulage, "#########0.00##")
Case "EUR"
    GoodsEUR = Format(txtBPgoods, "#########0.00##")
    CraneEUR = Format(txtBPcrane, "#########0.00##")
    BandEUR = Format(txtBPbanding, "#########0.00##")
    HaulEUR = Format(txtBPhaulage, "#########0.00##")
    GoodsGBP = Format(txtBPgoods / gcurXCHGRATE, "#########0.00##")
    CraneGBP = Format(txtBPcrane / gcurXCHGRATE, "#########0.00##")
    BandGBP = Format(txtBPbanding / gcurXCHGRATE, "#########0.00##")
    HaulGBP = Format(txtBPhaulage / gcurXCHGRATE, "#########0.00##")
    'BPTheo = Format(BPTheo / gcurXCHGRATE, "#########0.00##") ' BP theo always stored as GBP
Case Else
    MsgBox "CALL IT! New currency!"
End Select

If bpDetMode = "A" Then

    'Add record to tmp_pidettmp
    TSQL = "INSERT INTO tmp_pidettmp (Branch,OrderType,IntInvNo,AdviceNote,OrderNo,Line,Rev,Coff_No" & _
    ",Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
    ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
    "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer," & _
    "HaulPer,Qty,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP" & _
    ",CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID," & _
    "BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE," & _
    "Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd," & _
    "OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,ucamt,SPInvNo) VALUES ("
    
    TSQL = TSQL + "'" + Trim(rsInvSizeList!branch) + "'," & _
    "'" + Trim(rsInvSizeList!OrderType) + "'," & _
    "'" + gstrInternalBPInvoiceno + "'," & _
    "'" + Trim(rsInvSizeList!AdviceNote) + "'," & _
    "'" + Trim(rsInvSizeList!Orderno) + "'," & _
    Trim(Str(rsInvSizeList!Line)) + "," & _
    "'" + Trim(rsInvSizeList!Rev) + "'," & _
    Str(rsInvSizeList!coff_no) + "," & _
    Trim(Str(rsInvSizeList!COFF_Suffix)) + "," & _
    Trim(Str(rsInvSizeList!seqno)) + "," & _
    "'" + Trim(rsInvSizeList!customer) + "'," & _
    "'" + Trim(Left(BPInvMain!cmbSupplier, 10)) + "'," & _
    "'" + Trim(rsInvSizeList!works) + "'," & _
    Trim(Str(rsInvSizeList!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsInvSizeList!prodcode), "", Trim(rsInvSizeList!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!sizeshape), "", Trim(rsInvSizeList!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!analysiscode), "", Trim(rsInvSizeList!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsInvSizeList!Desc1), "", Trim(rsInvSizeList!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsInvSizeList!Desc2), "", Trim(rsInvSizeList!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!Desc3), "", Trim(rsInvSizeList!Desc3)) + "',"
    
    TSQL = TSQL + Trim(Str(GoodsGBP)) + "," & _
    Trim(Str(GoodsEUR)) + "," & _
    "0," & _
    Trim(Str(CraneGBP)) + "," & _
    Trim(Str(CraneEUR)) + "," & _
    "0," & _
    Trim(Str(BandGBP)) + "," & _
    Trim(Str(BandEUR)) + "," & _
    "0," & _
    Trim(Str(txtBPhaulage)) + "," & _
    Trim(Str(txtBPhaulage)) + "," & _
    "0,"
    
    TSQL = TSQL + "'" + Trim(txtBPper) + "'," & _
    "'" + Trim(txtBPhaulper) + " '," & _
    Trim(Str(txtBPqty)) + "," & _
    Format(price(Val(txtBPqty), Val(GoodsGBP), Trim(txtBPper)), "#########0.00") + "," & _
    Format(price(Val(txtBPqty), Val(GoodsEUR), Trim(txtBPper)), "#########0.00") + "," & _
    "0," & _
    Format(price(Val(txtBPqty), Val(CraneGBP), Trim(txtBPper)), "#########0.00") + "," & _
    Format(price(Val(txtBPqty), Val(CraneEUR), Trim(txtBPper)), "#########0.00") + "," & _
    "0," & _
    Format(price(Val(txtBPqty), Val(BandGBP), Trim(txtBPper)), "#########0.00") + "," & _
    Format(price(Val(txtBPqty), Val(BandEUR), Trim(txtBPper)), "#########0.00") + "," & _
    "0," & _
    Format(price(Val(txtBPqty), Val(HaulGBP), Trim(txtBPhaulper)), "#########0.00") + "," & _
    Format(price(Val(txtBPqty), Val(HaulEUR), Trim(txtBPhaulper)), "#########0.00") + "," & _
    "0,"
    
    TSQL = TSQL + Trim(Str(rsInvSizeList!Goodsmoved)) + "," & _
    "'" + Trim(rsInvSizeList!DorE) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!Plot), "", rsInvSizeList!Plot) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!LiftStage), "", rsInvSizeList!LiftStage) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!BuyersOrder), "", rsInvSizeList!BuyersOrder) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!Salesperson1), "", Trim(rsInvSizeList!Salesperson1)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!Salesperson2), "", Trim(rsInvSizeList!Salesperson2)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!Salesperson3), "", Trim(rsInvSizeList!Salesperson3)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!TMSpecifier), "", Trim(rsInvSizeList!TMSpecifier)) + "'," & _
    Trim(Str(rsInvSizeList!weightinkg)) + "," & _
    "'" + IIf(IsNull(rsInvSizeList!shipmthd), "", Trim(rsInvSizeList!shipmthd)) + "',"
    
    TSQL = TSQL + "'" + IIf(IsNull(rsInvSizeList!OriginCountry), "", Trim(rsInvSizeList!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsInvSizeList!VehicleType), "", Trim(rsInvSizeList!VehicleType)) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    Trim(Str(BPTheo)) + "," & _
    Trim(Str(UcAmt)) + ","
    TSQL = TSQL & "'" & gstrInternalSPInvoiceno & "')"
    
    dbTMP.Execute TSQL, dbSeeChanges
Else
    ' Edit an existing rsbpinv record (tmp_pidettmp)
    rsBPInv.Edit
    With rsBPInv
    !UcAmt = UcAmt
    !qty = Trim(Str(txtBPqty))
    !GoodsGBP = Trim(Str(GoodsGBP))
    !GoodsOrderCurncyID = Trim(Str(GoodsEUR))
    !CraneGBP = Trim(Str(CraneGBP))
    !CraneOrderCurncyID = Trim(Str(CraneEUR))
    !BandGBP = Trim(Str(BandGBP))
    !BandOrderCurncyID = Trim(Str(BandEUR))
    !HaulGBP = Trim(Str(HaulGBP))
    !HaulOrderCurncyID = Trim(Str(HaulEUR))
    !Goodslinevalgbp = Format(price(Val(txtBPqty), Val(GoodsGBP), Trim(txtBPper)), "#########0.00") + ","
    !goodslinevalordercurncyid = Format(price(Val(txtBPqty), Val(GoodsEUR), Trim(txtBPper)), "#########0.00") + ","
    !cranelinevalgbp = Format(price(Val(txtBPqty), Val(CraneGBP), Trim(txtBPper)), "#########0.00") + ","
    !cranelinevalordercurncyid = Format(price(Val(txtBPqty), Val(CraneEUR), Trim(txtBPper)), "#########0.00") + ","
    !bandlinevalgbp = Format(price(Val(txtBPqty), Val(BandGBP), Trim(txtBPper)), "#########0.00") + ","
    !bandlinevalordercurncyid = Format(price(Val(txtBPqty), Val(BandEUR), Trim(txtBPper)), "#########0.00") + ","
    !haullinevalgbp = Format(price(Val(txtBPqty), Val(HaulGBP), Trim(txtBPhaulper)), "#########0.00") + ","
    !haullinevalordercurncyid = Format(price(Val(txtBPqty), Val(HaulEUR), Trim(txtBPhaulper)), "#########0.00") + ","
    End With
    rsBPInv.Update
End If

Unload BPInvDet

End Sub

Private Sub btncancel_Click()
gboolCancelled = True
Unload BPInvDet
End Sub

Private Sub Form_Load()

Dim level1 As Currency, level2 As Currency, level3 As Currency
Dim gval As Currency, hval As Currency, bval As Currency, cval As Currency

Label7 = "SP Invoice (" & getCurrencySymbol(rsInvSizeList!spcurrency) & ")"
Label6 = "BP Invoice (" & getCurrencySymbol(BPInvMain.txtBPCurncyID) & ")"

bp_drawn = False
If bpDetMode = "A" Then
    
    ' A for add new detail line
    
    ' Data comes from the SP invoice line and the order line revision record
    
    BPInvMain.grdSPInv.Col = 8
    
    ' the current order line AND its revisions are in tmp_sop_revisions
    
    'CHANGED TO 2 DECIMAL PLACES BY SEY ON 02/02/2015 AS THE ROUNDING AGAINST THE ORDER WAS GIVING OVERCHARGE ISSUES (18.04.36)
    
    qsql = "SELECT * FROM tmp_sop_revisions WHERE " & _
    "orderno='" + Trim(rsInvSizeList!Orderno) + "' AND line=" + Trim(Str(rsInvSizeList!Line)) & _
    " AND rev='" + Trim(BPInvMain.grdSPInv.Text) + "'"
    Set rsSopRevision = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
    
    txtOrder = Trim(rsInvSizeList!Orderno)
    txtCallOff = Trim(Str(rsInvSizeList!coff_no))
    txtLine = Trim(Str(rsInvSizeList!Line))
    txtSuffix = Trim(Str(rsInvSizeList!COFF_Suffix))
    txtseqno = Trim(Str(rsInvSizeList!seqno))
    txtDesc1 = IIf(IsNull(rsInvSizeList!Desc1), "", Trim(rsInvSizeList!Desc1))
    txtDesc2 = IIf(IsNull(rsInvSizeList!Desc2), "", Trim(rsInvSizeList!Desc2))
    txtDesc3 = IIf(IsNull(rsInvSizeList!Desc3), "", Trim(rsInvSizeList!Desc3))
    'txtSPqty = Format(rsInvSizeList!qty, "########0.00")
    txtSPqty = Format(rsInvSizeList!qty, "########0.000")
    txtSPper = Trim(rsInvSizeList!Per)
    Select Case rsInvSizeList!spcurrency
    Case "GBP"
        txtSPGoods = Format(rsInvSizeList!SPGBP, "########0.00")
    Case "EUR"
        txtSPGoods = Format(rsInvSizeList!SPEUR, "########0.00")
    End Select
    txtSPhaulage = 0
    txtSPHaulper = ""
    txtSPtotal = Format(price(txtSPqty, txtSPGoods, txtSPper), "#########0.00")
    'txtBPqty = Format(txtSPqty, "########0.00")
    txtBPqty = Format(txtSPqty, "########0.000")
    Select Case BPInvMain.txtBPCurncyID
    Case "GBP"
        level1 = rsSopRevision!GoodsGBP - (rsSopRevision!GoodsGBP * (rsSopRevision!goodsdisc1 / 100))
        level2 = level1 - (level1 * (rsSopRevision!goodsdisc2 / 100))
        level3 = level2 - (level2 * (rsSopRevision!goodsdisc3 / 100))
        txtBPGrossGoods = Format(rsSopRevision!GoodsGBP, "########0.00")
        'txtBPgoods = Format(level3, "#########0.00")
        txtBPgoods = Format(level3, "#########0.000000")
        level1 = rsSopRevision!CraneGBP - (rsSopRevision!CraneGBP * (rsSopRevision!cranedisc1 / 100))
        level2 = level1 - (level1 * (rsSopRevision!cranedisc2 / 100))
        level3 = level2 - (level2 * (rsSopRevision!cranedisc3 / 100))
        'txtBPcrane = Format(level3, "#########0.00")
        txtBPcrane = Format(level3, "#########0.000000")
        txtBPGrossCrane = Format(rsSopRevision!CraneGBP, "########0.00")
        level1 = rsSopRevision!BandGBP - (rsSopRevision!BandGBP * (rsSopRevision!banddisc1 / 100))
        level2 = level1 - (level1 * (rsSopRevision!banddisc2 / 100))
        level3 = level2 - (level2 * (rsSopRevision!banddisc3 / 100))
        'txtBPbanding = Format(level3, "########0.00")
        txtBPbanding = Format(level3, "########0.000000")
        txtBPGrossBanding = Format(rsSopRevision!BandGBP, "########0.00")
    Case "EUR"
        level1 = rsSopRevision!GoodsEUR - (rsSopRevision!GoodsEUR * (rsSopRevision!goodsdisc1 / 100))
        level2 = level1 - (level1 * (rsSopRevision!goodsdisc2 / 100))
        level3 = level2 - (level2 * (rsSopRevision!goodsdisc3 / 100))
        txtBPGrossGoods = Format(rsSopRevision!GoodsEUR, "########0.00")
        'txtBPgoods = Format(level3, "#########0.00")
        txtBPgoods = Format(level3, "#########0.000000")
        level1 = rsSopRevision!CraneEUR - (rsSopRevision!CraneEUR * (rsSopRevision!cranedisc1 / 100))
        level2 = level1 - (level1 * (rsSopRevision!cranedisc2 / 100))
        level3 = level2 - (level2 * (rsSopRevision!cranedisc3 / 100))
        'txtBPcrane = Format(level3, "#########0.00")
        txtBPcrane = Format(level3, "#########0.000000")
        txtBPGrossCrane = Format(rsSopRevision!CraneEUR, "########0.00")
        level1 = rsSopRevision!BandEUR - (rsSopRevision!BandEUR * (rsSopRevision!banddisc1 / 100))
        level2 = level1 - (level1 * (rsSopRevision!banddisc2 / 100))
        level3 = level2 - (level2 * (rsSopRevision!banddisc3 / 100))
        'txtBPbanding = Format(level3, "########0.00")
        txtBPbanding = Format(level3, "########0.000000")
        txtBPGrossBanding = Format(rsSopRevision!BandEUR, "########0.00")
    End Select
    
    Select Case BPInvMain.txtBPCurncyID
    Case "GBP"
        level1 = rsSopRevision!HaulGBP - (rsSopRevision!HaulGBP * (rsSopRevision!hauldisc1 / 100))
        level2 = level1 - (level1 * (rsSopRevision!hauldisc2 / 100))
        level3 = level2 - (level2 * (rsSopRevision!hauldisc3 / 100))
        If rsInvSizeList!DorE = "E" Then
        'txtBPhaulage = Format(0, "#########0.00")
        txtBPhaulage = Format(0, "#########0.000000")
        txtBPGrossHaulage = Format(0, "########0.00")
        Else
            'txtBPhaulage = Format(level3, "########0.00")
            txtBPhaulage = Format(level3, "########0.000000")
            txtBPGrossHaulage = Format(rsSopRevision!HaulGBP, "########0.00")
        End If
    Case "EUR"
        level1 = rsSopRevision!HaulEUR - (rsSopRevision!HaulEUR * (rsSopRevision!hauldisc1 / 100))
        level2 = level1 - (level1 * (rsSopRevision!hauldisc2 / 100))
        level3 = level2 - (level2 * (rsSopRevision!hauldisc3 / 100))
        If rsInvSizeList!DorE = "E" Then
        'txtBPhaulage = Format(0, "#########0.00")
        txtBPhaulage = Format(0, "#########0.000000")
        txtBPGrossHaulage = Format(0, "########0.00")
        Else
            'txtBPhaulage = Format(level3, "########0.00")
            txtBPhaulage = Format(level3, "########0.000000")
            txtBPGrossHaulage = Format(rsSopRevision!HaulEUR, "########0.00")
        End If
    End Select
    
    
    txtBPper = Trim(rsSopRevision!BPper)
    txtBPhaulper = Trim(rsSopRevision!HaulPer)
    txtGoodsDisc1 = Trim(Str(rsSopRevision!goodsdisc1))
    txtGoodsDisc2 = Trim(Str(rsSopRevision!goodsdisc2))
    txtGoodsDisc3 = Trim(Str(rsSopRevision!goodsdisc3))
    txtCraneDisc1 = Trim(Str(rsSopRevision!cranedisc1))
    txtCraneDisc2 = Trim(Str(rsSopRevision!cranedisc2))
    txtCraneDisc3 = Trim(Str(rsSopRevision!cranedisc3))
    txtBandDisc1 = Trim(Str(rsSopRevision!banddisc1))
    txtBandDisc2 = Trim(Str(rsSopRevision!banddisc2))
    txtBandDisc3 = Trim(Str(rsSopRevision!banddisc3))
    txtHaulDisc1 = Trim(Str(rsSopRevision!hauldisc1))
    txtHaulDisc2 = Trim(Str(rsSopRevision!hauldisc2))
    txtHaulDisc3 = Trim(Str(rsSopRevision!hauldisc3))
    gval = Format(price(Val(txtBPqty), Val(txtBPgoods), txtBPper), "#########0.00")
    cval = Format(price(Val(txtBPqty), Val(txtBPcrane), txtBPper), "########0.00")
    bval = Format(price(Val(txtBPqty), Val(txtBPbanding), txtBPper), "########0.00")
    hval = Format(price(Val(txtBPqty), Val(txtBPhaulage), txtBPhaulper), "########0.00")
    txtBPtotal = Format(gval + hval + cval + bval, "#########0.00")
    BPTheo = Val(txtBPtotal)
    txtBPTheo = BPTheo
    txtSPcrane.Visible = False
    txtSPbanding.Visible = False
Else

    ' E for Edit. Existing line in top window has been double-clicked
    
    Label7.Caption = "Current"
    Label6.Caption = "Change to"
    'Locate revision record
    qsql = "SELECT * FROM tmp_sop_revisions WHERE  " & _
    "orderno='" + Trim(rsBPInv!Orderno) + "' AND line=" + Trim(Str(rsBPInv!Line))
    Set rsSopRevision = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
    txtOrder = Trim(rsBPInv!Orderno)
    txtCallOff = Trim(Str(rsBPInv!coff_no))
    txtLine = Trim(Str(rsBPInv!Line))
    txtSuffix = Trim(Str(rsBPInv!COFF_Suffix))
    txtseqno = Trim(Str(rsBPInv!seqno))
    txtDesc1 = IIf(IsNull(rsBPInv!Desc1), "", Trim(rsBPInv!Desc1))
    txtDesc2 = IIf(IsNull(rsBPInv!Desc2), "", Trim(rsBPInv!Desc2))
    txtDesc3 = IIf(IsNull(rsBPInv!Desc3), "", Trim(rsBPInv!Desc3))
    'txtSPqty = Format(rsBPInv!qty, "########0.00")
    txtSPqty = Format(rsBPInv!qty, "########0.000")
    txtSPper = Trim(rsBPInv!BPper)
    'Select Case rsSopRevision!LicenseOrderCurncyID
    Select Case BPInvMain.txtBPCurncyID
    Case "GBP"
        txtSPGoods = Format(rsSopRevision!GoodsGBP, "########0.00")
        If rsBPInv!DorE = "E" Then
            txtSPcrane = Format(0, "########0.00")
        Else
            txtSPcrane = Format(rsSopRevision!CraneGBP, "########0.00")
        End If
        txtSPbanding = Format(rsSopRevision!BandGBP, "########0.00")
        If rsBPInv!DorE = "E" Then
            txtSPhaulage = Format(0, "########0.00")
        Else
            txtSPhaulage = Format(rsSopRevision!HaulGBP, "########0.00")
        End If
    Case "EUR"
        txtSPGoods = Format(rsSopRevision!GoodsEUR, "########0.00")
        If rsBPInv!DorE = "E" Then
            txtSPcrane = Format(0, "########0.00")
        Else
            txtSPcrane = Format(rsSopRevision!CraneEUR, "########0.00")
        End If
        txtSPbanding = Format(rsSopRevision!BandEUR, "########0.00")
        If rsBPInv!DorE = "E" Then
            txtSPhaulage = Format(0, "########0.00")
        Else
            txtSPhaulage = Format(rsSopRevision!HaulEUR, "########0.00")
        End If
    End Select
    
    txtSPHaulper = Trim(rsBPInv!HaulPer)
    txtSPtotal = Format(price(Val(txtSPqty), Val(txtSPGoods) + Val(txtSPcrane) + Val(txtSPbanding), txtSPper), "#########0.00")
    txtSPtotal = Format(Val(txtSPtotal) + Format(price(Val(txtSPqty), Val(txtSPhaulage), Trim(txtSPHaulper)), "########0.00"), "#########0.00")
    'txtBPqty = Format(txtSPqty, "########0.00")
    txtBPqty = Format(txtSPqty, "########0.000")
    'txtBPgoods = Format(rsBPInv!GoodsGBP, "#########0.00")
    Select Case BPInvMain.txtBPCurncyID
    Case "GBP"
        txtBPgoods = Format(rsBPInv!GoodsGBP, "#########0.000000")
        If rsBPInv!DorE = "E" Then
            'txtBPcrane = Format(0, "########0.00")
            txtBPcrane = Format(0, "########0.000000")
            'txtBPhaulage = Format(0, "########0.00")
            txtBPhaulage = Format(0, "########0.000000")
        Else
            'txtBPcrane = Format(rsBPInv!cranegbp, "#########0.00")
            txtBPcrane = Format(rsBPInv!CraneGBP, "#########0.000000")
            'txtBPhaulage = Format(rsBPInv!HAulGBP, "#########0.00")
            txtBPhaulage = Format(rsBPInv!HaulGBP, "#########0.000000")
        End If
        'txtBPbanding = Format(rsBPInv!bandgbp, "#########0.00")
        txtBPbanding = Format(rsBPInv!BandGBP, "#########0.000000")
    Case "EUR"
        txtBPgoods = Format(rsBPInv!GoodsOrderCurncyID, "#########0.000000")
        If rsBPInv!DorE = "E" Then
            'txtBPcrane = Format(0, "########0.00")
            txtBPcrane = Format(0, "########0.000000")
            'txtBPhaulage = Format(0, "########0.00")
            txtBPhaulage = Format(0, "########0.000000")
        Else
            'txtBPcrane = Format(rsBPInv!cranegbp, "#########0.00")
            txtBPcrane = Format(rsBPInv!CraneOrderCurncyID, "#########0.000000")
            'txtBPhaulage = Format(rsBPInv!HAulGBP, "#########0.00")
            txtBPhaulage = Format(rsBPInv!HaulOrderCurncyID, "#########0.000000")
        End If
        'txtBPbanding = Format(rsBPInv!bandgbp, "#########0.00")
        txtBPbanding = Format(rsBPInv!BandOrderCurncyID, "#########0.000000")
    End Select
    txtBPper = Trim(rsSopRevision!BPper)
    txtBPhaulper = Trim(rsSopRevision!HaulPer)
    txtGoodsDisc1 = Trim(Str(rsSopRevision!goodsdisc1))
    txtGoodsDisc2 = Trim(Str(rsSopRevision!goodsdisc2))
    txtGoodsDisc3 = Trim(Str(rsSopRevision!goodsdisc3))
    txtCraneDisc1 = Trim(Str(rsSopRevision!cranedisc1))
    txtCraneDisc2 = Trim(Str(rsSopRevision!cranedisc2))
    txtCraneDisc3 = Trim(Str(rsSopRevision!cranedisc3))
    txtBandDisc1 = Trim(Str(rsSopRevision!banddisc1))
    txtBandDisc2 = Trim(Str(rsSopRevision!banddisc2))
    txtBandDisc3 = Trim(Str(rsSopRevision!banddisc3))
    txtHaulDisc1 = Trim(Str(rsSopRevision!hauldisc1))
    txtHaulDisc2 = Trim(Str(rsSopRevision!hauldisc2))
    txtHaulDisc3 = Trim(Str(rsSopRevision!hauldisc3))
    gval = Format(price(Val(txtBPqty), Val(txtBPgoods), txtBPper), "#########0.00")
    cval = Format(price(Val(txtBPqty), Val(txtBPcrane), txtBPper), "########0.00")
    bval = Format(price(Val(txtBPqty), Val(txtBPbanding), txtBPper), "########0.00")
    hval = Format(price(Val(txtBPqty), Val(txtBPhaulage), txtBPhaulper), "########0.00")
    txtBPtotal = Format(gval + hval + cval + bval, "#########0.00")
    txtBPTheo = rsBPInv!BPTheoLineValGBP
End If
    
bp_drawn = True

End Sub


Sub recalcBP()

Dim gval As Currency, hval As Currency
If bp_drawn = True Then
    'Called when a value is changed in the BP side
    gval = Format(price(Val(txtBPqty), Val(txtBPgoods) + Val(txtBPcrane) + Val(txtBPbanding), txtBPper), "#########0.00")
    hval = Format(price(Val(txtBPqty), Val(txtBPhaulage), txtBPhaulper), "########0.00")
    txtBPtotal = Format(gval + hval, "#########0.00")
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSopRevision = Nothing

End Sub

Private Sub txtBPbanding_Change()
If Not IsNumeric(txtBPbanding) Then
    txtBPbanding = 0
End If
recalcBP

End Sub

Private Sub txtBPbanding_LostFocus()
If Not IsNumeric(txtBPbanding) Then
    txtBPbanding = 0
End If
recalcBP

End Sub

Private Sub txtBPcrane_Change()
If Not IsNumeric(txtBPcrane) Then
    txtBPcrane = 0
End If
recalcBP
End Sub

Private Sub txtBPcrane_LostFocus()
If Not IsNumeric(txtBPcrane) Then
    txtBPcrane = 0
End If
recalcBP

End Sub

Private Sub txtBPgoods_Change()
If Not IsNumeric(txtBPgoods) Then
    txtBPgoods = Format(0, "##0.000000")
End If
recalcBP
End Sub

Private Sub txtBPgoods_LostFocus()
If Not IsNumeric(txtBPgoods) Then
    txtBPgoods = Format(0, "##0.000000")
End If
recalcBP
End Sub

Private Sub txtBPGrossBanding_LostFocus()
Dim level1 As Currency, level2 As Currency, level3 As Currency

If Not IsNumeric(txtBPGrossBanding) Then
    txtBPGrossBanding = Format(0, "###0.00")
End If

level1 = Val(txtBPGrossBanding) - (Val(txtBPGrossBanding) * (rsSopRevision!banddisc1 / 100))
level2 = level1 - (level1 * (rsSopRevision!banddisc2 / 100))
level3 = level2 - (level2 * (rsSopRevision!banddisc3 / 100))
txtBPbanding = Format(level3, "########0.000000")
End Sub

Private Sub txtBPGrossCrane_LostFocus()
Dim level1 As Currency, level2 As Currency, level3 As Currency

If Not IsNumeric(txtBPGrossCrane) Then
    txtBPGrossCrane = Format(0, "###0.00")
End If

level1 = Val(txtBPGrossCrane) - (Val(txtBPGrossCrane) * (rsSopRevision!cranedisc1 / 100))
level2 = level1 - (level1 * (rsSopRevision!cranedisc2 / 100))
level3 = level2 - (level2 * (rsSopRevision!cranedisc3 / 100))
txtBPcrane = Format(level3, "########0.000000")

End Sub

Private Sub txtBPGrossGoods_LostFocus()
Dim level1 As Currency, level2 As Currency, level3 As Currency

If Not IsNumeric(txtBPGrossGoods) Then
    txtBPGrossGoods = Format(0, "###0.00")
End If

level1 = Val(txtBPGrossGoods) - (Val(txtBPGrossGoods) * (rsSopRevision!goodsdisc1 / 100))
level2 = level1 - (level1 * (rsSopRevision!goodsdisc2 / 100))
level3 = level2 - (level2 * (rsSopRevision!goodsdisc3 / 100))
txtBPgoods = Format(level3, "########0.000000")
    
End Sub

Private Sub txtBPGrossHaulage_LostFocus()
Dim level1 As Currency, level2 As Currency, level3 As Currency

If Not IsNumeric(txtBPGrossHaulage) Then
    txtBPGrossHaulage = Format(0, "###0.00")
End If

level1 = Val(txtBPGrossHaulage) - (Val(txtBPGrossHaulage) * (rsSopRevision!hauldisc1 / 100))
level2 = level1 - (level1 * (rsSopRevision!hauldisc2 / 100))
level3 = level2 - (level2 * (rsSopRevision!hauldisc3 / 100))
txtBPhaulage = Format(level3, "########0.000000")
End Sub

Private Sub txtBPhaulage_Change()
If Not IsNumeric(txtBPhaulage) Then
    txtBPhaulage = 0
End If
recalcBP

End Sub

Private Sub txtBPhaulage_LostFocus()
If Not IsNumeric(txtBPhaulage) Then
    txtBPhaulage = 0
End If
recalcBP

End Sub

Private Sub txtBPqty_Change()
If Not IsNumeric(txtBPqty) Then
    txtBPqty = 0
End If
recalcBP

End Sub

Private Sub txtBPqty_LostFocus()
If Not IsNumeric(txtBPqty) Then
    txtBPqty = 0
End If
recalcBP

End Sub

Private Sub txtBPtotal_LostFocus()

Dim GoodsTotal As Double

If Not IsNumeric(txtBPcrane) Then
    txtBPcrane = 0
End If
If Not IsNumeric(txtBPbanding) Then
    txtBPbanding = 0
End If
If Not IsNumeric(txtBPtotal) Then
    txtBPtotal = 0
End If
If Not IsNumeric(txtBPgoods) Then
    txtBPgoods = 0
End If
If Not IsNumeric(txtBPhaulage) Then
    txtBPhaulage = 0
End If

GoodsTotal = Val(txtBPtotal) - Val(price(txtBPqty, txtBPcrane, txtBPper))
GoodsTotal = GoodsTotal - Val(price(txtBPqty, txtBPbanding, txtBPper))
GoodsTotal = GoodsTotal - Val(price(txtBPqty, txtBPhaulage, txtBPhaulper))

If txtBPgoods > 0 Then
    txtBPgoods = Format(unitprice(txtBPqty, GoodsTotal, txtBPper), "#########0.000000")
Else
    txtBPhaulage = Format(unitprice(txtBPqty, txtBPtotal, txtBPhaulper), "########0.000000")
End If

End Sub
