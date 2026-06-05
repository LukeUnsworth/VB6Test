VERSION 5.00
Begin VB.Form BPSvcInvDet 
   Caption         =   "Invoice Line Details"
   ClientHeight    =   4305
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6270
   Icon            =   "BPSvcInvDet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   6270
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.TextBox txtBPGoods 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   120
      TabIndex        =   30
      Text            =   "Text1"
      Top             =   3060
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtBPTheo 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   960
      TabIndex        =   29
      Text            =   "Text1"
      Top             =   3660
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtBPtotal 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   4560
      TabIndex        =   28
      Text            =   "Text1"
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtBPhaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   4560
      TabIndex        =   25
      Text            =   "Text1"
      Top             =   2640
      Width           =   1575
   End
   Begin VB.TextBox txtBPhaulage 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   4560
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   2280
      Width           =   1575
   End
   Begin VB.TextBox txtBPper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1500
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   2340
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtBPbanding 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1500
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1980
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtBPcrane 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1500
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   1620
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtBPqty 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   4560
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   1920
      Width           =   1575
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   17
      Top             =   720
      Width           =   4815
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   16
      Top             =   960
      Width           =   4815
   End
   Begin VB.TextBox txtDesc3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   15
      Top             =   1200
      Width           =   4815
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   5160
      TabIndex        =   6
      Top             =   3600
      Width           =   975
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add to Invoice"
      Height          =   615
      Left            =   4080
      TabIndex        =   5
      Top             =   3600
      Width           =   975
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   720
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   120
      Width           =   1215
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   4320
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   120
      Width           =   615
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2640
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   120
      Width           =   1215
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   5520
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   120
      Width           =   615
   End
   Begin VB.Label Label16 
      Caption         =   "Total"
      Height          =   255
      Left            =   3120
      TabIndex        =   27
      Top             =   3120
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "Per"
      Height          =   255
      Left            =   3120
      TabIndex        =   26
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Haulage"
      Height          =   255
      Left            =   3120
      TabIndex        =   24
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Per"
      Height          =   255
      Left            =   60
      TabIndex        =   23
      Top             =   2340
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "Banding"
      Height          =   255
      Left            =   60
      TabIndex        =   22
      Top             =   1980
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Crane"
      Height          =   255
      Left            =   60
      TabIndex        =   21
      Top             =   1620
      Visible         =   0   'False
      Width           =   1215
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
      Left            =   4560
      TabIndex        =   20
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered"
      Height          =   255
      Left            =   3120
      TabIndex        =   19
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   18
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   3960
      TabIndex        =   13
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   5040
      TabIndex        =   12
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off"
      Height          =   255
      Left            =   2040
      TabIndex        =   11
      Top             =   120
      Width           =   855
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   6120
      Y1              =   480
      Y2              =   480
   End
End
Attribute VB_Name = "BPSvcInvDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()

Dim UcAmt As Currency
Dim HaulGBP As Currency
Dim HaulEUR As Currency


If CCur(txtBPTheo) - CCur(txtBPtotal) > 0 Then
'This line is undercharged
    UcAmt = CCur(txtBPTheo) - CCur(txtBPtotal)
Else
    UcAmt = 0
End If

HaulGBP = 0
HaulEUR = 0

'Convert Prices for foreign currency
Select Case BPSvcInvMain.txtBPCurncyID
Case "GBP"
    HaulGBP = Format(txtBPhaulage, "#########0.00##")
Case "EUR"
    HaulEUR = Format(txtBPhaulage, "#########0.00##")
    HaulGBP = Format(txtBPhaulage / gcurXCHGRATE, "#########0.00##")
End Select

'Add record to tmp_pidettmp
TSQL = "INSERT INTO tmp_pidettmp (Branch,OrderType,IntInvNo,AdviceNote,OrderNo,Line,Rev,Coff_No" & _
",Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
"CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer," & _
"HaulPer,Qty,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP" & _
",CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID," & _
"BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE," & _
"Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd," & _
"OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,ucamt,spinvno) VALUES ("

'THIS WAS MODIFIED ON 19/08/2013 AS ALL HAULAGE WAS BEING CODED TO 'HF' (SEE COMMENTED OUT CODE BELOW)
TSQL = TSQL + "'" + Trim(rsSiDet!branch) + "'," & _
"'" + Trim(rsSiDet!OrderType) + "'," & _
"'" + gstrInternalBPInvoiceno + "'," & _
"'" + Trim(rsSiDet!AdviceNote) + "'," & _
"'" + Trim(rsSiDet!Orderno) + "'," & _
Trim(Str(rsSiDet!Line)) + "," & _
"'" + Trim(rsSiDet!Rev) + "'," & _
Str(rsSiDet!coff_no) + "," & _
Trim(Str(rsSiDet!Coff_suffix)) + "," & _
Trim(Str(rsSiDet!seqno)) + "," & _
"'" + Trim(rsSiDet!customer) + "'," & _
"'" + Trim(Left(BPSvcInvMain!cmbSupplier, 10)) + "'," & _
"'" + Trim(rsSiDet!works) + "'," & _
Trim(Str(rsSiDet!TMBRickYard)) + "," & _
"''," & _
"''," & _
"'" + Trim(rsSiDet!analysiscode) + "'," & _
"'" + IIf(IsNull(rsSiDet!Desc1), "", Trim(rsSiDet!Desc1)) + "'," & _
"'" + IIf(IsNull(rsSiDet!Desc2), "", Trim(rsSiDet!Desc2)) + "'," & _
"'" + IIf(IsNull(rsSiDet!Desc3), "", Trim(rsSiDet!Desc3)) + "',"
'TSQL = TSQL + "'" + Trim(rsSiDet!branch) + "'," & _
'"'" + Trim(rsSiDet!OrderType) + "'," & _
'"'" + gstrInternalBPInvoiceno + "'," & _
'"'" + Trim(rsSiDet!AdviceNote) + "'," & _
'"'" + Trim(rsSiDet!Orderno) + "'," & _
'Trim(Str(rsSiDet!Line)) + "," & _
'"'" + Trim(rsSiDet!Rev) + "'," & _
'Str(rsSiDet!coff_no) + "," & _
'Trim(Str(rsSiDet!Coff_suffix)) + "," & _
'Trim(Str(rsSiDet!seqno)) + "," & _
'"'" + Trim(rsSiDet!customer) + "'," & _
'"'" + Trim(Left(BPSvcInvMain!cmbSupplier, 10)) + "'," & _
'"'" + Trim(rsSiDet!works) + "'," & _
'Trim(Str(rsSiDet!TMBRickYard)) + "," & _
'"''," & _
'"''," & _
'"'HF'," & _
'"'" + IIf(IsNull(rsSiDet!Desc1), "", Trim(rsSiDet!Desc1)) + "'," & _
'"'" + IIf(IsNull(rsSiDet!Desc2), "", Trim(rsSiDet!Desc2)) + "'," & _
'"'" + IIf(IsNull(rsSiDet!Desc3), "", Trim(rsSiDet!Desc3)) + "',"

TSQL = TSQL + Trim(Str(txtBPGoods)) + "," & _
Trim(Str(txtBPGoods)) + "," & _
"0," & _
Trim(Str(txtBPcrane)) + "," & _
Trim(Str(txtBPcrane)) + "," & _
"0," & _
Trim(Str(txtBPbanding)) + "," & _
Trim(Str(txtBPbanding)) + "," & _
"0," & _
Trim(Str(HaulGBP)) + "," & _
Trim(Str(HaulEUR)) + "," & _
Trim(Str(HaulEUR)) + ","

TSQL = TSQL + "'" + Trim(txtBPper) + "'," & _
"'" + Trim(txtBPhaulper) + " '," & _
Trim(Str(txtBPqty)) + "," & _
Format(price(CCur(txtBPqty), CCur(txtBPGoods), Trim(txtBPper)), "#########0.00") + "," & _
Format(price(CCur(txtBPqty), CCur(txtBPGoods), Trim(txtBPper)), "#########0.00") + "," & _
"0," & _
Format(price(CCur(txtBPqty), CCur(txtBPcrane), Trim(txtBPper)), "#########0.00") + "," & _
Format(price(CCur(txtBPqty), CCur(txtBPcrane), Trim(txtBPper)), "#########0.00") + "," & _
"0," & _
Format(price(CCur(txtBPqty), CCur(txtBPbanding), Trim(txtBPper)), "#########0.00") + "," & _
Format(price(CCur(txtBPqty), CCur(txtBPbanding), Trim(txtBPper)), "#########0.00") + "," & _
"0," & _
Format(price(CCur(txtBPqty), CCur(HaulGBP), Trim(txtBPhaulper)), "#########0.00") + "," & _
Format(price(CCur(txtBPqty), CCur(HaulEUR), Trim(txtBPhaulper)), "#########0.00") + "," & _
Format(price(CCur(txtBPqty), CCur(HaulEUR), Trim(txtBPhaulper)), "#########0.00") + ","

TSQL = TSQL + "0," & _
"'" + Trim(rsSiDet!DorE) + "'," & _
"'" + IIf(IsNull(rsSiDet!Plot), "", rsSiDet!Plot) + "'," & _
"'" + IIf(IsNull(rsSiDet!LiftStage), "", rsSiDet!LiftStage) + "'," & _
"'" + IIf(IsNull(rsSiDet!BuyersOrder), "", rsSiDet!BuyersOrder) + "'," & _
"'" + Trim(rsSiDet!Salesperson1) + "'," & _
"'" + Trim(rsSiDet!Salesperson2) + "'," & _
"'" + Trim(rsSiDet!Salesperson3) + "'," & _
"'" + IIf(IsNull(rsSiDet!TMSpecifier), "", Trim(rsSiDet!TMSpecifier)) + "'," & _
Trim(Str(rsSiDet!weightinkg)) + "," & _
"'" + IIf(IsNull(rsSiDet!shipmthd), "", Trim(rsSiDet!shipmthd)) + "',"

TSQL = TSQL + "'" + IIf(IsNull(rsSiDet!OriginCountry), "", Trim(rsSiDet!OriginCountry)) + "'," & _
"'" + IIf(IsNull(rsSiDet!VehicleType), "", Trim(rsSiDet!VehicleType)) + "'," & _
"'" + Str(Now()) + "'," & _
"'" + Trim(DBUser) + "'," & _
"'" + Str(Now()) + "'," & _
"'" + Trim(DBUser) + "'," & _
Trim(Str(txtBPTheo)) + "," & _
Trim(Str(UcAmt)) + "," & _
"'" + Trim(rsSiDet!TMInvoiceNo) + "')"

dbTMP.Execute TSQL, dbSeeChanges

Unload BPSvcInvDet

End Sub

Private Sub btncancel_Click()
Unload BPSvcInvDet
End Sub

Private Sub Form_Load()

bp_drawn = False

Dim level1 As Currency, level2 As Currency, level3 As Currency
Dim hval As Currency, gval As Currency

txtOrder = rsSiDet!Orderno
txtCallOff = Trim(Str(rsSiDet!coff_no))
txtLine = rsSiDet!Line
txtSuffix = rsSiDet!Coff_suffix
txtDesc1 = IIf(IsNull(rsSiDet!Desc1), "", rsSiDet!Desc1)
txtDesc2 = IIf(IsNull(rsSiDet!Desc2), "", rsSiDet!Desc2)
txtDesc3 = IIf(IsNull(rsSiDet!Desc3), "", rsSiDet!Desc3)
txtBPqty = rsSiDet!qty
'level1 = rsSopRevision!cranegbp - (rsSopRevision!cranegbp * (rsSopRevision!cranedisc1 / 100))
'level2 = level1 - (level1 * rsSopRevision!cranedisc2 / 100)
'level3 = level2 - (level2 * rsSopRevision!cranedisc3 / 100)
'txtBPcrane = Format(level3, "#########0.00")
txtBPcrane = Format(0, "####0.00")
'level1 = rsSopRevision!bandgbp - (rsSopRevision!bandgbp * (rsSopRevision!banddisc1 / 100))
'level2 = level1 - (level1 * rsSopRevision!banddisc2 / 100)
'level3 = level2 - (level2 * rsSopRevision!banddisc3 / 100)
'txtBPbanding = Format(level3, "#########0.00")
txtBPbanding = Format(0, "####0.00")
Select Case BPSvcInvMain.txtBPCurncyID
    Case "GBP"
        level1 = rsSopRevision!HaulGBP - (rsSopRevision!HaulGBP * (rsSopRevision!hauldisc1 / 100))
        level2 = level1 - (level1 * rsSopRevision!hauldisc2 / 100)
        level3 = level2 - (level2 * rsSopRevision!hauldisc3 / 100)
        txtBPhaulage = Format(level3, "#########0.00")
    Case "EUR"
        level1 = rsSopRevision!HaulEUR - (rsSopRevision!HaulEUR * (rsSopRevision!hauldisc1 / 100))
        level2 = level1 - (level1 * rsSopRevision!hauldisc2 / 100)
        level3 = level2 - (level2 * rsSopRevision!hauldisc3 / 100)
        txtBPhaulage = Format(level3, "#########0.00")
End Select
txtBPper = rsSopRevision!BPper
txtBPhaulper = rsSopRevision!HaulPer
gval = Format(price(CCur(txtBPqty), CCur(txtBPcrane) + CCur(txtBPbanding), txtBPper), "#########0.00")
hval = Format(price(CCur(txtBPqty), CCur(txtBPhaulage), txtBPhaulper), "########0.00")
txtBPtotal = Format(gval + hval, "#########0.00")
txtBPTheo = txtBPtotal
bp_drawn = True
txtBPGoods = 0

End Sub

Sub recalcBP()

Dim gval As Currency, hval As Currency
If bp_drawn = True Then
    'Called when a value is changed in the BP side
    gval = Format(price(CCur(txtBPqty), CCur(txtBPcrane) + CCur(txtBPbanding), txtBPper), "#########0.00")
    hval = Format(price(CCur(txtBPqty), CCur(txtBPhaulage), txtBPhaulper), "########0.00")
    txtBPtotal = Format(gval + hval, "#########0.00")
End If

End Sub

Private Sub txtBPbanding_LostFocus()
If Not IsNumeric(txtBPbanding) Then
    txtBPbanding = 0
End If
recalcBP
End Sub

Private Sub txtBPcrane_LostFocus()
If Not IsNumeric(txtBPcrane) Then
    txtBPcrane = 0
End If
recalcBP
End Sub

Private Sub txtBPhaulage_LostFocus()
If Not IsNumeric(txtBPhaulage) Then
    txtBPhaulage = 0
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

If Not IsNumeric(txtBPtotal) Then
    txtBPtotal = 0
End If
If Not IsNumeric(txtBPhaulage) Then
    txtBPhaulage = 0
End If
If Not IsNumeric(txtBPcrane) Then
    txtBPcrane = 0
End If
If Not IsNumeric(txtBPbanding) Then
    txtBPbanding = 0
End If

GoodsTotal = Val(txtBPtotal) - Val(price(txtBPqty, txtBPcrane, txtBPper))
GoodsTotal = GoodsTotal - Val(price(txtBPqty, txtBPbanding, txtBPper))

txtBPhaulage = Format(unitprice(txtBPqty, GoodsTotal, txtBPhaulper), "########0.000000")

End Sub
