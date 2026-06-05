VERSION 5.00
Begin VB.Form BPCreditDet 
   Caption         =   "Credit Note line details"
   ClientHeight    =   6075
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5070
   Icon            =   "BPCreditDet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6075
   ScaleWidth      =   5070
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2400
      TabIndex        =   26
      Text            =   "Text1"
      Top             =   360
      Width           =   615
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3120
      TabIndex        =   25
      Text            =   "Text1"
      Top             =   0
      Width           =   1215
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   600
      TabIndex        =   24
      Text            =   "Text1"
      Top             =   360
      Width           =   615
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   23
      Text            =   "Text1"
      Top             =   0
      Width           =   1215
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add to Credit Note"
      Height          =   615
      Left            =   2880
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   5400
      Width           =   975
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   3960
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   5400
      Width           =   975
   End
   Begin VB.TextBox txtseqno 
      Enabled         =   0   'False
      Height          =   285
      Left            =   4440
      TabIndex        =   22
      Text            =   "Text1"
      Top             =   360
      Width           =   375
   End
   Begin VB.TextBox txtDesc3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   21
      Top             =   1320
      Width           =   3615
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   20
      Top             =   1080
      Width           =   3615
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   19
      Top             =   840
      Width           =   3615
   End
   Begin VB.TextBox txtCRqty 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3360
      TabIndex        =   0
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   2040
      Width           =   1575
   End
   Begin VB.TextBox txtDBqty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   2040
      Width           =   1575
   End
   Begin VB.TextBox txtDBGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.TextBox txtCRgoods 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3360
      TabIndex        =   1
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.TextBox txtCRcrane 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3360
      TabIndex        =   2
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   2880
      Width           =   1575
   End
   Begin VB.TextBox txtCRbanding 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3360
      TabIndex        =   3
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox txtDBper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   3600
      Width           =   1575
   End
   Begin VB.TextBox txtCRper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3360
      TabIndex        =   4
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   3600
      Width           =   1575
   End
   Begin VB.TextBox txtDBhaulage 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   4080
      Width           =   1575
   End
   Begin VB.TextBox txtCRhaulage 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3360
      TabIndex        =   5
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   4080
      Width           =   1575
   End
   Begin VB.TextBox txtDBHaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   14
      Text            =   "Text1"
      Top             =   4440
      Width           =   1575
   End
   Begin VB.TextBox txtCRhaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3360
      TabIndex        =   6
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   4440
      Width           =   1575
   End
   Begin VB.TextBox txtDBtotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   4920
      Width           =   1575
   End
   Begin VB.TextBox txtCRtotal 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3360
      TabIndex        =   7
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   4920
      Width           =   1575
   End
   Begin VB.TextBox txtDBcrane 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   2880
      Width           =   1575
   End
   Begin VB.TextBox txtDBbanding 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox txtBPTheo 
      Height          =   285
      Left            =   1320
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   5520
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   4920
      Y1              =   720
      Y2              =   720
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off"
      Height          =   255
      Left            =   2520
      TabIndex        =   42
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   1920
      TabIndex        =   41
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   240
      TabIndex        =   40
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   360
      TabIndex        =   39
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "SP Line"
      Height          =   255
      Left            =   3840
      TabIndex        =   38
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   37
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered"
      Height          =   255
      Left            =   0
      TabIndex        =   36
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Credit Note"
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
      Left            =   3360
      TabIndex        =   35
      Top             =   1680
      Width           =   1575
   End
   Begin VB.Label Label7 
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
      Left            =   1440
      TabIndex        =   34
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label9 
      Caption         =   "Goods"
      Height          =   255
      Left            =   0
      TabIndex        =   33
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Crane"
      Height          =   255
      Left            =   0
      TabIndex        =   32
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "Banding"
      Height          =   255
      Left            =   0
      TabIndex        =   31
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Per"
      Height          =   255
      Left            =   0
      TabIndex        =   30
      Top             =   3600
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Haulage"
      Height          =   255
      Left            =   0
      TabIndex        =   29
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "Per"
      Height          =   255
      Left            =   0
      TabIndex        =   28
      Top             =   4440
      Width           =   1215
   End
   Begin VB.Label Label16 
      Caption         =   "Total"
      Height          =   255
      Left            =   0
      TabIndex        =   27
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Line Line2 
      X1              =   1200
      X2              =   4920
      Y1              =   4800
      Y2              =   4800
   End
End
Attribute VB_Name = "BPCreditDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAdd_Click()

Dim SupplrInvNo As String
RecalcCR

'Put new record into tmp_bpcrdb
TSQL = "INSERT INTO tmp_bpcrdb (Branch,OrderType,IntInvNo,AdviceNote,OrderNo,Line,Rev,Coff_No" & _
    ",Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
    ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
    "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer," & _
    "HaulPer,Qty,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP" & _
    ",CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID," & _
    "BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE," & _
    "Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd," & _
    "OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,ucamt,reversed,debitref,applyto) VALUES ("
    
    TSQL = TSQL + "'" + Trim(rsDebits!branch) + "'," & _
    "'" + Trim(rsDebits!OrderType) + "'," & _
    "'" + Temp_BP_Cr_No + "'," & _
    "'" + Trim(rsDebits!AdviceNote) + "'," & _
    "'" + Trim(rsDebits!Orderno) + "'," & _
    Trim(Str(rsDebits!Line)) + "," & _
    "'" + Trim(rsDebits!Rev) + "'," & _
    Str(rsDebits!coff_no) + "," & _
    Trim(Str(rsDebits!Coff_suffix)) + "," & _
    Trim(Str(rsDebits!seqno)) + "," & _
    "'" + Trim(rsDebits!customer) + "'," & _
    "'" + Trim(Left(BPCreditMain!cmbSupplier, 10)) + "'," & _
    "'" + Trim(rsDebits!works) + "'," & _
    Trim(Str(rsDebits!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsDebits!prodcode), "", Trim(rsDebits!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsDebits!sizeshape), "", Trim(rsDebits!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsDebits!analysiscode), "", Trim(rsDebits!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsDebits!Desc1), "", Trim(rsDebits!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsDebits!Desc2), "", Trim(rsDebits!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Desc3), "", Trim(rsDebits!Desc3)) + "',"
    
    TSQL = TSQL + Trim(Str(txtCRgoods)) + "," & _
    Trim(Str(txtCRgoods)) + "," & _
    "0," & _
    Trim(Str(txtCRcrane)) + "," & _
    Trim(Str(txtCRcrane)) + "," & _
    "0," & _
    Trim(Str(txtCRbanding)) + "," & _
    Trim(Str(txtCRbanding)) + "," & _
    "0," & _
    Trim(Str(txtCRhaulage)) + "," & _
    Trim(Str(txtCRhaulage)) + "," & _
    "0,"
    
    TSQL = TSQL + "'" + Trim(txtCRper) + "'," & _
    "'" + Trim(txtCRhaulper) + " '," & _
    Trim(Str(txtCRqty)) + "," & _
    Format(price(CCur(txtCRqty), CDbl(txtCRgoods), Trim(txtCRper)), "#########0.00") + "," & _
    Format(price(CCur(txtCRqty), CDbl(txtCRgoods), Trim(txtCRper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtCRqty), CDbl(txtCRcrane), Trim(txtCRper)), "#########0.00") + "," & _
    Format(price(CCur(txtCRqty), CDbl(txtCRcrane), Trim(txtCRper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtCRqty), CDbl(txtCRbanding), Trim(txtCRper)), "#########0.00") + "," & _
    Format(price(CCur(txtCRqty), CDbl(txtCRbanding), Trim(txtCRper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtCRqty), CDbl(txtCRhaulage), Trim(txtCRhaulper)), "#########0.00") + "," & _
    Format(price(CCur(txtCRqty), CDbl(txtCRhaulage), Trim(txtCRhaulper)), "#########0.00") + "," & _
    "0,"
    
    TSQL = TSQL + "0," & _
    "'" + Trim(rsDebits!DorE) + "'," & _
    "'" + IIf(IsNull(rsDebits!Plot), "", rsDebits!Plot) + "'," & _
    "'" + IIf(IsNull(rsDebits!LiftStage), "", rsDebits!LiftStage) + "'," & _
    "'" + IIf(IsNull(rsDebits!BuyersOrder), "", rsDebits!BuyersOrder) + "'," & _
    "'" + Trim(rsDebits!Salesperson1) + "'," & _
    "'" + Trim(rsDebits!Salesperson2) + "'," & _
    "'" + Trim(rsDebits!Salesperson3) + "'," & _
    "'" + IIf(IsNull(rsDebits!TMSpecifier), "", Trim(rsDebits!TMSpecifier)) + "'," & _
    Trim(Str(rsDebits!weightinkg)) + "," & _
    "'" + IIf(IsNull(rsDebits!shipmthd), "", Trim(rsDebits!shipmthd)) + "',"
    
    TSQL = TSQL + "'" + IIf(IsNull(rsDebits!OriginCountry), "", Trim(rsDebits!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsDebits!VehicleType), "", Trim(rsDebits!VehicleType)) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    Trim(Str(0)) + "," & _
    Trim(Str(0)) + ",0,'" + rsDebits!IntInvNo + "','" + rsDebits!DebitRef + "')"
    
    dbTMP.Execute TSQL, dbSeeChanges
    Unload BPCreditDet
End Sub

Private Sub btncancel_Click()
Unload BPCreditDet
End Sub

Private Sub Form_Load()

ScreenReady = False

txtOrder = rsDebits!Orderno
txtCallOff = Trim(Str(rsDebits!coff_no))
txtLine = rsDebits!Line
txtSuffix = rsDebits!Coff_suffix
txtseqno = rsDebits!seqno
txtDesc1 = IIf(IsNull(rsDebits!Desc1), "", rsDebits!Desc1)
txtDesc2 = IIf(IsNull(rsDebits!Desc2), "", rsDebits!Desc2)
txtDesc3 = IIf(IsNull(rsDebits!Desc3), "", rsDebits!Desc3)
txtDBqty = Format(rsDebits!qty, "########0.000")
txtDBGoods = Format(rsDebits!GoodsGBP, "########0.00")
txtDBcrane = Format(rsDebits!CraneGBP, "########0.00")
txtDBbanding = Format(rsDebits!BandGBP, "########0.00")
txtDBper = rsDebits!BPper
txtDBhaulage = Format(rsDebits!HaulGBP, "########0.00")
txtDBHaulper = rsDebits!HaulPer
txtDBtotal = Format(rsDebits!Goodslinevalgbp + rsDebits!bandlinevalgbp + rsDebits!cranelinevalgbp + rsDebits!haullinevalgbp, "########0.00")
txtCRqty = txtDBqty
txtCRgoods = txtDBGoods
txtCRcrane = txtDBcrane
txtCRbanding = txtDBbanding
txtCRhaulage = txtDBhaulage
txtCRper = txtDBper
txtCRhaulper = txtDBHaulper
txtCRtotal = txtDBtotal
txtCRtotal_LostFocus

ScreenReady = True

End Sub

Sub RecalcCR()

Dim gval As Currency, hval As Currency
If ScreenReady = True Then
    'Called when a value is changed in the credit side
    gval = Format(price(CCur(txtCRqty), CDbl(txtCRgoods) + CDbl(txtCRcrane) + CDbl(txtCRbanding), txtCRper), "#########0.00")
    hval = Format(price(CCur(txtCRqty), CDbl(txtCRhaulage), txtCRhaulper), "########0.00")
    txtCRtotal = Format(gval + hval, "#########0.00")
End If

End Sub

Private Sub txtCRbanding_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtCRhaulage.SetFocus

End Sub

Private Sub txtcrbanding_LostFocus()
If Not IsNumeric(txtCRbanding) Then
    txtCRbanding = 0
End If
RecalcCR
End Sub

Private Sub txtCRcrane_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtCRbanding.SetFocus
End Sub

Private Sub txtcrcrane_LostFocus()
If Not IsNumeric(txtCRcrane) Then
    txtCRbanding = 0
End If
RecalcCR
End Sub

Private Sub txtCRgoods_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtCRcrane.SetFocus
End Sub

Private Sub txtcrgoods_LostFocus()
If Not IsNumeric(txtCRgoods) Then
    txtCRgoods = 0
End If
RecalcCR
End Sub

Private Sub txtCRhaulage_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
If txtCRtotal.Enabled = True Then
    txtCRtotal.SetFocus
Else
    txtCRqty.SetFocus
End If

End Sub

Private Sub txtcrhaulage_LostFocus()
If Not IsNumeric(txtCRhaulage) Then
    txtCRhaulage = 0
End If
RecalcCR
End Sub

Private Sub txtCRqty_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtCRgoods.SetFocus
End Sub

Private Sub txtcrqty_LostFocus()
If Not IsNumeric(txtCRqty) Then
    txtCRqty = 0
End If
RecalcCR
End Sub

Private Sub txtCRtotal_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtCRqty.SetFocus

End Sub

Private Sub txtCRtotal_LostFocus()
If Not IsNumeric(txtCRtotal) Then
    txtCRtotal = 0
End If
If Not IsNumeric(txtCRgoods) Then
    txtCRgoods = 0
End If
If Not IsNumeric(txtCRhaulage) Then
    txtCRhaulage = 0
End If
'MJB MADE THE FOLLOWING CHANGES 20/1/00 TO ACCOMODATE LINES WITH JUST BANDING OR CRANE CHARGES
'/////////////////////////
If Not IsNumeric(txtCRcrane) Then
    txtCRcrane = 0
End If
If Not IsNumeric(txtCRbanding) Then
    txtCRbanding = 0
End If
'/////////////////////////

If txtCRgoods > 0 Then
    txtCRgoods = Format(unitprice(txtCRqty, txtCRtotal, txtCRper), "#########0.0000000")
'/////////////////////////
ElseIf txtCRcrane > 0 Then
    txtCRcrane = Format(unitprice(txtCRqty, txtCRtotal, txtCRper), "#########0.0000000")
ElseIf txtCRbanding > 0 Then
    txtCRbanding = Format(unitprice(txtCRqty, txtCRtotal, txtCRper), "#########0.0000000")
'/////////////////////////
Else
    txtCRhaulage = Format(unitprice(txtCRqty, txtCRtotal, txtCRhaulper), "########0.0000000")
End If
End Sub
