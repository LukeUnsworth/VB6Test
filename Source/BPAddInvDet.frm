VERSION 5.00
Begin VB.Form BPAddInvDet 
   Caption         =   "Additional Line Details"
   ClientHeight    =   6330
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4830
   Icon            =   "BPAddInvDet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6330
   ScaleWidth      =   4830
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtUCAmt 
      Height          =   285
      Left            =   660
      TabIndex        =   42
      Text            =   "Text1"
      Top             =   5820
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2280
      TabIndex        =   25
      Text            =   "Text1"
      Top             =   360
      Width           =   615
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3000
      TabIndex        =   24
      Text            =   "Text1"
      Top             =   0
      Width           =   1215
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   720
      TabIndex        =   23
      Text            =   "Text1"
      Top             =   360
      Width           =   615
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1080
      TabIndex        =   22
      Text            =   "Text1"
      Top             =   0
      Width           =   1215
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add to Invoice"
      Height          =   615
      Left            =   2640
      TabIndex        =   6
      Top             =   5640
      Width           =   975
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   3720
      TabIndex        =   7
      Top             =   5640
      Width           =   975
   End
   Begin VB.TextBox txtseqno 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3960
      TabIndex        =   21
      Text            =   "Text1"
      Top             =   360
      Width           =   375
   End
   Begin VB.TextBox txtDesc3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   20
      Top             =   1560
      Width           =   4575
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   19
      Top             =   1320
      Width           =   4575
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   18
      Top             =   1080
      Width           =   4575
   End
   Begin VB.TextBox txtBPqty 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3120
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   2280
      Width           =   1575
   End
   Begin VB.TextBox txtSPqty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   2280
      Width           =   1575
   End
   Begin VB.TextBox txtSPGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtBPgoods 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3120
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtBPcrane 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3120
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtBPbanding 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3120
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   3480
      Width           =   1575
   End
   Begin VB.TextBox txtSPper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   3840
      Width           =   1575
   End
   Begin VB.TextBox txtBPper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3120
      TabIndex        =   14
      Text            =   "Text1"
      Top             =   3840
      Width           =   1575
   End
   Begin VB.TextBox txtSPhaulage 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   4320
      Width           =   1575
   End
   Begin VB.TextBox txtBPhaulage 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3120
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   4320
      Width           =   1575
   End
   Begin VB.TextBox txtSPHaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   4680
      Width           =   1575
   End
   Begin VB.TextBox txtBPhaulper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   3120
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   4680
      Width           =   1575
   End
   Begin VB.TextBox txtSPtotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   5160
      Width           =   1575
   End
   Begin VB.TextBox txtBPtotal 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3120
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   5160
      Width           =   1575
   End
   Begin VB.TextBox txtSPcrane 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   3120
      Width           =   1575
   End
   Begin VB.TextBox txtSPbanding 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   3480
      Width           =   1575
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   4680
      Y1              =   720
      Y2              =   720
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off"
      Height          =   255
      Left            =   2400
      TabIndex        =   41
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   1800
      TabIndex        =   40
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   360
      TabIndex        =   39
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   480
      TabIndex        =   38
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "SP Line"
      Height          =   255
      Left            =   3360
      TabIndex        =   37
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   36
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered"
      Height          =   255
      Left            =   0
      TabIndex        =   35
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Additional Invoice"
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
      Left            =   3120
      TabIndex        =   34
      Top             =   1920
      Width           =   1575
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "Original Invoice"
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
      Left            =   960
      TabIndex        =   33
      Top             =   1920
      Width           =   1815
   End
   Begin VB.Label Label9 
      Caption         =   "Goods"
      Height          =   255
      Left            =   0
      TabIndex        =   32
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Crane"
      Height          =   255
      Left            =   0
      TabIndex        =   31
      Top             =   3120
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "Banding"
      Height          =   255
      Left            =   0
      TabIndex        =   30
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Per"
      Height          =   255
      Left            =   0
      TabIndex        =   29
      Top             =   3840
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Haulage"
      Height          =   255
      Left            =   0
      TabIndex        =   28
      Top             =   4320
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "Per"
      Height          =   255
      Left            =   0
      TabIndex        =   27
      Top             =   4680
      Width           =   1215
   End
   Begin VB.Label Label16 
      Caption         =   "Total"
      Height          =   255
      Left            =   0
      TabIndex        =   26
      Top             =   5160
      Width           =   1215
   End
   Begin VB.Line Line2 
      X1              =   1200
      X2              =   4680
      Y1              =   5040
      Y2              =   5040
   End
End
Attribute VB_Name = "BPAddInvDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()
btnAdd.Enabled = False

Dim NewUcAmt As Currency
Dim lstrSPInvNo As String

NewUcAmt = CCur(txtUCAmt) - CCur(txtBPtotal)

If InStr(1, txtDesc1, "'") > 0 Or InStr(1, txtDesc2, "'") > 0 Or InStr(1, txtDesc3, "'") > 0 Then
    MsgBox "Cannot allow ' character in description", vbOKOnly, "Illegal character"
    Exit Sub
End If

If InStr(1, txtDesc1, """") > 0 Or InStr(1, txtDesc2, """") > 0 Or InStr(1, txtDesc3, """") > 0 Then
    MsgBox "Cannot allow """" character in description", vbOKOnly, "Illegal character"
    Exit Sub
End If
If verify_string(txtDesc1, Me.Caption) = False Then Exit Sub
If verify_string(txtDesc2, Me.Caption) = False Then Exit Sub
If verify_string(txtDesc3, Me.Caption) = False Then Exit Sub

' 30/11/2010 get the pidet that originated this undercharge
lstrSPInvNo = gconstEmptyString
Call getPiDetsByBPInvNo(rsUnderchg!IntInvNo)
If OK Then
    lstrSPInvNo = rsPiDets!SPInvNo
End If

If bpDetMode = "A" Then
    'Add record to tmp_pidettmp
    TSQL = "INSERT INTO tmp_pidettmp (UCAmt,OrigAdvNt,Branch,OrderType,IntInvNo,AdviceNote,OrderNo,Line,Rev,Coff_No" & _
    ",Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
    ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
    "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer," & _
    "HaulPer,Qty,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP" & _
    ",CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID," & _
    "BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE," & _
    "Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd," & _
    "OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,SPInvNo) VALUES (" & _
    Format(NewUcAmt, "#########0.00") + ","
    
    TSQL = TSQL + "'" + Trim(rsUnderchg!AdviceNote) + "'," & _
    "'" + Trim(rsUnderchg!branch) + "'," & _
    "'" + Trim(rsUnderchg!OrderType) + "'," & _
    "'" + gstrInternalBPInvoiceno + "'," & _
    "'" + Trim(BPAddInvMain.txtAdviceNote) + "'," & _
    "'" + Trim(rsUnderchg!Orderno) + "'," & _
    Trim(Str(rsUnderchg!Line)) + "," & _
    "'" + Trim(rsUnderchg!Rev) + "'," & _
    Str(rsUnderchg!coff_no) + "," & _
    Trim(Str(rsUnderchg!Coff_suffix)) + ","
    TSQL = TSQL + Trim(Str(rsUnderchg!seqno)) + "," & _
    "'" + Trim(rsUnderchg!customer) + "'," & _
    "'" + Trim(Left(BPAddInvMain!cmbSupplier, 10)) + "'," & _
    "'" + Trim(rsUnderchg!works) + "'," & _
    Trim(Str(rsUnderchg!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsUnderchg!prodcode), "", Trim(rsUnderchg!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsUnderchg!sizeshape), "", Trim(rsUnderchg!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsUnderchg!analysiscode), "", Trim(rsUnderchg!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsUnderchg!Desc1), "", Trim(rsUnderchg!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsUnderchg!Desc2), "", Trim(rsUnderchg!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsUnderchg!Desc3), "", Trim(rsUnderchg!Desc3)) + "',"
    TSQL = TSQL + Trim(Str(txtBPgoods)) + "," & _
    Trim(Str(txtBPgoods)) + "," & _
    "0," & _
    Trim(Str(txtBPcrane)) + "," & _
    Trim(Str(txtBPcrane)) + "," & _
    "0," & _
    Trim(Str(txtBPbanding)) + "," & _
    Trim(Str(txtBPbanding)) + "," & _
    "0," & _
    Trim(Str(txtBPhaulage)) + "," & _
    Trim(Str(txtBPhaulage)) + "," & _
    "0,"
    TSQL = TSQL + "'" + Trim(txtBPper) + "'," & _
    "'" + Trim(txtBPhaulper) + " '," & _
    Trim(Str(txtBPqty)) + "," & _
    Format(price(CCur(txtBPqty), CCur(txtBPgoods), Trim(txtBPper)), "#########0.00") + "," & _
    Format(price(CCur(txtBPqty), CCur(txtBPgoods), Trim(txtBPper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtBPqty), CCur(txtBPcrane), Trim(txtBPper)), "#########0.00") + "," & _
    Format(price(CCur(txtBPqty), CCur(txtBPcrane), Trim(txtBPper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtBPqty), CCur(txtBPbanding), Trim(txtBPper)), "#########0.00") + "," & _
    Format(price(CCur(txtBPqty), CCur(txtBPbanding), Trim(txtBPper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(txtBPqty), CCur(txtBPhaulage), Trim(txtBPhaulper)), "#########0.00") + "," & _
    Format(price(CCur(txtBPqty), CCur(txtBPhaulage), Trim(txtBPhaulper)), "#########0.00") + "," & _
    "0,"
    TSQL = TSQL + "0," & _
    "'" + Trim(rsUnderchg!DorE) + "'," & _
    "'" + IIf(IsNull(rsUnderchg!Plot), "", rsUnderchg!Plot) + "'," & _
    "'" + IIf(IsNull(rsUnderchg!LiftStage), "", rsUnderchg!LiftStage) + "'," & _
    "'" + IIf(IsNull(rsUnderchg!BuyersOrder), "", rsUnderchg!BuyersOrder) + "'," & _
    "'" + Trim(rsUnderchg!Salesperson1) + "'," & _
    "'" + Trim(rsUnderchg!Salesperson2) + "'," & _
    "'" + Trim(rsUnderchg!Salesperson3) + "'," & _
    "'" + IIf(IsNull(rsUnderchg!TMSpecifier), "", Trim(rsUnderchg!TMSpecifier)) + "'," & _
    Trim(Str(rsUnderchg!weightinkg)) + "," & _
    "'" + IIf(IsNull(rsUnderchg!shipmthd), "", Trim(rsUnderchg!shipmthd)) + "',"
    TSQL = TSQL + "'" + IIf(IsNull(rsUnderchg!OriginCountry), "", Trim(rsUnderchg!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsUnderchg!VehicleType), "", Trim(rsUnderchg!VehicleType)) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    Str(0) + ",'" & lstrSPInvNo & "')"

    dbTMP.Execute TSQL, dbSeeChanges
Else
        'Edit rsbpinv record
    rsBPInv.Edit
    With rsBPInv
    !qty = Trim(Str(txtBPqty))
    !GoodsGBP = Trim(Str(txtBPgoods))
    !GoodsOrderCurncyID = Trim(Str(txtBPgoods))
    !CraneGBP = Trim(Str(txtBPcrane))
    !CraneOrderCurncyID = Trim(Str(txtBPcrane))
    !BandGBP = Trim(Str(txtBPbanding))
    !BandOrderCurncyID = Trim(Str(txtBPbanding))
    !HaulGBP = Trim(Str(txtBPhaulage))
    !HaulOrderCurncyID = Trim(Str(txtBPhaulage))
    !Goodslinevalgbp = Format(price(CCur(txtBPqty), CCur(txtBPgoods), Trim(txtBPper)), "#########0.00") + ","
    !goodslinevalordercurncyid = Format(price(CCur(txtBPqty), CCur(txtBPgoods), Trim(txtBPper)), "#########0.00") + ","
    !cranelinevalgbp = Format(price(CCur(txtBPqty), CCur(txtBPcrane), Trim(txtBPper)), "#########0.00") + ","
    !cranelinevalordercurncyid = Format(price(CCur(txtBPqty), CCur(txtBPcrane), Trim(txtBPper)), "#########0.00") + ","
    !bandlinevalgbp = Format(price(CCur(txtBPqty), CCur(txtBPbanding), Trim(txtBPper)), "#########0.00") + ","
    !bandlinevalordercurncyid = Format(price(CCur(txtBPqty), CCur(txtBPbanding), Trim(txtBPper)), "#########0.00") + ","
    !haullinevalgbp = Format(price(CCur(txtBPqty), CCur(txtBPhaulage), Trim(txtBPper)), "#########0.00") + ","
    !haullinevalordercurncyid = Format(price(CCur(txtBPqty), CCur(txtBPhaulage), Trim(txtBPper)), "#########0.00") + ","
    End With
    rsBPInv.Update
End If
btnAdd.Enabled = True
Unload BPAddInvDet

End Sub

Private Sub btncancel_Click()
Unload BPAddInvDet
End Sub

Private Sub Form_Load()
bp_drawn = False
If bpDetMode = "A" Then
    'Data comes from BP invoice line
    txtOrder = Trim(rsUnderchg!Orderno)
    txtCallOff = Trim(Str(rsUnderchg!coff_no))
    txtLine = Trim(Str(rsUnderchg!Line))
    txtSuffix = Trim(Str(rsUnderchg!Coff_suffix))
    txtseqno = Trim(Str(rsUnderchg!seqno))
    txtDesc1 = IIf(IsNull(rsUnderchg!Desc1), "", Trim(rsUnderchg!Desc1))
    txtDesc2 = IIf(IsNull(rsUnderchg!Desc2), "", Trim(rsUnderchg!Desc2))
    txtDesc3 = IIf(IsNull(rsUnderchg!Desc3), "", Trim(rsUnderchg!Desc3))
    txtSPqty = Format(rsUnderchg!qty, "########0.000")
    txtSPper = Trim(rsUnderchg!BPper)
    txtSPGoods = Format(rsUnderchg!GoodsGBP, "########0.00")
    txtSPcrane = Format(rsUnderchg!CraneGBP, "########0.00")
    txtSPhaulage = Format(rsUnderchg!HaulGBP, "########0.00")
    txtSPHaulper = Trim(rsUnderchg!HaulPer)
    txtSPtotal = Format(rsUnderchg!Goodslinevalgbp + rsUnderchg!cranelinevalgbp + rsUnderchg!bandlinevalgbp + rsUnderchg!haullinevalgbp, "#########0.00")
    
    txtUCAmt = Format(rsUnderchg!u2, "#########0.00")
    
    txtBPqty = Format(0, "########0.000")
    txtBPgoods = Format(0, "#########0.00")
    txtBPcrane = Format(0, "#########0.00")
    txtBPbanding = Format(0, "#########0.00")
    txtBPhaulage = Format(0, "#########0.00")
    txtBPper = Trim(rsUnderchg!BPper)
    txtBPhaulper = Trim(rsUnderchg!HaulPer)
    txtBPtotal = Format(0, "#########0.00")
Else
    'Data comes from existing BP invoice line
    Label7.Caption = "Current"
    Label6.Caption = "Change to"
    txtOrder = Trim(rsBPInv!Orderno)
    txtCallOff = Trim(Str(rsBPInv!coff_no))
    txtLine = Trim(Str(rsBPInv!Line))
    txtSuffix = Trim(Str(rsBPInv!Coff_suffix))
    txtseqno = Trim(Str(rsBPInv!seqno))
    txtDesc1 = IIf(IsNull(rsBPInv!Desc1), "", Trim(rsBPInv!Desc1))
    txtDesc2 = IIf(IsNull(rsBPInv!Desc2), "", Trim(rsBPInv!Desc2))
    txtDesc3 = IIf(IsNull(rsBPInv!Desc3), "", Trim(rsBPInv!Desc3))
    txtSPqty = Format(rsBPInv!qty, "########0.000")
    txtSPper = Trim(rsBPInv!BPper)
    txtSPGoods = Format(rsBPInv!GoodsGBP, "########0.00")
    txtSPcrane = Format(rsBPInv!CraneGBP, "########0.00")
    txtSPbanding = Format(rsBPInv!BandGBP, "########0.00")
    txtSPhaulage = Format(rsBPInv!HaulGBP, "########0.00")
    txtSPHaulper = Trim(rsBPInv!HaulPer)
    txtSPtotal = Format(rsBPInv!Goodslinevalgbp + rsBPInv!cranelinevalgbp + rsBPInv!bandlinevalgbp + rsBPInv!haullinevalgbp, "#########0.00")
    
    txtBPqty = Format(txtSPqty, "########0.000")
    txtBPgoods = Format(txtSPGoods, "#########0.00")
    txtBPcrane = Format(txtSPcrane, "#########0.00")
    txtBPbanding = Format(txtSPbanding, "#########0.00")
    txtBPhaulage = Format(txtSPhaulage, "#########0.00")
    txtBPper = Trim(rsBPInv!BPper)
    txtBPhaulper = Trim(rsBPInv!HaulPer)
    txtBPtotal = txtSPtotal
    
    txtUCAmt = Format(rsBPInv!UcAmt, "#########0.00")
End If
    
bp_drawn = True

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

Private Sub txtBPgoods_LostFocus()
If Not IsNumeric(txtBPgoods) Then
    txtBPgoods = 0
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
Sub recalcBP()

Dim gval As Currency, hval As Currency

SetNNZero

If bp_drawn = True Then
    'Called when a value is changed in the BP side
    gval = Format(price(CCur(txtBPqty), CCur(txtBPgoods) + CCur(txtBPcrane) + CCur(txtBPbanding), txtBPper), "#########0.00")
    hval = Format(price(CCur(txtBPqty), CCur(txtBPhaulage), txtBPhaulper), "########0.00")
    txtBPtotal = Format(gval + hval, "#########0.00")
End If
End Sub

Private Sub txtBPtotal_LostFocus()

Dim GoodsTotal As Double

SetNNZero

GoodsTotal = Val(txtBPtotal) - Val(price(txtBPqty, txtBPcrane, txtBPper))
GoodsTotal = GoodsTotal - Val(price(txtBPqty, txtBPbanding, txtBPper))
GoodsTotal = GoodsTotal - Val(price(txtBPqty, txtBPhaulage, txtBPhaulper))

If txtSPGoods > 0 Then
    txtBPgoods = Format(unitprice(txtBPqty, GoodsTotal, txtBPper), "#########0.000000")
Else
    txtBPhaulage = Format(unitprice(txtBPqty, txtBPtotal, txtBPhaulper), "########0.000000")
End If

End Sub

Sub SetNNZero()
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

End Sub
