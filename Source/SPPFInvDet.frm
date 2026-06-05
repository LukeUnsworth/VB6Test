VERSION 5.00
Begin VB.Form SPPFInvDet 
   Caption         =   "Call-Off line details"
   ClientHeight    =   6390
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6975
   Icon            =   "SPPFInvDet.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6390
   ScaleWidth      =   6975
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtIbuyersref 
      Height          =   315
      Left            =   3210
      MaxLength       =   10
      TabIndex        =   13
      Top             =   5550
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtIlift 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   3210
      MaxLength       =   10
      TabIndex        =   12
      Top             =   5550
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtCbuyersref 
      Enabled         =   0   'False
      Height          =   315
      Left            =   3210
      TabIndex        =   38
      Top             =   5550
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtClift 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   3210
      TabIndex        =   39
      Top             =   5550
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtIplot 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   3210
      TabIndex        =   11
      Top             =   5550
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add To Invoice"
      Height          =   315
      Left            =   4080
      TabIndex        =   15
      Top             =   5955
      Width           =   1335
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   5520
      TabIndex        =   16
      Top             =   5955
      Width           =   1335
   End
   Begin VB.TextBox txtImargin 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   5160
      TabIndex        =   53
      Top             =   5550
      Width           =   1695
   End
   Begin VB.TextBox txtITheo 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   5160
      TabIndex        =   52
      Top             =   5145
      Width           =   1695
   End
   Begin VB.TextBox txtIlinePrice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   5160
      TabIndex        =   10
      Top             =   4740
      Width           =   1695
   End
   Begin VB.TextBox txtIspper 
      Enabled         =   0   'False
      Height          =   315
      Left            =   5160
      TabIndex        =   9
      Top             =   4335
      Width           =   1695
   End
   Begin VB.TextBox txtIspprice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   5160
      TabIndex        =   8
      Top             =   3930
      Width           =   1695
   End
   Begin VB.TextBox txtIqtypromised 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   5160
      TabIndex        =   7
      Top             =   3525
      Width           =   1695
   End
   Begin VB.ComboBox txtIdore 
      Height          =   315
      ItemData        =   "SPPFInvDet.frx":0442
      Left            =   5160
      List            =   "SPPFInvDet.frx":044C
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   3120
      Width           =   1695
   End
   Begin VB.TextBox txtCplot 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   3210
      TabIndex        =   40
      Top             =   5550
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtCmargin 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   54
      Top             =   5550
      Width           =   1695
   End
   Begin VB.TextBox txtCTheo 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   51
      Top             =   5145
      Width           =   1695
   End
   Begin VB.TextBox txtClinePrice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   37
      Top             =   4740
      Width           =   1695
   End
   Begin VB.TextBox txtCspper 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   35
      Top             =   4335
      Width           =   1695
   End
   Begin VB.TextBox txtCspprice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   34
      Top             =   3930
      Width           =   1695
   End
   Begin VB.TextBox txtCqtypromised 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   33
      Top             =   3525
      Width           =   1695
   End
   Begin VB.TextBox txtCdore 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   48
      Top             =   3120
      Width           =   1695
   End
   Begin VB.TextBox txtCdescription3 
      Height          =   315
      Left            =   1245
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   2715
      Width           =   5610
   End
   Begin VB.TextBox txtCdescription2 
      Height          =   315
      Left            =   1245
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Top             =   2415
      Width           =   5610
   End
   Begin VB.TextBox txtCdescription1 
      Height          =   315
      Left            =   1245
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   2115
      Width           =   5610
   End
   Begin VB.TextBox txtCanalysiscode 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      MaxLength       =   10
      TabIndex        =   47
      Top             =   1710
      Width           =   1695
   End
   Begin VB.TextBox txtIanalysiscode 
      Height          =   315
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   2
      Top             =   1710
      Width           =   1695
   End
   Begin VB.TextBox txtCsizeshape 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   45
      Top             =   1305
      Width           =   1695
   End
   Begin VB.TextBox txtIsizeshape 
      Height          =   315
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   1
      Top             =   1305
      Width           =   1695
   End
   Begin VB.CheckBox chkFulfilled 
      Caption         =   "This Call-Off Line is fulfilled"
      Height          =   315
      Left            =   3240
      TabIndex        =   14
      Top             =   5550
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtIproduct 
      Height          =   315
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   0
      Top             =   900
      Width           =   1695
   End
   Begin VB.TextBox txtCproduct 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1245
      TabIndex        =   32
      Top             =   900
      Width           =   1695
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   315
      Left            =   6195
      TabIndex        =   24
      Top             =   120
      Width           =   660
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   315
      Left            =   2790
      TabIndex        =   23
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4785
      TabIndex        =   22
      Top             =   120
      Width           =   660
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   315
      Left            =   600
      TabIndex        =   21
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label17 
      Caption         =   "Margin (%):"
      Height          =   255
      Left            =   150
      TabIndex        =   55
      Top             =   5595
      Width           =   1095
   End
   Begin VB.Label Label16 
      Caption         =   "Expected BP:"
      Height          =   255
      Left            =   150
      TabIndex        =   50
      Top             =   5190
      Width           =   1095
   End
   Begin VB.Label Label15 
      Caption         =   "D or E:"
      Height          =   255
      Left            =   150
      TabIndex        =   49
      Top             =   3165
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Analysis Code:"
      Height          =   255
      Left            =   150
      TabIndex        =   46
      Top             =   1755
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Size / Shape:"
      Height          =   255
      Left            =   150
      TabIndex        =   44
      Top             =   1350
      Width           =   1215
   End
   Begin VB.Label lblPlot 
      Caption         =   "Plot"
      Height          =   255
      Left            =   3315
      TabIndex        =   43
      Top             =   5565
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblLift 
      Caption         =   "Lift/Stage"
      Height          =   255
      Left            =   3315
      TabIndex        =   42
      Top             =   5595
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblBuyersref 
      Caption         =   "Buyer's Ref"
      Height          =   255
      Left            =   3315
      TabIndex        =   41
      Top             =   5610
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Line SP Value:"
      Height          =   270
      Left            =   150
      TabIndex        =   36
      Top             =   4785
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "SP Per:"
      Height          =   255
      Left            =   150
      TabIndex        =   31
      Top             =   4380
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "SP Price:"
      Height          =   255
      Left            =   150
      TabIndex        =   30
      Top             =   3975
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered:"
      Height          =   255
      Left            =   150
      TabIndex        =   29
      Top             =   3570
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description:"
      Height          =   255
      Left            =   150
      TabIndex        =   28
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Product Code:"
      Height          =   255
      Left            =   150
      TabIndex        =   27
      Top             =   945
      Width           =   1215
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      Caption         =   "Pro Forma Invoice"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5160
      TabIndex        =   26
      Top             =   645
      Width           =   1695
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Caption         =   "Order"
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
      Left            =   1245
      TabIndex        =   25
      Top             =   645
      Width           =   1695
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   6840
      Y1              =   540
      Y2              =   540
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off:"
      Height          =   255
      Left            =   2190
      TabIndex        =   20
      Top             =   165
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix:"
      Height          =   255
      Left            =   5715
      TabIndex        =   19
      Top             =   165
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line:"
      Height          =   255
      Left            =   4395
      TabIndex        =   18
      Top             =   165
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Order:"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   165
      Width           =   855
   End
End
Attribute VB_Name = "SPPFInvDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()
Unload SPPFInvDet
End Sub

Private Sub btnAdd_Click()
If verify_string(Trim(txtdescription1), Me.Caption) = False Then
    txtdescription1.SetFocus
    Is_OK = False
    Exit Sub
End If
If verify_string(Trim(txtdescription2), Me.Caption) = False Then
    txtdescription2.SetFocus
    Is_OK = False
    Exit Sub
End If
If verify_string(Trim(txtdescription3), Me.Caption) = False Then
    txtdescription3.SetFocus
    Is_OK = False
    Exit Sub
End If
If Not IsNumeric(txtIqtypromised) Then
    MsgBox "Please enter a valid Delivery Qty", vbOKOnly, "Required Data"
    txtIqtypromised.SetFocus
    Exit Sub
End If
    
If Not IsNumeric(txtIspprice) Then
    MsgBox "Please enter a valid SP Price", vbOKOnly, "Required Data"
    txtIspprice.SetFocus
    Exit Sub
End If

If InStr(1, txtCdescription1, "'") > 0 Or InStr(1, txtCdescription2, "'") > 0 Or InStr(1, txtCdescription3, "'") > 0 Then
    MsgBox "Cannot allow ' character in description", vbOKOnly, "Illegal character"
    Exit Sub
End If

If InStr(1, txtCdescription1, """") > 0 Or InStr(1, txtCdescription2, """") > 0 Or InStr(1, txtCdescription3, """") > 0 Then
    MsgBox "Cannot allow """" character in description", vbOKOnly, "Illegal character"
    Exit Sub
End If

btnAdd.Enabled = False
SaveInvoiceLine

End Sub

Private Sub btncancel_Click()
Unload SPPFInvDet

End Sub

Private Sub Form_Load()

Dim BPTheo As Currency, gval As Currency, hval As Currency
Dim level1 As Currency, level2 As Currency, level3 As Currency

ScreenReady = False
Select Case Left(PFOrderNo, 1)
Case "Q"

Case Else
    If PFRevNo = 999 Then
        qsql = "SELECT * FROM dbo_sop_lines WHERE orderno= '" + PFOrderNo + "' AND " & _
        "line=" + PFLineNo + " AND comment_no = 0 ORDER BY date_effective"
        Set rsPF_Coff_Line = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    Else
        qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + PFOrderNo + "' AND " & _
        "line=" + PFLineNo + " AND comment_no=0 AND Inactive = 0 AND rev = '" + PFRevNo + "' ORDER BY date_effective"
        Set rsPF_Coff_Line = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    End If
End Select

If rsPF_Coff_Line!SPdisc > 0 Then
    If PF_SPDiscPerc = 0 Then
        PF_SPDiscPerc = rsPF_Coff_Line!SPdisc
    Else
        If PF_SPDiscPerc <> rsPF_Coff_Line!SPdisc And rsPF_SiDettmp.RecordCount > 0 Then
            MsgBox "Cannot add this line, as it has different SP discount to other lines already on the invoice", vbOKOnly, "Cannot add line"
            Exit Sub
            Unload Me
        End If
    End If
End If

txtOrder = PFOrderNo
txtLine = PFLineNo
txtCallOff = Trim(Str(glngCallOffNo))
txtSuffix = "999"

txtCproduct = IIf(IsNull(rsPF_Coff_Line!prodcode), "", Trim(rsPF_Coff_Line!prodcode))
txtCsizeshape = IIf(IsNull(rsPF_Coff_Line!sizeshape), "", Trim(rsPF_Coff_Line!sizeshape))
txtCanalysiscode = IIf(IsNull(rsPF_Coff_Line!analysiscode), "", Trim(rsPF_Coff_Line!analysiscode))
txtCdescription1 = rsPF_Coff_Line!description1
txtCdescription2 = IIf(IsNull(rsPF_Coff_Line!description2), "", rsPF_Coff_Line!description2)
txtCdescription3 = IIf(IsNull(rsPF_Coff_Line!description3), "", rsPF_Coff_Line!description3)
txtCdore = rsPF_Coff_Line!D_OR_E
txtCqtypromised = Format(rsPF_Coff_Line!qty, "########0.000")
txtCspprice = Format(rsPF_Coff_Line!SPGBP, "########0.00")
txtCspper = rsPF_Coff_Line!SPPer
txtClinePrice = Format(price(txtCqtypromised, txtCspprice, txtCspper), "########0.00")
'txtCplot = IIf(IsNull(rsPF_Coff_Line!plot), "", rsPF_Coff_Line!plot)
'txtClift = IIf(IsNull(rsPF_Coff_Line!stage), "", rsPF_Coff_Line!stage)
txtCbuyersref = IIf(IsNull(rsPFSopHeader!buyers_order), "", rsPFSopHeader!buyers_order)

txtIproduct = txtCproduct
txtIsizeshape = txtCsizeshape
txtIanalysiscode = txtCanalysiscode
txtIdore = txtCdore
txtIqtypromised = txtCqtypromised
txtIspprice = txtCspprice
txtIspper = txtCspper
txtIlinePrice = txtClinePrice
txtIplot = txtCplot
txtIlift = txtClift
txtIbuyersref = txtCbuyersref

'Work out theoretical BP
level1 = rsPF_Coff_Line!GoodsGBP - (rsPF_Coff_Line!GoodsGBP * (rsPF_Coff_Line!goodsdisc1 / 100))
level2 = level1 - (level1 * (rsPF_Coff_Line!goodsdisc2 / 100))
level3 = level2 - (level2 * (rsPF_Coff_Line!goodsdisc3 / 100))
txtBPgoods = Format(level3, "#########0.00")
                If Trim(SPPFInvMain.txtProjNumber) = "" And Trim(SPPFInvMain.txtdealno) <> "" Then
                level1 = rsPF_Coff_Line!CraneGBP - (rsPF_Coff_Line!CraneGBP * (rsPF_Coff_Line!cranedisc1 / 100))
                level2 = level1 - (level1 * (rsPF_Coff_Line!cranedisc2 / 100))
                level3 = level2 - (level2 * (rsPF_Coff_Line!cranedisc3 / 100))
                txtBPcrane = Format(level3, "#########0.00")
                level1 = rsPF_Coff_Line!BandGBP - (rsPF_Coff_Line!BandGBP * (rsPF_Coff_Line!banddisc1 / 100))
                level2 = level1 - (level1 * (rsPF_Coff_Line!banddisc2 / 100))
                level3 = level2 - (level2 * (rsPF_Coff_Line!banddisc3 / 100))
                txtBPbanding = Format(level3, "#########0.00")
                Else
                    txtBPcrane = "0"
                    txtBPbanding = "0"
                End If
level1 = rsPF_Coff_Line!HaulGBP - (rsPF_Coff_Line!HaulGBP * (rsPF_Coff_Line!hauldisc1 / 100))
level2 = level1 - (level1 * (rsPF_Coff_Line!hauldisc2 / 100))
level3 = level2 - (level2 * (rsPF_Coff_Line!hauldisc3 / 100))
txtBPhaulage = Format(level3, "#########0.00")
gval = Format(price(CCur(txtCqtypromised), CCur(txtBPgoods) + CCur(txtBPcrane) + CCur(txtBPbanding), rsPF_Coff_Line!BPper), "#########0.00")
hval = Format(price(CCur(txtCqtypromised), CCur(txtBPhaulage), rsPF_Coff_Line!HaulPer), "########0.00")
txtCTheo = Format(gval + hval, "#########0.00")
txtITheo = Format(gval + hval, "#########0.00")
txtCmargin = 0
txtImargin = 0
If txtClinePrice > 0 Then
    txtCmargin = Format((CCur(txtClinePrice) - CCur(txtCTheo)) / CCur(txtClinePrice) * 100, "#######0.00")
    txtImargin = Format((CCur(txtIlinePrice) - CCur(txtITheo)) / CCur(txtIlinePrice) * 100, "#######0.00")
End If
chkFulfilled = 0

ScreenReady = True

End Sub

Private Sub Text1_Change()

End Sub

Private Sub txtIqtypromised_Change()
If IsNumeric(txtIqtypromised) Then
    If Val(txtIqtypromised) >= Val(txtCqtypromised) Then
        chkFulfilled = 0
    Else
        chkFulfilled = 0
    End If
    RecalcLinePrice
End If

End Sub

Private Sub txtIqtypromised_LostFocus()
If IsNumeric(txtIqtypromised) Then
    If Val(txtIqtypromised) >= Val(txtCqtypromised) Then
        chkFulfilled = 1
    Else
        chkFulfilled = 0
    End If
    RecalcLinePrice
Else
    txtIqtypromised = 0
End If

End Sub

Private Sub txtIspprice_Change()
If IsNumeric(txtIspprice) Then
    RecalcLinePrice
End If
End Sub

Private Sub txtIspprice_LostFocus()
If Not IsNumeric(txtIspprice) Then
    txtIspprice = Format(0, "########0.00")
Else
    RecalcLinePrice
End If

End Sub

Sub RecalcLinePrice()

Dim BPTheo As Currency, gval As Currency, hval As Currency
Dim level1 As Currency, level2 As Currency, level3 As Currency

If ScreenReady = True Then
    txtIlinePrice = Format(price(txtIqtypromised, txtIspprice, txtIspper), "########0.00")
    'Work out theoretical BP
    level1 = rsPF_Coff_Line!GoodsGBP - (rsPF_Coff_Line!GoodsGBP * (rsPF_Coff_Line!goodsdisc1 / 100))
    level2 = level1 - (level1 * (rsPF_Coff_Line!goodsdisc2 / 100))
    level3 = level2 - (level2 * (rsPF_Coff_Line!goodsdisc3 / 100))
    txtBPgoods = Format(level3, "#########0.00")
    level1 = rsPF_Coff_Line!CraneGBP ' - (rsPF_Coff_Line!CraneGBP * (rsPF_Coff_Line!cranedisc1 / 100))
    level2 = level1 '- (level1 * (rsPF_Coff_Line!cranedisc2 / 100))
    level3 = level2 '- (level2 * (rsPF_Coff_Line!cranedisc3 / 100))
    txtBPcrane = Format(level3, "#########0.00")
    level1 = rsPF_Coff_Line!BandGBP ' - (rsPF_Coff_Line!BandGBP * (rsPF_Coff_Line!banddisc1 / 100))
    level2 = level1 '- (level1 * (rsPF_Coff_Line!banddisc2 / 100))
    level3 = level2 '- (level2 * (rsPF_Coff_Line!banddisc3 / 100))
    txtBPbanding = Format(level3, "#########0.00")
    level1 = rsPF_Coff_Line!HaulGBP - (rsPF_Coff_Line!HaulGBP * (rsPF_Coff_Line!hauldisc1 / 100))
    level2 = level1 - (level1 * (rsPF_Coff_Line!hauldisc2 / 100))
    level3 = level2 - (level2 * (rsPF_Coff_Line!hauldisc3 / 100))
    txtBPhaulage = Format(level3, "#########0.00")
    gval = Format(price(CCur(txtIqtypromised), CCur(txtBPgoods) + CCur(txtBPcrane) + CCur(txtBPbanding), rsPF_Coff_Line!BPper), "#########0.00")
    hval = Format(price(CCur(txtIqtypromised), CCur(txtBPhaulage), rsPF_Coff_Line!HaulPer), "########0.00")
    txtITheo = Format(gval + hval, "#########0.00")
    If txtIlinePrice > 0 Then
        txtImargin = Format((CCur(txtIlinePrice) - CCur(txtITheo)) / CCur(txtIlinePrice) * 100, "#######0.00")
    End If
End If

End Sub

Sub SaveInvoiceLine()

Dim BPTheo As Currency, gval As Currency, hval As Currency
Dim level1 As Currency, level2 As Currency, level3 As Currency

PF_SPSeqno = PF_SPSeqno + 1

'Work out theoretical BP
level1 = rsPF_Coff_Line!GoodsGBP - (rsPF_Coff_Line!GoodsGBP * (rsPF_Coff_Line!goodsdisc1 / 100))
level2 = level1 - (level1 * (rsPF_Coff_Line!goodsdisc2 / 100))
level3 = level2 - (level2 * (rsPF_Coff_Line!goodsdisc3 / 100))
txtBPgoods = Format(level3, "#########0.00")

                If Trim(SPPFInvMain.txtProjNumber) = "" And Trim(SPPFInvMain.txtdealno) <> "" Then
                level1 = rsPF_Coff_Line!CraneGBP - (rsPF_Coff_Line!CraneGBP * (rsPF_Coff_Line!cranedisc1 / 100))
                level2 = level1 - (level1 * (rsPF_Coff_Line!cranedisc2 / 100))
                level3 = level2 - (level2 * (rsPF_Coff_Line!cranedisc3 / 100))
                txtBPcrane = Format(level3, "#########0.00")
                level1 = rsPF_Coff_Line!BandGBP - (rsPF_Coff_Line!BandGBP * (rsPF_Coff_Line!banddisc1 / 100))
                level2 = level1 - (level1 * (rsPF_Coff_Line!banddisc2 / 100))
                level3 = level2 - (level2 * (rsPF_Coff_Line!banddisc3 / 100))
                txtBPbanding = Format(level3, "#########0.00")
                Else
                    txtBPcrane = "0"
                    txtBPbanding = "0"
                End If
                
level1 = rsPF_Coff_Line!HaulGBP - (rsPF_Coff_Line!HaulGBP * (rsPF_Coff_Line!hauldisc1 / 100))
level2 = level1 - (level1 * (rsPF_Coff_Line!hauldisc2 / 100))
level3 = level2 - (level2 * (rsPF_Coff_Line!hauldisc3 / 100))
txtBPhaulage = Format(level3, "#########0.00")

If txtIdore = "D" Then
gval = Format(price(CCur(txtIqtypromised), CCur(txtBPgoods) + CCur(txtBPcrane) + CCur(txtBPbanding), rsPF_Coff_Line!BPper), "#########0.00")
hval = Format(price(CCur(txtIqtypromised), CCur(txtBPhaulage), rsPF_Coff_Line!HaulPer), "########0.00")
txtBPtotal = Format(gval + hval, "#########0.00")
Else
    txtBPtotal = Format(price(CCur(txtIqtypromised), CCur(txtBPgoods), rsPF_Coff_Line!BPper), "#########0.00")
End If

BPTheo = CCur(txtBPtotal)
    
'Create a new record in tmp_sidettmp (Set action='A')
TSQL = "INSERT INTO tmp_sidettmp (Branch,OrderType,TMInvoiceNo,"
TSQL = TSQL + "AdviceNote,OrderNo,Line,Rev,Coff_No,Coff_suffix,Seqno,Customer,Supplier,Works,TMBrickYard,"
TSQL = TSQL + "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEur,Per,Qty,"
TSQL = TSQL + "BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscvalCurn,"
TSQL = TSQL + "SPDiscvalEUR,SPCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,Salesperson1,"
TSQL = TSQL + "Salesperson2,Salesperson3,TMSpecifier,WeightInKG,Shipmthd,OriginCountry,VehicleType,CreatdDt,"
TSQL = TSQL + "CreatdBy,ModifDt,ModifBy,Action,completed) VALUES ("
'#############################################################################################################################################################################################
'TSQL = "INSERT INTO tmp_sidettmp (Branch,OrderType,TMInvoiceNo,"
TSQL = TSQL + "'" + rsPFSopHeader!branch + "',"
    If Trim(SPPFInvMain.txtProjNumber) = "" And Trim(SPPFInvMain.txtdealno) <> "" Then
    TSQL = TSQL + "'" + rsPFSopHeader!OrderType + "',"
    Else
        TSQL = TSQL + "'B',"
    End If
TSQL = TSQL + "'" + Trim(Temp_PF_Inv_No) + "',"
'#############################################################################################################################################################################################
'TSQL = TSQL + "AdviceNote,OrderNo,Line,Rev,Coff_No,Coff_suffix,Seqno,Customer,Supplier,Works,TMBrickYard"
TSQL = TSQL + "'" + Trim(SPPFInvMain.txtAdviceNote) + "',"
TSQL = TSQL + "'" + Trim(rsPFSopHeader!Orderno) + "',"
TSQL = TSQL + Trim(Str(rsPF_Coff_Line!Line)) + ","
    If Trim(SPPFInvMain.txtProjNumber) = "" And Trim(SPPFInvMain.txtdealno) <> "" Then
    TSQL = TSQL + "'" + Trim(rsPF_Coff_Line!Rev) + "',"
    Else
        TSQL = TSQL + "'" + Trim(rsPFSopHeader!Rev) + "',"
    End If
TSQL = TSQL + Trim(glngCallOffNo) + ","
TSQL = TSQL + "999,"
TSQL = TSQL + Trim(Str(PF_SPSeqno)) + ","
TSQL = TSQL + "'" + Trim(rsPFSopHeader!customer) + "',"
TSQL = TSQL + "'" + Trim(PF_GoodsSuppliedBy) + "',"
TSQL = TSQL + "'" + Trim(rsPFSopHeader!works) + "',"
TSQL = TSQL + IIf(UCase(Trim(PF_GoodsSuppliedBy)) = "TAYLOR0001", "-1", "0") + ","
'#############################################################################################################################################################################################
'TSQL = TSQL + ",ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEur,Per,Qty,"
TSQL = TSQL + "'" + Trim(txtIproduct) + "',"
TSQL = TSQL + "'" + Trim(txtIsizeshape) + "',"
TSQL = TSQL + "'" + Trim(txtIanalysiscode) + "',"
TSQL = TSQL + """" + Trim(txtCdescription1) + """" + ","
TSQL = TSQL + "'" + Trim(txtCdescription2) + "',"
TSQL = TSQL + "'" + Trim(txtCdescription3) + "',"
TSQL = TSQL + Format(txtIspprice, "#########0.00") + ","
TSQL = TSQL + Format(txtIspprice, "#########0.00") + ","
TSQL = TSQL + "0,"
TSQL = TSQL + "'" + Trim(txtIspper) + "',"
TSQL = TSQL + Format(txtIqtypromised, "########0.000") + ","
'#############################################################################################################################################################################################
'TSQL = TSQL + "BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscvalCurn,"
TSQL = TSQL + Format(BPTheo, "########0.00") + ","
TSQL = TSQL + Format(txtIlinePrice, "#########0.00") + ","
TSQL = TSQL + Format(txtIlinePrice, "#########0.00") + ","
TSQL = TSQL + "0,"
TSQL = TSQL + Format(rsPF_Coff_Line!SPdisc, "####0.00") + ","
TSQL = TSQL + Format(price(Format(txtIqtypromised, "#########0.000"), Format(txtIspprice, "#########0.00"), Trim(txtIspper)) * (rsPF_Coff_Line!SPdisc / 100), "#########0.00") + ","
TSQL = TSQL + Format(price(Format(txtIqtypromised, "#########0.000"), Format(txtIspprice, "#########0.00"), Trim(txtIspper)) * (rsPF_Coff_Line!SPdisc / 100), "#########0.00") + ","
'#############################################################################################################################################################################################
'TSQL = TSQL + "SPDiscvalEUR,SPCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,Salesperson1,"
TSQL = TSQL + "0,"
    If Trim(SPPFInvMain.txtProjNumber) = "" And Trim(SPPFInvMain.txtdealno) <> "" Then
    TSQL = TSQL + "'" + IIf(IsNull(rsPFSopHeader!spCurncyID), "", Trim(rsPFSopHeader!spCurncyID)) + "',"
    TSQL = TSQL + IIf(gboolLumpSumInvoice = True, "0", "1") + ","
    Else
        TSQL = TSQL + "'GBP',"
        TSQL = TSQL + "0,"
    End If
TSQL = TSQL + "'" + Trim(txtIdore) + "',"
TSQL = TSQL + "'" + Trim(txtIplot) + "',"
TSQL = TSQL + "'" + Trim(txtIlift) + "',"
TSQL = TSQL + "'" + Trim(txtIbuyersref) + "',"
TSQL = TSQL + "'" + IIf(IsNull(rsPFSopHeader!Salesperson1), "", Trim(rsPFSopHeader!Salesperson1)) + "',"
'#############################################################################################################################################################################################
'TSQL = TSQL + "Salesperson2,Salesperson3,TMSpecifier,WeightInKG,Shipmthd,OriginCountry,VehicleType,CreatdDt,"
TSQL = TSQL + "'" + IIf(IsNull(rsPFSopHeader!Salesperson2), "", Trim(rsPFSopHeader!Salesperson2)) + "',"
TSQL = TSQL + "'" + IIf(IsNull(rsPFSopHeader!Salesperson3), "", Trim(rsPFSopHeader!Salesperson3)) + "',"
TSQL = TSQL + "'" + IIf(IsNull(rsPFSopHeader!tmspecifierid), "", Trim(rsPFSopHeader!tmspecifierid)) + "',"
TSQL = TSQL + "0,"
    If Trim(SPPFInvMain.txtProjNumber) = "" And Trim(SPPFInvMain.txtdealno) <> "" Then
    TSQL = TSQL + "'" + IIf(IsNull(rsPFSopHeader!shipmthd), "", Trim(rsPFSopHeader!shipmthd)) + "',"
    TSQL = TSQL + "'" + IIf(IsNull(rsPFSopHeader!OriginCountry), "", Trim(rsPFSopHeader!OriginCountry)) + "',"
    TSQL = TSQL + "'" + IIf(IsNull(rsPFSopHeader!VehicleType), "", Trim(rsPFSopHeader!VehicleType)) + "',"
    Else
        TSQL = TSQL + "'DELIVERED',"
        TSQL = TSQL + "'UNITED KINGDOM',"
        TSQL = TSQL + "'" + TranslateVehicleType(Trim(llun(rsPFSopHeader!VehicleType))) + "',"
    End If
TSQL = TSQL + "'" + Format(Now, "DD/MM/YYYY") + "',"
'#############################################################################################################################################################################################
'TSQL = TSQL + "CreatdBy,ModifDt,ModifBy,Action,completed) VALUES ("
TSQL = TSQL + "'" + Trim(DBUser) + "',"
TSQL = TSQL + "'" + Format(Now, "DD/MM/YYYY") + "',"
TSQL = TSQL + "'" + Trim(DBUser) + "',"
TSQL = TSQL + "'A',"
TSQL = TSQL + "'" + Str(chkFulfilled) + "')"
'#############################################################################################################################################################################################

dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Unload SPPFInvDet

End Sub
