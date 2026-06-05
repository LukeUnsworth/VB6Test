VERSION 5.00
Begin VB.Form SPCROrdDet 
   Caption         =   "Order Credit Details"
   ClientHeight    =   5520
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6990
   Icon            =   "SPCROrdDet.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5520
   ScaleWidth      =   6990
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox txtIspper 
      Height          =   315
      Left            =   5400
      TabIndex        =   39
      Text            =   "Combo1"
      Top             =   3840
      Width           =   1455
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   720
      TabIndex        =   23
      Text            =   "Text1"
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   4560
      TabIndex        =   22
      Text            =   "Text1"
      Top             =   120
      Width           =   855
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2760
      TabIndex        =   21
      Text            =   "Text1"
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6000
      TabIndex        =   20
      Text            =   "Text1"
      Top             =   120
      Width           =   855
   End
   Begin VB.TextBox txtCproduct 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   19
      Text            =   "Text1"
      Top             =   840
      Width           =   1695
   End
   Begin VB.TextBox txtCdescription1 
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   1920
      Width           =   5535
   End
   Begin VB.TextBox txtCqtypromised 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   3120
      Width           =   1455
   End
   Begin VB.TextBox txtCspprice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   3480
      Width           =   1455
   End
   Begin VB.TextBox txtCspper 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   3840
      Width           =   1455
   End
   Begin VB.TextBox txtIproduct 
      Height          =   285
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   840
      Width           =   1695
   End
   Begin VB.TextBox txtIqtypromised 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5400
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   3120
      Width           =   1455
   End
   Begin VB.TextBox txtIspprice 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5400
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   3480
      Width           =   1455
   End
   Begin VB.TextBox txtClinePrice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   4320
      Width           =   1455
   End
   Begin VB.TextBox txtIlinePrice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   4320
      Width           =   1455
   End
   Begin VB.TextBox txtCdescription2 
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   2160
      Width           =   5535
   End
   Begin VB.TextBox txtCdescription3 
      Height          =   285
      Left            =   1320
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   2400
      Width           =   5535
   End
   Begin VB.TextBox txtIsizeshape 
      Height          =   285
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   1
      Top             =   1200
      Width           =   1695
   End
   Begin VB.TextBox txtCsizeshape 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   14
      Top             =   1200
      Width           =   1695
   End
   Begin VB.TextBox txtIanalysiscode 
      Height          =   285
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   2
      Top             =   1560
      Width           =   1695
   End
   Begin VB.TextBox txtCanalysiscode 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      MaxLength       =   10
      TabIndex        =   13
      Top             =   1560
      Width           =   1695
   End
   Begin VB.TextBox txtCdore 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   2760
      Width           =   975
   End
   Begin VB.ComboBox txtIdore 
      Height          =   315
      ItemData        =   "SPCROrdDet.frx":0442
      Left            =   5880
      List            =   "SPCROrdDet.frx":044C
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2760
      Width           =   975
   End
   Begin VB.CommandButton Command2 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   5400
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   4800
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Add to Credit Note"
      Height          =   615
      Left            =   3840
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   4800
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   120
      TabIndex        =   38
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   4200
      TabIndex        =   37
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   5520
      TabIndex        =   36
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off"
      Height          =   255
      Left            =   2160
      TabIndex        =   35
      Top             =   120
      Width           =   855
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   6840
      Y1              =   480
      Y2              =   480
   End
   Begin VB.Label Label2 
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
      Left            =   1320
      TabIndex        =   34
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label6 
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
      Left            =   5400
      TabIndex        =   33
      Top             =   600
      Width           =   1575
   End
   Begin VB.Label Label7 
      Caption         =   "Product Code"
      Height          =   255
      Left            =   120
      TabIndex        =   32
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   3120
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "SP Price"
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "SP Per"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   3840
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Line SP Value"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   4320
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Size / Shape"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Analysis Code"
      Height          =   255
      Left            =   120
      TabIndex        =   25
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "D or E"
      Height          =   255
      Left            =   120
      TabIndex        =   24
      Top             =   2760
      Width           =   1215
   End
End
Attribute VB_Name = "SPCROrdDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Command1_Click()
Dim SPDiscVal As Currency

RecalcLinePrice

If InStr(1, txtCdescription1, "'") > 0 Or InStr(1, txtCdescription2, "'") > 0 Or InStr(1, txtCdescription3, "'") > 0 Then
    MsgBox "Cannot allow ' character in description", vbOKOnly, "Illegal character"
    Exit Sub
End If

If InStr(1, txtCdescription1, """") > 0 Or InStr(1, txtCdescription2, """") > 0 Or InStr(1, txtCdescription3, """") > 0 Then
    MsgBox "Cannot allow """" character in description", vbOKOnly, "Illegal character"
    Exit Sub
End If
If verify_string(Trim(txtCdescription2), Me.Caption) = False Then Exit Sub
If verify_string(Trim(txtCdescription3), Me.Caption) = False Then Exit Sub
SPDiscVal = Format((CCur(SPCreditOrdMain.txtDiscPerc) / 100) * CCur(txtIlinePrice), "#########0.00")
If SPCRMode = "A" Then
    TSQL = "INSERT INTO tmp_spcrdettmp (Branch,OrderType,TMInvoiceNo," & _
    "AdviceNote,OrderNo,Line,Rev,Coff_No,Coff_suffix,Seqno,Customer,Supplier,Works,TMBrickYard" & _
    ",ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEur,Per,Qty," & _
    "BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscvalCurn," & _
    "SPDiscvalEUR,SPCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,Salesperson1," & _
    "Salesperson2,Salesperson3,TMSpecifier,WeightInKG,Shipmthd,OriginCountry,VehicleType,CreatdDt," & _
    "CreatdBy,ModifDt,ModifBy,ApplyTo) VALUES ("
    
    TSQL = TSQL + "'" + rsInvSizeList!branch + "'," & _
                    "'" + rsInvSizeList!OrderType + "'," & _
                    "'" + Trim(Temp_SP_Cr_No) + "'," & _
                    "'" + Trim(SPCreditOrdMain.txtAdviceNote) + "'," & _
                    "'" + Trim(rsInvSizeList!Orderno) + "'," & _
                    Trim(Str(rsInvSizeList!Line)) + "," & _
                    "'" + Trim(rsInvSizeList!Rev) + "'," & _
                    Str(glngCallOffNo) + "," & _
                    "999," & _
                    Trim(Str(SPCRSeqno)) + "," & _
                    "'" + Left(SPCreditOrdMain.cmbCustomers, 10) + "'," & _
                    "'" + Trim(rsInvSizeList!Supplier) + "'," & _
                    "'" + Trim(rsInvSizeList!works) + "'," & _
                    IIf(UCase(Trim(rsInvSizeList!Supplier)) = "TAYLOR0001", "-1", "0") + "," & _
                    "'" + Trim(txtIproduct) + "'," & _
                    "'" + Trim(txtIsizeshape) + "'," & _
                    "'" + Trim(txtIanalysiscode) + "'," & _
                    """" + Trim(txtCdescription1) + """" + "," & _
                    "'" + Trim(txtCdescription2) + "'," & _
                    "'" + Trim(txtCdescription3) + "'," & _
                    Format(txtIspprice, "#########0.00") + "," & _
                    Format(txtIspprice, "#########0.00") + "," & _
                    "0,"
                    
    TSQL = TSQL + "'" + Trim(txtIspper) + "'," & _
                    Format(txtIqtypromised, "########0.000") + "," & _
                    Format(0, "########0.00") + "," & _
                    Format(txtIlinePrice, "#########0.00") + "," & _
                    Format(txtIlinePrice, "#########0.00") + "," & _
                    "0,"
                    
    TSQL = TSQL + Format(SPCreditOrdMain.txtDiscPerc, "####0.00") + "," & _
                    Format(SPDiscVal, "#########0.00") + "," & _
                    Format(SPDiscVal, "#########0.00") + "," & _
                    "0," & _
                    "'" + IIf(IsNull(rsInvSizeList!spCurncyID), "", Trim(rsInvSizeList!spCurncyID)) + "'," & _
                    "0,"
    
    TSQL = TSQL + "'" + Trim(txtIdore) + "'," & _
                    "''," & _
                    "''," & _
                    "'" + IIf(IsNull(rsInvSizeList!buyers_order), "", Trim(rsInvSizeList!buyers_order)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!Salesperson1), "", rsInvSizeList!Salesperson1) + "',"
                    
    TSQL = TSQL + "'" + IIf(IsNull(rsInvSizeList!Salesperson2), "", Trim(rsInvSizeList!Salesperson2)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!Salesperson3), "", Trim(rsInvSizeList!Salesperson3)) + "'," & _
                    "''," & _
                    "0," & _
                    "'" + IIf(IsNull(rsInvSizeList!shipmthd), "", Trim(rsInvSizeList!shipmthd)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!OriginCountry), "", Trim(rsInvSizeList!OriginCountry)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!VehicleType), "", Trim(rsInvSizeList!VehicleType)) + "'," & _
                    "'" + Str(Now()) + "'," & _
                    "'" + Trim(DBUser) + "'," & _
                    "'" + Str(Now()) + "'," & _
                    "'" + Trim(DBUser) + "'," & _
                    "'" + Trim(rsInvSizeList!Orderno) + "')"

    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    Unload SPCROrdDet
End If

End Sub

Private Sub Command2_Click()
Unload SPCROrdDet
End Sub

Private Sub Form_Load()

ScreenReady = False


If SPCRMode = "A" Then
    txtOrder = rsInvSizeList!Orderno
    txtLine = rsInvSizeList!Line
    txtCallOff = Trim(Str(glngCallOffNo))
    txtSuffix = "999"
    
    txtCproduct = IIf(IsNull(rsInvSizeList!prodcode), "", Trim(rsInvSizeList!prodcode))
    txtCsizeshape = IIf(IsNull(rsInvSizeList!sizeshape), "", Trim(rsInvSizeList!sizeshape))
    txtCanalysiscode = IIf(IsNull(rsInvSizeList!analysiscode), "", Trim(rsInvSizeList!analysiscode))
    txtCdescription1 = IIf(IsNull(rsInvSizeList!description1), "", rsInvSizeList!description1)
    txtCdescription2 = IIf(IsNull(rsInvSizeList!description2), "", rsInvSizeList!description2)
    txtCdescription3 = IIf(IsNull(rsInvSizeList!description3), "", rsInvSizeList!description3)
    txtCdore = rsInvSizeList!D_OR_E
    txtCqtypromised = Format(rsInvSizeList!qty, "########0.000")
    txtCspprice = Format(rsInvSizeList!SPGBP, "########0.00")
    txtCspper = rsInvSizeList!SPPer
    txtClinePrice = Format(price(CCur(txtCqtypromised), CCur(txtCspprice), txtCspper), "########0.00")
    
    txtIproduct = txtCproduct
    txtIsizeshape = txtCsizeshape
    txtIanalysiscode = txtCanalysiscode
    txtIdore = txtCdore
    txtIqtypromised = 0
    txtIspprice = txtCspprice
    txtIspper.AddItem Trim(txtCspper)
    txtIspper.AddItem "l/sum"
    txtIspper = Trim(txtCspper)
    txtIlinePrice = txtClinePrice
End If

ScreenReady = True
RecalcLinePrice

End Sub

Private Sub txtIqtypromised_Change()
If IsNumeric(txtIqtypromised) Then
    RecalcLinePrice
End If

End Sub

Private Sub txtIqtypromised_LostFocus()
If IsNumeric(txtIqtypromised) Then
    RecalcLinePrice
Else
    txtIqtypromised = 0
End If

End Sub

Private Sub txtIspper_Click()
RecalcLinePrice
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

If ScreenReady = True Then
    txtIlinePrice = Format(price(CCur(txtIqtypromised), CCur(txtIspprice), txtIspper), "########0.00")
End If

End Sub

