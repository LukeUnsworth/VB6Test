VERSION 5.00
Begin VB.Form SPCRDet 
   Caption         =   "Invoice Credit Details"
   ClientHeight    =   5475
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6915
   Icon            =   "SPCRDet.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5475
   ScaleWidth      =   6915
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   720
      TabIndex        =   24
      Text            =   "Text1"
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   4560
      TabIndex        =   23
      Text            =   "Text1"
      Top             =   120
      Width           =   855
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2760
      TabIndex        =   22
      Text            =   "Text1"
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6000
      TabIndex        =   21
      Text            =   "Text1"
      Top             =   120
      Width           =   855
   End
   Begin VB.TextBox txtCproduct 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   20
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
      TabIndex        =   19
      Text            =   "Text1"
      Top             =   3120
      Width           =   1455
   End
   Begin VB.TextBox txtCspprice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   3480
      Width           =   1455
   End
   Begin VB.TextBox txtCspper 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   17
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
   Begin VB.TextBox txtIspper 
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   3840
      Width           =   1455
   End
   Begin VB.TextBox txtClinePrice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   4320
      Width           =   1455
   End
   Begin VB.TextBox txtIlinePrice 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   10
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
      TabIndex        =   15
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
      TabIndex        =   14
      Top             =   1560
      Width           =   1695
   End
   Begin VB.TextBox txtCdore 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1320
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   2760
      Width           =   975
   End
   Begin VB.ComboBox txtIdore 
      Height          =   315
      ItemData        =   "SPCRDet.frx":0442
      Left            =   5880
      List            =   "SPCRDet.frx":044C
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
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   4800
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Add to Credit Note"
      Height          =   615
      Left            =   3840
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   4800
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   120
      TabIndex        =   39
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   4200
      TabIndex        =   38
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   5520
      TabIndex        =   37
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off"
      Height          =   255
      Left            =   2160
      TabIndex        =   36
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
      TabIndex        =   35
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
      TabIndex        =   34
      Top             =   600
      Width           =   1575
   End
   Begin VB.Label Label7 
      Caption         =   "Product Code"
      Height          =   255
      Left            =   120
      TabIndex        =   33
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   32
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   3120
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "SP Price"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "SP Per"
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   3840
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Line SP Value"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   4320
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Size / Shape"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Analysis Code"
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label15 
      Caption         =   "D or E"
      Height          =   255
      Left            =   120
      TabIndex        =   25
      Top             =   2760
      Width           =   1215
   End
End
Attribute VB_Name = "SPCRDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Command1_Click()
Dim SPDiscVal As Currency
Dim wrkSPGBP As Currency
Dim wrkSPEUR As Currency
Dim LinePriceGBP As Currency
Dim LinePriceEUR As Currency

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

If SPCRMode = "A" Then
    Dim gval As Currency, hval As Currency
    
    ' recalculate the line price correctly in GBP
    
    If Trim(SPCreditMain.txtSPCurncyID) = gconstGBP Then
      wrkSPGBP = txtIspprice
      LinePriceGBP = txtIlinePrice
      wrkSPEUR = 0
      LinePriceEUR = 0
    Else
      ' convert Price charged in foreign currency to GBP using official exchange rate
      wrkSPGBP = txtIspprice / rsExchRate!xchgrate
      LinePriceGBP = txtIlinePrice / rsExchRate!xchgrate
      wrkSPEUR = txtIspprice
      LinePriceEUR = txtIlinePrice
    End If
    
    SPDiscVal = Format((CCur(SPCreditMain.txtDiscPerc) / 100) * CCur(txtIlinePrice), "#########0.00")

    TSQL = "INSERT INTO tmp_spcrdettmp (Branch,OrderType,TMInvoiceNo," & _
    "AdviceNote,OrderNo,Line,Rev,Coff_No,Coff_suffix,Seqno,Customer,Supplier,Works,TMBrickYard" & _
    ",ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEur,Per,Qty," & _
    "BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscvalCurn," & _
    "SPDiscvalEUR,SPCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,BuyersOrderLine,Salesperson1," & _
    "Salesperson2,Salesperson3,TMSpecifier,WeightInKG,Shipmthd,OriginCountry,VehicleType,CreatdDt," & _
    "CreatdBy,ModifDt,ModifBy,ApplyTo) VALUES ("
    
    TSQL = TSQL + "'" + rsInvSizeList!branch + "'," & _
                    "'" + rsInvSizeList!OrderType + "'," & _
                    "'" + Trim(Temp_SP_Cr_No) + "'," & _
                    "'" + Trim(rsInvSizeList!AdviceNote) + "'," & _
                    "'" + Trim(rsInvSizeList!Orderno) + "'," & _
                    Trim(Str(rsInvSizeList!Line)) + "," & _
                    "'" + Trim(rsInvSizeList!Rev) + "'," & _
                    Str(rsInvSizeList!coff_no) + "," & _
                    Trim(Str(rsInvSizeList!COFF_Suffix)) + "," & _
                    Trim(Str(rsInvSizeList!seqno)) + "," & _
                    "'" + Trim(rsInvSizeList!customer) + "'," & _
                    "'" + Trim(rsInvSizeList!Supplier) + "'," & _
                    "'" + Trim(rsInvSizeList!works) + "'," & _
                    IIf(UCase(Trim(rsInvSizeList!Supplier)) = "TAYLOR0001", "-1", "0") + "," & _
                    "'" + Trim(txtIproduct) + "'," & _
                    "'" + Trim(txtIsizeshape) + "'," & _
                    "'" + Trim(txtIanalysiscode) + "'," & _
                    """" + Trim(txtCdescription1) + """" + "," & _
                    "'" + Trim(txtCdescription2) + "'," & _
                    "'" + Trim(txtCdescription3) + "'," & _
                    Format(wrkSPGBP, "#########0.00") + "," & _
                    Format(wrkSPEUR, "#########0.00") + "," & _
                    Format(wrkSPEUR, "#########0.00") + ","
                    
    TSQL = TSQL + "'" + Trim(txtIspper) + "'," & _
                    Format(txtIqtypromised, "########0.000") + "," & _
                    Format(0, "########0.00") + "," & _
                    Format(LinePriceGBP, "#########0.00") + "," & _
                    Format(LinePriceEUR, "#########0.00") + "," & _
                    Format(LinePriceEUR, "#########0.00") + ","
                    
    TSQL = TSQL + Format(SPCreditMain.txtDiscPerc, "####0.00") + "," & _
                  Format(SPDiscVal, "#########0.00") + "," & _
                  Format(SPDiscVal, "#########0.00") + "," & _
                  Format(SPDiscVal, "#########0.00") + "," & _
                    "'" + IIf(IsNull(rsInvSizeList!spcurrency), "", Trim(rsInvSizeList!spcurrency)) + "',"
    
    ' BINV/425 - 24/1/1 goodsmoved never set on
    Select Case SPCreditMain.cmbCRReasons.ListIndex
        Case 0, 3
          TSQL = TSQL & "-1" & ","
        Case 1, 2
          TSQL = TSQL & "0" & ","
        Case Else
          MsgBox "Cant detect a credit note type - cant save it", , "Claires problem"
          Exit Sub
    End Select
    
    
    TSQL = TSQL + "'" + Trim(txtIdore) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!Plot), "", Trim(rsInvSizeList!Plot)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!LiftStage), "", Trim(rsInvSizeList!LiftStage)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!BuyersOrder), "", Trim(rsInvSizeList!BuyersOrder)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!BuyersOrderLine), "", Trim(rsInvSizeList!BuyersOrderLine)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!Salesperson1), "", rsInvSizeList!Salesperson1) + "',"
                    
    TSQL = TSQL + "'" + IIf(IsNull(rsInvSizeList!Salesperson2), "", Trim(rsInvSizeList!Salesperson2)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!Salesperson3), "", Trim(rsInvSizeList!Salesperson3)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!TMSpecifier), "", Trim(rsInvSizeList!TMSpecifier)) + "'," & _
                    "0," & _
                    "'" + IIf(IsNull(rsInvSizeList!shipmthd), "", Trim(rsInvSizeList!shipmthd)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!OriginCountry), "", Trim(rsInvSizeList!OriginCountry)) + "'," & _
                    "'" + IIf(IsNull(rsInvSizeList!VehicleType), "", Trim(rsInvSizeList!VehicleType)) + "'," & _
                    "'" + Str(Now()) + "'," & _
                    "'" + Trim(DBUser) + "'," & _
                    "'" + Str(Now()) + "'," & _
                    "'" + Trim(DBUser) + "'," & _
                    "'" + Trim(rsInvSizeList!TMInvoiceNo) + "')"

    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    Unload SPCRDet
End If

End Sub

Private Sub Command2_Click()
Unload SPCRDet
End Sub

Private Sub Form_Load()

Label11 = Label11 & "(" & txtSPCurncyID & ")"
Label13 = Label13 & "(" & txtSPCurncyID & ")"

ScreenReady = False


If SPCRMode = "A" Then
    txtOrder = rsInvSizeList!Orderno
    txtLine = rsInvSizeList!Line
    txtCallOff = Trim(Str(rsInvSizeList!coff_no))
    txtSuffix = rsInvSizeList!COFF_Suffix
    
    txtCproduct = IIf(IsNull(rsInvSizeList!prodcode), "", Trim(rsInvSizeList!prodcode))
    txtCsizeshape = IIf(IsNull(rsInvSizeList!sizeshape), "", Trim(rsInvSizeList!sizeshape))
    txtCanalysiscode = IIf(IsNull(rsInvSizeList!analysiscode), "", Trim(rsInvSizeList!analysiscode))
    txtCdescription1 = IIf(IsNull(rsInvSizeList!Desc1), "", rsInvSizeList!Desc1)
    txtCdescription2 = IIf(IsNull(rsInvSizeList!Desc2), "", rsInvSizeList!Desc2)
    txtCdescription3 = IIf(IsNull(rsInvSizeList!Desc3), "", rsInvSizeList!Desc3)
    txtCdore = rsInvSizeList!DorE
    txtCqtypromised = Format(rsInvSizeList!qty, "########0.000")
    If SPCreditMain.txtSPCurncyID = gconstGBP Then
        txtCspprice = Format(rsInvSizeList!SPGBP, "########0.00")
    Else
        txtCspprice = Format(rsInvSizeList!SPEUR, "########0.00")
    End If
    txtCspper = rsInvSizeList!Per
    txtClinePrice = Format(price(txtCqtypromised, txtCspprice, txtCspper), "########0.00")
    
    txtIproduct = txtCproduct
    txtIsizeshape = txtCsizeshape
    txtIanalysiscode = txtCanalysiscode
    txtIdore = txtCdore
    txtIqtypromised = txtCqtypromised
    txtIspprice = txtCspprice
    txtIspper = txtCspper
    txtIlinePrice = txtClinePrice
    
End If

ScreenReady = True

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
    txtIlinePrice = Format(price(txtIqtypromised, txtIspprice, txtIspper), "########0.00")
End If

End Sub

