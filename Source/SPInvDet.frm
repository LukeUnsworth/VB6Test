VERSION 5.00
Begin VB.Form SPInvDet 
   Caption         =   "Call-Off line details"
   ClientHeight    =   8220
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6945
   Icon            =   "SPInvDet.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8220
   ScaleWidth      =   6945
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdRaiseQuery 
      BackColor       =   &H000000FF&
      Caption         =   "Raise Query"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   45
      MaskColor       =   &H000000FF&
      Style           =   1  'Graphical
      TabIndex        =   94
      Top             =   7545
      Width           =   2145
   End
   Begin VB.TextBox txtRev 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6000
      TabIndex        =   92
      Top             =   0
      Width           =   855
   End
   Begin VB.TextBox txtIHTotTheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   90
      Top             =   5820
      Width           =   1455
   End
   Begin VB.TextBox txtCGTotTheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   89
      Top             =   4980
      Width           =   1455
   End
   Begin VB.TextBox txtIGTotTheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   88
      Top             =   4920
      Width           =   1455
   End
   Begin VB.TextBox txtCHTotTheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   86
      Top             =   5805
      Width           =   1455
   End
   Begin VB.TextBox txthaulper 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   83
      Top             =   5520
      Width           =   1470
   End
   Begin VB.TextBox txtCHtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   81
      Top             =   5250
      Width           =   1455
   End
   Begin VB.TextBox txtbpper 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   82
      Top             =   4695
      Width           =   1455
   End
   Begin VB.TextBox txtCBtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   80
      Top             =   4410
      Width           =   1455
   End
   Begin VB.TextBox txtGoodsDisc1 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   3120
      TabIndex        =   77
      Top             =   3930
      Width           =   735
   End
   Begin VB.TextBox txtGoodsDisc2 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   3840
      TabIndex        =   76
      Top             =   3930
      Width           =   735
   End
   Begin VB.TextBox txtGoodsDisc3 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4560
      TabIndex        =   75
      Top             =   3930
      Width           =   735
   End
   Begin VB.TextBox txtCraneDisc1 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   3120
      TabIndex        =   74
      Top             =   4170
      Width           =   735
   End
   Begin VB.TextBox txtCraneDisc2 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   3840
      TabIndex        =   73
      Top             =   4170
      Width           =   735
   End
   Begin VB.TextBox txtCraneDisc3 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4560
      TabIndex        =   72
      Top             =   4185
      Width           =   735
   End
   Begin VB.TextBox txtBandDisc1 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   3120
      TabIndex        =   71
      Top             =   4440
      Width           =   735
   End
   Begin VB.TextBox txtBandDisc2 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   3840
      TabIndex        =   70
      Top             =   4410
      Width           =   735
   End
   Begin VB.TextBox txtBandDisc3 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4560
      TabIndex        =   69
      Top             =   4410
      Width           =   735
   End
   Begin VB.TextBox txtHaulDisc1 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   3120
      TabIndex        =   68
      Top             =   5250
      Width           =   735
   End
   Begin VB.TextBox txtHaulDisc2 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   3840
      TabIndex        =   67
      Top             =   5250
      Width           =   735
   End
   Begin VB.TextBox txtHaulDisc3 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   4560
      TabIndex        =   66
      Top             =   5250
      Width           =   735
   End
   Begin VB.TextBox txtCtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   64
      Top             =   6060
      Width           =   1455
   End
   Begin VB.TextBox txtItheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   63
      Top             =   6060
      Width           =   1455
   End
   Begin VB.TextBox txtIBtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   61
      Top             =   4410
      Width           =   1455
   End
   Begin VB.TextBox txtCCtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   59
      Top             =   4170
      Width           =   1455
   End
   Begin VB.TextBox txtICtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   58
      Top             =   4170
      Width           =   1455
   End
   Begin VB.TextBox txtCGtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   56
      Top             =   3930
      Width           =   1455
   End
   Begin VB.TextBox txtIGtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   55
      Top             =   3915
      Width           =   1455
   End
   Begin VB.TextBox txtCmargin 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   480
      TabIndex        =   53
      Top             =   7380
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txtImargin 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   720
      TabIndex        =   52
      Top             =   7800
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtIHtheo 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   51
      Top             =   5205
      Width           =   1455
   End
   Begin VB.ComboBox txtIdore 
      Enabled         =   0   'False
      Height          =   315
      ItemData        =   "SPInvDet.frx":0442
      Left            =   5880
      List            =   "SPInvDet.frx":044C
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2400
      Width           =   975
   End
   Begin VB.TextBox txtCdore 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1575
      TabIndex        =   48
      Top             =   2400
      Width           =   975
   End
   Begin VB.TextBox txtCanalysiscode 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      MaxLength       =   10
      TabIndex        =   47
      Top             =   1200
      Width           =   1695
   End
   Begin VB.TextBox txtIanalysiscode 
      Height          =   285
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   2
      Top             =   1200
      Width           =   1695
   End
   Begin VB.TextBox txtCsizeshape 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   45
      Top             =   960
      Width           =   1695
   End
   Begin VB.TextBox txtIsizeshape 
      Height          =   285
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   1
      Top             =   960
      Width           =   1695
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add to Invoice"
      Height          =   615
      Left            =   4800
      TabIndex        =   15
      Top             =   7560
      Width           =   975
   End
   Begin VB.TextBox txtCplot 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1335
      TabIndex        =   40
      Top             =   6705
      Width           =   1455
   End
   Begin VB.TextBox txtClift 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1335
      TabIndex        =   39
      Top             =   6960
      Width           =   1455
   End
   Begin VB.TextBox txtCbuyersref 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1335
      TabIndex        =   38
      Top             =   7185
      Width           =   1455
   End
   Begin VB.TextBox txtIplot 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5415
      TabIndex        =   11
      Top             =   6705
      Width           =   1455
   End
   Begin VB.TextBox txtIlift 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5415
      MaxLength       =   10
      TabIndex        =   12
      Top             =   6945
      Width           =   1455
   End
   Begin VB.TextBox txtIbuyersref 
      Height          =   285
      Left            =   5415
      TabIndex        =   13
      Top             =   7185
      Width           =   1455
   End
   Begin VB.CheckBox chkFulfilled 
      Caption         =   "This Call-Off Line is fulfilled"
      Height          =   495
      Left            =   3135
      TabIndex        =   14
      Top             =   7545
      Value           =   1  'Checked
      Width           =   1455
   End
   Begin VB.TextBox txtCdescription3 
      Height          =   285
      Left            =   1560
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   2040
      Width           =   5295
   End
   Begin VB.TextBox txtCdescription2 
      Height          =   285
      Left            =   1560
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Top             =   1800
      Width           =   5295
   End
   Begin VB.TextBox txtIlinePrice 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   10
      Top             =   3600
      Width           =   1455
   End
   Begin VB.TextBox txtClinePrice 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   37
      Top             =   3600
      Width           =   1455
   End
   Begin VB.TextBox txtIspper 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5415
      TabIndex        =   9
      Top             =   3240
      Width           =   1455
   End
   Begin VB.TextBox txtIspprice 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   5400
      TabIndex        =   8
      Top             =   2985
      Width           =   1455
   End
   Begin VB.TextBox txtIqtypromised 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5400
      TabIndex        =   7
      Top             =   2760
      Width           =   1455
   End
   Begin VB.TextBox txtIproduct 
      Height          =   285
      Left            =   5160
      MaxLength       =   10
      TabIndex        =   0
      Top             =   720
      Width           =   1695
   End
   Begin VB.TextBox txtCspper 
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   35
      Top             =   3240
      Width           =   1455
   End
   Begin VB.TextBox txtCspprice 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   34
      Top             =   3000
      Width           =   1455
   End
   Begin VB.TextBox txtCqtypromised 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   33
      Top             =   2745
      Width           =   1455
   End
   Begin VB.TextBox txtCdescription1 
      Height          =   285
      Left            =   1560
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   1560
      Width           =   5295
   End
   Begin VB.TextBox txtCproduct 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   32
      Top             =   720
      Width           =   1695
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   5895
      TabIndex        =   16
      Top             =   7545
      Width           =   975
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   4680
      TabIndex        =   24
      Top             =   0
      Width           =   855
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2100
      TabIndex        =   23
      Top             =   0
      Width           =   855
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3360
      TabIndex        =   22
      Top             =   0
      Width           =   855
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   615
      TabIndex        =   21
      Top             =   0
      Width           =   915
   End
   Begin VB.Label Label28 
      Caption         =   "Rev"
      Height          =   255
      Left            =   5580
      TabIndex        =   93
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label27 
      Caption         =   "Grand Total"
      Height          =   255
      Left            =   120
      TabIndex        =   91
      Top             =   6060
      Width           =   1455
   End
   Begin VB.Label Label26 
      Caption         =   "Total"
      Height          =   255
      Left            =   120
      TabIndex        =   87
      Top             =   5820
      Width           =   1095
   End
   Begin VB.Label Label25 
      Caption         =   "SALES INVOICE AMOUNT"
      Height          =   255
      Left            =   3360
      TabIndex        =   85
      Top             =   3615
      Width           =   2085
   End
   Begin VB.Label Label24 
      Caption         =   "Qty Delivered"
      Height          =   240
      Left            =   4065
      TabIndex        =   84
      Top             =   2790
      Width           =   1230
   End
   Begin VB.Label Label23 
      Caption         =   "Per"
      Height          =   255
      Left            =   120
      TabIndex        =   79
      Top             =   5550
      Width           =   1215
   End
   Begin VB.Label Label22 
      Caption         =   "Per"
      Height          =   255
      Left            =   120
      TabIndex        =   78
      Top             =   4650
      Width           =   1215
   End
   Begin VB.Label Label21 
      Caption         =   "Total"
      Height          =   255
      Left            =   120
      TabIndex        =   65
      Top             =   4980
      Width           =   1095
   End
   Begin VB.Label Label20 
      Caption         =   "BP Banding"
      Height          =   255
      Left            =   120
      TabIndex        =   62
      Top             =   4410
      Width           =   1335
   End
   Begin VB.Label Label19 
      Caption         =   "BP Crane"
      Height          =   255
      Left            =   120
      TabIndex        =   60
      Top             =   4170
      Width           =   1335
   End
   Begin VB.Label Label18 
      Caption         =   "BP Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   57
      Top             =   3960
      Width           =   1335
   End
   Begin VB.Label Label17 
      Caption         =   "Margin %"
      Height          =   255
      Left            =   120
      TabIndex        =   54
      Top             =   7740
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label Label16 
      Caption         =   "BP Haulage"
      Height          =   255
      Left            =   120
      TabIndex        =   50
      Top             =   5310
      Width           =   1095
   End
   Begin VB.Label Label15 
      Caption         =   "D or E"
      Height          =   255
      Left            =   120
      TabIndex        =   49
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "Analysis Code"
      Height          =   255
      Left            =   120
      TabIndex        =   46
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Size / Shape"
      Height          =   255
      Left            =   120
      TabIndex        =   44
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label lblPlot 
      Caption         =   "Plot"
      Height          =   255
      Left            =   135
      TabIndex        =   43
      Top             =   6735
      Width           =   1215
   End
   Begin VB.Label lblLift 
      Caption         =   "Lift/Stage"
      Height          =   255
      Left            =   135
      TabIndex        =   42
      Top             =   6975
      Width           =   1215
   End
   Begin VB.Label lblBuyersref 
      Caption         =   "Buyer's Ref"
      Height          =   255
      Left            =   135
      TabIndex        =   41
      Top             =   7215
      Width           =   1215
   End
   Begin VB.Line linPlot 
      X1              =   120
      X2              =   6840
      Y1              =   6540
      Y2              =   6540
   End
   Begin VB.Label Label13 
      Caption         =   "Line SP"
      Height          =   255
      Left            =   120
      TabIndex        =   36
      Top             =   3600
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "SP Per"
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "SP Price"
      Height          =   255
      Left            =   120
      TabIndex        =   30
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Requested"
      Height          =   255
      Left            =   150
      TabIndex        =   29
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   120
      TabIndex        =   28
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Product Code"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label6 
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
      Left            =   5400
      TabIndex        =   26
      Top             =   480
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "Call Off"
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
      Left            =   1560
      TabIndex        =   25
      Top             =   480
      Width           =   855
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
      Left            =   1560
      TabIndex        =   20
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   4260
      TabIndex        =   19
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   3000
      TabIndex        =   18
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   0
      Width           =   855
   End
End
Attribute VB_Name = "SPInvDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim curUnitGoodsAfterDiscounts As Currency
Dim curUnitCraneAfterDiscounts As Currency
Dim curUnitBandAfterDiscounts As Currency
Dim curUnitHaulAfterDiscounts As Currency
Private Sub Command1_Click()
Unload SPInvDet
End Sub

Private Sub btnAdd_Click()
Dim Is_OK As Boolean
SPIsModified = True

If verify_string(Trim(txtCdescription1), Me.Caption) = False Then
    txtCdescription1.SetFocus
    Is_OK = False
    Exit Sub
End If
If verify_string(Trim(txtCdescription2), Me.Caption) = False Then
    txtCdescription2.SetFocus
    Is_OK = False
    Exit Sub
End If
If verify_string(Trim(txtCdescription3), Me.Caption) = False Then
    txtCdescription3.SetFocus
    Is_OK = False
    Exit Sub
End If
If Not IsNumeric(txtIqtypromised) Then
    MsgBox "Please enter a valid Delivery Qty", vbOKOnly, "Required Data"
    txtIqtypromised.SetFocus
    Exit Sub
End If

' 13/6/07 Invoice 4292004 had a negative qty
If CCur(txtIqtypromised) < 0 Then
    MsgBox "Negativ Qty not allowed", vbOKOnly, "Qty Delivered"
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

SaveInvoiceLine

End Sub

Private Sub btncancel_Click()
Unload SPInvDet

End Sub

Private Sub cmdRaiseQuery_Click()
On Error GoTo CheckError

Dim rsSalespersonSearch As ADODB.Recordset
Dim rsTwinSearch As ADODB.Recordset
Dim rsSupplierSearch As ADODB.Recordset

Dim wrkSalesperson As String
Dim wrkCustomer As String
Dim wrkSupplier As String
Dim WhichListIndex As Long

frmQueries.txtOrder = Trim(txtOrder)
frmQueries.txtLine = Trim(txtLine)
frmQueries.txtRev = Trim(txtRev)

If txtOrder <> "" Then
wrkSalesperson = SalespersonFromOrder(txtOrder)
wrkSupplier = SupplierFromOrder(txtOrder)
Else
    wrkSalesperson = ""
    wrkSupplier = ""
End If
DoEvents

'SALESPERSON
Set rsSalespersonSearch = New ADODB.Recordset
Set rsSalespersonSearch.ActiveConnection = TMBConnection
qsql = "SELECT SLPRSNID, ADDRESS3, VENDORID FROM RM00301"
qsql = qsql & " WHERE SLPRSNID = '" & wrkSalesperson & "'"
rsSalespersonSearch.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

frmQueries.cboSalesperson.ListIndex = -1
For WhichListIndex = 0 To frmQueries.cboSalesperson.ListCount - 1
    If Right(frmQueries.cboSalesperson.List(WhichListIndex), 3) = wrkSalesperson Then
    frmQueries.cboSalesperson.ListIndex = WhichListIndex
    Exit For
    End If
Next WhichListIndex
'frmQueries.cboSalesperson = Trim(llun(rsOrderSearch!Salesperson1))

If frmQueries.cboSalesperson.ListIndex < 0 Then
frmQueries.cboSalesperson.AddItem Trim(llun(rsSalespersonSearch!ADDRESS3)) & " - " & Trim(llun(rsSalespersonSearch!SLPRSNID))
frmQueries.cboSalesperson = Trim(llun(rsSalespersonSearch!ADDRESS3)) & " - " & Trim(llun(rsSalespersonSearch!SLPRSNID))
DoEvents
End If


'ADMINISTRATOR
'Set rsTwinSearch = New ADODB.Recordset
'Set rsTwinSearch.ActiveConnection = TMBConnection
'If Left(txtOrder, 2) = "CL" Then
'    qsql = "SELECT SLPRSNID, ADDRESS3, EMPLOYID AS VENDORID FROM RM00301"
'Else
'    qsql = "SELECT SLPRSNID, ADDRESS3, VENDORID FROM RM00301"
'End If
'qsql = qsql & " WHERE SLPRSNID = '" & wrkSalesperson & "'" 'Trim(llun(rsSalespersonSearch!vendorID)) & "'"
'rsTwinSearch.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
'DoEvents

Set rsTwinSearch = New ADODB.Recordset
Set rsTwinSearch.ActiveConnection = TMBInvConnection
qsql = "SELECT AdminTwin FROM sop_header"
qsql = qsql & " WHERE orderno = '" & txtOrder & "'"
rsTwinSearch.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

frmQueries.cboAdmin.ListIndex = -1
For WhichListIndex = 0 To frmQueries.cboAdmin.ListCount - 1
    If Right(frmQueries.cboAdmin.List(WhichListIndex), 3) = Trim(llun(rsTwinSearch!AdminTwin)) Then
    frmQueries.cboAdmin.ListIndex = WhichListIndex
    Exit For
    End If
Next WhichListIndex

If frmQueries.cboAdmin.ListIndex < 0 Then
frmQueries.cboAdmin.AddItem Trim(llun(rsTwinSearch!ADDRESS3)) & " - " & Trim(llun(rsTwinSearch!SLPRSNID))
frmQueries.cboAdmin = Trim(llun(rsTwinSearch!ADDRESS3)) & " - " & Trim(llun(rsTwinSearch!SLPRSNID))
DoEvents
End If
''SALESPERSON
'If txtOrder <> "" Then
'wrkSalesperson = SalespersonFromOrder(txtOrder)
'frmQueries.cboSalesperson = wrkSalesperson
'Else
'    frmQueries.cboSalesperson.ListIndex = -1
'End If
'DoEvents
'
''ADMINISTRATOR
'If wrkSalesperson <> "" Then
'Set rsTwinSearch = New ADODB.Recordset
'Set rsTwinSearch.ActiveConnection = TMBConnection
'qsql = "SELECT VENDORID FROM RM00301"
'qsql = qsql & " WHERE SLPRSNID = '" & wrkSalesperson & "'"
'rsTwinSearch.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
'DoEvents
'
'frmQueries.cboAdmin.ListIndex = -1
'    For WhichListIndex = 0 To frmQueries.cboAdmin.ListCount - 1
'        If Right(frmQueries.cboAdmin.List(WhichListIndex), 3) = Trim(llun(rsTwinSearch!vendorID)) Then
'        frmQueries.cboAdmin.ListIndex = WhichListIndex
'        Exit For
'        End If
'    Next WhichListIndex
'End If

frmQueries.txtCallOff = Trim(txtCallOff)
frmQueries.txtSuffix = Trim(txtSuffix)
DoEvents

frmQueries.txtAdvice = Trim(QueryAdvice)
frmQueries.dtpDelDate.value = Trim(QueryDelDate)
frmQueries.dtpInvDate.value = Trim(QueryInvDate)
frmQueries.dtpRecDate.value = Format(Now, "DD/MM/YYYY")
DoEvents

'CUSTOMER
If txtOrder <> "" Then
wrkCustomer = CustomerFromOrder(txtOrder)
frmQueries.txtCustomer = wrkCustomer
Else
    frmQueries.txtCustomer = ""
End If
DoEvents

'SUPPLIER
If wrkSupplier <> "" Then
    frmQueries.cboSupplier.ListIndex = -1
    For WhichListIndex = 0 To frmQueries.cboSupplier.ListCount - 1
        'debug.print Right(frmQueries.cboSupplier.List(WhichListIndex), 10)
        If Right(frmQueries.cboSupplier.List(WhichListIndex), 10) = wrkSupplier Then
        frmQueries.cboSupplier.ListIndex = WhichListIndex
        Exit For
        End If
    Next WhichListIndex
Else
    frmQueries.cboSupplier.ListIndex = -1
End If
DoEvents

If frmQueries.cboSupplier.ListIndex = -1 Then
frmQueries.cboSupplier.AddItem wrkSupplier
frmQueries.cboSupplier.ListIndex = frmQueries.cboSupplier.ListCount - 1
frmQueries.cboSupplier.Enabled = True
MsgBox "RESELECT SUPPLIER NOW!"
End If
DoEvents
'wrkSupplier = SupplierFromOrder(txtOrder)
'frmQueries.txtSupplier = wrkSupplier

frmQueries.txtQueryNo = "NEW"
frmQueries.txtBranch = gstrBranchNumber
DoEvents

frmQueries.Show vbModal

Exit Sub

CheckError:

If Err = 383 Then
Err.Clear
frmQueries.cboSalesperson.AddItem wrkSalesperson
frmQueries.cboSalesperson = wrkSalesperson
Resume Next
Else
    MsgBox Err & " - " & Err.Description
End If

End Sub

Private Sub Form_Activate()
txtIqtypromised.SetFocus
End Sub

Private Sub Form_Load()

Dim BPTheo As Currency, curGoodsAfterDiscounts As Currency, curHaulAfterDiscounts As Currency, curCraneAfterDiscounts As Currency, curBandAfterDiscounts As Currency
Dim level1 As Currency, level2 As Currency, level3 As Currency
Dim curGoodsBeforeDiscounts As Currency, curCraneBeforeDiscounts As Currency, curBandBeforeDiscounts As Currency, curHaulBeforeDiscounts As Currency
Dim GoodsBP As Currency
Dim CraneBP As Currency
Dim BandBP As Currency
Dim HaulBP As Currency

Label11 = Label11 & " (" & SPInvMain.txtSPCurr & ")"
Label13 = Label13 & " (" & SPInvMain.txtSPCurr & ")"
'Label18 = Label18 & " (" & SPInvMain.txtBPCurr & ")"
'Label19 = Label19 & " (" & SPInvMain.txtBPCurr & ")"
'Label20 = Label20 & " (" & SPInvMain.txtBPCurr & ")"
'Label21 = Label21 & " (" & SPInvMain.txtBPCurr & ")"
'Label27 = Label27 & " (" & SPInvMain.txtBPCurr & ")"
Label18 = Label18 & " (GBP)"
Label18 = Label18 & " (GBP)"
Label18 = Label18 & " (GBP)"
Label18 = Label18 & " (GBP)"
Label18 = Label18 & " (GBP)"

GoodsBP = 0
CraneBP = 0
BandBP = 0
HaulBP = 0

ScreenReady = False

If Plot_Data_Reqd = False Then
    lblPlot.Visible = False
    lblLift.Visible = False
    lblBuyersref.Visible = False
    txtCplot.Visible = False
    txtClift.Visible = False
    txtCbuyersref.Visible = False
    txtIplot.Visible = False
    txtIlift.Visible = False
    txtIbuyersref.Visible = False
    linPlot.Visible = False
    btnAdd.Top = 6720
    btnCancel.Top = 6720
    cmdRaiseQuery.Top = 6720
    chkFulfilled.Top = 6720
    SPInvDet.Height = 7815
End If

txtOrder = rsSopRevision!Orderno
txtLine = rsSopRevision!Line
txtCallOff = Trim(Str(rsCoffLine!coff_no))
txtSuffix = rsCoffLine!COFF_Suffix
txtRev = rsSopRevision!Rev

txtCproduct = IIf(IsNull(rsSopRevision!prodcode), "", Trim(rsSopRevision!prodcode))
txtCsizeshape = Trim(rsSopRevision!sizeshape)
txtCanalysiscode = Trim(rsSopRevision!analysiscode)
txtCdescription1 = IIf(IsNull(rsSopRevision!description1), ".", rsSopRevision!description1)
txtCdescription2 = IIf(IsNull(rsSopRevision!description2), ".", rsSopRevision!description2)
txtCdescription3 = IIf(IsNull(rsSopRevision!description3), ".", rsSopRevision!description3)
txtCdore = rsSopRevision!D_OR_E
txtCqtypromised = Format(rsCoffLine!qty_current, "########0.000")
Select Case gstrCompanyID
Case "TMB"
    Select Case SPInvMain.txtSPCurr
    Case "GBP"
        txtCspprice = Format(rsSopRevision!SPGBP, "########0.00##")
    Case "EUR"
        txtCspprice = Format(rsSopRevision!SPEUR, "########0.00##")
    Case Else
        MsgBox "CALL IT! No currency available"
    End Select
Case "TMD"
  txtCspprice = Format(rsSopRevision!SPGBP, "########0.000")
End Select
txtCspper = rsSopRevision!SPPer
txtClinePrice = Format(price(txtCqtypromised, txtCspprice, txtCspper), "########0.00")
txtCplot = IIf(IsNull(rsCoffLine!Plot), "", rsCoffLine!Plot)
txtClift = IIf(IsNull(rsCoffLine!Stage), "", rsCoffLine!Stage)
txtCbuyersref = IIf(IsNull(rsSopHeadeR!buyers_order), "", rsSopHeadeR!buyers_order)

txtIproduct = txtCproduct
txtIsizeshape = txtCsizeshape
txtIanalysiscode = txtCanalysiscode
txtIdore = txtCdore
txtIqtypromised = txtCqtypromised

' mod 6/7/07 to stop qty being changed for a yard sale
txtIqtypromised.Locked = False
If IsYard(rsSopHeadeR!Supplier, rsSopHeadeR!works) Then txtIqtypromised.Locked = True

txtIspprice = txtCspprice
txtIspper = txtCspper
txtIlinePrice = txtClinePrice
txtIplot = txtCplot
txtIlift = txtClift
txtIbuyersref = txtCbuyersref

'Work out theoretical BP
' 28/6/07 2dp changed to 4dp extensivley for single brick prices from Edinburgh yard

Select Case SPInvMain.txtBPCurr
Case "GBP"
    GoodsBP = rsSopRevision!GoodsGBP
    CraneBP = rsSopRevision!CraneGBP
    BandBP = rsSopRevision!BandGBP
Case "EUR"
    GoodsBP = rsSopRevision!GoodsEUR
    CraneBP = rsSopRevision!CraneEUR
    BandBP = rsSopRevision!BandEUR
End Select

Select Case SPInvMain.txtHaulCurr
Case "GBP"
    HaulBP = rsSopRevision!HaulGBP
Case "EUR"
    HaulBP = rsSopRevision!HaulEUR
End Select

'CHANGED TO 2 DECIMAL PLACES BY SEY ON 02/02/2015 AS THE ROUNDING AGAINST THE ORDER WAS GIVING OVERCHARGE ISSUES (18.04.36)
'gcurWork = Format(rsSopRevision!GoodsGBP, "#,##0.00")

gcurWork = Format(GoodsBP, "#,##0.0000")
level1 = gcurWork - (gcurWork * (rsSopRevision!goodsdisc1 / 100))
level2 = level1 - (level1 * (rsSopRevision!goodsdisc2 / 100))
level3 = level2 - (level2 * (rsSopRevision!goodsdisc3 / 100))
'curUnitGoodsAfterDiscounts = Format(level3, "#########0.00")
curUnitGoodsAfterDiscounts = Format(level3, "#########0.0000")

level1 = CraneBP - (CraneBP * (rsSopRevision!cranedisc1 / 100))
level2 = level1 - (level1 * (rsSopRevision!cranedisc2 / 100))
level3 = level2 - (level2 * (rsSopRevision!cranedisc3 / 100))
'curUnitCraneAfterDiscounts = Format(level3, "#########0.00")
curUnitCraneAfterDiscounts = Format(level3, "#########0.0000")

level1 = BandBP - (BandBP * (rsSopRevision!banddisc1 / 100))
level2 = level1 - (level1 * (rsSopRevision!banddisc2 / 100))
level3 = level2 - (level2 * (rsSopRevision!banddisc3 / 100))
'curUnitBandAfterDiscounts = Format(level3, "#########0.00")
curUnitBandAfterDiscounts = Format(level3, "#########0.0000")

level1 = HaulBP - (HaulBP * (rsSopRevision!hauldisc1 / 100))
level2 = level1 - (level1 * (rsSopRevision!hauldisc2 / 100))
level3 = level2 - (level2 * (rsSopRevision!hauldisc3 / 100))
'curUnitHaulAfterDiscounts = Format(level3, "#########0.00")
curUnitHaulAfterDiscounts = Format(level3, "#########0.0000")

' now calculate extended values to 2dp

' next 4 variables are Bp before discount
curGoodsBeforeDiscounts = Format(price(CCur(txtCqtypromised), CCur(GoodsBP), rsSopRevision!BPper), "#########0.00")
curCraneBeforeDiscounts = Format(price(CCur(txtCqtypromised), CCur(CraneBP), rsSopRevision!BPper), "#########0.00")
curBandBeforeDiscounts = Format(price(CCur(txtCqtypromised), CCur(BandBP), rsSopRevision!BPper), "#########0.00")
curHaulBeforeDiscounts = Format(price(CCur(txtCqtypromised), CCur(HaulBP), rsSopRevision!HaulPer), "########0.00")

' next 4 values are after all bp discounts deducted
curGoodsAfterDiscounts = Format(price(CCur(txtCqtypromised), CCur(curUnitGoodsAfterDiscounts), rsSopRevision!BPper), "#########0.00")
curCraneAfterDiscounts = Format(price(CCur(txtCqtypromised), CCur(curUnitCraneAfterDiscounts), rsSopRevision!BPper), "#########0.00")
curBandAfterDiscounts = Format(price(CCur(txtCqtypromised), CCur(curUnitBandAfterDiscounts), rsSopRevision!BPper), "#########0.00")
curHaulAfterDiscounts = Format(price(CCur(txtCqtypromised), CCur(curUnitHaulAfterDiscounts), rsSopRevision!HaulPer), "########0.00")

' left hand side of screen shows bps before any discounts
txtCGtheo = Format(GoodsBP, "########0.00##")     ' unit call-off goods theoretical
txtCCtheo = Format(CraneBP, "########0.00##")     ' unit call-off crane theoretical
txtCBtheo = Format(BandBP, "########0.00##")      ' unit call-off banding theoretical
txtBPper = rsSopRevision!BPper
txtCGTotTheo = Format(curGoodsBeforeDiscounts + curCraneBeforeDiscounts + curBandBeforeDiscounts, "#########0.00") ' extended call-off theoretical goods + crane + banding excluding haulage
If SPInvMain.txtBPCurr <> "GBP" Then
    txtCGtheo = Format(txtCGtheo / SPInvMain.txtBPCurrRate, "########0.00##")    ' unit call-off goods theoretical
    txtCCtheo = Format(txtCCtheo / SPInvMain.txtBPCurrRate, "########0.00##")     ' unit call-off crane theoretical
    txtCBtheo = Format(txtCBtheo / SPInvMain.txtBPCurrRate, "########0.00##")
    txtCGTotTheo = Format(txtCGTotTheo / SPInvMain.txtBPCurrRate, "########0.00")
End If
txtCHtheo = Format(HaulBP, "########0.00##")      ' unit call-off haulage theoretical
txthaulper = rsSopRevision!HaulPer
txtCHTotTheo = Format(curHaulBeforeDiscounts, "#########0.00")   ' extended call-off theoretical haulage
If SPInvMain.txtHaulCurr <> "GBP" Then
    txtCHtheo = Format(txtCHtheo / SPInvMain.txtBPCurrRate, "########0.00##")
    txtCHTotTheo = Format(txtCHTotTheo / SPInvMain.txtBPCurrRate, "########0.00")
End If
txtCTheo = Format(CCur(txtCGTotTheo) + CCur(txtCHTotTheo), "#########0.00")

' show discount matrix in middle of screen
txtGoodsDisc1 = Format(rsSopRevision!goodsdisc1, "######0.00")
txtGoodsDisc2 = Format(rsSopRevision!goodsdisc2, "######0.00")
txtGoodsDisc3 = Format(rsSopRevision!goodsdisc3, "######0.00")
txtHaulDisc1 = Format(rsSopRevision!hauldisc1, "######0.00")
txtHaulDisc2 = Format(rsSopRevision!hauldisc2, "######0.00")
txtHaulDisc3 = Format(rsSopRevision!hauldisc3, "######0.00")
txtBandDisc1 = Format(rsSopRevision!banddisc1, "######0.00")
txtBandDisc2 = Format(rsSopRevision!banddisc2, "######0.00")
txtBandDisc3 = Format(rsSopRevision!banddisc3, "######0.00")
txtCraneDisc1 = Format(rsSopRevision!cranedisc1, "######0.00")
txtCraneDisc2 = Format(rsSopRevision!cranedisc2, "######0.00")
txtCraneDisc3 = Format(rsSopRevision!cranedisc3, "######0.00")


' Right hand side of screen shows discounted bps for invoice.

'CHANGED TO 2 DECIMAL PLACES BY SEY ON 02/02/2015 AS THE ROUNDING AGAINST THE ORDER WAS GIVING OVERCHARGE ISSUES (18.04.36)

If SPInvMain.txtBPCurr <> "GBP" Then
    txtIGtheo = Format(curUnitGoodsAfterDiscounts / SPInvMain.txtBPCurrRate, "########0.00##")                 ' unit invoice goods theoretical
    txtICtheo = Format(curUnitCraneAfterDiscounts / SPInvMain.txtBPCurrRate, "########0.00##")                 ' unit invoice crane theoretical
    txtIBtheo = Format(curUnitBandAfterDiscounts / SPInvMain.txtBPCurrRate, "########0.00##")               ' unit invoice banding theoretical
    txtIGTotTheo = Format((curGoodsAfterDiscounts + curCraneAfterDiscounts + curBandAfterDiscounts) / SPInvMain.txtBPCurrRate, "#########0.00")      ' extended invoice theoretical goods + crane + banding excluding haulage
Else
    txtIGtheo = Format(curUnitGoodsAfterDiscounts, "########0.00")                 ' unit invoice goods theoretical
    txtICtheo = Format(curUnitCraneAfterDiscounts, "########0.00##")                 ' unit invoice crane theoretical
    txtIBtheo = Format(curUnitBandAfterDiscounts, "########0.00##")               ' unit invoice banding theoretical
    txtIGTotTheo = Format(curGoodsAfterDiscounts + curCraneAfterDiscounts + curBandAfterDiscounts, "#########0.00")       ' extended invoice theoretical goods + crane + banding excluding haulage
End If

If SPInvMain.txtHaulCurr <> "GBP" Then
    txtIHtheo = Format(curUnitHaulAfterDiscounts / SPInvMain.txtBPCurrRate, "########0.00##")              ' unit invoice haulage theoretical
    txtIHTotTheo = Format(curHaulAfterDiscounts / SPInvMain.txtBPCurrRate, "#########0.00")
Else
    txtIHtheo = Format(curUnitHaulAfterDiscounts, "########0.00##")               ' unit invoice haulage theoretical
    txtIHTotTheo = Format(curHaulAfterDiscounts, "#########0.00")
End If

txtITheo = Format(CCur(txtIGTotTheo) + CCur(txtIHTotTheo), "#########0.0000")

If CCur(txtClinePrice) = 0 Then
    txtCmargin = Format(0, "######0.00")
Else
    txtCmargin = Format((CCur(txtClinePrice) - CCur(txtCTheo)) / CCur(txtClinePrice) * 100, "#######0.00")
End If

If CCur(txtIlinePrice) = 0 Then
    txtImargin = Format(0, "######0.00")
Else
    txtImargin = Format((CCur(txtIlinePrice) - CCur(txtITheo)) / CCur(txtIlinePrice) * 100, "#######0.00")
End If

'If DBUser = "SEJ" Or DBUser = "EJP" Or DBUser = "LXM" Then
cmdRaiseQuery.Visible = True
'Else
'    cmdRaiseQuery.Visible = False
'End If
DoEvents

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

Dim BPTheo As Currency, gval As Currency, hval As Currency, cval As Currency, bval As Currency
Dim level1 As Currency, level2 As Currency, level3 As Currency
Dim GoodsBP As Currency
Dim CraneBP As Currency
Dim BandBP As Currency
Dim HaulBP As Currency

GoodsBP = 0
CraneBP = 0
BandBP = 0
HaulBP = 0

Select Case SPInvMain.txtBPCurr
Case "GBP"
    GoodsBP = rsSopRevision!GoodsGBP
    CraneBP = rsSopRevision!CraneGBP
    BandBP = rsSopRevision!BandGBP
Case "EUR"
    GoodsBP = rsSopRevision!GoodsEUR
    CraneBP = rsSopRevision!CraneEUR
    BandBP = rsSopRevision!BandEUR
End Select

Select Case SPInvMain.txtHaulCurr
Case "GBP"
    HaulBP = rsSopRevision!HaulGBP
Case "EUR"
    HaulBP = rsSopRevision!HaulEUR
End Select

If ScreenReady = True Then
    txtIlinePrice = Format(price(txtIqtypromised, txtIspprice, txtIspper), "########0.00")
'    'Work out theoretical BP
'    level1 = rsSopRevision!goodsgbp - (rsSopRevision!goodsgbp * (rsSopRevision!goodsdisc1 / 100))
Dim tempGoods As Currency
    tempGoods = Format(GoodsBP, "#,##0.0000")
    'level1 = rsSopRevision!goodsgbp - (rsSopRevision!goodsgbp * (rsSopRevision!goodsdisc1 / 100))
    level1 = tempGoods - (tempGoods * (rsSopRevision!goodsdisc1 / 100))
    level2 = level1 - (level1 * (rsSopRevision!goodsdisc2 / 100))
    level3 = level2 - (level2 * (rsSopRevision!goodsdisc3 / 100))
    curUnitGoodsAfterDiscounts = Format(level3, "#########0.0000")
    level1 = CraneBP - (CraneBP * (rsSopRevision!cranedisc1 / 100))
    level2 = level1 - (level1 * (rsSopRevision!cranedisc2 / 100))
    level3 = level2 - (level2 * (rsSopRevision!cranedisc3 / 100))
    curUnitCraneAfterDiscounts = Format(level3, "#########0.0000")
    level1 = BandBP - (BandBP * (rsSopRevision!banddisc1 / 100))
    level2 = level1 - (level1 * (rsSopRevision!banddisc2 / 100))
    level3 = level2 - (level2 * (rsSopRevision!banddisc3 / 100))
    curUnitBandAfterDiscounts = Format(level3, "#########0.0000")
    level1 = HaulBP - (HaulBP * (rsSopRevision!hauldisc1 / 100))
    level2 = level1 - (level1 * (rsSopRevision!hauldisc2 / 100))
    level3 = level2 - (level2 * (rsSopRevision!hauldisc3 / 100))
    curUnitHaulAfterDiscounts = Format(level3, "#########0.0000")
    gval = Format(price(CCur(txtIqtypromised), CCur(curUnitGoodsAfterDiscounts), rsSopRevision!BPper), "#0.00")
    cval = Format(price(CCur(txtIqtypromised), CCur(curUnitCraneAfterDiscounts), rsSopRevision!BPper), "#0.00")
    bval = Format(price(CCur(txtIqtypromised), CCur(curUnitBandAfterDiscounts), rsSopRevision!BPper), "#0.00")
    hval = Format(price(CCur(txtIqtypromised), CCur(curUnitHaulAfterDiscounts), rsSopRevision!HaulPer), "#0.00")

    If SPInvMain.txtBPCurr <> "GBP" Then
        txtIGtheo = Format(curUnitGoodsAfterDiscounts / SPInvMain.txtBPCurrRate, "########0.00##")                  ' unit invoice goods theoretical
        txtICtheo = Format(curUnitCraneAfterDiscounts / SPInvMain.txtBPCurrRate, "########0.00##")                 ' unit invoice crane theoretical
        txtIBtheo = Format(curUnitBandAfterDiscounts / SPInvMain.txtBPCurrRate, "########0.00##")               ' unit invoice banding theoretical
        txtIGTotTheo = Format((gval + cval + bval) / SPInvMain.txtBPCurrRate, "#########0.00")      ' extended invoice theoretical goods + crane + banding excluding haulage
    Else
        txtIGtheo = Format(curUnitGoodsAfterDiscounts, "########0.00##")                 ' unit invoice goods theoretical
        txtICtheo = Format(curUnitCraneAfterDiscounts, "########0.00##")                 ' unit invoice crane theoretical
        txtIBtheo = Format(curUnitBandAfterDiscounts, "########0.00##")               ' unit invoice banding theoretical
        txtIGTotTheo = Format(gval + cval + bval, "#########0.00")       ' extended invoice theoretical goods + crane + banding excluding haulage
    End If

    If SPInvMain.txtHaulCurr <> "GBP" Then
        txtIHtheo = Format(curUnitHaulAfterDiscounts / SPInvMain.txtBPCurrRate, "########0.00##")              ' unit invoice haulage theoretical
        txtIHTotTheo = Format(hval / SPInvMain.txtBPCurrRate, "#########0.00")
    Else
        txtIHtheo = Format(curUnitHaulAfterDiscounts, "########0.00##")               ' unit invoice haulage theoretical
        txtIHTotTheo = Format(hval, "#########0.00")
    End If
    
    txtITheo = Format(CCur(txtIGTotTheo) + CCur(txtIHTotTheo), "#########0.0000")

'    txtIGTotTheo = Format(gval + cval + bval, "#########0.00")
'    txtIHTotTheo = Format(hval, "#########0.00")
'    ' Right hand side of screen. 28/6/07 2dp changed to 4dp for single brick prices from Edinburgh yard
'    txtIGtheo = Format(curUnitGoodsAfterDiscounts, "########0.0000")
'    txtICtheo = Format(curUnitCraneAfterDiscounts, "########0.0000")
'    txtIBtheo = Format(curUnitBandAfterDiscounts, "########0.0000")
'    txtIHtheo = Format(curUnitHaulAfterDiscounts, "########0.0000")
'    txtITheo = Format(gval + hval + bval + cval, "#########0.0000")
    
    If CCur(txtIlinePrice) = 0 Then
        txtImargin = Format(0, "######0.00")
    Else
        txtImargin = Format((CCur(txtIlinePrice) - CCur(txtITheo)) / CCur(txtIlinePrice) * 100, "#######0.00")
    End If
End If

End Sub

Sub SaveInvoiceLine()
Dim work_SPGBP As Double ' matches price function
Dim work_SPEUR As Double
Dim SPLineTotGBP As Currency
Dim SPLineTotEUR As Currency
Dim curBPTheoLineValGBP As Currency
Dim curLineGoodsTotal As Currency
Dim curLineHaulTotal As Currency
Dim curLineAgentsTotal As Currency
Dim curLineLicenceTotal As Currency
Dim level1 As Currency, level2 As Currency, level3 As Currency
Dim rev_DorE As String, Order_Haulier As String
Dim BPGLineval As Currency, BPCLineval As Currency, BPBLineval As Currency, BPHLineval As Currency
Dim GoodsBP As Currency
Dim CraneBP As Currency
Dim BandBP As Currency
Dim HaulBP As Currency


rev_DorE = rsSopRevision!D_OR_E
Order_Haulier = Trim(rsSopHeadeR!Haulier)

SPSeqno = SPSeqno + 1

work_SPGBP = 0
work_SPEUR = 0
SPLineTotGBP = 0
SPLineTotEUR = 0

GoodsBP = 0
CraneBP = 0
BandBP = 0
HaulBP = 0

'Work out theoretical BPs expected to be used later for the pending table sidetpend
' these use the invoiced qty rather than the call-off qty

Select Case SPInvMain.txtBPCurr
Case "GBP"
    GoodsBP = rsSopRevision!GoodsGBP
    CraneBP = rsSopRevision!CraneGBP
    BandBP = rsSopRevision!BandGBP
Case "EUR"
    GoodsBP = rsSopRevision!GoodsEUR
    CraneBP = rsSopRevision!CraneEUR
    BandBP = rsSopRevision!BandEUR
End Select

Select Case SPInvMain.txtHaulCurr
Case "GBP"
    HaulBP = rsSopRevision!HaulGBP
Case "EUR"
    HaulBP = rsSopRevision!HaulEUR
End Select

'CHANGED TO 2 DECIMAL PLACES BY SEY ON 02/02/2015 AS THE ROUNDING AGAINST THE ORDER WAS GIVING OVERCHARGE ISSUES (18.04.36)

curUnitGoodsAfterDiscounts = Format(netBPafterDiscounts(GoodsBP, rsSopRevision!goodsdisc1, rsSopRevision!goodsdisc2, rsSopRevision!goodsdisc3), "#########0.0000")
'BPGLineval = Format(price(CCur(txtIqtypromised), CCur(curUnitGoodsAfterDiscounts), rsSopRevision!BPper), "#########0.00")
BPGLineval = Format(price(CCur(txtIqtypromised), CCur(curUnitGoodsAfterDiscounts), rsSopRevision!BPper), "#########0.00##")

curUnitCraneAfterDiscounts = Format(netBPafterDiscounts(CraneBP, rsSopRevision!cranedisc1, rsSopRevision!cranedisc2, rsSopRevision!cranedisc3), "#########0.0000")
'BPCLineval = Format(price(CCur(txtIqtypromised), CCur(curUnitCraneAfterDiscounts), rsSopRevision!BPper), "#########0.00")
BPCLineval = Format(price(CCur(txtIqtypromised), CCur(curUnitCraneAfterDiscounts), rsSopRevision!BPper), "#########0.00##")

curUnitBandAfterDiscounts = Format(netBPafterDiscounts(BandBP, rsSopRevision!banddisc1, rsSopRevision!banddisc2, rsSopRevision!banddisc3), "#########0.0000")
'BPBLineval = Format(price(CCur(txtIqtypromised), CCur(curUnitBandAfterDiscounts), rsSopRevision!BPper), "#########0.00")
BPBLineval = Format(price(CCur(txtIqtypromised), CCur(curUnitBandAfterDiscounts), rsSopRevision!BPper), "#########0.00##")

curUnitHaulAfterDiscounts = Format(netBPafterDiscounts(HaulBP, rsSopRevision!hauldisc1, rsSopRevision!hauldisc2, rsSopRevision!hauldisc3), "#########0.0000")
'BPHLineval = Format(price(CCur(txtIqtypromised), CCur(curUnitHaulAfterDiscounts), rsSopRevision!HaulPer), "#########0.00")
BPHLineval = Format(price(CCur(txtIqtypromised), CCur(curUnitHaulAfterDiscounts), rsSopRevision!HaulPer), "#########0.00##")

curLineGoodsTotal = Format(price(CCur(txtIqtypromised), CCur(curUnitGoodsAfterDiscounts) + CCur(curUnitCraneAfterDiscounts) + CCur(curUnitBandAfterDiscounts), rsSopRevision!BPper), "#########0.00##")
'curLineHaulTotal = Format(price(CCur(txtIqtypromised), CCur(curUnitHaulAfterDiscounts), rsSopRevision!HaulPer), "########0.00")
curLineHaulTotal = Format(price(CCur(txtIqtypromised), CCur(curUnitHaulAfterDiscounts), rsSopRevision!HaulPer), "########0.00##")

' *1003* calculate line Agents Fee and Licence Fee here and add into curBPTheoLineValGBP
' Convert the haulage & goods theo bp into GBP if required
If SPInvMain.txtHaulCurr <> "GBP" Then
    curLineHaulTotal = Format(curLineHaulTotal / SPInvMain.txtBPCurrRate, "########0.00")
End If

If SPInvMain.txtBPCurr <> "GBP" Then
    curLineGoodsTotal = Format(curLineGoodsTotal / SPInvMain.txtBPCurrRate, "########0.00")
End If

curBPTheoLineValGBP = Format(curLineGoodsTotal + curLineHaulTotal, "########0.00")

' TEST the next lines dont appear to do anything
'If txtIdore = "D" Then
'    txtBPtotal = Format(curLineGoodsTotal + curLineHaulTotal, "#########0.00##")
'Else
'    txtBPtotal = Format(price(CCur(txtIqtypromised), CCur(curUnitGoodsAfterDiscounts), rsSopRevision!BPper), "#########0.00##")
'End If

'Convert Prices for foreign currency
Select Case SPInvMain.txtSPCurr
Case "GBP"
    work_SPGBP = Format(txtIspprice, "#########0.00##")
    SPLineTotGBP = Format(txtIlinePrice, "#########0.00##")
Case "EUR"
    work_SPGBP = Format(txtIspprice / gcurXCHGRATE, "#########0.00##")
    work_SPEUR = Format(txtIspprice, "#########0.00##")
    SPLineTotGBP = Format(txtIlinePrice / gcurXCHGRATE, "#########0.00##")
    SPLineTotEUR = Format(txtIlinePrice, "#########0.00##")
Case Else
    MsgBox "CALL IT! New currency!"
End Select
    
'Create a new record in tmp_sidettmp (Set action='A')

' LineType is D or E
' Goods, Crane, Banding and Haulage are the theoretical net line BPs calculated above

TSQL = "INSERT INTO tmp_sidettmp (Haulier,LineType,Goods,Crane,Banding,Haulage," & _
    "Branch,OrderType,TMInvoiceNo," & _
    "AdviceNote,OrderNo,Line,Rev,Coff_No,Coff_suffix,Seqno,Customer,Supplier,Works,TMBrickYard" & _
    ",ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEur,Per,Qty," & _
    "BPTheoLineValGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscvalCurn," & _
    "SPDiscvalEUR,SPCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,BuyersOrderLine,Salesperson1," & _
    "Salesperson2,Salesperson3,TMSpecifier,WeightInKG,Shipmthd,OriginCountry,VehicleType,CreatdDt," & _
    "CreatdBy,ModifDt,ModifBy,Action,completed,Salessplit,Salessplit2) VALUES ("

TSQL = TSQL + "'" + Order_Haulier + "'," & _
            "'" + rev_DorE + "'," & _
            Format(BPGLineval, "########0.00") + "," & _
            Format(BPCLineval, "########0.00") + "," & _
            Format(BPBLineval, "########0.00") + "," & _
            Format(BPHLineval, "########0.00") + ","
        
TSQL = TSQL + "'" + rsSopHeadeR!branch + "'," & _
                "'" + rsSopHeadeR!OrderType + "'," & _
                "'" + Trim(gstrInternalSPInvoiceno) + "'," & _
                "'" + Trim(SPInvMain.txtAdviceNote) + "'," & _
                "'" + Trim(rsSopHeadeR!Orderno) + "'," & _
                Trim(Str(rsSopRevision!Line)) + "," & _
                "'" + Trim(rsSopRevision!Rev) + "'," & _
                Str(rsCoffLine!coff_no) + "," & _
                Trim(Str(rsCoffLine!COFF_Suffix)) + "," & _
                Trim(Str(SPSeqno)) + "," & _
                "'" + Trim(rsSopHeadeR!customer) + "'," & _
                "'" + Trim(GoodsSuppliedBy) + "'," & _
                "'" + Trim(rsCoffLine!works) + "'," & _
                IIf(UCase(Trim(GoodsSuppliedBy)) = "TAYLOR0001", "-1", "0") + "," & _
                "'" + Trim(txtIproduct) + "'," & _
                "'" + Trim(txtIsizeshape) + "'," & _
                "'" + Trim(txtIanalysiscode) + "'," & _
                """" + Trim(txtCdescription1) + """" + "," & _
                "'" + Trim(txtCdescription2) + "'," & _
                "'" + Trim(txtCdescription3) + "',"
                ' txtIspprice is the unit SP field in the right hand invoice section
'                Select Case gstrCompanyID
'                Case "TMB"
'                    ' allow 4 digits from 7/07 for Yard bricks priced each
'                    work_SPGBP = Format(txtIspprice, "#########0.00##")
'                Case "TMD"
'                    work_SPGBP = Format(txtIspprice, "#########0.000")
'                End Select
TSQL = TSQL & Str(work_SPGBP) + ","
TSQL = TSQL & Str(work_SPEUR) + ","
TSQL = TSQL & Str(work_SPEUR) + ","

                
TSQL = TSQL + "'" + Trim(txtIspper) + "'," & _
                Format(txtIqtypromised, "########0.000") + "," & _
                Format(curBPTheoLineValGBP, "########0.00##") + "," & _
                Format(SPLineTotGBP, "#########0.00##") + "," & _
                Format(SPLineTotEUR, "#########0.00##") + "," & _
                Format(SPLineTotEUR, "#########0.00##") + ","
                
TSQL = TSQL + Format(rsSopHeadeR!SPdisc, "####0.00") + "," & _
                Format(price(Format(txtIqtypromised, "#########0.000"), work_SPGBP, Trim(txtIspper)) * (rsSopHeadeR!SPdisc / 100), "#########0.00##") + "," & _
                Format(price(Format(txtIqtypromised, "#########0.000"), work_SPEUR, Trim(txtIspper)) * (rsSopHeadeR!SPdisc / 100), "#########0.00##") + "," & _
                Format(price(Format(txtIqtypromised, "#########0.000"), work_SPEUR, Trim(txtIspper)) * (rsSopHeadeR!SPdisc / 100), "#########0.00##") + "," & _
                "'" + IIf(IsNull(rsSopHeadeR!spCurncyID), "", Trim(rsSopHeadeR!spCurncyID)) + "'," & _
                IIf(gboolLumpSumInvoice = True, "0", "1") + ","

TSQL = TSQL + "'" + Trim(txtIdore) + "'," & _
                "'" + Trim(txtIplot) + "'," & _
                "'" + Trim(txtIlift) + "'," & _
                "'" + Trim(txtIbuyersref) + "'," & _
                "'" + Trim(llun(rsSopRevision!buyers_order_line)) + "'," & _
                "'" + IIf(IsNull(rsSopHeadeR!Salesperson1), "", Trim(rsSopHeadeR!Salesperson1)) + "',"
                
TSQL = TSQL + "'" + IIf(IsNull(rsSopHeadeR!Salesperson2), "", Trim(rsSopHeadeR!Salesperson2)) + "'," & _
                "'" + IIf(IsNull(rsSopHeadeR!Salesperson3), "", Trim(rsSopHeadeR!Salesperson3)) + "'," & _
                "'" + IIf(IsNull(rsSopHeadeR!tmspecifierid), "", Trim(rsSopHeadeR!tmspecifierid)) + "'," & _
                "0," & _
                "'" + IIf(IsNull(rsSopHeadeR!shipmthd), "", Trim(rsSopHeadeR!shipmthd)) + "'," & _
                "'" + IIf(IsNull(rsSopHeadeR!OriginCountry), "", Trim(rsSopHeadeR!OriginCountry)) + "'," & _
                "'" + IIf(IsNull(rsSopHeadeR!VehicleType), "", Trim(rsSopHeadeR!VehicleType)) + "'," & _
                "'" + Str(Now()) + "'," & _
                "'" + Trim(DBUser) + "'," & _
                "'" + Str(Now()) + "'," & _
                "'" + Trim(DBUser) + "'," & _
                "'A'," & _
                "'" + Str(chkFulfilled) + "'," + Trim(rsSopHeadeR!Salessplit) + "," + Trim(rsSopHeadeR!Salessplit2) + ")"

dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Unload SPInvDet

End Sub
