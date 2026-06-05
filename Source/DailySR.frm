VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form DailySR 
   ClientHeight    =   8280
   ClientLeft      =   630
   ClientTop       =   660
   ClientWidth     =   14400
   Icon            =   "DailySR.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8280
   ScaleWidth      =   14400
   StartUpPosition =   2  'CenterScreen
   Begin MSFlexGridLib.MSFlexGrid Grid1 
      Height          =   7845
      Left            =   120
      TabIndex        =   135
      Top             =   345
      Width           =   12085
      _ExtentX        =   21325
      _ExtentY        =   13838
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      ScrollTrack     =   -1  'True
      ScrollBars      =   1
      SelectionMode   =   1
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export"
      Height          =   315
      Left            =   13290
      TabIndex        =   144
      Top             =   7395
      Width           =   810
   End
   Begin VB.ListBox lstPercentages 
      Height          =   840
      Left            =   12450
      TabIndex        =   142
      Top             =   6015
      Visible         =   0   'False
      Width           =   1665
   End
   Begin VB.ListBox lstSalespersons 
      Height          =   2790
      Left            =   12450
      TabIndex        =   134
      Top             =   4065
      Width           =   1665
   End
   Begin VB.Frame frmComm 
      Caption         =   "Include In Comm"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3315
      Left            =   12330
      TabIndex        =   140
      Top             =   3690
      Width           =   1935
   End
   Begin VB.CommandButton cmdMore 
      Caption         =   ">"
      Height          =   315
      Left            =   13500
      TabIndex        =   139
      Top             =   7035
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.CommandButton cmdWhat 
      Caption         =   "?"
      Height          =   315
      Left            =   13185
      TabIndex        =   138
      Top             =   7035
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.CommandButton cmdLess 
      Caption         =   "<"
      Height          =   315
      Left            =   12870
      TabIndex        =   137
      Top             =   7035
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.CommandButton cmdClose 
      Appearance      =   0  'Flat
      Caption         =   "Close"
      Height          =   315
      Left            =   12450
      TabIndex        =   114
      Top             =   7830
      Width           =   1665
   End
   Begin VB.CommandButton cmdPrint 
      Appearance      =   0  'Flat
      Caption         =   "Print"
      Height          =   315
      Left            =   12450
      TabIndex        =   113
      Top             =   7395
      Visible         =   0   'False
      Width           =   795
   End
   Begin VB.Frame Frame3 
      Caption         =   "Tax Point Dates"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   12315
      TabIndex        =   85
      Top             =   2415
      Width           =   1935
      Begin VB.OptionButton OptLastMonth 
         Caption         =   "Last Month"
         Height          =   375
         Left            =   135
         TabIndex        =   87
         Top             =   600
         Width           =   1415
      End
      Begin VB.OptionButton OptThisMonth 
         Caption         =   "This Month"
         Height          =   255
         Left            =   135
         TabIndex        =   86
         Top             =   345
         Value           =   -1  'True
         Width           =   1410
      End
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   ">"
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
      Left            =   13830
      TabIndex        =   43
      Top             =   525
      Width           =   255
   End
   Begin VB.CommandButton cmdLast 
      Caption         =   "<"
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
      Left            =   12480
      TabIndex        =   42
      Top             =   525
      Width           =   255
   End
   Begin VB.TextBox txtStartDate 
      Alignment       =   2  'Center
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
      Left            =   12450
      TabIndex        =   41
      Top             =   495
      Width           =   1665
   End
   Begin VB.Frame Frame1 
      Height          =   1950
      Left            =   12315
      TabIndex        =   7
      Top             =   270
      Width           =   1935
      Begin VB.CommandButton cmdWeekly 
         Caption         =   "Weekly Anticipated"
         Height          =   315
         Left            =   135
         TabIndex        =   145
         Top             =   1485
         Width           =   1650
      End
      Begin VB.CommandButton cmdCalculate_SB 
         Caption         =   "Calculate"
         Height          =   315
         Left            =   135
         TabIndex        =   143
         Top             =   1065
         Width           =   1650
      End
      Begin VB.TextBox txtProgress 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   135
         TabIndex        =   9
         Top             =   645
         Width           =   1665
      End
      Begin VB.CommandButton cmdCalculate 
         Caption         =   "OLD Calculate"
         Enabled         =   0   'False
         Height          =   315
         Left            =   135
         TabIndex        =   8
         Top             =   1065
         Visible         =   0   'False
         Width           =   1650
      End
   End
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   0
      TabIndex        =   30
      Top             =   -120
      Width           =   14625
      Begin VB.Label Label1 
         Caption         =   " Taylor Maxwell && Co Ltd - Daily Sales Report "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   141
         Top             =   165
         Width           =   12075
      End
      Begin VB.Label Label36 
         Alignment       =   1  'Right Justify
         Caption         =   "mmm yyyy"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   4005
         TabIndex        =   90
         Top             =   795
         Width           =   1215
      End
      Begin VB.Label Label35 
         Alignment       =   1  'Right Justify
         Caption         =   "Turnover"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4005
         TabIndex        =   88
         Top             =   540
         Width           =   1215
      End
      Begin VB.Label lblDatelastmonth 
         Alignment       =   1  'Right Justify
         Caption         =   "mmm yyyy"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   30
         Left            =   8160
         TabIndex        =   39
         Top             =   1080
         Width           =   375
      End
      Begin VB.Label lblCumforLastMonthDate 
         Alignment       =   1  'Right Justify
         Caption         =   "mmm yyyy"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   5520
         TabIndex        =   38
         Top             =   795
         Width           =   1215
      End
      Begin VB.Label lblDailySalesDate 
         Alignment       =   1  'Right Justify
         Caption         =   "dd/mm/yyyy"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   2565
         TabIndex        =   37
         Top             =   795
         Width           =   1215
      End
      Begin VB.Label lblTodaysDate 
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
         Left            =   8400
         TabIndex        =   36
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         Caption         =   "Commission"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6870
         TabIndex        =   35
         Top             =   540
         Width           =   1215
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         Caption         =   "Income"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   5445
         TabIndex        =   34
         Top             =   540
         Width           =   1215
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         Caption         =   "Invoices"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2565
         TabIndex        =   33
         Top             =   540
         Width           =   1215
      End
      Begin VB.Label Label19 
         Caption         =   "Branch"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   1170
         TabIndex        =   32
         Top             =   795
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Company"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   120
         TabIndex        =   31
         Top             =   795
         Width           =   1020
      End
   End
   Begin VB.CommandButton cmdNEWCalculate 
      Caption         =   "OLD Calculate"
      Enabled         =   0   'False
      Height          =   315
      Left            =   12450
      TabIndex        =   136
      Top             =   1335
      Width           =   1665
   End
   Begin VB.Label lblCommTotal 
      Alignment       =   1  'Right Justify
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
      Left            =   6990
      TabIndex        =   133
      Top             =   7905
      Width           =   1215
   End
   Begin VB.Label lblCommCladding 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   132
      Top             =   4785
      Width           =   1215
   End
   Begin VB.Label lblCommLondon 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   131
      Top             =   4425
      Width           =   1215
   End
   Begin VB.Label lblCommWitham 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   130
      Top             =   3705
      Width           =   1215
   End
   Begin VB.Label lblCommReading 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   129
      Top             =   2265
      Width           =   1215
   End
   Begin VB.Label lblCommScotland 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   128
      Top             =   1905
      Width           =   1215
   End
   Begin VB.Label lblCommNorthEast 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   127
      Top             =   1185
      Width           =   1215
   End
   Begin VB.Label lblCommNorthern 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   126
      Top             =   1545
      Width           =   1215
   End
   Begin VB.Label lblCommWales 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   125
      Top             =   2625
      Width           =   1215
   End
   Begin VB.Label lblCommExeter 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   124
      Top             =   3345
      Width           =   1215
   End
   Begin VB.Label lblCommBristol 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   123
      Top             =   2985
      Width           =   1215
   End
   Begin VB.Label Label8 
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
      Left            =   0
      TabIndex        =   122
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label lblCommMidland 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   7080
      TabIndex        =   121
      Top             =   4065
      Width           =   1215
   End
   Begin VB.Line Line8 
      X1              =   8400
      X2              =   9840
      Y1              =   7785
      Y2              =   7785
   End
   Begin VB.Line Line7 
      X1              =   0
      X2              =   1230
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Turnover last month"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   8640
      TabIndex        =   120
      Top             =   360
      Width           =   975
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "North East"
      Height          =   255
      Left            =   1320
      TabIndex        =   119
      Top             =   1185
      Width           =   1215
   End
   Begin VB.Label lblDSRNorthEast 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   118
      Top             =   1185
      Width           =   1215
   End
   Begin VB.Label lblCumNorthEast 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   117
      Top             =   1185
      Width           =   1215
   End
   Begin VB.Label lblTYNorthEast 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   116
      Top             =   1185
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   17
      Left            =   4095
      TabIndex        =   115
      Top             =   1185
      Width           =   1215
   End
   Begin VB.Line Line2 
      X1              =   2655
      X2              =   3870
      Y1              =   7785
      Y2              =   7785
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Midlands"
      Height          =   255
      Left            =   1290
      TabIndex        =   112
      Top             =   4065
      Width           =   1215
   End
   Begin VB.Label lblTYMidlands 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   111
      Top             =   4065
      Width           =   1215
   End
   Begin VB.Label lblCumMidlands 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   110
      Top             =   4065
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   16
      Left            =   4095
      TabIndex        =   109
      Top             =   4065
      Width           =   1215
   End
   Begin VB.Label lblDSRMidlands 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   108
      Top             =   4065
      Width           =   1215
   End
   Begin VB.Line Line6 
      X1              =   1290
      X2              =   9840
      Y1              =   5145
      Y2              =   5145
   End
   Begin VB.Label lblTurnTotal 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   4110
      TabIndex        =   107
      Top             =   7905
      Width           =   1215
   End
   Begin VB.Line Line5 
      X1              =   4095
      X2              =   5325
      Y1              =   7785
      Y2              =   7785
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   15
      Left            =   4095
      TabIndex        =   106
      Top             =   4785
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   14
      Left            =   4095
      TabIndex        =   105
      Top             =   4425
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   13
      Left            =   4095
      TabIndex        =   104
      Top             =   1545
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   12
      Left            =   4095
      TabIndex        =   103
      Top             =   1905
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   11
      Left            =   4095
      TabIndex        =   102
      Top             =   3345
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   10
      Left            =   4095
      TabIndex        =   101
      Top             =   3705
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   9
      Left            =   4095
      TabIndex        =   100
      Top             =   2265
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   8
      Left            =   4095
      TabIndex        =   99
      Top             =   6345
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   7
      Left            =   4095
      TabIndex        =   98
      Top             =   6705
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   6
      Left            =   4095
      TabIndex        =   97
      Top             =   5625
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   5
      Left            =   4095
      TabIndex        =   96
      Top             =   5265
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   4
      Left            =   4095
      TabIndex        =   95
      Top             =   7425
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   3
      Left            =   4095
      TabIndex        =   94
      Top             =   7065
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   2
      Left            =   4095
      TabIndex        =   93
      Top             =   5985
      Width           =   1215
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   1
      Left            =   4095
      TabIndex        =   92
      Top             =   2625
      Width           =   1215
   End
   Begin VB.Label Label37 
      Alignment       =   1  'Right Justify
      Height          =   252
      Left            =   0
      TabIndex        =   91
      Top             =   0
      Width           =   1212
   End
   Begin VB.Label lblTurnover 
      Alignment       =   1  'Right Justify
      Height          =   255
      Index           =   0
      Left            =   4095
      TabIndex        =   89
      Top             =   2985
      Width           =   1215
   End
   Begin VB.Line Line4 
      X1              =   6975
      X2              =   8205
      Y1              =   7785
      Y2              =   7785
   End
   Begin VB.Line Line3 
      X1              =   5535
      X2              =   6750
      Y1              =   7785
      Y2              =   7785
   End
   Begin VB.Label Label34 
      Caption         =   "TMB"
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
      Left            =   255
      TabIndex        =   84
      Top             =   1185
      Width           =   495
   End
   Begin VB.Label lblTYSw 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   83
      Top             =   7425
      Width           =   1215
   End
   Begin VB.Label lblTYNott 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   82
      Top             =   5160
      Width           =   1215
   End
   Begin VB.Label lblTYGl 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   81
      Top             =   6705
      Width           =   1215
   End
   Begin VB.Label lblTYLock 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   80
      Top             =   4785
      Width           =   1215
   End
   Begin VB.Label lblTYBar 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   79
      Top             =   4425
      Width           =   1215
   End
   Begin VB.Label lblTYKing 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   78
      Top             =   1545
      Width           =   1215
   End
   Begin VB.Label lblTYRead 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   77
      Top             =   2265
      Width           =   1215
   End
   Begin VB.Label lblTYEd 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   76
      Top             =   6360
      Width           =   1215
   End
   Begin VB.Label lblTYManc 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   75
      Top             =   7065
      Width           =   1215
   End
   Begin VB.Label lblCumLock 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   74
      Top             =   4785
      Width           =   1215
   End
   Begin VB.Label lblCumBar 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   73
      Top             =   4425
      Width           =   1215
   End
   Begin VB.Label lblCumKing 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   72
      Top             =   1545
      Width           =   1215
   End
   Begin VB.Label lblCumRead 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   71
      Top             =   2265
      Width           =   1215
   End
   Begin VB.Label lblCumGl 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   70
      Top             =   6705
      Width           =   1215
   End
   Begin VB.Label lblCumEd 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   69
      Top             =   6345
      Width           =   1215
   End
   Begin VB.Label lblCumNott 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   68
      Top             =   5265
      Width           =   1215
   End
   Begin VB.Label lblCumSw 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   67
      Top             =   7425
      Width           =   1215
   End
   Begin VB.Label lblCumManc 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   66
      Top             =   7065
      Width           =   1215
   End
   Begin VB.Label lblDSRLock 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   65
      Top             =   4785
      Width           =   1215
   End
   Begin VB.Label lblDSRBar 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2640
      TabIndex        =   64
      Top             =   4425
      Width           =   1215
   End
   Begin VB.Label lblDSRKin 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   63
      Top             =   1545
      Width           =   1215
   End
   Begin VB.Label lblDSRRead 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   62
      Top             =   2265
      Width           =   1215
   End
   Begin VB.Label lblDSREd 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   61
      Top             =   6345
      Width           =   1215
   End
   Begin VB.Label lblDSRGl 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   60
      Top             =   6705
      Width           =   1215
   End
   Begin VB.Label lblDSRNott 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   59
      Top             =   5265
      Width           =   1215
   End
   Begin VB.Label lblDSRSw 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   58
      Top             =   7425
      Width           =   1215
   End
   Begin VB.Label lblDSRManc 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   57
      Top             =   7065
      Width           =   1215
   End
   Begin VB.Label lblDSRLs 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   56
      Top             =   5985
      Width           =   1215
   End
   Begin VB.Label Label33 
      BackStyle       =   0  'Transparent
      Caption         =   "Cladding"
      Height          =   255
      Left            =   1290
      TabIndex        =   55
      Top             =   4785
      Width           =   1215
   End
   Begin VB.Label Label32 
      BackStyle       =   0  'Transparent
      Caption         =   "London"
      Height          =   255
      Left            =   1290
      TabIndex        =   54
      Top             =   4425
      Width           =   1215
   End
   Begin VB.Label Label31 
      BackStyle       =   0  'Transparent
      Caption         =   "Northern"
      Height          =   255
      Left            =   1290
      TabIndex        =   53
      Top             =   1545
      Width           =   1215
   End
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "Scotland"
      Height          =   255
      Left            =   1290
      TabIndex        =   52
      Top             =   1905
      Width           =   1215
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Exeter"
      Height          =   255
      Left            =   1290
      TabIndex        =   51
      Top             =   3345
      Width           =   1215
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "Witham"
      Height          =   255
      Left            =   1320
      TabIndex        =   50
      Top             =   3705
      Width           =   1215
   End
   Begin VB.Label Label27 
      BackStyle       =   0  'Transparent
      Caption         =   "Winchester"
      Height          =   255
      Left            =   1290
      TabIndex        =   49
      Top             =   2265
      Width           =   1215
   End
   Begin VB.Label Label26 
      BackStyle       =   0  'Transparent
      Caption         =   "Edinburgh"
      Height          =   255
      Left            =   1290
      TabIndex        =   48
      Top             =   6345
      Width           =   1215
   End
   Begin VB.Label Label25 
      BackStyle       =   0  'Transparent
      Caption         =   "Glasgow"
      Height          =   255
      Left            =   1290
      TabIndex        =   47
      Top             =   6705
      Width           =   1215
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "Birmingham"
      Height          =   255
      Left            =   1290
      TabIndex        =   46
      Top             =   5625
      Width           =   1215
   End
   Begin VB.Label lblTYLs 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   45
      Top             =   6000
      Width           =   1215
   End
   Begin VB.Label lblCumLs 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   44
      Top             =   5985
      Width           =   1215
   End
   Begin VB.Line Line1 
      Index           =   1
      X1              =   0
      X2              =   960
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Label Label24 
      Caption         =   "Total Sales:"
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
      Left            =   1290
      TabIndex        =   40
      Top             =   7905
      Width           =   1215
   End
   Begin VB.Label lblTYTotal 
      Alignment       =   1  'Right Justify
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
      Left            =   8625
      TabIndex        =   29
      Top             =   7905
      Width           =   1215
   End
   Begin VB.Label lblTYWin 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   28
      Top             =   1905
      Width           =   1215
   End
   Begin VB.Label lblTYEx 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   27
      Top             =   3345
      Width           =   1215
   End
   Begin VB.Label lblTYWit 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   26
      Top             =   3705
      Width           =   1215
   End
   Begin VB.Label lblTYBirm 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   25
      Top             =   5625
      Width           =   1215
   End
   Begin VB.Label lblTYCardiff 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   24
      Top             =   2625
      Width           =   1215
   End
   Begin VB.Label lblTYBristol 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   8640
      TabIndex        =   23
      Top             =   2985
      Width           =   1215
   End
   Begin VB.Label lblCumTotal 
      Alignment       =   1  'Right Justify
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
      Left            =   5535
      TabIndex        =   22
      Top             =   7905
      Width           =   1215
   End
   Begin VB.Label lblCumWin 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   21
      Top             =   1905
      Width           =   1215
   End
   Begin VB.Label lblCumEx 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   20
      Top             =   3345
      Width           =   1215
   End
   Begin VB.Label lblCumWit 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   19
      Top             =   3705
      Width           =   1215
   End
   Begin VB.Label lblCumBirm 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   18
      Top             =   5625
      Width           =   1215
   End
   Begin VB.Label lblCumCardiff 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   17
      Top             =   2625
      Width           =   1215
   End
   Begin VB.Label lblCumBristol 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   5535
      TabIndex        =   16
      Top             =   2985
      Width           =   1215
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Nottingham"
      Height          =   255
      Left            =   1290
      TabIndex        =   15
      Top             =   5265
      Width           =   1215
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Swansea"
      Height          =   255
      Left            =   1290
      TabIndex        =   14
      Top             =   7425
      Width           =   1215
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Bristol"
      Height          =   255
      Left            =   1290
      TabIndex        =   13
      Top             =   2985
      Width           =   1215
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Manchester"
      Height          =   255
      Left            =   1290
      TabIndex        =   12
      Top             =   7065
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Wales"
      Height          =   255
      Left            =   1290
      TabIndex        =   11
      Top             =   2625
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Wakefield"
      Height          =   255
      Left            =   1290
      TabIndex        =   10
      Top             =   5985
      Width           =   1215
   End
   Begin VB.Label lblDSRWin 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   6
      Top             =   1905
      Width           =   1215
   End
   Begin VB.Label lblDSREx 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   5
      Top             =   3345
      Width           =   1215
   End
   Begin VB.Label lblDSRWit 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   4
      Top             =   3705
      Width           =   1215
   End
   Begin VB.Label lblDSRBir 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   3
      Top             =   5625
      Width           =   1215
   End
   Begin VB.Label lblDSRTotal 
      Alignment       =   1  'Right Justify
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
      Left            =   2655
      TabIndex        =   2
      Top             =   7905
      Width           =   1215
   End
   Begin VB.Label lblDSRCardiff 
      Alignment       =   1  'Right Justify
      Height          =   255
      Left            =   2655
      TabIndex        =   1
      Top             =   2625
      Width           =   1215
   End
   Begin VB.Label lblDSRBristol 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   2655
      TabIndex        =   0
      Top             =   2985
      Width           =   1215
   End
End
Attribute VB_Name = "DailySR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'*************************************************************************************
'** Form added by GJT 01/08/2000 to return Daily Sales Data to replace the non
'** functional Daily Sales Report written by Pete Tempest. Unable to run on any client
'** pc's.
'** The report returns the following per branch for TMT/TIP/TMC
'** 1. Daily sales (by date) designrd to be run daily.
'** 2. Cumulative sales to date for current month (01/month to current date)
'** 4. Total sales for last month this year
'*************************************************************************************

Private rsDailySR As Recordset           'recordset used to return Daily Sales data
Private rsCum As ADODB.Recordset
Public rsComm As Recordset               ' Commission payable on Daily Sales
Private rsLastMonth As Recordset

Private dtstartdate As Date              'return a whole load of date information as
Private dtenddate As Date                'report parameters.
Private CumDate As Date
Private lastmonthstart As Date
Private lastmonthend As Date

Public rsADOOrderHeader As ADODB.Recordset
Public rsADOOrderLine As ADODB.Recordset
Public DoesManufacturedExist As Boolean
Public BP As Currency
Public SP As Currency
Public NetSP As Currency
Public rsADORevision As ADODB.Recordset
Public ProgName As String
Public IsCladding As String
Public WhichDSR As String

Public Sub GridHeaders()

Dim rsTempRegions As ADODB.Recordset
Dim rsTempBranches As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long
Dim TestingHeight As Long
Dim StoreColWidth As Long

'TESTING
TestingHeight = 0 '240
DoEvents

StoreColWidth = 1250
DoEvents

Grid1.Clear
DoEvents

Grid1.Rows = 3
Grid1.FixedRows = 2
Grid1.Rows = 2
DoEvents

Grid1.Cols = 13 '10 '9 '8
Grid1.FixedCols = 0
DoEvents

'FIRST ROW OF HEADERS
WhichRow = 0
WhichCol = 0
Grid1.ColWidth(WhichCol) = 0 'StoreColWidth
Grid1.ColAlignment(WhichCol) = 1
Grid1.TextMatrix(WhichRow, WhichCol) = ""
WhichCol = 1
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 1
Grid1.TextMatrix(WhichRow, WhichCol) = ""
WhichCol = 2
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "Invoiced On"
WhichCol = 3
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "Turnover To"
WhichCol = 4
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "Income To"
WhichCol = 5
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "Cladd Inc To"
WhichCol = 6
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "Commission To"
WhichCol = 7
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "Turnover To"
WhichCol = 8
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "Turnover"
WhichCol = 9
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "Turnover"
DoEvents

'SECOND ROW OF HEADERS
WhichRow = 1
WhichCol = 0
Grid1.TextMatrix(WhichRow, WhichCol) = "Code"
WhichCol = 1
Grid1.TextMatrix(WhichRow, WhichCol) = "Branch"
WhichCol = 2
Grid1.TextMatrix(WhichRow, WhichCol) = "DD/MM/YYYY"
WhichCol = 3
Grid1.TextMatrix(WhichRow, WhichCol) = "DD/MM/YYYY"
WhichCol = 4
Grid1.TextMatrix(WhichRow, WhichCol) = "DD/MM/YYYY"
WhichCol = 5
Grid1.TextMatrix(WhichRow, WhichCol) = "DD/MM/YYYY"
WhichCol = 6
Grid1.TextMatrix(WhichRow, WhichCol) = "DD/MM/YYYY"
WhichCol = 7
Grid1.TextMatrix(WhichRow, WhichCol) = "DD/MM/YYYY"
WhichCol = 8
Grid1.TextMatrix(WhichRow, WhichCol) = "MMM YYYY"
WhichCol = 9
Grid1.TextMatrix(WhichRow, WhichCol) = "MMM YYYY"
DoEvents

'GET REGIONS
'Set rsTempRegions = New ADODB.Recordset
'Set rsTempRegions.ActiveConnection = TMBInvConnection
'TSQL = "SELECT branchcd, branchname, tmBranchLetters, name FROM BranchNEW"
'TSQL = TSQL & " WHERE branchcd < '10'"
'TSQL = TSQL & " AND branchcd > '00'"
'TSQL = TSQL & " ORDER BY branchname"
'rsTempRegions.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
'DoEvents
'
'Do While Not rsTempRegions.EOF
'
'    If Grid1.Rows = 2 Then
'    Grid1.Rows = Grid1.Rows + 1
'    Else
'        Grid1.Rows = Grid1.Rows + 1
'        Grid1.TextMatrix(Grid1.Rows - 1, 0) = "ST"
'        Grid1.Rows = Grid1.Rows + 3
'    End If
'    WhichRow = Grid1.Rows - 1
'    Grid1.TextMatrix(WhichRow, 0) = Trim(llun(rsTempRegions!branchcd))
'    Grid1.Row = WhichRow
'    Grid1.Col = 1
'    Grid1.CellFontBold = True
'    Grid1.TextMatrix(WhichRow, 1) = Trim(llun(rsTempRegions!branchname))
'    DoEvents
    
    Set rsTempBranches = New ADODB.Recordset
    Set rsTempBranches.ActiveConnection = TMBInvConnection
    TSQL = "SELECT branchcd, branchname, tmBranchLetters, name FROM BranchNEW"
    TSQL = TSQL & " WHERE Active <> 0"
    TSQL = TSQL & " AND branchcd <> '51'"
    TSQL = TSQL & " AND branchcd <> '61'"
    
    TSQL = TSQL & " AND branchcd <> '44'"
    TSQL = TSQL & " AND branchcd <> '37'"
    TSQL = TSQL & " AND branchcd <> '47'"
    TSQL = TSQL & " AND branchcd <> '42'"
    TSQL = TSQL & " AND branchcd <> '30'"
    
    'TESTING
    'TSQL = TSQL & " AND branchcd = '42'"
    
    'TSQL = TSQL & " AND regioncode = '" & rsTempRegions!branchcd & "'"
    TSQL = TSQL & " ORDER BY branchname"
    'TSQL = TSQL & " ORDER BY DailySRSortOrder, branchname"
    rsTempBranches.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    DoEvents

    Do While Not rsTempBranches.EOF
        Grid1.Rows = Grid1.Rows + 1
        WhichRow = Grid1.Rows - 1
        Grid1.TextMatrix(WhichRow, 0) = Trim(llun(rsTempBranches!branchcd))
        Grid1.TextMatrix(WhichRow, 1) = Trim(llun(rsTempBranches!branchname))
            Select Case Trim(llun(rsTempBranches!branchcd))
                Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+", "36+"
                    Grid1.RowHeight(WhichRow) = TestingHeight
                    Grid1.Rows = Grid1.Rows + 1
                    WhichRow = Grid1.Rows - 1
                    Grid1.TextMatrix(WhichRow, 0) = Trim(llun(rsTempBranches!branchcd)) & "+"
                    Grid1.TextMatrix(WhichRow, 1) = Trim(llun(rsTempBranches!branchname)) '& "+"
                Case Else
                    Grid1.TextMatrix(WhichRow, 1) = Trim(llun(rsTempBranches!branchname))
            End Select
        DoEvents
        
    rsTempBranches.MoveNext
    DoEvents
    Loop
    
'rsTempRegions.MoveNext
'Loop

Grid1.Rows = Grid1.Rows + 2 '1
Grid1.TextMatrix(Grid1.Rows - 1, 0) = "ST"
'Grid1.Rows = Grid1.Rows + 2
'Grid1.TextMatrix(Grid1.Rows - 1, 0) = "GT"
DoEvents

'ANTICIPATED INCOME
Dim AI_Date As String
AI_Date = DateAdd("d", -1, DateAdd("m", 1, "01/" & Format(txtStartDate, "MM/YYYY")))

WhichRow = 0
DoEvents

WhichCol = 10
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow + 1, WhichCol) = "MMM YYYY" 'Format(AI_Date, "MMM YYYY")
Grid1.TextMatrix(WhichRow, WhichCol) = "AI Exc Comm"

WhichCol = 11
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow + 1, WhichCol) = "MMM YYYY" 'Format(AI_Date, "MMM YYYY")
Grid1.TextMatrix(WhichRow, WhichCol) = "AI Inc Comm"

WhichCol = 12
Grid1.ColWidth(WhichCol) = StoreColWidth
Grid1.ColAlignment(WhichCol) = 7
Grid1.TextMatrix(WhichRow + 1, WhichCol) = "MMM YYYY" 'Format(AI_Date, "MMM YYYY")
Grid1.TextMatrix(WhichRow, WhichCol) = "AI Clad Inc"
DoEvents

End Sub

Public Sub TMBcumSelect(ByVal TempBranch As String, ByVal TempFrom As String, ByVal TempTO As String, ByVal MonthWanted As Integer)

'TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(bptheolinevalgbp) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc, BRANCH"
'TSQL = TSQL & " FROM dbo_trnlogsp"
Select Case TempBranch
    Case "44"
        TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(bptheolinevalgbp) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc"
        TSQL = TSQL & " FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '44'"
        TSQL = TSQL & " OR Branch = '51')"
'    Case "52"
'        TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(bptheolinevalgbp) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc"
'        TSQL = TSQL & " FROM dbo_trnlogsp"
'        TSQL = TSQL & " WHERE (Branch = '52'"
'        TSQL = TSQL & " OR Branch = '30')"
    Case "15+", "18+"
        TSQL = "SELECT OrderNo, TMInvoiceNo, TMInvoiceDate, SPLinevalGBP as Daily_Sales, bptheolinevalgbp as Daily_BP, SPDiscValGBP as Daily_Disc, Salesperson1, Salesperson2, Salesperson3, salesSplit, salesSplit2, AnalysisCode"
        TSQL = TSQL & " FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '44'"
        TSQL = TSQL & " OR Branch = '51')"
    Case "17+", "52+"
        TSQL = "SELECT OrderNo, TMInvoiceNo, TMInvoiceDate, SPLinevalGBP as Daily_Sales, bptheolinevalgbp as Daily_BP, SPDiscValGBP as Daily_Disc, Salesperson1, Salesperson2, Salesperson3, salesSplit, salesSplit2, AnalysisCode"
        TSQL = TSQL & " FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '30'"
        TSQL = TSQL & " OR Branch = '37')"
    Case "21+", "22+"
        TSQL = "SELECT OrderNo, TMInvoiceNo, TMInvoiceDate, SPLinevalGBP as Daily_Sales, bptheolinevalgbp as Daily_BP, SPDiscValGBP as Daily_Disc, Salesperson1, Salesperson2, Salesperson3, salesSplit, salesSplit2, AnalysisCode"
        TSQL = TSQL & " FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE Branch = '47'"
    Case "25+", "29+"
        TSQL = "SELECT OrderNo, TMInvoiceNo, TMInvoiceDate, SPLinevalGBP as Daily_Sales, bptheolinevalgbp as Daily_BP, SPDiscValGBP as Daily_Disc, Salesperson1, Salesperson2, Salesperson3, salesSplit, salesSplit2, AnalysisCode"
        TSQL = TSQL & " FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE Branch = '42'"
    Case Else
        TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(bptheolinevalgbp) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc, BRANCH"
        TSQL = TSQL & " FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE Branch = '" & TempBranch & "'"
End Select
'If TempBranch = "44" Then
'TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(bptheolinevalgbp) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc"
'TSQL = TSQL & " FROM dbo_trnlogsp"
'TSQL = TSQL & " WHERE (Branch = '" & TempBranch & "'"
'TSQL = TSQL & " OR Branch = '51')"
'Else
'    TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(bptheolinevalgbp) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc, BRANCH"
'    TSQL = TSQL & " FROM dbo_trnlogsp"
'    TSQL = TSQL & " WHERE Branch = '" & TempBranch & "'"
'End If
If MonthWanted <> 0 Then
TSQL = TSQL & " AND MONTH(TMInvoiceDate) = " & MonthWanted
End If
TSQL = TSQL & " AND TMInvoiceDate >= #" & TempFrom & "#"
TSQL = TSQL & " AND TMInvoiceDate < #" & TempTO & "#"
Select Case TempBranch
    Case "44"
    Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+"
        TSQL = TSQL & " ORDER BY OrderNo ASC"
    Case Else
        TSQL = TSQL & " GROUP BY Branch"
End Select
Set rsCum = dbCM.OpenRecordset(TSQL, dbOpenSnapshot) 'dbSQLPassThrough
DoEvents

'Do While Not rsCum.EOF
'    'debug.print rsCum.RecordCount
'    rsCum.MoveNext
'Loop

End Sub

Public Sub TMBcumSelectADO(ByVal TempBranch As String, ByVal TempFrom As String, ByVal TempTO As String, ByVal MonthWanted As Integer)

Set rsCum = New ADODB.Recordset
Set rsCum.ActiveConnection = TMBInvConnection
Select Case TempBranch
    Case "44"
        TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(BPTheoLinevalGBP) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc"
        TSQL = TSQL & " FROM trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '44'"
        TSQL = TSQL & " OR Branch = '51')"
    Case "15+", "18+"
        TSQL = "SELECT OrderNo, TMInvoiceNo, TMInvoiceDate, SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1, SalesPerson2, SalesPerson3, salesSplit, salesSplit2, AnalysisCode"
        TSQL = TSQL & " FROM trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '44'"
        TSQL = TSQL & " OR Branch = '51')"
    Case "17+", "52+", "36+"
        TSQL = "SELECT OrderNo, TMInvoiceNo, TMInvoiceDate, SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1, SalesPerson2, SalesPerson3, salesSplit, salesSplit2, AnalysisCode"
        TSQL = TSQL & " FROM trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '30'"
        TSQL = TSQL & " OR Branch = '37')"
    Case "21+", "22+"
        TSQL = "SELECT OrderNo, TMInvoiceNo, TMInvoiceDate, SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1, SalesPerson2, SalesPerson3, salesSplit, salesSplit2, AnalysisCode"
        TSQL = TSQL & " FROM trnlogsp"
        TSQL = TSQL & " WHERE Branch = '47'"
    Case "25+", "29+"
        TSQL = "SELECT OrderNo, TMInvoiceNo, TMInvoiceDate, SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1, SalesPerson2, SalesPerson3, salesSplit, salesSplit2, AnalysisCode"
        TSQL = TSQL & " FROM trnlogsp"
        TSQL = TSQL & " WHERE Branch = '42'"
    Case Else
        TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(BPTheoLinevalGBP) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc, Branch"
        TSQL = TSQL & " FROM trnlogsp"
        TSQL = TSQL & " WHERE Branch = '" & TempBranch & "'"
End Select
If MonthWanted <> 0 Then
TSQL = TSQL & " AND MONTH(TMInvoiceDate) = " & MonthWanted
End If
TSQL = TSQL & " AND TMInvoiceDate > '" & TempFrom & "'"
TSQL = TSQL & " AND TMInvoiceDate <= '" & TempTO & "'"
Select Case TempBranch
    Case "44"
    Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+", "36+"
        TSQL = TSQL & " ORDER BY OrderNo ASC"
    Case Else
        TSQL = TSQL & " GROUP BY Branch"
End Select
rsCum.Open TSQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

End Sub

Public Function CommissionPayable(branch As Integer) As Currency

CommissionPayable = 0

With rsSalespersons
    If Left(lstSalespersons.Text, 3) = "ALL" Then
    'SALESPERSON 1
    .MoveFirst
    Do While Not .EOF
    'TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit * (" & Val(!PHONE3) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
        If branch = "44" Then
        TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit * (" & Val(!PHONE3) & ") / 10000) AS Income FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '" & Trim(branch) & "'"
        TSQL = TSQL & " OR Branch = '51')"
        Else
            TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit * (" & Val(!PHONE3) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
            TSQL = TSQL & " WHERE Branch = '" & Trim(branch) & "'"
        End If
    TSQL = TSQL & " AND SalesPerson1 = '" & Trim(!SLPRSNID) & "'"
    TSQL = TSQL & " AND TMInvoiceDate > #" & thismonthstart & "#"
    TSQL = TSQL & " AND TMInvoiceDate <= #" & thismonthend & "#"
        If branch = "44" Then
        Else
            TSQL = TSQL & " GROUP BY Branch "
        End If
    Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot)
    If Not rsComm.BOF And Not rsComm.EOF Then
    CommissionPayable = CommissionPayable + LlunNo(rsComm!Income)
    End If
    .MoveNext
    Loop
    'SALESPERSON 2
    .MoveFirst
    Do While Not .EOF
    'TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit2 * (" & Val(!PHONE3) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
        If branch = "44" Then
        TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit2 * (" & Val(!PHONE3) & ") / 10000) AS Income FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '" & Trim(branch) & "'"
        TSQL = TSQL & " OR Branch = '51')"
        Else
            TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit2 * (" & Val(!PHONE3) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
            TSQL = TSQL & " WHERE Branch = '" & Trim(branch) & "'"
        End If
    TSQL = TSQL & " AND SalesPerson2 = '" & Trim(!SLPRSNID) & "'"
    TSQL = TSQL & " AND TMInvoiceDate > #" & thismonthstart & "#"
    TSQL = TSQL & " AND TMInvoiceDate <= #" & thismonthend & "#"
        If branch = "44" Then
        Else
            TSQL = TSQL & " GROUP BY Branch"
        End If
    Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot)
    If Not rsComm.BOF And Not rsComm.EOF Then
    CommissionPayable = CommissionPayable + LlunNo(rsComm!Income)
    End If
    .MoveNext
    Loop
    'SALESPERSON 3
    .MoveFirst
    Do While Not .EOF
    'TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (100 - SalesSplit - SalesSplit2)* (" & Val(!PHONE3) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
        If branch = "44" Then
        TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (100 - SalesSplit - SalesSplit2)* (" & Val(!PHONE3) & ") / 10000) AS Income FROM dbo_trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '" & Trim(branch) & "'"
        TSQL = TSQL & " OR Branch = '51')"
        Else
            TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (100 - SalesSplit - SalesSplit2)* (" & Val(!PHONE3) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
            TSQL = TSQL & " WHERE Branch = '" & Trim(branch) & "'"
        End If
    TSQL = TSQL & " AND SalesPerson3 = '" & Trim(!SLPRSNID) & "'"
    TSQL = TSQL & " AND TMInvoiceDate > #" & thismonthstart & "#"
    TSQL = TSQL & " AND TMInvoiceDate <= #" & thismonthend & "#"
        If branch = "44" Then
        Else
            TSQL = TSQL & " GROUP BY Branch"
        End If
    Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot)
    If Not rsComm.BOF And Not rsComm.EOF Then
    CommissionPayable = CommissionPayable + LlunNo(rsComm!Income)
    End If
    .MoveNext
    Loop
    Else
        'SALESPERSON 1
        'TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
            If branch = "44" Then
            TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income FROM dbo_trnlogsp"
            TSQL = TSQL & " WHERE (Branch = '" & Trim(branch) & "'"
            TSQL = TSQL & " OR Branch = '51')"
            Else
                TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
                TSQL = TSQL & " WHERE Branch = '" & Trim(branch) & "'"
            End If
        TSQL = TSQL & " AND Salesperson1 = '" & Left(lstSalespersons, 3) & "'"
        
        'Debug.Print Format(thismonthstart, "DD/MM/YYYY")
        
        'thismonthstart = Format("31/10/2020", "MM/DD/YYYY")
        'thismonthend = Format("30/11/2020", "MM/DD/YYYY")
        
        TSQL = TSQL & " AND TMInvoiceDate > #" & thismonthstart & "#"
        TSQL = TSQL & " AND TMInvoiceDate <= #" & thismonthend & "#"
            If branch = "44" Then
            Else
                TSQL = TSQL & " GROUP BY Branch "
            End If
        Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot)
        If Not rsComm.BOF And Not rsComm.EOF Then
        CommissionPayable = CommissionPayable + rsComm!Income
        
        
        Debug.Print rsComm.RecordCount
        
        
        End If
        'SALESPERSON 2
        'TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit2 * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
            If branch = "44" Then
            TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit2 * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income FROM dbo_trnlogsp"
            TSQL = TSQL & " WHERE (Branch = '" & Trim(branch) & "'"
            TSQL = TSQL & " OR Branch = '51')"
            Else
                TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit2 * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
                TSQL = TSQL & " WHERE Branch = '" & Trim(branch) & "'"
            End If
        TSQL = TSQL & " AND Salesperson2 = '" & Left(lstSalespersons, 3) & "'"
        TSQL = TSQL & " AND TMInvoiceDate > #" & thismonthstart & "#"
        TSQL = TSQL & " AND TMInvoiceDate <= #" & thismonthend & "#"
            If branch = "44" Then
            Else
                TSQL = TSQL & " GROUP BY Branch "
            End If
        Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot)
        If Not rsComm.BOF And Not rsComm.EOF Then
        CommissionPayable = CommissionPayable + rsComm!Income
        End If
        'SALESPERSON 3
        'TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (100 - SalesSplit - SalesSplit2) * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
            If branch = "44" Then
            TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (100 - SalesSplit - SalesSplit2) * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income FROM dbo_trnlogsp"
            TSQL = TSQL & " WHERE (Branch = '" & Trim(branch) & "'"
            TSQL = TSQL & " OR Branch = '51')"
            Else
                TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (100 - SalesSplit - SalesSplit2) * (" & lstPercentages.List(lstSalespersons.ListIndex) & ") / 10000) AS Income, Branch FROM dbo_trnlogsp"
                TSQL = TSQL & " WHERE Branch = '" & Trim(branch) & "'"
            End If
        TSQL = TSQL & " AND Salesperson3 = '" & Left(lstSalespersons, 3) & "'"
        TSQL = TSQL & " AND TMInvoiceDate > #" & thismonthstart & "#"
        TSQL = TSQL & " AND TMInvoiceDate <= #" & thismonthend & "#"
            If branch = "44" Then
            Else
                TSQL = TSQL & " GROUP BY Branch "
            End If
        Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot)
        If Not rsComm.BOF And Not rsComm.EOF Then
        CommissionPayable = CommissionPayable + rsComm!Income
        End If
    End If
End With

'With rsSalespersons
'
''SALESPERSON 1
'TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit * (100-" & lstSalespersons.ItemData(lstSalespersons.ListIndex) & ")/10000)"
'TSQL = TSQL & " as Income, BRANCH FROM dbo_trnlogsp WHERE Branch = '" & branch & "'"
'If Left(lstSalespersons.Text, 3) = "ALL" Then
'.MoveFirst
''Test for commission only salespersons in salesperson1
'If .EOF Then GoTo salesperson1_done
'TSQL = TSQL & " AND (SalesPerson1 = '" & !slprsnid & "'"
'.MoveNext
'    Do Until .EOF
'    TSQL = TSQL & " OR Salesperson1 = '" & !slprsnid & "'"
'    .MoveNext
'    Loop
'TSQL = TSQL & ")"
'Else
'    'Test for 1 salesperson only
'    TSQL = TSQL & " AND Salesperson1 = '" & Left(lstSalespersons, 3) & "'"
'End If
'salesperson1_done:
''SALESPERSON 2
'TSQL = TSQL & " AND TMInvoiceDate >= #" & thismonthstart & "#" _
'& " AND TMInvoiceDate < #" & thismonthend & "#" _
'& " group by Branch "
'Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot) 'dbSQLPassThrough
'If rsComm.BOF And rsComm.EOF Then
'Else
'    CommissionPayable = CommissionPayable + rsComm!Income
'End If
'TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (100-SalesSplit)* (100-" & lstSalespersons.ItemData(lstSalespersons.ListIndex) & ")/10000)"
'TSQL = TSQL & " as Income, BRANCH FROM dbo_trnlogsp WHERE Branch = '" & branch & "' "
'If Left(lstSalespersons.Text, 3) = "ALL" Then
'.MoveFirst
''Test for commission only salespersons in salesperson2
'    If .EOF Then GoTo salesperson2_done
'    TSQL = TSQL & " AND (SalesPerson2 = '" & !slprsnid & "'"
'    .MoveNext
'    Do Until .EOF
'    TSQL = TSQL & " OR Salesperson2 = '" & !slprsnid & "'"
'    .MoveNext
'    Loop
'    TSQL = TSQL & ")"
'    Else
'        'Test for 1 salesperson only
'        TSQL = TSQL & " AND Salesperson2 = '" & Left(lstSalespersons, 3) & "'"
'End If
'salesperson2_done:
'
'TSQL = TSQL & " AND TMInvoiceDate >= #" & thismonthstart & "#" _
'& " AND TMInvoiceDate < #" & thismonthend & "#" _
'& " group by Branch "
'Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot) 'dbSQLPassThrough
'If rsComm.BOF And rsComm.EOF Then
'Else
'    CommissionPayable = CommissionPayable + rsComm!Income
'End If
'
'End With ' rsSalespersons

End Function

Public Function CladdingIncome(ByVal TempBranch As Integer) As Currency

Dim rsCladdingIncome As ADODB.Recordset
Dim wrkSalsTerr As String

CladdingIncome = 0

Set rsCladdingIncome = New ADODB.Recordset
Set rsCladdingIncome.ActiveConnection = TMBInvConnection
Select Case TempBranch
    Case "44"
        TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(BPTheoLinevalGBP) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc FROM trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '" & TempBranch & "'"
        TSQL = TSQL & " OR Branch = '51')"
    Case "15+", "18+"
        TSQL = "SELECT SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1 FROM trnlogsp"
        TSQL = TSQL & " WHERE (Branch = '" & TempBranch & "'"
        TSQL = TSQL & " OR Branch = '51')"
    Case Else
        TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(BPTheoLinevalGBP) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc, Branch FROM trnlogsp"
        TSQL = TSQL & " WHERE Branch = '" & TempBranch & "'"
End Select
TSQL = TSQL & " AND TMInvoiceDate >= '" & thismonthstart & "'"
TSQL = TSQL & " AND TMInvoiceDate < '" & thismonthend & "'"
TSQL = TSQL & " AND (SUBSTRING(AnalysisCode, 1, 1) = 'L'"
TSQL = TSQL & " OR SUBSTRING(AnalysisCode, 1, 2) = 'HC'"
TSQL = TSQL & " OR SUBSTRING(AnalysisCode, 1, 7) = 'WHARDIE')"
Select Case TempBranch
    Case "44", "15+", "18+"
    Case Else
        TSQL = TSQL & " GROUP BY Branch "
End Select
rsCladdingIncome.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

If rsCladdingIncome.EOF And rsCladdingIncome.BOF Then
CladdingIncome = 0
Else
    Select Case TempBranch
        Case "15+", "18+"
            Do While Not rsCladdingIncome.EOF
                wrkSalsTerr = GetSalespersonTerr(Trim(rsCladdingIncome!Salesperson1))
                'debug.print wrkSalsTerr
                If wrkSalsTerr = TempBranch Then
                CladdingIncome = CladdingIncome + LlunNo(rsCladdingIncome!Daily_Sales) - LlunNo(rsCladdingIncome!daily_BP) - LlunNo(rsCladdingIncome!daily_Disc)
                End If
            rsCladdingIncome.MoveNext
            Loop
        Case Else
            CladdingIncome = LlunNo(rsCladdingIncome!Daily_Sales) - LlunNo(rsCladdingIncome!daily_BP) - LlunNo(rsCladdingIncome!daily_Disc)
    End Select
End If
DoEvents

'If rsCladdingIncome.EOF And rsCladdingIncome.BOF Then
'CladdingIncome = 0
'Else
'    CladdingIncome = LlunNo(rsCladdingIncome!Daily_Sales) - LlunNo(rsCladdingIncome!daily_BP) - LlunNo(rsCladdingIncome!daily_Disc)
'End If

End Function

Private Sub cmdAKT_Click()
Dim dtWorkDate As Date

If lstSalespersons.ListIndex = -1 Then Exit Sub

gstrWork = Left(lstSalespersons, 3)

Call UKDateCheck(txtStartDate, dtWorkDate)
If Not OK Then
  MsgBox "Start Date is invalid", , "Cannot calculate daily figures"
  Exit Sub
End If

' dtworkdate is a date type
' TMInvoicedate is the Tax Point Date printed on the invoice

' the end of the range is always 1 day after today
'dtworkdate = DateAdd("d", 1, dtworkdate)
'thismonthend = Format(DateSerial(DatePart("yyyy", dtworkdate), DatePart("m", dtworkdate), DatePart("d", dtworkdate)), "mm/dd/yyyy")
'dtworkdate = DateAdd("d", -1, dtworkdate)

'set creatdt to day after chosen date
dtWorkDate = DateAdd("d", 1, dtWorkDate)
CreatdDt = Format(DateSerial(DatePart("yyyy", dtWorkDate), DatePart("m", dtWorkDate), DatePart("d", dtWorkDate)), "mm/dd/yyyy")
dtWorkDate = DateAdd("d", -1, dtWorkDate)

' set start date for Tax Point Date to first day of chosen month
thismonthstart = Format(DateSerial(DatePart("yyyy", dtWorkDate), DatePart("m", dtWorkDate), 1), "mm/dd/yyyy")

' set end date for Tax Point Date to first day of next month
dtWorkDate = DateAdd("m", 1, dtWorkDate)
thismonthend = Format(DateSerial(DatePart("yyyy", dtWorkDate), DatePart("m", dtWorkDate), 1), "mm/dd/yyyy")

gcurWork = 0

TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * SalesSplit) as Income FROM dbo_trnlogsp" _
        & " WHERE SalesPerson1 = '" & gstrWork & "'"
TSQL = TSQL & " AND TMInvoiceDate >= #" & thismonthstart & "#" _
        & " AND TMInvoiceDate < #" & thismonthend & "#" _
  '      & " group by Branch "

' " AND CREATDDT < #" & CreatdDt & "#" _

Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot) 'dbSQLPassThrough
If IsNull(rsComm!Income) Then
Else
    gcurWork = gcurWork + rsComm!Income
End If

TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (SalesSplit2)) as Income FROM dbo_trnlogsp" _
        & " WHERE SalesPerson2 = '" & gstrWork & "'"
TSQL = TSQL & " AND TMInvoiceDate >= #" & thismonthstart & "#" _
        & " AND TMInvoiceDate < #" & thismonthend & "#" _
    '    & " group by Branch "

' " AND CREATDDT < #" & CreatdDt & "#" _

Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot) 'dbSQLPassThrough
If IsNull(rsComm!Income) Then
Else
    gcurWork = gcurWork + rsComm!Income
End If

TSQL = "SELECT sum((SPLinevalGBP - SPDiscValGBP - bptheolinevalgbp) * (100-SalesSplit-SalesSplit2)) as Income FROM dbo_trnlogsp" _
        & " WHERE SalesPerson3 = '" & gstrWork & "'"
TSQL = TSQL & " AND TMInvoiceDate >= #" & thismonthstart & "#" _
        & " AND TMInvoiceDate < #" & thismonthend & "#" _
    '    & " group by Branch "

' " AND CREATDDT < #" & CreatdDt & "#" _

Set rsComm = dbCM.OpenRecordset(TSQL, dbOpenSnapshot) 'dbSQLPassThrough
If IsNull(rsComm!Income) Then
Else
    gcurWork = gcurWork + rsComm!Income
End If

' now divide by 2 because they only get half the commission
gcurWork = gcurWork / 200

MsgBox gcurWork, , "Commission payable to " & gstrWork

End Sub

Private Sub cmdCalculate_SB_Click()

Dim rsDailySR As ADODB.Recordset
Dim rsLastMonth As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long

Dim dtWorkDate As Date
Dim MonthWanted As Integer
Dim FromCurrent As String
Dim ToCurrent As String
Dim FromPrevious As String
Dim ToPrevious As String
Dim StartRow As Long
Dim MonthAdd As Long

Dim ST2 As Currency
Dim ST3 As Currency
Dim ST4 As Currency
Dim ST5 As Currency
Dim ST6 As Currency
Dim ST7 As Currency
Dim ST8 As Currency
Dim ST9 As Currency

Dim GT2 As Currency
Dim GT3 As Currency
Dim GT4 As Currency
Dim GT5 As Currency
Dim GT6 As Currency
Dim GT7 As Currency
Dim GT8 As Currency
Dim GT9 As Currency

Dim wrkTurnover As Currency
Dim wrkIncome As Currency
Dim wrkCladdingIncome As Currency
Dim wrkCommission As Currency
Dim wrkCommPerc As Currency

WhichDSR = "DSR"

Screen.MousePointer = 11
DoEvents

Grid1.Visible = True
DoEvents

Call GridHeaders

'Set screen variables
txtProgress = "Selecting Invoice Details...."
txtProgress.Visible = True
Screen.MousePointer = vbHourglass

'set date variables
'lblDailySalesDate = txtStartDate.Text
Call UKDateCheck(txtStartDate, dtWorkDate)
If Not OK Then
MsgBox "Start Date is invalid", , "Cannot calculate daily figures"
Exit Sub
End If

' now set month wanted
If Not OptThisMonth Then
'dtWorkDate = DateAdd("m", -1, dtWorkDate)
MonthAdd = -1
MonthWanted = Month(DateAdd("m", -1, dtWorkDate))
Else
    MonthAdd = 0
    MonthWanted = Month(dtWorkDate)
End If
'Label20.Caption = Format(dtWorkDate, "mmm") & " Invoices"

'Grid1.TextMatrix(0, 2) = Format(dtWorkDate, "mmm") & " Invoices"
Grid1.TextMatrix(1, 2) = Format(dtWorkDate, "DD/MM/YYYY")
'Grid1.TextMatrix(1, 2) = Format(DateAdd("m", MonthAdd, dtWorkDate), "DD/MM/YYYY")
Grid1.TextMatrix(1, 3) = Format(dtWorkDate, "DD/MM/YYYY") '"MMM YYYY"
Grid1.TextMatrix(1, 4) = Format(dtWorkDate, "DD/MM/YYYY") '"MMM YYYY"
Grid1.TextMatrix(1, 5) = Format(dtWorkDate, "DD/MM/YYYY") '"MMM YYYY"
Grid1.TextMatrix(1, 6) = Format(dtWorkDate, "DD/MM/YYYY") '"MMM YYYY"
Grid1.TextMatrix(1, 7) = Format(DateAdd("yyyy", -1, dtWorkDate), "DD/MM/YYYY") '"MMM YYYY"
Grid1.TextMatrix(1, 8) = Format(DateAdd("yyyy", -1, DateAdd("m", MonthAdd, dtWorkDate)), "MMM YYYY")
Grid1.TextMatrix(1, 9) = Format(DateAdd("m", -1, DateAdd("m", MonthAdd, dtWorkDate)), "MMM YYYY")
'ANTICIPATED INCOME
Grid1.TextMatrix(1, 10) = Format(DateAdd("m", MonthAdd, dtWorkDate), "MMM YYYY")
Grid1.TextMatrix(1, 11) = Format(DateAdd("m", MonthAdd, dtWorkDate), "MMM YYYY")
Grid1.TextMatrix(1, 12) = Format(DateAdd("m", MonthAdd, dtWorkDate), "MMM YYYY")
DoEvents

ST2 = 0
ST3 = 0
ST4 = 0
ST5 = 0
ST6 = 0
ST7 = 0
ST8 = 0
ST9 = 0
DoEvents

GT2 = 0
GT3 = 0
GT4 = 0
GT5 = 0
GT6 = 0
GT7 = 0
GT8 = 0
GT9 = 0
DoEvents

For WhichRow = 2 To Grid1.Rows - 1

    If Grid1.TextMatrix(WhichRow, 0) = "ST" Then
    Grid1.Row = WhichRow
    Grid1.Col = 2
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 2) = Format(ST2, "#,###")
    GT2 = GT2 + ST2
    ST2 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 3
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 3) = Format(ST3, "#,###")
    GT3 = GT3 + ST3
    ST3 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 4
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 4) = Format(ST4, "#,###")
    GT4 = GT4 + ST4
    ST4 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 5
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 5) = Format(ST5, "#,###")
    GT5 = GT5 + ST5
    ST5 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 6
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 6) = Format(ST6, "#,###")
    GT6 = GT6 + ST6
    ST6 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 7
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 7) = Format(ST7, "#,###")
    GT7 = GT7 + ST7
    ST7 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 8
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 8) = Format(ST8, "#,###")
    GT8 = GT8 + ST8
    ST8 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 9
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 9) = Format(ST9, "#,###")
    GT9 = GT9 + ST9
    ST9 = 0
    GoTo NextRowPlease
    End If
    
    If Grid1.TextMatrix(WhichRow, 0) = "GT" Then
    Grid1.Row = WhichRow
    Grid1.Col = 2
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 2) = Format(GT2, "#,###")
    GT2 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 3
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 3) = Format(GT3, "#,###")
    GT3 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 4
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 4) = Format(GT4, "#,###")
    GT4 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 5
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 5) = Format(GT5, "#,###")
    GT5 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 6
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 6) = Format(GT6, "#,###")
    GT6 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 7
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 7) = Format(GT7, "#,###")
    GT7 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 8
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 8) = Format(GT8, "#,###")
    GT8 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 9
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 9) = Format(GT9, "#,###")
    GT9 = 0
    GoTo FinishItOffNicely
    End If
    
    
    If Int(LlunNo(Grid1.TextMatrix(WhichRow, 0))) > 10 Then
        'DAY INVOICE COUNT ###################################################################################################################################################################
        'THIS WAS LABELLED AS INVOICE COUNT - IS IN FACT VALUE OF INVOICES FOR THE DAY
        FromCurrent = Format(dtWorkDate, "DD/MM/YYYY")
        ToCurrent = Format(DateAdd("d", 1, dtWorkDate), "DD/MM/YYYY")
        MonthWanted = Month(DateAdd("m", MonthAdd, FromCurrent))
        
        thismonthstart = Format(FromCurrent, "MM/DD/YYYY")
        thismonthend = Format(ToCurrent, "MM/DD/YYYY")
        
        Set rsDailySR = New ADODB.Recordset
        Set rsDailySR.ActiveConnection = TMBInvConnection
        Select Case Grid1.TextMatrix(WhichRow, 0)
            Case "44"
                TSQL = "SELECT SPLinevalGBP as Daily_Sales, OrderNo, SalesPerson1, SalesPerson2, SalesPerson3 FROM trnlogsp"
                'TSQL = "SELECT COUNT(DISTINCT TMInvoiceNo) as Daily_Sales FROM trnlogsp"
                TSQL = TSQL & " WHERE (Branch = '44'"
                TSQL = TSQL & " OR Branch = '51')"
'            Case "52"
'                TSQL = "SELECT SPLinevalGBP as Daily_Sales, SalesPerson1 FROM trnlogsp"
'                'TSQL = "SELECT COUNT(DISTINCT TMInvoiceNo) as Daily_Sales FROM trnlogsp"
'                TSQL = TSQL & " WHERE (Branch = '52'"
'                TSQL = TSQL & " OR Branch = '30')"
            Case "15+", "18+"
                TSQL = "SELECT SPLinevalGBP as Daily_Sales, OrderNo, SalesPerson1, SalesPerson2, SalesPerson3 FROM trnlogsp"
                'TSQL = "SELECT OrderNo, TMInvoiceNo, SalesPerson1, SalesPerson2, SalesPerson3  FROM trnlogsp"
                TSQL = TSQL & " WHERE (Branch = '44'"
                TSQL = TSQL & " OR Branch = '51')"
            Case "17+", "52+", "36+"
                TSQL = "SELECT SPLinevalGBP as Daily_Sales, OrderNo, SalesPerson1, SalesPerson2, SalesPerson3 FROM trnlogsp"
                'TSQL = "SELECT OrderNo, TMInvoiceNo, SalesPerson1, SalesPerson2, SalesPerson3  FROM trnlogsp"
                TSQL = TSQL & " WHERE (Branch = '30'"
                TSQL = TSQL & " OR Branch = '37')"
            Case "21+", "22+"
                TSQL = "SELECT SPLinevalGBP as Daily_Sales, OrderNo, SalesPerson1, SalesPerson2, SalesPerson3 FROM trnlogsp"
                'TSQL = "SELECT OrderNo, TMInvoiceNo, SalesPerson1, SalesPerson2, SalesPerson3  FROM trnlogsp"
                TSQL = TSQL & " WHERE Branch = '47'"
            Case "25+", "29+"
                TSQL = "SELECT SPLinevalGBP as Daily_Sales, OrderNo, SalesPerson1, SalesPerson2, SalesPerson3 FROM trnlogsp"
                'TSQL = "SELECT OrderNo, TMInvoiceNo, SalesPerson1, SalesPerson2, SalesPerson3  FROM trnlogsp"
                TSQL = TSQL & " WHERE Branch = '42'"
            Case Else
                TSQL = "SELECT SUM(SPLinevalGBP) as Daily_Sales FROM trnlogsp"
                'TSQL = "SELECT COUNT(DISTINCT TMInvoiceNo) as Daily_Sales FROM trnlogsp"
                TSQL = TSQL & " WHERE Branch = '" & Grid1.TextMatrix(WhichRow, 0) & "'"
        End Select
        TSQL = TSQL & " AND MONTH(TMInvoiceDate) = " & MonthWanted
        TSQL = TSQL & " AND CreatdDt >= '" & thismonthstart & "'"
        TSQL = TSQL & " AND CreatdDt < '" & thismonthend & "'"
        rsDailySR.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        DoEvents
        
        If rsDailySR.EOF And rsDailySR.BOF Then 'Or IsNull(rsDailySR!Daily_Sales) Then
        Grid1.TextMatrix(WhichRow, 2) = "0"
        ST2 = ST2 + 0 'Grid1.TextMatrix(WhichRow - 1, 2)
        Else
            Select Case Grid1.TextMatrix(WhichRow, 0)
                'SPLIT BRANCHES
                Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+", "36+"
                    Dim wrkInvoiceNo As String
                    Dim wrkInvoiceCount As Long
                    Dim wrkSalsTerr As String
                    Dim wrkInvoiceTotal As Currency
                    wrkInvoiceNo = ""
                    wrkInvoiceCount = 0
                    wrkInvoiceTotal = 0
                    Do While Not rsDailySR.EOF
                        'GET THE SALES TERRITORY FOR SALESPERSON 1
                        wrkSalsTerr = GetSalespersonTerr(Trim(rsDailySR!Salesperson1))
                        'debug.print wrkSalsTerr
                        'IF THE SALESTERRITORY DOES NOT MATCH ONE OF THE SPLIT BRANCHES SHOW AN ERROR AND EXIT
                        Select Case Grid1.TextMatrix(WhichRow, 0)
                            Case "15+", "18+"
                                If wrkSalsTerr <> "15" And wrkSalsTerr <> "18" Then
                                MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(rsDailySR!Orderno) & Chr(10) & Chr(10) & Trim(rsDailySR!Salesperson1) & " / " & Trim(rsDailySR!Salesperson2) & " / " & Trim(rsDailySR!Salesperson3), vbCritical, "Please note...."
                                'Exit Sub
                                End If
                            Case "17+", "52+", "36+"
                                If wrkSalsTerr <> "17" And wrkSalsTerr <> "52" And wrkSalsTerr <> "36" Then
                                MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(rsDailySR!Orderno) & Chr(10) & Chr(10) & Trim(rsDailySR!Salesperson1) & " / " & Trim(rsDailySR!Salesperson2) & " / " & Trim(rsDailySR!Salesperson3), vbCritical, "Please note...."
                                'Exit Sub
                                End If
                            Case "21+", "22+"
                                If wrkSalsTerr <> "21" And wrkSalsTerr <> "22" Then
                                MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(rsDailySR!Orderno) & Chr(10) & Chr(10) & Trim(rsDailySR!Salesperson1) & " / " & Trim(rsDailySR!Salesperson2) & " / " & Trim(rsDailySR!Salesperson3), vbCritical, "Please note...."
                                'Exit Sub
                                End If
                            Case "25+", "29+"
                                If wrkSalsTerr <> "25" And wrkSalsTerr <> "29" Then
                                MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(rsDailySR!Orderno) & Chr(10) & Chr(10) & Trim(rsDailySR!Salesperson1) & " / " & Trim(rsDailySR!Salesperson2) & " / " & Trim(rsDailySR!Salesperson3), vbCritical, "Please note...."
                                'Exit Sub
                                End If
                        End Select
                        'THIS COULD POTENTIALLY BE USED TO CHECK ALL SALESPERSONS IN ORDER BUT HOPEFULLY SALESPERSON 1 IS OK
                        'If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
                        'debug.print Trim(rsDailySR!Salesperson1)
                        'Else
                        '    wrkSalsTerr = GetSalespersonTerr(Trim(rsDailySR!Salesperson2))
                        '    If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
                        '    'debug.print Trim(rsDailySR!Salesperson2)
                        '    Else
                        '        wrkSalsTerr = GetSalespersonTerr(Trim(rsDailySR!Salesperson3))
                        '        If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
                        '        'debug.print Trim(rsDailySR!Salesperson3)
                        '        End If
                        '    End If
                        'End If
                        'COUNT THE INVOICES
                        If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
                            'If wrkInvoiceNo = "" Then
                            'wrkInvoiceNo = Trim(rsDailySR!TMInvoiceNo)
                            'wrkInvoiceCount = wrkInvoiceCount + 1
                            'Else
                            '    If Trim(rsDailySR!TMInvoiceNo) <> wrkInvoiceNo Then
                                wrkInvoiceTotal = wrkInvoiceTotal + LlunNo(rsDailySR!Daily_Sales)
                            '    wrkInvoiceNo = Trim(rsDailySR!TMInvoiceNo)
                            '    wrkInvoiceCount = wrkInvoiceCount + 1
                            '    End If
                            'End If
                        End If
                    rsDailySR.MoveNext
                    Loop
                    'DISPLAY THE COUNT
                    Grid1.TextMatrix(WhichRow, 2) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 2))) + wrkInvoiceTotal, "#,###0")
                    If Grid1.RowHeight(WhichRow) <> 0 Then ST2 = ST2 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 2))) + wrkInvoiceTotal)
                    'Grid1.TextMatrix(WhichRow, 2) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 2))) + wrkInvoiceCount, "#,###0")
                    'ST2 = ST2 + wrkInvoiceCount
                'ALL OTHER BRANCHES
                Case Else
                    'DISPLAY THE COUNT
                    Grid1.TextMatrix(WhichRow, 2) = Format(LlunNo(rsDailySR!Daily_Sales), "#,###0")
                    'Select Case Grid1.TextMatrix(WhichRow, 0)
                    '    Case "15", "18", "17", "52", "21", "22", "25", "29"
                    '    Case Else
                            If Grid1.RowHeight(WhichRow) <> 0 Then ST2 = ST2 + LlunNo(rsDailySR!Daily_Sales)
                    'End Select
            End Select
        End If
        DoEvents
        
        Set rsDailySR = Nothing
        DoEvents
    
        'THIS MONTH TURNOVER #################################################################################################################################################################
        FromCurrent = "01/" & Format(DateAdd("m", MonthAdd, dtWorkDate), "MM/YYYY")
        
        ToCurrent = Format(DateAdd("d", 1, dtWorkDate), "DD/MM/YYYY")
        'ToCurrent = Format(DateAdd("m", 1, FromCurrent), "DD/MM/YYYY")
        
        thismonthstart = Format(DateAdd("d", -1, FromCurrent), "MM/DD/YYYY")
        'thismonthend = Format(DateAdd("d", -1, "01/" & Format(DateAdd("m", 2, thismonthstart), "MM/YYYY")), "MM/DD/YYYY")
        
        
        'thismonthend = "03/02/2022" USE THIS FOR RE-RUNNING THE DAILY SALES - THIS ALLOWS YOU TO MANUALLY SET THE END DATE
        
        
        'thismonthstart = Format(FromCurrent, "MM/DD/YYYY")
        'thismonthend = Format(ToCurrent, "MM/DD/YYYY")
        
        'THIS ROUTINE GETS THE INDIVIDUAL TRNLOGSP RECORDS FOR THE SPLIT BRANCHES AND THE SUM FOR ALL OTHERS
        Call TMBcumSelectADO(Grid1.TextMatrix(WhichRow, 0), thismonthstart, thismonthend, MonthWanted)
        With rsCum
            If rsCum.EOF And rsCum.BOF Then
            'Turnover
            Grid1.TextMatrix(WhichRow, 3) = "0"
            ST3 = ST3 + 0
            'Income
            Grid1.TextMatrix(WhichRow, 4) = "0"
            ST4 = ST4 + 0
            'Cladding Income
            Grid1.TextMatrix(WhichRow, 5) = "0"
            ST5 = ST5 + 0
            'Commission
            Grid1.TextMatrix(WhichRow, 6) = "0"
            ST6 = ST6 + 0
            Else
                Select Case Grid1.TextMatrix(WhichRow, 0)
                    'SPLIT BRANCHES
                    Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+", "36+"
                        wrkTurnover = 0
                        wrkIncome = 0
                        wrkCladdingIncome = 0
                        wrkCommission = 0
                        'LOOP THROUGH TRNLOGSP ADDING UP THE VALUES
                        Do While Not .EOF
                            wrkSalsTerr = GetSalespersonTerr(Trim(!Salesperson1))
                            'debug.print wrkSalsTerr
                            'IF THE SALESTERRITORY DOES NOT MATCH ONE OF THE SPLIT BRANCHES SHOW AN ERROR AND EXIT
                            Select Case Grid1.TextMatrix(WhichRow, 0)
                                Case "15+", "18+"
                                    If wrkSalsTerr <> "15" And wrkSalsTerr <> "18" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "17+", "52+", "36+"
                                    If wrkSalsTerr <> "17" And wrkSalsTerr <> "52" And wrkSalsTerr <> "36" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "21+", "22+"
                                    If wrkSalsTerr <> "21" And wrkSalsTerr <> "22" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "25+", "29+"
                                    If wrkSalsTerr <> "25" And wrkSalsTerr <> "29" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                            End Select
                            If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
                            'TURNOVER
                            wrkTurnover = wrkTurnover + LlunNo(!Daily_Sales)
                            'INCOME
                            wrkIncome = wrkIncome + (LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc))
                            'CLADDING INCOME
                            If Left(!analysiscode, 1) = "L" Or Left(!analysiscode, 2) = "HC" Or Left(!analysiscode, 7) = "WHARDIE" Then
                            wrkCladdingIncome = wrkCladdingIncome + wrkIncome
                            End If
                                'COMMISION PAYABLE
                                If Left(lstSalespersons.Text, 3) = "ALL" Then
                                wrkCommPerc = GetSalespersonComm(Trim(!Salesperson1))
                                wrkCommission = wrkCommission + LlunNo((((LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)) * LlunNo(!Salessplit)) * wrkCommPerc) / 10000)
                                wrkCommPerc = GetSalespersonComm(Trim(!Salesperson2))
                                wrkCommission = wrkCommission + LlunNo((((LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)) * LlunNo(!Salessplit2)) * wrkCommPerc) / 10000)
                                wrkCommPerc = GetSalespersonComm(Trim(!Salesperson3))
                                wrkCommission = wrkCommission + (((LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)) * (100 - LlunNo(!Salessplit) - LlunNo(!Salessplit2))) * wrkCommPerc) / 10000
                                Else
                                    If Trim(!Salesperson1) = Left(lstSalespersons, 3) Then
                                    wrkCommPerc = GetSalespersonComm(Trim(!Salesperson1))
                                    wrkCommission = wrkCommission + LlunNo((((LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)) * LlunNo(!Salessplit)) * wrkCommPerc) / 10000)
                                    End If
                                    If Trim(!Salesperson2) = Left(lstSalespersons, 3) Then
                                    wrkCommPerc = GetSalespersonComm(Trim(!Salesperson2))
                                    wrkCommission = wrkCommission + LlunNo((((LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)) * LlunNo(!Salessplit2)) * wrkCommPerc) / 10000)
                                    End If
                                    If Trim(!Salesperson3) = Left(lstSalespersons, 3) Then
                                    wrkCommPerc = GetSalespersonComm(Trim(!Salesperson3))
                                    wrkCommission = wrkCommission + (((LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)) * (100 - LlunNo(!Salessplit) - LlunNo(!Salessplit2))) * wrkCommPerc) / 10000
                                    End If
                                End If
                            End If
                        .MoveNext
                        Loop
                        'Turnover
                        Grid1.TextMatrix(WhichRow, 3) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 3))) + wrkTurnover, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST3 = ST3 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 3))) + wrkTurnover)
                        'Income
                        Grid1.TextMatrix(WhichRow, 4) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 4))) + wrkIncome, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST4 = ST4 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 4))) + wrkIncome)
                        'Cladding Income
                        'wrkCladdingIncome = CladdingIncome(Grid1.TextMatrix(WhichRow, 0))
                        Grid1.TextMatrix(WhichRow, 5) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 5))) + wrkCladdingIncome, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST5 = ST5 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 5))) + wrkCladdingIncome)
                        'Commission
                        'wrkCommission = CommissionPayable(Grid1.TextMatrix(WhichRow, 0))
                        Grid1.TextMatrix(WhichRow, 6) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 6))) + wrkCommission, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST6 = ST6 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 6))) + wrkCommission)
                    'ALL OTHER BRANCHES
                    Case Else
                        'Turnover
                        Grid1.TextMatrix(WhichRow, 3) = Format(!Daily_Sales, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST3 = ST3 + LlunNo(!Daily_Sales)
                        'Income
                        Grid1.TextMatrix(WhichRow, 4) = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST4 = ST4 + LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)
                        'Cladding Income
                        Grid1.TextMatrix(WhichRow, 5) = Format(CladdingIncome(Grid1.TextMatrix(WhichRow, 0)), "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST5 = ST5 + CCur(LlunNo(Grid1.TextMatrix(WhichRow, 5)))
                        'Commission
                        Grid1.TextMatrix(WhichRow, 6) = Format(CommissionPayable(Grid1.TextMatrix(WhichRow, 0)), "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST6 = ST6 + CCur(LlunNo(Grid1.TextMatrix(WhichRow, 6)))
                End Select
            End If
        End With
        DoEvents
        Set rsCum = Nothing
        
'        'LAST MONTH TURNOVER #################################################################################################################################################################
'        FromPrevious = DateAdd("m", -1, FromCurrent)
'        ToPrevious = DateAdd("m", -1, ToCurrent)
'        MonthWanted = Month(FromPrevious)
'
'        thismonthstart = Format(FromPrevious, "MM/DD/YYYY")
'        thismonthend = Format(ToPrevious, "MM/DD/YYYY")
'
'        'THIS ROUTINE GETS THE INDIVIDUAL TRNLOGSP RECORDS FOR THE SPLIT BRANCHES AND THE SUM FOR ALL OTHERS
'        Call TMBcumSelect(Grid1.TextMatrix(WhichRow, 0), thismonthstart, thismonthend, 0)
'        With rsCum
'            If rsCum.EOF And rsCum.BOF Then
'            'Turnover
'            Grid1.TextMatrix(WhichRow, 7) = "0"
'            ST7 = ST7 + 0
'            Else
'                Select Case Grid1.TextMatrix(WhichRow, 0)
'                    'SPLIT BRANCHES
'                    Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+"
'                        wrkTurnover = 0
'                        wrkIncome = 0
'                        wrkCladdingIncome = 0
'                        wrkCommission = 0
'                        'LOOP THROUGH TRNLOGSP ADDING UP THE VALUES
'                        Do While Not .EOF
'                            wrkSalsTerr = GetSalespersonTerr(Trim(!Salesperson1))
'                            'debug.print wrkSalsTerr
'                            'IF THE SALESTERRITORY DOES NOT MATCH ONE OF THE SPLIT BRANCHES SHOW AN ERROR AND EXIT
'                            Select Case Grid1.TextMatrix(WhichRow, 0)
'                                Case "15+", "18+"
'                                    If wrkSalsTerr <> "15" And wrkSalsTerr <> "18" Then
'                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
'                                    'Exit Sub
'                                    End If
'                                Case "17+", "52+"
'                                    If wrkSalsTerr <> "17" And wrkSalsTerr <> "52" Then
'                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
'                                    'Exit Sub
'                                    End If
'                                Case "21+", "22+"
'                                    If wrkSalsTerr <> "21" And wrkSalsTerr <> "22" Then
'                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
'                                    'Exit Sub
'                                    End If
'                                Case "25+", "29+"
'                                    If wrkSalsTerr <> "25" And wrkSalsTerr <> "29" Then
'                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
'                                    'Exit Sub
'                                    End If
'                            End Select
'                            If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
'                            'TURNOVER
'                            wrkTurnover = wrkTurnover + LlunNo(!Daily_Sales)
'                            'INCOME
'                            'wrkIncome = wrkIncome + LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)
'                            'CLADDING INCOME
'                            'If Left(!analysiscode, 1) = "L" Or Left(!analysiscode, 2) = "HC" Or Left(!analysiscode, 7) = "WHARDIE" Then
'                            'wrkCladdingIncome = wrkCladdingIncome + wrkIncome
'                            'End If
'                            'COMMISION PAYABLE
'                            'wrkCommPerc = GetSalespersonComm(Trim(!Salesperson1))
'                            'debug.print wrkSalsTerr
'                            'wrkCommission = wrkCommission + (wrkIncome * (wrkCommPerc / 10000))
'                            'wrkCommPerc = GetSalespersonComm(Trim(!Salesperson2))
'                            'debug.print wrkSalsTerr
'                            'wrkCommission = wrkCommission + (wrkIncome * (wrkCommPerc / 10000))
'                            'wrkCommPerc = GetSalespersonComm(Trim(!Salesperson3))
'                            'debug.print wrkSalsTerr
'                            'wrkCommission = wrkCommission + (wrkIncome * (wrkCommPerc / 10000))
'                            End If
'                        .MoveNext
'                        Loop
'                        'Turnover
'                        Grid1.TextMatrix(WhichRow, 7) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 7))) + wrkTurnover, "#,###0")
'                        If Grid1.RowHeight(WhichRow) <> 0 Then ST7 = ST7 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 7))) + wrkTurnover)
'                    'ALL OTHER BRANCHES
'                    Case Else
'                        'Turnover
'                        Grid1.TextMatrix(WhichRow, 7) = Format(LlunNo(!Daily_Sales), "#,###0") 'Format(!Daily_Sales / 1000, "#,###0")
'                        'Select Case Grid1.TextMatrix(WhichRow, 0)
'                        '    Case "15", "18", "17", "52", "21", "22", "25", "29"
'                        '    Case Else
'                                If Grid1.RowHeight(WhichRow) <> 0 Then ST7 = ST7 + LlunNo(!Daily_Sales) '/ 1000
'                        'End Select
'                End Select
'            End If
'        End With
'        DoEvents
'        Set rsCum = Nothing
'
''        Set rsLastMonth = New adodb.Recordset
''        Set rsLastMonth.ActiveConnection = TMBInvConnection
''        'TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch FROM trnlogsp"
''            If Grid1.TextMatrix(WhichRow, 0) = "44" Then
''            TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales FROM trnlogsp"
''            TSQL = TSQL & " WHERE (Branch = '" & Grid1.TextMatrix(WhichRow, 0) & "'"
''            TSQL = TSQL & " OR Branch = '51')"
''            Else
''                TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch FROM trnlogsp"
''                TSQL = TSQL & " WHERE Branch = '" & Grid1.TextMatrix(WhichRow, 0) & "'"
''            End If
''        TSQL = TSQL & " AND TMInvoiceDate >= '" & Format(FromPrevious, "MM/DD/YYYY") & "'"
''        TSQL = TSQL & " AND TMInvoiceDate < '" & Format(ToPrevious, "MM/DD/YYYY") & "'"
''            If Grid1.TextMatrix(WhichRow, 0) = "44" Then
''            Else
''                TSQL = TSQL & " GROUP BY Branch "
''            End If
''        rsLastMonth.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
''        If rsLastMonth.EOF And rsLastMonth.BOF Then
''        Grid1.TextMatrix(WhichRow, 7) = "0"
''        ST7 = ST7 + 0
''        Else
''            Grid1.TextMatrix(WhichRow, 7) = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
''            ST7 = ST7 + rsLastMonth!Daily_Sales / 1000
''        End If
''        DoEvents
''        Set rsLastMonth = Nothing
''        DoEvents

        'THIS MONTH TURNOVER - LAST YEAR - TO DATE ###########################################################################################################################################
        FromCurrent = "01/" & Format(DateAdd("m", MonthAdd, dtWorkDate), "MM/YYYY")
        ToCurrent = Format(DateAdd("d", 1, dtWorkDate), "DD/MM/YYYY")
        
        thismonthstart = Format(FromCurrent, "MM/DD/YYYY")
        thismonthend = Format(ToCurrent, "MM/DD/YYYY")
        
        thismonthstart = Format(DateAdd("yyyy", -1, FromCurrent), "MM/DD/YYYY")
        thismonthend = Format(DateAdd("yyyy", -1, ToCurrent), "MM/DD/YYYY")
        
        'THIS ROUTINE GETS THE INDIVIDUAL TRNLOGSP RECORDS FOR THE SPLIT BRANCHES AND THE SUM FOR ALL OTHERS
        Set rsCum = New ADODB.Recordset
        Set rsCum.ActiveConnection = TMBInvConnection
        Select Case Grid1.TextMatrix(WhichRow, 0)
            Case "44"
                TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(BPTheoLinevalGBP) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc"
                TSQL = TSQL & " FROM trnlogsp"
                TSQL = TSQL & " WHERE (Branch = '44'"
                TSQL = TSQL & " OR Branch = '51')"
'            Case "52"
'                TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(BPTheoLinevalGBP) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc"
'                TSQL = TSQL & " FROM trnlogsp"
'                TSQL = TSQL & " WHERE (Branch = '52'"
'                TSQL = TSQL & " OR Branch = '30')"
            Case "15+", "18+"
                TSQL = "SELECT OrderNo, SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1, SalesPerson2, SalesPerson3, salesSplit, salesSplit2, AnalysisCode"
                TSQL = TSQL & " FROM trnlogsp"
                TSQL = TSQL & " WHERE (Branch = '44'"
                TSQL = TSQL & " OR Branch = '51')"
            Case "17+", "52+", "36+"
                TSQL = "SELECT OrderNo, SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1, SalesPerson2, SalesPerson3, salesSplit, salesSplit2, AnalysisCode"
                TSQL = TSQL & " FROM trnlogsp"
                TSQL = TSQL & " WHERE (Branch = '30'"
                TSQL = TSQL & " OR Branch = '37')"
            Case "21+", "22+"
                TSQL = "SELECT OrderNo, SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1, SalesPerson2, SalesPerson3, salesSplit, salesSplit2, AnalysisCode"
                TSQL = TSQL & " FROM trnlogsp"
                TSQL = TSQL & " WHERE Branch = '47'"
            Case "25+", "29+"
                TSQL = "SELECT OrderNo, SPLinevalGBP as Daily_Sales, BPTheoLinevalGBP as Daily_BP, SPDiscValGBP as Daily_Disc, SalesPerson1, SalesPerson2, SalesPerson3, salesSplit, salesSplit2, AnalysisCode"
                TSQL = TSQL & " FROM trnlogsp"
                TSQL = TSQL & " WHERE Branch = '42'"
            Case Else
                TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales,sum(BPTheoLinevalGBP) as Daily_BP, sum(SPDiscValGBP) as Daily_Disc, Branch"
                TSQL = TSQL & " FROM trnlogsp"
                TSQL = TSQL & " WHERE Branch = '" & Grid1.TextMatrix(WhichRow, 0) & "'"
        End Select
        TSQL = TSQL & " AND MONTH(TMInvoiceDate) = " & MonthWanted
        TSQL = TSQL & " AND CreatdDt >= '" & thismonthstart & "'"
        TSQL = TSQL & " AND CreatdDt < '" & thismonthend & "'"
        'TSQL = TSQL & " AND TMInvoiceDate >= #" & TempFrom & "#"
        'TSQL = TSQL & " AND TMInvoiceDate < #" & TempTO & "#"
        Select Case Grid1.TextMatrix(WhichRow, 0)
            Case "44"
            Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+", "36+"
                TSQL = TSQL & " ORDER BY OrderNo ASC"
            Case Else
                TSQL = TSQL & " GROUP BY Branch"
        End Select
        rsCum.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        'Set rsCum = dbCM.OpenRecordset(TSQL, dbOpenSnapshot) 'dbSQLPassThrough
        DoEvents

        'Call TMBcumSelect(Grid1.TextMatrix(WhichRow, 0), thismonthstart, thismonthend, 0)
        With rsCum
            If rsCum.EOF And rsCum.BOF Then
            Grid1.TextMatrix(WhichRow, 7) = "0"
            ST7 = ST7 + 0
            Else
                Select Case Grid1.TextMatrix(WhichRow, 0)
                    'SPLIT BRANCHES
                    Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+", "36+"
                        wrkTurnover = 0
                        'LOOP THROUGH TRNLOGSP ADDING UP THE VALUES
                        Do While Not .EOF
                            wrkSalsTerr = GetSalespersonTerr(Trim(!Salesperson1))
                            'debug.print wrkSalsTerr
                            'IF THE SALESTERRITORY DOES NOT MATCH ONE OF THE SPLIT BRANCHES SHOW AN ERROR AND EXIT
                            Select Case Grid1.TextMatrix(WhichRow, 0)
                                Case "15+", "18+"
                                    If wrkSalsTerr <> "15" And wrkSalsTerr <> "18" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "17+", "52+", "36+"
                                    If wrkSalsTerr <> "17" And wrkSalsTerr <> "52" And wrkSalsTerr <> "36" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "21+", "22+"
                                    If wrkSalsTerr <> "21" And wrkSalsTerr <> "22" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "25+", "29+"
                                    If wrkSalsTerr <> "25" And wrkSalsTerr <> "29" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                            End Select
                            If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
                            wrkTurnover = wrkTurnover + LlunNo(!Daily_Sales)
                            End If
                        .MoveNext
                        Loop
                        Grid1.TextMatrix(WhichRow, 7) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 7))) + wrkTurnover, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST7 = ST7 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 7))) + wrkTurnover)
                    'ALL OTHER BRANCHES
                    Case Else
                        Grid1.TextMatrix(WhichRow, 7) = Format(!Daily_Sales, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST7 = ST7 + LlunNo(!Daily_Sales)
                End Select
            End If
        End With
        DoEvents
        Set rsCum = Nothing
        
        'THIS MONTH TURNOVER - LAST YEAR - TOTAL #############################################################################################################################################
        FromCurrent = DateAdd("yyyy", -1, FromCurrent)
        ToCurrent = Format(DateAdd("m", 1, FromCurrent), "DD/MM/YYYY")
        
        thismonthstart = Format(DateAdd("d", -1, FromCurrent), "MM/DD/YYYY")
        thismonthend = Format(DateAdd("d", -1, ToCurrent), "MM/DD/YYYY")
        
        'THIS ROUTINE GETS THE INDIVIDUAL TRNLOGSP RECORDS FOR THE SPLIT BRANCHES AND THE SUM FOR ALL OTHERS
        Call TMBcumSelectADO(Grid1.TextMatrix(WhichRow, 0), thismonthstart, thismonthend, 0)
        With rsCum
            If rsCum.EOF And rsCum.BOF Then
            Grid1.TextMatrix(WhichRow, 8) = "0"
            ST8 = ST8 + 0
            Else
                Select Case Grid1.TextMatrix(WhichRow, 0)
                    'SPLIT BRANCHES
                    Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+", "36+"
                        wrkTurnover = 0
                        'LOOP THROUGH TRNLOGSP ADDING UP THE VALUES
                        Do While Not .EOF
                            wrkSalsTerr = GetSalespersonTerr(Trim(!Salesperson1))
                            'debug.print wrkSalsTerr
                            'IF THE SALESTERRITORY DOES NOT MATCH ONE OF THE SPLIT BRANCHES SHOW AN ERROR AND EXIT
                            Select Case Grid1.TextMatrix(WhichRow, 0)
                                Case "15+", "18+"
                                    If wrkSalsTerr <> "15" And wrkSalsTerr <> "18" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!TMInvoiceNo) & " (" & Format(!TMInvoiceDate, "DD/MM/YYYY") & ")" & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "17+", "52+", "36+"
                                    If wrkSalsTerr <> "17" And wrkSalsTerr <> "52" And wrkSalsTerr <> "36" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!TMInvoiceNo) & " (" & Format(!TMInvoiceDate, "DD/MM/YYYY") & ")" & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "21+", "22+"
                                    If wrkSalsTerr <> "21" And wrkSalsTerr <> "22" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!TMInvoiceNo) & " (" & Format(!TMInvoiceDate, "DD/MM/YYYY") & ")" & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "25+", "29+"
                                    If wrkSalsTerr <> "25" And wrkSalsTerr <> "29" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!TMInvoiceNo) & " (" & Format(!TMInvoiceDate, "DD/MM/YYYY") & ")" & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                            End Select
                            If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
                            wrkTurnover = wrkTurnover + LlunNo(!Daily_Sales)
                            End If
                        .MoveNext
                        Loop
                        Grid1.TextMatrix(WhichRow, 8) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 8))) + wrkTurnover, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST8 = ST8 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 8))) + wrkTurnover)
                    'ALL OTHER BRANCHES
                    Case Else
                        Grid1.TextMatrix(WhichRow, 8) = Format(!Daily_Sales, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST8 = ST8 + LlunNo(!Daily_Sales)
                End Select
            End If
        End With
        DoEvents
        Set rsCum = Nothing
        
        'LAST MONTH TURNOVER - TOTAL #########################################################################################################################################################
        FromCurrent = "01/" & Format(DateAdd("m", MonthAdd - 1, dtWorkDate), "MM/YYYY")
        ToCurrent = "01/" & Format(DateAdd("m", MonthAdd, dtWorkDate), "MM/YYYY")
        
        thismonthstart = Format(DateAdd("d", -1, FromCurrent), "MM/DD/YYYY")
        thismonthend = Format(DateAdd("d", -1, ToCurrent), "MM/DD/YYYY")
        
        'THIS ROUTINE GETS THE INDIVIDUAL TRNLOGSP RECORDS FOR THE SPLIT BRANCHES AND THE SUM FOR ALL OTHERS
        Call TMBcumSelectADO(Grid1.TextMatrix(WhichRow, 0), thismonthstart, thismonthend, 0)
        With rsCum
            If rsCum.EOF And rsCum.BOF Then
            Grid1.TextMatrix(WhichRow, 9) = "0"
            ST9 = ST9 + 0
            Else
                Select Case Grid1.TextMatrix(WhichRow, 0)
                    'SPLIT BRANCHES
                    Case "15+", "18+", "17+", "52+", "21+", "22+", "25+", "29+", "36+"
                        wrkTurnover = 0
                        'LOOP THROUGH TRNLOGSP ADDING UP THE VALUES
                        Do While Not .EOF
                            wrkSalsTerr = GetSalespersonTerr(Trim(!Salesperson1))
                            'debug.print wrkSalsTerr
                            'IF THE SALESTERRITORY DOES NOT MATCH ONE OF THE SPLIT BRANCHES SHOW AN ERROR AND EXIT
                            Select Case Grid1.TextMatrix(WhichRow, 0)
                                Case "15+", "18+"
                                    If wrkSalsTerr <> "15" And wrkSalsTerr <> "18" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "17+", "52+", "36+"
                                    If wrkSalsTerr <> "17" And wrkSalsTerr <> "52" And wrkSalsTerr <> "36" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "21+", "22+"
                                    If wrkSalsTerr <> "21" And wrkSalsTerr <> "22" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                                Case "25+", "29+"
                                    If wrkSalsTerr <> "25" And wrkSalsTerr <> "29" Then
                                    MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "There has been a problem splitting a branch and cannot continue, please speak to IT." & Chr(10) & Chr(10) & Trim(!Orderno) & Chr(10) & Chr(10) & Trim(!Salesperson1) & " / " & Trim(!Salesperson2) & " / " & Trim(!Salesperson3), vbCritical, "Please note...."
                                    'Exit Sub
                                    End If
                            End Select
                            If wrkSalsTerr = Left(Grid1.TextMatrix(WhichRow, 0), 2) Then
                            wrkTurnover = wrkTurnover + LlunNo(!Daily_Sales)
                            End If
                        .MoveNext
                        Loop
                        Grid1.TextMatrix(WhichRow, 9) = Format(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 9))) + wrkTurnover, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST9 = ST9 + LlunNo(CCur(LlunNo(Grid1.TextMatrix(WhichRow - 1, 9))) + wrkTurnover)
                    'ALL OTHER BRANCHES
                    Case Else
                        Grid1.TextMatrix(WhichRow, 9) = Format(!Daily_Sales, "#,###0")
                        If Grid1.RowHeight(WhichRow) <> 0 Then ST9 = ST9 + LlunNo(!Daily_Sales)
                End Select
            End If
        End With
        DoEvents
        Set rsCum = Nothing
    End If
NextRowPlease:
Next WhichRow

'ANTICIPATED INCOME - START #############################################################################################################################################################
Dim StoreBranch As String
Dim rsIFNewTRNLOGSP As ADODB.Recordset
Dim SQL As String
Dim StartDate As String
Dim EndDate As String
Dim rsIFNewCALLOFFS As ADODB.Recordset
Dim Total1 As Currency
Dim Total2 As Currency
Dim Total3 As Currency
Dim InvoicedTotal As Currency
Dim UninvoicedTotal As Currency
Dim InvoicedTotalLessCommission As Currency
Dim UninvoicedTotalLessCommission As Currency
Dim InvoicedTotalCL As Currency
Dim UninvoicedTotalCL As Currency
'Dim IsCladding As String
Dim rsIFNewCOMMISSION As ADODB.Recordset
Dim TempInvoicedTotal As Currency
Dim TempInvoicedTotalCL As Currency
Dim TempInvoicedTotalLessCommission As Currency
Dim rsIFNewSALESPERSON As ADODB.Recordset
'Dim NetSP As Currency
'Dim BP As Currency
Dim TempUninvoicedTotal As Currency
Dim TempUninvoicedTotalCL As Currency
Dim TempUninvoicedTotalLessCommission As Currency

Dim AI_Date As String

'AI_Date = DateAdd("d", -1, DateAdd("m", 1, "01/" & Format(txtStartDate, "MM/YYYY")))
'
'startDate = "01/" & Format(txtStartDate, "MM/YYYY")
'EndDate = Format(DateAdd("d", -1, DateAdd("m", 1, "01/" & Format(txtStartDate, "MM/YYYY"))), "DD/MM/YYYY")
'DoEvents

'debug.print "01/" & Format(DateAdd("m", MonthAdd, dtWorkDate), "MM/YYYY")
StartDate = "01/" & Format(DateAdd("m", MonthAdd, dtWorkDate), "MM/YYYY")

'debug.print DateAdd("d", -1, "01/" & Format(DateAdd("m", MonthAdd + 1, dtWorkDate), "MM/YYYY"))
EndDate = DateAdd("d", -1, "01/" & Format(DateAdd("m", MonthAdd + 1, dtWorkDate), "MM/YYYY"))

FromCurrent = "01/" & Format(DateAdd("m", MonthAdd - 1, dtWorkDate), "MM/YYYY")
ToCurrent = "01/" & Format(DateAdd("m", MonthAdd, dtWorkDate), "MM/YYYY")
'
'thismonthstart = Format(FromCurrent, "MM/DD/YYYY")
'thismonthend = Format(ToCurrent, "MM/DD/YYYY")




For WhichRow = 2 To Grid1.Rows - 1

    StoreBranch = Grid1.TextMatrix(WhichRow, 0)
    DoEvents

    'CHECK FOR SPLIT BRANCH ERRORS - INVOICES
    Select Case StoreBranch
        Case 15, 18, 17, 52, 21, 22, 25, 29, 36
            Set rsIFNewTRNLOGSP = New ADODB.Recordset
            'Set rsIFNewTRNLOGSP.ActiveConnection = TMBInvConnection
            rsIFNewTRNLOGSP.CursorLocation = adUseClient
            SQL = "SELECT OrderNo, TMInvoiceNo, BPTheoLinevalGBP, SPLinevalGBP, SPDiscValGBP, salesSplit, salesSplit2, SalesPerson1, SalesPerson2, SalesPerson3, AnalysisCode FROM trnlogsp"
            SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson1 = RM00301.SLPRSNID"
            Select Case StoreBranch
                Case 15, 18
                    SQL = SQL & " WHERE Branch = '44' AND SALSTERR <> '15' AND SALSTERR <> '18'"
                Case 17, 52, 36
                    SQL = SQL & " WHERE Branch = '37' AND SALSTERR <> '17' AND SALSTERR <> '52' AND SALSTERR <> '36'"
                Case 21, 22
                    SQL = SQL & " WHERE Branch = '47' AND SALSTERR <> '21' AND SALSTERR <> '22'"
                Case 25, 29
                    SQL = SQL & " WHERE Branch = '42' AND SALSTERR <> '25' AND SALSTERR <> '29'"
            End Select
            SQL = SQL & " AND TMInvoiceDate >= '" & Format(StartDate, "mm/dd/yyyy") & "'"
            SQL = SQL & " AND TMInvoiceDate <= '" & Format(EndDate, "mm/dd/yyyy") & "'"
            SQL = SQL & " ORDER BY Coff_No, Coff_Suffix, OrderNo, Line"
            rsIFNewTRNLOGSP.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
            
            If Not rsIFNewTRNLOGSP.EOF And Not rsIFNewTRNLOGSP.BOF Then
            MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "Invoices found where salesperson 1 cannot be split correctly, please speak to IT.", vbCritical, "Please note...."
            'debug.print rsIFNewTRNLOGSP.RecordCount
            Do While Not rsIFNewTRNLOGSP.EOF
                'debug.print Trim(rsIFNewTRNLOGSP!Orderno) & " - " & Trim(rsIFNewTRNLOGSP!Salesperson1) & " / " & Trim(rsIFNewTRNLOGSP!Salesperson2) & " / " & Trim(rsIFNewTRNLOGSP!Salesperson3)
            rsIFNewTRNLOGSP.MoveNext
            Loop
            Exit Sub
            End If
    End Select
    
    'CHECK FOR SPLIT BRANCH ERRORS - CALL OFFS
    Select Case StoreBranch
        Case 15, 18, 17, 52, 21, 22, 25, 29, 36
            Set rsIFNewCALLOFFS = New ADODB.Recordset
            'Set rsIFNewCALLOFFS.ActiveConnection = TMBInvConnection
            rsIFNewCALLOFFS.CursorLocation = adUseClient
            SQL = "SELECT coff_line.invoiced, coff_line.coff_no, coff_line.coff_suffix, coff_line.orderno, coff_line.line, "
            SQL = SQL & " coff_line.first_invoice, coff_line.inv_date, coff_line.id_tm_cancel, coff_line.date_current, "
            SQL = SQL & " coff_line.del_date, coff_line.qty_current, coff_line.qty_invoiced, coff_line.CreatdDt, "
            SQL = SQL & " coff_header.date_tm_rev, coff_line.orderno, sop_header.salesperson1, sop_header.salesperson2, sop_header.salesperson3"
            SQL = SQL & " FROM ((coff_header"
            SQL = SQL & " INNER JOIN coff_line ON coff_header.branch = coff_line.branch AND coff_header.coff_no = coff_line.coff_no)"
            
            SQL = SQL & " INNER JOIN sop_header ON coff_line.orderno = sop_header.orderno)"
            SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON sop_header.salesperson1 = RM00301.SLPRSNID"
            Select Case StoreBranch
                Case 15, 18
                    SQL = SQL & " WHERE coff_header.branch = '44' AND SALSTERR <> '15' AND SALSTERR <> '18'"
                Case 17, 52, 36
                    SQL = SQL & " WHERE coff_header.branch = '37' AND SALSTERR <> '17' AND SALSTERR <> '52' AND SALSTERR <> '36'"
                Case 21, 22
                    SQL = SQL & " WHERE coff_header.branch = '47' AND SALSTERR <> '21' AND SALSTERR <> '22'"
                Case 25, 29
                    SQL = SQL & " WHERE coff_header.branch = '42' AND SALSTERR <> '25' AND SALSTERR <> '29'"
            End Select
            
            SQL = SQL & " AND coff_header.date_tm_rev >= '" & Format(StartDate, "MM/DD/YYYY") & "'"
            SQL = SQL & " AND coff_header.date_tm_rev <= '" & Format(EndDate, "MM/DD/YYYY") & "'"
            'ADDED ON 22/10/2014 AS INVOICES THAT WERE CREDITED IN FULL STILL HAD THE INVOICED FLAG SET BUT WERE EFFECTIVELY UNINVOICED
            SQL = SQL & " AND coff_line.Complete = 0"
            SQL = SQL & " AND (coff_line.invoiced = 0"
            SQL = SQL & " OR (coff_line.invoiced <> 0 AND (coff_line.qty_invoiced = 0 OR coff_line.qty_invoiced IS NULL)))"
            'SQL = SQL & " AND coff_line.invoiced = 0"
            SQL = SQL & " AND coff_line.id_tm_cancel = ''"
            SQL = SQL & " ORDER BY coff_line.coff_no, coff_line.coff_suffix, coff_line.orderno, coff_line.line"
            rsIFNewCALLOFFS.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
            
            If Not rsIFNewCALLOFFS.EOF And Not rsIFNewCALLOFFS.BOF Then
            MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "Orders found where salesperson 1 cannot be split correctly, please speak to IT.", vbCritical, "Please note...."
            'debug.print rsIFNewCALLOFFS.RecordCount
            Do While Not rsIFNewCALLOFFS.EOF
                'debug.print Trim(rsIFNewCALLOFFS!Orderno) & " - " & Trim(rsIFNewCALLOFFS!Salesperson1) & " / " & Trim(rsIFNewCALLOFFS!Salesperson2) & " / " & Trim(rsIFNewCALLOFFS!Salesperson3)
            rsIFNewCALLOFFS.MoveNext
            Loop
            Exit Sub
            End If
    End Select
Next WhichRow

Total1 = 0
Total2 = 0
Total3 = 0

For WhichRow = 2 To Grid1.Rows - 1

    InvoicedTotal = 0
    UninvoicedTotal = 0
    InvoicedTotalLessCommission = 0
    UninvoicedTotalLessCommission = 0
    InvoicedTotalCL = 0
    UninvoicedTotalCL = 0
    DoEvents

    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "" Then GoTo NextRowPleaseAI
    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "01" Then GoTo NextRowPleaseAI
    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "02" Then GoTo NextRowPleaseAI
    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "03" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "17" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "52" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "21" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "22" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "25" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "29" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "15" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "18" Then GoTo NextRowPleaseAI
    'If Trim(Grid1.TextMatrix(WhichRow, 0)) = "36" Then GoTo NextRowPleaseAI

    StoreBranch = Replace(Grid1.TextMatrix(WhichRow, 0), "+", "")
    DoEvents

    Set rsIFNewTRNLOGSP = New ADODB.Recordset
    'Set rsIFNewTRNLOGSP.ActiveConnection = TMBInvConnection
    rsIFNewTRNLOGSP.CursorLocation = adUseClient
    SQL = "SELECT TMInvoiceNo, BPTheoLinevalGBP, SPLinevalGBP, SPDiscValGBP, salesSplit, salesSplit2, SalesPerson1, SalesPerson2, SalesPerson3, AnalysisCode FROM trnlogsp"
    
    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson1 = RM00301.SLPRSNID"
    Select Case StoreBranch
        Case 15, 18
            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (Branch = '44' AND SALSTERR = '" & StoreBranch & "'))"
        Case 17
            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (Branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
        Case 52
            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
            SQL = SQL & " OR Branch = '30'"
            SQL = SQL & " OR (Branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
        Case 36
            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (Branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
        Case 21, 22
            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (Branch = '47' AND SALSTERR = '" & StoreBranch & "'))"
        Case 25, 29
            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (Branch = '42' AND SALSTERR = '" & StoreBranch & "'))"
        Case Else
            SQL = SQL & " WHERE Branch = '" & StoreBranch & "'"
    End Select
    
    SQL = SQL & " AND TMInvoiceDate >= '" & Format(StartDate, "mm/dd/yyyy") & "'"
    SQL = SQL & " AND TMInvoiceDate <= '" & Format(EndDate, "mm/dd/yyyy") & "'"
    SQL = SQL & " ORDER BY Coff_No, Coff_Suffix, OrderNo, Line"
    rsIFNewTRNLOGSP.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    
    Do While Not rsIFNewTRNLOGSP.EOF
    
    If Left(rsIFNewTRNLOGSP!analysiscode, 1) = "L" Or Left(rsIFNewTRNLOGSP!analysiscode, 2) = "HC" Or Left(rsIFNewTRNLOGSP!analysiscode, 7) = "WHARDIE" Then
    IsCladding = True
    Else
        IsCladding = False
    End If
    
    Set rsIFNewCOMMISSION = New ADODB.Recordset
    'Set rsIFNewCOMMISSION.ActiveConnection = TMBConnection
    rsIFNewCOMMISSION.CursorLocation = adUseClient
    SQL = "SELECT SLPRSNID, PHONE3, FAX FROM RM00301"
    SQL = SQL & " WHERE (SLPRSNID = '" & rsIFNewTRNLOGSP!Salesperson1 & "'"
    SQL = SQL & " OR     SLPRSNID = '" & rsIFNewTRNLOGSP!Salesperson2 & "'"
    SQL = SQL & " OR     SLPRSNID = '" & rsIFNewTRNLOGSP!Salesperson3 & "')"
    SQL = SQL & " ORDER BY PHONE3 DESC"
    rsIFNewCOMMISSION.Open SQL, TMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    TempInvoicedTotal = LlunNo(rsIFNewTRNLOGSP!SPLineValGBP) - LlunNo(rsIFNewTRNLOGSP!SPDiscValGBP) - LlunNo(rsIFNewTRNLOGSP!BPTheoLineValGBP)
    If IsCladding = True Then
    TempInvoicedTotalCL = LlunNo(rsIFNewTRNLOGSP!SPLineValGBP) - LlunNo(rsIFNewTRNLOGSP!SPDiscValGBP) - LlunNo(rsIFNewTRNLOGSP!BPTheoLineValGBP)
    Else
        TempInvoicedTotalCL = 0
    End If
            
    If LlunNo(rsIFNewCOMMISSION!PHONE3) <> 0 Then
        If Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson2) Then
        TempInvoicedTotalLessCommission = (TempInvoicedTotal / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
        Else
            If Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewTRNLOGSP!Salesperson2) Then
            TempInvoicedTotalLessCommission = (TempInvoicedTotal / 100) * rsIFNewTRNLOGSP!Salessplit
            TempInvoicedTotalLessCommission = (TempInvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
            TempInvoicedTotalLessCommission = TempInvoicedTotal - TempInvoicedTotalLessCommission
            Else
                If Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewTRNLOGSP!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson2) Then
                TempInvoicedTotalLessCommission = (TempInvoicedTotal / 100) * (rsIFNewTRNLOGSP!Salessplit2)
                TempInvoicedTotalLessCommission = (TempInvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                TempInvoicedTotalLessCommission = TempInvoicedTotal - TempInvoicedTotalLessCommission
                Else
                    If Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewTRNLOGSP!Salesperson2) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson3) Then
                    TempInvoicedTotalLessCommission = (TempInvoicedTotal / 100) * (100 - rsIFNewTRNLOGSP!Salessplit - rsIFNewTRNLOGSP!Salessplit2)
                    TempInvoicedTotalLessCommission = (TempInvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                    TempInvoicedTotalLessCommission = TempInvoicedTotal - TempInvoicedTotalLessCommission
                    End If
                End If
            End If
        End If
    Else
        TempInvoicedTotalLessCommission = TempInvoicedTotal
    End If
    
    InvoicedTotal = InvoicedTotal + TempInvoicedTotal
    InvoicedTotalLessCommission = InvoicedTotalLessCommission + TempInvoicedTotalLessCommission
    If IsCladding = True Then
    InvoicedTotalCL = InvoicedTotalCL + TempInvoicedTotalCL
    Else
        InvoicedTotalCL = InvoicedTotalCL + 0
    End If
    
    rsIFNewTRNLOGSP.MoveNext
    Loop
    
    Set rsIFNewCALLOFFS = New ADODB.Recordset
    'Set rsIFNewCALLOFFS.ActiveConnection = TMBInvConnection
    rsIFNewCALLOFFS.CursorLocation = adUseClient
    SQL = "SELECT coff_line.invoiced, coff_line.coff_no, coff_line.coff_suffix, coff_line.orderno, coff_line.line, "
    SQL = SQL & " coff_line.first_invoice, coff_line.inv_date, coff_line.id_tm_cancel, coff_line.date_current, "
    SQL = SQL & " coff_line.del_date, coff_line.qty_current, coff_line.qty_invoiced, coff_line.CreatdDt, "
    SQL = SQL & " coff_header.date_tm_rev FROM (((coff_line"
    SQL = SQL & " INNER JOIN coff_header ON coff_line.branch = coff_header.branch AND coff_line.coff_no = coff_header.coff_no)"
    SQL = SQL & " INNER JOIN sop_lines ON (coff_line.branch = sop_lines.branch AND coff_line.orderno = sop_lines.orderno AND coff_line.line = sop_lines.line))"
    
    SQL = SQL & " INNER JOIN sop_header ON (coff_line.branch = sop_header.branch AND coff_line.orderno = sop_header.orderno))"
    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON sop_header.salesperson1 = RM00301.SLPRSNID"
    
    'TESTING
    'SQL = SQL & " WHERE (coff_header.branch = '42'"
    'SQL = SQL & " OR coff_header.branch = '25'"
    'SQL = SQL & " OR coff_header.branch = '29')"
    
    Select Case StoreBranch
        Case 15, 18
            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (coff_header.branch = '44' AND SALSTERR = '" & StoreBranch & "'))"
        Case 17
            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (coff_header.branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
        Case 52
            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
            SQL = SQL & " OR coff_header.branch = '30'"
            SQL = SQL & " OR (coff_header.branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
        Case 36
            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (coff_header.branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
        Case 21, 22
            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (coff_header.branch = '47' AND SALSTERR = '" & StoreBranch & "'))"
        Case 25, 29
            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
            SQL = SQL & " OR (coff_header.branch = '42' AND SALSTERR = '" & StoreBranch & "'))"
        Case Else
            SQL = SQL & " WHERE coff_header.branch = '" & StoreBranch & "'"
    End Select
    
    SQL = SQL & " AND coff_header.date_tm_rev >= '" & Format(StartDate, "MM/DD/YYYY") & "'"
    SQL = SQL & " AND coff_header.date_tm_rev <= '" & Format(EndDate, "MM/DD/YYYY") & "'"
    'ADDED ON 22/10/2014 AS INVOICES THAT WERE CREDITED IN FULL STILL HAD THE INVOICED FLAG SET BUT WERE EFFECTIVELY UNINVOICED
    SQL = SQL & " AND coff_line.Complete = 0"
    SQL = SQL & " AND (coff_line.invoiced = 0"
    SQL = SQL & " OR (coff_line.invoiced <> 0 AND (coff_line.qty_invoiced = 0 OR coff_line.qty_invoiced IS NULL)))"
    'SQL = SQL & " AND coff_line.invoiced = 0"
    SQL = SQL & " AND coff_line.id_tm_cancel = ''"
    SQL = SQL & " AND sop_lines.CommentType = 'P'"
    SQL = SQL & " ORDER BY coff_line.coff_no, coff_line.coff_suffix, coff_line.orderno, coff_line.line"
    rsIFNewCALLOFFS.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    
    'debug.print rsIFNewCALLOFFS.RecordCount
    
    Do While Not rsIFNewCALLOFFS.EOF
    
    If rsIFNewCALLOFFS.AbsolutePosition = 1572 Then
    'debug.print rsIFNewCALLOFFS.AbsolutePosition
    End If
    
    Call GetADOSP(StoreBranch, rsIFNewCALLOFFS!Orderno, rsIFNewCALLOFFS!Line, rsIFNewCALLOFFS!date_tm_rev, rsIFNewCALLOFFS!qty_current, False, IsCladding)
    
    Set rsIFNewSALESPERSON = New ADODB.Recordset
    'Set rsIFNewSALESPERSON.ActiveConnection = TMBInvConnection
    rsIFNewSALESPERSON.CursorLocation = adUseClient
    SQL = "SELECT orderno, salesperson1, salesperson2, salesperson3, salesSplit, salesSplit2 FROM sop_header"
    SQL = SQL & " WHERE orderno = '" & rsIFNewCALLOFFS!Orderno & "'"
    rsIFNewSALESPERSON.Open SQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    Set rsIFNewCOMMISSION = New ADODB.Recordset
    'Set rsIFNewCOMMISSION.ActiveConnection = TMBConnection
    rsIFNewCOMMISSION.CursorLocation = adUseClient
    SQL = "SELECT SLPRSNID, PHONE3, FAX FROM RM00301"
    SQL = SQL & " WHERE (SLPRSNID = '" & rsIFNewSALESPERSON!Salesperson1 & "'"
    SQL = SQL & " OR     SLPRSNID = '" & rsIFNewSALESPERSON!Salesperson2 & "'"
    SQL = SQL & " OR     SLPRSNID = '" & rsIFNewSALESPERSON!Salesperson3 & "')"
    SQL = SQL & " ORDER BY PHONE3 DESC"
    rsIFNewCOMMISSION.Open SQL, TMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    TempUninvoicedTotal = (NetSP - BP)
    If IsCladding = "*" Then
    TempUninvoicedTotalCL = (NetSP - BP)
    Else
        TempUninvoicedTotalCL = 0
    End If
            
    If LlunNo(rsIFNewCOMMISSION!PHONE3) <> 0 Then
        If Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson2) Then
        TempUninvoicedTotalLessCommission = (TempUninvoicedTotal / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
        Else
            If Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewSALESPERSON!Salesperson2) Then
            TempUninvoicedTotalLessCommission = (TempUninvoicedTotal / 100) * rsIFNewSALESPERSON!Salessplit
            TempUninvoicedTotalLessCommission = (TempUninvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
            Else
                If Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewSALESPERSON!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson2) Then
                TempUninvoicedTotalLessCommission = (TempUninvoicedTotal / 100) * (rsIFNewSALESPERSON!Salessplit2)
                TempUninvoicedTotalLessCommission = (TempUninvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                Else
                    If Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewSALESPERSON!Salesperson2) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson3) Then
                    TempUninvoicedTotalLessCommission = (TempUninvoicedTotal / 100) * (100 - rsIFNewSALESPERSON!Salessplit - rsIFNewSALESPERSON!Salessplit2)
                    TempUninvoicedTotalLessCommission = (TempUninvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                    End If
                End If
            End If
        End If
    Else
        TempUninvoicedTotalLessCommission = TempUninvoicedTotal
    End If
    
    'debug.print rsIFNewCALLOFFS.AbsolutePosition & " - " & TempUninvoicedTotal & " - " & rsIFNewSALESPERSON!Orderno & " - " & rsIFNewCALLOFFS!coff_no
    
    If TempUninvoicedTotal = 451.3366 Or TempUninvoicedTotal = 430.43 Or TempUninvoicedTotal = 80000 Then
    'debug.print "SIMON"
    End If
    
    UninvoicedTotal = UninvoicedTotal + TempUninvoicedTotal
    UninvoicedTotalLessCommission = UninvoicedTotalLessCommission + TempUninvoicedTotalLessCommission
    If IsCladding = "*" Then
    UninvoicedTotalCL = UninvoicedTotalCL + TempUninvoicedTotalCL
    Else
        UninvoicedTotal = UninvoicedTotal + 0
    End If
    
    'UninvoicedTotal = UninvoicedTotal + (netsp - bp)
    rsIFNewCALLOFFS.MoveNext
    Loop
    
    Grid1.TextMatrix(WhichRow, 10) = Format(InvoicedTotal + UninvoicedTotal, "#,###0")
        Total1 = Total1 + InvoicedTotal + UninvoicedTotal
    Grid1.TextMatrix(WhichRow, 11) = Format(InvoicedTotalLessCommission + UninvoicedTotalLessCommission, "#,###0")
        Total2 = Total2 + InvoicedTotalLessCommission + UninvoicedTotalLessCommission
    Grid1.TextMatrix(WhichRow, 12) = Format(InvoicedTotalCL + UninvoicedTotalCL, "#,###0")
        Total3 = Total3 + InvoicedTotalCL + UninvoicedTotalCL

NextRowPleaseAI:

Next WhichRow

'Grid1.Rows = Grid1.Rows + 2
WhichRow = Grid1.Rows - 1
WhichCol = 10
'Grid1.TextMatrix(WhichRow, 1) = "Total"
Grid1.TextMatrix(WhichRow, WhichCol) = Format(Total1, "#,###0")
    Grid1.Row = WhichRow
    Grid1.Col = WhichCol
    Grid1.CellFontBold = True

WhichCol = 11
Grid1.TextMatrix(WhichRow, 11) = Format(Total2, "#,###0")
    Grid1.Row = WhichRow
    Grid1.Col = WhichCol
    Grid1.CellFontBold = True

WhichCol = 12
Grid1.TextMatrix(WhichRow, 12) = Format(Total3, "#,###0")
    Grid1.Row = WhichRow
    Grid1.Col = WhichCol
    Grid1.CellFontBold = True

'ANTICIPATED INCOME - END ###############################################################################################################################################################

FinishItOffNicely:

cmdPrint.Visible = True
DoEvents

Screen.MousePointer = 1
DoEvents

End Sub

Sub GetADOSP(xbranch As String, xorder As Variant, xorder_line As String, del_date As Variant, qty As Currency, ShowMessage As Boolean, ByRef IsCladding As String)
On Error GoTo CheckError

Dim deliv_date As Date
Dim netd As Currency
Dim netc As Currency
Dim netb As Currency
Dim neth As Currency
Dim nets As Currency

'DoesManufacturedExist = False

If IsNull(del_date) Then
If ShowMessage = True Then MsgBox "Cannot value call-off because date is null on" & xorder & xorder_line, , "GET SP"
Exit Sub
Else
    If Not IsDate(del_date) Then
    If ShowMessage = True Then MsgBox "Cannot value call-off because date is invalid", , "GET SP"
    Exit Sub
    Else
        deliv_date = CDate(del_date)
    End If
End If

Call GetADOOrderHeader(Trim(xbranch), Trim(xorder), adOpenStatic, adLockReadOnly)
'Call orderhead_find(xbranch, xorder, adOpenForwardOnly)
If Not OK Then
MsgBox "ORDER ERROR!" & Chr(10) & Chr(10) & "Cannot find order " & Trim(xorder) & ".", vbExclamation, "Please note...."
Exit Sub
End If

Call GetADOOrderLine(Trim(xbranch), Trim(xorder), Trim(xorder_line), 0, adOpenForwardOnly, adLockReadOnly)
'Call orderline_find(xbranch, xorder, xorder_line, 0, adOpenForwardOnly)
If Not OK Then
MsgBox "ORDER ERROR!" & Chr(10) & Chr(10) & "Cannot find line " & Trim(xorder_line) & " on order " & Trim(xorder) & ".", vbExclamation, "Please note...."
Exit Sub
End If

With rsADOOrderLine 'rsordline
If !date_effective = "01/01/1990" Then GoTo CurrentOrderSP
If Not IsNull(!date_effective) Then GoTo OrderRevisionSP
GoTo CurrentOrderSP

OrderRevisionSP:

If Left(!analysiscode, 1) = "L" Or Left(!analysiscode, 2) = "HC" Or Left(!analysiscode, 7) = "WHARDIE" Then
IsCladding = "*"
Else
    IsCladding = ""
End If

If Format(deliv_date, "yyyymmdd") < Format(!date_effective, "yyyymmdd") Then GoTo GetEarlierRevision

CurrentOrderSP:

'If Not hqversion Then
If IsManufactured(llun(!analysiscode), llun(!prodcode), llun(!sizeshape)) Then DoesManufacturedExist = True
'End If

'If Left(!AnalysisCode, 1) = "L" Or Left(!AnalysisCode, 1) = "HC" Or Left(!AnalysisCode, 7) = "WHARDIE" Then
'IsCladding = "*"
'Else
'    IsCladding = ""
'End If

netd = !GoodsGBP * (100 - !goodsdisc1) * (100 - !goodsdisc2) * (100 - !goodsdisc3) / 1000000
netc = !CraneGBP * (100 - !cranedisc1) * (100 - !cranedisc2) * (100 - !cranedisc3) / 1000000
netb = !BandGBP * (100 - !banddisc1) * (100 - !banddisc2) * (100 - !banddisc3) / 1000000
neth = !HaulGBP * (100 - !hauldisc1) * (100 - !hauldisc2) * (100 - !hauldisc3) / 1000000
nets = !SPGBP * (100 - rsADOOrderHeader!SPdisc) / 100 '!spgbp * (100 - !spdisc) / 100
BP = qtyadj(Trim(!BPper), qty)
BP = (netd * BP) + (netc * BP) + (netb * BP)
BP = BP + ((neth) * qtyadj(Trim(!HaulPer), qty))

BP = BP + LlunNo(!LicenseGBP) * qtyadj(Trim(!LicensePer), qty)
BP = BP + LlunNo(!AgentGBP) * qtyadj(Trim(!AgentPer), qty)

SP = !SPGBP * qtyadj(Trim(!SPPer), qty)
NetSP = nets * qtyadj(Trim(!SPPer), qty)
End With

rsADOOrderHeader.Close
rsADOOrderLine.Close

Exit Sub

GetEarlierRevision:

Call GetADORevision(xbranch, xorder, xorder_line, adOpenForwardOnly, adLockReadOnly)
'Call orderRevision_byorderline(xbranch, xorder, xorder_line, adOpenForwardOnly)
If Not OK Then GoTo CurrentOrderSP

'rsordrevision.MoveLast
RevisionLoop:
'If Trim(rsADORevision!branch) <> Trim(xbranch) Then GoTo CurrentOrderSP
If Trim(rsADORevision!Orderno) <> Trim(xorder) Then GoTo CurrentOrderSP
If Trim(rsADORevision!Line) <> Trim(xorder_line) Then GoTo CurrentOrderSP
If IsNull(rsADORevision!date_effective) Then GoTo SkipFurtherDateChecks
If rsADORevision!date_effective = " " Then GoTo SkipFurtherDateChecks
    If rsADORevision!date_effective <= (deliv_date) Then
SkipFurtherDateChecks:

    If Not HQVersion Then
    If IsManufactured(llun(rsADORevision!analysiscode), llun(rsADORevision!prodcode), llun(rsADORevision!sizeshape)) Then DoesManufacturedExist = True
    End If
    
    netd = rsADORevision("goodsGBP") * (100 - rsADORevision("goodsdisc1")) * (100 - rsADORevision("goodsdisc2")) * (100 - rsADORevision("goodsdisc3")) / 1000000
    netc = rsADORevision("craneGBP") * (100 - rsADORevision("cranedisc1")) * (100 - rsADORevision("cranedisc2")) * (100 - rsADORevision("cranedisc3")) / 1000000
    netb = rsADORevision("bandGBP") * (100 - rsADORevision("banddisc1")) * (100 - rsADORevision("banddisc2")) * (100 - rsADORevision("banddisc3")) / 1000000
    neth = rsADORevision("haulGBP") * (100 - rsADORevision("hauldisc1")) * (100 - rsADORevision("hauldisc2")) * (100 - rsADORevision("hauldisc3")) / 1000000
    nets = rsADORevision("spGBP") * (100 - rsADORevision("spdisc")) / 100
    BP = qtyadj(Trim(rsADORevision("bpper")), qty)
    BP = (netd * BP) + (netc * BP) + (netb * BP)
    BP = BP + ((neth) * qtyadj(Trim(rsADORevision("haulper")), qty))
    
    BP = BP + LlunNo(rsADORevision!LicenseGBP) * qtyadj(Trim(rsADORevision!LicensePer), qty)
    BP = BP + LlunNo(rsADORevision!AgentGBP) * qtyadj(Trim(rsADORevision!AgentPer), qty)
    
    SP = rsADORevision("spGBP") * qtyadj(Trim(rsADORevision("spper")), qty)
    NetSP = nets * qtyadj(Trim(rsADORevision("spper")), qty)
    Exit Sub
    End If
rsADORevision.MoveNext  '.MovePrevious
''DBEngine.Idle dbRefreshCache
''DBEngine.Idle dbFreeLocks
'DoEvents
If rsADORevision.EOF Then GoTo CurrentOrderSP
'If rsADORevision.BOF Then GoTo CurrentOrderSP
GoTo RevisionLoop

Exit Sub

CheckError:

MsgBox ERR & " - " & ERR.Description

End Sub

Public Sub GetADOOrderHeader(ByVal TempBranch As String, ByVal TempOrder As String, ByVal TempType As Integer, ByVal TempLock As Integer)

Dim SQL As String

ProgName = "orderhead_find"

OK = False

Set rsADOOrderHeader = New ADODB.Recordset
'Set rsADOOrderHeader.ActiveConnection = TMBInvConnection
rsADOOrderHeader.CursorLocation = adUseClient
SQL = "SELECT * FROM sop_header"
If Trim(TempBranch) <> "" Then
SQL = SQL & " WHERE orderno = '" & Trim(TempOrder) & "'"
If Not HQVersion Then SQL = SQL & " AND branch = '" & TempBranch & "'"
Else
    SQL = SQL & " WHERE orderno = '" & Trim(TempOrder) & "'"
End If
rsADOOrderHeader.Open SQL, gstrTMBInvConnection, TempType, TempLock, adCmdText

If rsADOOrderHeader.EOF And rsADOOrderHeader.BOF Then Exit Sub

OK = True

End Sub

Public Sub GetADOOrderLine(ByVal TempBranch As String, ByVal TempOrder As String, ByVal TempLine As Long, TempComment As Long, ByVal TempType As Integer, ByVal TempLock As Integer)
On Error GoTo CheckError

Dim SQL As String

ProgName = "orderline_find"

OK = False

Set rsADOOrderLine = New ADODB.Recordset
'Set rsADOOrderLine.ActiveConnection = TMBInvConnection
rsADOOrderLine.CursorLocation = adUseClient
SQL = "SELECT * FROM sop_lines"
If TempBranch <> "" Then
SQL = SQL & " WHERE orderno = '" & Trim(TempOrder) & "'"
Else
    SQL = SQL & " WHERE orderno = '" & Trim(TempOrder) & "'"
End If
'SQL = SQL & " AND orderno = '" & Trim(TempOrder) & "'"
SQL = SQL & " AND line = " & TempLine
SQL = SQL & " AND comment_no = " & TempComment
SQL = SQL & " AND CommentType = 'P'"
rsADOOrderLine.Open SQL, gstrTMBInvConnection, TempType, TempLock, adCmdText

If rsADOOrderLine.EOF And rsADOOrderLine.BOF Then Exit Sub

OK = True

Exit Sub

CheckError:

If ERR = 3151 Then
ERR.Clear
Resume
Else
    MsgBox ERR & " - " & ERR.Description
End If

End Sub

Public Sub GetADORevision(ByVal TempBranch As String, ByVal TempOrder As String, ByVal TempLine As Long, ByVal TempType As Integer, ByVal TempLock As Integer)

Dim SQL As String

ProgName = "orderRevision_byorderline"

OK = False

Set rsADORevision = New ADODB.Recordset
'Set rsADORevision.ActiveConnection = TMBInvConnection
rsADORevision.CursorLocation = adUseClient
SQL = "SELECT * FROM sop_revisions"
'SQL = SQL & " WHERE branch = '" & TempBranch & "'"
SQL = SQL & " WHERE orderno = '" & Trim(TempOrder) & "'"
SQL = SQL & " AND line = " & TempLine
SQL = SQL & " AND Inactive = 0"
SQL = SQL & " ORDER BY rev DESC, comment_no DESC"
rsADORevision.Open SQL, gstrTMBInvConnection, TempType, TempLock, adCmdText

If rsADORevision.EOF And rsADORevision.BOF Then Exit Sub

OK = True

End Sub

Public Function IsManufactured(ByVal TempAnalysisCode As String, ByVal TempProductCode As String, ByVal TempSpecialCode As String) As Boolean

'IsManufactured = False

Select Case UCase(Left(TempAnalysisCode, 1))
    Case "B", "P" ', "ZCRANE", "CUT&STICK"
        If Not IsBritishStandardSpecial(TempSpecialCode) Then
        IsManufactured = True
        Else
            IsManufactured = False
        End If
    Case "E", "F", "L", "F", "W", "X"
        IsManufactured = True
    Case "A", "C", "D", "N"
        If Mid(TempAnalysisCode, 2, 1) <> "W" Then
        IsManufactured = True
        Else
            IsManufactured = False
        End If
    Case "S", "T"
        IsManufactured = False
    Case "Q", "R"
        IsManufactured = False
    Case Else
End Select

End Function

Public Function IsBritishStandardSpecial(TempSpecialCode As String) As Boolean

Dim rsSpecials As ADODB.Recordset
Dim SQL As String

If UCase(Trim(TempSpecialCode)) = "STD" Then
IsBritishStandardSpecial = True
Else
    Set rsSpecials = New ADODB.Recordset
    'Set rsSpecials.ActiveConnection = TMBInvConnection
    SQL = "SELECT * FROM [BS4729:1990]"
    SQL = SQL & " WHERE Type = '" & UCase(Trim(TempSpecialCode)) & "'"
    SQL = SQL & " ORDER BY Type"
    rsSpecials.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    If rsSpecials.BOF And rsSpecials.EOF Then
        IsBritishStandardSpecial = False
    Else
        IsBritishStandardSpecial = True
    End If
End If

End Function

Function qtyadj(zper, zqty) As Currency

' next line handles everything including
' each, pallet, tonne, metre, hour, lnm, sqm, sqyd, m3, ft3
qtyadj = zqty

' exceptions are :
If zper = "10" Then qtyadj = zqty / 10
If zper = "100" Or zper = "100m" Then qtyadj = zqty / 100
If zper = "1000" Then qtyadj = zqty / 1000
If zper = "l/sum" Then qtyadj = 1

End Function

Private Sub cmdClose_Click()

Unload Me

End Sub

Private Sub cmdExport_Click()

Select Case WhichDSR
    Case "DSR"
        Call ExportDSRGridToExcel("Facades Daily Sales Report", "", "", "", Grid1, "")
    Case "WA"
        Call ExportWAGridToExcel("Facades Weekly Anticipated Income", Format(Now, "DD/MM/YYYY HH:MM:SS"), "", "", Grid1, "")
        
        If Command = "AUTO_WKYANTINC" Then
        
        Dim strTO As String
        strTO = "anticipatedincome@taylor.maxwell.co.uk" '"alexmoffat@tmtimber.co.uk; robertguilfoyle@taylor.maxwell.co.uk; kennyhirstsewell@taylor.maxwell.co.uk"
        
        Dim strCC As String
        strCC = "" '"catherinescarlett@taylor.maxwell.co.uk; jonathanrosie@taylor.maxwell.co.uk;"
        'strCC = strCC & "adamcasey@taylor.maxwell.co.uk; robbiethompson@taylor.maxwell.co.uk; janetsmith@taylor.maxwell.co.uk; markhargreaves@taylor.maxwell.co.uk;"
        'strCC = strCC & "joanneegginton@taylor.maxwell.co.uk; kirstylegg@taylor.maxwell.co.uk; dawnmiles@taylor.maxwell.co.uk; commercialteam@taylor.maxwell.co.uk;"
        'strCC = strCC & "emmaharris@taylor.maxwell.co.uk; timothymanning@taylor.maxwell.co.uk; chloegledden@taylor.maxwell.co.uk"
        
        Dim strBCC As String
        strBCC = "itreports@brickabilitygroupplc.com"
        
        'TESTING
        'strTO = "lornemulley@brickabilitygroupplc.com"
        'strCC = ""
        'strBCC = ""
        
        Dim strSubject As String
        strSubject = "Weekly Anticipated Income (" & ComputerName & ")"
        
        Dim strBody As String
        strBody = "Hi, today's weekly anticipated income report is attached."
        
        Dim strAtt1 As String
        'strAtt1 = "\\tmavdfslgx.file.core.windows.net\tmfileshares\Monthly_Reports\Brick\Temp\WeeklyAnticipatedIncome\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx"
        strAtt1 = Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx"
        
        Dim strAtt2 As String
        strAtt2 = ""
        
        Dim strAtt3 As String
        strAtt3 = ""
        
        'TESTING
        'strTO = "simonjanes@taylor.maxwell.co.uk"
        'strCC = ""
        'strBCC = ""
        
        Call SendCDOEmail(strTO, strCC, strBCC, strSubject, strBody, strAtt1, strAtt2, strAtt3)
        Else
            MsgBox "FINSHED EXPORTING!", vbInformation, "Weekly Anticipated Income"
        End If
        
        Kill (Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx")
        
End Select
DoEvents

End Sub

Private Sub cmdLess_Click()

Grid1.Width = Grid1.Width - 10
DoEvents

End Sub

Private Sub cmdMore_Click()

Grid1.Width = Grid1.Width + 10
DoEvents

End Sub

Private Sub cmdNEWCalculate_Click()

Dim rsDailySR As ADODB.Recordset
Dim rsLastMonth As ADODB.Recordset
Dim WhichRow As Long

Dim dtWorkDate As Date
Dim MonthWanted As Integer
Dim FromCurrent As String
Dim ToCurrent As String
Dim FromPrevious As String
Dim ToPrevious As String
Dim StartRow As Long
Dim MonthAdd As Long

Dim ST2 As Currency
Dim ST3 As Currency
Dim ST4 As Currency
Dim ST5 As Currency
Dim ST6 As Currency
Dim ST7 As Currency

Dim GT2 As Currency
Dim GT3 As Currency
Dim GT4 As Currency
Dim GT5 As Currency
Dim GT6 As Currency
Dim GT7 As Currency

Screen.MousePointer = 11
DoEvents

Grid1.Visible = True
DoEvents

Call GridHeaders

'Set screen variables
txtProgress = "Selecting Invoice Details...."
txtProgress.Visible = True
Screen.MousePointer = vbHourglass

'set date variables
'lblDailySalesDate = txtStartDate.Text
Call UKDateCheck(txtStartDate, dtWorkDate)
If Not OK Then
MsgBox "Start Date is invalid", , "Cannot calculate daily figures"
Exit Sub
End If

' now set month wanted
If Not OptThisMonth Then
dtWorkDate = DateAdd("m", -1, dtWorkDate)
MonthAdd = 1
Else
    MonthAdd = 0
End If
'Label20.Caption = Format(dtWorkDate, "mmm") & " Invoices"

Grid1.TextMatrix(0, 2) = Format(dtWorkDate, "mmm") & " Invoices"
Grid1.TextMatrix(1, 2) = Format(DateAdd("m", MonthAdd, dtWorkDate), "DD/MM/YYYY")
Grid1.TextMatrix(1, 3) = Format(dtWorkDate, "MMM YYYY")
Grid1.TextMatrix(1, 4) = Format(dtWorkDate, "MMM YYYY")
Grid1.TextMatrix(1, 5) = Format(dtWorkDate, "MMM YYYY")
Grid1.TextMatrix(1, 6) = Format(dtWorkDate, "MMM YYYY")

Grid1.TextMatrix(1, 7) = Format(DateAdd("m", -1, dtWorkDate), "MMM YYYY")

DoEvents

ST2 = 0
ST3 = 0
ST4 = 0
ST5 = 0
ST6 = 0
ST7 = 0
DoEvents

GT2 = 0
GT3 = 0
GT4 = 0
GT5 = 0
GT6 = 0
GT7 = 0
DoEvents

For WhichRow = 2 To Grid1.Rows - 1

    If Grid1.TextMatrix(WhichRow, 0) = "ST" Then
    Grid1.Row = WhichRow
    Grid1.Col = 2
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 2) = Format(ST2, "#,###")
    GT2 = GT2 + ST2
    ST2 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 3
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 3) = Format(ST3, "#,###")
    GT3 = GT3 + ST3
    ST3 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 4
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 4) = Format(ST4, "#,###")
    GT4 = GT4 + ST4
    ST4 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 5
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 5) = Format(ST5, "#,###")
    GT5 = GT5 + ST5
    ST5 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 6
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 6) = Format(ST6, "#,###")
    GT6 = GT6 + ST6
    ST6 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 7
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 7) = Format(ST7, "#,###")
    GT7 = GT7 + ST7
    ST7 = 0
    GoTo NextRowPlease
    End If
    
    If Grid1.TextMatrix(WhichRow, 0) = "GT" Then
    Grid1.Row = WhichRow
    Grid1.Col = 2
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 2) = Format(GT2, "#,###")
    GT2 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 3
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 3) = Format(GT3, "#,###")
    GT3 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 4
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 4) = Format(GT4, "#,###")
    GT4 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 5
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 5) = Format(GT5, "#,###")
    GT5 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 6
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 6) = Format(GT6, "#,###")
    GT6 = 0
    Grid1.Row = WhichRow
    Grid1.Col = 7
    Grid1.CellFontBold = True
    Grid1.TextMatrix(WhichRow, 7) = Format(GT7, "#,###")
    GT7 = 0
    GoTo FinishItOffNicely
    End If
    
    If Int(LlunNo(Grid1.TextMatrix(WhichRow, 0))) > 10 Then
        
        '**** DAY INVOICE COUNT ****
        
        FromCurrent = Format(dtWorkDate, "DD/MM/YYYY")
        ToCurrent = Format(DateAdd("d", 1, dtWorkDate), "DD/MM/YYYY")
        MonthWanted = Month(FromCurrent)
        
        Set rsDailySR = New ADODB.Recordset
        Set rsDailySR.ActiveConnection = TMBInvConnection
        'TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch FROM trnlogsp"
            If Grid1.TextMatrix(WhichRow, 0) = "44" Then
            TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales FROM trnlogsp"
            TSQL = TSQL & " WHERE (Branch = '" & Grid1.TextMatrix(WhichRow, 0) & "'"
            TSQL = TSQL & " OR Branch = '51')"
            Else
                TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch FROM trnlogsp"
                TSQL = TSQL & " WHERE Branch = '" & Grid1.TextMatrix(WhichRow, 0) & "'"
            End If
        TSQL = TSQL & " AND MONTH(TMInvoiceDate) = " & MonthWanted
        TSQL = TSQL & " AND CreatdDt >= '" & Format(DateAdd("m", MonthAdd, FromCurrent), "MM/DD/YYYY") & "'"
        TSQL = TSQL & " AND CreatdDt < '" & Format(DateAdd("m", MonthAdd, ToCurrent), "MM/DD/YYYY") & "'"
            If Grid1.TextMatrix(WhichRow, 0) = "44" Then
            Else
                TSQL = TSQL & " GROUP BY Branch"
            End If
        rsDailySR.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        DoEvents
        
'        If Grid1.TextMatrix(WhichRow, 0) = "44" Then
'            Do While Not rsDailySR.EOF
'                MsgBox rsDailySR!Daily_Sales
'            rsDailySR.MoveNext
'            Loop
'        End If
        
        If rsDailySR.EOF And rsDailySR.BOF Or IsNull(rsDailySR!Daily_Sales) Then
        Grid1.TextMatrix(WhichRow, 2) = "0"
        ST2 = ST2 + 0
        Else
            Grid1.TextMatrix(WhichRow, 2) = Format(rsDailySR!Daily_Sales / 1000, "#,###0")
            ST2 = ST2 + LlunNo(rsDailySR!Daily_Sales) / 1000
        End If
        DoEvents
        Set rsDailySR = Nothing
        DoEvents
    
        '**** THIS MONTH TURNOVER ****
        FromCurrent = "01/" & Format(FromCurrent, "MM/YYYY")
        ToCurrent = Format(DateAdd("m", 1, FromCurrent), "DD/MM/YYYY")
        MonthWanted = Month(FromCurrent)
        
        thismonthstart = Format(FromCurrent, "MM/DD/YYYY")
        thismonthend = Format(ToCurrent, "MM/DD/YYYY")
        
        Call TMBcumSelect(Grid1.TextMatrix(WhichRow, 0), thismonthstart, thismonthend, 0)
        With rsCum
            If rsCum.EOF And rsCum.BOF Then
            'Turnover
            Grid1.TextMatrix(WhichRow, 3) = "0"
            ST3 = ST3 + 0
            'Income
            Grid1.TextMatrix(WhichRow, 4) = "0"
            ST4 = ST4 + 0
            'Cladding Income
            Grid1.TextMatrix(WhichRow, 5) = "0"
            ST5 = ST5 + 0
            'Commission
            Grid1.TextMatrix(WhichRow, 6) = "0"
            ST6 = ST6 + 0
            Else
                'Turnover
                Grid1.TextMatrix(WhichRow, 3) = Format(!Daily_Sales, "#,###0")
                ST3 = ST3 + LlunNo(!Daily_Sales)
                'Income
                Grid1.TextMatrix(WhichRow, 4) = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
                ST4 = ST4 + LlunNo(!Daily_Sales) - LlunNo(!daily_BP) - LlunNo(!daily_Disc)
                'Cladding Income
                Grid1.TextMatrix(WhichRow, 5) = Format(CladdingIncome(Grid1.TextMatrix(WhichRow, 0)), "####0")
                ST5 = ST5 + Grid1.TextMatrix(WhichRow, 5)
                'Commission
                Grid1.TextMatrix(WhichRow, 6) = Format(CommissionPayable(Grid1.TextMatrix(WhichRow, 0)), "####0")
                ST6 = ST6 + Grid1.TextMatrix(WhichRow, 6)
            End If
        End With
        DoEvents
        Set rsCum = Nothing
        
        '**** LAST MONTH TURNOVER ****
        FromPrevious = DateAdd("m", -1, FromCurrent)
        ToPrevious = DateAdd("m", -1, ToCurrent)

        Set rsLastMonth = New ADODB.Recordset
        Set rsLastMonth.ActiveConnection = TMBInvConnection
        'TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch FROM trnlogsp"
            If Grid1.TextMatrix(WhichRow, 0) = "44" Then
            TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales FROM trnlogsp"
            TSQL = TSQL & " WHERE (Branch = '" & Grid1.TextMatrix(WhichRow, 0) & "'"
            TSQL = TSQL & " OR Branch = '51')"
            Else
                TSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch FROM trnlogsp"
                TSQL = TSQL & " WHERE Branch = '" & Grid1.TextMatrix(WhichRow, 0) & "'"
            End If
        TSQL = TSQL & " AND TMInvoiceDate >= '" & Format(FromPrevious, "MM/DD/YYYY") & "'"
        TSQL = TSQL & " AND TMInvoiceDate < '" & Format(ToPrevious, "MM/DD/YYYY") & "'"
            If Grid1.TextMatrix(WhichRow, 0) = "44" Then
            Else
                TSQL = TSQL & " GROUP BY Branch "
            End If
        rsLastMonth.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        If rsLastMonth.EOF And rsLastMonth.BOF Then
        Grid1.TextMatrix(WhichRow, 7) = "0"
        ST7 = ST7 + 0
        Else
            Grid1.TextMatrix(WhichRow, 7) = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
            ST7 = ST7 + rsLastMonth!Daily_Sales / 1000
        End If
        DoEvents
        Set rsLastMonth = Nothing
        DoEvents

    End If
NextRowPlease:
Next WhichRow

FinishItOffNicely:

cmdPrint.Visible = True
DoEvents

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub cmdPrint_Click()

Dim WhichRow As Long
Dim IsBold As Boolean
Dim wrkPrintX As Long

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

If Grid1.Visible = False Then
Me.PrintForm
Printer.EndDoc
Exit Sub
End If

Printer.Orientation = 2 '1 = Portrait, 2 = Landscape
DoEvents

Printer.CurrentY = 500
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print Replace(Trim(Label1.Caption), "&&", "&")
Printer.CurrentX = 500
Printer.Print "Printed on " & Format(Now, "DD/MM/YYYY") & " at " & Format(Now, "HH:MM:SS") & " by " & DBUser
Printer.Print
Printer.Print
Printer.FontBold = False

wrkPrintX = 100

For WhichRow = 0 To Grid1.Rows - 1

    If Grid1.RowHeight(WhichRow) = 0 Then GoTo SkipRow

    If WhichRow < 2 Or Grid1.TextMatrix(WhichRow, 0) = "ST" Or Grid1.TextMatrix(WhichRow, 0) = "GT" Or Grid1.TextMatrix(WhichRow, 0) = "01" Or Grid1.TextMatrix(WhichRow, 0) = "02" Or Grid1.TextMatrix(WhichRow, 0) = "03" Then
    IsBold = True
    Else
        IsBold = False
    End If
    
    If WhichRow = 2 Then
    Printer.Print
    End If
    
    Printer.CurrentX = 500
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 1);
    
    Printer.CurrentX = 2000
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 2);
    
    Printer.CurrentX = 3350
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 3);
    
    Printer.CurrentX = 4700
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 4);
    
    Printer.CurrentX = 6050
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 5);
    
    Printer.CurrentX = 7400
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 6);
    
    Printer.CurrentX = 8750
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 7);
    
    Printer.CurrentX = 10100
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 8);
    
    Printer.CurrentX = 11450
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 9);
    
    Printer.CurrentX = 12800
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 10);

    Printer.CurrentX = 14150
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 11);

    Printer.CurrentX = 15500
    Printer.FontBold = IsBold
    Printer.Print Grid1.TextMatrix(WhichRow, 12)
    
SkipRow:
    
Next WhichRow

Printer.EndDoc
DoEvents

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdWeekly_Click()

Dim rsDailySR As ADODB.Recordset
Dim rsLastMonth As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long

Dim dtWorkDate As Date
Dim MonthWanted As Integer
Dim FromCurrent As String
Dim ToCurrent As String
Dim FromPrevious As String
Dim ToPrevious As String
Dim StartRow As Long
Dim MonthAdd As Long

Dim ST2 As Currency
Dim ST3 As Currency
Dim ST4 As Currency
Dim ST5 As Currency
Dim ST6 As Currency
Dim ST7 As Currency
Dim ST8 As Currency
Dim ST9 As Currency

Dim GT2 As Currency
Dim GT3 As Currency
Dim GT4 As Currency
Dim GT5 As Currency
Dim GT6 As Currency
Dim GT7 As Currency
Dim GT8 As Currency
Dim GT9 As Currency

Dim wrkTurnover As Currency
Dim wrkIncome As Currency
Dim wrkCladdingIncome As Currency
Dim wrkCommission As Currency
Dim wrkCommPerc As Currency

Dim WeekOneStart As String
Dim WeekOneEnd As String
Dim WeekTwoStart As String
Dim WeekTwoEnd As String
Dim WeekThreeStart As String
Dim WeekThreeEnd As String
Dim WeekFourStart As String
Dim WeekFourEnd As String
Dim WeekFiveStart As String
Dim WeekFiveEnd As String
Dim DaySearch As Integer
Dim rsWorkBranches As ADODB.Recordset

Dim WhichMonth As Integer
Dim WeekFromDate As String
Dim WeekToDate As String
Dim BranchStartRow As Integer
Dim BranchEndRow As Integer
Dim NetTotalRow As Integer
Dim GrossTotalRow As Integer
Dim MonthsToAdd As Integer

Dim StoreSS1 As Currency
Dim StoreSS2 As Currency
Dim StoreSS3 As Currency

WhichDSR = "WA"

Screen.MousePointer = 11
DoEvents

Grid1.Visible = True
DoEvents

'SET UP GRID
Grid1.Clear
DoEvents

Grid1.ScrollBars = flexScrollBarBoth
DoEvents

Grid1.Rows = 1
Grid1.FixedRows = 0
Grid1.Rows = 0
DoEvents

Grid1.Cols = 14
Grid1.FixedCols = 0
DoEvents

For WhichMonth = 0 To 2
    
    MonthsToAdd = 0
    
    If WhichMonth > 0 Then
    Grid1.Rows = Grid1.Rows + 2
    MonthsToAdd = 1
    End If

    'SET THE DATES
    
    'debug.print "01/" & Format(DateAdd("m", MonthsToAdd, txtStartDate), "MM/YYYY")
    
    txtStartDate = "01/" & Format(DateAdd("m", MonthsToAdd, txtStartDate), "MM/YYYY")
    dtWorkDate = txtStartDate '"01/" & Format(DateAdd("m", WhichMonth, txtStartDate), "MM/YYYY")
    DoEvents
    
    Call UKDateCheck(txtStartDate, dtWorkDate)
    If Not OK Then
    MsgBox "Start Date is invalid", , "Cannot calculate daily figures"
    Exit Sub
    End If
    DoEvents
    
    FromCurrent = Format(dtWorkDate, "DD/MM/YYYY")
    ToCurrent = Format(DateAdd("d", -1, DateAdd("m", 1, FromCurrent)), "DD/MM/YYYY")
    MonthWanted = Month(DateAdd("m", MonthAdd, FromCurrent))
    DoEvents
    
    thismonthstart = Format(FromCurrent, "MM/DD/YYYY")
    thismonthend = Format(ToCurrent, "MM/DD/YYYY")
    DoEvents
    
    'SET MONTH WANTED
    If Not OptThisMonth Then
    MonthAdd = -1
    MonthWanted = Month(DateAdd("m", MonthAdd, dtWorkDate))
    Else
        MonthAdd = 0
        MonthWanted = Month(DateAdd("m", MonthAdd, dtWorkDate))
    End If
    DoEvents
    
    'FIRST WEEK
    WeekOneStart = FromCurrent
    If Format(WeekOneStart, "DDD") = "Fri" Then
    WeekOneStart = WeekOneStart
    WeekOneEnd = WeekOneStart
    GoTo FinishedWeekOne
    Else
        If Format(WeekOneStart, "DDD") = "Sat" Then
        WeekOneStart = DateAdd("d", 2, WeekOneStart)
        Else
            If Format(WeekOneStart, "DDD") = "Sun" Then
            WeekOneStart = DateAdd("d", 1, WeekOneStart)
            End If
        End If
    End If
    'Search for the next Friday
    For DaySearch = 1 To 7
        WeekOneEnd = DateAdd("d", DaySearch, WeekOneStart)
        If Format(WeekOneEnd, "DDD") = "Fri" Then
        Exit For
        End If
    Next DaySearch
FinishedWeekOne:

    If Format(WeekOneEnd, "DDD") = "Fri" Then
    WeekOneEnd = DateAdd("d", 2, WeekOneEnd)
    End If

    'debug.print WeekOneStart & " - " & WeekOneEnd
    'SECOND WEEK
    WeekTwoStart = DateAdd("d", 1, WeekOneEnd)
    WeekTwoEnd = DateAdd("d", 6, WeekTwoStart)
    'debug.print WeekTwoStart & " - " & WeekTwoEnd
    'THIRD WEEK
    WeekThreeStart = DateAdd("d", 1, WeekTwoEnd)
    WeekThreeEnd = DateAdd("d", 6, WeekThreeStart)
    'debug.print WeekThreeStart & " - " & WeekThreeEnd
    'FOURTH WEEK
    WeekFourStart = DateAdd("d", 1, WeekThreeEnd)
    WeekFourEnd = DateAdd("d", 6, WeekFourStart)
    'debug.print WeekFourStart & " - " & WeekFourEnd
    If Month(WeekFourStart) > MonthWanted Then
    WeekFourStart = ""
    WeekFourEnd = ""
    Else
        If Month(WeekFourStart) = MonthWanted And Month(WeekFourEnd) > MonthWanted Then
            For DaySearch = 1 To 7
                WeekFourEnd = DateAdd("d", DaySearch, WeekFourStart)
                If Month(WeekFourEnd) > MonthWanted Then
                WeekFourEnd = DateAdd("d", -1, WeekFourEnd)
                Exit For
                End If
            Next DaySearch
        End If
    End If
    'FIFTH WEEK
    WeekFiveStart = DateAdd("d", 1, WeekFourEnd)
    WeekFiveEnd = DateAdd("d", 6, WeekFiveStart)
    If Month(WeekFiveStart) > MonthWanted Then
    WeekFiveStart = ""
    WeekFiveEnd = ""
    Else
        If (Month(WeekFiveStart) = MonthWanted And Month(WeekFiveEnd) > MonthWanted) Or (Month(WeekFiveStart) = 12 And Month(WeekFiveEnd) = 1) Then
            For DaySearch = 1 To 7
                WeekFiveEnd = DateAdd("d", DaySearch, WeekFiveStart)
                If (Month(WeekFiveEnd) > MonthWanted) Or (Month(WeekFiveEnd) = 1 And MonthWanted = 12) Then
                WeekFiveEnd = DateAdd("d", -1, WeekFiveEnd)
                Exit For
                End If
            Next DaySearch
        End If
    End If
    'debug.print WeekFiveStart & " - " & WeekFiveEnd
    DoEvents
    
    
    
            If Day(WeekOneStart) >= 3 Then
            WeekOneStart = "01/" & Format(WeekOneStart, "MM/YYYY")
            End If
            
            If WeekFiveEnd <> "" Then
                'debug.print DateDiff("d", ToCurrent, WeekFiveEnd)
                If DateDiff("d", ToCurrent, WeekFiveEnd) < 0 Then
                    'debug.print Format(ToCurrent, "DDD")
                    If Format(ToCurrent, "DDD") = "Sat" Or Format(ToCurrent, "DDD") = "Sun" Then
                    WeekFiveEnd = ToCurrent
                    End If
                End If
            End If
    
    
    
    'GRID HEADERS
    Grid1.Rows = Grid1.Rows + 1
    WhichRow = Grid1.Rows - 1
    Grid1.RowHeight(WhichRow) = 240
    WeekFromDate = WhichRow
    DoEvents
    
    WhichCol = 0
    Grid1.ColAlignment(WhichCol) = 1
    Grid1.ColWidth(WhichCol) = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = ""
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 1
    Grid1.ColAlignment(WhichCol) = 1
    Grid1.ColWidth(WhichCol) = 1500
    Grid1.TextMatrix(WhichRow, WhichCol) = ""
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 2
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 1500
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekOneStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 3
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekOneStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 4
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 1500
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekTwoStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 5
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekTwoStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 6
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 1500
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekThreeStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 7
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekThreeStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 8
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 1500
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFourStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 9
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFourStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 10
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 1500
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFiveStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 11
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFiveStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 12
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 1500
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekOneStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 13
    Grid1.ColAlignment(WhichCol) = 7
    Grid1.ColWidth(WhichCol) = 1500
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekOneStart
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    DoEvents
    
    Grid1.Rows = Grid1.Rows + 1
    WhichRow = Grid1.Rows - 1
    Grid1.RowHeight(WhichRow) = 240
    WeekToDate = WhichRow
    DoEvents
    
    WhichCol = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = ""
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 1
    Grid1.TextMatrix(WhichRow, WhichCol) = ""
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 2
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekOneEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 3
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekOneEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 4
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekTwoEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 5
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekTwoEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 6
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekThreeEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 7
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekThreeEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 8
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFourEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 9
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFourEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 10
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFiveEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 11
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFiveEnd
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    DoEvents
    
    WhichCol = 12
    If WeekFiveEnd <> "" Then
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFiveEnd
    Else
        If WeekFourEnd <> "" Then
        Grid1.TextMatrix(WhichRow, WhichCol) = WeekFourEnd
        End If
    End If
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 13
    If WeekFiveEnd <> "" Then
    Grid1.TextMatrix(WhichRow, WhichCol) = WeekFiveEnd
    Else
        If WeekFourEnd <> "" Then
        Grid1.TextMatrix(WhichRow, WhichCol) = WeekFourEnd
        End If
    End If
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    DoEvents
    
    Grid1.Rows = Grid1.Rows + 1
    WhichRow = Grid1.Rows - 1
    Grid1.RowHeight(WhichRow) = 240
    DoEvents
    
    WhichCol = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = "Code"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 1
    Grid1.TextMatrix(WhichRow, WhichCol) = "Office"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 2
    Grid1.TextMatrix(WhichRow, WhichCol) = "Net Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 3
    Grid1.TextMatrix(WhichRow, WhichCol) = "Gross Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 4
    Grid1.TextMatrix(WhichRow, WhichCol) = "Net Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 5
    Grid1.TextMatrix(WhichRow, WhichCol) = "Gross Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 6
    Grid1.TextMatrix(WhichRow, WhichCol) = "Net Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 7
    Grid1.TextMatrix(WhichRow, WhichCol) = "Gross Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 8
    Grid1.TextMatrix(WhichRow, WhichCol) = "Net Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 9
    Grid1.TextMatrix(WhichRow, WhichCol) = "Gross Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 10
    If WeekFiveStart <> "" Then Grid1.TextMatrix(WhichRow, WhichCol) = "Net Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 11
    If WeekFiveStart <> "" Then Grid1.TextMatrix(WhichRow, WhichCol) = "Gross Ant Inc"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    
    WhichCol = 12
    Grid1.TextMatrix(WhichRow, WhichCol) = "Net Totals"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    WhichCol = 13
    Grid1.TextMatrix(WhichRow, WhichCol) = "Gross Totals"
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    DoEvents
    
    Set rsWorkBranches = New ADODB.Recordset
    Set rsWorkBranches.ActiveConnection = TMBInvConnection
    TSQL = "SELECT branchcd, branchname, tmBranchLetters, name FROM BranchNEW"
    TSQL = TSQL & " WHERE Active <> 0"
    TSQL = TSQL & " AND branchcd <> '51'"
    TSQL = TSQL & " AND branchcd <> '61'"
    TSQL = TSQL & " AND branchcd <> '44'"
    TSQL = TSQL & " AND branchcd <> '37'"
    TSQL = TSQL & " AND branchcd <> '47'"
    TSQL = TSQL & " AND branchcd <> '42'"
    TSQL = TSQL & " AND branchcd <> '30'"
    
    'TESTING
    'TSQL = TSQL & " AND branchcd = '12'"
    
    TSQL = TSQL & " ORDER BY branchname"
    rsWorkBranches.Open TSQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    DoEvents
    
    BranchStartRow = 0
    BranchEndRow = 0
    NetTotalRow = 0
    GrossTotalRow = 0
    DoEvents
    
    Do While Not rsWorkBranches.EOF
        Grid1.Rows = Grid1.Rows + 1
        WhichRow = Grid1.Rows - 1
        DoEvents
        
        If BranchStartRow = 0 Then BranchStartRow = WhichRow
        DoEvents
        
        Grid1.TextMatrix(WhichRow, 0) = Trim(llun(rsWorkBranches!branchcd))
        Grid1.TextMatrix(WhichRow, 1) = Trim(llun(rsWorkBranches!branchname))
            Select Case Trim(llun(rsWorkBranches!branchcd))
                Case "15", "18", "52", "21", "22", "25", "29"
                    Grid1.RowHeight(WhichRow) = 0
                    Grid1.Rows = Grid1.Rows + 1
                    WhichRow = Grid1.Rows - 1
                    Grid1.TextMatrix(WhichRow, 0) = Trim(llun(rsWorkBranches!branchcd)) & "+"
                    Grid1.TextMatrix(WhichRow, 1) = Trim(llun(rsWorkBranches!branchname)) '& "+"
                Case "17"
                    Grid1.RowHeight(WhichRow) = 0
                    Grid1.Rows = Grid1.Rows + 1
                    WhichRow = Grid1.Rows - 1
                    Grid1.TextMatrix(WhichRow, 0) = Trim(llun(rsWorkBranches!branchcd)) & "+"
                    Grid1.TextMatrix(WhichRow, 1) = Trim(llun(rsWorkBranches!branchname)) '& "+"
                    Grid1.RowHeight(WhichRow) = 0
                Case Else
                    Grid1.TextMatrix(WhichRow, 1) = Trim(llun(rsWorkBranches!branchname))
            End Select
        DoEvents
    rsWorkBranches.MoveNext
    DoEvents
    Loop
    
    If BranchEndRow = 0 Then BranchEndRow = WhichRow
    DoEvents
    
    'NET TOTALS (BOTTOM)
    Grid1.Rows = Grid1.Rows + 1
    WhichRow = Grid1.Rows - 1
    DoEvents
    
    If NetTotalRow = 0 Then NetTotalRow = WhichRow
    DoEvents
    
    WhichCol = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = "NET TOTAL"
    WhichCol = 1
    Grid1.TextMatrix(WhichRow, WhichCol) = "Net Totals"
    Grid1.Row = WhichRow
    Grid1.Col = WhichCol
    Grid1.CellFontBold = True
    DoEvents
    
    'GROSS TOTALS (BOTTOM)
    Grid1.Rows = Grid1.Rows + 1
    WhichRow = Grid1.Rows - 1
    DoEvents
   
    If GrossTotalRow = 0 Then GrossTotalRow = WhichRow
    DoEvents
    
    WhichCol = 0
    Grid1.TextMatrix(WhichRow, WhichCol) = "GROSS TOTAL"
    WhichCol = 1
    Grid1.TextMatrix(WhichRow, WhichCol) = "Gross Totals"
    Grid1.Row = WhichRow
    Grid1.Col = WhichCol
    Grid1.CellFontBold = True
    DoEvents
        
            'ANTICIPATED INCOME - START #############################################################################################################################################################
            Dim StoreBranch As String
            Dim rsIFNewTRNLOGSP As ADODB.Recordset
            Dim SQL As String
            Dim StartDate As String
            Dim EndDate As String
            Dim rsIFNewCALLOFFS As ADODB.Recordset
            Dim Total1 As Currency
            Dim Total2 As Currency
            Dim Total3 As Currency
            Dim InvoicedTotal As Currency
            Dim UninvoicedTotal As Currency
            Dim InvoicedTotalLessCommission As Currency
            Dim UninvoicedTotalLessCommission As Currency
            Dim InvoicedTotalCL As Currency
            Dim UninvoicedTotalCL As Currency
            'Dim IsCladding As String
            Dim rsIFNewCOMMISSION As ADODB.Recordset
            Dim TempInvoicedTotal As Currency
            Dim TempInvoicedTotalCL As Currency
            Dim TempInvoicedTotalLessCommission As Currency
            Dim rsIFNewSALESPERSON As ADODB.Recordset
            'Dim NetSP As Currency
            'Dim BP As Currency
            Dim TempUninvoicedTotal As Currency
            Dim TempUninvoicedTotalCL As Currency
            Dim TempUninvoicedTotalLessCommission As Currency
            
            Dim AI_Date As String
            
            StartDate = Grid1.TextMatrix(0, 2)
            
            If Grid1.TextMatrix(1, Grid1.Cols - 1) <> "" Then
            EndDate = Grid1.TextMatrix(1, Grid1.Cols - 1)
            Else
                If WeekFiveEnd <> "" Then
                EndDate = WeekFiveEnd
                Else
                    If WeekFourEnd <> "" Then
                    EndDate = WeekFourEnd
                    End If
                End If
            End If
            DoEvents

            For WhichRow = BranchStartRow To BranchEndRow
                
                StoreBranch = Grid1.TextMatrix(WhichRow, 0)
                DoEvents
            
                'CHECK FOR SPLIT BRANCH ERRORS - INVOICES
                Select Case StoreBranch
                    Case 15, 18, 17, 52, 21, 22, 25, 29
                        Set rsIFNewTRNLOGSP = New ADODB.Recordset
                        Set rsIFNewTRNLOGSP.ActiveConnection = TMBInvConnection
                        SQL = "SELECT OrderNo, TMInvoiceNo, BPTheoLinevalGBP, SPLinevalGBP, SPDiscValGBP, salesSplit, salesSplit2, SalesPerson1, SalesPerson2, SalesPerson3, AnalysisCode FROM trnlogsp"
                        SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson1 = RM00301.SLPRSNID"
                        Select Case StoreBranch
                            Case 15, 18
                                SQL = SQL & " WHERE Branch = '44' AND SALSTERR <> '15' AND SALSTERR <> '18'"
                            Case 17, 36, 52
                                SQL = SQL & " WHERE Branch = '37' AND SALSTERR <> '17' AND SALSTERR <> '36' AND SALSTERR <> '52'"
                            Case 21, 22
                                SQL = SQL & " WHERE Branch = '47' AND SALSTERR <> '21' AND SALSTERR <> '22'"
                            Case 25, 29
                                SQL = SQL & " WHERE Branch = '42' AND SALSTERR <> '25' AND SALSTERR <> '29'"
                        End Select
                        SQL = SQL & " AND TMInvoiceDate >= '" & Format(StartDate, "mm/dd/yyyy") & "'"
                        SQL = SQL & " AND TMInvoiceDate <= '" & Format(DateAdd("d", 2, EndDate), "MM/DD/YYYY") & "'"
                        SQL = SQL & " ORDER BY Coff_No, Coff_Suffix, OrderNo, Line"
                        rsIFNewTRNLOGSP.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
                        DoEvents
                        
                        If Not rsIFNewTRNLOGSP.EOF And Not rsIFNewTRNLOGSP.BOF Then
                        MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "Invoices found where salesperson 1 cannot be split correctly, please speak to IT.", vbCritical, "Please note...."
                        'debug.print rsIFNewTRNLOGSP.RecordCount
                        Do While Not rsIFNewTRNLOGSP.EOF
                            'debug.print Trim(rsIFNewTRNLOGSP!Orderno) & " - " & Trim(rsIFNewTRNLOGSP!Salesperson1) & " / " & Trim(rsIFNewTRNLOGSP!Salesperson2) & " / " & Trim(rsIFNewTRNLOGSP!Salesperson3)
                        DoEvents
                        rsIFNewTRNLOGSP.MoveNext
                        Loop
                        Exit Sub
                        End If
                End Select
                DoEvents
                
                'CHECK FOR SPLIT BRANCH ERRORS - CALL OFFS
                Select Case StoreBranch
                    Case 15, 18, 17, 52, 21, 22, 25, 29
                        Set rsIFNewCALLOFFS = New ADODB.Recordset
                        'Set rsIFNewCALLOFFS.ActiveConnection = TMBInvConnection
                        rsIFNewCALLOFFS.CursorLocation = adUseClient
                        SQL = "SELECT coff_line.invoiced, coff_line.coff_no, coff_line.coff_suffix, coff_line.orderno, coff_line.line, "
                        SQL = SQL & " coff_line.first_invoice, coff_line.inv_date, coff_line.id_tm_cancel, coff_line.date_current, "
                        SQL = SQL & " coff_line.del_date, coff_line.qty_current, coff_line.qty_invoiced, coff_line.CreatdDt, "
                        SQL = SQL & " coff_header.date_tm_rev, coff_line.orderno, sop_header.salesperson1, sop_header.salesperson2, sop_header.salesperson3"
                        SQL = SQL & " FROM ((coff_header"
                        SQL = SQL & " INNER JOIN coff_line ON coff_header.branch = coff_line.branch AND coff_header.coff_no = coff_line.coff_no)"
                        
                        SQL = SQL & " INNER JOIN sop_header ON coff_line.orderno = sop_header.orderno)"
                        SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON sop_header.salesperson1 = RM00301.SLPRSNID"
                        Select Case StoreBranch
                            Case 15, 18
                                SQL = SQL & " WHERE coff_header.branch = '44' AND SALSTERR <> '15' AND SALSTERR <> '18'"
                            Case 17, 36, 52
                                SQL = SQL & " WHERE coff_header.branch = '37' AND SALSTERR <> '17' AND SALSTERR <> '36' AND SALSTERR <> '52'"
                            Case 21, 22
                                SQL = SQL & " WHERE coff_header.branch = '47' AND SALSTERR <> '21' AND SALSTERR <> '22'"
                            Case 25, 29
                                SQL = SQL & " WHERE coff_header.branch = '42' AND SALSTERR <> '25' AND SALSTERR <> '29'"
                        End Select
                        
                        SQL = SQL & " AND coff_header.date_tm_rev >= '" & Format(StartDate, "MM/DD/YYYY") & "'"
                        SQL = SQL & " AND coff_header.date_tm_rev <= '" & Format(DateAdd("d", 2, EndDate), "MM/DD/YYYY") & "'"
                        'ADDED ON 22/10/2014 AS INVOICES THAT WERE CREDITED IN FULL STILL HAD THE INVOICED FLAG SET BUT WERE EFFECTIVELY UNINVOICED
                        SQL = SQL & " AND coff_line.Complete = 0"
                        SQL = SQL & " AND (coff_line.invoiced = 0"
                        SQL = SQL & " OR (coff_line.invoiced <> 0 AND (coff_line.qty_invoiced = 0 OR coff_line.qty_invoiced IS NULL)))"
                        'SQL = SQL & " AND coff_line.invoiced = 0"
                        SQL = SQL & " AND coff_line.id_tm_cancel = ''"
                        SQL = SQL & " ORDER BY coff_line.coff_no, coff_line.coff_suffix, coff_line.orderno, coff_line.line"
                        rsIFNewCALLOFFS.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
                        
                        If Not rsIFNewCALLOFFS.EOF And Not rsIFNewCALLOFFS.BOF Then
                        MsgBox "BRANCH SPLIT ERROR!" & Chr(10) & Chr(10) & "Orders found where salesperson 1 cannot be split correctly, please speak to IT.", vbCritical, "Please note...."
                        'debug.print rsIFNewCALLOFFS.RecordCount
                        Do While Not rsIFNewCALLOFFS.EOF
                            'debug.print Trim(rsIFNewCALLOFFS!Orderno) & " - " & Trim(rsIFNewCALLOFFS!Salesperson1) & " / " & Trim(rsIFNewCALLOFFS!Salesperson2) & " / " & Trim(rsIFNewCALLOFFS!Salesperson3)
                        DoEvents
                        rsIFNewCALLOFFS.MoveNext
                        Loop
                        Exit Sub
                        End If
                End Select
            Next WhichRow
            DoEvents
            
            Total1 = 0
            Total2 = 0
            Total3 = 0
            DoEvents
            
            Dim ColTot As Currency
            
            For WhichCol = 2 To Grid1.Cols - 2
            
                Total1 = 0
                Total2 = 0
                Total3 = 0
                DoEvents
                
                If Left(Grid1.TextMatrix(BranchStartRow - 1, WhichCol), 5) = "Gross" Then
                WhichCol = WhichCol + 1
                End If
                
                If Grid1.TextMatrix(BranchStartRow - 3, WhichCol) = "" Then
                GoTo SkipEmptyColumn
                End If
                
                For WhichRow = BranchStartRow To BranchEndRow
            
                    StartDate = Grid1.TextMatrix(WeekFromDate, WhichCol)
                    EndDate = Grid1.TextMatrix(WeekToDate, WhichCol)
                    DoEvents
            
                    'If Format(startDate, "DDD") = "Mon" Then
                    'startDate = DateAdd("d", -1, startDate)
                    'DoEvents
                    'End If
            
                    'If Format(EndDate, "DDD") = "Fri" Then
                    'EndDate = DateAdd("d", 1, EndDate)
                    'DoEvents
                    'End If
            
                    'TESTING
                    'startDate = "01/04/2020"
                    'EndDate = "30/04/2020"
                    'DoEvents
            
                    InvoicedTotal = 0
                    UninvoicedTotal = 0
                    InvoicedTotalLessCommission = 0
                    UninvoicedTotalLessCommission = 0
                    InvoicedTotalCL = 0
                    UninvoicedTotalCL = 0
                    DoEvents
                
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "01" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "02" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "03" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "17" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "52" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "21" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "22" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "25" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "29" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "15" Then GoTo NextRowPleaseAI
                    If Trim(Grid1.TextMatrix(WhichRow, 0)) = "18" Then GoTo NextRowPleaseAI
                    DoEvents
                    
                    StoreBranch = Replace(Grid1.TextMatrix(WhichRow, 0), "+", "")
                    DoEvents
                
                    Set rsIFNewTRNLOGSP = New ADODB.Recordset
                    'Set rsIFNewTRNLOGSP.ActiveConnection = TMBInvConnection
                    rsIFNewTRNLOGSP.CursorLocation = adUseClient
                    SQL = "SELECT TMInvoiceNo, BPTheoLinevalGBP, SPLinevalGBP, SPDiscValGBP, salesSplit, salesSplit2, SalesPerson1, SalesPerson2, SalesPerson3, AnalysisCode FROM trnlogsp"
                    
                    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson1 = RM00301.SLPRSNID"
                    Select Case StoreBranch
                        Case 15, 18
                            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (Branch = '44' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 17
                            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (Branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 36
                            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (Branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 52
                            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR Branch = '30'"
                            SQL = SQL & " OR (Branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 21, 22
                            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (Branch = '47' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 25, 29
                            SQL = SQL & " WHERE (Branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (Branch = '42' AND SALSTERR = '" & StoreBranch & "'))"
                        Case Else
                            SQL = SQL & " WHERE Branch = '" & StoreBranch & "'"
                    End Select
                    
                    SQL = SQL & " AND TMInvoiceDate >= '" & Format(StartDate, "MM/DD/YYYY") & "'"
                    SQL = SQL & " AND TMInvoiceDate <= '" & Format(EndDate, "MM/DD/YYYY") & "'"
                    SQL = SQL & " ORDER BY Coff_No, Coff_Suffix, OrderNo, Line"
                    rsIFNewTRNLOGSP.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
                    DoEvents
                    
                    Do While Not rsIFNewTRNLOGSP.EOF
                    
                        If Left(rsIFNewTRNLOGSP!analysiscode, 1) = "L" Or Left(rsIFNewTRNLOGSP!analysiscode, 2) = "HC" Or Left(rsIFNewTRNLOGSP!analysiscode, 7) = "WHARDIE" Then
                        IsCladding = True
                        Else
                            IsCladding = False
                        End If
                        DoEvents
                        
                        If StoreBranch = "17" Then
                        StoreSS1 = Format(LlunNo(rsIFNewTRNLOGSP!Salessplit), "0")
                        StoreSS2 = Format(LlunNo(rsIFNewTRNLOGSP!Salessplit2), "0")
                        StoreSS3 = 100 - StoreSS1 - StoreSS2
                        MsgBox "BARNET TRANSACTION FOUND!" & Chr(10) & Chr(10) & Trim(rsIFNewTRNLOGSP!TMInvoiceNo) & Chr(10) & Trim(rsIFNewTRNLOGSP!Salesperson1) & " (" & StoreSS1 & ")" & Chr(10) & Trim(rsIFNewTRNLOGSP!Salesperson2) & " (" & StoreSS2 & ")" & Chr(10) & Trim(rsIFNewTRNLOGSP!Salesperson3) & " (" & StoreSS3 & ")", vbCritical, "Please note...."
                        End If
                        
                        Set rsIFNewCOMMISSION = New ADODB.Recordset
                        'Set rsIFNewCOMMISSION.ActiveConnection = TMBConnection
                        rsIFNewCOMMISSION.CursorLocation = adUseClient
                        SQL = "SELECT SLPRSNID, PHONE3, FAX FROM RM00301"
                        SQL = SQL & " WHERE (SLPRSNID = '" & rsIFNewTRNLOGSP!Salesperson1 & "'"
                        SQL = SQL & " OR     SLPRSNID = '" & rsIFNewTRNLOGSP!Salesperson2 & "'"
                        SQL = SQL & " OR     SLPRSNID = '" & rsIFNewTRNLOGSP!Salesperson3 & "')"
                        SQL = SQL & " ORDER BY PHONE3 DESC"
                        rsIFNewCOMMISSION.Open SQL, TMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
                        DoEvents
                        
                        TempInvoicedTotal = LlunNo(rsIFNewTRNLOGSP!SPLineValGBP) - LlunNo(rsIFNewTRNLOGSP!SPDiscValGBP) - LlunNo(rsIFNewTRNLOGSP!BPTheoLineValGBP)
                        If IsCladding = True Then
                        TempInvoicedTotalCL = LlunNo(rsIFNewTRNLOGSP!SPLineValGBP) - LlunNo(rsIFNewTRNLOGSP!SPDiscValGBP) - LlunNo(rsIFNewTRNLOGSP!BPTheoLineValGBP)
                        Else
                            TempInvoicedTotalCL = 0
                        End If
                        DoEvents
                                
                        If LlunNo(rsIFNewCOMMISSION!PHONE3) <> 0 Then
                            If Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson2) Then
                            TempInvoicedTotalLessCommission = (TempInvoicedTotal / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                            Else
                                If Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewTRNLOGSP!Salesperson2) Then
                                TempInvoicedTotalLessCommission = (TempInvoicedTotal / 100) * rsIFNewTRNLOGSP!Salessplit
                                TempInvoicedTotalLessCommission = (TempInvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                                TempInvoicedTotalLessCommission = TempInvoicedTotal - TempInvoicedTotalLessCommission
                                Else
                                    If Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewTRNLOGSP!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson2) Then
                                    TempInvoicedTotalLessCommission = (TempInvoicedTotal / 100) * (rsIFNewTRNLOGSP!Salessplit2)
                                    TempInvoicedTotalLessCommission = (TempInvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                                    TempInvoicedTotalLessCommission = TempInvoicedTotal - TempInvoicedTotalLessCommission
                                    Else
                                        If Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewTRNLOGSP!Salesperson2) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewTRNLOGSP!Salesperson3) Then
                                        TempInvoicedTotalLessCommission = (TempInvoicedTotal / 100) * (100 - rsIFNewTRNLOGSP!Salessplit - rsIFNewTRNLOGSP!Salessplit2)
                                        TempInvoicedTotalLessCommission = (TempInvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                                        TempInvoicedTotalLessCommission = TempInvoicedTotal - TempInvoicedTotalLessCommission
                                        End If
                                    End If
                                End If
                            End If
                        Else
                            TempInvoicedTotalLessCommission = TempInvoicedTotal
                        End If
                        DoEvents
                        
                        InvoicedTotal = InvoicedTotal + TempInvoicedTotal
                        InvoicedTotalLessCommission = InvoicedTotalLessCommission + TempInvoicedTotalLessCommission
                        If IsCladding = True Then
                        InvoicedTotalCL = InvoicedTotalCL + TempInvoicedTotalCL
                        Else
                            InvoicedTotalCL = InvoicedTotalCL + 0
                        End If
                        DoEvents
                        
                        'TESTING
                        'DON'T FORGET TO UN-COMMENT THE PRINTER.ENDDOC BELOW
                        'If StoreBranch = "52" Then
                        '    If WhichCol = 8 Then 'Certain week
                        '    Printer.Print rsIFNewTRNLOGSP!TMInvoiceNo & " | " & Format(TempInvoicedTotal, "£#,###0")
                        '    End If
                        'End If
                        
                        rsIFNewTRNLOGSP.MoveNext
                        DoEvents
                    Loop
                    
                    
                    'TESTING
                    'Printer.EndDoc
                    'DoEvents
                    
                    
                    Set rsIFNewCALLOFFS = New ADODB.Recordset
                    'Set rsIFNewCALLOFFS.ActiveConnection = TMBInvConnection
                    rsIFNewCALLOFFS.CursorLocation = adUseClient
                    SQL = "SELECT coff_line.invoiced, coff_line.coff_no, coff_line.coff_suffix, coff_line.orderno, coff_line.line, "
                    SQL = SQL & " coff_line.first_invoice, coff_line.inv_date, coff_line.id_tm_cancel, coff_line.date_current, "
                    SQL = SQL & " coff_line.del_date, coff_line.qty_current, coff_line.qty_invoiced, coff_line.CreatdDt, "
                    SQL = SQL & " coff_header.date_tm_rev, sop_header.salesperson1, sop_header.salesperson2, sop_header.salesperson3, "
                    SQL = SQL & " sop_header.salesSplit, sop_header.salesSplit2 FROM (((coff_line"
                    SQL = SQL & " INNER JOIN coff_header ON coff_line.branch = coff_header.branch AND coff_line.coff_no = coff_header.coff_no)"
                    SQL = SQL & " INNER JOIN sop_lines ON (coff_line.branch = sop_lines.branch AND coff_line.orderno = sop_lines.orderno AND coff_line.line = sop_lines.line))"
                    
                    SQL = SQL & " INNER JOIN sop_header ON (coff_line.branch = sop_header.branch AND coff_line.orderno = sop_header.orderno))"
                    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON sop_header.salesperson1 = RM00301.SLPRSNID"
                    
                    'TESTING
                    'SQL = SQL & " WHERE (coff_header.branch = '42'"
                    'SQL = SQL & " OR coff_header.branch = '25'"
                    'SQL = SQL & " OR coff_header.branch = '29')"
                    
                    Select Case StoreBranch
                        Case 15, 18
                            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (coff_header.branch = '44' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 17
                            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (coff_header.branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 36
                            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (coff_header.branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 52
                            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR coff_header.branch = '30'"
                            SQL = SQL & " OR (coff_header.branch = '37' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 21, 22
                            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (coff_header.branch = '47' AND SALSTERR = '" & StoreBranch & "'))"
                        Case 25, 29
                            SQL = SQL & " WHERE (coff_header.branch = '" & StoreBranch & "'"
                            SQL = SQL & " OR (coff_header.branch = '42' AND SALSTERR = '" & StoreBranch & "'))"
                        Case Else
                            SQL = SQL & " WHERE coff_header.branch = '" & StoreBranch & "'"
                    End Select
                    
                    SQL = SQL & " AND coff_header.date_tm_rev >= '" & Format(StartDate, "MM/DD/YYYY") & "'"
                    SQL = SQL & " AND coff_header.date_tm_rev <= '" & Format(EndDate, "MM/DD/YYYY") & "'"
                    'ADDED ON 22/10/2014 AS INVOICES THAT WERE CREDITED IN FULL STILL HAD THE INVOICED FLAG SET BUT WERE EFFECTIVELY UNINVOICED
                    SQL = SQL & " AND coff_line.Complete = 0"
                    SQL = SQL & " AND (coff_line.invoiced = 0"
                    SQL = SQL & " OR (coff_line.invoiced <> 0 AND (coff_line.qty_invoiced = 0 OR coff_line.qty_invoiced IS NULL)))"
                    'SQL = SQL & " AND coff_line.invoiced = 0"
                    SQL = SQL & " AND coff_line.id_tm_cancel = ''"
                    SQL = SQL & " AND sop_lines.CommentType = 'P'"
                    SQL = SQL & " ORDER BY coff_line.coff_no, coff_line.coff_suffix, coff_line.orderno, coff_line.line"
                    rsIFNewCALLOFFS.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
                    DoEvents
                    
                    'debug.print rsIFNewCALLOFFS.RecordCount
                    
                    Do While Not rsIFNewCALLOFFS.EOF
                    
                        If rsIFNewCALLOFFS.AbsolutePosition = 1572 Then
                        'debug.print rsIFNewCALLOFFS.AbsolutePosition
                        End If
                        
                        If StoreBranch = "17" Then
                        StoreSS1 = Format(LlunNo(rsIFNewCALLOFFS!Salessplit), "0")
                        StoreSS2 = Format(LlunNo(rsIFNewCALLOFFS!Salessplit2), "0")
                        StoreSS3 = 100 - StoreSS1 - StoreSS2
                        MsgBox "BARNET TRANSACTION FOUND!" & Chr(10) & Chr(10) & Trim(rsIFNewCALLOFFS!Orderno) & Chr(10) & Trim(rsIFNewCALLOFFS!Salesperson1) & " (" & StoreSS1 & ")" & Chr(10) & Trim(rsIFNewCALLOFFS!Salesperson2) & " (" & StoreSS2 & ")" & Chr(10) & Trim(rsIFNewCALLOFFS!Salesperson3) & " (" & StoreSS3 & ")", vbCritical, "Please note...."
                        End If
                        
                        Call GetADOSP(StoreBranch, rsIFNewCALLOFFS!Orderno, rsIFNewCALLOFFS!Line, rsIFNewCALLOFFS!date_tm_rev, rsIFNewCALLOFFS!qty_current, False, IsCladding)
                        DoEvents
                        
                        Set rsIFNewSALESPERSON = New ADODB.Recordset
                        'Set rsIFNewSALESPERSON.ActiveConnection = TMBInvConnection
                        rsIFNewSALESPERSON.CursorLocation = adUseClient
                        SQL = "SELECT orderno, salesperson1, salesperson2, salesperson3, salesSplit, salesSplit2 FROM sop_header"
                        SQL = SQL & " WHERE orderno = '" & rsIFNewCALLOFFS!Orderno & "'"
                        rsIFNewSALESPERSON.Open SQL, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
                        
                        Set rsIFNewCOMMISSION = New ADODB.Recordset
                        'Set rsIFNewCOMMISSION.ActiveConnection = TMBConnection
                        rsIFNewCOMMISSION.CursorLocation = adUseClient
                        SQL = "SELECT SLPRSNID, PHONE3, FAX FROM RM00301"
                        SQL = SQL & " WHERE (SLPRSNID = '" & rsIFNewSALESPERSON!Salesperson1 & "'"
                        SQL = SQL & " OR     SLPRSNID = '" & rsIFNewSALESPERSON!Salesperson2 & "'"
                        SQL = SQL & " OR     SLPRSNID = '" & rsIFNewSALESPERSON!Salesperson3 & "')"
                        SQL = SQL & " ORDER BY PHONE3 DESC"
                        rsIFNewCOMMISSION.Open SQL, TMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
                        DoEvents
                        
                        TempUninvoicedTotal = (NetSP - BP)
                        If IsCladding = "*" Then
                        TempUninvoicedTotalCL = (NetSP - BP)
                        Else
                            TempUninvoicedTotalCL = 0
                        End If
                        DoEvents
                                
                        If LlunNo(rsIFNewCOMMISSION!PHONE3) <> 0 Then
                            If Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson2) Then
                            TempUninvoicedTotalLessCommission = (TempUninvoicedTotal / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                            Else
                                If Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewSALESPERSON!Salesperson2) Then
                                TempUninvoicedTotalLessCommission = (TempUninvoicedTotal / 100) * rsIFNewSALESPERSON!Salessplit
                                TempUninvoicedTotalLessCommission = (TempUninvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                                Else
                                    If Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewSALESPERSON!Salesperson1) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson2) Then
                                    TempUninvoicedTotalLessCommission = (TempUninvoicedTotal / 100) * (rsIFNewSALESPERSON!Salessplit2)
                                    TempUninvoicedTotalLessCommission = (TempUninvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                                    Else
                                        If Trim(rsIFNewCOMMISSION!SLPRSNID) <> Trim(rsIFNewSALESPERSON!Salesperson2) And Trim(rsIFNewCOMMISSION!SLPRSNID) = Trim(rsIFNewSALESPERSON!Salesperson3) Then
                                        TempUninvoicedTotalLessCommission = (TempUninvoicedTotal / 100) * (100 - rsIFNewSALESPERSON!Salessplit - rsIFNewSALESPERSON!Salessplit2)
                                        TempUninvoicedTotalLessCommission = (TempUninvoicedTotalLessCommission / 100) * LlunNo(rsIFNewCOMMISSION!PHONE3)
                                        End If
                                    End If
                                End If
                            End If
                        Else
                            TempUninvoicedTotalLessCommission = TempUninvoicedTotal
                        End If
                        DoEvents
                        
                        'debug.print rsIFNewCALLOFFS.AbsolutePosition & " - " & TempUninvoicedTotal & " - " & rsIFNewSALESPERSON!Orderno & " - " & rsIFNewCALLOFFS!coff_no
                        
                        
                        'TESTING
                        'DON'T FORGET TO UN-COMMENT THE PRINTER.ENDDOC BELOW
                        'If StoreBranch = "52" Then
                        '    If WhichCol = 8 Then 'Certain week
                        '    Printer.Print rsIFNewCALLOFFS!Orderno & " | " & Format(TempUninvoicedTotal, "£#,###0")
                        '    End If
                        'End If
                        
                        
                        UninvoicedTotal = UninvoicedTotal + TempUninvoicedTotal
                        UninvoicedTotalLessCommission = UninvoicedTotalLessCommission + TempUninvoicedTotalLessCommission
                        If IsCladding = "*" Then
                        UninvoicedTotalCL = UninvoicedTotalCL + TempUninvoicedTotalCL
                        Else
                            UninvoicedTotal = UninvoicedTotal + 0
                        End If
                        DoEvents

                        'UninvoicedTotal = UninvoicedTotal + (netsp - bp)
                        rsIFNewCALLOFFS.MoveNext
                        DoEvents
                    Loop
                    DoEvents
                    
                    
                    'TESTING
                    'Printer.EndDoc
                    'DoEvents
                    
                    
                    'NET
                    Grid1.TextMatrix(WhichRow, WhichCol + 0) = Format(InvoicedTotalLessCommission + UninvoicedTotalLessCommission, "£#,###0")
                        Total1 = Total1 + InvoicedTotalLessCommission + UninvoicedTotalLessCommission
                    
                    'GROSS
                    Grid1.TextMatrix(WhichRow, WhichCol + 1) = Format(InvoicedTotal + UninvoicedTotal, "£#,###0")
                        Total2 = Total2 + InvoicedTotal + UninvoicedTotal
                    
                    'Grid1.TextMatrix(WhichRow, 12) = Format(InvoicedTotalCL + UninvoicedTotalCL, "#,###0")
                    '    Total3 = Total3 + InvoicedTotalCL + UninvoicedTotalCL
                
NextRowPleaseAI:
                
                Next WhichRow
                
                'NET TOTAL (BOTTOM)
                WhichRow = Grid1.Rows - 2
                Grid1.TextMatrix(WhichRow, WhichCol + 0) = Format(Total1, "£#,###0")
                Call SetCellBold(Grid1, WhichRow, WhichCol, True)
                DoEvents
                
                'GROSS TOTAL (BOTTOM)
                Grid1.TextMatrix(WhichRow, WhichCol + 1) = Format(Total2, "£#,###0")
                Call SetCellBold(Grid1, WhichRow, WhichCol + 1, True)
                
                WhichRow = Grid1.Rows - 1
                Grid1.TextMatrix(WhichRow, WhichCol) = Format(Total2, "£#,###0")
                Call SetCellBold(Grid1, WhichRow, WhichCol, True)
                DoEvents
                
SkipEmptyColumn:
                
            Next WhichCol
            DoEvents
    '        'Grid1.Rows = Grid1.Rows + 2
    '        WhichRow = Grid1.Rows - 1
    '        WhichCol = 10
    '        'Grid1.TextMatrix(WhichRow, 1) = "Total"
    '        Grid1.TextMatrix(WhichRow, WhichCol) = Format(Total1, "#,###0")
    '            Grid1.Row = WhichRow
    '            Grid1.Col = WhichCol
    '            Grid1.CellFontBold = True
    '
    '        WhichCol = 11
    '        Grid1.TextMatrix(WhichRow, 11) = Format(Total2, "#,###0")
    '            Grid1.Row = WhichRow
    '            Grid1.Col = WhichCol
    '            Grid1.CellFontBold = True
    '
    '        WhichCol = 12
    '        Grid1.TextMatrix(WhichRow, 12) = Format(Total3, "#,###0")
    '            Grid1.Row = WhichRow
    '            Grid1.Col = WhichCol
    '            Grid1.CellFontBold = True
        
            'ANTICIPATED INCOME - END ###############################################################################################################################################################
    
    
    Dim NetRowTot As Currency
    Dim GrossRowTot As Currency
    
    'Grid1.Cols = Grid1.Cols + 1
    'WhichCol = Grid1.Cols - 1
    
    'WhichRow = 0
    'Grid1.TextMatrix(WhichRow, WhichCol) = Grid1.TextMatrix(WhichRow, 2)
    'Grid1.Row = WhichRow
    'Grid1.Col = WhichCol
    'Grid1.CellFontBold = True
    'WhichRow = 1
    'Grid1.TextMatrix(WhichRow, WhichCol) = Grid1.TextMatrix(WhichRow, WhichCol - 1)
    'Grid1.Row = WhichRow
    'Grid1.Col = WhichCol
    'Grid1.CellFontBold = True
    'WhichRow = 2
    'Grid1.TextMatrix(WhichRow, WhichCol) = "Totals"
    'Grid1.Row = WhichRow
    'Grid1.Col = WhichCol
    'Grid1.CellFontBold = True
    
    For WhichRow = BranchStartRow To NetTotalRow
    
        NetRowTot = 0
        GrossRowTot = 0
        DoEvents
        
        For WhichCol = 2 To Grid1.Cols - 3
            If Left(Grid1.TextMatrix(BranchStartRow - 1, WhichCol), 3) = "Net" Then
            NetRowTot = NetRowTot + LlunNo(Grid1.TextMatrix(WhichRow, WhichCol))
            Else
                If Left(Grid1.TextMatrix(BranchStartRow - 1, WhichCol), 5) = "Gross" Then
                GrossRowTot = GrossRowTot + LlunNo(Grid1.TextMatrix(WhichRow, WhichCol))
                End If
            End If
        Next WhichCol
        DoEvents
        
        WhichCol = Grid1.Cols - 2
        
        Grid1.TextMatrix(WhichRow, WhichCol) = Format(NetRowTot, "£#,###0")
        Call SetCellBold(Grid1, WhichRow, WhichCol, True)
        DoEvents
        
        WhichCol = Grid1.Cols - 1
        Grid1.TextMatrix(WhichRow, WhichCol) = Format(GrossRowTot, "£#,###0")
        Call SetCellBold(Grid1, WhichRow, WhichCol, True)
        DoEvents
        
    Next WhichRow
    
    'TIDY UP
    WhichRow = Grid1.Rows - 1
    WhichCol = Grid1.Cols - 1
    Grid1.TextMatrix(WhichRow, WhichCol) = Grid1.TextMatrix(WhichRow - 1, WhichCol)
    Call SetCellBold(Grid1, WhichRow, WhichCol, True)
    Grid1.TextMatrix(WhichRow - 1, WhichCol) = ""
    Grid1.TextMatrix(WhichRow, WhichCol - 1) = ""
    DoEvents

Next WhichMonth
DoEvents

FinishItOffNicely:

cmdPrint.Visible = True
DoEvents

Screen.MousePointer = 1
DoEvents

If Command <> "AUTO_WKYANTINC" Then MsgBox "FINSHED RUNNING!", vbInformation, "Weekly Anticipated Income"

End Sub

Private Sub cmdWhat_Click()

MsgBox Grid1.Width
DoEvents

End Sub

Private Sub Form_Activate()

Dim WhenIsCutOff As String

If AlreadyRunningWkyAntInc = True Then Exit Sub

If Command = "AUTO_WKYANTINC" Then
    
    AlreadyRunningWkyAntInc = True
    
    WhenIsCutOff = WhenCutOff(Year(Now), Month(Now), Day(Now))
    DoEvents
    
    If Month(Now) = Month(WhenIsCutOff) And Year(Now) = Year(WhenIsCutOff) Then
        If Day(Now) <= Day(WhenIsCutOff) Then
        txtStartDate = "01/" & Format(DateAdd("m", -1, Now), "MM/YYYY")
        Else
            txtStartDate = "01/" & Format(Now, "MM/YYYY")
        End If
    End If
    DoEvents
    
    cmdWeekly_Click
    DoEvents
    
    cmdExport_Click
    DoEvents
    
    AlreadyRunningWkyAntInc = False
    
    Unload Me
    
End If

End Sub

Private Sub Form_Load()
    InsertDate
    txtProgress.Text = "Select Sales Date...."
    DailySR.Caption = "Daily Sales Report"
    If Not IsDate(dtstartdate) Then
        MsgBox "Not a valid date"
        Exit Sub
    End If
    
    ' get all commission only salespeople from salespersons table into rssalespersons
    ' false in next sub call will get all salespeople but then beware because the ALL becomes all salespeople but could be sorted
    
    Call getSalespersons(True)
    If Not OK Then
        MsgBox "Cant find any Commission only salespersons"
        
    End If
    With rsSalespersons
        lstSalespersons.Clear
        lstSalespersons.AddItem "ALL Commission Salespeople"
        lstPercentages.AddItem "50"
        'lstSalespersons.ItemData(lstSalespersons.NewIndex) = 50
        
        .MoveFirst
        Do Until .EOF
            lstSalespersons.AddItem Trim(!SLPRSNID) & " " & Trim(!slprsnfn) & " " & Trim(!sprsnsln)
            If IsNumeric(!PHONE3) Then
                lstPercentages.AddItem CCur(LlunNo(!PHONE3))
                'lstSalespersons.ItemData(lstSalespersons.NewIndex) = CCur(LlunNo(!PHONE3))
            Else
                lstPercentages.AddItem "0"
                'lstSalespersons.ItemData(lstSalespersons.NewIndex) = 0
            End If
            .MoveNext
        Loop
    End With
    lstSalespersons.ListIndex = 0
    
    Call GridHeaders
    DoEvents
    
    'If DBUser = "SEJ" Then
    cmdWeekly.Visible = True
    'Else
    '    cmdWeekly.Visible = False
    'End If
    DoEvents
    
End Sub

Private Sub cmdNext_Click()
'scroll forward on date
   txtStartDate.Text = Format(CDate(txtStartDate.Text) + 1, gconstDDMMYYYY)
End Sub
Private Sub cmdLast_Click()
'scroll backwards on dates
   txtStartDate.Text = Format(CDate(txtStartDate.Text) - 1, gconstDDMMYYYY)
End Sub

Sub PrintReportDate()
'put todays date on the report
    lblTodaysDate = Format(Date, gconstDDMMYYYY)
End Sub
Sub InsertDate()
'insert todays date in date parameter box
    txtStartDate.Text = Format(Now, gconstDDMMYYYY)
End Sub

Private Sub cmdCalculate_Click()

On Error GoTo err_Handler

Grid1.Visible = False
DoEvents

'call procedures to calculate Daily Sales
SetTMBDaily
DoEvents

'call procedures to calculate cumulative Sales this month
SetTMBCumForMonth
DoEvents

'call procedures to calculate last months Sales
SetTMBLastMonth
DoEvents

'Clear mouse icon and set recordset to nothing
Screen.MousePointer = vbNormal
Set rsDailySR = Nothing

txtProgress.Text = "Report Complete"

cmdPrint.Visible = True

err_Handler:
'enter error handling here

End Sub

Sub SetTMBDaily()
Dim strstartdate As String
Dim strenddate As String
Dim dtWorkDate As Date
Dim strSQL As String
Dim MonthWanted As Integer

'Set screen variables
txtProgress = "Selecting Invoice Details...."
txtProgress.Visible = True
Screen.MousePointer = vbHourglass

'set date variables
lblDailySalesDate = txtStartDate.Text
Call UKDateCheck(txtStartDate, dtWorkDate)
If Not OK Then
  MsgBox "Start Date is invalid", , "Cannot calculate daily figures"
  Exit Sub
End If
strstartdate = Format(dtWorkDate, "mm/dd/yyyy")
strenddate = Format(DateAdd("d", 1, dtWorkDate), "mm/dd/yyyy")

' now set month wanted
If Not OptThisMonth Then dtWorkDate = DateAdd("m", -1, dtWorkDate)
MonthWanted = Month(dtWorkDate)
Label20.Caption = Format(dtWorkDate, "mmm") & " Invoices"

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '12' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRBristol = "0"
    Else
        lblDSRBristol = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing


strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '14' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRCardiff = "0"
    Else
        lblDSRCardiff = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing


strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '18' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRManc = "0"
    Else
        lblDSRManc = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing


strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '19' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRSw = "0"
    Else
        lblDSRSw = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing


strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '21' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRNott = "0"
    Else
        lblDSRNott = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '22' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRBir = "0"
    Else
        lblDSRBir = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing



strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '25' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRGl = "0"
    Else
        lblDSRGl = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '29' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSREd = "0"
    Else
        lblDSREd = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '30' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRRead = "0"
    Else
        lblDSRRead = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '31' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRWit = "0"
    Else
        lblDSRWit = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '32' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSREx = "0"
    Else
        lblDSREx = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '42' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRWin = "0"
    Else
        lblDSRWin = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '44' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRKin = "0"
    Else
        lblDSRKin = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '37' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRBar = "0"
    Else
        lblDSRBar = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '15' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRLs = "0"
    Else
        lblDSRLs = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '40' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRLock = "0"
    Else
        lblDSRLock = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '47' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRMidlands = "0"
    Else
        lblDSRMidlands = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, BRANCH " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch = '51' " _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted _
        & " AND CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " group by Branch "
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRNorthEast = "0"
    Else
        lblDSRNorthEast = Format(rsDailySR!Daily_Sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as total_sales " _
        & " FROM dbo_trnlogsp" _
        & " WHERE CreatdDt >= #" & strstartdate & "#" _
        & " AND CreatdDt < #" & strenddate & "#" _
        & " AND MONTH(TMINVOICEDATE) = " & MonthWanted
Set rsDailySR = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
With rsDailySR
    If rsDailySR.EOF And rsDailySR.BOF Then
        lblDSRTotal = "0"
    Else
        lblDSRTotal = Format(rsDailySR!total_sales / 1000, "#,###")
    End If
End With
Set rsDailySR = Nothing


End Sub

Sub SetTMBCumForMonth()
Dim strstartdate As String
Dim strenddate As String
Dim dtWorkDate As Date
Dim TSQL As String
Dim MonthWanted As Integer
Dim ixx As Integer

Call UKDateCheck(txtStartDate, dtWorkDate)
If Not OK Then
  MsgBox "Start Date is invalid", , "Cannot calculate daily figures"
  Exit Sub
End If

' dtworkdate is a date type
' TMInvoicedate is the Tax Point Date printed on the invoice

' the end of the range is always 1 day after today
'dtworkdate = DateAdd("d", 1, dtworkdate)
'thismonthend = Format(DateSerial(DatePart("yyyy", dtworkdate), DatePart("m", dtworkdate), DatePart("d", dtworkdate)), "mm/dd/yyyy")
'dtworkdate = DateAdd("d", -1, dtworkdate)

'set creatdt to day after chosen date
dtWorkDate = DateAdd("d", 1, dtWorkDate)
CreatdDt = Format(DateSerial(DatePart("yyyy", dtWorkDate), DatePart("m", dtWorkDate), DatePart("d", dtWorkDate)), "mm/dd/yyyy")
dtWorkDate = DateAdd("d", -1, dtWorkDate)

' if last month set dtworkdate to same day in the previous month
If Not OptThisMonth Then dtWorkDate = DateAdd("m", -1, dtWorkDate)
lblCumforLastMonthDate = Format(dtWorkDate, "mmm yyyy")
Label36 = Format(dtWorkDate, "mmm yyyy")

' set start date for Tax Point Date to first day of chosen month
thismonthstart = Format(DateSerial(DatePart("yyyy", dtWorkDate), DatePart("m", dtWorkDate), 1), "mm/dd/yyyy")

' set end date for Tax Point Date to first day of next month
dtWorkDate = DateAdd("m", 1, dtWorkDate)
thismonthend = Format(DateSerial(DatePart("yyyy", dtWorkDate), DatePart("m", dtWorkDate), 1), "mm/dd/yyyy")

ixx = 0
Call TMBcumSelect(12, thismonthstart, thismonthend, 0) ' bristol
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumBristol = "0"
        lblTurnover(ixx) = "0"
    Else
'        lblCumBristol = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumBristol = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommBristol = Format(CommissionPayable(12), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(14, thismonthstart, thismonthend, 0) ' wales
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumCardiff = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumCardiff = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumCardiff = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommWales = Format(CommissionPayable(14), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(15, thismonthstart, thismonthend, 0) ' wakefield
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumLs = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumLs = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumLs = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(18, thismonthstart, thismonthend, 0) ' manchester
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumManc = "0"
        lblTurnover(ixx) = "0"
    Else
'        lblCumManc = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumManc = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(19, thismonthstart, thismonthend, 0) ' swansea
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumSw = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumSw = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumSw = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(21, thismonthstart, thismonthend, 0) ' nottingham
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumNott = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumNott = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumNott = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(22, thismonthstart, thismonthend, 0) ' birmingham
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumBirm = "0"
        lblTurnover(ixx) = "0"
    Else
'        lblCumBirm = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumBirm = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(25, thismonthstart, thismonthend, 0) ' glasgow
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumGl = "0"
        lblTurnover(ixx) = "0"
    Else
'        lblCumGl = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumGl = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(29, thismonthstart, thismonthend, 0) ' edinburgh
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumEd = "0"
        lblTurnover(ixx) = "0"
    Else
'        lblCumEd = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumEd = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(30, thismonthstart, thismonthend, 0) ' reading
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumRead = "0"
        lblTurnover(ixx) = "0"
    Else
'        lblCumRead = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumRead = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommReading = Format(CommissionPayable(30), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(31, thismonthstart, thismonthend, 0) ' witham
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumWit = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumWit = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumWit = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommWitham = Format(CommissionPayable(31), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(32, thismonthstart, thismonthend, 0) ' exeter
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumEx = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumEx = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumEx = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommExeter = Format(CommissionPayable(32), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing


ixx = ixx + 1
Call TMBcumSelect(42, thismonthstart, thismonthend, 0) ' scotland
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumWin = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumWin = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumWin = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommScotland = Format(CommissionPayable(42), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(44, thismonthstart, thismonthend, 0) ' northern
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumKing = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumKing = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumKing = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommNorthern = Format(CommissionPayable(44), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(37, thismonthstart, thismonthend, 0) ' london
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumBar = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumBar = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumBar = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommLondon = Format(CommissionPayable(37), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(40, thismonthstart, thismonthend, 0) ' Cladding
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumLock = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumLock = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumLock = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommExeter = Format(CommissionPayable(40), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(47, thismonthstart, thismonthend, 0) ' midlands
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumMidlands = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumLock = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumMidlands = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommMidland = Format(CommissionPayable(47), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

ixx = ixx + 1
Call TMBcumSelect(51, thismonthstart, thismonthend, 0) ' north east
With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblCumNorthEast = "0"
        lblTurnover(ixx) = "0"
    Else
'       lblCumLock = Format((!daily_sales - !daily_BP - !daily_Disc) / 1000, "#,###")
        lblCumNorthEast = Format(!Daily_Sales - !daily_BP - !daily_Disc, "#,###0")
        lblTurnover(ixx) = Format(!Daily_Sales, "#,###0")  '/ 1000, "#,###0.00")
        lblCommNorthEast = Format(CommissionPayable(51), "####0")
    End If
End With
DoEvents
Set rsCum = Nothing

'calculate total

TSQL = "SELECT sum(SPLinevalGBP) as Total_Sales,sum(BPtheolinevalgbp) as Total_BP,sum(SPDiscValGBP)as Total_Disc " _
        & " FROM dbo_trnlogsp" _
        & " WHERE TMInvoiceDate >= #" & thismonthstart & "#" _
        & " AND TMInvoiceDate < #" & thismonthend & "#" _
        & " AND CREATDDT < #" & CreatdDt & "#" _
        & " AND BRANCH <> '01'"

Set rsCum = dbCM.OpenRecordset(TSQL, dbOpenSnapshot) 'dbSQLPassThrough

With rsCum
    If rsCum.EOF And rsCum.BOF Then
        lblTurnTotal = "0"
        lblCumTotal = "0"
    Else
       lblTurnTotal = Format(!total_sales, "#,###0")  '/ 1000, "#,###0.00")
'       lblCumTotal = Format((!total_sales - !total_BP) / 1000, "#,###")
        lblCumTotal = Format(!total_sales - !total_BP - !total_Disc, "#,###0")
    End If
End With

' calculate commission total
gcurWork = Val(lblCommNorthEast) + Val(lblCommNorthern) + Val(lblCommScotland)
gcurWork = gcurWork + Val(lblCommReading) + Val(lblCommWales) + Val(lblCommBristol) + Val(lblCommExeter)
gcurWork = gcurWork + Val(lblCommWitham) + Val(lblCommMidland) + Val(lblCommLondon)
lblCommTotal = Format(gcurWork, "#,##0")
DoEvents
Set rsCum = Nothing

End Sub

Sub SetTMBLastMonth()
Dim strstartdate As String
Dim strenddate As String
Dim dtWorkDate As Date
Dim strSQL As String
Dim MonthWanted As Integer
Dim lastmonthstart As String
Dim lastmonthend As String

'Dim dtTempDate As Date

Call UKDateCheck(txtStartDate, dtWorkDate)
If Not OK Then
  MsgBox "Start Date is invalid", , "Cannot calculate daily figures"
  Exit Sub
End If
If Not OptThisMonth Then dtWorkDate = DateAdd("m", -1, dtWorkDate)
lastmonthend = Format(DateSerial(DatePart("yyyy", dtWorkDate), DatePart("m", dtWorkDate), 1), "mm/dd/yyyy")
' subtract 1 month from current date to give last month
dtWorkDate = DateAdd("m", -1, dtWorkDate)
lastmonthstart = Format(DateSerial(DatePart("yyyy", dtWorkDate), DatePart("m", dtWorkDate), 1), "mm/dd/yyyy")
lblDatelastmonth = Format(dtWorkDate, "mmm yyyy")

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='12' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYBristol = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYBristol = 0
End If
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='14' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYCardiff = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYCardiff = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='15' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYLs = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYLs = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='18' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYManc = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYManc = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='19' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYSw = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYSw = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='21' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYNott = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYNott = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='22' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYBirm = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYBirm = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='25' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYGl = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYGl = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='29' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYEd = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYEd = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='30' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYRead = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYRead = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='31' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYWit = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYWit = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='32' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYEx = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYEx = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='42' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYWin = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYWin = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='44' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYKing = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYKing = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='37' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYBar = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYBar = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='40' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYLock = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYLock = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='47' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYMidlands = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYMidlands = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Daily_Sales, Branch " _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch ='51' " _
         & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#" _
        & " group by Branch "
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYNorthEast = Format(rsLastMonth!Daily_Sales / 1000, "#,###0")
Else
    lblTYNorthEast = 0
End If
DoEvents
Set rsLastMonth = Nothing

strSQL = "SELECT sum(SPLinevalGBP) as Total_Sales" _
        & " FROM dbo_trnlogsp" _
        & " WHERE Branch LIKE '*' " _
        & " AND tminvoicedate >= #" & lastmonthstart & "#" _
        & " AND tminvoicedate < #" & lastmonthend & "#"
Set rsLastMonth = dbCM.OpenRecordset(strSQL, dbOpenSnapshot) 'dbSQLPassThrough
If Not rsLastMonth.EOF Then
lblTYTotal = Format(rsLastMonth!total_sales / 1000, "#,###0")
Else
    lblTYTotal = 0
End If
DoEvents
Set rsLastMonth = Nothing

End Sub

Private Sub lstSalespersons_Click()

lstPercentages.ListIndex = lstSalespersons.ListIndex
DoEvents

End Sub
