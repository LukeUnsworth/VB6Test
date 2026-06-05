VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form SupplrChoose 
   Caption         =   "Select Supplier for Works"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   ControlBox      =   0   'False
   Icon            =   "SupplrChoose.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "&Select"
      Height          =   495
      Left            =   3600
      TabIndex        =   4
      Top             =   2640
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdSuppliers 
      Height          =   1575
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   2778
      _Version        =   393216
      Cols            =   1
      AllowBigSelection=   0   'False
   End
   Begin VB.TextBox txtWorksCode 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      MaxLength       =   10
      TabIndex        =   1
      Top             =   120
      Width           =   1695
   End
   Begin VB.Label Label2 
      Caption         =   "Which supplier ran this works at time of delivery?"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   4335
   End
   Begin VB.Label Label1 
      Caption         =   "Works Code:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "SupplrChoose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Label14_Click()

End Sub

Private Sub Command1_Click()
Command1.Enabled = False
rsWks.MoveFirst
rsWks.Move grdSuppliers.Row - 1
Command1.Enabled = True
Unload SupplrChoose
End Sub

Private Sub Form_Load()
txtWorksCode = Trim(rsCoffLine!works)
grdSuppliers.Cols = 1
grdSuppliers.Rows = rsWks.RecordCount + 1
grdSuppliers.FixedRows = 1
grdSuppliers.FixedCols = 0
grdSuppliers.Col = 0
grdSuppliers.Row = 0
grdSuppliers.ColWidth(0) = 3000
grdSuppliers.Text = "Supplier ID"
rsWks.MoveFirst
Do While Not rsWks.EOF
    grdSuppliers.Row = grdSuppliers.Row + 1
    grdSuppliers.Text = Trim(rsWks!vendorid)
    rsWks.MoveNext
Loop

End Sub

Private Sub grdSuppliers_DblClick()
rsWks.MoveFirst
rsWks.Move grdSuppliers.Row - 1
Unload SupplrChoose

End Sub
