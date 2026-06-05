VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form BPInvPostFailures 
   Caption         =   "BP Invoices unable to post"
   ClientHeight    =   4800
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9270
   Icon            =   "BPInvPostFailures.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4800
   ScaleWidth      =   9270
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "&Done"
      Height          =   615
      Left            =   8040
      TabIndex        =   2
      Top             =   4080
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdBad 
      Height          =   3495
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   6165
      _Version        =   393216
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "The Purchase invoices listed below could not post. They remain as unposted invoices."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9015
   End
End
Attribute VB_Name = "BPInvPostFailures"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
Unload BPInvPostFailures
End Sub

Private Sub Form_Load()

rsBadLines.MoveLast
rsBadLines.MoveFirst

grdBad.Rows = rsBadLines.RecordCount + 1
grdBad.FixedRows = 1
grdBad.FixedCols = 0
grdBad.Cols = 7
grdBad.AllowUserResizing = flexResizeColumns
grdBad.ColWidth(0) = 1100
grdBad.ColWidth(1) = 800
grdBad.ColWidth(2) = 800
grdBad.ColWidth(3) = 1200
grdBad.ColWidth(4) = 800
grdBad.ColWidth(5) = 800
grdBad.ColWidth(6) = 5000

grdBad.Row = 0
grdBad.Col = 0
grdBad.Text = "Supplier"
grdBad.Col = 1
grdBad.Text = "Invoice"
grdBad.Col = 2
grdBad.Text = "Date"
grdBad.Col = 3
grdBad.Text = "Deals"
grdBad.Col = 4
grdBad.Text = "Created on"
grdBad.Col = 5
grdBad.Text = "Created By"
grdBad.Col = 6
grdBad.Text = "Reason for rejection"

Do While Not rsBadLines.EOF
    grdBad.Row = grdBad.Row + 1
    grdBad.Col = 0
    grdBad.CellAlignment = 0
    grdBad.Text = Trim(rsBadLines!Supplier)
    grdBad.Col = 1
    grdBad.CellAlignment = 0
    grdBad.Text = Trim(rsBadLines!SupplrInvNo)
    grdBad.Col = 2
    grdBad.CellAlignment = 0
    grdBad.Text = Trim(rsBadLines!InvoiceDate)
    grdBad.Col = 3
    grdBad.CellAlignment = 0
    grdBad.Text = Trim(rsBadLines!DynDocNo)
    grdBad.Col = 4
    grdBad.CellAlignment = 0
    grdBad.Text = Trim(rsBadLines!CreatdDt)
    grdBad.Col = 5
    grdBad.CellAlignment = 0
    grdBad.Text = Trim(rsBadLines!CreatdBy)
    grdBad.Col = 6
    grdBad.CellAlignment = 0
    grdBad.Text = IIf(IsNull(rsBadLines!reason), "", Trim(rsBadLines!reason))
    rsBadLines.MoveNext
Loop
End Sub
