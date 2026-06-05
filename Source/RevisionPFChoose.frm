VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form RevisionPFChoose 
   Caption         =   "Select the correct revision to use"
   ClientHeight    =   3555
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6960
   Icon            =   "RevisionPFChoose.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3555
   ScaleWidth      =   6960
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSelect 
      Caption         =   "&Select"
      Height          =   615
      Left            =   5760
      TabIndex        =   5
      Top             =   2880
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdRevision 
      Height          =   1695
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   2990
      _Version        =   393216
   End
   Begin VB.TextBox txtDesc3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   600
      Width           =   5175
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   360
      Width           =   5175
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   5175
   End
   Begin VB.Label Label1 
      Caption         =   "Product Description"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "RevisionPFChoose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnSelect_Click()

If grdRevision.Row = 1 Then
    RevType = "L"
Else
    RevType = "R"
    rsPF_AltRevs.MoveFirst
    rsPF_AltRevs.Move grdRevision.Row - 2
End If

Unload RevisionChoose

End Sub

Private Sub Form_Load()

Dim LastDate As Date

grdRevision.AllowUserResizing = flexResizeColumns
grdRevision.SelectionMode = flexSelectionByRow

grdRevision.Rows = rsPF_AltRevs.RecordCount + 1
grdRevision.Cols = 6
grdRevision.FixedRows = 1
grdRevision.FixedCols = 0
grdRevision.ColWidth(0) = 1000
grdRevision.ColWidth(1) = 1200
grdRevision.ColWidth(2) = 1000
grdRevision.ColWidth(3) = 1000
grdRevision.ColWidth(4) = 1000
grdRevision.ColWidth(5) = 1000
grdRevision.Rows = 2

grdRevision.Row = 0
grdRevision.Col = 0
grdRevision.Text = "Revision #"
grdRevision.Col = 1
grdRevision.Text = "Effective From"
grdRevision.Col = 2
grdRevision.Text = "SP GBP"
grdRevision.Col = 3
grdRevision.Text = "BP GBP"
grdRevision.Col = 4
grdRevision.Text = "Per"
grdRevision.Col = 5
grdRevision.Text = "SP Discount %"

rsPF_AltRevs.MoveFirst
txtDesc1 = IIf(IsNull(rsPF_tmp!description1), "", rsPF_tmp!description1)
txtDesc2 = IIf(IsNull(rsPF_tmp!description2), "", rsPF_tmp!description2)
txtDesc3 = IIf(IsNull(rsPF_tmp!description3), "", rsPF_tmp!description3)

grdRevision.Row = 1
grdRevision.Col = 0
grdRevision.Text = rsPF_tmp!Rev
grdRevision.Col = 1
grdRevision.Text = rsPF_tmp!date_effective
grdRevision.Col = 2
grdRevision.Text = Format(rsPF_tmp!SPGBP, "########0.00")
grdRevision.Col = 3
grdRevision.Text = Format(rsPF_tmp!Goodsgbp, "########0.00")
grdRevision.Col = 4
grdRevision.Text = rsPF_tmp!SPPer
grdRevision.Col = 5
grdRevision.Text = Format(rsPF_tmp!spdisc, "####.00")

Do While Not rsPF_AltRevs.EOF
    If Format(rsPF_AltRevs!date_effective, gconstDDMMYYYY) <> LastDate Then
        LastDate = Format(rsPF_AltRevs!date_effective, gconstDDMMYYYY)
        grdRevision.Rows = grdRevision.Rows + 1
        grdRevision.Row = grdRevision.Row + 1
        grdRevision.Col = 0
        grdRevision.Text = rsPF_AltRevs!Rev
        grdRevision.Col = 1
        grdRevision.Text = rsPF_AltRevs!date_effective
        grdRevision.Col = 2
        grdRevision.Text = Format(rsPF_AltRevs!SPGBP, "########0.00")
        grdRevision.Col = 3
        grdRevision.Text = Format(rsPF_AltRevs!Goodsgbp, "########0.00")
        grdRevision.Col = 4
        grdRevision.Text = rsPF_AltRevs!SPPer
        grdRevision.Col = 5
        grdRevision.Text = Format(rsPF_AltRevs!spdisc, "####.00")
    End If
    rsPF_AltRevs.MoveNext
Loop


End Sub

Private Sub grdRevision_DblClick()
btnSelect_Click
End Sub
