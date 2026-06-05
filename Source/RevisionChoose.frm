VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form RevisionChoose 
   Caption         =   "Select the correct revision to use"
   ClientHeight    =   3555
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8430
   Icon            =   "RevisionChoose.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3555
   ScaleWidth      =   8430
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSelect 
      Caption         =   "&Select"
      Height          =   615
      Left            =   7320
      TabIndex        =   5
      Top             =   2880
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdRevision 
      Height          =   1695
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   8235
      _ExtentX        =   14526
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
      Width           =   6675
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   360
      Width           =   6675
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   6675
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
Attribute VB_Name = "RevisionChoose"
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
    rsAltRevs.MoveFirst
    rsAltRevs.Move grdRevision.Row - 2
End If

Unload RevisionChoose

End Sub

Private Sub Form_Load()

Dim LastDate As Date

grdRevision.AllowUserResizing = flexResizeColumns
grdRevision.SelectionMode = flexSelectionByRow

grdRevision.Rows = rsAltRevs.RecordCount + 1
grdRevision.Cols = 8
grdRevision.FixedRows = 1
grdRevision.FixedCols = 0
grdRevision.ColWidth(0) = 1000
grdRevision.ColWidth(1) = 1200
grdRevision.ColWidth(2) = 1000
grdRevision.ColWidth(3) = 1000
grdRevision.ColWidth(4) = 1000
grdRevision.ColWidth(5) = 1000
grdRevision.ColWidth(6) = 1000
grdRevision.ColWidth(7) = 1000
grdRevision.Rows = 2

grdRevision.Row = 0
grdRevision.Col = 0
grdRevision.Text = "Revision #"
grdRevision.Col = 1
grdRevision.Text = "Effective From"
grdRevision.Col = 2
grdRevision.Text = "SP (" & getCurrencySymbol(SPInvMain.txtSPCurr) & ")"
grdRevision.Col = 3
grdRevision.Text = "BP (" & getCurrencySymbol(SPInvMain.txtBPCurr) & ")"
grdRevision.Col = 4
grdRevision.Text = "Per"
grdRevision.Col = 5
grdRevision.Text = "Haul (" & getCurrencySymbol(SPInvMain.txtHaulCurr) & ")"
grdRevision.Col = 6
grdRevision.Text = "Haul Per"
grdRevision.Col = 7
grdRevision.Text = "SP Discount %"

rsAltRevs.MoveFirst
txtDesc1 = IIf(IsNull(rsTmp!description1), "", rsTmp!description1)
txtDesc2 = IIf(IsNull(rsTmp!description2), "", rsTmp!description2)
txtDesc3 = IIf(IsNull(rsTmp!description3), "", rsTmp!description3)

grdRevision.Row = 1
grdRevision.Col = 0
grdRevision.Text = rsTmp!Rev
grdRevision.Col = 1
grdRevision.Text = rsTmp!date_effective
grdRevision.Col = 2
If SPInvMain.txtSPCurr = "GBP" Then
    grdRevision.Text = Format(rsTmp!SPGBP, "########0.00##")
Else
    grdRevision.Text = Format(rsTmp!SPEUR, "########0.00##")
End If
grdRevision.Col = 3
If SPInvMain.txtBPCurr = "GBP" Then
    grdRevision.Text = Format(rsTmp!GoodsGBP, "########0.00##")
Else
    grdRevision.Text = Format(rsTmp!GoodsEUR, "########0.00##")
End If
grdRevision.Col = 4
grdRevision.Text = rsTmp!SPPer
grdRevision.Col = 5
If SPInvMain.txtHaulCurr = "GBP" Then
    grdRevision.Text = Format(rsTmp!HaulGBP, "########0.00##")
Else
    grdRevision.Text = Format(rsTmp!HaulEUR, "########0.00##")
End If
grdRevision.Col = 6
grdRevision.Text = Trim(rsTmp!HaulPer)
grdRevision.Col = 7
grdRevision.Text = Format(rsTmp!SPdisc, "####.00##")

Do While Not rsAltRevs.EOF
    LastDate = Format(rsAltRevs!date_effective, gconstDDMMYYYY)
    grdRevision.Rows = grdRevision.Rows + 1
    grdRevision.Row = grdRevision.Row + 1
    grdRevision.Col = 0
    grdRevision.Text = rsAltRevs!Rev
    grdRevision.Col = 1
    grdRevision.Text = rsAltRevs!date_effective
    grdRevision.Col = 2
    If SPInvMain.txtSPCurr = "GBP" Then
        grdRevision.Text = Format(rsAltRevs!SPGBP, "########0.00##")
    Else
        grdRevision.Text = Format(rsAltRevs!SPEUR, "########0.00##")
    End If
    grdRevision.Col = 3
    If SPInvMain.txtBPCurr = "GBP" Then
        grdRevision.Text = Format(rsAltRevs!GoodsGBP, "########0.00##")
    Else
        grdRevision.Text = Format(rsAltRevs!GoodsEUR, "########0.00##")
    End If
    grdRevision.Col = 4
    grdRevision.Text = rsAltRevs!SPPer
    grdRevision.Col = 5
    If SPInvMain.txtHaulCurr = "GBP" Then
        grdRevision.Text = Format(rsAltRevs!HaulGBP, "########0.00##")
    Else
        grdRevision.Text = Format(rsAltRevs!HaulEUR, "########0.00##")
    End If
    grdRevision.Col = 6
    grdRevision.Text = Trim(rsAltRevs!HaulPer)
    grdRevision.Col = 7
    grdRevision.Text = Format(rsAltRevs!SPdisc, "####.00##")
    rsAltRevs.MoveNext
Loop
grdRevision.Row = 1
'grdRevision.HighLight = True



End Sub

Private Sub grdRevision_DblClick()
btnSelect_Click
End Sub
