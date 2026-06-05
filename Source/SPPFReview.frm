VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form SPPFReview 
   Caption         =   "Review Pro Forma Invoices"
   ClientHeight    =   5115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9165
   Icon            =   "SPPFReview.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5115
   ScaleWidth      =   9165
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Done"
      Height          =   315
      Left            =   7695
      TabIndex        =   1
      Top             =   4665
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdPF 
      Height          =   4455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8940
      _ExtentX        =   15769
      _ExtentY        =   7858
      _Version        =   393216
   End
End
Attribute VB_Name = "SPPFReview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
Unload SPPFReview
End Sub

Private Sub Form_Activate()
If rsProFormas.BOF And rsProFormas.EOF Then
    Unload SPPFReview
End If
End Sub

Private Sub Form_Load()
SPPFReview.Caption = SPPFReview.Caption + " for customer " + Trim(PFCustCode)

RefreshGrid

End Sub


Sub RefreshGrid()
qsql = "SELECT * FROM dbo_pfsihead WHERE customer='" + Trim(PFCustCode) + "' AND " & _
    "branch='" + gstrBranchNumber + "' ORDER BY tminvoiceno"
Set rsProFormas = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsProFormas.BOF And rsProFormas.EOF Then
    MsgBox "No pro forma invoices exist for this customer.", vbOKOnly, "No Data"
    Exit Sub
End If

rsProFormas.MoveLast
rsProFormas.MoveFirst

grdPF.Cols = 8
grdPF.Rows = rsProFormas.RecordCount + 1
grdPF.FixedRows = 1
grdPF.FixedCols = 0
grdPF.AllowUserResizing = flexResizeColumns
grdPF.SelectionMode = flexSelectionByRow

grdPF.Row = 0
grdPF.Col = 0
grdPF.Text = "Invoice No"
grdPF.Col = 1
grdPF.Text = "Advice Note"
grdPF.Col = 2
grdPF.Text = "Invoice Date"
grdPF.Col = 3
grdPF.Text = "Nett Value"
grdPF.Col = 4
grdPF.Text = "Tax Value"
grdPF.Col = 5
grdPF.Text = "Gross Value"
grdPF.Col = 6
grdPF.Text = "Created On"
grdPF.Col = 7
grdPF.Text = "Created By"

grdPF.ColWidth(0) = 1000
grdPF.ColWidth(1) = 1000
grdPF.ColWidth(2) = 1200
grdPF.ColWidth(3) = 1000
grdPF.ColWidth(4) = 1000
grdPF.ColWidth(5) = 1000
grdPF.ColWidth(6) = 1000
grdPF.ColWidth(7) = 1000

Do While Not rsProFormas.EOF
    grdPF.Row = grdPF.Row + 1
    grdPF.Col = 0
    grdPF.CellAlignment = 1
    grdPF.Text = rsProFormas!TMInvoiceNo
    grdPF.Col = 1
    grdPF.CellAlignment = 1
    grdPF.Text = rsProFormas!AdviceNote
    grdPF.Col = 2
    grdPF.CellAlignment = 1
    grdPF.Text = rsProFormas!TMInvoiceDate
    grdPF.Col = 3
    grdPF.CellAlignment = 7
    grdPF.Text = Format(rsProFormas!netValue, "#########0.00")
    grdPF.Col = 4
    grdPF.CellAlignment = 7
    grdPF.Text = Format(rsProFormas!TaxValue, "#########0.00")
    grdPF.Col = 5
    grdPF.CellAlignment = 7
    grdPF.Text = Format(rsProFormas!GrossValue, "#########0.00")
    grdPF.Col = 6
    grdPF.CellAlignment = 1
    grdPF.Text = rsProFormas!CreatdDt
    grdPF.Col = 7
    grdPF.CellAlignment = 1
    grdPF.Text = rsProFormas!CreatdBy
    rsProFormas.MoveNext
Loop


End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsProFormas = Nothing
End Sub

Private Sub grdPF_DblClick()
rsProFormas.MoveFirst
rsProFormas.Move grdPF.Row - 1
PFViewOnly = True
SPPFInvMain.Show vbModal

RefreshGrid
Form_Activate
End Sub
