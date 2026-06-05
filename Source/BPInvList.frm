VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form BPInvList 
   Caption         =   "Outstanding SPs for Supplier"
   ClientHeight    =   3390
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6375
   ControlBox      =   0   'False
   Icon            =   "BPInvList.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3390
   ScaleWidth      =   6375
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   5400
      TabIndex        =   2
      Top             =   2760
      Width           =   855
   End
   Begin VB.CommandButton btnSelect 
      Caption         =   "&Select"
      Height          =   495
      Left            =   4440
      TabIndex        =   1
      Top             =   2760
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid grdSPPend 
      Height          =   2655
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   4683
      _Version        =   393216
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
   End
End
Attribute VB_Name = "BPInvList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btncancel_Click()
gboolCancelled = True
Unload BPInvList
End Sub

Private Sub btnSelect_Click()
grdSPPend.Col = 0
BPInvMain.txtAdviceNote = grdSPPend.Text
Unload BPInvList
End Sub

Private Sub Form_Activate()
If gboolCancelled = True Then
    Unload BPInvList
End If
End Sub

Private Sub Form_Load()
qsql = "SELECT DISTINCT dbo_sidetpend.advicenote,dbo_siheadpend.tminvoicedate,dbo_siheadpend.deliverydate FROM " & _
    "dbo_siheadpend,dbo_sidetpend " & _
    "WHERE supplier='" + Left(BPInvMain.cmbSupplier, 10) + "' AND " & _
    "dbo_siheadpend.branch='" + gstrBranchNumber + "' AND " & _
    "dbo_siheadpend.tminvoiceno=dbo_sidetpend.tminvoiceno"
    
Set rsList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsList.BOF And rsList.EOF Then
    MsgBox "There are no SP Invoices pending BP Invoices for this supplier", vbOKOnly, "No SP Invoices"
    gboolCancelled = True
    BPInvList.Visible = False
    Exit Sub
End If

rsList.MoveLast
rsList.MoveFirst

grdSPPend.Cols = 3
grdSPPend.ColWidth(0) = 1900
grdSPPend.ColWidth(1) = 1900
grdSPPend.ColWidth(2) = 1900
grdSPPend.Rows = rsList.RecordCount + 1
grdSPPend.FixedRows = 1
grdSPPend.FixedCols = 0
grdSPPend.Row = 0
grdSPPend.Col = 0
grdSPPend.Text = "Advice Note"
grdSPPend.Col = 1
grdSPPend.Text = "SP Date"
grdSPPend.Col = 2
grdSPPend.Text = "Delivery Date"

Do While Not rsList.EOF
    grdSPPend.Row = grdSPPend.Row + 1
    grdSPPend.Col = 0
    grdSPPend.Text = Trim(rsList!AdviceNote)
    grdSPPend.Col = 1
    grdSPPend.Text = Format(rsList!TMInvoiceDate, gconstDDMMYYYY)
    grdSPPend.Col = 2
    grdSPPend.Text = Format(rsList!DeliveryDate, gconstDDMMYYYY)
    rsList.MoveNext
Loop

grdSPPend.Row = 1

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsList = Nothing
End Sub

Private Sub grdSPPend_DblClick()
btnSelect_Click
End Sub
