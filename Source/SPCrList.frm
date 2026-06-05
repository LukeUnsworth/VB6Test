VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form SPCrList 
   Caption         =   "SP Invoices for customer"
   ClientHeight    =   3930
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7965
   Icon            =   "SPCrList.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3930
   ScaleWidth      =   7965
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.CommandButton btnSelect 
      Caption         =   "&Select"
      Height          =   495
      Left            =   6120
      TabIndex        =   2
      Top             =   3360
      Width           =   855
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   7080
      TabIndex        =   1
      Top             =   3360
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid grdSPPend 
      Height          =   3255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   5741
      _Version        =   393216
      AllowBigSelection=   0   'False
      SelectionMode   =   1
      AllowUserResizing=   1
   End
End
Attribute VB_Name = "SPCrList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btncancel_Click()
gboolCancelled = True
Unload SPCrList
End Sub

Private Sub btnSelect_Click()
grdSPPend.Col = 0
Screen.MousePointer = 11
DoEvents
'MJB ALTERED THE FOLLOWING AS IT WAS ORIGINALLY SET UP JUST FOR SPSPINVMAIN OPTION
'21/12/99
Select Case WHAT_CREDIT_LIST
    Case "SPSPINVMAIN"
        SPSPInvMain.txtSPInvNo = grdSPPend.Text
    Case "SPADDINVMAIN"
        SPAddInvMain.txtSPInvNo = grdSPPend.Text
    Case "SPCREDITMAIN"
        SPCreditMain.txtSPInvNo = grdSPPend.Text
    Case "BPAdjustMain"
        BPAdjustMain.txtSPInvNo = grdSPPend.Text
End Select
Unload SPCrList
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub Form_Activate()

If gboolCancelled = True Then
Unload SPCrList
End If

End Sub

Private Sub Form_Load()
'MJB ALTERED THE FOLLOWING AS IT WAS ORIGINALLY SET UP JUST FOR SPSPINVMAIN OPTION
'21/12/99
Select Case WHAT_CREDIT_LIST
    Case "SPSPINVMAIN"
        qsql = "SELECT advicenote,tminvoiceno,tminvoicedate,deliverydate FROM " & _
            "dbo_sihead WHERE customer='" + Left(SPSPInvMain.cmbCustomers, 10) + "' AND " & _
            "branch='" + gstrBranchNumber + "' ORDER BY tminvoiceno"
    Case "SPADDINVMAIN"
        qsql = "SELECT advicenote,tminvoiceno,tminvoicedate,deliverydate FROM " & _
            "dbo_sihead WHERE customer='" + Left(SPAddInvMain.cmbCustomers, 10) + "' AND " & _
            "branch='" + gstrBranchNumber + "' ORDER BY tminvoiceno"
    Case "SPCREDITMAIN"
        qsql = "SELECT advicenote,tminvoiceno,tminvoicedate,deliverydate FROM " & _
            "dbo_sihead WHERE customer='" + Left(SPCreditMain.cmbCustomers, 10) + "' AND " & _
            "branch='" + gstrBranchNumber + "' ORDER BY tminvoiceno"
    Case "BPAdjustMain"
        qsql = "SELECT DISTINCT advicenote,tminvoiceno,tminvoicedate,deliverydate FROM " & _
            "dbo_trnlogsp WHERE CustomerCodeAmended='" + Left(BPAdjustMain.cmbCustomers, 10) + "' AND " & _
            "branch='" + gstrBranchNumber + "' ORDER BY tminvoiceno"
        'qsql = "SELECT advicenote,tminvoiceno,tminvoicedate,deliverydate FROM " & _
        '    "dbo_sihead WHERE customer='" + Left(BPAdjustMain.cmbCustomers, 10) + "' AND " & _
        '    "branch='" + gstrBranchNumber + "' ORDER BY tminvoiceno"
End Select

Set rsList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsList.BOF And rsList.EOF Then
    MsgBox "There are no SP Invoices for this customer", vbOKOnly, "No SP Invoices"
    gboolCancelled = True
    SPCrList.Visible = False
    Exit Sub
End If

rsList.MoveLast
rsList.MoveFirst

grdSPPend.Cols = 4
grdSPPend.ColWidth(0) = 1900
grdSPPend.ColAlignment(0) = 1
grdSPPend.ColWidth(1) = 1900
grdSPPend.ColAlignment(1) = 1
grdSPPend.ColWidth(2) = 1900
grdSPPend.ColAlignment(2) = 1
grdSPPend.ColWidth(3) = 1900
grdSPPend.ColAlignment(3) = 1
grdSPPend.Rows = rsList.RecordCount + 1
grdSPPend.FixedRows = 1
grdSPPend.FixedCols = 0
grdSPPend.Row = 0
grdSPPend.Col = 0
grdSPPend.Text = "SP Invoice No."
grdSPPend.Col = 1
grdSPPend.Text = "Advice Note"
grdSPPend.Col = 2
grdSPPend.Text = "SP Date"
grdSPPend.Col = 3
grdSPPend.Text = "Delivery Date"

Do While Not rsList.EOF
    grdSPPend.Row = grdSPPend.Row + 1
    grdSPPend.Col = 0
    grdSPPend.Text = Trim(rsList!TMInvoiceNo)
    grdSPPend.Col = 1
    grdSPPend.Text = Trim(rsList!AdviceNote)
    grdSPPend.Col = 2
    grdSPPend.Text = Format(rsList!TMInvoiceDate, gconstDDMMYYYY)
    grdSPPend.Col = 3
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
