VERSION 5.00
Begin VB.Form SPPFInvPrint 
   Caption         =   "Print Pro Forma Invoices"
   ClientHeight    =   1005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4995
   Icon            =   "SPPFInvPrint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1005
   ScaleWidth      =   4995
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmblive 
      Height          =   315
      Left            =   2085
      TabIndex        =   3
      Top             =   120
      Width           =   2805
   End
   Begin VB.CommandButton btnPrint 
      Caption         =   "&Print"
      Height          =   315
      Left            =   2085
      TabIndex        =   1
      Top             =   555
      Width           =   1335
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   3525
      TabIndex        =   2
      Top             =   555
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Print Pro-Forma Number:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   3015
   End
End
Attribute VB_Name = "SPPFInvPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload SPPFInvPrint
End Sub

Private Sub btnPrint_Click()

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

btnPrint.Enabled = False

is_CopyInvoice = False

' Populate rsSiHead with selected invoice
qsql = "SELECT * FROM dbo_pfsihead WHERE tminvoiceno='" + Trim(cmblive) + "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
    MsgBox "There are no pro formas in that batch!", vbOKOnly, "Printing problem"
    Exit Sub
End If

rsSiHead.MoveLast
rsSiHead.MoveFirst

Do While Not rsSiHead.EOF
    
    PFInvoicePrint (Trim(rsSiHead!TMInvoiceNo))
    DoEvents
    rsSiHead.MoveNext
Loop
btnPrint.Enabled = True

Unload SPPFInvPrint

End Sub

Private Sub Form_Load()
'qsql = "SELECT tminvoiceno from dbo_pfsihead WHERE branch='" + gstrBranchNumber + "' ORDER BY creatddt desc"
qsql = "SELECT tminvoiceno from dbo_pfsihead ORDER BY creatddt desc"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSPBatches.BOF = False And rsSPBatches.EOF = False Then
    rsSPBatches.MoveFirst
    Do While Not rsSPBatches.EOF
        cmblive.AddItem rsSPBatches!TMInvoiceNo
        rsSPBatches.MoveNext
    Loop
End If


End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSiHead = Nothing
Set rsSiDet = Nothing
Set rsSPBatches = Nothing
End Sub
