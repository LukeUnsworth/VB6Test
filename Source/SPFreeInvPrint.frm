VERSION 5.00
Begin VB.Form SPFreeInvPrint 
   Caption         =   "Print Freeform SP Invoice"
   ClientHeight    =   1005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4995
   Icon            =   "SPFreeInvPrint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1005
   ScaleWidth      =   4995
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   3525
      TabIndex        =   2
      Top             =   555
      Width           =   1335
   End
   Begin VB.CommandButton btnPrint 
      Caption         =   "&Print"
      Height          =   315
      Left            =   2085
      TabIndex        =   1
      Top             =   555
      Width           =   1335
   End
   Begin VB.ComboBox cmblive 
      Height          =   315
      Left            =   2085
      TabIndex        =   0
      Top             =   120
      Width           =   2805
   End
   Begin VB.Label Label1 
      Caption         =   "Print Invoice Number:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   165
      Width           =   3015
   End
End
Attribute VB_Name = "SPFreeInvPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btncancel_Click()
Unload SPFreeInvPrint
End Sub

Private Sub btnPrint_Click()

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

If FFInvMode = "O" Then
    is_CopyInvoice = False
Else
    is_CopyInvoice = True
End If

' Populate rsSiHead with selected invoice
qsql = "SELECT * FROM dbo_spffinv WHERE tminvoiceno='" + Trim(cmblive) + "' AND branch='" + gstrBranchNumber + "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
    MsgBox "Problem with invoice!", vbOKOnly, "Printing problem"
    Exit Sub
End If

rsSiHead.MoveLast
rsSiHead.MoveFirst

Do While Not rsSiHead.EOF
    SPFFInvoicePrint (Trim(rsSiHead!TMInvoiceNo))
    DoEvents
    rsSiHead.MoveNext
Loop

TSQL = "UPDATE dbo_spffinv SET printed=1 WHERE tminvoiceno='" + Trim(cmblive) + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Unload SPFreeInvPrint
End Sub

Private Sub Form_Load()

If FFInvMode = "O" Then
    is_CopyInvoice = False
    qsql = "SELECT tminvoiceno FROM dbo_spffinv WHERE branch='" + gstrBranchNumber + "' AND " & _
        "printed=0 ORDER BY tminvoiceno DESC"
Else
    SPFreeInvPrint.Caption = "Reprint Freeform SP Invoice"
    is_CopyInvoice = True
    qsql = "SELECT tminvoiceno FROM dbo_spffinv WHERE branch='" + gstrBranchNumber + "' AND " & _
        "printed=1 ORDER BY tminvoiceno DESC"
End If

Set rsList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsList.EOF And rsList.BOF Then
    If FFInvMode = "O" Then
        MsgBox "There are no unprinted freeform SP invoices", vbOKOnly, "No Data"
    Else
        MsgBox "There are no freeform SP invoices to reprint", vbOKOnly, "No Data"
    End If
    Exit Sub
End If

rsList.MoveLast
rsList.MoveFirst
Do While Not rsList.EOF
    cmblive.AddItem rsList!TMInvoiceNo
    rsList.MoveNext
Loop

End Sub
