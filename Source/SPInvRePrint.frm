VERSION 5.00
Begin VB.Form SPInvRePrint 
   Caption         =   "Reprint SP Invoices"
   ClientHeight    =   1290
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4995
   Icon            =   "SPInvRePrint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1290
   ScaleWidth      =   4995
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtInvoiceno 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   180
      TabIndex        =   5
      Top             =   2280
      Width           =   2475
   End
   Begin VB.CheckBox chksingleShot 
      Alignment       =   1  'Right Justify
      Caption         =   "Single Shot Invoices:"
      Height          =   315
      Left            =   90
      TabIndex        =   4
      Top             =   480
      Width           =   2160
   End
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
      Top             =   840
      Width           =   1335
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   3525
      TabIndex        =   2
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Print Invoices From Batch:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   3015
   End
End
Attribute VB_Name = "SPInvRePrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btncancel_Click()
Unload SPInvRePrint
End Sub

Private Sub btnPrint_Click()
Dim print_another As Boolean
Dim firstinvoice As Boolean

print_another = True
is_CopyInvoice = True

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

' initialise invoice
Printer.Orientation = vbPRORPortrait

' Populate rsSiHead with all invoice headers for this batch

Call getInvoicesForBatch(cmblive)

rsSiHead.MoveLast
rsSiHead.MoveFirst
firstinvoice = True

Do While Not rsSiHead.EOF
    txtInvoiceno = Trim(rsSiHead!TMInvoiceNo)
    DoEvents
    If firstinvoice Then
      firstinvoice = False
    Else
      Printer.NewPage
    End If
    
    Call InvoicePrint(Trim(rsSiHead!TMInvoiceNo), chksingleShot.value, print_another)
    If Not print_another Then GoTo printed_ok
    rsSiHead.MoveNext
Loop

printed_ok:

TSQL = "UPDATE dbo_spbatches SET printed=1 WHERE spbatchno='" + Trim(cmblive) + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Printer.EndDoc

Unload SPInvRePrint

End Sub

Private Sub Form_Load()
qsql = "SELECT spbatchno from dbo_spbatches WHERE printed=1 ORDER BY batchdate desc"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSPBatches.BOF = False And rsSPBatches.EOF = False Then
    rsSPBatches.MoveFirst
    Do While Not rsSPBatches.EOF
        If Mid(rsSPBatches!spbatchno, 4, 2) = gstrBranchNumber Then
            cmblive.AddItem rsSPBatches!spbatchno
        End If
        rsSPBatches.MoveNext
    Loop
End If

'Original_Invoices = False

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSiHead = Nothing
Set rsSiDet = Nothing
Set rsSPBatches = Nothing
Screen.MousePointer = vbNormal
End Sub

