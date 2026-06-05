VERSION 5.00
Begin VB.Form SPFreeCreditPrint 
   Caption         =   "Print Freeform SP Credit"
   ClientHeight    =   1005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4995
   Icon            =   "SPFreeCreditPrint.frx":0000
   LinkTopic       =   "Form1"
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
   Begin VB.ComboBox cmbCreditNotes 
      Height          =   315
      Left            =   2085
      TabIndex        =   0
      Top             =   120
      Width           =   2805
   End
   Begin VB.Label Label1 
      Caption         =   "Print Credit Note Number:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   165
      Width           =   3015
   End
End
Attribute VB_Name = "SPFreeCreditPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btncancel_Click()
Unload SPFreeCreditPrint
End Sub

Private Sub btnPrint_Click()

Dim lstrCustomer As String * 10
Dim ldtCreditNoteDate As Date

If FFInvMode = "O" Then
    is_CopyInvoice = False
Else
    is_CopyInvoice = True
End If

' Populate rsSiHead with selected credit from dbo_spffcredit

Call getSPFFHead(cmbCreditNotes)


Do While Not rsSiHead.EOF

    ' get all lines for this header from trnlogsp
    
    ' only FF Credits produced manually have credit note lines in trnlogsp.
    ' FF Credits produced from the Agents system have the credit amount added to bptheolineval in trnlogsp when
    ' the trnlogsp record is created.
    
    qsql = "SELECT * FROM dbo_trnlogsp WHERE tminvoiceno='" + rsSiHead!tmcreditno + "' AND " & _
        "advicenote='" + rsSiHead!AdviceNote + "' AND " & _
        "branch='" + gstrBranchNumber + "' AND " & _
        "orderno='" + rsSiHead!OrderNo + "'"
    Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSiDet.EOF And rsSiDet.BOF Then
    
        ' no lines found so assume this a credit note for an agents schedule
        lstrCustomer = rsSiHead!customer
        ldtCreditNoteDate = rsSiHead!CreditNoteDate
        
        ' MsgBox "There are no lines on invoice '" + rsSiHead!tmcreditno + "'. Printing aborted", vbOKOnly, "Printing problem"
    Else
    
        ' from 11/08/10 extra fields Customer, CreditNoteDate and VATCode were added to table spffcredit
        
        lstrCustomer = rsSiDet!CustomerCodeAmended
        ldtCreditNoteDate = rsSiDet!TMInvoiceDate
        rsSiDet.MoveFirst
    End If
     
    ' print the Credit Note

    Call SPFFCreditPrint(cmbCreditNotes, lstrCustomer, ldtCreditNoteDate)
    rsSiHead.MoveNext
Loop

TSQL = "UPDATE dbo_spffcredit SET printed=1 WHERE tmcreditno='" + Trim(cmbCreditNotes) + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Unload SPFreeCreditPrint
End Sub

Private Sub Form_Load()

If FFInvMode = "O" Then
    is_CopyInvoice = False
    qsql = "SELECT tmcreditno FROM dbo_spffcredit WHERE branch='" + gstrBranchNumber + "' AND " & _
        "printed=0 ORDER BY tmcreditno DESC"
Else
    SPFreeCreditPrint.Caption = "Reprint Freeform SP Credit"
    is_CopyInvoice = True
    qsql = "SELECT tmcreditno FROM dbo_spffcredit WHERE branch='" + gstrBranchNumber + "' AND " & _
        "printed=1 ORDER BY tmcreditno DESC"
End If

Set rsList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsList.EOF And rsList.BOF Then
    If FFInvMode = "O" Then
        MsgBox "There are no unprinted freeform SP credit notes", vbOKOnly, "No Data"
    Else
        MsgBox "There are no freeform SP credit notes to reprint", vbOKOnly, "No Data"
    End If
    Exit Sub
End If

rsList.MoveLast
rsList.MoveFirst
Do While Not rsList.EOF
    cmbCreditNotes.AddItem rsList!tmcreditno
    rsList.MoveNext
Loop

End Sub
