VERSION 5.00
Begin VB.Form BPDBPrint 
   Caption         =   "Print BP Debit Notes"
   ClientHeight    =   1005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4995
   Icon            =   "BPDBPrint.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1005
   ScaleWidth      =   4995
   StartUpPosition =   1  'CenterOwner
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
      Caption         =   "Print Debit Note Number:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   3015
   End
End
Attribute VB_Name = "BPDBPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btncancel_Click()
Unload BPDBPrint
End Sub

Private Sub btnPrint_Click()
' Populate rsSiHead with selected debits
qsql = "SELECT * FROM dbo_bpdbcrhead WHERE intinvno='" + Trim(Left(cmblive, 10)) + "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.BOF And rsSiHead.EOF Then Exit Sub

rsSiHead.MoveLast
rsSiHead.MoveFirst

qsql = "SELECT * FROM dbo_bpdbcrdet WHERE intinvno='" + Trim(Left(cmblive, 10)) + "' order by advicenote,orderno,line"
Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiDet.EOF And rsSiDet.BOF Then
    MsgBox "There are no lines on debit note '" + rsSiHead!IntInvNo + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If
 
rsSiDet.MoveLast
rsSiDet.MoveFirst
If rsSiHead!reason = "L" Then
    OVCL_DebitPrint (Trim(rsSiHead!IntInvNo))
Else
    DebitPrint (Trim(rsSiHead!IntInvNo))
End If

TSQL = "UPDATE dbo_bpdbcrhead SET printed=1 WHERE intinvno='" + Trim(Left(cmblive, 10)) + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Unload BPDBPrint

End Sub

Private Sub Form_Load()
' BINV/428 - new sort order follows
qsql = "SELECT dbo_bpdbcrhead.intinvno,orderno from dbo_bpdbcrhead,dbo_bpdbcrdet WHERE dbo_bpdbcrhead.branch='" & _
    gstrBranchNumber + "' AND printed=0 and doctype='D' and dbo_bpdbcrhead.intinvno=" & _
    "dbo_bpdbcrdet.intinvno ORDER BY dbo_bpdbcrhead.creatddt desc" 'dbo_bpdbcrhead.intinvno desc"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSPBatches.BOF = False And rsSPBatches.EOF = False Then
    rsSPBatches.MoveFirst
    Do While Not rsSPBatches.EOF
        cmblive.AddItem rsSPBatches!IntInvNo + "           " + rsSPBatches!OrderNo
        rsSPBatches.MoveNext
    Loop
End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSiHead = Nothing
Set rsSiDet = Nothing
Set rsSPBatches = Nothing
End Sub
