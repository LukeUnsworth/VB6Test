VERSION 5.00
Begin VB.Form SPCRrePrint 
   Caption         =   "Reprint SP Credit Notes"
   ClientHeight    =   1005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4995
   Icon            =   "SPCRrePrint.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
      Caption         =   "Print Credit From Batch:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   3015
   End
End
Attribute VB_Name = "SPCRrePrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub btncancel_Click()
Unload SPCRrePrint
End Sub

Private Sub btnPrint_Click()
is_CopyInvoice = True
Dim firstCredit As Boolean

' initialise credit note
Printer.Orientation = vbPRORPortrait

' Populate rsSiHead with selected credits
Call getCreditNotesForBatch(cmblive)

rsSiHead.MoveLast
rsSiHead.MoveFirst
firstCredit = True

Do While Not rsSiHead.EOF

    If firstCredit Then
      firstCredit = False
    Else
      Printer.NewPage
    End If
    
    Call getCreditNoteDetailLines(rsSiHead!TMInvoiceNo)
    If Not OK Then
        MsgBox "Printing aborted", , "Problem with detail lines"
        Exit Sub
    End If
    rsSiDet.MoveLast
    rsSiDet.MoveFirst

    CreditPrint (Trim(rsSiHead!TMInvoiceNo))
    rsSiHead.MoveNext
Loop

TSQL = "UPDATE dbo_spCRbatches SET bchprinted=1 WHERE bchnum='" + Trim(cmblive) + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

Printer.EndDoc

Unload SPCRrePrint

End Sub

Private Sub Form_Load()
qsql = "SELECT bchnum from dbo_spcrbatches WHERE bchprinted=1 ORDER BY bchdate desc"
Set rsSPBatches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSPBatches.BOF = False And rsSPBatches.EOF = False Then
    rsSPBatches.MoveFirst
    Do While Not rsSPBatches.EOF
        If Mid(rsSPBatches!bchnum, 4, 2) = gstrBranchNumber Then
            cmblive.AddItem rsSPBatches!bchnum
        End If
        rsSPBatches.MoveNext
    Loop
End If


End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSiHead = Nothing
Set rsSiDet = Nothing
Set rsSPBatches = Nothing
End Sub
