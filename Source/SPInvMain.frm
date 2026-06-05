VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form SPInvMain 
   Caption         =   "Raise SP Invoice"
   ClientHeight    =   7155
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13230
   Icon            =   "SPInvMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7155
   ScaleWidth      =   13230
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtBPCurrRate 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   11280
      TabIndex        =   47
      TabStop         =   0   'False
      Top             =   3240
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtTheoBP 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   930
      TabIndex        =   45
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin VB.TextBox txtHaulCurr 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   12240
      TabIndex        =   44
      TabStop         =   0   'False
      Top             =   3240
      Width           =   735
   End
   Begin VB.TextBox txtBPCurr 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   11400
      TabIndex        =   43
      TabStop         =   0   'False
      Top             =   3240
      Width           =   735
   End
   Begin VB.TextBox txtSPCurr 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   11400
      TabIndex        =   42
      TabStop         =   0   'False
      Top             =   3600
      Width           =   735
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Dont Delete"
      Height          =   195
      Left            =   7320
      TabIndex        =   41
      Top             =   3600
      Width           =   255
   End
   Begin VB.CommandButton cmdOrderSearch 
      Caption         =   "Search"
      Height          =   315
      Left            =   120
      TabIndex        =   40
      TabStop         =   0   'False
      Top             =   2910
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtSuppnmbr 
      Enabled         =   0   'False
      Height          =   315
      Left            =   9990
      TabIndex        =   39
      TabStop         =   0   'False
      Top             =   6735
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.TextBox txtsettdisc 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   12240
      TabIndex        =   38
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   3600
      Visible         =   0   'False
      Width           =   675
   End
   Begin VB.TextBox txtBuyersOrderNo 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   7245
      TabIndex        =   36
      TabStop         =   0   'False
      Top             =   3975
      Width           =   1875
   End
   Begin VB.TextBox txtOrderPrefix 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   870
      TabIndex        =   35
      Text            =   "Text1"
      Top             =   3555
      Width           =   660
   End
   Begin VB.CommandButton btnNotes 
      Cancel          =   -1  'True
      Caption         =   "&View Notes"
      Height          =   315
      Left            =   5520
      TabIndex        =   34
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1665
   End
   Begin VB.TextBox txtCoffNo 
      Height          =   315
      Left            =   9585
      TabIndex        =   33
      Top             =   6735
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.TextBox txtVatCode 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   9240
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   3960
      Width           =   1935
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      ItemData        =   "SPInvMain.frx":0442
      Left            =   9240
      List            =   "SPInvMain.frx":044F
      TabIndex        =   30
      TabStop         =   0   'False
      Text            =   "cmbAddress"
      Top             =   3555
      Width           =   1935
   End
   Begin VB.CommandButton btnRefresh 
      Caption         =   "&Refresh Order Data"
      Height          =   315
      Left            =   7305
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1665
   End
   Begin VB.ComboBox cmbCoffs 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   3615
      TabIndex        =   9
      TabStop         =   0   'False
      Text            =   "cmbCoffs"
      Top             =   3555
      Width           =   3510
   End
   Begin VB.TextBox txtVatRate 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   12240
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   3960
      Width           =   735
   End
   Begin VB.CommandButton btncancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   11640
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   135
      Width           =   1335
   End
   Begin VB.CommandButton btnDelall 
      Caption         =   "Delete invoice"
      Height          =   315
      Left            =   9240
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   2880
      Width           =   1665
   End
   Begin VB.TextBox txtInvGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   3645
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save Invoice"
      Height          =   315
      Left            =   11430
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1665
   End
   Begin MSMask.MaskEdBox txtInvoiceDate 
      Height          =   315
      Left            =   4320
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   555
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtSPTriggerDate 
      Height          =   315
      Left            =   4320
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   135
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton btnAddComment 
      Caption         =   "&Add Comment"
      Height          =   315
      Left            =   11400
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   6285
      Width           =   1665
   End
   Begin VB.ComboBox txtCommentTypeToAdd 
      Height          =   315
      ItemData        =   "SPInvMain.frx":047E
      Left            =   8265
      List            =   "SPInvMain.frx":0491
      TabIndex        =   18
      TabStop         =   0   'False
      Text            =   "A"
      Top             =   6285
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtCustname 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2160
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   3975
      Width           =   3735
   End
   Begin VB.TextBox txtCustnmbr 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   870
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   3975
      Width           =   1305
   End
   Begin VB.TextBox txtComment 
      Height          =   315
      Left            =   930
      MaxLength       =   60
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   6285
      Width           =   7215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Delete Last Invoice Item"
      Height          =   315
      Left            =   11040
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   2880
      Width           =   1965
   End
   Begin MSFlexGridLib.MSFlexGrid grdOrder 
      Height          =   1815
      Left            =   120
      TabIndex        =   28
      TabStop         =   0   'False
      Top             =   4380
      Width           =   12960
      _ExtentX        =   22860
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.ComboBox cmbSPTrigger 
      Height          =   315
      ItemData        =   "SPInvMain.frx":04A4
      Left            =   1440
      List            =   "SPInvMain.frx":04B1
      Style           =   2  'Dropdown List
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   555
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtAdviceNote 
      Height          =   315
      Left            =   1440
      MaxLength       =   10
      TabIndex        =   4
      Top             =   120
      Width           =   1575
   End
   Begin MSFlexGridLib.MSFlexGrid grdInvoice 
      Height          =   1815
      Left            =   120
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   960
      Width           =   12960
      _ExtentX        =   22860
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.TextBox txtDealNo 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1515
      TabIndex        =   8
      TabStop         =   0   'False
      ToolTipText     =   "Double click this box to search for orders relating to a specific call-off."
      Top             =   3555
      Width           =   1305
   End
   Begin VB.Label Label10 
      Caption         =   "Total BP:"
      Height          =   315
      Left            =   120
      TabIndex        =   46
      Top             =   6765
      Width           =   1275
   End
   Begin VB.Label Label9 
      Caption         =   "Buyers Order No."
      Height          =   255
      Left            =   5985
      TabIndex        =   37
      Top             =   4020
      Width           =   1335
   End
   Begin VB.Label Label12 
      Caption         =   "Delivery Address"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7680
      TabIndex        =   31
      Top             =   3600
      Width           =   1455
   End
   Begin VB.Label Label16 
      Caption         =   "VAT Rate"
      Height          =   255
      Left            =   11280
      TabIndex        =   26
      Top             =   4020
      Width           =   855
   End
   Begin VB.Label Label14 
      Caption         =   "Total SP:"
      Height          =   255
      Left            =   2700
      TabIndex        =   22
      Top             =   6765
      Width           =   1710
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00000000&
      X1              =   10735
      X2              =   120
      Y1              =   3375
      Y2              =   3375
   End
   Begin VB.Label Label8 
      Caption         =   "Customer"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   4020
      Width           =   1095
   End
   Begin VB.Label Label7 
      Caption         =   "Call-Offs"
      Height          =   255
      Left            =   2955
      TabIndex        =   14
      Top             =   3600
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "Comment"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   6330
      Width           =   1455
   End
   Begin VB.Label Label5 
      Caption         =   "Order"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   3600
      Width           =   495
   End
   Begin VB.Label Label4 
      Caption         =   "Invoice Date"
      Height          =   255
      Left            =   3240
      TabIndex        =   3
      Top             =   600
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "Delivery Date"
      Height          =   255
      Left            =   3240
      TabIndex        =   2
      Top             =   180
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Invoice Trigger"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Advice Note No."
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   180
      Width           =   1215
   End
End
Attribute VB_Name = "SPInvMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAddComment_Click()
Dim NextSeqno As Integer, NextCommentNo As Integer

If Trim(txtComment) = "" Then
    txtComment = "   "
End If

If InStr(1, txtComment, "'") > 0 Then
    MsgBox "Cannot save comment with the ' character in", vbOKOnly, "Illegal character in SQL"
    txtComment.SetFocus
    Exit Sub
End If

If grdInvoice.Rows = 0 Then
    NextSeqno = 0
    NextCommentNo = 1
Else
    grdInvoice.Row = grdInvoice.Rows - 1
    grdInvoice.Col = 6
    If Trim(grdInvoice.Text) = "C" Then
        rsSiCmt.MoveLast
        NextSeqno = rsSiCmt!seqno
        NextCommentNo = rsSiCmt!commentno + 1
    Else
        rsSIDettmp.MoveLast
        NextSeqno = rsSIDettmp!seqno
        NextCommentNo = 1
    End If
End If

TSQL = "INSERT INTO tmp_sidetcmt (seqno,commentno,commenttext,action) VALUES (" & _
    Str(NextSeqno) + "," + Str(NextCommentNo) + ",'" + txtComment + "','A')"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

txtComment = ""

PopulateGrdInvoice

End Sub

Private Sub btncancel_Click()
If MsgBox("Add another advice note?", vbYesNo, "Continue?") = vbYes Then
    RestartForm (True)
Else
    Unload SPInvMain
End If

End Sub

Private Sub btnDelall_Click()

' if a bp invoice has been input with undercharges or overcharges the additional records have
' already been created and the frozen flag is set on the piheadtmp record

' TEST this flag should be checked before allowing the following deletions

' Also need to test that the BP is still in sidetpend.
' If it isnt then the BP has been posted and the SP cannot be deleted

If MsgBox("Are you sure you want to delete all lines associated with this advice note?", vbYesNo, "Confirm delete") = vbYes Then
    
    Call DeleteFromSPTables
    
    ' BPExpectedFromAgent table is not created until SPInvPost
    
    RestartForm (True)
End If

End Sub

Private Sub btnDelall_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub btnNotes_Click()

StoreImpNotes = Trim(llun(rsSopHeadeR!ImportantNotes))
StoreCoffNotes = Trim(llun(rsSopHeadeR!CallOffnotes))
StoreNotes = Trim(llun(rsSopHeadeR!notes))
StoreHQNotes = Trim(llun(rsSopHeadeR!hqnotes))
NotesNew.Show vbModal

End Sub

Private Sub btnRefresh_Click()
txtdealno.Tag = "nnnnn1"
txtDealno_LostFocus
End Sub
Public Sub DeleteFromBPTables()
' (Supplier As String, OrderNo As String, line As Integer, rev As Integer, coff_no As Long, coff_suffix As Integer, seqno As Integer, SupplierInvoiceNo As String)
    
    ' ADO deletes records from all BP tables when an SP invoice is to be deleted
    
    ' Have any undercharge lines been created for this BP ?
    
     Call getUnderChargesByIntInvNo
     If OK Then
        With rsUnderCharges
            Do Until .EOF
                
                ' Delete the Undercharge from trnlogbp
    
                qsql = "DELETE FROM trnlogbp WHERE Branch='" & gstrBranchNumber & "'"
                qsql = qsql & " AND IntInvNo = '" & !UCNo & "'"
                TMBInvCmd.CommandText = qsql
                TMBInvCmd.Execute
            .MoveNext
            Loop
            
            ' delete the undercharge itself
            
            TMBInvCmd.CommandText = "DELETE FROM bpucpend WHERE IntInvNo='" & Trim(gstrInternalBPInvoiceno) & "'"
            TMBInvCmd.Execute
       End With
     End If
     
    ' Have any Debit Notes been created for this BP ?
    
    ' unfortunately IntInvNo in bpdbcrdet has been overwritten with the Debit Note number so we have to work hard
    
    With rsPiDetTmps
        .MoveFirst
        
        ' need to process every line in pidettmps because there may be more than 1 Call-Off on an invoice ?
        
        Do Until .EOF
            Call getDebitNoteByCallOff(!Orderno, !AdviceNote, !coff_no)
            If OK Then
                ' this line has a debit note
                
                ' delete it from trnlogbp using the Debit Note number only
                
                qsql = "DELETE FROM trnlogbp WHERE Branch='" & gstrBranchNumber & "'"
                qsql = qsql & " AND IntInvNo = '" & rsDebitNotes!IntInvNo & "'"
                qsql = qsql & " AND TrxType = 5"
                TMBInvCmd.CommandText = qsql
                TMBInvCmd.Execute
                
                ' now delete the Debit Note from bpdbcrdet
                TMBInvCmd.CommandText = "DELETE FROM bpdbcrdet WHERE IntInvNo='" & rsDebitNotes!IntInvNo & "'"
                TMBInvCmd.Execute
                
                ' now delete the Debit Note from bpdbcrhead
                TMBInvCmd.CommandText = "DELETE FROM bpdbcrhead WHERE IntInvNo='" & rsDebitNotes!IntInvNo & "'"
                TMBInvCmd.Execute
            End If
        .MoveNext
        Loop
    
    End With
    
       
    TMBInvCmd.CommandText = "DELETE FROM piheadtmp WHERE IntInvNo='" & Trim(gstrInternalBPInvoiceno) & "'"
    TMBInvCmd.Execute
    
    TMBInvCmd.CommandText = "DELETE FROM pidettmp WHERE IntInvNo='" & Trim(gstrInternalBPInvoiceno) & "'"
    TMBInvCmd.Execute
    
End Sub
Public Sub DeleteFromSPTables()

    ' deletes all SP facing tables when an SP invoice is to be deleted
    ' 06/10/10 DAO replaced by ADO

'    TMBInvCmd.CommandText = "DELETE FROM sidettmp WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'"
'    TMBInvCmd.Execute
    
    TMBInvConnection.Execute ("DELETE FROM sidettmp WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'")
    
    TMBInvConnection.Execute ("DELETE FROM siheadtmp WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'")
    'TMBInvCmd.Execute
    
    TMBInvConnection.Execute ("DELETE FROM sidetpend WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'")
    'TMBInvCmd.Execute
    
    TMBInvConnection.Execute ("DELETE FROM sidetpendhaul WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'")
    'TMBInvCmd.Execute
    
    TMBInvConnection.Execute ("DELETE FROM siheadpend WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'")
    'TMBInvCmd.Execute
    
    TMBInvConnection.Execute ("DELETE FROM sidetcmt WHERE TMInvoiceNo='" + Trim(gstrInternalSPInvoiceno) + "'")
    'TMBInvCmd.Execute
    
End Sub

Private Sub btnsave_Click()

' this routine creates records for 1 invoice using totals on the screen
' and detail lines from the temporary database which are copied to permanent database

' the SP invoice totals are calculated here

' records created are :

' siheadtmp -   Invoice Header
' sidettmp  -   Invoice Detail line

' for TMB only, not TMD
' siheadpend -  BP expected header
' sidetpend -   BP expected detail line

' siheadpendhaul Haulier BP expected header ( probably not being populated )
' sidetpendhaul Haulier BP expected detail line

' at 27/7/00 2 tests for Taylor Maxwell brickyards are applied
' if supplier code = "TAYLOR000*" no supplier BP pending records are created
' if supplier category = "TRADE Y" then a further untested program section is
'  entered requesting stock value details. TRADE Y should not yet be used

Dim nonDiscAmt As Currency
Dim DiscAmt As Currency
Dim TheoBPVal As Currency
Dim TheoBPValEUR As Currency
Dim invoiceVAT As Currency
Dim SkipPendingRecordsForTempStock As Boolean
Dim SPLineVal As Currency
DiscAmt = 0
nonDiscAmt = 0

If IsNull(txtSPTriggerDate) Or IsEmpty(txtSPTriggerDate) Or Trim(txtSPTriggerDate) = "" Then
    MsgBox "Please enter the delivery date", vbOKOnly, "Missing data"
    Exit Sub
End If

If Not IsDate(txtSPTriggerDate) Then
    MsgBox "The delivery date is not a valid date", vbOKOnly, "Bad data"
    Exit Sub
End If

If Not IsDate(txtInvoiceDate) Then
    MsgBox "The invoice date is not a valid date", vbOKOnly, "Bad data"
    Exit Sub
End If

' check that the invoice date is in the open periods
'If SetOpenPeriodDates("SALES") Then
    If Format(txtInvoiceDate, gconstDDMMYYYY) > gdteSLPeriod2EndDate Or Format(txtInvoiceDate, gconstDDMMYYYY) < gdteSLPeriod1StartDate Then
        MsgBox "The invoice date must be between " + Str(gdteSLPeriod1StartDate) + " and " + Str(gdteSLPeriod2EndDate), vbOKOnly, "Invalid Date"
        If txtInvoiceDate.Enabled Then txtInvoiceDate.SetFocus
        Exit Sub
    End If
    
' check VAT code is valid
If Not VATCodeIsValid(txtVATCode, "RM") Then
    MsgBox txtVATCode, , "Invalid VAT Code"
    Exit Sub
End If


' has this advice note been used already in a previous session i.e. is it in sidet

qsql = "SELECT DISTINCT tminvoiceno FROM dbo_sidet WHERE advicenote='" & Trim(txtAdviceNote) & "' AND " & _
                "supplier='" & Trim(GoodsSuppliedBy) & "'"
Set rsadv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsadv.BOF And rsadv.EOF) Then
    MsgBox "This advice note has already been used by this supplier.", vbOKOnly, "Cannot Save Invoice"
    Exit Sub
End If

' this advice note could be in sidettmp but would have been picked up as an edit
' it will be if we are editting but shouldnt be for a new invoice
If SpScrMode = "A" Then
  qsql = "SELECT DISTINCT tminvoiceno FROM dbo_sidettmp WHERE advicenote='" & Trim(txtAdviceNote) & "' AND " & _
                "supplier='" & Trim(GoodsSuppliedBy) & "'"
  Set rsadv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
  If Not (rsadv.BOF And rsadv.EOF) Then
    MsgBox "This advice note has already been used by this supplier.", vbOKOnly, "Cannot Save Invoice"
    Exit Sub
  End If
End If

' basic checks passed, so stop operator pressing Save button again
btnsave.Enabled = False

' reread rsSIDettmp & rsSIcmt from temp database and recalculate invoice totals
' rereading the tables is a waste of time because they are fetched again 10 lines later
RefreshTempTables

' position to first record in rsSIDettmp
If Not rsSIDettmp.EOF Then
    rsSIDettmp.MoveFirst
Else
    MsgBox "Cannot save with no lines!", vbOKOnly, "Nothing to Save"
    btnsave.Enabled = True
    Exit Sub
End If

' gstrInternalInvoice was set in RestartForm or taken from siheadtmp if an existing
' invoice is being editted

'Update temporary files - set new internal invoice number into all comment and detail lines
TSQL = "UPDATE tmp_sidetcmt SET tminvoiceno='" + Trim(gstrInternalSPInvoiceno) + "'"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "UPDATE tmp_sidettmp SET tminvoiceno='" + Trim(gstrInternalSPInvoiceno) + "'"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

qsql = "SELECT * FROM tmp_sidetcmt ORDER BY seqno,commentno"
Set rsSiCmt = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
qsql = "SELECT * FROM tmp_sidettmp ORDER BY seqno"
Set rsSIDettmp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

' copy all comment lines from the temporary to permanent tables
If Not (rsSiCmt.BOF And rsSiCmt.EOF) Then
    rsSiCmt.MoveLast
    rsSiCmt.MoveFirst
    Do While Not rsSiCmt.EOF
        ' SPCrMode is A for new invoice, E for existing edit.
        ' Action is A for new lines this session and null for lines that have not been changed
        '    on an existing invoice being edited.
        ' If a line is changed it is deleted from all tables and then re-input with action= A
        ' The next test saves rewriting comments for unchanged lines
        If rsSiCmt!Action = "A" Then
            TSQL = "INSERT INTO dbo_sidetcmt (TMInvoiceno,seqno,commentno,commenttext) VALUES (" & _
                "'" + Trim(rsSiCmt!TMInvoiceNo) + "'," & _
                Trim(Str(rsSiCmt!seqno)) + "," & _
                Trim(Str(rsSiCmt!commentno)) + "," & _
                "'" + rsSiCmt!commenttext + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
        rsSiCmt.MoveNext
    Loop
End If

rsSIDettmp.MoveLast
rsSIDettmp.MoveFirst

' copy all new detail lines from temporary to permanent tables

' TEST copy across the last 4 fields too - the theoretical BPs

Do While Not rsSIDettmp.EOF

SkipPendingRecordsForTempStock = False
DoEvents

     ' SPCrMode is A for new invoice, E for existing edit.
     ' Action is A for new lines this session and null for lines that have not been changed
     '    on an existing invoice being edited.
     ' If a line is changed it is deleted from all tables and then re-input with action= A
     ' The next test saves rewriting unchanged lines
     
     If rsSIDettmp!Action = "A" Then
    
    ' Create sidettmp record - invoice detail line
    
        TSQL = "INSERT INTO dbo_sidettmp (Branch,OrderType,TMInvoiceNo,AdviceNote,OrderNo," & _
        "Line,Rev,Coff_No,Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,Prodcode," & _
        "SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEUR,Per,Qty," & _
        "BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP," & _
        "SPDiscValCurn,SPDiscValEUR,SPCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,BuyersOrderLine," & _
        "SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType," & _
        "CreatdDt,CreatdBy,ModifDt,ModifBy,Completed,SalesSplit,SalesSplit2) VALUES ("
        TSQL = TSQL + "'" + Trim(rsSIDettmp!branch) + "'," & _
        "'" + Trim(rsSIDettmp!OrderType) + "'," & _
        "'" + Trim(rsSIDettmp!TMInvoiceNo) + "'," & _
        "'" + Trim(rsSIDettmp!AdviceNote) + "'," & _
        "'" + Trim(rsSIDettmp!Orderno) + "'," & _
        Trim(Str(rsSIDettmp!Line)) + "," & _
        "'" + Trim(rsSIDettmp!Rev) + "'," & _
        Str(rsSIDettmp!coff_no) + "," & _
        Trim(Str(rsSIDettmp!COFF_Suffix)) + "," & _
        Trim(Str(rsSIDettmp!seqno)) + "," & _
        "'" + Trim(rsSIDettmp!customer) + "'," & _
        "'" + Trim(rsSIDettmp!Supplier) + "',"
        TSQL = TSQL + "'" + Trim(rsSIDettmp!works) + "'," & _
        rsSIDettmp!TMBRickYard & "," & _
        "'" + IIf(IsNull(rsSIDettmp!prodcode), "", Trim(rsSIDettmp!prodcode)) + "'," & _
        "'" + Trim(rsSIDettmp!sizeshape) + "'," & _
        "'" + Trim(rsSIDettmp!analysiscode) + "'," & _
        """" + Trim(rsSIDettmp!Desc1) + """" + "," & _
        "'" + Trim(rsSIDettmp!Desc2) + "'," & _
        "'" + Trim(rsSIDettmp!Desc3) + "'," & _
        Trim(Str(rsSIDettmp!SPGBP)) + "," & _
        Trim(Str(rsSIDettmp!SPordercurncyID)) + "," & _
        Trim(Str(rsSIDettmp!SPEUR)) + "," & _
        "'" + Trim(rsSIDettmp!Per) + "',"
        TSQL = TSQL + Trim(Str(rsSIDettmp!qty)) + "," & _
        Trim(Str(rsSIDettmp!BPTheoLineValGBP)) + "," & _
        Trim(Str(rsSIDettmp!SPLineValGBP)) + "," & _
        Trim(Str(rsSIDettmp!splinevalcurn)) + "," & _
        Trim(Str(rsSIDettmp!SPLineValEUR)) + "," & _
        Trim(Str(rsSIDettmp!SPdisc)) + "," & _
        Trim(Str(rsSIDettmp!SPDiscValGBP)) + "," & _
        Trim(Str(rsSIDettmp!spdiscvalcurn)) + "," & _
        Trim(Str(rsSIDettmp!spDiscValEUR)) + ","
        TSQL = TSQL + "'" + Trim(rsSIDettmp!spcurrency) + "'," & _
        Trim(Str(rsSIDettmp!Goodsmoved)) + "," & _
        "'" + Trim(rsSIDettmp!DorE) + "'," & _
        "'" + Trim(rsSIDettmp!Plot) + "'," & _
        "'" + Trim(rsSIDettmp!LiftStage) + "'," & _
        "'" + Trim(rsSIDettmp!BuyersOrder) + "'," & _
        "'" + Trim(rsSIDettmp!BuyersOrderLine) + "'," & _
        "'" + Trim(rsSIDettmp!Salesperson1) + "'," & _
        "'" + Trim(rsSIDettmp!Salesperson2) + "'," & _
        "'" + Trim(rsSIDettmp!Salesperson3) + "'," & _
        "'" + Trim(rsSIDettmp!TMSpecifier) + "',"
        TSQL = TSQL + "0," & _
        "'" + Trim(rsSIDettmp!shipmthd) + "'," & _
        "'" + Trim(rsSIDettmp!OriginCountry) + "'," & _
        "'" + Trim(rsSIDettmp!VehicleType) + "'," & _
        "'" + Str(Now()) + "'," & _
        "'" + Trim(DBUser) + "'," & _
        "'" + Str(Now()) + "'," & _
        "'" + Trim(DBUser) + "'," + Str(rsSIDettmp!Completed) + "," + Str(rsSIDettmp!Salessplit) + "," + Str(rsSIDettmp!Salessplit2) + ")"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
        ' Create sidetpend record - BP expected from supplier, not haulier
    
        If (rsSIDettmp!Goods > 0 Or rsSIDettmp!Crane > 0 Or rsSIDettmp!Banding > 0) Or (rsSIDettmp!LineType = "D" And rsSIDettmp!Haulage > 0) Then
            
            ' calculate theoretical BP
            
            If rsSIDettmp!LineType = "D" Then
                TheoBPVal = CCur(rsSIDettmp!Goods) + CCur(rsSIDettmp!Crane) + CCur(rsSIDettmp!Banding) + CCur(rsSIDettmp!Haulage)
            Else
                TheoBPVal = CCur(rsSIDettmp!Goods) + CCur(rsSIDettmp!Crane) + CCur(rsSIDettmp!Banding)
            End If
            
            Select Case Trim(gstrCompanyID)
            Case "TMB"
            
            If UCase(Trim(rsSIDettmp!Supplier)) = "TAYLOR0004" And UCase(Trim(rsSIDettmp!works)) = "GRAHAMPEVETT" Then
            SkipPendingRecordsForTempStock = True
            GoTo SKIP_GOODS_PENDING_RECORD_FOR_TEMP_STOCK:
            End If
            
            
            TSQL = "INSERT INTO dbo_sidetpend (tminvoicedate,deliverydate,Branch,OrderType,TMInvoiceNo,AdviceNote,OrderNo," & _
            "Line,Rev,Coff_No,Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,Prodcode," & _
            "SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEUR,Per,Qty," & _
            "BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP," & _
            "SPDiscValCurn,SPDiscValEUR,SPCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,BuyersOrderLine," & _
            "SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType," & _
            "CreatdDt,CreatdBy,ModifDt,ModifBy,completed) VALUES (" & _
            "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
            "'" + Format(txtSPTriggerDate, gconstDDMMYYYY) + "',"
            TSQL = TSQL + "'" + Trim(rsSIDettmp!branch) + "'," & _
            "'" + Trim(rsSIDettmp!OrderType) + "'," & _
            "'" + Trim(rsSIDettmp!TMInvoiceNo) + "'," & _
            "'" + Trim(rsSIDettmp!AdviceNote) + "'," & _
            "'" + Trim(rsSIDettmp!Orderno) + "'," & _
            Trim(Str(rsSIDettmp!Line)) + "," & _
            "'" + Trim(rsSIDettmp!Rev) + "'," & _
            Str(rsSIDettmp!coff_no) + "," & _
            Trim(Str(rsSIDettmp!COFF_Suffix)) + "," & _
            Trim(Str(rsSIDettmp!seqno)) + "," & _
            "'" + Trim(rsSIDettmp!customer) + "'," & _
            "'" + Trim(rsSIDettmp!Supplier) + "',"
            TSQL = TSQL + "'" + Trim(rsSIDettmp!works) + "'," & _
            "0," & _
            "'" + IIf(IsNull(rsSIDettmp!prodcode), "", Trim(rsSIDettmp!prodcode)) + "'," & _
            "'" + Trim(rsSIDettmp!sizeshape) + "'," & _
            "'" + Trim(rsSIDettmp!analysiscode) + "'," & _
            """" + Trim(rsSIDettmp!Desc1) + """" + "," & _
            "'" + Trim(rsSIDettmp!Desc2) + "'," & _
            "'" + Trim(rsSIDettmp!Desc3) + "'," & _
            Trim(Str(rsSIDettmp!SPGBP)) + "," & _
            Trim(Str(rsSIDettmp!SPordercurncyID)) + "," & _
            Trim(Str(rsSIDettmp!SPEUR)) + "," & _
            "'" + Trim(rsSIDettmp!Per) + "',"
            TSQL = TSQL + Trim(Str(rsSIDettmp!qty)) + "," & _
            Trim(Str(TheoBPVal)) + "," & _
            Trim(Str(rsSIDettmp!SPLineValGBP)) + "," & _
            Trim(Str(rsSIDettmp!splinevalcurn)) + "," & _
            Trim(Str(rsSIDettmp!SPLineValEUR)) + "," & _
            Trim(Str(rsSIDettmp!SPdisc)) + "," & _
            Trim(Str(rsSIDettmp!SPDiscValGBP)) + "," & _
            Trim(Str(rsSIDettmp!spdiscvalcurn)) + "," & _
            Trim(Str(rsSIDettmp!spDiscValEUR)) + ","
            TSQL = TSQL + "'" + Trim(rsSIDettmp!spcurrency) + "'," & _
            Trim(Str(rsSIDettmp!Goodsmoved)) + "," & _
            "'" + Trim(rsSIDettmp!DorE) + "'," & _
            "'" + Trim(rsSIDettmp!Plot) + "'," & _
            "'" + Trim(rsSIDettmp!LiftStage) + "'," & _
            "'" + Trim(rsSIDettmp!BuyersOrder) + "'," & _
            "'" + Trim(rsSIDettmp!BuyersOrderLine) + "'," & _
            "'" + Trim(rsSIDettmp!Salesperson1) + "'," & _
            "'" + Trim(rsSIDettmp!Salesperson2) + "'," & _
            "'" + Trim(rsSIDettmp!Salesperson3) + "'," & _
            "'" + Trim(rsSIDettmp!TMSpecifier) + "',"
            TSQL = TSQL + "0," & _
            "'" + Trim(rsSIDettmp!shipmthd) + "'," & _
            "'" + Trim(rsSIDettmp!OriginCountry) + "'," & _
            "'" + Trim(rsSIDettmp!VehicleType) + "'," & _
            "'" + Str(Now()) + "'," & _
            "'" + Trim(DBUser) + "'," & _
            "'" + Str(Now()) + "'," & _
            "'" + Trim(DBUser) + "'," + Str(rsSIDettmp!Completed) + ")"
            'ONLY EXECUTE QUERY IF NOT TAYLOR MAXWELL BRICK YARD
            If UCase(Left(Trim(rsSIDettmp!Supplier), 9)) <> "TAYLOR000" Then
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            Case Else
            ' michael douglas
            End Select
        End If

'****************************************
SKIP_GOODS_PENDING_RECORD_FOR_TEMP_STOCK:
'****************************************
        
        ' look for ex-works lines to create haulage pending lines
        
        If rsSIDettmp!LineType = "E" And rsSIDettmp!Haulage > 0 Then
        
            ' Create sidetpendhaul record - haulage BP expected
            
            ' the next line only handles a lump sum and should be corrected
            Select Case txtHaulCurr
            Case "GBP"
                TheoBPVal = CCur(rsSIDettmp!Haulage)
                TheoBPValEUR = 0
            Case "EUR"
                TheoBPVal = Format(CCur(rsSIDettmp!Haulage) / gcurXCHGRATE, "########0.00")
                TheoBPValEUR = CCur(rsSIDettmp!Haulage)
            End Select
            
            
            Select Case Trim(gstrCompanyID)
            Case "TMB"

            If SkipPendingRecordsForTempStock = True Then
            GoTo SKIP_HAUL_PENDING_RECORD_FOR_TEMP_STOCK::
            End If

            TSQL = "INSERT INTO dbo_sidetpendhaul (tminvoicedate,deliverydate,Branch,OrderType,TMInvoiceNo,AdviceNote,OrderNo," & _
            "Line,Rev,Coff_No,Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,Prodcode," & _
            "SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEUR,Per,Qty," & _
            "BPTheoLinevalGBP,BPTheoLinevalEUR,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP," & _
            "SPDiscValCurn,SPDiscValEUR,SPCurrency,HaulCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,BuyersOrderLine," & _
            "SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType," & _
            "CreatdDt,CreatdBy,ModifDt,ModifBy,completed) VALUES (" & _
            "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
            "'" + Format(txtSPTriggerDate, gconstDDMMYYYY) + "',"
            TSQL = TSQL + "'" + Trim(rsSIDettmp!branch) + "'," & _
            "'" + Trim(rsSIDettmp!OrderType) + "'," & _
            "'" + Trim(rsSIDettmp!TMInvoiceNo) + "'," & _
            "'" + Trim(rsSIDettmp!AdviceNote) + "'," & _
            "'" + Trim(rsSIDettmp!Orderno) + "'," & _
            Trim(Str(rsSIDettmp!Line)) + "," & _
            "'" + Trim(rsSIDettmp!Rev) + "'," & _
            Str(rsSIDettmp!coff_no) + "," & _
            Trim(Str(rsSIDettmp!COFF_Suffix)) + "," & _
            Trim(Str(rsSIDettmp!seqno)) + "," & _
            "'" + Trim(rsSIDettmp!customer) + "'," & _
            "'" + Trim(rsSIDettmp!Haulier) + "',"
            TSQL = TSQL + "'" + Trim(rsSIDettmp!works) + "'," & _
            Trim(Str(rsSIDettmp!TMBRickYard)) + "," & _
            "'" + IIf(IsNull(rsSIDettmp!prodcode), "", Trim(rsSIDettmp!prodcode)) + "'," & _
            "'" + Trim(rsSIDettmp!sizeshape) + "'," & _
            "'" + Trim(rsSIDettmp!analysiscode) + "'," & _
            """" + Trim(rsSIDettmp!Desc1) + """" + "," & _
            "'" + Trim(rsSIDettmp!Desc2) + "'," & _
            "'" + Trim(rsSIDettmp!Desc3) + "'," & _
            Trim(Str(rsSIDettmp!SPGBP)) + "," & _
            Trim(Str(rsSIDettmp!SPordercurncyID)) + "," & _
            Trim(Str(rsSIDettmp!SPEUR)) + "," & _
            "'" + Trim(rsSIDettmp!Per) + "',"
            TSQL = TSQL + Trim(Str(rsSIDettmp!qty)) + "," & _
            Trim(Str(TheoBPVal)) + "," & _
            Trim(Str(TheoBPValEUR)) + "," & _
            Trim(Str(rsSIDettmp!SPLineValGBP)) + "," & _
            Trim(Str(rsSIDettmp!splinevalcurn)) + "," & _
            Trim(Str(rsSIDettmp!SPLineValEUR)) + "," & _
            Trim(Str(rsSIDettmp!SPdisc)) + "," & _
            Trim(Str(rsSIDettmp!SPDiscValGBP)) + "," & _
            Trim(Str(rsSIDettmp!spdiscvalcurn)) + "," & _
            Trim(Str(rsSIDettmp!spDiscValEUR)) + ","
            TSQL = TSQL + "'" + Trim(rsSIDettmp!spcurrency) + "','" + Me.txtHaulCurr + "'," & _
            Trim(Str(rsSIDettmp!Goodsmoved)) + "," & _
            "'" + Trim(rsSIDettmp!DorE) + "'," & _
            "'" + Trim(rsSIDettmp!Plot) + "'," & _
            "'" + Trim(rsSIDettmp!LiftStage) + "'," & _
            "'" + Trim(rsSIDettmp!BuyersOrder) + "'," & _
            "'" + Trim(rsSIDettmp!BuyersOrderLine) + "'," & _
            "'" + Trim(rsSIDettmp!Salesperson1) + "'," & _
            "'" + Trim(rsSIDettmp!Salesperson2) + "'," & _
            "'" + Trim(rsSIDettmp!Salesperson3) + "'," & _
            "'" + Trim(rsSIDettmp!TMSpecifier) + "',"
            TSQL = TSQL + "0," & _
            "'" + Trim(rsSIDettmp!shipmthd) + "'," & _
            "'" + Trim(rsSIDettmp!OriginCountry) + "'," & _
            "'" + Trim(rsSIDettmp!VehicleType) + "'," & _
            "'" + Str(Now()) + "'," & _
            "'" + Trim(DBUser) + "'," & _
            "'" + Str(Now()) + "'," + "'" + Trim(DBUser) + "'," + Str(rsSIDettmp!Completed) + ")"
            ' BINV/414 - Haulage records are created even if a TM Brickyard
            'MsgBox TSQL
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
            ' *1003* Create BPExpected record here
            
            Case Else
            ' michael douglas - no pending records created
            End Select
        End If
        
    End If

'****************************************
SKIP_HAUL_PENDING_RECORD_FOR_TEMP_STOCK:
'****************************************
    Select Case SPInvMain.txtSPCurr
    Case "GBP"
        SPLineVal = CCur(rsSIDettmp!SPLineValGBP)
    Case "EUR"
        SPLineVal = CCur(rsSIDettmp!SPLineValEUR)
    End Select
    ' add this line into invoice totals
    
    If rsSIDettmp!SPdisc = 0 Then
        nonDiscAmt = nonDiscAmt + SPLineVal
    Else
    
' PPD2015 *******************************************************************************************

        If CDate(txtInvoiceDate) > DateSerial(2015, 3, 31) Then
            ' SP Discount must no longer be deducted before calculating VAT so set to 0
            DiscAmt = 0
        Else
            DiscAmt = DiscAmt + SPLineVal * (rsSIDettmp!SPdisc / 100)
        End If
        
' /PPD2015 ******************************************************************************************

    End If
    
    rsSIDettmp.MoveNext
    
Loop ' sidettmp records

' spscrmode= "A" for a normal new advice note, "E" when editting an advice note already saved this session

If SpScrMode = "E" Then

    ' edit, so siheadtmp and siheadpend already exist in permanent files

    ' delete the saved version of the invoice from siheadtmp and siheadpend before
    ' creating replacements. This leaves the saved detail lines which probably
    ' get swept up in a mass delete somewhere else
    
    MsgBox "SPInvMain Edit is not allowed", , "Please tell IT"
    Exit Sub
    
    TSQL = "DELETE FROM dbo_siheadtmp WHERE tminvoiceno='" + gstrInternalSPInvoiceno + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TSQL = "DELETE FROM dbo_siheadpend WHERE tminvoiceno='" + gstrInternalSPInvoiceno + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If


sptrig = 0

rsSIDettmp.MoveFirst

' now create invoice header from details currently in screen fields
' PPD2015 DiscAmt has been set to zero above so VAT will be calculated on whole net amount

invoiceVAT = Format((Format(txtInvGoods, "#########0.00") - Format(DiscAmt, "########0.00")) * (CCur(txtVATRate) / 100), "#########0.00")

Call createSiHeadTmp("dbo_siheadtmp", rsSIDettmp!branch, gstrInternalSPInvoiceno, txtAdviceNote, CDate(txtInvoiceDate), CDate(txtSPTriggerDate), txtCustnmbr, cmbAddress, IIf(IsNull(rsSopHeadeR!invaddrcode), gconstFROMHEADER, Trim(rsSopHeadeR!invaddrcode)), CCur(txtInvGoods), nonDiscAmt, invoiceVAT, txtVATCode, CCur(txtVATRate), SPDiscPerc, gboolLumpSumInvoice, DBUser, txtSPCurr)


'Added by SEJ on 15/06/2011 at the request of RXG, in place to help with Rockpanel/FGF loss/gains.
If Int(txtInvGoods) = 0 Then
MsgBox "ZERO VALUE SP!" & Chr(10) & Chr(10) & "This SP invoice has a zero value, please confirm the order details.", vbExclamation, "Please note...."
End If


' create supplier BP awaited header from screen details
Select Case Trim(gstrCompanyID)
Case "TMB"

    If SkipPendingRecordsForTempStock = True Then
    GoTo SKIP_HEAD_PENDING_RECORD_FOR_TEMP_STOCK
    End If


TSQL = "INSERT INTO dbo_siheadpend (Branch,TMInvoiceNo,AdviceNote,TMInvoiceDate,DeliveryDate," & _
    "Customer,DelAddrCode,InvAddrCode,NetValue, NonDiscValue,TaxValue,GrossValue,Printed," & _
    "TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,discperc,lumpsuminvoice) VALUES (" & _
    "'" + Trim(rsSIDettmp!branch) + "'," & _
    "'" + Trim(gstrInternalSPInvoiceno) + "',"
    
    TSQL = TSQL + "'" + Trim(txtAdviceNote) + "'," & _
    "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
    "'" + Format(txtSPTriggerDate, gconstDDMMYYYY) + "'," & _
    "'" + Trim(txtCustnmbr) + "'," & _
    "'" + Trim(cmbAddress) + "'," & _
    "'" + IIf(IsNull(rsSopHeadeR!invaddrcode), gconstFROMHEADER, Trim(rsSopHeadeR!invaddrcode)) + "',"
    
    TSQL = TSQL + Format(txtInvGoods, "#########0.00") + "," & _
    Format(nonDiscAmt, "#########0.00") + "," & _
    Format((Format(txtInvGoods, "#########0.00") - DiscAmt) * (CCur(txtVATRate) / 100), "#########0.00") + "," & _
    Format(((CCur(txtInvGoods) - DiscAmt)) + ((CCur(txtInvGoods) - DiscAmt) * ((CCur(txtVATRate) / 100))), "########0.00") + "," & _
    "0," & _
    "'" + Trim(txtVATCode) + "'," & _
    "" + Trim(Str(txtVATRate)) + ","
    
    TSQL = TSQL + "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    Str(SPDiscPerc) + "," & _
    IIf(gboolLumpSumInvoice = True, "1", "0") + ")"
'ONLY EXECUTE QUERY IF NOT TAYLOR MAXWELL BRICK YARD
    If UCase(Left(Trim(rsSIDettmp!Supplier), 9)) <> "TAYLOR000" Then
      dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    End If
Case Else

' not created for Michael Douglas

End Select

'***************************************
SKIP_HEAD_PENDING_RECORD_FOR_TEMP_STOCK:
'***************************************

' it looks like no haulage BP pending header is ever created for any company

' now offer to autogenerate the BP invoice

Select Case Trim(gstrCompanyID)
Case "TMB"
            
' cmbsptrigger="BP Invoice"
If cmbSPTrigger = "BP Invoice" And gboolLumpSumInvoice = False Then
    'Check if supplier is Taylor Maxwell stockyard, indicated by TRADE Y
    'if so then perform special process, else offer to generate BP
    Call getSupplier(rsSIDettmp!Supplier)
    
    If Not OK Then
        RestartForm (True)
    Else
        If Trim(rsSupplier!vndclsid) = "TRADE Y" Then
        
        ' 7/2/2002 - no suppliers are trade Y
        
            BPCalledFromSP = True
            Load BPInvMain
            For x = 0 To BPInvMain.cmbSupplier.ListCount - 1
                If Left(Trim(BPInvMain.cmbSupplier.List(x)), 10) = Left(Trim(rsSIDettmp!Supplier), 10) Then
                    BPInvMain.cmbSupplier = BPInvMain.cmbSupplier.List(x)
                    Exit For
                End If
            Next x
                
            BPInvMain.txtAdviceNote = txtAdviceNote
            BPInvMain.AutoGen
            Unload BPInvMain
            'tmp_pidettmp should now hold some rather useful records
            BPTMInvMain.Show vbModal
        Else
            ' BINV/414 No BP required if supplier is "TAYLOR000*"
            If UCase(Left(Trim(rsSIDettmp!Supplier), 9)) = "TAYLOR000" Then
              MsgBox "Not required for a Taylor Maxwell yard", , "AUTOGENERATE"
              GoTo autogen_done
            End If
            
            
            If MsgBox("Auto generate BP Invoice now?", vbYesNo, "BP Invoice") = vbYes Then
                BPCalledFromSP = True
'               Load BPInvMain
                For x = 0 To BPInvMain.cmbSupplier.ListCount - 1
                    If Left(Trim(BPInvMain.cmbSupplier.List(x)), 10) = Left(Trim(rsSIDettmp!Supplier), 10) Then
                        BPInvMain.cmbSupplier = BPInvMain.cmbSupplier.List(x)
                        Exit For
                    End If
                Next x
                    
                BPInvMain.txtAdviceNote = txtAdviceNote
                BPInvMain.AutoGen
                BPInvMain.Show vbModal
            End If
            
autogen_done:
        End If
    End If
End If

Case Else
' No BP required for Michael Douglas
End Select

RestartForm (False) ' true sets focus to advice note


'txtAdviceNote = "TRUE2"
txtAdviceNote.SetFocus

End Sub



Private Sub cmbAddress_Click()

' reset VATcode to customer address as fallback

txtVATCode = amendSPVATCode(rsCustomer!taxschid, CDate(txtInvoiceDate))

' now look for RM00102 record
If Trim(cmbAddress) = gconstFROMHEADER Then GoTo find_rate

Call getCustAddress(txtCustnmbr, cmbAddress) ' populates rsCustAddr
If Not OK Then
    MsgBox "Cant find customer address " & cmbAddress, , "Customer " & txtCustnmbr
    GoTo find_rate
End If

' now use getvatrate to make sure that the VAT code in the customer address is valid.
gcurWork = getVatRate(rsCustAddr!taxschid)
If OK Then
    ' VAT code in address record is OK, it may need to be changed for tax point date
    txtVATCode = amendSPVATCode(Trim(rsCustAddr!taxschid), CDate(txtInvoiceDate))
Else
    ' VAT code on customer address not valid so stay with value from customer record
    ' which has already been adjusted for tax point date above
End If

find_rate:
' now set rate and disable the date fields
txtVATRate = getVatRate(txtVATCode)
txtInvoiceDate.Enabled = False
txtSPTriggerDate.Enabled = False

Exit Sub


End Sub

Private Sub cmbCoffs_Click()

Dim GGVal As Currency, CGVal As Currency, BGVal As Currency, HGVal As Currency
Dim level1 As Currency, level2 As Currency, level3 As Currency, DiscStr As String
Dim GDVal As Currency, CDVal As Currency, BDVal As Currency, HDVal As Currency
Dim LineSource As String, GoodsQty As Currency, PLCOnCoff As Boolean, HaulCount As Currency


HaulCount = 0
PLCOnCoff = False
LineSource = "T"
GoodsQty = 0
'Reset the following variable - possibly the cause of the "Tilcon South Works Problem"
'Changes made by MJB 05/01/2000
GoodsSuppliedBy = ""

If Not IsDate(txtSPTriggerDate) Then
    MsgBox "You must enter the delivery date, so correct prices can be calculated.", vbOKOnly, "Required Data"
    grdOrder.Clear
    txtSPTriggerDate.SetFocus
    cmbCoffs = ""
    Exit Sub
End If

' the TM call-off number is stored in cmbcoffs.listindex
If cmbCoffs.ItemData(cmbCoffs.ListIndex) = 0 Then
    MsgBox "Call-off number is 0", , "Cant continue"
    Exit Sub
End If

' set the Call-off number to real TM Call-off number
txtCoffNo = cmbCoffs.ItemData(cmbCoffs.ListIndex)
grdOrder.Clear

Call get_coffHeader(gstrBranchNumber, txtCoffNo)
If Not OK Then
    MsgBox "Cannot find Call-Off header " & txtCoffNo, vbOKOnly, "Missing Data"
    btnNotes.Enabled = False
    Exit Sub
Else

'Check if this call off has already been processed in the current invoice batch
' now look in invoices awaiting posting
qsql = "SELECT DISTINCT tminvoiceno FROM dbo_sidettmp WHERE Coff_No = " & txtCoffNo & " AND Branch= '" & gstrBranchNumber & "'"
'MsgBox qsql
Set rsadv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsadv.BOF And rsadv.EOF) Then
    If MsgBox("This call off has already been used in this session. Do you want to continue?", vbYesNo) = vbYes Then
    Else
        Exit Sub
    End If
End If

' txtcustomer has already been populated from sop_header
' if rscoffheader!cust_code <> txtcustomer then could offer to change
' txtcustomer here

    If Not IsNull(rsSopHeadeR!ImportantNotes) Or Not IsNull(rsSopHeadeR!CallOffnotes) Then 'Not IsNull(rssopheader!notes)
        SOP_Note = Trim(rsSopHeadeR!ImportantNotes) & Trim(rsSopHeadeR!CallOffnotes) 'Trim(rssopheader!notes)
    Else
        SOP_Note = ""
    End If
    If Not IsNull(rsCoffHeader!note1) Then
        CO_Note1 = rsCoffHeader!note1
    Else
        CO_Note1 = ""
    End If
    If Not IsNull(rsCoffHeader!note2) Then
        CO_Note2 = rsCoffHeader!note2
    Else
        CO_Note2 = ""
    End If
    If Not IsNull(rsCoffHeader!note3) Then
        CO_Note3 = rsCoffHeader!note3
    Else
        CO_Note3 = ""
    End If
    
    If Len(Trim(SOP_Note)) + Len(Trim(CO_Note1)) + Len(Trim(CO_Note2)) + Len(Trim(CO_Note3)) > 0 Then
        StoreImpNotes = Trim(llun(rsSopHeadeR!ImportantNotes))
        StoreCoffNotes = Trim(llun(rsSopHeadeR!CallOffnotes))
        StoreNotes = Trim(llun(rsSopHeadeR!notes))
        StoreHQNotes = Trim(llun(rsSopHeadeR!hqnotes))
        NotesNew.Show vbModal
        btnNotes.Enabled = True
    Else
        btnNotes.Enabled = False
    End If
End If

If (Trim(rsCoffHeader!DelAddrCode) = "" Or IsNull(rsCoffHeader!DelAddrCode)) Then
    If Trim(cmbAddress) = "" Then
        cmbAddress = gconstFROMHEADER
    End If
Else
    If Trim(cmbAddress) = "" Then
        cmbAddress = Trim(rsCoffHeader!DelAddrCode)
    End If
End If

'Populate bottom grid grdOrder with all call off lines relating to order no and call off no


'rsCoffLine should eventually contain name of works from Dynamics supplier address table
qsql = "SELECT plot,stage,coff_no,orderno,coff_suffix,line,dbo_coff_line.works,qty_current FROM dbo_coff_line WHERE coff_no=" + Str(txtCoffNo) + " AND " & _
        "orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND dbo_coff_line.complete=0"
Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffLine.BOF And rsCoffLine.EOF Then
    MsgBox "There are no call off lines available on this call off"
Else
    rsCoffLine.MoveLast
    rsCoffLine.MoveFirst

    ' Goodssuppliedby is blank for the first line of the first Call-Off selected and is then
    ' set to the supplier of its order
    ' For TMB all other call-off lines selected must be from same supplier

    If GoodsSuppliedBy = "" Then
    
        GoodsSuppliedBy = Trim(rsSopHeadeR!Supplier)
        GoTo supplier_ok
        
 '************************************************************************
        ' This old code was intended to allow a choice of supplier for a works that had been taken over
        ' If it ever reinstated it will need mods because PM00300 for TMD hasnt been populated
        ' with works. They were simply copied to nebranch.mdb from a TMB office.
        
        qsql = "SELECT vendorid FROM PM00300 WHERE adrscode='" + Trim(rsCoffLine!works) + "' " & _
                " ORDER BY vendorid"
        Set rsWks = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsWks.BOF And rsWks.EOF Then
            grdOrder.Rows = 0
            MsgBox "Cannot find works " & Trim(rsCoffLine!works) & " in this Call-Off Line. Cannot create an invoice", vbOKOnly, "Missing Data"
            Exit Sub
        Else
            rsWks.MoveLast
            rsWks.MoveFirst
            If rsWks.RecordCount > 1 Then
                'DS991102 BINV251 do not allow user to select supplier
                'get details from order header instead
                'SupplrChoose.Show vbModal
                'GoodsSuppliedBy = Trim(rsWks!vendorid)
                
Works_Select:
                ' 16/02/02 may as well use the orderheader in the first place now
                rsWks.FindFirst "vendorid='" + Trim(rsSopHeadeR!Supplier) + "'"
                GoodsSuppliedBy = Trim(rsSopHeadeR!Supplier)
                
                'End of new code
            Else
                ' only 1 supplier uses this address so store and go
                GoodsSuppliedBy = Trim(rsSopHeadeR!Supplier)
            End If
'*****************************************************************

supplier_ok:
            
            ' has this advice note already been used for this supplier ?
            
            ' first look in invoices prior to this session
            qsql = "SELECT DISTINCT tminvoiceno FROM dbo_sidet WHERE advicenote='" + Trim(txtAdviceNote) + "' AND " & _
                "supplier='" + Trim(GoodsSuppliedBy) + "'"
            Set rsadv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If Not (rsadv.BOF And rsadv.EOF) Then
                MsgBox "This advice note has already been used by this supplier.", vbOKOnly, "Cannot Save Invoice"
                Exit Sub
            End If
            
            ' now look in invoices awaiting posting
            qsql = "SELECT DISTINCT tminvoiceno FROM dbo_sidettmp WHERE advicenote='" + Trim(txtAdviceNote) + "' AND " & _
                "supplier='" + Trim(GoodsSuppliedBy) + "'"
            Set rsadv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If Not (rsadv.BOF And rsadv.EOF) Then
                MsgBox "This advice note has already been used this session.", vbOKOnly, "Cannot Save Invoice"
                Exit Sub
            End If
            
            
            
        End If
    End If

    '###########################
    'COLUMN WIDTHS ARE SET BELOW
    '###########################
    
    grdOrder.Rows = rsCoffLine.RecordCount + 1
    grdOrder.FixedRows = 1
    grdOrder.Cols = 20
    grdOrder.Row = 0
    grdOrder.Col = 0
    grdOrder.Text = "Suffix"
    grdOrder.ColWidth(0) = 0
    grdOrder.Col = 1
    grdOrder.Text = "Line"
    grdOrder.ColWidth(1) = 0
    grdOrder.Col = 2
    grdOrder.Text = "Rev"
    grdOrder.ColWidth(2) = 0
    grdOrder.Col = 3
    grdOrder.Text = "Works"
    grdOrder.ColWidth(3) = 0
    grdOrder.Col = 4
    grdOrder.Text = "Worksname"
    grdOrder.ColWidth(4) = 0
    grdOrder.Col = 5
    grdOrder.Text = "Qty"
    grdOrder.Col = 6
    grdOrder.Text = "Product"
    grdOrder.ColWidth(6) = 0
    grdOrder.Col = 7
    grdOrder.Text = "Description"
    grdOrder.Col = 8
    grdOrder.Text = "D or E"
    grdOrder.Col = 9
    grdOrder.Text = "Goods (" & getCurrencySymbol(txtBPCurr) & ")"
    grdOrder.Col = 10
    grdOrder.Text = "Crane (" & getCurrencySymbol(txtBPCurr) & ")"
    grdOrder.Col = 11
    grdOrder.Text = "Banding (" & getCurrencySymbol(txtBPCurr) & ")"
    grdOrder.Col = 12
    grdOrder.Text = "Per"
    grdOrder.Col = 13
    grdOrder.Text = "BP Discount"
    grdOrder.Col = 14
    grdOrder.Text = "Haulage"
    grdOrder.Col = 15
    grdOrder.Text = "Per"
    grdOrder.Col = 16
    grdOrder.Text = "Nett BP (" & getCurrencySymbol(txtBPCurr) & ")"
    grdOrder.Col = 17
    grdOrder.Text = "Unit SP (" & getCurrencySymbol(txtSPCurr) & ")"
    grdOrder.Col = 18
    grdOrder.Text = "Per"
    grdOrder.Col = 19
    grdOrder.Text = "SP Discount%"
    
    x = 1
    
    ' for each call-off line in turn, display any relevant revisions for operator to choose
    
    Do While Not rsCoffLine.EOF
    
        'Locate current revision, add record to tmp_sop_revisions
        
        'First get the sop line into rstmp
        qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                "line=" + Str(rsCoffLine!Line) + " AND comment_no=0"
        Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsTmp.BOF And rsTmp.EOF Then
            'Oh dear
            MsgBox "Cannot find order line for selected call off"
            Exit Do
        End If
        
        ' are the sop line prices current or has a price rise already been input and is
        ' not yet effective
                
        If CDate(Format(txtSPTriggerDate, gconstDDMMYYYY)) >= CDate(Format(rsTmp!date_effective, gconstDDMMYYYY)) Then
            'The sop_line is current
        Else
            'The sop_line is future, need to review revisions
            qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                "line=" + Str(rsCoffLine!Line) + " AND comment_no=0 AND Inactive = 0 AND rev<>'" + Trim(rsTmp!Rev) + "' ORDER BY date_effective"
            Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsTmp.BOF And rsTmp.EOF Then
                'There is no revision record, so use the sop_lines record
                qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                    "line=" + Str(rsCoffLine!Line) + " AND comment_no=0"
                Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
                If rsTmp.BOF And rsTmp.EOF Then
                    'Oh dear
                    MsgBox "Cannot find order line for selected call off"
                    Exit Do
                End If
            End If
            rsTmp.MoveLast
            rsTmp.MoveFirst
            If rsTmp.RecordCount > 1 Then
                rsTmp.MoveNext
                Do While Not rsTmp.EOF
                    If CDate(Format(rsTmp!date_effective, gconstDDMMYYYY)) > CDate(Format(txtSPTriggerDate, gconstDDMMYYYY)) Then
                        'Last was the current record
                        rsTmp.MovePrevious
                        Exit Do
                    End If
                    rsTmp.MoveNext
                    If rsTmp.EOF Then
                        'Last was current record
                        rsTmp.MovePrevious
                        Exit Do
                    End If
                Loop
            End If
        End If
    
        'Current record in rstmp is currently applicable but may have come from sop_line or sop_revisions
        
        'Check for revisions less than [REVDAYS] days before this
        'Display choice for user if any exist. Set rstmp to record selected
        
        'If rsTmp record is original entry, show the 01/01/1990 revision
        If Str(CDate(Format(rsTmp!date_effective, gconstDDMMYYYY))) = "01/01/1990" Then
            'Future record in rsTmp ???
            ' Select certain revisions only
            qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                "comment_no=0 AND line=" + Str(rsCoffLine!Line) + " AND (date_effective>=#" & _
                Format(CDate(txtSPTriggerDate) - gintRevDays, "mm/dd/yyyy") + "# OR " & _
                "date_effective=#01/01/1990#) AND Inactive = 0 ORDER BY date_effective,rev DESC"
        Else
            ' select all revisions for this line
            qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                "comment_no=0 AND " & _
                "line=" + Str(rsCoffLine!Line)
            'qsql = qsql & " AND (date_effective>=#" & Format(CDate(txtSPTriggerDate) - (gintRevDays * 2), "mm/dd/yyyy") & "#"
            'qsql = qsql & " OR date_effective=#01/01/1990#)"
            qsql = qsql & " AND Inactive = 0 ORDER BY date_effective DESC,rev DESC"
        End If
        
        Set rsAltRevs = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsAltRevs.BOF And rsAltRevs.EOF Then
            'No alternatives found, so use current rstmp record, probably the sop_line
            'Write current rstmp record into tmp_sop_revisions for easy retrieval
            LineSource = "T"
            TSQL = "INSERT INTO tmp_sop_revisions (rev,prodcode,orderno,line" & _
                ",description1,description2,description3,d_or_e,spgbp,spordercurncyid,speur," & _
                "spper,spdisc,sizeshape,analysiscode,goodsgbp,goodsdisc1,goodsdisc2,goodsdisc3," & _
                "cranegbp,cranedisc1,cranedisc2,cranedisc3,bandgbp,banddisc1,banddisc2,banddisc3," & _
                "haulgbp,hauldisc1,hauldisc2,hauldisc3,bpper,haulper,buyers_order_line,goodseur,craneeur,bandeur,hauleur) VALUES (" & _
                "'" + Trim(rsTmp!Rev) + "'," & _
                "'" + IIf(IsNull(rsTmp!prodcode), "", Trim(rsTmp!prodcode)) + "'," & _
                "'" + Trim(rsTmp!Orderno) + "'," & _
                 Str(rsTmp!Line) + "," & _
                """" + Trim(rsTmp!description1) + """" + "," & _
                "'" + IIf(IsNull(rsTmp!description2), "", Trim(rsTmp!description2)) + "'," & _
                "'" + IIf(IsNull(rsTmp!description3), "", Trim(rsTmp!description3)) + "'," & _
                "'" + rsTmp!D_OR_E + "',"
                ' 20/2/02 3 occurrences of this mod
                ' extra decimal place allowed in SP for Michael Douglas brick slips
                Select Case gstrCompanyID
                Case "TMB"
                  TSQL = TSQL & IIf(IsNull(rsTmp!SPGBP), "0", Format(rsTmp!SPGBP, "########0.00##")) + ","
                  TSQL = TSQL & IIf(IsNull(rsTmp!SPordercurncyID), "0", Format(rsTmp!SPordercurncyID, "########0.00##")) + ","
                Case "TMD"
                  TSQL = TSQL & IIf(IsNull(rsTmp!SPGBP), "0", Format(rsTmp!SPGBP, "########0.000")) + ","
                  TSQL = TSQL & IIf(IsNull(rsTmp!SPordercurncyID), "0", Format(rsTmp!SPordercurncyID, "########0.000")) + ","
                End Select
                TSQL = TSQL & IIf(IsNull(rsTmp!SPEUR), "0", Format(rsTmp!SPEUR, "########0.00")) + "," & _
                "'" + IIf(IsNull(rsTmp!SPPer), "", rsTmp!SPPer) + "'," & _
                Str(rsTmp!SPdisc) + ","
                
                'MsgBox TSQL
                
                TSQL = TSQL + "'" + IIf(IsNull(rsTmp!sizeshape), "", rsTmp!sizeshape) + "'," & _
                "'" + IIf(IsNull(rsTmp!analysiscode), "", rsTmp!analysiscode) + "'," & _
                Str(rsTmp!GoodsGBP) + "," + Str(rsTmp!goodsdisc1) + "," + Str(rsTmp!goodsdisc2) + "," + Str(rsTmp!goodsdisc3) + "," & _
                Str(rsTmp!CraneGBP) + "," + Str(rsTmp!cranedisc1) + "," + Str(rsTmp!cranedisc2) + "," + Str(rsTmp!cranedisc3) + "," & _
                Str(rsTmp!BandGBP) + "," + Str(rsTmp!banddisc1) + "," + Str(rsTmp!banddisc2) + "," + Str(rsTmp!banddisc3) + "," & _
                Str(rsTmp!HaulGBP) + "," + Str(rsTmp!hauldisc1) + "," + Str(rsTmp!hauldisc2) + "," + Str(rsTmp!hauldisc3) + "," & _
                "'" + rsTmp!BPper + "','" + rsTmp!HaulPer + "','" + Trim(llun(rsTmp!buyers_order_line)) + "','" + Str(rsTmp!GoodsEUR) + "','" + Str(rsTmp!CraneEUR) + "','" + Str(rsTmp!BandEUR) + "','" + Str(rsTmp!HaulEUR) + "')"
            dbTMP.Execute TSQL, dbSeeChanges
        Else
            rsAltRevs.MoveLast
            rsAltRevs.MoveFirst
            
            RevType = "L"
            qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                "line=" + Str(rsCoffLine!Line) + " AND comment_no=0"
            Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsTmp.BOF And rsTmp.EOF Then
                'Oh dear
                MsgBox "Cannot find order line for selected call off"
                Exit Do
            End If
            
            ' Operator must now choose a revision
            
            RevisionChoose.Show vbModal
            
            If RevType = "L" Then
                ' Current sop_line record has been chosen
                'Write rstmp record into tmp_sop_revisions
                LineSource = "T"
                TSQL = "INSERT INTO tmp_sop_revisions (rev,prodcode,orderno,line" & _
                ",description1,description2,description3,d_or_e,spgbp,spordercurncyid,speur," & _
                "spper,spdisc,sizeshape,analysiscode,goodsgbp,goodsdisc1,goodsdisc2,goodsdisc3," & _
                "cranegbp,cranedisc1,cranedisc2,cranedisc3,bandgbp,banddisc1,banddisc2,banddisc3," & _
                "haulgbp,hauldisc1,hauldisc2,hauldisc3,bpper,haulper,buyers_order_line,goodsEUR,craneeur,bandeur,hauleur) VALUES (" & _
                "'" + Trim(rsTmp!Rev) + "'," & _
                "'" + IIf(IsNull(rsTmp!prodcode), "", Trim(rsTmp!prodcode)) + "'," & _
                "'" + Trim(rsTmp!Orderno) + "'," & _
                 Str(rsTmp!Line) + "," & _
                """" + Trim(rsTmp!description1) + """" + "," & _
                "'" + IIf(IsNull(rsTmp!description2), "", Trim(rsTmp!description2)) + "'," & _
                "'" + IIf(IsNull(rsTmp!description3), "", Trim(rsTmp!description3)) + "'," & _
                "'" + rsTmp!D_OR_E + "',"
                ' 20/2/02 3 occurrences of this mod
                ' extra decimal place allowed in SP for Michael Douglas brick slips
                Select Case gstrCompanyID
                Case "TMB"
                  TSQL = TSQL & IIf(IsNull(rsTmp!SPGBP), "0", Format(rsTmp!SPGBP, "########0.00##")) + ","
                  TSQL = TSQL & IIf(IsNull(rsTmp!SPordercurncyID), "0", Format(rsTmp!SPordercurncyID, "########0.00##")) + ","
                Case "TMD"
                  TSQL = TSQL & IIf(IsNull(rsTmp!SPGBP), "0", Format(rsTmp!SPGBP, "########0.000")) + ","
                  TSQL = TSQL & IIf(IsNull(rsTmp!SPordercurncyID), "0", Format(rsTmp!SPordercurncyID, "########0.000")) + ","
                End Select
                TSQL = TSQL & IIf(IsNull(rsTmp!SPEUR), "0", Format(rsTmp!SPEUR, "########0.00##")) + "," & _
                "'" + IIf(IsNull(rsTmp!SPPer), "", rsTmp!SPPer) + "'," & _
                Str(rsTmp!SPdisc) + ","

                TSQL = TSQL + "'" + IIf(IsNull(rsTmp!sizeshape), "", rsTmp!sizeshape) + "'," & _
                "'" + IIf(IsNull(rsTmp!analysiscode), "", rsTmp!analysiscode) + "'," & _
                Str(rsTmp!GoodsGBP) + "," + Str(rsTmp!goodsdisc1) + "," + Str(rsTmp!goodsdisc2) + "," + Str(rsTmp!goodsdisc3) + "," & _
                Str(rsTmp!CraneGBP) + "," + Str(rsTmp!cranedisc1) + "," + Str(rsTmp!cranedisc2) + "," + Str(rsTmp!cranedisc3) + "," & _
                Str(rsTmp!BandGBP) + "," + Str(rsTmp!banddisc1) + "," + Str(rsTmp!banddisc2) + "," + Str(rsTmp!banddisc3) + "," & _
                Str(rsTmp!HaulGBP) + "," + Str(rsTmp!hauldisc1) + "," + Str(rsTmp!hauldisc2) + "," + Str(rsTmp!hauldisc3) + "," & _
                "'" + rsTmp!BPper + "','" + rsTmp!HaulPer + "','" + Trim(llun(rsTmp!buyers_order_line)) + ",'" + ",'" + Str(rsTmp!GoodsEUR) + "','" + Str(rsTmp!CraneEUR) + "','" + Str(rsTmp!BandEUR) + "','" + Str(rsTmp!HaulEUR) + "')"
                'MsgBox TSQL
                dbTMP.Execute TSQL, dbSeeChanges
            Else
                ' A revision has been chosen
                ' Write selected rsAltRevs record to tmp_sop_revisions
                LineSource = "R"
                TSQL = "INSERT INTO tmp_sop_revisions (rev,prodcode,orderno,line" & _
                    ",description1,description2,description3,d_or_e,spgbp,spordercurncyid,speur," & _
                    "spper,spdisc,sizeshape,analysiscode,goodsgbp,goodsdisc1,goodsdisc2,goodsdisc3," & _
                    "cranegbp,cranedisc1,cranedisc2,cranedisc3,bandgbp,banddisc1,banddisc2,banddisc3," & _
                    "haulgbp,hauldisc1,hauldisc2,hauldisc3,bpper,haulper,buyers_order_line,goodseur,craneeur,bandeur,hauleur) VALUES (" & _
                    "'" + Trim(rsAltRevs!Rev) + "'," & _
                    "'" + IIf(IsNull(rsAltRevs!prodcode), "", Trim(rsAltRevs!prodcode)) + "'," & _
                    "'" + Trim(rsAltRevs!Orderno) + "'," & _
                     Str(rsAltRevs!Line) + "," & _
                    """" + Trim(rsAltRevs!description1) + """" + "," & _
                    "'" + IIf(IsNull(rsAltRevs!description2), "", Trim(rsAltRevs!description2)) + "'," & _
                    "'" + IIf(IsNull(rsAltRevs!description3), "", Trim(rsAltRevs!description3)) + "'," & _
                    "'" + rsAltRevs!D_OR_E + "',"
                    ' 20/2/02 3 occurrences of this mod
                    ' extra decimal place allowed in SP for Michael Douglas brick slips
                    Select Case gstrCompanyID
                    Case "TMB"
                      TSQL = TSQL + IIf(IsNull(rsAltRevs!SPGBP), "0", Format(rsAltRevs!SPGBP, "########0.00##")) + ","
                      TSQL = TSQL & IIf(IsNull(rsAltRevs!SPordercurncyID), "0", Format(rsAltRevs!SPordercurncyID, "########0.00##")) + ","
                    Case "TMD"
                      TSQL = TSQL + IIf(IsNull(rsAltRevs!SPGBP), "0", Format(rsAltRevs!SPGBP, "########0.000")) + ","
                      TSQL = TSQL & IIf(IsNull(rsAltRevs!SPordercurncyID), "0", Format(rsAltRevs!SPordercurncyID, "########0.000")) + ","
                    End Select
                    TSQL = TSQL & IIf(IsNull(rsAltRevs!SPEUR), "0", Format(rsAltRevs!SPEUR, "########0.00##")) + "," & _
                    "'" + IIf(IsNull(rsAltRevs!SPPer), "", rsAltRevs!SPPer) + "'," & _
                    Str(rsAltRevs!SPdisc) + "," & _
                    "'" + IIf(IsNull(rsAltRevs!sizeshape), "", rsAltRevs!sizeshape) + "'," & _
                    "'" + IIf(IsNull(rsAltRevs!analysiscode), "", rsAltRevs!analysiscode) + "'," & _
                    Str(rsAltRevs!GoodsGBP) + "," + Str(rsAltRevs!goodsdisc1) + "," + Str(rsAltRevs!goodsdisc2) + "," + Str(rsAltRevs!goodsdisc3) + "," & _
                    Str(rsAltRevs!CraneGBP) + "," + Str(rsAltRevs!cranedisc1) + "," + Str(rsAltRevs!cranedisc2) + "," + Str(rsAltRevs!cranedisc3) + "," & _
                    Str(rsAltRevs!BandGBP) + "," + Str(rsAltRevs!banddisc1) + "," + Str(rsAltRevs!banddisc2) + "," + Str(rsAltRevs!banddisc3) + "," & _
                    Str(rsAltRevs!HaulGBP) + "," + Str(rsAltRevs!hauldisc1) + "," + Str(rsAltRevs!hauldisc2) + "," + Str(rsAltRevs!hauldisc3) + "," & _
                    "'" + rsAltRevs!BPper + "','" + rsAltRevs!HaulPer + "','" + Trim(llun(rsAltRevs!buyers_order_line)) + "','" + Str(rsTmp!GoodsEUR) + "','" + Str(rsTmp!CraneEUR) + "','" + Str(rsTmp!BandEUR) + "','" + Str(rsTmp!HaulEUR) + "')"
                'MsgBox TSQL
                dbTMP.Execute TSQL, dbSeeChanges
            End If
        End If
        
        ' one new record has been added to tmp_sop_revisions for this coff_line
                
        'Put values from rsCoffLine and rstmp into grid
        If LineSource = "T" Then
            If rsTmp!GoodsGBP > 0 Then
                'This line has goods on it
                GoodsQty = GoodsQty + rsCoffLine!qty_current
            End If
            If rsTmp!analysiscode = "HP" Then
                PLCOnCoff = True
            End If
        Else
            If rsAltRevs!GoodsGBP > 0 Then
                'This line has goods on it
                GoodsQty = GoodsQty + rsCoffLine!qty_current
            End If
            If rsAltRevs!analysiscode = "HP" Then
                PLCOnCoff = True
            End If
        End If
        
        'Work out BP Stuff
        If LineSource = "T" Then
            Select Case txtBPCurr
            Case "GBP"
                GGVal = rsTmp!GoodsGBP
            Case "EUR"
                GGVal = rsTmp!GoodsEUR
            Case Else
                MsgBox "CALL IT! New Curr"
            End Select
            If rsTmp!D_OR_E = "D" Then
                Select Case txtBPCurr
                Case "GBP"
                    CGVal = rsTmp!CraneGBP
                    BGVal = rsTmp!BandGBP
                    'HGVal = rsTmp!HaulGBP
                Case "EUR"
                    CGVal = rsTmp!CraneEUR
                    BGVal = rsTmp!BandEUR
                    'HGVal = rsTmp!HaulEUR
                Case Else
                    MsgBox "CALL IT! New Curr"
                End Select
                Select Case txtHaulCurr
                Case "GBP"
                    HGVal = rsTmp!HaulGBP
                Case "EUR"
                    HGVal = rsTmp!HaulEUR
                Case Else
                    MsgBox "CALL IT! New Curr"
                End Select
            Else
                CGVal = 0
                BGVal = 0
                HGVal = 0
            End If
'            level1 = GGVal - (GGVal * (rsTmp!goodsdisc1 / 100))
            level1 = Format(GGVal, "#,##0.00##")
            level1 = level1 - (level1 * (rsTmp!goodsdisc1 / 100))
            level2 = level1 - (level1 * (rsTmp!goodsdisc2 / 100))
            level3 = level2 - (level2 * (rsTmp!goodsdisc3 / 100))
            GDVal = level3
            level1 = CGVal - (CGVal * (rsTmp!cranedisc1 / 100))
            level2 = level1 - (level1 * (rsTmp!cranedisc2 / 100))
            level3 = level2 - (level2 * (rsTmp!cranedisc3 / 100))
            CDVal = level3
            level1 = BGVal - (BGVal * (rsTmp!banddisc1 / 100))
            level2 = level1 - (level1 * (rsTmp!banddisc2 / 100))
            level3 = level2 - (level2 * (rsTmp!banddisc3 / 100))
            BDVal = level3
            level1 = HGVal - (HGVal * (rsTmp!hauldisc1 / 100))
            level2 = level1 - (level1 * (rsTmp!hauldisc2 / 100))
            level3 = level2 - (level2 * (rsTmp!hauldisc3 / 100))
            HDVal = level3
        Else
            Select Case txtBPCurr
                Case "GBP"
                    GGVal = rsAltRevs!GoodsGBP
                    CGVal = rsAltRevs!CraneGBP
                    BGVal = rsAltRevs!BandGBP
                Case "EUR"
                    GGVal = rsAltRevs!GoodsEUR
                    CGVal = rsAltRevs!CraneEUR
                    BGVal = rsAltRevs!BandEUR
                Case Else
                    MsgBox "CALL IT! New Curr"
                End Select
            
            If rsTmp!D_OR_E = "D" Then
                Select Case txtHaulCurr
                    Case "GBP"
                        HGVal = rsAltRevs!HaulGBP
                    Case "EUR"
                        HGVal = rsAltRevs!HaulEUR
                End Select
            Else
                HGVal = 0
            End If
            level1 = GGVal - (GGVal * (rsAltRevs!goodsdisc1 / 100))
            level2 = level1 - (level1 * (rsAltRevs!goodsdisc2 / 100))
            level3 = level2 - (level2 * (rsAltRevs!goodsdisc3 / 100))
            GDVal = level3
            level1 = CGVal - (CGVal * (rsAltRevs!goodsdisc1 / 100))
            level2 = level1 - (level1 * (rsAltRevs!goodsdisc2 / 100))
            level3 = level2 - (level2 * (rsAltRevs!goodsdisc3 / 100))
            CDVal = level3
            level1 = BGVal - (BGVal * (rsAltRevs!goodsdisc1 / 100))
            level2 = level1 - (level1 * (rsAltRevs!goodsdisc2 / 100))
            level3 = level2 - (level2 * (rsAltRevs!goodsdisc3 / 100))
            BDVal = level3
            level1 = HGVal - (HGVal * (rsAltRevs!goodsdisc1 / 100))
            level2 = level1 - (level1 * (rsAltRevs!goodsdisc2 / 100))
            level3 = level2 - (level2 * (rsAltRevs!goodsdisc3 / 100))
            HDVal = level3
        End If
        
        grdOrder.Row = x
        grdOrder.Col = 0
        grdOrder.CellAlignment = 0
        grdOrder.Text = rsCoffLine!COFF_Suffix
        grdOrder.Col = 1
        grdOrder.CellAlignment = 0
        grdOrder.Text = rsCoffLine!Line
        grdOrder.Col = 2
        grdOrder.CellAlignment = 0
        If LineSource = "T" Then
            grdOrder.Text = rsTmp!Rev
        Else
            grdOrder.Text = rsAltRevs!Rev
        End If
        grdOrder.Col = 3
        grdOrder.CellAlignment = 0
        grdOrder.Text = rsCoffLine!works
        grdOrder.Col = 4
        grdOrder.CellAlignment = 0
        'grdOrder.Text = rsCoffLine!worksname
        grdOrder.Col = 5
        grdOrder.CellAlignment = 0
        grdOrder.Text = Format(rsCoffLine!qty_current, "########0.00")
        grdOrder.Col = 6
        grdOrder.CellAlignment = 0
        If LineSource = "T" Then
            grdOrder.Text = IIf(IsNull(rsTmp!prodcode), "", rsTmp!prodcode)
        Else
            grdOrder.Text = IIf(IsNull(rsAltRevs!prodcode), "", rsAltRevs!prodcode)
        End If
        grdOrder.Col = 7
        grdOrder.CellAlignment = 0
        If LineSource = "T" Then
            grdOrder.Text = rsTmp!description1
        Else
            grdOrder.Text = rsAltRevs!description1
        End If
        grdOrder.Col = 8
        grdOrder.CellAlignment = 0
        If LineSource = "T" Then
            grdOrder.Text = rsTmp!D_OR_E
        Else
            grdOrder.Text = rsAltRevs!D_OR_E
        End If

        grdOrder.Col = 9
        grdOrder.Text = Format(GGVal, "########0.00##")
        grdOrder.Col = 10
        grdOrder.Text = Format(CGVal, "########0.00##")
        grdOrder.Col = 11
        grdOrder.Text = Format(BGVal, "########0.00##")
        grdOrder.Col = 12
        If LineSource = "T" Then
            grdOrder.Text = Trim(rsTmp!BPper)
        Else
            grdOrder.Text = Trim(rsAltRevs!BPper)
        End If
        grdOrder.Col = 13
        If LineSource = "T" Then
            DiscStr = IIf(rsTmp!goodsdisc1 = 0, "", Format(rsTmp!goodsdisc1, "######0.00##"))
            If rsTmp!goodsdisc2 > 0 Then
                If Trim(DiscStr = "") Then
                    DiscStr = Format(rsTmp!goodsdisc2, "######0.00##")
                Else
                    DiscStr = DiscStr + "," + Format(rsTmp!goodsdisc2, "######0.00##")
                End If
            End If
            If rsTmp!goodsdisc3 > 0 Then
                If Trim(DiscStr = "") Then
                    DiscStr = Format(rsTmp!goodsdisc3, "######0.00##")
                Else
                    DiscStr = DiscStr + "," + Format(rsTmp!goodsdisc3, "######0.00##")
                End If
            End If
            grdOrder.Text = Trim(DiscStr)
        Else
            DiscStr = IIf(rsAltRevs!goodsdisc1 = 0, "", Format(rsAltRevs!goodsdisc1, "######0.00##"))
            If rsAltRevs!goodsdisc2 > 0 Then
                If Trim(DiscStr = "") Then
                    DiscStr = Format(rsAltRevs!goodsdisc2, "######0.00##")
                Else
                    DiscStr = DiscStr + "," + Format(rsAltRevs!goodsdisc2, "######0.00##")
                End If
            End If
            If rsAltRevs!goodsdisc3 > 0 Then
                If Trim(DiscStr = "") Then
                    DiscStr = Format(rsAltRevs!goodsdisc3, "######0.00##")
                Else
                    DiscStr = DiscStr + "," + Format(rsAltRevs!goodsdisc3, "######0.00##")
                End If
            End If
            grdOrder.Text = Trim(DiscStr)
        End If

        grdOrder.Col = 14
        grdOrder.Text = Format(HGVal, "########0.00##")
        HaulCount = HaulCount + CCur(HGVal)
        grdOrder.Col = 15
        If LineSource = "T" Then
        grdOrder.Text = Trim(rsTmp!HaulPer)
        Else
            grdOrder.Text = Trim(rsAltRevs!HaulPer)
        End If
        grdOrder.Col = 16
        
        'CHANGED TO 2 DECIMAL PLACES BY SEY ON 02/02/2015 AS THE ROUNDING AGAINST THE ORDER WAS GIVING OVERCHARGE ISSUES (18.04.36)
        
        'grdOrder.Text = Format(GDVal + CDVal + BDVal + HDVal, "########0.00")
        grdOrder.Text = Format(GDVal + CDVal + BDVal + HDVal, "########0.00##")

        grdOrder.Col = 17
        grdOrder.CellAlignment = 6
        
        ' 19/2/2 - Michael Douglas need 3 decimal places for brick slips
        Select Case gstrCompanyID
            Case "TMB"
                If LineSource = "T" Then
                    If txtSPCurr = "GBP" Then
                        grdOrder.Text = Format(rsTmp!SPGBP, "########0.00##")
                    Else
                        grdOrder.Text = Format(rsTmp!SPEUR, "########0.00##")
                    End If
                Else
                    If txtSPCurr = "GBP" Then
                        grdOrder.Text = Format(rsAltRevs!SPGBP, "#########0.00##")
                    Else
                        grdOrder.Text = Format(rsAltRevs!SPEUR, "#########0.00##")
                    End If
                End If
            Case "TMD"
                If LineSource = "T" Then
                grdOrder.Text = Format(rsTmp!SPGBP, "########0.000")
                Else
                    grdOrder.Text = Format(rsAltRevs!SPGBP, "#########0.000")
                End If
        End Select
        
        grdOrder.Col = 18
        grdOrder.CellAlignment = 0
        If LineSource = "T" Then
        grdOrder.Text = IIf(IsNull(rsTmp!SPPer), "", rsTmp!SPPer)
        Else
            grdOrder.Text = IIf(IsNull(rsAltRevs!SPPer), "", rsAltRevs!SPPer)
        End If
        grdOrder.Col = 19
        grdOrder.CellAlignment = 6
        'If LineSource = "T" Then
        '    grdOrder.Text = Format(rsTmp!spdisc, "########0.00")
        'Else
        '    grdOrder.Text = Format(rsAltRevs!spdisc, "#######0.00")
        'End If
        'Now get discount from order header
        grdOrder.Text = Format(txtsettdisc, "######0.00")
        rsCoffLine.MoveNext
        x = x + 1
    Loop
End If
'MAKE SURE THAT COLUMN WIDTHS ARE HOW THEY SHOULD BE
'MJB991019
grdOrder.ColWidth(0) = 0 'suffix
grdOrder.ColWidth(1) = 500 'line
grdOrder.ColWidth(2) = 0 'rev
grdOrder.ColWidth(3) = 0 'works
grdOrder.ColWidth(4) = 0 'worksname
grdOrder.ColWidth(5) = 840 'qty
grdOrder.ColWidth(6) = 0 'product
grdOrder.ColWidth(7) = 2400 'description
grdOrder.ColWidth(8) = 600 'd or e
grdOrder.ColWidth(9) = 850 'goods
grdOrder.ColWidth(10) = 850 'crane
grdOrder.ColWidth(11) = 850 'banding
grdOrder.ColWidth(12) = 850 'per
grdOrder.ColWidth(13) = 1020 'bp discount
grdOrder.ColWidth(14) = 850 'haulage
grdOrder.ColWidth(15) = 600 'per
'If txtBPCurr = "GBP" Then
    grdOrder.ColWidth(16) = 1200 'nett bp
'Else
'    grdOrder.ColWidth(16) = 0 'nett bp
'End If
grdOrder.ColWidth(17) = 1200 'unit sp
grdOrder.ColWidth(18) = 600 'per
grdOrder.ColWidth(19) = 1125 'sp discount

If HaulCount = 0 Then
    grdOrder.ColWidth(14) = 0
    grdOrder.ColWidth(15) = 0
Else
    grdOrder.ColWidth(14) = 850
    grdOrder.ColWidth(15) = 600
End If

If Trim(gstrCompanyID) = "TMB" Then
  If GoodsQty < PLCQty And PLCOnCoff = False Then
    'Warn the user that perhaps a part load charge should apply
    MsgBox "This call off has a goods quantity less than " + Trim(Str(PLCQty)) + ". Perhaps a part load charge should apply", vbOKOnly, "Warning"
  End If
End If

End Sub

Private Sub cmbSPTrigger_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtSPTriggerDate.SetFocus
End Sub

Private Sub cmdOrderSearch_Click()

Dim CallOffNo As String
Dim rsCallOffNoEnq As Recordset
Dim Message As String

EnterCallOffNumber:

CallOffNo = InputBox("Please enter the Taylor Maxwell call-off number:", "Please note....")
If Len(Trim(CallOffNo)) = 0 Then Exit Sub

If Not IsNumeric(CallOffNo) Then
MsgBox "The number you entered is not numeric. Please try again.", vbInformation, "Please note...."
GoTo EnterCallOffNumber
End If

SQL = "SELECT DISTINCT ORDERNO FROM dbo_coff_line "
SQL = SQL & " WHERE COFF_NO = " & CallOffNo
SQL = SQL & " ORDER BY ORDERNO"
Set rsCallOffNoEnq = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks
DoEvents

If rsCallOffNoEnq.EOF And rsCallOffNoEnq.BOF Then
MsgBox "No orders could be found that reference call-off " & CallOffNo & ". Please try another number.", vbInformation, "Please note...."
Set rsCallOffNoEnq = Nothing
GoTo EnterCallOffNumber
Else
    rsCallOffNoEnq.MoveLast
    rsCallOffNoEnq.MoveFirst
    'MsgBox "Found " & rsCallOffNoEnq.RecordCount & " orders that reference call-off " & CallOffNo & "."
End If

If rsCallOffNoEnq.RecordCount <> 0 Then
Message = Trim(rsCallOffNoEnq!Orderno)
loop1:
If rsCallOffNoEnq.EOF Then GoTo Loop1End
Message = Message & Chr(10) & Trim(rsCallOffNoEnq!Orderno)
rsCallOffNoEnq.MoveNext
GoTo loop1
Loop1End:
MsgBox rsCallOffNoEnq.RecordCount & " orders found for call-off " & CallOffNo & ":" & Chr(10) & Chr(10) & Message, , "Please note...."
End If

Set rsCallOffNoEnq = Nothing

End Sub

Private Sub Command1_Click()

' Delete the last line from the top grid

SPIsModified = True
If grdInvoice.Rows = 0 Then Exit Sub
grdInvoice.Row = grdInvoice.Rows - 1
grdInvoice.Col = 6
If Trim(grdInvoice.Text) = "C" Then
    'This is a comment, so delete it
    rsSiCmt.MoveLast
    TSQL = "DELETE FROM dbo_sidetcmt WHERE tminvoiceno='" + Trim(gstrInternalSPInvoiceno) + "' AND " & _
        "seqno=" + Str(rsSiCmt!seqno) + " AND commentno=" + Str(rsSiCmt!commentno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TSQL = "DELETE * FROM tmp_sidetcmt WHERE " & _
        "seqno=" + Str(rsSiCmt!seqno) + " AND commentno=" + Str(rsSiCmt!commentno)
    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
Else
    If rsSIDettmp.BOF And rsSIDettmp.EOF Then Exit Sub
    'This is an invoice line, so delete it
    rsSIDettmp.MoveLast
    ' rsSIDettmp!Action is null if we are editing a record which is already in main database
    ' the delete wouldn't mind if the line existed or not
    If IsNull(rsSIDettmp!Action) Or rsSIDettmp!Action <> "A" Then
        ' Remove records from main database
        
        TSQL = "DELETE FROM dbo_sidettmp WHERE advicenote='" + Trim(rsSIDettmp!AdviceNote) + "' AND " & _
             "orderno='" + Trim(rsSIDettmp!Orderno) + "' AND " & _
             "val(seqno)=" + Trim(Str(rsSIDettmp!seqno)) + " AND " & _
             "tminvoiceno='" + Trim(gstrInternalSPInvoiceno) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        TSQL = "DELETE FROM dbo_sidetpend WHERE advicenote='" + Trim(rsSIDettmp!AdviceNote) + "' AND " & _
             "orderno='" + Trim(rsSIDettmp!Orderno) + "' AND " & _
             "val(seqno)=" + Trim(Str(rsSIDettmp!seqno)) + " AND " & _
             "tminvoiceno='" + Trim(gstrInternalSPInvoiceno) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    End If
    
    ' always delete this line from the temp database
    
    TSQL = "DELETE * FROM tmp_sidettmp WHERE seqno=" + Str(rsSIDettmp!seqno)
    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If

' redisplay top grid from temporary database and recalculate total goods at foot of screen

PopulateGrdInvoice

End Sub

Private Sub Command1_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub


Private Sub Command4_Click()
RefreshTempTables
End Sub

Private Sub Command2_Click()
' 1/12/2008 ADD dont delete this button
' it also has to be visible and tabstop true
' without it, focus goes to txtdealno when returning frm BPInvMain
' and when just Cancelling this SP invoice

End Sub

Private Sub Form_Activate()
If gstrInternalSPInvoiceno = "" Then
    Unload SPInvMain
End If

'the following was copied from Form_Load by MJB 19/10/99 to combat an Error 91 problem.
' get the days leeway for looking back for sop-revisions and save

' TEST - should be able to get rid of this as already in Form_Load

Call getSysNos("REVDAYS")
gintRevDays = rsSysNos!numval
End Sub

Private Sub Form_Load()

SPReady = False

DiscAmt = 0

SPCRComments = ""
If gboolLumpSumInvoice = True Then
    SPInvMain.Caption = "Raise SP Lump Sum Invoice"
    Label2.Visible = False
    cmbSPTrigger.Visible = False
End If

RestartForm (False) ' false doesnt set focus to advicenote

' get the days leeway for looking back for sop-revisions and save
Call getSysNos("REVDAYS")
gintRevDays = rsSysNos!numval

SPReady = True


End Sub

Sub FlushTmpFiles()

Dim TSQL As String

'TSQL = "DELETE * FROM tmp_ordhead"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'TSQL = "DELETE * FROM tmp_ordprod"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'TSQL = "DELETE * FROM tmp_ordsize"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'TSQL = "DELETE * FROM tmp_sidettmp"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'TSQL = "DELETE * FROM tmp_siheadtmp"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough


End Sub



Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsadv = Nothing
Set rsSiCmt = Nothing
Set rsSIDettmp = Nothing
Set rsTmp = Nothing
Set rsCoffHeader = Nothing
Set rsCoffLine = Nothing
Set rsWks = Nothing
Set rsAltRevs = Nothing
Set rsSopRevision = Nothing
Set rsInvHead = Nothing
Set rsSopHeadeR = Nothing
Set rsDeliveryAddress = Nothing
Set rsd = Nothing
Set rsCustomer = Nothing
Set rscoffs = Nothing
Set rsSysNos = Nothing

StoreImpNotes = ""
StoreCoffNotes = ""
StoreNotes = ""

Screen.MousePointer = 0
End Sub

Private Sub grdInvoice_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub grdOrder_DblClick()

QueryAdvice = txtAdviceNote
QueryDelDate = txtSPTriggerDate
QueryInvDate = txtInvoiceDate
DoEvents

'CHECK IF THIS LINE HAS ALREADY BEEN PICKED UP - START
qsql = "SELECT * FROM tmp_sidettmp"
qsql = qsql & " WHERE branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND orderno = '" & Trim(txtOrderPrefix) & Trim(txtdealno) & "'"
qsql = qsql & " AND line = " & grdOrder.TextMatrix(grdOrder.Row, 1)
'debug.print cmbCoffs.ItemData(cmbCoffs.ListIndex)
qsql = qsql & " AND coff_no = " & cmbCoffs.ItemData(cmbCoffs.ListIndex)
qsql = qsql & " AND coff_suffix = " & grdOrder.TextMatrix(grdOrder.Row, 0)
'debug.print qsql
Set rsSIDettmp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

If Not rsSIDettmp.EOF And Not rsSIDettmp.BOF Then
Response = MsgBox("LINE ALREADY INVOICED?" & Chr(10) & Chr(10) & "This line looks like it's already been picked up on an invoice, do you want to carry on and use it again?", vbInformation + vbYesNo, "Please note....")
    If Response = vbNo Then
    Exit Sub
    End If
End If

'If grdInvoice.Rows > 1 Then
'    Dim WhichRow As Long
'    Dim WhichCol As Long
'    For WhichRow = 1 To grdInvoice.Rows - 1
'        If grdInvoice.TextMatrix(WhichRow, 0) = Trim(txtOrderPrefix) & Trim(txtdealno) _
'        And grdInvoice.TextMatrix(WhichRow, 1) = Trim(Left(cmbCoffs, InStr(1, cmbCoffs, " "))) _
'        And grdInvoice.TextMatrix(WhichRow, 2) = grdOrder.TextMatrix(grdOrder.Row, 0) _
'        And grdInvoice.TextMatrix(WhichRow, 3) = grdOrder.TextMatrix(grdOrder.Row, 1) Then
'        Response = MsgBox("LINE ALREADY PICKED?" & Chr(10) & Chr(10) & "This line looks like it's already been added to the grid above, do you want to carry on and use it again?", vbInformation + vbYesNo, "Please note....")
'            If Response = vbNo Then
'            Exit Sub
'            End If
'        End If
'    Next WhichRow
'End If
'CHECK IF THIS LINE HAS ALREADY BEEN PICKED UP - END

If Trim(txtAdviceNote) = "" Then
    MsgBox "Please enter the Advice Note Number", vbOKOnly, "Required Data"
    txtAdviceNote.SetFocus
    Exit Sub
Else
    txtAdviceNote.Enabled = False
End If

If Len(Trim(txtBuyersOrderNo)) < 1 Then
    MsgBox "Cannot add from this order as the buyers order number is too short", vbOKOnly, "Required Data"
    Exit Sub
End If

rsCoffLine.MoveFirst
rsCoffLine.Move grdOrder.Row - 1

' 7/2/08 the MS/Access table tmp_sidettmp in tempTMB uses a numeric type to hold Line number
' this is only single precision (whereas in SQL it is double) so is limited to 32,676
If rsCoffLine!Line > 32600 Then
    MsgBox rsCoffLine!Orderno & " / " & rsCoffLine!Line, , "Cannot invoice a line number > 32600"
    Exit Sub
End If

grdOrder.Col = 2
qsql = "SELECT * FROM tmp_sop_revisions WHERE orderno='" + rsCoffLine!Orderno + "' AND line=" + Str(rsCoffLine!Line) + " AND rev='" + Trim(grdOrder.Text) + "'"

Set rsSopRevision = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

If rsSopRevision.EOF And rsSopRevision.BOF Then
    MsgBox "Cannot find current revision record!", vbOKOnly, "Missing Data"
    Exit Sub
Else
    If rsSopHeadeR!SPdisc > 0 Then
        If SPDiscPerc = 0 Then
            SPDiscPerc = rsSopHeadeR!SPdisc
        Else
            If SPDiscPerc <> rsSopHeadeR!SPdisc And rsSIDettmp.RecordCount > 0 Then
                MsgBox "Cannot add this line, as it has different SP discount to other lines already on the invoice", vbOKOnly, "Cannot add line"
                Exit Sub
            End If
        End If
    End If
    SPInvDet.Show vbModal
End If

' repopulate top grid

PopulateGrdInvoice

End Sub


Private Sub grdOrder_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub Label12_Click()
If Trim(cmbAddress) = "" Then Exit Sub
If Trim(cmbCoffs) = "" Then Exit Sub
If Not IsDate(txtSPTriggerDate) Then Exit Sub
Screen.MousePointer = 0
SPInvMainDA.Show vbModal

End Sub

Private Sub Label12_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 14
End Sub

Private Sub Label13_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub txtAdviceNote_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
If cmbSPTrigger.Visible = True Then
    cmbSPTrigger.SetFocus
Else
    txtSPTriggerDate.SetFocus
End If
End Sub

Private Sub txtCommentToAdd_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
If txtAdviceNote.Enabled Then
    txtAdviceNote.SetFocus
Else
    txtSPTriggerDate.SetFocus
End If
End Sub

Private Sub txtAdviceNote_LostFocus()
txtAdviceNote = UCase(txtAdviceNote)

' Look in siheadtmp for a header with this Advice Note number

    qsql = "SELECT * FROM dbo_siheadtmp WHERE advicenote='" + Trim(txtAdviceNote) + "' AND " & _
        "branch='" + gstrBranchNumber + "'"

    Set rsInvHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvHead.EOF And rsInvHead.BOF Then
        ' No matching advice note in siheadtmp so new Advice Note for this session being entered
        Exit Sub
    End If
    
' 26/11/2010 No longer possible to edit an invoice, it is delete or nothing
' code for editing is still in this module and should be deleted at some stage
    
' store the internal SP invoice number for this header
    
    gstrInternalSPInvoiceno = rsInvHead!TMInvoiceNo
    
' Before we allow it to be deleted we must check if the BP records have been posted thru to pidet
' in which case the SP invoice cant be deleted

' 26/11/2010 piDetTmp records are now created with SPInvNo set to to gstrInternalSPInvoiceno
' Not strictly part of these mods but SPInvMain prefaces the internal invoice number with an I so its obvious it is internal
' When BP Batch posting is run the piDetTmp record is copied to piDet with SPInvNo unchanged
' When SP Batch Posting is run piDet!SPinvNo and piDetTmp!SPInvNo are set to the real SP Invoice number
'   (although only the record will only be in 1 of them) but posting clears the SP invoice from siheadtmp anyway so this routine cant be entered

' if there is haulage an sidetpendhaul record is created with SPInvNo also set to gstrInternalSPInvoiceno`

    ' Has a supplier BP invoice or a haulier BP invoice been entered and batch posted ?
    
    Call getPiDetsBySPInvNo(gstrInternalSPInvoiceno)
    If OK Then
        MsgBox "The BP invoice has been batch posted (D)", , "You cant change this SP invoice"
        Call RestartForm(True)
        Exit Sub
    End If
    
    ' Has a BP Invoice or a haulage invoice has been entered and NOT batch posted
    
    Call getPiDetTmpsBySPInvNo(gstrInternalSPInvoiceno)
    If OK Then
        gstrInternalBPInvoiceno = rsPiDetTmps!IntInvNo
        GoTo delete_option
    End If
    
    ' cant find a supplier BP, it could be stock or just nothing yet entered
    ' just delete the SPs
    If MsgBox("Do you want to delete it ?", vbYesNo + vbDefaultButton2, "SP invoice is awaiting Batch Posting") = vbNo Then
        Call RestartForm(True)
        Exit Sub
    End If
    GoTo delete_SPs
    
delete_option:
    If MsgBox("Do you want to delete them ?", vbYesNo + vbDefaultButton2, "SP and BP invoices are awiting Batch Posting") = vbNo Then
        Call RestartForm(True)
        Exit Sub
    End If
    
' anything else is allowed as we can delete all the related SP and BP records

    
    GoTo delete_BPs
    
'*********************************************************************************************************

' 25/11/2010 all the following was part of the testing to get to the simple solution above
' it can all be deleted if we dont get any problems within a month

' 1 No BP invoice has been entered - Record is in sidetpend
' 2 BP invoice has been entered and is waiting to be Batch Posted - record is in pidettmp


' 1 Is the record still in sidetpend ?
    ' Should there be an sidetpend record ?
    
    Call getSiDetPends(gstrBranchNumber, gstrInternalSPInvoiceno)
    If OK Then
        If MsgBox("Do you want to delete the SP ?", vbYesNo + vbDefaultButton2, "No BP invoice has been posted") = vbNo Then Exit Sub
        GoTo delete_SPs
    End If
    
' record has gone from sidetpend so a BP has been entered or it is a stock invoice

' get the sidettmp records to get an order number

    Call getSiDetTmps(gstrBranchNumber, gstrInternalSPInvoiceno)
    If Not OK Then
        MsgBox "The SP invoice has no lines", , "Problem"
        Exit Sub
    End If

' Is the first order on the invoice from stock, because it wont have pidet* records
    Call getOrderHeader(rsSiDetTmps!Orderno)
    If Not OK Then
        MsgBox rsSiDetTmps!Orderno, , "Cant find order header"
        Exit Sub
    End If

    If Trim(rsSopHeadeR!Supplier) = "TAYLOR0001" Then
        ' stock sale invoice with no BPs to delete
        If MsgBox("Do you want to delete it ?", vbYesNo + vbDefaultButton2, "Stock invoice is awiting Batch Posting") = vbNo Then Exit Sub
        GoTo delete_SPs
    End If
    
' 2 Is the record still in the pidettmp file and has not itself been batch posted.
' each sidettmp line for a regular order should have a pidettmp line so see if one of them matches the first SP detail line
    Call getPiDetTmps(rsSiDetTmps!AdviceNote, rsSiDetTmps!Orderno, rsSiDetTmps!Line)
    If Not OK Then
    
        ' no pidettmp record exists so it must have been batch posted
        
        MsgBox "The BP invoice has been batch posted (D)", , "You cant change this SP invoice"
        Exit Sub
    End If
    
' the pidettmp line gives us the internal BP invoice no
    gstrInternalBPInvoiceno = rsPiDetTmps!IntInvNo

' now get the piheadtmp to see if frozen is set to indicate that there are Over or Undercharges

'Call getPiHeadTmp(gstrInternalBPInvoiceno)
'If Not OK Then
'    MsgBox "The BP invoice has been batch posted (H)", , "You cant change this SP invoice"
'    Exit Sub
'End If

' looks like the piheadtmp is there so now check if it is frozen
'If rsPiHeadTmp!frozen <> 0 Then
'    MsgBox "There are Undercharges or Overcharges", , "You cant change this SP invoice"
'    Exit Sub
'End If



' delete records from all BP and SP tables here, BP first in case anything goes wrong

delete_BPs:

    Call DeleteFromBPTables

delete_SPs:

    Call DeleteFromSPTables
    
    MsgBox "Deleted OK", , "SP Invoice and all related BPs"

    txtAdviceNote = gconstEmptyString

    btncancel_Click

Exit Sub

'-------------------------------------------------------------------------------------------------------
' Populate screen fields, work recordsets in tmp database and grids

' fields from siheadtmp

gstrInternalSPInvoiceno = Trim(rsInvHead!TMInvoiceNo)
txtAdviceNote = Trim(rsInvHead!AdviceNote)
txtInvoiceDate = Format(rsInvHead!TMInvoiceDate, gconstDDMMYYYY)
txtSPTriggerDate = rsInvHead!DeliveryDate
SPDiscPerc = rsInvHead!DiscPerc
txtCustomer = rsInvHead!customer

' create the tables in tmp database

TSQL = "INSERT INTO tmp_sidettmp SELECT * FROM dbo_sidettmp WHERE tminvoiceno='" + Trim(Str(rsInvHead!TMInvoiceNo)) + "' ORDER BY seqno"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "INSERT INTO tmp_sidetcmt SELECT * FROM dbo_sidetcmt WHERE tminvoiceno='" + Trim(Str(rsInvHead!TMInvoiceNo)) + "' ORDER BY seqno,commentno"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
SQL$ = "SELECT * FROM tmp_sidettmp ORDER BY seqno"
Set rsSIDettmp = dbTMP.OpenRecordset(SQL$, dbOpenSnapshot)
qsql = "SELECT * FROM tmp_sidetcmt ORDER BY seqno,commentno"
Set rsSiCmt = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

' delete the lines from dbo_sidettmp and dbo_siheadtmp here

' get some fields from the new detail lines

If Not rsSIDettmp.EOF Then
    rsSIDettmp.MoveLast
    SPSeqno = rsSIDettmp!seqno + 1
    rsSIDettmp.MoveFirst
    txtdealno = Mid(rsSIDettmp!Orderno, 3)
    txtOrderPrefix = Left(rsSIDettmp!Orderno, 2)
    txtSuppnmbr = rsSIDettmp!Supplier ' make sure this comes before txtDealno_LostFocus
    txtDealno_LostFocus
    GoodsSuppliedBy = rsSIDettmp!Supplier
    
    cmbAddress = Trim(rsInvHead!DelAddrCode)
Else
    SPSeqno = 0
End If

If Not rsSiCmt.EOF Then
    rsSiCmt.MoveLast
    rsSiCmt.MoveFirst
End If

txtAdviceNote.Enabled = False
SpScrMode = "E"

' populate top grid. This also recalculates the total goods at foot of screen

PopulateGrdInvoice

End Sub

Private Sub txtCommentTypeToAdd_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtAdviceNote.SetFocus
End Sub

Private Sub txtdealno_DblClick()

cmdOrderSearch_Click

End Sub

Private Sub txtDealno_GotFocus()

If SPReady = True Then
    txtdealno.Tag = txtdealno
    If Not IsDate(txtSPTriggerDate) Then
    MsgBox "Please enter the delivery date before continuing", vbOKOnly, "Required data 1"
    txtSPTriggerDate.SetFocus
    End If
    If DateDiff("d", txtInvoiceDate, txtSPTriggerDate) > 0 Then
    MsgBox "DELIVERY DATE ERRROR!" & Chr(10) & Chr(10) & "The delivery date cannot be later than the invoice date. Please check and try again.", vbExclamation, "Please note...."
    txtSPTriggerDate.SetFocus
    End If
End If

End Sub

Private Sub txtDealno_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)

If Not cr_or_tab Then Exit Sub

cmbCoffs.SetFocus

End Sub

Private Sub txtDealno_LostFocus()

Dim PREMATURE As Boolean
Dim DType As String
PREMATURE = False

' This event populates the available Call-Offs for this Order, in cmbCoffs

txtdealno = UCase(txtdealno)
If Trim(txtdealno) = "" Then
    ' clear call-offs combo
    cmbCoffs.Clear
    ' clear bottom grid
    clearordergrid
    Exit Sub
End If

' txtdealno.Tag holds last order processed

If txtdealno <> txtdealno.Tag Then
    
    txtSPCurr = ""
    txtBPCurr = ""
    txtBPCurrRate = 0
    txtHaulCurr = ""
    txtBuyersOrderNo = ""
    txtProdLine = ""
    txtBOEDays = ""
    txtTerms = ""
    txtCustname = ""
    txtSuppname = ""
    txtVATRate = 0
        
    ' clear bottom grid (again)
    clearordergrid
    
    ' get the order header
    
    Call getOrderHeader(txtOrderPrefix & txtdealno)
    
    If rsSopHeadeR.BOF And rsSopHeadeR.EOF Then
        MsgBox "The order number entered does not exist.", vbOKOnly, "Cannot find order"
        cmbCoffs.Clear
        clearordergrid
        PREMATURE = True
        GoTo Bad_deal
    End If
    
    ' remember at this stage we havent looked at Call-Offs yet so we only have the
    ' customer code from the order
    
    If Blacklisted(rsSopHeadeR!customer) Then
        MsgBox "Customer " & rsSopHeadeR!customer & " is blacklisted", , "Cannot process this order"
        GoTo Premature_Exit
    End If
                            
    Call getCustomer(rsSopHeadeR!customer)
    If OK Then
        txtCustname = rsCustomer!custname
        If rsCustomer!INACTIVE = 1 Then
            MsgBox "The customer on this deal is inactive!", vbOKOnly, "Cannot process"
            GoTo Premature_Exit
        End If
    Else
        MsgBox rsSopHeadeR!customer, , "Cannot find customer"
        GoTo Premature_Exit
    End If
    
    If UCase(Trim(rsSopHeadeR!customer)) = "STOCKA0047" Then
    Response = MsgBox("STOCK CUSTOMER WARNING!" & Chr(10) & Chr(10) & "This customer is a Taylor Maxwell Stock destination, are you sure it needs to be invoiced?", vbQuestion + vbYesNo, "Please note....")
    If Response = vbNo Then GoTo Premature_Exit
    End If
    
    If grdInvoice.Rows <= 0 Then
    txtCustnmbr = Trim(rsSopHeadeR!customer)
    End If
    
        'BINV299 - Disallow use of orders with no salesperson
        If IsNull(rsSopHeadeR!Salesperson1) And IsNull(rsSopHeadeR!Salesperson2) And IsNull(rsSopHeadeR!Salesperson3) Then
            MsgBox "Cannot use this order as it has no valid salespeople", vbOKOnly, "Order Problem"
            GoTo Bad_deal
        Else
            If Trim(rsSopHeadeR!Salesperson1) + Trim(rsSopHeadeR!Salesperson2) + Trim(rsSopHeadeR!Salesperson3) = "" Then
                MsgBox "Cannot use this order as it has no valid salespeople", vbOKOnly, "Order Problem"
                GoTo Bad_deal
            End If
        End If
        
        If Left(rsSopHeadeR!Salesperson1, 4) = "MISS" Then
            MsgBox "The Salesperson1 code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            GoTo Premature_Exit
        End If
        
        Dim wrkOrderNumber As String
        Dim wrkSalespersonCode As String
        Dim wrkSalesTerritory As String
        Select Case gstrBranchNumber
            Case "37"
                wrkOrderNumber = Trim(rsSopHeadeR!Orderno)
                wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
                wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
                If wrkSalesTerritory <> "17" And wrkSalesTerritory <> "52" And wrkSalesTerritory <> "36" Then
                MsgBox "SALES TERRITORY ERROR!" & Chr(10) & Chr(10) & "Salesperson 1 on this order must be from either Barnet (17) or Leatherhead (52) in order to allocate this to the correct nominal code.", vbExclamation, "Please note...."
                Exit Sub
                End If
            Case "42"
                wrkOrderNumber = Trim(rsSopHeadeR!Orderno)
                wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
                wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
                If wrkSalesTerritory <> "25" And wrkSalesTerritory <> "29" Then
                MsgBox "SALES TERRITORY ERROR!" & Chr(10) & Chr(10) & "Salesperson 1 on this order must be from either Edinburgh (29) or Glasgow (25) in order to allocate this to the correct nominal code.", vbExclamation, "Please note...."
                Exit Sub
                End If
            Case "44"
                wrkOrderNumber = Trim(rsSopHeadeR!Orderno)
                wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
                wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
                If wrkSalesTerritory <> "15" And wrkSalesTerritory <> "18" Then
                MsgBox "SALES TERRITORY ERROR!" & Chr(10) & Chr(10) & "Salesperson 1 on this order must be from either Leeds (15) or Manchester (18) in order to allocate this to the correct nominal code.", vbExclamation, "Please note...."
                Exit Sub
                End If
            Case "47"
                wrkOrderNumber = Trim(rsSopHeadeR!Orderno)
                wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
                wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
                If wrkSalesTerritory <> "21" And wrkSalesTerritory <> "22" Then
                MsgBox "SALES TERRITORY ERROR!" & Chr(10) & Chr(10) & "Salesperson 1 on this order must be from either Birmingham (22) or Nottingham (21) in order to allocate this to the correct nominal code.", vbExclamation, "Please note...."
                Exit Sub
                End If
            Case Else
                wrkSalesTerritory = gstrBranchNumber
        End Select
        DoEvents
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: SPInvMain.txtDealNo_LostFocus" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
        wrkSalesTerritory = Trim(gstrBranchNumber)
        End If
        
        If Left(rsSopHeadeR!Salesperson2, 4) = "MISS" Then
            MsgBox "The Salesperson2 code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            GoTo Premature_Exit
        End If
        
        If Left(rsSopHeadeR!Salesperson3, 4) = "MISS" Then
            MsgBox "The Salesperson3 code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            GoTo Premature_Exit
        End If
        
        If CheckSalesperson(rsSopHeadeR!Salesperson1, CInt(gstrBranchNumber)) = False Then
            MsgBox "The Salesperson1 code for this order is invalid, cannot invoice this order.", vbOKOnly, "Setup Problem"
            GoTo Bad_deal
        ElseIf OtherBranch = True Then
            If MsgBox("Salesperson1 on this order is not valid for " & gstrBranchName & " Branch." & vbCrLf & _
                "There is a matching code for Branch " & gstrSalsterr & vbCrLf & "Is this correct?", vbYesNo) = vbNo Then
                gstrSalsterr = ""
                OtherBranch = False
                GoTo Bad_deal
            End If
        End If
        
        'Test for 'MISSING' in codes, do not allow edit if there is one
        If Left(rsSopHeadeR!works, 7) = "MISSING" Then
            MsgBox "The works code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            GoTo Premature_Exit
        End If
        If Left(rsSopHeadeR!Haulier, 7) = "MISSING" Then
            MsgBox "The haulier code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            GoTo Premature_Exit
        End If
        If Left(rsSopHeadeR!customer, 7) = "MISSING" Then
            MsgBox "The customer code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            GoTo Premature_Exit
        End If
        If Left(rsSopHeadeR!Supplier, 7) = "MISSING" Then
            MsgBox "The supplier code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            GoTo Premature_Exit
        End If
    
    
                   
        Plot_Data_Reqd = IIf(rsSopHeadeR!PlotDataReqd = 0, False, True)
        txtBuyersOrderNo = Trim(rsSopHeadeR!buyers_order)
        txtSPCurr = Trim(rsSopHeadeR!spCurncyID)
        txtBPCurr = Trim(rsSopHeadeR!BPCurncyID)
        txtBPCurrRate = Trim(rsSopHeadeR!BPCurncyRate)
        txtHaulCurr = Trim(rsSopHeadeR!HaulCurnCyID)
        
        'Check Haulage Currency = SP currency
'        If txtBPCurr <> txtHaulCurr Then
'            MsgBox "Haulage Currency doesn't match BP Currency!", vbCritical, "CALL IT!"
'            btnsave.Enabled = False
'        End If
            
        If grdInvoice.Rows > 0 Then
            If rsSopHeadeR!customer <> txtCustnmbr And Not IsNull(txtCustnmbr) And Trim(txtCustnmbr) <> "" Then
                MsgBox "The order number you entered is for a different customer", vbOKOnly, "Cannot add from order"
                txtdealno = txtdealno.Tag
                txtdealno.Tag = ""
                txtDealno_LostFocus
                GoTo Premature_Exit
            End If
            
        End If
        
        ' foreign currency invoice ?

        '***********************************************************************
        ' Always override rate type setting on customer record with average
        gstrExRateType = gconstAVERAGE
        '***********************************************************************

        If Trim(txtSPCurr) <> gconstGBP Then
        'If Trim(txtSPCurr) <> gconstGBP Or Trim(txtBPCurr) <> gconstGBP Then
        
            ' find the exchange rate that applied on document date
            ' we never use the exchange rate from the order header because we dont hedge
            ' an SP forward
  
            Call getExchRate(txtSPCurr, gstrExRateType, CDate(txtInvoiceDate))
            If Not OK Then
                Call getExchRate(txtBPCurr, gstrExRateType, CDate(txtInvoiceDate))
                If Not OK Then
                    MsgBox "Cant find " & Trim(gstrExRateType) & " exchange rate for " & txtInvoiceDate, , "Cant set exchange rate variables"
                    Exit Sub
                End If
            End If
            gcurXCHGRATE = rsExchRate!xchgrate
            gdtmEXCHDATE = rsExchRate!exchdate
            gdtmTIME1 = rsExchRate!TIME1
            gstrEXGTBLID = rsExchRate!exgtblid
        End If
        
        ' get all addresses for this customer and populate cmbaddress
        
        Call getCustAddresses(rsSopHeadeR!customer)
        If OK Then
            rsCustAddr.MoveFirst
            Do While Not rsCustAddr.EOF
                cmbAddress.AddItem Trim(rsCustAddr!adrscode)
                rsCustAddr.MoveNext
            Loop
        Else
          MsgBox "No addresses on file in Dynamics for this customer", vbOKOnly, "Missing Data"
        End If
        
        ' populate txtvatcode with customer vat code as fallback
        
        Call getCustomer(txtCustnmbr) ' populates rscustomer
        If Not OK Then
            MsgBox "Cant find customer " & txtCustnmbr
            GoTo Bad_deal
        End If
        
        ' this line is repeated below for real site address
        txtVATCode = amendSPVATCode(rsCustomer!taxschid, CDate(txtSPTriggerDate))
        
        If Trim(rsSopHeadeR!DelAddrCode) = "" Or IsNull(rsSopHeadeR!DelAddrCode) Or Trim(rsSopHeadeR!DelAddrCode) = gconstFROMHEADER Then
            
            ' address is FROMHEADER so we dont have a RM00102 record
                        
            cmbAddress.AddItem gconstFROMHEADER
            cmbAddress = gconstFROMHEADER
                       
            
        Else
            
            ' delivery address is a real site address
            
            cmbAddress = rsSopHeadeR!DelAddrCode
                       
            Call getCustAddress(rsSopHeadeR!customer, rsSopHeadeR!DelAddrCode) ' populates rsCustAddr
            If Not OK Then
                MsgBox "Cant find customer address " & rsSopHeadeR!DelAddrCode, , "Customer " & rsSopHeadeR!customer
                GoTo Bad_deal
            End If
            txtVATCode = amendSPVATCode(Trim(rsCustAddr!taxschid), CDate(txtSPTriggerDate))
                   
        End If
        txtVATRate = getVatRate(txtVATCode)
        txtInvoiceDate.Enabled = False
        txtSPTriggerDate.Enabled = False
        
        ' 7/11/99 add test settlement discount has values already set up in Dynamics
        ' or else Invoice Posting blows up mid batch
        If Not IsNull(rsSopHeadeR!SPdisc) And rsSopHeadeR!SPdisc > 0 Then
        Select Case rsSopHeadeR!SPdisc
            Case 0
            Case 0.25
            Case 0.5
            Case 0.75
            Case 1
            Case 1.25
            Case 1.5
            Case 1.75
            Case 2
            Case 2.25
            Case 2.5
            Case 2.75
            Case 3
            Case 3.25
            Case 3.5
            Case 3.75
            Case 4
            Case 4.25
            Case 4.5
            Case 4.75
            Case 5
            Case 5.25
            Case 5.5
            Case 5.75
            Case 6
            Case 6.25
            Case 6.5
            Case 6.75
            Case 7
            Case 7.25
            Case 7.5
            Case 7.75
            Case 8
            Case 8.25
            Case 8.5
            Case 8.75
            Case 9
            Case 9.25
            Case 9.5
            Case 9.75
            Case 10
            Case 15 'Added for Midlands, approved by Martin Rudge and Mark Sawyer.
            Case Else
            MsgBox "Settlement discount " + Trim(Str(rsSopHeadeR!SPdisc)) + "% is not allowed", vbOKOnly, "Cannot produce an invoice for this order"
            GoTo Premature_Exit
        End Select
        End If
                    
        Select Case Trim(gstrCompanyID)
        Case "TMB"
                    
        'BINV294
        ' All orders on a TMB invoice must be from same supplier
        If Trim(txtSuppnmbr) + Trim(txtCustnmbr) <> "" Then
            If Not (rsSIDettmp.EOF And rsSIDettmp.BOF) Then
                If Trim(rsSopHeadeR!Supplier) <> Trim(txtSuppnmbr) Then
                    MsgBox "This deal is for a different supplier", vbOKOnly, "Cannot use deal"
                    GoTo Bad_deal
                End If
                If Trim(rsSopHeadeR!customer) <> Trim(txtCustnmbr) Then
                    MsgBox "This deal is for a different customer", vbOKOnly, "Cannot use deal"
                    GoTo Bad_deal
                End If
            End If
        End If
        
        Case Else
        ' v8.1.2 TMD SP invoices may include a mix of bricks collected from works and sites
        End Select
                      
        txtSuppnmbr = rsSopHeadeR!Supplier
        
        'txtTerms = IIf(IsNull(rssopheader!CustTermsInWords), "", rssopheader!CustTermsInWords)
        txtsettdisc = IIf(IsNull(rsSopHeadeR!SPdisc), 0, Format(rsSopHeadeR!SPdisc, "####0.00"))
        
             
        ' Display all open Call-Offs for this order
                
        cmbCoffs.Clear
        
        ' get distinct call-off numbers for open call-off lines on this order
        ' there is an index by order
                
        qsql = "SELECT DISTINCT COFF_NO, Branch FROM dbo_coff_line "
        qsql = qsql & " WHERE ORDERNO ='" & Trim(txtOrderPrefix) & Trim(txtdealno) & "'"
        qsql = qsql & " AND complete = 0"
        Set rsCoffHeaders = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsCoffHeaders.BOF And rsCoffHeaders.EOF Then
            MsgBox "All call offs for this order are complete", vbOKOnly, "No Call Offs"
            GoTo Premature_Exit
        End If
        
        With rsCoffHeaders
        .MoveLast
        .MoveFirst
        
        ' get this Call-Off header into rsCoffHeader
        
        Do While Not .EOF
        
            Call get_coffHeader(CInt(gstrBranchNumber), !coff_no) ' into rscoffHeader
            If Not OK Then
                MsgBox "Cant find TM Call-Off Header " & !coff_no, , "Cant continue"
                Exit Sub
            End If
             
            ' ignore headers that are complete
            If rsCoffHeader!Complete Then GoTo nextCoffNumber
    
            ' 29/2/2008 id_tm_cancel is empty on all coffheader records
            'If Len(Trim(rsCoffHeader!id_tm_cancel)) = 0 Then GoTo nextCoffNumber
        
            
            'If gstrBranchNumber = "42" Then
                If IsYard(rsSopHeadeR!Supplier, Trim(rsSopHeadeR!works)) Then
                
                    ' Call Off is not closed and this is a yard delivery
                    ' This shouldnt happen as the invoice should have been imported thru EDI and the
                    ' Call-Off should be closed
                    
                    ' If Call-Off has been accidentally printed for manual input then next test
                    ' will not display it as the /* at the end of the order/calloff string will
                    ' make it fail.
                    
                    ' To force the Call-Off to display, just comment out the next line
                    If Not IsDelivered(UCase(Left(rsSopHeadeR!works, 1)), Trim(txtOrderPrefix) & Trim(txtdealno), !coff_no) Then GoTo nextCoffNumber
                End If
            'End If

            ' set coffno to be displayed
            gstrWork = Trim(Format(!coff_no, "@@@@@@@@@@"))
            
            ' if custcoff_no not empty then display it instead
            If Not IsNull(rsCoffHeader!custcoff_no) Then
                If Trim(rsCoffHeader!custcoff_no) <> "" Then
                    gstrWork = Trim(Format(rsCoffHeader!custcoff_no, "@@@@@@@@@@"))
                End If
            End If
            
            ' now suffix the date to the call-off number being displayed
            Select Case Trim(rsCoffHeader!xdate_tm_rev)
            Case Is = "C"
                DType = " Week Commencing "
            Case Is = "B"
                DType = " By "
            Case Is = "U"
                DType = " Urgently, after "
            Case "D", "A", "P"
                DType = " Delivery on "
            Case Else
                DType = " MISSING "
            End Select
            gstrWork = gstrWork + DType + Format(rsCoffHeader!date_tm_rev, gconstDDMMYYYY)
            
            cmbCoffs.AddItem (gstrWork)
            
            ' store the real TM CallOff number in cmbcoffs.itemdata
            ' this has been tested up to 99999999
            cmbCoffs.ItemData(cmbCoffs.NewIndex) = rsCoffHeader!coff_no
            
            
nextCoffNumber:
            rsCoffHeaders.MoveNext
        Loop
        
        End With ' rsCoffHeaders
End If

'16/3/99 DS check for pro formas. if any found display for review/deletion
If PFShown = False Then
    PFShown = True
    qsql = "SELECT tminvoiceno FROM dbo_pfsihead WHERE customer='" + Trim(txtCustnmbr) + "' AND " & _
        "branch='" + gstrBranchNumber + "'"
    Set rsanythere = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsanythere.EOF And rsanythere.BOF Then
        'None found, do nowt
    Else
        'Found some
        MsgBox "Pro forma invoices exist for this customer. These will now be displayed", vbOKOnly, "Pro Formas exist"
        PFCustCode = Trim(txtCustnmbr)
        SPPFReview.Show vbModal
        
        TSQL = "DELETE FROM tmp_sop_revisions"
        dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        TSQL = "DELETE FROM tmp_sidettmp"
        dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        TSQL = "DELETE FROM tmp_sidetcmt"
        dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
    End If
End If
If PREMATURE = True Then GoTo Premature_Exit
Exit Sub

Premature_Exit:
txtdealno.SetFocus
txtdealno.SelStart = 0
txtdealno.SelLength = 999
Exit Sub

Bad_deal:
txtdealno = ""
txtdealno.SetFocus

End Sub



Sub clearordergrid()
If grdOrder.Rows > 0 Then
    grdOrder.FixedRows = 0
End If
grdOrder.Rows = 0
grdOrder.Cols = 0

End Sub

Private Sub txtInvoiceDate_KeyPress(KeyAscii As Integer)
KeyAscii = 0
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

' invoice date checking by add 2/6/99
If IsDate(txtSPTriggerDate) Then
  If IsDate(txtInvoiceDate) Then
    If DateDiff("m", txtSPTriggerDate, txtInvoiceDate) > 0 Then
      MsgBox "Invoice date is in a later month than Delivery Date", vbwarning
      txtdealno.SetFocus
    End If
  Else
    MsgBox "Not a valid date", vbwarning, "Invoice Date"
  End If
Else
  MsgBox "Not a valid date", vbwarning, "Trigger Date"
End If
txtdealno.SetFocus
End Sub

Private Sub txtProdLine_Change()
'populateordergrid
End Sub

Sub RefreshTempTables()

' read all records from the temp tables into
' rsSIDettmp
' rsSiCmt

SQL$ = "SELECT * FROM tmp_sidettmp ORDER BY seqno"
Set rsSIDettmp = dbTMP.OpenRecordset(SQL$, dbOpenSnapshot)

qsql = "SELECT * FROM tmp_sidetcmt ORDER BY seqno,commentno"
Set rsSiCmt = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

'recalc invoice totals
Dim x As Long

'SP TOTAL BOX
txtInvGoods = 0#
For x = 1 To grdInvoice.Rows - 1
    grdInvoice.Row = x
    grdInvoice.Col = 10
    If grdInvoice.Text <> "" Then
        txtInvGoods = txtInvGoods + Val(grdInvoice.Text)
    End If
Next x
txtInvGoods = Format(txtInvGoods, "#######0.00")
DoEvents

'BP TOTAL BOX
txtTheoBP = 0#
For x = 1 To grdInvoice.Rows - 1
    grdInvoice.Row = x
    grdInvoice.Col = 12
    If grdInvoice.Text <> "" Then
        txtTheoBP = txtTheoBP + Val(grdInvoice.Text)
    End If
Next x
txtTheoBP = Format(txtTheoBP, "#######0.00")
DoEvents

If SpFrozen = True Then
    grdOrder.Enabled = False
    grdInvoice.Enabled = False
    btnAddComment.Enabled = False
    Command1.Enabled = False
    btnDelall.Enabled = False
Else
    grdOrder.Enabled = True
    grdInvoice.Enabled = True
    btnAddComment.Enabled = True
    Command1.Enabled = True
    btnDelall.Enabled = True
End If
 
End Sub

Sub RestartForm(boolSetFocusToAdviceNote As Boolean)

SPIsModified = False

' make an empty recordset ??
qsql = "SELECT * FROM tmp_sidettmp WHERE branch='ZZRN' ORDER BY seqno"
Set rsSIDettmp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

grdOrder.Rows = 2
grdOrder.FixedRows = 1
grdOrder.Rows = 1
grdOrder.AllowUserResizing = flexResizeColumns
grdOrder.SelectionMode = flexSelectionByRow
grdOrder.Cols = 20
grdOrder.ColWidth(0) = 0 'suffix
grdOrder.ColWidth(1) = 0 'line
grdOrder.ColWidth(2) = 0 'rev
grdOrder.ColWidth(3) = 0 'works
grdOrder.ColWidth(4) = 0 'worksname
grdOrder.ColWidth(5) = 700 'qty
grdOrder.ColWidth(6) = 0 'product
grdOrder.ColWidth(7) = 2400 'description
grdOrder.ColWidth(8) = 600 'd or e
grdOrder.ColWidth(9) = 0 'goods
grdOrder.ColWidth(10) = 0 'crane
grdOrder.ColWidth(11) = 0 'banding
grdOrder.ColWidth(12) = 850 'per
grdOrder.ColWidth(13) = 850 'bp discount
grdOrder.ColWidth(14) = 850 'haulage
grdOrder.ColWidth(15) = 600 'per
grdOrder.ColWidth(16) = 1200 'nett bp
grdOrder.ColWidth(17) = 850 'unit sp
grdOrder.ColWidth(18) = 600 'per
grdOrder.ColWidth(19) = 900 'sp discount
grdOrder.Row = 0
grdOrder.Col = 0
grdOrder.Text = "Suffix"
grdOrder.Col = 1
grdOrder.Text = "Line"
grdOrder.Col = 2
grdOrder.Text = "Rev"
grdOrder.Col = 3
grdOrder.Text = "Works"
grdOrder.Col = 4
grdOrder.Text = "Worksname"
grdOrder.Col = 5
grdOrder.Text = "Qty"
grdOrder.Col = 6
grdOrder.Text = "Product"
grdOrder.Col = 7
grdOrder.Text = "Description"
grdOrder.Col = 8
grdOrder.Text = "D or E"
grdOrder.Col = 9
grdOrder.Text = "Goods"
grdOrder.Col = 10
grdOrder.Text = "Crane"
grdOrder.Col = 11
grdOrder.Text = "Banding"
grdOrder.Col = 12
grdOrder.Text = "Per"
grdOrder.Col = 13
grdOrder.Text = "BP Discount"
grdOrder.Col = 14
grdOrder.Text = "Haulage"
grdOrder.Col = 15
grdOrder.Text = "Per"
grdOrder.Col = 16
grdOrder.Text = "Nett BP"
grdOrder.Col = 17
grdOrder.Text = "Unit SP"
grdOrder.Col = 18
grdOrder.Text = "Per"
grdOrder.Col = 19
grdOrder.Text = "SP Discount%"

PFShown = False
GoodsSuppliedBy = ""
DiscAmt = 0
SPDiscPerc = 0
SPSeqno = 0
SPCRComments = ""
txtInvGoods = 0#
txtInvGoods = Format(txtInvGoods, "##,###,##0.00")
txtTheoBP = 0#
txtTheoBP = Format(txtTheoBP, "##,###,##0.00")
txtvoltot = 0#
txtvoltot = Format(txtvoltot, "##,###,##0.00")
btnNotes.Enabled = False
SOP_Note = ""
CO_Note1 = ""
CO_Note2 = ""
CO_Note3 = ""
txtBuyersOrderNo = ""
txtSPCurr = ""
txtBPCurr = ""
txtBPCurrRate = 0
txtAdviceNote = ""
txtdealno = ""
cmbSPTrigger.ListIndex = -1
txtSPTriggerDate = ""
txtInvoiceDate = ""
txtCustnmbr = ""
txtSuppnmbr = ""
txtCustname = ""
txtSuppname = ""
txtBOEDays = 0
txtTerms = ""
txtsettdisc = 0
txtProdLine = ""
txtCommentToAdd = ""
cmbAddress.Clear

cmbCoffs.Clear


'Flush out temp files
FlushTmpFiles

grdInvoice.Clear
grdInvoice.Rows = 0

txtInvoiceDate = Format(Now(), gconstDDMMYYYY)
txtAdviceNote.Enabled = True
txtInvoiceDate.Enabled = True
txtSPTriggerDate.Enabled = True

SpScrMode = "A"
SpFrozen = False
cmbSPTrigger.ListIndex = 0

If SpFrozen = True Then
    grdOrder.Enabled = False
    grdInvoice.Enabled = False
    btnAddComment.Enabled = False
Else
    grdOrder.Enabled = True
    grdInvoice.Enabled = True
    btnAddComment.Enabled = True
End If

' Set dealno prefix in screen field
txtOrderPrefix = gstrBranchLetters

' get the next temporary SP invoice number
Call getSysNos("TMPSPIV")
Call incrementSysNos("TMPSPIV")
' 26/11/2010 - Preface with "I" too to distinguish internal invoice numbers from real invoices
gstrInternalSPInvoiceno = "I" & Trim(gstrBranchNumber) & Trim(rsSysNos!numval)

TSQL = "DELETE FROM tmp_sop_revisions"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

TSQL = "DELETE FROM tmp_sidettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

TSQL = "DELETE FROM tmp_sidetcmt"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

btnsave.Enabled = True
If boolSetFocusToAdviceNote = True Then
    'txtAdviceNote = "TRUE1"
    txtAdviceNote.SetFocus
    DoEvents
End If
End Sub

Private Sub txtSPTriggerDate_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

'txtInvoiceDate.SetFocus 'Invoice date locked so skipping to Order no box
txtdealno.SetFocus

End Sub

Sub PopulateGrdInvoice()

' clears and repopulates the top grid

grdInvoice.Clear
grdInvoice.Rows = 1
grdInvoice.Row = 0
grdInvoice.Cols = 13 '12
grdInvoice.FixedCols = 0
grdInvoice.AllowUserResizing = flexResizeColumns
grdInvoice.SelectionMode = flexSelectionByRow
grdInvoice.ColWidth(0) = 800
grdInvoice.ColWidth(1) = 800
grdInvoice.ColWidth(2) = 500
grdInvoice.ColWidth(3) = 500
grdInvoice.ColWidth(4) = 600
grdInvoice.ColWidth(5) = 2500
grdInvoice.ColWidth(6) = 500
grdInvoice.ColWidth(7) = 800
grdInvoice.ColWidth(8) = 1000
grdInvoice.ColWidth(9) = 700
grdInvoice.ColWidth(10) = 1000
grdInvoice.ColWidth(11) = 800
grdInvoice.ColWidth(12) = 1000

qsql = "SELECT * FROM tmp_sidettmp WHERE branch='" + gstrBranchNumber + "' ORDER BY seqno"
Set rsSIDettmp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
qsql = "SELECT * FROM tmp_sidetcmt  ORDER BY seqno,commentno"
Set rsSiCmt = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

If rsSIDettmp.BOF And rsSIDettmp.EOF Then
    If rsSiCmt.BOF And rsSiCmt.EOF Then
        grdInvoice.Clear
        grdInvoice.Rows = 0
        grdInvoice.Cols = 0
        Exit Sub
    End If
End If
        
If Not (rsSIDettmp.EOF And rsSIDettmp.BOF) Then
    rsSIDettmp.MoveLast
    rsSIDettmp.MoveFirst
End If
        
If Not (rsSiCmt.BOF And rsSiCmt.EOF) Then
    rsSiCmt.MoveLast
    rsSiCmt.MoveFirst
    grdInvoice.Rows = rsSIDettmp.RecordCount + rsSiCmt.RecordCount + 1
    grdInvoice.FixedRows = 1
    grdInvoice.Row = 0
    If rsSiCmt!seqno = 0 Then
        'These are comments for before the product lines
        Do While rsSiCmt!seqno = 0
            grdInvoice.Row = grdInvoice.Row + 1
            grdInvoice.Col = 4
            grdInvoice.CellAlignment = 0
            grdInvoice.Text = Trim(Str(rsSiCmt!commentno))
            grdInvoice.Col = 5
            grdInvoice.CellAlignment = 0
            grdInvoice.Text = Trim(rsSiCmt!commenttext)
            grdInvoice.Col = 6
            grdInvoice.CellAlignment = 0
            grdInvoice.Text = "C"
            rsSiCmt.MoveNext
            If rsSiCmt.EOF Then Exit Do
        Loop
    End If
Else
    grdInvoice.Rows = rsSIDettmp.RecordCount + 1
    grdInvoice.FixedRows = 1
    grdInvoice.Row = 0
End If

grdInvoice.Tag = grdInvoice.Row
grdInvoice.Row = 0
grdInvoice.Col = 0
grdInvoice.Text = "Order"
grdInvoice.Col = 1
grdInvoice.Text = "Call Off"
grdInvoice.Col = 2
grdInvoice.Text = "Suffix"
grdInvoice.Col = 3
grdInvoice.Text = "Line"
grdInvoice.Col = 4
grdInvoice.Text = "Product"
grdInvoice.Col = 5
grdInvoice.Text = "Description"
grdInvoice.Col = 6
grdInvoice.Text = "D or E"
grdInvoice.Col = 7
grdInvoice.Text = "Qty Delivered"
grdInvoice.Col = 8
grdInvoice.Text = "Unit SP (" & getCurrencySymbol(SPInvMain.txtSPCurr) & ")"
grdInvoice.Col = 9
grdInvoice.Text = "Per"
grdInvoice.Col = 10
grdInvoice.Text = "Line SP (" & getCurrencySymbol(SPInvMain.txtSPCurr) & ")"
grdInvoice.Col = 11
grdInvoice.Text = "Discount%"
grdInvoice.Col = 12
grdInvoice.Text = "Line BP (" & getCurrencySymbol(SPInvMain.txtSPCurr) & ")"
grdInvoice.Row = grdInvoice.Tag

Do While Not rsSIDettmp.EOF
    
    grdInvoice.Row = grdInvoice.Row + 1
    grdInvoice.Col = 0
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsSIDettmp!Orderno)
    grdInvoice.Col = 1
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(Str(rsSIDettmp!coff_no))
    grdInvoice.Col = 2
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsSIDettmp!COFF_Suffix)
    grdInvoice.Col = 3
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsSIDettmp!Line)
    grdInvoice.Col = 4
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = IIf(IsNull(rsSIDettmp!prodcode), "", Trim(rsSIDettmp!prodcode))
    grdInvoice.Col = 5
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsSIDettmp!Desc1)
    grdInvoice.Col = 6
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsSIDettmp!DorE)
    grdInvoice.Col = 7
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Format(rsSIDettmp!qty, "########0.000")
    grdInvoice.Col = 8
    grdInvoice.CellAlignment = 6
    Select Case SPInvMain.txtSPCurr
    Case "GBP"
        grdInvoice.Text = Format(rsSIDettmp!SPGBP, "########0.00##")
    Case "EUR"
        grdInvoice.Text = Format(rsSIDettmp!SPEUR, "########0.00##")
    Case Else
        MsgBox "CALL IT! New Curr"
    End Select
    grdInvoice.Col = 9
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsSIDettmp!Per)
    grdInvoice.Col = 10
    grdInvoice.CellAlignment = 6
    Select Case SPInvMain.txtSPCurr
    Case "GBP"
        grdInvoice.Text = Format(rsSIDettmp!SPLineValGBP, "#########0.00")
    Case "EUR"
        grdInvoice.Text = Format(rsSIDettmp!SPLineValEUR, "#########0.00")
    End Select
    grdInvoice.Col = 11
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Format(rsSIDettmp!SPdisc, "########0.00")
    grdInvoice.Col = 12
    grdInvoice.CellAlignment = 6
    Select Case SPInvMain.txtBPCurr
        Case "GBP"
            grdInvoice.Text = Format(rsSIDettmp!BPTheoLineValGBP, "#########0.00")
        Case "EUR"
            grdInvoice.Text = Format(rsSIDettmp!BPTheoLineValGBP, "#########0.00")
    End Select
    
    
    'Now, check to see if there are any comment lines for this invoice line
    If Not (rsSiCmt.BOF And rsSiCmt.EOF) Then
        rsSiCmt.MoveFirst
        rsSiCmt.FindFirst "seqno=" + Trim(Str(rsSIDettmp!seqno))
        If rsSiCmt.NoMatch = False Then
            'There were some comments, so add them to the grid now
            Do While rsSiCmt!seqno = rsSIDettmp!seqno
                grdInvoice.Row = grdInvoice.Row + 1
                grdInvoice.Col = 4
                grdInvoice.CellAlignment = 0
                grdInvoice.Text = Trim(Str(rsSiCmt!commentno))
                grdInvoice.Col = 5
                grdInvoice.CellAlignment = 0
                grdInvoice.Text = Trim(rsSiCmt!commenttext)
                grdInvoice.Col = 6
                grdInvoice.CellAlignment = 0
                grdInvoice.Text = "C"
                rsSiCmt.MoveNext
                If rsSiCmt.EOF Then Exit Do
            Loop
        End If
    End If
    
    rsSIDettmp.MoveNext
Loop

RecalcGoodsTot

End Sub

Sub RecalcGoodsTot()

'recalc invoice totals
Dim x As Long

'SP TOTAL BOX
txtInvGoods = 0#
For x = 1 To grdInvoice.Rows - 1
    grdInvoice.Row = x
    grdInvoice.Col = 10
    If grdInvoice.Text <> "" Then
        txtInvGoods = CCur(Format(txtInvGoods, "#########0.00")) + CCur(Format(grdInvoice.Text, "#########0.00"))
    End If
Next x
txtInvGoods = Format(txtInvGoods, "#######0.00")
DoEvents

'BP TOTAL BOX
txtTheoBP = 0#
For x = 1 To grdInvoice.Rows - 1
    grdInvoice.Row = x
    grdInvoice.Col = 12
    If grdInvoice.Text <> "" Then
        txtTheoBP = CCur(Format(txtTheoBP, "#########0.00")) + CCur(Format(grdInvoice.Text, "#########0.00"))
    End If
Next x
txtTheoBP = Format(txtTheoBP, "#######0.00")
DoEvents

End Sub

Private Sub txtSPTriggerDate_LostFocus()

If Not IsDate(txtSPTriggerDate) Then Exit Sub

txtInvoiceDate = setInvoiceDate(CDate(txtSPTriggerDate))

End Sub


