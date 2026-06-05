VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Undercharge 
   Caption         =   "Create Undercharge"
   ClientHeight    =   4740
   ClientLeft      =   450
   ClientTop       =   645
   ClientWidth     =   11925
   Icon            =   "Undercharge.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4740
   ScaleWidth      =   11925
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboSuppHaul 
      Height          =   315
      ItemData        =   "Undercharge.frx":0442
      Left            =   8160
      List            =   "Undercharge.frx":044C
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   135
      Visible         =   0   'False
      Width           =   1740
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   315
      Left            =   10440
      TabIndex        =   5
      Top             =   4275
      Width           =   1335
   End
   Begin VB.CommandButton cmdPost 
      Caption         =   "Post"
      Enabled         =   0   'False
      Height          =   315
      Left            =   3660
      TabIndex        =   4
      Top             =   4275
      Width           =   1335
   End
   Begin VB.TextBox txtUndercharge 
      Height          =   315
      Left            =   2160
      TabIndex        =   3
      Top             =   4275
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid Grid1 
      Height          =   3570
      Left            =   120
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   585
      Width           =   11685
      _ExtentX        =   20611
      _ExtentY        =   6297
      _Version        =   393216
      Cols            =   8
      FixedCols       =   0
      BackColorFixed  =   12648447
      ScrollTrack     =   -1  'True
      SelectionMode   =   1
   End
   Begin VB.ComboBox cboAdviceNote 
      Height          =   315
      Left            =   4335
      Sorted          =   -1  'True
      TabIndex        =   1
      Top             =   135
      Width           =   1905
   End
   Begin VB.ComboBox cboOrderNo 
      Height          =   315
      Left            =   960
      Sorted          =   -1  'True
      TabIndex        =   0
      Top             =   135
      Width           =   1740
   End
   Begin VB.Label lblSuppHaul 
      Caption         =   "Supplier/Haulier:"
      Height          =   240
      Left            =   6795
      TabIndex        =   10
      Top             =   195
      Visible         =   0   'False
      Width           =   1485
   End
   Begin VB.Label lblUndercharge 
      Caption         =   "Undercharge Value (Net)"
      Height          =   240
      Left            =   150
      TabIndex        =   9
      Top             =   4335
      Width           =   2670
   End
   Begin VB.Label lblAdviceNote 
      Caption         =   "Advice Note:"
      Height          =   240
      Left            =   3225
      TabIndex        =   7
      Top             =   195
      Width           =   1485
   End
   Begin VB.Label lblOrderNo 
      Caption         =   "Order No:"
      Height          =   270
      Left            =   120
      TabIndex        =   6
      Top             =   195
      Width           =   1290
   End
End
Attribute VB_Name = "Undercharge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub Grid1Clear()

Screen.MousePointer = 11
DoEvents

Grid1.Clear
Call FillHeaders
Grid1.Rows = 2

Screen.MousePointer = 1
DoEvents

End Sub

Public Sub FillHeaders()

With Grid1
.Row = 0

.Col = 0
.ColWidth(.Col) = 2000
.ColAlignment(.Col) = 0
.Text = "DynDocNo"

.Col = 1
.ColWidth(.Col) = 750
.ColAlignment(.Col) = 0
.Text = "Line"

.Col = 2
.ColWidth(.Col) = 1000
.ColAlignment(.Col) = 0
.Text = "Coff_No"

.Col = 3
.ColWidth(.Col) = 1500
.ColAlignment(.Col) = 0
.Text = "CustomerCodeAmended"

.Col = 4
.ColWidth(.Col) = 1500
.ColAlignment(.Col) = 0
.Text = "SupplierCodeAmended"

.Col = 5
.ColWidth(.Col) = 3000
.ColAlignment(.Col) = 0
.Text = "Desc1"

.Col = 6
.ColWidth(.Col) = 1000
.ColAlignment(.Col) = 0
.Text = "Qty"

.Col = 7
.ColWidth(.Col) = 1500
.ColAlignment(.Col) = 0
.Text = "SupplierInvoiceNo"
End With

End Sub

Public Sub FillLines(DynDocNo, Line, coff_no, CustomerCodeAmended, SupplierCodeAmended, Desc1, qty, SupplierInvoiceNo)
On Error GoTo CheckError

With Grid1

.Row = .Row + 1

.Col = 0
.Text = Trim(DynDocNo)

.Col = 1
.Text = Trim(Line)

.Col = 2
.Text = Trim(coff_no)

.Col = 3
.Text = Trim(CustomerCodeAmended)

.Col = 4
.Text = Trim(SupplierCodeAmended)

.Col = 5
.Text = Trim(Desc1)

.Col = 6
.Text = Format(qty, "#,###0")

.Col = 7
.Text = Trim(SupplierInvoiceNo)
End With

Exit Sub

CheckError:
If Err = 30009 Then
Grid1.Rows = Grid1.Rows + 1
Resume
Else
    MsgBox Err & " - " & Err.Description
End If

End Sub

Public Sub GetUCNumber()

Dim rsUCNumber As Recordset

sql = "SELECT NumVal FROM dbo_sysnos"
sql = sql & " WHERE NumCode = 'BPUC'"
Set rsUCNumber = dbCM.OpenRecordset(sql, dbOpenDynaset)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks

If rsUCNumber.EOF And rsUCNumber.BOF Then
MsgBox "Could not find the undercharge number in the 'BPUC' table, Please call IT with this error message.", vbInformation, "Please note...."
Exit Sub
Else
    rsUCNumber.MoveLast
    rsUCNumber.MoveFirst
    If rsUCNumber.RecordCount <> 1 Then
    MsgBox "There has been a critical error, please call IT with this error message.", vbInformation, "Please note...."
    Exit Sub
    Else
        StoreUCNo = rsUCNumber!numval
        rsUCNumber.Edit
        rsUCNumber!numval = StoreUCNo + 1
        rsUCNumber.Update
        DBEngine.Idle dbRefreshCache
        DBEngine.Idle dbFreeLocks
    End If
End If

DoEvents

End Sub

Private Sub cboAdviceNote_Click()

Dim rsOrderLines As Recordset

Screen.MousePointer = 11
DoEvents

Call Grid1Clear

sql = "SELECT DynDocNo, Line, Coff_No, CustomerCodeAmended, SupplierCodeAmended, Desc1, Qty, SupplierInvoiceNo FROM dbo_trnlogbp"
sql = sql & " WHERE OrderNo = '" & cboOrderNo & "'"
sql = sql & " AND AdviceNote = '" & cboAdviceNote & "'"
sql = sql & " ORDER BY Line"
Set rsOrderLines = dbCM.OpenRecordset(sql, dbOpenDynaset)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks

If rsOrderLines.EOF And rsOrderLines.BOF Then
Screen.MousePointer = 1
DoEvents
MsgBox "No BP invoice lines could be found for that order and/or advive note number, please try again.", vbInformation, "Please note...."
cboAdviceNote.SetFocus
Exit Sub
End If

loop1:
If rsOrderLines.EOF Then GoTo Loop1End
Call FillLines(rsOrderLines!DynDocNo, rsOrderLines!Line, rsOrderLines!coff_no, rsOrderLines!CustomerCodeAmended, rsOrderLines!SupplierCodeAmended, rsOrderLines!Desc1, rsOrderLines!qty, rsOrderLines!SupplierInvoiceNo)
rsOrderLines.MoveNext
GoTo loop1
Loop1End:

Set rsOrderLines = Nothing

If cboSuppHaul.Visible = True Then cboSuppHaul.SetFocus

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub cboAdviceNote_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cboAdviceNote_Click

End Sub

Private Sub cboOrderNo_Click()

Dim rsAdviceNotes As Recordset

Screen.MousePointer = 11
DoEvents

cboAdviceNote.Clear
Call Grid1Clear

sql = "SELECT DISTINCT AdviceNote FROM dbo_trnlogbp"
sql = sql & " WHERE OrderNo = '" & cboOrderNo & "'"
sql = sql & " GROUP BY AdviceNote"
Set rsAdviceNotes = dbCM.OpenRecordset(sql, dbOpenDynaset)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks

If rsAdviceNotes.EOF And rsAdviceNotes.BOF Then
Screen.MousePointer = 1
DoEvents
MsgBox "No BP invoices could be found for that order number, please try another number.", vbInformation, "Please note...."
cboOrderNo.SetFocus
Exit Sub
End If

loop1:
If rsAdviceNotes.EOF Then GoTo Loop1End
cboAdviceNote.AddItem Trim(rsAdviceNotes!AdviceNote)
rsAdviceNotes.MoveNext
GoTo loop1
Loop1End:

Set rsAdviceNotes = Nothing

sql = "SELECT Haulier FROM dbo_sop_header"
sql = sql & " WHERE OrderNo = '" & cboOrderNo & "'"
sql = sql & " ORDER BY OrderNo"
Set rsSuppHaul = dbCM.OpenRecordset(sql, dbOpenSnapshot)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks
If Trim(UCase(rsSuppHaul!Haulier)) = "COLLECTED" Or Trim(UCase(rsSuppHaul!Haulier)) = "WORKS" Then
lblSuppHaul.Visible = False
cboSuppHaul.Visible = False
Else
    lblSuppHaul.Visible = True
    cboSuppHaul.Visible = True
End If

Screen.MousePointer = 1
DoEvents

cboAdviceNote.SetFocus

End Sub

Private Sub cboOrderNo_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cboOrderNo_Click

End Sub

Private Sub cboSuppHaul_Click()

Grid1.SetFocus

End Sub

Private Sub cmdClose_Click()

Screen.MousePointer = 11
DoEvents

Unload Me

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub cmdPost_Click()

Dim rsCopyFrom As Recordset
Dim rsCopyTo As Recordset
Dim rsSuppHaul As Recordset
Dim SuppHaul As String
Dim TempSuppInvNo As String

Screen.MousePointer = 11
DoEvents

If Not IsNumeric(txtUndercharge) Then
Screen.MousePointer = 1
DoEvents
MsgBox "Please enter a numerical value in the 'Undercharge Value (Net):' box to continue.", vbInformation, "Please note...."
Else
    cmdPost.Enabled = False
    sql = "SELECT Branch, IntInvNo, SupplierCodeAmended, SupplierInvoiceNo, AdviceNote, OrderNo, Line, Rev, Coff_No, Coff_Suffix, Seqno, CreatdDt FROM dbo_trnlogbp"
    sql = sql & " WHERE OrderNo = '" & StoreOrder & "'"
    sql = sql & " AND Line = " & StoreLine
    sql = sql & " AND AdviceNote = '" & StoreAdvice & "'"
    sql = sql & " ORDER BY Line"
    Set rsCopyFrom = dbCM.OpenRecordset(sql, dbOpenDynaset)
    DBEngine.Idle dbRefreshCache
    DBEngine.Idle dbFreeLocks
    'If rsCopyFrom.EOF And rsCopyFrom.BOF Then
    'Screen.MousePointer = 1
    'DoEvents
    'MsgBox "NO RECORDS"
    'Else
    '    rsCopyFrom.MoveLast
    '    rsCopyFrom.MoveFirst
    '    If rsCopyFrom.RecordCount <> 1 Then
    '    Screen.MousePointer = 1
    '    DoEvents
    '    MsgBox rsCopyFrom.RecordCount & " RECORDS"
    '    End If
    'End If
End If

'NOT SURE THIS HAS ANY IMPACT ON UNDERCHARGES! REMOVED 06/01/2006 BY SEJ.
'Call getPMMstrCNTRLNUM(rsCopyFrom!SupplierInvoiceNo)
'If OK Then
'MsgBox "Suppliers invoice " & Trim(rsCopyFrom!SupplierInvoiceNo) & " already exists", vbExclamation, "Please note...."
'TempSuppInvNo = Left(Trim(rsCopyFrom!SupplierInvoiceNo), Len(Trim(rsCopyFrom!SupplierInvoiceNo)) - 3) & "-UC"
'Else
'    TempSuppInvNo = Trim(rsCopyFrom!SupplierInvoiceNo)
'End If

Call getPMMstrDOCNUMBR(rsCopyFrom!IntInvNo)
If OK Then
    'Document reference exists but this is OK if the suppliers are different
    'Document reference is order/advice i.e. EX205625/13404 and duplicates must be expected when there is an external haulier
    If Trim(rsKeyMaster!vendorid) = Trim(rsPiHead!Supplier) Then
    MsgBox "DynDocNo " & Trim(rsCopyFrom!IntInvNo) & " already exists for " & Trim(rsPiHead!Supplier), , "DynDocNo duplicate - Posting Halted but other branches can continue"
    Exit Sub
    End If
End If

Call GetUCNumber

If cboSuppHaul.ListIndex = 0 Then
SuppHaul = Trim(rsCopyFrom!SupplierCodeAmended)
Else
    sql = "SELECT Haulier FROM dbo_sop_header"
    sql = sql & " WHERE OrderNo = '" & StoreOrder & "'"
    sql = sql & " ORDER BY OrderNo"
    Set rsSuppHaul = dbCM.OpenRecordset(sql, dbOpenSnapshot)
    DBEngine.Idle dbRefreshCache
    DBEngine.Idle dbFreeLocks
    SuppHaul = Trim(rsSuppHaul!Haulier)
End If

sql = "SELECT * FROM dbo_bpucpend"
Set rsCopyTo = dbCM.OpenRecordset(sql, dbOpenDynaset)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks

rsCopyTo.AddNew
rsCopyTo!UCNo = "UC" & StoreUCNo
rsCopyTo!branch = Trim(rsCopyFrom!branch)
rsCopyTo!IntInvNo = Trim(rsCopyFrom!IntInvNo)
rsCopyTo!Supplier = SuppHaul 'Trim(rsCopyFrom!SupplierCodeAmended)
rsCopyTo!SupplrInvNo = Trim(rsCopyFrom!SupplierInvoiceNo)
rsCopyTo!AdviceNote = Trim(rsCopyFrom!AdviceNote)
rsCopyTo!Orderno = Trim(rsCopyFrom!Orderno)
rsCopyTo!Line = Trim(rsCopyFrom!Line)
rsCopyTo!Rev = Trim(rsCopyFrom!Rev)
rsCopyTo!coff_no = Trim(rsCopyFrom!coff_no)
rsCopyTo!Coff_suffix = (rsCopyFrom!Coff_suffix)
rsCopyTo!seqno = Trim(rsCopyFrom!seqno)
rsCopyTo!UCDate = Trim(rsCopyFrom!CreatdDt)
rsCopyTo!UcAmt = Format(txtUndercharge, "#,###0.00")
rsCopyTo!CreatdDt = rsCopyFrom!CreatdDt
rsCopyTo!CreatdBy = DBUser
rsCopyTo!modifdt = Format(Now, "DD/MM/YYYY hh:mm:ss")
rsCopyTo!modifby = DBUser
rsCopyTo.Update
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks
DoEvents

Set rsCopyFrom = Nothing
Set rsCopyTo = Nothing

Call Grid1Clear
txtUndercharge.Text = ""
cboOrderNo.Text = ""
cboAdviceNote.Text = ""
cboOrderNo.SetFocus

Screen.MousePointer = 1
DoEvents

MsgBox "You have successfully created an undercharge." & Chr(10) & Chr(10) & "Your undercharge number is UC" & StoreUCNo & ".", vbInformation, "Please note...."

End Sub

Private Sub Form_Activate()

cboSuppHaul.ListIndex = 0

End Sub

Private Sub Form_Load()

Dim rsOrderNumbers As Recordset

If Trim(gstrBranchNumber) = "" Then BranchSelect.Show vbModal

Call Grid1Clear

Screen.MousePointer = 11
DoEvents

Call FillHeaders

sql = "SELECT DISTINCT OrderNo FROM dbo_trnlogbp"
sql = sql & " WHERE Branch = '" & gstrBranchNumber & "'"
sql = sql & " GROUP BY OrderNo"
Set rsOrderNumbers = dbCM.OpenRecordset(sql, dbOpenDynaset)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks

If rsOrderNumbers.EOF And rsOrderNumbers.BOF Then
Screen.MousePointer = 1
DoEvents
MsgBox "No BP invoices could be found, please try another branch.", vbInformation, "Please note...."
Exit Sub
End If

loop1:
If rsOrderNumbers.EOF Then GoTo Loop1End
cboOrderNo.AddItem Trim(rsOrderNumbers!Orderno)
rsOrderNumbers.MoveNext
GoTo loop1
Loop1End:

Set rsOrderNumbers = Nothing

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub Grid1_Click()

Screen.MousePointer = 11
DoEvents

StoreRow = Grid1.MouseRow
StoreCol = Grid1.MouseCol

StoreOrder = cboOrderNo
Grid1.Row = StoreRow
Grid1.Col = 1
StoreLine = Grid1.Text
StoreAdvice = cboAdviceNote

Grid1.Row = StoreRow
Grid1.Col = 0
Grid1.ColSel = 7

txtUndercharge.SetFocus

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub txtUndercharge_Change()

If IsNumeric(txtUndercharge) And Len(StoreOrder) <> 0 And Len(StoreLine) <> 0 And Len(StoreAdvice) <> 0 Then
cmdPost.Enabled = True
Else
    cmdPost.Enabled = False
End If

End Sub

Private Sub txtUndercharge_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cmdPost.SetFocus

End Sub
