VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmProFormaReport 
   Caption         =   "Pro Forma Invoice Report"
   ClientHeight    =   9540
   ClientLeft      =   225
   ClientTop       =   825
   ClientWidth     =   14880
   Icon            =   "frmProFormaReport.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9540
   ScaleWidth      =   14880
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboStatus 
      Height          =   315
      Left            =   1545
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   1455
      Width           =   1455
   End
   Begin MSComCtl2.DTPicker dtpFrom 
      Height          =   315
      Left            =   1545
      TabIndex        =   5
      Top             =   585
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      _Version        =   393216
      Format          =   142213121
      CurrentDate     =   43943
   End
   Begin VB.ComboBox cboCustomer 
      Height          =   315
      Left            =   1545
      TabIndex        =   3
      Text            =   "Combo1"
      Top             =   150
      Width           =   5000
   End
   Begin VB.CheckBox chkPaid 
      Caption         =   "(paid pro forma invoices will show in red)"
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   1545
      TabIndex        =   1
      Top             =   1050
      Width           =   3510
   End
   Begin MSFlexGridLib.MSFlexGrid Grid1 
      Height          =   7515
      Left            =   120
      TabIndex        =   0
      Top             =   1920
      Width           =   14655
      _ExtentX        =   25850
      _ExtentY        =   13256
      _Version        =   393216
      Rows            =   1
      Cols            =   7
      FixedCols       =   0
      SelectionMode   =   1
   End
   Begin MSComCtl2.DTPicker dtpTo 
      Height          =   315
      Left            =   3390
      TabIndex        =   6
      Top             =   585
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      _Version        =   393216
      Format          =   142475265
      CurrentDate     =   43943
   End
   Begin VB.Label Label6 
      Caption         =   "Status:"
      Height          =   360
      Left            =   135
      TabIndex        =   9
      Top             =   1500
      Width           =   2700
   End
   Begin VB.Label Label5 
      Caption         =   "Show Only Paid:"
      Height          =   360
      Left            =   150
      TabIndex        =   8
      Top             =   1065
      Width           =   2700
   End
   Begin VB.Label Label4 
      Caption         =   "-"
      Height          =   330
      Left            =   3180
      TabIndex        =   7
      Top             =   630
      Width           =   765
   End
   Begin VB.Label Label3 
      Caption         =   "Invoice Date:"
      Height          =   315
      Left            =   150
      TabIndex        =   4
      Top             =   630
      Width           =   1200
   End
   Begin VB.Label Label2 
      Caption         =   "Customer:"
      Height          =   345
      Left            =   150
      TabIndex        =   2
      Top             =   195
      Width           =   3525
   End
   Begin VB.Menu mnuRefresh 
      Caption         =   "Refresh"
   End
   Begin VB.Menu mnuExit 
      Caption         =   "Exit"
   End
   Begin VB.Menu mnuOptions 
      Caption         =   "Options"
      Visible         =   0   'False
      Begin VB.Menu mnuPaid 
         Caption         =   "Paid"
      End
      Begin VB.Menu mnuCompleted 
         Caption         =   "Completed"
      End
      Begin VB.Menu mnuPrint 
         Caption         =   "Print"
      End
   End
End
Attribute VB_Name = "frmProFormaReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public rsProFormaADO As adodb.Recordset

Private Sub Display_Grid()

Screen.MousePointer = 11
DoEvents

Grid1.Clear

Grid1.ScrollBars = flexScrollBarBoth
'Grid1.ScrollBars = flexScrollBarVertical
DoEvents

Grid1.Rows = 1
Grid1.Cols = 9
DoEvents

'Titles
Grid1.Row = 0
Grid1.Col = 0
Grid1.ColWidth(0) = 1250
Grid1.ColAlignment(0) = 1
Grid1 = "PF Number"
Grid1.Col = 1
Grid1.ColWidth(1) = 1250
Grid1.ColAlignment(1) = 1
Grid1 = "PF Date"
Grid1.Col = 2
Grid1.ColWidth(2) = 1500
Grid1.ColAlignment(2) = 1
Grid1 = "Advice Note"
Grid1.Col = 3
Grid1.ColWidth(3) = 1500
Grid1.ColAlignment(3) = 1
Grid1 = "Customer No"
Grid1.Col = 4
Grid1.ColWidth(4) = 3000
Grid1.ColAlignment(4) = 1
Grid1 = "Customer Name"
Grid1.Col = 5
Grid1.ColWidth(5) = 1500
Grid1.ColAlignment(5) = 1
Grid1 = "Gross PF Amount"
Grid1.Col = 6
Grid1.ColWidth(6) = 1500 '0
Grid1 = "Paid"
Grid1.Col = 7
Grid1.ColWidth(7) = 1500 '0
Grid1 = "Status"
Grid1.Col = 8
Grid1.ColWidth(8) = 0
Grid1 = "Sort"

Set rsProFormaADO = New adodb.Recordset
'Set rsProFormaADO.ActiveConnection = gstrTMBInvConnection
rsProFormaADO.CursorLocation = adUseClient
SQL = "SELECT * FROM pfsihead"
SQL = SQL & " WHERE TMInvoiceDate >= '" & Format(dtpFrom.value, "MM/DD/YYYY") & "'"
SQL = SQL & " AND TMInvoiceDate <= '" & Format(dtpTo.value, "MM/DD/YYYY") & "'"
If cboCustomer <> "All Customers" Then
SQL = SQL & " AND Customer = '" & Right(cboCustomer, 10) & "'"
End If
If chkPaid.value <> 0 Then
SQL = SQL & " AND Paid <> 0"
End If
If cboStatus = "Open" Then
SQL = SQL & " AND Completed = 0"
Else
    If cboStatus = "Closed" Then
    SQL = SQL & " AND Completed <> 0"
    End If
End If
SQL = SQL & " ORDER BY Customer ASC, TMInvoiceNo ASC"
rsProFormaADO.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If rsProFormaADO.BOF And rsProFormaADO.EOF Then GoTo FinishItOffNicely

Do Until rsProFormaADO.EOF
    Grid1.Rows = Grid1.Rows + 1
    If Grid1.Rows > 2 Then Grid1.Row = Grid1.Row + 1
    Grid1.Col = 0
    Grid1 = Trim(rsProFormaADO!TMInvoiceNo)
    Grid1.Col = 1
    Grid1 = Format(rsProFormaADO!TMInvoiceDate, "DD/MM/YYYY")
    Grid1.Col = 2
    Grid1 = Trim(rsProFormaADO!AdviceNote)
    Grid1.Col = 3
    Grid1 = Trim(rsProFormaADO!customer)
    Call getCustomer(Trim(rsProFormaADO!customer))
    Grid1.Col = 4
    If OK Then Grid1 = Trim(llun(rsCustomer!custname))
    Grid1.Col = 5
    Grid1 = Format(rsProFormaADO!GrossValue, "£#,###0.00")
    Grid1.Col = 6
    If rsProFormaADO!Paid = True Then
    Grid1 = "Yes"
    Else
        Grid1 = "No"
    End If
    Grid1.Col = 7
    If rsProFormaADO!Completed = 0 Then
    Grid1 = "Open"
    Else
        Grid1 = "Closed"
    End If
    Grid1.Col = 8
    Grid1 = Format(rsProFormaADO!TMInvoiceDate, "YYYYMMDD")
    
    If rsProFormaADO!Paid Then
        For i = 0 To Grid1.Cols - 1
            Grid1.Col = i
            Grid1.CellForeColor = vbRed
        Next i
    End If
    
NextRecord:
rsProFormaADO.MoveNext
Loop

'Grid1.Col = 7
'Grid1.Sort = 4
'DoEvents

FinishItOffNicely:

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!", vbInformation, "Please note...."

End Sub

Private Sub chkPaid_Click()

'If chkPaid.value = 0 Then
'Label1.Visible = False
'Else
'    Label1.Visible = True
'End If
'DoEvents

End Sub

Private Sub cmdRun_Click()



End Sub


Private Sub Form_Load()

Dim rsPfCustomer As adodb.Recordset

Set rsPfCustomer = New adodb.Recordset
rsPfCustomer.CursorLocation = adUseClient
SQL = "SELECT DISTINCT pfsihead.Customer, RM00101.CUSTNAME FROM pfsihead"
SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00101) AS RM00101 ON pfsihead.Customer = RM00101.CUSTNMBR"
SQL = SQL & " ORDER BY RM00101.CUSTNAME ASC, pfsihead.Customer ASC"
rsPfCustomer.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboCustomer.Clear
cboCustomer.AddItem "All Customers"
DoEvents

Do While Not rsPfCustomer.EOF
    cboCustomer.AddItem Trim(rsPfCustomer!custname) & " - " & Trim(rsPfCustomer!customer)
    rsPfCustomer.MoveNext
    DoEvents
Loop
cboCustomer.ListIndex = 0
DoEvents

dtpFrom.value = Format(DateAdd("m", -6, Now), "DD/MM/YYYY")
dtpTo.value = Format(Now, "DD/MM/YYYY")
DoEvents

chkPaid.value = 0
DoEvents

cboStatus.Clear
cboStatus.AddItem "All"
cboStatus.AddItem "Open"
cboStatus.AddItem "Closed"
cboStatus.ListIndex = 1
DoEvents

End Sub

Private Sub Grid1_Click()

'Grid1.Col = 6
'If Trim(Grid1) = True Then
'mnuPaid.Checked = True
'Else
'    mnuPaid.Checked = False
'End If
'
'frmProFormaReport.PopupMenu mnuOptions

End Sub

Private Sub Grid1_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

Dim WhichRow As Long

If Button = 2 Then
WhichRow = Grid1.MouseRow
Grid1.Row = WhichRow
Grid1.Col = 0
Grid1.ColSel = Grid1.Cols - 1
DoEvents

If Grid1.TextMatrix(Grid1.Row, 6) = "Yes" Then
mnuPaid.Checked = True
Else
    mnuPaid.Checked = False
End If

If Grid1.TextMatrix(Grid1.Row, 7) = "Closed" Then
mnuCompleted.Checked = True
Else
    mnuCompleted.Checked = False
End If

frmProFormaReport.PopupMenu mnuOptions
End If

End Sub

Private Sub Grid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)

Dim WhichRow As Long

If Button = 2 Then
WhichRow = Grid1.MouseRow

If Grid1.TextMatrix(Grid1.Row, 6) = True Then
mnuPaid.Checked = True
mnuPaid.Visible = False
Else
    mnuPaid.Checked = False
    mnuPaid.Visible = True
End If

frmProFormaReport.PopupMenu mnuOptions
End If

End Sub

Private Sub mnuCompleted_Click()

Dim rsPFUpdate As adodb.Recordset

Set rsPFUpdate = New adodb.Recordset
rsPFUpdate.CursorLocation = adUseClient
SQL = "SELECT * FROM pfsihead"
SQL = SQL & " WHERE TMInvoiceNo = '" & Grid1.TextMatrix(Grid1.Row, 0) & "'"
SQL = SQL & " ORDER BY TMInvoiceNo"
rsPFUpdate.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsPFUpdate!Completed = 0 Then
rsPFUpdate!Completed = 1
rsPFUpdate.Update
Grid1.TextMatrix(Grid1.Row, 7) = "Closed"
Else
    rsPFUpdate!Completed = 0
    rsPFUpdate.Update
    Grid1.TextMatrix(Grid1.Row, 7) = "Open"
End If
DoEvents

'Call Display_Grid

End Sub

Private Sub mnuExit_Click()

Unload Me

End Sub

Private Sub mnuPaid_Click()

Dim rsPFUpdate As adodb.Recordset

Set rsPFUpdate = New adodb.Recordset
rsPFUpdate.CursorLocation = adUseClient
SQL = "SELECT * FROM pfsihead"
SQL = SQL & " WHERE TMInvoiceNo = '" & Grid1.TextMatrix(Grid1.Row, 0) & "'"
SQL = SQL & " ORDER BY TMInvoiceNo"
rsPFUpdate.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsPFUpdate!Paid = 0 Then
rsPFUpdate!Paid = 1
rsPFUpdate.Update
Grid1.TextMatrix(Grid1.Row, 6) = "Yes"
For i = 0 To Grid1.Cols - 1
    Grid1.Col = i
    Grid1.CellForeColor = vbRed
Next i
Else
    rsPFUpdate!Paid = 0
    rsPFUpdate.Update
    Grid1.TextMatrix(Grid1.Row, 6) = "No"
    For i = 0 To Grid1.Cols - 1
        Grid1.Col = i
        Grid1.CellForeColor = vbBlack
    Next i
End If
DoEvents

'Call Display_Grid

End Sub

Private Sub mnuPrint_Click()

Dim rsInvPh As adodb.Recordset

Screen.MousePointer = 11
DoEvents

' can only print copies thru here
is_CopyInvoice = True

ProForma = True

Printer.TrackDefault = True
menu.CmDialog1.ShowPrinter
  
Printer.Copies = menu.CmDialog1.Copies
Screen.MousePointer = 1
DoEvents

' Populate rsInvPh with selected invoice
qsql = "SELECT * FROM dbo_pfsihead WHERE TMInvoiceNo='" + Grid1.TextMatrix(Grid1.Row, 0) + "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSiHead.EOF Or rsSiHead.BOF Then
MsgBox "INVOICE ERROR!" & Chr(10) & Chr(10) & "Cannot find pro forma invoice " & Grid1.TextMatrix(Grid1.Row, 0) & ".", vbExclamation, "Please note...."
GoTo FinishItOffNicely
End If

PFInvoicePrint (Trim(rsSiHead!TMInvoiceNo))
DoEvents

FinishItOffNicely:

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub mnuRefresh_Click()

Call Display_Grid

End Sub
