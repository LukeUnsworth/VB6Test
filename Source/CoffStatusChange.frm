VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form CoffStatusChange 
   Caption         =   "Open Call Offs"
   ClientHeight    =   6675
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8730
   Icon            =   "CoffStatusChange.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6675
   ScaleWidth      =   8730
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Close"
      Height          =   615
      Left            =   7680
      TabIndex        =   10
      Top             =   6000
      Width           =   975
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Save Changes"
      Height          =   615
      Left            =   6600
      TabIndex        =   9
      Top             =   6000
      Width           =   975
   End
   Begin VB.TextBox txtCoffNo 
      Height          =   285
      Left            =   420
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   6180
      Visible         =   0   'False
      Width           =   1155
   End
   Begin MSFlexGridLib.MSFlexGrid grdCoff 
      Height          =   5115
      Left            =   60
      TabIndex        =   7
      Top             =   780
      Width           =   8595
      _ExtentX        =   15161
      _ExtentY        =   9022
      _Version        =   393216
   End
   Begin VB.ComboBox cmbCoffs 
      Height          =   315
      Left            =   3540
      TabIndex        =   1
      TabStop         =   0   'False
      Text            =   "cmbCoffs"
      Top             =   60
      Width           =   3495
   End
   Begin VB.TextBox txtCustname 
      Enabled         =   0   'False
      Height          =   285
      Left            =   780
      TabIndex        =   5
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   420
      Width           =   6255
   End
   Begin VB.TextBox txtDealNo 
      Height          =   285
      Left            =   1260
      TabIndex        =   0
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   60
      Width           =   1455
   End
   Begin VB.TextBox txtOrderPrefix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   780
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   60
      Width           =   495
   End
   Begin VB.Label Label7 
      Caption         =   "Call-Offs"
      Height          =   255
      Left            =   2820
      TabIndex        =   6
      Top             =   60
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Customer"
      Height          =   255
      Left            =   0
      TabIndex        =   4
      Top             =   420
      Width           =   735
   End
   Begin VB.Label Label5 
      Caption         =   "Order"
      Height          =   255
      Left            =   0
      TabIndex        =   3
      Top             =   60
      Width           =   495
   End
End
Attribute VB_Name = "CoffStatusChange"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAdd_Click()
Dim RecordsChanged As Integer
btnAdd.Enabled = False
RecordsChanged = 0
grdCoff.Row = 0
Do While grdCoff.Row < grdCoff.Rows - 1
    grdCoff.Row = grdCoff.Row + 1
    grdCoff.Col = 8
    If grdCoff.Text = 1 Then
        'Open the coff line
        rsCoffLine.MoveFirst
        rsCoffLine.Move grdCoff.Row - 1
        TSQL = "UPDATE dbo_coff_line SET complete=0 WHERE coff_no=" + Str(rsCoffLine!coff_no) + " AND " & _
            "coff_suffix=" + Str(rsCoffLine!COFF_Suffix) + " AND branch='" + gstrBranchNumber + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        RecordsChanged = RecordsChanged + 1
        TSQL = "UPDATE dbo_coff_header SET complete=0 WHERE coff_no=" + Str(rsCoffLine!coff_no) + " AND " & _
            "branch='" + gstrBranchNumber + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    Else
        grdCoff.Col = 7
        rsCoffLine.MoveFirst
        rsCoffLine.Move grdCoff.Row - 1
        If Trim(grdCoff.Text) = "Yes" Then
            TSQL = "UPDATE dbo_coff_line SET complete=0 WHERE coff_no=" + Str(rsCoffLine!coff_no) + " AND " & _
            "coff_suffix=" + Str(rsCoffLine!COFF_Suffix) + " AND branch='" + gstrBranchNumber + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            RecordsChanged = RecordsChanged + 1
            TSQL = "UPDATE dbo_coff_header SET complete=0 WHERE coff_no=" + Str(rsCoffLine!coff_no) + " AND " & _
                "branch='" + gstrBranchNumber + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
    End If
Loop

RestartForm

End Sub

Private Sub btncancel_Click()
Unload CoffStatusChange
End Sub

Private Sub cmbCoffs_Click()
ClearCoffGrid
txtCoffNo = Trim(Left(cmbCoffs, 10))
If txtCoffNo = "" Then Exit Sub
'QSQL = "SELECT dbo_coff_line.coff_no,dbo_coff_line.coff_suffix,dbo_coff_line.line," & _
'    "qty_current,qty_invoiced,description1,analysiscode,complete FROM dbo_coff_line,dbo_sop_lines " & _
'    "WHERE dbo_sop_lines.orderno='" & Trim(txtOrderPrefix) + Trim(txtDealNo) + "' AND " & _
'    "dbo_coff_line.orderno=dbo_sop_lines.orderno AND dbo_coff_line.coff_no=" + (txtCoffNo)
qsql = "SELECT first_invoice,coff_no, coff_suffix,dbo_coff_line.line,qty_current,qty_invoiced,description1,analysiscode,complete"
qsql = qsql & " FROM dbo_Coff_line INNER JOIN dbo_sop_lines on dbo_coff_line.orderno=dbo_sop_lines.orderno"
qsql = qsql & " AND dbo_coff_line.line=dbo_sop_lines.line"
qsql = qsql & " WHERE dbo_coff_line.orderno = '" & Trim(txtOrderPrefix) + Trim(txtdealno) & "'"
qsql = qsql & " AND dbo_coff_line.coff_no=" & txtCoffNo
qsql = qsql & " AND dbo_sop_lines.comment_no=0"
'MsgBox QSQL
Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffLine.BOF And rsCoffLine.EOF Then
    MsgBox "There are no call off lines for that call off", vbOKOnly, "No Call off lines"
    Exit Sub
End If
rsCoffLine.MoveLast
rsCoffLine.MoveFirst
grdCoff.AllowUserResizing = flexResizeColumns
grdCoff.Cols = 9
grdCoff.Rows = rsCoffLine.RecordCount + 1
grdCoff.FixedCols = 0
grdCoff.FixedRows = 1
grdCoff.Row = 0
grdCoff.Col = 0
grdCoff.Text = "Call Off"
grdCoff.ColWidth(0) = 600
grdCoff.Col = 0
grdCoff.ColWidth(1) = 600
grdCoff.Text = "Suffix"
grdCoff.Col = 2
grdCoff.ColWidth(2) = 600
grdCoff.Text = "Line"
grdCoff.Col = 3
grdCoff.ColWidth(3) = 1100
grdCoff.Text = "Qty Promised"
grdCoff.Col = 4
grdCoff.ColWidth(4) = 1100
grdCoff.Text = "Invoice #"
grdCoff.Col = 5
grdCoff.ColWidth(5) = 1000
grdCoff.Text = "Qty Invoiced"
grdCoff.Col = 6
grdCoff.ColWidth(6) = 2000
grdCoff.Text = "Description"
grdCoff.Col = 7
grdCoff.ColWidth(7) = 600
grdCoff.Text = "Open?"
grdCoff.ColWidth(8) = 0

Do While Not rsCoffLine.EOF
    grdCoff.Row = grdCoff.Row + 1
    grdCoff.Col = 0
    grdCoff.CellAlignment = 0
    grdCoff.Text = rsCoffLine!coff_no
    grdCoff.Col = 1
    grdCoff.CellAlignment = 0
    grdCoff.Text = rsCoffLine!COFF_Suffix
    grdCoff.Col = 2
    grdCoff.CellAlignment = 0
    grdCoff.Text = rsCoffLine!Line
    grdCoff.Col = 3
    grdCoff.CellAlignment = 6
    grdCoff.Text = Format(IIf(IsNull(rsCoffLine!qty_current), 0, rsCoffLine!qty_current), "########0.00")
    grdCoff.Col = 4
    grdCoff.CellAlignment = 0
    grdCoff.Text = Trim(IIf(IsNull(rsCoffLine!first_invoice), "", rsCoffLine!first_invoice))
    grdCoff.Col = 5
    grdCoff.CellAlignment = 6
    grdCoff.Text = Format(IIf(IsNull(rsCoffLine!qty_invoiced), 0, rsCoffLine!qty_invoiced), "########0.00")
    grdCoff.Col = 6
    grdCoff.CellAlignment = 0
    grdCoff.Text = rsCoffLine!description1
    grdCoff.Col = 7
    grdCoff.CellAlignment = 0
    grdCoff.Text = IIf(rsCoffLine!Complete = 0, "Yes", "No")
    grdCoff.Col = 8
    grdCoff.Text = 0
    rsCoffLine.MoveNext
Loop

End Sub

Private Sub Form_Load()
RestartForm
End Sub


Sub RestartForm()
txtdealno = ""
cmbCoffs.Text = ""
txtCustname = ""
btnAdd.Enabled = True

txtOrderPrefix = gstrBranchLetters
'qsql = "SELECT tmbranchletters FROM dbo_branchNEW WHERE branchcd='" + gstrBranchNumber + "'"
'Set rsb = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'If Not (rsb.BOF And rsb.EOF) Then
'txtOrderPrefix = Trim(rsb!tmbranchletters)
'Else
'    txtOrderPrefix = ""
'End If

ClearCoffGrid
End Sub


Private Sub grdCoff_DblClick()
grdCoff.Col = 7
If Trim(grdCoff.Text) = "No" Then
    grdCoff.Text = "Yes"
    grdCoff.Col = 8
    grdCoff.Text = 1
Else
    grdCoff.Col = 8
    If grdCoff.Text = 1 Then
        grdCoff.Text = 0
        grdCoff.Col = 7
        grdCoff.Text = "No"
    Else
        MsgBox "Cannot close a line with this routine", vbOKOnly, "Invalid operation"
    End If
End If
End Sub

Private Sub txtDealno_LostFocus()
qsql = "SELECT * FROM dbo_sop_header WHERE " & _
        "orderno='" & Trim(txtOrderPrefix) + Trim(txtdealno) & _
        "' AND branch='" + gstrBranchNumber + "'"
Set rsOrdHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsOrdHead.EOF And rsOrdHead.BOF Then
    MsgBox "Cannot find that order", vbOKOnly, "Order nopt found"
    Exit Sub
End If

Call getCustomer(rsOrdHead!customer)
If OK Then
    txtCustname = rsCustomer!custname
Else
    txtCustname = ""
End If

ClearCoffGrid
cmbCoffs.Clear
' 4/6/99 add date_tm_prom changed to date_tm_rev in next 15 lines
qsql = "SELECT DISTINCT dbo_coff_header.coff_no,dbo_coff_header.date_tm_rev,dbo_coff_header.xdate_tm_rev FROM dbo_coff_header,dbo_coff_line WHERE " & _
        "dbo_coff_line.coff_no=dbo_coff_header.coff_no AND " & _
        "dbo_coff_line.orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
        "dbo_coff_header.branch='" + gstrBranchNumber + "'"
Set rscoffs = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rscoffs.EOF And rscoffs.BOF Then
    MsgBox "There are no call offs for this order", vbOKOnly, "No Call Offs"
    Exit Sub
End If
rscoffs.MoveLast
rscoffs.MoveFirst
Do While Not rscoffs.EOF
    gstrWork = Format(rscoffs!coff_no, "@@@@@@@@@@") + " " + Format(rscoffs!date_tm_rev, gconstDDMMYYYY) + " " + Trim(rscoffs!xdate_tm_rev)
    cmbCoffs.AddItem (gstrWork)
    rscoffs.MoveNext
Loop

End Sub
Sub ClearCoffGrid()
If grdCoff.Rows > 0 Then
    grdCoff.FixedRows = 0
End If
grdCoff.Rows = 0
grdCoff.Cols = 0
End Sub
