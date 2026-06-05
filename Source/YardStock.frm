VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmYardStock 
   Caption         =   "Yard Stock"
   ClientHeight    =   7350
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12540
   Icon            =   "YardStock.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7350
   ScaleWidth      =   12540
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   315
      Left            =   11220
      TabIndex        =   9
      Top             =   150
      Width           =   1155
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print"
      Height          =   315
      Left            =   9930
      TabIndex        =   5
      Top             =   150
      Width           =   1155
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   315
      Left            =   3555
      TabIndex        =   3
      Top             =   150
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   556
      _Version        =   393216
      Format          =   92078081
      CurrentDate     =   39084
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Refresh"
      Height          =   315
      Left            =   8640
      TabIndex        =   2
      Top             =   150
      Width           =   1155
   End
   Begin MSFlexGridLib.MSFlexGrid Grid1 
      Height          =   6630
      Left            =   150
      TabIndex        =   1
      Top             =   600
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   11695
      _Version        =   393216
      Rows            =   3
      FixedRows       =   2
      FixedCols       =   0
      BackColorFixed  =   12648447
      SelectionMode   =   1
      MergeCells      =   2
   End
   Begin VB.ComboBox cboYard 
      Height          =   315
      ItemData        =   "YardStock.frx":0442
      Left            =   660
      List            =   "YardStock.frx":0444
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   150
      Width           =   2205
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   315
      Left            =   6315
      TabIndex        =   4
      Top             =   150
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   556
      _Version        =   393216
      Format          =   92078081
      CurrentDate     =   39084
   End
   Begin VB.Label lblTo 
      Caption         =   "To:"
      Height          =   285
      Left            =   5985
      TabIndex        =   8
      Top             =   210
      Width           =   885
   End
   Begin VB.Label lblFrom 
      Caption         =   "From:"
      Height          =   285
      Left            =   3075
      TabIndex        =   7
      Top             =   210
      Width           =   1695
   End
   Begin VB.Label lblYard 
      Caption         =   "Yard:"
      Height          =   330
      Left            =   195
      TabIndex        =   6
      Top             =   210
      Width           =   1920
   End
End
Attribute VB_Name = "frmYardStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub GridHeaders()

Grid1.Clear
Grid1.Rows = 3
Grid1.Cols = 18

Grid1.MergeCells = 1
Grid1.MergeRow(0) = True

'**************************************************************************************************************

Grid1.Row = 0

Grid1.Col = 0
Grid1.CellAlignment = 1
Grid1.Text = "Call-Off"

Grid1.Col = 1
Grid1.CellAlignment = 1
Grid1.Text = "Order"

Grid1.Col = 2
Grid1.CellAlignment = 1
Grid1.Text = "Delivery"

Grid1.Col = 3
Grid1.CellAlignment = 4
Grid1.Text = "Goods/"

'CALL-OFF DETAILS
Grid1.Col = 4
Grid1.CellAlignment = 4
Grid1.Text = "Call-Off"
Grid1.Col = 5
Grid1.CellAlignment = 4
Grid1.Text = "Call-Off"
Grid1.Col = 6
Grid1.CellAlignment = 4
Grid1.Text = "Call-Off"

'RMS DETAILS
Grid1.Col = 7
Grid1.CellAlignment = 4
Grid1.Text = "RMS"
Grid1.Col = 8
Grid1.CellAlignment = 4
Grid1.Text = "RMS"
Grid1.Col = 9
Grid1.CellAlignment = 4
Grid1.Text = "RMS"

'INVOICE DETAILS
Grid1.Col = 10
Grid1.CellAlignment = 4
Grid1.Text = "Invoice"
Grid1.Col = 11
Grid1.CellAlignment = 4
Grid1.Text = "Invoice"
Grid1.Col = 12
Grid1.CellAlignment = 4
Grid1.Text = "Invoice"

'**************************************************************************************************************

Grid1.Row = 1
Grid1.Col = 0
Grid1.CellAlignment = 1
Grid1.Text = "Number"
Grid1.Col = 1
Grid1.CellAlignment = 1
Grid1.Text = "Number"
Grid1.Col = 2
Grid1.CellAlignment = 1
Grid1.Text = "Date"
Grid1.Col = 3
Grid1.CellAlignment = 4
Grid1.Text = "Haulage"

'CALL-OFF DETAILS
Grid1.Col = 4
Grid1.CellAlignment = 7
Grid1.Text = "Quantity"
Grid1.Col = 5
Grid1.CellAlignment = 7
Grid1.Text = "BP"
Grid1.Col = 6
Grid1.CellAlignment = 7
Grid1.Text = "SP"

'RMS DETAILS
Grid1.Col = 7
Grid1.CellAlignment = 7
Grid1.Text = "Quantity"
Grid1.Col = 8
Grid1.CellAlignment = 7
Grid1.Text = "BP"
Grid1.Col = 9
Grid1.CellAlignment = 7
Grid1.Text = "SP"

'INVOICE DETAILS
Grid1.Col = 10
Grid1.CellAlignment = 7
Grid1.Text = "Quantity"
Grid1.Col = 11
Grid1.CellAlignment = 7
Grid1.Text = "Theo BP"
Grid1.Col = 12
Grid1.CellAlignment = 7
Grid1.Text = "SP"

'**************************************************************************************************************

Grid1.Col = 13
Grid1.CellAlignment = 1
Grid1.ColWidth(13) = 0
Grid1.Text = "Code"

Grid1.Col = 14
Grid1.CellAlignment = 1
Grid1.ColWidth(14) = 0
Grid1.Text = "Description"

Grid1.Col = 15
Grid1.CellAlignment = 1
Grid1.ColWidth(15) = 0
Grid1.Text = "Number"

Grid1.Col = 16
Grid1.CellAlignment = 1
Grid1.ColWidth(16) = 0
Grid1.Text = "SortOrder"

Grid1.Col = 17
Grid1.CellAlignment = 1
Grid1.ColWidth(17) = 0
Grid1.Text = "RMS Reference"

End Sub

Private Sub cmdClose_Click()

Set rsCallOffLines = Nothing
Set rsSPInvoiceLines = Nothing
Set rsBPInvoiceLines = Nothing
Set rsRMSLines = Nothing

Grid1.Clear

Unload Me

End Sub

Private Sub cmdPrint_Click()

Dim PreviousCallOff As String
Dim Col0 As Integer
Dim Col1 As Integer
Dim Col2 As Integer
Dim Col3 As Integer
Dim Col4 As Integer
Dim Col5 As Integer
Dim Col6 As Integer
Dim Col7 As Integer
Dim Col8 As Integer
Dim Col9 As Integer
Dim Col10 As Integer
Dim Col11 As Integer
Dim Col12 As Integer
Dim Col13 As Integer
Dim Col14 As Integer

Col0 = 1000
Col1 = 2000
Col2 = 3000
Col3 = 4500
Col4 = 5500
Col5 = 6500
Col6 = 7500
Col7 = 9000
Col8 = 10000
Col9 = 11000
Col10 = 12500
Col11 = 13500
Col12 = 14500
Col13 = 2000
Col14 = 3000


Call SelectPrinter
If CancelPrint = True Then Exit Sub

Printer.Orientation = 2 '1 = Portrait, 2 = Landscape

times (10)

Printer.CurrentY = 1000
Printer.CurrentX = 1000
Printer.Print cboYard.Text & " Stock Deliveries OUT."
Printer.CurrentX = 1000
Printer.Print "From " & DTPicker1.value & " To " & DTPicker2.value & "."
Printer.Print
Printer.Print

i = 2

Printer.CurrentX = Col4
Printer.Print "Call-Off";

Printer.CurrentX = Col5
Printer.Print "Call-Off";

Printer.CurrentX = Col6
Printer.Print "Call-Off";

Printer.CurrentX = Col7
Printer.Print "RMS";

Printer.CurrentX = Col8
Printer.Print "RMS";

Printer.CurrentX = Col9
Printer.Print "RMS";

Printer.CurrentX = Col10
Printer.Print "Invoice";

Printer.CurrentX = Col11
Printer.Print "Invoice";

Printer.CurrentX = Col12
Printer.Print "Invoice"

Printer.FontUnderline = True
Printer.CurrentX = Col0
Printer.Print "Call-Off";

Printer.CurrentX = Col1
Printer.Print "Order";

Printer.CurrentX = Col2
Printer.Print "Date";

Printer.CurrentX = Col3
Printer.Print "Type";

Printer.CurrentX = Col4
Printer.Print "Quantity";

Printer.CurrentX = Col5
Printer.Print "BP";

Printer.CurrentX = Col6
Printer.Print "SP";

Printer.CurrentX = Col7
Printer.Print "Quantity";

Printer.CurrentX = Col8
Printer.Print "BP";

Printer.CurrentX = Col9
Printer.Print "SP";

Printer.CurrentX = Col10
Printer.Print "Quantity";

Printer.CurrentX = Col11
Printer.Print "Theo BP";

Printer.CurrentX = Col12
Printer.Print "SP"
Printer.FontUnderline = False

Printer.Print
Printer.CurrentX = 1000
Printer.Print "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
Printer.Print

Grid1.Row = i

GridPrintLoop:

If Printer.CurrentY >= 10000 Then '13769
Printer.NewPage
Printer.CurrentY = 1000
Printer.CurrentX = 1000
Printer.Print "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
Printer.Print
End If

Grid1.Col = 0
Printer.CurrentX = Col0
If Grid1.Text = PreviousCallOff Then
Printer.Print "";
Else
    Printer.Print Grid1.Text;
    
    Dim StoreCurrentY As Long
    'Printer.CurrentX = Col0
    If Grid1.CellForeColor = vbRed Then
    StoreCurrentY = Printer.CurrentY
    Printer.Print
    Printer.CurrentX = Col0
    Printer.Print "X"
    Printer.CurrentY = StoreCurrentY
    End If
    
End If
PreviousCallOff = Grid1.Text

Grid1.Col = 1
Printer.CurrentX = Col1
Printer.Print Grid1.Text;

Grid1.Col = 2
Printer.CurrentX = Col2
Printer.Print Grid1.Text;

Grid1.Col = 3
Printer.CurrentX = Col3
Printer.Print Grid1.Text;

Grid1.Col = 4
Printer.CurrentX = Col4
Printer.Print Grid1.Text;

Grid1.Col = 5
Printer.CurrentX = Col5
Printer.Print Grid1.Text;

Grid1.Col = 6
Printer.CurrentX = Col6
Printer.Print Grid1.Text;

Grid1.Col = 7
Printer.CurrentX = Col7
Printer.Print Grid1.Text;

Grid1.Col = 8
Printer.CurrentX = Col8
Printer.Print Grid1.Text;

Grid1.Col = 9
Printer.CurrentX = Col9
Printer.Print Grid1.Text;

Grid1.Col = 10
Printer.CurrentX = Col10
Printer.Print Grid1.Text;

Grid1.Col = 11
Printer.CurrentX = Col11
Printer.Print Grid1.Text;

Grid1.Col = 12
Printer.CurrentX = Col12
Printer.Print Grid1.Text

'Grid1.Col = 13
'Printer.CurrentX = Col13
'Printer.Print Grid1.Text;

'Grid1.Col = 14
'Printer.CurrentX = Col14
'Printer.Print Grid1.Text;

'Grid1.Col = 15
'Printer.CurrentX = Col10
'Printer.Print "Invoice Number: " & Grid1.Text

'Printer.Print
'Printer.CurrentX = 1000

'If PreviousCallOff = "161690" Then
'MsgBox Printer.CurrentY
'End If

'SECOND ROW
i = i + 1
Grid1.Row = i

Grid1.Col = 1
Printer.CurrentX = Col1
Printer.Print Grid1.Text;

Grid1.Col = 2
Printer.CurrentX = Col2
Printer.Print Grid1.Text;

Grid1.Col = 7
Printer.CurrentX = Col7
Printer.Print Grid1.Text;

Grid1.Col = 10
Printer.CurrentX = Col10
Printer.Print Grid1.Text

Printer.Print
Printer.CurrentX = 1000

i = i + 1
If i >= Grid1.Rows Then GoTo GridPrintLoopEnd
Grid1.Row = i

Grid1.Col = 0
If Grid1.Text = PreviousCallOff Then
'Printer.Print
Else
    Printer.Print "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Printer.Print
End If

GoTo GridPrintLoop
GridPrintLoopEnd:

Printer.Print "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"

Printer.EndDoc

End Sub

Private Sub cmdRefresh_Click()

Dim rsCallOffLines As Recordset
Dim rsSPInvoiceLines As Recordset
Dim rsBPInvoiceLines As Recordset
Dim rsRMSLines As Recordset

Dim rsRMSItem As New ADODB.Recordset
Dim rsRMSPO As New ADODB.Recordset
Dim rsRMSPOEntry As New ADODB.Recordset

Dim StoreColour As String
Dim PreviousCallOff As String

Dim NoNeedForSP As Boolean

Dim TotalYardSales As Currency

Dim gboolCancelled As Boolean

Screen.MousePointer = 11
DoEvents

TotalYardSales = 0

Call GridHeaders
DoEvents

If cboYard.ListIndex = -1 Then Exit Sub

SQL = "SELECT dbo_sop_header.orderno, dbo_sop_header.works, dbo_sop_lines.line, dbo_sop_lines.goodsgbp, dbo_sop_lines.haulgbp, dbo_sop_lines.spgbp, dbo_sop_lines.analysiscode, dbo_sop_lines.prodcode, dbo_sop_lines.description1, dbo_coff_line.coff_no, dbo_coff_line.coff_suffix, dbo_coff_line.invoiced, dbo_coff_line.date_current, dbo_coff_line.qty_current, dbo_coff_line.first_invoice, dbo_coff_line.id_tm_cancel FROM dbo_sop_header INNER JOIN (dbo_sop_lines INNER JOIN dbo_coff_line ON dbo_sop_lines.orderno = dbo_coff_line.orderno AND dbo_sop_lines.line = dbo_coff_line.line)ON dbo_sop_header.orderno = dbo_sop_lines.orderno"
SQL = SQL & " WHERE trim(dbo_sop_header.branch) = '42'"
SQL = SQL & " AND trim(dbo_sop_header.supplier) = 'TAYLOR0001'"
If frmYardStock.cboYard.ListIndex = 0 Then
SQL = SQL & " AND (trim(dbo_sop_header.works) = 'AVONMOUTH'"
SQL = SQL & " OR trim(dbo_sop_header.works) = 'LOANHEAD'"
SQL = SQL & " OR trim(dbo_sop_header.works) = 'MOTHERWELL')"
Else
    SQL = SQL & " AND trim(dbo_sop_header.works) = '" & UCase(frmYardStock.cboYard.Text) & "'"
End If
SQL = SQL & " AND trim(dbo_sop_lines.commenttype) = 'P'"
SQL = SQL & " AND left(dbo_sop_lines.qty, 3) <> '.00'"
If DBUser <> "SEJ" Then SQL = SQL & " AND len(trim(dbo_coff_line.id_tm_cancel)) = 0"
'If gstrUSERNAME <> "SEJ" Then sql = sql & " AND len(trim(dbo_coff_line.id_tm_cancel)) = 0"
'sql = sql & " AND NOT dbo_coff_line.complete"
SQL = SQL & " AND DATE_CURRENT >= #" & Format(DTPicker1.value, "mm/dd/yyyy") & "#"
SQL = SQL & " AND DATE_CURRENT <= #" & Format(DTPicker2.value, "mm/dd/yyyy") & "#"
SQL = SQL & " ORDER BY dbo_coff_line.coff_no, dbo_coff_line.date_current"
Set rsCallOffLines = dbCM.OpenRecordset(SQL, dbOpenDynaset)
DBEngine.Idle dbFreeLocks
DoEvents
If rsCallOffLines.EOF And rsCallOffLines.BOF Then
Screen.MousePointer = 1
DoEvents
Exit Sub
Else
    rsCallOffLines.MoveLast
    rsCallOffLines.MoveFirst
    'MsgBox rsCallOffLines.RecordCount
    Grid1.Rows = (rsCallOffLines.RecordCount * 2) + 2
End If

i = 1

StoreColour = &H8000000F
PreviousCallOff = ""

loop1:
If rsCallOffLines.EOF Then GoTo Loop1End
If Val(rsCallOffLines!GoodsGBP) = 0 And Val(rsCallOffLines!HaulGBP) = 0 And Val(rsCallOffLines!SPGBP) = 0 Then GoTo MoveOn

NoNeedForSP = False

If DBUser = "SEJ" And Len(Trim(rsCallOffLines!id_tm_cancel)) > 0 Then
'If gstrUSERNAME = "SEJ" And Len(Trim(rsCallOffLines!id_tm_cancel)) > 0 Then
gboolCancelled = True
Else
    gboolCancelled = False
End If

i = i + 1
Grid1.Row = i
Grid1.Col = 0
If Grid1.Row >= 22 Then Grid1.TopRow = Grid1.Row - 20
Grid1.CellAlignment = 1
If PreviousCallOff <> rsCallOffLines!coff_no Then
If StoreColour = &H8000000F Then
StoreColour = &HFFFFFF
Else
    StoreColour = &H8000000F
End If
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = rsCallOffLines!coff_no
PreviousCallOff = rsCallOffLines!coff_no
Else
    Grid1.CellBackColor = StoreColour
    Grid1.CellForeColor = StoreColour
    Grid1.Text = rsCallOffLines!coff_no
    PreviousCallOff = rsCallOffLines!coff_no
End If
Grid1.Col = 1
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Trim(rsCallOffLines!Orderno)
Grid1.Col = 2
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = rsCallOffLines!date_current
Grid1.Col = 3
Grid1.CellAlignment = 4
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
If Left(rsCallOffLines!analysiscode, 1) = "H" Then
Grid1.Text = "Haulage"
Else
    Grid1.Text = "Goods"
End If

'CALL-OFF DETAILS
If Right(Format(rsCallOffLines!qty_current, "#,###0.00"), 3) <> ".00" Then
Grid1.Col = 4
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Format(rsCallOffLines!qty_current, "#,###0.00")
Else
    Grid1.Col = 4
    Grid1.CellAlignment = 7
    Grid1.CellBackColor = StoreColour
    If gboolCancelled Then Grid1.CellForeColor = vbRed
    Grid1.Text = Format(rsCallOffLines!qty_current, "#,###0")
End If
Grid1.Col = 5
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
If Left(rsCallOffLines!analysiscode, 1) = "H" Then
Grid1.Text = Format(rsCallOffLines!HaulGBP, "£#,###0.0000")
Else
    Grid1.Text = Format(rsCallOffLines!GoodsGBP, "£#,###0.0000")
End If
Grid1.Col = 6
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Format(rsCallOffLines!SPGBP, "£#,###0.0000")

'RMS DETAILS
'If Left(Trim(rsCallOffLines!analysiscode), 1) = "H" Then GoTo NoRMSData

'If UCase(Trim(cboYard.Text)) = "LOANHEAD" Or UCase(Trim(cboYard.Text)) = "ALL" Then
If UCase(Left(rsCallOffLines!works, 1)) = "A" Then cmd.ActiveConnection = "DSN=AVONMOUTH;UID=sa;PASSWORD=bowie"
If UCase(Left(rsCallOffLines!works, 1)) = "L" Then cmd.ActiveConnection = "DSN=LOANHEAD;UID=sa;PASSWORD=bowie"
If UCase(Left(rsCallOffLines!works, 1)) = "M" Then cmd.ActiveConnection = "DSN=MOTHERWELL;UID=sa;PASSWORD=bowie"
cmd.CommandText = "SELECT ID FROM [item]"

If Left(Trim(rsCallOffLines!analysiscode), 1) = "Z" Then
cmd.CommandText = cmd.CommandText & " WHERE ItemLookupCode = '9999997'"
Else
    If Left(Trim(rsCallOffLines!analysiscode), 1) = "H" Then
    cmd.CommandText = cmd.CommandText & " WHERE ItemLookupCode = '9999998'"
    Else
        cmd.CommandText = cmd.CommandText & " WHERE ItemLookupCode = '" & Trim(rsCallOffLines!prodcode) & "'"
    End If
End If

cmd.CommandText = cmd.CommandText & " ORDER BY ID"
cmd.CommandTimeout = 15
cmd.CommandType = adCmdText
Set rsRMSItem = cmd.Execute()
If rsRMSItem.EOF And rsRMSItem.BOF Then
NoNeedForSP = True
GoTo NoRMSData
Else
    NoNeedForSP = False
    rsRMSItem.MoveFirst
End If
'End If

''If UCase(Trim(cboYard.Text)) = "LOANHEAD" Or UCase(Trim(cboYard.Text)) = "ALL" Then
'If UCase(Left(rsCallOffLines!works, 1)) = "L" Then Cmd.ActiveConnection = "DSN=LOANHEAD;UID=sa;PASSWORD=bowie"
'If UCase(Left(rsCallOffLines!works, 1)) = "M" Then Cmd.ActiveConnection = "DSN=MOTHERWELL;UID=sa;PASSWORD=bowie"
'Cmd.CommandText = "SELECT ID FROM [PurchaseOrder]"
'Cmd.CommandText = Cmd.CommandText & " WHERE PONumber = '" & Trim(rsCallOffLines!coff_no) & "'"
'Cmd.CommandText = Cmd.CommandText & " ORDER BY ID"
'Cmd.CommandTimeout = 15
'Cmd.CommandType = adCmdText
'Set rsRMSPO = Cmd.Execute()
''End If
'If rsRMSPO.EOF And rsRMSPO.BOF Then
'NoNeedForSP = True
'GoTo NoRMSData
'Else
'    NoNeedForSP = False
'    rsRMSPO.MoveFirst
'End If

''If UCase(Trim(cboYard.Text)) = "LOANHEAD" Or UCase(Trim(cboYard.Text)) = "ALL" Then
'If UCase(Left(rsCallOffLines!works, 1)) = "L" Then Cmd.ActiveConnection = "DSN=LOANHEAD;UID=sa;PASSWORD=bowie"
'If UCase(Left(rsCallOffLines!works, 1)) = "M" Then Cmd.ActiveConnection = "DSN=MOTHERWELL;UID=sa;PASSWORD=bowie"
'Cmd.CommandText = "SELECT QuantityOrdered, Price FROM [PurchaseOrderEntry]"
'Cmd.CommandText = Cmd.CommandText & " WHERE PurchaseOrderID = '" & Trim(rsRMSPO!ID) & "'"
'Cmd.CommandText = Cmd.CommandText & " AND ItemID = '" & Trim(rsRMSItem!ID) & "'"
'Cmd.CommandText = Cmd.CommandText & " ORDER BY ID"
'Cmd.CommandTimeout = 15
'Cmd.CommandType = adCmdText
'Set rsRMSPOEntry = Cmd.Execute()
'If rsRMSPOEntry.EOF And rsRMSPOEntry.BOF Then
'NoNeedForSP = True
'GoTo NoRMSData
'Else
'    NoNeedForSP = False
'    rsRMSPOEntry.MoveFirst
'End If
''End If

'If Left(Trim(rsCallOffLines!analysiscode), 1) = "B" Or Left(Trim(rsCallOffLines!analysiscode), 1) = "T" Then
'Grid1.Col = 7
'Grid1.CellAlignment = 7
'Grid1.CellBackColor = StoreColour
'Grid1.Text = Format(rsRMSPOEntry!QuantityOrdered, "#,###0")
'Grid1.Col = 8
'Grid1.CellAlignment = 7
'Grid1.CellBackColor = StoreColour
''Grid1.Text = Format(rsRMSPOEntry!price * 1000, "£#,###0.00")
'Grid1.Text = Format(rsRMSPOEntry!price, "£#,###0.0000")
'Grid1.Col = 9
'Grid1.CellAlignment = 7
'Grid1.CellBackColor = StoreColour
'Grid1.Text = ""
'Else
'    Grid1.Col = 7
'    Grid1.CellAlignment = 7
'    Grid1.CellBackColor = StoreColour
'    Grid1.Text = Format(rsRMSPOEntry!QuantityOrdered, "#,###0.0000")
'    Grid1.Col = 8
'    Grid1.CellAlignment = 7
'    Grid1.CellBackColor = StoreColour
'    Grid1.Text = Format(rsRMSPOEntry!price, "£#,###0.0000")
'    Grid1.Col = 9
'    Grid1.CellAlignment = 7
'    Grid1.CellBackColor = StoreColour
'    Grid1.Text = ""
'End If

Dim TempComment As String

'If Trim(rsCallOffLines!coff_no) = 168638 Then
'MsgBox "SIMON"
'End If

TempComment = Trim(rsCallOffLines!Orderno) & "/" & Trim(rsCallOffLines!coff_no)

'If UCase(Trim(cboYard.Text)) = "LOANHEAD" Or UCase(Trim(cboYard.Text)) = "ALL" Then
If UCase(Left(rsCallOffLines!works, 1)) = "A" Then cmd.ActiveConnection = "DSN=AVONMOUTH;UID=sa;PASSWORD=bowie"
If UCase(Left(rsCallOffLines!works, 1)) = "L" Then cmd.ActiveConnection = "DSN=LOANHEAD;UID=sa;PASSWORD=bowie"
If UCase(Left(rsCallOffLines!works, 1)) = "M" Then cmd.ActiveConnection = "DSN=MOTHERWELL;UID=sa;PASSWORD=bowie"
cmd.CommandText = "SELECT TransactionNumber FROM [Transaction]"
cmd.CommandText = cmd.CommandText & " WHERE left(Comment, len('" & Trim(TempComment) & "')) = '" & Trim(TempComment) & "'"
cmd.CommandText = cmd.CommandText & " ORDER BY TransactionNumber"
cmd.CommandTimeout = 15
cmd.CommandType = adCmdText
Set rsRMSPO = cmd.Execute()
'End If
If rsRMSPO.EOF And rsRMSPO.BOF Then
NoNeedForSP = True
'GoTo NoRMSData
Else
    NoNeedForSP = False
    rsRMSPO.MoveFirst
End If

TempComment = Trim(rsCallOffLines!Orderno) & "/" & Trim(rsCallOffLines!Line) & "/" & Trim(rsCallOffLines!coff_no) & "/" & Trim(rsCallOffLines!Coff_suffix)

'If UCase(Trim(cboYard.Text)) = "LOANHEAD" Or UCase(Trim(cboYard.Text)) = "ALL" Then
If UCase(Left(rsCallOffLines!works, 1)) = "A" Then cmd.ActiveConnection = "DSN=AVONMOUTH;UID=sa;PASSWORD=bowie"
If UCase(Left(rsCallOffLines!works, 1)) = "L" Then cmd.ActiveConnection = "DSN=LOANHEAD;UID=sa;PASSWORD=bowie"
If UCase(Left(rsCallOffLines!works, 1)) = "M" Then cmd.ActiveConnection = "DSN=MOTHERWELL;UID=sa;PASSWORD=bowie"
cmd.CommandText = "SELECT Quantity, Cost, Price, Comment FROM [TransactionEntry]"
cmd.CommandText = cmd.CommandText & " WHERE left(Comment, len('" & Trim(TempComment) & "')) = '" & Trim(TempComment) & "'"
cmd.CommandText = cmd.CommandText & " AND ItemID = '" & Trim(rsRMSItem!ID) & "'"
cmd.CommandText = cmd.CommandText & " ORDER BY ID"
cmd.CommandTimeout = 15
cmd.CommandType = adCmdText
Set rsRMSPOEntry = cmd.Execute()
If rsRMSPOEntry.EOF And rsRMSPOEntry.BOF Then
NoNeedForSP = True
GoTo NoRMSData
Else
    NoNeedForSP = False
    rsRMSPOEntry.MoveFirst
End If
'End If

If Left(Trim(rsCallOffLines!analysiscode), 1) = "B" Or Left(Trim(rsCallOffLines!analysiscode), 1) = "T" Then
Grid1.Col = 7
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Format(rsRMSPOEntry!Quantity, "#,###0")
Grid1.Col = 8
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Format(rsRMSPOEntry!Cost, "£#,###0.0000")
Grid1.Col = 9
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Format(rsRMSPOEntry!price, "£#,###0.0000")
Else
    If Left(Trim(rsCallOffLines!analysiscode), 1) = "H" Then
    Grid1.Col = 7
    Grid1.CellAlignment = 7
    Grid1.CellBackColor = StoreColour
    If gboolCancelled Then Grid1.CellForeColor = vbRed
    Grid1.Text = Format(rsRMSPOEntry!Quantity, "#,###0")
    Grid1.Col = 8
    Grid1.CellAlignment = 7
    Grid1.CellBackColor = StoreColour
    If gboolCancelled Then Grid1.CellForeColor = vbRed
    Grid1.Text = "£ - . - - - -" 'Format(rsRMSPOEntry!Cost, "£#,###0.0000")
    Grid1.Col = 9
    Grid1.CellAlignment = 7
    Grid1.CellBackColor = StoreColour
    If gboolCancelled Then Grid1.CellForeColor = vbRed
    Grid1.Text = Format(rsRMSPOEntry!price, "£#,###0.0000")
    Else
        Grid1.Col = 7
        Grid1.CellAlignment = 7
        Grid1.CellBackColor = StoreColour
        If gboolCancelled Then Grid1.CellForeColor = vbRed
        Grid1.Text = Format(rsRMSPOEntry!Quantity, "#,###0.0000")
        Grid1.Col = 8
        Grid1.CellAlignment = 7
        Grid1.CellBackColor = StoreColour
        If gboolCancelled Then Grid1.CellForeColor = vbRed
        Grid1.Text = Format(rsRMSPOEntry!Cost, "£#,###0.0000")
        Grid1.Col = 9
        Grid1.CellAlignment = 7
        Grid1.CellBackColor = StoreColour
        If gboolCancelled Then Grid1.CellForeColor = vbRed
        Grid1.Text = Format(rsRMSPOEntry!price, "£#,###0.0000")
    End If
End If

GoTo GotRMSData

NoRMSData:

Grid1.Col = 7
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = ""
Grid1.Col = 8
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = ""
Grid1.Col = 9
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = ""

GotRMSData:

'INVOICE DETAILS
SQL = "SELECT qty, spgbp, BPTheoLinevalGBP FROM dbo_trnlogsp"
SQL = SQL & " WHERE trim(orderno) = '" & Trim(rsCallOffLines!Orderno) & "'"
SQL = SQL & " AND trim(line) = '" & rsCallOffLines!Line & "'"
SQL = SQL & " AND trim(coff_no) = '" & rsCallOffLines!coff_no & "'"
SQL = SQL & " ORDER BY orderno, line, coff_no"
Set rsSPInvoiceLines = dbCM.OpenRecordset(SQL, dbOpenDynaset)
DBEngine.Idle dbFreeLocks
DoEvents

If rsSPInvoiceLines.EOF And rsSPInvoiceLines.BOF Then
Grid1.Col = 10
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = "" 'Format(rsSPInvoiceLines!qty, "#,###0")
Grid1.Col = 11
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = "" 'Format(rsSPInvoiceLines!goodsgbp, "£#,###0.00")
Grid1.Col = 12
Grid1.CellAlignment = 7
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = "" 'Format(rsSPInvoiceLines!SPGBP, "£#,###0.00")
'Grid1.Col = 9
'Grid1.CellAlignment = 7
'Grid1.CellBackColor = StoreColour
'Grid1.Text = "" 'Format(rsSPInvoiceLines!SPGBP, "£#,###0.00")
Else
    If Left(Trim(rsCallOffLines!analysiscode), 1) = "B" Or Left(Trim(rsCallOffLines!analysiscode), 1) = "T" Or Left(Trim(rsCallOffLines!analysiscode), 1) = "H" Then
    Grid1.Col = 10
    Grid1.CellAlignment = 7
    Grid1.CellBackColor = StoreColour
    If gboolCancelled Then Grid1.CellForeColor = vbRed
    Grid1.Text = Format(rsSPInvoiceLines!qty, "#,###0")
    Grid1.Col = 11
    Grid1.CellAlignment = 7
    Grid1.CellBackColor = StoreColour
    If gboolCancelled Then Grid1.CellForeColor = vbRed
    Grid1.Text = Format(rsSPInvoiceLines!BPTheoLineValGBP / rsSPInvoiceLines!qty, "£#,###0.0000")
    Grid1.Col = 12
    Grid1.CellAlignment = 7
    Grid1.CellBackColor = StoreColour
    If gboolCancelled Then Grid1.CellForeColor = vbRed
    Grid1.Text = Format(rsSPInvoiceLines!SPGBP, "£#,###0.0000")
    'TotalYardSales = TotalYardSales + ((rsSPInvoiceLines!qty / 1000) * rsSPInvoiceLines!SPGBP)
    'If NoNeedForSP = False And Left(Trim(rsCallOffLines!analysiscode), 1) <> "H" Then
    '    'If (Not rsRMSItem.EOF And Not rsRMSItem.BOF) Then
    '        'If (Not rsRMSPO.EOF And Not rsRMSPO.BOF) Then
    '            'If (Not rsRMSPOEntry.EOF And Not rsRMSPOEntry.BOF) Then
    '            Grid1.Col = 9
    '            Grid1.CellAlignment = 7
    '            Grid1.CellBackColor = StoreColour
    '            Grid1.Text = Format(rsSPInvoiceLines!SPGBP, "£#,###0.0000")
    '            'End If
    '        'End If
    '    'End If
    'End If
    Else
        Grid1.Col = 10
        Grid1.CellAlignment = 7
        Grid1.CellBackColor = StoreColour
        If gboolCancelled Then Grid1.CellForeColor = vbRed
        Grid1.Text = Format(rsSPInvoiceLines!qty, "#,###0.00")
        Grid1.Col = 11
        Grid1.CellAlignment = 7
        Grid1.CellBackColor = StoreColour
        If gboolCancelled Then Grid1.CellForeColor = vbRed
        Grid1.Text = Format(rsCallOffLines!GoodsGBP, "£#,###0.0000")
        Grid1.Col = 12
        Grid1.CellAlignment = 7
        Grid1.CellBackColor = StoreColour
        If gboolCancelled Then Grid1.CellForeColor = vbRed
        Grid1.Text = Format(rsSPInvoiceLines!SPGBP, "£#,###0.0000")
        'TotalYardSales = TotalYardSales + (rsSPInvoiceLines!qty * rsSPInvoiceLines!SPGBP)
        'If NoNeedForSP = False And Left(Trim(rsCallOffLines!analysiscode), 1) <> "H" Then
        '    'If (Not rsRMSItem.EOF And Not rsRMSItem.BOF) Then
        '        'If (Not rsRMSPO.EOF And Not rsRMSPO.BOF) Then
        '            'If (Not rsRMSPOEntry.EOF And Not rsRMSPOEntry.BOF) Then
        '            Grid1.Col = 9
        '            Grid1.CellAlignment = 7
        '            Grid1.CellBackColor = StoreColour
        '            Grid1.Text = Format(rsSPInvoiceLines!SPGBP, "£#,###0.0000")
        '            'End If
        '        'End If
        '    'End If
        'End If
    End If
End If

Grid1.Col = 13
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
If Left(rsCallOffLines!analysiscode, 1) = "H" Then
Grid1.Text = "9999998"
Else
    Grid1.Text = Trim(rsCallOffLines!prodcode)
End If

Grid1.Col = 14
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Trim(rsCallOffLines!description1)

Grid1.Col = 15
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = llun(Trim(rsCallOffLines!first_invoice))

Grid1.Col = 16
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = rsCallOffLines!coff_no & "/1"

Grid1.Col = 17
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
If gboolCancelled Then Grid1.CellForeColor = vbRed
If rsRMSPOEntry.EOF And rsRMSPOEntry.BOF Then
Grid1.Text = ""
Else
    Grid1.Text = "RMS Ref: " & Trim(rsRMSPOEntry!Comment)
End If

'SECOND ROW
i = i + 1
Grid1.Row = i

'Grid1.MergeCells = 1
Grid1.MergeRow(i) = True

Grid1.Col = 0
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = ""

Grid1.Col = 1
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
If Left(rsCallOffLines!analysiscode, 1) = "H" Then
Grid1.Text = "9999998"
Else
    Grid1.Text = Trim(rsCallOffLines!prodcode)
End If

Grid1.Col = 2
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Trim(rsCallOffLines!description1)

Grid1.Col = 3
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Trim(rsCallOffLines!description1)

Grid1.Col = 4
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Trim(rsCallOffLines!description1)

Grid1.Col = 5
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Trim(rsCallOffLines!description1)

Grid1.Col = 6
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = Trim(rsCallOffLines!description1)

Grid1.Col = 7
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
'If rsRMSPOEntry.EOF And rsRMSPOEntry.BOF Then
If NoNeedForSP = True Then
Grid1.Text = ""
Else
    Grid1.Text = "RMS Ref: " & Trim(rsRMSPOEntry!Comment)
End If

Grid1.Col = 8
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
'If rsRMSPOEntry.EOF And rsRMSPOEntry.BOF Then
If NoNeedForSP = True Then
Grid1.Text = ""
Else
    Grid1.Text = "RMS Ref: " & Trim(rsRMSPOEntry!Comment)
End If

Grid1.Col = 9
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
'If rsRMSPOEntry.EOF And rsRMSPOEntry.BOF Then
If NoNeedForSP = True Then
Grid1.Text = ""
Else
    Grid1.Text = "RMS Ref: " & Trim(rsRMSPOEntry!Comment)
End If

Grid1.Col = 10
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
If Not IsNull(rsCallOffLines!first_invoice) Or Len(Trim(rsCallOffLines!first_invoice)) <> 0 Then
Grid1.Text = "Invoice Number: " & llun(Trim(rsCallOffLines!first_invoice))
Else
    Grid1.Text = ""
End If

Grid1.Col = 11
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
If Not IsNull(rsCallOffLines!first_invoice) Or Len(Trim(rsCallOffLines!first_invoice)) <> 0 Then
Grid1.Text = "Invoice Number: " & llun(Trim(rsCallOffLines!first_invoice))
Else
    Grid1.Text = ""
End If

Grid1.Col = 12
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
If Not IsNull(rsCallOffLines!first_invoice) Or Len(Trim(rsCallOffLines!first_invoice)) <> 0 Then
Grid1.Text = "Invoice Number: " & llun(Trim(rsCallOffLines!first_invoice))
Else
    Grid1.Text = ""
End If

Grid1.Col = 16
Grid1.CellAlignment = 1
Grid1.CellBackColor = StoreColour
Grid1.CellForeColor = &H808080
If gboolCancelled Then Grid1.CellForeColor = vbRed
Grid1.Text = rsCallOffLines!coff_no & "/2"

MoveOn:
rsCallOffLines.MoveNext
TempComment = ""
GoTo loop1
Loop1End:

Grid1.Rows = i + 1

Grid1.Col = 16 '1
Grid1.Sort = 3

Grid1.TopRow = Grid1.Rows - 23

Screen.MousePointer = 1
DoEvents

'MsgBox TotalYardSales

End Sub

Private Sub DTPicker1_Change()

DTPicker2.value = DateAdd("d", -1, "01/" & Month(DateAdd("m", 1, DTPicker1.value)) & "/" & Year(DateAdd("m", 1, DTPicker1.value)))

End Sub

Private Sub Form_Load()

cboYard.Clear
cboYard.AddItem "All"
cboYard.AddItem "Avonmouth"
cboYard.AddItem "Loanhead"
cboYard.AddItem "Motherwell"

If Day(Now) <= 10 Then
DTPicker1.value = "01/" & Month(DateAdd("m", -1, Now)) & "/" & Year(DateAdd("m", -1, Now))
DTPicker2.value = DateAdd("d", -1, "01/" & Month(DateAdd("m", 1, DTPicker1.value)) & "/" & Year(DateAdd("m", 1, DTPicker1.value)))
Else
    DTPicker1.value = "01/" & Month(Now) & "/" & Year(Now)
    DTPicker2.value = DateAdd("d", -1, "01/" & Month(DateAdd("m", 1, DTPicker1.value)) & "/" & Year(DateAdd("m", 1, DTPicker1.value)))
End If

Call GridHeaders

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

If UnloadMode = 0 Then
cmdClose_Click
End If

End Sub

Private Sub Grid1_Click()

StoreRow = Grid1.Row
StoreCol = Grid1.Col

End Sub
