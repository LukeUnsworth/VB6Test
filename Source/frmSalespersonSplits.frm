VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmSalespersonSplits 
   Caption         =   "Salesperson Splits"
   ClientHeight    =   10530
   ClientLeft      =   165
   ClientTop       =   510
   ClientWidth     =   15090
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   10530
   ScaleWidth      =   15090
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkCladdingSplits 
      Caption         =   "Cladding Splits"
      Enabled         =   0   'False
      Height          =   300
      Left            =   5025
      TabIndex        =   3
      Top             =   120
      Width           =   2565
   End
   Begin MSComCtl2.DTPicker dtpSplits 
      Height          =   300
      Left            =   1965
      TabIndex        =   1
      Top             =   120
      Width           =   2550
      _ExtentX        =   4498
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "MMMM yyyy"
      Format          =   159580163
      UpDown          =   -1  'True
      CurrentDate     =   44105
   End
   Begin MSFlexGridLib.MSFlexGrid grdSplits 
      Height          =   9885
      Left            =   120
      TabIndex        =   0
      Top             =   555
      Width           =   14880
      _ExtentX        =   26247
      _ExtentY        =   17436
      _Version        =   393216
   End
   Begin VB.Label Label1 
      Caption         =   "Select the month && year:"
      Height          =   300
      Left            =   150
      TabIndex        =   2
      Top             =   165
      Width           =   2070
   End
   Begin VB.Menu mnuRefreshSalespersonSplits 
      Caption         =   "Refresh Salesperson Splits"
   End
   Begin VB.Menu mnuRefreshCladdingSplits 
      Caption         =   "Refresh Cladding Splits"
   End
   Begin VB.Menu mnuExport 
      Caption         =   "Export"
   End
   Begin VB.Menu mnuExit 
      Caption         =   "Exit"
   End
End
Attribute VB_Name = "frmSalespersonSplits"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public SQL As String

Private Sub Form_Load()

dtpSplits.value = DateAdd("m", -1, "01/" & Format(Now, "MM/YYYY"))
DoEvents

End Sub

Private Sub mnuExit_Click()

Screen.MousePointer = 1
DoEvents

Unload Me

End Sub

Private Sub mnuExport_Click()

Dim strHeaderOne As String
Dim strHeaderTwo As String
Dim strHeaderThree As String

Screen.MousePointer = 11
DoEvents

strHeaderOne = "Taylor Maxwell & Co Ltd"
If chkCladdingSplits.value = 0 Then
strHeaderTwo = "Transfers Of Salesperson Split Transactions"
Else
    strHeaderTwo = "Transfers Of Salesperson Split Transactions - Cladding"
End If
strHeaderThree = "'" & Format(dtpSplits.value, "MMMM yyyy")

Call ExportSalespersonSplitsToExcel(strHeaderOne, strHeaderTwo, strHeaderThree, grdSplits, "")

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!"

End Sub

Private Sub mnuRefreshCladdingSplits_Click()

Dim rsBranches As ADODB.Recordset
Dim intWhichRow As Long
Dim intWhichCol As Long
Dim intStartRow As Long
Dim intEndRow As Long
Dim strOfficeBranch As String
Dim strSalesBranch As String
Dim rsIncome As ADODB.Recordset
Dim intWhichMonth As Integer
Dim intWhichYear As Integer
Dim curBP As Currency
Dim curSP As Currency
Dim curIncome As Currency
Dim curColTotal As Currency
Dim curRowTotal As Currency
Dim intWhichReport As Integer
Dim intTotalOutRow As Integer
Dim intTotalInRow As Integer

Dim StartDate As String
Dim EndDate As String
Dim NoOfMonths As Integer

Dim QtrStartRow As Integer
Dim QtrRow As Integer
Dim QtrCol As Integer
Dim QtrBP As Currency
Dim QtrSP As Currency
Dim QtrIN As Currency
Dim MonthLoop As Integer

Screen.MousePointer = 11
DoEvents

chkCladdingSplits.value = 1
DoEvents

intWhichMonth = Month(dtpSplits)
intWhichYear = Year(dtpSplits)
DoEvents

If Month(dtpSplits) = 1 Or Month(dtpSplits) = 2 Or Month(dtpSplits) = 3 Then
StartDate = "01/04/" & (Year(dtpSplits) - 1)
Else
    StartDate = "01/04/" & Year(dtpSplits)
End If
EndDate = DateAdd("d", -1, DateAdd("m", 1, dtpSplits))
NoOfMonths = DateDiff("m", StartDate, EndDate) + 1
DoEvents

'GET ALL ACTIVE AND INUSE OFFICES
Set rsBranches = New ADODB.Recordset
Set rsBranches.ActiveConnection = TMBInvConnection
SQL = "SELECT branchcd, branchname"
SQL = SQL & " FROM BranchNEW"
SQL = SQL & " WHERE Active <> 0"
SQL = SQL & " AND InUse <> 0"
SQL = SQL & " AND branchcd <> '40'"
SQL = SQL & " AND branchcd <> '61'"
SQL = SQL & " ORDER BY branchname ASC"
rsBranches.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

With grdSplits
    
    'CLEAR THE GRID
    .Clear
    DoEvents
    
    'SET UP THE GRID
    .Rows = 2
    .FixedRows = 0
    .Cols = 2 + rsBranches.RecordCount + 1
    .FixedCols = 0
    DoEvents
    
    
ComeHereForJustTheHeadings:
    
    
        'HORIZONTAL HEADINGS #####################################################################################################################################################################
        
        'BRANCH CODES
        intWhichCol = 0
        .ColAlignment(intWhichCol) = 1 'Left Centre
        .ColWidth(intWhichCol) = 0
        intWhichRow = .Rows - 2
        .RowHeight(intWhichRow) = 0
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        intWhichRow = .Rows - 1
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        
        'BRANCH NAMES
        intWhichCol = 1
        .ColAlignment(intWhichCol) = 1 'Left Centre
        .ColWidth(intWhichCol) = 1500
        intWhichRow = .Rows - 2
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        intWhichRow = .Rows - 1
        If intWhichReport = 1 Then
        .TextMatrix(intWhichRow, intWhichCol) = "Transfers OUT"
        Else
            If intWhichReport = 2 Then
            .TextMatrix(intWhichRow, intWhichCol) = "Transfers IN"
            Else
                If intWhichReport = 3 Then
                .TextMatrix(intWhichRow, intWhichCol) = "Balance"
                End If
            End If
        End If
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        
        'LOOP THROUGH BRANCHES
        rsBranches.MoveFirst
        DoEvents
        Do While Not rsBranches.EOF
            intWhichCol = intWhichCol + 1
            .ColAlignment(intWhichCol) = 7 'Right Centre
            .ColWidth(intWhichCol) = 1500
            intWhichRow = .Rows - 2
            .TextMatrix(intWhichRow, intWhichCol) = Trim(rsBranches!branchcd)
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
            intWhichRow = .Rows - 1
            .TextMatrix(intWhichRow, intWhichCol) = Trim(rsBranches!branchname)
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
            rsBranches.MoveNext
        Loop
        
        'TOTALS
        intWhichCol = .Cols - 1
        .ColAlignment(intWhichCol) = 7 'Right Centre
        .ColWidth(intWhichCol) = 1500
        intWhichRow = .Rows - 2
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        intWhichRow = .Rows - 1
        .TextMatrix(intWhichRow, intWhichCol) = "Totals"
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        
        
        'VERTICAL HEADINGS #######################################################################################################################################################################
        For MonthLoop = 0 To NoOfMonths - 1
            
            'SET THE MONTH AND YEAR ACCORDING TO EACH MONTH
            intWhichMonth = Month(DateAdd("m", MonthLoop, StartDate))
            intWhichYear = Year(DateAdd("m", MonthLoop, StartDate))
            DoEvents
            
            'RECORD QUARTER START ROWS
            If intWhichMonth = 4 Or intWhichMonth = 7 Or intWhichMonth = 10 Or intWhichMonth = 1 Then
            QtrStartRow = .Rows
            QtrBP = 0
            QtrSP = 0
            QtrIN = 0
            End If
            DoEvents

            If .Rows = 2 Then
            .Rows = .Rows + 1
            Else
                .Rows = .Rows + 2
            End If
            intWhichRow = .Rows - 1
            intWhichCol = 0
            .TextMatrix(intWhichRow, intWhichCol) = ""
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, False)
            intWhichCol = 1
            .TextMatrix(intWhichRow, intWhichCol) = Format(DateAdd("m", MonthLoop, StartDate), "MMMM YYYY")
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
            .Rows = .Rows + 1
            intWhichRow = .Rows - 1
            intWhichCol = 0
            .TextMatrix(intWhichRow, intWhichCol) = ""
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, False)
            intWhichCol = 1
            .TextMatrix(intWhichRow, intWhichCol) = "BP"
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, False)
            
                intStartRow = .Rows - 1
            
            .Rows = .Rows + 1
            intWhichRow = .Rows - 1
            intWhichCol = 0
            .TextMatrix(intWhichRow, intWhichCol) = ""
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, False)
            intWhichCol = 1
            .TextMatrix(intWhichRow, intWhichCol) = "SP"
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, False)
            .Rows = .Rows + 1
            intWhichRow = .Rows - 1
            intWhichCol = 0
            .TextMatrix(intWhichRow, intWhichCol) = ""
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, False)
            intWhichCol = 1
            .TextMatrix(intWhichRow, intWhichCol) = "Income"
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, False)
            
                intEndRow = .Rows - 1
            
            DoEvents
            
            
            'START FILLING DATA ######################################################################################################################################################################
            
            For intWhichCol = 2 To .Cols - 2
                
                'SET THE BRANCH CODE
                strOfficeBranch = .TextMatrix(0, intWhichCol)
                curColTotal = 0
                DoEvents
            
                For intWhichRow = intStartRow To intEndRow
            
                    'SET THE VALUE BEING SOUGHT
                    strSalesBranch = .TextMatrix(intWhichRow, 1)
                    DoEvents
                    
                    'GET BP, SP AND INCOME ONCE WHEN IT'S ON THE BP ROW
                    If strSalesBranch <> "BP" Then
                    Else
                        curBP = 0
                        curSP = 0
                        curIncome = 0
                        DoEvents
                        
                        'SALESPERSON 1
                        Set rsIncome = New ADODB.Recordset
                        Set rsIncome.ActiveConnection = TMBInvConnection
                        SQL = "SELECT SUM((BPTheoLinevalGBP / 100) * salesSplit) AS BP, SUM((SPLinevalGBP / 100) * salesSplit) AS SP, SUM((SPDiscValGBP / 100) * salesSplit) AS SPD"
                        SQL = SQL & " FROM (trnlogsp"
                        SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson1 = RM00301.SLPRSNID)"
                        SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301_1 ON trnlogsp.SalesPerson1 = RM00301_1.SLPRSNID"
                        SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
                        SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
                        SQL = SQL & " AND Branch = '40'"
                        SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                        rsIncome.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
                        DoEvents
                        curBP = curBP + CCur(LlunNo(rsIncome!BP))
                        curSP = curSP + CCur(LlunNo(rsIncome!SP))
                        curIncome = CCur(LlunNo(rsIncome!SP)) - CCur(LlunNo(rsIncome!SPD)) - CCur(LlunNo(rsIncome!BP))
                        DoEvents
                        
                        'SALESPERSON 2
                        Set rsIncome = New ADODB.Recordset
                        Set rsIncome.ActiveConnection = TMBInvConnection
                        SQL = "SELECT SUM((BPTheoLinevalGBP / 100) * salesSplit2) AS BP, SUM((SPLinevalGBP / 100) * salesSplit2) AS SP, SUM((SPDiscValGBP / 100) * salesSplit2) AS SPD"
                        SQL = SQL & " FROM (trnlogsp"
                        SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson2 = RM00301.SLPRSNID)"
                        SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301_1 ON trnlogsp.SalesPerson1 = RM00301_1.SLPRSNID"
                        SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
                        SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
                        SQL = SQL & " AND Branch = '40'"
                        SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                        rsIncome.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
                        DoEvents
                        curBP = curBP + CCur(LlunNo(rsIncome!BP))
                        curSP = curSP + CCur(LlunNo(rsIncome!SP))
                        curIncome = curIncome + CCur(LlunNo(rsIncome!SP)) - CCur(LlunNo(rsIncome!SPD)) - CCur(LlunNo(rsIncome!BP))
                        DoEvents
                        
                        'SALESPERSON 3
                        Set rsIncome = New ADODB.Recordset
                        Set rsIncome.ActiveConnection = TMBInvConnection
                        SQL = "SELECT SUM((BPTheoLinevalGBP / 100) * (100 - salesSplit - salesSplit2)) AS BP, SUM((SPLinevalGBP / 100) * (100 - salesSplit - salesSplit2)) AS SP, SUM((SPDiscValGBP / 100) * (100 - salesSplit - salesSplit)) AS SPD"
                        SQL = SQL & " FROM (trnlogsp"
                        SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson3 = RM00301.SLPRSNID)"
                        SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301_1 ON trnlogsp.SalesPerson1 = RM00301_1.SLPRSNID"
                        SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
                        SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
                        SQL = SQL & " AND Branch = '40'"
                        SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                        rsIncome.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
                        DoEvents
                        curBP = curBP + CCur(LlunNo(rsIncome!BP))
                        curSP = curSP + CCur(LlunNo(rsIncome!SP))
                        curIncome = curIncome + CCur(LlunNo(rsIncome!SP)) - CCur(LlunNo(rsIncome!SPD)) - CCur(LlunNo(rsIncome!BP))
                        DoEvents
                        
                        .TextMatrix(intWhichRow + 0, intWhichCol) = Format(curBP, "£#,###0.00")
                        .TextMatrix(intWhichRow + 1, intWhichCol) = Format(curSP, "£#,###0.00")
                        .TextMatrix(intWhichRow + 2, intWhichCol) = Format(curIncome, "£#,###0.00")
                        curColTotal = curColTotal + curIncome
                        DoEvents
                        
                        .TextMatrix(intWhichRow + 0, intWhichCol) = Replace(.TextMatrix(intWhichRow + 0, intWhichCol), "£0.00", "")
                        .TextMatrix(intWhichRow + 1, intWhichCol) = Replace(.TextMatrix(intWhichRow + 1, intWhichCol), "£0.00", "")
                        .TextMatrix(intWhichRow + 2, intWhichCol) = Replace(.TextMatrix(intWhichRow + 2, intWhichCol), "£0.00", "")
                        DoEvents
                        
                    End If
                    
                Next intWhichRow
    
            Next intWhichCol
            

            'QUARTERLY SUB TOTALS
            QtrBP = 0
            QtrSP = 0
            QtrIN = 0
            DoEvents
            
            If intWhichMonth = 3 Or intWhichMonth = 6 Or intWhichMonth = 9 Or intWhichMonth = 12 Then
                For QtrCol = 2 To .Cols - 1
                    QtrBP = 0
                    QtrSP = 0
                    QtrIN = 0
                    DoEvents
                
                    For QtrRow = QtrStartRow To .Rows - 1
                        Select Case .TextMatrix(QtrRow, 1)
                            Case "BP"
                                QtrBP = QtrBP + CCur(LlunNo(.TextMatrix(QtrRow, QtrCol)))
                            Case "SP"
                                QtrSP = QtrSP + CCur(LlunNo(.TextMatrix(QtrRow, QtrCol)))
                            Case "Income"
                                QtrIN = QtrIN + CCur(LlunNo(.TextMatrix(QtrRow, QtrCol)))
                        End Select
                        DoEvents
                    Next QtrRow
                    DoEvents
                    
                    'ONLY ADD THE ROW HEADINGS ONCE
                    If QtrCol = 2 Then
                    .Rows = .Rows + 2
                    intWhichRow = .Rows - 1
                    intWhichCol = 0
                    .TextMatrix(intWhichRow, intWhichCol) = ""
                    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                    intWhichCol = 1
                        Select Case intWhichMonth
                            Case 3
                                .TextMatrix(intWhichRow, intWhichCol) = "Q4"
                            Case 6
                                .TextMatrix(intWhichRow, intWhichCol) = "Q1"
                            Case 9
                                .TextMatrix(intWhichRow, intWhichCol) = "Q2"
                            Case 12
                                .TextMatrix(intWhichRow, intWhichCol) = "Q3"
                        End Select
                    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                    .Rows = .Rows + 1
                    intWhichRow = .Rows - 1
                    intWhichCol = 0
                    .TextMatrix(intWhichRow, intWhichCol) = ""
                    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                    intWhichCol = 1
                    .TextMatrix(intWhichRow, intWhichCol) = "BP"
                    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                    .Rows = .Rows + 1
                    intWhichRow = .Rows - 1
                    intWhichCol = 0
                    .TextMatrix(intWhichRow, intWhichCol) = ""
                    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                    intWhichCol = 1
                    .TextMatrix(intWhichRow, intWhichCol) = "SP"
                    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                    .Rows = .Rows + 1
                    intWhichRow = .Rows - 1
                    intWhichCol = 0
                    .TextMatrix(intWhichRow, intWhichCol) = ""
                    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                    intWhichCol = 1
                    .TextMatrix(intWhichRow, intWhichCol) = "Income"
                    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                    DoEvents
                    End If
                    
                    'ADD THE QUARTER TOTALS
                    .TextMatrix(.Rows - 3, QtrCol) = Format(QtrBP, "£#,###0.00")
                    Call SetCellBold(grdSplits, .Rows - 3, QtrCol, True)
                    .TextMatrix(.Rows - 2, QtrCol) = Format(QtrSP, "£#,###0.00")
                    Call SetCellBold(grdSplits, .Rows - 2, QtrCol, True)
                    .TextMatrix(.Rows - 1, QtrCol) = Format(QtrIN, "£#,###0.00")
                    Call SetCellBold(grdSplits, .Rows - 1, QtrCol, True)
                    DoEvents
                    
                Next QtrCol
                    
                .Rows = .Rows + 1
                DoEvents
            
            End If
            
            
            'ROW TOTALS (RIGHT)
            For intWhichRow = 2 To .Rows - 1
                curRowTotal = 0
                
                For intWhichCol = 2 To .Cols - 2
                    curRowTotal = curRowTotal + CCur(LlunNo(.TextMatrix(intWhichRow, intWhichCol)))
                Next intWhichCol
    
                If .TextMatrix(intWhichRow, 1) = "BP" Or .TextMatrix(intWhichRow, 1) = "SP" Or .TextMatrix(intWhichRow, 1) = "Income" Then
                .TextMatrix(intWhichRow, .Cols - 1) = Format(LlunNo(curRowTotal), "£#,###0.00")
                Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
                End If
                DoEvents
                
            Next intWhichRow
            DoEvents

    Next MonthLoop
    
End With 'grdSplits

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!"

End Sub

Private Sub mnuRefreshSalespersonSplits_Click()

Dim rsBranches As ADODB.Recordset
Dim intWhichRow As Long
Dim intWhichCol As Long
Dim intStartRow As Long
Dim intEndRow As Long
Dim strOfficeBranch As String
Dim strSalesBranch As String
Dim rsIncome As ADODB.Recordset
Dim intWhichMonth As Integer
Dim intWhichYear As Integer
Dim curIncome As Currency
Dim curColTotal As Currency
Dim curRowTotal As Currency
Dim intWhichReport As Integer
Dim intTotalOutRow As Integer
Dim intTotalInRow As Integer

Screen.MousePointer = 11
DoEvents

chkCladdingSplits.value = 0
DoEvents

intWhichMonth = Month(dtpSplits)
intWhichYear = Year(dtpSplits)
DoEvents

'GET ALL ACTIVE AND INUSE OFFICES
Set rsBranches = New ADODB.Recordset
Set rsBranches.ActiveConnection = TMBInvConnection
SQL = "SELECT branchcd, branchname"
SQL = SQL & " FROM BranchNEW"
SQL = SQL & " WHERE Active <> 0"
SQL = SQL & " AND InUse <> 0"
SQL = SQL & " AND branchcd <> '40'"
SQL = SQL & " AND branchcd <> '61'"
SQL = SQL & " ORDER BY branchname ASC"
rsBranches.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

With grdSplits
    
    'CLEAR THE GRID
    .Clear
    DoEvents
    
    'SET UP THE GRID
    .Rows = 2
    .FixedRows = 0
    .Cols = 2 + rsBranches.RecordCount + 1
    .FixedCols = 0
    DoEvents
    
    'RUN THROUGH TWICE, FIRST TRANSFER OUT (1) THEN TRANSFERS IN (2)
    For intWhichReport = 1 To 2
    
    
ComeHereForJustTheHeadings:
    
    
        'HORIZONTAL HEADINGS #####################################################################################################################################################################
        
        'BRANCH CODES
        intWhichCol = 0
        .ColAlignment(intWhichCol) = 1 'Left Centre
        .ColWidth(intWhichCol) = 0
        intWhichRow = .Rows - 2
        .RowHeight(intWhichRow) = 0
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        intWhichRow = .Rows - 1
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        
        'BRANCH NAMES
        intWhichCol = 1
        .ColAlignment(intWhichCol) = 1 'Left Centre
        .ColWidth(intWhichCol) = 1500
        intWhichRow = .Rows - 2
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        intWhichRow = .Rows - 1
        If intWhichReport = 1 Then
        .TextMatrix(intWhichRow, intWhichCol) = "Transfers OUT"
        Else
            If intWhichReport = 2 Then
            .TextMatrix(intWhichRow, intWhichCol) = "Transfers IN"
            Else
                If intWhichReport = 3 Then
                .TextMatrix(intWhichRow, intWhichCol) = "Balance"
                End If
            End If
        End If
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        
        'LOOP THROUGH BRANCHES
        rsBranches.MoveFirst
        DoEvents
        Do While Not rsBranches.EOF
            intWhichCol = intWhichCol + 1
            .ColAlignment(intWhichCol) = 7 'Right Centre
            .ColWidth(intWhichCol) = 1500
            intWhichRow = .Rows - 2
            .TextMatrix(intWhichRow, intWhichCol) = Trim(rsBranches!branchcd)
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
            intWhichRow = .Rows - 1
            .TextMatrix(intWhichRow, intWhichCol) = Trim(rsBranches!branchname)
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
            rsBranches.MoveNext
        Loop
        
        'TOTALS
        intWhichCol = .Cols - 1
        .ColAlignment(intWhichCol) = 7 'Right Centre
        .ColWidth(intWhichCol) = 1500
        intWhichRow = .Rows - 2
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        intWhichRow = .Rows - 1
        .TextMatrix(intWhichRow, intWhichCol) = "Totals"
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        
        
        If intWhichReport = 3 Then GoTo ComeBackHereAfterHeadings
        
        
        'VERTICAL HEADINGS #######################################################################################################################################################################
        
        'Save the first row to use later when filling with data
        intStartRow = .Rows
        DoEvents
        
        'LOOP THROUGH BRANCHES
        rsBranches.MoveFirst
        DoEvents
        Do While Not rsBranches.EOF
            .Rows = .Rows + 1
            intWhichRow = .Rows - 1
            intWhichCol = 0
            .TextMatrix(intWhichRow, intWhichCol) = Trim(rsBranches!branchcd)
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
            intWhichCol = 1
            .TextMatrix(intWhichRow, intWhichCol) = Trim(rsBranches!branchname)
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
            rsBranches.MoveNext
        Loop
        
        'Save the last row to use later when filling with data
        intEndRow = .Rows - 1
        DoEvents
        
        'TOTALS
        .Rows = .Rows + 1
        intWhichRow = .Rows - 1
        intWhichCol = 0
        .TextMatrix(intWhichRow, intWhichCol) = ""
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        intWhichCol = 1
        .TextMatrix(intWhichRow, intWhichCol) = "Totals"
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        
        If intWhichReport = 1 Then
        intTotalOutRow = intWhichRow
        Else
            If intWhichReport = 2 Then
            intTotalInRow = intWhichRow
            End If
        End If
        
        'START FILLING DATA ######################################################################################################################################################################
        
        For intWhichCol = 2 To .Cols - 2
            
            'SET THE BRANCH CODE FOR THE ORDER OFFICE
            strOfficeBranch = .TextMatrix(intStartRow - 2, intWhichCol)
            curColTotal = 0
            DoEvents
        
            For intWhichRow = intStartRow To intEndRow
        
                'SET THE BRANCH CODE FOR THE SALESPERSON OFFICE
                strSalesBranch = .TextMatrix(intWhichRow, 0)
                DoEvents
                
                'IF THE TWO ABOVE BRANCH CODES ARE THE SAME THEN IGNORE
                If strOfficeBranch = strSalesBranch Then
                Call SetCellBackColour(grdSplits, intWhichRow, intWhichCol, &H8000000F)
                Else
                    
                    If intWhichReport = 2 Then
                        If strOfficeBranch = 17 And strSalesBranch = 21 Then
                        Debug.Print strOfficeBranch & " | " & strSalesBranch
                        End If
                    End If
                    
                    'SALESPERSON 1 INCOME
                    Set rsIncome = New ADODB.Recordset
                    Set rsIncome.ActiveConnection = TMBInvConnection
                    SQL = "SELECT SUM((BPTheoLinevalGBP / 100) * salesSplit) AS BP, SUM((SPLinevalGBP / 100) * salesSplit) AS SP, SUM((SPDiscValGBP / 100) * salesSplit) AS SPD"
                    SQL = SQL & " FROM (trnlogsp"
                    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson1 = RM00301.SLPRSNID)"
                    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301_1 ON trnlogsp.SalesPerson1 = RM00301_1.SLPRSNID"
                    SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
                    SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
                    If intWhichReport = 1 Then
                        Select Case strOfficeBranch
                            Case 15
                                SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '15')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 18
                                SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '18')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 21
                                SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '21')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 22
                                SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '22')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 25
                                SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '25')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 29
                                SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '29')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 17
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '17')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 36
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '36')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 52
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '52')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case Else
                                SQL = SQL & " AND Branch = '" & strOfficeBranch & "'"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                        End Select
                    Else
                        If intWhichReport = 2 Then
                            Select Case strSalesBranch
                                Case 15
                                    SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '15')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 18
                                    SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '18')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 21
                                    SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '21')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 22
                                    SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '22')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 25
                                    SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '25')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 29
                                    SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '29')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 17
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '17')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 36
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '36')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 52
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '52')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case Else
                                    SQL = SQL & " AND Branch = '" & strSalesBranch & "'"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                            End Select
                        End If
                    End If
                    rsIncome.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
                    DoEvents
                    curIncome = CCur(LlunNo(rsIncome!SP)) - CCur(LlunNo(rsIncome!SPD)) - CCur(LlunNo(rsIncome!BP))
                    DoEvents
                    
                    'SALESPERSON 2 INCOME
                    Set rsIncome = New ADODB.Recordset
                    Set rsIncome.ActiveConnection = TMBInvConnection
                    SQL = "SELECT SUM((BPTheoLinevalGBP / 100) * salesSplit2) AS BP, SUM((SPLinevalGBP / 100) * salesSplit2) AS SP, SUM((SPDiscValGBP / 100) * salesSplit2) AS SPD"
                    SQL = SQL & " FROM (trnlogsp"
                    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson2 = RM00301.SLPRSNID)"
                    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301_1 ON trnlogsp.SalesPerson1 = RM00301_1.SLPRSNID"
                    SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
                    SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
                    If intWhichReport = 1 Then
                        Select Case strOfficeBranch
                            Case 15
                                SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '15')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 18
                                SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '18')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 21
                                SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '21')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 22
                                SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '22')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 25
                                SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '25')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 29
                                SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '29')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 17
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '17')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 36
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '36')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 52
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '52')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case Else
                                SQL = SQL & " AND Branch = '" & strOfficeBranch & "'"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                        End Select
                    Else
                        If intWhichReport = 2 Then
                            Select Case strSalesBranch
                                Case 15
                                    SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '15')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 18
                                    SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '18')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 21
                                    SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '21')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 22
                                    SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '22')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 25
                                    SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '25')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 29
                                    SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '29')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 17
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '17')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 36
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '36')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 52
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '52')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case Else
                                    SQL = SQL & " AND Branch = '" & strSalesBranch & "'"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                            End Select
                        End If
                    End If
                    rsIncome.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
                    DoEvents
                    curIncome = curIncome + CCur(LlunNo(rsIncome!SP)) - CCur(LlunNo(rsIncome!SPD)) - CCur(LlunNo(rsIncome!BP))
                    DoEvents
                    
                    'SALESPERSON 3 INCOME
                    Set rsIncome = New ADODB.Recordset
                    Set rsIncome.ActiveConnection = TMBInvConnection
                    SQL = "SELECT SUM((BPTheoLinevalGBP / 100) * (100 - salesSplit - salesSplit2)) AS BP, SUM((SPLinevalGBP / 100) * (100 - salesSplit - salesSplit2)) AS SP, SUM((SPDiscValGBP / 100) * (100 - salesSplit - salesSplit)) AS SPD"
                    SQL = SQL & " FROM (trnlogsp"
                    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON trnlogsp.SalesPerson3 = RM00301.SLPRSNID)"
                    SQL = SQL & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301_1 ON trnlogsp.SalesPerson1 = RM00301_1.SLPRSNID"
                    SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
                    SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
                    If intWhichReport = 1 Then
                        Select Case strOfficeBranch
                            Case 15
                                SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '15')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 18
                                SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '18')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 21
                                SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '21')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 22
                                SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '22')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 25
                                SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '25')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 29
                                SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '29')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 17
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '17')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 36
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '36')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case 52
                                SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '52')"
                                SQL = SQL & " OR    Branch = '" & strOfficeBranch & "')"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                            Case Else
                                SQL = SQL & " AND Branch = '" & strOfficeBranch & "'"
                                SQL = SQL & " AND RM00301.SALSTERR = '" & strSalesBranch & "'"
                        End Select
                    Else
                        If intWhichReport = 2 Then
                            Select Case strSalesBranch
                                Case 15
                                    SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '15')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 18
                                    SQL = SQL & " AND ((Branch = '44' AND RM00301_1.SALSTERR = '18')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 21
                                    SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '21')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 22
                                    SQL = SQL & " AND ((Branch = '47' AND RM00301_1.SALSTERR = '22')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 25
                                    SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '25')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 29
                                    SQL = SQL & " AND ((Branch = '42' AND RM00301_1.SALSTERR = '29')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 17
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '17')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 36
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '36')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case 52
                                    SQL = SQL & " AND ((Branch = '37' AND RM00301_1.SALSTERR = '52')"
                                    SQL = SQL & " OR    Branch = '" & strSalesBranch & "')"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                                Case Else
                                    SQL = SQL & " AND Branch = '" & strSalesBranch & "'"
                                    SQL = SQL & " AND RM00301.SALSTERR = '" & strOfficeBranch & "'"
                            End Select
                        End If
                    End If
                    rsIncome.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
                    DoEvents
                    curIncome = curIncome + CCur(LlunNo(rsIncome!SP)) - CCur(LlunNo(rsIncome!SPD)) - CCur(LlunNo(rsIncome!BP))
                    DoEvents
                    
                    
                    .TextMatrix(intWhichRow, intWhichCol) = Format(curIncome, "£#,###0.00")
                    curColTotal = curColTotal + curIncome
                    DoEvents
                    
                    .TextMatrix(intWhichRow, intWhichCol) = Replace(.TextMatrix(intWhichRow, intWhichCol), "£0.00", "")
                    DoEvents
                    
                    If intWhichReport = 1 And .TextMatrix(intWhichRow, intWhichCol) <> "" Then
                        If Int(.TextMatrix(intWhichRow, intWhichCol)) > 0 Then
                        .TextMatrix(intWhichRow, intWhichCol) = "-" & .TextMatrix(intWhichRow, intWhichCol)
                        Else
                            .TextMatrix(intWhichRow, intWhichCol) = Replace(.TextMatrix(intWhichRow, intWhichCol), "-", "")
                        End If
                    End If
                    
                End If
                
            Next intWhichRow
            
            'COLUMN TOTALS (BOTTOM)
            .TextMatrix(intWhichRow, intWhichCol) = Format(curColTotal, "£#,###0.00")
            DoEvents
            If intWhichReport = 1 And .TextMatrix(intWhichRow, intWhichCol) <> "" Then
                If Int(.TextMatrix(intWhichRow, intWhichCol)) > 0 Then
                .TextMatrix(intWhichRow, intWhichCol) = "-" & .TextMatrix(intWhichRow, intWhichCol)
                Else
                    .TextMatrix(intWhichRow, intWhichCol) = Replace(.TextMatrix(intWhichRow, intWhichCol), "-", "")
                End If
            End If
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
        DoEvents
        
        Next intWhichCol
        
        'ROW TOTALS (RIGHT)
        For intWhichRow = intStartRow To .Rows - 1
        
            curRowTotal = 0
        
            For intWhichCol = 2 To .Cols - 2
                curRowTotal = curRowTotal + CCur(LlunNo(.TextMatrix(intWhichRow, intWhichCol)))
            Next intWhichCol
            
            .TextMatrix(intWhichRow, .Cols - 1) = Format(LlunNo(curRowTotal), "£#,###0.00")
            Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
            DoEvents
        Next intWhichRow
        DoEvents
        
        If intWhichReport = 1 Then
        .Rows = .Rows + 4 '6
        End If
        
    Next intWhichReport
    
    
    'BALANCE
    intWhichReport = 3
    .Rows = .Rows + 4 '6
    GoTo ComeHereForJustTheHeadings
    
ComeBackHereAfterHeadings:

    .Rows = .Rows + 1
    intWhichRow = .Rows - 1
    intWhichCol = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Tranfers OUT"
    For intWhichCol = 2 To .Cols - 1
        .TextMatrix(intWhichRow, intWhichCol) = .TextMatrix(intTotalOutRow, intWhichCol)
    Next intWhichCol
    
    .Rows = .Rows + 1
    intWhichRow = .Rows - 1
    intWhichCol = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Tranfers IN"
    For intWhichCol = 2 To .Cols - 1
        .TextMatrix(intWhichRow, intWhichCol) = .TextMatrix(intTotalInRow, intWhichCol)
    Next intWhichCol
    
    .Rows = .Rows + 1
    intWhichRow = .Rows - 1
    intWhichCol = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Balance"
    Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
    For intWhichCol = 2 To .Cols - 1
        .TextMatrix(intWhichRow, intWhichCol) = Format(CCur(LlunNo(.TextMatrix(intWhichRow - 2, intWhichCol))) + CCur(LlunNo(.TextMatrix(intWhichRow - 1, intWhichCol))), "£#,###0.00")
        Call SetCellBold(grdSplits, intWhichRow, intWhichCol, True)
    Next intWhichCol
    
End With 'grdSplits

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!"

End Sub
