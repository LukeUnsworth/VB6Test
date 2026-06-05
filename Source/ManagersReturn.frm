VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmManagersReturn 
   Caption         =   "Managers Return"
   ClientHeight    =   10530
   ClientLeft      =   165
   ClientTop       =   510
   ClientWidth     =   15090
   Icon            =   "ManagersReturn.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   10530
   ScaleWidth      =   15090
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtInvCrNo 
      Enabled         =   0   'False
      Height          =   315
      Left            =   6000
      TabIndex        =   5
      Top             =   120
      Width           =   1110
   End
   Begin VB.CommandButton cmdComment 
      Caption         =   "Add/Update"
      Height          =   315
      Left            =   13590
      TabIndex        =   4
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtComment 
      Height          =   315
      Left            =   7245
      TabIndex        =   3
      Top             =   120
      Width           =   6210
   End
   Begin MSFlexGridLib.MSFlexGrid grdManRet 
      Height          =   9885
      Left            =   120
      TabIndex        =   0
      Top             =   555
      Width           =   14880
      _ExtentX        =   26247
      _ExtentY        =   17436
      _Version        =   393216
   End
   Begin MSComCtl2.DTPicker dtpManRet 
      Height          =   300
      Left            =   1965
      TabIndex        =   1
      Top             =   120
      Width           =   2550
      _ExtentX        =   4498
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "MMMM yyyy"
      Format          =   160235523
      UpDown          =   -1  'True
      CurrentDate     =   44105
   End
   Begin VB.Label lblComment 
      Caption         =   "Enter Comment:"
      Height          =   300
      Left            =   4740
      TabIndex        =   6
      Top             =   165
      Width           =   1665
   End
   Begin VB.Label Label1 
      Caption         =   "Select the month && year:"
      Height          =   300
      Left            =   120
      TabIndex        =   2
      Top             =   165
      Width           =   2070
   End
   Begin VB.Menu mnuRefresh 
      Caption         =   "Refresh"
   End
   Begin VB.Menu mnuExport 
      Caption         =   "Export"
   End
   Begin VB.Menu mnuExit 
      Caption         =   "Exit"
   End
End
Attribute VB_Name = "frmManagersReturn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim SQL As String

Private Sub cmdComment_Click()

Dim rsComments As ADODB.Recordset

'If Trim(txtComment) = "" Then Exit Sub

Set rsComments = New ADODB.Recordset
Set rsComments.ActiveConnection = TMBInvConnection
SQL = "SELECT * FROM ManagersReturnComments"
SQL = SQL & " WHERE InvCrNo = '" & txtInvCrNo & "'"
rsComments.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsComments.EOF And rsComments.BOF Then
rsComments.AddNew
rsComments!InvCrNo = Trim(txtInvCrNo)
rsComments!CreatdDt = Now
rsComments!CreatdBy = DBUser
End If

rsComments!Comment = Left(Trim(txtComment), 255)
rsComments!ModifDt = Now
rsComments!ModifBy = DBUser
rsComments.Update
DoEvents

mnuRefresh_Click

End Sub

Private Sub Form_Load()

Me.Caption = gstrBranchName & " Managers Return"
dtpManRet.value = DateAdd("m", -1, "01/" & Format(Now, "MM/YYYY"))
DoEvents

End Sub

Private Sub grdManRet_SelChange()

Dim rsComments As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long

WhichRow = grdManRet.MouseRow
WhichCol = grdManRet.MouseCol
DoEvents

If IsDate(grdManRet.TextMatrix(WhichRow, 1)) Then
txtInvCrNo.Text = grdManRet.TextMatrix(WhichRow, 2)
Else
    txtInvCrNo.Text = grdManRet.TextMatrix(WhichRow - 1, 2)
End If
txtComment.Text = ""
DoEvents

Set rsComments = New ADODB.Recordset
Set rsComments.ActiveConnection = TMBInvConnection
SQL = "SELECT Comment FROM ManagersReturnComments"
SQL = SQL & " WHERE InvCrNo = '" & txtInvCrNo & "'"
rsComments.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If Not rsComments.EOF And Not rsComments.BOF Then
txtComment.Text = Trim(rsComments!Comment)
End If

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
strHeaderTwo = gstrBranchName & " Managers Return"
strHeaderThree = "'" & Format(dtpManRet.value, "MMMM yyyy")

Call ExportManRetToExcel(strHeaderOne, strHeaderTwo, strHeaderThree, grdManRet, "")

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!"

End Sub

Private Sub mnuRefresh_Click()

Dim rsInvoiceDays As ADODB.Recordset
Dim rsInvoices As ADODB.Recordset
Dim rsCredits As ADODB.Recordset
Dim rsLastMonth As ADODB.Recordset
Dim rsComments As ADODB.Recordset
Dim intWhichRow As Integer
Dim intWhichCol As Integer
Dim intWhichMonth As Integer
Dim intWhichYear As Integer
Dim curSP As Currency
Dim curSPD As Currency
Dim curBP As Currency
Dim curNetInc As Currency
Dim curGrossInc As Currency
Dim strFirstInvoice As String
Dim strLastInvoice As String
Dim curSPTot As Currency
Dim curSPDTot As Currency
Dim curBPTot As Currency
Dim curNetIncTot As Currency
Dim curGrossIncTot As Currency
Dim intWhichLastMonth As Integer
Dim intWhichLastYear As Integer

Screen.MousePointer = 11
DoEvents

intWhichMonth = Month(dtpManRet.value)
intWhichYear = Year(dtpManRet.value)
DoEvents

txtInvCrNo = ""
txtComment = ""
DoEvents

With grdManRet

    .Clear
    DoEvents
    
    .Rows = 4
    .FixedRows = 3
    .Rows = 3
    .Cols = 10
    .FixedCols = 0
    DoEvents
    
    .MergeCells = flexMergeRestrictRows
    DoEvents
    
    intWhichCol = 0
    .ColAlignment(intWhichCol) = 1 'Left Centre
    .ColWidth(intWhichCol) = 0
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 1
    .ColAlignment(intWhichCol) = 1
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Process"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Date"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 2
    .ColAlignment(intWhichCol) = 1
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = "Invoice"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Number"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Start"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 3
    .ColAlignment(intWhichCol) = 1
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = "Invoice"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Number"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Finish"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 4
    .ColAlignment(intWhichCol) = 7 'Right Centre
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = "Total"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Selling"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Price"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 5
    .ColAlignment(intWhichCol) = 7
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = "Total"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Buying"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Price"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 6
    .ColAlignment(intWhichCol) = 7
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Gross"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Margin"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 7
    .ColAlignment(intWhichCol) = 7
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Settlement"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Discount"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 8
    .ColAlignment(intWhichCol) = 7
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Net"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Income"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    intWhichCol = 9
    .ColAlignment(intWhichCol) = 7
    .ColWidth(intWhichCol) = 1500
    intWhichRow = 0
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 1
    .TextMatrix(intWhichRow, intWhichCol) = "Net"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichRow = 2
    .TextMatrix(intWhichRow, intWhichCol) = "Margin"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    
    
    Set rsInvoiceDays = New ADODB.Recordset
    Set rsInvoiceDays.ActiveConnection = TMBInvConnection
    SQL = "SELECT DAY(CreatdDt) as InvDay, MONTH(CreatdDt) as InvMonth, YEAR(CreatdDt) as InvYear"
    SQL = SQL & " FROM trnlogsp"
    SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
    SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
    SQL = SQL & " AND Branch = '" & gstrBranchNumber & "'"
    SQL = SQL & " GROUP BY YEAR(CreatdDt), MONTH(CreatdDt), DAY(CreatdDt)"
    SQL = SQL & " ORDER BY YEAR(CreatdDt) ASC, MONTH(CreatdDt) ASC, DAY(CreatdDt) ASC"
    rsInvoiceDays.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
    DoEvents
    
    curSPTot = 0
    curSPDTot = 0
    curBPTot = 0
    curGrossIncTot = 0
    curNetIncTot = 0
    DoEvents
    
    Do While Not rsInvoiceDays.EOF
        
        Set rsInvoices = New ADODB.Recordset
        Set rsInvoices.ActiveConnection = TMBInvConnection
        SQL = "SELECT TMInvoiceNo, (BPTheoLinevalGBP) AS BP, (SPLinevalGBP) AS SP, (SPDiscValGBP) AS SPD"
        SQL = SQL & " FROM trnlogsp"
        SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
        SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
        SQL = SQL & " AND YEAR(CreatdDt) = " & Int(rsInvoiceDays!InvYear)
        SQL = SQL & " AND MONTH(CreatdDt) = " & Int(rsInvoiceDays!InvMonth)
        SQL = SQL & " AND DAY(CreatdDt) = " & Int(rsInvoiceDays!InvDay)
        SQL = SQL & " AND TrxType = 1"
        SQL = SQL & " AND Branch = '" & gstrBranchNumber & "'"
        SQL = SQL & " ORDER BY TMInvoiceNo"
        rsInvoices.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        curSP = 0
        curSPD = 0
        curBP = 0
        curGrossInc = 0
        curNetInc = 0
        DoEvents
        
        If rsInvoices.EOF And rsInvoices.BOF Then
        GoTo MoveOnToCredits
        End If
        
        rsInvoices.MoveFirst
        strFirstInvoice = Trim(rsInvoices!TMInvoiceNo)
        
        Do While Not rsInvoices.EOF
            curSP = curSP + LlunNo(rsInvoices!SP)
            curSPD = curSPD + LlunNo(rsInvoices!SPD)
            curBP = curBP + LlunNo(rsInvoices!BP)
            DoEvents
            
            strLastInvoice = Trim(rsInvoices!TMInvoiceNo)
            DoEvents
            
            rsInvoices.MoveNext
        Loop
        
        curGrossInc = curSP - curBP
        curNetInc = curSP - curSPD - curBP
        DoEvents
        
        .Rows = .Rows + 1
        intWhichRow = .Rows - 1
        intWhichCol = 1 'Date
        .TextMatrix(intWhichRow, intWhichCol) = Format(rsInvoiceDays!InvDay, "00") & "/" & Format(rsInvoiceDays!InvMonth, "00") & "/" & Year(dtpManRet.value)
        intWhichCol = 2 'Invoice number start
        .TextMatrix(intWhichRow, intWhichCol) = strFirstInvoice
        intWhichCol = 3 'Invoice number end
        .TextMatrix(intWhichRow, intWhichCol) = strLastInvoice
        intWhichCol = 4 'SP
        .TextMatrix(intWhichRow, intWhichCol) = Format(curSP, "£#,###0.00")
        curSPTot = curSPTot + curSP
        intWhichCol = 5 'BP
        .TextMatrix(intWhichRow, intWhichCol) = Format(curBP, "£#,###0.00")
        curBPTot = curBPTot + curBP
        intWhichCol = 6 'Gross Income
        .TextMatrix(intWhichRow, intWhichCol) = Format(curGrossInc, "£#,###0.00")
        curGrossIncTot = curGrossIncTot + curGrossInc
        intWhichCol = 7 'Discount
        .TextMatrix(intWhichRow, intWhichCol) = Format(curSPD, "£#,###0.00")
        curSPDTot = curSPDTot + curSPD
        intWhichCol = 8 'Net Income
        .TextMatrix(intWhichRow, intWhichCol) = Format(curNetInc, "£#,###0.00")
        curNetIncTot = curNetIncTot + curNetInc
        intWhichCol = 9 'Margin
        If curNetInc = 0 And curSP = 0 Then
        .TextMatrix(intWhichRow, intWhichCol) = "0.00%"
        Else
            .TextMatrix(intWhichRow, intWhichCol) = Format((curNetInc / curSP) * 100, "#,###0.00") & "%"
        End If
        DoEvents
        
        
        
        'COMMENTS
        Set rsComments = New ADODB.Recordset
        Set rsComments.ActiveConnection = TMBInvConnection
        SQL = "SELECT * FROM ManagersReturnComments"
        SQL = SQL & " WHERE InvCrNo = '" & strFirstInvoice & "'"
        SQL = SQL & " AND Comment <> ''"
        rsComments.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        If Not rsComments.EOF And Not rsComments.BOF Then
        .Rows = .Rows + 1
        intWhichRow = .Rows - 1
        
        .MergeRow(intWhichRow) = True
            
        For intWhichCol = 2 To .Cols - 1
            .TextMatrix(intWhichRow, intWhichCol) = Trim(rsComments!Comment)
        Next intWhichCol
        
        DoEvents
        End If
        
        
        
MoveOnToCredits:
        
        curSP = 0
        curSPD = 0
        curBP = 0
        curGrossInc = 0
        curNetInc = 0
        DoEvents
        
        Set rsCredits = New ADODB.Recordset
        Set rsCredits.ActiveConnection = TMBInvConnection
        SQL = "SELECT TMInvoiceNo, OrderNo , SUM(BPTheoLinevalGBP) AS BP, SUM(SPLinevalGBP) AS SP, SUM(SPDiscValGBP) AS SPD"
        SQL = SQL & " FROM trnlogsp"
        SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
        SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
        SQL = SQL & " AND YEAR(CreatdDt) = " & Int(rsInvoiceDays!InvYear)
        SQL = SQL & " AND MONTH(CreatdDt) = " & Int(rsInvoiceDays!InvMonth)
        SQL = SQL & " AND DAY(CreatdDt) = " & Int(rsInvoiceDays!InvDay)
        SQL = SQL & " AND TrxType <> 1"
        SQL = SQL & " AND Branch = " & gstrBranchNumber
        SQL = SQL & " GROUP BY TMInvoiceNo, OrderNo"
        SQL = SQL & " ORDER BY TMInvoiceNo ASC, OrderNo ASC"
        rsCredits.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        Do While Not rsCredits.EOF
        
            curSP = LlunNo(rsCredits!SP)
            curSPD = LlunNo(rsCredits!SPD)
            curBP = LlunNo(rsCredits!BP)
            curGrossInc = curSP - curBP
            curNetInc = curSP - curSPD - curBP
            DoEvents
            
            strFirstInvoice = Trim(rsCredits!TMInvoiceNo)
            strLastInvoice = Trim(rsCredits!Orderno)
            DoEvents
            
            .Rows = .Rows + 1
            intWhichRow = .Rows - 1
            intWhichCol = 1 'Date
            .TextMatrix(intWhichRow, intWhichCol) = Format(rsInvoiceDays!InvDay, "00") & "/" & Format(rsInvoiceDays!InvMonth, "00") & "/" & Year(dtpManRet.value)
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            intWhichCol = 2 'Invoice number start
            .TextMatrix(intWhichRow, intWhichCol) = strFirstInvoice
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            intWhichCol = 3 'Invoice number end
            .TextMatrix(intWhichRow, intWhichCol) = strLastInvoice
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            intWhichCol = 4 'SP
            .TextMatrix(intWhichRow, intWhichCol) = Format(curSP, "£#,###0.00")
            curSPTot = curSPTot + curSP
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            intWhichCol = 5 'BP
            .TextMatrix(intWhichRow, intWhichCol) = Format(curBP, "£#,###0.00")
            curBPTot = curBPTot + curBP
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            intWhichCol = 6 'Gross Income
            .TextMatrix(intWhichRow, intWhichCol) = Format(curGrossInc, "£#,###0.00")
            curGrossIncTot = curGrossIncTot + curGrossInc
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            intWhichCol = 7 'Discount
            .TextMatrix(intWhichRow, intWhichCol) = Format(curSPD, "£#,###0.00")
            curSPDTot = curSPDTot + curSPD
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            intWhichCol = 8 'Net Income
            .TextMatrix(intWhichRow, intWhichCol) = Format(curNetInc, "£#,###0.00")
            curNetIncTot = curNetIncTot + curNetInc
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            intWhichCol = 9 'Margin
            If curNetInc = 0 And curSP = 0 Then
            .TextMatrix(intWhichRow, intWhichCol) = "0.00%"
            Else
                If curNetInc > 0 And curSP = 0 Then
                .TextMatrix(intWhichRow, intWhichCol) = "100.00%"
                Else
                    .TextMatrix(intWhichRow, intWhichCol) = Format((curNetInc / curSP) * 100, "#,###0.00") & "%"
                End If
            End If
            Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            
            
            
            
            'COMMENTS
            Set rsComments = New ADODB.Recordset
            Set rsComments.ActiveConnection = TMBInvConnection
            SQL = "SELECT * FROM ManagersReturnComments"
            SQL = SQL & " WHERE InvCrNo = '" & strFirstInvoice & "'"
            SQL = SQL & " AND Comment <> ''"
            rsComments.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
            DoEvents
            
            If Not rsComments.EOF And Not rsComments.BOF Then
            .Rows = .Rows + 1
            intWhichRow = .Rows - 1
            
            .MergeRow(intWhichRow) = True
            
            For intWhichCol = 2 To .Cols - 1
                .TextMatrix(intWhichRow, intWhichCol) = Trim(rsComments!Comment)
                Call SetCellForeColour(grdManRet, intWhichRow, intWhichCol, vbRed)
            Next intWhichCol
            
            DoEvents
            End If
            
            
            
            rsCredits.MoveNext
        Loop
        
        rsInvoiceDays.MoveNext
    Loop
    
    .Rows = .Rows + 1
    intWhichRow = .Rows - 1
    intWhichCol = 1 'Date
    .TextMatrix(intWhichRow, intWhichCol) = Format(dtpManRet.value, "MMMM YYYY")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 2 'Invoice number start
    .TextMatrix(intWhichRow, intWhichCol) = "Totals"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 3 'Invoice number end
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 4 'SP
    .TextMatrix(intWhichRow, intWhichCol) = Format(curSPTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 5 'BP
    .TextMatrix(intWhichRow, intWhichCol) = Format(curBPTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 6 'Gross Income
    .TextMatrix(intWhichRow, intWhichCol) = Format(curGrossIncTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 7 'Discount
    .TextMatrix(intWhichRow, intWhichCol) = Format(curSPDTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 8 'Net Income
    .TextMatrix(intWhichRow, intWhichCol) = Format(curNetIncTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 9 'Margin
    If curNetIncTot = 0 And curSPTot = 0 Then
    .TextMatrix(intWhichRow, intWhichCol) = "0.00%"
    Else
        .TextMatrix(intWhichRow, intWhichCol) = Format((curNetIncTot / curSPTot) * 100, "#,###0.00") & "%"
    End If
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    DoEvents
    
    
    
    intWhichMonth = Month(DateAdd("m", -1, dtpManRet.value))
    intWhichYear = Year(DateAdd("m", -1, dtpManRet.value))
    DoEvents
    
    Set rsLastMonth = New ADODB.Recordset
    Set rsLastMonth.ActiveConnection = TMBInvConnection
    SQL = "SELECT SUM(BPTheoLinevalGBP) AS BP, SUM(SPLinevalGBP) AS SP, SUM(SPDiscValGBP) AS SPD"
    SQL = SQL & " FROM trnlogsp"
    SQL = SQL & " WHERE MONTH(TMInvoiceDate) = " & intWhichMonth
    SQL = SQL & " AND YEAR(TMInvoiceDate) = " & intWhichYear
    SQL = SQL & " AND Branch = '" & gstrBranchNumber & "'"
    rsLastMonth.Open SQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
    DoEvents
    
    curSPTot = LlunNo(rsLastMonth!SP)
    curSPDTot = LlunNo(rsLastMonth!SPD)
    curBPTot = LlunNo(rsLastMonth!BP)
    curGrossIncTot = curSPTot - curBPTot
    curNetIncTot = curSPTot - curSPDTot - curBPTot
    DoEvents
    
    .Rows = .Rows + 1
    intWhichRow = .Rows - 1
    intWhichCol = 1 'Date
    .TextMatrix(intWhichRow, intWhichCol) = Format(DateAdd("m", -1, dtpManRet.value), "MMMM YYYY")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 2 'Invoice number start
    .TextMatrix(intWhichRow, intWhichCol) = "Totals"
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 3 'Invoice number end
    .TextMatrix(intWhichRow, intWhichCol) = ""
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 4 'SP
    .TextMatrix(intWhichRow, intWhichCol) = Format(curSPTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 5 'BP
    .TextMatrix(intWhichRow, intWhichCol) = Format(curBPTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 6 'Gross Income
    .TextMatrix(intWhichRow, intWhichCol) = Format(curGrossIncTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 7 'Discount
    .TextMatrix(intWhichRow, intWhichCol) = Format(curSPDTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 8 'Net Income
    .TextMatrix(intWhichRow, intWhichCol) = Format(curNetIncTot, "£#,###0.00")
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    intWhichCol = 9 'Margin
    If curNetIncTot = 0 And curSPTot = 0 Then
    .TextMatrix(intWhichRow, intWhichCol) = "0.00%"
    Else
        .TextMatrix(intWhichRow, intWhichCol) = Format((curNetIncTot / curSPTot) * 100, "#,###0.00") & "%"
    End If
    Call SetCellBold(grdManRet, intWhichRow, intWhichCol, True)
    DoEvents

End With 'grdManRet

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!"

End Sub
