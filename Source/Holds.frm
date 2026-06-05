VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form RemoveHolds 
   Appearance      =   0  'Flat
   Caption         =   "Remove Hold flag from Purchase Invoices"
   ClientHeight    =   9915
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   17040
   Icon            =   "Holds.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9915
   ScaleWidth      =   17040
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdSupRemPrint 
      Height          =   300
      Left            =   16590
      Picture         =   "Holds.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   5745
      Width           =   300
   End
   Begin VB.ComboBox cboSupRem 
      Height          =   315
      Left            =   14340
      Style           =   2  'Dropdown List
      TabIndex        =   23
      Top             =   5760
      Width           =   2280
   End
   Begin VB.CheckBox chkTesting 
      Alignment       =   1  'Right Justify
      Caption         =   "Testing:"
      Height          =   315
      Left            =   15975
      TabIndex        =   22
      Top             =   4965
      Width           =   915
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   10035
      Top             =   3030
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtFileName 
      Height          =   315
      Left            =   14940
      Locked          =   -1  'True
      TabIndex        =   20
      Top             =   4605
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.CommandButton cmdImpSup 
      Appearance      =   0  'Flat
      Caption         =   ">"
      Height          =   315
      Left            =   16575
      TabIndex        =   17
      Top             =   4590
      Width           =   315
   End
   Begin VB.CommandButton cmdGetSup 
      Appearance      =   0  'Flat
      Caption         =   "?"
      Height          =   315
      Left            =   16260
      TabIndex        =   18
      Top             =   4590
      Width           =   315
   End
   Begin VB.TextBox txtFilePath 
      Height          =   315
      Left            =   14340
      Locked          =   -1  'True
      TabIndex        =   19
      Top             =   4605
      Width           =   1935
   End
   Begin VB.CommandButton cmdUnmarkAll 
      Caption         =   "&UnHold All"
      Height          =   315
      Left            =   15600
      TabIndex        =   11
      Top             =   1800
      Width           =   1275
   End
   Begin MSFlexGridLib.MSFlexGrid gridbranch 
      Height          =   2700
      Left            =   14325
      TabIndex        =   14
      Top             =   7080
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   4763
      _Version        =   393216
      Cols            =   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSFlexGridLib.MSFlexGrid grdHolds 
      Height          =   9225
      Left            =   120
      TabIndex        =   13
      Top             =   585
      Width           =   14100
      _ExtentX        =   24871
      _ExtentY        =   16272
      _Version        =   393216
      Cols            =   8
      ScrollTrack     =   -1  'True
      ScrollBars      =   2
      SelectionMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton cmdShowAllBranches 
      Appearance      =   0  'Flat
      Caption         =   "Show All Branches"
      Height          =   435
      Left            =   14325
      TabIndex        =   12
      Top             =   3045
      Width           =   2565
   End
   Begin VB.CommandButton cmdMarkAll 
      Caption         =   "&Hold All"
      Height          =   315
      Left            =   14325
      TabIndex        =   10
      Top             =   1800
      Width           =   1275
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   17205
      TabIndex        =   4
      Top             =   3570
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.ComboBox cboSort 
      Height          =   315
      Left            =   14325
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1305
      Width           =   2565
   End
   Begin VB.CommandButton cmdRedisplay 
      Caption         =   "&Redisplay"
      Height          =   315
      Left            =   14325
      TabIndex        =   3
      Top             =   600
      Width           =   2565
   End
   Begin VB.ComboBox cboSupplier 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   870
      TabIndex        =   0
      Top             =   150
      Width           =   4215
   End
   Begin VB.ComboBox cboBranch 
      Height          =   315
      Left            =   6210
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   150
      Width           =   2412
   End
   Begin VB.Label Label8 
      Caption         =   "Select Remittance To Print:"
      Height          =   330
      Left            =   14355
      TabIndex        =   25
      Top             =   5490
      Width           =   2505
   End
   Begin VB.Label Label7 
      Caption         =   "Import Supplier Statement:"
      Height          =   300
      Left            =   14385
      TabIndex        =   21
      Top             =   4335
      Width           =   2280
   End
   Begin VB.Label Label6 
      Caption         =   "Blue = awaiting credit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   330
      Left            =   10875
      TabIndex        =   16
      Top             =   150
      Width           =   3840
   End
   Begin VB.Label Label5 
      Caption         =   "Red = query"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   330
      Left            =   9030
      TabIndex        =   15
      Top             =   150
      Width           =   2445
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Sort By:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   14385
      TabIndex        =   9
      Top             =   1065
      Width           =   2295
   End
   Begin VB.Label lblTotal 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      Height          =   360
      Left            =   14325
      TabIndex        =   8
      Top             =   2535
      Width           =   2565
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Current Branch Total:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   14385
      TabIndex        =   7
      Top             =   2280
      Width           =   2295
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Branch:"
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   5550
      TabIndex        =   6
      Top             =   195
      Width           =   855
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Supplier:"
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   150
      TabIndex        =   5
      Top             =   195
      Width           =   855
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Visible         =   0   'False
   End
   Begin VB.Menu mnuSave 
      Caption         =   "&Save"
      Visible         =   0   'False
   End
   Begin VB.Menu mnuClose 
      Caption         =   "&Close"
      Visible         =   0   'False
   End
End
Attribute VB_Name = "RemoveHolds"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public StatusChange As Boolean
Public NoClose As Boolean
Public SortBy As String
Public Reverse As Boolean
Public RecordChanged As Boolean

'Used by the Holds program to set column numbers in a grid

Const cDocNo = 0
Const cDocDate = 1
Const cDocType = 2
Const cDocCurr = 3
Const cVoucher = 4
Const cAmtRemaining = 5
Const cOrigAmount = 6
Const cHold = 7

Sub CalcHolds()

' clears the grid and reads all transactions from PM_TRANSACTION_OPEN for this supplier and branch
Dim SQLHolds As String
Dim rsHolds As Recordset
Dim i As Integer 'row counter
Dim DocumentType As String
Dim BranchTotal As Currency
Dim Negative As Boolean

Dim wrkCol As Long
Dim wrkOrder As String
Dim wrkAdvice As String

If cboSupplier.Text = "" Then
    MsgBox "Please select a supplier", vbInformation, "Missing Information"
    Exit Sub
End If
Screen.MousePointer = vbHourglass

' clear the grid
ClearGrid
DoEvents

' get all transactions again

'If UCase(Trim(cboBranch.Text)) = "IMPORTED FROM BCT" Then
'    SQLHolds = "SELECT * FROM PM_TRANSACTION_OPEN"
'    SQLHolds = SQLHolds & " WHERE LEFT(VCHRNMBR,3) = 'IMP'"
'    SQLHolds = SQLHolds & " AND VENDORID = '" & Left(cboSupplier, 10) & "'"
'Else
    
    If chkTesting.value = 0 Then
    SQLHolds = "SELECT * FROM PM_TRANSACTION_OPEN"
    Else
        SQLHolds = "SELECT * FROM PM20000_TEST"
    End If
    
    SQLHolds = SQLHolds & " WHERE (MID(BACHNUMB, 4, 2) = '" & Left(cboBranch, 2) & "'"
    SQLHolds = SQLHolds & " OR LEFT(DOCNUMBR,2) = '" & ConvertBranchNumbersToLetters(Left(cboBranch, 2)) & "')"
    SQLHolds = SQLHolds & " AND VENDORID = '" & Left(cboSupplier, 10) & "'"
'End If

' sort records according to sortby combo on screen before displaying
Select Case SortBy
    Case cDocNo
        SQLHolds = SQLHolds & " ORDER BY DOCNUMBR"
    Case cDocDate
        SQLHolds = SQLHolds & " ORDER BY DOCDATE, DOCNUMBR"
    Case cDocType
        SQLHolds = SQLHolds & " ORDER BY DOCTYPE, DOCNUMBR"
    Case cDocCurr
        SQLHolds = SQLHolds & " ORDER BY CURNCYID, DOCNUMBR"
    Case cVoucher
        SQLHolds = SQLHolds & " ORDER BY VCHRNMBR, DOCNUMBR"
    Case cAmtRemaining
        SQLHolds = SQLHolds & " ORDER BY CURTRXAM, DOCNUMBR"
    Case cOrigAmount
        SQLHolds = SQLHolds & " ORDER BY DOCAMNT, DOCNUMBR"
    Case cHold
        SQLHolds = SQLHolds & " ORDER BY HOLD, DOCNUMBR"
    Case Else
        SQLHolds = SQLHolds & " ORDER BY DOCNUMBR"
End Select

Set rsHolds = dbCM.OpenRecordset(SQLHolds, dbOpenDynaset, dbSeeChanges) 'dbSQLPassThrough
If rsHolds.BOF And rsHolds.EOF Then
    If IsNumeric(Left(cboBranch.Text, 2)) Then
        MsgBox "Sorry, no records could be found for " & Mid(cboSupplier.Text, 13) & " for the " & Mid(Trim(cboBranch.Text), 5) & " Branch"
    Else
        MsgBox "Sorry, no BCT Imported records could be found for " & Mid(cboSupplier.Text, 13)
    End If
    Screen.MousePointer = vbNormal
    Exit Sub
End If
rsHolds.MoveLast

' set number of rows in the grid
grdHolds.Rows = rsHolds.RecordCount + 1

' display each transaction as a grid line
rsHolds.MoveFirst
i = 0
With rsHolds
    Do While Not .EOF
        i = i + 1
        grdHolds.Row = i
        grdHolds.Col = cDocNo
        grdHolds.Text = !docnumbr
        
        If InStr(1, !docnumbr, "/") = 0 Then
        wrkOrder = Trim(!docnumbr)
        wrkAdvice = ""
        Else
            wrkOrder = Trim(Left(!docnumbr, InStr(1, !docnumbr, "/") - 1))
            wrkAdvice = Trim(Mid(!docnumbr, InStr(1, !docnumbr, "/") + 1))
        End If
        DoEvents
        
        grdHolds.Col = cDocDate
        grdHolds.Text = !docdate
        grdHolds.Col = cDocType
        Negative = False
        Select Case !doctype
            Case "1"
                DocumentType = "INV"
            Case "2"
                DocumentType = "Finance Charge"
            Case "3"
                DocumentType = "MISC"
            Case "4"
                DocumentType = "RETURN"
                Negative = True
            Case "5"
                DocumentType = "CN"
                Negative = True
            Case "6"
                DocumentType = "PMT"
                Negative = True
        End Select
        grdHolds.Text = DocumentType
        grdHolds.Col = cDocCurr
        grdHolds.Text = !CurncyID
        grdHolds.Col = cVoucher
        grdHolds.Text = Trim(!VCHRNMBR)
        grdHolds.Col = cAmtRemaining
        grdHolds.Text = Format(!CURTRXAM, "Currency")
        If !hold = 0 Then
            If Negative = True Then
                BranchTotal = BranchTotal - grdHolds.Text
            Else
                BranchTotal = BranchTotal + grdHolds.Text
            End If
        End If
        grdHolds.Col = cOrigAmount
        grdHolds.Text = Format(!docamnt, "Currency")
        grdHolds.Col = cHold
        If !hold = 1 Then 'held
            grdHolds.Text = "Yes"
        Else
            grdHolds.Text = "No"
        End If
        
        
        
        
        'HIGHLIGHT INVOICE QUERIES
        If wrkOrder <> "" Or wrkAdvice <> "" Then
        Dim rsCheckForQuery As ADODB.Recordset
        Dim ColourCol As Long
        
        'debug.print wrkOrder & " - " & wrkAdvice
        
        Set rsCheckForQuery = New ADODB.Recordset
        Set rsCheckForQuery.ActiveConnection = TMBInvConnection
        qsql = "SELECT * FROM invoice_query_head"
        qsql = qsql & " WHERE Branch <> 'X'"
        If wrkOrder <> "" Then qsql = qsql & " AND OrderNo = '" & wrkOrder & "'"
        If wrkAdvice <> "" Then qsql = qsql & " AND SupInvAdvice = '" & wrkAdvice & "'"
        qsql = qsql & " AND Inactive = 0"
        rsCheckForQuery.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
            If rsCheckForQuery.EOF And rsCheckForQuery.BOF Then
            Else
                For wrkCol = 0 To grdHolds.Cols - 1
                    grdHolds.Col = wrkCol
                    If Left(rsCheckForQuery!Resolution, 8) = "Awaiting" Then
                    grdHolds.CellForeColor = vbBlue 'AWAITING CREDIT
                    grdHolds.CellFontBold = True
                    Else
                        grdHolds.CellForeColor = vbRed 'QUERY
                        grdHolds.CellFontBold = True
                    End If
                Next wrkCol
            End If
        End If
        
        
        
        .MoveNext
    Loop
End With

' show total unheld on screen
Screen.MousePointer = vbNormal
lblTotal = "£" & Format(BranchTotal, "#,##0.00")

End Sub

Private Sub MarkAll(Held As Boolean)
Dim rsMarkAll As Recordset
Dim sqlMarkAll As String

If UCase(Trim(cboBranch.Text)) = "IMPORTED FROM BCT" Then
    sqlMarkAll = "SELECT * FROM PM_TRANSACTION_OPEN"
    sqlMarkAll = sqlMarkAll & " WHERE LEFT(VCHRNMBR,3) = 'IMP'"
    sqlMarkAll = sqlMarkAll & " AND VENDORID = '" & Left(cboSupplier, 10) & "'"
Else
    sqlMarkAll = "SELECT * FROM PM_TRANSACTION_OPEN"
    sqlMarkAll = sqlMarkAll & " LEFT JOIN TMBInv.dbo.invoice_query_head as iq ON DOCNUMBR = TRIM(iq.OrderNo) + '/' + TRIM(iq.SupInvAdvice) "
    sqlMarkAll = sqlMarkAll & " WHERE (MID(BACHNUMB, 4, 2) = '" & Left(cboBranch, 2) & "'"
    sqlMarkAll = sqlMarkAll & " OR LEFT(DOCNUMBR,2) = '" & ConvertBranchNumbersToLetters(Left(cboBranch, 2)) & "')"
    sqlMarkAll = sqlMarkAll & " AND VENDORID = '" & Left(cboSupplier, 10) & "'"
    sqlMarkAll = sqlMarkAll & " AND (iq.Inactive = 1 OR iq.Inactive IS NULL)"
End If
Select Case SortBy
    Case cDocNo
        sqlMarkAll = sqlMarkAll & " ORDER BY DOCNUMBR"
    Case cDocDate
        sqlMarkAll = sqlMarkAll & " ORDER BY DOCDATE, DOCNUMBR"
    Case cDocType
        sqlMarkAll = sqlMarkAll & " ORDER BY DOCTYPE, DOCNUMBR"
    Case cDocCurr
        sqlMarkAll = sqlMarkAll & " ORDER BY CURNCYID, DOCNUMBR"
    Case cVoucher
        sqlMarkAll = sqlMarkAll & " ORDER BY VCHRNMBR, DOCNUMBR"
    Case cAmtRemaining
        sqlMarkAll = sqlMarkAll & " ORDER BY CURTRXAM, DOCNUMBR"
    Case cOrigAmount
        sqlMarkAll = sqlMarkAll & " ORDER BY DOCAMNT, DOCNUMBR"
    Case cHold
        sqlMarkAll = sqlMarkAll & " ORDER BY HOLD, DOCNUMBR"
    Case Else
        sqlMarkAll = sqlMarkAll & " ORDER BY DOCNUMBR"
End Select

Set rsMarkAll = dbCM.OpenRecordset(sqlMarkAll, dbOpenDynaset, dbSeeChanges)
If rsMarkAll.BOF And rsMarkAll.EOF Then
    If IsNumeric(Left(cboBranch.Text, 2)) Then
        MsgBox "Sorry, no records could be found for " & Mid(cboSupplier.Text, 13) & " for the " & Mid(Trim(cboBranch.Text), 5) & " Branch"
    Else
        MsgBox "Sorry, no BCT Imported records could be found for " & Mid(cboSupplier.Text, 13)
    End If
    Screen.MousePointer = vbNormal
    Exit Sub
End If
With rsMarkAll
    .MoveLast
    .MoveFirst
    Do While Not .EOF
        .Edit
        !hold = CBool(Held)
        If Held = True Then
            !hold = 1 'set all records for this branch and supplier to held status
        Else
            !hold = 0 'set all records for this branch and supplier to held status
        End If
        .Update
        .MoveNext
    Loop
End With
'Now recalculate the grid to display the correct values based on the now held status!
CalcHolds

End Sub

Private Sub cboBranch_Click()

CalcHolds

End Sub

Private Sub cboSupplier_Click()

Dim rsSupRem As ADODB.Recordset
Dim strTestString As String

If cboBranch <> "" Then cboBranch_Click

If chkTesting.value = 0 Then
strTestString = ""
Else
    strTestString = "_TEST"
End If
DoEvents

'FILL THE PREVIOUS REMITTANCE IMPORTS
Set rsSupRem = New ADODB.Recordset
qsql = "SELECT DISTINCT REMMONTH, REMYEAR FROM supplier_remittance" & strTestString
qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
qsql = qsql & " ORDER BY REMYEAR DESC, REMMONTH DESC"
rsSupRem.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

cboSupRem.Clear
DoEvents

cboSupRem.AddItem ""
DoEvents

Do While Not rsSupRem.EOF
    cboSupRem.AddItem Format(LlunNo(rsSupRem!REMMONTH), "00") & " / " & Format(LlunNo(rsSupRem!REMYEAR), "00")
    DoEvents
    rsSupRem.MoveNext
Loop
DoEvents

End Sub

Private Sub chkTesting_Click()

If DBUser <> "SEJ" Then
chkTesting.value = 0
Exit Sub
End If

End Sub

Private Sub cmdClose_Click()

mnuClose_Click

End Sub

Private Sub cmdMarkAll_Click()

gridbranch.Visible = False
DoEvents

'mark all records as held (true)
MarkAll True
DoEvents

End Sub

Private Sub cmdRedisplay_Click()

gridbranch.Visible = False
DoEvents

For i = 0 To grdHolds.Cols - 1
    grdHolds.Row = 0
    grdHolds.Col = i
    If Trim(cboSort) = Trim(grdHolds.Text) Then
        Select Case i
            Case 0
                SortBy = cDocNo
            Case 1
                SortBy = cDocDate
            Case 2
                SortBy = cDocType
            Case 3
                SortBy = cDocCurr
            Case 4
                SortBy = cVoucher
            Case 5
                SortBy = cAmtRemaining
            Case 6
                SortBy = cOrigAmount
            Case 7
                SortBy = cHold
        End Select
        Exit For
    End If
Next i
DoEvents

CalcHolds
DoEvents

End Sub

Private Sub cmdSave_Click()
mnuSave_Click
End Sub

Private Sub cmdGrid_Click()
Dim i As Integer
Dim MyLabel As Label

MsgBox "Not yet converted", , "Sorry"
'Screen.MousePointer = vbHourglass
'Load frmBookCodes

' appears to be highlighting the current branch in red

'With frmBookCodes
'    If Trim(.Book1.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book1.FontSize = .Book1.FontSize + 2
'        .Cheque1.FontSize = .Cheque1.FontSize + 2
'        .Book1.ForeColor = vbRed
'        .Cheque1.ForeColor = vbRed
'    ElseIf Trim(.Book2.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book2.FontSize = .Book2.FontSize + 2
'        .Cheque2.FontSize = .Cheque2.FontSize + 2
'        .Book2.ForeColor = vbRed
'        .Cheque2.ForeColor = vbRed
'    ElseIf Trim(.Book3.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book3.FontSize = .Book3.FontSize + 2
'        .Cheque3.FontSize = .Cheque3.FontSize + 2
'        .Book3.ForeColor = vbRed
'        .Cheque3.ForeColor = vbRed
'    ElseIf Trim(.Book4.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book4.FontSize = .Book4.FontSize + 2
'        .Cheque4.FontSize = .Cheque4.FontSize + 2
'        .Book4.ForeColor = vbRed
'        .Cheque4.ForeColor = vbRed
'    ElseIf Trim(.Book5.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book5.FontSize = .Book5.FontSize + 2
'        .Cheque5.FontSize = .Cheque5.FontSize + 2
'        .Book5.ForeColor = vbRed
'        .Cheque5.ForeColor = vbRed
'    ElseIf Trim(.Book6.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book6.FontSize = .Book6.FontSize + 2
'        .Cheque6.FontSize = .Cheque6.FontSize + 2
'        .Book6.ForeColor = vbRed
'        .Cheque6.ForeColor = vbRed
'    ElseIf Trim(.Book7.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book7.FontSize = .Book7.FontSize + 2
'        .Cheque7.FontSize = .Cheque7.FontSize + 2
'        .Book7.ForeColor = vbRed
'        .Cheque7.ForeColor = vbRed
'    ElseIf Trim(.Book8.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book8.FontSize = .Book8.FontSize + 2
'        .Cheque8.FontSize = .Cheque8.FontSize + 2
'        .Book8.ForeColor = vbRed
'        .Cheque8.ForeColor = vbRed
'    ElseIf Trim(.Book9.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book9.FontSize = .Book9.FontSize + 2
'        .Cheque9.FontSize = .Cheque9.FontSize + 2
'        .Book9.ForeColor = vbRed
'        .Cheque9.ForeColor = vbRed
'    ElseIf Trim(.Book10.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book10.FontSize = .Book10.FontSize + 2
'        .Cheque10.FontSize = .Cheque10.FontSize + 2
'        .Book10.ForeColor = vbRed
'        .Cheque10.ForeColor = vbRed
'    ElseIf Trim(.Book11.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book11.FontSize = .Book11.FontSize + 2
'        .Cheque11.FontSize = .Cheque11.FontSize + 2
'        .Book11.ForeColor = vbRed
'        .Cheque11.ForeColor = vbRed
'    ElseIf Trim(.Book12.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book12.FontSize = .Book12.FontSize + 2
'        .Cheque12.FontSize = .Cheque12.FontSize + 2
'        .Book12.ForeColor = vbRed
'        .Cheque12.ForeColor = vbRed
'    ElseIf Trim(.Book13.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book13.FontSize = .Book13.FontSize + 2
'        .Cheque13.FontSize = .Cheque13.FontSize + 2
'        .Book13.ForeColor = vbRed
'        .Cheque13.ForeColor = vbRed
 '   ElseIf Trim(.Book14.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
 '       .Book14.FontSize = .Book14.FontSize + 2
'        .Cheque14.FontSize = .Cheque14.FontSize + 2
'        .Book14.ForeColor = vbRed
'        .Cheque14.ForeColor = vbRed
'    ElseIf Trim(.Book15.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book15.FontSize = .Book15.FontSize + 2
'        .Cheque15.FontSize = .Cheque15.FontSize + 2
'        .Book15.ForeColor = vbRed
'        .Cheque15.ForeColor = vbRed
'    ElseIf Trim(.Book16.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book16.FontSize = .Book16.FontSize + 2
'        .Cheque16.FontSize = .Cheque16.FontSize + 2
 '       .Book16.ForeColor = vbRed
'        .Cheque16.ForeColor = vbRed
'    ElseIf Trim(.Book17.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book17.FontSize = .Book17.FontSize + 2
'        .Cheque17.FontSize = .Cheque17.FontSize + 2
'        .Book17.ForeColor = vbRed
'        .Cheque17.ForeColor = vbRed
 '   ElseIf Trim(.Book18.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book18.FontSize = .Book18.FontSize + 2
'        .Cheque18.FontSize = .Cheque18.FontSize + 2
'        .Book18.ForeColor = vbRed
'        .Cheque18.ForeColor = vbRed
'    ElseIf Trim(.Book19.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book19.FontSize = .Book19.FontSize + 2
'        .Cheque19.FontSize = .Cheque19.FontSize + 2
'        .Book19.ForeColor = vbRed
'        .Cheque19.ForeColor = vbRed
'    ElseIf Trim(.Book20.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
 '       .Book20.FontSize = .Book20.FontSize + 2
'        .Cheque20.FontSize = .Cheque20.FontSize + 2
'        .Book20.ForeColor = vbRed
'       .Cheque20.ForeColor = vbRed
'    ElseIf Trim(.Book21.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book21.FontSize = .Book21.FontSize + 2
'        .Cheque21.FontSize = .Cheque21.FontSize + 2
'        .Book21.ForeColor = vbRed
'        .Cheque21.ForeColor = vbRed
'    ElseIf Trim(.Book22.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book22.FontSize = .Book22.FontSize + 2
'        .Cheque22.FontSize = .Cheque22.FontSize + 2
'        .Book22.ForeColor = vbRed
'        .Cheque22.ForeColor = vbRed
'    ElseIf Trim(.Book23.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book23.FontSize = .Book23.FontSize + 2
'        .Cheque23.FontSize = .Cheque23.FontSize + 2
'        .Book23.ForeColor = vbRed
'        .Cheque23.ForeColor = vbRed
'    ElseIf Trim(.Book24.Caption) = ConvertBranchNumbersToLetters(Left(Trim(cboBranch.Text), 2)) Then
'        .Book24.FontSize = .Book24.FontSize + 2
'        .Cheque24.FontSize = .Cheque24.FontSize + 2
'        .Book24.ForeColor = vbRed
'        .Cheque24.ForeColor = vbRed
'    End If
'    .Show vbModal
'End With
End Sub

Private Sub cmdShowAllBranches_Click()
Dim intActiveBranchCount As Integer
Dim curChequeTotal As Currency

intActiveBranchCount = 0
curChequeTotal = 0

' set number of gridbranch rows
For i = 1 To UBound(branchNumbers_array)
    If branchActive_array(i) Then intActiveBranchCount = intActiveBranchCount + 1
Next i
gridbranch.Rows = intActiveBranchCount + 2 ' add 1 for headings and 1 for the total row

' set gridbranch Headings
gridbranch.Row = 0

gridbranch.Col = 0
gridbranch.ColWidth(0) = 800
gridbranch.ColAlignment(1) = 1
gridbranch = "Branch"

gridbranch.Col = 1
gridbranch.ColWidth(1) = 1410
gridbranch.ColAlignment(1) = 7
gridbranch = "Cheque"

' the third column holds branch numbers
gridbranch.Col = 2
gridbranch.ColWidth(2) = 1

For i = 1 To UBound(branchNumbers_array)
  
  ' add active branches to gridbranch
  
  If branchActive_array(i) Then
    
    gridbranch.Row = gridbranch.Row + 1
    
    gridbranch.Col = 0
    If Trim(branchLetters_array(i)) = "RE" Then
    gridbranch = "WN"
    Else
        gridbranch = Trim(branchLetters_array(i))
    End If
    
    gridbranch.Col = 1
    
    ' get invoice total for this branch
    
    If chkTesting.value = 0 Then
    qsql = "SELECT SUM(CURTRXAM) AS TotalInvoices FROM PM_TRANSACTION_OPEN"
    Else
        qsql = "SELECT SUM(CURTRXAM) AS TotalInvoices FROM PM20000_TEST"
    End If
    
    qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
    
    If branchNumbers_array(i) = "30" Then
    qsql = qsql & " AND (LEFT(DOCNUMBR,2) = 'RE'"
    qsql = qsql & " OR LEFT(DOCNUMBR,2) = 'WN')"
    Else
        qsql = qsql & " AND LEFT(DOCNUMBR,2) = '" & branchLetters_array(i) & "'"
    End If
    
    qsql = qsql & " AND HOLD = 0"
    qsql = qsql & " AND (DOCTYPE = 1 OR DOCTYPE = 2 OR DOCTYPE = 3)"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
    
    gridbranch = 0
    If rsTemp.BOF And rsTemp.EOF Then
        ' no invoices found
    Else
        If Not IsNull(rsTemp!TotalInvoices) Then
            gridbranch = rsTemp!TotalInvoices
            curChequeTotal = curChequeTotal + rsTemp!TotalInvoices
        End If
    End If
    
    ' get credits this branch
    If chkTesting.value = 0 Then
    qsql = "SELECT SUM(CURTRXAM) AS TotalCredits FROM PM_TRANSACTION_OPEN"
    Else
        qsql = "SELECT SUM(CURTRXAM) AS TotalCredits FROM PM20000_TEST"
    End If
    
    qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
    
    If branchNumbers_array(i) = "30" Then
    qsql = qsql & " AND (LEFT(DOCNUMBR,2) = 'RE'"
    qsql = qsql & " OR LEFT(DOCNUMBR,2) = 'WN')"
    Else
        qsql = qsql & " AND LEFT(DOCNUMBR,2) = '" & branchLetters_array(i) & "'"
    End If
    
    qsql = qsql & " AND HOLD = 0"
    qsql = qsql & " AND (DOCTYPE = 4 OR DOCTYPE = 5 OR DOCTYPE = 6)"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
    
    If rsTemp.BOF And rsTemp.EOF Then
        ' no credits found
    Else
        If Not IsNull(rsTemp!Totalcredits) Then
            gridbranch = gridbranch - rsTemp!Totalcredits
            curChequeTotal = curChequeTotal - rsTemp!Totalcredits
        End If
    End If
    
    gridbranch = Format(gridbranch, £dp2)
       
    gridbranch.Col = 2
    gridbranch = Trim(branchNumbers_array(i))
  
  End If
Next i
gridbranch.Row = gridbranch.Row + 1
gridbranch.Col = 0
gridbranch = "Total"

' put the totals in second col
gridbranch.Col = 1
gridbranch = Format(curChequeTotal, £dp2)

gridbranch.Visible = True
DoEvents

End Sub

Private Sub cmdSupRemPrint_Click()

Dim rsSupRem As ADODB.Recordset
Dim rsRemStat As ADODB.Recordset
Dim rsSupAdr As ADODB.Recordset
Dim lngStoreY As Long
Dim lngCol1 As Long
Dim lngCol2 As Long
Dim lngCol3 As Long
Dim lngCol4 As Long
Dim lngCol5 As Long
Dim curTotPay As Currency
Dim strTestString As String

If chkTesting.value = 0 Then
strTestString = ""
Else
    strTestString = "_TEST"
End If
DoEvents

Printer.CurrentY = 500
DoEvents

Printer.FontSize = 16
DoEvents

Printer.CurrentX = 4000
Printer.Print "REMITTANCE ADVICE"

Printer.FontSize = 8
DoEvents

Printer.Print
Printer.Print
Printer.Print

lngStoreY = Printer.CurrentY
DoEvents

'SUPPLIER ADDRESS
Set rsSupAdr = New ADODB.Recordset
qsql = "SELECT VENDNAME, VNDCNTCT, ADDRESS1, ADDRESS2, CITY, STATE, ZIPCODE FROM PM00200"
qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
rsSupAdr.Open qsql, gstrTMBConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

Printer.CurrentY = lngStoreY
Printer.CurrentX = 500
If Trim(llun(rsSupAdr!VENDNAME)) <> "" Then Printer.Print Trim(llun(rsSupAdr!VENDNAME))
Printer.CurrentX = 500
If Trim(llun(rsSupAdr!VNDCNTCT)) <> "" Then Printer.Print Trim(llun(rsSupAdr!VNDCNTCT))
Printer.CurrentX = 500
If Trim(llun(rsSupAdr!ADDRESS1)) <> "" Then Printer.Print Trim(llun(rsSupAdr!ADDRESS1))
Printer.CurrentX = 500
If Trim(llun(rsSupAdr!ADDRESS2)) <> "" Then Printer.Print Trim(llun(rsSupAdr!ADDRESS2))
Printer.CurrentX = 500
If Trim(llun(rsSupAdr!City)) <> "" Then Printer.Print Trim(llun(rsSupAdr!City))
Printer.CurrentX = 500
If Trim(llun(rsSupAdr!State)) <> "" Then Printer.Print Trim(llun(rsSupAdr!State))
Printer.CurrentX = 500
If Trim(llun(rsSupAdr!ZIPCODE)) <> "" Then Printer.Print Trim(llun(rsSupAdr!ZIPCODE))

'TAYLOR MAXWELL ADDRESS
Printer.CurrentY = lngStoreY
Printer.CurrentX = 8000
Printer.Print "Taylor Maxwell & Co Ltd"
Printer.CurrentX = 8000
Printer.Print "Taylor Maxwell House"
Printer.CurrentX = 8000
Printer.Print "The Promenade"
Printer.CurrentX = 8000
Printer.Print "Clifton"
Printer.CurrentX = 8000
Printer.Print "Bristol"
Printer.CurrentX = 8000
Printer.Print "BS8 3NW"
Printer.Print
Printer.CurrentX = 8000
Printer.Print "01179737888"
Printer.CurrentX = 8000
Printer.Print "ediinvoices@taylor.maxwell.co.uk"

Printer.Print
Printer.Print

lngStoreY = Printer.CurrentY
DoEvents

Printer.CurrentY = lngStoreY
'Printer.CurrentX = 500
'Printer.Print "Account Reference:"
'Printer.Print
Printer.CurrentX = 500
Printer.Print "Payment Date:"
Printer.Print
Printer.CurrentX = 500
Printer.Print "Taylor Maxwell Office:"

Set rsSupRem = New ADODB.Recordset
qsql = "SELECT CREATDDT FROM supplier_remittance" & strTestString
qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
qsql = qsql & " AND REMYEAR = '" & Right(cboSupRem, 4) & "'"
qsql = qsql & " AND REMMONTH = '" & Left(cboSupRem, 2) & "'"
rsSupRem.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

Printer.CurrentY = lngStoreY
'Printer.CurrentX = 2500
'Printer.Print "?"
'Printer.Print
Printer.CurrentX = 2500
Printer.Print Format(rsSupRem!CreatdDt, "DD/MM/YYYY")
Printer.Print
Printer.CurrentX = 2500
Printer.Print "All Offices"

Printer.Print
Printer.Print

Printer.CurrentX = 500
Printer.Print "We have pleasure in enclosing our payment as follows:"

Printer.Print
Printer.Print

lngCol1 = 500
lngCol2 = 3500
lngCol3 = 5500
lngCol4 = 7500
lngCol5 = 9500
DoEvents

Printer.FontBold = True
Printer.CurrentX = lngCol1
Printer.Print "";
Printer.CurrentX = lngCol2
Printer.Print "Date";
Printer.CurrentX = lngCol3
Printer.Print "Invoice Number";
Printer.CurrentX = lngCol4
Printer.Print "Query Number";
Printer.CurrentX = lngCol5
Printer.Print "Amount"
Printer.FontBold = False

Printer.Print

Set rsSupRem = New ADODB.Recordset
qsql = "SELECT SUM(AMOUNT) AS StatBal FROM supplier_remittance" & strTestString
qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
qsql = qsql & " AND REMYEAR = '" & Right(cboSupRem, 4) & "'"
qsql = qsql & " AND REMMONTH = '" & Left(cboSupRem, 2) & "'"
rsSupRem.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

Printer.FontBold = True
Printer.CurrentX = lngCol1
Printer.Print "Statement Balance";
Printer.CurrentX = lngCol5
Printer.Print Format(LlunNo(rsSupRem!StatBal), "£#,###0.00")
    curTotPay = LlunNo(rsSupRem!StatBal)
Printer.FontBold = False

Printer.Print

Printer.FontBold = True
Printer.CurrentX = lngCol1
Printer.Print "Less:"
Printer.FontBold = False

'INVOICE STATUS
Set rsRemStat = New ADODB.Recordset
qsql = "SELECT DISTINCT REMSTATUS FROM supplier_remittance" & strTestString
qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
qsql = qsql & " AND REMYEAR = '" & Right(cboSupRem, 4) & "'"
qsql = qsql & " AND REMMONTH = '" & Left(cboSupRem, 2) & "'"
qsql = qsql & " AND AMOUNT >= 0"
qsql = qsql & " AND REMSTATUS <> 'Okay'"
qsql = qsql & " ORDER BY REMSTATUS ASC"
rsRemStat.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

Do While Not rsRemStat.EOF
    If Trim(rsRemStat!REMSTATUS) = "Not Due" Then
        Set rsSupRem = New ADODB.Recordset
        qsql = "SELECT SUM(AMOUNT) AS AMOUNT FROM supplier_remittance" & strTestString
        qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
        qsql = qsql & " AND REMYEAR = '" & Right(cboSupRem, 4) & "'"
        qsql = qsql & " AND REMMONTH = '" & Left(cboSupRem, 2) & "'"
        qsql = qsql & " AND AMOUNT >= 0"
        qsql = qsql & " AND REMSTATUS = '" & Trim(rsRemStat!REMSTATUS) & "'"
        rsSupRem.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        Printer.Print
        Printer.CurrentX = lngCol1
        Printer.Print "    Invoices " & LCase(Trim(rsRemStat!REMSTATUS));
        Printer.CurrentX = lngCol5
        Printer.Print "-" & Format(LlunNo(rsSupRem!Amount), "£#,###0.00")
            curTotPay = curTotPay - LlunNo(rsSupRem!Amount)
        DoEvents
    Else
        Set rsSupRem = New ADODB.Recordset
        qsql = "SELECT DOCDATE, DOCNMBR, AMOUNT, QUERYNO FROM supplier_remittance" & strTestString
        qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
        qsql = qsql & " AND REMYEAR = '" & Right(cboSupRem, 4) & "'"
        qsql = qsql & " AND REMMONTH = '" & Left(cboSupRem, 2) & "'"
        qsql = qsql & " AND AMOUNT >= 0"
        qsql = qsql & " AND REMSTATUS = '" & Trim(rsRemStat!REMSTATUS) & "'"
        qsql = qsql & " ORDER BY DOCNMBR ASC"
        rsSupRem.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        If Not rsSupRem.EOF And Not rsSupRem.BOF Then
        Printer.Print
        Printer.CurrentX = lngCol1
        Printer.Print "    Invoices " & LCase(Trim(rsRemStat!REMSTATUS));
        End If
        
        Do While Not rsSupRem.EOF
            Printer.CurrentX = lngCol2
            Printer.Print Format(rsSupRem!docdate, "DD/MM/YYYY");
            Printer.CurrentX = lngCol3
            Printer.Print Trim(rsSupRem!DOCNMBR);
            
            Printer.CurrentX = lngCol4
            If LlunNo(rsSupRem!QueryNo) <> 0 Then
            Printer.Print Format(rsSupRem!QueryNo, "0");
            Else
                Printer.Print "";
            End If
            
            Printer.CurrentX = lngCol5
            Printer.Print "-" & Format(rsSupRem!Amount, "£#,###0.00")
                curTotPay = curTotPay - LlunNo(rsSupRem!Amount)
            DoEvents
            rsSupRem.MoveNext
        Loop
    End If
    DoEvents

    rsRemStat.MoveNext
Loop
DoEvents

Printer.Print

Printer.FontBold = True
Printer.CurrentX = lngCol1
Printer.Print "Plus:"
Printer.FontBold = False

'CREDIT STATUS
Set rsRemStat = New ADODB.Recordset
qsql = "SELECT DISTINCT REMSTATUS FROM supplier_remittance" & strTestString
qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
qsql = qsql & " AND REMYEAR = '" & Right(cboSupRem, 4) & "'"
qsql = qsql & " AND REMMONTH = '" & Left(cboSupRem, 2) & "'"
qsql = qsql & " AND AMOUNT < 0"
qsql = qsql & " AND REMSTATUS <> 'Okay'"
qsql = qsql & " ORDER BY REMSTATUS ASC"
rsRemStat.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

Do While Not rsRemStat.EOF
    If Trim(rsRemStat!REMSTATUS) = "Not Due" Then
        Set rsSupRem = New ADODB.Recordset
        qsql = "SELECT SUM(AMOUNT) AS AMOUNT FROM supplier_remittance" & strTestString
        qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
        qsql = qsql & " AND REMYEAR = '" & Right(cboSupRem, 4) & "'"
        qsql = qsql & " AND REMMONTH = '" & Left(cboSupRem, 2) & "'"
        qsql = qsql & " AND AMOUNT < 0"
        qsql = qsql & " AND REMSTATUS = '" & Trim(rsRemStat!REMSTATUS) & "'"
        rsSupRem.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        Printer.Print
        Printer.CurrentX = lngCol1
        Printer.Print "    Credit Notes " & LCase(Trim(rsRemStat!REMSTATUS));
        Printer.CurrentX = lngCol5
        Printer.Print Replace(Format(LlunNo(rsSupRem!Amount), "£#,###0.00"), "-", "")
            curTotPay = curTotPay + LlunNo(rsSupRem!Amount)
        DoEvents
    Else
        Set rsSupRem = New ADODB.Recordset
        qsql = "SELECT DOCDATE, DOCNMBR, AMOUNT, QUERYNO FROM supplier_remittance" & strTestString
        qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
        qsql = qsql & " AND REMYEAR = '" & Right(cboSupRem, 4) & "'"
        qsql = qsql & " AND REMMONTH = '" & Left(cboSupRem, 2) & "'"
        qsql = qsql & " AND AMOUNT < 0"
        qsql = qsql & " AND REMSTATUS = '" & Trim(rsRemStat!REMSTATUS) & "'"
        qsql = qsql & " ORDER BY DOCNMBR ASC"
        rsSupRem.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        If Not rsSupRem.EOF And Not rsSupRem.BOF Then
        Printer.Print
        Printer.CurrentX = lngCol1
        Printer.Print "    Credit Notes " & LCase(Trim(rsRemStat!REMSTATUS));
        End If
        
        Do While Not rsSupRem.EOF
            Printer.CurrentX = lngCol2
            Printer.Print Format(rsSupRem!docdate, "DD/MM/YYYY");
            Printer.CurrentX = lngCol3
            Printer.Print Trim(rsSupRem!DOCNMBR);
            
            Printer.CurrentX = lngCol4
            If LlunNo(rsSupRem!QueryNo) <> 0 Then
            Printer.Print Format(rsSupRem!QueryNo, "0");
            Else
                Printer.Print "";
            End If
            
            Printer.CurrentX = lngCol5
            Printer.Print Replace(Format(rsSupRem!Amount, "£#,###0.00"), "-", "")
                curTotPay = curTotPay - LlunNo(rsSupRem!Amount)
            DoEvents
            rsSupRem.MoveNext
        Loop
    End If
    DoEvents

    rsRemStat.MoveNext
Loop
DoEvents

Printer.Print

Printer.FontBold = True
Printer.CurrentX = lngCol1
Printer.Print "Total Payment";
Printer.CurrentX = lngCol5
Printer.Print Format(LlunNo(curTotPay), "£#,###,0.00")
Printer.FontBold = False


Printer.EndDoc
DoEvents

End Sub

Private Sub cmdUnmarkAll_Click()

gridbranch.Visible = False
DoEvents

'mark all records as un-held (false)
MarkAll False
DoEvents

End Sub

Private Sub Form_Load()

gridbranch.Visible = False
DoEvents

' set main grid headings etc
initGrid

' set combo boxes
initCombos

'cboSupplier.SetFocus
DoEvents

End Sub

Sub initCombos()
Dim intactivebranches As Integer
Dim tst As String

' if this branch is active, add to the branch combo

For i = 1 To UBound(branchNumbers_array)
  
  If branchActive_array(i) Then
        cboBranch.AddItem Trim(branchNumbers_array(i)) & "   " & Trim(branchNames_array(i))
  End If
  
Next i

' set branch combo to current branch
' don't use listindex to stop cbobranch_click event
For i = 1 To cboBranch.ListCount
    If Left(cboBranch.List(i - 1), 2) = gstrBranchNumber Then cboBranch = cboBranch.List(i - 1)
Next i

' populate suppliers combo

If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cboSupplier.AddItem Trim(rsAllSuppliers!vendorID) & "  " & Trim(rsAllSuppliers!VENDNAME)
        rsAllSuppliers.MoveNext
    Loop
End If

' populate sort combo with the column headings from the grid

For i = 0 To grdHolds.Cols - 1
    grdHolds.Row = 0
    grdHolds.Col = i
    cboSort.AddItem grdHolds.Text
Next i
cboSort.Text = cboSort.List(0)
End Sub

Sub initGrid()

With grdHolds
   ' .Width = 9400
    .Row = 0
    
    .Col = cDocNo
    .ColWidth(.Col) = 2750
    .ColAlignment(.Col) = 1
    .Text = "Document Number"
    
    .Col = cDocDate
    .ColWidth(.Col) = 1500
    .ColAlignment(.Col) = 1
    .Text = "Date"
    
    .Col = cDocType
    .ColWidth(.Col) = 1000
    .ColAlignment(.Col) = 1
    .Text = "Type"
    
    .Col = cDocCurr
    .ColWidth(.Col) = 1500
    .ColAlignment(.Col) = 1
    .Text = "Currency ID"
    
    .Col = cVoucher
    .ColAlignment(.Col) = 5
    .ColWidth(.Col) = 2000
    .ColAlignment(.Col) = 1
    .Text = "Voucher No"
    
    .Col = cAmtRemaining
    .ColAlignment(.Col) = 5
    .ColWidth(.Col) = 1750
    .ColAlignment(.Col) = 7
    .Text = "Remaining"
    
    .Col = cOrigAmount
    .ColAlignment(.Col) = 5
    .ColWidth(.Col) = 1750
    .ColAlignment(.Col) = 7
    .Text = "Original Amount"
    
    .Col = cHold
    .ColWidth(.Col) = 1500
    .ColAlignment(.Col) = 4
    .Text = "Hold"
    
End With

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
mnuClose_Click
If StatusChange = True Then Cancel = True
StatusChange = False

End Sub

Private Sub Form_Terminate()
mnuClose_Click
End Sub

Private Sub grdHolds_DblClick()
Dim Amount As Currency
Dim DocumentType As String
Dim store_DocNo As String
Dim store_DocDate As String
Dim store_AmtRem As String
Dim store_CurTrxAmt As String
Dim store_Voucher As String
Dim store_Currency As String


If grdHolds.CellForeColor = vbRed Or grdHolds.CellForeColor = vbBlue Then
MsgBox "QUERY EXISTS!" & Chr(10) & Chr(10) & "You cannot remove a hold on an invoice with an open query.", vbCritical, "Please note...."
Exit Sub
End If


If cboBranch.Text = "" Then
    MsgBox "Please select a branch", vbInformation, "Missing Information"
    cboBranch.SetFocus
    Exit Sub
ElseIf cboSupplier.Text = "" Then
    MsgBox "Please select a supplier", vbInformation, "Missing Information"
    cboSupplier.SetFocus
    Exit Sub
End If

With grdHolds
    .Col = cDocNo
    store_DocNo = Trim(.Text)
    .Col = cDocDate
    store_DocDate = Trim(.Text)
    .Col = cAmtRemaining
    store_AmtRem = Trim(.Text)
    .Col = cOrigAmount
    store_CurTrxAmt = Trim(.Text)
    .Col = cVoucher
    store_Voucher = Trim(.Text)
    .Col = cDocCurr
    store_Currency = Trim(.Text)
    .Col = cDocType
    DocumentType = .Text
    .Col = cAmtRemaining
    Select Case DocumentType
        Case "INV", "Finance Charge", "MISC"
            Amount = .Text
        Case "RETURN", "CN", "PMT"
            Amount = -1 * (.Text)
    End Select
    StatusChange = True
    .Col = cHold
    If .Text = "Yes" Then 'was held so make unheld (was 1 so make 0)
        .Text = "No"
        ChangeStatus store_DocNo, store_Voucher, store_DocDate, store_Currency, DocumentType, store_AmtRem, store_CurTrxAmt, "UnHold"
        If RecordChanged = True Then lblTotal = lblTotal + Amount
    ElseIf .Text = "No" Then 'was unheld so make held (was 0 so make 1)
        .Text = "Yes"
        ChangeStatus store_DocNo, store_Voucher, store_DocDate, store_Currency, DocumentType, store_AmtRem, store_CurTrxAmt, "Hold"
        If RecordChanged = True Then lblTotal = lblTotal - Amount
    End If
End With
lblTotal = "£" & Format(lblTotal, "#,##0.00")
End Sub

Sub ChangeStatus(DocNo As String, Voucher As String, docdate As String, Currncy As String, doctype As String, AmtRem As String, CurTrxAmt As String, DoWhat As String)
Dim ChangeSQL As String
Dim rsChange As Recordset

On Error GoTo ChangeError
RecordChanged = False

ChangeSQL = "SELECT * FROM PM_TRANSACTION_OPEN"
ChangeSQL = ChangeSQL & " WHERE DOCNUMBR = '" & DocNo & "'"
ChangeSQL = ChangeSQL & " AND VCHRNMBR = '" & Voucher & "'"
ChangeSQL = ChangeSQL & " AND DOCDATE = #" & Format(docdate, "mm/dd/yyyy") & "#"
ChangeSQL = ChangeSQL & " AND CURNCYID = '" & Currncy & "'"

Select Case doctype
    Case "INV"
        ChangeSQL = ChangeSQL & " AND DOCTYPE = " & 1
    Case "Finance Charge"
        ChangeSQL = ChangeSQL & " AND DOCTYPE = " & 2
    Case "MISC"
        ChangeSQL = ChangeSQL & " AND DOCTYPE = " & 3
    Case "RETURN"
        ChangeSQL = ChangeSQL & " AND DOCTYPE = " & 4
    Case "CN"
        ChangeSQL = ChangeSQL & " AND DOCTYPE = " & 5
    Case "PMT"
        ChangeSQL = ChangeSQL & " AND DOCTYPE = " & 6
End Select
If DoWhat = "UnHold" Then
    ChangeSQL = ChangeSQL & " AND HOLD = 1" 'Held now so look for that (1)
ElseIf DoWhat = "Hold" Then
    ChangeSQL = ChangeSQL & " AND HOLD = 0" 'Unheld now so look for that (0)
End If

Set rsChange = dbCM.OpenRecordset(ChangeSQL, dbOpenDynaset, dbSeeChanges)
With rsChange
    If .BOF And .EOF Then GoTo ChangeError
    .MoveLast
    .MoveFirst
    If .RecordCount <> 1 Then GoTo ChangeError
    .Edit
    If DoWhat = "UnHold" Then
        !hold = 0 'set to Held Status
    ElseIf DoWhat = "Hold" Then
        !hold = 1 'set to Held Status
    End If
    !ModifDt = Format(Now, gconstDDMMYYYY)
    !MDFUSRID = Trim(DBUser)
    .Update
End With
RecordChanged = True
Exit Sub
ChangeError:
MsgBox "Sorry but it has not been possible to change the status of this record", vbCritical, "Please see IT"
RecordChanged = False
End Sub

Private Sub grdHolds_GotFocus()

gridbranch.Visible = False
DoEvents

End Sub

Private Sub mnuClose_Click()

    Unload Me

End Sub

Private Sub cmdGetSup_Click()
On Error GoTo CheckError

Dim Excel As Excel.Application
Dim SpreadsheetConnection As ADODB.Connection
Dim rsSpreadsheet As ADODB.Recordset

'If DBUser <> "SEJ" Then
'MsgBox "NOT AVAILABLE!" & Chr(10) & Chr(10) & "This is still under development and not yet ready for genral use.", vbExclamation, "Please note...."
'Exit Sub
'End If

If cboSupplier.ListIndex <= 0 Then
MsgBox "SUPPLIER WARNING!" & Chr(10) & Chr(10) & "You must select a supplier before continuing.", vbExclamation, "Please note...."
Exit Sub
End If

txtFilePath = ""
txtFileName = ""
DoEvents

'FIND FILE
CommonDialog1.InitDir = "\\192.168.10.3\hq\EDI Statements\" & Left(cboSupplier, 10)
CommonDialog1.FileName = "*.xlsx"
CommonDialog1.CancelError = False
CommonDialog1.Flags = cdlOFNHideReadOnly
CommonDialog1.Filter = "Excel Files (*.xls; *.xlsx; *.xlsm)|*.xls, *.xlsx"
CommonDialog1.ShowOpen
DoEvents

'IF NO FILE SELECTED THE EXIT
If CommonDialog1.FileName = "*.xls" Then Exit Sub
If CommonDialog1.FileName = "*.xlsx" Then Exit Sub

Screen.MousePointer = 11
DoEvents

'STORE THE FILE PATH & NAME
txtFilePath = Replace(CommonDialog1.FileName, CommonDialog1.FileTitle, "")
txtFileName = CommonDialog1.FileTitle
DoEvents

If InStr(1, txtFileName, " ") <> 0 Then
MsgBox "FILE NAME ERROR!" & Chr(10) & Chr(10) & "The statement name CANNOT contain spaces, please remove them and try again.", vbExclamation, "Please note...."
Exit Sub
''COPY THE FILE AND REMOVE SPACES
'FileCopy txtFilePath & txtFileName, txtFilePath & Replace(txtFileName, " ", "")
''DELETE THE ORIGINAL FILE AND LEAVE THE ONE WITHOUT SPACES
'Kill txtFilePath & txtFileName
''UPDATE THE FILE NAME STORE
'txtFileName = Replace(txtFileName, " ", "")
End If
DoEvents

If InStr(1, txtFileName, "-") <> 0 Then
MsgBox "FILE NAME ERROR!" & Chr(10) & Chr(10) & "The statement name CANNOT contain special characters (e.g. - # ] { ), please remove them and try again.", vbExclamation, "Please note...."
Exit Sub
''COPY THE FILE AND REMOVE SPACES
'FileCopy txtFilePath & txtFileName, txtFilePath & Replace(txtFileName, "-", "")
''DELETE THE ORIGINAL FILE AND LEAVE THE ONE WITHOUT SPACES
'Kill txtFilePath & txtFileName
''UPDATE THE FILE NAME STORE
'txtFileName = Replace(txtFileName, "-", "")
End If
DoEvents

If InStr(1, Replace(Replace(txtFileName, ".xlsx", ""), ".xls", ""), ".") <> 0 Then
MsgBox "FILE NAME ERROR!" & Chr(10) & Chr(10) & "The statement name CANNOT contain full stops, please remove them and try again.", vbExclamation, "Please note...."
Exit Sub
''COPY THE FILE AND REMOVE SPACES
'FileCopy txtFilePath & txtFileName, txtFilePath & Replace(Replace(txtFileName, ".", ""), "xlsx", ".xlsx")
''DELETE THE ORIGINAL FILE AND LEAVE THE ONE WITHOUT SPACES
'Kill txtFilePath & txtFileName
''UPDATE THE FILE NAME STORE
'txtFileName = Replace(Replace(txtFileName, ".", ""), "xlsx", ".xlsx")
End If
DoEvents

'CONVERT EXCEL SPREADSHEET TO CSV
Set Excel = New Excel.Application
'Excel.Visible = True
Excel.DisplayAlerts = False
Excel.Workbooks.Open txtFilePath & txtFileName
If Right(txtFileName, 4) = "xlsx" Then
Excel.ActiveWorkbook.SaveAs FileName:=Replace(txtFilePath & txtFileName, ".xlsx", ".csv"), FileFormat:=xlCSVMSDOS, CreateBackup:=False
Else
    If Right(txtFileName, 4) = "xlsm" Then
    Excel.ActiveWorkbook.SaveAs FileName:=Replace(Replace(txtFilePath & txtFileName, ".xlsm", ".csv"), " ", ""), FileFormat:=xlCSVMSDOS, CreateBackup:=False
    Else
        Excel.ActiveWorkbook.SaveAs FileName:=Replace(Replace(txtFilePath & txtFileName, ".xls", ".csv"), " ", ""), FileFormat:=xlCSVMSDOS, CreateBackup:=False
    End If
End If
Excel.Workbooks.Close
Excel.Quit
DoEvents

'UPDATE THE STORED FILE PATH & NAME TO CSV
txtFileName = Replace(txtFileName, ".xlsx", ".csv")
'txtFilePath = Replace(CommonDialog1.FileName, ".xlsx", ".csv")
'txtFileName = Replace(CommonDialog1.FileTitle, ".xlsx", ".csv")
'txtFilePath = Replace(txtFilePath, txtFileName, "") 'Remove the filename from the path
DoEvents

'###############################################################################
'Computer\HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Jet\4.0\Engines\Text
'Set "ImportMixedTypes" to "Text"
'###############################################################################

'OPEN SPREADSHEET CONNECTION
Set SpreadsheetConnection = CreateObject("ADODB.connection")
SpreadsheetConnection.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & txtFilePath & ";Extended Properties=""Text;HDR=No;IMEX=1;"";"
DoEvents

'OPEN SPREADSHEET AS RECORDSET
Set rsSpreadsheet = CreateObject("ADODB.Recordset")
rsSpreadsheet.Open "Select * FROM [" & txtFileName & "]", SpreadsheetConnection, adOpenDynamic, adLockOptimistic, adCmdText
DoEvents

'CHECK IF THE SPREADHSEET IS EMPTY
With rsSpreadsheet
    If .EOF Then
    MsgBox "No lines found in this spreadsheet"
    Exit Sub
    End If
.MoveFirst
End With

rsSpreadsheet.Close
SpreadsheetConnection.Close
DoEvents

Screen.MousePointer = 1
DoEvents

Exit Sub

CheckError:

If ERR = 3265 Then
ERR.Clear
Resume Next
Else
    MsgBox ERR & " - " & ERR.Description
End If

End Sub

Private Sub cmdImpSup_Click()
On Error GoTo CheckError

Dim SpreadsheetConnection As ADODB.Connection
Dim rsSpreadsheet As ADODB.Recordset
Dim rsPM20000 As ADODB.Recordset
Dim rsCheckForQuery As ADODB.Recordset
Dim rsPM30200 As ADODB.Recordset
Dim rsPM10000 As ADODB.Recordset
Dim rsUpdateSupRem As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long
Dim strOrder As String
Dim strAdvice As String

Dim strVENDORID As String
Dim strDOCTYPE As String
Dim datDOCDATE As Date
Dim datDUEDATE As Date
Dim curAMOUNT As Currency
Dim strDOCNMBR As String
Dim intREMMONTH As Integer
Dim intREMYEAR As Integer
Dim intInvNoField As Integer

Dim intRemoveDuplicate As Integer
Dim curTempAmount As Currency
Dim strTestString As String

'If DBUser <> "SEJ" Then
'MsgBox "NOT AVAILABLE!" & Chr(10) & Chr(10) & "This is still under development and not yet ready for genral use.", vbExclamation, "Please note...."
'Exit Sub
'End If

If cboSupplier.ListIndex <= 0 Then
MsgBox "SUPPLIER WARNING!" & Chr(10) & Chr(10) & "You must select a supplier before continuing.", vbExclamation, "Please note...."
Exit Sub
End If

If txtFilePath = "" Then Exit Sub
If txtFileName = "" Then Exit Sub
DoEvents

intRemoveDuplicate = 0
DoEvents

If chkTesting.value = 0 Then
strTestString = ""
Else
    strTestString = "_TEST"
End If
DoEvents

Screen.MousePointer = 11
DoEvents


'###############################################################################
'Computer\HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Jet\4.0\Engines\Text
'Set "ImportMixedTypes" to "Text"
'###############################################################################


'OPEN SPREADSHEET CONNECTION
Set SpreadsheetConnection = CreateObject("ADODB.connection")
SpreadsheetConnection.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & txtFilePath & ";Extended Properties=""Text;HDR=No;IMEX=1;"";"
DoEvents


'OPEN SPREADSHEET AS RECORDSET
Set rsSpreadsheet = CreateObject("ADODB.Recordset")
rsSpreadsheet.Open "Select * FROM [" & txtFileName & "]", SpreadsheetConnection, adOpenDynamic, adLockOptimistic, adCmdText
DoEvents


'CHECK IF THE SPREADHSEET IS EMPTY
With rsSpreadsheet
    If .EOF Then
    MsgBox "No lines found in this spreadsheet"
    Exit Sub
    End If
.MoveFirst
End With


'OPEN THE RECORDSET FOR STORING RESULTS
Set rsUpdateSupRem = New ADODB.Recordset
qsql = "SELECT * FROM supplier_remittance" & strTestString
qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
qsql = qsql & " AND REMMONTH = '" & Month(Now) & "'"
qsql = qsql & " AND REMYEAR = '" & Year(Now) & "'"
rsUpdateSupRem.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If Not rsUpdateSupRem.EOF And Not rsUpdateSupRem.BOF Then
    Do While Not rsUpdateSupRem.EOF
    rsUpdateSupRem.Delete
    rsUpdateSupRem.Requery
    Loop
End If


'PUT ALL EXISTING RECORDS ON HOLD
Set rsPM20000 = New ADODB.Recordset
qsql = "SELECT * FROM PM20000" & strTestString
qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
rsPM20000.Open qsql, gstrTMBConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

'debug.print rsPM20000.RecordCount

Do While Not rsPM20000.EOF
    rsPM20000!hold = 1
    rsPM20000.Update
    DoEvents
    
    rsPM20000.MoveNext
    DoEvents
Loop
DoEvents

rsPM20000.Close
DoEvents

'Clear all the stored variables
strVENDORID = ""
strDOCTYPE = ""
datDOCDATE = "01/01/1900"
datDUEDATE = "01/01/1900"
curAMOUNT = 0
strDOCNMBR = ""
intREMMONTH = 0
intREMYEAR = 0
intInvNoField = 0
DoEvents

rsSpreadsheet.MoveFirst
DoEvents


'FIND START ROW - EXCLUDE ALL HEADERS ETC.
Do While Not rsSpreadsheet.EOF
    Debug.Print rsSpreadsheet.Fields(1).value
    If rsSpreadsheet.Fields(0).value = "Customer" Or rsSpreadsheet.Fields(0).value = "Customer Desc" Or rsSpreadsheet.Fields(1).value = "Ref" Then  'Forterra, Michelmersh
    rsSpreadsheet.MoveNext
    Exit Do
    End If
    rsSpreadsheet.MoveNext
Loop
DoEvents

Select Case Left(cboSupplier, 10)
    Case "FORTER0001"
        intInvNoField = 8
    Case "MICHEL0001"
        intInvNoField = 2
    Case Else
        intInvNoField = 0
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select


'LOOP THROUGH SUPPLIER STATEMENT
Do While Not rsSpreadsheet.EOF
    'Check invoice number column and if not blank then proceed, this may need to be supplier specific, currently 7 works for both michelmersh and forterra
    If Trim(llun(rsSpreadsheet.Fields(intInvNoField))) <> "" Then
        'Store variables for use later
        Select Case Left(cboSupplier, 10)
            Case "FORTER0001"
                strVENDORID = Left(cboSupplier, 10)
                strDOCTYPE = Trim(llun(rsSpreadsheet.Fields(3)))
                datDOCDATE = Trim(LlunDt(rsSpreadsheet.Fields(4)))
                datDUEDATE = Trim(LlunDt(rsSpreadsheet.Fields(5)))
                curAMOUNT = Trim(LlunNo(rsSpreadsheet.Fields(6)))
                strDOCNMBR = Replace(Replace(Trim(llun(rsSpreadsheet.Fields(8))), "558330", "55830"), "570000", "57000")
                intREMMONTH = Month(Now)
                intREMYEAR = Year(Now)
            Case "MICHEL0001"
                strVENDORID = Left(cboSupplier, 10)
                strDOCTYPE = Trim(llun(rsSpreadsheet.Fields(17)))
                datDOCDATE = Trim(LlunDt(rsSpreadsheet.Fields(5)))
                datDUEDATE = Trim(LlunDt(rsSpreadsheet.Fields(13)))
                curAMOUNT = Trim(LlunNo(rsSpreadsheet.Fields(21)))
                strDOCNMBR = Trim(llun(rsSpreadsheet.Fields(2)))
                intREMMONTH = Month(Now)
                intREMYEAR = Year(Now)
            Case Else
                strVENDORID = ""
                strDOCTYPE = ""
                datDOCDATE = "01/01/1900"
                datDUEDATE = "01/01/1900"
                curAMOUNT = 0
                strDOCNMBR = ""
                intREMMONTH = 0
                intREMYEAR = 0
                MsgBox "FATAL ERROR!"
                Exit Sub
        End Select
        DoEvents
        
        If strDOCNMBR = "546956" Then
        Debug.Print strDOCNMBR
        End If
        
        'INVOICE NOT YET DUE -------------------------------------------------------------------------------------------------------------------------------------------------------------
        'If the due date is a later month then add to the grid, later to be stored in the database
        If DateDiff("m", Now, datDUEDATE) >= 1 Then
        'debug.print DateDiff("m", Now, datDUEDATE)
        rsUpdateSupRem.AddNew
        rsUpdateSupRem!vendorID = strVENDORID
        rsUpdateSupRem!doctype = strDOCTYPE
        rsUpdateSupRem!docdate = datDOCDATE
        rsUpdateSupRem!duedate = datDUEDATE
        rsUpdateSupRem!Amount = curAMOUNT
        rsUpdateSupRem!DOCNMBR = strDOCNMBR
        rsUpdateSupRem!REMMONTH = intREMMONTH
        rsUpdateSupRem!REMYEAR = intREMYEAR
        rsUpdateSupRem!REMSTATUS = "Not Due"
        rsUpdateSupRem!QueryNo = 0
        rsUpdateSupRem!CreatdDt = Now
        rsUpdateSupRem!CreatdBy = DBUser
        rsUpdateSupRem.Update
        DoEvents
        GoTo NextItem
        End If
        
        
        'INVOICE ALREADY PAID ------------------------------------------------------------------------------------------------------------------------------------------------------------
        'If the invoice has already been paid then add it to the grid, later to be stored in the database
        Set rsPM30200 = New ADODB.Recordset
        qsql = "SELECT * FROM PM30200"
        qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
        qsql = qsql & " AND (LEFT(VCHRNMBR, " & Len(strDOCNMBR) & ") = '" & strDOCNMBR & "'"
        qsql = qsql & " OR RIGHT(DOCNUMBR, " & Len(strDOCNMBR) & ") = '" & strDOCNMBR & "'"
        qsql = qsql & " OR LEFT(RTRIM(VCHRNMBR), " & Len("RM" & strDOCNMBR) & ") = 'RM" & strDOCNMBR & "'"
        qsql = qsql & " OR LEFT(RTRIM(VCHRNMBR), " & Len("RM/" & strDOCNMBR) & ") = 'RM/" & strDOCNMBR & "')"
        rsPM30200.Open qsql, gstrTMBConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        If Not rsPM30200.EOF And Not rsPM30200.BOF Then
        rsUpdateSupRem.AddNew
        rsUpdateSupRem!vendorID = strVENDORID
        rsUpdateSupRem!doctype = strDOCTYPE
        rsUpdateSupRem!docdate = datDOCDATE
        rsUpdateSupRem!duedate = datDUEDATE
        rsUpdateSupRem!Amount = curAMOUNT
        rsUpdateSupRem!DOCNMBR = strDOCNMBR
        rsUpdateSupRem!REMMONTH = intREMMONTH
        rsUpdateSupRem!REMYEAR = intREMYEAR
        rsUpdateSupRem!REMSTATUS = "History"
        rsUpdateSupRem!QueryNo = 0
        rsUpdateSupRem!CreatdDt = Now
        rsUpdateSupRem!CreatdBy = DBUser
        rsUpdateSupRem.Update
        DoEvents
        GoTo NextItem
        End If
        DoEvents
        
        
        'INVOICE STILL BEING PROCESSED ------------------------------------------------------------------------------------------------------------------------------------------------------
        'If the invoice has already been paid then add it to the grid, later to be stored in the database
        Set rsPM10000 = New ADODB.Recordset
        qsql = "SELECT * FROM PM10000"
        qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
        qsql = qsql & " AND (LEFT(VCHRNMBR, " & Len(strDOCNMBR) & ") = '" & strDOCNMBR & "'"
        qsql = qsql & " OR RIGHT(DOCNUMBR, " & Len(strDOCNMBR) & ") = '" & strDOCNMBR & "'"
        qsql = qsql & " OR LEFT(RTRIM(VCHRNMBR), " & Len("RM" & strDOCNMBR) & ") = 'RM" & strDOCNMBR & "'"
        qsql = qsql & " OR LEFT(RTRIM(VCHRNMBR), " & Len("RM/" & strDOCNMBR) & ") = 'RM/" & strDOCNMBR & "')"
        rsPM10000.Open qsql, gstrTMBConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        If Not rsPM10000.EOF And Not rsPM10000.BOF Then
        rsUpdateSupRem.AddNew
        rsUpdateSupRem!vendorID = strVENDORID
        rsUpdateSupRem!doctype = strDOCTYPE
        rsUpdateSupRem!docdate = datDOCDATE
        rsUpdateSupRem!duedate = datDUEDATE
        rsUpdateSupRem!Amount = curAMOUNT
        rsUpdateSupRem!DOCNMBR = strDOCNMBR
        rsUpdateSupRem!REMMONTH = intREMMONTH
        rsUpdateSupRem!REMYEAR = intREMYEAR
        rsUpdateSupRem!REMSTATUS = "Work"
        rsUpdateSupRem!QueryNo = 0
        rsUpdateSupRem!CreatdDt = Now
        rsUpdateSupRem!CreatdBy = DBUser
        rsUpdateSupRem.Update
        DoEvents
        GoTo NextItem
        End If
        DoEvents
        
        
        'INVOICE READY TO PAID -----------------------------------------------------------------------------------------------------------------------------------------------------------
        'Search for the invoice in the open items table
        Set rsPM20000 = New ADODB.Recordset
        qsql = "SELECT * FROM PM20000" & strTestString
        qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
        qsql = qsql & " AND (LEFT(RTRIM(VCHRNMBR), " & Len(strDOCNMBR) & ") = '" & strDOCNMBR & "'"
        qsql = qsql & " OR RIGHT(RTRIM(DOCNUMBR), " & Len(strDOCNMBR) & ") = '" & strDOCNMBR & "'"
        qsql = qsql & " OR LEFT(RTRIM(VCHRNMBR), " & Len("RM" & strDOCNMBR) & ") = 'RM" & strDOCNMBR & "'"
        qsql = qsql & " OR LEFT(RTRIM(VCHRNMBR), " & Len("RM/" & strDOCNMBR) & ") = 'RM/" & strDOCNMBR & "')"
        rsPM20000.Open qsql, gstrTMBConnection, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        If rsPM20000.EOF And rsPM20000.BOF Then
        
        
        
            'INVOICE NOT ENTERED INTO PM20000 BUT DOES HAVE QUERY
            'Search the invoice query table for a match, if found these must not be taken off hold, they are added to the grid, later to be stored in the database
            Set rsCheckForQuery = New ADODB.Recordset
            Set rsCheckForQuery.ActiveConnection = TMBInvConnection
            qsql = "SELECT * FROM invoice_query_head"
            qsql = qsql & " WHERE Branch <> 'X'"
            qsql = qsql & " AND (SupInvInvoice = '" & strDOCNMBR & "'"
            qsql = qsql & " OR SupInvCredit = '" & strDOCNMBR & "')"
            qsql = qsql & " AND Inactive = 0"
            rsCheckForQuery.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
            DoEvents
                If rsCheckForQuery.EOF And rsCheckForQuery.BOF Then
                Set rsCheckForQuery = New ADODB.Recordset
                Set rsCheckForQuery.ActiveConnection = TMBInvConnection
                qsql = "SELECT * FROM invoice_query_head"
                qsql = qsql & " WHERE Branch <> 'X'"
                qsql = qsql & " AND SupInvCredit = '" & strDOCNMBR & "'"
                'qsql = qsql & " AND Inactive = 0"
                rsCheckForQuery.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
                DoEvents
                    If Not rsCheckForQuery.EOF And Not rsCheckForQuery.BOF Then
                    rsUpdateSupRem.AddNew
                    rsUpdateSupRem!vendorID = strVENDORID
                    rsUpdateSupRem!doctype = strDOCTYPE
                    rsUpdateSupRem!docdate = datDOCDATE
                    rsUpdateSupRem!duedate = datDUEDATE
                    rsUpdateSupRem!Amount = curAMOUNT
                    rsUpdateSupRem!DOCNMBR = strDOCNMBR
                    rsUpdateSupRem!REMMONTH = intREMMONTH
                    rsUpdateSupRem!REMYEAR = intREMYEAR
                    rsUpdateSupRem!REMSTATUS = "In Query"
                    rsUpdateSupRem!QueryNo = LlunNo(rsCheckForQuery!QueryNo)
                    rsUpdateSupRem!CreatdDt = Now
                    rsUpdateSupRem!CreatdBy = DBUser
                    rsUpdateSupRem.Update
                    DoEvents
                    GoTo NextItem
                    End If
                Else
                    rsUpdateSupRem.AddNew
                    rsUpdateSupRem!vendorID = strVENDORID
                    rsUpdateSupRem!doctype = strDOCTYPE
                    rsUpdateSupRem!docdate = datDOCDATE
                    rsUpdateSupRem!duedate = datDUEDATE
                    rsUpdateSupRem!Amount = curAMOUNT
                    rsUpdateSupRem!DOCNMBR = strDOCNMBR
                    rsUpdateSupRem!REMMONTH = intREMMONTH
                    rsUpdateSupRem!REMYEAR = intREMYEAR
                    rsUpdateSupRem!REMSTATUS = "In Query"
                    rsUpdateSupRem!QueryNo = LlunNo(rsCheckForQuery!QueryNo)
                    rsUpdateSupRem!CreatdDt = Now
                    rsUpdateSupRem!CreatdBy = DBUser
                    rsUpdateSupRem.Update
                    DoEvents
                    GoTo NextItem
                End If
            DoEvents
        
        
        
        
        rsUpdateSupRem.AddNew
        
TryDuplcateAgain:
        
        rsUpdateSupRem!vendorID = strVENDORID
        rsUpdateSupRem!doctype = strDOCTYPE
        rsUpdateSupRem!docdate = datDOCDATE
        rsUpdateSupRem!duedate = datDUEDATE
        rsUpdateSupRem!Amount = curAMOUNT
        rsUpdateSupRem!DOCNMBR = strDOCNMBR
        rsUpdateSupRem!REMMONTH = intREMMONTH
        rsUpdateSupRem!REMYEAR = intREMYEAR
        rsUpdateSupRem!REMSTATUS = "Not Found"
        rsUpdateSupRem!QueryNo = 0
        rsUpdateSupRem!CreatdDt = Now
        rsUpdateSupRem!CreatdBy = DBUser
        rsUpdateSupRem.Update
        DoEvents
        GoTo NextItem
        End If
        DoEvents
        
        
        'INVOICE IN QUERY ----------------------------------------------------------------------------------------------------------------------------------------------------------------
        'Store the order number and suppliers invoice number from our reference, this doesn't work on credits and debits
        If InStr(1, rsPM20000!docnumbr, "/") = 0 Then
        strOrder = Trim(rsPM20000!docnumbr)
        strAdvice = ""
        Else
            strOrder = Trim(Left(rsPM20000!docnumbr, InStr(1, rsPM20000!docnumbr, "/") - 1))
            strAdvice = Trim(Mid(rsPM20000!docnumbr, InStr(1, rsPM20000!docnumbr, "/") + 1))
        End If
        DoEvents
        
        'Search the invoice query table for a match, if found these must not be taken off hold, they are added to the grid, later to be stored in the database
        If strOrder <> "" Or strAdvice <> "" Then
        Set rsCheckForQuery = New ADODB.Recordset
        Set rsCheckForQuery.ActiveConnection = TMBInvConnection
        qsql = "SELECT * FROM invoice_query_head"
        qsql = qsql & " WHERE Branch <> 'X'"
        If strOrder <> "" Then qsql = qsql & " AND OrderNo = '" & strOrder & "'"
        If strAdvice <> "" Then qsql = qsql & " AND SupInvAdvice = '" & strAdvice & "'"
        qsql = qsql & " AND Inactive = 0"
        rsCheckForQuery.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        DoEvents
            If rsCheckForQuery.EOF And rsCheckForQuery.BOF Then
            Set rsCheckForQuery = New ADODB.Recordset
            Set rsCheckForQuery.ActiveConnection = TMBInvConnection
            qsql = "SELECT * FROM invoice_query_head"
            qsql = qsql & " WHERE Branch <> 'X'"
            qsql = qsql & " AND SupInvCredit = '" & strDOCNMBR & "'"
            'qsql = qsql & " AND Inactive = 0"
            rsCheckForQuery.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
            DoEvents
                If Not rsCheckForQuery.EOF And Not rsCheckForQuery.BOF Then
                rsUpdateSupRem.AddNew
                rsUpdateSupRem!vendorID = strVENDORID
                rsUpdateSupRem!doctype = strDOCTYPE
                rsUpdateSupRem!docdate = datDOCDATE
                rsUpdateSupRem!duedate = datDUEDATE
                rsUpdateSupRem!Amount = curAMOUNT
                rsUpdateSupRem!DOCNMBR = strDOCNMBR
                rsUpdateSupRem!REMMONTH = intREMMONTH
                rsUpdateSupRem!REMYEAR = intREMYEAR
                rsUpdateSupRem!REMSTATUS = "In Query"
                rsUpdateSupRem!QueryNo = LlunNo(rsCheckForQuery!QueryNo)
                rsUpdateSupRem!CreatdDt = Now
                rsUpdateSupRem!CreatdBy = DBUser
                rsUpdateSupRem.Update
                DoEvents
                GoTo NextItem
                End If
            Else
                rsUpdateSupRem.AddNew
                rsUpdateSupRem!vendorID = strVENDORID
                rsUpdateSupRem!doctype = strDOCTYPE
                rsUpdateSupRem!docdate = datDOCDATE
                rsUpdateSupRem!duedate = datDUEDATE
                rsUpdateSupRem!Amount = curAMOUNT
                rsUpdateSupRem!DOCNMBR = strDOCNMBR
                rsUpdateSupRem!REMMONTH = intREMMONTH
                rsUpdateSupRem!REMYEAR = intREMYEAR
                rsUpdateSupRem!REMSTATUS = "In Query"
                rsUpdateSupRem!QueryNo = LlunNo(rsCheckForQuery!QueryNo)
                rsUpdateSupRem!CreatdDt = Now
                rsUpdateSupRem!CreatdBy = DBUser
                rsUpdateSupRem.Update
                DoEvents
                GoTo NextItem
            End If
        End If
        DoEvents
        
        
        'REMOVE HOLD ---------------------------------------------------------------------------------------------------------------------------------------------------------------------
        rsPM20000!hold = 0
        rsPM20000.Update
        DoEvents
        
        rsUpdateSupRem.AddNew
        rsUpdateSupRem!vendorID = strVENDORID
        rsUpdateSupRem!doctype = strDOCTYPE
        rsUpdateSupRem!docdate = datDOCDATE
        rsUpdateSupRem!duedate = datDUEDATE
        rsUpdateSupRem!Amount = curAMOUNT
        rsUpdateSupRem!DOCNMBR = strDOCNMBR
        rsUpdateSupRem!REMMONTH = intREMMONTH
        rsUpdateSupRem!REMYEAR = intREMYEAR
        
        
        If CCur(LlunNo(curAMOUNT)) < 0 Then
        curTempAmount = 0 - CCur(LlunNo(rsPM20000!CURTRXAM))
        Else
            curTempAmount = CCur(LlunNo(rsPM20000!CURTRXAM))
        End If
        DoEvents
        
        Debug.Print curAMOUNT & " | " & curTempAmount
        If CCur(LlunNo(curAMOUNT)) <> CCur(LlunNo(curTempAmount)) Then
        rsUpdateSupRem!REMSTATUS = "Out By " & Format(CCur(LlunNo(curAMOUNT)) - CCur(LlunNo(curTempAmount)), "#,###0.00")
        Else
            rsUpdateSupRem!REMSTATUS = "Okay"
        End If
        
        rsUpdateSupRem!QueryNo = 0
        
        rsUpdateSupRem!CreatdDt = Now
        rsUpdateSupRem!CreatdBy = DBUser
        rsUpdateSupRem.Update
        DoEvents
    End If
    DoEvents
    
NextItem:
    
    intRemoveDuplicate = 0
    DoEvents
    
    rsSpreadsheet.MoveNext
    DoEvents
    
Loop

'CLOSE THE RECORDSETS
rsSpreadsheet.Close
SpreadsheetConnection.Close
DoEvents

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!"

Exit Sub

CheckError:

If ERR = 3265 Then
ERR.Clear
Resume Next
Else
    If ERR = -2147217873 Then
    intRemoveDuplicate = intRemoveDuplicate + 1
    strDOCNMBR = strDOCNMBR & "_" & intRemoveDuplicate
    GoTo TryDuplcateAgain
    Else
        MsgBox ERR & " - " & ERR.Description
    End If
End If

End Sub

Private Sub mnuSave_Click()
'MsgBox "Changes saved", , "Remove Holds"
StatusChange = False
End Sub

Sub ClearGrid()
'Dim gRow As Integer
'Dim gCol As Integer
'
'With grdHolds
'    .Rows = 2
'    For gRow = 1 To .Rows - 1
'        .Row = gRow
'        For gCol = 0 To .Cols - 1
'            .Col = gCol
'            .Text = ""
'        Next gCol
'    Next gRow
'    .Row = 1
'    .Col = 0
'End With

grdHolds.Clear
Call initGrid

lblTotal.Caption = ""
End Sub
