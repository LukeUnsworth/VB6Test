VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmStatements 
   Caption         =   "Statements"
   ClientHeight    =   6420
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   7845
   Icon            =   "Statements.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   7845
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtCompany 
      Height          =   285
      Left            =   1200
      TabIndex        =   13
      Top             =   1365
      Width           =   1680
   End
   Begin VB.ComboBox cboStatementDate 
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Top             =   120
      Width           =   2250
   End
   Begin VB.ComboBox cboStatementNumber 
      Height          =   315
      Left            =   5490
      TabIndex        =   1
      Top             =   120
      Width           =   2250
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Email"
      Height          =   315
      Left            =   6360
      TabIndex        =   8
      Top             =   5955
      Width           =   1335
   End
   Begin VB.ComboBox cboCustNameTo 
      Height          =   315
      Left            =   3900
      Locked          =   -1  'True
      Style           =   1  'Simple Combo
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   960
      Width           =   3825
   End
   Begin VB.ComboBox cboCustCodeTo 
      Height          =   315
      Left            =   1560
      TabIndex        =   4
      Top             =   960
      Width           =   2250
   End
   Begin MSFlexGridLib.MSFlexGrid StatementGrid 
      Height          =   4050
      Left            =   120
      TabIndex        =   7
      Top             =   1800
      Width           =   7620
      _ExtentX        =   13441
      _ExtentY        =   7144
      _Version        =   393216
      FixedCols       =   0
   End
   Begin VB.CommandButton cmdGetStatement 
      Caption         =   "Get Statement"
      Height          =   315
      Left            =   6360
      TabIndex        =   6
      Top             =   1380
      Width           =   1335
   End
   Begin VB.ComboBox cboCustCodeFrom 
      Height          =   315
      Left            =   1560
      TabIndex        =   2
      Top             =   540
      Width           =   2250
   End
   Begin VB.ComboBox cboCustNameFrom 
      Height          =   315
      Left            =   3900
      Locked          =   -1  'True
      Style           =   1  'Simple Combo
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   540
      Width           =   3825
   End
   Begin VB.Label lblStatementDate 
      Caption         =   "Statement Date:"
      Height          =   300
      Left            =   120
      TabIndex        =   12
      Top             =   165
      Width           =   1830
   End
   Begin VB.Label lblStatementNumber 
      Caption         =   "Statement Number:"
      Height          =   300
      Left            =   3945
      TabIndex        =   11
      Top             =   165
      Width           =   1830
   End
   Begin VB.Label lblToCustomerCode 
      Caption         =   "TO Customer:"
      Height          =   285
      Left            =   120
      TabIndex        =   10
      Top             =   1005
      Width           =   1515
   End
   Begin VB.Label lblCustomerCodeFrom 
      Caption         =   "FROM Customer:"
      Height          =   285
      Left            =   120
      TabIndex        =   9
      Top             =   585
      Width           =   1515
   End
End
Attribute VB_Name = "frmStatements"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public SQL As String

Private Sub StatementHeaders()

StatementGrid.Rows = 1
StatementGrid.Cols = 7

StatementGrid.Row = 0
StatementGrid.Col = 0
StatementGrid.ColWidth(0) = 1440 '1500
StatementGrid.ColAlignment(0) = 1
StatementGrid = "Date"
StatementGrid.Col = 1
StatementGrid.ColWidth(1) = 1510
StatementGrid.ColAlignment(1) = 1
StatementGrid = "Reference"
StatementGrid.Col = 2
StatementGrid.ColWidth(2) = 0 '1500
StatementGrid.ColAlignment(2) = 1
StatementGrid = "Type"
StatementGrid.Col = 3
StatementGrid.ColWidth(3) = 1440 '1500
StatementGrid.ColAlignment(3) = 7
StatementGrid = "Debit"
StatementGrid.Col = 4
StatementGrid.ColWidth(4) = 1440 '1500
StatementGrid.ColAlignment(4) = 7
StatementGrid = "Credit"
StatementGrid.Col = 5
StatementGrid.ColWidth(5) = 1440 '1500
StatementGrid.ColAlignment(5) = 7
StatementGrid = "Balance"
StatementGrid.Col = 6
StatementGrid.ColWidth(6) = 3000
StatementGrid.ColAlignment(6) = 1
StatementGrid = "Email"

End Sub

Public Sub PrintStatementHeader(ByVal WhichPrint As String)

Dim x_logo As Single
Dim branchname As String
Dim AddressIndent As Integer
Dim y As Long
Dim x As Long

AddressIndent = 1250
x_logo = Column5 + 1280

Select Case StatementCompany
    Case "TMB"
        Call getBranch(Trim(rsCustomer!salsterr))
        Call PrintLogoNEW(Trim(rsBranch!branchcd), True, False)
    Case "TMV"
        Call getBranchV(Trim(rsCustomer!salsterr))
        Call PrintLogoNEWV(Trim(rsBranch!branchcd), True, False)
    Case Else
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select
DoEvents

Printer.Print

Helvetica (24)
Printer.FontBold = True

Printer.CurrentY = 250
Printer.CurrentX = 350
If WhichPrint = "S" Then
Printer.Print "STATEMENT"
Else
    If WhichPrint = "R" Then
    Printer.Print "REMITTANCE"
    End If
End If

Call fold_marks

Helvetica (11)

If WhichPrint = "S" Then
Printer.CurrentY = 1500
Printer.CurrentX = AddressIndent
Printer.Print Trim(rsGetStatementHeaders!STMTNAME)
Printer.CurrentX = AddressIndent
Printer.Print Trim(rsGetStatementHeaders!CNTCPRSN)
Printer.CurrentX = AddressIndent
Printer.Print Trim(rsGetStatementHeaders!ADDRESS1)
Printer.CurrentX = AddressIndent
Printer.Print Trim(rsGetStatementHeaders!ADDRESS2);
Else
    If WhichPrint = "R" Then
    Printer.CurrentY = 1500
    Printer.CurrentX = 350
    Printer.Print "TO:";
    Printer.CurrentX = AddressIndent
    Printer.Print "Taylor Maxwell & Co Ltd"
    Printer.CurrentX = AddressIndent
    Printer.Print "Taylor Maxwell House"
    Printer.CurrentX = AddressIndent
    Printer.Print "The Promenade"
    Printer.CurrentX = AddressIndent
    Printer.Print "Clifton";
    End If
End If

Printer.FontBold = False
Printer.CurrentX = Printer.ScaleWidth - logos.picTMB.Width + 450 - 250
Printer.Print "Account:";
Printer.CurrentX = Printer.ScaleWidth - logos.picTMB.Width + 450 + 750 '1500
Printer.Print Trim(rsCustomer!CUSTNMBR)
Printer.FontBold = True

If WhichPrint = "S" Then
Printer.CurrentX = AddressIndent
Printer.Print Trim(rsGetStatementHeaders!City)
Printer.CurrentX = AddressIndent
Printer.Print Trim(rsGetStatementHeaders!Zip);
Else
    If WhichPrint = "R" Then
    Printer.CurrentX = AddressIndent
    Printer.Print "Bristol"
    Printer.CurrentX = AddressIndent
    Printer.Print "BS8 3NW";
    End If
End If

Printer.FontBold = False
Printer.CurrentX = Printer.ScaleWidth - logos.picTMB.Width + 450 - 250
If WhichPrint = "S" Then
Printer.Print "Date:";
Else
    Printer.Print "Date:";
End If
Printer.CurrentX = Printer.ScaleWidth - logos.picTMB.Width + 450 + 750 '1500
Printer.Print Format(Now, "DD/MM/YYYY")
Printer.FontBold = True

Helvetica (9)

Printer.Print
Printer.Print

Select Case StatementCompany
    Case "TMB"
        Printer.CurrentX = 350
        Printer.Print "Please Refer Queries To:"
        Printer.FontBold = False
        Printer.CurrentX = 350
        Printer.Print "Taylor Maxwell & Co Ltd,  Taylor Maxwell House,  The Promenade,  Clifton,  Bristol,  BS8 3NW"
        Printer.CurrentX = 350
        Printer.Print "Telephone: 0117 9737888,  Fax: 0117 9239462,  Email: creditcontrol@taylor.maxwell.co.uk"
    Case "TMV"
        Printer.CurrentX = 350
        Printer.Print "Please Refer Queries To:"
        Printer.FontBold = False
        Printer.CurrentX = 350
        Printer.Print "Vobster Architectural, Unit 1, Newbury Works, Radstock, BA3 5RX"
        Printer.CurrentX = 350
        Printer.Print "Telephone: 01373 812441,  Email: sales@vobsterarchitectural.co.uk"
    Case Else
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select
DoEvents

Helvetica (10)

Printer.FontBold = True
Printer.CurrentY = 4500
Printer.Print
Printer.CurrentX = 1250
Printer.Print "Date";
Printer.CurrentX = 3200
Printer.Print "Reference";
Printer.CurrentX = 5150
Printer.Print "Debit";
Printer.CurrentX = 7100
Printer.Print "Credit";
Printer.CurrentX = 9050
Printer.Print "Balance"
Printer.Print

Printer.FontBold = False

End Sub

Public Sub GetStatementHeaders(ByVal TempCustomer As String)

Set rsGetStatementHeaders = New ADODB.Recordset
Set rsGetStatementHeaders.ActiveConnection = TMBConnection
rsGetStatementHeaders.CursorLocation = adUseClient
SQL = "SELECT * FROM RM30701"
SQL = SQL & " WHERE RNNMBR = " & cboStatementNumber
SQL = SQL & " AND CUSTNMBR = '" & TempCustomer & "'"
SQL = SQL & " ORDER BY CUSTNMBR ASC"
rsGetStatementHeaders.Open SQL, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

End Sub

Private Sub cboCustCodeFrom_Click()

cboCustNameFrom.ListIndex = cboCustCodeFrom.ListIndex

If cboCustCodeTo.ListIndex < 0 Then
cboCustCodeTo.ListIndex = cboCustCodeFrom.ListIndex
End If

If cboCustCodeFrom.ListIndex > cboCustCodeTo.ListIndex Then
cboCustCodeTo.ListIndex = cboCustCodeFrom.ListIndex
End If

End Sub

Private Sub cboCustCodeTo_Click()

cboCustNameTo.ListIndex = cboCustCodeTo.ListIndex

If cboCustCodeTo.ListIndex < cboCustCodeFrom.ListIndex Then
cboCustCodeFrom.ListIndex = cboCustCodeTo.ListIndex
End If

End Sub

Private Sub cboStatementDate_Click()

cboStatementNumber.ListIndex = cboStatementDate.ListIndex

End Sub

Private Sub cboStatementNumber_Click()

Dim rsStatementCustomers As ADODB.Recordset

Screen.MousePointer = 11
DoEvents

cboStatementDate.ListIndex = cboStatementNumber.ListIndex

Call StatementHeaders

Select Case StatementCompany
    Case "TMB"
        Set rsStatementCustomers = New ADODB.Recordset
        Set rsStatementCustomers.ActiveConnection = TMBConnection
        rsStatementCustomers.CursorLocation = adUseClient
        SQL = "SELECT DISTINCT RM00101.CUSTNMBR, RM00101.CUSTNAME "
        SQL = SQL & " FROM (RM00101"
        SQL = SQL & " INNER JOIN RM00106 ON RM00106.CUSTNMBR = RM00101.CUSTNMBR)"
        SQL = SQL & " INNER JOIN RM30701 ON RM00106.CUSTNMBR = RM30701.CUSTNMBR"
        SQL = SQL & " WHERE RM00101.INACTIVE = 0"
        SQL = SQL & " AND RM00106.Email_Type = 3"
        SQL = SQL & " AND RM00106.Email_Recipient LIKE '%@%'"
        SQL = SQL & " AND RM30701.RNNMBR = '" & cboStatementNumber & "'"
        SQL = SQL & " ORDER BY RM00101.CUSTNMBR ASC"
        rsStatementCustomers.Open SQL, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    Case "TMV"
        Set rsStatementCustomers = New ADODB.Recordset
        Set rsStatementCustomers.ActiveConnection = TMVConnection
        rsStatementCustomers.CursorLocation = adUseClient
        SQL = "SELECT DISTINCT RM00101.CUSTNMBR, RM00101.CUSTNAME "
        SQL = SQL & " FROM (RM00101"
        SQL = SQL & " INNER JOIN RM00106 ON RM00106.CUSTNMBR = RM00101.CUSTNMBR)"
        SQL = SQL & " INNER JOIN RM30701 ON RM00106.CUSTNMBR = RM30701.CUSTNMBR"
        SQL = SQL & " WHERE RM00101.INACTIVE = 0"
        SQL = SQL & " AND RM00106.Email_Type = 3"
        SQL = SQL & " AND RM00106.Email_Recipient LIKE '%@%'"
        SQL = SQL & " AND RM30701.RNNMBR = '" & cboStatementNumber & "'"
        SQL = SQL & " ORDER BY RM00101.CUSTNMBR ASC"
        rsStatementCustomers.Open SQL, gstrTMVConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    Case Else
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select
DoEvents

cboCustCodeFrom.Clear
cboCustNameFrom.Clear
cboCustCodeTo.Clear
cboCustNameTo.Clear
DoEvents

If rsStatementCustomers.EOF And rsStatementCustomers.BOF Then
cboCustCodeFrom.Enabled = False
cboCustNameFrom.Enabled = False
cboCustCodeTo.Enabled = False
cboCustNameTo.Enabled = False
GoTo FinishItOffNicely
Else
    cboCustCodeFrom.Enabled = True
    cboCustNameFrom.Enabled = True
    cboCustCodeTo.Enabled = True
    cboCustNameTo.Enabled = True
End If
DoEvents

Do While Not rsStatementCustomers.EOF
    cboCustCodeFrom.AddItem Trim(rsStatementCustomers!CUSTNMBR)
    cboCustNameFrom.AddItem Trim(rsStatementCustomers!custname)
    cboCustCodeTo.AddItem Trim(rsStatementCustomers!CUSTNMBR)
    cboCustNameTo.AddItem Trim(rsStatementCustomers!custname)
    DoEvents
    
    rsStatementCustomers.MoveNext
    DoEvents
Loop

cboCustCodeFrom.ListIndex = 0
cboCustCodeTo.ListIndex = cboCustCodeTo.ListCount - 1
DoEvents

cmdGetStatement_Click
DoEvents

FinishItOffNicely:

rsStatementCustomers.Close

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub cmdGetStatement_Click()

Dim rsGetTheLastStatement As ADODB.Recordset
Dim rsStatementTransactions As ADODB.Recordset
Dim rsStatementEmails As ADODB.Recordset
Dim StoreCustomer As String
Dim StoreCurrency As String
Dim StatementSubTotal As Currency
Dim StatementGrandTotal As Currency

StoreCustomer = ""

Screen.MousePointer = 11
StatementGrid.Redraw = False
DoEvents

Call StatementHeaders

Select Case StatementCompany
    Case "TMB"
        Set rsStatementTransactions = New ADODB.Recordset
        Set rsStatementTransactions.ActiveConnection = TMBConnection
        SQL = "SELECT DISTINCT RM30702.CUSTNMBR, RM30702.DOCDATE, RM30702.DOCNUMBR, RM30702.DOCPRFIX, RM30702.BALNCDUE"
        SQL = SQL & " FROM RM30702"
        SQL = SQL & " INNER JOIN RM00106 ON RM00106.CUSTNMBR = RM30702.CUSTNMBR"
        SQL = SQL & " WHERE RM30702.RNNMBR = " & cboStatementNumber
        If cboCustCodeFrom.ListIndex = cboCustCodeTo.ListIndex Then
        SQL = SQL & " AND RM30702.CUSTNMBR = '" & cboCustCodeFrom & "'"
        Else
            SQL = SQL & " AND RM30702.CUSTNMBR >= '" & cboCustCodeFrom & "'"
            SQL = SQL & " AND RM30702.CUSTNMBR <= '" & cboCustCodeTo & "'"
        End If
        SQL = SQL & " AND RM30702.BALNCDUE <> 0"
        SQL = SQL & " AND RM00106.Email_Type = 3"
        SQL = SQL & " AND RM00106.Email_Recipient LIKE '%@%'"
        
        'SQL = SQL & " AND SUBSTRING(RM30702.CUSTNMBR, 9, 2) = '63'"
        
        SQL = SQL & " ORDER BY RM30702.CUSTNMBR ASC, RM30702.DOCDATE ASC, RM30702.DOCNUMBR ASC"
        rsStatementTransactions.Open SQL, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    Case "TMV"
        Set rsStatementTransactions = New ADODB.Recordset
        Set rsStatementTransactions.ActiveConnection = TMVConnection
        SQL = "SELECT DISTINCT RM30702.CUSTNMBR, RM30702.DOCDATE, RM30702.DOCNUMBR, RM30702.DOCPRFIX, RM30702.BALNCDUE"
        SQL = SQL & " FROM RM30702"
        SQL = SQL & " INNER JOIN RM00106 ON RM00106.CUSTNMBR = RM30702.CUSTNMBR"
        SQL = SQL & " WHERE RM30702.RNNMBR = " & cboStatementNumber
        If cboCustCodeFrom.ListIndex = cboCustCodeTo.ListIndex Then
        SQL = SQL & " AND RM30702.CUSTNMBR = '" & cboCustCodeFrom & "'"
        Else
            SQL = SQL & " AND RM30702.CUSTNMBR >= '" & cboCustCodeFrom & "'"
            SQL = SQL & " AND RM30702.CUSTNMBR <= '" & cboCustCodeTo & "'"
        End If
        SQL = SQL & " AND RM30702.BALNCDUE <> 0"
        SQL = SQL & " AND RM00106.Email_Type = 3"
        SQL = SQL & " AND RM00106.Email_Recipient LIKE '%@%'"
        SQL = SQL & " ORDER BY RM30702.CUSTNMBR ASC, RM30702.DOCDATE ASC, RM30702.DOCNUMBR ASC"
        rsStatementTransactions.Open SQL, gstrTMVConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    Case Else
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select
DoEvents

StoreCurrency = ""
StatementSubTotal = 0
StatementGrandTotal = 0
DoEvents

Do While Not rsStatementTransactions.EOF

    If StoreCustomer = "" Then
    StatementGrid.Rows = StatementGrid.Rows + 1
    StatementGrid.Row = StatementGrid.Rows - 1
    StatementGrid.Col = 0
    StatementGrid.CellFontBold = True
    StatementGrid = UCase(Trim(rsStatementTransactions!CUSTNMBR))
    StoreCustomer = UCase(Trim(rsStatementTransactions!CUSTNMBR))
    StatementGrid.Col = 1
    StatementGrid.CellForeColor = vbWhite
    
    Select Case StatementCompany
        Case "TMB"
            StatementGrid = GetEmailAddress(UCase(Trim(rsStatementTransactions!CUSTNMBR)), 3)
        Case "TMV"
            StatementGrid = GetEmailAddressV(UCase(Trim(rsStatementTransactions!CUSTNMBR)), 3)
        Case Else
            MsgBox "FATAL ERROR!"
            Exit Sub
    End Select
    
    StoreCurrency = GetCustomersCurrencyID(StoreCustomer)
    Else
        If UCase(Trim(rsStatementTransactions!CUSTNMBR)) <> StoreCustomer Then
        StatementGrid.Rows = StatementGrid.Rows + 1
        StatementGrid.Row = StatementGrid.Rows - 1
        StatementGrid.Col = 5 '3
        StatementGrid.CellFontBold = True
            Select Case StoreCurrency
                Case "EUR"
                    StatementGrid = Format(StatementSubTotal, "€#,###0.00")
                Case "USD"
                    StatementGrid = Format(StatementSubTotal, "$#,###0.00")
                Case Else
                    StatementGrid = Format(StatementSubTotal, "£#,###0.00")
            End Select
        StatementSubTotal = 0
        StatementGrid.Rows = StatementGrid.Rows + 2
        StatementGrid.Row = StatementGrid.Rows - 1
        StatementGrid.Col = 0
        StatementGrid.CellFontBold = True
        StatementGrid = UCase(Trim(rsStatementTransactions!CUSTNMBR))
        StoreCustomer = UCase(Trim(rsStatementTransactions!CUSTNMBR))
        StatementGrid.Col = 1
        StatementGrid.CellForeColor = vbWhite
        
        Select Case StatementCompany
            Case "TMB"
                StatementGrid = GetEmailAddress(StoreCustomer, 3)
            Case "TMV"
                StatementGrid = GetEmailAddressV(StoreCustomer, 3)
            Case Else
                MsgBox "FATAL ERROR!"
                Exit Sub
        End Select

        StoreCurrency = GetCustomersCurrencyID(StoreCustomer)
        End If
    End If
    
    StatementGrid.Rows = StatementGrid.Rows + 1
    StatementGrid.Row = StatementGrid.Rows - 1
    StatementGrid.Col = 0
    StatementGrid.CellFontBold = False
    StatementGrid = Format(rsStatementTransactions!docdate, "DD/MM/YYYY")
    StatementGrid.Col = 1
    StatementGrid.CellForeColor = vbBlack
    If Len(Trim(llun(rsStatementTransactions!docnumbr))) = 0 And UCase(Trim(rsStatementTransactions!docprfix)) = "BBF" Then
    StatementGrid = "Balance B/F"
    Else
        StatementGrid = Trim(rsStatementTransactions!docnumbr)
    End If
    Select Case rsStatementTransactions!balncdue
        Case Is >= 0
            StatementGrid.Col = 2
            StatementGrid = Trim(rsStatementTransactions!docprfix)
            StatementGrid.Col = 3
                Select Case StoreCurrency
                    Case "EUR"
                        StatementGrid = Format(rsStatementTransactions!balncdue, "€#,###0.00")
                    Case "USD"
                        StatementGrid = Format(rsStatementTransactions!balncdue, "$#,###0.00")
                    Case Else
                        StatementGrid = Format(rsStatementTransactions!balncdue, "£#,###0.00")
                End Select
            StatementSubTotal = StatementSubTotal + CCur(rsStatementTransactions!balncdue)
            StatementGrandTotal = StatementGrandTotal + CCur(rsStatementTransactions!balncdue)
            StatementGrid.Col = 5
            StatementGrid.CellFontBold = False
                Select Case StoreCurrency
                    Case "EUR"
                        StatementGrid = Format(StatementSubTotal, "€#,###0.00")
                    Case "USD"
                        StatementGrid = Format(StatementSubTotal, "$#,###0.00")
                    Case Else
                        StatementGrid = Format(StatementSubTotal, "£#,###0.00")
                End Select
        Case Is < 0
            StatementGrid.Col = 2
            StatementGrid = Trim(rsStatementTransactions!docprfix)
            StatementGrid.Col = 4 '3
                Select Case StoreCurrency
                    Case "EUR"
                        StatementGrid = Format(rsStatementTransactions!balncdue, "€#,###0.00")
                    Case "USD"
                        StatementGrid = Format(rsStatementTransactions!balncdue, "$#,###0.00")
                    Case Else
                        StatementGrid = Format(rsStatementTransactions!balncdue, "£#,###0.00")
                End Select
            StatementSubTotal = StatementSubTotal + CCur(rsStatementTransactions!balncdue)
            StatementGrandTotal = StatementGrandTotal + CCur(rsStatementTransactions!balncdue)
            StatementGrid.Col = 5
            StatementGrid.CellFontBold = False
                Select Case StoreCurrency
                    Case "EUR"
                        StatementGrid = Format(StatementSubTotal, "€#,###0.00")
                    Case "USD"
                        StatementGrid = Format(StatementSubTotal, "$#,###0.00")
                    Case Else
                        StatementGrid = Format(StatementSubTotal, "£#,###0.00")
                End Select
    End Select
       
    StatementGrid.Col = 6
    StatementGrid.CellForeColor = vbWhite
    
    Select Case StatementCompany
        Case "TMB"
            StatementGrid = GetEmailAddress(UCase(Trim(rsStatementTransactions!CUSTNMBR)), 3)
        Case "TMV"
            StatementGrid = GetEmailAddressV(UCase(Trim(rsStatementTransactions!CUSTNMBR)), 3)
        Case Else
            MsgBox "FATAL ERROR!"
            Exit Sub
    End Select
    
    rsStatementTransactions.MoveNext
Loop

'If StatementGrid.Rows > 1 Then
'If Me.cboCustCodeFrom = Me.cboCustCodeTo Then
StatementGrid.Rows = StatementGrid.Rows + 1
StatementGrid.Row = StatementGrid.Rows - 1
StatementGrid.Col = 5
StatementGrid.CellFontBold = True
    Select Case StoreCurrency
        Case "EUR"
            StatementGrid = Format(StatementSubTotal, "€#,###0.00")
        Case "USD"
            StatementGrid = Format(StatementSubTotal, "$#,###0.00")
        Case Else
            StatementGrid = Format(StatementSubTotal, "£#,###0.00")
    End Select
'Else
'    StatementGrid.Rows = StatementGrid.Rows + 1
'    StatementGrid.Row = StatementGrid.Rows - 1
'    StatementGrid.Col = 5
'    StatementGrid.CellFontBold = True
'    StatementGrid = Format(StatementSubTotal, "£#,###0.00")
'    StatementGrid.Rows = StatementGrid.Rows + 2
'    StatementGrid.Row = StatementGrid.Rows - 1
'    StatementGrid.Col = 5
'    StatementGrid.CellFontBold = True
'    StatementGrid = Format(StatementGrandTotal, "£#,###0.00")
'End If
'End If

rsStatementTransactions.Close

Screen.MousePointer = 1
StatementGrid.Redraw = True
DoEvents

End Sub

Private Sub cmdPrint_Click()

Dim rsAgedPeriods As ADODB.Recordset
Dim WhichRow As Long
Dim StoreRow As Long
Dim StatementCount As Long
Dim StoreLengthCheck1 As String
Dim StoreLengthCheck2 As String
Dim StoreCustomer As String
Dim StoreEmail As String
Dim WhichPrint As String
Dim StorePaperPrinter As String
Dim TempAddress As String
Dim PrinterSelected As Boolean
Dim TempEmailBody As String

Column1 = 45
Column2 = 1100
Column3 = 2200
Column4 = 2850
Column5 = 7000
Column6 = 8110
Column7 = 9870

PrinterSelected = False
StorePaperPrinter = ""
TempEmailBody = ""

frmStatements.Enabled = False
Screen.MousePointer = 11
DoEvents

StatementCount = 0
WhichPrint = "S"

For WhichRow = 1 To StatementGrid.Rows - 1

LetsDoTheRemittance:

StatementGrid.Row = WhichRow

If Printer.CurrentY >= 13000 Then
Printer.CurrentY = 14000
Printer.CurrentX = 4500
times (11)
Printer.FontBold = True
Printer.Print "Continued On Next Page"
Printer.FontBold = False
Printer.NewPage
Call PrintStatementHeader(WhichPrint)
End If

StatementGrid.Col = 0
StoreLengthCheck1 = StatementGrid

StatementGrid.Col = 5 '3
StoreLengthCheck2 = StatementGrid

If Len(Trim(StoreLengthCheck1)) > 0 And Len(Trim(StoreLengthCheck2)) = 0 Then
StatementGrid.Col = 0
StoreCustomer = StatementGrid

StatementGrid.Col = 1

StoreEmail = StatementGrid
DoEvents

StoreRow = WhichRow

Select Case StatementCompany
    Case "TMB"
        Call getCustomer(StoreCustomer)
    Case "TMV"
        Call getCustomerV(StoreCustomer)
    Case Else
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select
DoEvents

If Not OK Then
MsgBox "Cannot find customer '" & Trim(StatementGrid.ColData(0)) & "'." & Chr(10) & Chr(10) & "Printing aborted.", vbExclamation, "Please note...."
GoTo FinishItOffNicely
End If
gstrSite1 = UCase(Trim(rsCustomer!custname))

Select Case StatementCompany
    Case "TMB"
        Call GetStatementHeaders(StoreCustomer)
    Case "TMV"
        Call getStatementHeadersV(StoreCustomer)
    Case Else
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select
DoEvents

    If Len(Trim(StoreEmail)) = 0 Then
        If PrinterSelected = False Then
        Call SelectPrinter
        If PrintOK = False Then
        GoTo FinishItOffNicely
        End If
        PrinterSelected = True
        StorePaperPrinter = Trim(Printer.DeviceName)
        Else
            Call SetPaperPrinter(StorePaperPrinter)
            DoEvents
        End If
    Else
        Call SetPrinterToBullzip
        DoEvents
            If WhichPrint = "S" Then
            Call SetupBullzip("", StoreCustomer & " (Statement)")
            DoEvents
            Else
                If WhichPrint = "R" Then
                Call SetupBullzip("", StoreCustomer & " (Remittance)")
                DoEvents
                End If
            End If
    End If

Call PrintStatementHeader(WhichPrint)

GoTo NextRow
End If

If Len(Trim(StoreLengthCheck1)) = 0 And Len(Trim(StoreLengthCheck2)) > 0 Then
Printer.FontBold = True
Printer.CurrentY = 13164
Printer.Print
Printer.CurrentX = 1250
Printer.Print "Balance Due:";
Printer.CurrentX = 9050
Printer.Print StatementGrid
Printer.Print
Printer.Print

Select Case StatementCompany
    Case "TMB"
        Printer.CurrentX = 350
        Printer.Print "FOR BACS PAYMENTS:"
        Printer.CurrentX = 350
        Printer.Print "Sort Code 20-83-91, Account 40378917"
    Case "TMV"
        Printer.CurrentX = 350
        Printer.Print "FOR BACS PAYMENTS:"
        Printer.CurrentX = 350
        Printer.Print "Sort Code 20-83-91, Account 73138410"
    Case Else
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select
DoEvents

Printer.Print

If WhichPrint = "S" Then
Printer.CurrentX = 350
Printer.Print "AGED ANALYSIS:"
Printer.CurrentX = 350
Printer.Print Trim(rsGetStatementHeaders!AGPERDSC_1);
Printer.CurrentX = 2350
Printer.Print Format(rsGetStatementHeaders!AGPERAMT_1, "£#,###0.00");
Printer.CurrentX = 4350
Printer.Print Trim(rsGetStatementHeaders!AGPERDSC_4);
Printer.CurrentX = 6350
Printer.Print Format(rsGetStatementHeaders!AGPERAMT_4, "£#,###0.00")
Printer.CurrentX = 350
Printer.Print Trim(rsGetStatementHeaders!AGPERDSC_2);
Printer.CurrentX = 2350
Printer.Print Format(rsGetStatementHeaders!AGPERAMT_2, "£#,###0.00");
Printer.CurrentX = 4350
Printer.Print Trim(rsGetStatementHeaders!AGPERDSC_5);
Printer.CurrentX = 6350
Printer.Print Format(CCur(rsGetStatementHeaders!AGPERAMT_5), "£#,###0.00")
Printer.CurrentX = 350
Printer.Print Trim(rsGetStatementHeaders!AGPERDSC_3);
Printer.CurrentX = 2350
Printer.Print Format(rsGetStatementHeaders!AGPERAMT_3, "£#,###0.00");
Else
    If WhichPrint = "R" Then
    TempAddress = ""
    If Len(Trim(rsGetStatementHeaders!CNTCPRSN)) > 0 And Len(Trim(TempAddress)) > 0 Then TempAddress = TempAddress & ", " & Trim(rsGetStatementHeaders!CNTCPRSN) Else TempAddress = TempAddress & Trim(rsGetStatementHeaders!CNTCPRSN)
    If Len(Trim(rsGetStatementHeaders!ADDRESS1)) > 0 And Len(Trim(TempAddress)) > 0 Then TempAddress = TempAddress & ", " & Trim(rsGetStatementHeaders!ADDRESS1) Else TempAddress = TempAddress & Trim(rsGetStatementHeaders!ADDRESS1)
    If Len(Trim(rsGetStatementHeaders!ADDRESS2)) > 0 And Len(Trim(TempAddress)) > 0 Then TempAddress = TempAddress & ", " & Trim(rsGetStatementHeaders!ADDRESS2) Else TempAddress = TempAddress & Trim(rsGetStatementHeaders!ADDRESS2)
    If Len(Trim(rsGetStatementHeaders!City)) > 0 And Len(Trim(TempAddress)) > 0 Then TempAddress = TempAddress & ", " & Trim(rsGetStatementHeaders!City) Else TempAddress = TempAddress & Trim(rsGetStatementHeaders!City)
    If Len(Trim(rsGetStatementHeaders!Zip)) > 0 And Len(Trim(TempAddress)) > 0 Then TempAddress = TempAddress & ", " & Trim(rsGetStatementHeaders!Zip) Else TempAddress = TempAddress & Trim(rsGetStatementHeaders!Zip)
    Printer.CurrentX = 350
    Printer.Print "FROM:";
    Printer.CurrentX = 1250
    Printer.Print Trim(rsGetStatementHeaders!STMTNAME)
    Printer.CurrentX = 1250
    Printer.FontBold = False
    Printer.Print Trim(TempAddress)
    Printer.FontBold = True
    End If
End If

Printer.CurrentY = 15660
Printer.CurrentX = Printer.ScaleWidth - logos.picTMB.Width + 450
If UCase(Trim(Mid(rsCustomer!USERDEF1, 4, 3))) = "DAY" Then
Printer.Print "TERMS: " & Left(Trim(rsCustomer!USERDEF1), 2) & " Days Nett"
Else
    Printer.Print "TERMS: " & "30 Days Nett"
End If

Printer.FontBold = False

If WhichRow > 1 Then
Printer.EndDoc
DoEvents
If WhichPrint = "S" Then
IsItThereYet:
    If Dir(Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\" & StoreCustomer & " (Statement)" & ".pdf") <> "" Or Len(Trim(StoreEmail)) = 0 Then
    WhichPrint = "R"
    WhichRow = StoreRow
    DoEvents
    GoTo LetsDoTheRemittance
    DoEvents
    Else
        DoEvents
        GoTo IsItThereYet
    End If
End If
    If Len(Trim(StoreEmail)) <> 0 Then
    
    TempEmailBody = "Dear Sir/Madam, <br> <br> Please see attached your latest statement."
    'TempEmailBody = "Dear Sir/Madam, <br> <br> Please see attached your latest statement. <br> <br> Please note our updated bank details on the attached statement."
    
    Call SendSafeEmail(StoreEmail, "", "statementscopy@taylor.maxwell.co.uk", "Statement (" & Trim(rsGetStatementHeaders!CUSTNMBR) & ")", TempEmailBody, StoreCustomer & " (Statement)", StoreCustomer & " (Remittance)", "SEND", True)
    'Call SendSafeEmail(StoreEmail, "", "", "Statement/Remittance (" & Trim(rsGetStatementHeaders!CUSTNMBR) & ")", TempEmailBody, StoreCustomer & " (Statement)", StoreCustomer & " (Remittance)", "SEND", True)
    'Call SendSafeEmail(StoreEmail, "", "documents@taylor.maxwell.co.uk", "Statement/Remittance", TempEmailBody, StoreCustomer & " (Statement)", StoreCustomer & " (Remittance)", "SEND")
    StatementCount = StatementCount + 1
    WhichPrint = "S"
    End If
End If

GoTo NextRow
End If

StatementGrid.Col = 0
Printer.CurrentX = 1250
If Len(Trim(StatementGrid)) > 0 Then Printer.Print StatementGrid;

StatementGrid.Col = 1
Printer.CurrentX = 3200
If Len(Trim(StatementGrid)) > 0 Then Printer.Print StatementGrid;

StatementGrid.Col = 3
Printer.CurrentX = 5150
If Len(Trim(StatementGrid)) > 0 Then Printer.Print StatementGrid;

StatementGrid.Col = 4
Printer.CurrentX = 7100
If Len(Trim(StatementGrid)) > 0 Then Printer.Print StatementGrid;

StatementGrid.Col = 5
Printer.CurrentX = 9050
If Len(Trim(StatementGrid)) > 0 Then Printer.Print StatementGrid

NextRow:
Next WhichRow

If Len(Trim(StorePaperPrinter)) > 0 Then Call SetPaperPrinter(StorePaperPrinter)

FinishItOffNicely:

If Len(Trim(StorePaperPrinter)) > 0 Then Call SetPaperPrinter(StorePaperPrinter)
DoEvents

frmStatements.Enabled = True
Screen.MousePointer = 1
DoEvents

If StatementCount > 0 Then
MsgBox "EMAILED STATEMENTS!" & Chr(10) & Chr(10) & StatementCount & " statement(s) have been successfully emailed, please check your Outlook sent items for details.", vbInformation, "Please note..."
End If

End Sub

Private Sub Form_Load()

Dim rsGetStatements As ADODB.Recordset

Call StatementHeaders
DoEvents

Select Case StatementCompany
    Case "TMB"
        Set rsGetStatements = New ADODB.Recordset
        Set rsGetStatements.ActiveConnection = TMBConnection
        rsGetStatements.CursorLocation = adUseClient
        SQL = "SELECT DISTINCT RNNMBR, DATE1 FROM RM30701"
        SQL = SQL & " ORDER BY RNNMBR DESC"
        rsGetStatements.Open SQL, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    Case "TMV"
        Set rsGetStatements = New ADODB.Recordset
        Set rsGetStatements.ActiveConnection = TMVConnection
        rsGetStatements.CursorLocation = adUseClient
        SQL = "SELECT DISTINCT RNNMBR, DATE1 FROM RM30701"
        SQL = SQL & " ORDER BY RNNMBR DESC"
        rsGetStatements.Open SQL, gstrTMVConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    Case Else
        MsgBox "FATAL ERROR!"
        Exit Sub
End Select
DoEvents

Do While Not rsGetStatements.EOF
    cboStatementNumber.AddItem Trim(rsGetStatements!RNNMBR)
    cboStatementDate.AddItem Format(rsGetStatements!DATE1, "dd/mm/yyyy")
    If cboStatementNumber.ListCount >= 10 Then Exit Do
    rsGetStatements.MoveNext
Loop
DoEvents

rsGetStatements.Close
DoEvents

End Sub
