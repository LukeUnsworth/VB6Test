VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form AgentSchedule 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Produce Agent Schedule for "
   ClientHeight    =   8685
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   14610
   Icon            =   "AgentSchedule.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8685
   ScaleWidth      =   14610
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CheckBox chkM2orCommission 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Show M2 instead of £"
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   5160
      TabIndex        =   15
      Top             =   120
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete Unheld Lines"
      Height          =   375
      Left            =   12600
      TabIndex        =   14
      Top             =   8160
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "Show all offices"
      Height          =   375
      Left            =   10440
      TabIndex        =   13
      Top             =   120
      Width           =   1695
   End
   Begin VB.TextBox txtTotal 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   12600
      TabIndex        =   12
      Top             =   2520
      Width           =   1695
   End
   Begin VB.CommandButton cmdCommit 
      Caption         =   "Commit"
      Height          =   375
      Left            =   12600
      TabIndex        =   11
      Top             =   3000
      Width           =   1695
   End
   Begin MSFlexGridLib.MSFlexGrid gridbranch 
      Height          =   3855
      Left            =   12360
      TabIndex        =   10
      Top             =   4200
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   6800
      _Version        =   393216
      Cols            =   3
   End
   Begin MSFlexGridLib.MSFlexGrid grdHolds 
      Height          =   7455
      Left            =   120
      TabIndex        =   9
      Top             =   720
      Width           =   12135
      _ExtentX        =   21405
      _ExtentY        =   13150
      _Version        =   393216
      Cols            =   8
      Enabled         =   0   'False
   End
   Begin VB.CommandButton cmdUnmarkAll 
      Caption         =   "&UnHold All"
      Height          =   372
      Left            =   12600
      TabIndex        =   8
      Top             =   1800
      Width           =   1695
   End
   Begin VB.CommandButton cmdMarkAll 
      Caption         =   "&Hold All"
      Height          =   372
      Left            =   12600
      TabIndex        =   7
      Top             =   1200
      Width           =   1695
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   375
      Left            =   12840
      TabIndex        =   3
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.ComboBox cboSort 
      Height          =   315
      Left            =   12600
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   840
      Width           =   1695
   End
   Begin VB.CommandButton cmdRedisplay 
      Caption         =   "&Redisplay"
      Height          =   372
      Left            =   13920
      TabIndex        =   2
      Top             =   120
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cboSupplier 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1080
      TabIndex        =   0
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Sort By:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   12600
      TabIndex        =   6
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Current Total"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   12600
      TabIndex        =   5
      Top             =   2280
      Width           =   1695
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Supplier"
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   165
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
Attribute VB_Name = "AgentSchedule"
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
Const cSeqno = 1
Const cInvDate = 2
Const cOrderNo = 3
Const cDelDate = 4
Const cDesc = 5
Const cOrigAmount = 6
Const cHold = 7

Private Sub cboBranch_Click()

End Sub

Public Sub populatecboSupplier()

'  find any agent in the table with records to schedule

gboolUnloadFlag = False
Set rsAgents = New adodb.Recordset
qsql = "SELECT DISTINCT Agent FROM BPExpectedFromAgent WHERE Schedule = '0'"
qsql = qsql & " AND Branch = '" & gstrBranchNumber & "'"
rsAgents.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgents.BOF And rsAgents.EOF Then
    MsgBox "No Agents found"
    gboolUnloadFlag = True
    GoTo load_term
End If

' populate suppliers combo with the agent codes

cboSupplier.Clear
With rsAgents
.MoveFirst
Do Until .EOF
        'MsgBox Trim(!Agent)
        cboSupplier.AddItem Trim(!Agent)
        .MoveNext
Loop

Set rsAgents = Nothing

load_term:

End With
End Sub

Public Sub populateLinesGrid()
With rsAgentScheduleLines

' set number of rows in the grid
grdHolds.Rows = .RecordCount + 1

' set grid headings - different ones for Wienerberger
initGrid

' display each transaction as a grid line
.MoveFirst
grdHolds.Row = 0
txtTotal = 0
    Do While Not .EOF
        grdHolds.Row = grdHolds.Row + 1
        
        grdHolds.Col = cDocNo
        grdHolds.ColWidth(grdHolds.Col) = 1000
        grdHolds.Text = !TMInvoiceNo
        grdHolds.Col = cSeqno
        grdHolds.ColWidth(grdHolds.Col) = 300
        grdHolds.Text = !seqno
        grdHolds.Col = cInvDate
        grdHolds.ColWidth(grdHolds.Col) = 1200
        grdHolds.Text = !TMInvoiceDate
        
        grdHolds.Col = cOrderNo
        grdHolds.ColWidth(grdHolds.Col) = 1200
        grdHolds.Text = !Orderno
                
        grdHolds.Col = cDelDate
        grdHolds.ColWidth(grdHolds.Col) = 1200
        grdHolds.Text = !DeliveryDate
        grdHolds.Col = cDesc
        grdHolds.ColWidth(grdHolds.Col) = 5000
        grdHolds.Text = !Desc1
        grdHolds.Col = cOrigAmount
        grdHolds.ColWidth(grdHolds.Col) = 1200
        If chkM2orCommission <> 0 Then
            grdHolds.Text = !qty
        Else
            grdHolds.Text = Format(!AgentLineValGBP, "Currency")
        End If
        grdHolds.Col = cHold
        grdHolds.ColWidth(grdHolds.Col) = 500
        grdHolds.Text = "Yes"
        
        ' add to total field
        txtTotal = 0
        'txtTotal = CCur(txtTotal) + Format(!AgentLineValGBP, "Currency")
                
        .MoveNext
    Loop
End With

Set rsAgentScheduleLines = Nothing
End Sub

Private Sub cboSupplier_Click()


OK = False

If Trim(cboSupplier) = "WIENER0001" Then
    chkM2orCommission.Visible = True
Else
    chkM2orCommission.Visible = False
    chkM2orCommission = 0
End If

Call getAgentLinesForSchedule(cboSupplier)

If Not OK Then
    MsgBox "No records found"
    gboolUnloadFlag = True
    Exit Sub
End If

cmdCommit.Visible = True
cmdMarkAll.Visible = True
cmdUnmarkAll.Visible = True
grdHolds.Enabled = True

Call populateLinesGrid

cboSupplier.SetFocus

End Sub

Private Sub chkM2orCommission_Click()
cboSupplier_Click
End Sub


Private Sub cmdClose_Click()
mnuClose_Click
End Sub

Private Sub cmdCommit_Click()

If grdHolds.Rows = 1 Then
    MsgBox "No records available", , "Cant Commit"
    Exit Sub
End If

If CCur(txtTotal) = 0 Then
    MsgBox "Total is zero", , "Nothing to Commit"
    Exit Sub
End If

' warning
If MsgBox("Are you sure ?", vbYesNo, "Creating a Schedule for " & cboSupplier & " for " & txtTotal) = vbNo Then Exit Sub

' get next schedule number

Call getSysNos("AGENTSCHEDULE")
Call incrementSysNos("AGENTSCHEDULE")
gstrSchedule = gstrBranchLetters & Trim(rsSysNos!numval)

' update each Unheld invoice line with this schedule number

For i = 1 To grdHolds.Rows - 1
    If grdHolds.TextMatrix(i, cHold) = gconstNo Then
        ' 30/6/10 branch letters added to schedule number
        Call UpdateScheduleNumber(cboSupplier, grdHolds.TextMatrix(i, cDocNo), grdHolds.TextMatrix(i, cSeqno), gstrSchedule)
    End If
Next i

' offer to print the schedule

If MsgBox("Do you want to print it ?", vbYesNo, "Schedule number is " & gstrSchedule) = vbYes Then
    Call printSchedule(gstrSchedule)
End If

' clear the grid and repopulate supplier box etc

grdHolds.Clear
grdHolds.Rows = 0
txtTotal = 0
Call populatecboSupplier

MsgBox "Deleted OK"
Arrow

End Sub

Private Sub cmdDelete_Click()
If grdHolds.Rows = 1 Then
    MsgBox "No records available", , "Cant Delete"
    Exit Sub
End If

' warning
If MsgBox("This process is irreversible - Are you sure ?", vbYesNo, "About to Delete all Unheld lines on the screen") = vbNo Then Exit Sub
For i = 1 To grdHolds.Rows - 1
    If grdHolds.TextMatrix(i, cHold) = gconstNo Then
        ' 30/6/10 branch letters added to schedule number
        Call DeleteSchedule(cboSupplier, grdHolds.TextMatrix(i, cDocNo), grdHolds.TextMatrix(i, cSeqno))
    End If
Next i

' clear the grid and repopulate supplier box etc

grdHolds.Clear
grdHolds.Rows = 0
txtTotal = 0
Call populatecboSupplier

End Sub


Private Sub cmdMarkAll_Click()
With grdHolds
  For i = 1 To .Rows - 1
    .Col = cHold
    .Row = i
    .Text = gconstYes
  Next i
End With
txtTotal = 0
End Sub

Private Sub cmdRedisplay_Click()
gridbranch.Visible = False

For i = 0 To grdHolds.Cols - 1
    grdHolds.Row = 0
    grdHolds.Col = i
    If Trim(cboSort) = Trim(grdHolds.Text) Then
        Select Case i
            Case cDocNo
                SortBy = cDocNo
            Case cSeqno
                SortBy = cSeqno
            Case cInvDate
                SortBy = cInvDate
            Case cDelDate
                SortBy = cDelDate
            Case cDesc
                SortBy = cDesc
            
            Case cOrigAmount
                SortBy = cOrigAmount
            Case cHold
                SortBy = cHold
        End Select
        Exit For
    End If
Next i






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
gridbranch.ColWidth(0) = 600
gridbranch = "Branch"

gridbranch.Col = 1
gridbranch.ColWidth(1) = 1200
gridbranch = "Cheque"

' the third column holds branch numbers
gridbranch.Col = 2
gridbranch.ColWidth(2) = 1

For i = 1 To UBound(branchNumbers_array)
  
  ' add active branches to gridbranch
  
  If branchActive_array(i) Then
    
    gridbranch.Row = gridbranch.Row + 1
    
    gridbranch.Col = 0
    gridbranch = Trim(branchLetters_array(i))
    
    gridbranch.Col = 1
    
    ' get invoice total for this branch
    
    qsql = "SELECT SUM(CURTRXAM) AS TotalInvoices FROM PM_TRANSACTION_OPEN"
    qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
    qsql = qsql & " AND LEFT(DOCNUMBR,2) = '" & ConvertBranchNumbersToLetters(Str(branchNumbers_array(i))) & "'"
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
    
    qsql = "SELECT SUM(CURTRXAM) AS TotalCredits FROM PM_TRANSACTION_OPEN"
    qsql = qsql & " WHERE VENDORID = '" & Left(cboSupplier, 10) & "'"
    qsql = qsql & " AND LEFT(DOCNUMBR,2) = '" & ConvertBranchNumbersToLetters(Str(branchNumbers_array(i))) & "'"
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

End Sub

Private Sub cmdUnmarkAll_Click()
txtTotal = 0
With grdHolds
  For i = 1 To .Rows - 1
    
    .Row = i
    .Col = cOrigAmount
    txtTotal = CCur(txtTotal) + CCur(.Text)
    .Col = cHold
    .Text = gconstNo
  Next i
End With

End Sub

Private Sub Command1_Click()
cmdCommit.Visible = False
cmdMarkAll.Visible = False
cmdUnmarkAll.Visible = False
If cboSupplier.ListIndex = -1 Then
    MsgBox "Please choose a supplier"
    Exit Sub
End If
Call getAllAgentLinesToSchedule(cboSupplier)
Call populateLinesGrid
End Sub

Private Sub Form_Activate()
If gboolUnloadFlag Then Unload Me
End Sub

Private Sub Form_Load()

Me.Caption = Me.Caption & gstrBranchName

gridbranch.Visible = False

If DBUser = "RXG" Or DBUser = "ADD" Then cmdDelete.Visible = True

Call populatecboSupplier



load_term:

End Sub

Sub initCombos()
Dim intactivebranches As Integer
Dim tst As String

      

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
    .ColWidth(.Col) = 1000
    .Text = "Invoice "
    
    .Col = cSeqno
    .ColWidth(.Col) = 300
    .Text = "Inv line"
    
    .Col = cInvDate
    .ColWidth(.Col) = 1200
    .Text = "Inv Date"
    
    .Col = cOrderNo
    .ColWidth(.Col) = 1200
    .Text = "Order"
    
    .Col = cDelDate
    .ColWidth(.Col) = 1200
    .Text = "Del Date"
    
    .Col = cDesc
    .ColAlignment(.Col) = 5
    .ColWidth(.Col) = 5000
    .Text = "Description"
    
    .Col = cOrigAmount
    .ColAlignment(.Col) = 5
    .ColWidth(.Col) = 1200
    If chkM2orCommission <> 0 Then
        .Text = "m2"
    Else
        .Text = "Commission"
    End If
    
    .Col = cHold
    .ColWidth(.Col) = 500
    .Text = "Hold"
    
End With

End Sub
Public Sub printSchedule(Schedule As String)

Dim curCommissionTotal As Currency
Dim curQtyTotal As Currency
Dim strAgent As String

' use next 2 strings to set max length for printing

Dim strSite As String * 70
Dim strDesc As String * 40

eggTimer

' get schedule lines for this schedule number

Call getAgentLinesBySchedule(Schedule)
If Not OK Then
    MsgBox Schedule, , "Cant find schedule lines"
    Exit Sub
End If

If Not printwanted(vbPRORLandscape) Then Exit Sub

Column1 = 500
Column2 = Column1 + 800
Column3 = Column2 + 800
Column4 = Column3 + 1200
Column5 = Column4 + 6500
Column6 = Column5 + 800
Column7 = Column6 + 4000
column8 = Column7
Column9 = column8 + 1100


curCommissionTotal = 0
curQtyTotal = 0


courier (7)
With rsAgentScheduleLines

strAgent = !Agent

Printer.Print
Printer.CurrentX = Column1
Printer.Print !Agent & "      ";
Call getSupplier(!Agent)
If OK Then
    Printer.Print rsSupplier!VENDNAME;
End If
Printer.CurrentX = Column7
Printer.Print "Date printed ";
Printer.Print Format(Now, "dd/mm/yy")

Printer.Print
Printer.CurrentX = Column1
Printer.FontBold = True
Printer.Print "Schedule No " & Trim(!Schedule);
Printer.FontBold = False
Printer.CurrentX = Column7
Printer.Print "Printed by " & DBUser & " ";
Printer.Print Format(Now, "hh:mm")
Printer.Print

    Printer.CurrentX = Column1
    Printer.Print "Invoice";
    Printer.CurrentX = Column2
    Printer.Print "  Date";
    Printer.CurrentX = Column3
    Printer.Print "TM Order";
    Printer.CurrentX = Column4
    Printer.Print "Site";
    Printer.CurrentX = Column5
    Printer.Print "Qty";
    Printer.CurrentX = Column6
    Printer.Print "Description";
    If Trim(!Agent) = "WIENER0001" Then
        ' dont show commission rate and commission
    Else
        Printer.CurrentX = Column7
        Printer.Print "Rate";
        Printer.CurrentX = column8
        'Printer.Print "BP";
        Printer.CurrentX = Column9 - 300
        Printer.Print "Commission";
    End If
    Printer.Print
    Printer.Print
    
' process all lines for this schedule
    
Do Until .EOF

    ' get order for site code
    
    Call getOrderHeader(!Orderno)
    If Not OK Then
        MsgBox !Orderno, , "Cant find order"
        Exit Sub
    End If

    Printer.CurrentX = Column1
    Printer.Print !TMInvoiceNo;
    Printer.CurrentX = Column2
    Printer.Print Format(!TMInvoiceDate, gconstDDMMYY);
    Printer.CurrentX = Column3
    Printer.Print Trim(!Orderno) & "/" & Trim(!Line);
    Printer.CurrentX = Column4
    strSite = Trim(rsSopHeadeR!siteadd1) & ", " & Trim(rsSopHeadeR!siteadd2) & ", " & Trim(rsSopHeadeR!siteadd3) & ", " & Trim(rsSopHeadeR!siteadd4)
    Printer.Print strSite;
    Printer.CurrentX = Column5
    Printer.Print !qty;
    Printer.CurrentX = Column6
    strDesc = !Desc1
    Printer.Print strDesc;
    If Trim(!Agent) = "WIENER0001" Then
        Printer.CurrentX = Column7
        Printer.Print Format(!AgentGBP, dp2) & "/" & Trim(!AgentPer);
        Printer.CurrentX = column8
        'Printer.Print Format(!BPTheoLineValGBP - !AgentLineValGBP, dp2);
        Printer.CurrentX = Column9
        Printer.Print Format(!AgentLineValGBP, dp2);
    Else
        Printer.CurrentX = Column7
        Printer.Print Format(!AgentGBP, dp2) & "/" & Trim(!AgentPer);
        Printer.CurrentX = column8
        'Printer.Print Format(!BPTheoLineValGBP - !AgentLineValGBP, dp2);
        Printer.CurrentX = Column9
        Printer.Print Format(!AgentLineValGBP, dp2);
        
    End If
    Printer.Print
    
    curCommissionTotal = curCommissionTotal + !AgentLineValGBP
    curQtyTotal = curQtyTotal + !qty
    
    .MoveNext
Loop

Printer.Print
If Trim(strAgent) = "WIENER0001" Then
    Printer.CurrentX = Column5
    Printer.Print Format(curQtyTotal, dp2);
End If
    Printer.CurrentX = Column9 - 200
    Printer.Print Format(curCommissionTotal, dp2);

Printer.EndDoc
MsgBox "Printed OK", , "Schedule " & Schedule
Arrow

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

With grdHolds
    
    .Col = cHold
    If .Text = gconstYes Then 'was held so make unheld (was 1 so make 0)
        .Text = gconstNo
        txtTotal = CCur(txtTotal) + CCur(grdHolds.TextMatrix(grdHolds.Row, cOrigAmount))
    ElseIf .Text = gconstNo Then 'was unheld so make held (was 0 so make 1)
        .Text = gconstYes
        txtTotal = CCur(txtTotal) - CCur(grdHolds.TextMatrix(grdHolds.Row, cOrigAmount))
    End If
End With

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
        !HOLD = 0 'set to Held Status
    ElseIf DoWhat = "Hold" Then
        !HOLD = 1 'set to Held Status
    End If
    !modifdt = Format(Now, gconstDDMMYYYY)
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
End Sub

Private Sub mnuClose_Click()

    Unload Me

End Sub

Private Sub mnuSave_Click()
'MsgBox "Changes saved", , "Remove Holds"
StatusChange = False
End Sub

Sub ClearGrid()
Dim gRow As Integer
Dim gCol As Integer

With grdHolds
    .Rows = 2
    For gRow = 1 To .Rows - 1
        .Row = gRow
        For gCol = 0 To .Cols - 1
            .Col = gCol
            .Text = ""
        Next gCol
    Next gRow
    .Row = 1
    .Col = 0
End With
txtTotal = 0
End Sub
