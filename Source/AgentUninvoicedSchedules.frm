VERSION 5.00
Begin VB.Form AgentUninvoicedSchedules 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Uninvoiced Schedules awaiting Agent Invoice"
   ClientHeight    =   7815
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5625
   LinkTopic       =   "Form1"
   ScaleHeight     =   7815
   ScaleWidth      =   5625
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdInputAgentCredit 
      Caption         =   "Input Agent Credit"
      Height          =   495
      Left            =   120
      TabIndex        =   6
      Top             =   6600
      Width           =   2655
   End
   Begin VB.CommandButton cmdSPCredit 
      Caption         =   "Create a Credit Note to this Agents Sales Ledger Customer Account instead of an Invoice to his Purchase Account"
      Height          =   975
      Left            =   2880
      TabIndex        =   5
      Top             =   6000
      Width           =   2655
   End
   Begin VB.TextBox txtTotal 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   5400
      Width           =   5415
   End
   Begin VB.CommandButton cmdInputInvoice 
      Caption         =   "Input Agent Invoice"
      Height          =   495
      Left            =   120
      TabIndex        =   3
      Top             =   6000
      Width           =   2655
   End
   Begin VB.CommandButton l 
      Appearance      =   0  'Flat
      Caption         =   "Cancel"
      Height          =   495
      Left            =   3840
      TabIndex        =   2
      Top             =   7200
      Width           =   1695
   End
   Begin VB.CommandButton cmdRelease 
      Caption         =   "Uncommit Schedule"
      Height          =   495
      Left            =   120
      TabIndex        =   1
      Top             =   7200
      Width           =   2655
   End
   Begin VB.ListBox lstSchedules 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5280
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5415
   End
End
Attribute VB_Name = "AgentUninvoicedSchedules"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub populateLstSchedules()
Dim curTotal As Currency

' look for Uninvoiced Schedules

gboolUnloadFlag = False
Set rsAgents = New ADODB.Recordset
qsql = "SELECT DISTINCT DateScheduleProduced,Schedule, Agent FROM BPExpectedFromAgent WHERE Schedule <> '0'"
qsql = qsql & " AND AgentInvoiceNo = '0'"
rsAgents.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgents.BOF And rsAgents.EOF Then
    MsgBox "No Schedules found"
    gboolUnloadFlag = True
    GoTo term
End If

' populate suppliers combo with the agent codes

lstSchedules.Clear
With rsAgents
.MoveFirst
curTotal = 0

Do Until .EOF
        gcurWork = ScheduleTotalValue(!Schedule)
        lstSchedules.AddItem Trim(!Schedule) & " " & Format(!DateScheduleProduced, gconstDDMMYY) & " " & Trim(!Agent) & " £" & gcurWork
        curTotal = curTotal + gcurWork
        .MoveNext
Loop
txtTotal = "Total" & Space(23) & "£" & curTotal
Set rsAgents = Nothing
End With
term:
End Sub


Private Sub cmdInputAgentCredit_Click()
If lstSchedules.Text = "" Or lstSchedules.ListIndex = -1 Then
    MsgBox "Please select a schedule"
    Exit Sub
End If
' check branch is correct
If Left(lstSchedules.Text, 2) <> gstrBranchLetters Then
    MsgBox "Do you need to change branch ?", , "You can only invoice schedules for " & gstrBranchName
    Exit Sub
End If

With AgentInvoiceInput
    
    .blnIsInvoice = False
    ' display header details

    .txtSupplier = FromTheCharacter(lstSchedules.Text, " ")
    .txtSupplier = FromTheCharacter(.txtSupplier, " ")
    .txtSupplier = UpToTheSpace(.txtSupplier)
    Call getSupplier(.txtSupplier)
    If Not OK Then
        MsgBox .txtSupplier, , "Cant find customer card"
       ' Exit Sub
    End If
    .txtSupplierName = rsSupplier!VENDNAME
    .txtVATCode = rsSupplier!taxschid
    .txtVATRate = getVatRate(.txtVATCode)
    .txtPayTerms = Trim(rsSupplier!PYMTRMID)
    .txtSchedule = UpToTheSpace(lstSchedules)

    ' get all lines for this schedule into rsAgentScheduleLines

    Call getAgentLinesBySchedule(UpToTheSpace(lstSchedules))
    If Not OK Then
        MsgBox " ", , "Cant find schedule lines"
        Exit Sub
    End If
    
    ' display the lines in the list box and calculate invoice total
    
    gcurWork = 0
    Do Until rsAgentScheduleLines.EOF
        gstrWork = "Our invoice no " & rsAgentScheduleLines!TMInvoiceNo & " Commission = £" & rsAgentScheduleLines!AgentLineValGBP
        .lstSchedules.AddItem gstrWork
        gcurWork = gcurWork + rsAgentScheduleLines!AgentLineValGBP
        rsAgentScheduleLines.MoveNext
    Loop
    

    
    ' display invoice totals
    .txtLineTotal = gcurWork
    
    .Show vbModal
End With
End Sub

Private Sub cmdInputInvoice_Click()

If lstSchedules.Text = "" Or lstSchedules.ListIndex = -1 Then
    MsgBox "Please select a schedule"
    Exit Sub
End If
' check branch is correct
If Left(lstSchedules.Text, 2) <> gstrBranchLetters Then
    MsgBox "Do you need to change branch ?", , "You can only invoice schedules for " & gstrBranchName
    Exit Sub
End If

With AgentInvoiceInput
    .blnIsInvoice = True
    
    ' display header details

    .txtSupplier = FromTheCharacter(lstSchedules.Text, " ")
    .txtSupplier = FromTheCharacter(.txtSupplier, " ")
    .txtSupplier = UpToTheSpace(.txtSupplier)
    Call getSupplier(.txtSupplier)
    If Not OK Then
        MsgBox .txtSupplier, , "Cant find customer card"
       ' Exit Sub
    End If
    .txtSupplierName = rsSupplier!VENDNAME
    .txtVATCode = rsSupplier!taxschid
    .txtVATRate = getVatRate(.txtVATCode)
    .txtPayTerms = Trim(rsSupplier!PYMTRMID)
    .txtSchedule = UpToTheSpace(lstSchedules)

    ' get all lines for this schedule into rsAgentScheduleLines

    Call getAgentLinesBySchedule(UpToTheSpace(lstSchedules))
    If Not OK Then
        MsgBox " ", , "Cant find schedule lines"
        Exit Sub
    End If
    
    ' display the lines in the list box and calculate invoice total
    
    gcurWork = 0
    Do Until rsAgentScheduleLines.EOF
        gstrWork = "Our invoice no " & rsAgentScheduleLines!TMInvoiceNo & " Commission = £" & rsAgentScheduleLines!AgentLineValGBP
        .lstSchedules.AddItem gstrWork
        gcurWork = gcurWork + rsAgentScheduleLines!AgentLineValGBP
        rsAgentScheduleLines.MoveNext
    Loop
    
    ' display invoice totals
    .txtLineTotal = gcurWork
    
    
    
    .Show vbModal
End With
End Sub

Private Sub cmdRelease_Click()
If lstSchedules.Text = "" Then Exit Sub
If MsgBox("Are you sure ?", vbYesNo, "Delete Schedule " & UpToTheSpace(lstSchedules.Text)) = vbNo Then Exit Sub
Call ResetAgentSchedule(UpToTheSpace(lstSchedules.Text))
Call populateLstSchedules
End Sub

Private Sub cmdSPCredit_Click()

' This button is used when the agent doesnt send us an invoice but wants a credit against his his contra s/l account
' 6/1/2012 - Customer code must be inout manually at Wygar below until someone comes up with a smart way of working out
' an agents s/l account number from his p/l account

If lstSchedules.Text = "" Or lstSchedules.ListIndex = -1 Then
    MsgBox "Please select a schedule"
    Exit Sub
End If

' check branch is correct
If Left(lstSchedules.Text, 2) <> gstrBranchLetters Then
    MsgBox "Do you need to change branch ?", , "You can only invoice schedules for " & gstrBranchName
    Exit Sub
End If

With AgentSPCredit

    ' items on the line are schedule, Date, Agent, Amount
    
    gstrSchedule = UpToTheSpace(lstSchedules.Text)
    gstrWork = FromTheCharacter(lstSchedules.Text, " ")
    ' date is uptothespace(.txtcustomer) here
    gstrWork = FromTheCharacter(gstrWork, " ")
    .cmbCRReasons.ListIndex = 1
    
    
    .txtCustomer = UpToTheSpace(gstrWork)
   ' .txtCustomer = "WYGARC0047"
    .txtNetValue = Val(FromTheCharacter(gstrWork, "£"))
    Call getCustomer(.txtCustomer)
    If Not OK Then
        MsgBox .txtCustomer, , "Cant find customer card"
        Exit Sub
    End If
    '.txtCustomerName = rsCustomer!VENDNAME
    '.cmbTaxes = rsCustomer!taxschid
    .txtTaxRate = getVatRate(.cmbTaxes)
    '.txtPayTerms = Trim(rsCustomer!PYMTRMID)
    .txtSchedule = gstrSchedule

    
    
    .Show vbModal
End With
End Sub

Private Sub Form_Activate()
If gboolUnloadFlag Then Unload Me

End Sub

Private Sub Form_Load()
OK = False

Call populateLstSchedules



End Sub


Private Sub l_Click()
Unload Me
End Sub


Private Sub lstSchedules_DblClick()
cmdInputInvoice_Click
End Sub


