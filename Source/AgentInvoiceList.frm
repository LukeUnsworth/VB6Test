VERSION 5.00
Begin VB.Form AgentInvoiceList 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "List Agent Invoices"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   8490
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2640
      TabIndex        =   4
      Top             =   7920
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print Invoice"
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   7920
      Width           =   1575
   End
   Begin VB.ListBox lstSchedules 
      Appearance      =   0  'Flat
      Height          =   7050
      Left            =   240
      TabIndex        =   2
      Top             =   720
      Width           =   4095
   End
   Begin VB.ComboBox cboSupplier 
      Height          =   315
      Left            =   960
      TabIndex        =   1
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Supplier"
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "AgentInvoiceList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public Sub populatecboSupplier()

'  find any agent in the table with invoices

gboolUnloadFlag = False
Set rsAgents = New ADODB.Recordset
qsql = "SELECT DISTINCT Agent FROM BPExpectedFromAgent WHERE AgentInvoiceNo <> '0'"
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
        cboSupplier.AddItem Trim(!Agent)
        .MoveNext
Loop

Set rsAgents = Nothing

load_term:

End With
End Sub

Public Sub printAgentInvoice(Invoice As String)

Dim curCommissionTotal As Currency
Dim curQtyTotal As Currency
Dim strAgent As String

' use next 2 strings to set max length for printing

Dim strSite As String * 70
Dim strDesc As String * 40

' get schedule lines for this invoice

Call getAgentLinesByInvoice(Invoice)
If Not OK Then
    MsgBox Invoice, , "Cant find invoice"
    Exit Sub
End If

If Not printwanted(vbPRORLandscape) Then Exit Sub

Column1 = 500
Column2 = Column1 + 800
Column3 = Column2 + 1000
Column4 = Column3 + 1000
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
Printer.Print "Invoice ";
Printer.FontBold = True
Printer.Print Trim(Invoice);
Printer.FontBold = False
Printer.Print "            Schedule No " & Trim(!Schedule);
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
    Printer.Print Trim(!Orderno);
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
MsgBox "Printed OK", , "Invoice " & Invoice

End With

End Sub

Private Sub cboSupplier_Click()

OK = False

Call getAgentInvoicesDistinct(cboSupplier)

If Not OK Then
    MsgBox "No invoices found"
    gboolUnloadFlag = True
    Exit Sub
End If

With rsAgentScheduleLines

lstSchedules.Clear

.MoveFirst

Do Until .EOF
        
        lstSchedules.AddItem Format(!AgentInvoiceDate, "dd/mm/yy") & "   " & Trim(!AgentInvoiceNo) & "  £" & AgentInvoiceTotal(!AgentInvoiceNo)
        .MoveNext
Loop

Set rsAgentScheduleLines = Nothing

End With

cboSupplier.SetFocus
End Sub


Private Sub cmdCancel_Click()
Unload Me
End Sub

Private Sub cmdPrint_Click()

If lstSchedules.ListIndex = -1 Then Exit Sub

gstrWork = Trim(Mid(lstSchedules.List(lstSchedules.ListIndex), 11))
gstrWork = UpToTheSpace(gstrWork)
Call printAgentInvoice(gstrWork)
End Sub


Private Sub Form_Activate()
If gboolUnloadFlag Then Unload Me
End Sub

Private Sub Form_Load()



Call populatecboSupplier

End Sub


