VERSION 5.00
Begin VB.Form SPInvSumm 
   Caption         =   "Print SP Summary"
   ClientHeight    =   2445
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6105
   ControlBox      =   0   'False
   Icon            =   "SPInvSumm.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2445
   ScaleWidth      =   6105
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkPrintCrs 
      Caption         =   "Include Credit Notes"
      Height          =   255
      Left            =   1440
      TabIndex        =   9
      Top             =   1650
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.CheckBox chkPrintInvs 
      Caption         =   "Include Invoices"
      Height          =   255
      Left            =   1440
      TabIndex        =   8
      Top             =   1350
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   4620
      TabIndex        =   7
      Top             =   1995
      Width           =   1335
   End
   Begin VB.CommandButton btnPrint 
      Caption         =   "&Print"
      Height          =   315
      Left            =   3165
      TabIndex        =   6
      Top             =   1995
      Width           =   1335
   End
   Begin VB.TextBox txtYear 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   1440
      TabIndex        =   5
      Top             =   960
      Width           =   975
   End
   Begin VB.TextBox txtMonth 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   1440
      TabIndex        =   4
      Top             =   540
      Width           =   975
   End
   Begin VB.ComboBox cmbCustomers 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4575
   End
   Begin VB.Label Label3 
      Caption         =   "Tax Point Year"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1005
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Tax Point Month"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   585
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Customer"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   165
      Width           =   735
   End
End
Attribute VB_Name = "SPInvSumm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rsBuyersOrder As Recordset

Private Sub btncancel_Click()
Unload SPInvSumm
End Sub

Private Sub btnPrint_Click()
On Error GoTo CheckError


'MJB changed the startup properties of the check boxes so that credit notes are NOT printed
'and invoices ALWAYS ARE printed - 03/02/2000

Dim StartDate As Date, EndDate As Date, CustomerCode As String
Screen.MousePointer = vbHourglass

' get TM branch address into rsBranch
qsql = "SELECT * FROM dbo_branchNEW WHERE branchcd='" + gstrBranchNumber + "'"
Set rsBranch = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsBranch.BOF And rsBranch.EOF Then
    MsgBox "Cannot find branch record for branch '" + gstrBranchNumber + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

If Trim(cmbCustomers) = "" Then
    MsgBox "Please select a customer", vbOKOnly, "Required Data"
    Exit Sub
End If

CustomerCode = Left(cmbCustomers, 10)

' get the customer record into rsInvPCus
'QSQL = "SELECT * FROM RM00101 WHERE custnmbr='" + Trim(CustomerCode) + "'"
'Set rsInvPCus = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
'If rsInvPCus.EOF And rsInvPCus.BOF Then
'    MsgBox "Cannot find customer '" + Trim(CustomerCode) + "' in Dynamics. Printing aborted", vbOKOnly, "Printing problem"
'    Exit Sub
'End If


' get the customer record into rsCustomer
Call getCustomer(CustomerCode)
If Not OK Then
  MsgBox Trim(CustomerCode), , "Cannot find customer"
  Exit Sub
End If

' get the customer's invoice address into rsInvPadr
qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(CustomerCode) + "' AND " & _
    "adrscode='STATEMENT'"
Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsInvPAdr.BOF And rsInvPAdr.EOF Then
    MsgBox "Cannot find 'STATEMENT' address for customer '" + Trim(CustomerCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

txtMonth = Val(txtMonth)
txtYear = Val(txtYear)

If Not IsNumeric(txtMonth) Then
MsgBox "Please enter a valid month", vbOKOnly, "Required Data"
    Exit Sub
End If

If Not IsNumeric(txtYear) Then
    MsgBox "Please enter a valid year", vbOKOnly, "Required Data"
    Exit Sub
End If

If Val(txtMonth) = 0 Or Val(txtMonth) > 12 Then
    MsgBox "Please enter a valid month", vbOKOnly, "Required Data"
    Exit Sub
End If

If Val(txtYear) = 0 Then
    MsgBox "Please enter a valid year", vbOKOnly, "Required Data"
    Exit Sub
End If
    
StartDate = "01/" + Trim(Str(txtMonth)) + "/" + Trim(Str(txtYear))

Select Case Val(txtMonth)
Case Is = 9, 4, 6, 11
    EndDate = "30/" + Trim(Str(txtMonth)) + "/" + Trim(Str(txtYear))
Case Is = 1, 3, 5, 7, 8, 9, 10, 12
    EndDate = "31/" + Trim(Str(txtMonth)) + "/" + Trim(Str(txtYear))
Case Is = 2
    If Val(txtYear) Mod 4 = 0 Then
        EndDate = "29/" + Trim(Str(txtMonth)) + "/" + Trim(Str(txtYear))
    Else
        EndDate = "28/" + Trim(Str(txtMonth)) + "/" + Trim(Str(txtYear))
    End If
End Select
btnPrint.Enabled = False

'--------------------------------------------------------------------------------

If chkPrintInvs <> 1 Then GoTo No_Invoices

' BINV/419 - summary invoice types
   
   StartDate = DateAdd("d", -1, StartDate)
   EndDate = DateAdd("d", 1, EndDate)
    
' any mods to this select statement must be repeated below at label FRED
    
    Select Case Trim(rsCustomer!BANKNAME)
    Case "SUMMARYFIRST6"
    ' summarise on first ? characters of the customer order number
        qsql = "SELECT DISTINCT left(trim(buyersorder),6) AS TheRealSiteCode FROM dbo_sidet INNER JOIN dbo_sihead ON dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
    Case "SUMMARYLAST4"
    ' Summarise on last 4 characters of the customer order number
        qsql = "SELECT DISTINCT right(trim(BuyersOrder),4) AS TheRealSiteCode FROM dbo_sidet INNER JOIN dbo_sihead ON dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
    Case "SUMMARYLAST6"
    ' Summarise on last 6 characters of the customer order number
        qsql = "SELECT DISTINCT right(trim(BuyersOrder),6) AS TheRealSiteCode FROM dbo_sidet INNER JOIN dbo_sihead ON dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
    Case Else
    ' use all of customers purchase order
        qsql = "SELECT DISTINCT trim(BuyersOrder) AS TheRealSiteCode FROM dbo_sidet INNER JOIN dbo_sihead ON dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
    End Select
    
    qsql = qsql & " WHERE dbo_sidet.Customer = '" & Trim(CustomerCode) & "'"
    qsql = qsql & " AND dbo_sihead.tminvoicedate>#" & Format(StartDate, "mm/dd/yyyy") & "#"
    qsql = qsql & " AND dbo_sihead.tminvoicedate<#" & Format(EndDate, "mm/dd/yyyy") & "#"
    Set rsBuyersOrder = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsBuyersOrder.BOF And rsBuyersOrder.EOF Then
      MsgBox "There are no invoices for the selected period and customer", vbOKOnly, "No Invoices to print"
      GoTo No_Invoices
    End If
        
    rsBuyersOrder.MoveLast
    rsBuyersOrder.MoveFirst
    
    
    With rsBuyersOrder
    ' process each buyers site reference ( many invoices )
    Do While Not .EOF
        qsql = "SELECT dbo_sihead.tminvoicedate AS InvDate,dbo_sihead.deliverydate AS dd,dbo_sidet.*"
        qsql = qsql & " FROM dbo_sidet INNER JOIN dbo_sihead ON dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
FRED:
        Select Case Trim(rsCustomer!BANKNAME)
        Case "SUMMARYFIRST6"
            qsql = qsql & " WHERE left(trim(BuyersOrder),6) = '" & !therealsitecode & "'"
        Case "SUMMARYLAST4"
            qsql = qsql & " WHERE right(trim(BuyersOrder),4) = '" & !therealsitecode & "'"
        Case "SUMMARYLAST6"
            qsql = qsql & " WHERE right(trim(BuyersOrder),6) = '" & !therealsitecode & "'"
        Case Else
            qsql = qsql & " WHERE trim(BuyersOrder) = '" & !therealsitecode & "'"
        End Select
        qsql = qsql & " AND dbo_sidet.customer='" + CustomerCode + "'"
        qsql = qsql & " AND dbo_sihead.tminvoicedate>#" + Format(StartDate, "mm/dd/yyyy") + "#"
        qsql = qsql & " AND dbo_sihead.tminvoicedate<#" + Format(EndDate, "mm/dd/yyyy") + "#"
        qsql = qsql & " ORDER BY orderno,dbo_sidet.tminvoiceno,dbo_sidet.advicenote,"
        qsql = qsql & " dbo_sidet.coff_no,dbo_sihead.deliverydate"

        Set rsSummInv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If Not (rsSummInv.BOF And rsSummInv.EOF) Then
            rsSummInv.MoveLast
            rsSummInv.MoveFirst
        End If
        
        ' store site code in global variable for printing
        strSitecode = !therealsitecode
        Call PrintSummInv
        .MoveNext
    Loop
    End With


No_Invoices:
chkPrintCrs.value = Unchecked
If chkPrintCrs = 1 Then
    CreateSummCreditData Trim(CustomerCode), CDate(StartDate), CDate(EndDate)
    If rsSummCr.EOF And rsSummCr.BOF Then
        MsgBox "There are no Credit Notes for the selected period and customer", vbOKOnly, "No Credit Notes to print"
        GoTo No_Credits
    End If
    PrintSmCr
End If

No_Credits:
Screen.MousePointer = vbNormal
Unload SPInvSumm

Exit Sub

CheckError:
If Err = 3146 Then
Resume
Else
    MsgBox Err & Err.Description
End If

End Sub

Sub CreateBuyersOrderList(CustomerCode As String, StartDate As Date, EndDate As Date)

qsql = "SELECT DISTINCT BuyersOrder FROM dbo_sidet INNER JOIN dbo_sihead ON dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
qsql = qsql & " WHERE dbo_sidet.Customer = '" & Trim(CustomerCode) & "'"
qsql = qsql & " AND dbo_sihead.tminvoicedate>#" & Format(StartDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND dbo_sihead.tminvoicedate<#" & Format(EndDate, "mm/dd/yyyy") & "#"

Set rsBuyersOrder = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsBuyersOrder.BOF And rsBuyersOrder.EOF) Then
    rsBuyersOrder.MoveLast
    rsBuyersOrder.MoveFirst
End If

End Sub

Sub GetDetails(BuyersOrder As String, CustomerCode As String, StartDate As Date, EndDate As Date)

qsql = "SELECT dbo_sihead.tminvoicedate AS InvDate,dbo_sihead.deliverydate AS dd,dbo_sidet.*"
qsql = qsql & " FROM dbo_sidet INNER JOIN dbo_sihead ON dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
qsql = qsql & " WHERE BuyersOrder = '" & BuyersOrder & "'"
qsql = qsql & " AND dbo_sidet.customer='" + CustomerCode + "'"
qsql = qsql & " AND dbo_sihead.tminvoicedate>#" + Format(StartDate, "mm/dd/yyyy") + "#"
qsql = qsql & " AND dbo_sihead.tminvoicedate<#" + Format(EndDate, "mm/dd/yyyy") + "#"
qsql = qsql & " ORDER BY orderno,dbo_sidet.tminvoiceno,dbo_sidet.advicenote,"
qsql = qsql & " dbo_sidet.coff_no,dbo_sihead.deliverydate"

Set rsSummInv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsSummInv.BOF And rsSummInv.EOF) Then
    rsSummInv.MoveLast
    rsSummInv.MoveFirst
End If

End Sub

Private Sub Form_Load()

txtMonth = DatePart("m", DateAdd("m", -1, Now))
'txtMonth = DatePart("M", Now()) - 1
txtYear = DatePart("yyyy", DateAdd("m", -1, Now))
'txtYear = DatePart("YYYY", Now())
If Not rsAllCustomers.BOF Or Not rsAllCustomers.EOF Then
    rsAllCustomers.MoveFirst
    Do While Not rsAllCustomers.EOF
   '     If Right(Trim(rsAllCustomers!custnmbr), 2) = gstrBranchNumber Then
        ' 12/04/01
        If Trim(rsAllCustomers!salsterr) = gstrBranchNumber Then
          If Left(UCase(rsAllCustomers!BANKNAME), 7) = "SUMMARY" Then
            cmbCustomers.AddItem (rsAllCustomers!CUSTNMBR + "  " + rsAllCustomers!custname)
          End If
        End If
        rsAllCustomers.MoveNext
    Loop
End If
chkPrintInvs = 1
chkPrintCrs = 1

End Sub

Sub CreateSummInvData(CustomerCode As String, StartDate As Date, EndDate As Date)

'Populates rsSummInv with invoice details

qsql = "SELECT dbo_sihead.tminvoicedate AS InvDate,dbo_sihead.deliverydate AS dd,dbo_sidet.*"
qsql = qsql & " FROM dbo_sihead,dbo_sidet"
qsql = qsql & " WHERE dbo_sidet.tminvoiceno=dbo_sihead.tminvoiceno"
qsql = qsql & " AND dbo_sidet.customer='" + CustomerCode + "'"
qsql = qsql & " AND dbo_sihead.tminvoicedate>=#" + Format(StartDate, "mm/dd/yyyy") + "#"
qsql = qsql & " AND dbo_sihead.tminvoicedate<=#" + Format(EndDate, "mm/dd/yyyy") + "#"
qsql = qsql & " ORDER BY LEFT(buyersorder,5),orderno,dbo_sidet.tminvoiceno,dbo_sidet.advicenote,"
qsql = qsql & " dbo_sidet.coff_no,dbo_sihead.deliverydate"

Set rsSummInv = dbCM.OpenRecordset(qsql, dbOpenSnapshot) 'dbSQLPassThrough
If Not (rsSummInv.EOF And rsSummInv.BOF) Then
    rsSummInv.MoveLast
    rsSummInv.MoveFirst
End If

End Sub

Sub CreateSummCreditData(CustomerCode As String, StartDate As Date, EndDate As Date)
'Populates rsSummCr with Credit note details and rsSummCrTot with totals
qsql = "SELECT dbo_spcrhead.tminvoicedate AS InvDate,dbo_spcrdet.*,dbo_spcrcomments.comments " & _
    "FROM (dbo_spcrhead LEFT JOIN dbo_spcrcomments ON dbo_spcrhead.TMInvoiceNo =" & _
    "dbo_spcrcomments.TMInvoiceNo) INNER JOIN dbo_spcrdet ON dbo_spcrhead.TMInvoiceNo=" & _
    "dbo_spcrdet.TMInvoiceNo WHERE " & _
    "dbo_spcrdet.customer='" + CustomerCode + "' AND " & _
    "dbo_spcrhead.tminvoicedate>=#" + Format(StartDate, "mm/dd/yyyy") + "# AND " & _
    "dbo_spcrhead.tminvoicedate<=#" + Format(EndDate, "mm/dd/yyyy") + "# ORDER BY " & _
    "LEFT(buyersorder,5),orderno,dbo_spcrdet.tminvoiceno,dbo_spcrdet.advicenote," & _
    "dbo_spcrdet.coff_no"
Set rsSummCr = dbCM.OpenRecordset(qsql, dbOpenSnapshot) 'dbSQLPassThrough
If Not (rsSummCr.EOF And rsSummCr.BOF) Then
    rsSummCr.MoveLast
    rsSummCr.MoveFirst
End If

qsql = "SELECT SUM(netvalue) AS SN, SUM(taxvalue) AS ST, SUM(grossvalue) AS SG " & _
    "FROM dbo_spcrhead WHERE " & _
    "dbo_spcrhead.customer='" + CustomerCode + "' AND " & _
    "dbo_spcrhead.tminvoicedate>=#" + Format(StartDate, "mm/dd/yyyy") + "# AND " & _
    "dbo_spcrhead.tminvoicedate<=#" + Format(EndDate, "mm/dd/yyyy") + "#"
Set rsSummCrTot = dbCM.OpenRecordset(qsql, dbOpenSnapshot) 'dbSQLPassThrough

End Sub

Private Sub Form_Unload(Cancel As Integer)
Screen.MousePointer = vbNormal

End Sub

