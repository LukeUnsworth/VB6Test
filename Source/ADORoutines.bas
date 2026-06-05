Attribute VB_Name = "ADORoutines"
Option Explicit

Public DYNAMICSConnection As ADODB.Connection
Public TMBConnection As ADODB.Connection
Public TMBInvConnection As ADODB.Connection

Public TMBCmd As ADODB.Command
Public TMBInvCmd As ADODB.Command

'USED FOR VOBSTER STATEMENTS ONLY ######
Public TMVConnection As ADODB.Connection
Public gstrTMVConnection As String
Public TMVInvConnection As ADODB.Connection
Public gstrTMVInvConnection As String
'#######################################

Public gstrDYNAMICSConnection As String
Public gstrTMBConnection As String
Public gstrTMBInvConnection As String

Public glngRecordsAffected As Long

Public rsADOTemp As ADODB.Recordset

Public rsPWSuppliers As ADODB.Recordset                 ' Packaging Waste Suppliers
Public rsTM00101 As ADODB.Recordset
Public rsAgents As ADODB.Recordset                      ' Agents and Licensors
Public rsAgentScheduleLines As ADODB.Recordset
Public rsCoffLines As ADODB.Recordset
Public rsACoffWorks As ADODB.Recordset
Public rsDebitNotes As ADODB.Recordset
Public rsPiDets As ADODB.Recordset
Public rsPiDetTmps As ADODB.Recordset
Public rsPiHeadTmp As ADODB.Recordset
Public rsRM00103 As ADODB.Recordset
Public rsSalespersons As ADODB.Recordset '
Public rsSiDetTmps As ADODB.Recordset
Public rsSiDetPends As ADODB.Recordset
Public rsASiHeadTmp As ADODB.Recordset
Public rsSOPHeaders As ADODB.Recordset
Public rsTrnLogBPS As ADODB.Recordset
Public rsTrnlogSPs As ADODB.Recordset
Public rsUnderCharges As ADODB.Recordset
Public Function AgentInvoiceTotal(AgentInvoiceNo) As Currency

Set rsADOTemp = New ADODB.Recordset
qsql = "SELECT sum(AgentLineValGBP) as AgentInvoiceTotal from BPExpectedFromAgent"
qsql = qsql & " WHERE AgentInvoiceNo = '" & AgentInvoiceNo & "'"
rsADOTemp.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsADOTemp.BOF And rsADOTemp.EOF Then Exit Function
rsADOTemp.MoveFirst
AgentInvoiceTotal = rsADOTemp!AgentInvoiceTotal
Set rsADOTemp = Nothing
End Function

Public Sub createSPFreeFormCredit(customer As String, Customeraddress As String, CreditNoteNo As String, CreditNoteDate As Date, netValue As Currency, VATValue As Currency, GrossValue As Currency, VATCode As String, TaxRate As Currency, Schedule As String)

' Create Free Form Credit Note record using ADO connection

TSQL = "INSERT INTO spffcredit "
TSQL = TSQL & "(Customer,InvAddrCode,Branch,CreditNoteDate,TMCreditNo,Advicenote,Orderno,Printed,CreatdDt,NetValue,TaxValue,GrossValue,VATCode,TxDtlPerc,TMInvoiceApplyTo)"
TSQL = TSQL & "VALUES ("
TSQL = TSQL & "'" + Trim(customer) + "',"
TSQL = TSQL & "'" + Trim(Customeraddress) + "',"
TSQL = TSQL & "'" + gstrBranchNumber + "',"
TSQL = TSQL & "'" & Format(CreditNoteDate, gconstMMDDYY) + "',"
TSQL = TSQL & "'" + CreditNoteNo + "',"
TSQL = TSQL & "'" + CreditNoteNo + "',"
TSQL = TSQL & "'" + gstrDummyOrder + "',"
TSQL = TSQL & "0,"
TSQL = TSQL & "'" & Format(Now, gconstMMDDYY & gconstHHMMSS) + "',"
TSQL = TSQL & Format(netValue, "#########0.00") + ","
TSQL = TSQL & Format(VATValue, "#########0.00") + ","
TSQL = TSQL & Format(GrossValue, "#########0.00") + ","
TSQL = TSQL & "'" & Trim(VATCode) & "',"
TSQL = TSQL & Format(TaxRate, "#####0.00") + ","
TSQL = TSQL & "'" & Left(Schedule, 10) & "')"

create_it:
TMBInvConnection.Execute TSQL, glngRecordsAffected

If glngRecordsAffected <> 1 Then
    MsgBox CreditNoteNo & " " & glngRecordsAffected, , "Problem creating SPFFCRedit for "
    GoTo create_it
End If

End Sub

Public Sub getAgentLinesForSchedule(Agent)

OK = False
Set rsAgentScheduleLines = New ADODB.Recordset
qsql = "SELECT * from BPExpectedFromAgent WHERE Schedule = '0'"
qsql = qsql & " AND Agent = '" & Agent & "' "
qsql = qsql & " AND Branch = '" & gstrBranchNumber & "'"
qsql = qsql & " ORDER BY TMInvoiceDate"
rsAgentScheduleLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgentScheduleLines.BOF And rsAgentScheduleLines.EOF Then Exit Sub
OK = True
End Sub
Public Sub getAllAgentLinesToSchedule(Agent)

OK = False
Set rsAgentScheduleLines = New ADODB.Recordset
qsql = "SELECT * from BPExpectedFromAgent WHERE Schedule = '0'"
qsql = qsql & " AND Agent = '" & Agent & "' "
'qsql = qsql & " AND Branch = '" & gstrBranchNumber & "'"
qsql = qsql & " ORDER BY TMInvoiceNo"
rsAgentScheduleLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgentScheduleLines.BOF And rsAgentScheduleLines.EOF Then Exit Sub
OK = True
End Sub
Public Sub getAgentInvoicesDistinct(Agent)

' get all

OK = False
Set rsAgentScheduleLines = New ADODB.Recordset
qsql = "SELECT DISTINCT AgentInvoiceDate,AgentInvoiceNo from BPExpectedFromAgent WHERE Agent = '" & Agent & "' AND AgentInvoiceNo <> '0'"
qsql = qsql & " ORDER BY  AgentInvoiceDate,AgentInvoiceNo"
rsAgentScheduleLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgentScheduleLines.BOF And rsAgentScheduleLines.EOF Then Exit Sub
OK = True
End Sub

Public Sub getCustomersWithABalance(LastTransactionDate As Date)

OK = False

Set rsRM00103 = New ADODB.Recordset
Set rsRM00103.ActiveConnection = TMBConnection
rsRM00103.CursorLocation = adUseClient
qsql = "SELECT RM00101.CUSTNMBR, RM00101.CUSTNAME, RM00101.CUSTCLAS, RM00101.SALSTERR, RM00101.BANKNAME FROM (RM00101 "
qsql = qsql & " INNER JOIN RM00103 ON RM00101.CUSTNMBR = RM00103.CUSTNMBR)"
qsql = qsql & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBInvConnection & "',TMBInv.dbo.BranchNEW) AS BranchNEW ON RM00101.SALSTERR = BranchNEW.branchcd"
qsql = qsql & " WHERE BranchNEW.Active <> 0"
qsql = qsql & " AND RM00103.CUSTBLNC > 0 "
qsql = qsql & " AND RM00103.LSTTRXDT >= '" & Format(LastTransactionDate, "mm/dd/yyyy") & "'"
qsql = qsql & " ORDER BY BranchNEW.branchname ASC, RM00101.CUSTNMBR ASC"
rsRM00103.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

If rsRM00103.BOF And rsRM00103.EOF Then GoTo proc_end

OK = True

'  1 LastRM00103Date = rsRM00103!LASTPYDT ' last payment

'  2 LastRM00103Date = rsRM00103!LSTTRXDT ' last invoice

'  3 LastRM00103Date = rsRM00103!LASTSTDT ' last statement
            
proc_end:

End Sub

Public Function LastRM00103Date(CUSTNMBR, DateType As Integer) As Date

' returns 31/12/1900 if RM00103 can't be found or DateType not valid

Set rsRM00103 = New ADODB.Recordset
Set rsRM00103.ActiveConnection = TMBConnection
rsRM00103.CursorLocation = adUseClient

        qsql = "SELECT * from RM00103 "
        qsql = qsql & " WHERE CUSTNMBR = '" & CUSTNMBR & "'"
        
        rsRM00103.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

        If rsRM00103.BOF And rsRM00103.EOF Then
            LastRM00103Date = CDate("31/12/1900")
        Else
            Select Case DateType
            Case 1
                LastRM00103Date = rsRM00103!LASTPYDT ' last payment
            Case 2
                LastRM00103Date = rsRM00103!LSTTRXDT ' last invoice
            Case 3
                LastRM00103Date = rsRM00103!LASTSTDT ' last statement
            Case Else
                LastRM00103Date = CDate("31/12/1900")
            End Select
        End If
        
rsRM00103.Close

End Function

Public Sub getCustomersWithStatementProducedSince(StatementDate As Date)

' returns 31/12/1900 if RM00103 can't be found or DateType not valid

OK = False

Set rsRM00103 = New ADODB.Recordset
Set rsRM00103.ActiveConnection = TMBConnection
rsRM00103.CursorLocation = adUseClient
qsql = "SELECT RM00101.CUSTNMBR, RM00101.CUSTNAME, RM00101.CUSTCLAS, RM00101.SALSTERR FROM (RM00101 "
qsql = qsql & " INNER JOIN RM00103 ON RM00101.CUSTNMBR = RM00103.CUSTNMBR)"
qsql = qsql & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBInvConnection & "',TMBInv.dbo.BranchNEW) AS BranchNEW ON RM00101.SALSTERR = BranchNEW.branchcd"
qsql = qsql & " WHERE BranchNEW.Active <> 0"
qsql = qsql & " AND RM00103.LASTSTDT >= '" & Format(StatementDate, "mm/dd/yyyy") & "'"
qsql = qsql & " ORDER BY BranchNEW.branchname ASC, RM00101.CUSTNMBR ASC"
rsRM00103.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText

If rsRM00103.BOF And rsRM00103.EOF Then GoTo proc_end

OK = True
    
      '  1 LastRM00103Date = rsRM00103!LASTPYDT ' last payment
    
      '  2 LastRM00103Date = rsRM00103!LSTTRXDT ' last invoice
    
      '  3 LastRM00103Date = rsRM00103!LASTSTDT ' last statement
            
proc_end:

End Sub
Public Sub UpdateScheduleNumber(Agent, Invoice, seqno, Schedule)

' Schedule is char so prefix letters can be used

TSQL = "UPDATE BPExpectedFromAgent SET Schedule = '" & Schedule & "',"
TSQL = TSQL & "DateScheduleProduced = '" & Format(Now, "mm/dd/yy") & "'"
TSQL = TSQL & " WHERE Agent = '" & Agent & "'"
TSQL = TSQL & " AND TMInvoiceNo = '" & Invoice & "'"
TSQL = TSQL & " AND Seqno = '" & seqno & "'"

TMBInvConnection.Execute TSQL, glngRecordsAffected


If glngRecordsAffected <> 1 Then
    MsgBox Invoice & " " & seqno, , "Problem update schedule number for"
End If

End Sub
Public Sub ResetAgentSchedule(Schedule)

' Schedule is char so prefix letters can be used

TSQL = "UPDATE BPExpectedFromAgent SET Schedule = '0'"
TSQL = TSQL & " WHERE Schedule = '" & Schedule & "'"

TMBInvConnection.Execute TSQL, glngRecordsAffected

If glngRecordsAffected = 0 Then
    MsgBox Schedule, , "Problems releasing schedule number for"
End If

End Sub
Public Sub SetAgentInvoice(Schedule, Invoice, SupplierInvoiceDate As Date)

' Schedule is char so prefix letters can be used

TSQL = "UPDATE BPExpectedFromAgent SET AgentInvoiceNo = '" & Invoice & "',"
TSQL = TSQL & " AgentInvoiceDate = '" & Format(SupplierInvoiceDate, "mm/dd/yyyy") & "'"
TSQL = TSQL & " WHERE Schedule = '" & Schedule & "'"

TMBInvConnection.Execute TSQL, glngRecordsAffected

If glngRecordsAffected = 0 Then
    MsgBox Schedule, , "Problems updating invoice number for schedule "
End If

End Sub
Public Sub DeleteSchedule(Agent As String, InvoiceNo As String, seqno As Integer)

' Typical value for DeleteString is "DELETE FROM TransitPackagingSoftwoodCountry WHERE Country = 'TIMBUKTU'"
qsql = "DELETE FROM BPExpectedFromAgent WHERE Agent = '" & Agent & "'"
qsql = qsql & " AND TMInvoiceNo = '" & InvoiceNo & "'"
qsql = qsql & " AND Seqno = " & seqno
TMBInvCmd.CommandText = qsql
TMBInvCmd.Execute
End Sub
Public Sub getAgentLinesBySchedule(Schedule As String)

OK = False
Set rsAgentScheduleLines = New ADODB.Recordset
qsql = "SELECT * from BPExpectedFromAgent WHERE Schedule = '" & Schedule & "'"
qsql = qsql & " ORDER BY TMInvoiceDate,TMInvoiceNo,Seqno"
rsAgentScheduleLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgentScheduleLines.BOF And rsAgentScheduleLines.EOF Then Exit Sub
OK = True
rsAgentScheduleLines.MoveFirst
End Sub
Public Sub getAgentLinesByInvoice(AgentInvoiceNo As String)

OK = False
Set rsAgentScheduleLines = New ADODB.Recordset
qsql = "SELECT * from BPExpectedFromAgent WHERE AgentInvoiceNo = '" & AgentInvoiceNo & "'"
qsql = qsql & " ORDER BY TMInvoiceDate,TMInvoiceNo,Seqno"
rsAgentScheduleLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgentScheduleLines.BOF And rsAgentScheduleLines.EOF Then Exit Sub
OK = True
rsAgentScheduleLines.MoveFirst
End Sub

Public Sub getAgentLineByTMInvoice(TMInvoiceNo As String, seqno As Integer)

OK = False
Set rsAgentScheduleLines = New ADODB.Recordset
qsql = "SELECT * from BPExpectedFromAgent WHERE TMInvoiceNo = '" & TMInvoiceNo & "'"
qsql = qsql & " AND Seqno = " & seqno
qsql = qsql & " ORDER BY TMInvoiceDate,TMInvoiceNo,Seqno"
rsAgentScheduleLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgentScheduleLines.BOF And rsAgentScheduleLines.EOF Then Exit Sub
If rsAgentScheduleLines.RecordCount <> 1 Then
    MsgBox TMInvoiceNo & " " & seqno, , "More than 1 AgentScheduleLine found"
End If
OK = True
rsAgentScheduleLines.MoveFirst
End Sub

Public Sub getAgentAccruals()

OK = False

Set rsAgentScheduleLines = New ADODB.Recordset
qsql = "SELECT * from BPExpectedFromAgent"
qsql = qsql & " WHERE AgentInvoiceNo = '0'"
qsql = qsql & " ORDER BY left(OrderNo,2), TMInvoiceDate"
rsAgentScheduleLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgentScheduleLines.BOF And rsAgentScheduleLines.EOF Then Exit Sub

OK = True

rsAgentScheduleLines.MoveFirst

End Sub
Public Sub getUnderChargesByIntInvNo()


' gets any Undercharges that have been cretaed for this internal BP invoice number

OK = False
Set rsUnderCharges = New ADODB.Recordset
qsql = "SELECT * from bpucpend WHERE IntInvNo = '" & gstrInternalBPInvoiceno & "'"

With rsUnderCharges
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
    OK = True
    .MoveFirst
End With
End Sub
Public Sub getDebitNoteByCallOff(Orderno As String, AdviceNote As String, coff_no As Long)


' gets any Debit Notes that have been cretaed for this delivery

OK = False
Set rsDebitNotes = New ADODB.Recordset
qsql = "SELECT * from bpdbcrdet WHERE OrderNo = '" & Orderno & "'"
qsql = qsql & " AND AdviceNote = '" & AdviceNote & "'"
qsql = qsql & " AND Coff_No = " & coff_no

With rsDebitNotes
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
    OK = True
    .MoveFirst
End With
End Sub

Public Sub getADOCoffWorks(BranchNo As String, CoffNumber As Long, works As String)

OK = False

qsql = "SELECT * FROM coff_works WHERE coff_no = " & CoffNumber
qsql = qsql & " AND branch = '" & BranchNo & "'"
qsql = qsql & " AND works = '" & works & "'"

Set rsACoffWorks = New ADODB.Recordset
With rsACoffWorks
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
    .MoveFirst
End With

OK = True
End Sub '
Public Sub getPackagingWasteSuppliers()

'

OK = False
Set rsPWSuppliers = New ADODB.Recordset
rsPWSuppliers.Open "SELECT * FROM PackagingWasteSuppliers", gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsPWSuppliers.BOF And rsPWSuppliers.EOF Then Exit Sub
OK = True
End Sub
Public Sub getSalespersons(CommissionOnly As Boolean)

'

OK = False
Set rsSalespersons = New ADODB.Recordset
With rsSalespersons
    qsql = "SELECT * FROM RM00301 WHERE INACTIVE = 0"
    If CommissionOnly Then qsql = qsql & " AND len(PHONE3) > 1"
    qsql = qsql & " ORDER BY SLPRSNID"
    .Open qsql, gstrTMBConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getTrnlogSPsDateOrder(TMOrderno As String, TMSpecifier As String, ByRef StartDate As Date, ByRef EndDate As Date)

OK = False

StartDate = DateAdd("d", -1, StartDate)
EndDate = DateAdd("d", 1, EndDate)

Set rsTrnlogSPs = New ADODB.Recordset
qsql = "SELECT * FROM trnlogsp WHERE Branch <> '99' "
    If Trim(TMOrderno) <> gconstAsterisk Then
    qsql = qsql & " AND OrderNo ='" & TMOrderno & "'"
    End If
    If Trim(TMSpecifier) <> gconstAsterisk Then
    qsql = qsql & " AND TMSpecifier = '" & TMSpecifier & "'"
    End If
    If StartDate <> gconst1900 Then
    qsql = qsql & " AND TMInvoiceDate > '" & Format(StartDate, "mm/dd/yyyy") & "'"
    End If
    If EndDate <> gconst1900 Then
    qsql = qsql & " AND TMInvoiceDate < '" & Format(EndDate, "mm/dd/yyyy") & "'"
    End If
qsql = qsql & " ORDER BY TMInvoiceDate"
rsTrnlogSPs.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    
If rsTrnlogSPs.BOF And rsTrnlogSPs.EOF Then Exit Sub

OK = True

End Sub
'
'
Public Sub getTrnlogSPsByInvoice(TMInvoiceNo As String)



OK = False
Set rsTrnlogSPs = New ADODB.Recordset
With rsTrnlogSPs
    qsql = "SELECT * FROM trnlogsp WHERE TMInvoiceNo = '" & TMInvoiceNo & "' "
    qsql = qsql & " ORDER BY TMInvoiceDate"
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getTrnlogSPsMatchingBP(AdviceNote As String, TMOrderno As String, Line As Integer)

OK = False
Set rsTrnlogSPs = New ADODB.Recordset
With rsTrnlogSPs
    qsql = "SELECT * FROM trnlogsp WHERE AdviceNote = '" & AdviceNote & "' "
    qsql = qsql & " AND OrderNo = '" & TMOrderno & "'"
    qsql = qsql & " AND Line = " & Line
    qsql = qsql & " ORDER BY TMInvoiceDate"
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getPiDetTmps(AdviceNote As String, TMOrderno As String, Line As Integer)

OK = False
Set rsPiDetTmps = New ADODB.Recordset
With rsPiDetTmps
    qsql = "SELECT * FROM pidettmp WHERE AdviceNote = '" & AdviceNote & "' "
    qsql = qsql & " AND OrderNo = '" & TMOrderno & "'"
    qsql = qsql & " AND Line = " & Line
    qsql = qsql & " ORDER BY Seqno"
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getPiDetsBySPInvNo(SPInvNo As String)

OK = False
Set rsPiDets = New ADODB.Recordset
With rsPiDets
    qsql = "SELECT * FROM pidet WHERE SPInvNo = '" & SPInvNo & "' "
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getPiDetsByBPInvNo(IntInvNo As String)

OK = False
Set rsPiDets = New ADODB.Recordset
With rsPiDets
    qsql = "SELECT * FROM pidet WHERE IntInvNo = '" & IntInvNo & "' "
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getPiDetTmpsBySPInvNo(SPInvNo As String)

OK = False
Set rsPiDetTmps = New ADODB.Recordset
With rsPiDetTmps
    qsql = "SELECT * FROM pidettmp WHERE SPInvNo = '" & SPInvNo & "' "
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getPiHeadTmp(IntInvNo As String)
OK = False
Set rsPiHeadTmp = New ADODB.Recordset
With rsPiHeadTmp
    qsql = "SELECT * FROM piheadtmp WHERE IntInvNo = '" & IntInvNo & "' "
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getSiDetTmps(branch As String, InvoiceNo As String)

' the invoiceno here is still the internal SP invoice no and can only be obtained from siheadtmp

OK = False
Set rsSiDetTmps = New ADODB.Recordset
With rsSiDetTmps
    qsql = "SELECT * FROM sidettmp WHERE Branch = '" & branch & "'"
    qsql = qsql & " AND TMInvoiceNo = '" & InvoiceNo & "' "
    qsql = qsql & " ORDER BY Seqno"
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
    .MoveFirst
End With
OK = True
End Sub
Public Sub getSiDetPends(branch As String, InvoiceNo As String)

' the invoiceno here is still the internal invoice no and can only be obtained from siheadtmp

OK = False
Set rsSiDetPends = New ADODB.Recordset
With rsSiDetPends
    qsql = "SELECT * FROM sidettmp WHERE Branch = '" & branch & "'"
    qsql = qsql & " AND TMInvoiceNo = '" & InvoiceNo & "' "
    qsql = qsql & " ORDER BY Seqno"
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
    .MoveFirst
End With
OK = True
End Sub
Public Sub getSiDetsMatchingBP(AdviceNote As String, TMOrderno As String, Line As Integer)

OK = False
Set rsTrnlogSPs = New ADODB.Recordset
With rsTrnlogSPs
    qsql = "SELECT * FROM sidet WHERE AdviceNote = '" & AdviceNote & "' "
    qsql = qsql & " AND OrderNo = '" & TMOrderno & "'"
    qsql = qsql & " AND Line = " & Line
    qsql = qsql & " ORDER BY TMInvoiceDate"
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub
Public Sub getSOPHeaders(TMSpecifier As String)



OK = False
Set rsSOPHeaders = New ADODB.Recordset
With rsSOPHeaders
    qsql = "SELECT * FROM sop_header WHERE tmSpecifierID = '" & TMSpecifier & "'"
    qsql = qsql & " ORDER BY orderno"
    .Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
    If .BOF And .EOF Then Exit Sub
End With
OK = True
End Sub

Public Function GetBranchName(ByVal WorkBranch As String) As String

Dim rsGetBranchName As ADODB.Recordset

Set rsGetBranchName = New ADODB.Recordset
qsql = "SELECT branchname FROM BranchNEW"
qsql = qsql & " WHERE branchcd = '" & WorkBranch & "' "
qsql = qsql & " ORDER BY branchname"
rsGetBranchName.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText

If rsGetBranchName.BOF And rsGetBranchName.EOF Then
GetBranchName = ""
Else
    GetBranchName = Trim(llun(rsGetBranchName!branchname))
End If

End Function

Public Function GetBranchNameFromLetters(ByVal BranchLetters As String) As String

Dim rsGetBranchNameFromLetters As ADODB.Recordset

GetBranchNameFromLetters = ""
DoEvents

Set rsGetBranchNameFromLetters = New ADODB.Recordset
qsql = "SELECT branchname FROM BranchNEW"
qsql = qsql & " WHERE tmBranchLetters = '" & BranchLetters & "' "
qsql = qsql & " ORDER BY branchname"
rsGetBranchNameFromLetters.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If rsGetBranchNameFromLetters.BOF And rsGetBranchNameFromLetters.EOF Then
GetBranchNameFromLetters = ""
Else
    GetBranchNameFromLetters = Trim(llun(rsGetBranchNameFromLetters!branchname))
End If
DoEvents

rsGetBranchNameFromLetters.Close
DoEvents

End Function

Public Function GetBranchNumberFromLetters(ByVal BranchLetters As String) As String

Dim rsGetBranchNumberFromLetters As ADODB.Recordset

GetBranchNumberFromLetters = ""
DoEvents

Set rsGetBranchNumberFromLetters = New ADODB.Recordset
qsql = "SELECT branchcd FROM BranchNEW"
qsql = qsql & " WHERE tmBranchLetters = '" & BranchLetters & "' "
qsql = qsql & " ORDER BY branchname"
rsGetBranchNumberFromLetters.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If rsGetBranchNumberFromLetters.BOF And rsGetBranchNumberFromLetters.EOF Then
GetBranchNumberFromLetters = ""
Else
    GetBranchNumberFromLetters = Trim(llun(rsGetBranchNumberFromLetters!branchcd))
End If
DoEvents

'CONVERT BRANCH 28 TO 30 AS 28 IS NOT A REAL ORDER BOOK BRANCH
If GetBranchNumberFromLetters = "28" Then
    GetBranchNumberFromLetters = "30"
End If

'LRU: 17/04/26: St Albans branch closed and merged into Crawley
If GetBranchNumberFromLetters = "63" Then
    GetBranchNumberFromLetters = "52"
End If

rsGetBranchNumberFromLetters.Close
DoEvents

End Function

Public Function GetBranchLettersFromNumber(ByVal BranchNumber As String) As String

Dim rsGetBranchLettersFromNumber As ADODB.Recordset

GetBranchLettersFromNumber = ""
DoEvents

Set rsGetBranchLettersFromNumber = New ADODB.Recordset
qsql = "SELECT tmBranchLetters FROM BranchNEW"
qsql = qsql & " WHERE branchcd = '" & BranchNumber & "' "
qsql = qsql & " ORDER BY branchname"
rsGetBranchLettersFromNumber.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If rsGetBranchLettersFromNumber.BOF And rsGetBranchLettersFromNumber.EOF Then
GetBranchLettersFromNumber = ""
Else
    GetBranchLettersFromNumber = Trim(llun(rsGetBranchLettersFromNumber!tmbranchletters))
End If
DoEvents

rsGetBranchLettersFromNumber.Close
DoEvents

End Function

Public Function SalespersonFromOrder(ByVal TempOrder As String) As String

Dim rsSalespersonFromOrder As ADODB.Recordset

SalespersonFromOrder = ""
DoEvents

Set rsSalespersonFromOrder = New ADODB.Recordset
Set rsSalespersonFromOrder.ActiveConnection = TMBInvConnection
qsql = "SELECT salesperson1 FROM sop_header"
qsql = qsql & " WHERE orderno = '" & Trim(TempOrder) & "'"
rsSalespersonFromOrder.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If rsSalespersonFromOrder.EOF And rsSalespersonFromOrder.BOF Then
SalespersonFromOrder = ""
Else
    SalespersonFromOrder = Trim(llun(rsSalespersonFromOrder!Salesperson1))
End If
DoEvents

End Function

Public Function CustomerFromOrder(ByVal TempOrder As String) As String

Dim rsCustomerFromOrder As ADODB.Recordset

CustomerFromOrder = ""
DoEvents

Set rsCustomerFromOrder = New ADODB.Recordset
Set rsCustomerFromOrder.ActiveConnection = TMBInvConnection
qsql = "SELECT customer FROM sop_header"
qsql = qsql & " WHERE orderno = '" & Trim(TempOrder) & "'"
rsCustomerFromOrder.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If rsCustomerFromOrder.EOF And rsCustomerFromOrder.BOF Then
CustomerFromOrder = ""
Else
    CustomerFromOrder = Trim(llun(rsCustomerFromOrder!customer))
End If
DoEvents

End Function

Public Function SupplierFromOrder(ByVal TempOrder As String) As String

Dim rsSupplierFromOrder As ADODB.Recordset

SupplierFromOrder = ""
DoEvents

Set rsSupplierFromOrder = New ADODB.Recordset
Set rsSupplierFromOrder.ActiveConnection = TMBInvConnection
qsql = "SELECT Supplier FROM sop_header"
qsql = qsql & " WHERE orderno = '" & Trim(TempOrder) & "'"
rsSupplierFromOrder.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If rsSupplierFromOrder.EOF And rsSupplierFromOrder.BOF Then
SupplierFromOrder = ""
Else
    SupplierFromOrder = Trim(llun(rsSupplierFromOrder!Supplier))
End If
DoEvents

End Function
Public Sub openADOConnections()

'TMBInv
Set TMBInvConnection = New ADODB.Connection
gstrTMBInvConnection = "Driver={SQL Server};Server=TMAZ-SQL-01.TAYMAX.CO.UK;Uid=HUB;Pwd=Alls0rts;Database=TMBInv" 'for testing
TMBInvConnection.Open gstrTMBInvConnection
Set TMBInvCmd = New ADODB.Command
TMBInvCmd.ActiveConnection = TMBInvConnection

'TMB
Set TMBConnection = New ADODB.Connection
gstrTMBConnection = "Driver={SQL Server};Server=TMAZ-SQL-01.TAYMAX.CO.UK;Uid=HUB;Pwd=Alls0rts;Database=TMB" 'for testing
TMBConnection.Open gstrTMBConnection

'Dynamics
Set DYNAMICSConnection = New ADODB.Connection
gstrDYNAMICSConnection = "Driver={SQL Server};Server=TMAZ-SQL-01.TAYMAX.CO.UK;Uid=HUB;Pwd=Alls0rts;Database=DYNAMICS" 'for testing
DYNAMICSConnection.Open gstrDYNAMICSConnection

'VOBSTER CONNECTIONS FOR STATEMENTS
Set TMVConnection = New ADODB.Connection
gstrTMVConnection = "Driver={SQL Server};Server=TMAZ-SQL-01.TAYMAX.CO.UK;Uid=HUB;Pwd=Alls0rts;Database=TMV" 'for testing
TMVConnection.Open gstrTMVConnection
Set TMVInvConnection = New ADODB.Connection
gstrTMVInvConnection = "Driver={SQL Server};Server=TMAZ-SQL-01.TAYMAX.CO.UK;Uid=HUB;Pwd=Alls0rts;Database=TMVInv" 'for testing
TMVInvConnection.Open gstrTMVInvConnection



End Sub

