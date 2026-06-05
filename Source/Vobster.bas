Attribute VB_Name = "Vobster"
Option Explicit

Public Sub getCustomerV(custcode)

OK = False

Set rsCustomer = New adodb.Recordset
Set rsCustomer.ActiveConnection = TMVConnection
qsql = "SELECT * FROM RM00101"
qsql = qsql & " WHERE CUSTNMBR = '" & custcode & "'"
rsCustomer.Open qsql, gstrTMVConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsCustomer.EOF And rsCustomer.BOF Then Exit Sub

OK = True

End Sub

Public Sub getStatementHeadersV(ByVal TempCustomer As String)

Set rsGetStatementHeaders = New adodb.Recordset
Set rsGetStatementHeaders.ActiveConnection = TMVConnection
rsGetStatementHeaders.CursorLocation = adUseClient
qsql = "SELECT * FROM RM30701"
qsql = qsql & " WHERE RNNMBR = " & frmStatements.cboStatementNumber
qsql = qsql & " AND CUSTNMBR = '" & TempCustomer & "'"
qsql = qsql & " ORDER BY CUSTNMBR ASC"
rsGetStatementHeaders.Open qsql, gstrTMVConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

End Sub

Public Sub getBranchV(BranchCode As String)

OK = False

Set rsBranch = New adodb.Recordset
Set rsBranch.ActiveConnection = TMVInvConnection
qsql = "SELECT * FROM Branch"
qsql = qsql & " WHERE branchcd = '" & BranchCode & "'"
rsBranch.Open qsql, gstrTMVInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsCustomer.EOF And rsCustomer.BOF Then Exit Sub

OK = True

End Sub

Public Sub PrintLogoNEWV(ByVal WhichBranch As String, ByVal PrintHeader As Boolean, ByVal PrintAddress As Boolean)

Dim LogoHeight As Single
Dim LogoWidth As Single
Dim LogoTop As Single
Dim LogoLeft As Single

Dim PDF_Adjust As Long

If PrintHeader = True Then
'LogoHeight = 2250
'LogoWidth = 5500
LogoTop = 250

If UCase(Left(Printer.DeviceName, 7)) = "BULLZIP" Then
PDF_Adjust = 100
Else
    PDF_Adjust = 0
End If

LogoLeft = Printer.ScaleWidth - 3900 - PDF_Adjust

menu.picLogo.Picture = LoadPicture("\\tmavdfslgx.file.core.windows.net\tmfileshares\Logos\VLogo.jpg")
Printer.PaintPicture menu.picLogo, LogoLeft, LogoTop ', LogoWidth, LogoHeight
End If
DoEvents

If PrintAddress = True Then
Printer.FontBold = False
Printer.CurrentY = 1525
Call OfficePrintNEW(Printer.ScaleWidth - 3400 - PDF_Adjust)
End If
DoEvents

End Sub
