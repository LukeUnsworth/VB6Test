Attribute VB_Name = "RMSDeclarations"
Option Explicit

Public gstrRMSOrderNo As String
Public gstrRMSOrderLine As String
Public gstrRMSCoffNo As String
Public gstrRMSCoffLine As String
Public gstrInvoiceNo As String
Public gstrSalesRepInitials As String * 3

Public gboolTillSale As Boolean

Public Const gconstHaulageIdentifier = "Haulage"
Public Sub DecipherRMSComment(TempComment As String, Extended As Boolean)
TempComment = TempComment & "/"
gstrRMSOrderNo = gconstEmptyString
gstrRMSOrderLine = gconstEmptyString
gstrRMSCoffNo = gconstEmptyString
gstrRMSCoffLine = gconstEmptyString
gstrInvoiceNo = gconstEmptyString

If Extended = True Then
  If InStr(1, TempComment, "/") Then
    gstrRMSOrderNo = Mid(TempComment, 1, InStr(1, TempComment, "/") - 1)
    TempComment = Mid(TempComment, InStr(1, TempComment, "/") + 1)
  End If
  If InStr(1, TempComment, "/") Then
    gstrRMSOrderLine = Left(TempComment, InStr(1, TempComment, "/") - 1)
    TempComment = Mid(TempComment, InStr(1, TempComment, "/") + 1)
  End If
  If InStr(1, TempComment, "/") Then
    gstrRMSCoffNo = Left(TempComment, InStr(1, TempComment, "/") - 1)
    TempComment = Mid(TempComment, InStr(1, TempComment, "/") + 1)
  End If
  If InStr(1, TempComment, "/") Then
    gstrRMSCoffLine = Left(TempComment, InStr(1, TempComment, "/") - 1)
    TempComment = Mid(TempComment, InStr(1, TempComment, "/") + 1)
  End If
  If InStr(1, TempComment, "/") Then
    gstrInvoiceNo = Left(TempComment, InStr(1, TempComment, "/") - 1)
    TempComment = Mid(TempComment, InStr(1, TempComment, "/") + 1)
  End If
Else
    If InStr(1, TempComment, "/") Then
    gstrRMSOrderNo = Mid(TempComment, 3, InStr(1, TempComment, "/") - 3)
    TempComment = Mid(TempComment, InStr(1, TempComment, "/") + 1)
    End If
    
    If InStr(1, TempComment, "/") Then
    gstrRMSCoffNo = Left(TempComment, InStr(1, TempComment, "/") - 1)
    TempComment = Mid(TempComment, InStr(1, TempComment, "/") + 1)
    End If
    
End If

End Sub


Public Sub getRMSSalesperson(intRepID)

' gets the RMS Salesperson from Transaction table for an invoice line in RMS TransactionEntry

OK = False
qsql = "SELECT * FROM " & gstrYardSalesRepTable
qsql = qsql & " WHERE ID = " & intRepID
Set rsTemp = dbYard.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsTemp
If .BOF And .EOF Then
    MsgBox "Will default to PJR", , "No SalesRep " & intRepID & " found in " & gstrYardSalesRepTable
    Exit Sub
End If
OK = True
End With
End Sub

Public Sub getRMSSPInvoiceHeader(TransactionNumber)

' gets the RMS header from Transaction table for an invoice line in RMS TransactionEntry

OK = False
qsql = "SELECT * FROM " & gstrYardInvoiceHeaderTable
qsql = qsql & " WHERE TransactionNumber = " & TransactionNumber
Set rsSalesHeader = dbYard.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsSalesHeader
If .BOF And .EOF Then
    MsgBox TransactionNumber, , "No header found in " & gstrYardInvoiceHeaderTable
    Exit Sub
End If
OK = True
End With

End Sub


Public Sub getTMProductCodeFromYardItem(ItemID As Long)

' gets the TM Product Code for the yard Item Code into rsItem

OK = False
qsql = "SELECT * FROM " & gstrYardItemTable
qsql = qsql & " WHERE ID = " & ItemID
Set rsItem = dbYard.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsItem
If .BOF And .EOF Then
    MsgBox ItemID, , "No item record found in " & gstrYardItemTable
    Exit Sub
End If
OK = True
End With
End Sub

Public Sub getRMSInvoices()
' balls
Dim intSuppliersLineNo As Integer
Dim lngStorSuppliersInvoiceNumber As Long
Dim strTMProductCode As String
Dim strUOFM As String

Dim curInvoiceBPTotal As Currency

backform.txtProgress.Visible = True
backform.txtProgress = "Opening RMS Link"
DoEvents

gstrYardInvoiceHeaderTable = gstrYardLetter & "_Transaction"
gstrYardInvoiceLineTable = gstrYardLetter & "_TransactionEntry"
gstrYardItemTable = gstrYardLetter & "_Item"
gstrYardSalesRepTable = gstrYardLetter & "_SalesRep"

' open Yard database
Set wsYard = DBEngine.Workspaces(0)
Set dbYard = wsYard.OpenDatabase(DBPath + "linkRMS.mdb")

' Make permanent Link to RMS database (table dbo.Voucher)

gstrWork = "ODBC;DSN=" & gstrYardName & ";UID=" & Trim("sa") & _
      ";PWD=" & Trim("bowie") & ";DATABASE=" & gstrYardName & ";"

Set gtdfWork = dbYard.CreateTableDef("z")
gtdfWork.Connect = gstrWork
gtdfWork.SourceTableName = "dbo.Voucher"
For i = 1 To dbYard.TableDefs.Count
    If dbYard.TableDefs(i - 1).Name = "z" Then
        dbYard.TableDefs.Delete "z"
    End If
Next i
dbYard.TableDefs.Append gtdfWork
dbYard.CreateTableDef

backform.txtProgress = "RMS Link open"
DoEvents

' look for uninvoiced sales detail transactions

yardz:
OK = False
qsql = "SELECT * FROM " & gstrYardInvoiceLineTable
qsql = qsql & " WHERE right(Comment,1) <> '@'"
qsql = qsql & " ORDER BY [TransactionNumber]"
'qsql = qsql & " AND (left(Comment,7) = 'SC37847')"
'qsql = qsql & " AND SuppliersInvoiceNumber = '" & SuppliersInvoiceNumber & "'"
'qsql = qsql & " ORDER BY ID"
Set rsSalesLines = dbYard.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsSalesLines
If .BOF And .EOF Then
    MsgBox "No new invoices to process", , Trim(gstrYardName) & " yard sales"
    GoTo prog_exit
End If
OK = True

.MoveLast
backform.txtProgress = .RecordCount & " Transactions found"
DoEvents

.MoveFirst
lngStorSuppliersInvoiceNumber = 0

' process all invoice lines

invoice_loop:

If .EOF Then GoTo prog_term

lngStorSuppliersInvoiceNumber = !TransactionNumber
backform.txtProgress = "Transaction no " & lngStorSuppliersInvoiceNumber
DoEvents

' init this invoice

' read the transaction header from RMS Transaction table
Call getRMSSPInvoiceHeader(!TransactionNumber)
If Not OK Then
    MsgBox !TransactionNumber, , "Cant find RMS Transaction Header"
    GoTo prog_exit
End If
gdteDeliveryDate = Format(rsSalesHeader!Time, "dd/mm/yyyy")
gdteTaxPointDate = gdteDeliveryDate

' check the comment field in the header is acceptable
' it should be empty for a Till Sales or have 3 "/" characters for a SOP sale

gboolTillSale = False
If Len(Trim(rsSalesHeader!comment)) = 0 Then

    ' till sale
    gboolTillSale = True
    
    'Reduced TILL to T as when the transaction number reached 1000+ it only ever allowed the first 3 numbers which meant duplicate advice note numbers.
    gstrDeliveryNoteReference = gstrYardLetter & " T " & !TransactionNumber
    'gstrDeliveryNoteReference = gstrYardLetter & " TILL " & !TransactionNumber
    gstrBuyersCallOffNumber = "0"
    gstrAddress1 = gstrYardName & " Yard Sale"
    gstrAddress2 = gconstEmptyString
    gstrAddress3 = gconstEmptyString
    gstrCity = gconstEmptyString
    gstrCountry = gconstEmptyString
    gstrPostCode = gconstEmptyString
    GoTo invoice_init
End If

' not a till sale so should be a sop sale

If InStr(rsSalesHeader!comment, "/") > 0 Then GoTo header_comment_ok
    
    ' comment field in the header is illegal
    MsgBox Trim(rsSalesHeader!comment), , "Illegal comment in Transaction Header " & !TransactionNumber
    GoTo prog_exit

header_comment_ok:

' decipher header comment field to get the order and call off number etc
' into gstrRMS* variables
Call DecipherRMSComment(!comment, True)

' set delivery note number to Call Off number
gstrDeliveryNoteReference = gstrRMSCoffNo
gstrBuyersCallOffNumber = gstrRMSCoffNo

' get the Call-Off header for delivery address details
Call getCallOffHeader(gstrBranchNumber, CLng(gstrRMSCoffNo))
If Not OK Then
    MsgBox "Cant find CallOff Header " & gstrRMSCoffNo & " for transaction " & !TransactionNumber, , "Branch needs to do upload"
    GoTo prog_exit
End If
gstrAddress1 = QuotesRemoved(llun(rsCoffHeader!site1))
gstrAddress2 = QuotesRemoved(llun(rsCoffHeader!site2))
gstrAddress3 = QuotesRemoved(llun(rsCoffHeader!site3))
gstrCity = QuotesRemoved(llun(rsCoffHeader!site4))
gstrCountry = QuotesRemoved(llun(rsCoffHeader!site5))
gstrPostCode = QuotesRemoved(llun(rsCoffHeader!sitepostcode))
 
invoice_init:
 
gcurInvoiceNetTotal = 0
gcurInvoiceSettlementDiscountTotal = 0
gcurInvoiceTaxableTotal = 0
gcurInvoiceTaxTotal = 0
gcurInvoiceGrossPayableTotal = 0
curInvoiceBPTotal = 0
 

gstrSuppliersInvoiceNumber = Trim(gstrYardName) & !TransactionNumber
intSuppliersLineNo = 0

lines_loop:

If .EOF Then GoTo invoice_term
If lngStorSuppliersInvoiceNumber <> !TransactionNumber Then GoTo invoice_term

backform.txtProgress = "TransactionEntry no " & lngStorSuppliersInvoiceNumber & " / " & !ItemID
DoEvents
    
' increment line count for this invoice
intSuppliersLineNo = intSuppliersLineNo + 1

' check comments in Transaction and TransactionEntry match

' Comments field is empty for Till Sales
If gboolTillSale Then GoTo Comment_OK

' 3/12/07 Tests suspended. Comments will not match if Delivery covers more than 1 order
'If InStr(rsSalesHeader!comment, gstrRMSOrderNo) = 0 Then GoTo Comment_Problem

If InStr(rsSalesHeader!comment, gstrRMSCoffNo) = 0 Then GoTo Comment_Problem
GoTo Comment_OK

Comment_Problem:
    MsgBox Trim(rsSalesHeader!comment), , "Comments dont match for Transaction " & !TransactionNumber
    GoTo prog_exit

Comment_OK:

' get our productcode using the ItemId

Call getTMProductCodeFromYardItem(!ItemID)
If Not OK Then
    MsgBox !ItemID, , "Cant find stock item with itemID"
    GoTo prog_exit
End If

' store our product code and uofm from the RMS Item Master in local strings
strTMProductCode = rsItem!ItemLookupCode

If rsItem!DepartmentID & rsItem!CategoryID = "11" And rsItem!UnitOfMeasure = "1000" Then
strUOFM = "each"
Else
    strUOFM = rsItem!UnitOfMeasure
End If

' check VAT stored in the line is correct
'VAT
If Abs((Format(price(!Quantity, !price, strUOFM) * RMSVATRate(rsItem!TaxID), "0.00")) - Format(!SalesTax, "0.00")) > 0.01 Then
Call DecipherRMSComment(!comment, True)
    If Trim(rsItem!TaxID) = 0 Then
    MsgBox UCase(Trim(gstrYardName)) & " VAT ERROR!" & Chr(10) & Chr(10) & "Transaction ID: " & Trim(!TransactionNumber) & Chr(10) & "Transaction Entry ID: " & Trim(!id) & Chr(10) & Chr(10) & _
    "Order Number: " & gstrRMSOrderNo & "/" & gstrRMSOrderLine & Chr(10) & "Call-Off Number: " & gstrRMSCoffNo & "/" & gstrRMSCoffLine & Chr(10) & Chr(10) & _
    "NO TAX ID ON THIS PRODUCT (ID: " & Trim(rsItem!id) & ")", vbCritical, "Please note...."
    Else
        MsgBox UCase(Trim(gstrYardName)) & " VAT ERROR!" & Chr(10) & Chr(10) & "Transaction ID: " & Trim(!TransactionNumber) & Chr(10) & "Transaction Entry ID: " & Trim(!id) & Chr(10) & Chr(10) & _
       "Order Number: " & gstrRMSOrderNo & "/" & gstrRMSOrderLine & Chr(10) & "Call-Off Number: " & gstrRMSCoffNo & "/" & gstrRMSCoffLine & Chr(10) & Chr(10) & _
       "RMS VAT: " & Format(!SalesTax, "£#,###0.00") & Chr(10) & "EDI VAT: " & Format(price(!Quantity, !price, strUOFM) * RMSVATRate(rsItem!TaxID), "£#,###0.00"), vbCritical, "Please note...."
        GoTo prog_exit
    End If
End If

' calculate line BP and SP
gcurLineBP = roundup(price(!Quantity, !Cost, strUOFM))
gcurLIneSP = roundup(price(!Quantity, !price, strUOFM))

' is this transaction line a till sale or sop ?

If gboolTillSale Then GoTo till_sale

'********************************************************************************************

' SOP sale

' should never get a negative qty for SOP
If !Quantity < 0 Then
    MsgBox "SOP Transaction " & !TransactionNumber & " has negative quantity "
    GoTo prog_exit
End If

' decipher comment field to get the order and line number etc
Call DecipherRMSComment(!comment, True)

' now create the EDI invoice line
Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, intSuppliersLineNo, gstrRMSOrderNo, CInt(gstrRMSOrderLine), gstrBuyersCallOffNumber, strTMProductCode, "", strTMProductCode, "STD", rsItem!Description, !Quantity, !Cost, strUOFM, gcurLineBP, 0, 0, !price, strUOFM, !SalesTax, !SalesRepID)

GoTo invoiceLine_term

'**********************************************************************************

till_sale:

' Till Sale

If !Quantity < 0 Then
    MsgBox "Till Transaction " & !TransactionNumber & " has negative quantity "
    GoTo prog_exit
End If

gstrRMSOrderNo = gstrBranchLetters & "YARD" & gstrYardLetter
gstrRMSOrderLine = "10"

gstrSuppliersSizeShape = ""

' use the gstrSuppliersProductCode to transfer the Analysis Code
Select Case rsItem!DepartmentID '& "/" & rsItem!CategoryID
    Case 1
        Select Case rsItem!CategoryID
            Case 1, 8
                gstrSuppliersProductCode = "B"
                gstrSuppliersSizeShape = "STD"
            Case 6
                gstrSuppliersProductCode = "B"
                gstrSuppliersSizeShape = "NON-STD"
        End Select
    Case 2
        gstrSuppliersProductCode = "M"
    Case 3
        gstrSuppliersProductCode = "T"
    Case 4
        Select Case rsItem!CategoryID
            Case 4
                gstrSuppliersProductCode = "HB"
            Case 5
                gstrSuppliersProductCode = "ZPALLETS"
            Case 7
                gstrSuppliersProductCode = "ZPACKING"
            Case 9
                gstrSuppliersProductCode = "ZSUNDRY"
            Case 11, 13
                gstrSuppliersProductCode = "ZZ"
        End Select
    Case 5
        gstrSuppliersProductCode = "EFLOORING"
    Case 6
        gstrSuppliersProductCode = "QPORO"
    Case 7
        gstrSuppliersProductCode = "LPSSP"
End Select
'Select Case rsItem!DepartmentID
'Case 1
'    gstrSuppliersProductCode = "B"
'Case 2
'    gstrSuppliersProductCode = "M"
'Case 3
'    gstrSuppliersProductCode = "T"
'Case 4
'    Select Case rsItem!CategoryID
'    Case 4
'        gstrSuppliersProductCode = "HB"
'    Case 5
'        gstrSuppliersProductCode = "ZPALLETS"
'    End Select
'End Select

' get the sales rep initials
Call getRMSSalesperson(!SalesRepID)
If Not OK Then
    gstrSalesRepInitials = "PJR"
Else
    gstrSalesRepInitials = rsTemp!Number
End If

Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, intSuppliersLineNo, gstrRMSOrderNo, CInt(gstrRMSOrderLine), gstrBuyersCallOffNumber, gstrSuppliersProductCode, "", strTMProductCode, "STD", rsItem!Description, !Quantity, !Cost, strUOFM, gcurLineBP, 0, 0, !price, strUOFM, !SalesTax, gstrSalesRepInitials)

'***********************************************************************************
invoiceLine_term:


' add into invoice BP total
curInvoiceBPTotal = curInvoiceBPTotal + gcurLineBP

' add into SP & VAT into accumulators for this invoice
' think about this. RMS doesnt give us BP tax. We calculate this on the total but it isnt used anyway
gcurInvoiceNetTotal = gcurInvoiceNetTotal + gcurLIneSP
gcurInvoiceTaxTotal = gcurInvoiceTaxTotal + !SalesTax



next_invoiceLine:
.MoveNext
GoTo lines_loop



invoice_term:

' create the EDI invoice header
' do this before we mark the invoice in the yard so if anything goes wrong we will
' generate a second sales invoice

' first check that our SP accumulators agree with the RMS header SP net and tax

If Abs(gcurInvoiceNetTotal - (rsSalesHeader!Total - rsSalesHeader!SalesTax)) > 0.01 Then
    MsgBox "Calculated " & gcurInvoiceNetTotal & " found " & rsSalesHeader!Total - rsSalesHeader!SalesTax, , "Non fatal error - Transaction " & rsSalesHeader!TransactionNumber & " total Net error"
End If

If Abs(gcurInvoiceTaxTotal - rsSalesHeader!SalesTax) > 0.01 Then
    MsgBox "Calculated " & gcurInvoiceTaxTotal & " found " & rsSalesHeader!SalesTax, , "Non fatal error - Transaction " & rsSalesHeader!TransactionNumber & " total VAT error"
End If

' now set the BP side of things to create the EDI Invoice
'VAT
gcurInvoiceNetTotal = curInvoiceBPTotal
gcurInvoiceTaxableTotal = curInvoiceBPTotal
gcurInvoiceTaxTotal = roundup(gcurInvoiceTaxableTotal * RMSVATRate(rsItem!TaxID))
gcurInvoiceGrossPayableTotal = gcurInvoiceTaxableTotal + gcurInvoiceTaxTotal

With rsSalesHeader

Call createEDIInvoiceHeader(Trim(gstrYardName) & Format(Now, "dd/mm/yy hh:mm:ss"))

End With ' rssalesheader

FRED:
' mark all line of invoice in RMS as invoiced by suffix "/@"

'MsgBox lngStorSuppliersInvoiceNumber, , "Trans"

' transaction header table
TSQL = "UPDATE " & gstrYardInvoiceHeaderTable & " SET COMMENT = COMMENT & '/@' WHERE TransactionNUmber = " & lngStorSuppliersInvoiceNumber
dbYard.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' transaction lines table
TSQL = "UPDATE " & gstrYardInvoiceLineTable & " SET COMMENT = COMMENT & '/@' WHERE TransactionNUmber = " & lngStorSuppliersInvoiceNumber
dbYard.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

GoTo invoice_loop

prog_term:

MsgBox "OK", , "All invoices transferred"

prog_exit:
'MsgBox "Transaction Number is " & lngStorSuppliersInvoiceNumber, , "You may need to delete lines from dbo_EDI_in_InvoiceLine"
backform.txtProgress.Visible = False
DoEvents


End With ' rssalesline
End Sub

Public Function RMSVATRate(TempTaxID As Integer) As Currency

Dim rsRMSVATRate As ADODB.Recordset
Dim Connection As ADODB.Connection
Dim ConnectionString As String

Set Connection = New ADODB.Connection
ConnectionString = "Driver={SQL Server};Server=192.168.29.2;Uid=sa;Pwd=bowie;Database=" & gstrYardName
Connection.Open ConnectionString

Set rsRMSVATRate = New ADODB.Recordset
Set rsRMSVATRate.ActiveConnection = Connection
rsRMSVATRate.CursorType = adOpenKeyset
rsRMSVATRate.LockType = adLockBatchOptimistic
rsRMSVATRate.Open "SELECT * FROM Tax WHERE ID = '" & TempTaxID & "'", ConnectionString, , , adCmdText

If rsRMSVATRate.EOF And rsRMSVATRate.BOF Then
RMSVATRate = 0.175
Else
    RMSVATRate = rsRMSVATRate!Percentage / 100
End If

End Function
