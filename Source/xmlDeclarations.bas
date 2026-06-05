Attribute VB_Name = "xmlDeclarations"
Option Explicit

' IF YOU ADD VARIABLES HERE REMEMBER TO INITIALISE THEM IN NODEINITEVENT

' InvoiceHeader fields

Public gstrAddress1 As String * 30
Public gstrAddress2 As String * 30
Public gstrAddress3 As String * 30
Public gstrBuyersCallOffNumber As String ' Keep as string because suppliers key in order number by mistake
                                     ' Test for numeric later
Public gstrBuyersCodeForSupplier As String
Public gstrCity As String * 30
'Public gstrCountry As String * 30
Public gdteDeliveryDate As Date
Public gstrDeliveryNoteReference As String * 15
Public gstrInvoiceCurrency As String
Public gdteInvoiceDate As Date
Public gstrPostCode As String * 10
Public gstrState As String * 30
Public gstrSuppliersInvoiceNumber As String
Public gstrSuppliersCodeForBuyer As String
Public gdteTaxPointDate As Date
Public gstrVATCode As String

' next field is not transferred to Access tables but just used for hash total

Public gcurInvoiceHashTotal As Currency ' accumulates line totals for final check before writing header

' InvoiceLine Fields as arrays

Public gstrBuyersOrderNumber As String
Public SuppliersLineNumber As Integer
Public gstrSuppliersProductCode As String
Public gstrSuppliersSizeShape As String
Public gstrSuppliersDescription As String * 60
Public gintLength As Integer
Public gintWidth As Integer
Public gintThickness As Integer
Public BuyersProductCode As String
Public gcurQty As Currency
Public BPGBP As Currency
Public BPcurncy As Currency
Public Per As String
Public gcurBPLineVal As Currency

Public BPDiscountPercent As Currency
Public BPDiscValGBP As Currency

Public PackSize As Currency

' InvoiceTotal fields

Public gcurInvoiceNetTotal As Currency
Public gcurInvoiceSettlementDiscountTotal As Currency
Public gcurInvoiceTaxableTotal As Currency
Public gcurInvoiceTaxTotal As Currency
Public gcurInvoiceNetPayableTotal As Currency
Public gcurInvoiceGrossPayableTotal As Currency

Public gboolEAN As Boolean
Public gboolPrintFlag As Boolean
Public gboolImportFlag As Boolean
Public gboolSaveNow As Boolean              ' indicates when to store variables such as Address lines
                                            ' which can occur many times in an invoice
Public gboolTrace As Boolean                ' used in xmlpurchaseInvoice
Public gstrDocumentReference As String      ' used in xmlpurchaseInvoice
Public gstrTotalType As String              ' used in xmlpurchaseInvoice
Public gstrPartyIdentityType As String      ' used in xmlpurchaseInvoice
Public gstrFilePath As String               ' used in xmlPurchaseInvoice
Public gstrSourceFileName As String         ' used in xmlPurchaseInvoice
Public gstrTargetFileName As String         ' used in xmlPurchaseInvoice
Public gstrPartyRole As String
Public gintInvoiceCount As Integer
Public gstrAdressType As String * 1         ' Supplier, Buyer or Delivery

Public gstrYardName As String
Public gstrYardLetter As String * 1
Public gstrYardInvoiceHeaderTable As String
Public gstrYardInvoiceLineTable As String
Public gstrYardItemTable As String
Public gstrYardSalesRepTable As String
Public rsSalesHeader As Recordset           ' dbo_Transaction
Public rsSalesLines As Recordset            ' dbo_TransactionEntry
Public rsItem As Recordset
Public Sub createEDIInvoiceHeader(SourceFile As String)
On Error GoTo error_handler

' all variables must be stored in global variables

qsql = "INSERT INTO dbo_EDI_in_Invoice_Head ("
qsql = qsql & "BuyersCodeForSupplier,SuppliersAccountNumber,SuppliersInvoiceNumber,AdviceNote,BuyersCallOffNumber,DeliveryDate,TaxPointDate,"
qsql = qsql & "LineValueTotal,SettlementDiscountTotal,TaxableTotal,TaxTotal,GrossPayableTotal,"
qsql = qsql & "CurrencyCode,RejectCount,VATCode,SourceFile,Address1, "
qsql = qsql & "Address2,Address3,City,State,Country,Postcode) "

qsql = qsql & "VALUES ('" & UCase(gstrBuyersCodeForSupplier) & "'," '
qsql = qsql & "'" & UCase(gstrSuppliersCodeForBuyer) & "',"
qsql = qsql & "'" & UCase(gstrSuppliersInvoiceNumber) & "',"
qsql = qsql & "'" & UCase(gstrDeliveryNoteReference) & "',"
qsql = qsql & "'" & UCase(gstrBuyersCallOffNumber) & "',"
qsql = qsql & "'" & Format(gdteDeliveryDate, "Short Date") & "',"
qsql = qsql & "'" & Format(gdteTaxPointDate, "Short Date") & "',"

qsql = qsql & Str(gcurInvoiceNetTotal) & ","
qsql = qsql & Str(gcurInvoiceSettlementDiscountTotal) & ","
qsql = qsql & Str(gcurInvoiceTaxableTotal) & ","
qsql = qsql & Str(gcurInvoiceTaxTotal) & ","
qsql = qsql & Str(gcurInvoiceGrossPayableTotal) & ","

qsql = qsql & "'" & gstrInvoiceCurrency & "',"
qsql = qsql & "0,"
qsql = qsql & "'" & gstrVATCode & "',"
qsql = qsql & "'" & SourceFile & "',"
qsql = qsql & "'" & UCase(gstrAddress1) & "',"

qsql = qsql & "'" & UCase(gstrAddress2) & "',"
qsql = qsql & "'" & UCase(gstrAddress3) & "',"
qsql = qsql & "'" & UCase(gstrCity) & "',"
qsql = qsql & "'" & UCase(gstrState) & "',"
qsql = qsql & "'" & UCase(gstrCountry) & "',"

qsql = qsql & "'" & UCase(gstrPostCode) & "')"

FRED:
dbCM.Execute qsql
DoEvents ' make sure that the record has been rewritten
If dbCM.RecordsAffected = 0 Then
   If CreateRecordError("CreateEDIInvoiceLine", gstrSuppliersInvoiceNumber) = vbRetry Then GoTo FRED
End If
Exit Sub
error_handler:
MsgBox Err, , "SQL error in CreateEDIInvoiceLine"
Resume Next
End Sub
Public Sub createEDIInvoiceLine(SuppliersInvoiceNumber As String, SuppliersLineNumber As Integer, BuyersOrderNumber As String, BuyersOrderLineNumber As Integer, BuyersCallOffNumber As String, ProductCodeSupplier As String, EANCode As String, BuyersProductCode As String, sizeshape As String, SuppliersDecsription As String, qty As Currency, BP As Currency, Per As String, BPLineVal As Currency, BPDiscountPercent As Currency, BPDiscVal As Currency, SPGBP As Currency, SPPer As String, lineVAT As Currency, salesperson As String)
On Error GoTo error_handler:

' ProductCodeSupplier passed to this routine s/be 15 characters properly justified

qsql = "INSERT INTO dbo_EDI_in_Invoice_Line ("
qsql = qsql & "BuyersCodeForSupplier,SuppliersInvoiceNumber,SuppliersLineNumber,BuyersOrderNumber,BuyersOrderLineNumber,BuyersCallOffNumber,"
qsql = qsql & "SuppliersProductCode,BuyersProductCode,EANCode,sizeshape,SuppliersDescription,"
qsql = qsql & "Qty,BP,Per,BPLineVal,BPDiscountPerCent,BPDiscVal,revisionNo,"
qsql = qsql & "GoodsTheoLineGBP,BandTheoLineGBP,CraneTheoLineGBP,SupplierTheoLineGBP,HaulierTheoLineGBP,BPLineUnderChargeGBP,"
qsql = qsql & "SPGBP,SPPer,LineVAT,Salesperson)"

qsql = qsql & "VALUES ('" & UCase(gstrBuyersCodeForSupplier) & "',"
qsql = qsql & "'" & UCase(SuppliersInvoiceNumber) & "',"
qsql = qsql & SuppliersLineNumber & ","
qsql = qsql & "'" & UCase(convertOrderNumber(BuyersOrderNumber)) & "',"
qsql = qsql & BuyersOrderLineNumber & ","
qsql = qsql & "'" & UCase(BuyersCallOffNumber) & "',"

' ProductCodeSupplier is used to save confusion with global gstrSuppliersProductCode

qsql = qsql & "'" & UCase(ProductCodeSupplier) & "',"
qsql = qsql & "'" & UCase(BuyersProductCode) & "',"
qsql = qsql & "'" & UCase(EANCode) & "',"
qsql = qsql & "'" & UCase(Trim(sizeshape)) & "',"
qsql = qsql & "'" & UCase(SuppliersDecsription) & "',"

qsql = qsql & Str(qty) & ","
qsql = qsql & Str(BP) & ","
qsql = qsql & "'" & Per & "',"
qsql = qsql & Str(BPLineVal) & ","
qsql = qsql & Str(BPDiscountPercent) & ","
qsql = qsql & Str(BPDiscVal) & ","
qsql = qsql & "999,"

' The following fields and BuyersOrderLineNumber above are only used for our Yards.

' For normal suppliers they will be completed with blanks and zeroes here but will then be
' overwritten in invoicing when the correct order is located

If InStr(UCase(gstrSuppliersDescription), UCase(gconstHaulageIdentifier)) > 0 Then
    ' Haulage
    qsql = qsql & "0,"
    qsql = qsql & "0,"
    qsql = qsql & "0,"
    qsql = qsql & "0,"
    ' may need to multiply SP to give BP in next line
    qsql = qsql & Str(BPLineVal) & ","
    qsql = qsql & "0,"
Else
    ' regular products
    qsql = qsql & Str(BPLineVal) & ","
    qsql = qsql & "0,"
    qsql = qsql & "0,"
    qsql = qsql & Str(BPLineVal) & ","
    qsql = qsql & "0,"
    qsql = qsql & "0,"
End If

qsql = qsql & SPGBP & ","
qsql = qsql & "'" & SPPer & "',"
qsql = qsql & lineVAT & ","
qsql = qsql & "'" & salesperson & "')"

FRED:
dbCM.Execute qsql

DoEvents ' make sure that the record has been rewritten
If dbCM.RecordsAffected = 0 Then
   If CreateRecordError("CreateEDIInvoiceLine", gstrSuppliersInvoiceNumber) = vbRetry Then GoTo FRED
End If
Exit Sub
error_handler:
MsgBox Err, , "SQL error in CreateEDIInvoiceLine"
Resume Next

End Sub
Public Sub updateEDIInvoiceLine(SuppliersInvoiceNumber As String, SuppliersLineNumber As Integer, BPGBP As Currency, SPGBP As Currency, SPPer As String, lineVAT As Currency, salesperson As String)

' updates dbo_EDI_in_Invoice_Line with SP related data when there is no SP order to get this from
' initial use is for our own yards only

qsql = "UPDATE dbo_EDI_in_Invoice_Line SET "
                     
            qsql = qsql & " GoodsTheoLineGBP = BPGBP,"
            qsql = qsql & " BandTheoLineGBP = 0,"
            qsql = qsql & " CraneTheoLineGBP = 0,"
            ' BPExpectedSupplierLineGBP includes Haulage if works haulage
            qsql = qsql & " SupplierTheoLineGBP = " & BPGBP & ","
            qsql = qsql & " HaulierTheoLineGBP = 0,"
            qsql = qsql & " BPLineUnderChargeGBP = 0,"
            qsql = qsql & " SPGBP = " & SPGBP & ","
            qsql = qsql & " SPper = '" & SPPer & "',"
            qsql = qsql & " LineVAT = " & lineVAT & ","
            qsql = qsql & " Salesperson = '" & salesperson & "',"
            'qsql = qsql & " BuyersOrderlineNumber = " & rsSopLine![dbo_sop_lines.Line] & ","
            'sql = qsql & " BuyersProductCode = '" & TMProductCode & "',"
            'qsql = qsql & " SizeShape = '" & strSizeShape & "'"
          
            qsql = qsql & " WHERE BUYERSCODEFORSUPPLIER = '" & gstrBuyersCodeForSupplier & "'"
            qsql = qsql & " AND SUPPLIERSINVOICENUMBER = '" & SuppliersInvoiceNumber & "'"
            qsql = qsql & " AND SUPPLIERSLINENUMBER = " & SuppliersLineNumber
FRED:
            dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough
            
            DoEvents ' make sure that the record has been rewritten
            If dbCM.RecordsAffected = 0 Then
                If CreateRecordError("Line Update", SuppliersInvoiceNumber) = vbRetry Then GoTo FRED
            End If
End Sub
Public Sub InitInvoiceHeaderAndTotals(suppliercode)

       
    ' this initialises fields in dbo_EDI_in_Invoice_Head and is common to all suppliers
    
    
    gboolSaveNow = False
    
    gstrAddress1 = gconstEmptyString
    gstrAddress2 = gconstEmptyString
    gstrAddress3 = gconstEmptyString
    gstrBuyersCodeForSupplier = suppliercode '*****
    gstrCity = gconstEmptyString
    gstrCountry = gconstEmptyString
    gdteDeliveryDate = gconst1900
    gstrDeliveryNoteReference = gconstEmptyString
    gstrInvoiceCurrency = gconstGBP
    gdteInvoiceDate = gconst1900
    gstrPostCode = gconstEmptyString
    gstrState = gconstEmptyString
    gstrSuppliersInvoiceNumber = gconstEmptyString
    gdteTaxPointDate = gconst1900
    gstrVATCode = gconstEmptyString
           
    ' initialise all invoice total fields too
    
    gcurInvoiceNetTotal = 0
    gcurInvoiceSettlementDiscountTotal = 0
    gcurInvoiceTaxableTotal = 0
    gcurInvoiceTaxTotal = 0
    gcurInvoiceNetPayableTotal = 0
    gcurInvoiceGrossPayableTotal = 0
    
    gcurInvoiceHashTotal = 0 ' our total
    
        
End Sub


Public Sub InitInvoiceLine()

      
    SuppliersLineNumber = 0
    gstrSuppliersProductCode = gconstEmptyString
    gstrSuppliersDescription = gconstEmptyString
    BuyersProductCode = gconstEmptyString
    gcurQty = 0
    BPGBP = 0
    BPcurncy = 0
    Per = gconstEmptyString
    gcurBPLineVal = 0
    
    BPDiscountPercent = 0
    BPDiscValGBP = 0

End Sub


