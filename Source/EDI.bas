Attribute VB_Name = "EDI"
Option Explicit

' BP prices per after discounts deducted
Public GoodsNetGBP As Currency
Public BandNetGBP As Currency
Public CraneNetGBP As Currency
Public HaulNetGBP As Currency
Public SPGBP As Currency
Public BPNetGBP As Currency ' GoodsNetGBP + BandNetGBP + CraneNetGBP

Public BPper As String
Public HaulPer As String
Public SPPer As String

Public RevisionNo As String
Public EDI_Branch As String
Public EDI_Undercharge As Boolean

Public gboolEDICredit As Boolean

Public Sub StoreFailure(ByVal FailWho As String, ByVal FailWhy As String, _
ByRef DbStoreFailure1 As String, ByRef DbStoreFailure2 As String, ByRef DbStoreFailure3 As String, ByRef DbStoreFailure4 As String, ByRef DbStoreFailure5 As String, _
ByRef DbStoreFailure6 As String, ByRef DbStoreFailure7 As String, ByRef DbStoreFailure8 As String, ByRef DbStoreFailure9 As String, ByRef DbStoreFailure10 As String)

If Trim(DbStoreFailure1) = "" Then
DbStoreFailure1 = Trim(Left(FailWho & " - " & FailWhy, 150))
Else
    If Trim(DbStoreFailure2) = "" Then
    DbStoreFailure2 = Trim(Left(FailWho & " - " & FailWhy, 150))
    Else
        If Trim(DbStoreFailure3) = "" Then
        DbStoreFailure3 = Trim(Left(FailWho & " - " & FailWhy, 150))
        Else
            If Trim(DbStoreFailure4) = "" Then
            DbStoreFailure4 = Trim(Left(FailWho & " - " & FailWhy, 150))
            Else
                If Trim(DbStoreFailure5) = "" Then
                DbStoreFailure5 = Trim(Left(FailWho & " - " & FailWhy, 150))
                Else
                    If Trim(DbStoreFailure6) = "" Then
                    DbStoreFailure6 = Trim(Left(FailWho & " - " & FailWhy, 150))
                    Else
                        If Trim(DbStoreFailure7) = "" Then
                        DbStoreFailure7 = Trim(Left(FailWho & " - " & FailWhy, 150))
                        Else
                            If Trim(DbStoreFailure8) = "" Then
                            DbStoreFailure8 = Trim(Left(FailWho & " - " & FailWhy, 150))
                            Else
                                If Trim(DbStoreFailure9) = "" Then
                                DbStoreFailure9 = Trim(Left(FailWho & " - " & FailWhy, 150))
                                Else
                                    If Trim(DbStoreFailure10) = "" Then
                                    DbStoreFailure10 = Trim(Left(FailWho & " - " & FailWhy, 150))
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    End If
End If
DoEvents

End Sub

Public Sub EDIHeaderError(Invoice As String, Supplier As String, msg As String, Dept As String)

If gboolValidateOnly Then
    Printer.Print
    Printer.FontBold = True
    Printer.Print "** " & UCase(Trim(Dept)) & " ** "
    'Printer.Print "**** ";
    Printer.FontBold = False
    Call split_text(msg, 90, 0)
    'Printer.Print msg
    
    'If DbStoreFailure = "" Then DbStoreFailure = msg
    
Else
    'MsgBox msg, , Trim(Supplier) & " EDI Invoice " & invoice
End If
gboolBadHeaderFlag = True
End Sub

Public Sub EDIInvoiceCheck(andy As String, ByVal JustOneSupplier As String, ByVal JustOneInvoice As String)

' this routine reads tables EDI_in_Invoice_Head and EDI_in_Invoice_Line

' separate routine ????? prints the invoice

' invoices that pass are written to
'   siheadtmp and sidettmp
'   piheadtmp and pidettmp
'   sidetpendhaul
' and are then deleted from the tables

' invoices that fail are reported and left in the tables to be amended

Dim intImportedInvoiceCount As Integer
Dim boolIgnoreDynamics As Boolean
Dim boolYard As Boolean
Dim boolTryAgain As Boolean

Dim intProblemCount As Integer ' counts number of cut & stick lines on an order

' dont allow branch to be changed whilst this is running
menu.mnuSwBr.Enabled = False
DoEvents

' boolIgnoreDynamics true is only used for testing
boolIgnoreDynamics = False
If boolIgnoreDynamics Then
    If MsgBox("Proceed ?", vbYesNo + vbCritical + vbDefaultButton2, "Check is ignoring duplicates") = vbNo Then GoTo prog_exit
End If

Dim strSizeShape As String * 12
Dim strSuppliersProductCode As String '* 15

Dim storSuppliersInvoiceNumber As String
Dim storTMSupplierCode As String
Dim storCoffNumber As Long
Dim storCustomer As String * 10
Dim storAdviceNote As String
Dim stor_InvAddrCode As String * 15
Dim storSPDisc As Currency
Dim storBuyersOrderLineNumber As Integer

Dim lstDealNos As String
Dim HeaderNote As String * 30
'Dim revisionNo As String
Dim TMProductCode As String
Dim LineUnderCharge As Currency
Dim SPInvoiceNo As String
Dim PMVoucher As String
Dim sizeshape As String
Dim wrkPLInvoiceDate As Date
Dim SPVATCode As String
Dim SPVATRate As Currency
Dim strAnalysisCode As String

'' BP prices per after discounts deducted
'Dim GoodsNetGBP As Currency
'Dim BandNetGBP As Currency
'Dim CraneNetGBP As Currency
'Dim HaulNetGBP As Currency
'Dim SPGBP As Currency
'Dim BPNetGBP As Currency ' GoodsNetGBP + BandNetGBP + CraneNetGBP
'
'Dim BPper As String
'Dim HaulPer As String
'Dim SPPer As String

' Line (extended) prices
Dim BPExpectedSupplierLineGBP As Currency
Dim BPExpectedHaulierLineGBP As Currency
Dim BPLineUnderchargeGBP As Currency
Dim SPLineGBP As Currency
Dim SPLineCurncy As Currency
Dim SPLineDiscGBP As Currency
Dim SPLineDiscCurncy As Currency

' BP totals to check that the suppliers BP invoice adds up
Dim BPSuppliersTotalNetGBP As Currency
Dim BPSuppAndHaulgeTotalNetGBP As Currency
Dim BPExpectedInvoiceTotalGBP As Currency
Dim BPTotalVAT As Currency
Dim BPTotalGross As Currency

' Total SP Invoice prices needed to create the invoice header
Dim SPTotalNetGBP As Currency
Dim SPTotalNonDiscountedNetGBP As Currency
Dim SPTotalDiscGBP As Currency
Dim SPTotalVATGBP As Currency

Dim curLineQty As Currency

Dim DbStoreSupp As String
Dim DbStoreFile As String
Dim DbStoreInv As String
Dim DbStoreAdvice As String
Dim DbStoreOrder As String
Dim DbStoreCoff As String
Dim DbStoreDelDate As String
Dim DbStoreInvDate As String
Dim DbStoreResult As String
Dim DbStoreFailure As String
Dim DbStoreFailure1 As String
Dim DbStoreFailure2 As String
Dim DbStoreFailure3 As String
Dim DbStoreFailure4 As String
Dim DbStoreFailure5 As String
Dim DbStoreFailure6 As String
Dim DbStoreFailure7 As String
Dim DbStoreFailure8 As String
Dim DbStoreFailure9 As String
Dim DbStoreFailure10 As String
Dim DbStoreStatus As String

Dim wrkEmailList As String

'#########################################
Dim wrkCoffNo As Long
Dim wrkOrderNo As String
Dim wrkOrderLine As Long
Dim wrkQty As Currency
Dim wrkBP As Currency
Dim wrkDelDate As String
Dim rsTryAndUseCoffNo As ADODB.Recordset
Dim wrkMatchCount As Long
Dim wrkProductCode As String
Dim wrkAnalysisCode As String
Dim wrkSizeShape As String
Dim wrkLineNo As Long
Dim wrkDorE As String
Dim AlreadyCheckedProduct As Boolean
Dim StoreSuppInv As String
Dim StoreSuppLine As Long
Dim EdiBodyText As String
Dim AlreadyAskedAboutNewRoutine As Boolean
Dim SkipNewRoutine As Boolean
Dim FailedNewRoutine As Boolean
'#########################################

Dim GoAheadAndCreateUC As Boolean
Dim FlagFailureAsUC As Boolean

' ***********************************************************************************
intImportedInvoiceCount = 0
Screen.MousePointer = 11
menu.txtProgress = "Checking 1 branch per invoice"
DoEvents

DbStoreFailure = ""
DbStoreFailure1 = ""
DbStoreFailure2 = ""
DbStoreFailure3 = ""
DbStoreFailure4 = ""
DbStoreFailure5 = ""
DbStoreFailure6 = ""
DbStoreFailure7 = ""
DbStoreFailure8 = ""
DbStoreFailure9 = ""
DbStoreFailure10 = ""
DoEvents

' we want to process one branch at a time
' we can only identify a branch by the order prefix letters in order lines
' there could be a mix of order numbers from different branches on an invoice and we don't want that

' make recordset of all unique supplier invoice numbers for invoice lines for this branches orders
' remember that BUYERSORDERNUMBER is TM order number

If BPEDIInbox.cboBranch <> "TESTING" Then
qsql = "SELECT DISTINCT BuyersCodeForSupplier, SuppliersInvoiceNumber FROM dbo_EDI_in_Invoice_Line"
Else
    qsql = "SELECT DISTINCT BuyersCodeForSupplier, SuppliersInvoiceNumber FROM dbo_EDI_in_Invoice_Line_TEST"
End If

If JustOneSupplier <> "" And JustOneInvoice <> "" Then
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & JustOneSupplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & JustOneInvoice & "'"
Else
    If ShowEDIStockInbox = True Then
    qsql = qsql & " WHERE LEFT(BuyersOrderNumber,2) = 'TS'"
    Else
        If gstrBranchLetters <> "HQ" Then
        qsql = qsql & " WHERE LEFT(BuyersOrderNumber,2) = '" & gstrBranchLetters & "'"
        End If
    End If
qsql = qsql & " ORDER BY BuyersCodeForSupplier ASC, SuppliersInvoiceNumber ASC"
End If

'THIS SECTION IGNORES INVOICES BEING USED FOR TESTING
'If DBUser <> "SEJ" Then
'qsql = qsql & " AND BuyersCodeForsupplier <> 'IBSTOC0001' AND SuppliersInvoiceNumber <> '5568449'"
'End If

' not correct use of rsEDIInvoiceHead but we need rsEDIInvoiceLine below
Set rsEDIInvoiceHead = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
If rsEDIInvoiceHead.EOF Or rsEDIInvoiceHead.BOF Then
    MsgBox "There are no invoices for your branch", vbOKOnly, "EDI Suppliers"
    GoTo prog_exit
End If

EdiBodyText = ""
AlreadyAskedAboutNewRoutine = False
SkipNewRoutine = False
DoEvents

With rsEDIInvoiceHead
.MoveFirst

' process each of the invoice numbers to make sure it only has TM order numbers for this branch

Do Until .EOF

    ' get all invoice lines for this invoice
    
    If BPEDIInbox.cboBranch <> "TESTING" Then
    qsql = "SELECT BUYERSORDERNUMBER FROM dbo_EDI_in_Invoice_Line"
    Else
        qsql = "SELECT BUYERSORDERNUMBER FROM dbo_EDI_in_Invoice_Line_TEST"
    End If
    
    qsql = qsql & " WHERE SUPPLIERSINVOICENUMBER = '" & !SuppliersInvoiceNumber & "'"
    Set rsEDIInvoiceLine = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
    If rsEDIInvoiceLine.EOF Or rsEDIInvoiceLine.BOF Then
        MsgBox "Invoice with no lines", , "Balls up 1"
        GoTo prog_exit
    End If

    rsEDIInvoiceLine.MoveFirst
    
    ' process each line for this invoice

    Do Until rsEDIInvoiceLine.EOF

        ' do any lines for this invoice not start with branchletters ?
        ' if yes stop processing for the order numbers to be sorted
        If gstrBranchLetters <> "HQ" Then
            If ShowEDIStockInbox = True Then
                If Left(rsEDIInvoiceLine!BuyersOrderNumber, 2) <> "TS" Then
                MsgBox "Invoice " & rsEDIInvoiceLine!SuppliersInvoiceNumber & " covers orders from more than one of our offices", , "Major EDI problem for your branch"
                GoTo prog_exit
                End If
            Else
                If Left(rsEDIInvoiceLine!BuyersOrderNumber, 2) <> gstrBranchLetters Then
                    If JustOneSupplier = "" And JustOneInvoice = "" Then
                    MsgBox "Invoice " & rsEDIInvoiceLine!SuppliersInvoiceNumber & " covers orders from more than one of our offices", , "Major EDI problem for your branch"
                    GoTo prog_exit
                    End If
                End If
            End If
        End If

    rsEDIInvoiceLine.MoveNext

    Loop ' rsEDIInvoiceLine

' get the next invoice number

.MoveNext
Loop ' rsEDIInvoiceHead

End With ' rsEDIInvoiceHead

' We now know that every invoice has lines that are just for this branch

' **********************************************************************************

' could do a bit of work here for suppliers who can't tell us our order line number
' if the field is empty but the order only has one line we can insert the lineNo now

' **********************************************************************************

' Make a new recordset of all the invoice lines for this branch
' this saves us requiring the branch letters or order number in the header in rsEDIInvoiceLine

If BPEDIInbox.cboBranch <> "TESTING" Then
qsql = "SELECT * FROM dbo_EDI_in_Invoice_Line "
Else
    qsql = "SELECT * FROM dbo_EDI_in_Invoice_Line_TEST "
End If

If JustOneSupplier <> "" And JustOneInvoice <> "" Then
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & JustOneSupplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & JustOneInvoice & "'"
Else
    If ShowEDIStockInbox = True Then
    qsql = qsql & " WHERE LEFT(BuyersOrderNumber,2) = 'TS'"
    Else
        If gstrBranchLetters <> "HQ" Then
        qsql = qsql & " WHERE LEFT(BuyersOrderNumber,2) = '" & gstrBranchLetters & "'"
        End If
    End If
End If

'THIS SECTION IGNORES INVOICES BEING USED FOR TESTING
'If DBUser <> "SEJ" Then
'qsql = qsql & " AND BuyersCodeForsupplier <> 'IBSTOC0001' AND SuppliersInvoiceNumber <> '5568449'"
'End If

qsql = qsql & " ORDER BY SUPPLIERSINVOICENUMBER,SUPPLIERSLINENUMBER"
Set rsEDIInvoiceLine = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
If rsEDIInvoiceLine.EOF Or rsEDIInvoiceLine.BOF Then
  MsgBox "No invoice lines", , "Balls up 2"
  GoTo prog_exit
End If

'********************************************************************************************

next_invoice:

' process all invoice lines in rsEDIInvoiceLine

With rsEDIInvoiceLine

DbStoreFailure = ""
DbStoreFailure1 = ""
DbStoreFailure2 = ""
DbStoreFailure3 = ""
DbStoreFailure4 = ""
DbStoreFailure5 = ""
DbStoreFailure6 = ""
DbStoreFailure7 = ""
DbStoreFailure8 = ""
DbStoreFailure9 = ""
DbStoreFailure10 = ""
DoEvents

If .EOF Then GoTo prog_term

' init a new BP invoice

gboolBadHeaderFlag = False
gboolBadLineFlag = False
boolTryAgain = False
storSuppliersInvoiceNumber = Trim(!SuppliersInvoiceNumber)
storCustomer = gconstEmptyString
storCoffNumber = 0
lstDealNos = gconstEmptyString
BPSuppliersTotalNetGBP = 0
SPTotalNetGBP = 0
storSPDisc = 0
BPExpectedInvoiceTotalGBP = 0
BPSuppAndHaulgeTotalNetGBP = 0

menu.txtProgress = storSuppliersInvoiceNumber
DoEvents

' get the suppliers invoice header record for storSuppliersInvoiceNumber into rsEDIInvoiceHead

Call getEDIinHeader(!BuyersCodeForsupplier, storSuppliersInvoiceNumber)
If Not OK Then
    MsgBox "Invoice " & storSuppliersInvoiceNumber, , "Invoice lines without header" ' cant go on
    GoTo prog_exit
End If

storTMSupplierCode = Trim(rsEDIInvoiceHead!BuyersCodeForsupplier)
storAdviceNote = Trim(rsEDIInvoiceHead!AdviceNote)

If Trim(rsEDIInvoiceHead!doctype) = "C" Then
    gboolEDICredit = True
    gboolBadHeaderFlag = True
Else
    gboolEDICredit = False
End If


If gboolValidateOnly Then
    Call EDIHeaderPrint(andy)
End If

Select Case Trim(storTMSupplierCode)
Case "TAYLOR0001"
    boolYard = True
Case Else
    boolYard = False
End Select

gboolTillSale = False
If IsNumeric(rsEDIInvoiceHead!BuyersCallOffNumber) Then
  If (Trim(rsEDIInvoiceHead!BuyersCodeForsupplier) = "TAYLOR0001" And CLng(Left(rsEDIInvoiceHead!BuyersCallOffNumber, 10)) = 0) Then

    ' till sales have no Call-Off so most checks cant be done
    
    gboolTillSale = True
    GoTo test_unique
  End If
End If

If gboolEDICredit Then GoTo header_term

'************************************************************************

' now test the Invoice Header

' get the supplier record to calculate invoice due date later
Call getSupplier(storTMSupplierCode)
If Not OK Then
    Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Cant find supplier record " & storTMSupplierCode, "IT")
    
    Call StoreFailure("IT", "Cant find supplier record " & storTMSupplierCode, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    
End If

' Weinerberger cant supply us with Call_off number so we have to look for an open Call-Off here
' using order number only

'GUESS CALL-OFF NUMBER
storCoffNumber = 0
'If (Trim(!BuyersCodeForsupplier) = "WIENER0001") Or (Trim(!BuyersCodeForsupplier) = "OPTIRO0001") Then
'    Call getFirstCoffLineForOrder(storTMSupplierCode, !BuyersOrderNumber, !SuppliersProductCode, !EANCode, !sizeshape)
'    If Not OK Then
'        Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Cant find an open Call Off for " & Trim(!BuyersOrderNumber))
'    Else
'        ' could check that the call-off date is within reason before going on
'
'        ' store the guessed number
'        storCoffNumber = rsCoffLine!coff_no
'
'        ' update EDIheader in database with storCoffNumber
'
'        qsql = "UPDATE dbo_EDI_in_Invoice_Head SET "
'        qsql = qsql & " BuyersCallOffNumber = '" & storCoffNumber & "'"
'        qsql = qsql & " WHERE BUYERSCODEFORSUPPLIER = '" & storTMSupplierCode & "'"
'        qsql = qsql & " AND SUPPLIERSINVOICENUMBER = '" & storSuppliersInvoiceNumber & "'"
'        dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough
'        DoEvents ' make sure that the record has been rewritten
'        If dbCM.RecordsAffected = 0 Then
'            If CreateRecordError("Header Call-Off Update", storSuppliersInvoiceNumber & "/" & storAdviceNote) = vbRetry Then GoTo FRED
'        End If
'
'        ' refresh current recordset with new Call-Off number
'        Call getEDIinHeader(!BuyersCodeForsupplier, storSuppliersInvoiceNumber)
'
'        ' update EDIlines with storCoffNumber
'
'        qsql = "UPDATE dbo_EDI_in_Invoice_Line SET "
'        qsql = qsql & " BuyersCallOffNumber = '" & storCoffNumber & "'"
'        qsql = qsql & " WHERE BUYERSCODEFORSUPPLIER = '" & storTMSupplierCode & "'"
'        qsql = qsql & " AND SUPPLIERSINVOICENUMBER = '" & storSuppliersInvoiceNumber & "'"
'        dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough
'        DoEvents ' make sure that the record has been rewritten
'        If dbCM.RecordsAffected = 0 Then
'            If CreateRecordError("Line Call-Off Update", storSuppliersInvoiceNumber & "/" & storAdviceNote) = vbRetry Then GoTo FRED
'        End If
'
'    End If
'Else

    ' Check Call-Off number given by Supplier is  numeric ?
    If IsNumeric(rsEDIInvoiceHead!BuyersCallOffNumber) Then
        storCoffNumber = CLng(Left(rsEDIInvoiceHead!BuyersCallOffNumber, 10))
    Else
        Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Call Off number " & Trim(rsEDIInvoiceHead!BuyersCallOffNumber) & " is not numeric", "SUPPLIER")
        
        Call StoreFailure("SUPPLIER", "Call Off number " & Trim(rsEDIInvoiceHead!BuyersCallOffNumber) & " is not numeric", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
    End If
'End If
    
' does this CallOff header exist ?
Call get_coffHeader(BranchNumber(!BuyersOrderNumber), storCoffNumber)
If Not OK Then
    Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Call Off number " & Trim(storCoffNumber) & " doesnt exist", "SUPPLIER")
    
    Call StoreFailure("SUPPLIER", "Call Off number " & Trim(storCoffNumber) & " doesnt exist", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    
End If

'Check Call Off estimated delivery date is within 30 days
If OK = True Then
    If DateDiff("d", rsEDIInvoiceHead!DeliveryDate, rsCoffHeader!date_tm_rev) >= 30 Then
    'If DateDiff("d", rsEDIInvoiceHead!DeliveryDate, rsCoffHeader!date_tm_prom) >= 30 Then
        Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Call Off number " & Trim(storCoffNumber) & " is more than 30 days after Call Off date.", "SUPPLIER")
        
        Call StoreFailure("SUPPLIER", "Call Off number " & Trim(storCoffNumber) & " is more than 30 days after Call Off date.", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
    End If
End If

' customer code is obtained from first order number in next section
       
' do the header totals add up ? - will be compared to line totals later
If rsEDIInvoiceHead!LineValueTotal - rsEDIInvoiceHead!SettlementDiscountTotal <> rsEDIInvoiceHead!TaxableTotal Then
    Call EDIHeaderError(rsEDIInvoiceHead!SuppliersInvoiceNumber, storTMSupplierCode, "Taxable total not equal to Net less Discount", "SUPPLIER")
    
    Call StoreFailure("SUPPLIER", "Taxable total not equal to Net less Discount", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    
End If
    
If rsEDIInvoiceHead!TaxableTotal + rsEDIInvoiceHead!TaxTotal <> rsEDIInvoiceHead!GrossPayableTotal Then
    Call EDIHeaderError(!SuppliersInvoiceNumber, storTMSupplierCode, "Gross total not equal to Net plus Tax", "SUPPLIER")
    
    Call StoreFailure("SUPPLIER", "Gross total not equal to Net plus Tax", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    
End If

test_unique:

If boolIgnoreDynamics Then GoTo header_term
    
    ' Test header for storSuppliersInvoiceNumber

    ' does the invoice already exist in Dynamics for this supplier ?
    ' if invoices are entered manually the rightmost character of the 10 will be changed
    ' automatically but this routine rejects it for manual attention
    
    PMVoucher = Left(Trim(storSuppliersInvoiceNumber) & Trim(storTMSupplierCode), 10)
    Call TestPMVoucherUnique(PMVoucher)
    If OK Then
    Else
      Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "This invoice is already in Dynamics", "ACCOUNTS")
      
      Call StoreFailure("ACCOUNTS", "This invoice is already in Dynamics", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
      
    End If
    
    ' does the advice note already exist in (pidet and pidettmp) for this supplier ?
    Call TestPMAdviceNoteUnique(storTMSupplierCode, storAdviceNote)
    If OK Then
    Else
      Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "This advice note already exists for this supplier in PIDET or PIDETTMP (TestPMAdviceNoteUnique)", "ACCOUNTS")
      
      Call StoreFailure("ACCOUNTS", "This advice note already exists for this supplier in PIDET or PIDETTMP (TestPMAdviceNoteUnique)", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
      
    End If
    
    ' does the advice note already exist in (sidet and sidettmp) for this supplier ?
    Call TestRMAdviceNoteUnique(storTMSupplierCode, storAdviceNote, True)
    If OK Then
    Else
      Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "This advice note already exists for this supplier in SIDET or SIDETTMP (TestRMAdviceNoteUnique)", "ACCOUNTS")
      
      Call StoreFailure("ACCOUNTS", "This advice note already exists for this supplier in SIDET or SIDETTMP (TestRMAdviceNoteUnique)", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
      
    End If
    
    ' Invoice cannot be after last open PL period date
    ' If it preceed the first open date it will not be rejected but will be changed later
    If Format(rsEDIInvoiceHead!TaxPointDate, gconstDDMMYYYY) > PLEndDate Then
        Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "The invoice date must be between " & Str(PLStartDate) & " and " & Str(PLEndDate), "IT")
        
        Call StoreFailure("IT", "The invoice date must be between " & Str(PLStartDate) & " and " & Str(PLEndDate), DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
    End If
        
header_term:


' the invoice header for storSuppliersInvoiceNumber has been tested
' it may have passed or failed (gboolBadHeaderFlag)
' now process all its lines

If gboolValidateOnly Then
    
    Call EDIColumnHeadingsPrint
End If

lines_process:

TMProductCode = ""
DoEvents

' process each invoice line in dbo_EDI_in_Invoice_line
If rsEDIInvoiceLine.EOF Then GoTo lines_done

If Trim(rsEDIInvoiceLine!SuppliersInvoiceNumber) <> Trim(storSuppliersInvoiceNumber) Then GoTo lines_done

'************************************************************************

        If gboolValidateOnly Then
            Set rsEDIInvoiceTempLine = rsEDIInvoiceLine
            Call EDILinePrint(Str(storCoffNumber))
        End If
        
        If gboolEDICredit Then GoTo nextline
              
        ' Does the TM order number exist ?
        
        Call getOrderHeader(rsEDIInvoiceLine!BuyersOrderNumber) ' rsSopHeadeR
        If OK Then
        Else
            Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Order Number " & Trim(rsEDIInvoiceLine!BuyersOrderNumber) & " does not exist, please check with the branch", "BRANCH")
            
            Call StoreFailure("BRANCH", "Order Number " & Trim(rsEDIInvoiceLine!BuyersOrderNumber) & " does not exist, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            
            GoTo nextline
        End If
        
        'Check order header supplier matches the stored supplier on this invoice
        If Trim(rsSopHeadeR!Supplier) <> storTMSupplierCode Then
            Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Order Number " & Trim(rsEDIInvoiceLine!BuyersOrderNumber) & " supplier on the invoice doesn't match order.", "BRANCH")
            
            Call StoreFailure("BRANCH", "Order Number " & Trim(rsEDIInvoiceLine!BuyersOrderNumber) & " supplier on the invoice doesn't match order.", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            
            GoTo nextline
        End If
        
        'Check that the currency is GBP
        If Trim(rsSopHeadeR!BPCurncyID) <> "GBP" Or Trim(rsSopHeadeR!spCurncyID) <> "GBP" Then
            Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "This order is multi currency - Please create manually", "ACCOUNTS")
            
            Call StoreFailure("ACCOUNTS", "This order is multi currency - Please create manually", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            
            GoTo nextline
        End If
        
        storSPDisc = rsSopHeadeR!SPdisc
                
        ' 27/7/07 - reject any invoice where the TM Order is in siheadtmp awaiting Batch Posting
        ' Remember that SPInvPost Batch Posting marks the Call-Off complete so we cant accept another invoice for
        ' Optiroc in particular until any earlier Call-Offs have been closed
        
        ' 30/11/07 - Yard sales will all have the same Order Number and are allowed
        If Mid((rsEDIInvoiceLine!BuyersOrderNumber), 3, 4) = "YARD" Then GoTo Order_ok
        
        Call getSiDetTmpByOrderNEW(rsEDIInvoiceLine!BuyersOrderNumber, storAdviceNote)
        'Call getSiDetTmpByOrder(rsEDIInvoiceLine!BuyersOrderNumber)
        If OK Then
            Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Another line for this order is awaiting posting - CREATE SP INVOICE BATCH then validate again", "ACCOUNTS")
            
            Call StoreFailure("ACCOUNTS", "Another line for this order is awaiting posting - CREATE SP INVOICE BATCH then validate again", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            
            boolTryAgain = True
            GoTo nextline
        End If
        
Order_ok:
                
        ' build up a string of every TM order number on this purchase invoice
        ' to write the invoice header later
            
        If InStr(1, lstDealNos, Trim(rsEDIInvoiceLine!BuyersOrderNumber)) = 0 Then
            If Len(lstDealNos) <> 0 Then lstDealNos = lstDealNos & ","
            lstDealNos = lstDealNos & Trim(rsEDIInvoiceLine!BuyersOrderNumber)
        End If
                  
        ' process customer code
        
        If Trim(storCustomer) = gconstEmptyString Then
            ' set customer for the whole Invoice to the customer for the first order line
            storCustomer = rsSopHeadeR!customer
            stor_InvAddrCode = rsSopHeadeR!invaddrcode
        Else
            ' test customer in the order header is the same as any previous orders on this invoice
            If Trim(storCustomer) <> Trim(rsSopHeadeR!customer) Then
                Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "There is more than one customer on this invoice, this must be queried with the supplier", "SUPPLIER")
                
                Call StoreFailure("SUPPLIER", "There is more than one customer on this invoice, this must be queried with the supplier", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
            End If
        End If
        
Till_Sale:
       
        If gboolTillSale Then
        
            ' we arent really interested in BPs
            RevisionNo = rsEDIInvoiceLine!RevisionNo
            
            GoodsNetGBP = 0
            BandNetGBP = 0
            CraneNetGBP = 0
            BPper = gconstEmptyString
            HaulNetGBP = 0
            HaulPer = gconstEmptyString
            BPExpectedSupplierLineGBP = 0
            BPExpectedHaulierLineGBP = 0
            BPLineUnderchargeGBP = 0
            
            If Left(rsEDIInvoiceLine!SuppliersProductCode, 1) = "H" Then
                HaulNetGBP = rsEDIInvoiceLine!BP
                HaulPer = rsEDIInvoiceLine!Per
                BPExpectedHaulierLineGBP = price(rsEDIInvoiceLine!qty, CCur(HaulNetGBP), HaulPer)
                ' always round price up to nearest penny
                BPExpectedHaulierLineGBP = Format(BPExpectedHaulierLineGBP, "0.00")
            Else
                GoodsNetGBP = rsEDIInvoiceLine!BP
                BPper = rsEDIInvoiceLine!Per
                BPExpectedSupplierLineGBP = price(rsEDIInvoiceLine!qty, CCur(GoodsNetGBP), BPper)
                ' always round price up to nearest penny
                BPExpectedSupplierLineGBP = Format(BPExpectedSupplierLineGBP, "0.00")
            End If
            SPGBP = rsEDIInvoiceLine!SPGBP
            SPPer = rsEDIInvoiceLine!SPPer
            storSPDisc = 0
            TMProductCode = rsEDIInvoiceLine!BuyersProductCode
            strSizeShape = rsEDIInvoiceLine!sizeshape
            SPLineGBP = price(CDbl(rsEDIInvoiceLine!qty), CDbl(SPGBP), SPPer)
            SPLineDiscGBP = roundup(SPLineGBP * storSPDisc)
                      
            storBuyersOrderLineNumber = rsEDIInvoiceLine!BuyersOrderLineNumber
            GoTo FRED
        End If
                           
        ' have we been given an EAN number ?
        
        
        
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    
                    If Trim(storTMSupplierCode) = "FORTER0001" Or Trim(storTMSupplierCode) = "VANDER0001" Then
                    
                    'TMProductCode = convertEANcode(storTMSupplierCode, rsEDIInvoiceLine!BuyersOrderNumber, rsEDIInvoiceLine!EANCode, strAnalysisCode)
                    
                    
'                    If Trim(llun(rsEDIInvoiceLine!BuyersProductCode)) <> "" Then
'                    TMProductCode = Trim(llun(rsEDIInvoiceLine!BuyersProductCode))
'                    End If
'
'                    If Trim(llun(rsEDIInvoiceLine!sizeshape)) <> "" Then
'                    strSizeShape = Trim(llun(rsEDIInvoiceLine!sizeshape))
'                    End If
                    
                    
                    GoTo START_NEW_ROUTINE_HERE
                    
                    
                    
                    If Trim(TMProductCode) = gconstEmptyString Then
                        ' Tmproductcode may be empty because this is not a brick for example Hanson use an EAN
                        ' code for ShrinkWrapping. converteancode may have set analysiscode so test it
                        If Trim(strAnalysisCode) = gconstEmptyString Then
                        
                            ' not a recognised special product so abort the line
                        
                            Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "The EAN Number " & Trim(!EANCode) & " does not exist in our current product list, please check with IT", "IT")
                            
                            Call StoreFailure("IT", "The EAN Number " & Trim(!EANCode) & " does not exist in our current product list, please check with IT", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                            
                            GoTo addToTotals
                        Else
                            ' Analysiscode has been set so continue
                            strSizeShape = gconstEmptyString
                                
                        End If
                    Else
                    
                        ' EAN code found OK so continue
                        ' set size/shape to what is in the supplier record
                        strSizeShape = rsEDIInvoiceLine!sizeshape
                    End If
                    
                    GoTo START_NEW_ROUTINE_HERE
                    End If
                    
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
        
        
        
        
        If IsNull(rsEDIInvoiceLine!EANCode) Or (Trim(rsEDIInvoiceLine!EANCode) = gconstEmptyString) Then
          
            ' Supplier has given us his own product code, not EAN codes
                
            Select Case Trim(storTMSupplierCode)
            Case "OPTIRO0001", "WIENER0001", "MICHEL0001"
                strSuppliersProductCode = rsEDIInvoiceLine!SuppliersProductCode
                strSizeShape = rsEDIInvoiceLine!sizeshape
            
            Case "IBSTOC0001"
                  
                                    
                  'strSuppliersProductCode = UpToTheSpace(!SuppliersProductCode)
                  strSuppliersProductCode = llun(rsEDIInvoiceLine!SuppliersProductCode)
                  strSizeShape = SpacesRemoved(llun(rsEDIInvoiceLine!sizeshape))
                             
            Case "TAYLOR0001"
            
                ' this is a TM SOP yard sale (not till) so we already know our order and line number
                ' if sop sale we have a real Call-Off, if till sale coff number=0
                
                strSuppliersProductCode = rsEDIInvoiceLine!SuppliersProductCode
                strSizeShape = rsEDIInvoiceLine!sizeshape
                TMProductCode = strSuppliersProductCode
                Call getCallOffLineByLineNumber(storCoffNumber, rsEDIInvoiceLine!BuyersOrderNumber, rsEDIInvoiceLine!BuyersOrderLineNumber)
                If Not OK Then
                    Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Call-off or order line " & storCoffNumber & " does not exist for " & !BuyersOrderNumber & ", please check with the branch", "BRANCH")
                    
                    Call StoreFailure("BRANCH", "Call-off or order line " & storCoffNumber & " does not exist for " & !BuyersOrderNumber & ", please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                    
                    GoTo addToTotals
                End If
                GoTo rsSopLine_found
            Case Else
                strSuppliersProductCode = llun(rsEDIInvoiceLine!SuppliersProductCode)
                strSizeShape = llun(rsEDIInvoiceLine!sizeshape)
            End Select
                
            ' look for the main product code in dbo_bricks ?
            
            TMProductCode = convertSupplierProductCode(storTMSupplierCode, rsEDIInvoiceLine!BuyersOrderNumber, strSuppliersProductCode, rsEDIInvoiceLine!SuppliersDescription, strAnalysisCode)

haveTMProductCode:


                    
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    
START_NEW_ROUTINE_HERE:
                    
                    wrkCoffNo = 0
                    wrkOrderNo = ""
                    wrkOrderLine = 0
                    wrkQty = 0
                    wrkBP = 0
                    wrkDelDate = ""
                    wrkLineNo = 0
                    wrkDorE = ""
                    wrkMatchCount = 0
                    FailedNewRoutine = False
                    
                    If gboolValidateOnly = True And BPEDIInbox.chkUseNew.value <> 0 Then 'DBUser = "SEJ"
                        
                        If AlreadyAskedAboutNewRoutine = True And SkipNewRoutine = True Then GoTo SkipNewRoutine
                        
                        If AlreadyAskedAboutNewRoutine = True And SkipNewRoutine = False Then GoTo SkipAskingAboutNewRoutine
                        
                        'Response = MsgBox("USE THE NEW EDI ROUTINE?" & Chr(10) & Chr(10) & "The new EDI routine that does not rely product codes and searches for missing order and call off numbers is about to start." & Chr(10) & Chr(10) & "Click Yes to have the oppertunity to use Ctrl + ScrLk to jump out or click No to leave now.", vbQuestion + vbYesNo, "Please note....")
                        'If Response = vbNo Then
                        'AlreadyAskedAboutNewRoutine = True
                        'SkipNewRoutine = True
                        'GoTo SkipNewRoutine
                        'Else
                            If BPEDIInbox.chkJumpOut.value <> 0 Then MsgBox "CTRL + SCRLK", , "Please note...."
                            'If DBUser = "SEJ" Then MsgBox "CTRL + SCRLK", , "Please note...."
                            AlreadyAskedAboutNewRoutine = True
                            SkipNewRoutine = False
                        'End If
                        
SkipAskingAboutNewRoutine:
                    
                        'TRY AND USE THE COFF NO, ORDER NO and LINE NO FROM THE SUPPLIER INVOICE #################################################################################################
                        StoreSuppInv = Trim(llun(rsEDIInvoiceLine!SuppliersInvoiceNumber))
                        StoreSuppLine = Trim(LlunNo(rsEDIInvoiceLine!SuppliersLineNumber))
                        
                        If IsNumeric(Trim(llun(rsEDIInvoiceLine!BuyersCallOffNumber))) Then
                        wrkCoffNo = Trim(llun(rsEDIInvoiceLine!BuyersCallOffNumber))
                        End If
                        wrkOrderNo = Trim(llun(rsEDIInvoiceLine!BuyersOrderNumber))
                        wrkOrderLine = Trim(LlunNo(rsEDIInvoiceLine!BuyersOrderLineNumber))
                        wrkQty = Trim(LlunNo(rsEDIInvoiceLine!qty))
                        wrkBP = Trim(LlunNo(rsEDIInvoiceLine!BP))
                        wrkDelDate = Format(rsEDIInvoiceHead!DeliveryDate, "DD/MM/YYYY")
                        wrkLineNo = Trim(LlunNo(rsEDIInvoiceLine!BuyersOrderLineNumber))
                        strSizeShape = Trim(llun(rsEDIInvoiceLine!sizeshape))
                        wrkDorE = ""
                        AlreadyCheckedProduct = False
                        DoEvents
    
                        'DOES CALL OFF MATCH ORDER
                        Call DoesCallOffMatchOrder(wrkCoffNo, wrkOrderNo, wrkDorE)
                        If OK = True Then 'ORDER AND CALL OFF BOTH EXIST
                        Call GoFindTheLineFromCoffAndOrder(wrkCoffNo, wrkOrderNo, wrkQty, wrkBP, wrkMatchCount, TMProductCode, strAnalysisCode, strSizeShape, wrkLineNo, wrkDelDate, storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10, wrkDorE)
                            If OK = True Then
                                If wrkMatchCount = 1 Or EDI_Undercharge = True Then  'FOUND MATCHING ORDER, COFF WITH QTY & BP
                                'UPDATE BuyersOrderNumber, BuyersOrderLineNumber, BuyersProductCode ON EDI LINES ***
                                rsEDIInvoiceLine.Edit
                                'rsEDIInvoiceLine!BuyersOrderNumber = wrkOrderNo
                                rsEDIInvoiceLine!BuyersOrderLineNumber = wrkLineNo
                                        storBuyersOrderLineNumber = wrkLineNo
                                'rsEDIInvoiceLine!BuyersCallOffNumber = wrkCoffNo
                                        storCoffNumber = wrkCoffNo
                                rsEDIInvoiceLine!BuyersProductCode = TMProductCode
                                rsEDIInvoiceLine!LineChecked = 1
                                rsEDIInvoiceLine.Update
                                'UPDATE BuyersOrderNumber ON EDI HEADERS ***
                                rsEDIInvoiceHead.Edit
                                rsEDIInvoiceHead!BuyersCallOffNumber = wrkCoffNo
                                rsEDIInvoiceHead.Update
                                
                                rsEDIInvoiceLine.Requery
                                rsEDIInvoiceLine.FindFirst "BuyersCodeForSupplier = '" & storTMSupplierCode & "' AND SuppliersInvoiceNumber = '" & StoreSuppInv & "' AND SuppliersLineNumber = " & StoreSuppLine
                                'rsEDIInvoiceLine.FindFirst "BuyersCodeForSupplier = '" & storTMSupplierCode & "' AND SuppliersInvoiceNumber = '" & storSuppliersInvoiceNumber & "' AND BuyersOrderNumber = '" & wrkOrderNo & "' AND BuyersCallOffNumber = '" & wrkCoffNo & "' AND BuyersOrderLineNumber = " & wrkLineNo
                                
                                rsEDIInvoiceHead.Requery
                                'rsEDIInvoiceLine.FindFirst "BuyersCodeForSupplier = '" & storTMSupplierCode & "' AND SuppliersInvoiceNumber = '" & storSuppliersInvoiceNumber & "'"
                                
                                AlreadyCheckedProduct = True
                                GoTo find_Prodcode
                                Else
                                    FailedNewRoutine = True
                                    'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...." 'COULD NOT MATCH QTY AND BP
                                End If
                            Else
                                FailedNewRoutine = True
                                'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "ORDER EXISTS BUT NO MATCH ON QTY, DEL DATE OR BP FOUND" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
                            End If
                        Else
                            If OK = False Then 'ORDER AND CALL OFF DO NOT MATCH
                            'DOES CALL OFF EXIST ON BRANCH
                            Call DoesCallOffExistForBranch(wrkCoffNo, Left(wrkOrderNo, 2))
                                If OK = True Then 'CALL OFF EXISTS FOR BRANCH
                                Call GoFindTheLineFromCoff(wrkCoffNo, wrkOrderNo, wrkQty, wrkBP, wrkMatchCount)
                                    If OK = True Then 'CALL OFF FOUND AND QTY AND BP MATCH
                                        If wrkMatchCount <> 1 Then
                                        FailedNewRoutine = True
                                        'GO NO FURTHER THAN HERE
                                        'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
                                        Else
                                            FailedNewRoutine = True
                                            'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
                                        End If
                            
                                    Else
                                        If OK = False Then
                                            If wrkMatchCount <> 1 Then 'CALL OFF FOUND BUT NO QTY AND BP MATCH
                                            'DOES ORDER EXIST ON BRANCH
                                            Call DoesOrderExistForBranch(wrkOrderNo)
                                                If OK = True Then 'ORDER EXISTS
                                                Call GoFindTheLineFromOrder(wrkCoffNo, wrkOrderNo, wrkQty, wrkBP, wrkMatchCount, TMProductCode, strAnalysisCode, strSizeShape, wrkLineNo, wrkDelDate)
                                                    If OK = True Then
                                                        If wrkMatchCount = 1 Then 'FOUND MATCHING ORDER WITH QTY & BP
                                                        'UPDATE BuyersOrderNumber, BuyersOrderLineNumber, BuyersProductCode ON EDI LINES ***
                                                        rsEDIInvoiceLine.Edit
                                                        rsEDIInvoiceLine!BuyersOrderNumber = wrkOrderNo
                                                        rsEDIInvoiceLine!BuyersOrderLineNumber = wrkLineNo
                                                                storBuyersOrderLineNumber = wrkLineNo
                                                        rsEDIInvoiceLine!BuyersCallOffNumber = wrkCoffNo
                                                                storCoffNumber = wrkCoffNo
                                                        rsEDIInvoiceLine!BuyersProductCode = wrkProductCode
                                                        rsEDIInvoiceLine.Update
                                                        'UPDATE BuyersOrderNumber ON EDI HEADERS ***
                                                        rsEDIInvoiceHead.Edit
                                                        rsEDIInvoiceHead!BuyersCallOffNumber = wrkCoffNo
                                                        rsEDIInvoiceHead.Update
                                                        
                                                        rsEDIInvoiceLine.Requery
                                                        rsEDIInvoiceLine.FindFirst "BuyersCodeForSupplier = '" & storTMSupplierCode & "' AND SuppliersInvoiceNumber = '" & storSuppliersInvoiceNumber & "' AND BuyersOrderNumber = '" & wrkOrderNo & "' AND BuyersCallOffNumber = '" & wrkCoffNo & "' AND BuyersOrderLineNumber = " & wrkLineNo
                                                        
                                                        rsEDIInvoiceHead.Requery
                                                        rsEDIInvoiceLine.FindFirst "BuyersCodeForSupplier = '" & storTMSupplierCode & "' AND SuppliersInvoiceNumber = '" & storSuppliersInvoiceNumber & "'"
                                                        
                                                        AlreadyCheckedProduct = True
                                                        GoTo find_Prodcode
                                                        Else
                                                            FailedNewRoutine = True
                                                            'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...." 'COULD NOT MATCH QTY AND BP
                                                        End If
                                                    Else
                                                        FailedNewRoutine = True
                                                        'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
                                                    End If
                                                Else
                                                    FailedNewRoutine = True
                                                    'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
                                                End If
                                            End If
                                        End If
                                    End If
                                Else
                                    FailedNewRoutine = True
                                    'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "CALL OFF DOES NOT EXIST ON BRANCH" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
                                End If
                            End If
                        End If
                    End If
                    
                    If gboolValidateOnly = False And BPEDIInbox.chkUseNew.value <> 0 Then
                        If Trim(llun(rsEDIInvoiceLine!BuyersOrderLineNumber)) <> "" Then
                            If IsNumeric(Trim(llun(rsEDIInvoiceLine!BuyersCallOffNumber))) Then
                            wrkCoffNo = Trim(llun(rsEDIInvoiceLine!BuyersCallOffNumber))
                            End If
                        wrkOrderNo = Trim(llun(rsEDIInvoiceLine!BuyersOrderNumber))
                        wrkOrderLine = Trim(LlunNo(rsEDIInvoiceLine!BuyersOrderLineNumber))
                        wrkQty = Trim(LlunNo(rsEDIInvoiceLine!qty))
                        wrkBP = Trim(LlunNo(rsEDIInvoiceLine!BP))
                        wrkDelDate = Format(rsEDIInvoiceHead!DeliveryDate, "DD/MM/YYYY")
                        wrkLineNo = Trim(LlunNo(rsEDIInvoiceLine!BuyersOrderLineNumber))
                        wrkDorE = ""
                        TMProductCode = Trim(llun(rsEDIInvoiceLine!BuyersProductCode))
                        strSizeShape = Trim(llun(rsEDIInvoiceLine!sizeshape))
                        AlreadyCheckedProduct = False
                        GoTo find_Prodcode
                        End If
                    End If
                    
SkipNewRoutine:
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    '#########################################################################################################################################################################
                    

            If Trim(TMProductCode) = "" And Trim(llun(rsEDIInvoiceLine!BuyersProductCode)) <> "" Then
            TMProductCode = Trim(llun(rsEDIInvoiceLine!BuyersProductCode))
            End If

            If Trim(TMProductCode) = gconstEmptyString Then
                ' Tmproductcode may be empty because this is not a brick for example Wienerberger use a Product
                ' code for Part Load. convertSupplierProductCode may have set analysiscode so test it
                If Trim(strAnalysisCode) = gconstEmptyString Then
                                
                    ' not a recognised special product so abort the line
                    Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Suppliers product code " & Trim(strSuppliersProductCode) & " is not available in our current product list, please check with IT", "IT")

                    Call StoreFailure("IT", "Suppliers product code " & Trim(strSuppliersProductCode) & " is not available in our current product list, please check with IT", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)

                    GoTo addToTotals
                Else
                    ' Analysiscode has been set so continue
                    strSizeShape = gconstEmptyString
                        
                End If
            End If
            
            ' is the product code duplicated in dbo_bricks
            If Trim(TMProductCode) = gconstDUPLICATE Then
                Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Suppliers product code " & Trim(strSuppliersProductCode) & " is duplicated in our current product, please check with IT", "IT")
                
                Call StoreFailure("IT", "Suppliers product code " & Trim(strSuppliersProductCode) & " is duplicated in our current product, please check with IT", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
            End If
                
        Else
EAN:
            ' We have an EAN code - Do we have it on our product file ?
                
            TMProductCode = convertEANcode(storTMSupplierCode, rsEDIInvoiceLine!BuyersOrderNumber, rsEDIInvoiceLine!EANCode, strAnalysisCode)
                
            If Trim(TMProductCode) = gconstEmptyString Then
                ' Tmproductcode may be empty because this is not a brick for example Hanson use an EAN
                ' code for ShrinkWrapping. converteancode may have set analysiscode so test it
                If Trim(strAnalysisCode) = gconstEmptyString Then
                
                    ' not a recognised special product so abort the line
                
                    Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "The EAN Number " & Trim(!EANCode) & " does not exist in our current product list, please check with IT", "IT")
                    
                    Call StoreFailure("IT", "The EAN Number " & Trim(!EANCode) & " does not exist in our current product list, please check with IT", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                    
                    GoTo addToTotals
                Else
                    ' Analysiscode has been set so continue
                    strSizeShape = gconstEmptyString
                        
                End If
            Else
            
                ' EAN code found OK so continue
                ' set size/shape to what is in the supplier record
                strSizeShape = rsEDIInvoiceLine!sizeshape
            End If
                        
          End If
          
find_Prodcode:
          
                   

'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################

DbStoreFile = Trim(llun(rsEDIInvoiceHead!SourceFile))
DbStoreOrder = Trim(rsEDIInvoiceLine!BuyersOrderNumber)
DoEvents
           
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
           
           
           
        ' We now have our part number in TMProductCode and sizeshape in strsizeshape
        ' OR our AnalysisCode in stranalysiscode if tmproductcode is empty
                
        ' specific tests by supplier
        
        If AlreadyCheckedProduct = True And Trim(llun(rsEDIInvoiceLine!BuyersOrderLineNumber)) <> "" And LlunNo(rsEDIInvoiceLine!BuyersOrderLineNumber) <> 0 Then GoTo HaveLineNumberSoNoNeedToCheck
        
        If FailedNewRoutine = True Then
        GoTo SkipTheSkip1
        End If
        
        If AlreadyCheckedProduct = False And Trim(llun(rsEDIInvoiceLine!BuyersOrderLineNumber)) <> "" And LlunNo(rsEDIInvoiceLine!BuyersOrderLineNumber) <> 0 Then GoTo HaveLineNumberSoNoNeedToCheck
        
SkipTheSkip1:
        
        Select Case Trim(storTMSupplierCode)
            ' 30/10/07 - if this is an Ibstock cut&stick line, reject it if its order has more than
            ' one Cut & Stick line as we cant choose the correct one
            Case "IBSTOC0001"
                If Trim(strAnalysisCode) = gconstCUTSTICK Then
                    Call getOrderLines(!BuyersOrderNumber)
                    intProblemCount = 0
                    Do Until rsSopLine.EOF
                        If Trim(rsSopLine!analysiscode) = gconstCUTSTICK Then intProblemCount = intProblemCount + 1
                        rsSopLine.MoveNext
                    Loop
                    If intProblemCount > 1 Then
                        ' Ibstock has sent us a cut & stick line but we cant choose
                        ' the correct line
                        Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "There is more than one cut and stick line on this order so we do not know which one to pick, you will have to enter it manually", "ACCOUNTS")
                        
                        Call StoreFailure("ACCOUNTS", "There is more than one cut and stick line on this order so we do not know which one to pick, you will have to enter it manually", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                        
                    End If
                End If
            Case "OPTIRO0001", "WIENER0001"
            ' 7/11/2007 ML21804 We guessed a Call-Off number way back by searching for the first occurrence of the
            ' product specified by the supplier on the order he specifies and then looking for an open call-off.
            ' If the brick on our current line appears more than once on the order we may have guessed the wrong
            ' call-off. Typically the same brick may be on as an E and then as a D or both full load and part load
            ' prices may be specified on the same order, or further quantities added on anew line with a new P/O
                If Trim(TMProductCode) <> gconstEmptyString Then
                    Call getOrderLines(!BuyersOrderNumber)
                    intProblemCount = 0
                    Do Until rsSopLine.EOF
                        If Trim(rsSopLine!analysiscode) = Trim(TMProductCode) Then intProblemCount = intProblemCount + 1
                        
                        ' next lines added 02/04/08 to fix bug in last line
                        
                        If Trim(rsSopLine!prodcode) = Trim(TMProductCode) Then
                            If Trim(rsSopLine!sizeshape) = Trim(strSizeShape) Then
                                intProblemCount = intProblemCount + 1
                            End If
                        End If
                        rsSopLine.MoveNext
                    Loop
                    If intProblemCount > 1 Then
                        ' Error as we cant be sure we have chosen the correct brick line
                        Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "There is more than one line on " & Trim(!BuyersOrderNumber) & " with the same brick/shape so we do not know which one to pick, you will have to enter it manually", "ACCOUNTS")
                        
                        Call StoreFailure("ACCOUNTS", "There is more than one line on " & Trim(!BuyersOrderNumber) & " with the same brick/shape so we do not know which one to pick, you will have to enter it manually", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                        
                    End If
                End If
            Case Else
        End Select

HaveLineNumberSoNoNeedToCheck:


'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################

If FailedNewRoutine = True Then
GoTo SkipTheSkip2
End If

If BPEDIInbox.chkUseNew.value <> 0 And (wrkMatchCount = 1 Or (Trim(llun(rsEDIInvoiceLine!BuyersOrderLineNumber)) <> "" And Trim(llun(rsEDIInvoiceLine!BuyersOrderLineNumber)) <> 0)) Then
wrkCoffNo = rsEDIInvoiceLine!BuyersCallOffNumber 'storCoffNumber
wrkOrderNo = rsEDIInvoiceLine!BuyersOrderNumber
wrkLineNo = Trim(llun(rsEDIInvoiceLine!BuyersOrderLineNumber))
Call getCallOffLineByLineNumber(wrkCoffNo, wrkOrderNo, wrkLineNo)
Call getOrderLineByLineNew(wrkOrderNo, wrkLineNo)
GoTo coffLine 'BPs_Calculated
End If

SkipTheSkip2:

'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################
'#########################################################################################################################################################################


        ' Look for matching coff_line using the Call-Off number from invoice header
        ' Advantage of looking at the Call-Off rather than the Order is that the Order Line Number
        ' is then given to us saving a search if there are duplicate lines for the same brick on the order
        
        'If AlreadyCheckedProduct = True Then
        'GoTo rsSopLine_found 'addToTotals
        'End If
        
        If Trim(TMProductCode) = gconstEmptyString Then
        
            ' not a brick line so try to match on analysis code
                        
            Call getCallOffLineByAnalysisCode(storCoffNumber, rsEDIInvoiceLine!BuyersOrderNumber, strAnalysisCode)
            If OK Then
                If rsSopCoffLine.RecordCount = 1 Then GoTo rsSopLine_found
                Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "There is more than one line on our order " & rsEDIInvoiceLine!BuyersOrderNumber & " with the analysis code " & strAnalysisCode & ", you will have to enter it manually", "ACCOUNTS")
                
                Call StoreFailure("ACCOUNTS", "There is more than one line on our order " & rsEDIInvoiceLine!BuyersOrderNumber & " with the analysis code " & strAnalysisCode & ", you will have to enter it manually", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
            Else
                Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Cannot find the product code " & Trim(strAnalysisCode) & " from this supplier on call-off " & storCoffNumber & ", you will have to check with the branch", "BRANCH")
                
                Call StoreFailure("BRANCH", "Cannot find the product code " & Trim(strAnalysisCode) & " from this supplier on call-off " & storCoffNumber & ", you will have to check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
            End If
        Else
          
            ' a brick line so look for brick code
            ' this creates recordset rssopcoffline by combining sop_line and coff_line
            
            If LlunNo(rsEDIInvoiceLine!BuyersOrderLineNumber) <> 0 Then
            Call getCallOffLineByLineNumber(storCoffNumber, rsEDIInvoiceLine!BuyersOrderNumber, rsEDIInvoiceLine!BuyersOrderLineNumber)
            Else
                Call getCallOffLineByProdCode(storCoffNumber, rsEDIInvoiceLine!BuyersOrderNumber, TMProductCode, strSizeShape)
            End If
            If Not OK Then
              Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "This product and size (" & TMProductCode & " / " & Trim(strSizeShape) & ") does not exist on call-off " & Trim(storCoffNumber) & ", you will have to check with the branch", "BRANCH")
              
              Call StoreFailure("BRANCH", "This product and size (" & TMProductCode & " / " & Trim(strSizeShape) & ") does not exist on call-off " & Trim(storCoffNumber) & ", you will have to check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
              
              GoTo addToTotals
            End If
        End If
          
        ' There should now be just one record in rssopcoffline
        ' Reject if more than one line has been found on the Call-Off
                    
        rsSopCoffLine.MoveLast

        If rsSopCoffLine.RecordCount = 1 Then GoTo rsSopLine_found
        If Trim(llun(rsEDIInvoiceLine!BuyersOrderLineNumber)) <> "" Then GoTo rsSopLine_found
          
        Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "There is more than one line on order " & Trim(!BuyersOrderNumber) & " with this brick code (" & TMProductCode & "), you will have to enter it manually", "ACCOUNTS")
        
        Call StoreFailure("ACCOUNTS", "There is more than one line on order " & Trim(!BuyersOrderNumber) & " with this brick code (" & TMProductCode & "), you will have to enter it manually", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
        GoTo addToTotals
          
          
        GoTo rsSopLine_found
        
find_AnalysisCode:

          Call getOrderLineByAnalysisCode(!BuyersOrderNumber, TMProductCode)
          If Not OK Then
              Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "This product and size (" & TMProductCode & " / " & strSizeShape & ") does not exist on order " & rsEDIInvoiceLine!BuyersOrderNumber & ", please check with IT", "IT")
              
              Call StoreFailure("IT", "This product and size (" & TMProductCode & " / " & strSizeShape & ") does not exist on order " & rsEDIInvoiceLine!BuyersOrderNumber & ", please check with IT", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
              
              GoTo addToTotals
          End If
          
          ' Reject if more than one line has been found with the same analysis code
          rsSopCoffLine.MoveLast
          If rsSopCoffLine.RecordCount > 1 Then
            Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "There is more than one line on our order " & Trim(!BuyersOrderNumber) & " with this analysis code (" & TMProductCode & "), you will have to enter it manually", "ACCOUNTS")
            
            Call StoreFailure("ACCOUNTS", "There is more than one line on our order " & Trim(!BuyersOrderNumber) & " with this analysis code (" & TMProductCode & "), you will have to enter it manually", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            
            GoTo addToTotals
          End If
                       
rsSopLine_found:
                   
          ' Reject if call-off number on this line is not for the same Call-Off number as the invoice header
          ' Otherwise we cant create a Haulage SP below
          'GUESS CALL-OFF
          'If (Trim(!BuyersCodeForsupplier) = "WIENER0001") Or (Trim(!BuyersCodeForsupplier) = "OPTIRO0001") Then
          'Else
            If Trim(!BuyersCallOffNumber) <> storCoffNumber Then
                Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "There is more than one call-off on invoice " & rsEDIInvoiceLine!BuyersCallOffNumber & ", you will have to enter it manually", "ACCOUNTS")
                
                Call StoreFailure("ACCOUNTS", "There is more than one call-off on invoice " & rsEDIInvoiceLine!BuyersCallOffNumber & ", you will have to enter it manually", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
            End If
          'End If
          
          ' Get the Call-Off Header now, using the call-off number from suppliers first line
          
          'if storcoffnumber=0 then goto
                    
          ' to allow us to valiadte the whole inbox using gstrbranchletters = "HQ"
          ' set branchnumber using the order number
          Call get_coffHeader(BranchNumber(!BuyersOrderNumber), storCoffNumber)
          If Not OK Then
                Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Call-off " & Trim(!BuyersCallOffNumber) & " does not exist, please check with the branch", "BRANCH")
                
                Call StoreFailure("BRANCH", "Call-off " & Trim(!BuyersCallOffNumber) & " does not exist, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
          End If
          
          If boolIgnoreDynamics Then GoTo coffHeader
            
          If rsCoffHeader!Complete Then
            Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "The header for call-off " & Trim(!BuyersCallOffNumber) & " is complete, please check with the branch", "BRANCH")
            
            Call StoreFailure("BRANCH", "The header for call-off " & Trim(!BuyersCallOffNumber) & " is complete, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            
            GoTo addToTotals
          End If

coffHeader:
          
          ' Does the call-off line exist for this order/line ?
                    
          If boolIgnoreDynamics Then GoTo coffLine
          
          If AlreadyCheckedProduct Then GoTo coffLine
          
          If rsSopCoffLine!Complete Then
            Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "The line on call-off " & Trim(!BuyersCallOffNumber) & " is complete, please check with the branch", "BRANCH")
            
            Call StoreFailure("BRANCH", "The line on call-off " & Trim(!BuyersCallOffNumber) & " is complete, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            
            GoTo addToTotals
          End If
          
          'Check for call off is dated in a different month to the delivery date.
            If DateDiff("m", CDate(rsEDIInvoiceHead!DeliveryDate), CDate(rsSopCoffLine!date_current)) >= 1 Then
                Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "The line on call-off " & Trim(!BuyersCallOffNumber) & " is in a different month to the delivery date, please check with the branch", "SUPPLIER")
                
                Call StoreFailure("BRANCH", "The line on call-off " & Trim(!BuyersCallOffNumber) & " is in a different month to the delivery date, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                GoTo addToTotals
          End If
          
          
coffLine:

          ' We have a successful match and an open Call-Off record in rsCoffLine
          ' Calculate our expected BP to check against the suppliers price
          
          ' Calculate expected costs from Sop Line first
          ' D_or_E = rssopcoffline!D_or_E
          
          GoodsNetGBP = netBPafterDiscounts(rsSopCoffLine!GoodsGBP, rsSopCoffLine!goodsdisc1, rsSopCoffLine!goodsdisc2, rsSopCoffLine!goodsdisc3)
          BandNetGBP = netBPafterDiscounts(rsSopCoffLine!BandGBP, rsSopCoffLine!banddisc1, rsSopCoffLine!banddisc2, rsSopCoffLine!banddisc3)
          CraneNetGBP = netBPafterDiscounts(rsSopCoffLine!CraneGBP, rsSopCoffLine!cranedisc1, rsSopCoffLine!cranedisc2, rsSopCoffLine!cranedisc3)
          HaulNetGBP = netBPafterDiscounts(rsSopCoffLine!HaulGBP, rsSopCoffLine!hauldisc1, rsSopCoffLine!hauldisc2, rsSopCoffLine!hauldisc3)
          
          ' BPNetGBP is unit price. Haulage is dealt with later
          BPNetGBP = GoodsNetGBP + BandNetGBP + CraneNetGBP
                    
          BPper = rsSopCoffLine!BPper
          HaulPer = rsSopCoffLine!HaulPer
          SPGBP = rsSopCoffLine!SPGBP
          SPPer = rsSopCoffLine!SPPer
          RevisionNo = rsSopCoffLine!Rev
          storBuyersOrderLineNumber = rsSopCoffLine![dbo_sop_lines.Line]
                    
          ' We have the sop_line now but are there any relevant price revisions which we should be using instead ?
          
          If CDate(Format(rsEDIInvoiceHead!DeliveryDate, gconstDDMMYYYY)) >= CDate(Format(rsSopCoffLine!date_effective, gconstDDMMYYYY)) Then
            ' delivery date after the effective date for sop_line so ignore revisions
            GoTo BPs_Calculated
          End If
          
          ' get revisions with latest one first and only for D or E, not both
          Call getRevisions(!BuyersOrderNumber, rsSopCoffLine![dbo_sop_lines.Line], rsSopCoffLine![dbo_sop_lines.D_OR_E])
          If Not OK Then
                ' delivery date is before the sopLine!date_effective but we have no revisions
                Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "The delivery date is before the order line effective date, please check with the branch", "BRANCH")
                
                Call StoreFailure("BRANCH", "The delivery date is before the order line effective date, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
          End If
          
          ' use delivery date to find the correct revision
          rsSopRevision.MoveFirst
          Do Until rsSopRevision.EOF
            If CDate(Format(rsEDIInvoiceHead!DeliveryDate, gconstDDMMYYYY)) >= CDate(Format(rsSopRevision!date_effective, gconstDDMMYYYY)) Then GoTo got_im
            rsSopRevision.MoveNext
          Loop
          
          ' delivery date before 1/1/1900 ? - something wrong
          Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "The delivery date is before any existing revisions on the line, please check with the branch", "BRANCH")
          
          Call StoreFailure("BRANCH", "The delivery date is before any existing revisions on the line, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
          
          GoTo addToTotals
          
got_im:
                    
          ' we have a valid revision record - calculate its expected unit costs
          
          GoodsNetGBP = netBPafterDiscounts(rsSopRevision!GoodsGBP, rsSopRevision!goodsdisc1, rsSopRevision!goodsdisc2, rsSopRevision!goodsdisc3)
          BandNetGBP = netBPafterDiscounts(rsSopRevision!BandGBP, rsSopRevision!banddisc1, rsSopRevision!banddisc2, rsSopRevision!banddisc3)
          CraneNetGBP = netBPafterDiscounts(rsSopRevision!CraneGBP, rsSopRevision!cranedisc1, rsSopRevision!cranedisc2, rsSopRevision!cranedisc3)
          HaulNetGBP = netBPafterDiscounts(rsSopRevision!HaulGBP, rsSopRevision!hauldisc1, rsSopRevision!hauldisc2, rsSopRevision!hauldisc3)
          
          ' BPNetGBP is unit price. Haulage is dealt with later
          BPNetGBP = GoodsNetGBP + BandNetGBP + CraneNetGBP
                    
          BPper = rsSopRevision!BPper
          HaulPer = rsSopRevision!HaulPer
          SPGBP = rsSopRevision!SPGBP
          SPPer = rsSopRevision!SPPer
          RevisionNo = rsSopRevision!Rev

BPs_Calculated:

            If boolYard Then
                If UCase(Left(Trim(rsSopCoffLine!analysiscode), 1)) = "H" Then
                    GoodsNetGBP = 0
                Else
                    GoodsNetGBP = !BP
                End If
                BPNetGBP = GoodsNetGBP + BandNetGBP + CraneNetGBP
            End If

          ' the prices in BPper etc have come from sop_line or sop_revision
          ' !qty is the qty invoiced
          
          ' calculate our expected BP and SP
          BPExpectedSupplierLineGBP = price(rsEDIInvoiceLine!qty, CCur(BPNetGBP), BPper)
          ' always round price up to nearest penny
          BPExpectedSupplierLineGBP = Format(BPExpectedSupplierLineGBP, "0.00")
          
          
          ' calculate the SP and discount for this line
          SPLineGBP = roundup(price(rsEDIInvoiceLine!qty, CDbl(SPGBP), SPPer))
          SPLineDiscGBP = roundup(SPLineGBP * rsSopHeadeR!SPdisc)
          
          ' any haulage on this call-off line ?
          BPExpectedHaulierLineGBP = 0
          If Trim(llun(rsSopCoffLine("dbo_sop_lines.d_or_e"))) = "D" Then
            ' Delivered line can only be supplier so add to BP expected from supplier
            If HaulNetGBP <> 0 Then
                BPExpectedSupplierLineGBP = BPExpectedSupplierLineGBP + price(!qty, CCur(HaulNetGBP), HaulPer)
            End If
          Else
            ' Ex works line so possible haulier BP expected
            If HaulNetGBP <> 0 Then
                BPExpectedHaulierLineGBP = price(!qty, CCur(HaulNetGBP), HaulPer)
            End If
          End If
          
          ' now compare suppliers price with what we expected
          
          ' UNDERCHARGE CALCULATIONS
          
          ' at line level only, an undercharge is calculated here - overcharges are thrown out
          ' we dont create the undercharge until later when we know all line on the invoice have passed
          
          BPLineUnderchargeGBP = 0
          If boolYard Then
            ' no undercharges for our own yards
          Else
            ' accumulate undercharge for the invoice
            If BPExpectedSupplierLineGBP - (rsEDIInvoiceLine!BPLineVal - rsEDIInvoiceLine!BPDiscVal) > 10 Then
            BPLineUnderchargeGBP = BPExpectedSupplierLineGBP - (rsEDIInvoiceLine!BPLineVal - rsEDIInvoiceLine!BPDiscVal)
            End If
          End If

            If Not gboolTillSale Then
                'Changed to call-off quantity as it was just comparing the quantity from the same table before, would never differ (SEJ).
                If rsEDIInvoiceLine!qty > rsSopCoffLine!qty_current Then 'If rsEDIInvoiceLine!qty > rsEDIInvoiceLine!qty Then
                Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "The suppliers quantity exceeds the call-off quantity, please check with the branch", "BRANCH")
                
                Call StoreFailure("BRANCH", "The suppliers quantity exceeds the call-off quantity, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
                End If
            End If

'SEJ_UNDERCHARGES
'UNDERCHARGES OVER £100 SHOULD NOW FAIL AS OF 26/03/2009 (MARGARET COOMBS, MANDY DAVIS & AMY JORDAN)
'UNDERCHARGES OVER £10 WILL NOW FAIL AS OF 12/01/2018 AND AGREED AT THE CUSTOMER SERVICE MEETING ON 11/01/2018.
If Left(rsSopHeadeR!customer, 6) = "LOVELL" Then
    If BPLineUnderchargeGBP > 0 Then
    Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "All Lovell undercharges must be approved by a manager.", "ACCOUNTS")
    Call StoreFailure("ACCOUNTS", "All Lovell undercharges must be approved by a manager.", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    GoTo addToTotals
    End If
Else
    If BPLineUnderchargeGBP > 10 Then '100
    'EDI UNDERCHARGE - START #############################################################################################################################################################
    'Updated the edi lines table with the undercharge amount - per line
    'This was added to facilitate undercharges further down, it should be able to stay in during testing
    .Edit
    !BPLineUnderchargeGBP = BPLineUnderchargeGBP
    .Update
    'This needs to come out during testing
    'Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "This invoice is undercharged by more than £100.", "ACCOUNTS")
    'Call StoreFailure("ACCOUNTS", "This invoice is undercharged by more than £10.", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    'GoTo addToTotals
    'EDI UNDERCHARGE - END ###############################################################################################################################################################
    End If
End If
          
          ' OVERCHARGE CALCULATIONS
          
          If rsEDIInvoiceLine!BPLineVal - BPExpectedSupplierLineGBP > 1 Then
                ' this test works OK but has been suspended from 18/4/07
                ' the test for £10 on whole invoice still applies
                ' Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "Suppliers BP exceeds expected BP by more than £1")
                ' GoTo addToTotals
          End If
FRED:
                  
     '     If gboolValidateOnly Then
          
            ' this is validate
                
      '    Else
          
            ' importing an invoice
          
            ' store the revision and expected supplier and haulier costs in rsEDIline to save doing all this again
            ' and from 11/11/07 to check for duplicate Ibstock haulage lines
        
            If gboolTillSale And Len(Trim(BPper)) = 0 Then BPper = "each"
        
            If BPEDIInbox.cboBranch <> "TESTING" Then
            qsql = "UPDATE dbo_EDI_in_Invoice_Line SET "
            Else
                qsql = "UPDATE dbo_EDI_in_Invoice_Line_TEST SET "
            End If
            
            qsql = qsql & " revisionNo = '" & RevisionNo & "',"
            qsql = qsql & " GoodsTheoLineGBP = " & roundup(price(rsEDIInvoiceLine!qty, CCur(GoodsNetGBP), BPper)) & ","
            qsql = qsql & " BandTheoLineGBP = " & roundup(price(rsEDIInvoiceLine!qty, CCur(BandNetGBP), BPper)) & ","
            qsql = qsql & " CraneTheoLineGBP = " & roundup(price(rsEDIInvoiceLine!qty, CCur(CraneNetGBP), BPper)) & ","
            ' BPExpectedSupplierLineGBP includes Haulage if works haulage
            qsql = qsql & " SupplierTheoLineGBP = " & BPExpectedSupplierLineGBP & ","
            qsql = qsql & " HaulierTheoLineGBP = " & BPExpectedHaulierLineGBP & ","
            qsql = qsql & " BPLineUnderChargeGBP = " & BPLineUnderchargeGBP & ","
            qsql = qsql & " SPGBP = " & SPGBP & ","
            qsql = qsql & " SPper = '" & SPPer & "',"
            qsql = qsql & " BuyersOrderlineNumber = " & storBuyersOrderLineNumber & ","
            'If TMProductCode = gconstEmptyString Then
            '    qsql = qsql & " BuyersProductCode = '" & strAnalysisCode & "',"
            'Else
                qsql = qsql & " BuyersProductCode = '" & TMProductCode & "',"
            'End If
            qsql = qsql & " SizeShape = '" & Trim(llun(strSizeShape)) & "'"
          
            qsql = qsql & " WHERE BUYERSCODEFORSUPPLIER = '" & storTMSupplierCode & "'"
            qsql = qsql & " AND SUPPLIERSINVOICENUMBER = '" & storSuppliersInvoiceNumber & "'"
            qsql = qsql & " AND SUPPLIERSLINENUMBER = " & rsEDIInvoiceLine!SuppliersLineNumber
          
            dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough
            
            DoEvents ' make sure that the record has been rewritten
            If dbCM.RecordsAffected = 0 Then
                If CreateRecordError("Line Update", storSuppliersInvoiceNumber & "/" & storAdviceNote) = vbRetry Then GoTo FRED
            End If
          
       '   End If
          
addToTotals:
          
          ' add the suppliers BP,SP and discount for this line to invoice totals
          
                    
          If IsNumeric(rsEDIInvoiceLine!BPLineVal) Then
            If IsNumeric(rsEDIInvoiceLine!BPDiscVal) Then
              BPSuppliersTotalNetGBP = BPSuppliersTotalNetGBP + rsEDIInvoiceLine!BPLineVal - rsEDIInvoiceLine!BPDiscVal
              
            End If
          End If
          
          ' add our expected line BP to expected invoice total from this manufacturrer
          BPExpectedInvoiceTotalGBP = BPExpectedInvoiceTotalGBP + BPExpectedSupplierLineGBP
          
          SPTotalNetGBP = SPTotalNetGBP + SPLineGBP - SPLineDiscGBP
                 
nextline:
    
    rsEDIInvoiceLine.MoveNext
    
    GoTo lines_process
        
lines_done:

' print the Invoice Totals before we get any older
    
If gboolValidateOnly Then
    Call EDITotalPrint(10000, storTMSupplierCode)
End If

If gboolEDICredit Then GoTo EDICredit

' check that the suppliers lines add up to his header totals before we look for extra haulage lines

If BPSuppliersTotalNetGBP <> rsEDIInvoiceHead!LineValueTotal Then
    Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Invoice lines " & BPSuppliersTotalNetGBP & " don't equal Header Total " & rsEDIInvoiceHead!LineValueTotal, "SUPPLIER")
    
    Call StoreFailure("SUPPLIER", "Invoice lines " & BPSuppliersTotalNetGBP & " don't equal Header Total " & rsEDIInvoiceHead!LineValueTotal, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    
End If

'OVERCHARGE
' check that suppliers total BP doesnt exceed our expected BP by more than £10
If boolYard Then
    ' ignore for our yards
    ' this occurs when ABP has risen since order was placed
Else
  If rsEDIInvoiceHead!LineValueTotal - BPExpectedInvoiceTotalGBP > 10 Then
    Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Supplier Total " & rsEDIInvoiceHead!LineValueTotal & " exceeds expected total " & BPExpectedInvoiceTotalGBP & " by more than £10", "SUPPLIER")
    
    Call StoreFailure("SUPPLIER", "Supplier Total " & rsEDIInvoiceHead!LineValueTotal & " exceeds expected total " & BPExpectedInvoiceTotalGBP & " by more than £10", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    
  End If
End If



'EDI UNDERCHARGE - START #############################################################################################################################################################
'Get total undercharge for whole invoice
Dim TempTO As String
Dim TempCC As String
Dim TempBC As String
Dim TempBody As String

TempTO = "simonjanes@taylor.maxwell.co.uk"
TempCC = ""
TempBC = ""
DoEvents

Dim rsGetTotalUndercharged As ADODB.Recordset
Set rsGetTotalUndercharged = New ADODB.Recordset
Set rsGetTotalUndercharged.ActiveConnection = TMBInvConnection
qsql = "SELECT SUM(BPLineUnderChargeGBP) AS TotalUndercharge FROM EDI_in_Invoice_Line"
qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & storSuppliersInvoiceNumber & "'"
rsGetTotalUndercharged.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

GoAheadAndCreateUC = False
FlagFailureAsUC = False
DoEvents

If rsGetTotalUndercharged.EOF And rsGetTotalUndercharged.BOF Then
GoTo UnderchargeOkay
Else
    'No undercharge
    If CCur(LlunNo(rsGetTotalUndercharged!TotalUndercharge)) = 0 Then
    GoTo UnderchargeOkay
    Else
        'Under £100 then go through
        If CCur(LlunNo(rsGetTotalUndercharged!TotalUndercharge)) <= 100 Then
        TempBody = "THIS IS AN AUTOMATED EMAIL <br> <br> <br> The following undercharged invoice has been allowed as it's under £100! <br> <br> Invoice: " & storSuppliersInvoiceNumber & " <br> Supplier: " & storTMSupplierCode & " <br> Undercharge: " & Format(CCur(LlunNo(rsGetTotalUndercharged!TotalUndercharge)), "£#,###0.00")
        'If gboolValidateOnly = False Then Call SendSafeEmail(TempTO, TempCC, TempBC, "Undercharged EDI Invoice", TempBody, "", "", "SEND", False)
        GoTo UnderchargeOkay
        Else
            'Over £100 and under £500 then send email and create undercharge
            If CCur(LlunNo(rsGetTotalUndercharged!TotalUndercharge)) > 100 And CCur(LlunNo(rsGetTotalUndercharged!TotalUndercharge)) < 500 Then
            TempBody = "THIS IS AN AUTOMATED EMAIL <br> <br> <br> The following undercharged invoice has been allowed and created an undercharge as it's over £100 and less than £500! <br> <br> Invoice: " & storSuppliersInvoiceNumber & " <br> Supplier: " & storTMSupplierCode & " <br> Undercharge: " & Format(CCur(LlunNo(rsGetTotalUndercharged!TotalUndercharge)), "£#,###0.00")
            'If gboolValidateOnly = False Then Call SendSafeEmail(TempTO, TempCC, TempBC, "Undercharged EDI Invoice", TempBody, "", "", "SEND", False)
            GoAheadAndCreateUC = True
            GoTo UnderchargeOkay
            'Call EDIlineError(storSuppliersInvoiceNumber, "1", storTMSupplierCode, "This invoice is undercharged by more than £100.", "ACCOUNTS")
            'Call StoreFailure("ACCOUNTS", "This invoice is undercharged by more than £100.", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            Else
                'Over £500 fail the invoice
                TempBody = "THIS IS AN AUTOMATED EMAIL <br> <br> <br> The following undercharged invoice has been failed as it's over £500! <br> <br> Invoice: " & storSuppliersInvoiceNumber & " <br> Supplier: " & storTMSupplierCode & " <br> Undercharge: " & Format(CCur(LlunNo(rsGetTotalUndercharged!TotalUndercharge)), "£#,###0.00")
                'If gboolValidateOnly = False Then Call SendSafeEmail(TempTO, TempCC, TempBC, "Undercharged EDI Invoice", TempBody, "", "", "SEND", False)
                Call EDIlineError(storSuppliersInvoiceNumber, "1", storTMSupplierCode, "This invoice is undercharged by more than £500.", "ACCOUNTS")
                Call StoreFailure("ACCOUNTS", "This invoice is undercharged by more than £500.", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                FlagFailureAsUC = True
            End If
        End If
    End If
End If
DoEvents
UnderchargeOkay:
'EDI UNDERCHARGE - END ###############################################################################################################################################################



' 16/07/2015 Check that there are no D lines on this CallOff with a zero BP
' this occurs where we are charging an SP but will never get a BP in the EDI stream
' so we reject the EDI invoice for manual input
Call getCallOffZeroSupplierBP(wrkCoffNo, wrkOrderNo)
'Call getCallOffZeroSupplierBP(storCoffNumber, Trim(llun(rsEDIInvoiceLine!BuyersOrderNo)))
If OK Then
    Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Call off " & storCoffNumber & " has D line(s) with zero BP. No EDI line will be sent by manufacturer so must be charged out manually", "INVOICING")
    
    Call StoreFailure("INVOICING", "Call off " & storCoffNumber & " has D line(s) with zero BP. No EDI line will be sent by manufacturer so must be charged out manually", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    
End If

' Now look for any extra EXTERNAL "E" haulage line on the call off to add to total BP expected
' This section is needed for the SP and BP totals which will be rejected if under a set margin (3%)

' next routine combines sop_line and coffline into rscoffline
Call getCallOffExternalHaulage(storCoffNumber, GetBranchNumberFromLetters(Left(wrkOrderNo, 2))) 'EDI_Branch
If OK Then
    ' found at least 1 "E" line on the call off for haulage from third-party
    
Else
    ' no extra haulage lines
    GoTo external_haulage_done
End If

' found at least one external haulage "E" line on the call-off

rsCoffLine.MoveFirst

external_haulage:

' process all haulage E lines on the Call-Off - normally only 1 !!

If rsCoffLine.EOF Then GoTo external_haulage_done

' note that rsCoffline is a union recordset from sop_line and coff_line and is pretty useful

' however we must choose the correct revision first

    curLineQty = rsCoffLine!qty_current
    HaulNetGBP = rsCoffLine!HaulGBP   ' unit BP
    HaulPer = rsCoffLine!HaulPer      ' haulage per
    SPGBP = rsCoffLine!SPGBP        ' unit SP
    SPPer = rsCoffLine!SPPer        ' SP per
    RevisionNo = rsCoffLine!Rev
    
    ' calculate the haulage for this line
    BPExpectedHaulierLineGBP = price(CDbl(curLineQty), CDbl(HaulNetGBP), HaulPer)
    If gboolValidateOnly Then
        Printer.Print
        Printer.Print "Haulage Expected £";
        Printer.Print BPExpectedHaulierLineGBP
    End If
    
    ' calculate the SP and discount for this line
    
    SPLineGBP = price(CDbl(curLineQty), CDbl(SPGBP), SPPer)
    SPLineDiscGBP = roundup(SPLineGBP * storSPDisc)
        
    ' Add haulage line into BP & SP invoice totals
    BPSuppAndHaulgeTotalNetGBP = BPSuppliersTotalNetGBP + BPExpectedHaulierLineGBP
    SPTotalNetGBP = SPTotalNetGBP + SPLineGBP - SPLineDiscGBP
    
    rsCoffLine.MoveNext
    GoTo external_haulage
    
external_haulage_done:

' Now check the invoice totals and margin are reasonable

' check that the suppliers invoice total plus any haulage expected is less than our SP total
' will also trap Cut & Stick orders where we buy the bricks on one invoice with zero SP
' and all the SP is on another order

If SPTotalNetGBP = 0 Then
    Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "SP total is zero so BP invoice cant be accepted by EDI", "BRANCH")
    
    Call StoreFailure("BRANCH", "SP total is zero so BP invoice cant be accepted by EDI", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    
Else
    If (SPTotalNetGBP - BPSuppAndHaulgeTotalNetGBP) / SPTotalNetGBP < 0.03 Then
        Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Margin less than 3% so BP invoice cant be accepted by EDI", "BRANCH")
        
        Call StoreFailure("BRANCH", "Margin less than 3% so BP invoice cant be accepted by EDI", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
    End If
End If

' 11/11/07 for Ibstock check that there arent any duplicated haulage lines for this invoice
' 28/12/07 further mods - cant use TMProductCode as it is empty for HB lines

Select Case Trim(storTMSupplierCode)
    Case "IBSTOC0001"
    ' Ibstock haulage lines have buyersproductcode empty
    qsql = "SELECT BuyersProductCode,BuyersOrderNumber,BuyersOrderLineNumber FROM dbo_EDI_in_Invoice_Line"
    qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & storSuppliersInvoiceNumber & "'"
    qsql = qsql & " AND Buyersproductcode = ''"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    With rsTemp
        If .EOF Then
            ' no non brick lines found so proceed
            GoTo Ibstock_Haulage_End
        End If
        ' test each non brick line to see if haulage is duplicated
        .MoveFirst
        intProblemCount = 0
        Do Until .EOF
            Call getOrderLineByLine(!BuyersOrderNumber, !BuyersOrderLineNumber)
            If Not OK Then
                ' supplier may be charging us for say shrinkwrapping for which we dont have a line
                GoTo next_ibstock
            End If
            If Left(rsSopLine!analysiscode, 1) = "H" Then
                intProblemCount = intProblemCount + 1
            End If
next_ibstock:
            
            .MoveNext
        Loop
        If intProblemCount > 1 Then
            ' Error as we cant be sure we have chosen the correct brick line
            Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, " More than one Haulage line on supplier invoice", "ACCOUNTS")
            
            Call StoreFailure("ACCOUNTS", " More than one Haulage line on supplier invoice", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
            
        End If
    End With
    Case Else
End Select
Ibstock_Haulage_End:

If gboolBadHeaderFlag Then GoTo VAT_term
If gboolBadLineFlag Then GoTo VAT_term

' find customer or customer address record for the VAT rate and code

Call getCustAddress(storCustomer, stor_InvAddrCode)
If OK Then
    SPVATCode = rsCustAddr!taxschid
    SPVATRate = getVatRate(rsCustAddr!taxschid)
Else
    ' cant find the delivery address so default to the statement address
    Call getCustomer(storCustomer)
    If OK Then
        SPVATCode = rsCustomer!taxschid
        SPVATRate = getVatRate(SPVATCode)
    Else
        Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Cant find customer details for '" & Trim(storCustomer) & "/" & Trim(stor_InvAddrCode) & "' on Call-Off " & storCoffNumber, "IT")
        
        Call StoreFailure("IT", "Cant find customer details for '" & Trim(storCustomer) & "/" & Trim(stor_InvAddrCode) & "' on Call-Off " & storCoffNumber, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
    End If
End If

VAT_term:

'Check if this invoice has the same line matched multiple times?
If CheckMultiLineMatch(storSuppliersInvoiceNumber) Then
    Call EDIHeaderError(storSuppliersInvoiceNumber, storTMSupplierCode, "Invoice has the same line matched multiple times.", "ACCOUNTS")
    Call StoreFailure("ACCOUNTS", "Invoice has the same line matched multiple times.", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
End If

' has the invoice passed all tests ?

'STORE PASSES AND FAILURES IN A DATABASE TABLE
If Trim(llun(rsEDIInvoiceHead!BuyersCodeForsupplier)) <> "" Then
DbStoreSupp = Trim(llun(rsEDIInvoiceHead!BuyersCodeForsupplier))
Else
    If Trim(llun(rsEDIInvoiceHead!SupplierAccountNumber)) <> "" Then
    DbStoreSupp = Trim(llun(rsEDIInvoiceHead!SupplierAccountNumber))
    End If
End If

EDICredit:

If gboolTillSale Or gboolEDICredit Then
DbStoreFile = storSuppliersInvoiceNumber
DbStoreOrder = Trim(llun(rsEDIInvoiceLine!BuyersOrderNumber))
End If

'DbStoreFile = storSuppliersInvoiceNumber 'DEALT WITH ABOVE
'DbStoreOrder = Trim(rsEDIInvoiceLine!buyersordernumber) 'DEALT WITH ABOVE


DbStoreInv = Trim(llun(rsEDIInvoiceHead!SuppliersInvoiceNumber))
DbStoreAdvice = Trim(llun(rsEDIInvoiceHead!AdviceNote))

DbStoreCoff = Trim(llun(rsEDIInvoiceHead!BuyersCallOffNumber))
DbStoreDelDate = Format(rsEDIInvoiceHead!DeliveryDate, "DD/MM/YYYY")
DbStoreInvDate = Format(rsEDIInvoiceHead!TaxPointDate, "DD/MM/YYYY")
DbStoreResult = ""
'DbStoreFailure = ""
DoEvents

If gboolEDICredit Then DbStoreSupp = storTMSupplierCode


If gboolBadLineFlag Or gboolBadHeaderFlag Then
    'MsgBox "At least one bad line", , Trim(storTMSupplierCode) & " EDI Invoice " & storSuppliersInvoiceNumber & "Rejected"
    If gboolValidateOnly Then
    Printer.CurrentY = 200
    Printer.FontBold = True
    courier (20)
        If boolTryAgain Then
            Printer.CurrentX = Printer.ScaleWidth - 5500
            Printer.Print "BATCH POST & TRY AGAIN"
            
            DbStoreResult = "RETRY"
            Call UpdateResultsTable(DbStoreSupp, DbStoreFile, DbStoreInv, DbStoreAdvice, DbStoreOrder, DbStoreCoff, DbStoreDelDate, DbStoreInvDate, DbStoreResult, DbStoreFailure, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10, AlreadyCheckedProduct)
            If EdiBodyText = "" Then
            EdiBodyText = DbStoreSupp & " | " & DbStoreInv & " | " & DbStoreOrder & " | " & DbStoreCoff & " | " & DbStoreInvDate & " | " & DbStoreResult
            Else
                EdiBodyText = EdiBodyText & " <br> <br>"
                EdiBodyText = EdiBodyText & DbStoreSupp & " | " & DbStoreInv & " | " & DbStoreOrder & " | " & DbStoreCoff & " | " & DbStoreInvDate & " | " & DbStoreResult
            End If
            
        Else
            Printer.CurrentX = 8750 'Printer.ScaleWidth - 1500
            Printer.Print "FAILED " & getInvoiceQuery(DbStoreAdvice, DbStoreInv)
            
            If FlagFailureAsUC = True Then
                DbStoreResult = "UC"
            ElseIf gboolEDICredit Then
                DbStoreResult = "CREDIT"
            Else
                DbStoreResult = "FAIL"
            End If
            FlagFailureAsUC = False
            DoEvents
            
            Call UpdateResultsTable(DbStoreSupp, DbStoreFile, DbStoreInv, DbStoreAdvice, DbStoreOrder, DbStoreCoff, DbStoreDelDate, DbStoreInvDate, DbStoreResult, DbStoreFailure, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10, AlreadyCheckedProduct)
            If EdiBodyText = "" Then
            EdiBodyText = DbStoreSupp & " | " & DbStoreInv & " | " & DbStoreOrder & " | " & DbStoreCoff & " | " & DbStoreInvDate & " | " & DbStoreResult & " | " & getInvoiceQuery(DbStoreAdvice, DbStoreInv)
            Else
                EdiBodyText = EdiBodyText & " <br> <br>"
                EdiBodyText = EdiBodyText & DbStoreSupp & " | " & DbStoreInv & " | " & DbStoreOrder & " | " & DbStoreCoff & " | " & DbStoreInvDate & " | " & DbStoreResult & " | " & getInvoiceQuery(DbStoreAdvice, DbStoreInv)
            End If
        End If
    Printer.FontBold = False
    courier (10)
    Call EDIPrintSupplierFooter(storTMSupplierCode)
    Printer.NewPage
    Else
        If boolTryAgain Then
        DbStoreResult = "RETRY"
        Call UpdateResultsTable(DbStoreSupp, DbStoreFile, DbStoreInv, DbStoreAdvice, DbStoreOrder, DbStoreCoff, DbStoreDelDate, DbStoreInvDate, DbStoreResult, DbStoreFailure, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10, AlreadyCheckedProduct)
            If EdiBodyText = "" Then
            EdiBodyText = DbStoreSupp & " | " & DbStoreInv & " | " & DbStoreOrder & " | " & DbStoreCoff & " | " & DbStoreInvDate & " | " & DbStoreResult
            Else
                EdiBodyText = EdiBodyText & " <br> <br>"
                EdiBodyText = EdiBodyText & DbStoreSupp & " | " & DbStoreInv & " | " & DbStoreOrder & " | " & DbStoreCoff & " | " & DbStoreInvDate & " | " & DbStoreResult
            End If
        End If
   End If
   
'   If gboolValidateOnly = False Then
'   DbStoreResult = "FAIL"
'   Call UpdateResultsTable(DbStoreSupp, DbStoreFile, DbStoreInv, DbStoreAdvice, DbStoreOrder, DbStoreCoff, DbStoreDelDate, DbStoreInvDate, DbStoreResult, DbStoreFailure, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10, AlreadyCheckedProduct)
'   End If
   
   GoTo next_invoice
End If

DbStoreResult = "PASS"
Call UpdateResultsTable(DbStoreSupp, DbStoreFile, DbStoreInv, DbStoreAdvice, DbStoreOrder, DbStoreCoff, DbStoreDelDate, DbStoreInvDate, DbStoreResult, DbStoreFailure, DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10, AlreadyCheckedProduct)
If EdiBodyText = "" Then
EdiBodyText = DbStoreSupp & " | " & DbStoreInv & " | " & DbStoreOrder & " | " & DbStoreCoff & " | " & DbStoreInvDate & " | " & DbStoreResult
Else
    EdiBodyText = EdiBodyText & " <br> <br>"
    EdiBodyText = EdiBodyText & DbStoreSupp & " | " & DbStoreInv & " | " & DbStoreOrder & " | " & DbStoreCoff & " | " & DbStoreInvDate & " | " & DbStoreResult
End If
        
' invoice passed all tests

If gboolValidateOnly Then
Printer.CurrentY = 200
Printer.FontBold = True
courier (20)
Printer.CurrentX = Printer.ScaleWidth - 500
Printer.Print "OK"
Printer.FontBold = False
courier (10)
Call EDIPrintSupplierFooter(storTMSupplierCode)
Printer.NewPage
GoTo next_invoice
Else
    ' this is an import
    ' dont allow import for all invoices as branch number will be 01 etc
    'THIS SHOULD BE OKAY NOW
    'If gstrBranchLetters = "HQ" Then GoTo next_invoice
End If

End With ' rsEDIInvoiceLine


' **************************************************************************************************************
' **************************************************************************************************************

' invoice has been checked out OK so can be written to SP and BP tables

' MsgBox Trim(storSuppliersInvoiceNumber) & " / " & Trim(storAdviceNote), , "Suppliers Invoice/Advice"

' clear out the common recordsets so they can't be re-used by mistake

Set rsSopHeadeR = Nothing
Set rsSopCoffLine = Nothing
Set rsCoffHeader = Nothing
Set rsCoffLine = Nothing

' Get the next internal SP invoice number
Call getSysNos("TMPSPIV")
Call incrementSysNos("TMPSPIV")
gstrInternalSPInvoiceno = "I" & Trim(Str(rsSysNos!numval))


' Get the next internal BP invoice number for external supplier only
If boolYard Then
    ' no internal invoice required for our own yards
Else
    Call getSysNos("TMPBPIV")
    Call incrementSysNos("TMPBPIV")
    gstrInternalBPInvoiceno = Trim(gstrBranchNumber) + Trim(Str(rsSysNos!numval))
End If

' all table finds etc should now be complete to minimise the possibility
' of failing with only half the lines copied etc

With rsEDIInvoiceHead

                    'GET AND STORE THE BRANCH NUMBER FROM THE LINES
                    Dim rsGetBranchNumberFromLines
                    Set rsGetBranchNumberFromLines = New ADODB.Recordset
                    Set rsGetBranchNumberFromLines.ActiveConnection = TMBInvConnection
                    If BPEDIInbox.cboBranch <> "TESTING" Then
                        qsql = "SELECT BuyersOrderNumber FROM EDI_in_Invoice_Line"
                    Else
                        qsql = "SELECT BuyersOrderNumber FROM EDI_in_Invoice_Line_TEST"
                    End If
                    qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & Trim(rsEDIInvoiceHead!SuppliersInvoiceNumber) & "'"
                    qsql = qsql & " ORDER BY BuyersOrderNumber ASC"
                    rsGetBranchNumberFromLines.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
                    DoEvents
                    
                    If rsGetBranchNumberFromLines.EOF And rsGetBranchNumberFromLines.BOF Then
                    MsgBox "SERIOUS ERROR!" & Chr(10) & Chr(10) & "A serious error has occurred, you will not be able to carry on, please speak to IT.", vbCritical, "Please note...."
                    EDI_Branch = "01"
                    Exit Sub
                    Else
                        EDI_Branch = Trim(GetBranchNumberFromLetters(Left(rsGetBranchNumberFromLines!BuyersOrderNumber, 2)))
                    End If
                    DoEvents
                    '##############################################

' Very unlikely to happen with EDI but the suppliers tax-point date could
' be before the first day of our open periods. If so set PL invoice date to first day of period
If Format(!TaxPointDate, gconstDDMMYYYY) < PLStartDate Then
    wrkPLInvoiceDate = PLStartDate
Else
    wrkPLInvoiceDate = !TaxPointDate
End If

' add the advice note to the list of deals which has already been created
' make space for the / and advice note in the right of lstDealNos
lstDealNos = Left(lstDealNos, (19 - Len(Trim(!AdviceNote))))
' right justify advice note in lstDealNos
lstDealNos = lstDealNos + "/" + Trim(!AdviceNote)
    
HeaderNote = "EDI Delvd " & Format(!DeliveryDate, "dd/mm/yy")
' next line deliberately keeps the taxpointdate. If this was before our start period the
' adjusted taxpointdate is in wrkPLInvoiceDate
HeaderNote = HeaderNote & " Invced " & Format(!TaxPointDate, "dd/mm/yy")

' Create the Purchase Invoice header before the lines

If boolIgnoreDynamics Then
    If MsgBox("Create piheadtmp ?", vbYesNo + vbDefaultButton2, "X") = vbNo Then GoTo piheadtmp_done
End If
    
If boolYard Then
    ' no purchase invoice created for our own yards
Else
    Call createPiHeadTmp(gstrInternalBPInvoiceno, Trim(rsEDIInvoiceHead!SuppliersInvoiceNumber) & storTMSupplierCode, wrkPLInvoiceDate, InvoiceDueDate(rsSupplier!PYMTRMID, wrkPLInvoiceDate), storTMSupplierCode, rsEDIInvoiceHead!LineValueTotal - rsEDIInvoiceHead!SettlementDiscountTotal, rsEDIInvoiceHead!TaxTotal, rsEDIInvoiceHead!GrossPayableTotal, rsEDIInvoiceHead!currencycode, rsSupplier!taxschid, getVatRate(rsSupplier!taxschid), lstDealNos, Right(rsEDIInvoiceHead!SourceFile, 30), 0, "EDI")
End If

piheadtmp_done:

End With ' rsEDIInvoiceHead

' reset SP invoice accumulators

SPTotalNetGBP = 0
SPTotalDiscGBP = 0
SPTotalVATGBP = 0

With rsEDIInvoiceLine

' rewind to the first detail line for this invoice

.MoveFirst
.FindFirst "SuppliersInvoiceNumber = '" & storSuppliersInvoiceNumber & "'"

invOutputLoop:

If .EOF Then GoTo lines_output
If Trim(!SuppliersInvoiceNumber) <> storSuppliersInvoiceNumber Then GoTo lines_output

' use our order no, line no etc that were written back to EDI_lines table above
' to retrieve order header etc.

    ' Order Header
    Call getOrderHeader(!BuyersOrderNumber)
    If Not OK Then
        Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "Order " & Trim(!BuyersOrderNumber) & " does not exist, please check with the branch", "BRANCH")
        
        Call StoreFailure("BRANCH", "Order " & Trim(!BuyersOrderNumber) & " does not exist, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
        GoTo addToTotals
    End If
    
    ' Order Line
    Call getOrderLineByLine(!BuyersOrderNumber, rsEDIInvoiceLine!BuyersOrderLineNumber)
    If Not OK Then
        Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Line " & Trim(!BuyersOrderLineNumber) & " does not exist on order " & rsEDIInvoiceLine!BuyersOrderNumber & ", please check with the branch", "BRANCH")
        
        Call StoreFailure("BRANCH", "Line " & Trim(!BuyersOrderLineNumber) & " does not exist on order " & rsEDIInvoiceLine!BuyersOrderNumber & ", please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
        GoTo addToTotals
    End If
    
    If gboolTillSale Then GoTo CallOffsDone
    
    ' Call-Off Header
    Call get_coffHeader(BranchNumber(!BuyersOrderNumber), rsEDIInvoiceLine!BuyersCallOffNumber)
    If Not OK Then
        Call EDIlineError(storSuppliersInvoiceNumber, rsEDIInvoiceLine!SuppliersLineNumber, storTMSupplierCode, "Call-off " & rsEDIInvoiceLine!BuyersCallOffNumber & " does not exist, please check with the branch", "BRANCH")
        
        Call StoreFailure("BRANCH", "Call-off " & rsEDIInvoiceLine!BuyersCallOffNumber & " does not exist, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
        GoTo addToTotals
    End If
    
    ' Call-Off Line
    Call getCofflineForEDI(!BuyersOrderNumber, rsSopLine!Line, !BuyersCallOffNumber)
    If Not OK Then
        Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "No call-off line exists for product " & convertEANcode(storTMSupplierCode, rsSopHeadeR!works, !EANCode, strAnalysisCode) & " on call-off " & !BuyersCallOffNumber & ", please check with the branch", "BRANCH")
        
        Call StoreFailure("BRANCH", "No call-off line exists for product " & convertEANcode(storTMSupplierCode, rsSopHeadeR!works, !EANCode, strAnalysisCode) & " on call-off " & !BuyersCallOffNumber & ", please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
        GoTo addToTotals
    End If
    
    ' Call-Off Works
    Call get_coffWorks(BranchNumber(!BuyersOrderNumber), !BuyersCallOffNumber, rsCoffLine!works)
    If Not OK Then
        Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "The works " & rsCoffLine!works & " does not exist on call-off " & !BuyersCallOffNumber & ", please check with IT", "IT")
        
        Call StoreFailure("IT", "The works " & rsCoffLine!works & " does not exist on call-off " & !BuyersCallOffNumber & ", please check with IT", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        
        GoTo addToTotals
    End If
    
            If Not gboolTillSale Then
                'Changed to call-off quantity as it was just comparing the quantity from the same table before, would never differ (SEJ).
                If !qty > rsCoffLine!qty_current Then 'If rsEDIInvoiceLine!qty > !qty Then
                Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "The suppliers quantity exceeds the call-off quantity, please check with the branch", "BRANCH")
                
                Call StoreFailure("BRANCH", "The suppliers quantity exceeds the call-off quantity, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
                
                GoTo addToTotals
                End If
            End If

CallOffsDone:

    ' we don't know the SP Invoice number because this isnt set until SPInvPost is run
    ' (looks like we only ever know the SP Invoice for Haulage BP invoices anyway)
    
    ' 29/11/2010 pidetttmp!SPInvNo is now set to gstrInternalSPInvoiceno. SPInvPost will find this in pidettmp and change to proper
    ' S/L invoice number.
     
    SPInvoiceNo = gstrInternalSPInvoiceno

    sizeshape = "STD"

    ' most costs passed to pidettmp are suppliers actual costs for this line with theoretical in BPExpectedSupplierLineGBP
    ' we don't attempt to split suppliers simple BP into crane, banding etc

    If boolIgnoreDynamics Then
        If MsgBox("Create pidettmp ?", vbYesNo + vbDefaultButton2, "X") = vbNo Then GoTo pidettmp_done
    End If

    If boolYard Then
        ' no purchase invoice created for our own yards
    Else
        ' if the suppliers invoice is in foreign currency convert to GBP here
        Call createPiDetTmp("B", gstrInternalBPInvoiceno, rsEDIInvoiceHead!AdviceNote, !BuyersOrderNumber, rsSopLine!Line, !RevisionNo, !BuyersCallOffNumber, rsCoffLine!COFF_Suffix, !SuppliersLineNumber, rsCoffHeader!cust_code, rsSopHeadeR!Supplier, rsSopHeadeR!works, False, TMProductCode, !sizeshape, Trim(rsSopLine!analysiscode), Trim(rsSopLine!description1), llun(rsSopLine!description2), Trim(rsSopLine!description3), !BP, !BP, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, !Per, !Per, !qty, True, rsCoffLine!D_OR_E, rsCoffLine!Plot, rsCoffLine!Stage, rsSopHeadeR!buyers_order, rsSopHeadeR!Salesperson1, rsSopHeadeR!Salesperson2, rsSopHeadeR!Salesperson3, rsSopHeadeR!tmspecifierid, 0, rsSopHeadeR!shipmthd, rsSopHeadeR!OriginCountry, rsCoffHeader!VehicleType, !SupplierTheoLineGBP, !BPLineUnderchargeGBP, SPInvoiceNo, rsEDIInvoiceHead!AdviceNote, !BPLineVal)
        'Call createPiDetTmp("B", gstrInternalBPInvoiceno, rsEDIInvoiceHead!AdviceNote, !BuyersOrderNumber, rsSopLine!Line, !revisionNo, !BuyersCallOffNumber, rsCoffLine!Coff_suffix, !SuppliersLineNumber, rsCoffHeader!cust_code, rsSopHeadeR!Supplier, rsSopHeadeR!works, False, TMProductCode, !sizeshape, Trim(rsSopLine!analysiscode), Trim(rsSopLine!description1), llun(rsSopLine!description2), Trim(rsSopLine!description3), !BP, !BP, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, !Per, !Per, !qty, True, rsCoffLine!D_OR_E, rsCoffLine!Plot, rsCoffLine!Stage, rsSopHeadeR!buyers_order, rsSopHeadeR!Salesperson1, rsSopHeadeR!Salesperson2, rsSopHeadeR!tmspecifierid, 0, rsSopHeadeR!shipmthd, rsSopHeadeR!OriginCountry, rsCoffHeader!VehicleType, !SupplierTheoLineGBP, !BPLineUnderchargeGBP, SPInvoiceNo, rsEDIInvoiceHead!AdviceNote)
    End If
    
    
    
    'EDI UNDERCHARGE - START ######################################################################################################################################################
    'If LlunNo(!BPUnderChargeGBP) >= 100 Then
    'Call CreateEDIUndercharge(gstrInternalBPInvoiceno, Trim(!AdviceNote), Trim(!BuyersOrderNumber), Trim(rsSopLine!Line), Trim(!BuyersCallOffNumber), Trim(!Coff_suffix), Trim(rsEDIInvoiceHead!SuppliersLineNumber), storSuppliersInvoiceNumber, !BPUnderChargeGBP, wrkPLInvoiceDate, lstDealNos)
    'End If
    'EDI UNDERCHARGE - END ########################################################################################################################################################
    
    
    
pidettmp_done:

    'Added this check to stop invoices being created for quantities greater than that on the call-off (SEJ).
    
'    If Not gboolTillSale Then
'        If !qty > rsCoffLine!qty_current Then
'        Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "The suppliers goods quantity exceeds the call-off quantity, please check with the branch", "BRANCH")
'        GoTo addToTotals
'        End If
'    End If
    ' calculate the SP and discount for this line
    SPLineGBP = roundup(price(!qty, !SPGBP, !SPPer))
    SPLineCurncy = roundup(SPLineGBP)
    SPLineDiscGBP = roundup(SPLineGBP * rsSopHeadeR!SPdisc / 100)
    SPLineDiscCurncy = roundup(SPLineCurncy * rsSopHeadeR!SPdisc / 100)
    
    ' 31/10/07 if SPLineGBP = 0 we still want to create a line in trnlogsp and to update the
    ' Call-Off line with invoiced details
    ' If SPLineGBP = 0 Then GoTo create_haulage_awaited:
    
    ' Add line into invoice totals
    SPTotalNetGBP = SPTotalNetGBP + SPLineGBP
    SPTotalDiscGBP = SPTotalDiscGBP + SPLineDiscGBP

If gboolTillSale Then
' for a till sale we have a silly order number SCYARDL, line 1 and CallOffNo = 0
' always create a detail line on the sales invoice
Call createSiDetTmp("dbo_sidettmp", "B", gstrInternalSPInvoiceno, rsEDIInvoiceHead!AdviceNote, !BuyersOrderNumber, !BuyersOrderLineNumber, !RevisionNo, !BuyersCallOffNumber, 1, !SuppliersLineNumber, rsSopHeadeR!customer, rsSopHeadeR!Supplier, rsSopHeadeR!works, !BuyersProductCode, llun(!sizeshape), !SuppliersProductCode, !SuppliersDescription, gconstEmptyString, gconstEmptyString, !SPGBP, !SPGBP, 0, !SPPer, !qty, SPLineGBP, SPLineGBP, 0, rsSopHeadeR!SPdisc, SPLineDiscGBP, SPLineDiscCurncy, 0, rsSopHeadeR!spCurncyID, True, "E", gconstEmptyString, gconstEmptyString, "TILL SALE", !salesperson, !salesperson, !salesperson, gconstEmptyString, "DELIVERED", rsSopHeadeR!OriginCountry, "ANY", 1, 100, 0, rsSopHeadeR!Haulier, !GoodsTheoLineGBP, !CraneTheoLineGBP, !BandTheoLineGBP, !HaulierTheoLineGBP, "EDI", rsSopLine!buyers_order_line)
' no need to create any BP lines
' if this is a haulage line then create a haulage expected line in sidetpendhaul
    If Left(!SuppliersProductCode, 1) = "H" Then
    Call createSiDetPendHaul(rsEDIInvoiceHead!TaxPointDate, rsEDIInvoiceHead!DeliveryDate, gstrInternalBPInvoiceno, rsEDIInvoiceHead!AdviceNote, !BuyersOrderNumber, !BuyersOrderLineNumber, !RevisionNo, storCoffNumber, 1, !SuppliersLineNumber, storCustomer, "", "", !BuyersProductCode, strSizeShape, !SuppliersProductCode, !SuppliersDescription, gconstEmptyString, gconstEmptyString, !SPGBP, !SPGBP, 0, !SPPer, !qty, !HaulierTheoLineGBP, SPLineGBP, SPLineGBP, 0, rsSopHeadeR!SPdisc, SPLineDiscGBP, SPLineDiscCurncy, 0, rsSopHeadeR!spCurncyID, True, "E", gconstEmptyString, gconstEmptyString, rsSopHeadeR!buyers_order, !salesperson, !salesperson, !salesperson, gconstEmptyString, "DELIVERED", rsSopHeadeR!OriginCountry, "ANY", 100, 0, "EDI", rsSopHeadeR!Supplier, boolYard, rsSopLine!buyers_order_line)
    End If
Else
    ' not a till sale so a proper call-off exists
    ' prices passed to createSiDetTmp are actual SPs with theoretical BPs at the end of the record
    If rsCoffLine!D_OR_E = "E" Then
    ' !SupplierTheolineGBP is all supplier cost and !HaulierTheoLIneGBP is all Haulier
    Call createSiDetTmp("dbo_sidettmp", "B", gstrInternalSPInvoiceno, rsEDIInvoiceHead!AdviceNote, !BuyersOrderNumber, rsSopLine!Line, !RevisionNo, !BuyersCallOffNumber, rsCoffLine!COFF_Suffix, !SuppliersLineNumber, rsCoffHeader!cust_code, rsSopHeadeR!Supplier, rsSopHeadeR!works, rsSopLine!prodcode, llun(rsSopLine!sizeshape), Trim(rsSopLine!analysiscode), rsSopLine!description1, llun(rsSopLine!description2), llun(rsSopLine!description3), !SPGBP, !SPGBP, 0, !SPPer, !qty, SPLineGBP, SPLineGBP, 0, rsSopHeadeR!SPdisc, SPLineDiscGBP, SPLineDiscCurncy, 0, rsSopHeadeR!spCurncyID, True, rsCoffLine!D_OR_E, gconstEmptyString, gconstEmptyString, rsSopHeadeR!buyers_order, rsSopHeadeR!Salesperson1, rsSopHeadeR!Salesperson2, rsSopHeadeR!Salesperson3, llun(rsSopHeadeR!tmspecifierid), llun(rsSopHeadeR!shipmthd), rsSopHeadeR!OriginCountry, rsCoffHeader!VehicleType, 1, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, _
 rsSopHeadeR!Haulier, !GoodsTheoLineGBP, !CraneTheoLineGBP, !BandTheoLineGBP, !HaulierTheoLineGBP, "EDI", rsSopLine!buyers_order_line)
    Else
        ' this is a works delivery line
        ' !SupplierTheoLineGBP is sum of Goods, Band, Crane and Haulage so calculate works haulage if any
        ' Ibstock may split a small load charge of £100 into two lines, both of which we convert to HB
        ' #1 prefix is RC, Rigid Charge, £45 #2 SL, Small Load Charge £55
        ' If we do nothing our HB line gets charged to customer twice
'            'Changed to call-off quantity as it was just comparing the quantity from the same table before, would never differ (SEJ).
'            If !qty > rsCoffLine!qty_current Then 'If rsEDIInvoiceLine!qty > !qty Then
'            Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "The suppliers haulage quantity exceeds the call-off quantity, please check with the branch", "BRANCH")
'            GoTo addToTotals
'            End If
        gcurWork = !SupplierTheoLineGBP - !GoodsTheoLineGBP - !CraneTheoLineGBP - !BandTheoLineGBP ' use this work variable as too many characters for next line
        Call createSiDetTmp("dbo_sidettmp", "B", gstrInternalSPInvoiceno, rsEDIInvoiceHead!AdviceNote, !BuyersOrderNumber, rsSopLine!Line, !RevisionNo, !BuyersCallOffNumber, rsCoffLine!COFF_Suffix, !SuppliersLineNumber, rsCoffHeader!cust_code, rsSopHeadeR!Supplier, rsSopHeadeR!works, rsSopLine!prodcode, llun(rsSopLine!sizeshape), Trim(rsSopLine!analysiscode), rsSopLine!description1, llun(rsSopLine!description2), llun(rsSopLine!description3), !SPGBP, !SPGBP, 0, !SPPer, !qty, SPLineGBP, SPLineGBP, 0, rsSopHeadeR!SPdisc, SPLineDiscGBP, SPLineDiscCurncy, 0, rsSopHeadeR!spCurncyID, True, rsCoffLine!D_OR_E, gconstEmptyString, gconstEmptyString, rsSopHeadeR!buyers_order, rsSopHeadeR!Salesperson1, rsSopHeadeR!Salesperson2, _
        rsSopHeadeR!Salesperson3, llun(rsSopHeadeR!tmspecifierid), llun(rsSopHeadeR!shipmthd), rsSopHeadeR!OriginCountry, rsCoffHeader!VehicleType, 1, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, rsSopHeadeR!Haulier, !GoodsTheoLineGBP, !CraneTheoLineGBP, !BandTheoLineGBP, gcurWork, "EDI", rsSopLine!buyers_order_line)
    End If
    
' An E line here indicates Collection or Delivery by Haulier
' The haulage charge is on a product line - NOT a separate line which is dealt with below
' If Delivery by haulier we must create an sidetpendhaul record
' Note that haulier code is taken from the CoffWorks record

create_haulage_awaited:
    
If rsCoffLine!D_OR_E = "E" And !HaulierTheoLineGBP <> 0 And Trim(rsCoffWorks!Haulier) <> "COLLECTED" Then
Call createSiDetPendHaul(rsEDIInvoiceHead!TaxPointDate, rsEDIInvoiceHead!DeliveryDate, gstrInternalBPInvoiceno, rsEDIInvoiceHead!AdviceNote, !BuyersOrderNumber, rsSopLine!Line, !RevisionNo, storCoffNumber, rsCoffLine!COFF_Suffix, !SuppliersLineNumber, rsCoffHeader!cust_code, rsSopHeadeR!Haulier, rsSopHeadeR!depot, rsSopLine!prodcode, rsSopLine!sizeshape, rsSopLine!analysiscode, rsSopLine!description1, llun(rsSopLine!description2), llun(rsSopLine!description3), !SPGBP, !SPGBP, 0, !SPPer, !qty, !HaulierTheoLineGBP, SPLineGBP, SPLineGBP, 0, rsSopHeadeR!SPdisc, SPLineDiscGBP, SPLineDiscCurncy, 0, rsSopHeadeR!spCurncyID, True, rsCoffLine!D_OR_E, gconstEmptyString, gconstEmptyString, rsSopHeadeR!buyers_order, rsSopHeadeR!Salesperson1, rsSopHeadeR!Salesperson2, rsSopHeadeR!Salesperson3, llun(rsSopHeadeR!tmspecifierid), llun(rsSopHeadeR!shipmthd), rsSopHeadeR!OriginCountry, rsCoffHeader!VehicleType, _
rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, "EDI", rsSopHeadeR!Supplier, boolYard, rsSopLine!buyers_order_line)
End If
    
       
    ' is this line undercharged by more than £10 ?
    
    'If !BPLineUnderchargeGBP > 0 Then
        'this supplier line is undercharged.
        'if less than £10 ignore it
        '3/10/07 - changed to £100
    '    If !BPLineUnderchargeGBP < 100 Then GoTo next_line
        
        'UNDERCHARGES OVER £100 SHOULD NOW FAIL AS OF 26/03/2009 (MARGARET COOMBS, MANDY DAVIS & AMY JORDAN)
    '    Call EDIlineError(storSuppliersInvoiceNumber, !SuppliersLineNumber, storTMSupplierCode, "This invoice is undercharged by more than £100.", "ACCOUNTS")
    '    GoTo addToTotals
'        'Get and increment next undercharge number
'        Call getSysNos("BPUC")
'        Call incrementSysNos("BPUC")
'        'create an undercharge record
'        Call createBPUCPend("UC" & Str(rsSysNos!numval), gstrBranchNumber, gstrInternalBPInvoiceno, storTMSupplierCode, storSuppliersInvoiceNumber, rsEDIInvoiceHead!AdviceNote, !BuyersOrderNumber, rsSopLine!Line, !revisionNo, storCoffNumber, rsCoffLine!Coff_suffix, !SuppliersLineNumber, BPLineUnderchargeGBP, "EDI")
'        ' create an undercharge (another invoice expected) record in trnlogbp
'        ' it is written as a lump sum for the amount of the undercharge with a theoretical BP of 0
'        Call createTrnLogBP1(gstrBranchNumber, "B", "UC" & rsSysNos!numval, lstDealNos, storAdviceNote, !BuyersOrderNumber, rsSopLine!Line, !revisionNo, storCoffNumber, rsCoffLine!Coff_suffix, !SuppliersLineNumber, 2, storCustomer, storTMSupplierCode, rsCoffWorks!works, False, !BuyersProductCode, llun(!sizeshape), llun(rsSopLine!analysiscode), rsSopLine!description1, rsSopLine!description2, rsSopLine!description3, !BPLineUnderchargeGBP, !BPLineUnderchargeGBP, 0, "l/sum", "l/sum", 1, 0, !BPLineUnderchargeGBP, rsCoffLine!D_OR_E, rsCoffLine!Plot, rsCoffLine!stage, rsSopHeadeR!buyers_order, rsSopHeadeR!Salesperson1, rsSopHeadeR!Salesperson2, llun(rsSopHeadeR!tmspecifierid), "", "", rsSopHeadeR!VehicleType, "EDI", Now, "", "", "", rsSopHeadeR!Salessplit, "", storSuppliersInvoiceNumber, rsEDIInvoiceHead!TaxPointDate, False)
'        Call createTrnLogBP2(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
'        ' 3/10/07 - next message suppressed
'        ' 18/10/07 - message reinstated only when importing, not validation
'        If gboolValidateOnly Then
'            ' dont print on Validate as this may be sent to the office
'        Else
'            ' print on Imported version as this should never be sent to the office
'            Printer.Print "Undercharge UC" & Str(rsSysNos!numval) & " created " & BPLineUnderchargeGBP
    '    End If
'    End If

End If
  
next_line:

.MoveNext
GoTo invOutputLoop

lines_output:

End With ' rsEdiInvoiceLine

' All lines on suppliers invoice have now been processed, creating SP and BPs

' (rsEdiInvoiceLine is next invoice read-ahead so cant be used)

' Does this call-off have any E haulage lines which wont have been on the supplier invoice
' but need to be charged out creating an SP and to generate a Haulage BP awaited ?

' All call-off lines on Yard SOP sales have been processed above

If boolYard Then GoTo haulage_done

' next routine combines sop_line and coffline into rscoffline

'MsgBox stororderno

Call getCallOffExternalHaulage(storCoffNumber, GetBranchNumberFromLetters(Left(wrkOrderNo, 2))) 'EDI_Branch
If OK Then
Else
    GoTo haulage_done
End If

' found at least one external haulage "E" line on the call-off

rsCoffLine.MoveFirst
haulage_loop:

' process all EXTERNAL haulage lines on the Call-Off

If rsCoffLine.EOF Then GoTo haulage_done

' create another SP invoice line and add into totals
' note that rsCoffline is a union recordset from sop_line and coff_line is pretty useful

' however we must choose the correct revision first

    curLineQty = rsCoffLine!qty_current
    'SEJ 23/04/2007
    HaulNetGBP = rsCoffLine!HaulGBP   ' unit BP
    HaulPer = rsCoffLine!HaulPer      ' haulage per
    SPGBP = rsCoffLine!SPGBP        ' unit SP
    SPPer = rsCoffLine!SPPer        ' SP per
    RevisionNo = rsCoffLine!Rev
    
    ' calculate the SP and discount for this line
    ' 6/9/2007  roundup added to next line
    
    SPLineGBP = roundup(price(CDbl(curLineQty), CDbl(SPGBP), SPPer))
    SPLineCurncy = roundup(SPLineGBP)
    SPLineDiscGBP = roundup(SPLineGBP * rsSopHeadeR!SPdisc / 100)
    SPLineDiscCurncy = roundup(SPLineCurncy * rsSopHeadeR!SPdisc / 100)
    
    ' Add line into SP invoice totals
    'SANTA STOP HERE
    SPTotalNetGBP = SPTotalNetGBP + SPLineGBP
    SPTotalDiscGBP = SPTotalDiscGBP + SPLineDiscGBP
    
    ' 6/9/2007  roundup added to next line
    BPExpectedHaulierLineGBP = roundup(price(CDbl(curLineQty), CDbl(HaulNetGBP), HaulPer))

    ' prices passed to createSiDetTmp are actual SPs with theoretical BPs at the end of the record

With rsCoffLine

    ' external haulier line. Create extra haulage line on the SP invoice and haulier BP awaited
    
    ' rsEdiInvoiceLine is next invoice read-ahead so cant be used
    
    ' 28/11/2007 Zero SP lines must be created
    
    Call createSiDetTmp("dbo_sidettmp", "B", gstrInternalSPInvoiceno, rsEDIInvoiceHead!AdviceNote, ![dbo_coff_line.orderno], ![dbo_coff_line.line], RevisionNo, storCoffNumber, !COFF_Suffix, ![dbo_coff_line.line], rsCoffHeader!cust_code, rsSopHeadeR!Supplier, rsSopHeadeR!works, llun(!prodcode), llun(!sizeshape), !analysiscode, !description1, llun(!description2), llun(!description3), SPGBP, SPGBP, 0, SPPer, CStr(curLineQty), SPLineGBP, SPLineGBP, 0, rsSopHeadeR!SPdisc, SPLineDiscGBP, SPLineDiscCurncy, 0, rsSopHeadeR!spCurncyID, True, ![dbo_coff_line.D_OR_E], gconstEmptyString, gconstEmptyString, rsSopHeadeR!buyers_order, rsSopHeadeR!Salesperson1, rsSopHeadeR!Salesperson2, rsSopHeadeR!Salesperson3, llun(rsSopHeadeR!tmspecifierid), llun(rsSopHeadeR!shipmthd), rsSopHeadeR!OriginCountry, rsCoffHeader!VehicleType, 1, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, rsCoffWorks!Haulier, 0, 0, 0, BPExpectedHaulierLineGBP, "EDI", rsSopLine!buyers_order_line)
        
    ' create a haulier BP awaited
    
    If BPExpectedHaulierLineGBP <> 0 Then
      Call createSiDetPendHaul(rsEDIInvoiceHead!TaxPointDate, rsEDIInvoiceHead!DeliveryDate, gstrInternalBPInvoiceno, rsEDIInvoiceHead!AdviceNote, ![dbo_coff_line.orderno], ![dbo_coff_line.line], RevisionNo, storCoffNumber, rsCoffLine!COFF_Suffix, ![dbo_coff_line.line], rsCoffHeader!cust_code, rsCoffWorks!Haulier, rsCoffWorks!depot, rsSopLine!prodcode, rsSopLine!sizeshape, !analysiscode, !description1, llun(!description2), llun(!description3), !SPGBP, !SPGBP, 0, !SPPer, 1, BPExpectedHaulierLineGBP, SPLineGBP, SPLineGBP, 0, rsSopHeadeR!SPdisc, SPLineDiscGBP, SPLineDiscCurncy, 0, rsSopHeadeR!spCurncyID, True, ![dbo_coff_line.D_OR_E], gconstEmptyString, gconstEmptyString, rsSopHeadeR!buyers_order, rsSopHeadeR!Salesperson1, rsSopHeadeR!Salesperson2, rsSopHeadeR!Salesperson3, llun(rsSopHeadeR!tmspecifierid), llun(rsSopHeadeR!shipmthd), rsSopHeadeR!OriginCountry, rsCoffHeader!VehicleType, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, "EDI", rsSopHeadeR!Supplier, boolYard, rsSopLine!buyers_order_line)
    End If
End With


rsCoffLine.MoveNext
GoTo haulage_loop

haulage_done:

' 4/5/2010 Works Haulage Lines Here


' The SP Invoice Header is created here now that we have the SP totals including our haulage sp

' calculate any SP discount
If SPTotalDiscGBP = 0 Then
    ' not a discounted invoice so all net is non-discounted
    SPTotalNonDiscountedNetGBP = SPTotalNetGBP
Else
    ' discount is given on all the net so non-discounted is zero
    SPTotalNonDiscountedNetGBP = 0
End If
' calculate VAT on net after discount
SPTotalVATGBP = Format((Format(SPTotalNetGBP, "#########0.00") - Format(SPTotalDiscGBP, "########0.00")) * (SPVATRate / 100), "#########0.00")

With rsEDIInvoiceHead

' SL invoice date is normally today but will be adjusted by setInvoiceDate

gdteWork = setInvoiceDate(!DeliveryDate)

If gboolTillSale Then
  ' use trigger date as invoice date as till invoice has already been issued
  'gstrBranchNumber
  Call createSiHeadTmp("dbo_siheadtmp", EDI_Branch, gstrInternalSPInvoiceno, !AdviceNote, !DeliveryDate, !DeliveryDate, storCustomer, rsSopHeadeR!DelAddrCode, rsSopHeadeR!invaddrcode, SPTotalNetGBP, SPTotalNonDiscountedNetGBP, SPTotalVATGBP, SPVATCode, SPVATRate, rsSopHeadeR!SPdisc, False, "EDI", "GBP")
Else
    'SANTA STOP HERE
  Call createSiHeadTmp("dbo_siheadtmp", EDI_Branch, gstrInternalSPInvoiceno, !AdviceNote, gdteWork, !DeliveryDate, rsCoffHeader!cust_code, rsCoffHeader!DelAddrCode, rsSopHeadeR!invaddrcode, SPTotalNetGBP, SPTotalNonDiscountedNetGBP, SPTotalVATGBP, SPVATCode, SPVATRate, rsSopHeadeR!SPdisc, False, "EDI", "GBP")
End If

End With ' rsEDIInvoiceHead




'EDI UNDERCHARGE - START #############################################################################################################################################################
If GoAheadAndCreateUC = True Then
Dim rsGetUnderchargedLines As ADODB.Recordset
Set rsGetUnderchargedLines = New ADODB.Recordset
Set rsGetUnderchargedLines.ActiveConnection = TMBInvConnection
qsql = "SELECT EDI_in_Invoice_Head.AdviceNote, EDI_in_Invoice_Line.BuyersOrderNumber, EDI_in_Invoice_Line.BuyersOrderLineNumber, EDI_in_Invoice_Line.BuyersCallOffNumber, EDI_in_Invoice_Line.SuppliersLineNumber, EDI_in_Invoice_Line.BPLineUnderChargeGBP, EDI_in_Invoice_Head.TaxPointDate FROM EDI_in_Invoice_Line"
qsql = qsql & " INNER JOIN EDI_in_Invoice_Head ON EDI_in_Invoice_Line.SuppliersInvoiceNumber = EDI_in_Invoice_Head.SuppliersInvoiceNumber"
qsql = qsql & " WHERE EDI_in_Invoice_Line.SuppliersInvoiceNumber = '" & storSuppliersInvoiceNumber & "'"
qsql = qsql & " AND EDI_in_Invoice_Line.BPLineUnderChargeGBP <> 0"
rsGetUnderchargedLines.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

Do While Not rsGetUnderchargedLines.EOF
    Call CreateEDIUndercharge(gstrInternalBPInvoiceno, Trim(rsGetUnderchargedLines!AdviceNote), Trim(rsGetUnderchargedLines!BuyersOrderNumber), Trim(rsGetUnderchargedLines!BuyersOrderLineNumber), Trim(rsGetUnderchargedLines!BuyersCallOffNumber), 1, Trim(rsGetUnderchargedLines!SuppliersLineNumber), storSuppliersInvoiceNumber, CCur(LlunNo(rsGetUnderchargedLines!BPLineUnderchargeGBP)), rsGetUnderchargedLines!TaxPointDate, Left(Trim(rsGetUnderchargedLines!BuyersOrderNumber) & "/" & Trim(rsGetUnderchargedLines!AdviceNote), 20))
    rsGetUnderchargedLines.MoveNext
Loop
End If
'EDI UNDERCHARGE - END ###############################################################################################################################################################




' now print the invoice
Call printEDIinvoice(storTMSupplierCode, storSuppliersInvoiceNumber, Format(Now, "dd/mm/yyyy hh:mm") & " IMPORTED OK")

' now delete the invoice

'MsgBox storSuppliersInvoiceNumber, , storTMSupplierCode & " Invoice will now be deleted"
Call EDIInvoiceDelete(storTMSupplierCode, storSuppliersInvoiceNumber)

intImportedInvoiceCount = intImportedInvoiceCount + 1

GoTo next_invoice
   

prog_term:

'Printer.EndDoc
DoEvents





If gboolValidateOnly Then
    Printer.EndDoc
    'If gboolBadLineFlag Or gboolBadHeaderFlag Then
    '    'debug.print Dir(GlobalFilePath)
    '    If Dir(GlobalFilePath & GlobalFileName) <> "" Then
            If ShowEDIStockInbox = True Then
            Call SendSafeEmail(GetUserEmail, "emmapartridge@taylor.maxwell.co.uk", "", "TS EDI Invoice Validation", EdiBodyText & " <br> <br>", Replace(LCase(GlobalFileName), ".pdf", ""), "", "SEND", False)
            Else
                If BPEDIInbox.cboBranch = "All Offices" Then
                Call SendSafeEmail(GetUserEmail, "emmapartridge@taylor.maxwell.co.uk", "", "All Branches EDI Invoice Validation", EdiBodyText & " <br> <br>", Replace(LCase(GlobalFileName), ".pdf", ""), "", "SEND", False)
                ElseIf BPEDIInbox.cboBranch = "TESTING" Then
                    Call SendSafeEmail(GetUserEmail, "emmapartridge@taylor.maxwell.co.uk", "", "All Branches EDI Invoice Validation", EdiBodyText & " <br> <br>", Replace(LCase(GlobalFileName), ".pdf", ""), "", "SEND", False)
                Else
                    Call SendSafeEmail(GetUserEmail, "emmapartridge@taylor.maxwell.co.uk", "", gstrBranchName & " EDI Invoice Validation", EdiBodyText & " <br> <br>", Replace(LCase(GlobalFileName), ".pdf", ""), "", "SEND", False)
                End If
            End If
    '    Else
    '        MsgBox "VALIDATION ERROR!" & Chr(10) & Chr(10) & "There has been a problem emailing the validation results, please contact IT immediately.", vbCritical, "Please note...."
    '    End If
    'End If
End If





If gboolValidateOnly Then
Else
    MsgBox intImportedInvoiceCount & " INVOICES IMPORTED" & Chr(10) & Chr(10) & "EDI invoice processing finished OK", vbInformation, "Please note...."
    
    
    'MsgBox intImportedInvoiceCount & " invoices imported", , "EDI invoice processing finished OK"
End If

prog_exit:
Screen.MousePointer = 1

' re-enable switch branch screen
menu.mnuSwBr.Enabled = True
DoEvents
End Sub

Public Sub EDIlineError(Invoice, InvoiceLine, Supplier, msg As String, Dept As String)

If gboolValidateOnly Then
Printer.FontBold = True
Printer.Print "** " & UCase(Trim(Dept)) & " ** "
'Printer.Print "****";
Printer.FontBold = False
Call split_text("Line " & InvoiceLine & " " & Trim(msg), 90, 0)
'Printer.Print " Line " & InvoiceLine & " "; Trim(msg)
Else
    'MsgBox msg, , Trim(Supplier) & " EDI Invoice " & Trim(invoice) & " line " & InvoiceLine
End If

gboolBadLineFlag = True

End Sub

Public Sub EDIlineErrorNoStopInv(Invoice, InvoiceLine, Supplier, msg As String, Dept As String)

If gboolValidateOnly Then
Printer.FontBold = True
Printer.Print "** " & UCase(Trim(Dept)) & " - THIS ERROR WILL NOT STOP THE INVOICE ** "
'Printer.Print "****";
Printer.FontBold = False
Call split_text("Line " & InvoiceLine & " " & Trim(msg), 90, 0)
'Printer.Print " Line " & InvoiceLine & " "; Trim(msg)
Else
    'MsgBox msg, , Trim(Supplier) & " EDI Invoice " & Trim(invoice) & " line " & InvoiceLine
End If

'gboolBadLineFlag = True

End Sub

Public Sub UpdateResultsTable(ByVal DbStoreSupp As String, ByVal DbStoreFile As String, ByVal DbStoreInv As String, ByVal DbStoreAdvice As String, ByVal DbStoreOrder As String, _
ByVal DbStoreCoff As String, ByVal DbStoreDelDate As String, ByVal DbStoreInvDate As String, ByVal DbStoreResult As String, ByVal DbStoreFailure As String, _
ByVal DbStoreFailure1 As String, ByVal DbStoreFailure2 As String, ByVal DbStoreFailure3 As String, ByVal DbStoreFailure4 As String, ByVal DbStoreFailure5 As String, _
ByVal DbStoreFailure6 As String, ByVal DbStoreFailure7 As String, ByVal DbStoreFailure8 As String, ByVal DbStoreFailure9 As String, ByVal DbStoreFailure10 As String, _
ByVal AlreadyCheckedProduct As Boolean)

Dim rsUpdateResultsTable As ADODB.Recordset

If Trim(llun(DbStoreResult)) = "" Then DbStoreResult = " "
'If Left(DbStoreOrder, 2) = "TS" Then DbStoreResult = "STOCK"

Set rsUpdateResultsTable = New ADODB.Recordset
Set rsUpdateResultsTable.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM EDI_in_Results"
'qsql = qsql & " WHERE Branch = '" & gstrBranchNumber & "'"
qsql = qsql & " WHERE Supplier = '" & DbStoreSupp & "'"
qsql = qsql & " AND InvNo = '" & DbStoreInv & "'"
'qsql = qsql & " AND AdviceNote = '" & DbStoreAdvice & "'"
rsUpdateResultsTable.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

With rsUpdateResultsTable
    
    If .EOF And .BOF Then
    .AddNew
    !branch = GetBranchNumberFromLetters(Left(DbStoreOrder, 2)) 'gstrBranchNumber
    !Supplier = DbStoreSupp
    !FileName = DbStoreFile
    !InvNo = DbStoreInv
    !AdviceNote = DbStoreAdvice
    !Orderno = DbStoreOrder
    If IsNumeric(DbStoreCoff) Then
    !CoffNo = DbStoreCoff 'Right(DbStoreCoff, 6)
    !CoffNoText = ""
    Else
        !CoffNo = 0
        !CoffNoText = Left(DbStoreCoff, 10) 'Right(DbStoreCoff, 6)
    End If
    !DelDate = Format(DbStoreDelDate, "DD/MM/YYYY")
    !InvDate = Format(DbStoreInvDate, "DD/MM/YYYY")
    !CreatedDate = Now
    !CreatedBy = DBUser
    !Result = DbStoreResult
    !Failure = DbStoreFailure
    !Failure1 = DbStoreFailure1
    !Failure2 = DbStoreFailure2
    !Failure3 = DbStoreFailure3
    !Failure4 = DbStoreFailure4
    !Failure5 = DbStoreFailure5
    !Failure6 = DbStoreFailure6
    !Failure7 = DbStoreFailure7
    !Failure8 = DbStoreFailure8
    !Failure9 = DbStoreFailure9
    !Failure10 = DbStoreFailure10
    End If
    
    If AlreadyCheckedProduct = True And DbStoreResult = "PASS" Then
    !Status = "PASS_NEW"
    Else
        !Status = DbStoreResult
    End If
    
    !ModifiedDate = Now
    !ModifiedBy = DBUser
    .Update
    DoEvents
End With 'rsUpdateResultsTable

End Sub

Public Sub DoesCallOffExistForBranch(ByVal wrkCoffNo As Long, ByVal wrkBranch As String)

Dim rsDoesCallOffExistForBranch As ADODB.Recordset

OK = False

Set rsDoesCallOffExistForBranch = New ADODB.Recordset
Set rsDoesCallOffExistForBranch.ActiveConnection = TMBInvConnection
qsql = "SELECT coff_no FROM coff_line"
qsql = qsql & " WHERE coff_no = " & wrkCoffNo
qsql = qsql & " AND SUBSTRING(orderno, 1, 2) = '" & wrkBranch & "'"
qsql = qsql & " AND invoiced = 0"
qsql = qsql & " AND Complete = 0"
rsDoesCallOffExistForBranch.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsDoesCallOffExistForBranch.EOF And rsDoesCallOffExistForBranch.BOF Then Exit Sub

OK = True

End Sub

Public Sub DoesOrderExistForBranch(ByVal wrkOrderNo As String)

Dim rsDoesCallOffExistForBranch As ADODB.Recordset

OK = False

Set rsDoesCallOffExistForBranch = New ADODB.Recordset
Set rsDoesCallOffExistForBranch.ActiveConnection = TMBInvConnection
qsql = "SELECT orderno FROM sop_lines"
qsql = qsql & " WHERE orderno = '" & wrkOrderNo & "'"
rsDoesCallOffExistForBranch.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsDoesCallOffExistForBranch.EOF And rsDoesCallOffExistForBranch.BOF Then Exit Sub

OK = True

End Sub

Public Sub DoesCallOffMatchOrder(ByVal wrkCoffNo As Long, ByVal wrkOrderNo As String, ByRef wrkDorE As String)

Dim rsDoesCallOffMatchOrder As ADODB.Recordset

OK = False

Set rsDoesCallOffMatchOrder = New ADODB.Recordset
Set rsDoesCallOffMatchOrder.ActiveConnection = TMBInvConnection
qsql = "SELECT coff_no, orderno, d_or_e FROM coff_line"
qsql = qsql & " WHERE coff_no = " & wrkCoffNo
qsql = qsql & " AND orderno = '" & wrkOrderNo & "'"
qsql = qsql & " AND invoiced = 0"
qsql = qsql & " AND Complete = 0"
qsql = qsql & " AND SUBSTRING(orderno, 1, 2) = '" & Left(wrkOrderNo, 2) & "'"
rsDoesCallOffMatchOrder.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsDoesCallOffMatchOrder.EOF And rsDoesCallOffMatchOrder.BOF Then Exit Sub

wrkDorE = Trim(llun(rsDoesCallOffMatchOrder!D_OR_E))
DoEvents

OK = True

End Sub

Public Sub GoFindTheLineFromCoffAndOrder(ByRef wrkCoffNo As Long, ByRef wrkOrderNo As String, ByVal wrkQty As Currency, ByVal wrkBP As Currency, ByRef wrkMatchCount As Long, _
ByRef wrkProductCode As String, ByRef wrkAnalysisCode As String, ByRef wrkSizeShape As String, ByRef wrkLineNo As Long, ByVal wrkDelDate As String, ByVal wrkSuppInvNo As String, _
ByVal wrkSuppLineNo As String, wrkSupp As String, ByRef DbStoreFailure1 As String, ByRef DbStoreFailure2 As String, ByRef DbStoreFailure3 As String, _
ByRef DbStoreFailure4 As String, ByRef DbStoreFailure5 As String, ByRef DbStoreFailure6 As String, ByRef DbStoreFailure7 As String, ByRef DbStoreFailure8 As String, _
ByRef DbStoreFailure9 As String, ByRef DbStoreFailure10 As String, ByVal wrkDorE As String)

Dim rsGoFindTheLineFromCoffAndOrder As ADODB.Recordset
Dim level1 As Currency
Dim level2 As Currency
Dim level3 As Currency
Dim actBP As Currency

Dim BpError As Boolean
Dim DateError As Boolean
Dim QtyError As Boolean

Dim wrkGoodsNetGBP As Currency
Dim wrkCraneNetGBP As Currency
Dim wrkBandNetGBP As Currency
Dim wrkHaulNetGBP As Currency
Dim wrkBPNetGBP As Currency

OK = False
EDI_Undercharge = False
DoEvents

Set rsGoFindTheLineFromCoffAndOrder = New ADODB.Recordset
Set rsGoFindTheLineFromCoffAndOrder.ActiveConnection = TMBInvConnection
qsql = "SELECT coff_no, coff_line.orderno, qty_current, prodcode, AnalysisCode, SizeShape, coff_line.line, date_current, date_effective, bpper, haulper, coff_line.d_or_e,"
qsql = qsql & " GoodsGBP, goodsdisc1, goodsdisc2, goodsdisc3,"
qsql = qsql & " CraneGBP, cranedisc1, cranedisc2, cranedisc3,"
qsql = qsql & " BandGBP, banddisc1, banddisc2, banddisc3,"
qsql = qsql & " HaulGBP, hauldisc1, hauldisc2, hauldisc3,"
qsql = qsql & " SPGBP, spper, rev FROM coff_line"
qsql = qsql & " INNER JOIN sop_lines ON coff_line.orderno = sop_lines.orderno AND coff_line.line = sop_lines.line"
qsql = qsql & " WHERE coff_no = " & wrkCoffNo
qsql = qsql & " AND coff_line.orderno = '" & wrkOrderNo & "'"
qsql = qsql & " AND CommentType = 'P'"
qsql = qsql & " AND invoiced = 0"
qsql = qsql & " AND Complete = 0"
qsql = qsql & " AND qty_current <> 0"
qsql = qsql & " AND (id_tm_cancel = ''"
qsql = qsql & " OR id_tm_cancel IS NULL)"
'Check for line number if already populated
If LlunNo(wrkLineNo) > 0 Then qsql = qsql & " AND coff_line.line = " & wrkLineNo
'qsql = qsql & " AND MONTH(date_current) = '" & Month(wrkDelDate) & "'"
'qsql = qsql & " AND YEAR(date_current) = '" & Year(wrkDelDate) & "'"
qsql = qsql & " ORDER BY coff_no, coff_suffix"
rsGoFindTheLineFromCoffAndOrder.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

'rsGoFindTheLineFromCoffAndOrder.MoveLast
'rsGoFindTheLineFromCoffAndOrder.MoveFirst
'MsgBox (rsGoFindTheLineFromCoffAndOrder.RecordCount)

wrkMatchCount = 0
BpError = False
DateError = False
QtyError = False
wrkGoodsNetGBP = 0
wrkCraneNetGBP = 0
wrkBandNetGBP = 0
wrkHaulNetGBP = 0
wrkBPNetGBP = 0
GoodsNetGBP = 0
CraneNetGBP = 0
BandNetGBP = 0
HaulNetGBP = 0
BPNetGBP = 0
DoEvents

Do While Not rsGoFindTheLineFromCoffAndOrder.EOF

    'QUANTITY CHECK
    Dim SEJ_DIFF As Long
    If Trim(rsGoFindTheLineFromCoffAndOrder!BPper) = "1000" Then
        SEJ_DIFF = 1000
    ElseIf Trim(rsGoFindTheLineFromCoffAndOrder!BPper) = "each" Then
        SEJ_DIFF = 0
    ElseIf Trim(rsGoFindTheLineFromCoffAndOrder!BPper) = "sqm" Then
        SEJ_DIFF = 0
    Else
        SEJ_DIFF = 1000
    End If
    
    'debug.print CCur(Format(rsGoFindTheLineFromCoffAndOrder!qty_current, "#0.00")) & " | " & CCur(Format(wrkQty, "#0.00"))
    If (CCur(Format(rsGoFindTheLineFromCoffAndOrder!qty_current, "#0.00")) <= CCur(Format(wrkQty + SEJ_DIFF, "#0.00"))) And (CCur(Format(rsGoFindTheLineFromCoffAndOrder!qty_current, "#0.00")) >= CCur(Format(wrkQty - SEJ_DIFF, "#0.00"))) Then
        
        'DELIVERY DATE CHECK
        'debug.print DateDiff("d", rsGoFindTheLineFromCoffAndOrder!date_current, wrkDelDate)
        If DateDiff("d", rsGoFindTheLineFromCoffAndOrder!date_current, wrkDelDate) >= -14 And DateDiff("d", rsGoFindTheLineFromCoffAndOrder!date_current, wrkDelDate) <= 14 Then
            
            'ORDER BP CHECK
            If CDate(Format(wrkDelDate, gconstDDMMYYYY)) >= CDate(Format(rsGoFindTheLineFromCoffAndOrder!date_effective, gconstDDMMYYYY)) Then
                wrkGoodsNetGBP = netBPafterDiscounts(rsGoFindTheLineFromCoffAndOrder!GoodsGBP, rsGoFindTheLineFromCoffAndOrder!goodsdisc1, rsGoFindTheLineFromCoffAndOrder!goodsdisc2, rsGoFindTheLineFromCoffAndOrder!goodsdisc3)
                wrkCraneNetGBP = netBPafterDiscounts(rsGoFindTheLineFromCoffAndOrder!CraneGBP, rsGoFindTheLineFromCoffAndOrder!cranedisc1, rsGoFindTheLineFromCoffAndOrder!cranedisc2, rsGoFindTheLineFromCoffAndOrder!cranedisc3)
                wrkBandNetGBP = netBPafterDiscounts(rsGoFindTheLineFromCoffAndOrder!BandGBP, rsGoFindTheLineFromCoffAndOrder!banddisc1, rsGoFindTheLineFromCoffAndOrder!banddisc2, rsGoFindTheLineFromCoffAndOrder!banddisc3)
                wrkHaulNetGBP = netBPafterDiscounts(rsGoFindTheLineFromCoffAndOrder!HaulGBP, rsGoFindTheLineFromCoffAndOrder!hauldisc1, rsGoFindTheLineFromCoffAndOrder!hauldisc2, rsGoFindTheLineFromCoffAndOrder!hauldisc3)
                wrkBPNetGBP = wrkGoodsNetGBP + wrkBandNetGBP + wrkCraneNetGBP '+ wrkHaulNetGBP
                DoEvents
                'debug.print CCur(Format(wrkBPNetGBP, "#0.00")) & "  |  " & CCur(Format(wrkBP, "#0.00")) & "  ||  " & CCur(Format(wrkHaulNetGBP, "#0.00")) & "  |  " & CCur(Format(wrkBP, "#0.00"))
                
                'Check if this line has any haulage, if it does then check if either the goods or haulage are within £1. If not then just check the goods
                If wrkHaulNetGBP > 0 Then
                    If ((CCur(Format(wrkBPNetGBP, "#0.00")) <= CCur(Format(wrkBP + 1, "#0.00"))) And (CCur(Format(wrkBPNetGBP, "#0.00")) >= CCur(Format(wrkBP - 1, "#0.00")))) Or _
                       ((CCur(Format(wrkHaulNetGBP, "#0.00")) <= CCur(Format(wrkBP + 1, "#0.00"))) And (CCur(Format(wrkHaulNetGBP, "#0.00")) >= CCur(Format(wrkBP - 1, "#0.00")))) Then
                    Else
                        BpError = True
                        EDI_Undercharge = False
                        GoTo NoMatchFound
                    End If
                Else
                    If ((CCur(Format(wrkBPNetGBP, "#0.00")) <= CCur(Format(wrkBP + 1, "#0.00"))) And (CCur(Format(wrkBPNetGBP, "#0.00")) >= CCur(Format(wrkBP - 1, "#0.00")))) Then
                    Else
                        BpError = True
                        EDI_Undercharge = False
                        GoTo NoMatchFound
                    End If
                End If
                
                'Add match
                wrkMatchCount = wrkMatchCount + 1
                'wrkCoffNo = Trim(llun(rsGoFindTheLineFromCoffAndOrder!coff_no))
                'wrkOrderNo = Trim(llun(rsGoFindTheLineFromCoffAndOrder!Orderno))
                wrkLineNo = Trim(llun(rsGoFindTheLineFromCoffAndOrder!Line))
                wrkProductCode = Trim(llun(rsGoFindTheLineFromCoffAndOrder!prodcode))
                wrkAnalysisCode = Trim(llun(rsGoFindTheLineFromCoffAndOrder!analysiscode))
                wrkSizeShape = Trim(llun(rsGoFindTheLineFromCoffAndOrder!sizeshape))
                BPper = rsGoFindTheLineFromCoffAndOrder!BPper
                HaulPer = rsGoFindTheLineFromCoffAndOrder!HaulPer
                SPGBP = rsGoFindTheLineFromCoffAndOrder!SPGBP
                SPPer = rsGoFindTheLineFromCoffAndOrder!SPPer
                RevisionNo = rsGoFindTheLineFromCoffAndOrder!Rev
                GoodsNetGBP = wrkGoodsNetGBP
                CraneNetGBP = wrkCraneNetGBP
                BandNetGBP = wrkBandNetGBP
                HaulNetGBP = wrkHaulNetGBP
                BPNetGBP = wrkBPNetGBP
NoMatchFound:
'                Else
'
'                    'EDI UNDERCHARGES
'                    'If CCur(Format(wrkBP + 1, "#0.00")) < CCur(Format(wrkBPNetGBP, "#0.00")) Then
'                    'EDI_Undercharge = True
'                    'Else
'                        EDI_Undercharge = False
'                    'End If
'
'                    BpError = True
'                    'If DBUser = "SEJ" And wrkMatchCount <> 1 Then MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "ORDER EXISTS BUT NO MATCH ON BP FOUND" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
'                    'Call EDIlineError(wrkSuppInvNo, wrkSuppLineNo, wrkSupp, "Call-off " & wrkCoffNo & " exists but could not match the BP, please check with the branch", "BRANCH")
'                    'Call StoreFailure("BRANCH", "Call-off " & wrkCoffNo & " exists but could not match the BP, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
'                End If
            Else
                'REVISION BP CHECK
                Call getRevisionsNew(wrkOrderNo, rsGoFindTheLineFromCoffAndOrder!Line, wrkDorE)
                If OK Then
               
                rsSopRevision.MoveFirst
                Do Until rsSopRevision.EOF
                    If CDate(Format(rsEDIInvoiceHead!DeliveryDate, gconstDDMMYYYY)) >= CDate(Format(rsSopRevision!date_effective, gconstDDMMYYYY)) Then Exit Do
                    rsSopRevision.MoveNext
                Loop
                If rsSopRevision.BOF Or rsSopRevision.EOF Then
                    BpError = True
                    GoTo SkipCOFF
                End If
                wrkGoodsNetGBP = netBPafterDiscounts(rsSopRevision!GoodsGBP, rsSopRevision!goodsdisc1, rsSopRevision!goodsdisc2, rsSopRevision!goodsdisc3)
                wrkCraneNetGBP = netBPafterDiscounts(rsSopRevision!CraneGBP, rsSopRevision!cranedisc1, rsSopRevision!cranedisc2, rsSopRevision!cranedisc3)
                wrkBandNetGBP = netBPafterDiscounts(rsSopRevision!BandGBP, rsSopRevision!banddisc1, rsSopRevision!banddisc2, rsSopRevision!banddisc3)
                wrkHaulNetGBP = netBPafterDiscounts(rsSopRevision!HaulGBP, rsSopRevision!hauldisc1, rsSopRevision!hauldisc2, rsSopRevision!hauldisc3)
                wrkBPNetGBP = wrkGoodsNetGBP + wrkBandNetGBP + wrkCraneNetGBP '+ wrkHaulNetGBP
                DoEvents

                'Check if this line has any haulage, if it does then check if either the goods or haulage are within £1. If not then just check the goods
                If wrkHaulNetGBP > 0 Then
                    If ((CCur(Format(wrkBPNetGBP, "#0.00")) <= CCur(Format(wrkBP + 1, "#0.00"))) And (CCur(Format(wrkBPNetGBP, "#0.00")) >= CCur(Format(wrkBP - 1, "#0.00")))) Or _
                       ((CCur(Format(wrkHaulNetGBP, "#0.00")) <= CCur(Format(wrkBP + 1, "#0.00"))) And (CCur(Format(wrkHaulNetGBP, "#0.00")) >= CCur(Format(wrkBP - 1, "#0.00")))) Then
                    Else
                        BpError = True
                        EDI_Undercharge = False
                        GoTo NoMatchFoundRev
                    End If
                Else
                    If ((CCur(Format(wrkBPNetGBP, "#0.00")) <= CCur(Format(wrkBP + 1, "#0.00"))) And (CCur(Format(wrkBPNetGBP, "#0.00")) >= CCur(Format(wrkBP - 1, "#0.00")))) Then
                    Else
                        BpError = True
                        EDI_Undercharge = False
                        GoTo NoMatchFoundRev
                    End If
                End If
'                    If ((CCur(Format(wrkBPNetGBP, "#0.00")) <= CCur(Format(wrkBP + 1, "#0.00"))) And (CCur(Format(wrkBPNetGBP, "#0.00")) >= CCur(Format(wrkBP - 1, "#0.00")))) Or _
'                       ((CCur(Format(wrkHaulNetGBP, "#0.00")) <= CCur(Format(wrkBP + 1, "#0.00"))) And (CCur(Format(wrkHaulNetGBP, "#0.00")) >= CCur(Format(wrkBP - 1, "#0.00")))) Then
                    wrkMatchCount = wrkMatchCount + 1
                    GoodsNetGBP = wrkGoodsNetGBP
                    CraneNetGBP = wrkCraneNetGBP
                    BandNetGBP = wrkBandNetGBP
                    HaulNetGBP = wrkHaulNetGBP
                    BPNetGBP = wrkBPNetGBP
                    'wrkCoffNo = Trim(llun(rsGoFindTheLineFromCoffAndOrder!coff_no))
                    'wrkOrderNo = Trim(llun(rsGoFindTheLineFromCoffAndOrder!Orderno))
                    wrkLineNo = Trim(llun(rsSopRevision!Line))
                    wrkProductCode = Trim(llun(rsSopRevision!prodcode))
                    wrkAnalysisCode = Trim(llun(rsSopRevision!analysiscode))
                    wrkSizeShape = Trim(llun(rsSopRevision!sizeshape))
                    BPper = rsSopRevision!BPper
                    HaulPer = rsSopRevision!HaulPer
                    SPGBP = rsSopRevision!SPGBP
                    SPPer = rsSopRevision!SPPer
                    RevisionNo = rsSopRevision!Rev
NoMatchFoundRev:
'                    Else
'                        BpError = True
'                        'If DBUser = "SEJ" And wrkMatchCount <> 1 Then MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "ORDER EXISTS BUT NO MATCH ON BP FOUND" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
'                        'Call EDIlineError(wrkSuppInvNo, wrkSuppLineNo, wrkSupp, "Call-off " & wrkCoffNo & " exists but could not match the BP, please check with the branch", "BRANCH")
'                        'Call StoreFailure("BRANCH", "Call-off " & wrkCoffNo & " exists but could not match the BP, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
'                    End If
                End If
            End If
        Else
            DateError = True
            'If DBUser = "SEJ" And wrkMatchCount <> 1 Then MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "ORDER EXISTS BUT NO MATCH ON DEL DATE FOUND" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
            'Call EDIlineError(wrkSuppInvNo, wrkSuppLineNo, wrkSupp, "Call-off " & wrkCoffNo & " exists but could not match the DELIVERY DATE, please check with the branch", "BRANCH")
            'Call StoreFailure("BRANCH", "Call-off " & wrkCoffNo & " exists but could not match the DELIVERY DATE, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
        End If
    Else
        QtyError = True
        'If DBUser = "SEJ" And wrkMatchCount <> 1 Then MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "ORDER EXISTS BUT NO MATCH ON QTY FOUND" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
        'Call EDIlineError(wrkSuppInvNo, wrkSuppLineNo, wrkSupp, "Call-off " & wrkCoffNo & " exists but could not match the QUANTITY, please check with the branch", "BRANCH")
        'Call StoreFailure("BRANCH", "Call-off " & wrkCoffNo & " exists but could not match the QUANTITY, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    End If
    
SkipCOFF:
    
    rsGoFindTheLineFromCoffAndOrder.MoveNext
Loop
DoEvents

If wrkMatchCount = 1 Then
'rsGoFindTheLineFromCoffAndOrder.MoveFirst
''wrkCoffNo = Trim(llun(rsGoFindTheLineFromCoffAndOrder!coff_no))
''wrkOrderNo = Trim(llun(rsGoFindTheLineFromCoffAndOrder!Orderno))
'wrkLineNo = Trim(llun(rsGoFindTheLineFromCoffAndOrder!Line))
'wrkProductCode = Trim(llun(rsGoFindTheLineFromCoffAndOrder!prodcode))
'wrkAnalysisCode = Trim(llun(rsGoFindTheLineFromCoffAndOrder!analysiscode))
'wrkSizeShape = Trim(llun(rsGoFindTheLineFromCoffAndOrder!sizeshape))
OK = True
Else
    OK = False
    
    If BpError = True Then
        'EDI UNDERCHARGES
        If EDI_Undercharge = True Then
        OK = True
        Exit Sub
        End If
    Call EDIlineErrorNoStopInv(wrkSuppInvNo, wrkSuppLineNo, wrkSupp, "Call-off " & wrkCoffNo & " exists but could not match the BP, please check with the branch", "BRANCH")
    Call StoreFailure("BRANCH", "Call-off " & wrkCoffNo & " exists but could not match the BP, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    End If
    
    If DateError = True Then
    Call EDIlineErrorNoStopInv(wrkSuppInvNo, wrkSuppLineNo, wrkSupp, "Call-off " & wrkCoffNo & " exists but could not match the DELIVERY DATE, please check with the branch", "BRANCH")
    Call StoreFailure("BRANCH", "Call-off " & wrkCoffNo & " exists but could not match the DELIVERY DATE, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    End If
    
    If QtyError = True Then
    Call EDIlineErrorNoStopInv(wrkSuppInvNo, wrkSuppLineNo, wrkSupp, "Call-off " & wrkCoffNo & " exists but could not match the QUANTITY, please check with the branch", "BRANCH")
    Call StoreFailure("BRANCH", "Call-off " & wrkCoffNo & " exists but could not match the QUANTITY, please check with the branch", DbStoreFailure1, DbStoreFailure2, DbStoreFailure3, DbStoreFailure4, DbStoreFailure5, DbStoreFailure6, DbStoreFailure7, DbStoreFailure8, DbStoreFailure9, DbStoreFailure10)
    End If
    
End If
DoEvents

'Do While Not rsGoFindTheLineFromCoffAndOrder.EOF
'    'debug.print rsGoFindTheLineFromCoffAndOrder!qty_current
'    rsGoFindTheLineFromCoffAndOrder.MoveNext
'Loop
'DoEvents

End Sub

Public Sub GoFindTheLineFromCoff(ByVal wrkCoffNo As Long, ByVal wrkOrderNo As String, ByVal wrkQty As Long, ByVal wrkBP As Currency, ByRef MatchCount As Long)

Dim rsGoFindTheLineFromCoff As ADODB.Recordset

OK = False

Set rsGoFindTheLineFromCoff = New ADODB.Recordset
Set rsGoFindTheLineFromCoff.ActiveConnection = TMBInvConnection
qsql = "SELECT coff_no, coff_line.orderno, qty_current, GoodsGBP FROM coff_line"
qsql = qsql & " INNER JOIN sop_lines ON coff_line.orderno = sop_lines.orderno AND coff_line.line = sop_lines.line"
qsql = qsql & " WHERE coff_no = " & wrkCoffNo
qsql = qsql & " AND SUBSTRING(coff_line.orderno, 1, 2) = '" & Left(wrkOrderNo, 2) & "'"
qsql = qsql & " AND CommentType = 'P'"
qsql = qsql & " AND invoiced = 0"
qsql = qsql & " AND qty_current <> 0"
rsGoFindTheLineFromCoff.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

MatchCount = 0
DoEvents

Do While Not rsGoFindTheLineFromCoff.EOF
    'debug.print rsGoFindTheLineFromCoff!qty_current
    If Format(rsGoFindTheLineFromCoff!qty_current, "#0.00") = Format(wrkQty, "#0.00") Then
        If Format(rsGoFindTheLineFromCoff!GoodsGBP, "#0.00") = Format(wrkBP, "#0.00") Then
        MatchCount = MatchCount + 1
        End If
    End If
    rsGoFindTheLineFromCoff.MoveNext
Loop
DoEvents

If MatchCount = 1 Then
OK = True
Else
    OK = False
End If
DoEvents

End Sub

Public Sub GoFindTheLineFromOrder(ByRef wrkCoffNo As Long, ByRef wrkOrderNo As String, ByVal wrkQty As Long, ByVal wrkBP As Currency, ByRef wrkMatchCount As Long, ByRef wrkProductCode As String, ByRef wrkAnalysisCode As String, ByRef wrkSizeShape As String, ByRef wrkLineNo As Long, ByVal wrkDelDate As String)

Dim rsGoFindTheLineFromOrder As ADODB.Recordset
Dim level1 As Currency
Dim level2 As Currency
Dim level3 As Currency
Dim actBP As Currency

OK = False

Set rsGoFindTheLineFromOrder = New ADODB.Recordset
Set rsGoFindTheLineFromOrder.ActiveConnection = TMBInvConnection
qsql = "SELECT coff_no, coff_line.orderno, qty_current, GoodsGBP, bpper, goodsdisc1, goodsdisc2, goodsdisc3, prodcode, AnalysisCode, SizeShape, coff_line.line, date_current FROM coff_line"
qsql = qsql & " INNER JOIN sop_lines ON coff_line.orderno = sop_lines.orderno AND coff_line.line = sop_lines.line"
qsql = qsql & " WHERE sop_lines.orderno = '" & wrkOrderNo & "'"
qsql = qsql & " AND CommentType = 'P'"
qsql = qsql & " AND invoiced = 0"
qsql = qsql & " AND Complete = 0"
qsql = qsql & " AND qty_current <> 0"
'qsql = qsql & " AND MONTH(date_current) = '" & Month(wrkDelDate) & "'"
'qsql = qsql & " AND YEAR(date_current) = '" & Year(wrkDelDate) & "'"
qsql = qsql & " ORDER BY date_current ASC, coff_no, coff_suffix"
rsGoFindTheLineFromOrder.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

wrkMatchCount = 0
DoEvents

Do While Not rsGoFindTheLineFromOrder.EOF
    'debug.print rsGoFindTheLineFromOrder!qty_current
    If Format(rsGoFindTheLineFromOrder!qty_current, "#0.00") = Format(wrkQty, "#0.00") Then
        'debug.print DateDiff("d", rsGoFindTheLineFromOrder!date_current, wrkDelDate)
        If DateDiff("d", rsGoFindTheLineFromOrder!date_current, wrkDelDate) >= -14 And DateDiff("d", rsGoFindTheLineFromOrder!date_current, wrkDelDate) <= 14 Then
    
            level1 = Format(rsGoFindTheLineFromOrder!GoodsGBP, "#,##0.00##")
            level1 = level1 - (level1 * (rsGoFindTheLineFromOrder!goodsdisc1 / 100))
            level2 = level1 - (level1 * (rsGoFindTheLineFromOrder!goodsdisc2 / 100))
            level3 = level2 - (level2 * (rsGoFindTheLineFromOrder!goodsdisc3 / 100))
            actBP = level3
    
            If Format(actBP, "#0.00") = Format(wrkBP, "#0.00") Then
            wrkMatchCount = wrkMatchCount + 1
            
            wrkCoffNo = Trim(llun(rsGoFindTheLineFromOrder!coff_no))
            wrkOrderNo = Trim(llun(rsGoFindTheLineFromOrder!Orderno))
            wrkLineNo = Trim(llun(rsGoFindTheLineFromOrder!Line))
            wrkProductCode = Trim(llun(rsGoFindTheLineFromOrder!prodcode))
            wrkAnalysisCode = Trim(llun(rsGoFindTheLineFromOrder!analysiscode))
            wrkSizeShape = Trim(llun(rsGoFindTheLineFromOrder!sizeshape))
            
            Else
                'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "ORDER EXISTS BUT NO MATCH ON BP FOUND" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
            End If
        Else
            'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "ORDER EXISTS BUT NO MATCH ON DEL DATE FOUND" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
        End If
    Else
        'MsgBox "NEW ROUTINE - THIS BIT HAS NOT BEEN SOLVED YET!" & Chr(10) & Chr(10) & "ORDER EXISTS BUT NO MATCH ON QTY FOUND" & Chr(10) & Chr(10) & "PRESS CTRL + SCRLK", vbCritical, "Please note...."
    End If
    rsGoFindTheLineFromOrder.MoveNext
Loop
DoEvents

If wrkMatchCount = 1 Then
'rsGoFindTheLineFromOrder.MoveFirst
'wrkCoffNo = Trim(llun(rsGoFindTheLineFromOrder!coff_no))
'wrkOrderNo = Trim(llun(rsGoFindTheLineFromOrder!Orderno))
'wrkLineNo = Trim(llun(rsGoFindTheLineFromOrder!Line))
'wrkProductCode = Trim(llun(rsGoFindTheLineFromOrder!prodcode))
'wrkAnalysisCode = Trim(llun(rsGoFindTheLineFromOrder!analysiscode))
'wrkSizeShape = Trim(llun(rsGoFindTheLineFromOrder!sizeshape))
OK = True
Else
    OK = False
End If
DoEvents

End Sub

Public Sub CreateEDIUndercharge(ByVal strIntInvNo As String, ByVal strAdviceNote As String, ByVal strBON As String, ByVal lngLine As Long, ByVal lngCoffNo As Long, ByVal lngCoffSuffix As Long, ByVal strSeqNo As String, ByVal strSuppInvNo As String, ByVal curBPUnderChargeGBP As Currency, ByVal strSuppInvDate As String, ByVal strDynDocNo As String)

qsql = "SELECT * FROM dbo_pidettmp"
qsql = qsql & " WHERE IntInvNo = '" & strIntInvNo & "'"
qsql = qsql & " AND AdviceNote = '" & strAdviceNote & "'"
qsql = qsql & " AND OrderNo = '" & strBON & "'"
qsql = qsql & " AND Line = " & lngLine
qsql = qsql & " AND Coff_No = " & lngCoffNo
'qsql = qsql & " AND Coff_Suffix = " & lngCoffSuffix 'Removed CIM 04/02/2020
qsql = qsql & " AND Seqno = " & CCur(LlunNo(strSeqNo))
Set rsBPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

If rsBPInv.EOF And rsBPInv.BOF Then
MsgBox "UNDERCHARGE ERROR!" & Chr(10) & Chr(10) & "There has been a problem creating an undercharge, speak to IT immediatley quoting " & gstrInternalBPInvoiceno & "/" & _
       lngLine & "/" & lngCoffNo & "/" & lngCoffSuffix & "/" & LlunNo(strSeqNo) & ".", vbCritical, "Please note...."
Else
    'Get and increment next undercharge number
    Call getSysNos("BPUC")
    Call incrementSysNos("BPUC")

    'Create the undercharge record
    TSQL = "INSERT INTO dbo_BPUCPend (UcNo,Branch,IntInvNo,Supplier,SupplrInvNo,AdviceNote," & _
    "OrderNo,Line,Rev,coff_no,Coff_Suffix,Seqno,UCDate,UCAmt,BPCurncyID,UCAmtSupplierCurrency,CreatdDt,CreatdBy,ModifDt,ModifBy) VALUES (" & _
    "'UC" + Trim(Str(rsSysNos!numval)) + "'," & _
    "'" + EDI_Branch + "'," & _
    "'" + rsBPInv!IntInvNo + "'," & _
    "'" + Trim(rsSopHeadeR!Supplier) + "'," & _
    "'" + Trim(strSuppInvNo) + "'," & _
    "'" + Trim(rsBPInv!AdviceNote) + "'," & _
    "'" + Trim(rsBPInv!Orderno) + "'," & _
    Trim(Str(rsBPInv!Line)) + "," & _
    "'" + Trim(rsBPInv!Rev) + "'," & _
    Str(rsBPInv!coff_no) + "," & _
    Trim(Str(rsBPInv!COFF_Suffix)) + "," & _
    Trim(Str(rsBPInv!seqno)) + "," & _
    "'" + Format(Now(), gconstDDMMYYYY) + "'," & _
    Str(curBPUnderChargeGBP) + "," & _
    "'" + Trim(rsSopHeadeR!BPCurncyID) + "'," & _
    Str(rsBPInv!UcAmt) + "," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "')"
    'MsgBox TSQL
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

    'Set gintSalesSplit (% to salesperson1)
    Call setSalesSplit(Trim(rsBPInv!Orderno))

    TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsBPInv!Orderno) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

    'Create trnlogbp record for the undercharge
    TSQL = "INSERT INTO dbo_trnlogbp (Supplierinvoiceno,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote,OrderNo,Line" & _
    ",Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,CustomerCodeAmended," & _
    "SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
    ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
    "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer" & _
    ",Qty,BPTheoLineValGBP,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR," & _
    "CraneLinevalGBP,CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevaGBP," & _
    "BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID," & _
    "HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3," & _
    "TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType,DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,BPCurrencyID) VALUES (" & _
    "'" + Trim(strSuppInvNo) + "',"
    TSQL = TSQL + "'" + Format(strSuppInvDate, gconstDDMMYYYY) + "'," + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + ",'" + EDI_Branch + "'," & _
    "'" + rsBPInv!OrderType + "'," & _
    "'UC" + Trim(Str(rsSysNos!numval)) + "'," & _
    "'" + strDynDocNo + "'," & _
    "'" + rsBPInv!AdviceNote + "'," & _
    "'" + rsBPInv!Orderno + "'," & _
    Str(rsBPInv!Line) + "," & _
    "'" + rsBPInv!Rev + "'," & _
    Str(rsBPInv!coff_no) + "," & _
    Str(rsBPInv!COFF_Suffix) + "," & _
    Str(rsBPInv!seqno) + "," & _
    "2," & _
    "'" + rsBPInv!customer + "','" + rsBPInv!customer + "'," & _
    "'" + rsBPInv!Supplier + "','" + rsBPInv!Supplier + "'," & _
    "'" + rsBPInv!works + "'," & _
    Str(rsBPInv!TMBRickYard) + "," & _
    "'" + IIf(IsNull(rsBPInv!prodcode), "", rsBPInv!prodcode) + "'," & _
    "'" + IIf(IsNull(rsBPInv!sizeshape), "", rsBPInv!sizeshape) + "',"
    TSQL = TSQL + "'" + IIf(IsNull(rsBPInv!analysiscode), "", rsBPInv!analysiscode) + "'," & _
    """" + IIf(IsNull(rsBPInv!Desc1), "", rsBPInv!Desc1) + """" + "," & _
    "'" + IIf(IsNull(rsBPInv!Desc2), "", rsBPInv!Desc2) + "'," & _
    "'" + IIf(IsNull(rsBPInv!Desc3), "", rsBPInv!Desc3) + "'," & _
    Str(curBPUnderChargeGBP) + "," + Str(rsBPInv!UcAmt) + ",0," & _
    "0,0,0,0,0,0,0,0,0," & _
    "'l/sum','l/sum',1," & _
    "0," & _
    Str(curBPUnderChargeGBP) + "," + Str(rsBPInv!UcAmt) + ",0," & _
    "0,0,0,0,0,0,0,0,0," & _
    "0,'" + rsBPInv!DorE + "'," & _
    "'" + IIf(IsNull(rsBPInv!Plot), "", rsBPInv!Plot) + "'," & _
    "'" + IIf(IsNull(rsBPInv!LiftStage), "", rsBPInv!LiftStage) + "'," & _
    "'" + IIf(IsNull(rsBPInv!BuyersOrder), "", rsBPInv!BuyersOrder) + "'," & _
    "'" + IIf(IsNull(rsBPInv!Salesperson1), "", rsBPInv!Salesperson1) + "'," & _
    "'" + IIf(IsNull(rsBPInv!Salesperson2), "", rsBPInv!Salesperson2) + "'," & _
    "'" + IIf(IsNull(rsBPInv!Salesperson3), "", rsBPInv!Salesperson3) + "'," & _
    "'" + IIf(IsNull(rsBPInv!TMSpecifier), "", rsBPInv!TMSpecifier) + " ',"
    TSQL = TSQL + "0," & _
    "'" + IIf(IsNull(rsBPInv!shipmthd), "", rsBPInv!shipmthd) + "'," & _
    "'" + IIf(IsNull(rsBPInv!OriginCountry), "", rsBPInv!OriginCountry) + "'," & _
    "'" + IIf(IsNull(rsBPInv!VehicleType), "", rsBPInv!VehicleType) + "'," & _
    "'','" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "','" + Trim(rsSopHeadeR!BPCurncyID) + "')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If

End Sub

Private Function CheckMultiLineMatch(SupplierInvoiceNo As String)
Dim rsMulti As ADODB.Recordset

Set rsMulti = New ADODB.Recordset
Set rsMulti.ActiveConnection = TMBInvConnection
qsql = "SELECT BuyersOrderLineNumber FROM EDI_in_Invoice_Line"
qsql = qsql & " WHERE SuppliersInvoiceNumber = '" & SupplierInvoiceNo & "'"
qsql = qsql & " AND BuyersCodeForSupplier <> 'TAYLOR0001'"
qsql = qsql & " GROUP BY BuyersOrderLineNumber"
qsql = qsql & " HAVING COUNT(SuppliersInvoiceNumber) > 1"
rsMulti.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText

If rsMulti.EOF And rsMulti.BOF Then
    CheckMultiLineMatch = False
Else
    CheckMultiLineMatch = True
End If

End Function

Public Function getInvoiceQuery(AdviceNote As String, SuppliersInvoiceNo As String)

Dim rsQueryHead As New ADODB.Recordset

Set rsQueryHead = New ADODB.Recordset
Set rsQueryHead.ActiveConnection = TMBInvConnection
qsql = "SELECT QueryNo FROM invoice_query_head"
If AdviceNote = "0" Then
    qsql = qsql & " WHERE ("
    qsql = qsql & " SupInvInvoice LIKE '" & SuppliersInvoiceNo & "'"
    qsql = qsql & " AND SupInvAdvice LIKE '" & AdviceNote & "')"
Else
    qsql = qsql & " WHERE ("
    qsql = qsql & " SupInvInvoice LIKE '" & AdviceNote & "'"
    qsql = qsql & " OR SupInvAdvice LIKE '" & AdviceNote & "')"
End If
qsql = qsql & " ORDER BY QueryNo"
rsQueryHead.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText

If rsQueryHead.EOF Or rsQueryHead.BOF Then
    getInvoiceQuery = ""
Else
    getInvoiceQuery = Trim(rsQueryHead!QueryNo)
End If

End Function
