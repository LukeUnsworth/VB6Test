Attribute VB_Name = "print_inv_routines"
Public Sub InvoicePrint(Invoice As String, singleshot As Integer, print_another As Boolean)

' A customer is set for proper EDI by inserting "EDI" in rsCustomer!BANKNAME or
' by including its group code at test_group: below

' if is_CopyInvoice false and customer is set as EDI then then this routine will not print a proper invoice but prints a dummy page instead

' if is_CopyInvoice true and customer is set as EDI then a paper invoice "COPY" is printed

Dim CumNetVal As Currency
Dim orderVolume As Currency
Dim tot_sp, tot_bp, tot_special As Currency

Dim InvDuedate As Date
Dim StartDate As Date

Dim boxwidth As Integer
Dim productLineCount As Integer ' counts product lines on each order
Dim stor_sizeline As Integer

Dim prodCode_array(50) As String * 2
Dim stor_letter As String * 1
Dim stor_productline As String
Dim work_addr1 As String * 30
Dim work_addr2 As String * 30
Dim work_addr3 As String * 30
Dim work_addr4 As String * 30
Dim work_addr5 As String * 30
Dim work_postcode As String * 10

Dim x As Long
Dim y As Long
Dim Y_height As Long
Dim y_bottom As Long

Dim PrintCustomersVATNo As Boolean

Dim StorePlot As String
Dim PlotTotal As Currency

printHeadings = True
'pageBottomBuffer = 1000
'Above line was commented out by MJB 03/08/99 to combat BINV/175
'Changed line follows immediately:
pageBottomBuffer = 1900
orderVolume = 0
PrintCustomersVATNo = False

this_invoice = Invoice

' reset product lines counter for this order
productLineCount = 0

Column1 = 45
Column2 = 1100
Column3 = 2200
Column4 = 2850
Column5 = 7000
Column6 = 7830 '8110
Column7 = 9850 '9870

' boxwidth is
boxwidth = 620

Screen.MousePointer = 11
InvRefString = ""

' get the customer record into rscustomer
Call getCustomer(rsSiHead!customer)
If Not OK Then
  MsgBox "Cannot find customer '" + Trim(rsSiHead!customer) + "' for invoice '" + Trim(rsSiHead!InvoiceNo) + "'. Printing aborted", vbOKOnly, "Printing problem"
  Exit Sub
End If

gstrSite1 = Trim(UCase(rsCustomer!custname))

' If original invoice and SUMMARY then print a token invoice
If Not is_CopyInvoice And Left(Trim(UCase(rsCustomer!BANKNAME)), 7) = "SUMMARY" Then
'If Left(Trim(UCase(rsCustomer!BANKNAME)), 7) = "SUMMARY" Then
    Call DummyInvoice(CStr(this_invoice), "SUMMARY")
    Exit Sub
End If

' next flag allows individual accounts to be flagged as EDI
' see next test which tests group code rather than individual accounts

If Left(Trim(UCase(rsCustomer!BANKNAME)), 3) = "EDI" Then
    If is_CopyInvoice Then
        ' print a real invoice with "COPY"
    Else
        ' print a daft invoice and exit
        ' Call DummyInvoice(CStr(this_invoice), "EDI")
        Exit Sub
    End If
End If

' next test is an alternative to !BANKNAME.
' it looks at the group field of the customer records to test for EDI so a paper invoice isnt printed
' 21/11/2011 ADD BAMNUT
' 02/08/2012 ADD HIGGIN001 and HIGGIN0101
' 03/02/2015 ADD LOVELL0601

'###########################################################################
'########## DON'T FORGET TO ADD 'EDI' TO BANKNAME ON THE CUSTOMER CARD #########
'###########################################################################

'SEJ_EDI
test_group:
Select Case Trim(rsCustomer!CPRCSTNM)
    '***LIVE ***
    Case "MORGAN1301"
    Case "BAMNUT0001"
    Case "CALAGR0001"
    Case "MCLAUG0001"
    Case "GALLIF0001", "GALLIF0011", "LINDEN0001", "LINDEN0701"  ', "EVOLUT0001" "GALLIF0101" Removed LOM 23/10/2020
        'Linden Thames Valley
        If Trim(rsSiHead!customer) = "LINDEN0530" Or Trim(rsSiHead!customer) = "LINDEN0537" Or Trim(rsSiHead!customer) = "LINDEN0552" Then
        GoTo edi_done
        End If
        'Linden Western
        If Trim(rsSiHead!customer) = "LINDEN0412" Or Trim(rsSiHead!customer) = "LINDEN1140" Then
        GoTo edi_done
        End If
'    Case "HIGGIN0001"
    Case "HIGGIN0101"
    Case "LOVELL0601"
    Case "KEEPMO0001"
    Case "WILLMO0102"
    Case "NORTHM0001"
    Case "THOMAS0015"
    Case "BALFOU0001"
        'This account is to be excluded as it is Balfours Euro account and is manually sent via email to tina.kennerk@balfourbeatty.com - ticket 12087
        If Trim(rsSiHead!customer) = "BALFOU0842" Then
        GoTo edi_done
        End If
    
    'Bewley have gone back to PDF during COVID-19
    'Re-enabled on 01/10/2020 as per Bewley / Mandy Davis
    'Removed on 13/04/2021 as per Bewley / Mandy Davis
    'Case "BEWLEY0001" 'LIVE ON 13/08/2018
    
    Case "GLADED0301" 'LIVE ON 03/09/2018
    Case "GLADED0901" 'LIVE ON 03/09/2018
    Case "BETTHO0601" 'LIVE ON 03/09/2018
    '*** TESTING ***
    'Case "CAREYP0001", "MAXPLA0001"
   'Case "BLOORJ0001"
    '*** NOT USED ***
    'Case "BELLWA0201"
    Case "SISKJO0001"
    Case "DENBUR0001" 'LIVE ON 26/07/2023
    Case "GRANTS0001" 'LIVE ON 28/03/2024
    Case "MURPHY0001"
    Case "MORGAN0001"
'    Case "MCCART1801"
    Case "KIERGR0001", "KIERSU0001", "KIERRE0231" '"KIERLI0001", "KIERPA0001" 'LIVE ON 12/02/2021
    Case "VINCIC0001", "INTEGR0401" 'LIVE ON 01/11/2021
    Case Else
        Select Case Trim(rsSiHead!customer)
            'Case "LINDEN1331", "LINDEN0937" '"LINDEN0031",
            'Case "GRANGE0230" Removed LOM 23/10/2020
            'Case "WESTBR0047" Removed LOM 23/10/2020
            'Case "LINDEN1412" 'Removed LOM 31/07/2020
            'Case "DR4DEV0031" Removed LOM 23/10/2020
            Case "GALLIF0829"
            Case Else
                GoTo edi_done
        End Select
End Select

    ' This invoice will be transferred by EDI so original paper invoice not required, but paper copy is allowed
    
    If is_CopyInvoice Then
        ' carry on and print a real invoice with "COPY"
    Else
        ' ignore it and exit
        Exit Sub
    End If
    
edi_done:


If singleshot = 1 Then
  Response = MsgBox(Invoice, vbYesNoCancel, "Print Invoice ?")
  If Response = vbNo Then Exit Sub
  If Response = vbCancel Then
    print_another = False
    Exit Sub
  End If
End If

If singleshot = 1 Then
Call SelectPrinter
If PrintOK = False Then Exit Sub
End If

' get the invoice lines

If Trim(rsCustomer!CPRCSTNM) = "HARRON0001" Then
Call getSiDet(Invoice, Trim(rsCustomer!CPRCSTNM))
Else
    If Trim(rsCustomer!CPRCSTNM) = "JONESH0001" Then
    Call getSiDet(Invoice, Trim(rsCustomer!CPRCSTNM))
    Else
        Call getSiDet(Invoice, "")
    End If
End If

' get the customer's invoice address into rsInvPadr

If UCase(Trim(rsSiHead!invaddrcode)) <> gconstFROMHEADER Then
    ' STATEMENT and all valid addresses appear in RM00102
    qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(rsSiHead!customer) + "' AND " & _
        "adrscode='" + Trim(rsSiHead!invaddrcode) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.BOF And rsInvPAdr.EOF Then
        MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!invaddrcode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
    End If
End If

' call-Off number =0 for till invoice and no call-off exists
If rsSiDet!coff_no = 0 Then GoTo use_order_address

' Get site address from Call-Off Header for first detail line on the order
' if no call-off header exists then use Order address from any order line
' rsSiDet already contains order lines from sidet

' Try coff_header first
Call get_coffHeader(rsSiDet!branch, rsSiDet!coff_no)
If OK Then
   With rsCoffHeader
        If Trim(!DelAddrCode) = gconstFROMHEADER Then
            gstrSite1 = llun(!site1)
            gstrSite2 = llun(!site2)
            gstrSite3 = llun(!site3)
            gstrSite4 = llun(!site4)
            gstrSite5 = llun(!site5)
            gstrSitePostCode = llun(!sitepostcode)
        Else
            gstrSite1 = rsCustomer!custname
            ' get the delivery address
            Call get_custAddress(!cust_code, Trim(!DelAddrCode))
            If Not OK Then
                MsgBox "Cannot find address for customer '" + Trim(!cust_code) + "' address code '" + Trim(!DelAddrCode) + Trim(!coff_no) + "'. Printing aborted", vbOKOnly, "Printing problem"
                Exit Sub
            End If
        End If
   End With
   GoTo have_site_address
End If

use_order_address:

 ' no call-off header so use order header instead
 ' This happens when an invoice has been generated from an order
  
  If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
     ' site1,site2 etc have all been set from order header
     Call getOrderHeader(rsSiDet!Orderno)
     If Not OK Then
        MsgBox "Cannot find order " + Trim(rsSiDet!Orderno), vbOKOnly, "Printing problem"
        Exit Sub
     End If
  Else
     ' get a real Dynamics delivery address into rscustaddr
     Call get_custAddress(Trim(rsSiHead!customer), Trim(rsSiHead!DelAddrCode))
     ' site2,site3 etc are set but site1 is unchanged
     If Not OK Then
        MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
     End If
  End If


have_site_address:

' get TM branch address into rsBranch
Call getBranch(rsSiHead!branch)
If Not OK Then
    MsgBox "Cannot find branch record for branch '" + Trim(rsSiHead!branch) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

Call printInvoiceHeader

'Printer.FontBold = True
'Helvetica (10)
'Printer.FontBold = True
'Helvetica (10)

'**************************************************************************

product_loop:

CumNetVal = 0

'Create recordset of all comments for this invoice
qsql = "SELECT * FROM dbo_sidetcmt WHERE tminvoiceno='" + Trim(rsSiHead!TMInvoiceNo) + "' " & _
    "ORDER BY seqno,commentno"
Set rsSiCmt = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiCmt.BOF And rsSiCmt.EOF Then
Else
    rsSiCmt.MoveLast
    rsSiCmt.MoveFirst
    
    ' Check for comments needing printing before product lines
    
    If rsSiCmt!seqno = 0 Then
        Do While rsSiCmt!seqno = 0
            commentLine_print
            rsSiCmt.MoveNext
            If rsSiCmt.EOF Then Exit Do 'line created 31/08/99 by MJB
        Loop
    End If
End If

' process every product line in sidet
StorePlot = ""
PlotTotal = 0
DoEvents

rsSiDet.MoveFirst
Do While Not rsSiDet.EOF

'Print the plot totals for Harron Homes
If Trim(rsCustomer!CPRCSTNM) = "HARRON0001" Or Trim(rsCustomer!CPRCSTNM) = "JONESH0001" Then
    If StorePlot = "" Then
    StorePlot = Trim(rsSiDet!Plot)
    Else
        If Trim(rsSiDet!Plot) <> StorePlot Then
        Printer.FontBold = True
        Printer.Print
        Printer.CurrentX = Column2 + 50
        Printer.Print "Plot Sub-Total (" & StorePlot & "):";
        Printer.CurrentX = Column7 + 300
        Printer.Print Format(PlotTotal, "#,###0.00")
        PlotTotal = 0
        StorePlot = Trim(rsSiDet!Plot)
        Printer.Print
        Printer.FontBold = False
        DoEvents
        End If
    End If
End If

' productline_print prints Customer ref etc if this has changed
    productLine_print
    Select Case rsSiHead!spCurncyID
    Case "GBP"
        CumNetVal = CumNetVal + CCur(rsSiDet!SPLineValGBP)
        PlotTotal = PlotTotal + CCur(rsSiDet!SPLineValGBP)
    Case "EUR"
        CumNetVal = CumNetVal + CCur(rsSiDet!SPLineValEUR)
        PlotTotal = PlotTotal + CCur(rsSiDet!SPLineValEUR)
    End Select
    
    ' look for comment lines matching the sequence number of this product line
    If Not rsSiCmt.EOF Then
        If rsSiCmt!seqno = rsSiDet!seqno Then
            'There are comments for this line
            If Not rsSiCmt.EOF Then
                Do While rsSiCmt!seqno = rsSiDet!seqno
                    commentLine_print
                    rsSiCmt.MoveNext
                    If rsSiCmt.EOF Then Exit Do
                Loop
            End If
        End If
    End If
    
    rsSiDet.MoveNext
Loop

'Print the last plot total for Harron Homes
If Trim(rsCustomer!CPRCSTNM) = "HARRON0001" Or Trim(rsCustomer!CPRCSTNM) = "JONESH0001" Then
    If rsSiDet.EOF Then
        If PlotTotal <> 0 Then
        Printer.FontBold = True
        Printer.Print
        Printer.CurrentX = Column2 + 50
        Printer.Print "Plot Sub-Total (" & StorePlot & "):";
        Printer.CurrentX = Column7 + 300
        Printer.Print Format(PlotTotal, "#,###0.00")
        PlotTotal = 0
        Printer.Print
        Printer.FontBold = False
        DoEvents
        End If
    End If
End If
'Print comment lines that where a) The comment sequence number is after that of the product lines.
'                               b) The order line is after that of the product lines.
Do While Not rsSiCmt.EOF
commentLine_print
rsSiCmt.MoveNext
Loop

'rsSiDet.MovePrevious
'Call PrintOrderLineComment(gstrBranchNumber, rsSiDet!Orderno, 9999, rsSiDet!Line, dbOpenSnapshot, "C", "Courier New", 10, True)
'rsSiDet.MoveNext

'Added by SEJ on 18/02/2009 as requested by Amy Jordan and Mandy Davis.
'The '21 DAY' text must be added by credit control/cash collection to the customer master record (RM00101).
If UCase(Left(Trim(rsCustomer!USERDEF1), 6)) = "21 DAY" Then
Printer.Print
Printer.CurrentX = Column2 + 50 'Column2
Printer.FontBold = True
Printer.Print "Please pay within 21 days"
Printer.FontBold = False
End If


'#################################################################################################################################################
'PAID BY PRO FORMA - START #######################################################################################################################
'#################################################################################################################################################
Dim wrkPfNumber As String
wrkPfNumber = GetPfNumber(rsSiHead!branch, this_invoice)
If Len(Trim(wrkPfNumber)) > 0 Then
'If UCase(Left(wrkPfNumber, 2)) = "PF" Then
    Printer.Print
    Printer.Print
    Printer.CurrentX = Column2 + 50
    Printer.Print "RELATES TO PRO-FORMA INVOICE " & wrkPfNumber
End If
'#################################################################################################################################################
'PAID BY PRO FORMA - END #########################################################################################################################
'#################################################################################################################################################


'*********************************************************

print_footer:

' Get Customer's payment term ID to calculate due date
' only required if settlement discount applies

If Not IsNull(rsSiHead!DiscPerc) Then
    If rsSiHead!DiscPerc > 0 Then
    '5/2/2 - paymentdate function created in GenDecs
    InvDuedate = paymentdate(rsCustomer!PYMTRMID, rsSiHead!TMInvoiceDate)
    End If
End If

'Helvetica (11)
Dim toty As Long
toty = Printer.ScaleHeight - 2100
toty = toty + 50
Printer.FontBold = True

Printer.CurrentY = toty + 300
Printer.CurrentX = Column1 + 50 'Column1
Printer.FontBold = True
Printer.Print "Tax Point Date: ";
Printer.FontBold = False
'Printer.CurrentX = Column1 + 1570
Printer.Print GetLongDate(rsSiHead!TMInvoiceDate);
'Printer.Print Format(rsSiHead!TMInvoiceDate, "d mmmm yyyy");

Helvetica (11)

Call GetCustomerVATNumber(Trim(rsSiHead!customer))
If OK Then
    If Trim(llun(rsVATNumber!Txrgnnum)) <> "" And Trim(LlunNo(rsSiHead!TaxValue)) = 0 Then
    PrintCustomersVATNo = True
    End If
End If

If rsSiHead!spCurncyID <> gconstGBP Then
    If PrintCustomersVATNo = False Then
        Printer.CurrentX = Column2 + 3000 '4200
    Else
        Printer.CurrentX = Column2 + 4200 - 1000
    End If
    Helvetica (8)
    Printer.Print "GBP equivalents : ";
    If PrintCustomersVATNo = False Then
    Printer.CurrentX = 5600 '6900
    Else
        Printer.CurrentX = 6900 - 1000
    End If
    Helvetica (8)
    ' 1/11/05 We have the full netvalue and the freight value in the header record
    ' calculate the VAT and round separately for each as this is how Dynamics does it
    
    ' alternatively could read the actual invoice record from Dynamics RM_SALES_OPEN
    ' and use values from there
    
    'gcurnetgbp = Format((rsSiHead!netValue - rsSiHead!nonDiscAmt) / rsSiHead!SpExchRate, "0.00")
    gcurnetgbp = Format((rsSiHead!netValue) / rsSiHead!SpExchRate, "0.00")
    Call AlignRight(Format(gcurnetgbp, "£ ###,##0.00"), 10)
End If

Helvetica (11)

Printer.FontBold = True
If PrintCustomersVATNo = False Then
Printer.CurrentX = Column6 + 100
Printer.Print "Goods:";
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Goods:";
End If
Printer.FontBold = False
Printer.CurrentX = Column7 + 100 '- 500
'Printer.CurrentY = Printer.CurrentY - 40
'Helvetica (12)
Printer.Print Format(rsSiHead!netValue, CurrencySymbol(rsSiHead!spCurncyID))
'Printer.Print AlignRight(Format(rsSiHead!netValue, "##,###,##0.00"), 12);

If CCur(rsSiHead!netValue) <> CumNetVal Then
MsgBox "Invoice number " + Trim(rsSiHead!TMInvoiceNo) + " has a value error! Do not send until corrected.", vbOKOnly, "Incorrect Invoice"
PRINTING_PROBLEM = True
End If

Printer.CurrentY = toty + 600

If Not IsNull(rsSiHead!DiscPerc) Then
  If rsSiHead!DiscPerc > 0 Then
  
' PPD2015 ****************************************************************************************************
    Helvetica (10)
    Printer.CurrentX = Column1 + 50
    If rsSiHead!TMInvoiceDate > DateSerial(2015, 3, 31) Then
        Helvetica (8)
        Printer.Print "A discount of " & rsSiHead!DiscPerc & "% of the full price applies if payment is made before " & GetLongDate(InvDuedate)
        Printer.CurrentX = Column1 + 50
        Printer.Print "No Credit Note will be issued"
        Printer.CurrentX = Column1 + 50
        Printer.Print "Following payment you must ensure you have only recovered the VAT actually paid"
        ' You may deduct Settlement Discount of ";
        'Printer.Print Format((rsSiHead!netValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "##,##0.00");
        
        'Printer.Print GetLongDate(InvDuedate);
    Else
        Printer.Print "You may deduct Settlement Discount of ";
        Printer.Print Format((rsSiHead!netValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "##,##0.00");
        Printer.Print " if paid before ";
        Printer.Print GetLongDate(InvDuedate);
    End If
  End If
End If

' /PPD2015 ****************************************************************************************************

Printer.CurrentY = toty + 600

Helvetica (11)

If rsSiHead!spCurncyID <> gconstGBP Then
    If PrintCustomersVATNo = False Then
        Printer.CurrentX = Column2 + 3000 '4200
    Else
        Printer.CurrentX = Column2 + 4200 - 1000
    End If
    Printer.FontBold = False
    Helvetica (8)
    Printer.Print "@ " & rsSiHead!SpExchRate & " " & rsSiHead!spCurncyID & "/GBP";
    If PrintCustomersVATNo = False Then
        Printer.CurrentX = 5600 '6900
    Else
        Printer.CurrentX = 6900 - 1000
    End If
    Helvetica (8)
    gcurtaxgbp = Format(rsSiHead!TaxValue / rsSiHead!SpExchRate, "0.00")
    Call AlignRight(Format(gcurtaxgbp, "£ ###,##0.00"), 10)
End If

Helvetica (11)

Printer.FontBold = True
If PrintCustomersVATNo = False Then
Printer.CurrentX = Column6 + 100
    If IsNull(rsSiHead!TxDtlPerc) Then
        Printer.Print "VAT:";
    Else
        Printer.Print "VAT (" + Trim(Str(rsSiHead!TxDtlPerc)) + "%):";
    End If
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Zero-rated intra-EC supply:";
End If
Printer.FontBold = False
Printer.CurrentX = Column7 + 100 '- 500
'Printer.CurrentY = Printer.CurrentY - 40
'Helvetica (12)
Printer.Print Format(rsSiHead!TaxValue, CurrencySymbol(rsSiHead!spCurncyID))
'Printer.Print AlignRight(Format(rsSiHead!TaxValue, "##,###,##0.00"), 12);

Printer.CurrentY = toty + 900

If rsSiHead!spCurncyID <> gconstGBP Then
        If PrintCustomersVATNo = False Then
            Printer.CurrentX = 5600 '6900
        Else
            Printer.CurrentX = 6900 - 1000
        End If
    Helvetica (8)
    Call AlignRight(Format(gcurnetgbp + gcurtaxgbp, "£ ###,##0.00"), 10)
End If

Helvetica (11)

Printer.CurrentX = Column1 + 50
'Helvetica (10)
If Len(Trim(rsCustomer!Txrgnnum)) > 0 Then
    Printer.FontBold = False
    Printer.Print "EC Article 28 Simplification invoice";
End If

Printer.FontBold = True
If PrintCustomersVATNo = False Then
Printer.CurrentX = Column6 + 100 'Column5 + 1250
Printer.Print "Total:";
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Total:";
End If
Printer.FontBold = False
Printer.CurrentX = Column7 + 100 '- 500
'Printer.CurrentY = Printer.CurrentY - 40
'Helvetica (12)
Printer.Print Format(rsSiHead!GrossValue, CurrencySymbol(rsSiHead!spCurncyID))
'Printer.Print AlignRight(Format(rsSiHead!GrossValue, "##,###,##0.00"), 12);

PrintCustomersVATNo = False

' print due date if there is discount allowed
'If Not IsNull(rsSiHead!DiscPerc) Then
'    If rsSiHead!DiscPerc > 0 Then
'    Printer.CurrentY = toty + 1200
'    'Printer.CurrentX = Column5 - 1100
'    Printer.CurrentX = 3650
'    Helvetica (10)
'    Printer.Print "You may deduct Settlement Discount of ";
'    'Printer.CurrentX = Column7 - 500
'    'Printer.CurrentY = Printer.CurrentY - 40
'    'Helvetica (12)
'    'Printer.Print AlignRight(Format((rsSiHead!netvalue - rsSiHead!nondiscvalue) * (rsSiHead!discperc / 100), "#,###,###,##0.00"), 12);
'    Printer.Print Format((rsSiHead!netValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "##,##0.00");
'    'Printer.Print AlignRight(Format((rsSiHead!netValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "##,##0.00"), 8);
'    'Printer.CurrentY = toty + 1500
'    'cy = Printer.CurrentY
'    'Printer.CurrentX = Column5 + 1000
'    'Helvetica (10)
'    Printer.Print " if paid before ";
'    'Printer.CurrentX = Column7 - 150
'    'Printer.CurrentX = Column7 - 210
'    'Printer.CurrentY = cy
'    'Helvetica (12)
'    Printer.Print GetLongDate(InvDuedate)
'    End If
'End If

Printer.FontBold = False

' now for the last few lines with our VAT no etc

' never required for copy invoices
'If is_CopyInvoice Then GoTo finish_it
' not required if preprinted paper being used
If PreprintedPaper Then GoTo finish_it

Call printFooterText(True, False, rsSiHead!customer, False)

finish_it:

'Printer.EndDoc
Screen.MousePointer = 1

End Sub

Public Sub tmpInvoicePrint(Invoice As String, singleshot As Integer, print_another As Boolean)

' this routine always updates sihead printed field

Dim CumNetVal As Currency

Dim InvDuedate As Date

Dim boxwidth As Integer
Dim orderVolume As Currency
Dim prodCode_array(50) As String * 2
Dim productLineCount As Integer ' counts product lines on each order
Dim stor_letter As String * 1
Dim stor_productline As String
Dim stor_sizeline As Integer
Dim StartDate As Date
Dim tot_sp, tot_bp, tot_special As Currency
Dim work_addr1 As String * 30
Dim work_addr2 As String * 30
Dim work_addr3 As String * 30
Dim work_addr4 As String * 30
Dim work_addr5 As String * 30
Dim work_postcode As String * 10
Dim x As Long
Dim y As Long
Dim Y_height As Long
Dim y_bottom As Long

printHeadings = True
'pageBottomBuffer = 1000
'Above line was commented out by MJB 03/08/99 to combat BINV/175
'Changed line follows immediately:
pageBottomBuffer = 1900
orderVolume = 0

If singleshot = 1 Then
  Response = MsgBox(Invoice, vbYesNoCancel, "Print Invoice ?")
  If Response = vbNo Then Exit Sub
  If Response = vbCancel Then
    print_another = False
    Exit Sub
  End If
End If

this_invoice = Invoice

' reset product lines counter for this order
productLineCount = 0

Column1 = 45
Column2 = 1100
Column3 = 2200
Column4 = 2850
Column5 = 7000
Column6 = 8110
Column7 = 9870

' boxwidth is
boxwidth = 620

Screen.MousePointer = 11
InvRefString = ""

' get the invoice lines
qsql = "SELECT * FROM dbo_sidettmp WHERE tminvoiceno='" + Invoice + "' order by seqno"
Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiDet.EOF And rsSiDet.BOF Then
  MsgBox "There are no lines on invoice '" + Invoice + "'. Printing aborted", vbOKOnly, "Printing problem"
  Exit Sub
End If
rsSiDet.MoveLast
rsSiDet.MoveFirst

' get the customer record into rscustomer

Call getCustomer(rsSiHead!customer)
If Not OK Then
  MsgBox "Cannot find customer '" + Trim(rsSiHead!customer) + "' for invoice '" + Trim(rsSiHead!InvoiceNo) + "'. Printing aborted", vbOKOnly, "Printing problem"
  Exit Sub
End If

gstrSite1 = Trim(UCase(rsCustomer!custname))

' If original invoice and SUMMARY then print a token invoice
If Not is_CopyInvoice And Left(Trim(UCase(rsCustomer!BANKNAME)), 7) = "SUMMARY" Then
'If Left(Trim(UCase(rsCustomer!BANKNAME)), 7) = "SUMMARY" Then
    Call DummyInvoice(CStr(this_invoice), "SUMMARY")
    Exit Sub
End If

' if original invoice and EDI then print a token invoice
If Not is_CopyInvoice And Left(Trim(UCase(rsCustomer!BANKNAME)), 3) = "EDI" Then
    Call DummyInvoice(CStr(this_invoice), "EDI")
    Exit Sub
End If

' get the customer's invoice address into rsInvPadr

If UCase(Trim(rsSiHead!invaddrcode)) <> gconstFROMHEADER Then
    ' STATEMENT and all valid addresses appear in RM00102
    qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(rsSiHead!customer) + "' AND " & _
        "adrscode='" + Trim(rsSiHead!invaddrcode) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.BOF And rsInvPAdr.EOF Then
        MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!invaddrcode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
    End If
End If


' Get site address from Call-Off Header for first detail line on the order
' if no call-off header exists then use Order address from any order line
' rsSiDet already contains order lines from sidet

' Try coff_header first
Call get_coffHeader(rsSiDet!branch, rsSiDet!coff_no)
If OK Then
   With rsCoffHeader
         
        If Trim(!DelAddrCode) = gconstFROMHEADER Then
            gstrSite1 = llun(!site1)
            gstrSite2 = llun(!site2)
            gstrSite3 = llun(!site3)
            gstrSite4 = llun(!site4)
            gstrSite5 = llun(!site5)
            gstrSitePostCode = llun(!sitepostcode)
        Else
            gstrSite1 = rsCustomer!custname
            ' get the delivery address
            Call get_custAddress(!cust_code, Trim(!DelAddrCode))
            If Not OK Then
                MsgBox "Cannot find address for customer '" + Trim(!cust_code) + "' address code '" + Trim(!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
                Exit Sub
            End If
        End If
   End With
Else
 ' no call-off header so use order header instead
 ' This happens when an invoice has been generated from an order
  
  If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
     ' site1,site2 etc have all been set from order header
     Call getOrderHeader(rsSiDet!Orderno)
     If Not OK Then
        MsgBox "Cannot find order " + Trim(rsSiDet!Orderno), vbOKOnly, "Printing problem"
        Exit Sub
     End If
  Else
     ' get a real Dynamics delivery address into rscustaddr
     Call get_custAddress(Trim(rsSiHead!customer), Trim(rsSiHead!DelAddrCode))
     ' site2,site3 etc are set but site1 is unchanged
     If Not OK Then
        MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
     End If
  End If
End If

' get TM branch address into rsBranch
qsql = "SELECT * FROM dbo_branchNEW WHERE branchcd='01'"
Set rsBranch = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsBranch.BOF And rsBranch.EOF Then
    MsgBox "Cannot find branch record for branch '" + Trim(rsSiHead!branch) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

Call printInvoiceHeader

Printer.FontBold = True
courier (10)
Printer.FontBold = True
courier (10)

'**************************************************************************

product_loop:

CumNetVal = 0

'Create recordset of all comments for this invoice
qsql = "SELECT * FROM dbo_sidetcmt WHERE tminvoiceno='" + Trim(rsSiHead!TMInvoiceNo) + "' " & _
    "ORDER BY seqno,commentno"
Set rsSiCmt = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiCmt.BOF And rsSiCmt.EOF Then
Else
    rsSiCmt.MoveLast
    rsSiCmt.MoveFirst
    
    ' Check for comments needing printing before product lines
    
    If rsSiCmt!seqno = 0 Then
        Do While rsSiCmt!seqno = 0
            commentLine_print
            rsSiCmt.MoveNext
            If rsSiCmt.EOF Then Exit Do 'line created 31/08/99 by MJB
        Loop
    End If
End If
    
' process every product line in sidet

rsSiDet.MoveFirst
Do While Not rsSiDet.EOF
    
    ' productline_print prints Customer ref etc if this has changed
    productLine_print
    CumNetVal = CumNetVal + CCur(rsSiDet!SPLineValGBP)
    
    ' look for comment lines matching the sequence number of this product line
    If Not rsSiCmt.EOF Then
        If rsSiCmt!seqno = rsSiDet!seqno Then
            'There are comments for this line
            If Not rsSiCmt.EOF Then
                Do While rsSiCmt!seqno = rsSiDet!seqno
                    commentLine_print
                    rsSiCmt.MoveNext
                    If rsSiCmt.EOF Then Exit Do
                Loop
            End If
        End If
    End If
    rsSiDet.MoveNext
Loop

'*********************************************************

print_footer:

' Get Customer's payment term ID to calculate due date
' only required if settlement discount applies

If Not IsNull(rsSiHead!DiscPerc) Then
    If rsSiHead!DiscPerc > 0 Then
                
        ' 5/2/2 - paymentdate function created in GenDecs
        
        InvDuedate = paymentdate(rsCustomer!PYMTRMID, rsSiHead!TMInvoiceDate)
       
    End If
End If

courier (12)
Dim toty As Long
toty = Printer.ScaleHeight - 2100
toty = toty + 50
Printer.FontBold = True

Printer.CurrentY = toty + 300

' Tax point date line
Printer.CurrentX = Column1
times (10)
Printer.FontBold = True
Printer.Print "Tax Point Date : ";
Printer.CurrentX = Column1 + 1570
Printer.Print Format(rsSiHead!TMInvoiceDate, "d mmmm yyyy");
Printer.CurrentX = Column5 + 1250
times (10)
Printer.Print "Goods";
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)
Printer.Print AlignRight(Format(rsSiHead!netValue, "##,###,##0.00"), 12);

If CCur(rsSiHead!netValue) <> CumNetVal Then
    MsgBox "Invoice number " + Trim(rsSiHead!TMInvoiceNo) + " has a value error! Do not send until corrected.", vbOKOnly, "Incorrect Invoice"
    PRINTING_PROBLEM = True
End If

Printer.CurrentY = toty + 600
Printer.CurrentX = Column5 + 1250
times (10)
If IsNull(rsSiHead!TxDtlPerc) Then
    Printer.Print "VAT";
Else
    Printer.Print "VAT " + Trim(Str(rsSiHead!TxDtlPerc)) + "%";
End If
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)
Printer.Print AlignRight(Format(rsSiHead!TaxValue, "##,###,##0.00"), 12);
'Printer.Print Format(rsSiHead!taxvalue, "##,###,##0.00")

Printer.CurrentY = toty + 900
Printer.CurrentX = Column5 + 1250
times (10)
Printer.Print "Invoice total";
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)
Printer.Print AlignRight(Format(rsSiHead!GrossValue, "##,###,##0.00"), 12);
'Printer.Print Format(rsSiHead!grossvalue, "##,###,##0.00")

' print due date if there is discount allowed
If Not IsNull(rsSiHead!DiscPerc) Then
    If rsSiHead!DiscPerc > 0 Then
       Printer.CurrentY = toty + 1200
       ' Printer.CurrentX = Column5 - 1100
       Printer.CurrentX = 3650
        times (10)
        Printer.Print "You may deduct Settlement Discount of ";
      '  Printer.CurrentX = Column7 - 500
       ' Printer.CurrentY = Printer.CurrentY - 40
        courier (12)
        'Printer.Print AlignRight(Format((rsSiHead!netvalue - rsSiHead!nondiscvalue) * (rsSiHead!discperc / 100), "#,###,###,##0.00"), 12);
        Printer.Print AlignRight(Format((rsSiHead!netValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "##,##0.00"), 8);
      '  Printer.CurrentY = toty + 1500
      '  cy = Printer.CurrentY
      '  Printer.CurrentX = Column5 + 1000
        times (10)
        Printer.Print "  if paid before : ";
'        Printer.CurrentX = Column7 - 150
       ' Printer.CurrentX = Column7 - 210
       ' Printer.CurrentY = cy
        courier (12)
        Printer.Print InvDuedate
    End If
End If

Printer.FontBold = False

' now for the last few lines with our VAT no etc

' never required for copy invoices
'If is_CopyInvoice Then GoTo finish_it
' not required if preprinted paper being used
If PreprintedPaper Then GoTo finish_it

Call printFooterText(True, False, rsSiHead!customer, False)

finish_it:

'Printer.EndDoc
Screen.MousePointer = 1

End Sub

Public Sub printtmpFooterText(ByVal ShowVATNumber As Boolean, ByVal IsProForma As Boolean, ByVal TempCustomer As String)

Helvetica (8)

Printer.FontBold = False
Printer.CurrentX = Column1 + 50 '0
Printer.CurrentY = Printer.ScaleHeight - 800 ' was 800 23/3/04

If ShowVATNumber Then
Printer.FontBold = True
'Call PrintOurVATCode(Trim(rsSiHead!TXDTLID))
Printer.Print "VAT No: GB 433 7113 75";
Printer.FontBold = False
Call GetCustomerVATNumber(TempCustomer)
    If OK Then
        If Trim(llun(rsVATNumber!Txrgnnum)) <> "" Then
        'If Not IsNull(rsCustomer!Txrgnnum) Then
        'If Len(Trim(rsCustomer!Txrgnnum)) <> 0 Then
        Printer.Print "              Customer VAT No: " & Trim(rsVATNumber!Txrgnnum);
        End If
    End If
Set rsVATNumber = Nothing
End If
Printer.Print

If IsProForma = True Then
    Printer.CurrentX = Column1 + 50
    Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 20-83-91, Account Number 40378917, Payment Reference " & this_invoice;
Else
    Printer.CurrentX = Column1 + 50
    Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Taylor Maxwell House, The Promenade, Clifton, Bristol BS8 3NW";
End If

Printer.CurrentX = 10700 '10400
Printer.Print "E.&O.E."


Printer.CurrentX = Column1 + 50
Printer.Print "Please forward any queries to creditcontrol@taylor.maxwell.co.uk (email) or 0117 9737888 (telephone)";
Printer.CurrentX = 8540 '8240 '7750
Printer.Print "A division of Taylor, Maxwell & Co. Ltd.";

End Sub

Public Sub printFooterText(ByVal ShowVATNumber As Boolean, ByVal IsProForma As Boolean, ByVal TempCustomer As String, ByVal IsFreeForm As Boolean)
On Error GoTo ERR

Helvetica (8)

Printer.FontBold = False
Printer.CurrentX = Column1 + 50 '0
Printer.CurrentY = Printer.ScaleHeight - 800 ' was 800 23/3/04

If ShowVATNumber Then
Printer.FontBold = True
If IsFreeForm Then
    Call PrintOurVATCode(Trim(rsSiHead!VATCode))
Else
    Call PrintOurVATCode(Trim(rsSiHead!TXDTLID))
End If
'Printer.Print "VAT No: GB 433 7113 75";
Printer.FontBold = False
Call GetCustomerVATNumber(TempCustomer)
    If OK Then
        If Trim(llun(rsVATNumber!Txrgnnum)) <> "" Then
        'If Not IsNull(rsCustomer!Txrgnnum) Then
        'If Len(Trim(rsCustomer!Txrgnnum)) <> 0 Then
        Printer.Print "              Customer VAT No: " & Trim(rsVATNumber!Txrgnnum);
        End If
    End If
Set rsVATNumber = Nothing
End If
Printer.Print

If IsProForma = True Then
Printer.CurrentX = Column1 + 50
'Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 30-15-99, Account Number 00321949";
Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 20-83-91, Account Number 40378917, Payment Reference " & this_invoice;
Else

Select Case rsSiHead!spCurncyID

Case "GBP"
If IsProForma = True Then
Printer.CurrentX = Column1 + 50
'Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 30-15-99, Account Number 00321949";
Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 20-83-91, Account Number 40378917, Payment Reference " & this_invoice;
Else
    Printer.CurrentX = Column1 + 50
    Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 20-83-91, Account Number 40378917";
'    Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Taylor Maxwell House, The Promenade, Clifton, Bristol BS8 3NW";
End If

Case "EUR"
If IsProForma = True Then
Printer.CurrentX = Column1 + 50
'Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 30-15-99, Account Number 00321949";
Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 20-83-91, Account Number 62580155, Payment Reference " & this_invoice;
Else
    Printer.CurrentX = Column1 + 50
    Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 20-83-91, Account Number 62580155";
'    Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Taylor Maxwell House, The Promenade, Clifton, Bristol BS8 3NW";
End If
End Select
End If


'If IsProForma = True Then
'Printer.CurrentX = Column1 + 50
''Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 30-15-99, Account Number 00321949";
'Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 20-83-91, Account Number 40378917, Payment Reference " & this_invoice;
'Else
'    Printer.CurrentX = Column1 + 50
'    Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Sort Code 20-83-91, Account Number 40378917";
'    Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Taylor Maxwell House, The Promenade, Clifton, Bristol BS8 3NW";
'End If

Printer.CurrentX = 10700 '10400
Printer.Print "E.&O.E."


Printer.CurrentX = Column1 + 50
Printer.Print "Please forward any queries to creditcontrol@taylor.maxwell.co.uk (email) or 0117 9737888 (telephone)";
Printer.CurrentX = 8540 '8240 '7750
Printer.Print "A division of Taylor, Maxwell & Co. Ltd.";

Exit Sub

ERR:
If ERR.Number = "3265" Then
    Resume Next
End If

End Sub

Private Sub times(i)
Printer.FontName = "Times New Roman"
Printer.FontSize = i
End Sub
Public Sub printInvoiceHeader()
Dim x_logo As Single
Dim x_DeliveryDate As Long
Dim address_indent As Integer
Dim chunk As Integer

chunk = 1280

Select Case Trim(gstrCompanyID)
Case "TMB"
  x_logo = Column5 + 1280
  x_DeliveryDate = Column5 - 200
Case "TMD"
  x_logo = 7200
  x_DeliveryDate = x_logo
End Select

If is_CopyInvoice Then GoTo Print_logo
If PreprintedPaper Then GoTo logo_done
Print_logo:
Call PrintLogoNEW(rsBranch!branchcd, True, True)
'Call PrintLogo(rsBranch!branchcd, True, False, True)
'Call logos.logo1(rsBranch!branchcd, x_logo, -60)
logo_done:

Helvetica (24)
Printer.CurrentY = 100 'Printer.CurrentY + 50
Printer.CurrentX = LeftMargin + 50
Printer.FontBold = True
Printer.Print "INVOICE";
If is_CopyInvoice = True Then
Printer.Print "  (COPY)"
Else
    Printer.Print
End If
Printer.FontBold = False

Call fold_marks

Helvetica (11)

Call envelope_address(rsCustomer!custname)

Printer.FontBold = False

' Site address on left and Date, Invoice No etc on right side
'Helvetica (13)
address_indent = 4000
'Printer.FontBold = True
Printer.CurrentY = address_indent
'Helvetica (11)
'Printer.FontSize = 11
Printer.CurrentX = 1030
Printer.FontBold = True
Printer.Print "Site Address:"
Printer.FontBold = False
Printer.CurrentX = 1030
Printer.Print Trim(gstrSite1)
Printer.CurrentX = 1030
Printer.Print Trim(gstrSite2)
Printer.CurrentX = 1030
Printer.Print Trim(gstrSite3)
Printer.CurrentX = 1030
Printer.Print Trim(gstrSite4)
Printer.CurrentX = 1030
Printer.Print Trim(gstrSite5)
Printer.CurrentX = 1030
Printer.Print Trim(gstrSitePostCode)

Printer.CurrentY = 4218
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Invoice Number:";
Printer.FontBold = False
Printer.CurrentX = 8625
Printer.Print Trim(this_invoice)
Printer.Print
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Delivery Date:";
Printer.FontBold = False
Printer.CurrentX = 8625
Printer.Print GetLongDate(rsSiHead!DeliveryDate)
Printer.Print
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Advice Note:";
Printer.FontBold = False
Printer.CurrentX = 8625
Printer.Print Trim(rsSiHead!AdviceNote)
Printer.Print
If UCase(Trim(rsCustomer!USERDEF1)) = "KEEPMOAT" Or UCase(Trim(rsCustomer!USERDEF1)) = "ELITE" Then
Call getOrderHeader(rsSiDet!Orderno)
    If Not OK Then
    MsgBox "Cannot find order " & Trim(rsSiDet!Orderno), vbOKOnly, "Keepmoat invoice problem"
    Exit Sub
    End If
Call getSupplier(rsSopHeadeR!Supplier)
    If Not OK Then
    MsgBox "Cannot find supplier " & Trim(rsSopHeadeR!Supplier), vbOKOnly, "Keepmoat invoice problem"
    Exit Sub
    End If
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Supplier:";
Printer.FontBold = False
Printer.CurrentX = 8625
Printer.Print Trim(rsSupplier!VENDNAME)
Printer.Print
End If
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Batch Number:";
Printer.FontBold = False
Printer.CurrentX = 8625
Printer.Print Trim(rsSiHead!spbatchno)
Printer.Print

'Printer.CurrentX = 1030
'Printer.Print gstrSite1;
'Printer.CurrentX = x_logo - 1500
'Helvetica (10)
'Printer.FontBold = True
'ddesc = "Delivery Date : "
'Printer.Print ddesc;
'Printer.CurrentX = x_logo
'Printer.CurrentY = Printer.CurrentY - 40
'Helvetica (13)
'Printer.Print Format(rsSiHead!DeliveryDate, "d mmmm yyyy");
'Helvetica (11)
'Printer.Print

'Printer.CurrentX = 1030
'Printer.CurrentY = Printer.CurrentY + 40
'Printer.Print Trim(gstrSite2);
'Printer.Print

'Printer.CurrentX = 1030
'Printer.Print Trim(gstrSite3);
'Printer.CurrentX = x_logo - 1500
'Helvetica (10)
'Printer.Print "Invoice No :  ";
'Printer.CurrentX = x_logo
'Printer.CurrentY = Printer.CurrentY - 40
'Helvetica (13)
'Printer.Print this_invoice;
'Helvetica (11)
'Printer.Print

'Printer.CurrentX = 1030
'Printer.CurrentY = Printer.CurrentY + 40
'Printer.Print Trim(gstrSite4)

'Printer.CurrentX = 1030
'Printer.Print Trim(gstrSite5);

' Advice note number for TMB or Delivery Note for TMD

'Printer.CurrentX = x_logo - 1500
'Helvetica (10)
'If Trim(gstrCompanyID) = "TMD" Then
'  Printer.Print "Delivery Note :  ";
'Else
'  Printer.Print "Advice Note :  ";
'End If
'Printer.CurrentX = x_logo
'Printer.CurrentY = Printer.CurrentY - 40
'Helvetica (13)
'Printer.Print rsSiHead!AdviceNote;
'Helvetica (11)
'Printer.Print


'Printer.CurrentX = 1030
'Printer.CurrentY = Printer.CurrentY + 40
'Printer.Print Trim(gstrSitePostCode);
'Printer.CurrentX = x_logo - 1500

' 15/12/2004 - Supplier now printed for certain group accounts
'Select Case Trim(rsCustomer!USERDEF1)
'Case "KEEPMOAT", "ELITE"
'
'    Call getOrderHeader(rsSiDet!OrderNo)
'    If Not OK Then
'        MsgBox "Cannot find order " & Trim(rsSiDet!OrderNo), vbOKOnly, "Keepmoat invoice problem"
'        Exit Sub
'    End If
'    Call getSupplier(rsSopHeadeR!Supplier)
'    If Not OK Then
'        MsgBox "Cannot find supplier " & Trim(rsSopHeadeR!Supplier), vbOKOnly, "Keepmoat invoice problem"
'        Exit Sub
'    End If
'    Helvetica (10)
'    Printer.Print "Supplier :  ";
'    Printer.CurrentX = x_logo
'    Printer.CurrentY = Printer.CurrentY - 40
'    Helvetica (13)
'    Printer.Print rsSupplier!VENDNAME;
'
'Case Else
'End Select

'Helvetica (11)
'Printer.Print

'Printer.CurrentX = x_logo - 1500
'Printer.CurrentY = Printer.CurrentY + 40
'Helvetica (10)
'Printer.Print "Batch No :  ";
'Printer.CurrentX = x_logo
'Printer.CurrentY = Printer.CurrentY - 40
'Helvetica (13)
'Printer.Print Trim(rsSiHead!spbatchno);
'Helvetica (11)
'Printer.Print

'Printer.FontBold = False


' Column Headings
'Printer.CurrentX = 0
Printer.CurrentY = 6200
stor_currenty = Printer.CurrentY

If Not printHeadings Then GoTo headings_end

Helvetica (10)

Printer.FontBold = True
Printer.CurrentY = 6400 '6250
Printer.CurrentX = Column1 + 50
Printer.Print "Quantity";
Printer.CurrentX = Column2 + 50 'Column3 + 600
Printer.Print "Size / Specification";
Printer.CurrentX = Column6 + 100 'x_logo
If IsNull(rsSiHead!spCurncyID) Or rsSiHead!spCurncyID = gconstGBP Then
    Printer.Print "Price(£) / Per";
Else
    Printer.Print "Price(" & getCurrencySymbol(rsSiHead!spCurncyID) & ") / Per";
End If
Printer.CurrentX = Column7 + 300
If IsNull(rsSiHead!spCurncyID) Or rsSiHead!spCurncyID = gconstGBP Then
    Printer.Print "Amount (£)"
Else
    Printer.Print "Amount (" & getCurrencySymbol(rsSiHead!spCurncyID) & ")"
End If
Printer.FontBold = False

headings_end:

End Sub

Private Sub printOrderLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
Dim stor_font As String
Dim stor_fontsize As Integer
Dim stor_fontbold As Boolean

' pagebottombuffer must be set already by calling program
stor_font = Printer.Font
stor_fontsize = Printer.FontSize
stor_fontbold = Printer.FontBold

If Printer.CurrentY > Printer.ScaleHeight - pageBottomBuffer Then

' if printheader true then we are still printing lines and need
' to draw vertical lines on the completed page
 If printHeadings Then
 End If
 Printer.FontSize = 14
 'times (14)
 Printer.CurrentX = 3600
 Printer.FontBold = True
 Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
 Printer.Print "CONTINUED ON NEXT PAGE"
 Printer.NewPage
 
 Call printInvoiceHeader
 Printer.Print
 Printer.CurrentX = 4700
 Printer.FontSize = 14
 'times (14)
 Printer.FontBold = True
 Printer.Print "CONTINUED"
 Printer.FontBold = False
 Printer.Print
 'Printer.Font = stor_font
 Printer.FontSize = stor_fontsize
 Printer.FontBold = stor_fontbold
End If

' print the line
Printer.CurrentX = startcolumn
If LF Then
 Printer.Print PrintText
Else
 Printer.Print PrintText;
End If

End Sub

Private Sub commentLine_print()

Printer.FontBold = False

cmt = IIf(IsNull(rsSiCmt!commenttext), " ", rsSiCmt!commenttext)

Call printOrderLine(RTrim(cmt), Column2 + 50, True)
'Call printOrderLine(RTrim(cmt), Column2, True)

End Sub
Private Sub productLine_print()

Dim TempBON As String
Dim TempPlot As String

Call printOrderLine(" ", Column2, True)
'Printer.FontBold = True
Printer.CurrentX = Column2
tmp = Printer.CurrentY

' get call-off header again for possible change of customer call-off number


gstrCoffNumberForPrinting = gconstEmptyString
' coff_no is 0 for till sales
If rsSiDet!coff_no <> 0 Then
    Call get_coffHeader(rsSiDet!branch, rsSiDet!coff_no)
    If OK Then
        ' set gstrCoffNumberForPrinting
        gstrCoffNumberForPrinting = rsCoffHeader!coff_no
        If Not IsNull(rsCoffHeader!custcoff_no) Then
            If Trim(rsCoffHeader!custcoff_no) <> gconstEmptyString Then
                gstrCoffNumberForPrinting = rsCoffHeader!custcoff_no
            End If
        End If
    Else
    ' no call-off header so leave blank
    ' This happens when an invoice has been generated from an order rather than a call-off
    End If
End If

' Customer Ref, Our order no & Call Off
If is_CopyInvoice Then
TempBON = GetBONFromOrder("HEAD", rsSiDet!Orderno, rsSiDet!Line)
Else
    TempBON = Trim(rsSiDet!BuyersOrder)
End If

' invrefstring holds our order, buyers order and call-off combinations that have already been printed
If (InStr(1, InvRefString, TempBON) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!Orderno)) = 0) Or (InStr(1, InvRefString, Trim(gstrCoffNumberForPrinting)) = 0) Then

If Printer.CurrentY > Printer.ScaleHeight - pageBottomBuffer Then
Printer.CurrentX = 3600
Printer.FontSize = 14
Printer.FontBold = True
Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
Printer.Print "CONTINUED ON NEXT PAGE"
Printer.FontSize = 10
Printer.NewPage
Call printInvoiceHeader
Printer.Print
Printer.CurrentX = 4700
Printer.FontSize = 14
Printer.FontBold = True
Printer.Print "CONTINUED"
Printer.FontBold = False
Printer.FontSize = 10
Printer.Print
End If

Printer.CurrentX = Column2 + 50 'Column2
Printer.FontBold = True
Printer.Print "Customer Ref: ";
Printer.FontBold = False
Printer.Print TempBON;
'Printer.Print Trim(rsSiDet!BuyersOrder);
    If Trim(gstrCoffNumberForPrinting) <> gconstEmptyString Then
        If Trim(gstrCoffNumberForPrinting) <> Format(rsCoffHeader!coff_no, "0") Then
        'Customer call-off number being printed
        Printer.FontBold = True
        Printer.Print ", Call-Off No: ";
        Printer.FontBold = False
        Printer.Print Trim(gstrCoffNumberForPrinting);
        End If
    End If
Printer.Print

Dim TempRefLine1
Dim TempRefLine2

'debug.print Printer.FontSize

If Printer.CurrentY > Printer.ScaleHeight - pageBottomBuffer Then
Printer.CurrentX = 3600
Printer.FontSize = 14
Printer.FontBold = True
Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
Printer.Print "CONTINUED ON NEXT PAGE"
Printer.FontSize = 10
Printer.NewPage
Call printInvoiceHeader
Printer.Print
Printer.CurrentX = 4700
Printer.FontSize = 14
Printer.FontBold = True
Printer.Print "CONTINUED"
Printer.FontBold = False
Printer.FontSize = 10
Printer.Print
End If

Printer.CurrentX = Column2 + 50 'Column2
Printer.FontBold = True
Printer.Print "Our Order No: ";
Printer.FontBold = False
Printer.Print Trim(rsSiDet!Orderno);
    If Trim(gstrCompanyID) = "TMD" Then
    'Dont print Call-Off for Michael Douglas
    Else
        If Trim(gstrCoffNumberForPrinting) <> gconstEmptyString Then
            If Trim(gstrCoffNumberForPrinting) = Format(rsCoffHeader!coff_no, "0") Then
            'Our call-off number being printed
            Printer.FontBold = True
            Printer.Print ", Call-Off No: ";
            Printer.FontBold = False
            Printer.Print Trim(gstrCoffNumberForPrinting);
            End If
        End If
    End If
Printer.Print
    
Printer.CurrentX = Column2 + 50 'Column2
'Store the new string
InvRefString = InvRefString & TempBON & Trim(rsSiDet!Orderno) & Trim(gstrCoffNumberForPrinting)
'InvRefString = InvRefString & Trim(rsSiDet!BuyersOrder) & Trim(rsSiDet!OrderNo) & Trim(gstrCoffNumberForPrinting)
Printer.Print
     
End If

'If rsSiDet.AbsolutePosition = 0 Then
'Call PrintOrderLineComment(gstrBranchNumber, rsSiDet!Orderno, 10, 0, dbOpenSnapshot, "C", "", 10, False)
'Call PrintOrderLineComment(gstrBranchNumber, rsSiDet!Orderno, rsSiDet!Line, rsSiDet!Line - 10, dbOpenSnapshot, "C", "", 10, True)
'Else
'    Call PrintOrderLineComment(gstrBranchNumber, rsSiDet!Orderno, rsSiDet!Line, rsSiDet!Line - 10, dbOpenSnapshot, "C", "", 10, False)
'End If

Call printOrderLine(suppressdecimals(rsSiDet!qty), Column1 + 50, False)
'Call printOrderLine(suppressdecimals(rsSiDet!qty), Column1, False)

Select Case rsSiHead!spCurncyID
Case "GBP"
    If rsSiDet!SPGBP = 0 Then
    Call printOrderLine(Format(rsSiDet!SPGBP, "########0.00"), Column6 + 100, False)
    'Call printOrderLine(Format(rsSiDet!SPGBP, "########0.00"), Column6 + 300, False)
    Else
        If Val(Format(rsSiDet!SPGBP, "########0.00")) = Val(Format(rsSiDet!SPGBP, "########0.000")) Then
        '2 decimal places are enough
        Call printOrderLine(Format(rsSiDet!SPGBP, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
        'Call printOrderLine(Format(rsSiDet!SPGBP, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 300, False)
        Else
            '3 decimal places required
            Call printOrderLine(Format(rsSiDet!SPGBP, "########0.000") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
            'Call printOrderLine(Format(rsSiDet!SPGBP, "########0.000") + "/" + Trim(rsSiDet!Per), Column6 + 300, False)
        End If
    End If
    Call printOrderLine(Format(rsSiDet!SPLineValGBP, "##,###,##0.00"), Column7 + 300, False)
    'Call printOrderLine(" ", Column7, False)
    'Printer.Print AlignRight(Format(rsSiDet!SPLineValGBP, "##,###,##0.00"), 9);
Case "EUR"
    If rsSiDet!SPEUR = 0 Then
    Call printOrderLine(Format(rsSiDet!SPEUR, "########0.00"), Column6 + 100, False)
    'Call printOrderLine(Format(rsSiDet!SPGBP, "########0.00"), Column6 + 300, False)
    Else
        If Val(Format(rsSiDet!SPEUR, "########0.00")) = Val(Format(rsSiDet!SPEUR, "########0.000")) Then
        '2 decimal places are enough
        Call printOrderLine(Format(rsSiDet!SPEUR, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
        'Call printOrderLine(Format(rsSiDet!SPGBP, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 300, False)
        Else
            '3 decimal places required
            Call printOrderLine(Format(rsSiDet!SPEUR, "########0.000") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
            'Call printOrderLine(Format(rsSiDet!SPGBP, "########0.000") + "/" + Trim(rsSiDet!Per), Column6 + 300, False)
        End If
    End If
    Call printOrderLine(Format(rsSiDet!SPLineValEUR, "##,###,##0.00"), Column7 + 300, False)
    'Call printOrderLine(" ", Column7, False)
    'Printer.Print AlignRight(Format(rsSiDet!SPLineValGBP, "##,###,##0.00"), 9);
End Select

desc = Trim(rsSiDet!Desc1) 'Trim(UCase(rsSiDet!Desc1))
Call printOrderLine(RTrim(desc), Column2 + 50, True)
'Call printOrderLine(RTrim(desc), Column2, True)
If Not IsNull(rsSiDet!Desc2) Then
If Len(Trim(rsSiDet!Desc2)) > 0 Then Call printOrderLine(RTrim(rsSiDet!Desc2), Column2 + 50, True)
'If Len(Trim(rsSiDet!Desc2)) > 0 Then Call printOrderLine(RTrim(rsSiDet!Desc2), Column2, True)
End If

If Not IsNull(rsSiDet!Desc3) Then
If Len(Trim(rsSiDet!Desc3)) > 0 Then Call printOrderLine(RTrim(rsSiDet!Desc3), Column2 + 50, True)
'If Len(Trim(rsSiDet!Desc3)) > 0 Then Call printOrderLine(RTrim(rsSiDet!Desc3), Column2, True)
End If

'Plot numbers now fetched from the order header (08/08/2014 - SEJ)
TempPlot = ""
TempPlot = GetPlotFromOrder(rsSiDet!Orderno, rsSiDet!Line)
'New plot numbers added on 06/01/2011 by SEJ
If Trim(TempPlot) <> "" Then
Call printOrderLine("Plot(s): " & RTrim(TempPlot), Column2 + 50, True)
'If Len(Trim(rsSiDet!Plot)) > 0 Then Call printOrderLine("Plot(s): " & RTrim(rsSiDet!Plot), Column2, True)
End If

'New line specific BON added on 14/10/2013 by SEJ
If is_CopyInvoice Then
TempBON = Trim(GetBONFromOrder("LINE", rsSiDet!Orderno, rsSiDet!Line))
Else
    TempBON = Trim(llun(rsSiDet!BuyersOrderLine))
End If
If TempBON <> "" Then
Call printOrderLine("Your order number: " & TempBON, Column2 + 50, True)
End If
'If Trim(llun(rsSiDet!BuyersOrderLine)) <> "" Then
'Call printOrderLine("Your order number: " & Trim(rsSiDet!BuyersOrderLine), Column2 + 50, True)
'End If

'Printer.FontBold = False
'Call printOrderLine(" ", column2, True)

End Sub



Sub printInternalLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
Dim stor_font As String
Dim stor_fontsize As Integer
Dim stor_fontbold As Boolean


' print the line
Printer.CurrentX = startcolumn
If LF Then
 Printer.Print PrintText
Else
 Printer.Print PrintText;
End If

End Sub

'Sub split_text(temp As String, maxchars As Integer, startcolumn As Integer)
'' this routine splits long strings over lines without hyphenation
'Dim ii As Integer ' a counter that wont screw up anything else
'Dim jj As Integer ' ditto
'
'
'Dim s As Integer ' characters Still to be printed
'Dim p As Integer ' current Posn in the string
's = Len(temp)
'p = 1
'
'printText = gconstEmptyString
'line_loop:
' If s > maxchars Then
'
' ' WHOLE LINE TO PRINT UNLESS WE FIND A CRLF IN IT
'
'   If Mid(temp, p + maxchars, 1) = gconstOneSpace Then
'     ' OK to print maxchars unless we find a CR on the way
'     For jj = 1 To maxchars
'       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
'         ' have found a CR so print line
'         Call printInternalLine(printText, startcolumn, True)
'         printText = gconstEmptyString
'         ' next character will be an LF so ignore
'         s = s - jj - 1
'         p = p + jj + 1
'         GoTo line_loop
'       Else
'         printText = printText & Mid(temp, p + jj - 1, 1)
'       End If
'     Next jj
'     Call printInternalLine(printText, startcolumn, True)
'     printText = gconstEmptyString
'     s = s - maxchars - 1
'     p = p + maxchars + 1
'     GoTo line_loop
'   End If
'   ' (maxchars)th character is in the middle of a word
'   ' so we back-peddle to a space
'   ii = 0
'step_back:
'   ii = ii + 1
'   If ii = maxchars Then
'     ' we have back peddled maxchars and not found a space
'     MsgBox "Houston we got a problem"
'     Printer.EndDoc
'     Exit Sub
'   End If
'   If Mid(temp, p + maxchars - ii, 1) = gconstOneSpace Then
'     ' character p+maxchars-1 is a space so print up to it
'     ' unless we find a CRLF on the way
'     For jj = 1 To maxchars - ii
'       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
'         ' have found a CR so print line
'         Call printInternalLine(printText, startcolumn, True)
'         printText = gconstEmptyString
'         ' next character will be an LF so ignore
'         s = s - jj - 1
'         p = p + jj + 1
'         GoTo line_loop
'       Else
'         printText = printText & Mid(temp, p + jj - 1, 1)
'       End If
'     Next jj
'     Call printInternalLine(printText, startcolumn, True)
'     printText = gconstEmptyString
'     s = s - maxchars + ii - 1
'     p = p + maxchars - ii + 1
'     GoTo line_loop
'
'   Else
'     GoTo step_back
'   End If
' Else
'
' ' NOT A WHOLE LINE REMAINING, SO PRINT IT
'
'     ' OK to print maxchars unless we find a CR on the way
'     For jj = 1 To s
'       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
'         ' have found a CR so print line
'         Call printInternalLine(printText, startcolumn, True)
'         printText = gconstEmptyString
'         ' next character will be an LF so ignore
'         s = s - jj - 1
'         p = p + jj + 1
'         GoTo line_loop
'       Else
'         printText = printText & Mid(temp, p + jj - 1, 1)
'       End If
'     Next jj
'     Call printInternalLine(printText, startcolumn, True)
'     printText = gconstEmptyString
'     Exit Sub
' End If
'End Sub

Public Sub PrintSummInv()
Dim CustomerRef As String, TMOrderno As String, TMCoffno As Long, TMDelDate As Date
Dim TMAdvice As String, TMInvoice As String
'Dim TotalNet As Currency, TotalVAT As Currency, TotalGross As Currency

total_SN = 0

' this routine will print one summary invoice
' the site code is in global variable strSitecode

' all the sidet detail lines are in rssumminv
' sequenced by orderno, invoice, advice

' initialise invoice
Printer.Orientation = vbPRORPortrait
printHeadings = True
pageBottomBuffer = 1900
SIPageNo = 1
Column1 = 45
Column2 = 1100
Column3 = 2200
Column4 = 2850
Column5 = 7000
Column6 = 8110
Column7 = 9870
CustomerRef = ""
TMOrderno = ""
TMAdvice = ""
TMInvoice = ""
TMCoffno = 0
TMDelDate = #1/1/1900#

Screen.MousePointer = 11

' print the invoice header

PrintSummInvHeader

Do While Not rsSummInv.EOF
    
    ' print the customer reference line if it is new or has changed
    
    If CustomerRef = "" Then
        CustomerRef = rsSummInv!BuyersOrder
        PrintSummInvCustRefLine CustomerRef
    Else
        If CustomerRef <> rsSummInv!BuyersOrder Then
            CustomerRef = rsSummInv!BuyersOrder
            PrintSummInvCustRefLine CustomerRef
        End If
    End If

    ' print our order number line if it is new or has changed
    
    If TMOrderno = "" Then
        TMOrderno = Trim(rsSummInv!Orderno)
        printSummInvOrdRefLine TMOrderno
    Else
        If TMOrderno <> Trim(rsSummInv!Orderno) Then
            TMOrderno = Trim(rsSummInv!Orderno)
            printSummInvOrdRefLine TMOrderno
        End If
    End If
    
    ' print Advice Note line if it is new or has changed
    
    If TMInvoice = "" Then
        TMInvoice = Trim(rsSummInv!TMInvoiceNo)
        TMCoffno = rsSummInv!coff_no
        TMDelDate = Format(rsSummInv!dd, gconstDDMMYYYY)
        TMAdvice = Trim(rsSummInv!AdviceNote)
        PrintSummInvTMRefLine TMInvoice, TMCoffno, TMAdvice, TMDelDate
    Else
        'no need to get invoice details for this invoice as we already have them!
        If TMInvoice <> Trim(rsSummInv!TMInvoiceNo) Or TMAdvice <> Trim(rsSummInv!AdviceNote) Or TMDelDate <> rsSummInv!dd Then
            TMInvoice = Trim(rsSummInv!TMInvoiceNo)
            TMCoffno = rsSummInv!coff_no
            TMDelDate = Format(rsSummInv!dd, gconstDDMMYYYY)
            TMAdvice = Trim(rsSummInv!AdviceNote)
            PrintSummInvTMRefLine TMInvoice, TMCoffno, TMAdvice, TMDelDate
        End If
    End If
    
    Printer.FontBold = False
    
    ' print the detail line with price
    PrintSummProductLine
    
    ' add net value into invoice total
    total_SN = total_SN + rsSummInv!SPLineValGBP
    
    rsSummInv.MoveNext
Loop

' print invoice total and calculate VAT
total_ST = Format(total_SN * 0.2, "0.00")
'total_ST = Format(total_SN * 0.175, "0.00")
total_SG = total_SN + total_ST

PrintSummFooter total_SN, total_ST, total_SG, Printer.CurrentY

Printer.EndDoc
Screen.MousePointer = 0
End Sub



Public Sub PrintSummInvHeader()
Dim address_indent As Integer
Dim chunk As Integer, CM As String
chunk = 1280

If Not PreprintedPaper Then Call logos.logo1(rsBranch!branchcd, Column5 + chunk, -60)


' SUMMARY INVOICE TITLE
times (20)
Printer.FontBold = True
Printer.Print " "
Printer.CurrentX = Column5 - 800
'Printer.CurrentY = 2900
Printer.Print "SUMMARY INVOICE"
Printer.FontBold = False

Printer.CurrentX = Column5 - 800
Printer.CurrentY = Printer.CurrentY + 200
times (11)
Printer.FontBold = True
ddesc = "Invoice no : "
Printer.Print ddesc;
Printer.CurrentX = Column5 + chunk - 600
Printer.CurrentY = Printer.CurrentY - 35
times (14)
Printer.Print strSitecode & "/";

Select Case Val(SPInvSumm.txtMonth)
Case Is = 1
    CM = "Jan"
Case Is = 2
    CM = "Feb"
Case Is = 3
    CM = "Mar"
Case Is = 4
    CM = "Apr"
Case Is = 5
    CM = "May"
Case Is = 6
    CM = "Jun"
Case Is = 7
    CM = "Jul"
Case Is = 8
    CM = "Aug"
Case Is = 9
    CM = "Sep"
Case Is = 10
    CM = "Oct"
Case Is = 11
    CM = "Nov"
Case Is = 12
    CM = "Dec"
Case Else
    CM = ""
End Select

Printer.Print CM & Trim(Str(SPInvSumm.txtYear))
Printer.Print
Printer.CurrentX = Column5 - 800
times (11)
Printer.FontBold = True
ddesc = "Page: "
Printer.Print ddesc;
Printer.CurrentX = Column5 + chunk - 600
Printer.CurrentY = Printer.CurrentY - 35
Printer.Print Trim(Str(SIPageNo))
Printer.Print

Call fold_marks

' INVOICE name & address to fit envelope
times (11)
Printer.Print " "
address_indent = 1030
Printer.CurrentY = 1700
Printer.FontBold = True
Printer.Print " "
Printer.CurrentX = address_indent
Printer.Print Trim(UCase(rsCustomer!custname))
With rsInvPAdr
Printer.CurrentX = address_indent
Printer.Print Trim(!CNTCPRSN)
Printer.CurrentX = address_indent
Printer.Print Trim(!ADDRESS1)
Printer.CurrentX = address_indent
Printer.Print Trim(!ADDRESS2)
Printer.CurrentX = address_indent
Printer.Print Trim(!City)
Printer.CurrentX = address_indent
Printer.Print Trim(!Zip)
End With

Printer.FontBold = False

' Site address on left and Date, Invoice No etc on right side
address_indent = 4000
Printer.FontBold = True
Printer.CurrentY = address_indent
times (11)
Printer.FontSize = 11
Printer.CurrentX = 1030
'Printer.Print "Site Address:"

'address_indent = address_indent + 350
'Printer.CurrentY = address_indent
'Printer.Print Tab(12); "Various";


' Column Headings
Printer.CurrentX = 0
Printer.CurrentY = 6200
stor_currenty = Printer.CurrentY

Printer.FontBold = True
Printer.CurrentY = 6250
times (10)
Printer.CurrentX = Column1 + 50
Printer.Print "";
Printer.CurrentX = Column1 + 50
Printer.CurrentY = 6400
Printer.Print "Quantity";
Printer.CurrentY = 5250
Printer.CurrentX = Column2 + 50
Printer.Print "";
Printer.CurrentX = Column2 + 50
Printer.CurrentY = 6400
Printer.Print "";

Printer.CurrentX = Column3 + 600
Printer.CurrentY = 6400
Printer.Print "Size/Specification"

Printer.CurrentX = Column5 + chunk
Printer.CurrentY = 6400
Printer.Print "£ Price / Per";

Printer.CurrentY = 6400
Printer.CurrentX = Column7 + 300
Printer.Print "Amount"

Printer.CurrentY = 6400
Printer.CurrentX = Column5 + 100
Printer.Print ""

Printer.CurrentX = 0
Printer.CurrentY = Printer.CurrentY + 100
stor_currenty = Printer.CurrentY
Printer.CurrentY = Printer.CurrentY + 100
Printer.FontBold = False

headings_end:

End Sub

Public Sub PrintSummInvCustRefLine(CustomerRef As String)

courier (12)
If Printer.CurrentY > 7000 Then
    Call PrintSummLine(" ", Column1, True)
    Call PrintSummLine(" ", Column1, True)
End If
Printer.FontBold = True
Printer.CurrentX = Column1
tmp = Printer.CurrentY

' Customer Ref, Our order no & Call Off
Printer.CurrentX = Column1
Call PrintSummLine("Customer ref: " + Trim(CustomerRef), Column1, True)

LastSLType = "C"

End Sub
Public Sub printSummInvOrdRefLine(TMOrderno As String)

courier (11)
If LastSLType <> "C" Then
    Call PrintSummLine(" ", Column1, True)
End If

Printer.FontBold = True
Printer.CurrentX = Column1
tmp = Printer.CurrentY

' Our order no
Printer.CurrentX = Column1
Call PrintSummLine("Our Order No: " + Trim(TMOrderno), Column1, True)

LastSLType = "O"

End Sub

Public Sub PrintSummInvTMRefLine(TMInvoice As String, TMCoffno As Long, TMAdvice As String, TMDelDate As Date)

Dim RefStr As String

'courier (10)
courier (9)
Printer.FontBold = True
Call PrintSummLine(" ", Column1, True)
Printer.FontBold = True
Printer.CurrentX = Column1
tmp = Printer.CurrentY

' Customer Ref, Our order no & Call Off
Printer.CurrentX = Column1
Printer.FontBold = True
'RefStr = "Invoice no: " + Trim(TMInvoice)
'RefStr = RefStr + "  Advice Note:" + Trim(TMAdvice)
'RefStr = RefStr + "  Call off: " + Trim(Str(TMCoffno))
'RefStr = RefStr + "  Delivery Date: " + Trim(Format(TMDelDate, gconstddmmyyyy))
RefStr = RefStr + "Advice Note:" + Trim(TMAdvice)
RefStr = RefStr + "  Call off: " + Trim(Str(TMCoffno)) + "/" + Trim(TMInvoice)
RefStr = RefStr + "  Delivery Date: " + Trim(Format(TMDelDate, gconstDDMMYYYY))

Printer.FontBold = True
Call PrintSummLine(RefStr, Column1 + 50, True)
Printer.FontBold = False
LastSLType = "X"

End Sub

Public Sub PrintSummProductLine()

courier (10)
Call PrintSummLine(" ", Column1, False)
Printer.FontBold = False
Printer.CurrentX = Column1
tmp = Printer.CurrentY

Call PrintSummLine(suppressdecimals(rsSummInv!qty), Column1 + 50, False)
Call PrintSummLine(Format(rsSummInv!SPGBP, "########0.00") + "/" + Trim(rsSummInv!Per), Column6 + 300, False)
Call PrintSummLine(" ", Column7, False)
Printer.Print AlignRight(Format(rsSummInv!SPLineValGBP, "##,###,##0.00"), 9);

desc = Trim(UCase(rsSummInv!Desc1))
Call PrintSummLine(RTrim(desc), Column2 + 25, True)
If Not IsNull(rsSummInv!Desc2) Then
    Call PrintSummLine(RTrim(rsSummInv!Desc2), Column2 + 25, True)
End If
If Not IsNull(rsSummInv!Desc3) Then
    Call PrintSummLine(RTrim(rsSummInv!Desc3), Column2 + 25, True)
End If
'New plot numbers added on 06/01/2011 by SEJ
If Not IsNull(rsSummInv!Plot) Then
    Call PrintSummLine("Plot(s): " & RTrim(rsSummInv!Plot), Column2 + 25, True)
End If

LastSLType = "P"

End Sub

'Public Sub PrintSummFooter()
Public Sub PrintSummFooter(SN As Currency, ST As Currency, SG As Currency, LastYCoord As Long)

Dim toty As Long
Dim toty_difference As Long

If LastYCoord < Printer.ScaleHeight - 2100 Then
    toty = Printer.ScaleHeight - 2100
Else
    toty = LastYCoord + 100
End If

Printer.FontBold = True

Printer.CurrentY = toty + 300
Printer.CurrentX = Column5 + 1250
times (10)
Printer.Print "Goods";
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)

Printer.Print AlignRight(Format(SN, "##,###,##0.00"), 12);

Printer.CurrentY = toty + 600
Printer.CurrentX = Column5 + 1250
times (10)
Printer.Print "VAT 20%";
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)

Printer.Print AlignRight(Format(ST, "##,###,##0.00"), 12);

Printer.CurrentY = toty + 900
Printer.CurrentX = Column5 + 1250
times (10)
Printer.Print "Invoice total";
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)

Printer.Print AlignRight(Format(SG, "##,###,##0.00"), 12);

If toty = (Printer.ScaleHeight - 2100) Then
    Printer.CurrentY = toty + 1350
Else
    Printer.CurrentY = Printer.ScaleHeight - 2100 + 1350
End If
' now for the last few lines with our VAT no etc

' never required for copy invoices
If is_CopyInvoice Then GoTo finish_it
' not required if preprinted paper being used
If PreprintedPaper Then GoTo finish_it
 Printer.CurrentX = 0
 Printer.CurrentY = toty + 1200
 Printer.FontBold = False
 times (10)
 Printer.Print "VAT No : 433-7113-75"
 Printer.Print "A division of Taylor, Maxwell & Co. Ltd"
 Printer.Print "Please make your payment to Taylor, Maxwell & Co. Ltd, Taylor Maxwell House, The Promenade, Clifton, Bristol BS8 3NW    E.&O.E."

finish_it:
'Printer.CurrentX = 3850
'times (11)
'Printer.Print "THIS IS NOT A VAT INVOICE"
End Sub

Private Sub PrintSummLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
Dim stor_font As String
Dim stor_fontsize As Integer
Dim stor_fontbold As Boolean
Dim toty As Long

toty = Printer.ScaleHeight - 2100

' pagebottombuffer must be set already by calling program
stor_font = Printer.Font
stor_fontsize = Printer.FontSize
stor_fontbold = Printer.FontBold

If Printer.CurrentY > Printer.ScaleHeight - pageBottomBuffer Then

' if printheader true then we are still printing lines and need
' to draw vertical lines on the completed page
 If printHeadings Then
 End If
 times (14)
 Printer.CurrentX = 3600
 Printer.FontBold = True
 Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
 Printer.Print "CONTINUED ON NEXT PAGE"
 SIPageNo = SIPageNo + 1
 Printer.CurrentY = toty + 1350
 Printer.CurrentX = 3850
 times (11)
 
 ' BINV/431 12/5/2001 next line commented
  'Printer.Print "THIS IS NOT A VAT INVOICE"
 
 Printer.NewPage
 
 Call PrintSummInvHeader
 Printer.Print
 Printer.CurrentX = 4700
 times (14)
 Printer.FontBold = True
 Printer.Print "CONTINUED"
 Printer.FontBold = False
 Printer.Print
 Printer.Font = stor_font
 Printer.FontSize = stor_fontsize
 Printer.FontBold = stor_fontbold
End If

' print the line
Printer.CurrentX = startcolumn
If LF Then
 Printer.Print PrintText
Else
 Printer.Print PrintText;
End If

End Sub

Public Sub DummyInvoice(Invoice As String, reason As String)
'Printer.CurrentY = Printer.Height / 2 - 500
Printer.CurrentY = 1000

times 24
Printer.Print Trim(rsCustomer!custname) & "    " & rsSiHead!TMInvoiceDate
Printer.CurrentY = Printer.CurrentY + 200

Printer.Print "Invoice " & Invoice & " has NOT been printed."
Printer.CurrentY = Printer.CurrentY + 200
Printer.Print "The invoice details will be included in  "
Printer.CurrentY = Printer.CurrentY + 200
Select Case UCase(Trim(reason))
Case "SUMMARY"
    Printer.Print "the Summary Invoice for "
    Printer.CurrentY = Printer.CurrentY + 200
    Printer.Print Format(rsSiHead!TMInvoiceDate, "mmmm yyyy") & "."
Case "EDI"
    Printer.Print "an EDI invoice"
Case Else
End Select

'Printer.EndDoc
End Sub

Public Sub PrintOrderLineComment(ByVal branch As String, ByVal Orderno As String, Line As Variant, FromLine As Variant, RSType As String, WhichComment As String, stor_font As String, stor_fontsize As Integer, stor_fontbold As Boolean)

Dim rsOrdComment As Recordset
Dim ItNeedsAnNewLine As Boolean

ItNeedsAnNewLine = False

SQL$ = "SELECT description1 FROM dbo_sop_lines"
SQL$ = SQL$ & " WHERE BRANCH = '" & branch & "'"
SQL$ = SQL$ & " AND ORDERNO = '" & Trim(Orderno) & "'"
If Line <> 0 Then SQL$ = SQL$ & " AND LINE < " & Line
If Line <> 0 Then SQL$ = SQL$ & " AND LINE >= " & FromLine
    Select Case WhichComment
        Case "C"
            SQL$ = SQL$ & " AND mid(newcommenttype, 7, 1) <> '0'"
        Case "H"
            SQL$ = SQL$ & " AND (commenttype = 'A'"
            SQL$ = SQL$ & " OR commenttype = 'B'"
            SQL$ = SQL$ & " OR commenttype = 'H')"
        Case "S"
            SQL$ = SQL$ & " AND (commenttype = 'A'"
            SQL$ = SQL$ & " OR commenttype = 'B'"
            SQL$ = SQL$ & " OR commenttype = 'S')"
    End Select
SQL$ = SQL$ & " ORDER BY line, comment_no"
Set rsOrdComment = dbCM.OpenRecordset(SQL$, RSType, dbSeeChanges, dbOptimistic)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks
DoEvents

Do While Not rsOrdComment.EOF
    Printer.CurrentX = 1100
    Printer.FontBold = False
        If Len(Trim(llun(rsOrdComment!description1))) <> 0 Then
            If Printer.CurrentY > Printer.ScaleHeight - pageBottomBuffer Then
            If printHeadings Then
            End If
            times (14)
            Printer.CurrentX = 3600
            Printer.FontBold = True
            Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
            Printer.Print "CONTINUED ON NEXT PAGE"
            Printer.NewPage
            Call printInvoiceHeader
            Printer.Print
            Printer.CurrentX = 4700
            times (14)
            Printer.FontBold = True
            Printer.Print "CONTINUED"
            Printer.FontBold = False
            Printer.Print
            Printer.Font = stor_font
            Printer.FontSize = stor_fontsize
            Printer.FontBold = stor_fontbold
            End If
        Printer.Print Trim(rsOrdComment!description1) 'UCase(Trim(rsOrdComment!description1))
        ItNeedsAnNewLine = True
        End If
    Printer.FontBold = True
    rsOrdComment.MoveNext
Loop

If ItNeedsAnNewLine = True Then Printer.Print

Set rsOrdComment = Nothing

End Sub

