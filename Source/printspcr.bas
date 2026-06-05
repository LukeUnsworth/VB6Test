Attribute VB_Name = "print_spcr_routines"
Public Sub CreditPrint(Invoice As String)

Dim boxwidth As Integer
Dim productLineCount As Integer ' counts product lines on each order
Dim stor_sizeline As Integer

Dim orderVolume As Currency

Dim prodCode_array(50) As String * 2
Dim stor_letter As String * 1
Dim stor_productline As String
Dim work_addr1 As String * 30
Dim work_addr2 As String * 30
Dim work_addr3 As String * 30
Dim work_addr4 As String * 30
Dim work_addr5 As String * 30
Dim work_postcode As String * 10

Dim StartDate As Date

Dim tot_sp, tot_bp, tot_special As Currency

Dim x As Long
Dim y As Long
Dim Y_height As Long
Dim y_bottom As Long

Dim PrintCustomersVATNo As Boolean

' initialise credit note
'Printer.Orientation = vbPRORPortrait
printHeadings = True
'pageBottomBuffer = 1000
'Above line was commented out by MJB 16/03/00 to combat printing problems - similar to BINV/175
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

rsSiDet.MoveFirst

' get the customer's invoice address record into rsInvPadr
If UCase(Trim(rsSiHead!invaddrcode)) <> gconstFROMHEADER Then
    AddressType = 0
    qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(rsSiHead!customer) + "' AND " & _
        "adrscode='" + Trim(rsSiHead!invaddrcode) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
Else
    AddressType = 1
    qsql = "SELECT invadd1,invadd2,invadd3,invadd4,invadd5,invpostcode FROM dbo_sop_header WHERE orderno='" + Trim(rsSiDet!Orderno) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
End If

If rsInvPAdr.BOF And rsInvPAdr.EOF Then
   MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!invaddrcode) + "'. Printing aborted", vbOKOnly, "Printing problem"
   Exit Sub
End If

' 13/1/2000 - always read sop_header to get order sales currency for printing
qsql = "SELECT SPCurncyID FROM dbo_sop_header WHERE orderno='" + Trim(rsSiDet!Orderno) + "'"
Set rsInvPDadr = Nothing
Set rsInvPDadr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
PrintCurncyID = rsInvPDadr!spCurncyID

' 7/7/99 Get site address from Call-Off Header in case goods have been sent to a different site
' if no call-off header exists then use Order address from any order line
' rsSiDet already contains order lines from spcrdet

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
            Call get_custAddress(!cust_code, !DelAddrCode)
            If Not OK Then
                MsgBox "Cannot find address for customer '" + Trim(!cust_code) + "' address code '" + Trim(!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
                Exit Sub
            End If
        End If
   End With
Else
 ' No call-off header so use order header instead.
 ' This will arise if a Credit Note has been Created from Order
 ' because the Call-Off number is then rubbish
  If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
     ' site1,site2 etc have all been set from order header
     Call getOrderHeader(rsSiDet!Orderno)
     If Not OK Then
        MsgBox "Cannot find order " + Trim(rsSiDet!Orderno), vbOKOnly, "Printing problem"
        Exit Sub
     End If
     
  Else
     ' get a real Dynamics delivery address into rscustaddr
     ' 26/3/02 - next line amended
     Call get_custAddress(Trim(rsSiHead!customer), Trim(rsSiHead!DelAddrCode))
     ' site2,site3 etc are set but site1 is unchanged
     If Not OK Then
        MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
     End If
  End If
End If

' get the branch address into rsBranch
Call getBranch(Trim(rsSiHead!branch))
'qsql = "SELECT * FROM dbo_branchNEW WHERE branchcd='" + Trim(rsSiHead!branch) + "'"
'Set rsBranch = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If OK = False Then
    MsgBox "Cannot find branch record for branch '" + Trim(rsSiHead!branch) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

Call printCRHeader

Helvetica (10)

'**************************************************************************

product_loop:

Dim fileno As String, lineletter As String

rsSiDet.MoveFirst

Do While Not rsSiDet.EOF
    CRproductLine_print
    rsSiDet.MoveNext
Loop

'*********************************************************

print_footer:
Helvetica (11)
Dim toty As Long
toty = Printer.ScaleHeight - 2100 '2000
toty = toty + 50

Call GetCustomerVATNumber(Trim(rsSiHead!customer))
If OK Then
    If Trim(llun(rsVATNumber!Txrgnnum)) <> "" And Trim(LlunNo(rsSiHead!TaxValue)) = 0 Then
    PrintCustomersVATNo = True
    End If
End If

Printer.CurrentY = toty + 300
If rsSiHead!crdiscval <> 0 Then
Printer.CurrentX = Column1 + 50
Printer.Print "Please reduce credit note by discount of ";
    If PrintCurncyID = "GBP" Then
    Printer.Print "£";
    End If
Printer.Print Format(rsSiHead!crdiscval, "##,###,##0.00");
End If
Printer.FontBold = True
If PrintCustomersVATNo = False Then
    Printer.CurrentX = Column6 + 100
    Printer.Print "Goods:";
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Goods:";
End If
Printer.FontBold = False

If rsSiHead!spCurncyID <> gconstGBP Then
    Printer.CurrentX = Column2 + 4200 - 1000
    Helvetica (8)
    Printer.Print "GBP equivalents : ";
    Printer.CurrentX = 6900 - 1000
    ' 1/11/05 We have the full netvalue and the freight value in the header record
    ' calculate the VAT and round separately for each as this is how Dynamics does it
    
    ' alternatively could read the actual invoice record from Dynamics RM_SALES_OPEN
    ' and use values from there
    
    'gcurnetgbp = Format((rsSiHead!netValue - rsSiHead!nonDiscAmt) / rsSiHead!SpExchRate, "0.00")
    gcurnetgbp = Format((rsSiHead!netValue) / rsSiHead!SpExchRate, "0.00")
    Call AlignRight(Format(gcurnetgbp, "£ ###,##0.00"), 10)
End If

Helvetica (11)

Printer.CurrentX = Column7 + 300 '- 500
Printer.Print Format(rsSiHead!netValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(rsSiHead!netValue, "##,###,##0.00"), 12);

Printer.CurrentY = toty + 600 '300
If rsSiHead!crdiscval <> 0 Then
Printer.CurrentX = Column1 + 50
Printer.Print "VAT has been calculated based on discounted amount";
End If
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

If rsSiHead!spCurncyID <> gconstGBP Then
    Printer.CurrentX = Column2 + 4200 - 1000
    Printer.FontBold = False
    Helvetica (8)
    Printer.Print "@ " & rsSiHead!SpExchRate & " " & rsSiHead!spCurncyID & "/GBP";
    Printer.CurrentX = 6900 - 1000
    gcurtaxgbp = Format(rsSiHead!TaxValue / rsSiHead!SpExchRate, "0.00")
    Call AlignRight(Format(gcurtaxgbp, "£ ###,##0.00"), 10)
End If

Helvetica (11)

Printer.CurrentX = Column7 + 300 '- 500
Printer.Print Format(rsSiHead!TaxValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(rsSiHead!TaxValue, "##,###,##0.00"), 12);

Printer.CurrentY = toty + 900
Printer.CurrentX = Column6 + 100
Printer.FontBold = True
If PrintCustomersVATNo = False Then
    Printer.CurrentX = Column6 + 100
    Printer.Print "Total:";
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Total:";
End If
Printer.FontBold = False

If rsSiHead!spCurncyID <> gconstGBP Then
    Printer.CurrentX = 6900 - 1000
    Helvetica (8)
    Call AlignRight(Format(gcurnetgbp + gcurtaxgbp, "£ ###,##0.00"), 10)
End If

Helvetica (11)

Printer.CurrentX = Column7 + 300 '- 500
Printer.Print Format(CCur(rsSiHead!GrossValue), "##,###,##0.00")
'Printer.Print AlignRight(Format(CCur(rsSiHead!GrossValue), "##,###,##0.00"), 12);

'If rsSiHead!crdiscval <> 0 Then
'  Printer.CurrentY = toty + 900
'  Printer.CurrentX = 100
'  Printer.Print "Please reduce Credit Note by Discount of ";
'  If PrintCurncyID = "GBP" Then
'    Printer.Print "£ ";
'  Else
'    Printer.Print PrintCurncyID & " ";
'  End If
'  Printer.Print Format(rsSiHead!crdiscval, "##,###,##0.00")
'  Printer.CurrentX = 2000
'  Printer.Print "VAT has been calculated based on discounted amount"
'End If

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

Private Sub times(i)
Printer.FontName = "Times New Roman"
Printer.FontSize = i
End Sub
Private Sub printCRHeader()

Dim address_indent As Integer
Dim x_tab As Single

address_indent = 4000

Helvetica (11)

Printer.CurrentY = address_indent
Printer.CurrentX = 1030
Printer.FontBold = True
Printer.Print "Site Address:"
Printer.FontBold = False
Printer.CurrentX = 1030
Printer.Print gstrSite1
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

chunk = 1250

' Our office address
x_tab = 8100 ' fail-safe

If Not PreprintedPaper Then Call PrintLogoNEW(rsSiHead!branch, True, True)
'If Not PreprintedPaper Then Call PrintLogo(rsSiHead!branch, True, False, True)
'If Not PreprintedPaper Then Call PrintLogo(gstrBranchNumber, True, False, True)
'Call logos.logo1(rsBranch!branchcd, x_tab, -60)

Helvetica (11)

Printer.CurrentY = 4218

'Credit Note Number
Printer.CurrentX = Column5 - 200 'x_tab - 1800
Printer.FontBold = True
Printer.Print "Credit Number:";
Printer.FontBold = False
Printer.CurrentX = 8625 'x_tab
Printer.Print Trim(this_invoice)
Printer.Print

'Credit Date
Printer.CurrentX = Column5 - 200 'x_tab - 1800
Printer.FontBold = True
Printer.Print "Credit Date:";
Printer.FontBold = False
Printer.CurrentX = 8625 'x_tab
Printer.Print GetLongDate(rsSiHead!TMInvoiceDate)
Printer.Print

'Batch Number
Printer.CurrentX = Column5 - 200 'x_tab - 1800
Printer.FontBold = True
Printer.Print "Batch Number:";
Printer.FontBold = False
Printer.CurrentX = 8625 'x_tab
Printer.Print Trim(rsSiHead!spbatchno)

Helvetica (24)

Printer.FontBold = True
Printer.CurrentY = 100
Printer.CurrentX = Column1 - 50
Printer.Print "CREDIT NOTE";

If is_CopyInvoice = True Then
Printer.Print "  (COPY)"
End If
Printer.FontBold = False

Call fold_marks

Helvetica (11)

Call envelope_address(rsCustomer!custname)

' Column Headings
Printer.CurrentX = 0
Printer.CurrentY = 6200
stor_currenty = Printer.CurrentY

If Not printHeadings Then GoTo headings_end

Helvetica (10)

Printer.FontBold = True
Printer.CurrentY = 6400
Printer.CurrentX = Column1 + 50
Printer.Print "Quantity";
Printer.CurrentX = Column2 + 50 'Column3 + 600
Printer.Print "Size / Specification";
Printer.CurrentX = Column6 + 100 'x_tab
'If PrintCurncyID = "GBP" Then
'    Printer.Print "Price(£) / Per";
'Else
    Printer.Print "Price(" & getCurrencySymbol(PrintCurncyID) & ") / Per";
    'Printer.Print PrintCurncyID & " Price / Per";
'End If

Printer.CurrentX = Column7 + 300 '100
Printer.Print "Amount"
'If PrintCurncyID = "GBP" Then
'Printer.Print "£ Amount";
'Else
'    Printer.Print PrintCurncyID & " Amount";
'End If

'Printer.CurrentY = 6400
'Printer.CurrentX = Column5 + 100
'Printer.Print ""

'Printer.CurrentX = column6 + 600
'Printer.CurrentY = 6400
'Printer.Print "Per"

' bottom line of headings
'Printer.CurrentX = 0
'Printer.CurrentY = Printer.CurrentY + 100
'stor_currenty = Printer.CurrentY
'Printer.CurrentY = Printer.CurrentY + 100
'Printer.FontBold = False

qsql = "SELECT comments FROM dbo_SPCRComments WHERE tminvoiceno='" + Trim(rsSiHead!TMInvoiceNo) + "'"
Set rscomments = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not rscomments.BOF And Not rscomments.EOF Then
Dim desc As String
Printer.Print
'Printer.CurrentX = Column3
desc = Trim(rscomments!Comments)
Call split_text(desc, 65, Column2 + 50)
'Call split_text(desc, 80, 2200)
End If

'Printer.CurrentY = Printer.CurrentY + 100

headings_end:

Printer.FontBold = False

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
 times (14)
 Printer.CurrentX = 3600
 Printer.FontBold = True
 Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
 Printer.Print "CONTINUED ON NEXT PAGE"
 Printer.NewPage
 
 Call printCRHeader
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


Private Sub CRproductLine_print()

Dim TempBON As String

Helvetica (10)

Printer.Print

'Call printOrderLine(" ", column1, True)
'Call printOrderLine(" ", Column2, True)
'Printer.FontBold = True
'Printer.CurrentX = Column2
tmp = Printer.CurrentY

If is_CopyInvoice Then
TempBON = GetBONFromOrder("HEAD", rsSiDet!Orderno, rsSiDet!Line)
Else
    TempBON = Trim(rsSiDet!BuyersOrder)
End If

If (InStr(1, InvRefString, TempBON) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!Orderno)) = 0) Then
'If (InStr(1, InvRefString, Trim(rsSiDet!BuyersOrder)) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!OrderNo)) = 0) Then
Printer.CurrentX = Column2 + 50
Printer.FontBold = True
Printer.Print "Your Ref: ";
Printer.FontBold = False
Printer.Print TempBON 'Trim(rsSiDet!BuyersOrder)
Printer.CurrentX = Column2 + 50
Printer.FontBold = True
Printer.Print "Our Ref: ";
Printer.FontBold = False
Printer.Print Trim(rsSiDet!Orderno)
InvRefString = InvRefString + TempBON + Trim(rsSiDet!Orderno)
'InvRefString = InvRefString + Trim(rsSiDet!BuyersOrder) + Trim(rsSiDet!OrderNo)
Printer.Print
End If

Call printOrderLine(suppressdecimals(rsSiDet!qty), Column1 + 50, False)
If PrintCurncyID = "GBP" Then
    Call printOrderLine(Format(rsSiDet!SPGBP, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
    Call printOrderLine(Format(rsSiDet!SPLineValGBP, "#,###,##0.00"), Column7 + 300, False)
Else
    Call printOrderLine(Format(rsSiDet!SPEUR, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
    Call printOrderLine(Format(rsSiDet!SPLineValEUR, "#,###,##0.00"), Column7 + 300, False)
End If
'Call printOrderLine(" ", Column7, False)
'Call AlignRight(Format(rsSiDet!SPLineValGBP, "#,###,##0.00"), 9)

If Trim(llun(rsSiDet!Desc1)) <> "" Then
Call printOrderLine(Trim(rsSiDet!Desc1), Column2 + 50, True)
End If

If Trim(llun(rsSiDet!Desc2)) <> "" Then
Call printOrderLine(Trim(rsSiDet!Desc2), Column2 + 50, True)
End If

If Trim(llun(rsSiDet!Desc3)) <> "" Then
Call printOrderLine(Trim(rsSiDet!Desc3), Column2 + 50, True)
End If

'New plot numbers added on 06/01/2011 by SEJ
If Trim(llun(rsSiDet!Plot)) <> "" Then
Call printOrderLine("Plot(s): " & Trim(rsSiDet!Plot), Column2 + 50, True)
End If

'New line specific BON added on 14/10/2013 by SEJ
If is_CopyInvoice Then
TempBON = GetBONFromOrder("LINE", rsSiDet!Orderno, rsSiDet!Line)
Else
    TempBON = llun(rsSiDet!BuyersOrderLine)
End If
If TempBON <> "" Then
'If Trim(llun(rsSiDet!BuyersOrderLine)) <> "" Then
Call printOrderLine("Your order number: " & TempBON, Column2 + 50, True)
'Call printOrderLine("Your order number: " & Trim(rsSiDet!BuyersOrderLine), Column2 + 50, True)
End If

Printer.FontBold = False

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

Sub split_text(temp As String, maxchars As Integer, startcolumn As Integer)
' this routine splits long strings over lines without hyphenation
Dim ii As Integer ' a counter that wont screw up anything else
Dim jj As Integer ' ditto


Dim s As Integer ' characters Still to be printed
Dim p As Integer ' current Posn in the string
s = Len(temp)
p = 1


PrintText = gconstEmptyString
line_loop:
 If s > maxchars Then
 
 ' WHOLE LINE TO PRINT UNLESS WE FIND A CRLF IN IT
   
   If Mid(temp, p + maxchars, 1) = gconstOneSpace Then
     ' OK to print maxchars unless we find a CR on the way
     For jj = 1 To maxchars
       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
         ' have found a CR so print line
         Call printInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call printInternalLine(PrintText, startcolumn, True)
     PrintText = gconstEmptyString
     s = s - maxchars - 1
     p = p + maxchars + 1
     GoTo line_loop
   End If
   ' (maxchars)th character is in the middle of a word
   ' so we back-peddle to a space
   ii = 0
step_back:
   ii = ii + 1
   If ii = maxchars Then
     ' we have back peddled maxchars and not found a space
     MsgBox "Houston we got a printing problem", , "Dont panic"
     Printer.EndDoc
     Exit Sub
   End If
   If Mid(temp, p + maxchars - ii, 1) = gconstOneSpace Then
     ' character p+maxchars-1 is a space so print up to it
     ' unless we find a CRLF on the way
     For jj = 1 To maxchars - ii
       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
         ' have found a CR so print line
         Call printInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call printInternalLine(PrintText, startcolumn, True)
     PrintText = gconstEmptyString
     s = s - maxchars + ii - 1
     p = p + maxchars - ii + 1
     GoTo line_loop
   
   Else
     GoTo step_back
   End If
 Else
  
 ' NOT A WHOLE LINE REMAINING, SO PRINT IT
  
     ' OK to print maxchars unless we find a CR on the way
     For jj = 1 To s
       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
         ' have found a CR so print line
         Call printInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call printInternalLine(PrintText, startcolumn, True)
     PrintText = gconstEmptyString
     Exit Sub
 End If
End Sub

Public Sub PrintSmCr()

Dim CustomerRef As String, TMOrderno As String, TMCoffno As Long, TMDelDate As Date
Dim TMAdvice As String, TMInvoice As String
Dim totalNet As Currency, TotalVAT As Currency, TotalGross As Currency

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
totalNet = 0
TotalVAT = 0
TotalGross = 0
Screen.MousePointer = 11

PrintSmCrHeader

Do While Not rsSummCr.EOF
    If CustomerRef = "" Then
        CustomerRef = Left(rsSummCr!BuyersOrder, 5)
        PrintSmCrCustRefLine CustomerRef
    Else
        If CustomerRef <> Left(rsSummCr!BuyersOrder, 5) Then
            CustomerRef = Left(rsSummCr!BuyersOrder, 5)
            PrintSmCrCustRefLine CustomerRef
        End If
    End If

    If TMOrderno = "" Then
        TMOrderno = Trim(rsSummCr!Orderno)
        PrintSmCrOrdRefLine TMOrderno
    Else
        If TMOrderno <> Trim(rsSummCr!Orderno) Then
            TMOrderno = Trim(rsSummCr!Orderno)
            PrintSmCrOrdRefLine TMOrderno
        End If
    End If
    
    If TMInvoice = "" Then
        TMInvoice = Trim(rsSummCr!TMInvoiceNo)
        TMCoffno = rsSummCr!coff_no
        TMAdvice = Trim(rsSummCr!AdviceNote)
        PrintSmCrTMRefLine TMInvoice, TMCoffno, TMAdvice, TMDelDate
    Else
        If TMInvoice <> Trim(rsSummCr!TMInvoiceNo) Or _
        TMAdvice <> Trim(rsSummCr!AdviceNote) Then
            TMInvoice = Trim(rsSummCr!TMInvoiceNo)
            TMCoffno = rsSummCr!coff_no
            TMAdvice = Trim(rsSummCr!AdviceNote)
            PrintSmCrTMRefLine TMInvoice, TMCoffno, TMAdvice, TMDelDate
        End If
    End If

    PrintSmCrProductLine

    rsSummCr.MoveNext
Loop

PrintSmCrFooter

Printer.EndDoc
Screen.MousePointer = 0
End Sub


Public Sub PrintSmCrHeader()
Dim address_indent As Integer
Dim chunk As Integer, CM As String
chunk = 1500


If Not PreprintedPaper Then Call logos.logo1(rsBranch!branchcd, Column5 + 1280, -60)
'


' SUMMARY INVOICE TITLE
times (16)
Printer.FontBold = True
Printer.Print " "
Printer.CurrentX = Column5 - 200
Printer.CurrentY = 2900
Printer.Print "SUMMARY CREDIT NOTE"
Printer.FontBold = False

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

address_indent = address_indent + 350
Printer.CurrentY = address_indent
'Printer.Print Tab(12); "Various";
Printer.CurrentX = Column5 - 200
times (11)
Printer.FontBold = True
ddesc = "Period Covered: "
Printer.Print ddesc;
Printer.CurrentX = Column5 + chunk
Printer.CurrentY = Printer.CurrentY - 35
Select Case Val(SPInvSumm.txtMonth)
Case Is = 1
    CM = "January"
Case Is = 2
    CM = "February"
Case Is = 3
    CM = "March"
Case Is = 4
    CM = "April"
Case Is = 5
    CM = "May"
Case Is = 6
    CM = "June"
Case Is = 7
    CM = "July"
Case Is = 8
    CM = "August"
Case Is = 9
    CM = "September"
Case Is = 10
    CM = "October"
Case Is = 11
    CM = "November"
Case Is = 12
    CM = "December"
Case Else
    CM = ""
End Select

Printer.Print CM + " " + Trim(Str(SPInvSumm.txtYear))
Printer.Print
Printer.CurrentX = Column5 - 200
times (11)
Printer.FontBold = True
ddesc = "Page: "
Printer.Print ddesc;
Printer.CurrentX = Column5 + chunk
Printer.CurrentY = Printer.CurrentY - 35
Printer.Print Trim(Str(SIPageNo))
Printer.Print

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

Public Sub PrintSmCrCustRefLine(CustomerRef As String)

courier (12)
If Printer.CurrentY > 7000 Then
    Call PrintSmCrLine(" ", Column1, True)
    Call PrintSmCrLine(" ", Column1, True)
End If
Printer.FontBold = True
Printer.CurrentX = Column1
tmp = Printer.CurrentY

' Customer Ref, Our order no & Call Off
Printer.CurrentX = Column1
Call PrintSmCrLine("Customer ref: " + Trim(CustomerRef), Column1, True)

LastSLType = "C"

End Sub
Public Sub PrintSmCrOrdRefLine(TMOrderno As String)

courier (11)
If LastSLType <> "C" Then
    Call PrintSmCrLine(" ", Column1, True)
End If

Printer.FontBold = True
Printer.CurrentX = Column1
tmp = Printer.CurrentY

' Our order no
Printer.CurrentX = Column1
Call PrintSmCrLine("Our Order No: " + Trim(TMOrderno), Column1, True)

LastSLType = "O"

End Sub

Public Sub PrintSmCrTMRefLine(TMInvoice As String, TMCoffno As Long, TMAdvice As String, TMDelDate As Date)

Dim RefStr As String

courier (10)
Call PrintSmCrLine(" ", Column1, True)
Printer.FontBold = True
Printer.CurrentX = Column1
tmp = Printer.CurrentY

' Credit note no, Advicenote no & Call Off no
Printer.CurrentX = Column1
RefStr = "Credit Note no: " + Trim(TMInvoice)
RefStr = RefStr + "  Advice Note:" + Trim(TMAdvice)
RefStr = RefStr + "  Call off: " + Trim(Str(TMCoffno))
Call PrintSmCrLine(RefStr, Column1 + 50, True)

'Credit note comments
If Not IsNull(rsSummCr!Comments) Then
    Call PrintSmCrLine(" ", Column1, True)
    Printer.FontBold = False
    Printer.CurrentX = Column1
    Call split_text(rsSummCr!Comments, 65, 50)
    Call PrintSmCrLine(" ", Column1, True)
End If

LastSLType = "X"

End Sub

Public Sub PrintSmCrProductLine()

courier (10)
Call PrintSmCrLine(" ", Column1, False)
Printer.FontBold = False
Printer.CurrentX = Column1
tmp = Printer.CurrentY

Call PrintSmCrLine(suppressdecimals(rsSummCr!qty), Column1 + 50, False)
Call PrintSmCrLine(Format(rsSummCr!SPGBP, "########0.00") + "/" + Trim(rsSummCr!Per), Column6 + 300, False)
Call PrintSmCrLine(" ", Column7, False)
Printer.Print AlignRight(Format(rsSummCr!SPLineValGBP, "##,###,##0.00"), 10);

desc = Trim(UCase(rsSummCr!Desc1))
Call PrintSmCrLine(RTrim(desc), Column2 + 25, True)
If Not IsNull(rsSummCr!Desc2) Then
    Call PrintSmCrLine(RTrim(rsSummCr!Desc2), Column2 + 25, True)
End If
If Not IsNull(rsSummCr!Desc3) Then
    Call PrintSmCrLine(RTrim(rsSummCr!Desc3), Column2 + 25, True)
End If
'New plot numbers added on 06/01/2011 by SEJ
If Not IsNull(rsSummCr!Plot) Then
    Call PrintSmCrLine("Plot(s): " & RTrim(rsSummCr!Plot), Column2 + 25, True)
End If
'New line specificBON added on 14/10/2013 by SEJ
If Not IsNull(rsSummCr!BuyersOrderLine) Then
    Call PrintSmCrLine("Your order number: " & RTrim(rsSummCr!BuyersOrderLine), Column2 + 25, True)
End If

LastSLType = "P"

End Sub

Public Sub PrintSmCrFooter()

Dim toty As Long
toty = Printer.ScaleHeight - 2100
Printer.FontBold = True

Printer.CurrentY = toty + 300
Printer.CurrentX = Column5 + 1250
times (10)
Printer.Print "Goods";
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)
Printer.Print AlignRight(Format(rsSummCrTot!SN, "##,###,##0.00"), 12);

Printer.CurrentY = toty + 600
Printer.CurrentX = Column5 + 1250
times (10)
Printer.Print "VAT";
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)
Printer.Print AlignRight(Format(rsSummCrTot!ST, "##,###,##0.00"), 12);

Printer.CurrentY = toty + 900
Printer.CurrentX = Column5 + 1250
times (10)
Printer.Print "Credits total";
Printer.CurrentX = Column7 - 500
Printer.CurrentY = Printer.CurrentY - 40
courier (12)
Printer.Print AlignRight(Format(rsSummCrTot!SG, "##,###,##0.00"), 12);

Printer.CurrentY = toty + 1350
Printer.CurrentX = 3850
times (11)
Printer.Print "THIS IS NOT A VAT DOCUMENT"
End Sub

Private Sub PrintSmCrLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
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
 Printer.Print "THIS IS NOT A VAT DOCUMENT"
 
 Printer.NewPage
 
 Call PrintSmCrHeader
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


