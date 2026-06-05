Attribute VB_Name = "print_FreeformSP_routines"
Public Sub SPFFInvoicePrint(Invoice As String)

' this routine always updates sihead printed field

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

Dim PrintCustomersVATNo As Boolean

' initialise invoice
Printer.Orientation = vbPRORPortrait
printHeadings = True
pageBottomBuffer = 1000
orderVolume = 0

' 14/4/99 single invoice selection by add
If is_CopyInvoice Then
  Response = vbYes
  ' response = MsgBox(invoice, vbYesNo, "Print Invoice ?")
  If Response = vbNo Then Exit Sub
End If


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

qsql = "SELECT * FROM dbo_trnlogsp WHERE tminvoiceno='" + rsSiHead!TMInvoiceNo + "' AND " & _
        "advicenote='" + rsSiHead!AdviceNote + "' AND " & _
        "orderno='" + rsSiHead!Orderno + "'"
    Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSiDet.EOF And rsSiDet.BOF Then
        MsgBox "There are no lines on invoice '" + rsSiHead!TMInvoiceNo + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
    End If
    rsSiDet.MoveLast
    rsSiDet.MoveFirst

' get the customer record into rsInvPCus
qsql = "SELECT * FROM RM00101 WHERE custnmbr='" + Trim(rsSiDet!CustomerCodeAmended) + "'"
Set rsInvPCus = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsInvPCus.EOF And rsInvPCus.BOF Then
    MsgBox "Cannot find customer '" + Trim(rsSiDet!CustomerCodeAmended) + "' for invoice '" + Trim(rsSiHead!TMInvoiceNo) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

' get the customer's address record into rsInvPadr
If UCase(Trim(rsSiHead!invaddrcode)) <> gconstFROMHEADER Then
    qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(rsSiDet!CustomerCodeAmended) + "' AND " & _
        "adrscode='" + Trim(rsSiHead!invaddrcode) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.BOF And rsInvPAdr.EOF Then
        MsgBox "Cannot find address for customer '" + Trim(rsSiDet!CustomerCodeAmended) + "' address code '" + Trim(rsSiHead!invaddrcode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
    End If
End If

' get the branch address into rsBranch
Call getBranch(Trim(rsSiHead!branch))
'qsql = "SELECT * FROM dbo_branchNEW WHERE branchcd='" + Trim(rsSiHead!branch) + "'"
'Set rsBranch = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsBranch.BOF And rsBranch.EOF Then
    MsgBox "Cannot find branch record for branch '" + Trim(rsSiHead!branch) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

Call SPFFprintInvoiceHeader

'Printer.FontBold = True
'Helvetica (10)

'*********************************************************

print_footer:

Helvetica (10)
Dim toty As Long
toty = Printer.ScaleHeight - 2100
'Printer.FontBold = True

'Printer.CurrentY = toty - 7100

Printer.CurrentX = Column1 + 50
Printer.Print "1";

Printer.CurrentX = Column2 + 50 'Column3
Printer.Print IIf(IsNull(rsSiDet!Desc1), "", rsSiDet!Desc1);

Printer.CurrentX = Column6 + 100
Printer.Print Format(rsSiHead!netValue, "##,###,##0.00") & "/each";

Printer.CurrentX = Column7 + 300 '- 500
Printer.Print Format(rsSiHead!netValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(rsSiHead!netValue, "##,###,##0.00"), 12)

Printer.CurrentX = Column2 + 50 'Column3
Printer.Print IIf(IsNull(rsSiDet!Desc2), "", rsSiDet!Desc2)

Printer.CurrentX = Column2 + 50 'Column3
Printer.Print IIf(IsNull(rsSiDet!Desc3), "", rsSiDet!Desc3)

Printer.CurrentX = Column2 + 50 'Column3
Printer.Print IIf(IsNull(rsSiDet!Plot), "", "Plot(s): " & rsSiDet!Plot)

Helvetica (11)

Call GetCustomerVATNumber(Trim(rsSiDet!CustomerCodeAmended))
If OK Then
    If Trim(llun(rsVATNumber!Txrgnnum)) <> "" And Trim(LlunNo(rsSiHead!TaxValue)) = 0 Then
    PrintCustomersVATNo = True
    End If
End If

' Net total line
Printer.CurrentY = toty + 300
Printer.FontBold = True
If PrintCustomersVATNo = False Then
Printer.CurrentX = Column6 + 100
Printer.Print "Goods:";
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Goods:";
End If
Printer.FontBold = False
Printer.CurrentX = Column7 + 300 '- 500
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print Format(rsSiHead!netValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(rsSiHead!netValue, "##,###,##0.00"), 12);

' VAT line
Printer.CurrentY = toty + 600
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
Printer.CurrentX = Column7 + 300 '- 500
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print Format(rsSiHead!TaxValue, "##,###,##0.00");
'Printer.Print AlignRight(Format(rsSiHead!TaxValue, "##,###,##0.00"), 12);

' Invoice total line
Printer.CurrentY = toty + 900
Printer.FontBold = True
If PrintCustomersVATNo = False Then
Printer.CurrentX = Column6 + 100
Printer.Print "Total:";
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Total:";
End If
Printer.Print "Total:";
Printer.FontBold = False
Printer.CurrentX = Column7 + 300 '- 500
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print Format(rsSiHead!GrossValue, "##,###,##0.00");
'Printer.Print AlignRight(Format(rsSiHead!GrossValue, "##,###,##0.00"), 12);

PrintCustomersVATNo = False

'Taken terms in words out for bricks
'Printer.FontBold = True
'Printer.Print "Terms : " + Trim(rsInvPOrd!CustTermsInWords)
'Printer.FontBold = False

' is footer text required ?

' never required for copy invoices
'If is_CopyInvoice Then GoTo finish_it
' not required if preprinted paper being used
If PreprintedPaper Then GoTo finish_it

Call printtmpFooterText(True, False, rsSiDet!CustomerCodeAmended)

finish_it:

Printer.EndDoc
Screen.MousePointer = 1

End Sub


Private Sub SPFFtimes(i)
Printer.FontName = "Times New Roman"
Printer.FontSize = i
End Sub
Public Sub SPFFprintInvoiceHeader()

Dim address_indent As Integer
Dim chunk As Integer
chunk = 1280

If Not PreprintedPaper Then Call PrintLogoNEW(rsBranch!branchcd, True, True)
'If Not PreprintedPaper Then Call PrintLogo(rsBranch!branchcd, True, False, True)
'If Not PreprintedPaper Then Call logos.logo1(rsBranch!branchcd, Column5 + 1280, -60)

' INVOICE
Helvetica (24)
Printer.FontBold = True
'Printer.Print " "
Printer.CurrentX = 95 '1030
Printer.CurrentY = 100
Printer.Print "INVOICE";

'COPY INVOICE
If is_CopyInvoice = True Then
'SPFFtimes (13)
'Printer.FontBold = True
'Printer.Print " "
'SPFFtimes (26)
'Printer.CurrentX = Column5 - 2050
'Printer.CurrentY = 2900
Printer.Print "  (COPY)" '"COPY"
'Printer.FontBold = False
End If

Printer.FontBold = False

Helvetica (11)

Call fold_marks

Call envelope_address(rsInvPCus!custname)

'Printer.FontBold = False

' Site address and Date, Invoice etc on right side
'address_indent = 4000
'Printer.FontBold = True
'Printer.CurrentY = address_indent
'Printer.CurrentX = 1030
'Printer.Print "Site Address:"

Helvetica (11)

address_indent = address_indent + 218
Printer.CurrentY = 4218 'address_indent
'Printer.Print Tab(12); Trim(UCase(rsInvPCus!CUSTNAME));
' Trigger Date
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Invoice No:";
Printer.FontBold = False
'ddesc = "Invoice No: "
'Printer.Print ddesc;
Printer.CurrentX = 8625 'Column5 + chunk
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print Trim(rsSiDet!TMInvoiceNo)
'Printer.Print
Printer.Print


'Advice note number
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Invoice Date:";
Printer.FontBold = False
Printer.CurrentX = 8625 'Column5 + chunk
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print GetLongDate(rsSiDet!TMInvoiceDate) 'Format(rsSiDet!TMInvoiceDate, "d mmmm yyyy");
'Printer.Print

Printer.FontBold = True
Printer.CurrentY = 6250
Helvetica (10)
Printer.CurrentX = Column1 + 50
Printer.Print "";
Printer.CurrentX = Column1 + 50
Printer.CurrentY = 6400
Printer.Print "Quantity";
Printer.CurrentY = 6250
Printer.CurrentX = Column2 + 50
Printer.Print "";
Printer.CurrentX = Column2 + 50
Printer.CurrentY = 6400
'Printer.Print "Unit";
Printer.CurrentX = Column2 + 50 'Column3 + 600
Printer.CurrentY = 6400
Printer.Print "Size / Specification"
Printer.CurrentX = Column6 + 100 'Column6
Printer.CurrentY = 6400
Printer.Print "Price(£) / Per"
Printer.CurrentX = Column7 + 300
Printer.CurrentY = 6400
Printer.Print "Amount"
Printer.CurrentX = Column5 + 100
Printer.CurrentY = 6400
'Printer.Print "Volume"

Printer.Print
Printer.Print
Printer.FontBold = False


' Column Headings
'Printer.CurrentX = 0
'Printer.CurrentY = 6200
'stor_currenty = Printer.CurrentY

headings_end:

End Sub

Function SPFFsuppressdecimals(x As Currency) As String
' 1/4/99 add
' suppresses decimal places after . if not required
Dim f1 As String
If (x * 1000) Mod 10 <> 0 Then
  f1 = "0.000"
ElseIf (x * 100) Mod 10 <> 0 Then
  f1 = "0.00"
ElseIf (x * 10) Mod 10 <> 0 Then
  f1 = "0.0"
Else
  f1 = "###,###"
End If
SPFFsuppressdecimals = Format(x, f1)
End Function
Sub SPFFcourier(howbig As Integer)
For i = 0 To Printer.FontCount - 1
 If Printer.Fonts(i) = "Courier New" Then
  Printer.FontName = Printer.Fonts(i)
  GoTo f_u_ok
 End If
Next i
For i = 0 To Printer.FontCount - 1
 If Printer.Fonts(i) = "Courier (W1)" Then
  Printer.FontName = Printer.Fonts(i)
  GoTo f_u_ok
 End If
Next i
For i = 0 To Printer.FontCount - 1
 If Printer.Fonts(i) = "Courier" Then
  Printer.FontName = Printer.Fonts(i)
  GoTo f_u_ok
 End If
Next i

MsgBox "No Courier font available"

f_u_ok:
Printer.FontSize = howbig
End Sub



Private Sub SPFFprintOrderLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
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
 SPFFtimes (14)
 Printer.CurrentX = 3600
 Printer.FontBold = True
 Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
 Printer.Print "CONTINUED ON NEXT PAGE"
 Printer.NewPage
 
 Call SPFFprintInvoiceHeader
 Printer.Print
 Printer.CurrentX = 4700
 SPFFtimes (14)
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

Private Sub SPFFCommentline_Print()

Printer.FontBold = False

cmt = IIf(IsNull(rsSiCmt!commenttext), " ", rsSiCmt!commenttext)

Call SPFFprintOrderLine(RTrim(cmt), Column2, True)

End Sub
Private Sub SPFFsizeLine_print(lengthunit As String)

End Sub
Private Sub SPFFproductLine_print()

'Call SPFFprintOrderLine(" ", column1, True)
Call SPFFprintOrderLine(" ", Column2, True)
Printer.FontBold = True
Printer.CurrentX = Column2
tmp = Printer.CurrentY

If (InStr(1, InvRefString, Trim(rsSiDet!BuyersOrder)) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!Orderno)) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!coff_no)) = 0) Then
    Printer.CurrentX = Column2
    Printer.Print "Customer ref : " + Trim(rsSiDet!BuyersOrder)
    Printer.CurrentX = Column2
    Printer.Print "Our order no : " + Trim(rsSiDet!Orderno);
    Printer.Print "  Call off no : " + Trim(rsSiDet!coff_no);
    Printer.Print
    Printer.CurrentX = Column2
    'Printer.CurrentY = tmp
    InvRefString = InvRefString + Trim(rsSiDet!BuyersOrder) + Trim(rsSiDet!Orderno) + Trim(rsSiDet!coff_no)
    Printer.Print
End If

'Call SPFFprintOrderLine(Format(rsSiDet!qty, "#######0.00"), column1, False)
Call SPFFprintOrderLine(SPFFsuppressdecimals(rsSiDet!qty), Column1, False)
Call SPFFprintOrderLine(Format(rsSiDet!SPGBP, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
'Call SPFFprintOrderLine(Format(rsSiDet!splinevalgbp, "#########0.00"), column7, False)
Call SPFFprintOrderLine(" ", Column7, False)
Call AlignRight(Format(rsSiDet!SPLineValGBP, "#########0.00"), 10)
Printer.Print Format(rsSiDet!SPLineValGBP, "#########0.00");

desc = Trim(UCase(rsSiDet!Desc1))
Call SPFFprintOrderLine(RTrim(desc), Column2, True)
If Not IsNull(rsSiDet!Desc2) Then
    Call SPFFprintOrderLine(RTrim(rsSiDet!Desc2), Column2, True)
End If
If Not IsNull(rsSiDet!Desc3) Then
    Call SPFFprintOrderLine(RTrim(rsSiDet!Desc3), Column2, True)
End If
'New plot numbers added on 06/01/2011 by SEJ
If Not IsNull(rsSiDet!Plot) Then
    Call SPFFprintOrderLine("Plot(s): " & RTrim(rsSiDet!Plot), Column2, True)
End If

Printer.FontBold = False
'Call SPFFprintOrderLine(" ", column2, True)

End Sub



Sub SPFFprintInternalLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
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

Sub SPFFsplit_text(temp As String, maxchars As Integer, startcolumn As Integer)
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
         Call SPFFprintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call SPFFprintInternalLine(PrintText, startcolumn, True)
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
     MsgBox "Houston we got a problem"
     Printer.EndDoc
     Exit Sub
   End If
   If Mid(temp, p + maxchars - ii, 1) = gconstOneSpace Then
     ' character p+maxchars-1 is a space so print up to it
     ' unless we find a CRLF on the way
     For jj = 1 To maxchars - ii
       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
         ' have found a CR so print line
         Call SPFFprintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call SPFFprintInternalLine(PrintText, startcolumn, True)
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
         Call SPFFprintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call SPFFprintInternalLine(PrintText, startcolumn, True)
     PrintText = gconstEmptyString
     Exit Sub
 End If
End Sub


