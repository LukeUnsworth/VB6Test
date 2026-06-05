Attribute VB_Name = "Print_FreeformSPCR_routines"
Public Sub SPFFCreditPrint(CreditNote As String, customer As String, CreditNoteDate As Date)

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
Dim toty As Long

' initialise CreditNote
Printer.Orientation = vbPRORPortrait
printHeadings = True
pageBottomBuffer = 1000
orderVolume = 0

' 14/4/99 single CreditNote selection by add
If is_CopyInvoice Then
  Response = vbYes
  ' response = MsgBox(CreditNote, vbYesNo, "Print CreditNote ?")
  If Response = vbNo Then Exit Sub
End If


this_CreditNote = CreditNote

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

' get the customer record into rsCustomer
Call getCustomer(customer)
If Not OK Then
    MsgBox "Cannot find customer '" + Trim(customer) + "' for CreditNote '" + Trim(CreditNote) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

' get the customer's address record into rsInvPadr
If UCase(Trim(rsSiHead!invaddrcode)) <> gconstFROMHEADER Then
    qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(customer) + "' AND " & _
        "adrscode='" + Trim(rsSiHead!invaddrcode) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.BOF And rsInvPAdr.EOF Then
        MsgBox "Cannot find address for customer '" + Trim(customer) + "' address code '" + Trim(rsSiHead!invaddrcode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
    End If
End If

' get the branch address into rsBranch
'qsql = "SELECT * FROM dbo_branchNEW WHERE branchcd='" + Trim(rsSiHead!branch) + "'"
'Set rsBranch = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
Call getBranch(rsSiHead!branch)
If rsBranch.BOF And rsBranch.EOF Then
    MsgBox "Cannot find branch record for branch '" + Trim(rsSiHead!branch) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

Call SPFFCRprintHeader(CreditNote, CreditNoteDate)

'Printer.FontBold = True
'SPFFCRcourier (10)
'Printer.FontBold = True
'SPFFCRcourier (10)

' set toty to y coord to start printing totals

Helvetica (10)

toty = Printer.ScaleHeight - 2100

If rsSiDet.EOF Then
'Printer.CurrentY = toty - 7100
Printer.CurrentX = Column1 + 50
Printer.Print "1";
Printer.CurrentX = Column2 + 50
Printer.Print "Credit in respect of schedule number " & Trim(rsSiHead!TMInvoiceApplyTo)
GoTo print_totals
End If
'*********************************************************

' this is a manually raised FFCredit with a line in trnlogsp

' print the body of the thing using descriptions from trnlogsp record

Helvetica (10)
'Printer.FontBold = True

'Printer.CurrentY = toty - 7100
'Printer.CurrentX = Column3

' Product line - only ever 1

Printer.CurrentX = Column1 + 50
Printer.Print "-1";

If Trim(llun(rsSiDet!Desc1)) <> "" Then
Printer.CurrentX = Column2 + 50
Printer.Print Trim(rsSiDet!Desc1);
End If
'Printer.Print IIf(IsNull(rsSiDet!Desc1), "", rsSiDet!Desc1);

Printer.CurrentX = Column6 + 100
Printer.Print Format(rsSiHead!netValue, "##,###,##0.00") & "/each";

Printer.CurrentX = Column7 + 300 '- 500
Printer.Print Format(-rsSiHead!netValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(-rsSiHead!netValue, "##,###,##0.00"), 12)

If Trim(llun(rsSiDet!Desc2)) <> "" Then
Printer.CurrentX = Column2 + 50
Printer.Print Trim(rsSiDet!Desc2)
End If

If Trim(llun(rsSiDet!Desc3)) <> "" Then
Printer.CurrentX = Column2 + 50
Printer.Print Trim(rsSiDet!Desc3)
End If

'New plot numbers added on 06/01/2011 by SEJ
If Trim(llun(rsSiDet!Plot)) <> "" Then
Printer.CurrentX = Column2 + 50
Printer.Print "Plot(s): " & Trim(rsSiDet!Plot)
End If

print_totals:

' print totals

' Net total line

Helvetica (11)

toty = Printer.ScaleHeight - 2100
toty = toty + 50

Printer.CurrentY = toty + 300
Printer.CurrentX = Column6 + 100
Printer.FontBold = True
If PrintCustomersVATNo = False Then
Printer.CurrentX = Column6 + 100
Printer.Print "Goods:";
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Goods:";
End If
Printer.FontBold = False
Printer.CurrentX = Column7 + 300
Printer.Print Format(-rsSiHead!netValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(-rsSiHead!netValue, "##,###,##0.00"), 12);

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
Printer.CurrentX = Column7 + 300
Printer.Print Format(-rsSiHead!TaxValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(-rsSiHead!TaxValue, "##,###,##0.00"), 12);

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
Printer.CurrentX = Column7 + 300
Printer.Print Format(-rsSiHead!GrossValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(-rsSiHead!GrossValue, "##,###,##0.00"), 12);

'Taken terms in words out for bricks
'Printer.FontBold = True
'Printer.Print "Terms : " + Trim(rsInvPOrd!CustTermsInWords)
'Printer.FontBold = False

' is footer text required ?

' never required for copy invoices
'If is_CopyInvoice Then GoTo finish_it
' not required if preprinted paper being used
'If PreprintedPaper Then GoTo finish_it

Call printFooterText(True, False, customer, True)

finish_it:

Printer.EndDoc
Screen.MousePointer = 1

End Sub


Private Sub SPFFCRtimes(i)
Printer.FontName = "Times New Roman"
Printer.FontSize = i
End Sub
Public Sub SPFFCRprintHeader(InvoiceNo, CreditNoteDate)

Dim address_indent As Integer
Dim chunk As Integer
chunk = 1280

If is_CopyInvoice Then GoTo Print_logo
If PreprintedPaper Then GoTo logo_done
Print_logo:
Call PrintLogoNEW(rsBranch!branchcd, True, True)
'Call PrintLogo(rsBranch!branchcd, True, False, True)
'Call logos.logo1(rsBranch!branchcd, Column5 + 1280, -60)
logo_done:

Helvetica (24)
Printer.FontBold = True
Printer.CurrentY = 100
Printer.CurrentX = Column1 + 50
Printer.Print "CREDIT NOTE";
If is_CopyInvoice = True Then
Printer.Print "  (COPY)"
End If
Printer.FontBold = False

Helvetica (11)

Call fold_marks

Call envelope_address(rsCustomer!custname)

'Printer.FontBold = False

'address_indent = address_indent + 218
'Printer.CurrentY = address_indent

'Credit Number
Printer.CurrentY = 4218
Printer.CurrentX = Column5 - 200 '400
Printer.FontBold = True
Printer.Print "Credit Number: ";
Printer.FontBold = False
Printer.CurrentX = 8625 'Column5 + chunk
Printer.Print Trim(InvoiceNo)
Printer.Print

'Credit Date
Printer.CurrentX = Column5 - 200 '400
Printer.FontBold = True
Printer.Print "Credit Date: ";
Printer.FontBold = False
Printer.CurrentX = 8625 'Column5 + chunk
Printer.Print GetLongDate(CreditNoteDate)

Helvetica (10)
Printer.FontBold = True

' Column Headings
Printer.CurrentY = 6400
Printer.CurrentX = Column1 + 50
Printer.Print "Quantity";

Printer.CurrentX = Column2 + 50
Printer.Print "Size / Specification";

Printer.CurrentX = Column6 + 100
Printer.Print "Price(£) / Per";

Printer.CurrentX = Column7 + 300
Printer.Print "Amount"
Printer.Print

Printer.FontBold = False

headings_end:

End Sub

Function SPFFCRsuppressdecimals(x As Currency) As String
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
SPFFCRsuppressdecimals = Format(x, f1)
End Function
Sub SPFFCRcourier(howbig As Integer)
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



Private Sub SPFFCRprintOrderLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
Dim stor_font As String
Dim stor_fontsize As Integer
Dim stor_fontbold As Boolean

' pagebottombuffer must be set already by calling program
stor_font = Printer.Font
stor_fontsize = Printer.FontSize
stor_fontbold = Printer.FontBold

' print the line
Printer.CurrentX = startcolumn
If LF Then
 Printer.Print PrintText
Else
 Printer.Print PrintText;
End If

End Sub

Private Sub SPFFCRCommentline_Print()

Printer.FontBold = False

cmt = IIf(IsNull(rsSiCmt!commenttext), " ", rsSiCmt!commenttext)

Call SPFFCRprintOrderLine(RTrim(cmt), Column2, True)

End Sub
Private Sub SPFFCRsizeLine_print(lengthunit As String)

End Sub
Private Sub SPFFCRproductLine_print()

'Call SPFFCRprintOrderLine(" ", column1, True)
Call SPFFCRprintOrderLine(" ", Column2, True)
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

'Call SPFFCRprintOrderLine(Format(rsSiDet!qty, "#######0.00"), column1, False)
Call SPFFCRprintOrderLine(SPFFCRsuppressdecimals(rsSiDet!qty), Column1, False)
Call SPFFCRprintOrderLine(Format(rsSiDet!SPGBP, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
'Call SPFFCRprintOrderLine(Format(rsSiDet!splinevalgbp, "#########0.00"), column7, False)
Call SPFFCRprintOrderLine(" ", Column7, False)
Call AlignRight(Format(rsSiDet!SPLineValGBP, "#########0.00"), 10)
Printer.Print Format(rsSiDet!SPLineValGBP, "#########0.00");

desc = Trim(UCase(rsSiDet!Desc1))
Call SPFFCRprintOrderLine(RTrim(desc), Column2, True)
If Not IsNull(rsSiDet!Desc2) Then
    Call SPFFCRprintOrderLine(RTrim(rsSiDet!Desc2), Column2, True)
End If
If Not IsNull(rsSiDet!Desc3) Then
    Call SPFFCRprintOrderLine(RTrim(rsSiDet!Desc3), Column2, True)
End If
'New plot numbers added on 06/01/2011 by SEJ
If Not IsNull(rsSiDet!Plot) Then
    Call SPFFCRprintOrderLine("Plot(s): " & RTrim(rsSiDet!Plot), Column2, True)
End If

Printer.FontBold = False
'Call SPFFCRprintOrderLine(" ", column2, True)

End Sub



Sub SPFFCRprintInternalLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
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

Sub SPFFCRsplit_text(temp As String, maxchars As Integer, startcolumn As Integer)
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
         Call SPFFCRprintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call SPFFCRprintInternalLine(PrintText, startcolumn, True)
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
         Call SPFFCRprintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call SPFFCRprintInternalLine(PrintText, startcolumn, True)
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
         Call SPFFCRprintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call SPFFCRprintInternalLine(PrintText, startcolumn, True)
     PrintText = gconstEmptyString
     Exit Sub
 End If
End Sub




