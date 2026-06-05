Attribute VB_Name = "print_bpdb_routines"
Public Sub DebitPrint(Invoice As String)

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

' initialise credit note
Printer.Orientation = vbPRORPortrait
printHeadings = True
pageBottomBuffer = 1000
orderVolume = 0

this_invoice = Invoice

' reset product lines counter for this order
productLineCount = 0

Column1 = 45
Column2 = 1100
Column3 = 2200
Column4 = 2850
Column5 = 7000
Column6 = 7830
Column7 = 9850

' boxwidth is
boxwidth = 620

Screen.MousePointer = 11
InvRefString = ""

' get the supplier record into rsInvPCus
qsql = "SELECT * FROM PM00200 WHERE vendorid='" + Trim(rsSiHead!Supplier) + "'"
Set rsInvPCus = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsInvPCus.EOF And rsInvPCus.BOF Then
    MsgBox "Cannot find supplier '" + Trim(rsSiHead!Supplier) + "' for debit note '" + Trim(rsSiHead!IntInvNo) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

' get the order header records into rsInvPOrd
Dim inclause As String, nx As Long
inclause = "("
nx = 1
rsSiDet.MoveFirst
Do While Not rsSiDet.EOF
    If nx = 1 Then
        inclause = inclause + "'" + Trim(rsSiDet!Orderno) + "'"
    Else
        If InStr(inclause, Trim(rsSiDet!Orderno)) = 0 Then
            inclause = inclause + ",'" + Trim(rsSiDet!Orderno) + "'"
        End If
    End If
    rsSiDet.MoveNext
    nx = nx + 1
Loop
inclause = inclause + ")"
qsql = "SELECT * FROM dbo_sop_header WHERE orderno IN " + inclause
Set rsInvPOrd = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsInvPOrd.BOF And rsInvPOrd.EOF Then
    MsgBox "Cannot find order header for order " + inclause + ". Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

rsInvPOrd.MoveLast
rsInvPOrd.MoveFirst

' get the branch address into rsBranch
Call getBranch(gstrBranchNumber)
'qsql = "SELECT * FROM dbo_branchNEW WHERE branchcd='" + gstrBranchNumber + "'"
'Set rsBranch = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If OK = False Then
    MsgBox "Cannot find branch record for branch '" + gstrBranchNumber + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

Call printDBHeader

'courier (10)

'**************************************************************************

product_loop:

Dim fileno As String, lineletter As Long
Dim totNet As Currency, totVat As Currency

totNet = 0
totVat = 0
rsSiDet.MoveFirst

fileno = rsSiDet!Orderno
lineletter = rsSiDet!Line


Do While Not rsSiDet.EOF
    DBproductLine_print
    rsSiDet.MoveNext
Loop

'*********************************************************

print_footer:
Helvetica (11)
Dim toty As Long
toty = Printer.ScaleHeight - 2100 '1600
toty = toty + 50

'GOODS
Printer.CurrentY = toty + 300
Printer.CurrentX = Column6 + 100 'Column5 + 1250
Printer.FontBold = True
Printer.Print "Goods:";
Printer.FontBold = False
'Printer.CurrentY = Printer.CurrentY - 40
Printer.CurrentX = Column7 + 300 '- 500
Printer.Print Format(rsSiHead!netValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(rsSiHead!netValue, "##,###,##0.00"), 12);

'VAT
Printer.CurrentY = toty + 600
Printer.CurrentX = Column6 + 100 'Column5 + 1250
Printer.FontBold = True
Printer.Print "VAT:";
Printer.FontBold = False
'Printer.CurrentY = Printer.CurrentY - 40
Printer.CurrentX = Column7 + 300 '- 500
Printer.Print Format(rsSiHead!TaxValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(rsSiHead!TaxValue, "##,###,##0.00"), 12);

'TOTAL
Printer.CurrentY = toty + 900
Printer.CurrentX = Column6 + 100 'Column5 + 1250
Printer.FontBold = True
Printer.Print "Total:";
Printer.FontBold = False
'Printer.CurrentY = Printer.CurrentY - 40
Printer.CurrentX = Column7 + 300 '- 500
Printer.Print Format(rsSiHead!GrossValue, "##,###,##0.00")
'Printer.Print AlignRight(Format(rsSiHead!GrossValue, "##,###,##0.00"), 12);

If PreprintedPaper Then GoTo finish_it

Call printFooterText(True, False, rsInvPOrd!customer, False)

finish_it:

Printer.EndDoc
Screen.MousePointer = 1

End Sub

Private Sub times(i)
Printer.FontName = "Times New Roman"
Printer.FontSize = i
End Sub
Private Sub printDBHeader()

Dim address_indent As Integer
Dim chunk As Integer

Helvetica (11)

'debit note number
Printer.CurrentY = 4218
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Debit Note No:";
Printer.FontBold = False
'Printer.CurrentY = Printer.CurrentY - 50
Printer.CurrentX = 8625 'Column5 + 1470
'times (13)
Printer.Print Trim(rsSiHead!IntInvNo)
'Printer.FontBold = False
Printer.Print

' Debit Note Date
Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Debit Note Date:";
Printer.FontBold = False
'Printer.CurrentY = Printer.CurrentY - 50
Printer.CurrentX = 8625 'Column5 + 1470
'times (13)
Printer.Print GetLongDate(rsSiHead!InvoiceDate) 'Format(rsSiHead!InvoiceDate, "d mmmm yyyy")
'Printer.FontBold = False

chunk = 1250
' Invoice office address

With rsBranch

If Not PreprintedPaper Then Call PrintLogoNEW(rsBranch!branchcd, True, True)
'If Not PreprintedPaper Then Call PrintLogo(rsBranch!branchcd, True, False, True)
'If Not preprintedpaper Then Call logos.logo1(rsBranch!branchcd, Column5 + 1280, -60)

End With

'DEBIT NOTE
Helvetica (24)
Printer.FontBold = True
Printer.CurrentX = Column1 + 50
'Printer.CurrentX = 1030
Printer.CurrentY = 100
Printer.Print "DEBIT NOTE"
Printer.FontBold = False

' Supplier name & address to fit envelope
Helvetica (11)
address_indent = 1500
'Printer.FontBold = True

Printer.CurrentY = address_indent
Printer.Print
'times (11)
Printer.CurrentX = 1030
Printer.Print Trim(rsInvPCus!VENDNAME)
'address_indent = address_indent + 218
'Printer.CurrentY = address_indent

With rsInvPCus
    If Trim(llun(!VNDCNTCT)) <> "" Then
    Printer.CurrentX = 1030
    Printer.Print Trim(!VNDCNTCT)
    End If
    'address_indent = address_indent + 218
    'Printer.CurrentY = address_indent
    If Trim(llun(!ADDRESS1)) <> "" Then
    Printer.CurrentX = 1030
    Printer.Print Trim(!ADDRESS1)
    End If
    'address_indent = address_indent + 218
    'Printer.CurrentY = address_indent
    If Trim(llun(!ADDRESS2)) <> "" Then
    Printer.CurrentX = 1030
    Printer.Print Trim(!ADDRESS2)
    End If
    'address_indent = address_indent + 218
    'Printer.CurrentY = address_indent
    If Trim(llun(!City)) <> "" Then
    Printer.CurrentX = 1030
    Printer.Print Trim(!City)
    End If
    'address_indent = address_indent + 218
    'Printer.CurrentY = address_indent
    If Trim(llun(!ZIPCODE)) <> "" Then Printer.Print Tab(12); Trim(!ZIPCODE)
End With
'Printer.FontBold = False

' Column Headings and tram lines
Printer.CurrentX = 0
Printer.CurrentY = 6200
stor_currenty = Printer.CurrentY
'Printer.Line -Step(Printer.ScaleWidth, 0)

If Not printHeadings Then GoTo headings_end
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

'Printer.CurrentY = 6250
'Printer.CurrentX = column6 + 350
'Select Case Trim(rsSiHead!reason)
'Case Is = "P"   'Price Overcharge
'    Printer.Print "Overcharged"
'    Printer.CurrentX = column6 + 450
'    Printer.CurrentY = 6420
'    Printer.Print "by / per"
'Case Is = "M"   'Quantity Overcharge
'    Printer.Print "Price / per"
'Case Is = "Q"
'    Printer.CurrentX = column6 + 380
'    Printer.Print "Quality"
'    Printer.CurrentX = column6 + 320
'    Printer.CurrentY = 6420
'    Printer.Print "Rebate / per"
'Case Is = "E"
'    Printer.CurrentX = column6 + 380
'    Printer.Print "Extra"
'    Printer.CurrentX = column6 + 320
'    Printer.CurrentY = 6420
'    Printer.Print "Discount / per"
'Case Is = "N"
'    Printer.CurrentX = column6 + 380
'    Printer.Print "Returned"
'    Printer.CurrentX = column6 + 320
'    Printer.CurrentY = 6420
'    Printer.Print "Goods / per"
'End Select

' bottom line of headings
Printer.CurrentX = 0
Printer.CurrentY = Printer.CurrentY + 100
'Printer.Line -Step(Printer.ScaleWidth, 0)
stor_currenty = Printer.CurrentY
Printer.CurrentY = Printer.CurrentY + 100
Printer.FontBold = False

If Not IsNull(rsSiHead!notes) And Trim(rsSiHead!notes) <> "" Then
    Dim desc As String
    
    ' add 20/7/99 line space before comments
    Printer.Print

    'Printer.CurrentX = Column3
    desc = Trim(rsSiHead!notes)
    Printer.FontBold = True
    Call DBsplit_text(desc, 40, Column2 + 50)
    'Call DBsplit_text(desc, 40, 2200)
    Printer.FontBold = False
    
End If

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
 Helvetica (14)
 Printer.CurrentX = 3600
 Printer.FontBold = True
 Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
 Printer.Print "CONTINUED ON NEXT PAGE"
 Printer.NewPage
 
 Call printDBHeader
 Printer.Print
 Printer.CurrentX = 4700
 Helvetica (14)
 Printer.FontBold = True
 Printer.Print "CONTINUED"
 Printer.FontBold = False
 Printer.Print
 Printer.Font = stor_font
 Printer.FontSize = stor_fontsize
 Printer.FontBold = stor_fontbold
End If

Helvetica (10)
' print the line
Printer.CurrentX = startcolumn
If LF Then
 Printer.Print PrintText
Else
 Printer.Print PrintText;
End If

End Sub


Private Sub DBsizeLine_print(lengthunit As String)

Dim temp As String
Dim WorkText As String
Dim workQty As Currency
Dim workSP As Currency
Dim workPer As String
Dim workMargin As Currency
Dim workVolume As Currency

Dim lineSP As Currency
Dim lineMargin As Currency
Dim lineVolume As Currency

lengthunit = RTrim(lengthunit)
 
' from 17/4/98 dont print lines with zero qty
 If rsSiDet!lineqty = 0 Then GoTo sizeline_end
 
 
 Printer.FontSize = 11
  

If InStr(1, Str(rsSiDet!lineqty), ".") > 0 Then
   temp = Format(rsSiDet!lineqty, "#####0.000")
Else
  temp = Format(rsSiDet!lineqty, "######0")
End If
 
 Call printOrderLine(gconstEmptyString, 20, False)
 
 Printer.CurrentX = Column1 - 400
 For i = 0 To 9 - Len(temp)
  Printer.Print gconstOneSpace;
 Next i
 Printer.Print LTrim(temp);
 Printer.FontSize = 10
 
 Printer.CurrentX = Column2
  If UCase(Trim(rsSiDet!lineunit)) = "PIECES" Then
    udesc = "pcs"
  Else
    udesc = rsSiDet!lineunit
  End If
  If Len(RTrim(udesc)) < 5 Then Printer.Print " ";
  If Len(RTrim(udesc)) < 3 Then Printer.Print " ";
  Printer.Print RTrim(udesc);
 
qsql = "select lengthunit FROM ordhead WHERE orderno='" + rsSiDet!fileno + "'"
Set rs33 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
lengthunit = Trim(rs33!lengthunit)

If lengthunit = "in" Then
    lpunit = Chr(34)
Else
    lpunit = lengthunit
End If

Printer.CurrentX = Column3
 If rsSiDet!Length <> 0 Then
  Printer.FontSize = 11
  Printer.Print Format(rsSiDet!Length, "######0") & lpunit;
  Printer.FontSize = 10
  Printer.Print " x ";
 End If

' WIDTH then THICKNESS
  If rsSiDet!Width <> 0 Then
      Printer.FontSize = 11
      Printer.Print Format(rsSiDet!Width, "######0") & lpunit;
      Printer.FontSize = 10
      Printer.Print " x ";
  End If
  If rsSiDet!Thickness <> 0 Then
      Printer.FontSize = 11
      Printer.Print Format(rsSiDet!Thickness, "######0") & lpunit;
      Printer.FontSize = 10
      Printer.Print " ";
  End If
  tmp = Printer.CurrentY

Printer.CurrentY = tmp
Printer.CurrentX = Column5 - 500
Printer.FontSize = 11
'If Trim(rsSiDet!per) = "ft3" Or Trim(rsSiDet!per) = "m3" Or Trim(rsSiDet!per) = "STD" Then
'    temp = Format(rsSiDet!lineVolume, "0.000")
'    For i = 0 To 9 - Len(temp)
'        Printer.Print gconstOneSpace;
'    Next i
'    Printer.Print LTrim(temp);
'End If

 
 Printer.CurrentY = tmp
 Printer.CurrentX = Column6
 Printer.FontSize = 11
 
 If (1000 * rsSiDet!bpsuppliercurrency) Mod 10 > 0 Then
    temp = Format(rsSiDet!bpsuppliercurrency, "0.000")
 Else '(100 * !bpgbp) Mod 100 > 0 Then
    temp = Format(rsSiDet!bpsuppliercurrency, "0.00")
 End If
 For i = 0 To 8 - Len(temp)
  Printer.Print gconstOneSpace;
 Next i
 Printer.Print temp + "/";
 Printer.FontSize = 10
 
 Printer.Print RTrim(rsSiDet!Per)
   
Printer.CurrentX = Column7
Printer.CurrentY = tmp
gg = Format(rsSiDet!netValue, "########0.00")
Printer.Print AlignRight(gg, 10);
Printer.CurrentY = tmp
Printer.Print gg
sizeline_end:


End Sub
Private Sub DBproductLine_print()

Helvetica (10)

Call printOrderLine(" ", Column2, True)
Printer.CurrentX = Column2
tmp = Printer.CurrentY

If (InStr(1, InvRefString, Trim(rsSiDet!BuyersOrder)) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!Orderno)) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!coff_no)) = 0) Then
Printer.CurrentX = Column2 + 50
    If Not IsNull(rsSiDet!BuyersOrder) Then
    Printer.FontBold = True
    Printer.Print "Customer Ref: ";
    Printer.FontBold = False
    Printer.Print Trim(rsSiDet!BuyersOrder)
    End If
Printer.CurrentX = Column2 + 50
Printer.FontBold = True
Printer.Print "Our Order No: ";
Printer.FontBold = False
Printer.Print Trim(rsSiDet!Orderno);
Printer.FontBold = True
Printer.Print ", Call-Off No: ";
Printer.FontBold = False
Printer.Print Trim(rsSiDet!coff_no)
Printer.CurrentX = Column2 + 50
'Printer.CurrentY = tmp
InvRefString = InvRefString + IIf(IsNull(rsSiDet!BuyersOrder), "", Trim(rsSiDet!BuyersOrder)) + Trim(rsSiDet!Orderno) + Trim(rsSiDet!coff_no)
Printer.Print
End If

'QUANTITY
Call printOrderLine(suppressdecimals(rsSiDet!qty), Column1, False)

'DESCRIPTION 1
desc = Trim(UCase(rsSiDet!Desc1))
Call printOrderLine(RTrim(desc), Column2, False)

'PER
If rsSiDet!Goodslinevalgbp > rsSiDet!haullinevalgbp Then
Call printOrderLine(Format(rsSiDet!GoodsGBP + rsSiDet!BandGBP + rsSiDet!CraneGBP, "########0.00") + "/" + Trim(rsSiDet!BPper), Column6 + 100, False)
Else
    Call printOrderLine(Format(rsSiDet!HaulGBP, "########0.00") + "/" + Trim(rsSiDet!HaulPer), Column6 + 100, False)
End If

'AMOUNT
Call printOrderLine(" ", Column7 + 300, False)
TotLineVal = rsSiDet!Goodslinevalgbp + rsSiDet!bandlinevalgbp + rsSiDet!cranelinevalgbp + rsSiDet!haullinevalgbp
Printer.CurrentX = Column7 + 300
Printer.Print Format(TotLineVal, "##,###,##0.00")

'DESCRIPTIONS 2
If Trim(llun(rsSiDet!Desc2)) <> "" Then
Call printOrderLine(RTrim(rsSiDet!Desc2), Column2 + 50, True)
End If

'DESCRIPTIONS 3
If Trim(llun(rsSiDet!Desc3)) <> "" Then
Call printOrderLine(Trim(rsSiDet!Desc3), Column2 + 50, True)
End If

'PLOT NUMBERS (added on 06/01/2011 by SEJ)
If Trim(llun(rsSiDet!Plot)) <> "" Then
Call printOrderLine("Plot(s): " & Trim(rsSiDet!Plot), Column2 + 50, True)
End If

Printer.Print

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

Sub DBsplit_text(temp As String, maxchars As Integer, startcolumn As Integer)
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




