Attribute VB_Name = "print_ovc_letter"

Public Sub OVCL_DebitPrint(Invoice As String)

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
Dim FormalName As String, InformalName As String


' initialise credit note
Printer.Orientation = vbPRORPortrait
printHeadings = True
pageBottomBuffer = 1000
orderVolume = 0

this_invoice = Invoice

' reset product lines counter for this order
productLineCount = 0

Column1 = 440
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

' get the supplier record into rsInvPCus
qsql = "SELECT * FROM PM00200 WHERE vendorid='" + Trim(rsSiHead!Supplier) + "'"
Set rsInvPCus = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsInvPCus.EOF And rsInvPCus.BOF Then
    MsgBox "Cannot find supplier '" + Trim(rsSiHead!Supplier) + "' for debit note '" + Trim(rsSiHead!intdocno) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

'Get the supplier's remit address into rsRemitAdrs
qsql = "SELECT * FROM PM00300 WHERE vendorid='" + Trim(rsSiHead!Supplier) + "' AND " & _
    "adrscode='REMIT'"
Set rsRemitAdrs = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsRemitAdrs.EOF And rsRemitAdrs.BOF Then
    MsgBox "Cannot print debit note because supplier '" + Trim(rsSiHead!Supplier) + "' has no 'REMIT' address", vbOKOnly, "Missing Data"
    Exit Sub
End If

'Get contact record into rsContact
qsql = "SELECT * FROM dbo_bpcontacts WHERE supplier='" + Trim(rsSiHead!Supplier) + "'"
Set rscontacts = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rscontacts.EOF And rscontacts.BOF Then
    ContactFormalName = ""
    ContactInformalName = "Sir/Madam"
Else
    ContactFormalName = Trim(rscontacts!FormalName)
    ContactInformalName = Trim(rscontacts!InformalName)
End If
Call OVCL_PrintDBHeader

Printer.EndDoc
Screen.MousePointer = 1

End Sub


Private Sub OVCL_PrintDBHeader()

Dim address_indent As Integer
Dim chunk As Integer, InvDate As Date, InvVal As Currency, BrName As String
Dim dbnote As String
Dim LMargin As Long

Printer.FontBold = False

Printer.CurrentX = 0

Helvetica (11)
Printer.Print " "
LMargin = Column1 + 500

Call PrintLogoNEW("", True, True)

'Our ref
Printer.CurrentY = 950 + 500
Printer.CurrentX = LMargin
Printer.Print "Our Ref : " + Trim(rsSiDet!Orderno) + "/" + Trim(rsSiHead!CreatdBy) + "/" + Trim(rsSiHead!IntInvNo)

'Printer.FontBold = True
Call fold_marks

' Supplier name & address to fit envelope
address_indent = 1900
'Printer.FontBold = True

Printer.CurrentY = address_indent
Printer.CurrentX = LMargin

'Contact Name Here
'OVCL_times (11)
'Printer.Print Tab(12); Trim(UCase(rsInvPCus!VENDNAME))
'address_indent = address_indent + 218
'Printer.CurrentY = address_indent

Printer.Print Trim(ContactFormalName)

address_indent = address_indent + 218
Printer.CurrentX = LMargin
Printer.CurrentY = address_indent
Printer.Print Trim(UCase(rsInvPCus!VENDNAME))

address_indent = address_indent + 218
Printer.CurrentX = LMargin
Printer.CurrentY = address_indent
Printer.Print Trim(rsRemitAdrs!VNDCNTCT)

address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.CurrentX = LMargin
Printer.Print Trim(rsRemitAdrs!ADDRESS1)

address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.CurrentX = LMargin
Printer.Print Trim(rsRemitAdrs!ADDRESS2)

address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.CurrentX = LMargin
Printer.Print Trim(rsRemitAdrs!City)

address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.CurrentX = LMargin
Printer.Print Trim(rsRemitAdrs!ZIPCODE)

' Debit Note Date
Printer.CurrentY = 4200
Printer.CurrentX = LMargin
'Printer.FontBold = False
Printer.Print Format(rsSiHead!InvoiceDate, "d mmmm yyyy")

Printer.Print
Printer.Print

Printer.CurrentX = LMargin
'Printer.FontBold = True
Printer.Print "Dear " + Trim(ContactInformalName) + ","
Printer.FontBold = False
Printer.Print

'Get original invoice date and value
qsql = "SELECT invoicedate,grossvalue FROM dbo_pihead WHERE supplrinvno='" + Trim(rsSiDet!DebitRef) + "'"
Set rspi = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rspi.BOF And rspi.EOF Then
' andy type 13 mismatch error on next 2 lines
    InvDate = "31/12/99"
    InvVal = "0"
Else
    InvDate = Format(rspi!InvoiceDate, gconstDDMMYYYY)
    InvVal = Str(Format(rspi!GrossValue, "###########0.00"))
End If

'Get User Name
qsql = "SELECT username FROM SY01400 WHERE userid='" + DBUser + "'"
Set rsu = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsu.BOF And rsu.EOF Then
    uname = ""
Else
    uname = rsu!UserName
End If

' Get branch name
qsql = "SELECT branchname from dbo_branchNEW WHERE branchcd='" + gstrBranchNumber + "'"
Set rsb = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
BrName = rsb!branchname

Printer.FontBold = True
Printer.FontUnderline = True
Printer.CurrentX = LMargin
Printer.Print "YOUR INVOICE : " + Trim(rsSiDet!DebitRef) + "    DATED : " + Format(InvDate, gconstDDMMYYYY) + "    VALUE : £" + Format(InvVal, "######,##0.00")
Printer.FontBold = False
Printer.FontUnderline = False
Printer.Print
Printer.Print

Printer.CurrentX = LMargin
Printer.Print "I would be grateful if you would forward a credit note in respect of the above mentioned invoice"
Printer.CurrentX = LMargin
Printer.Print "reference our " + Trim(BrName) + " branch."
Printer.Print
Printer.Print

If IsNull(rsSiHead!notes) Then
    dbnote = ""
Else
    dbnote = rsSiHead!notes
End If

Call OVCL_DBSplit_Text(dbnote, 90, Column1 + 500)
'Call OVCL_DBSplit_Text(dbnote, 60, Column1 + 500)

'Printer.Print
'Printer.CurrentX = LMargin
'Printer.Print "I attach a copy of the above mentioned invoice for your information and should you"
'Printer.CurrentX = LMargin
'Printer.Print "have any queries please do not hesitate to contact me."
Printer.Print
Printer.Print
Printer.CurrentX = LMargin
Printer.Print "Your co-operation in dealing promptly with the above would be much appreciated and will enable"
Printer.CurrentX = LMargin
Printer.Print "me to process your invoice for payment without further delay."
Printer.Print
Printer.Print
Printer.CurrentX = LMargin
Printer.Print "Yours sincerely"
Printer.Print ""
Printer.Print ""
Printer.Print ""
Printer.Print ""
Printer.Print ""
Printer.FontBold = True
Printer.CurrentX = LMargin
Printer.Print uname
Printer.FontBold = False

headings_end:

End Sub

Sub OVCL_courier(howbig As Integer)
For i = 0 To Printer.FontCount - 1
 If Printer.Fonts(i) = "OVCL_courier New" Then
  Printer.FontName = Printer.Fonts(i)
  GoTo f_u_ok
 End If
Next i
For i = 0 To Printer.FontCount - 1
 If Printer.Fonts(i) = "OVCL_courier (W1)" Then
  Printer.FontName = Printer.Fonts(i)
  GoTo f_u_ok
 End If
Next i
For i = 0 To Printer.FontCount - 1
 If Printer.Fonts(i) = "OVCL_courier" Then
  Printer.FontName = Printer.Fonts(i)
  GoTo f_u_ok
 End If
Next i

MsgBox "No OVCL_courier font available"

f_u_ok:
Printer.FontSize = howbig
End Sub

Sub OVCL_times(i)
Printer.FontName = "Times New Roman"
Printer.FontSize = i
End Sub

Private Sub OVCL_PrintOrderLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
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
 OVCL_times (14)
 Printer.CurrentX = 3600
 Printer.FontBold = True
 Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
 Printer.Print "CONTINUED ON NEXT PAGE"
 Printer.NewPage
 
 Call OVCL_PrintDBHeader
 Printer.Print
 Printer.CurrentX = 4700
 OVCL_times (14)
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


Private Sub OVCL_DBSizeline_print(lengthunit As String)

Dim temp As String

lengthunit = RTrim(lengthunit)
 
' from 17/4/98 dont print lines with zero qty
 If rsPiDet!lineqty = 0 Then GoTo sizeline_end
 
 
 Printer.FontSize = 11
  

If InStr(1, Str(rsPiDet!lineqty), ".") > 0 Then
   temp = Format(rsPiDet!lineqty, "#####0.000")
Else
  temp = Format(rsPiDet!lineqty, "######0")
End If
 
 Call OVCL_PrintOrderLine(gconstEmptyString, 20, False)
 
 Printer.CurrentX = Column1 - 400
 For i = 0 To 9 - Len(temp)
  Printer.Print gconstOneSpace;
 Next i
 Printer.Print LTrim(temp);
 Printer.FontSize = 10
 
 Printer.CurrentX = Column2
  If UCase(Trim(rsPiDet!lineunit)) = "PIECES" Then
    udesc = "pcs"
  Else
    udesc = rsPiDet!lineunit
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
 If rsPiDet!Length <> 0 Then
  Printer.FontSize = 11
  Printer.Print Format(rsPiDet!Length, "######0") & lpunit;
  Printer.FontSize = 10
  Printer.Print " x ";
 End If

' WIDTH then THICKNESS
  If rsPiDet!Width <> 0 Then
      Printer.FontSize = 11
      Printer.Print Format(rsPiDet!Width, "######0") & lpunit;
      Printer.FontSize = 10
      Printer.Print " x ";
  End If
  If rsPiDet!Thickness <> 0 Then
      Printer.FontSize = 11
      Printer.Print Format(rsPiDet!Thickness, "######0") & lpunit;
      Printer.FontSize = 10
      Printer.Print " ";
  End If
  tmp = Printer.CurrentY

Printer.CurrentY = tmp
Printer.CurrentX = Column5 - 500
Printer.FontSize = 11


 
 Printer.CurrentY = tmp
 Printer.CurrentX = Column6
 Printer.FontSize = 11
 
 If (1000 * rsPiDet!bpsuppliercurrency) Mod 10 > 0 Then
    temp = Format(rsPiDet!bpsuppliercurrency, "0.000")
 Else '(100 * !bpgbp) Mod 100 > 0 Then
    temp = Format(rsPiDet!bpsuppliercurrency, "0.00")
 End If
 For i = 0 To 8 - Len(temp)
  Printer.Print gconstOneSpace;
 Next i
 Printer.Print temp + "/";
 Printer.FontSize = 10
 
 Printer.Print RTrim(rsPiDet!Per)
   
Printer.CurrentX = Column7
Printer.CurrentY = tmp
gg = Format(rsSiDet!netValue, "########0.00")
Printer.Print AlignRight(gg, 10);
Printer.CurrentY = tmp
Printer.Print gg
sizeline_end:


End Sub
Private Sub OVCL_DBProductLine_print()

Call OVCL_PrintOrderLine(" ", Column1, True)
Call OVCL_PrintOrderLine(" ", Column3, True)
Printer.FontBold = True
Printer.CurrentX = Column3
tmp = Printer.CurrentY

If (InStr(1, InvRefString, Trim(rsSiDet!SupplrInvNo)) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!fileno)) = 0) Then
    Printer.Print "Your ref:" + Trim(rsSiDet!AdviceNote) + "  Invoice:" + Trim(rsSiDet!SupplrInvNo)
    Printer.CurrentX = Column3
    Printer.Print "Our ref:" + Trim(rsSiDet!fileno)
    Printer.CurrentX = Column3
    'Printer.CurrentY = tmp
    InvRefString = InvRefString + Trim(rsSiDet!SupplrInvNo) + Trim(rsSiDet!fileno)
End If

desc = Trim(UCase(rsPiDet!productdesc))

If Len(desc) > 37 Then
    'Chopping processing
    Do While True
        If Len(desc) < 38 Then
            Call OVCL_PrintOrderLine(Trim(desc), Column3, True)
            Exit Do
        End If
        
        'BINV/266
        For x = 37 To 1 Step -1
            If Mid(desc, x, 1) = " " Or Mid(desc, x, 1) = "," Or Mid(desc, x, 1) = ";" Then
                Call OVCL_PrintOrderLine(Trim(Mid(desc, 1, x)), Column3, True)
                desc = Mid(desc, x)
                Exit For
            End If
        Next x
        
        If x = 1 Then
            MsgBox "There is a comment line containing a load of junk on this invoice - it will be truncated"
            Call OVCL_PrintOrderLine(Trim(Mid(desc, 1, 37)), Column3, True)
            Exit Do
        End If
    Loop
Else
    'Just print the thing
    Call OVCL_PrintOrderLine(RTrim(desc), Column3, True)
End If

Printer.FontBold = False
Call OVCL_PrintOrderLine(" ", Column3, True)

End Sub





Sub OVCL_PrintInternalLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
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

Sub OVCL_DBSplit_Text(temp As String, maxchars As Integer, startcolumn As Integer)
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
         Call OVCL_PrintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call OVCL_PrintInternalLine(PrintText, startcolumn, True)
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
         Call OVCL_PrintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call OVCL_PrintInternalLine(PrintText, startcolumn, True)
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
         Call OVCL_PrintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call OVCL_PrintInternalLine(PrintText, startcolumn, True)
     PrintText = gconstEmptyString
     Exit Sub
 End If
End Sub





