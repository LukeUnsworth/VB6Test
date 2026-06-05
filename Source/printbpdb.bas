Attribute VB_Name = "print_bpdb_routine"

Public Sub DebitPrint(invoice As String)

Dim boxwidth As Integer
Dim orderVolume As Currency
Dim prodCode_array(50) As String * 2
Dim productLineCount As Integer ' counts product lines on each order
Dim stor_letter As String * 1
Dim stor_productline As String
Dim stor_sizeline As Integer
Dim startDate As Date
Dim tot_sp, tot_bp, tot_special As Currency
Dim work_addr1 As String * 30
Dim work_addr2 As String * 30
Dim work_addr3 As String * 30
Dim work_addr4 As String * 30
Dim work_addr5 As String * 30
Dim work_postcode As String * 10
Dim X As Long
Dim Y As Long
Dim Y_height As Long
Dim y_bottom As Long
Dim FormalName As String, InformalName As String


' initialise credit note
Printer.Orientation = vbPRORPortrait
printHeadings = True
pageBottomBuffer = 1000
orderVolume = 0

this_invoice = invoice

' reset product lines counter for this order
productLineCount = 0

column1 = 440
column2 = 1100
column3 = 2200
column4 = 2850
column5 = 7000
column6 = 8110
column7 = 9870

' boxwidth is
boxwidth = 620

Screen.MousePointer = 11
InvRefString = ""

' get the supplier record into rsInvPCus
QSQL = "SELECT * FROM PM00200 WHERE vendorid='" + Trim(rsInvPh!supplier) + "'"
Set rsInvPCus = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
If rsInvPCus.EOF And rsInvPCus.BOF Then
    MsgBox "Cannot find supplier '" + Trim(rsInvPh!supplier) + "' for debit note '" + Trim(rsInvPh!intdocno) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

Call printDBHeader

Printer.EndDoc
Screen.MousePointer = 1

End Sub


Private Sub printDBHeader()

Dim address_indent As Integer
Dim chunk As Integer, InvDate As Date, InvVal As Currency, BrName As String
Dim dbnote As String

Printer.FontBold = False

Printer.CurrentX = 0

'Our ref
Printer.CurrentY = 950
times (13)
Printer.Print Tab(12); "Our Ref.:" + Trim(rsInvPd!orderno) + "/" + Trim(rsInvPh!creatdby)

' Debit Note Date

Printer.CurrentY = 1500
times (13)
Printer.Print Tab(12); Format(rsInvPh!invoicedate, "d mmmm yyyy")

' Supplier name & address to fit envelope
times (12)
address_indent = 2000
Printer.FontBold = True

Printer.CurrentY = address_indent

'Contact Name Here
'times (11)
'Printer.Print Tab(12); Trim(UCase(rsInvPCus!VENDNAME))
'address_indent = address_indent + 218
'Printer.CurrentY = address_indent

times (11)
Printer.Print Tab(12); Trim(UCase(rsInvPCus!VENDNAME))
address_indent = address_indent + 218
Printer.CurrentY = address_indent

With rsInvPCus
Printer.Print Tab(12); Trim(!VNDCNTCT)
address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.Print Tab(12); Trim(!ADDRESS1)
address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.Print Tab(12); Trim(!ADDRESS2)
address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.Print Tab(12); Trim(!CITY)
address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.Print Tab(12); Trim(!ZIPCODE)
End With
Printer.FontBold = False

Printer.CurrentY = 6000


'Get original invoice date and value
QSQL = "SELECT invoicedate,grossvalue FROM dbo_pihead WHERE supplrinvno='" + Trim(rsInvPd!debitref) + "'"
Set rspi = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
If rspi.BOF And rspi.EOF Then
' andy type 13 mismatch error on next 2 lines
    InvDate = "31/12/99"
    InvVal = "0"
Else
    InvDate = Format(rspi!invoicedate, "Short Date")
    InvVal = Str(Format(rspi!grossvalue, "###########0.00"))
End If

'Get User Name
QSQL = "SELECT username FROM SY01400 WHERE userid='" + DBUser + "'"
Set rsu = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
If rsu.BOF And rsu.EOF Then
    uname = ""
Else
    uname = rsu!UserName
End If

' Get branch name
QSQL = "SELECT name from dbo_branch WHERE branchcd='" + DBBranch + "'"
Set rsb = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
BrName = rsb!Name

'Dear so and so here

Printer.FontBold = True
Printer.FontUnderline = True
Printer.Print Tab(12); "YOUR INVOICE: " + Trim(rsInvPd!debitref) + " DATED:" + Str(InvDate) + " VALUE:£" + Str(InvVal)
Printer.Print ""
Printer.FontBold = False
Printer.FontUnderline = False
times (11)
Printer.FontUnderline = False
Printer.Print Tab(12); "We would be grateful if you could forward a credit note in respect of the above"
Printer.Print Tab(12); "mentioned invoice reference our " + Trim(BrName) + " branch."
Printer.Print ""

If IsNull(rsInvPh!notes) Then
    dbnote = ""
Else
    dbnote = rsInvPh!notes
End If

Call dbsplit_text(dbnote, 70, column1 + 500)

Printer.Print ""
Printer.Print Tab(12); "We attach a copy of the above mentioned invoice for your information and should you"
Printer.Print Tab(12); "have any queries please do not hesitate to contact me."
Printer.Print ""
Printer.Print Tab(12); "Your co-operation in dealing promptly with the above would be much appreciated and "
Printer.Print Tab(12); "will enable us to process your invoices for payment without further delay."
Printer.Print ""
Printer.Print Tab(12); "Yours sincerely"
Printer.Print ""
Printer.Print ""
Printer.Print ""
Printer.Print ""
Printer.FontBold = True
Printer.Print Tab(12); uname
Printer.FontBold = False

headings_end:

End Sub

Sub courier(howbig As Integer)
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

MsgBox "No courier font available"

f_u_ok:
Printer.FontSize = howbig
End Sub

Sub times(i)
Printer.FontName = "Times New Roman"
Printer.FontSize = i
End Sub

Private Sub printOrderLine(printText As String, ByVal startcolumn As Integer, LF As Boolean)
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
  Printer.Line (column2 - 50, 3900)-(column2 - 50, Printer.ScaleHeight - 600)
  Printer.Line (column3 - 50, 3900)-(column3 - 50, Printer.ScaleHeight - 600)
  Printer.Line (column4 - 50, 3900)-(column4 - 50, Printer.ScaleHeight - 600)
  Printer.Line (column5 - 50, 3900)-(column5 - 50, Printer.ScaleHeight - 600)
  Printer.Line (column6 - 50, 3900)-(column6 - 50, Printer.ScaleHeight - 600)
  Printer.Line (column7 - 50, 3900)-(column7 - 50, Printer.ScaleHeight - 600)
 End If
 times (14)
 Printer.CurrentX = 3600
 Printer.FontBold = True
 Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 150
 Printer.Print "CONTINUED ON NEXT PAGE"
 Printer.NewPage
 
 Call printDBHeader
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
 Printer.Print printText
Else
 Printer.Print printText;
End If

End Sub


Private Sub DBsizeLine_print(lengthunit As String)

Dim temp As String
Dim workText As String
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
 If rsPidet!lineqty = 0 Then GoTo sizeline_end
 
 
 Printer.FontSize = 11
  

If InStr(1, Str(rsPidet!lineqty), ".") > 0 Then
   temp = Format(rsPidet!lineqty, "#####0.000")
Else
  temp = Format(rsPidet!lineqty, "######0")
End If
 
 Call printOrderLine(BLANK, 20, False)
 
 Printer.CurrentX = column1 - 400
 For i = 0 To 9 - Len(temp)
  Printer.Print sp1;
 Next i
 Printer.Print LTrim(temp);
 Printer.FontSize = 10
 
 Printer.CurrentX = column2
  If UCase(Trim(rsPidet!lineunit)) = "PIECES" Then
    udesc = "pcs"
  Else
    udesc = rsPidet!lineunit
  End If
  If Len(RTrim(udesc)) < 5 Then Printer.Print " ";
  If Len(RTrim(udesc)) < 3 Then Printer.Print " ";
  Printer.Print RTrim(udesc);
 
QSQL = "select lengthunit FROM ordhead WHERE orderno='" + rsInvPd!fileno + "'"
Set rs33 = dbCM.OpenRecordset(QSQL, dbOpenSnapshot)
lengthunit = Trim(rs33!lengthunit)

If lengthunit = "in" Then
    lpunit = Chr(34)
Else
    lpunit = lengthunit
End If

Printer.CurrentX = column3
 If rsPidet!length <> 0 Then
  Printer.FontSize = 11
  Printer.Print Format(rsPidet!length, "######0") & lpunit;
  Printer.FontSize = 10
  Printer.Print " x ";
 End If

' WIDTH then THICKNESS
  If rsPidet!Width <> 0 Then
      Printer.FontSize = 11
      Printer.Print Format(rsPidet!Width, "######0") & lpunit;
      Printer.FontSize = 10
      Printer.Print " x ";
  End If
  If rsPidet!thickness <> 0 Then
      Printer.FontSize = 11
      Printer.Print Format(rsPidet!thickness, "######0") & lpunit;
      Printer.FontSize = 10
      Printer.Print " ";
  End If
  tmp = Printer.CurrentY

Printer.CurrentY = tmp
Printer.CurrentX = column5 - 500
Printer.FontSize = 11
'If Trim(rsPidet!per) = "ft3" Or Trim(rsPidet!per) = "m3" Or Trim(rsPidet!per) = "STD" Then
'    temp = Format(rsPidet!lineVolume, "0.000")
'    For i = 0 To 9 - Len(temp)
'        Printer.Print sp1;
'    Next i
'    Printer.Print LTrim(temp);
'End If

 
 Printer.CurrentY = tmp
 Printer.CurrentX = column6
 Printer.FontSize = 11
 
 If (1000 * rsPidet!bpsuppliercurrency) Mod 10 > 0 Then
    temp = Format(rsPidet!bpsuppliercurrency, "0.000")
 Else '(100 * !bpgbp) Mod 100 > 0 Then
    temp = Format(rsPidet!bpsuppliercurrency, "0.00")
 End If
 For i = 0 To 8 - Len(temp)
  Printer.Print sp1;
 Next i
 Printer.Print temp + "/";
 Printer.FontSize = 10
 
 Printer.Print RTrim(rsPidet!per)
   
Printer.CurrentX = column7
Printer.CurrentY = tmp
gg = Format(rsInvPd!netvalue, "########0.00")
Printer.Print AlignRight(gg, 10);
Printer.CurrentY = tmp
Printer.Print gg
sizeline_end:


End Sub
Private Sub DBproductLine_print()

Call printOrderLine(" ", column1, True)
Call printOrderLine(" ", column3, True)
Printer.FontBold = True
Printer.CurrentX = column3
tmp = Printer.CurrentY

If (InStr(1, InvRefString, Trim(rsInvPd!SupplrInvNo)) = 0) Or (InStr(1, InvRefString, Trim(rsInvPd!fileno)) = 0) Then
    Printer.Print "Your ref:" + Trim(rsInvPd!advicenote) + "  Invoice:" + Trim(rsInvPd!SupplrInvNo)
    Printer.CurrentX = column3
    Printer.Print "Our ref:" + Trim(rsInvPd!fileno)
    Printer.CurrentX = column3
    'Printer.CurrentY = tmp
    InvRefString = InvRefString + Trim(rsInvPd!SupplrInvNo) + Trim(rsInvPd!fileno)
End If

Desc = Trim(UCase(rsPidet!productdesc))

If Len(Desc) > 37 Then
    'Chopping processing
    Do While True
        If Len(Desc) < 38 Then
            Call printOrderLine(Trim(Desc), column3, True)
            Exit Do
        End If
        
        For X = 37 To 1 Step -1
            If Mid(Desc, X, 1) = " " Then
                Call printOrderLine(Trim(Mid(Desc, 1, X)), column3, True)
                Desc = Mid(Desc, X)
                Exit For
            End If
        Next X
    Loop
Else
    'Just print the thing
    Call printOrderLine(RTrim(Desc), column3, True)
End If

Printer.FontBold = False
Call printOrderLine(" ", column3, True)

End Sub





Sub printInternalLine(printText As String, ByVal startcolumn As Integer, LF As Boolean)
Dim stor_font As String
Dim stor_fontsize As Integer
Dim stor_fontbold As Boolean


' print the line
Printer.CurrentX = startcolumn
If LF Then
 Printer.Print printText
Else
 Printer.Print printText;
End If

End Sub

Sub dbsplit_text(temp As String, maxchars As Integer, startcolumn As Integer)
' this routine splits long strings over lines without hyphenation
Dim ii As Integer ' a counter that wont screw up anything else
Dim jj As Integer ' ditto


Dim s As Integer ' characters Still to be printed
Dim p As Integer ' current Posn in the string
s = Len(temp)
p = 1

printText = BLANK
line_loop:
 If s > maxchars Then
 
 ' WHOLE LINE TO PRINT UNLESS WE FIND A CRLF IN IT
   
   If Mid(temp, p + maxchars, 1) = sp1 Then
     ' OK to print maxchars unless we find a CR on the way
     For jj = 1 To maxchars
       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
         ' have found a CR so print line
         Call printInternalLine(printText, startcolumn, True)
         printText = BLANK
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         printText = printText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call printInternalLine(printText, startcolumn, True)
     printText = BLANK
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
   If Mid(temp, p + maxchars - ii, 1) = sp1 Then
     ' character p+maxchars-1 is a space so print up to it
     ' unless we find a CRLF on the way
     For jj = 1 To maxchars - ii
       If Asc(Mid(temp, p + jj - 1, 1)) = 13 Then
         ' have found a CR so print line
         Call printInternalLine(printText, startcolumn, True)
         printText = BLANK
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         printText = printText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call printInternalLine(printText, startcolumn, True)
     printText = BLANK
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
         Call printInternalLine(printText, startcolumn, True)
         printText = BLANK
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         printText = printText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call printInternalLine(printText, startcolumn, True)
     printText = BLANK
     Exit Sub
 End If
End Sub


