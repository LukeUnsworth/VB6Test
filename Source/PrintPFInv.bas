Attribute VB_Name = "print_pf_routines"
Public Sub PFInvoicePrint(Invoice As String)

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
pageBottomBuffer = 2250
orderVolume = 0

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


'If is_CopyInvoice Then GoTo Print_logo
'If PreprintedPaper Then GoTo logo_done
'Print_logo:
'Call logos.logo1(rsSiHead!branch, Column5 + 1280, -60)
'logo_done:

qsql = "SELECT * FROM dbo_pfsidet WHERE tminvoiceno='" + Invoice + "' order by seqno"
    Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSiDet.EOF And rsSiDet.BOF Then
        MsgBox "There are no lines on pro forma '" + Invoice + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
    End If
     
    rsSiDet.MoveLast
    rsSiDet.MoveFirst

' get the customer record into rscustomer
Call getCustomer(rsSiHead!customer)
'qsql = "SELECT * FROM RM00101 WHERE custnmbr='" + Trim(rsSiHead!customer) + "'"
'Set rscustomer = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'If rscustomer.EOF And rscustomer.BOF Then
If Not OK Then
    Response = MsgBox("CUSTOMER WARNING!" & Chr(10) & Chr(10) & "Cannot find customer " & Trim(rsSiHead!customer) & " for invoice " & Trim(rsSiHead!TMInvoiceNo) & "." & Chr(10) & Chr(10) & "Would you like to print it anyway?", vbQuestion + vbYesNo, "Please note....")
    If Response = vbNo Then
    Exit Sub
    End If
    'MsgBox "Cannot find customer '" + Trim(rsSiHead!customer) + "' for invoice '" + Trim(rsSiHead!InvoiceNo) + "'. Printing aborted", vbOKOnly, "Printing problem"
    'Exit Sub
End If

' get the customer's address record into rsInvPadr
If UCase(Trim(rsSiHead!invaddrcode)) <> gconstFROMHEADER Then
    qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(rsSiHead!customer) + "' AND " & _
        "adrscode='" + Trim(rsSiHead!invaddrcode) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.BOF And rsInvPAdr.EOF Then
        Response = MsgBox("INVOICE ADDRESS WARNING!" & Chr(10) & Chr(10) & "Cannot find address for customer " & Trim(rsSiHead!customer) & " address code " & Trim(rsSiHead!invaddrcode) & "." & Chr(10) & Chr(10) & "Would you like to print it anyway?", vbQuestion + vbYesNo, "Please note....")
        If Response = vbNo Then
        Exit Sub
        End If
        'MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!invaddrcode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        'Exit Sub
    End If
End If

' get the customer's delivery address record into rsInvPDadr
If UCase(Trim(rsSiHead!DelAddrCode)) <> gconstFROMHEADER Then
    qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(rsSiHead!customer) + "' AND " & _
        "adrscode='" + Trim(rsSiHead!DelAddrCode) + "'"
    Set rsInvPDadr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPDadr.BOF And rsInvPDadr.EOF Then
        Response = MsgBox("SITE ADDRESS WARNING!" & Chr(10) & Chr(10) & "Cannot find address for customer " & Trim(rsSiHead!customer) & " address code " & Trim(rsSiHead!DelAddrCode) & "." & Chr(10) & Chr(10) & "Would you like to print it anyway?", vbQuestion + vbYesNo, "Please note....")
        If Response = vbNo Then
        Exit Sub
        End If
        'MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        'Exit Sub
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

Call PFPrintInvoiceHeader

Helvetica (10)

'**************************************************************************

product_loop:

'Create recordset of comments to be printed in between sizelines
qsql = "SELECT * FROM dbo_pfsidetcmt WHERE tminvoiceno='" + Trim(rsSiHead!TMInvoiceNo) + "' " & _
    "ORDER BY seqno,commentno"
Set rsSiCmt = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiCmt.BOF And rsSiCmt.EOF Then
Else
    rsSiCmt.MoveLast
    rsSiCmt.MoveFirst
    'Check for comments for before sizelines
    If rsSiCmt!seqno = 0 Then
        Do While rsSiCmt!seqno = 0
            PFCommentLine_Print
            rsSiCmt.MoveNext
            If rsSiCmt.EOF Then Exit Do
        Loop
    End If
End If
    
rsSiDet.MoveFirst
Do While Not rsSiDet.EOF
    PFProductLine_Print
    If Not rsSiCmt.EOF Then
        If rsSiCmt!seqno = rsSiDet!seqno Then
            'There are comments for this line
            If Not rsSiCmt.EOF Then
                Do While rsSiCmt!seqno = rsSiDet!seqno
                    PFCommentLine_Print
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
If Not IsNull(rsSiHead!DiscPerc) Then
    If rsSiHead!DiscPerc > 0 Then
        qsql = "SELECT pymtrmid FROM RM00101 WHERE custnmbr='" + rsSiHead!customer + "'"
        Set rspymtrm = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rspymtrm.BOF And rspymtrm.EOF Then
            MsgBox "Can't find customer record for '" + rsSiHead!customer + "'. Printing aborted", vbOKOnly, "Printing Problem"
            Screen.MousePointer = 1
            Unload SPInvPost
            Exit Sub
        End If
        
        Dim InvDuedate As Date, PYMTRMID As String
        PYMTRMID = rspymtrm!PYMTRMID
                
        Select Case Trim(rspymtrm!PYMTRMID)
        Case "BOE60"
            InvDuedate = rsSiHead!TMInvoiceDate + 60
        Case "BOE75"
            InvDuedate = rsSiHead!TMInvoiceDate + 75
        Case "BOE90"
            InvDuedate = rsSiHead!TMInvoiceDate + 90
        Case "NETT30"
            InvDuedate = rsSiHead!TMInvoiceDate + 30
        Case "PBD"
            InvDuedate = rsSiHead!TMInvoiceDate
        Case "EOM_FOLLOWING", "EOM _FOLLOWING", "EOM FOLLOWING"
            Select Case Month(rsSiHead!TMInvoiceDate)
            Case 1, 3, 5, 7, 8, 10, 12
                ctmp = "31/" + Trim(Str(Month(rsSiHead!TMInvoiceDate))) + "/" + Trim(Str(Year(rsSiHead!TMInvoiceDate)))
                InvDuedate = DateAdd("m", 1, CDate(ctmp))
            Case 4, 6, 9, 11
                ctmp = "30/" + Trim(Str(Month(rsSiHead!TMInvoiceDate))) + "/" + Trim(Str(Year(rsSiHead!TMInvoiceDate)))
                InvDuedate = DateAdd("m", 1, CDate(ctmp))
                InvDuedate = "31/" + Str(Month(InvDuedate)) + Str(Year(InvDuedate))
            Case 2
                If Year(rsSiHead!TMInvoiceDate) Mod 4 <> 0 Then
                    ctmp = "28/" + Trim(Str(Month(rsSiHead!TMInvoiceDate))) + "/" + Trim(Str(Year(rsSiHead!TMInvoiceDate)))
                Else 'LEAP YEAR
                    ctmp = "29/" + Trim(Str(Month(rsSiHead!TMInvoiceDate))) + "/" + Trim(Str(Year(rsSiHead!TMInvoiceDate)))
                End If
                InvDuedate = "31/3/" + Trim(Str(Year(rsSiHead!TMInvoiceDate)))
                'SET IT TO LAST DAY OF MARCH
            Case Else
                ctmp = Now()
                InvDuedate = DateAdd("m", 1, CDate(ctmp))
            End Select
            
        Case Else
            InvDuedate = rsSiHead!TMInvoiceDate
        End Select
    End If
End If
Helvetica (11)
Dim toty As Long
toty = Printer.ScaleHeight - 2100
Printer.FontBold = True

Call GetCustomerVATNumber(Trim(rsSiHead!customer))
If OK Then
    If Trim(llun(rsVATNumber!Txrgnnum)) <> "" And Trim(LlunNo(rsSiHead!TaxValue)) = 0 Then
    PrintCustomersVATNo = True
    End If
End If

Printer.CurrentY = toty + 300
Printer.CurrentX = Column1 + 50 '4000
Printer.FontBold = True
Printer.Print "THIS IS NOT A VAT INVOICE";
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
Printer.Print Format(rsSiHead!netValue, "##,###,##0.00");
'Printer.Print AlignRight(Format(rsSiHead!netValue, "##,###,##0.00"), 12);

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


Printer.CurrentY = toty + 900
'Printer.CurrentX = Column1 + 50 '4000
'Printer.FontBold = True
'Printer.Print "Payments made by credit card are subject to a 2% administration charge";

If PrintCustomersVATNo = False Then
Printer.CurrentX = Column6 + 100
Printer.Print "Total:";
Else
    Printer.CurrentX = Column6 - 750
    Printer.Print "Total:";
End If
Printer.FontBold = False
Printer.CurrentX = Column7 + 300 '- 500
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print Format(rsSiHead!GrossValue, "##,###,##0.00");
'Printer.Print AlignRight(Format(rsSiHead!GrossValue, "##,###,##0.00"), 12);

Printer.FontBold = False

If Not IsNull(rsSiHead!DiscPerc) Then
    If rsSiHead!DiscPerc > 0 Then
        Printer.CurrentY = toty + 1200
        Printer.CurrentX = Column5 - 1100
        Helvetica (10)
        Printer.Print "You may deduct Settlement Discount of";
        Printer.CurrentX = Column7 - 500
        Printer.CurrentY = Printer.CurrentY - 40
        Helvetica (11)
        Printer.Print AlignRight(Format((rsSiHead!netValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "#,###,###,##0.00"), 12);
        'Printer.Print Format((rsSiHead!NetValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "#,###,###,##0.00")
        Printer.CurrentY = toty + 1500
        cy = Printer.CurrentY
        Printer.CurrentX = Column5 + 1000
        Helvetica (10)
        Printer.Print "if paid before:"
        Printer.CurrentX = Column7 - 150
        Printer.CurrentY = cy
        Helvetica (11)
        Printer.Print InvDuedate
    End If
End If

' Tax point date
Printer.CurrentX = Column1
Printer.CurrentY = toty + 300
Helvetica (10)
'Printer.FontBold = True
'Printer.Print "Tax Point Date : ";
'Printer.CurrentX = Column1 + 1570
'Printer.Print Format(rsSiHead!TMInvoiceDate, "d mmmm yyyy");
Printer.Print
Printer.FontBold = False

' is footer text required ?

' never required for copy invoices
If is_CopyInvoice Then GoTo finish_it
' not required if preprinted paper being used
If PreprintedPaper Then GoTo finish_it

Call printFooterText(False, True, rsSiHead!customer, False)

finish_it:

Printer.EndDoc
Screen.MousePointer = 1

End Sub


Private Sub PFPrintInvoiceHeader()

Dim address_indent As Integer
Dim chunk As Integer
chunk = 1250
' Invoice office address


If is_CopyInvoice Then GoTo Print_logo
If PreprintedPaper Then GoTo logo_done
Print_logo:
Call PrintLogoNEW(rsBranch!branchcd, True, True)
'Call PrintLogo(rsBranch!branchcd, True, False, True)
'Call logos.logo1(rsBranch!branchcd, Column5 + 1280, -60)
logo_done:

Helvetica (24)
Printer.FontBold = True

' INVOICE
Printer.CurrentX = Column1 + 50 '1030
Printer.CurrentY = 100
Printer.Print "PRO FORMA INVOICE"
'Printer.FontBold = False

'COPY
If is_CopyInvoice = True Then
'Printer.FontBold = True
'Printer.CurrentX = Column5 - 2050
'Printer.CurrentY = 2900
Printer.Print "  (COPY)" '"COPY"
'Printer.FontBold = False
End If

Printer.FontBold = False

' Customer name & address to fit envelope
Helvetica (11)
address_indent = 1500
'Printer.FontBold = True

Printer.CurrentY = address_indent
Printer.Print Tab(12); Trim(UCase(llun(rsCustomer!custname)))
address_indent = address_indent + 218
Printer.CurrentY = address_indent

If UCase(Trim(rsSiHead!invaddrcode)) = gconstFROMHEADER Then
    'Print address from sop_header
    qsql = "SELECT invadd1,invadd2,invadd3,invadd4,invadd5,invpostcode FROM dbo_sop_header" & _
        " WHERE orderno='" + Trim(rsSiDet!Orderno) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.EOF And rsInvPAdr.BOF Then
        MsgBox "Cannot find order header for order number " + Trim(rsSiDet!Orderno), vbOKOnly, "Missing Data"
    Else
        With rsInvPAdr
        Printer.Print Tab(12); Trim(!invadd2)
        address_indent = address_indent + 218
        Printer.CurrentY = address_indent
        Printer.Print Tab(12); Trim(!invadd3)
        address_indent = address_indent + 218
        Printer.CurrentY = address_indent
        Printer.Print Tab(12); Trim(!invadd4)
        address_indent = address_indent + 218
        Printer.CurrentY = address_indent
        Printer.Print Tab(12); Trim(!invadd5) + " " + Trim(!invpostcode)
        End With
    End If
Else
    'Use Dynamics address
    With rsInvPAdr
    Printer.Print Tab(12); Trim(llun(!CNTCPRSN))
    address_indent = address_indent + 218
    Printer.CurrentY = address_indent
    Printer.Print Tab(12); Trim(llun(!ADDRESS1))
    address_indent = address_indent + 218
    Printer.CurrentY = address_indent
    Printer.Print Tab(12); Trim(llun(!ADDRESS2))
    address_indent = address_indent + 218
    Printer.CurrentY = address_indent
    Printer.Print Tab(12); Trim(llun(!City))
    address_indent = address_indent + 218
    Printer.CurrentY = address_indent
    Printer.Print Tab(12); Trim(llun(!Zip))
    End With
End If
Printer.FontBold = False

Helvetica (11)
Printer.CurrentY = 4218

Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Invoice Number:";
Printer.FontBold = False
Printer.CurrentX = 8625 'Column5 + chunk
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print Trim(this_invoice)
Printer.Print

Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Delivery Date:";
Printer.FontBold = False
Printer.CurrentX = 8625 'Column5 + chunk
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print GetLongDate(rsSiHead!DeliveryDate) 'Format(rsSiHead!DeliveryDate, "d mmmm yyyy");
Printer.Print

Printer.CurrentX = Column5 - 200
Printer.FontBold = True
Printer.Print "Advice Note:";
Printer.FontBold = False
Printer.CurrentX = 8625 'Column5 + chunk
'Printer.CurrentY = Printer.CurrentY - 40
Printer.Print UCase(Trim(rsSiHead!AdviceNote))
'Printer.Print

' Delivery name and address, Trigger Date, Invoice + Advice Note
address_indent = 4000
Printer.CurrentY = address_indent
Printer.FontBold = True
Printer.CurrentX = 1082
Printer.Print "Site Address:"
'Printer.Print Tab(12); "Site Address:"
Printer.FontBold = False

address_indent = address_indent + 218
Printer.CurrentY = address_indent
Printer.Print Tab(12); Trim(UCase(llun(rsCustomer!custname)))

address_indent = address_indent + 218
Printer.CurrentY = address_indent
If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
    'Print address from sop_header or quotes_header
    If Left(rsSiDet!Orderno, 1) = "Q" Then
    qsql = "SELECT SiteAddress,SiteAddress1,SiteAddress2,SiteAddress3,SiteAddress4,SitePostcode FROM dbo_QuoteHeaders" & _
        " WHERE QUoteNo = '" + Trim(rsSiDet!Orderno) + "'"
    Else
    qsql = "SELECT siteadd1,siteadd2,siteadd3,siteadd4,siteadd5,sitepostcode FROM dbo_sop_header" & _
        " WHERE orderno='" + Trim(rsSiDet!Orderno) + "'"
    End If
    'MsgBox qsql
    Set rsInvPDadr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPDadr.BOF And rsInvPDadr.EOF Then
        MsgBox "Cannot find order number " + Trim(Str(rsSiDet!Orderno)), vbOKOnly, "Missing Data"
    End If
End If

With rsInvPDadr
If rsInvPDadr.BOF And rsInvPAdr.EOF Then
Else
    If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
        If Left(rsSiDet!Orderno, 1) = "Q" Then
            Printer.Print Tab(12); Trim(!SiteAddress2)
        Else
            Printer.Print Tab(12); Trim(!siteadd2)
        End If
    Else
        Printer.Print Tab(12); Trim(!CNTCPRSN)
    End If
End If

address_indent = address_indent + 218
Printer.CurrentY = address_indent
If rsInvPDadr.BOF And rsInvPAdr.EOF Then
Else
    If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
        If Left(rsSiDet!Orderno, 1) = "Q" Then
            Printer.Print Tab(12); Trim(!SiteAddress3)
        Else
            Printer.Print Tab(12); Trim(!siteadd3)
        End If
    Else
        Printer.Print Tab(12); Trim(!ADDRESS1)
    End If
End If

address_indent = address_indent + 218
Printer.CurrentY = address_indent
If rsInvPDadr.BOF And rsInvPAdr.EOF Then
Else
    If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
        If Left(rsSiDet!Orderno, 1) = "Q" Then
            Printer.Print Tab(12); Trim(!SiteAddress4)
        Else
            Printer.Print Tab(12); Trim(!siteadd4)
        End If
    Else
        Printer.Print Tab(12); Trim(!ADDRESS2)
    End If
End If

address_indent = address_indent + 218
Printer.CurrentY = address_indent
If rsInvPDadr.BOF And rsInvPAdr.EOF Then
Else
    If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
        If Left(rsSiDet!Orderno, 1) = "Q" Then
        Else
            Printer.Print Tab(12); Trim(!siteadd5)
        End If
    Else
        Printer.Print Tab(12); Trim(!City)
    End If
End If

address_indent = address_indent + 218
Printer.CurrentY = address_indent
If rsInvPDadr.BOF And rsInvPAdr.EOF Then
Else
    If UCase(Trim(rsSiHead!DelAddrCode)) = gconstFROMHEADER Then
        Printer.Print Tab(12); Trim(!sitepostcode)
    Else
        Printer.Print Tab(12); Trim(!Zip)
    End If
End If
End With
Printer.FontBold = False


' Column Headings
Printer.CurrentX = 0
Printer.CurrentY = 6200
stor_currenty = Printer.CurrentY

If Not printHeadings Then GoTo headings_end
Printer.FontBold = True
'Printer.CurrentY = 6400 '6250
Helvetica (10)
'Printer.CurrentX = Column1 + 50
'Printer.Print "";
Printer.CurrentX = Column1 + 50
'Printer.CurrentY = 6400
Printer.Print "Quantity";
'Printer.CurrentY = 5250
'Printer.CurrentX = Column2 + 50
'Printer.Print "";
'Printer.CurrentX = Column2 + 50
'Printer.CurrentY = 6400
'Printer.Print "";

Printer.CurrentX = Column2 + 50 'Column3 + 600
'Printer.CurrentY = 6400
Printer.Print "Size / Specification"

Printer.CurrentX = Column6 + 100 'Column5 + chunk
'Printer.CurrentY = 6400
'if rsInvPOrd!bpcurrency = "GBP" Then
 Printer.Print "Price(£) / Per";
'Else
' Printer.Print rsInvPOrd!bpcurrency & " Price Per";
'End If

'Printer.CurrentY = 6400
Printer.CurrentX = Column7 + 300
Printer.Print "Amount"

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
Printer.FontBold = False

'Printer.Print

headings_end:

End Sub

Sub PFCourier(howbig As Integer)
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

Sub PF_Times(i)
Printer.FontName = "PF_Times New Roman"
Printer.FontSize = i
End Sub

Private Sub PFPrintOrderLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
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
 PF_Times (14)
 Printer.CurrentX = 3600
 Printer.FontBold = True
 Printer.CurrentY = Printer.ScaleHeight - pageBottomBuffer + 250
 Printer.Print "CONTINUED ON NEXT PAGE"
 Printer.NewPage
 
 Call PFPrintInvoiceHeader
 Printer.Print
 Printer.CurrentX = 4700
 PF_Times (14)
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

Private Sub PFCommentLine_Print()

Printer.FontBold = False

cmt = IIf(IsNull(rsSiCmt!commenttext), " ", rsSiCmt!commenttext)

Printer.Print
Call PFPrintOrderLine(RTrim(cmt), Column2, True)

End Sub
Private Sub PF_SizeLine_Print(lengthunit As String)

End Sub
Private Sub PFProductLine_Print()

'Call PFPrintOrderLine(" ", Column2, True)
'Printer.FontBold = True
'Printer.CurrentX = Column2
tmp = Printer.CurrentY

If (InStr(1, InvRefString, Trim(rsSiDet!BuyersOrder)) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!Orderno)) = 0) Then
    Printer.CurrentX = Column2 + 50
    Printer.FontBold = True
    Printer.Print "Your Ref: ";
    Printer.FontBold = False
    Printer.Print Trim(rsSiDet!BuyersOrder)
    Printer.CurrentX = Column2 + 50
    Printer.FontBold = True
    Printer.Print "Our Ref: ";
    Printer.FontBold = False
    Printer.Print Trim(rsSiDet!Orderno)
    'Printer.CurrentX = Column2 + 50
    'Printer.CurrentY = tmp
    InvRefString = InvRefString + Trim(rsSiDet!BuyersOrder) + Trim(rsSiDet!Orderno)
    Printer.Print
End If

Call PFPrintOrderLine(Format(rsSiDet!qty, "#######0.00"), Column1 + 50, False)
Call PFPrintOrderLine(Format(rsSiDet!SPGBP, "########0.00") + "/" + Trim(rsSiDet!Per), Column6 + 100, False)
Call PFPrintOrderLine(Format(rsSiDet!SPLineValGBP, "#########0.00"), Column7 + 300, False)

desc = Trim(llun(rsSiDet!Desc1))
Call PFPrintOrderLine(RTrim(desc), Column2 + 50, True)

If Len(Trim(llun(rsSiDet!Desc2))) > 0 Then
Call PFPrintOrderLine(RTrim(rsSiDet!Desc2), Column2 + 50, True)
End If

If Len(Trim(llun(rsSiDet!Desc3))) > 0 Then
Call PFPrintOrderLine(RTrim(rsSiDet!Desc3), Column2 + 50, True)
End If

'New plot numbers added on 06/01/2011 by SEJ
If Len(Trim(llun(rsSiDet!Plot))) > 0 Then
Call PFPrintOrderLine("Plot(s): " & RTrim(rsSiDet!Plot), Column2 + 50, True)
End If

'Printer.FontBold = False
'Call PFPrintOrderLine(" ", column2, True)

End Sub



Sub PFPrintInternalLine(PrintText As String, ByVal startcolumn As Integer, LF As Boolean)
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

Sub PF_Split_Text(temp As String, maxchars As Integer, startcolumn As Integer)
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
         Call PFPrintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call PFPrintInternalLine(PrintText, startcolumn, True)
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
         Call PFPrintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call PFPrintInternalLine(PrintText, startcolumn, True)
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
         Call PFPrintInternalLine(PrintText, startcolumn, True)
         PrintText = gconstEmptyString
         ' next character will be an LF so ignore
         s = s - jj - 1
         p = p + jj + 1
         GoTo line_loop
       Else
         PrintText = PrintText & Mid(temp, p + jj - 1, 1)
       End If
     Next jj
     Call PFPrintInternalLine(PrintText, startcolumn, True)
     PrintText = gconstEmptyString
     Exit Sub
 End If
End Sub


