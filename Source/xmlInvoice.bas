Attribute VB_Name = "xmlInvoice"
Public xmlInvoiceBatch As New MSXML2.DOMDocument60
Public xmlNewElement As IXMLDOMElement
Public xmlNode1 As IXMLDOMNode
Public xmlNode2 As IXMLDOMNode
Public xmlNode3 As IXMLDOMNode
Public xmlNode4 As IXMLDOMNode
Public xmlNode5 As IXMLDOMNode
Public xmlNode6 As IXMLDOMNode
Public xmlAttrib As IXMLDOMAttribute
Public Sub createXMLInvoice(InvoiceNumber As String)

' invoice header

Call getSiHead(InvoiceNumber)
If Not OK Then
    MsgBox "Cant find Invoice ", , "Ignoring " & InvoiceNumber
    Exit Sub
End If



'CHECK CUSTOMER - START ##################################################################################################################################################################
Dim rsCheckCustomer As ADODB.Recordset

Set rsCheckCustomer = New ADODB.Recordset
Set rsCheckCustomer.ActiveConnection = TMBConnection
qsql = "SELECT * FROM RM00101"
If Trim(gstrEDIGroupCode) = "GALLIF0001" Then
qsql = qsql & " WHERE (CPRCSTNM = 'GALLIF0001'"
qsql = qsql & " OR CPRCSTNM = 'GALLIF0011'"
'qsql = qsql & " OR CPRCSTNM = 'GALLIF0101'" 'Removed LOM 23/10/2020
qsql = qsql & " OR CPRCSTNM = 'LINDEN0001'"
qsql = qsql & " OR CPRCSTNM = 'LINDEN0701'"
'qsql = qsql & " OR CPRCSTNM = 'EVOLUT0001'" 'Removed LOM 23/10/2020
'qsql = qsql & " OR CPRCSTNM = 'WESTBR0001'" 'Removed LOM 23/10/2020
'qsql = qsql & " OR CUSTNMBR = 'LINDEN1331'"
'qsql = qsql & " OR CUSTNMBR = 'LINDEN0031'"
'qsql = qsql & " OR CUSTNMBR = 'LINDEN0937'"
'qsql = qsql & " OR CUSTNMBR = 'WESTBR0047'"
'qsql = qsql & " OR CUSTNMBR = 'LINDEN1412'" ' Removed LOM 31/07/2020
'qsql = qsql & " OR CUSTNMBR = 'DR4DEV0031'" 'Removed LOM 23/10/2020
'qsql = qsql & " OR CUSTNMBR = 'GATESH0115'" 'Removed LOM 23/10/2020
'qsql = qsql & " OR CUSTNMBR = 'EUROPA0021'" 'Removed LOM 23/10/2020
qsql = qsql & " OR CUSTNMBR = 'GRANGE0230'"
qsql = qsql & " OR CUSTNMBR = 'GALLIF0829')"
Else
    If Trim(gstrEDIGroupCode) = "CAREYP0001" Then
    qsql = qsql & " WHERE (CPRCSTNM = 'CAREYP0001'"
    qsql = qsql & " OR CPRCSTNM = 'MAXPLA0001')"
    Else
        If Trim(gstrEDIGroupCode) = "GLADED0001" Then
        qsql = qsql & " WHERE (CPRCSTNM = 'GLADED0301'"
        qsql = qsql & " OR CPRCSTNM = 'GLADED0901'"
        qsql = qsql & " OR CPRCSTNM = 'BETTHO0601')"
        Else
            If Trim(gstrEDIGroupCode) = "KIERGR0001" Then
            qsql = qsql & " WHERE (CPRCSTNM = 'KIERGR0001'"
            'qsql = qsql & " OR CPRCSTNM = 'KIERLI0001'"
            qsql = qsql & " OR CPRCSTNM = 'KIERRE0231'"
            qsql = qsql & " OR CPRCSTNM = 'KIERSU0001')"
            Else
                If Trim(gstrEDIGroupCode) = "SISKJO0001" Then
                qsql = qsql & " WHERE (CPRCSTNM = 'SISKJO0001'"
                qsql = qsql & " OR CPRCSTNM = 'SISKJO0122'"
                qsql = qsql & " OR CPRCSTNM = 'SISKJO0012'"
                qsql = qsql & " OR CPRCSTNM = 'SISKJO0014'"
                qsql = qsql & " OR CPRCSTNM = 'SISKJO0015'"
                qsql = qsql & " OR CPRCSTNM = 'SISKJO0152'"
                qsql = qsql & " OR CPRCSTNM = 'SISKJO0036'"
                qsql = qsql & " OR CPRCSTNM = 'SISKJO0118')"
                Else
                    If Trim(gstrEDIGroupCode) = "MORGAN0001" Then
                    qsql = qsql & " WHERE (CPRCSTNM = 'MORGAN1322'"
                    qsql = qsql & " OR CPRCSTNM = 'MORGAN1336')"
                    Else
                        If Trim(gstrEDIGroupCode) = "DENBUR0001" Then
                        qsql = qsql & " WHERE (CPRCSTNM = 'DENBUR0001'"
                        qsql = qsql & " OR CPRCSTNM = 'DENBUR0031')"
                        Else
                            If Trim(gstrEDIGroupCode) = "GRANTS0001" Then
                            qsql = qsql & " WHERE (CPRCSTNM = 'GRANTS0027'"
                            qsql = qsql & " OR CPRCSTNM = 'GRANTS0127')"
                            Else
                                qsql = qsql & " WHERE CPRCSTNM = '" & gstrEDIGroupCode & "'"
                            End If
                        End If
                    End If
                End If
            End If
        End If
    End If
End If


qsql = qsql & " AND CUSTNMBR = '" & Trim(rsSiHead!customer) & "'"
rsCheckCustomer.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsCheckCustomer.EOF And rsCheckCustomer.BOF Then
MsgBox "MAJOR CUSTOMER ERROR!" & Chr(10) & Chr(10) & "Ignoring " & InvoiceNumber, vbCritical, "Please note...."
Exit Sub
End If
'CHECK CUSTOMER - END ####################################################################################################################################################################



' we only allow one VAT rate per batch
If gcurBatchInvoiceTaxRate = -1 Then
    ' first invoice in the batch
    gcurBatchInvoiceTaxRate = rsSiHead!TxDtlPerc
Else
    ' subsequent invoices must match VAT rate
    If gcurBatchInvoiceTaxRate <> rsSiHead!TxDtlPerc Then
        ' ignore this invoice
        MsgBox "Invoice " & InvoiceNumber & " has VAT Rate " & rsSiHead!TxDtlPerc, , "Please rerun to produce another batch at this rate"
        GoTo invoice_exit
    End If
End If

' invoice lines

Call getSiDet(InvoiceNumber, "")

' order header

Call getOrderHeader(rsSiDet!Orderno)
If Not OK Then
    MsgBox "Cannot find order header '" + Trim(rsSiDet!Orderno), vbOKOnly, "Problem"
    Exit Sub
End If

' customer statement address

Call getCustomer(rsSiHead!customer)
If Not OK Then
  MsgBox "Cannot find customer '" + Trim(rsSiHead!customer) + "' for invoice '" + Trim(rsSiHead!InvoiceNo), vbOKOnly, "Problem"
  Exit Sub
End If

' set site/delivery address into gstrsite variables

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
            ' get a real Dynamics delivery address into rscustaddr
            ' get_cusAddress also sets gstrsite2 etc but gstrsite1 is unchanged
            Call get_custAddress(!cust_code, Trim(!DelAddrCode))
            If Not OK Then
                MsgBox "Cannot find address for customer '" + Trim(!cust_code) + "' address code '" + Trim(!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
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
     ' gstrsite1,gstrsite2 etc have all been set in getOrderHeader
  Else
     ' get a real Dynamics delivery address into rscustaddr
     ' get_cusAddress also sets gstrsite2 etc but gstrsite1 is unchanged
     Call get_custAddress(Trim(rsSiHead!customer), Trim(rsSiHead!DelAddrCode))
     If Not OK Then
        MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
     End If
  End If


have_site_address:

' get the customer's invoice address into rsInvPadr
' cant use getcustaddr becuase this will reset gstrsite2 etc

If UCase(Trim(rsSiHead!invaddrcode)) <> gconstFROMHEADER Then
    ' invaddrcode= FROMHEADER has not been set since 2001
    ' STATEMENT and all valid addresses appear in RM00102
    qsql = "SELECT * FROM RM00102 WHERE custnmbr='" + Trim(rsSiHead!customer) + "' AND " & _
        "adrscode='" + Trim(rsSiHead!invaddrcode) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.BOF And rsInvPAdr.EOF Then
        MsgBox "Cannot find address for customer '" + Trim(rsSiHead!customer) + "' address code '" + Trim(rsSiHead!invaddrcode) + "'. Printing aborted", vbOKOnly, "Printing problem"
        Exit Sub
    End If
End If

' get TM branch address into rsBranch

Call getBranch(rsSiHead!branch)
If Not OK Then
    MsgBox "Cannot find branch record for branch '" + Trim(rsSiHead!branch), vbOKOnly, "Problem"
    Exit Sub
End If

' all records read OK, create xml

gintLineCount = 0
totNet = 0
        
Call createXMLInvoiceHeader(InvoiceNumber)

Do Until rsSiDet.EOF

    gintLineCount = gintLineCount + 1
    Call createXMLInvoiceLine(InvoiceNumber)
        
rsSiDet.MoveNext
Loop

Call createXMLInvoiceFooter(InvoiceNumber)

' add invoice totals to batch totals

' calculate settlement discount for this invoice
gcurWork = Format((rsSiHead!netValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "#########0.00")

' add this invoice to batch totals
gcurBatchInvoiceCount = gcurBatchInvoiceCount + 1
gcurBatchInvoiceNet = gcurBatchInvoiceNet + rsSiHead!netValue
gcurBatchInvoiceSettlement = gcurBatchInvoiceSettlement + gcurWork
gcurBatchInvoiceVAT = gcurBatchInvoiceVAT + rsSiHead!TaxValue



invoice_exit:
End Sub
Public Sub createXMLInvoiceFooter(InvoiceNumber As String)
    Call createXMLindent2("TaxSubTotal", "")
        Call createXMLindent3("TaxRate", rsSiHead!TxDtlPerc)
         Call createXMLAttribute3("Code", "S")
        Call createXMLindent3("NumberOfLinesAtRate", Str(gintLineCount))
        Call createXMLindent3("TotalValueAtRate", "")
        Call createXMLindent3("TaxableValueAtRate", rsSiHead!netValue)
        Call createXMLindent3("TaxAtRate", rsSiHead!TaxValue)
        Call createXMLindent3("NetPaymentAtRate", rsSiHead!netValue + rsSiHead!TaxValue)
        Call createXMLindent3("GrossPaymentAtRate", rsSiHead!netValue + rsSiHead!TaxValue)
        Call createXMLindent3("TaxCurrency", "")
            Call createXMLindent4("Currency", "Pound Sterling")
             Call createXMLAttribute4("Code", "GBP")
    Call createXMLindent2("InvoiceTotal", "")
        Call createXMLindent3("NumberOfLines", Str(gintLineCount))
        Call createXMLindent3("NumberOfTaxRates", 1)
        Call createXMLindent3("LineValueTotal", rsSiHead!netValue)
        Call createXMLindent3("MiscCharges", 0)
        Call createXMLindent3("TaxableTotal", rsSiHead!netValue)
        Call createXMLindent3("TaxTotal", rsSiHead!TaxValue)
        Call createXMLindent3("NetPaymentTotal", rsSiHead!netValue + rsSiHead!TaxValue)
        Call createXMLindent3("GrossPaymentTotal", rsSiHead!netValue + rsSiHead!TaxValue)
        
         
End Sub
Public Sub createXMLAttribute4(Name As String, value As String)
Set xmlAttrib = xmlInvoiceBatch.createAttribute(Name)
xmlAttrib.Text = value
xmlNode4.Attributes.setNamedItem xmlAttrib
End Sub
Public Sub createXMLindent4(Nodename As String, Nodetext As String)

Set xmlNode4 = xmlInvoiceBatch.createElement(Nodename)
If Len(Nodetext) <> 0 Then xmlNode4.Text = Trim(Nodetext)
xmlNode3.appendChild xmlNode4

End Sub
Public Sub createXMLAttribute3(Name As String, value As String)
Set xmlAttrib = xmlInvoiceBatch.createAttribute(Name)
xmlAttrib.Text = value
xmlNode3.Attributes.setNamedItem xmlAttrib
End Sub
Public Sub createXMLindent3(Nodename As String, Nodetext As String)

Set xmlNode3 = xmlInvoiceBatch.createElement(Nodename)
If Len(Nodetext) <> 0 Then xmlNode3.Text = Trim(Nodetext)
xmlNode2.appendChild xmlNode3

End Sub
Public Sub createXMLInvoiceLine(InvoiceNumber As String)
With rsSiDet
        Call createXMLindent2("InvoiceLine", "")
         Call createXMLAttribute2("Action", "Add")
            Call createXMLindent3("LineNumber", !Line)
             Call createXMLAttribute3("Preserve", "true")
            Call createXMLindent3("InvoiceLineReferences", "")
                'If gstrEDISystemKey = "GALLIF0001" Then
                'Call createXMLindent4("DeliveryNoteNumber", "")
                'Call createXMLindent4("ThirdPartyDelNoteNo", !AdviceNote)
                'Else
                    Call createXMLindent4("DeliveryNoteNumber", !AdviceNote)
                'End If
            Call createXMLindent3("Product", "")
                
                ' 11/12/2014 ADD COINS/Lovell need a product code
                If Len(Trim(!prodcode)) > 0 Then
                    gstrWork = !prodcode
                ElseIf Len(Trim(!analysiscode)) > 0 Then
                    gstrWork = !analysiscode
                Else
                    gstrWork = "SPECIAL"
                End If
                
                Call createXMLindent4("SuppliersProductCode", gstrWork)
                'Call createXMLindent4("OtherProductCode", "EAN Number")
'                If gstrEDISystemKey = "KEEPMO0001" Then
                    'If Len(Trim(llun(!Plot))) > 0 Then
                    If Len(Trim(GetPlotFromOrder(rsSiDet!Orderno, rsSiDet!Line))) > 0 Then
                        Call createXMLindent4("Description", Trim(Trim(!Desc1) & " " & Trim(!Desc2) & " " & Trim(!Desc3) & " Plot: " & GetPlotFromOrder(!Orderno, !Line)))
                    Else
                        Call createXMLindent4("Description", Trim(Trim(!Desc1) & " " & Trim(!Desc2) & " " & Trim(!Desc3)))
                    End If
'                Else
'                    Call createXMLindent4("Description", Trim(Trim(!Desc1) & " " & Trim(!Desc2) & " " & Trim(!Desc3)))
'                End If
            Call createXMLindent3("Quantity", "")
             'Call createXMLAttribute3("UOMCode", "EACH")
                Call createXMLindent4("Amount", !qty)
            Call createXMLindent3("Price", "")
            
            
            
             Call createXMLAttribute3("UOMCode", SetBASDAPer(!Per))
                Call createXMLindent4("UnitPrice", !SPGBP)
            Call createXMLindent3("LineTax", "")
                Call createXMLindent4("TaxRate", rsSiHead!TxDtlPerc)
                 Call createXMLAttribute4("Code", "S")
            Call createXMLindent3("LineTotal", !SPLineValGBP)
            Call createXMLindent3("Delivery", "")
                Call createXMLindent4("Carrier", "")
                    Call createXMLindent5("CarrierReferences", "")
                        Call createXMLindent6("RegistrationNumber", "?????")
                    Call createXMLindent5("Party", "?????")
                Call createXMLindent4("ActualDeliveryDate", Format(rsSiHead!DeliveryDate, "yyyy-mm-dd"))
                    
                    
            totNet = totNet + !SPLineValGBP
                    
                    
                    
                    
End With
End Sub
Public Sub createXMLindent6(Nodename As String, Nodetext As String)

Set xmlNode6 = xmlInvoiceBatch.createElement(Nodename)
If Len(Nodetext) <> 0 Then xmlNode6.Text = Trim(Nodetext)
xmlNode5.appendChild xmlNode6

End Sub

Public Sub createXMLindent5(Nodename As String, Nodetext As String)

Set xmlNode5 = xmlInvoiceBatch.createElement(Nodename)
If Len(Nodetext) <> 0 Then xmlNode5.Text = Trim(Nodetext)
xmlNode4.appendChild xmlNode5

End Sub
Public Sub createXMLAttribute5(Name As String, value As String)
Set xmlAttrib = xmlInvoiceBatch.createAttribute(Name)
xmlAttrib.Text = value
xmlNode5.Attributes.setNamedItem xmlAttrib
End Sub
Public Function SetBASDAPer(TMUofM As String) As String

' converts a TM unit of measure to a BASDA unit of measure
' order corresponds to setup_per in SOP32

Select Case Trim(TMUofM)
    Case "each", "EACH", "Each"
        SetBASDAPer = "NMB"
    Case "10"
        SetBASDAPer = "DEC"
    Case "100"
        SetBASDAPer = "CEN"
    Case "1000"
        SetBASDAPer = "MIL"
    Case "pallet", "Pallet", "PALLET"
        SetBASDAPer = "NMB"
    Case "sqm"
        SetBASDAPer = "MTK"
    Case "tonne"
        SetBASDAPer = "TNE"
    Case "lnm", "metre", "mtrrun"
        SetBASDAPer = "MTR"
    Case "l/sum"
        SetBASDAPer = "NMB"
    Case "m3"
        SetBASDAPer = "MTQ"
    Case "100m"
        SetBASDAPer = "HMT"
    
    Case Else
        MsgBox TMUofM, , "Cant find unit of measure"
        SetBASDAPer = ""
End Select
End Function
'
Public Sub createXMLInvoiceHeader(InvoiceNumber As String)

Dim WorkBON As String

With rsSiHead

' create Invoice Header

Call createXMLindent1("Invoice", "")
    Call createXMLindent2("InvoiceHead", "")
    'Call createXMLAttribute2("Preserve", "true")
        Call createXMLindent3("Schema", "")
            Call createXMLindent4("Version", "3.00")
        Call createXMLindent3("Parameters", "")
            Call createXMLindent4("Language", "en_GB")
            Call createXMLindent4("DecimalSeparator", ".")
            Call createXMLindent4("Precision", "20.3")
        Call createXMLindent3("OriginatingSoftware", "")
            
            'If gstrEDISystemKey = "WILLMO0102" Then
            Call createXMLindent4("SoftwareManufacturer", "Taylor Maxwell & Co. Ltd")
'            Else
'                Call createXMLindent4("SoftwareManufacturer", "Taylor Maxwell")
'            End If
            
            Call createXMLindent4("SoftwareProduct", "Brick SOP")
            Call createXMLindent4("SoftwareVersion", rev_no)
        Call createXMLindent3("InvoiceType", "Commercial Invoice")
         Call createXMLAttribute3("Code", "KR")
        Call createXMLindent3("InvoiceCurrency", "")
            Call createXMLindent4("Currency", "Pound Sterling")
            Call createXMLAttribute4("Codelist", "ISO")
            Call createXMLAttribute4("Code", "GBP")
        Call createXMLindent3("Checksum", 9999)
    Call createXMLindent2("InvoiceReferences", "")
        Call createXMLindent3("ContractOrderReference", rsSiDet!Orderno)
        
        If gstrEDISystemKey = "GALLIF0001" Then
        WorkBON = ""
        WorkBON = Trim(rsSopHeadeR!buyers_order)
        WorkBON = Replace(WorkBON, " ", "")
        WorkBON = Replace(WorkBON, "/", "")
        WorkBON = Replace(WorkBON, "\", "")
        WorkBON = Left(WorkBON, 11) 'REQUESTED BY CHRISTINE DAVIS (03/01/2024) - TRADEX NOW EXCEPTS UP TO 11 CHARACTERS
        Call createXMLindent3("BuyersOrderNumber", WorkBON)
        Else
            Call createXMLindent3("BuyersOrderNumber", rsSopHeadeR!buyers_order)
        End If
        
        Call createXMLAttribute3("Preserve", "true")
        Call createXMLindent3("SuppliersInvoiceNumber", InvoiceNumber)
        Call createXMLAttribute3("Preserve", "true")

    'KEEPMAOT & LOVELL DATE CHANGE
    If gstrEDISystemKey = "KEEPMO0001" Then
    Call createXMLindent2("DeliveryDate", Format(!DeliveryDate, "yyyy-mm-dd"))
    Call createXMLindent2("InvoiceDate", Format(!TMInvoiceDate, "yyyy-mm-dd"))
    Else
        If Left(UCase(Trim(llun(rsSiHead!customer))), 6) = "LOVELL" Then
        Call createXMLindent2("InvoiceDate", Format(!TMInvoiceDate, "yyyy-mm-dd"))
        Call createXMLindent2("TaxPointDate", Format(!DeliveryDate, "yyyy-mm-dd"))
        Else
            Call createXMLindent2("InvoiceDate", Format(!DeliveryDate, "yyyy-mm-dd"))
            'Call createXMLindent2("InvoiceDate", Format(!TMInvoiceDate, "yyyy-mm-dd"))
            Call createXMLindent2("TaxPointDate", Format(!TMInvoiceDate, "yyyy-mm-dd"))
        End If
    End If
    
    Call createXMLindent2("Supplier", "")
        Call createXMLindent3("SupplierReferences", "")
            'GALLIFORD VENDOR ID REQUESTED BY THEM
            'If gstrEDISystemKey = "GALLIF0001" Then
            'Call createXMLindent4("VendorCode", "TAYLO27BRI")
            'End If
            Call createXMLindent4("TaxNumber", "433-7113-75")
        
        'If gstrEDISystemKey = "WILLMO0102" Then
        Call createXMLindent3("Party", "Taylor Maxwell & Co. Ltd")
'        Else
'            Call createXMLindent3("Party", "Taylor Maxwell")
'        End If
        
        Call createXMLindent3("Address", "")
            Call createXMLindent4("AddressLine", Trim(llun(rsBranch!addr1)))
            Call createXMLindent4("AddressLine", Trim(llun(rsBranch!addr2)))
            Call createXMLindent4("AddressLine", Trim(llun(rsBranch!addr3)))
            Call createXMLindent4("AddressLine", Trim(llun(rsBranch!addr4)))
            Call createXMLindent4("PostCode", Trim(llun(rsBranch!PostCode)))
            Call createXMLindent4("Country", "GB")
        Call createXMLindent3("Contact", "")
            Call createXMLindent4("Name", "HelpDesk")
            Call createXMLindent4("DDI", "0117 9737888")
            Call createXMLindent4("Email", "it@brickabilitygroupplc.com")
    
    Call createXMLindent2("Buyer", "")
        Call createXMLindent3("BuyerReferences", "")
            'SEJ CHANGED THIS BACK TO THE NEXT LINE DUE TO EDI FAILURES
            If Left(UCase(Trim(llun(rsSiHead!customer))), 6) = "LOVELL" Or Left(UCase(Trim(gstrEDISystemKey)), 6) = "GALLIF" Then
            'If Left(UCase(Trim(llun(rsSiHead!customer))), 6) = "LOVELL" Or gstrEDISystemKey = "GALLIF0001" Then
            Call createXMLindent4("SuppliersCodeForBuyer", rsSiHead!customer) ' regular customer code
            Else
                'If gstrEDISystemKey = "GALLIF0001" Then
                ''debug.print GetOB10Number(GetOUNumberFromCust(Trim(rsSiHead!customer)))
                'Call createXMLindent4("SuppliersCodeForBuyer", GetOB10Number(GetOUNumberFromCust(Trim(rsSiHead!customer)))) ' OB10 number mapped from the OU number
                'Else
                    If Trim(gstrEDIGroupCode) = gconstAsterisk Then
                    Call createXMLindent4("SuppliersCodeForBuyer", gstrEDISystemKey) ' customer code
                    Else
                        Call createXMLindent4("SuppliersCodeForBuyer", gstrEDIGroupCode) ' group code
                    End If
                'End If
            End If
        Call createXMLindent3("Party", rsCustomer!custname)
        Call createXMLindent3("Address", "")
            Call createXMLindent4("AddressLine", rsCustomer!custname)
            Call createXMLindent4("AddressLine", rsCustomer!CNTCPRSN)
            Call createXMLindent4("AddressLine", rsCustomer!ADDRESS1)
            Call createXMLindent4("AddressLine", rsCustomer!ADDRESS2)
            
    Call createXMLindent2("Delivery", "")
        Call createXMLindent3("DeliverTo", "")
            Call createXMLindent4("Party", rsSiHead!DelAddrCode)
            Call createXMLindent4("Address", "")
                Call createXMLindent5("AddressLine", gstrSite1)
                Call createXMLindent5("AddressLine", gstrSite2)
                Call createXMLindent5("AddressLine", gstrSite3)
                Call createXMLindent5("AddressLine", gstrSite4)
        Call createXMLindent3("DeliverFrom", "")
            'GALLIFORD ADDRESS ADD
            If gstrEDISystemKey = "GALLIF0001" Then
            Call getSupplier(Trim(rsSopHeadeR!Supplier))
            Call createXMLindent4("Party", Trim(rsSupplier!VENDNAME))
            Call createXMLindent4("Address", "")
                Call getWorks(Trim(rsSopHeadeR!Supplier), Trim(rsSopHeadeR!works))
                Call createXMLindent5("AddressLine", Trim(rsWorks!VNDCNTCT))
                Call createXMLindent5("AddressLine", Trim(rsWorks!ADDRESS1))
                Call createXMLindent5("AddressLine", Trim(rsWorks!ADDRESS2))
                Call createXMLindent5("AddressLine", Trim(rsWorks!City))
                Call createXMLindent5("AddressLine", Trim(rsWorks!ZIPCODE))
            Else
                Call createXMLindent5("AddressLine", Trim(rsSopHeadeR!Supplier))
            End If
    Call createXMLindent2("InvoiceTo", "")
        Call createXMLindent3("Party", rsCustomer!custname)
        Call createXMLindent3("Address", "")
            Call createXMLindent4("AddressLine", rsCustomer!custname)
            Call createXMLindent4("AddressLine", rsInvPAdr!CNTCPRSN)
            Call createXMLindent4("AddressLine", rsInvPAdr!ADDRESS1)
            Call createXMLindent4("AddressLine", rsInvPAdr!ADDRESS2)

   
    
createXMLInvoiceHeader_exit:

End With

End Sub


Public Sub createXMLAttribute1(Name As String, value As String)
Set xmlAttrib = xmlInvoiceBatch.createAttribute(Name)
xmlAttrib.Text = value
xmlNode1.Attributes.setNamedItem xmlAttrib
End Sub
Public Sub createXMLindent1(Nodename As String, Nodetext As String)

Set xmlNode1 = xmlInvoiceBatch.createElement(Nodename)
If Len(Nodetext) <> 0 Then xmlNode1.Text = Trim(Nodetext)
xmlNewElement.appendChild xmlNode1 '
End Sub
Public Sub createXMLindent2(Nodename As String, Nodetext As String)

Set xmlNode2 = xmlInvoiceBatch.createElement(Nodename)
If Len(Nodetext) <> 0 Then xmlNode2.Text = Trim(Nodetext)
xmlNode1.appendChild xmlNode2

End Sub
Public Sub createXMLAttribute2(Name As String, value As String)
Set xmlAttrib = xmlInvoiceBatch.createAttribute(Name)
xmlAttrib.Text = value
xmlNode2.Attributes.setNamedItem xmlAttrib
End Sub
Public Sub CreateAndPopulateHeader(Nodename As String, Nodetext As String)
'Dim SubNodeOrderHeader As IXMLDOMNode
'Dim NodeOrderHeader As IXMLDOMNode



End Sub

Public Sub CreateAndPopulateInvAdd(Nodename As String, Nodetext As String)
'Dim SubNodeOrderHeader As IXMLDOMNode
'Dim NodeOrderHeader As IXMLDOMNode
Dim xmlDoc As New MSXML2.DOMDocument60

    
    Set SubNodeInvoiceInvAdd = xmlDoc.createElement(Nodename)
    SubNodeInvoiceInvAdd.Text = (Nodetext)
    NodeInvoiceInvAdd.appendChild SubNodeInvoiceInvAdd
    Set SubNodeInvoiceInvAdd = Nothing


End Sub

Public Sub CreateAndPopulateSiteAdd(Nodename As String, Nodetext As String)
'Dim SubNodeOrderHeader As IXMLDOMNode
'Dim NodeOrderHeader As IXMLDOMNode
Dim xmlDoc As New MSXML2.DOMDocument60

    
    Set SubNodeInvoiceSiteAdd = xmlDoc.createElement(Nodename)
    SubNodeInvoiceSiteAdd.Text = (Nodetext)
    NodeInvoiceSiteAdd.appendChild SubNodeInvoiceSiteAdd
    Set SubNodeInvoiceSiteAdd = Nothing


End Sub

Public Sub CreateAndPopulateLines(Nodename As String, Nodetext As String)
'Dim SubNodeOrderHeader As IXMLDOMNode
'Dim NodeOrderHeader As IXMLDOMNode
Dim xmlDoc As New MSXML2.DOMDocument60
    
    Set SubNodeInvoiceLines = xmlDoc.createElement(Nodename)
        SubNodeInvoiceLines.Text = (Nodetext)
        NodeInvoiceLine.appendChild SubNodeInvoiceLines
    Set SubNodeInvoiceLines = Nothing


End Sub

Public Sub CreateAndPopulateTotals(Nodename As String, Nodetext As String)
'Dim SubNodeOrderHeader As IXMLDOMNode
'Dim NodeOrderHeader As IXMLDOMNode
Dim xmlDoc As New MSXML2.DOMDocument60
    
    Set SubNodeInvoiceTotals = xmlDoc.createElement(Nodename)
        SubNodeInvoiceTotals.Text = (Nodetext)
        NodeInvoiceTotals.appendChild SubNodeInvoiceTotals
    Set SubNodeInvoiceTotals = Nothing


End Sub

Public Sub Create_XML_invoice(Invoice As String)

Dim xmlDoc As New MSXML2.DOMDocument60
Dim Version As IXMLDOMProcessingInstruction

Dim newElement As IXMLDOMElement

Dim Node1 As IXMLDOMNode
Dim Node2 As IXMLDOMNode
Dim Node3 As IXMLDOMNode

Dim CumNetVal As Currency
Dim LineNumber As Currency

Kill "C:\test.xml"

Call getXML_invoice_data(Invoice)

'Sets XML version
Set Version = xmlDoc.createProcessingInstruction("xml", "version=""1.0""")
xmlDoc.appendChild Version

' Creates Root elemnt - only one allowed
Set newElement = xmlDoc.createElement("InvoiceBatch")
Set xmlDoc.documentElement = newElement

For i = 1 To 3

Set Node1 = xmlDoc.createElement("Invoice")
'Node1.Text = "Tom"
newElement.appendChild Node1

Set Node2 = xmlDoc.createElement("InvoiceHeader")
'Node2.Text = "tom"
Node1.appendChild Node2

Set Node3 = xmlDoc.createElement("InvoiceNumber")
Node3.Text = Val(Invoice) + i
Node2.appendChild Node3

Set Node2 = xmlDoc.createElement("InvoiceLines")
Node2.Text = "tom"
Node1.appendChild Node2

Next i

GoTo invoice_term

Set Node1 = xmlDoc.createElement("Invoice2")
Node1.Text = "bill"
newElement.appendChild Node1

Set Node2 = xmlDoc.createElement("InvoiceHead2")
Node2.Text = "tom"
Node1.appendChild Node2

Set Node2 = xmlDoc.createElement("InvoiceLines2")
Node2.Text = "tom"
Node1.appendChild Node2

'Set Node1 = xmlDoc.createNode(2, "InvoiceHead", "")
'Node1.Text = (nodetext)
'xmlDoc.appendChild Node1
'Set xmlDoc.documentElement = newElement

GoTo invoice_term

'Create Invoice Header
Set Node1 = xmlDoc.createElement("InvoiceHead")
'Call CreateAndPopulateHeader("DeliveryDate", Format(rsSiHead!DeliveryDate, "dd/mm/yyyy hh:mm:ss"))

    
    Set newElement = xmlDoc.createElement("InvoiceHead")
    'Node1.Text = (nodetext)
    'Node1.appendChild Node1
    'Set Node1 = Nothing
    GoTo invoice_term
    
    Set Node1 = xmlDoc.createElement("InvoiceHead")
    Node1.Text = (Nodetext)
    Node1.appendChild Node1
    Set Node1 = Nothing
    GoTo invoice_term
    
    Call XML_invoice_header(Invoice)
    
    
    
    ' add site address to invoice header
    Set NodeInvoiceSiteAdd = xmlDoc.createElement("SiteAddress")
        Call XML_site_address
    NodeInvoiceHeader.appendChild NodeInvoiceSiteAdd
    
    
    ' adds Invoice Address to Invoice Header
    Set NodeInvoiceInvAdd = xmlDoc.createElement("InvoiceAddress")
        Call XML_invoice_address(rsCustomer!custname)
    NodeInvoiceHeader.appendChild NodeInvoiceInvAdd
        
    ' append header to xml file
    newElement.appendChild NodeInvoiceHeader
    
    'GoTo invoice_term
    
' Create Invoice Lines
Set NodeInvoiceLines = xmlDoc.createElement("InvoiceLines")


    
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
            XML_commentLine_print
            rsSiCmt.MoveNext
            If rsSiCmt.EOF Then Exit Do 'line created 31/08/99 by MJB
        Loop
    End If
End If
    
' process every product line in sidet

LineNumber = 0

rsSiDet.MoveFirst
Do While Not rsSiDet.EOF
    
    LineNumber = LineNumber + 1
    
    Set NodeInvoiceLine = xmlDoc.createElement("InvoiceLine")
    
    Call CreateAndPopulateLines("DocumentLineNumber", Str(LineNumber))
    
    ' productline_print prints Customer ref etc if this has changed
    XML_productLine_print
    CumNetVal = CumNetVal + CCur(rsSiDet!SPLineValGBP)
    
    ' look for comment lines matching the sequence number of this product line
    If Not rsSiCmt.EOF Then
        If rsSiCmt!seqno = rsSiDet!seqno Then
            'There are comments for this line
            If Not rsSiCmt.EOF Then
                Do While rsSiCmt!seqno = rsSiDet!seqno
                    XML_commentLine_print
                    rsSiCmt.MoveNext
                    NodeInvoiceLines.appendChild NodeInvoiceLine
                    If rsSiCmt.EOF Then Exit Do
                Loop
            End If
        End If
    End If
    rsSiDet.MoveNext
    NodeInvoiceLines.appendChild NodeInvoiceLine
Loop

' append lines to xml file
newElement.appendChild NodeInvoiceLines

If Not IsNull(rsSiHead!DiscPerc) Then
    If rsSiHead!DiscPerc > 0 Then
                
        ' 5/2/2 - paymentdate function created in GenDecs
        
        InvDuedate = paymentdate(rsCustomer!PYMTRMID, rsSiHead!TMInvoiceDate)
       
    End If
End If

' Create Invoice Totals
Set NodeInvoiceTotals = xmlDoc.createElement("InvoiceTotals")

Call XML_invoice_totals(CumNetVal)

' append invoice totals to xml file
newElement.appendChild NodeInvoiceTotals

invoice_term:
    
'Saves the XML document to the specified location
    xmlDoc.Save ("C:\test.xml")
    MsgBox "XML file has been created in C:\test.xml"

End Sub

Public Sub XML_invoice_address(custname)

' rsSiHead holds the invoice header record which has an address code but no bespoke address
' rsinvpadr already holds the address if not FROMHEADER


Call CreateAndPopulateInvAdd("InvAddress1", Trim(custname))

If UCase(Trim(rsSiHead!invaddrcode)) = gconstFROMHEADER Then
    'Print address from sop_header for first invoice line
    qsql = "SELECT invadd1,invadd2,invadd3,invadd4,invadd5,invpostcode FROM dbo_sop_header" & _
        " WHERE orderno='" + Trim(rsSiDet!Orderno) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.EOF And rsInvPAdr.BOF Then
        MsgBox "Cannot find order header for order number " + Trim(rsSiDet!Orderno), vbOKOnly, "Missing Data"
    Else
        With rsInvPAdr
        
        Call CreateAndPopulateInvAdd("InvAddress2", Trim(!invadd2))
                
        Call CreateAndPopulateInvAdd("InvAddress3", Trim(!invadd3))
                
        Call CreateAndPopulateInvAdd("InvAddress4", Trim(!invadd4))
                
        Call CreateAndPopulateInvAdd("InvAddress5", Trim(!invadd5) + " " + Trim(!invpostcode))
        End With
    End If
Else
    'Use Dynamics address
    With rsInvPAdr
    
    Call CreateAndPopulateInvAdd("InvAddress2", Trim(!CNTCPRSN))
        
    Call CreateAndPopulateInvAdd("InvAddress3", Trim(!ADDRESS1))
        
    Call CreateAndPopulateInvAdd("InvAddress4", Trim(!ADDRESS2))
       
    Call CreateAndPopulateInvAdd("InvAddress5", Trim(!City))
        
    Call CreateAndPopulateInvAdd("InvAddress6", Trim(!Zip))
    
    
    End With
End If
End Sub

Public Sub XML_invoice_header(this_invoice As String)


Call CreateAndPopulateHeader("SuppliersInvoiceNumber", this_invoice)
Call CreateAndPopulateHeader("AdviceNote", rsSiHead!AdviceNote)
Call CreateAndPopulateHeader("BuyersOrderNumber", Trim(rsSiDet!BuyersOrder))
Call CreateAndPopulateHeader("InvBatchNo", Trim(rsSiHead!spbatchno))
Call CreateAndPopulateHeader("BuyingOffice", Trim(rsSopHeadeR!CustomerBuyingOffice))
Call CreateAndPopulateHeader("InvoiceType", "INV")


End Sub

Public Sub XML_site_address()
Call CreateAndPopulateSiteAdd("SiteAddress", Trim(gstrSite1))
Call CreateAndPopulateSiteAdd("SiteAddress1", Trim(gstrSite2))
Call CreateAndPopulateSiteAdd("SiteAddress2", Trim(gstrSite3))
Call CreateAndPopulateSiteAdd("SiteAddress3", Trim(gstrSite4))
Call CreateAndPopulateSiteAdd("SiteAddress4", Trim(gstrSite5))
Call CreateAndPopulateSiteAdd("SiteAddress5", Trim(gstrSitePostCode))
End Sub

Private Sub XML_commentLine_print()

cmt = IIf(IsNull(rsSiCmt!commenttext), " ", rsSiCmt!commenttext)

Call CreateAndPopulateLines("InvoiceComments", Trim(cmt))

End Sub
Private Sub XML_productLine_print()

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

' invrefstring holds our order, buyers order and call-off combinations that have already been printed
If (InStr(1, InvRefString, Trim(rsSiDet!BuyersOrder)) = 0) Or (InStr(1, InvRefString, Trim(rsSiDet!Orderno)) = 0) Or (InStr(1, InvRefString, Trim(gstrCoffNumberForPrinting)) = 0) Then
    Call CreateAndPopulateLines("BuyersOrderNumber", Trim(rsSiDet!BuyersOrder))
    If Trim(gstrCoffNumberForPrinting) <> gconstEmptyString Then
      If Trim(gstrCoffNumberForPrinting) <> Format(rsCoffHeader!coff_no, "0") Then
        ' customer call-off number being printed
        Call CreateAndPopulateLines("CallOffNo", Trim(gstrCoffNumberForPrinting))
      End If
    End If
    
    Call CreateAndPopulateLines("SupplierOrder", Trim(rsSiDet!Orderno))
    If Trim(gstrCompanyID) = "TMD" Then
      ' dont print Call-Off for Michael Douglas
    Else
      If Trim(gstrCoffNumberForPrinting) <> gconstEmptyString Then
        If Trim(gstrCoffNumberForPrinting) = Format(rsCoffHeader!coff_no, "0") Then
            ' our call-off number being printed
            Call CreateAndPopulateLines("SupplierCallOff", Trim(gstrCoffNumberForPrinting))
        End If
      End If
    End If
    
    ' store the new string
    InvRefString = InvRefString & Trim(rsSiDet!BuyersOrder) & Trim(rsSiDet!Orderno) & Trim(gstrCoffNumberForPrinting)
End If


Call CreateAndPopulateLines("Quantity", suppressdecimals(rsSiDet!qty))

Call CreateAndPopulateLines("UOM", Trim(rsSiDet!Per))

If rsSiDet!SPGBP = 0 Then
  Call CreateAndPopulateLines("LineTotal", Format(rsSiDet!SPGBP, "########0.00"))
Else
  If Val(Format(rsSiDet!SPGBP, "########0.00")) = Val(Format(rsSiDet!SPGBP, "########0.000")) Then
    ' 2 decimal places are enough
    Call CreateAndPopulateLines("Price", Format(rsSiDet!SPGBP, "########0.00"))
  Else
    ' 3 decimal places required
    Call CreateAndPopulateLines("Price", Format(rsSiDet!SPGBP, "########0.000"))
  End If
End If
Call CreateAndPopulateLines("LineTotal", Format(rsSiDet!SPLineValGBP, "##,###,##0.00"))

Call CreateAndPopulateLines("SuppliersProductCode", Trim(rsSiDet!prodcode))

desc = Trim(UCase(rsSiDet!Desc1))
Call CreateAndPopulateLines("ProductDescription", Trim(desc))
If Not Len(Trim(rsSiDet!Desc2)) = 0 Then 'Or Not IsNull(rsSiDet!Desc2) Then
    Call CreateAndPopulateLines("ProductDescription", Trim(rsSiDet!Desc2))
End If
If Not Len(Trim(rsSiDet!Desc3)) = 0 Then ' Not IsNull(rsSiDet!Desc3) Then
    Call CreateAndPopulateLines("ProductDescription", Trim(rsSiDet!Desc3))
End If

End Sub

Public Sub XML_invoice_totals(CumNetVal)

Call CreateAndPopulateTotals("TaxRateCode", "S")

Call CreateAndPopulateTotals("TaxRate", Trim(rsSiHead!TxDtlPerc))

'KEEPMOAT DATE CHANGE
If gstrEDISystemKey = "KEEPMO0001" Then
Call CreateAndPopulateTotals("InvoiceDate", Format(rsSiHead!TMInvoiceDate, "dd/mm/yyyy hh:mm:ss"))
Else
    Call CreateAndPopulateTotals("TaxPointDate", Format(rsSiHead!TMInvoiceDate, "dd/mm/yyyy hh:mm:ss"))
End If

Call CreateAndPopulateTotals("NetPaymentTotal", Format(rsSiHead!netValue, "##,###,##0.00"))

If CCur(rsSiHead!netValue) <> CumNetVal Then
    MsgBox "Invoice number " + Trim(rsSiHead!TMInvoiceNo) + " has a value error! Do not send until corrected.", vbOKOnly, "Incorrect Invoice"
    PRINTING_PROBLEM = True
End If

If IsNull(rsSiHead!TxDtlPerc) Then
    Call CreateAndPopulateTotals("TaxTotal", Format(rsSiHead!TaxValue, "##,###,##0.00"))
Else
    Call CreateAndPopulateTotals("TaxTotal", Format(rsSiHead!TaxValue, "##,###,##0.00"))
End If

Call CreateAndPopulateTotals("GrossPaymentTotal", Format(rsSiHead!GrossValue, "##,###,##0.00"))

' print due date if there is discount allowed
If Not IsNull(rsSiHead!DiscPerc) Then
    If rsSiHead!DiscPerc > 0 Then
        Call CreateAndPopulateTotals("SettlementDisc%", Format((rsSiHead!netValue - rsSiHead!nondiscvalue) * (rsSiHead!DiscPerc / 100), "##,##0.00"))
        Call CreateAndPopulateTotals("InvDueDateForSettlementDisc", Str(InvDuedate))
    End If
End If

End Sub


Public Sub getXML_invoice_data(Invoice As String)

' get the invoice lines
qsql = "SELECT * FROM dbo_sidet WHERE tminvoiceno='" + Invoice + "' order by seqno"
Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiDet.EOF And rsSiDet.BOF Then
  MsgBox "There are no lines on invoice '" + Invoice + "'. Printing aborted", vbOKOnly, "Printing problem"
  Exit Sub
End If
rsSiDet.MoveLast
rsSiDet.MoveFirst

' get order header for BO

qsql = "SELECT * FROM dbo_sop_header WHERE orderno='" & Trim(rsSiDet!Orderno) & "'"
Set rsSopHeadeR = dbCM.OpenRecordset(qsql, dbOpenDynaset) 'dbOpenSnapshot
If rsSopHeadeR.BOF And rsSopHeadeR.EOF Then Exit Sub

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
                MsgBox "Cannot find address for customer '" + Trim(!cust_code) + "' address code '" + Trim(!DelAddrCode) + "'. Printing aborted", vbOKOnly, "Printing problem"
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
qsql = "SELECT * FROM dbo_branchNEW WHERE branchcd='" + Trim(rsSiHead!branch) + "'"
Set rsBranch = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsBranch.BOF And rsBranch.EOF Then
    MsgBox "Cannot find branch record for branch '" + Trim(rsSiHead!branch) + "'. Printing aborted", vbOKOnly, "Printing problem"
    Exit Sub
End If

End Sub

