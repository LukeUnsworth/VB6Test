VERSION 5.00
Begin VB.Form backform 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "xml transfer utilities"
   ClientHeight    =   4464
   ClientLeft      =   48
   ClientTop       =   348
   ClientWidth     =   5940
   LinkTopic       =   "Form1"
   ScaleHeight     =   4464
   ScaleWidth      =   5940
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.FileListBox fileList1 
      Appearance      =   0  'Flat
      Height          =   3672
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   3972
   End
   Begin VB.CommandButton cmdImport 
      Appearance      =   0  'Flat
      Caption         =   "Import Hanson Invoices"
      Height          =   492
      Left            =   4440
      TabIndex        =   1
      Top             =   2160
      Width           =   1332
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print Invoices"
      Height          =   492
      Left            =   4440
      TabIndex        =   0
      Top             =   840
      Width           =   1332
   End
End
Attribute VB_Name = "backform"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private invoice As DOMDocument
Public LocationOfInvoices As String

' IF YOU ADD VARIABLES HERE REMEMBER TO INITIALISE THEM IN NODEINITEVENT

' InvoiceHeader fields

Public BuyersCodeForSupplier As String
Public DeliveryNoteReference As String
Public InvoiceCurrency As String
Public InvoiceDate As Date
Public SuppliersInvoicenumber As String
Public TaxPointDate As Date

' InvoiceLine Fields

Public BuyersCallOffNumber As Long
Public BuyersOrderNumber As String
Public SuppliersLineNumber As Integer
Public SuppliersProductCode As String
Public BuyersProductCode As String
Public qty As Currency
Public BPGBP As Currency
Public BPcurncy As Currency
Public per As String
Public BPLineValGBP As Currency
Public BPLineValCurncy As Currency
Public BPDiscountPercent As Currency
Public BPDiscValGBP As Currency
Public BPDiscValCurncy As Currency


' InvoiceTotal fields

Public LineValueTotal As Currency
Public SettlementDiscountTotal As Currency
Public TaxableTotal As Currency
Public TaxTotal As Currency
Public NetPayableTotal As Currency
Public GrossPayableTotal As Currency


Public Sub attributeValue(nodename As String, attributeName As String, attributeValue As String)

'Printer.Print nodename & "::::" & attributeName & "::" & attributeValue

Select Case nodename
Case "Currency"
    Select Case attributeName
    Case "Code"
        InvoiceCurrency = Left(attributeValue, 3)
    Case Else
    End Select
Case "Price"
    Select Case Trim(attributeName)
    Case "UOMCode"
        Select Case Trim(attributeValue)
        Case "MIL"
            per = "1000"
        Case "PCE"
            per = "each"
        Case Else
            MsgBox attributeValue, , "Cant find unit of measure"
        End Select
    Case Else
    End Select
Case Else
End Select
End Sub

Public Function BASDAdate(xmlDate As String) As Date
Dim ddd As Integer
Dim mmm As Integer
Dim yyy As Integer
yyy = Left(xmlDate, 4)
mmm = Mid(xmlDate, 6, 2)
ddd = Mid(xmlDate, 9, 2)
BASDAdate = DateSerial(yyy, mmm, ddd)
End Function


Public Sub createEDIInvoiceHeader(BuyersCodeForSupplier As String, SuppliersInvoicenumber As String, adviceNote As String, TaxPointDate As Date, LineValueTotal As Currency, SettlementDiscountTotal As Currency, TaxableTotal As Currency, TaxTotal As Currency, NetPayableTotal As Currency, GrossPayableTotal As Currency, CurrencyCode As String, BuyersCallOffNumber As Long)

'

qsql = "INSERT INTO dbo_EDI_in_Invoice_Header ("
qsql = qsql & "BuyersCodeForSupplier,SuppliersInvoiceNumber,AdviceNote,TaxPointDate,LineValueTotal,"
qsql = qsql & "SettlementDiscountTotal,TaxableTotal,TaxTotal,GrossPayableTotal,CurrencyCode ,"
qsql = qsql & "RejectCount) "

qsql = qsql & "VALUES ('" & BuyersCodeForSupplier & "',"
qsql = qsql & "'" & SuppliersInvoicenumber & "',"
qsql = qsql & "'" & adviceNote & "',"
qsql = qsql & "'" & Format(TaxPointDate, "Short Date") & "',"
qsql = qsql & Str(LineValueTotal) & ","

qsql = qsql & Str(SettlementDiscountTotal) & ","
qsql = qsql & Str(TaxableTotal) & ","
qsql = qsql & Str(TaxTotal) & ","
qsql = qsql & Str(GrossPayableTotal) & ","
qsql = qsql & "'" & CurrencyCode & "',"

qsql = qsql & "0)"

dbCM.Execute qsql
End Sub
Public Sub createEDIInvoiceLine(BuyersCodeForSupplier As String, SuppliersInvoicenumber As String, SuppliersLineNumber As Integer, BuyersOrderNumber As String, BuyersCallOffNumber As Long, SuppliersProductCode As String, BuyersProductCode As String, qty As Currency, spgbp As Currency, SPcurncy As Currency, per As String, spLineValGBP As Currency, spLineValCurncy As Currency, SPDiscountPercent As Currency, spDiscValGBP As Currency, spDiscValCurncy As Currency)


qsql = "INSERT INTO dbo_EDI_in_Invoice_Line ("
qsql = qsql & "BuyersCodeForSupplier,SuppliersInvoiceNumber,SuppliersLineNumber,BuyersOrderNumber,BuyersCallOffNumber,"
qsql = qsql & "SuppliersProductCode,BuyersProductCode,Qty,BPGBP,BPCurncy,"
qsql = qsql & "Per,BPLineValGBP,BPLineValCurncy,BPDiscountPerCent,BPDiscValGBP,"
qsql = qsql & "BPDiscValCurncy)"

qsql = qsql & "VALUES ('" & BuyersCodeForSupplier & "',"
qsql = qsql & "'" & SuppliersInvoicenumber & "',"
qsql = qsql & Str(SuppliersLineNumber) & ","
qsql = qsql & "'" & BuyersOrderNumber & "',"
qsql = qsql & Str(BuyersCallOffNumber) & ","

qsql = qsql & "'" & SuppliersProductCode & "',"
qsql = qsql & "'" & BuyersProductCode & "',"
qsql = qsql & Str(qty) & ","
qsql = qsql & Str(BPGBP) & ","
qsql = qsql & Str(BPcurncy) & ","

qsql = qsql & "'" & per & "',"
qsql = qsql & Str(BPLineValGBP) & ","
qsql = qsql & Str(BPLineValCurncy) & ","
qsql = qsql & Str(BPDiscountPercent) & ","
qsql = qsql & Str(BPDiscValGBP) & ","

qsql = qsql & Str(BPDiscValCurncy) & ")"

dbCM.Execute qsql
End Sub


Public Sub getEDIInvoiceHeader(BuyersCodeForSupplier As String, SuppliersInvoicenumber As String)

OK = False
qsql = "SELECT * FROM dbo_EDI_in_Invoice_Header"
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & BuyersCodeForSupplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & SuppliersInvoicenumber & "'"

Set rstemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rstemp.EOF And rstemp.BOF Then
Else
    OK = True
End If
End Sub

Public Sub InvoiceImport(invoice)

On Error GoTo error_handler

Dim subHeader0 As IXMLDOMNode
Dim attribute0 As IXMLDOMAttribute
Dim subHeader1 As IXMLDOMNode
Dim attribute1 As IXMLDOMAttribute
Dim subheader2 As IXMLDOMNode
Dim attribute2 As IXMLDOMAttribute
Dim subheader3 As IXMLDOMNode
Dim attribute3 As IXMLDOMAttribute
Dim subheader4 As IXMLDOMNode
Dim attribute4 As IXMLDOMAttribute

Dim xfilename As String
Dim traceOn As Boolean

Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

traceOn = False
firstflag = True

xfilename = fileList1.Path & "\" & Trim(invoice)

If GetAttr(xfilename) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & xfilename, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set invoice = New DOMDocument
 invoice.Load (xfilename)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodevalue

 Exit Sub
 
Label2:
  
 ' this bit reads a node
 
 sfieldname = "InvoiceHead"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodevalue, , subHeader0.nodename
 Exit Sub
 
Label3:

' this transfers the invoice to SQL tables

Printer.FontName = "courier"
 
For Each subHeader0 In invoice.documentElement.childNodes
  If subHeader0.nodename = "#text" Then
    Call nodevalue("Document", invoice.documentElement.nodename, subHeader0.nodevalue)
  Else
    Call nodeInitEvent(invoice.documentElement.nodename, subHeader0.nodename)
    For Each attribute0 In subHeader0.Attributes
        Call attributeValue(subHeader0.nodename, attribute0.Name, attribute0.Value)
    Next
  End If
      If subHeader0.hasChildNodes Then
      For Each subHeader1 In subHeader0.childNodes
        If subHeader1.nodename = "#text" Then
            Call nodevalue(invoice.documentElement.nodename, subHeader0.nodename, subHeader1.nodevalue)
        Else
            Call nodeInitEvent(subHeader0.nodename, subHeader1.nodename)
            For Each attribute1 In subHeader1.Attributes
                Call attributeValue(subHeader1.nodename, attribute1.Name, attribute1.Value)
            Next
        End If
        If subHeader1.hasChildNodes Then
          For Each subheader2 In subHeader1.childNodes
            If subheader2.nodename = "#text" Then
                Call nodevalue(subHeader0.nodename, subHeader1.nodename, subheader2.nodevalue)
            Else
                Call nodeInitEvent(subHeader1.nodename, subheader2.nodename)
                For Each attribute2 In subheader2.Attributes ' good
                    Call attributeValue(subheader2.nodename, attribute2.Name, attribute2.Value)
                Next attribute2
            End If
            If subheader2.hasChildNodes Then
              For Each subheader3 In subheader2.childNodes
                If subheader3.nodename = "#text" Then
                    Call nodevalue(subHeader1.nodename, subheader2.nodename, subheader3.nodevalue)
                Else
                    Call nodeInitEvent(subheader2.nodename, subheader3.nodename)
                    For Each attribute3 In subheader3.Attributes
                        Call attributeValue(subheader3.nodename, attribute3.Name, attribute3.Value)
                    Next attribute3
                End If
                If subheader3.hasChildNodes Then
                  For Each subheader4 In subheader3.childNodes
                    If subheader4.nodename = "#text" Then
                        Call nodevalue(subheader2.nodename, subheader3.nodename, subheader4.nodevalue)
                    Else
                        Call nodeInitEvent(subheader3.nodename, subheader4.nodename)
                    End If
                    For Each attribute4 In subheader4.Attributes
                        Call attributeValue(subheader4.nodename, attribute4.Name, attribute4.Value)
                    Next attribute4
                    If subheader4.nodename <> "#text" Then Call nodeTermEvent(subheader4.nodename)
                  Next subheader4
                  If traceOn Then Printer.Print "end of sub-header3" & subheader3.nodename
                End If
                If subheader3.nodename <> "#text" Then Call nodeTermEvent(subheader3.nodename)
              Next subheader3
              If traceOn Then Printer.Print "end of sub-header2" & subheader2.nodename
            End If
            If subheader2.nodename <> "#text" Then Call nodeTermEvent(subheader2.nodename)
          Next subheader2
          If traceOn Then Printer.Print "end of sub-header1" & subHeader1.nodename
        End If
        If subHeader1.nodename <> "#text" Then Call nodeTermEvent(subHeader1.nodename)
      Next subHeader1
      If traceOn Then Printer.Print "end of subHeader0" & subHeader0.nodename
    End If
    If subHeader0.nodename <> "#text" Then Call nodeTermEvent(subHeader0.nodename)
 Next subHeader0

 'MsgBox "OK", , "Conversion"
 Kill xfilename
 
 Exit Sub
 
error_handler:
 MsgBox Error(Err), , "Error " & Err
 
End Sub

Public Sub InvoicePrint(invoice)

On Error GoTo error_handler

Dim subHeader0 As IXMLDOMNode
Dim attribute0 As IXMLDOMAttribute
Dim subHeader1 As IXMLDOMNode
Dim attribute1 As IXMLDOMAttribute
Dim subheader2 As IXMLDOMNode
Dim attribute2 As IXMLDOMAttribute
Dim subheader3 As IXMLDOMNode
Dim attribute3 As IXMLDOMAttribute
Dim subheader4 As IXMLDOMNode
Dim attribute4 As IXMLDOMAttribute

Dim xfilename As String
Dim traceOn As Boolean

Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

traceOn = False
firstflag = True

xfilename = fileList1.Path & "\" & Trim(invoice)

If GetAttr(xfilename) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & xfilename, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set invoice = New DOMDocument
 'Invoice.Load ("c:\data\hanson.xml")
 invoice.Load (xfilename)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodevalue

 Exit Sub
 
Label2:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodevalue, , subHeader0.nodename
 Exit Sub
 
Label3:

' this prints the invoices

Printer.FontName = "courier"

Printer.FontSize = 14
Printer.Print "BP " & UCase(invoice.documentElement.nodename)
Printer.FontSize = 10
Printer.Print

For Each subHeader0 In invoice.documentElement.childNodes
    If subHeader0.nodename = "#text" Then
        If traceOn Then
            Printer.Print "* ";
            Printer.Print invoice.documentElement.nodename & " = " & subHeader0.nodevalue
        Else
            Call printIt("na", invoice.documentElement.nodename, subHeader0.nodevalue)
        End If
    Else
        For Each attribute0 In subHeader0.Attributes
            If traceOn Then Printer.Print "- " & attribute0.Name & "::" & attribute0.Value
        Next attribute0
    End If
    If subHeader0.hasChildNodes Then
        For Each subHeader1 In subHeader0.childNodes
            If subHeader1.nodename = "#text" Then
                If traceOn Then
                    Printer.Print "** ";
                    Printer.Print subHeader0.nodename & " = " & subHeader1.nodevalue
                Else
                    Call printIt(invoice.documentElement.nodename, subHeader0.nodename, subHeader1.nodevalue)
                End If
            Else
                For Each attribute1 In subHeader1.Attributes
                    If traceOn Then Printer.Print "-- " & attribute1.Name & "::" & attribute1.Value
                Next attribute1
            End If
            If subHeader1.hasChildNodes Then
                For Each subheader2 In subHeader1.childNodes
                    If subheader2.nodename = "#text" Then
                        If traceOn Then
                            Printer.Print "*** ";
                            Printer.Print subHeader1.nodename & " = " & subheader2.nodevalue
                        Else
                            Call printIt(subHeader0.nodename, subHeader1.nodename, subheader2.nodevalue)
                        End If
                    Else
                        For Each attribute2 In subheader2.Attributes
                            If traceOn Then Printer.Print "--- " & attribute2.Name & "::" & attribute2.Value
                        Next attribute2
                    End If
                    If subheader2.hasChildNodes Then
                        For Each subheader3 In subheader2.childNodes
                            If subheader3.nodename = "#text" Then
                                If traceOn Then
                                    Printer.Print "**** ";
                                    Printer.Print subheader2.nodename & " = " & subheader3.nodevalue
                                Else
                                    Call printIt(subHeader1.nodename, subheader2.nodename, subheader3.nodevalue)
                                End If
                            Else
                                For Each attribute3 In subheader3.Attributes
                                    If traceOn Then Printer.Print "---- " & attribute3.Name & "::" & attribute3.Value
                                Next attribute3
                            End If
                            If subheader3.hasChildNodes Then
                                For Each subheader4 In subheader3.childNodes
                                    If subheader4.nodename = "#text" Then
                                        If traceOn Then
                                            Printer.Print "***** ";
                                            Printer.Print subheader3.nodename & " = " & subheader4.nodevalue
                                        Else
                                            Call printIt(subheader2.nodename, subheader3.nodename, subheader4.nodevalue)
                                        End If
                                    Else
                                        For Each attribute4 In subheader4.Attributes
                                            If traceOn Then Printer.Print "----- " & attribute4.Name & "::" & attribute4.Value
                                        Next attribute4
                                    End If
                                'If traceOn Then Printer.Print "end of sub-header4" & subheader4.nodename
                                Next subheader4
                            End If
                        'If traceOn Then Printer.Print "end of sub-header3" & subheader3.nodename
                        Next subheader3
                    End If
                'If traceOn Then Printer.Print "end of sub-header2" & subheader2.nodename
                Next subheader2
            End If
       ' If traceOn Then Printer.Print "end of sub-header1" & subHeader1.nodename
        Next subHeader1
    End If
'If traceOn Then Printer.Print "end of subHeader0" & subHeader0.nodename
Next subHeader0
 'Printer.EndDoc
 'MsgBox "OK", , "Conversion"
 
 Exit Sub
 
error_handler:
 MsgBox Error(Err), , "Error " & Err
 
End Sub

Public Sub nodevalue(ParentName As String, TagName As String, TagValue As String)

' These are all nodes with values

Select Case TagName

' InvoiceHeader

Case "DeliveryNoteReference"
    DeliveryNoteReference = Left(TagValue, 15)
Case "BuyersCallOffNumber"
' There should be a BuyersCallOffNumber on each line but some suppliers may only be able to
' put in the header. This is OK provided it comes before any InvoiceLines as it will be copied
' into them when they are created
    BuyersCallOffNumber = CLng(TagValue)
Case "BuyersCodeForSupplier"
    'BuyersCodeForSupplier = Left(TagValue, 15)
    BuyersCodeForSupplier = "HANSON0002"
Case "InvoiceDate"
    InvoiceDate = BASDAdate(TagValue)
Case "LineValueTotal"
    LineValueTotal = CCur(TagValue)
Case "NetPayableTotal"
    NetPayableTotal = CCur(TagValue)
Case "GrossPayableTotal"
    GrossPayableTotal = CCur(TagValue)
Case "SettlementDiscountTotal"
    SettlementDiscountTotal = CCur(TagValue)
Case "SuppliersInvoiceNumber"
    SuppliersInvoicenumber = Left(TagValue, 15)
Case "Taxabletotal"
    TaxableTotal = CCur(TagValue)
Case "TaxPointDate"
    TaxPointDate = BASDAdate(TagValue)
Case "TaxTotal"
    TaxTotal = CCur(TagValue)

' InvoiceLine
    

Case "BuyersOrderNumber"
    BuyersOrderNumber = Left(TagValue, 15)
Case "BuyersCallOffNumber"
    If IsNumeric(TagValue) Then BuyersCallOffNumber = CLng(TagValue)
Case "LineNumber"
    If IsNumeric(TagValue) Then SuppliersLineNumber = CInt(TagValue)
Case "SuppliersProductCode"
    SuppliersProductCode = TagValue
    BuyersProductCode = TagValue
Case "Units"
    qty = TagValue
Case "UnitPrice"
    BPGBP = TagValue
    BPcurncy = TagValue

     
' InvoiceTotal

Case "LineValueTotal"
    If IsNumeric(TagValue) Then LineValueTotal = CCur(TagValue)
Case "SettlementDiscountTotal"
    If IsNumeric(TagValue) Then SettlementDiscountTotal = CCur(TagValue)
Case "TaxableTotal"
    If IsNumeric(TagValue) Then TaxableTotal = CCur(TagValue)
Case "TaxTotal"
    If IsNumeric(TagValue) Then TaxTotal = CCur(TagValue)
Case "NetPayableTotal"
    If IsNumeric(TagValue) Then NetPayableTotal = CCur(TagValue)
Case "GrossPayableTotal"
    If IsNumeric(TagValue) Then GrossPayableTotal = CCur(TagValue)

    
Case Else
End Select
End Sub
'
Public Sub nodeInitEvent(ParentName As String, TagName As String)

TagsOnly:

' These are tags that force events

Select Case TagName

Case "InvoiceHead"

    ' initialise all invoice header fields
    BuyersCodeForSupplier = gconstNullString
    DeliveryNoteReference = gconstNullString
    InvoiceCurrency = gconstNullString
    InvoiceDate = gconst1900
    SuppliersInvoicenumber = gconstNullString
    TaxPointDate = gconst1900
    ' initialise all invoice total fields
    LineValueTotal = 0
    SettlementDiscountTotal = 0
    TaxableTotal = 0
    TaxTotal = 0
    NetPayableTotal = 0
    GrossPayableTotal = 0
    
Case "InvoiceLine"

    ' initialise all invoice line fields
    BuyersOrderNumber = gconstNullString
    SuppliersLineNumber = 0
    SuppliersProductCode = gconstNullString
    BuyersProductCode = gconstNullString
    qty = 0
    BPGBP = 0
    BPcurncy = 0
    per = gconstNullString
    BPLineValGBP = 0
    BPLineValCurncy = 0
    BPDiscountPercent = 0
    BPDiscValGBP = 0
    BPDiscValCurncy = 0
    
Case Else
End Select

End Sub
Public Sub nodeTermEvent(TagName As String)

TagsOnly:

' These are tags that force events rather than tags that contain #text

Select Case TagName
Case "InvoiceLine"

    ' Hanson don't tell us the linevalue so we calculate it
    BPLineValGBP = price(CDbl(qty), CDbl(BPGBP), per)
    BPLineValCurncy = BPLineValGBP

    Call createEDIInvoiceLine(BuyersCodeForSupplier, SuppliersInvoicenumber, SuppliersLineNumber, BuyersOrderNumber, BuyersCallOffNumber, SuppliersProductCode, BuyersProductCode, qty, BPGBP, BPcurncy, per, BPLineValGBP, BPLineValCurncy, BPDiscountPercent, BPDiscValGBP, BPDiscValCurncy)
    
    'Printer.Print LineNumber
Case "InvoiceTotal"

    ' check that the invoice header isnt already in this batch
    
    Call getEDIInvoiceHeader(BuyersCodeForSupplier, SuppliersInvoicenumber)
    If OK Then
      MsgBox "Please panic", , "Invoice " & SuppliersInvoicenumber & " has already been transferred"
      Exit Sub
    End If
    
    ' now create the invoice header
    
    Call createEDIInvoiceHeader(BuyersCodeForSupplier, SuppliersInvoicenumber, DeliveryNoteReference, TaxPointDate, LineValueTotal, SettlementDiscountTotal, TaxableTotal, TaxTotal, NetPayableTotal, GrossPayableTotal, InvoiceCurrency, BuyersCallOffNumber)
    
    ' lastly check that the invoice has been created OK
    
    Call getEDIInvoiceHeader(BuyersCodeForSupplier, SuppliersInvoicenumber)
    If Not OK Then
      MsgBox "Please panic", , "Invoice " & SuppliersInvoicenumber & " has not been transferred"
      Exit Sub
    End If
    
Case Else
End Select

End Sub

Public Sub printIt(parentnodename, nodename, nodevalue)
Printer.FontName = "courier"
Printer.FontSize = 10
Select Case nodename
Case "Language", "Version", "DecimalSeparator", "Precision", "Currency", "InvoiceType"
    Exit Sub
Case "Checksum"
    Exit Sub
Case "SuppliersInvoiceNumber"
    Printer.FontSize = 12
Case "LineNumber" ' first invoice detail
    Printer.Print "*************************************************************"
Case "TaxRate"
    If parentnodename = "TaxSubTotal" Then
        Printer.Print "*************************************************************"
    End If
Case Else
End Select

Printer.Print nodename;
Printer.CurrentX = 3000
Printer.Print nodevalue

End Sub

Private Sub cmdImport_Click()
Dim i As Integer
Screen.MousePointer = 11
DoEvents
For i = 1 To fileList1.ListCount
  Call InvoiceImport(fileList1.List(i - 1))
  
  DoEvents
Next i
fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub cmdPrint_Click()
Dim i As Integer
For i = 1 To fileList1.ListCount
  If i <> 1 Then Printer.NewPage
  Call InvoicePrint(fileList1.List(i - 1))
Next i
Printer.EndDoc
End Sub

Private Sub fileList1_Click()
Call InvoicePrint(fileList1.List(fileList1.ListIndex))
Printer.EndDoc
End Sub

Private Sub Form_Load()
DBPath = "C:\brickinvoicing\"
fileList1.Path = "c:\EDIin\HANSON0002"
backform.Show
Login.Show vbModal
End Sub


