VERSION 5.00
Begin VB.Form backform 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "xml transfer utilities"
   ClientHeight    =   5532
   ClientLeft      =   48
   ClientTop       =   648
   ClientWidth     =   5940
   LinkTopic       =   "Form1"
   ScaleHeight     =   5532
   ScaleWidth      =   5940
   StartUpPosition =   2  'CenterScreen
   Tag             =   "EDI Invoice Input"
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtSupplierCode 
      Appearance      =   0  'Flat
      Height          =   372
      Left            =   960
      TabIndex        =   1
      Top             =   1080
      Width           =   2892
   End
   Begin VB.FileListBox fileList1 
      Appearance      =   0  'Flat
      Height          =   3672
      Left            =   960
      TabIndex        =   0
      Top             =   1440
      Visible         =   0   'False
      Width           =   3972
   End
   Begin VB.Menu mnuHanson 
      Caption         =   "Hanson"
      Begin VB.Menu mnuHansonPrintInvoices 
         Caption         =   "Print Invoices"
      End
      Begin VB.Menu mnuHansonImportInvoices 
         Caption         =   "Import invoices"
      End
   End
   Begin VB.Menu mnuIbstock 
      Caption         =   "Ibstock"
      Begin VB.Menu mnuIbstockPrintInvoices 
         Caption         =   "Print Invoices"
      End
      Begin VB.Menu mnuIbstockImportInvoices 
         Caption         =   "Import Invoices"
      End
   End
   Begin VB.Menu mnuExit 
      Caption         =   "Exit"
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
Public DeliveryDate As Date
Public SuppliersInvoiceNumber As String
Public TaxPointDate As Date

' InvoiceLine Fields

Public BuyersCallOffNumber As Long
Public BuyersOrderNumber As String
Public SuppliersLineNumber As Integer
Public SuppliersProductCode As String
Public BuyersProductCode As String
Public Qty As Currency
Public BPGBP As Currency
Public BPcurncy As Currency
Public Per As String
Public BPLineVal As Currency

Public BPDiscountPercent As Currency
Public BPDiscValGBP As Currency

Public PackSize As Currency


' InvoiceTotal fields

Public LineValueTotal As Currency
Public SettlementDiscountTotal As Currency
Public TaxableTotal As Currency
Public TaxTotal As Currency
Public NetPayableTotal As Currency
Public GrossPayableTotal As Currency


Public Sub attributevalue(nodename As String, attributename As String, attributevalue As String)

'Printer.Print nodename & "::::" & attributeName & "::" & attributeValue

Select Case nodename
Case "Currency"
    Select Case attributename
    Case "Code"
        InvoiceCurrency = Left(attributevalue, 3)
    Case Else
    End Select
Case "Price"
    Select Case Trim(attributename)
    Case "UOMCode"
        Select Case Trim(attributevalue)
        Case "MIL"
            Per = "1000"
        Case "PCE"
            Per = "each"
        Case Else
            MsgBox attributevalue, , "Cant find unit of measure"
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


Public Sub createEDIInvoiceHeader(BuyersCodeForSupplier As String, SuppliersInvoiceNumber As String, AdviceNote As String, TaxPointDate As Date, LineValueTotal As Currency, SettlementDiscountTotal As Currency, TaxableTotal As Currency, TaxTotal As Currency, NetPayableTotal As Currency, GrossPayableTotal As Currency, CurrencyCode As String, BuyersCallOffNumber As Long)

'

qsql = "INSERT INTO dbo_EDI_in_Invoice_Head ("
qsql = qsql & "BuyersCodeForSupplier,SuppliersInvoiceNumber,AdviceNote,DeliveryDate,TaxPointDate,"
qsql = qsql & "LineValueTotal,SettlementDiscountTotal,TaxableTotal,TaxTotal,GrossPayableTotal,"
qsql = qsql & "CurrencyCode,RejectCount) "

qsql = qsql & "VALUES ('" & BuyersCodeForSupplier & "',"
qsql = qsql & "'" & SuppliersInvoiceNumber & "',"
qsql = qsql & "'" & AdviceNote & "',"
qsql = qsql & "'" & Format(DeliveryDate, "Short Date") & "',"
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
Public Sub createEDIInvoiceLine(BuyersCodeForSupplier As String, SuppliersInvoiceNumber As String, SuppliersLineNumber As Integer, BuyersOrderNumber As String, BuyersCallOffNumber As Long, SuppliersProductCode As String, BuyersProductCode As String, Qty As Currency, BP As Currency, Per As String, BPLineVal As Currency, BPDiscountPercent As Currency, BPDiscVal As Currency)


qsql = "INSERT INTO dbo_EDI_in_Invoice_Line ("
qsql = qsql & "BuyersCodeForSupplier,SuppliersInvoiceNumber,SuppliersLineNumber,BuyersOrderNumber,BuyersCallOffNumber,"
qsql = qsql & "SuppliersProductCode,BuyersProductCode,Qty,BP,Per,"
qsql = qsql & "BPLineVal,BPDiscountPerCent,BPDiscVal)"

qsql = qsql & "VALUES ('" & BuyersCodeForSupplier & "',"
qsql = qsql & "'" & SuppliersInvoiceNumber & "',"
qsql = qsql & Str(SuppliersLineNumber) & ","
qsql = qsql & "'" & BuyersOrderNumber & "',"
qsql = qsql & Str(BuyersCallOffNumber) & ","

qsql = qsql & "'" & SuppliersProductCode & "',"
qsql = qsql & "'" & BuyersProductCode & "',"
qsql = qsql & Str(Qty) & ","
qsql = qsql & Str(BP) & ","
qsql = qsql & "'" & Per & "',"

qsql = qsql & Str(BPLineVal) & ","
qsql = qsql & Str(BPDiscountPercent) & ","
qsql = qsql & Str(BPDiscVal) & ")"

dbCM.Execute qsql
End Sub


Public Sub getEDIInvoiceHeader(BuyersCodeForSupplier As String, SuppliersInvoiceNumber As String)

OK = False
qsql = "SELECT * FROM dbo_EDI_in_Invoice_Head"
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & BuyersCodeForSupplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & SuppliersInvoiceNumber & "'"

Set rstemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rstemp.BOF And rstemp.EOF Then Exit Sub
OK = True
End Sub

Public Sub HansonInvoiceImport(SuppliersInvoiceNumber)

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

xfilename = fileList1.Path & "\" & Trim(SuppliersInvoiceNumber)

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
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodeValue

 Exit Sub
 
Label2:
  
 ' this bit reads a node
 
 sfieldname = "InvoiceHead"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodeValue, , subHeader0.nodename
 Exit Sub
 
Label3:

' this transfers the invoice to SQL tables

Printer.FontName = "courier"
 
For Each subHeader0 In invoice.documentElement.childNodes
  If subHeader0.nodename = "#text" Then
    Call nodeStore("Document", invoice.documentElement.nodename, subHeader0.nodeValue)
  Else
    Call nodeInitEvent(invoice.documentElement.nodename, subHeader0.nodename)
    For Each attribute0 In subHeader0.Attributes
        Call attributevalue(subHeader0.nodename, attribute0.Name, attribute0.Value)
    Next
  End If
      If subHeader0.hasChildNodes Then
      For Each subHeader1 In subHeader0.childNodes
        If subHeader1.nodename = "#text" Then
            Call nodeStore(invoice.documentElement.nodename, subHeader0.nodename, subHeader1.nodeValue)
        Else
            Call nodeInitEvent(subHeader0.nodename, subHeader1.nodename)
            For Each attribute1 In subHeader1.Attributes
                Call attributevalue(subHeader1.nodename, attribute1.Name, attribute1.Value)
            Next
        End If
        If subHeader1.hasChildNodes Then
          For Each subheader2 In subHeader1.childNodes
            If subheader2.nodename = "#text" Then
                Call nodeStore(subHeader0.nodename, subHeader1.nodename, subheader2.nodeValue)
            Else
                Call nodeInitEvent(subHeader1.nodename, subheader2.nodename)
                For Each attribute2 In subheader2.Attributes ' good
                    Call attributevalue(subheader2.nodename, attribute2.Name, attribute2.Value)
                Next attribute2
            End If
            If subheader2.hasChildNodes Then
              For Each subheader3 In subheader2.childNodes
                If subheader3.nodename = "#text" Then
                    Call nodeStore(subHeader1.nodename, subheader2.nodename, subheader3.nodeValue)
                Else
                    Call nodeInitEvent(subheader2.nodename, subheader3.nodename)
                    For Each attribute3 In subheader3.Attributes
                        Call attributevalue(subheader3.nodename, attribute3.Name, attribute3.Value)
                    Next attribute3
                End If
                If subheader3.hasChildNodes Then
                  For Each subheader4 In subheader3.childNodes
                    If subheader4.nodename = "#text" Then
                        Call nodeStore(subheader2.nodename, subheader3.nodename, subheader4.nodeValue)
                    Else
                        Call nodeInitEvent(subheader3.nodename, subheader4.nodename)
                    End If
                    For Each attribute4 In subheader4.Attributes
                        Call attributevalue(subheader4.nodename, attribute4.Name, attribute4.Value)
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
Screen.MousePointer = 1
If invoice.parseError.errorCode <> 0 Then
    MsgBox invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersInvoiceNumber & " line  " & invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
  
End Sub

Public Sub HansonInvoicePrint(SuppliersInvoiceNumber)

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

Dim DomError As IXMLDOMParseError

Dim xfilename As String
Dim traceOn As Boolean

Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

traceOn = False
firstflag = True

xfilename = fileList1.Path & "\" & Trim(SuppliersInvoiceNumber)

If GetAttr(xfilename) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & xfilename, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set invoice = New DOMDocument
 
 ' next line calls the DOM parser
 Screen.MousePointer = 11
 invoice.Load (xfilename)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodeValue

 Exit Sub
 
Label2:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodeValue, , subHeader0.nodename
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
            Printer.Print invoice.documentElement.nodename & " = " & subHeader0.nodeValue
        Else
            Call HansonNodePrint("na", invoice.documentElement.nodename, subHeader0.nodeValue)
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
                    Printer.Print subHeader0.nodename & " = " & subHeader1.nodeValue
                Else
                    Call HansonNodePrint(invoice.documentElement.nodename, subHeader0.nodename, subHeader1.nodeValue)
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
                            Printer.Print subHeader1.nodename & " = " & subheader2.nodeValue
                        Else
                            Call HansonNodePrint(subHeader0.nodename, subHeader1.nodename, subheader2.nodeValue)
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
                                    Printer.Print subheader2.nodename & " = " & subheader3.nodeValue
                                Else
                                    Call HansonNodePrint(subHeader1.nodename, subheader2.nodename, subheader3.nodeValue)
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
                                            Printer.Print subheader3.nodename & " = " & subheader4.nodeValue
                                        Else
                                            Call HansonNodePrint(subheader2.nodename, subheader3.nodename, subheader4.nodeValue)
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
 Screen.MousePointer = 1
Exit Sub
 
error_handler:
Screen.MousePointer = 1
If invoice.parseError.errorCode <> 0 Then
    MsgBox invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersInvoiceNumber & " line  " & invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
 
End Sub

Public Sub IbstockAttributePrint(attributename As String, attributevalue As String)

Select Case Trim(attributename)
Case "UOMDescription"
    Per = attributevalue
Case "UOMCode"
Case Else
End Select

End Sub

Public Sub IbstockInvoicePrint(SuppliersInvoiceNumber)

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

Dim DomError As IXMLDOMParseError

Dim xfilename As String
Dim traceOn As Boolean

Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

traceOn = False
firstflag = True

xfilename = fileList1.Path & "\" & Trim(SuppliersInvoiceNumber)

If GetAttr(xfilename) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & xfilename, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set invoice = New DOMDocument
 
 ' next line calls the DOM parser
 Screen.MousePointer = 11
 invoice.Load (xfilename)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodeValue

 Exit Sub
 
Label2:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodeValue, , subHeader0.nodename
 Exit Sub
 
Label3:

' this prints the invoices

courier (14)
Printer.Print "BP " & UCase(invoice.documentElement.nodename)
courier (10)
Printer.Print

For Each subHeader0 In invoice.documentElement.childNodes
    If subHeader0.nodename = "#text" Then
        If traceOn Then
            Printer.Print "* ";
            Printer.Print invoice.documentElement.nodename & " = " & subHeader0.nodeValue
        Else
            Call IbstockNodePrint("na", invoice.documentElement.nodename, subHeader0.nodeValue)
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
                    Printer.Print subHeader0.nodename & " = " & subHeader1.nodeValue
                Else
                    Call IbstockNodePrint(invoice.documentElement.nodename, subHeader0.nodename, subHeader1.nodeValue)
                End If
            Else
                For Each attribute1 In subHeader1.Attributes
                    If traceOn Then
                        Printer.Print "-- " & attribute1.Name & "::" & attribute1.Value
                    Else
                        Call IbstockAttributePrint(attribute1.Name, attribute1.Value)
                    End If
                Next attribute1
            End If
            If subHeader1.hasChildNodes Then
                For Each subheader2 In subHeader1.childNodes
                    If subheader2.nodename = "#text" Then
                        If traceOn Then
                            Printer.Print "*** ";
                            Printer.Print subHeader1.nodename & " = " & subheader2.nodeValue
                        Else
                            Call IbstockNodePrint(subHeader0.nodename, subHeader1.nodename, subheader2.nodeValue)
                        End If
                    Else
                        For Each attribute2 In subheader2.Attributes
                            If traceOn Then
                                Printer.Print "--- " & attribute2.Name & "::" & attribute2.Value
                            Else
                                Call IbstockAttributePrint(attribute2.Name, attribute2.Value)
                            End If
                        Next attribute2
                    End If
                    If subheader2.hasChildNodes Then
                        For Each subheader3 In subheader2.childNodes
                            If subheader3.nodename = "#text" Then
                                If traceOn Then
                                    Printer.Print "**** ";
                                    Printer.Print subheader2.nodename & " = " & subheader3.nodeValue
                                Else
                                    Call IbstockNodePrint(subHeader1.nodename, subheader2.nodename, subheader3.nodeValue)
                                End If
                            Else
                                For Each attribute3 In subheader3.Attributes
                                    If traceOn Then
                                        Printer.Print "---- " & attribute3.Name & "::" & attribute3.Value
                                    Else
                                        Call IbstockAttributePrint(attribute3.Name, attribute3.Value)
                                    End If
                                Next attribute3
                            End If
                            If subheader3.hasChildNodes Then
                                For Each subheader4 In subheader3.childNodes
                                    If subheader4.nodename = "#text" Then
                                        If traceOn Then
                                            Printer.Print "***** ";
                                            Printer.Print subheader3.nodename & " = " & subheader4.nodeValue
                                        Else
                                            Call IbstockNodePrint(subheader2.nodename, subheader3.nodename, subheader4.nodeValue)
                                        End If
                                    Else
                                        For Each attribute4 In subheader4.Attributes
                                            If traceOn Then
                                                Printer.Print "----- " & attribute4.Name & "::" & attribute4.Value
                                            Else
                                                Call IbstockAttributePrint(attribute4.Name, attribute4.Value)
                                            End If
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
 Screen.MousePointer = 1
Exit Sub
 
error_handler:
Screen.MousePointer = 1
If invoice.parseError.errorCode <> 0 Then
    MsgBox invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersInvoiceNumber & " line  " & invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
 
End Sub


Public Sub nodeStore(ParentName As String, TagName As String, TagValue As String)

' Every node with a value that needs to be output or processed needs its name in a CASE statement
' in this routine

' The CASE statement then stores the value in a variable which is declared in General in this module

' These Variables must be initialised in nodeInitEvent


Select Case ParentName

' these tags are here because they are duplicated in the invoice line

Case "Quantity"
    Select Case TagName
    Case "Packsize"
        PackSize = CCur(TagValue)
    Case "Amount"
        Qty = PackSize * CCur(TagValue)
    Case Else
    End Select
Case Else

End Select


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
    SuppliersInvoiceNumber = Left(TagValue, 15)
Case "Taxabletotal"
    TaxableTotal = CCur(TagValue)
Case "TaxPointDate"
    TaxPointDate = BASDAdate(TagValue)
Case "TaxTotal"
    TaxTotal = CCur(TagValue)
Case "DeliveryDate"
    DeliveryDate = BASDAdate(TagValue)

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
Case "Packsize"
    PackSize = CCur(TagValue)
Case "Units"
    Qty = TagValue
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
    BuyersCodeForSupplier = gconstEmptyString
    DeliveryNoteReference = gconstEmptyString
    InvoiceCurrency = gconstEmptyString
    InvoiceDate = gconst1900
    DeliveryDate = gconst1900
    SuppliersInvoiceNumber = gconstEmptyString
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
    BuyersOrderNumber = gconstEmptyString
    SuppliersLineNumber = 0
    SuppliersProductCode = gconstEmptyString
    BuyersProductCode = gconstEmptyString
    Qty = 0
    BPGBP = 0
    BPcurncy = 0
    Per = gconstEmptyString
    BPLineVal = 0
    
    BPDiscountPercent = 0
    BPDiscValGBP = 0
    
    
Case Else
End Select

End Sub
Public Sub nodeTermEvent(TagName As String)

TagsOnly:

' These are tags that force events rather than tags that contain #text

Select Case TagName
Case "InvoiceLine"

    ' Hanson don't tell us the linevalue so we calculate it
    BPLineVal = price(CDbl(Qty), CDbl(BPGBP), Per)
    
    Call createEDIInvoiceLine(BuyersCodeForSupplier, SuppliersInvoiceNumber, SuppliersLineNumber, BuyersOrderNumber, BuyersCallOffNumber, SuppliersProductCode, BuyersProductCode, Qty, BPGBP, Per, BPLineVal, BPDiscountPercent, BPDiscValGBP)
    
    'Printer.Print LineNumber
Case "InvoiceTotal"

    ' check that the invoice header isnt already in this batch
    
    Call getEDIInvoiceHeader(BuyersCodeForSupplier, SuppliersInvoiceNumber)
    If OK Then
      MsgBox "Please panic", , "Invoice " & SuppliersInvoiceNumber & " has already been transferred"
      Exit Sub
    End If
    
    ' now create the invoice header
    
    Call createEDIInvoiceHeader(BuyersCodeForSupplier, SuppliersInvoiceNumber, DeliveryNoteReference, TaxPointDate, LineValueTotal, SettlementDiscountTotal, TaxableTotal, TaxTotal, NetPayableTotal, GrossPayableTotal, InvoiceCurrency, BuyersCallOffNumber)
    
    ' lastly check that the invoice has been created OK
    
    Call getEDIInvoiceHeader(BuyersCodeForSupplier, SuppliersInvoiceNumber)
    If Not OK Then
      MsgBox "Please panic", , "Invoice " & SuppliersInvoiceNumber & " has not been transferred"
      Exit Sub
    End If
    
Case Else
End Select

End Sub

Public Sub HansonNodePrint(parentnodename, nodename, nodeStore As String)

courier (10)

' this is shared by all companies

Select Case nodename

' next few select identify nodes that we just ignore

Case "Language", "Version", "DecimalSeparator", "Precision", "Currency", "InvoiceType"
    Exit Sub
Case "Checksum", "StylesheetOwner", "StylesheetName", "StylesheetType"
    Exit Sub
    
' nodes for special treatment
    
Case "SuppliersInvoiceNumber"
    courier (12)
Case "LineNumber" ' first invoice detail
    Printer.Print "*************************************************************"
Case "TaxRate"
    If parentnodename = "TaxSubTotal" Then
        Printer.Print "*************************************************************"
    End If
Case Else
End Select

' print this node

Printer.Print nodename;
Printer.CurrentX = 3500
If InStr(1, nodename, "Date") > 0 Then
    Printer.Print Format(BASDAdate(nodeStore), "dd/mm/yyyy")
Else
    Printer.Print nodeStore
End If

End Sub
Public Sub IbstockNodePrint(parentnodename, nodename, nodeStore As String)

courier (10)

' this is shared by all companies

Select Case Trim(nodename)

' next few select identify nodes that we just ignore

Case "Language", "Version", "DecimalSeparator", "Precision", "Currency", "InvoiceType"
    Exit Sub
Case "Checksum", "StylesheetOwner", "StylesheetName", "StylesheetType", "email", "SuppliersCodeForBuyer"
    Exit Sub
    
' nodes for special treatment

Case "SuppliersInvoiceNumber"
    courier (12)
Case "LineNumber" ' first invoice detail
    Printer.Print "*************************************************************"
Case "TaxRate"
    If parentnodename = "TaxSubTotal" Then
        Printer.Print "*************************************************************"
    End If
Case Else
End Select

' print this regular node

Printer.Print nodename;
Printer.CurrentX = 3500
If InStr(1, nodename, "Date") > 0 Then
    Printer.Print Format(BASDAdate(nodeStore), "dd/mm/yyyy");
Else
    Printer.Print nodeStore;
End If

Select Case Trim(nodename)
Case "ContractOrderReference"
    Printer.Print " (Taylor Maxwell Order Number)";
Case "BuyersOrderNumber"
    Printer.Print " (Taylor Maxwell Call-Off Number)";
Case "Price"
    Printer.Print "/" & Per;
End Select

Printer.Print
    

End Sub
Public Sub HansonNodePrintZ(parentnodename, nodename, nodeStore As String)

courier (10)

' this is shared by all companies

Select Case nodename

' next few select identify nodes that we just ignore

Case "Language", "Version", "DecimalSeparator", "Precision", "Currency", "InvoiceType"
    Exit Sub
Case "Checksum", "StylesheetOwner", "StylesheetName", "StylesheetType"
    Exit Sub
    
' nodes for special treatment
    
Case "SuppliersInvoiceNumber"
    courier (12)
Case "LineNumber" ' first invoice detail
    Printer.Print "*************************************************************"
Case "TaxRate"
    If parentnodename = "TaxSubTotal" Then
        Printer.Print "*************************************************************"
    End If
Case Else
End Select

' print this node

Printer.Print nodename;
Printer.CurrentX = 3500
If InStr(1, nodename, "Date") > 0 Then
    Printer.Print Format(BASDAdate(nodeStore), "dd/mm/yyyy")
Else
    Printer.Print nodeStore
End If

End Sub

Private Sub cmdImport_Click()
Dim i As Integer
Screen.MousePointer = 11
DoEvents
For i = 1 To fileList1.ListCount
  Call HansonInvoiceImport(fileList1.List(i - 1))
  
  DoEvents
Next i
fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub cmdPrint_Click()

End Sub

Private Sub fileList1_Click()
Select Case Trim(txtSupplierCode)
Case "HANSON0002"
    Call HansonInvoicePrint(fileList1.List(fileList1.ListIndex))
Case "IBSTOC0001"
    Call IbstockInvoicePrint(fileList1.List(fileList1.ListIndex))
End Select
Printer.EndDoc
End Sub

Private Sub Form_Activate()
rev_no = "v1.00"
backform.Caption = backform.Tag & " " & rev_no
End Sub

Private Sub Form_Load()
gboolLoggedInOk = False
DBPath = "C:\brickinvoicing\"


backform.Show
Login.Show vbModal
End Sub


Private Sub mnuExit_Click()
Unload Me
End Sub

Private Sub mnuHanson_Click()
txtSupplierCode = "HANSON0002"
'populate list box with Hanson invoices
fileList1.Path = "c:\EDIin\" & txtSupplierCode
fileList1.Visible = True

End Sub

Private Sub mnuHansonImportInvoices_Click()
Dim i As Integer
Screen.MousePointer = 11
DoEvents
For i = 1 To fileList1.ListCount
  Call HansonInvoiceImport(fileList1.List(i - 1))
  
  DoEvents
Next i
fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub mnuHansonPrintInvoices_Click()
Dim i As Integer

Screen.MousePointer = 11
DoEvents

For i = 1 To fileList1.ListCount
  Call HansonInvoicePrint(fileList1.List(i - 1))
  
  DoEvents
Next i

fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub mnuIbstock_Click()
txtSupplierCode = "IBSTOC0001"
'populate list box with  invoices
fileList1.Path = "c:\EDIin\" & txtSupplierCode
fileList1.Visible = True
End Sub


Private Sub mnuIbstockPrintInvoices_Click()
Dim i As Integer

Screen.MousePointer = 11
DoEvents

For i = 1 To fileList1.ListCount
  Call IbstockInvoicePrint(fileList1.List(i - 1))
  
  DoEvents
Next i

fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub


