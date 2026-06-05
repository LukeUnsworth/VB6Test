VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form backform 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "see tag"
   ClientHeight    =   8010
   ClientLeft      =   45
   ClientTop       =   645
   ClientWidth     =   9615
   Icon            =   "xmlMenu.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8010
   ScaleWidth      =   9615
   StartUpPosition =   2  'CenterScreen
   Tag             =   "EDI Invoice Input"
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtslperiod1enddate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   600
      TabIndex        =   9
      Top             =   5760
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   615
      Left            =   600
      TabIndex        =   8
      Top             =   120
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox txtProgress 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   960
      TabIndex        =   7
      Top             =   5040
      Visible         =   0   'False
      Width           =   3975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   735
      Left            =   6600
      TabIndex        =   6
      Top             =   3240
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.TextBox txtPLEndDate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   7320
      TabIndex        =   5
      Top             =   2040
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtPlStartDate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   7320
      TabIndex        =   4
      Top             =   1320
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtslenddate 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   7320
      TabIndex        =   3
      Top             =   720
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtslstartdate 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   7320
      TabIndex        =   2
      Top             =   120
      Visible         =   0   'False
      Width           =   1935
   End
   Begin MSComDlg.CommonDialog CmDialog1 
      Left            =   4200
      Top             =   360
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtSupplierCode 
      Appearance      =   0  'Flat
      Height          =   372
      Left            =   960
      TabIndex        =   1
      Top             =   1080
      Visible         =   0   'False
      Width           =   2892
   End
   Begin VB.FileListBox fileList1 
      Appearance      =   0  'Flat
      Height          =   3540
      Left            =   960
      Pattern         =   "*.xml"
      TabIndex        =   0
      Top             =   1440
      Visible         =   0   'False
      Width           =   3972
   End
   Begin VB.Menu mnuGiddings 
      Caption         =   "Giddings"
      Begin VB.Menu mnuGiddingsPrintInvoices 
         Caption         =   "Print Invoices"
      End
   End
   Begin VB.Menu mnuHanson 
      Caption         =   "Hanson"
      Begin VB.Menu mnuHansonPrintInvoices 
         Caption         =   "Print Invoices"
      End
      Begin VB.Menu mnuHansonImportInvoices 
         Caption         =   "Import invoices"
      End
      Begin VB.Menu mnuPrintHansonBricks 
         Caption         =   "Print bricks by works"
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
   Begin VB.Menu mnuNaylor 
      Caption         =   "Naylor"
      Begin VB.Menu mnuNaylorPrintInvoices 
         Caption         =   "Print Invoices"
      End
      Begin VB.Menu mnuNaylorImportInvoices 
         Caption         =   "Import Invoices"
      End
   End
   Begin VB.Menu mnuTerca 
      Caption         =   "Wienerberger"
      Begin VB.Menu mnuTercaPrintInvoices 
         Caption         =   "Print Invoices"
      End
      Begin VB.Menu mnuTercaImportInvoices 
         Caption         =   "Import Invoices"
      End
      Begin VB.Menu mnuPrintTercaBricks 
         Caption         =   "Print bricks by works"
      End
   End
   Begin VB.Menu mnuYards 
      Caption         =   "Yards"
      Begin VB.Menu mnuLoanhead 
         Caption         =   "Loanhead"
      End
      Begin VB.Menu mnuMotherwell 
         Caption         =   "Motherwell"
      End
      Begin VB.Menu mnuYardTest 
         Caption         =   "Test"
         Enabled         =   0   'False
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
Public Invoice As DOMDocument
Public LocationOfInvoices As String

Public Sub attributeStore(Nodename As String, attributeName As String, attributeStore As String)

' Called by invoice import, all suppliers
' Stores attributes in public variables ready for sql record creation

Select Case Nodename
Case "Currency"
    Select Case attributeName
        Case "Code"
            gstrInvoiceCurrency = Left(attributeStore, 3)
        Case Else
    End Select
Case "Price"
    Select Case Trim(attributeName)
        Case "UOMCode"
            ' convert basda per to tm per
            Per = SetTMPer(attributeStore)
        Case Else
    End Select
Case Else
End Select
End Sub

Public Function giddingsVolume(qty As Currency, suppliersproductCode) As Currency

gintLength = Mid(suppliersproductCode, 4, 4)
gintWidth = Mid(suppliersproductCode, 8, 3)
gintThickness = Mid(suppliersproductCode, 11, 3)
giddingsVolume = qty * gintLength * gintWidth * gintThickness / 1000000000

End Function

Public Sub HansonAttributeStore(Nodename As String, attributeName As String, attributeStore As String)

' Called by invoice import and invoice print
' Stores attributes in public variables ready for sql record creation

If gboolTrace Then
    Printer.Print "AS";
   ' Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print Nodename;
    Printer.CurrentX = 3000
    Printer.Print attributeName;
    Printer.CurrentX = 6000
    Printer.Print attributeStore
End If


Select Case Nodename

Case "Currency"
    Select Case attributeName
        Case "Code"
            gstrInvoiceCurrency = Left(attributeStore, 3)
        Case Else
    End Select
Case "DocumentReference"
    Select Case Trim(attributeStore)
      Case "Invoice", "DeliveryNote", "CustomerOrder", "SupplierOrder", "CallOff"
        ' store the attribute
        gstrDocumentReference = attributeStore
    End Select
Case "Party"
    Select Case attributeName
        Case "role"
            gstrPartyRole = attributeStore
        Case Else
        
    End Select
Case "PartyIdentity"
    i = 0
    ' party identity occurs many times
    If Trim(attributeName) = "type" And Trim(attributeStore) = "VatNumber" Then
        gstrPartyIdentityType = "VatNumber"
    Else
        gstrPartyIdentityType = gconstEmptyString
    End If
Case "Price"
    Select Case Trim(attributeName)
        Case "UOMCode", "UOM"
            ' convert basda per to tm per
            Per = SetTMPer(attributeStore)
            ' qty needs to be multiplied by uom
            Select Case Trim(Per)
            Case "1000"
                gcurQty = gcurQty * 1000
            Case "each"
            Case Else
                MsgBox Per, , "Unknown per"
            End Select
        Case Else
    End Select
Case "ProductCode"
    Select Case Trim(attributeStore)
        Case "EAN"
            ' convert basda per to tm per
            gboolEAN = True
        Case Else
            gboolEAN = False
    End Select
    
Case "SummaryValue"
    ' store the attribute name here in global variable
    ' the numeric value for this attribute will be stored in NodeStore event next
    gstrTotalType = attributeStore
    
Case Else
End Select
End Sub
Public Sub GiddingsAttributeStore(Nodename As String, attributeName As String, attributeStore As String)

' Called by invoice import and invoice print
' Stores attributes in public variables ready for sql record creation

If gboolTrace Then
    Printer.Print "AS";
   ' Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print Nodename;
    Printer.CurrentX = 3000
    Printer.Print attributeName;
    Printer.CurrentX = 6000
    Printer.Print attributeStore
End If


Select Case Nodename

Case "Currency"
    Select Case attributeName
        Case "Code"
            gstrInvoiceCurrency = Left(attributeStore, 3)
        Case Else
    End Select
Case "DocumentReference"
    Select Case Trim(attributeStore)
      Case "Invoice", "DeliveryNote", "CustomerOrder", "SupplierOrder", "CallOff"
        ' store the attribute
        gstrDocumentReference = attributeStore
    End Select
Case "Party"
    Select Case attributeName
        Case "role"
            gstrPartyRole = attributeStore
        Case Else
        
    End Select
Case "PartyIdentity"
    i = 0
    ' party identity occurs many times
    If Trim(attributeName) = "type" And Trim(attributeStore) = "VatNumber" Then
        gstrPartyIdentityType = "VatNumber"
    Else
        gstrPartyIdentityType = gconstEmptyString
    End If
Case "Price"
    Select Case Trim(attributeName)
        Case "UOMCode", "UOM"
            ' convert basda per to tm per
            Select Case attributeStore
            Case "1", "M3", "m3"
                'Per = SetTMPer(attributeStore)
                Per = "m3"
            Case "type"
            Case Else
                MsgBox Per, , "Unknown per"
            End Select
        Case Else
    End Select
Case "ProductCode"
    Select Case Trim(attributeStore)
        Case "EAN"
            ' convert basda per to tm per
            gboolEAN = True
        Case Else
            gboolEAN = False
    End Select
    
Case "SummaryValue"
    ' store the attribute name here in global variable
    ' the numeric value for this attribute will be stored in NodeStore event next
    gstrTotalType = attributeStore
    
Case Else
End Select
End Sub

Public Sub printBatchReportLIne()
' print the invoice to the transmission report
    Printer.Print
    Printer.CurrentX = Column1
    Printer.Print gstrSuppliersCodeForBuyer;
    Printer.CurrentX = Column2
    Printer.Print gstrDeliveryNoteReference;
    Printer.CurrentX = Column3
    Printer.Print Format(gdteDeliveryDate, "Short Date");
    Printer.CurrentX = Column4
    Printer.Print Format(gdteInvoiceDate, "Short Date");
    Printer.CurrentX = Column5
    Printer.Print gstrBuyersOrderNumber;
    Printer.CurrentX = Column6
    
    Printer.Print gstrSuppliersInvoiceNumber;
    Printer.Print
End Sub

Public Sub NaylorAttributeStore(Nodename As String, attributeName As String, attributeStore As String)

' Called by invoice import and invoice print
' Stores attributes in public variables ready for sql record creation

If gboolTrace Then
    Printer.Print "AS";
   ' Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print Nodename;
    Printer.CurrentX = 3000
    Printer.Print attributeName;
    Printer.CurrentX = 6000
    Printer.Print attributeStore
End If


Select Case Nodename

Case "Price"
    Select Case Trim(attributeName)
    Case "UOMDescription"
        Per = SetTMPer(attributeStore)
    Case Else
    End Select
Case Else
End Select
End Sub

Public Sub HansonInvoiceHeaderPrint()

Printer.FontSize = 14

Printer.Print gstrBuyersCodeForSupplier & " ";
Printer.CurrentX = Column6
Printer.Print "Invoice     ";
Printer.Print gstrSuppliersInvoiceNumber
Printer.Print
Printer.Print

Printer.FontSize = 12

Printer.Print fileList1.List(fileList1.ListIndex);
Printer.Print " / " & gintInvoiceCount
Printer.Print

Printer.Print "Delivery Note";
Printer.CurrentX = Column3
Printer.Print gstrDeliveryNoteReference

Printer.Print "Invoice Date";
Printer.CurrentX = Column3
Printer.Print gdteInvoiceDate

Printer.Print "Delivery Date";
Printer.CurrentX = Column3
Printer.Print gdteDeliveryDate

Printer.Print "Supplier VAT code";
Printer.CurrentX = Column3
Printer.Print gstrVATCode

End Sub

Public Sub GiddingsInvoiceHeaderPrint()

Printer.FontSize = 14

Printer.Print gstrBuyersCodeForSupplier & " ";
Printer.CurrentX = Column6
Printer.Print "Invoice     ";
Printer.Print gstrSuppliersInvoiceNumber
Printer.Print
Printer.Print

Printer.FontSize = 12

Printer.Print fileList1.List(fileList1.ListIndex);
Printer.Print " / " & gintInvoiceCount
Printer.Print

Printer.Print "Delivery Note";
Printer.CurrentX = Column3
Printer.Print gstrDeliveryNoteReference

Printer.Print "Invoice Date";
Printer.CurrentX = Column3
Printer.Print gdteInvoiceDate

Printer.Print "Delivery Date";
Printer.CurrentX = Column3
Printer.Print gdteDeliveryDate

Printer.Print "Supplier VAT code";
Printer.CurrentX = Column3
Printer.Print gstrVATCode

End Sub


Public Sub InvoiceHeaderPrint()

Printer.FontSize = 14
Printer.FontBold = True
Printer.Print gstrBuyersCodeForSupplier & " ";
Printer.CurrentX = Column6
Printer.Print "Invoice     ";
Printer.Print gstrSuppliersInvoiceNumber
Printer.FontBold = False
Printer.Print
Printer.Print

Printer.FontSize = 12

Printer.Print fileList1.List(fileList1.ListIndex);
Printer.Print " / " & gintInvoiceCount;
Printer.Print " of ";
Printer.Print fileList1.ListCount
Printer.Print
Printer.Print

Printer.Print "Delivery Note";
Printer.CurrentX = Column3
Printer.Print gstrDeliveryNoteReference

Printer.Print "Invoice Date";
Printer.CurrentX = Column3
Printer.Print gdteInvoiceDate

Printer.Print "Delivery Date";
Printer.CurrentX = Column3
Printer.Print gdteDeliveryDate

Printer.Print "Supplier VAT code";
Printer.CurrentX = Column3
Printer.Print gstrVATCode

Printer.Print "Customer";
Printer.CurrentX = Column3
Printer.Print gstrAddress1


End Sub

Public Sub HansonInvoiceLinePrint()

Dim curLinePrice As Currency

Column3 = 4000
Printer.Print

Printer.Print "Line Number";
Printer.CurrentX = Column3
Printer.Print SuppliersLineNumber

Printer.Print "TM Order Number";
Printer.CurrentX = Column3
Printer.Print gstrBuyersOrderNumber

Printer.Print "Call Off Number";
Printer.CurrentX = Column3
Printer.Print gstrBuyersCallOffNumber;
If Not IsNumeric(gstrBuyersCallOffNumber) Then Printer.Print "******  NOT NUMERIC  ******";
Printer.Print

Printer.Print "EAN Code";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersProductCode

Printer.Print "Shape";
Printer.CurrentX = Column3
Printer.Print gstrSizeShape

Printer.Print "Suppliers Description";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersDescription

Printer.Print "Quantity";
Printer.CurrentX = Column3
If IsNumeric(Per) Then
    Printer.Print gcurQty
    'Printer.Print gcurQty * CCur(Per)
Else
    Printer.Print gcurQty
End If

Printer.Print "Price";
Printer.CurrentX = Column3
Printer.Print Format(BPGBP, £dp2);
Printer.Print "/";
Printer.Print Per

Printer.Print "BP Line Value";
Printer.CurrentX = Column3
Printer.Print Format(gcurBPLineVal, £dp2)

' check line value is OK

gcurWork = gcurQty

' check that the line price = gcurQty * unit price
curLinePrice = Format(price(CDbl(gcurWork), CDbl(BPGBP), Per), "0.00")

If gcurBPLineVal <> Format(curLinePrice, "0.00") Then
        MsgBox "Calculated " & curLinePrice, , "Line Value " & gcurBPLineVal & " is Incorrect"
        Printer.Print
        Printer.Print " ***************** Calculated " & curLinePrice & " Line Value " & gcurBPLineVal
End If

End Sub
Public Sub GiddingsInvoiceLinePrint()

Dim curLinePrice As Currency

Column3 = 4000
Printer.Print

Printer.Print "Line Number";
Printer.CurrentX = Column3
Printer.Print SuppliersLineNumber

Printer.Print "TM Order Number";
Printer.CurrentX = Column3
Printer.Print gstrBuyersOrderNumber

Printer.Print "TM Product Code";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersProductCode

Printer.Print "Suppliers Description";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersDescription

Printer.Print "Quantity";
Printer.CurrentX = Column3
If IsNumeric(Per) Then
    Printer.Print gcurQty
    'Printer.Print gcurQty * CCur(Per)
Else
    Printer.Print gcurQty
End If

Printer.Print "Price";
Printer.CurrentX = Column3
Printer.Print Format(BPGBP, £dp2);
Printer.Print "/";
Printer.Print Per

Printer.Print "BP Line Value";
Printer.CurrentX = Column3
Printer.Print Format(gcurBPLineVal, £dp2)

' check line value is OK

' calculate the line price
curLinePrice = Format(price(CDbl(giddingsVolume(gcurQty, gstrSuppliersProductCode)), CDbl(BPGBP), Per), "0.00")

If gcurBPLineVal <> Format(curLinePrice, "0.00") Then
        MsgBox "Calculated " & curLinePrice, , "Line Value " & gcurBPLineVal & " is Incorrect"
        Printer.Print
        Printer.Print " ***************** Calculated " & curLinePrice & " Line Value " & gcurBPLineVal
End If

End Sub


Public Sub NaylorInvoiceLinePrint()

Dim curLinePrice As Currency

Column3 = 4000
Printer.Print

Printer.Print "Suppliers Line Number";
Printer.CurrentX = Column3
Printer.Print SuppliersLineNumber

Printer.Print "TM Order Number";
Printer.CurrentX = Column3
Printer.Print gstrBuyersOrderNumber

' Terca dont give us a Call-Off number
'Printer.Print "Call Off Number";
'Printer.CurrentX = Column3
'Printer.Print gstrBuyersCallOffNumber;
'If Not IsNumeric(gstrBuyersCallOffNumber) Then Printer.Print "******  NOT NUMERIC  ******";
'Printer.Print

Printer.Print "Suppliers Product Code";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersProductCode

' early warning check if the product doesnt exist in dbo_bricks
    If gboolPrintFlag Then
      If gboolEAN Then
        If convertEANcode(txtSupplierCode, gstrBuyersOrderNumber, Right(gstrSuppliersProductCode, 13), gstrWork) = gconstEmptyString Then
          ' no product code found but it could be a special like Part Load etc
          If Trim(gstrWork) = gconstEmptyString Then
            Printer.Print "**** New Naylor EAN code required in dbo_bricks for " & gstrSuppliersProductCode
          End If
        End If
      Else
        If convertSupplierProductCode(txtSupplierCode, gstrBuyersOrderNumber, Left(gstrSuppliersProductCode, 18), gstrSuppliersDescription, gstrWork) = gconstEmptyString Then
          ' no product code found but it could be a special like Part Load etc
          If Trim(gstrWork) = gconstEmptyString Then
            Printer.Print "**** New Naylor supplier product code required for " & gstrSuppliersProductCode
          End If
        End If
      End If
    End If

'Printer.Print "Shape";
'Printer.CurrentX = Column3
'Printer.Print gstrSizeShape

Printer.Print "Suppliers Description";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersDescription

Printer.Print "Quantity";
Printer.CurrentX = Column3
Printer.Print gcurQty

Printer.Print "Price";
Printer.CurrentX = Column3
Printer.Print Format(BPGBP, £dp2);
Printer.Print "/";
Printer.Print Per

Printer.Print "BP Line Value";
Printer.CurrentX = Column3
Printer.Print Format(gcurBPLineVal, £dp2)

' check line value is OK

gcurWork = gcurQty

' check that the line price = gcurQty * unit price
curLinePrice = Format(price(CDbl(gcurWork), CDbl(BPGBP), Per), "0.00")

If gcurBPLineVal <> Format(curLinePrice, "0.00") Then
        MsgBox "Calculated " & curLinePrice, , "Line Value " & gcurBPLineVal & " is Incorrect"
        Printer.Print
        Printer.Print " ***************** Calculated " & curLinePrice & " Line Value " & gcurBPLineVal
End If

End Sub
Public Sub IbstockInvoiceLinePrint()

Dim curLinePrice As Currency

Column3 = 4000
Printer.Print

Printer.Print "Suppliers Line Number";
Printer.CurrentX = Column3
Printer.Print SuppliersLineNumber

Printer.Print "TM Order Number";
Printer.CurrentX = Column3
Printer.Print gstrBuyersOrderNumber

Printer.Print "Call Off Number";
Printer.CurrentX = Column3
Printer.Print gstrBuyersCallOffNumber;
If Not IsNumeric(gstrBuyersCallOffNumber) Then Printer.Print "******  NOT NUMERIC  ******";
Printer.Print

Printer.Print "Suppliers Product Code";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersProductCode

' early warning check if the product doesnt exist in dbo_bricks
If gboolPrintFlag Then
      If gboolEAN Then
        If convertEANcode(txtSupplierCode, gstrBuyersOrderNumber, Right(gstrSuppliersProductCode, 13), gstrWork) = gconstEmptyString Then
          ' no product code found but it could be a special like Part Load etc
          If Trim(gstrWork) = gconstEmptyString Then
            Printer.Print "**** New Ibstock EAN code required in dbo_bricks for " & gstrSuppliersProductCode
          End If
        End If
Else
        If convertSupplierProductCode(txtSupplierCode, gstrBuyersOrderNumber, Left(gstrSuppliersProductCode, 18), gstrSuppliersDescription, gstrWork) = gconstEmptyString Then
          ' no product code found but it could be a special like Part Load etc
          If Trim(gstrWork) = gconstEmptyString Then
            Printer.Print "**** New Ibstock supplier product code required in dbo_bricks for " & gstrSuppliersProductCode
          End If
        End If
      End If
End If

Printer.Print "Shape";
Printer.CurrentX = Column3
Printer.Print gstrSizeShape

Printer.Print "Suppliers Description";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersDescription

Printer.Print "Quantity";
Printer.CurrentX = Column3
Printer.Print gcurQty

Printer.Print "Price";
Printer.CurrentX = Column3
Printer.Print Format(BPGBP, £dp4);
Printer.Print "/";
Printer.Print Per

Printer.Print "BP Line Value";
Printer.CurrentX = Column3
Printer.Print Format(gcurBPLineVal, £dp2)

' check line value is OK

gcurWork = gcurQty

' check that the line price = gcurQty * unit price
curLinePrice = Format(price(CDbl(gcurWork), CDbl(BPGBP), Per), "0.00")

If gcurBPLineVal <> Format(curLinePrice, "0.00") Then
        MsgBox "Calculated " & curLinePrice, , "Line Value " & gcurBPLineVal & " is Incorrect"
        Printer.Print
        Printer.Print " ***************** Calculated " & curLinePrice & " Line Value " & gcurBPLineVal
End If

End Sub


Public Sub HansonInvoiceTrailerPrint()
Column3 = 4000
Printer.Print

Printer.Print "Invoice Total Net";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceNetTotal

Printer.Print "Invoice Taxable";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceTaxableTotal

Printer.Print "Invoice VAT";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceTaxTotal

Printer.Print "Invoice Net Payable";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceNetPayableTotal

Printer.Print "Invoice Gross Payable";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceGrossPayableTotal

Printer.Print
Printer.Print "End of Invoice"
Printer.NewPage

End Sub
Public Sub GiddingsInvoiceTrailerPrint()
Column3 = 4000
Printer.Print

Printer.Print "Invoice Total Net";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceNetTotal

Printer.Print "Invoice Taxable";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceTaxableTotal

Printer.Print "Invoice VAT";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceTaxTotal

Printer.Print "Invoice Net Payable";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceNetPayableTotal

Printer.Print "Invoice Gross Payable";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceGrossPayableTotal

Printer.Print
Printer.Print "End of Invoice"
Printer.NewPage

End Sub

Public Sub InvoiceTrailerPrint()
Column3 = 4000
Printer.Print

Printer.Print "Invoice Total Net";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceNetTotal

Printer.Print "Invoice Taxable";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceTaxableTotal

Printer.Print "Invoice VAT";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceTaxTotal

'Printer.Print "Invoice Net Payable";
'Printer.CurrentX = Column3
'Printer.Print gcurInvoiceNetPayableTotal

Printer.Print "Invoice Gross Payable";
Printer.CurrentX = Column3
Printer.Print gcurInvoiceGrossPayableTotal

Printer.Print
Printer.Print "End of Invoice"
Printer.NewPage

End Sub

Public Sub IbstockInvoiceImport(SuppliersFileName)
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


Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

gboolTrace = False
firstflag = True

gstrFilePath = Trim(fileList1.Path) & "\"
gstrSourceFileName = gstrFilePath & Trim(SuppliersFileName)
gstrTargetFileName = gstrFilePath & "Archive\" & Trim(SuppliersFileName)

If GetAttr(gstrSourceFileName) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & gstrSourceFileName, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set Invoice = New DOMDocument
 Invoice.Load (gstrSourceFileName)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodeValue

 Exit Sub
 
Label2:
  
 ' this bit reads a node
 
 sfieldname = "InvoiceHead"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodeValue, , subHeader0.Nodename
 Exit Sub
 
Label3:

' this transfers the invoice to SQL tables

Printer.FontName = "courier"
 
For Each subHeader0 In Invoice.documentElement.childNodes
  If subHeader0.Nodename = "#text" Then
    Call IbstockNodeStore("Document", Invoice.documentElement.Nodename, subHeader0.nodeValue, 0)
  Else
    Call IbstockNodeInit(Invoice.documentElement.Nodename, subHeader0.Nodename, 0)
    For Each attribute0 In subHeader0.Attributes
        Call attributeStore(subHeader0.Nodename, attribute0.Name, attribute0.value)
    Next
  End If
      If subHeader0.hasChildNodes Then
      For Each subHeader1 In subHeader0.childNodes
        If subHeader1.Nodename = "#text" Then
            Call IbstockNodeStore(Invoice.documentElement.Nodename, subHeader0.Nodename, subHeader1.nodeValue, 1)
        Else
            Call IbstockNodeInit(subHeader0.Nodename, subHeader1.Nodename, 1)
            For Each attribute1 In subHeader1.Attributes
                Call attributeStore(subHeader1.Nodename, attribute1.Name, attribute1.value)
            Next
        End If
        If subHeader1.hasChildNodes Then
          For Each subheader2 In subHeader1.childNodes
            If subheader2.Nodename = "#text" Then
                Call IbstockNodeStore(subHeader0.Nodename, subHeader1.Nodename, subheader2.nodeValue, 2)
            Else
                Call IbstockNodeInit(subHeader1.Nodename, subheader2.Nodename, 2)
                For Each attribute2 In subheader2.Attributes ' good
                    Call attributeStore(subheader2.Nodename, attribute2.Name, attribute2.value)
                Next attribute2
            End If
            If subheader2.hasChildNodes Then
              For Each subheader3 In subheader2.childNodes
                If subheader3.Nodename = "#text" Then
                    Call IbstockNodeStore(subHeader1.Nodename, subheader2.Nodename, subheader3.nodeValue, 3)
                Else
                    Call IbstockNodeInit(subheader2.Nodename, subheader3.Nodename, 3)
                    For Each attribute3 In subheader3.Attributes
                        Call attributeStore(subheader3.Nodename, attribute3.Name, attribute3.value)
                    Next attribute3
                End If
                If subheader3.hasChildNodes Then
                  For Each subheader4 In subheader3.childNodes
                    If subheader4.Nodename = "#text" Then
                        Call IbstockNodeStore(subheader2.Nodename, subheader3.Nodename, subheader4.nodeValue, 4)
                    Else
                        Call IbstockNodeInit(subheader3.Nodename, subheader4.Nodename, 4)
                    End If
                    
                    ' problem here
                    
                   ' For Each attribute4 In subheader4.Attributes
                    '    Call attributeStore(subheader4.nodename, attribute4.Name, attribute4.Value)
                    'Next attribute4
                    
                    
                    If subheader4.Nodename <> "#text" Then Call IbstockNodeTerm(subheader4.Nodename, 4)
                  Next subheader4
                  If gboolTrace Then Printer.Print "end of sub-header3" & subheader3.Nodename
                End If
                If subheader3.Nodename <> "#text" Then Call IbstockNodeTerm(subheader3.Nodename, 3)
              Next subheader3
              If gboolTrace Then Printer.Print "end of sub-header2" & subheader2.Nodename
            End If
            If subheader2.Nodename <> "#text" Then Call IbstockNodeTerm(subheader2.Nodename, 2)
          Next subheader2
          If gboolTrace Then Printer.Print "end of sub-header1" & subHeader1.Nodename
        End If
        If subHeader1.Nodename <> "#text" Then Call IbstockNodeTerm(subHeader1.Nodename, 1)
      Next subHeader1
      If gboolTrace Then Printer.Print "end of subHeader0" & subHeader0.Nodename
    End If
    If subHeader0.Nodename <> "#text" Then Call IbstockNodeTerm(subHeader0.Nodename, 0)
 Next subHeader0

 'MsgBox "OK", , "Conversion"
 
 
 Exit Sub
 
error_handler:
Screen.MousePointer = 1
If Invoice.parseError.errorCode <> 0 Then
    MsgBox Invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersFileName & " line  " & Invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
Printer.Print "~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~"
End Sub

'
Public Sub printBatchReportHeader(SupplierName)

Column1 = 0
Column2 = Column1 + 1800
Column3 = Column2 + 1800
Column4 = Column3 + 1800
Column5 = Column4 + 1800
Column6 = Column5 + 1800

If gboolImportFlag Then
    Printer.Print SupplierName & " EDIin Report for " & fileList1.ListCount & " invoices on " & Format(Now, "dd/mm/yyyy hh:mm")
    Printer.Print
    Printer.CurrentX = Column1
    Printer.Print "A/c code";
    Printer.CurrentX = Column2
    Printer.Print "Del Note";
    Printer.CurrentX = Column3
    Printer.Print "Delivery Date";
    Printer.CurrentX = Column4
    Printer.Print "Invoice Date";
    Printer.CurrentX = Column5
    Printer.Print "TM Order";
    Printer.CurrentX = Column6
    Printer.Print "Invoice No";
    Printer.Print
End If '

End Sub

Public Function realDate(xmlDate As String) As Date

' converts a basda date string to a real date without time

Dim ddd As Integer
Dim mmm As Integer
Dim yyy As Integer
yyy = Left(xmlDate, 4)
mmm = Mid(xmlDate, 6, 2)
ddd = Mid(xmlDate, 9, 2)
realDate = DateSerial(yyy, mmm, ddd)
End Function


Public Function SetTMPer(BASDAUofM As String) As String

' converts a BASDA unit of measure to a TM unit of measure

Select Case Trim(BASDAUofM)
    Case "MIL", "1000"
        SetTMPer = "1000"
    Case "1"
        SetTMPer = "each"
    Case "PCE"
        SetTMPer = "each"
    Case "NMB"
        SetTMPer = "each"
    Case "Each"
        SetTMPer = "each"
    Case Else
        MsgBox BASDAUofM, , "Cant find unit of measure"
        SetTMPer = ""
End Select
End Function '
Public Function SetBASDAPer(TMUofM As String) As String

' converts a TM unit of measure to a BASDA unit of measure

Select Case Trim(TMUofM)
    Case "1000"
        SetBASDAPer = "MIL"
    Case "each", "EACH", "Each"
        SetBASDAPer = "NMB"
    Case Else
        MsgBox TMUofM, , "Cant find unit of measure"
        SetBASDAPer = ""
End Select
End Function

Public Sub TercaAttributeStore(Nodename As String, attributeName As String, attributeStore As String)

' Called by invoice import and invoice print
' Stores attributes in public variables ready for sql record creation

If gboolTrace Then
    Printer.Print "AS";
   ' Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print Nodename;
    Printer.CurrentX = 3000
    Printer.Print attributeName;
    Printer.CurrentX = 6000
    Printer.Print attributeStore
End If


Select Case Nodename

Case "Price"
    Per = SetTMPer(attributeStore)
   
Case Else
End Select
End Sub
Public Sub TercaInvoiceLinePrint()

Dim curLinePrice As Currency

Column3 = 4000
Printer.Print

Printer.Print "Suppliers Line Number";
Printer.CurrentX = Column3
Printer.Print SuppliersLineNumber

Printer.Print "TM Order Number";
Printer.CurrentX = Column3
Printer.Print gstrBuyersOrderNumber

Printer.Print "TM Call-Off Number";
Printer.CurrentX = Column3
Printer.Print gstrBuyersCallOffNumber

' Terca dont give us a Call-Off number
'Printer.Print "Call Off Number";
'Printer.CurrentX = Column3
'Printer.Print gstrBuyersCallOffNumber;
'If Not IsNumeric(gstrBuyersCallOffNumber) Then Printer.Print "******  NOT NUMERIC  ******";
'Printer.Print

Printer.Print "Suppliers Product Code";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersProductCode

' early warning check if the product doesnt exist in dbo_bricks
    If gboolPrintFlag Then
      If gboolEAN Then
        If convertEANcode(txtSupplierCode, gstrBuyersOrderNumber, Right(gstrSuppliersProductCode, 13), gstrWork) = gconstEmptyString Then
          ' no product code found but it could be a special like Part Load etc
          If Trim(gstrWork) = gconstEmptyString Then
            Printer.Print "**** New Terca EAN code required in dbo_bricks for " & gstrSuppliersProductCode
          End If
        End If
      Else
        If convertSupplierProductCode(txtSupplierCode, gstrBuyersOrderNumber, Left(gstrSuppliersProductCode, 18), gstrSuppliersDescription, gstrWork) = gconstEmptyString Then
          ' no product code found but it could be a special like Part Load etc
          If Trim(gstrWork) = gconstEmptyString Then
            Printer.Print "**** New Terca supplier product code required in dbo_bricks for " & gstrSuppliersProductCode
          End If
        End If
      End If
    End If

Printer.Print "Shape";
Printer.CurrentX = Column3
Printer.Print gstrSizeShape

Printer.Print "Suppliers Description";
Printer.CurrentX = Column3
Printer.Print gstrSuppliersDescription

Printer.Print "Quantity";
Printer.CurrentX = Column3
Printer.Print gcurQty

Printer.Print "Price";
Printer.CurrentX = Column3
Printer.Print Format(BPGBP, £dp2);
Printer.Print "/";
Printer.Print Per

Printer.Print "BP Line Value";
Printer.CurrentX = Column3
Printer.Print Format(gcurBPLineVal, £dp2)

' check line value is OK

gcurWork = gcurQty

' check that the line price = gcurQty * unit price
curLinePrice = Format(price(CDbl(gcurWork), CDbl(BPGBP), Per), "0.00")

If gcurBPLineVal <> Format(curLinePrice, "0.00") Then
        MsgBox "Calculated " & curLinePrice, , "Line Value " & gcurBPLineVal & " is Incorrect"
        Printer.Print
        Printer.Print " ***************** Calculated " & curLinePrice & " Line Value " & gcurBPLineVal
End If

End Sub
Public Sub TercaInvoiceProcess(SuppliersFileName)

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
Dim subheader5 As IXMLDOMNode
Dim attribute5 As IXMLDOMAttribute
Dim subheader6 As IXMLDOMNode
Dim attribute6 As IXMLDOMAttribute
Dim subheader7 As IXMLDOMNode
Dim attribute7 As IXMLDOMAttribute


Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

' check that Inbox is empty


firstflag = True

gstrFilePath = fileList1.Path & "\"
gstrSourceFileName = gstrFilePath & Trim(SuppliersFileName)
gstrTargetFileName = gstrFilePath & "Archive\" & Trim(SuppliersFileName)

If GetAttr(gstrSourceFileName) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & gstrSourceFileName, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set Invoice = New DOMDocument
 Invoice.Load (gstrSourceFileName)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodeValue

 Exit Sub
 
Label2:
  
 ' this bit reads a node
 
 sfieldname = "InvoiceHead"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodeValue, , subHeader0.Nodename
 Exit Sub
 
Label3:

' this transfers the invoice to SQL tables

Printer.FontName = "courier"
 
For Each subHeader0 In Invoice.documentElement.childNodes
  If subHeader0.Nodename = "#text" Then
    ' ignore, this will just be <body>
    'Call TercaNodeStore("Document", invoice.documentElement.nodename, subHeader0.nodeValue, 0)
  Else
    Call TercaNodeInit(Invoice.documentElement.Nodename, subHeader0.Nodename, 0)
    For Each attribute0 In subHeader0.Attributes
        Call TercaAttributeStore(subHeader0.Nodename, attribute0.Name, attribute0.value)
    Next
  End If
      If subHeader0.hasChildNodes Then
      For Each subHeader1 In subHeader0.childNodes
        If subHeader1.Nodename = "#text" Then
            Call TercaNodeStore(Invoice.documentElement.Nodename, subHeader0.Nodename, subHeader1.nodeValue, 1)
        Else
            Call TercaNodeInit(subHeader0.Nodename, subHeader1.Nodename, 1)
            For Each attribute1 In subHeader1.Attributes
                Call TercaAttributeStore(subHeader1.Nodename, attribute1.Name, attribute1.value)
            Next
        End If
        If subHeader1.hasChildNodes Then
          For Each subheader2 In subHeader1.childNodes
            If subheader2.Nodename = "#text" Then
                Call TercaNodeStore(subHeader0.Nodename, subHeader1.Nodename, subheader2.nodeValue, 2)
            Else
                Call TercaNodeInit(subHeader1.Nodename, subheader2.Nodename, 2)
                For Each attribute2 In subheader2.Attributes ' good
                    Call TercaAttributeStore(subheader2.Nodename, attribute2.Name, attribute2.value)
                Next attribute2
            End If
            If subheader2.hasChildNodes Then
              For Each subheader3 In subheader2.childNodes
                If subheader3.Nodename = "#text" Then
                    Call TercaNodeStore(subHeader1.Nodename, subheader2.Nodename, subheader3.nodeValue, 3)
                Else
                    Call TercaNodeInit(subheader2.Nodename, subheader3.Nodename, 3)
                    For Each attribute3 In subheader3.Attributes
                        Call TercaAttributeStore(subheader3.Nodename, attribute3.Name, attribute3.value)
                    Next attribute3
                End If
                If subheader3.hasChildNodes Then
                  For Each subheader4 In subheader3.childNodes
                    If subheader4.Nodename = "#text" Then
                        Call TercaNodeStore(subheader2.Nodename, subheader3.Nodename, subheader4.nodeValue, 4)
                    Else
                        Call TercaNodeInit(subheader3.Nodename, subheader4.Nodename, 4)
                         
                            For Each attribute4 In subheader4.Attributes
                                Call TercaAttributeStore(subheader4.Nodename, attribute4.Name, attribute4.value)
                            Next attribute4
                         
                    End If
                                        
                    If subheader4.hasChildNodes Then
                      For Each subheader5 In subheader4.childNodes
                        If subheader5.Nodename = "#text" Then
                            Call TercaNodeStore(subheader3.Nodename, subheader4.Nodename, subheader5.nodeValue, 5)
                        Else
                            Call TercaNodeInit(subheader4.Nodename, subheader5.Nodename, 5)
                            For Each attribute5 In subheader5.Attributes
                                Call TercaAttributeStore(subheader5.Nodename, attribute5.Name, attribute5.value)
                            Next attribute5
                        End If
                        
                        If subheader5.hasChildNodes Then
                          For Each subheader6 In subheader5.childNodes
                            If subheader6.Nodename = "#text" Then
                                Call TercaNodeStore(subheader4.Nodename, subheader5.Nodename, subheader6.nodeValue, 6)
                            Else
                                Call TercaNodeInit(subheader5.Nodename, subheader6.Nodename, 6)
                                For Each attribute6 In subheader6.Attributes
                                    Call TercaAttributeStore(subheader6.Nodename, attribute6.Name, attribute6.value)
                                Next attribute6
                            End If
                            
                            If subheader6.hasChildNodes Then
                              For Each subheader7 In subheader6.childNodes
                                If subheader7.Nodename = "#text" Then
                                    Call TercaNodeStore(subheader5.Nodename, subheader6.Nodename, subheader7.nodeValue, 7)
                                Else
                                    Call TercaNodeInit(subheader6.Nodename, subheader7.Nodename, 7)
                                    For Each attribute7 In subheader7.Attributes
                                        Call TercaAttributeStore(subheader7.Nodename, attribute7.Name, attribute7.value)
                                    Next attribute7
                                End If
                                        
                                If subheader7.Nodename <> "#text" Then Call TercaNodeTerm(subheader7.Nodename, 7)
                              Next subheader7
                            End If
                            If subheader6.Nodename <> "#text" Then Call TercaNodeTerm(subheader6.Nodename, 6)
                          Next subheader6
                        End If
                                                              
                        If subheader5.Nodename <> "#text" Then Call TercaNodeTerm(subheader5.Nodename, 5)
                      Next subheader5
                    End If
                    If subheader4.Nodename <> "#text" Then Call TercaNodeTerm(subheader4.Nodename, 4)
                  Next subheader4
                End If
                If subheader3.Nodename <> "#text" Then Call TercaNodeTerm(subheader3.Nodename, 3)
              Next subheader3
              'If gboolTrace Then Printer.Print "end of sub-header2" & subheader2.nodename
            End If
            If subheader2.Nodename <> "#text" Then Call TercaNodeTerm(subheader2.Nodename, 2)
          Next subheader2
          'If gboolTrace Then Printer.Print "end of sub-header1" & subHeader1.nodename
        End If
        If subHeader1.Nodename <> "#text" Then Call TercaNodeTerm(subHeader1.Nodename, 1)
      Next subHeader1
      'If gboolTrace Then Printer.Print "end of subHeader0" & subHeader0.nodename
    End If
    If subHeader0.Nodename <> "#text" Then Call TercaNodeTerm(subHeader0.Nodename, 0)
 Next subHeader0

 If gboolPrintFlag Then
    ' this section is executed for each invoice
    
 End If
 If gboolImportFlag Then
    'MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
    'Printer.EndDoc
 End If
  
 Exit Sub
 
error_handler:
Screen.MousePointer = 1
If Invoice.parseError.errorCode <> 0 Then
    MsgBox Invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersFileName & " line  " & Invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
  
End Sub

Public Sub TercaNodeInit(ParentName As String, TagName As String, level As Integer)

' These are nodes that we use to force events

'Printer.Print TagName

Select Case TagName

Case "Address"
    'MsgBox "Address", , "Stopping"
    
Case "InvoiceHead"
    gintInvoiceCount = gintInvoiceCount + 1

'Case "InvoiceHeader"

    ' initialise all invoice header fields
    
    Call InitInvoiceHeaderAndTotals(txtSupplierCode)
    
    
    
Case "InvoiceLine", "InvoiceLineDetail"

    ' initialise all invoice line fields
    
    Call InitInvoiceLine
    
        
    
    
    
Case Else
End Select

End Sub

Public Sub TercaNodeStore(ParentName As String, TagName As String, TagValue As String, level As Integer)

' Every node with a value that needs to be output or processed needs its name in a CASE statement
' in this routine

' The CASE statement then stores the value in a global variable which is declared in General in this module

' Each Variable must be initialised in nodeInitEvent

If gboolTrace Then
    Printer.Print "NS";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print ParentName;
    Printer.CurrentX = 3000
    Printer.Print TagName;
    Printer.CurrentX = 6000
    Printer.Print TagValue
End If

Select Case Trim(ParentName)

' next tests assign address to correct variables

Case "Supplier"
    gstrAdressType = "S"
Case "Buyer"
    gstrAdressType = "B"
Case "DeliverTo"
    gstrAdressType = "D"

End Select

'*****************************************************************************************


Select Case Trim(TagName)

' InvoiceHeader fields

Case "BuyersCodeForSupplier"
    ' Terca have this the wrong way round
    gstrSuppliersCodeForBuyer = Right(TagValue, 6)
    ' now set our code for supplier
    gstrBuyersCodeForSupplier = txtSupplierCode

Case "BuyersOrderNumber"
        gstrBuyersOrderNumber = TagValue
        ' convert old order number to new branch
        If InStr(1, gstrBuyersOrderNumber, "/") Then
        gstrBuyersCallOffNumber = Mid(gstrBuyersOrderNumber, InStr(1, gstrBuyersOrderNumber, "/") + 1)
        gstrBuyersOrderNumber = Mid(gstrBuyersOrderNumber, 1, InStr(1, gstrBuyersOrderNumber, "/") - 1)
        Else
            gstrBuyersCallOffNumber = ""
            gstrBuyersOrderNumber = convertOrderNumber(gstrBuyersOrderNumber)
        End If
Case "City"
        If gstrAdressType = "D" Then gstrCity = Left(QuotesRemoved(TagValue), 30)
Case "Country"
        If gstrAdressType = "D" Then
            gstrState = Left(QuotesRemoved(TagValue), 30)
            gstrCountry = "UNITED KINGDOM"
        End If
Case "DeliveryDate"
        gdteDeliveryDate = CDate(TagValue)
Case "DeliveryNoteReference"
        gstrWork = TagValue
        gstrDeliveryNoteReference = gconstEmptyString
        ' remove any spaces
        For i = 1 To Len(Trim(gstrWork))
          If Asc(Mid(gstrWork, i, 1)) <> 32 Then
            gstrDeliveryNoteReference = Trim(gstrDeliveryNoteReference) & Mid(gstrWork, i, 1)
          End If
        Next i
        ' 25/9/07 suppress leading zero if there is one
        If Left(gstrDeliveryNoteReference, 1) = "0" Then
            gstrDeliveryNoteReference = Mid(gstrDeliveryNoteReference, 2)
        End If
        
Case "InvoiceDate"
        gdteInvoiceDate = CDate(TagValue)
        gdteTaxPointDate = CDate(TagValue)
Case "Party"
        If gstrAdressType = "D" Then
            gstrAddress1 = Left(QuotesRemoved(TagValue), 30)
            'gstrAddress2 = gconstEmptyString
            gstrAddress3 = gconstEmptyString
        End If
Case "PostCode"
        If gstrAdressType = "D" Then
            gstrPostCode = Left(QuotesRemoved(TagValue), 30)
        End If
Case "Street"
        If gstrAdressType = "D" Then
            gstrAddress2 = Left(QuotesRemoved(TagValue), 30)
        End If
Case "SuppliersInvoiceNumber"
        gstrSuppliersInvoiceNumber = TagValue
        ' 25/9/07 suppress leading zero if there is one
        If Left(gstrSuppliersInvoiceNumber, 1) = "0" Then
            gstrSuppliersInvoiceNumber = Mid(QuotesRemoved(gstrSuppliersInvoiceNumber), 2)
        End If
Case "TaxNumber"
        gstrVATCode = TagValue

    
'****************************************************************************************

' InvoiceLine fields

Case "LineNumber"
    If IsNumeric(TagValue) Then SuppliersLineNumber = CInt(TagValue)
    
Case "SuppliersProductCode"

    If gboolEAN Then
        gstrSuppliersProductCode = TagValue
    Else
        ' from 22/8/07 Terca supply product code right justified in first 18 characters
        ' and can supply rubbish after. Special shape should appear after the first 18.
        ' gstrSuppliersProductCode can be any length
        gstrSuppliersProductCode = Left(TagValue, 18)
    End If
    BuyersProductCode = gconstEmptyString
    gstrSizeShape = "STD"
    
Case "Amount"
    gcurQty = CCur(TagValue)
    


Case "UnitPrice"
    BPGBP = TagValue
    BPcurncy = TagValue

Case "LineTotal"
    gcurBPLineVal = CCur(TagValue)
    
Case "Description"
    gstrSuppliersDescription = QuotesRemoved(TagValue)
   
'*************************************************************************************
     
' InvoiceTotals


Case "LineValueTotal"
        If IsNumeric(TagValue) Then gcurInvoiceNetTotal = CCur(TagValue)
Case "TaxableTotal"
        If IsNumeric(TagValue) Then gcurInvoiceTaxableTotal = CCur(TagValue)
Case "TaxTotal"
        If IsNumeric(TagValue) Then gcurInvoiceTaxTotal = CCur(TagValue)
Case "NetPayable"
        If IsNumeric(TagValue) Then gcurInvoiceNetPayableTotal = CCur(TagValue)
Case "GrossPaymentTotal"
        If IsNumeric(TagValue) Then gcurInvoiceGrossPayableTotal = CCur(TagValue)

    
End Select
End Sub
Public Sub TercaNodeTerm(TagName As String, level As Integer)


Dim strSuppliersDescription As String * 60

' Nnodes in this section force events rather than tags that contain #text

If gboolTrace Then
    Printer.Print "NT";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print TagName
End If

Select Case TagName

Case "InvoiceLine"

    
    
    ' add line total to grand hash total
    gcurInvoiceHashTotal = gcurInvoiceHashTotal + gcurBPLineVal
    
    '
    strSuppliersDescription = gstrSuppliersDescription
        
    If gboolPrintFlag Then Call TercaInvoiceLinePrint
        
    If gboolImportFlag Then
      If gboolEAN Then
        Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, SuppliersLineNumber, gstrBuyersOrderNumber, 0, gstrBuyersCallOffNumber, "", Right(gstrSuppliersProductCode, 15), BuyersProductCode, gstrSizeShape, strSuppliersDescription, gcurQty, BPGBP, Per, gcurBPLineVal, BPDiscountPercent, BPDiscValGBP, 0, gconstEmptyString, 0, "")
      Else
        Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, SuppliersLineNumber, gstrBuyersOrderNumber, 0, gstrBuyersCallOffNumber, Right(gstrSuppliersProductCode, 15), "", BuyersProductCode, gstrSizeShape, strSuppliersDescription, gcurQty, BPGBP, Per, gcurBPLineVal, BPDiscountPercent, BPDiscValGBP, 0, gconstEmptyString, 0, "")
      End If
    End If
Case "InvoiceTo"

    ' print the invoice header
    
    If gboolPrintFlag Then Call InvoiceHeaderPrint
    
Case "InvoiceTotal"

    If gboolPrintFlag Then Call InvoiceTrailerPrint
        
    If Not gboolImportFlag Then Exit Sub
    
    ' Lines have already been imported. Import the Invoice Header into dbo_EDI_in_Header
    
    ' check that the invoice header isnt already in this batch
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has already been transferred"
      Exit Sub
    End If
    
    ' now create the invoice header
    
    ' 3 dates could have been sent to us - InvoiceDate, DeliveryDate, TaxPointDate
    ' if DeliveryDate is still 01/01/1900 then set it to InvoiceDate
    If gdteDeliveryDate = gconst1900 Then gdteDeliveryDate = gdteInvoiceDate
    
    If gcurInvoiceHashTotal <> gcurInvoiceNetTotal Then
        MsgBox "Invoice says " & gcurInvoiceNetTotal & " we calculate " & gcurInvoiceHashTotal, , "Invoice " & gstrSuppliersInvoiceNumber & " doesn't add up"
        Exit Sub
    End If
    
    Call createEDIInvoiceHeader(Mid(gstrSourceFileName, Len(gstrFilePath) + 1))
    
    ' lastly check that the invoice has been created OK
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If Not OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has not been transferred"
      End
    End If
    
    Call printBatchReportLIne
    
    If Not gboolImportFlag Then Exit Sub
    
copyToArchive:

    ' copy source file to archive folder
    
    'MsgBox "Copying to archive"
    
    FileCopy gstrSourceFileName, gstrTargetFileName
    
    ' delete original file
    
    Kill gstrSourceFileName
    
    ' cant delete invoices from the drop down filelist1 because the listcount was set
    ' highlight the line
    fileList1.ListIndex = gintListIndex - 1
    DoEvents
    

Case "Invoices"

    Printer.EndDoc
    
    
    
    
Case Else
End Select

End Sub



Public Sub getEDIInvoiceHeader(BuyersCodeForsupplier As String, SuppliersInvoiceNumber As String)

OK = False
qsql = "SELECT * FROM dbo_EDI_in_Invoice_Head"
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & BuyersCodeForsupplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & SuppliersInvoiceNumber & "'"

Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTemp.BOF And rsTemp.EOF Then Exit Sub
OK = True
End Sub

Public Sub HansonInvoiceProcess(SuppliersFileName)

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
Dim subheader5 As IXMLDOMNode
Dim attribute5 As IXMLDOMAttribute
Dim subheader6 As IXMLDOMNode
Dim attribute6 As IXMLDOMAttribute
Dim subheader7 As IXMLDOMNode
Dim attribute7 As IXMLDOMAttribute


Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

' check that Inbox is empty


firstflag = True

gstrFilePath = fileList1.Path & "\"
gstrSourceFileName = gstrFilePath & Trim(SuppliersFileName)
gstrTargetFileName = gstrFilePath & "Archive\" & Trim(SuppliersFileName)

If GetAttr(gstrSourceFileName) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & gstrSourceFileName, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set Invoice = New DOMDocument
 Invoice.Load (gstrSourceFileName)
 
 

If gboolImportFlag Then Printer.Print "EDIin Report for " & Trim(SuppliersFileName) & " on " & Format(Now, "dd/mm/yyyy hh:mm")
Printer.Print

' this transfers the invoice to SQL tables

times (14)
 
For Each subHeader0 In Invoice.documentElement.childNodes
  If subHeader0.Nodename = "#text" Then
    ' ignore, this will just be <body>
    'Call HansonNodeStore("Document", invoice.documentElement.nodename, subHeader0.nodeValue, 0)
  Else
    Call HansonNodeInit(Invoice.documentElement.Nodename, subHeader0.Nodename, 0)
    For Each attribute0 In subHeader0.Attributes
        Call HansonAttributeStore(subHeader0.Nodename, attribute0.Name, attribute0.value)
    Next
  End If
      If subHeader0.hasChildNodes Then
      For Each subHeader1 In subHeader0.childNodes
        If subHeader1.Nodename = "#text" Then
            Call HansonNodeStore(Invoice.documentElement.Nodename, subHeader0.Nodename, subHeader1.nodeValue, 1)
        Else
            Call HansonNodeInit(subHeader0.Nodename, subHeader1.Nodename, 1)
            For Each attribute1 In subHeader1.Attributes
                Call HansonAttributeStore(subHeader1.Nodename, attribute1.Name, attribute1.value)
            Next
        End If
        If subHeader1.hasChildNodes Then
          For Each subheader2 In subHeader1.childNodes
            If subheader2.Nodename = "#text" Then
                Call HansonNodeStore(subHeader0.Nodename, subHeader1.Nodename, subheader2.nodeValue, 2)
            Else
                Call HansonNodeInit(subHeader1.Nodename, subheader2.Nodename, 2)
                For Each attribute2 In subheader2.Attributes ' good
                    Call HansonAttributeStore(subheader2.Nodename, attribute2.Name, attribute2.value)
                Next attribute2
            End If
            If subheader2.hasChildNodes Then
              For Each subheader3 In subheader2.childNodes
                If subheader3.Nodename = "#text" Then
                    Call HansonNodeStore(subHeader1.Nodename, subheader2.Nodename, subheader3.nodeValue, 3)
                Else
                    Call HansonNodeInit(subheader2.Nodename, subheader3.Nodename, 3)
                    For Each attribute3 In subheader3.Attributes
                        Call HansonAttributeStore(subheader3.Nodename, attribute3.Name, attribute3.value)
                    Next attribute3
                End If
                If subheader3.hasChildNodes Then
                  For Each subheader4 In subheader3.childNodes
                    If subheader4.Nodename = "#text" Then
                        Call HansonNodeStore(subheader2.Nodename, subheader3.Nodename, subheader4.nodeValue, 4)
                    Else
                        Call HansonNodeInit(subheader3.Nodename, subheader4.Nodename, 4)
                        For Each attribute4 In subheader4.Attributes
                            Call HansonAttributeStore(subheader4.Nodename, attribute4.Name, attribute4.value)
                        Next attribute4
                    End If
                                        
                    If subheader4.hasChildNodes Then
                      For Each subheader5 In subheader4.childNodes
                        If subheader5.Nodename = "#text" Then
                            Call HansonNodeStore(subheader3.Nodename, subheader4.Nodename, subheader5.nodeValue, 5)
                        Else
                            Call HansonNodeInit(subheader4.Nodename, subheader5.Nodename, 5)
                            For Each attribute5 In subheader5.Attributes
                                Call HansonAttributeStore(subheader5.Nodename, attribute5.Name, attribute5.value)
                            Next attribute5
                        End If
                        
                        If subheader5.hasChildNodes Then
                          For Each subheader6 In subheader5.childNodes
                            If subheader6.Nodename = "#text" Then
                                Call HansonNodeStore(subheader4.Nodename, subheader5.Nodename, subheader6.nodeValue, 6)
                            Else
                                Call HansonNodeInit(subheader5.Nodename, subheader6.Nodename, 6)
                                For Each attribute6 In subheader6.Attributes
                                    Call HansonAttributeStore(subheader6.Nodename, attribute6.Name, attribute6.value)
                                Next attribute6
                            End If
                            
                            If subheader6.hasChildNodes Then
                              For Each subheader7 In subheader6.childNodes
                                If subheader7.Nodename = "#text" Then
                                    Call HansonNodeStore(subheader5.Nodename, subheader6.Nodename, subheader7.nodeValue, 7)
                                Else
                                    Call HansonNodeInit(subheader6.Nodename, subheader7.Nodename, 7)
                                    For Each attribute7 In subheader7.Attributes
                                        Call HansonAttributeStore(subheader7.Nodename, attribute7.Name, attribute7.value)
                                    Next attribute7
                                End If
                                        
                                If subheader7.Nodename <> "#text" Then Call HansonNodeTerm(subheader7.Nodename, 7)
                              Next subheader7
                            End If
                            If subheader6.Nodename <> "#text" Then Call HansonNodeTerm(subheader6.Nodename, 6)
                          Next subheader6
                        End If
                                                              
                        If subheader5.Nodename <> "#text" Then Call HansonNodeTerm(subheader5.Nodename, 5)
                      Next subheader5
                    End If
                    If subheader4.Nodename <> "#text" Then Call HansonNodeTerm(subheader4.Nodename, 4)
                  Next subheader4
                End If
                If subheader3.Nodename <> "#text" Then Call HansonNodeTerm(subheader3.Nodename, 3)
              Next subheader3
              'If gboolTrace Then Printer.Print "end of sub-header2" & subheader2.nodename
            End If
            If subheader2.Nodename <> "#text" Then Call HansonNodeTerm(subheader2.Nodename, 2)
          Next subheader2
          'If gboolTrace Then Printer.Print "end of sub-header1" & subHeader1.nodename
        End If
        If subHeader1.Nodename <> "#text" Then Call HansonNodeTerm(subHeader1.Nodename, 1)
      Next subHeader1
      'If gboolTrace Then Printer.Print "end of subHeader0" & subHeader0.nodename
    End If
    If subHeader0.Nodename <> "#text" Then Call HansonNodeTerm(subHeader0.Nodename, 0)
 Next subHeader0

 If gboolPrintFlag Then
    MsgBox gintInvoiceCount & " invoices printed OK", , "Print Invoices"
 End If
 If gboolImportFlag Then
     MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
 End If
  
 Exit Sub
 
error_handler:
Screen.MousePointer = 1
If Invoice.parseError.errorCode <> 0 Then
    MsgBox Invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersFileName & " line  " & Invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
  
End Sub

Public Sub GiddingsInvoiceProcess(SuppliersFileName)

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
Dim subheader5 As IXMLDOMNode
Dim attribute5 As IXMLDOMAttribute
Dim subheader6 As IXMLDOMNode
Dim attribute6 As IXMLDOMAttribute
Dim subheader7 As IXMLDOMNode
Dim attribute7 As IXMLDOMAttribute


Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

' check that Inbox is empty


firstflag = True

gstrFilePath = fileList1.Path & "\"
gstrSourceFileName = gstrFilePath & Trim(SuppliersFileName)
gstrTargetFileName = gstrFilePath & "Archive\" & Trim(SuppliersFileName)

If GetAttr(gstrSourceFileName) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & gstrSourceFileName, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set Invoice = New DOMDocument
 Invoice.Load (gstrSourceFileName)
 
 

If gboolImportFlag Then Printer.Print "EDIin Report for " & Trim(SuppliersFileName) & " on " & Format(Now, "dd/mm/yyyy hh:mm")
Printer.Print

' this transfers the invoice to SQL tables

times (14)
 
For Each subHeader0 In Invoice.documentElement.childNodes
  If subHeader0.Nodename = "#text" Then
    ' ignore, this will just be <body>
    'Call GiddingsNodeStore("Document", invoice.documentElement.nodename, subHeader0.nodeValue, 0)
  Else
    Call GiddingsNodeInit(Invoice.documentElement.Nodename, subHeader0.Nodename, 0)
    For Each attribute0 In subHeader0.Attributes
        Call GiddingsAttributeStore(subHeader0.Nodename, attribute0.Name, attribute0.value)
    Next
  End If
      If subHeader0.hasChildNodes Then
      For Each subHeader1 In subHeader0.childNodes
        If subHeader1.Nodename = "#text" Then
            Call GiddingsNodeStore(Invoice.documentElement.Nodename, subHeader0.Nodename, subHeader1.nodeValue, 1)
        Else
            Call GiddingsNodeInit(subHeader0.Nodename, subHeader1.Nodename, 1)
            For Each attribute1 In subHeader1.Attributes
                Call GiddingsAttributeStore(subHeader1.Nodename, attribute1.Name, attribute1.value)
            Next
        End If
        If subHeader1.hasChildNodes Then
          For Each subheader2 In subHeader1.childNodes
            If subheader2.Nodename = "#text" Then
                Call GiddingsNodeStore(subHeader0.Nodename, subHeader1.Nodename, subheader2.nodeValue, 2)
            Else
                Call GiddingsNodeInit(subHeader1.Nodename, subheader2.Nodename, 2)
                For Each attribute2 In subheader2.Attributes ' good
                    Call GiddingsAttributeStore(subheader2.Nodename, attribute2.Name, attribute2.value)
                Next attribute2
            End If
            If subheader2.hasChildNodes Then
              For Each subheader3 In subheader2.childNodes
                If subheader3.Nodename = "#text" Then
                    Call GiddingsNodeStore(subHeader1.Nodename, subheader2.Nodename, subheader3.nodeValue, 3)
                Else
                    Call GiddingsNodeInit(subheader2.Nodename, subheader3.Nodename, 3)
                    For Each attribute3 In subheader3.Attributes
                        Call GiddingsAttributeStore(subheader3.Nodename, attribute3.Name, attribute3.value)
                    Next attribute3
                End If
                If subheader3.hasChildNodes Then
                  For Each subheader4 In subheader3.childNodes
                    If subheader4.Nodename = "#text" Then
                        Call GiddingsNodeStore(subheader2.Nodename, subheader3.Nodename, subheader4.nodeValue, 4)
                    Else
                        Call GiddingsNodeInit(subheader3.Nodename, subheader4.Nodename, 4)
                        For Each attribute4 In subheader4.Attributes
                            Call GiddingsAttributeStore(subheader4.Nodename, attribute4.Name, attribute4.value)
                        Next attribute4
                    End If
                                        
                    If subheader4.hasChildNodes Then
                      For Each subheader5 In subheader4.childNodes
                        If subheader5.Nodename = "#text" Then
                            Call GiddingsNodeStore(subheader3.Nodename, subheader4.Nodename, subheader5.nodeValue, 5)
                        Else
                            Call GiddingsNodeInit(subheader4.Nodename, subheader5.Nodename, 5)
                            For Each attribute5 In subheader5.Attributes
                                Call GiddingsAttributeStore(subheader5.Nodename, attribute5.Name, attribute5.value)
                            Next attribute5
                        End If
                        
                        If subheader5.hasChildNodes Then
                          For Each subheader6 In subheader5.childNodes
                            If subheader6.Nodename = "#text" Then
                                Call GiddingsNodeStore(subheader4.Nodename, subheader5.Nodename, subheader6.nodeValue, 6)
                            Else
                                Call GiddingsNodeInit(subheader5.Nodename, subheader6.Nodename, 6)
                                For Each attribute6 In subheader6.Attributes
                                    Call GiddingsAttributeStore(subheader6.Nodename, attribute6.Name, attribute6.value)
                                Next attribute6
                            End If
                            
                            If subheader6.hasChildNodes Then
                              For Each subheader7 In subheader6.childNodes
                                If subheader7.Nodename = "#text" Then
                                    Call GiddingsNodeStore(subheader5.Nodename, subheader6.Nodename, subheader7.nodeValue, 7)
                                Else
                                    Call GiddingsNodeInit(subheader6.Nodename, subheader7.Nodename, 7)
                                    For Each attribute7 In subheader7.Attributes
                                        Call GiddingsAttributeStore(subheader7.Nodename, attribute7.Name, attribute7.value)
                                    Next attribute7
                                End If
                                        
                                If subheader7.Nodename <> "#text" Then Call GiddingsNodeTerm(subheader7.Nodename, 7)
                              Next subheader7
                            End If
                            If subheader6.Nodename <> "#text" Then Call GiddingsNodeTerm(subheader6.Nodename, 6)
                          Next subheader6
                        End If
                                                              
                        If subheader5.Nodename <> "#text" Then Call GiddingsNodeTerm(subheader5.Nodename, 5)
                      Next subheader5
                    End If
                    If subheader4.Nodename <> "#text" Then Call GiddingsNodeTerm(subheader4.Nodename, 4)
                  Next subheader4
                End If
                If subheader3.Nodename <> "#text" Then Call GiddingsNodeTerm(subheader3.Nodename, 3)
              Next subheader3
              'If gboolTrace Then Printer.Print "end of sub-header2" & subheader2.nodename
            End If
            If subheader2.Nodename <> "#text" Then Call GiddingsNodeTerm(subheader2.Nodename, 2)
          Next subheader2
          'If gboolTrace Then Printer.Print "end of sub-header1" & subHeader1.nodename
        End If
        If subHeader1.Nodename <> "#text" Then Call GiddingsNodeTerm(subHeader1.Nodename, 1)
      Next subHeader1
      'If gboolTrace Then Printer.Print "end of subHeader0" & subHeader0.nodename
    End If
    If subHeader0.Nodename <> "#text" Then Call GiddingsNodeTerm(subHeader0.Nodename, 0)
 Next subHeader0

 If gboolPrintFlag Then
    MsgBox gintInvoiceCount & " invoices printed OK", , "Print Invoices"
 End If
 If gboolImportFlag Then
     MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
 End If
  
 Exit Sub
 
error_handler:
Screen.MousePointer = 1
If Invoice.parseError.errorCode <> 0 Then
    MsgBox Invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersFileName & " line  " & Invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
  
End Sub
Public Sub NaylorInvoiceProcess(SuppliersFileName)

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
Dim subheader5 As IXMLDOMNode
Dim attribute5 As IXMLDOMAttribute
Dim subheader6 As IXMLDOMNode
Dim attribute6 As IXMLDOMAttribute
Dim subheader7 As IXMLDOMNode
Dim attribute7 As IXMLDOMAttribute


Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

' check that Inbox is empty


firstflag = True

gstrFilePath = fileList1.Path
gstrSourceFileName = gstrFilePath & "\" & Trim(SuppliersFileName)
gstrTargetFileName = gstrFilePath & "Archive\" & Trim(SuppliersFileName)

If GetAttr(gstrSourceFileName) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & gstrSourceFileName, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set Invoice = New DOMDocument
 Invoice.Load (gstrSourceFileName)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodeValue

 Exit Sub
 
Label2:
  
 ' this bit reads a node
 
 sfieldname = "InvoiceHead"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodeValue, , subHeader0.Nodename
 Exit Sub
 
Label3:

' this transfers the invoice to SQL tables

Printer.FontName = "courier"
 
For Each subHeader0 In Invoice.documentElement.childNodes
  If subHeader0.Nodename = "#comment" Then
    ' ignore, this will just be <body>
    'Call NaylorNodeStore("Document", invoice.documentElement.nodename, subHeader0.nodeValue, 0)
  Else
    Call NaylorNodeInitt(Invoice.documentElement.Nodename, subHeader0.Nodename, 0)
    For Each attribute0 In subHeader0.Attributes
        Call NaylorAttributeStore(subHeader0.Nodename, attribute0.Name, attribute0.value)
    Next
  End If
      If subHeader0.hasChildNodes Then
      For Each subHeader1 In subHeader0.childNodes
        If subHeader1.Nodename = "#comment" Or subHeader1.Nodename = "#text" Then
            Call NaylorNodeStore(Invoice.documentElement.Nodename, subHeader0.Nodename, subHeader1.nodeValue, 1)
        Else
            Call NaylorNodeInitt(subHeader0.Nodename, subHeader1.Nodename, 1)
            For Each attribute1 In subHeader1.Attributes
                Call NaylorAttributeStore(subHeader1.Nodename, attribute1.Name, attribute1.value)
            Next
        End If
        If subHeader1.hasChildNodes Then
          For Each subheader2 In subHeader1.childNodes
            If subheader2.Nodename = "#comment" Or subheader2.Nodename = "#text" Then
                Call NaylorNodeStore(subHeader0.Nodename, subHeader1.Nodename, subheader2.nodeValue, 2)
            Else
                Call NaylorNodeInitt(subHeader1.Nodename, subheader2.Nodename, 2)
                For Each attribute2 In subheader2.Attributes ' good
                    Call NaylorAttributeStore(subheader2.Nodename, attribute2.Name, attribute2.value)
                Next attribute2
            End If
            If subheader2.hasChildNodes Then
              For Each subheader3 In subheader2.childNodes
                If subheader3.Nodename = "#comment" Or subheader3.Nodename = "#text" Then
                    Call NaylorNodeStore(subHeader1.Nodename, subheader2.Nodename, subheader3.nodeValue, 3)
                Else
                    Call NaylorNodeInitt(subheader2.Nodename, subheader3.Nodename, 3)
                    For Each attribute3 In subheader3.Attributes
                        Call NaylorAttributeStore(subheader3.Nodename, attribute3.Name, attribute3.value)
                    Next attribute3
                End If
                If subheader3.hasChildNodes Then
                  For Each subheader4 In subheader3.childNodes
                    If subheader4.Nodename = "#text" Then
                        Call NaylorNodeStore(subheader2.Nodename, subheader3.Nodename, subheader4.nodeValue, 4)
                    Else
                        Call NaylorNodeInitt(subheader3.Nodename, subheader4.Nodename, 4)
                         
                            For Each attribute4 In subheader4.Attributes
                                Call NaylorAttributeStore(subheader4.Nodename, attribute4.Name, attribute4.value)
                            Next attribute4
                         
                    End If
                                        
                    If subheader4.hasChildNodes Then
                      For Each subheader5 In subheader4.childNodes
                        If subheader5.Nodename = "#text" Then
                            Call NaylorNodeStore(subheader3.Nodename, subheader4.Nodename, subheader5.nodeValue, 5)
                        Else
                            Call NaylorNodeInitt(subheader4.Nodename, subheader5.Nodename, 5)
                            For Each attribute5 In subheader5.Attributes
                                Call NaylorAttributeStore(subheader5.Nodename, attribute5.Name, attribute5.value)
                            Next attribute5
                        End If
                        
                        If subheader5.hasChildNodes Then
                          For Each subheader6 In subheader5.childNodes
                            If subheader6.Nodename = "#text" Then
                                Call NaylorNodeStore(subheader4.Nodename, subheader5.Nodename, subheader6.nodeValue, 6)
                            Else
                                Call NaylorNodeInitt(subheader5.Nodename, subheader6.Nodename, 6)
                                For Each attribute6 In subheader6.Attributes
                                    Call NaylorAttributeStore(subheader6.Nodename, attribute6.Name, attribute6.value)
                                Next attribute6
                            End If
                            
                            If subheader6.hasChildNodes Then
                              For Each subheader7 In subheader6.childNodes
                                If subheader7.Nodename = "#text" Then
                                    Call NaylorNodeStore(subheader5.Nodename, subheader6.Nodename, subheader7.nodeValue, 7)
                                Else
                                    Call NaylorNodeInitt(subheader6.Nodename, subheader7.Nodename, 7)
                                    For Each attribute7 In subheader7.Attributes
                                        Call NaylorAttributeStore(subheader7.Nodename, attribute7.Name, attribute7.value)
                                    Next attribute7
                                End If
                                        
                                If subheader7.Nodename <> "#text" Then Call NaylorNodeTerm(subheader7.Nodename, 7)
                              Next subheader7
                            End If
                            If subheader6.Nodename <> "#text" Then Call NaylorNodeTerm(subheader6.Nodename, 6)
                          Next subheader6
                        End If
                                                              
                        If subheader5.Nodename <> "#text" Then Call NaylorNodeTerm(subheader5.Nodename, 5)
                      Next subheader5
                    End If
                    If subheader4.Nodename <> "#text" Then Call NaylorNodeTerm(subheader4.Nodename, 4)
                  Next subheader4
                End If
                If subheader3.Nodename <> "#text" Then Call NaylorNodeTerm(subheader3.Nodename, 3)
              Next subheader3
              'If gboolTrace Then Printer.Print "end of sub-header2" & subheader2.nodename
            End If
            If subheader2.Nodename <> "#text" Then Call NaylorNodeTerm(subheader2.Nodename, 2)
          Next subheader2
          'If gboolTrace Then Printer.Print "end of sub-header1" & subHeader1.nodename
        End If
        If subHeader1.Nodename <> "#text" Then Call NaylorNodeTerm(subHeader1.Nodename, 1)
      Next subHeader1
      'If gboolTrace Then Printer.Print "end of subHeader0" & subHeader0.nodename
    End If
    If subHeader0.Nodename <> "#text" Then Call NaylorNodeTerm(subHeader0.Nodename, 0)
 Next subHeader0

 If gboolPrintFlag Then
    ' this section is executed for each invoice
    
 End If
 If gboolImportFlag Then
    'MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
    'Printer.EndDoc
 End If
  
 Exit Sub
 
error_handler:
Screen.MousePointer = 1
If Invoice.parseError.errorCode <> 0 Then
    MsgBox Invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersFileName & " line  " & Invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
  
End Sub
Public Sub HansonInvoicePrint(SuppliersFileName)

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




Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

gboolTrace = False
firstflag = True

' look for file called SuppliersFileName in directory filelist1.path
gstrFilePath = fileList1.Path & "\"
gstrSourceFileName = gstrFilePath & Trim(SuppliersFileName)

If GetAttr(gstrSourceFileName) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & gstrSourceFileName, , "Conversion aborting"
Exit Sub

invoice_exists:

Set Invoice = New DOMDocument
 
 ' next line calls the DOM parser
 Screen.MousePointer = 11
 Invoice.Load (gstrSourceFileName)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodeValue

 Exit Sub
 
Label2:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodeValue, , subHeader0.Nodename
 Exit Sub
 
Label3:

' this prints the invoices
courier (14)
Printer.Print "HANSON TRADE " & UCase(Invoice.documentElement.Nodename)
Printer.FontSize = 10
Printer.Print

For Each subHeader0 In Invoice.documentElement.childNodes
    If subHeader0.Nodename = "#text" Then
        If gboolTrace Then
            Printer.Print "* ";
            Printer.Print Invoice.documentElement.Nodename & " = " & subHeader0.nodeValue
        Else
            Call HansonNodePrint("na", Invoice.documentElement.Nodename, subHeader0.nodeValue)
        End If
    Else
        For Each attribute0 In subHeader0.Attributes
            If gboolTrace Then Printer.Print "- " & attribute0.Name & "::" & attribute0.value
        Next attribute0
    End If
    If subHeader0.hasChildNodes Then
        For Each subHeader1 In subHeader0.childNodes
            If subHeader1.Nodename = "#text" Then
                If gboolTrace Then
                    Printer.Print "** ";
                    Printer.Print subHeader0.Nodename & " = " & subHeader1.nodeValue
                Else
                    Call HansonNodePrint(Invoice.documentElement.Nodename, subHeader0.Nodename, subHeader1.nodeValue)
                End If
            Else
                For Each attribute1 In subHeader1.Attributes
                    If gboolTrace Then Printer.Print "-- " & attribute1.Name & "::" & attribute1.value
                Next attribute1
            End If
            If subHeader1.hasChildNodes Then
                For Each subheader2 In subHeader1.childNodes
                    If subheader2.Nodename = "#text" Then
                        If gboolTrace Then
                            Printer.Print "*** ";
                            Printer.Print subHeader1.Nodename & " = " & subheader2.nodeValue
                        Else
                            Call HansonNodePrint(subHeader0.Nodename, subHeader1.Nodename, subheader2.nodeValue)
                        End If
                    Else
                        For Each attribute2 In subheader2.Attributes
                            If gboolTrace Then Printer.Print "--- " & attribute2.Name & "::" & attribute2.value
                        Next attribute2
                    End If
                    If subheader2.hasChildNodes Then
                        For Each subheader3 In subheader2.childNodes
                            If subheader3.Nodename = "#text" Then
                                If gboolTrace Then
                                    Printer.Print "**** ";
                                    Printer.Print subheader2.Nodename & " = " & subheader3.nodeValue
                                Else
                                    Call HansonNodePrint(subHeader1.Nodename, subheader2.Nodename, subheader3.nodeValue)
                                End If
                            Else
                                For Each attribute3 In subheader3.Attributes
                                    If gboolTrace Then Printer.Print "---- " & attribute3.Name & "::" & attribute3.value
                                Next attribute3
                            End If
                            If subheader3.hasChildNodes Then
                                For Each subheader4 In subheader3.childNodes
                                    If subheader4.Nodename = "#text" Then
                                        If gboolTrace Then
                                            Printer.Print "***** ";
                                            Printer.Print subheader3.Nodename & " = " & subheader4.nodeValue
                                        Else
                                            Call HansonNodePrint(subheader2.Nodename, subheader3.Nodename, subheader4.nodeValue)
                                        End If
                                    Else
                                        For Each attribute4 In subheader4.Attributes
                                            If gboolTrace Then Printer.Print "----- " & attribute4.Name & "::" & attribute4.value
                                        Next attribute4
                                    End If
                                'If gboolTrace Then Printer.Print "end of sub-header4" & subheader4.nodename
                                Next subheader4
                            End If
                        'If gboolTrace Then Printer.Print "end of sub-header3" & subheader3.nodename
                        Next subheader3
                    End If
                'If gboolTrace Then Printer.Print "end of sub-header2" & subheader2.nodename
                Next subheader2
            End If
       ' If gboolTrace Then Printer.Print "end of sub-header1" & subHeader1.nodename
        Next subHeader1
    End If
'If gboolTrace Then Printer.Print "end of subHeader0" & subHeader0.nodename
Next subHeader0
Printer.EndDoc
 Screen.MousePointer = 1
Exit Sub
 
error_handler:
Screen.MousePointer = 1
If Invoice.parseError.errorCode <> 0 Then
    MsgBox Invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersFileName & " line  " & Invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
 
End Sub
Public Sub IbstockAttributeStore(Nodename As String, attributeName As String, attributeStore As String)

If gboolTrace Then
    Printer.Print "AS";
   ' Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print Nodename;
    Printer.CurrentX = 3000
    Printer.Print attributeName;
    Printer.CurrentX = 6000
    Printer.Print attributeStore
End If

Select Case Trim(attributeName)
    Case "UOMDescription"
        If Trim(attributeStore) = "MIL" Then
            Per = SetTMPer(attributeStore)
            GoTo FRED
        End If
        If Trim(attributeStore) = "PCE" Then
            Per = SetTMPer(attributeStore)
            GoTo FRED
        End If
        If Trim(attributeStore) = "NMB" Then
            Per = SetTMPer(attributeStore)
            GoTo FRED
        End If
        
        MsgBox attributeStore, , "Cant find unit of measure"
FRED:
    Case "UOMCode"
    Case "Code"
        If Trim(attributeStore) = "S" Then
        '    Printer.Print " 17.5% "
        End If
    Case Else
End Select

End Sub

Public Sub KeepmoatAttributePrint(attributeName As String, attributeStore As String)

Select Case Trim(attributeName)
    Case "UOMDescription"
        If Trim(attributeStore) = "MIL" Then
            Per = SetTMPer(attributeStore)
            GoTo FRED
        End If
        If Trim(attributeStore) = "PCE" Then
            Per = SetTMPer(attributeStore)
            GoTo FRED
        End If
        MsgBox attributeStore, , "Cant find unit of measure"
FRED:
    Case "UOMCode"
    Case Else
End Select

End Sub

Public Sub IbstockInvoiceProcess(SuppliersFileName)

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
Dim subheader5 As IXMLDOMNode
Dim attribute5 As IXMLDOMAttribute
Dim subheader6 As IXMLDOMNode
Dim attribute6 As IXMLDOMAttribute
Dim subheader7 As IXMLDOMNode
Dim attribute7 As IXMLDOMAttribute


Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

' check that Inbox is empty

firstflag = True

gstrFilePath = fileList1.Path & "\"
gstrSourceFileName = gstrFilePath & Trim(SuppliersFileName)
gstrTargetFileName = gstrFilePath & "Archive\" & Trim(SuppliersFileName)

If GetAttr(gstrSourceFileName) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & gstrSourceFileName, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set Invoice = New DOMDocument
 Invoice.Load (gstrSourceFileName)
 
' this transfers the invoice to SQL tables

Printer.FontName = "courier"
 
For Each subHeader0 In Invoice.documentElement.childNodes
  If subHeader0.Nodename = "#text" Then
    'MsgBox invoice.documentElement.nodename
    ' ignore, this will just be <body>
    'Call IbstockNodeStore(invoice.documentElement.nodename, subHeader0.nodename, subHeader0.nodeValue, 0)
  Else
    Call IbstockNodeInit(Invoice.documentElement.Nodename, subHeader0.Nodename, 0)
    For Each attribute0 In subHeader0.Attributes
        Call IbstockAttributeStore(subHeader0.Nodename, attribute0.Name, attribute0.value)
    Next
  End If
      If subHeader0.hasChildNodes Then
      For Each subHeader1 In subHeader0.childNodes
        If subHeader1.Nodename = "#text" Then
            Call IbstockNodeStore(Invoice.documentElement.Nodename, subHeader0.Nodename, subHeader1.nodeValue, 1)
        Else
            Call IbstockNodeInit(subHeader0.Nodename, subHeader1.Nodename, 1)
            For Each attribute1 In subHeader1.Attributes
                Call IbstockAttributeStore(subHeader1.Nodename, attribute1.Name, attribute1.value)
            Next
        End If
        If subHeader1.hasChildNodes Then
          For Each subheader2 In subHeader1.childNodes
            If subheader2.Nodename = "#text" Then
                Call IbstockNodeStore(subHeader0.Nodename, subHeader1.Nodename, subheader2.nodeValue, 2)
            Else
                Call IbstockNodeInit(subHeader1.Nodename, subheader2.Nodename, 2)
                For Each attribute2 In subheader2.Attributes ' good
                    Call IbstockAttributeStore(subheader2.Nodename, attribute2.Name, attribute2.value)
                Next attribute2
            End If
            If subheader2.hasChildNodes Then
              For Each subheader3 In subheader2.childNodes
                If subheader3.Nodename = "#text" Then
                    Call IbstockNodeStore(subHeader1.Nodename, subheader2.Nodename, subheader3.nodeValue, 3)
                Else
                    Call IbstockNodeInit(subheader2.Nodename, subheader3.Nodename, 3)
                    For Each attribute3 In subheader3.Attributes
                        Call IbstockAttributeStore(subheader3.Nodename, attribute3.Name, attribute3.value)
                    Next attribute3
                End If
                If subheader3.hasChildNodes Then
                  For Each subheader4 In subheader3.childNodes
                    If subheader4.Nodename = "#text" Then
                        Call IbstockNodeStore(subheader2.Nodename, subheader3.Nodename, subheader4.nodeValue, 4)
                    Else
                        Call IbstockNodeInit(subheader3.Nodename, subheader4.Nodename, 4)
                         
                            For Each attribute4 In subheader4.Attributes
                                Call IbstockAttributeStore(subheader4.Nodename, attribute4.Name, attribute4.value)
                            Next attribute4
                         
                    End If
                                        
                    If subheader4.hasChildNodes Then
                      For Each subheader5 In subheader4.childNodes
                        If subheader5.Nodename = "#text" Then
                            Call IbstockNodeStore(subheader3.Nodename, subheader4.Nodename, subheader5.nodeValue, 5)
                        Else
                            Call IbstockNodeInit(subheader4.Nodename, subheader5.Nodename, 5)
                            For Each attribute5 In subheader5.Attributes
                                Call IbstockAttributeStore(subheader5.Nodename, attribute5.Name, attribute5.value)
                            Next attribute5
                        End If
                        
                        If subheader5.hasChildNodes Then
                          For Each subheader6 In subheader5.childNodes
                            If subheader6.Nodename = "#text" Then
                                Call IbstockNodeStore(subheader4.Nodename, subheader5.Nodename, subheader6.nodeValue, 6)
                            Else
                                Call IbstockNodeInit(subheader5.Nodename, subheader6.Nodename, 6)
                                For Each attribute6 In subheader6.Attributes
                                    Call IbstockAttributeStore(subheader6.Nodename, attribute6.Name, attribute6.value)
                                Next attribute6
                            End If
                            
                            If subheader6.hasChildNodes Then
                              For Each subheader7 In subheader6.childNodes
                                If subheader7.Nodename = "#text" Then
                                    Call IbstockNodeStore(subheader5.Nodename, subheader6.Nodename, subheader7.nodeValue, 7)
                                Else
                                    Call IbstockNodeInit(subheader6.Nodename, subheader7.Nodename, 7)
                                    For Each attribute7 In subheader7.Attributes
                                        Call IbstockAttributeStore(subheader7.Nodename, attribute7.Name, attribute7.value)
                                    Next attribute7
                                End If
                                        
                                If subheader7.Nodename <> "#text" Then Call IbstockNodeTerm(subheader7.Nodename, 7)
                              Next subheader7
                            End If
                            If subheader6.Nodename <> "#text" Then Call IbstockNodeTerm(subheader6.Nodename, 6)
                          Next subheader6
                        End If
                                                              
                        If subheader5.Nodename <> "#text" Then Call IbstockNodeTerm(subheader5.Nodename, 5)
                      Next subheader5
                    End If
                    If subheader4.Nodename <> "#text" Then Call IbstockNodeTerm(subheader4.Nodename, 4)
                  Next subheader4
                End If
                If subheader3.Nodename <> "#text" Then Call IbstockNodeTerm(subheader3.Nodename, 3)
              Next subheader3
              'If gboolTrace Then Printer.Print "end of sub-header2" & subheader2.nodename
            End If
            If subheader2.Nodename <> "#text" Then Call IbstockNodeTerm(subheader2.Nodename, 2)
          Next subheader2
          'If gboolTrace Then Printer.Print "end of sub-header1" & subHeader1.nodename
        End If
        If subHeader1.Nodename <> "#text" Then Call IbstockNodeTerm(subHeader1.Nodename, 1)
      Next subHeader1
      'If gboolTrace Then Printer.Print "end of subHeader0" & subHeader0.nodename
    End If
    If subHeader0.Nodename <> "#text" Then Call IbstockNodeTerm(subHeader0.Nodename, 0)
 Next subHeader0

 If gboolPrintFlag Then
    ' this section is executed for each invoice
    
 End If
 If gboolImportFlag Then
    'MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
    'Printer.EndDoc
 End If
  
 Exit Sub
 
error_handler:
Screen.MousePointer = 1
If Invoice.parseError.errorCode <> 0 Then
    MsgBox Invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersFileName & " line  " & Invoice.parseError.Line
    Exit Sub
End If
 
 
End Sub


Public Sub KeepmoatInvoicePrint(SuppliersFileName)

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




Dim spattern As String
Dim sfieldname As String
Dim firstflag As Boolean

gboolTrace = False
firstflag = True

gstrSourceFileName = fileList1.Path & "\" & Trim(SuppliersFileName)

If GetAttr(gstrSourceFileName) <> 53 Then GoTo invoice_exists

MsgBox "Cant find invoice file " & gstrSourceFileName, , "Conversion aborting"
Exit Sub

invoice_exists:

 Set Invoice = New DOMDocument
 
 ' next line calls the DOM parser
 Screen.MousePointer = 11
 Invoice.Load (gstrSourceFileName)
 
 GoTo Label3
 
Label1:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.Attributes.getNamedItem(sfieldname).nodeValue

 Exit Sub
 
Label2:
  
 ' this bit reads an attribute by name - very case sensitive
 ' nb this is an atribute and not a tag
 
 sfieldname = "Code"
 
 spattern = "//*[@" & sfieldname & "]"
 Set subHeader0 = Invoice.documentElement.selectSingleNode(spattern)
 MsgBox subHeader0.nodeValue, , subHeader0.Nodename
 Exit Sub
 
Label3:

' this prints the invoices

courier (14)
Printer.Print "TAYLOR MAXWELL TRADE " & UCase(Invoice.documentElement.Nodename)
courier (10)
Printer.Print

For Each subHeader0 In Invoice.documentElement.childNodes
    If subHeader0.Nodename = "#text" Then
        If gboolTrace Then
            Printer.Print "* ";
            Printer.Print Invoice.documentElement.Nodename & " = " & subHeader0.nodeValue
        Else
            Call Keepmoatnodeprint("na", Invoice.documentElement.Nodename, subHeader0.nodeValue)
        End If
    Else
        For Each attribute0 In subHeader0.Attributes
            If gboolTrace Then
                Printer.Print "- " & attribute0.Name & "::" & attribute0.value
            Else
                Call KeepmoatAttributePrint(attribute0.Name, attribute0.value)
            End If
        Next attribute0
    End If
    If subHeader0.hasChildNodes Then
        For Each subHeader1 In subHeader0.childNodes
            If subHeader1.Nodename = "#text" Then
                If gboolTrace Then
                    Printer.Print "** ";
                    Printer.Print subHeader0.Nodename & " = " & subHeader1.nodeValue
                Else
                    Call Keepmoatnodeprint(Invoice.documentElement.Nodename, subHeader0.Nodename, subHeader1.nodeValue)
                End If
            Else
                For Each attribute1 In subHeader1.Attributes
                    If gboolTrace Then
                        Printer.Print "-- " & attribute1.Name & "::" & attribute1.value
                    Else
                        Call KeepmoatAttributePrint(attribute1.Name, attribute1.value)
                    End If
                Next attribute1
            End If
            If subHeader1.hasChildNodes Then
                For Each subheader2 In subHeader1.childNodes
                    If subheader2.Nodename = "#text" Then
                        If gboolTrace Then
                            Printer.Print "*** ";
                            Printer.Print subHeader1.Nodename & " = " & subheader2.nodeValue
                        Else
                            Call Keepmoatnodeprint(subHeader0.Nodename, subHeader1.Nodename, subheader2.nodeValue)
                        End If
                    Else
                        For Each attribute2 In subheader2.Attributes
                            If gboolTrace Then
                                Printer.Print "--- " & attribute2.Name & "::" & attribute2.value
                            Else
                                Call KeepmoatAttributePrint(attribute2.Name, attribute2.value)
                            End If
                        Next attribute2
                    End If
                    If subheader2.hasChildNodes Then
                        For Each subheader3 In subheader2.childNodes
                            If subheader3.Nodename = "#text" Then
                                If gboolTrace Then
                                    Printer.Print "**** ";
                                    Printer.Print subheader2.Nodename & " = " & subheader3.nodeValue
                                Else
                                    Call Keepmoatnodeprint(subHeader1.Nodename, subheader2.Nodename, subheader3.nodeValue)
                                End If
                            Else
                                For Each attribute3 In subheader3.Attributes
                                    If gboolTrace Then
                                        Printer.Print "---- " & attribute3.Name & "::" & attribute3.value
                                    Else
                                        Call KeepmoatAttributePrint(attribute3.Name, attribute3.value)
                                    End If
                                Next attribute3
                            End If
                            If subheader3.hasChildNodes Then
                                For Each subheader4 In subheader3.childNodes
                                    If subheader4.Nodename = "#text" Then
                                        If gboolTrace Then
                                            Printer.Print "***** ";
                                            Printer.Print subheader3.Nodename & " = " & subheader4.nodeValue
                                        Else
                                            Call Keepmoatnodeprint(subheader2.Nodename, subheader3.Nodename, subheader4.nodeValue)
                                        End If
                                    Else
                                        For Each attribute4 In subheader4.Attributes
                                            If gboolTrace Then
                                                Printer.Print "----- " & attribute4.Name & "::" & attribute4.value
                                            Else
                                                Call KeepmoatAttributePrint(attribute4.Name, attribute4.value)
                                            End If
                                        Next attribute4
                                    End If
                                'If gboolTrace Then Printer.Print "end of sub-header4" & subheader4.nodename
                                Next subheader4
                            End If
                        'If gboolTrace Then Printer.Print "end of sub-header3" & subheader3.nodename
                        Next subheader3
                    End If
                'If gboolTrace Then Printer.Print "end of sub-header2" & subheader2.nodename
                Next subheader2
            End If
       ' If gboolTrace Then Printer.Print "end of sub-header1" & subHeader1.nodename
        Next subHeader1
    End If
'If gboolTrace Then Printer.Print "end of subHeader0" & subHeader0.nodename
Next subHeader0
 Screen.MousePointer = 1
Exit Sub
 
error_handler:
Screen.MousePointer = 1
If Invoice.parseError.errorCode <> 0 Then
    MsgBox Invoice.parseError.reason, , "Error found on XML Invoice " & SuppliersFileName & " line  " & Invoice.parseError.Line
    Exit Sub
End If
 
MsgBox Error(Err), , "Error " & Err
 
End Sub



Public Sub IbstockNodeStore(ParentName As String, TagName As String, TagValue As String, level As Integer)

' Every node with a value that needs to be output or processed needs its name in a CASE statement
' in this routine

' The CASE statement then stores the value in a global variable which is declared in General in this module

' Each Variable must be initialised in nodeInitEvent

If gboolTrace Then
    Printer.Print "NS";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print ParentName;
    Printer.CurrentX = 3000
    Printer.Print TagName;
    Printer.CurrentX = 6000
    Printer.Print TagValue
End If

Select Case ParentName

' these tags are here because they are duplicated in the invoice line

Case "Quantity"
    Select Case TagName
    Case "Packsize"
        PackSize = CCur(TagValue)
    Case "Amount"
        ' 6/6/6
        Select Case txtSupplierCode
          Case "IBSTOC0001"
            ' Ibstock dont supply PackSize but just total number of bricks in Amount, packsize=0
            gcurQty = CCur(TagValue)
          Case "HANSON0002"
            ' Hanson supply number of packs
            gcurQty = PackSize * CCur(TagValue)
        End Select
    Case Else
    End Select
Case Else

End Select


Select Case Trim(TagName)

' InvoiceHeader

Case "DeliveryNoteReference"
    gstrDeliveryNoteReference = Left(TagValue, 15)
Case "BuyersCallOffNumber"
' There should be a BuyersCallOffNumber on each line but some suppliers may only be able to
' put in the header. This is OK provided it comes before any InvoiceLines as it will be copied
' into them when they are created
    gstrBuyersCallOffNumber = CLng(TagValue)
Case "ContractOrderReference"
    Select Case txtSupplierCode
          Case "IBSTOC0001"
            ' Ibstock currently put TM order number in the header
            gstrBuyersOrderNumber = Left(TagValue, 15)
            ' convert old order number to new branch
            'gstrBuyersOrderNumber = convertOrderNumber(gstrBuyersOrderNumber)
          
          End Select
Case "DeliverToReferences"
    'gboolStoreAddress = True
Case "InvoiceDate"
    gdteInvoiceDate = realDate(TagValue)
Case "InvoiceNetTotal"
    gcurInvoiceNetTotal = CCur(TagValue)
Case "InvoiceNetPayableTotal"
    gcurInvoiceNetPayableTotal = CCur(TagValue)
Case "InvoiceGrossPayableTotal" ' Hanson ?
    gcurInvoiceGrossPayableTotal = CCur(TagValue)
Case "GrossPaymentTotal" ' Ibstock
    gcurInvoiceGrossPayableTotal = CCur(TagValue)
Case "InvoiceSettlementDiscountTotal"
    gcurInvoiceSettlementDiscountTotal = CCur(TagValue)
Case "SuppliersInvoiceNumber"
    gstrSuppliersInvoiceNumber = Left(TagValue, 15)
Case "InvoiceTaxableTotal"
    gcurInvoiceTaxableTotal = CCur(TagValue)
Case "TaxPointDate"
    gdteTaxPointDate = realDate(TagValue)
Case "TaxNumber"
    gstrVATCode = Left(TagValue, 15)
Case "InvoiceTaxTotal"
    gcurInvoiceTaxTotal = CCur(TagValue)
Case "DeliveryDate"
    gdteDeliveryDate = realDate(TagValue)
Case "Party"
    If Trim(ParentName) = "DeliverTo" Then
        gstrAddress1 = Left(QuotesRemoved(TagValue), 30)
    End If
    
Case "AddressLine"
    If gboolSaveNow Then
        If Trim(gstrAddress1) = gconstEmptyString Then
            gstrAddress1 = Left(QuotesRemoved(TagValue), 30)
            GoTo address_done
        End If
        If Trim(gstrAddress2) = gconstEmptyString Then
            gstrAddress2 = Left(QuotesRemoved(TagValue), 30)
            GoTo address_done
        End If
        If Trim(gstrAddress3) = gconstEmptyString Then
            gstrAddress3 = Left(QuotesRemoved(TagValue), 30)
            GoTo address_done
        End If
        If Trim(gstrCity) = gconstEmptyString Then
            gstrCity = Left(QuotesRemoved(TagValue), 30)
            GoTo address_done
        End If
        If Trim(gstrState) = gconstEmptyString Then
            gstrState = Left(QuotesRemoved(TagValue), 30)
            GoTo address_done
        End If
        If Trim(gstrCountry) = gconstEmptyString Then
            gstrCountry = Left(QuotesRemoved(TagValue), 30)
            GoTo address_done
        End If
    End If
address_done:
Case "PostCode"
    gstrPostCode = Left(QuotesRemoved(TagValue), 10)
        
        
' InvoiceLine fields
    

Case "BuyersOrderNumber"
    Select Case txtSupplierCode
        Case "IBSTOC0001"
            ' Ibstock currently put TM order number in the header
            gstrBuyersCallOffNumber = Left(TagValue, 6)
        Case "HANSON0002"
    End Select
    
Case "BuyersCallOffNumber"
    If IsNumeric(TagValue) Then gstrBuyersCallOffNumber = CLng(TagValue)
Case "LineNumber"
    If IsNumeric(TagValue) Then SuppliersLineNumber = CInt(TagValue)
Case "SuppliersProductCode"
    gstrSuppliersProductCode = Left(TagValue, 6)
    If Len(Trim(TagValue)) = 6 Then
        gstrSizeShape = gconstSTD
    Else
        gstrSizeShape = Mid(TagValue, 8)
    End If
    BuyersProductCode = gconstEmptyString
Case "Description"
    gstrSuppliersDescription = QuotesRemoved(TagValue)
Case "Packsize"
    PackSize = CCur(TagValue)
Case "Units"
    gcurQty = TagValue
Case "UnitPrice"
    BPGBP = TagValue
    BPcurncy = TagValue
Case "LineTotal"
    gcurBPLineVal = CCur(TagValue)

     
' InvoiceTotal
Case "LineValueTotal"
    If IsNumeric(TagValue) Then gcurInvoiceNetTotal = CCur(TagValue)
Case "InvoiceNetTotal"
    If IsNumeric(TagValue) Then gcurInvoiceNetTotal = CCur(TagValue)
Case "InvoiceSettlementDiscountTotal"
    If IsNumeric(TagValue) Then gcurInvoiceSettlementDiscountTotal = CCur(TagValue)
Case "TaxableTotal"
    If IsNumeric(TagValue) Then gcurInvoiceTaxableTotal = CCur(TagValue)
Case "TaxTotal"
    If IsNumeric(TagValue) Then gcurInvoiceTaxTotal = CCur(TagValue)
Case "InvoiceNetPayableTotal"
    If IsNumeric(TagValue) Then gcurInvoiceNetPayableTotal = CCur(TagValue)
Case "InvoiceGrossPayableTotal"
    If IsNumeric(TagValue) Then gcurInvoiceGrossPayableTotal = CCur(TagValue)

    
Case Else
End Select
End Sub
Public Sub HansonNodeStore(ParentName As String, TagName As String, TagValue As String, level As Integer)

' Every node with a value that needs to be output or processed needs its name in a CASE statement
' in this routine

' The CASE statement then stores the value in a global variable which is declared in General in this module

' Each Variable must be initialised in nodeInitEvent

If gboolTrace Then
    Printer.Print "NS";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print ParentName;
    Printer.CurrentX = 3000
    Printer.Print TagName;
    Printer.CurrentX = 6000
    Printer.Print TagValue
End If

Select Case ParentName

' these tags are here because they are duplicated in the invoice line
Case "Address"
    Select Case gstrPartyRole
    Case "DeliveryPoint"
        Select Case TagName
            Case "AddressLine"
                gstrAddress1 = Left(QuotesRemoved(TagValue), 30)
                gstrAddress2 = gconstEmptyString
                gstrAddress3 = gconstEmptyString
            Case "City"
                gstrCity = Left(QuotesRemoved(TagValue), 30)
            Case "StateOrProvince"
                gstrState = Left(TagValue, 30)
                gstrCountry = "UNITED KINGDOM"
            Case "PostCode"
                gstrPostCode = Left(QuotesRemoved(TagValue), 30)
        End Select
    End Select
Case "Quantity"
    Select Case TagName
    Case "Packsize"
        PackSize = CCur(TagValue)
    Case "Amount"
        ' 6/6/6
        Select Case txtSupplierCode
          Case "IBSTOC0001"
            ' Ibstock dont supply PackSize but just total number of bricks in Amount, packsize=0
            gcurQty = CCur(TagValue)
          Case "HANSON0002"
            ' Hanson supply number of packs
            gcurQty = PackSize * CCur(TagValue)
        End Select
    Case Else
    End Select
Case "Product"
    Select Case Trim(TagName)
    Case "Type"
        Select Case UCase(Trim(TagValue))
        Case "STANDARD"
            gstrSizeShape = "STD"
        Case Else
            
            ' defaults to inserting a . into all codes
            
            gstrSizeShape = Left(TagValue, 3) & "." & Right(Trim(TagValue), 1)
            
            ' exceptions not requiring a . in here
            
            Select Case Trim(TagValue)
            
            End Select
        End Select
    Case Else
    End Select
Case Else

End Select


Select Case Trim(TagName)

' InvoiceHeader

Case "BuyersCallOffNumber"
    ' There should be a BuyersCallOffNumber on each line but some suppliers may only be able to
    ' put in the header. This is OK provided it comes before any InvoiceLines as it will be copied
    ' into them when they are created
    gstrBuyersCallOffNumber = CLng(TagValue)

Case "DocumentNumber"
    Select Case Trim(gstrDocumentReference)
    Case "Invoice"
        gstrSuppliersInvoiceNumber = TagValue
    Case "DeliveryNote"
        gstrWork = TagValue
        gstrDeliveryNoteReference = gconstEmptyString
        ' remove any spaces
        For i = 1 To Len(Trim(gstrWork))
          If Asc(Mid(gstrWork, i, 1)) <> 32 Then
            gstrDeliveryNoteReference = Trim(gstrDeliveryNoteReference) & Mid(gstrWork, i, 1)
          End If
        Next i
    Case "CustomerOrder"
        gstrBuyersOrderNumber = TagValue
        ' convert old order number to new branch
        gstrBuyersOrderNumber = convertOrderNumber(gstrBuyersOrderNumber)
    Case "CallOff"
        gstrBuyersCallOffNumber = TagValue
    End Select
Case "Date"
    Select Case Trim(gstrDocumentReference)
    Case "Invoice"
        gdteInvoiceDate = CDate(TagValue)
        gdteTaxPointDate = CDate(TagValue)
    Case "DeliveryNote"
        gdteDeliveryDate = CDate(TagValue)
        
    Case "CustomerOrder"
        '
    End Select
    
Case "FromPartnerIdentity"
    gstrBuyersCodeForSupplier = TagValue
Case "PartyIdentity"
    Select Case Trim(gstrPartyIdentityType)
    Case "VatNumber"
        gstrVATCode = TagValue
    Case Else
    End Select
Case "SuppliersCustId"
    gstrSuppliersCodeForBuyer = TagValue
    
' InvoiceLine fields
    


Case "Quantity"
    gcurQty = CCur(TagValue)
Case "DocumentLineNumber"
    If IsNumeric(TagValue) Then SuppliersLineNumber = CInt(TagValue)
Case "ProductCode"
    ' gboolean is set in HansonAttributeStore to distiunguish between
    ' Hansons own product code which is Seller instead of EAN
    If gboolEAN Then
        gstrSuppliersProductCode = TagValue
        BuyersProductCode = gconstEmptyString
    End If
Case "Description"
    gstrSuppliersDescription = QuotesRemoved(TagValue)
Case "Price"
    BPGBP = TagValue
    BPcurncy = TagValue
Case "LineValue"
    gcurBPLineVal = CCur(TagValue)

     
' InvoiceTotal
Case "SummaryValue"
    Select Case Trim(gstrTotalType)
    Case "NetGoods"
        If IsNumeric(TagValue) Then gcurInvoiceNetTotal = CCur(TagValue)
    Case "Taxable"
        If IsNumeric(TagValue) Then gcurInvoiceTaxableTotal = CCur(TagValue)
    Case "VAT"
        If IsNumeric(TagValue) Then gcurInvoiceTaxTotal = CCur(TagValue)
    Case "NetPayable"
        If IsNumeric(TagValue) Then gcurInvoiceNetPayableTotal = CCur(TagValue)
    Case "GrossPayable"
        If IsNumeric(TagValue) Then gcurInvoiceGrossPayableTotal = CCur(TagValue)
    Case "TotIncSurcharges"
    '    If IsNumeric(TagValue) Then InvoiceTaxableTotal = CCur(TagValue)
    End Select

    
Case Else
End Select
End Sub
Public Sub GiddingsNodeStore(ParentName As String, TagName As String, TagValue As String, level As Integer)

' Every node with a value that needs to be output or processed needs its name in a CASE statement
' in this routine

' The CASE statement then stores the value in a global variable which is declared in General in this module

' Each Variable must be initialised in nodeInitEvent

If gboolTrace Then
    Printer.Print "NS";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print ParentName;
    Printer.CurrentX = 3000
    Printer.Print TagName;
    Printer.CurrentX = 6000
    Printer.Print TagValue
End If

Select Case ParentName

' these tags are here because they are duplicated in the invoice line
Case "Address"
    Select Case gstrPartyRole
    Case "DeliveryPoint"
        Select Case TagName
            Case "AddressLine"
                gstrAddress1 = Left(QuotesRemoved(TagValue), 30)
                gstrAddress2 = gconstEmptyString
                gstrAddress3 = gconstEmptyString
            Case "City"
                gstrCity = Left(QuotesRemoved(TagValue), 30)
            Case "StateOrProvince"
                gstrState = Left(TagValue, 30)
                gstrCountry = "UNITED KINGDOM"
            Case "PostCode"
                gstrPostCode = Left(QuotesRemoved(TagValue), 30)
        End Select
    End Select
Case "Quantity"
    Select Case TagName
    Case "Packsize"
        PackSize = CCur(TagValue)
    Case "Amount"
        ' 6/6/6
        Select Case txtSupplierCode
          Case "IBSTOC0001"
            ' Ibstock dont supply PackSize but just total number of bricks in Amount, packsize=0
            gcurQty = CCur(TagValue)
          Case "HANSON0002"
            ' Hanson supply number of packs
            gcurQty = PackSize * CCur(TagValue)
        End Select
    Case Else
    End Select
Case "Product"
    Select Case Trim(TagName)
    Case "Type"
        Select Case UCase(Trim(TagValue))
        Case "STANDARD"
            gstrSizeShape = "STD"
        Case Else
            
            ' defaults to inserting a . into all codes
            
            gstrSizeShape = Left(TagValue, 3) & "." & Right(Trim(TagValue), 1)
            
            ' exceptions not requiring a . in here
            
            Select Case Trim(TagValue)
            
            End Select
        End Select
    Case Else
    End Select
Case Else

End Select


Select Case Trim(TagName)

' InvoiceHeader

Case "BuyersCallOffNumber"
    ' There should be a BuyersCallOffNumber on each line but some suppliers may only be able to
    ' put in the header. This is OK provided it comes before any InvoiceLines as it will be copied
    ' into them when they are created
    gstrBuyersCallOffNumber = CLng(TagValue)

Case "DocumentNumber"
    Select Case Trim(gstrDocumentReference)
    Case "Invoice"
        gstrSuppliersInvoiceNumber = TagValue
    Case "DeliveryNote"
        gstrWork = TagValue
        gstrDeliveryNoteReference = gconstEmptyString
        ' remove any spaces
        For i = 1 To Len(Trim(gstrWork))
          If Asc(Mid(gstrWork, i, 1)) <> 32 Then
            gstrDeliveryNoteReference = Trim(gstrDeliveryNoteReference) & Mid(gstrWork, i, 1)
          End If
        Next i
    Case "CustomerOrder"
        gstrBuyersOrderNumber = TagValue
        ' convert old order number to new branch
        gstrBuyersOrderNumber = convertOrderNumber(gstrBuyersOrderNumber)
    Case "CallOff"
        gstrBuyersCallOffNumber = TagValue
    End Select
Case "Date"
    Select Case Trim(gstrDocumentReference)
    Case "Invoice"
        gdteInvoiceDate = CDate(TagValue)
        gdteTaxPointDate = CDate(TagValue)
    Case "DeliveryNote"
        gdteDeliveryDate = CDate(TagValue)
        
    Case "CustomerOrder"
        '
    End Select
    
Case "FromPartnerIdentity"
    gstrBuyersCodeForSupplier = TagValue
Case "PartyIdentity"
    Select Case Trim(gstrPartyIdentityType)
    Case "VatNumber"
        gstrVATCode = TagValue
    Case Else
    End Select
Case "SuppliersCustId"
    gstrSuppliersCodeForBuyer = TagValue
    
' InvoiceLine fields
    


Case "Quantity"
    gcurQty = CCur(TagValue)
Case "DocumentLineNumber"
    If IsNumeric(TagValue) Then SuppliersLineNumber = CInt(TagValue)
Case "ProductCode"
    ' gboolean is set in HansonAttributeStore to distiunguish between
    ' Hansons own product code which is Seller instead of EAN
    If gboolEAN Then
        gstrSuppliersProductCode = TagValue
        BuyersProductCode = gconstEmptyString
    End If
Case "Description"
    gstrSuppliersDescription = QuotesRemoved(TagValue)
Case "Price"
    BPGBP = TagValue
    BPcurncy = TagValue
Case "LineValue"
    gcurBPLineVal = CCur(TagValue)

     
' InvoiceTotal
Case "SummaryValue"
    Select Case Trim(gstrTotalType)
    Case "NetGoods"
        If IsNumeric(TagValue) Then gcurInvoiceNetTotal = CCur(TagValue)
    Case "Taxable"
        If IsNumeric(TagValue) Then gcurInvoiceTaxableTotal = CCur(TagValue)
    Case "VAT"
        If IsNumeric(TagValue) Then gcurInvoiceTaxTotal = CCur(TagValue)
    Case "NetPayable"
        If IsNumeric(TagValue) Then gcurInvoiceNetPayableTotal = CCur(TagValue)
    Case "GrossPayable"
        If IsNumeric(TagValue) Then gcurInvoiceGrossPayableTotal = CCur(TagValue)
    Case "TotIncSurcharges"
    '    If IsNumeric(TagValue) Then InvoiceTaxableTotal = CCur(TagValue)
    End Select

    
Case Else
End Select
End Sub
Public Sub NaylorNodeStore(ParentName As String, TagName As String, TagValue As String, level As Integer)

' Every node with a value that needs to be output or processed needs its name in a CASE statement
' in this routine

' The CASE statement then stores the value in a global variable which is declared in General in this module

' Each Variable must be initialised in nodeInitEvent
Dim intday As Integer
Dim intmonth As Integer
Dim intyear As Integer

If gboolTrace Then
    Printer.Print "NS";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print ParentName;
    Printer.CurrentX = 3000
    Printer.Print TagName;
    Printer.CurrentX = 6000
    Printer.Print TagValue
End If

Select Case Trim(ParentName)

' next tests assign address to correct variables

Case "Supplier"
    gstrAdressType = "S"
Case "Buyer"
    gstrAdressType = "B"
Case "DeliverTo"
    gstrAdressType = "D"

End Select

'*****************************************************************************************


Select Case Trim(TagName)

' InvoiceHeader fields

Case "BuyersCodeForSupplier"
    ' Terca have this the wrong way round
    gstrSuppliersCodeForBuyer = Right(TagValue, 6)
    ' now set our code for supplier
    gstrBuyersCodeForSupplier = txtSupplierCode

Case "BuyersOrderNumber"
        gstrBuyersOrderNumber = TagValue
        ' convert old order number to new branch
        gstrBuyersOrderNumber = convertOrderNumber(gstrBuyersOrderNumber)
Case "City"
        If gstrAdressType = "D" Then gstrCity = Left(QuotesRemoved(TagValue), 30)
Case "Country"
        If gstrAdressType = "D" Then
            gstrState = Left(QuotesRemoved(TagValue), 30)
            gstrCountry = "UNITED KINGDOM"
        End If
Case "DeliveryDate"
        gdteDeliveryDate = CDate(TagValue)
Case "DeliveryNoteReference"
        gstrWork = TagValue
        gstrDeliveryNoteReference = gconstEmptyString
        ' remove any spaces
        For i = 1 To Len(Trim(gstrWork))
          If Asc(Mid(gstrWork, i, 1)) <> 32 Then
            gstrDeliveryNoteReference = Trim(gstrDeliveryNoteReference) & Mid(gstrWork, i, 1)
          End If
        Next i
        ' 25/9/07 suppress leading zero if there is one
        If Left(gstrDeliveryNoteReference, 1) = "0" Then
            gstrDeliveryNoteReference = Mid(gstrDeliveryNoteReference, 2)
        End If
        
Case "InvoiceDate"
        intyear = Mid(TagValue, 1, 4)
        intmonth = Mid(TagValue, 6, 2)
        intday = Mid(TagValue, 9, 2)
        gdteInvoiceDate = DateSerial(intyear, intmonth, intday)
        'gdteInvoiceDate = CDate(TagValue)
        gdteTaxPointDate = gdteInvoiceDate
Case "AddressLine"
        If gstrAdressType = "D" Then
            If Len(Trim(gstrAddress1)) > 0 Then
            Else
                gstrAddress1 = Left(QuotesRemoved(TagValue), 30)
                'gstrAddress2 = gconstEmptyString
                gstrAddress3 = gconstEmptyString
            End If
        End If
Case "PostCode"
        If gstrAdressType = "D" Then
            gstrPostCode = Left(QuotesRemoved(TagValue), 30)
        End If
Case "Street"
        If gstrAdressType = "D" Then
            gstrAddress2 = Left(QuotesRemoved(TagValue), 30)
        End If
Case "SuppliersInvoiceNumber"
        gstrSuppliersInvoiceNumber = TagValue
        ' 25/9/07 suppress leading zero if there is one
        If Left(gstrSuppliersInvoiceNumber, 1) = "0" Then
            gstrSuppliersInvoiceNumber = Mid(QuotesRemoved(gstrSuppliersInvoiceNumber), 2)
        End If
Case "TaxNumber"
        gstrVATCode = TagValue

    
'****************************************************************************************

' InvoiceLine fields

Case "LineNumber"
    If IsNumeric(TagValue) Then SuppliersLineNumber = CInt(TagValue)
    
Case "SuppliersProductCode", "BuyersProductCode"

    If gboolEAN Then
        gstrSuppliersProductCode = TagValue
    Else
        ' from 22/8/07 Terca supply product code right justified in first 18 characters
        ' and can supply rubbish after. Special shape should appear after the first 18.
        ' gstrSuppliersProductCode can be any length
        gstrSuppliersProductCode = Left(TagValue, 18)
    End If
    BuyersProductCode = gconstEmptyString
    gstrSizeShape = "STD"
    
Case "Amount"
    gcurQty = CCur(TagValue)
    


Case "UnitPrice"
    BPGBP = TagValue
    BPcurncy = TagValue

Case "LineTotal"
    gcurBPLineVal = CCur(TagValue)
    
Case "Description"
    gstrSuppliersDescription = QuotesRemoved(TagValue)
   
'*************************************************************************************
     
' InvoiceTotals


Case "LineValueTotal"
        If IsNumeric(TagValue) Then gcurInvoiceNetTotal = CCur(TagValue)
Case "TaxableTotal"
        If IsNumeric(TagValue) Then gcurInvoiceTaxableTotal = CCur(TagValue)
Case "TaxTotal"
        If IsNumeric(TagValue) Then gcurInvoiceTaxTotal = CCur(TagValue)
Case "NetPayable"
        If IsNumeric(TagValue) Then gcurInvoiceNetPayableTotal = CCur(TagValue)
Case "GrossPaymentTotal"
        If IsNumeric(TagValue) Then gcurInvoiceGrossPayableTotal = CCur(TagValue)

    
End Select
End Sub
Public Sub IbstockNodeInit(ParentName As String, TagName As String, level As Integer)

' These are nodes that we use to force events

'If gboolTrace Then
'    Printer.Print "NI";
'    Printer.Print level;
'    Printer.CurrentX = 1000
'    Printer.Print ParentName;
'    Printer.CurrentX = 3000
'    Printer.Print TagName;
'    Printer.Print
'End If

Select Case TagName

Case "Delivery"
    Select Case ParentName
    Case "Invoice"
        gboolSaveNow = True
    End Select
    
Case "InvoiceHead"
    gintInvoiceCount = gintInvoiceCount + 1

   
    Call InitInvoiceHeaderAndTotals(txtSupplierCode)
    
    
    
Case "InvoiceLine", "InvoiceLineDetail"

    ' initialise all invoice line fields
    
    Call InitInvoiceLine
    
Case "InvoiceHead"

    ' initialise all invoice header fields
    
    
    
    gstrBuyersCodeForSupplier = txtSupplierCode
    gstrDeliveryNoteReference = gconstEmptyString
    gstrInvoiceCurrency = gconstEmptyString
    gdteInvoiceDate = gconst1900
    gdteDeliveryDate = gconst1900
    gstrSuppliersInvoiceNumber = gconstEmptyString
    gdteTaxPointDate = gconst1900
    gstrVATCode = gconstEmptyString
    
    ' this needs to be initialised in InvoiceLine instead if supplier puts it there
    gstrBuyersOrderNumber = gconstEmptyString
    
    ' initialise all invoice total fields too
    
    gcurInvoiceNetTotal = 0
    gcurInvoiceSettlementDiscountTotal = 0
    gcurInvoiceTaxableTotal = 0
    gcurInvoiceTaxTotal = 0
    gcurInvoiceNetPayableTotal = 0
    gcurInvoiceGrossPayableTotal = 0
    
    gcurInvoiceHashTotal = 0 ' our total
    
    gintInvoiceCount = gintInvoiceCount + 1
    
Case "InvoiceLine"

    ' initialise all invoice line fields
    
    ' BuyersOrderNumber for Ibstock is initialised in Invoice Header because
    ' thats where it appears
    '    BuyersOrderNumber = gconstEmptyString
    
    SuppliersLineNumber = 0
    gstrSuppliersProductCode = gconstEmptyString
    gstrSuppliersDescription = gconstEmptyString
    BuyersProductCode = gconstEmptyString
    gcurQty = 0
    BPGBP = 0
    BPcurncy = 0
    Per = gconstEmptyString
    gcurBPLineVal = 0
    
    BPDiscountPercent = 0
    BPDiscValGBP = 0
    
    
Case Else
End Select

End Sub
Public Sub HansonNodeInit(ParentName As String, TagName As String, level As Integer)

' These are nodes that we use to force events

'Printer.Print TagName

Select Case TagName

Case "Address"
    'MsgBox "Address", , "Stopping"
    
Case "Invoice"
    gintInvoiceCount = gintInvoiceCount + 1

Case "InvoiceHeader"

    ' initialise all invoice header fields
    
    Call InitInvoiceHeaderAndTotals(txtSupplierCode)
    
    
    
Case "InvoiceLine", "InvoiceLineDetail"

    ' keep next field our of the generic routine
     
    gstrBuyersOrderNumber = gconstEmptyString

    ' initialise all invoice line fields
    
    Call InitInvoiceLine
    
        
    
    
    
Case Else
End Select

End Sub
Public Sub GiddingsNodeInit(ParentName As String, TagName As String, level As Integer)

' These are nodes that we use to force events

'Printer.Print TagName

Select Case TagName

Case "Address"
    'MsgBox "Address", , "Stopping"
    
Case "Invoice"
    gintInvoiceCount = gintInvoiceCount + 1

Case "InvoiceHeader"

    ' initialise all invoice header fields
    
    Call InitInvoiceHeaderAndTotals(txtSupplierCode)
    
    
    
Case "InvoiceLine", "InvoiceLineDetail"

    ' keep next field our of the generic routine
     
    gstrBuyersOrderNumber = gconstEmptyString

    ' initialise all invoice line fields
    
    Call InitInvoiceLine
    
        
    
    
    
Case Else
End Select

End Sub
Public Sub NaylorNodeInitt(ParentName As String, TagName As String, level As Integer)

' These are nodes that we use to force events

'Printer.Print TagName

Select Case TagName

Case "Address"
    'MsgBox "Address", , "Stopping"
    
Case "InvoiceHead"
    gintInvoiceCount = gintInvoiceCount + 1

'Case "InvoiceHeader"

    ' initialise all invoice header fields
    
    Call InitInvoiceHeaderAndTotals(txtSupplierCode)
    
    
    
Case "InvoiceLine", "InvoiceLineDetail"

    ' initialise all invoice line fields
    
    Call InitInvoiceLine
    
        
    
    
    
Case Else
End Select

End Sub


Public Sub IbstockNodeTerm(TagName As String, level As Integer)


' These are nodes that force events rather than tags that contain #text

If gboolTrace Then
    Printer.Print "NT";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print TagName
End If

Select Case TagName

Case "InvoiceLine"
    
    ' add line total to grand hash total
    gcurInvoiceHashTotal = gcurInvoiceHashTotal + gcurBPLineVal
    
    ' Ibstock product codes are "Theircode sizeshape"
    'strSuppliersDescription = gstrSuppliersDescription
        
    If gboolPrintFlag Then Call IbstockInvoiceLinePrint
    
    If gboolImportFlag Then
        If gboolEAN Then
            Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, SuppliersLineNumber, gstrBuyersOrderNumber, 0, gstrBuyersCallOffNumber, " ", gstrSuppliersProductCode, BuyersProductCode, gstrSizeShape, gstrSuppliersDescription, gcurQty, BPGBP, Per, gcurBPLineVal, BPDiscountPercent, BPDiscValGBP, 0, gconstEmptyString, 0, "")
        Else
            Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, SuppliersLineNumber, gstrBuyersOrderNumber, 0, gstrBuyersCallOffNumber, gstrSuppliersProductCode, " ", BuyersProductCode, gstrSizeShape, gstrSuppliersDescription, gcurQty, BPGBP, Per, gcurBPLineVal, BPDiscountPercent, BPDiscValGBP, 0, gconstEmptyString, 0, "")
        End If
    End If
    
Case "InvoiceTo"
    
    ' print the invoice header
    
    If gboolPrintFlag Then Call InvoiceHeaderPrint
    
Case "InvoiceTotal"

    If gboolPrintFlag Then Call InvoiceTrailerPrint
        
    If Not gboolImportFlag Then Exit Sub

    ' check that the invoice header isnt already in this batch
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has already been transferred"
      Exit Sub
    End If
    
    ' now create the invoice header
    
    ' 3 dates could have been sent to us - InvoiceDate, DeliveryDate, TaxPointDate
    ' if DeliveryDate is still 01/01/1900 then set it to InvoiceDate
    If gdteDeliveryDate = gconst1900 Then gdteDeliveryDate = gdteInvoiceDate
    
    If gcurInvoiceHashTotal <> gcurInvoiceNetTotal Then
        MsgBox "Invoice says " & gcurInvoiceNetTotal & " we calculate " & gcurInvoiceHashTotal, , "Invoice " & gstrSuppliersInvoiceNumber & " doesn't add up"
        Exit Sub
    End If
    
    Call createEDIInvoiceHeader(Right(gstrSourceFileName, 30))
    
    ' lastly check that the invoice has been created OK
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If Not OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has not been transferred"
      End
    End If
    
    Call printBatchReportLIne
    
    If Not gboolImportFlag Then Exit Sub
   
    
copyToArchive:

    ' copy source file to archive folder
    
    FileCopy gstrSourceFileName, gstrTargetFileName
    
    ' delete original file
    
    Kill gstrSourceFileName
    
    ' delete invoice from the drop down
    ' filelist1.
    
    
Case Else
End Select

End Sub
Public Sub HansonNodeTerm(TagName As String, level As Integer)

Dim strSuppliersProductCode As String * 15
Dim strSuppliersDescription As String * 60

' These are nodes that force events rather than tags that contain #text

If gboolTrace Then
    If level = 1 Then Printer.Print "----------------------------------------"
    Printer.Print "NT";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print TagName
End If

Select Case TagName

Case "InvoiceLineDetail"

       
    ' add line total to grand hash total
    gcurInvoiceHashTotal = gcurInvoiceHashTotal + gcurBPLineVal
    
    ' Ibstock product codes are "Theircode sizeshape"
    strSuppliersProductCode = gstrSuppliersProductCode
    strSuppliersDescription = gstrSuppliersDescription
        
    If gboolPrintFlag Then Call HansonInvoiceLinePrint
        
    If gboolImportFlag Then Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, SuppliersLineNumber, gstrBuyersOrderNumber, 0, gstrBuyersCallOffNumber, " ", strSuppliersProductCode, BuyersProductCode, gstrSizeShape, strSuppliersDescription, gcurQty, BPGBP, Per, gcurBPLineVal, BPDiscountPercent, BPDiscValGBP, 0, gconstEmptyString, 0, "")
    
Case "InvoiceHeader"

    ' print the invoice header
    
    If gboolPrintFlag Then Call HansonInvoiceHeaderPrint
    
Case "Invoice"

    If gboolPrintFlag Then Call HansonInvoiceTrailerPrint
        
    If Not gboolImportFlag Then Exit Sub
    
    ' Lines have already been imported. Import the Invoice Header into dbo_EDI_in_Header
    
    ' check that the invoice header isnt already in this batch
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has already been transferred"
      Exit Sub
    End If
    
    ' now create the invoice header
    
    ' 3 dates could have been sent to us - InvoiceDate, DeliveryDate, TaxPointDate
    ' if DeliveryDate is still 01/01/1900 then set it to InvoiceDate
    If gdteDeliveryDate = gconst1900 Then gdteDeliveryDate = gdteInvoiceDate
    
    If gcurInvoiceHashTotal <> gcurInvoiceNetTotal Then
        MsgBox "Invoice says " & gcurInvoiceNetTotal & " we calculate " & gcurInvoiceHashTotal, , "Invoice " & gstrSuppliersInvoiceNumber & " doesn't add up"
        Exit Sub
    End If
    
    Call createEDIInvoiceHeader(Mid(gstrSourceFileName, Len(gstrFilePath) + 1) & "/" & Format(gintInvoiceCount, "000"))
    
    ' lastly check that the invoice has been created OK
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If Not OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has not been transferred"
      End
    End If
    
    ' print the invoice to the transmission report
    Printer.Print
    Printer.Print gstrSuppliersInvoiceNumber;
    Printer.CurrentX = 2000
    Printer.Print Format(gdteDeliveryDate, "Short Date");
    Printer.CurrentX = 4000
    Printer.Print gstrBuyersOrderNumber;
    Printer.CurrentX = 7000
    Printer.Print gstrDeliveryNoteReference
    Printer.Print
    

Case "Invoices"

    Printer.EndDoc
    
    If Not gboolImportFlag Then Exit Sub
    
copyToArchive:

    ' copy source file to archive folder
    
    'MsgBox "Copying to archive"
    
    FileCopy gstrSourceFileName, gstrTargetFileName
    
    ' delete original file
    
    Kill gstrSourceFileName
    
    ' delete invoice file from the drop down filelist1.
    
    
Case Else
End Select

End Sub
Public Sub GiddingsNodeTerm(TagName As String, level As Integer)

Dim strSuppliersProductCode As String * 15
Dim strSuppliersDescription As String * 60

' These are nodes that force events rather than tags that contain #text

If gboolTrace Then
    If level = 1 Then Printer.Print "----------------------------------------"
    Printer.Print "NT";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print TagName
End If

Select Case TagName

Case "InvoiceLineDetail"

    ' BPGBP holds price/m3
    ' gstrSuppliersProductCode holds FPO2400100100
    'curLinePrice = Format(price(CDbl(giddingsVolume(gcurQty, gstrSuppliersProductCode)), CDbl(BPGBP), Per), "0.00")
    
    ' add line total to grand hash total
    gcurInvoiceHashTotal = gcurInvoiceHashTotal + gcurBPLineVal
    
    ' Ibstock product codes are "Theircode sizeshape"
    strSuppliersProductCode = gstrSuppliersProductCode
    strSuppliersDescription = gstrSuppliersDescription
        
    If gboolPrintFlag Then Call GiddingsInvoiceLinePrint
        
    If gboolImportFlag Then Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, SuppliersLineNumber, gstrBuyersOrderNumber, 0, gstrBuyersCallOffNumber, " ", strSuppliersProductCode, BuyersProductCode, gstrSizeShape, strSuppliersDescription, gcurQty, BPGBP, Per, gcurBPLineVal, BPDiscountPercent, BPDiscValGBP, 0, gconstEmptyString, 0, "")
    
Case "InvoiceHeader"

    ' print the invoice header
    
    If gboolPrintFlag Then Call GiddingsInvoiceHeaderPrint
    
Case "Invoice"

    If gboolPrintFlag Then Call GiddingsInvoiceTrailerPrint
        
    If Not gboolImportFlag Then Exit Sub
    
    ' Lines have already been imported. Import the Invoice Header into dbo_EDI_in_Header
    
    ' check that the invoice header isnt already in this batch
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has already been transferred"
      Exit Sub
    End If
    
    ' now create the invoice header
    
    ' 3 dates could have been sent to us - InvoiceDate, DeliveryDate, TaxPointDate
    ' if DeliveryDate is still 01/01/1900 then set it to InvoiceDate
    If gdteDeliveryDate = gconst1900 Then gdteDeliveryDate = gdteInvoiceDate
    
    If gcurInvoiceHashTotal <> gcurInvoiceNetTotal Then
        MsgBox "Invoice says " & gcurInvoiceNetTotal & " we calculate " & gcurInvoiceHashTotal, , "Invoice " & gstrSuppliersInvoiceNumber & " doesn't add up"
        Exit Sub
    End If
    
    Call createEDIInvoiceHeader(Mid(gstrSourceFileName, Len(gstrFilePath) + 1) & "/" & Format(gintInvoiceCount, "000"))
    
    ' lastly check that the invoice has been created OK
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If Not OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has not been transferred"
      End
    End If
    
    ' print the invoice to the transmission report
    Printer.Print
    Printer.Print gstrSuppliersInvoiceNumber;
    Printer.CurrentX = 2000
    Printer.Print Format(gdteDeliveryDate, "Short Date");
    Printer.CurrentX = 4000
    Printer.Print gstrBuyersOrderNumber;
    Printer.CurrentX = 7000
    Printer.Print gstrDeliveryNoteReference
    Printer.Print
    

Case "Invoices"

    Printer.EndDoc
    
    If Not gboolImportFlag Then Exit Sub
    
copyToArchive:

    ' copy source file to archive folder
    
    'MsgBox "Copying to archive"
    
    FileCopy gstrSourceFileName, gstrTargetFileName
    
    ' delete original file
    
    Kill gstrSourceFileName
    
    ' delete invoice file from the drop down filelist1.
    
    
Case Else
End Select

End Sub
Public Sub NaylorNodeTerm(TagName As String, level As Integer)


Dim strSuppliersDescription As String * 60

' Nnodes in this section force events rather than tags that contain #text

If gboolTrace Then
    Printer.Print "NT";
    Printer.Print level;
    Printer.CurrentX = 1000
    Printer.Print TagName
End If

Select Case TagName

Case "InvoiceLine"

    
    
    ' add line total to grand hash total
    gcurInvoiceHashTotal = gcurInvoiceHashTotal + gcurBPLineVal
    
    '
    strSuppliersDescription = gstrSuppliersDescription
        
    If gboolPrintFlag Then Call NaylorInvoiceLinePrint
        
    If gboolImportFlag Then
      If gboolEAN Then
        Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, SuppliersLineNumber, gstrBuyersOrderNumber, 0, gstrBuyersCallOffNumber, "", Right(gstrSuppliersProductCode, 15), BuyersProductCode, gstrSizeShape, strSuppliersDescription, gcurQty, BPGBP, Per, gcurBPLineVal, BPDiscountPercent, BPDiscValGBP, 0, gconstEmptyString, 0, "")
      Else
        Call createEDIInvoiceLine(gstrSuppliersInvoiceNumber, SuppliersLineNumber, gstrBuyersOrderNumber, 0, gstrBuyersCallOffNumber, Right(gstrSuppliersProductCode, 15), "", BuyersProductCode, gstrSizeShape, strSuppliersDescription, gcurQty, BPGBP, Per, gcurBPLineVal, BPDiscountPercent, BPDiscValGBP, 0, gconstEmptyString, 0, "")
      End If
    End If
Case "InvoiceTo"

    ' print the invoice header
    
    If gboolPrintFlag Then Call InvoiceHeaderPrint
    
Case "InvoiceTotal"

    If gboolPrintFlag Then Call InvoiceTrailerPrint
        
    If Not gboolImportFlag Then Exit Sub
    
    ' Lines have already been imported. Import the Invoice Header into dbo_EDI_in_Header
    
    ' check that the invoice header isnt already in this batch
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has already been transferred"
      Exit Sub
    End If
    
    ' now create the invoice header
    
    ' 3 dates could have been sent to us - InvoiceDate, DeliveryDate, TaxPointDate
    ' if DeliveryDate is still 01/01/1900 then set it to InvoiceDate
    If gdteDeliveryDate = gconst1900 Then gdteDeliveryDate = gdteInvoiceDate
    
    If gcurInvoiceHashTotal <> gcurInvoiceNetTotal Then
        MsgBox "Invoice says " & gcurInvoiceNetTotal & " we calculate " & gcurInvoiceHashTotal, , "Invoice " & gstrSuppliersInvoiceNumber & " doesn't add up"
        Exit Sub
    End If
    
    Call createEDIInvoiceHeader(Mid(gstrSourceFileName, Len(gstrFilePath) + 1))
    
    ' lastly check that the invoice has been created OK
    
    Call getEDIInvoiceHeader(gstrBuyersCodeForSupplier, gstrSuppliersInvoiceNumber)
    If Not OK Then
      MsgBox "Please panic", , "Invoice " & gstrSuppliersInvoiceNumber & " has not been transferred"
      End
    End If
    
    Call printBatchReportLIne
    
    If Not gboolImportFlag Then Exit Sub
    
copyToArchive:

    ' copy source file to archive folder
    
    'MsgBox "Copying to archive"
    
    FileCopy gstrSourceFileName, gstrTargetFileName
    
    ' delete original file
    
    Kill gstrSourceFileName
    
    ' cant delete invoices from the drop down filelist1 because the listcount was set
    ' highlight the line
    fileList1.ListIndex = gintListIndex - 1
    DoEvents
    

Case "Invoices"

    Printer.EndDoc
    
    
    
    
Case Else
End Select

End Sub

Public Sub HansonNodePrint(parentnodename, Nodename, nodeStore As String)

Printer.Print parentnodename;
Printer.CurrentX = 3000
Printer.Print Nodename;
Printer.CurrentX = 6000
Printer.Print nodeStore

courier (10)

' this is shared by all companies

Select Case Nodename

' next few are nodes that we just ignore

Case "Language", "Version", "DecimalSeparator", "Precision", "Currency", "InvoiceType"
    Exit Sub
Case "Checksum", "StylesheetOwner", "StylesheetName", "StylesheetType"
    Exit Sub
    
' nodes that divide sections
' must be a node with a value so normally the first in the section
    
Case "SuppliersInvoiceNumber"
    courier (12)
Case "InvoiceLineDetail"   ' invoice detail line
    Printer.Print gconstAsteriskRow
Case "TaxRate"      ' invoice totals
    If parentnodename = "TaxSubTotal" Then
        Printer.Print gconstAsteriskRow
    End If
Case Else
End Select

' some node names are changed or enhanced to help our operators
Select Case Trim(Nodename)
Case "BuyersOrderLineReference"
    Printer.Print "TM Call-Off Number";
    Printer.CurrentX = 3500
Case "BuyersOrderNumber"
    Printer.Print "TM Order Number";
    Printer.CurrentX = 3500
Case "SuppliersInvoiceNumber"
    courier (12)
    Printer.Print ' blank line
    Printer.Print "INVOICE NUMBER";
    Printer.CurrentX = 9500
    Printer.Print nodeStore
    Printer.Print
    Exit Sub
Case Else
    ' print node name as found
    Printer.Print Nodename;
    Printer.CurrentX = 3500
End Select

' now print node contents

If InStr(1, Nodename, "Date") > 0 Then
    Printer.Print Format(realDate(nodeStore), "dd/mm/yyyy")
Else
    Printer.Print nodeStore
End If

End Sub
Public Sub IbstockNodePrint(parentnodename, Nodename, nodeStore As String)

' prints the contents of a node, some treated specially

courier (10)

Select Case Trim(Nodename)

' next few lines identify nodes that we just ignore

Case "Language", "Version", "DecimalSeparator", "Precision", "Currency", "InvoiceType", "Email"
    Exit Sub
Case "NumberOfLinesAtRate", "TotalValueAtRate", "TaxableValueAtRate", "TaxAtRate", "NetPaymentAtRate", "GrossPaymentAtRate"
    Exit Sub
Case "InvoiceNetTotal", "NetPaymentTotal"
    Exit Sub
Case "Checksum", "StylesheetOwner", "StylesheetName", "StylesheetType", "email", "SuppliersCodeForBuyer"
    Exit Sub
    
' nodes that divide sections
' must be a node with a value so normally the first in the section
   
Case "LineNumber" ' invoice detail line
    Printer.Print
    Printer.Print gconstAsteriskRow
    Printer.Print
Case "NumberOfLines" ' invoice totals
    Printer.Print
    Printer.Print gconstAsteriskRow
    Printer.Print
Case Else
End Select

' some node names are changed or enhanced to help our operators

Select Case Trim(Nodename)
Case "ContractOrderReference"
    Printer.Print "TM Order Number";
Case "BuyersOrderNumber"
    Printer.Print "TM Call-Off Number";
Case "TaxNumber"
    Printer.Print "Supplier VAT Code";
Case "GrossPaymentTotal"
    Printer.Print "Gross";
Case "InvoiceTaxableTotal"
    Printer.Print "Net";
Case "InvoiceTaxTotal"
    Printer.Print "VAT";
Case "Party"
    Printer.Print
    Printer.Print parentnodename & " address";
'VAT
Case "NumberOfTaxRates"
    Printer.Print "VAT rate";
    Printer.CurrentX = 3500
    Printer.Print "17.5%"
    Exit Sub
Case "SuppliersInvoiceNumber"
    courier (12)
    Printer.Print ' blank line
    Printer.FontBold = True
    Printer.Print "INVOICE NUMBER";
    Printer.CurrentX = 9500
    Printer.Print nodeStore
    Printer.FontBold = False
    Printer.Print
    Exit Sub
Case "DeliveryNoteReference"
    courier (12)
    Printer.Print ' blank line
    Printer.FontBold = True
    Printer.Print "ADVICE NOTE";
    Printer.CurrentX = 9500
    Printer.Print nodeStore
    Printer.FontBold = False
    Printer.Print
    Exit Sub
Case Else
    ' print node name used by the supplier
    Printer.Print Nodename;
End Select

' now print node contents

Printer.CurrentX = 3500
If InStr(1, Nodename, "Date") > 0 Then
    Printer.Print Format(realDate(nodeStore), "dd/mm/yyyy");
Else
    Printer.Print nodeStore;
End If

' print something else on the same line ?

Select Case Trim(Nodename)
Case "UnitPrice"
    Printer.Print "/" & Per;
Case Else
End Select


Printer.Print
    

End Sub
Public Sub Keepmoatnodeprint(parentnodename, Nodename, nodeStore As String)

' prints the contents of a node, some treated specially

courier (10)

Select Case Trim(Nodename)

' next few select identify nodes that we just ignore

Case "Language", "Version", "DecimalSeparator", "Precision", "Currency", "InvoiceType"
    Exit Sub
Case "Checksum", "StylesheetOwner", "StylesheetName", "StylesheetType", "email", "SuppliersCodeForBuyer"
    Exit Sub
    
' nodes that divide sections
' must be a node with a value so normally the first in the section
   
Case "LineNumber" ' invoice detail line
    Printer.Print gconstAsteriskRow
Case "NumberOfLines" ' invoice totals
    Printer.Print gconstAsteriskRow
Case Else
End Select

' some node names are changed or enhanced to help our operators

Select Case Trim(Nodename)
Case "ContractOrderReference"
    Printer.Print "Keepmoat Order Number";
Case "BuyersOrderNumber"
    Printer.Print "Taylor Maxwell Call-Off No";
Case "SuppliersInvoiceNumber"
    courier (12)
    Printer.Print ' blank line
    Printer.Print "INVOICE NUMBER";
    Printer.CurrentX = 9500
    Printer.Print nodeStore
    Printer.Print
    Exit Sub
Case Else
    ' print node name used by the supplier
    Printer.Print Nodename;
End Select

' now print node contents

Printer.CurrentX = 3500
If InStr(1, Nodename, "Date") > 0 Then
    Printer.Print Format(realDate(nodeStore), "dd/mm/yyyy");
Else
    Printer.Print nodeStore;
End If

' print something else on the same line ?

Select Case Trim(Nodename)
Case "UnitPrice"
    Printer.Print "/" & Per;
Case Else
End Select


Printer.Print
    

End Sub

Private Sub cmdImport_Click()

' attempts to import all invoices for one supplier

Screen.MousePointer = 11
DoEvents
For i = 1 To fileList1.ListCount
  Call HansonInvoiceProcess(fileList1.List(i - 1))
  fileList1.Refresh
  DoEvents
Next i

Screen.MousePointer = 1
DoEvents
End Sub




Private Sub Command1_Click()
qsql = "SELECT branchcd,branchname,TMbranchletters,ACTIVE FROM dbo_branch"
qsql = qsql & " WHERE [ACTIVE] ORDER BY branchname"
Set rsBranches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsBranches.EOF And rsBranches.BOF Then
    MsgBox "There are no records in the 'Branch' table, cannot login", vbOKOnly, "Missing Data"
Else
    rsBranches.MoveLast
    '
    ReDim branchNumbers_array(rsBranches.RecordCount)
    ReDim branchLetters_array(rsBranches.RecordCount)
    ReDim branchNames_array(rsBranches.RecordCount)
    ReDim branchActive_array(rsBranches.RecordCount)
    
    rsBranches.MoveFirst
    Do Until rsBranches.EOF
    
        ' slot branches into the arrays
        i = i + 1
        branchNumbers_array(i) = rsBranches!branchcd
        branchLetters_array(i) = rsBranches!tmbranchletters
        branchNames_array(i) = rsBranches!branchname
        branchActive_array(i) = rsBranches!active
        
        ' only show active branches in the array
        'If rsBranches!active Then cmbBranch.AddItem Trim(rsBranches!branchcd) & "   " & Trim(rsBranches!branchname)
        rsBranches.MoveNext
    Loop
End If
For i = 1 To rsBranches.RecordCount
    Printer.Print branchLetters_array(i)
Next i
Printer.EndDoc
End Sub

Private Sub Command2_Click()

gstrWork = InputBox("", "Comment string", "SC1234/10/12345/20/@")

Call DecipherRMSComment(gstrWork, True)

MsgBox gstrRMSOrderNo, , "Order"
MsgBox gstrRMSOrderLine, , "Line"
MsgBox gstrRMSCoffNo, , "Coff"
MsgBox gstrRMSCoffLine, , "Coffline"
MsgBox gstrInvoiceNo, , "Invoice"

End Sub

Private Sub fileList1_Click()
'If fileList1.ListIndex <> -1 Then
'    mnuHansonPrintInvoices.Visible = True
'    mnuHansonImportInvoices.Visible = True
'    mnuHanson_Click
'End If
End Sub

Private Sub fileList1_DblClick()
Select Case Trim(txtSupplierCode)
Case "HANSON0002"
    'Call HansonOldInvoicePrint(fileList1.List(fileList1.ListIndex))
    Call HansonInvoicePrint(fileList1.List(fileList1.ListIndex))
Case "IBSTOC0001"
    Call IbstockInvoiceProcess(fileList1.List(fileList1.ListIndex))
Case "KEEPMOAT"
    Call KeepmoatInvoicePrint(fileList1.List(fileList1.ListIndex))
End Select
Printer.EndDoc
End Sub


Private Sub Form_Activate()

'rev_no = "v1.0"    ' Ibstock version
'rev_no = "v2.00"   ' Hanson
'rev_no = "v3.00"   ' Keepmoat
'rev_no = "v4.00"   ' 25/4/2007 Wienerberger
'rev_no = "v4.01"   ' 12/7/2007 Hanson Invoice Line now prints '000s correctly
'rev_no = "v14.05a" ' 23/7/2007 New version ready for Terca pilot runs
'rev_no = "v14.05b" ' 9/8/2007 Terca input now shows where new product codes are required
'rev_no = "v14.05c" ' 7/9/2007 EJS requested that NE* orders be converted automatically to ND
'rev_no = "v15.00"  ' 14/9/2007 ADD New version ready for imports from yard
rev_no = "v15.01"   ' 25/9/2007 ADD Suppress leading zeroes when storing Terca Advice Note and Invoice
                    ' to match numbers used when Terca send paper invoices
rev_no = "v15.02"   ' 25/9/2007 ADD Site address now created in dbo_EDI_in_head
rev_no = "v15.02a"  ' 2/11/2007 ADD RMS Transaction Header Net and VAT now checked against line totals
rev_no = "v15.02b"  ' 9/11/2007 ADD Mods for Till Sales
rev_no = "v15.03"   ' 12/11/2007 ADD QuotesRemoved() wrapped around Site Address details
rev_no = "v15.03a"  ' 29/11/2007 ADD QuotesRemoved() wrapped around Site Address details
rev_no = "v15.03b"  ' 7/12/2007 ADD First draft for Giddings
rev_no = "v15.03c"  ' 13/12/2007 ADD Quotesremoved wrapped around Address Fields for own Yards
rev_no = "v15.03d"  ' 28/12/2007 ADD SP Price wrongly taken from sop_lines instead of sop_revisions
rev_no = "v15.03e"  ' 1/1/08 ADD More Giddings mods made at home
rev_no = "v15.07"   ' 22/05/2008 (Simon Janes)
                    ' - The login screen is no longer used but instead uses a SQL login routine.
                    ' - Checks for / in buyers order number from on Wienerberger XML.
rev_no = "v15.07e"  ' 27/05/2008 (Simon Janes)
                    ' - Due to changes in the RMs data EDI now swaps 1000 for each for facing bricks.
rev_no = "v15.08"   ' 23/07/2008 (Simon Janes)
                    ' - Printer selection screen now shows for all printable items.
rev_no = "v15.08a"  ' 10/10/2008 (Simon Janes)
                    ' Stock EDI advice note numbers changed from 'L TILL ###' to 'L T ######' as once the transaction numbers reached 1000 it was trying to process them all as 100 thus using duplicate numbers.
rev_no = "v15.08b"  ' 15/12/2008 (Simon Janes)
                    ' VAT comparison between RMS and EDI now fully rounds to 2 decimal places.
                    ' Message box for VAT differences gives much more information.
                    ' Message box added for missing tax ID on RMS item record.
rev_no = "v16.03"   ' 07/04/2009 (Amy Jordan)
                    ' NE no longer converts to ND.
rev_no = "v16.04"   ' 29/05/2009 (Amy Jordan)
                    ' wrapped LLUN around all RMS addresses as it caused errors when NULL.
rev_no = "v16.05"   ' 27/09/2010 (Chris Moss)
                    ' file location of EDI invoices to import has been changed.
rev_no = "v16.06"   ' 20/10/2010 (Simon Janes)
                    ' The login routine works properly using the GPConn.dll.
rev_no = "v18.00"   ' 06/03/2012 (Simon Janes)
                    ' The login screens now work properly, had to use login.tag so it doesn't mess with invoicing.
                    ' The branch select screen no longer comes as apparently it's not needed.


rev_nos:

backform.Caption = backform.Tag & " " & rev_no

End Sub

Private Sub Form_Load()

gboolLoggedInOk = False
DBPath = "C:\brickinvoicing\"
Column3 = 4000
Column4 = Column3 + 1000
Column5 = Column4 + 1000
Column6 = Column5 + 1000

backform.Show

Login.Tag = "EDI"
Login.Show vbModal

'Load BranchSelect

End Sub


Private Sub mnuexit_Click()
Unload Me
End
End Sub

Private Sub mnuGiddingsPrintInvoices_Click()


Screen.MousePointer = 11
DoEvents
gboolTrace = False
gboolPrintFlag = True
gboolImportFlag = False
gboolEAN = False
gintInvoiceCount = 0
courier (10)

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

' use gintlistindex becuase i is used in the called routine
For gintListIndex = 1 To fileList1.ListCount
    
  ' next statement shows the highlight bar moving down the listbox to show progress
  fileList1.ListIndex = gintListIndex - 1
    
  Call GiddingsInvoiceProcess(fileList1.List(fileList1.ListIndex))
  
  DoEvents

Next gintListIndex

If gboolPrintFlag Then
    Printer.EndDoc
    MsgBox gintInvoiceCount & " invoices printed OK", , "Print Invoices"
 End If
 If gboolImportFlag Then
    MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
 End If

fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub mnuHanson_Click()
txtSupplierCode = "HANSON0002"
'populate list box with Hanson invoices
'fileList1.Path = "c:\EDIin\" & txtSupplierCode
fileList1.Path = "\\124.0.0.4\EDI\In\" & txtSupplierCode
fileList1.Visible = True

End Sub

Private Sub mnuHansonImportInvoices_Click()
Dim kk As Integer

eggTimer
gboolTrace = False
gboolPrintFlag = False
gboolImportFlag = True
gintInvoiceCount = 0

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

For kk = 1 To fileList1.ListCount

  Call HansonInvoiceProcess(fileList1.List(kk - 1))
  
  DoEvents
Next kk
fileList1.Refresh
Arrow

End Sub

Private Sub mnuHansonPrintInvoices_Click()
Dim kk As Integer

Screen.MousePointer = 11
DoEvents
gboolTrace = False
gboolPrintFlag = True
gboolImportFlag = False
gintInvoiceCount = 0

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

' use kk becuase i is used in the called routine
For kk = 1 To fileList1.ListCount

  Call HansonInvoiceProcess(fileList1.List(kk - 1))
  
  DoEvents

Next kk

fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub mnuIbstock_Click()
txtSupplierCode = "IBSTOC0001"
'populate list box with  invoices
fileList1.Path = "\\124.0.0.4\EDI\In\" & txtSupplierCode
fileList1.Visible = True
End Sub


Private Sub mnuIbstockImportInvoices_Click()

If fileList1.ListCount = 0 Then Exit Sub

eggTimer
gboolTrace = False
gboolPrintFlag = False
gboolImportFlag = True
gboolEAN = False
gintInvoiceCount = 0

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

Call printBatchReportHeader("Ibstock")

For gintListIndex = 1 To fileList1.ListCount

    ' next statement shows the highlight bar moving down the listbox to show progress
    fileList1.ListIndex = gintListIndex - 1

    Call IbstockInvoiceProcess(fileList1.List(gintListIndex - 1))
  
    DoEvents
Next gintListIndex

' close printer for single invoices or transfer report
Printer.EndDoc

If gboolPrintFlag Then
    
    MsgBox gintInvoiceCount & " invoices printed OK", , "Print Invoices"
 End If
 If gboolImportFlag Then
    MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
 End If

fileList1.Refresh
Arrow

End Sub

Private Sub mnuIbstockPrintInvoices_Click()


Screen.MousePointer = 11
DoEvents
gboolTrace = False
gboolPrintFlag = True
gboolImportFlag = False
gboolEAN = False
gintInvoiceCount = 0
courier (10)

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

' use gintlistindex becuase i is used in the called routine
For gintListIndex = 1 To fileList1.ListCount
    
  ' next statement shows the highlight bar moving down the listbox to show progress
  fileList1.ListIndex = gintListIndex - 1
    
  Call IbstockInvoiceProcess(fileList1.List(fileList1.ListIndex))
  
  DoEvents

Next gintListIndex

If gboolPrintFlag Then
    Printer.EndDoc
    MsgBox gintInvoiceCount & " invoices printed OK", , "Print Invoices"
 End If
 If gboolImportFlag Then
    MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
 End If

fileList1.Refresh
Screen.MousePointer = 1
DoEvents

End Sub


Private Sub mnuGiddings_Click()
txtSupplierCode = "GIDDINGS"
'populate list box with Hanson invoices
fileList1.Path = "\\124.0.0.4\EDI\In\" & "GIDDIN0001"
fileList1.Visible = True
End Sub


Private Sub mnuKeepmoat_Click()

End Sub

Private Sub mnuLoanhead_Click()

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

gstrYardName = "LOANHEAD"
gstrYardLetter = "L"
gstrBranchNumber = "42"
gstrBranchLetters = "SC"

'MsgBox RMSVATRate

Call getRMSInvoices

End Sub

Private Sub mnuMotherwell_Click()

gstrYardName = "MOTHERWELL"
gstrYardLetter = "M"
gstrBranchNumber = "42"
gstrBranchLetters = "SC"
Call getRMSInvoices

End Sub


Private Sub mnuNaylor_Click()
txtSupplierCode = "NAYLOR0001"
'populate list box with invoices
'fileList1.Path = "c:\"
fileList1.Path = "\\124.0.0.4\EDI\In\" & txtSupplierCode
fileList1.Visible = True
End Sub

Private Sub mnuNaylorPrint_Click()

End Sub

Private Sub mnuNaylorImportInvoices_Click()

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

End Sub

Private Sub mnuPrintHansonBricks_Click()

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

Call PrintBricksByWorks(txtSupplierCode)

End Sub


Private Sub mnuPrintTercaBricks_Click()

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

Call PrintBricksByWorks("OPTIRO0001")

End Sub


Private Sub mnuTerca_Click()
txtSupplierCode = "WIENER0001"
'populate list box with invoices
'fileList1.Path = "c:\"
fileList1.Path = "\\124.0.0.4\EDI\In\" & txtSupplierCode
fileList1.Visible = True

End Sub

Private Sub mnuTercaImportInvoices_Click()

If fileList1.ListCount = 0 Then Exit Sub

eggTimer
gboolTrace = False
gboolPrintFlag = False
gboolImportFlag = True
gboolEAN = False
gintInvoiceCount = 0

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

Call printBatchReportHeader("Terca")

For gintListIndex = 1 To fileList1.ListCount

    ' next statement shows the highlight bar moving down the listbox to show progress
    fileList1.ListIndex = gintListIndex - 1

    Call TercaInvoiceProcess(fileList1.List(gintListIndex - 1))
  
    DoEvents
Next gintListIndex

' close printer for single invoices or transfer report
Printer.EndDoc

If gboolPrintFlag Then
    
    MsgBox gintInvoiceCount & " invoices printed OK", , "Print Invoices"
 End If
 If gboolImportFlag Then
    MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
 End If

fileList1.Refresh
Arrow

End Sub

Private Sub mnuTercaPrintInvoices_Click()

Screen.MousePointer = 11
DoEvents
gboolTrace = False
gboolPrintFlag = True
gboolImportFlag = False
gboolEAN = False
gintInvoiceCount = 0
courier (10)

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

' use gintlistindex becuase i is used in the called routine
For gintListIndex = 1 To fileList1.ListCount
    
  ' next statement shows the highlight bar moving down the listbox to show progress
  fileList1.ListIndex = gintListIndex - 1
    
  Call TercaInvoiceProcess(fileList1.List(fileList1.ListIndex))
  
  DoEvents

Next gintListIndex

If gboolPrintFlag Then
    Printer.EndDoc
    MsgBox gintInvoiceCount & " invoices printed OK", , "Print Invoices"
 End If
 If gboolImportFlag Then
    MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
 End If

fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub
Private Sub mnuNaylorPrintInvoices_Click()


Screen.MousePointer = 11
DoEvents
gboolTrace = False
gboolPrintFlag = True
gboolImportFlag = False
gboolEAN = False
gintInvoiceCount = 0
courier (10)

frmPrinters.Show vbModal
If PrintOK = False Then Exit Sub

' use gintlistindex becuase i is used in the called routine
For gintListIndex = 1 To fileList1.ListCount
    
  ' next statement shows the highlight bar moving down the listbox to show progress
  fileList1.ListIndex = gintListIndex - 1
    
  Call NaylorInvoiceProcess(fileList1.List(fileList1.ListIndex))
  
  DoEvents

Next gintListIndex

If gboolPrintFlag Then
    Printer.EndDoc
    MsgBox gintInvoiceCount & " invoices printed OK", , "Print Invoices"
 End If
 If gboolImportFlag Then
    MsgBox gintInvoiceCount & " invoices imported OK", , "Import Invoices"
 End If

fileList1.Refresh
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub mnuYards_Click()
gstrBuyersCodeForSupplier = "TAYLOR0001"
gstrSuppliersCodeForBuyer = gconstEmptyString
gstrInvoiceCurrency = gconstGBP
gstrVATCode = gconstEmptyString ' dont need as BP invoice wont be created

gstrAddress1 = gconstEmptyString
gstrAddress2 = gconstEmptyString
gstrAddress3 = gconstEmptyString
gstrCity = gconstEmptyString
gstrState = gconstEmptyString
gstrCountry = gconstEmptyString
gstrPostCode = gconstEmptyString
End Sub

Private Sub mnuYardTest_Click()

gstrYardName = "TEST"
gstrYardInvoiceLineTable = "T_TransactionEntry"
gstrYardItemTable = "T_Item"

Call getRMSInvoices
End Sub


