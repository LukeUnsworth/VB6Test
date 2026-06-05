Attribute VB_Name = "Globals"
Option Explicit

Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public cmd As New ADODB.Command

' leave next line in GenDecs nit Dynamics so it is shared by xmlinvoice
Public gstrDummyOrder As String             ' branch letters & "DUMMY" for freeform invoices etc


' XML Invoice Decs

Public gstrEDIGroupCode As String * 10
Public gstrEDIVANCode As String * 10
Public gstrEDICustomerCode As String * 10
Public gstrEDISystemKey As String * 10
Public NodeInvoiceHeader As IXMLDOMNode
Public SubNodeInvoiceHeader As IXMLDOMNode
Public NodeInvoiceSiteAdd As IXMLDOMNode
Public SubNodeInvoiceSiteAdd As IXMLDOMNode
Public NodeInvoiceInvAdd As IXMLDOMNode
Public SubNodeInvoiceInvAdd As IXMLDOMNode
Public NodeInvoiceLines As IXMLDOMNode
Public SubNodeInvoiceLines As IXMLDOMNode
Public NodeInvoiceLine As IXMLDOMNode
Public NodeInvoiceTotals As IXMLDOMNode
Public SubNodeInvoiceTotals As IXMLDOMNode
Public Version As IXMLDOMProcessingInstruction

' GENERAL
Public i As Integer
Public j As Integer
Public gintwork As Integer
Public gstrWork As String
Public gcurWork As Currency
Public gdteWork As Date
Public gstrProgName As String
Public gtdfWork As TableDef
Public OK As Integer
Public Response As Integer
' use next 2 day for date ranges in reports
Public gdteStartDate As Date
Public gdteEndDate As Date
Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long

Public branchNumbers_array() As Integer
Public branchLetters_array() As String * 2
Public branchNames_array() As String * 30
Public branchActive_array() As Boolean

' CURRENCIES
Public gcurBatchInvoiceCount As Currency
Public gcurBatchInvoiceNet As Currency
Public gcurBatchInvoiceSettlement As Currency
Public gcurBatchInvoiceVAT As Currency
Public gcurBatchInvoiceTaxRate As Currency
Public gcurLicense As Currency
Public gcurAgent As Currency

' DATES
Public gdteSLPeriod1StartDate As Date
Public gdteSLPeriod1EndDate As Date
Public gdteSLPeriod2EndDate As Date
Public PLStartDate As Date
Public PLEndDate As Date


'FLAGS
Public gboolLumpSumInvoice As Boolean
Public gboolLoggedInOk As Boolean
Public gboolBadHeaderFlag As Boolean         ' used in EDI input
Public gboolBadLineFlag As Boolean           ' used in EDI input
Public gboolUnloadFlag As Boolean
Public gboolSupplyChain As Boolean
Public gboolValidateOnly As Boolean
Public gboolShowAll As Boolean

' ARRAYS
' 20/11/03 Tax Detail Codes and Rates are now stored in an array at startup
Public garrTaxCodes() As String
Public garrTaxRates() As Currency
Public garrTaxActIndx() As Long
Public garrTXDTLTYP() As Integer  ' 1 is S/L, 2 is P/L

' INTEGERS
Public gintListIndex As Integer ' used by xmlPurchaseInvoice to store current index of the listbox for possible later deletion
Public gintLineCount As Integer ' counts number of invoice lines for EDI invoice to customer
Public gintRevDays As Integer

' LONGS
Public glngCallOffNo As Long

' CONSTANTS
Public Const gconst1900 = "01/01/1900"
Public Const gconstACCOUNTS = "ACCOUNTS"
Public Const gconstAsterisk = "*"
Public Const gconstAsteriskRow = "*************************************************************"
Public Const gconstCREDIT = "CREDIT"                ' Dynamics user class
Public Const gconstDIRECTOR = "DIRECTOR"            ' Dynamics user class
Public Const gconstADMINMANAGER = "ADMINMANAGER"    ' Dynamics user class
Public Const gconstCOMMERCIAL = "COMMERCIAL"        ' Dynamics user class
Public Const gconstIT = "IT"                        ' Dynamics user class
Public Const gconstHW = "HW"                        ' Dynamics user class
Public Const gconstMARKETING = "MARKETING"          ' Dynamics user class
Public Const gconstPOSTORDER = "POSTORDER"          ' Dynamics user class
Public Const gconstPREORDER = "PREORDER"            ' Dynamics user class
Public Const gconstSALESMANAGER = "SALESMANAGER"    ' Dynamics user class
Public Const gconstSALES = "SALES"                  ' Dynamics user class
Public Const gconstSTOCK = "STOCK"                  ' Dynamics user class

Public Const gconstBrickWeight = 2.5        '  weight of 1 brick used for Intrastats
Public Const gconstCUTSTICK = "ZCUT&STICK"
Public Const gconstDELIVERED = "DELIVERED"
Public Const gconstDDMMYY = "dd/mm/yy"
Public Const gconstMMDDYY = "mm/dd/yy"
Public Const gconstDDMMYYYY = "dd/mm/yyyy"  ' Day string equivalent to ShortDate
Public Const gconstHHMMSS = " hh:mm:ss"
Public Const gconstDUPLICATE = "DUPLICATE"   ' Duplicate brick records in dbo_bricks share same supplier code
Public Const gconstEmptyString = ""         ' null string
Public Const gconstGBP = "GBP"

Public Const gconstNo = "No"
Public Const gconstOneSpace = " "           ' one space
Public Const gconstFROMHEADER = "FROMHEADER"
Public Const gconstZPALLETS = "ZPALLETS"
Public Const gconstSTD = "STD"
Public Const gconstVALIDATION = "VALIDATION" ' Used by EDI Purchase Invoice checking
Public Const gconstWORKS = "WORKS"
Public Const gconstYes = "Yes"

' insurance rates - sourced from Beazley Premium and Raters page of Marine section in 2015 folder

Global Const gconstUKCONTINGENTRATE = 0.0043
Global Const gconstUKFULLRATE = 0.008
Global Const gconstEUROPERATE = 0.007
Global Const gconstUSARATE = 0.1
Global Const gconstCHINARATE = 0.007
Global Const gconstRUSSIARATE = 0.1
Global Const gconstRESTOFWORLDRATE = 0.1

Public gboolFullyInsureUKHauliers As Boolean
Public gboolUKOrigin As Boolean

' STRINGS
Public rev_no As String
Public gstrAnalysisCode As String * 10      ' used in sidet, trnlogsp
Public gstrBranchName As String             ' full branch name
Public gstrBranchNumber As String           ' branch number (string)
Public gstrCompanyID As String * 3          ' TMB or TMD
Public gstrCoffNumberForPrinting As String  ' stores TMCoffNumber, overidded bys Customer CoffNumber if it exists
Public gstrCountry As String
Public gstrCustomer As String * 10
Public gstrDynDocNo As String               ' Deal No/Advice must be unique for each invoice
Public gstrIncoTerm As String
Public gstrOrder
Public gstrProdCode As String * 10          ' used in sidet, trnlogsp
Public gstrSalsterr As String               ' salespersons home branch
Public gstrSchedule As String               ' Schedule number for Agents
Public gstrSite1 As String * 30             ' global storage for site address fields
Public gstrSite2 As String * 30             ' global storage for site address fields
Public gstrSite3 As String * 30             ' global storage for site address fields
Public gstrSite4 As String * 30             ' global storage for site address fields
Public gstrSite5 As String * 30             ' global storage for site address fields
Public gstrSitePostCode As String * 8       ' global storage for site address fields
Public gstrSizeShape As String * 12         ' used in sidet, trnlogsp
'Public gstrUSERNAME As String * 3           ' user initials
Public gstrSupplier As String * 10          ' supplier code
Public gstrUSRCLASS As String           ' Dynamics user class


' FORMAT STRINGS
Public Const £dp2 = "£#,##0.00"
Public Const £dp4 = "£#,##0.0000"
Public Const £dp0 = "£#,##0"
Public Const dp0 = "#,##0"
Public Const dp2 = "#,##0.00"

' spreadsheet variables
Public gstrSpreadSheetName As String '* 100
Public gstrEmptySpreadSheetName As String '* 100
Public gstrSheetName As String
Public gnewTableDef As TableDef
Public gNewField As Field

'SP Credit Note and Adjustment Reasons
Global Const SPCRReason0 = "Quantity Overcharged"
Global Const SPCRReason1 = "Price Overcharged"
Global Const SPCRReason2 = "Quality Rebate - Customer keeps Bricks"
Global Const SPCRReason3 = "Returned Bricks or Pallets"
Global Const SPCRReason4 = "Incorrect Theoretical BP"

' variables for the database
Public dbCM As Database, wsCM As Workspace      ' linktmb
Public dbTMP As Database, wsTMP As Workspace    ' temptmb
Public dbSpreadsheet As Database
Public dbYard As Database
Public wsYard As Workspace
Public NetParms, DBName As String, DBUser As String, DBPwd As String, DBPath As String

' proven recordsets
Public rsBranch As ADODB.Recordset                ' One Branch
Public rsCoffHeader As Recordset            ' One Coff Header
Public rsCoffHeaders As Recordset           ' Many Coff Headers
Public rsCoffWorks As Recordset
Public rsCoffLine As Recordset
Public rsContact As Recordset
Public rsCurrency As Recordset              ' created at login from MC40200, used to get currnidx for a currency
Public rsDeliveryAddress As Recordset       ' RM00102 single records
Public rsDebitNoteHead As Recordset         ' Debit Note Header records
Public rsDiscHead As Recordset              ' Invoice header for extra discount debit note
Public rsDiscDet As Recordset               ' Invoice line for extra discount debit note
Public rsExchRate As Recordset
Public rsIncome As Recordset
Public rsKeyMaster As Recordset             ' used to verify if key exists
Public rsList As Recordset
Public rsOrdComm As Recordset
Public rsOrdHead As Recordset               ' One Order Header
Public rsOrdHeaders As Recordset            ' Many Order Headers
Public rsPiHead As Recordset                ' Purchase Invoice Header
Public rsPiDet As Recordset                 ' Purchase Invoice Detail Line
Public rsPiDetTmp As Recordset              ' Purchase Invoice Tmp Detail Line
Public rsProFormas As Recordset
Public rsRemitAdrs As Recordset             ' PM00300 single records
Public rsReverse As Recordset
Public rsSalesPeople As Recordset
Public rsSP As Recordset
Public rsSCHeadTmp As Recordset             ' SP Credit Note Headers
Public rsSCDetTmp As Recordset              ' SP Credit Note Detail Lines
Public rsSIHeadtmp As Recordset             ' SP Invoice Headers
Public rsSIDettmp As Recordset              ' SP Invoice Detail lines
Public rsSiCmt As Recordset
Public rsUnderchg As Recordset
Public rsQCRs As Recordset



Public rsVATWork As Recordset
Public rsPalletInvoices As Recordset

' variables for multi-currency
Public gstrExRateType As String
Public gcurXCHGRATE As Currency
Public gdtmEXCHDATE As Date
Public gdtmTIME1 As Date
Public gstrEXGTBLID As String * 10
 
' net vat and gross accummulators for summary invoices
Public total_SN As Currency
Public total_ST As Currency
Public total_SG As Currency
' just ordinary variables

Public SPIsModified As Boolean

Public LastSLType As String * 1, SIPageNo As Integer
Public HLSource As String

Public KillScreen As Boolean, IntInvNo As String, gstrBranchLetters As String, SPCDAppended As Boolean
Public rsSopHeadeR As Recordset
Public gintSalesSplit As Integer
Public gintSalesSplit2 As Integer
Public BPRevMode As String, FFInvMode As String

Public AddressType As Integer
Public PFShown As Boolean
Public EDOK As Boolean, SaveD As Boolean
Public NoteMustBeDone As Boolean
Public IHVal As Currency
Public PF_GoodsSuppliedBy As String, PF_DiscAmt As Currency, PF_SPDiscPerc As Currency, PF_SPSeqno As Long, PF_SPScrMode As String, PF_SPFrozen As Boolean, PFRevNo As String, PFOrderNo As String, PFLineNo As String
Public RevType As String, SPReady As Boolean
Public rsPF_adv As Recordset, rsPF_SiCmt As Recordset, rsPF_SiDettmp As Recordset
Public rsPF_tmp As Recordset, rsPF_Coff_Header As Recordset, rsPF_Coff_Line As Recordset
Public rsPF_Wks As Recordset, rsPF_dd87 As Recordset, rsPF_AltRevs As Recordset
Public rsPF_Sop_Revision As Recordset, rsPF_Invhead As Recordset, rsPF_Ordhead As Recordset
Public rsPF_DeliveryAddress As Recordset, rsPF_D As Recordset, rsPF_CustMain As Recordset

'Public rsPF_DeliveryAddress_NEW As ADODB.Recordset, rsPF_D_NEW As ADODB.Recordset, rsPF_CustMain_NEW As ADODB.Recordset
'Public rsPF_tmp_NEW As ADODB.Recordset, rsPF_Coff_Header_NEW As ADODB.Recordset, rsPF_Coff_Line_NEW As ADODB.Recordset
'Public rsPF_adv_NEW As ADODB.Recordset, rsPF_SiCmt_NEW As ADODB.Recordset, rsPF_SiDettmp_NEW As ADODB.Recordset

Public rsPF_Coffs As Recordset, rsPF_Sysnos As Recordset
Public DebitFromSvc As Boolean, PFViewOnly As Boolean, PFCustCode As String
Public PLCQty As Currency, GoodsSuppliedBy As String
Public rsBadLines As Recordset, rsAltRevs As Recordset, rsTmp As Recordset
Public BPTheo As Currency
Public bpScrMode As String, bpDetMode As String
Public SPDiscPerc As Currency
Public SPSeqno As Integer
Public SPCRSeqno As Integer
Public BPDBSeqno As Integer
Public Temp_SP_Cr_No As String, Temp_BP_Db_No, Temp_BP_Cr_No As String
Public Temp_PF_Inv_No As String
Public Plot_Data_Reqd As Boolean
Public SOP_Note As String, CO_Note1 As String, CO_Note2 As String, CO_Note3 As String
Public rsDA As Recordset
Public qsql As String, TSQL As String
Public rsWks As Recordset ' 15/2/2 can be removed if supplrchoose screen is no longer required
Public PrintText As String
Public is_CopyInvoice As Boolean
Public SPCRSupplr As String, SPCRHaulier As String
Public BPDBComments As String
Public SPCRComments As String
Public BPDBLengthUnit As String
Public intraCntry As String, intraMake As Boolean

Public CreateUCPend As Boolean
Public oDisAvAmt As Currency, oDsCpCta As Currency
Public nonDiscAmt As Currency, DiscAmt As Currency
Public SPCRMode As String, BPDBCalled As Boolean
Public SPCRLengthUnit As String, bo As String, bc As String
Public InvRefString As String
Public DebitNoteDesc As String
Public c3 As String
Public SupplierTaxcode As String
Public ovcNet As Currency, ovcTax As Currency, ovcGross As Currency
Public bpOverChg As Boolean, bpDebitScreenCalled As Boolean
Public ContactFormalName As String, ContactInformalName As String
Public c1 As String, debittc As String
Public BPDBReady As Boolean, BPSZReady As Boolean, BPCRSZReady As Boolean
Public rsDebits As Recordset, rsCredits As Recordset
Public bpDBAdd As Boolean, bpCRAdd As Boolean
Public bp_drawn As Boolean

Public BPCalledFromSP As Boolean
Public SaveBPInvoice
Public DeleteSPPend
Public ProcessDebitNote As Boolean
Public SpecialBPNote As String

Public totNet As Currency
Public totVat As Currency
Public gcurLineBP As Currency
Public gcurLIneSP As Currency


Public tmp_rsOrdHead As Recordset
Public tmp_rsSIHeadtmp As Recordset
Public tmp_rsSIDettmp As Recordset

Public gboolCancelled As Boolean
Public maxdiscount As Currency
Public SpScrMode As String
Public SpFrozen As Boolean

Public ScreenReady As Boolean
Public cr_or_tab As Boolean
Public ProdCubable As Boolean
Public PriceManual As Boolean

' general recordsets

Public rsBPInv As Recordset
Public rsBPOrdHd As Recordset
Public rsBranches As Recordset          ' Used by branchselect screen and remove holds
Public rsBrick As Recordset             ' Brick product record
Public rscontrol As Recordset           ' not used but required by logos.frm
Public rsCountry As Recordset           ' single record from country table
Public rsCustAddr As Recordset          ' created by ADD for getCustAddress - single record or all addresses for 1 customer
Public rsCustomer As ADODB.Recordset          ' created by ADD for getCustomer - single record
Public rsAllCustomers As Recordset      ' holds all customer records permanently for populating combos
Public rsDiscountTerms As Recordset     ' SY03300 discount terms records
Public rsEDIInvoiceHead As Recordset    ' EDI invoice headers from suppliers
Public rsEDIInvoiceLine As Recordset    ' EDI all invoice lines from all suppliers
Public rsEDIInvoiceTempLine             ' EDI invoice lines from supplier for 1 invoice only when printing
Public rsGLaccount As Recordset
Public rsHolds As Recordset             ' Used by Remove Holds screen
Public rsTX00201 As Recordset           ' TX00201 Tax Detail Record
Public rsInvDet As Recordset            ' Invoice Detail lines for printing
Public rsInvHead As Recordset           ' Invoice Headers for printing
Public rsInvProdList As Recordset
Public rsInvSizeList As Recordset
Public rsNextPeriod As Recordset
Public rsOpenperiods As Recordset
Public rsOrdProdList As Recordset       ' used for service invoices
Public rsPMkeyMstr As Recordset         ' used for PM_key_mstr to spot potential duplicate references
Public rsProduct As Recordset
Public rsProcessLocks As Recordset      ' The process table so only one user runs Post Invoices
Public rsSiDet As Recordset             ' Sales Invoice line
Public rsSiHead As Recordset            ' Sales Invoice Header and Sales Credit Note Header records
Public rsSIDetPend As Recordset         ' SP awaiting a BP
Public rsSPffInv As Recordset
Public rsSopLine As Recordset           ' created by ADD for get_sopline
Public rsSopCoffLine As Recordset       ' union record set of sopLine and CoffLine
Public rsSopRevision As Recordset
Public rsSPBatches As Recordset         ' invoice and credit note batch records
Public rsSummCr As Recordset            ' used for summary credit notes
Public rsSummCrTot As Recordset
Public rsSummInv As Recordset
Public rsSupplier As Recordset          ' one supplier for ad-hocs
Public rsAllSuppliers As Recordset      ' all suppliers created in Form_load
Public rsSysKeys As Recordset
Public rsSysNos As Recordset
Public rsTaxDet As Recordset
Public rsTaxSch As Recordset
Public rsTemp As Recordset                  ' temp recordset for one-offs
Public rsTrnLogBP As Recordset
Public rsTrnLogSP As Recordset
Public rsWolseleyBranches As Recordset
Public rsWorks As Recordset
Public rsVATNumber As Recordset

Public rsNewSPInv As Recordset

'Printing recordsets
Public rsInvPSup As Recordset, rsInvPCus As Recordset
Public rsInvPOrd As Recordset, rsInvPAdr As Recordset
Public rsInvPDadr As Recordset

'Printing vars
Public this_invoice As Variant
Public suppCountry As String
Public stor_currenty As Integer ' stores printer.currenty
Public branchAddress(7) As String
Public printHeadings As Boolean ' tells new page print to print column headings
Public pageBottomBuffer As Integer ' triggers a new page
Public Column0 As Long
Public Column1 As Long
Public Column2 As Long
Public Column3 As Long
Public Column4 As Long
Public Column5 As Long
Public Column6 As Long
Public Column7 As Long
Public column8 As Long
Public Column9 As Long
Public Column10 As Long
Public Column11 As Long

'Arrays for borrowed functionality
'Public incoterm_index As Integer
Public uofm_array() As String * 6
Public uofmLengthMeasure() As String * 2
Public per_array() As String * 6
Public perLengthMeasure() As String * 2
Public combination_array() As Boolean
Public unit_index As Integer
Public lengthuofm_array() As String * 6
Public lengthunit_index As Integer
Public volumeuofm_array() As String * 6
Public volumeunit_index As Integer
Public invoiceTrigger_array(2) As String * 15
Public invoiceTrigger_index As Integer
Public productCode_array() As String * 3
Public productCubable_array() As Boolean
Public productTooEX_array() As String * 2


Public BPInvTrap As Boolean
Public BPIntInvno As String
Public CR_Rsn As String

Public Clicked_Cancel As Boolean

Public PrintCurncyID As String * 3 ' ADD 13/1/2000
Public WHAT_CREDIT_LIST As String ' MJB 21/12/99

Public OtherBranch As Boolean



Public SPInvoiceUnique As Boolean


Public PRINTING_PROBLEM As Boolean

Public tmpSuppInvNo As String

' very important that next 3 are strings
Public CreatdDt As String
Public thismonthstart As String
Public thismonthend As String

'SEJ
Public StoreOrder As String
Public StoreLine As String
Public StoreAdvice As String
Public StoreUCNo As String

Public strSitecode As String ' used when printing summary invoices

Public StoreRow As Integer
Public StoreCol As Integer

Public PrintOK As Boolean

Public StoreImpNotes As String
Public StoreCoffNotes As String
Public StoreNotes As String
Public StoreHQNotes As String

Public UserFullName As String

Public gboolCancelPrint As Boolean
Public GlobalFilePath As String
Public GlobalFileName As String
Public ShowEDIStockInbox As Boolean

Public BackupBranchLetters As String
Public BackupBranchNumber As String
Public BackupBranchName As String

'INVOICE QUERIES
Public QueryAdvice As String
Public QueryDelDate As String
Public QueryInvDate As String
Public HQVersion As Boolean
Public WhichExport As String

Public rsPFSopHeader As ADODB.Recordset

'Public CrysApp As New CRAXDDRT.Application
'Public CrysRep As New CRAXDDRT.Report

Public SpreadsheetConnection As ADODB.Connection
Public StatementCompany As String
Public rsGetStatementHeaders As ADODB.Recordset

Public AlreadyRunningWkyAntInc As Boolean
