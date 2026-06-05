Attribute VB_Name = "Dynamics"
Option Explicit

'Public Cmd As New ADODB.Command

'******************************************************************

' PM PURCHASES

Public Const gconstPMSeries = 4
Public Const gconstPMSource = "PM_Trxent"

' values for doctype
Public Const gconstPMdoctypeInvoice = 1
Public Const gconstPMdoctypeReversal = 3
Public Const gconstPMdoctypeDebitNote = 4
Public Const gconstPMdoctypeCreditNote = 5

' values for disttype
Public Const gconstPMdisttypeCreditors = 2
Public Const gconstPMdisttypeDiscountAvailable = 3
Public Const gconstPMdisttypePurchase = 6 ' also use for Debit Note reversals
Public Const gconstPMdisttypeTaxes = 10

'******************************************************************

' RM SALES

Public Const gconstSPCR = "SPCR" ' used to find next Credit Note number in dbo_sysnos table

Public Const gconstRMSeries = 3
Public Const gconstRMSource = "RM_Sales"

' values for doctype
Public Const gconstRMdoctypeInvoice = 1
Public Const gconstRMdoctypeCreditNote = 6 ' the 7.5 SDK says 5 !!!!!!!!!!!

' values for rmdtypal
Public Const gconstRMdtypalInvoice = 1
Public Const gconstRMdtypalCreditNote = 7

' values for distribution type
Public Const gconstRMdisttypeCreditNoteDiscount = 2
Public Const gconstRMdisttypeDebtors = 3
Public Const gconstRMdisttypeInvoiceDiscount = 5
Public Const gconstRMdisttypeSales = 9
Public Const gconstRMdisttypeFreight = 11
Public Const gconstRMdisttypeTaxes = 13
Public Const gconstRMdisttypeCreditNote = 19

'*****************************************************************

' these variables should all be specific to Dynamics


' variables used for batches
Public gstrAdviceNote As String             ' Advice Note number for Dynamics document creation
Public gstrBatchNumber As String
Public gcurBatchTotal As Currency
Public gconstCREDITNoteNo As String * 16
Public gstrCURNCYID As String
Public gstrDocnumbr As String * 20
Public gstrDocumentDescriptionText As String * 30
Public gstrInternalSPInvoiceno As String
Public gstrInternalBPInvoiceno As String
Public gstrNewDebitNoteNo As String * 16    ' New Debit Note Number to reverse an existing
Public gstrNewInvoiceNumber As String
Public gstrOldDebitNoteNo As String * 16
Public gstrTMOrderNumberList As String * 20
Public gintNUMOFTRX As Integer
Public glngSequenceNumber As Long

' variables for any document
Public gcurnetgbp As Currency
Public gcurDiscGBP As Currency
Public gcurtaxgbp As Currency
Public gcurgrossgbp As Currency

Public gcurNetCurncy As Currency
Public gcurDiscCurncy As Currency
Public gcurTaxCurncy As Currency
Public gcurGrossCurncy As Currency

Public gdtmTaxDate As Date
Public gdtmDueDate As Date

' next 3 hold the index to G/L accounts for PM side
Public PurchActIndx As Long
Public CreditorActIndx As Long
Public glngTaxActIndx As Long

' next 3 hold the index to G/L accounts for RM side
Public DebtorActIndx As Long
Public SalesActIndx As Long
' next 3 hold the index to G/L accounts for RM side
Public glngDebtorGLIndex As Long
Public glngGBPDebtorGLIndex As Long
Public glngEURDebtorGLIndex As Long
Public glngUSDDebtorGLIndex As Long

' Other tax & VAT fields
Public gstrTaxDtlID As String
Public gcurTXDTLPCT As Currency     ' taken from the TX00201 table value normally 17.50
Public gintECTRX As Integer         ' 1 indicates intrastat record required

' Exchange Rates
Public Const gconstAVERAGE = "AVERAGE"
Public Const gconstBUY = "BUY"
Public Const gconstSELL = "SELL"


Public Function Blacklisted(customer) As Boolean
Blacklisted = False
Select Case Trim(customer)
Case "CUSTOM0021"
    Blacklisted = True
End Select
End Function

Public Function RMDueDate(taxDate As Date, PYMTRMID As String) As Date
Dim ctmp As String

' returns due date

Select Case Trim(PYMTRMID)
Case "BOE60"
    RMDueDate = CDate(taxDate) + 60
Case "BOE75"
    RMDueDate = CDate(taxDate) + 75
Case "BOE90"
    RMDueDate = CDate(taxDate) + 90
Case "NETT30"
    RMDueDate = CDate(taxDate) + 30
Case "PBD"
    RMDueDate = CDate(taxDate)
Case "EOM_FOLLOWING", "EOM _FOLLOWING", "EOM FOLLOWING"
    Select Case Month(CDate(taxDate))
    Case 1, 3, 5, 7, 8, 10, 12
        ctmp = "31/" + Trim(Str(Month(CDate(taxDate)))) + "/" + Trim(Str(Year(CDate(taxDate))))
        RMDueDate = DateAdd("m", 1, CDate(ctmp))
    Case 4, 6, 9, 11
        ctmp = "30/" + Trim(Str(Month(CDate(taxDate)))) + "/" + Trim(Str(Year(CDate(taxDate))))
        RMDueDate = DateAdd("m", 1, CDate(ctmp))
        RMDueDate = "31/" + Str(Month(RMDueDate)) + Str(Year(RMDueDate))
    Case 2
        If Year(CDate(taxDate)) Mod 4 <> 0 Then
            ctmp = "28/" + Trim(Str(Month(CDate(taxDate)))) + "/" + Trim(Str(Year(CDate(taxDate))))
        Else 'LEAP YEAR
            ctmp = "29/" + Trim(Str(Month(CDate(taxDate)))) + "/" + Trim(Str(Year(CDate(taxDate))))
        End If
        RMDueDate = "31/3/" + Trim(Str(Year(CDate(taxDate))))
        'SET IT TO LAST DAY OF MARCH
    Case Else
        ctmp = Now()
        RMDueDate = DateAdd("m", 1, CDate(ctmp))
    End Select
Case Else
    RMDueDate = CDate(taxDate)
End Select

RMDueDate = CDate(Format(RMDueDate, gconstDDMMYYYY))

End Function

'
Public Sub createBatchHeader(glpostdt As Date, bchsourc As String, bachnumb As String, series As Integer, CHEKBKID As String, NUMOFTRX As Integer, bchtotal As Currency)

' create a new batch in batch_headers for RM and PM batches

TSQL = "INSERT INTO batch_headers (GLPOSTDT , BCHSOURC, BACHNUMB, SERIES," & _
"BACHFREQ , MODIFDT, CREATDDT, BCHSTTUS, ORIGIN,CHEKBKID,CNTRLTRX,NUMOFTRX,CNTRLTOT,BCHTOTAL,BCHCOMNT"
TSQL = TSQL & ") VALUES ("
TSQL = TSQL & "'" & Format(glpostdt, gconstDDMMYYYY) & "',"   ' GLPOSTDT
TSQL = TSQL & "'" & bchsourc & "',"                         ' BCHSOURC RM_Sales,
TSQL = TSQL & "'" & bachnumb & "',"                         ' BACHNUMB
TSQL = TSQL & Str(series) & ","                             ' SERIES 3=Sales,4=Purchasing
TSQL = TSQL & "1,"                                          ' BACHFREQ always 1
TSQL = TSQL & "'" & Format(Now(), gconstDDMMYYYY) & "',"      ' MODIFDT always now
TSQL = TSQL & "'" & Format(Now(), gconstDDMMYYYY) & "',"      ' CREATDDT always now
TSQL = TSQL & "0,"                                          ' BCHSTTUS always 0 for available
TSQL = TSQL & "1,"                                          ' ORIGIN always 1 for From Transaction Entry
TSQL = TSQL & "'" & CHEKBKID & "',"                         ' CHEKBKID normally LCA
TSQL = TSQL & Str(NUMOFTRX) & ","                           ' CNTRLTRX
TSQL = TSQL & Str(NUMOFTRX) & ","                           ' NUMOFTRX
TSQL = TSQL & Str(bchtotal) & ","                           ' CNTRLTOT
TSQL = TSQL & Str(bchtotal) & ","                           ' BCHTOTAL gross including tax
TSQL = TSQL & "'Created By " & Trim(DBUser) & " at " & Format(Now, "hh:mm dd/mm/yyyy") & "')" ' Batch Comment

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub

Public Sub createPMDistribution(ByVal DBName As String, vchnumbr As String, creditGBP As Currency, debitGBP As Currency, creditCurrency As Currency, debitCurrency As Currency, actindx As Long, vendorID As String, CurncyID As String, CURRNIDX As Long, DSTSQNUM As Long, disttype As Integer)

' creates an N/L distribution record for a Purchase Ledger transaction

TSQL = "INSERT INTO pm_distribution_work_open (INTERID,VCHRNMBR, CNTRLTYP, CRDTAMNT," & _
    "DEBITAMT, ORCRDAMT, ORDBTAMT, DSTINDX, DSTSQNUM, DISTTYPE, PSTGSTUS," & _
    "VENDORID,curncyid,CURRNIDX) VALUES ("
    TSQL = TSQL & "'" & DBName & "',"                       ' INTERID TMB,TMT etc
    TSQL = TSQL & "'" & Left(vchnumbr, 16) & "',"           ' VCHRNMBR
    TSQL = TSQL & "0,"                                      ' CNTRLTYP
    TSQL = TSQL & Str(creditGBP) & ","                      ' CRDTAMNT in GBP
    TSQL = TSQL & Str(debitGBP) & ","                       ' DEBITAMT in GBP
    TSQL = TSQL & Str(creditCurrency) & ","                 ' OCRDAMT  in currency
    TSQL = TSQL & Str(debitCurrency) & ","                  ' ORDBTAMT in currency
    TSQL = TSQL & Str(actindx) & ","                        ' DSTINDX
    TSQL = TSQL & Str(DSTSQNUM) & ","                       ' DSTSQNUM nextsequencenumber
    TSQL = TSQL & Str(disttype) & ","                       ' DISTTYPE
    TSQL = TSQL & "0,"                                      ' PSTGSTUS always 0
    TSQL = TSQL & "'" & SupplierConvert(Left(vendorID, 10)) & "',"           ' VENDORID
    TSQL = TSQL & "'" & Trim(CurncyID) & "',"               ' CURNCYID
    TSQL = TSQL & Str(CURRNIDX) & ")"                       ' CURRNIDX

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub

Public Sub createPMkeyMstr(VCHRNMBR As String, doctype As Integer, vendorID As String, docnumbr As String, taxDate As Date)

' creates a key entry in a master table
' the table should first be checked to ensure that the key doesnt already exist

' called from
'       BPInvPost
'       BPDebitRevMain
'       BPCreditMain (twice)
'       BPDebitOrdMain
'       BPDEbitMoneyMain
'       BPDebitDiscountMain
'       BPFreeCRMain
'       BPFreeInvMain


TSQL = "INSERT INTO pm_key_mstr (CNTRLNUM , CNTRLTYP, DCSTATUS, DOCTYPE," & _
"VENDORID, DOCNUMBR, DUEDate, DOCDATE,BCHSOURC) VALUES ("
TSQL = TSQL & "'" & Left(VCHRNMBR, 16) & "',"               ' CNTRLNUM
TSQL = TSQL & "0,"                                          ' CNTRLTYP always 0
TSQL = TSQL & "1,"                                          ' DCSTATUS always 1
TSQL = TSQL & Str(doctype) & ","                            ' DOCTYPE
TSQL = TSQL & "'" & SupplierConvert(Left(vendorID, 10)) & "',"               ' VENDORID
TSQL = TSQL & "'" & Trim(docnumbr) & "',"                   ' DOCNUMBR
TSQL = TSQL & "'" & Format(taxDate, gconstDDMMYYYY) & "',"    ' RMDueDate
TSQL = TSQL & "'" & Format(taxDate, gconstDDMMYYYY) & "',"    ' DOCDATE
TSQL = TSQL & "'" & gconstPMSource & "')"                   ' BCHSOURC

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub

Public Sub createPMMultiCurrency(dcstatus As Integer, doctype As Integer, VCHRNMBR As String, docdate As Date, vendorID As String, CurncyID As String, CURRNIDX As Long, RATETPID As String, exgtblid As String, xchgrate As Currency, exchdate As Date, TIME1 As Date, MULTIPLYDIVIDE As Integer, netCurrency As Currency, taxCurrency As Currency, grossCurrency As Currency)

' creates a multicurrency record for PM only
' always shadows a pm_transaction_work record

TSQL = "INSERT INTO MC020103 ("
TSQL = TSQL & "DCSTATUS,DOCTYPE,VCHRNMBR,PMNTNMBR,DOCDATE,"
TSQL = TSQL & "VENDORID,CURNCYID,CURRNIDX,RATETPID,EXGTBLID,"
TSQL = TSQL & "XCHGRATE,EXCHDATE,TIME1,RTCLCMTD,ORCTRXAM,"
TSQL = TSQL & "OPURAMT,ORFRTAMT,OMISCAMT,ORTAXAMT,ORCASAMT,"
TSQL = TSQL & "ORCHKAMT,ORCHKTTL,ORCCDAMT,ORAPPAMT,ORDISTKN,"
TSQL = TSQL & "ORDATKN,ORDDLRAT,ORTDISAM,ORWROFAM,OBKPURAMT,"
TSQL = TSQL & "ORBKTFRT,ORBKTMSC,UNGANLOS,OCHGAMT," ' only 4 in this row
TSQL = TSQL & "ORDOCAMT,ODISAMTAV,ORGAPDISCTKN,OTOTPAY,OR1099AM,"
TSQL = TSQL & "DENXRATE,MCTRXSTT) VALUES ("

TSQL = TSQL & Str(dcstatus) & ","                           ' DCSTATUS 2=open
TSQL = TSQL & Str(doctype) & ","                            ' Doctype
TSQL = TSQL & "'" & Trim(VCHRNMBR) & "',"                   ' VCHRNMBR
TSQL = TSQL & "'',"                                         ' PMNTNMBR ***********
TSQL = TSQL & "'" & Format(docdate, gconstDDMMYYYY) & "',"  ' DOCDATE

TSQL = TSQL & "'" & SupplierConvert(vendorID) & "',"        ' VENDORID
TSQL = TSQL & "'" & Trim(CurncyID) & "',"                   ' curncyid  Currency
TSQL = TSQL & CURRNIDX & ","                                ' Currency Descriptor
TSQL = TSQL & "'" & RATETPID & "',"                         ' RATETPID
TSQL = TSQL & "'" & exgtblid & "',"                         ' EXGTBLID

TSQL = TSQL & Str(xchgrate) & ","                           ' XCHGRATE
TSQL = TSQL & "'" & Format(exchdate, "dd/mm/yyyy") & "',"
TSQL = TSQL & "'" & Format(TIME1, "dd/mm/yyyy hh:mm:ss") & "',"
TSQL = TSQL & MULTIPLYDIVIDE & ","                          ' divide rates
TSQL = TSQL & Str(grossCurrency) & ","                     ' orctrxam"

TSQL = TSQL & Str(netCurrency) & ","                        ' opuramnt
TSQL = TSQL & "0,"                                          ' orfrtamnt freight amount
TSQL = TSQL & "0,"                                          ' ormiscamt
TSQL = TSQL & Str(taxCurrency) & ","                        ' ortaxamt
TSQL = TSQL & "0,"                                        ' orcasamt cash

TSQL = TSQL & "0,"                                        ' orchkamt
TSQL = TSQL & "0,"                                     ' orchkttl
TSQL = TSQL & "0,"                                        ' orccdamt
TSQL = TSQL & "0,"                                        ' orappamt
TSQL = TSQL & "0,"                                        ' ordistkn

TSQL = TSQL & "0,"                                        ' ordatkn
TSQL = TSQL & "0,"                                        ' orddlrat
TSQL = TSQL & "0,"                                        ' ortdisam
TSQL = TSQL & "0,"                                        ' orwrofam
TSQL = TSQL & "0,"                                        ' obkpuramt

TSQL = TSQL & "0,"                                        ' orbktfrt
TSQL = TSQL & "0,"                                        ' orbktmsc
TSQL = TSQL & "0,"                                        ' unganlos
                                                          ' rmcerrs
TSQL = TSQL & Str(grossCurrency) & ","                    ' ochgamt

TSQL = TSQL & Str(grossCurrency) & ","                    ' ordocamt
TSQL = TSQL & "0,"                                        ' ordisamtav
TSQL = TSQL & "0,"                                        ' orgapdisctkn
TSQL = TSQL & "0,"                                        ' ototpay
TSQL = TSQL & "0,"                                        ' or1099am


TSQL = TSQL & "0,"                                        ' denxrate
TSQL = TSQL & "0)"                                        ' mctrxstt

'MsgBox TSQL

dbCM.Execute TSQL, dbSeeChanges + dbSQLPassThrough
End Sub


Public Sub getProcessLock(LockKey)
OK = False

qsql = "SELECT busy,lockedby FROM dbo_process_locks WHERE process = '" & LockKey & "'"
Set rsProcessLocks = dbCM.OpenRecordset(qsql, dbOpenDynaset)

If rsProcessLocks.BOF And rsProcessLocks.EOF Then Exit Sub
OK = True

End Sub

Public Function MakePMVoucherUnique(TempVoucherNo As String)
Dim nI As Integer

' On entry to this routine TempVoucherNo should be suppliers invoice number & Suppliers Code appended
' It will be returned as a unique string of up to 10 characters or a null string indicating failure

' First limit the invoice number to 10 characters. This is probably limited by trnlogbp

TempVoucherNo = Left(TempVoucherNo, 10)

qsql = "SELECT CNTRLNUM FROM pm_key_mstr WHERE CNTRLNUM='" & Trim(TempVoucherNo) & "'"
Set rsPMkeyMstr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsPMkeyMstr.EOF And rsPMkeyMstr.BOF Then
'OK, no duplication
MakePMVoucherUnique = Trim(TempVoucherNo)
Exit Function
Else


    'SUPP INV NO UNIQUE
    Response = MsgBox("SUPPLIERS INVOICE NUMBER ERROR!" & Chr(10) & Chr(10) & "This suppliers invoice number has been used before, would you like to automatically change the last letter to make it unique?", vbYesNo + vbExclamation, "Please note....")
    If Response = vbNo Then
    MakePMVoucherUnique = ""
    Exit Function
    End If


    'MsgBox TempVoucherNo, , "This invoice is being changed because it already exists"
    ' lose the rightmost character of the 10
    TempVoucherNo = Trim(Left(TempVoucherNo, Len(TempVoucherNo) - 1))
    ' replace with each letter of the alphabet and try again
    For nI = 1 To 26
        MakePMVoucherUnique = TempVoucherNo + Chr(nI + 64)
        qsql = "SELECT CNTRLNUM FROM pm_key_mstr WHERE CNTRLNUM='" + Trim(MakePMVoucherUnique) + "'"
        Set rsPMkeyMstr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsPMkeyMstr.EOF And rsPMkeyMstr.BOF Then
        'OK, no duplication
        Exit Function
        End If
    Next nI
    ' cant make the voucher unique
    MakePMVoucherUnique = gconstEmptyString
End If
    
End Function


Public Sub createPMTax(VCHRNMBR As String, doctype As Integer, vendorID As String, bpbatchno As String, TAXDTLID As String, taxGBP As Currency, taxCurrency As Currency, netGBP As Currency, netCurrency As Currency, glngTaxActIndx As Long, CURRNIDX)

' this routine creates a tax record for a Purchase Invoice, C/N or D/N
' v7.5 table is PM10500

TSQL = "INSERT INTO pm_tax_work (VCHRNMBR, DOCTYPE, VENDORID," & _
        "BACHNUMB, TAXDTLID, TAXAMNT,ORTAXAMT,PCTAXAMT,ORPURTAX,ACTINDX, TDTTXPUR,ORTXBPUR,TXDTTPUR,ORTOTPUR,CURRNIDX) VALUES ("
    TSQL = TSQL & "'" & Trim(VCHRNMBR) & "',"           ' VCHRNMBR
    TSQL = TSQL & Str(doctype) & ","                    ' DOCTYPE 1=invoice,3=ReverseDN,5=CN
    TSQL = TSQL & "'" & SupplierConvert(Left(vendorID, 10)) & "',"       ' VENDORID
    TSQL = TSQL & "'" & bpbatchno & "',"                ' BACHNUMB
    TSQL = TSQL & "'" & TAXDTLID & "',"                 ' TAXDTLID
    TSQL = TSQL & Str(taxGBP) & ","                     ' TAXAMNT
    TSQL = TSQL & Str(taxCurrency) & ","                ' ORTAXAMT
    TSQL = TSQL & Str(taxGBP) & ","                     ' PCTAXAMT
    TSQL = TSQL & Str(taxCurrency) & ","                ' ORPURTAX
    TSQL = TSQL & Str(glngTaxActIndx) & ","                 ' ACTINDX
    TSQL = TSQL & Str(netGBP) & ","                     ' TDTTXPUR
    TSQL = TSQL & Str(netCurrency) & ","                ' ORTXBPUR
    TSQL = TSQL & Str(netGBP) & ","                     ' TXDTTPUR
    TSQL = TSQL & Str(netCurrency) & ","                ' ORTOTPUR
    TSQL = TSQL & CURRNIDX & ")"

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub


Public Sub createPMTransactionWork(bpbatchno As String, bchsourc As String, vchnumbr As String, descr As String, vendorID As String, docnumbr As String, doctype As Integer, grossGBP As Currency, docdate As Date, duedate As Date, netGBP As Currency, taxGBP As Currency, CurncyID As String, taxschid As String, ectrx As Integer) ', ByVal wrkCardName As String

' creates the actual invoice, credit, debit note etc in pm_transaction_work

' all values are in gbp only

' 12/11/2004 ectrx added

TSQL = "INSERT INTO pm_transaction_work (BACHNUMB, BCHSOURC, VCHNUMWK,TRXDSCRN," & _
"VENDORID, DOCNUMBR, DOCTYPE, DOCAMNT, DOCDATE,DUEDATE,PRCHAMNT," & _
"CHRGAMNT,CURTRXAM,MODIFDT,MDFUSRID,TAXAMNT,VCHRNMBR,CURNCYID,TAXSCHID,PCHSCHID,FRTSCHID,MSCSCHID,PSTGDATE,PORDNMBR,TAX_DATE,ECTRX) VALUES (" ',CARDNAME

'SECTION #1
TSQL = TSQL & "'" & bpbatchno & "',"                        ' BACHNUMB
TSQL = TSQL & "'" & bchsourc & "',"                         ' BCHSOURC
TSQL = TSQL & "'" & Trim(vchnumbr) & "',"                   ' voucher number
' Must be unique in the ledger. Always test before creation
TSQL = TSQL & "'" & Left(descr, 30) & "',"                  ' voucher description

'SECTION #2
TSQL = TSQL & "'" & SupplierConvert(Left(vendorID, 10)) & "',"               ' VENDORID
TSQL = TSQL & "'" & Left(docnumbr, 20) & "',"               ' DOCNUMBR
' Document number, starts with our orderno with suppliers invoice or c/n number appended
' Probably should be unique for the supplier , max length 20
TSQL = TSQL & Str(doctype) & ","                            ' DOCTYPE
' See declaratives in this module for predefined DOCTYPEs
TSQL = TSQL & Str(grossGBP) & ","                           ' DOCAMNT
TSQL = TSQL & "'" & Format(docdate, "Short Date") & "',"    ' DOCDATE
TSQL = TSQL & "'" & Format(duedate, "Short Date") & "',"    ' DUEDATE
TSQL = TSQL & Str(netGBP) & ","                             ' PRCHAMNT - net amount GBP

'SECTION #3
TSQL = TSQL & Str(netGBP + taxGBP) & ","                    ' CHRGAMNT - gross amount GBP
TSQL = TSQL & Str(netGBP + taxGBP) & ","                    ' CURTRXAM - gross amount gbp
TSQL = TSQL & "'" & Format(Now(), "Short Date") & "',"      ' MODIFDT
TSQL = TSQL & "'" & DBUser & "',"                           ' user id
TSQL = TSQL & Str(taxGBP) & ","                             ' TAXAMNT - tax GBP
TSQL = TSQL & "'" & Trim(vchnumbr) & "',"                   ' voucher number again
TSQL = TSQL & "'" & Trim(CurncyID) & "',"                   ' CURNCYID
TSQL = TSQL & "'" & taxschid & "',"                         ' TAXSCHID
TSQL = TSQL & "'" & taxschid & "',"                         ' PCHSCHID
TSQL = TSQL & "'" & taxschid & "',"                         ' FRTSCHID
TSQL = TSQL & "'" & taxschid & "',"                         ' MSCSCHID
TSQL = TSQL & "'" & Format(docdate, "Short Date") & "',"    ' PSTGDATE
TSQL = TSQL & "'NOT AVAILABLE',"                            ' PORDNMBR
TSQL = TSQL & "'" & Format(docdate, "Short Date") & "',"    ' TAX_DATE
TSQL = TSQL & Str(ectrx) & ")"                              ' ECTRX
'TSQL = TSQL & Trim(wrkCardName) & ")"                       ' CARDNAME

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub


Public Sub createRMDistribution(docnumbr As String, rmdtypal As Long, disttype As Integer, customer As String, creditGBP As Currency, debitGBP As Currency, creditCurrency As Currency, debitCurrency As Currency, CurncyID As String, CURRNIDX As Long, seqnumbr As Long, actindx As Long)

' creates an N/L distribution record for a Sales ledger transaction

' RM10101 brick

TSQL = "INSERT INTO RM_Distribution_Work (trxsorce,posted,pstgstus,changed,docnumbr,dcstatus,disttype,rmdtypal,seqnumbr,custnmbr,dstindx,debitamt,crdtamnt,projctid,userid,curncyid,currnidx,orcrdamt,ordbtamt,distref) VALUES("
        TSQL = TSQL & "' ',"                                            ' trxsorce always a space
        TSQL = TSQL & "0,"                                              ' posted always false
        TSQL = TSQL & "3,"                                              ' pstgstus 3=unposted
        TSQL = TSQL & "0,"                                              ' changed
        TSQL = TSQL & "'" & docnumbr & "',"                             ' docnumbr
        TSQL = TSQL & "1,"                                              ' dcstatus 1=work
        TSQL = TSQL & Str(disttype) & ","                               ' disttype
            ' disttype values specified in gconstRMdisttype* variables
        TSQL = TSQL & Str(rmdtypal) & ","                               ' rmdtypal
            ' rmdtypal values specified in gconstRMdtypal* variables
        TSQL = TSQL & Str(seqnumbr) & ","                               ' seqnumbr
        TSQL = TSQL & "'" & customer & "',"                             ' customer
        TSQL = TSQL & Str(actindx) & ","                                ' dstindx in global
        TSQL = TSQL & Str(debitGBP) & ","                               ' debitGBP
        TSQL = TSQL & Str(creditGBP) & ","                              ' crdtamnt gbp
        TSQL = TSQL & "'',"                                             ' projctid
        TSQL = TSQL & "'',"                                             ' userid
        TSQL = TSQL & "'" & CurncyID & "',"                              ' curncyid
        TSQL = TSQL & Str(CURRNIDX) & ","                               ' currnidx
        TSQL = TSQL & Str(creditCurrency) & ","                         ' orcrdamt
        TSQL = TSQL & Str(debitCurrency) & ","                          ' ordbtamt
        TSQL = TSQL & "'')"                                             ' distref
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End Sub


Public Sub createRMKeyMstr(docnumbr As String, rmdtypal As Integer, customer As String, docdate As Date)

' creates a Dynamics v7.5 record in RM_KEYS_MSTR

' called from :
'       SPInvPost
'       SPCRpost
'       SPFreeInvMain
'       SPFreeCreditmain

TSQL = "INSERT INTO RM_KEYS_MSTR (docnumbr,rmdtypal,dcstatus,bchsourc,trxsorce,custnmbr,cheknmbr,docdate) VALUES ("
TSQL = TSQL & "'" & docnumbr & "',"                     ' docnumbr (our invoice or C/Note No)
TSQL = TSQL & Str(rmdtypal) & ","                 ' rmdtypal
TSQL = TSQL & "1,"                                      ' dcstatus 1=work
TSQL = TSQL & "'" & gconstRMSource & "',"               ' bchsourc
TSQL = TSQL & "'',"                                     ' trxsorce
TSQL = TSQL & "'" & customer & "',"                     ' customer
TSQL = TSQL & "'',"                                     ' cheknmbr
TSQL = TSQL & "'" & Format(docdate, gconstDDMMYYYY) & "')" ' docdate
    
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub

Public Sub createRMSalesWork(doctype As Integer, rmdtypal As Integer, docnumbr As String, _
    docdate As Date, bachnumb As String, CUSTNMBR As String, _
    adrscode As String, _
    shipmthd As String, cstponbr As String, taxschid As String, _
    slsamnt As Currency, _
    frtamnt As Currency, miscamnt As Currency, taxamnt As Currency, _
    txengcld As Integer, docamnt As Currency, _
    CreditNoteDiscount As Currency, _
    PYMTRMID As String, CurncyID As String, _
    docdescr As String, RMDueDate As Date, _
    InvoiceDiscount As Currency, discdate As Date, dscdlram As Currency, dscpctam As Integer, DeliveryDate As Date, ectrx As Integer)

' this routine creates the sales invoice or credit note
' all balances are in £pounds with no foreign currency

TSQL = "INSERT INTO RM_SALES_WORK (doctype,rmdtypal,rmdnumwk,docnumbr,docprfix," & _
        "docdate,bachnumb,bchsourc,noteindx,custnmbr," & _
        "custname,adrscode,slprsnid,salsterr,comappto," & _
        "comdlram,ncomamnt,shipmthd,CSTPONBR,taxschid," & _
        "slschdid,frtschid,mscschid,costamnt,slsamnt," & _
        "trdisamt,trddisct,frtamnt,miscamnt,taxamnt," & _
        "bktslsam,bktfrtam,bktmscam,txengcld,docamnt," & _
        "appldamt,cashamnt,cbkidcsh,dcnumcsh,chekamnt," & _
        "cbkidchk,cheknmbr,cbkidcrd,dcnumchk,crcrdamt," & _
        "crcrdnam,rctnccrd,dcnumcrd,discrtnd,distknam," & _
        "disavtkn,wrofamnt,ppsamded,gstdsamt,acctamnt," & _
        "PYMTRMID,curncyid,posted,lstusred,rmtremsg," & _
        "RMDPEMSG,PTDUSRID,docdescr,glpostdt,DueDate," & _
        "disavamt,discdate,Tax_Date,dscdlram,dscpctam, " & _
        "SALEDATE,ECTRX)"
        
'TSQL = "INSERT INTO RM_SALES_WORK (doctype,rmdtypal,rmdnumwk,docnumbr,docprfix,docdate,bachnumb,bchsourc,noteindx,custnmbr,custname,adrscode,slprsnid,salsterr,comappto,comdlram,ncomamnt,shipmthd,CSTPONBR,taxschid,slschdid,frtschid,mscschid,costamnt,slsamnt,trdisamt,trddisct,frtamnt,miscamnt,taxamnt,bktslsam,bktfrtam,bktmscam,txengcld,docamnt,appldamt,cashamnt,cbkidcsh,dcnumcsh,chekamnt,cbkidchk,cheknmbr,cbkidcrd,dcnumchk,crcrdamt,crcrdnam,rctnccrd,dcnumcrd,discrtnd,distknam,disavtkn,wrofamnt,ppsamded,gstdsamt,acctamnt,PYMTRMID,curncyid,posted,lstusred,rmtremsg,RMDPEMSG,PTDUSRID,docdescr,glpostdt,RMDueDate)"

TSQL = TSQL & " VALUES("

TSQL = TSQL & Str(doctype) & ","                                ' doctype
TSQL = TSQL & Str(rmdtypal) & ","                               ' rmdtypal
TSQL = TSQL & "'" & docnumbr & "',"                             ' rmdnumwk
TSQL = TSQL & "'" & docnumbr & "',"                             ' docnumbr
TSQL = TSQL & "'',"                                             ' docprfix

TSQL = TSQL & "'" & Format(docdate, gconstDDMMYYYY) & "',"        ' docdate
TSQL = TSQL & "'" & Trim(bachnumb) & "',"                       ' bachnumb
TSQL = TSQL & "'RM_Sales',"                                     ' bchsourc
TSQL = TSQL & "0,"                                              ' noteindx
TSQL = TSQL & "'" & CUSTNMBR & "',"                             ' custnmbr
        
TSQL = TSQL & "'',"                                             ' custname
TSQL = TSQL & "'" & adrscode & "',"                             ' adrscode
TSQL = TSQL & "'',"                                             ' slprsnid
TSQL = TSQL & "'',"                                             ' salsterr
TSQL = TSQL & "0,"                                              ' comappto always 0
        
' next 2 fields may still be strings in the timber module
TSQL = TSQL & "0,"                                              ' comdlram commission amount
TSQL = TSQL & "0,"                                              ' ncomamnt
TSQL = TSQL & "'" & shipmthd & "',"                             ' shipmthd
TSQL = TSQL & "'" & cstponbr & "',"                             ' cstponbr
TSQL = TSQL & "'" & taxschid & "',"                             ' taxschid
 
 
TSQL = TSQL & "'" & taxschid & "',"                             ' slschdid
TSQL = TSQL & "'" & taxschid & "',"                             ' frtschid
TSQL = TSQL & "'" & taxschid & "',"                             ' mscschid
TSQL = TSQL & "0,"                                              ' costamnt cost of sales
TSQL = TSQL & "'" & Str(slsamnt) & "',"                         ' slsamnt sales amount net to p&l
        

TSQL = TSQL & "0,"                                              ' trdisamt trade discount not used
TSQL = TSQL & "0,"                                              ' trddisct level always 0
TSQL = TSQL & "'" & Str(frtamnt) & "',"                         ' frtamnt non-disc amount
TSQL = TSQL & "'" & Str(miscamnt) & "',"                        ' miscamnt
TSQL = TSQL & "'" & Str(taxamnt) & "',"                         ' taxamnt
        

        
TSQL = TSQL & "0,"                                              ' bktslsam
TSQL = TSQL & "0,"                                              ' bktfrtam
TSQL = TSQL & "0,"                                              ' bktmscam
TSQL = TSQL & "'" & Str(txengcld) & "',"                        ' txengcld - tax engine called
TSQL = TSQL & "'" & Str(docamnt) & "',"                         ' document amount before discounts
        

        
TSQL = TSQL & "0,"                                              ' appldamt
TSQL = TSQL & "0,"                                              ' cashamnt
TSQL = TSQL & "'',"                                             ' cbkidcsh string
TSQL = TSQL & "0,"                                              ' dcnumcsh
TSQL = TSQL & "0,"                                              ' chekamnt
        
TSQL = TSQL & "'',"                                             ' cbkidchk string
TSQL = TSQL & "'',"                                             ' cheknmbr
TSQL = TSQL & "'',"                                             ' cbkidcrd
TSQL = TSQL & "'',"                                             ' dcnumchk cheque number
TSQL = TSQL & "0,"                                              ' crcrdamt
        
TSQL = TSQL & "'',"                                             ' crcrdnam
TSQL = TSQL & "'',"                                             ' rctnccrd
TSQL = TSQL & "'',"                                             ' dcnumcrd
TSQL = TSQL & Str(-CreditNoteDiscount) & ","                    ' discrtnd discount returned on C/N
TSQL = TSQL & "0,"                                              ' distknam
        
TSQL = TSQL & "0,"                                              ' disavtkn
TSQL = TSQL & "0,"                                              ' wrofamnt
TSQL = TSQL & "0,"                                              ' ppsamded
TSQL = TSQL & "0,"                                              ' gstdsamt
TSQL = TSQL & Str(docamnt + CreditNoteDiscount) & ","           ' acctamnt
        
TSQL = TSQL & "'" & PYMTRMID & "',"                             ' PYMTRMID
TSQL = TSQL & "'" & CurncyID & "',"                             ' curncyid
TSQL = TSQL & "0,"                                              ' posted
TSQL = TSQL & "'',"                                             ' lstusred
TSQL = TSQL & "'',"                                             ' rmtremsg
        
TSQL = TSQL & "'',"                                             ' RMDPEMSG
TSQL = TSQL & "'',"                                             ' PTDUSRID
TSQL = TSQL & "'" & docdescr & "',"                             ' docdescr
TSQL = TSQL & "'" & Format(docdate, gconstDDMMYYYY) & "',"        ' glpostdt
TSQL = TSQL & "'" & Format(RMDueDate, gconstDDMMYYYY) & "',"      ' DueDate

TSQL = TSQL & "'" & Str(InvoiceDiscount) & "',"                 ' disavamt discount available for invoice
TSQL = TSQL & "'" & Format(discdate, gconstDDMMYYYY) & "',"       ' discdate
TSQL = TSQL & "'" & Format(docdate, gconstDDMMYYYY) & "',"        ' Tax_Date
TSQL = TSQL & dscdlram & ","                                    ' dscdlram discount available amount
TSQL = TSQL & "'" & Str(dscpctam) & "',"                        ' dscpctam integer discount % * 100
        
' new fields added for Rev7.5
TSQL = TSQL & "'" & Format(DeliveryDate, gconstDDMMYYYY) & "',"   ' SALEDATE
TSQL = TSQL & ectrx & ")"                                       ' Intrastat reqd 0 or 1

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
End Sub

Public Sub createRMTax(bachnum As String, rmdtypal As Integer, docnumbr As String, CUSTNMBR As String, TAXDTLID As String, glngTaxActIndx As Long, taxGBP As Currency, taxCurrency As Currency, netBeforeDiscountGBP As Currency, netBeforeDiscountCurrency As Currency, discountAvailableGBP As Currency, discountAvailableCurrency As Currency, CURRNIDX As Long)

' this routine creates a tax record for a Sales Invoice, C/N etc

' in rev5.5 this (US based) tax record wasnt important because VAT_WORK was used
' but in 7.5 the sales amount has to be passed differently

TSQL = "INSERT INTO RM_Tax_Work (bachnumb,rmdtypal,docnumbr,custnmbr,taxdtlid,actindx,bkouttax,taxamnt,ORTAXAMT,STAXAMNT,ORSLSTAX,taxdtsls,ORTOTSLS,tdttxsls,ORTXSLS,posted,SEQNUMBR,CURRNIDX) VALUES ("
TSQL = TSQL & "'" & bachnum & "',"                                      ' bachnumb
TSQL = TSQL & Str(rmdtypal) & ","                                       ' rmdtypal
TSQL = TSQL & "'" & docnumbr & "',"                                     ' docnumbr
TSQL = TSQL & "'" & CUSTNMBR & "',"                                     ' custnmbr
TSQL = TSQL & "'" & TAXDTLID & "',"                                     ' taxdtlid
TSQL = TSQL & Str(glngTaxActIndx) & ","                                     ' actindex
TSQL = TSQL & "0,"                                                      ' bkouttax
TSQL = TSQL & "'" & Str(taxGBP) & "',"                                  ' taxamnt   total VAT in GBP
TSQL = TSQL & "'" & Str(taxCurrency) & "',"                             ' ortaxamt  total VAT in currency
TSQL = TSQL & "'" & Str(taxGBP) & "',"                                  ' staxamt   total VAT in GBP
TSQL = TSQL & "'" & Str(taxCurrency) & "',"                             ' orslstax  total VAT in currency
TSQL = TSQL & "'" & Str(netBeforeDiscountGBP - discountAvailableGBP) & "',"           ' taxdtsls  Net less discount in GBP
TSQL = TSQL & "'" & Str(netBeforeDiscountCurrency - discountAvailableCurrency) & "'," ' ortotsls  Net less discount in currency
TSQL = TSQL & "'" & Str(netBeforeDiscountGBP - discountAvailableGBP) & "',"           ' tdttxsls  Net less discount in GBP
TSQL = TSQL & "'" & Str(netBeforeDiscountCurrency - discountAvailableCurrency) & "'," ' ortxsls   Net less discount in currency
TSQL = TSQL & "0,"                                                      ' posted
TSQL = TSQL & "16384,"                                                  ' SEQNUMBR
TSQL = TSQL & CURRNIDX & ")"                                            ' currnidx

dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub '
Public Sub createIntrastat(series As Integer, doctype As Integer, InvoiceNumber As String, sqncline As Long, CustorSupp As String, Txrgnnum As String, TaxCommodityCode As String, TransportModeCode As String, netGBP As Currency, taxGBP As Currency, docdate As Date, netCurncy As Currency, taxCurncy As Currency, cumWeight As Currency, CURRNIDX As Long, qty As Currency, Density As Currency)

' creates a record in vat_intra_work, values in currency and GBP

' currently called only by BPInvPost and BPFreeInvMain

' we currently allow only 1 Intrastat record per invoice/credit note
' but it is possible to have an Intrastat record for every distribution line
' or is it every multicurrency line ?
' sqncline in this table must match each distribution line

Dim transnature As Integer

' set ec transaction code for invoice etc
Select Case doctype
Case gconstPMdoctypeInvoice
    transnature = 10
Case gconstPMdoctypeCreditNote
    transnature = 16
Case Else
End Select


TSQL = "INSERT INTO vat_intra_work (series,doctype,docnumbr,sqncline,custnmbr,"
TSQL = TSQL & "ccode,CNTRYORGN,txrgnnum,tcc,tmcode,"
TSQL = TSQL & "transnature,goodsvalue,taxamnt,docdate,Tax_date,"
TSQL = TSQL & "orgdsval,ortaxamt,quantity,numass,lmass,"
TSQL = TSQL & "STTSTCLVL,ORGNTNGSTTSTCLVL,tradref,"
TSQL = TSQL & "RGN,PRT,PRCDRRGM,INCTRMS,CURRNIDX,"
TSQL = TSQL & "ARRDISP"
TSQL = TSQL & ") VALUES ("
        TSQL = TSQL & Str(series) & ","                         ' series 4 =PM
        TSQL = TSQL & Str(doctype) & ","                        ' doctype 1 =
        TSQL = TSQL & "'" & Trim(InvoiceNumber) & "',"          ' docnumbr
        TSQL = TSQL & Str(sqncline) & ","                       ' sqncline
        TSQL = TSQL & "'" & SupplierConvert(Left(CustorSupp, 10)) & "',"         ' custnmbr or vendorid
        
        TSQL = TSQL & "'" & Left(Txrgnnum, 2) & "',"            ' ccode (country code, DE etc)
        ' Use country of origin N/A next because we don't know where it came from
        ' If you write the proper country then write code to check the country exists
        ' in the CountryOfOrigin table
        TSQL = TSQL & "'N/A',"                                  ' CNTRYORGN
        TSQL = TSQL & "'" & Txrgnnum & "',"                     ' txrgnnum (VAT reg no)
        TSQL = TSQL & "'" & TaxCommodityCode & "',"             ' tcc (tax commodity code)
        TSQL = TSQL & "'" & TransportModeCode & "',"            ' tmcode (transport mode code)
        
        TSQL = TSQL & Str(transnature) & ","                    ' transnature
        TSQL = TSQL & Str(netGBP) & ","                         ' goodsvalue gbp
        TSQL = TSQL & Str(taxGBP) & ","                         ' taxamnt gbp
        TSQL = TSQL & "'" & Format(docdate, "dd/mm/yyyy") & "'," ' docdate
        TSQL = TSQL & "'" & Format(docdate, "dd/mm/yyyy") & "'," ' Tax_date
        
        TSQL = TSQL & Str(netCurncy) & ","                      ' orgdsval
        TSQL = TSQL & Str(taxCurncy) & ","                      ' ortaxamnt
        TSQL = TSQL & Str(qty) & ","                            ' quantity
        TSQL = TSQL & Str(Density) & ","                        ' umass (density)
        TSQL = TSQL & Str(qty * Density) & ","                  ' lmass (line weight)
        
        TSQL = TSQL & Str(netGBP) & ","                         ' STTSTCLVL statistical value
        TSQL = TSQL & Str(netCurncy) & ","                      ' ORGNTNGSTTSTCLVL in currency
        TSQL = TSQL & "'" & InvoiceNumber & "',"                ' Traders Invoice Number
        
        TSQL = TSQL & "'N/A',"                                  ' Region Code
        TSQL = TSQL & "'N/A',"                                  ' Port
        TSQL = TSQL & "'N/A',"                                  ' Procedure/Regime
        TSQL = TSQL & "'DDP',"                                  ' Incoterms
        TSQL = TSQL & Str(CURRNIDX) & ","                       ' CURRNIDX
        
        TSQL = TSQL & "'A')"
        
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub

Public Sub getPurchActIndx(gstrBranchLetters As String, ByVal WorkDate As String)

' this routine returns the Account Index for the P&L Purchases a/c
' and is different for each branch

Dim segment1 As String, segment2 As String, segment3 As String, segment4 As String, segment5 As String


'NOMINAL CHANGE READY TO TEST - SEJ (30/03/2020)
Dim TempBranchLetters As String
'debug.print DateDiff("d", "01/04/2020", Format(WorkDate, "DD/MM/YYYY"))
If DateDiff("d", "01/04/2020", Format(WorkDate, "DD/MM/YYYY")) >= 0 Then
    If gstrBranchLetters = "17" Then
    TempBranchLetters = "36"
    Else
        TempBranchLetters = gstrBranchLetters
    End If
End If


'SPLIT NOMINAL CODE HERE
qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='PURVALGL" & Trim(TempBranchLetters) & "'"
'qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='PURVALGL" & Trim(gstrBranchLetters) & "'"
Set rsSysKeys = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSysKeys.BOF And rsSysKeys.EOF Then
    MsgBox "Cannot find PURVALGL record in syskeys", vbOKOnly, "Setup Problem"
    Exit Sub
End If
segment1 = Mid(Trim(rsSysKeys!keyval), 1, 3)
segment2 = Mid(Trim(rsSysKeys!keyval), 5, 3)
'segment3 = Mid(Trim(rsSysKeys!keyval), 9, 2)
'segment4 = Mid(Trim(rsSysKeys!keyval), 12, 1)
'segment5 = Mid(Trim(rsSysKeys!keyval), 14, 2)
'13/11/23 segment3 changed to 3 digits, segment4 changed to 2 digits, so segments 3,4 & 5 need to change
segment3 = Mid(Trim(rsSysKeys!keyval), 9, 3)
segment4 = Mid(Trim(rsSysKeys!keyval), 13, 2)
segment5 = Mid(Trim(rsSysKeys!keyval), 16, 2)
'13/11/23 end

qsql = "SELECT actindx FROM GL_Account_Mstr WHERE " & _
       "actnumbr_1='" + segment1 + "' AND " & _
       "actnumbr_2='" + segment2 + "' AND " & _
       "actnumbr_3='" + segment3 + "' AND " & _
       "actnumbr_4='" + segment4 + "' AND " & _
       "actnumbr_5='" + segment5 + "'"
Set rsGLaccount = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsGLaccount.BOF And rsGLaccount.EOF Then
    MsgBox "Please have the account created in Dynamics and add to the distributions for all transactions in this batch", , "Cannot find account " & Trim(rsSysKeys!keyval) & " in Nominal Ledger"
    Exit Sub
End If
PurchActIndx = rsGLaccount!actindx
End Sub

Public Sub getRMKeysMaster(InvoiceNo As String)

' gets an RM key master record into recordset rsKeyMaster

OK = False

qsql = "SELECT * FROM RM_KEYS_MSTR WHERE DOCNUMBR = '" & InvoiceNo & "'"
Set rsKeyMaster = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsKeyMaster.EOF And rsKeyMaster.BOF Then Exit Sub

OK = True

End Sub
Public Sub getExchRate(CurncyID As String, exratetype As String, InvoiceDate As Date)

' gets the exchange rate for curncyid applicable on InvoiceDate
' from 2/10/2004 checks that date is not after expiry date of the rate chosen

Dim wrkExRateID As String
OK = False

' Find the exchange rate applicable on invoicedate
        
Select Case Trim(exratetype)
  Case gconstBUY
      wrkExRateID = Trim(CurncyID) & "-BUY"
  Case gconstSELL
      wrkExRateID = Trim(CurncyID) & "-SELL"
  Case gconstAVERAGE
      wrkExRateID = Trim(CurncyID) & "-AVG"
End Select
    
' make rsExchRate so latest exchange rate is presented first
TSQL = "SELECT * FROM MC00100 WHERE EXGTBLID = '" & wrkExRateID & " '"
TSQL = TSQL & " ORDER BY EXCHDATE DESC,TIME1 DESC"
Set rsExchRate = dbCM.OpenRecordset(TSQL, dbOpenSnapshot)
If rsExchRate.EOF Then
  'MsgBox wrkExRateID, , "Cant find any exchange rate records for "
  Screen.MousePointer = 1
  Exit Sub
End If

rsExchRate.MoveFirst
'MsgBox rsExchRate.RecordCount, , "Exchange rate records"
    
date_test:
If InvoiceDate >= rsExchRate!exchdate Then GoTo got_it
rsExchRate.MoveNext
If rsExchRate.EOF Then
  MsgBox InvoiceDate, , "Cant find any exchange rate records before "
  Exit Sub
End If
GoTo date_test

got_it:

' 28/10/04 new test to make sure that the invoice date is not after the expiry date of the
' last rate on file which would give a hard-to-find Multicurrency Error

If InvoiceDate <= rsExchRate!EXPNDATE Then GoTo all_ok
    
MsgBox InvoiceDate & " is after last expiry date " & rsExchRate!EXPNDATE, , "Cant save this document until a new exchange rate is created"
Exit Sub

all_ok:

OK = True

End Sub
Public Sub getPMMstrCNTRLNUM(InvoiceNo As String)

' gets a PM key master record into recordset rsKeyMaster
' use CNTRLTYP in SELECT to take advantage of an index - much quicker

OK = False

qsql = "SELECT * FROM PM_KEY_MSTR WHERE CNTRLTYP = 0 AND CNTRLNUM = '" & InvoiceNo & "'"
Set rsKeyMaster = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsKeyMaster.EOF And rsKeyMaster.BOF Then Exit Sub

OK = True

End Sub

Public Sub getPMMstrDOCNUMBR(docnumbr As String)

' gets a PM key master record into recordset rsKeyMaster

OK = False

qsql = "SELECT * FROM PM_KEY_MSTR WHERE DOCNUMBR = '" & docnumbr & "'"
Set rsKeyMaster = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsKeyMaster.EOF And rsKeyMaster.BOF Then Exit Sub

OK = True

End Sub

'
Public Sub getSalesActIndx(gstrBranchLetters As String, ByVal WorkDate As String)

' This routine returns the Gl record index for P&L sales account
' The index is different for each branch
    
Dim segment1 As String, segment2 As String, segment3 As String, segment4 As String, segment5 As String


'NOMINAL CHANGE READY TO TEST - SEJ (30/03/2020)
Dim TempBranchLetters As String
'debug.print DateDiff("d", "01/04/2020", Format(Now, "DD/MM/YYYY"))
If DateDiff("d", "01/04/2020", Format(Now, "DD/MM/YYYY")) >= 0 Then
    If gstrBranchLetters = "17" Then
    TempBranchLetters = "36"
    Else
        TempBranchLetters = gstrBranchLetters
    End If
End If


    ' get the account number from syskeys table
    qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='SALVALGL" & Trim(TempBranchLetters) & "'"
    'qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='SALVALGL" & Trim(gstrBranchLetters) & "'"
    Set rsSysKeys = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSysKeys.BOF And rsSysKeys.EOF Then
        MsgBox "Cannot find system key for Sales value GL Distribution - branch " + TempBranchLetters + ". Posting Aborted", vbOKOnly, "Posting problem"
        'MsgBox "Cannot find system key for Sales value GL Distribution - branch " + gstrBranchLetters + ". Posting Aborted", vbOKOnly, "Posting problem"
        Screen.MousePointer = 1
        Exit Sub
    End If
        
    ' break up the account number
    segment1 = Mid(Trim(rsSysKeys!keyval), 1, 3)
    segment2 = Mid(Trim(rsSysKeys!keyval), 5, 3)
    'segment3 = Mid(Trim(rsSysKeys!keyval), 9, 2)
    'segment4 = Mid(Trim(rsSysKeys!keyval), 12, 1)
    'segment5 = Mid(Trim(rsSysKeys!keyval), 14, 2)
    '13/11/23 segment3 changed to 3 digits, segment4 changed to 2 digits, so segments 3,4 & 5 need to change
    segment3 = Mid(Trim(rsSysKeys!keyval), 9, 3)
    segment4 = Mid(Trim(rsSysKeys!keyval), 13, 2)
    segment5 = Mid(Trim(rsSysKeys!keyval), 16, 2)
    '13/11/23 end
    
    ' now find the index for this account number
    qsql = "SELECT actindx FROM GL_Account_Mstr WHERE " & _
            "actnumbr_1='" + segment1 + "' AND " & _
            "actnumbr_2='" + segment2 + "' AND " & _
            "actnumbr_3='" + segment3 + "' AND " & _
            "actnumbr_4='" + segment4 + "' AND " & _
            "actnumbr_5='" + segment5 + "'"
    Set rsGLaccount = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsGLaccount.BOF And rsGLaccount.EOF Then
        MsgBox "Please have the account created in Dynamics and add to the distributions for all transactions in this batch", , "Cannot find account " & Trim(rsSysKeys!keyval) & " in Nominal Ledger"
        Screen.MousePointer = 1
        Exit Sub
    End If

    ' store the index
    SalesActIndx = rsGLaccount!actindx
    
    End Sub
Public Sub getCreditorActIndx(gstrBranchLetters As String, ByVal WorkDate As String)

Dim segment1 As String, segment2 As String, segment3 As String, segment4 As String, segment5 As String


'NOMINAL CHANGE READY TO TEST - SEJ (30/03/2020)
Dim TempBranchLetters As String
'debug.print DateDiff("d", "01/04/2020", Format(WorkDate, "DD/MM/YYYY"))
If DateDiff("d", "01/04/2020", Format(WorkDate, "DD/MM/YYYY")) >= 0 Then
    If gstrBranchLetters = "17" Then
    TempBranchLetters = "36"
    Else
        TempBranchLetters = gstrBranchLetters
    End If
End If


' Get index to Creditor Control account
' Prior to 22/4/2003 each office had its own key. Changed to fall in line with timber
' processing
qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='PURBALGL'"
'QSQL = "SELECT keyval FROM dbo_syskeys WHERE keytag='PURBALGL" + Trim(gstrBranchLetters) + "'"
Set rsSysKeys = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSysKeys.BOF And rsSysKeys.EOF Then
    MsgBox "Cannot find PURBALGL record in syskeys", vbOKOnly, "Setup Problem"
    Exit Sub
End If
segment1 = Mid(Trim(rsSysKeys!keyval), 1, 3)
segment2 = Mid(Trim(rsSysKeys!keyval), 5, 3)
'segment3 = Mid(Trim(rsSysKeys!keyval), 9, 2)
'segment4 = Mid(Trim(rsSysKeys!keyval), 12, 1)
'segment5 = Mid(Trim(rsSysKeys!keyval), 14, 2)
'13/11/23 segment3 changed to 3 digits, segment4 changed to 2 digits, so segments 3,4 & 5 need to change
segment3 = Mid(Trim(rsSysKeys!keyval), 9, 3)
segment4 = Mid(Trim(rsSysKeys!keyval), 13, 2)
segment5 = Mid(Trim(rsSysKeys!keyval), 16, 2)
'13/11/23 end

qsql = "SELECT actindx FROM GL_Account_Mstr WHERE " & _
       "actnumbr_1='" + segment1 + "' AND " & _
       "actnumbr_2='" + segment2 + "' AND " & _
       "actnumbr_3='" + segment3 + "' AND " & _
       "actnumbr_4='" + segment4 + "' AND " & _
       "actnumbr_5='" + segment5 + "'"
Set rsGLaccount = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsGLaccount.BOF And rsGLaccount.EOF Then
    MsgBox "Please create the account in Dynamics and add the Distribution to every transaction in this batch", vbOKOnly, "Posting problem - account " & Trim(rsSysKeys!keyval) & " doesnt exist in Nominal Ledger"
    Exit Sub
End If
CreditorActIndx = rsGLaccount!actindx
End Sub

Public Sub getCustAddress(custcode, adrscode)

' gets a customer record into recordset getCustAddr

OK = False

qsql = "SELECT * FROM RM00102 WHERE CUSTNMBR = '" & custcode & "'"
qsql = qsql & " AND ADRSCODE = '" & adrscode & "'"
Set rsCustAddr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCustAddr.EOF And rsCustAddr.BOF Then Exit Sub

OK = True

Exit Sub

End Sub
Public Sub get_custAddress(custcode, adrscode)

' gets a customer record into recordset rsCustAddr

OK = False

qsql = "SELECT * FROM RM00102 WHERE CUSTNMBR = '" & custcode & "'"
qsql = qsql & " AND ADRSCODE = '" & adrscode & "'"
Set rsCustAddr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCustAddr.EOF And rsCustAddr.BOF Then Exit Sub

With rsCustAddr
      gstrSite2 = Trim(!CNTCPRSN)
      gstrSite3 = Trim(!ADDRESS1)
      gstrSite4 = Trim(!ADDRESS2)
      gstrSite5 = Trim(!City)
      gstrSitePostCode = Trim(!Zip)
End With

OK = True

End Sub '
Public Sub getCustAddresses(custcode)

' gets all customer address codes for this customer
' only intended for filling combo boxes for user to choose

OK = False

qsql = "SELECT adrscode FROM RM00102 WHERE CUSTNMBR = '" & custcode & "'"
Set rsCustAddr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCustAddr.EOF And rsCustAddr.BOF Then Exit Sub

OK = True

Exit Sub

End Sub
Public Sub getCustomer(custcode)

' gets a customer record into recordset rsCustomer

OK = False

Set rsCustomer = New ADODB.Recordset
Set rsCustomer.ActiveConnection = TMBConnection
qsql = "SELECT * FROM RM00101"
qsql = qsql & " WHERE CUSTNMBR = '" & custcode & "'"
rsCustomer.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsCustomer.EOF And rsCustomer.BOF Then Exit Sub

'qsql = "SELECT * FROM RM00101 WHERE CUSTNMBR = '" & custcode & "'"
'Set rsCustomer = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'If rsCustomer.EOF And rsCustomer.BOF Then Exit Sub

OK = True

End Sub

Public Sub GetCustomerVATNumber(ByVal TempCustCode As String)

OK = False

qsql = "SELECT TXRGNNUM FROM RM00101"
qsql = qsql & " WHERE CUSTNMBR = '" & Trim(TempCustCode) & "'"
Set rsVATNumber = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsVATNumber.EOF And rsVATNumber.BOF Then Exit Sub

OK = True

End Sub

Public Function GetCustomersCurrencyID(ByVal TempCustomer As String)

Dim rsCustomerCurrency As Recordset

OK = False

qsql = "SELECT CURNCYID FROM RM00101"
qsql = qsql & " WHERE CUSTNMBR = '" & TempCustomer & "'"
qsql = qsql & " ORDER BY CUSTNMBR"
Set rsCustomerCurrency = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsCustomerCurrency.EOF And rsCustomerCurrency.BOF Then
GetCustomersCurrencyID = "GBP"
Else
    GetCustomersCurrencyID = UCase(Trim(llun(rsCustomerCurrency!CurncyID)))
End If

OK = True

End Function

Public Sub getCurrency(CurncyID As String)

' rsCurrency recordset was created in login

rsCurrency.FindFirst "CURNCYID = '" & CurncyID & "'"
If rsCurrency.NoMatch Then
 MsgBox CurncyID, , "Cant find currency"
 OK = False
 Exit Sub
End If
OK = True

End Sub
    Public Sub getDebtorActIndx(gstrBranchLetters As String, ByVal WorkDate As String)
    
    Dim segment1 As String, segment2 As String, segment3 As String, segment4 As String, segment5 As String
    
    
    'NOMINAL CHANGE READY TO TEST - SEJ (30/03/2020)
    Dim TempBranchLetters As String
    'debug.print DateDiff("d", "01/04/2020", Format(Now, "DD/MM/YYYY"))
    If DateDiff("d", "01/04/2020", Format(Now, "DD/MM/YYYY")) >= 0 Then
        If gstrBranchLetters = "17" Then
        TempBranchLetters = "36"
        Else
            TempBranchLetters = gstrBranchLetters
        End If
    End If
    
    
    ' Get the Debtors Control account record
    
    'SPLIT NOMINAL CODE HERE
    qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='SALBALGL" + TempBranchLetters + "'  "
    'qsql = "SELECT keyval FROM dbo_syskeys WHERE keytag='SALBALGL" + gstrBranchLetters + "'  "
    Set rsSysKeys = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSysKeys.BOF And rsSysKeys.EOF Then
        MsgBox "Cannot find system key for Balance value GL Distribution - branch " + TempBranchLetters + ". Posting Aborted", vbOKOnly, "Posting problem"
        'MsgBox "Cannot find system key for Balance value GL Distribution - branch " + gstrBranchLetters + ". Posting Aborted", vbOKOnly, "Posting problem"
        Screen.MousePointer = 1
        Exit Sub
    End If
    
    segment1 = Mid(Trim(rsSysKeys!keyval), 1, 3)
    segment2 = Mid(Trim(rsSysKeys!keyval), 5, 3)
    'segment3 = Mid(Trim(rsSysKeys!keyval), 9, 2)
    'segment4 = Mid(Trim(rsSysKeys!keyval), 12, 1)
    'segment5 = Mid(Trim(rsSysKeys!keyval), 14, 2)
    '13/11/23 segment3 changed to 3 digits, segment4 changed to 2 digits, so segments 3,4 & 5 need to change
    segment3 = Mid(Trim(rsSysKeys!keyval), 9, 3)
    segment4 = Mid(Trim(rsSysKeys!keyval), 13, 2)
    segment5 = Mid(Trim(rsSysKeys!keyval), 16, 2)
    '13/11/23 end
    
    qsql = "SELECT actindx FROM GL_Account_Mstr WHERE " & _
            "actnumbr_1='" + segment1 + "' AND " & _
            "actnumbr_2='" + segment2 + "' AND " & _
            "actnumbr_3='" + segment3 + "' AND " & _
            "actnumbr_4='" + segment4 + "' AND " & _
            "actnumbr_5='" + segment5 + "'"
    Set rsGLaccount = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    
    If rsGLaccount.BOF And rsGLaccount.EOF Then
        MsgBox "Please create the account in Dynamics and add the Distribution to every transaction in this batch", vbOKOnly, "Posting problem - account " & Trim(rsSysKeys!keyval) & " doesnt exist in Nominal Ledger"
        Screen.MousePointer = 1
        Exit Sub
    End If
        
    DebtorActIndx = rsGLaccount!actindx
    
    End Sub



Public Sub getTaxActIndx(TaxScheduleID As String)
    
' returns the internal index in global glngTaxActIndx and tax percentage in gcurTXDTLPCT
' for this schedule id (ie "UKOUTPUT17.5%" returns glngTaxActIndx =317 & gcurTXDTLPCT= 17.5)

' this is strictly wrong logic for Dynamics because a schedule (TX00102)
' could have lots of detail records in TX00201 and we only select one

' from 3/11/2004 gets the tax codes from arrays to save database accesses

Dim i As Integer
For i = 1 To UBound(garrTaxCodes)
  If Trim(TaxScheduleID) = Trim(garrTaxCodes(i)) Then
    glngTaxActIndx = garrTaxActIndx(i)
    gcurTXDTLPCT = garrTaxRates(i)
    OK = True
    Exit Sub
  End If
Next i

MsgBox "Cant find tax code " & TaxScheduleID, , "Problem in getTaxActIndx"
Screen.MousePointer = 1

End Sub
Public Function NextSequenceNumber() As Long
glngSequenceNumber = glngSequenceNumber + 16384
NextSequenceNumber = glngSequenceNumber
End Function

Public Sub setIntrastat(TaxRegNo As String, Supplier As String)

' sets gintEctrx to 1 if supplied into UK from an EC supplier and Intrastat required

' gintectrx is used directly by the createIntrastat routine

' taxregno must already be set to the supplier EC code ie PL5961269415
' which is taken from field TXRGNNUM in the supplier PM0200 record

Dim lstrCountryCode As String * 2

Supplier = Left(Supplier, 10)

gintECTRX = 0

' No Intrastat required for suppliers from GB

lstrCountryCode = Left(TaxRegNo, 2)
If lstrCountryCode = "GB" Then GoTo noIntrastat
If Trim(lstrCountryCode) = gconstEmptyString Then GoTo noIntrastat

' Function triangluation excludes suppliers for goods not coming into UK

    If Triangulation(Supplier) Then GoTo noIntrastat
 
          
Intrastat:

                      
' is the supply from an EC country ?
' use temp recordset as we only need to set gintectrx
                       
    qsql = "SELECT ecflag FROM VATCountryCode WHERE ccode='" & lstrCountryCode & "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsTemp.BOF And rsTemp.EOF Then GoTo noIntrastat

    If rsTemp!ecflag = 1 Then
        ' set flag for EC
        gintECTRX = 1
    Else
        ' non ECC
    End If

    Exit Sub

noIntrastat:
    End Sub

    


Public Function SPInvoiceIsUnique(InvoiceNumber As String) As Boolean

' false indicates failure

SPInvoiceIsUnique = False

Call getRMKeysMaster(InvoiceNumber)
If OK Then
    MsgBox "Invoice " & InvoiceNumber & " already exists", , "Program problem"
    Exit Function ' document already exists
End If

' document not found so OK to proceed

SPInvoiceIsUnique = True
End Function '
Public Sub updateBatchHeader(BatchSource As String, BatchNumber As String, PostedCount As Integer, GrossValue As Currency)

' updates a batch header with number of documents and gross value

TSQL = "UPDATE BATCH_HEADERS SET "
TSQL = TSQL & " NUMOFTRX = " & PostedCount & ","
TSQL = TSQL & " CNTRLTRX = " & PostedCount & ","
TSQL = TSQL & " BCHTOTAL = " & GrossValue & ","
TSQL = TSQL & " CNTRLTOT = " & GrossValue
TSQL = TSQL & " WHERE BCHSOURC ='" & BatchSource & "'"
TSQL = TSQL & " AND BACHNUMB ='" & BatchNumber & "'"

dbCM.Execute TSQL, dbSeeChanges

End Sub
Public Sub updateIntrastat(series As Integer, doctype As Integer, docnumbr As String, CUSTNMBR As String, qty As Currency, Density As Currency)

' updates an Intrastat record with qty, density and line weight

TSQL = "UPDATE vat_intra_work SET "
TSQL = TSQL & " QUANTITY = " & qty & ","
TSQL = TSQL & " NUMASS = " & Density & ","
TSQL = TSQL & " LMASS = " & (qty * Density)
TSQL = TSQL & " WHERE SERIES =" & series
TSQL = TSQL & " AND DOCTYPE =" & doctype
TSQL = TSQL & " AND DOCNUMBR ='" & docnumbr & "'"
TSQL = TSQL & " AND CUSTNMBR ='" & CUSTNMBR & "'"

dbCM.Execute TSQL, dbSeeChanges

End Sub

Public Function VATCodeIsValid(VATCode As String, series As String) As Boolean

' checks that the VAT code exists and is valid for the series

VATCodeIsValid = False

Dim xx As Integer
For xx = 1 To UBound(garrTaxCodes)
  If Trim(VATCode) = Trim(garrTaxCodes(xx)) Then
    glngTaxActIndx = garrTaxActIndx(xx)
    Select Case Trim(series)
      Case "PM"
        If garrTXDTLTYP(xx) = 2 Then VATCodeIsValid = True
      Case "RM"
        If garrTXDTLTYP(xx) = 1 Then VATCodeIsValid = True
    End Select
    Exit Function
  End If
Next xx

func_term:
        
End Function

Public Function getCustomerFromOrder(ByVal TempOrder As String) As String

Dim rsCustomerFromOrder As Recordset

getCustomerFromOrder = ""

qsql = "SELECT customer FROM dbo_sop_header"
qsql = qsql & " WHERE orderno = '" & TempOrder & "'"
Set rsCustomerFromOrder = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsCustomerFromOrder.EOF And rsCustomerFromOrder.BOF Then
getCustomerFromOrder = ""
Else
    getCustomerFromOrder = Trim(llun(rsCustomerFromOrder!customer))
End If

End Function

Public Sub createRMMultiCurrency(rmdtypal As Integer, docnumbr As String, docdate As Date, CUSTNMBR As String, _
                    CurncyID As String, trxsorce As String, CURRNIDX As Integer, rateType As String, RateID As String, _
                    xchgrate As String, exchdate As Date, exchtime As Date, gross As Currency, _
                    netDiscounted As Currency, netNotDiscounted As Currency, tax As Currency, _
                    discountAvailable As Currency, discountTaken As Currency)
                    

' Create a multi-currency record for Sales in MC020102
' All values are in currency, no GBP in the house

TSQL = "INSERT INTO MC020102 ("
TSQL = TSQL & "DCSTATUS,RMDTYPAL,DOCNUMBR,DOCDATE,CUSTNMBR,"
TSQL = TSQL & "CURNCYID,TRXSORCE,CURRNIDX,RATETPID,EXGTBLID,"
TSQL = TSQL & "XCHGRATE,EXCHDATE,TIME1,RTCLCMTD,ORCTRXAM,"
TSQL = TSQL & "ORSLSAMT,ORCSTAMT,ORFRTAMT,ORMISCAMT,ORTAXAMT,"
TSQL = TSQL & "ORCASAMT,ORCHKAMT,ORCCDAMT,ORAPPAMT,ORDISTKN,"
TSQL = TSQL & "ORDAVAMT,ORDATKN,ORDISRTD,ORDDLRAT,ORTDISAM,"
TSQL = TSQL & "ORORGTRX,ORWROFAM,ORCOMAMT,ORBKTSLS,ORBKTFRT,"
TSQL = TSQL & "ORBKTMSC,UNGANLOS,DENXRATE,MCTRXSTT) VALUES ("

TSQL = TSQL & "1,"                                          ' DCSTATUS 2=open
TSQL = TSQL & rmdtypal & ","                                ' RMDTYPAL
        '   1 = invoice
        '   7 = credit note
TSQL = TSQL & "'" & docnumbr & "',"                         ' docnumbr
TSQL = TSQL & "'" & Format(docdate, "dd/mm/yyyy") & "',"    ' docdate
TSQL = TSQL & "'" & CUSTNMBR & "',"                         ' custnmbr

TSQL = TSQL & "'" & CurncyID & "',"                         ' curncyid  EUR,USD etc
TSQL = TSQL & "'" & trxsorce & "',"                         ' trxsorce
TSQL = TSQL & CURRNIDX & ","                                ' currnidx Currency index
TSQL = TSQL & "'" & rateType & "',"                         ' RATETPID
TSQL = TSQL & "'" & RateID & "',"                           ' EXGTBLID

TSQL = TSQL & Str(xchgrate) & ","                           ' XCHGRATE changed from string
TSQL = TSQL & "'" & Format(exchdate, "dd/mm/yyyy") & "',"   ' EXCHDATE
TSQL = TSQL & "'" & Format(exchtime, "dd/mm/yyyy hh:mm:ss") & "',"  ' TIME1
TSQL = TSQL & "1,"                                          ' divide rates
TSQL = TSQL & Str(gross) & ","                              ' orctrxam changed from string
' ppp
TSQL = TSQL & Str(netDiscounted) & ","               ' orslsamnt net subject to discount
TSQL = TSQL & "0,"                                        ' orcstamt
TSQL = TSQL & Str(netNotDiscounted) & ","            ' orfrtamnt non discount amount
TSQL = TSQL & "0,"                                        ' ormiscamt
TSQL = TSQL & Str(tax) & ","                          ' ortaxamt

TSQL = TSQL & "0,"                                        ' orcasamt
TSQL = TSQL & "0,"                                        ' orchkamt
TSQL = TSQL & "0,"                                        ' orccdamt
TSQL = TSQL & "0,"                                        ' orappamt
TSQL = TSQL & "0,"                                        ' ordistkn

TSQL = TSQL & Str(discountAvailable) & ","           ' ordavamt invoice
TSQL = TSQL & "0,"                                        ' ordatkn
TSQL = TSQL & Str(-discountTaken) & ","                ' ordisrtd credit note
TSQL = TSQL & "0,"                                        ' orddlrat
TSQL = TSQL & "0,"

TSQL = TSQL & Str(gross - discountTaken) & ","        ' ororgtrx
TSQL = TSQL & "0,"                                        ' orwrofam
TSQL = TSQL & "0,"                                        ' orcomamt
TSQL = TSQL & "0,"                                        ' orbktsls
TSQL = TSQL & "0,"                                        ' orbktfrt

TSQL = TSQL & "0,"                                        ' orbktmsc
TSQL = TSQL & "0,"                                        ' unganlos
TSQL = TSQL & "0,"                                         ' denxrate
TSQL = TSQL & "0)"                                          ' mctrxstt

dbCM.Execute TSQL, dbSeeChanges + dbSQLPassThrough

End Sub

Public Sub getlngDebtorGLIndex()
   
Dim gstrGLNominalCode As String
Dim gstrGLAnalysisCode  As String
Dim gstrGLBranchCode  As String
Dim gstrGLDivisionCode  As String
Dim gstrGLLastCode  As String
   
' branchcode isnt required

' called once only in login.command1_click

' Returns the GL record index for the Debtor Control Account in
' global variable glngDebtorGLIndex

' from 23/6/06 there are 3 DEbtor Control Accounts - GBP, EUR and USD
' and glngDebtorGLIndex is set in SPInvPOst and SPCrPost

' from 1/10/06 there is another Debtor control account for TMR
' from 6/11/06 reverts to standard

' 4/1/07 spceial test for old TMT company. These control accounts are missing but are
' irrelevant because no new postings allowed.


'13/11/23
'change GL code
'    gstrGLNominalCode = "530"
'    gstrGLAnalysisCode = "000"
'    gstrGLBranchCode = "01"
'    gstrGLDivisionCode = "0"
'    gstrGLLastCode = "53"
    
'new code - 610-001-000-00-80
    gstrGLNominalCode = "610"
    gstrGLAnalysisCode = "001"
    gstrGLBranchCode = "000"
    gstrGLDivisionCode = "00"
    gstrGLLastCode = "80"
'13/11/23 - end

' first set regular debotors control a/c in glngGBPDebtorGLIndex
    
    qsql = "SELECT actindx FROM GL_Account_Mstr WHERE " & _
            "actnumbr_1='" + gstrGLNominalCode + "' AND " & _
            "actnumbr_2='" + gstrGLAnalysisCode + "' AND " & _
            "actnumbr_3='" + gstrGLBranchCode + "' AND " & _
            "actnumbr_4='" + gstrGLDivisionCode + "' AND " & _
            "actnumbr_5='" + gstrGLLastCode + "'"
    Set rsGLaccount = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    
    If rsGLaccount.BOF And rsGLaccount.EOF Then
        MsgBox "Please create the account in Dynamics and add the Distribution to every transaction in this batch", vbOKOnly, "Posting problem - Debtors Control Account 530-000-01-0-53 doesnt exist in Nominal Ledger"
        Screen.MousePointer = 1
        
        Exit Sub
    End If
        
    glngGBPDebtorGLIndex = rsGLaccount!actindx
    
' now set EUR debotors control a/c in glngEURDebtorGLIndex

    gstrGLAnalysisCode = "001"
       
    qsql = "SELECT actindx FROM GL_Account_Mstr WHERE " & _
            "actnumbr_1='" + gstrGLNominalCode + "' AND " & _
            "actnumbr_2='" + gstrGLAnalysisCode + "' AND " & _
            "actnumbr_3='" + gstrGLBranchCode + "' AND " & _
            "actnumbr_4='" + gstrGLDivisionCode + "' AND " & _
            "actnumbr_5='" + gstrGLLastCode + "'"
    Set rsGLaccount = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    
    If rsGLaccount.BOF And rsGLaccount.EOF Then
        MsgBox "Please create the account in Dynamics and add the Distribution to every transaction in this batch", vbOKOnly, "Posting problem - Debtors Control Account " & gstrGLAnalysisCode & " doesnt exist in Nominal Ledger"
        Screen.MousePointer = 1
        
        Exit Sub
    End If
        
    glngEURDebtorGLIndex = rsGLaccount!actindx
        
' now set USD debotors control a/c in glngUSDDebtorGLIndex
    
'    gstrGLAnalysisCode = "002"
'
'    qsql = "SELECT actindx FROM GL_Account_Mstr WHERE " & _
'            "actnumbr_1='" + gstrGLNominalCode + "' AND " & _
'            "actnumbr_2='" + gstrGLAnalysisCode + "' AND " & _
'            "actnumbr_3='" + gstrGLBranchCode + "' AND " & _
'            "actnumbr_4='" + gstrGLDivisionCode + "' AND " & _
'            "actnumbr_5='" + gstrGLLastCode + "'"
'    Set rsGLaccount = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'
'    If rsGLaccount.BOF And rsGLaccount.EOF Then
'        MsgBox "Please create the account in Dynamics and add the Distribution to every transaction in this batch", vbOKOnly, "Posting problem - Debtors Control Account " & Trim(rsSysKeys!keyval) & " doesnt exist in Nominal Ledger"
'        Screen.MousePointer = 1
'
'        Exit Sub
'    End If
'
'    glngUSDDebtorGLIndex = rsGLaccount!actindx

    
End Sub

Public Function SupplierConvert(vendorID As String) As String

' allows a supplier code to be redirected to another supplier
' used only when creating Dynamics records
' trnlogbp, pihead etc all use original supplier code

' need to be selective when adding new suppliers in here because
' all the checks and VAT codes etc were performed against the original supplier code
' and this change is only applied at the last minute.

' this routine is also called for customers too when creating an intrastat record

Dim strNewVendorid As String * 10
Select Case Left(vendorID, 10)
    Case "CUPAMA0003"
        SupplierConvert = "CUPAMA0001"
    Case Else
        ' all other suppliers
        SupplierConvert = Left(vendorID, 10)
End Select

End Function

Public Function Triangulation(Supplier) As Boolean

' this routine is used to eliminate suppliers that definitely dont supply into the UK

' It returns false if an Intrastat is definitely not required

' If true is returned a further test must be done on the suppliers VAT code to
' find if it is an EEC code or non EEC like China
 
' Must test specifically for UK supplier before this routine is called

' this list is also used by Packaging Waste routines to exclude suppliers
' where the goods never enter the UK

' The following rules are correct for new suppliers but due to existing suppliers the
' new ones have to be identified individually in the Select table below

' Supplier codes ending in 3 and 4 = triangulation
' No VAT required, customer address record should hold VAT code = EECZERO
' No UK Intrastat required for triangulation supplies from a foreign country to another foreign
' country not GBP. ie DE to IE
' 3 = We pay supplier in EUR
' 4 = We pay supplier in GBP

'*********************************************************************************

' next test is found in function ForeignVAT

'*********************************************************************************

' Supplier codes ending in 5 and 6 = supply within same country
' We must be registered for VAT in the country and VAT must be applied to our sales invoice
' Customers VAT code from sales address record is overwritten with VAT code held on supplier record
' No UK Intrastat required for goods supplied to an address in the same foreign country
' IE to IE
' 5 = We pay supplier in EUR
' 6 = We pay supplier in GBP

' Supplier codes ending in 7 and 8 for goods sent from Ireland to Israel

' Remember to amend SupplierConvert where the vendorid written to Dynamics is converted to say
' EUROBL0002 so supplier only receives 1 cheque or BACS

Triangulation = True

' list confirmed with RXG 17/2/2010

Select Case Left(Supplier, 10)
    Case "CUPAMA0003"
    Case Else
        Triangulation = False
End Select

End Function

Public Function InvoiceHasHold(SupplierInvoiceNo As String, suppliercode As String, ByRef hold As Boolean) As Boolean
    Dim SQL As String
    Dim rsTemp As Recordset
    
    InvoiceHasHold = False
    
    SQL = "SELECT * FROM PM20000 WHERE VCHRNMBR LIKE '" & Trim(SupplierInvoiceNo) & "%' AND VENDORID = '" & Right(suppliercode, 10) & "' ORDER BY POSTEDDT DESC"
    Set rsTemp = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
    
    If rsTemp.BOF And rsTemp.EOF Then
        Exit Function
    End If
    
    InvoiceHasHold = True
    hold = rsTemp!hold
End Function

'This sub puts an invoice that has been posted into GP on hold.
Public Sub HoldInvoice(AdviceNote As String, Orderno As String, suppliercode As String, SupplierInvoiceNo As String)
    Dim SQL As String
    Dim rsPiheadTemp As Recordset
    Dim rsTrnlogTemp As Recordset
    Dim rsDistWorkTemp As Recordset
    Dim Held As Boolean
    
    'Find BP invoice details from trnlogbp
    SQL = "SELECT * FROM dbo_trnlogbp WHERE (SupplierInvoiceNo like '" & SupplierInvoiceNo & "%' OR AdviceNote LIKE '" & AdviceNote & "%') AND OrderNo = '" & Orderno & "' AND SupplierCodeAmended = '" & Right(suppliercode, 10) & "'"
    Set rsTrnlogTemp = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
    
    If rsTrnlogTemp.BOF And rsTrnlogTemp.EOF Then
        MsgBox "BP Invoice not found in data warehouse. Hold will have to be applied manually.", vbOKOnly, "Error applying hold."
        Exit Sub
    End If
    
    rsTrnlogTemp.MoveFirst
    
    If InvoiceHasHold(Trim(rsTrnlogTemp!SupplierInvoiceNo), Trim(rsTrnlogTemp!SupplierCodeAmended), Held) Then
        'If the invoice is already held, do nothing, otherwise update the record back to hold.
        If Not Held Then
            SQL = "UPDATE PM20000 SET HOLD = 1, MODIFDT = '" & Format(Now(), "yyyy-mm-dd") & "', MDFUSRID = '" & Trim(DBUser) & "' WHERE VCHRNMBR = '" & Trim(rsTrnlogTemp!SupplierInvoiceNo) & "' AND VENDORID = '" & Trim(rsTrnlogTemp!SupplierCodeAmended) & "'"
            dbCM.Execute SQL, dbSeeChanges
        End If
    Else
        MsgBox ("Invoice has not been master posted. You will need to manually hold the invoice once it has been master posted")
        'Get the pihead record to match total transaction values.
        'SQL = "SELECT * FROM dbo_pihead WHERE IntInvNo = '" & rsTrnlogTemp!IntInvNo & "'"
        'Set rsPiheadTemp = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
        
        'If rsPiheadTemp.BOF And rsPiheadTemp.EOF Then
        '    MsgBox "BP Invoice header not found in data warehouse. Hold will have to be applied manually.", vbOKOnly, "Error applying hold."
        '    Exit Sub
        'End If
       '
       ' rsPiheadTemp.MoveFirst
       '
       ' 'Get the Distribution Work record for GP Transaction details
       ' SQL = "SELECT * from pm_distribution_work_open WHERE VCHRNMBR = '" & rsTrnlogTemp!SupplierInvoiceNo & "'"
       ' Set rsDistWorkTemp = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
       '
       ' If rsDistWorkTemp.BOF And rsDistWorkTemp.EOF Then
       '     MsgBox "Distribution record not found in GP. Hold will have to be applied manually.", vbOKOnly, "Error applying hold."
       '     Exit Sub
       ' End If
       '
       ' rsDistWorkTemp.MoveFirst
       '
       ' 'Insert hold into PM20000 using trnlogbp details.
       ' SQL = "INSERT INTO PM20000 ("
       ' SQL = SQL & "VCHRNMBR, VENDORID, DOCTYPE, DOCDATE, DOCNUMBR, DOCAMNT, CURTRXAM, BACHNUMB, TRXSORCE, BCHSOURC, "
       ' SQL = SQL & "DUEDATE, PORDNMBR, TRXDSCRN, HOLD, POSTEDDT, PTDUSRID, MODIFDT, MDFUSRID, CARDNAME, PRCHAMNT, TAXAMNT,"
       ' SQL = SQL & "CURNCYID, TAXSCHID, PCHSCHID, FRTSCHID, MSCSCHID, PSTGDATE, Tax_Date) VALUES ("
       '
       ' SQL = SQL & "'" & rsTrnlogTemp!SupplierInvoiceNo & "',"
       ' SQL = SQL & "'" & rsTrnlogTemp!SupplierCodeAmended & "',"
       ' SQL = SQL & "'" & rsTrnlogTemp!TrxType & "',"
       ' SQL = SQL & "'" & Format(rsTrnlogTemp!SupplierInvoiceDate, "yyyy-mm-dd") & "',"
       ' SQL = SQL & "'" & rsTrnlogTemp!DynDocNo & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!GrossValue & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!GrossValue & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!bpbatchno & "',"
       ' SQL = SQL & "'" & rsDistWorkTemp!trxsorce & "',"
       ' SQL = SQL & "'PM_Trxent',"
       '
       ' SQL = SQL & "'" & Format(rsPiheadTemp!InvoiceDueDate, "yyyy-mm-dd") & "',"
       ' SQL = SQL & "'NOT AVAILABLE',"
       ' SQL = SQL & "'" & rsTrnlogTemp!Comments & "',"
       ' SQL = SQL & "1,"
       ' SQL = SQL & "'" & Format(rsTrnlogTemp!CreatdDt, "yyyy-mm-dd") & "',"
       ' SQL = SQL & "'" & rsTrnlogTemp!CreatdBy & "',"
       ' SQL = SQL & "'" & Format(rsTrnlogTemp!ModifDt, "yyyy-mm-dd") & "',"
       ' SQL = SQL & "'" & rsTrnlogTemp!ModifBy & "',"
       ' SQL = SQL & "'" & rsTrnlogTemp!Orderno & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!netValue & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!TaxValue & "',"
       '
       ' SQL = SQL & "'" & rsPiheadTemp!BPCurncyID & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!TXDTLID & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!TXDTLID & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!TXDTLID & "',"
       ' SQL = SQL & "'" & rsPiheadTemp!TXDTLID & "',"
       ' SQL = SQL & "'" & Format(rsTrnlogTemp!SupplierInvoiceDate, "yyyy-mm-dd") & "',"
       ' SQL = SQL & "'" & Format(rsTrnlogTemp!SupplierInvoiceDate, "yyyy-mm-dd") & "')"
       '
        'dbCM.Execute SQL, dbSeeChanges + dbSQLPassThrough
    End If
End Sub
