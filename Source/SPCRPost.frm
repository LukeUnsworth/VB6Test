VERSION 5.00
Begin VB.Form SPCRPost 
   Caption         =   "Post SP Credit Notes"
   ClientHeight    =   1215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3045
   Icon            =   "SPCRPost.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1215
   ScaleWidth      =   3045
   Begin VB.TextBox txtWork 
      Enabled         =   0   'False
      Height          =   315
      Left            =   120
      TabIndex        =   2
      Top             =   780
      Width           =   2805
   End
   Begin VB.CommandButton btnPost 
      Caption         =   "&Post"
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1335
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   1575
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label lbln 
      Caption         =   "Current Activity:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   555
      Width           =   2055
   End
End
Attribute VB_Name = "SPCRPost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btncancel_Click()
Unload SPCRPost
End Sub

Private Sub btnPost_Click()

Dim curCreditNoteTotal As Currency
Dim PYMTRMID As String
Dim lstrSHIPMTHD As String
Dim curTheoBPIncludingAgents As Currency
Dim wrkXCHGRATE As Currency

Dim inv_cnt As Integer
Dim newqty As Currency ' used for Call-Off Lines
Dim newval As Currency

'Check if anyone is posting SP Credits
BeginCheck:

Call getProcessLock("SPCRPOST")
If Not OK Then
    TSQL = "INSERT INTO dbo_process_locks (process,busy) VALUES 'SPCRPOST',0"
    GoTo BeginCheck
End If
If rsProcessLocks!busy = -1 Then
    MsgBox "User '" + Trim(rsProcessLocks!lockedby) + "' is posting SP credits, please try later", vbOKOnly, "Posting Locked"
    Set rsProcessLocks = Nothing
    Exit Sub
Else
    rsProcessLocks.Edit
    rsProcessLocks!busy = -1
    rsProcessLocks!lockedby = Trim(DBUser)
    rsProcessLocks.Update
End If
Set rsProcessLocks = Nothing


btnPost.Enabled = False
txtWork = "Preparing for posting"
SPCRPost.Refresh

' get SP Credit Note Headers into rsSCHeadTmp

qsql = "SELECT * FROM dbo_SPCRHeadtmp WHERE branch='" + gstrBranchNumber + "' ORDER BY tminvoiceno"
Set rsSCHeadTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSCHeadTmp.BOF And rsSCHeadTmp.EOF Then
    MsgBox "No credit notes to post", vbOKOnly, "Nothing to do"
    Exit Sub
End If

'Get and increment next batch number
Call getSysNos("SPBN" & gstrBranchNumber)
Call incrementSysNos("SPBN" & gstrBranchNumber)
gstrBatchNumber = "SPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))

' Update all headers in dbo_SPCRHeadTmp with batch no
TSQL = "UPDATE dbo_SPCRheadTmp SET spbatchno ='" & gstrBatchNumber & "' WHERE branch='" + gstrBranchNumber + "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough




' create the Dynamics Batch Header record here to conform wih Dynamics best practice
' update it with document count and batch totals at the end when counts are available

Call createBatchHeader(Now, gconstRMSource, gstrBatchNumber, gconstRMSeries, "LCA", 0, 0)

rsSCHeadTmp.MoveLast
rsSCHeadTmp.MoveFirst
gcurBatchTotal = 0
inv_cnt = 0

With rsSCHeadTmp

Do While Not rsSCHeadTmp.EOF

    ' initialise another Credit note

    inv_cnt = inv_cnt + 1
    curCreditNoteTotal = 0
    gstrDocumentDescriptionText = gconstEmptyString
    gstrDocnumbr = gconstEmptyString
    gstrAdviceNote = Trim(!AdviceNote)
           
    ' get distinct deal nos for this credit note into rstemp to make up a string
        
    qsql = "SELECT DISTINCT orderno FROM dbo_spcrdettmp WHERE tminvoiceno='" & !TMInvoiceNo & "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        
    If rsTemp.EOF And rsTemp.BOF Then
        MsgBox "Cant find any SpCRdettmp records for credit " & !TMInvoiceNo & "'. Credit Note Ignored", vbOKOnly, "Stage 4a"
        GoTo remove_creditNote
    Else
        rsTemp.MoveLast
        rsTemp.MoveFirst
    End If
        
    ' concatenate the order numbers into gstrDocnumbr
        
    gstrDocnumbr = ""
    Do While Not rsTemp.EOF
        If Len(Trim(gstrDocnumbr)) = 0 Then
            gstrDocnumbr = Trim(rsTemp!Orderno)
        Else
            gstrDocnumbr = Trim(gstrDocnumbr) & "," & Trim(rsTemp!Orderno)
        End If
        
        
        rsTemp.MoveNext
    Loop
     
    ' make space and right justify the advice note in the list of orders
    gstrDocnumbr = Trim(gstrDocnumbr) & "/" & Trim(gstrAdviceNote)
    
    ' get distinct invoice nos for this credit note into rstemp to make up a string
        
    qsql = "SELECT DISTINCT applyto FROM dbo_spcrdettmp WHERE tminvoiceno='" & !TMInvoiceNo & "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        
    If rsTemp.EOF And rsTemp.BOF Then
        MsgBox "Can't find any SpCRdettmp records for invoice '" & !TMInvoiceNo & "'. Credit Note Ignored", vbOKOnly, "Stage 4b"
        GoTo remove_creditNote
    Else
        rsTemp.MoveLast
        rsTemp.MoveFirst
    End If
        
    ' concatenate the order numbers into gstrDocumentDescriptionText
        
    gstrDocumentDescriptionText = ""
    Do While Not rsTemp.EOF
        If Len(Trim(gstrDocumentDescriptionText)) = 0 Then
            gstrDocumentDescriptionText = Trim(rsTemp!ApplyTo)
        Else
            ' 4/1/05 applto changed to applyto in next statement
            gstrDocumentDescriptionText = Trim(gstrDocumentDescriptionText) & "," & Trim(rsTemp!ApplyTo)
        End If
        rsTemp.MoveNext
    Loop
    
    
    ' temporarily set ectrx flag to no Intrastat on sales
    ' Will probably need to read customer record and/or delivery address and set it properly
    gintECTRX = 0
    
    ' PYMTRMID isnt required for a credit note
    PYMTRMID = ""
       
    ' curncyid (GBP) isnt currently stored in the header record but will be when full
    ' multicurency is implemented, like timber
    
    ' get all the detail lines for this credit note now so we can get the currency from
    ' the first detail line
    
    qsql = "SELECT * FROM dbo_SPCRDettmp WHERE tminvoiceno='" & Trim(rsSCHeadTmp!TMInvoiceNo) & "' ORDER BY tminvoiceno,applyto,seqno "
    Set rsSCDetTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If (rsSCDetTmp.BOF And rsSCDetTmp.EOF) Then
        MsgBox " ", , "No detail lines for "
        GoTo remove_creditNote
    Else
        rsSCDetTmp.MoveLast
        rsSCDetTmp.MoveFirst
    End If
        
'    gstrCURNCYID = rsSCDetTmp!spcurrency
'    Call getCurrency(gstrCURNCYID)
    
    ' likewise store Shipmthd from the first detail line
    lstrSHIPMTHD = rsSCDetTmp!shipmthd
 
    ' get the currency record for this header to get CURRNIDX which is used
    ' by all distribution records below, even if gbp
    gstrCURNCYID = rsSCHeadTmp!spCurncyID
    Call getCurrency(gstrCURNCYID)

    ' the currency conversion rate has already been found and is in spcrheadtmp to keep
    ' the formats of spcrhead and spcrheadtmp identical
    ' convert currency values from SPCRHeadTmp to GBP using format to round to 2 decimals
    
    If Trim(gstrCURNCYID) = gconstGBP Then
      wrkXCHGRATE = 1
    Else
      wrkXCHGRATE = CCur(Format(rsSCHeadTmp!SpExchRate, "0.00"))
    End If
    
    gcurNetCurncy = CCur(Format(rsSCHeadTmp!netValue, "0.00"))
    gcurTaxCurncy = CCur(Format(rsSCHeadTmp!TaxValue, "0.00"))
    gcurGrossCurncy = CCur(Format(rsSCHeadTmp!GrossValue, "0.00"))
    gcurDiscCurncy = CCur(Format(rsSCHeadTmp!crdiscval, "0.00"))
    
    ' last ditch check that the invoice currency adds up
    If gcurGrossCurncy <> gcurNetCurncy + gcurTaxCurncy Then
        MsgBox "Credit Note Curncy doesnt add up", , "Posting aborted on " & rsSCHeadTmp!crdocno
        Screen.MousePointer = 1
        Exit Sub
    End If
    
    ' Now convert currency to GBP
    
    ' For a credit note we don't distinguish between the amount subject to discount and not
    ' subject to discount as we do for an invoice
    ' We show it all as discountable and just give a sum of discount
    gcurnetgbp = Format(gcurNetCurncy / wrkXCHGRATE, "0.00")
    gcurtaxgbp = Format(gcurTaxCurncy / wrkXCHGRATE, "0.00")
    ' add again to get totals to eliminate rounding errors
    gcurgrossgbp = Format(gcurGrossCurncy / wrkXCHGRATE, "0.00") 'GBPTrueTotal(gcurNetCurncy, gcurTaxCurncy, CCur(wrkXCHGRATE))
    ' convert the discount available to GBP and round to 2dp
    gcurDiscGBP = Format(gcurDiscCurncy / wrkXCHGRATE, "0.00")
    
    ' last ditch check that the invoice GBP adds up
    If gcurgrossgbp <> gcurnetgbp + gcurtaxgbp Then
        MsgBox "Credit Note GBP doesnt add up", , "Posting aborted on " & rsSCHeadTmp!crdocno
        Screen.MousePointer = 1
        Exit Sub
    End If
    
    gdtmTaxDate = !TMInvoiceDate
    gdtmDueDate = gdtmTaxDate
    
    'SPLIT NOMINAL CODE HERE ###############################################
    Dim wrkSalesTerritory As String
    Select Case gstrBranchNumber
        Case "37", "42", "44", "47"
            wrkSalesTerritory = GetSalespersonTerr(Trim(rsSCDetTmp!Salesperson1))
            
            If wrkSalesTerritory = "" Then
            MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: SPCRPost.btnPost_Click" & Chr(10) & "Order: " & Trim(rsTemp!Orderno) & Chr(10) & "Salesperson: " & Trim(rsSCDetTmp!Salesperson1) & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
            wrkSalesTerritory = Trim(rsSCHeadTmp!branch)
            End If
            
        Case Else
            wrkSalesTerritory = Trim(rsSCHeadTmp!branch)
    End Select
    Call getSalesActIndx(wrkSalesTerritory, gdtmTaxDate)   ' sets SalesActIndx
    Call getDebtorActIndx(wrkSalesTerritory, gdtmTaxDate)  ' sets DebtorActIndx
    '#######################################################################
    
    'Call getSalesActIndx(rsSCHeadTmp!branch)   ' sets SalesActIndx
    'Call getDebtorActIndx(rsSCHeadTmp!branch)  ' sets DebtorActIndx
    Call getTaxActIndx(rsSCHeadTmp!TXDTLID)    ' sets glngTaxActIndx
    
    ' set the Debtors Control Account according to currency code
    
    Select Case Trim(gstrCURNCYID)
    Case "GBP"
        glngDebtorGLIndex = glngGBPDebtorGLIndex
    Case "EUR"
        glngDebtorGLIndex = glngEURDebtorGLIndex
    End Select
    
    'Create DYNAMICS data
    
    txtWork = "Posting to DYNAMICS - " + Trim(Str(inv_cnt)) + " of " + Trim(Str(rsSCHeadTmp.RecordCount))
    SPCRPost.Refresh
    
    Call createRMKeyMstr(!TMInvoiceNo, gconstRMdtypalCreditNote, !customer, gdtmTaxDate)
        
    If rsSCHeadTmp!crdiscperc = 0 Then
        
        ' create Credit Note without discount
        Call createRMSalesWork(gconstRMdoctypeCreditNote, gconstRMdtypalCreditNote, !TMInvoiceNo, gdtmTaxDate, gstrBatchNumber, !customer, !invaddrcode, lstrSHIPMTHD, gstrDocnumbr, !TXDTLID, gcurnetgbp, 0, 0, gcurtaxgbp, 1, gcurgrossgbp, 0, PYMTRMID, gstrCURNCYID, Trim(gstrDocumentDescriptionText), gdtmDueDate, 0, gdtmDueDate, 0, 0, !DeliveryDate, gintECTRX)
    
    Else
    
        ' create credit note with discount returned
        Call createRMSalesWork(gconstRMdoctypeCreditNote, gconstRMdtypalCreditNote, !TMInvoiceNo, gdtmTaxDate, gstrBatchNumber, !customer, !invaddrcode, lstrSHIPMTHD, gstrDocnumbr, !TXDTLID, gcurnetgbp, 0, 0, gcurtaxgbp, 1, gcurnetgbp + gcurtaxgbp, gcurDiscGBP, PYMTRMID, gstrCURNCYID, gstrDocumentDescriptionText, gdtmDueDate, 0, gdtmTaxDate, 0, 0, !DeliveryDate, gintECTRX)
          
    End If
          
    ' Create records for sales,tax,debtor control distribution
    
    glngSequenceNumber = 0
    
    ' Create the multi-currency record in MC020102 if curncy not GBP
    ' All values are in the currency and NOT in GBP
    If gstrCURNCYID <> gconstGBP Then
         Call createRMMultiCurrency(gconstRMdtypalCreditNote, !TMInvoiceNo, gdtmTaxDate, !customer, gstrCURNCYID, DBUser & rev_no, rsCurrency!CURRNIDX, !SPRateType, !SPRateID, !SpExchRate, !SPExchDate, !SPExchTime1, gcurGrossCurncy, gcurNetCurncy - gcurDiscCurncy, 0, gcurTaxCurncy, 0, gcurDiscCurncy)
    End If
    
    If rsSCHeadTmp!crdiscperc = 0 Then
    
        ' Credit Note without discount
        
        ' Sales value distribution
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalCreditNote, gconstRMdisttypeCreditNote, !customer, 0, gcurnetgbp, 0, gcurNetCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)
                
        ' Create VAT value distribution
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalCreditNote, gconstRMdisttypeTaxes, !customer, 0, gcurtaxgbp, 0, gcurTaxCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngTaxActIndx)
                 
        ' Create Debtor control value distribution
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalCreditNote, gconstRMdisttypeDebtors, !customer, gcurgrossgbp, 0, gcurGrossCurncy, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngDebtorGLIndex) 'DebtorActIndx)
            
        ' Create RM_Tax_Work record
        Call createRMTax(gstrBatchNumber, gconstRMdtypalCreditNote, !TMInvoiceNo, !customer, !TXDTLID, glngTaxActIndx, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, 0, 0, rsCurrency!CURRNIDX)
    
    Else
        
        ' Credit Note with discount
        
        ' Create Sales value distribution
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalCreditNote, gconstRMdisttypeCreditNote, !customer, 0, gcurnetgbp - gcurDiscGBP, 0, gcurNetCurncy - gcurDiscCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)
                
        ' Create VAT value distribution
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalCreditNote, gconstRMdisttypeTaxes, !customer, 0, gcurtaxgbp, 0, gcurTaxCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngTaxActIndx)
                
        ' Create Discount control value distribution
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalCreditNote, gconstRMdisttypeCreditNoteDiscount, !customer, 0, gcurDiscGBP, 0, gcurDiscCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)
        
        ' Create Debtor control value distribution
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalCreditNote, gconstRMdisttypeDebtors, !customer, gcurgrossgbp, 0, gcurGrossCurncy, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngDebtorGLIndex) 'DebtorActIndx)
    
        ' Create RM_Tax_Work record
        Call createRMTax(gstrBatchNumber, gconstRMdtypalCreditNote, !TMInvoiceNo, !customer, !TXDTLID, glngTaxActIndx, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp - gcurDiscGBP, gcurNetCurncy - gcurDiscCurncy, 0, 0, rsCurrency!CURRNIDX)
    
    End If
           
    txtWork = "Posting to TRNLOGSP - " & inv_cnt & " of " & Trim(Str(rsSCHeadTmp.RecordCount))
    SPCRPost.Refresh
        
    ' now post the detail lines to trnlogsp and update the call-off lines
    
    With rsSCDetTmp
    
    Do Until rsSCDetTmp.EOF
            
            ' add detail line value to credit note total
            
            curCreditNoteTotal = curCreditNoteTotal + CCur(Format(rsSCDetTmp!SPLineValGBP, "########0.00"))
                            
            ' set gintSalesSplit (% to salesperson1) from the order header
            Call setSalesSplit(Trim(rsSCDetTmp!Orderno))
            
commissions:

            ' If an agent or licence fee payable then increase the theoretical BP for the line before trnlogsp is created
            ' and also create a record in BPExpectedFromAgent
            
            Call getOrderLineByLine(!Orderno, !Line)
            If Not OK Then
                MsgBox !TMInvoiceNo & " " & !seqno, , "Cant find sop line, please note this message"
                Printer.Print !TMInvoiceNo & " " & !seqno & " Cant find sop line, please note this message"
                End
            End If
                          
            ' Does a licence fee apply for this line ?
            
            gcurLicense = 0
            If Trim(rsSopLine!LicenseSupplierCode) = "NONE" Then GoTo licence_done
            
            ' calculate licence fee
            
            ' licence fee only applies for Quantity Overcharged or Returned Bricks
            
            If (rsSCHeadTmp!reason = 0 Or rsSCHeadTmp!reason = 3) Then
            Else
                GoTo licence_done
            End If
            
            gcurLicense = Format(price(-!qty, CDbl(rsSopLine!LicenseGBP), Trim(rsSopLine!LicensePer)), "#########0.00")
            
                        
licence_done:
            
            ' Does an agent fee apply to this line ?
            
            gcurAgent = 0
            If Trim(rsSopHeadeR!Agent) = "NONE" Then GoTo agent_done
            
            ' calculate agent commission
            
            ' The full Agents Commission for the Qty being creditted is deducted here
            ' This will be correct for Quantity Overcharged and Goods Returned, CreditReason=0 or 3
            
            ' But will be wrong for a Price Overcharge and Quality Credit but errs on our side
            ' Could test the Credit Note type for the line and take some other action - but what ?
            ' For these types manual adjustment will be needed to BPTHeoLineVal in trnlogsp and to BPExpectedFromAgent
                       
            gcurAgent = Format(price(-!qty, CDbl(rsSopLine!AgentGBP), Trim(rsSopLine!AgentPer)), "#########0.00")
            
agent_done:
            ' Add license and agents commissions which are already negative to the theoretical BP (BPTheoLineValGBP) for trnlogsp
            ' which will make it more negative.
            ' BPTheoLineValGBP was set to 0 in SCCRDet and is updated in BPDEbitMain where the amount we are claiming from a
            ' supplier is subtracted from it.
            
            curTheoBPIncludingAgents = !BPTheoLineValGBP + gcurAgent + gcurLicense
            
            'SEJ_LICENSE
            
            If gcurLicense <> 0 Then
                Call createAgentBPExpected(rsSopLine!LicenseSupplierCode, rsSCHeadTmp!TMInvoiceDate, rsSCHeadTmp!DeliveryDate, !TMInvoiceNo, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, !seqno, !customer, rsSopHeadeR!Supplier, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, !SPGBP, !SPordercurncyID, !SPEUR, !Per, -!qty, curTheoBPIncludingAgents, rsSopLine!LicenseGBP, rsSopLine!LicenseOrderCurncyID, rsSopLine!LicenseEUR, rsSopLine!LicensePer, gcurLicense, -!SPLineValGBP, -!splinevalcurn, -!SPLineValEUR, -!SPdisc, -!SPDiscValGBP, -!spdiscvalcurn, -!spDiscValEUR, !spcurrency, 1, !DorE, "", "", !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, !shipmthd, !OriginCountry, !VehicleType, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, DBUser, 0)
            End If
            
            If gcurAgent <> 0 Then
                Call createAgentBPExpected(rsSopHeadeR!Agent, rsSCHeadTmp!TMInvoiceDate, rsSCHeadTmp!DeliveryDate, !TMInvoiceNo, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, !seqno, !customer, rsSopHeadeR!Supplier, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, !SPGBP, !SPordercurncyID, !SPEUR, !Per, -!qty, curTheoBPIncludingAgents, rsSopLine!AgentGBP, rsSopLine!AgentOrderCurncyID, rsSopLine!AgentEUR, rsSopLine!AgentPer, gcurAgent, -!SPLineValGBP, -!splinevalcurn, -!SPLineValEUR, -!SPdisc, -!SPDiscValGBP, -!spdiscvalcurn, -!spDiscValEUR, !spcurrency, 1, !DorE, "", "", !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, !shipmthd, !OriginCountry, !VehicleType, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, DBUser, 0)
            End If
            
            Dim TempInvoiceNumber As String
            Dim TempCustBO As String
            Dim TempCustSC As String
            Dim TempContO As String
            Dim TempContA As String
            Dim TempContBO As String
            Dim TempContSC As String
            Dim TempDelAddrCode As String
            Call NewDataForTrnlogsp(Trim(rsSCDetTmp!Orderno), Trim(Str(rsSCDetTmp!Line)), TempCustBO, TempCustSC, TempContO, TempContA, TempContBO, TempContSC, TempDelAddrCode)
            
            ' update the order header for this line
            
            'TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsSCDetTmp!orderno) + "'"
            'dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
            ' create the trnlogsp record
            
            ' from 3/11/2004 !spdisc,!spdiscvalgbp and !spdiscvalcurncy are written negative
            
            'NEW TRNLOGSP FIELDS
            TSQL = "INSERT INTO dbo_trnlogsp (SalesSplit,SalesSplit2,Branch,OrderType,TMInvoiceNo,TMInvoiceDate" & _
            ",DeliveryDate,AdviceNote,OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType," & _
            "CustomerCodeOriginal,CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended" & _
            ",CustomerBuyingOffice,CustomerSupplyChain,ContractorOriginal,ContractorAmended,ContractorBuyingOffice,ContractorSupplyChain,DelAddrCode" & _
            ",Works,TMBrickYard,Prodcode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP" & _
            ",SPOrderCurncyID,SPEUR,Per,Qty,BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn" & _
            ",SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,SPCurrency," & _
            "GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,BuyersOrderLine,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier" & _
            ",WeightInKG,ShipMthd,OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt," & _
            "ModifBy,creditreason,credittminvoiceno,DynBchNum) VALUES ("
            TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + ",'" + Trim(rsSCDetTmp!branch) + "'," & _
            "'" + Trim(rsSCDetTmp!OrderType) + "'," & _
            "'" + Trim(rsSCDetTmp!TMInvoiceNo) + "'," & _
            "'" + Str(gdtmTaxDate) + "'," & _
            "'" + Str(rsSCHeadTmp!DeliveryDate) + "'," & _
            "'" + Trim(rsSCDetTmp!AdviceNote) + "'," & _
            "'" + Trim(rsSCDetTmp!Orderno) + "'," & _
            Trim(Str(rsSCDetTmp!Line)) + "," & _
            "'" + Trim(rsSCDetTmp!Rev) + "'," & _
            "'" + Trim(Str(rsSCDetTmp!coff_no)) + "'," & _
            Trim(Str(rsSCDetTmp!COFF_Suffix)) + "," & _
            Trim(Str(rsSCDetTmp!seqno)) + "," & _
            "7," & _
            "'" + Trim(rsSCDetTmp!customer) + "'," & _
            "'" + Trim(rsSCDetTmp!customer) + "'," & _
            "'" + Trim(rsSCDetTmp!Supplier) + "'," & _
            "'" + Trim(rsSCDetTmp!Supplier) + "'," & _
            "'" + TempCustBO + "'," & _
            "'" + TempCustSC + "'," & _
            "'" + TempContO + "'," & _
            "'" + TempContA + "'," & _
            "'" + TempContBO + "'," & _
            "'" + TempContSC + "'," & _
            "'" + TempDelAddrCode + "',"
            TSQL = TSQL + "'" + Trim(rsSCDetTmp!works) + "'," & _
            Trim(Str(rsSCDetTmp!TMBRickYard)) + "," & _
            "'" + IIf(IsNull(rsSCDetTmp!prodcode), "", Trim(rsSCDetTmp!prodcode)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!sizeshape), "", Trim(rsSCDetTmp!sizeshape)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!analysiscode), "", Trim(rsSCDetTmp!analysiscode)) + "'," & _
            """" + IIf(IsNull(rsSCDetTmp!Desc1), "", Trim(rsSCDetTmp!Desc1)) + """" + "," & _
            "'" + IIf(IsNull(rsSCDetTmp!Desc2), "", Trim(rsSCDetTmp!Desc2)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!Desc3), "", Trim(rsSCDetTmp!Desc3)) + "'," & _
            Format(rsSCDetTmp!SPGBP, "#########0.00") + "," & _
            Format(rsSCDetTmp!SPordercurncyID, "#########0.00") + "," & _
            Format(rsSCDetTmp!SPEUR, "#########0.00") + "," & _
            "'" + Trim(rsSCDetTmp!Per) + "'," & _
            Format(-rsSCDetTmp!qty, "########0.000") + "," & _
            Format(curTheoBPIncludingAgents, "#########0.00") + "," & _
            Format(-rsSCDetTmp!SPLineValGBP, "#########0.00") + "," & _
            Format(-rsSCDetTmp!splinevalcurn, "#########0.00") + "," & _
            Format(-rsSCDetTmp!SPLineValEUR, "#########0.00") + "," & _
            Format(-rsSCDetTmp!SPdisc, "######0.00") + "," & _
            Format(-rsSCDetTmp!SPDiscValGBP, "#########0.00") + "," & _
            Format(-rsSCDetTmp!spdiscvalcurn, "#########0.00") + "," & _
            Format(0, "#########0.00") + "," & _
            "'" + IIf(IsNull(rsSCDetTmp!spcurrency), "", Trim(rsSCDetTmp!spcurrency)) + "'," & _
            IIf((rsSCHeadTmp!reason = 0 Or rsSCHeadTmp!reason = 3), "1", "0") + "," & _
            "'" + Trim(rsSCDetTmp!DorE) + "',"
            TSQL = TSQL + "'" + IIf(IsNull(rsSCDetTmp!Plot), "", Trim(rsSCDetTmp!Plot)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!LiftStage), "", Trim(rsSCDetTmp!LiftStage)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!BuyersOrder), "", Trim(rsSCDetTmp!BuyersOrder)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!BuyersOrderLine), "", Trim(rsSCDetTmp!BuyersOrderLine)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!Salesperson1), "", Trim(rsSCDetTmp!Salesperson1)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!Salesperson2), "", Trim(rsSCDetTmp!Salesperson2)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!Salesperson3), "", Trim(rsSCDetTmp!Salesperson3)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!TMSpecifier), "", Trim(rsSCDetTmp!TMSpecifier)) + "'," & _
            Format(rsSCDetTmp!weightinkg, "#######0.00") + "," & _
            "'" + IIf(IsNull(rsSCDetTmp!shipmthd), "", Trim(rsSCDetTmp!shipmthd)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!OriginCountry), "", Trim(rsSCDetTmp!OriginCountry)) + "'," & _
            "'" + IIf(IsNull(rsSCDetTmp!VehicleType), "", Trim(rsSCDetTmp!VehicleType)) + "'," & _
            "'" + Str(Now()) + "'," & _
            "'" + Trim(DBUser) + "'," & _
            "'" + Str(Now()) + "'," & _
            "'" + Trim(DBUser) + "'," & _
            Trim(Str(rsSCHeadTmp!reason)) + "," & _
            "'" + Trim(rsSCDetTmp!ApplyTo) + "'," & _
            "'" + Trim(gstrBatchNumber) + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                        
            ' Update this coff_line with credited qty and value
            
            ' find the coff_line
            
            qsql = "SELECT invoiced,qty_invoiced,invoice_line_sp FROM dbo_coff_line WHERE " & _
                "coff_no=" + Str(rsSCDetTmp!coff_no) + " AND " & _
                "coff_suffix=" + Trim(Str(rsSCDetTmp!COFF_Suffix)) + " AND " & _
                "branch='" + gstrBranchNumber + "'"
            Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsCoffLine.BOF And rsCoffLine.EOF Then
                MsgBox gstrBranchNumber & "/" & rsSCDetTmp!coff_no & "/" & rsSCDetTmp!COFF_Suffix, , "Cant find Call-Off for Credit Note - Please write down this message"
            Else
                ' decrement value, and qty if appropriate
                If rsSCHeadTmp!reason = 0 Or rsSCHeadTmp!reason = 3 Then
                ' subtract the returned qty
                    newqty = CCur(LlunNo(rsCoffLine!qty_invoiced)) - CCur(rsSCDetTmp!qty)
                Else
                    newqty = CCur(rsCoffLine!qty_invoiced)
                End If
                ' always subtract the credit note line value
                newval = CCur(LlunNo(rsCoffLine!invoice_line_sp)) - CCur(rsSCDetTmp!SPLineValGBP)
                
                ' now write back the new qty and value
                TSQL = "UPDATE dbo_coff_line SET recordchanged=2,qty_invoiced=" + Str(newqty) + "," & _
                "invoice_line_sp=" + Str(newval) + ", " & _
                "modifdt='" + Str(Now()) + "'," & _
                "Delivered='1'," & _
                "first_invoice='" + rsSCDetTmp!TMInvoiceNo + "'" & _
                " WHERE coff_no=" + Str(rsSCDetTmp!coff_no) + " AND " & _
                "coff_suffix=" + Trim(Str(rsSCDetTmp!COFF_Suffix)) + " AND " & _
                "branch='" + gstrBranchNumber + "'"
                '"Delivered='1'"
                'NEW DELIVERED FLAG
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            
            'Check if any incomplete coff_lines exist for the coff_header.
            'If not, then mark the coff_header as complete
            
            qsql = "SELECT branch FROM dbo_coff_line WHERE branch='" + gstrBranchNumber + "' AND " & _
            "coff_no=" + Str(rsSCDetTmp!coff_no) + " AND " & _
            "complete=0"
            Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsCoffLine.BOF And rsCoffLine.EOF Then
                'There aren't any incomplete coff_lines, so mark coff_header complete
                TSQL = "UPDATE dbo_coff_header SET recordchanged=2,complete=-1,modifdt='" + Str(Now()) + "' WHERE " & _
                "branch='" + gstrBranchNumber + "' AND coff_no=" + Str(rsSCDetTmp!coff_no)
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
                        
            rsSCDetTmp.MoveNext
    Loop
    
    End With
    
    gcurBatchTotal = gcurBatchTotal + curCreditNoteTotal
    
    ' Copy header from SPCRHeadtmp to SPCRHead table
    TSQL = "INSERT INTO dbo_SPCRhead SELECT * FROM dbo_SPCRheadtmp WHERE branch='" + gstrBranchNumber + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Copy detail line from SPCRDettmp to SPCRDet table
    TSQL = "INSERT INTO dbo_SPCRdet SELECT * FROM dbo_SPCRdettmp WHERE branch='" + gstrBranchNumber + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
remove_creditNote:
    
    ' Delete this credit note header from SPCRHeadtmp table
    TSQL = "DELETE * FROM dbo_SPCRHEadtmp WHERE branch='" + gstrBranchNumber + "'"
    TSQL = TSQL & " AND TMINVOICENO = '" & !TMInvoiceNo & "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Delete credit note lines from SPCRDettmp table
    TSQL = "DELETE * FROM dbo_SPCRDettmp WHERE branch='" + gstrBranchNumber + "'"
    TSQL = TSQL & " AND TMINVOICENO = '" & !TMInvoiceNo & "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

next_creditNote:

    rsSCHeadTmp.MoveNext

Loop

End With ' rsSCHeadTmp
  
'Make batch header for printing
TSQL = "INSERT INTO dbo_SPCRBatches (bchnum,bchdate,bchprinted) VALUES (" & _
    "'" + gstrBatchNumber + "','" + Str(Now()) + "',0)"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' Update the batch header created above with batch counts and totals
Call updateBatchHeader(gconstRMSource, gstrBatchNumber, inv_cnt, gcurBatchTotal)

MsgBox Trim(Str(inv_cnt)) & " credit notes posted in batch " & gstrBatchNumber, vbOKOnly, "Posting Complete"

Unload Me
  
End Sub

Private Sub Form_Load()
SPCRPost.Top = 1000
SPCRPost.Left = 500

End Sub

Private Sub Form_Unload(Cancel As Integer)


Set rsCoffLine = Nothing


TSQL = "UPDATE dbo_process_locks SET busy=0, lockedby='' WHERE process='SPCRPOST'"
dbCM.Execute TSQL, dbSeeChanges

End Sub
