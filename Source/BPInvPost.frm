VERSION 5.00
Begin VB.Form BPInvPost 
   Caption         =   "Post BP Invoices"
   ClientHeight    =   1215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3045
   Icon            =   "BPInvPost.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1215
   ScaleWidth      =   3045
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnPost 
      Caption         =   "&Post"
      Height          =   315
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   1335
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   1575
      TabIndex        =   1
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtWork 
      Enabled         =   0   'False
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   780
      Width           =   2805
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
Attribute VB_Name = "BPInvPost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btncancel_Click()
Unload BPInvPost
End Sub

Private Sub btnPost_Click()

'Create a recordset of headers, scan it, creating 1 dynamics
'pi document for each. Then scan detail lines for header, creating
'trnlogbp records. Then copy tmp to permanant files. Then delete any
'sp pending lines associated with bp lines, then any sp pending headers
'with no lines left. Then clear out bp lines just posted from the tmp files.
'Then spend some time in the sun with clear water and palm trees and lovely lovely girls and stuff

' wanted variables
Dim PostedCount As Integer
Dim bchVal As Currency ' batch invoice total
Dim wrkCommodityCode As String
Dim curQtyBricksThisInvoice As Currency
Dim wrkXCHGRATE As String

' Any invoices to post for this branch ?

qsql = "SELECT * FROM dbo_piheadtmp WHERE branch = '" & gstrBranchNumber & "'"
Set rsPiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPiHead.EOF And rsPiHead.BOF Then
    MsgBox "No invoices to post in branch '" + gstrBranchNumber + "'", vbOKOnly, "Nothing to do"
    Exit Sub
Else
    rsPiHead.MoveLast
    rsPiHead.MoveFirst
End If

' Check if anyone is posting BP invoices

BeginCheck:

    Call getProcessLock("BPINVPOST")
    If Not OK Then
        TSQL = "INSERT INTO dbo_process_locks (process,busy) VALUES 'BPINVPOST',0"
        GoTo BeginCheck
    End If
    If rsProcessLocks!busy = -1 Then
        MsgBox "User '" + Trim(rsProcessLocks!lockedby) + "' is posting BP invoices, please try later", vbOKOnly, "Posting Locked"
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

txtWork = "Getting next batch number"
BPInvPost.Refresh

PostedCount = 0

' Get next BP batch number
Call getSysNos("BPBN" & gstrBranchNumber)
Call incrementSysNos("BPBN" & gstrBranchNumber)
gstrBatchNumber = "BPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))

' update piheadtmp records with the new batch number
txtWork = "Updating piheadtmp with batch number"
BPInvPost.Refresh
TSQL = "UPDATE dbo_piheadtmp SET BPBatchNo='" & Trim(gstrBatchNumber) & "' WHERE branch='" & gstrBranchNumber & "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'**********************************************************************************************

' Create Dynamics BATCH_HEADERS Record
' this will be updated later with the invoice count and gross total
Call createBatchHeader(Now, gconstPMSource, gstrBatchNumber, gconstPMSeries, "LCA", rsPiHead.RecordCount, 0)

'**********************************************************************************************

bchVal = 0

' process each invoice in the batch

With rsPiHead

Do While Not .EOF

    If !GrossValue = 0 Then
        MsgBox !SupplrInvNo & " has zero gross BP", , "Invoice ignored " & !SupplrInvNo
        GoTo next_header
    End If

    
    txtWork = "Processing " & !SupplrInvNo
    BPInvPost.Refresh
    
    ' initialise this invoice
    curQtyBricksThisInvoice = 0
    
    ' Supplier Intrastat stuff
    
    Call getSupplier(!Supplier)
    If Not OK Then
        MsgBox "Supplier `" & Trim(!Supplier) & "` not in Dynamics", vbOKOnly, "Invoice ignored " & !SupplrInvNo
        GoTo next_header
    End If
    
    ' setIntrastat sets gintECTRX to 0 or 1
    Call setIntrastat(rsSupplier!Txrgnnum, !Supplier)
    
    ' use TXDTLID from the header record
    gstrTaxDtlID = Trim(rsPiHead!TXDTLID)
        
    ' check that this invoice number doesnt already exist
    Call getPMMstrCNTRLNUM(!SupplrInvNo)
    If OK Then
        MsgBox Trim(rsPiHead!SupplrInvNo) & " already exists", , "CNTRLNUM duplicate - Posting Halted but other branches can continue"
        GoTo next_header
    End If
    
    ' check that the new  docnumbr is unique
    Call getPMMstrDOCNUMBR(!DynDocNo)
    If OK Then
        ' document reference exists but this is OK if the suppliers are different
        ' document reference is order/advice i.e. EX205625/13404 and duplicates must be expected
        ' when there is an external haulier
        If Trim(rsKeyMaster!vendorID) = Trim(rsPiHead!Supplier) Then
            MsgBox "DynDocNo " & Trim(!DynDocNo) & " already exists for " & Trim(rsPiHead!Supplier), , "DynDocNo duplicate - Posting Halted but other branches can continue"
            Exit Sub
        End If
    End If
       
    ' currency is held in the piheadtmp record
    ' get the currency record for this header to get CURRNIDX which is used
    ' by all distribution records below, even gbp

    gstrCURNCYID = !BPCurncyID
    Call getCurrency(gstrCURNCYID)
    
    ' The exchange rate was set in piheadtmp!BpExchRate by BPInvMain to the current rate
    ' in Dynamics
    
    wrkXCHGRATE = 1
    If Trim(!BPCurncyID) <> gconstGBP Then
        wrkXCHGRATE = !BPexchRate
    End If
    
    
    ' round GBP and apply last check

    gcurnetgbp = CCur(Format(!netValue / wrkXCHGRATE, "########0.00"))
    gcurtaxgbp = CCur(Format(!TaxValue / wrkXCHGRATE, "########0.00"))
    gcurgrossgbp = CCur(Format(!GrossValue / wrkXCHGRATE, "########0.00"))
'    If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
'        MsgBox "Invoice doesn't add up", , "Cant save " & Trim(rsPiHead!SupplrInvNo)
'        GoTo next_header
'    End If
        
    gcurNetCurncy = CCur(Format(!netValue, "########0.00"))
    gcurTaxCurncy = CCur(Format(!TaxValue, "########0.00"))
    gcurGrossCurncy = CCur(Format(!GrossValue, "########0.00"))
    If gcurNetCurncy + gcurTaxCurncy <> gcurGrossCurncy Then
        MsgBox "Invoice doesn't add up", , "Cant save " & Trim(rsPiHead!SupplrInvNo)
        GoTo next_header
    End If

    gdtmTaxDate = CDate(Format(!InvoiceDate, gconstDDMMYYYY))
    gdtmDueDate = CDate(Format(!InvoiceDueDate, gconstDDMMYYYY))
        
    ' get nominal indexes for this Invoice
    
    'SPLIT NOMINAL CODE HERE ###############################################
    Dim wrkOrderNumber As String
    Dim wrkSalespersonCode As String
    Dim wrkSalesTerritory As String
    Select Case gstrBranchNumber
        Case "37", "42", "44", "47"
            wrkOrderNumber = GetFirstOrderNoFromTempInvoiceBP(Trim(!IntInvNo))
            wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
            wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
            
            If wrkSalesTerritory = "" Then
            MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: SPInvPost.btnPost_Click (2)" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
            wrkSalesTerritory = gstrBranchNumber
            End If
            
        Case Else
            wrkSalesTerritory = gstrBranchNumber
    End Select
    Call getPurchActIndx(wrkSalesTerritory, gdtmTaxDate)
    Call getCreditorActIndx(wrkSalesTerritory, gdtmTaxDate)
    '#######################################################################
    
    'Call getPurchActIndx(gstrBranchNumber)
    'Call getCreditorActIndx(gstrBranchNumber)
    Call getTaxActIndx(rsPiHead!TXDTLID)
       
    ' add this invoice into batch total
    bchVal = bchVal + rsPiHead!GrossValue
    
'**********************************************************************************************


    ' Dynamics Batch Header was created above
    
    ' Create PM_KEY_MSTR Record
    Call createPMkeyMstr(!SupplrInvNo, gconstPMdoctypeInvoice, !Supplier, !DynDocNo, gdtmTaxDate)
    
    'GET ORDER NO
    'Dim wrkOrderNo
    'wrkOrderNo = getOrderNo(Trim(rsPiHead!IntInvNo))
    
    'GET SALESPERSON 1
    'Dim wrkSalesperson1
    'wrkSalesperson1 = getSalesperson1(Trim(rsPiHead!IntInvNo))
    
    ' Create PM_TRANSACTION_WORK Record
    Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, !SupplrInvNo, llun(!DynNote), !Supplier, !DynDocNo, gconstPMdoctypeInvoice, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)
        
    ' Create the shadow multi-currency record in MC020103 if curncy not GBP
    If Trim(!BPCurncyID) <> gconstGBP Then
        Call createPMMultiCurrency(2, gconstPMdoctypeInvoice, !SupplrInvNo, gdtmTaxDate, !Supplier, !BPCurncyID, rsCurrency!CURRNIDX, Trim(!BPRateType), Trim(!BPRateID), !BPexchRate, !BPexchDate, !BPexchTime, 1, gcurNetCurncy, gcurTaxCurncy, gcurGrossCurncy)
    End If
        
    ' Create Purchase Distribution in PM_DISTRIBUTION_WORK_OPEN
    glngSequenceNumber = 0
    Call createPMDistribution(DBName, !SupplrInvNo, 0, gcurnetgbp, 0, gcurNetCurncy, PurchActIndx, !Supplier, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)
       
    ' Create Tax Distribution in PM_DISTRIBUTION_WORK_OPEN
    If gcurtaxgbp <> 0 Then
        Call createPMDistribution(DBName, !SupplrInvNo, 0, gcurtaxgbp, 0, gcurTaxCurncy, glngTaxActIndx, !Supplier, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)
    End If
    
    ' Create Creditor Distribution in PM_DISTRIBUTION_WORK_OPEN
    Call createPMDistribution(DBName, !SupplrInvNo, gcurgrossgbp, 0, gcurGrossCurncy, 0, CreditorActIndx, !Supplier, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)
        
    ' Create PM_TAX_WORK Record
    Call createPMTax(!SupplrInvNo, gconstPMdoctypeInvoice, !Supplier, gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)
     
    ' Create Intrastat Record
    If gintECTRX = 1 Then
        
        ' 16384 matches this intrastat to the goods line
        ' Note that all commodity codes must be setup in Dynamics Company Setup or the transaction wont post
        ' qty and weight are updated later after detail lines have been processed
        Call createIntrastat(gconstPMSeries, gconstPMdoctypeInvoice, !SupplrInvNo, 16384, !Supplier, rsSupplier!Txrgnnum, CommodityCode(!Supplier), 1, gcurnetgbp, gcurtaxgbp, gdtmTaxDate, gcurNetCurncy, gcurTaxCurncy, 0, rsCurrency!CURRNIDX, 0, 0)
    End If
        
'***********************************************************************************************

    ' now get the detail lines for this invoice into rsPiDetTmp

    qsql = "SELECT * FROM dbo_pidettmp WHERE intinvno='" + Trim(rsPiHead!IntInvNo) + "' AND " & _
        "branch='" + gstrBranchNumber + "'"
    
    Set rsPiDetTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    With rsPiDetTmp
      If .BOF And .EOF Then
            MsgBox "No details lines for " & rsPiHead!IntInvNo
            GoTo andy4
      End If
      .MoveLast
      .MoveFirst
      Do Until .EOF
        
            ' if all value fields on the line are 0 don't bother to save it in trnlogbp or remove an sidetpend record
simon2:
            ' 04/04/2012 - next 2 if statements were previously in 1 line
            gcurWork = !GoodsGBP + !GoodsOrderCurncyID + !GoodsEUR + !CraneGBP + !CraneOrderCurncyID + !CraneEUR + !BandGBP + !BandOrderCurncyID + !BandEUR + !HaulGBP + !HaulOrderCurncyID + !HaulEUR
            If gcurWork <> 0 Then GoTo line_needed
            gcurWork = !Goodslinevalgbp + !goodslinevalordercurncyid + !GoodsLinevalEUR + !cranelinevalgbp + !cranelinevalordercurncyid + !CraneLinevalEUR + !bandlinevalgbp + !bandlinevalordercurncyid + !BandLinevalEUR + !haullinevalgbp + !haullinevalordercurncyid + !HaulLinevalEUR
            If gcurWork = 0 Then GoTo Next_PIDetTmp
            
line_needed:
            
            ' accumulate qty of bricks for possible Intrastat
            If Left(llun(!analysiscode), 1) = "B" Then
                curQtyBricksThisInvoice = curQtyBricksThisInvoice + !qty
            End If
            
            ' set gintSalesSplit (% to salesperson1)
            Call setSalesSplit(Trim(!Orderno))  'wtf
            
            Call setSuppressOff(!Orderno)
            
            ' Create trnlogbp record for this detail line from pidettmp and a bit of piheadtmp
            
            Call createTrnLogBP1(gstrBranchNumber, "B", !IntInvNo, rsPiHead!DynDocNo, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !Coff_suffix, !seqno, rsPiHead!TrxType, !customer, !Supplier, !works, !TMBRickYard, llun(!prodcode), llun(!sizeshape), llun(!analysiscode), llun(!Desc1), llun(!Desc2), llun(!Desc3), !GoodsGBP, !GoodsOrderCurncyID, 0, !BPper, !HaulPer, !qty, Format(!BPTheoLineValGBP / wrkXCHGRATE, "0.00"), Format(!Goodslinevalgbp, "0.00"), Format(!goodslinevalordercurncyid, "0.00"), !DorE, llun(!Plot), llun(!LiftStage), llun(!BuyersOrder), !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, !shipmthd, !OriginCountry, !VehicleType, rsPiHead!CreatdBy, rsPiHead!CreatdDt, llun(rsPiHead!DynNote), " ", " ", gintSalesSplit, gintSalesSplit2, gstrBatchNumber, rsPiHead!SupplrInvNo, Format(rsPiHead!InvoiceDate, gconstDDMMYYYY), True)
            Call createTrnLogBP2(!CraneGBP, !CraneOrderCurncyID, 0, !BandGBP, !BandOrderCurncyID, 0, !HaulGBP, !HaulOrderCurncyID, 0, !cranelinevalgbp, !cranelinevalordercurncyid, 0, !bandlinevalgbp, !bandlinevalordercurncyid, 0, !haullinevalgbp, !haullinevalordercurncyid, 0, rsPiHead!BPCurncyID)
                       
            ' Is this a supplier BP line ?
            
            If (!GoodsGBP > 0 Or !CraneGBP > 0 Or !BandGBP > 0) Or (!DorE = "D" And !HaulGBP > 0) Then
                
                ' Remove related sidetpend record - supplier BP awaited
                
                ' 04/04/2012 - Agents BP invoice lines wont have an sidetpend record so introduce supplier match check
                ' to prevent an agent invoice removing a goods BP expected record from sidetpend
                ' "BP expected" records for agents invoices are in table BPExpectedFromAgent and are "removed" in AgentInvoiceInput.frm
                
                TSQL = "DELETE FROM dbo_sidetpend WHERE " & _
                "branch='" + Trim(!branch) + "' AND " & _
                "ordertype='" + Trim(!OrderType) + "' AND " & _
                "advicenote='" + Trim(!AdviceNote) + "' AND " & _
                "orderno='" + Trim(!Orderno) + "' AND " & _
                "line=" + Trim(!Line) + " AND " & _
                "coff_no=" + Str(!coff_no) + " AND " & _
                "coff_suffix=" + Trim(!Coff_suffix) + " AND " & _
                "seqno=" + Trim(Str(!seqno)) & " AND " & " Supplier = '" & !Supplier & "'"
                
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            
            ' Is this a haulier line ?
            
            If !DorE = "E" And !HaulGBP > 0 Then
            
                ' Remove sidetpendhaul record - haulage awaited
                
                TSQL = "DELETE FROM dbo_sidetpendhaul WHERE " & _
                "branch='" + Trim(!branch) + "' AND " & _
                "ordertype='" + Trim(!OrderType) + "' AND " & _
                "advicenote='" + Trim(!AdviceNote) + "' AND " & _
                "orderno='" + Trim(!Orderno) + "' AND " & _
                "line=" + Trim(!Line) + " AND " & _
                "coff_no=" + Str(!coff_no) + " AND " & _
                "coff_suffix=" + Trim(!Coff_suffix) + " AND " & _
                "seqno=" + Trim(Str(!seqno))
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            
            ' 26/2/08 If this is a Yard Haulage line then we need to update the theoretical
            ' haulage in trnlogsp with the actual.
            
            ' Hualage may have been created on the order as 0 if delivery was to be on a round-trip
            ' basis not known until haulier invoice comes in or may have been created as £100
            ' but actual is only £80 again due to round-trip for many drops.
            
            If (!TMBRickYard And Left(!analysiscode, 1) = "H") Then
            
                ' set the theoretical for new bp invoices but add to existing for undercharges
                ' Values for TRxType 1=New BP Invoice, 4=Invoice against Undercharge, 9=unused
               
               If rsPiHead!TrxType = 1 Then
                    ' first haulage bp invoice for this line so overwrite theoretical with actual
                    Call updateTheoLineValGBP(!branch, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !Coff_suffix, 1, !haullinevalgbp, False, DBUser)
               Else
                    ' undercharge haulage bp invoice - add to theoretical already there
                    Call updateTheoLineValGBP(!branch, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !Coff_suffix, 1, !haullinevalgbp, True, DBUser)
               End If
            End If
            
            
            'See if any sidetpend lines still exist for this advicenote
            'and supplier. If not, then it's safe to remove
            'the siheadpend record
            
            ' add - 13/5/2000 From observation of the siheadpendhaul table it appears
            ' that siheadpendhaul records are never created so no comparable deletion is
            ' required here
            
            qsql = "SELECT tminvoiceno FROM dbo_sidetpend"
            qsql = qsql & " WHERE supplier = '" + Trim(!Supplier) + "'"
            qsql = qsql & " AND advicenote = '" + Trim(!AdviceNote) + "'"
            Set rsSIDetPend = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            
            If rsSIDetPend.BOF And rsSIDetPend.EOF Then
            TSQL = "DELETE FROM dbo_siheadpend WHERE advicenote='" + Trim(!AdviceNote) + "' AND " & _
            "customer='" + Trim(!customer) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            
Next_PIDetTmp:
            
            .MoveNext
        Loop
        
    End With

andy4:

    ' update the Intrastat record for the invoice

    If gintECTRX = 1 Then
        txtWork = "Updating Intrastat " & rsPiHead!SupplrInvNo
        Me.Refresh
        ' update the Dynamics Intrastat record with qty of bricks, density and line (invoice) weight
        Call updateIntrastat(gconstPMSeries, gconstPMdoctypeInvoice, !SupplrInvNo, !Supplier, curQtyBricksThisInvoice, gconstBrickWeight)
    End If
    
    txtWork = "Copying invoice " & rsPiHead!SupplrInvNo
    BPInvPost.Refresh
    
    ' Copy this header from dbo_piheadtmp to dbo_pihead table
    TSQL = "INSERT INTO dbo_pihead SELECT * FROM dbo_piheadtmp WHERE " & _
    "intinvno='" + Trim(rsPiHead!IntInvNo) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Copy detail lines from dbo_pidettmp to dbo_pidet table
    TSQL = "INSERT INTO dbo_pidet SELECT * FROM dbo_pidettmp WHERE " & _
    "intinvno='" + Trim(rsPiHead!IntInvNo) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    'Remove records from dbo_piheadtmp and dbo_pidettmp tables
    txtWork = "Removing records for " & rsPiHead!SupplrInvNo
    BPInvPost.Refresh
    
    TSQL = "DELETE FROM dbo_pidettmp WHERE intinvno='" + Trim(rsPiHead!IntInvNo) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    TSQL = "DELETE FROM dbo_piheadtmp WHERE intinvno='" + Trim(rsPiHead!IntInvNo) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    PostedCount = PostedCount + 1
    
next_header:
    .MoveNext
    
Loop

End With ' rspihead

'***********************************************************************************************

' update the Dynamics batch header with transaction count and gross total
Call updateBatchHeader(gconstPMSource, gstrBatchNumber, PostedCount, bchVal)

'***********************************************************************************************
            
MsgBox Trim(Str(PostedCount)) + " invoices posted in batch " + Trim(gstrBatchNumber), vbOKOnly, "BP Invoice Posting"


Set rsPiHead = Nothing
Set rsPiDetTmp = Nothing

' 13/5/00 next bit looks like old code to get rid of sidetpend records with branch = null
' is it still required ?

TSQL = "UPDATE dbo_sidetpend RIGHT JOIN dbo_siheadpend ON dbo_sidetpend.TMInvoiceNo = dbo_siheadpend.TMInvoiceNo SET dbo_siheadpend.SPBatchNo = 'X' WHERE (((dbo_sidetpend.Branch) Is Null))"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

TSQL = "DELETE FROM dbo_siheadpend WHERE spbatchno='X'"
dbCM.Execute TSQL, dbSeeChanges

prog_unload:

Unload BPInvPost

End Sub

Private Sub Form_Load()
BPInvPost.Top = 1000
BPInvPost.Left = 500

End Sub

Private Sub Form_Unload(Cancel As Integer)
TSQL = "UPDATE dbo_process_locks SET busy=0, lockedby='' WHERE process='BPINVPOST'"
dbCM.Execute TSQL, dbSeeChanges
End Sub
