VERSION 5.00
Begin VB.Form SPInvPost 
   Caption         =   "Post SP Invoices"
   ClientHeight    =   1560
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3045
   Icon            =   "SPInvPost.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1560
   ScaleWidth      =   3045
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdMissingBatch 
      Caption         =   "Missing trnlogsp batch"
      Height          =   315
      Left            =   120
      TabIndex        =   5
      Top             =   1560
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CheckBox chkPreSort 
      Caption         =   "Separate Pallet Invoices"
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   465
      Width           =   2535
   End
   Begin VB.TextBox txtWork 
      Enabled         =   0   'False
      Height          =   315
      Left            =   120
      TabIndex        =   3
      Top             =   1125
      Width           =   2805
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   1575
      TabIndex        =   1
      Top             =   120
      Width           =   1335
   End
   Begin VB.CommandButton btnPost 
      Caption         =   "&Post"
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label lbln 
      Caption         =   "Current Activity:"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   900
      Width           =   2055
   End
End
Attribute VB_Name = "SPInvPost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub btncancel_Click()
Unload SPInvPost
End Sub

Private Sub btnPost_Click()

' each invoice is processed completely and deleted from siheadtmp and sidettmp
' before we move on the next

' remember that invoices produced by EDI come thru here

' 4/10 modified to create records in BPExpectedFromAgent table

Dim intAdvLen As Integer   ' store length of the advice note number
Dim strOldInvoiceNumber As String
Dim strNewInvoiceNumber As String
Dim strNewAdviceNote As String
Dim curSubjectToDiscount As Currency
Dim wrkXCHGRATE As String

Dim newqty As Currency ' new call-off qty
Dim newval As Currency ' new call-off value
Dim curInvoiceNet As Currency

Dim curTheoBPIncludingAgents As Currency

Dim PYMTRMID As String


Dim NetV As Currency
Dim TaxV As Currency
Dim GrossV As Currency
Dim SettleDiscV As Currency

Dim COFFDelivered As Boolean


btnPost.Enabled = False

'Check if anyone is posting SP invoices

BeginCheck:
Call getProcessLock("SPINVPOST")
If Not OK Then
    TSQL = "INSERT INTO dbo_process_locks (process,busy) VALUES 'SPINVPOST',0"
    GoTo BeginCheck
End If
If rsProcessLocks!busy = -1 Then
    MsgBox "User '" + Trim(rsProcessLocks!lockedby) + "' is posting SP invoices, please try later", vbOKOnly, "Posting Locked"
    Set rsProcessLocks = Nothing
    Exit Sub
Else
    rsProcessLocks.Edit
    rsProcessLocks!busy = -1
    rsProcessLocks!lockedby = Trim(DBUser)
    rsProcessLocks.Update
End If
Set rsProcessLocks = Nothing

' if a Yard Cash Sale then dont separate pallets

If chkPreSort = 1 Then

    txtWork = "Pre-sorting pallet invoices"
    SPInvPost.Refresh
    
    ' make a recordset rsPalletInvoices of every invoice with a pallet line
    
    qsql = "SELECT DISTINCT tminvoiceno,advicenote FROM dbo_sidettmp WHERE analysiscode='" + gconstZPALLETS + "' AND branch='" + gstrBranchNumber + "'"
    Set rsPalletInvoices = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsPalletInvoices.BOF And rsPalletInvoices.EOF Then GoTo End_Pallets
    
    rsPalletInvoices.MoveLast
    rsPalletInvoices.MoveFirst
    
    ' now process every invoice with a pallet line
    
    Do While Not rsPalletInvoices.EOF
    
        strOldInvoiceNumber = Trim(rsPalletInvoices!TMInvoiceNo)
        
create_pallet_invoice:
        
    ' Get a new internal invoice number for the new pallet invoice
    
        Call getSysNos("TMPSPIV")
        strNewInvoiceNumber = rsSysNos!numval
        Call incrementSysNos("TMPSPIV")
        
    ' create a new advice number with /P suffix
  
        If Len(Trim(rsPalletInvoices!AdviceNote)) > 8 Then
            strNewAdviceNote = Trim(Mid(rsPalletInvoices!AdviceNote, 3)) + "/P"
        Else
            strNewAdviceNote = Trim(rsPalletInvoices!AdviceNote) & "/P"
        End If
        
    ' Update pallet lines for this invoice with new internal invoice number and advice note
    
        TSQL = "UPDATE dbo_sidettmp SET tminvoiceno='" + Trim(Str(strNewInvoiceNumber)) + "'," & _
            "advicenote= '" + strNewAdviceNote + "' WHERE " & _
            "tminvoiceno='" + strOldInvoiceNumber + "' AND analysiscode='" + gconstZPALLETS + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
    ' read the invoice number in rsPalletInvoices!TMInvoiceNo into rssiheadtmp
        
        qsql = "SELECT * FROM dbo_siheadtmp WHERE tminvoiceno='" & strOldInvoiceNumber & "'"
        Set rsSIHeadtmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsSIHeadtmp.BOF And rsSIHeadtmp.EOF Then
            MsgBox "Pallet Invoice Header NOT Created!", vbCritical, "CALL IT!"
            GoTo Loop_Fail
        End If
        
        ' Create a new invoice header record for the pallet invoice
        
        TSQL = "INSERT INTO dbo_siheadtmp (Branch,TMInvoiceNo,AdviceNote,TMInvoiceDate" & _
            ",DeliveryDate,Customer,DelAddrCode,InvAddrCode,NetValue,nondiscvalue,TaxValue," & _
            "GrossValue,Printed,TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,DiscPerc," & _
            "SPBatchNo,LumpSumInvoice,SPCurncyID,SPexchRate,SPexchDate,SPexchTime,SPRateType,SPRateID) VALUES (" & _
            "'" + gstrBranchNumber + "'," & _
            "'" + Trim(Str(strNewInvoiceNumber)) + "'," & _
            "'" + strNewAdviceNote + "'," & _
            "'" + Str(rsSIHeadtmp!TMInvoiceDate) + "'," & _
            "'" + Str(rsSIHeadtmp!DeliveryDate) + "'," & _
            "'" + rsSIHeadtmp!customer + "'," & _
            "'" + rsSIHeadtmp!DelAddrCode + "'," & _
            "'" + rsSIHeadtmp!invaddrcode + "'," & _
            "0,0,0,0,0," & _
            "'" + rsSIHeadtmp!TXDTLID + "'," & _
            Str(rsSIHeadtmp!TxDtlPerc) + "," & _
            "'" + Str(rsSIHeadtmp!CreatdDt) + "'," & _
            "'" + rsSIHeadtmp!CreatdBy + "'," & _
            "'" + Str(rsSIHeadtmp!ModifDt) + "'," & _
            "'" + rsSIHeadtmp!ModifBy + "'," & _
            Str(rsSIHeadtmp!DiscPerc) + ",''," + Str(rsSIHeadtmp!lumpsuminvoice) + ","
            TSQL = TSQL & "'" + rsSIHeadtmp!spCurncyID + "',"

            If rsSIHeadtmp!spCurncyID <> gconstGBP Then
                TSQL = TSQL & Str(gcurXCHGRATE) + ","
                TSQL = TSQL & "'" + Str(gdtmEXCHDATE) + "',"
                TSQL = TSQL & "'" + Str(gdtmTIME1) + "',"
                TSQL = TSQL & "'" + gstrExRateType + "',"
                TSQL = TSQL & "'" + Trim(gstrEXGTBLID) + "')"
            Else
                TSQL = TSQL & "0,"
                TSQL = TSQL & "'01/01/1900',"
                TSQL = TSQL & "'01/01/1900',"
                TSQL = TSQL & "'',"
                TSQL = TSQL & "'')"
            End If
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'Recalculate header values for goods invoice header by summing remaining sidettmp lines
        
        ' first calculate sum of the sps for discounted goods sidettmp lines
        ' sidettmp.spdiscvalgbp holds the discount allowed on each detail line
        qsql = "SELECT tminvoiceno,SUM(splinevalgbp) AS TotSubjectToDiscount FROM dbo_sidettmp"
        qsql = qsql & " WHERE tminvoiceno = '" + strOldInvoiceNumber + "'"
        qsql = qsql & " AND ccur(spdiscvalgbp) <> 0 GROUP BY tminvoiceno"
       ' MsgBox QSQL
        Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        curSubjectToDiscount = 0
        If Not (rsTemp.BOF And rsTemp.EOF) Then
         curSubjectToDiscount = rsTemp!TotSubjectToDiscount
        End If
        
        ' now calculate the net value of all goods sidettmp lines for this invoice
        ' and update the siheadtmp record with new Net, VAT, Gross etc
        
        qsql = "SELECT tminvoiceno,SUM(splinevalgbp) AS Sumivval FROM dbo_sidettmp"
        qsql = qsql & " WHERE tminvoiceno = '" + strOldInvoiceNumber + "'"
        qsql = qsql & " GROUP BY tminvoiceno"
        Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If Not (rsTemp.BOF And rsTemp.EOF) Then
            NetV = Format(rsTemp!sumivval, "########0.00")
            
            If rsSIHeadtmp!TMInvoiceDate > DateSerial(2015, 3, 31) Then
                SettleDiscV = 0
            Else
                SettleDiscV = Format((curSubjectToDiscount) * rsSIHeadtmp!DiscPerc / 100, "###.00")
            End If
            TaxV = Format(CCur(NetV - SettleDiscV) * (rsSIHeadtmp!TxDtlPerc / 100), "#########0.00")
            GrossV = Format(CCur(NetV) + CCur(TaxV), "########0.00")
            TSQL = "UPDATE dbo_siheadtmp SET netvalue=" + Format(NetV, "########0.00") + "," & _
                "taxvalue=" + Format(TaxV, "########0.00") + "," & _
                "grossvalue=" + Format(GrossV, "#######0.00") + "," & _
                "nondiscvalue=" + Format(NetV - curSubjectToDiscount, "#########0.00") + " WHERE " & _
                "tminvoiceno='" + strOldInvoiceNumber + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
        
        
        ' Recalculate header values on the pallet invoice header from its detail lines
                
        ' first calculate sum of the sps for discounted sidettmp lines only
        qsql = "SELECT tminvoiceno,SUM(splinevalgbp) AS TotSubjectToDiscount FROM dbo_sidettmp"
        qsql = qsql & " WHERE tminvoiceno = '" + strNewInvoiceNumber + "'"
        qsql = qsql & " AND ccur(spdiscvalgbp) <> 0 GROUP BY TMINVOICENO"
        Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        curSubjectToDiscount = 0
        If Not (rsTemp.BOF And rsTemp.EOF) Then
         curSubjectToDiscount = rsTemp!TotSubjectToDiscount
        End If
        
        ' now calculate the net value of all sidettmp lines for this pallet invoice
        ' using the discount and tax details from the original still in rssiheadtmp
        
        qsql = "SELECT tminvoiceno,SUM(splinevalgbp) AS Sumivval FROM dbo_sidettmp"
        qsql = qsql & " WHERE tminvoiceno = '" + strNewInvoiceNumber + "'"
        qsql = qsql & " GROUP BY tminvoiceno"
        Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If Not (rsTemp.BOF And rsTemp.EOF) Then
            NetV = Format(rsTemp!sumivval, "########0.00")
            If rsSIHeadtmp!TMInvoiceDate > DateSerial(2015, 3, 31) Then
                SettleDiscV = 0
            Else
                SettleDiscV = Format(curSubjectToDiscount * rsSIHeadtmp!DiscPerc / 100, "###.00")
            End If
            TaxV = Format(CCur(NetV - SettleDiscV) * (rsSIHeadtmp!TxDtlPerc / 100), "#########0.00")
            GrossV = Format(CCur(NetV) + CCur(TaxV), "########0.00")
            TSQL = "UPDATE dbo_siheadtmp SET netvalue=" + Format(NetV, "########0.00") + "," & _
                "taxvalue=" + Format(TaxV, "########0.00") + "," & _
                "grossvalue=" + Format(GrossV, "#######0.00") + "," & _
                "nondiscvalue=" + Format(NetV - curSubjectToDiscount, "#########0.00") + " WHERE " & _
                "tminvoiceno='" + strNewInvoiceNumber + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
        
        
Loop_Fail:
        rsPalletInvoices.MoveNext
    Loop
End_Pallets:
End If

' We have split invoices with pallets on into 2 separate invoices.
' Start processing all invoices now as normal so make rssiheadtmp for the second time

txtWork = "Preparing for Posting"
SPInvPost.Refresh

Screen.MousePointer = 11

' Create new snapshot of invoice headers for this branch
qsql = "SELECT * FROM dbo_siheadtmp WHERE branch='" + Trim(gstrBranchNumber) + "' ORDER BY customer,advicenote"
Set rsSIHeadtmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If Not rsSIHeadtmp.BOF And Not rsSIHeadtmp.EOF Then
    rsSIHeadtmp.MoveLast
    rsSIHeadtmp.MoveFirst
Else
    
    MsgBox "Nothing to invoice in branch '" & gstrBranchNumber & "'", vbOKOnly, "Stage 1"
    Screen.MousePointer = 1
    
    Unload SPInvPost
    Exit Sub
End If
        
' Scan and update headers and detail with real invoice numbers starting with branch number

Do While Not rsSIHeadtmp.EOF

Set_Invoice_Number:

    ' store intermal invoice number so we can update SPInvNo in pidet and pidettmp tables
    gstrInternalSPInvoiceno = rsSIHeadtmp!TMInvoiceNo
    
    ' Get next real invoice number and increment
    Call getSysNos("SPIV" & Trim(gstrBranchNumber))
    Call incrementSysNos("SPIV" & Trim(gstrBranchNumber))
    gstrNewInvoiceNumber = Trim(gstrBranchNumber) & rsSysNos!numval
           
    ' check that this invoice number will be unique
    If Not SPInvoiceIsUnique(gstrNewInvoiceNumber) Then GoTo Set_Invoice_Number
    
    ' insert real invoice number into sidettmp
    TSQL = "UPDATE dbo_sidettmp SET tminvoiceno='" & _
    gstrNewInvoiceNumber + "' WHERE tminvoiceno='" & _
    gstrInternalSPInvoiceno + "' AND branch='" + Trim(gstrBranchNumber) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' if there are no detail lines then delete the header and any comments
    If dbCM.RecordsAffected = 0 Then
        TSQL = "DELETE FROM dbo_siheadtmp WHERE tminvoiceno='" + gstrInternalSPInvoiceno + "' AND " & _
            "advicenote='" + rsSIHeadtmp!AdviceNote + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
        TSQL = "DELETE FROM dbo_sidetcmt WHERE TMInvoiceNo='" + gstrInternalSPInvoiceno + "'"
            
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    End If
    
    ' insert real invoice number into siheadtmp
    TSQL = "UPDATE dbo_siheadtmp SET tminvoiceno='" & _
    gstrNewInvoiceNumber + "' WHERE tminvoiceno='" & _
    gstrInternalSPInvoiceno + "' AND branch='" + Trim(gstrBranchNumber) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
     
    ' insert real invoice number into sidetcmt COMMENTS ??
    TSQL = "UPDATE dbo_sidetcmt SET tminvoiceno='" + gstrNewInvoiceNumber + "' WHERE " & _
        "tminvoiceno='" + gstrInternalSPInvoiceno + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' 25/11/2010 insert real invoice number into pidettmp
    TSQL = "UPDATE dbo_pidettmp SET SPInvNo = '" & gstrNewInvoiceNumber & "'"
    TSQL = TSQL & " WHERE SPInvNo = '" & gstrInternalSPInvoiceno & "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' 25/11/2010 insert real invoice number into pidet for rare occasions where BP Batch Posting is run before SP Batch Posting
    TSQL = "UPDATE dbo_pidet SET SPInvNo = '" & gstrNewInvoiceNumber & "'"
    TSQL = TSQL & " WHERE SPInvNo = '" & gstrInternalSPInvoiceno & "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    
    ' update the pending files that are used when posting BP invoices
    ' depends on company
    
    Select Case Trim(gstrCompanyID)
    
    Case "TMB"
    
        ' insert real invoice number into sidetpend
        TSQL = "UPDATE dbo_sidetpend SET tminvoiceno='" & _
        gstrNewInvoiceNumber + "' WHERE advicenote='" & _
        rsSIHeadtmp!AdviceNote + "' AND branch='" + Trim(gstrBranchNumber) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
        ' insert real invoice number into sidetpendhaul
        TSQL = "UPDATE dbo_sidetpendhaul SET tminvoiceno='" & _
        gstrNewInvoiceNumber + "' WHERE advicenote='" & _
        rsSIHeadtmp!AdviceNote + "' AND branch='" + Trim(gstrBranchNumber) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

        ' insert real invoice number into siheadpend
        TSQL = "UPDATE dbo_siheadpend SET tminvoiceno='" & _
        gstrNewInvoiceNumber + "' WHERE advicenote='" & _
        rsSIHeadtmp!AdviceNote + "' AND branch='" + Trim(gstrBranchNumber) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    Case Else
    
        ' Michael Douglas dont currently post BP invoices
    
    End Select
         
    rsSIHeadtmp.MoveNext

Loop

' Get next batch number from sysnos table
Call getSysNos("SPBN" & Trim(gstrBranchNumber))
Call incrementSysNos("SPBN" & Trim(gstrBranchNumber))
gstrBatchNumber = "SPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))

' Put new batch into all siheadtmp records

TSQL = "UPDATE dbo_siheadtmp SET SPBatchNo='" & gstrBatchNumber & "' WHERE branch='" & gstrBranchNumber & "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' Put new batch record into SPBatches table

TSQL = "INSERT INTO dbo_spbatches (spbatchno,batchdate,printed) VALUES ('" & gstrBatchNumber & "','" & Str(Now()) & "',0)"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' siheadtmp and sidettmp tables have now been updated with batch no etc
' so make new header record set for the third time
    
qsql = "SELECT * FROM dbo_siheadtmp WHERE branch='" + Trim(gstrBranchNumber) + "' ORDER BY tminvoiceno"
Set rsSIHeadtmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSIHeadtmp.BOF And rsSIHeadtmp.EOF Then
    MsgBox "Can't find records in table 'Siheadtmp'. Posting Aborted", vbOKOnly, "Stage 2"
    Screen.MousePointer = 1
    
    Unload SPInvPost
    Exit Sub
End If


' STAGE 4
    
' Create Dynamics batch header then all invoices

' from 13/9/2004 create each invoice completely rather than all the headers, then all the ??? etc

With rsSIHeadtmp

.MoveLast
gintNUMOFTRX = .RecordCount ' store for Dynamics batch count
.MoveFirst
gcurBatchTotal = 0

' Create Dynamics batch header

Call createBatchHeader(Now, gconstRMSource, gstrBatchNumber, gconstRMSeries, "LCA", gintNUMOFTRX, gcurBatchTotal)
txtWork = "Created batch header " & Trim(gstrBatchNumber)
SPInvPost.Refresh

' Create each invoice
gintNUMOFTRX = 0

Do While Not .EOF

    txtWork = "Posting - " & Trim(!TMInvoiceNo)
    SPInvPost.Refresh
    curInvoiceNet = 0
    
     
    ' Get Customer's payment term ID to calculate due date for this invoice
        
    Call getCustomer(!customer)
    If rsCustomer.BOF And rsCustomer.EOF Then
        MsgBox "Can't find customer record for '" + !customer + "'. Posting aborted", vbOKOnly, "Stage 4"
        Screen.MousePointer = 1
        Unload Me
        Exit Sub
    End If
                       
    ' Get distinct deal nos for this invoice into rstemp to make up a string
        
    qsql = "SELECT DISTINCT orderno FROM dbo_sidettmp WHERE tminvoiceno='" + rsSIHeadtmp!TMInvoiceNo + "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        
        If rsTemp.EOF And rsTemp.BOF Then
            MsgBox "Can't find any Sidettmp records for invoice no. '" + rsTemp!TMInvoiceNo + "'. Posting Aborted", vbOKOnly, "Stage 4"
            GoTo next_invoice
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
        
    ' now superimpose the Advice Note from the invoice header into the right hand side of the string
        gstrDocnumbr = Left(gstrDocnumbr, (19 - Len(Trim(!AdviceNote))))
        gstrDocnumbr = Trim(gstrDocnumbr) + "/" + Trim(!AdviceNote)
    
    
    ' get the currency record for this header to get CURRNIDX which is used
    ' by all distribution records below, even gbp
    'gstrCURNCYID = "GBP"
    Call getCurrency(!spCurncyID)
    If OK = True Then
        gstrCURNCYID = !spCurncyID
    Else
        MsgBox "Currency Error! Call IT!"
        Exit Sub
    End If
    
    ' The exchange rate was set in siheadtmp!SpExchRate by SPInvMain to the current rate
    ' in Dynamics
    
    wrkXCHGRATE = 1
    If Trim(!spCurncyID) <> gconstGBP Then
        wrkXCHGRATE = !SpExchRate
    End If
    
    ' temporarily set ectrx flag
    
    gintECTRX = 0
    
    ' CALCULATE gcurGBP and curncy variables here once the discount is sorted
    'SANTA STOP HERE
    gcurnetgbp = Format(!netValue / wrkXCHGRATE, "##0.00")
    gcurtaxgbp = Format(!TaxValue / wrkXCHGRATE, "##0.00")
    gcurgrossgbp = Format(!GrossValue / wrkXCHGRATE, "##0.00")
    ' gcurdiscgbp is calculated below when terms are known
    ' last ditch check that the invoice adds up
'    If gcurgrossgbp <> gcurnetgbp + gcurtaxgbp Then
'        MsgBox "Invoice doesnt add up 1"
'        Exit Sub
'    End If
    
    gcurNetCurncy = Format(!netValue, "##0.00")
    gcurTaxCurncy = Format(!TaxValue, "##0.00")
    gcurGrossCurncy = Format(!GrossValue, "##0.00")
    ' gcurdisccurcny is calculated below when terms are known
    ' last ditch check that the invoice adds up
    If gcurGrossCurncy <> gcurNetCurncy + gcurTaxCurncy Then
        MsgBox "Invoice currency doesnt add up"
        Exit Sub
    End If
    
    gdtmTaxDate = !TMInvoiceDate
    ' gdtmduedate is calculated below dependent on terms
    
    ' Get GL Index values from syskeys
    
    'SPLIT NOMINAL CODE HERE ###############################################
    Dim wrkOrderNumber As String
    Dim wrkSalespersonCode As String
    Dim wrkSalesTerritory As String
    Select Case gstrBranchNumber
        Case "37", "42", "44", "47"
            wrkOrderNumber = GetFirstOrderNoFromTempInvoiceSP(Trim(!TMInvoiceNo))
            wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
            wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
            
            If wrkSalesTerritory = "" Then
            MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: SPInvPost.btnPost_Click (1)" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
            wrkSalesTerritory = Trim(rsSIHeadtmp!branch)
            End If
            
        Case Else
            wrkSalesTerritory = gstrBranchNumber
    End Select
    Call getSalesActIndx(wrkSalesTerritory, gdtmTaxDate)   ' sets SalesActIndx
    Call getDebtorActIndx(wrkSalesTerritory, gdtmTaxDate)  ' sets DebtorActIndx
    '#######################################################################
    
    'Call getSalesActIndx(rsSIHeadtmp!branch)   ' sets SalesActIndx
    'Call getDebtorActIndx(rsSIHeadtmp!branch)  ' sets DebtorActIndx
    Call getTaxActIndx(rsSIHeadtmp!TXDTLID)    ' sets glngTaxActIndx and gcurTAXDTLPCT
    If Not OK Then
        MsgBox "Cannot find tax detail " & Trim(!TXDTLID), , "Cannot create invoice " & !TMInvoiceNo
        Exit Sub
    End If
    
    ' set the Debtors Control Account according to currency code
    
    Select Case Trim(!spCurncyID)
    Case "GBP"
        glngDebtorGLIndex = glngGBPDebtorGLIndex
    Case "EUR"
        glngDebtorGLIndex = glngEURDebtorGLIndex
    End Select
    
    '******************************************************************************************
    
    ' CREATE DYNAMICS RECORDS FOR THIS INVOICE
    
    If !netValue > 0 Or !TaxValue > 0 Then GoTo createDynamicsInvoice
    GoTo DynamicsDone
    
createDynamicsInvoice:

    ' We checked RM_Keys_Master when assigning invoices above to ensure that the new invoice number
    ' was unique

    ' Create RM_Keys_Master record for this invoice
    Call createRMKeyMstr(!TMInvoiceNo, gconstRMdtypalInvoice, !customer, !TMInvoiceDate)
    
    ' Create RM_Sales_Work record ( Invoice Master )
    
    If rsSIHeadtmp!DiscPerc > 0 Then
    
        ' use the discount percentage to get the terms ie 3.25% gives 325EOM
        
        qsql = "SELECT pymtrmid FROM sy03300 WHERE dscpctam=" + Str(rsSIHeadtmp!DiscPerc * 100) & _
                " AND disctype=3"
        Set rsDiscountTerms = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsDiscountTerms.EOF And rsDiscountTerms.BOF Then
                MsgBox "Cannot find discount terms for " + Trim(Str(rsSIHeadtmp!DiscPerc)) + "%", vbOKOnly, "Stage 4"
                Exit Sub
        End If
        
        PYMTRMID = rsDiscountTerms!PYMTRMID
        
        ' calculate due date using new terms
        gdtmDueDate = RMDueDate(gdtmTaxDate, PYMTRMID)
' PPD2015
        If rsSIHeadtmp!TMInvoiceDate > DateSerial(2015, 3, 31) Then
            gcurDiscGBP = 0
        Else
            gcurDiscGBP = Format((gcurnetgbp - rsSIHeadtmp!nondiscvalue) * (rsSIHeadtmp!DiscPerc / 100), "#########0.00")
        End If
        gcurDiscCurncy = Format(gcurDiscGBP / wrkXCHGRATE, "##0.00")
        
        Call createRMSalesWork(gconstRMdoctypeInvoice, gconstRMdtypalInvoice, !TMInvoiceNo, !TMInvoiceDate, !spbatchno, !customer, !invaddrcode, "DELIVERED", gstrDocnumbr, !TXDTLID, gcurnetgbp - !nondiscvalue, !nondiscvalue, 0, gcurtaxgbp, 1, gcurgrossgbp, 0, PYMTRMID, gstrCURNCYID, Trim(Format(!DeliveryDate, gconstDDMMYYYY)) & " " & " Delivery Date", gdtmDueDate, gcurDiscGBP, gdtmDueDate, gcurDiscGBP, rsSIHeadtmp!DiscPerc * 100, !DeliveryDate, gintECTRX)
    
    Else
        
        ' Standard Payment terms taken from customer record
        PYMTRMID = rsCustomer!PYMTRMID
        
        ' calculate invoice due date and discount
        gdtmDueDate = RMDueDate(!TMInvoiceDate, PYMTRMID)
        gcurDiscGBP = 0
        gcurDiscCurncy = 0
        
        Call createRMSalesWork(gconstRMdoctypeInvoice, gconstRMdtypalInvoice, !TMInvoiceNo, gdtmTaxDate, !spbatchno, !customer, !invaddrcode, "DELIVERED", gstrDocnumbr, !TXDTLID, gcurnetgbp, 0, 0, gcurtaxgbp, 1, gcurgrossgbp, 0, PYMTRMID, gstrCURNCYID, Trim(Format(!DeliveryDate, gconstDDMMYYYY)) & " " & " Delivery Date", gdtmDueDate, gcurDiscGBP, gdtmDueDate, 0, 0, !DeliveryDate, gintECTRX)
    End If
                        
    'Create records for sales,tax,debtor control distribution
                 
    ' brick and timber set nondiscvalue differently
    ' Here if there is no discount on the invoice nondiscvalue = netvalue
    ' so we need 2 separate creation routines as follows
        
    ' Create the multi-currency record in MC020102 if curncy not GBP
    ' All values are in the currency and NOT in GBP

    If Trim(!spCurncyID) <> gconstGBP Then
      
        Call createRMMultiCurrency(gconstRMdtypalInvoice, !TMInvoiceNo, gdtmTaxDate, !customer, !spCurncyID, DBUser & rev_no, rsCurrency!CURRNIDX, !SPRateType, !SPRateID, !SpExchRate, !SPExchDate, !SPExchTime, !GrossValue, !nondiscvalue, !netValue - !nondiscvalue, !TaxValue, gcurDiscCurncy, 0)
      
    End If
        
    glngSequenceNumber = 0
    If rsSIHeadtmp!DiscPerc > 0 Then
        
        ' This invoice has settlement discount
            
        ' 5/4/2005 next 3 lines commented out.
        ' In timber nondiscvalue is freight on an invoice and is often non-zero
        ' In brick there is no freight equivalent on an order but an order with settlement discount
        ' and one without can be mixed on the same invoice. nondiscvalue is then the goods value of the
        ' latter and the whole thing works OK
        
        
        'If rsSIHeadtmp!nondiscvalue <> 0 Then
        '    MsgBox "Please inform IT", , "Invoice " & Trim(!TMInvoiceNo) & " has discount error 2"
        'End If
                        
        ' post the non discountable amount as sales
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalInvoice, gconstRMdisttypeSales, !customer, gcurnetgbp - !nondiscvalue, 0, gcurNetCurncy - !nondiscvalue, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)
         
        ' Distribution record for the non-discounted amount - currently no record will ever be written here
        ' because discount applies to everything on the invoice
        If !nondiscvalue > 0 Then
            Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalInvoice, gconstRMdisttypeFreight, !customer, !nondiscvalue, 0, !nondiscvalue, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)
        End If
    
        ' Create RM_Tax_Work record
        Call createRMTax(!spbatchno, gconstRMdtypalInvoice, !TMInvoiceNo, !customer, !TXDTLID, glngTaxActIndx, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, gcurDiscGBP, gcurDiscCurncy, rsCurrency!CURRNIDX)
    
    Else
        
        ' Invoice with no discount
        
        If rsSIHeadtmp!netValue <> rsSIHeadtmp!nondiscvalue Then
            MsgBox "Please inform IT", , "Invoice " & Trim(!TMInvoiceNo) & " has discount error 1"
        End If
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalInvoice, 9, !customer, gcurnetgbp, 0, gcurNetCurncy, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)
    
        ' Create RM_Tax_Work record
        Call createRMTax(!spbatchno, gconstRMdtypalInvoice, !TMInvoiceNo, !customer, !TXDTLID, glngTaxActIndx, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, 0, 0, rsCurrency!CURRNIDX)
    
    End If
         
    ' VAT distribution
    If !TaxValue > 0 Then
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalInvoice, gconstRMdisttypeTaxes, !customer, gcurtaxgbp, 0, gcurTaxCurncy, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngTaxActIndx)
    End If
            
    ' Debtors control  distribution
    Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalInvoice, gconstRMdisttypeDebtors, !customer, 0, gcurgrossgbp - gcurDiscGBP, 0, gcurGrossCurncy - gcurDiscCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngDebtorGLIndex) 'DebtorActIndx)
                 
    ' Discount distribution
    If gcurDiscGBP > 0 Then
        Call createRMDistribution(!TMInvoiceNo, gconstRMdtypalInvoice, gconstRMdisttypeInvoiceDiscount, !customer, 0, gcurDiscGBP, 0, gcurDiscCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngDebtorGLIndex) 'DebtorActIndx)
    End If
                    
DynamicsDone:
    
'***********************************************************************************************
    
' now get all the detail lines for this header
    
    qsql = "SELECT * FROM dbo_siDettmp WHERE tminvoiceno='" & Trim(!TMInvoiceNo) & "' ORDER BY tminvoiceno,seqno "
    Set rsSIDettmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If (rsSIDettmp.BOF And rsSIDettmp.EOF) Then
        
    Else
        rsSIDettmp.MoveLast
        rsSIDettmp.MoveFirst
    End If
        
' process all detail lines for this invoice
        
    Do Until rsSIDettmp.EOF
    
            ' add detail line net into invoice total
            curInvoiceNet = curInvoiceNet + rsSIDettmp!SPLineValGBP
    
            ' set gintSalesSplit (% to salesperson1)
            ' setSalesSplit calls getOrderHeader so Header is in rsSopHeader
            Call setSalesSplit(Trim(rsSIDettmp!Orderno))
            
            ' set suppress flag off in this order header
            Call setSuppressOff(rsSIDettmp!Orderno)
                        
            ' If pallet type line and advice ends /P,
            ' omit the /P from the trnlogsp advice note number
            gstrAdviceNote = rsSIDettmp!AdviceNote
            If Trim(rsSIDettmp!analysiscode) = Trim(gconstZPALLETS) Then
                intAdvLen = Len(Trim(rsSIDettmp!AdviceNote))
                If Trim(Mid(rsSIDettmp!AdviceNote, intAdvLen - 1)) = "/P" Then
                    gstrAdviceNote = Mid(rsSIDettmp!AdviceNote, 1, intAdvLen - 2)
                End If
            End If
            
commissions:

            ' *1003* if an agent or licence fee payable then increase the theoretical BP for the line before trnlogsp is created
            ' and also create a record in BPExpectedFromAgent
            
            Call getOrderLineByLine(rsSIDettmp!Orderno, rsSIDettmp!Line)
            If Not OK Then
                MsgBox rsSIDettmp!TMInvoiceNo & " " & rsSIDettmp!seqno, , "Cant find sop line, please note this message"
                Printer.Print rsSIDettmp!TMInvoiceNo & " " & rsSIDettmp!seqno & " Cant find sop line, please note this message"
                End
            End If
            
           
    With rsSIDettmp
            
            ' Does a licence fee apply for this line ?
            
            gcurLicense = 0
            If Trim(rsSopLine!LicenseSupplierCode) = "NONE" Then GoTo licence_done
            
            ' calculate licence fee
            
            gcurLicense = Format(price(!qty, CDbl(rsSopLine!LicenseGBP), Trim(rsSopLine!LicensePer)), "#########0.00")
            
                        
licence_done:
            
            ' Does an agent fee apply to this line ?
            
            gcurAgent = 0
            If Trim(rsSopHeadeR!Agent) = "NONE" Then GoTo agent_done
            
            ' calculate agent fee
                       
            gcurAgent = Format(price(!qty, CDbl(rsSopLine!AgentGBP), Trim(rsSopLine!AgentPer)), "#########0.00")
            
agent_done:
            ' Add license and agents commissions to the theoretical BP
            
            curTheoBPIncludingAgents = rsSIDettmp!BPTheoLineValGBP + gcurAgent + gcurLicense
            
            If gcurLicense <> 0 Then
                Call createAgentBPExpected(rsSopLine!LicenseSupplierCode, rsSIHeadtmp!TMInvoiceDate, rsSIHeadtmp!DeliveryDate, !TMInvoiceNo, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, !seqno, !customer, rsSopHeadeR!Supplier, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, !SPGBP, !SPordercurncyID, !SPEUR, !Per, !qty, curTheoBPIncludingAgents, rsSopLine!LicenseGBP, rsSopLine!LicenseOrderCurncyID, rsSopLine!LicenseEUR, rsSopLine!LicensePer, gcurLicense, !SPLineValGBP, !splinevalcurn, !SPLineValEUR, !SPdisc, !SPDiscValGBP, !spdiscvalcurn, !spDiscValEUR, !spcurrency, 1, !DorE, "", "", !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, !shipmthd, !OriginCountry, !VehicleType, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, DBUser, 0)
            End If
            
            If gcurAgent <> 0 Then
                Call createAgentBPExpected(rsSopHeadeR!Agent, rsSIHeadtmp!TMInvoiceDate, rsSIHeadtmp!DeliveryDate, !TMInvoiceNo, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, !seqno, !customer, rsSopHeadeR!Supplier, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, !SPGBP, !SPordercurncyID, !SPEUR, !Per, !qty, curTheoBPIncludingAgents, rsSopLine!AgentGBP, rsSopLine!AgentOrderCurncyID, rsSopLine!AgentEUR, rsSopLine!AgentPer, gcurAgent, !SPLineValGBP, !splinevalcurn, !SPLineValEUR, !SPdisc, !SPDiscValGBP, !spdiscvalcurn, !spDiscValEUR, !spcurrency, 1, !DorE, "", "", !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, !shipmthd, !OriginCountry, !VehicleType, rsSopHeadeR!Salessplit, rsSopHeadeR!Salessplit2, DBUser, 0)
            End If
            
            ' all subsequent records still need to be modified for multicurrency
            
            ' changed 25/4/07 so that initials of person creating the invoicing and date/time
            ' stamp are passed thru to trnlogsp. Allows "EDI" to be traced

            ' 23/11/07 started createtrnlogsp1
            
            'Call createTrnLogSP1(gintSalesSplit, !Branch, !OrderType, !TMInvoiceNo, rsSIHeadtmp!TMInvoiceDate)
        
                        
            Dim TempInvoiceNumber As String
            Dim TempCustBO As String
            Dim TempCustSC As String
            Dim TempContO As String
            Dim TempContA As String
            Dim TempContBO As String
            Dim TempContSC As String
            Dim TempDelAddrCode As String
            Call NewDataForTrnlogsp(Trim(!Orderno), Trim(Str(!Line)), TempCustBO, TempCustSC, TempContO, TempContA, TempContBO, TempContSC, TempDelAddrCode)
trnlogsp:
            'NEW TRNLOGSP FIELDS
            TSQL = "INSERT INTO dbo_trnlogsp (Salessplit,Salessplit2,Branch,OrderType,TMInvoiceNo,TMInvoiceDate,"
            TSQL = TSQL & "DeliveryDate,AdviceNote,OrderNo,Line,Rev,"
            TSQL = TSQL & "Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,"
            TSQL = TSQL & "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard,"
            
            TSQL = TSQL & "CustomerBuyingOffice,CustomerSupplyChain,ContractorOriginal,ContractorAmended,ContractorBuyingOffice,ContractorSupplyChain,DelAddrCode,"
            TSQL = TSQL & "Prodcode,SizeShape,AnalysisCode,Desc1,Desc2,"
            TSQL = TSQL & "Desc3,SPGBP,SPOrderCurncyID,SPEUR,Per,"
            TSQL = TSQL & "Qty,BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,"
            TSQL = TSQL & "SPDisc,SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,SPCurrency,"
            TSQL = TSQL & "GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,BuyersOrderLine,"
            TSQL = TSQL & "SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,"
            TSQL = TSQL & "WeightInKG,ShipMthd,OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,"
            TSQL = TSQL & "ModifBy,CreditReason,CreditTMInvoiceNo,DynBchNum) VALUES ("
            
            TSQL = TSQL & Str(gintSalesSplit) & ","
            TSQL = TSQL & Str(gintSalesSplit2) & ","
            TSQL = TSQL & "'" & Trim(!branch) & "',"
            TSQL = TSQL & "'" & Trim(!OrderType) & "',"
            TSQL = TSQL & "'" & Trim(!TMInvoiceNo) & "',"
            TSQL = TSQL & "'" & Str(rsSIHeadtmp!TMInvoiceDate) & "',"
            
            TSQL = TSQL & "'" & Str(rsSIHeadtmp!DeliveryDate) & "',"
            TSQL = TSQL & "'" & Trim(!AdviceNote) & "',"
            TSQL = TSQL & "'" & Trim(!Orderno) & "',"
            TSQL = TSQL & Trim(Str(!Line)) & ","
            TSQL = TSQL & "'" & Trim(!Rev) & "',"
            
            TSQL = TSQL & Str(!coff_no) & ","
            TSQL = TSQL & !COFF_Suffix & ","
            TSQL = TSQL & rsSIDettmp!seqno & ","
            TSQL = TSQL & "1,"                                          ' trxtype =1 for invoice
            TSQL = TSQL & "'" & !customer & "',"
            
            TSQL = TSQL & "'" & !customer & "',"
            TSQL = TSQL & "'" & !Supplier & "',"
            TSQL = TSQL & "'" & !Supplier & "',"
            TSQL = TSQL & "'" & !works & "',"
            TSQL = TSQL & !TMBRickYard & ","                            ' tmbrickyard flag
            
            
            TSQL = TSQL & "'" & TempCustBO & "',"
            TSQL = TSQL & "'" & TempCustSC & "',"
            TSQL = TSQL & "'" & TempContO & "',"
            TSQL = TSQL & "'" & TempContA & "',"
            TSQL = TSQL & "'" & TempContBO & "',"
            TSQL = TSQL & "'" & TempContSC & "',"
            TSQL = TSQL & "'" & TempDelAddrCode & "',"
            
            TSQL = TSQL & "'" + IIf(IsNull(!prodcode), "", Trim(!prodcode)) + "',"
            TSQL = TSQL & "'" + IIf(IsNull(!sizeshape), "", Trim(!sizeshape)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!analysiscode), "", Trim(rsSIDettmp!analysiscode)) + "'," & _
            """" + IIf(IsNull(rsSIDettmp!Desc1), "", Trim(rsSIDettmp!Desc1)) + """" + "," & _
            "'" + IIf(IsNull(rsSIDettmp!Desc2), "", Trim(rsSIDettmp!Desc2)) + "',"
            
            TSQL = TSQL & "'" + IIf(IsNull(rsSIDettmp!Desc3), "", Trim(rsSIDettmp!Desc3)) + "'," & _
            Format(rsSIDettmp!SPGBP, "#########0.00") + "," & _
            Format(rsSIDettmp!SPordercurncyID, "#########0.00") + "," & _
            Format(rsSIDettmp!SPEUR, "#########0.00") + "," & _
            "'" + Trim(rsSIDettmp!Per) + "',"
            
            TSQL = TSQL & Format(rsSIDettmp!qty, "########0.000") + "," & _
            Format(curTheoBPIncludingAgents, "#########0.00") + "," & _
            Format(rsSIDettmp!SPLineValGBP, "#########0.00") + "," & _
            Format(rsSIDettmp!splinevalcurn, "#########0.00") + "," & _
            Format(rsSIDettmp!SPLineValEUR, "#########0.00") + ","
            
            TSQL = TSQL & IIf(IsNull(rsSIDettmp!SPdisc), 0, Format(rsSIDettmp!SPdisc, "######0.00")) + "," & _
            Format(rsSIDettmp!SPDiscValGBP, "#########0.00") + "," & _
            Format(rsSIDettmp!spdiscvalcurn, "#########0.00") + "," & _
            Format(rsSIDettmp!spDiscValEUR, "#########0.00") + "," & _
            "'" + IIf(IsNull(rsSIDettmp!spcurrency), "", Trim(rsSIDettmp!spcurrency)) + "',"
            
            TSQL = TSQL & Trim(Str(rsSIDettmp!Goodsmoved)) + "," & _
            "'" + Trim(rsSIDettmp!DorE) + "',"
            TSQL = TSQL + "'" + IIf(IsNull(rsSIDettmp!Plot), "", Trim(rsSIDettmp!Plot)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!LiftStage), "", Trim(rsSIDettmp!LiftStage)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!BuyersOrder), "", Trim(rsSIDettmp!BuyersOrder)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!BuyersOrderLine), "", Trim(rsSIDettmp!BuyersOrderLine)) + "',"

            TSQL = TSQL & "'" + IIf(IsNull(rsSIDettmp!Salesperson1), "", Trim(rsSIDettmp!Salesperson1)) + "',"
            TSQL = TSQL & "'" + IIf(IsNull(rsSIDettmp!Salesperson2), "", Trim(rsSIDettmp!Salesperson2)) + "',"
            TSQL = TSQL & "'" + IIf(IsNull(rsSIDettmp!Salesperson3), "", Trim(rsSIDettmp!Salesperson3)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!TMSpecifier), "", Trim(rsSIDettmp!TMSpecifier)) + "'," & _
            Format(rsSIDettmp!weightinkg, "#######0.00") + "," & _
            "'" + IIf(IsNull(rsSIDettmp!shipmthd), "", Trim(rsSIDettmp!shipmthd)) + "',"
            
            TSQL = TSQL & "'" + IIf(IsNull(rsSIDettmp!OriginCountry), "", Trim(rsSIDettmp!OriginCountry)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!VehicleType), "", Trim(rsSIDettmp!VehicleType)) + "'," & _
            "'" + Str(rsSIDettmp!CreatdDt) + "'," & _
            "'" + Trim(rsSIDettmp!CreatdBy) + "'," & _
            "'" + Str(Now()) + "',"
            
            TSQL = TSQL & "'" + Trim(DBUser) + "',"
            TSQL = TSQL & "0,"
            TSQL = TSQL & "'',"
            TSQL = TSQL & "'" + Trim(gstrBatchNumber) + "')"
            
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
        End With ' rsSIDettmp now reverts to rssiheadtmp
                        
            ' If cash sale from a yard then there is no Call-Off to Update
            
            gboolTillSale = False
            If Trim(!customer) = "CASHSL0001" Then
                gboolTillSale = True
                GoTo next_sidettmp
            End If
            
            'Check to see if this call off line should be marked as delivered
            COFFDelivered = isCOFFDelivered(Trim(rsSIDettmp!Orderno), rsSIDettmp!coff_no, rsSIDettmp!COFF_Suffix, rsSIDettmp!seqno)
            
            ' SOP sale - update coff_line and coff_header tables
            qsql = "SELECT * FROM dbo_coff_line WHERE " & _
                "coff_no=" + Str(rsSIDettmp!coff_no) + " AND " & _
                "coff_suffix=" + Trim(Str(rsSIDettmp!COFF_Suffix)) + " AND " & _
                "branch='" + gstrBranchNumber + "'"
            Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsCoffLine.BOF And rsCoffLine.EOF Then
            Else
                If rsCoffLine!invoiced = 0 Then
                
                    'This is the first invoice for this coff_line
                    
                    TSQL = "UPDATE dbo_coff_line SET recordchanged=2,invoiced=-1,qty_invoiced=" + Str(rsSIDettmp!qty) & _
                    ",first_invoice='" + Trim(rsSIDettmp!TMInvoiceNo) + "'," & _
                    "invoice_line_sp=" + Format(rsSIDettmp!SPLineValGBP, "########0.00") + "," & _
                    "inv_date='" + Str(rsSIHeadtmp!TMInvoiceDate) + "'," & _
                    "invoiced_by='" + DBUser + "'," & _
                    "advice='" + rsSIDettmp!AdviceNote + "'," & _
                    "complete=" + IIf(rsSIDettmp!Completed = 1, "1,", "0,") & _
                    "Delivered=" + IIf(COFFDelivered = True, "1,", "0,") & _
                    "modifdt='" + Str(Now()) + "'," & _
                    "price_per='" + Trim(rsSIDettmp!Per) + "'," & _
                    "invoice_unit_sp=" + Format(rsSIDettmp!SPGBP, "########0.00") + "," & _
                    "del_date='" + Str(rsSIHeadtmp!DeliveryDate) + "'," & _
                    "vat_code='" + Str(rsSIHeadtmp!TxDtlPerc * 100) + "'," & _
                    "plot='" + IIf(IsNull(rsSIDettmp!Plot), "", rsSIDettmp!Plot) + "'," & _
                    "stage='" + IIf(IsNull(rsSIDettmp!LiftStage), "", rsSIDettmp!LiftStage) + "'" & _
                    " WHERE coff_no=" + Trim(Str(rsSIDettmp!coff_no)) + " AND " & _
                    "coff_suffix=" + Trim(Str(rsSIDettmp!COFF_Suffix)) + " AND " & _
                    "branch='" + gstrBranchNumber + "'"
                    '"Delivered='0'"
                    'NEW DELIVERED FLAG
                    
                Else
                
                    'This is a subsequent invoice for this coff_line
                    
                    ' add 22/6/99 to correct null values error
                    'newqty = CCur(rsCoffLine!qty_invoiced) + CCur(rsSIDettmp!qty)
                    If IsNull(rsCoffLine!qty_invoiced) Then
                      newqty = CCur(rsSIDettmp!qty)
                    Else
                      newqty = CCur(rsCoffLine!qty_invoiced) + CCur(rsSIDettmp!qty)
                    End If
                    If IsNull(rsCoffLine!invoice_line_sp) Then
                      newval = CCur(rsSIDettmp!SPLineValGBP)
                    Else
                      newval = CCur(rsCoffLine!invoice_line_sp) + CCur(rsSIDettmp!SPLineValGBP)
                    End If
                    
                        
                    ' now update completed status on the coff_line
                    
                    TSQL = "UPDATE dbo_coff_line SET recordchanged=2,qty_invoiced=" + Str(newqty) + ","
                    TSQL = TSQL & " modifdt='" + Str(Now()) + "',"
                    TSQL = TSQL & " invoice_line_sp=" + Str(newval) + ","
                    TSQL = TSQL & " complete = " + IIf(rsSIDettmp!Completed <> 0, "1", "0") & ","
                    TSQL = TSQL & " Delivered = " + IIf(COFFDelivered = True, "1", "0") & ","
                    TSQL = TSQL & " first_invoice='" + Trim(rsSIDettmp!TMInvoiceNo) + "'"
                    With rsCoffLine
                        'TSQL = TSQL & ",vat_code='" + Str(rsSIHeadtmp!TxDtlPerc * 100) + "'"
                        If IsNull(rsCoffLine!vat_code) Then TSQL = TSQL & ",vat_code='" + Str(rsSIHeadtmp!TxDtlPerc * 100) + "'"
                        'TSQL = TSQL & ",inv_date='" + Str(rsSIHeadtmp!TMInvoiceDate) + "'"
                        If IsNull(!inv_date) Then TSQL = TSQL & ",inv_date='" + Str(rsSIHeadtmp!TMInvoiceDate) + "'"
                        'TSQL = TSQL & ",del_date='" + Str(rsSIHeadtmp!DeliveryDate) + "'"
                        If IsNull(!del_date) Then TSQL = TSQL & ",del_date='" + Str(rsSIHeadtmp!DeliveryDate) + "'"
                        'TSQL = TSQL & ",invoiced_by='" + DBUser + "'"
                        If IsNull(!invoiced_by) Then TSQL = TSQL & ",invoiced_by='" + DBUser + "'"
                        'TSQL = TSQL & ",advice='" + rsSIDettmp!AdviceNote + "'"
                        If IsNull(!Advice) Then TSQL = TSQL & ",advice='" + rsSIDettmp!AdviceNote + "'"
                        'TSQL = TSQL & ",invoice_unit_sp=" + Format(rsSIDettmp!SPGBP, "########0.00")
                        If IsNull(!invoice_unit_sp) Then TSQL = TSQL & ",invoice_unit_sp=" + Format(rsSIDettmp!SPGBP, "########0.00")
                        'TSQL = TSQL & ",price_per='" + Trim(rsSIDettmp!Per) + "'"
                        If IsNull(!price_per) Then TSQL = TSQL & ",price_per='" + Trim(rsSIDettmp!Per) + "'"
                    End With
                    TSQL = TSQL & " WHERE coff_no=" + Str(rsSIDettmp!coff_no)
                    TSQL = TSQL & " AND coff_suffix=" + Trim(Str(rsSIDettmp!COFF_Suffix))
                    TSQL = TSQL & " AND branch='" + gstrBranchNumber + "'"
                    
                    'NEW DELIVERED FLAG
                    'TSQL = TSQL & " Delivered='0'"
                    
                                    
                End If
                'MsgBox TSQL
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            
            ' Check if any incomplete coff_lines exist for the coff_header.
            ' If not, then mark the coff_header as complete
            
            qsql = "SELECT branch FROM dbo_coff_line WHERE branch='" + gstrBranchNumber + "' AND " & _
            "coff_no=" + Str(rsSIDettmp!coff_no) + " AND " & _
            "complete=0"
            Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsCoffLine.BOF And rsCoffLine.EOF Then
                'There aren't any incomplete coff_lines, so set coff_header to complete too
                TSQL = "UPDATE dbo_coff_header SET recordchanged=2,complete=-1,modifdt='" + Str(Now()) + "' WHERE " & _
                "branch='" + gstrBranchNumber + "' AND coff_no=" + Str(rsSIDettmp!coff_no)
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            
next_sidettmp:
    
    rsSIDettmp.MoveNext
    Loop

    '**********************************************************************
    
    ' last chance to check that the invoice adds up !
    
    If gcurnetgbp <> Format(curInvoiceNet, "#0.00") Then
        MsgBox "Invoice " & !TMInvoiceNo & " doesnt add up", vbCritical, "Processing halted - error 1"
        ' delete the invoice from Dynamics, trnlogsp records and manually adjust the coff-lines records
        MsgBox "Delete the invoice from batch " & Trim(gstrBatchNumber) & " and from trnlogsp and coff_lines"
        GoTo prog_term
    End If
            
    ' add header amount into batch total
    ' add to invoice count for updating batch header
    gintNUMOFTRX = gintNUMOFTRX + 1
    gcurBatchTotal = gcurBatchTotal + gcurgrossgbp
    
    ' Copy invoice header from siheadtmp table to permanent table sihead
    
    If gboolTillSale Then
    
        ' dont produce a paper copy as till receipt was given to collector of goods
    
    Else

        TSQL = "INSERT INTO dbo_sihead SELECT * FROM dbo_siheadtmp WHERE branch='" & gstrBranchNumber & "'"
        TSQL = TSQL & " AND TMINVOICENO = '" & !TMInvoiceNo & "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
        ' Copy invoice detail from sidettmp table to permanent table sidet
    
        TSQL = "INSERT INTO dbo_sidet SELECT * FROM dbo_sidettmp WHERE branch='" & gstrBranchNumber & "'"
        TSQL = TSQL & " AND TMINVOICENO = '" & !TMInvoiceNo & "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
    End If
        
delete_invoice:
        
    ' Delete this header from siheadtmp
    TSQL = "DELETE * FROM dbo_siheadtmp WHERE branch='" & gstrBranchNumber & "'"
    TSQL = TSQL & " AND TMINVOICENO = '" & !TMInvoiceNo & "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Delete the lines from sidettmp
    TSQL = "DELETE * FROM dbo_sidettmp WHERE branch ='" & gstrBranchNumber & "'"
    TSQL = TSQL & " AND TMINVOICENO = '" & !TMInvoiceNo & "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' get next invoice from rssiheadtmp

next_invoice:

' let it all catch up before we move on
    DoEvents
    
    Dim rsCreditControlNotes As Recordset
    Dim TempTO As String
    Dim TempCC As String
    Dim TempBC As String
    Dim TempBody As String
    If rsCustomer!HOLD <> 0 Then
    qsql = "SELECT TOP 5 TXTFIELD FROM NCCC1230"
    qsql = qsql & " WHERE CUSTNMBR = '" & Trim(!customer) & "'"
    qsql = qsql & " ORDER BY NC_Created_Date DESC"
    
    Set rsCreditControlNotes = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        Select Case Trim(gstrBranchNumber)
            Case "12", "14", "30", "32"
                TempTO = "emmapartridge@taylor.maxwell.co.uk" 'paulmears@taylor.maxwell.co.uk
                TempCC = "robertguilfoyle@taylor.maxwell.co.uk"
            Case "47", "31", "37", "21", "22", "17", "52"
                TempTO = "emmapartridge@taylor.maxwell.co.uk" '"martinrudge@taylor.maxwell.co.uk"
                TempCC = "robertguilfoyle@taylor.maxwell.co.uk"
            Case "42", "51", "44", "25", "29", "15", "18"
                TempTO = "emmapartridge@taylor.maxwell.co.uk" '"colinmcmillan@taylor.maxwell.co.uk"
                TempCC = "robertguilfoyle@taylor.maxwell.co.uk"
            Case "40"
                TempTO = "emmapartridge@taylor.maxwell.co.uk" '"colinmcmillan@taylor.maxwell.co.uk"
                TempCC = "robertguilfoyle@taylor.maxwell.co.uk"
            Case Else
                TempTO = "emmapartridge@taylor.maxwell.co.uk"
                TempCC = "robertguilfoyle@taylor.maxwell.co.uk"
        End Select
    TempBody = "THIS IS AN AUTOMATED EMAIL <br> <br> <br> The following invoice has just been created for a customer currently on STOP! <br> <br> Invoice: " & Trim(!TMInvoiceNo) & " <br> Customer: " & Trim(!customer) & " <br> Delivery Date: " & Format(!DeliveryDate, "DD/MM/YYYY") & " <br> Value: " & Format(!netValue, "£#,###0.00")
    If Not rsCreditControlNotes.EOF And Not rsCreditControlNotes.BOF Then
    TempBody = TempBody & "<br> <br> Last 5 credit control notes (most recent on top):"
    Do While Not rsCreditControlNotes.EOF
    TempBody = TempBody & "<br> <br>" & Trim(rsCreditControlNotes!TXTFIELD)
    rsCreditControlNotes.MoveNext
    Loop
    End If
    Set rsCreditControlNotes = Nothing
    Call SendSafeEmail(TempTO, TempCC, TempBC, "NEW Invoice For Customer On STOP!", TempBody, "", "", "SEND", False)
    'MsgBox "CUSTOMER ON STOP!" & Chr(10) & Chr(10) & "Invoice " & Trim(!TMInvoiceNo) & " has been posted for " & Trim(!customer) & " who are currently on STOP!" & Chr(10) & Chr(10) & "An email has automatically been sent to the relevant regional Director, please check the details in your Outlook 'Sent Items'.", vbCritical, "Please note...."
    End If
    
    rsSIHeadtmp.MoveNext
Loop

End With ' rsSIHeadtmp

prog_term:
    
' Update the batch header created above with batch total
Call updateBatchHeader(gconstRMSource, gstrBatchNumber, gintNUMOFTRX, gcurBatchTotal)

MsgBox gintNUMOFTRX & " Invoices Posted in batch:" + Trim(gstrBatchNumber), vbOKOnly, "Processing complete"
btnPost.Enabled = True
Screen.MousePointer = 1
Unload SPInvPost

End Sub

Private Sub cmdMissingBatch_Click()
Dim batchno As String
Dim newqty As Currency
Dim newval As Currency
Dim SettleDiscV As Currency, SubjectToDiscount As Currency
btnPost.Enabled = False
Dim invno_start, invno_end, invno_current, inv_cnt
Dim excludestring As String, rsPalletInvoices As Recordset, OldIvNo As String, NewIvNo As String, NewAdv As String
Dim NetV As Currency, TaxV As Currency, GrossV As Currency
Dim TrnLogAdvicenote As String, AdvLen As Integer
Dim lastprodcode

Screen.MousePointer = 11

       
' sihead and sidetp tables will be used

'*******************************************************
' put batch number on next line
'*******************************************************
batchno = "SPB43/1126"
qsql = "SELECT * FROM dbo_sihead WHERE SPBatchNo = '" & batchno & "' ORDER BY tminvoiceno"
Set rsSIHeadtmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSIHeadtmp.BOF And rsSIHeadtmp.EOF Then
  MsgBox "Can't find records in table 'Sihead'. Posting Aborted", vbOKOnly, "Stage 2"
  Screen.MousePointer = 1
  Unload SPInvPost
  Exit Sub
End If
    
rsSIHeadtmp.MoveLast
rsSIHeadtmp.MoveFirst
If MsgBox(rsSIHeadtmp.RecordCount & " records found", vbOKCancel, "Batch " & batchno) = vbCancel Then
  Screen.MousePointer = 1
  Unload SPInvPost
  Exit Sub
End If

' loop posts each invoice to trnlogsp data warehouse

Do While Not rsSIHeadtmp.EOF

    txtWork = "Posting to Data Warehouse : - " + Trim(rsSIHeadtmp!TMInvoiceNo)
    SPInvPost.Refresh
    
' get the detail lines for this invoice

    
    Set rsSIDettmp = Nothing
    qsql = "SELECT * FROM dbo_sidet WHERE TMINVOICENO = '" & rsSIHeadtmp!TMInvoiceNo & "' ORDER BY tminvoiceno,seqno"
    Set rsSIDettmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSIDettmp.BOF And rsSIDettmp.EOF Then
        MsgBox "Can't find records in table 'Sidet'. Posting Aborted", vbOKOnly, "Posting problem"
        Screen.MousePointer = 1
        Unload SPInvPost
        Exit Sub
    End If
    rsSIDettmp.MoveLast
    rsSIDettmp.MoveFirst
 '   MsgBox rsSIDettmp.RecordCount, , "detail lines for invoice " & rsSIHeadtmp!tminvoiceno
        
    Do While Not rsSIDettmp.EOF
    
    
            ' set gintSalesSplit (% to salesperson1)
            Call setSalesSplit(Trim(rsSIDettmp!Orderno))
                        
            TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsSIDettmp!Orderno) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
            '15/7/99 DS BINV157 - If pallet type line and advice ends /P,
            'omit the /P from the trnlogsp advice note number
            If Trim(rsSIDettmp!analysiscode) = Trim(gconstZPALLETS) Then
                AdvLen = Len(Trim(rsSIDettmp!AdviceNote))
                If Trim(Mid(rsSIDettmp!AdviceNote, AdvLen - 1)) = "/P" Then
                    TrnLogAdvicenote = Mid(rsSIDettmp!AdviceNote, 1, AdvLen - 2)
                Else
                    TrnLogAdvicenote = rsSIDettmp!AdviceNote
                End If
            Else
                TrnLogAdvicenote = rsSIDettmp!AdviceNote
            End If
        
            Dim TempInvoiceNumber As String
            Dim TempCustBO As String
            Dim TempCustSC As String
            Dim TempContO As String
            Dim TempContA As String
            Dim TempContBO As String
            Dim TempContSC As String
            Dim TempDelAddrCode As String
            Call NewDataForTrnlogsp(Trim(rsSIDettmp!Orderno), Trim(Str(rsSIDettmp!Line)), TempCustBO, TempCustSC, TempContO, TempContA, TempContBO, TempContSC, TempDelAddrCode)
        
            'NEW TRNLOGSP FIELDS
            TSQL = "INSERT INTO dbo_trnlogsp (Salessplit,Salessplit2,Branch,OrderType,TMInvoiceNo,TMInvoiceDate" & _
            ",DeliveryDate,AdviceNote,OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType," & _
            "CustomerCodeOriginal,CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended" & _
            ",CustomerBuyingOffice,CustomerSupplyChain,ContractorOriginal,ContractorAmended,ContractorBuyingOffice,ContractorSupplyChain,DelAddrCode" & _
            ",Works,TMBrickYard,Prodcode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP" & _
            ",SPOrderCurncyID,SPEUR,Per,Qty,BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn" & _
            ",SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,SPCurrency," & _
            "GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier" & _
            ",WeightInKG,ShipMthd,OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt," & _
            "ModifBy,DynBchNum) VALUES ("                                                   'wtf
            TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + ",'" + Trim(rsSIDettmp!branch) + "'," & _
            "'" + Trim(rsSIDettmp!OrderType) + "'," & _
            "'" + Trim(rsSIDettmp!TMInvoiceNo) + "'," & _
            "'" + Str(rsSIHeadtmp!TMInvoiceDate) + "'," & _
            "'" + Str(rsSIHeadtmp!DeliveryDate) + "'," & _
            "'" + Trim(rsSIDettmp!AdviceNote) + "'," & _
            "'" + Trim(rsSIDettmp!Orderno) + "'," & _
            Trim(Str(rsSIDettmp!Line)) + "," & _
            "'" + Trim(rsSIDettmp!Rev) + "'," & _
            Str(rsSIDettmp!coff_no) + "," & _
            Trim(Str(rsSIDettmp!COFF_Suffix)) + "," & _
            Trim(Str(rsSIDettmp!seqno)) + "," & _
            "1," & _
            "'" + Trim(rsSIDettmp!customer) + "'," & _
            "'" + Trim(rsSIDettmp!customer) + "'," & _
            "'" + Trim(rsSIDettmp!Supplier) + "'," & _
            "'" + Trim(rsSIDettmp!Supplier) + "'," & _
            "'" + TempCustBO + "'," & _
            "'" + TempCustSC + "'," & _
            "'" + TempContO + "'," & _
            "'" + TempContA + "'," & _
            "'" + TempContBO + "'," & _
            "'" + TempContSC + "'," & _
            "'" + TempDelAddrCode + "',"
            TSQL = TSQL + "'" + Trim(rsSIDettmp!works) + "'," & _
            Trim(Str(rsSIDettmp!TMBRickYard)) + "," & _
            "'" + IIf(IsNull(rsSIDettmp!prodcode), "", Trim(rsSIDettmp!prodcode)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!sizeshape), "", Trim(rsSIDettmp!sizeshape)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!analysiscode), "", Trim(rsSIDettmp!analysiscode)) + "'," & _
            """" + IIf(IsNull(rsSIDettmp!Desc1), "", Trim(rsSIDettmp!Desc1)) + """" + "," & _
            "'" + IIf(IsNull(rsSIDettmp!Desc2), "", Trim(rsSIDettmp!Desc2)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!Desc3), "", Trim(rsSIDettmp!Desc3)) + "'," & _
            Format(rsSIDettmp!SPGBP, "#########0.00") + "," & _
            Format(rsSIDettmp!SPordercurncyID, "#########0.00") + "," & _
            Format(rsSIDettmp!SPEUR, "#########0.00") + "," & _
            "'" + Trim(rsSIDettmp!Per) + "'," & _
            Format(rsSIDettmp!qty, "########0.000") + "," & _
            Format(rsSIDettmp!BPTheoLineValGBP, "#########0.00") + "," & _
            Format(rsSIDettmp!SPLineValGBP, "#########0.00") + "," & _
            Format(rsSIDettmp!splinevalcurn, "#########0.00") + "," & _
            Format(rsSIDettmp!SPLineValEUR, "#########0.00") + "," & _
            IIf(IsNull(rsSIDettmp!SPdisc), 0, Format(rsSIDettmp!SPdisc, "######0.00")) + "," & _
            Format(rsSIDettmp!SPDiscValGBP, "#########0.00") + "," & _
            Format(rsSIDettmp!spdiscvalcurn, "#########0.00") + "," & _
            Format(rsSIDettmp!spDiscValEUR, "#########0.00") + "," & _
            "'" + IIf(IsNull(rsSIDettmp!spcurrency), "", Trim(rsSIDettmp!spcurrency)) + "'," & _
            Trim(Str(rsSIDettmp!Goodsmoved)) + "," & _
            "'" + Trim(rsSIDettmp!DorE) + "',"
            TSQL = TSQL + "'" + IIf(IsNull(rsSIDettmp!Plot), "", Trim(rsSIDettmp!Plot)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!LiftStage), "", Trim(rsSIDettmp!LiftStage)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!BuyersOrder), "", Trim(rsSIDettmp!BuyersOrder)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!Salesperson1), "", Trim(rsSIDettmp!Salesperson1)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!Salesperson2), "", Trim(rsSIDettmp!Salesperson2)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!Salesperson3), "", Trim(rsSIDettmp!Salesperson3)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!TMSpecifier), "", Trim(rsSIDettmp!TMSpecifier)) + "'," & _
            Format(rsSIDettmp!weightinkg, "#######0.00") + "," & _
            "'" + IIf(IsNull(rsSIDettmp!shipmthd), "", Trim(rsSIDettmp!shipmthd)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!OriginCountry), "", Trim(rsSIDettmp!OriginCountry)) + "'," & _
            "'" + IIf(IsNull(rsSIDettmp!VehicleType), "", Trim(rsSIDettmp!VehicleType)) + "'," & _
            "'" + Str(Now()) + "'," & _
            "'" + Trim(DBUser) + "'," & _
            "'" + Str(Now()) + "'," & _
            "'" + Trim(DBUser) + "'," & _
            "'" + Trim(batchno) + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                        
            'Update coff_line and coff_header tables
'            QSQL = "SELECT invoiced,qty_invoiced,invoice_line_sp FROM dbo_coff_line WHERE " & _
'                "coff_no=" + Str(rsSIDettmp!coff_no) + " AND " & _
'                "coff_suffix=" + Trim(Str(rsSIDettmp!coff_suffix)) + " AND " & _
'                "branch='" + gstrBranchNumber + "'"
            qsql = "SELECT * FROM dbo_coff_line WHERE " & _
                "coff_no=" + Str(rsSIDettmp!coff_no) + " AND " & _
                "coff_suffix=" + Trim(Str(rsSIDettmp!COFF_Suffix)) + " AND " & _
                "branch='" + gstrBranchNumber + "'"
            Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsCoffLine.BOF And rsCoffLine.EOF Then
            Else
                If rsCoffLine!invoiced = 0 Then
                    'This is the first invoice for this coff_line
                    TSQL = "UPDATE dbo_coff_line SET recordchanged=2,invoiced=-1,qty_invoiced=" + Str(rsSIDettmp!qty) & _
                    ",first_invoice='" + Trim(rsSIDettmp!TMInvoiceNo) + "'," & _
                    "invoice_line_sp=" + Format(rsSIDettmp!SPLineValGBP, "########0.00") + "," & _
                    "inv_date='" + Str(rsSIHeadtmp!TMInvoiceDate) + "'," & _
                    "invoiced_by='" + DBUser + "'," & _
                    "advice='" + rsSIDettmp!AdviceNote + "'," & _
                    "complete=" + IIf(rsSIDettmp!Completed = 1, "1,", "0,") & _
                    "Delivered=" + IIf(rsSIDettmp!Completed = 1, "1,", "0,") & _
                    "modifdt='" + Str(Now()) + "'," & _
                    "price_per='" + Trim(rsSIDettmp!Per) + "'," & _
                    "invoice_unit_sp=" + Format(rsSIDettmp!SPGBP, "########0.00") + "," & _
                    "del_date='" + Str(rsSIHeadtmp!DeliveryDate) + "'," & _
                    "vat_code='" + Str(rsSIHeadtmp!TxDtlPerc * 100) + "'," & _
                    "plot='" + IIf(IsNull(rsSIDettmp!Plot), "", rsSIDettmp!Plot) + "'," & _
                    "stage='" + IIf(IsNull(rsSIDettmp!LiftStage), "", rsSIDettmp!LiftStage) + "'" & _
                    " WHERE coff_no=" + Trim(Str(rsSIDettmp!coff_no)) + " AND " & _
                    "coff_suffix=" + Trim(Str(rsSIDettmp!COFF_Suffix)) + " AND " & _
                    "branch='" + gstrBranchNumber + "'"
                    '"Delivered='0'"
                    'NEW DELIVERED FLAG
                Else
                    'This is a subsequent invoice for this coff_line
                    
                    ' add 22/6/99 to correct null values error
                    'newqty = CCur(rsCoffLine!qty_invoiced) + CCur(rsSIDettmp!qty)
                    If IsNull(rsCoffLine!qty_invoiced) Then
                      newqty = CCur(rsSIDettmp!qty)
                    Else
                      newqty = CCur(rsCoffLine!qty_invoiced) + CCur(rsSIDettmp!qty)
                    End If
                    If IsNull(rsCoffLine!invoice_line_sp) Then
                      newval = CCur(rsSIDettmp!SPLineValGBP)
                    Else
                      newval = CCur(rsCoffLine!invoice_line_sp) + CCur(rsSIDettmp!SPLineValGBP)
                    End If
                    
                    'MJB 31/01/2000 - added the following few lines to make sure that no record
                    'can be saved with null values in del_date etc fields (BInv/329)
                    'First I commented out the original SQL statement and then I modified it to
                    'be a collection of strings rather than just one over several lines.
                    'This will help me to add code if null values are found.
                    
'                    TSQL = "UPDATE dbo_coff_line SET recordchanged=2,qty_invoiced=" + Str(newqty) + "," & _
'                    "modifdt='" + Str(Now()) + "'," & _
'                    "invoice_line_sp=" + Str(newVal) + ", complete=" + IIf(rsSIDettmp!completed = 1, "1", "0") & _
'                    ",first_invoice='" + Trim(rsSIDettmp!tminvoiceno) + "' " & _
'                    " WHERE coff_no=" + Str(rsSIDettmp!coff_no) + " AND " & _
'                    "coff_suffix=" + Trim(Str(rsSIDettmp!coff_suffix)) + " AND " & _
'                    "branch='" + gstrBranchNumber + "'"
                    
                    TSQL = "UPDATE dbo_coff_line SET recordchanged=2,qty_invoiced=" + Str(newqty) + ","
                    TSQL = TSQL & " modifdt='" + Str(Now()) + "',"
                    TSQL = TSQL & " invoice_line_sp=" + Str(newval) + ", complete=" + IIf(rsSIDettmp!Completed = 1, "1", "0") & ","
                    TSQL = TSQL & " first_invoice='" + Trim(rsSIDettmp!TMInvoiceNo) + "'"
                    With rsCoffLine
                        If IsNull(rsCoffLine!vat_code) Then TSQL = TSQL & ",vat_code='" + Str(rsSIHeadtmp!TxDtlPerc * 100) + "'"
                        If IsNull(!inv_date) Then TSQL = TSQL & ",inv_date='" + Str(rsSIHeadtmp!TMInvoiceDate) + "'"
                        If IsNull(!del_date) Then TSQL = TSQL & ",del_date='" + Str(rsSIHeadtmp!DeliveryDate) + "'"
                        If IsNull(!invoiced_by) Then TSQL = TSQL & ",invoiced_by='" + DBUser + "'"
                        If IsNull(!Advice) Then TSQL = TSQL & ",advice='" + rsSIDettmp!AdviceNote + "'"
                        If IsNull(!invoice_unit_sp) Then TSQL = TSQL & ",invoice_unit_sp=" + Format(rsSIDettmp!SPGBP, "########0.00")
                        If IsNull(!price_per) Then TSQL = TSQL & ",price_per='" + Trim(rsSIDettmp!Per) + "'"
                    End With
                    TSQL = TSQL & " WHERE coff_no=" + Str(rsSIDettmp!coff_no)
                    TSQL = TSQL & " AND coff_suffix=" + Trim(Str(rsSIDettmp!COFF_Suffix))
                    TSQL = TSQL & " AND branch='" + gstrBranchNumber + "'"
                    
                    'NEW DELIVERED FLAG
                    'TSQL = TSQL & " Delivered='0'"
                                    
                End If
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            
            'Check if any incomplete coff_lines exist for the coff_header.
            'If not, then mark the coff_header as complete
            qsql = "SELECT branch FROM dbo_coff_line WHERE branch='" + gstrBranchNumber + "' AND " & _
            "coff_no=" + Str(rsSIDettmp!coff_no) + " AND " & _
            "complete=0"
            Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsCoffLine.BOF And rsCoffLine.EOF Then
                'There aren't any incomplete coff_lines, so delete coff_header
                TSQL = "UPDATE dbo_coff_header SET recordchanged=2,complete=-1,modifdt='" + Str(Now()) + "' WHERE " & _
                "branch='" + gstrBranchNumber + "' AND coff_no=" + Str(rsSIDettmp!coff_no)
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            End If
            
            rsSIDettmp.MoveNext
            
    Loop
    rsSIHeadtmp.MoveNext
Loop


    
No_Dyn:
 
MsgBox Trim(Str(inv_cnt)) + " Invoices Posted in batch:" + Trim(batchno), vbOKOnly, "Processing complete"
btnPost.Enabled = True
Screen.MousePointer = 1
Unload SPInvPost
End Sub


Private Sub Form_Load()
SPInvPost.Top = 1000
SPInvPost.Left = 500

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSIHeadtmp = Nothing
Set rsTmp = Nothing
Set rsSIDettmp = Nothing
Set rsCoffLine = Nothing

Set rsDiscountTerms = Nothing


Set rsTX00201 = Nothing
TSQL = "UPDATE dbo_process_locks SET busy=0, lockedby='' WHERE process='SPINVPOST'"
dbCM.Execute TSQL, dbSeeChanges
Screen.MousePointer = vbNormal
End Sub
