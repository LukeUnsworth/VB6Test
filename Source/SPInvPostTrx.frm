VERSION 5.00
Begin VB.Form SPInvPostTrx 
   Caption         =   "Post SP Invoices - TRX"
   ClientHeight    =   1560
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3045
   Icon            =   "SPInvPostTrx.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1560
   ScaleWidth      =   3045
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkPreSort 
      Caption         =   "Seperate Pallet Invoices"
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   465
      Value           =   1  'Checked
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
Attribute VB_Name = "SPInvPostTrx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btncancel_Click()
Unload SPInvPostTrx
End Sub

Private Sub btnPost_Click()

Dim ThisTMInvoiceNo As String, cDealstr As String, CommitTrans As Boolean
Dim GoodInvCnt As Long, BadInvCnt As Long, bval As Currency
Dim RealInvoiceNumber As String
Dim COFFDelivered As Boolean

'SPLIT NOMINAL CODES HERE
MsgBox "SP INVOICE POST TRX ERROR!" & Chr(10) & Chr(10) & "This function should not be used, if you're sure it is please speak to IT about setting up the split nominal codes first.", vbCritical, "Please note...."
Exit Sub

btnPost.Enabled = False
On Error Resume Next

GoodInvCnt = 0
BadInvCnt = 0
bval = 0
CommitTrans = True

'Set up out SPPtmp and tmp_SS files
TSQL = "DELETE * FROM SPPTmp"
dbTMP.Execute TSQL, dbSeeChanges
TSQL = "DELETE * FROM tmp_SS"
dbTMP.Execute TSQL, dbSeeChanges
TSQL = "INSERT INTO tmp_SS SELECT orderno,salessplit,salessplit2 from dbo_sop_header WHERE branch='" + gstrBranchNumber + "'"
dbTMP.Execute TSQL, dbSeeChanges
qsql = "SELECT DISTINCT orderno FROM dbo_sidettmp"
Set rsOrdHeaders = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If chkPreSort = 1 Then
    txtWork = "Pre-sorting pallet invoices"
    SPInvPostTrx.Refresh
    qsql = "SELECT DISTINCT tminvoiceno,advicenote FROM dbo_sidettmp WHERE analysiscode='" + gconstZPALLETS + "' AND branch='" + gstrBranchNumber + "'"
    Set rsPalletInvoices = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsPalletInvoices.BOF And rsPalletInvoices.EOF Then GoTo End_Pallets
    
    rsPalletInvoices.MoveLast
    rsPalletInvoices.MoveFirst
    Do While Not rsPalletInvoices.EOF
        OldIvNo = Trim(rsPalletInvoices!TMInvoiceNo)
        
        'Get new internal invoice number for new invoice
        Call getSysNos("TMPSPIV")
        Call incrementSysNos("TMPSPIV")
        NewIvNo = rsSysNos!numval
                
        ' 30/5/00 BINV/400 add
        If Len(Trim(rsPalletInvoices!AdviceNote)) > 8 Then
         NewAdv = Trim(Mid(rsPalletInvoices!AdviceNote, 3)) + "/P"
        Else
         NewAdv = Trim(rsPalletInvoices!AdviceNote) & "/P"
        End If
        'NewAdv = Trim(Left(rsPalletInvoices!advicenote, 8)) + "/P"
                                 
        'Update pallet lines to new temporary invoice number and advice note
        TSQL = "UPDATE dbo_sidettmp SET tminvoiceno='" + Trim(Str(NewIvNo)) + "'," & _
            "advicenote= '" + NewAdv + "' WHERE " & _
            "tminvoiceno='" + OldIvNo + "' AND analysiscode='" + gconstZPALLETS + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'Create new invoice header for pallet invoice
        qsql = "SELECT * FROM dbo_siheadtmp WHERE tminvoiceno='" + OldIvNo + "'"
        Set rsoldinvoice = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsoldinvoice.BOF And rsoldinvoice.EOF Then
            GoTo Loop_Fail
        End If
        TSQL = "INSERT INTO dbo_siheadtmp (Branch,TMInvoiceNo,AdviceNote,TMInvoiceDate" & _
            ",DeliveryDate,Customer,DelAddrCode,InvAddrCode,NetValue,NonDiscValue,TaxValue," & _
            "GrossValue,Printed,TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,DiscPerc," & _
            "SPBatchNo,LumpSumInvoice) VALUES (" & _
            "'" + gstrBranchNumber + "'," & _
            "'" + Trim(Str(NewIvNo)) + "'," & _
            "'" + NewAdv + "'," & _
            "'" + Str(rsoldinvoice!TMInvoiceDate) + "'," & _
            "'" + Str(rsoldinvoice!DeliveryDate) + "'," & _
            "'" + rsoldinvoice!customer + "'," & _
            "'" + rsoldinvoice!DelAddrCode + "'," & _
            "'" + rsoldinvoice!invaddrcode + "'," & _
            "0,0,0,0,0," & _
            "'" + rsoldinvoice!TXDTLID + "'," & _
            Str(rsoldinvoice!TxDtlPerc) + "," & _
            "'" + Str(rsoldinvoice!CreatdDt) + "'," & _
            "'" + rsoldinvoice!CreatdBy + "'," & _
            "'" + Str(rsoldinvoice!modifdt) + "'," & _
            "'" + rsoldinvoice!ModifBy + "'," & _
            Str(rsoldinvoice!DiscPerc) + ",''," + Str(rsoldinvoice!lumpsuminvoice) + ")"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        'Update header values on old invoice header
        qsql = "SELECT tminvoiceno,SUM(splinevalgbp) AS SumIvVal FROM dbo_sidettmp WHERE " & _
            "tminvoiceno='" + OldIvNo + "' GROUP BY tminvoiceno"
        Set rstot = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If Not (rstot.BOF And rstot.EOF) Then
            NetV = Format(rstot!sumivval, "########0.00")
            TaxV = Format(CCur(NetV) * (rsoldinvoice!TxDtlPerc / 100), "#########0.00")
            GrossV = Format(CCur(NetV) + CCur(TaxV), "########0.00")
            TSQL = "UPDATE dbo_siheadtmp SET netvalue=" + Format(NetV, "########0.00") + "," & _
                "taxvalue=" + Format(TaxV, "########0.00") + "," & _
                "grossvalue=" + Format(GrossV, "#######0.00") + "," & _
                "nondiscvalue=" + Format(NetV, "#########0.00") + " WHERE " & _
                "tminvoiceno='" + OldIvNo + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
        
        'Update header values on new invoice header
        qsql = "SELECT tminvoiceno,SUM(splinevalgbp) AS SumIvVal FROM dbo_sidettmp WHERE " & _
            "tminvoiceno='" + NewIvNo + "' GROUP BY tminvoiceno"
        Set rstot = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If Not (rstot.BOF And rstot.EOF) Then
            NetV = Format(rstot!sumivval, "########0.00")
            TaxV = Format(CCur(NetV) * (rsoldinvoice!TxDtlPerc / 100), "#########0.00")
            GrossV = Format(CCur(NetV) + CCur(TaxV), "########0.00")
            TSQL = "UPDATE dbo_siheadtmp SET netvalue=" + Format(NetV, "########0.00") + "," & _
                "taxvalue=" + Format(TaxV, "########0.00") + "," & _
                "grossvalue=" + Format(GrossV, "#######0.00") + "," & _
                "nondiscvalue=" + Format(NetV, "#########0.00") + " WHERE " & _
                "tminvoiceno='" + NewIvNo + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
Loop_Fail:
        rsPalletInvoices.MoveNext
    Loop
End_Pallets:
End If

txtWork = "Preparing for Posting"
SPInvPostTrx.Refresh
inv_cnt = 0
Screen.MousePointer = 11

qsql = "SELECT * FROM dbo_siheadtmp WHERE numbered=0 AND branch='" + gstrBranchNumber + "'" & _
    " ORDER BY customer,advicenote"
Set rsSIHeadtmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSIHeadtmp.EOF And rsSIHeadtmp.BOF Then
    
Else
    rsSIHeadtmp.MoveLast
    rsSIHeadtmp.MoveFirst
End If

' Get and update batchno
Call getSysNos("SPBN" + Trim(gstrBranchNumber))
Call incrementSysNos("SPBN" + Trim(gstrBranchNumber))
LocalBN = "SPB" + gstrBranchNumber + "/" + Trim(Str(rsSysNos!numval))

' Assign real numbers to invoices
If Not (rsSIHeadtmp.EOF And rsSIHeadtmp.BOF) Then
    rsSIHeadtmp.MoveFirst
    txtWork = "Assigning invoice numbers"
    SPInvPostTrx.Refresh
    Do While Not rsSIHeadtmp.EOF
Set_Invoice_Number:
        Call getSysNos("SPIV" & Trim(gstrBranchNumber))
        Call incrementSysNos("SPIV" & Trim(gstrBranchNumber))
        RealInvoiceNumber = Trim(rsSysNos!numval)
        If Not SPInvoiceIsUnique(RealInvoiceNumber) Then
        ' The Invoice Number was NOT unique - set again and check again
          GoTo Set_Invoice_Number
        End If

            TSQL = "UPDATE dbo_siheadtmp SET tminvoiceno='" & _
            gstrBranchNumber & RealInvoiceNumber & "',numbered=1,spbatchno='" + LocalBN + "' WHERE advicenote='" & _
            rsSIHeadtmp!AdviceNote + "' AND branch='" + Trim(gstrBranchNumber) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            If dbCM.RecordsAffected = 0 Then
                CommitTrans = False
                GoTo end_NumberLoop
            End If
            
            TSQL = "UPDATE dbo_sidettmp SET tminvoiceno='" & _
                gstrBranchNumber & RealInvoiceNumber & "' WHERE advicenote='" & _
                rsSIHeadtmp!AdviceNote + "' AND branch='" + Trim(gstrBranchNumber) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
            If dbCM.RecordsAffected = 0 Then
                CommitTrans = False
                GoTo end_NumberLoop
            End If
            
            TSQL = "UPDATE dbo_sidetpend SET tminvoiceno='" & _
                gstrBranchNumber & RealInvoiceNumber & "' WHERE advicenote='" & _
                rsSIHeadtmp!AdviceNote + "' AND branch='" + Trim(gstrBranchNumber) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
            TSQL = "UPDATE dbo_siheadpend SET tminvoiceno='" & _
            gstrBranchNumber & RealInvoiceNumber & "' WHERE advicenote='" & _
            rsSIHeadtmp!AdviceNote + "' AND branch='" + Trim(gstrBranchNumber) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
            TSQL = "UPDATE dbo_sidetcmt SET tminvoiceno='" + gstrBranchNumber & RealInvoiceNumber & "' WHERE " & _
                "tminvoiceno='" + Trim(invno_old) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
end_NumberLoop:
        If CommitTrans = True Then
            wsCM.CommitTrans
        Else
            wsCM.Rollback
            BadInvCnt = BadInvCnt + 1
        End If
        rsSIHeadtmp.MoveNext
    Loop
End If

'*************************************************************************************

' make recordset rsSIHeadtmp of all invoice headers to be posted

qsql = "SELECT * FROM dbo_siheadtmp WHERE numbered=1 AND branch='" + gstrBranchNumber + "'" & _
    " ORDER BY customer,advicenote"
Set rsSIHeadtmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSIHeadtmp.EOF And rsSIHeadtmp.BOF Then
    MsgBox "Can't find any invoices to post", vbOKOnly, "No Data"
    Screen.MousePointer = 1
    Unload SPInvPostTrx
    Exit Sub
End If
rsSIHeadtmp.MoveLast
rsSIHeadtmp.MoveFirst

'*************************************************************************************

' Main processing for each invoice

Do While Not rsSIHeadtmp.EOF
    cDealstr = ""
    ThisTMInvoiceNo = Trim(rsSIHeadtmp!TMInvoiceNo)
    
    'Create recordset of sidettmp records for this invoice in rsSidetTmp
    
    qsql = "SELECT * FROM dbo_sidettmp WHERE branch='" + gstrBranchNumber + "' AND " & _
        "tminvoiceno='" + ThisTMInvoiceNo + "' ORDER BY seqno"
    Set rsSIDettmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSIDettmp.EOF And rsSIDettmp.BOF Then
        CommitTrans = False
        GoTo End_Mainloop
    Else
        rsSIDettmp.MoveLast
        rsSIDettmp.MoveFirst
    End If
    wsCM.BeginTrans
        CommitTrans = True
        txtWork = "Posting to TrnLogSP - " + ThisTMInvoiceNo
        SPInvPostTrx.Refresh

        '********************************************************************************
        
        'Copy tmp records for this invoice only to main invoice tables
        
        TSQL = "INSERT INTO dbo_sihead SELECT * FROM dbo_siheadtmp WHERE tminvoiceno='" + ThisTMInvoiceNo + "'"
        dbCM.Execute TSQL, dbSeeChanges
        If dbCM.RecordsAffected = 0 Then
            CommitTrans = False
            GoTo End_Mainloop
        End If
        
        TSQL = "INSERT INTO dbo_sidet SELECT * FROM dbo_sidettmp WHERE tminvoiceno='" + ThisTMInvoiceNo + "'"
        dbCM.Execute TSQL, dbSeeChanges
        If dbCM.RecordsAffected = 0 Then
            CommitTrans = False
            GoTo End_Mainloop
        End If
        
        '********************************************************************************
        
        'For each rsSidetTmp record, create trnlogsp record
        
        Do While Not rsSIDettmp.EOF
        
            'Add a record to SPPTmp for updating call-off lines later
            
            TSQL = "INSERT INTO SPPTmp (coff_no) VALUES (" + Str(rsSIDettmp!coff_no) + ")"
            dbTMP.Execute TSQL, dbSeeChanges
                  
            ' set gintSalesSplit (% to salesperson1)
            Call setSalesSplit(Trim(rsSIDettmp!Orderno)) 'wtf
            
            Dim TempInvoiceNumber As String
            Dim TempCustBO As String
            Dim TempCustSC As String
            Dim TempContO As String
            Dim TempContA As String
            Dim TempContBO As String
            Dim TempContSC As String
            Dim TempDelAddrCode As String
            Call NewDataForTrnlogsp(Trim(rsSIDettmp!Orderno), Trim(Str(rsSIDettmp!Line)), TempCustBO, TempCustSC, TempContO, TempContA, TempContBO, TempContSC, TempDelAddrCode)
            
            ' create trnlogsp record
            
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
            "ModifBy,DynBchNum) VALUES ("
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
            "'" + Trim(LocalBN) + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            If dbCM.RecordsAffected = 0 Then
                CommitTrans = False
                GoTo End_Mainloop
            End If
            
            rsSIDettmp.MoveNext
            If rsSIDettmp.EOF Then Exit Do
            If Trim(rsSIDettmp!TMInvoiceNo) <> Trim(rsSIHeadtmp!TMInvoiceNo) Then Exit Do
        Loop
        
        '********************************************************************************8
              
        'Create Dynamics Records for this invoice
        
        'RM_KEYS_MSTR record for this invoice
        
        If rsSIHeadtmp!netValue > 0 Or rsSIHeadtmp!TaxValue > 0 Then
            txtWork = "Posting to Dynamics RM : - " + Trim(rsSIHeadtmp!TMInvoiceNo)
            SPInvPostTrx.Refresh
            TSQL = "INSERT INTO RM_KEYS_MSTR (docnumbr,rmdtypal,dcstatus,bchsourc,trxsorce,custnmbr,cheknmbr,docdate) VALUES (" & _
            "'" + rsSIHeadtmp!TMInvoiceNo + "',1,1,'RM_Sales',''," & _
            "'" + rsSIHeadtmp!customer + "','','" + Format(rsSIHeadtmp!TMInvoiceDate, gconstDDMMYYYY) + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            If dbCM.RecordsAffected = 0 Then
                CommitTrans = False
                GoTo End_Mainloop
            End If
        End If

        'RM_SALES_WORK record
        If rsSIHeadtmp!netValue > 0 Or rsSIHeadtmp!TaxValue > 0 Then
        
            ' Get Customer's payment term ID to calculate due date
            qsql = "SELECT pymtrmid FROM RM00101 WHERE custnmbr='" + rsSIHeadtmp!customer + "'"
            Set rspymtrm = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rspymtrm.BOF And rspymtrm.EOF Then
                MsgBox "Can't find customer record for '" + rsSIHeadtmp!customer + "'. Posting aborted", vbOKOnly, "Stage 4"
                CommitTrans = False
                GoTo End_Mainloop
            End If
            
            Dim InvDuedate As Date, PYMTRMID As String
            PYMTRMID = rspymtrm!PYMTRMID
                    
            Select Case Trim(rspymtrm!PYMTRMID)
            Case "BOE60"
                InvDuedate = rsSIHeadtmp!TMInvoiceDate + 60
            Case "BOE75"
                InvDuedate = rsSIHeadtmp!TMInvoiceDate + 75
            Case "BOE90"
                InvDuedate = rsSIHeadtmp!TMInvoiceDate + 90
            Case "NETT30"
                InvDuedate = rsSIHeadtmp!TMInvoiceDate + 30
            Case "PBD"
                InvDuedate = rsSIHeadtmp!TMInvoiceDate
            Case "EOM_FOLLOWING", "EOM _FOLLOWING", "EOM FOLLOWING"
                Select Case Month(rsSIHeadtmp!TMInvoiceDate)
                Case 1, 3, 5, 7, 8, 10, 12
                    ctmp = "31/" + Trim(Str(Month(rsSIHeadtmp!TMInvoiceDate))) + "/" + Trim(Str(Year(rsSIHeadtmp!TMInvoiceDate)))
                    InvDuedate = DateAdd("m", 1, CDate(ctmp))
                Case 4, 6, 9, 11
                    ctmp = "30/" + Trim(Str(Month(rsSIHeadtmp!TMInvoiceDate))) + "/" + Trim(Str(Year(rsSIHeadtmp!TMInvoiceDate)))
                    InvDuedate = DateAdd("m", 1, CDate(ctmp))
                    InvDuedate = "31/" + Str(Month(InvDuedate)) + Str(Year(InvDuedate))
                Case 2
                    If Year(rsSIHeadtmp!TMInvoiceDate) Mod 4 <> 0 Then
                        ctmp = "28/" + Trim(Str(Month(rsSIHeadtmp!TMInvoiceDate))) + "/" + Trim(Str(Year(rsSIHeadtmp!TMInvoiceDate)))
                    Else 'LEAP YEAR
                        ctmp = "29/" + Trim(Str(Month(rsSIHeadtmp!TMInvoiceDate))) + "/" + Trim(Str(Year(rsSIHeadtmp!TMInvoiceDate)))
                    End If
                    InvDuedate = "31/3/" + Trim(Str(Year(rsSIHeadtmp!TMInvoiceDate)))
                    'SET IT TO LAST DAY OF MARCH
                Case Else
                    ctmp = Now()
                    InvDuedate = DateAdd("m", 1, CDate(ctmp))
                End Select
            Case Else
                InvDuedate = rsSIHeadtmp!TMInvoiceDate
            End Select
            
            ' Get list of sidet deal nos for custordno field
            qsql = "SELECT DISTINCT orderno FROM dbo_sidettmp WHERE tminvoiceno='" + rsSIHeadtmp!TMInvoiceNo + "'"
            Set rsvbr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            
            If rsvbr.EOF And rsvbr.BOF Then
                MsgBox "Can't find 'Sidettmp' records for invoice no. '" + rsSIHeadtmp!TMInvoiceNo + "'. Posting Aborted", vbOKOnly, "Stage 4"
                CommitTrans = False
                GoTo End_Mainloop
            Else
                rsvbr.MoveLast
                rsvbr.MoveFirst
            End If
            
            cDealstr = ""
            
            Do While Not rsvbr.EOF
                If cDealstr = "" Then
                    cDealstr = cDealstr + Trim(rsvbr!Orderno)
                Else
                    cDealstr = cDealstr + "," + Trim(rsvbr!Orderno)
                End If
                rsvbr.MoveNext
            Loop
                
            cDealstr = Left(cDealstr, (19 - Len(Trim(rsSIHeadtmp!AdviceNote))))
            cDealstr = cDealstr + "/" + Trim(rsSIHeadtmp!AdviceNote)
                
            supptrigdesc = "Delivery Date"
            
            If rsSIHeadtmp!DiscPerc > 0 Then
                
                qsql = "SELECT pymtrmid FROM sy03300 WHERE dscpctam=" + Str(rsSIHeadtmp!DiscPerc * 100) & _
                    " AND disctype=3"
                Set rsDiscountTerms = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
                If rsDiscountTerms.EOF And rsDiscountTerms.BOF Then
                    MsgBox "Cannot find discount terms for " + Trim(Str(rsSIHeadtmp!DiscPerc)) + "%", vbOKOnly, "Stage 4"
                    CommitTrans = False
                    GoTo End_Mainloop
                Else
                End If
                
                DiscAmt = (rsSIHeadtmp!netValue - rsSIHeadtmp!nondiscvalue) * (rsSIHeadtmp!DiscPerc / 100)
                
                TSQL = "INSERT INTO RM_SALES_WORK (doctype,rmdtypal,rmdnumwk,docnumbr,docprfix,docdate,bachnumb,bchsourc,noteindx,custnmbr,custname,adrscode,slprsnid,salsterr,comappto,comdlram,ncomamnt,shipmthd,CSTPONBR,taxschid,slschdid,frtschid,mscschid,costamnt,slsamnt,trdisamt,trddisct,frtamnt,miscamnt,taxamnt,bktslsam,bktfrtam,bktmscam,txengcld,docamnt,appldamt,cashamnt,cbkidcsh,dcnumcsh,chekamnt,cbkidchk,cheknmbr,cbkidcrd,dcnumchk,crcrdamt,crcrdnam,RCTNCCRD,dcnumcrd,discrtnd,distknam,DISAVTKN,wrofamnt,ppsamded,gstdsamt,acctamnt,PYMTRMID,drcperdz,disavamt,duedate,dscdlram,dscpctam,curncyid,posted,lstusred,rmtremsg,RMDPEMSG,PTDUSRID,docdescr,glpostdt,discdate) VALUES(" & _
                "1,1,'" + rsSIHeadtmp!TMInvoiceNo + "','" + rsSIHeadtmp!TMInvoiceNo + "','','" + Str(rsSIHeadtmp!TMInvoiceDate) + "','" + rsSIHeadtmp!spbatchno + "','RM_Sales','','" + rsSIHeadtmp!customer + "','','" + rsSIHeadtmp!invaddrcode + "'," & _
                "'','',0,'','','','" + cDealstr + "','" + rsSIHeadtmp!TXDTLID + "','" + rsSIHeadtmp!TXDTLID + "','" + rsSIHeadtmp!TXDTLID + "','','0','" + Str(rsSIHeadtmp!netValue - rsSIHeadtmp!nondiscvalue) + "','','0'," + Str(rsSIHeadtmp!nondiscvalue) + ",'','" + Str(rsSIHeadtmp!TaxValue) + "','','','',1,'" + Str(rsSIHeadtmp!GrossValue) + "','','','','','','','','','','','','','','','','','','','','" + Str(rsSIHeadtmp!GrossValue) + "'," & _
                "'" + rsDiscountTerms!PYMTRMID + "',0," + Format(DiscAmt, "########0.00") + ",'" + Str(InvDuedate) + "',''," + Str(oDsCpCta) + ",'GBP',0,'','','','','" + Trim(Format(rsSIHeadtmp!DeliveryDate, gconstDDMMYYYY)) + " " + supptrigdesc + "','" + Str(rsSIHeadtmp!TMInvoiceDate) + "','" & _
                Str(InvDuedate) + "')"
            Else
                TSQL = "INSERT INTO RM_SALES_WORK (doctype,rmdtypal,rmdnumwk,docnumbr,docprfix,docdate,bachnumb,bchsourc,noteindx,custnmbr,custname,adrscode,slprsnid,salsterr,comappto,comdlram,ncomamnt,shipmthd,CSTPONBR,taxschid,slschdid,frtschid,mscschid,costamnt,slsamnt,trdisamt,trddisct,frtamnt,miscamnt,taxamnt,bktslsam,bktfrtam,bktmscam,txengcld,docamnt,appldamt,cashamnt,cbkidcsh,dcnumcsh,chekamnt,cbkidchk,cheknmbr,cbkidcrd,dcnumchk,crcrdamt,crcrdnam,RCTNCCRD,dcnumcrd,discrtnd,distknam,DISAVTKN,wrofamnt,ppsamded,gstdsamt,acctamnt,PYMTRMID,drcperdz,disavamt,duedate,dscdlram,dscpctam,curncyid,posted,lstusred,rmtremsg,RMDPEMSG,PTDUSRID,docdescr,glpostdt) VALUES(" & _
                "1,1,'" + rsSIHeadtmp!TMInvoiceNo + "','" + rsSIHeadtmp!TMInvoiceNo + "','','" + Str(rsSIHeadtmp!TMInvoiceDate) + "','" + rsSIHeadtmp!spbatchno + "','RM_Sales','','" + rsSIHeadtmp!customer + "','','" + rsSIHeadtmp!invaddrcode + "'," & _
                "'','',0,'','','','" + cDealstr + "','" + rsSIHeadtmp!TXDTLID + "','" + rsSIHeadtmp!TXDTLID + "','" + rsSIHeadtmp!TXDTLID + "','','0','" + Str(rsSIHeadtmp!netValue) + "','','0','','','" + Str(rsSIHeadtmp!TaxValue) + "','','','',1,'" + Str(rsSIHeadtmp!GrossValue) + "','','','','','','','','','','','','','','','','','','','','" + Str(rsSIHeadtmp!GrossValue) + "'," & _
                "'" + PYMTRMID + "',0,'','" + Str(InvDuedate) + "','','0','GBP',0,'','','','','" + Trim(Format(rsSIHeadtmp!DeliveryDate, gconstDDMMYYYY)) + " " + supptrigdesc + "','" + Str(rsSIHeadtmp!TMInvoiceDate) + "')"
            End If
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            If dbCM.RecordsAffected = 0 Then
                CommitTrans = False
                GoTo End_Mainloop
            End If
        End If
        
        'GL Distribution records for this invoice
        
        If rsSIHeadtmp!netValue > 0 Or rsSIHeadtmp!TaxValue > 0 Then
            txtWork = "Posting to Dynamics GL : - " + Trim(rsSIHeadtmp!TMInvoiceNo)
            SPInvPostTrx.Refresh
            
            ' Get GL Index for sales value from syskeys

            'SPLIT NOMINAL CODE HERE - SEE ABOVE AS DOESN'T LOOK LIKE THIS IS USED ANY MORE
            Call getSalesActIndx(rsSIHeadtmp!branch, Str(rsSIHeadtmp!TMInvoiceDate))   ' sets SalesActIndx
            Call getDebtorActIndx(rsSIHeadtmp!branch, Str(rsSIHeadtmp!TMInvoiceDate))  ' sets DebtorActIndx
            Call getTaxActIndx(rsSIHeadtmp!TXDTLID)    ' sets glngTaxActIndx
            '##############################################################################
                        
            'Create records for sales,tax,debtor control distribution
            DiscAmt = Format((rsSIHeadtmp!netValue - rsSIHeadtmp!nondiscvalue) * (rsSIHeadtmp!DiscPerc / 100), "#########0.00")
                
            DistNo = 16384
                
            If rsSIHeadtmp!netValue = rsSIHeadtmp!nondiscvalue Then
                'This is a zero discount invoice, so post all as sales
                TSQL = "INSERT INTO RM_Distribution_Work (trxsorce,posted,pstgstus,changed,docnumbr,dcstatus,disttype,rmdtypal,seqnumbr,custnmbr,dstindx,debitamt,crdtamnt,projctid,userid,curncyid,currnidx,orcrdamt,ordbtamt,distref) VALUES(" & _
                    "' ',0,3,0,'" + rsSIHeadtmp!TMInvoiceNo + "',1,9,1," + Str(DistNo) + "," & _
                    "'" + rsSIHeadtmp!customer + "'," + Str(SalesActIndx) + "," & _
                    "0," + Format(rsSIHeadtmp!nondiscvalue, "########0.00") + ",'',''," & _
                    "'',0," + Format(rsSIHeadtmp!nondiscvalue, "########0.00") + ",0,'')"
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                If dbCM.RecordsAffected = 0 Then
                    CommitTrans = False
                    GoTo End_Mainloop
                End If
            Else
                'This invoice has discount, post the non discountable amount as sales
                TSQL = "INSERT INTO RM_Distribution_Work (trxsorce,posted,pstgstus,changed,docnumbr,dcstatus,disttype,rmdtypal,seqnumbr,custnmbr,dstindx,debitamt,crdtamnt,projctid,userid,curncyid,currnidx,orcrdamt,ordbtamt,distref) VALUES(" & _
                    "' ',0,3,0,'" + rsSIHeadtmp!TMInvoiceNo + "',1,9,1," + Str(DistNo) + "," & _
                    "'" + rsSIHeadtmp!customer + "'," + Str(SalesActIndx) + "," & _
                    "0," + Format(rsSIHeadtmp!netValue - rsSIHeadtmp!nondiscvalue, "########0.00") + ",'',''," & _
                    "'',0," + Format(rsSIHeadtmp!netValue - rsSIHeadtmp!nondiscvalue, "########0.00") + ",0,'')"
                dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                If dbCM.RecordsAffected = 0 Then
                    CommitTrans = False
                    GoTo End_Mainloop
                End If
             End If
             
             DistNo = DistNo + 16384
             
             'non-discountable value distribution goes in as freight
             If rsSIHeadtmp!nondiscvalue > 0 And rsSIHeadtmp!nondiscvalue <> rsSIHeadtmp!netValue Then
                TSQL = "INSERT INTO RM_Distribution_Work (trxsorce,posted,pstgstus,changed,docnumbr,dcstatus,disttype,rmdtypal,seqnumbr,custnmbr,dstindx,debitamt,crdtamnt,projctid,userid,curncyid,currnidx,orcrdamt,ordbtamt,distref) VALUES(" & _
                        "' ',0,3,0,'" + rsSIHeadtmp!TMInvoiceNo + "',1,11,1," + Str(DistNo) + "," & _
                        "'" + rsSIHeadtmp!customer + "'," + Str(SalesActIndx) + "," & _
                        "0," + Format(rsSIHeadtmp!nondiscvalue, "########0.00") + ",'',''," & _
                        "'',0," + Format(rsSIHeadtmp!nondiscvalue, "#########0.00") + ",0,'')"
                 dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                 If dbCM.RecordsAffected = 0 Then
                    CommitTrans = False
                    GoTo End_Mainloop
                End If
                DistNo = DistNo + 16384
            End If
            
            
            
            'VAT value distribution
            TSQL = "INSERT INTO RM_Distribution_Work (trxsorce,posted,pstgstus,changed,docnumbr,dcstatus,disttype,rmdtypal,seqnumbr,custnmbr,dstindx,debitamt,crdtamnt,projctid,userid,curncyid,currnidx,orcrdamt,ordbtamt,distref) VALUES(" & _
                    "' ',0,3,0,'" + rsSIHeadtmp!TMInvoiceNo + "',1,13,1," + Str(DistNo) + "," & _
                    "'" + rsSIHeadtmp!customer + "'," + Str(glngTaxActIndx) + "," & _
                    "0," + Format(rsSIHeadtmp!TaxValue, "########0.00") + ",'',''," & _
                    "'',0," + Format(rsSIHeadtmp!TaxValue, "########0.00") + ",0,'')"
             dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
             If dbCM.RecordsAffected = 0 Then
                CommitTrans = False
                GoTo End_Mainloop
            End If
             
             DistNo = DistNo + 16384
             
             'Debtor control value distribution
            TSQL = "INSERT INTO RM_Distribution_Work (trxsorce,posted,pstgstus,changed,docnumbr,dcstatus,disttype,rmdtypal,seqnumbr,custnmbr,dstindx,debitamt,crdtamnt,projctid,userid,curncyid,currnidx,orcrdamt,ordbtamt,distref) VALUES(" & _
                    "' ',0,3,0,'" + rsSIHeadtmp!TMInvoiceNo + "',1,3,1," + Str(DistNo) + "," & _
                    "'" + rsSIHeadtmp!customer + "'," + Str(DebtorActIndx) + "," & _
                    Format(rsSIHeadtmp!GrossValue - DiscAmt, "########0.00") + ",0,'',''," & _
                    "'',0,0," + Format(rsSIHeadtmp!GrossValue - DiscAmt, "########0.00") + ",'')"
             dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
             If dbCM.RecordsAffected = 0 Then
                CommitTrans = False
                GoTo End_Mainloop
             End If
             If DiscAmt > 0 Then
             
                DistNo = DistNo + 16384
             
                 'Discount control value distribution
                TSQL = "INSERT INTO RM_Distribution_Work (trxsorce,posted,pstgstus,changed,docnumbr,dcstatus,disttype,rmdtypal,seqnumbr,custnmbr,dstindx,debitamt,crdtamnt,projctid,userid,curncyid,currnidx,orcrdamt,ordbtamt,distref) VALUES(" & _
                        "' ',0,3,0,'" + rsSIHeadtmp!TMInvoiceNo + "',1,5,1," + Str(DistNo) + "," & _
                        "'" + rsSIHeadtmp!customer + "'," + Str(DebtorActIndx) + "," & _
                        Format(DiscAmt, "########0.00") + ",0,'',''," & _
                        "'',0,0," + Format(DiscAmt, "########0.00") + ",'')"
                 dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                If dbCM.RecordsAffected = 0 Then
                    CommitTrans = False
                    GoTo End_Mainloop
                End If
            End If
                 
             ' Create RM_Tax_Work record
            TSQL = "INSERT INTO RM_Tax_Work (bachnumb,rmdtypal,docnumbr,custnmbr,taxdtlid,actindx,bkouttax,taxamnt,taxdtsls,tdttxsls,posted) VALUES (" & _
                "'" + rsSIHeadtmp!spbatchno + "',1,'" + rsSIHeadtmp!TMInvoiceNo + "','" & _
                rsSIHeadtmp!customer + "','" + rsSIHeadtmp!TXDTLID + "'," + Str(glngTaxActIndx) + ",0,'" & _
                Str(rsSIHeadtmp!TaxValue) + "','" + Str(rsSIHeadtmp!netValue - rsSIHeadtmp!nondiscvalue) + "','" + Str(rsSIHeadtmp!netValue - rsSIHeadtmp!nondiscvalue) + "',0)"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            If dbCM.RecordsAffected = 0 Then
                CommitTrans = False
                GoTo End_Mainloop
            End If
                                 
            
        End If
              
End_Mainloop:


    If CommitTrans = True Then
        wsCM.CommitTrans
        GoodInvCnt = GoodInvCnt + 1
        bval = bval + rsSIHeadtmp!GrossValue
    Else
        wsCM.Rollback
        BadInvCnt = BadInvCnt + 1
    End If
        
    rsSIHeadtmp.MoveNext
Loop

'*********************************************************************************

' process invoice headers again

' Add qty invoiced to call off lines and then delete each invoice from tmp records

rsSIHeadtmp.MoveFirst
txtWork = "Updating Call Offs"
SPInvPostTrx.Refresh
Do While Not rsSIHeadtmp.EOF
    ThisTMInvoiceNo = Trim(rsSIHeadtmp!TMInvoiceNo)
    qsql = "SELECT * FROM dbo_sidettmp WHERE tminvoiceno='" + ThisTMInvoiceNo + "'"
    Set rsSIDettmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsSIDettmp.EOF And rsSIDettmp.BOF Then GoTo Begin_Del
    rsSIDettmp.MoveLast
    rsSIDettmp.MoveFirst
    Do While Not rsSIDettmp.EOF
        qsql = "SELECT invoiced,qty_invoiced,invoice_line_sp,invoiced FROM dbo_coff_line WHERE " & _
            "coff_no=" + Str(rsSIDettmp!coff_no) + " AND " & _
            "coff_suffix=" + Trim(Str(rsSIDettmp!COFF_Suffix)) + " AND " & _
            "branch='" + gstrBranchNumber + "'"
        Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        CommitTrans = True
        wsCM.BeginTrans
        
        'Check to see if this call off line should be marked as delivered
        COFFDelivered = isCOFFDelivered(Trim(rsSIDettmp!Orderno), rsSIDettmp!coff_no, rsSIDettmp!COFF_Suffix, rsSIDettmp!seqno)
        
        'Update coff_line and coff_header tables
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
                "Delivered=" + IIf(COFFDelivered = 1, "1,", "0,") & _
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
                '"Delivered='1'"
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
                
                TSQL = "UPDATE dbo_coff_line SET recordchanged=2,qty_invoiced=" + Str(newqty) + "," & _
                "modifdt='" + Str(Now()) + "'," & _
                "invoice_line_sp=" + Str(newval) + ", complete=" + IIf(rsSIDettmp!Completed = 1, "1", "0") & _
                ",Delivered=" + IIf(COFFDelivered = 1, "1,", "0,") & _
                ",first_invoice='" + Trim(rsSIDettmp!TMInvoiceNo) + "' " & _
                " WHERE coff_no=" + Str(rsSIDettmp!coff_no) + " AND " & _
                "coff_suffix=" + Trim(Str(rsSIDettmp!COFF_Suffix)) + " AND " & _
                "branch='" + gstrBranchNumber + "'"
                '"Delivered='1'"
                'NEW DELIVERED FLAG
            End If
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
        wsCM.CommitTrans
        rsSIDettmp.MoveNext
    Loop
    
'
    
Begin_Del:
    'Delete from SIHeadtmp and SIDettmp
    wsCM.BeginTrans
    TSQL = "DELETE * FROM dbo_siheadtmp WHERE tminvoiceno='" + ThisTMInvoiceNo + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    If dbCM.RecordsAffected = 0 Then
        CommitTrans = False
        GoTo end_DelLoop
    End If
    TSQL = "DELETE * FROM dbo_sidettmp WHERE tminvoiceno ='" + ThisTMInvoiceNo + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    If dbCM.RecordsAffected = 0 Then
        CommitTrans = False
        GoTo end_DelLoop
    End If
    wsCM.CommitTrans
end_DelLoop:

    rsSIHeadtmp.MoveNext
Loop

'************************************************************************************

txtWork = "Cleaning Up"
SPInvPostTrx.Refresh

'Create batch header record in Dynamics now we have an invoice count

TSQL = "INSERT INTO BATCH_HEADERS (glpostdt,bchsourc,bachnumb,series,mkdtopst,numoftrx,recpstgs,delbach,mscbdinc,bachfreq,nofpstgs,bchcomnt,userid,bchtotal,bchemsg1,bchemsg2,bachdate,posttogl,modifdt,creatddt,bchsttus,cntrltrx,cntrltot,petrxcnt,origin) VALUES (" & _
    "'" + Format(Now(), gconstDDMMYYYY) + "','RM_Sales','" + LocalBN + "',3,0," + Str(GoodInvCnt) & _
    ",1,0,0,1,0,'',''," + Str(bval) + ",0,0,'" + Format(Now(), gconstDDMMYYYY) + "'," & _
    "0,'" + Format(Now(), gconstDDMMYYYY) + "','" + Format(Now(), gconstDDMMYYYY) + "',0," + Str(GoodInvCnt) + "," + Str(bval) + "," & _
    "0,1)"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' Create batch header record in spbatches

TSQL = "INSERT INTO dbo_spbatches (spbatchno,batchdate,printed) VALUES (" & _
    "'" + LocalBN + "','" + Str(Now()) + "',0)"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'Update order header suppress flags
If Not (rsOrdHeaders.EOF And rsOrdHeaders.BOF) Then
    rsOrdHeaders.MoveLast
    rsOrdHeaders.MoveFirst
    Do While Not rsOrdHeaders.EOF
        TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsOrdHeaders!Orderno) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        rsOrdHeaders.MoveNext
    Loop
End If

'Check if any incomplete coff_lines exist for coff_headers referenced in
'this posting session, If not, then mark the coff_header as complete
qsql = "SELECT * FROM SPPTmp"
Set rscfs = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
If rscfs.EOF And rscfs.BOF Then
    GoTo SkipCoffs
End If
rscfs.MoveLast
rscfs.MoveFirst

Do While Not rscfs.EOF
    qsql = "SELECT branch FROM dbo_coff_line WHERE branch='" + gstrBranchNumber + "' AND " & _
    "coff_no=" + Str(rscfs!coff_no) + " AND " & _
    "complete=0"
    Set rsincompletecoffs = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsincompletecoffs.BOF And rsincompletecoffs.EOF Then
        'There aren't any incomplete coff_lines, so mark coff_header
        TSQL = "UPDATE dbo_coff_header SET recordchanged=2,complete=-1,modifdt='" + Str(Now()) + "' WHERE " & _
        "branch='" + gstrBranchNumber + "' AND coff_no=" + Str(rscfs!coff_no)
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    End If
    rscfs.MoveNext
Loop
SkipCoffs:

On Error GoTo 0
Screen.MousePointer = 1
MsgBox Trim(Str(GoodInvCnt)) + " Invoices Posted in batch:" + Trim(LocalBN), vbOKOnly, "Processing complete"
If BadInvCnt > 0 Then
    MsgBox Trim(Str(BadInvCnt)) + " Invoices failed to post and remain in tmp files", vbOKOnly, "Warning"
End If
btnPost.Enabled = True

Unload SPInvPostTrx

End Sub

Private Sub Form_Load()

SPInvPostTrx.Top = 1000
SPInvPostTrx.Left = 500

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsSIHeadtmp = Nothing
Set rsTmp = Nothing
Set rsSIDettmp = Nothing
Set rsCoffLine = Nothing
Set rsinvompletecoffs = Nothing
Set rspymtrm = Nothing
Set rsDiscountTerms = Nothing
Set rsglsal = Nothing
Set rsglbal = Nothing
Set rsTX00201 = Nothing
Screen.MousePointer = vbNormal
End Sub

Sub CloseSPInvPost()
    Screen.MousePointer = 1
    wsCM.Rollback
    Unload SPInvPostTrx
End Sub
