VERSION 5.00
Begin VB.Form AgentInvoiceInput 
   Caption         =   "Input Invoice from Agent"
   ClientHeight    =   7710
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11430
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7710
   ScaleWidth      =   11430
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnsaveCredit 
      Caption         =   "&Save and Post Credit Note"
      Height          =   495
      Left            =   4680
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   6960
      Width           =   2055
   End
   Begin VB.TextBox txtSchedule 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   4320
      TabIndex        =   23
      Top             =   5760
      Width           =   1575
   End
   Begin VB.TextBox txtLineTotal 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      TabIndex        =   22
      Top             =   5760
      Width           =   1575
   End
   Begin VB.TextBox txtPayTerms 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   720
      TabIndex        =   18
      Top             =   6960
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtVATRate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   7320
      TabIndex        =   16
      Top             =   720
      Width           =   855
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save Invoice"
      Height          =   495
      Left            =   6960
      TabIndex        =   15
      Top             =   6960
      Width           =   1575
   End
   Begin VB.TextBox txtGrossValue 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9600
      TabIndex        =   14
      Top             =   1200
      Width           =   1575
   End
   Begin VB.TextBox txtVATValue 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   405
      Left            =   5880
      TabIndex        =   13
      Top             =   1200
      Width           =   1575
   End
   Begin VB.TextBox txtNetValue 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2160
      TabIndex        =   12
      Top             =   1200
      Width           =   1575
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   8760
      TabIndex        =   11
      Top             =   6960
      Width           =   1575
   End
   Begin VB.TextBox txtDueDate 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9600
      TabIndex        =   9
      Top             =   720
      Width           =   1575
   End
   Begin VB.ListBox lstSchedules 
      Appearance      =   0  'Flat
      Height          =   3735
      Left            =   480
      TabIndex        =   8
      Top             =   1800
      Width           =   10815
   End
   Begin VB.TextBox txtInvoiceDate 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9600
      TabIndex        =   4
      Top             =   240
      Width           =   1575
   End
   Begin VB.TextBox txtSupplierInvoice 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Top             =   720
      Width           =   1575
   End
   Begin VB.TextBox txtVATCode 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   4680
      TabIndex        =   3
      Top             =   720
      Width           =   1335
   End
   Begin VB.TextBox txtSupplierName 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2160
      TabIndex        =   2
      Top             =   240
      Width           =   4695
   End
   Begin VB.TextBox txtSupplier 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   480
      TabIndex        =   1
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label Label9 
      Caption         =   "Net line total"
      Height          =   615
      Left            =   480
      TabIndex        =   24
      Top             =   5760
      Width           =   1455
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   375
      Left            =   8520
      TabIndex        =   21
      Top             =   1200
      Width           =   735
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   375
      Left            =   5160
      TabIndex        =   20
      Top             =   1200
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "Net from Supplier Invoice"
      Height          =   375
      Left            =   480
      TabIndex        =   19
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label Label5 
      Caption         =   "VAT Rate"
      Height          =   375
      Left            =   6240
      TabIndex        =   17
      Top             =   720
      Width           =   1095
   End
   Begin VB.Label Label4 
      Caption         =   "Due Date"
      Height          =   375
      Left            =   8520
      TabIndex        =   10
      Top             =   720
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "Supplier Invoice No"
      Height          =   375
      Left            =   480
      TabIndex        =   7
      Top             =   720
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "VAT Code"
      Height          =   375
      Left            =   3840
      TabIndex        =   6
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Invoice Date"
      Height          =   375
      Left            =   8520
      TabIndex        =   5
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "AgentInvoiceInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public blnIsInvoice As Boolean

Private Sub Form_Load()
    If blnIsInvoice Then
        cmdSave.Visible = True
        btnsaveCredit.Visible = False
    Else
        cmdSave.Visible = False
        btnsaveCredit.Visible = True
    End If
End Sub

Private Sub btnsaveCredit_Click()
' Several jobs to do here:
' Mark associated debit notes as reversed in dbo_bpdbcrdet
' Raise debit note reversal in trnlogbp ( not for money held debit note )
' Create credit note record in trnlogbp
' Create dynamics batch of 1 credit note
' If 'Extra Discount' or 'Money Held' type, create Dynamics batches each holding 1 debit note
'   reversal for each Debit Note being credited

Dim strListOfReversalOrders As String
Dim strNewRVDebitNote As String         ' used as unique Voucher Number for reversing Debits

Dim curNetTotalGBP As Currency          ' used for adding up detail line values
Dim curTaxTotalGBP As Currency
Dim curGrossTotalGBP As Currency
Dim DebitNoteReversalDate As Date
Dim rsOriginalDebitNoteHeader As Recordset


If Trim(txtSupplierInvoice) = "" Then
    MsgBox "Please enter the supplier's credit note number", vbOKOnly, "Required Data"
    txtSupplierInvoice.SetFocus
    Exit Sub
End If

If Not IsDate(txtInvoiceDate) Then
    MsgBox "Please enter a valid date", vbOKOnly, "Bad Data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtNetValue) Or Not IsNumeric(txtVATValue) Or Not IsNumeric(txtGrossValue) Then
    MsgBox "A numeric field has non numeric data inside", vbOKOnly, "Bad data"
    Exit Sub
End If

If Format(txtNetValue, "########0.00") - Format(txtLineTotal * -1, "########0.00") <> 0 Then
    MsgBox "The Nett does not equal the total goods, cannot save", vbOKOnly, "Uneven debit note"
    txtNetValue.SetFocus
    Exit Sub
End If

If CCur(txtVATValue) + CCur(txtNetValue) + CCur(txtGrossValue) = 0 Then
    MsgBox "Cannot save with no value", vbOKOnly, "Required data"
    Exit Sub
End If

If Trim(txtVATCode) = "" Then
    MsgBox "There is no tax code selected", vbOKOnly, "Required data"
    txtVATCode.SetFocus
    Exit Sub
End If

If Format(txtInvoiceDate, gconstDDMMYYYY) > PLEndDate Then
    MsgBox "The credit note date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
    Exit Sub
End If
    
If Format(txtInvoiceDate, gconstDDMMYYYY) < PLStartDate Then
    If MsgBox("This old credit note date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
        txtInvoiceDate = PLStartDate
    Else
        Exit Sub
    End If
End If

' the VAT code was set from the Debit Note  - check that it is valid
If Not VATCodeIsValid(txtVATCode, "PM") Then
    MsgBox txtVATCode, , "Invalid Debit Note VAT Code"
    Exit Sub
End If

' the VAT code for the Credit Note can be overidden - check that it is valid
If Not VATCodeIsValid(txtVATCode, "PM") Then
    MsgBox txtVATCode, , "Invalid Credit Note VAT Code"
    Exit Sub
End If
' set taxDtlID and gcurTXDTLPCT for Credit Note using the VAT code displayed on the screen
gstrTaxDtlID = Trim(txtVATCode)
Call getTaxActIndx(gstrTaxDtlID)

' check selected VAT rate matches values on supplier credit note
If Not VATRateIsReasonable(CCur(txtNetValue), CCur(txtVATValue), gcurTXDTLPCT) Then
    MsgBox "Save aborted", , "VAT rate looks wrong"
    Exit Sub
End If

' Attempt to make the Credit Note unique by adding the suppliers code to it
' This could be done better
' vchnumbr is 17 characters max and must hold a truly unique Credit Note number
txtSupplierInvoice = UCase(txtSupplierInvoice) ' 30/11/05
txtSupplierInvoice.MaxLength = 16
txtSupplierInvoice = Left(Trim(txtSupplierInvoice), 11) & Left(txtSupplier, 5)

'Check if credit note number is now unique accross ledger

Call getPMMstrCNTRLNUM(txtSupplierInvoice)
If OK Then
    MsgBox "The supplier's credit note number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If

btnsaveCredit.Enabled = False


gstrDocnumbr = ""

' rsAgentScheduleLines is the recordset of debit notes in the top window held in tmp_bpcrdb
' one credit note could reverse many debit notes

rsAgentScheduleLines.MoveLast
rsAgentScheduleLines.MoveFirst

' store the first (and probably only) debit note in description text for the invoice
gstrDocumentDescriptionText = "Std Debit Note " & Trim(txtSupplierInvoice) 'Trim(rsAgentScheduleLines!DebitRef)

' make up the list of orders on the debit notes being credited
Do While Not rsAgentScheduleLines.EOF
    If Trim(gstrDocnumbr) = "" Then
        gstrDocnumbr = Trim(rsAgentScheduleLines!Orderno)
    Else
        If InStr(1, gstrDocnumbr, Trim(rsAgentScheduleLines!Orderno)) = 0 Then
            gstrDocnumbr = Trim(gstrDocnumbr) + "," + Trim(rsAgentScheduleLines!Orderno)
        End If
    End If
    rsAgentScheduleLines.MoveNext
Loop
    
gstrDocnumbr = Left(gstrDocnumbr, (19 - Len(Trim(txtSupplierInvoice))))
gstrDocnumbr = Trim(gstrDocnumbr) + "/" + Trim(txtSupplierInvoice)

' Check if the list of orders in DynDocNo will conflict
' Don't believe that this would screw up Dynamics but is a good check that a Credit Note
' number is being entered for a second time

' check that the new  docnumbr is unique
Call getPMMstrDOCNUMBR(gstrDocnumbr)
If OK Then
    MsgBox "The deal/credit no. on this transaction is a duplicate of an existing document number, please amend the credit note number", vbOKOnly, "Duplicate Document Number"
    Exit Sub
End If

' Get Batch number. Batch numbers are shared with Purchase Invoices
Call getSysNos("BPBN" & gstrBranchNumber)
Call incrementSysNos("BPBN" & gstrBranchNumber)
gstrBatchNumber = "BPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))

' Supplier Intrastat stuff
    
Call getSupplier(Left(txtSupplier, 10))
If Not OK Then Exit Sub
    
' setIntrastat sets gintECTRX to 0 or 1
Call setIntrastat(rsSupplier!Txrgnnum, Left(txtSupplier, 10))
' override the intrastat flag so no intrastat ever created for a credit note
' because we never return goods
gintECTRX = 0
    
       
' currency is held in the piheadtmp record
    ' get the currency record for this header to get CURRNIDX which is used
    ' by all distribution records below, even gbp

gstrCURNCYID = "GBP"
Call getCurrency(gstrCURNCYID)
    
' round GBP and apply last check

gcurnetgbp = CCur(Format(txtNetValue, "########0.00"))
gcurtaxgbp = CCur(Format(txtVATValue, "########0.00"))
gcurgrossgbp = CCur(Format(txtGrossValue, "########0.00"))
If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
    MsgBox "Credit Note GBP doesn't add up", , "Cant save "
    Exit Sub
End If
        
gcurNetCurncy = gcurnetgbp
gcurTaxCurncy = gcurtaxgbp
gcurGrossCurncy = gcurgrossgbp
If gcurNetCurncy + gcurTaxCurncy <> gcurGrossCurncy Then
    MsgBox "Credit Note Currency doesn't add up", , "Cant save "
    Exit Sub
End If

' set Dynamics Credit Note date to date on the screen which is the date on the supplier paper copy
' and has already been forced into an open period if necessary

gdtmTaxDate = CDate(Format(txtInvoiceDate, gconstDDMMYYYY))
gdtmDueDate = CDate(Format(txtInvoiceDate, gconstDDMMYYYY))
        
' get nominal indexes for this new Credit Note

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkOrderNumber As String
Dim wrkSalespersonCode As String
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkOrderNumber = BPCreditMain.grdCredits.TextMatrix(1, 2)
        wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
        wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPCreditMain.btnsave_Click (1)" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
        wrkSalesTerritory = Trim(gstrBranchNumber)
        End If
        
    Case Else
        wrkSalesTerritory = gstrBranchNumber
End Select
Call getPurchActIndx(wrkSalesTerritory, gdtmTaxDate)
Call getCreditorActIndx(wrkSalesTerritory, gdtmTaxDate)
'#######################################################################

'Call getPurchActIndx(gstrBranchNumber)
'Call getCreditorActIndx(gstrBranchNumber)

'***********************************************************************************************

' CREATE DYNAMICS CREDIT NOTE

' this batch will have 1 credit note only
' Each Debit Note is created in its own batch later

' Batch Header
Call createBatchHeader(Now, gconstPMSource, gstrBatchNumber, gconstPMSeries, "LCA", 1, gcurgrossgbp)

' CREDIT NOTE

' PM Key mstr
Call createPMkeyMstr(txtSupplierInvoice, gconstPMdoctypeCreditNote, Left(txtSupplier, 10), gstrDocnumbr, gdtmTaxDate)

' Credit Note Header
Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, txtSupplierInvoice, gstrDocumentDescriptionText, Left(txtSupplier, 10), gstrDocnumbr, gconstPMdoctypeCreditNote, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)

glngSequenceNumber = 0
' Purchase Distribution
Call createPMDistribution(DBName, txtSupplierInvoice, gcurnetgbp, 0, gcurNetCurncy, 0, PurchActIndx, Left(txtSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)

' VAT Distribution
Call createPMDistribution(DBName, txtSupplierInvoice, gcurtaxgbp, 0, gcurTaxCurncy, 0, glngTaxActIndx, Left(txtSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)

' Creditors Distribution
Call createPMDistribution(DBName, txtSupplierInvoice, 0, gcurgrossgbp, 0, gcurGrossCurncy, CreditorActIndx, Left(txtSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)

' Tax Work Record
Call createPMTax(txtSupplierInvoice, gconstPMdoctypeCreditNote, Left(txtSupplier, 10), gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)

' No Intrastat for Credit Notes because we don't send the goods back but sell them on

'***********************************************************************************************

' First, take care of marking,reversals and trnlogbp

strListOfReversalOrders = ""

' set off detail line accumulator
curNetTotalGBP = 0

' process each Debit Note from the top window

rsAgentScheduleLines.MoveLast
rsAgentScheduleLines.MoveFirst
Do While Not rsAgentScheduleLines.EOF

    ' make up list of orders for the DOCNUMBR fields
    If InStr(1, strListOfReversalOrders, Trim(txtSupplierInvoice)) = 0 Then 'Trim(rsAgentScheduleLines!DebitRef)) = 0 Then
        If Trim(strListOfReversalOrders) = "" Then
            strListOfReversalOrders = Trim(txtSupplierInvoice) 'Trim(rsAgentScheduleLines!DebitRef)
        Else
            strListOfReversalOrders = strListOfReversalOrders + "," + Trim(txtSupplierInvoice) 'Trim(rsAgentScheduleLines!DebitRef)
        End If
    End If
        
    ' Add the goods value of this debit note line into curNetTotalGBP
    curNetTotalGBP = curNetTotalGBP + CCur(Format(txtNetValue, "########0.00")) 'Format(rsAgentScheduleLines!Goodslinevalgbp + rsAgentScheduleLines!cranelinevalgbp + rsAgentScheduleLines!bandlinevalgbp + rsAgentScheduleLines!haullinevalgbp, "#########0.00")

    'Mark bpdbcrdet record as reversed
    TSQL = "UPDATE dbo_bpdbcrdet SET reversed=1 WHERE " & _
        "branch='" + rsAgentScheduleLines!branch + "' AND " & _
        "intinvno='" + Trim(txtSupplierInvoice) + "' AND " & _
        "advicenote='" + rsAgentScheduleLines!AdviceNote + "' AND " & _
        "orderno='" + rsAgentScheduleLines!Orderno + "' AND " & _
        "line=" + Str(rsAgentScheduleLines!Line) + " AND " & _
        "rev='" + rsAgentScheduleLines!Rev + "' AND " & _
        "coff_no=" + Str(rsAgentScheduleLines!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsAgentScheduleLines!COFF_Suffix) + " AND " & _
        "seqno=" + Str(rsAgentScheduleLines!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Start Creation of a trnlogbp record for debit note reversal - not if 'Money held'
    
'    qsql = "SELECT * FROM dbo_bpdbcrhead WHERE intinvno='" + Trim(txtSupplierInvoice) + "'"
'    Set rsOriginalDebitNoteHeader = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'
'    qsql = "SELECT * FROM dbo_bpdbcrdet WHERE " & _
'        "branch='" + rsAgentScheduleLines!branch + "' AND " & _
'        "intinvno='" + Trim(txtSupplierInvoice) + "' AND " & _
'        "advicenote='" + rsAgentScheduleLines!AdviceNote + "' AND " & _
'        "orderno='" + rsAgentScheduleLines!Orderno + "' AND " & _
'        "line=" + Str(rsAgentScheduleLines!Line) + " AND " & _
'        "rev='" + rsAgentScheduleLines!Rev + "' AND " & _
'        "coff_no=" + Str(rsAgentScheduleLines!coff_no) + " AND " & _
'        "coff_suffix=" + Str(rsAgentScheduleLines!COFF_Suffix) + " AND " & _
'        "seqno=" + Str(rsAgentScheduleLines!seqno)
'    Set rsReverse = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'    If rsReverse.EOF And rsReverse.BOF Then
'        MsgBox "Cannot create Trnlogbp record for debit note reversal"
'        GoTo loopfail
'    Else
'        If rsOriginalDebitNoteHeader!reason <> "H" Then
'
'            ' set gintSalesSplit (% to salesperson1)
'            Call setSalesSplit(Trim(rsReverse!Orderno))
'
'
'            TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsReverse!Orderno) + "'"
'            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'
'            ' Get Date of original Debit Note record from trnlogbp
'            ' We set the reversal date to the same date as the original Debit Note
'
'            qsql = "SELECT SupplierInvoiceDate FROM dbo_trnlogbp WHERE " & _
'            "branch='" + rsAgentScheduleLines!branch + "' AND " & _
'            "intinvno='" + rsAgentScheduleLines!DebitRef + "' AND " & _
'            "advicenote='" + rsAgentScheduleLines!AdviceNote + "' AND " & _
'            "orderno='" + rsAgentScheduleLines!Orderno + "' AND " & _
'            "line=" + Str(rsAgentScheduleLines!Line) + " AND " & _
'            "rev='" + rsAgentScheduleLines!Rev + "' AND " & _
'            "coff_no=" + Str(rsAgentScheduleLines!coff_no) + " AND " & _
'            "coff_suffix=" + Str(rsAgentScheduleLines!COFF_Suffix) + " AND " & _
'            "seqno=" + Str(rsAgentScheduleLines!seqno)
'            Set rsTrnLogBP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'            If rsTrnLogBP.EOF And rsTrnLogBP.BOF Then
'                DebitNoteReversalDate = Format(#1/1/1900#, gconstDDMMYYYY)
'            Else
'                If IsNull(rsTrnLogBP!SupplierInvoiceDate) Then
'                    DebitNoteReversalDate = Format(#1/1/1900#, gconstDDMMYYYY)
'                Else
'                    DebitNoteReversalDate = Format(rsTrnLogBP!SupplierInvoiceDate, gconstDDMMYYYY)
'                End If
'            End If
'
'            ' Force the new Debit Note reversal date for trnlogbp into an open period
'
'            If Format(DebitNoteReversalDate, gconstDDMMYYYY) < Format(PLStartDate, gconstDDMMYYYY) Then
'                DebitNoteReversalDate = Format(PLStartDate, gconstDDMMYYYY)
'            Else
'                DebitNoteReversalDate = Format(DebitNoteReversalDate, gconstDDMMYYYY)
'            End If
'
'            ' Create Debit Note reversal line in trnlogbp
'
'            TSQL = "INSERT INTO dbo_trnlogbp (dynbchnum,SupplierInvoiceNo,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
'            "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
'            "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
'            "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
'            "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
'            "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
'            ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
'            ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
'            ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
'            ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
'            ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments) VALUES (" & _
'            "''," & _
'            "'" + Trim(txtSupplierInvoice) + "','" + Format(DebitNoteReversalDate, gconstDDMMYYYY) + "',"
'            TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
'            "'" + Trim(rsReverse!branch) + "'," & _
'            "'" + rsReverse!OrderType + "'," & _
'            "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsReverse!Orderno) + "'," & _
'            "'" + Trim(rsReverse!Orderno) + "/" + Trim(rsReverse!AdviceNote) + "'," & _
'            "'" + Trim(rsReverse!AdviceNote) + "'," & _
'            "'" + Trim(rsReverse!Orderno) + "'," & _
'            Trim(Str(rsReverse!Line)) + "," & _
'            "'" + Trim(rsReverse!Rev) + "',"
'            TSQL = TSQL + Str(rsReverse!coff_no) + "," & _
'            Trim(Str(rsReverse!COFF_Suffix)) + "," & _
'            Trim(Str(rsReverse!seqno)) + "," & _
'            "6," & _
'            "'" + Trim(rsReverse!customer) + "'," & _
'            "'" + Trim(rsReverse!customer) + "'," & _
'            "'" + Trim(rsReverse!Supplier) + "'," & _
'            "'" + Trim(rsReverse!Supplier) + "'," & _
'            "'" + Trim(rsReverse!works) + "'," & _
'            Trim(Str(rsReverse!TMBRickYard)) + "," & _
'            "'" + IIf(IsNull(rsReverse!prodcode), "", Trim(rsReverse!prodcode)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!sizeshape), "", Trim(rsReverse!sizeshape)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!analysiscode), "", Trim(rsReverse!analysiscode)) + "'," & _
'            """" + IIf(IsNull(rsReverse!Desc1), "", Trim(rsReverse!Desc1)) + """" + "," & _
'            "'" + IIf(IsNull(rsReverse!Desc2), "", Trim(rsReverse!Desc2)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!Desc3), "", Trim(rsReverse!Desc3)) + "'," & _
'            Format(rsReverse!GoodsGBP, "#########0.00") + "," + Format(rsReverse!GoodsOrderCurncyID, "#########0.00") + ",0," & _
'            Format(rsReverse!CraneGBP, "#########0.00") + "," + Format(rsReverse!CraneOrderCurncyID, "#########0.00") + ",0," & _
'            Format(rsReverse!BandGBP, "#########0.00") + "," + Format(rsReverse!BandOrderCurncyID, "#########0.00") + ",0," & _
'            Format(rsReverse!HaulGBP, "#########0.00") + "," + Format(rsReverse!HaulOrderCurncyID, "#########0.00") + ",0,"
'            TSQL = TSQL + "'" + Trim(rsReverse!BPper) + "'," & _
'            "'" + Trim(rsReverse!HaulPer) + "'," & _
'            Str(rsReverse!qty) + "," & _
'            Format(0, "#########0.00") + "," & _
'            Format(rsReverse!Goodslinevalgbp, "#########0.00") + "," + Format(rsReverse!goodslinevalordercurncyid, "#########0.00") + ",0," & _
'            Format(rsReverse!cranelinevalgbp, "#########0.00") + "," + Format(rsReverse!cranelinevalordercurncyid, "#########0.00") + ",0," & _
'            Format(rsReverse!bandlinevalgbp, "#########0.00") + "," + Format(rsReverse!bandlinevalordercurncyid, "#########0.00") + ",0," & _
'            Format(rsReverse!haullinevalgbp, "#########0.00") + "," + Format(rsReverse!haullinevalordercurncyid, "#########0.00") + ",0," & _
'            Str(rsReverse!Goodsmoved) + "," & _
'            "'" + rsReverse!DorE + "'," & _
'            "'" + IIf(IsNull(rsReverse!Plot), "", Trim(rsReverse!Plot)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!LiftStage), "", Trim(rsReverse!LiftStage)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!BuyersOrder), "", Trim(rsReverse!BuyersOrder)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!Salesperson1), "", Trim(rsReverse!Salesperson1)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!Salesperson2), "", Trim(rsReverse!Salesperson2)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!Salesperson3), "", Trim(rsReverse!Salesperson3)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!TMSpecifier), "", Trim(rsReverse!TMSpecifier)) + "'," & _
'            "0," & _
'            "'" + IIf(IsNull(rsReverse!shipmthd), "", Trim(rsReverse!shipmthd)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!OriginCountry), "", Trim(rsReverse!OriginCountry)) + "'," & _
'            "'" + IIf(IsNull(rsReverse!VehicleType), "", Trim(rsReverse!VehicleType)) + "'," & _
'            "''," & _
'            "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
'            TSQL = TSQL + "'R'," & _
'            "'" + rsReverse!DebitRef + "'," & _
'            "'" + "Reversal - " + Trim(rsReverse!DebitRef) + "')"
'            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'        End If
'    End If
    
    ' Now Create a matching trnlogbp record as a line of the credit note
    
    ' set gintSalesSplit (% to salesperson1)
    Call setSalesSplit(Trim(rsAgentScheduleLines!Orderno))
        
    TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsAgentScheduleLines!Orderno) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Create the Credit Note line in trnlogbp
    ' For trnlogbp use unadjusted screen date entered by operator from Suppliers paper copy
    ' The Dynamics Credit Note Date may have adjusted this to be in an open period
    
    TSQL = "INSERT INTO dbo_trnlogbp (DynBchNum,SupplierInvoiceNo,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
    "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
    "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
    "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
    "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
    "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
    ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
    ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
    ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
    ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
    ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments, BPCurrencyID) VALUES (" & _
    "'" + gstrBatchNumber + "'," & _
    "'" + Trim(txtSupplierInvoice) + "','" + Format(txtInvoiceDate, gconstDDMMYYYY) + "',"
    TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
    "'" + Trim(rsAgentScheduleLines!branch) + "'," & _
    "'B'," & _
    "'" + CStr(NextSequenceNumber) + "'," & _
    "'" + Trim(rsAgentScheduleLines!Orderno) + "/" + rsAgentScheduleLines!AdviceNote + "'," & _
    "'" + Trim(rsAgentScheduleLines!AdviceNote) + "'," & _
    "'" + Trim(rsAgentScheduleLines!Orderno) + "'," & _
    Trim(Str(rsAgentScheduleLines!Line)) + "," & _
    "'" + Trim(rsAgentScheduleLines!Rev) + "',"
    TSQL = TSQL + Str(rsAgentScheduleLines!coff_no) + "," & _
    Trim(Str(rsAgentScheduleLines!COFF_Suffix)) + "," & _
    Trim(Str(rsAgentScheduleLines!seqno)) + "," & _
    "7," & _
    "'" + Trim(rsAgentScheduleLines!customer) + "'," & _
    "'" + Trim(rsAgentScheduleLines!customer) + "'," & _
    "'" + Left(txtSupplier, 10) + "'," & _
    "'" + Left(txtSupplier, 10) + "'," & _
    "'REMIT'," & _
    Trim(Str(rsAgentScheduleLines!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!prodcode), "", Trim(rsAgentScheduleLines!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!sizeshape), "", Trim(rsAgentScheduleLines!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!analysiscode), "", Trim(rsAgentScheduleLines!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsAgentScheduleLines!Desc1), "", Trim(rsAgentScheduleLines!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!Desc2), "", Trim(rsAgentScheduleLines!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!Desc3), "", Trim(rsAgentScheduleLines!Desc3)) + "'," & _
    Format(txtNetValue, "#########0.00") + "," + Format(txtNetValue, "#########0.00") + ",0," & _
    "0,0,0," & _
    "0,0,0," & _
    "0,0,0,"
    TSQL = TSQL + "'l/sum'," & _
    "'l/sum'," & _
    Str(-1) + "," & _
    Format(-txtNetValue, "#########0.00") + "," & _
    Format(-txtNetValue, "#########0.00") + "," + Format(-txtNetValue, "#########0.00") + ",0," & _
    "0,0,0," & _
    "0,0,0," & _
    "0,0,0," & _
    Str(rsAgentScheduleLines!Goodsmoved) + "," & _
    "'" + rsAgentScheduleLines!DorE + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!Plot), "", Trim(rsAgentScheduleLines!Plot)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!LiftStage), "", Trim(rsAgentScheduleLines!LiftStage)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!BuyersOrder), "", Trim(rsAgentScheduleLines!BuyersOrder)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!Salesperson1), "", Trim(rsAgentScheduleLines!Salesperson1)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!Salesperson2), "", Trim(rsAgentScheduleLines!Salesperson2)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!Salesperson3), "", Trim(rsAgentScheduleLines!Salesperson3)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!TMSpecifier), "", Trim(rsAgentScheduleLines!TMSpecifier)) + "'," & _
    "0," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!shipmthd), "", Trim(rsAgentScheduleLines!shipmthd)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!OriginCountry), "", Trim(rsAgentScheduleLines!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsAgentScheduleLines!VehicleType), "", Trim(rsAgentScheduleLines!VehicleType)) + "'," & _
    "''," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
    TSQL = TSQL + "''," & _
    "''," & _
    "'" + "Credit Note - " + Trim(rsAgentScheduleLines!BuyersOrder) + "', 'GBP')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
loopfail:
    rsAgentScheduleLines.MoveNext
Loop




' Populate schedule records with suppliers invoice number

    Call SetAgentInvoice(txtSchedule, Trim(txtSupplierInvoice), CDate(txtInvoiceDate))
    DoEvents
    
' redisplay the list box in calling screen
    
    Call AgentUninvoicedSchedules.populateLstSchedules
    
    MsgBox "Saved OK", , "Agents Invoice"
    
    Unload Me

End Sub

Private Sub cmdCancel_Click()
Unload Me
End Sub


Private Sub cmdSave_Click()

Dim intFailReason As Integer
Dim strUniqueRef As String * 20
Dim boolOverCharge As Boolean
Dim boolUnderCharge As Boolean


' check all screen fields are valid
Call BPInvoiceChecks(txtSupplier, txtSupplierInvoice, txtInvoiceDate, txtDueDate, txtNetValue, txtVATValue, txtGrossValue, txtVATCode, txtVATRate, intFailReason)
If intFailReason <> 0 Then Exit Sub

' 09/02/2012 check linevalue is numeric
If Not IsNumeric(txtLineTotal) Then
    MsgBox "Total Line Value is not numeric", vbOKOnly, "Numeric data required"
    Exit Sub
End If

boolOverCharge = False
boolUnderCharge = False

' 09/02/2012 check linevalue = netvalue
If Val(txtLineTotal) <> Val(txtNetValue) Then

  ' temporary message follows to stop differences between line totals and supplier invoice being processed
  ' need to decide how to change the lines to match the supplier invoice
  ' could spread the difference over all lines or just add to the first one, probably easiest.
  ' add the difference to !AgentGBP when createPiDetTmp is called below
  
  'MsgBox "Call IT", , "Supplier Invoice not equal to line total"
  'Exit Sub
  
  If Val(txtLineTotal) > Val(txtNetValue) Then
    ' Line value total is greater than suppliers invoice so this is an undercharge
    If MsgBox("Press Yes to accept", vbYesNo, "Undercharge") = vbNo Then Exit Sub
    boolUnderCharge = True
  Else
    ' This is an overcharge, up to £10 is allowed
    If Val(txtNetValue) - Val(txtLineTotal) <= 10 Then
      If MsgBox("Press Yes to accept", vbYesNo, "Overcharge under £10") = vbNo Then Exit Sub
      boolOverCharge = True
    Else
      MsgBox "Please correct lines", , "Overcharge exceeds £10 limit"
      Exit Sub
    End If
  End If
Else
  ' Line total and suppliers invoice are equal so all well
End If

If Format(txtInvoiceDate, gconstDDMMYYYY) > PLEndDate Then
    MsgBox "The invoice date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
    Exit Sub
End If
    
If Format(txtInvoiceDate, gconstDDMMYYYY) < PLStartDate Then
    If MsgBox("This old invoice date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
        txtInvoiceDate = PLStartDate
    Else
        Exit Sub
    End If
End If

' get next internal invoice number
Call getSysNos("TMPBPIV")
Call incrementSysNos("TMPBPIV")
gstrInternalBPInvoiceno = Trim(gstrBranchNumber) + Trim(Str(rsSysNos!numval))

' The unique reference for this invoice is Supplier Invoice & first 5 characters of supplier code
strUniqueRef = Trim(txtSupplierInvoice) + Left(txtSupplier, 5)

' Check in pm_key_mstr to see if this Invoice is already being used in Dynamics and if so
' add extra characters to make it unique

    tmpSuppInvNo = MakePMVoucherUnique(Trim(strUniqueRef))
    If tmpSuppInvNo <> "" Then
        strUniqueRef = tmpSuppInvNo
    Else
        MsgBox "Sorry, the Supplier's Invoice Number is NOT unique in Dynamics and I am unable to change it automatically!", vbOKOnly, "Voucher Number Integrity"
        Screen.MousePointer = 1
        Exit Sub
    End If

' have another check in PM_KEY_MSTR using what we think is unique

    qsql = "SELECT cntrlnum FROM pm_key_mstr WHERE cntrlnum='" & Trim(strUniqueRef) & "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsTemp.EOF And rsTemp.BOF) Then
        MsgBox "The supplier's invoice number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
        Screen.MousePointer = 1
        Exit Sub
    End If

' Previous checks should have isolated a duplicate invoice attempt but we
' now check against our own internal invoice file.

    qsql = "SELECT intinvno FROM dbo_pihead WHERE supplrinvno = '" & Trim(strUniqueRef) & "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsTemp.BOF And rsTemp.EOF) Then
        MsgBox "This invoice number has been used. Cannot use again", vbOKOnly, "Duplicate Invoice"
        Screen.MousePointer = 1
        Exit Sub
    End If

' Check that this invoice hasnt already been entered and is waiting for batch posting in piheadtmp

    qsql = "SELECT supplrinvno FROM dbo_piheadtmp WHERE supplrinvno='" & Trim(strUniqueRef) & "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsTemp.EOF And rsTemp.BOF) Then
        MsgBox "The supplier's invoice number has been used on an unposted transaction!", vbOKOnly, "Duplicate Invoice"
        Screen.MousePointer = 1
        Exit Sub
    End If
    
' DynDocNo must be unique for this supplier so use our schedule number
    gstrDynDocNo = CheckDynDocNo(txtSchedule)

'Branch varible needs setting for creating the header
    EDI_Branch = Trim(GetBranchNumberFromLetters(Left(txtSchedule, 2)))

' Generate Invoice Header in piheadtmp
    Call createPiHeadTmp(gstrInternalBPInvoiceno, strUniqueRef, CDate(txtInvoiceDate), CDate(txtDueDate), txtSupplier, CCur(txtNetValue), CCur(txtVATValue), CCur(txtGrossValue), "GBP", txtVATCode, CCur(txtVATRate), gstrDynDocNo, "", 0, DBUser)

' Generate Invoice Lines in pidettmp

With rsAgentScheduleLines
        .MoveFirst
simon1:
        
        ' If over or undercharges add another line for the amount. Use product code etc from this first line
        gcurWork = Val(txtNetValue) - Val(txtLineTotal)
        
        If boolOverCharge Then
            Call createPiDetTmp("B", gstrInternalBPInvoiceno, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, 99, !customer, !Agent, "REMIT", !TMBRickYard, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, gcurWork, gcurWork, gcurWork, 0, 0, 0, 0, 0, 0, 0, 0, 0, "each", "l/sum", 1, 0, !DorE, !Plot, !LiftStage, !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, 0, !shipmthd, !OriginCountry, !VehicleType, 0, 0, !TMInvoiceNo, !AdviceNote, 0)
        End If
        If boolUnderCharge Then
            Call createPiDetTmp("B", gstrInternalBPInvoiceno, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, 99, !customer, !Agent, "REMIT", !TMBRickYard, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, -gcurWork, -gcurWork, -gcurWork, 0, 0, 0, 0, 0, 0, 0, 0, 0, "each", "l/sum", -1, 0, !DorE, !Plot, !LiftStage, !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, 0, !shipmthd, !OriginCountry, !VehicleType, 0, -gcurWork, !TMInvoiceNo, !AdviceNote, 0)
        End If
        
        Do Until .EOF
        ' calculate the theoretical Agents BP in gcurwork to pass to createPiDetTmp
        ' the theo BP in the real pihead/trnlogbp records doesnt contain this value so we are not double-counting
        gcurWork = Format(price(!qty, !AgentGBP, !AgentPer), "#########0.00")
        ' set Goodsmoved to 0 so qty purchase stats wont be affected
        Call createPiDetTmp("B", gstrInternalBPInvoiceno, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !COFF_Suffix, !seqno, !customer, !Agent, "REMIT", !TMBRickYard, !prodcode, !sizeshape, !analysiscode, !Desc1, !Desc2, !Desc3, !AgentGBP, !AgentGBP, !AgentEUR, 0, 0, 0, 0, 0, 0, 0, 0, 0, !AgentPer, "l/sum", !qty, 0, !DorE, !Plot, !LiftStage, !BuyersOrder, !Salesperson1, !Salesperson2, !Salesperson3, !TMSpecifier, !weightinkg, !shipmthd, !OriginCountry, !VehicleType, gcurWork, 0, !TMInvoiceNo, !AdviceNote, gcurWork)
        .MoveNext
        Loop
        DoEvents
End With




' Populate schedule records with suppliers invoice number

    Call SetAgentInvoice(txtSchedule, strUniqueRef, CDate(txtInvoiceDate))
    DoEvents
    
' redisplay the list box in calling screen
    
    Call AgentUninvoicedSchedules.populateLstSchedules
    
    MsgBox "Saved OK", , "Agents Invoice"
    
    Unload Me

End Sub



Private Sub txtDueDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtNetValue.SetFocus
End Sub


Private Sub txtDueDate_LostFocus()

If Not IsDate(txtDueDate) Then
    MsgBox "The invoice due date is not a valid date", vbOKOnly, "Bad data"
    txtDueDate.SetFocus
    Exit Sub
End If
If Not IsDate(txtInvoiceDate) Then
    MsgBox "The invoice date is not a valid date", vbOKOnly, "Bad data"
    txtDueDate.SetFocus
    Exit Sub
End If
If CDate(txtDueDate) < CDate(txtInvoiceDate) Then
    MsgBox "Due Date must be after Invoice Date", vbOKOnly, "Bad date"
    txtDueDate.SetFocus
    Exit Sub
End If
End Sub


Private Sub txtInvoiceDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtDueDate.SetFocus
End Sub

Private Sub txtInvoiceDate_LostFocus()

If IsDate(txtInvoiceDate) Then
    txtInvoiceDate = Format(txtInvoiceDate, gconstDDMMYYYY)
Else
    MsgBox txtInvoiceDate, , "Not a valid date"
    Exit Sub
End If

' if the invoice due date is empty then set it

If Not IsDate(txtDueDate) And IsDate(txtInvoiceDate) Then
  txtDueDate = Format(InvoiceDueDate(txtPayTerms, txtInvoiceDate), gconstDDMMYYYY)
End If

'  VAT Code in supplier record may have to be changed depending on invoice date

If IsDate(txtInvoiceDate) Then
    txtVATCode = amendBPVATCode(rsSupplier!taxschid, CDate(txtInvoiceDate))
    txtVATRate = getVatRate(txtVATCode)
End If

End Sub


Private Sub txtNetValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtVATValue.SetFocus
End Sub


Private Sub txtSupplierInvoice_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtSupplierInvoice = UCase(txtSupplierInvoice)
txtInvoiceDate.SetFocus
End Sub


Private Sub txtSupplierInvoice_LostFocus()
txtSupplierInvoice = UCase(txtSupplierInvoice)
End Sub


Private Sub txtVATValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtGrossValue.SetFocus
End Sub


