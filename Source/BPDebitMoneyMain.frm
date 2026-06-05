VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPDebitMoneyMain 
   Caption         =   "Money Held Debit Note"
   ClientHeight    =   4875
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7590
   Icon            =   "BPDebitMoneyMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4875
   ScaleWidth      =   7590
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkOpenOrdersOnly 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Open Orders only"
      ForeColor       =   &H80000008&
      Height          =   252
      Left            =   1680
      TabIndex        =   12
      Top             =   1080
      Value           =   1  'Checked
      Width           =   1572
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save and Post Debit Note"
      Height          =   495
      Left            =   5460
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   4320
      Width           =   2055
   End
   Begin VB.TextBox txtComment 
      Height          =   2355
      Left            =   1740
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   10
      TabStop         =   0   'False
      Text            =   "BPDebitMoneyMain.frx":0442
      Top             =   1800
      Width           =   5715
   End
   Begin VB.ComboBox cmbDeals 
      Height          =   288
      Left            =   1740
      Style           =   2  'Dropdown List
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   1440
      Width           =   2655
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   6660
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   60
      Width           =   855
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   315
      Left            =   1740
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   60
      Width           =   4575
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   255
      Left            =   1740
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   420
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtNetValue 
      Height          =   255
      Left            =   1740
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   720
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin VB.Label Label4 
      Caption         =   "Comments to Supplier"
      Height          =   432
      Left            =   60
      TabIndex        =   9
      Top             =   1800
      Width           =   1632
   End
   Begin VB.Label Label2 
      Caption         =   "Order No"
      Height          =   252
      Left            =   0
      TabIndex        =   8
      Top             =   1440
      Width           =   732
   End
   Begin VB.Label Label5 
      Caption         =   "Held Amount"
      Height          =   255
      Left            =   60
      TabIndex        =   6
      Top             =   780
      Width           =   2055
   End
   Begin VB.Label Label3 
      Caption         =   "Debit Note Date"
      Height          =   255
      Left            =   60
      TabIndex        =   4
      Top             =   420
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   735
   End
End
Attribute VB_Name = "BPDebitMoneyMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub btncancel_Click()
Unload BPDebitMoneyMain
End Sub

Private Sub btnsave_Click()

' This Money Held Debit Note type creates
'   a Debit Note header in dbo_bpdbcrhead
'   a Debit Note line in dbo_bpdbcrdet
'   a Dynamics batch of one
'   it does NOT update trnlogbp

Dim TrxReason As String
Dim rsBPBN As Recordset, rsTgl As Recordset, rsSkVal As Recordset, rsValGL As Recordset

If verify_string(Trim(txtComment), Me.Caption) = False Then Exit Sub

If Trim(cmbSupplier) = "" Then
    MsgBox "Please identify the supplier", vbOKOnly, "Required Data"
    cmbSupplier.SetFocus
    Exit Sub
End If

If Not IsDate(txtDocDate) Then
    MsgBox "The debit note date must be a valid date", vbOKOnly, "Required Data"
    txtDocDate.SetFocus
    Exit Sub
End If


If Not IsNumeric(txtNetValue) Then
    MsgBox "The held amount must be a entered", vbOKOnly, "Required Data"
    txtNetValue.SetFocus
    Exit Sub
End If

' 20/10/03 - next test added

If txtNetValue <= 0 Then
    MsgBox "Must be a positive amount", vbOKOnly, "Amount"
    txtNetValue.SetFocus
    Exit Sub
End If

If Trim(cmbDeals) = "" Then
    MsgBox "Please identify the order number", vbOKOnly, "Required Data"
    cmbDeals.SetFocus
    Exit Sub
End If

If Len(Trim(txtComment)) < 10 Then
    MsgBox "Please enter a sizable comment", vbOKOnly, "Required Data"
    txtComment.SetFocus
    Exit Sub
End If

If Format(txtDocDate, gconstDDMMYYYY) > PLEndDate Then
        MsgBox "The debit note date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
        Exit Sub
End If
    
If Format(txtDocDate, gconstDDMMYYYY) < PLStartDate Then
        If MsgBox("This old debit note date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
            txtDocDate = PLStartDate
        Else
            Exit Sub
        End If
End If
        
btnsave.Enabled = False

TrxReason = "H"
gstrDocumentDescriptionText = "Money Held"

' Get next Debit Note Number - (only one series, branch is ignored)
Call getSysNos("BPDB")
' add in branch number as well so even if 2 users hit at same time the numbers will
' be different
gstrNewDebitNoteNo = "DN" & gstrBranchNumber & Trim(Str(rsSysNos!numval))
Call incrementSysNos("BPDB")
gstrDocnumbr = Trim(cmbDeals) & "/" & Trim(gstrNewDebitNoteNo)

' Check that the new Debit Note No is now unique accross the ledger
Call getPMMstrCNTRLNUM(gstrNewDebitNoteNo)
If OK Then
    MsgBox "The debit note number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If

' Check that the document number is unique
Call getPMMstrDOCNUMBR(gstrDocnumbr)
If OK Then
    MsgBox "The document number is not unique in Dynamics!", vbOKOnly, "Doc Number Integrity"
    Exit Sub
End If

' Get Batch number and increment
Call getSysNos("BPBN" & gstrBranchNumber)
gstrBatchNumber = "BPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))
Call incrementSysNos("BPBN" & gstrBranchNumber)

' Get supplier details here for Intrastat settings,
Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then
    MsgBox "Cant save", , "Cant find supplier record"
    Screen.MousePointer = 1
    Exit Sub
End If

'  force UK Exempt VAT details
gstrTaxDtlID = "UKINPUTEXEMPT"

' setintrastat sets gintectrx to 0 or 1
Call setIntrastat(rsSupplier!Txrgnnum, Left(cmbSupplier, 10))
' override the intrastat flag so no intrastat ever created for a credit note
' because we never return goods
gintECTRX = 0

' get the currency record for this header to get CURRNIDX which is used
' by all distribution records below, even gbp
gstrCURNCYID = "GBP"
Call getCurrency(gstrCURNCYID)

' round and apply last check
gcurnetgbp = CCur(Format(txtNetValue, "########0.00"))
gcurtaxgbp = 0
gcurgrossgbp = gcurnetgbp
If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
    MsgBox "Invoice GBP doesn't add up", , "Cant save"
    Exit Sub
End If
gcurNetCurncy = gcurnetgbp
gcurTaxCurncy = gcurtaxgbp
gcurGrossCurncy = gcurgrossgbp
If gcurNetCurncy + gcurTaxCurncy <> gcurGrossCurncy Then
    MsgBox "Invoice Currency doesn't add up", , "Cant save"
    Exit Sub
End If

gdtmTaxDate = CDate(Format(txtDocDate, gconstDDMMYYYY))
' set due date
gdtmDueDate = gdtmTaxDate

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkOrderNumber As String
Dim wrkSalespersonCode As String
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkOrderNumber = cmbDeals
        wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
        wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPDebitMoneyMain.btnsave_Click" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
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
Call getTaxActIndx(gstrTaxDtlID)

'**********************************************************************************************

' BATCH_HEADER
Call createBatchHeader(Now, gconstPMSource, gstrBatchNumber, gconstPMSeries, "LCA", 1, txtNetValue)

' PM_KEY_MSTR
Call createPMkeyMstr(gstrNewDebitNoteNo, gconstPMdoctypeDebitNote, Left(cmbSupplier, 10), gstrDocnumbr, gdtmTaxDate)

' PM_TRANSACTION_WORK
Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, gstrNewDebitNoteNo, gstrDocumentDescriptionText, Left(cmbSupplier, 10), gstrDocnumbr, gconstPMdoctypeDebitNote, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)

' PM_DISTRIBUTION_WORK_OPEN Purchase Value Record
glngSequenceNumber = 0
Call createPMDistribution(DBName, gstrNewDebitNoteNo, gcurnetgbp, 0, gcurNetCurncy, 0, PurchActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)

' PM_DISTRIBUTION_WORK_OPEN Purchase Tax Record
Call createPMDistribution(DBName, gstrNewDebitNoteNo, gcurtaxgbp, 0, gcurTaxCurncy, 0, glngTaxActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)

' PM_DISTRIBUTION_WORK_OPEN Creditor Balance Record
Call createPMDistribution(DBName, gstrNewDebitNoteNo, 0, gcurgrossgbp, 0, gcurGrossCurncy, CreditorActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)

'PM_TAX_WORK Record
Call createPMTax(gstrNewDebitNoteNo, gconstPMdoctypeDebitNote, Left(cmbSupplier, 10), gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)

'***********************************************************************************************

' Dynamics batch written - now create the Debit note header and line

' Save Debit Note Header in dbo_bpdbcrhead

TSQL = "INSERT INTO dbo_bpdbcrhead (Printed,IntInvNo,InvoiceDate" & _
    ",Supplier,Branch,NetValue,TaxValue,GrossValue,BPCurncyID,TxDtlID,TxDtlPerc,CreatdDt," & _
    "CreatdBy,ModifDt,ModifBy,TrxType,Frozen,Reason,DocType,Notes,supplrinvno) VALUES (" & _
    "0,'" & gstrNewDebitNoteNo & "'," & _
    "'" + Format(txtDocDate, gconstDDMMYYYY) + "'," & _
    "'" + Left(cmbSupplier, 10) + "'," & _
    "'" + gstrBranchNumber + "'," & _
    Format(txtNetValue, "#########0.00") + "," & _
    Format(0, "#########0.00") + "," & _
    Format(txtNetValue, "#########0.00") + "," & _
    "''," & _
    "'" + Trim(gstrTaxDtlID) + "',"
TSQL = TSQL + Format(0, "######0.00") + "," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',5,0," & _
    "'" + TrxReason + "'," & _
    "'D'," + """" + Trim(txtComment) + """" + ",'NONE')"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
' Create Debit Note detail line

TSQL = "INSERT INTO dbo_bpdbcrdet (Branch,OrderType,IntInvNo,AdviceNote,OrderNo,Line,Rev,Coff_No" & _
    ",Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
    ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
    "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer," & _
    "HaulPer,Qty,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP" & _
    ",CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID," & _
    "BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE," & _
    "Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd," & _
    "OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,ucamt,reversed,debitref) VALUES ("
    
    TSQL = TSQL + "'" + gstrBranchNumber + "'," & _
    "'" + rsOrdHead!OrderType + "'," & _
    "'" & gstrNewDebitNoteNo & "'," & _
    "'N/A'," & _
    "'" + Trim(rsOrdHead!Orderno) + "'," & _
    Trim(Str(0)) + "," & _
    "'" + Trim(0) + "'," & _
    Str(0) + "," & _
    Trim(Str(0)) + "," & _
    Trim(Str(1)) + "," & _
    "'N/A'," & _
    "'" + Trim(Left(cmbSupplier, 10)) + "'," & _
    "'N/A'," & _
    Trim(Str(0)) + "," & _
    "'N/A'," & _
    "'N/A'," & _
    "'N/A'," & _
    "'Money held debit note'" + "," & _
    "''," & _
    "'',"
    
    TSQL = TSQL + Trim(Str(txtNetValue)) + "," & _
    Trim(Str(txtNetValue)) + "," & _
    "0," & _
    Trim(Str(0)) + "," & _
    Trim(Str(0)) + "," & _
    "0," & _
    Trim(Str(0)) + "," & _
    Trim(Str(0)) + "," & _
    "0," & _
    Trim(Str(0)) + "," & _
    Trim(Str(0)) + "," & _
    "0,"
    
    TSQL = TSQL + "'l/sum'," & _
    "'l/sum'," & _
    Trim(Str(1)) + "," & _
    Format(txtNetValue, "#########0.00") + "," & _
    Format(txtNetValue, "#########0.00") + "," & _
    "0," & _
    Format(0, "#########0.00") + "," & _
    Format(0, "#########0.00") + "," & _
    "0," & _
    Format(0, "#########0.00") + "," & _
    Format(0, "#########0.00") + "," & _
    "0," & _
    Format(0, "#########0.00") + "," & _
    Format(0, "#########0.00") + "," & _
    "0,"
    
    TSQL = TSQL + "0," & _
    "'E'," & _
    "''," & _
    "''," & _
    "''," & _
    "'" + Trim(rsOrdHead!Salesperson1) + "'," & _
    "'" + Trim(rsOrdHead!Salesperson2) + "'," & _
    "'" + Trim(rsOrdHead!Salesperson3) + "'," & _
    "''," & _
    Trim(Str(0)) + "," & _
    "'N/A',"
    
    TSQL = TSQL + "'N/A'," & _
    "'N/A'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    Trim(Str(0)) + "," & _
    Trim(Str(0)) + ",0,'N/A')"
    
dbCM.Execute TSQL, dbSeeChanges

Unload BPDebitMoneyMain

End Sub

Private Sub cmbDeals_Click()
qsql = "SELECT * FROM dbo_sop_header WHERE orderno='" + Trim(cmbDeals) + "'"
Set rsOrdHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsOrdHead.BOF And rsOrdHead.EOF Then
    MsgBox "Cannot find order details", vbOKOnly, "Missing Data"
End If
End Sub

Private Sub cmbDeals_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtComment.SetFocus

End Sub

Private Sub cmbSupplier_Click()

' make recordset of all orders from this branch for this supplier

' look in suppliers recordset first, then haulier second if none found

Screen.MousePointer = 11
DoEvents

qsql = "SELECT orderno,status2 FROM dbo_sop_header WHERE supplier='" + Left(cmbSupplier, 10) + "' AND " & _
    "branch='" + gstrBranchNumber + "' ORDER BY orderno"
Set rsOrdHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsOrdHead.BOF And rsOrdHead.EOF Then

    ' no supplier orders found so is he a haulier ?

    qsql = "SELECT orderno,status2 FROM dbo_sop_header WHERE haulier='" + Left(cmbSupplier, 10) + "' AND " & _
        "branch='" + gstrBranchNumber + "' ORDER BY orderno"
    Set rsOrdHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsOrdHead.BOF And rsOrdHead.EOF Then
        MsgBox "No orders exist for this supplier", vbOKOnly, "No data"
        Screen.MousePointer = 1
        Exit Sub
    End If

End If
        
cmbdeals_populate:
        
    cmbDeals.Clear
    rsOrdHead.MoveFirst
    Do Until rsOrdHead.EOF
        If chkOpenOrdersOnly Then
            If Trim(rsOrdHead!status2) = "Y" Then GoTo nextOrder
        End If
        cmbDeals.AddItem rsOrdHead!Orderno
nextOrder:
        rsOrdHead.MoveNext
    Loop
Screen.MousePointer = 1

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtDocDate.SetFocus

End Sub

Private Sub Form_Load()

' populate the suppliers combo
If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        rsAllSuppliers.MoveNext
    Loop
End If


' clear the comments box
txtComment = ""

txtDocDate = Format(Now, gconstDDMMYYYY)

End Sub

Private Sub txtComment_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cmbSupplier.SetFocus

End Sub

Private Sub txtDocDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtNetValue.SetFocus

End Sub

Private Sub txtNetValue_Change()
If Not IsNumeric(txtNetValue) Then
    txtNetValue = 0
End If
End Sub



Private Sub txtNetValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cmbDeals.SetFocus

End Sub
