VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPDebitRevMain 
   Caption         =   "Debit Note Refused by Supplier"
   ClientHeight    =   7080
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14220
   Icon            =   "BPDebitRevMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7080
   ScaleWidth      =   14220
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtTaxCode 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   7320
      Locked          =   -1  'True
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   480
      Width           =   1695
   End
   Begin VB.TextBox txtTaxRate 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   9120
      Locked          =   -1  'True
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   480
      Width           =   615
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save and Post Refusals"
      Height          =   495
      Left            =   12120
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   6480
      Width           =   2055
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   315
      Left            =   1200
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   120
      Width           =   4575
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   12720
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   1335
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   255
      Left            =   7320
      TabIndex        =   2
      Top             =   120
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdDebits 
      Height          =   3315
      Left            =   0
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   3060
      Width           =   14160
      _ExtentX        =   24977
      _ExtentY        =   5847
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdReverse 
      Height          =   1815
      Left            =   -60
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   1080
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.Label Label5 
      Caption         =   "Tax Code"
      Height          =   255
      Left            =   6000
      TabIndex        =   11
      Top             =   480
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Deal No"
      Height          =   255
      Left            =   360
      TabIndex        =   7
      Top             =   3240
      Width           =   735
   End
   Begin VB.Line Line2 
      X1              =   -60
      X2              =   14040
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Line Line3 
      X1              =   -60
      X2              =   14040
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label3 
      Caption         =   "Reversal Date"
      Height          =   255
      Left            =   6000
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "BPDebitRevMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub btncancel_Click()
Unload BPDebitRevMain
End Sub

Private Sub btnsave_Click()

' rsReverse contains all Debit Notes that have been selected and are in the top grid

' For each record in rsReverse, need to :

'   set !Reversed flag in BPCreditDebit D type record,

'   If Reason IS NOT H=Money Held then
'   create a reversal record in trnlogbp

'   If Reason= E=Extra Discount or H=Money Held then
'   All reversed records chosen are summarised into only one Dynamics Debit Note Refusal
'   in its own Debit Note batch


gstrDocnumbr = ""
gcurnetgbp = 0

If rsReverse.BOF And rsReverse.EOF Then
    MsgBox "Cannot save with no data", vbOKOnly, "No Data"
    Exit Sub
End If

' check VAT code is valid
If Not VATCodeIsValid(txtTaxCode, "PM") Then
    MsgBox txtTaxCode, , "Invalid VAT Code"
    Exit Sub
End If

rsReverse.MoveFirst

' get the debit note header for the first Debit Note selected to find the type
' of debit note (reason)
qsql = "SELECT reason,BPCurncyID FROM dbo_bpdbcrhead WHERE intinvno='" + Trim(rsReverse!DebitRef) + "'"
Set rsDebitNoteHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsDebitNoteHead.BOF And rsDebitNoteHead.EOF Then
    MsgBox "Program aborting", , "Cant find debit note header " & Trim(rsReverse!DebitRef)
    Exit Sub
End If

' gstrNewDebitNoteNo is set in RestartForm, called by Form Load
' Only one Dynamics Debit note is created so it will be unique but we still suffix to it
' the Order Number from the first Debit Note selected ??
gstrNewDebitNoteNo = Trim(gstrNewDebitNoteNo) & "/" & Trim(rsReverse!Orderno)

'Check that gstrNewDebitNoteNo is now unique accross the ledger
Call getPMMstrCNTRLNUM(gstrNewDebitNoteNo)
If OK Then
    MsgBox "The debit note number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If

btnsave.Enabled = False

' set internal invoice number to the new number for all the selected refusal lines
TSQL = "UPDATE tmp_bpcrdb SET intinvno='" + Trim(gstrNewDebitNoteNo) + "'"
dbTMP.Execute TSQL, dbSeeChanges

' get same records but with the updated intinvno
qsql = "SELECT * FROM tmp_bpcrdb"
Set rsReverse = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
rsReverse.MoveLast
rsReverse.MoveFirst

' Process each refusal detail line for this supplier

Do While Not rsReverse.EOF

    ' make up the list of debit notes being refused for the Dynamics summary transaction
    
    If InStr(1, gstrDocnumbr, Trim(rsReverse!DebitRef)) = 0 Then
        If Trim(gstrDocnumbr) = "" Then
            gstrDocnumbr = Trim(rsReverse!DebitRef)
        Else
            gstrDocnumbr = Trim(gstrDocnumbr) + "," + Trim(rsReverse!DebitRef)
        End If
    End If
    SpecialBPNote = "Refusal - " + Trim(gstrDocnumbr)
    
    ' add the net goods value into the Dynamics batch accumulator
    gcurnetgbp = gcurnetgbp + Format(rsReverse!Goodslinevalgbp + rsReverse!cranelinevalgbp + rsReverse!bandlinevalgbp + rsReverse!haullinevalgbp, "#########0.00")
    
    ' Mark original debit note line as reversed
    
    TSQL = "UPDATE dbo_bpdbcrdet SET reversed=1 WHERE " & _
        " reversed=0 AND " & _
        "branch='" + rsReverse!branch + "' AND " & _
        "intinvno='" + rsReverse!DebitRef + "' AND " & _
        "advicenote='" + rsReverse!AdviceNote + "' AND " & _
        "orderno='" + rsReverse!Orderno + "' AND " & _
        "line=" + Str(rsReverse!Line) + " AND " & _
        "rev='" + rsReverse!Rev + "' AND " & _
        "coff_no=" + Str(rsReverse!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsReverse!Coff_suffix) + " AND " & _
        "seqno=" + Str(rsReverse!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Create TrnlogBP record - if not 'Money Held'
    
    If rsDebitNoteHead!reason <> "H" Then
    
        ' set gintSalesSplit (% to salesperson1)
        Call setSalesSplit(Trim(rsReverse!Orderno)) ' wtf
                
        TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsReverse!Orderno) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        i = 0
        
        ' create trnlogbp
        
        With rsReverse
         Call createTrnLogBP1(!branch, !OrderType, !IntInvNo, !Orderno & "/" & !AdviceNote, !AdviceNote, !Orderno, !Line, !Rev, !coff_no, !Coff_suffix, !seqno, 6, !customer, !Supplier, !works, !TMBRickYard, llun(!prodcode), llun(!sizeshape), llun(!analysiscode), llun(!Desc1), llun(!Desc2), llun(!Desc3), !GoodsGBP, !GoodsOrderCurncyID, 0, !BPper, !HaulPer, !qty, 0, !Goodslinevalgbp, 0, !DorE, llun(!Plot), llun(!LiftStage), llun(!BuyersOrder), llun(!Salesperson1), llun(!Salesperson2), llun(!Salesperson3), llun(!TMSpecifier), llun(!shipmthd), llun(!OriginCountry), llun(!VehicleType), DBUser, Now, "Refusal - " & Trim(!DebitRef), "R", !DebitRef, gintSalesSplit, gintSalesSplit2, "", "", txtDocDate, !Goodsmoved)
         Call createTrnLogBP2(!CraneGBP, !CraneOrderCurncyID, 0, !BandGBP, !BandOrderCurncyID, 0, !HaulGBP, !HaulOrderCurncyID, 0, !cranelinevalgbp, !cranelinevalordercurncyid, 0, !bandlinevalgbp, !bandlinevalordercurncyid, 0, !haullinevalgbp, !haullinevalordercurncyid, 0, "GBP")
        End With
        
    End If
    
    rsReverse.MoveNext
Loop

' End of detail record processing. One Dynamics record will now be created
' summarising all the lines refused

rsReverse.MoveFirst

' Only 'Extra Discount' or 'Money Held' debit note require a Dynamics reversal
' rsDebitNoteHead was read above for the first detail line

If rsDebitNoteHead!reason = "E" Then GoTo create_Dynamics
If rsDebitNoteHead!reason = "H" Then GoTo create_Dynamics

GoTo prog_end

create_Dynamics:

' Create a dynamics batch containing one debit note reversal record for E or H types only

' Get next BP batch number
Call getSysNos("BPBN" & gstrBranchNumber)
Call incrementSysNos("BPBN" & gstrBranchNumber)
gstrBatchNumber = "BPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))

' set docnumbr for this reversal.
' note that gstrdocnumber has been set and used above
If rsDebitNoteHead!reason = "H" Then
    gstrDocnumbr = Trim(rsReverse!Orderno) + "/" + Trim(rsReverse!IntInvNo)
Else
    gstrDocnumbr = Trim(rsReverse!Orderno) + "/" + Trim(rsReverse!AdviceNote) + "/" + Trim(rsReverse!IntInvNo)
End If
' check that the new  docnumbr is unique
Call getPMMstrDOCNUMBR(gstrDocnumbr)
If OK Then
    MsgBox "Docnumbr " & Trim(gstrDocnumbr) & " already exists", , "Cannot create invoice"
    Exit Sub
End If

' setIntrastat sets gintECTRX to 0 or 1
Call setIntrastat(rsSupplier!Txrgnnum, Left(cmbSupplier, 10))

If rsDebitNoteHead!reason = "E" Then
    ' "E" extra discount - tax code screen field cmbtaxes was set to tax code from supplier
    ' record by cmbsupplier_click but may have been overridden by operator
    gstrTaxDtlID = Trim(txtTaxRate)
    
Else
    ' Money Held "H" types are always VAT exempt
    gstrTaxDtlID = "UKINPUTEXEMPT"
    
End If
    
       
' currency is held in the rsDebitNoteHead record
' get the currency record for this header to get CURRNIDX which is used
' by all distribution records below, even gbp
If IsNull(rsDebitNoteHead!BPCurncyID) Then
    gstrCURNCYID = "GBP"
Else
    gstrCURNCYID = rsDebitNoteHead!BPCurncyID
End If
Call getCurrency(gstrCURNCYID)
            
gcurtaxgbp = Format(CCur(gcurnetgbp) * (gcurTXDTLPCT / 100), "#########0.00")
gcurgrossgbp = Format(CCur(gcurnetgbp) + CCur(gcurtaxgbp), "#########0.00")
If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
    MsgBox "Invoice doesn't add up", , "Cant create Dynamics reversal " & Trim(rsReverse!IntInvNo)
    GoTo prog_end
End If
        
gcurNetCurncy = gcurnetgbp
gcurTaxCurncy = gcurtaxgbp
gcurGrossCurncy = gcurgrossgbp
If gcurNetCurncy + gcurTaxCurncy <> gcurGrossCurncy Then
    MsgBox "Invoice currency doesn't add up", , "Cant save " & Trim(rsReverse!IntInvNo)
    GoTo prog_end
End If

gdtmTaxDate = CDate(Format(txtDocDate, gconstDDMMYYYY))
gdtmDueDate = CDate(Format(txtDocDate, gconstDDMMYYYY))

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkSalesTerritory = GetSalespersonTerr(Trim(rsReverse!Salesperson1))
        
        If wrkSalesTerritory = "" Then
        MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPDebitRevMain.btnsave_Click" & Chr(10) & "Order: " & Trim(rsReverse!Orderno) & Chr(10) & "Salesperson: " & Trim(rsReverse!Salesperson1) & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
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

'***********************************************************************************************
        
' BATCH_HEADER Record
Call createBatchHeader(Now, gconstPMSource, gstrBatchNumber, gconstPMSeries, "LCA", 1, gcurgrossgbp)
       
' PM_KEY_MSTR Record H
Call createPMkeyMstr(rsReverse!IntInvNo, gconstPMdoctypeReversal, Left(cmbSupplier, 10), gstrDocnumbr, gdtmTaxDate)

' PM_TRANSACTION_WORK Record
Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, rsReverse!IntInvNo, SpecialBPNote, Left(cmbSupplier, 10), gstrDocnumbr, gconstPMdoctypeReversal, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)

' PM_DISTRIBUTION_WORK_OPEN Purchase Value Record
glngSequenceNumber = 0
Call createPMDistribution(DBName, rsReverse!IntInvNo, 0, gcurnetgbp, 0, gcurNetCurncy, PurchActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)

' PM_DISTRIBUTION_WORK_OPEN  Tax Record - no record required for an H
If Trim(rsDebitNoteHead!reason) = "E" Then
    Call createPMDistribution(DBName, rsReverse!IntInvNo, 0, gcurtaxgbp, 0, gcurTaxCurncy, glngTaxActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)
End If
 
' PM_DISTRIBUTION_WORK_OPEN Creditor Balance Record
Call createPMDistribution(DBName, rsReverse!IntInvNo, gcurgrossgbp, 0, gcurGrossCurncy, 0, CreditorActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)

        
'PM_TAX_WORK Record
Call createPMTax(rsReverse!IntInvNo, gconstPMdoctypeReversal, Left(cmbSupplier, 10), gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)
        
            
        
prog_end:

Unload BPDebitRevMain

End Sub

Private Sub cmbSupplier_Click()

Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then
    MsgBox cmbSupplier, , "Cant find supplier"
    Exit Sub
End If

' 12/12/2008 VAT rate is now selected from the Debit Note being reversed

'get normal VAT rate for this supplier
'Call getTaxActIndx(rsSupplier!taxschid)
'cmbTaxes = Trim(rsSupplier!taxschid)

grdDebits.Rows = 1
grdDebits.Clear

' select all non reversed debit notes for this supplier
qsql = "SELECT dbo_bpdbcrdet.*,dbo_bpdbcrhead.reason,dbo_bpdbcrhead.invoicedate,TxDtlID FROM dbo_bpdbcrdet" & _
    ",dbo_bpdbcrhead WHERE dbo_bpdbcrhead.branch='" + gstrBranchNumber + "' AND " & _
    "reason<>'R' AND dbo_bpdbcrhead.supplier='" & _
    Left(cmbSupplier, 10) + "' AND reversed=0 AND " & _
    "dbo_bpdbcrhead.intinvno=dbo_bpdbcrdet.intinvno AND reason<>'E' " & _
    " AND doctype='D' ORDER BY dbo_bpdbcrdet.intinvno,orderno,coff_no,coff_suffix"

' populate bottom grid with debit notes
Set rsDebits = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsDebits.BOF And rsDebits.EOF Then
   ' MsgBox "There are no outstanding debit notes for this supplier", vbOKOnly, "No debit notes available"
    'grdDebits.Clear
    Exit Sub
Else
    PopulateDebitGrid ' bottom grid
End If


    
End Sub

Private Sub Form_Load()

' populate suppliers drop down with all suppliers
If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSupplier.AddItem (rsAllSuppliers!vendorID & "  " & Trim(rsAllSuppliers!VENDNAME))
        rsAllSuppliers.MoveNext
    Loop
End If

RestartForm

qsql = "SELECT * FROM tmp_bpcrdb"
Set rsReverse = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

End Sub

Sub RestartForm()

' set refusal date to today
txtDocDate = Format(Now(), gconstDDMMYYYY)

' clear out the temp table
TSQL = "DELETE * FROM tmp_bpcrdb"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
cmbSupplier.Enabled = True

' Find next debit Note number and set for the reversal
Call getSysNos("BPDB")
Call incrementSysNos("BPDB")
gstrNewDebitNoteNo = "RV" & Trim(Str(rsSysNos!numval))

' populate cmbtaxes
' from Nov 2004 use the arrays
'For i = 1 To UBound(garrTaxCodes)
'    If garrTXDTLTYP(i) = 2 Then cmbTaxes.AddItem Trim(garrTaxCodes(i))
'Next i

btnsave.Enabled = True
End Sub

Sub PopulateDebitGrid()

' populates bottom grid with all debit notes for this supplier

' get number of records to set rows in the grid
rsDebits.MoveLast
rsDebits.MoveFirst

With grdDebits
.SelectionMode = flexSelectionByRow
.AllowUserResizing = flexResizeColumns
.Rows = rsDebits.RecordCount + 1
.FixedRows = 1
.Cols = 13
.ColWidth(0) = 1100
.ColWidth(1) = 1000
.ColWidth(2) = 1000
.ColWidth(3) = 900
.ColWidth(4) = 1500
.ColWidth(5) = 1000
.ColWidth(6) = 1000
.ColWidth(7) = 900
.ColWidth(8) = 900
.ColWidth(9) = 900
.ColWidth(10) = 900
.ColWidth(11) = 1000
.ColWidth(12) = 1500

.Row = 0
.Col = 0
.Text = "Debit Note No"
.Col = 1
.Text = "Order No"
.Col = 2
.Text = "Advice Note"
.Col = 3
.Text = "Call Off"
.Col = 4
.Text = "BP Invoice No"
.Col = 5
.Text = "DN Date"
.Col = 6
.Text = "Reason"
.Col = 7
.Text = "Goods"
.Col = 8
.Text = "Crane"
.Col = 9
.Text = "Banding"
.Col = 10
.Text = "Haulage"
.Col = 11
.Text = "Total"
.Col = 12
.Text = "VAT Code"


.Row = 0
Do While Not rsDebits.EOF
    .Row = .Row + 1
    .Col = 0
    .Text = rsDebits!IntInvNo
    .Col = 1
    .Text = rsDebits!Orderno
    .Col = 2
    .Text = rsDebits!AdviceNote
    .Col = 3
    .Text = Trim(Str(rsDebits!coff_no))
    .Col = 4
    .Text = rsDebits!DebitRef
    .Col = 5
    .Text = Format(rsDebits!InvoiceDate, gconstDDMMYYYY)
    .Col = 6
    .Text = rsDebits!reason & gconstOneSpace
    Select Case rsDebits!reason
    Case "P"
        .Text = .Text & "Price Overcharge"
    Case "Q"
        .Text = .Text & "Quality"
    Case "E"
        .Text = .Text & "Extra Discount"
    Case "C"
        .Text = .Text & "Credit on Statement"
    Case "M"
        .Text = .Text & "Quantity Overcharge"
    Case "L"
        .Text = .Text & "Overcharge Letter"
    Case "H"
        .Text = .Text & "Money Held"
    Case "N"
        .Text = .Text & "Returned Bricks"
    Case "O"
        .Text = .Text & "Unknown reason"
    End Select
    .Col = 7
    .Text = Format(rsDebits!Goodslinevalgbp, "########0.00")
    .Col = 8
    .Text = Format(rsDebits!cranelinevalgbp, "########0.00")
    .Col = 9
    .Text = Format(rsDebits!bandlinevalgbp, "########0.00")
    .Col = 10
    .Text = Format(rsDebits!haullinevalgbp, "########0.00")
    .Col = 11
    .Text = Format(CCur(Format(rsDebits!Goodslinevalgbp, "########0.00")) + CCur(Format(rsDebits!cranelinevalgbp, "########0.00")) + CCur(Format(rsDebits!bandlinevalgbp, "########0.00")) + CCur(Format(rsDebits!haullinevalgbp, "########0.00")), "#########0.00")
    .Col = 12
    .Text = rsDebits!TXDTLID
    
    rsDebits.MoveNext
Loop
End With ' grddebits
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsDebits = Nothing

Set rsReverse = Nothing

End Sub

Private Sub grdDebits_DblClick()

Dim sCrit As String

If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid document date", vbOKOnly, "Bad Data"
    txtDocDate.SetFocus
    Exit Sub
End If

' rsdebits is recordset of all debit notes for chosen order in bottom grid
' position to record matching this row
rsDebits.MoveFirst
rsDebits.Move grdDebits.Row - 1

' is the VAT code and rate already set for this Debit Note by a previous line ?
If Len(Trim(txtTaxCode)) = 0 Then
    ' first invoice line being clicked so set the VAT code and rate for the Debit Note
    txtTaxCode = rsDebits!TXDTLID
    Call getTaxActIndx(txtTaxCode)
    txtTaxRate = gcurTXDTLPCT
Else
    ' check VAT code on new line matches code already set for the Debit Note
    If Trim(txtTaxCode) <> Trim(rsDebits!TXDTLID) Then
        MsgBox "VAT Code is set to " & txtTaxCode & " for previous invoices", , "You cant select an invoice with a different VAT code"
        Exit Sub
    End If
End If


'Check that this debit note isn't in top grid already
' rsReverse is all debit notes already in top grid

If Not (rsReverse.BOF And rsReverse.EOF) Then
    rsReverse.MoveFirst
    sCrit = "branch='" + Trim(rsDebits!branch) + "' AND " & _
        "debitref='" + Trim(rsDebits!IntInvNo) + "' AND " & _
        "advicenote='" + Trim(rsDebits!AdviceNote) + "' AND " & _
        "orderno='" + Trim(rsDebits!Orderno) + "' AND " & _
        "line=" + Str(rsDebits!Line) + " AND " & _
        "rev='" + Trim(rsDebits!Rev) + "' AND " & _
        "coff_no=" + Trim(Str(rsDebits!coff_no)) + " AND " & _
        "coff_suffix=" + Str(rsDebits!Coff_suffix) + " AND " & _
        "seqno=" + Str(rsDebits!seqno)
    rsReverse.FindFirst sCrit
    If rsReverse.NoMatch = False Then
        MsgBox "That debit note line has already been reversed", vbOKOnly, "Cannot add line"
        Exit Sub
    End If
End If

cmbSupplier.Enabled = False
txtDocDate.Enabled = False

'Put new record into tmp_bpcrdb which is then used to populate top grid

TSQL = "INSERT INTO tmp_bpcrdb (Branch,OrderType,IntInvNo,AdviceNote,OrderNo,Line,Rev,Coff_No" & _
    ",Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
    ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
    "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer," & _
    "HaulPer,Qty,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP" & _
    ",CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID," & _
    "BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE," & _
    "Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd," & _
    "OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,ucamt,reversed,debitref) VALUES ("
    
    TSQL = TSQL + "'" + Trim(rsDebits!branch) + "'," & _
    "'" + Trim(rsDebits!OrderType) + "'," & _
    "'" + gstrNewDebitNoteNo + "'," & _
    "'" + Trim(rsDebits!AdviceNote) + "'," & _
    "'" + Trim(rsDebits!Orderno) + "'," & _
    Trim(Str(rsDebits!Line)) + "," & _
    "'" + Trim(rsDebits!Rev) + "'," & _
    Str(rsDebits!coff_no) + "," & _
    Trim(Str(rsDebits!Coff_suffix)) + "," & _
    Trim(Str(rsDebits!seqno)) + "," & _
    "'" + Trim(rsDebits!customer) + "'," & _
    "'" + Trim(Left(rsDebits!Supplier, 10)) + "'," & _
    "'" + Trim(rsDebits!works) + "'," & _
    Trim(Str(rsDebits!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsDebits!prodcode), "", Trim(rsDebits!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsDebits!sizeshape), "", Trim(rsDebits!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsDebits!analysiscode), "", Trim(rsDebits!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsDebits!Desc1), "", Trim(rsDebits!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsDebits!Desc2), "", Trim(rsDebits!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsDebits!Desc3), "", Trim(rsDebits!Desc3)) + "',"
    
    TSQL = TSQL + Format(rsDebits!GoodsGBP, "#########0.00") + "," & _
    Format(rsDebits!GoodsGBP, "#########0.00") + "," & _
    "0," & _
    Format(rsDebits!CraneGBP, "#########0.00") + "," & _
    Format(rsDebits!CraneGBP, "#########0.00") + "," & _
    "0," & _
    Format(rsDebits!BandGBP, "#########0.00") + "," & _
    Format(rsDebits!BandGBP, "#########0.00") + "," & _
    "0," & _
    Format(rsDebits!HaulGBP, "#########0.00") + "," & _
    Format(rsDebits!HaulGBP, "#########0.00") + "," & _
    "0,"
    
    ' 9/4/2002 - The next section is a load of rubbish.
    ' For some reason all 4 gbps are being rounded to 0.00
    ' before price is called so the price is rounded and <> debit note price by pence
    ' Only the final price needs to be rounded, not the intermediate calcs.
    
    TSQL = TSQL + "'" + Trim(rsDebits!BPper) + "'," & _
    "'" + Trim(rsDebits!HaulPer) + " '," & _
    Format(rsDebits!qty, "#########0.00") + "," & _
    Format(price(CCur(Format(rsDebits!qty, "#########0.00")), CCur(Format(rsDebits!GoodsGBP, "#########0.00")), Trim(rsDebits!BPper)), "#########0.00") + "," & _
    Format(price(CCur(Format(rsDebits!qty, "#########0.00")), CCur(Format(rsDebits!GoodsGBP, "#########0.00")), Trim(rsDebits!BPper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(Format(rsDebits!qty, "#########0.00")), CCur(Format(rsDebits!CraneGBP, "#########0.00")), Trim(rsDebits!BPper)), "#########0.00") + "," & _
    Format(price(CCur(Format(rsDebits!qty, "#########0.00")), CCur(Format(rsDebits!CraneGBP, "#########0.00")), Trim(rsDebits!BPper)), "#########0.00") + ","
    TSQL = TSQL + "0," & _
    Format(price(CCur(Format(rsDebits!qty, "#########0.00")), CCur(Format(rsDebits!BandGBP, "#########0.00")), Trim(rsDebits!BPper)), "#########0.00") + "," & _
    Format(price(CCur(Format(rsDebits!qty, "#########0.00")), CCur(Format(rsDebits!BandGBP, "#########0.00")), Trim(rsDebits!BPper)), "#########0.00") + "," & _
    "0," & _
    Format(price(CCur(Format(rsDebits!qty, "#########0.00")), CCur(Format(rsDebits!HaulGBP, "#########0.00")), Trim(rsDebits!HaulPer)), "#########0.00") + "," & _
    Format(price(CCur(Format(rsDebits!qty, "#########0.00")), CCur(Format(rsDebits!HaulGBP, "#########0.00")), Trim(rsDebits!HaulPer)), "#########0.00") + "," & _
    "0,"
    
    TSQL = TSQL + "0," & _
    "'" + Trim(rsDebits!DorE) + "'," & _
    "'" + IIf(IsNull(rsDebits!Plot), "", rsDebits!Plot) + "'," & _
    "'" + IIf(IsNull(rsDebits!LiftStage), "", rsDebits!LiftStage) + "'," & _
    "'" + IIf(IsNull(rsDebits!BuyersOrder), "", rsDebits!BuyersOrder) + "'," & _
    "'" + Trim(rsDebits!Salesperson1) + "'," & _
    "'" + Trim(rsDebits!Salesperson2) + "'," & _
    "'" + Trim(rsDebits!Salesperson3) + "'," & _
    "'" + IIf(IsNull(rsDebits!TMSpecifier), "", Trim(rsDebits!TMSpecifier)) + "'," & _
    Trim(Str(rsDebits!weightinkg)) + "," & _
    "'" + IIf(IsNull(rsDebits!shipmthd), "", Trim(rsDebits!shipmthd)) + "',"
    
    TSQL = TSQL + "'" + IIf(IsNull(rsDebits!OriginCountry), "", Trim(rsDebits!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsDebits!VehicleType), "", Trim(rsDebits!VehicleType)) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + Trim(DBUser) + "'," & _
    Trim(Str(0)) + "," & _
    Trim(Str(0)) + ",0,'" + rsDebits!IntInvNo + "')"
    
    dbTMP.Execute TSQL, dbSeeChanges

    ' populate top grid

    PopulateReverseGrid

End Sub

Sub PopulateReverseGrid()

' populate top grid of debit notes being refused from table tmp_bpcrdb

' get records into recordset rsReverse

qsql = "SELECT * FROM tmp_bpcrdb"
Set rsReverse = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
If rsReverse.EOF And rsReverse.BOF Then Exit Sub
rsReverse.MoveLast
rsReverse.MoveFirst

With grdReverse
.SelectionMode = flexSelectionByRow
.AllowUserResizing = flexResizeColumns
.Rows = rsReverse.RecordCount + 1
.FixedRows = 1
.Cols = 12
.ColWidth(0) = 900
.ColWidth(1) = 1000
.ColWidth(2) = 1000
.ColWidth(3) = 900
.ColWidth(4) = 0
.ColWidth(5) = 1000
.ColWidth(6) = 0
.ColWidth(7) = 900
.ColWidth(8) = 900
.ColWidth(9) = 900
.ColWidth(10) = 900
.ColWidth(11) = 1000

.Row = 0
.Col = 0
.Text = "Debit Note No"
.Col = 1
.Text = "Order No"
.Col = 2
.Text = "Advice Note"
.Col = 3
.Text = "Call Off"
.Col = 4
.Text = "BP Invoice No"
.Col = 5
.Text = "Reversal No"
.Col = 6
.Text = "Reason"
.Col = 7
.Text = "Goods"
.Col = 8
.Text = "Crane"
.Col = 9
.Text = "Banding"
.Col = 10
.Text = "Haulage"
.Col = 11
.Text = "Total"

.Row = 0
Do While Not rsReverse.EOF
    .Row = .Row + 1
    
    .Col = 0
    .Text = rsReverse!DebitRef
    .Col = 1
    .Text = rsReverse!AdviceNote
    .Col = 2
    .Text = rsReverse!Orderno
    .Col = 3
    .Text = Trim(Str(rsReverse!coff_no))
    .Col = 4
    .Text = rsReverse!DebitRef
    .Col = 5
    .Text = rsReverse!IntInvNo
    .Col = 7
    .Text = Format(rsReverse!Goodslinevalgbp, "########0.00")
    .Col = 8
    .Text = Format(rsReverse!cranelinevalgbp, "########0.00")
    .Col = 9
    .Text = Format(rsReverse!bandlinevalgbp, "########0.00")
    .Col = 10
    .Text = Format(rsReverse!haullinevalgbp, "########0.00")
    .Col = 11
    .Text = Format(CCur(Format(rsReverse!Goodslinevalgbp, "########0.00")) + CCur(Format(rsReverse!cranelinevalgbp, "########0.00")) + CCur(Format(rsReverse!bandlinevalgbp, "########0.00")) + CCur(Format(rsReverse!haullinevalgbp, "########0.00")), "#########0.00")
    rsReverse.MoveNext
Loop
End With
End Sub

Private Sub grdReverse_DblClick()
rsReverse.MoveFirst
rsReverse.Move grdReverse.Row - 1
rsReverse.Delete
If rsReverse.BOF And rsReverse.EOF Then
    grdReverse.Clear
Else
    PopulateReverseGrid
End If
End Sub

