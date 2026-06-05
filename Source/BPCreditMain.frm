VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPCreditMain 
   Caption         =   "Enter BP Credit Note"
   ClientHeight    =   8985
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14295
   Icon            =   "BPCreditMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8985
   ScaleWidth      =   14295
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtCNTaxRate 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   10080
      Locked          =   -1  'True
      TabIndex        =   37
      TabStop         =   0   'False
      Top             =   960
      Width           =   615
   End
   Begin VB.TextBox txtCNTaxCode 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8400
      TabIndex        =   36
      TabStop         =   0   'False
      Top             =   960
      Width           =   1575
   End
   Begin VB.TextBox txtNetvalue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H0080FFFF&
      Height          =   285
      Left            =   6420
      TabIndex        =   28
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox txtTaxvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   8100
      TabIndex        =   27
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1560
      Width           =   1095
   End
   Begin VB.TextBox txtGrossvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   9840
      TabIndex        =   26
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1560
      Width           =   1575
   End
   Begin VB.TextBox txtDiscPerc 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3300
      TabIndex        =   25
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1560
      Width           =   615
   End
   Begin VB.TextBox txtDiscValue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   4740
      TabIndex        =   24
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1560
      Width           =   1095
   End
   Begin VB.TextBox txtOrigNetval 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1440
      TabIndex        =   23
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton btnDelLine 
      Caption         =   "&Delete last line"
      Height          =   375
      Left            =   12120
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   4560
      Width           =   2055
   End
   Begin VB.TextBox txtTaxCode 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8400
      Locked          =   -1  'True
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   600
      Width           =   1575
   End
   Begin VB.TextBox txtTaxRate 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   10080
      Locked          =   -1  'True
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   600
      Width           =   615
   End
   Begin VB.TextBox txtCreditNoteNo 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1920
      MaxLength       =   10
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   600
      Width           =   2115
   End
   Begin VB.ComboBox cmbDeals 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   4560
      Width           =   2655
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   12240
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   120
      Width           =   855
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save and Post Credit Note"
      Height          =   495
      Left            =   12120
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   8400
      Width           =   2055
   End
   Begin VB.ComboBox cmbSupplier 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1920
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   4815
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   255
      Left            =   8400
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   120
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdDebits 
      Height          =   2775
      Left            =   120
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   5160
      Width           =   14055
      _ExtentX        =   24791
      _ExtentY        =   4895
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdCredits 
      Height          =   2415
      Left            =   120
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2040
      Width           =   14055
      _ExtentX        =   24791
      _ExtentY        =   4260
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSMask.MaskEdBox txtCredNet 
      Height          =   255
      Left            =   3960
      TabIndex        =   11
      Top             =   8040
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtCredTax 
      Height          =   255
      Left            =   7200
      TabIndex        =   12
      Top             =   8040
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtCredGross 
      Height          =   255
      Left            =   10560
      TabIndex        =   13
      Top             =   8040
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   450
      _Version        =   393216
      PromptInclude   =   0   'False
      Enabled         =   0   'False
      Format          =   "#########0.00"
      PromptChar      =   "_"
   End
   Begin VB.Label Label5 
      Caption         =   "Credit Note VAT Code"
      Height          =   255
      Left            =   6240
      TabIndex        =   35
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label Label13 
      Caption         =   "Debit Note VAT Code"
      Height          =   255
      Left            =   6240
      TabIndex        =   34
      Top             =   600
      Width           =   2055
   End
   Begin VB.Label Label6 
      Caption         =   "Nett"
      Height          =   255
      Left            =   960
      TabIndex        =   22
      Top             =   1560
      Width           =   495
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   255
      Left            =   7680
      TabIndex        =   33
      Top             =   1560
      Width           =   375
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   255
      Left            =   9300
      TabIndex        =   32
      Top             =   1560
      Width           =   495
   End
   Begin VB.Label Label15 
      Caption         =   "Dsc %"
      Height          =   255
      Left            =   2760
      TabIndex        =   31
      Top             =   1560
      Width           =   495
   End
   Begin VB.Label Label17 
      Caption         =   "Discount"
      Height          =   255
      Left            =   3960
      TabIndex        =   30
      Top             =   1560
      Width           =   735
   End
   Begin VB.Label Label19 
      Caption         =   "Total"
      Height          =   255
      Left            =   5940
      TabIndex        =   29
      Top             =   1560
      Width           =   615
   End
   Begin VB.Label Label12 
      Caption         =   "Supplier's Credit Note No"
      Height          =   255
      Left            =   0
      TabIndex        =   18
      Top             =   660
      Width           =   1935
   End
   Begin VB.Label Label11 
      Caption         =   "Values Generated:"
      Height          =   255
      Left            =   240
      TabIndex        =   17
      Top             =   8040
      Width           =   1575
   End
   Begin VB.Label Label10 
      Caption         =   "Nett"
      Height          =   255
      Left            =   3240
      TabIndex        =   16
      Top             =   8040
      Width           =   735
   End
   Begin VB.Label Label9 
      Caption         =   "VAT"
      Height          =   255
      Left            =   6480
      TabIndex        =   15
      Top             =   8040
      Width           =   735
   End
   Begin VB.Label Label4 
      Caption         =   "Gross"
      Height          =   255
      Left            =   9720
      TabIndex        =   14
      Top             =   8040
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Order No"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   4560
      Width           =   735
   End
   Begin VB.Line Line3 
      X1              =   120
      X2              =   14160
      Y1              =   1920
      Y2              =   1920
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   14160
      Y1              =   5040
      Y2              =   5040
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   14160
      Y1              =   1440
      Y2              =   1440
   End
   Begin VB.Label Label3 
      Caption         =   "Credit Note Date"
      Height          =   255
      Left            =   7080
      TabIndex        =   6
      Top             =   180
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   0
      TabIndex        =   5
      Top             =   180
      Width           =   735
   End
End
Attribute VB_Name = "BPCreditMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub btncancel_Click()
Unload BPCreditMain
End Sub

Private Sub btnDelLine_Click()
If rsCredits.BOF And rsCredits.EOF Then Exit Sub
txtCredNet = Format(0, "########0.00")
txtCredTax = Format(0, "########0.00")
txtCredGross = Format(0, "########0.00")
rsCredits.MoveLast
rsCredits.Delete
rsCredits.MoveFirst
grdCredits.Clear
PopulateCreditGrid
End Sub

Private Sub btnsave_Click()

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


If Trim(txtCreditNoteNo) = "" Then
    MsgBox "Please enter the supplier's credit note number", vbOKOnly, "Required Data"
    txtCreditNoteNo.SetFocus
    Exit Sub
End If

If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid date", vbOKOnly, "Bad Data"
    txtDocDate.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtNetvalue) Or Not IsNumeric(txtTaxvalue) Or Not IsNumeric(txtGrossvalue) Then
    MsgBox "A numeric field has non numeric data inside", vbOKOnly, "Bad data"
    Exit Sub
End If

If Format(txtNetvalue, "########0.00") - Format(txtCredNet, "########0.00") <> 0 Then
    MsgBox "The Nett does not equal the total goods, cannot save", vbOKOnly, "Uneven debit note"
    txtNetvalue.SetFocus
    Exit Sub
End If

If CCur(txtTaxvalue) + CCur(txtNetvalue) + CCur(txtGrossvalue) = 0 Then
    MsgBox "Cannot save with no value", vbOKOnly, "Required data"
    Exit Sub
End If

If Trim(txtTaxCode) = "" Then
    MsgBox "There is no tax code selected", vbOKOnly, "Required data"
    txtTaxCode.SetFocus
    Exit Sub
End If

If Format(txtDocDate, gconstDDMMYYYY) > PLEndDate Then
    MsgBox "The credit note date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Date"
    Exit Sub
End If
    
If Format(txtDocDate, gconstDDMMYYYY) < PLStartDate Then
    If MsgBox("This old credit note date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
        txtDocDate = PLStartDate
    Else
        Exit Sub
    End If
End If

' the VAT code was set from the Debit Note  - check that it is valid
If Not VATCodeIsValid(txtTaxCode, "PM") Then
    MsgBox txtTaxCode, , "Invalid Debit Note VAT Code"
    Exit Sub
End If

' the VAT code for the Credit Note can be overidden - check that it is valid
If Not VATCodeIsValid(txtCNTaxCode, "PM") Then
    MsgBox txtCNTaxCode, , "Invalid Credit Note VAT Code"
    Exit Sub
End If
' set taxDtlID and gcurTXDTLPCT for Credit Note using the VAT code displayed on the screen
gstrTaxDtlID = Trim(txtCNTaxCode)
Call getTaxActIndx(gstrTaxDtlID)

' check selected VAT rate matches values on supplier credit note
If Not VATRateIsReasonable(CCur(txtNetvalue), CCur(txtTaxvalue), gcurTXDTLPCT) Then
    MsgBox "Save aborted", , "VAT rate looks wrong"
    Exit Sub
End If

' Attempt to make the Credit Note unique by adding the suppliers code to it
' This could be done better
' vchnumbr is 17 characters max and must hold a truly unique Credit Note number
txtCreditNoteNo = UCase(txtCreditNoteNo) ' 30/11/05
txtCreditNoteNo.MaxLength = 16
txtCreditNoteNo = Left(Trim(txtCreditNoteNo), 11) & Left(cmbSupplier, 5)

'Check if credit note number is now unique accross ledger

Call getPMMstrCNTRLNUM(txtCreditNoteNo)
If OK Then
    MsgBox "The supplier's credit note number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Exit Sub
End If

btnsave.Enabled = False


gstrDocnumbr = ""

' rscredits is the recordset of debit notes in the top window held in tmp_bpcrdb
' one credit note could reverse many debit notes

rsCredits.MoveLast
rsCredits.MoveFirst

' store the first (and probably only) debit note in description text for the invoice
gstrDocumentDescriptionText = "Std Debit Note " & Trim(rsCredits!DebitRef)

' make up the list of orders on the debit notes being credited
Do While Not rsCredits.EOF
    If Trim(gstrDocnumbr) = "" Then
        gstrDocnumbr = Trim(rsCredits!Orderno)
    Else
        If InStr(1, gstrDocnumbr, Trim(rsCredits!Orderno)) = 0 Then
            gstrDocnumbr = Trim(gstrDocnumbr) + "," + Trim(rsCredits!Orderno)
        End If
    End If
    rsCredits.MoveNext
Loop
    
gstrDocnumbr = Left(gstrDocnumbr, (19 - Len(Trim(txtCreditNoteNo))))
gstrDocnumbr = Trim(gstrDocnumbr) + "/" + Trim(txtCreditNoteNo)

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
    
Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then Exit Sub
    
' setIntrastat sets gintECTRX to 0 or 1
Call setIntrastat(rsSupplier!Txrgnnum, Left(cmbSupplier, 10))
' override the intrastat flag so no intrastat ever created for a credit note
' because we never return goods
gintECTRX = 0
    
       
' currency is held in the piheadtmp record
    ' get the currency record for this header to get CURRNIDX which is used
    ' by all distribution records below, even gbp

gstrCURNCYID = "GBP"
Call getCurrency(gstrCURNCYID)
    
' round GBP and apply last check

gcurnetgbp = CCur(Format(txtNetvalue, "########0.00"))
gcurtaxgbp = CCur(Format(txtTaxvalue, "########0.00"))
gcurgrossgbp = CCur(Format(txtGrossvalue, "########0.00"))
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

gdtmTaxDate = CDate(Format(txtDocDate, gconstDDMMYYYY))
gdtmDueDate = CDate(Format(txtDocDate, gconstDDMMYYYY))
        
' get nominal indexes for this new Credit Note

'SPLIT NOMINAL CODE HERE ###############################################
Dim wrkOrderNumber As String
Dim wrkSalespersonCode As String
Dim wrkSalesTerritory As String
Select Case gstrBranchNumber
    Case "37", "42", "44", "47"
        wrkOrderNumber = grdCredits.TextMatrix(1, 2)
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
Call createPMkeyMstr(txtCreditNoteNo, gconstPMdoctypeCreditNote, Left(cmbSupplier, 10), gstrDocnumbr, gdtmTaxDate)

' Credit Note Header
Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, txtCreditNoteNo, gstrDocumentDescriptionText, Left(cmbSupplier, 10), gstrDocnumbr, gconstPMdoctypeCreditNote, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)

glngSequenceNumber = 0
' Purchase Distribution
Call createPMDistribution(DBName, txtCreditNoteNo, gcurnetgbp, 0, gcurNetCurncy, 0, PurchActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)

' VAT Distribution
Call createPMDistribution(DBName, txtCreditNoteNo, gcurtaxgbp, 0, gcurTaxCurncy, 0, glngTaxActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)

' Creditors Distribution
Call createPMDistribution(DBName, txtCreditNoteNo, 0, gcurgrossgbp, 0, gcurGrossCurncy, CreditorActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)

' Tax Work Record
Call createPMTax(txtCreditNoteNo, gconstPMdoctypeCreditNote, Left(cmbSupplier, 10), gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)

' No Intrastat for Credit Notes because we don't send the goods back but sell them on

'***********************************************************************************************

' First, take care of marking,reversals and trnlogbp

strListOfReversalOrders = ""

' set off detail line accumulator
curNetTotalGBP = 0

' process each Debit Note from the top window

rsCredits.MoveLast
rsCredits.MoveFirst
Do While Not rsCredits.EOF

    ' make up list of orders for the DOCNUMBR fields
    If InStr(1, strListOfReversalOrders, Trim(rsCredits!DebitRef)) = 0 Then
        If Trim(strListOfReversalOrders) = "" Then
            strListOfReversalOrders = Trim(rsCredits!DebitRef)
        Else
            strListOfReversalOrders = strListOfReversalOrders + "," + Trim(rsCredits!DebitRef)
        End If
    End If
    
    ' Add the goods value of this debit note line into curNetTotalGBP
    curNetTotalGBP = curNetTotalGBP + Format(rsCredits!Goodslinevalgbp + rsCredits!cranelinevalgbp + rsCredits!bandlinevalgbp + rsCredits!haullinevalgbp, "#########0.00")

    'Mark bpdbcrdet record as reversed
    TSQL = "UPDATE dbo_bpdbcrdet SET reversed=1 WHERE " & _
        "branch='" + rsCredits!branch + "' AND " & _
        "intinvno='" + rsCredits!DebitRef + "' AND " & _
        "advicenote='" + rsCredits!AdviceNote + "' AND " & _
        "orderno='" + rsCredits!Orderno + "' AND " & _
        "line=" + Str(rsCredits!Line) + " AND " & _
        "rev='" + rsCredits!Rev + "' AND " & _
        "coff_no=" + Str(rsCredits!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsCredits!COFF_Suffix) + " AND " & _
        "seqno=" + Str(rsCredits!seqno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    ' Start Creation of a trnlogbp record for debit note reversal - not if 'Money held'
    
    qsql = "SELECT * FROM dbo_bpdbcrhead WHERE intinvno='" + Trim(rsCredits!DebitRef) + "'"
    Set rsOriginalDebitNoteHeader = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    
    qsql = "SELECT * FROM dbo_bpdbcrdet WHERE " & _
        "branch='" + rsCredits!branch + "' AND " & _
        "intinvno='" + rsCredits!DebitRef + "' AND " & _
        "advicenote='" + rsCredits!AdviceNote + "' AND " & _
        "orderno='" + rsCredits!Orderno + "' AND " & _
        "line=" + Str(rsCredits!Line) + " AND " & _
        "rev='" + rsCredits!Rev + "' AND " & _
        "coff_no=" + Str(rsCredits!coff_no) + " AND " & _
        "coff_suffix=" + Str(rsCredits!COFF_Suffix) + " AND " & _
        "seqno=" + Str(rsCredits!seqno)
    Set rsReverse = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsReverse.EOF And rsReverse.BOF Then
        MsgBox "Cannot create Trnlogbp record for debit note reversal"
        GoTo loopfail
    Else
        If rsOriginalDebitNoteHeader!reason <> "H" Then
        
            ' set gintSalesSplit (% to salesperson1)
            Call setSalesSplit(Trim(rsReverse!Orderno))
            
            
            TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsReverse!Orderno) + "'"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
            ' Get Date of original Debit Note record from trnlogbp
            ' We set the reversal date to the same date as the original Debit Note
            
            qsql = "SELECT SupplierInvoiceDate FROM dbo_trnlogbp WHERE " & _
            "branch='" + rsCredits!branch + "' AND " & _
            "intinvno='" + rsCredits!DebitRef + "' AND " & _
            "advicenote='" + rsCredits!AdviceNote + "' AND " & _
            "orderno='" + rsCredits!Orderno + "' AND " & _
            "line=" + Str(rsCredits!Line) + " AND " & _
            "rev='" + rsCredits!Rev + "' AND " & _
            "coff_no=" + Str(rsCredits!coff_no) + " AND " & _
            "coff_suffix=" + Str(rsCredits!COFF_Suffix) + " AND " & _
            "seqno=" + Str(rsCredits!seqno)
            Set rsTrnLogBP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsTrnLogBP.EOF And rsTrnLogBP.BOF Then
                DebitNoteReversalDate = Format(#1/1/1900#, gconstDDMMYYYY)
            Else
                If IsNull(rsTrnLogBP!SupplierInvoiceDate) Then
                    DebitNoteReversalDate = Format(#1/1/1900#, gconstDDMMYYYY)
                Else
                    DebitNoteReversalDate = Format(rsTrnLogBP!SupplierInvoiceDate, gconstDDMMYYYY)
                End If
            End If
            
            ' Force the new Debit Note reversal date for trnlogbp into an open period
                        
            If Format(DebitNoteReversalDate, gconstDDMMYYYY) < Format(PLStartDate, gconstDDMMYYYY) Then
                DebitNoteReversalDate = Format(PLStartDate, gconstDDMMYYYY)
            Else
                DebitNoteReversalDate = Format(DebitNoteReversalDate, gconstDDMMYYYY)
            End If
                        
            ' Create Debit Note reversal line in trnlogbp
            
            TSQL = "INSERT INTO dbo_trnlogbp (dynbchnum,SupplierInvoiceNo,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote," & _
            "OrderNo,Line,Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal," & _
            "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard," & _
            "ProdCode,SizeShape,AnalysisCode,Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID," & _
            "GoodsEUR,CraneGBP,CraneOrderCurncyID,CraneEUR,BandGBP,BandOrderCurncyID,BandEUR," & _
            "HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,BPTheoLineValGBP,GoodsLinevalGBP" & _
            ",GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID" & _
            ",CraneLinevalEUR,BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP" & _
            ",HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder" & _
            ",SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType" & _
            ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments) VALUES (" & _
            "''," & _
            "'" + Trim(txtCreditNoteNo) + "','" + Format(DebitNoteReversalDate, gconstDDMMYYYY) + "',"
            TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
            "'" + Trim(rsReverse!branch) + "'," & _
            "'" + rsReverse!OrderType + "'," & _
            "'" + Trim(gstrNewDebitNoteNo) + "/" + Trim(rsReverse!Orderno) + "'," & _
            "'" + Trim(rsReverse!Orderno) + "/" + Trim(rsReverse!AdviceNote) + "'," & _
            "'" + Trim(rsReverse!AdviceNote) + "'," & _
            "'" + Trim(rsReverse!Orderno) + "'," & _
            Trim(Str(rsReverse!Line)) + "," & _
            "'" + Trim(rsReverse!Rev) + "',"
            TSQL = TSQL + Str(rsReverse!coff_no) + "," & _
            Trim(Str(rsReverse!COFF_Suffix)) + "," & _
            Trim(Str(rsReverse!seqno)) + "," & _
            "6," & _
            "'" + Trim(rsReverse!customer) + "'," & _
            "'" + Trim(rsReverse!customer) + "'," & _
            "'" + Trim(rsReverse!Supplier) + "'," & _
            "'" + Trim(rsReverse!Supplier) + "'," & _
            "'" + Trim(rsReverse!works) + "'," & _
            Trim(Str(rsReverse!TMBRickYard)) + "," & _
            "'" + IIf(IsNull(rsReverse!prodcode), "", Trim(rsReverse!prodcode)) + "'," & _
            "'" + IIf(IsNull(rsReverse!sizeshape), "", Trim(rsReverse!sizeshape)) + "'," & _
            "'" + IIf(IsNull(rsReverse!analysiscode), "", Trim(rsReverse!analysiscode)) + "'," & _
            """" + IIf(IsNull(rsReverse!Desc1), "", Trim(rsReverse!Desc1)) + """" + "," & _
            "'" + IIf(IsNull(rsReverse!Desc2), "", Trim(rsReverse!Desc2)) + "'," & _
            "'" + IIf(IsNull(rsReverse!Desc3), "", Trim(rsReverse!Desc3)) + "'," & _
            Format(rsReverse!GoodsGBP, "#########0.00") + "," + Format(rsReverse!GoodsOrderCurncyID, "#########0.00") + ",0," & _
            Format(rsReverse!CraneGBP, "#########0.00") + "," + Format(rsReverse!CraneOrderCurncyID, "#########0.00") + ",0," & _
            Format(rsReverse!BandGBP, "#########0.00") + "," + Format(rsReverse!BandOrderCurncyID, "#########0.00") + ",0," & _
            Format(rsReverse!HaulGBP, "#########0.00") + "," + Format(rsReverse!HaulOrderCurncyID, "#########0.00") + ",0,"
            TSQL = TSQL + "'" + Trim(rsReverse!BPper) + "'," & _
            "'" + Trim(rsReverse!HaulPer) + "'," & _
            Str(rsReverse!qty) + "," & _
            Format(0, "#########0.00") + "," & _
            Format(rsReverse!Goodslinevalgbp, "#########0.00") + "," + Format(rsReverse!goodslinevalordercurncyid, "#########0.00") + ",0," & _
            Format(rsReverse!cranelinevalgbp, "#########0.00") + "," + Format(rsReverse!cranelinevalordercurncyid, "#########0.00") + ",0," & _
            Format(rsReverse!bandlinevalgbp, "#########0.00") + "," + Format(rsReverse!bandlinevalordercurncyid, "#########0.00") + ",0," & _
            Format(rsReverse!haullinevalgbp, "#########0.00") + "," + Format(rsReverse!haullinevalordercurncyid, "#########0.00") + ",0," & _
            Str(rsReverse!Goodsmoved) + "," & _
            "'" + rsReverse!DorE + "'," & _
            "'" + IIf(IsNull(rsReverse!Plot), "", Trim(rsReverse!Plot)) + "'," & _
            "'" + IIf(IsNull(rsReverse!LiftStage), "", Trim(rsReverse!LiftStage)) + "'," & _
            "'" + IIf(IsNull(rsReverse!BuyersOrder), "", Trim(rsReverse!BuyersOrder)) + "'," & _
            "'" + IIf(IsNull(rsReverse!Salesperson1), "", Trim(rsReverse!Salesperson1)) + "'," & _
            "'" + IIf(IsNull(rsReverse!Salesperson2), "", Trim(rsReverse!Salesperson2)) + "'," & _
            "'" + IIf(IsNull(rsReverse!Salesperson3), "", Trim(rsReverse!Salesperson3)) + "'," & _
            "'" + IIf(IsNull(rsReverse!TMSpecifier), "", Trim(rsReverse!TMSpecifier)) + "'," & _
            "0," & _
            "'" + IIf(IsNull(rsReverse!shipmthd), "", Trim(rsReverse!shipmthd)) + "'," & _
            "'" + IIf(IsNull(rsReverse!OriginCountry), "", Trim(rsReverse!OriginCountry)) + "'," & _
            "'" + IIf(IsNull(rsReverse!VehicleType), "", Trim(rsReverse!VehicleType)) + "'," & _
            "''," & _
            "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
            TSQL = TSQL + "'R'," & _
            "'" + rsReverse!DebitRef + "'," & _
            "'" + "Reversal - " + Trim(rsReverse!DebitRef) + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
    End If
    
    ' Now Create a matching trnlogbp record as a line of the credit note
    
    ' set gintSalesSplit (% to salesperson1)
    Call setSalesSplit(Trim(rsCredits!Orderno))
        
    TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsCredits!Orderno) + "'"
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
    ",DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,DebitReason,DebitRef,Comments) VALUES (" & _
    "'" + gstrBatchNumber + "'," & _
    "'" + Trim(txtCreditNoteNo) + "','" + Format(txtDocDate, gconstDDMMYYYY) + "',"
    TSQL = TSQL + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + "," & _
    "'" + Trim(rsCredits!branch) + "'," & _
    "'" + rsCredits!OrderType + "'," & _
    "'" + Trim(rsCredits!IntInvNo) + "'," & _
    "'" + Trim(rsCredits!Orderno) + "/" + rsCredits!AdviceNote + "'," & _
    "'" + Trim(rsCredits!AdviceNote) + "'," & _
    "'" + Trim(rsCredits!Orderno) + "'," & _
    Trim(Str(rsCredits!Line)) + "," & _
    "'" + Trim(rsCredits!Rev) + "',"
    TSQL = TSQL + Str(rsCredits!coff_no) + "," & _
    Trim(Str(rsCredits!COFF_Suffix)) + "," & _
    Trim(Str(rsCredits!seqno)) + "," & _
    "7," & _
    "'" + Trim(rsCredits!customer) + "'," & _
    "'" + Trim(rsCredits!customer) + "'," & _
    "'" + Trim(rsCredits!Supplier) + "'," & _
    "'" + Trim(rsCredits!Supplier) + "'," & _
    "'" + Trim(rsCredits!works) + "'," & _
    Trim(Str(rsCredits!TMBRickYard)) + "," & _
    "'" + IIf(IsNull(rsCredits!prodcode), "", Trim(rsCredits!prodcode)) + "'," & _
    "'" + IIf(IsNull(rsCredits!sizeshape), "", Trim(rsCredits!sizeshape)) + "'," & _
    "'" + IIf(IsNull(rsCredits!analysiscode), "", Trim(rsCredits!analysiscode)) + "'," & _
    """" + IIf(IsNull(rsCredits!Desc1), "", Trim(rsCredits!Desc1)) + """" + "," & _
    "'" + IIf(IsNull(rsCredits!Desc2), "", Trim(rsCredits!Desc2)) + "'," & _
    "'" + IIf(IsNull(rsCredits!Desc3), "", Trim(rsCredits!Desc3)) + "'," & _
    Format(rsCredits!GoodsGBP, "#########0.00") + "," + Format(rsCredits!GoodsOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsCredits!CraneGBP, "#########0.00") + "," + Format(rsCredits!CraneOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsCredits!BandGBP, "#########0.00") + "," + Format(rsCredits!BandOrderCurncyID, "#########0.00") + ",0," & _
    Format(rsCredits!HaulGBP, "#########0.00") + "," + Format(rsCredits!HaulOrderCurncyID, "#########0.00") + ",0,"
    TSQL = TSQL + "'" + Trim(rsCredits!BPper) + "'," & _
    "'" + Trim(rsCredits!HaulPer) + "'," & _
    Str(-rsCredits!qty) + "," & _
    Format(0, "#########0.00") + "," & _
    Format(-rsCredits!Goodslinevalgbp, "#########0.00") + "," + Format(-rsCredits!goodslinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsCredits!cranelinevalgbp, "#########0.00") + "," + Format(-rsCredits!cranelinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsCredits!bandlinevalgbp, "#########0.00") + "," + Format(-rsCredits!bandlinevalordercurncyid, "#########0.00") + ",0," & _
    Format(-rsCredits!haullinevalgbp, "#########0.00") + "," + Format(-rsCredits!haullinevalordercurncyid, "#########0.00") + ",0," & _
    Str(rsCredits!Goodsmoved) + "," & _
    "'" + rsCredits!DorE + "'," & _
    "'" + IIf(IsNull(rsCredits!Plot), "", Trim(rsCredits!Plot)) + "'," & _
    "'" + IIf(IsNull(rsCredits!LiftStage), "", Trim(rsCredits!LiftStage)) + "'," & _
    "'" + IIf(IsNull(rsCredits!BuyersOrder), "", Trim(rsCredits!BuyersOrder)) + "'," & _
    "'" + IIf(IsNull(rsCredits!Salesperson1), "", Trim(rsCredits!Salesperson1)) + "'," & _
    "'" + IIf(IsNull(rsCredits!Salesperson2), "", Trim(rsCredits!Salesperson2)) + "'," & _
    "'" + IIf(IsNull(rsCredits!Salesperson3), "", Trim(rsCredits!Salesperson3)) + "'," & _
    "'" + IIf(IsNull(rsCredits!TMSpecifier), "", Trim(rsCredits!TMSpecifier)) + "'," & _
    "0," & _
    "'" + IIf(IsNull(rsCredits!shipmthd), "", Trim(rsCredits!shipmthd)) + "'," & _
    "'" + IIf(IsNull(rsCredits!OriginCountry), "", Trim(rsCredits!OriginCountry)) + "'," & _
    "'" + IIf(IsNull(rsCredits!VehicleType), "", Trim(rsCredits!VehicleType)) + "'," & _
    "''," & _
    "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "',"
    TSQL = TSQL + "'" + rsDebits!reason + "'," & _
    "'" + rsCredits!applyto + "'," & _
    "'" + "Credit Note - " + Trim(rsCredits!applyto) + "')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
loopfail:
    rsCredits.MoveNext
Loop


' all detail lines finished, calculate tax and gross
curTaxTotalGBP = Format(CCur(curNetTotalGBP) * (CCur(txtTaxRate) / 100), "#########0.00")
curGrossTotalGBP = Format(CCur(curNetTotalGBP) + CCur(curTaxTotalGBP), "#########0.00")


' Now rewind the list of Debit notes again and create Dynamics transactions for ceratin of them

' Only Debit Notes E=Extra Discount and H=Money Held need to have reversal records in Dynamics

rsCredits.MoveFirst

Do While Not rsCredits.EOF
    
' remember that rscredits is the tmp_bpcrdb recordset in the tmp database
' we have to get the old debit note header to see what sort of debit note (reason) this is

    qsql = "SELECT * FROM dbo_bpdbcrhead WHERE intinvno='" + Trim(rsCredits!DebitRef) + "'"
    Set rsOriginalDebitNoteHeader = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsOriginalDebitNoteHeader.EOF And rsOriginalDebitNoteHeader.BOF Then
      MsgBox "Please note and inform IT", , "I am expecting a bpdbcrhead record in rsOriginalDebitNoteHeader"
      Exit Sub
    End If

    If rsOriginalDebitNoteHeader!reason = "E" Then GoTo wanted
    If rsOriginalDebitNoteHeader!reason = "H" Then GoTo wanted
    GoTo next_rscredit
    
wanted:

'***********************************************************************************************************************

' A Debit Note reversal is created in Dynamics for E and H types only
' as these are the only ones taken to Dynamics

'***********************************************************************************************************************

' set taxDtlID using the VAT code displayed on the screen
gstrTaxDtlID = Trim(txtTaxCode)
Call getTaxActIndx(gstrTaxDtlID)

' gstrNewDebitNoteNo was set in RestartForm and applies to all lines but is made unique below
' by suffixing the order number. It would be better to suffix the debit note number
DDD:
strNewRVDebitNote = Trim(gstrNewDebitNoteNo) & "/" & Trim(rsCredits!Orderno)

checkRVnote:
' check that the new number is unique
Call getPMMstrCNTRLNUM(strNewRVDebitNote)
If OK Then
    If MsgBox("Please tell IT first, then OK to try again", vbOKCancel, "Debit Note reversal not unique") = vbCancel Then
        MsgBox "Please create debit note reversal manually", , "Skipped"
        GoTo next_rscredit
    End If
    '
    strNewRVDebitNote = Trim(strNewRVDebitNote) & "A"
    GoTo checkRVnote
End If

gstrDocnumbr = Trim(rsCredits!Orderno) + "/" + Trim(rsCredits!AdviceNote) + "/" + Trim(rsCredits!IntInvNo)
' check that the new  docnumbr is unique
Call getPMMstrDOCNUMBR(gstrDocnumbr)
If OK Then
    MsgBox "Docnumbr " & Trim(gstrDocnumbr) & " already exists", , "Cannot create invoice"
    Exit Sub
End If
               
' Get next batch number into gstrbatchnumber
    Call getSysNos("BPBN" & gstrBranchNumber)
    If Not OK Then Exit Sub
    gstrBatchNumber = "BPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))
    Call incrementSysNos("BPBN" & gstrBranchNumber)
    
    ' An H Debit Note is normally created with 0% VAT and we must be careful to reverse it
    ' with 0% VAT and NOT take the 17.5% tax rate from the new Credit Note
    ' from 12/12/2008 the same vat code should be available in txttaxcode on the screen

    gstrTaxDtlID = Trim(rsOriginalDebitNoteHeader!TXDTLID)

' Collate data for DYNAMICS
    gstrDocumentDescriptionText = "Reversal - :" & rsCredits!Orderno
        
    ' keep these old variables temporarily
    'curNetTotalGBP = rsOriginalDebitNoteHeader!NetValue
    'curTaxTotalGBP = rsOriginalDebitNoteHeader!TaxValue
    'curGrossTotalGBP = rsOriginalDebitNoteHeader!GrossValue
    
    gcurnetgbp = rsOriginalDebitNoteHeader!netValue
    gcurtaxgbp = rsOriginalDebitNoteHeader!TaxValue
    gcurgrossgbp = rsOriginalDebitNoteHeader!GrossValue
    If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
        MsgBox "Credit Note GBP doesn't add up", , "Cant save "
        Exit Sub
    End If
     
    ' exchange rates etc will be the same as for the Credit Note above
     
    gcurNetCurncy = gcurnetgbp
    gcurTaxCurncy = gcurtaxgbp
    gcurGrossCurncy = gcurgrossgbp
    If gcurNetCurncy + gcurTaxCurncy <> gcurGrossCurncy Then
        MsgBox "Credit Note Currency doesn't add up", , "Cant save "
        Exit Sub
    End If
    
    ' set Dynamics Debit Note date to date on the screen which is the date on the supplier paper copy
    ' and has already been forced into an open period if necessary
    
    gdtmTaxDate = CDate(Format(txtDocDate, gconstDDMMYYYY))
    gdtmDueDate = CDate(Format(txtDocDate, gconstDDMMYYYY))
        
    ' get nominal indexes for this Debit Note reversal
    
    'SPLIT NOMINAL CODE HERE ###############################################
    'Dim wrkOrderNumber As String 'Declared above in similar section
    'Dim wrkSalespersonCode As String 'Declared above in similar section
    'Dim wrkSalesTerritory As String 'Declared above in similar section
    Select Case gstrBranchNumber
        Case "37", "42", "44", "47"
            wrkOrderNumber = grdCredits.TextMatrix(1, 1)
            wrkSalespersonCode = GetSalesperson1FromOrder(wrkOrderNumber)
            wrkSalesTerritory = GetSalespersonTerr(wrkSalespersonCode)
            
            If wrkSalesTerritory = "" Then
            MsgBox "BRANCH SPLIT WARNING!" & Chr(10) & Chr(10) & "There has been a problem splitting the branch, please let IT have a copy of this message." & Chr(10) & Chr(10) & "Routine: BPCreditMain.btnsave_Click (2)" & Chr(10) & "Order: " & wrkOrderNumber & Chr(10) & "Salesperson: " & wrkSalespersonCode & Chr(10) & "Territory: " & wrkSalesTerritory, vbExclamation, "Please note...."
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

' One debit note reversal transaction in its own batch for each debit note being reversed

' BATCH_HEADER
Call createBatchHeader(Now, gconstPMSource, gstrBatchNumber, gconstPMSeries, "LCA", 1, gcurgrossgbp)
       
'PM_KEY_MSTR Record
Call createPMkeyMstr(strNewRVDebitNote, gconstPMdoctypeReversal, Left(cmbSupplier, 10), gstrDocnumbr, gdtmTaxDate)
        
'PM_TRANSACTION_WORK Record
Call createPMTransactionWork(gstrBatchNumber, gconstPMSource, strNewRVDebitNote, gstrDocumentDescriptionText, Left(cmbSupplier, 10), gstrDocnumbr, gconstPMdoctypeReversal, gcurgrossgbp, gdtmTaxDate, gdtmDueDate, gcurnetgbp, gcurtaxgbp, gstrCURNCYID, gstrTaxDtlID, gintECTRX)

' PM_DISTRIBUTION_WORK_OPEN Purchase Value Record
glngSequenceNumber = 0
Call createPMDistribution(DBName, strNewRVDebitNote, 0, gcurnetgbp, 0, gcurnetgbp, PurchActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypePurchase)
        
' PM_DISTRIBUTION_WORK_OPEN Purchase Tax Record
Call createPMDistribution(DBName, strNewRVDebitNote, 0, gcurtaxgbp, 0, gcurTaxCurncy, glngTaxActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeTaxes)
        
' PM_DISTRIBUTION_WORK_OPEN Creditor Balance Record
Call createPMDistribution(DBName, strNewRVDebitNote, gcurgrossgbp, 0, gcurGrossCurncy, 0, CreditorActIndx, Left(cmbSupplier, 10), gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, gconstPMdisttypeCreditors)
    
' PM_TAX_WORK Record
Call createPMTax(strNewRVDebitNote, gconstPMdoctypeReversal, Left(cmbSupplier, 10), gstrBatchNumber, gstrTaxDtlID, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, glngTaxActIndx, rsCurrency!CURRNIDX)
        
'***********************************************************************************************
        
next_rscredit:

        rsCredits.MoveNext
Loop
   
all_done:


Unload BPCreditMain

End Sub



Private Sub cmbDeals_Click()

' populate bottom grid with all debit notes for this Order number

qsql = "SELECT dbo_bpdbcrdet.*,invoicedate,reason,TxDtlID FROM dbo_bpdbcrdet,dbo_bpdbcrhead WHERE " & _
    "dbo_bpdbcrhead.intinvno=dbo_bpdbcrdet.intinvno AND dbo_bpdbcrhead.supplier='" & _
    Left(cmbSupplier, 10) + "' AND reversed=0 and orderno='" + Trim(cmbDeals) + "'" & _
    " and doctype='D' AND reason<>'E' " & _
    "ORDER BY dbo_bpdbcrdet.intinvno,orderno,line,coff_no,coff_suffix"
    
Set rsDebits = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsDebits.BOF And rsDebits.EOF Then
    MsgBox "There are no outstanding debit notes for this deal", vbOKOnly, "No debit notes available"
    grdDebits.Clear
Else
    PopulateDebitGrid
    cmbSupplier.Enabled = False
End If
DoEvents

End Sub

Private Sub cmbDeals_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
cmbSupplier.SetFocus

End Sub

Private Sub cmbSupplier_Click()

'If Trim(cmbSupplier) <> "" Then

    
        
    ' from 12/12/2008 VAT code and rate is set when a Debit Note is selected
    'txtTaxCode = Trim(rsSupplier!taxschid)
    'cmbTaxes = Trim(rsSupplier!taxschid)
        
    ' get taxrate for theis ID
    'Call getTaxActIndx(rsSupplier!taxschid)
    'If Not OK Then Exit Sub
    
    'txtTaxRate = gcurTXDTLPCT
    
 '   txtDocDate.SetFocus
'End If

End Sub

Private Sub cmbTaxes_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtOrigNetval.SetFocus

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtDocDate.SetFocus
End Sub

Private Sub cmbSupplier_LostFocus()
' get supplier record for tax schedule ID and later use
    Call getSupplier(Left(cmbSupplier, 10))
    If Not OK Then Exit Sub
End Sub

Private Sub Form_Load()

If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        rsAllSuppliers.MoveNext
    Loop
End If
RestartForm

End Sub
Sub PopulateDebitGrid()

' grddebits is the bottom grid
' rsdebits was created when the order number was selected

rsDebits.MoveLast
rsDebits.MoveFirst

grdDebits.SelectionMode = flexSelectionByRow
grdDebits.AllowUserResizing = flexResizeColumns
grdDebits.Rows = rsDebits.RecordCount + 1
grdDebits.FixedRows = 1
grdDebits.Cols = 13
grdDebits.ColWidth(0) = 1200
grdDebits.ColWidth(1) = 1000
grdDebits.ColWidth(2) = 1000
grdDebits.ColWidth(3) = 900
grdDebits.ColWidth(4) = 1200
grdDebits.ColWidth(5) = 1000
grdDebits.ColWidth(6) = 1000
grdDebits.ColWidth(7) = 900
grdDebits.ColWidth(8) = 900
grdDebits.ColWidth(9) = 900
grdDebits.ColWidth(10) = 900
grdDebits.ColWidth(11) = 1000
grdDebits.ColWidth(12) = 1500

grdDebits.Row = 0
grdDebits.Col = 0
grdDebits.Text = "Debit Note No"
grdDebits.Col = 1
grdDebits.Text = "Advice Note"
grdDebits.Col = 2
grdDebits.Text = "Order No"
grdDebits.Col = 3
grdDebits.Text = "Call Off"
grdDebits.Col = 4
grdDebits.Text = "BP Invoice No"
grdDebits.Col = 5
grdDebits.Text = "DN Date"
grdDebits.Col = 6
grdDebits.Text = "Reason"
grdDebits.Col = 7
grdDebits.Text = "Goods"
grdDebits.Col = 8
grdDebits.Text = "Crane"
grdDebits.Col = 9
grdDebits.Text = "Banding"
grdDebits.Col = 10
grdDebits.Text = "Haulage"
grdDebits.Col = 11
grdDebits.Text = "Total"
grdDebits.Col = 12
grdDebits.Text = "VAT Code"

grdDebits.Row = 0
Do While Not rsDebits.EOF
    grdDebits.Row = grdDebits.Row + 1
    grdDebits.Col = 0
    grdDebits.Text = rsDebits!IntInvNo
    grdDebits.Col = 1
    grdDebits.Text = rsDebits!AdviceNote
    grdDebits.Col = 2
    grdDebits.Text = rsDebits!Orderno
    grdDebits.Col = 3
    grdDebits.Text = Trim(Str(rsDebits!coff_no))
    grdDebits.Col = 4
    grdDebits.Text = rsDebits!DebitRef
    grdDebits.Col = 5
    grdDebits.Text = Format(rsDebits!InvoiceDate, gconstDDMMYYYY)
    grdDebits.Col = 6
    Select Case rsDebits!reason
    Case "P"
        grdDebits.Text = "Price Overcharge"
    Case "Q"
        grdDebits.Text = "Quality"
    Case "E"
        grdDebits.Text = "Extra Discount"
    Case "C"
        grdDebits.Text = "Credit on Statement"
    Case "M"
        grdDebits.Text = "Quantity Overcharge"
    Case "L"
        grdDebits.Text = "Overcharge Letter"
    Case "N"
        grdDebits.Text = "Returned Bricks"
    Case "H"
        grdDebits.Text = "Money Held"
    Case "O"
        grdDebits.Text = "Unknown reason"
    End Select
    grdDebits.Col = 7
    grdDebits.Text = Format(rsDebits!Goodslinevalgbp, "########0.00")
    grdDebits.Col = 8
    grdDebits.Text = Format(rsDebits!cranelinevalgbp, "########0.00")
    grdDebits.Col = 9
    grdDebits.Text = Format(rsDebits!bandlinevalgbp, "########0.00")
    grdDebits.Col = 10
    grdDebits.Text = Format(rsDebits!haullinevalgbp, "########0.00")
    grdDebits.Col = 11
    grdDebits.Text = Format(CCur(Format(rsDebits!Goodslinevalgbp, "########0.00")) + CCur(Format(rsDebits!cranelinevalgbp, "########0.00")) + CCur(Format(rsDebits!bandlinevalgbp, "########0.00")) + CCur(Format(rsDebits!haullinevalgbp, "########0.00")), "#########0.00")
    grdDebits.Col = 12
    grdDebits.Text = rsDebits!TXDTLID
    
    rsDebits.MoveNext
Loop


End Sub

Sub PopulateDealList()

Screen.MousePointer = 11
DoEvents

qsql = "SELECT DISTINCT orderno FROM dbo_bpdbcrdet,dbo_bpdbcrhead WHERE reversed=0 AND " & _
        " doctype='D' AND dbo_bpdbcrhead.supplier='" + Left(cmbSupplier, 10) + "' " & _
        " AND reason<>'E' AND dbo_bpdbcrdet.branch='" + gstrBranchNumber + "' AND " & _
        " dbo_bpdbcrdet.intinvno=dbo_bpdbcrhead.intinvno ORDER BY orderno"
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTemp.BOF And rsTemp.EOF Then
    MsgBox "There are no outstanding debit notes for this supplier", vbOKOnly, "No Data"
    Exit Sub
End If

cmbDeals.Clear
'rsTemp.MoveLast
rsTemp.MoveFirst
Do While Not rsTemp.EOF
    cmbDeals.AddItem rsTemp!Orderno
    rsTemp.MoveNext
Loop

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsDebits = Nothing

Set rsOrdHead = Nothing
Set rsCredits = Nothing

Set rsReverse = Nothing





End Sub

Private Sub grdDebits_DblClick()
Dim SQLCrit As String

' a debit note in bottom grid has been double-clicked
' put it straight into top grid without any other screen

If rsDebits.BOF And rsDebits.EOF Then Exit Sub

If Not IsDate(txtDocDate) Then
    MsgBox "Please enter a valid date first", vbOKOnly, "Required Data"
    txtDocDate.SetFocus
    Exit Sub
End If

rsDebits.MoveFirst
rsDebits.Move grdDebits.Row - 1

grdDebits.Col = 12
' is the VAT code and rate already set for this Debit Note by a previous line ?
If Len(Trim(txtTaxCode)) = 0 Then
    ' first invoice line being clicked so set the VAT code and rate for the Debit Note
    txtTaxCode = grdDebits.Text
    txtCNTaxCode = txtTaxCode
    Call getTaxActIndx(txtTaxCode)
    txtTaxRate = gcurTXDTLPCT
    txtCNTaxRate = gcurTXDTLPCT
Else
    ' check VAT code on new line matches code already set for the Debit Note
    If Trim(txtTaxCode) <> Trim(grdDebits.Text) Then
        MsgBox "VAT Code is set to " & txtTaxCode & " for debit notes above", , "You cant select a Debit Note with a different VAT code"
        Exit Sub
    End If
End If

' Check that the chosen Debit Note isnt already in the top grid which is table tmp_bpcrdb

qsql = "SELECT branch FROM tmp_bpcrdb WHERE branch='" + Trim(rsDebits!branch) + "' AND " & _
    "ordertype='" + rsDebits!OrderType + "'  AND " & _
    "advicenote='" + rsDebits!AdviceNote + "' AND orderno='" + rsDebits!Orderno + "' AND " & _
    "line=" + Str(rsDebits!Line) + " AND rev='" + rsDebits!Rev + "' AND " & _
    "coff_no=" + Str(rsDebits!coff_no) + " AND coff_suffix=" + Str(rsDebits!COFF_Suffix) + " AND " & _
    "seqno=" + Str(rsDebits!seqno)
Set rsTemp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsTemp.EOF And rsTemp.BOF) Then
    MsgBox "You cannot add the same line twice", vbOKOnly, "Cannot add row"
    Exit Sub
End If



Select Case CR_Rsn
Case Is = ""
    If rsDebits!reason = "H" Then
        CR_Rsn = "H"
    Else
        CR_Rsn = "S"
    End If
Case Is = "S"
    If rsDebits!reason = "H" Then
        MsgBox "This credit note is already dealing with standard debit notes, and you cannot mix 'Money Held' debit notes", vbOKOnly, "Cannot add line"
        Exit Sub
    End If
Case Is = "H"
    If rsDebits!reason <> "H" Then
        MsgBox "This credit note is already dealing with 'Money Held' debit notes, and you cannot mix standard debit notes", vbOKOnly, "Cannot add line"
        Exit Sub
    End If
End Select

BPCreditDet.Show vbModal

PopulateCreditGrid

End Sub

Private Sub txtCNTaxCode_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
cmbDeals.SetFocus
End Sub

Private Sub txtCNTaxCode_LostFocus()
' the VAT code for the Credit Note can be overidden - check that it is valid
If Not VATCodeIsValid(txtCNTaxCode, "PM") Then
    MsgBox txtCNTaxCode, , "Invalid Credit Note VAT Code"
    Exit Sub
End If
' set taxDtlID for Credit Note using the VAT code displayed on the screen
gstrTaxDtlID = Trim(txtCNTaxCode)
Call getTaxActIndx(gstrTaxDtlID)
txtCNTaxRate = gcurTXDTLPCT

' next call recalculates the VAT and Gross at the bottom of the screen
PopulateCreditGrid
End Sub


Private Sub txtCreditNoteNo_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtCreditNoteNo = UCase(txtCreditNoteNo) ' 30/11/05
txtOrigNetval.SetFocus


End Sub

Private Sub txtCreditNoteNo_LostFocus()
txtCreditNoteNo = UCase(txtCreditNoteNo)
End Sub

Private Sub txtDocDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtCreditNoteNo.SetFocus

End Sub

Private Sub txtDocDate_LostFocus()
If Not IsDate(txtDocDate) Then
    MsgBox "Not a valid date"
    Exit Sub
End If
' populates little combo with all order numbers having debit notes for this supplier
    PopulateDealList
End Sub



Sub RestartForm()

Dim rsTaxes As Recordset

TSQL = "DELETE * FROM tmp_bpcrdb"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
qsql = "SELECT * FROM tmp_bpcrdb"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

CR_Rsn = ""
txtCreditNoteNo.MaxLength = 10
txtDocDate = ""
txtDiscValue = 0#
txtDiscPerc = 0#
txtOrigNetval = 0#
txtNetvalue = 0#
txtTaxvalue = 0#
txtGrossvalue = 0#
txtCredNet = 0#
txtCredTax = 0#
txtCredGross = 0#
grdDebits.Clear
grdCredits.Clear

' get next temp BP number
Call getSysNos("TMPBPCR")
Call incrementSysNos("TMPBPCR")
Temp_BP_Cr_No = "CR" & Trim(Str(rsSysNos!numval))

' get next Debit Note Reversal number
Call getSysNos("BPRV")
Call incrementSysNos("BPRV")
gstrNewDebitNoteNo = "RV" & Trim(Str(rsSysNos!numval))


btnsave.Enabled = True
End Sub

Sub PopulateCreditGrid()

' grdcredits is the top grid.
' each save has been adding lines to table tmp_bpcrdb

txtCredNet = 0

' get the recordset again
qsql = "SELECT * FROM tmp_bpcrdb"
Set rsCredits = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
If rsCredits.BOF And rsCredits.EOF Then Exit Sub

' repopulate the top grid
rsCredits.MoveLast
rsCredits.MoveFirst

grdCredits.SelectionMode = flexSelectionByRow
grdCredits.AllowUserResizing = flexResizeColumns
grdCredits.Rows = rsCredits.RecordCount + 1
grdCredits.FixedRows = 1
grdCredits.Cols = 12
grdCredits.ColWidth(0) = 1200
grdCredits.ColWidth(1) = 1000
grdCredits.ColWidth(2) = 1000
grdCredits.ColWidth(3) = 900
grdCredits.ColWidth(4) = 1200
grdCredits.ColWidth(5) = 0
grdCredits.ColWidth(6) = 0
grdCredits.ColWidth(7) = 900
grdCredits.ColWidth(8) = 900
grdCredits.ColWidth(9) = 900
grdCredits.ColWidth(10) = 900
grdCredits.ColWidth(11) = 1000

grdCredits.Row = 0
grdCredits.Col = 0
grdCredits.Text = "Debit Note No"
grdCredits.Col = 1
grdCredits.Text = "Order No"
grdCredits.Col = 2
grdCredits.Text = "Advice Note"
grdCredits.Col = 3
grdCredits.Text = "Call Off"
grdCredits.Col = 4
grdCredits.Text = "BP Invoice No"
grdCredits.Col = 5
grdCredits.Text = "DN Date"
grdCredits.Col = 6
grdCredits.Text = "Reason"
grdCredits.Col = 7
grdCredits.Text = "Goods"
grdCredits.Col = 8
grdCredits.Text = "Crane"
grdCredits.Col = 9
grdCredits.Text = "Banding"
grdCredits.Col = 10
grdCredits.Text = "Haulage"
grdCredits.Col = 11
grdCredits.Text = "Total"

grdCredits.Row = 0
Do While Not rsCredits.EOF
    grdCredits.Row = grdCredits.Row + 1
    grdCredits.Col = 0
    grdCredits.Text = rsCredits!DebitRef
    grdCredits.Col = 1
    grdCredits.Text = rsCredits!AdviceNote
    grdCredits.Col = 2
    grdCredits.Text = rsCredits!Orderno
    grdCredits.Col = 3
    grdCredits.Text = Trim(Str(rsCredits!coff_no))
    grdCredits.Col = 4
    grdCredits.Text = rsCredits!applyto
    
    grdCredits.Col = 7
    grdCredits.Text = Format(rsCredits!Goodslinevalgbp, "########0.00")
    grdCredits.Col = 8
    grdCredits.Text = Format(rsCredits!cranelinevalgbp, "########0.00")
    grdCredits.Col = 9
    grdCredits.Text = Format(rsCredits!bandlinevalgbp, "########0.00")
    grdCredits.Col = 10
    grdCredits.Text = Format(rsCredits!haullinevalgbp, "########0.00")
    grdCredits.Col = 11
    grdCredits.Text = Format(CCur(Format(rsCredits!Goodslinevalgbp, "########0.00")) + CCur(Format(rsCredits!cranelinevalgbp, "########0.00")) + CCur(Format(rsCredits!bandlinevalgbp, "########0.00")) + CCur(Format(rsCredits!haullinevalgbp, "########0.00")), "#########0.00")
    txtCredNet = txtCredNet + CCur(grdCredits.Text)
    rsCredits.MoveNext
Loop

txtCredTax = CCur(txtCredNet) * (CCur(txtCNTaxRate) / 100)
txtCredGross = CCur(txtCredNet) + CCur(txtCredTax)
End Sub

Sub SaveCreditNote()


End Sub



Private Sub txtOrigNetval_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtDiscPerc.SetFocus

End Sub

Private Sub txtOrigNetval_LostFocus()
If Not IsNumeric(txtOrigNetval) Then
    txtOrigNetval = 0
End If

RecalcInvvals
End Sub

Private Sub txtDiscPerc_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtDiscValue.SetFocus

End Sub

Private Sub txtDiscPerc_LostFocus()
If Not IsNumeric(txtDiscPerc) Then
    txtDiscPerc = 0
End If

RecalcInvvals

End Sub

Private Sub txtDiscValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtNetvalue.SetFocus

End Sub

Private Sub txtDiscValue_LostFocus()
If Not IsNumeric(txtDiscValue) Then
    txtDiscValue = 0
End If

txtNetvalue = CCur(txtOrigNetval) - txtDiscValue

End Sub
Private Sub txtTaxValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtGrossvalue.SetFocus

End Sub

Private Sub txtTaxValue_LostFocus()
If Val(txtTaxvalue) = 0 Then
    txtTaxvalue = 0
End If
End Sub
Private Sub txtGrossvalue_LostFocus()
If Val(txtGrossvalue) = 0 Then
    txtGrossvalue = 0
End If

If Not IsNumeric(txtNetvalue) Then
    MsgBox "Please enter a figure for Nett Value", vbOKOnly, "Required data"
    txtNetvalue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtTaxvalue) Then
    MsgBox "Please enter a figure for VAT Value", vbOKOnly, "Required data"
    txtTaxvalue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtGrossvalue) Then
    MsgBox "Please enter a figure for Gross Value", vbOKOnly, "Required data"
    txtGrossvalue.SetFocus
    Exit Sub
End If

If CCur(txtNetvalue) + CCur(txtTaxvalue) <> CCur(txtGrossvalue) Then
    MsgBox "The supplier's net plus tax values do not equal the gross value entered. The transaction cannot be saved like this.", vbOKOnly, "Bad Data"
    Exit Sub
End If

End Sub


Sub RecalcInvvals()

txtDiscValue = Format(CCur(txtOrigNetval) * (CCur(txtDiscPerc) / 100), "########0.00")
txtNetvalue = Format(CCur(txtOrigNetval) - CCur(txtDiscValue), "########0.00")

End Sub

Private Sub txtNetValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtTaxvalue.SetFocus

End Sub

Private Sub txtNetValue_LostFocus()
If Val(txtNetvalue) = 0 Then
    txtNetvalue = 0
End If
End Sub
