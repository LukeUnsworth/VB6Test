VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form AgentSPCredit 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Enter Agent SP Credit Note"
   ClientHeight    =   6630
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8760
   Icon            =   "AgentSPCredit.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   8760
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtSchedule 
      Height          =   375
      Left            =   1320
      TabIndex        =   23
      Top             =   2400
      Width           =   2415
   End
   Begin VB.TextBox txtCustomer 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   360
      TabIndex        =   22
      Top             =   5400
      Width           =   2415
   End
   Begin VB.ComboBox cmbCRReasons 
      Height          =   315
      ItemData        =   "AgentSPCredit.frx":0442
      Left            =   1380
      List            =   "AgentSPCredit.frx":0452
      Locked          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   360
      Width           =   4755
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1140
      Width           =   3135
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   7080
      TabIndex        =   11
      Top             =   5880
      Width           =   1635
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Save and Post Credit"
      Height          =   615
      Left            =   5040
      TabIndex        =   10
      Top             =   5880
      Width           =   1875
   End
   Begin VB.TextBox txtGrossValue 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6960
      TabIndex        =   9
      Top             =   5580
      Width           =   1695
   End
   Begin VB.TextBox txtVATValue 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6960
      TabIndex        =   8
      Top             =   5280
      Width           =   1695
   End
   Begin VB.TextBox txtNetValue 
      Height          =   285
      Left            =   6960
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   4980
      Width           =   1695
   End
   Begin VB.TextBox txtTaxRate 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3720
      TabIndex        =   6
      Top             =   1500
      Width           =   795
   End
   Begin VB.ComboBox cmbTaxes 
      Height          =   315
      Left            =   1380
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1500
      Width           =   1695
   End
   Begin VB.TextBox txtTMCreditNo 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1380
      TabIndex        =   0
      Top             =   60
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox cmbCustomers 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1380
      TabIndex        =   3
      Text            =   "cmbCustomers"
      Top             =   780
      Width           =   7275
   End
   Begin MSMask.MaskEdBox txtTMCreditDate 
      Height          =   255
      Left            =   6960
      TabIndex        =   1
      Top             =   60
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.Label Label6 
      Caption         =   "Schedule"
      Height          =   255
      Left            =   60
      TabIndex        =   24
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Label Label17 
      Caption         =   "Reason"
      Height          =   255
      Left            =   60
      TabIndex        =   21
      Top             =   420
      Width           =   735
   End
   Begin VB.Line Line4 
      X1              =   60
      X2              =   8640
      Y1              =   2280
      Y2              =   2280
   End
   Begin VB.Label Label15 
      Caption         =   "Address"
      Height          =   255
      Left            =   60
      TabIndex        =   20
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Line Line3 
      X1              =   8520
      X2              =   60
      Y1              =   4860
      Y2              =   4860
   End
   Begin VB.Line Line2 
      X1              =   60
      X2              =   8640
      Y1              =   1860
      Y2              =   1920
   End
   Begin VB.Line Line1 
      X1              =   6120
      X2              =   60
      Y1              =   720
      Y2              =   720
   End
   Begin VB.Label Label13 
      Caption         =   "Gross Value"
      Height          =   255
      Left            =   5760
      TabIndex        =   19
      Top             =   5580
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "VAT Value"
      Height          =   255
      Left            =   5760
      TabIndex        =   18
      Top             =   5280
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Nett Value"
      Height          =   255
      Left            =   5760
      TabIndex        =   17
      Top             =   5040
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Rate"
      Height          =   255
      Left            =   3240
      TabIndex        =   16
      Top             =   1560
      Width           =   615
   End
   Begin VB.Label Label4 
      Caption         =   "Tax Code"
      Height          =   255
      Left            =   60
      TabIndex        =   15
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Credit Number"
      Height          =   255
      Left            =   60
      TabIndex        =   14
      Top             =   60
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Credit Date"
      Height          =   255
      Left            =   5640
      TabIndex        =   13
      Top             =   60
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Customer"
      Height          =   255
      Left            =   60
      TabIndex        =   12
      Top             =   780
      Width           =   735
   End
End
Attribute VB_Name = "AgentSPCredit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()

Dim PYMTRMID As String
Dim cSalesperson1 As String
Dim cSalesperson2 As String
Dim cSalesperson3 As String

MsgBox "AGENT SP CREDIT ERROR!" & Chr(10) & Chr(10) & "This function should not be used, if you're sure it is please speak to IT about setting up the split nominal codes first.", vbCritical, "Please note...."
Exit Sub

' Creates
'   Dynamics Credit Note in its own batch
'   Trnlogsp record
'   1 SPFFCredit record which contains Header and detail info

If Not Is_OK Then Exit Sub

btnAdd.Enabled = False

' round fields and apply last ditch checks
gcurnetgbp = CCur(Format(txtNetValue, "########0.00"))
gcurtaxgbp = CCur(Format(txtVATValue, "########0.00"))
gcurgrossgbp = CCur(Format(txtGrossValue, "########0.00"))

gcurNetCurncy = gcurnetgbp
gcurTaxCurncy = gcurtaxgbp
gcurGrossCurncy = gcurgrossgbp

If gcurnetgbp + gcurtaxgbp <> gcurgrossgbp Then
    MsgBox "Invoice doesn't add up", , "Cant save"
    Exit Sub
End If

gdtmTaxDate = CDate(Format(txtTMCreditDate, gconstDDMMYYYY))
gdtmDueDate = gdtmTaxDate

' Get & update batch number
    
Call getSysNos("SPBN" & Trim(gstrBranchNumber))
gstrBatchNumber = "SPB" & gstrBranchNumber & "/" & Trim(Str(rsSysNos!numval))
Call incrementSysNos("SPBN" & Trim(gstrBranchNumber))

' Get and increment next credit note number
' system key is shared by all branches so make
' unique by sticking the branch in front as well

Set_Credit_Note_Number:
Call getSysNos(gconstSPCR & gstrBranchNumber)
If Not OK Then Exit Sub
Call incrementSysNos(gconstSPCR & gstrBranchNumber)
txtTMCreditNo = "CR" & Trim(rsSysNos!numval)
If Not SPInvoiceIsUnique(txtTMCreditNo) Then
'The Invoice Number was NOT unique - set again and check again
    GoTo Set_Credit_Note_Number
End If

' set these
gstrDocnumbr = gstrDummyOrder & "/" & Trim(txtTMCreditNo)
gstrDocumentDescriptionText = "Credit for " & Trim(txtSchedule)

' get customer here if required
' believe PYMTRMID is not required for a credit note ?

PYMTRMID = ""

' get the currency record for this header to get CURRNIDX which is used
' by all distribution records below, even gbp

gstrCURNCYID = "GBP"
Call getCurrency(gstrCURNCYID)
    
' temporarily set ectrx flag
    
gintECTRX = 0

'SPLIT NOMINAL CODE HERE - SEE ABOVE AS DOESN'T LOOK LIKE THIS IS USED ANY MORE
Call getSalesActIndx(gstrBranchNumber, gdtmTaxDate)   ' sets SalesActIndx
Call getDebtorActIndx(gstrBranchNumber, gdtmTaxDate)  ' sets DebtorActIndx
Call getTaxActIndx(cmbTaxes)    ' sets glngTaxActIndx
'##############################################################################

'MsgBox "Dynamics not created"
'GoTo createFreeFormatCredit

'***********************************************************************************************************

' DYNAMICS stuff

'Insert batch header, only 1 document in the batch so set values now
Call createBatchHeader(Now, gconstRMSource, gstrBatchNumber, gconstRMSeries, "LCA", 1, gcurgrossgbp)

Call createRMKeyMstr(txtTMCreditNo, gconstRMdtypalCreditNote, Left(cmbCustomers, 10), gdtmTaxDate)

Call createRMSalesWork(gconstRMdoctypeCreditNote, gconstRMdtypalCreditNote, txtTMCreditNo, gdtmTaxDate, gstrBatchNumber, Left(cmbCustomers, 10), Trim(cmbAddress), "DELIVERED", gstrDocnumbr, cmbTaxes, gcurnetgbp, 0, 0, gcurtaxgbp, 1, gcurgrossgbp, 0, PYMTRMID, gstrCURNCYID, gstrDocumentDescriptionText, gdtmTaxDate, 0, gdtmTaxDate, 0, 0, gdtmTaxDate, gintECTRX)

' Create Sales distribution
glngSequenceNumber = 0
Call createRMDistribution(txtTMCreditNo, gconstRMdtypalCreditNote, gconstRMdisttypeCreditNote, Left(cmbCustomers, 10), 0, gcurnetgbp, 0, gcurNetCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, SalesActIndx)

' Create VAT distribution
Call createRMDistribution(txtTMCreditNo, gconstRMdtypalCreditNote, gconstRMdisttypeTaxes, Left(cmbCustomers, 10), 0, gcurtaxgbp, 0, gcurTaxCurncy, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, glngTaxActIndx)

' Create Debtor control value distribution
Call createRMDistribution(txtTMCreditNo, gconstRMdtypalCreditNote, gconstRMdisttypeDebtors, Left(cmbCustomers, 10), gcurgrossgbp, 0, gcurGrossCurncy, 0, gstrCURNCYID, rsCurrency!CURRNIDX, NextSequenceNumber, DebtorActIndx)

' Create RM_Tax_Work record
Call createRMTax(gstrBatchNumber, gconstRMdtypalCreditNote, txtTMCreditNo, Left(cmbCustomers, 10), cmbTaxes, glngTaxActIndx, gcurtaxgbp, gcurTaxCurncy, gcurnetgbp, gcurNetCurncy, 0, 0, rsCurrency!CURRNIDX)

'************************************************************************************************************

createFreeFormatCredit:

Call createSPFreeFormCredit(Left(cmbCustomers, 10), cmbAddress, txtTMCreditNo, gdtmTaxDate, gcurnetgbp, gcurtaxgbp, gcurgrossgbp, cmbTaxes, txtTaxRate, txtSchedule)



MsgBox "Credit Note " & Trim(txtTMCreditNo) & " Posted in Batch number:" & Trim(gstrBatchNumber), vbOKOnly, "Posting Complete"

Unload Me
End Sub

Private Sub btncancel_Click()
Unload Me
End Sub

Private Sub cmbAddress_Click()

' read the customer address record
Call getCustAddress(Left(cmbCustomers, 10), cmbAddress)
If Not OK Then
End If

' set VAT code
' cmbtaxes_click sets the VAT rate and recalculates the invoice totals

cmbTaxes = Trim(rsCustAddr!taxschid)


End Sub


Private Sub cmbCustomers_Click()
If Trim(cmbCustomers) = "" Then Exit Sub

' get customer record for tax schedule
    
    Call getCustomer(Left(cmbCustomers, 10))
    If Not OK Then
        MsgBox Left(cmbCustomers, 10), , "Cannot find customer"
        Exit Sub
    End If
        
' select all addresses for this customer and display in drop-down

    cmbAddress.Clear
    Call getCustAddresses(Left(cmbCustomers, 10))
    If Not OK Then
        MsgBox "There are no addresses for this customer", vbOKOnly, "No Data"
        Exit Sub
    End If
    
    rsCustAddr.MoveFirst
    Do While Not rsCustAddr.EOF
        cmbAddress.AddItem Trim(rsCustAddr!adrscode)
        rsCustAddr.MoveNext
    Loop
    
      
' set the address to the one in the customer record ( normally statement)
' this forces cmbtaxes to be set and the tax rate recalculated
    cmbAddress = Trim(rsCustomer!adrscode)
    
    
    
    
    
End Sub



Private Sub cmbTaxes_Click()
If Trim(cmbTaxes) <> "" Then
    glngTaxActIndx = garrTaxActIndx(cmbTaxes.ListIndex)
    gcurTXDTLPCT = garrTaxRates(cmbTaxes.ListIndex)
    
    txtTaxRate = gcurTXDTLPCT
    RecalcVals
End If
End Sub

Private Sub Form_Load()


If Not rsAllCustomers.BOF Or Not rsAllCustomers.EOF Then
    rsAllCustomers.MoveFirst
    Do While Not rsAllCustomers.EOF
        'v7.4.9 20/7/01
        'If Right(Trim(rsAllCustomers!custnmbr), 2) = gstrBranchNumber Then
        If Trim(rsAllCustomers!salsterr) = Trim(gstrBranchNumber) Then
            cmbCustomers.AddItem (rsAllCustomers!CUSTNMBR + "  " + rsAllCustomers!custname)
        End If
        rsAllCustomers.MoveNext
    Loop
End If

' populate taxes cmb

For i = 1 To UBound(garrTaxCodes)
    If Trim(garrTaxCodes(i)) = "UKOUTPUT17.5" Then GoTo next_code ' replaced by UKOUTPUT17.5%
    If garrTXDTLTYP(i) <> 1 Then GoTo next_code
    cmbTaxes.AddItem Trim(garrTaxCodes(i))
    ' store the index for this tax rate so we can find the rate and actindex later
    cmbTaxes.ItemData(cmbTaxes.NewIndex) = i
next_code:
  
Next i

End Sub

Private Sub txtNetValue_LostFocus()

RecalcVals

End Sub



Sub RecalcVals()
If IsNumeric(txtNetValue) And IsNumeric(txtTaxRate) Then
    txtNetValue = Format(txtNetValue, "#########0.00")
    txtVATValue = Format((CCur(txtTaxRate) / 100) * CCur(txtNetValue), "########0.00")
    txtGrossValue = Format(CCur(txtNetValue) + CCur(txtVATValue), "#########0.00")
Else
    txtVATValue = Format(0, "###0.00")
    txtGrossValue = Format(0, "###0.00")
End If

End Sub

Function Is_OK()

RecalcVals

Is_OK = False





If Not IsDate(txtTMCreditDate) Then
    MsgBox "Please enter a valid Credit Note Date", vbOKOnly, "Required Data"
    txtTMCreditDate.SetFocus
'    Is_OK = False
    Exit Function
End If


    If Format(txtTMCreditDate, gconstDDMMYYYY) > gdteSLPeriod2EndDate Or Format(txtTMCreditDate, gconstDDMMYYYY) < gdteSLPeriod1StartDate Then
        MsgBox "The credit note date must be between " + Str(gdteSLPeriod1StartDate) + " and " + Str(gdteSLPeriod2EndDate), vbOKOnly, "Invalid Date"
        txtTMCreditDate.SetFocus
'        Is_OK = False
        Exit Function
    End If


If Trim(cmbCRReasons) = "" Then
    MsgBox "Please select a reason for this credit note", vbOKOnly, "Required Data"
    cmbCRReasons.SetFocus
'    Is_OK = False
    Exit Function
End If

If Trim(cmbCustomers) = "" Or cmbCustomers.ListIndex = -1 Then
    MsgBox "Please select a customer", vbOKOnly, "Required Data"
    cmbCustomers.SetFocus
'    Is_OK = False
    Exit Function
End If

If Trim(cmbAddress) = "" Then
    MsgBox "Please select an address", vbOKOnly, "Required Data"
    cmbAddress.SetFocus
'    Is_OK = False
    Exit Function
End If

If Trim(cmbTaxes) = "" Then
    MsgBox "Please select a Tax Code", vbOKOnly, "Required Data"
    cmbTaxes.SetFocus
'    Is_OK = False
    Exit Function
End If




If Not IsNumeric(txtNetValue) Then
    MsgBox "Please enter a valid Nett Value", vbOKOnly, "Required Data"
    txtNetValue.SetFocus
'    Is_OK = False
    Exit Function
End If

If CCur(txtGrossValue) = 0 Then
    MsgBox "This credit note has zero value", vbOKOnly, "Cannot Save"
    txtNetValue.SetFocus
'    Is_OK = False
    Exit Function
End If



' check VAT code is valid
If Not VATCodeIsValid(cmbTaxes, "RM") Then
    MsgBox cmbTaxes, , "Invalid VAT Code"
    Exit Function
End If

Is_OK = True

End Function




