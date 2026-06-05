VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPAdjustMain 
   Appearance      =   0  'Flat
   Caption         =   "Adjust Theoretical BP"
   ClientHeight    =   2085
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11355
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2085
   ScaleWidth      =   11355
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnListInv 
      Height          =   270
      Left            =   3630
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1080
      Width           =   285
   End
   Begin VB.TextBox txtVatRate 
      Enabled         =   0   'False
      Height          =   315
      Left            =   10515
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   510
      Width           =   735
   End
   Begin VB.TextBox txtVatCode 
      Enabled         =   0   'False
      Height          =   315
      Left            =   10515
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   510
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtSPInvNo 
      Height          =   315
      Left            =   1035
      MaxLength       =   10
      TabIndex        =   13
      Top             =   1050
      Width           =   2910
   End
   Begin VB.ComboBox cmbProducts 
      Height          =   315
      Left            =   5520
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   1050
      Width           =   5745
   End
   Begin VB.TextBox txtProdLine 
      Height          =   315
      Left            =   9345
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   1050
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtdealno 
      Height          =   315
      Left            =   10185
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   1050
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      Left            =   7440
      Style           =   2  'Dropdown List
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   510
      Width           =   1815
   End
   Begin VB.ComboBox cmbCRReasons 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1035
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   510
      Width           =   4575
   End
   Begin VB.CommandButton btncancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   9900
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1650
      Width           =   1335
   End
   Begin VB.ComboBox cmbCustomers 
      Height          =   315
      Left            =   1035
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4575
   End
   Begin MSMask.MaskEdBox txtDocDate 
      Height          =   315
      Left            =   7440
      TabIndex        =   2
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin VB.Label lblVATRate 
      Caption         =   "VAT Rate:"
      Height          =   330
      Left            =   9675
      TabIndex        =   18
      Top             =   555
      Width           =   1020
   End
   Begin VB.Label lblSPInvoiceNo 
      Caption         =   "SP Invoice:"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   1095
      Width           =   1695
   End
   Begin VB.Label lblLine 
      Caption         =   "Product Line:"
      Height          =   255
      Left            =   4470
      TabIndex        =   14
      Top             =   1095
      Width           =   1215
   End
   Begin VB.Label lblAddress 
      Caption         =   "Address"
      Height          =   255
      Left            =   6120
      TabIndex        =   8
      Top             =   555
      Width           =   1215
   End
   Begin VB.Line Line1 
      X1              =   -150
      X2              =   20000
      Y1              =   930
      Y2              =   930
   End
   Begin VB.Label lblReason 
      Caption         =   "Reason:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   525
      Width           =   735
   End
   Begin VB.Label lblAdjustmentDate 
      Caption         =   "Adjustment Date:"
      Height          =   255
      Left            =   6120
      TabIndex        =   3
      Top             =   165
      Width           =   1215
   End
   Begin VB.Label lblCustomer 
      Caption         =   "Customer:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   165
      Width           =   1155
   End
End
Attribute VB_Name = "BPAdjustMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private rsDfltAdrsCode As Recordset
Private rsih As Recordset

Private Sub btncancel_Click()

Unload BPAdjustMain

End Sub

Private Sub btnListInv_Click()

gboolCancelled = False

WHAT_CREDIT_LIST = "BPAdjustMain"

SPCrList.Show vbModal

If gboolCancelled = True Then Exit Sub

txtSPInvNo_LostFocus

End Sub

Private Sub cmbAddress_Click()

If Trim(cmbAddress) = "" Then Exit Sub

qsql = "SELECT TX00201.txdtlpct, TX00201.taxdtlid FROM RM00102, TX00102, TX00201"
qsql = qsql & " WHERE RM00102.custnmbr = '" & Left(cmbCustomers, 10) & "'"
qsql = qsql & " AND RM00102.adrscode = '" & Trim(cmbAddress) & "'"
qsql = qsql & " AND TX00102.taxschid = RM00102.taxschid"
qsql = qsql & " AND TX00201.taxdtlid = TX00102.taxdtlid"
Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If Not rsTmp.EOF Then
txtVATRate = Format(rsTmp!txdtlpct, "#######0.00")
txtVATCode = Trim(rsTmp!TAXDTLID)
Else
    qsql = "SELECT TX00201.txdtlpct, TX00201.taxdtlid FROM RM00101, TX00102, TX00201"
    qsql = qsql & " WHERE RM00101.custnmbr = '" & Left(cmbCustomers, 10) & "'"
    qsql = qsql & " AND TX00102.taxschid = RM00101.taxschid"
    qsql = qsql & " AND TX00201.taxdtlid = TX00102.taxdtlid"
    Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not rsTmp.EOF Then
    txtVATRate = Format(rsTmp!txdtlpct, "#######0.00")
    txtVATCode = Trim(rsTmp!TAXDTLID)
    End If
End If

End Sub

Private Sub cmbAddress_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtSPInvNo.SetFocus

End Sub

Private Sub cmbCRReasons_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtDocDate.SetFocus

End Sub

Private Sub cmbCustomers_Click()

If Trim(cmbCustomers) = "" Then Exit Sub

qsql = "SELECT adrscode FROM RM00101"
qsql = qsql & " WHERE custnmbr='" + Left(cmbCustomers, 10) + "'"
Set rsDfltAdrsCode = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

qsql = "SELECT adrscode FROM RM00102"
qsql = qsql & " WHERE custnmbr='" + Left(cmbCustomers, 10) + "'"
qsql = qsql & " ORDER BY adrscode"
Set rsDeliveryAddress = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

cmbAddress.Clear

Do While Not rsDeliveryAddress.EOF
cmbAddress.AddItem rsDeliveryAddress!adrscode
rsDeliveryAddress.MoveNext
Loop

cmbAddress = rsDfltAdrsCode!adrscode

End Sub

Private Sub cmbCustomers_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If cmbCRReasons.Enabled Then
cmbCRReasons.SetFocus
Else
    txtDocDate.SetFocus
End If

End Sub

Private Sub cmbProducts_Click()

Dim seqno As Integer

seqno = getstring(cmbProducts, 1, " ")

TSQL$ = "SELECT * FROM dbo_trnlogsp"
TSQL = TSQL & " WHERE TMInvoiceno = '" & BPAdjustMain.txtSPInvNo & "'"
TSQL = TSQL & " AND TRXTYPE = 12 and seqno = " & seqno
TSQL$ = TSQL$ & " ORDER BY SEQNO"
Set rsTemp = dbCM.OpenRecordset(TSQL, dbOpenDynaset)

With rsTemp
    If .BOF And .EOF Then
    Else
        MsgBox "Ask IT to make a manual adjustment to BPtheovalgbp", , "An adjustment has already been made to " & txtSPInvNo
        Exit Sub
    End If
End With

With rsTrnLogSP
    .MoveFirst

    Do While Not .EOF
        If !seqno = seqno Then
        BPAdjustDet.Show vbModal
        Exit Sub
        End If
    .MoveNext
    Loop

MsgBox "INVOICE ERROR!" & Chr(10) & Chr(10) & "Unable to find the invoice you have selected, please try again.", vbExclamation, "Please note...."

End With
 
End Sub

Private Sub cmbProducts_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If cmbCustomers.Enabled Then
cmbCustomers.SetFocus
Else
    If cmbCRReasons.Enabled Then
    cmbCRReasons.SetFocus
    Else
        txtDocDate.SetFocus
    End If
End If
    
End Sub

Private Sub Form_Load()

SPCRComments = ""

If Not rsAllCustomers.BOF Or Not rsAllCustomers.EOF Then
rsAllCustomers.MoveFirst
    Do While Not rsAllCustomers.EOF
        If Trim(rsAllCustomers!salsterr) = Trim(gstrBranchNumber) Then
        cmbCustomers.AddItem (rsAllCustomers!CUSTNMBR + "  " + rsAllCustomers!custname)
        End If
    rsAllCustomers.MoveNext
    Loop
End If

SPCRComments = ""
txtDocDate = Format(Now(), gconstDDMMYYYY)
cmbCustomers.Enabled = True

cmbCRReasons.Clear
cmbCRReasons.AddItem SPCRReason4
cmbCRReasons.ListIndex = 0
cmbCRReasons.Enabled = True

Temp_SP_Cr_No = "CRtmp"

End Sub

Private Sub Form_Unload(Cancel As Integer)

Set rsTmp = Nothing
Set rsDfltAdrsCode = Nothing
Set rsDeliveryAddress = Nothing
Set rsCredits = Nothing
Set rsInvProdList = Nothing
Set rsInvSizeList = Nothing

End Sub

Private Sub txtDocDate_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cmbAddress.SetFocus

End Sub

Private Sub txtSPInvNo_GotFocus()

txtSPInvNo.Tag = txtSPInvNo.Text

End Sub

Private Sub txtSPInvNo_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

cmbProducts.SetFocus

End Sub

Private Sub txtSPInvNo_LostFocus()

TSQL$ = "SELECT * FROM dbo_trnlogsp"
TSQL$ = TSQL$ & " WHERE TMInvoiceno = '" & txtSPInvNo & "'"
'TSQL$ = TSQL$ & " AND TRXTYPE = 1"
TSQL$ = TSQL$ & " ORDER BY SEQNO"
Set rsTrnLogSP = dbCM.OpenRecordset(TSQL, dbOpenDynaset)

With rsTrnLogSP
    If .BOF And .EOF Then
    MsgBox txtSPInvNo, , "No invoice lines found in trnlogsp for "
    Exit Sub
    End If

    Do While Not .EOF
    cmbProducts.AddItem !seqno & " " & Trim(!Desc1)
    .MoveNext
    Loop
End With
    
End Sub

Sub PopulateProductList()

Dim LongString As String * 60
Dim strLong As String * 60

cmbCustomers.Enabled = False
cmbProducts.Clear

qsql = "SELECT invaddrcode FROM dbo_sihead"
qsql = qsql & " WHERE tminvoiceno = '" + txtSPInvNo + "'"
Set rsih = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsih.EOF And rsih.BOF Then
MsgBox "Could not find invoice", vbOKOnly, "Invoice not found"
Exit Sub
End If

If Trim(rsih!invaddrcode) = gconstFROMHEADER Then
cmbAddress.Clear
    Do While Not rsDeliveryAddress.EOF
    cmbAddress.AddItem rsDeliveryAddress!adrscode
    rsDeliveryAddress.MoveNext
    Loop
cmbAddress.AddItem gconstFROMHEADER
cmbAddress = gconstFROMHEADER
Else
    cmbAddress.AddItem (Trim(rsih!invaddrcode))
    cmbAddress = Trim(rsih!invaddrcode)
End If
    
qsql = "SELECT DISTINCT orderno,line,desc1 FROM dbo_sidet"
qsql = qsql & " WHERE customer='" + Left(cmbCustomers, 10) + "'"
qsql = qsql & " AND tminvoiceno='" + txtSPInvNo + "'"
qsql = qsql & " AND branch='" + gstrBranchNumber + "'"
qsql = qsql & " ORDER BY desc1"
Set rsInvProdList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        
If rsInvProdList.BOF And rsInvProdList.EOF Then
MsgBox "Couldn't find any lines for this invoice", vbOKOnly, "Missing Data"
Exit Sub
End If

cmbProducts.Clear
Do While Not rsInvProdList.EOF
    LongString = rsInvProdList!Desc1
    strLong = LongString
    cmbProducts.AddItem strLong + "  " + Trim(rsInvProdList!Orderno) + "        " + Trim(Str(rsInvProdList!Line))
    rsInvProdList.MoveNext
Loop

End Sub
