VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form BPInvMain 
   Caption         =   "Enter BP Invoice"
   ClientHeight    =   7410
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11100
   Icon            =   "BPInvMain.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7410
   ScaleWidth      =   11100
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.TextBox txtBPCurncyID 
      Appearance      =   0  'Flat
      Height          =   288
      Left            =   5160
      TabIndex        =   45
      TabStop         =   0   'False
      Top             =   480
      Width           =   492
   End
   Begin VB.TextBox txtPayTerms 
      Height          =   285
      Left            =   4680
      TabIndex        =   44
      Text            =   "Text1"
      Top             =   6840
      Visible         =   0   'False
      Width           =   915
   End
   Begin VB.TextBox txtOrigNetval 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1200
      TabIndex        =   42
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox txtDiscValue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   4440
      TabIndex        =   40
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Width           =   1095
   End
   Begin VB.TextBox txtDiscPerc 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3000
      TabIndex        =   38
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Width           =   615
   End
   Begin VB.TextBox txtTaxID 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3240
      TabIndex        =   37
      TabStop         =   0   'False
      Top             =   6360
      Width           =   1455
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete last item"
      Height          =   375
      Left            =   9000
      TabIndex        =   36
      TabStop         =   0   'False
      Top             =   3240
      Width           =   2055
   End
   Begin VB.TextBox txtTheoNet 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1545
      TabIndex        =   34
      TabStop         =   0   'False
      Top             =   6735
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.TextBox txtGrossvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   9495
      TabIndex        =   6
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Width           =   1575
   End
   Begin VB.TextBox txtTaxvalue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   7800
      TabIndex        =   5
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Width           =   1095
   End
   Begin VB.TextBox txtNetvalue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H0080FFFF&
      Enabled         =   0   'False
      Height          =   285
      Left            =   6120
      TabIndex        =   4
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox txtdealno 
      Height          =   285
      Left            =   10080
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   3840
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton btnListAdv 
      Height          =   280
      Left            =   3960
      Picture         =   "BPInvMain.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   3840
      Width           =   280
   End
   Begin VB.CommandButton btnAuto 
      Caption         =   "&Auto Generate BP"
      Height          =   495
      Left            =   6840
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   6840
      Width           =   2055
   End
   Begin VB.TextBox txtBPGross 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   9540
      TabIndex        =   28
      TabStop         =   0   'False
      Top             =   6360
      Width           =   1455
   End
   Begin VB.TextBox txtBPTax 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   7440
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   6360
      Width           =   1095
   End
   Begin VB.TextBox txtTaxRate 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   5760
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   6360
      Width           =   735
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save Invoice"
      Height          =   495
      Left            =   8940
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   6840
      Width           =   2055
   End
   Begin VB.CommandButton btncancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   10200
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   240
      Width           =   855
   End
   Begin VB.TextBox txtBPNet 
      Alignment       =   1  'Right Justify
      BackColor       =   &H0080FFFF&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   6360
      Width           =   1095
   End
   Begin VB.TextBox txtProdLine 
      Height          =   285
      Left            =   9840
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   3840
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.ComboBox cmbProducts 
      Height          =   315
      Left            =   6000
      Style           =   2  'Dropdown List
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   3840
      Width           =   3735
   End
   Begin VB.TextBox txtAdviceNote 
      Height          =   285
      Left            =   2040
      MaxLength       =   10
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   3840
      Width           =   1815
   End
   Begin MSMask.MaskEdBox txtInvoiceDate 
      Height          =   255
      Left            =   8040
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin VB.TextBox txtSupplrInvoiceNo 
      Height          =   285
      Left            =   1920
      MaxLength       =   10
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   480
      Width           =   1815
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   4575
   End
   Begin MSMask.MaskEdBox txtInvoiceDueDate 
      Height          =   255
      Left            =   8040
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   480
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSFlexGridLib.MSFlexGrid grdBPInvoice 
      Height          =   1815
      Left            =   120
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   1320
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid grdSPInv 
      Height          =   1935
      Left            =   120
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   4200
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   3413
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.Label lblCurncyID 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Currency"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   4320
      TabIndex        =   46
      Top             =   480
      Width           =   735
   End
   Begin VB.Label Label19 
      Caption         =   "Total"
      Height          =   255
      Left            =   5640
      TabIndex        =   43
      Top             =   960
      Width           =   615
   End
   Begin VB.Label Label17 
      Caption         =   "Discount"
      Height          =   255
      Left            =   3720
      TabIndex        =   41
      Top             =   960
      Width           =   735
   End
   Begin VB.Label Label15 
      Caption         =   "Dsc %"
      Height          =   255
      Left            =   2520
      TabIndex        =   39
      Top             =   960
      Width           =   495
   End
   Begin VB.Label Label16 
      Caption         =   "Theoretical Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   35
      Top             =   6720
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label13 
      Caption         =   "Total Gross"
      Height          =   255
      Left            =   8580
      TabIndex        =   30
      Top             =   6360
      Width           =   1695
   End
   Begin VB.Label Label12 
      Caption         =   "Total VAT"
      Height          =   255
      Left            =   6600
      TabIndex        =   29
      Top             =   6360
      Width           =   1695
   End
   Begin VB.Label Label11 
      Caption         =   "Tax Rate"
      Height          =   255
      Left            =   5040
      TabIndex        =   26
      Top             =   6360
      Width           =   735
   End
   Begin VB.Label Label14 
      Caption         =   "Total Goods"
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   6360
      Width           =   1695
   End
   Begin VB.Label Label10 
      Caption         =   "Product Line"
      Height          =   255
      Left            =   4680
      TabIndex        =   19
      Top             =   3840
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Advice Note No."
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   3840
      Width           =   1695
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   11040
      Y1              =   3720
      Y2              =   3720
   End
   Begin VB.Label Label8 
      Caption         =   "Gross"
      Height          =   255
      Left            =   9000
      TabIndex        =   15
      Top             =   960
      Width           =   495
   End
   Begin VB.Label Label7 
      Caption         =   "VAT"
      Height          =   255
      Left            =   7440
      TabIndex        =   14
      Top             =   960
      Width           =   375
   End
   Begin VB.Label Label6 
      Caption         =   "Nett"
      Height          =   255
      Left            =   840
      TabIndex        =   13
      Top             =   960
      Width           =   495
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   11040
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label4 
      Caption         =   "Due Date"
      Height          =   255
      Left            =   6720
      TabIndex        =   12
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Invoice Date"
      Height          =   255
      Left            =   6720
      TabIndex        =   11
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Supplier's Invoice No."
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   480
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "BPInvMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public UpdatingQuery As Boolean

Private Sub btnAuto_Click()
Dim strTempLine As String

'Flush any records already done
TSQL = "DELETE FROM tmp_pidettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

'Trigger each product line
For i = 0 To cmbProducts.ListCount - 1
    
    txtProdLine = Trim(Right(cmbProducts.List(i), 3))
    strTempLine = Trim(Mid(cmbProducts, 61))
' txtdealno = Trim(Left(Trim(strTempLine), 9))
    txtdealno = getstring(cmbProducts.List(i), 63, " ")
    cmbProducts = cmbProducts.List(i)

    'Scan SP Rows and add to tmp_pidet
    If grdSPInv.Rows > 1 Then
        For j = 1 To grdSPInv.Rows - 1
            grdSPInv.Row = j
            rsInvSizeList.MoveFirst
            rsInvSizeList.Move grdSPInv.Row - 1
            ' set detail screen to add mode
            bpDetMode = "A"
            gboolCancelled = False
            Load BPInvDet
            BPInvDet.btnAdd_Click
        Next j
    End If
Next i
PopulateBPInvoiceGrid

End Sub

Private Sub btncancel_Click()

If rsBPInv.EOF And rsBPInv.BOF Then
Else
    qsql = "SELECT DISTINCT advicenote FROM tmp_pidettmp"
    Set rsTemp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
    If rsTemp.BOF And rsTemp.EOF Then
        GoTo DelFail
    Else
        rsTemp.MoveLast
        rsTemp.MoveFirst
        Do While Not rsTemp.EOF
            'Check to see if SP invoice is posted
            qsql = "SELECT advicenote FROM dbo_sidettmp WHERE supplier='" + Left(cmbSupplier, 10) + "' AND " & _
                "advicenote='" + rsTemp!AdviceNote + "'"
            Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsSiDet.BOF And rsSiDet.EOF Then
                'The invoice is posted - cannot delete
            Else
                'The invoices is still in temp, offer to kill it
                If MsgBox("Delete SP invoice for advice note number '" + Trim(rsTemp!AdviceNote) + "'?", vbYesNo, "Delete SP Invoice") = vbYes Then
                    TSQL = "DELETE FROM dbo_siheadtmp WHERE advicenote='" + Trim(rsTemp!AdviceNote) + "'"
                    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                    TSQL = "DELETE FROM dbo_siheadpend WHERE advicenote='" + Trim(rsTemp!AdviceNote) + "'"
                    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                    TSQL = "DELETE FROM dbo_sidettmp WHERE advicenote='" + Trim(rsTemp!AdviceNote) + "'"
                    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                    TSQL = "DELETE FROM dbo_sidetpend WHERE advicenote='" + Trim(rsTemp!AdviceNote) + "'"
                    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                    TSQL = "DELETE FROM dbo_sidetpendhaul WHERE advicenote='" + Trim(rsTemp!AdviceNote) + "'"
                    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
                End If
            End If
            rsTemp.MoveNext
        Loop
    End If
End If
    
DelFail:

If BPCalledFromSP = True Then
    Unload BPInvMain
Else
    If MsgBox("Add another BP Invoice?", vbYesNo, "Continue?") = vbYes Then
        RestartForm
    Else
        Unload BPInvMain
    End If
End If

End Sub

Private Sub btnDelete_Click()
Dim tf As Currency, tg As Currency
If rsBPInv.BOF And rsBPInv.EOF Then
    MsgBox "Nothing to delete", vbOKOnly, "No data"
    Exit Sub
End If

rsBPInv.MoveLast
rsBPInv.Delete
grdBPInvoice.Clear
grdBPInvoice.Rows = 1
PopulateBPInvoiceGrid
RecalcTotals
BPInvMain.Refresh

End Sub

Private Sub btnListAdv_Click()
gboolCancelled = False
BPInvList.Show vbModal
If gboolCancelled = True Then Exit Sub
txtAdviceNote_LostFocus
End Sub



Private Sub btnsave_Click()
On Error GoTo CheckError:

Dim OrderList As String, OldInvoiceDate As Date, frozen As Integer, cDealstr As String
Dim IsLovell As Boolean
Dim wrkInvoiceUnderchargeGBP As Currency    ' undercharge in GBP, positive if undercharge
Dim wrkLineUnderchargeGBP As Currency

frozen = 0

OrderList = ""

If IsNull(cmbSupplier) Or Trim(cmbSupplier) = "" Then
    MsgBox "Please identify the supplier", vbOKOnly, "Required data"
    cmbSupplier.SetFocus
    Exit Sub
End If
    
If IsNull(txtSupplrInvoiceNo) Or Trim(txtSupplrInvoiceNo) = "" Then
    MsgBox "Please enter the supplier's invoice number", vbOKOnly, "Required data"
    txtSupplrInvoiceNo.SetFocus
    Exit Sub
End If
txtSupplrInvoiceNo = UCase(txtSupplrInvoiceNo) ' 30/11/05
    
If IsNull(txtInvoiceDate) Or Trim(txtInvoiceDate) = "" Then
    MsgBox "Please enter the supplier's invoice date", vbOKOnly, "Required data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If
    
If Not IsDate(txtInvoiceDate) Then
    MsgBox "The invoice date is not a valid date", vbOKOnly, "Bad data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If
    
CreateUCPend = False
    
If IsNull(txtInvoiceDueDate) Or Trim(txtInvoiceDueDate) = "" Then
    MsgBox "Please enter the invoice due date", vbOKOnly, "Required data"
    txtInvoiceDueDate.SetFocus
    Exit Sub
End If

If Not IsDate(txtInvoiceDueDate) Then
    MsgBox "The invoice due date is not a valid date", vbOKOnly, "Bad data"
    txtInvoiceDueDate.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtNetValue) Then
    MsgBox "Please enter a figure for Nett Value", vbOKOnly, "Required data"
    txtNetValue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtTaxvalue) Then
    MsgBox "Please enter a figure for VAT Value", vbOKOnly, "Required data"
    txtTaxvalue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtGrossValue) Then
    MsgBox "Please enter a figure for Gross Value", vbOKOnly, "Required data"
    txtGrossValue.SetFocus
    Exit Sub
End If

If CCur(txtNetValue) + CCur(txtTaxvalue) <> CCur(txtGrossValue) Then
    MsgBox "The supplier's net plus tax values do not equal the gross value entered. The transaction cannot be saved like this.", vbOKOnly, "Bad Data"
    Exit Sub
End If

If rsBPInv.BOF And rsBPInv.EOF Then
    MsgBox "Cannot save with no lines", vbOKOnly, "Required data"
    Exit Sub
End If

If txtNetValue - txtBPNet <> 0 Then
    MsgBox "Total goods must equal supplier's invoice nett value", vbOKOnly, "Cannot save"
    Exit Sub
End If

' check VAT code is valid
If Not VATCodeIsValid(txtTaxID, "PM") Then
    MsgBox txtVATCode, , "Invalid VAT Code"
    Exit Sub
End If

' check selected VAT rate matches values on supplier invoice
If Not VATRateIsReasonable(CCur(txtNetValue), CCur(txtTaxvalue), CCur(txtTaxRate)) Then
    MsgBox "Save aborted", , "VAT rate looks wrong"
    Exit Sub
End If

OldInvoiceDate = txtInvoiceDate
SpecialBPNote = "BP Invoice Date:" + Format(OldInvoiceDate, gconstDDMMYYYY)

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

wrkInvoiceUnderchargeGBP = (txtTheoNet - txtBPNet) / gcurXCHGRATE

' Work out what needs doing
If Not bpOverChg = True Then
    Select Case wrkInvoiceUnderchargeGBP 'txtTheoNet - txtBPNet
    Case Is > 10  'Undercharge
        
        'SEJ_UNDERCHARGES
        IsLovell = False
        rsBPInv.MoveFirst
        Do While Not rsBPInv.EOF
            'debug.print getCustomerFromOrder(rsBPInv!OrderNo)
            If Left(getCustomerFromOrder(rsBPInv!Orderno), 6) = "LOVELL" Then
            IsLovell = True
            Exit Do
            End If
            rsBPInv.MoveNext
        Loop
    
        If IsLovell = True Then
            x = MsgBox("Undercharge= " + Format(wrkInvoiceUnderchargeGBP, "#########0.00") + " - Do you wish to raise a dummy BP for this amount?" & Chr(10) & Chr(10) & "ALL LOVELL UNDERCHARGES MUST BE SIGNED OFF BY A MANAGER FIRST!", vbYesNoCancel, "BP Invoice Undercharge")
        Else
            If Trim(txtBPCurncyID) = gconstGBP Then
                x = MsgBox("Undercharge= " + Format(wrkInvoiceUnderchargeGBP, "#########0.00") + "GBP - Do you wish to raise a dummy BP for this amount?", vbYesNoCancel, "BP Invoice Undercharge")
            Else
                x = MsgBox("Undercharge = " & Format(txtTheoNet - txtBPNet, "#,###") & Trim(txtBPCurncyID) & ",  " + Format(wrkInvoiceUnderchargeGBP, "#########0.00") + "GBP - Do you wish to raise a dummy BP for this amount?", vbYesNoCancel, "BP Invoice Undercharge")
            End If
        End If
        
        If x = vbCancel Then Exit Sub
        If x = vbYes Then
            SaveBPInvoice = True
            DeleteSPPend = True
            SpecialBPNote = "Undercharged by " & Format(txtTheoNet - txtBPNet, "#########0.00")
            ProcessDebitNote = False
            CreateUCPend = True
            frozen = 1
        Else
            SaveBPInvoice = True
            DeleteSPPend = True
            SpecialBPNote = "Undercharge OK"
            ProcessDebitNote = False
            CreateUCPend = False
        End If
    Case Is < -10   'Overcharge
        x = MsgBox("This is an overcharge, are you raising a debit note?", vbYesNoCancel, "BP Invoice Overcharge")
        If x = vbCancel Then Exit Sub
        If x = vbYes Then
            SaveBPInvoice = True
            DeleteSPPend = True
            CreateUCPend = False
            ProcessDebitNote = True
            ovcNet = Format(CCur(txtBPNet) - CCur(txtTheoNet), "#########0.00")
            ovcTax = Format(CCur(ovcNet) * (txtTaxRate / 100), "#########0.00")
            ovcGross = Format(CCur(ovcTax) + CCur(ovcNet), "#########0.00")
            frozen = 1
        Else
            If MsgBox("Are you sure, this will decrease deal margin?", vbYesNo, "Confirm Overcharge Acceptance") = vbYes Then
                SaveBPInvoice = True
                DeleteSPPend = True
                SpecialBPNote = "Overcharge OK"
                ProcessDebitNote = False
                bpOverChg = True
                CreateUCPend = False
                ovcNet = Format(CCur(txtBPNet) - CCur(txtTheoNet), "#########0.00")
                ovcTax = Format(CCur(ovcNet) * (txtTaxRate / 100), "#########0.00")
                ovcGross = Format(CCur(ovcTax) + CCur(ovcNet), "#########0.00")
            Else
                Exit Sub
            End If
        End If
    Case Else  'Fine
        SaveBPInvoice = True
        DeleteSPPend = True
        ProcessDebitNote = False
        CreateUCPend = False
    End Select
Else
    SaveBPInvoice = True
    DeleteSPPend = True
    SpecialBPNote = "Overcharge OK"
    ProcessDebitNote = False
    CreateUCPend = False
End If
' Process actions required using flags set above

BPInvTrap = False
BPIntInvno = gstrInternalBPInvoiceno
bpbatchno = ""

' The unique reference for this invoice is Supplier Invoice & first 5 characters of supplier code
' It is built up in txtSupplrInvoiceNo - could be done better !

' SPCDAppended is set off in RestartForm and simply indicates if the supplier code
' has been appended to the real invoice number already this session
If SPCDAppended = False Then
    txtSupplrInvoiceNo.MaxLength = 20
    txtSupplrInvoiceNo = Trim(txtSupplrInvoiceNo) + Left(cmbSupplier, 5)
    SPCDAppended = True
End If

' Now check that SupplrInvoiceNo is unique accross the ledger
' by checking against field cntrlnum in PM_KEY_MSTR
' MakePMVoucherUnique does the check and shortens the built-up invoice
' to 10 characters if necessary

btnsave.Enabled = False
Screen.MousePointer = 11
DoEvents

'SUPP INV NO UNIQUE
tmpSuppInvNo = MakePMVoucherUnique(Trim(txtSupplrInvoiceNo.Text))
If tmpSuppInvNo <> "" Then
txtSupplrInvoiceNo.Text = tmpSuppInvNo
Else
    MsgBox "Sorry, the Supplier's Invoice Number is NOT unique in Dynamics and I am unable to change it automatically!", vbOKOnly, "Voucher Number Integrity"
    Screen.MousePointer = 1
    Exit Sub
End If

' have another check in PM_KEY_MSTR, but probably a good idea

qsql = "SELECT cntrlnum FROM pm_key_mstr WHERE cntrlnum='" & Trim(txtSupplrInvoiceNo) & "'"
Set rsunq = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rsunq.EOF And rsunq.BOF) Then
    MsgBox "The supplier's invoice number is not unique in Dynamics!", vbOKOnly, "Voucher Number Integrity"
    Screen.MousePointer = 1
    Exit Sub
End If

' Previous checks should have isolated a duplicate invoice attempt but we
' now check against our own internal invoice file.
' Do all service invoices etc go in here ?

qsql = "SELECT intinvno FROM dbo_pihead WHERE supplrinvno='" + Trim(txtSupplrInvoiceNo) + "'"
Set rs5 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rs5.BOF And rs5.EOF) Then
    MsgBox "This invoice number has been used. Cannot use again", vbOKOnly, "Duplicate Invoice"
    Screen.MousePointer = 1
    Exit Sub
End If

' The invoice may

If bpScrMode = "A" Then
    'Check that SupplrInvoiceNo is unique in unposted Transactions
    qsql = "SELECT supplrinvno FROM dbo_piheadtmp WHERE supplrinvno='" + Trim(txtSupplrInvoiceNo) + "'"
    Set rsunq = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsunq.EOF And rsunq.BOF) Then
        MsgBox "The supplier's invoice number has been used on an unposted transaction!", vbOKOnly, "Voucher Number Integrity"
        Screen.MousePointer = 1
        Exit Sub
    End If
End If

If SaveBPInvoice = True And BPInvTrap = False Then
    If bpScrMode <> "A" Then
        'The old invoice header must be deleted
        TSQL = "DELETE FROM dbo_piheadtmp WHERE intinvno='" + Trim(gstrInternalBPInvoiceno) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        'And lines for it - don't panic, they get saved below
        TSQL = "DELETE FROM dbo_pidettmp WHERE intinvno='" + Trim(gstrInternalBPInvoiceno) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    End If
        
    ' DynDocNo is normally Deal no/Advice Note and must be unique for this supplier
    
    ' rsBPInv is table ?? holding all lines selected for this BP invoice
    
    rsBPInv.MoveFirst
    ' Create list of all deal numbers referenced by this purchase invoice in cDealstr
    cDealstr = ""
    Do While Not rsBPInv.EOF
        If InStr(1, cDealstr, Trim(rsBPInv!Orderno)) = 0 Then
            If cDealstr = "" Then
                cDealstr = Trim(rsBPInv!Orderno)
            Else
                cDealstr = cDealstr + "," + Trim(rsBPInv!Orderno)
            End If
        End If
        rsBPInv.MoveNext
    Loop
    
    rsBPInv.MoveFirst
    ' make space for the / and advice note in the right of cdealstr
    cDealstr = Left(cDealstr, (19 - Len(Trim(rsBPInv!AdviceNote))))
    ' right justify advice note in cdealstr
    cDealstr = cDealstr + "/" + Trim(rsBPInv!AdviceNote)
   
binv283:
    
    ' Check if DynDocNo or VoucherNo has already been used
    cDealstr = CheckDynDocNo(cDealstr)
    tmpSuppInvNo = MakePMVoucherUnique(Trim(txtSupplrInvoiceNo.Text))
    If tmpSuppInvNo <> "" Then
        txtSupplrInvoiceNo.Text = tmpSuppInvNo
    Else
        MsgBox "Sorry, the Supplier's Invoice Number is NOT unique in Dynamics and I am unable to change it automatically!", vbOKOnly, "Voucher Number Integrity"
        Screen.MousePointer = 1
        Exit Sub
    End If
    
    If CreateUCPend = True Or ProcessDebitNote = True Then
        frozen = 1
    End If
    
    TSQL = "INSERT INTO dbo_piheadtmp (IntInvNo,SupplrInvNo,InvoiceDate," & _
    "InvoiceDueDate,Supplier,Branch,NetValue,TaxValue,GrossValue,BPCurncyID," & _
    "TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,DynDocNo,DynNote,TrxType,Frozen,BPexchRate,BPexchDate,BPexchTime,BPRateType,BPRateID) VALUES (" & _
    "'" + Trim(gstrInternalBPInvoiceno) + "'," & _
    "'" + Trim(txtSupplrInvoiceNo) + "'," & _
    "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
    "'" + Format(txtInvoiceDueDate, gconstDDMMYYYY) + "'," & _
    "'" + Left(cmbSupplier, 10) + "'," & _
    "'" + gstrBranchNumber + "'," & _
    Str(txtNetValue) + "," & _
    Str(txtTaxvalue) + "," & _
    Str(txtGrossValue) + "," & _
    "'" & txtBPCurncyID & "'," & _
    "'" + Trim(txtTaxID) + "'," & _
    Str(txtTaxRate) + "," & _
    "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    "'" + cDealstr + "'," & _
    "'" + SpecialBPNote + "',1," + Str(frozen) + ","
    If txtBPCurncyID <> gconstGBP Then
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
    'MsgBox TSQL
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TSQL = "INSERT INTO dbo_pidettmp SELECT * FROM tmp_pidettmp"
    dbTMP.Execute TSQL, dbSeeChanges
    
    ' 26/11/2010 Delete from sidetpend and siheadpend now instead of waiting for BPInvPost to do it
    ' this will stop a second BP invoice being entered and has been implemented in BPscvInvMain
    
    ' txtadvicenote_lostfocus already_used: label tests if ths advice note is waiting in pidettmp but the next 4 lines would be better
        
    'TMBInvCmd.CommandText = "DELETE FROM sidetpend WHERE TMInvoiceNo='" & Trim(gstrInternalSPInvoiceno) & "'"
    'TMBInvCmd.Execute
    
    'TMBInvCmd.CommandText = "DELETE FROM siheadpend WHERE TMInvoiceNo='" & Trim(gstrInternalSPInvoiceno) & "'"
    'TMBInvCmd.Execute
    
End If
    
If CreateUCPend = True And BPInvTrap = False Then
    rsBPInv.MoveFirst
    Do While Not rsBPInv.EOF
    
        If Trim(txtBPCurncyID) = gconstGBP Then
            wrkLineUnderchargeGBP = CCur(rsBPInv!UcAmt)
        Else
            wrkLineUnderchargeGBP = CCur(rsBPInv!UcAmt) / gcurXCHGRATE
        End If
        
        If wrkLineUnderchargeGBP > 10 Then
        
        
        'Get and increment next undercharge number
        
        Call getSysNos("BPUC")
        Call incrementSysNos("BPUC")
        
        ' create the undercharge record
                
        TSQL = "INSERT INTO dbo_BPUCPend (UcNo,Branch,IntInvNo,Supplier,SupplrInvNo,AdviceNote," & _
        "OrderNo,Line,Rev,coff_no,Coff_Suffix,Seqno,UCDate,UCAmt,BPCurncyID,UCAmtSupplierCurrency,CreatdDt,CreatdBy,ModifDt,ModifBy) VALUES (" & _
        "'UC" + Trim(Str(rsSysNos!numval)) + "'," & _
        "'" + gstrBranchNumber + "'," & _
        "'" + rsBPInv!IntInvNo + "'," & _
        "'" + Left(cmbSupplier, 10) + "'," & _
        "'" + Trim(txtSupplrInvoiceNo) + "'," & _
        "'" + Trim(rsBPInv!AdviceNote) + "'," & _
        "'" + Trim(rsBPInv!Orderno) + "'," & _
        Trim(Str(rsBPInv!Line)) + "," & _
        "'" + Trim(rsBPInv!Rev) + "'," & _
        Str(rsBPInv!coff_no) + "," & _
        Trim(Str(rsBPInv!COFF_Suffix)) + "," & _
        Trim(Str(rsBPInv!seqno)) + "," & _
        "'" + Format(Now(), gconstDDMMYYYY) + "'," & _
        Str(wrkLineUnderchargeGBP) + "," & _
        "'" + txtBPCurncyID + "'," & _
        Str(rsBPInv!UcAmt) + "," & _
        "'" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "')"
        'MsgBox TSQL
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
                
        ' set gintSalesSplit (% to salesperson1)
        Call setSalesSplit(Trim(rsBPInv!Orderno))
        
        
        TSQL = "UPDATE dbo_sop_header SET suppress=0 WHERE orderno='" + Trim(rsBPInv!Orderno) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
        ' Create trnlogbp record for the undercharge
        
        TSQL = "INSERT INTO dbo_trnlogbp (Supplierinvoiceno,SupplierInvoiceDate,SalesSplit,SalesSplit2,Branch,OrderType,IntInvNo,DynDocNo,AdviceNote,OrderNo,Line" & _
        ",Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,CustomerCodeAmended," & _
        "SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
        ",Desc1,Desc2,Desc3,GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID," & _
        "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,HaulOrderCurncyID,HaulEUR,BPPer,HaulPer" & _
        ",Qty,BPTheoLineValGBP,GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR," & _
        "CraneLinevalGBP,CraneLinevalOrderCurncyID,CraneLinevalEUR,BandLinevaGBP," & _
        "BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP,HaulLinevalOrderCurncyID," & _
        "HaulLinevalEUR,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3," & _
        "TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType,DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,BPCurrencyID) VALUES (" & _
        "'" + Trim(txtSupplrInvoiceNo) + "',"
        TSQL = TSQL + "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," + Str(gintSalesSplit) + "," + Str(gintSalesSplit2) + ",'" + gstrBranchNumber + "'," & _
        "'" + rsBPInv!OrderType + "'," & _
        "'UC" + Trim(Str(rsSysNos!numval)) + "'," & _
        "'" + cDealstr + "'," & _
        "'" + rsBPInv!AdviceNote + "'," & _
        "'" + rsBPInv!Orderno + "'," & _
        Str(rsBPInv!Line) + "," & _
        "'" + rsBPInv!Rev + "'," & _
        Str(rsBPInv!coff_no) + "," & _
        Str(rsBPInv!COFF_Suffix) + "," & _
        Str(rsBPInv!seqno) + "," & _
        "2," & _
        "'" + rsBPInv!customer + "','" + rsBPInv!customer + "'," & _
        "'" + rsBPInv!Supplier + "','" + rsBPInv!Supplier + "'," & _
        "'" + rsBPInv!works + "'," & _
        Str(rsBPInv!TMBRickYard) + "," & _
        "'" + IIf(IsNull(rsBPInv!prodcode), "", rsBPInv!prodcode) + "'," & _
        "'" + IIf(IsNull(rsBPInv!sizeshape), "", rsBPInv!sizeshape) + "',"
        TSQL = TSQL + "'" + IIf(IsNull(rsBPInv!analysiscode), "", rsBPInv!analysiscode) + "'," & _
        """" + IIf(IsNull(rsBPInv!Desc1), "", rsBPInv!Desc1) + """" + "," & _
        "'" + IIf(IsNull(rsBPInv!Desc2), "", rsBPInv!Desc2) + "'," & _
        "'" + IIf(IsNull(rsBPInv!Desc3), "", rsBPInv!Desc3) + "'," & _
        Str(wrkLineUnderchargeGBP) + "," + Str(rsBPInv!UcAmt) + ",0," & _
        "0,0,0,0,0,0,0,0,0," & _
        "'l/sum','l/sum',1," & _
        "0," & _
        Str(wrkLineUnderchargeGBP) + "," + Str(rsBPInv!UcAmt) + ",0," & _
        "0,0,0,0,0,0,0,0,0," & _
        "0,'" + rsBPInv!DorE + "'," & _
        "'" + IIf(IsNull(rsBPInv!Plot), "", rsBPInv!Plot) + "'," & _
        "'" + IIf(IsNull(rsBPInv!LiftStage), "", rsBPInv!LiftStage) + "'," & _
        "'" + IIf(IsNull(rsBPInv!BuyersOrder), "", rsBPInv!BuyersOrder) + "'," & _
        "'" + IIf(IsNull(rsBPInv!Salesperson1), "", rsBPInv!Salesperson1) + "'," & _
        "'" + IIf(IsNull(rsBPInv!Salesperson2), "", rsBPInv!Salesperson2) + "'," & _
        "'" + IIf(IsNull(rsBPInv!Salesperson3), "", rsBPInv!Salesperson3) + "'," & _
        "'" + IIf(IsNull(rsBPInv!TMSpecifier), "", rsBPInv!TMSpecifier) + " ',"
        TSQL = TSQL + "0," & _
        "'" + IIf(IsNull(rsBPInv!shipmthd), "", rsBPInv!shipmthd) + "'," & _
        "'" + IIf(IsNull(rsBPInv!OriginCountry), "", rsBPInv!OriginCountry) + "'," & _
        "'" + IIf(IsNull(rsBPInv!VehicleType), "", rsBPInv!VehicleType) + "'," & _
        "'','" + Str(Now()) + "','" + DBUser + "','" + Str(Now()) + "','" + DBUser + "','" + txtBPCurncyID + "')"
        
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
            
        End If
        rsBPInv.MoveNext
    Loop
End If

UCFailed:
Screen.MousePointer = 1
If ProcessDebitNote = True And BPInvTrap = False Then
    bpDebitScreenCalled = True
    BPDBCalled = False
    DebitFromSvc = False
    BPDebitMain.Show vbModal
End If

UpdatingQuery = False
DoEvents

'CLOSE INVOICE QUERY - START
Dim rsUpdateQueries As adodb.Recordset
Dim IsThisTheRightError As String
Dim WhichError As String
IsThisTheRightError = "INV_QUERY"
Set rsUpdateQueries = New adodb.Recordset
Set rsUpdateQueries.ActiveConnection = TMBInvConnection
TSQL = "SELECT * FROM invoice_query_head"
TSQL = TSQL & " WHERE SupInvAdvice = '" & Trim(txtAdviceNote) & "'"
TSQL = TSQL & " AND Inactive = 0"
rsUpdateQueries.Open TSQL, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If Not rsUpdateQueries.EOF And Not rsUpdateQueries.BOF Then
Response = MsgBox("INVOICE QUERY FOUND!" & Chr(10) & Chr(10) & "An invoice query has been found for advice note " & Trim(txtAdviceNote) & ", would you like to update it?", vbQuestion + vbYesNo, "Please note....")
    If Response = vbYes Then
    
        UpdatingQuery = True
        DoEvents
    
        With rsUpdateQueries
            frmQueries.txtOrder = Trim(llun(!Orderno))
            frmQueries.txtLine = Trim(llun(!OrderLine))
            frmQueries.txtRev = Trim(llun(!OrderRev))
            
            'SALESPERSON
            If Trim(llun(!salesperson)) <> "" Then
                frmQueries.cboSalesperson.ListIndex = -1
                For WhichListIndex = 0 To frmQueries.cboSalesperson.ListCount - 1
                    If Right(frmQueries.cboSalesperson.List(WhichListIndex), 3) = Trim(llun(!salesperson)) Then
                    frmQueries.cboSalesperson.ListIndex = WhichListIndex
                    Exit For
                    End If
                Next WhichListIndex
            Else
                frmQueries.cboSalesperson.ListIndex = -1
            End If
            DoEvents
            'WhichError = "SALES"
            'If Trim(llun(!salesperson)) <> "" Then
            'frmQueries.cboSalesperson = Trim(llun(!salesperson))
            'Else
            '    frmQueries.cboSalesperson.ListIndex = -1
            'End If
            
            'ADMINISTRATOR
            If Trim(llun(!Administrator)) <> "" Then
                frmQueries.cboAdmin.ListIndex = -1
                For WhichListIndex = 0 To frmQueries.cboAdmin.ListCount - 1
                    If Right(frmQueries.cboAdmin.List(WhichListIndex), 3) = Trim(llun(!Administrator)) Then
                    frmQueries.cboAdmin.ListIndex = WhichListIndex
                    Exit For
                    End If
                Next WhichListIndex
            Else
                frmQueries.cboAdmin.ListIndex = -1
            End If
            DoEvents
            'WhichError = "ADMIN"
            'If Trim(llun(!Administrator)) <> "" Then
            'frmQueries.cboAdmin = Trim(llun(!Administrator))
            'Else
            '    frmQueries.cboAdmin.ListIndex = -1
            'End If
            
            frmQueries.txtCallOff = Trim(llun(!COFFNo))
            frmQueries.txtSuffix = Trim(llun(!CoffSuffix))
            frmQueries.txtCustomer = Trim(llun(!customer))
            
            'SUPPLIER
            If Trim(llun(!Supplier)) <> "" Then
                frmQueries.cboSupplier.ListIndex = -1
                For WhichListIndex = 0 To frmQueries.cboSupplier.ListCount - 1
                    'debug.print Right(frmQueries.cboSupplier.List(WhichListIndex), 10)
                    If Right(frmQueries.cboSupplier.List(WhichListIndex), 10) = Trim(llun(!Supplier)) Then
                    frmQueries.cboSupplier.ListIndex = WhichListIndex
                    Exit For
                    End If
                Next WhichListIndex
            Else
                frmQueries.cboSupplier.ListIndex = -1
            End If
            DoEvents
            'WhichError = "SUPP"
            'If Trim(llun(!Supplier)) <> "" Then
            'frmQueries.cboSupplier = Trim(llun(!Supplier))
            'Else
            '    frmQueries.cboSupplier.ListIndex = -1
            'End If
            ''frmQueries.txtSupplier = Trim(llun(!Supplier))
            
            frmQueries.txtInvoiceNo = Trim(llun(!SupInvInvoice))
            frmQueries.txtAdvice = Trim(llun(!SupInvAdvice))
            frmQueries.txtInvoiceValue = Format(llun(!SupInvValue), "0.00")
            frmQueries.dtpDelDate.value = Trim(llun(!SupInvDelDate))
            frmQueries.dtpInvDate.value = Trim(llun(!SupInvInvDate))
            If Trim(llun(!SupInvRecDate)) = "" Then
            frmQueries.dtpRecDate.value = Trim(llun(!SupInvInvDate))
            Else
                frmQueries.dtpRecDate.value = Trim(llun(!SupInvRecDate))
            End If
            frmQueries.txtQueryNo = Trim(llun(!QueryNo))
            frmQueries.txtBranch = Trim(llun(!branch))
            DoEvents
        End With 'grd1
        frmQueries.Show vbModal
    End If
End If
'CLOSE INVOICE QUERY - END

UpdatingQuery = False
DoEvents

If BPCalledFromSP = True Then
    Unload BPInvMain
Else
    If MsgBox("Add another BP Invoice?", vbYesNo, "Continue?") = vbYes Then
        RestartForm
    Else
        Unload BPInvMain
    End If
End If

IsThisTheRightError = ""
WhichError = ""

Exit Sub

CheckError:

If Err = 383 And IsThisTheRightError = "INV_QUERY" Then
Err.Clear
    If WhichError = "SALES" Then
    frmQueries.cboSalesperson.AddItem Trim(llun(rsUpdateQueries!salesperson))
    frmQueries.cboSalesperson = Trim(llun(rsUpdateQueries!salesperson))
    Else
        If WhichError = "ADMIN" Then
        frmQueries.cboAdmin.AddItem Trim(llun(rsUpdateQueries!Administrator))
        frmQueries.cboAdmin = Trim(llun(rsUpdateQueries!Administrator))
        Else
            If WhichError = "SUPP" Then
            frmQueries.cboSupplier.AddItem Trim(llun(rsUpdateQueries!Supplier))
            frmQueries.cboSupplier = Trim(llun(rsUpdateQueries!Supplier))
            Else
                MsgBox Err & " - " & Err.Description
            End If
        End If
    End If
WhichError = ""
Resume Next
Else
    MsgBox Err & " - " & Err.Description
End If

End Sub

Private Sub cmbProducts_Click()
Dim strTempLine As String
Dim ilocal As Integer

'   If Trim(cmbProducts) = "" Then Exit Sub
    If Not IsDate(txtInvoiceDate) Then
        MsgBox "You must enter invoice date first, so that correct prices can be calculated", vbOKOnly, "Required Data"
        txtInvoiceDate.SetFocus
        Exit Sub
    End If
    
ilocal = 0
loop1:
    ilocal = ilocal + 1
    
    ' look for a space starting from the RIGHT
    
    If Left(Right(cmbProducts, ilocal), 1) = " " Then
        ' space found so store product line from current posn to end of the string
        txtProdLine = Trim(Right(cmbProducts, ilocal))
    Else
        GoTo loop1
    End If
    
    ' store line number from posn 60 onwards in local string
    ' waste of time ?
    strTempLine = Mid(cmbProducts, 61)

    ' store deal number from psition 63 to next space
    txtdealno = getstring(cmbProducts, 63, " ")
       
    populateSPgrid
End Sub
    
Private Sub cmbProducts_KeyPress(KeyAscii As Integer)
    Call test_key(KeyAscii)
    If Not cr_or_tab Then Exit Sub
    If cmbSupplier.Enabled = True Then
        cmbSupplier.SetFocus
    Else
        txtSupplrInvoiceNo.SetFocus
    End If
End Sub

Private Sub cmbSupplier_Click()
' dont reinstate next line under any circumstances as it will blow up big time
' when called from autogenerate
'txtSupplrInvoiceNo.SetFocus

If Trim(cmbSupplier = "") Then Exit Sub

' 28/11/2008 VAT code cannot be set until Delivery date is known so just get the supplier
' record. VAT code is set in txtAdviceNote


Call getSupplier(Left(cmbSupplier, 10))
If Not OK Then
    MsgBox Left(cmbSupplier, 10), , "Cant find supplier"
End If
txtPayTerms = Trim(rsSupplier!PYMTRMID)


'If Not BPCalledFromSP Then
      txtBPCurncyID = Trim(rsSupplier!CurncyID)
      If Trim(rsSupplier!CurncyID) = gconstGBP Then
      
        txtBPCurncyID.Enabled = False
        txtBPCurncyID.Locked = True
      Else
        MsgBox txtBPCurncyID, , "Please make sure that the currency box is correct"
        txtBPCurncyID.Enabled = True
        txtBPCurncyID.Locked = False
        'txtSupplrInvoiceNo.SetFocus
      End If
'End If

End Sub

Private Sub cmbSupplier_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtSupplrInvoiceNo.SetFocus
End Sub

Private Sub cmbSupplier_LostFocus()
'If Trim(cmbSupplier = "") Then Exit Sub
'
'' 28/11/2008 VAT code cannot be set until Delivery date is known so just get the supplier
'' record. VAT code is set in txtAdviceNote
'
'
'Call getSupplier(Left(cmbSupplier, 10))
'If Not OK Then
'    MsgBox Left(cmbSupplier, 10), , "Cant find supplier"
'End If
'txtPayTerms = Trim(rsSupplier!PYMTRMID)




End Sub

Private Sub Form_Load()
If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        rsAllSuppliers.MoveNext
    Loop
End If

Call getSysNos("REVDAYS")
gintRevDays = rsSysNos!numval

bpOverChg = False
bp_drawn = False
RestartForm

qsql = "SELECT * FROM tmp_pidettmp"
Set rsBPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)

If BPCalledFromSP = True Then
    cmbSupplier.Enabled = False
    txtSupplrInvoiceNo = SPInvMain.txtAdviceNote
    txtInvoiceDate = SPInvMain.txtSPTriggerDate
End If

bp_drawn = True
End Sub


Private Sub Form_Unload(Cancel As Integer)
Set rsBPInv = Nothing
Set rsspd = Nothing
Set rs1 = Nothing
Set rsdd4 = Nothing

Set rstmp1 = Nothing
Set rsInvProdList = Nothing
Set rsPiHeadTmp = Nothing
Set rsInvSizeList = Nothing
Set rsTmp = Nothing
Set rsAltRevs = Nothing
End Sub

Private Sub grdBPInvoice_DblClick()
grdBPInvoice.Col = 0
rsBPInv.MoveFirst
rsBPInv.Move grdBPInvoice.Row - 1


' set detail screen to edit mode
bpDetMode = "E"
BPInvDet.Show vbModal

PopulateBPInvoiceGrid
End Sub

Private Sub grdSPInv_DblClick()

If Trim(cmbSupplier) = "" Then
    MsgBox "Supplier must be identified first", vbOKOnly, "Required Data"
    cmbSupplier.SetFocus
    Exit Sub
End If

If Trim(txtSupplrInvoiceNo) = "" Then
    MsgBox "Invoice number must be entered first", vbOKOnly, "Required Data"
    txtSupplrInvoiceNo.SetFocus
    Exit Sub
End If

'Position record pointer to selected row
rsInvSizeList.MoveFirst
rsInvSizeList.Move grdSPInv.Row - 1

' set detail screen to add mode
bpDetMode = "A"
gboolCancelled = False
BPInvDet.Show vbModal
If gboolCancelled = False Then
    PopulateBPInvoiceGrid
    cmbSupplier.Enabled = False
    txtSupplrInvoiceNo.Enabled = False
End If
End Sub

Private Sub Text2_Change()

End Sub

Private Sub txtAdviceNote_GotFocus()
txtAdviceNote.Tag = txtAdviceNote
End Sub

Private Sub txtAdviceNote_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
cmbProducts.SetFocus

End Sub

Private Sub txtAdviceNote_LostFocus()

' called by autogen when called from SPInvMain
txtTaxID = amendBPVATCode(rsSupplier!taxschid, txtInvoiceDate)
txtTaxRate = getVatRate(txtTaxID)

'added by GJT 22/7/00 to pad cmbProducts to 60 char using Fixed l str's
Dim LongString As String * 60
Dim strLong As String * 60

txtAdviceNote = UCase(txtAdviceNote)
If Trim(txtAdviceNote) = "" Then
    cmbProducts.Clear
    clearSPGrid
    Exit Sub
End If

If txtAdviceNote <> txtAdviceNote.Tag Then
    cmbProducts.Clear
    clearSPGrid
    ' Check that sidetpend records exist for given supplier/
    ' advice note combo.
    qsql = "SELECT orderno FROM dbo_sidetpend WHERE " & _
        "dbo_sidetpend.supplier='" + Left(cmbSupplier, 10) + "' AND " & _
        "dbo_sidetpend.advicenote='" + Trim(txtAdviceNote) + "' AND " & _
        "dbo_sidetpend.branch='" + gstrBranchNumber + "'"
    Set rstmp1 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rstmp1.BOF And rstmp1.EOF Then
        MsgBox "No SP Invoice lines are pending BP invoice for this supplier and advice note number.", vbOKOnly, "Cannot find SP Invoice"
        Exit Sub
   End If
already_used:
    'Check that no unposted BP invoice lines exist for this supplier/advicenote combo
    qsql = "SELECT advicenote FROM dbo_pidettmp WHERE supplier='" + Left(cmbSupplier, 10) + "' AND " & _
        "advicenote='" + Trim(txtAdviceNote) + "' AND branch='" + gstrBranchNumber + "'"
    Set rsDupBP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsDupBP.BOF And rsDupBP.EOF) Then
        MsgBox "There is an unposted BP invoice for this advice note, cannot create another", vbOKOnly, "Advice note already used"
        Exit Sub
    End If
    
    ' Populate product list
   qsql = "SELECT DISTINCT orderno,line,desc1 FROM dbo_sidetpend WHERE " & _
        "supplier='" + Left(cmbSupplier, 10) + "' AND " & _
        "advicenote='" + txtAdviceNote + "' AND branch='" + gstrBranchNumber + "'" & _
        " ORDER BY desc1"
    Set rsInvProdList = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            
            
    cmbProducts.Clear
    rsInvProdList.MoveLast
    rsInvProdList.MoveFirst
    
      
    Do While Not rsInvProdList.EOF
    ' for sql/server 7 pad !desc1 to 60 chars
      'set long string = strLong
      LongString = rsInvProdList!Desc1
      strLong = LongString
'        cmbProducts.AddItem rsInvProdList!desc1 + "  " + Trim(rsInvProdList!orderno) + "        " + Trim(Str(rsInvProdList!Line))
        cmbProducts.AddItem strLong + "  " + Trim(rsInvProdList!Orderno) + "        " + Trim(Str(rsInvProdList!Line))
        rsInvProdList.MoveNext
    Loop
    
    Call getOrderHeader(rstmp1!Orderno)
    
    '***********************************************************************
    ' Currently override rate type setting on supplier record with AVERAGE
    ' which is the only rate that we are using
    
    gstrExRateType = gconstAVERAGE
        
    '***********************************************************************
    
    If Trim(txtBPCurncyID) <> gconstGBP Then
        ' BP invoice in a foreign currency
        
        ' if BP and SP are in same currency then assume floating currency and use current rate
        ' if BP and SP are different then we have bought ahead so use conversion rate from order
        
        If Trim(rsSopHeadeR!BPCurncyID) = Trim(rsSopHeadeR!spCurncyID) Then
            ' find the exchange rate that applied on invoice date
            Call getExchRate(txtBPCurncyID, gstrExRateType, CDate(txtInvoiceDate))
            If Not OK Then
                MsgBox "Cant find " & Trim(gstrExRateType) & " exchange rate for " & txtInvoiceDate, , "Cant save BP Invoice in " & txtBPCurncyID
                Exit Sub
            End If
            gcurXCHGRATE = rsExchRate!xchgrate
            gdtmEXCHDATE = rsExchRate!exchdate
            gdtmTIME1 = rsExchRate!TIME1
            gstrEXGTBLID = rsExchRate!exgtblid
        Else
            ' use exchange rate from the order header
            
            gcurXCHGRATE = rsSopHeadeR!BPCurncyRate
            gdtmEXCHDATE = gconst1900
            gdtmTIME1 = gconst1900
            Select Case Trim(gstrExRateType)
            Case gconstBUY
                gstrEXGTBLID = Trim(txtBPCurncyID) & "-BUY"
            Case gconstSELL
                gstrEXGTBLID = Trim(txtBPCurncyID) & "-SELL"
            Case gconstAVERAGE
                gstrEXGTBLID = Trim(txtBPCurncyID) & "-AVG"
            End Select
        End If
    Else
        gcurXCHGRATE = 1 ' for GBP
    End If
End If
    
End Sub



Private Sub txtBPCurncyID_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtBPCurncyID = UCase(txtBPCurncyID)
Call getCurrency(txtBPCurncyID)
If Not OK Then
  MsgBox txtBPCurncyID, , "We cant process currency"
  Exit Sub
End If
txtInvoiceDate.SetFocus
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

txtNetValue.SetFocus

End Sub

Private Sub txtDiscValue_LostFocus()
If Not IsNumeric(txtDiscValue) Then
    txtDiscValue = 0
End If

txtNetValue = CCur(txtOrigNetval) - txtDiscValue

End Sub

Private Sub txtGrossValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtAdviceNote.SetFocus

End Sub

Private Sub txtGrossvalue_LostFocus()
If Val(txtGrossValue) = 0 Then
    txtGrossValue = 0
End If

If Not IsNumeric(txtNetValue) Then
    MsgBox "Please enter a figure for Nett Value", vbOKOnly, "Required data"
    txtNetValue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtTaxvalue) Then
    MsgBox "Please enter a figure for VAT Value", vbOKOnly, "Required data"
    txtTaxvalue.SetFocus
    Exit Sub
End If

If Not IsNumeric(txtGrossValue) Then
    MsgBox "Please enter a figure for Gross Value", vbOKOnly, "Required data"
    txtGrossValue.SetFocus
    Exit Sub
End If

If CCur(txtNetValue) + CCur(txtTaxvalue) <> CCur(txtGrossValue) Then
    MsgBox "The supplier's net plus tax values do not equal the gross value entered. The transaction cannot be saved like this.", vbOKOnly, "Bad Data"
    Exit Sub
End If

End Sub

Private Sub txtInvoiceDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtInvoiceDueDate.SetFocus

End Sub

Private Sub txtInvoiceDate_LostFocus()

' if the invoice due date is empty then set it
If Not IsDate(txtInvoiceDueDate) And IsDate(txtInvoiceDate) Then
txtInvoiceDueDate = Format(InvoiceDueDate(txtPayTerms, txtInvoiceDate), gconstDDMMYYYY)
End If

If DateDiff("d", Now, txtInvoiceDate) > 0 Then
MsgBox "INVOICE DATE ERRROR!" & Chr(10) & Chr(10) & "The invoice date cannot be later than today. Please check and try again.", vbExclamation, "Please note...."
txtInvoiceDate.SetFocus
Exit Sub
End If

' VAT Code in supplier record may have to be changed depending on delivery date
If IsDate(txtInvoiceDate) Then
txtTaxID = amendBPVATCode(rsSupplier!taxschid, CDate(txtInvoiceDate))
txtTaxRate = getVatRate(txtTaxID)

End If

End Sub

Private Sub txtInvoiceDueDate_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtOrigNetval.SetFocus

End Sub

Private Sub txtInvoiceDueDate_LostFocus()

'MJB changed the following date error handlers to provide more information and not allow progression
'12/01/2000 - version 1.1.7
If Not IsDate(txtInvoiceDueDate) Then
    MsgBox "The invoice due date is not a valid date", vbOKOnly, "Bad data"
    txtInvoiceDueDate.SetFocus
    Exit Sub
End If
If Not IsDate(txtInvoiceDate) Then
    MsgBox "The invoice date is not a valid date", vbOKOnly, "Bad data"
    txtInvoiceDate.SetFocus
    Exit Sub
End If
If CDate(txtInvoiceDueDate) < CDate(txtInvoiceDate) Then
    MsgBox "Due Date must be after Invoice Date", vbOKOnly, "Bad date"
    txtInvoiceDueDate.SetFocus
    Exit Sub
End If
End Sub

Private Sub txtNetValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtTaxvalue.SetFocus

End Sub

Private Sub txtNetValue_LostFocus()
If Val(txtNetValue) = 0 Then
    txtNetValue = 0
End If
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

Private Sub txtSupplrInvoiceNo_GotFocus()
'j = 1 ' balls
End Sub

Private Sub txtSupplrInvoiceNo_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

txtSupplrInvoiceNo = UCase(txtSupplrInvoiceNo) ' 30/11/05
txtInvoiceDate.SetFocus

End Sub

Private Sub txtSupplrInvoiceNo_LostFocus()

Dim WorkSuppInvNo As String

txtSupplrInvoiceNo = UCase(txtSupplrInvoiceNo)

'SUPP INV NO UNIQUE
WorkSuppInvNo = Trim(txtSupplrInvoiceNo) & Left(Me.cmbSupplier, 10)
WorkSuppInvNo = Left(WorkSuppInvNo, 10)

If Trim(cmbSupplier) = "" Then
    txtSupplrInvoiceNo = ""
    MsgBox "Please identify the supplier before entering invoice number", vbOKOnly, "Required Data"
    cmbSupplier.SetFocus
    Exit Sub
End If

qsql = "SELECT intinvno FROM dbo_pihead WHERE supplrinvno='" + WorkSuppInvNo + "'"
'qsql = "SELECT intinvno FROM dbo_pihead WHERE supplrinvno='" + Trim(txtSupplrInvoiceNo) + "'"
Set rs5 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not (rs5.BOF And rs5.EOF) Then
    MsgBox "This invoice number has been used. Cannot use again", vbOKOnly, "Duplicate Invoice"
    Exit Sub
End If

' 26/11/2010 After the major alterations next code was firing when BPinvMain called BPDebitMain so test for
' bpDebitScreenCalled introduced. bpDebitScreenCalled was already being set
' Before this bodge the test was finding the BP invoice just written to piheadtmp by BPInvMain

If bpDebitScreenCalled Then
Else
    If UpdatingQuery = True Then
    Else
        qsql = "SELECT intinvno FROM dbo_piheadtmp WHERE supplrinvno='" + WorkSuppInvNo + "'"
        'qsql = "SELECT intinvno FROM dbo_piheadtmp WHERE supplrinvno='" + Trim(txtSupplrInvoiceNo) + "'"
        Set rs5 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If Not (rs5.BOF And rs5.EOF) Then
            MsgBox "This invoice number has been used. Cannot use again", vbOKOnly, "Duplicate Invoice"
            Exit Sub
        End If
    End If
End If

txtSupplrInvoiceNo.Tag = txtSupplrInvoiceNo

End Sub

Private Sub txtTaxValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtGrossValue.SetFocus

End Sub

Private Sub txtTaxValue_LostFocus()
If Val(txtTaxvalue) = 0 Then
    txtTaxvalue = 0
End If
End Sub
Sub clearSPGrid()

If grdSPInv.Rows > 0 Then
    grdSPInv.FixedRows = 0
End If
grdSPInv.Rows = 0
grdSPInv.Cols = 0

End Sub

Sub populateSPgrid()
Dim RevSource As String, LineSource As String
clearSPGrid

qsql = "SELECT * FROM dbo_sidetpend WHERE " & _
        "supplier='" + Left(cmbSupplier, 10) + "' AND " & _
        "advicenote='" + txtAdviceNote + "' AND " & _
        "branch='" + gstrBranchNumber + "' AND " & _
        "orderno='" + txtdealno + "' AND " & _
        "line=" + Trim(Str(txtProdLine)) + " AND " & _
        "desc1=" + """" + Trim(Left(cmbProducts, 60)) + """" + " " & _
        " ORDER BY seqno"
Set rsInvSizeList = dbCM.OpenRecordset(qsql, dbOpenSnapshot) 'dbSQLPassThrough

If rsInvSizeList.BOF And rsInvSizeList.EOF Then Exit Sub
rsInvSizeList.MoveLast
If rsInvSizeList.RecordCount > 0 Then
    grdSPInv.AllowUserResizing = flexResizeColumns
    grdSPInv.Rows = 2
    grdSPInv.FixedRows = 1
    grdSPInv.Rows = 1
    grdSPInv.Cols = 9
    grdSPInv.ColWidth(0) = 800
    grdSPInv.ColWidth(1) = 800
    grdSPInv.ColWidth(2) = 1000
    grdSPInv.ColWidth(3) = 1800
    grdSPInv.ColWidth(4) = 1600
    grdSPInv.ColWidth(5) = 1100
    grdSPInv.ColWidth(6) = 1100
    grdSPInv.ColWidth(7) = 1199
    grdSPInv.ColWidth(8) = 500
    
    grdSPInv.Row = 0
    grdSPInv.Col = 0
    grdSPInv.Text = "Order No"
    grdSPInv.Col = 1
    grdSPInv.Text = "Call Off"
    grdSPInv.Col = 2
    grdSPInv.Text = "Qty"
    grdSPInv.Col = 3
    grdSPInv.CellAlignment = 0
    grdSPInv.Text = "BP (" & getCurrencySymbol(txtBPCurncyID) & ") Price Undisc"
    grdSPInv.Col = 4
    grdSPInv.CellAlignment = 0
    grdSPInv.Text = "BP (" & getCurrencySymbol(txtBPCurncyID) & ") Price Disc"
    grdSPInv.Col = 5
    grdSPInv.Text = "Per"
    grdSPInv.Col = 6
    grdSPInv.Text = "Works"
    grdSPInv.Col = 7
    grdSPInv.Text = "Plot"
    grdSPInv.Col = 8
    grdSPInv.Text = "Rev"

    grdRow = 0
    rsInvSizeList.MoveFirst
    
    ' store internal SPInvNo for BPInvDet to put into pidet
    gstrInternalSPInvoiceno = rsInvSizeList!TMInvoiceNo
    
    Do While Not rsInvSizeList.EOF
        'Locate current revision, add record to tmp_sop_revisions
        RevSource = ""
        'First check to see if sop_lines record is current
        qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(rsInvSizeList!Orderno) + "' AND " & _
                "line=" + Str(rsInvSizeList!Line) + " AND comment_no=0"
        Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsTmp.BOF And rsTmp.EOF Then
            'Oh dear
            MsgBox "Cannot find order line for selected call off"
            Exit Do
        End If
        
        If CDate(Format(txtInvoiceDate, gconstDDMMYYYY)) >= CDate(Format(rsTmp!date_effective, gconstDDMMYYYY)) Then
            'The sop_line is current
            RevSource = "L"
        Else
            'The sop_line is future, need to review revisions
            qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(rsInvSizeList!Orderno) + "' AND " & _
                "line=" + Str(rsInvSizeList!Line) + " AND comment_no=0 AND Inactive = 0 ORDER BY date_effective"
            Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            RevSource = "R"
            If rsTmp.BOF And rsTmp.EOF Then
                'There is no revision record, so use the sop_lines record
                qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(rsInvSizeList!Orderno) + "' AND " & _
                    "line=" + Str(rsInvSizeList!Line) + " AND comment_no=0"
                Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
                RevSource = "L"
                If rsTmp.BOF And rsTmp.EOF Then
                    'Oh dear
                    MsgBox "Cannot find order line for selected call off"
                    Exit Do
                End If
            End If
            rsTmp.MoveLast
            rsTmp.MoveFirst
            If rsTmp.RecordCount > 1 Then
                rsTmp.MoveNext
                Do While Not rsTmp.EOF
                    If CDate(Format(rsTmp!date_effective, gconstDDMMYYYY)) > CDate(Format(txtInvoiceDate, gconstDDMMYYYY)) Then
                        'Last was the current record
                        rsTmp.MovePrevious
                        RevSource = "R"
                        Exit Do
                    End If
                    rsTmp.MoveNext
                    If rsTmp.EOF Then
                        'Last was current record
                        rsTmp.MovePrevious
                        RevSource = "R"
                        Exit Do
                    End If
                Loop
            End If
        End If
    
                
        'If rsTmp record is original entry, show the 01/01/1990 revision
        If Str(CDate(Format(rsTmp!date_effective, gconstDDMMYYYY))) = "01/01/1990" Then
            'Future record in rsTmp
            qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(rsInvSizeList!Orderno) + "' AND " & _
                "comment_no=0 AND line=" + Str(rsInvSizeList!Line) + " AND (date_effective>=#" & _
                Format(CDate(txtInvoiceDate) - gintRevDays, "mm/dd/yyyy") + "# OR " & _
                "date_effective=#01/01/1990#) AND Inactive = 0 ORDER BY date_effective,rev DESC"
        Else
        ' old test next
        qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(rsInvSizeList!Orderno) + "'"
        qsql = qsql & " AND comment_no=0 AND Inactive = 0"
        qsql = qsql & " AND line=" + Str(rsInvSizeList!Line)
 '       QSQL = QSQL & " AND date_effective>=#" & Format(CDate(txtInvoiceDate) - rsDD87!numval, "mm/dd/yyyy") + "#"
 '       QSQL = QSQL & " OR date_effective=#01/01/1990#)"
        qsql = qsql & " ORDER BY date_effective,rev DESC"
        
        End If
        
        Set rsAltRevs = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsAltRevs.BOF And rsAltRevs.EOF Then
            'No alternatives found, so use current in rstmp
            'Write current rstmp record into tmp_sop_revisions for easy retrieval
            LineSource = "T"
            TSQL = "INSERT INTO tmp_sop_revisions (rev,prodcode,orderno,line" & _
                ",description1,description2,description3,d_or_e,spgbp,spordercurncyid,speur," & _
                "spper,spdisc,sizeshape,analysiscode,goodsgbp,goodsdisc1,goodsdisc2,goodsdisc3," & _
                "cranegbp,cranedisc1,cranedisc2,cranedisc3,bandgbp,banddisc1,banddisc2,banddisc3," & _
                "haulgbp,hauldisc1,hauldisc2,hauldisc3,bpper,haulper,goodseur,craneeur,bandeur,hauleur) VALUES (" & _
                "'" + Trim(rsTmp!Rev) + "'," & _
                "'" + IIf(IsNull(rsTmp!prodcode), "", Trim(rsTmp!prodcode)) + "'," & _
                "'" + Trim(rsTmp!Orderno) + "'," & _
                 Str(rsTmp!Line) + "," & _
                """" + Trim(rsTmp!description1) + """" + "," & _
                "'" + IIf(IsNull(rsTmp!description2), "", Trim(rsTmp!description2)) + "'," & _
                "'" + IIf(IsNull(rsTmp!description3), "", Trim(rsTmp!description3)) + "'," & _
                "'" + rsTmp!D_OR_E + "'," & _
                IIf(IsNull(rsTmp!SPGBP), "0", Format(rsTmp!SPGBP, "########0.00")) + "," & _
                IIf(IsNull(rsTmp!SPordercurncyID), "0", Format(rsTmp!SPordercurncyID, "########0.00")) + "," & _
                IIf(IsNull(rsTmp!SPEUR), "0", Format(rsTmp!SPEUR, "########0.00")) + "," & _
                "'" + IIf(IsNull(rsTmp!SPPer), "", rsTmp!SPPer) + "'," & _
                Str(rsTmp!SPdisc) + ","

                TSQL = TSQL + "'" + IIf(IsNull(rsTmp!sizeshape), "", rsTmp!sizeshape) + "'," & _
                "'" + IIf(IsNull(rsTmp!analysiscode), "", rsTmp!analysiscode) + "'," & _
                Str(rsTmp!GoodsGBP) + "," + Str(rsTmp!goodsdisc1) + "," + Str(rsTmp!goodsdisc2) + "," + Str(rsTmp!goodsdisc3) + "," & _
                Str(rsTmp!CraneGBP) + "," + Str(rsTmp!cranedisc1) + "," + Str(rsTmp!cranedisc2) + "," + Str(rsTmp!cranedisc3) + "," & _
                Str(rsTmp!BandGBP) + "," + Str(rsTmp!banddisc1) + "," + Str(rsTmp!banddisc2) + "," + Str(rsTmp!banddisc3) + "," & _
                Str(rsTmp!HaulGBP) + "," + Str(rsTmp!hauldisc1) + "," + Str(rsTmp!hauldisc2) + "," + Str(rsTmp!hauldisc3) + "," & _
                "'" + rsTmp!BPper + "','" + rsTmp!HaulPer + "','" + Str(rsTmp!GoodsEUR) + "','" + Str(rsTmp!CraneEUR) + "','" + Str(rsTmp!BandEUR) + "','" + Str(rsTmp!HaulEUR) + "')"
            dbTMP.Execute TSQL, dbSeeChanges
        Else
            rsAltRevs.MoveLast
            rsAltRevs.MoveFirst
        '    MsgBox rsAltRevs.RecordCount, , "Revisions foundxx"
            RevType = "L"
            qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(rsInvSizeList!Orderno) + "' AND " & _
                "line=" + Str(rsInvSizeList!Line) + " AND comment_no=0"
            Set rsTmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        
            If rsTmp.BOF And rsTmp.EOF Then
                'Oh dear
                MsgBox "Cannot find order line for selected call off"
                Exit Do
            End If
            BPRevMode = "G"
            RevisionBPChoose.Show vbModal
            If RevType = "L" Then
                'Write rstmp record into tmp_sop_revisions
                LineSource = "T"
                TSQL = "INSERT INTO tmp_sop_revisions (rev,prodcode,orderno,line" & _
                ",description1,description2,description3,d_or_e,spgbp,spordercurncyid,speur," & _
                "spper,spdisc,sizeshape,analysiscode,goodsgbp,goodsdisc1,goodsdisc2,goodsdisc3," & _
                "cranegbp,cranedisc1,cranedisc2,cranedisc3,bandgbp,banddisc1,banddisc2,banddisc3," & _
                "haulgbp,hauldisc1,hauldisc2,hauldisc3,bpper,haulper,goodseur,craneeur,bandeur,hauleur) VALUES (" & _
                "'" + Trim(rsTmp!Rev) + "'," & _
                "'" + IIf(IsNull(rsTmp!prodcode), "", Trim(rsTmp!prodcode)) + "'," & _
                "'" + Trim(rsTmp!Orderno) + "'," & _
                 Str(rsTmp!Line) + "," & _
                """" + Trim(rsTmp!description1) + """" + "," & _
                "'" + IIf(IsNull(rsTmp!description2), "", Trim(rsTmp!description2)) + "'," & _
                "'" + IIf(IsNull(rsTmp!description3), "", Trim(rsTmp!description3)) + "'," & _
                "'" + rsTmp!D_OR_E + "'," & _
                IIf(IsNull(rsTmp!SPGBP), "0", Format(rsTmp!SPGBP, "########0.00")) + "," & _
                IIf(IsNull(rsTmp!SPordercurncyID), "0", Format(rsTmp!SPordercurncyID, "########0.00")) + "," & _
                IIf(IsNull(rsTmp!SPEUR), "0", Format(rsTmp!SPEUR, "########0.00")) + "," & _
                "'" + IIf(IsNull(rsTmp!SPPer), "", rsTmp!SPPer) + "'," & _
                Str(rsTmp!SPdisc) + ","

                TSQL = TSQL + "'" + IIf(IsNull(rsTmp!sizeshape), "", rsTmp!sizeshape) + "'," & _
                "'" + IIf(IsNull(rsTmp!analysiscode), "", rsTmp!analysiscode) + "'," & _
                Str(rsTmp!GoodsGBP) + "," + Str(rsTmp!goodsdisc1) + "," + Str(rsTmp!goodsdisc2) + "," + Str(rsTmp!goodsdisc3) + "," & _
                Str(rsTmp!CraneGBP) + "," + Str(rsTmp!cranedisc1) + "," + Str(rsTmp!cranedisc2) + "," + Str(rsTmp!cranedisc3) + "," & _
                Str(rsTmp!BandGBP) + "," + Str(rsTmp!banddisc1) + "," + Str(rsTmp!banddisc2) + "," + Str(rsTmp!banddisc3) + "," & _
                Str(rsTmp!HaulGBP) + "," + Str(rsTmp!hauldisc1) + "," + Str(rsTmp!hauldisc2) + "," + Str(rsTmp!hauldisc3) + "," & _
                "'" + rsTmp!BPper + "','" + rsTmp!HaulPer + "','" + Str(rsTmp!GoodsEUR) + "','" + Str(rsTmp!CraneEUR) + "','" + Str(rsTmp!BandEUR) + "','" + Str(rsTmp!HaulEUR) + "')"
                dbTMP.Execute TSQL, dbSeeChanges
            Else
                'Write selected rsAltRevs record to tmp_sop_revisions
                LineSource = "R"
                TSQL = "INSERT INTO tmp_sop_revisions (rev,prodcode,orderno,line" & _
                ",description1,description2,description3,d_or_e,spgbp,spordercurncyid,speur," & _
                "spper,spdisc,sizeshape,analysiscode,goodsgbp,goodsdisc1,goodsdisc2,goodsdisc3," & _
                "cranegbp,cranedisc1,cranedisc2,cranedisc3,bandgbp,banddisc1,banddisc2,banddisc3," & _
                "haulgbp,hauldisc1,hauldisc2,hauldisc3,bpper,haulper,goodseur,craneeur,bandeur,hauleur) VALUES (" & _
                "'" + Trim(rsAltRevs!Rev) + "'," & _
                "'" + IIf(IsNull(rsAltRevs!prodcode), "", Trim(rsAltRevs!prodcode)) + "'," & _
                "'" + Trim(rsAltRevs!Orderno) + "'," & _
                 Str(rsAltRevs!Line) + "," & _
                """" + Trim(rsAltRevs!description1) + """" + "," & _
                "'" + IIf(IsNull(rsAltRevs!description2), "", Trim(rsAltRevs!description2)) + "'," & _
                "'" + IIf(IsNull(rsAltRevs!description3), "", Trim(rsAltRevs!description3)) + "'," & _
                "'" + rsAltRevs!D_OR_E + "'," & _
                IIf(IsNull(rsAltRevs!SPGBP), "0", Format(rsAltRevs!SPGBP, "########0.00")) + "," & _
                IIf(IsNull(rsAltRevs!SPordercurncyID), "0", Format(rsAltRevs!SPordercurncyID, "########0.00")) + "," & _
                IIf(IsNull(rsAltRevs!SPEUR), "0", Format(rsAltRevs!SPEUR, "########0.00")) + "," & _
                "'" + IIf(IsNull(rsAltRevs!SPPer), "", rsAltRevs!SPPer) + "'," & _
                Str(rsAltRevs!SPdisc) + ","

                TSQL = TSQL + "'" + IIf(IsNull(rsAltRevs!sizeshape), "", rsAltRevs!sizeshape) + "'," & _
                "'" + IIf(IsNull(rsAltRevs!analysiscode), "", rsAltRevs!analysiscode) + "'," & _
                Str(rsAltRevs!GoodsGBP) + "," + Str(rsAltRevs!goodsdisc1) + "," + Str(rsAltRevs!goodsdisc2) + "," + Str(rsAltRevs!goodsdisc3) + "," & _
                Str(rsAltRevs!CraneGBP) + "," + Str(rsAltRevs!cranedisc1) + "," + Str(rsAltRevs!cranedisc2) + "," + Str(rsAltRevs!cranedisc3) + "," & _
                Str(rsAltRevs!BandGBP) + "," + Str(rsAltRevs!banddisc1) + "," + Str(rsAltRevs!banddisc2) + "," + Str(rsAltRevs!banddisc3) + "," & _
                Str(rsAltRevs!HaulGBP) + "," + Str(rsAltRevs!hauldisc1) + "," + Str(rsAltRevs!hauldisc2) + "," + Str(rsAltRevs!hauldisc3) + "," & _
                "'" + rsAltRevs!BPper + "','" + rsAltRevs!HaulPer + "','" + Str(rsTmp!GoodsEUR) + "','" + Str(rsTmp!CraneEUR) + "','" + Str(rsTmp!BandEUR) + "','" + Str(rsTmp!HaulEUR) + "')"
                
                dbTMP.Execute TSQL, dbSeeChanges
            End If
        End If
        If LineSource = "T" Then
            'If rsInvSizeList!dore = "E" And rsTmp!goodsgbp = 0 Then GoTo skipErecord
        Else
            If rsInvSizeList!DorE = "E" And rsAltRevs!GoodsGBP = 0 Then GoTo skipErecord
        End If
        grdSPInv.Rows = grdSPInv.Rows + 1
        grdRow = grdRow + 1
        grdSPInv.Row = grdRow
        grdSPInv.Col = 0
        grdSPInv.CellAlignment = 1
        grdSPInv.Text = Trim(rsInvSizeList!Orderno)
        grdSPInv.Col = 1
        grdSPInv.CellAlignment = 1
        grdSPInv.Text = Trim(Str(rsInvSizeList!coff_no))
        grdSPInv.Col = 2
        grdSPInv.CellAlignment = 7
        grdSPInv.Text = Format(rsInvSizeList!qty, "#######0.000")
        grdSPInv.Col = 3
        grdSPInv.CellAlignment = 7
        Select Case txtBPCurncyID
        Case "GBP"
            If LineSource = "T" Then
                grdSPInv.Text = Format(rsTmp!GoodsGBP, "#########0.00")
            Else
                grdSPInv.Text = Format(rsAltRevs!GoodsGBP, "#########0.00")
            End If
            grdSPInv.Col = 4
            grdSPInv.CellAlignment = 7
            If LineSource = "T" Then
                Level0Price = Format(rsTmp!GoodsGBP, "#########0.00")
                Level1Price = CCur(Level0Price) - (CCur(Level0Price) * (rsTmp!goodsdisc1 / 100))
                Level2Price = CCur(Level1Price) - (CCur(Level1Price) * (rsTmp!goodsdisc2 / 100))
                Level3Price = CCur(Level2Price) - (CCur(Level2Price) * (rsTmp!goodsdisc3 / 100))
            Else
                Level0Price = Format(rsAltRevs!GoodsGBP, "########0.00")
                Level1Price = CCur(Level0Price) - (CCur(Level0Price) * (rsAltRevs!goodsdisc1 / 100))
                Level2Price = CCur(Level1Price) - (CCur(Level1Price) * (rsAltRevs!goodsdisc2 / 100))
                Level3Price = CCur(Level2Price) - (CCur(Level2Price) * (rsAltRevs!goodsdisc3 / 100))
            End If
            grdSPInv.Text = Format(Level3Price, "#########0.00")
        Case "EUR"
            If LineSource = "T" Then
                grdSPInv.Text = Format(rsTmp!GoodsEUR, "#########0.00")
            Else
                grdSPInv.Text = Format(rsAltRevs!GoodsEUR, "#########0.00")
            End If
            grdSPInv.Col = 4
            grdSPInv.CellAlignment = 7
            If LineSource = "T" Then
                Level0Price = Format(rsTmp!GoodsEUR, "#########0.00")
                Level1Price = CCur(Level0Price) - (CCur(Level0Price) * (rsTmp!goodsdisc1 / 100))
                Level2Price = CCur(Level1Price) - (CCur(Level1Price) * (rsTmp!goodsdisc2 / 100))
                Level3Price = CCur(Level2Price) - (CCur(Level2Price) * (rsTmp!goodsdisc3 / 100))
            Else
                Level0Price = Format(rsAltRevs!GoodsEUR, "########0.00")
                Level1Price = CCur(Level0Price) - (CCur(Level0Price) * (rsAltRevs!goodsdisc1 / 100))
                Level2Price = CCur(Level1Price) - (CCur(Level1Price) * (rsAltRevs!goodsdisc2 / 100))
                Level3Price = CCur(Level2Price) - (CCur(Level2Price) * (rsAltRevs!goodsdisc3 / 100))
            End If
            grdSPInv.Text = Format(Level3Price, "#########0.00")
        Case Else
            MsgBox "CALL IT! New Currency!"
        End Select
        grdSPInv.Col = 5
        grdSPInv.CellAlignment = 1
        grdSPInv.Text = Trim(rsInvSizeList!Per)
        grdSPInv.Col = 6
        grdSPInv.CellAlignment = 1
        grdSPInv.Text = rsInvSizeList!works
        grdSPInv.Col = 7
        grdSPInv.CellAlignment = 1
        grdSPInv.Text = IIf(IsNull(rsInvSizeList!Plot), "", rsInvSizeList!Plot)
        grdSPInv.Col = 8
        grdSPInv.CellAlignment = 1
        If LineSource = "T" Then
            grdSPInv.Text = rsTmp!Rev
        Else
            grdSPInv.Text = rsAltRevs!Rev
        End If
        
skipErecord:
        
        rsInvSizeList.MoveNext
    Loop

End If

End Sub

Sub PopulateBPInvoiceGrid()
' This sub populates grdBPInvoice from records placed into tmp_pidet
' by BPInvSize save routine

qsql = "SELECT * FROM tmp_pidettmp"
Set rsBPInv = dbTMP.OpenRecordset(qsql, dbOpenDynaset)
If rsBPInv.BOF And rsBPInv.EOF Then Exit Sub

rsBPInv.MoveLast
rsBPInv.MoveFirst
    
grdBPInvoice.AllowUserResizing = flexResizeColumns
grdBPInvoice.Rows = rsBPInv.RecordCount + 1
grdBPInvoice.FixedRows = 1
grdBPInvoice.Cols = 11
grdBPInvoice.ColWidth(0) = 800
grdBPInvoice.ColWidth(1) = 2500
grdBPInvoice.ColWidth(2) = 600
grdBPInvoice.ColWidth(3) = 800
grdBPInvoice.ColWidth(4) = 700
grdBPInvoice.ColWidth(5) = 900
grdBPInvoice.ColWidth(6) = 900
grdBPInvoice.ColWidth(7) = 900
grdBPInvoice.ColWidth(8) = 900
grdBPInvoice.ColWidth(9) = 900
grdBPInvoice.ColWidth(10) = 900

grdBPInvoice.Row = 0
grdBPInvoice.Col = 0
grdBPInvoice.Text = "Advice"
grdBPInvoice.Col = 1
grdBPInvoice.Text = "Description"
grdBPInvoice.Col = 2
grdBPInvoice.Text = "Works"
grdBPInvoice.Col = 3
grdBPInvoice.Text = "Plot"
grdBPInvoice.Col = 4
grdBPInvoice.Text = "Qty"
grdBPInvoice.Col = 5
grdBPInvoice.Text = "Goods (" & getCurrencySymbol(txtBPCurncyID) & ")"
grdBPInvoice.Col = 6
grdBPInvoice.Text = "Crane (" & getCurrencySymbol(txtBPCurncyID) & ")"
grdBPInvoice.Col = 7
grdBPInvoice.Text = "Banding (" & getCurrencySymbol(txtBPCurncyID) & ")"
grdBPInvoice.Col = 8
grdBPInvoice.Text = "Haul (" & getCurrencySymbol(txtBPCurncyID) & ")"
grdBPInvoice.Col = 9
grdBPInvoice.Text = "Total (" & getCurrencySymbol(txtBPCurncyID) & ")"
grdBPInvoice.Col = 10
grdBPInvoice.Text = "TheoBP (" & getCurrencySymbol(txtBPCurncyID) & ")"


Do While Not rsBPInv.EOF
    grdBPInvoice.Row = grdBPInvoice.Row + 1
    grdBPInvoice.Col = 0
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!AdviceNote
    grdBPInvoice.Col = 1
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!Desc1
    grdBPInvoice.Col = 2
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = rsBPInv!works
    grdBPInvoice.Col = 3
    grdBPInvoice.CellAlignment = 0
    grdBPInvoice.Text = IIf(IsNull(rsBPInv!Plot), "", rsBPInv!Plot)
    grdBPInvoice.Col = 4
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Trim(Str(rsBPInv!qty))
    grdBPInvoice.Col = 5
    grdBPInvoice.CellAlignment = 7
    Select Case txtBPCurncyID
    Case "GBP"
        grdBPInvoice.Text = Format(rsBPInv!Goodslinevalgbp, "#########0.00")
        grdBPInvoice.Col = 6
        grdBPInvoice.CellAlignment = 7
        grdBPInvoice.Text = Format(rsBPInv!cranelinevalgbp, "########0.00")
        grdBPInvoice.Col = 7
        grdBPInvoice.CellAlignment = 7
        grdBPInvoice.Text = Format(rsBPInv!bandlinevalgbp, "########0.00")
        grdBPInvoice.Col = 8
        grdBPInvoice.CellAlignment = 7
        grdBPInvoice.Text = Format(rsBPInv!haullinevalgbp, "########0.00")
        grdBPInvoice.Col = 9
        grdBPInvoice.CellAlignment = 7
        grdBPInvoice.Text = Format(rsBPInv!Goodslinevalgbp + rsBPInv!cranelinevalgbp + rsBPInv!bandlinevalgbp + rsBPInv!haullinevalgbp, "########0.00")
    Case "EUR"
        grdBPInvoice.Text = Format(rsBPInv!goodslinevalordercurncyid, "#########0.00")
        grdBPInvoice.Col = 6
        grdBPInvoice.CellAlignment = 7
        grdBPInvoice.Text = Format(rsBPInv!cranelinevalordercurncyid, "########0.00")
        grdBPInvoice.Col = 7
        grdBPInvoice.CellAlignment = 7
        grdBPInvoice.Text = Format(rsBPInv!bandlinevalordercurncyid, "########0.00")
        grdBPInvoice.Col = 8
        grdBPInvoice.CellAlignment = 7
        grdBPInvoice.Text = Format(rsBPInv!haullinevalordercurncyid, "########0.00")
        grdBPInvoice.Col = 9
        grdBPInvoice.CellAlignment = 7
        grdBPInvoice.Text = Format(rsBPInv!goodslinevalordercurncyid + rsBPInv!cranelinevalordercurncyid + rsBPInv!bandlinevalordercurncyid + rsBPInv!haullinevalordercurncyid, "########0.00")
    End Select
    grdBPInvoice.Col = 10
    grdBPInvoice.CellAlignment = 7
    grdBPInvoice.Text = Format(rsBPInv!BPTheoLineValGBP, "########0.00")
    rsBPInv.MoveNext
Loop
RecalcTotals

End Sub

Sub FlushTmpBp()

TSQL = "DELETE * FROM tmp_pidettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "DELETE * FROM tmp_sop_revisions"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub

Sub RestartForm()

bpDebitScreenCalled = False

FlushTmpBp

SPCDAppended = False
cmbSupplier.Enabled = True
txtSupplrInvoiceNo.Enabled = True
txtInvoiceDate.Enabled = True
txtInvoiceDueDate.Enabled = True
txtNetValue.Enabled = True
txtTaxvalue.Enabled = True
txtGrossValue.Enabled = True
txtDiscValue = 0
txtDiscPerc = 0
txtOrigNetval = 0
txtTaxvalue = 0
txtNetValue = 0
txtGrossValue = 0
btnDelete.Enabled = True
txtAdviceNote.Enabled = True
btnListAdv.Enabled = True
cmbProducts.Enabled = True
grdSPInv.Enabled = True
btnAuto.Enabled = True
btnsave.Enabled = True

bpOverChg = False
txtSupplrInvoiceNo = ""
txtSupplrInvoiceNo.MaxLength = 10
txtInvoiceDate = ""
txtInvoiceDueDate = ""
txtAdviceNote = ""
cmbProducts.Clear
txtNetValue = ""
txtGrossValue = ""
txtTaxvalue = ""
txtTaxRate = Format(0, "##########0.00")
txtBPTax = Format(0, "##########0.00")
txtBPGross = Format(0, "##########0.00")
txtBPNet = Format(0, "##########0.00")
txtBPTotVol = Format(0, "##########0.00")
txtTheoNet = Format(0, "#########0.00")
clearSPGrid
clearBPGrid
bpScrMode = "A"

Call getSysNos("TMPBPIV")
Call incrementSysNos("TMPBPIV")
gstrInternalBPInvoiceno = Trim(gstrBranchNumber) + Trim(Str(rsSysNos!numval))

End Sub

Sub RecalcTotals()
txtBPNet = Format(0, "##########0.00")
txtBPTax = Format(0, "##########0.00")
txtBPGross = Format(0, "##########0.00")
txtTheoNet = Format(0, "##########0.00")

For x = 1 To grdBPInvoice.Rows - 1
    grdBPInvoice.Row = x
    grdBPInvoice.Col = 9
    txtBPNet = txtBPNet + Val(grdBPInvoice.Text)
    txtBPNet = Format(txtBPNet, "##########0.00")
    txtBPTax = Format(txtBPNet * (txtTaxRate / 100), "##########0.00")
    txtBPGross = Format(Val(txtBPNet) + Val(txtBPTax), "##########0.00")
    grdBPInvoice.Col = 10
    txtTheoNet = txtTheoNet + Val(grdBPInvoice.Text)
    txtTheoNet = Format(txtTheoNet, "#########0.00")
Next x

If BPInvMain.Visible = True Then
    If txtSupplrInvoiceNo.Enabled = True Then
        txtSupplrInvoiceNo.SetFocus
    End If
End If

End Sub
Sub clearBPGrid()

If grdBPInvoice.Rows > 0 Then
    grdBPInvoice.FixedRows = 0
End If
grdBPInvoice.Rows = 0
grdBPInvoice.Cols = 0

End Sub

Sub AutoGen()
cmbSupplier_LostFocus
txtAdviceNote_LostFocus
btnAuto_Click
RecalcTotals

End Sub

Sub RecalcInvvals()

txtDiscValue = Format(CCur(txtOrigNetval) * (CCur(txtDiscPerc) / 100), "########0.00")
txtNetValue = Format(CCur(txtOrigNetval) - CCur(txtDiscValue), "########0.00")

End Sub
