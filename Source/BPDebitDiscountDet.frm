VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form BPDebitDiscountDet 
   Caption         =   "Extra Discount Details"
   ClientHeight    =   5250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6990
   Icon            =   "BPDebitDiscountDet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5250
   ScaleWidth      =   6990
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtAllocated 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   900
      Width           =   1575
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   5940
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   4560
      Width           =   975
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add to Debit Note "
      Height          =   615
      Left            =   4320
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   4560
      Width           =   1452
   End
   Begin VB.CommandButton btnAutoAllocate 
      Caption         =   "&Auto Allocate"
      Height          =   375
      Left            =   5760
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   60
      Width           =   1155
   End
   Begin MSFlexGridLib.MSFlexGrid grdInvDet 
      Height          =   2835
      Left            =   120
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   1620
      Width           =   6795
      _ExtentX        =   11986
      _ExtentY        =   5001
      _Version        =   393216
   End
   Begin VB.TextBox txtAllocationDifference 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   1200
      Width           =   1575
   End
   Begin VB.TextBox txtDiscountValue 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1680
      TabIndex        =   5
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   600
      Width           =   1575
   End
   Begin VB.TextBox txtDiscountPercent 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1680
      TabIndex        =   3
      TabStop         =   0   'False
      Text            =   "Text1"
      Top             =   0
      Width           =   1575
   End
   Begin VB.TextBox txtInvoiceNettValue 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   300
      Width           =   1575
   End
   Begin VB.Label Label4 
      Caption         =   "Allocation Difference"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   1260
      Width           =   1635
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   6900
      Y1              =   1560
      Y2              =   1560
   End
   Begin VB.Label Label3 
      Caption         =   "Allocated"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   960
      Width           =   1635
   End
   Begin VB.Label Label2 
      Caption         =   "Discount Value"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   660
      Width           =   1635
   End
   Begin VB.Label Label1 
      Caption         =   "Discount %"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   60
      Width           =   1635
   End
   Begin VB.Label Label16 
      Caption         =   "Invoice Nett Value"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   1635
   End
End
Attribute VB_Name = "BPDebitDiscountDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()
If CCur(txtAllocationDifference) > 0 Then
    MsgBox "Cannot add with an allocation difference", vbOKOnly, "Allocation difference"
    Exit Sub
End If

If CCur(txtDiscountPercent) = 0 Then
    MsgBox "Cannot add with no discount", vbOKOnly, "Required Data"
    Exit Sub
End If
    
TSQL = "INSERT INTO tmp_bpdischead (supplier,dyndocno,voucherno,bpinvdate,seqno,val,invcval,dscperc) VALUES (" & _
    "'" + Left(BPDebitDiscountMain.cmbSupplier, 10) + "'," & _
    "'" + Trim(rsInvHead!docnumbr) + "'," & _
    "'" + Trim(rsInvHead!vchrnmbr) + "'," & _
    "'" + Format(rsInvHead!docdate, gconstDDMMYYYY) + "'," & _
    Str(BPDBSeqno) + "," & _
    Format(txtAllocated, "########0.00") + "," & _
    Format(txtInvoiceNettValue, "########0.00") + "," & _
    Format(txtDiscountPercent, "#####0.00") + ")"
dbTMP.Execute TSQL, dbSeeChanges
BPDBSeqno = BPDBSeqno + 1
SaveD = True
Unload Me

End Sub

Private Sub btnAutoAllocate_Click()
Dim avgVal As Currency, NewTotVal As Currency, ValDiff As Currency

avgVal = Format(txtDiscountValue / rsInvDet.RecordCount, "########0.00")
NewTotVal = Format(avgVal * rsInvDet.RecordCount, "########0.00")
ValDiff = Format(NewTotVal - txtDiscountValue, "########0.00")

rsInvDet.MoveFirst
rsInvDet.Edit
rsInvDet!allocation = Format(avgVal - ValDiff, "########0.00")
rsInvDet.Update
If rsInvDet.RecordCount > 1 Then
    rsInvDet.MoveNext
    Do While Not rsInvDet.EOF
        rsInvDet.Edit
        rsInvDet!allocation = Format(avgVal, "########0.00")
        rsInvDet.Update
        rsInvDet.MoveNext
    Loop
End If

PopulateDetailGrid

End Sub

Private Sub btncancel_Click()
SaveD = False
Unload BPDebitDiscountDet
End Sub

Private Sub cmdNoVAT_Click()
If CCur(txtAllocationDifference) > 0 Then
    MsgBox "Cannot add with an allocation difference", vbOKOnly, "Allocation difference"
    Exit Sub
End If

If CCur(txtDiscountPercent) = 0 Then
    MsgBox "Cannot add with no discount", vbOKOnly, "Required Data"
    Exit Sub
End If
    
TSQL = "INSERT INTO tmp_bpdischead (supplier,dyndocno,voucherno,bpinvdate,seqno,val,invcval,dscperc) VALUES (" & _
    "'" + Left(BPDebitDiscountMain.cmbSupplier, 10) + "'," & _
    "'" + Trim(rsInvHead!docnumbr) + "'," & _
    "'" + Trim(rsInvHead!vchrnmbr) + "'," & _
    "'" + Format(rsInvHead!docdate, gconstDDMMYYYY) + "'," & _
    Str(BPDBSeqno) + "," & _
    Format(txtAllocated, "########0.00") + "," & _
    Format(txtInvoiceNettValue, "########0.00") + "," & _
    Format(txtDiscountPercent, "#####0.00") + ")"
dbTMP.Execute TSQL, dbSeeChanges
BPDBSeqno = BPDBSeqno + 1
SaveD = True
Unload Me
End Sub

Private Sub Form_Load()

txtDiscountPercent = Format(0, "##0.00")
txtInvoiceNettValue = Format(rsInvHead!prchamnt, "#########0.00")
txtDiscountValue = Format(0, "##0.00")
txtAllocationDifference = Format(0, "##0.00")
txtDiscountPercent.Tag = 412879
txtAllocated = Format(0, "##0.00")

PopulateDetailGrid
SaveD = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
If SaveD = False Then
    TSQL = "DELETE FROM tmp_bpdiscdet WHERE dyndocno='" + Trim(rsInvHead!docnumbr) + "'"
    dbTMP.Execute TSQL, dbSeeChanges
End If
End Sub

Private Sub grdInvDet_DblClick()
rsInvDet.MoveFirst
rsInvDet.Move grdInvDet.Row - 1
BPDebitDiscountLineDet.Show vbModal
PopulateDetailGrid
End Sub

Private Sub txtDiscountPercent_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtDiscountValue.SetFocus

End Sub

Private Sub txtDiscountPercent_LostFocus()
If Not IsNumeric(txtDiscountPercent) Then
    txtDiscountPercent = Format(0, "########0.00")
Else
    txtDiscountPercent = Format(txtDiscountPercent, "######0.00")
End If

If txtDiscountPercent.Tag <> txtDiscountPercent.Text Then
    txtDiscountValue = Format((CCur(txtDiscountPercent) / 100) * CCur(txtInvoiceNettValue), "########0.00")
    txtAllocationDifference = Format(CCur(txtDiscountValue) - CCur(txtAllocated), "##########0.00")
    txtDiscountPercent.Tag = txtDiscountPercent.Text
End If

End Sub

Sub PopulateDetailGrid()

Dim bldAlloc As Currency

grdInvDet.Rows = rsInvDet.RecordCount + 1
grdInvDet.Cols = 5
grdInvDet.FixedRows = 1
grdInvDet.FixedCols = 0
grdInvDet.AllowUserResizing = flexResizeColumns
grdInvDet.SelectionMode = flexSelectionByRow
grdInvDet.ColWidth(0) = 1000
grdInvDet.ColWidth(1) = 800
grdInvDet.ColWidth(2) = 2500
grdInvDet.ColWidth(3) = 1000
grdInvDet.ColWidth(4) = 1000
grdInvDet.Row = 0
grdInvDet.Col = 0
grdInvDet.Text = "Order No."
grdInvDet.Col = 1
grdInvDet.Text = "Line"
grdInvDet.Col = 2
grdInvDet.Text = "Description"
grdInvDet.Col = 3
grdInvDet.Text = "BP Value"
grdInvDet.Col = 4
grdInvDet.Text = "Allocation"

rsInvDet.MoveFirst
Do While Not rsInvDet.EOF
    grdInvDet.Row = grdInvDet.Row + 1
    grdInvDet.Col = 0
    grdInvDet.CellAlignment = 0
    grdInvDet.Text = rsInvDet!Orderno
    grdInvDet.Col = 1
    grdInvDet.CellAlignment = 7
    grdInvDet.Text = rsInvDet!Line
    grdInvDet.Col = 2
    grdInvDet.CellAlignment = 0
    grdInvDet.Text = rsInvDet!Desc1
    grdInvDet.Col = 3
    grdInvDet.CellAlignment = 7
    grdInvDet.Text = Format(rsInvDet!lineval, "#########0.00")
    grdInvDet.Col = 4
    grdInvDet.CellAlignment = 7
    grdInvDet.Text = Format(rsInvDet!allocation, "#########0.00")
    bldAlloc = bldAlloc + Format(rsInvDet!allocation, "########0.00")
    rsInvDet.MoveNext
Loop

txtAllocated = Format(bldAlloc, "#########0.00")
txtAllocationDifference = Format(CCur(txtDiscountValue) - CCur(txtAllocated), "##########0.00")

End Sub

Private Sub txtDiscountValue_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtDiscountPercent.SetFocus

End Sub

Private Sub txtDiscountValue_LostFocus()
If Not IsNumeric(txtDiscountValue) Then
    txtDiscountValue = Format(0, "##0.00")
Else
    txtDiscountValue = Format(txtDiscountValue, "#########0.00")
End If
txtAllocationDifference = Format(CCur(txtDiscountValue) - CCur(txtAllocated), "##########0.00")
End Sub
