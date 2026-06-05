VERSION 5.00
Begin VB.Form BPTMInvDet 
   Caption         =   "Amend Stockyard Prices"
   ClientHeight    =   2925
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7245
   Icon            =   "BPTMInvDet.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2925
   ScaleWidth      =   7245
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Add to Transaction"
      Height          =   615
      Left            =   5040
      TabIndex        =   23
      Top             =   2160
      Width           =   975
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   6120
      TabIndex        =   22
      Top             =   2160
      Width           =   975
   End
   Begin VB.TextBox txtSuffix 
      Enabled         =   0   'False
      Height          =   285
      Left            =   5460
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   60
      Width           =   615
   End
   Begin VB.TextBox txtCallOff 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2580
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   60
      Width           =   1215
   End
   Begin VB.TextBox txtLine 
      Enabled         =   0   'False
      Height          =   285
      Left            =   4260
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   60
      Width           =   615
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   285
      Left            =   660
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   60
      Width           =   1215
   End
   Begin VB.TextBox txtseqno 
      Enabled         =   0   'False
      Height          =   285
      Left            =   6780
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   60
      Width           =   375
   End
   Begin VB.TextBox txtDesc3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   960
      Width           =   5970
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   720
      Width           =   5970
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Top             =   480
      Width           =   5970
   End
   Begin VB.TextBox txtBPqty 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   1380
      Width           =   1575
   End
   Begin VB.TextBox txtBPGoods 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1200
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1740
      Width           =   1575
   End
   Begin VB.TextBox txtBPper 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   2100
      Width           =   1575
   End
   Begin VB.TextBox txtBPtotal 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   285
      Left            =   1200
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Line Line2 
      X1              =   60
      X2              =   7200
      Y1              =   1320
      Y2              =   1320
   End
   Begin VB.Line Line1 
      X1              =   60
      X2              =   7140
      Y1              =   420
      Y2              =   420
   End
   Begin VB.Label Label5 
      Caption         =   "Call Off"
      Height          =   255
      Left            =   1980
      TabIndex        =   21
      Top             =   60
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Suffix"
      Height          =   255
      Left            =   4980
      TabIndex        =   20
      Top             =   60
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "Line"
      Height          =   255
      Left            =   3900
      TabIndex        =   19
      Top             =   60
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Order"
      Height          =   255
      Left            =   60
      TabIndex        =   18
      Top             =   60
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "SP Line"
      Height          =   255
      Left            =   6180
      TabIndex        =   17
      Top             =   60
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Description"
      Height          =   255
      Left            =   60
      TabIndex        =   16
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label10 
      Caption         =   "Qty Delivered"
      Height          =   255
      Left            =   60
      TabIndex        =   15
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label9 
      Caption         =   "Goods"
      Height          =   255
      Left            =   60
      TabIndex        =   14
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "Per"
      Height          =   255
      Left            =   60
      TabIndex        =   13
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Label Label16 
      Caption         =   "Total"
      Height          =   255
      Left            =   60
      TabIndex        =   12
      Top             =   2580
      Width           =   1215
   End
End
Attribute VB_Name = "BPTMInvDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()
rsBPInv.Edit
rsBPInv!Goodsgbp = Format(txtBPgoods, "########0.00")
rsBPInv!GoodsOrderCurncyID = Format(txtBPgoods, "########0.00")
rsBPInv!Goodslinevalgbp = Format(txtBPtotal, "##########0.00")
rsBPInv!goodslinevalordercurncyid = Format(txtBPtotal, "##########0.00")
rsBPInv.Update
Unload BPTMInvDet
End Sub

Private Sub btncancel_Click()
Unload BPTMInvDet
End Sub

Private Sub Form_Load()
bp_drawn = False
txtOrder = Trim(rsBPInv!Orderno)
txtCallOff = Trim(Str(rsBPInv!coff_no))
txtLine = Trim(Str(rsBPInv!Line))
txtSuffix = Trim(Str(rsBPInv!Coff_suffix))
txtseqno = Trim(Str(rsBPInv!seqno))
txtDesc1 = Trim(rsBPInv!Desc1)
txtDesc2 = Trim(rsBPInv!Desc2)
txtDesc3 = Trim(rsBPInv!Desc3)
txtBPqty = Format(rsBPInv!qty, "########0.00")
txtBPgoods = Format(rsBPInv!Goodsgbp, "########0.00")
txtbpper = Trim(rsBPInv!BPper)
txtBPtotal = Format(rsBPInv!Goodslinevalgbp, "##########0.00")
bp_drawn = True
End Sub

Private Sub txtBPgoods_Change()
If Not IsNumeric(txtBPgoods) Then
    txtBPgoods = Format(0, "##0.000000")
End If

End Sub

Private Sub txtBPgoods_LostFocus()
If Not IsNumeric(txtBPgoods) Then
    txtBPgoods = Format(0, "##0.000000")
End If
recalcBP
End Sub

Sub recalcBP()
If bp_drawn = True Then
    txtBPgoods = Format(txtBPgoods, "########0.00")
    txtBPtotal = Format(price(Val(txtBPqty), Val(txtBPgoods), txtbpper), "#########0.00")
End If
End Sub
