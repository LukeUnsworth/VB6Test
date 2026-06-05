VERSION 5.00
Begin VB.Form BPDebitDiscountLineDet 
   Caption         =   "Discount Allocation Detail"
   ClientHeight    =   2355
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "BPDebitDiscountLineDet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2355
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Ok"
      Height          =   615
      Left            =   2580
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   1620
      Width           =   975
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   3660
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   1620
      Width           =   975
   End
   Begin VB.TextBox txtAllocation 
      Height          =   285
      Left            =   3060
      TabIndex        =   5
      Text            =   "Text2"
      Top             =   1140
      Width           =   1575
   End
   Begin VB.TextBox txtLineValue 
      Enabled         =   0   'False
      Height          =   285
      Left            =   3060
      TabIndex        =   4
      Text            =   "Text2"
      Top             =   720
      Width           =   1575
   End
   Begin VB.TextBox txtDescription 
      Enabled         =   0   'False
      Height          =   555
      Left            =   1020
      MultiLine       =   -1  'True
      TabIndex        =   3
      Text            =   "BPDebitDiscountLineDet.frx":0442
      Top             =   60
      Width           =   3615
   End
   Begin VB.Label Label3 
      Caption         =   "Allocation"
      Height          =   255
      Left            =   2100
      TabIndex        =   2
      Top             =   1140
      Width           =   1875
   End
   Begin VB.Label Label2 
      Caption         =   "Line Value"
      Height          =   255
      Left            =   2100
      TabIndex        =   1
      Top             =   720
      Width           =   1875
   End
   Begin VB.Label Label1 
      Caption         =   "Description"
      Height          =   255
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   1875
   End
End
Attribute VB_Name = "BPDebitDiscountLineDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()

If CCur(txtAllocation) > CCur(txtLineValue) Then
    MsgBox "Allocation must be less than Line Value", vbOKOnly, "Invalid value"
    txtAllocation.SetFocus
    Exit Sub
End If

rsInvDet.Edit
rsInvDet!allocation = Format(txtAllocation, "########0.00")
rsInvDet.Update
Unload BPDebitDiscountLineDet
End Sub

Private Sub btncancel_Click()
Unload BPDebitDiscountLineDet

End Sub

Private Sub Form_Load()
txtDescription = rsInvDet!Desc1
txtLineValue = Format(rsInvDet!lineval, "########0.00")
txtAllocation = Format(rsInvDet!allocation, "#######0.00")

End Sub

Private Sub txtAllocation_LostFocus()
If Not IsNumeric(txtAllocation) Then
    txtAllocation = Format(0, "##0.00")
Else
    txtAllocation = Format(txtAllocation, "########0.00")
End If
End Sub
