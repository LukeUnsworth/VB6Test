VERSION 5.00
Begin VB.Form CustChoose 
   Caption         =   "Select Customer"
   ClientHeight    =   1335
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5160
   Icon            =   "CustChoose.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1335
   ScaleWidth      =   5160
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "&Select"
      Height          =   615
      Left            =   2760
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton btncancel 
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   3960
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   600
      Width           =   1095
   End
   Begin VB.ComboBox cmbCustomers 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4935
   End
End
Attribute VB_Name = "CustChoose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btncancel_Click()
PFCustCode = ""
Unload CustChoose
End Sub

Private Sub Command1_Click()
If Trim(cmbCustomers) = "" Then
    PFCustCode = ""
Else
    PFCustCode = Left(cmbCustomers, 10)
End If
Unload CustChoose
End Sub

Private Sub Form_Load()
If Not rsAllCustomers.BOF Or Not rsAllCustomers.EOF Then
    rsAllCustomers.MoveFirst
    Do While Not rsAllCustomers.EOF
        cmbCustomers.AddItem (rsAllCustomers!custnmbr + "  " + rsAllCustomers!custname)
        rsAllCustomers.MoveNext
    Loop
End If
End Sub
