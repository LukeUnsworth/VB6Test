VERSION 5.00
Begin VB.Form HaulagePending 
   Caption         =   "Create Haulage Pending Record"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5910
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   5910
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cboSupplier 
      Height          =   315
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   120
      Width           =   4815
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   3840
      TabIndex        =   1
      Top             =   2520
      Width           =   1935
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "Create &Pending Record"
      Height          =   495
      Left            =   1800
      TabIndex        =   0
      Top             =   2520
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Haulier:"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Haulier:"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   165
      Width           =   735
   End
End
Attribute VB_Name = "HaulagePending"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
If Not rsSuppliers.BOF Or Not rsSuppliers.EOF Then
    rsSuppliers.MoveFirst
    Do While Not rsSuppliers.EOF
        If Trim(rsSuppliers!vndclsid) = "TRADE H" Then
            cboSupplier.AddItem (rsSuppliers!vendorid + "  " + rsSuppliers!vendname)
        End If
        rsSuppliers.MoveNext
    Loop
End If

End Sub
