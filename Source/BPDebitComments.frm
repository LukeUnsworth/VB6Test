VERSION 5.00
Begin VB.Form BPDebitComments 
   Caption         =   "Comments to Supplier"
   ClientHeight    =   5265
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8835
   Icon            =   "BPDebitComments.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5265
   ScaleWidth      =   8835
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   7680
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "&Save"
      Height          =   495
      Left            =   6480
      Style           =   1  'Graphical
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   4680
      Width           =   1095
   End
   Begin VB.TextBox txtComment 
      Height          =   4095
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Text            =   "BPDebitComments.frx":0442
      Top             =   480
      Width           =   8655
   End
   Begin VB.Label Label1 
      Caption         =   "Comment:"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1815
   End
End
Attribute VB_Name = "BPDebitComments"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btncancel_Click()
Unload BPDebitComments
End Sub

Private Sub btnsave_Click()
If verify_string(Trim(txtComment), Me.Caption) = False Then Exit Sub
BPDBComments = Trim(txtComment)
Unload BPDebitComments
DoEvents
'MsgBox "pat50"
End Sub

Private Sub Form_Load()
txtComment = BPDBComments
End Sub

Private Sub Form_Unload(Cancel As Integer)
If NoteMustBeDone = True And Len(Trim(txtComment)) < 11 Then
    MsgBox "You must enter a sizable note", vbOKOnly, "Required Data"
    Cancel = 1
    Exit Sub
End If
End Sub

