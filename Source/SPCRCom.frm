VERSION 5.00
Begin VB.Form SPCRCom 
   Caption         =   "Comments to Customer"
   ClientHeight    =   5280
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8880
   Icon            =   "SPCRCom.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5280
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtComment 
      Height          =   4095
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Text            =   "SPCRCom.frx":0442
      Top             =   480
      Width           =   8655
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "&Save"
      Height          =   495
      Left            =   6480
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   495
      Left            =   7680
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   4680
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Comment:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   1815
   End
End
Attribute VB_Name = "SPCRCom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btncancel_Click()
Clicked_Cancel = True
Unload SPCRCom
End Sub

Private Sub btnsave_Click()

If verify_string(Trim(txtComment), Me.Caption) = False Then Exit Sub

SPCRComments = Trim(txtComment)
Unload SPCRCom
End Sub

Private Sub Form_Load()
Clicked_Cancel = False
txtComment = SPCRComments
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Clicked_Cancel = True Then Exit Sub
If NoteMustBeDone = True And Len(Trim(txtComment)) < 11 Then
    MsgBox "You must enter a sizable note", vbOKOnly, "Required Data"
    Cancel = 1
    Exit Sub
End If

End Sub
