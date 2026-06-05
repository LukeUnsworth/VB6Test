VERSION 5.00
Begin VB.Form SPInvMainNotes 
   Caption         =   "Notes"
   ClientHeight    =   7410
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8460
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7410
   ScaleWidth      =   8460
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnDone 
      Caption         =   "&Done"
      Height          =   372
      Left            =   7200
      TabIndex        =   6
      Top             =   6960
      Width           =   1215
   End
   Begin VB.TextBox txtsop_note 
      Appearance      =   0  'Flat
      Height          =   5412
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Text            =   "SPInvMainNotes.frx":0000
      Top             =   360
      Width           =   8055
   End
   Begin VB.TextBox txtco_note2 
      Appearance      =   0  'Flat
      Height          =   288
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Top             =   6360
      Width           =   8055
   End
   Begin VB.TextBox txtco_note3 
      Appearance      =   0  'Flat
      Height          =   288
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   6600
      Width           =   8055
   End
   Begin VB.TextBox txtco_note1 
      Appearance      =   0  'Flat
      Height          =   288
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   6120
      Width           =   8055
   End
   Begin VB.Label Label2 
      Caption         =   "Call Off Notes"
      Height          =   252
      Left            =   240
      TabIndex        =   1
      Top             =   5880
      Width           =   2052
   End
   Begin VB.Label Label1 
      Caption         =   "Order Notes"
      Height          =   252
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   1092
   End
End
Attribute VB_Name = "SPInvMainNotes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnDone_Click()
Unload NotesNew

End Sub

Private Sub Form_Load()
txtsop_note = SOP_Note
txtco_note1 = CO_Note1
txtco_note2 = CO_Note2
txtco_note3 = CO_Note3
End Sub
