VERSION 5.00
Begin VB.Form frmCrystalReports 
   Caption         =   "Form1"
   ClientHeight    =   8040
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   12270
   LinkTopic       =   "Form1"
   ScaleHeight     =   8040
   ScaleWidth      =   12270
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.PictureBox CRViewer 
      Height          =   5490
      Left            =   0
      ScaleHeight     =   5430
      ScaleWidth      =   9555
      TabIndex        =   0
      Top             =   0
      Width           =   9615
   End
End
Attribute VB_Name = "frmCrystalReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()

CRViewer.Left = 0
CRViewer.Top = 0
CRViewer.Width = Me.Width
CRViewer.Height = Me.Height
DoEvents

End Sub

Private Sub Form_Resize()

CRViewer.Left = 0
CRViewer.Top = 0
CRViewer.Width = Me.Width - 100
CRViewer.Height = Me.Height - 470
DoEvents

End Sub
