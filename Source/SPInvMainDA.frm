VERSION 5.00
Begin VB.Form SPInvMainDA 
   Caption         =   "Delivery Address"
   ClientHeight    =   2385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4185
   Icon            =   "SPInvMainDA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2385
   ScaleWidth      =   4185
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "&Done"
      Height          =   615
      Left            =   3000
      TabIndex        =   6
      Top             =   1680
      Width           =   1095
   End
   Begin VB.TextBox txtDA6 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   1320
      Width           =   2535
   End
   Begin VB.TextBox txtDA5 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   1080
      Width           =   3975
   End
   Begin VB.TextBox txtDA4 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   840
      Width           =   3975
   End
   Begin VB.TextBox txtDA3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   600
      Width           =   3975
   End
   Begin VB.TextBox txtDA2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   360
      Width           =   3975
   End
   Begin VB.TextBox txtDA1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   120
      Width           =   3975
   End
End
Attribute VB_Name = "SPInvMainDA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
Unload SPInvMainDA
End Sub

Private Sub Form_Load()
If Trim(SPInvMain.cmbAddress) = gconstFROMHEADER Then
    'Display address from order
    txtDA1 = rsCoffHeader!site1
    txtDA2 = rsCoffHeader!site2
    txtDA3 = rsCoffHeader!site3
    txtDA4 = rsCoffHeader!site4
    txtDA5 = rsCoffHeader!site5
    txtDA6 = rsCoffHeader!sitepostcode
Else
    'Get address from Dynamics
    qsql = "SELECT address1,address2,city,state,country,zip FROM RM00102 WHERE " & _
        "custnmbr='" + Trim(SPInvMain!txtCustnmbr) + "' AND " & _
        "adrscode='" + Trim(SPInvMain!cmbAddress) + "'"
    Set rsDA = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsDA.BOF And rsDA.EOF Then
        MsgBox "Cannot find delivery address in Dynamics", vbOKOnly, "Missing Data"
    Else
        txtDA1 = rsDA!ADDRESS1
        txtDA2 = rsDA!ADDRESS2
        txtDA3 = rsDA!CITY
        txtDA4 = rsDA!State
        txtDA5 = rsDA!country
        txtDA6 = rsDA!ZIP
    End If
End If
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsDA = Nothing
End Sub
