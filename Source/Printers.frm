VERSION 5.00
Begin VB.Form frmPrinters 
   Caption         =   "Select a printer...."
   ClientHeight    =   2955
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "Printers.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2955
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtCopies 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   750
      TabIndex        =   4
      Text            =   "1"
      Top             =   2505
      Width           =   315
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print"
      Default         =   -1  'True
      Height          =   315
      Left            =   3225
      TabIndex        =   2
      Top             =   2505
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   315
      Left            =   1740
      TabIndex        =   1
      Top             =   2505
      Width           =   1335
   End
   Begin VB.ListBox lstPrinters 
      Height          =   2205
      Left            =   120
      TabIndex        =   0
      Top             =   150
      Width           =   4410
   End
   Begin VB.Label lblCopies 
      Caption         =   "Copies:"
      Height          =   270
      Left            =   120
      TabIndex        =   3
      Top             =   2550
      Width           =   870
   End
End
Attribute VB_Name = "frmPrinters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancel_Click()

gboolCancelPrint = True
PrintOK = False

Unload Me

End Sub

Private Sub cmdPrint_Click()
On Error GoTo CheckError

Dim x As Printer

gboolCancelPrint = True
PrintOK = False

If InStr(lstPrinters.List(lstPrinters.ListIndex), "ANCEL") > 1 Then
 lstPrinters.Clear
 Unload Me
 'frmMainScreen.SetFocus
 Exit Sub
End If

For Each x In Printers
 If x.DeviceName = lstPrinters.List(lstPrinters.ListIndex) Then
  Set Printer = x
  GoTo foundprinter
 End If
Next
MsgBox "Cant find " & lstPrinters.List(lstPrinters.ListIndex)
foundprinter:
  
Screen.MousePointer = 11
DoEvents

iCopies = txtCopies

lstPrinters.Clear
frmPrinters.Hide

DoEvents

Screen.MousePointer = 1
DoEvents

gboolCancelPrint = False
PrintOK = True

Unload Me
'frmQuotation.SetFocus

Exit Sub

CheckError:
 If Err = 483 Then Resume Next
 If Err = 32755 Then
  Screen.MousePointer = 1
  DoEvents
  Exit Sub
 End If

MsgBox Err & ", " & Err.Description

End Sub

Private Sub Form_Activate()

Dim DP As Integer

Screen.MousePointer = 11
DoEvents

If progname = "Lovell" Then
lblCopies.Enabled = False
txtCopies.Enabled = False
End If

i = -1

For Each x In Printers
i = i + 1
lstPrinters.AddItem x.DeviceName
If Printer.DeviceName = x.DeviceName Then DP = i
Next

lstPrinters.ListIndex = DP

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

If UnloadMode = 0 Then
cmdCancel_Click
End If

End Sub

Private Sub lstPrinters_DblClick()

cmdPrint_Click

End Sub
