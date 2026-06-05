VERSION 5.00
Begin VB.Form LoginUpdate 
   Caption         =   "Change Password"
   ClientHeight    =   2025
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4140
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   2025
   ScaleWidth      =   4140
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   315
      Left            =   2805
      TabIndex        =   4
      Top             =   1590
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   315
      Left            =   1470
      TabIndex        =   3
      Top             =   1590
      Width           =   1215
   End
   Begin VB.TextBox txtConfirm 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   2805
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox txtNew 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   2805
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   540
      Width           =   1215
   End
   Begin VB.TextBox txtOld 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   2805
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lblConfirm 
      Caption         =   "Confirm New Password:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1005
      Width           =   2670
   End
   Begin VB.Label lblNew 
      Caption         =   "New Password:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   585
      Width           =   2670
   End
   Begin VB.Label lblOld 
      Caption         =   "Old Password:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   165
      Width           =   2670
   End
End
Attribute VB_Name = "LoginUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdCancel_Click()

Unload Me

End Sub

Private Sub cmdOK_Click()


If Len(Trim(txtOld)) = 0 Then
MsgBox "PASSWORD ERROR!" & Chr(10) & Chr(10) & "You must enter your old password before you can create a new one.", vbCritical, "Please note...."
txtOld.SetFocus
Exit Sub
Else
    If Len(Trim(txtNew)) = 0 Then
    MsgBox "PASSWORD ERROR!" & Chr(10) & Chr(10) & "You must enter a new password.", vbCritical, "Please note...."
    txtNew.SetFocus
    Exit Sub
    Else
        If Len(Trim(txtConfirm)) = 0 Then
        MsgBox "PASSWORD ERROR!" & Chr(10) & Chr(10) & "You must enter a new password.", vbCritical, "Please note...."
        txtConfirm.SetFocus
        Exit Sub
        End If
    End If
End If

Set DYNAMICSConnection = Nothing
Set DYNAMICSConnection = New ADODB.Connection
gstrDYNAMICSConnection = "Driver={SQL Server};Server=124.0.0.2;Uid=sa;Pwd=bowie;Database=DYNAMICS"
DYNAMICSConnection.Open gstrDYNAMICSConnection

Set rsTM00101 = New ADODB.Recordset
'Set rsTM00101.ActiveConnection = DYNAMICSConnection
'rsTM00101.CursorType = adOpenKeyset
'rsTM00101.LockType = adLockBatchOptimistic
rsTM00101.Open "SELECT * FROM TM00101 WHERE UserID = '" & UCase(Trim(Login.txtUserid)) & "'", gstrDYNAMICSConnection, adOpenKeyset, , adCmdText

If rsTM00101.EOF And rsTM00101.BOF Then
MsgBox "No records found for " & UCase(Trim(Login.txtUserid))
Exit Sub
Else
    rsTM00101.MoveLast
    rsTM00101.MoveFirst
    If rsTM00101.RecordCount <> 1 Then
    MsgBox "More than 1 record found for " & UCase(Trim(Login.txtUserid))
    Exit Sub
    End If
End If

If Trim(txtOld) <> Trim(rsTM00101!Password) Then
MsgBox "PASSWORD ERROR!" & Chr(10) & Chr(10) & "You have entered an incorrect password, please try again.", vbCritical, "Please note...."
txtOld.SetFocus
Exit Sub
Else
    If Trim(txtNew) <> Trim(txtConfirm) Then
    MsgBox "PASSWORD ERROR!" & Chr(10) & Chr(10) & "The password you have entered in the 'New' and 'Confirm' boxes are different, please try again.", vbCritical, "Please note...."
    txtNew.SetFocus
    Exit Sub
    Else
        rsTM00101!Password = Trim(txtConfirm)
        rsTM00101!modifdt = Now
        rsTM00101.UpdateBatch
    End If
End If

txtOld = ""
txtNew = ""
txtConfirm = ""
Set rsTM00101 = Nothing

cmdCancel_Click

End Sub

Private Sub Form_Load()

End Sub

Private Sub txtConfirm_GotFocus()

txtConfirm.SelStart = 0
txtConfirm.SelLength = Len(Trim(txtConfirm))

End Sub

Private Sub txtNew_GotFocus()

txtNew.SelStart = 0
txtNew.SelLength = Len(Trim(txtNew))

End Sub

Private Sub txtOld_GotFocus()

txtOld.SelStart = 0
txtOld.SelLength = Len(Trim(txtOld))

End Sub
