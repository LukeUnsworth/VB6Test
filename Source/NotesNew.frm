VERSION 5.00
Begin VB.Form NotesNew 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   Caption         =   "Notes"
   ClientHeight    =   8610
   ClientLeft      =   150
   ClientTop       =   945
   ClientWidth     =   9180
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   Icon            =   "NotesNew.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8610
   ScaleWidth      =   9180
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtHQNotes 
      Height          =   1005
      Left            =   105
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   7455
      Width           =   8910
   End
   Begin VB.TextBox txtCoffNotes 
      Height          =   1005
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   3015
      Width           =   8910
   End
   Begin VB.TextBox txtImpNotes 
      Height          =   1005
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   1500
      Width           =   8910
   End
   Begin VB.TextBox txtNotes 
      Height          =   2415
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   4530
      Width           =   8910
   End
   Begin VB.Label lblHQNotes2 
      Caption         =   "(These notes will automatically pop up on the ORDER,  CALL-OFF and INVOICE screens in Head Office)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   225
      Left            =   120
      TabIndex        =   13
      Top             =   7230
      Width           =   9015
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "NONE OF THESE NOTES CAN BE SEEN BY EDI INVOICING"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   300
      Left            =   120
      TabIndex        =   12
      Top             =   615
      Width           =   8910
   End
   Begin VB.Label lblGenNotes2 
      Caption         =   "(These notes will automatically pop up on the ORDER screen)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C000&
      Height          =   225
      Left            =   120
      TabIndex        =   11
      Top             =   4305
      Width           =   8910
   End
   Begin VB.Label lblCoffNotes2 
      Caption         =   "(These notes will automatically pop up on the ORDER,  CALL-OFF and INVOICE screens)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   225
      Left            =   120
      TabIndex        =   10
      Top             =   2790
      Width           =   8910
   End
   Begin VB.Label lblImpNotes2 
      Caption         =   "(These notes will automatically pop up on the ORDER,  CALL-OFF and INVOICE screens)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   225
      Left            =   120
      TabIndex        =   9
      Top             =   1275
      Width           =   8910
   End
   Begin VB.Label lblHQNotes1 
      Caption         =   "HEAD OFFICE NOTES:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   120
      TabIndex        =   8
      Top             =   7050
      Width           =   8910
   End
   Begin VB.Label lblGenNotes1 
      Caption         =   "GENERAL NOTES"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C000&
      Height          =   240
      Left            =   120
      TabIndex        =   7
      Top             =   4110
      Width           =   8910
   End
   Begin VB.Label lblCoffNotes1 
      Caption         =   "CALL-OFF NOTES"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   180
      Left            =   120
      TabIndex        =   6
      Top             =   2595
      Width           =   8910
   End
   Begin VB.Label lblImpNotes1 
      Caption         =   "IMPORTANT NOTES"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   180
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   8910
   End
   Begin VB.Label lblQCR 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   300
      Left            =   120
      TabIndex        =   4
      Top             =   195
      Width           =   8910
   End
   Begin VB.Menu mnuInsert 
      Caption         =   "Insert Date, Time && User"
   End
   Begin VB.Menu mnuDelete 
      Caption         =   "Delete"
   End
   Begin VB.Menu mnuPrint 
      Caption         =   "Print"
   End
   Begin VB.Menu mnuSave 
      Caption         =   "Save"
   End
   Begin VB.Menu mnuClose 
      Caption         =   "Close"
   End
End
Attribute VB_Name = "NotesNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public NotesChanged As Boolean

Private Sub Form_Activate()

txtImpNotes.SetFocus

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub Form_Deactivate()

'If Not frmPrinters.Visible Then mnuClose_Click

End Sub

Private Sub Form_Load()

'If hqversion Then
Me.Height = 9450
txtNotes.Locked = True
txtCoffNotes.Locked = True
txtImpNotes.Locked = True
lblHQNotes1.Visible = True
lblHQNotes2.Visible = True
txtHQNotes.Visible = True
'cmdexit.Caption = "Close"
'Else
'    lblHQNotes1.Visible = False
'    lblHQNotes2.Visible = False
'    txtHQNotes.Visible = False
'    Me.Height = 7950
'End If

If HowManyQCRs(SPInvMain.txtdealno) = 0 Then
lblQCR.Caption = ""
lblQCR.Visible = False
Else
    lblQCR.Caption = "THIS ORDER CURRENTLY HAS " & HowManyQCRs(SPInvMain.txtdealno) & " QCR's, PLEASE CHECK."
    lblQCR.Visible = True
End If

txtImpNotes = StoreImpNotes
txtCoffNotes = StoreCoffNotes
txtNotes = StoreNotes
txtHQNotes = StoreHQNotes

If Len(txtImpNotes & txtCoffNotes & txtNotes & txtHQNotes) > 0 Then mnuPrint.Visible = True Else mnuPrint.Visible = False

NotesChanged = False

End Sub

Private Sub Form_LostFocus()

mnuClose_Click

End Sub

Private Sub mnuClose_Click()

If NotesChanged = True Then
Response = MsgBox("THE NOTES FOR THIS ORDER HAVE CHANGED." & Chr(10) & Chr(10) & "Would you like to save them?", vbQuestion + vbYesNo, "Please note....")
    If Response = vbYes Then
    mnuSave_Click
    Exit Sub
    End If
End If

'frmbrick.txtNotes.Text = txtNotes

lblQCR.Caption = ""

txtImpNotes = ""
txtCoffNotes = ""
txtNotes.Text = ""
txtHQNotes = ""

'StoreImpNotes = ""
'StoreCoffNotes = ""
'StoreNotes = ""
'StoreHQNotes = ""

Unload Me

End Sub

Private Sub mnuDelete_Click()

'If hqversion Then
Response = MsgBox("YOU ARE ABOUT TO DELETE THE HQ NOTES ON ORDER " & Trim(rsSopHeadeR!Orderno) & Chr(10) & " " & Chr(10) & "If you click Yes, you won't be able to undo this delete operation." & Chr(10) & "Are you sure you want to delete these notes?", vbYesNo + vbExclamation, "Delete Notes....")
If Response = vbNo Then Exit Sub
rsSopHeadeR.Edit
rsSopHeadeR!hqnotes = ""
rsSopHeadeR!modifdt = Now
rsSopHeadeR!modified_by = DBUser
rsSopHeadeR.Update
txtHQNotes = ""
Unload Me
DoEvents
'Else
'    response = MsgBox("YOU ARE ABOUT TO DELETE THE NOTES ON ORDER " & frmbrick.txtOrderNo & Chr(10) & " " & Chr(10) & "If you click Yes, you won't be able to undo this delete operation." & Chr(10) & "Are you sure you want to delete these notes?", vbYesNo + vbExclamation, "Delete Notes....")
'    If response = vbNo Then Exit Sub
'    txtImpNotes = gstrEmptyString
'    frmbrick.txtImpNotes = gstrEmptyString
'    txtCoffNotes = gstrEmptyString
'    frmbrick.txtCoffNotes = gstrEmptyString
'    txtNotes = gstrEmptyString
'    frmbrick.txtNotes = gstrEmptyString
'    frmbrick.imgnote = Menu.imgEmptyNote
'End If

'mnuClose_Click

End Sub

Private Sub mnuInsert_Click()

Dim worknotes As String

worknotes = Format(Now, "dd/mm/yyyy h:mm") & "~"
worknotes = worknotes & DBUser & " " & vbCrLf

'If hqversion Then
    'If WhichNotes = "HQ" Then
    txtHQNotes = worknotes & txtHQNotes
    SendKeys "{END}"
    txtHQNotes.SetFocus
    'End If
'Else
'    If WhichNotes = "Imp" Then
'    txtImpNotes = worknotes & txtImpNotes
'    SendKeys "{END}"
'    txtImpNotes.SetFocus
'    Else
'        If WhichNotes = "Coff" Then
'        txtCoffNotes = worknotes & txtCoffNotes
'        SendKeys "{END}"
'        txtCoffNotes.SetFocus
'        Else
'            If WhichNotes = "Gen" Then
'            txtNotes = worknotes & txtNotes
'            SendKeys "{END}"
'            txtNotes.SetFocus
'            End If
'        End If
'    End If
'End If

End Sub

Private Sub mnuPrint_Click()
On Error GoTo CheckError

Dim TempText As String
Dim WorkText As String
Dim PrintText As String
Dim Position As Integer

Call SelectPrinter
If PrintOK = False Then Exit Sub

Printer.FontName = "Arial"
Printer.FontSize = 10

'Printer.ScaleTop = -500
'Printer.ScaleLeft = -500
'DoEvents

Printer.FontBold = True
Printer.FontUnderline = True
Printer.CurrentY = 500
Printer.CurrentX = 500
Printer.Print gstrBranchLetters & SPInvMain.txtdealno & " - Order Notes As At " & Now
Printer.FontBold = False
Printer.FontUnderline = False

Printer.Print
Printer.Print

If Len(txtImpNotes) > 0 Then
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print lblImpNotes1.Caption
Printer.CurrentX = 500
Printer.Print lblImpNotes2.Caption
'Printer.CurrentX = 500
'Printer.Print "Important Notes:"
Printer.FontBold = False
Printer.Print
PrintText = ""
TempText = txtImpNotes
TempText = Replace(TempText, Chr(10), Chr(13), 1, -1, vbTextCompare)
For Position = 1 To Len(TempText)
WorkText = Mid(TempText, Position, 10)
If Position = Len(TempText) Or (IsNumeric(Mid(WorkText, 1, 2)) And Mid(WorkText, 3, 1) = "/" And IsNumeric(Mid(WorkText, 4, 2)) And Mid(WorkText, 6, 1) = "/" And IsNumeric(Mid(WorkText, 7, 4))) Then
If Len(Trim(PrintText)) > 0 Then
Printer.CurrentY = Printer.CurrentY - 226
Call split_text(PrintText, 90, 500)
End If
PrintText = ""
Else
    If Len(Trim(PrintText)) = 0 Then PrintText = Mid(TempText, 1, 1)
    If Len(Trim(PrintText)) = 1 And PrintText = Mid(TempText, Position, 1) Then
    Else
        PrintText = PrintText & Mid(TempText, Position, 1)
    End If
End If
Next Position
Printer.Print
End If

If Len(txtCoffNotes) > 0 Then
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print lblCoffNotes1.Caption
Printer.CurrentX = 500
Printer.Print lblCoffNotes2.Caption
'Printer.CurrentX = 500
'Printer.Print "Notes For Call-Off:"
Printer.FontBold = False
Printer.Print
PrintText = ""
TempText = txtCoffNotes
TempText = Replace(TempText, Chr(10), Chr(13), 1, -1, vbTextCompare)
For Position = 1 To Len(TempText)
WorkText = Mid(TempText, Position, 10)
If Position = Len(TempText) Or (IsNumeric(Mid(WorkText, 1, 2)) And Mid(WorkText, 3, 1) = "/" And IsNumeric(Mid(WorkText, 4, 2)) And Mid(WorkText, 6, 1) = "/" And IsNumeric(Mid(WorkText, 7, 4))) Then
If Len(Trim(PrintText)) > 0 Then
Printer.CurrentY = Printer.CurrentY - 226
Call split_text(PrintText, 90, 500)
End If
PrintText = ""
Else
    If Len(Trim(PrintText)) = 0 Then PrintText = Mid(TempText, 1, 1)
    PrintText = PrintText & Mid(TempText, Position, 1)
End If
Next Position
Printer.Print
End If

If Len(txtNotes) > 0 Then
Printer.FontBold = True
Printer.CurrentX = 500
Printer.Print lblGenNotes1.Caption
Printer.CurrentX = 500
Printer.Print lblGenNotes2.Caption
'Printer.CurrentX = 500
'Printer.Print "General Notes:"
Printer.FontBold = False
Printer.Print
PrintText = ""
TempText = txtNotes
TempText = Replace(TempText, Chr(10), Chr(13), 1, -1, vbTextCompare)
For Position = 1 To Len(TempText)
WorkText = Mid(TempText, Position, 10)
If Position = Len(TempText) Or (IsNumeric(Mid(WorkText, 1, 2)) And Mid(WorkText, 3, 1) = "/" And IsNumeric(Mid(WorkText, 4, 2)) And Mid(WorkText, 6, 1) = "/" And IsNumeric(Mid(WorkText, 7, 4))) Then
If Len(Trim(PrintText)) > 0 Then
Printer.CurrentY = Printer.CurrentY - 226
Call split_text(PrintText, 90, 500)
End If
PrintText = ""
Else
    If Len(Trim(PrintText)) = 0 Then PrintText = Mid(TempText, Position - 1, 1)
    PrintText = PrintText & Mid(TempText, Position, 1)
End If
Next Position
Printer.Print
End If
'If Len(txtNotes) > 0 Then
'Printer.FontBold = True
'Printer.Print "General Notes:"
'Printer.FontBold = False
'Printer.Print txtNotes
'Printer.Print
'Printer.Print
'End If

'If NotesNew.Height > 6750 Then
'    If Len(txtHQNotes) > 0 Then
'    Printer.FontBold = True
'    Printer.Print "Head Office Notes:"
'    Printer.FontBold = False
'    Printer.Print
'    PrintText = ""
'    TempText = txtHQNotes
'    TempText = Replace(TempText, Chr(10), Chr(13), 1, -1, vbTextCompare)
'    For Position = 1 To Len(TempText)
'    WorkText = Mid(TempText, Position, 10)
'    If Position = Len(TempText) Or (IsNumeric(Mid(WorkText, 1, 2)) And Mid(WorkText, 3, 1) = "/" And IsNumeric(Mid(WorkText, 4, 2)) And Mid(WorkText, 6, 1) = "/" And IsNumeric(Mid(WorkText, 7, 4))) Then
'    If Len(Trim(PrintText)) > 0 Then
'    Printer.CurrentY = Printer.CurrentY - 226
'    Call split_text(PrintText, 90, 0)
'    End If
'    PrintText = ""
'    Else
'        If Len(Trim(PrintText)) = 0 Then PrintText = Mid(TempText, 1, 1)
'        PrintText = PrintText & Mid(TempText, Position, 1)
'    End If
'    Next Position
'    End If
'    'If Len(txtHQNotes) > 0 Then
'    'Printer.FontBold = True
'    'Printer.Print "Head Office Notes:"
'    'Printer.FontBold = False
'    'Printer.Print txtHQNotes
'    'End If
'End If

Printer.EndDoc

Exit Sub

CheckError:

If Err = 5 Then
Resume Next
Else
    MsgBox Err & " - " & Err.Description
End If

End Sub

Private Sub mnuSave_Click()

'If Not hqversion Then
'RefreshAfterNotes = False
'frmbrick.Data1.Recordset.Edit
'frmbrick.Data1.Recordset!ImportantNotes = txtImpNotes
'frmbrick.Data1.Recordset!CallOffnotes = txtCoffNotes
'frmbrick.Data1.Recordset!notes = txtNotes
'frmbrick.Data1.Recordset!modifdt = Now
'frmbrick.Data1.Recordset.Update
'Else
    'RefreshAfterNotes = False
    rsSopHeadeR.Edit
    rsSopHeadeR!hqnotes = txtHQNotes
    rsSopHeadeR!modifdt = Now
    rsSopHeadeR.Update
'End If

NotesChanged = False
mnuClose_Click

End Sub

Private Sub txtCoffNotes_Change()

NotesChanged = True

End Sub

Private Sub txtHQNotes_Change()

NotesChanged = True

End Sub

Private Sub txtImpNotes_Change()

NotesChanged = True

End Sub

Private Sub txtNotes_Change()

NotesChanged = True

End Sub
