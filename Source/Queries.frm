VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmQueries 
   Caption         =   "New Invoice Query"
   ClientHeight    =   9630
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   14445
   Icon            =   "Queries.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9630
   ScaleWidth      =   14445
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialogAttach 
      Left            =   13425
      Top             =   1740
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame fraStatus 
      Caption         =   "Invoice Query Status"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1980
      Left            =   120
      TabIndex        =   52
      Top             =   2580
      Width           =   14205
      Begin VB.CommandButton cmdSaveHeader 
         BackColor       =   &H0000C000&
         Caption         =   "Save Invoice Query"
         Height          =   315
         Left            =   12120
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   1425
         Width           =   1935
      End
      Begin VB.CommandButton cmdReopen 
         Caption         =   "Re-Open Invoice Query"
         Height          =   315
         Left            =   10080
         TabIndex        =   57
         TabStop         =   0   'False
         Top             =   1425
         Width           =   1935
      End
      Begin VB.ComboBox cboResolution 
         Height          =   315
         Left            =   1365
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   735
         Width           =   5535
      End
      Begin VB.ComboBox cboEscalation 
         Height          =   315
         Left            =   8535
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   345
         Width           =   5535
      End
      Begin VB.TextBox txtStatus 
         Height          =   495
         Left            =   8535
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   18
         Top             =   735
         Width           =   5520
      End
      Begin VB.ComboBox cboType 
         Height          =   315
         ItemData        =   "Queries.frx":0442
         Left            =   1365
         List            =   "Queries.frx":0444
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   345
         Width           =   5535
      End
      Begin VB.Label Label2 
         Caption         =   "Resolution:"
         Height          =   210
         Left            =   135
         TabIndex        =   56
         Top             =   780
         Width           =   1140
      End
      Begin VB.Label Label8 
         Caption         =   "Escalation:"
         Height          =   210
         Left            =   7320
         TabIndex        =   55
         Top             =   390
         Width           =   1140
      End
      Begin VB.Label Label5 
         Caption         =   "Status:"
         Height          =   270
         Left            =   7320
         TabIndex        =   54
         Top             =   780
         Width           =   1110
      End
      Begin VB.Label Label1 
         Caption         =   "Type:"
         ForeColor       =   &H000000FF&
         Height          =   210
         Left            =   120
         TabIndex        =   53
         Top             =   390
         Width           =   1140
      End
   End
   Begin VB.TextBox txtBranch 
      Height          =   735
      Left            =   5505
      TabIndex        =   49
      Top             =   7050
      Visible         =   0   'False
      Width           =   1350
   End
   Begin VB.Frame fraComments 
      Caption         =   "Invoice Query Comments && Attachments"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4830
      Left            =   120
      TabIndex        =   40
      Top             =   4695
      Width           =   14205
      Begin VB.CheckBox chkDoNotMove 
         Alignment       =   1  'Right Justify
         Caption         =   "Do Not Re-assign Query"
         Height          =   240
         Left            =   7935
         TabIndex        =   59
         Top             =   1485
         Width           =   2025
      End
      Begin VB.CommandButton cmdScan 
         Caption         =   "Scan"
         Height          =   255
         Left            =   10095
         TabIndex        =   22
         Top             =   960
         Width           =   990
      End
      Begin VB.CommandButton cmdAttach 
         Caption         =   "Attach"
         Height          =   255
         Left            =   11085
         TabIndex        =   23
         Top             =   960
         Width           =   990
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   255
         Left            =   12060
         TabIndex        =   24
         Top             =   960
         Width           =   990
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "New Comment"
         Height          =   315
         Left            =   10080
         TabIndex        =   26
         Top             =   1425
         Width           =   1935
      End
      Begin VB.CommandButton cmdAdd 
         BackColor       =   &H0000C000&
         Caption         =   "Save Comment"
         Height          =   315
         Left            =   12120
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   1425
         Width           =   1920
      End
      Begin VB.TextBox txtQueryNo 
         Height          =   735
         Left            =   3765
         TabIndex        =   42
         Top             =   3135
         Visible         =   0   'False
         Width           =   1350
      End
      Begin VB.CommandButton cmdView 
         Caption         =   "View"
         Height          =   255
         Left            =   13035
         TabIndex        =   25
         Top             =   960
         Width           =   990
      End
      Begin VB.TextBox txtComment 
         Height          =   495
         Left            =   1365
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   20
         Top             =   345
         Width           =   12675
      End
      Begin VB.TextBox txtAttach 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   21
         Top             =   930
         Width           =   12690
      End
      Begin MSFlexGridLib.MSFlexGrid grd1 
         Height          =   2760
         Left            =   150
         TabIndex        =   28
         Top             =   1935
         Width           =   13920
         _ExtentX        =   24553
         _ExtentY        =   4868
         _Version        =   393216
         ScrollBars      =   2
         SelectionMode   =   1
      End
      Begin VB.Label Label4 
         Caption         =   "Attachment:"
         Height          =   330
         Left            =   135
         TabIndex        =   43
         Top             =   960
         Width           =   2895
      End
      Begin VB.Label Label3 
         Caption         =   "Comment:"
         Height          =   180
         Left            =   135
         TabIndex        =   41
         Top             =   390
         Width           =   1395
      End
   End
   Begin VB.Frame fraInvoice 
      Caption         =   "Supplier"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2325
      Left            =   7290
      TabIndex        =   36
      Top             =   120
      Width           =   7035
      Begin VB.ComboBox cboSupplier 
         Height          =   315
         Left            =   1365
         Style           =   2  'Dropdown List
         TabIndex        =   58
         Top             =   345
         Width           =   1950
      End
      Begin VB.TextBox txtInvoiceValue 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   11
         Top             =   1470
         Width           =   1935
      End
      Begin VB.TextBox txtInvoiceNo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   9
         Top             =   720
         Width           =   1935
      End
      Begin MSComCtl2.DTPicker dtpInvDate 
         Height          =   315
         Left            =   4935
         TabIndex        =   12
         Top             =   345
         Width           =   1950
         _ExtentX        =   3440
         _ExtentY        =   556
         _Version        =   393216
         Format          =   151322625
         CurrentDate     =   43115
      End
      Begin MSComCtl2.DTPicker dtpDelDate 
         Height          =   315
         Left            =   4935
         TabIndex        =   13
         Top             =   720
         Width           =   1950
         _ExtentX        =   3440
         _ExtentY        =   556
         _Version        =   393216
         Format          =   151322625
         CurrentDate     =   43115
      End
      Begin VB.TextBox txtAdvice 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   10
         Top             =   1095
         Width           =   1935
      End
      Begin MSComCtl2.DTPicker dtpRecDate 
         Height          =   315
         Left            =   4935
         TabIndex        =   14
         Top             =   1095
         Width           =   1950
         _ExtentX        =   3440
         _ExtentY        =   556
         _Version        =   393216
         Format          =   151322625
         CurrentDate     =   43115
      End
      Begin VB.Label lblQuery 
         Caption         =   "Inv. Net Value:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   14
         Left            =   135
         TabIndex        =   51
         Top             =   1515
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Invoice No:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   13
         Left            =   135
         TabIndex        =   50
         Top             =   765
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Supplier:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   11
         Left            =   135
         TabIndex        =   47
         Top             =   390
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Recieved Date:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   9
         Left            =   3705
         TabIndex        =   45
         Top             =   1140
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Invoice Date:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   7
         Left            =   3705
         TabIndex        =   39
         Top             =   390
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Delivery Date:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   6
         Left            =   3705
         TabIndex        =   38
         Top             =   765
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Advice Note:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   5
         Left            =   135
         TabIndex        =   37
         Top             =   1140
         Width           =   1185
      End
   End
   Begin VB.Frame fraCallOff 
      Caption         =   "Call-Off"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2325
      Left            =   3705
      TabIndex        =   33
      Top             =   120
      Width           =   3465
      Begin VB.TextBox txtCustomer 
         Height          =   315
         Left            =   1365
         TabIndex        =   6
         Top             =   345
         Width           =   1935
      End
      Begin VB.TextBox txtSuffix 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   8
         Top             =   1095
         Width           =   1935
      End
      Begin VB.TextBox txtCallOff 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   7
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label lblQuery 
         Caption         =   "Customer:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   10
         Left            =   135
         TabIndex        =   46
         Top             =   390
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Line:"
         Height          =   240
         Index           =   4
         Left            =   135
         TabIndex        =   35
         Top             =   1140
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Number:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   3
         Left            =   135
         TabIndex        =   34
         Top             =   765
         Width           =   1185
      End
   End
   Begin VB.Frame fraOrder 
      Caption         =   "Order"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2325
      Left            =   120
      TabIndex        =   29
      Top             =   120
      Width           =   3465
      Begin VB.ComboBox cboAdmin 
         Height          =   315
         Left            =   1365
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1845
         Width           =   1935
      End
      Begin VB.CommandButton cmdOrderSearch 
         Caption         =   "?"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3000
         TabIndex        =   1
         Top             =   375
         Width           =   270
      End
      Begin VB.ComboBox cboSalesperson 
         Height          =   315
         Left            =   1365
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1470
         Width           =   1935
      End
      Begin VB.TextBox txtRev 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   3
         Top             =   1095
         Width           =   1935
      End
      Begin VB.TextBox txtLine 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   2
         Top             =   720
         Width           =   1935
      End
      Begin VB.TextBox txtOrder 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1365
         TabIndex        =   0
         Top             =   345
         Width           =   1935
      End
      Begin VB.Label lblQuery 
         Caption         =   "Administrator:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   12
         Left            =   120
         TabIndex        =   48
         Top             =   1890
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Salesperson:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   8
         Left            =   120
         TabIndex        =   44
         Top             =   1515
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Revision:"
         Height          =   240
         Index           =   2
         Left            =   135
         TabIndex        =   32
         Top             =   1140
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Line:"
         Height          =   255
         Index           =   1
         Left            =   135
         TabIndex        =   31
         Top             =   765
         Width           =   1185
      End
      Begin VB.Label lblQuery 
         Caption         =   "Number:"
         ForeColor       =   &H000000FF&
         Height          =   240
         Index           =   0
         Left            =   135
         TabIndex        =   30
         Top             =   390
         Width           =   1185
      End
   End
End
Attribute VB_Name = "frmQueries"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim DelDateChange As Boolean
Dim InvDateChange As Boolean
Dim RecDateChange As Boolean

Dim DisplayHeaderSaveMessage As Boolean

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Public Sub ScanItSaveIt(ByRef WorkPath As String, ByVal WorkAdvice As String, ByVal CheckPath As String, ByVal CheckAdvice As String)
On Error GoTo CheckError

'Dim MyFlag As Boolean
'Dim MyResponse As Integer
'Dim JPGSearch As String
'Dim TempVouchNo As String
'Dim VouchNo As String
'
'MyFlag = False

MsgBox "Please put an invoice in the scanner and click OK.", vbInformation, "Please note...."

Screen.MousePointer = 11
DoEvents

Call ScanUsingWIA(WorkPath, WorkAdvice, CheckPath, CheckAdvice)
DoEvents
    
'MsgBox "SCAN SUCCESSFUL!" & Chr(10) & Chr(10) & "Advice note " & WorkAdvice & " was successfully scanned.", vbInformation, "Please note...."

Exit Sub

CheckError:

MsgBox ERR & " - " & ERR.Description

End Sub

Public Sub ScanUsingWIA(ByRef TempFilePath As String, ByVal TempAdviceNote As String, ByVal CheckFilePath As String, ByVal CheckAdviceNote As String)

Dim CommonDialog As Object
Dim Device As Object
Dim ImageProcess As Object
Dim Image As Object
Dim ScanAnotherPage As Boolean
Dim PageNo As Integer
Dim wrkFilePath As String

ScanAnotherPage = False
PageNo = 1
frmQueries.cmdScan.Enabled = False
DoEvents

Set CommonDialog = CreateObject("WIA.CommonDialog")
Set Device = CommonDialog.ShowSelectDevice(ScannerDeviceType)
Set ImageProcess = CreateObject("WIA.ImageProcess")

ImageProcess.Filters.Add ImageProcess.FilterInfos("Convert").FilterID
ImageProcess.Filters(ImageProcess.Filters.Count).Properties("FormatID").value = "{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}" 'JPG "{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}" 'BMP
ImageProcess.Filters(ImageProcess.Filters.Count).Properties("Quality").value = 50
DoEvents

ScanPageStartsHere:

Device.Items(1).Properties("Current Intent").value = 2
DoEvents

Set Image = CommonDialog.ShowTransfer(Device.Items(1), , True)
DoEvents

Set Image = ImageProcess.Apply(Image)
DoEvents

                'SCAN ANOTHER PAGE?
                If ScanAnotherPage = False Then
                    Response = MsgBox("ADD ANOTHER PAGE?" & Chr(10) & Chr(10) & "If you would like to scan another page to this query place it on the scanner now and click Yes.", vbQuestion + vbYesNo, "Please note....")
                    If Response = vbYes Then
                    ScanAnotherPage = True
                    Else
                        ScanAnotherPage = False
                    End If
                    'ADD PAGE NUMBER TO FILE NAME
                    If ScanAnotherPage = True Or PageNo <> 1 Then
                    wrkFilePath = TempFilePath
                    wrkFilePath = Replace(wrkFilePath, ".jpg", "")
                        If Right(wrkFilePath, 1) = "]" Then
                        wrkFilePath = Left(wrkFilePath, InStr(1, wrkFilePath, "[") - 1)
                        End If
                    wrkFilePath = wrkFilePath & "[" & PageNo & "].jpg"
                    'debug.print wrkFilePath
                    TempFilePath = wrkFilePath
                    PageNo = PageNo + 1
                    DoEvents
                    End If
                End If

'debug.print TempFilePath

        
        
        'debug.print CheckFilePath
        'debug.print CheckAdviceNote


        Dim TestingPath As String
        Dim TestingName As String


        TestingPath = Replace(TempFilePath, "\" & TempAdviceNote & ".jpg", "")

        If TestingPath <> CheckFilePath Then
        MsgBox "SCAN FILE PATH ERROR!" & Chr(10) & Chr(10) & "There has been an error saving the scan to the correct place, please let IT have the following information:" & Chr(10) & Chr(10) & "ACTUAL: " & TempFilePath & Chr(10) & "CHECK: " & CheckFilePath, vbCritical, "Please note...."
        End If



Image.SaveFile TempFilePath
DoEvents

                'LOOP BACK TO START SCANNING ANOTHER PAGE
                If ScanAnotherPage = True Then
                ScanAnotherPage = False
                GoTo ScanPageStartsHere
                Else
                    If PageNo <> 1 Then
                    wrkFilePath = TempFilePath
                    wrkFilePath = Replace(wrkFilePath, ".jpg", "")
                        If Right(wrkFilePath, 1) = "]" Then
                        wrkFilePath = Left(wrkFilePath, InStr(1, wrkFilePath, "["))
                        End If
                        
                    wrkFilePath = Replace(wrkFilePath, "\" & TempAdviceNote & "[", "")
                    
                    'debug.print wrkFilePath
                    TempFilePath = wrkFilePath
                    DoEvents
                    
                    End If
                End If

Set CommonDialog = Nothing
Set Device = Nothing
Set ImageProcess = Nothing

frmQueries.cmdScan.Enabled = True
DoEvents

End Sub

Private Sub cboSupplier_Click()

cboSupplier.Width = 1950
DoEvents

End Sub

Private Sub cboSupplier_DropDown()

cboSupplier.Width = 5000
DoEvents

End Sub

Private Sub cboSupplier_LostFocus()

cboSupplier.Width = 1950
DoEvents

End Sub

Private Sub cboSupplier_Scroll()

cboSupplier.Width = 5000
DoEvents

End Sub

Private Sub cboType_Click()

Dim rsReasons As ADODB.Recordset

If cboType = "Missing Call Off" Or cboType = "Credit Note" Then
lblQuery(3).ForeColor = vbBlack
Else
    lblQuery(3).ForeColor = vbRed
End If
DoEvents

'RESOLUTIONS
Set rsReasons = New ADODB.Recordset
Set rsReasons.ActiveConnection = TMBInvConnection
qsql = "SELECT DISTINCT Reason FROM invoice_query_reasons"
qsql = qsql & " WHERE Type = '" & cboType & "'"
rsReasons.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboResolution.Clear
DoEvents

Do While Not rsReasons.EOF
    cboResolution.AddItem Trim(rsReasons!reason)
rsReasons.MoveNext
Loop
DoEvents

'cboResolution.AddItem "POSTPONED - AWAITING CREDIT"
cboResolution.AddItem "Awaiting Full Credit" '"AWAITING FULL CREDIT"
cboResolution.AddItem "Awaiting Part Credit (e.g. Overcharges)" '"AWAITING PART CREDIT (E.G. OVERCHARGES)"
cboResolution.AddItem "Credit Received"
DoEvents

rsReasons.Close
DoEvents

End Sub

Private Sub cmdAdd_Click()

Dim rsCheckControl As ADODB.Recordset
Dim rsSaveComment As ADODB.Recordset
Dim WorkQueryNo As Long

If txtQueryNo = "NEW" Then
DisplayHeaderSaveMessage = False
Call cmdSaveHeader_Click
If OK = False Then Exit Sub
DisplayHeaderSaveMessage = True
End If

Set rsCheckControl = New ADODB.Recordset
Set rsCheckControl.ActiveConnection = TMBInvConnection
qsql = "SELECT QueryControl FROM invoice_query_head"
qsql = qsql & " WHERE Branch = '" & txtBranch & "'"
qsql = qsql & " AND QueryNo = '" & txtQueryNo & "'"
rsCheckControl.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If Trim(rsCheckControl!QueryControl) = "H" Then
    DisplayHeaderSaveMessage = False
    Call cmdSaveHeader_Click
    If OK = False Then Exit Sub
    DisplayHeaderSaveMessage = True
End If
DoEvents

SkipCheckControl:

If Trim(txtComment) = "" Or Len(Trim(txtComment)) <= 10 Then
MsgBox "COMMENT ERROR!" & Chr(10) & Chr(10) & "You must enter at least 10 characters in the comments before you can add this query.", vbExclamation, "Please note...."
txtComment.SetFocus
Exit Sub
End If

'SAVE COMMENT
Set rsSaveComment = New ADODB.Recordset
Set rsSaveComment.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM invoice_query_line"
qsql = qsql & " WHERE Branch = '" & txtBranch & "'"
qsql = qsql & " AND QueryNo = '" & txtQueryNo & "'"
rsSaveComment.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

With rsSaveComment
    .AddNew
    !branch = txtBranch
    !QueryNo = txtQueryNo
    !Comment = Trim(txtComment)
    !Attachment = txtAttach
    !CreatedDate = Now
    !CreatedBy = DBUser
    !ModifiedDate = Now
    !ModifiedBy = DBUser
    .Update
    DoEvents
End With 'rsSaveComment

MsgBox "COMMENT SAVED!" & Chr(10) & Chr(10) & "Query number " & txtQueryNo & " has been saved successfully.", vbInformation, "Please note...."

Unload Me
DoEvents

End Sub

Private Sub cmdAttach_Click()

Dim TempAttachment As String
Dim CopyFrom As String
Dim CopyTo As String
'Dim NewAttachPath As String
Dim HQFine As Boolean
Dim BranchFine As Boolean

Dim WorkName As String
Dim WorkPath As String
'Dim WorkHQPath As String
Dim WorkExtension As String
Dim WhichChar As Integer

Dim AdviceNote As String
Dim NewAdviceNote As String
Dim SuggestedPath As String

If Trim(txtAdvice) = "" Then
MsgBox "ADVICE NOTE ERROR!" & Chr(10) & Chr(10) & "You must enter an advice note before you can add a document.", vbExclamation, "Please note...."
txtAdvice.SetFocus
Exit Sub
End If

CommonDialogAttach.FileName = ""
CommonDialogAttach.CancelError = False
CommonDialogAttach.Flags = cdlOFNHideReadOnly
CommonDialogAttach.Filter = "All Files (*.*)"
CommonDialogAttach.ShowOpen
DoEvents

Screen.MousePointer = 11
DoEvents

If Len(Trim(CommonDialogAttach.FileName)) = 0 Then
Exit Sub
Else
    AdviceNote = Replace(Replace(Replace(txtAdvice, "/", "_"), "\", "_"), "'", "")
    WorkName = Trim(CommonDialogAttach.FileTitle)
    DoEvents
    
    For WhichChar = Len(WorkName) To 1 Step -1
        WorkExtension = Mid(WorkName, WhichChar, 1) & WorkExtension
        If Mid(WorkName, WhichChar, 1) = "." Then Exit For
    Next WhichChar
    DoEvents
    
    WorkName = Replace(WorkName, WorkExtension, "")
    WorkName = WorkName & "_" & Format(Now, "YYYYMMDDHHMMSS")
    WorkName = WorkName & WorkExtension
    DoEvents
    
    WorkPath = "\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName & "\" & AdviceNote & "\" & WorkName
    DoEvents
End If
DoEvents

If Len(WorkName) <> 0 Then
'HEAD OFFICE COPY
CopyFrom = Trim(CommonDialogAttach.FileName)
CopyTo = WorkPath
    
    'BRANCH FOLDER
    If Len(Trim(Dir("\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName, vbDirectory))) = 0 Then
    MkDir ("\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName)
    DoEvents
    End If
    
    'ADVICE NOTE FOLDER FOLDER
    If Len(Trim(Dir("\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName & "\" & AdviceNote, vbDirectory))) = 0 Then
    MkDir ("\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName & "\" & AdviceNote)
    DoEvents
    End If
    
FileCopy CopyFrom, CopyTo
DoEvents
End If

txtAttach = WorkPath
DoEvents

Screen.MousePointer = 1
DoEvents
        
End Sub

Private Sub cmdClear_Click()

txtComment = ""
txtAttach = ""
cmdAdd.Enabled = True
txtComment.SetFocus
chkDoNotMove.value = 0
DoEvents

End Sub

Private Sub cmdDelete_Click()

If Trim(txtAttach) = "" Then Exit Sub

Response = MsgBox("DELETE ATTACHMENT?" & Chr(10) & Chr(10) & "Are you sure you want to delete this attachment?", vbQuestion + vbYesNo, "Please note....")
If Response = vbNo Then Exit Sub

If Len(Trim(Dir(txtAttach))) <> 0 Then
Kill (txtAttach)
txtAttach = ""
DoEvents
End If

End Sub

Private Sub cmdSave_Click()

End Sub

Private Sub cmdOrderSearch_Click()
On Error GoTo CheckError

Dim rsOrderSearch As ADODB.Recordset
Dim rsSalespersonSearch As ADODB.Recordset
Dim rsTwinSearch As ADODB.Recordset
Dim rsSupplierSearch As ADODB.Recordset
Dim WhichListIndex As Long

If Trim(txtOrder) = "" Then Exit Sub

Set rsOrderSearch = New ADODB.Recordset
Set rsOrderSearch.ActiveConnection = TMBInvConnection
qsql = "SELECT salesperson1, customer, Supplier, AdminTwin FROM sop_header"
qsql = qsql & " WHERE orderno = '" & txtOrder & "'"
rsOrderSearch.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If rsOrderSearch.EOF And rsOrderSearch.BOF Then
MsgBox "ORDER ERROR!" & Chr(10) & Chr(10) & "Cannot find an order record for " & txtOrder & ".", vbInformation, "Please note...."
Exit Sub
Else
    Response = MsgBox("ORDER FOUND!" & Chr(10) & Chr(10) & "Would you like to update the salesperson, administrator, supplier and customer from the order?", vbQuestion + vbYesNo, "Please note....")
    If Response = vbYes Then
    'frmQueries.txtOrder = Trim(rsOrderSearch!Orderno)
    'frmQueries.txtLine = Trim(txtLine)
    'frmQueries.txtRev = Trim(txtRev)
    
    'SALESPERSON
    Set rsSalespersonSearch = New ADODB.Recordset
    Set rsSalespersonSearch.ActiveConnection = TMBConnection
    If Left(txtOrder, 2) = "CL" Then
    qsql = "SELECT SLPRSNID, ADDRESS3, EMPLOYID AS VENDORID FROM RM00301"
    Else
        qsql = "SELECT SLPRSNID, ADDRESS3, VENDORID FROM RM00301"
    End If
    qsql = qsql & " WHERE SLPRSNID = '" & Trim(llun(rsOrderSearch!Salesperson1)) & "'"
    rsSalespersonSearch.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    frmQueries.cboSalesperson.ListIndex = -1
    For WhichListIndex = 0 To frmQueries.cboSalesperson.ListCount - 1
        If Right(frmQueries.cboSalesperson.List(WhichListIndex), 3) = Trim(llun(rsOrderSearch!Salesperson1)) Then
        frmQueries.cboSalesperson.ListIndex = WhichListIndex
        Exit For
        End If
    Next WhichListIndex
    'frmQueries.cboSalesperson = Trim(llun(rsOrderSearch!Salesperson1))
    
    If frmQueries.cboSalesperson.ListIndex < 0 Then
    frmQueries.cboSalesperson.AddItem Trim(llun(rsSalespersonSearch!ADDRESS3)) & " - " & Trim(llun(rsSalespersonSearch!SLPRSNID))
    frmQueries.cboSalesperson = Trim(llun(rsSalespersonSearch!ADDRESS3)) & " - " & Trim(llun(rsSalespersonSearch!SLPRSNID))
    DoEvents
    End If
    
    
    'ADMINISTRATOR
    'Now taken from the order header
'    Set rsTwinSearch = New ADODB.Recordset
'    Set rsTwinSearch.ActiveConnection = TMBConnection
'    qsql = "SELECT SLPRSNID, ADDRESS3 FROM RM00301"
'    qsql = qsql & " WHERE SLPRSNID = '" & Trim(llun(rsSalespersonSearch!vendorID)) & "'"
'    rsTwinSearch.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
'    DoEvents
    
    frmQueries.cboAdmin.ListIndex = -1
    For WhichListIndex = 0 To frmQueries.cboAdmin.ListCount - 1
        If Right(frmQueries.cboAdmin.List(WhichListIndex), 3) = Trim(llun(rsOrderSearch!AdminTwin)) Then
        frmQueries.cboAdmin.ListIndex = WhichListIndex
        Exit For
        End If
    Next WhichListIndex
    
    If frmQueries.cboAdmin.ListIndex < 0 Then
    frmQueries.cboAdmin.AddItem Trim(llun(rsTwinSearch!ADDRESS3)) & " - " & Trim(llun(rsTwinSearch!SLPRSNID))
    frmQueries.cboAdmin = Trim(llun(rsTwinSearch!ADDRESS3)) & " - " & Trim(llun(rsTwinSearch!SLPRSNID))
    DoEvents
    End If
    
    'frmQueries.txtCallOff = Trim(txtCallOff)
    'frmQueries.txtSuffix = Trim(txtSuffix)
    'frmQueries.txtAdvice = Trim(QueryAdvice)
    'frmQueries.dtpDelDate.value = Trim(QueryDelDate)
    'frmQueries.dtpInvDate.value = Trim(QueryInvDate)
    'frmQueries.dtpRecDate.value = Format(Now, "DD/MM/YYYY")
    frmQueries.txtCustomer = Trim(llun(rsOrderSearch!customer))
    
    
    'SUPPLIER
    If Trim(llun(rsOrderSearch!Supplier)) <> "" Then
        frmQueries.cboSupplier.ListIndex = -1
        For WhichListIndex = 0 To frmQueries.cboSupplier.ListCount - 1
            'debug.print Right(frmQueries.cboSupplier.List(WhichListIndex), 10)
            If Right(frmQueries.cboSupplier.List(WhichListIndex), 10) = Trim(llun(rsOrderSearch!Supplier)) Then
            frmQueries.cboSupplier.ListIndex = WhichListIndex
            Exit For
            End If
        Next WhichListIndex
    Else
        frmQueries.cboSupplier.ListIndex = -1
    End If
    DoEvents
    
    If frmQueries.cboSupplier.ListIndex = -1 Then
    frmQueries.cboSupplier.AddItem Trim(llun(rsOrderSearch!Supplier))
    frmQueries.cboSupplier.ListIndex = frmQueries.cboSupplier.ListCount - 1
    frmQueries.cboSupplier.Enabled = True
    MsgBox "RESELECT SUPPLIER NOW!"
    End If
    DoEvents
    'frmQueries.cboSupplier = Trim(llun(rsOrderSearch!Supplier))
    
    
    
    End If
End If
DoEvents

Exit Sub

CheckError:

If ERR = 383 Then
ERR.Clear
frmQueries.cboSalesperson.AddItem Trim(llun(rsOrderSearch!Salesperson1))
frmQueries.cboSalesperson = Trim(llun(rsOrderSearch!Salesperson1))
Resume Next
Else
    MsgBox ERR & " - " & ERR.Description
End If

End Sub

Private Sub cmdReopen_Click()

txtComment.Text = ""
txtAttach.Text = ""
cboResolution.Enabled = True
cboResolution.ListIndex = -1
DoEvents

End Sub

Private Sub cmdScan_Click()

Dim AdviceNote As String
Dim NewAdviceNote As String
Dim SuggestedPath As String
Dim Wang As Double

If Trim(txtAdvice) = "" Then
MsgBox "ADVICE NOTE ERROR!" & Chr(10) & Chr(10) & "You must enter an advice note before you can add a document.", vbExclamation, "Please note...."
txtAdvice.SetFocus
Exit Sub
End If

Screen.MousePointer = 11
DoEvents

AdviceNote = Replace(Replace(Replace(txtAdvice, "/", "_"), "\", "_"), "'", "")
NewAdviceNote = AdviceNote & "_" & Format(Now, "YYYYMMDDHHMMSS")
DoEvents

SuggestedPath = "\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName & "\" & AdviceNote & "\" & NewAdviceNote & ".jpg"
DoEvents

If Dir(SuggestedPath) <> "" Then
Response = MsgBox("ADVICE NOTE ERROR!" & Chr(10) & Chr(10) & "This advice note number has already been scanned to a query and therefore cannot be scanned again" & Chr(10) & Chr(10) & "Would you like to view the image?", vbYesNo + vbQuestion, "Please note....")
    If Response = vbYes Then
    Wang = Shell("C:\Program Files\Internet Explorer\iexplore.exe " & SuggestedPath, vbMaximizedFocus)
    End If
Exit Sub
End If
DoEvents

'BRANCH FOLDER
If Len(Trim(Dir("\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName, vbDirectory))) = 0 Then
MkDir ("\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName)
DoEvents
End If

'ADVICE NOTE FOLDER FOLDER
If Len(Trim(Dir("\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName & "\" & AdviceNote, vbDirectory))) = 0 Then
MkDir ("\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName & "\" & AdviceNote)
DoEvents
End If

Call ScanItSaveIt(SuggestedPath, NewAdviceNote, "\\tmavdfslgx.file.core.windows.net\tmfileshares\Invoice Attachments\TMB\" & gstrBranchName & "\" & AdviceNote, AdviceNote)
DoEvents

txtAttach = SuggestedPath
DoEvents

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub cmdView_Click()

If txtAttach <> "" Then
    If Right(txtAttach, 4) = ".jpg" Then
    ShellExecute 0&, vbNullString, txtAttach, vbNullString, vbNullString, 3
    Else
        ShellExecute 0&, vbNullString, txtAttach, vbNullString, vbNullString, 3
        'ShellExecute 0&, vbNullString, txtAttach, vbNullString, vbNullString, 1
    End If
DoEvents
End If

End Sub

Private Sub dtpDelDate_Change()

DelDateChange = True
DoEvents

End Sub

Private Sub dtpInvDate_Change()

InvDateChange = True
DoEvents

End Sub

Private Sub dtpRecDate_Change()

RecDateChange = True
DoEvents

End Sub

Private Sub Form_Activate()

Dim rsQueries As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long

'ORDER BOXES
If Trim(txtOrder) = "" Then
txtOrder.Enabled = True
Else
    txtOrder.Enabled = False
End If
If Trim(txtLine) = "" Then
txtLine.Enabled = True
Else
    txtLine.Enabled = False
End If
If Trim(txtRev) = "" Then
txtRev.Enabled = True
Else
    txtRev.Enabled = False
End If
DoEvents

'CALL OFF BOXES
If Trim(txtCustomer) = "" Then
txtCustomer.Enabled = True
Else
    txtCustomer.Enabled = False
End If
If Trim(txtCallOff) = "" Then
txtCallOff.Enabled = True
Else
    txtCallOff.Enabled = False
End If
If Trim(txtSuffix) = "" Then
txtSuffix.Enabled = True
Else
    txtSuffix.Enabled = False
End If
DoEvents

'INVOICE BOXES
If Trim(cboSupplier) = "" Then
cboSupplier.Enabled = True
Else
    If Left(Right(cboSupplier, 13), 3) = " - " Then
    cboSupplier.Enabled = False
    Else
        cboSupplier.Enabled = True
    End If
End If
If Trim(txtInvoiceNo) = "" Then
txtInvoiceNo.Enabled = True
Else
    txtInvoiceNo.Enabled = False
End If
If Trim(txtAdvice) = "" Then
txtAdvice.Enabled = True
Else
    txtAdvice.Enabled = False
End If
If Trim(txtInvoiceValue) = "" Or Trim(txtInvoiceValue) = 0 Then
txtInvoiceValue.Enabled = True
Else
    txtInvoiceValue.Enabled = False
End If

'If Trim(txtDelDate) = "" Then
dtpDelDate.Enabled = True
'Else
'    txtDelDate.Enabled = False
'End If
'If Trim(txtInvDate) = "" Then
dtpInvDate.Enabled = True
'Else
'    txtInvDate.Enabled = False
'End If
'If Trim(txtRecDate) = "" Then
dtpRecDate.Enabled = True
'Else
'    txtRecDate.Enabled = False
'End If
DoEvents

'QUERIES
If Trim(txtQueryNo) = "NEW" Then GoTo NoNeedForLines

Set rsQueries = New ADODB.Recordset
Set rsQueries.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM invoice_query_head"
qsql = qsql & " WHERE QueryNo = '" & txtQueryNo & "'"
'NOT SURE THIS IS NEEDED AS THE QUERY NUMBER IS UNIQUE ACROSS ALL BRANCHES
'If frmQueryEnq.cboBranch <> "All" Then
'qsql = qsql & " AND Branch = '" & Right(frmQueryEnq.cboBranch, 2) & "'"
'End If
rsQueries.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

If Trim(llun(rsQueries!Type)) <> "" Then cboType = Trim(rsQueries!Type)
If Trim(llun(rsQueries!Resolution)) <> "" Then cboResolution = Trim(rsQueries!Resolution)
DoEvents

Set rsQueries = New ADODB.Recordset
Set rsQueries.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM invoice_query_line"
qsql = qsql & " WHERE QueryNo = '" & txtQueryNo & "'"
'NOT SURE THIS IS NEEDED AS THE QUERY NUMBER IS UNIQUE ACROSS ALL BRANCHES
'If frmQueryEnq.cboBranch <> "All" Then
'qsql = qsql & " AND Branch = '" & Right(frmQueryEnq.cboBranch, 2) & "'"
'End If
qsql = qsql & " ORDER BY CreatedDate DESC"
rsQueries.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

Do While Not rsQueries.EOF
    grd1.Rows = grd1.Rows + 1
    WhichCol = 0
    grd1.TextMatrix(grd1.Rows - 1, WhichCol) = Trim(llun(rsQueries!Comment))
    WhichCol = 1
    grd1.TextMatrix(grd1.Rows - 1, 1) = Trim(llun(rsQueries!Attachment))
    WhichCol = 2
    If Trim(llun(rsQueries!Attachment)) <> "" Then
    grd1.TextMatrix(grd1.Rows - 1, WhichCol) = "Yes"
    'grd1.TextMatrix(grd1.Rows - 1, 1) = Trim(llun(rsQueries!Attachment))
    Else
        grd1.TextMatrix(grd1.Rows - 1, WhichCol) = "No"
    End If
    WhichCol = 3
    grd1.TextMatrix(grd1.Rows - 1, WhichCol) = Format(rsQueries!CreatedDate, "DD/MM/YYYY")
    WhichCol = 4
    grd1.TextMatrix(grd1.Rows - 1, WhichCol) = Trim(llun(rsQueries!CreatedBy))
    WhichCol = 5
    grd1.TextMatrix(grd1.Rows - 1, WhichCol) = Format(rsQueries!CreatedDate, "DD/MM/YYYY")
    WhichCol = 6
    grd1.TextMatrix(grd1.Rows - 1, WhichCol) = Trim(llun(rsQueries!CreatedBy))
    
    DoEvents
rsQueries.MoveNext
Loop

If grd1.Rows > 1 Then
grd1.Row = 1
End If

NoNeedForLines:

If txtQueryNo <> "NEW" Then
cboType.Enabled = False
cmdOrderSearch.Enabled = False
cmdReopen.Enabled = True
Else
    cboType.Enabled = True
    cmdOrderSearch.Enabled = True
    cmdReopen.Enabled = False
End If

If DBUser = "JTS" Or DBUser = "RXB" Or DBUser = "REP" Or DBUser = "AXM" Or DBUser = "CZS" Then
Else
    If HQVersion = True Then
        If cboResolution <> "" Then
        cboResolution.Enabled = False
        cmdReopen.Enabled = True
        Else
            cboResolution.Enabled = True
            cmdReopen.Enabled = False
        End If
    End If
End If

Me.Caption = "Invoice Query - " & Trim(txtQueryNo)
DoEvents

If Trim(txtBranch) = "" Then
MsgBox "BRANCH ERROR!" & Chr(10) & Chr(10) & "There is a problem with the branch selected for this query, please speak to IT immediately.", vbCritical, "Please note...."
Unload Me
Exit Sub
End If

End Sub

Private Sub Form_Load()

Dim rsSalesperson As ADODB.Recordset
Dim rsAdmin As ADODB.Recordset
Dim rsTypes As ADODB.Recordset
Dim rsQueries As ADODB.Recordset
Dim rsSupplier As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long

DelDateChange = False
InvDateChange = False
RecDateChange = False
DoEvents

DisplayHeaderSaveMessage = True
DoEvents

'SALESPERSON
Set rsSalesperson = New ADODB.Recordset
Set rsSalesperson.ActiveConnection = TMBConnection
qsql = "SELECT DISTINCT SLPRSNID, ADDRESS3 FROM RM00301"
qsql = qsql & " WHERE INACTIVE = 0"
'qsql = qsql & " AND COMPRCNT = 0"
qsql = qsql & " AND ADDRESS3 <> ''"
qsql = qsql & " AND COMMCODE <> '01'"
qsql = qsql & " AND PHONE1 <> 'Y'"
qsql = qsql & " AND PHONE1 <> 'P'"
'    Select Case gstrBranchNumber
'        Case 30
'            qsql = qsql & " AND (SLPRSNID = 'DOH'"
'            qsql = qsql & " OR SLPRSNID = 'PCM')"
'        Case 37
'            qsql = qsql & " AND (SALSTERR = '" & gstrBranchNumber & "'"
'            qsql = qsql & " OR SALSTERR = '17'"
'            qsql = qsql & " OR SALSTERR = '52')"
'        Case 42
'            qsql = qsql & " AND (SALSTERR = '" & gstrBranchNumber & "'"
'            qsql = qsql & " OR SALSTERR = '25'"
'            qsql = qsql & " OR SALSTERR = '29')"
'        Case 44
'            qsql = qsql & " AND (SALSTERR = '" & gstrBranchNumber & "'"
'            qsql = qsql & " OR SALSTERR = '15'"
'            qsql = qsql & " OR SALSTERR = '18')"
'        Case 47
'            qsql = qsql & " AND (SALSTERR = '" & gstrBranchNumber & "'"
'            qsql = qsql & " OR SALSTERR = '21'"
'            qsql = qsql & " OR SALSTERR = '22')"
'        Case 40
'            qsql = qsql & " AND SALSTERR <> '01'"
'        Case Else
'            qsql = qsql & " AND SALSTERR = '" & gstrBranchNumber & "'"
'    End Select
qsql = qsql & " ORDER BY ADDRESS3"
rsSalesperson.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboSalesperson.Clear
DoEvents

Do While Not rsSalesperson.EOF
    cboSalesperson.AddItem Trim(rsSalesperson!ADDRESS3) & " - " & Trim(rsSalesperson!SLPRSNID)
rsSalesperson.MoveNext
Loop
DoEvents

rsSalesperson.Close
DoEvents

'ADMINISTRATOR
Set rsAdmin = New ADODB.Recordset
Set rsAdmin.ActiveConnection = TMBConnection
qsql = "SELECT SLPRSNID, RM00301.ADDRESS3 FROM RM00301"
qsql = qsql & " WHERE INACTIVE = 0"
qsql = qsql & " AND COMPRCNT = 0"
qsql = qsql & " AND (PHONE1 = 'Y'"
qsql = qsql & " OR PHONE1 = 'ISE'"
qsql = qsql & " OR PHONE1 = 'ST')"
qsql = qsql & " AND COMMCODE <> '01'"
'    Select Case gstrBranchNumber
'        Case "12", "14", "17", "21", "31", "37", "47", "52"
'            qsql = qsql & " AND (COMMCODE = '12'"
'            qsql = qsql & " OR COMMCODE = '14'"
'            qsql = qsql & " OR COMMCODE = '17'"
'            qsql = qsql & " OR COMMCODE = '21'"
'            qsql = qsql & " OR COMMCODE = '29'"
'            qsql = qsql & " OR COMMCODE = '31'"
'            qsql = qsql & " OR COMMCODE = '37'"
'            qsql = qsql & " OR COMMCODE = '47'"
'            qsql = qsql & " OR COMMCODE = '52')"
'        Case "15", "25", "29", "30", "42", "51"
'            qsql = qsql & " AND (COMMCODE = '15'"
'            qsql = qsql & " OR COMMCODE = '18'"
'            qsql = qsql & " OR COMMCODE = '25'"
'            qsql = qsql & " OR COMMCODE = '29'"
'            qsql = qsql & " OR COMMCODE = '30'"
'            qsql = qsql & " OR COMMCODE = '42'"
'            qsql = qsql & " OR COMMCODE = '44'"
'            qsql = qsql & " OR COMMCODE = '51')"
'        Case "22", "40", "18"
'            qsql = qsql & " AND (COMMCODE = '22'"
'            qsql = qsql & " OR COMMCODE = '40')"
'        Case "44"
'            qsql = qsql & " AND (COMMCODE = '15'"
'            qsql = qsql & " OR COMMCODE = '18'"
'            qsql = qsql & " OR COMMCODE = '25'"
'            qsql = qsql & " OR COMMCODE = '29'"
'            qsql = qsql & " OR COMMCODE = '30'"
'            qsql = qsql & " OR COMMCODE = '42'"
'            qsql = qsql & " OR COMMCODE = '44'"
'            qsql = qsql & " OR COMMCODE = '51'"
'            qsql = qsql & " OR COMMCODE = '22'"
'            qsql = qsql & " OR COMMCODE = '40')"
'        Case Else
'            qsql = qsql & " AND COMMCODE = '" & gstrBranchNumber & "'"
'    End Select
qsql = qsql & " ORDER BY ADDRESS3"
rsAdmin.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboAdmin.Clear
DoEvents

If rsAdmin.EOF And rsAdmin.BOF Then Exit Sub
    
Do While Not rsAdmin.EOF
    If Trim(llun(rsAdmin!SLPRSNID)) <> "" Then
    cboAdmin.AddItem Trim(rsAdmin!ADDRESS3) & " - " & Trim(rsAdmin!SLPRSNID)
    End If
rsAdmin.MoveNext
Loop
DoEvents

rsAdmin.Close
DoEvents

'SUPPLIER
Set rsSupplier = New ADODB.Recordset
Set rsSupplier.ActiveConnection = TMBConnection
qsql = "SELECT VENDORID, VENDNAME FROM PM00200"
qsql = qsql & " WHERE VENDSTTS <> 0"
qsql = qsql & " AND (VNDCLSID = 'TRADE'"
qsql = qsql & " OR VNDCLSID = 'TRADE H'"
qsql = qsql & " OR VNDCLSID = 'TRADE I'"
qsql = qsql & " OR VNDCLSID = 'TRADE B')"
qsql = qsql & " ORDER BY VENDNAME, VENDORID"
rsSupplier.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboSupplier.Clear
DoEvents

Do While Not rsSupplier.EOF
    cboSupplier.AddItem Trim(rsSupplier!VENDNAME) & " - " & Trim(rsSupplier!vendorID)
rsSupplier.MoveNext
Loop
DoEvents

rsSupplier.Close
DoEvents

'DATES
'dtpDelDate.value = "01/01/1900"
'dtpInvDate.value = "01/01/1900"
'dtpRecDate.value = "01/01/1900"
'DoEvents

'TYPES
Set rsTypes = New ADODB.Recordset
Set rsTypes.ActiveConnection = TMBInvConnection
qsql = "SELECT DISTINCT Type FROM invoice_query_reasons"
rsTypes.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboType.Clear
DoEvents

Do While Not rsTypes.EOF
    cboType.AddItem Trim(rsTypes!Type)
rsTypes.MoveNext
Loop
DoEvents

rsTypes.Close
DoEvents

'RESOLUTIONS
cboResolution.Clear
DoEvents
If DBUser = "JTS" Or DBUser = "RXB" Or DBUser = "REP" Or DBUser = "AXM" Or DBUser = "CZS" Then
cboResolution.Enabled = False
cmdReopen.Enabled = False
Else
    If HQVersion Then
    cboResolution.Enabled = True
    cmdReopen.Enabled = False
    Else
        cboResolution.Enabled = False
        cmdReopen.Enabled = False
    End If
End If

'ESCALATIONS
cboEscalation.Clear
DoEvents
cboEscalation.AddItem "Referred To Customer"
cboEscalation.AddItem "Referred To Supplier"
cboEscalation.AddItem "Referred To Haulier"
cboEscalation.AddItem "Credit Request Raised"
cboEscalation.AddItem "Referred To TM Sales Rep"
cboEscalation.AddItem "Referred To Customer Service Manager"
cboEscalation.AddItem "Referred To National Operations Manager"
cboEscalation.AddItem "Referred To Sales/Cladding Director"
cboEscalation.AddItem "Referred To Managing Director"
DoEvents

'SET AVAILABLE BUTTONS
If DBUser = "JTS" Or DBUser = "RXB" Or DBUser = "REP" Or DBUser = "AXM" Or DBUser = "CZS" Then
cmdScan.Enabled = False
cmdAttach.Enabled = True
'cmdScan.Caption = "Attach"
'cmdScan.Enabled = False
'cmdDelete.Enabled = False
Else
    If HQVersion Then
    cmdScan.Enabled = True
    cmdAttach.Enabled = True
    'cmdScan.Caption = "Scan"
    Else
        cmdScan.Enabled = False
        cmdAttach.Enabled = True
        'cmdScan.Caption = "Attach"
        'cmdScan.Enabled = False
        'cmdDelete.Enabled = False
    End If
End If
DoEvents

grd1.Rows = 2
grd1.FixedRows = 1
grd1.Rows = 1
DoEvents

grd1.Cols = 7
grd1.FixedCols = 0
DoEvents

WhichRow = 0
WhichCol = 0
grd1.ColWidth(WhichCol) = 4000
grd1.ColAlignment(WhichCol) = 1
grd1.TextMatrix(WhichRow, WhichCol) = "Comment"
WhichCol = 1
grd1.ColWidth(WhichCol) = 0
grd1.ColAlignment(WhichCol) = 1
grd1.TextMatrix(WhichRow, WhichCol) = "Attachment"

WhichCol = 2
grd1.ColWidth(WhichCol) = 1000
grd1.ColAlignment(WhichCol) = 1
grd1.TextMatrix(WhichRow, WhichCol) = "Attachment"
WhichCol = 3
grd1.ColWidth(WhichCol) = 1500
grd1.ColAlignment(WhichCol) = 1
grd1.TextMatrix(WhichRow, WhichCol) = "Created Date"
WhichCol = 4
grd1.ColWidth(WhichCol) = 1000
grd1.ColAlignment(WhichCol) = 1
grd1.TextMatrix(WhichRow, WhichCol) = "Created By"
WhichCol = 5
grd1.ColWidth(WhichCol) = 1500
grd1.ColAlignment(WhichCol) = 1
grd1.TextMatrix(WhichRow, WhichCol) = "Modified Date"
WhichCol = 6
grd1.ColWidth(WhichCol) = 1000
grd1.ColAlignment(WhichCol) = 1
grd1.TextMatrix(WhichRow, WhichCol) = "Modified By"

''QUERIES
'If Trim(txtQueryNo) = "NEW" Then GoTo NoNeedForLines
'Set rsQueries = New ADODB.Recordset
'Set rsQueries.ActiveConnection = TMBInvConnection
'qsql = "SELECT * FROM invoice_query_line"
'qsql = qsql & " WHERE Branch = '" & gstrBranchNumber & "'"
'qsql = qsql & " AND QueryNo = '" & txtQueryNo & "'"
'qsql = qsql & " ORDER BY CreatedDate DESC"
'rsQueries.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
'DoEvents
'
'Do While Not rsQueries.EOF
'    grd1.Rows = grd1.Rows + 1
'    grd1.TextMatrix(grd1.Rows - 1, 0) = Trim(llun(rsQueries!Comment))
'    grd1.TextMatrix(grd1.Rows - 1, 0) = Trim(llun(rsQueries!Attachment))
'    DoEvents
'rsQueries.MoveNext
'Loop
'
'NoNeedForLines:

'If DBUser = "SEJ" Then
'txtQueryNo.Visible = True
'txtBranch.Visible = True
'Else
    txtQueryNo.Visible = False
    txtBranch.Visible = False
'End If
DoEvents

End Sub

Private Sub grd1_Click()

txtComment = grd1.TextMatrix(grd1.Row, 0)
txtAttach = grd1.TextMatrix(grd1.Row, 1)
cmdAdd.Enabled = False
DoEvents

End Sub

Private Sub grd1_SelChange()

'txtComment = grd1.TextMatrix(grd1.Row, 0)
'txtAttach = grd1.TextMatrix(grd1.Row, 1)
'DoEvents

End Sub

Private Sub cmdSaveHeader_Click()

Dim rsSaveHeader As ADODB.Recordset
Dim rsGetQueryNo As ADODB.Recordset

OK = False
DoEvents

'ORDER SECTION
If Trim(txtOrder) = "" Then
MsgBox "ORDER NUMBER ERROR!" & Chr(10) & Chr(10) & "You must enter an order number before you can add this query.", vbExclamation, "Please note...."
txtOrder.SetFocus
Exit Sub
End If
If Trim(cboSalesperson) = "" Then
MsgBox "SALESPERSON ERROR!" & Chr(10) & Chr(10) & "You must select a salesperson before you can add this query.", vbExclamation, "Please note...."
cboSalesperson.SetFocus
Exit Sub
End If
If Trim(cboAdmin) = "" Then
MsgBox "ADMINISTRATOR ERROR!" & Chr(10) & Chr(10) & "You must select an administrator before you can add this query.", vbExclamation, "Please note...."
cboAdmin.SetFocus
Exit Sub
End If

'CALL OFF SECTION
If Trim(txtCustomer) = "" Then
MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "You must enter a customer before you can add this query.", vbExclamation, "Please note...."
txtCustomer.SetFocus
Exit Sub
End If
If cboType <> "Missing Call Off" Then
    If Trim(txtCallOff) = "" Then
    MsgBox "CALL OFF ERROR!" & Chr(10) & Chr(10) & "You must enter a call off number before you can add this query.", vbExclamation, "Please note...."
    txtCallOff.SetFocus
    Exit Sub
    End If
End If

'SUPPLIER SECTION
If Trim(cboSupplier) = "" Then
MsgBox "SUPPLIER ERROR!" & Chr(10) & Chr(10) & "You must enter a supplier before you can add this query.", vbExclamation, "Please note...."
cboSupplier.SetFocus
Exit Sub
End If
'debug.print Left(Right(cboSupplier, 13), 3)
If Left(Right(cboSupplier, 13), 3) <> " - " Then
MsgBox "SUPPLIER ERROR!" & Chr(10) & Chr(10) & "You must select a supplier before you can add this query.", vbExclamation, "Please note...."
cboSupplier.SetFocus
Exit Sub
End If
If Trim(txtInvoiceNo) = "" Then
MsgBox "INVOICE NUMBER ERROR!" & Chr(10) & Chr(10) & "You must enter a invoice number before you can add this query.", vbExclamation, "Please note...."
txtInvoiceNo.SetFocus
Exit Sub
End If
If Trim(txtAdvice) = "" Then
MsgBox "ADVICE NOTE ERROR!" & Chr(10) & Chr(10) & "You must enter an advice note before you can add this query.", vbExclamation, "Please note...."
txtAdvice.SetFocus
Exit Sub
End If
If Trim(txtInvoiceValue) = "" Then
MsgBox "INVOICE VALUE ERROR!" & Chr(10) & Chr(10) & "You must enter an invoice value (net) before you can add this query.", vbExclamation, "Please note...."
txtInvoiceValue.SetFocus
Exit Sub
End If

'DATES DEALT WITH BELOW

'TYPE & RESOLUTION
If Trim(cboType) = "" Then
    MsgBox "TYPE ERROR!" & Chr(10) & Chr(10) & "You must select a query type before you can add this query.", vbExclamation, "Please note...."
    cboType.SetFocus
    Exit Sub
End If
If Trim(cboResolution) <> "" And Left(cboResolution, 9) <> "POSTPONED" And Left(cboResolution, 8) <> "Awaiting" Then
    Response = MsgBox("RESOLVED?" & Chr(10) & Chr(10) & "By selecting a resolution you will close this query, are you sure?", vbQuestion + vbYesNo, "Please note....")
    If Response = vbNo Then
        cboResolution.SetFocus
        Exit Sub
    End If
End If

'SAVE QUERY HEADER
Set rsSaveHeader = New ADODB.Recordset
Set rsSaveHeader.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM invoice_query_head"
If Trim(txtQueryNo) = "NEW" Then
qsql = qsql & " WHERE Branch = '" & txtBranch & "'" 'gstrBranchNumber
qsql = qsql & " AND OrderNo = '" & txtOrder & "'"
qsql = qsql & " AND OrderLine = '" & txtLine & "'"
qsql = qsql & " AND OrderRev = '" & txtRev & "'"
qsql = qsql & " AND CoffNo = '" & txtCallOff & "'"
qsql = qsql & " AND CoffSuffix = '" & txtSuffix & "'"
qsql = qsql & " AND SupInvAdvice = '" & txtAdvice & "'"
Else
    qsql = qsql & " WHERE QueryNo = '" & Trim(txtQueryNo) & "'"
End If
rsSaveHeader.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsSaveHeader.EOF And rsSaveHeader.BOF Then
    If DelDateChange = False Then
        Response = MsgBox("DELIVERY DATE WARNING!" & Chr(10) & Chr(10) & "You haven't changed the delivery date, are you sure you want to continue?", vbQuestion + vbYesNo, "Please note....")
        If Response = vbNo Then
            dtpDelDate.SetFocus
            Exit Sub
        End If
    End If
    If InvDateChange = False Then
        Response = MsgBox("INVOICE DATE WARNING!" & Chr(10) & Chr(10) & "You haven't changed the invoice date, are you sure you want to continue?", vbQuestion + vbYesNo, "Please note....")
            If Response = vbNo Then
            dtpInvDate.SetFocus
        Exit Sub
        End If
    End If
    If RecDateChange = False Then
        Response = MsgBox("RECIEVED DATE WARNING!" & Chr(10) & Chr(10) & "You haven't changed the recieved date, are you sure you want to continue?", vbQuestion + vbYesNo, "Please note....")
        If Response = vbNo Then
            dtpRecDate.SetFocus
            Exit Sub
        End If
    End If
    rsSaveHeader.AddNew
    rsSaveHeader!CreatedDate = Now
    rsSaveHeader!CreatedBy = DBUser
End If
DoEvents

With rsSaveHeader
    !branch = txtBranch
    
    'If Me.txtQueryNo <> "NEW" And Me.chkDoNotMove.value <> 0 Then GoTo SkipReassign
    If Me.chkDoNotMove.value <> 0 Then
        If Me.txtQueryNo = "NEW" Then !QueryControl = "H"
        GoTo SkipReassign
    End If
    
    If DBUser = "JTS" Or DBUser = "RXB" Or DBUser = "REP" Or DBUser = "AXM" Or DBUser = "CZS" Then
    !QueryControl = "H"
    Else
        If HQVersion Then
            If cboResolution <> "" Then
            !QueryControl = "H"
            Else
                !QueryControl = "B"
            End If
        Else
            !QueryControl = "H"
        End If
    End If
    
SkipReassign:
    
    !Orderno = txtOrder
    !OrderLine = txtLine
    !OrderRev = txtRev
    !salesperson = Right(cboSalesperson, 3)
    !Administrator = Right(cboAdmin, 3)
    !CoffNo = txtCallOff
    !CoffSuffix = txtSuffix
    !customer = Left(llun(txtCustomer), 50)
    
    If Left(Right(cboSupplier, 13), 3) = " - " Then
    !Supplier = Right(cboSupplier, 10)
    Else
        !Supplier = Left(cboSupplier, 50)
    End If
    
    !SupInvInvoice = Left(Trim(txtInvoiceNo), 50)
    !SupInvAdvice = Left(Trim(txtAdvice), 50)
    !SupInvValue = LlunNo(txtInvoiceValue)
    !SupInvDelDate = Format(dtpDelDate.value, "DD/MM/YYYY")
    !SupInvInvDate = Format(dtpInvDate.value, "DD/MM/YYYY")
    !SupInvRecDate = Format(dtpRecDate.value, "DD/MM/YYYY")
    !Type = cboType
    !Resolution = cboResolution
    !Escalation = cboEscalation
    !Status = txtStatus
        If cboResolution <> "" And Left(cboResolution, 9) <> "POSTPONED" And Left(cboResolution, 8) <> "Awaiting" Then
        !INACTIVE = 1
        Else
            !INACTIVE = 0
        End If
    !ModifiedDate = Now
    !ModifiedBy = DBUser
    .Update
    DoEvents
End With 'rsSaveHeader
DoEvents

rsSaveHeader.Close
DoEvents

'GET QUERY NUMBER
Set rsGetQueryNo = New ADODB.Recordset
Set rsGetQueryNo.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM invoice_query_head"
If Trim(txtQueryNo) = "NEW" Then
qsql = qsql & " WHERE Branch = '" & txtBranch & "'"
qsql = qsql & " AND OrderNo = '" & txtOrder & "'"
qsql = qsql & " AND OrderLine = '" & txtLine & "'"
qsql = qsql & " AND OrderRev = '" & txtRev & "'"
qsql = qsql & " AND CoffNo = '" & txtCallOff & "'"
qsql = qsql & " AND CoffSuffix = '" & txtSuffix & "'"
qsql = qsql & " AND SupInvAdvice = '" & txtAdvice & "'"
Else
    qsql = qsql & " WHERE QueryNo = '" & Trim(txtQueryNo) & "'"
End If
rsGetQueryNo.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsGetQueryNo.EOF And rsGetQueryNo.BOF Then
txtQueryNo = "ERROR"
Else
    txtQueryNo = Trim(llun(rsGetQueryNo!QueryNo))
End If
DoEvents

If Left(cboResolution.Text, 8) = "Awaiting" Then
    Call HoldInvoice(txtAdvice.Text, txtOrder.Text, cboSupplier.Text, txtInvoiceNo.Text)
End If

Me.Caption = Replace(Me.Caption, "NEW", txtQueryNo)
DoEvents

rsGetQueryNo.Close
DoEvents

OK = True
DoEvents

If DisplayHeaderSaveMessage = True Then
MsgBox "QUERY SAVED!" & Chr(10) & Chr(10) & "Query number " & txtQueryNo & " has been saved successfully.", vbInformation, "Please note...."
End If

End Sub

Private Sub txtOrder_LostFocus()

txtOrder = UCase(Trim(txtOrder))
DoEvents

End Sub

