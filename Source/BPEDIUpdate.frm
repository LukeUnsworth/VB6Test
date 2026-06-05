VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form BPEDIUpdate 
   Caption         =   "EDI Update"
   ClientHeight    =   10530
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   15090
   Icon            =   "BPEDIUpdate.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   10530
   ScaleWidth      =   15090
   StartUpPosition =   2  'CenterScreen
   Begin MSFlexGridLib.MSFlexGrid DBGrid2 
      Bindings        =   "BPEDIUpdate.frx":0442
      Height          =   4095
      Left            =   240
      TabIndex        =   4
      Top             =   6120
      Width           =   14535
      _ExtentX        =   25638
      _ExtentY        =   7223
      _Version        =   393216
   End
   Begin MSFlexGridLib.MSFlexGrid DBGrid1 
      Bindings        =   "BPEDIUpdate.frx":0456
      Height          =   4215
      Left            =   240
      TabIndex        =   3
      Top             =   1320
      Width           =   14535
      _ExtentX        =   25638
      _ExtentY        =   7435
      _Version        =   393216
   End
   Begin VB.Data Data2 
      Caption         =   "1"
      Connect         =   "Access 2000;"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   13575
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   5640
      Visible         =   0   'False
      Width           =   1245
   End
   Begin VB.Data Data1 
      Caption         =   "1"
      Connect         =   "Access 2000;"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   375
      Left            =   13575
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   1380
      Visible         =   0   'False
      Width           =   1245
   End
   Begin VB.Label Label3 
      Caption         =   "EDI Inbox Lines"
      Height          =   375
      Left            =   195
      TabIndex        =   2
      Top             =   5805
      Width           =   3705
   End
   Begin VB.Label Label2 
      Caption         =   "EDI Inbox Header"
      Height          =   375
      Left            =   195
      TabIndex        =   1
      Top             =   960
      Width           =   3705
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   $"BPEDIUpdate.frx":046A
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
      Height          =   735
      Left            =   150
      TabIndex        =   0
      Top             =   120
      Width           =   14850
   End
End
Attribute VB_Name = "BPEDIUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Form_Load()

Dim strInvoiceNumber As String

strInvoiceNumber = BPEDIInbox.Grid.TextMatrix(BPEDIInbox.txtUpdateRow, 3)
DoEvents


'BIND HEADER DATA ########################################################################################################################################################################
If DBUser = "SEJ" Then
    If Len(Trim(Dir("C:\Users\SEJ\OneDrive - Taylor Maxwell Group Ltd\Data\LINKTMB.mdb"))) <> 0 Then
    Data1.DatabaseName = "C:\Users\SEJ\OneDrive - Taylor Maxwell Group Ltd\Data\LINKTMB.mdb"
    Else
        If Len(Trim(Dir("D:\OneDrive - Taylor Maxwell Group Ltd\Data\LINKTMB.mdb"))) <> 0 Then
        Data1.DatabaseName = "D:\OneDrive - Taylor Maxwell Group Ltd\Data\LINKTMB.mdb"
        End If
    End If
Else
    Data1.DatabaseName = "C:\BrickInvoicing\LINKTMB.mdb"
End If
DoEvents

Data1.RecordSource = "SELECT * FROM dbo_EDI_in_Invoice_Head WHERE SuppliersInvoiceNumber = '" & strInvoiceNumber & "'"
Data1.RecordsetType = 1 'dbOpenDynaset
Data1.Options = 512 '0
Data1.Refresh
DoEvents

DBGrid1.Refresh
DoEvents
'#########################################################################################################################################################################################

'BIND LINE DATA ##########################################################################################################################################################################
If DBUser = "SEJ" Then
    If Len(Trim(Dir("C:\Users\SEJ\OneDrive - Taylor Maxwell Group Ltd\Data\LINKTMB.mdb"))) <> 0 Then
    Data2.DatabaseName = "C:\Users\SEJ\OneDrive - Taylor Maxwell Group Ltd\Data\LINKTMB.mdb"
    Else
        If Len(Trim(Dir("D:\OneDrive - Taylor Maxwell Group Ltd\Data\LINKTMB.mdb"))) <> 0 Then
        Data2.DatabaseName = "D:\OneDrive - Taylor Maxwell Group Ltd\Data\LINKTMB.mdb"
        End If
    End If
Else
    Data2.DatabaseName = "C:\BrickInvoicing\LINKTMB.mdb"
End If
DoEvents

Data2.RecordSource = "SELECT * FROM dbo_EDI_in_Invoice_Line WHERE SuppliersInvoiceNumber = '" & strInvoiceNumber & "'"
Data2.RecordsetType = 1 'dbOpenDynaset
Data2.Options = 512 '0
Data2.Refresh
DoEvents

DBGrid2.Refresh
DoEvents
'#########################################################################################################################################################################################


End Sub
