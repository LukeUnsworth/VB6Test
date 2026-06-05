VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form DelBPUCPend 
   Caption         =   "Delete pending undercharges"
   ClientHeight    =   5640
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9330
   Icon            =   "DelBPUCPend.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5640
   ScaleWidth      =   9330
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbSupplier 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   120
      Visible         =   0   'False
      Width           =   4575
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete Records"
      Height          =   615
      Left            =   6480
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   4920
      Width           =   1335
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   615
      Left            =   7920
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   4920
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdUCPend 
      Height          =   4215
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   7435
      _Version        =   393216
   End
   Begin VB.Label Label2 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
End
Attribute VB_Name = "DelBPUCPend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btncancel_Click()
Unload DelBPUCPend
End Sub

Private Sub btnDelete_Click()
btnDelete.Enabled = False
For x = 1 To grdUCPend.Rows - 1
    grdUCPend.Row = x
    grdUCPend.Col = 9
    If grdUCPend.Text = "Yes" Then
        grdUCPend.Col = 8
        TSQL = "DELETE FROM dbo_bpucpend WHERE ucno='" + Trim(grdUCPend.Text) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        TSQL = "DELETE FROM dbo_trnlogbp WHERE intinvno='" + Trim(grdUCPend.Text) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    End If
Next x

Unload DelBPUCPend
End Sub

Private Sub cmbSupplier_Click()
'QSQL = "SELECT * FROM dbo_bpucpend WHERE supplier='" + Left(cmbSupplier, 10) + "' ORDER BY ucdate "
qsql = "SELECT * FROM dbo_bpucpend ORDER BY ucdate "
Set rspend = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rspend.BOF And rspend.EOF Then
    MsgBox "No undercharges pending for supplier", vbOKOnly, "No Data"
    Exit Sub
End If
    

rspend.MoveLast
rspend.MoveFirst
grdUCPend.Rows = rspend.RecordCount + 1
grdUCPend.FixedRows = 1
grdUCPend.FixedCols = 0
grdUCPend.Cols = 10
For x = 0 To 8
    grdUCPend.ColWidth(x) = 1000
Next x

grdUCPend.ColWidth(5) = 600
grdUCPend.ColWidth(6) = 600
grdUCPend.ColWidth(8) = 700
' 0 in the next line used to make column 9 invisible
grdUCPend.ColWidth(9) = 400


grdUCPend.Row = 0
grdUCPend.Col = 0
grdUCPend.Text = "Date"
grdUCPend.Col = 1
grdUCPend.Text = "Supplier"
grdUCPend.Col = 2
grdUCPend.Text = "Inv No"
grdUCPend.Col = 3
grdUCPend.Text = "Advice Note"
grdUCPend.Col = 4
grdUCPend.Text = "Order No"
grdUCPend.Col = 5
grdUCPend.Text = "Line"
grdUCPend.Col = 6
grdUCPend.Text = "Call Off"
grdUCPend.Col = 7
grdUCPend.Text = "Amount"
grdUCPend.Col = 8
grdUCPend.Text = "Delete?"


z = 0
Do While Not rspend.EOF
    z = z + 1
    grdUCPend.Row = z
    grdUCPend.Col = 0
    grdUCPend.Text = Format(rspend!UCDate, gconstDDMMYYYY)
    grdUCPend.Col = 1
    grdUCPend.Text = Trim(rspend!Supplier)
    grdUCPend.Col = 2
    grdUCPend.Text = Trim(rspend!SupplrInvNo)
    grdUCPend.Col = 3
    grdUCPend.Text = Trim(rspend!AdviceNote)
    grdUCPend.Col = 4
    grdUCPend.Text = Trim(rspend!Orderno)
    grdUCPend.Col = 5
    grdUCPend.Text = Trim(Str(rspend!Line))
    grdUCPend.Col = 6
    grdUCPend.Text = Trim(Str(rspend!coff_no))
    grdUCPend.Col = 7
    grdUCPend.Text = Format(rspend!UcAmt, "########0.00")
    grdUCPend.Col = 8
    grdUCPend.Text = Trim(rspend!UCNo)
    grdUCPend.Col = 9
    grdUCPend.Text = "No"
    rspend.MoveNext
Loop

End Sub

Private Sub Form_Load()

cmbSupplier_Click

Exit Sub


If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSupplier.AddItem (rsAllSuppliers!vendorid + "  " + rsAllSuppliers!vendname)
        rsAllSuppliers.MoveNext
    Loop
End If



End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rspend = Nothing
End Sub

Private Sub grdUCPend_DblClick()
grdUCPend.Col = 9
If grdUCPend.Text = "No" Then
    grdUCPend.Text = "Yes"
Else
    grdUCPend.Text = "No"
End If

End Sub
