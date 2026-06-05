VERSION 5.00
Begin VB.Form BPContacts 
   Caption         =   "BP Contacts"
   ClientHeight    =   2010
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5940
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2010
   ScaleWidth      =   5940
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Done"
      Height          =   615
      Left            =   4800
      TabIndex        =   7
      Top             =   1320
      Width           =   975
   End
   Begin VB.CommandButton btnAdd 
      Caption         =   "&Save"
      Height          =   615
      Left            =   3720
      TabIndex        =   6
      Top             =   1320
      Width           =   975
   End
   Begin VB.TextBox txtInformal 
      Height          =   285
      Left            =   1200
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   840
      Width           =   4575
   End
   Begin VB.TextBox txtFormal 
      Height          =   285
      Left            =   1200
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   480
      Width           =   4575
   End
   Begin VB.ComboBox cmbSupplier 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   4575
   End
   Begin VB.Label Label3 
      Caption         =   "Informal Name"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "Formal Name"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Supplier"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "BPContacts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAdd_Click()
Dim rscont As Recordset

If verify_string(cmbSupplier, Me.Caption) = False Then Exit Sub
If verify_string(txtFormal, Me.Caption) = False Then Exit Sub
If verify_string(txtInformal, Me.Caption) = False Then Exit Sub
btnAdd.Enabled = False
qsql = "SELECT * FROM dbo_bpcontacts WHERE supplier='" + Left(cmbSupplier, 10) + "'"
Set rscont = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rscont.EOF And rscont.BOF Then
    TSQL = "INSERT INTO dbo_bpcontacts (supplier,formalname,informalname) VALUES (" & _
        "'" + Left(cmbSupplier, 10) + "'," & _
        "'" + Trim(txtFormal) + "'," & _
        "'" + Trim(txtInformal) + "')"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
Else
    TSQL = "UPDATE dbo_bpcontacts SET formalname='" + txtFormal + "'," & _
        "informalname='" + txtInformal + "' WHERE supplier='" + Left(cmbSupplier, 10) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If
End Sub

Private Sub btncancel_Click()
Unload BPContacts
End Sub

Private Sub cmbSupplier_Click()
Dim rscont As Recordset
qsql = "SELECT * FROM dbo_bpcontacts WHERE supplier='" + Left(cmbSupplier, 10) + "'"
Set rscont = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rscont.EOF And rscont.BOF Then
    txtFormal = ""
    txtInformal = ""
Else
    txtFormal = IIf(IsNull(rscont!FormalName), "", rscont!FormalName)
    txtInformal = IIf(IsNull(rscont!InformalName), "", rscont!InformalName)
End If
End Sub

Private Sub Form_Load()
txtFormal = ""
txtInformal = ""

If Not rsAllSuppliers.BOF Or Not rsAllSuppliers.EOF Then
    rsAllSuppliers.MoveFirst
    Do While Not rsAllSuppliers.EOF
        cmbSupplier.AddItem (rsAllSuppliers!vendorID + "  " + rsAllSuppliers!VENDNAME)
        rsAllSuppliers.MoveNext
    Loop
End If
End Sub
