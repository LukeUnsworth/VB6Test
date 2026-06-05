VERSION 5.00
Begin VB.Form BranchSelect 
   Caption         =   "Select Branch"
   ClientHeight    =   5340
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3045
   ControlBox      =   0   'False
   Icon            =   "BranchSelect.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   3045
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "E&xit"
      Height          =   315
      Left            =   1575
      TabIndex        =   2
      Top             =   4905
      Width           =   1335
   End
   Begin VB.CommandButton btnSelect 
      Caption         =   "&Select"
      Default         =   -1  'True
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   4905
      Width           =   1335
   End
   Begin VB.ComboBox cmbBranch 
      Height          =   4665
      Left            =   120
      Style           =   1  'Simple Combo
      TabIndex        =   0
      Text            =   "cmbBranch"
      Top             =   120
      Width           =   2805
   End
End
Attribute VB_Name = "BranchSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnSelect_Click()

If Trim(cmbBranch) = "" Then
    MsgBox "You must select a branch to proceed", vbOKOnly, "Required Data Entry"
    Exit Sub
End If

gstrBranchName = Trim(Mid(cmbBranch, 3))
gstrBranchNumber = Trim(Left(cmbBranch, 2))

If gstrBranchName = "Winchester" And gstrBranchNumber = "30" Then
gstrBranchLetters = "WN"
Else
    qsql = "SELECT tmbranchletters FROM dbo_branchNEW WHERE branchcd='" & gstrBranchNumber & "'"
    Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsTemp.EOF And rsTemp.BOF Then
    MsgBox "Record for branch " + gstrBranchNumber + " not found in BRANCH table", vbOKOnly, "Setup Problem"
    Exit Sub
    End If
    gstrBranchLetters = Trim(rsTemp!tmbranchletters)
End If

gstrDummyOrder = gstrBranchLetters + "DUMMY"

menu.Caption = "Brick Invoicing " + Trim(DBName) + " " + rev_no + "  Branch:" + cmbBranch

Unload BranchSelect

End Sub

Private Sub cmbBranch_DblClick()
btnSelect_Click
End Sub

Private Sub Command1_Click()
Unload BranchSelect

If Login.Tag <> "EDI" Then
Unload menu
End If

End Sub

Private Sub Form_Load()

i = 0

Select Case Trim(gstrUSRCLASS)
Case gconstDIRECTOR
cmbBranch.AddItem "01   Head Office"
Case Else
'cmbBranch.AddItem "32   Exeter" 'for testing
End Select

' 16/7/04 - select active branches only
qsql = "SELECT branchcd, branchname, TMbranchletters, ACTIVE"
qsql = qsql & " FROM dbo_branchNEW"
qsql = qsql & " WHERE branchcd <> '61'"
qsql = qsql & " ORDER BY branchname"
Set rsBranches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
DoEvents

If rsBranches.EOF And rsBranches.BOF Then
MsgBox "There are no records in the 'Branch' table, cannot login", vbOKOnly, "Missing Data"
Else
    rsBranches.MoveLast
    DoEvents
    
    ReDim branchNumbers_array(rsBranches.RecordCount)
    ReDim branchLetters_array(rsBranches.RecordCount)
    ReDim branchNames_array(rsBranches.RecordCount)
    ReDim branchActive_array(rsBranches.RecordCount)
    
    rsBranches.MoveFirst
    DoEvents
    
    Do Until rsBranches.EOF
    
        ' slot branches into the arrays
        i = i + 1
        branchNumbers_array(i) = rsBranches!branchcd
        branchLetters_array(i) = rsBranches!tmbranchletters
        branchNames_array(i) = rsBranches!branchname
        branchActive_array(i) = rsBranches!Active
        
        ' only show active branches in the array
        
        If rsBranches!Active Then cmbBranch.AddItem Trim(rsBranches!branchcd) & "   " & Trim(rsBranches!branchname)
        
        If Trim(rsBranches!branchcd) = "30" And Trim(rsBranches!branchname) = "Winchester" Then
        cmbBranch.AddItem "30   Reading"
        End If
        
        rsBranches.MoveNext
    Loop
End If

' leave rsbranches open to be used by removeholds

' set default by company
cmbBranch = ""
Select Case gstrCompanyID
Case "TMB"
Case "TMD"
 cmbBranch.ListIndex = 0
 'btnSelect_Click
End Select
End Sub
