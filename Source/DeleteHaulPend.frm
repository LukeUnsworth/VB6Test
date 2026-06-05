VERSION 5.00
Begin VB.Form DeleteHaulPend 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Haulier BPs awaited"
   ClientHeight    =   5805
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10035
   Icon            =   "DeleteHaulPend.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5805
   ScaleWidth      =   10035
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Exit"
      Height          =   495
      Left            =   8640
      TabIndex        =   1
      Top             =   360
      Width           =   1335
   End
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4890
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   8295
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Double click a line to permanently delete it - YOU CANT GET IT BACK"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   6855
   End
End
Attribute VB_Name = "DeleteHaulPend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
Unload Me
End Sub


Private Sub Command2_Click()

End Sub


Private Sub Form_Load()

' gstrBranchNumber holds branch number as string

' select all pending records for this office
TSQL = "SELECT TMINVOICENO,ORDERNO,SUPPLIER,ADVICENOTE,CREATDDT,SUM(BPTHEOLINEVALGBP) AS nett FROM dbo_sidetpendhaul where BRANCH = '" & gstrBranchNumber & "'"
TSQL = TSQL & " GROUP BY CREATDDT,ADVICENOTE,TMINVOICENO,ORDERNO,SUPPLIER"
'TSQL=TSQL & " ORDER BY TMINV"
'TSQL = TSQL & " order by tminvoicedate"
Set rsSIHeadtmp = dbCM.OpenRecordset(TSQL, dbOpenDynaset)
With rsSIHeadtmp
If .BOF And .EOF Then
 MsgBox gstrBranchNumber, , "No pending records for branch"
 Exit Sub
End If

.MoveLast
.MoveFirst
'MsgBox rsSIheadtmp.RecordCount, , "siheadpend records"

List1.Clear

sidetpend_loop:
If .EOF Then GoTo loop_end

gstrWork = !OrderNo
gstrWork = gstrWork & " " & !Supplier
gstrWork = gstrWork & "    " & !AdviceNote
gstrWork = gstrWork & "    " & Format(Format(!nett, "0.00"), "@@@@@@@@@")
gstrWork = gstrWork & "    " & Format(!CreatdDt, gconstDDMMYYYY)

List1.AddItem gstrWork
List1.ItemData(List1.NewIndex) = Trim(Replace(!TMInvoiceNo, "I", ""))
.MoveNext
GoTo sidetpend_loop

End With

loop_end:


End Sub


Public Sub List1_DblClick()

'MsgBox List1.ItemData(List1.ListIndex), , "About to delete line " & List1.ListIndex

' delete all sidetpend records for this invoice
TSQL = "DELETE FROM dbo_SIDETPENDhaul WHERE TMINVOICENO = '" & List1.ItemData(List1.ListIndex) & "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' delete the siheadpend record
TSQL = "DELETE FROM dbo_SIHEADPENDhaul WHERE  TMINVOICENO = '" & List1.ItemData(List1.ListIndex) & "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

List1.RemoveItem List1.ListIndex

End Sub


