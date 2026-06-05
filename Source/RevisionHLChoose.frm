VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form RevisionHLChoose 
   Caption         =   "Select the correct revision to use"
   ClientHeight    =   3405
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8475
   ControlBox      =   0   'False
   Icon            =   "RevisionHLChoose.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3405
   ScaleWidth      =   8475
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSelect 
      Caption         =   "&Select"
      Height          =   615
      Left            =   7260
      TabIndex        =   5
      Top             =   2700
      Width           =   1095
   End
   Begin VB.TextBox txtDesc1 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   60
      Width           =   6675
   End
   Begin VB.TextBox txtDesc2 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   300
      Width           =   6675
   End
   Begin VB.TextBox txtDesc3 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1680
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   540
      Width           =   6675
   End
   Begin MSFlexGridLib.MSFlexGrid grdRevision 
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   900
      Width           =   8235
      _ExtentX        =   14526
      _ExtentY        =   2990
      _Version        =   393216
   End
   Begin VB.Label Label1 
      Caption         =   "Product Description"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   60
      Width           =   1695
   End
End
Attribute VB_Name = "RevisionHLChoose"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnSelect_Click()
If grdRevision.Row = 1 Then
    HLSource = "T"
    rsTmp.MoveFirst
Else
    HLSource = "R"
    rsAltRevs.MoveFirst
    rsAltRevs.Move grdRevision.Row - 2
End If

Unload RevisionHLChoose
End Sub

Private Sub Form_Activate()
grdRevision.SetFocus
End Sub

Private Sub Form_Load()

Dim LastRowno As Integer, Loops As Integer, rsActiveRevs As Recordset

grdRevision.Rows = rsAltRevs.RecordCount + 1
grdRevision.Cols = 5
grdRevision.FixedRows = 1
grdRevision.FixedCols = 0
grdRevision.SelectionMode = flexSelectionByRow
grdRevision.ColWidth(0) = 1100
grdRevision.ColWidth(1) = 1400
grdRevision.ColWidth(2) = 1500
grdRevision.ColWidth(3) = 1500
grdRevision.ColWidth(4) = 1200
grdRevision.Rows = 2

grdRevision.Row = 0
grdRevision.Col = 0
grdRevision.Text = "Revision #"
grdRevision.Col = 1
grdRevision.Text = "Effective From"
grdRevision.Col = 2
grdRevision.Text = "Haulage GBP"
grdRevision.Col = 3
grdRevision.Text = "Haulage Per"
grdRevision.Col = 4
grdRevision.Text = "Suggested"

rsAltRevs.MoveFirst
txtDesc1 = IIf(IsNull(rsTmp!description1), "", rsTmp!description1)
txtDesc2 = IIf(IsNull(rsTmp!description2), "", rsTmp!description2)
txtDesc3 = IIf(IsNull(rsTmp!description3), "", rsTmp!description3)

grdRevision.Row = 1
grdRevision.Col = 0
grdRevision.Text = rsTmp!Rev
grdRevision.Col = 1
grdRevision.Text = rsTmp!date_effective
grdRevision.Col = 2
grdRevision.Text = Format(rsTmp!HaulGBP, "########0.00")
grdRevision.Col = 3
grdRevision.Text = Trim(rsTmp!HaulPer)

Do While Not rsAltRevs.EOF
    grdRevision.Rows = grdRevision.Rows + 1
    grdRevision.Row = grdRevision.Row + 1
    grdRevision.Col = 0
    grdRevision.Text = rsAltRevs!Rev
    grdRevision.Col = 1
    grdRevision.Text = Format(rsAltRevs!date_effective, gconstDDMMYYYY)
    grdRevision.Col = 2
    grdRevision.Text = Format(rsAltRevs!HaulGBP, "########0.00")
    grdRevision.Col = 3
    grdRevision.Text = Trim(rsAltRevs!HaulPer)
    rsAltRevs.MoveNext
Loop

'Determine suggested current row
qsql = "SELECT rev FROM dbo_sop_revisions WHERE orderno='" + Trim(rsSiDet!Orderno) + "' AND " & _
        "line=" + Trim(Str(rsSiDet!Line)) + " AND comment_no=0 AND " & _
        "date_effective <=#" + Format(rsSiDet!DeliveryDate, gconstDDMMYYYY) + "# " & _
        "AND Inactive = 0 ORDER BY date_effective DESC"
Set rsActiveRevs = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsActiveRevs.EOF And rsActiveRevs.BOF Then
    'Use sop line record
    grdRevision.Row = 1
Else
    rsActiveRevs.MoveFirst
    Loops = 2
    Do While Loops < grdRevision.Rows
        grdRevision.Row = Loops
        grdRevision.Col = 0
        If CCur(grdRevision.Text) = CCur(rsActiveRevs!Rev) Then
            If CCur(grdRevision.Text) = 1 Then
                If Format(rsTmp!date_effective, gconstDDMMYYYY) <= Format(rsSiDet!DeliveryDate, gconstDDMMYYYY) Then
                    grdRevision.Row = 1
                End If
            End If
            Exit Do
        End If
        Loops = Loops + 1
    Loop
End If

grdRevision.Col = 4
grdRevision.Text = "*"

End Sub

Private Sub grdRevision_DblClick()
btnSelect_Click

End Sub
