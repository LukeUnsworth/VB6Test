VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form SPPFInvMain 
   Caption         =   "Raise Pro Forma SP Invoice"
   ClientHeight    =   7575
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10920
   Icon            =   "SPPFInvMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7575
   ScaleWidth      =   10920
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtProjNumber 
      Height          =   315
      Left            =   5115
      TabIndex        =   37
      TabStop         =   0   'False
      Tag             =   "z"
      Top             =   3375
      Width           =   1215
   End
   Begin VB.TextBox txtProjPrefix 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4635
      TabIndex        =   38
      Top             =   3375
      Width           =   495
   End
   Begin VB.ComboBox txtCommentTypeToAdd 
      Height          =   315
      ItemData        =   "SPPFInvMain.frx":0442
      Left            =   8640
      List            =   "SPPFInvMain.frx":0455
      TabIndex        =   15
      TabStop         =   0   'False
      Text            =   "A"
      Top             =   6315
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtCoffNo 
      Height          =   315
      Left            =   7410
      TabIndex        =   30
      Top             =   3780
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtCustname 
      Enabled         =   0   'False
      Height          =   315
      Left            =   3225
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   3780
      Width           =   4095
   End
   Begin VB.TextBox txtCustnmbr 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   3780
      Width           =   1695
   End
   Begin VB.TextBox txtDealno 
      Height          =   315
      Left            =   1920
      TabIndex        =   7
      TabStop         =   0   'False
      Tag             =   "z"
      Top             =   3375
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Delete Last Invoice Item"
      Height          =   315
      Left            =   8850
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   2820
      Width           =   1935
   End
   Begin MSFlexGridLib.MSFlexGrid grdInvoice 
      Height          =   1815
      Left            =   120
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   930
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.TextBox txtAdviceNote 
      Height          =   315
      Left            =   1440
      MaxLength       =   10
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   525
      Width           =   1575
   End
   Begin VB.CommandButton btnsave 
      Caption         =   "&Save Invoice"
      Height          =   315
      Left            =   8850
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   7140
      Width           =   1935
   End
   Begin VB.TextBox txtOrderPrefix 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      TabIndex        =   35
      Top             =   3375
      Width           =   495
   End
   Begin VB.CommandButton btnDelPF 
      Caption         =   "&Delete Pro Forma"
      Enabled         =   0   'False
      Height          =   315
      Left            =   8850
      TabIndex        =   34
      TabStop         =   0   'False
      Top             =   6720
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtPFIVNo 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      MaxLength       =   10
      TabIndex        =   32
      TabStop         =   0   'False
      Top             =   120
      Width           =   1575
   End
   Begin VB.CommandButton btnNotes 
      Cancel          =   -1  'True
      Caption         =   "&View Notes"
      Height          =   315
      Left            =   4770
      TabIndex        =   31
      TabStop         =   0   'False
      Top             =   7140
      Width           =   1935
   End
   Begin VB.TextBox txtVatCode 
      Enabled         =   0   'False
      Height          =   315
      Left            =   6720
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.ComboBox cmbAddress 
      Height          =   315
      ItemData        =   "SPPFInvMain.frx":0468
      Left            =   8865
      List            =   "SPPFInvMain.frx":0475
      Style           =   2  'Dropdown List
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   3375
      Width           =   1935
   End
   Begin VB.CommandButton btnRefresh 
      Caption         =   "&Refresh Order Data"
      Height          =   315
      Left            =   6810
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   7140
      Width           =   1935
   End
   Begin VB.TextBox txtVatRate 
      Enabled         =   0   'False
      Height          =   315
      Left            =   10065
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   3780
      Width           =   735
   End
   Begin VB.CommandButton btncancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   9450
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   120
      Width           =   1335
   End
   Begin VB.CommandButton btnDelall 
      Caption         =   "Delete Invoice"
      Height          =   315
      Left            =   6810
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   2820
      Width           =   1935
   End
   Begin VB.TextBox txtInvGoods 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1440
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   6720
      Width           =   1335
   End
   Begin MSMask.MaskEdBox txtInvoiceDate 
      Height          =   315
      Left            =   4320
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   525
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtSPTriggerDate 
      Height          =   315
      Left            =   4320
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   120
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "ddddd"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton btnAddComment 
      Caption         =   "&Add Comment"
      Height          =   315
      Left            =   9450
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   6315
      Width           =   1335
   End
   Begin VB.TextBox txtComment 
      Height          =   315
      Left            =   1440
      MaxLength       =   60
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   6315
      Width           =   7215
   End
   Begin MSFlexGridLib.MSFlexGrid grdOrder 
      Height          =   2055
      Left            =   120
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   4185
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   3625
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      AllowBigSelection=   0   'False
      SelectionMode   =   1
   End
   Begin VB.ComboBox cmbSPTrigger 
      Height          =   315
      ItemData        =   "SPPFInvMain.frx":04A4
      Left            =   6720
      List            =   "SPPFInvMain.frx":04B1
      Style           =   2  'Dropdown List
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   525
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label7 
      Caption         =   "Project:"
      Height          =   285
      Left            =   3960
      TabIndex        =   39
      Top             =   3435
      Width           =   1425
   End
   Begin VB.Label Label2 
      Caption         =   "OR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3450
      TabIndex        =   36
      Top             =   3435
      Width           =   1470
   End
   Begin VB.Label Label9 
      Caption         =   "Pro Forma No:"
      Height          =   255
      Left            =   150
      TabIndex        =   33
      Top             =   165
      Width           =   1215
   End
   Begin VB.Label Label12 
      Caption         =   "Delivery Address:"
      Height          =   255
      Left            =   7545
      TabIndex        =   28
      Top             =   3420
      Width           =   1455
   End
   Begin VB.Label Label16 
      Caption         =   "VAT Rate:"
      Height          =   255
      Left            =   9225
      TabIndex        =   23
      Top             =   3825
      Width           =   855
   End
   Begin VB.Label Label14 
      Caption         =   "Total Goods:"
      Height          =   255
      Left            =   150
      TabIndex        =   19
      Top             =   6765
      Width           =   1695
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00000000&
      X1              =   10800
      X2              =   120
      Y1              =   3240
      Y2              =   3240
   End
   Begin VB.Label Label8 
      Caption         =   "Customer:"
      Height          =   255
      Left            =   150
      TabIndex        =   12
      Top             =   3825
      Width           =   1095
   End
   Begin VB.Label Label6 
      Caption         =   "Comment:"
      Height          =   255
      Left            =   150
      TabIndex        =   10
      Top             =   6360
      Width           =   1455
   End
   Begin VB.Label Label5 
      Caption         =   "Order:"
      Height          =   255
      Left            =   150
      TabIndex        =   8
      Top             =   3420
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Invoice Date:"
      Height          =   255
      Left            =   3240
      TabIndex        =   2
      Top             =   570
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "Delivery Date:"
      Height          =   255
      Left            =   3240
      TabIndex        =   1
      Top             =   165
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Advice Note No:"
      Height          =   255
      Left            =   150
      TabIndex        =   0
      Top             =   570
      Width           =   1215
   End
End
Attribute VB_Name = "SPPFInvMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Sub GetPFProjHeader(ByVal ProjNo As String)

OK = False

Set rsPFSopHeader = New adodb.Recordset
'Set rsPFSopHeader.ActiveConnection = TMBInvConnection
SQL = "SELECT QuoteHeaders.*, QuoteLines.WorksCode AS Works, QuoteLines.HaulierCode AS Haulier, QuoteHeaders.CustomerCode AS Customer, QuoteLines.SupplierCode AS Supplier,"
SQL = SQL & " QuoteHeaders.SiteAddressCode AS DelAddrCode, QuoteHeaders.CustomerDiscount AS SPDisc, QuoteHeaders.Version AS Rev, QuoteHeaders.Specifier AS TMSpecifierID,"
SQL = SQL & " QuoteHeaders.QuoteAddressCode AS InvAddrCode, QuoteHeaders.QuoteNo AS OrderNo, QuoteHeaders.SiteAddressCode AS buyers_order, "
SQL = SQL & " QuoteRegistrations.* FROM QuoteHeaders"
SQL = SQL & " INNER JOIN QuoteLines ON QuoteHeaders.Branch = QuoteLines.Branch AND QuoteHeaders.QuoteNo = QuoteLines.QuoteNo AND QuoteHeaders.Version = QuoteLines.Version"
SQL = SQL & " INNER JOIN QuoteRegistrations ON QuoteHeaders.Branch = QuoteLines.Branch AND QuoteHeaders.QuoteNo = QuoteRegistrations.QuoteNo AND QuoteHeaders.Version = QuoteRegistrations.Version"
SQL = SQL & " WHERE QuoteHeaders.QuoteNo = '" & Trim(ProjNo) & "'"
SQL = SQL & " ORDER BY QuoteHeaders.Version DESC"
rsPFSopHeader.Open SQL, TMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsPFSopHeader.BOF And rsPFSopHeader.EOF Then Exit Sub

With rsPFSopHeader
gstrSite1 = llun(!SiteAddress1)
gstrSite2 = llun(!SiteAddress2)
gstrSite3 = llun(!SiteAddress3)
gstrSite4 = llun(!SiteAddress4)
gstrSite5 = ""
gstrSitePostCode = llun(!sitepostcode)
DoEvents
End With

rsPFSopHeader.MoveFirst
DoEvents

OK = True

End Sub

Private Sub btnAddComment_Click()
Dim NextSeqno As Integer, NextCommentNo As Integer

If Trim(txtComment) = "" Then
    txtComment = "   "
End If

If InStr(1, txtComment, "'") > 0 Then
    MsgBox "Cannot save comment with the ' character in", vbOKOnly, "Illegal character in SQL"
    txtComment.SetFocus
    Exit Sub
End If

If grdInvoice.Rows = 0 Then
    NextSeqno = 0
    NextCommentNo = 1
Else
    grdInvoice.Row = grdInvoice.Rows - 1
    grdInvoice.Col = 6
    If Trim(grdInvoice.Text) = "C" Then
        rsPF_SiCmt.MoveLast
        NextSeqno = rsPF_SiCmt!seqno
        NextCommentNo = rsPF_SiCmt!commentno + 1
    Else
        rsPF_SiDettmp.MoveLast
        NextSeqno = rsPF_SiDettmp!seqno
        NextCommentNo = 1
    End If
End If

TSQL = "INSERT INTO tmp_sidetcmt (seqno,commentno,commenttext,action) VALUES (" & _
    Str(NextSeqno) + "," + Str(NextCommentNo) + ",'" + txtComment + "','A')"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

txtComment = ""

PopulateGrdInvoice

End Sub

Private Sub btncancel_Click()
If PFViewOnly = True Then
    Unload SPPFInvMain
Else
    If MsgBox("Add another pro-forma invoice?", vbYesNo, "Continue?") = vbYes Then
        RestartForm (True)
    Else
        Unload SPPFInvMain
    End If
End If
End Sub

Private Sub btnDelall_Click()
If MsgBox("Are you sure you want to delete all lines associated with this pro-forma invoice?", vbYesNo, "Confirm delete") = vbYes Then
    TSQL = "DELETE * FROM dbo_pfsidet WHERE " & _
        "tminvoiceno='" + Trim(Temp_PF_Inv_No) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    TSQL = "DELETE * FROM dbo_pfsihead WHERE " & _
        "tminvoiceno='" + Trim(Temp_PF_Inv_No) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    TSQL = "DELETE * FROM dbo_pfsidetcmt WHERE tminvoiceno='" + Trim(Temp_PF_Inv_No) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    
    RestartForm (True)
End If

End Sub

Private Sub btnDelall_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub btnDelPF_Click()
If MsgBox("Are you sure that you wish to delete this Pro Forma invoice?", vbYesNo, "Delete Pro Forma") = vbYes Then
    TSQL = "DELETE FROM dbo_pfsihead WHERE tminvoiceno='" + Trim(txtPFIVNo) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TSQL = "DELETE FROM dbo_pfsidet WHERE tminvoiceno='" + Trim(txtPFIVNo) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TSQL = "DELETE FROM dbo_pfsidetcmt WHERE tminvoiceno='" + Trim(txtPFIVNo) + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    Unload SPPFInvMain
End If
End Sub

Private Sub btnNotes_Click()

StoreImpNotes = Trim(llun(rsSopHeadeR!ImportantNotes))
StoreCoffNotes = Trim(llun(rsSopHeadeR!CallOffnotes))
StoreNotes = Trim(llun(rsSopHeadeR!notes))
StoreHQNotes = Trim(llun(rsSopHeadeR!hqnotes))
NotesNew.Show vbModal

End Sub

Private Sub btnRefresh_Click()
txtdealno.Tag = "nnnnn1"
txtDealno_LostFocus
End Sub

Private Sub btnsave_Click()

Dim NonPF_DiscAmt As Currency, PF_DiscAmt As Currency
PF_DiscAmt = 0
NonPF_DiscAmt = 0
btnsave.Enabled = False
If IsNull(txtSPTriggerDate) Or IsEmpty(txtSPTriggerDate) Or Trim(txtSPTriggerDate) = "" Then
    MsgBox "Please enter the delivery date", vbOKOnly, "Missing data"
    Exit Sub
End If

If Not IsDate(txtSPTriggerDate) Then
    MsgBox "The delivery date is not a valid date", vbOKOnly, "Bad data"
    Exit Sub
End If

If Not IsDate(txtInvoiceDate) Then
    MsgBox "The invoice date is not a valid date", vbOKOnly, "Bad data"
    Exit Sub
End If

'If SetOpenPeriodDates("SALES") Then
    If Format(txtInvoiceDate, gconstDDMMYYYY) > gdteSLPeriod2EndDate Or Format(txtInvoiceDate, gconstDDMMYYYY) < gdteSLPeriod1StartDate Then
        MsgBox "The invoice date must be between " + Str(gdteSLPeriod1StartDate) + " and " + Str(gdteSLPeriod2EndDate), vbOKOnly, "Invalid Date"
        Exit Sub
    End If
'Else
'    Exit Sub
'End If

' check VAT code is valid
If Not VATCodeIsValid(txtVATCode, "RM") Then 'txtVatRate
    MsgBox txtVATCode, , "Invalid VAT Code" 'txtVatRate
    
    Exit Sub
End If

RefreshTempTables

' Perform the save, paying attention to action flag
If Not rsPF_SiDettmp.EOF Then
    rsPF_SiDettmp.MoveFirst
Else
    MsgBox "Cannot save with no lines!", vbOKOnly, "Nothing to Save"
    Exit Sub
End If

'Update temporary files - set invoice number
TSQL = "UPDATE tmp_sidetcmt SET tminvoiceno='" + Trim(Temp_PF_Inv_No) + "'"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "UPDATE tmp_sidettmp SET tminvoiceno='" + Trim(Temp_PF_Inv_No) + "'"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

' refresh record set
qsql = "SELECT * FROM tmp_sidetcmt ORDER BY seqno,commentno"
Set rsPF_SiCmt = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
qsql = "SELECT * FROM tmp_sidettmp ORDER BY seqno"
Set rsPF_SiDettmp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

If Not (rsPF_SiCmt.BOF And rsPF_SiCmt.EOF) Then
    'Save the comments
    rsPF_SiCmt.MoveLast
    rsPF_SiCmt.MoveFirst
    Do While Not rsPF_SiCmt.EOF
        If rsPF_SiCmt!Action = "A" Then
            TSQL = "INSERT INTO dbo_pfsidetcmt (TMInvoiceno,seqno,commentno,commenttext) VALUES (" & _
                "'" + Trim(rsPF_SiCmt!TMInvoiceNo) + "'," & _
                Trim(Str(rsPF_SiCmt!seqno)) + "," & _
                Trim(Str(rsPF_SiCmt!commentno)) + "," & _
                "'" + rsPF_SiCmt!commenttext + "')"
            dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        End If
        rsPF_SiCmt.MoveNext
    Loop
End If

rsPF_SiDettmp.MoveLast
rsPF_SiDettmp.MoveFirst

Do While Not rsPF_SiDettmp.EOF
    If rsPF_SiDettmp!Action = "A" Then
        'Insert pfsidet record
        TSQL = "INSERT INTO dbo_pfsidet (Branch,OrderType,TMInvoiceNo,AdviceNote,OrderNo," & _
        "Line,Rev,Coff_No,Coff_Suffix,Seqno,Customer,Supplier,Works,TMBrickYard,Prodcode," & _
        "SizeShape,AnalysisCode,Desc1,Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEUR,Per,Qty," & _
        "BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,SPDiscValGBP," & _
        "SPDiscValCurn,SPDiscValEUR,SPCurrency,GoodsMoved,DorE,Plot,LiftStage,BuyersOrder," & _
        "SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType," & _
        "CreatdDt,CreatdBy,ModifDt,ModifBy,Completed) VALUES ("
        TSQL = TSQL + "'" + Trim(rsPF_SiDettmp!branch) + "'," & _
        "'" + Trim(rsPF_SiDettmp!OrderType) + "'," & _
        "'" + Trim(rsPF_SiDettmp!TMInvoiceNo) + "'," & _
        "'" + Trim(rsPF_SiDettmp!AdviceNote) + "'," & _
        "'" + Trim(rsPF_SiDettmp!Orderno) + "'," & _
        Trim(Str(rsPF_SiDettmp!Line)) + "," & _
        "'" + Trim(rsPF_SiDettmp!Rev) + "'," & _
        Trim(Str(rsPF_SiDettmp!coff_no)) + "," & _
        Trim(Str(rsPF_SiDettmp!COFF_Suffix)) + "," & _
        Trim(Str(rsPF_SiDettmp!seqno)) + "," & _
        "'" + Trim(rsPF_SiDettmp!customer) + "'," & _
        "'" + Trim(rsPF_SiDettmp!Supplier) + "',"
        TSQL = TSQL + "'" + Trim(rsPF_SiDettmp!works) + "'," & _
        "0," & _
        "'" + IIf(IsNull(rsPF_SiDettmp!prodcode), "", Trim(rsPF_SiDettmp!prodcode)) + "'," & _
        "'" + Trim(rsPF_SiDettmp!sizeshape) + "'," & _
        "'" + Trim(rsPF_SiDettmp!analysiscode) + "'," & _
        """" + Trim(rsPF_SiDettmp!Desc1) + """" + "," & _
        "'" + Trim(rsPF_SiDettmp!Desc2) + "'," & _
        "'" + Trim(rsPF_SiDettmp!Desc3) + "'," & _
        Trim(Str(rsPF_SiDettmp!SPGBP)) + "," & _
        Trim(Str(rsPF_SiDettmp!SPordercurncyID)) + "," & _
        Trim(Str(rsPF_SiDettmp!SPEUR)) + "," & _
        "'" + Trim(rsPF_SiDettmp!Per) + "',"
        TSQL = TSQL + Trim(Str(rsPF_SiDettmp!qty)) + "," & _
        Trim(Str(rsPF_SiDettmp!BPTheoLineValGBP)) + "," & _
        Trim(Str(rsPF_SiDettmp!SPLineValGBP)) + "," & _
        Trim(Str(rsPF_SiDettmp!splinevalcurn)) + "," & _
        Trim(Str(rsPF_SiDettmp!SPLineValEUR)) + "," & _
        Trim(Str(rsPF_SiDettmp!SPdisc)) + "," & _
        Trim(Str(rsPF_SiDettmp!SPDiscValGBP)) + "," & _
        Trim(Str(rsPF_SiDettmp!spdiscvalcurn)) + "," & _
        Trim(Str(rsPF_SiDettmp!spDiscValEUR)) + ","
        TSQL = TSQL + "'" + Trim(rsPF_SiDettmp!spcurrency) + "'," & _
        Trim(Str(rsPF_SiDettmp!Goodsmoved)) + "," & _
        "'" + Trim(rsPF_SiDettmp!DorE) + "'," & _
        "'" + Trim(rsPF_SiDettmp!Plot) + "'," & _
        "'" + Trim(rsPF_SiDettmp!LiftStage) + "'," & _
        "'" + Trim(rsPF_SiDettmp!BuyersOrder) + "'," & _
        "'" + Trim(rsPF_SiDettmp!Salesperson1) + "'," & _
        "'" + Trim(rsPF_SiDettmp!Salesperson2) + "'," & _
        "'" + Trim(rsPF_SiDettmp!Salesperson3) + "'," & _
        "'" + Trim(rsPF_SiDettmp!TMSpecifier) + "',"
        TSQL = TSQL + "0," & _
        "'" + Trim(rsPF_SiDettmp!shipmthd) + "'," & _
        "'" + Trim(rsPF_SiDettmp!OriginCountry) + "'," & _
        "'" + Trim(rsPF_SiDettmp!VehicleType) + "'," & _
        "'" + Str(Now()) + "'," & _
        "'" + Trim(DBUser) + "'," & _
        "'" + Str(Now()) + "'," & _
        "'" + Trim(DBUser) + "'," + Str(rsPF_SiDettmp!Completed) + ")"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    Else
        ' Edit record
    End If
    
    If rsPF_SiDettmp!SPdisc = 0 Then
        NonPF_DiscAmt = NonPF_DiscAmt + CCur(rsPF_SiDettmp!SPLineValGBP)
    Else
        PF_DiscAmt = PF_DiscAmt + rsPF_SiDettmp!SPLineValGBP * (rsPF_SiDettmp!SPdisc / 100)
    End If
    
    rsPF_SiDettmp.MoveNext
Loop

If PF_SPScrMode = "E" Then
    TSQL = "DELETE FROM dbo_pfsihead WHERE tminvoiceno='" + Temp_PF_Inv_No + "'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If


sptrig = 0

rsPF_SiDettmp.MoveFirst
TSQL = "INSERT INTO dbo_pfsihead (Branch,TMInvoiceNo,AdviceNote,TMInvoiceDate,DeliveryDate," & _
    "Customer,DelAddrCode,InvAddrCode,NetValue,NonDiscValue,TaxValue,GrossValue,Printed," & _
    "TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,ModifBy,discperc,lumpsuminvoice) VALUES (" & _
    "'" + Trim(rsPF_SiDettmp!branch) + "'," & _
    "'" + Trim(Temp_PF_Inv_No) + "',"
    
    TSQL = TSQL + "'" + Trim(txtAdviceNote) + "'," & _
    "'" + Format(txtInvoiceDate, gconstDDMMYYYY) + "'," & _
    "'" + Format(txtSPTriggerDate, gconstDDMMYYYY) + "'," & _
    "'" + Trim(txtCustnmbr) + "'," & _
    "'" + Trim(cmbAddress) + "'," & _
    "'" + IIf(IsNull(rsPFSopHeader!invaddrcode), gconstFROMHEADER, Trim(rsPFSopHeader!invaddrcode)) + "',"
    
    TSQL = TSQL + Format(txtInvGoods, "#########0.00") + "," & _
    Format(NonPF_DiscAmt, "#########0.00") + "," & _
    Format((Format(txtInvGoods, "#########0.00") - Format(PF_DiscAmt, "########0.00")) * (CCur(txtVATRate) / 100), "#########0.00") + "," & _
    Format(((Format(txtInvGoods, "########0.00"))) + ((Format(txtInvGoods, "########0.00") - Format(PF_DiscAmt, "########0.00")) * ((CCur(txtVATRate) / 100))), "########0.00") + "," & _
    "0," & _
    "'" + Trim(txtVATCode) + "'," & _
    "" + Trim(Str(txtVATRate)) + ","
    
    TSQL = TSQL + "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    "'" + Str(Now()) + "'," & _
    "'" + DBUser + "'," & _
    Str(PF_SPDiscPerc) + "," & _
    IIf(gboolLumpSumInvoice = True, "1", "0") + ")"
    
dbCM.Execute TSQL, dbSeeChanges
         
RestartForm (True)

End Sub

Private Sub cmbAddress_Click()

qsql = "SELECT TX00201.txdtlpct,TX00201.taxdtlid FROM RM00102,TX00102,TX00201 WHERE " & _
            "RM00102.custnmbr='" + rsPFSopHeader!customer + "' AND " & _
            "RM00102.adrscode='" + Trim(cmbAddress) + "' AND " & _
            "TX00102.taxschid=RM00102.taxschid AND " & _
            "TX00201.taxdtlid=TX00102.taxdtlid"
Set rsPF_tmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If Not rsPF_tmp.EOF Then
    txtVATRate = Format(rsPF_tmp!txdtlpct, "#######0.00")
    txtVATCode = Trim(rsPF_tmp!TAXDTLID)
Else
    'Can't find address, get customer's default
    qsql = "SELECT TX00201.txdtlpct,TX00201.taxdtlid FROM RM00101,TX00102,TX00201 WHERE " & _
            "RM00101.custnmbr='" + rsPFSopHeader!customer + "' AND " & _
            "TX00102.taxschid=RM00101.taxschid AND " & _
            "TX00201.taxdtlid=TX00102.taxdtlid"
    Set rsPF_tmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not rsPF_tmp.EOF Then
        txtVATRate = Format(rsPF_tmp!txdtlpct, "#######0.00")
        txtVATCode = Trim(rsPF_tmp!TAXDTLID)
    End If
End If



End Sub


Private Sub cmbCoffs_Click()



End Sub

Private Sub cmbSPTrigger_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtSPTriggerDate.SetFocus
End Sub

Private Sub Command1_Click()

If grdInvoice.Rows = 0 Then Exit Sub
grdInvoice.Row = grdInvoice.Rows - 1
grdInvoice.Col = 6
If Trim(grdInvoice.Text) = "C" Then
    'This is a comment, so process for that
    rsPF_SiCmt.MoveLast
    TSQL = "DELETE FROM dbo_sidetcmt WHERE tminvoiceno='" + Trim(Temp_PF_Inv_No) + "' AND " & _
        "seqno=" + Str(rsPF_SiCmt!seqno) + " AND commentno=" + Str(rsPF_SiCmt!commentno)
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    TSQL = "DELETE * FROM tmp_sidetcmt WHERE " & _
        "seqno=" + Str(rsPF_SiCmt!seqno) + " AND commentno=" + Str(rsPF_SiCmt!commentno)
    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
Else
    If rsPF_SiDettmp.BOF And rsPF_SiDettmp.EOF Then Exit Sub
    'This is an invoice line, so process that
    rsPF_SiDettmp.MoveLast
    If IsNull(rsPF_SiDettmp!Action) Or rsPF_SiDettmp!Action <> "A" Then
        'Remove records from SQL server
        TSQL = "DELETE FROM dbo_sidettmp WHERE advicenote='" + Trim(rsPF_SiDettmp!AdviceNote) + "' AND " & _
             "orderno='" + Trim(rsPF_SiDettmp!Orderno) + "' AND " & _
             "val(seqno)=" + Trim(Str(rsPF_SiDettmp!seqno)) + " AND " & _
             "tminvoiceno='" + Trim(Temp_PF_Inv_No) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
        
        TSQL = "DELETE FROM dbo_sidetpend WHERE advicenote='" + Trim(rsPF_SiDettmp!AdviceNote) + "' AND " & _
             "orderno='" + Trim(rsPF_SiDettmp!Orderno) + "' AND " & _
             "val(seqno)=" + Trim(Str(rsPF_SiDettmp!seqno)) + " AND " & _
             "tminvoiceno='" + Trim(Temp_PF_Inv_No) + "'"
        dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
    End If
    TSQL = "DELETE * FROM tmp_sidettmp WHERE seqno=" + Str(rsPF_SiDettmp!seqno)
    dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If

PopulateGrdInvoice
End Sub

Private Sub Command1_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub


Private Sub Command4_Click()
RefreshTempTables
End Sub

Private Sub Form_Activate()

If Temp_PF_Inv_No = "" Then
Unload SPPFInvMain
End If

End Sub

Private Sub Form_Load()

PF_DiscAmt = 0

SPCRComments = ""
RestartForm (False)

If PFViewOnly = True Then
    SPPFInvMain.Caption = "Review Pro Forma Invoice"
End If

End Sub

Sub FlushTmpFiles()

Dim TSQL As String

'TSQL = "DELETE * FROM tmp_ordhead"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'TSQL = "DELETE * FROM tmp_ordprod"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'TSQL = "DELETE * FROM tmp_ordsize"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'TSQL = "DELETE * FROM tmp_sidettmp"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
'TSQL = "DELETE * FROM tmp_siheadtmp"
'dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough


End Sub



Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set rsPF_adv = Nothing
Set rsPF_SiCmt = Nothing
Set rsPF_SiDettmp = Nothing
Set rsPF_tmp = Nothing
Set rsPF_Coff_Header = Nothing
Set rsPF_Coff_Line = Nothing
Set rsPF_Wks = Nothing
Set rsPF_dd87 = Nothing
Set rsPF_AltRevs = Nothing
Set rsPF_Sop_Revision = Nothing
Set rsPF_Invhead = Nothing
Set rsSopHeadeR = Nothing
Set rsPF_DeliveryAddress = Nothing
Set rsPF_D = Nothing
Set rsPF_CustMain = Nothing
Set rsPF_Coffs = Nothing
Set rsPF_Sysnos = Nothing

StoreImpNotes = ""
StoreCoffNotes = ""
StoreNotes = ""

Screen.MousePointer = 0
End Sub

Private Sub grdInvoice_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub grdOrder_DblClick()
If Trim(txtAdviceNote) = "" Then
    MsgBox "Please enter the Advice Note Number", vbOKOnly, "Required Data"
    txtAdviceNote.SetFocus
    Exit Sub
Else
    txtAdviceNote.Enabled = False
End If

'rsPF_Coff_Line.MoveFirst
'rsPF_Coff_Line.Move grdOrder.Row - 1
grdOrder.Col = 2
'If rsPF_Coff_Line!SPdisc > 0 Then
'    If PF_SPDiscPerc = 0 Then
'        PF_SPDiscPerc = rsPF_Coff_Line!SPdisc
'    Else
'        If PF_SPDiscPerc <> rsPF_Coff_Line!SPdisc And rsPF_SiDettmp.RecordCount > 0 Then
'            MsgBox "Cannot add this line, as it has different SP discount to other lines already on the invoice", vbOKOnly, "Cannot add line"
'            Exit Sub
'        End If
'    End If
'End If
PFRevNo = grdOrder
If txtdealno = "" Then
rsPF_Coff_Line.MoveFirst
rsPF_Coff_Line.Move grdOrder.Row - 1
    PFOrderNo = Trim(txtProjPrefix) + Trim(txtProjNumber)
Else
    PFOrderNo = Trim(txtOrderPrefix) + Trim(txtdealno)
End If
grdOrder.Col = 1
PFLineNo = grdOrder
SPPFInvDet.Show vbModal

PopulateGrdInvoice

End Sub


Private Sub grdOrder_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub Label13_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Screen.MousePointer = 0
End Sub

Private Sub txtAdviceNote_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
If cmbSPTrigger.Visible = True Then
    cmbSPTrigger.SetFocus
Else
    txtSPTriggerDate.SetFocus
End If
End Sub

Private Sub txtCommentToAdd_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
If txtAdviceNote.Enabled Then
    txtAdviceNote.SetFocus
Else
    txtSPTriggerDate.SetFocus
End If
End Sub

Private Sub txtCommentTypeToAdd_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtAdviceNote.SetFocus
End Sub

Private Sub txtDealno_GotFocus()

txtdealno.Tag = txtdealno
DoEvents

If Not IsDate(txtSPTriggerDate) Then
MsgBox "Please enter the delivery date before continuing", vbOKOnly, "Required data"
txtSPTriggerDate.SetFocus
End If

End Sub

Private Sub txtDealno_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)

If Not cr_or_tab Then Exit Sub

If txtProjNumber <> "" Then
    txtProjNumber.SetFocus
Else
    If txtAdviceNote.Enabled = True Then
    txtAdviceNote.SetFocus
    End If
End If
DoEvents

End Sub

Private Sub txtDealno_LostFocus()
On Error GoTo CheckError

txtdealno = UCase(txtdealno)
If Trim(txtdealno) = "" Then
    clearordergrid
    Exit Sub
End If

If txtdealno <> txtdealno.Tag Then
    
    txtProdLine = ""
    txtCustnmbr = ""
    txtSuppnmbr = ""
    txtBOEDays = ""
    txtTerms = ""
    txtCustname = ""
    txtSuppname = ""
    txtVATRate = 0
        
    clearordergrid
    
    Call getOrderHeaderPF(Trim(txtOrderPrefix) & Trim(txtdealno))
    
    'sql$ = "SELECT * FROM dbo_sop_header WHERE " & _
    '        "orderno='" & Trim(txtOrderPrefix) + Trim(txtdealno) & _
    '        "' AND branch='" + gstrBranchNumber + "'"
    'Set rsSopHeadeR = dbCM.OpenRecordset(sql$, dbOpenSnapshot)
    
    If Not rsPFSopHeader.BOF And Not rsPFSopHeader.EOF Then
        'Test for 'MISSING' in codes, do not allow edit if there is one
        If Left(rsPFSopHeader!works, 7) = "MISSING" Then
            MsgBox "The works code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            Exit Sub
        End If
        If Left(rsPFSopHeader!Haulier, 7) = "MISSING" Then
            MsgBox "The haulier code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            Exit Sub
        End If
        If Left(rsPFSopHeader!customer, 7) = "MISSING" Then
            MsgBox "The customer code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            Exit Sub
        End If
        If Left(rsPFSopHeader!Supplier, 7) = "MISSING" Then
            MsgBox "The supplier code for this order is missing, cannot invoice this order.", vbOKOnly, "Setup Problem"
            Exit Sub
        End If
    
    
        rsPFSopHeader.MoveLast
        rsPFSopHeader.MoveFirst
            
        Plot_Data_Reqd = IIf(rsPFSopHeader!PlotDataReqd = 0, False, True)
            
        If grdInvoice.Rows > 0 Then
            If rsPFSopHeader!customer <> txtCustnmbr And Not IsNull(txtCustnmbr) And Trim(txtCustnmbr) <> "" Then
                MsgBox "The order number you entered is for a different customer", vbOKOnly, "Cannot add from order"
                txtdealno = txtdealno.Tag
                txtdealno.Tag = ""
                txtDealno_LostFocus
                Exit Sub
            End If
            
        End If
            
        qsql = "SELECT adrscode FROM RM00102 WHERE custnmbr='" + Trim(rsPFSopHeader!customer) + "' ORDER BY adrscode"
        Set rsPF_DeliveryAddress = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        cmbAddress.Clear
        If rsPF_DeliveryAddress.EOF And rsPF_DeliveryAddress.BOF Then
            MsgBox "No addresses on file in Dynamics for this customer", vbOKOnly, "Missing Data"
        Else
            rsPF_DeliveryAddress.MoveLast
            rsPF_DeliveryAddress.MoveFirst
            Do While Not rsPF_DeliveryAddress.EOF
                cmbAddress.AddItem Trim(rsPF_DeliveryAddress!adrscode)
                rsPF_DeliveryAddress.MoveNext
            Loop
        End If
            
        If Trim(rsPFSopHeader!DelAddrCode) = "" Or IsNull(rsPFSopHeader!DelAddrCode) Or Trim(rsPFSopHeader!DelAddrCode) = gconstFROMHEADER Then
            cmbAddress.AddItem gconstFROMHEADER
            cmbAddress = gconstFROMHEADER
            qsql = "SELECT TX00201.txdtlpct,TX00201.taxdtlid FROM RM00101,TX00102,TX00201 WHERE " & _
            "RM00101.custnmbr='" + rsPFSopHeader!customer + "' AND " & _
            "TX00102.taxschid=RM00101.taxschid AND " & _
            "TX00201.taxdtlid=TX00102.taxdtlid"
            Set rsPF_tmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If Not rsPF_tmp.EOF Then
                txtVATRate = Format(rsPF_tmp!txdtlpct, "#######0.00")
                txtVATCode = Trim(rsPF_tmp!TAXDTLID)
            End If
        Else
            qsql = "SELECT adrscode FROM RM00102 WHERE custnmbr='" + Trim(rsPFSopHeader!customer) + "' AND " & _
                "adrscode='" + IIf(IsNull(rsPFSopHeader!DelAddrCode), "", Trim(rsPFSopHeader!DelAddrCode)) + "'"
            Set rsPF_D = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsPF_D.BOF And rsPF_D.EOF Then
                MsgBox "The delivery address on the order does not exist in Dynamics", vbOKOnly, "Bad Order"
                Exit Sub
            End If
            
            cmbAddress = Trim(rsPFSopHeader!DelAddrCode)
        
            qsql = "SELECT TX00201.txdtlpct,TX00201.taxdtlid FROM RM00102,TX00102,TX00201 WHERE " & _
            "RM00102.custnmbr='" + rsPFSopHeader!customer + "' AND " & _
            "RM00102.adrscode='" + Trim(cmbAddress) + "' AND " & _
            "TX00102.taxschid=RM00102.taxschid AND " & _
            "TX00201.taxdtlid=TX00102.taxdtlid"
            Set rsPF_tmp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If Not rsPF_tmp.EOF Then
                txtVATRate = Format(rsPF_tmp!txdtlpct, "#######0.00")
                txtVATCode = Trim(rsPF_tmp!TAXDTLID)
            End If
        End If
        
        
        If Not IsNull(rsPFSopHeader!SPdisc) And rsPFSopHeader!SPdisc > 0 Then
            MsgBox "This deal has settlement discount at " + Trim(Str(rsPFSopHeader!SPdisc)) + " percent", vbOKOnly, "Note"
        End If
                    
        txtCustnmbr = rsPFSopHeader!customer
        'txtTerms = IIf(IsNull(rsPFSopHeader!CustTermsInWords), "", rsPFSopHeader!CustTermsInWords)
        txtsettdisc = IIf(IsNull(rsPFSopHeader!SPdisc), 0, Format(rsPFSopHeader!SPdisc, "####0.00"))
        
        ' Check that advice note number has not been entered for
        ' this supplier previously
    
        'qsql = "SELECT invoiceno FROM sihead WHERE advicenote='" + txtAdviceNote + "' AND supplier='" + txtSuppnmbr + "'"
        'Set rscheckexist = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        'If rscheckexist.BOF And rscheckexist.EOF Then
            'OK
        'Else
            ' Record is found
        '    MsgBox "The advice note number entered has already been used for this supplier on invoice number: " + Trim(rscheckexist!invoiceno)
        '    txtAdviceNote.Enabled = True
        '    txtAdviceNote.SetFocus
        '    Exit Sub
        'End If
        
        qsql = "SELECT custname,inactive FROM RM00101 WHERE custnmbr=" & _
            "'" + Trim(rsPFSopHeader!customer) + "'"
        Set rsPF_CustMain = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If Not rsPF_CustMain.EOF Then
            txtCustname = rsPF_CustMain!custname
            If rsPF_CustMain!INACTIVE = 1 Then
                MsgBox "The customer on this deal is inactive!", vbOKOnly, "Cannot process"
                Exit Sub
            End If
        End If
    Else
        MsgBox "The order number entered does not exist.", vbOKOnly, "Cannot find order"
        clearordergrid
        Exit Sub
    End If
End If

'****************************************
' Code below is from Call off combo click
'****************************************

Dim LineSource As String, GoodsQty As Currency, PLCOnCoff As Boolean
PLCOnCoff = False
LineSource = "T"
GoodsQty = 0

CallOffStr = "9" + Trim(Str(DatePart("yyyy", Now()))) + Trim(Str(DatePart("m", Now()))) + Trim(Str(DatePart("d", Now())))
glngCallOffNo = Val(CallOffStr)

grdOrder.Clear

If Not IsNull(rsPFSopHeader!ImportantNotes) Or Not IsNull(rsPFSopHeader!CallOffnotes) Then 'Not IsNull(rsPFSopHeader!notes)
    SOP_Note = Trim(rsPFSopHeader!ImportantNotes) & Trim(rsPFSopHeader!CallOffnotes) 'Trim(rsPFSopHeader!notes)
Else
    SOP_Note = ""
End If
CO_Note1 = ""
CO_Note2 = ""
CO_Note3 = ""
If Len(Trim(SOP_Note)) + Len(Trim(CO_Note1)) + Len(Trim(CO_Note2)) + Len(Trim(CO_Note3)) > 0 Then
    StoreImpNotes = Trim(llun(rsPFSopHeader!ImportantNotes))
    StoreCoffNotes = Trim(llun(rsPFSopHeader!CallOffnotes))
    StoreNotes = Trim(llun(rsPFSopHeader!notes))
    StoreHQNotes = Trim(llun(rsPFSopHeader!hqnotes))
    NotesNew.Show vbModal
    btnNotes.Enabled = True
Else
    btnNotes.Enabled = False
End If

If (Trim(rsPFSopHeader!DelAddrCode) = "" Or IsNull(rsPFSopHeader!DelAddrCode)) Then
    If Trim(cmbAddress) = "" Then
        cmbAddress = gconstFROMHEADER
    End If
Else
    If Trim(cmbAddress) = "" Then
        cmbAddress = Trim(rsPFSopHeader!DelAddrCode)
    End If
End If

'Populate grdOrder with all order lines relating to order no



qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
        "comment_no=0 ORDER BY line"
Set rsPF_Coff_Line = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPF_Coff_Line.BOF And rsPF_Coff_Line.EOF Then
    MsgBox "There are no order lines available on this order"
Else
    rsPF_Coff_Line.MoveLast
    rsPF_Coff_Line.MoveFirst
        

    PF_GoodsSuppliedBy = rsPFSopHeader!Supplier
    
    qsql = "SELECT DISTINCT tminvoiceno FROM dbo_sidet WHERE advicenote='" + Trim(txtAdviceNote) + "' AND " & _
        "supplier='" + Trim(PF_GoodsSuppliedBy) + "'"
    Set rsPF_adv = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsPF_adv.BOF And rsPF_adv.EOF) Then
        MsgBox "This advice note has already been used by this supplier.", vbOKOnly, "Cannot Save Invoice"
    End If

    grdOrder.Rows = rsPF_Coff_Line.RecordCount + 1
    grdOrder.FixedRows = 1
    grdOrder.AllowUserResizing = flexResizeColumns
    grdOrder.SelectionMode = flexSelectionByRow
    grdOrder.Cols = 13
    grdOrder.ColWidth(0) = 0
    grdOrder.ColWidth(1) = 500
    grdOrder.ColWidth(2) = 500
    grdOrder.ColWidth(3) = 0
    grdOrder.ColWidth(4) = 0
    grdOrder.ColWidth(5) = 1000
    grdOrder.ColWidth(6) = 700
    grdOrder.ColWidth(7) = 2500
    grdOrder.ColWidth(8) = 600
    grdOrder.ColWidth(9) = 700
    grdOrder.ColWidth(10) = 500
    grdOrder.ColWidth(11) = 800
    
    grdOrder.Row = 0
    grdOrder.Col = 0
    grdOrder.Text = "Suffix"
    grdOrder.Col = 1
    grdOrder.Text = "Line"
    grdOrder.Col = 2
    grdOrder.Text = "Rev"
    grdOrder.Col = 3
    grdOrder.Text = "Works"
    grdOrder.Col = 4
    grdOrder.Text = "Worksname"
    grdOrder.Col = 5
    grdOrder.Text = "Qty"
    grdOrder.Col = 6
    grdOrder.Text = "Product"
    grdOrder.Col = 7
    grdOrder.Text = "Description"
    grdOrder.Col = 8
    grdOrder.Text = "D or E"
    grdOrder.Col = 9
    grdOrder.Text = "Unit SP"
    grdOrder.Col = 10
    grdOrder.Text = "Per"
    grdOrder.Col = 11
    grdOrder.Text = "Discount%"
    x = 1
    Do While Not rsPF_Coff_Line.EOF
        If CDate(Format(txtSPTriggerDate, gconstDDMMYYYY)) >= CDate(Format(rsPF_Coff_Line!date_effective, gconstDDMMYYYY)) Then
            'The sop_line is current
            PFRevNo = "999"
        Else
            'The sop_line is future, need to review revisions
            qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                "line=" + Str(rsPF_Coff_Line!Line) + " AND comment_no=0 AND Inactive = 0 AND rev<>'" + Trim(rsPF_Coff_Line!Rev) + "' ORDER BY date_effective"
            Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            If rsTemp.BOF And rsTemp.EOF Then
                'There is no revision record, so use the sop_lines record
                qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                    "line=" + Str(rsPF_Coff_Line!Line) + " AND comment_no=0"
                Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
                If rsTemp.BOF And rsTemp.EOF Then
                    'Oh dear
                    MsgBox "Cannot find order line for selected call off"
                    Exit Sub
                End If
            End If
            rsTemp.MoveLast
            rsTemp.MoveFirst
            
            PFRevNo = rsTemp!Rev
            
            If rsTemp.RecordCount > 1 Then
                rsTemp.MoveNext
                PFRevNo = rsTemp!Rev
                Do While Not rsTemp.EOF
                    If CDate(Format(rsTemp!date_effective, gconstDDMMYYYY)) > CDate(Format(txtSPTriggerDate, gconstDDMMYYYY)) Then
                        'Last was the current record
                        rsTemp.MovePrevious
                        PFRevNo = rsTemp!Rev
                        Exit Do
                    End If
                    rsTemp.MoveNext
                    If rsPF_Coff_Line.EOF Then
                        'Last was current record
                        rsTemp.MovePrevious
                        PFRevNo = rsTemp!Rev
                        Exit Do
                    End If
                Loop

            End If
            
            
        End If
        grdOrder.Row = x
        grdOrder.Col = 0
        grdOrder.CellAlignment = 0
        grdOrder.Text = "999"
        grdOrder.Col = 1
        grdOrder.CellAlignment = 0
        grdOrder.Text = rsPF_Coff_Line!Line
        grdOrder.Col = 2
        grdOrder.CellAlignment = 0
        grdOrder.Text = PFRevNo 'rsPF_Coff_Line!Rev
        grdOrder.Col = 3
        grdOrder.CellAlignment = 0
        grdOrder.Text = ""
        grdOrder.Col = 4
        grdOrder.CellAlignment = 0
        'grdOrder.Text = rsPF_Coff_Line!worksname
        grdOrder.Col = 5
        grdOrder.CellAlignment = 0
        grdOrder.Text = Format(rsPF_Coff_Line!qty, "########0.000")
        grdOrder.Col = 6
        grdOrder.CellAlignment = 0
        grdOrder.Text = IIf(IsNull(rsPF_Coff_Line!prodcode), "", rsPF_Coff_Line!prodcode)
        grdOrder.Col = 7
        grdOrder.CellAlignment = 0
        grdOrder.Text = rsPF_Coff_Line!description1
        grdOrder.Col = 8
        grdOrder.CellAlignment = 0
        grdOrder.Text = rsPF_Coff_Line!D_OR_E
        grdOrder.Col = 9
        grdOrder.CellAlignment = 6
        If Trim(PFRevNo) = "999" Then
            grdOrder.Text = Format(rsPF_Coff_Line!SPGBP, "#########0.00")
        Else
            qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtdealno) + "' AND " & _
                "line=" + Str(rsPF_Coff_Line!Line) + " AND comment_no=0 AND Inactive = 0 AND rev = '" + PFRevNo + "' ORDER BY date_effective"
            Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
            grdOrder.Text = Format(rsTemp!SPGBP, "#########0.00")
        End If
        grdOrder.Col = 10
        grdOrder.CellAlignment = 0
        grdOrder.Text = IIf(IsNull(rsPF_Coff_Line!SPPer), "", rsPF_Coff_Line!SPPer)
        grdOrder.Col = 11
        grdOrder.CellAlignment = 6
        grdOrder.Text = Format(rsPF_Coff_Line!SPdisc, "#######0.00")
        
        rsPF_Coff_Line.MoveNext
        x = x + 1
    Loop
End If

Exit Sub

CheckError:

If ERR = 3021 Then
MsgBox "The order number entered does not exist.", vbOKOnly, "Cannot find order"
clearordergrid
ERR.Clear
Exit Sub
Else
    MsgBox ERR & " - " & ERR.Description
    ERR.Clear
End If

End Sub



Sub clearordergrid()
If grdOrder.Rows > 0 Then
    grdOrder.FixedRows = 0
End If
grdOrder.Rows = 0
grdOrder.Cols = 0

End Sub

Private Sub txtInvoiceDate_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)

If Not cr_or_tab Then Exit Sub

txtdealno.SetFocus

End Sub

Private Sub txtProdLine_Change()
'populateordergrid
End Sub

Sub RefreshTempTables()

SQL$ = "SELECT * FROM tmp_sidettmp ORDER BY seqno"
Set rsPF_SiDettmp = dbTMP.OpenRecordset(SQL$, dbOpenSnapshot)

qsql = "SELECT * FROM tmp_sidetcmt ORDER BY seqno,commentno"
Set rsPF_SiCmt = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

'recalc invoice totals
Dim x As Long

txtInvGoods = 0#

For x = 1 To grdInvoice.Rows - 1
    grdInvoice.Row = x
    grdInvoice.Col = 10
    If grdInvoice.Text <> "" Then
        txtInvGoods = txtInvGoods + Val(grdInvoice.Text)
    End If
Next x
txtInvGoods = Format(txtInvGoods, "#######0.00")

If PF_SPFrozen = True Then
    grdOrder.Enabled = False
    grdInvoice.Enabled = False
    btnAddComment.Enabled = False
    Command1.Enabled = False
    btnDelall.Enabled = False
Else
    grdOrder.Enabled = True
    grdInvoice.Enabled = True
    btnAddComment.Enabled = True
    Command1.Enabled = True
    btnDelall.Enabled = True
End If
 
End Sub

Sub RestartForm(boolSetFocusToAdviceNote As Boolean)
PF_GoodsSuppliedBy = ""
PF_DiscAmt = 0
PF_SPDiscPerc = 0
PF_SPSeqno = 0
SPCRComments = ""
txtInvGoods = 0#
txtInvGoods = Format(txtInvGoods, "##,###,##0.00")
txtvoltot = 0#
txtvoltot = Format(txtvoltot, "##,###,##0.00")
btnNotes.Enabled = False
SOP_Note = ""
CO_Note1 = ""
CO_Note2 = ""
CO_Note3 = ""
txtAdviceNote = ""
cmbSPTrigger.ListIndex = -1
txtSPTriggerDate = ""
txtInvoiceDate = ""
txtCustnmbr = ""
txtSuppnmbr = ""
txtCustname = ""
txtSuppname = ""
txtBOEDays = 0
txtTerms = ""
txtsettdisc = 0
txtdealno = ""
txtProdLine = ""
txtCommentToAdd = ""
cmbAddress.Clear

'Flush out temp files
FlushTmpFiles

grdOrder.Clear
grdInvoice.Clear
grdOrder.Rows = 0
grdInvoice.Rows = 0

txtInvoiceDate = Format(Now, "DD/MM/YYYY")
txtAdviceNote.Enabled = True

PF_SPScrMode = "A"
PF_SPFrozen = False
cmbSPTrigger.ListIndex = 0

If PF_SPFrozen = True Then
    grdOrder.Enabled = False
    grdInvoice.Enabled = False
    btnAddComment.Enabled = False
Else
    grdOrder.Enabled = True
    grdInvoice.Enabled = True
    btnAddComment.Enabled = True
End If

If boolSetFocusToAdviceNote = True Then
    txtAdviceNote.SetFocus
End If

'Set a new temporary invoice no.
qsql = "SELECT numval FROM dbo_sysnos WHERE numcode='PFIVNO'"
Set rsPF_Sysnos = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPF_Sysnos.BOF And rsPF_Sysnos.EOF Then
    MsgBox "Cannot find 'SysNos' record for 'PFIVNO', Cannot create invoices!", vbOKOnly, "Setup Problem"
    Temp_PF_Inv_No = ""
    Exit Sub
Else
    Temp_PF_Inv_No = "PF" + Trim(Str(rsPF_Sysnos!numval))
    txtPFIVNo = "PF" + Trim(Str(rsPF_Sysnos!numval))
    TSQL = "UPDATE dbo_sysnos SET numval=" + Str(rsPF_Sysnos!numval + 1) + " WHERE numcode='PFIVNO'"
    dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End If

'Set dealno prefix
txtOrderPrefix = gstrBranchLetters
'Set project prefix
txtProjPrefix = "Q" & gstrBranchLetters & "/"

'qsql = "SELECT tmbranchletters FROM dbo_branch WHERE branchcd='" + gstrBranchNumber + "'"
'Set rsb = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'If Not (rsb.BOF And rsb.EOF) Then
'    txtOrderPrefix = Trim(rsb!tmbranchletters)
'Else
'    txtOrderPrefix = ""
'End If

TSQL = "DELETE FROM tmp_sop_revisions"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

TSQL = "DELETE FROM tmp_sidettmp"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

TSQL = "DELETE FROM tmp_sidetcmt"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

If PFViewOnly = True Then
    txtAdviceNote.Enabled = fasle
    txtSPTriggerDate.Enabled = False
    txtInvoiceDate.Enabled = False
    grdOrder.Enabled = False
    txtdealno.Enabled = False
    
    Label12.Enabled = False
    cmbAddress.Enabled = False
    grdOrder.Enabled = False
    txtComment.Enabled = False
    btnAddComment.Enabled = False
    btnsave.Visible = False
    btnsave.Enabled = False
    btnNotes.Visible = False
    btnNotes.Enabled = False
    btnRefresh.Visible = False
    btnRefresh.Enabled = False
    Command1.Enabled = False
    btnDelall.Enabled = False
    btnDelPF.Visible = True
    btnDelPF.Enabled = True
    txtAdviceNote.Text = rsProFormas!AdviceNote
    txtPFIVNo.Text = rsProFormas!TMInvoiceNo
    
    ShowPFInv
    
End If
btnsave.Enabled = True

End Sub

Private Sub txtProjNumber_Change()

txtdealno = ""
DoEvents

End Sub

Private Sub txtProjNumber_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)

If Not cr_or_tab Then Exit Sub

If grdOrder.Enabled = True Then
grdOrder.SetFocus
Else
    txtAdviceNote.SetFocus
End If
DoEvents

End Sub

Private Sub txtProjNumber_LostFocus()

Dim LineSource As String
Dim GoodsQty As Currency
Dim PLCOnCoff As Boolean
Dim x As Long
Dim WhichAddress As Long
Dim WhichAddressNEW As Long

If Trim(txtdealno) <> "" And Trim(txtProjNumber) <> "" Then
MsgBox "ERROR!" & Chr(10) & Chr(10) & "You can only enter either an order or a project not both.", vbCritical, "Please note...."
Exit Sub
End If

txtProjNumber = UCase(txtProjNumber)
If Trim(txtProjNumber) = "" Then
clearordergrid
Exit Sub
End If

If txtProjNumber <> txtProjNumber.Tag Then
    
    'txtProdLine = ""
    txtCustnmbr = ""
    'txtSuppnmbr = ""
    'txtBOEDays = ""
    'txtTerms = ""
    txtCustname = ""
    'txtSuppname = ""
    txtVATRate = 0
        
    clearordergrid
    
    Call GetPFProjHeader(Trim(txtProjPrefix) & Trim(txtProjNumber))
    DoEvents
    
    If rsPFSopHeader.EOF And rsPFSopHeader.BOF Then
    MsgBox "ORDER / PROJECT ERROR!" & Chr(10) & Chr(10) & "Cannot find this order/project and therefore a pro forma invoice cannot be raised.", vbCritical, "Please note...."
    Exit Sub
    End If
    
    'If Trim(Llun(rsPFSopHeader!Customer)) = "" Then
    'MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "There is no customer on this project and therefore a pro forma invoice cannot be raised.", vbCritical, "Please note...."
    'Exit Sub
    'End If
    
    If Not rsPFSopHeader.BOF And Not rsPFSopHeader.EOF Then
        'If Left(rsPFSopHeader!Works, 7) = "MISSING" Then
        'MsgBox "SETUP ERROR!" & Chr(10) & Chr(10) & "The WORKS code for this order is missing, cannot invoice this order.", vbOKOnly, "Please note...."
        'Exit Sub
        'End If
        'If Left(rsPFSopHeader!Haulier, 7) = "MISSING" Then
        'MsgBox "SETUP ERROR!" & Chr(10) & Chr(10) & "The HAULIER code for this order is missing, cannot invoice this order.", vbOKOnly, "Please note...."
        'Exit Sub
        'End If
        If Trim(llun(rsPFSopHeader!SiteAddresscode)) = "" Then
        MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "There is no project/site address select, cannot invoice this project.", vbExclamation, "Please note...."
        Exit Sub
        End If
        'If Left(rsPFSopHeader!Supplier, 7) = "MISSING" Then
        'MsgBox "SETUP ERROR!" & Chr(10) & Chr(10) & "The SUPPLIER code for this order is missing, cannot invoice this order.", vbOKOnly, "Please note...."
        'Exit Sub
        'End If
        If Left(rsPFSopHeader!customer, 7) = "" Then
        MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "There is no customer account, cannot invoice this project.", vbExclamation, "Please note...."
        Exit Sub
        End If

        rsPFSopHeader.MoveLast
        rsPFSopHeader.MoveFirst
        
        PlotDataReqd = False 'IIf(rsPFSopHeader!PlotDataReqd = 0, False, True)
            
        If grdInvoice.Rows > 0 Then
            If rsPFSopHeader!customer <> txtCustnmbr And Not IsNull(txtCustnmbr) And Trim(txtCustnmbr) <> "" Then
                MsgBox "The order number you entered is for a different customer", vbOKOnly, "Cannot add from order"
                txtProjNumber = txtProjNumber.Tag
                txtProjNumber.Tag = ""
                txtProjNumber_LostFocus
                Exit Sub
            End If
        End If
        
        '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
        WhichAddress = -1
        
        
        For WhichAddress = 0 To 13
            Select Case WhichAddress
                Case 0
                    If rsPFSopHeader!QuoteUseThis = True Then
                    WorkCustomer = Trim(llun(rsPFSopHeader!CustomerCode))
                    Exit For
                    End If
                Case 1
                    If rsPFSopHeader!SpecifierUseThis = True Then
                    WorkCustomer = Trim(llun(rsPFSopHeader!SpecifierCode))
                    Exit For
                    End If
                Case 2
                    If rsPFSopHeader!ContractorUseThis = True Then
                    WorkCustomer = Trim(llun(rsPFSopHeader!ContractorCode))
                    Exit For
                    End If
                Case 3, 4, 5, 6, 7
                    If rsPFSopHeader("ContractorUseThis" & WhichAddress - 2) = True Then
                    WorkCustomer = Trim(llun(rsPFSopHeader("ContractorCode" & WhichAddress - 2)))
                    Exit For
                    End If
                Case 8
                    If rsPFSopHeader!SubUseThis = True Then
                    WorkCustomer = Trim(llun(rsPFSopHeader!SubCode))
                    Exit For
                    End If
                Case 9, 10, 11, 12, 13
                    If rsPFSopHeader("SubUseThis" & WhichAddress - 8) = True Then
                    WorkCustomer = Trim(llun(rsPFSopHeader("SubCode" & WhichAddress - 8)))
                    Exit For
                    End If
            End Select
        Next WhichAddress
        
        If WhichAddress > 4 Then
        MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "You have not selected a customer account to use on this pro forma.", vbCritical, "Please note...."
        Exit Sub
        End If
        
        If WhichAddressNEW > 11 Then
        MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "You have not selected a customer account to use on this pro forma.", vbCritical, "Please note...."
        Exit Sub
        End If
        
        If WhichAddress < 0 And WhichAddressNEW < 0 Then
        MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "You have not selected a customer account to use on this pro forma.", vbCritical, "Please note...."
        Exit Sub
        End If
        
        If WorkCustomer = "" Then
        MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "You have not selected a customer account to use on this pro forma.", vbCritical, "Please note...."
        Exit Sub
        End If
        '--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
        
        'Set rsPF_DeliveryAddress = New ADODB.Recordset
        'Set rsPF_DeliveryAddress.ActiveConnection = TMBConnection
        SQL = "SELECT ADRSCODE FROM RM00102"
        SQL = SQL & " WHERE CUSTNMBR = '" & Trim(WorkCustomer) & "'"
        SQL = SQL & " AND STATE <> 'B'"
        SQL = SQL & " AND STATE <> 'X'"
        SQL = SQL & " ORDER BY ADRSCODE"
        Set rsPF_DeliveryAddress = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
        'rsPF_DeliveryAddress_NEW.Open SQL, TMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
        DoEvents
        
        cmbAddress.Clear
        DoEvents
        
        If rsPF_DeliveryAddress.EOF And rsPF_DeliveryAddress.BOF Then
        MsgBox "ADDRESS ERROR!" & Chr(10) & Chr(10) & "No addresses on file in Dynamics for this customer", vbOKOnly, "Please note...."
        Else
            Do While Not rsPF_DeliveryAddress.EOF
                cmbAddress.AddItem Trim(rsPF_DeliveryAddress!adrscode)
                rsPF_DeliveryAddress.MoveNext
            Loop
        End If
            
        If Trim(rsPFSopHeader!DelAddrCode) = "" Or IsNull(rsPFSopHeader!DelAddrCode) Or Trim(rsPFSopHeader!DelAddrCode) = "FROMHEADER" Then
        cmbAddress.AddItem "FROMHEADER"
        cmbAddress = "FROMHEADER"
        
        'Set rsPF_tmp_NEW = New ADODB.Recordset
        'Set rsPF_tmp_NEW.ActiveConnection = TMBConnection
        SQL = "SELECT TX00201.TXDTLPCT, TX00201.TAXDTLID FROM (TX00201"
        SQL = SQL & " INNER JOIN TX00102 ON TX00201.TAXDTLID = TX00102.TAXDTLID)"
        SQL = SQL & " INNER JOIN RM00101 ON TX00102.TAXSCHID = RM00101.TAXSCHID"
        SQL = SQL & " WHERE CUSTNMBR = '" & Trim(WorkCustomer) & "'"
        Set rsPF_tmp = dbTMP.OpenRecordset(SQL, dbOpenSnapshot)
        'rsPF_tmp_NEW.Open SQL, TMBConnectionString, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents
        
        If Not rsPF_tmp.EOF Then
        txtVATRate = Format(rsPF_tmp!txdtlpct, "#######0.00")
        txtVATCode = Trim(rsPF_tmp!TAXDTLID)
        End If
        Else
            'Set rsPF_D = New ADODB.Recordset
            'Set rsPF_D.ActiveConnection = TMBConnection
            SQL = "SELECT ADRSCODE FROM RM00102"
            SQL = SQL & " WHERE CUSTNMBR = '" & Trim(WorkCustomer) & "'"
            SQL = SQL & " AND ADRSCODE = '" & Trim(llun(rsPFSopHeader!DelAddrCode)) & "'"
            Set rsPF_D = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
            'rsPF_D_NEW.Open SQL, TMBConnection, adOpenStatic, adLockOptimistic, adCmdText
            DoEvents
        
            If rsPF_D.BOF And rsPF_D.EOF Then
            MsgBox "DELIVERY ADDRESS ERROR!" & Chr(10) & Chr(10) & "The delivery address on the order does not exist in Dynamics", vbExclamation, "Please note...."
            GoTo FinishItOffNicely
            End If
            
            cmbAddress = Trim(rsPFSopHeader!DelAddrCode)
            DoEvents
        
            'Set rsPF_tmp_NEW = New ADODB.Recordset
            'Set rsPF_tmp_NEW.ActiveConnection = TMBConnection
            SQL = "SELECT TX00201.TXDTLPCT, TX00201.TAXDTLID FROM (TX00201"
            SQL = SQL & " INNER JOIN TX00102 ON TX00201.TAXDTLID = TX00102.TAXDTLID)"
            SQL = SQL & " INNER JOIN RM00102 ON TX00102.TAXSCHID = RM00102.TAXSCHID"
            SQL = SQL & " WHERE CUSTNMBR = '" & Trim(WorkCustomer) & "'"
            SQL = SQL & " AND ADRSCODE = '" & Trim(cmbAddress) & "'"
            Set rsPF_tmp = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
            'rsPF_tmp_NEW.Open SQL, TMBConnectionString, adOpenStatic, adLockOptimistic, adCmdText
            DoEvents

            If Not rsPF_tmp.EOF Then
            txtVATRate = Format(rsPF_tmp!txdtlpct, "#######0.00")
            txtVATCode = Trim(rsPF_tmp!TAXDTLID)
            End If
        End If
        
        
        If LlunNo(rsPFSopHeader!SPdisc) > 0 And LlunNo(rsPFSopHeader!SPdisc) > 0 Then
        MsgBox "SETTLEMENT DISCOUNT FOUND!" & Chr(10) & Chr(10) & "This order has settlement discount at " + Trim(Str(rsPFSopHeader!SPdisc)) + "%", vbInformation, "Please note...."
        End If
                    
        txtCustnmbr = WorkCustomer
        'txtTerms = IIf(IsNull(rsPFSopHeader!CustTermsInWords), "", rsPFSopHeader!CustTermsInWords)
        'txtsettdisc = IIf(IsNull(rsPFSopHeader!SPdisc), 0, Format(rsPFSopHeader!SPdisc, "####0.00"))
        
        ' Check that advice note number has not been entered for
        ' this supplier previously
    
        'qsql = "SELECT invoiceno FROM sihead WHERE advicenote='" + txtAdviceNote + "' AND supplier='" + txtSuppnmbr + "'"
        'Set rscheckexist = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        'If rscheckexist.BOF And rscheckexist.EOF Then
            'OK
        'Else
            ' Record is found
        '    MsgBox "The advice note number entered has already been used for this supplier on invoice number: " + Trim(rscheckexist!invoiceno)
        '    txtAdviceNote.Enabled = True
        '    txtAdviceNote.SetFocus
        '    Exit Sub
        'End If
        
        'Set rsPF_CustMain_NEW = New ADODB.Recordset
        'Set rsPF_CustMain_NEW.ActiveConnection = TMBConnection
        SQL = "SELECT CUSTNAME, INACTIVE FROM RM00101"
        SQL = SQL & " WHERE CUSTNMBR = '" & Trim(WorkCustomer) & "'"
        Set rsPF_CustMain = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
        'rsPF_CustMain_NEW.Open SQL, TMBConnectionString, adOpenStatic, adLockOptimistic, adCmdText
        DoEvents

        If Not rsPF_CustMain.EOF Then
        txtCustname = Trim(rsPF_CustMain!custname)
            If rsPF_CustMain!INACTIVE = 1 Then
                MsgBox "INACTIVE CUSTOMER!" & Chr(10) & Chr(10) & "The customer on this order is inactive and therefore cannot process it.", vbExclamation, "Please note...."
                GoTo FinishItOffNicely
            End If
        End If
    Else
        MsgBox "ORDER NUMBER ERROR!" & Chr(10) & Chr(10) & "The order number entered does not exist.", vbExclamation, "Please note...."
        clearordergrid
        GoTo FinishItOffNicely
    End If
End If

'****************************************
' Code below is from Call off combo click
'****************************************

PLCOnCoff = False
LineSource = "T"
GoodsQty = 0

CallOffStr = "9" + Trim(Str(DatePart("yyyy", Now()))) + Trim(Str(DatePart("m", Now()))) + Trim(Str(DatePart("d", Now())))
glngCallOffNo = Val(CallOffStr)

grdOrder.Clear

'If Not IsNull(rsPFSopHeader!ImportantNotes) Or Not IsNull(rsPFSopHeader!CallOffnotes) Then
'SOP_Note = Trim(rsPFSopHeader!ImportantNotes) & Trim(rsPFSopHeader!CallOffnotes) 'Trim(rsPFSopHeader!notes)
'Else
    SOP_Note = ""
'End If
CO_Note1 = ""
CO_Note2 = ""
CO_Note3 = ""
'If Len(Trim(SOP_Note)) + Len(Trim(CO_Note1)) + Len(Trim(CO_Note2)) + Len(Trim(CO_Note3)) > 0 Then
'    StoreImpNotes = Trim(Llun(rsPFSopHeader!ImportantNotes))
'    StoreCoffNotes = Trim(Llun(rsPFSopHeader!CallOffnotes))
'    StoreNotes = Trim(Llun(rsPFSopHeader!Notes))
'    StoreHQNotes = Trim(Llun(rsPFSopHeader!hqnotes))
'    'NotesNew.Show vbModal
'    btnNotes.Enabled = True
'Else
    btnNotes.Enabled = False
'End If

If (Trim(rsPFSopHeader!DelAddrCode) = "" Or IsNull(rsPFSopHeader!DelAddrCode)) Then
    If Trim(cmbAddress) = "" Then
        cmbAddress = "FROMHEADER"
    End If
Else
    If Trim(cmbAddress) = "" Then
        cmbAddress = Trim(rsPFSopHeader!DelAddrCode)
    End If
End If

'Populate grdOrder with all order lines relating to order no
'Set rsPF_Coff_Line_NEW = New ADODB.Recordset
'Set rsPF_Coff_Line_NEW.ActiveConnection = TMBInvConnection
SQL = "SELECT *, dbo_QuoteLines.Quantity AS Qty, dbo_QuoteLines.ProductCode AS ProdCode, dbo_QuoteLines.D_E AS D_Or_E, dbo_QuoteLines.SPDiscount AS SPDisc, dbo_QuoteLines.GoodsPer AS BPPer, dbo_QuoteLines.HaulagePer AS HaulPer,"
SQL = SQL & " dbo_QuoteLines.SpecialCode AS SizeShape, dbo_QuoteLines.BrickCode AS AnalysisCode,"
SQL = SQL & " dbo_QuoteLines.GoodsDiscount1 AS GoodsDisc1, dbo_QuoteLines.GoodsDiscount2 AS GoodsDisc2, dbo_QuoteLines.GoodsDiscount3 AS GoodsDisc3,"
'SQL = SQL & " dbo_QuoteLines.CraneDiscount1 AS CraneDisc1, dbo_QuoteLines.CraneDiscount2 AS CraneDisc2, dbo_QuoteLines.CraneDiscount3 AS CraneDisc3,"
SQL = SQL & " dbo_QuoteLines.PackingGBP AS BandGBP,"
'SQL = SQL & " dbo_QuoteLines.PackingDiscount1 AS BandDisc1, dbo_QuoteLines.PackingDiscount2 AS BandDisc2, dbo_QuoteLines.PackingDiscount3 AS BandDisc3,"
SQL = SQL & " dbo_QuoteLines.HaulageGBP AS HaulGBP,"
SQL = SQL & " dbo_QuoteLines.HaulageDiscount1 AS HaulDisc1, dbo_QuoteLines.HaulageDiscount2 AS HaulDisc2, dbo_QuoteLines.HaulageDiscount3 AS HaulDisc3"
SQL = SQL & " FROM dbo_QuoteLines"
SQL = SQL & " WHERE QuoteNo = '" & Trim(txtProjPrefix) & Trim(txtProjNumber) & "'"
SQL = SQL & " AND Version = '" & Trim(rsPFSopHeader!Version) & "'"
SQL = SQL & " AND MID(CommentType, 1, 1) = 'P'"
SQL = SQL & " ORDER BY Line"
Set rsPF_Coff_Line = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
'rsPF_Coff_Line_NEW.Open SQL, TMBInvConnectionString, adOpenStatic, adLockOptimistic, adCmdText
DoEvents
'qsql = "SELECT * FROM dbo_sop_lines WHERE orderno='" + Trim(txtOrderPrefix) + Trim(txtDealno) + "' AND " & _
'        "comment_no=0 ORDER BY line"
'Set rsPF_Coff_Line_NEW = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPF_Coff_Line.BOF And rsPF_Coff_Line.EOF Then
MsgBox "ORDER LINE ERROR!" & Chr(10) & Chr(10) & "There are no order lines available on this order", vbExclamation, "Please note...."
GoTo FinishItOffNicely
Else
    rsPF_Coff_Line.MoveLast
    rsPF_Coff_Line.MoveFirst
    DoEvents

    PF_GoodsSuppliedBy = Trim(rsPFSopHeader!Supplier)
    DoEvents
    
    'Set rsPF_adv_NEW = New ADODB.Recordset
    'Set rsPF_adv_NEW.ActiveConnection = TMBInvConnection
    SQL = "SELECT DISTINCT TMInvoiceNo FROM dbo_sidet"
    SQL = SQL & " WHERE AdviceNote = '" & Trim(txtAdviceNote) & "'"
    SQL = SQL & " AND Supplier = '" & Trim(PF_GoodsSuppliedBy) & "'"
    Set rsPF_adv = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
    'rsPF_adv_NEW.Open SQL, TMBInvConnectionString, adOpenStatic, adLockOptimistic, adCmdText
    DoEvents
    'qsql = "SELECT DISTINCT tminvoiceno FROM dbo_sidet WHERE advicenote='" + Trim(txtAdviceNote) + "' AND " & _
    '    "supplier='" + Trim(PF_GoodsSuppliedBy) + "'"
    'Set rsPF_adv_NEW = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If Not (rsPF_adv.BOF And rsPF_adv.EOF) Then
    MsgBox "ADVICE NOTE ERROR!" & Chr(10) & Chr(10) & "This advice note has already been used by this supplier.", vbExclamation, "Please note...."
    GoTo FinishItOffNicely
    End If

    grdOrder.Rows = rsPF_Coff_Line.RecordCount + 1
    grdOrder.FixedRows = 1
    grdOrder.AllowUserResizing = flexResizeColumns
    grdOrder.SelectionMode = flexSelectionByRow
    grdOrder.Cols = 13
    grdOrder.ColWidth(0) = 0
    grdOrder.ColWidth(1) = 500
    grdOrder.ColWidth(2) = 500
    grdOrder.ColWidth(3) = 0
    grdOrder.ColWidth(4) = 0
    grdOrder.ColWidth(5) = 1000
    grdOrder.ColWidth(6) = 700
    grdOrder.ColWidth(7) = 2500
    grdOrder.ColWidth(8) = 600
    grdOrder.ColWidth(9) = 700
    grdOrder.ColWidth(10) = 500
    grdOrder.ColWidth(11) = 800
    
    grdOrder.Row = 0
    grdOrder.Col = 0
    grdOrder.Text = "Suffix"
    grdOrder.Col = 1
    grdOrder.Text = "Line"
    grdOrder.Col = 2
    grdOrder.Text = "Rev"
    grdOrder.Col = 3
    grdOrder.Text = "Works"
    grdOrder.Col = 4
    grdOrder.Text = "Worksname"
    grdOrder.Col = 5
    grdOrder.Text = "Qty"
    grdOrder.Col = 6
    grdOrder.Text = "Product"
    grdOrder.Col = 7
    grdOrder.Text = "Description"
    grdOrder.Col = 8
    grdOrder.Text = "D or E"
    grdOrder.Col = 9
    grdOrder.Text = "Unit SP"
    grdOrder.Col = 10
    grdOrder.Text = "Per"
    grdOrder.Col = 11
    grdOrder.Text = "Discount%"
    x = 1
    Do While Not rsPF_Coff_Line.EOF
        grdOrder.Row = x
        grdOrder.Col = 0
        grdOrder.CellAlignment = 0
        grdOrder.Text = ""
        grdOrder.Col = 1
        grdOrder.CellAlignment = 0
        grdOrder.Text = LlunNo(rsPF_Coff_Line!Line)
        grdOrder.Col = 2
        grdOrder.CellAlignment = 0
        grdOrder.Text = Trim(llun(rsPF_Coff_Line!Version))
        grdOrder.Col = 3
        grdOrder.CellAlignment = 0
        grdOrder.Text = ""
        grdOrder.Col = 4
        grdOrder.CellAlignment = 0
        'grdOrder.Text = rsPF_Coff_Line!worksname
        grdOrder.Col = 5
        grdOrder.CellAlignment = 0
        grdOrder.Text = Format(rsPF_Coff_Line!qty, "########0.000")
        grdOrder.Col = 6
        grdOrder.CellAlignment = 0
        grdOrder.Text = Trim(llun(rsPF_Coff_Line!prodcode))
        grdOrder.Col = 7
        grdOrder.CellAlignment = 0
        grdOrder.Text = Trim(llun(rsPF_Coff_Line!description1))
        grdOrder.Col = 8
        grdOrder.CellAlignment = 0
        grdOrder.Text = Trim(llun(rsPF_Coff_Line!D_OR_E))
        grdOrder.Col = 9
        grdOrder.CellAlignment = 6
        grdOrder.Text = Format(rsPF_Coff_Line!SPGBP, "#########0.00")
        grdOrder.Col = 10
        grdOrder.CellAlignment = 0
        grdOrder.Text = Trim(llun(rsPF_Coff_Line!SPPer))
        grdOrder.Col = 11
        grdOrder.CellAlignment = 6
        grdOrder.Text = Format(rsPF_Coff_Line!SPdisc, "#######0.00")
        
        rsPF_Coff_Line.MoveNext
        x = x + 1
    Loop
End If

Screen.MousePointer = 1
DoEvents

Exit Sub

FinishItOffNicely:

txtdealno = ""
DoEvents

Screen.MousePointer = 1
DoEvents

End Sub

Private Sub txtSPTriggerDate_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)

If Not cr_or_tab Then Exit Sub

txtInvoiceDate.SetFocus

End Sub

Sub PopulateGrdInvoice()

grdInvoice.Clear
grdInvoice.Rows = 1
grdInvoice.Row = 0
grdInvoice.Cols = 12
grdInvoice.FixedCols = 0
grdInvoice.AllowUserResizing = flexResizeColumns
grdInvoice.SelectionMode = flexSelectionByRow
grdInvoice.ColWidth(0) = 800
grdInvoice.ColWidth(1) = 800
grdInvoice.ColWidth(2) = 500
grdInvoice.ColWidth(3) = 500
grdInvoice.ColWidth(4) = 600
grdInvoice.ColWidth(5) = 2500
grdInvoice.ColWidth(6) = 500
grdInvoice.ColWidth(7) = 800
grdInvoice.ColWidth(8) = 1000
grdInvoice.ColWidth(9) = 700
grdInvoice.ColWidth(10) = 1000
grdInvoice.ColWidth(11) = 800


qsql = "SELECT * FROM tmp_sidettmp ORDER BY seqno"
Set rsPF_SiDettmp = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)
qsql = "SELECT * FROM tmp_sidetcmt ORDER BY seqno,commentno"
Set rsPF_SiCmt = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

If rsPF_SiDettmp.BOF And rsPF_SiDettmp.EOF Then
    If rsPF_SiCmt.BOF And rsPF_SiCmt.EOF Then
        grdInvoice.Clear
        grdInvoice.Rows = 0
        grdInvoice.Cols = 0
        Exit Sub
    End If
End If
        
If Not (rsPF_SiDettmp.EOF And rsPF_SiDettmp.BOF) Then
    rsPF_SiDettmp.MoveLast
    rsPF_SiDettmp.MoveFirst
End If
        
If Not (rsPF_SiCmt.BOF And rsPF_SiCmt.EOF) Then
    rsPF_SiCmt.MoveLast
    rsPF_SiCmt.MoveFirst
    grdInvoice.Rows = rsPF_SiDettmp.RecordCount + rsPF_SiCmt.RecordCount + 1
    grdInvoice.FixedRows = 1
    grdInvoice.Row = 0
    If rsPF_SiCmt!seqno = 0 Then
        'These are comments for before the product lines
        Do While rsPF_SiCmt!seqno = 0
            grdInvoice.Row = grdInvoice.Row + 1
            grdInvoice.Col = 4
            grdInvoice.CellAlignment = 0
            grdInvoice.Text = Trim(Str(rsPF_SiCmt!commentno))
            grdInvoice.Col = 5
            grdInvoice.CellAlignment = 0
            grdInvoice.Text = Trim(rsPF_SiCmt!commenttext)
            grdInvoice.Col = 6
            grdInvoice.CellAlignment = 0
            grdInvoice.Text = "C"
            rsPF_SiCmt.MoveNext
            If rsPF_SiCmt.EOF Then Exit Do
        Loop
    End If
Else
    grdInvoice.Rows = rsPF_SiDettmp.RecordCount + 1
    grdInvoice.FixedRows = 1
    grdInvoice.Row = 0
End If

grdInvoice.Tag = grdInvoice.Row
grdInvoice.Row = 0
grdInvoice.Col = 0
grdInvoice.Text = "Order"
grdInvoice.Col = 1
grdInvoice.Text = "Call Off"
grdInvoice.Col = 2
grdInvoice.Text = "Suffix"
grdInvoice.Col = 3
grdInvoice.Text = "Line"
grdInvoice.Col = 4
grdInvoice.Text = "Product"
grdInvoice.Col = 5
grdInvoice.Text = "Description"
grdInvoice.Col = 6
grdInvoice.Text = "D or E"
grdInvoice.Col = 7
grdInvoice.Text = "Qty Delivered"
grdInvoice.Col = 8
grdInvoice.Text = "Unit SP"
grdInvoice.Col = 9
grdInvoice.Text = "Per"
grdInvoice.Col = 10
grdInvoice.Text = "Line SP"
grdInvoice.Col = 11
grdInvoice.Text = "Discount%"
grdInvoice.Row = grdInvoice.Tag

Do While Not rsPF_SiDettmp.EOF
    
    grdInvoice.Row = grdInvoice.Row + 1
    grdInvoice.Col = 0
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsPF_SiDettmp!Orderno)
    grdInvoice.Col = 1
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(Str(rsPF_SiDettmp!coff_no))
    grdInvoice.Col = 2
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsPF_SiDettmp!COFF_Suffix)
    grdInvoice.Col = 3
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsPF_SiDettmp!Line)
    grdInvoice.Col = 4
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = IIf(IsNull(rsPF_SiDettmp!prodcode), "", Trim(rsPF_SiDettmp!prodcode))
    grdInvoice.Col = 5
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsPF_SiDettmp!Desc1)
    grdInvoice.Col = 6
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsPF_SiDettmp!DorE)
    grdInvoice.Col = 7
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Format(rsPF_SiDettmp!qty, "########0.000")
    grdInvoice.Col = 8
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Format(rsPF_SiDettmp!SPGBP, "########0.00")
    grdInvoice.Col = 9
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Trim(rsPF_SiDettmp!Per)
    grdInvoice.Col = 10
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Format(rsPF_SiDettmp!SPLineValGBP, "#########0.00")
    grdInvoice.Col = 11
    grdInvoice.CellAlignment = 0
    grdInvoice.Text = Format(rsPF_SiDettmp!SPdisc, "########0.00")
    'Now, check to see if there are any comment lines for this invoice line
    If Not (rsPF_SiCmt.BOF And rsPF_SiCmt.EOF) Then
        rsPF_SiCmt.MoveFirst
        rsPF_SiCmt.FindFirst "seqno=" + Trim(Str(rsPF_SiDettmp!seqno))
        If rsPF_SiCmt.NoMatch = False Then
            'There were some comments, so add them to the grid now
            Do While rsPF_SiCmt!seqno = rsPF_SiDettmp!seqno
                grdInvoice.Row = grdInvoice.Row + 1
                grdInvoice.Col = 4
                grdInvoice.CellAlignment = 0
                grdInvoice.Text = Trim(Str(rsPF_SiCmt!commentno))
                grdInvoice.Col = 5
                grdInvoice.CellAlignment = 0
                grdInvoice.Text = Trim(rsPF_SiCmt!commenttext)
                grdInvoice.Col = 6
                grdInvoice.CellAlignment = 0
                grdInvoice.Text = "C"
                rsPF_SiCmt.MoveNext
                If rsPF_SiCmt.EOF Then Exit Do
            Loop
        End If
    End If
    
    rsPF_SiDettmp.MoveNext
Loop

RecalcGoodsTot

End Sub

Sub RecalcGoodsTot()

'recalc invoice totals
Dim x As Long

txtInvGoods = 0#

For x = 1 To grdInvoice.Rows - 1
    grdInvoice.Row = x
    grdInvoice.Col = 10
    If grdInvoice.Text <> "" Then
        txtInvGoods = txtInvGoods + Val(grdInvoice.Text)
    End If
Next x
txtInvGoods = Format(txtInvGoods, "#######0.00")

End Sub

Sub ShowPFInv()

'Check pfsihead for record matching
'if found, populate screen with it
qsql = "SELECT * FROM dbo_pfsihead WHERE advicenote='" + Trim(txtAdviceNote) + "' AND " & _
    "branch='" + gstrBranchNumber + "' AND tminvoiceno='" + Trim(txtPFIVNo) + "'"
Set rsPF_Invhead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPF_Invhead.EOF And rsPF_Invhead.BOF Then
    MsgBox "Cannot find Pro Forma Invoice!", vbOKOnly, "Missing Data"
    Exit Sub
End If

'Populate screen fields, recordsets and grids
Temp_PF_Inv_No = Trim(rsPF_Invhead!TMInvoiceNo)
txtAdviceNote = Trim(rsPF_Invhead!AdviceNote)
txtInvoiceDate = Format(rsPF_Invhead!TMInvoiceDate, "DD/MM/YYYY")
txtSPTriggerDate = Format(rsPF_Invhead!DeliveryDate, "DD/MM/YYYY")
PF_SPDiscPerc = rsPF_Invhead!DiscPerc

TSQL = "INSERT INTO tmp_sidettmp SELECT * FROM dbo_pfsidet WHERE tminvoiceno='" + Trim(rsPF_Invhead!TMInvoiceNo) + "' ORDER BY seqno"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
TSQL = "INSERT INTO tmp_sidetcmt SELECT * FROM dbo_pfsidetcmt WHERE tminvoiceno='" + Trim(rsPF_Invhead!TMInvoiceNo) + "' ORDER BY seqno,commentno"
dbTMP.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
SQL$ = "SELECT * FROM tmp_sidettmp ORDER BY seqno"
Set rsPF_SiDettmp = dbTMP.OpenRecordset(SQL$, dbOpenSnapshot)
qsql = "SELECT * FROM tmp_sidetcmt ORDER BY seqno,commentno"
Set rsPF_SiCmt = dbTMP.OpenRecordset(qsql, dbOpenSnapshot)

If Not rsPF_SiDettmp.EOF Then
    rsPF_SiDettmp.MoveLast
    PF_SPSeqno = rsPF_SiDettmp!seqno + 1
    rsPF_SiDettmp.MoveFirst
    txtOrderPrefix = Left(Trim(rsPF_SiDettmp!Orderno), 2)
    txtdealno = Mid(Trim(rsPF_SiDettmp!Orderno), 3)
    txtDealno_LostFocus
    cmbAddress = Trim(rsPF_Invhead!DelAddrCode)
Else
    PF_SPSeqno = 0
End If

If Not rsPF_SiCmt.EOF Then
    rsPF_SiCmt.MoveLast
    rsPF_SiCmt.MoveFirst
End If

txtAdviceNote.Enabled = False
PF_SPScrMode = "E"
PopulateGrdInvoice

End Sub
