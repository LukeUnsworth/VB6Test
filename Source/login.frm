VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.Ocx"
Begin VB.Form Login 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Taylor Maxwell & Co Ltd"
   ClientHeight    =   2070
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   2820
   ControlBox      =   0   'False
   Icon            =   "login.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2070
   ScaleWidth      =   2820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtProgress 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   105
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2415
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   1470
      TabIndex        =   3
      Top             =   1005
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   315
      Left            =   120
      TabIndex        =   2
      Top             =   1005
      Width           =   1215
   End
   Begin VB.TextBox txtPwd 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1470
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   540
      Width           =   1215
   End
   Begin VB.TextBox txtUserid 
      Height          =   315
      Left            =   1470
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.ComboBox cmbDbs 
      Height          =   315
      ItemData        =   "login.frx":000C
      Left            =   2790
      List            =   "login.frx":000E
      TabIndex        =   4
      TabStop         =   0   'False
      Text            =   "TMY"
      Top             =   3195
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ComboBox cboCompanyName 
      Height          =   315
      ItemData        =   "login.frx":0010
      Left            =   1455
      List            =   "login.frx":0012
      Style           =   2  'Dropdown List
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   3195
      Width           =   2580
   End
   Begin ComctlLib.ProgressBar ProgressBar1 
      Height          =   315
      Left            =   120
      TabIndex        =   10
      Top             =   1560
      Width           =   2580
      _ExtentX        =   4551
      _ExtentY        =   556
      _Version        =   327682
      Appearance      =   1
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "User ID:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   165
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Password:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   585
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Company:"
      Height          =   255
      Left            =   75
      TabIndex        =   5
      Top             =   3240
      Width           =   1335
   End
End
Attribute VB_Name = "Login"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cboCompanyName_Click()

cmbDbs.ListIndex = cboCompanyName.ListIndex

End Sub

Private Sub cmbDbs_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
txtUserid.SetFocus
End Sub

Private Sub cmdOK_Click()

If txtUserid = "SEJ" Or txtUserid = "ADD" Or txtUserid = "CIM" Or txtUserid = "GXN" Then GoTo SkipLoginChecks
If Command = "ProFormaReport" Then GoTo SkipLoginChecks
If Command = "AUTO_WKYANTINC" Then GoTo SkipLoginChecks
If Left(Command, 5) = "H_INV" Then GoTo SkipLoginChecks 'Skip login check if coming from hub invoicing

GoTo SkipLoginChecks

If Not LoginVerified(txtUserid.Text, txtPwd.Text) Then
Screen.MousePointer = 1
DoEvents
MsgBox "LOGIN FAILED!" & Chr(10) & Chr(10) & "Please try again.", vbExclamation, "Please note...."
txtPwd.SetFocus
txtPwd.SelStart = 0
txtPwd.SelLength = Len(txtPwd)
DoEvents
Exit Sub
End If

SkipLoginChecks:

On Error Resume Next

Me.Height = 2460 '2535 '1860
ProgressBar1.Min = 0
ProgressBar1.Max = 80
ProgressBar1.value = 0
DoEvents

'Me.BackColor = vbYellow
'If cmbDbs = Empty Then
'    MsgBox "Please select a database", vbOKOnly, "Database Error"
'    Exit Sub
'End If
    
'gstrCompanyID will be set by drop down related to db
gstrCompanyID = "TMB" 'cmbDbs.Text

DBName = "TMB" 'Trim(cmbDbs)
DBUser = Trim(txtUserid)
DBPwd = "Alls0rts" '"bowie" 'Trim(txtPwd)

If UCase(Trim(DBUser)) = "SEJ" Then
    If Len(Trim(Dir("C:\Users\SEJ\OneDrive - Taylor Maxwell Group Ltd\Data\LinkTMB.mdb"))) <> 0 Then
    DBPath = "C:\Users\SEJ\OneDrive - Taylor Maxwell Group Ltd\Data\"
    Else
        If Len(Trim(Dir("D:\OneDrive - Taylor Maxwell Group Ltd\Data\LinkTMB.mdb"))) <> 0 Then
        DBPath = "D:\OneDrive - Taylor Maxwell Group Ltd\Data\"
        End If
    End If
End If

'TESTING
'DBUser = "VLW"

cmdOK.Enabled = False

' Now we create a jet database to hold attachments
' to the SQL Server tables.
' When schemas are finalised, this database can
' be created once.

'Close any previously opened data objects
'(also closes file handles to linkdb.mdb)
Set dbCM = Nothing
Set wsCM = Nothing
Set dbTMP = Nothing
Set wsTMP = Nothing

'Set wsCM = DBEngine.Workspaces(0)
'Set dbCM = wsCM.OpenDatabase(DBPath + "Link" + DBName + ".mdb") 'testing
'Set wsTMP = DBEngine.Workspaces(0)
'Set dbTMP = wsTMP.OpenDatabase(DBPath + "Temp" + DBName + ".mdb")

'Copy temp table to the desktop for each user
'If ComputerName = "TM02027" Then ' TS Users
    FileCopy "C:\BrickInvoicing\TEMPTMB.mdb", Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Documents\TEMPTMB.mdb"
    Set wsTMP = DBEngine.Workspaces(0)
    Set dbTMP = wsTMP.OpenDatabase(Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Documents\TEMPTMB.mdb")
'Else
'    Set wsTMP = DBEngine.Workspaces(0)
'    Set dbTMP = wsTMP.OpenDatabase(DBPath + "Temp" + Trim(DBName) + ".mdb")
'End If

' Open the databases linktmx and temptmx.mdb for chosen company
Set wsCM = DBEngine.Workspaces(0)
Set dbCM = wsCM.OpenDatabase(DBPath & "Link" & Trim(DBName) & ".mdb")

' Note that DSN name is as per Database name
' this is convenient. It may be practical to store
' names and passwords in ini files??
gstrWork = "ODBC;DSN=" + Trim(DBName) + "Inv;UID=" + "HUB" + _
      ";PWD=" + Trim(DBPwd) + ";DATABASE=" + Trim(DBName) + "Inv;"

    ProgressBar1.value = 10
    DoEvents

txtProgress = "Links open"
DoEvents

' Link to TMBInv database

Set gtdfWork = dbCM.CreateTableDef("z")
gtdfWork.Connect = gstrWork
gtdfWork.SourceTableName = "coff_works"
For i = 1 To dbCM.TableDefs.Count
    If dbCM.TableDefs(i - 1).Name = "z" Then dbCM.TableDefs.Delete "z"
Next i
dbCM.TableDefs.Append gtdfWork
dbCM.CreateTableDef

gstrWork = "ODBC;DSN=" + Trim(DBName) + ";UID=" + "HUB" + _
      ";PWD=" + Trim(DBPwd) + ";DATABASE=" + Trim(DBName) + ";"

    ProgressBar1.value = 20
    DoEvents


txtProgress = "TMBInv open"

' Link to TMB database

Set gtdfWork = dbCM.CreateTableDef("SY00600")
gtdfWork.Connect = gstrWork
gtdfWork.SourceTableName = "SY00600"
dbCM.TableDefs.Delete "SY00600"
dbCM.TableDefs.Append gtdfWork
dbCM.CreateTableDef

    ProgressBar1.value = 30
    DoEvents
    



txtProgress = "TMB open"
DoEvents

' Link to DYNAMICS database for SY01400 user names and groups

' 7/3/2001 - trim(dbname) changed to eEnterprise in next line
gstrWork = "ODBC;DSN=" + "Dynamics" + ";UID=" + "HUB" + _
      ";PWD=" + Trim(DBPwd) + ";DATABASE=DYNAMICS;"

Set gtdfWork = dbCM.CreateTableDef("d")
gtdfWork.Connect = gstrWork
gtdfWork.SourceTableName = "SY01400"
dbCM.TableDefs.Delete "d"
dbCM.TableDefs.Append gtdfWork
dbCM.CreateTableDef

    ProgressBar1.value = 40
    DoEvents

'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'TESTING
'DBUser = "LZS"
'If Trim(DBUser) <> Trim(txtUserid) Then
'MsgBox "User name changed to " & DBUser, vbCritical, "DONT USE"
'End If
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

txtProgress = "Dynamics open"
DoEvents

gboolLoggedInOk = True


' get user class from Dynamics table SY01400
'gstrUSERNAME = UCase(Left(txtUserid, 3))
'gstrUSERNAME = UCase(Trim(DBUser))
qsql = "SELECT * FROM SY01400 WHERE USERID = '" & DBUser & "'"
'qsql = "SELECT * FROM SY01400 WHERE USERID = '" & gstrUSERNAME & "'"
'qsql = "SELECT * FROM SY01400 WHERE USERID = '" & UCase(DBUser) & "'"
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTemp.BOF And rsTemp.EOF Then
  MsgBox "Copy linkxxx.mdb again", , "I cant find a record for you in SY01400"
  GoTo bad_login
End If

UserFullName = Trim(llun(rsTemp!UserName))
DoEvents

''''''''''''TESTING
''''''''''''UserFullName = "SEJ"
''''''''''''gstrUSRCLASS = "DIRECTOR"

gstrUSRCLASS = UCase(Trim(rsTemp!USRCLASS))
'If UCase(Trim(gstrUSRCLASS)) = "DEAL" Then GoTo login_ok
'If UCase(Trim(gstrUSRCLASS)) = "SUPER" Then GoTo login_ok
'If UCase(Trim(gstrUSRCLASS)) = "ACCOUNTS" Then GoTo login_ok
'If UCase(Trim(gstrUSRCLASS)) = "DIRECTOR" Then GoTo login_ok
'If UCase(Trim(gstrUSRCLASS)) = "MANAGER" Then GoTo login_ok
'' some tests on gstrusrclass now moved to menu_activate to conform with xmlInvoice
'If UCase(Trim(gstrUSRCLASS)) = gconstBRANCH Or UCase(Trim(gstrUSRCLASS)) = gconstCREDIT Then GoTo login_ok
Select Case Trim(gstrUSRCLASS)
    Case gconstCREDIT, gconstADMINMANAGER, gconstCOMMERCIAL, gconstHW, _
         gconstPOSTORDER, gconstPREORDER, gconstSALES, gconstSALESMANAGER, gconstSTOCK, gconstDIRECTOR, _
         gconstIT, gconstACCOUNTS
    Case Else
bad_login:
        MsgBox "User " & DBUser & " is not authorised to run Invoicing", vbCritical, "Sorry"
        End
End Select

    ProgressBar1.value = 50
    DoEvents



txtProgress = "SY01400 open"
DoEvents

'*******
On Error GoTo 0
'*********

'Populate rsAllSuppliers
qsql = "SELECT vendorid,vendname,vndclsid FROM PM00200 WHERE vndclsid <>'NON TRADE' "
qsql = qsql & " AND HOLD <>1"
qsql = qsql & " AND VENDSTTS =1"
qsql = qsql & " ORDER BY vendorid "
Set rsAllSuppliers = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsAllSuppliers.RecordCount = 0 Then
    MsgBox "No suppliers found in Dynamics!", vbOKOnly, "No Data"
Else
    rsAllSuppliers.MoveLast
    rsAllSuppliers.MoveFirst
End If

txtProgress = "Suppliers Read"
DoEvents

    ProgressBar1.value = 60
    DoEvents

'Populate rsAllCustomers with all active customers
qsql = "SELECT CUSTNMBR, CUSTNAME, BANKNAME, CUSTCLAS, SALSTERR FROM RM00101"
qsql = qsql & " WHERE INACTIVE = 0"
qsql = qsql & " ORDER BY custnmbr"
Set rsAllCustomers = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsAllCustomers.BOF And rsAllCustomers.EOF Then
    MsgBox "No customers found in Dynamics!", vbOKOnly, "No Data"
Else
    rsAllCustomers.MoveLast
    rsAllCustomers.MoveFirst
End If

txtProgress = "Customers Read"
DoEvents

    ProgressBar1.value = 70
    DoEvents

' PLCQty is part load size for a warning message
Call getSysNos("PLCBRICKS")
If OK Then
    PLCQty = rsSysNos!numval
Else
    PLCQty = 6000
End If

txtProgress = "Part Load size read"
DoEvents

    ProgressBar1.value = 80
    DoEvents
        
' 11/03 load (VAT) tax details into arrays
qsql = "SELECT * FROM TX00201"
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
rsTemp.MoveLast
rsTemp.MoveFirst
ReDim garrTaxCodes(rsTemp.RecordCount)
ReDim garrTaxRates(rsTemp.RecordCount)
ReDim garrTaxActIndx(rsTemp.RecordCount)
ReDim garrTXDTLTYP(rsTemp.RecordCount)
'Dim i As Integer
For i = 1 To rsTemp.RecordCount
  garrTaxCodes(i) = rsTemp!TAXDTLID
  garrTaxRates(i) = rsTemp!txdtlpct
  garrTaxActIndx(i) = rsTemp!actindx
  garrTXDTLTYP(i) = rsTemp!TXDTLTYP
  rsTemp.MoveNext
Next i

txtProgress = "Tax Codes Read"
DoEvents

' Set global dates PLstartDate and PLEndDate to earliest and latest dates for open periods
If Login.Tag <> "EDI" Then
    If Not SetOpenPeriodDates("PURCHASES") Then
    MsgBox "Problem with PL open periods", , "Invoicing cant start"
    End
    End If
End If
DoEvents

' Set global dates gdteSLPeriod1StartDate and gdteSLPeriod2EndDate to earliest and latest dates for open periods
If Login.Tag <> "EDI" Then
    If Not SetOpenPeriodDates("SALES") Then
    MsgBox "Problem with SL open periods", , "Invoicing cant start"
    End
    End If
End If
DoEvents

txtProgress = "Open periods set"
DoEvents

' make recordset of currency records
TSQL = "SELECT * FROM MC40200 ORDER BY CURNCYID"
Set rsCurrency = dbCM.OpenRecordset(TSQL, dbOpenSnapshot)
If rsCurrency.EOF Then
  MsgBox "", , "Cant find any currency records"
  Exit Sub
End If
rsCurrency.MoveLast
'MsgBox rsCurrency.RecordCount, , "Currency records"

Call getlngDebtorGLIndex

'Check if auto run and open the correct screen
Select Case Command
    Case "ProFormaReport"
        frmProFormaReport.Show vbModal
        End
    Case "AUTO_WKYANTINC"
        DailySR.Show vbModal
        Unload menu
        Unload Me
        End
        
'GXN: 17/01/2024: Temporary fix for Invoicing in HUB callback

'Remove Holds
    Case "H_INV_RemoveHolds"
        BranchSelect.Show vbModal
        RemoveHolds.Show vbModal
        Unload menu
        Unload Me
        End
        
'Daily Sales Report
    Case "H_INV_DailySR"
        DailySR.Show vbModal
        Unload menu
        Unload Me
        End

'Reports
    Case "H_INV_PackagingWaste"
        PackagingWaste.Show vbModal
        Unload menu
        Unload Me
        End
        
    Case "H_INV_SalespersonSplits"
        frmSalespersonSplits.Show vbModal
        Unload menu
        Unload Me
        End
        
    Case "H_INV_InsuranceHaulierSpreadsheet"
        Call menu.mnuInsuranceHaulierSpreadsheet_Click
        Unload menu
        Unload Me
        End
        
    Case "H_INV_InsuranceWorksSpreadsheet"
        Call menu.mnuInsuranceWorksSpreadsheet_Click
        Unload menu
        Unload Me
        End
        
    Case "H_INV_InsuranceCollectedSpreadsheet"
        Call menu.mnuInsuranceCollectedSpreadsheet_Click
        Unload menu
        Unload Me
        End
        
    Case "H_INV_InsuranceTotals"
        Call menu.mnuInsuranceTotals_Click
        Unload menu
        Unload Me
        End
        
    Case "H_INV_InsuranceExports"
        Call menu.mnuInsuranceExports_Click
        Unload menu
        Unload Me
        End
        
'Email Statements
    Case "H_INV_Facades"
        Call menu.mnuPrintStatements_Click
        Unload menu
        Unload Me
        End
        
    Case "H_INV_Vobster"
        Call menu.mnuPrintStatementsV_Click
        Unload menu
        Unload Me
        End
        
'EDI Outbox
    Case "H_INV_GLADED0001"
        Call menu.mnuEDIGLADED0001_Click
        Unload menu
        Unload Me
        End
        
    Case "H_INV_BALFOU0001"
        Call menu.mnuEDIBALFOU0001_Click
        Unload menu
        Unload Me
        End
        
    Case "H_INV_BAMGRO0001"
        Call menu.mnuEDIBAMGRO0001_Click
        Unload menu
        Unload Me
        End
        
    Case "H_INV_BLOORJ0001"
        Call menu.mnuEDIBLOORJ0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_CALAGR0001"
        Call menu.mnuEDICALAGR0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_DENBUR0001"
        Call menu.mnuEDIDENBUR0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_GRANTS0001"
        Call menu.mnuEDIGRANTS0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_CAREYP0001"
        Call menu.mnuEDICAREYP0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_GALLIF0001"
        Call menu.mnuEDIGALLIF0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_HIGGIN0101"
        Call menu.mnuEDIHIGGIN0101_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_MURPHY0001"
        Call menu.mnuEDIMURPHY0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_SISKJO0001"
        Call menu.mnuEDISISKJO0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_KEEPMO0001"
        Call menu.mnuEDIKEEPMO0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_KIERGR0001"
        Call menu.mnuEDIKIERGR0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_LOVELL9999"
        Call menu.mnuEDILOVELL9999_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_MCCART1801"
        Call menu.mnuEDIMCCART1801_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_MORGAN1301"
        Call menu.mnuEDIMORGAN1301_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_NORTHM0001"
        Call menu.mnuEDINORTHM0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_THOMAS0015"
        Call menu.mnuEDITHOMAS0015_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_WILLMO0102"
        Call menu.mnuEDIWILLMO0102_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_VINCIC0001"
        Call menu.mnuEDIVINCIC0001_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_INTEGR0401"
        Call menu.mnuEDIINTEGR0401_Click
        Unload menu
        Unload Me
        End
'EDI Inbox
    Case "H_INV_EDI_IN_SUPPLIER"
        BranchSelect.Show vbModal
        'Call menu.mnuEDIInboxAll_Click
        Call menu.mnuEDIview_Click
        Unload menu
        Unload Me
        End
    Case "H_INV_EDI_IN_STOCK"
        BranchSelect.Show vbModal
        Call menu.mnuEDIInboxTS_Click
        Unload menu
        Unload Me
        End
End Select

Call UpdateUserLog("IN")


txtProgress = "Open periods OK"
DoEvents

Me.Height = 1440
DoEvents

Unload Login

End Sub

Private Sub cmdCancel_Click()

gboolCancelled = True
Unload Login

If Login.Tag <> "EDI" Then
Unload menu
End If

End Sub

Private Sub Form_Activate()

'cboCompanyName.SetFocus
'txtPwd.SetFocus

If Len(Trim(txtUserid)) = 3 Then
txtPwd.SetFocus
Else
    txtUserid.SetFocus
End If

If txtUserid = "CIM" Then cmdOK_Click
gstrEDIGroupCode = ""

End Sub

Private Sub Form_Load()

Me.Height = 1850

'Open ADO connections
Call openADOConnections

If Len(Left(Environ("USER"), 3)) > 2 Then ' Novell
    txtUserid = UCase(Left(Environ("USER"), 3))
  Else
    If Len(Environ("USERNAME")) = 0 Then ' W2000
      If Len(Environ("USERPROFILE")) = 0 Then ' citrix
      Else
        txtUserid = UCase(Mid(Environ("userprofile"), 27))
      End If
    Else
      txtUserid = UCase(Environ("username"))
    End If
  End If

txtUserid = getCurrentUser(Environ("username"))

Select Case txtUserid
    Case "BAB", "WTB", "NTB", "BMB", "CAB", "MCB", "REB", "BRB", "EDB", "GLB", "NEB"
        txtUserid = ""
    Case Else
        txtUserid = UCase(Trim(txtUserid))
End Select

txtPwd = ""

Select Case Command
    Case "ProFormaReport"
        Call cmdOK_Click
    Case "AUTO_WKYANTINC"
        txtUserid = "CIM"
        Call cmdOK_Click
        
'GXN: 17/01/2024: Temporary fix for Invoicing in HUB callback
        
    Case "H_INV_RemoveHolds", _
         "H_INV_DailySR", _
         "H_INV_PackagingWaste", "H_INV_SalespersonSplits", "H_INV_InsuranceHaulierSpreadsheet", "H_INV_InsuranceWorksSpreadsheet", "H_INV_InsuranceCollectedSpreadsheet", "H_INV_InsuranceTotals", "H_INV_InsuranceExports", _
         "H_INV_Facades", "H_INV_Vobster"
        Call cmdOK_Click
    Case "H_INV_GLADED0001", "H_INV_BALFOU0001", "H_INV_BAMGRO0001", "H_INV_BLOORJ0001", "H_INV_CALAGR0001", _
         "H_INV_DENBUR0001", "H_INV_CAREYP0001", "H_INV_GALLIF0001", "H_INV_HIGGIN0101", "H_INV_MURPHY0001", _
         "H_INV_SISKJO0001", "H_INV_KEEPMO0001", "H_INV_KIERGR0001", "H_INV_LOVELL9999", "H_INV_MCCART1801", _
         "H_INV_MORGAN1301", "H_INV_NORTHM0001", "H_INV_THOMAS0015", "H_INV_WILLMO0102", "H_INV_VINCIC0001", _
         "H_INV_INTEGR0401", "H_INV_EDI_IN_SUPPLIER", "H_INV_EDI_IN_STOCK"
        Call cmdOK_Click
        
End Select

End Sub

Private Function getCurrentUser(EmailAddress As String)

If EmailAddress = "GXN" Then EmailAddress = "grahamnoble"

Dim SQL As String
Dim rsUserName As ADODB.Recordset

Set rsUserName = New ADODB.Recordset
SQL = "SELECT USERID FROM SY01400"
If Len(EmailAddress) > 0 Then
    SQL = SQL & " WHERE Internet_Address LIKE '%" & Trim(LCase(EmailAddress)) & "%'"
End If
rsUserName.Open SQL, gstrDYNAMICSConnection, adOpenStatic, adLockReadOnly, adCmdText


If rsUserName.EOF Or rsUserName.BOF Then
    getCurrentUser = ""
Else
    getCurrentUser = Trim(rsUserName!UserID)
End If

End Function


Private Sub txtPwd_GotFocus()

txtPwd.SelStart = 0
txtPwd.SelLength = Len(Trim(txtPwd))

End Sub

Private Sub txtPwd_KeyPress(KeyAscii As Integer)

Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub

If Len(cmbDbs.Text) > 0 And Trim(txtUserid) = "SEJ" And Len(txtPwd) > 0 Then
cmdOK_Click
Else
    cmdOK.SetFocus
End If

End Sub

Private Sub txtUserid_GotFocus()

txtUserid.SelStart = 0
txtUserid.SelLength = Len(Trim(txtUserid))

End Sub

Private Sub txtUserid_KeyPress(KeyAscii As Integer)
Call test_key(KeyAscii)
If Not cr_or_tab Then Exit Sub
'If Login.txtUserid = "ADD" Then
'    Login.txtPwd = "velocity"
'Else
    Login.txtPwd = ""
'End If
txtPwd.SetFocus
End Sub

Private Sub txtUserid_LostFocus()

txtUserid = UCase(Trim(txtUserid))

End Sub
