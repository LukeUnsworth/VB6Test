VERSION 5.00
Begin VB.Form BPAdjustDet 
   Caption         =   "Adjustment Details"
   ClientHeight    =   3630
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6915
   Icon            =   "BPAdjustDet.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3630
   ScaleWidth      =   6915
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtSPLineValGBP 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1320
      TabIndex        =   6
      Top             =   2640
      Width           =   1335
   End
   Begin VB.TextBox txtdescription3 
      Height          =   315
      Left            =   1365
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   1470
      Width           =   5430
   End
   Begin VB.TextBox txtdescription2 
      Height          =   315
      Left            =   1365
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   1185
      Width           =   5430
   End
   Begin VB.TextBox txtdescription1 
      Height          =   315
      Left            =   1365
      MaxLength       =   60
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   900
      Width           =   5430
   End
   Begin VB.TextBox txtOrder 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1365
      TabIndex        =   10
      Top             =   510
      Width           =   1320
   End
   Begin VB.TextBox txtInvoice 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1365
      TabIndex        =   11
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtInvLine 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4185
      TabIndex        =   9
      Top             =   120
      Width           =   732
   End
   Begin VB.TextBox txtOrdLine 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4185
      TabIndex        =   8
      Top             =   510
      Width           =   735
   End
   Begin VB.TextBox txtTheoLineValGBP 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
      Height          =   315
      Left            =   1320
      TabIndex        =   7
      Top             =   2250
      Width           =   1335
   End
   Begin VB.TextBox txtAdj 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   5460
      TabIndex        =   0
      Top             =   2250
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   315
      Left            =   5460
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   3195
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Save"
      Height          =   315
      Left            =   4020
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   3195
      Width           =   1335
   End
   Begin VB.Label lblInvoice 
      Caption         =   "Invoice Number:"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   165
      Width           =   1350
   End
   Begin VB.Label lblOrder 
      Caption         =   "Order Number:"
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   555
      Width           =   1710
   End
   Begin VB.Label lblOrderLine 
      Caption         =   "Order Line:"
      Height          =   255
      Left            =   3195
      TabIndex        =   18
      Top             =   555
      Width           =   855
   End
   Begin VB.Label lblInvoiceLine 
      Caption         =   "Invoice Line:"
      Height          =   255
      Left            =   3180
      TabIndex        =   17
      Top             =   165
      Width           =   1905
   End
   Begin VB.Line Line1 
      X1              =   -150
      X2              =   20000
      Y1              =   1890
      Y2              =   1890
   End
   Begin VB.Label Label2 
      Caption         =   "SP Invoice"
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
      Left            =   1500
      TabIndex        =   16
      Top             =   1995
      Width           =   1695
   End
   Begin VB.Label Label6 
      Caption         =   "Adjustment"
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
      Left            =   5640
      TabIndex        =   15
      Top             =   1995
      Width           =   1575
   End
   Begin VB.Label lblDescription 
      Caption         =   "Description:"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   945
      Width           =   1215
   End
   Begin VB.Label lblTheoBP 
      Caption         =   "Theoretical BP:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   2295
      Width           =   1215
   End
   Begin VB.Label lblSP 
      Caption         =   "SP:"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   2685
      Width           =   1215
   End
End
Attribute VB_Name = "BPAdjustDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()

Dim TempInvoiceNumber As String
Dim TempCustBO As String
Dim TempCustSC As String
Dim TempContO As String
Dim TempContA As String
Dim TempContBO As String
Dim TempContSC As String
Dim TempDelAddrCode As String

If Not IsNumeric(txtAdj) Then
MsgBox "Must be numeric", , "Adjustment Box"
Exit Sub
End If

With rsTrnLogSP

    Call NewDataForTrnlogsp(Trim(!Orderno), Trim(Str(!Line)), TempCustBO, TempCustSC, TempContO, TempContA, TempContBO, TempContSC, TempDelAddrCode)

    TSQL$ = "INSERT INTO dbo_trnlogsp ( "
    TSQL$ = TSQL$ & "BRANCH,ORDERTYPE,TMINVOICENO,TMINVOICEDATE,DELIVERYDATE,"
    TSQL$ = TSQL$ & "ADVICENOTE,ORDERNO,LINE,REV,COFF_NO,"
    TSQL$ = TSQL$ & "COFF_SUFFIX,SEQNO,TRXTYPE,CUSTOMERCODEORIGINAL,CUSTOMERCODEAMENDED,"
    TSQL$ = TSQL$ & "CustomerBuyingOffice,CustomerSupplyChain,ContractorOriginal,ContractorAmended,ContractorBuyingOffice,ContractorSupplyChain,DelAddrCode,"
    TSQL$ = TSQL$ & "SUPPLIERCODEORIGINAL,SUPPLIERCODEAMENDED,WORKS,TMBRICKYARD,PRODCODE,"
    TSQL$ = TSQL$ & "SIZESHAPE,ANALYSISCODE,DESC1,DESC2,DESC3,"
    TSQL$ = TSQL$ & "SPGBP,SPORDERCURNCYID,SPEUR,PER,QTY,"
    TSQL$ = TSQL$ & "BPTHEOLINEVALGBP,SPLINEVALGBP,SPLINEVALCURN,SPLINEVALEUR,SPDISC,"
    TSQL$ = TSQL$ & "SPDISCVALGBP,SPDISCVALCURN,SPDISCVALEUR,SPCURRENCY,GOODSMOVED,"
    TSQL$ = TSQL$ & "DORE,PLOT,LIFTSTAGE,BUYERSORDER,SALESPERSON1,"
    TSQL$ = TSQL$ & "SALESPERSON2,SALESPERSON3,TMSPECIFIER,WEIGHTINKG,SHIPMTHD,ORIGINCOUNTRY,"
    TSQL$ = TSQL$ & "VEHICLETYPE,CREATDDT,CREATDBY,MODIFDT,MODIFBY,"
    TSQL$ = TSQL$ & "CREDITREASON,CREDITTMINVOICENO,SALESSPLIT,SALESSPLIT2,DYNBCHNUM)"
    TSQL$ = TSQL$ & " VALUES ("
    
    TSQL$ = TSQL$ & "'" & !branch & "',"
    TSQL$ = TSQL$ & "'" & !OrderType & "',"
    TSQL$ = TSQL$ & "'" & !TMInvoiceNo & "',"
    TSQL$ = TSQL$ & "'" & BPAdjustMain.txtDocDate & "',"
    TSQL$ = TSQL$ & "'" & !DeliveryDate & "',"
    
    TSQL$ = TSQL$ & "'" & !AdviceNote & "',"
    TSQL$ = TSQL$ & "'" & !Orderno & "',"
    TSQL$ = TSQL$ & !Line & ","
    TSQL$ = TSQL$ & "'" & !Rev & "',"
    TSQL$ = TSQL$ & !coff_no & ","
    
    TSQL$ = TSQL$ & !Coff_suffix & ","
    TSQL$ = TSQL$ & !seqno & ","
    TSQL$ = TSQL$ & "12,"
    TSQL$ = TSQL$ & "'" & !customercodeoriginal & "',"
    TSQL$ = TSQL$ & "'" & !CustomerCodeAmended & "',"
    
    TSQL$ = TSQL$ & "'" & TempCustBO & "',"
    TSQL$ = TSQL$ & "'" & TempCustSC & "',"
    TSQL$ = TSQL$ & "'" & TempContO & "',"
    TSQL$ = TSQL$ & "'" & TempContA & "',"
    TSQL$ = TSQL$ & "'" & TempContBO & "',"
    TSQL$ = TSQL$ & "'" & TempContSC & "',"
    TSQL$ = TSQL$ & "'" & TempDelAddrCode & "',"
    
    TSQL$ = TSQL$ & "'" & !suppliercodeoriginal & "',"
    TSQL$ = TSQL$ & "'" & !SupplierCodeAmended & "',"
    TSQL$ = TSQL$ & "'" & !works & "',"
    TSQL$ = TSQL$ & !TMBRickYard & ","
    TSQL$ = TSQL$ & "'" & !prodcode & "',"
    
    TSQL$ = TSQL$ & "'" & !sizeshape & "',"
    TSQL$ = TSQL$ & "'" & !analysiscode & "',"
    TSQL$ = TSQL$ & "'" & !Desc1 & "',"
    TSQL$ = TSQL$ & "'" & !Desc2 & "',"
    TSQL$ = TSQL$ & "'" & !Desc3 & "',"
    
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "'" & !Per & "',"
    TSQL$ = TSQL$ & "0,"
    
    TSQL$ = TSQL$ & txtAdj & ","
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "0,"
    
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "0,"
    TSQL$ = TSQL$ & "'" & !spcurrency & "',"
    TSQL$ = TSQL$ & "false,"
    
    TSQL$ = TSQL$ & "'" & !DorE & "',"
    TSQL$ = TSQL$ & "'" & !Plot & "',"
    TSQL$ = TSQL$ & "'" & !LiftStage & "',"
    TSQL$ = TSQL$ & "'" & !BuyersOrder & "',"
    TSQL$ = TSQL$ & "'" & !Salesperson1 & "',"
    
    TSQL$ = TSQL$ & "'" & !Salesperson2 & "',"
    TSQL$ = TSQL$ & "'" & !Salesperson3 & "',"
    TSQL$ = TSQL$ & "'" & !TMSpecifier & "',"
    TSQL$ = TSQL$ & !weightinkg & ","
    TSQL$ = TSQL$ & "'" & !shipmthd & "',"
    TSQL$ = TSQL$ & "'" & !OriginCountry & "',"
    
    TSQL$ = TSQL$ & "'" & !VehicleType & "',"
    TSQL$ = TSQL$ & "'" & Now & "',"
    TSQL$ = TSQL$ & "'" & DBUser & "',"
    TSQL$ = TSQL$ & "'" & Now & "',"
    TSQL$ = TSQL$ & "'" & DBUser & "',"
    
    TSQL$ = TSQL$ & "4,"
    TSQL$ = TSQL$ & "'" & !credittminvoiceno & "',"
    TSQL$ = TSQL$ & !Salessplit & ","
    TSQL$ = TSQL$ & !Salessplit2 & ","
    TSQL$ = TSQL$ & "'ADJ')"
 
End With
  
dbCM.Execute TSQL$

MsgBox "ADJUSTMENT SAVED!" & Chr(10) & Chr(10) & "The theoretical BP has been adjusted.", vbInformation, "Please note...."

Unload Me

End Sub

Private Sub Command2_Click()

Unload Me

End Sub

Private Sub Form_Load()

With rsTrnLogSP
    txtInvoice = !TMInvoiceNo
    txtInvLine = !seqno
    txtOrder = !Orderno
    txtOrdLine = !Line
    txtDescription1 = llun(!Desc1)
    txtDescription2 = llun(!Desc2)
    txtDescription3 = llun(!Desc3)
    txtTheoLineValGBP = !BPTheoLineValGBP
    txtSPLineValGBP = !SPLineValGBP
End With

End Sub
