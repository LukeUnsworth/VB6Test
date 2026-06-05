VERSION 5.00
Begin VB.Form PackagingWaste 
   Appearance      =   0  'Flat
   BackColor       =   &H0000FFFF&
   Caption         =   "Packaging Waste"
   ClientHeight    =   8370
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12990
   LinkTopic       =   "Form1"
   ScaleHeight     =   8370
   ScaleWidth      =   12990
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdChimneys 
      Caption         =   "Chimneys BR6"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   25
      Top             =   4680
      Width           =   1935
   End
   Begin VB.TextBox txtCustomer 
      Height          =   495
      Left            =   3960
      TabIndex        =   24
      Text            =   "HUWSGR0018"
      Top             =   6120
      Width           =   1935
   End
   Begin VB.CommandButton cmdCustomer 
      Appearance      =   0  'Flat
      Caption         =   "Print Customer Return"
      Height          =   495
      Left            =   3960
      TabIndex        =   23
      Top             =   6600
      Width           =   1935
   End
   Begin VB.CommandButton cmdExports 
      Caption         =   "Exports"
      Height          =   855
      Left            =   9120
      TabIndex        =   22
      Top             =   6120
      Width           =   2295
   End
   Begin VB.CommandButton cmdCladding 
      Caption         =   "Cladding BR5"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   17
      Top             =   3840
      Width           =   1935
   End
   Begin VB.TextBox txtReturnsLocation 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3600
      TabIndex        =   16
      Text            =   "M:\TMBPackagingWasteReturns"
      Top             =   2280
      Visible         =   0   'False
      Width           =   4335
   End
   Begin VB.CommandButton cmdMasonry 
      Caption         =   "Masonry BR4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   15
      Top             =   3000
      Width           =   1935
   End
   Begin VB.CommandButton cmdWalling 
      Caption         =   "Walling BR3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   14
      Top             =   2160
      Width           =   1935
   End
   Begin VB.CheckBox chkExcludeExports 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      Caption         =   "Exclude Exports"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   3600
      TabIndex        =   13
      Top             =   1440
      Width           =   2895
   End
   Begin VB.CommandButton cmdTiles 
      Appearance      =   0  'Flat
      Caption         =   "Tiles BR2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   12
      Top             =   1320
      Width           =   1935
   End
   Begin VB.TextBox txtPlasticBand 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      TabIndex        =   10
      Top             =   7320
      Width           =   1215
   End
   Begin VB.TextBox txtPlasticWrap 
      Appearance      =   0  'Flat
      Height          =   405
      Left            =   2040
      TabIndex        =   9
      Top             =   6840
      Width           =   1215
   End
   Begin VB.TextBox txtPaper 
      Appearance      =   0  'Flat
      Height          =   405
      Left            =   2040
      TabIndex        =   8
      Top             =   6360
      Width           =   1215
   End
   Begin VB.TextBox txtSteel 
      Appearance      =   0  'Flat
      Height          =   405
      Left            =   2040
      TabIndex        =   7
      Top             =   5880
      Width           =   1215
   End
   Begin VB.TextBox txtWood 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      TabIndex        =   6
      Top             =   5400
      Width           =   1215
   End
   Begin VB.TextBox txtEndDate 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   9360
      TabIndex        =   5
      Text            =   "31/12/2014"
      Top             =   1680
      Width           =   2055
   End
   Begin VB.TextBox txtStartDate 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   9360
      TabIndex        =   3
      Text            =   "01/01/2014"
      Top             =   840
      Width           =   2055
   End
   Begin VB.CommandButton cmdBricks 
      Appearance      =   0  'Flat
      Caption         =   "Bricks BR1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   1
      Top             =   480
      Width           =   1935
   End
   Begin VB.TextBox txtProgress 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   3480
      TabIndex        =   0
      Top             =   600
      Width           =   3135
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Plastic Band"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   21
      Top             =   7320
      Width           =   1455
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Plastic Wrap"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   20
      Top             =   6840
      Width           =   1575
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Paper"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   19
      Top             =   6360
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Steel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   480
      TabIndex        =   18
      Top             =   5880
      Width           =   1335
   End
   Begin VB.Label lblWood 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Wood"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   480
      TabIndex        =   11
      Top             =   5400
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Finish Date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9360
      TabIndex        =   4
      Top             =   1320
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "Start Date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9360
      TabIndex        =   2
      Top             =   480
      Width           =   2055
   End
End
Attribute VB_Name = "PackagingWaste"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsMovements As Recordset
Dim rownumber As Long
Dim dbSpreadsheet As Database
Dim rsSupplierLines As Recordset
Dim mstrType As String * 1
Dim mstrReportName As String


Dim curWoodRate As Currency
Dim curSteelRate As Currency
Dim curPaperRate As Currency
Dim curPlasticWrapRate As Currency
Dim curPlasticBandRate As Currency

Dim curAverageWoodRate As Currency
Dim curAverageSteelRate As Currency
Dim curAveragePaperRate As Currency
Dim curAveragePlasticWrapRate As Currency
Dim curAveragePlasticBandRate As Currency

Dim curLineQty As Currency
Dim curLineWoodWeight As Currency
Dim curLineSteelWeight As Currency
Dim curLinePaperWeight As Currency
Dim curLinePlasticWrapWeight As Currency
Dim curLinePlasticBandWeight As Currency

Dim curSupplierQty As Currency
Dim curSupplierWoodWeight As Currency
Dim curSupplierSteelWeight As Currency
Dim curSupplierPaperWeight As Currency
Dim curSupplierPlasticWrapWeight As Currency
Dim curSupplierPlasticBandWeight As Currency

Dim curTotalQty As Currency
Dim curTotalWoodWeight As Currency
Dim curTotalSteelWeight As Currency
Dim curTotalPaperWeight As Currency
Dim curTotalPlasticWrapWeight As Currency
Dim curTotalPlasticBandWeight As Currency

Dim curImportedQty As Currency
Dim curImportedWoodWeight As Currency
Dim curImportedSteelWeight As Currency
Dim curImportedPaperWeight As Currency
Dim curImportedPlasticWrapWeight As Currency
Dim curImportedPlasticBandWeight As Currency

Dim SupplierArray() As String * 10
Dim WorksArray() As String * 10
Dim TypeArray() As String * 1
Dim PackSizeArray() As Currency
Dim PlasticBandArray() As Currency
Dim PlasticWrapArray() As Currency
Dim WoodArray() As Currency
Dim SteelArray() As Currency
Dim PaperArray() As Currency
Dim FoamArray() As Currency
Dim SupplierPrepaidArray() As Currency

Public Sub getDeliveries()

OK = False

' Crystal Reports used trnlogsp so keep the faith
' trnlogsp also shows sales from Edinburgh yard which are not available from trnlogbp
' Also trnlogbp gets clogged with overcharge debit notes etc

' if you want to use trnlogbp just change TMInvoicDate to SupplierInvoiceDate 3 times in this procedure

qsql = "SELECT SUPPLIERCODEAMENDED as supplier,OrderNo,TMInvoiceNo,CustomerCodeAmended,Per,AnalysisCode,Qty,Works,SPLineValGBP-SPDiscValGBP as SP FROM dbo_trnlogsp"
qsql = qsql & " WHERE TMInvoiceDate >= #" & Format(txtStartDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMInvoiceDate <= #" & Format(txtEndDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND OrderType <> 'X'"
'qsql = qsql & " AND SUPPLIERCODEAMENDED = 'AQUAR0001'"
qsql = qsql & " AND GOODSMOVED"

Select Case mstrType
Case "B" ' Brick
    qsql = qsql & " AND (LEFT(ANALYSISCODE,1) = 'B'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'P'"      '  include to match Crystal Report
    qsql = qsql & ")"
    
    'qsql = qsql & " OR LEFT(ANALYSISCODE,6) = 'ZCRANE'" ' include to match Crystal Report
    'qsql = qsql & " OR LEFT(ANALYSISCODE,4) = 'ZCUT'"   ' include to match Crystal Report
    
Case "C" ' Cladding
    qsql = qsql & " AND (LEFT(ANALYSISCODE,1) = 'E'"
      '  include to match Crystal Report
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'L'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'W'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'X'"
    qsql = qsql & ") AND (ANALYSISCODE) <> 'XBANBURY'"
    qsql = qsql & " AND (ANALYSISCODE) <> 'XCHIMNEY'"
    qsql = qsql & " AND (ANALYSISCODE) <> 'XKEVINGTON'"
    qsql = qsql & " AND (ANALYSISCODE) <> 'XZ'"
Case "M" ' Masonry
    qsql = qsql & " AND (LEFT(ANALYSISCODE,1) = 'A'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'C'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'D'"
     qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'F'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'N'"
    qsql = qsql & ")"
    qsql = qsql & " AND (MID(ANALYSISCODE,2,1) <> 'W')"
Case "T" ' Tiles
    qsql = qsql & " AND (LEFT(ANALYSISCODE,1) = 'S'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'T')"
Case "W" ' Walling
    qsql = qsql & " AND (LEFT(ANALYSISCODE,2) = 'AW'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,2) = 'CW'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,2) = 'DW'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,2) = 'NW'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'Q'"
    qsql = qsql & " OR LEFT(ANALYSISCODE,1) = 'R'"
    qsql = qsql & ")"
Case "X" ' Chimneys
    qsql = qsql & " AND ((ANALYSISCODE) = 'XBANBURY'"
    qsql = qsql & " OR (ANALYSISCODE) = 'XCHIMNEY'"
    qsql = qsql & " OR (ANALYSISCODE) = 'XKEVINGTON'"
    qsql = qsql & " OR (ANALYSISCODE) = 'XZ'"
    qsql = qsql & ")"
Case Else
End Select
qsql = qsql & " ORDER BY SUPPLIERCODEAMENDED,TMInvoiceDate"
Set rsMovements = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsMovements.EOF Or rsMovements.BOF Then
    MsgBox "No movements found"
    Screen.MousePointer = 1
    Exit Sub
End If
rsMovements.MoveLast
'MsgBox "Records", , rsMovements.RecordCount
OK = True

End Sub


Public Sub initialPopulate()

With rsSupplierLines
TSQL = "INSERT INTO PackagingWasteSuppliers (SupplierCode,Works,Type,PackSize,PlasticBand,PlasticWrap,Paper,Steel,Wood,SupplierPrePaidPercent,ModifdDt) VALUES ("
    TSQL = TSQL & "'" & ![Supplier Code] & "',"
    TSQL = TSQL & "'" & ![works] & "',"
    TSQL = TSQL & "'" & ![Type] & "',"
    If IsNull(![Pack Size]) Or ![Pack Size] = 0 Then
        TSQL = TSQL & "0,"
    Else
        TSQL = TSQL & ![Pack Size] & ","
    End If
    If IsNull(!Plasticband) Then
        TSQL = TSQL & "0,"
    Else
       TSQL = TSQL & !Plasticband & ","
    End If
    If IsNull(!Plasticwrap) Then
         TSQL = TSQL & "0,"
    Else
        TSQL = TSQL & !Plasticwrap & ","
    End If
    If IsNull(!paper) Then
        TSQL = TSQL & "0,"
    Else
        TSQL = TSQL & !paper & ","
    End If
    If IsNull(!steel) Then
        TSQL = TSQL & "0,"
    Else
        TSQL = TSQL & !steel & ","
    End If
    If IsNull(!wood) Then
        TSQL = TSQL & "0,"
    Else
        TSQL = TSQL & !wood & ","
    End If
    
    
    If IsNull(!SupplierPrepaidPercent) Then
        TSQL = TSQL & "0,"
    Else
        TSQL = TSQL & !SupplierPrepaidPercent & ","
    End If
    TSQL = TSQL & "'" & Format(!modifdt, "mm/dd/yyyy") & "')"
    'MsgBox TSQL
    TMBInvConnection.Execute TSQL, glngRecordsAffected
End With
End Sub

Public Function isMerchant(CustomerCode As String) As Boolean

' we only have to report and pay for packaging that is removed by an end-user.
' merchants don't buy products from us to break-bulk in their yards as they get these direct
' it is therefore up to the merchant to pay for the packaging and we can exclude sales to them


isMerchant = False

test5:
Select Case Left(CustomerCode, 5)
    Case "BRICK"
    Case "MATCH"
    
    Case Else
        GoTo test6
End Select

GoTo set_true

test6:
Select Case Left(CustomerCode, 6)
    Case "BANBUR"
    Case "CAMTEC"
    Case "GEDDES"
    Case "HUWSGR" ' send us a data request every year
    Case "INTOUC"
    Case "JEWSON"
    Case "SMITHE"
    Case "TRAVIS"
    Case "VOBSTE" ' already accounted for by Vobster purchases
    Case Else
        Exit Function
End Select

set_true:
isMerchant = True

End Function
Public Function isCutter(suppliercode As String) As Boolean

' we have already paid for the packaging on cladding supplied to the cutter to cut
' or fabricate

isCutter = False

test6:
Select Case suppliercode
    Case "BEBBIN0001"
    Case "BRICKB0002"
    Case "CONSTR0001"
    Case "SKYECU0001" ' send us a data request every year
         
    Case Else
        Exit Function
End Select

set_true:
isCutter = True

End Function
'
Public Sub printGrandTotals()
Printer.Print
    Printer.Print "Totals (weights in tonnes)";
    Printer.CurrentX = Column2
    Printer.Print Format(curTotalQty, "#,##0");
    Printer.CurrentX = Column3
    Printer.Print Format(curTotalPaperWeight / 1000000, "#,##0");
    Printer.CurrentX = Column4
    Printer.Print Format(curTotalSteelWeight / 1000000, "#,##0");
    Printer.CurrentX = Column5
    Printer.Print Format(curTotalPlasticWrapWeight / 1000000, "#,##0");
    Printer.CurrentX = Column6
    Printer.Print Format(curTotalPlasticBandWeight / 1000000, "#,##0");
    Printer.CurrentX = Column7
    Printer.Print Format(curTotalWoodWeight / 1000000, "#,##0");
    Printer.Print
End Sub
Public Sub printHeadings()
courier (8)
Printer.Print Trim(mstrReportName)
Printer.Print
Printer.CurrentX = Column2
Printer.Print "Qty";
Printer.CurrentX = Column3
Printer.Print "Paper";
Printer.CurrentX = Column4
Printer.Print "Steel";
Printer.CurrentX = Column5
Printer.Print "Plastic";
Printer.CurrentX = Column6
Printer.Print "Plastic";
Printer.CurrentX = Column7
Printer.Print "Wood";
Printer.Print
Printer.CurrentX = Column3
Printer.Print " kgs";
Printer.CurrentX = Column4
Printer.Print " kgs";
Printer.CurrentX = Column5
Printer.Print "Wrap kgs";
Printer.CurrentX = Column6
Printer.Print "Band kgs";
Printer.CurrentX = Column7
Printer.Print " kgs";
Printer.Print
Printer.Print
End Sub

'
Public Sub printSupplierTotals(storsupplier As String, usingaverage As Boolean)
    Printer.Print storsupplier;
    If Not usingaverage Then Printer.Print "*";
    Call getSupplier(storsupplier)
    If OK Then
        Printer.CurrentX = Column1 + 700
        Printer.Print rsSupplier!VENDNAME;
    End If
    Printer.CurrentX = Column1 + 4500
    'Printer.Print storTaxschid;
    Printer.CurrentX = Column2
    Printer.Print Format(curSupplierQty, "#,##0");
    Printer.CurrentX = Column3
    Printer.Print Format(curSupplierPaperWeight / 1000, "#,##0");
    Printer.CurrentX = Column4
    Printer.Print Format(curSupplierSteelWeight / 1000, "#,##0");
    Printer.CurrentX = Column5
    Printer.Print Format(curSupplierPlasticWrapWeight / 1000, "#,##0");
    Printer.CurrentX = Column6
    Printer.Print Format(curSupplierPlasticBandWeight / 1000, "#,##0");
    Printer.CurrentX = Column7
    Printer.Print Format(curSupplierWoodWeight / 1000, "#,##0");
    
    Printer.Print
End Sub


'
Public Sub setAverages()
Dim intRecords As Integer

' looks at all supplier records in the arrays and
' calculates the averages to be used for other suppliers who dont give us a return

' averages are gm per 1 unit, brick, stone, tile etc

With rsPWSuppliers
    .MoveFirst
    intRecords = 0
    curAverageWoodRate = 0
    curAverageSteelRate = 0
    curAveragePaperRate = 0
    curAveragePlasticWrapRate = 0
    curAveragePlasticBandRate = 0
    Do Until .EOF
        
        If Trim(!Type) <> mstrType Then GoTo next_supplier
        
        ' masonry includes rough stone etc sold by the tonne.
        ' Exclude these from the average calculations
        If mstrType = "M" And ![PackSize] = 1 Then GoTo next_supplier
        If !suppliercode = "CORUSA0001" Then
        '    GoTo next_supplier
        End If
        
        intRecords = intRecords + 1
        If Not IsNull(!wood) Then curAverageWoodRate = curAverageWoodRate + (!wood / ![PackSize])
        If Not IsNull(!steel) Then curAverageSteelRate = curAverageSteelRate + (!steel / ![PackSize])
        If Not IsNull(!paper) Then curAveragePaperRate = curAveragePaperRate + (!paper / ![PackSize])
        If Not IsNull(!Plasticwrap) Then curAveragePlasticWrapRate = curAveragePlasticWrapRate + (!Plasticwrap / ![PackSize])
        If Not IsNull(!Plasticband) Then curAveragePlasticBandRate = curAveragePlasticBandRate + (!Plasticband / ![PackSize])
        'Printer.Print intRecords & "  " & !Wood & "  " & curAverageWoodRate
next_supplier:
        .MoveNext
    Loop
End With

If intRecords = 0 Then Exit Sub

' calculate averages per unit

curAverageWoodRate = curAverageWoodRate / intRecords
curAverageSteelRate = curAverageSteelRate / intRecords
curAveragePaperRate = curAveragePaperRate / intRecords
curAveragePlasticWrapRate = curAveragePlasticWrapRate / intRecords
curAveragePlasticBandRate = curAveragePlasticBandRate / intRecords

Select Case mstrType
Case "B"

' for bricks display averages/1000

    txtWood = 1000 * curAverageWoodRate
    txtSteel = 1000 * curAverageSteelRate
    txtPaper = 1000 * curAveragePaperRate
    txtPlasticWrap = 1000 * curAveragePlasticWrapRate
    txtPlasticBand = 1000 * curAveragePlasticBandRate
Case "C" ' Cladding
    txtWood = curAverageWoodRate
    txtSteel = curAverageSteelRate
    txtPaper = curAveragePaperRate
    txtPlasticWrap = curAveragePlasticWrapRate
    txtPlasticBand = curAveragePlasticBandRate
Case "M"
    txtWood = curAverageWoodRate
    txtSteel = curAverageSteelRate
    txtPaper = curAveragePaperRate
    txtPlasticWrap = curAveragePlasticWrapRate
    txtPlasticBand = curAveragePlasticBandRate
Case "T"
    txtWood = curAverageWoodRate
    txtSteel = curAverageSteelRate
    txtPaper = curAveragePaperRate
    txtPlasticWrap = curAveragePlasticWrapRate
    txtPlasticBand = curAveragePlasticBandRate
Case "W"
    txtWood = curAverageWoodRate
    txtSteel = curAverageSteelRate
    txtPaper = curAveragePaperRate
    txtPlasticWrap = curAveragePlasticWrapRate
    txtPlasticBand = curAveragePlasticBandRate
    lblWood = "Wood gm/m2"
Case Else
End Select


txtProgress = intRecords & " type " & mstrType & " averages calculated"
DoEvents

End Sub


Private Sub cmdBricks_Click()
Dim storsupplier As String * 10
Dim boolSupplierExcluded As Boolean
Dim boolUsingAverage As Boolean
Dim curSupplierPrepaidPercent As Currency

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

mstrType = "B"

cmdBricks.Enabled = False
Screen.MousePointer = 11
DoEvents

' calculate average for this type in gm/1 brick

Call setAverages

' get all purchases in the period from trnlogbp into rsmovements

Call getDeliveries
If Not OK Then Exit Sub

txtProgress = "Purchases found"
DoEvents

' reset grand totals
curTotalQty = 0
curTotalWoodWeight = 0
curTotalSteelWeight = 0
curTotalPaperWeight = 0
curTotalPlasticWrapWeight = 0
curTotalPlasticBandWeight = 0

' print report heading
mstrReportName = " BR1 Transit Packaging on Bricks and paviors sold between " & Format(txtStartDate, "dd/mm/yyyy")
mstrReportName = Trim(mstrReportName) & " and " & Format(txtEndDate, "dd/mm/yyyy")

Call printHeadings

' process all movements

With rsMovements ' trnlogbp records of correct type only
    .MoveFirst

supplier_loop:
    
    If .EOF Then GoTo prog_term
            
        ' process all suppliers
        
        storsupplier = !Supplier
        
        ' some suppliers are excluded because they fulfil the sellers obligation for us
        boolSupplierExcluded = True
        Select Case Trim(storsupplier)
        
        ' 3/3/2015 REDBAN0001 not used since 2010
        'Case "REDBAN0001" ' letter dated 1/1/2008
        
        Case Else
            boolSupplierExcluded = False
            GoTo supplier_wanted
        End Select
        GoTo records_loop
        
        
supplier_wanted:
        
        
        txtProgress = storsupplier
        DoEvents
        
        curSupplierQty = 0
        curSupplierWoodWeight = 0
        curSupplierSteelWeight = 0
        curSupplierPaperWeight = 0
        curSupplierPlasticWrapWeight = 0
        curSupplierPlasticBandWeight = 0
        
        ' search array for this supplier
        
        If Trim(storsupplier) = "FORTER0001" Then
        'debug.print "SIMON"
        End If
        
        boolUsingAverage = False
        For i = 1 To UBound(SupplierArray)
            If Trim(storsupplier) = SupplierArray(i) Then
              If mstrType = TypeArray(i) Then
                
               
                curWoodRate = WoodArray(i) / PackSizeArray(i)
                curSteelRate = SteelArray(i) / PackSizeArray(i)
                curPaperRate = PaperArray(i) / PackSizeArray(i)
                curPlasticWrapRate = PlasticWrapArray(i) / PackSizeArray(i)
                curPlasticBandRate = PlasticBandArray(i) / PackSizeArray(i)
                curSupplierPrepaidPercent = SupplierPrepaidArray(i)
                GoTo records_loop
              End If
            End If
        Next i
        
        ' cant find supplier so set rates to averages
        boolUsingAverage = True
        curWoodRate = curAverageWoodRate
        curSteelRate = curAverageSteelRate
        curPaperRate = curAveragePaperRate
        curPlasticWrapRate = curAveragePlasticWrapRate
        curPlasticBandRate = curAveragePlasticBandRate
        
records_loop:
        
        ' process all records this supplier
        
        If .EOF Then GoTo supplier_term
        If Trim(!Supplier) <> Trim(storsupplier) Then GoTo supplier_term
        
        If boolSupplierExcluded Then GoTo next_delivery
        
        
        
        ' some works pay the seller obligation for us so dont need to be reported
        
        Select Case Trim(storsupplier)
          Case "FORTER0001" ' letter dated 1/1/2008
          
       ' 3/3/2015 Next 3 lines Commented out because Measham now supply bricks
       '     If Trim(!works) = "MEASHAM" Then
       '        GoTo next_delivery
       '     End If
          Case Else
            
        End Select
                
        ' exclude customers that are not end-users.
        ' they sell the packs on so will account for the Selling Obligation themselves
        
        If isMerchant(!CustomerCodeAmended) Then GoTo next_delivery
                   
        ' exclude customers not in this country
        
        If chkExcludeExports = 0 Then GoTo calc_weight
        
        Call getCustomer(!CustomerCodeAmended)
        If Not OK Then
            MsgBox "Getcustomer cant find " & !CustomerCodeAmended
            GoTo next_delivery
        End If
        
        ' if not UK customer then ignore
        
        If Left(rsCustomer!taxschid, 8) = "UKOUTPUT" Then GoTo calc_weight
        GoTo next_delivery

calc_weight:

        ' now calculate the weight of packaging on this line in gms
        
        curLineQty = !qty
        
        ' If supplier prepays some of the Seller Obligation then adjust qty supplied now
        curLineQty = curLineQty * (100 - curSupplierPrepaidPercent) / 100
        
        curLineWoodWeight = curLineQty * curWoodRate
        curLineSteelWeight = curLineQty * curSteelRate
        curLinePaperWeight = curLineQty * curPaperRate
        curLinePlasticWrapWeight = curLineQty * curPlasticWrapRate
        curLinePlasticBandWeight = curLineQty * curPlasticBandRate
        
        ' print line here if needed
        
        ' add line totals to supplier totals in gms
        
        curSupplierQty = curSupplierQty + curLineQty
        curSupplierWoodWeight = curSupplierWoodWeight + curLineWoodWeight
        curSupplierSteelWeight = curSupplierSteelWeight + curLineSteelWeight
        curSupplierPaperWeight = curSupplierPaperWeight + curLinePaperWeight
        curSupplierPlasticWrapWeight = curSupplierPlasticWrapWeight + curLinePlasticWrapWeight
        curSupplierPlasticBandWeight = curSupplierPlasticBandWeight + curLinePlasticBandWeight
        
next_delivery:
    .MoveNext
    GoTo records_loop
    
supplier_term:

    If boolSupplierExcluded Then GoTo supplier_term_end
    
    ' ignore any qty less than 100 bricks as less than a pallet
    If curSupplierQty < 100 Then GoTo supplier_term_end
    
    ' add supplier totals to grand totals in gms
        
    curTotalQty = curTotalQty + curSupplierQty
    curTotalWoodWeight = curTotalWoodWeight + curSupplierWoodWeight
    curTotalSteelWeight = curTotalSteelWeight + curSupplierSteelWeight
    curTotalPaperWeight = curTotalPaperWeight + curSupplierPaperWeight
    curTotalPlasticWrapWeight = curTotalPlasticWrapWeight + curSupplierPlasticWrapWeight
    curTotalPlasticBandWeight = curTotalPlasticBandWeight + curSupplierPlasticBandWeight

    ' print total supplier weights in tonnes
    
    Call printSupplierTotals(storsupplier, boolUsingAverage)
    
supplier_term_end:
    
    GoTo supplier_loop
    
End With

prog_term:

    ' print grand totals in tonnes

    Call printGrandTotals
    
    Printer.EndDoc
    Screen.MousePointer = 1
    cmdBricks.Enabled = True
    txtProgress = "Finished"
    DoEvents

End Sub


Private Sub cmdChimneys_Click()
Dim storsupplier As String * 10
Dim boolSupplierExcluded As Boolean
Dim boolUsingAverage As Boolean
Dim curSupplierPrepaidPercent As Currency

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

mstrType = "X"

Screen.MousePointer = 11
DoEvents

' calculate average for this type

Call setAverages

' get all purchases in the period from trnlogsp into rsmovements

Call getDeliveries
If Not OK Then Exit Sub

txtProgress = "Purchases found"
DoEvents

' reset grand totals
curTotalQty = 0
curTotalWoodWeight = 0
curTotalSteelWeight = 0
curTotalPaperWeight = 0
curTotalPlasticWrapWeight = 0
curTotalPlasticBandWeight = 0

' set report heading
mstrReportName = "BR6 Transit Packaging on Chimneys sold between " & Format(txtStartDate, "dd/mm/yyyy")
mstrReportName = Trim(mstrReportName) & " and " & Format(txtEndDate, "dd/mm/yyyy")

' now print

Call SelectPrinter

Call printHeadings

' process all movements

With rsMovements ' trnlogbp records of correct type only
    .MoveFirst

supplier_loop:
    
    If .EOF Then GoTo prog_term
            
        ' process all suppliers
        
        storsupplier = !Supplier
        
        ' some suppliers are excluded because they fulfil the sellers obligation for us
        boolSupplierExcluded = True
        Select Case Trim(storsupplier)
        Case "REDBAN0001" ' letter dated 1/1/2008
        Case "FORTER0001" ' letter dated 1/1/2008
            If Trim(!works) = "MEASHAM" Then GoTo records_loop
            boolSupplierExcluded = False
            GoTo supplier_wanted
        Case Else
            boolSupplierExcluded = False
            GoTo supplier_wanted
        End Select
        GoTo records_loop
        
supplier_wanted:
        
        
        txtProgress = storsupplier
        DoEvents
        
        curSupplierQty = 0
        curSupplierWoodWeight = 0
        curSupplierSteelWeight = 0
        curSupplierPaperWeight = 0
        curSupplierPlasticWrapWeight = 0
        curSupplierPlasticBandWeight = 0
        
        ' search array for this supplier
        
        boolUsingAverage = False
        For i = 1 To UBound(SupplierArray)
            If Trim(storsupplier) = SupplierArray(i) Then
              If mstrType = TypeArray(i) Then
                
                
                curWoodRate = WoodArray(i) / PackSizeArray(i)
                curSteelRate = SteelArray(i) / PackSizeArray(i)
                curPaperRate = PaperArray(i) / PackSizeArray(i)
                curPlasticWrapRate = PlasticWrapArray(i) / PackSizeArray(i)
                curPlasticBandRate = PlasticBandArray(i) / PackSizeArray(i)
                curSupplierPrepaidPercent = SupplierPrepaidArray(i)
                GoTo records_loop
              End If
            End If
        Next i
        
        ' cant find supplier so set rates to averages
        boolUsingAverage = True
        curWoodRate = curAverageWoodRate
        curSteelRate = curAverageSteelRate
        curPaperRate = curAveragePaperRate
        curPlasticWrapRate = curAveragePlasticWrapRate
        curPlasticBandRate = curAveragePlasticBandRate
        
records_loop:
        
        ' process all records this supplier
        
        If .EOF Then GoTo supplier_term
        If Trim(!Supplier) <> Trim(storsupplier) Then GoTo supplier_term
        
        If boolSupplierExcluded Then GoTo next_delivery
        
        ' exclude customers that are not end-users.
        ' they sell the packs on so will account for the Selling Obligation themselves
        
        If isMerchant(!CustomerCodeAmended) Then GoTo next_delivery
        
        ' look for customers not in this country
        
        If chkExcludeExports = 0 Then GoTo calc_weight
        
        Call getCustomer(!CustomerCodeAmended)
        If Not OK Then GoTo next_delivery
        
        ' if not UK customer then ignore
        
        If Left(rsCustomer!taxschid, 8) = "UKOUTPUT" Then GoTo calc_weight
        GoTo next_delivery

calc_weight:

        ' now calculate the weight of packaging on this line in gms
        
        ' if SP < £50 this will not be a chimney but fixing parts
        If !SP < 50 Then GoTo line_print
        
        curLineQty = !qty
        ' If supplier prepays some of the Seller Obligation then adjust qty supplied now
        curLineQty = curLineQty * (100 - curSupplierPrepaidPercent) / 100
        curLineWoodWeight = curLineQty * curWoodRate
        curLineSteelWeight = curLineQty * curSteelRate
        curLinePaperWeight = curLineQty * curPaperRate
        curLinePlasticWrapWeight = curLineQty * curPlasticWrapRate
        curLinePlasticBandWeight = curLineQty * curPlasticBandRate
        
        ' print line here if needed
line_print:
        GoTo FRED
        
        Printer.Print storsupplier;
        Printer.CurrentX = Column1
        Printer.Print curLineQty;
        Printer.CurrentX = Column2
        Printer.Print !Per;
        Printer.CurrentX = Column3
        Printer.Print !analysiscode;
        Printer.CurrentX = Column4
        Printer.Print !Orderno
FRED:
        
        ' add line totals to supplier totals in gms
        
        curSupplierQty = curSupplierQty + curLineQty
        curSupplierWoodWeight = curSupplierWoodWeight + curLineWoodWeight
        curSupplierSteelWeight = curSupplierSteelWeight + curLineSteelWeight
        curSupplierPaperWeight = curSupplierPaperWeight + curLinePaperWeight
        curSupplierPlasticWrapWeight = curSupplierPlasticWrapWeight + curLinePlasticWrapWeight
        curSupplierPlasticBandWeight = curSupplierPlasticBandWeight + curLinePlasticBandWeight
        
next_delivery:
    .MoveNext
    GoTo records_loop
    
supplier_term:

    If boolSupplierExcluded Then GoTo supplier_term_end
    
    ' add supplier totals to grand totals in gms
        
    curTotalQty = curTotalQty + curSupplierQty
    curTotalWoodWeight = curTotalWoodWeight + curSupplierWoodWeight
    curTotalSteelWeight = curTotalSteelWeight + curSupplierSteelWeight
    curTotalPaperWeight = curTotalPaperWeight + curSupplierPaperWeight
    curTotalPlasticWrapWeight = curTotalPlasticWrapWeight + curSupplierPlasticWrapWeight
    curTotalPlasticBandWeight = curTotalPlasticBandWeight + curSupplierPlasticBandWeight

    ' print total supplier weights in tonnes
    
    Call printSupplierTotals(storsupplier, boolUsingAverage)
    
supplier_term_end:
    
    GoTo supplier_loop
    
End With

prog_term:

    ' print grand totals in tonnes

    Call printGrandTotals
    
    Printer.EndDoc
    Screen.MousePointer = 1

    txtProgress = "Finished"
    DoEvents

End Sub

Private Sub cmdCladding_Click()
Dim storsupplier As String * 10
Dim boolSupplierExcluded As Boolean
Dim boolUsingAverage As Boolean
Dim curSupplierPrepaidPercent As Currency

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

mstrType = "C"

Screen.MousePointer = 11
DoEvents

' calculate average for this type

Call setAverages

' get all purchases in the period from trnlogsp into rsmovements

Call getDeliveries
If Not OK Then Exit Sub

txtProgress = "Purchases found"
DoEvents

' reset imported totals
curImportedQty = 0
curImportedWoodWeight = 0
curImportedSteelWeight = 0
curImportedPaperWeight = 0
curImportedPlasticWrapWeight = 0
curImportedPlasticBandWeight = 0

' reset grand totals
curTotalQty = 0
curTotalWoodWeight = 0
curTotalSteelWeight = 0
curTotalPaperWeight = 0
curTotalPlasticWrapWeight = 0
curTotalPlasticBandWeight = 0

' set report heading
mstrReportName = "BR5 Transit Packaging on Cladding sold between " & Format(txtStartDate, "dd/mm/yyyy")
mstrReportName = Trim(mstrReportName) & " and " & Format(txtEndDate, "dd/mm/yyyy")

' now print

Call SelectPrinter

Call printHeadings

' process all movements

With rsMovements ' trnlogbp records of correct type only
    .MoveFirst

supplier_loop:
    
    If .EOF Then GoTo prog_term
            
        ' process all suppliers
        
        storsupplier = !Supplier
        boolSupplierExcluded = False
        If isCutter(storsupplier) Then boolSupplierExcluded = True
        
supplier_wanted:
        
        
        txtProgress = storsupplier
        DoEvents
        
        curSupplierQty = 0
        curSupplierWoodWeight = 0
        curSupplierSteelWeight = 0
        curSupplierPaperWeight = 0
        curSupplierPlasticWrapWeight = 0
        curSupplierPlasticBandWeight = 0
        
        ' search array for this supplier
        
        boolUsingAverage = False
        For i = 1 To UBound(SupplierArray)
            If Trim(storsupplier) = SupplierArray(i) Then
              If mstrType = TypeArray(i) Then
                
                
                curWoodRate = WoodArray(i) / PackSizeArray(i)
                curSteelRate = SteelArray(i) / PackSizeArray(i)
                curPaperRate = PaperArray(i) / PackSizeArray(i)
                curPlasticWrapRate = PlasticWrapArray(i) / PackSizeArray(i)
                curPlasticBandRate = PlasticBandArray(i) / PackSizeArray(i)
                curSupplierPrepaidPercent = SupplierPrepaidArray(i)
                GoTo records_loop
              End If
            End If
        Next i
        
        ' cant find supplier so set rates to averages
        boolUsingAverage = True
        curWoodRate = curAverageWoodRate
        curSteelRate = curAverageSteelRate
        curPaperRate = curAveragePaperRate
        curPlasticWrapRate = curAveragePlasticWrapRate
        curPlasticBandRate = curAveragePlasticBandRate
        
records_loop:
        
        ' process all records this supplier
        
        If .EOF Then GoTo supplier_term
        If Trim(!Supplier) <> Trim(storsupplier) Then GoTo supplier_term
        
        If boolSupplierExcluded Then GoTo next_delivery
        
        ' exclude customers that are not end-users.
        ' they sell the packs on so will account for the Selling Obligation themselves
        
        If isMerchant(!CustomerCodeAmended) Then GoTo next_delivery
        
        ' look for customers not in this country
        
        If chkExcludeExports = 0 Then GoTo calc_weight
        
        Call getCustomer(!CustomerCodeAmended)
        If Not OK Then GoTo next_delivery
        
        ' if not UK customer then ignore
        
        If Left(rsCustomer!taxschid, 8) = "UKOUTPUT" Then GoTo calc_weight
        GoTo next_delivery

calc_weight:

        ' now calculate the weight of packaging on this line in gms
        
        ' convert qty to SP
        
        curLineQty = !SP
        ' If supplier prepays some of the Seller Obligation then adjust qty supplied now
        curLineQty = curLineQty * (100 - curSupplierPrepaidPercent) / 100
        curLineWoodWeight = curLineQty * curWoodRate
        curLineSteelWeight = curLineQty * curSteelRate
        curLinePaperWeight = curLineQty * curPaperRate
        curLinePlasticWrapWeight = curLineQty * curPlasticWrapRate
        curLinePlasticBandWeight = curLineQty * curPlasticBandRate
        
        ' print line here if needed
        GoTo FRED
        Printer.Print storsupplier;
        Printer.CurrentX = Column1
        Printer.Print curLineQty;
        Printer.CurrentX = Column2
        Printer.Print !Per;
        Printer.CurrentX = Column3
        Printer.Print !analysiscode;
        Printer.CurrentX = Column4
        Printer.Print !Orderno
FRED:
        
        ' add line totals to supplier totals in gms
        
        curSupplierQty = curSupplierQty + curLineQty
        curSupplierWoodWeight = curSupplierWoodWeight + curLineWoodWeight
        curSupplierSteelWeight = curSupplierSteelWeight + curLineSteelWeight
        curSupplierPaperWeight = curSupplierPaperWeight + curLinePaperWeight
        curSupplierPlasticWrapWeight = curSupplierPlasticWrapWeight + curLinePlasticWrapWeight
        curSupplierPlasticBandWeight = curSupplierPlasticBandWeight + curLinePlasticBandWeight
        
next_delivery:
    .MoveNext
    GoTo records_loop
    
supplier_term:

    If boolSupplierExcluded Then GoTo supplier_term_end
    
    ' ignore any qty less than 100 bricks as less than a pallet
    If curSupplierQty < 100 Then GoTo supplier_term_end
    
    

    ' print total supplier weights in tonnes
    
    Call printSupplierTotals(storsupplier, boolUsingAverage)
    
    
    If Left(Trim(rsSupplier!taxschid), 2) = "UK" Then
    Else
             ' add supplier totals to imported totals in gms
             MsgBox storsupplier, , "Imported supplier"
        
    curImportedQty = curImportedQty + curSupplierQty
    curImportedWoodWeight = curImportedWoodWeight + curSupplierWoodWeight
    curImportedSteelWeight = curImportedSteelWeight + curSupplierSteelWeight
    curImportedPaperWeight = curImportedPaperWeight + curSupplierPaperWeight
    curImportedPlasticWrapWeight = curImportedPlasticWrapWeight + curSupplierPlasticWrapWeight
    curImportedPlasticBandWeight = curImportedPlasticBandWeight + curSupplierPlasticBandWeight
    End If
    
    ' add supplier totals to grand totals in gms
        
    curTotalQty = curTotalQty + curSupplierQty
    curTotalWoodWeight = curTotalWoodWeight + curSupplierWoodWeight
    curTotalSteelWeight = curTotalSteelWeight + curSupplierSteelWeight
    curTotalPaperWeight = curTotalPaperWeight + curSupplierPaperWeight
    curTotalPlasticWrapWeight = curTotalPlasticWrapWeight + curSupplierPlasticWrapWeight
    curTotalPlasticBandWeight = curTotalPlasticBandWeight + curSupplierPlasticBandWeight
    
supplier_term_end:
    
    GoTo supplier_loop
    
End With

prog_term:

    ' print grand totals in tonnes

    Call printGrandTotals
    
    Printer.Print
    
     ' print imported totals in tonnes

    Printer.Print
    Printer.Print "Imported Totals included above (weights in tonnes)";
    Printer.CurrentX = Column2
    Printer.Print Format(curImportedQty, "#,##0");
    Printer.CurrentX = Column3
    Printer.Print Format(curImportedPaperWeight / 1000000, "#,##0");
    
    Printer.CurrentX = Column4
    Printer.Print Format(curImportedSteelWeight / 1000000, "#,##0");
    Printer.CurrentX = Column5
    Printer.Print Format(curImportedPlasticWrapWeight / 1000000, "#,##0");
    Printer.CurrentX = Column6
    Printer.Print Format(curImportedPlasticBandWeight / 1000000, "#,##0");
    Printer.CurrentX = Column7
    Printer.Print Format(curImportedWoodWeight / 1000000, "#,##0");
    
    Printer.Print
    
    Printer.EndDoc
    Screen.MousePointer = 1

    txtProgress = "Finished"
    DoEvents

End Sub

Private Sub cmdCustomer_Click()

' prints product weights supplied and calculates transit packaging for any customer

Dim storsupplier As String
Dim boolUsingAverage As Boolean

Dim curWoodRate As Currency
Dim curSteelRate As Currency
Dim curPaperRate As Currency
Dim curPlasticWrapRate As Currency
Dim curPlasticBandRate As Currency

Dim curlineWeight As Currency

Dim curLineM3 As Currency
Dim curLineWoodWeight As Currency
Dim curLineSteelWeight As Currency
Dim curLinePaperWeight As Currency
Dim curLinePlasticWrapWeight As Currency
Dim curLinePlasticBandWeight As Currency

Dim curSupplierM3 As Currency
Dim curSupplierWoodWeight As Currency
Dim curSupplierSteelWeight As Currency
Dim curSupplierPaperWeight As Currency
Dim curSupplierPlasticWrapWeight As Currency
Dim curSupplierPlasticBandWeight As Currency
Dim curSupplierPrepaidPercent As Currency

Dim curTotalM3 As Currency
Dim curTotalProductWeight As Currency
Dim curTotalWoodWeight As Currency
Dim curTotalSteelWeight As Currency
Dim curTotalPaperWeight As Currency
Dim curTotalPlasticWrapWeight As Currency
Dim curTotalPlasticBandWeight As Currency


Screen.MousePointer = 11
DoEvents

' selct this customers sales from trnlogsp and others

qsql = "SELECT SUPPLIERCODEAMENDED ,ProdCode,analysiscode,Desc1,CustomerCodeAmended,TMInvoiceNo,Qty,RM00101.TAXSCHID,VENDNAME FROM dbo_TRNLOGsP,PM00200,RM00101 "
qsql = qsql & " WHERE TMinvoicedate >= #" & Format(txtStartDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMinvoicedate <= #" & Format(txtEndDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND CUSTNMBR = '" & txtCustomer & "'"
qsql = qsql & " AND VENDORID = SUPPLIERCODEAMENDED"
qsql = qsql & " AND CUSTNMBR = CUSTOMERCODEAMENDED"
qsql = qsql & " AND GOODSMOVED"
'qsql = qsql & " AND PM00200.TAXSCHID <> ('UKINPUT17.5%' OR 'UKINPUT15.0%')" ' must be imported
'qsql = qsql & " AND RM00101.TAXSCHID = ('UKOUTPUT17.5%' OR 'UKOUTPUT15.0%')"  ' must be sold to UK customer
qsql = qsql & " ORDER BY SUPPLIERCODEAMENDED,TMINVOICENO"
Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTrnLogSP.EOF Or rsTrnLogSP.BOF Then
    MsgBox "No movements found"
    Arrow
    Exit Sub
End If

mstrType = InputBox("Please choose", "What type of product ?", "B")

If Not printwanted(vbPRORPortrait) Then Exit Sub

Column0 = 200
Column1 = Column0 + 1500
Column2 = Column1 + 2400
Column3 = Column2 + 1800
Column4 = Column3 + 2000
Column5 = Column4 + 800
Column6 = Column5 + 800
Column7 = Column6 + 800
column8 = Column7 + 800

curTotalProductWeight = 0
curTotalWoodWeight = 0
curTotalSteelWeight = 0
curTotalPaperWeight = 0
curTotalPlasticWrapWeight = 0
curTotalPlasticBandWeight = 0

' print report heading

mstrReportName = "Transit Packaging on products sold to " & txtCustomer
mstrReportName = mstrReportName & " between " & txtStartDate & " and " & txtEndDate

courier (8)
Printer.Print mstrReportName
Printer.Print

Printer.CurrentX = Column3
Printer.Print " Qty";
Printer.CurrentX = Column4
Printer.Print "________________ Packaging __________________";

Printer.Print

Printer.CurrentX = Column4
Printer.Print "Wood";
Printer.CurrentX = Column5
Printer.Print " Steel";
Printer.CurrentX = Column6
Printer.Print "Paper";
Printer.CurrentX = Column7
Printer.Print "Plastic";
Printer.CurrentX = column8
Printer.Print "Plastic";
Printer.Print


Printer.CurrentX = Column4
Printer.Print " kgs";
Printer.CurrentX = Column5
Printer.Print " kgs";
Printer.CurrentX = Column6
Printer.Print " kgs";
Printer.CurrentX = Column7
Printer.Print "Wrap kgs";
Printer.CurrentX = column8
Printer.Print "Band kgs";
Printer.Print
Printer.Print

With rsTrnLogSP
.MoveFirst

proc_suppliers:

If .EOF Then GoTo prog_term

init_supplier:
    storsupplier = !SupplierCodeAmended
    Printer.Print storsupplier;
    
    Call getSupplier(storsupplier)
    
        curSupplierQty = 0
        curSupplierWoodWeight = 0
        curSupplierSteelWeight = 0
        curSupplierPaperWeight = 0
        curSupplierPlasticWrapWeight = 0
        curSupplierPlasticBandWeight = 0
        
        ' search array for this supplier
        
        boolUsingAverage = False
        For i = 1 To UBound(SupplierArray)
            If Trim(storsupplier) = SupplierArray(i) Then
              If mstrType = TypeArray(i) Then
                
                Printer.Print gconstAsterisk;
                
                curWoodRate = WoodArray(i) / PackSizeArray(i)
                curSteelRate = SteelArray(i) / PackSizeArray(i)
                curPaperRate = PaperArray(i) / PackSizeArray(i)
                curPlasticWrapRate = PlasticWrapArray(i) / PackSizeArray(i)
                curPlasticBandRate = PlasticBandArray(i) / PackSizeArray(i)
                curSupplierPrepaidPercent = SupplierPrepaidArray(i)
                GoTo print_name
              End If
            End If
        Next i
        
        ' cant find supplier so set rates to averages
        boolUsingAverage = True
        curWoodRate = curAverageWoodRate
        curSteelRate = curAverageSteelRate
        curPaperRate = curAveragePaperRate
        curPlasticWrapRate = curAveragePlasticWrapRate
        curPlasticBandRate = curAveragePlasticBandRate
        
print_name:
    Printer.CurrentX = Column1
    Printer.Print rsSupplier!VENDNAME
    
record_loop:

    If .EOF Then GoTo supplier_term
    If Trim(storsupplier) <> Trim(!SupplierCodeAmended) Then GoTo supplier_term

    ' ignore haulage lines
    If Left(!analysiscode, 1) = "H" Then GoTo next_record
    
    
          
    ' get density and calculate product weight
    
    
    
    curLineWoodWeight = !qty * curWoodRate / 1000
    curLineSteelWeight = !qty * curSteelRate / 1000
    curLinePaperWeight = !qty * curPaperRate / 1000
    curLinePlasticWrapWeight = !qty * curPlasticWrapRate / 1000
    curLinePlasticBandWeight = !qty * curPlasticBandRate / 1000
    
    ' print detail line
    
    Printer.CurrentX = Column1
    Printer.Print !TMInvoiceNo & " ";
    'Printer.CurrentX = Column2
    Printer.Print !Desc1;
    Printer.CurrentX = Column3
    Printer.Print !qty;
    Printer.CurrentX = Column4
    Printer.Print curLineWoodWeight;
    Printer.CurrentX = Column5
    Printer.Print curLineSteelWeight;
    Printer.CurrentX = Column6
    Printer.Print curLinePaperWeight;
    Printer.CurrentX = Column7
    Printer.Print curLinePlasticWrapWeight;
    Printer.CurrentX = column8
    Printer.Print curLinePlasticBandWeight;
    Printer.Print
    
    ' add to grand totals
    
    curTotalProductWeight = curTotalProductWeight + curlineWeight
    curTotalWoodWeight = curTotalWoodWeight + curLineWoodWeight
    curTotalSteelWeight = curTotalSteelWeight + curLineSteelWeight
    curTotalPaperWeight = curTotalPaperWeight + curLinePaperWeight
    curTotalPlasticWrapWeight = curTotalPlasticWrapWeight + curLinePlasticWrapWeight
    curTotalPlasticBandWeight = curTotalPlasticBandWeight + curLinePlasticBandWeight
    
    
next_record:
    .MoveNext
    GoTo record_loop
supplier_term:
    ' print supplier totals
    GoTo proc_suppliers
prog_term:
    ' print grand totals
    
    Printer.Print
    Printer.CurrentX = Column1
    Printer.Print "Total weights in kgs";
    Printer.CurrentX = Column3
    Printer.Print Format(curTotalProductWeight, "#,###");
    Printer.CurrentX = Column4
    Printer.Print Format(curTotalWoodWeight, "#,##0");
    Printer.CurrentX = Column5
    Printer.Print Format(curTotalSteelWeight, " #,###");
    Printer.CurrentX = Column6
    Printer.Print Format(curTotalPaperWeight, " #,###");
    Printer.CurrentX = Column7
    Printer.Print Format(curTotalPlasticWrapWeight, " #,###");
    Printer.CurrentX = column8
    Printer.Print Format(curTotalPlasticBandWeight, " #,###");
    Printer.Print

End With
Printer.EndDoc
MsgBox "done"
Screen.MousePointer = 1
DoEvents
End Sub

Private Sub cmdExports_Click()
Dim storCustomer As String * 10
Dim boolCustomerExcluded As Boolean
Dim boolUsingAverage As Boolean
Dim curSupplierPrepaidPercent As Currency
Dim curCustomerSP As Currency
Dim curTotalSP As Currency

mstrType = "B"

Screen.MousePointer = 11
DoEvents


' get all purchases in the period from trnlogbp into rsmovements

qsql = "SELECT SUPPLIERCODEAMENDED as supplier,CustomerCodeAmended as Customer,Per,AnalysisCode,Qty,Works,SPLineValGBP-SPDiscValGBP as SP FROM dbo_trnlogsp"
qsql = qsql & " WHERE tmInvoiceDate >= #" & Format(txtStartDate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND tmInvoiceDate <= #" & Format(txtEndDate, "mm/dd/yyyy") & "#"
'qsql = qsql & " AND OrderType <> 'X'"
'qsql = qsql & " AND SUPPLIERCODEAMENDED = 'AQUAR0001'"
qsql = qsql & " AND GOODSMOVED"
qsql = qsql & " ORDER BY CUSTOMERCODEAMENDED,tmInvoiceDate"
Set rsMovements = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsMovements.EOF Or rsMovements.BOF Then
    MsgBox "No movements found"
    Screen.MousePointer = 1
    Exit Sub
End If
OK = True
If Not OK Then Exit Sub

txtProgress = "Purchases found"
DoEvents

' reset grand totals
curTotalSP = 0
curTotalQty = 0
curTotalWoodWeight = 0
curTotalSteelWeight = 0
curTotalPaperWeight = 0
curTotalPlasticWrapWeight = 0
curTotalPlasticBandWeight = 0

' print report heading
mstrReportName = "TMB Goods exported between " & Format(txtStartDate, "dd/mm/yyyy")
mstrReportName = Trim(mstrReportName) & " and " & Format(txtEndDate, "dd/mm/yyyy")

courier (8)
Printer.Print Trim(mstrReportName)
Printer.Print
Printer.CurrentX = Column2
Printer.Print "SP GBP";

Printer.Print
Printer.Print

' process all movements

With rsMovements ' trnlogbp records of correct type only
    .MoveFirst

customer_loop:
    
    If .EOF Then GoTo prog_term
            
        ' process all suppliers
        
        storCustomer = !customer
        
        ' some suppliers are excluded because they fulfil the sellers obligation for us
        boolCustomerExcluded = False
        GoTo supplier_wanted
        
        Select Case Trim(storCustomer)
        Case "REDBAN0001" ' letter dated 1/1/2008
        Case "FORTER0001" ' letter dated 1/1/2008
            If Trim(!works) = "MEASHAM" Then GoTo records_loop
            boolCustomerExcluded = False
            GoTo supplier_wanted
        Case Else
            boolCustomerExcluded = False
            GoTo supplier_wanted
        End Select
        GoTo records_loop
        
supplier_wanted:
        
        
        txtProgress = storCustomer
        DoEvents
        curCustomerSP = 0
        txtProgress = storCustomer
        DoEvents
                
records_loop:
        
        ' process all records this supplier
        
        If .EOF Then GoTo customer_term
        If Trim(!customer) <> Trim(storCustomer) Then GoTo customer_term
        
        If boolCustomerExcluded Then GoTo next_delivery
        
        
        curCustomerSP = curCustomerSP + !SP
        
next_delivery:
    .MoveNext
    GoTo records_loop
    
customer_term:

    If boolCustomerExcluded Then GoTo customer_term_end
    
    Call getCustomer(storCustomer)
        If Not OK Then
            MsgBox "Balls up", , !customer
        End If
    If Left(rsCustomer!taxschid, 8) = "UKOUTPUT" Then GoTo customer_term_end
    
    ' add supplier totals to grand totals in gms
    
    curTotalSP = curTotalSP + curCustomerSP
    
    ' print total customer
    
    Printer.Print storCustomer;
    Printer.CurrentX = Column1 + 4500
    'Printer.Print storTaxschid;
    Printer.CurrentX = Column2
    Printer.Print Format(curCustomerSP, "#,##0");
    Printer.CurrentX = Column3
    'Printer.Print Format(curSupplierWoodWeight / 1000, "#,##0");
    Printer.CurrentX = Column4
    'Printer.Print Format(curSupplierSteelWeight / 1000, "#,##0");
    Printer.CurrentX = Column5
    'Printer.Print Format(curSupplierPaperWeight / 1000, "#,##0");
    Printer.CurrentX = Column6
    'Printer.Print Format(curSupplierPlasticWrapWeight / 1000, "#,##0");
    Printer.CurrentX = Column7
    'Printer.Print Format(curSupplierPlasticBandWeight / 1000, "#,##0");
    
    Printer.Print
    
customer_term_end:
    
    GoTo customer_loop
    
End With

prog_term:

    ' print grand totals in tonnes

    Printer.Print
    'Printer.Print "Totals (weights in tonnes)";
    Printer.CurrentX = Column2
    Printer.Print Format(curTotalSP, "#,##0");
    Printer.CurrentX = Column3
    'Printer.Print Format(curTotalWoodWeight / 1000000, "#,##0");
    Printer.CurrentX = Column4
    'Printer.Print Format(curTotalSteelWeight / 1000000, "#,##0");
    Printer.CurrentX = Column5
    'Printer.Print Format(curTotalPaperWeight / 1000000, "#,##0");
    Printer.CurrentX = Column6
    'Printer.Print Format(curTotalPlasticWrapWeight / 1000000, "#,##0");
    Printer.CurrentX = Column7
    'Printer.Print Format(curTotalPlasticBandWeight / 1000000, "#,##0");
    
    Printer.Print
    
    Printer.EndDoc
    Screen.MousePointer = 1

    txtProgress = "Finished"
    DoEvents
End Sub

Private Sub cmdMasonry_Click()
Dim storsupplier As String * 10
Dim boolSupplierExcluded As Boolean
Dim boolUsingAverage As Boolean
Dim curSupplierPrepaidPercent As Currency

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

mstrType = "M"

Screen.MousePointer = 11
DoEvents

' calculate average for this type in gm/1 brick

Call setAverages

' get all purchases in the period from trnlogbp into rsmovements

Call getDeliveries
If Not OK Then Exit Sub

txtProgress = "Purchases found"
DoEvents

' reset grand totals
curTotalQty = 0
curTotalWoodWeight = 0
curTotalSteelWeight = 0
curTotalPaperWeight = 0
curTotalPlasticWrapWeight = 0
curTotalPlasticBandWeight = 0

' print report heading
mstrReportName = "BR4 Transit Packaging on Masonry sold between " & Format(txtStartDate, "dd/mm/yyyy")
mstrReportName = Trim(mstrReportName) & " and " & Format(txtEndDate, "dd/mm/yyyy")

Call printHeadings

' process all movements

With rsMovements ' trnlogbp records of correct type only
    .MoveFirst

supplier_loop:
    
    If .EOF Then GoTo prog_term
            
        ' process all suppliers
        
        storsupplier = !Supplier
        
        ' some suppliers are excluded because they fulfil the sellers obligation for us
        boolSupplierExcluded = True
        Select Case Trim(storsupplier)
        Case "IBSTOC0001" ' they have given us total weights so walling is included in bricks
        Case "VOBSTE0001" ' Vobster declare all packaging purchases which will include what is sold by TM
        Case Else
            boolSupplierExcluded = False
            GoTo supplier_wanted
        End Select
        GoTo records_loop
        
supplier_wanted:
        
        
        txtProgress = storsupplier
        DoEvents
        
        curSupplierQty = 0
        curSupplierWoodWeight = 0
        curSupplierSteelWeight = 0
        curSupplierPaperWeight = 0
        curSupplierPlasticWrapWeight = 0
        curSupplierPlasticBandWeight = 0
        
        ' search array for this supplier
        
        boolUsingAverage = False
        For i = 1 To UBound(SupplierArray)
            If Trim(storsupplier) = SupplierArray(i) Then
              If mstrType = TypeArray(i) Then
                
                
                curWoodRate = WoodArray(i) / PackSizeArray(i)
                curSteelRate = SteelArray(i) / PackSizeArray(i)
                curPaperRate = PaperArray(i) / PackSizeArray(i)
                curPlasticWrapRate = PlasticWrapArray(i) / PackSizeArray(i)
                curPlasticBandRate = PlasticBandArray(i) / PackSizeArray(i)
                curSupplierPrepaidPercent = SupplierPrepaidArray(i)
                GoTo records_loop
              End If
            End If
        Next i
        
        ' cant find supplier so set rates to averages
        boolUsingAverage = True
        curWoodRate = curAverageWoodRate
        curSteelRate = curAverageSteelRate
        curPaperRate = curAveragePaperRate
        curPlasticWrapRate = curAveragePlasticWrapRate
        curPlasticBandRate = curAveragePlasticBandRate
        
records_loop:
        
        ' process all records this supplier
        
        If .EOF Then GoTo supplier_term
        If Trim(!Supplier) <> Trim(storsupplier) Then GoTo supplier_term
        
        If boolSupplierExcluded Then GoTo next_delivery
        If Left(!analysiscode, 1) = "Z" Then GoTo next_delivery
        If Left(!analysiscode, 1) = "H" Then GoTo next_delivery
        
        ' exclude customers that are not end-users.
        ' they sell the packs on so will account for the Selling Obligation themselves
        
        If isMerchant(!CustomerCodeAmended) Then GoTo next_delivery
        
        ' look for customers not in this country
        
        If chkExcludeExports = 0 Then GoTo calc_weight
        
        Call getCustomer(!CustomerCodeAmended)
        If Not OK Then GoTo next_delivery
        
        ' if not UK customer then ignore
        
        If Left(rsCustomer!taxschid, 8) = "UKOUTPUT" Then GoTo calc_weight
        GoTo next_delivery

calc_weight:

        
        ' curlineqty is number of stones on a pallet or pack
        
        curLineQty = !qty
        ' If supplier prepays some of the Seller Obligation then adjust qty supplied now
        curLineQty = curLineQty * (100 - curSupplierPrepaidPercent) / 100
        
        Select Case Trim(!Per)
        Case "EACH", "each"
            ' blocks are normally sold each
        Case "sqm"
            If Trim(!analysiscode) = "NA" Then
                ' NA is Ashlar walling with 5.5m2 per pallet
                curLineQty = curLineQty / 5.5
            Else
                '
                curLineQty = curLineQty / 5.5
            End If
        Case "tonne", "l/sum"
            ' stone sold by the tonne is loose so no packing involved
            GoTo next_delivery
        Case "lnm", "metre", "mtrrun"
            ' probably copings or cappings being sold with walling stone on another line
            ' say 10 on a pallet equivalent to 6m2 walling stone
            curLineQty = curLineQty / 10
        Case "10"
            curLineQty = curLineQty / 10
        Case Else
            MsgBox !TMInvoiceNo & " " & !Per, , "Cant convert"
        End Select
        
        
        curLineWoodWeight = curLineQty * curWoodRate
        curLineSteelWeight = curLineQty * curSteelRate
        curLinePaperWeight = curLineQty * curPaperRate
        curLinePlasticWrapWeight = curLineQty * curPlasticWrapRate
        curLinePlasticBandWeight = curLineQty * curPlasticBandRate
        
        ' print line here if needed
        GoTo FRED
        Printer.Print storsupplier;
        Printer.CurrentX = Column1
        Printer.Print curLineQty;
        Printer.CurrentX = Column2
        Printer.Print !Per
FRED:
        
        ' add line totals to supplier totals in gms
        
        curSupplierQty = curSupplierQty + curLineQty
        curSupplierWoodWeight = curSupplierWoodWeight + curLineWoodWeight
        curSupplierSteelWeight = curSupplierSteelWeight + curLineSteelWeight
        curSupplierPaperWeight = curSupplierPaperWeight + curLinePaperWeight
        curSupplierPlasticWrapWeight = curSupplierPlasticWrapWeight + curLinePlasticWrapWeight
        curSupplierPlasticBandWeight = curSupplierPlasticBandWeight + curLinePlasticBandWeight
        
next_delivery:
    .MoveNext
    GoTo records_loop
    
supplier_term:

    If boolSupplierExcluded Then GoTo supplier_term_end
    
    ' ignore any qty less than 7m2 as less than a pallet
    'If curSupplierQty < 7 Then GoTo supplier_term_end
    
    ' add supplier totals to grand totals in gms
        
    curTotalQty = curTotalQty + curSupplierQty
    curTotalWoodWeight = curTotalWoodWeight + curSupplierWoodWeight
    curTotalSteelWeight = curTotalSteelWeight + curSupplierSteelWeight
    curTotalPaperWeight = curTotalPaperWeight + curSupplierPaperWeight
    curTotalPlasticWrapWeight = curTotalPlasticWrapWeight + curSupplierPlasticWrapWeight
    curTotalPlasticBandWeight = curTotalPlasticBandWeight + curSupplierPlasticBandWeight

    ' print total supplier weights in tonnes
    
      Call printSupplierTotals(storsupplier, boolUsingAverage)
    
supplier_term_end:
    
    GoTo supplier_loop
    
End With

prog_term:

    ' print grand totals in tonnes

    Call printGrandTotals
    
    Printer.EndDoc
    Screen.MousePointer = 1

    txtProgress = "Finished"
    DoEvents

End Sub

Private Sub cmdTiles_Click()
Dim storsupplier As String * 10
Dim boolSupplierExcluded As Boolean
Dim boolUsingAverage As Boolean
Dim curSupplierPrepaidPercent As Currency

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

mstrType = "T"

Screen.MousePointer = 11
DoEvents

' calculate average for this type in gm/m2

Call setAverages

' get all purchases in the period from trnlogbp into rsmovements

Call getDeliveries
If Not OK Then Exit Sub

txtProgress = "Purchases found"
DoEvents

' reset grand totals
curTotalQty = 0
curTotalWoodWeight = 0
curTotalSteelWeight = 0
curTotalPaperWeight = 0
curTotalPlasticWrapWeight = 0
curTotalPlasticBandWeight = 0

' print report heading
mstrReportName = "BR2 Transit Packaging on Tiles and Slates sold between " & Format(txtStartDate, "dd/mm/yyyy")
mstrReportName = Trim(mstrReportName) & " and " & Format(txtEndDate, "dd/mm/yyyy")

Call printHeadings
Printer.Print

' process all movements

With rsMovements ' trnlogbp records of correct type only
    .MoveFirst

supplier_loop:
    
    If .EOF Then GoTo prog_term
            
        ' process all suppliers
        
        storsupplier = !Supplier
        
        ' some suppliers are excluded because they fulfil the sellers obligation for us
        boolSupplierExcluded = True
        Select Case Trim(storsupplier)
        Case "REDBAN0001" ' letter dated 1/1/2008
        Case "FORTER0001" ' letter dated 1/1/2008
            If Trim(!works) = "MEASHAM" Then GoTo records_loop
            boolSupplierExcluded = False
            GoTo supplier_wanted
        Case Else
            boolSupplierExcluded = False
            GoTo supplier_wanted
        End Select
        GoTo records_loop
        
supplier_wanted:
        
        
        txtProgress = storsupplier
        DoEvents
        
        curSupplierQty = 0
        curSupplierWoodWeight = 0
        curSupplierSteelWeight = 0
        curSupplierPaperWeight = 0
        curSupplierPlasticWrapWeight = 0
        curSupplierPlasticBandWeight = 0
        
        ' search array for this supplier
        
        boolUsingAverage = False
        For i = 1 To UBound(SupplierArray)
            If Trim(storsupplier) = SupplierArray(i) Then
              If mstrType = TypeArray(i) Then
                
                
                curWoodRate = WoodArray(i) / PackSizeArray(i)
                curSteelRate = SteelArray(i) / PackSizeArray(i)
                curPaperRate = PaperArray(i) / PackSizeArray(i)
                curPlasticWrapRate = PlasticWrapArray(i) / PackSizeArray(i)
                curPlasticBandRate = PlasticBandArray(i) / PackSizeArray(i)
                curSupplierPrepaidPercent = SupplierPrepaidArray(i)
                GoTo records_loop
              End If
            End If
        Next i
        
        ' cant find supplier so set rates to averages
        boolUsingAverage = True
        curWoodRate = curAverageWoodRate
        curSteelRate = curAverageSteelRate
        curPaperRate = curAveragePaperRate
        curPlasticWrapRate = curAveragePlasticWrapRate
        curPlasticBandRate = curAveragePlasticBandRate
        
records_loop:
        
        ' process all records this supplier
        
        If .EOF Then GoTo supplier_term
        If Trim(!Supplier) <> Trim(storsupplier) Then GoTo supplier_term
        
        If boolSupplierExcluded Then GoTo next_delivery
        
        ' exclude customers that are not end-users.
        ' they sell the packs on so will account for the Selling Obligation themselves
        
        If isMerchant(!CustomerCodeAmended) Then GoTo next_delivery
        
        ' look for customers not in this country
        
        If chkExcludeExports = 0 Then GoTo calc_weight
        
        Call getCustomer(!CustomerCodeAmended)
        If Not OK Then GoTo next_delivery
        
        ' if not UK customer then ignore
        
        If Left(rsCustomer!taxschid, 8) = "UKOUTPUT" Then GoTo calc_weight
        GoTo next_delivery

calc_weight:

        ' now calculate the weight of packaging on this line in gms
        
        curLineQty = !qty
        ' If supplier prepays some of the Seller Obligation then adjust qty supplied now
        curLineQty = curLineQty * (100 - curSupplierPrepaidPercent) / 100
        curLineWoodWeight = curLineQty * curWoodRate
        curLineSteelWeight = curLineQty * curSteelRate
        curLinePaperWeight = curLineQty * curPaperRate
        curLinePlasticWrapWeight = curLineQty * curPlasticWrapRate
        curLinePlasticBandWeight = curLineQty * curPlasticBandRate
        
        ' print line here if needed
        
        ' add line totals to supplier totals in gms
        
        curSupplierQty = curSupplierQty + curLineQty
        curSupplierWoodWeight = curSupplierWoodWeight + curLineWoodWeight
        curSupplierSteelWeight = curSupplierSteelWeight + curLineSteelWeight
        curSupplierPaperWeight = curSupplierPaperWeight + curLinePaperWeight
        curSupplierPlasticWrapWeight = curSupplierPlasticWrapWeight + curLinePlasticWrapWeight
        curSupplierPlasticBandWeight = curSupplierPlasticBandWeight + curLinePlasticBandWeight
        
next_delivery:
    .MoveNext
    GoTo records_loop
    
supplier_term:

    If boolSupplierExcluded Then GoTo supplier_term_end
    
    ' ignore any qty less than 100 bricks as less than a pallet
    'If curSupplierQty < 100 Then GoTo supplier_term_end
    
    ' add supplier totals to grand totals in gms
        
    curTotalQty = curTotalQty + curSupplierQty
    curTotalWoodWeight = curTotalWoodWeight + curSupplierWoodWeight
    curTotalSteelWeight = curTotalSteelWeight + curSupplierSteelWeight
    curTotalPaperWeight = curTotalPaperWeight + curSupplierPaperWeight
    curTotalPlasticWrapWeight = curTotalPlasticWrapWeight + curSupplierPlasticWrapWeight
    curTotalPlasticBandWeight = curTotalPlasticBandWeight + curSupplierPlasticBandWeight

    ' print total supplier weights in tonnes
    
    Call printSupplierTotals(storsupplier, boolUsingAverage)
    
supplier_term_end:
    
    GoTo supplier_loop
    
End With

prog_term:

    ' print grand totals in tonnes

     Call printGrandTotals
    
    Printer.EndDoc
    Screen.MousePointer = 1

    txtProgress = "Finished"
    DoEvents


End Sub


Private Sub cmdWalling_Click()
Dim storsupplier As String * 10
Dim boolSupplierExcluded As Boolean
Dim boolUsingAverage As Boolean
Dim curSupplierPrepaidPercent As Currency

Call SelectPrinter
If PrintOK = False Then Exit Sub
DoEvents

mstrType = "W"

Screen.MousePointer = 11
DoEvents

' calculate average for this type in gm/1 brick

Call setAverages

' get all sales in the period from trnlogsp into rsmovements

Call getDeliveries
If Not OK Then Exit Sub

txtProgress = "Purchases found"
DoEvents

' reset grand totals
curTotalQty = 0
curTotalWoodWeight = 0
curTotalSteelWeight = 0
curTotalPaperWeight = 0
curTotalPlasticWrapWeight = 0
curTotalPlasticBandWeight = 0

' print report heading
mstrReportName = "BR3 Transit Packaging on Walling sold between " & Format(txtStartDate, "dd/mm/yyyy")
mstrReportName = Trim(mstrReportName) & " and " & Format(txtEndDate, "dd/mm/yyyy")

Call printHeadings

' process all movements

With rsMovements ' trnlogbp records of correct type only
    .MoveFirst

supplier_loop:
    
    If .EOF Then GoTo prog_term
            
        ' process all suppliers
        
        storsupplier = !Supplier
        
        ' some suppliers are excluded because they fulfil the sellers obligation for us
        boolSupplierExcluded = True
        Select Case Trim(storsupplier)
        Case "IBSTOC0001" ' 2/2010 they have given us total weights so walling is included in bricks
        Case "VOBSTE0001" ' Vobster declare all packaging purchases which will include what is sold by TM
        Case Else
            boolSupplierExcluded = False
            GoTo supplier_wanted
        End Select
        GoTo records_loop
        
supplier_wanted:
        
        
        txtProgress = storsupplier
        DoEvents
        
        curSupplierQty = 0
        curSupplierWoodWeight = 0
        curSupplierSteelWeight = 0
        curSupplierPaperWeight = 0
        curSupplierPlasticWrapWeight = 0
        curSupplierPlasticBandWeight = 0
        
        ' search array for this supplier
        
        boolUsingAverage = False
        For i = 1 To UBound(SupplierArray)
            If Trim(storsupplier) = SupplierArray(i) Then
              If mstrType = TypeArray(i) Then
                
                
                curWoodRate = WoodArray(i) / PackSizeArray(i)
                curSteelRate = SteelArray(i) / PackSizeArray(i)
                curPaperRate = PaperArray(i) / PackSizeArray(i)
                curPlasticWrapRate = PlasticWrapArray(i) / PackSizeArray(i)
                curPlasticBandRate = PlasticBandArray(i) / PackSizeArray(i)
                curSupplierPrepaidPercent = SupplierPrepaidArray(i)
                GoTo records_loop
              End If
            End If
        Next i
        
        ' cant find supplier so set rates to averages
        
        boolUsingAverage = True
        curWoodRate = curAverageWoodRate
        curSteelRate = curAverageSteelRate
        curPaperRate = curAveragePaperRate
        curPlasticWrapRate = curAveragePlasticWrapRate
        curPlasticBandRate = curAveragePlasticBandRate
        
records_loop:
        
        ' process all records this supplier
        
        If .EOF Then GoTo supplier_term
        If Trim(!Supplier) <> Trim(storsupplier) Then GoTo supplier_term
        
        If boolSupplierExcluded Then GoTo next_delivery
        
        ' exclude customers that are not end-users.
        ' they sell the packs on so will account for the Selling Obligation themselves
        
        If isMerchant(!CustomerCodeAmended) Then GoTo next_delivery
        
        ' look for customers not in this country
        
        If chkExcludeExports = 0 Then GoTo calc_weight
        
        Call getCustomer(!CustomerCodeAmended)
        If Not OK Then GoTo next_delivery
        
        ' if not UK customer then ignore
        
        If Left(rsCustomer!taxschid, 8) = "UKOUTPUT" Then GoTo calc_weight
        GoTo next_delivery

calc_weight:

        ' now calculate the weight of packaging on this line in gms
        
        curLineQty = !qty
        ' If supplier prepays some of the Seller Obligation then adjust qty supplied now
        curLineQty = curLineQty * (100 - curSupplierPrepaidPercent) / 100
        
        Select Case Trim(!Per)
        Case "EACH", "each"
            ' if blocks are sold each then convert to m2 assuming 10/m2
            curLineQty = curLineQty / 10
        Case "1000"
            ' if blocks are sold per 1,000 then convert to m2 assuming 60/m2
            curLineQty = curLineQty / 60
        Case "m3"
            ' say 1m3 on a pallet so convert to 6m2
            curLineQty = curLineQty * 6
        Case "tonne"
            ' walling stone sold by the tonne is loose so no packing involved
            GoTo next_delivery
        Case "lnm", "metre"
            ' probably walling stone cappings being sold with walling stone on another line
            ' say 20 on a pallet equivalent to 6m2 walling stone
            curLineQty = curLineQty * 6 / 20
        Case "sqm"
            ' no conversion needed
        Case Else
           ' MsgBox !TMInvoiceNo & " " & !Per, , "Cant convert"
        End Select
        
        curLineWoodWeight = curLineQty * curWoodRate
        curLineSteelWeight = curLineQty * curSteelRate
        curLinePaperWeight = curLineQty * curPaperRate
        curLinePlasticWrapWeight = curLineQty * curPlasticWrapRate
        curLinePlasticBandWeight = curLineQty * curPlasticBandRate
        
        ' print line here if needed
        
        GoTo FRED
       
        Printer.Print storsupplier;
        Printer.CurrentX = Column1
        Printer.Print curLineQty;
        Printer.CurrentX = Column2
        Printer.Print curLineWoodWeight
        
        
FRED:
        
        ' add line totals to supplier totals in gms
        
        curSupplierQty = curSupplierQty + curLineQty
        curSupplierWoodWeight = curSupplierWoodWeight + curLineWoodWeight
        curSupplierSteelWeight = curSupplierSteelWeight + curLineSteelWeight
        curSupplierPaperWeight = curSupplierPaperWeight + curLinePaperWeight
        curSupplierPlasticWrapWeight = curSupplierPlasticWrapWeight + curLinePlasticWrapWeight
        curSupplierPlasticBandWeight = curSupplierPlasticBandWeight + curLinePlasticBandWeight
        
next_delivery:
    .MoveNext
    GoTo records_loop
    
supplier_term:

    If boolSupplierExcluded Then GoTo supplier_term_end
    
    ' ignore any total supplier qty less than 7m2 as less than a pallet
    If curSupplierQty < 7 Then GoTo supplier_term_end
    
    ' add supplier totals to grand totals in gms
        
    curTotalQty = curTotalQty + curSupplierQty
    curTotalWoodWeight = curTotalWoodWeight + curSupplierWoodWeight
    curTotalSteelWeight = curTotalSteelWeight + curSupplierSteelWeight
    curTotalPaperWeight = curTotalPaperWeight + curSupplierPaperWeight
    curTotalPlasticWrapWeight = curTotalPlasticWrapWeight + curSupplierPlasticWrapWeight
    curTotalPlasticBandWeight = curTotalPlasticBandWeight + curSupplierPlasticBandWeight

    ' print total supplier weights in tonnes
    
    Call printSupplierTotals(storsupplier, boolUsingAverage)
    
    
supplier_term_end:
    
    GoTo supplier_loop
    
End With

prog_term:

    ' print grand totals in tonnes

    Call printGrandTotals
    
    Printer.EndDoc
    Screen.MousePointer = 1

    txtProgress = "Finished"
    DoEvents

End Sub


Private Sub Command1_Click()
OK = False
Set rsPWSuppliers = New adodb.Recordset
rsPWSuppliers.Open "SELECT * FROM PackagingWasteSuppliers", gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsPWSuppliers.BOF And rsPWSuppliers.EOF Then Exit Sub
OK = True
End Sub

Private Sub Command2_Click()

End Sub

Private Sub Form_Load()
On Error GoTo error_handler


' open the supplier spreadsheet and read all records

txtProgress = "Reading C:\TMBSuppliers.xls"
txtProgress.Visible = True
Screen.MousePointer = 11
DoEvents

' 1/3/2010 - Supplier records now read from SQL instead of spreadsheet

Call getPackagingWasteSuppliers

' open spreadsheet
'Set dbSpreadsheet = OpenDatabase(txtReturnsLocation, False, False, "Excel 8.0;HDR=YES;")

' open the first and only sheet as a recordset

'Set rsSupplierLines = dbSpreadsheet.OpenRecordset(dbSpreadsheet.TableDefs(0).Name, dbOpenDynaset)
'If rsSupplierLines.BOF And rsSupplierLines.EOF Then
'    MsgBox "No rows found on the sheet"
'    Exit Sub
'End If
'rsSupplierLines.MoveFirst
'Do Until rsSupplierLines.EOF
'    Call initialPopulate ' 1/3/2010 used to create table PackagingWasteSuppliers
'    rsSupplierLines.MoveNext
'Loop


With rsPWSuppliers
    
    ' 1/3/2010 Dont need Movelast with ADO provided recordset is adOpenKeyset
    ' .MoveLast
       
    ' redimension arrays to match number of suppliers found
    ' all suppliers, brick, masonry whatever are in the same array
    
    ReDim SupplierArray(.RecordCount)
    ReDim WorksArray(.RecordCount)
    ReDim TypeArray(.RecordCount)
    ReDim PackSizeArray(.RecordCount)
    ReDim PlasticBandArray(.RecordCount)
    ReDim PlasticWrapArray(.RecordCount)
    ReDim WoodArray(.RecordCount)
    ReDim SteelArray(.RecordCount)
    ReDim PaperArray(.RecordCount)
    ReDim FoamArray(.RecordCount)
    ReDim SupplierPrepaidArray(.RecordCount)
    
    .MoveFirst
    rownumber = 0

    Do Until .EOF

    rownumber = rownumber + 1
    txtProgress = "Row " & rownumber
    DoEvents
    
    Call getSupplier(![suppliercode])
    If Not OK Then
        MsgBox "Please correct and try again", , "Supplier code " & ![suppliercode] & " on row " & (rownumber + 1) & " not found in Dynamics"
        Screen.MousePointer = 1
        End
    End If
    
    SupplierArray(rownumber) = ![suppliercode]
    WorksArray(rownumber) = !works
    TypeArray(rownumber) = !Type
    
    If IsNull(![PackSize]) Or ![PackSize] = 0 Then
        MsgBox "Cant start with a null pack size", , "Please correct " & ![Supplier Code] & " row " & (rownumber + 1)
        End
    End If
    PackSizeArray(rownumber) = ![PackSize]
    
    If IsNull(!Plasticband) Then
        PlasticBandArray(rownumber) = 0
    Else
        PlasticBandArray(rownumber) = !Plasticband
    End If
    If IsNull(!Plasticwrap) Then
        PlasticWrapArray(rownumber) = 0
    Else
        PlasticWrapArray(rownumber) = !Plasticwrap
    End If
    If IsNull(!wood) Then
        WoodArray(rownumber) = 0
    Else
        WoodArray(rownumber) = !wood
    End If
    If IsNull(!steel) Then
        SteelArray(rownumber) = 0
    Else
        'MsgBox !Steel, , "Steel"
       SteelArray(rownumber) = !steel
    End If
    If IsNull(!paper) Then
        PaperArray(rownumber) = 0
    Else
        PaperArray(rownumber) = !paper
    End If
    'FoamArray(rownumber) = !Foam
    'MsgBox !SupplierPrepaidPercent, , ![Supplier Code]
    If IsNull(!SupplierPrepaidPercent) Then
        SupplierPrepaidArray(rownumber) = 0
    Else
        SupplierPrepaidArray(rownumber) = !SupplierPrepaidPercent
    End If
    
      
    On Error GoTo error_handler

next_line:
  
.MoveNext

Loop
End With

'dbSpreadsheet.Close

txtProgress = rownumber & " Supplier returns in array OK"
Screen.MousePointer = 1
DoEvents

Column1 = 1300
Column2 = Column1 + 4800
Column3 = Column2 + 1500
Column4 = Column3 + 800
Column5 = Column4 + 800
Column6 = Column5 + 800
Column7 = Column6 + 800




Exit Sub

error_handler:

If Err = 3349 Then
    ' hidden row problem
    GoTo next_line
End If

MsgBox Error(Err), , "Error  " & Err & " on line " & rownumber

End Sub


