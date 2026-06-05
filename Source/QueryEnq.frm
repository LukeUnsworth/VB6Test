VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmQueryEnq 
   Caption         =   "Invoice Query Report"
   ClientHeight    =   9615
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   16410
   Icon            =   "QueryEnq.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9615
   ScaleWidth      =   16410
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkSort 
      Height          =   270
      Left            =   10155
      TabIndex        =   36
      Top             =   1455
      Width           =   315
   End
   Begin VB.CommandButton cmdSearchClear 
      Caption         =   "X"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   5535
      TabIndex        =   35
      Top             =   1440
      Width           =   270
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "?"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   5790
      TabIndex        =   33
      Top             =   1440
      Width           =   270
   End
   Begin VB.TextBox txtSearch 
      Height          =   315
      Left            =   1185
      TabIndex        =   32
      Top             =   1410
      Width           =   4890
   End
   Begin VB.CommandButton cmdSetDate 
      Caption         =   "Current"
      Height          =   300
      Left            =   7020
      TabIndex        =   28
      Top             =   570
      Width           =   870
   End
   Begin VB.ComboBox cboType 
      Height          =   315
      Left            =   7035
      Style           =   2  'Dropdown List
      TabIndex        =   26
      Top             =   150
      Width           =   3870
   End
   Begin MSComCtl2.DTPicker dtpFrom 
      Height          =   315
      Left            =   7995
      TabIndex        =   23
      Top             =   570
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   126156801
      CurrentDate     =   43336
   End
   Begin MSComCtl2.DTPicker dtpTo 
      Height          =   315
      Left            =   9570
      TabIndex        =   22
      Top             =   570
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   126156801
      CurrentDate     =   43336
   End
   Begin VB.CommandButton cmdQueryTools 
      Caption         =   "Tools"
      Height          =   315
      Left            =   7545
      TabIndex        =   21
      Top             =   3705
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton cmdQueryReport 
      Caption         =   "Reports"
      Height          =   315
      Left            =   7005
      TabIndex        =   20
      Top             =   1425
      Width           =   1215
   End
   Begin VB.ComboBox cboAdmin 
      Height          =   315
      Left            =   1185
      Style           =   2  'Dropdown List
      TabIndex        =   18
      Top             =   990
      Width           =   2145
   End
   Begin VB.CommandButton cmdExport 
      BackColor       =   &H0000C000&
      Caption         =   "Export"
      Height          =   315
      Left            =   8325
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   990
      Width           =   1215
   End
   Begin VB.ComboBox cboColour 
      Height          =   315
      Left            =   4470
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   570
      Width           =   1620
   End
   Begin VB.ComboBox cboSalesperson 
      Height          =   315
      Left            =   1185
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   570
      Width           =   2145
   End
   Begin VB.CommandButton cmdRaiseQuery 
      BackColor       =   &H000000FF&
      Caption         =   "New Query"
      Height          =   315
      Left            =   7005
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   990
      Width           =   1215
   End
   Begin VB.ComboBox cboStatus 
      Height          =   315
      Left            =   4470
      TabIndex        =   6
      Text            =   "Combo1"
      Top             =   990
      Width           =   1620
   End
   Begin VB.ComboBox cboController 
      Height          =   315
      Left            =   4470
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   150
      Width           =   1620
   End
   Begin VB.CommandButton cmdShow 
      BackColor       =   &H00FFFF00&
      Caption         =   "Show"
      Height          =   315
      Left            =   9660
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   990
      Width           =   1215
   End
   Begin VB.ComboBox cboBranch 
      Height          =   315
      Left            =   1185
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   150
      Width           =   2145
   End
   Begin MSFlexGridLib.MSFlexGrid grd1 
      Height          =   7620
      Left            =   120
      TabIndex        =   0
      Top             =   1890
      Width           =   16185
      _ExtentX        =   28549
      _ExtentY        =   13441
      _Version        =   393216
   End
   Begin VB.Frame fraSummary 
      BorderStyle     =   0  'None
      Height          =   1875
      Left            =   12060
      TabIndex        =   13
      Top             =   210
      Width           =   4410
      Begin VB.Label lblAwaitingFull 
         Caption         =   "0 queries awaiting full credit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   0
         TabIndex        =   30
         Top             =   990
         Width           =   5190
      End
      Begin VB.Label lblAwaitingPart 
         Caption         =   "0 queries awaiting part credit (e.g. overcharges)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   0
         TabIndex        =   29
         Top             =   1290
         Width           =   5190
      End
      Begin VB.Label lblBlackCount 
         Caption         =   "0 new or updated queries"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   0
         TabIndex        =   16
         Top             =   600
         Width           =   3255
      End
      Begin VB.Label lblOrangeCount 
         Caption         =   "0 queries stale for more than than 24 hours"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   285
         Left            =   0
         TabIndex        =   15
         Top             =   300
         Width           =   3780
      End
      Begin VB.Label lblRedCount 
         Caption         =   "0 queries stale for more than than 48 hours"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   0
         TabIndex        =   14
         Top             =   0
         Width           =   4260
      End
      Begin VB.Label lblAwaitingSpacer 
         Caption         =   "-------------------------------------------------------------------------------------------"
         Height          =   180
         Left            =   0
         TabIndex        =   31
         Top             =   780
         Width           =   4650
      End
   End
   Begin VB.Label lblSearch 
      Caption         =   "Search:"
      Height          =   225
      Left            =   150
      TabIndex        =   34
      Top             =   1455
      Width           =   1125
   End
   Begin VB.Label Label8 
      Caption         =   "Type:"
      Height          =   315
      Left            =   6420
      TabIndex        =   27
      Top             =   195
      Width           =   1335
   End
   Begin VB.Label Label7 
      Caption         =   "-"
      Height          =   240
      Left            =   9420
      TabIndex        =   25
      Top             =   615
      Width           =   1050
   End
   Begin VB.Label Label6 
      Caption         =   "Date:"
      Height          =   300
      Left            =   6420
      TabIndex        =   24
      Top             =   615
      Width           =   675
   End
   Begin VB.Label lblAdmin 
      Caption         =   "Administrator:"
      Height          =   270
      Left            =   150
      TabIndex        =   19
      Top             =   1035
      Width           =   1140
   End
   Begin VB.Label Label5 
      Caption         =   "Colour:"
      Height          =   315
      Left            =   3645
      TabIndex        =   12
      Top             =   615
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "Salesperson:"
      Height          =   270
      Left            =   150
      TabIndex        =   10
      Top             =   615
      Width           =   1140
   End
   Begin VB.Label Label3 
      Caption         =   "Status:"
      Height          =   285
      Left            =   3645
      TabIndex        =   7
      Top             =   1035
      Width           =   1035
   End
   Begin VB.Label Label2 
      Caption         =   "Controller:"
      Height          =   315
      Left            =   3645
      TabIndex        =   5
      Top             =   195
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Branch:"
      Height          =   270
      Left            =   150
      TabIndex        =   4
      Top             =   195
      Width           =   1140
   End
   Begin VB.Menu mnuReportOptions 
      Caption         =   "Report Options"
      Visible         =   0   'False
      Begin VB.Menu mnuStats 
         Caption         =   "Old Stats"
         Index           =   0
         Visible         =   0   'False
      End
      Begin VB.Menu mnuStats 
         Caption         =   "Office"
         Index           =   1
      End
      Begin VB.Menu mnuStats 
         Caption         =   "Salesperson"
         Index           =   2
      End
      Begin VB.Menu mnuStats 
         Caption         =   "Customer Service Co-ordinator"
         Index           =   3
      End
      Begin VB.Menu mnuStats 
         Caption         =   "Invoice Administrator"
         Index           =   4
      End
      Begin VB.Menu mnuStats 
         Caption         =   "Supplier"
         Index           =   5
      End
      Begin VB.Menu mnuSpacer01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuNotGoneThrough 
         Caption         =   "Not gone through for cut off"
      End
      Begin VB.Menu mnuSpacer02 
         Caption         =   "-"
      End
      Begin VB.Menu mnuOutstandingQueries 
         Caption         =   "Outstanding Queries"
         Begin VB.Menu mnuOutstandingQueryType 
            Caption         =   "Outstanding Query Types"
         End
         Begin VB.Menu mnuOutstandingQueryMonth 
            Caption         =   "Outstanding Query Month"
         End
      End
      Begin VB.Menu mnuQueriesOptions 
         Caption         =   "Queries"
         Begin VB.Menu mnuQueries 
            Caption         =   "Queries By Branch"
            Index           =   0
         End
         Begin VB.Menu mnuQueries 
            Caption         =   "Queries By Customer Service"
            Index           =   1
         End
         Begin VB.Menu mnuQueries 
            Caption         =   "Queries By Salesperson"
            Index           =   2
         End
      End
      Begin VB.Menu mnuResolutionTimesOptions 
         Caption         =   "Resolution Times"
         Begin VB.Menu mnuResolutionTimes 
            Caption         =   "Resolution Times By Branch"
            Index           =   0
         End
         Begin VB.Menu mnuResolutionTimes 
            Caption         =   "Resolution Times By Customer Service"
            Index           =   1
         End
         Begin VB.Menu mnuResolutionTimes 
            Caption         =   "Resolution Times By Salesperson"
            Index           =   2
         End
      End
      Begin VB.Menu mnuWeeklyIncome 
         Caption         =   "Invoices Created By Week (Income)"
      End
      Begin VB.Menu mnuCountOptions 
         Caption         =   "Invoice && Credit Counts"
         Begin VB.Menu mnuCounts 
            Caption         =   "Invoice && Credit Count"
            Index           =   0
         End
         Begin VB.Menu mnuCounts 
            Caption         =   "Invoice && Credit Lines Count"
            Index           =   1
         End
         Begin VB.Menu mnuCounts 
            Caption         =   "Invoice && Credit BP Turnover"
            Index           =   2
         End
      End
   End
End
Attribute VB_Name = "frmQueryEnq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public WhichStats As String
Public WhichReport As String

Public Sub ExportQueries(ByRef Header1 As String, ByRef Header2 As String, ByRef Header3 As String, ByRef WorkGrid As MSFlexGrid, ByRef TempName As String)
On Error GoTo CheckError

Dim MyXLApp As Object
Dim MyXLBook As Object
Dim ExcelWasNotRunning As Boolean
Dim GridRow As Integer
Dim GridCol As Integer
Dim SheetRow As Integer
Dim SheetCol As Integer
Dim SheetCounter As Integer
Dim FirstRow As Integer

Screen.MousePointer = 11
DoEvents

Set MyXLApp = CreateObject("Excel.Application")
Set MyXLBook = MyXLApp.Workbooks.Add
MyXLApp.Visible = True
Set MyXLBook = Nothing

'Call ShowHideExcel(True)
MyXLApp.Sheets(MyXLApp.Sheets.Count).Select
MyXLApp.ActiveSheet.Range("A1").Select
DoEvents

MyXLApp.Sheets.Add
If Len(Trim(TempName)) = 0 Then
MyXLApp.ActiveSheet.Name = Format(Now, "DD-MM-YYYY")
Else
    MyXLApp.ActiveSheet.Name = Trim(TempName)
End If
MyXLApp.ActiveSheet.Move after:=MyXLApp.Sheets(MyXLApp.Sheets.Count)
DoEvents

SheetCounter = 1

DeleteSheets:
If SheetCounter = MyXLApp.Sheets.Count Then GoTo NoMoreSheets
MyXLApp.Sheets(SheetCounter).Select
If Trim(MyXLApp.ActiveSheet.Name) <> Trim(TempName) Then
MyXLApp.ActiveSheet.Delete
GoTo DeleteSheets
Else
    SheetCounter = SheetCounter + 1
    GoTo DeleteSheets
End If
NoMoreSheets:

'STOP SCREEN UPDATING TO SPEED IT UP
'MyXLApp.Application.ScreenUpdating = False
DoEvents

'ORIENTATION
MyXLApp.ActiveSheet.PageSetup.Orientation = xlLandscape 'xlPortrait
DoEvents

'GRID LINES
MyXLApp.Parent.Windows(1).DisplayGridlines = True
DoEvents

'MARGINS
MyXLApp.ActiveSheet.PageSetup.LeftMargin = Application.InchesToPoints(0.392) '(0.551181102362205)
MyXLApp.ActiveSheet.PageSetup.RightMargin = Application.InchesToPoints(0.392) '(0.551181102362205)
MyXLApp.ActiveSheet.PageSetup.TopMargin = Application.InchesToPoints(0.588) '(0.984251968503937)
MyXLApp.ActiveSheet.PageSetup.BottomMargin = Application.InchesToPoints(0.588)

MyXLApp.ActiveSheet.Range("A1").Select

SheetRow = 0
SheetCol = 0

If Len(Trim(Header1)) <> 0 Then
MyXLApp.ActiveSheet.Cells(1, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(1, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(1, 1).HorizontalAlignment = 1 'Left
'MyXLApp.ActiveSheet.Cells(1, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(1, 1).value = Header1
SheetRow = 2
End If

If Len(Trim(Header2)) <> 0 Then
MyXLApp.ActiveSheet.Cells(2, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(2, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(2, 1).HorizontalAlignment = 1 'Left
'MyXLApp.ActiveSheet.Cells(2, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(2, 1).value = Header2
SheetRow = 3
End If

If Len(Trim(Header3)) <> 0 Then
MyXLApp.ActiveSheet.Cells(3, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(3, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(3, 1).HorizontalAlignment = 1 'Left
'MyXLApp.ActiveSheet.Cells(3, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(3, 1).value = Header3
SheetRow = 4
End If

FirstRow = 0
DoEvents

For GridRow = 0 To WorkGrid.Rows - 1
    
    WorkGrid.Row = GridRow
    DoEvents
    
    If WorkGrid.RowHeight(GridRow) <> 0 Then
    SheetRow = SheetRow + 1
    SheetCol = 0
    
    If FirstRow = 0 Then
    FirstRow = GridRow
    End If
    DoEvents
    
        For GridCol = 0 To WorkGrid.Cols - 1
            WorkGrid.Col = GridCol
            
            If WorkGrid.ColWidth(WorkGrid.Col) <> 0 Then
            SheetCol = SheetCol + 1
            
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Name = "Arial"
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Size = 10
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = WorkGrid.CellFontBold
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Underline = False
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Color = WorkGrid.CellForeColor
            DoEvents
            
                If FirstRow <> 0 And FirstRow <> 999 Then
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
                End If
                
                'Select Case WorkGrid.ColAlignment(WorkGrid.Col)
                '    Case 0, 1 'Left
                '        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 2 'Left
                '    Case 3 'Centre
                '        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 3 'Centre
                '    Case 6, 7 'Right
                '        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 4 'Right
                '    Case Else
                '        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 2 'Left
                'End Select
                ''MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
           
                If WhichExport = "INVOICEQUERYENQ" Then
                    If WorkGrid.TextMatrix(GridRow, 1) <> "" Then
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = WorkGrid
                    Else
                        If WorkGrid.TextMatrix(GridRow, 1) = "" And (GridCol = 3 Or GridCol = 5) Then
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = WorkGrid
                        
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).WrapText = False
                        End If
                    End If
                    
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Color = WorkGrid.CellForeColor
                    
                Else
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = Replace(WorkGrid, "£", "")
                    If Left(WorkGrid, 1) = "£" Then
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0"
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 2 'Left
                    Else
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "@"
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 2 'Left
                    End If
                End If
            
            
            End If
        Next GridCol
    
        FirstRow = 999
        DoEvents
    
    End If
Next GridRow

'START SCREEN UPDATING TO SPEED IT UP
MyXLApp.Application.ScreenUpdating = True
DoEvents

Set MyXLApp = Nothing

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!" & Chr(10) & Chr(10) & "Finished exporting grid data to Excel.", vbInformation, "Please note...."

Exit Sub

CheckError:

If Err = 91 Then
Err.Clear
On Error GoTo CheckError
Resume Next
Else
    If Err = 429 Then
    ExcelWasNotRunning = True
    Resume Next
    Else
        If Err = 462 Then
        Err.Clear
        On Error GoTo CheckError
        Resume Next
        Else
            If Err = 1004 Then
            Err.Clear
            On Error GoTo CheckError
            Resume Next
            Else
                If Err = 9 Then
                Err.Clear
                Resume Next
                Else
                    MsgBox Err & " - " & Err.Description
                    Err.Clear
                    On Error GoTo CheckError
                    Resume Next
                End If
            End If
        End If
    End If
End If

End Sub

Public Sub SetGridForEnq()

Dim WhichRow As Long
Dim WhichCol As Long

With grd1

    .WordWrap = True
    .MergeCells = flexMergeRestrictRows
    DoEvents
    
    .Rows = 2
    .FixedRows = 1
    .Rows = 1
    DoEvents
    
    .Cols = 27
    .FixedCols = 0
    DoEvents
    
    WhichRow = 0
    .RowHeight(WhichRow) = 480
    
    WhichCol = 0
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Branch"
    
    WhichCol = 1
    .ColWidth(WhichCol) = 750
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Query" & Chr(10) & "No"
    
    WhichCol = 2
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Control"
    
    WhichCol = 3
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Order No"
    
    WhichCol = 4
    .ColWidth(WhichCol) = 750
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Order" & Chr(10) & "Line"
    
    WhichCol = 5
    .ColWidth(WhichCol) = 750
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Order" & Chr(10) & "Rev"
    
    WhichCol = 6
    .ColWidth(WhichCol) = 750
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Sales-" & Chr(10) & "person"
    
    WhichCol = 7
    .ColWidth(WhichCol) = 750
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Admin-" & Chr(10) & "istrator"
    
    WhichCol = 8
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Call Off" & Chr(10) & "No"
    
    WhichCol = 9
    .ColWidth(WhichCol) = 750
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Call Off" & Chr(10) & "Line"
    
    WhichCol = 10
    .ColWidth(WhichCol) = 1350
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Customer"
    
    WhichCol = 11
    .ColWidth(WhichCol) = 1350
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Supplier"
    
    WhichCol = 12
    .ColWidth(WhichCol) = 1650
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Invoice No"
    
    WhichCol = 13
    .ColWidth(WhichCol) = 1650
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Advice Note"
    
    WhichCol = 14
    .ColWidth(WhichCol) = 1650
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Value"
    
    WhichCol = 15
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Delivery" & Chr(10) & "Date"
    
    WhichCol = 16
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Invoice" & Chr(10) & "Date"
    
    WhichCol = 17
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Recieved" & Chr(10) & "Date"
    
    WhichCol = 18
    .ColWidth(WhichCol) = 2000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Type"
    
    WhichCol = 19
    .ColWidth(WhichCol) = 0 '2000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Resolution"

    WhichCol = 20
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Inactive"
    
    WhichCol = 21
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Created" & Chr(10) & "Date"
    
    WhichCol = 22
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Created" & Chr(10) & "By"
    
    WhichCol = 23
    .ColWidth(WhichCol) = 1250
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Modified" & Chr(10) & "Date"
    
    WhichCol = 24
    .ColWidth(WhichCol) = 770
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Modified" & Chr(10) & "By"
    
    
    
    WhichCol = 25
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Escalation"
    
    WhichCol = 26
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Status"
    

End With 'grd1

End Sub

Public Sub SetGridForStats()

Dim WhichRow As Long
Dim WhichCol As Long

With grd1

    .WordWrap = True
    .MergeCells = flexMergeRestrictRows
    DoEvents
    
    .Rows = 2
    .FixedRows = 1
    .Rows = 1
    DoEvents
    
    .Cols = 8
    .FixedCols = 0
    DoEvents
    
    WhichRow = 0
    .RowHeight(WhichRow) = 480
    
    WhichCol = 0
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Branch Code"
    
    WhichCol = 1
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Branch"
    
    WhichCol = 2
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Open Queries In The Office"
    
    WhichCol = 3
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Open Queries In Accounts"
    
    WhichCol = 4
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Date Last Query Closed"
    
    WhichCol = 5
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Date Of Oldest Open Query"
    
    WhichCol = 6
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Average Response Hours (30 Days)"
    
    WhichCol = 7
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Average Close Days (30 Days)"

End With 'grd1

End Sub

Public Sub SetGridForRob(ByVal WhichController As String, ByVal StartRow As Long)

Dim WhichRow As Long
Dim WhichCol As Long

With grd1

    If WhichController = "B" Then GoTo SecondLayer
    
    .Clear
    
    .WordWrap = True
    .MergeCells = flexMergeRestrictRows
    DoEvents
    
    .Rows = 2
    .FixedRows = 0
    .Rows = 2
    DoEvents
    
    .Cols = 13
    .FixedCols = 0
    DoEvents
    
SecondLayer:
    
    WhichRow = StartRow
    .RowHeight(WhichRow) = 240
    If WhichController = "H" Then
    .TextMatrix(WhichRow, 1) = "HQ Control"
    Else
        .TextMatrix(WhichRow, 1) = "Branch Control"
    End If
    Call MakeBold(True, WhichRow, 1)
        
    WhichRow = StartRow + 1
    .RowHeight(WhichRow) = 720
    
    WhichCol = 0
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Office Code"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 1
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Office"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 2
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Stale For More Than 48 Hours"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 3
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Stale For More Than 24 Hours"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 4
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "New And Updated"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 5
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Awaiting Full Credit"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 6
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Awaiting Part Credit"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 7
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Date Last Query Closed"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 8
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Date Of Oldest Open Query"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 9
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Average Response Hours (30 Days)"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 10
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Average Close Days (30 Days)"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 11
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "ClosedDateSort"
    Call MakeBold(True, WhichRow, WhichCol)
    
    WhichCol = 12
    .ColWidth(WhichCol) = 0
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "OldestDateSort"
    Call MakeBold(True, WhichRow, WhichCol)

End With 'grd1

End Sub

Public Sub MakeBold(ByVal TrueFalse As Boolean, ByVal WhichRow As Long, ByVal WhichCol As Long)

grd1.Row = WhichRow
grd1.Col = WhichCol
DoEvents

If TrueFalse = True Then
grd1.CellFontBold = True
Else
    grd1.CellFontBold = False
End If
DoEvents

End Sub

Private Sub cboBranch_Click()

'SALESPERSON
StartSalesperson:
Dim rsSalesperson As ADODB.Recordset

'THIS SELECTS ALL SALESPERSONS FOR THE SELECTED BRANCH
Set rsSalesperson = New ADODB.Recordset
Set rsSalesperson.ActiveConnection = TMBConnection
qsql = "SELECT SLPRSNID, RM00301.ADDRESS3 FROM RM00301"
qsql = qsql & " WHERE INACTIVE = 0"
qsql = qsql & " AND PHONE1 <> 'Y'"
qsql = qsql & " AND PHONE1 <> 'P'"
If cboBranch <> "All" Then
qsql = qsql & " AND COMMCODE = '" & Right(cboBranch, 2) & "'"
End If
rsSalesperson.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

'THIS ONLY SELECTS SALESPERSONS FOR THE SELECTED BRANCH WITH AN OPEN QUERY
'Set rsSalesperson = New ADODB.Recordset
'Set rsSalesperson.ActiveConnection = TMBInvConnection
'qsql = "SELECT DISTINCT Salesperson AS SLPRSNID, RM00301.ADDRESS3 FROM invoice_query_head"
'qsql = qsql & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON invoice_query_head.Salesperson = RM00301.SLPRSNID"
'qsql = qsql & " WHERE Inactive = 0"
'If cboBranch <> "All" Then
'qsql = qsql & " AND Branch = '" & Right(cboBranch, 2) & "'"
'End If
'rsSalesperson.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
'DoEvents

cboSalesperson.Clear
cboSalesperson.AddItem "All"
DoEvents

If rsSalesperson.EOF And rsSalesperson.BOF Then GoTo FinishSalesperson
    
Do While Not rsSalesperson.EOF
    If Trim(llun(rsSalesperson!SLPRSNID)) <> "" Then
    cboSalesperson.AddItem Trim(rsSalesperson!ADDRESS3) & " - " & Trim(rsSalesperson!SLPRSNID)
    End If
rsSalesperson.MoveNext
Loop
DoEvents

FinishSalesperson:

cboSalesperson.ListIndex = 0
DoEvents

rsSalesperson.Close
DoEvents

'ADMINISTRATOR
StartAdministrator:
Dim rsAdmin As ADODB.Recordset

'THIS SELECTS ALL ADMINISTRATORS FOR THE SELECTED BRANCH
Set rsAdmin = New ADODB.Recordset
Set rsAdmin.ActiveConnection = TMBConnection
qsql = "SELECT SLPRSNID, RM00301.ADDRESS3 FROM RM00301"
qsql = qsql & " WHERE INACTIVE = 0"
qsql = qsql & " AND (PHONE1 = 'Y'"
qsql = qsql & " OR PHONE1 = 'ST')"
If cboBranch <> "All" Then
    Select Case Right(cboBranch, 2)
        Case "12", "14", "17", "21", "31", "37", "47", "52"
            qsql = qsql & " AND (COMMCODE = '12'"
            qsql = qsql & " OR COMMCODE = '14'"
            qsql = qsql & " OR COMMCODE = '17'"
            qsql = qsql & " OR COMMCODE = '21'"
            qsql = qsql & " OR COMMCODE = '31'"
            qsql = qsql & " OR COMMCODE = '37'"
            qsql = qsql & " OR COMMCODE = '47'"
            qsql = qsql & " OR COMMCODE = '52')"
        Case "15", "18", "25", "29", "30", "42", "44", "51"
            qsql = qsql & " AND (COMMCODE = '15'"
            qsql = qsql & " OR COMMCODE = '18'"
            qsql = qsql & " OR COMMCODE = '25'"
            qsql = qsql & " OR COMMCODE = '29'"
            qsql = qsql & " OR COMMCODE = '30'"
            qsql = qsql & " OR COMMCODE = '42'"
            qsql = qsql & " OR COMMCODE = '44'"
            qsql = qsql & " OR COMMCODE = '51')"
        Case "22", "40"
            qsql = qsql & " AND (COMMCODE = '22'"
            qsql = qsql & " OR COMMCODE = '40')"
        Case Else
            qsql = qsql & " AND COMMCODE = '" & Right(cboBranch, 2) & "'"
    End Select
End If
rsAdmin.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboAdmin.Clear
cboAdmin.AddItem "All"
DoEvents

If rsAdmin.EOF And rsAdmin.BOF Then GoTo FinishAdministrator
    
Do While Not rsAdmin.EOF
    If Trim(llun(rsAdmin!SLPRSNID)) <> "" Then
    cboAdmin.AddItem Trim(rsAdmin!ADDRESS3) & " - " & Trim(rsAdmin!SLPRSNID)
    End If
rsAdmin.MoveNext
Loop
DoEvents

FinishAdministrator:

cboAdmin.ListIndex = 0
DoEvents

rsAdmin.Close
DoEvents

End Sub

Private Sub cmdExport_Click()

Call ExportQueries(Me.Caption, "", "", Me.grd1, "")

WhichExport = ""
DoEvents

End Sub

Private Sub cmdQueryReport_Click()

Me.PopupMenu mnuReportOptions

End Sub

Private Sub cmdQueryTools_Click()

Dim rsOpen As ADODB.Recordset
Dim rsOrder As ADODB.Recordset
Dim rsTwin As ADODB.Recordset

Set rsOpen = New ADODB.Recordset
Set rsOpen.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM invoice_query_head"
qsql = qsql & " WHERE Inactive = 0"
rsOpen.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

Do While Not rsOpen.EOF
    If Trim(llun(rsOpen!Orderno)) <> "" Then
    Set rsOrder = New ADODB.Recordset
    Set rsOrder.ActiveConnection = TMBInvConnection
    qsql = "SELECT salesperson1 FROM sop_header"
    qsql = qsql & " WHERE orderno = '" & Trim(llun(rsOpen!Orderno)) & "'"
    rsOrder.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
        If Not rsOrder.EOF And Not rsOrder.BOF Then
            'SALESPERSON
            If Trim(llun(rsOpen!salesperson)) = "" Then
            rsOpen!salesperson = Trim(llun(rsOrder!Salesperson1))
            End If
            'ADMINISTRATOR
            Set rsTwin = New ADODB.Recordset
            Set rsTwin.ActiveConnection = TMBConnection
            qsql = "SELECT VENDORID FROM RM00301"
            qsql = qsql & " WHERE SLPRSNID = '" & Trim(llun(rsOrder!Salesperson1)) & "'"
            rsTwin.Open qsql, gstrTMBConnection, adOpenStatic, adLockReadOnly, adCmdText
            DoEvents
            If Trim(llun(rsOpen!Administrator)) = "" Then
            rsOpen!Administrator = Trim(llun(rsTwin!vendorID))
            End If
            rsOpen.Update
            DoEvents
        End If
    End If
rsOpen.MoveNext
Loop

End Sub

Private Sub cmdRaiseQuery_Click()

frmQueries.txtOrder = ""
frmQueries.txtLine = ""
frmQueries.txtRev = ""
frmQueries.cboSalesperson.ListIndex = -1
DoEvents

frmQueries.txtCallOff = ""
frmQueries.txtSuffix = ""
DoEvents

frmQueries.txtAdvice = ""
frmQueries.dtpDelDate.value = Format(Now, "DD/MM/YYYY") '"01/01/" & Year(Now) '"01/01/1900" 'Format(Now, "DD/MM/YYYY")
frmQueries.dtpInvDate = Format(Now, "DD/MM/YYYY") '"01/01/" & Year(Now) '"01/01/1900" 'Format(Now, "DD/MM/YYYY")
frmQueries.dtpRecDate = Format(Now, "DD/MM/YYYY") '"01/01/" & Year(Now) '"01/01/1900" 'Format(Now, "DD/MM/YYYY")
DoEvents

frmQueries.txtQueryNo = "NEW"
frmQueries.txtBranch = Right(cboBranch, 2)
DoEvents

frmQueries.Show vbModal

End Sub

Private Sub cmdSearch_Click()

MsgBox "SEARCH RULES" & Chr(10) & Chr(10) & "Case specific - it will search for upper and lower case" & Chr(10) & Chr(10) & "Includes spaces - the search will include spaces you enter at the beginning or end" & Chr(10) & Chr(10) & "Clear the search - click the cross to remove the search criteria", vbInformation, "Please note...."

End Sub

Private Sub cmdSearchClear_Click()

txtSearch = ""
txtSearch.SetFocus
DoEvents

End Sub

Private Sub cmdShow_Click()

Dim rsQueryHead As ADODB.Recordset
Dim rsQueryLine As ADODB.Recordset
Dim rsPostponedCount As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long
Dim WhichColour As String
Dim WhichDateOne As String
Dim WhichDateTwo As String
Dim BlackCount As Long
Dim RedCount As Long
Dim OrangeCount As Long
Dim WhatSearch As String

WhichReport = "INVOICEQUERYENQ"
WhichExport = "INVOICEQUERYENQ"
DoEvents

Call SetGridForEnq

'grd1.Rows = 1
'DoEvents

grd1.Redraw = False
Screen.MousePointer = 11
DoEvents

Set rsQueryHead = New ADODB.Recordset
Set rsQueryHead.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM invoice_query_head"
qsql = qsql & " WHERE Branch <> 'XX'"
'BRANCH FILTER
Select Case cboBranch
    Case "All"
    Case Else
        qsql = qsql & " AND Branch = '" & Right(cboBranch, 2) & "'"
End Select
'SALESPERSON FILTER
Select Case cboSalesperson
    Case "All"
    Case Else
        qsql = qsql & " AND Salesperson = '" & Right(cboSalesperson, 3) & "'"
End Select
'ADMINISTRATOR FILTER
Select Case cboAdmin
    Case "All"
    Case Else
        qsql = qsql & " AND Administrator = '" & Right(cboAdmin, 3) & "'"
End Select
'COLOUR FILTER
Select Case cboColour
    Case "All"
    Case "Black"
        WhichDateOne = DateAdd("h", -24, Now)
        qsql = qsql & " AND ModifiedDate >= '" & Format(DateAdd("d", 1, WhichDateOne), "MM/DD/YYYY") & "'"
    Case "Orange"
        WhichDateOne = DateAdd("h", -24, Now)
        WhichDateTwo = DateAdd("h", -48, Now)
        qsql = qsql & " AND ModifiedDate <= '" & Format(DateAdd("d", 1, WhichDateOne), "MM/DD/YYYY") & "'"
        qsql = qsql & " AND ModifiedDate >= '" & Format(WhichDateTwo, "MM/DD/YYYY") & "'"
    Case "Red"
        WhichDateOne = DateAdd("h", -48, Now)
        qsql = qsql & " AND ModifiedDate <= '" & Format(WhichDateOne, "MM/DD/YYYY") & "'"
End Select
'CONTROLLER FILTER
Select Case cboController
    Case "All"
    Case "Branch", "Head Office"
        qsql = qsql & " AND QueryControl = '" & UCase(Left(cboController, 1)) & "'"
End Select
'STATUS FILTER
Select Case cboStatus
    Case "All"
    Case "Closed"
        qsql = qsql & " AND Inactive <> 0"
    Case "Open"
        qsql = qsql & " AND Inactive = 0"
        qsql = qsql & " AND ((SUBSTRING(Resolution, 1, 9) <> 'POSTPONED'"
        qsql = qsql & " AND SUBSTRING(Resolution, 1, 8) <> 'Awaiting')"
        qsql = qsql & " OR Resolution IS NULL)"
    Case "Postponed"
        qsql = qsql & " AND SUBSTRING(Resolution, 1, 9) = 'POSTPONED'"
    Case "All Awaiting"
        qsql = qsql & " AND SUBSTRING(Resolution, 1, 8) = 'Awaiting'"
    Case "Awaiting Full Credit"
        qsql = qsql & " AND SUBSTRING(Resolution, 1, 20) = 'Awaiting Full Credit'"
    Case "Awaiting Part Credit (e.g. Overcharges)"
        qsql = qsql & " AND SUBSTRING(Resolution, 1, 20) = 'Awaiting Part Credit'"
End Select
'DATE FILTER
qsql = qsql & " AND CreatedDate >= '" & Format(dtpFrom.value, "MM/DD/YYYY") & "'"
qsql = qsql & " AND CreatedDate <= '" & Format(DateAdd("d", 1, dtpTo.value), "MM/DD/YYYY") & "'"
'TYPE FILTER
Select Case cboType
    Case "All"
    Case Else
        qsql = qsql & " AND Type = '" & Trim(cboType) & "'"
End Select

'SEARCH
If Trim(txtSearch) <> "" Then
WhatSearch = "%" & txtSearch & "%"
qsql = qsql & " AND (QueryNo LIKE '" & WhatSearch & "'"
qsql = qsql & " OR OrderNo LIKE '" & WhatSearch & "'"
qsql = qsql & " OR Salesperson LIKE '" & WhatSearch & "'"
qsql = qsql & " OR Administrator LIKE '" & WhatSearch & "'"
qsql = qsql & " OR CoffNo LIKE '" & WhatSearch & "'"
qsql = qsql & " OR Customer LIKE '" & WhatSearch & "'"
qsql = qsql & " OR Supplier LIKE '" & WhatSearch & "'"
qsql = qsql & " OR SupInvInvoice LIKE '" & WhatSearch & "'"
qsql = qsql & " OR SupInvAdvice LIKE '" & WhatSearch & "')"
End If

qsql = qsql & " ORDER BY QueryNo"
rsQueryHead.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

BlackCount = 0
RedCount = 0
OrangeCount = 0
DoEvents

Do While Not rsQueryHead.EOF
    With grd1
        .Rows = .Rows + 1
        WhichRow = .Rows - 1
        WhichCol = 0
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!branch))
        WhichCol = 1
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!QueryNo))
        WhichCol = 2
        Select Case Trim(llun(rsQueryHead!QueryControl))
            Case "B"
                .TextMatrix(WhichRow, WhichCol) = "Branch"
            Case "H"
                .TextMatrix(WhichRow, WhichCol) = "Head Office"
        End Select
        WhichCol = 3
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Orderno))
        WhichCol = 4
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!OrderLine))
        WhichCol = 5
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!OrderRev))
        WhichCol = 6
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!salesperson))
        WhichCol = 7
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Administrator))
        WhichCol = 8
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!CoffNo))
        WhichCol = 9
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!CoffSuffix))
        WhichCol = 10
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!customer))
        WhichCol = 11
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Supplier))
        WhichCol = 12
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!SupInvInvoice))
        WhichCol = 13
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!SupInvAdvice))
        WhichCol = 14
        .TextMatrix(WhichRow, WhichCol) = Format(LlunNo(rsQueryHead!SupInvValue), "#,###0.00")
        WhichCol = 15
        .TextMatrix(WhichRow, WhichCol) = Format(rsQueryHead!SupInvDelDate, "DD/MM/YYYY")
        WhichCol = 16
        .TextMatrix(WhichRow, WhichCol) = Format(rsQueryHead!SupInvInvDate, "DD/MM/YYYY")
        WhichCol = 17
        .TextMatrix(WhichRow, WhichCol) = Format(rsQueryHead!SupInvRecDate, "DD/MM/YYYY")
        WhichCol = 18
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Type))
        WhichCol = 19
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Resolution))
        WhichCol = 20
        Select Case Trim(llun(rsQueryHead!INACTIVE))
            Case 0
                .TextMatrix(WhichRow, WhichCol) = "Open"
            Case 1
                .TextMatrix(WhichRow, WhichCol) = "Closed"
        End Select
        WhichCol = 21
        .TextMatrix(WhichRow, WhichCol) = Format(rsQueryHead!CreatedDate, "DD/MM/YYYY")
        WhichCol = 22
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!CreatedBy))
        WhichCol = 23
        .TextMatrix(WhichRow, WhichCol) = Format(rsQueryHead!ModifiedDate, "DD/MM/YYYY")
        WhichCol = 24
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!ModifiedBy))
        WhichCol = 25
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Escalation))
        WhichCol = 26
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Status))
    
        'COLOUR THE TEXT
        WhichColour = vbBlack
        If DateDiff("h", .TextMatrix(WhichRow, 23), Now) >= 24 Then
        WhichColour = &H80FF&
        End If
        If DateDiff("h", .TextMatrix(WhichRow, 23), Now) >= 48 Then
        WhichColour = vbRed
        End If
        If LCase(Left(Trim(rsQueryHead!Resolution), 13)) = "awaiting full" Or LCase(Left(Trim(rsQueryHead!Resolution), 13)) = "awaiting part" Then
        WhichColour = vbBlue
        End If
        If WhichColour <> vbBlack Then
            For WhichCol = 0 To .Cols - 1
                .Row = WhichRow
                .Col = WhichCol
                .CellForeColor = WhichColour
            Next WhichCol
        End If
        'If cboStatus = "All" And Trim(llun(rsQueryHead!Inactive)) = True Then
        '    For WhichCol = 0 To .Cols - 1
        '        .Row = WhichRow
        '        .Col = WhichCol
        '        .CellForeColor = vbRed
        '    Next WhichCol
        'End If
        DoEvents
        
        Select Case WhichColour
            Case vbBlack
                BlackCount = BlackCount + 1
            Case vbRed
                RedCount = RedCount + 1
            Case &H80FF&
                OrangeCount = OrangeCount + 1
        End Select
        DoEvents
        
        Set rsQueryLine = New ADODB.Recordset
        Set rsQueryLine.ActiveConnection = TMBInvConnection
        qsql = "SELECT * FROM invoice_query_line"
        qsql = qsql & " WHERE Branch = '" & Trim(rsQueryHead!branch) & "'"
        qsql = qsql & " AND QueryNo = '" & Trim(rsQueryHead!QueryNo) & "'"
        qsql = qsql & " ORDER BY CreatedDate DESC"
        rsQueryLine.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
        DoEvents
        
        Do While Not rsQueryLine.EOF
            .Rows = .Rows + 1
            WhichRow = .Rows - 1
            .MergeRow(WhichRow) = True
                
                WhichCol = 3
                .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryLine!ModifiedBy)) & " (" & Format(rsQueryLine!ModifiedDate, "DD/MM/YYYY") & ")"
                WhichCol = 4
                .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryLine!ModifiedBy)) & " (" & Format(rsQueryLine!ModifiedDate, "DD/MM/YYYY") & ")"
                
                For WhichCol = 5 To .Cols - 1
                    .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryLine!Comment))
                Next WhichCol
                'For WhichCol = 2 To .Cols - 1
                '    .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryLine!Comment))
                'Next WhichCol
            
            'COLOUR THE TEXT
            If WhichColour <> vbBlack Then
                For WhichCol = 0 To .Cols - 1
                    .Row = WhichRow
                    .Col = WhichCol
                    .CellForeColor = WhichColour
                Next WhichCol
            End If
            'If cboStatus = "All" And Trim(llun(rsQueryHead!Inactive)) = True Then
            '    For WhichCol = 0 To .Cols - 1
            '        .Row = WhichRow
            '        .Col = WhichCol
            '        .CellForeColor = vbRed
            '    Next WhichCol
            'End If
            DoEvents
            
        rsQueryLine.MoveNext
        Loop
    
        .Rows = .Rows + 1
        WhichRow = .Rows - 1
        DoEvents
        
        For WhichCol = 0 To .Cols - 1
            .Row = WhichRow
            .Col = WhichCol
            .CellBackColor = vbButtonFace
        Next WhichCol
        DoEvents
        
    End With 'grd1

rsQueryHead.MoveNext
Loop
DoEvents

rsQueryHead.Close
DoEvents

If RedCount = 1 Then
lblRedCount.Caption = RedCount & " query stale for more than than 48 hours"
Else
    lblRedCount.Caption = RedCount & " queries stale for more than than 48 hours"
End If
DoEvents

If OrangeCount = 1 Then
lblOrangeCount.Caption = OrangeCount & " query stale for more than than 24 hours"
Else
    lblOrangeCount.Caption = OrangeCount & " queries stale for more than than 24 hours"
End If
DoEvents

If BlackCount = 1 Then
lblBlackCount.Caption = BlackCount & " new or updated query"
Else
    lblBlackCount.Caption = BlackCount & " new or updated queries"
End If
DoEvents

'POSTPONED COUNT #############################################################################################################################################################################
Dim WhichAwaiting As Long

'lblPostponed.Caption = "0 queries postponed"
lblAwaitingFull.Caption = "0 queries awaiting full credit"
lblAwaitingPart.Caption = "0 queries awaiting part credit (e.g. overcharges)"
DoEvents

For WhichAwaiting = 2 To 3

    'If Left(cboStatus, 9) = "Postponed" And WhichAwaiting <> 1 Then GoTo SkipAwaiting
    'If Left(cboStatus, 13) = "Awaiting Full" And WhichAwaiting <> 2 Then GoTo SkipAwaiting
    'If Left(cboStatus, 13) = "Awaiting Part" And WhichAwaiting <> 3 Then GoTo SkipAwaiting

    Set rsPostponedCount = New ADODB.Recordset
    Set rsPostponedCount.ActiveConnection = TMBInvConnection
    qsql = "SELECT DISTINCT QueryNo FROM invoice_query_head"
    qsql = qsql & " WHERE Branch <> 'XX'"
    'BRANCH FILTER
    Select Case cboBranch
        Case "All"
        Case Else
            qsql = qsql & " AND Branch = '" & Right(cboBranch, 2) & "'"
    End Select
    'SALESPERSON FILTER
    Select Case cboSalesperson
        Case "All"
        Case Else
            qsql = qsql & " AND Salesperson = '" & Right(cboSalesperson, 3) & "'"
    End Select
    'ADMINISTRATOR FILTER
    Select Case cboAdmin
        Case "All"
        Case Else
            qsql = qsql & " AND Administrator = '" & Right(cboAdmin, 3) & "'"
    End Select
    'COLOUR FILTER
    Select Case cboColour
        Case "All"
        Case "Black"
            WhichDateOne = DateAdd("h", -24, Now)
            qsql = qsql & " AND ModifiedDate >= '" & Format(DateAdd("d", 1, WhichDateOne), "MM/DD/YYYY") & "'"
        Case "Orange"
            WhichDateOne = DateAdd("h", -24, Now)
            WhichDateTwo = DateAdd("h", -48, Now)
            qsql = qsql & " AND ModifiedDate <= '" & Format(DateAdd("d", 1, WhichDateOne), "MM/DD/YYYY") & "'"
            qsql = qsql & " AND ModifiedDate >= '" & Format(WhichDateTwo, "MM/DD/YYYY") & "'"
        Case "Red"
            WhichDateOne = DateAdd("h", -48, Now)
            qsql = qsql & " AND ModifiedDate <= '" & Format(WhichDateOne, "MM/DD/YYYY") & "'"
    End Select
    'CONTROLLER FILTER
    Select Case cboController
        Case "All"
        Case "Branch", "Head Office"
            qsql = qsql & " AND QueryControl = '" & UCase(Left(cboController, 1)) & "'"
    End Select
    'SEARCH
    If Trim(txtSearch) <> "" Then
    WhatSearch = "%" & txtSearch & "%"
    qsql = qsql & " AND (QueryNo LIKE '" & WhatSearch & "'"
    qsql = qsql & " OR OrderNo LIKE '" & WhatSearch & "'"
    qsql = qsql & " OR Salesperson LIKE '" & WhatSearch & "'"
    qsql = qsql & " OR Administrator LIKE '" & WhatSearch & "'"
    qsql = qsql & " OR CoffNo LIKE '" & WhatSearch & "'"
    qsql = qsql & " OR Customer LIKE '" & WhatSearch & "'"
    qsql = qsql & " OR Supplier LIKE '" & WhatSearch & "'"
    qsql = qsql & " OR SupInvInvoice LIKE '" & WhatSearch & "'"
    qsql = qsql & " OR SupInvAdvice LIKE '" & WhatSearch & "')"
    End If
    
    'STATUS FILTER
    If WhichAwaiting = 1 Then
    qsql = qsql & " AND SUBSTRING(Resolution, 1, 9) = 'POSTPONED'"
    Else
        If WhichAwaiting = 2 Then
        qsql = qsql & " AND SUBSTRING(Resolution, 1, 13) = 'Awaiting Full'"
        Else
            If WhichAwaiting = 3 Then
            qsql = qsql & " AND SUBSTRING(Resolution, 1, 13) = 'Awaiting Part'"
            End If
        End If
    End If
    qsql = qsql & " ORDER BY QueryNo"
    rsPostponedCount.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    If WhichAwaiting = 1 Then
    'lblPostponed.Caption = Format(LlunNo(rsPostponedCount.RecordCount), "0") & " queries postponed"
    Else
        If WhichAwaiting = 2 Then
        lblAwaitingFull.Caption = Format(LlunNo(rsPostponedCount.RecordCount), "0") & " queries awaiting full credit"
        Else
            If WhichAwaiting = 3 Then
            lblAwaitingPart.Caption = Format(LlunNo(rsPostponedCount.RecordCount), "0") & " queries awaiting part credit (e.g. overcharges)"
            End If
        End If
    End If
    DoEvents

SkipAwaiting:

Next WhichAwaiting
DoEvents


'#############################################################################################################################################################################################

grd1.Redraw = True
Screen.MousePointer = 1
DoEvents

End Sub

Private Sub Form_Activate()

cmdShow_Click

End Sub

Private Sub Form_Load()

Dim rsBranches As ADODB.Recordset
Dim rsTypes As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long
Dim WhichIndex As Long

'If DBUser = "SEJ" Then
cmdQueryReport.Visible = True
'cmdQueryTools.Visible = True
'Else
'    cmdQueryReport.Visible = False
    cmdQueryTools.Visible = False
'End If
DoEvents

'BRANCHES
Set rsBranches = New ADODB.Recordset
Set rsBranches.ActiveConnection = TMBInvConnection
qsql = "SELECT branchcd, branchname FROM BranchNEW"
qsql = qsql & " WHERE Active <> 0"
If HQVersion Then
Else
    qsql = qsql & " AND branchcd = '" & gstrBranchNumber & "'"
End If
qsql = qsql & " ORDER BY branchname"
rsBranches.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboBranch.Clear
If HQVersion Then
cboBranch.AddItem "All"
End If
WhichIndex = -1
DoEvents

Do While Not rsBranches.EOF
    cboBranch.AddItem Trim(llun(rsBranches!branchname)) & " - " & Trim(llun(rsBranches!branchcd))
    If Trim(llun(rsBranches!branchcd)) = gstrBranchNumber Then
    WhichIndex = cboBranch.ListCount - 1
    End If
rsBranches.MoveNext
Loop
DoEvents

'If cboBranch.ListIndex >= 0 Then
'cboBranch_Click
'End If

rsBranches.Close
DoEvents

cboBranch.ListIndex = WhichIndex
DoEvents

'SALESPERSON
'cboSalesperson.Clear
'DoEvents

'COLOUR
cboColour.Clear
cboColour.AddItem "All"
cboColour.AddItem "Black"
cboColour.AddItem "Orange"
cboColour.AddItem "Red"
DoEvents

cboColour.ListIndex = 0
DoEvents

'CONTROLLER
cboController.Clear
cboController.AddItem "All"
cboController.AddItem "Branch"
cboController.AddItem "Head Office"
DoEvents

If DBUser = "JTS" Or DBUser = "RXB" Or DBUser = "REP" Or DBUser = "AXM" Or DBUser = "CZS" Then
cboController.ListIndex = 1
cboController.Enabled = True
Else
    If HQVersion Then
    cboController.ListIndex = 2
    cboController.Enabled = True
    Else
        cboController.ListIndex = 1
        cboController.Enabled = False
    End If
End If
DoEvents

'STATUS
cboStatus.Clear
cboStatus.AddItem "All"
cboStatus.AddItem "Closed"
cboStatus.AddItem "Open"
'cboStatus.AddItem "Postponed"
DoEvents

If UCase(Trim(gstrUSRCLASS)) = "ACCOUNTS" Or UCase(Trim(gstrUSRCLASS)) = "DIRECTOR" Then
lblAwaitingSpacer.Visible = True
lblAwaitingFull.Visible = True
lblAwaitingPart.Visible = True
cboStatus.AddItem "All Awaiting"
cboStatus.AddItem "Awaiting Full Credit"
cboStatus.AddItem "Awaiting Part Credit (e.g. Overcharges)"
Else
    lblAwaitingSpacer.Visible = False
    Me.lblAwaitingFull.Visible = False
    Me.lblAwaitingPart.Visible = False
End If
DoEvents

cboStatus.ListIndex = 2
DoEvents

'DATES
dtpFrom = "01/01/1990"
dtpTo = Format(Now, "DD/MM/YYYY")
DoEvents

'TYPES
Set rsTypes = New ADODB.Recordset
Set rsTypes.ActiveConnection = TMBInvConnection
qsql = "SELECT DISTINCT Type FROM invoice_query_reasons"
rsTypes.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

cboType.Clear
DoEvents

cboType.AddItem "All"
DoEvents

Do While Not rsTypes.EOF
    cboType.AddItem Trim(rsTypes!Type)
rsTypes.MoveNext
Loop
DoEvents

rsTypes.Close
DoEvents

cboType.ListIndex = 0
DoEvents

'SHOW CLOSED
'chkClosedToo.value = 0
'DoEvents

Call SetGridForEnq

If DBUser = "JTS" Or DBUser = "RXB" Or DBUser = "REP" Or DBUser = "AXM" Or DBUser = "CZS" Then
cmdRaiseQuery.Visible = False
Else
    If HQVersion Then
    cmdRaiseQuery.Visible = True
    Else
        cmdRaiseQuery.Visible = False
    End If
End If
DoEvents

End Sub

Private Sub grd1_DblClick()
On Error GoTo CheckError:

Dim WhichListIndex As Long



If WhichReport <> "INVOICEQUERYENQ" Then

Dim grdRow As Long
Dim grdCol As Long
Dim wrkRow As Long
Dim wrkCol As Long

grdRow = grd1.Row
grdCol = 1

If grd1.TextMatrix(grdRow, grdCol) = "Office" Then
    
    wrkRow = grdRow
    
    Do Until grd1.TextMatrix(wrkRow, grdCol) = "Totals"
        wrkRow = wrkRow + 1
    Loop

End If

If grdRow <> wrkRow Then
    If grdRow < wrkRow Then
    
        If grd1.Col = 7 Then
        wrkCol = 11
        Else
            If grd1.Col = 8 Then
            wrkCol = 12
            Else
                wrkCol = grd1.Col
            End If
        End If
        
        grd1.Col = wrkCol
    
    grd1.Row = grdRow + 1
    grd1.RowSel = wrkRow - 1
    
        If chkSort.value = 0 Then
        grd1.Sort = 2
        chkSort.value = 1
        Else
            grd1.Sort = 3
            chkSort.value = 0
        End If
        
        grd1.Col = grdCol
        
    DoEvents
    
    End If
End If

Exit Sub
End If



Screen.MousePointer = 11
DoEvents

With grd1

CheckForQueryNo:

    If Trim(.TextMatrix(grd1.Row, 0)) = "" Then
    .Row = .Row - 1
    GoTo CheckForQueryNo
    End If
    DoEvents

    frmQueries.txtOrder = .TextMatrix(grd1.Row, 3)
    frmQueries.txtLine = .TextMatrix(grd1.Row, 4)
    frmQueries.txtRev = .TextMatrix(grd1.Row, 5)
    
    'SALESPERSON
    If Trim(.TextMatrix(grd1.Row, 6)) <> "" Then
        frmQueries.cboSalesperson.ListIndex = -1
        For WhichListIndex = 0 To frmQueries.cboSalesperson.ListCount - 1
            If Right(frmQueries.cboSalesperson.List(WhichListIndex), 3) = .TextMatrix(grd1.Row, 6) Then
            frmQueries.cboSalesperson.ListIndex = WhichListIndex
            Exit For
            End If
        Next WhichListIndex
    Else
        frmQueries.cboSalesperson.ListIndex = -1
    End If
    DoEvents
    
    'ADMINISTRATOR
    If Trim(.TextMatrix(grd1.Row, 7)) <> "" Then
        frmQueries.cboAdmin.ListIndex = -1
        For WhichListIndex = 0 To frmQueries.cboAdmin.ListCount - 1
            If Right(frmQueries.cboAdmin.List(WhichListIndex), 3) = .TextMatrix(grd1.Row, 7) Then
            frmQueries.cboAdmin.ListIndex = WhichListIndex
            Exit For
            End If
        Next WhichListIndex
    Else
        frmQueries.cboAdmin.ListIndex = -1
    End If
    DoEvents
    
    frmQueries.txtCallOff = .TextMatrix(grd1.Row, 8)
    frmQueries.txtSuffix = .TextMatrix(grd1.Row, 9)
    DoEvents
    
    'CUSTOMER
    frmQueries.txtCustomer = .TextMatrix(grd1.Row, 10)
    DoEvents
    
    'SUPPLIER
    If Trim(.TextMatrix(grd1.Row, 11)) <> "" Then
        frmQueries.cboSupplier.ListIndex = -1
        For WhichListIndex = 0 To frmQueries.cboSupplier.ListCount - 1
            'debug.print Right(frmQueries.cboSupplier.List(WhichListIndex), 10)
            If Right(frmQueries.cboSupplier.List(WhichListIndex), 10) = .TextMatrix(grd1.Row, 11) Then
            frmQueries.cboSupplier.ListIndex = WhichListIndex
            Exit For
            End If
        Next WhichListIndex
    Else
        frmQueries.cboSupplier.ListIndex = -1
    End If
    DoEvents
    
    If frmQueries.cboSupplier.ListIndex = -1 Then
    frmQueries.cboSupplier.AddItem .TextMatrix(grd1.Row, 11)
    frmQueries.cboSupplier.ListIndex = frmQueries.cboSupplier.ListCount - 1
    frmQueries.cboSupplier.Enabled = True
    MsgBox "RESELECT SUPPLIER NOW!"
    End If
    DoEvents
    
    frmQueries.txtCallOff = .TextMatrix(grd1.Row, 8)
    frmQueries.txtSuffix = .TextMatrix(grd1.Row, 9)
    'frmQueries.txtSupplier = .TextMatrix(grd1.Row, 11)
    DoEvents
    
    'INVOICE NUMBERS & VALUE
    frmQueries.txtInvoiceNo = .TextMatrix(grd1.Row, 12)
    frmQueries.txtAdvice = .TextMatrix(grd1.Row, 13)
    frmQueries.txtInvoiceValue = .TextMatrix(grd1.Row, 14)
    
    'INVOICE DATES
    frmQueries.dtpDelDate.value = .TextMatrix(grd1.Row, 15)
    frmQueries.dtpInvDate.value = .TextMatrix(grd1.Row, 16)
    If .TextMatrix(grd1.Row, 17) <> "" Then
    frmQueries.dtpRecDate.value = .TextMatrix(grd1.Row, 17)
    Else
        frmQueries.dtpRecDate.value = .TextMatrix(grd1.Row, 16)
    End If
    
    'ESCALATION
    If .TextMatrix(grd1.Row, 25) <> "" Then
    frmQueries.cboEscalation = .TextMatrix(grd1.Row, 25)
    End If
    
    'STATUS
    frmQueries.txtStatus = .TextMatrix(grd1.Row, 26)
    DoEvents
    
    frmQueries.txtQueryNo = .TextMatrix(grd1.Row, 1)
    frmQueries.txtBranch = .TextMatrix(grd1.Row, 0)
    DoEvents
End With 'grd1

Screen.MousePointer = 1
DoEvents

frmQueries.Show vbModal

Exit Sub

CheckError:

If Err = 383 Then
Err.Clear
frmQueries.cboSalesperson.AddItem grd1.TextMatrix(grd1.Row, 6)
frmQueries.cboSalesperson = grd1.TextMatrix(grd1.Row, 6)
Resume Next
Else
    MsgBox Err & " - " & Err.Description
End If

End Sub

Private Sub Label6_Click()

If Day(Now) <= 10 Then
dtpFrom = "01/" & Format(DateAdd("m", -1, Now), "MM/YYYY")
dtpTo = DateAdd("d", -1, "01/" & Format(Now, "MM/YYYY"))
Else
    dtpFrom = "01/" & Format(Now, "MM/YYYY")
    dtpTo = Format(Now, "DD/MM/YYYY") 'DateAdd("d", -1, "01/" & Format(DateAdd("m", 1, Now), "MM/YYYY"))
End If
DoEvents

End Sub

Public Sub InvoiceQueryStats(ByVal WhichStats As String)

Dim rsRecordset As ADODB.Recordset
Dim rsOpen As ADODB.Recordset
Dim rsLastClosed As ADODB.Recordset
Dim rsOldestOpen As ADODB.Recordset
Dim rsAverageResp As ADODB.Recordset
Dim rsAverageClose As ADODB.Recordset
Dim rsFirstLine As ADODB.Recordset
Dim rsLastLine As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long
Dim ResponseCount As Long
Dim ResponseAverage As Long
Dim ResponseStore As String
Dim RedCount As Long
Dim OrangeCount As Long
Dim BlackCount As Long
Dim FullCount As Long
Dim PartCount As Long
Dim WhichColour As String
Dim BlackTotal As Long
Dim RedTotal As Long
Dim OrangeTotal As Long
Dim FullTotal As Long
Dim PartTotal As Long
Dim WhichController As String
Dim StartRow As Long

WhichController = "H"
StartRow = 0
DoEvents

NextLayer:

If WhichController = "H" Then
Call SetGridForRob(WhichController, StartRow)
Else
    Call SetGridForRob(WhichController, StartRow)
End If

grd1.Redraw = False
DoEvents

Select Case WhichStats
    Case "OFFICE"
        Set rsRecordset = New ADODB.Recordset
        Set rsRecordset.ActiveConnection = TMBInvConnection
        qsql = "SELECT branchcd AS Code, branchname AS Name FROM BranchNEW"
        qsql = qsql & " WHERE Active <> 0"
        qsql = qsql & " AND branchcd <> 61"
        qsql = qsql & " ORDER BY Name ASC"
        rsRecordset.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    Case "SALES"
        Set rsRecordset = New ADODB.Recordset
        Set rsRecordset.ActiveConnection = TMBInvConnection
        qsql = "SELECT DISTINCT invoice_query_head.Salesperson AS Code, RM00301.ADDRESS3 AS Name FROM invoice_query_head"
        qsql = qsql & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON invoice_query_head.Salesperson = RM00301.SLPRSNID"
        qsql = qsql & " ORDER BY Name ASC"
        rsRecordset.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    Case "ADMIN"
        Set rsRecordset = New ADODB.Recordset
        Set rsRecordset.ActiveConnection = TMBInvConnection
        qsql = "SELECT DISTINCT invoice_query_head.Administrator AS Code, RM00301.ADDRESS3 AS Name FROM invoice_query_head"
        qsql = qsql & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON invoice_query_head.Administrator = RM00301.SLPRSNID"
        qsql = qsql & " ORDER BY Name ASC"
        rsRecordset.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    Case "INV"
        Set rsRecordset = New ADODB.Recordset
        Set rsRecordset.ActiveConnection = TMBInvConnection
        qsql = "SELECT DISTINCT invoice_query_head.CreatedBy AS Code, RM00301.ADDRESS3 AS Name FROM invoice_query_head"
        qsql = qsql & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.RM00301) AS RM00301 ON invoice_query_head.CreatedBy = RM00301.SLPRSNID"
        qsql = qsql & " WHERE SUBSTRING(RM00301.PHONE1, 1, 1) = 'I'"
        qsql = qsql & " ORDER BY Name ASC"
        rsRecordset.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    Case "SUPP"
        Set rsRecordset = New ADODB.Recordset
        Set rsRecordset.ActiveConnection = TMBInvConnection
        qsql = "SELECT DISTINCT invoice_query_head.Supplier AS Code, PM00200.VENDNAME AS Name FROM invoice_query_head"
        qsql = qsql & " INNER JOIN OPENROWSET('MSDASQL','" & gstrTMBConnection & "',TMB.dbo.PM00200) AS PM00200 ON invoice_query_head.Supplier = PM00200.VENDORID"
        qsql = qsql & " ORDER BY Name ASC"
        rsRecordset.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
End Select
DoEvents

RedTotal = 0
OrangeTotal = 0
BlackTotal = 0
FullTotal = 0
PartTotal = 0
DoEvents

'LOOP THROUGH ACTIVE BRANCHES
Do While Not rsRecordset.EOF

    RedCount = 0
    OrangeCount = 0
    BlackCount = 0
    FullCount = 0
    PartCount = 0
    DoEvents
    
    grd1.Rows = grd1.Rows + 1
    WhichRow = grd1.Rows - 1
    
    'COLOUR THE TEXT
    grd1.Row = WhichRow
    grd1.Col = 2
    grd1.CellForeColor = vbRed
    grd1.CellFontBold = True
    grd1.Col = 3
    grd1.CellForeColor = &H80FF&
    grd1.CellFontBold = True
    grd1.Col = 4
    grd1.CellForeColor = vbBlack
    grd1.CellFontBold = True
    grd1.Col = 5
    grd1.CellForeColor = vbBlue
    grd1.CellFontBold = True
    grd1.Col = 6
    grd1.CellForeColor = vbBlue
    grd1.CellFontBold = True
    DoEvents
    
    WhichCol = 0
    grd1.TextMatrix(WhichRow, WhichCol) = Trim(rsRecordset!Code)
    WhichCol = 1
    grd1.TextMatrix(WhichRow, WhichCol) = Trim(rsRecordset!Name)
    
    'OPEN QUERIES
    Set rsOpen = New ADODB.Recordset
    Set rsOpen.ActiveConnection = TMBInvConnection
    qsql = "SELECT QueryNo, QueryControl, ModifiedDate, Resolution FROM invoice_query_head"
    Select Case WhichStats
        Case "OFFICE"
            qsql = qsql & " WHERE Branch = '" & Trim(rsRecordset!Code) & "'"
        Case "SALES"
            qsql = qsql & " WHERE Salesperson = '" & Trim(rsRecordset!Code) & "'"
        Case "ADMIN"
            qsql = qsql & " WHERE Administrator = '" & Trim(rsRecordset!Code) & "'"
        Case "INV"
            qsql = qsql & " WHERE CreatedBy = '" & Trim(rsRecordset!Code) & "'"
        Case "SUPP"
            qsql = qsql & " WHERE Supplier = '" & Trim(rsRecordset!Code) & "'"
    End Select
    qsql = qsql & " AND Inactive = 0"
    If WhichController = "H" Then
    qsql = qsql & " AND QueryControl = 'H'"
    Else
        qsql = qsql & " AND QueryControl = 'B'"
    End If
    qsql = qsql & " ORDER BY QueryNo ASC"
    rsOpen.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    Do While Not rsOpen.EOF
        WhichColour = vbBlack
        DoEvents
        
        '24 HOURS
        If DateDiff("h", Format(rsOpen!ModifiedDate, "DD/MM/YYYY"), Format(Now, "DD/MM/YYYY")) >= 24 Then
        WhichColour = &H80FF&
        End If
        DoEvents
        
        '48 HOURS
        If DateDiff("h", Format(rsOpen!ModifiedDate, "DD/MM/YYYY"), Format(Now, "DD/MM/YYYY")) >= 48 Then
        WhichColour = vbRed
        End If
        DoEvents
        
        'AWAITING FULL CREDIT
        If LCase(Left(Trim(rsOpen!Resolution), 13)) = "awaiting full" Then
        WhichColour = vbBlue
        FullCount = FullCount + 1
        grd1.TextMatrix(WhichRow, 5) = FullCount
        End If
        DoEvents
        
        'AWAITING PART CREDIT
        If LCase(Left(Trim(rsOpen!Resolution), 13)) = "awaiting part" Then
        WhichColour = vbBlue
        PartCount = PartCount + 1
        grd1.TextMatrix(WhichRow, 6) = PartCount
        
        End If
        DoEvents
        
        'COUNT THE COLOURS
        Select Case WhichColour
            Case vbRed
                RedCount = RedCount + 1
                grd1.TextMatrix(WhichRow, 2) = RedCount
            Case &H80FF&
                OrangeCount = OrangeCount + 1
                grd1.TextMatrix(WhichRow, 3) = OrangeCount
            Case vbBlack
                BlackCount = BlackCount + 1
                grd1.TextMatrix(WhichRow, 4) = BlackCount
        End Select
        DoEvents
    
        rsOpen.MoveNext
    Loop
    DoEvents
    
    RedTotal = RedTotal + RedCount
    OrangeTotal = OrangeTotal + OrangeCount
    BlackTotal = BlackTotal + BlackCount
    FullTotal = FullTotal + FullCount
    PartTotal = PartTotal + PartCount
    DoEvents
    
    'HIDE THE ROW
    If WhichStats = "SUPP" Then
        If grd1.TextMatrix(WhichRow, 2) = "" And grd1.TextMatrix(WhichRow, 3) = "" And grd1.TextMatrix(WhichRow, 4) = "" And grd1.TextMatrix(WhichRow, 5) = "" And grd1.TextMatrix(WhichRow, 6) = "" Then
        grd1.RowHeight(WhichRow) = 0
        DoEvents
        End If
    End If
    
    'LAST CLOSED QUERY
    Set rsLastClosed = New ADODB.Recordset
    Set rsLastClosed.ActiveConnection = TMBInvConnection
    qsql = "SELECT invoice_query_head.QueryNo, invoice_query_line.ModifiedDate FROM invoice_query_head"
    qsql = qsql & " INNER JOIN invoice_query_line ON invoice_query_head.Branch = invoice_query_line.Branch AND invoice_query_head.QueryNo = invoice_query_line.QueryNo"
    Select Case WhichStats
        Case "OFFICE"
            qsql = qsql & " WHERE invoice_query_head.Branch = '" & Trim(rsRecordset!Code) & "'"
        Case "SALES"
            qsql = qsql & " WHERE invoice_query_head.Salesperson = '" & Trim(rsRecordset!Code) & "'"
        Case "ADMIN"
            qsql = qsql & " WHERE invoice_query_head.Administrator = '" & Trim(rsRecordset!Code) & "'"
        Case "INV"
            qsql = qsql & " WHERE invoice_query_head.CreatedBy = '" & Trim(rsRecordset!Code) & "'"
        Case "SUPP"
            qsql = qsql & " WHERE invoice_query_head.Supplier = '" & Trim(rsRecordset!Code) & "'"
    End Select
    qsql = qsql & " AND invoice_query_head.Inactive <> 0"
    qsql = qsql & " ORDER BY invoice_query_line.ModifiedDate DESC"
    rsLastClosed.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    WhichCol = 7
    If rsLastClosed.EOF And rsLastClosed.BOF Then
    grd1.TextMatrix(WhichRow, WhichCol) = ""
    grd1.TextMatrix(WhichRow, 11) = ""
    Else
        grd1.TextMatrix(WhichRow, WhichCol) = Format(rsLastClosed!ModifiedDate, "DD/MM/YYYY")
        grd1.TextMatrix(WhichRow, 11) = Format(rsLastClosed!ModifiedDate, "YYYYMMDD")
    End If
    DoEvents
    
    'OLDEST OPEN QUERY
    Set rsOldestOpen = New ADODB.Recordset
    Set rsOldestOpen.ActiveConnection = TMBInvConnection
    qsql = "SELECT invoice_query_head.QueryNo, invoice_query_line.CreatedDate FROM invoice_query_head"
    qsql = qsql & " INNER JOIN invoice_query_line ON invoice_query_head.Branch = invoice_query_line.Branch AND invoice_query_head.QueryNo = invoice_query_line.QueryNo"
    Select Case WhichStats
        Case "OFFICE"
            qsql = qsql & " WHERE invoice_query_head.Branch = '" & Trim(rsRecordset!Code) & "'"
        Case "SALES"
            qsql = qsql & " WHERE invoice_query_head.Salesperson = '" & Trim(rsRecordset!Code) & "'"
        Case "ADMIN"
            qsql = qsql & " WHERE invoice_query_head.Administrator = '" & Trim(rsRecordset!Code) & "'"
        Case "INV"
            qsql = qsql & " WHERE invoice_query_head.CreatedBy = '" & Trim(rsRecordset!Code) & "'"
        Case "SUPP"
            qsql = qsql & " WHERE invoice_query_head.Supplier = '" & Trim(rsRecordset!Code) & "'"
    End Select
    qsql = qsql & " AND invoice_query_head.Inactive = 0"
    qsql = qsql & " ORDER BY invoice_query_line.ModifiedDate ASC"
    rsOldestOpen.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    WhichCol = 8
    If rsOldestOpen.EOF And rsOldestOpen.BOF Then
    grd1.TextMatrix(WhichRow, WhichCol) = ""
    grd1.TextMatrix(WhichRow, 12) = ""
    Else
        grd1.TextMatrix(WhichRow, WhichCol) = Format(rsOldestOpen!CreatedDate, "DD/MM/YYYY")
        grd1.TextMatrix(WhichRow, 12) = Format(rsOldestOpen!CreatedDate, "YYYYMMDD")
    End If
    DoEvents
    
    'AVERAGE RESPONSE TIME
    Set rsAverageResp = New ADODB.Recordset
    Set rsAverageResp.ActiveConnection = TMBInvConnection
    qsql = "SELECT invoice_query_line.QueryNo, invoice_query_line.CreatedDate FROM invoice_query_line"
    qsql = qsql & " INNER JOIN invoice_query_head ON invoice_query_line.Branch = invoice_query_head.Branch AND invoice_query_line.QueryNo = invoice_query_head.QueryNo"
    Select Case WhichStats
        Case "OFFICE"
            qsql = qsql & " WHERE invoice_query_line.Branch = '" & Trim(rsRecordset!Code) & "'"
        Case "SALES"
            qsql = qsql & " WHERE invoice_query_head.Salesperson = '" & Trim(rsRecordset!Code) & "'"
        Case "ADMIN"
            qsql = qsql & " WHERE invoice_query_head.Administrator = '" & Trim(rsRecordset!Code) & "'"
        Case "INV"
            qsql = qsql & " WHERE invoice_query_head.CreatedBy = '" & Trim(rsRecordset!Code) & "'"
        Case "SUPP"
            qsql = qsql & " WHERE invoice_query_head.Supplier = '" & Trim(rsRecordset!Code) & "'"
    End Select
    qsql = qsql & " AND invoice_query_line.CreatedDate >= '" & Format(DateAdd("d", -30, Now), "MM/DD/YYYY") & "'"
    qsql = qsql & " ORDER BY invoice_query_line.CreatedDate ASC"
    rsAverageResp.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    ResponseCount = 0
    ResponseAverage = 0
    ResponseStore = ""
    DoEvents
    
    'debug.print rsAverageResp.RecordCount
    
    Do While Not rsAverageResp.EOF
        ResponseCount = ResponseCount + 1
        If ResponseStore = "" Then
        ResponseStore = rsAverageResp!CreatedDate
        Else
            'debug.print DateDiff("h", ResponseStore, rsAverageResp!CreatedDate)
            ResponseAverage = ResponseAverage + DateDiff("h", ResponseStore, rsAverageResp!CreatedDate)
            ResponseStore = rsAverageResp!CreatedDate
        End If
    rsAverageResp.MoveNext
    Loop
    
    WhichCol = 9
    If ResponseCount = 0 Then
    grd1.TextMatrix(WhichRow, WhichCol) = "0"
    Else
        If ResponseCount = 1 Then
        grd1.TextMatrix(WhichRow, WhichCol) = Format(ResponseAverage / ResponseCount, "0")
        'MsgBox "SIMON"
        Else
            grd1.TextMatrix(WhichRow, WhichCol) = Format(ResponseAverage / ResponseCount, "0")
        End If
    End If
    
    'AVERAGE CLOSE TIME
    Set rsAverageClose = New ADODB.Recordset
    Set rsAverageClose.ActiveConnection = TMBInvConnection
    qsql = "SELECT DISTINCT invoice_query_line.QueryNo FROM invoice_query_line"
    qsql = qsql & " INNER JOIN invoice_query_head ON invoice_query_line.Branch = invoice_query_head.Branch AND invoice_query_line.QueryNo = invoice_query_head.QueryNo"
    Select Case WhichStats
        Case "OFFICE"
            qsql = qsql & " WHERE invoice_query_line.Branch = '" & Trim(rsRecordset!Code) & "'"
        Case "SALES"
            qsql = qsql & " WHERE invoice_query_head.Salesperson = '" & Trim(rsRecordset!Code) & "'"
        Case "ADMIN"
            qsql = qsql & " WHERE invoice_query_head.Administrator = '" & Trim(rsRecordset!Code) & "'"
        Case "INV"
            qsql = qsql & " WHERE invoice_query_head.CreatedBy = '" & Trim(rsRecordset!Code) & "'"
        Case "SUPP"
            qsql = qsql & " WHERE invoice_query_head.Supplier = '" & Trim(rsRecordset!Code) & "'"
    End Select
    qsql = qsql & " AND invoice_query_head.Inactive <> 0"
    qsql = qsql & " AND invoice_query_line.CreatedDate >= '" & Format(DateAdd("d", -30, Now), "MM/DD/YYYY") & "'"
    qsql = qsql & " ORDER BY invoice_query_line.QueryNo ASC"
    rsAverageClose.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    ResponseCount = 0
    ResponseAverage = 0
    ResponseStore = ""
    DoEvents
    
    Do While Not rsAverageClose.EOF
    
        ResponseCount = ResponseCount + 1
        
        Set rsFirstLine = New ADODB.Recordset
        Set rsFirstLine.ActiveConnection = TMBInvConnection
        qsql = "SELECT TOP 1 invoice_query_line.CreatedDate FROM invoice_query_line"
        qsql = qsql & " INNER JOIN invoice_query_head ON invoice_query_line.Branch = invoice_query_head.Branch AND invoice_query_line.QueryNo = invoice_query_head.QueryNo"
        Select Case WhichStats
            Case "OFFICE"
                qsql = qsql & " WHERE invoice_query_line.Branch = '" & Trim(rsRecordset!Code) & "'"
            Case "SALES"
                qsql = qsql & " WHERE invoice_query_head.Salesperson = '" & Trim(rsRecordset!Code) & "'"
            Case "ADMIN"
                qsql = qsql & " WHERE invoice_query_head.Administrator = '" & Trim(rsRecordset!Code) & "'"
            Case "INV"
                qsql = qsql & " WHERE invoice_query_head.CreatedBy = '" & Trim(rsRecordset!Code) & "'"
            Case "SUPP"
                qsql = qsql & " WHERE invoice_query_head.Supplier = '" & Trim(rsRecordset!Code) & "'"
        End Select
        qsql = qsql & " AND invoice_query_line.QueryNo = '" & Trim(rsAverageClose!QueryNo) & "'"
        qsql = qsql & " ORDER BY invoice_query_line.CreatedDate ASC"
        rsFirstLine.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
        DoEvents
        
        Set rsLastLine = New ADODB.Recordset
        Set rsLastLine.ActiveConnection = TMBInvConnection
        qsql = "SELECT Top 1 invoice_query_line.CreatedDate FROM invoice_query_line"
        qsql = qsql & " INNER JOIN invoice_query_head ON invoice_query_line.Branch = invoice_query_head.Branch AND invoice_query_line.QueryNo = invoice_query_head.QueryNo"
        Select Case WhichStats
            Case "OFFICE"
                qsql = qsql & " WHERE invoice_query_line.Branch = '" & Trim(rsRecordset!Code) & "'"
            Case "SALES"
                qsql = qsql & " WHERE invoice_query_head.Salesperson = '" & Trim(rsRecordset!Code) & "'"
            Case "ADMIN"
                qsql = qsql & " WHERE invoice_query_head.Administrator = '" & Trim(rsRecordset!Code) & "'"
            Case "INV"
                qsql = qsql & " WHERE invoice_query_head.CreatedBy = '" & Trim(rsRecordset!Code) & "'"
            Case "SUPP"
                qsql = qsql & " WHERE invoice_query_head.Supplier = '" & Trim(rsRecordset!Code) & "'"
        End Select
        qsql = qsql & " AND invoice_query_line.QueryNo = '" & Trim(rsAverageClose!QueryNo) & "'"
        qsql = qsql & " ORDER BY invoice_query_line.CreatedDate DESC"
        rsLastLine.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
        DoEvents
    
        'debug.print DateDiff("d", rsFirstLine!CreatedDate, rsLastLine!CreatedDate)
        ResponseAverage = ResponseAverage + DateDiff("d", rsFirstLine!CreatedDate, rsLastLine!CreatedDate)
    
        'debug.print Trim(rsAverageClose!QueryNo)
    
    rsAverageClose.MoveNext
    Loop
    
    WhichCol = 10
    If ResponseCount = 0 Then
    grd1.TextMatrix(WhichRow, WhichCol) = "0"
    Else
        'If ResponseCount = 1 Then
        'MsgBox "SIMON"
        'Else
            grd1.TextMatrix(WhichRow, WhichCol) = Format(ResponseAverage / ResponseCount, "0")
        'End If
    End If
    
rsRecordset.MoveNext
Loop

grd1.Rows = grd1.Rows + 1
WhichRow = grd1.Rows - 1
DoEvents

'COLOUR THE TEXT
grd1.Row = WhichRow
grd1.Col = 2
grd1.CellForeColor = vbRed
grd1.CellFontBold = True
grd1.Col = 3
grd1.CellForeColor = &H80FF&
grd1.CellFontBold = True
grd1.Col = 4
grd1.CellForeColor = vbBlack
grd1.CellFontBold = True
grd1.Col = 5
grd1.CellForeColor = vbBlue
grd1.CellFontBold = True
grd1.Col = 6
grd1.CellForeColor = vbBlue
grd1.CellFontBold = True
DoEvents

WhichCol = 1
grd1.TextMatrix(WhichRow, WhichCol) = "Totals"
Call MakeBold(True, WhichRow, WhichCol)

WhichCol = 2
grd1.TextMatrix(WhichRow, WhichCol) = RedTotal
'Call MakeBold(True, WhichRow, WhichCol)

WhichCol = 3
grd1.TextMatrix(WhichRow, WhichCol) = OrangeTotal
'Call MakeBold(True, WhichRow, WhichCol)

WhichCol = 4
grd1.TextMatrix(WhichRow, WhichCol) = BlackTotal
'Call MakeBold(True, WhichRow, WhichCol)

WhichCol = 5
grd1.TextMatrix(WhichRow, WhichCol) = FullTotal
'Call MakeBold(True, WhichRow, WhichCol)

WhichCol = 6
grd1.TextMatrix(WhichRow, WhichCol) = PartTotal
'Call MakeBold(True, WhichRow, WhichCol)

If WhichController = "H" Then
WhichController = "B"
grd1.Rows = grd1.Rows + 4
StartRow = grd1.Rows - 2
'grd1.Rows = grd1.Rows + 23
DoEvents
GoTo NextLayer
End If

grd1.Redraw = True
DoEvents

End Sub

Public Sub OldStats()

Dim rsBranch As ADODB.Recordset
Dim rsOpen As ADODB.Recordset
Dim rsLastClosed As ADODB.Recordset
Dim rsOldestOpen As ADODB.Recordset
Dim rsAverageResp As ADODB.Recordset
Dim rsAverageClose As ADODB.Recordset
Dim rsFirstLine As ADODB.Recordset
Dim rsLastLine As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long
Dim ResponseCount As Long
Dim ResponseAverage As Long
Dim ResponseStore As String

Call SetGridForStats

'GET ACTIVE BRANCHES
Set rsBranch = New ADODB.Recordset
Set rsBranch.ActiveConnection = TMBInvConnection
qsql = "SELECT branchcd, branchname FROM BranchNEW"
qsql = qsql & " WHERE Active <> 0"
qsql = qsql & " AND branchcd <> 61"
qsql = qsql & " ORDER BY branchname ASC"
rsBranch.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
DoEvents

'LOOP THROUGH ACTIVE BRANCHES
Do While Not rsBranch.EOF
    grd1.Rows = grd1.Rows + 1
    WhichRow = grd1.Rows - 1
    WhichCol = 0
    grd1.TextMatrix(WhichRow, WhichCol) = Trim(rsBranch!branchcd)
    WhichCol = 1
    grd1.TextMatrix(WhichRow, WhichCol) = Trim(rsBranch!branchname)
    
    'OPEN QUERIES
    Set rsOpen = New ADODB.Recordset
    Set rsOpen.ActiveConnection = TMBInvConnection
    qsql = "SELECT DISTINCT COUNT(QueryNo) AS QueryCount, QueryControl FROM invoice_query_head"
    qsql = qsql & " WHERE Branch = '" & Trim(rsBranch!branchcd) & "'"
    qsql = qsql & " AND Inactive = 0"
    qsql = qsql & " GROUP BY QueryControl"
    qsql = qsql & " ORDER BY QueryControl ASC"
    rsOpen.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    Do While Not rsOpen.EOF
        Select Case UCase(Trim(rsOpen!QueryControl))
            Case "B"
                WhichCol = 2
                grd1.TextMatrix(WhichRow, WhichCol) = rsOpen!QueryCount
            Case "H"
                WhichCol = 3
                grd1.TextMatrix(WhichRow, WhichCol) = rsOpen!QueryCount
        End Select
    rsOpen.MoveNext
    Loop
    DoEvents
    
    WhichCol = 2
    If grd1.TextMatrix(WhichRow, WhichCol) = "" Then grd1.TextMatrix(WhichRow, WhichCol) = "0"
    WhichCol = 3
    If grd1.TextMatrix(WhichRow, WhichCol) = "" Then grd1.TextMatrix(WhichRow, WhichCol) = "0"
    DoEvents
    
    'LAST CLOSED QUERY
    Set rsLastClosed = New ADODB.Recordset
    Set rsLastClosed.ActiveConnection = TMBInvConnection
    qsql = "SELECT invoice_query_head.QueryNo, invoice_query_line.ModifiedDate FROM invoice_query_head"
    qsql = qsql & " INNER JOIN invoice_query_line ON invoice_query_head.Branch = invoice_query_line.Branch AND invoice_query_head.QueryNo = invoice_query_line.QueryNo"
    qsql = qsql & " WHERE invoice_query_head.Branch = '" & Trim(rsBranch!branchcd) & "'"
    qsql = qsql & " AND invoice_query_head.Inactive <> 0"
    qsql = qsql & " ORDER BY invoice_query_line.ModifiedDate DESC"
    rsLastClosed.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    WhichCol = 4
    If rsLastClosed.EOF And rsLastClosed.BOF Then
    grd1.TextMatrix(WhichRow, WhichCol) = ""
    Else
        grd1.TextMatrix(WhichRow, WhichCol) = Format(rsLastClosed!ModifiedDate, "DD/MM/YYYY")
    End If
    DoEvents
    
    'OLDEST OPEN QUERY
    Set rsOldestOpen = New ADODB.Recordset
    Set rsOldestOpen.ActiveConnection = TMBInvConnection
    qsql = "SELECT invoice_query_head.QueryNo, invoice_query_line.CreatedDate FROM invoice_query_head"
    qsql = qsql & " INNER JOIN invoice_query_line ON invoice_query_head.Branch = invoice_query_line.Branch AND invoice_query_head.QueryNo = invoice_query_line.QueryNo"
    qsql = qsql & " WHERE invoice_query_head.Branch = '" & Trim(rsBranch!branchcd) & "'"
    qsql = qsql & " AND invoice_query_head.Inactive = 0"
    qsql = qsql & " ORDER BY invoice_query_line.ModifiedDate ASC"
    rsOldestOpen.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    WhichCol = 5
    If rsOldestOpen.EOF And rsOldestOpen.BOF Then
    grd1.TextMatrix(WhichRow, WhichCol) = ""
    Else
        grd1.TextMatrix(WhichRow, WhichCol) = Format(rsOldestOpen!CreatedDate, "DD/MM/YYYY")
    End If
    DoEvents
    
    'AVERAGE RESPONSE TIME
    Set rsAverageResp = New ADODB.Recordset
    Set rsAverageResp.ActiveConnection = TMBInvConnection
    qsql = "SELECT invoice_query_line.QueryNo, invoice_query_line.CreatedDate FROM invoice_query_line"
    qsql = qsql & " WHERE invoice_query_line.Branch = '" & Trim(rsBranch!branchcd) & "'"
    qsql = qsql & " AND invoice_query_line.CreatedDate >= '" & Format(DateAdd("d", -30, Now), "MM/DD/YYYY") & "'"
    qsql = qsql & " ORDER BY invoice_query_line.CreatedDate ASC"
    rsAverageResp.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    ResponseCount = 0
    ResponseAverage = 0
    ResponseStore = ""
    DoEvents
    
    'debug.print rsAverageResp.RecordCount
    
    Do While Not rsAverageResp.EOF
        ResponseCount = ResponseCount + 1
        If ResponseStore = "" Then
        ResponseStore = rsAverageResp!CreatedDate
        Else
            'debug.print DateDiff("h", ResponseStore, rsAverageResp!CreatedDate)
            ResponseAverage = ResponseAverage + DateDiff("h", ResponseStore, rsAverageResp!CreatedDate)
            ResponseStore = rsAverageResp!CreatedDate
        End If
    rsAverageResp.MoveNext
    Loop
    
    WhichCol = 6
    If ResponseCount = 0 Then
    grd1.TextMatrix(WhichRow, WhichCol) = "0"
    Else
        If ResponseCount = 1 Then
        MsgBox "SIMON"
        Else
            grd1.TextMatrix(WhichRow, WhichCol) = Format(ResponseAverage / ResponseCount, "0")
        End If
    End If
    
    'AVERAGE CLOSE TIME
    Set rsAverageClose = New ADODB.Recordset
    Set rsAverageClose.ActiveConnection = TMBInvConnection
    qsql = "SELECT DISTINCT invoice_query_line.QueryNo FROM invoice_query_line"
    qsql = qsql & " INNER JOIN invoice_query_head ON invoice_query_line.Branch = invoice_query_head.Branch AND invoice_query_line.QueryNo = invoice_query_head.QueryNo"
    qsql = qsql & " WHERE invoice_query_line.Branch = '" & Trim(rsBranch!branchcd) & "'"
    qsql = qsql & " AND invoice_query_head.Inactive <> 0"
    qsql = qsql & " AND invoice_query_line.CreatedDate >= '" & Format(DateAdd("d", -30, Now), "MM/DD/YYYY") & "'"
    qsql = qsql & " ORDER BY invoice_query_line.QueryNo ASC"
    rsAverageClose.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    ResponseCount = 0
    ResponseAverage = 0
    ResponseStore = ""
    DoEvents
    
    Do While Not rsAverageClose.EOF
    
        ResponseCount = ResponseCount + 1
        
        Set rsFirstLine = New ADODB.Recordset
        Set rsFirstLine.ActiveConnection = TMBInvConnection
        qsql = "SELECT TOP 1 CreatedDate FROM invoice_query_line"
        qsql = qsql & " WHERE Branch = '" & Trim(rsBranch!branchcd) & "'"
        qsql = qsql & " AND QueryNo = '" & Trim(rsAverageClose!QueryNo) & "'"
        qsql = qsql & " ORDER BY invoice_query_line.CreatedDate ASC"
        rsFirstLine.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
        DoEvents
        
        Set rsLastLine = New ADODB.Recordset
        Set rsLastLine.ActiveConnection = TMBInvConnection
        qsql = "SELECT Top 1 CreatedDate FROM invoice_query_line"
        qsql = qsql & " WHERE Branch = '" & Trim(rsBranch!branchcd) & "'"
        qsql = qsql & " AND QueryNo = '" & Trim(rsAverageClose!QueryNo) & "'"
        qsql = qsql & " ORDER BY invoice_query_line.CreatedDate DESC"
        rsLastLine.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
        DoEvents
    
        'debug.print DateDiff("d", rsFirstLine!CreatedDate, rsLastLine!CreatedDate)
        ResponseAverage = ResponseAverage + DateDiff("d", rsFirstLine!CreatedDate, rsLastLine!CreatedDate)
    
        'debug.print Trim(rsAverageClose!QueryNo)
    
    rsAverageClose.MoveNext
    Loop
    
    WhichCol = 7
    If ResponseCount = 0 Then
    grd1.TextMatrix(WhichRow, WhichCol) = "0"
    Else
        'If ResponseCount = 1 Then
        'MsgBox "SIMON"
        'Else
            grd1.TextMatrix(WhichRow, WhichCol) = Format(ResponseAverage / ResponseCount, "0")
        'End If
    End If
    
rsBranch.MoveNext
Loop

End Sub

Private Sub mnuCount_Click(Index As Integer)



End Sub

Private Sub mnuCounts_Click(Index As Integer)

'Screen.MousePointer = 11
'WhichReport = ""
'DoEvents
'
'Set CrysRep = CrysApp.OpenReport("\\192.168.10.3\TMProgs\Reports\TMB\InvCrCount.rpt")
'
'CrysRep.DiscardSavedData
'
'Select Case Index
'    Case 0 'Branch
'        CrysRep.ParameterFields.GetItemByName("TYPE").AddCurrentValue "Invoice / Credit Count"
'    Case 1 'Customer Service
'        CrysRep.ParameterFields.GetItemByName("TYPE").AddCurrentValue "Invoice / Credit Line Count"
'    Case 2 'Salesperson
'        CrysRep.ParameterFields.GetItemByName("TYPE").AddCurrentValue "Invoice / Credit BP Turnover"
'End Select
'
'frmCrystalReports.CRViewer.DisplayGroupTree = False
'frmCrystalReports.CRViewer.EnableGroupTree = False
'frmCrystalReports.CRViewer.ReportSource = CrysRep
'frmCrystalReports.CRViewer.ViewReport
'DoEvents
'
'frmCrystalReports.Show
'
'Screen.MousePointer = 1
'WhichReport = ""
'DoEvents

End Sub

Private Sub mnuNotGoneThrough_Click()

Dim rsQueryHead As ADODB.Recordset
Dim rsQueryLine As ADODB.Recordset
Dim WhichRow As Long
Dim WhichCol As Long
Dim TotalBranch As Currency
Dim TotalGrand As Currency

Screen.MousePointer = 11
frmQueryEnq.Enabled = False
DoEvents

WhichReport = ""
WhichExport = "NOTGONETRHOUGH"
DoEvents

With grd1

    'SET UP GRID
    .Clear
    .Rows = 3
    .FixedRows = 2
    .Rows = 2
    .Cols = 11
    DoEvents
    
    'WORD WRAP
    .WordWrap = True
    DoEvents
    
    'GRID HEADERS
    WhichRow = 0
    .RowHeight(WhichRow) = 0
    WhichRow = 1
    .RowHeight(WhichRow) = 240 * 2
    WhichCol = 0
    .TextMatrix(WhichRow, WhichCol) = ""
    WhichCol = 1
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Office /" & Chr(10) & "Query"
    WhichCol = 2
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Order"
    WhichCol = 3
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Who"
    WhichCol = 4
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "S'person"
    WhichCol = 5
    .ColWidth(WhichCol) = 1000
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Admin" & Chr(10) & "Twin"
    WhichCol = 6
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Supplier"
    WhichCol = 7
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Customer"
    WhichCol = 8
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Supplier" & Chr(10) & "Invoice"
    WhichCol = 9
    .ColWidth(WhichCol) = 1500
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Value"
    WhichCol = 10
    .ColWidth(WhichCol) = 4820
    .ColAlignment(WhichCol) = 1
    .TextMatrix(WhichRow, WhichCol) = "Last Comment"
    DoEvents
    
    .Redraw = False
    DoEvents
    
    'GET QUERY DATA
    Set rsQueryHead = New ADODB.Recordset
    Set rsQueryHead.ActiveConnection = TMBInvConnection
    qsql = "SELECT invoice_query_head.*, BranchNEW.branchname FROM invoice_query_head"
    qsql = qsql & " INNER JOIN BranchNEW ON invoice_query_head.Branch = BranchNEW.branchcd"
    qsql = qsql & " WHERE Inactive = 0"
    qsql = qsql & " ORDER BY branchname, invoice_query_head.QueryNo ASC"
    rsQueryHead.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
    DoEvents
    
    TotalGrand = 0
    DoEvents
    
    Do While Not rsQueryHead.EOF
        'BRANCH NAME
        .Rows = .Rows + 1
        WhichRow = .Rows - 1
        WhichCol = 1
        If WhichRow = 2 Then
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!branchname))
        .Row = WhichRow
        .Col = WhichCol
        .CellFontBold = True
        .Rows = .Rows + 1
        WhichRow = .Rows - 1
        TotalBranch = 0
        Else
            'BRANCH TOTAL
            If Trim(llun(rsQueryHead!branchname)) <> .TextMatrix(WhichRow - 1, 0) Then
            WhichRow = .Rows - 1
            WhichCol = 9
            .TextMatrix(WhichRow, WhichCol) = Format(LlunNo(TotalBranch), "£#,##0.00")
            TotalGrand = TotalGrand + TotalBranch
            .Row = WhichRow
            .Col = WhichCol
            .CellFontBold = True
            'BRANCH NAME
            .Rows = .Rows + 3
            WhichRow = .Rows - 1
            WhichCol = 1
            .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!branchname))
            .Row = WhichRow
            .Col = WhichCol
            .CellFontBold = True
            .Rows = .Rows + 1
            WhichRow = .Rows - 1
            TotalBranch = 0
            End If
        End If
        DoEvents
        
        WhichCol = 0
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!branchname))
        WhichCol = 1
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!QueryNo))
        WhichCol = 2
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Orderno))
        WhichCol = 3
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!QueryControl))
        WhichCol = 4
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!salesperson))
        WhichCol = 5
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Administrator))
        WhichCol = 6
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!Supplier))
        WhichCol = 7
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!customer))
        WhichCol = 8
        .TextMatrix(WhichRow, WhichCol) = Trim(llun(rsQueryHead!SupInvInvoice))
        WhichCol = 9
        .TextMatrix(WhichRow, WhichCol) = Format(LlunNo(rsQueryHead!SupInvValue), "£#,###0.00")
            TotalBranch = TotalBranch + CCur(LlunNo(rsQueryHead!SupInvValue))
        
        Set rsQueryLine = New ADODB.Recordset
        Set rsQueryLine.ActiveConnection = TMBInvConnection
        qsql = "SELECT TOP 1 Comment FROM invoice_query_line"
        qsql = qsql & " WHERE QueryNo = '" & Trim(rsQueryHead!QueryNo) & "'"
        qsql = qsql & " ORDER BY ModifiedDate DESC"
        rsQueryLine.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
        DoEvents
        
        WhichCol = 10
        .TextMatrix(WhichRow, WhichCol) = Trim(LlunNo(rsQueryLine!Comment))
        DoEvents
        rsQueryHead.MoveNext
    Loop

'BRANCH TOTAL
.Rows = .Rows + 1
WhichRow = .Rows - 1
WhichCol = 9
.TextMatrix(WhichRow, WhichCol) = Format(LlunNo(TotalBranch), "£#,##0.00")
TotalGrand = TotalGrand + TotalBranch
.Row = WhichRow
.Col = WhichCol
.CellFontBold = True
DoEvents

'GRAND TOTAL
.Rows = .Rows + 3
WhichRow = .Rows - 1
WhichCol = 9
.TextMatrix(WhichRow, WhichCol) = Format(LlunNo(TotalGrand), "£#,##0.00")
TotalGrand = TotalGrand + TotalBranch
.Row = WhichRow
.Col = WhichCol
.CellFontBold = True
DoEvents

.Redraw = True
DoEvents

End With 'grd1

Screen.MousePointer = 1
frmQueryEnq.Enabled = True
DoEvents

End Sub

Private Sub mnuOutstandingQueryMonth_Click()

'Screen.MousePointer = 11
'WhichReport = ""
'DoEvents
'
'Set CrysRep = CrysApp.OpenReport("\\192.168.10.3\TMProgs\Reports\TMB\OutstandingQueriesMonth.rpt")
'
'CrysRep.DiscardSavedData
''CrysRep.ParameterFields.GetItemByName("Product").AddCurrentValue "AKV"
'
'frmCrystalReports.CRViewer.ReportSource = CrysRep
'frmCrystalReports.CRViewer.ViewReport
'DoEvents
'
'frmCrystalReports.Show
'
'Screen.MousePointer = 1
'WhichReport = ""
'DoEvents

End Sub

Private Sub mnuOutstandingQueryType_Click()

'Screen.MousePointer = 11
'WhichReport = ""
'DoEvents
'
'Set CrysRep = CrysApp.OpenReport("\\192.168.10.3\TMProgs\Reports\TMB\OutstandingQueriesType.rpt")
'
'CrysRep.DiscardSavedData
''CrysRep.ParameterFields.GetItemByName("Product").AddCurrentValue "AKV"
'
'frmCrystalReports.CRViewer.ReportSource = CrysRep
'frmCrystalReports.CRViewer.ViewReport
'DoEvents
'
'frmCrystalReports.Show
'
'Screen.MousePointer = 1
'WhichReport = ""
'DoEvents

End Sub

Private Sub mnuQueries_Click(Index As Integer)

'Screen.MousePointer = 11
'WhichReport = ""
'DoEvents
'
'Set CrysRep = CrysApp.OpenReport("\\192.168.10.3\TMProgs\Reports\TMB\Queries.rpt")
'
'CrysRep.DiscardSavedData
'
'Select Case Index
'    Case 0 'Branch
'        CrysRep.ParameterFields.GetItemByName("GROUP").AddCurrentValue "Branch"
'    Case 1 'Customer Service
'        CrysRep.ParameterFields.GetItemByName("GROUP").AddCurrentValue "Customer Service"
'    Case 2 'Salesperson
'        CrysRep.ParameterFields.GetItemByName("GROUP").AddCurrentValue "Salesperson"
'End Select
'
'frmCrystalReports.CRViewer.DisplayGroupTree = False
'frmCrystalReports.CRViewer.EnableGroupTree = False
'frmCrystalReports.CRViewer.ReportSource = CrysRep
'frmCrystalReports.CRViewer.ViewReport
'DoEvents
'
'frmCrystalReports.Show
'
'Screen.MousePointer = 1
'WhichReport = ""
'DoEvents

End Sub

Private Sub mnuResolutionTimes_Click(Index As Integer)

'Screen.MousePointer = 11
'WhichReport = ""
'DoEvents
'
'Set CrysRep = CrysApp.OpenReport("\\192.168.10.3\TMProgs\Reports\TMB\ResolutionTimes.rpt")
'
'CrysRep.DiscardSavedData
'
'Select Case Index
'    Case 0 'Branch
'        CrysRep.ParameterFields.GetItemByName("GROUP").AddCurrentValue "Branch"
'    Case 1 'Customer Service
'        CrysRep.ParameterFields.GetItemByName("GROUP").AddCurrentValue "Customer Service"
'    Case 2 'Salesperson
'        CrysRep.ParameterFields.GetItemByName("GROUP").AddCurrentValue "Salesperson"
'End Select
'
'frmCrystalReports.CRViewer.DisplayGroupTree = False
'frmCrystalReports.CRViewer.EnableGroupTree = False
'frmCrystalReports.CRViewer.ReportSource = CrysRep
'frmCrystalReports.CRViewer.ViewReport
'DoEvents
'
'frmCrystalReports.Show
'
'Screen.MousePointer = 1
'WhichReport = ""
'DoEvents

End Sub

Private Sub mnuStats_Click(Index As Integer)

Screen.MousePointer = 11
frmQueryEnq.Enabled = False
DoEvents

WhichReport = ""
DoEvents

Select Case Index
    Case 0 'Old report
        WhichStats = "OLD"
        Call OldStats
    Case 1 'Office
        WhichStats = "OFFICE"
        Call InvoiceQueryStats(WhichStats)
    Case 2 'Salesperson
        WhichStats = "SALES"
        Call InvoiceQueryStats(WhichStats)
    Case 3 'Administrator
        WhichStats = "ADMIN"
        Call InvoiceQueryStats(WhichStats)
    Case 4 'Invoicer
        WhichStats = "INV"
        Call InvoiceQueryStats(WhichStats)
    Case 5 'Supplier
        WhichStats = "SUPP"
        Call InvoiceQueryStats(WhichStats)
End Select
DoEvents

Screen.MousePointer = 1
frmQueryEnq.Enabled = True
DoEvents

End Sub

Private Sub mnuWeeklyIncome_Click()

'Screen.MousePointer = 11
'WhichReport = ""
'DoEvents
'
'Set CrysRep = CrysApp.OpenReport("\\192.168.10.3\TMProgs\Reports\TMB\WeeklySplit.rpt")
'
'CrysRep.DiscardSavedData
'
'frmCrystalReports.CRViewer.DisplayGroupTree = False
'frmCrystalReports.CRViewer.EnableGroupTree = False
'frmCrystalReports.CRViewer.ReportSource = CrysRep
'frmCrystalReports.CRViewer.ViewReport
'DoEvents
'
'frmCrystalReports.Show
'
'Screen.MousePointer = 1
'WhichReport = ""
'DoEvents

End Sub
