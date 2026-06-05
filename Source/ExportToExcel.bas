Attribute VB_Name = "ExportToExcel"
Option Explicit

Public MyXLApp As Object
Public MyXLBook As Object
Public MyXLSheet As Excel.Worksheet

Public Sub ExportGridToExcel(ByRef Header1 As String, ByRef Header2 As String, ByRef Header3 As String, ByRef WorkGrid As MSFlexGrid, ByRef TempName As String)
On Error GoTo CheckError

Dim MyXLApp As Object
Dim MyXLBook As Object
Dim ExcelWasNotRunning As Boolean
Dim GridRow As Integer
Dim GridCol As Integer
Dim SheetRow As Integer
Dim SheetCol As Integer
Dim SheetCounter As Integer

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

MyXLApp.ActiveSheet.PageSetup.Orientation = xlLandscape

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

For GridRow = 0 To WorkGrid.Rows - 1
    WorkGrid.Row = GridRow
    If WorkGrid.RowHeight(GridRow) <> 0 Then
    'If WorkGrid.RowHeight(WorkGrid.Row) <> 0 Then
    SheetRow = SheetRow + 1
    SheetCol = 0
        For GridCol = 0 To WorkGrid.Cols - 1
            WorkGrid.Col = GridCol
            If WorkGrid.ColWidth(WorkGrid.Col) <> 0 Then
            SheetCol = SheetCol + 1
            If GridRow = 0 Then
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Name = "Arial"
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = False
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Underline = False
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Size = 10
                Select Case WorkGrid.ColAlignment(WorkGrid.Col)
                    Case 0, 1 'Left
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 1 'Left
                    Case 3 'Centre
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 3 'Centre
                    Case 6, 7 'Right
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 4 'Right
                    Case Else
                End Select
            'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
            
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            End If
            
            
                If WhichExport = "INVOICEQUERYENQ" Then
                    If WorkGrid.TextMatrix(GridRow, 1) <> "" Then
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = WorkGrid
                    Else
                        If WorkGrid.TextMatrix(GridRow, 1) = "" And GridCol = 3 Then
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = WorkGrid
                        
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).WrapText = False
                        End If
                    End If
                    
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Color = WorkGrid.CellForeColor
                    
                Else
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = WorkGrid
                End If
            
            
            End If
        Next GridCol
    End If
Next GridRow

'Call ShowHideExcel(True)

Set MyXLApp = Nothing

Screen.MousePointer = 1
DoEvents

MsgBox "FINISHED!" & Chr(10) & Chr(10) & "Finished exporting grid data to Excel.", vbInformation, "Please note...."

Exit Sub

CheckError:

If ERR = 91 Then
ERR.Clear
On Error GoTo CheckError
Resume Next
Else
    If ERR = 429 Then
    ExcelWasNotRunning = True
    Resume Next
    Else
        If ERR = 462 Then
        ERR.Clear
        On Error GoTo CheckError
        Resume Next
        Else
            If ERR = 1004 Then
            ERR.Clear
            On Error GoTo CheckError
            Resume Next
            Else
                If ERR = 9 Then
                ERR.Clear
                Resume Next
                Else
                    MsgBox ERR & " - " & ERR.Description
                    ERR.Clear
                    On Error GoTo CheckError
                    Resume Next
                End If
            End If
        End If
    End If
End If

End Sub

Public Sub ExportSalespersonSplitsToExcel(ByRef Header1 As String, ByRef Header2 As String, ByRef Header3 As String, ByRef WorkGrid As MSFlexGrid, ByRef TempName As String)
On Error GoTo CheckError

'Dim MyXLApp As Object
'Dim MyXLBook As Object
Dim ExcelWasNotRunning As Boolean
Dim GridRow As Integer
Dim GridCol As Integer
Dim SheetRow As Integer
Dim SheetCol As Integer
Dim SheetCounter As Integer
Dim TempString As String

Dim StoreCaption As String
Dim RowCount As Long
Dim WorkbookLoop As Object

Screen.MousePointer = 11
DoEvents

StoreCaption = frmSalespersonSplits.Caption

RowCount = 0
frmSalespersonSplits.Caption = StoreCaption & "(Exporting 0%)"
DoEvents

Set MyXLApp = CreateObject("Excel.Application")
Set MyXLBook = MyXLApp.Workbooks.Add
'Set MyXLBook = Nothing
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

MyXLApp.ActiveSheet.PageSetup.Orientation = xlLandscape

StartSupplierGraphHere:

MyXLApp.ActiveSheet.Range("A1").Select
DoEvents

SheetRow = 0
SheetCol = 0
DoEvents

If Len(Trim(Header1)) <> 0 Then
MyXLApp.ActiveSheet.Cells(1, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(1, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(1, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(1, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(1, 1).value = Trim(Replace(Header1, "&&", "&"))
SheetRow = 2
End If

If Len(Trim(Header2)) <> 0 Then
MyXLApp.ActiveSheet.Cells(2, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(2, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(2, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(2, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(2, 1).value = Trim(Replace(Header2, "&&", "&"))
SheetRow = 3
End If

If Len(Trim(Header3)) <> 0 Then
MyXLApp.ActiveSheet.Cells(3, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(3, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(3, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(3, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(3, 1).value = Trim(Replace(Header3, "&&", "&"))
SheetRow = 4
End If

NoNeedForHeaders:

For GridRow = 0 To WorkGrid.Rows - 1

    RowCount = RowCount + 1
    frmSalespersonSplits.Caption = StoreCaption & " (Exporting " & Format((100 / (WorkGrid.Rows - 1)) * RowCount, "0.00") & "%)"

    WorkGrid.Row = GridRow
    
    If WorkGrid.RowHeight(GridRow) = 0 Then GoTo SkipRow
    
    SheetRow = SheetRow + 1

    SheetCol = 0

    For GridCol = 0 To WorkGrid.Cols - 1
        WorkGrid.Col = GridCol
        
        If WorkGrid.ColWidth(WorkGrid.Col) = 0 Then GoTo NextColumnPlease
        SheetCol = SheetCol + 1
        
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Name = "Arial"
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = False
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Underline = False
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Size = 10
        DoEvents
        
        Debug.Print WorkGrid.CellBackColor
        
        If WorkGrid.CellBackColor = -2147483633 Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Interior.Color = RGB(217, 217, 219) 'Light Grey
        End If
        
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Color = WorkGrid.CellForeColor
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = WorkGrid.CellFontBold
        DoEvents
        
        If (Left(WorkGrid, 1) = "£" Or Left(WorkGrid, 2) = "-£") And Left(Right(WorkGrid, 3), 1) = "." Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0.00"
        Else
            If (Left(WorkGrid, 1) = "£" Or Left(WorkGrid, 2) = "-£") Then
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0"
            Else
                If IsNumeric(WorkGrid) And Left(Right(WorkGrid, 3), 1) = "." Then
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "#,###0.00"
                Else
                    If IsNumeric(WorkGrid) Then
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "#,###0"
                    Else
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "@"
                    End If
                End If
            End If
        End If
        
        Select Case WorkGrid.ColAlignment(WorkGrid.Col)
            Case 0, 1, 2 'Left
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 2 'Left
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case 3, 4, 5 'Centre
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 3 'Centre
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case 6, 7, 8 'Right
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 4 'Right
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case Else
        End Select
        
QuickExport:

        TempString = Trim(WorkGrid)
        DoEvents

        If TempString = "Put Back %" Or TempString = "On Schedule %" Then
        TempString = Trim(Replace(TempString, "%", ""))
        DoEvents
        End If

        If InStr(1, WorkGrid, "[") <> 0 Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = TempString
        Else
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = Replace(TempString, "£", "")
        End If
        DoEvents
        
NextColumnPlease:

    Next GridCol
    
SkipRow:
    
Next GridRow

If Command = "AUTO_WKYANTINC" Then
'SAVE EXCEL
MyXLBook.Application.DisplayAlerts = False
'MyXLBook.SaveAs "\\tmavdfslgx.file.core.windows.net\tmfileshares\Monthly_Reports\Brick\Temp\WeeklyAnticipatedIncome\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx"
MyXLBook.SaveAs Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx"
DoEvents
MyXLApp.Quit
DoEvents
Else
    'MAKE EXCEL VISIBLE
    MyXLApp.Visible = True
    DoEvents
End If

Set MyXLApp = Nothing

Screen.MousePointer = 1
DoEvents

ComeHereIfDoingGraph:

frmSalespersonSplits.Caption = StoreCaption
DoEvents

'MsgBox "FINISHED!" & Chr(10) & Chr(10) & "Finished exporting grid data to Excel.", vbInformation, "Please note...."

Exit Sub

CheckError:

If ERR = 91 Then
ERR.Clear
On Error GoTo CheckError
Resume Next
Else
    If ERR = 429 Then
    ExcelWasNotRunning = True
    Resume Next
    Else
        If ERR = 462 Then
        ERR.Clear
        On Error GoTo CheckError
        Resume Next
        Else
            If ERR = 1004 Then
            ERR.Clear
            On Error GoTo CheckError
            Resume Next
            Else
                If ERR = 9 Then
                ERR.Clear
                Resume Next
                Else
                    MsgBox ERR & " - " & ERR.Description
                    ERR.Clear
                    On Error GoTo CheckError
                    Resume Next
                End If
            End If
        End If
    End If
End If

End Sub

Public Sub ExportDSRGridToExcel(ByRef Header1 As String, ByRef Header2 As String, ByRef Header3 As String, ByRef Header4 As String, ByRef WorkGrid As MSFlexGrid, ByRef TempName As String)
On Error GoTo CheckError

'Dim MyXLApp As Object
'Dim MyXLBook As Object
Dim ExcelWasNotRunning As Boolean
Dim GridRow As Integer
Dim GridCol As Integer
Dim SheetRow As Integer
Dim SheetCol As Integer
Dim SheetCounter As Integer
Dim TempString As String

Dim StoreCaption As String
Dim RowCount As Long
Dim WorkbookLoop As Object

Screen.MousePointer = 11
DoEvents

StoreCaption = DailySR.Caption

RowCount = 0
DailySR.Caption = StoreCaption & "(Exporting 0%)"
DoEvents

Set MyXLApp = CreateObject("Excel.Application")
Set MyXLBook = MyXLApp.Workbooks.Add
'Set MyXLBook = Nothing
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

MyXLApp.ActiveSheet.PageSetup.Orientation = xlLandscape

StartSupplierGraphHere:

MyXLApp.ActiveSheet.Range("A1").Select
DoEvents

SheetRow = 0
SheetCol = 0
DoEvents

If Len(Trim(Header1)) <> 0 Then
MyXLApp.ActiveSheet.Cells(1, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(1, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(1, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(1, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(1, 1).value = Trim(Replace(Header1, "&&", "&"))
SheetRow = 2
End If

If Len(Trim(Header2)) <> 0 Then
MyXLApp.ActiveSheet.Cells(2, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(2, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(2, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(2, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(2, 1).value = Trim(Replace(Header2, "&&", "&"))
SheetRow = 3
End If

If Len(Trim(Header3)) <> 0 Then
MyXLApp.ActiveSheet.Cells(3, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(3, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(3, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(3, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(3, 1).value = Trim(Replace(Header3, "&&", "&"))
SheetRow = 4
End If

If Len(Trim(Header4)) <> 0 Then
MyXLApp.ActiveSheet.Cells(4, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(4, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(4, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(4, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(4, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(4, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(4, 1).value = Trim(Header4)
SheetRow = 5
End If

NoNeedForHeaders:

For GridRow = 0 To WorkGrid.Rows - 1

    RowCount = RowCount + 1
    DailySR.Caption = StoreCaption & " (Exporting " & Format((100 / (WorkGrid.Rows - 1)) * RowCount, "0.00") & "%)"

    WorkGrid.Row = GridRow
    
    If WorkGrid.RowHeight(GridRow) = 0 Then GoTo SkipRow
    
    SheetRow = SheetRow + 1

    SheetCol = 0

    For GridCol = 0 To WorkGrid.Cols - 1
        WorkGrid.Col = GridCol
        
        If WorkGrid.ColWidth(WorkGrid.Col) = 0 Then GoTo NextColumnPlease
        SheetCol = SheetCol + 1
        
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Name = "Arial"
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = False
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Underline = False
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Size = 10
        DoEvents
        
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Color = WorkGrid.CellForeColor
        
        If Left(WorkGrid, 1) = "£" And Left(Right(WorkGrid, 3), 1) = "." Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0.00"
        Else
            If Left(WorkGrid, 1) = "£" Then
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0"
            Else
                If IsNumeric(WorkGrid) And Left(Right(WorkGrid, 3), 1) = "." Then
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "#,###0.00"
                Else
                    If IsNumeric(WorkGrid) Then
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "#,###0"
                    Else
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "@"
                    End If
                End If
            End If
        End If
        
        Select Case WorkGrid.ColAlignment(WorkGrid.Col)
            Case 0, 1, 2 'Left
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 2 'Left
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case 3, 4, 5 'Centre
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 3 'Centre
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case 6, 7, 8 'Right
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 4 'Right
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case Else
        End Select
        
QuickExport:

        TempString = Trim(WorkGrid)
        DoEvents

        If TempString = "Put Back %" Or TempString = "On Schedule %" Then
        TempString = Trim(Replace(TempString, "%", ""))
        DoEvents
        End If

        If InStr(1, WorkGrid, "[") <> 0 Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = TempString
        Else
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = Replace(TempString, "£", "")
        End If
        DoEvents
        
NextColumnPlease:

    Next GridCol
    
SkipRow:
    
Next GridRow

'MAKE EXCEL VISIBLE
MyXLApp.Visible = True
DoEvents
Set MyXLApp = Nothing

Screen.MousePointer = 1
DoEvents

ComeHereIfDoingGraph:

DailySR.Caption = StoreCaption
DoEvents

'MsgBox "FINISHED!" & Chr(10) & Chr(10) & "Finished exporting grid data to Excel.", vbInformation, "Please note...."

Exit Sub

CheckError:

If ERR = 91 Then
ERR.Clear
On Error GoTo CheckError
Resume Next
Else
    If ERR = 429 Then
    ExcelWasNotRunning = True
    Resume Next
    Else
        If ERR = 462 Then
        ERR.Clear
        On Error GoTo CheckError
        Resume Next
        Else
            If ERR = 1004 Then
            ERR.Clear
            On Error GoTo CheckError
            Resume Next
            Else
                If ERR = 9 Then
                ERR.Clear
                Resume Next
                Else
                    MsgBox ERR & " - " & ERR.Description
                    ERR.Clear
                    On Error GoTo CheckError
                    Resume Next
                End If
            End If
        End If
    End If
End If

End Sub

Public Sub ExportWAGridToExcel(ByRef Header1 As String, ByRef Header2 As String, ByRef Header3 As String, ByRef Header4 As String, ByRef WorkGrid As MSFlexGrid, ByRef TempName As String)
On Error GoTo CheckError

'Dim MyXLApp As Object
'Dim MyXLBook As Object
Dim ExcelWasNotRunning As Boolean
Dim GridRow As Integer
Dim GridCol As Integer
Dim SheetRow As Integer
Dim SheetCol As Integer
Dim SheetCounter As Integer
Dim TempString As String

Dim StoreCaption As String
Dim RowCount As Long
Dim WorkbookLoop As Object

Screen.MousePointer = 11
DoEvents

StoreCaption = DailySR.Caption

RowCount = 0
DailySR.Caption = StoreCaption & "(Exporting 0%)"
DoEvents

Set MyXLApp = CreateObject("Excel.Application")
Set MyXLBook = MyXLApp.Workbooks.Add
'Set MyXLBook = Nothing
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

MyXLApp.ActiveSheet.PageSetup.Orientation = xlLandscape

StartSupplierGraphHere:

MyXLApp.ActiveSheet.Range("A1").Select
DoEvents

SheetRow = 0
SheetCol = 0
DoEvents

If Len(Trim(Header1)) <> 0 Then
MyXLApp.ActiveSheet.Cells(1, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(1, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(1, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(1, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(1, 1).value = Trim(Replace(Header1, "&&", "&"))
SheetRow = 2
End If

If Len(Trim(Header2)) <> 0 Then
MyXLApp.ActiveSheet.Cells(2, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(2, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(2, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(2, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(2, 1).value = Trim(Replace(Header2, "&&", "&"))
SheetRow = 3
End If

If Len(Trim(Header3)) <> 0 Then
MyXLApp.ActiveSheet.Cells(3, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(3, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(3, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(3, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(3, 1).value = Trim(Replace(Header3, "&&", "&"))
SheetRow = 4
End If

If Len(Trim(Header4)) <> 0 Then
MyXLApp.ActiveSheet.Cells(4, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(4, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(4, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(4, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(4, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(4, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(4, 1).value = Trim(Header4)
SheetRow = 5
End If

NoNeedForHeaders:

For GridRow = 0 To WorkGrid.Rows - 1

    RowCount = RowCount + 1
    DailySR.Caption = StoreCaption & " (Exporting " & Format((100 / (WorkGrid.Rows - 1)) * RowCount, "0.00") & "%)"

    WorkGrid.Row = GridRow
    
    If WorkGrid.RowHeight(GridRow) = 0 Then GoTo SkipRow
    
    SheetRow = SheetRow + 1

    SheetCol = 0

    For GridCol = 0 To WorkGrid.Cols - 1
        WorkGrid.Col = GridCol
        
        If WorkGrid.ColWidth(WorkGrid.Col) = 0 Then GoTo NextColumnPlease
        SheetCol = SheetCol + 1
        
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Name = "Arial"
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = False
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Underline = False
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Size = 10
        DoEvents
        
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Color = WorkGrid.CellForeColor
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = WorkGrid.CellFontBold
        DoEvents
        
        If Left(WorkGrid, 1) = "£" And Left(Right(WorkGrid, 3), 1) = "." Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0.00"
        Else
            If Left(WorkGrid, 1) = "£" Then
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0"
            Else
                If IsNumeric(WorkGrid) And Left(Right(WorkGrid, 3), 1) = "." Then
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "#,###0.00"
                Else
                    If IsNumeric(WorkGrid) Then
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "#,###0"
                    Else
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "@"
                    End If
                End If
            End If
        End If
        
        Select Case WorkGrid.ColAlignment(WorkGrid.Col)
            Case 0, 1, 2 'Left
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 2 'Left
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case 3, 4, 5 'Centre
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 3 'Centre
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case 6, 7, 8 'Right
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 4 'Right
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case Else
        End Select
        
QuickExport:

        TempString = Trim(WorkGrid)
        DoEvents

        If TempString = "Put Back %" Or TempString = "On Schedule %" Then
        TempString = Trim(Replace(TempString, "%", ""))
        DoEvents
        End If

        If InStr(1, WorkGrid, "[") <> 0 Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = TempString
        Else
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = Replace(TempString, "£", "")
        End If
        DoEvents
        
NextColumnPlease:

    Next GridCol
    
SkipRow:
    
Next GridRow

If Command = "AUTO_WKYANTINC" Then
'SAVE EXCEL
MyXLBook.Application.DisplayAlerts = False
'MyXLBook.SaveAs "\\tmavdfslgx.file.core.windows.net\tmfileshares\Monthly_Reports\Brick\Temp\WeeklyAnticipatedIncome\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx"
MyXLBook.SaveAs Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx"
DoEvents
MyXLApp.Quit
DoEvents
Else
    'MAKE EXCEL VISIBLE
    MyXLApp.Visible = True
    DoEvents
End If

Set MyXLApp = Nothing

Screen.MousePointer = 1
DoEvents

ComeHereIfDoingGraph:

DailySR.Caption = StoreCaption
DoEvents

'MsgBox "FINISHED!" & Chr(10) & Chr(10) & "Finished exporting grid data to Excel.", vbInformation, "Please note...."

Exit Sub

CheckError:

If ERR = 91 Then
ERR.Clear
On Error GoTo CheckError
Resume Next
Else
    If ERR = 429 Then
    ExcelWasNotRunning = True
    Resume Next
    Else
        If ERR = 462 Then
        ERR.Clear
        On Error GoTo CheckError
        Resume Next
        Else
            If ERR = 1004 Then
            ERR.Clear
            On Error GoTo CheckError
            Resume Next
            Else
                If ERR = 9 Then
                ERR.Clear
                Resume Next
                Else
                    MsgBox ERR & " - " & ERR.Description
                    ERR.Clear
                    On Error GoTo CheckError
                    Resume Next
                End If
            End If
        End If
    End If
End If

End Sub

Public Sub ExportManRetToExcel(ByRef Header1 As String, ByRef Header2 As String, ByRef Header3 As String, ByRef WorkGrid As MSFlexGrid, ByRef TempName As String)
On Error GoTo CheckError

'Dim MyXLApp As Object
'Dim MyXLBook As Object
Dim ExcelWasNotRunning As Boolean
Dim GridRow As Integer
Dim GridCol As Integer
Dim SheetRow As Integer
Dim SheetCol As Integer
Dim SheetCounter As Integer
Dim TempString As String

Dim StoreCaption As String
Dim RowCount As Long
Dim WorkbookLoop As Object

Screen.MousePointer = 11
DoEvents

StoreCaption = frmManagersReturn.Caption

RowCount = 0
frmManagersReturn.Caption = StoreCaption & "(Exporting 0%)"
DoEvents

Set MyXLApp = CreateObject("Excel.Application")
Set MyXLBook = MyXLApp.Workbooks.Add
'Set MyXLBook = Nothing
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

MyXLApp.ActiveSheet.PageSetup.Orientation = xlLandscape

StartSupplierGraphHere:

MyXLApp.ActiveSheet.Range("A1").Select
DoEvents

SheetRow = 0
SheetCol = 0
DoEvents

If Len(Trim(Header1)) <> 0 Then
MyXLApp.ActiveSheet.Cells(1, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(1, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(1, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(1, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(1, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(1, 1).value = Trim(Replace(Header1, "&&", "&"))
SheetRow = 2
End If

If Len(Trim(Header2)) <> 0 Then
MyXLApp.ActiveSheet.Cells(2, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(2, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(2, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(2, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(2, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(2, 1).value = Trim(Replace(Header2, "&&", "&"))
SheetRow = 3
End If

If Len(Trim(Header3)) <> 0 Then
MyXLApp.ActiveSheet.Cells(3, 1).Font.Name = "Arial"
MyXLApp.ActiveSheet.Cells(3, 1).Font.Bold = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Underline = False
MyXLApp.ActiveSheet.Cells(3, 1).Font.Size = 10
MyXLApp.ActiveSheet.Cells(3, 1).HorizontalAlignment = 2 'Left
'MyXLApp.ActiveSheet.Cells(3, 1).VerticalAlignment = 1 'Top
MyXLApp.ActiveSheet.Cells(3, 1).value = Trim(Replace(Header3, "&&", "&"))
SheetRow = 4
End If

NoNeedForHeaders:

For GridRow = 0 To WorkGrid.Rows - 1

    RowCount = RowCount + 1
    frmManagersReturn.Caption = StoreCaption & " (Exporting " & Format((100 / (WorkGrid.Rows - 1)) * RowCount, "0.00") & "%)"

    WorkGrid.Row = GridRow
    
    If WorkGrid.RowHeight(GridRow) = 0 Then GoTo SkipRow
    
    SheetRow = SheetRow + 1

    SheetCol = 0

    For GridCol = 0 To WorkGrid.Cols - 1
        WorkGrid.Col = GridCol
        
        If WorkGrid.ColWidth(WorkGrid.Col) = 0 Then GoTo NextColumnPlease
        SheetCol = SheetCol + 1
        
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Name = "Arial"
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = False
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Underline = False
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Size = 10
        DoEvents
        
        Debug.Print WorkGrid.CellBackColor
        
        If WorkGrid.CellBackColor = -2147483633 Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Interior.Color = RGB(217, 217, 219) 'Light Grey
        End If
        
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Color = WorkGrid.CellForeColor
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).Font.Bold = WorkGrid.CellFontBold
        DoEvents
        
        If (Left(WorkGrid, 1) = "£" Or Left(WorkGrid, 2) = "-£") And Left(Right(WorkGrid, 3), 1) = "." Then
        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0.00"
        Else
            If (Left(WorkGrid, 1) = "£" Or Left(WorkGrid, 2) = "-£") Then
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "£#,###0"
            Else
                If IsNumeric(WorkGrid) And Left(Right(WorkGrid, 3), 1) = "." Then
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "#,###0.00"
                Else
                    If IsNumeric(WorkGrid) Then
                    MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "#,###0"
                    Else
                        MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).NumberFormat = "@"
                    End If
                End If
            End If
        End If
        
        Select Case WorkGrid.ColAlignment(WorkGrid.Col)
            Case 0, 1, 2 'Left
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 2 'Left
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case 3, 4, 5 'Centre
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 3 'Centre
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case 6, 7, 8 'Right
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).HorizontalAlignment = 4 'Right
                'MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).VerticalAlignment = 1 'Top
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).ColumnWidth = WorkGrid.ColWidth(WorkGrid.Col) / 100
            Case Else
        End Select
        
QuickExport:

        TempString = Trim(WorkGrid)
        DoEvents

        If TempString = "Put Back %" Or TempString = "On Schedule %" Then
        TempString = Trim(Replace(TempString, "%", ""))
        DoEvents
        End If
        
        
        If Not IsDate(WorkGrid.TextMatrix(WorkGrid.Row, 1)) And WorkGrid.Col > 2 Then
        
        Else
            If InStr(1, WorkGrid, "[") <> 0 Then
            MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = TempString
            Else
                MyXLApp.ActiveSheet.Cells(SheetRow, SheetCol).value = Replace(TempString, "£", "")
            End If
        End If
        DoEvents
        
NextColumnPlease:

    Next GridCol
    
SkipRow:
    
Next GridRow

If Command = "AUTO_WKYANTINC" Then
'SAVE EXCEL
MyXLBook.Application.DisplayAlerts = False
'MyXLBook.SaveAs "\\tmavdfslgx.file.core.windows.net\tmfileshares\Monthly_Reports\Brick\Temp\WeeklyAnticipatedIncome\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx"
MyXLBook.SaveAs Environ("HOMEDRIVE") & Environ("HOMEPATH") & "\Desktop\WkyAntInc" & Format(Now, "YYYYMMDD") & ".xlsx"
DoEvents
MyXLApp.Quit
DoEvents
Else
    'MAKE EXCEL VISIBLE
    MyXLApp.Visible = True
    DoEvents
End If

Set MyXLApp = Nothing

Screen.MousePointer = 1
DoEvents

ComeHereIfDoingGraph:

frmManagersReturn.Caption = StoreCaption
DoEvents

'MsgBox "FINISHED!" & Chr(10) & Chr(10) & "Finished exporting grid data to Excel.", vbInformation, "Please note...."

Exit Sub

CheckError:

If ERR = 91 Then
ERR.Clear
On Error GoTo CheckError
Resume Next
Else
    If ERR = 429 Then
    ExcelWasNotRunning = True
    Resume Next
    Else
        If ERR = 462 Then
        ERR.Clear
        On Error GoTo CheckError
        Resume Next
        Else
            If ERR = 1004 Then
            ERR.Clear
            On Error GoTo CheckError
            Resume Next
            Else
                If ERR = 9 Then
                ERR.Clear
                Resume Next
                Else
                    MsgBox ERR & " - " & ERR.Description
                    ERR.Clear
                    On Error GoTo CheckError
                    Resume Next
                End If
            End If
        End If
    End If
End If

End Sub
