VERSION 5.00
Begin VB.Form Utilities 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Utilities"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7905
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   7905
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCHangeCallOff 
      Appearance      =   0  'Flat
      Caption         =   "Change the Call-Off number on an invoice"
      Height          =   1455
      Left            =   2880
      TabIndex        =   2
      Top             =   1200
      Width           =   2295
   End
   Begin VB.TextBox txtProgress 
      Appearance      =   0  'Flat
      Height          =   975
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   4455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "For zero SP Haulage Invoiced but not processed correctly, Update CallOff with Invoice and create trnlogsp"
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   1200
      Width           =   2655
   End
End
Attribute VB_Name = "Utilities"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCHangeCallOff_Click()

Dim rsWrongCallOff As Recordset
Dim rsnewtrnlogsp As Recordset
Dim lngWrongCallOffNo As Long
Dim lngRightCallOffNo As Long

lngWrongCallOffNo = InputBox("Wrong CallOff Number ?", "Change CallOff", 324016)
lngRightCallOffNo = InputBox("Right CallOff Number ?", "Change CallOff")
        
txtProgress = "searching"
DoEvents

' look for uninvoiced haulage call-offs since 1/4/2007

OK = False

' get the wrong call-off lines into rsWrongCallOff

qsql = "SELECT * FROM dbo_coff_line WHERE "
qsql = qsql & " branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND coff_no = " & lngWrongCallOffNo
qsql = qsql & " AND DATE_CANCEL = #01/01/1990#"
qsql = qsql & " ORDER BY coff_suffix"
Set rsWrongCallOff = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsWrongCallOff.BOF And rsWrongCallOff.EOF Then
    MsgBox "No uninvoiced Haulage Call-Offs found"
    Exit Sub
End If
rsWrongCallOff.MoveLast
menu.txtProgress = "Found " & rsWrongCallOff.RecordCount & " Wrong CallOff lines"
DoEvents
If MsgBox("Continue ?", vbYesNo, rsWrongCallOff.RecordCount & " Wrong CallOff lines") = vbNo Then Exit Sub
rsWrongCallOff.MoveFirst

' process each Call-Off in rsWrongCallOff.
' Has a proper product for the same Call-Off been invoiced ?

With rsWrongCallOff
    .MoveFirst
    Do Until .EOF
    
        txtProgress = !coff_no
        DoEvents
        
        ' is there another line on this Call-Off which has been invoiced ?
        qsql = "SELECT * FROM dbo_coff_line WHERE coff_no = " & !coff_no
        qsql = qsql & " AND branch = '" & ![dbo_coff_line.branch] & "'"
        qsql = qsql & " AND INVOICED "
        qsql = qsql & " ORDER BY COFF_SUFFIX DESC"
        Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsTemp.BOF And rsTemp.EOF Then GoTo FRED
        rsTemp.MoveFirst
        
        ' we have a line in rsWrongCallOff that should have been invoiced on rstemp!first_invoice
                
        Printer.Print !coff_no & "    " & ![dbo_coff_line.orderno] & "   " & ![dbo_sop_lines.Line];
        Printer.Print " invoice = " & rsTemp!first_invoice;
                
                       
        ' update the original Haulage Call-Off line using values from the rscoffline in rstemp
        ' get the original Call-Off into rsCoffline
        qsql = "SELECT * FROM dbo_coff_line WHERE coff_no = " & !coff_no
        qsql = qsql & " AND branch = '" & ![dbo_coff_line.branch] & "'"
        qsql = qsql & " AND coff_suffix = " & !COFF_Suffix
        qsql = qsql & " ORDER BY COFF_SUFFIX DESC"
        Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenDynaset)
        If rsCoffLine.BOF And rsCoffLine.EOF Then
            MsgBox !coff_no & "/" & !COFF_Suffix, , "Find Coff_Line Problem shouldnt occur"
            End
        End If
        rsCoffLine.MoveFirst
        
        ' now copy the invoice details from the rstemp coffline to rscoffline
        ' and set modifdt so it gets returned to the offices
        rsCoffLine.Edit
        rsCoffLine!invoiced = True
        rsCoffLine!qty_invoiced = rsCoffLine!qty_current
        rsCoffLine!first_invoice = rsTemp!first_invoice
        rsCoffLine!invoice_unit_sp = rsWrongCallOff!SPGBP
        rsCoffLine!price_per = rsWrongCallOff!SPPer
        rsCoffLine!invoice_line_sp = price(rsCoffLine!qty_current, rsWrongCallOff!SPGBP, rsWrongCallOff!SPPer)
        rsCoffLine!inv_date = rsTemp!inv_date
        rsCoffLine!del_date = rsTemp!del_date
        rsCoffLine!invoiced_by = "ADD"
        rsCoffLine!vat_code = rsTemp!vat_code
        rsCoffLine!Advice = rsTemp!Advice
        rsCoffLine!CreatdDt = rsTemp!CreatdDt
        rsCoffLine!modifdt = Date
        rsCoffLine!Complete = True
        
        'NEW DELIVERED FLAG
        rsCoffLine!Delivered = 1
        
        rsCoffLine!RecordChanged = 2
        rsCoffLine.Update
        
        'If dbCM.RecordsAffected <> 1 Then ' only works with execute
        '    MsgBox !coff_no & "/" & !Coff_suffix, , "Call_off not updated"
        '    Exit Sub
        'End If
        
        ' close the call-off header ?
        
        ' find a trnlogsp record for the call-off in rstemp
        qsql = "SELECT * FROM dbo_trnlogsp WHERE coff_no = " & !coff_no
        qsql = qsql & " AND coff_suffix = " & rsTemp![COFF_Suffix]
        qsql = qsql & " AND branch = '" & ![dbo_coff_line.branch] & "'"
        qsql = qsql & " AND orderno = '" & ![dbo_coff_line.orderno] & "'"
        qsql = qsql & " AND line = " & rsTemp![Line] ' existing trnlogsp line
        
        Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then
            MsgBox !coff_no & "/" & !COFF_Suffix, , "Trnlogsp not found"
            Exit Sub
        End If
        
        Printer.Print " " & rsTrnLogSP!works & " ";
        
        ' now copy the rstrnlogsp line to rsnewtrnlogsp
        rsnewtrnlogsp.AddNew
        
        ' copy all the fields
        
        For i = 1 To rsTrnLogSP.Fields.Count
            
                rsnewtrnlogsp.Fields(i - 1) = rsTrnLogSP.Fields(i - 1)
            
        Next i
        
        ' now overwrite the key fields in new trnlogsp record
        
        rsnewtrnlogsp!Line = ![dbo_sop_lines.Line]
        rsnewtrnlogsp!seqno = 999
        rsnewtrnlogsp!COFF_Suffix = !COFF_Suffix
        rsnewtrnlogsp!prodcode = gconstEmptyString
        rsnewtrnlogsp!sizeshape = gconstEmptyString
        rsnewtrnlogsp!analysiscode = !analysiscode
        rsnewtrnlogsp!Desc1 = !description1
        rsnewtrnlogsp!Desc2 = !description2
        rsnewtrnlogsp!Desc3 = !description3
        rsnewtrnlogsp!SPGBP = !SPGBP
        rsnewtrnlogsp!SPordercurncyID = !SPGBP
        rsnewtrnlogsp!Per = !SPPer
        rsnewtrnlogsp!qty = rsCoffLine!qty_current
        rsnewtrnlogsp!BPTheoLineValGBP = price(rsCoffLine!qty_current, !HaulGBP, !HaulPer)
        rsnewtrnlogsp!SPLineValGBP = price(rsCoffLine!qty_current, !SPGBP, !SPPer)
        rsnewtrnlogsp!splinevalcurn = rsnewtrnlogsp!SPLineValGBP
        rsnewtrnlogsp!CreatdDt = Date
        rsnewtrnlogsp!CreatdBy = "ADD"
        rsnewtrnlogsp!modifdt = Date
        rsnewtrnlogsp!CreatdBy = "ADD"
        rsnewtrnlogsp.Update
        
        'If dbCM.RecordsAffected <> 1 Then
        '    MsgBox !coff_no & "/" & !Coff_suffix, , "Trnlogsp not created"
        '    Exit Sub
        'End If
next_line:
        Printer.Print
FRED:
        .MoveNext
    Loop
    Printer.EndDoc
    MsgBox "OK", , "Finished"
End With
End Sub

Private Sub Command1_Click()

Dim rsHaulageCallOff As Recordset
Dim rsnewtrnlogsp As Recordset

' make an empty recordset fro the new trnlogsp lines
qsql = "SELECT * FROM dbo_trnlogsp WHERE TMINVOICENO = 'FRED'"
Set rsnewtrnlogsp = dbCM.OpenRecordset(qsql, dbOpenDynaset)
        
txtProgress = "searching"
DoEvents

' look for uninvoiced haulage call-offs since 1/4/2007

OK = False

qsql = "SELECT * FROM dbo_coff_line,dbo_sop_lines WHERE "
qsql = qsql & " dbo_coff_line.orderno = dbo_sop_lines.orderno"
'qsql = qsql & " AND dbo_sop_lines.orderno ='SC37692'"
qsql = qsql & " AND dbo_coff_line.line = dbo_sop_lines.line"
qsql = qsql & " AND dbo_coff_line.branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND DATE_CANCEL = #01/01/1990#"
qsql = qsql & " AND SPGBP = 0"
qsql = qsql & " AND NOT INVOICED"
qsql = qsql & " AND COMMENTTYPE = 'P'"
qsql = qsql & " AND DATE_CURRENT > #04/01/2007#"
qsql = qsql & " AND dbo_sop_lines.D_OR_E = 'E'"
'qsql = qsql & " AND LEFT(ANALYSISCODE,1) = 'H'"
qsql = qsql & " ORDER BY dbo_coff_line.branch,COFF_NO,dbo_coff_line.orderno,dbo_coff_line.line"
Set rsHaulageCallOff = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsHaulageCallOff.BOF And rsHaulageCallOff.EOF Then
    MsgBox "No uninvoiced Haulage Call-Offs found"
    Exit Sub
End If
rsHaulageCallOff.MoveLast
menu.txtProgress = "Found " & rsHaulageCallOff.RecordCount
DoEvents
rsHaulageCallOff.MoveFirst

' process each Call-Off in rsHaulageCallOff.
' Has a proper product for the same Call-Off been invoiced ?

With rsHaulageCallOff
    .MoveFirst
    Do Until .EOF
    
        txtProgress = !coff_no
        DoEvents
        
        ' is there another line on this Call-Off which has been invoiced ?
        qsql = "SELECT * FROM dbo_coff_line WHERE coff_no = " & !coff_no
        qsql = qsql & " AND branch = '" & ![dbo_coff_line.branch] & "'"
        qsql = qsql & " AND INVOICED "
        qsql = qsql & " ORDER BY COFF_SUFFIX DESC"
        Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsTemp.BOF And rsTemp.EOF Then GoTo FRED
        rsTemp.MoveFirst
        
        ' we have a line in rsHaulageCallOff that should have been invoiced on rstemp!first_invoice
                
        Printer.Print !coff_no & "    " & ![dbo_coff_line.orderno] & "   " & ![dbo_sop_lines.Line];
        Printer.Print " invoice = " & rsTemp!first_invoice;
        Printer.Print rsTemp!D_OR_E;
        Printer.Print " invdate = " & rsTemp!inv_date;
                
                       
        ' update the original Haulage Call-Off line using values from the rscoffline in rstemp
        
        ' get the original Call-Off into rsCoffline
        qsql = "SELECT * FROM dbo_coff_line WHERE coff_no = " & !coff_no
        qsql = qsql & " AND branch = '" & ![dbo_coff_line.branch] & "'"
        qsql = qsql & " AND coff_suffix = " & !COFF_Suffix
        qsql = qsql & " ORDER BY COFF_SUFFIX DESC"
        Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenDynaset)
        If rsCoffLine.BOF And rsCoffLine.EOF Then
            MsgBox !coff_no & "/" & !COFF_Suffix, , "Find Coff_Line Problem shouldnt occur"
            End
        End If
        rsCoffLine.MoveFirst
        
        ' now copy the invoice details from the rstemp coffline to rscoffline
        ' and set modifdt so it gets returned to the offices
        rsCoffLine.Edit
        rsCoffLine!invoiced = True
        rsCoffLine!qty_invoiced = rsCoffLine!qty_current
        rsCoffLine!first_invoice = rsTemp!first_invoice
        rsCoffLine!invoice_unit_sp = rsHaulageCallOff!SPGBP
        rsCoffLine!price_per = rsHaulageCallOff!SPPer
        rsCoffLine!invoice_line_sp = price(rsCoffLine!qty_current, rsHaulageCallOff!SPGBP, rsHaulageCallOff!SPPer)
        rsCoffLine!inv_date = rsTemp!inv_date
        rsCoffLine!del_date = rsTemp!del_date
        rsCoffLine!invoiced_by = "ADD"
        rsCoffLine!vat_code = rsTemp!vat_code
        rsCoffLine!Advice = rsTemp!Advice
        rsCoffLine!CreatdDt = rsTemp!CreatdDt
        rsCoffLine!modifdt = Date
        rsCoffLine!Complete = True
        rsCoffLine!RecordChanged = 2
        
        'NEW DELIVERED FLAG
        rsCoffLine!Delivered = True
        
        'rsCoffLine.Update
        
        'If dbCM.RecordsAffected <> 1 Then ' only works with execute
        '    MsgBox !coff_no & "/" & !Coff_suffix, , "Call_off not updated"
        '    Exit Sub
        'End If
        
        ' close the call-off header ?
        
        ' find a trnlogsp record for the call-off in rstemp
        qsql = "SELECT * FROM dbo_trnlogsp WHERE coff_no = " & !coff_no
        qsql = qsql & " AND coff_suffix = " & rsTemp![COFF_Suffix]
        qsql = qsql & " AND branch = '" & ![dbo_coff_line.branch] & "'"
        qsql = qsql & " AND orderno = '" & ![dbo_coff_line.orderno] & "'"
        qsql = qsql & " AND line = " & rsTemp![Line] ' existing trnlogsp line
        
        Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then
            MsgBox !coff_no & "/" & !COFF_Suffix, , "Trnlogsp not found"
            Exit Sub
        End If
        
        Printer.Print " " & rsTrnLogSP!works & " ";
        
        ' now copy the rstrnlogsp line to rsnewtrnlogsp
        rsnewtrnlogsp.AddNew
        
        ' copy all the fields
        
        For i = 1 To rsTrnLogSP.Fields.Count
            
                rsnewtrnlogsp.Fields(i - 1) = rsTrnLogSP.Fields(i - 1)
            
        Next i
        
        ' now overwrite the key fields in new trnlogsp record
        
        rsnewtrnlogsp!Line = ![dbo_sop_lines.Line]
        rsnewtrnlogsp!seqno = 999
        rsnewtrnlogsp!COFF_Suffix = !COFF_Suffix
        rsnewtrnlogsp!prodcode = gconstEmptyString
        rsnewtrnlogsp!sizeshape = gconstEmptyString
        rsnewtrnlogsp!analysiscode = !analysiscode
        rsnewtrnlogsp!Desc1 = !description1
        rsnewtrnlogsp!Desc2 = !description2
        rsnewtrnlogsp!Desc3 = !description3
        rsnewtrnlogsp!SPGBP = !SPGBP
        rsnewtrnlogsp!SPordercurncyID = !SPGBP
        rsnewtrnlogsp!Per = !SPPer
        rsnewtrnlogsp!qty = rsCoffLine!qty_current
        rsnewtrnlogsp!BPTheoLineValGBP = price(rsCoffLine!qty_current, !HaulGBP, !HaulPer)
        rsnewtrnlogsp!SPLineValGBP = price(rsCoffLine!qty_current, !SPGBP, !SPPer)
        rsnewtrnlogsp!splinevalcurn = rsnewtrnlogsp!SPLineValGBP
        rsnewtrnlogsp!CreatdDt = Date
        rsnewtrnlogsp!CreatdBy = "ADD"
        rsnewtrnlogsp!modifdt = Date
        rsnewtrnlogsp!CreatdBy = "ADD"
        'rsnewtrnlogsp.Update
        
        'If dbCM.RecordsAffected <> 1 Then
        '    MsgBox !coff_no & "/" & !Coff_suffix, , "Trnlogsp not created"
        '    Exit Sub
        'End If
next_line:
        Printer.Print
FRED:
        .MoveNext
    Loop
    Printer.EndDoc
    MsgBox "OK", , "Finished"
End With
End Sub


