Attribute VB_Name = "coff_header"
Option Explicit

Public Sub get_coffHeader(branch, CoffNo)

OK = False

qsql = "SELECT * FROM dbo_coff_header WHERE coff_no = " & CoffNo
qsql = qsql & " AND BRANCH = '" & branch & "'"
Set rsCoffHeader = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffHeader.BOF And rsCoffHeader.EOF Then Exit Sub

OK = True

End Sub
Public Sub get_coffWorks(branch, CoffNo, works)

OK = False

qsql = "SELECT * FROM dbo_coff_works WHERE coff_no = " & CoffNo
qsql = qsql & " AND BRANCH = '" & branch & "'"
qsql = qsql & " AND WORKS = '" & works & "'"
Set rsCoffWorks = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffWorks.BOF And rsCoffWorks.EOF Then Exit Sub

OK = True

End Sub

Public Sub getCofflineForEDI(Orderno As String, lineno As Long, coff_no As Long)

' this routine is used by EDI invoicing to find a call-off line

' using coff-suffix would be much better but it is not available in EDI
' so we use order number, line number and call-off number only

' if an order line appears more than once on the same call-off it must be rejected
OK = False
qsql = "SELECT * FROM dbo_coff_line WHERE coff_no = " & coff_no
qsql = qsql & " AND orderno = '" & Orderno & "'"
qsql = qsql & " AND line = " & lineno
Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffLine.BOF And rsCoffLine.EOF Then Exit Sub
OK = True
End Sub


Public Sub getFirstCoffLineForOrder(suppliercode As String, TMOrderno As String, SuppliersProductCode As String, EANCode As String, TMSizeShape As String)
Dim TMProductCode As String
Dim intSopLineno As Integer

' this routine guesses the next Call-Off number for the suppliers EAN/part number
' on the order he has given us.

' Only used for Wienerberger

' if SuppliersProductCode is * it just finds the first Call-Off

' if no call-off number can be found ok is returned as false

OK = False
intSopLineno = 0
If Trim(SuppliersProductCode) <> gconstAsterisk Then
    ' convert to our brick code
    If IsNull(EANCode) Or (Trim(EANCode) = gconstEmptyString) Then
        TMProductCode = convertSupplierProductCode(suppliercode, TMOrderno, SuppliersProductCode, "", "*")
    Else
        TMProductCode = convertEANcode(suppliercode, TMOrderno, EANCode, "*")
    End If
    If TMProductCode = gconstEmptyString Then
        ' we don't have a brick matching the suppliers code - find any Call-Off for this order
        GoTo Find_Call_Off
    End If
    
    ' we have a match for the suppliers product code
    ' does the TMproduct code exist on this order ?
    ' get all order lines
    Call getOrderLines(TMOrderno)
    ' if no order lines ????
    If Not OK Then GoTo Find_Call_Off
    
    ' process each line for the order specified by supplier looking for this brick code
    
    Do Until rsBrick.EOF
    
        rsSopLine.MoveFirst
        Do Until rsSopLine.EOF
            If Trim(TMProductCode) = Trim(rsSopLine!prodcode) Then
                ' product code matches, now try shape
                If Trim(TMSizeShape) = Trim(rsSopLine!sizeshape) Then
                    ' we have sop_line with matching TMProduct
                    intSopLineno = rsSopLine!Line
                    ' can we find an open Call-Off for this specific sop line
                    OK = False
                    qsql = "SELECT dbo_coff_line.*, dbo_coff_header.date_tm_rev from dbo_coff_header, dbo_coff_line  WHERE orderno = '" & TMOrderno & "'"
                    qsql = qsql & " AND dbo_coff_header.branch = dbo_coff_line.branch"
                    qsql = qsql & " AND dbo_coff_header.coff_no = dbo_coff_line.coff_no"
                    qsql = qsql & " AND LINE = " & intSopLineno
                    qsql = qsql & " AND DATE_CANCEL = #01/01/1990#"
                    qsql = qsql & " AND NOT dbo_coff_line.COMPLETE"
                    qsql = qsql & " AND NOT INVOICED"
                    
                    ' coff_line!DATE_CURRENT is set to coff_header!date_tm_rev in the branch when a date is revised
                    ' Until 20/8/07 coff_line!modifdt wasnt being changed so coff_lines weren't uploaded in hqlink
                    
                    ' Hence we currently need to use date from coff_header rather than coff_line
                    ' but eventually this can be changed back and dbo_coff_header removed from the above SELECT
                    
                    'qsql = qsql & " ORDER BY DATE_CURRENT"
                    qsql = qsql & " ORDER BY DATE_TM_REV"
                    
                    Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
                    If rsCoffLine.BOF And rsCoffLine.EOF Then
                        ' no open call-off found for this sop line
                        ' there might be another sop_line for this part number
                        GoTo next_sop_line
                    End If
                    ' we have an open call off for the order and line
                    rsCoffLine.MoveFirst
                    
                    'Do Until rsCoffLine.EOF
                    '    Printer.Print rsCoffLine!coff_no & " " & rsCoffLine!date_tm_rev
                    '    rsCoffLine.MoveNext
                    'Loop
                    'Printer.EndDoc
                    'rsCoffLine.MoveFirst
                    
                    OK = True
                    Exit Sub
                End If
            End If
next_sop_line:
            rsSopLine.MoveNext
        Loop
    
        ' no match found in any sop_lines for this product
        OK = False
        Exit Sub
    Loop
End If


Find_Call_Off:

' Find the first Call-Off for this Order ignoring products and line numbers

OK = False
qsql = "SELECT * FROM dbo_coff_line WHERE orderno = '" & TMOrderno & "'"
qsql = qsql & " AND DATE_CANCEL = #01/01/1990#"
qsql = qsql & " AND NOT COMPLETE"
qsql = qsql & " AND NOT INVOICED"
qsql = qsql & " ORDER BY DATE_CURRENT"
Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffLine.BOF And rsCoffLine.EOF Then Exit Sub
rsCoffLine.MoveFirst
OK = True
                    
End Sub

Public Function GetPfNumber(ByVal branch As Long, ByVal InvoiceNo As Long) As String

Dim rsGetPfNumber As ADODB.Recordset

GetPfNumber = ""

Set rsGetPfNumber = New ADODB.Recordset
Set rsGetPfNumber.ActiveConnection = TMBInvConnection
qsql = "SELECT ProFormaNo FROM coff_header"
qsql = qsql & " INNER JOIN sidet ON coff_header.branch = sidet.Branch AND coff_header.coff_no = sidet.Coff_No"
qsql = qsql & " WHERE sidet.Branch = '" & branch & "'"
qsql = qsql & " AND sidet.TMInvoiceNo = '" & InvoiceNo & "'"
rsGetPfNumber.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

If rsGetPfNumber.EOF And rsGetPfNumber.BOF Then
GetPfNumber = ""
Else
    GetPfNumber = Trim(llun(rsGetPfNumber!ProFormaNo))
End If
DoEvents

End Function
