Attribute VB_Name = "RMS"
Public gboolTillSale As Boolean
Public Function IsDelivered(TempYard As String, TempOrderNo As String, TempCoffNo As String)

Dim rsIsDelivered As Recordset
Dim rsMatchUp As New ADODB.Recordset
Dim TempComment As String

IsDelivered = False

' check that delivery note has been printed for this call off header

SQL$ = "SELECT DeliveryNotePrinted, DeliveryNoteDate FROM dbo_coff_header"
SQL$ = SQL$ & " WHERE coff_no = " & TempCoffNo
SQL$ = SQL$ & " AND ucase(trim(DeliveryNotePrinted)) = 'Y'"
Set rsIsDelivered = dbCM.OpenRecordset(SQL$, dbOpenSnapshot)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks

' if there is only 1 Call-Off line and it is haulage then

If IsHaulageOnly(TempOrderNo, TempCoffNo) Then
    IsDelivered = True
    GoTo JumpOutOfFunctionEarly
End If

If Not rsIsDelivered.EOF And Not rsIsDelivered.BOF Then
'    TempComment = TempOrderNo & "/" & TempCoffNo
'    If TempYard = "A" Then cmd.ActiveConnection = "DSN=AVONMOUTH;UID=sa;PASSWORD=bowie"
'    If TempYard = "L" Then cmd.ActiveConnection = "DSN=LOANHEAD;UID=sa;PASSWORD=bowie"
'    If TempYard = "M" Then cmd.ActiveConnection = "DSN=MOTHERWELL;UID=sa;PASSWORD=bowie"
'    cmd.CommandText = "SELECT Comment, TransactionNumber FROM [Transaction]"
'    cmd.CommandText = cmd.CommandText & " WHERE Comment = '" & Trim(TempComment) & "'"
'    cmd.CommandText = cmd.CommandText & " ORDER BY TransactionNumber"
'    cmd.CommandTimeout = 15
'    cmd.CommandType = adCmdText
'    Set rsMatchUp = cmd.Execute()
'    If rsMatchUp.EOF And rsMatchUp.BOF Then
'    IsDelivered = False
'    Else
        IsDelivered = True
'    End If
End If

JumpOutOfFunctionEarly:

Set rsIsDelivered = Nothing
Set rsMatchUp = Nothing

End Function

Public Function IsHaulageOnly(TempOrderNo As String, TempCoffNo As String)

Dim rsTempRecordset1 As Recordset
Dim rsTempRecordset2 As Recordset
IsHaulageOnly = False

' returns true if there is only 1 Call Off line for this header and it is a haulage line

SQL$ = "SELECT coff_no, orderno, line FROM dbo_coff_line"
SQL$ = SQL$ & " WHERE orderno = '" & TempOrderNo & "'"
SQL$ = SQL$ & " AND coff_no = " & TempCoffNo
Set rsTempRecordset1 = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks

If rsTempRecordset1.EOF And rsTempRecordset1.BOF Then
Else
    rsTempRecordset1.MoveLast
    rsTempRecordset1.MoveFirst
    If rsTempRecordset1.RecordCount = 1 Then
        SQL$ = "SELECT analysiscode FROM dbo_sop_lines"
        SQL$ = SQL$ & " WHERE orderno = '" & TempOrderNo & "'"
        SQL$ = SQL$ & " AND line = " & rsTempRecordset1!Line
        Set rsTempRecordset2 = dbCM.OpenRecordset(SQL, dbOpenSnapshot)
        DBEngine.Idle dbRefreshCache
        DBEngine.Idle dbFreeLocks
        If Left(Trim(rsTempRecordset2!analysiscode), 1) = "H" Then
        IsHaulageOnly = True
        End If
    End If
End If

Set rsTempRecordset1 = Nothing
Set rsTempRecordset2 = Nothing

End Function
