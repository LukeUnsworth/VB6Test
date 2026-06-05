VERSION 5.00
Begin VB.Form frmEDIOut 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "SP EDI Invoices"
   ClientHeight    =   6960
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6960
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdPrint 
      Caption         =   "Print"
      Height          =   375
      Left            =   1920
      TabIndex        =   4
      Top             =   6480
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.ListBox lstInvoice 
      Appearance      =   0  'Flat
      Height          =   5880
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4455
   End
   Begin VB.CommandButton cmdProceed 
      Appearance      =   0  'Flat
      Caption         =   "Produce Invoices"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   6480
      Width           =   1575
   End
   Begin VB.CommandButton cmdCancel 
      Appearance      =   0  'Flat
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3240
      TabIndex        =   0
      Top             =   6480
      Width           =   1335
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Click an invoiceto remove it from the list"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   960
      TabIndex        =   3
      Top             =   6120
      Width           =   2895
   End
End
Attribute VB_Name = "frmEDIOut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
Unload Me
End Sub

Private Sub cmdProceed_Click()

' this routines creates one batch in 192.168.10.4\EDI\OUT\Company
' it contains all the invoices in the listbox in the main EDI out screen (frmEDIOut)

    '**********************************************************************************
    
    ' initial customer set up section only
    
    ' Jumping to flag will ignnore any output and just flag all invoices as printed
    '  GoTo flag
    
    '**********************************************************************************

    Call getSysNos("EDI_OUT" & Trim(gstrEDISystemKey))
    
    If Not OK Then Exit Sub
    gstrBatchNumber = rsSysNos!numval

    Call incrementSysNos("EDI_OUT" & Trim(gstrEDISystemKey))

' Set XML version, create and write it as first line of the xml model in memory
    
    'THESE ARE DECLARED HERE ON PURPOSE AS IT RESETS THEM - IF THESE ARE NOT USED THE VERSION
    'APPEARS MULTIPLE TIMES DEPENDING ON HOW MANY EDI BATCHES ARE RUN IN A ROW
    Dim xmlInvoiceBatch As New MSXML2.DOMDocument60
    Dim Version As IXMLDOMProcessingInstruction
    
    Set Version = xmlInvoiceBatch.createProcessingInstruction("xml", "version=""1.0""")
    xmlInvoiceBatch.appendChild Version

    ' Creates InvoiceBatch as Root element - only one allowed
    Set xmlNewElement = xmlInvoiceBatch.createElement("InvoiceBatch")
    Set xmlInvoiceBatch.documentElement = xmlNewElement

    gcurBatchInvoiceCount = 0
    gcurBatchInvoiceNet = 0
    gcurBatchInvoiceSettlement = 0
    gcurBatchInvoiceVAT = 0
    gcurBatchInvoiceTaxRate = -1

    ' now process all invoices for this customer
    
    For i = 1 To lstInvoice.ListCount

        'TESTING
        'If lstInvoice.List(i - 1) = "3787077" Then GoTo SkipInvoice
        
        Call createXMLInvoice(lstInvoice.List(i - 1))

SkipInvoice:

    Next i

' now write the batch totals

    Call createXMLindent1("TaxBatchTrailer", "")
        Call createXMLindent2("TaxRate", Str(gcurBatchInvoiceTaxRate))
        Call createXMLAttribute2("Code", "S")
        Call createXMLindent2("NumberOfItemsAtRate", Str(gcurBatchInvoiceCount))
        Call createXMLindent2("TaxCurrency", "GBP")

    Call createXMLindent1("InvoiceBatchTrailer", "")
        Call createXMLindent2("NumberOfInvoices", Str(gcurBatchInvoiceCount))
        Call createXMLindent2("LineValueTotal", Str(gcurBatchInvoiceNet))
        Call createXMLindent2("SettlementDiscountTotal", Str(gcurBatchInvoiceSettlement))
        Call createXMLindent2("TaxableTotal", gcurBatchInvoiceNet - gcurBatchInvoiceSettlement)
        Call createXMLindent2("TaxTotal", Str(gcurBatchInvoiceVAT))
        Call createXMLindent2("NetPaymentTotal", gcurBatchInvoiceNet + gcurBatchInvoiceVAT - gcurBatchInvoiceSettlement)
        Call createXMLindent2("GrossPaymentTotal", gcurBatchInvoiceNet + gcurBatchInvoiceVAT)
        Call createXMLindent2("BatchNumber", gstrBatchNumber)
        Call createXMLindent2("InvoiceCurrency", "GBP")
    
    ' the xml document is still in memory at this point
    ' delete the destination file and save the new XML document in its place
    
    'TESTING
    'gstrWork = "C:\Users\LYM\OneDrive - Brickability Group Plc\Desktop\"
    
    gstrWork = "\\tmavdfslgx.file.core.windows.net\tmfileshares\edi\Out\"
    gstrWork = gstrWork & Trim(gstrEDISystemKey)
    gstrWork = gstrWork & "\"
    gstrWork = gstrWork & Format(Now, "yyyymmddhhnnss")
    gstrWork = gstrWork & ".xml"
    'Kill gstrWork
    xmlInvoiceBatch.Save (gstrWork)
    
' xml file has been created OK so now flag all the invoices in the listbox as printed

flag:

    gintwork = 0
    For i = 1 To lstInvoice.ListCount
        
        'TESTING
        'If lstInvoice.List(i - 1) = "3787077" Then GoTo SkipFlag
        
        ' get the invoice
        Call getSiHead(lstInvoice.List(i - 1))

        ' set printed flag

        rsSiHead.Edit
        rsSiHead!printed = 1
        rsSiHead.Update
        gintwork = gintwork + 1
        
SkipFlag:
        
    Next i



prog_term:

MsgBox gintwork & " invoices in " & gstrWork, , "EDI Batch"
Screen.MousePointer = 1
Unload Me

Exit Sub

error_handler:

If ERR = 52 Then
    'MsgBox "User cannot see file " & outputFile, , "Program aborting"
    Exit Sub
End If
  
MsgBox Error(ERR), , "Error " & ERR
End Sub

Private Sub cmdPrint_Click()
Dim firstinvoice As Boolean

firstinvoice = True
For i = 1 To lstInvoice.ListCount

' get the invoice
Call getSiHead(lstInvoice.List(i - 1))

If firstinvoice Then
    firstinvoice = False
Else
    Printer.NewPage
End If



'CHECK CUSTOMER - START ##################################################################################################################################################################
Dim rsCheckCustomer As adodb.Recordset

Set rsCheckCustomer = New adodb.Recordset
Set rsCheckCustomer.ActiveConnection = TMBConnection
qsql = "SELECT * FROM RM00101"
If Trim(CStr(gstrEDIGroupCode)) <> "" Then
    If Trim(gstrEDIGroupCode) = "GALLIF0001" Then
    qsql = qsql & " WHERE (CPRCSTNM = 'GALLIF0001'"
    qsql = qsql & " OR CPRCSTNM = 'GALLIF0011'"
'    qsql = qsql & " OR CPRCSTNM = 'GALLIF0101'"'Removed LOM 23/10/2020
    qsql = qsql & " OR CPRCSTNM = 'LINDEN0001'"
    qsql = qsql & " OR CPRCSTNM = 'LINDEN0701'"
    'qsql = qsql & " OR CPRCSTNM = 'EVOLUT0001'" 'Removed LOM 23/10/2020
    'qsql = qsql & " OR CUSTNMBR = 'LINDEN1331'"
    'qsql = qsql & " OR CUSTNMBR = 'LINDEN0031'"
    'qsql = qsql & " OR CUSTNMBR = 'LINDEN0937'"
    'qsql = qsql & " OR CUSTNMBR = 'WESTBR0047'" 'Removed LOM 23/10/2020
    'qsql = qsql & " OR CUSTNMBR = 'LINDEN1412'" 'Removed LOM 31/07/2020
    'qsql = qsql & " OR CUSTNMBR = 'DR4DEV0031'" 'Removed LOM 23/10/2020
    qsql = qsql & " OR CUSTNMBR = 'GRANGE0230'"
    qsql = qsql & " OR CUSTNMBR = 'GALLIF0829')"
    Else
        If Trim(gstrEDIGroupCode) = "CAREYP0001" Then
        qsql = qsql & " WHERE (CPRCSTNM = 'CAREYP0001'"
        qsql = qsql & " OR CPRCSTNM = 'MAXPLA0001')"
        Else
            If Trim(gstrEDIGroupCode) = "GLADED0001" Then
            qsql = qsql & " WHERE (CPRCSTNM = 'GLADED0301'"
            qsql = qsql & " OR CPRCSTNM = 'GLADED0901'"
            qsql = qsql & " OR CPRCSTNM = 'BETTHO0601')"
            Else
                If Trim(gstrEDIGroupCode) = "KIERGR0001" Then
                qsql = qsql & " WHERE (CPRCSTNM = 'KIERGR0001'"
                'qsql = qsql & " OR CPRCSTNM = 'KIERLI0001'"
                qsql = qsql & " OR CPRCSTNM = 'KIERRE0231'"
                qsql = qsql & " OR CPRCSTNM = 'KIERSU0001')"
                Else
                    If Trim(gstrEDIGroupCode) = "SISKJO0001" Then
                    qsql = qsql & " WHERE (CPRCSTNM = 'SISKJO0122'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0012'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0014'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0015'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0152'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0036'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0118')"
                    Else
                        If Trim(gstrEDIGroupCode) = "MURPHY0001" Then
                        qsql = qsql & " WHERE (CPRCSTNM = 'MURPHY0022'"
                        qsql = qsql & " OR CPRCSTNM = 'MURPHY0136')"
                        Else
                            If Trim(gstrEDIGroupCode) = "MORGAN0001" Then
                            qsql = qsql & " WHERE (CPRCSTNM = 'MORGAN1322'"
                            qsql = qsql & " OR CPRCSTNM = 'MORGAN1336')"
                            Else
                                If Trim(gstrEDIGroupCode) = "DENBUR0001" Then
                                qsql = qsql & " WHERE (CPRCSTNM = 'DENBUR0001'"
                                qsql = qsql & " OR (CPRCSTNM = 'DENBUR0031')"
                                Else
                                    If Trim(gstrEDIGroupCode) = "GRANTS0001" Then
                                    qsql = qsql & " WHERE (CPRCSTNM = 'GRANTS0027'"
                                    qsql = qsql & " OR (CPRCSTNM = 'GRANTS0127')"
                                    Else
                                        qsql = qsql & " WHERE CPRCSTNM = '" & gstrEDIGroupCode & "'"
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
End If
    qsql = qsql & " AND CUSTNMBR = '" & Trim(rsSiHead!customer) & "'"
Else
    qsql = qsql & " WHERE CUSTNMBR = '" & Trim(rsSiHead!customer) & "'"
End If

rsCheckCustomer.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsCheckCustomer.EOF And rsCheckCustomer.BOF Then
MsgBox "MAJOR CUSTOMER ERROR!" & Chr(10) & Chr(10) & "Ignoring " & Trim(rsSiHead!TMInvoiceNo), vbCritical, "Please note...."
Exit Sub
End If
'CHECK CUSTOMER - END ####################################################################################################################################################################



Call InvoicePrint(Trim(rsSiHead!TMInvoiceNo), 0, True)

' set printed flag

rsSiHead.Edit
rsSiHead!printed = 1
rsSiHead.Update

Next i

Printer.EndDoc

End Sub

Private Sub Form_Load()
On Error GoTo error_handler

Dim outputFile As String

' Populate rsSiHead with unprinted invoices for this customer

' Invoices with a zero value are ignored. May have been entered just
' to get a haulage BP thru etc

Screen.MousePointer = 11
DoEvents

qsql = "SELECT * FROM dbo_sihead, RM00101"
qsql = qsql & " WHERE dbo_sihead.customer = RM00101.CUSTNMBR"
If Trim(gstrEDIGroupCode) = gconstAsterisk Then
qsql = qsql & " AND CUSTNMBR LIKE '" & gstrEDICustomerCode & "'"
Else
    If Trim(gstrEDIGroupCode) = "GALLIF0001" Then 'This section needs to be updated in createXMLInvoice routine
    qsql = qsql & " AND (CPRCSTNM = 'GALLIF0001'"
    qsql = qsql & " OR CPRCSTNM = 'GALLIF0011'"
    'qsql = qsql & " OR CPRCSTNM = 'GALLIF0101'" Removed LOM 23/10/2020
    qsql = qsql & " OR CPRCSTNM = 'LINDEN0001'"
    qsql = qsql & " OR CPRCSTNM = 'LINDEN0701'"
    'qsql = qsql & " OR CPRCSTNM = 'EVOLUT0001'"
    'qsql = qsql & " OR CPRCSTNM = 'WESTBR0001'"
    'qsql = qsql & " OR customer = 'LINDEN1331'"
    'qsql = qsql & " OR customer = 'LINDEN0031'"
    'qsql = qsql & " OR customer = 'LINDEN0937'"
    'qsql = qsql & " OR customer = 'LINDEN1412'" Removed LOM 31/07/2020
    'qsql = qsql & " OR customer = 'DR4DEV0031'" Removed LOM 23/10/2020
    'qsql = qsql & " OR customer = 'GATESH0115'" Removed LOM 23/10/2020
    'qsql = qsql & " OR customer = 'EUROPA0021'" Removed LOM 23/10/2020
    qsql = qsql & " OR customer = 'GRANGE0230'"
    qsql = qsql & " OR customer = 'GALLIF0829')"
    Else
        If Trim(gstrEDIGroupCode) = "CAREYP0001" Then
        qsql = qsql & " AND (CPRCSTNM = 'CAREYP0001'"
        qsql = qsql & " OR CPRCSTNM = 'MAXPLA0001')"
        Else
            If Trim(gstrEDIGroupCode) = "GLADED0001" Then
            qsql = qsql & " AND (CPRCSTNM = 'GLADED0001'"
            qsql = qsql & " OR CPRCSTNM = 'GLADED0301'"
            qsql = qsql & " OR CPRCSTNM = 'GLADED0901'"
            qsql = qsql & " OR CPRCSTNM = 'BETTHO0601')"
            Else
                If Trim(gstrEDIGroupCode) = "KIERGR0001" Then
                qsql = qsql & " AND (CPRCSTNM = 'KIERGR0001'"
                'qsql = qsql & " OR CPRCSTNM = 'KIERLI0001'"
                qsql = qsql & " OR CPRCSTNM = 'KIERRE0231'"
                qsql = qsql & " OR CPRCSTNM = 'KIERSU0001')"
                Else
                    If Trim(gstrEDIGroupCode) = "SISKJO0001" Then
                    qsql = qsql & " AND (CPRCSTNM = 'SISKJO0001'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0122'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0012'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0014'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0015'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0152'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0036'"
                    qsql = qsql & " OR CPRCSTNM = 'SISKJO0118')"
                    Else
                        If Trim(gstrEDIGroupCode) = "MORGAN0001" Then
                        qsql = qsql & " AND (CPRCSTNM = 'MORGAN0001'"
                        qsql = qsql & " OR CPRCSTNM = 'MORGAN1322'"
                        qsql = qsql & " OR CPRCSTNM = 'MORGAN1336')"
                        Else
                            If Trim(gstrEDIGroupCode) = "DENBUR0001" Then
                            qsql = qsql & " AND (CPRCSTNM = 'DENBUR0001'"
                            qsql = qsql & " OR CPRCSTNM = 'DENBUR0031')"
                            Else
                                If Trim(gstrEDIGroupCode) = "GRANTS0001" Then
                                qsql = qsql & " AND (CPRCSTNM = 'GRANTS0001'"
                                qsql = qsql & " OR CPRCSTNM = 'GRANTS0027'"
                                qsql = qsql & " OR CPRCSTNM = 'GRANTS0127')"
                                Else
                                    If Trim(gstrEDIGroupCode) = "MCLAUG0001" Then
                                    qsql = qsql & " AND (CPRCSTNM = 'MCLAUG0001'"
                                    qsql = qsql & " OR CPRCSTNM = 'MCLAUG0312'"
                                    qsql = qsql & " OR CPRCSTNM = 'MCLAUG0322'"
                                    qsql = qsql & " OR CPRCSTNM = 'MCLAUG0325'"
                                    qsql = qsql & " OR CPRCSTNM = 'MCLAUG0329'"
                                    qsql = qsql & " OR CPRCSTNM = 'MCLAUG0336'"
                                    qsql = qsql & " OR CPRCSTNM = 'MCLAUGH0347')"
                                    Else
                                        qsql = qsql & " AND CPRCSTNM = '" & gstrEDIGroupCode & "'"
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    End If
End If

'SEJ_EDI
'MM/DD/YYYY
'If gstrEDIGroupCode = "LOVELL0601" Then qsql = qsql & " AND TMInvoiceNo = '4495734'"
If gstrEDIGroupCode = "LOVELL0601" Then qsql = qsql & " AND TMInvoiceDate > #12/09/2014#"
If gstrEDIGroupCode = "KEEPMO0001" Then qsql = qsql & " AND TMInvoiceDate > #08/11/2016#"

'Bewley have gone back to PDF during COVID-19
'Re-enabled on 01/10/2020 as per Bewley/Mandy Davis
'Removed again on 13/04/2021 as per Bewley/Mandy Davis
'If gstrEDIGroupCode = "BEWLEY0001" Then qsql = qsql & " AND TMInvoiceDate > #10/01/2020#"
'If gstrEDIGroupCode = "BEWLEY0001" Then qsql = qsql & " AND TMInvoiceDate > #08/12/2018#"

If gstrEDIGroupCode = "BELLWA0201" Then qsql = qsql & " AND TMInvoiceDate > #06/06/2016#"
If gstrEDIGroupCode = "GALLIF0001" Then qsql = qsql & " AND TMInvoiceDate > #08/31/2017#"
If gstrEDIGroupCode = "WILLMO0102" Then qsql = qsql & " AND TMInvoiceDate > #10/08/2016#"
If gstrEDIGroupCode = "NORTHM0001" Then qsql = qsql & " AND TMInvoiceDate > #04/24/2017#"
If gstrEDIGroupCode = "GLADED0001" Then qsql = qsql & " AND TMInvoiceDate > #09/01/2018#"


'If gstrEDIGroupCode = "INTEGR0401" Then
'qsql = qsql & " AND TMInvoiceDate > #09/19/2021#"
'qsql = qsql & " AND TMInvoiceDate < #09/21/2021#"
'End If
If gstrEDIGroupCode = "VINCIC0001" Then qsql = qsql & " AND TMInvoiceDate > #11/01/2021#"
If gstrEDIGroupCode = "INTEGR0401" Then qsql = qsql & " AND TMInvoiceDate > #11/01/2021#"

If gstrEDIGroupCode = "BLOORJ0001" Then qsql = qsql & " AND TMInvoiceDate > #02/15/2022#"
If gstrEDIGroupCode = "MCCART1801" Then qsql = qsql & " AND TMInvoiceDate > #06/21/2022#"
If gstrEDIGroupCode = "SISKJO0001" Then qsql = qsql & " AND TMInvoiceDate > #03/31/2023#"
If gstrEDIGroupCode = "MURPHY0001" Then qsql = qsql & " AND TMInvoiceDate >= #04/30/2023#"
If gstrEDIGroupCode = "MORGAN0001" Then qsql = qsql & " AND TMInvoiceDate > #05/15/2023#"
If gstrEDIGroupCode = "DENBUR0001" Then qsql = qsql & " AND TMInvoiceDate > #07/26/2023#"
If gstrEDIGroupCode = "GRANTS0001" Then qsql = qsql & " AND TMInvoiceDate > #03/28/2024#"
If gstrEDIGroupCode = "THOMAS0015" Then qsql = qsql & " AND TMInvoiceDate > #25/07/2024#"

'TESTING
If gstrEDIGroupCode = "CAREYP0001" Then
qsql = qsql & " AND TMInvoiceDate > #04/06/2018#"
qsql = qsql & " AND TMInvoiceDate < #04/10/2018#"
End If

If gstrEDIGroupCode = "CALAGR0001" Then qsql = qsql & " AND TMInvoiceDate >= #09/02/2022#"

If gstrEDIGroupCode = "MCLAUG0001" Then qsql = qsql & " AND TMInvoiceDate >= #12/10/2023#"

If gstrEDIGroupCode = "BALFOU0001" Then
qsql = qsql & " AND TMInvoiceDate > #05/15/2017#"
'This account is to be excluded as it is Balfours Euro account and is manually sent via email to tina.kennerk@balfourbeatty.com - ticket 12087
qsql = qsql & " AND CUSTNMBR <> 'BALFOU0842'"
End If

If gstrEDIGroupCode = "KIERGR0001" Then qsql = qsql & " AND TMInvoiceDate > #02/12/2021#"

qsql = qsql & " AND Printed = 0"
qsql = qsql & " AND val(GrossValue) <> 0"
qsql = qsql & " ORDER BY TMInvoiceNo"
'Debug.Print qsql
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
If rsSiHead.EOF Or rsSiHead.BOF Then
    MsgBox "There are no invoices to send", vbOKOnly, "EDI Customers"
    Screen.MousePointer = 1
    cmdProceed.Enabled = False
    DoEvents
    Exit Sub
End If

rsSiHead.MoveLast
'MsgBox rsSiHead.RecordCount
rsSiHead.MoveFirst


' 10/12/2004 - display invoices in drop-down
' anything that could fail such as invalid unit of measure to be checked here before invoice is displayed

lstInvoice.Visible = True
lstInvoice.Clear
Do Until rsSiHead.EOF
    Call getInvoiceDetailLines(rsSiHead!TMInvoiceNo)
    If Not OK Then
        MsgBox "Please ask IT to investigate", , "Invoice with no lines " & rsSiHead!TMInvoiceNo
        Exit Sub
    End If
    rsSiDet.MoveFirst
    Do Until rsSiDet.EOF
        If SetBASDAPer(rsSiDet!Per) = "" Then
            MsgBox "Please ask IT to check UOFM = " & Trim(rsSiDet!Per), , "Invoice " & Trim(rsSiHead!TMInvoiceNo) & " is being skipped"
            GoTo next_header
        End If
        rsSiDet.MoveNext
    Loop
    
    ' invoice OK, display in list box
    
    gstrWork = Trim(rsSiHead!TMInvoiceNo) ' & " " & Trim(rsSiHead!TMInvoiceDate)
    lstInvoice.AddItem gstrWork
next_header:
    rsSiHead.MoveNext
Loop

If lstInvoice.ListCount = 0 Then cmdProceed.Enabled = False

Screen.MousePointer = 1
DoEvents

Exit Sub

error_handler:

If ERR = 52 Then
    'MsgBox "User cannot see file " & outputFile, , "Program aborting"
    Exit Sub
End If
  
MsgBox Error(ERR), , "Error " & ERR

End Sub


Private Sub lstInvoice_Click()
lstInvoice.RemoveItem (lstInvoice.ListIndex)
End Sub


