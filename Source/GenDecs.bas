Attribute VB_Name = "GENDeclarations"
Option Explicit

Public Sub Arrow()

' eggtimer

Screen.MousePointer = 1
DoEvents
End Sub

Public Sub BPInvoiceChecks(Supplier As String, SupplierInvoice As String, invoiceDate As String, duedate As String, netValue As String, TaxValue As String, GrossValue As String, VATCode As String, VATrate As String, FailReason As Integer)

' check all basic fields from BP invoice Headers
' also sets InvoiceDate to gdtmTaxDate so it is in an open period

' Used by Agent Invoice etc

FailReason = 0

If Trim(Supplier) = "" Then
    MsgBox "Please identify the supplier", vbOKOnly, "Required data"
    FailReason = 1
    Exit Sub
End If

Call getSupplier(Supplier)
If Not OK Then
    MsgBox Supplier, , "Cannot find supplier"
    FailReason = 2
    Exit Sub
End If
    
If Trim(SupplierInvoice) = "" Then
    MsgBox "Please enter the supplier's invoice number", vbOKOnly, "Required data"
    FailReason = 3
    Exit Sub
End If
    
If Trim(invoiceDate) = "" Or (Not IsDate(invoiceDate)) Then
    MsgBox "The invoice date is not a valid date", vbOKOnly, "Bad data"
    FailReason = 4
    Exit Sub
End If
    
If Trim(duedate) = "" Or (Not IsDate(duedate)) Then
    MsgBox "Please enter the invoice due date", vbOKOnly, "Required data"
    FailReason = 5
    Exit Sub
End If

If Not IsNumeric(netValue) Then
    MsgBox "Please enter a figure for Nett Value", vbOKOnly, "Required data"
    FailReason = 6
    Exit Sub
End If

If Not IsNumeric(TaxValue) Then
    MsgBox "Please enter a figure for VAT Value", vbOKOnly, "Required data"
    FailReason = 7
    Exit Sub
End If

If Not IsNumeric(GrossValue) Then
    MsgBox "Please enter a figure for Gross Value", vbOKOnly, "Required data"
    FailReason = 8
    Exit Sub
End If

If CCur(netValue) + CCur(TaxValue) <> CCur(GrossValue) Then
    MsgBox "The supplier's net plus tax values do not equal the gross value entered. The transaction cannot be saved like this.", vbOKOnly, "Bad Data"
    FailReason = 9
    Exit Sub
End If

gdtmTaxDate = CDate(Format(invoiceDate, gconstDDMMYYYY))
If gdtmTaxDate > PLEndDate Then
        MsgBox "The invoice date must be between " + Str(PLStartDate) + " and " + Str(PLEndDate), vbOKOnly, "Invalid Invoice Date"
        FailReason = 10
        Exit Sub
End If
    
If gdtmTaxDate < PLStartDate Then
        If MsgBox("This old invoice date will be set to " + Str(PLStartDate) + ", OK?", vbYesNo, "Invalid Date") = vbYes Then
            gdtmTaxDate = PLStartDate
        Else
            FailReason = 11
            Exit Sub
        End If
End If

' check VAT code is valid
If Not VATCodeIsValid(VATCode, "PM") Then
    MsgBox VATCode, , "Invalid VAT Code"
    FailReason = 12
    Exit Sub
End If

' check selected VAT rate matches values on supplier invoice
If Not VATRateIsReasonable(CCur(netValue), CCur(TaxValue), CCur(VATrate)) Then
    MsgBox "Save aborted", , "VAT rate looks wrong"
    FailReason = 13
    Exit Sub
End If

End Sub

'
Public Function BranchNumber(OrderNumber) As String

' returns a 2 digit branch number for this order number

For i = 1 To UBound(branchLetters_array)
    If Trim(branchLetters_array(i)) = Left(OrderNumber, 2) Then
        BranchNumber = branchNumbers_array(i)
        
        If UCase(Left(Trim(OrderNumber), 2)) = "WN" And BranchNumber = 28 Then
        BranchNumber = 30
        End If
        
        Exit Function
    End If
Next i

End Function

Public Function CountryOfOrigin(country, Supplier, works)

' this routine

CountryOfOrigin = "UNITED KINGDOM"

If Trim(Supplier) = "HOEBEE0001" And Trim(works) = "WILLEBROEK" Then CountryOfOrigin = "BELGIUM"
If Trim(Supplier) = "GENORM1000" And Trim(works) = "SCHOPPEN/AMEL " Then CountryOfOrigin = "BELGIUM"
If Trim(Supplier) = "VANHUE0001" And Trim(works) = "BEERNEM" Then CountryOfOrigin = "BELGIUM"

If Trim(Supplier) = "IBANDR0001" And Trim(works) = "DENMARK" Then CountryOfOrigin = "DENMARK"

If Trim(Supplier) = "ROCAMA0001" And Trim(works) = "FRANCE" Then CountryOfOrigin = "FRANCE"
If Trim(Supplier) = "WOESTE0001" And Trim(works) = "NIEURLET" Then CountryOfOrigin = "FRANCE"

If Trim(Supplier) = "DAASBA0001" And Trim(works) = "ZEDDAM" Then CountryOfOrigin = "NETHERLANDS"
If Trim(Supplier) = "ROCKWO0001" And Trim(works) = "ROERMOND" Then CountryOfOrigin = "NETHERLANDS"

If Trim(Supplier) = "ECOPIE0001" And Trim(works) = "CASTELLON" Then CountryOfOrigin = "SPAIN"
If Trim(Supplier) = "ECOPIE0001" And Trim(works) = "LOECHES" Then CountryOfOrigin = "SPAIN"

End Function

Public Function CommodityCode(Supplier As String)

' sets a commodity code depending on the supplier name

Select Case Trim(Supplier)
Case "GENORM1000"
    CommodityCode = "68109190" ' Cladding
Case Else
    CommodityCode = "68101190" ' default to bricks
End Select

End Function

Public Function ConvertBranchNumbersToLetters(WhatBook As String) As String

'Dim SQLBranch As String
'Dim rsBranch As Recordset

' converts a branch number to branch letters
' would be better done in an array
Call getBranch(WhatBook)
'SQLBranch = "SELECT * FROM dbo_branchNEW WHERE branchcd = '" & WhatBook & "'"
'Set rsBranch = dbCM.OpenRecordset(SQLBranch, dbOpenSnapshot)
'If rsBranch.BOF And rsBranch.EOF Then Exit Function

If OK = False Then Exit Function

'rsBranch.MoveLast
rsBranch.MoveFirst
ConvertBranchNumbersToLetters = rsBranch!tmbranchletters

End Function '
Public Function convertEANcode(Supplier As String, TMOrderno As String, EANCode As String, analysiscode As String)

' this function returns the TM product code and analysiscode for EANCode
' if EANCode doesnt exist gconstEmptyString is returned

convertEANcode = gconstEmptyString
analysiscode = gconstEmptyString

' some suppliers use EAN codes for Shrink Wrapping etc
' keep them in here so we dont confuse with real bricks

'HAULAGE CODES
Select Case Trim(Supplier)
    Case "FORTER0001"
        Select Case Trim(EANCode)
            Case "0", "1111111111116" ' Pallets
                analysiscode = "ZPALLETS"
                Exit Function
            Case "5050246008310", "5050246000314", "5050246000710", "5050246004411", "5050246007610", "5050246000116" ' Additional Haulage
                analysiscode = "HB"
                Exit Function
            Case "5050246003315" ' Rigid load charge
                analysiscode = "HB"
                Exit Function
            Case "5050246777773" ' Shrink Wrapping
                analysiscode = "ZPACKING"
                Exit Function
            End Select
    Case Else
End Select

' not a suppliers special code so look for a real brick record

qsql = "SELECT * FROM dbo_Bricks"

qsql = qsql & " WHERE (EANCode = '" & Trim(EANCode) & "'"
qsql = qsql & " OR SupplierRef = '" & Trim(EANCode) & "'"
qsql = qsql & " OR SupplierRef2 = '" & Trim(EANCode) & "'"
qsql = qsql & " OR SupplierRef3 = '" & Trim(EANCode) & "')"


'qsql = qsql & " WHERE EANCode = '" & EANCode & "'"



Set rsBrick = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsBrick.BOF And rsBrick.EOF Then Exit Function

' some suppliers may use the same EAN code for bricks at different works so EAN is in our bricks table twice

With rsBrick
    .MoveLast
    If .RecordCount = 1 Then GoTo got_im ' only 1 brick record found
    
    ' this EAN code occurs at more than 1 works so look at each brick rceord in turn
    ' to see if it is on our order
    
    .MoveFirst ' first brick record
    
    ' get all sop lines on the order into rsSopLine
    Call getOrderLines(TMOrderno)
    If Not OK Then Exit Function
    
    If Trim(EANCode) = "" And Trim(llun(rsSopLine!prodcode)) = "" Then
    Exit Function
    Else
        convertEANcode = Trim(rsSopLine!prodcode)
        analysiscode = Trim(rsSopLine!analysiscode)
        Exit Function
    End If
    
    Do Until rsBrick.EOF
    
        ' search thru sop-lines looking for this brick code
        rsSopLine.MoveFirst
        Do Until rsSopLine.EOF
            If Trim(rsBrick!TMREF) = Trim(rsSopLine!prodcode) Then GoTo got_im
            rsSopLine.MoveNext
        Loop
    
        ' no match found in sop_lines for this brick , try the next brick
        
        .MoveNext
    Loop
    
    ' none of the brick codes for this EAN number have been found on the order
    
    Exit Function
End With

got_im:
convertEANcode = Trim(rsBrick!TMREF)
analysiscode = Trim(rsBrick!Analysis)
End Function
Public Function convertOrderNumber(oldOrder) As String

' needs to be updated when a branch is amalgamated with another as supplier will continue
' to send the old order numbers

' Aug 07 NE orders became ND

'convertOrderNumber = "XX" & Mid(oldOrder, 3)
'Exit Function

convertOrderNumber = oldOrder

'07/04/2009 - NE BECAME A BRANCH AGAIN SO NO NEED TO CONVERT.
'Select Case Left(oldOrder, 2)
'Case "NE"
'    convertOrderNumber = "ND" & Mid(oldOrder, 3)
'End Select

End Function

'
Public Function convertSupplierProductCode(Supplier As String, TMOrderno As String, supplierProductCode As String, supplierProdcutDescription As String, analysiscode As String)

' this function returns the TM product code for supplierProductCodee or null string
' it also sets stranalysiscode

Supplier = Trim(Supplier)
TMOrderno = Trim(TMOrderno)
supplierProductCode = Trim(supplierProductCode)
supplierProdcutDescription = Trim(supplierProdcutDescription)
DoEvents

convertSupplierProductCode = gconstEmptyString
analysiscode = gconstEmptyString
DoEvents

' some suppliers use product codes for Shrink Wrapping etc
' keep them in here so we dont confuse with real bricks

'EDI HAULAGE
Select Case Trim(Supplier)
    Case "IBSTOC0001" 'IBSTOCK HAULAGE CODES #################################################################################################################################################
        Select Case Left(supplierProductCode, 2)
            Case "CA" ' Carriage
                analysiscode = "HB"
                Exit Function
            Case "PL", "SL" ' Part/Small Load
                analysiscode = "HB"
                Exit Function
            Case "RC" ' Rigid Charge
                analysiscode = "HB"
                Exit Function
            Case "SC" ' Special Charge"
                analysiscode = "ZSUNDRY"
                Exit Function
            Case "DB" ' Drawbar
                analysiscode = "HB"
                Exit Function
            Case "ZS" ' Energy Surcharge
                analysiscode = "ZSURCHARGE"
                Exit Function
            Case Else
                If Trim(UCase(supplierProdcutDescription)) = gconstEmptyString _
                Or Trim(UCase(supplierProdcutDescription)) = "SHRINKWRAPPING" _
                Or UCase(Left(Trim(UCase(supplierProductCode)), 6)) = "SHRINK" _
                Or Trim(UCase(supplierProdcutDescription)) = "BAGGING" _
                Or Left(Trim(UCase(supplierProdcutDescription)), 13) = "PALLETISATION" _
                Or Left(Trim(UCase(supplierProdcutDescription)), 6) = "SHRPAL" Then
                analysiscode = "ZPACKING"
                Exit Function
                End If
                
                If UCase(Left(Trim(UCase(supplierProductCode)), 6)) = "PALLET" Then
                analysiscode = "ZPALLETS"
                Exit Function
                End If
        
                If Mid(supplierProductCode, 4, 2) = "96" Then ' Pinhoe
                analysiscode = "ZCUT&STICK"
                Exit Function
                End If
                
                If UCase(Left(Trim(UCase(supplierProductCode)), 5)) = "SPLIT" _
                Or UCase(Left(Trim(UCase(supplierProductCode)), 5)) = "SPBIR" _
                Or UCase(Left(Trim(UCase(supplierProductCode)), 5)) = "SPATL" _
                Or UCase(Left(Trim(UCase(supplierProductCode)), 5)) = "SPLAY" _
                Or UCase(Left(Trim(UCase(supplierProductCode)), 5)) = "DVTHR" _
                Or UCase(Left(Trim(UCase(supplierProductCode)), 5)) = "DVCHE" _
                Or UCase(Left(Trim(UCase(supplierProductCode)), 5)) = "WTTHR" _
                Or UCase(Left(Trim(UCase(supplierProductCode)), 5)) = "WTASH" Then
                analysiscode = "HB"
                Exit Function
                End If
                
                ' ignore sufix and prefix to get real numeric code
        
                ' Prefix A = 65mm
                ' Prefix C = 73mm
                ' Prefix G = Cut & Bonded
                ' Prefix H = Manufactured Special
                
                ' Suffix A = best
                ' Suffix L = offshade
                ' Suffix N = non-best
                      
                Call getBrickBYSupplierCode(Trim(supplierProductCode))
                'Some bricks have 2 codes so check the second code!
                If Not OK Then Call getBrickBYSupplierCode2(supplierProductCode)
                If Not OK Then Call getBrickBYSupplierCode3(supplierProductCode)
                If Not OK Then Exit Function
            End Select
    Case "NAYLOR0001"
        Exit Function
    Case "WIENER0001" 'WIENERBERGER HAULAGE CODES ############################################################################################################################################
        'Wienerberger supplierProductCode has been trimmed to first 18 characters in Tercanodestore
        'Printer.Print supplierProductCode
        'Printer.EndDoc
        
        supplierProductCode = Right(Trim(supplierProductCode), 15)
        DoEvents
        
        Select Case supplierProductCode
            Case "0" ' Pallets
                analysiscode = "ZPALLETS"
                Exit Function
            Case "000000000000240101", "000000000240101" ' Part Load
                analysiscode = "HB"
                Exit Function
            Case "000000000000240102", "000000000240102" ' Waiting Time / Redirection Charge
                analysiscode = "HB"
                Exit Function
            Case "000000000000240106", "000000000240106" ' Moffat Vehicle Charge
                analysiscode = "HB"
                Exit Function
            Case "000000024051165" ' Haulage
                analysiscode = "HB"
                Exit Function
            Case "000000022090043" ' Small Pallets
                analysiscode = "ZPALLETS"
                Exit Function
            Case "000000022090010" ' Big Pallets
                analysiscode = "ZPALLETS"
                Exit Function
            Case "000000000220123" ' Extra Safety Strapping
                analysiscode = "ZPACKING"
                Exit Function
            Case Else ' proper brick code
                Call getBrickBYSupplierCode(supplierProductCode)
                'Some bricks have 2 codes so check the second code!
                If Not OK Then Call getBrickBYSupplierCode2(supplierProductCode)
                If Not OK Then Call getBrickBYSupplierCode3(supplierProductCode)
                If Not OK Then Exit Function
            End Select
    Case "TAYLOR0001"
        Call getBrickBYSupplierCode(supplierProductCode)
        If Not OK Then Exit Function
    Case "FORTER0001" 'FORTERRA HAULAGE CODES ################################################################################################################################################
        Select Case supplierProductCode
            Case "5050246008310", "5050246000314", "5050246000710", "5050246004411", "5050246007610", "5050246000116"
                analysiscode = "HB"
            Case "1111111111116"
                analysiscode = "ZPALLETS"
                Exit Function
            End Select
    Case "MICHEL0001" 'MICHELMERSH HAULAGE CODES #############################################################################################################################################
        Select Case supplierProductCode
            Case "SC-9010-HAUL-XX-X-XX" 'Haulage
                analysiscode = "HB"
                Exit Function
            Case "SC-9027-SHRI-XX-X-1F" 'Shrinkwrapping
                analysiscode = "ZPACKING"
                Exit Function
            Case "SC-9004-PART-XX-X-XX", "SC-9004-REDM-XX-X-XX", "SC-9004-PART-XX-X-8B" 'Part Load
                analysiscode = "HB"
                Exit Function
            Case "SC-9003-PALL-XX-X-XX", "SC-9003-PALL-XX-X-8B" 'Pallets
                analysiscode = "ZPALLETS"
                Exit Function
            Case "SC-9018-WAIT-XX-X-XX" 'Waiting charge
                analysiscode = "HB"
                Exit Function
            Case "SC-9001-MISC-XX-X-XX" 'Miscellaneous
                analysiscode = "HB"
                Exit Function
            Case "SC-9019-RETU-XX-X-XX" 'Return haulage charge
                analysiscode = "HB"
                Exit Function
            Case "SC-9006-RIGI-XX-X-XX" 'Rigid vehicle charge
                analysiscode = "HB"
                Exit Function
            Case Else 'Proper brick code
                'If Trim(supplierProductCode) = "" Then Exit Function
                Call getBrickBYSupplierCode(supplierProductCode)
                'Some bricks have 2 codes so check the second code!
                If Not OK Then Call getBrickBYSupplierCode2(supplierProductCode)
                If Not OK Then Call getBrickBYSupplierCode3(supplierProductCode)
                If Not OK Then Exit Function
            End Select
    Case "FORTIC0001", "KEVING0001", "PDBRIC0001", "VOBSTE0001", "MARSHA0001"
        Exit Function
    Case Else
End Select

' some suppliers may use the same product code for bricks at different works so it is in our bricks table twice
' particularly true for Wienerberger imports which are held at docks

With rsBrick
    .MoveLast
    If .RecordCount = 1 Then GoTo got_im ' only 1 works supplies this brick
    
    ' this product code occurs at more than 1 works so look at each brick record in turn
    ' to see if it is on our order
    
    .MoveFirst ' first brick record
    
    ' get all sop lines on the order into rsSopLine
    Call getOrderLines(TMOrderno)
    If Not OK Then Exit Function
    
    ' rsbricks contains all brick records with this product/EAN code
    ' process each brick record
    ' try to find a sop_line on this order with a TMproductcode matching Tmproductcode on the brick record
    
    Do Until rsBrick.EOF
    
        ' search thru sop-lines looking for this brick code
        rsSopLine.MoveFirst
        Do Until rsSopLine.EOF
            If Trim(rsBrick!TMREF) = Trim(rsSopLine!prodcode) Then GoTo got_im
            rsSopLine.MoveNext
        Loop
    
        ' no match found in sop_lines for this brick , try the next brick
        
        .MoveNext ' next brick record
    Loop
    
    ' none of the brick codes for this EAN number have been found on the order
    
    Exit Function
End With

got_im:
convertSupplierProductCode = Trim(rsBrick!TMREF)

End Function
Public Sub courier(howbig As Integer)
Dim ix As Integer
For ix = 0 To Printer.FontCount - 1
 If Printer.Fonts(ix) = "Courier New" Then
  Printer.FontName = Printer.Fonts(ix)
  GoTo f_u_ok
 End If
Next ix
For ix = 0 To Printer.FontCount - 1
 If Printer.Fonts(ix) = "Courier (W1)" Then
  Printer.FontName = Printer.Fonts(ix)
  GoTo f_u_ok
 End If
Next ix
For ix = 0 To Printer.FontCount - 1
 If Printer.Fonts(ix) = "Courier" Then
  Printer.FontName = Printer.Fonts(ix)
  GoTo f_u_ok
 End If
Next ix

MsgBox "No courier font available"

f_u_ok:
Printer.FontSize = howbig
End Sub '
Public Sub createAgentBPExpected(Agent As String, InvDate As Date, DelDate As Date, InvoiceNo As String, Advice As String, orderNo As String, Line As Integer, Rev As String, coff_no As Long, COFF_Suffix As Integer, seqno As Integer, customer As String, Supplier As String, prodcode, sizeshape, analcode, Desc1, Desc2, Desc3, SPGBP As Currency, SPordercurncyID As Currency, SPEUR As Currency, Per, qty As Currency, TheoBPVal As Currency, AgentGBP As Currency, AgentCurncyID, AgentEUR As Currency, AgentPer, AgentLineValGBP As Currency, SPLineValGBP As Currency, SPLineValCurncy As Currency, SPLineValEUR As Currency, SPdisc As Currency, SPDiscValGBP As Currency, SPDiscValCurncy As Currency, spDiscValEUR As Currency, spCurncyID, Goodsmoved As Boolean, DorE, Plot, LiftStage, BuyersOrder, Salesp1, Salesp2, Salesp3, TMSpecifier, shipmthd, OriginCountry, VehicleType, Salessplit As Integer, Salessplit2 As Integer, CreatdBy As String, Yard As Boolean)

' create a BP expected record for agent or License fee
' could create 2 records for each line, 1 with Agent = License Supplier, 2 = True commission Agent

TSQL = "INSERT INTO BPExpectedFromAgent ("
TSQL = TSQL & "tminvoicedate,deliverydate,Branch,Schedule,AgentInvoiceNo,TMInvoiceNo,"
TSQL = TSQL & "AdviceNote,OrderNo,Line,Rev,Coff_No,"
TSQL = TSQL & "Coff_Suffix,Seqno,Customer,Supplier,"
TSQL = TSQL & "TMBrickYard,Prodcode,SizeShape,AnalysisCode,Desc1,"
TSQL = TSQL & "Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEUR,"
TSQL = TSQL & "Per,Qty,BPTheoLinevalGBP,"
TSQL = TSQL & "Agent,AgentGBP,AgentCurncyID,AgentEUR,AgentPer,AgentLineValGBP,"
TSQL = TSQL & "SPLinevalGBP,SPLinevalCurn,"
TSQL = TSQL & "SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,"
TSQL = TSQL & "SPCurrency,GoodsMoved,DorE,Plot,LiftStage,"
TSQL = TSQL & "BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,"
TSQL = TSQL & "ShipMthd,OriginCountry,VehicleType,CreatdDt,CreatdBy,"
TSQL = TSQL & "ModifDt,ModifBy,salessplit,salessplit2,DateScheduleProduced,AgentInvoiceDate) VALUES ("

TSQL = TSQL & "'" & Format(InvDate, gconstDDMMYYYY) & "',"
TSQL = TSQL & "'" & Format(DelDate, gconstDDMMYYYY) & "',"
'TSQL = TSQL & "'99',"
TSQL = TSQL & "'" & Trim(gstrBranchNumber) & "',"
TSQL = TSQL & "'0',"                                                     ' Schedule = "0"
TSQL = TSQL & "'0',"                                                     ' AgentInvoiceNo = "0"
TSQL = TSQL & "'" & Trim(InvoiceNo) & "',"

TSQL = TSQL & "'" & Trim(Advice) & "',"
TSQL = TSQL & "'" & Trim(orderNo) & "',"
TSQL = TSQL & Str(Line) & ","
TSQL = TSQL & "'" & Trim(Rev) & "',"
TSQL = TSQL & Str(coff_no) & ","

TSQL = TSQL & Str(COFF_Suffix) & ","
TSQL = TSQL & Str(seqno) & ","
TSQL = TSQL & "'" & Trim(customer) & "',"
TSQL = TSQL & "'" & Trim(Supplier) & "',"
'TSQL = TSQL & "'" & Trim(works) & "',"
            
If Yard Then
    TSQL = TSQL & "-1,"
Else
    TSQL = TSQL & "0,"                                                      ' TMBrickYard
End If

TSQL = TSQL & "'" & Trim(prodcode) & "',"
TSQL = TSQL & "'" & Trim(sizeshape) & "',"
TSQL = TSQL & "'" & Trim(analcode) & "',"
TSQL = TSQL & "'" & Trim(Desc1) & "',"

TSQL = TSQL & "'" & Trim(Desc2) & "',"
TSQL = TSQL & "'" & Trim(Desc3) & "',"
TSQL = TSQL & Str(SPGBP) & ","
TSQL = TSQL & Str(SPordercurncyID) & ","
TSQL = TSQL & Str(SPEUR) & ","
            
TSQL = TSQL & "'" & Trim(Per) & "',"
TSQL = TSQL & Str(qty) & ","
TSQL = TSQL & TheoBPVal & ","                       ' TheoLineValGBP already includes any Licence an Agents Fees

TSQL = TSQL & "'" & Agent & "',"
TSQL = TSQL & AgentGBP & ","
TSQL = TSQL & "'" & AgentCurncyID & "',"
TSQL = TSQL & AgentEUR & ","
TSQL = TSQL & "'" & AgentPer & "',"
TSQL = TSQL & AgentLineValGBP & ","

TSQL = TSQL & Str(SPLineValGBP) & ","
TSQL = TSQL & Str(SPLineValCurncy) & ","

TSQL = TSQL & Str(SPLineValEUR) & ","
TSQL = TSQL & Str(SPdisc) & ","
TSQL = TSQL & Str(SPDiscValGBP) & ","
TSQL = TSQL & Str(SPDiscValCurncy) & ","
TSQL = TSQL & Str(spDiscValEUR) & ","
            
TSQL = TSQL & "'" & Trim(spCurncyID) & "',"
TSQL = TSQL & Str(Goodsmoved) & ","
TSQL = TSQL & "'" & Trim(DorE) & "',"
TSQL = TSQL & "'" & Trim(Plot) & "',"
TSQL = TSQL & "'" & Trim(LiftStage) & "',"
            
TSQL = TSQL & "'" & Trim(BuyersOrder) & "',"
TSQL = TSQL & "'" & Trim(Salesp1) & "',"
TSQL = TSQL & "'" & Trim(Salesp2) & "',"
TSQL = TSQL & "'" & Trim(Salesp3) & "',"
TSQL = TSQL & "'" & Trim(TMSpecifier) & "',"
TSQL = TSQL & "0,"                                          ' Weight

TSQL = TSQL & "'" & Trim(shipmthd) & "',"
TSQL = TSQL & "'" & Trim(OriginCountry) & "',"
TSQL = TSQL & "'" & Trim(VehicleType) & "',"
TSQL = TSQL & "'" & Str(Now()) & "',"
TSQL = TSQL & "'" & CreatdBy & "',"

TSQL = TSQL & "'" & Str(Now()) & "',"
TSQL = TSQL & "'" & Trim(DBUser) & "',"
'TSQL = TSQL & "0,"
TSQL = TSQL & Str(Salessplit) & ","
TSQL = TSQL & Str(Salessplit2) & ","
TSQL = TSQL & "'" & Format(gconst1900, gconstDDMMYYYY) & "',"
TSQL = TSQL & "'" & Format(gconst1900, gconstDDMMYYYY) & "')"
            
write_it:
dbCM.Execute TSQL, dbSeeChanges + dbSQLPassThrough
If dbCM.RecordsAffected = 0 Then
  If CreateRecordError("createAgentLineValGBPExpected", Agent & "/" & Advice) = vbRetry Then GoTo write_it
End If

End Sub
Public Sub createBPUCPend(UCNo As String, BranchNo As String, InternalInvoice, Supplier, SupplierInvoice, AdviceNote, TMOrderno, lineno As Integer, Rev As String, coff_no As Long, COFF_Suffix As Integer, seqno As Integer, UcAmount As Currency, CreatdBy As String)

TSQL = "INSERT INTO dbo_BPUCPend (UcNo,Branch,IntInvNo,Supplier,SupplrInvNo,AdviceNote," & _
        "OrderNo,Line,Rev,coff_no,Coff_Suffix,Seqno,UCDate,UCAmt,CreatdDt,CreatdBy,ModifDt,ModifBy)"
        
TSQL = TSQL & " VALUES ('" & UCNo & "',"
TSQL = TSQL & "'" & BranchNo & "',"
TSQL = TSQL & "'" & InternalInvoice & "',"
TSQL = TSQL & "'" & Supplier & "',"
TSQL = TSQL & "'" & SupplierInvoice & "',"
TSQL = TSQL & "'" & AdviceNote & "',"

TSQL = TSQL & "'" & TMOrderno & "',"
TSQL = TSQL & Trim(Str(lineno)) & ","
TSQL = TSQL & "'" & Trim(Rev) & "',"
TSQL = TSQL & Str(coff_no) & ","

TSQL = TSQL & Trim(Str(COFF_Suffix)) & ","
TSQL = TSQL & Trim(Str(seqno)) & ","
TSQL = TSQL & "'" & Format(Now(), gconstDDMMYYYY) & "',"
TSQL = TSQL & Str(UcAmount) & ","
TSQL = TSQL & "'" & Str(Now()) & "','" & CreatdBy & "','" & Str(Now()) & "','" & DBUser & "')"
        
dbCM.Execute TSQL, dbSeeChanges '& dbSQLPassThrough
If dbCM.RecordsAffected <> 1 Then
End If

End Sub

'
Public Sub createPiDetTmp(OrderType, InternalInvoiceNo, AdviceNote, orderNo, lineno As Integer, Rev As String, coff_no As Long, COFF_Suffix As Integer, seqno As Integer, customer, Supplier, works, TMStock As Boolean, prodcode, sizeshape, analysiscode, Desc1, Desc2, Desc3, GoodsGBP, GoodsOrderCurncyID, GoodsEUR, CraneGBP, CraneOrderCurncyID, CraneEUR, BandGBP, BandOrderCurncyID, BandEUR, HaulGBP, HaulOrderCurncyID, HaulEUR, BPper, BPHaulPer, BPqty, Goodsmoved, DorE, Plot, LiftStage, BuyersOrder, Salesperson1, Salesperson2, Salesperson3, TMSpecifier, weightinkg As Currency, shipmthd, OriginCountry, VehicleType, BPTheoretical, UcAmt, SPInvNo, OrigAdviceNote, ByVal ActualBP As Currency)

' BPTheo is the theoretical cost of the qty on the sales invoice
' All other costs are the actual net from suppliers invoice after trade discounts deducted

TSQL = "INSERT INTO dbo_pidettmp ("
TSQL = TSQL & "Branch,OrderType,IntInvNo,AdviceNote,OrderNo,"
TSQL = TSQL & "Line,Rev,Coff_No,Coff_Suffix,Seqno,"
TSQL = TSQL & "Customer,Supplier,Works,TMBrickYard,ProdCode,"
TSQL = TSQL & "SizeShape,AnalysisCode,Desc1,Desc2,Desc3,"
TSQL = TSQL & "GoodsGBP,GoodsOrderCurncyID,GoodsEUR,CraneGBP,CraneOrderCurncyID,"
TSQL = TSQL & "CraneEUR,BandGBP,BandOrderCurncyID,BandEUR,HaulGBP,"
TSQL = TSQL & "HaulOrderCurncyID,HaulEUR,BPPer,HaulPer,Qty,"
TSQL = TSQL & "GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,CraneLinevalGBP,CraneLinevalOrderCurncyID,"
TSQL = TSQL & "CraneLinevalEUR,BandLinevalGBP,BandLinevalOrderCurncyID,BandLinevalEUR,HaulLinevalGBP,"
TSQL = TSQL & "HaulLinevalOrderCurncyID,HaulLinevalEUR,GoodsMoved,DorE,Plot,"
TSQL = TSQL & "LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,"
TSQL = TSQL & "WeightInKG,ShipMthd,OriginCountry,VehicleType,CreatdDt,"
TSQL = TSQL & "CreatdBy,ModifDt,ModifBy,bptheolinevalgbp,ucamt,"
TSQL = TSQL & "SPInvNo,OrigAdvNt) VALUES ("
   
TSQL = TSQL & "'" & GetBranchNumberFromLetters(Left(orderNo, 2)) & "',"
'TSQL = TSQL & "'" & gstrBranchNumber & "',"
'TSQL = TSQL & "'99',"
TSQL = TSQL & "'" & Trim(OrderType) & "',"
TSQL = TSQL & "'" & InternalInvoiceNo & "',"
TSQL = TSQL & "'" & Trim(AdviceNote) & "',"
TSQL = TSQL & "'" & Trim(orderNo) & "',"
    
TSQL = TSQL & Trim(Str(lineno)) & ","
TSQL = TSQL & "'" & Trim(Rev) & "',"
TSQL = TSQL & Str(coff_no) & ","
TSQL = TSQL & Trim(Str(COFF_Suffix)) & ","
TSQL = TSQL & Trim(Str(seqno)) & ","

TSQL = TSQL & "'" & Trim(customer) & "',"
TSQL = TSQL & "'" & Trim(Supplier) & "',"
TSQL = TSQL & "'" & Trim(works) & "',"
TSQL = TSQL & Str(TMStock) & ","
TSQL = TSQL & "'" & IIf(IsNull(prodcode), gconstEmptyString, Trim(prodcode)) & "',"

TSQL = TSQL & "'" & IIf(IsNull(sizeshape), gconstEmptyString, Trim(sizeshape)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(analysiscode), gconstEmptyString, Trim(analysiscode)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(Desc1), gconstEmptyString, Trim(Desc1)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(Desc2), gconstEmptyString, Trim(Desc2)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(Desc3), gconstEmptyString, Trim(Desc3)) & "',"
    
TSQL = TSQL & Trim(Str(GoodsGBP)) & ","                 ' Supplier actual unit charge
TSQL = TSQL & Trim(Str(GoodsOrderCurncyID)) & ","
TSQL = TSQL & Trim(Str(GoodsEUR)) & ","
TSQL = TSQL & Trim(Str(CraneGBP)) & ","
TSQL = TSQL & Trim(Str(CraneOrderCurncyID)) & ","
     
TSQL = TSQL & Trim(Str(CraneEUR)) & ","
TSQL = TSQL & Trim(Str(BandGBP)) & ","
TSQL = TSQL & Trim(Str(BandOrderCurncyID)) & ","
TSQL = TSQL & Trim(Str(BandEUR)) & ","
TSQL = TSQL & Trim(Str(HaulGBP)) & ","
    
TSQL = TSQL & Trim(Str(HaulOrderCurncyID)) & ","
TSQL = TSQL & Trim(Str(HaulEUR)) & ","
TSQL = TSQL & "'" & Trim(BPper) & "',"
TSQL = TSQL & "'" & Trim(BPHaulPer) & " ',"
TSQL = TSQL & Trim(Str(BPqty)) & ","
    
TSQL = TSQL & Format(ActualBP, "#########0.00") & "," 'Format(price(Val(BPqty), Val(GoodsGBP), Trim(BPper)), "#########0.00") & "," ' GoodsLineValGBP
TSQL = TSQL & Format(ActualBP, "#########0.00") & "," 'Format(price(Val(BPqty), Val(GoodsOrderCurncyID), Trim(BPper)), "#########0.00") & ","
TSQL = TSQL & Format(price(Val(BPqty), Val(GoodsEUR), Trim(BPper)), "#########0.00") & ","
TSQL = TSQL & Format(price(Val(BPqty), Val(CraneGBP), Trim(BPper)), "#########0.00") & ","
TSQL = TSQL & Format(price(Val(BPqty), Val(CraneOrderCurncyID), Trim(BPper)), "#########0.00") & ","

TSQL = TSQL & Format(price(Val(BPqty), Val(CraneEUR), Trim(BPper)), "#########0.00") & ","
TSQL = TSQL & Format(price(Val(BPqty), Val(BandGBP), Trim(BPper)), "#########0.00") & ","
TSQL = TSQL & Format(price(Val(BPqty), Val(BandOrderCurncyID), Trim(BPper)), "#########0.00") & ","
TSQL = TSQL & Format(price(Val(BPqty), Val(BandEUR), Trim(BPper)), "#########0.00") & ","
TSQL = TSQL & Format(price(Val(BPqty), Val(HaulGBP), Trim(BPHaulPer)), "#########0.00") & ","

TSQL = TSQL & Format(price(Val(BPqty), Val(HaulOrderCurncyID), Trim(BPHaulPer)), "#########0.00") & ","
TSQL = TSQL & Format(price(Val(BPqty), Val(HaulEUR), Trim(BPHaulPer)), "#########0.00") & ","
TSQL = TSQL & Trim(Str(Goodsmoved)) & ","
TSQL = TSQL & "'" & Trim(DorE) & "',"
TSQL = TSQL & "'" & IIf(IsNull(Plot), gconstEmptyString, Plot) & "',"
    
TSQL = TSQL & "'" & IIf(IsNull(LiftStage), gconstEmptyString, LiftStage) & "',"
TSQL = TSQL & "'" & IIf(IsNull(BuyersOrder), gconstEmptyString, Trim(BuyersOrder)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(Salesperson1), gconstEmptyString, Trim(Salesperson1)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(Salesperson2), gconstEmptyString, Trim(Salesperson2)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(Salesperson3), gconstEmptyString, Trim(Salesperson3)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(TMSpecifier), gconstEmptyString, Trim(TMSpecifier)) & "',"

TSQL = TSQL & Trim(Str(weightinkg)) & ","
TSQL = TSQL & "'" & IIf(IsNull(shipmthd), gconstEmptyString, Trim(shipmthd)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(OriginCountry), gconstEmptyString, Trim(OriginCountry)) & "',"
TSQL = TSQL & "'" & IIf(IsNull(VehicleType), gconstEmptyString, Trim(VehicleType)) & "',"
TSQL = TSQL & "'" & Str(Now()) & "',"
    
TSQL = TSQL & "'" & Trim(DBUser) & "',"
TSQL = TSQL & "'" & Str(Now()) & "',"
TSQL = TSQL & "'" & Trim(DBUser) & "',"
TSQL = TSQL & Trim(Str(BPTheoretical)) & ","                ' Supplier expected cost excludes any outside haulage
TSQL = TSQL & Trim(Str(UcAmt)) & ","

TSQL = TSQL & "'" & Trim(SPInvNo) & "',"
TSQL = TSQL & "'" & Trim(OrigAdviceNote) & "')"
    
write_it:
dbCM.Execute TSQL, dbSeeChanges
If dbCM.RecordsAffected = 0 Then
  If CreateRecordError("dbo_pidettmp", Supplier & "/" & AdviceNote) = vbRetry Then GoTo write_it
End If

End Sub

Public Sub createPiHeadTmp(IntInvNo, SuppliersInvoiceNumber, invoiceDate As Date, InvoiceDueDate As Date, Supplier As String, netValue As Currency, TaxValue As Currency, GrossValue As Currency, CurncyID As String, TXDTLID As String, TxDtlPerc As Currency, DynDocNo As String, SpecialNote As String, frozen As Integer, CreatdBy As String)

' creates a purchase invoice header in piheadtmp ready for Batch posting

TSQL = "INSERT INTO dbo_piheadtmp ("
TSQL = TSQL & "IntInvNo,SupplrInvNo,InvoiceDate,InvoiceDueDate,Supplier,"
TSQL = TSQL & "Branch,NetValue,TaxValue,GrossValue,BPCurncyID,"
TSQL = TSQL & "TxDtlID,TxDtlPerc,CreatdDt,CreatdBy,ModifDt,"
TSQL = TSQL & "ModifBy,DynDocNo,DynNote,TrxType,Frozen)"
TSQL = TSQL & " VALUES ("

TSQL = TSQL & "'" & Trim(IntInvNo) & "',"
TSQL = TSQL & "'" & Trim(SuppliersInvoiceNumber) & "',"
TSQL = TSQL & "'" & Format(invoiceDate, gconstDDMMYYYY) & "',"
TSQL = TSQL & "'" & Format(InvoiceDueDate, gconstDDMMYYYY) & "',"
TSQL = TSQL & "'" & Left(Supplier, 10) & "',"

TSQL = TSQL & "'" & EDI_Branch & "',"
'TSQL = TSQL & "'" & gstrBranchNumber & "',"
'TSQL = TSQL & "'99',"
TSQL = TSQL & Str(netValue) & ","
TSQL = TSQL & Str(TaxValue) & ","
TSQL = TSQL & Str(GrossValue) & ","
TSQL = TSQL & "'" & CurncyID & "',"

TSQL = TSQL & "'" & Trim(TXDTLID) & "',"
TSQL = TSQL & Str(TxDtlPerc) & ","
TSQL = TSQL & "'" & Format(Now, gconstDDMMYYYY) & "',"
TSQL = TSQL & "'" & CreatdBy & "',"
TSQL = TSQL & "'" & Format(Now, gconstDDMMYYYY) & "',"

TSQL = TSQL & "'" & DBUser & "',"
TSQL = TSQL & "'" & DynDocNo & "',"
TSQL = TSQL & "'" & SpecialNote & "',"
TSQL = TSQL & "1,"
TSQL = TSQL & Str(frozen) & ")"

write_it:
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
If dbCM.RecordsAffected = 0 Then
  If CreateRecordError("dbo_piheadtmp", Supplier & "/" & SuppliersInvoiceNumber) = vbRetry Then GoTo write_it
End If
    
End Sub

Public Function CreateRecordError(tablename, xref) As Integer

Select Case MsgBox("ABORT will stop everything,RETRY to try again, IGNORE to skip this record", vbAbortRetryIgnore + vbDefaultButton2, "No record created in " & Trim(tablename) & " " & Trim(xref))

    Case vbAbort
        If MsgBox("Hit Cancel only if directed", vbRetryCancel, "Please discuss withIT") = vbCancel Then
            End
        Else
          CreateRecordError = vbRetry
        End If
    Case vbRetry
        CreateRecordError = vbRetry
    Case vbIgnore
        CreateRecordError = vbIgnore
    Case Else
        CreateRecordError = vbRetry
        
End Select

End Function

Public Sub createSiDetPendHaul(invoiceDate As Date, DeliveryDate As Date, TMInvoiceNo As String, AdviceNote As String, orderNo As String, Line As Integer, Rev As String, coff_no As Long, COFF_Suffix As Integer, seqno As Integer, customer As String, Haulier As String, works As String, prodcode, sizeshape, analysiscode, Desc1, Desc2, Desc3, SPGBP As Currency, SPordercurncyID As Currency, SPEUR As Currency, Per, qty As Currency, TheoBPVal As Currency, SPLineValGBP As Currency, SPLineValCurncy As Currency, SPLineValEUR As Currency, SPdisc As Currency, SPDiscValGBP As Currency, SPDiscValCurncy As Currency, spDiscValEUR As Currency, spCurncyID, Goodsmoved As Boolean, DorE, Plot, LiftStage, BuyersOrder, Salesperson1, Salesperson2, Salesperson3, TMSpecifier, shipmthd, OriginCountry, VehicleType, Salessplit As Integer, Salessplit2 As Integer, CreatdBy As String, Supplier As String, Yard As Boolean, BuyersOrderLine)

' create a BP expected record for a haulier
' siHeadpendHaul records are not created

TSQL = "INSERT INTO dbo_sidetpendhaul ("
TSQL = TSQL & "tminvoicedate,deliverydate,Branch,OrderType,TMInvoiceNo,"
TSQL = TSQL & "AdviceNote,OrderNo,Line,Rev,Coff_No,"
TSQL = TSQL & "Coff_Suffix,Seqno,Customer,Supplier,Works,"
TSQL = TSQL & "TMBrickYard,Prodcode,SizeShape,AnalysisCode,Desc1,"
TSQL = TSQL & "Desc2,Desc3,SPGBP,SPOrderCurncyID,SPEUR,"
TSQL = TSQL & "Per,Qty,BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,"
TSQL = TSQL & "SPLinevalEUR,SPDisc,SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,"
TSQL = TSQL & "SPCurrency,GoodsMoved,DorE,Plot,LiftStage,"
TSQL = TSQL & "BuyersOrder,BuyersOrderLine,SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,"
TSQL = TSQL & "ShipMthd,OriginCountry,VehicleType,CreatdDt,CreatdBy,"
TSQL = TSQL & "ModifDt,ModifBy,completed,salessplit,salessplit2) VALUES ("

TSQL = TSQL & "'" & Format(invoiceDate, gconstDDMMYYYY) & "',"
TSQL = TSQL & "'" & Format(DeliveryDate, gconstDDMMYYYY) & "',"
'TSQL = TSQL & "'99',"

TSQL = TSQL & "'" & Trim(GetBranchNumberFromLetters(Left(orderNo, 2))) & "',"
'TSQL = TSQL & "'" & Trim(gstrBranchNumber) & "',"
TSQL = TSQL & "'B',"                                                    ' Always B
TSQL = TSQL & "'" & Trim(TMInvoiceNo) & "',"

TSQL = TSQL & "'" & Trim(AdviceNote) & "',"
TSQL = TSQL & "'" & Trim(orderNo) & "',"
TSQL = TSQL & Str(Line) & ","
TSQL = TSQL & "'" & Trim(Rev) & "',"
TSQL = TSQL & Str(coff_no) & ","

TSQL = TSQL & Str(COFF_Suffix) & ","
TSQL = TSQL & Str(seqno) & ","
TSQL = TSQL & "'" & Trim(customer) & "',"
TSQL = TSQL & "'" & Trim(Haulier) & "',"
TSQL = TSQL & "'" & Trim(works) & "',"
            
If Yard Then
    TSQL = TSQL & "-1,"
Else
    TSQL = TSQL & "0,"                                                      ' TMBrickYard
End If

TSQL = TSQL & "'" & Trim(prodcode) & "',"
TSQL = TSQL & "'" & Trim(sizeshape) & "',"
TSQL = TSQL & "'" & Trim(analysiscode) & "',"
TSQL = TSQL & "'" & Trim(Desc1) & "',"

TSQL = TSQL & "'" & Trim(Desc2) & "',"
TSQL = TSQL & "'" & Trim(Desc3) & "',"
TSQL = TSQL & Str(SPGBP) & ","
TSQL = TSQL & Str(SPordercurncyID) & ","
TSQL = TSQL & Str(SPEUR) & ","
            
TSQL = TSQL & "'" & Trim(Per) & "',"
TSQL = TSQL & Str(qty) & ","
TSQL = TSQL & Str(TheoBPVal) & ","                          ' this is just haulage theoretical
TSQL = TSQL & Str(SPLineValGBP) & ","
TSQL = TSQL & Str(SPLineValCurncy) & ","

TSQL = TSQL & Str(SPLineValEUR) & ","
TSQL = TSQL & Str(SPdisc) & ","
TSQL = TSQL & Str(SPDiscValGBP) & ","
TSQL = TSQL & Str(SPDiscValCurncy) & ","
TSQL = TSQL & Str(spDiscValEUR) & ","
            
TSQL = TSQL & "'" & Trim(spCurncyID) & "',"
TSQL = TSQL & Str(Goodsmoved) & ","
TSQL = TSQL & "'" & Trim(DorE) & "',"
TSQL = TSQL & "'" & Trim(Plot) & "',"
TSQL = TSQL & "'" & Trim(LiftStage) & "',"
            
TSQL = TSQL & "'" & Trim(BuyersOrder) & "',"
TSQL = TSQL & "'" & Trim(BuyersOrderLine) & "',"
TSQL = TSQL & "'" & Trim(Salesperson1) & "',"
TSQL = TSQL & "'" & Trim(Salesperson2) & "',"
TSQL = TSQL & "'" & Trim(Salesperson3) & "',"
TSQL = TSQL & "'" & Trim(TMSpecifier) & "',"
TSQL = TSQL & "0,"                                          ' Weight

TSQL = TSQL & "'" & Trim(shipmthd) & "',"
TSQL = TSQL & "'" & Trim(OriginCountry) & "',"
TSQL = TSQL & "'" & Trim(VehicleType) & "',"
TSQL = TSQL & "'" & Str(Now()) & "',"
TSQL = TSQL & "'" & CreatdBy & "',"
            
TSQL = TSQL & "'" & Str(Now()) & "',"
TSQL = TSQL & "'" & Trim(DBUser) & "',"
TSQL = TSQL & "0,"
TSQL = TSQL & Str(Salessplit) & "," & Str(Salessplit2) & ")"
            
write_it:
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
If dbCM.RecordsAffected = 0 Then
  If CreateRecordError("dbo_sidetpendhaul", Haulier & "/" & AdviceNote) = vbRetry Then GoTo write_it
End If

End Sub

Public Sub createSiDetTmp(tablename, OrderType, IntInvNo, AdviceNote, orderNo As String, lineno As Integer, Rev As String, CoffNo As Long, CoffSuffix As Integer, seqno As Integer, customer As String, Supplier As String, works As String, prodcode As String, Size As String, AnalCodee As String, Desc1 As String, Desc2 As String, Desc3 As String, SPGBP As Currency, SPOrderCurncy As Currency, SPEUR As Currency, Per As String, qty As String, SPLineValGBP As Currency, SPLineValCurncy As Currency, SPLineValEUR As Currency, spDiscPerCent As Currency, SPLineDiscValGBP As Currency, SPLineDiscValCurncy As Currency, spLineDiscValEUR As Currency, spCurncyID As String, Goodsmoved As Boolean, _
DorE As String, Plot As String, LiftStage As String, BuyersOrder As String, Salesperson1 As String, Salesperson2 As String, Salesperson3 As String, TMSpecifier As String, shipmthd As String, OriginCountry, VehicleType, Completed As Integer, Salessplit, Salessplit2, Haulier, theoLineGoodsGBP, theoLineCraneGBP, theoLineBandingGBP, theoLineHaulGBP, CreatdBy, BuyersOrderLine)

' should be usable for sidettmp and tmp_sidettmp
' tmp_sidettmp has an extra field Action which should be set to A

' note that completed field is an integer holding 0 or and not boolean 0 or -1

TSQL = "INSERT INTO " & tablename & " ("
TSQL = TSQL & "Branch,OrderType,TMInvoiceNo,AdviceNote,OrderNo,"
TSQL = TSQL & "Line,Rev,Coff_No,Coff_Suffix,Seqno,"
TSQL = TSQL & "Customer,Supplier,Works,TMBrickYard,Prodcode,"
TSQL = TSQL & "SizeShape,AnalysisCode,Desc1,Desc2,Desc3,"
TSQL = TSQL & "SPGBP,SPOrderCurncyID,SPEUR,Per,Qty,"
TSQL = TSQL & "BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,SPDisc,"
TSQL = TSQL & "SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,SPCurrency,GoodsMoved,"
TSQL = TSQL & "DorE,Plot,LiftStage,BuyersOrder,BuyersOrderLine,SalesPerson1,"
TSQL = TSQL & "SalesPerson2,SalesPerson3,TMSpecifier,WeightInKG,ShipMthd,OriginCountry,"
TSQL = TSQL & "VehicleType,CreatdDt,CreatdBy,ModifDt,ModifBy,"
TSQL = TSQL & "Completed,Salessplit,Salessplit2,Haulier,LineType," ' (4)
TSQL = TSQL & "Goods,Crane,Banding,Haulage)" ' (4)
TSQL = TSQL & " VALUES ("

TSQL = TSQL & "'" & GetBranchNumberFromLetters(Left(orderNo, 2)) & "',"
'TSQL = TSQL & "'" & gstrBranchNumber & "',"
'TSQL = TSQL & "'99',"
TSQL = TSQL & "'" & Trim(OrderType) & "',"
TSQL = TSQL & "'" & Trim(IntInvNo) & "',"
TSQL = TSQL & "'" & Trim(AdviceNote) & "',"
TSQL = TSQL & "'" & Trim(orderNo) & "',"

TSQL = TSQL & Str(lineno) & ","
TSQL = TSQL & "'" & Trim(Rev) & "',"
TSQL = TSQL & Str(CoffNo) & ","
TSQL = TSQL & Str(CoffSuffix) & ","
TSQL = TSQL & Trim(Str(seqno)) & ","

TSQL = TSQL & "'" & Trim(customer) & "',"
TSQL = TSQL & "'" & Trim(Supplier) & "',"
TSQL = TSQL & "'" & Trim(works) & "',"
If IsYard(Supplier, works) Then                             ' TMBrickYard
    TSQL = TSQL & "-1,"
Else
    TSQL = TSQL & "0,"
End If
TSQL = TSQL & "'" & Trim(prodcode) & "',"

TSQL = TSQL & "'" & Trim(Size) & "',"
TSQL = TSQL & "'" & Trim(AnalCodee) & "',"
TSQL = TSQL & "'" & Trim(Desc1) & "',"
TSQL = TSQL & "'" & Trim(Desc2) & "',"
TSQL = TSQL & "'" & Trim(Desc3) & "',"

TSQL = TSQL & Trim(Str(SPGBP)) & ","
TSQL = TSQL & Trim(Str(SPOrderCurncy)) & ","
TSQL = TSQL & Trim(Str(SPEUR)) & ","
TSQL = TSQL & "'" & Trim(Per) & "',"
TSQL = TSQL & Trim(Str(qty)) & ","

TSQL = TSQL & Trim(Str(theoLineGoodsGBP + theoLineCraneGBP + theoLineBandingGBP + theoLineHaulGBP)) & ","
TSQL = TSQL & Trim(Str(SPLineValGBP)) & ","
TSQL = TSQL & Trim(Str(SPLineValCurncy)) & ","
TSQL = TSQL & Trim(Str(SPLineValEUR)) & ","
TSQL = TSQL & Trim(Str(spDiscPerCent)) & ","

TSQL = TSQL & Trim(Str(SPLineDiscValGBP)) & ","
TSQL = TSQL & Trim(Str(SPLineDiscValCurncy)) & ","
TSQL = TSQL & Trim(Str(spLineDiscValEUR)) & ","
TSQL = TSQL & "'" & Trim(spCurncyID) & "',"
TSQL = TSQL & Str(Goodsmoved) & ","

TSQL = TSQL & "'" & Trim(DorE) & "',"
TSQL = TSQL & "'" & Trim(Plot) & "',"
TSQL = TSQL & "'" & Trim(LiftStage) & "',"
TSQL = TSQL & "'" & Trim(BuyersOrder) & "',"
TSQL = TSQL & "'" & Trim(BuyersOrderLine) & "',"
TSQL = TSQL & "'" & Trim(Salesperson1) & "',"

TSQL = TSQL & "'" & Trim(Salesperson2) & "',"
TSQL = TSQL & "'" & Trim(Salesperson3) & "',"
TSQL = TSQL & "'" & Trim(TMSpecifier) & "',"
TSQL = TSQL & "0,"
TSQL = TSQL & "'" & Trim(shipmthd) & "',"
TSQL = TSQL & "'" & Trim(OriginCountry) & "',"
        
TSQL = TSQL & "'" & Trim(VehicleType) & "',"
TSQL = TSQL & "'" & Str(Now()) & "',"
TSQL = TSQL & "'" & CreatdBy & "',"
TSQL = TSQL & "'" & Str(Now()) & "',"
TSQL = TSQL & "'" & Trim(DBUser) & "',"

TSQL = TSQL & Str(Completed) & ","
TSQL = TSQL & Str(Salessplit) & ","
TSQL = TSQL & Str(Salessplit2) & ","
TSQL = TSQL & "'" & Haulier & "',"
' This is LineType which duplicates DorE flag above but could be different for a screwy
' sop revision which is different from the Sop_Line. The latter should be thrown out by EDI
TSQL = TSQL & "'" & Trim(DorE) & "',"

' The following are the net theoretical BPs expected for this line
TSQL = TSQL & Str(theoLineGoodsGBP) & ","
TSQL = TSQL & Str(theoLineCraneGBP) & ","
TSQL = TSQL & Str(theoLineBandingGBP) & ","
TSQL = TSQL & Str(theoLineHaulGBP) & ")"

write_it:
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
If dbCM.RecordsAffected = 0 Then
  If CreateRecordError("dbo_sidettmp", IntInvNo & "/" & AdviceNote) = vbRetry Then GoTo write_it
End If
End Sub

Public Sub createSiHeadTmp(tablename, BranchNo As String, InternalInvoiceNo As String, AdviceNote As String, invoiceDate As Date, triggerDate As Date, CUSTNMBR As String, custAddress As String, invaddrcode As String, Goods As Currency, nonDiscAmt As Currency, Vat As Currency, TXDTLID As String, TxDtlPerc As Currency, SPDiscPerc As Currency, lumpsum As Boolean, CreatdBy As String, SPCurrencyID)

' lumpsum is integer 0 or 1 and not boolean

TSQL = "INSERT INTO " & tablename & " ("

TSQL = TSQL & "Branch,TMInvoiceNo,AdviceNote,TMInvoiceDate,DeliveryDate,"
TSQL = TSQL & "Customer,DelAddrCode,InvAddrCode,NetValue,NonDiscValue,"
TSQL = TSQL & "TaxValue,GrossValue,Printed,TxDtlID,TxDtlPerc,"
TSQL = TSQL & "CreatdDt,CreatdBy,ModifDt,ModifBy,discperc,"
TSQL = TSQL & "lumpsuminvoice,SPCurncyID,SPexchRate,SPexchDate,SPexchTime,SPRateType,SPRateID) VALUES ("
',SPexchRate,SPexchDate,SPexchTime,SPRateType,SPRateID
TSQL = TSQL & "'" & BranchNo & "',"
TSQL = TSQL & "'" & Trim(InternalInvoiceNo) & "',"
TSQL = TSQL & "'" & Trim(AdviceNote) & "',"
TSQL = TSQL & "'" & Format(invoiceDate, gconstDDMMYYYY) & "',"
TSQL = TSQL & "'" & Format(triggerDate, gconstDDMMYYYY) & "',"

TSQL = TSQL & "'" & Trim(CUSTNMBR) & "',"
TSQL = TSQL & "'" & Trim(custAddress) & "',"
TSQL = TSQL & "'" & Trim(invaddrcode) & "',"
TSQL = TSQL & Format(Goods, "#########0.00") & ","
TSQL = TSQL & Format(nonDiscAmt, "#########0.00") & ","

TSQL = TSQL & Format(Vat, "#########0.00") & ","
TSQL = TSQL & Format(Goods + Vat, "########0.00") & ","         ' grossvalue
TSQL = TSQL & "0,"  ' printed flag
TSQL = TSQL & "'" & Trim(TXDTLID) & "',"
TSQL = TSQL & Str(TxDtlPerc) & ","

TSQL = TSQL & "'" & Format(Now, gconstDDMMYYYY) + "',"
TSQL = TSQL & "'" + CreatdBy + "',"
TSQL = TSQL & "'" & Format(Now, gconstDDMMYYYY) + "',"
TSQL = TSQL & "'" + DBUser + "',"
TSQL = TSQL & Str(SPDiscPerc) + ","

If lumpsum Then
  TSQL = TSQL & "1,"
Else
  TSQL = TSQL & "0,"
End If

TSQL = TSQL & "'" + SPCurrencyID + "',"

If SPCurrencyID <> gconstGBP Then
    TSQL = TSQL & Str(gcurXCHGRATE) + ","
    TSQL = TSQL & "'" + Str(gdtmEXCHDATE) + "',"
    TSQL = TSQL & "'" + Str(gdtmTIME1) + "',"
    TSQL = TSQL & "'" + gstrExRateType + "',"
    TSQL = TSQL & "'" + Trim(gstrEXGTBLID) + "')"
Else
    TSQL = TSQL & "0,"
    TSQL = TSQL & "'01/01/1900',"
    TSQL = TSQL & "'01/01/1900',"
    TSQL = TSQL & "'',"
    TSQL = TSQL & "'')"
End If

write_it:
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
If dbCM.RecordsAffected = 0 Then
  If CreateRecordError("dbo_siheadtmp", InternalInvoiceNo & "/" & AdviceNote) = vbRetry Then GoTo write_it
End If

End Sub

Public Sub createTrnLogSP1(Salessplit As Integer, Salessplit2 As Integer, branch, OrderType, TMInvoiceNo, TMInvoiceDate)

With rsSIDettmp
            
            'NEW TRNLOGSP FIELDS
            TSQL = "INSERT INTO dbo_trnlogsp (Salessplit,Salessplit2,Branch,OrderType,TMInvoiceNo,TMInvoiceDate,"
            TSQL = TSQL & "DeliveryDate,AdviceNote,OrderNo,Line,Rev,"
            TSQL = TSQL & "Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,"
            TSQL = TSQL & "CustomerCodeAmended,SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard,"
            TSQL = TSQL & "Prodcode,SizeShape,AnalysisCode,Desc1,Desc2,"
            TSQL = TSQL & "Desc3,SPGBP,SPOrderCurncyID,SPEUR,Per,"
            TSQL = TSQL & "Qty,BPTheoLinevalGBP,SPLinevalGBP,SPLinevalCurn,SPLinevalEUR,"
            TSQL = TSQL & "SPDisc,SPDiscValGBP,SPDiscValCurn,SPDiscValEUR,SPCurrency,"
            TSQL = TSQL & "GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,"
            TSQL = TSQL & "SalesPerson1,SalesPerson2,SalesPerson3,TMSpecifier,"
            TSQL = TSQL & "WeightInKG,ShipMthd,OriginCountry,VehicleType,CreatdDt,CreatdBy,ModifDt,"
            TSQL = TSQL & "ModifBy,CreditReason,CreditTMInvoiceNo,DynBchNum) VALUES ("
            
            TSQL = TSQL & Str(Salessplit) & ","
            TSQL = TSQL & Str(Salessplit2) & ","
            TSQL = TSQL & "'" & Trim(branch) & "',"
            TSQL = TSQL & "'" & Trim(OrderType) & "',"
            TSQL = TSQL & "'" & Trim(TMInvoiceNo) & "',"
            TSQL = TSQL & "'" & Str(TMInvoiceDate) & "',"
End With

End Sub

Public Sub createTrnLogBP1(strBranchno, OrderType, IntInvNo, DynDocNo, AdviceNote, orderNo, lineno As Integer, Rev As String, coff_no As Long, COFF_Suffix As Integer, seqno As Integer, TrxType As Integer, customer, Supplier, works, boolTMbrickyard As Boolean, prodcode, sizeshape, analysiscode, Desc1, Desc2, Desc3, GoodsGBP As Currency, GoodsCurncy As Currency, GoodsEUR As Currency, BPper, HaulPer, qty As Currency, BPTheoLineValGBP, Goodslinevalgbp, Goodslinevalcur, DorE, Plot, LiftStage, BuyersOrder, Salesperson1, Salesperson2, Salesperson3, TMSpecifier, shipmthd, OriginCountry, VehicleType, CreatdBy, CreatdDt As Date, Comments, DebitReason, DebitRef, intSalesSplit, intSalesSplit2, DynBchNum, SupplierInvoiceNo, invoiceDate, Goodsmoved As Boolean)

' All variables above are string unles specified explicitly

TSQL = "INSERT INTO dbo_trnlogbp (Branch,OrderType,IntInvNo,DynDocNo,AdviceNote,OrderNo,Line" & _
        ",Rev,Coff_No,Coff_Suffix,Seqno,TrxType,CustomerCodeOriginal,CustomerCodeAmended," & _
        "SupplierCodeOriginal,SupplierCodeAmended,Works,TMBrickYard,ProdCode,SizeShape,AnalysisCode" & _
        ",Desc1,Desc2,Desc3,BPPer,HaulPer," & _
        "Qty,BPTheoLineValGBP,"
TSQL = TSQL & "GoodsGBP,GoodsOrderCurncyID,GoodsEUR,"

TSQL = TSQL & "GoodsLinevalGBP,GoodsLinevalOrderCurncyID,GoodsLinevalEUR,"

TSQL = TSQL & "GoodsMoved,DorE,Plot,LiftStage,BuyersOrder,SalesPerson1,SalesPerson2,SalesPerson3,"
TSQL = TSQL & "TMSpecifier,WeightInKG,ShipMthd,OriginCountry,VehicleType,DynNote,CreatdDt,CreatdBy,ModifDt,ModifBy,"
TSQL = TSQL & "Comments,DebitReason,DebitRef,SalesSplit,SalesSplit2,DynBchNum,Supplierinvoiceno,SupplierInvoiceDate,"

' following fields are populated in createTrnLogBP2 to save too many arguments on the top line above

TSQL = TSQL & "CraneGBP,CraneOrderCurncyID,CraneEUR,"
TSQL = TSQL & "BandGBP,BandOrderCurncyID,BandEUR,"
TSQL = TSQL & "HaulGBP,HaulOrderCurncyID,HaulEUR,"
TSQL = TSQL & "CraneLinevalGBP,CraneLinevalOrderCurncyID,CraneLinevalEUR,"
TSQL = TSQL & "BandLinevaGBP,BandLinevalOrderCurncyID,BandLinevalEUR,"
TSQL = TSQL & "HaulLinevalGBP,HaulLinevalOrderCurncyID,HaulLinevalEUR,BPCurrencyID"

TSQL = TSQL & ") VALUES ("

TSQL = TSQL & "'" & strBranchno & "',"                                              ' Branch number string * 2
TSQL = TSQL & "'" & OrderType & "',"                                                ' OrderType * 1
TSQL = TSQL & "'" & IntInvNo & "',"
TSQL = TSQL & "'" & DynDocNo & "',"
TSQL = TSQL & "'" & AdviceNote & "',"
TSQL = TSQL & "'" & orderNo & "',"
TSQL = TSQL & Str(lineno) & ","
        
TSQL = TSQL & "'" & Rev & "',"
TSQL = TSQL & Str(coff_no) & ","
TSQL = TSQL & Str(COFF_Suffix) & ","
TSQL = TSQL & Str(seqno) & ","
TSQL = TSQL & Str(TrxType) & ","                                                    ' TrxType integer
TSQL = TSQL & "'" & customer & "',"
TSQL = TSQL & "'" & customer & "',"
        
TSQL = TSQL & "'" & Supplier & "',"
TSQL = TSQL & "'" & Supplier & "',"
TSQL = TSQL & "'" & works & "',"
TSQL = TSQL & boolTMbrickyard & ","
TSQL = TSQL & "'" & prodcode & "',"
TSQL = TSQL & "'" & sizeshape & "',"
TSQL = TSQL & "'" & analysiscode & "',"

      
TSQL = TSQL & "'" & Desc1 & "',"
TSQL = TSQL & "'" & Desc2 & "',"
TSQL = TSQL & "'" & Desc3 & "',"

TSQL = TSQL & "'" & BPper & "',"                                                ' bpper
TSQL = TSQL & "'" & HaulPer & "',"                                              ' haulper

TSQL = TSQL & Str(qty) & ","                                                    ' qty
TSQL = TSQL & Format(BPTheoLineValGBP, "0.00") & ","                            ' BPTheoLineValGBP

TSQL = TSQL & Str(GoodsGBP) & ","                                               ' GoodsGBP
TSQL = TSQL & Str(GoodsCurncy) & ","                                            ' GoodsOrderCurncyID
TSQL = TSQL & Str(GoodsEUR) & ","                                               ' GoodsEUR

TSQL = TSQL & Str(Goodslinevalgbp) & ","                                        ' GoodsLinevalGBP
TSQL = TSQL & Str(Goodslinevalcur) & ","
TSQL = TSQL & "0,"

TSQL = TSQL & Goodsmoved & ","                                                  ' GoodsMoved
TSQL = TSQL & "'" & DorE & "',"
TSQL = TSQL & "'" & Plot & "',"
TSQL = TSQL & "'" & LiftStage & "',"
TSQL = TSQL & "'" & BuyersOrder & "',"
TSQL = TSQL & "'" & Salesperson1 & "',"
TSQL = TSQL & "'" & Salesperson2 & "',"
TSQL = TSQL & "'" & Salesperson3 & "',"

TSQL = TSQL & "'" & TMSpecifier & " ',"
TSQL = TSQL & "0,"
TSQL = TSQL & "'" & shipmthd & "',"
TSQL = TSQL & "'" & OriginCountry & "',"
TSQL = TSQL & "'" & VehicleType & "',"
TSQL = TSQL & "'',"                                                             ' DynNote
TSQL = TSQL & "'" & Format(CreatdDt, gconstDDMMYYYY & gconstHHMMSS) & "',"      ' CreatdDt
TSQL = TSQL & "'" & CreatdBy & "',"                                             ' may be EDI etc
TSQL = TSQL & "'" & Str(Now()) & "',"
TSQL = TSQL & "'" & DBUser & "',"

TSQL = TSQL & "'" & Comments & "',"                                             ' Comments * 40
TSQL = TSQL & "'" & DebitReason & "',"                                          ' DebitReason * 2
TSQL = TSQL & "'" & DebitRef & "',"                                             ' DebitRef * 20
TSQL = TSQL & Str(intSalesSplit) & ","                                          ' Salessplit
TSQL = TSQL & Str(intSalesSplit2) & ","
TSQL = TSQL & "'" & DynBchNum & "',"                                            ' Batch NUmber * 15
TSQL = TSQL & "'" & Trim(SupplierInvoiceNo) & "',"                              ' SupplierInvoiceNo * 10
TSQL = TSQL & "'" & Format(invoiceDate, gconstDDMMYYYY) & "',"

' the cost fields are at the end of the record so they can go into createtrnlogbp2

End Sub
Public Sub createTrnLogBP2(CraneGBP, cranecurncy, CraneEUR, BandGBP, bandcurncy, BandEUR, HaulGBP, haulcurncy, HaulEUR, CraneLineGBP, cranelinecurncy, CraneLineEUR, BandLineGBP, bandlinecurncy, BandLineEUR, HaulLineGBP, HAullinecurncy, HaulLineEUR, BPCurr)

' all fields above are currency type

TSQL = TSQL & Str(CraneGBP) & ","                                               ' cranegbp
TSQL = TSQL & Str(cranecurncy) & ","
TSQL = TSQL & Str(CraneEUR) & ","

TSQL = TSQL & Str(BandGBP) & ","                                                ' bandgbp
TSQL = TSQL & Str(bandcurncy) & ","
TSQL = TSQL & Str(BandEUR) & ","

TSQL = TSQL & Str(HaulGBP) & ","                                                ' haulgbp
TSQL = TSQL & Str(haulcurncy) & ","
TSQL = TSQL & Str(HaulEUR) & ","

TSQL = TSQL & Str(CraneLineGBP) & ","                                                           ' CraneLineValGBP
TSQL = TSQL & Str(cranelinecurncy) & ","
TSQL = TSQL & Str(CraneLineEUR) & ","

TSQL = TSQL & Str(BandLineGBP) & ","                                                            ' BandLineValGBP
TSQL = TSQL & Str(bandlinecurncy) & ","                                                             ' BandLinevalOrderCurncyID
TSQL = TSQL & Str(BandLineEUR) & ","

TSQL = TSQL & Str(HaulLineGBP) & ","                                                               ' HaulLineValGBP
TSQL = TSQL & Str(HAullinecurncy) & ","
TSQL = TSQL & Str(HaulLineEUR) & ","                                                            ' HaulLinevalEUR
TSQL = TSQL & "'" & BPCurr & "'"
TSQL = TSQL & ")"

dbCM.Execute TSQL, dbSeeChanges '& dbSQLPassThrough
End Sub


'
Public Sub EDIColumnHeadingsPrint()
Printer.Print
Printer.Print "Order ";
Printer.CurrentX = 1000
Printer.Print "Call Off";
Printer.CurrentX = 3000
Printer.Print "Suppliers Product Code";
Printer.CurrentX = 7000
Printer.Print "Qty";
Printer.CurrentX = 8000
Printer.Print "BP";
Printer.CurrentX = 9000
Printer.Print "Per";
Printer.CurrentX = 10000
Printer.Print "Line BP";
Printer.Print
Printer.Print
End Sub

Public Sub EDIHeaderPrint(InvoiceTitle)

'Reset columns
Column1 = 2000
Column4 = Column1 + 5000
Column5 = Column4 + 2000

' needs a record already in rsEDIInvoiceHead
With rsEDIInvoiceHead
' Print the Header
courier (14)
Printer.FontBold = True
If gboolEDICredit Then
    Printer.Print "EDI CREDIT ";
Else
    Printer.Print "EDI INVOICE ";
End If
Select Case (InvoiceTitle)
Case "MANUAL", "PRINT"
    Printer.CurrentX = Printer.ScaleWidth - 1500
Case gconstVALIDATION
    Printer.CurrentX = Printer.ScaleWidth - 2000
Case Else ' IMPORTED
    Printer.CurrentX = Printer.ScaleWidth - 4800
End Select
Printer.Print InvoiceTitle
Printer.FontBold = False
Printer.Print

courier (10)

Printer.Print "Site : ";
Printer.CurrentX = Column1
Printer.Print !ADDRESS1;
Printer.CurrentX = Column4
Printer.Print "Supplier code   : " & Trim(!BuyersCodeForSupplier);
If Not IsNull(!SuppliersAccountNumber) Then
    If Len(Trim(!SuppliersAccountNumber)) > 0 Then
        Printer.Print "/" & Trim(!SuppliersAccountNumber);
    End If
End If
Printer.Print

Printer.CurrentX = Column1
Printer.Print !ADDRESS2;
Printer.Print

Printer.CurrentX = Column1
Printer.Print !ADDRESS3;
Printer.CurrentX = Column4
Printer.Print "Invoice no      : " & !SuppliersInvoiceNumber

Printer.CurrentX = Column1
Printer.Print !City;
Printer.Print

Printer.CurrentX = Column1
Printer.Print !State;
Printer.CurrentX = Column4
Printer.Print "Advice Note     : " & !AdviceNote


Printer.CurrentX = Column1
Printer.Print !PostCode;
Printer.Print

Printer.CurrentX = Column4
Printer.Print "Supplier VAT No : " & !VATCode

Printer.Print

Printer.CurrentX = Column4
Printer.Print "Call Off No     : " & !BuyersCallOffNumber

Printer.Print

Printer.CurrentX = Column4
Printer.Print "Delivery Date   : " & Format(!DeliveryDate, "dd/mm/yyyy")

Printer.Print

Printer.Print !SourceFile;
Printer.CurrentX = Column4
Printer.Print "TaxPoint Date   : " & Format(!TaxPointDate, "dd/mm/yyyy")
Printer.Print

End With ' rsEDIInvoiceHead
End Sub

Public Sub EDIInvoiceDelete(supplierCode, SuppliersInvoiceNumber)

qsql = "DELETE * FROM dbo_EDI_in_Invoice_Line"
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & supplierCode & "'"
qsql = qsql & " AND SuppliersinvoiceNumber='" & SuppliersInvoiceNumber & "'"
dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough
If dbCM.RecordsAffected = 0 Then
    MsgBox "No lines have been deleted for Supplier: " & supplierCode & " Invoice Number: " & SuppliersInvoiceNumber, vbCritical, "CALL IT!"
End If

qsql = "DELETE * FROM dbo_EDI_in_Invoice_HEAD"
qsql = qsql & " WHERE BuyersCodeForSupplier = '" & supplierCode & "'"
qsql = qsql & " AND SuppliersinvoiceNumber='" & SuppliersInvoiceNumber & "'"
dbCM.Execute qsql, dbSeeChanges '+ dbSQLPassThrough
If dbCM.RecordsAffected = 0 Then
    MsgBox "No header has been deleted for Supplier: " & supplierCode & " Invoice Number: " & SuppliersInvoiceNumber, vbCritical, "CALL IT!"
End If

End Sub '
Public Sub EDILinePrint(CallOffNumber As String)

' pass Call-Off number in case it has been guessed and differs from the recordset

With rsEDIInvoiceTempLine

Printer.FontBold = True
Printer.Print Trim(!BuyersOrderNumber);
Printer.FontBold = False
If Printer.CurrentX > 1000 Then Printer.Print
Printer.CurrentX = 1000
Printer.Print Trim(CallOffNumber);
If Printer.CurrentX > 2000 Then Printer.Print
Printer.CurrentX = 2000
If IsNull(!EANCode) Or Len(Trim(!EANCode)) = 0 Then
    Printer.Print !SuppliersProductCode;
    
Else
    Printer.Print !EANCode;
End If
Printer.CurrentX = 5000
Printer.Print !sizeshape;
Printer.CurrentX = 7000
Printer.Print !qty;
Printer.CurrentX = 8000
Printer.Print Format(!BP, "£#,##0.00#");
Printer.CurrentX = 9000
Printer.Print !Per;
Printer.CurrentX = 10000
Printer.Print AlignOnDecimalPoint(!BPLineVal, 9)

Printer.CurrentX = 2000
Printer.Print !SuppliersDescription
'If Not IsNull(!GoodsTheoLineGBP) Then Printer.Print !GoodsTheoLineGBP

Printer.Print

End With

End Sub
Public Sub EDIPrintSupplierFooter(Supplier)

' print supplier name in bottom right corner

Printer.CurrentX = Printer.ScaleWidth - 2000
Printer.CurrentY = Printer.ScaleHeight - 500
Printer.FontBold = True
Printer.FontSize = 14

Select Case Trim(Supplier)
Case "FORTER0001"
    Printer.Print "HANSON"
Case "OPTIRO0001", "WIENER0001"
    Printer.Print "WIENERBERGER"
Case Else
    Printer.Print Trim(Supplier);
End Select

End Sub

Public Sub EDITotalPrint(currentx_Total As Long, Supplier)
' Print invoice totals
Printer.Print
Printer.Print "Total Net";
Printer.CurrentX = currentx_Total
Printer.Print AlignOnDecimalPoint(rsEDIInvoiceHead!LineValueTotal, 9)

Printer.Print "Settlement Discount";
Printer.CurrentX = currentx_Total
Printer.Print AlignOnDecimalPoint(rsEDIInvoiceHead!SettlementDiscountTotal, 9)

Printer.Print "Taxable Total";
Printer.CurrentX = currentx_Total
Printer.Print AlignOnDecimalPoint(rsEDIInvoiceHead!TaxableTotal, 9)

Printer.Print "VAT";
Printer.CurrentX = currentx_Total
Printer.Print AlignOnDecimalPoint(rsEDIInvoiceHead!TaxTotal, 9)

Printer.Print "Total Gross";
Printer.CurrentX = currentx_Total
Printer.Print AlignOnDecimalPoint(rsEDIInvoiceHead!GrossPayableTotal, 9)

End Sub


Public Sub eggTimer()

' arrow

Screen.MousePointer = 11
DoEvents
End Sub

Public Sub getBranch(BranchCode As String)

'get branch address into rsBranch

OK = False

Set rsBranch = New ADODB.Recordset
Set rsBranch.ActiveConnection = TMBInvConnection
qsql = "SELECT * FROM BranchNEW"
qsql = qsql & " WHERE branchcd = '" & BranchCode & "'"
rsBranch.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsBranch.EOF And rsBranch.BOF Then Exit Sub

OK = True

'OK = False
'qsql = "SELECT * FROM dbo_branchNEW WHERE branchcd='" & BranchCode & "'"
'Set rsBranch = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
'If rsBranch.BOF And rsBranch.EOF Then Exit Sub
'OK = True

End Sub

Public Sub getEDIinHeader(BuyersCodeForSupplier, SuppliersInvoiceNumber)

' get the EDI header for a given suppliers invoice

OK = False

If BPEDIInbox.cboBranch <> "TESTING" Then
qsql = "SELECT * FROM dbo_EDI_in_Invoice_head"
Else
    qsql = "SELECT * FROM dbo_EDI_in_Invoice_head_TEST"
End If

qsql = qsql & " WHERE BuyersCodeForsupplier = '" & BuyersCodeForSupplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & SuppliersInvoiceNumber & "'"
Set rsEDIInvoiceHead = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
If rsEDIInvoiceHead.BOF And rsEDIInvoiceHead.EOF Then
    MsgBox SuppliersInvoiceNumber, , BuyersCodeForSupplier & " Invoice not found"
    Exit Sub
End If
OK = True
End Sub



'
Public Sub getEDIInvoices()

' get all EDI invoice lines for the current branch

' have to select from dbo_EDI_in_Invoice_line because dbo_EDI_in_Invoice_Head
' doesn't contain branch letters

' use rsTemp

OK = False
qsql = "SELECT DISTINCT BuyersCodeForsupplier,SuppliersInvoiceNumber,BuyersOrderNumber  FROM dbo_EDI_in_Invoice_line"
qsql = qsql & " WHERE LEFT(BUYERSORDERNUMBER,2) = '" & gstrBranchLetters & "'"
qsql = qsql & " ORDER BY BuyersCodeForsupplier,SuppliersInvoiceNumber,BuyersOrderNumber"
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsTemp
    If .BOF And .EOF Then Exit Sub
End With
OK = True

End Sub
Public Sub getEDIInvoiceLineByOrder(TMOrderno As String)

' look for an EDI invoice line for a specific TM Order

' used to check that an EDI invoice isn't already waiting to be Imported

' use rsTemp

OK = False
qsql = "SELECT *  FROM dbo_EDI_in_Invoice_line"
qsql = qsql & " WHERE BUYERSORDERNUMBER = '" & TMOrderno & "'"
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsTemp
    If .BOF And .EOF Then Exit Sub
End With
OK = True

End Sub
Public Function ScheduleTotalValue(Schedule As String)

Set rsAgentScheduleLines = New ADODB.Recordset
qsql = "SELECT sum(AgentLineValGBP) as ScheduleTotalValue FROM BPExpectedFromAgent WHERE Schedule = '" & Schedule & "'"
rsAgentScheduleLines.Open qsql, gstrTMBInvConnection, adOpenKeyset, , adCmdText
If rsAgentScheduleLines.BOF And rsAgentScheduleLines.EOF Then
    MsgBox Schedule, , "Cant find Schedule"
    ScheduleTotalValue = 0
    Exit Function
End If
ScheduleTotalValue = rsAgentScheduleLines!ScheduleTotalValue
End Function

Public Sub getSiDetTmpByOrder(TMOrderno As String)

' look for an invoice line for a specific TM Order

' used to ensure that there are no invoices waiting to be posted that will close a call-off
' that a new invoice is attempting to use.

' use rsTemp

OK = False
qsql = "SELECT *  FROM dbo_sidettmp"
qsql = qsql & " WHERE ORDERNO = '" & TMOrderno & "'"
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsTemp
    If .BOF And .EOF Then Exit Sub
End With
OK = True

End Sub

Public Sub getSiDetTmpByOrderNEW(TMOrderno As String, AdviceNote As String)

' look for an invoice line for a specific TM Order

' used to ensure that there are no invoices waiting to be posted that will close a call-off
' that a new invoice is attempting to use.

' use rsTemp

OK = False
qsql = "SELECT *  FROM dbo_sidettmp"
qsql = qsql & " WHERE ORDERNO = '" & TMOrderno & "'"
qsql = qsql & " AND AdviceNote = '" & AdviceNote & "'"
Set rsTemp = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsTemp
    If .BOF And .EOF Then Exit Sub
End With
OK = True

End Sub

Public Sub getSiDet(InvoiceNo As String, ByVal TempCust As String)

' look for an invoice line for a specific TM Order

' used to ensure that there are no invoices waiting to be posted that will close a call-off
' that a new invoice is attempting to use.

' use rsTemp

OK = False
qsql = "SELECT *  FROM dbo_sidet"
qsql = qsql & " WHERE TMInvoiceNo = '" & InvoiceNo & "'"

If TempCust = "HARRON0001" Then
qsql = qsql & " ORDER BY Plot"
Else
    If TempCust = "JONESH0001" Then
    qsql = qsql & " ORDER BY Plot"
    Else
        qsql = qsql & " ORDER BY SEQNO"
    End If
End If

Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsSiDet
    If .BOF And .EOF Then Exit Sub
    .MoveLast
    .MoveFirst
End With
OK = True

End Sub
'
Public Sub getInvoiceDetailLines(InvoiceNo)

' gets all detail lines for an invoice header into rssidet
OK = False
qsql = "SELECT * FROM dbo_sidet WHERE tminvoiceno='" & InvoiceNo & "' order by seqno"
Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiDet.EOF And rsSiDet.BOF Then Exit Sub
OK = True

End Sub

Public Sub getInvoicesForBatch(batchno As String)

OK = False

qsql = "SELECT * FROM dbo_sihead WHERE spbatchno='" & Trim(batchno) & "'"
qsql = qsql & " AND Printed = 0"
qsql = qsql & " ORDER BY Customer, tminvoiceno"
'qsql = qsql & " ORDER BY tminvoiceno"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSiHead.EOF Or rsSiHead.BOF Then
MsgBox "There are no invoices in that batch!", vbOKOnly, "Printing problem"
Exit Sub
End If

OK = True

End Sub

Public Sub GetInvoices(ByVal TempInvoice As String)

OK = False

qsql = "SELECT * FROM dbo_sihead WHERE TMInvoiceNo='" & Trim(TempInvoice) & "'"
qsql = qsql & " ORDER BY Customer, tminvoiceno"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSiHead.EOF Or rsSiHead.BOF Then
MsgBox "There are no invoices in that batch!", vbOKOnly, "Printing problem"
Exit Sub
End If

OK = True

End Sub

Public Sub GetCredits(ByVal TempInvoice As String)

OK = False

qsql = "SELECT * FROM dbo_spcrhead WHERE TMInvoiceNo='" & Trim(TempInvoice) & "'"
qsql = qsql & " ORDER BY Customer, tminvoiceno"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsSiHead.EOF Or rsSiHead.BOF Then
MsgBox "There are no invoices in that batch!", vbOKOnly, "Printing problem"
Exit Sub
End If

OK = True

End Sub

Public Sub getCallOffExternalHaulage(CoffNumber, wrkBranch)

' looks for haulage lines on a given call-off
' amended 31/10/2007 to ignore cancelled call-off lines

OK = False

qsql = "SELECT * FROM dbo_coff_line,dbo_sop_lines WHERE coff_no = " & CoffNumber
qsql = qsql & " AND dbo_coff_line.orderno = dbo_sop_lines.orderno"
qsql = qsql & " AND dbo_coff_line.line = dbo_sop_lines.line"
qsql = qsql & " AND dbo_coff_line.branch = '" & wrkBranch & "'" 'gstrBranchNumber
qsql = qsql & " AND (left(analysiscode,1) = 'H')" ' OR analysiscode = 'ZSURCHARGE')"
qsql = qsql & " AND dbo_coff_line.d_or_e = 'E'"
qsql = qsql & " AND COMMENTTYPE = 'P'"
'CM #18055 - Hub was looking at a different field to see if a call off line has been cancelled. They now both match
'qsql = qsql & " AND DATE_CANCEL = #01/01/1990#"
qsql = qsql & " AND id_tm_cancel = ' '"
'Debug.Print qsql

Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffLine.BOF And rsCoffLine.EOF Then Exit Sub

OK = True
End Sub
Public Sub getCallOffZeroSupplierBP(CoffNumber, OrderNumber)

' 16/07/2015 looks for sop lines from a manufacturer (D) on a given call-off with a zero BP
' this would typically be where we are charging for something that supplier wont invoice us for
' Will normally be used to reject any EDI invoice with such lines for manual input

OK = False

qsql = "SELECT *  FROM dbo_coff_line,dbo_sop_lines"
qsql = qsql & " WHERE dbo_coff_line.orderno = dbo_sop_lines.orderno"
qsql = qsql & " AND dbo_coff_line.line = dbo_sop_lines.line"
qsql = qsql & " AND coff_no = " & CoffNumber
qsql = qsql & " AND dbo_coff_line.orderno = '" & OrderNumber & "'"
'qsql = qsql & " AND dbo_coff_line.branch = '" & gstrBranchNumber & "'"
'qsql = qsql & " AND left(analysiscode,1) = 'H'"
qsql = qsql & " AND dbo_coff_line.d_or_e = 'D'"
qsql = qsql & " AND goodsGBP = 0"
qsql = qsql & " AND craneGBP = 0"
qsql = qsql & " AND bandGBP = 0"
qsql = qsql & " AND haulGBP = 0"
qsql = qsql & " AND COMMENTTYPE = 'P'"
qsql = qsql & " AND DATE_CANCEL = #01/01/1990#"

Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffLine.BOF And rsCoffLine.EOF Then Exit Sub

OK = True
End Sub
Public Sub getCallOffWorksHaulage(CoffNumber)

' looks for haulage lines on a given call-off
' amended 31/10/2007 to ignore cancelled call-off lines

OK = False

qsql = "SELECT * FROM dbo_coff_line,dbo_sop_lines WHERE coff_no = " & CoffNumber
qsql = qsql & " AND dbo_coff_line.orderno = dbo_sop_lines.orderno"
qsql = qsql & " AND dbo_coff_line.line = dbo_sop_lines.line"
qsql = qsql & " AND dbo_coff_line.branch = '" & gstrBranchNumber & "'"
qsql = qsql & " AND left(analysiscode,1) = 'H'"
qsql = qsql & " AND dbo_coff_line.d_or_e = 'E'"
qsql = qsql & " AND COMMENTTYPE = 'P'"
qsql = qsql & " AND DATE_CANCEL = #01/01/1990#"

Set rsCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffLine.BOF And rsCoffLine.EOF Then Exit Sub

OK = True
End Sub
Public Sub getCallOffHeader(BranchNo As String, CoffNumber As Long)

OK = False

qsql = "SELECT * FROM dbo_coff_header WHERE coff_no = " & CoffNumber
qsql = qsql & " AND branch = '" & BranchNo & "'"
Set rsCoffHeader = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsCoffHeader.BOF And rsCoffHeader.EOF Then Exit Sub

OK = True
End Sub

Public Sub getCreditNoteDetailLines(CreditNote)

' gets all lines for a credit note form dbo_spcrdet into rsSiDet

OK = False
qsql = "SELECT * FROM dbo_spcrdet WHERE tminvoiceno='" & CreditNote & "' order by tminvoiceno,seqno"
Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiDet.EOF And rsSiDet.BOF Then
    MsgBox "There are no lines on credit note " & CreditNote, vbOKOnly, "Problem"
    Exit Sub
End If '
OK = True
End Sub

Public Sub getCreditNotesForBatch(batchno As String)

OK = False
qsql = "SELECT * FROM dbo_spcrhead WHERE spbatchno='" & Trim(batchno) & "'"
qsql = qsql & " ORDER BY tminvoiceno"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
    MsgBox "There are no invoices in that batch!", vbOKOnly, "Printing problem"
    Exit Sub
End If
OK = True
End Sub


Public Sub getOrderLines(orderNo)

' get all product lines into rsSopLine

OK = False

qsql = "SELECT * FROM dbo_sop_lines"
qsql = qsql & " WHERE orderno = '" & Trim(orderNo) & "'"
qsql = qsql & " AND CommentType = 'P'"
qsql = qsql & " ORDER BY LINE"
Set rsSopLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopLine.BOF And rsSopLine.EOF Then Exit Sub
rsSopLine.MoveFirst
OK = True

End Sub
'
Public Sub getOrderLineByProdCode(orderNo, TMProductCode, sizeshape)

' is this product on the order specified ?

OK = False

qsql = "SELECT * FROM dbo_sop_lines"
qsql = qsql & " WHERE orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND prodcode = '" & TMProductCode & "'"
If (Trim(sizeshape) = gconstSTD) Or (Len(Trim(sizeshape)) = 0) Then
    qsql = qsql & " AND (ISNULL(SIZESHAPE) OR SIZESHAPE = 'STD' OR LEN(TRIM(SIZESHAPE))=0)"
Else
    qsql = qsql & " AND SIZESHAPE = '" & sizeshape & "'"
End If
Set rsSopLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopLine.BOF And rsSopLine.EOF Then Exit Sub

OK = True

End Sub
'
Public Sub getCallOffLineByProdCode(CallOff As Long, orderNo, BrickCode, sizeshape)

' is this brick and shape on the call-off specified ?

OK = False

qsql = "SELECT * FROM dbo_sop_lines , dbo_coff_line"
qsql = qsql & " WHERE dbo_sop_lines.orderno=dbo_coff_line.orderno"
qsql = qsql & " AND dbo_sop_lines.line=dbo_coff_line.line"
qsql = qsql & " AND dbo_sop_lines.orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND coff_no = " & CallOff
qsql = qsql & " AND prodcode = '" & BrickCode & "'"

'EDI UNDERCHARGES
If (Trim(sizeshape) = gconstSTD) Or (Len(Trim(sizeshape)) = 0) Then
    qsql = qsql & " AND (ISNULL(SIZESHAPE) OR SIZESHAPE = 'STD' OR LEN(TRIM(SIZESHAPE))=0)"
Else
    qsql = qsql & " AND SIZESHAPE = '" & sizeshape & "'"
End If

Set rsSopCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopCoffLine.BOF And rsSopCoffLine.EOF Then Exit Sub

OK = True

End Sub '

Public Sub getCallOffLine(CallOff As String, orderNo As String, CoffLineNo As String)

' created for invoicing yard sales where the order, line and call-off number are known

' produces one record in rsSopCoffLine, unless the same line appears on the order

OK = False

qsql = "SELECT * FROM dbo_coff_line"
qsql = qsql & " WHERE orderno = '" & Trim(orderNo) & "'"
qsql = qsql & " AND coff_suffix = " & CoffLineNo
qsql = qsql & " AND coff_no = " & CallOff
Set rsSopCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopCoffLine.BOF And rsSopCoffLine.EOF Then Exit Sub

OK = True

End Sub

Public Sub getCallOffLineByLineNumber(CallOff As Long, orderNo, OrderLineNo As Long)

' created for invoicing yard sales where the order, line and call-off number are known

' produces one record in rsSopCoffLine, unless the same line appears on the order

OK = False

qsql = "SELECT * FROM dbo_sop_lines , dbo_coff_line"
qsql = qsql & " WHERE dbo_sop_lines.orderno=dbo_coff_line.orderno"
qsql = qsql & " AND dbo_sop_lines.line=dbo_coff_line.line"
qsql = qsql & " AND dbo_sop_lines.orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND dbo_sop_lines.line = " & Trim(OrderLineNo)
qsql = qsql & " AND coff_no = " & CallOff
'qsql = qsql & " AND Complete = 0"
qsql = qsql & " AND dbo_sop_lines.CommentType = 'P'"
Set rsSopCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopCoffLine.BOF And rsSopCoffLine.EOF Then Exit Sub

OK = True

End Sub '
Public Sub getOrderLineByAnalysisCode(orderNo, TMProductCode)

' is this analysis code Letter on the order specified ?

OK = False

qsql = "SELECT * FROM dbo_sop_lines"
qsql = qsql & " WHERE orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND AnalysisCode LIKE '" & TMProductCode & "*'"
Set rsSopLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopLine.BOF And rsSopLine.EOF Then Exit Sub

OK = True

End Sub '
Public Sub getCallOffLineByAnalysisCode(CallOff, orderNo, TMProductCode)

' is this analysis code on the order specified ?

OK = False

qsql = "SELECT * FROM dbo_sop_lines,dbo_coff_line"
qsql = qsql & " WHERE dbo_sop_lines.orderno = dbo_coff_line.orderno"
qsql = qsql & " AND dbo_sop_lines.line = dbo_coff_line.line"
qsql = qsql & " AND dbo_sop_lines.orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND coff_no = " & CallOff
' if haulage match on first letter only
If Left(TMProductCode, 1) = "H" Then
    qsql = qsql & " AND LEFT(AnalysisCode,1) = '" & Left(TMProductCode, 1) & "'"
    ' 15/2/2008 Only Haulage lines where D_OR_E = "D" in Call_Off_lines are allowed
    ' it is possible for a Call Off to have an E line but the Order is D for the same line
    ' if haulier has been changed back to manufacturer
    ' if we accept an E coff_line then an SP line is created from the manufacturer and
    ' an extra one will be created as haulage is expected from a haulier
    qsql = qsql & " AND dbo_coff_line.d_or_e = 'D'"
Else
    qsql = qsql & " AND AnalysisCode LIKE '" & TMProductCode & "*'"
End If
Set rsSopCoffLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopCoffLine.BOF And rsSopCoffLine.EOF Then Exit Sub

OK = True

End Sub
Public Sub getOrderLineByLine(orderNo, lineno)

OK = False

qsql = "SELECT * FROM dbo_sop_lines"
qsql = qsql & " WHERE orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND line = " & lineno
Set rsSopLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopLine.BOF And rsSopLine.EOF Then Exit Sub

OK = True

End Sub '

Public Sub getOrderLineByLineNew(orderNo, lineno)

OK = False

qsql = "SELECT * FROM dbo_sop_lines"
qsql = qsql & " WHERE orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND line = " & lineno
qsql = qsql & " AND CommentType = 'P'"
Set rsSopLine = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopLine.BOF And rsSopLine.EOF Then Exit Sub

OK = True

End Sub '
Public Sub getOrderHeader(orderNo)

' finds an order and also sets up the 5 site address lines

OK = False

qsql = "SELECT * FROM dbo_sop_header WHERE orderno='" & Trim(orderNo) & "'"
Set rsSopHeadeR = dbCM.OpenRecordset(qsql, dbOpenDynaset) 'dbOpenSnapshot

If rsSopHeadeR.BOF And rsSopHeadeR.EOF Then Exit Sub
With rsSopHeadeR
       gstrSite1 = llun(!siteadd1)
       gstrSite2 = llun(!siteadd2)
       gstrSite3 = llun(!siteadd3)
       gstrSite4 = llun(!siteadd4)
       gstrSite5 = llun(!siteadd5)
       gstrSitePostCode = llun(!sitepostcode)
End With

rsSopHeadeR.MoveFirst
OK = True

End Sub

Public Function isPreProductionOrder(orderNo)

Dim rsOrder As Recordset

isPreProductionOrder = False

qsql = "SELECT PreProd FROM dbo_sop_header WHERE orderno='" & Trim(orderNo) & "'"
Set rsOrder = dbCM.OpenRecordset(qsql, dbOpenDynaset) 'dbOpenSnapshot

If rsOrder.BOF And rsOrder.EOF Then Exit Function

If rsOrder!PreProd = True Then isPreProductionOrder = True

End Function

Public Function isCOFFDelivered(orderNo As String, CoffNo As Long, COFF_Suffix As Long, seqno As Long)

isCOFFDelivered = False

' ***** Check for Pre-Production order *****
If isPreProductionOrder(orderNo) = True Then
    Exit Function
End If

' ***** Check Quantities *****
Dim rsTemp As ADODB.Recordset
Dim InvoicedQty As Currency
Dim SessionQty As Currency
Dim COFFQty As Currency
Dim PercentDiff As Currency
Dim sql As String

'Get qty already invoiced
Set rsTemp = New ADODB.Recordset
sql = "SELECT SUM(Qty) AS Qty FROM sidet "
sql = sql & " WHERE OrderNo = '" & Trim(orderNo) & "'"
sql = sql & " AND Coff_No = " & CoffNo
sql = sql & " AND Coff_Suffix = " & COFF_Suffix
rsTemp.Open sql, TMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
If rsTemp.EOF And rsTemp.BOF Then
    InvoicedQty = 0
Else
    InvoicedQty = IIf(IsNull(rsTemp!qty), 0, LlunNo(rsTemp!qty))
End If
    
'Get qty invoiced in this session
'SeqNo is needed incase the same call off line exists on the invoice twice and this routine is called line by line in posting routine
Set rsTemp = New ADODB.Recordset
sql = "SELECT SUM(Qty) AS Qty FROM sidettmp"
sql = sql & " WHERE OrderNo = '" & Trim(orderNo) & "'"
sql = sql & " AND Coff_No = " & CoffNo
sql = sql & " AND Coff_Suffix = " & COFF_Suffix
sql = sql & " AND Seqno = " & seqno
rsTemp.Open sql, TMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
If rsTemp.EOF And rsTemp.BOF Then
    SessionQty = 0
Else
    SessionQty = IIf(IsNull(rsTemp!qty), 0, LlunNo(rsTemp!qty))
End If

'Get the original call off qty
Set rsTemp = New ADODB.Recordset
sql = "SELECT SUM(qty_current) AS Qty FROM coff_line"
sql = sql & " WHERE orderno = '" & Trim(orderNo) & "'"
sql = sql & " AND coff_no = " & CoffNo
sql = sql & " AND coff_suffix = " & COFF_Suffix
rsTemp.Open sql, TMBInvConnection, adOpenStatic, adLockReadOnly, adCmdText
If rsTemp.EOF And rsTemp.BOF Then
    COFFQty = 0
Else
    COFFQty = IIf(IsNull(rsTemp!qty), 0, LlunNo(rsTemp!qty))
End If

If COFFQty = 0 Then
    PercentDiff = 0
Else
    PercentDiff = (SessionQty + InvoicedQty) / COFFQty * 100
End If
    
'Close order if within 10%
If PercentDiff >= 90 Then
    isCOFFDelivered = True
End If
End Function

Public Sub getOrderHeaderPF(orderNo)

' finds an order and also sets up the 5 site address lines

OK = False

Set rsPFSopHeader = New ADODB.Recordset
'Set rsPFSopHeader.ActiveConnection = TMBInvConnection
TSQL = "SELECT * FROM sop_header"
TSQL = TSQL & " WHERE orderno = '" & Trim(orderNo) & "'"
rsPFSopHeader.Open TSQL, TMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents
'qsql = "SELECT * FROM dbo_sop_header WHERE orderno='" & Trim(Orderno) & "'"
'Set rsSopHeadeR = dbCM.OpenRecordset(qsql, dbOpenDynaset) 'dbOpenSnapshot

If rsPFSopHeader.BOF And rsPFSopHeader.EOF Then Exit Sub
With rsPFSopHeader
       gstrSite1 = llun(!siteadd1)
       gstrSite2 = llun(!siteadd2)
       gstrSite3 = llun(!siteadd3)
       gstrSite4 = llun(!siteadd4)
       gstrSite5 = llun(!siteadd5)
       gstrSitePostCode = llun(!sitepostcode)
End With

rsPFSopHeader.MoveFirst
OK = True

End Sub

Public Sub getRevisions(orderNo As String, Line As Integer, D_OR_E As String)

OK = False
qsql = "SELECT * FROM dbo_sop_revisions WHERE orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND line = " & Line
qsql = qsql & " AND D_OR_E = '" & D_OR_E & "'"
qsql = qsql & " AND Inactive = 0"
qsql = qsql & "  ORDER BY date_effective DESC"
            
Set rsSopRevision = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopRevision.BOF And rsSopRevision.EOF Then Exit Sub
OK = True

End Sub

Public Sub getRevisionsNew(orderNo As String, Line As Integer, D_OR_E As String)

OK = False
qsql = "SELECT * FROM dbo_sop_revisions"
qsql = qsql & " WHERE orderno='" & Trim(orderNo) & "'"
qsql = qsql & " AND line = " & Line
'TRIED REMOVING THIS AS IF THE D OR E CHANGED IT WAS CAUSING AN ERROR AS THE LINE WAS NOT FOUND EVEN THOUGH THE EFFECTIVE DATE WAS NEEDED
'qsql = qsql & " AND D_OR_E = '" & D_OR_E & "'"
qsql = qsql & " AND Inactive = 0"
qsql = qsql & "  ORDER BY rev DESC"
            
Set rsSopRevision = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSopRevision.BOF And rsSopRevision.EOF Then Exit Sub
OK = True

End Sub

Public Sub getSiHead(InvoiceNo)

' find an invoice header record

OK = False
qsql = "SELECT * FROM dbo_sihead WHERE tminvoiceno = '" & InvoiceNo & "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenDynaset)
If rsSiHead.EOF And rsSiHead.BOF Then
    'MsgBox "Could not find " & InvoiceNo, vbOKOnly, "Invoice not found"
    Exit Sub
End If
OK = True
End Sub
Public Sub getSPFFHead(CreditNoteNo)

' find an invoice header record
OK = False
qsql = "SELECT * FROM dbo_spffcredit WHERE tmcreditno='" & CreditNoteNo & "' AND branch='" + gstrBranchNumber + "'"
Set rsSiHead = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiHead.EOF Or rsSiHead.BOF Then
    MsgBox CreditNoteNo, vbOKOnly, "No Credit Note found"
    Exit Sub
End If
OK = True

rsSiHead.MoveFirst


End Sub
Public Sub getWolseleyBranches()
OK = False
qsql = "SELECT * FROM WolseleyBranches ORDER BY BranchName"
Set rsWolseleyBranches = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsWolseleyBranches.BOF And rsWolseleyBranches.EOF Then Exit Sub
OK = True
End Sub

Public Sub getWolseleyInvoices(BranchCode, fromdate As Date)

' select all SP data warehouse records for Wolseley companies

OK = False
qsql = "SELECT ORDERNO,DESC1,ANALYSISCODE,BUYERSORDER,SUPPLIERCODEAMENDED,TMINVOICEDATE,QTY,SPLINEVALGBP,SPDISCVALGBP FROM dbo_trnlogsp WHERE (CustomerCodeAmended='BUILDE0544'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0012'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0015'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0018'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0019'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0020'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0021'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0022'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0029'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0030'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0031'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0032'"
qsql = qsql & " OR CustomerCodeAmended='WOLSEL0036')"
If BranchCode <> gconstAsterisk Then
    qsql = qsql & " AND INSTR(BUYERSORDER,'" & Trim(BranchCode) & "')<>0"
End If
qsql = qsql & " AND TMINVOICEDATE >= #" & Format(fromdate, "mm/dd/yyyy") & "#"
qsql = qsql & " ORDER BY TMINVOICEDATE"
Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then Exit Sub
OK = True

End Sub

Public Sub incrementSysNos(sysCode)

TSQL = "UPDATE dbo_sysnos SET NUMVAL = (NUMVAL + 1) WHERE NUMCODE = '" & sysCode & "'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough

End Sub '


Public Function InsuranceBackToBackRate(country As String, Incoterm As String, boolFullInsurance As Boolean, ReportColumn As Integer, Supplier As String, AdviceNote As String) As Currency

' country is country of origin

' returns an insurance rate and relative column of the spreadsheet

' WORKS deliveries were excluded when the trnlogsp records were selected



' We have no liability for collections anywhere

Select Case Trim(Incoterm)
Case "COLLECTED"
    InsuranceBackToBackRate = 0
    ReportColumn = 0
    Exit Function

End Select


Select Case Trim(UCase(country))

Case "UK", "UNITED KINGDOM", "N/A", "GB"
    ' N/A is used for cut and stick jobs where the bricks may have come from another country but are in UK
    ReportColumn = 1
    InsuranceBackToBackRate = gconstUKCONTINGENTRATE
    If boolFullInsurance Then
         ReportColumn = 2
        InsuranceBackToBackRate = gconstUKFULLRATE
    End If
    
Case "CHILE"
    InsuranceBackToBackRate = gconstRESTOFWORLDRATE
    ReportColumn = 3
Case "CHINA"
    InsuranceBackToBackRate = gconstCHINARATE
    ReportColumn = 3
Case "RUSSIA"
    InsuranceBackToBackRate = gconstRUSSIARATE
    ReportColumn = 3
Case "SWEDEN", "SPAIN", "GERMANY", "HOLLAND", "POLAND", "IRELAND", "FRANCE", "ITALY", "BELGIUM", "ESTONIA", "PORTUGAL", "SWITZERLAND", "NETHERLANDS", "LATVIA", "HUNGARY", "DENMARK"
    InsuranceBackToBackRate = gconstEUROPERATE
    ReportColumn = 3
Case "U.S.A."
    InsuranceBackToBackRate = gconstUSARATE
    ReportColumn = 3
Case Else
    If GetWorksFromAdvice(Supplier, AdviceNote) = "SITETOSITE" Then
    ReportColumn = 1
    InsuranceBackToBackRate = gconstUKCONTINGENTRATE
    Else
        Debug.Print AdviceNote
        MsgBox "Please add country " & country & " to InsuranceBackToBackRate and re-run ", , "Supplier/Advice note is " & Supplier & "/" & AdviceNote
        End
    End If
End Select
DoEvents

End Function

Public Function GetWorksFromAdvice(ByVal TempSupplier As String, ByVal TempAdvice As String) As String

Dim rsGetWorksFromAdvice As Recordset

GetWorksFromAdvice = ""
DoEvents

qsql = "SELECT Works FROM dbo_trnlogsp"
qsql = qsql & " WHERE SupplierCodeAmended = '" & Trim(TempSupplier) & "'"
qsql = qsql & " AND AdviceNote = '" & Trim(TempAdvice) & "'"
Set rsGetWorksFromAdvice = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
DoEvents

If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then
GetWorksFromAdvice = ""
Else
    GetWorksFromAdvice = Trim(rsGetWorksFromAdvice!works)
End If
DoEvents

End Function

Public Function setUKOriginFlag(country As String) As Boolean



setUKOriginFlag = False


Select Case Trim(UCase(country))

Case "UK", "UNITED KINGDOM", "N/A"
    ' N/A is used for cut and stick jobs where the bricks may have come from another country but are in UK
    setUKOriginFlag = True
End Select

End Function
Public Function InsuranceExportRate(country As String, Incoterm As String, FromTMStockFlag As Boolean, ReportColumn As Integer) As Currency

Select Case Trim(UCase(country))

Case "UK", "UNITED KINGDOM", "GB"
    InsuranceExportRate = gconstUKCONTINGENTRATE
    ReportColumn = 1
Case "CHILE"
    InsuranceExportRate = gconstRESTOFWORLDRATE
    ReportColumn = 2
Case "CHINA"
    InsuranceExportRate = gconstCHINARATE
    ReportColumn = 2
Case "RUSSIA"
    InsuranceExportRate = gconstRUSSIARATE
    ReportColumn = 2
Case "SWEDEN", "SPAIN", "GERMANY", "HOLLAND", "POLAND", "IRELAND", "FRANCE", "ITALY", "BELGIUM", "ESTONIA", "PORTUGAL", "SWITZERLAND", "NETHERLANDS", "LATVIA"
    InsuranceExportRate = gconstEUROPERATE
    ReportColumn = 2
Case "U.S.A.", "AUSTRALIA"
    InsuranceExportRate = gconstUSARATE
    ReportColumn = 2

Case Else
    MsgBox country, , "Please add this country to InsuranceExportRate and re-run"
    End
End Select
End Function
Function InvoiceDueDate(terms, invoiceDate) As Date
Dim wrkdate As Date
Dim ctmp As String

' returns invoice due date

    Select Case Trim(terms)
    Case "BOE60"
        InvoiceDueDate = DateAdd("d", 60, Format(invoiceDate, gconstDDMMYYYY))
    Case "BOE75"
        InvoiceDueDate = DateAdd("d", 75, Format(invoiceDate, gconstDDMMYYYY))
    Case "BOE90"
        InvoiceDueDate = DateAdd("d", 90, Format(invoiceDate, gconstDDMMYYYY))
    Case "NETT30"
        InvoiceDueDate = DateAdd("d", 30, Format(invoiceDate, gconstDDMMYYYY))
    Case "PBD"
        InvoiceDueDate = invoiceDate
    Case "EOM_FOLLOWING", "EOM _FOLLOWING", "EOM FOLLOWING"
        wrkdate = DateAdd("m", 1, invoiceDate)
        Select Case Month(wrkdate)
        Case 1, 3, 5, 7, 8, 10, 12
            ctmp = "31/" + Trim(Str(Month(wrkdate))) + "/" + Trim(Str(Year(wrkdate)))
        Case 4, 6, 9, 11
            ctmp = "30/" + Trim(Str(Month(wrkdate))) + "/" + Trim(Str(Year(wrkdate)))
        Case 2
            'MJB changed next bit of code as it wasn't handling leap years at all...
            '12/01/2000 - version 1.1.7
            If Year(wrkdate) Mod 4 = 0 Then 'Leap Year so 29 February is last day
                ctmp = "29/" + Trim(Str(Month(wrkdate))) + "/" + Trim(Str(Year(wrkdate)))
            Else
                ctmp = "28/" + Trim(Str(Month(wrkdate))) + "/" + Trim(Str(Year(wrkdate)))
            End If
        Case Else
            ctmp = Now()
        End Select
        InvoiceDueDate = Format(CDate(ctmp), gconstDDMMYYYY)
    Case Else
        InvoiceDueDate = invoiceDate
    End Select

End Function

Public Function IsYard(Supplier As String, works As String)

 IsYard = False

        If Supplier = "TAYLOR0001" Then
            Select Case works
                Case "AVONMOUTH", "LOANHEAD", "MOTHERWELL", "TILBURY", "GRAHAMEVETT", "VOBSTER", "PARKHOUSE", "LEICESTER", "CHESTERTON", "VOBSTERTRANSIT", "IZZARD", "DORKETHEAD", "ECLIPSE", "ELLISTOWN", "ASHDOWN", "THROCKLEY", "RETURNS", "PETERHOLMES", "MEASHAM", "LODGELANE", "CRAIGS"
                    IsYard = True
            End Select
        End If

End Function

Function llun(lun As Variant) As Variant
On Error GoTo CheckError

If IsNull(lun) Then
llun = gconstOneSpace
GoTo ef
End If

If Trim(lun) = gconstEmptyString Then
llun = gconstOneSpace
Else
    llun = Trim(lun)
End If

ef:

Exit Function

CheckError:

If ERR = 3021 Then
Resume Next
Else
    MsgBox ERR & " - " & ERR.Description
End If

End Function

Function LlunNo(lun As Variant) As Variant

If IsNull(lun) Then
LlunNo = "0"
GoTo ef
End If

If Trim(lun) = "" Then
LlunNo = "0"
Else
    LlunNo = Trim(lun)
End If

ef:

End Function

Function LlunDt(lun As Variant) As Variant

If IsNull(lun) Then
LlunDt = "01/01/1900"
GoTo ef
End If

If Trim(lun) = "" Then
LlunDt = "01/01/1900"
Else
    LlunDt = Trim(lun)
End If

ef:

End Function

Public Sub mv(i)
' used for spacing out the region name in logos
Printer.CurrentX = Printer.CurrentX + i
End Sub '
'
Public Sub envelope_address(custname)
Dim address_indent As Long
' INVOICE name & address to fit envelope

' rsSiHead holds the invoice header record which has an address code but no bespoke address
' rsinvpadr already holds the address if not FROMHEADER

'Helvetica (11)
Printer.Print " "
address_indent = 1030
Printer.CurrentY = 1500
'Printer.FontBold = True
Printer.Print " "
Printer.CurrentX = address_indent
'Printer.Print Trim(UCase(rsInvPCus!custname))
Printer.Print Trim(custname) & " - " & Trim(rsInvPAdr!CUSTNMBR)

If UCase(Trim(rsSiHead!invaddrcode)) = gconstFROMHEADER Then
    'Print address from sop_header for first invoice line
    qsql = "SELECT invadd1,invadd2,invadd3,invadd4,invadd5,invpostcode FROM dbo_sop_header" & _
        " WHERE orderno='" + Trim(rsSiDet!orderNo) + "'"
    Set rsInvPAdr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsInvPAdr.EOF And rsInvPAdr.BOF Then
        MsgBox "Cannot find order header for order number " + Trim(rsSiDet!orderNo), vbOKOnly, "Missing Data"
    Else
        With rsInvPAdr
        
        Printer.CurrentX = address_indent
        Printer.Print Trim(!invadd2)
                
        Printer.CurrentX = address_indent
        Printer.Print Trim(!invadd3)
                
        Printer.CurrentX = address_indent
        Printer.Print Trim(!invadd4)
                
        Printer.CurrentX = address_indent
        Printer.Print Trim(!invadd5) + " " + Trim(!invpostcode)
        End With
    End If
Else
    'Use Dynamics address
    With rsInvPAdr
    
    Printer.CurrentX = address_indent
    Printer.Print Trim(!CNTCPRSN)
        
    Printer.CurrentX = address_indent
    Printer.Print Trim(!ADDRESS1)
        
    Printer.CurrentX = address_indent
    Printer.Print Trim(!ADDRESS2)
       
    Printer.CurrentX = address_indent
    Printer.Print Trim(!City)
        
    Printer.CurrentX = address_indent
    Printer.Print Trim(!Zip)
    End With
End If
End Sub


Sub fold_marks()
Printer.Line (0, 4500)-Step(100, 0)
Printer.Line (Printer.ScaleWidth - 100, 4500)-Step(100, 0)
End Sub

Public Function netBPafterDiscounts(grossGBP As Currency, disc1 As Currency, disc2 As Currency, disc3 As Currency) As Currency

netBPafterDiscounts = grossGBP

If disc1 <> 0 Then netBPafterDiscounts = Format(netBPafterDiscounts * (100 - disc1) / 100, "0.00")
If disc2 <> 0 Then netBPafterDiscounts = Format(netBPafterDiscounts * (100 - disc2) / 100, "0.00")
If disc3 <> 0 Then netBPafterDiscounts = Format(netBPafterDiscounts * (100 - disc3) / 100, "0.00")

End Function

Public Function nextTempBPInvoiceNo() As String

' returns the next temporary BP Invoice Number from dbo_sysnos
' and increments the system record

qsql = "SELECT numval FROM dbo_sysnos WHERE numcode='TMPBPIV'"
Set rsSysNos = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSysNos.BOF And rsSysNos.EOF Then
    MsgBox "Cannot find SYSNOS record for TMPBPIV, cannot create BP invoices", vbOKOnly, "Setup Problem"
    Exit Function
End If
nextTempBPInvoiceNo = Trim(gstrBranchNumber) + Trim(Str(rsSysNos!numval))

TSQL = "UPDATE dbo_sysnos SET numval=" + Trim(Str(rsSysNos!numval + 1)) + " WHERE numcode='TMPBPIV'"
dbCM.Execute TSQL, dbSeeChanges '+ dbSQLPassThrough
End Function

Public Sub OfficePrintNEW(x As Single)

Helvetica (10)

Printer.CurrentY = Printer.CurrentY + 50
Printer.CurrentX = x

With rsBranch
    'If Trim(llun(!addr1)) <> "" Then
    Printer.CurrentX = x
    Printer.Print "Taylor Maxwell & Co Ltd"
    Printer.CurrentX = x
    Printer.Print "Taylor Maxwell House" 'Trim(!addr1)
    'End If
    'If Trim(llun(!addr2)) <> "" Then
    Printer.CurrentX = x
    Printer.Print "The Promenade" 'Trim(!addr2)
    'End If
    'If Trim(llun(!addr3)) <> "" Then
    Printer.CurrentX = x
    Printer.Print "Clifton" 'Trim(!addr3)
    'End If
    'If Trim(llun(!addr4)) <> "" Then
    Printer.CurrentX = x
    Printer.Print "Bristol" 'Trim(!addr4)
    'End If
    'If Trim(llun(!telephone)) <> "" Then
    Printer.CurrentX = x
    Printer.Print "BS8 3NW"
    'Printer.CurrentX = x + 400
    'Printer.Print Trim(!telephone)
    'End If
'    If Trim(llun(!fax)) <> "" Then
'    Printer.CurrentX = x
'    Printer.Print "Fax:";
'    Printer.CurrentX = x + 400
'    Printer.Print Trim(!fax)
'    End If
End With

End Sub

Public Sub OfficePrint(x As Single)

Helvetica (9)

Printer.CurrentY = Printer.CurrentY + 50
Printer.CurrentX = x

With rsBranch
    If Trim(llun(!addr1)) <> "" Then
    Printer.Print Trim(!addr1)
    Printer.CurrentX = x
    End If
    If Trim(llun(!addr2)) <> "" Then
    Printer.Print Trim(!addr2)
    Printer.CurrentX = x
    End If
    If Trim(llun(!addr3)) <> "" Then
    Printer.Print Trim(!addr3)
    Printer.CurrentX = x
    End If
    If Trim(llun(!addr4)) <> "" Then
    Printer.Print Trim(!addr4)
    Printer.CurrentX = x
    End If
    If Trim(llun(!telephone)) <> "" Then
    Printer.Print "T/  " + Trim(!telephone)
    Printer.CurrentX = x
    End If
    If Trim(llun(!fax)) <> "" Then
    Printer.Print "F/  " + Trim(!fax)
    End If
End With

End Sub
'
Public Function paymentdate(termsID As String, invoiceDate As Date) As Date
Dim ctmp As String ' is ctmp used outside this routine ?
' this function returns the payment due date for an invoice

Select Case Trim(termsID)
        Case "BOE60"
            paymentdate = invoiceDate + 60
        Case "BOE75"
            paymentdate = invoiceDate + 75
        Case "BOE90"
            paymentdate = invoiceDate + 90
        Case "NETT30"
            paymentdate = invoiceDate + 30
        Case "PBD"
            paymentdate = invoiceDate
        Case "EOM_FOLLOWING", "EOM _FOLLOWING", "EOM FOLLOWING"
            Select Case Month(invoiceDate)
            Case 1, 3, 5, 7, 8, 10, 12
                ctmp = "31/" + Trim(Str(Month(invoiceDate))) + "/" + Trim(Str(Year(invoiceDate)))
                paymentdate = DateAdd("m", 1, CDate(ctmp))
            Case 4, 6, 9, 11
                ctmp = "30/" + Trim(Str(Month(invoiceDate))) + "/" + Trim(Str(Year(invoiceDate)))
                paymentdate = DateAdd("m", 1, CDate(ctmp))
                paymentdate = "31/" + Str(Month(paymentdate)) + Str(Year(paymentdate))
            Case 2
                If Year(invoiceDate) Mod 4 <> 0 Then
                    ctmp = "28/" + Trim(Str(Month(invoiceDate))) + "/" + Trim(Str(Year(invoiceDate)))
                Else 'LEAP YEAR
                    ctmp = "29/" + Trim(Str(Month(invoiceDate))) + "/" + Trim(Str(Year(invoiceDate)))
                End If
                paymentdate = "31/3/" + Trim(Str(Year(invoiceDate)))
                'SET IT TO LAST DAY OF MARCH
            Case Else
                paymentdate = DateAdd("m", 1, Now)
            End Select
        Case Else
            paymentdate = invoiceDate
        End Select

End Function

Public Sub PrintBricksByWorks(Supplier)

Call getSupplier(Supplier)
If Not OK Then Exit Sub

Printer.Print rsSupplier!VENDNAME
Printer.Print

' get all works for this supplier

Call getWorksOneSupplier(Supplier)
If Not OK Then Exit Sub

With rsWorks

' process each works

Do Until .EOF
    If Trim(!State) = "X" Then GoTo next_works
    If Trim(!adrscode) = "REMIT" Then GoTo next_works
    If Left(!adrscode, 11) = "SALESOFFICE" Then GoTo next_works
    
    ' print works name
    
    Printer.Print Format(!State, "0000");
    Printer.CurrentX = 1500
    Printer.Print !adrscode
    
    ' get all bricks for this works
    
    Call getBricks(Format(!State, "0000"))
    If Not OK Then GoTo next_works
    With rsBrick
        Do Until .EOF
            If !ARCHIVED Then GoTo next_brick
            'MsgBox Mid(!TMREF, 5, 1), , !TMREF
            If Mid(!TMREF, 5, 1) = "9" Then
                Printer.FontBold = True
            Else
                Printer.FontBold = False
            End If
            Printer.CurrentX = 1500
            Printer.Print !TMREF;
            Printer.CurrentX = 3000
            Printer.Print !prodname;
            Printer.CurrentX = 7000
            If Not IsNull(!EANCode) Then Printer.Print !EANCode;
            Printer.Print
            Printer.FontBold = False
next_brick:
            .MoveNext
        Loop
    End With
    
    
next_works:
.MoveNext
Loop
End With

Printer.EndDoc

End Sub

Public Sub getSupplier(supplierCode)
OK = False
qsql = "SELECT * FROM PM00200 WHERE VENDORID ='" & Left(supplierCode, 10) & "'"
Set rsSupplier = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSupplier.BOF And rsSupplier.EOF Then
    MsgBox "Supplier '" & Trim(supplierCode) & "' not in Dynamics", vbCritical + vbOKOnly, "Cant post"
    Exit Sub
End If
OK = True
End Sub
Public Sub getWorksOneSupplier(supplierCode)
OK = False
qsql = "SELECT * FROM PM00300 WHERE VENDORID ='" & Left(supplierCode, 10) & "'"
qsql = qsql & " ORDER BY ADRSCODE"
Set rsWorks = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsWorks.BOF And rsWorks.EOF Then
    MsgBox "Works for '" & Trim(supplierCode) & "' not in Dynamics", vbCritical + vbOKOnly, "Cant print"
    Exit Sub
End If
OK = True
End Sub
Public Sub getWorks(supplierCode, worksName)
OK = False
qsql = "SELECT * FROM PM00300 WHERE VENDORID ='" & Left(supplierCode, 10) & "'"
qsql = qsql & " AND ADRSCODE = '" & worksName & "'"
qsql = qsql & " ORDER BY ADRSCODE"
Set rsWorks = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsWorks.BOF And rsWorks.EOF Then
    MsgBox "Works for '" & Trim(supplierCode) & "' not in Dynamics", vbCritical + vbOKOnly, "Cant print"
    Exit Sub
End If
OK = True
End Sub
'
Public Sub getBrickBYSupplierCode(supplierProductCode As String)

OK = False

'Our Supplier Product code field is 15 characters
qsql = "SELECT * FROM dbo_Bricks WHERE supplierRef = '" & Trim(supplierProductCode) & "' AND ARCHIVED = 0"
'qsql = "SELECT * FROM dbo_Bricks WHERE supplierRef = '" & Right(supplierProductCode, 15) & "'"
Set rsBrick = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsBrick.BOF And rsBrick.EOF Then Exit Sub

OK = True

End Sub

Public Sub getBrickBYSupplierCode2(supplierProductCode As String)

OK = False

'Our Supplier Product code field is 15 characters
qsql = "SELECT * FROM dbo_Bricks WHERE supplierRef2 = '" & Trim(supplierProductCode) & "' AND ARCHIVED = 0"
Set rsBrick = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsBrick.BOF And rsBrick.EOF Then Exit Sub

OK = True

End Sub

Public Sub getBrickBYSupplierCode3(supplierProductCode As String)

OK = False

'Our Supplier Product code field is 15 characters
qsql = "SELECT * FROM dbo_Bricks WHERE supplierRef3 = '" & Trim(supplierProductCode) & "' AND ARCHIVED = 0"
Set rsBrick = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsBrick.BOF And rsBrick.EOF Then Exit Sub

OK = True

End Sub

Public Sub getBricks(worksCode As String)
OK = False
qsql = "SELECT * FROM dbo_bricks WHERE TMREF LIKE '" & worksCode & "*" & "'"
qsql = qsql & " ORDER BY PRODNAME"
Set rsBrick = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsBrick.BOF And rsBrick.EOF Then
    
    Exit Sub
End If
OK = True
End Sub
Public Sub printEDIinvoice(Supplier, InvoiceNo, InvoiceTitle As String)
Dim StorePaperPrinter As String
Dim FileLocation As String
Dim FileName As String
Dim GrossTotal As Currency
Dim TaxPointDate As String
Dim branchname As String

'Store the users current default printer
StorePaperPrinter = Printer.DeviceName

Screen.MousePointer = 11

' get the invoice header is already in rsEDIInvoiceHead

' get the invoice lines into rsEDIInvoiceTempLine which has to be used because
' is the master recordset when this is called EDIInvoiceCheck

qsql = "SELECT * FROM dbo_EDI_in_Invoice_line"
qsql = qsql & " WHERE BuyersCodeForsupplier = '" & Supplier & "'"
qsql = qsql & " AND SuppliersInvoiceNumber = '" & Trim(InvoiceNo) & "'"
Set rsEDIInvoiceTempLine = dbCM.OpenRecordset(qsql, dbOpenDynaset, dbSeeChanges)
With rsEDIInvoiceTempLine
    If .BOF And .EOF Then
        MsgBox InvoiceNo, , "No lines found for this invoice"
        Exit Sub
    End If
    .MoveFirst

    'Check for imported files, so they can be saved
    If InStr(1, InvoiceTitle, "IMPORTED") Then
        'Set branch name
        branchname = GetBranchNameFromLetters(Trim(Left(!BuyersOrderNumber, 2)))
        
        'Check computer
'        Select Case ComputerName
'            Case "TM02027", "TM02216"
                ' TS or IRIS
                'FileLocation = "\\tsclient\C\Users\" & DBUser ' & Environ("HOMEPATH")
                'If DBUser = "VLW" Then FileLocation = FileLocation & ".TAYMAX"
'            Case Else
'                ' Normal PC
'        End Select
        
        'Set File Location
        'FileLocation = FileLocation & "\OneDrive - Brickability Group Plc\Documents - Invoicing\BrickAdmin\Offices\" & branchname & "\Invoices Processed\"
        'FileLocation = "Z:\Taylor Maxwell\Invoicing\BrickAdmin\Offices\" & branchname & "\Invoices Processed\"
        'LRU: HUB-720 EJP - Updated output path of EDI imports.
        FileLocation = "Z:\Taylor Maxwell\Invoicing\TMCL Invoicing\9.Processed Invoices\" & Supplier & "\"
        
        'If Len(Dir$(FileLocation)) = 0 Then
        '    MkDir (FileLocation)
        'End If
            
        'Get further details
        Call BPEDIInbox.GetMoreEdiDetails(Trim(!BuyersCodeForSupplier), Trim(!SuppliersInvoiceNumber), Trim(!BuyersOrderNumber), TaxPointDate, 0, 0, GrossTotal, "", 0)
        
        'Replace / with -
        TaxPointDate = Replace(TaxPointDate, "/", "-")
    
        'Set File Name
        FileName = Trim(!BuyersCodeForSupplier) & "_" & Trim(!BuyersOrderNumber) & "_" & Trim(!SuppliersInvoiceNumber) & "_" & GrossTotal & ".pdf"
        
    
        'Set the printer to Bullzip.
        Call SetPrinterToBullzip
        DoEvents
        'Set up Bullzip so it doesn't come up onscreen.
        Call SetupBullzip(FileLocation, FileName)
        DoEvents
    End If
    
    Call getEDIinHeader(Supplier, InvoiceNo)
    If Trim(rsEDIInvoiceHead!doctype) = "C" Then
        gboolEDICredit = True
    Else
        gboolEDICredit = False
    End If
    
    Call EDIHeaderPrint(InvoiceTitle)
    
    ' Print the Column headings
    Call EDIColumnHeadingsPrint
    
    ' process all the lines
    
    Do Until .EOF
        
        Call EDILinePrint(!BuyersCallOffNumber)
        
        .MoveNext
    Loop

End With ' rsEDIInvoiceLine

Call EDITotalPrint(10000, Supplier)

Call EDIPrintSupplierFooter(Supplier)

'Check for imported
If InStr(1, InvoiceTitle, "IMPORTED") Then
    Printer.EndDoc
    
    'Set the printer back whatever it was before the emailing started.
    If Printer.DeviceName <> StorePaperPrinter Then
        Call SetPaperPrinter(StorePaperPrinter)
        DoEvents
    End If
Else
    Printer.NewPage
End If


prog_exit:
Screen.MousePointer = 1

Exit Sub
End Sub '
Public Function printwanted(orient As Integer) As Boolean
On Error GoTo error_handler ' required for cancel button

  printwanted = True
  
  ' end any existing printing
  Printer.EndDoc
    
  menu.CmDialog1.CancelError = True
  menu.CmDialog1.Copies = 1
  menu.CmDialog1.PrinterDefault = True
  
  ' trackdefault seems to be set when cmdialog is first called but cmdialog then sets it off
  ' set it on again so the printer can always be changed
  
  Printer.TrackDefault = True
  menu.CmDialog1.ShowPrinter
  
  Printer.Orientation = orient
  Printer.Copies = menu.CmDialog1.Copies
  DoEvents
  ' MsgBox Printer.DeviceName, , "I am printing " & menu.cmdialog1.Copies & " copies to "
Exit Function

error_handler:
  If ERR = 32755 Then
    printwanted = False
    Screen.MousePointer = 1
    Exit Function
  End If
  MsgBox ERR, , "Printing error"
End Function '
'

'
Public Function regionName(BranchNumber As Integer)
' returns region name for the specified code

Select Case BranchNumber
Case 12, 32
 regionName = "SOUTH WEST"
 
Case 14
 regionName = "WALES"
 
Case 44
 regionName = "NORTHERN"
 
Case 30, 31, 37
 regionName = "SOUTH EAST"
 
Case 21, 22, 47
 regionName = "MIDLANDS"
 
Case 42
 regionName = "SCOTLAND"
 
Case 40
 regionName = "CLADDING"
 
Case 51
 regionName = "NORTH EAST"
 
Case Else
 MsgBox "Region will be left blank", , "Regionname doesnt have a region for branch " & gstrBranchLetters
 regionName = gconstOneSpace
End Select
End Function

Public Sub regionPrint(branchname, x_tab)

Dim little As Integer
Dim kk As Integer

    ' check we have Univers or Arial font for the region
    For kk = 0 To Printer.FontCount - 1
      If Printer.Fonts(kk) = "Univers (W1)" Then
        Printer.FontName = Printer.Fonts(kk)
        GoTo font_ok
      End If
      If Printer.Fonts(kk) = "Univers" Then
        Printer.FontName = Printer.Fonts(kk)
        GoTo font_ok
      End If
      If Printer.Fonts(kk) = "Arial" Then
        Printer.FontName = Printer.Fonts(kk)
        GoTo font_ok
      End If
    Next kk
    MsgBox "Univers font etc doesn't exist - logo aborting"
    Exit Sub
font_ok:
       
    

    Printer.CurrentX = x_tab
    Printer.FontSize = 15
    Printer.FontBold = True
    Select Case UCase(branchname)
    Case "SCOTLAND"
      little = 140
    Case "NORTHERN"
      little = 136
    Case "MIDLANDS"
      little = 140
    Case "WALES"
      Printer.FontSize = 16
      little = 380
    Case "SOUTH WEST"
      little = 68
    Case "SOUTH EAST"
      little = 80
    Case "CLADDING"
      little = 137
    Case "NORTH EAST"
      little = 80
    End Select
    
    ' print each letter with a little space
    For kk = 1 To Len(branchname)
        Printer.Print Mid(branchname, kk, 1);
        mv (little)
    Next kk
    
    
    
    
    Printer.Print
    Printer.FontSize = 7
    Printer.FontBold = False
    Printer.FontSize = 7
    Printer.FontBold = False
    
    If Trim(branchname) = "Cladding" Then GoTo andy
    
    Printer.CurrentX = x_tab
    Printer.CurrentY = Printer.CurrentY + 50
    
    little = 60 ' was 55

    Printer.Print "C";
    mv (little)
    Printer.Print "L";
    mv (little)
    Printer.Print "A";
    mv (little)
    Printer.Print "D";
    mv (little)
    Printer.Print "D";
    mv (little)
    Printer.Print "I";
    mv (little)
    Printer.Print "N";
    mv (little)
    Printer.Print "G";
    mv (little)
    Printer.Print " ";
    mv (little)
    Printer.Print "M";
    mv (little)
    Printer.Print "A";
    mv (little)
    Printer.Print "T";
    mv (little)
    Printer.Print "E";
    mv (little)
    Printer.Print "R";
    mv (little)
    Printer.Print "I";
    mv (little)
    Printer.Print "A";
    mv (little)
    Printer.Print "L";
    mv (little)
    Printer.Print "S";
    
andy:
    Printer.Print
    
End Sub

Public Function roundup(curX As Currency) As Currency
' rounds 1.221 to 1.23 as manufacturers do
' but 1.220 to 1.22
roundup = Format(curX + 0.0049, "0.00")
End Function

Public Sub setSalesSplit(orderNo As String) 'wtf

' this routine sets public integer variable gintsalessplit

    Call getOrderHeader(orderNo)
    If Not OK Then
      gintSalesSplit = 0
      gintSalesSplit2 = 0
    Else
      If IsNull(rsSopHeadeR!Salessplit) Then
            gintSalesSplit = 0
            gintSalesSplit2 = 0
      Else
            gintSalesSplit = Format(rsSopHeadeR!Salessplit, "#######0")
            gintSalesSplit2 = Format(rsSopHeadeR!Salessplit2, "#######0")
      End If
    End If
    
End Sub

Public Function getSalesperson1(ByVal TempIntInv As String) As String

Dim rsGetSalesperson1 As ADODB.Recordset

getSalesperson1 = ""
DoEvents

qsql = "SELECT OrderNo FROM dbo_pidettmp"
qsql = qsql & " WHERE intinvno = '" & Trim(TempIntInv) & "'"
qsql = qsql & " AND branch = '" & gstrBranchNumber & "'"
qsql = qsql & " ORDER BY Seqno ASC"
Set rsGetSalesperson1 = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
DoEvents

If rsGetSalesperson1.BOF And rsGetSalesperson1.EOF Then
getSalesperson1 = ""
Else
    Call getOrderHeader(Trim(llun(rsGetSalesperson1!orderNo)))
    If OK Then
    getSalesperson1 = Trim(llun(rsSopHeadeR!Salesperson1))
    Else
        getSalesperson1 = ""
    End If
End If
DoEvents

End Function

Public Function getOrderNo(ByVal TempIntInv As String) As String

Dim rsGetOrderNo As ADODB.Recordset

getOrderNo = ""
DoEvents

qsql = "SELECT OrderNo FROM dbo_pidettmp"
qsql = qsql & " WHERE intinvno = '" & Trim(TempIntInv) & "'"
qsql = qsql & " AND branch = '" & gstrBranchNumber & "'"
qsql = qsql & " ORDER BY Seqno ASC"
Set rsGetOrderNo = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
DoEvents

If rsGetOrderNo.BOF And rsGetOrderNo.EOF Then
getOrderNo = ""
Else
    getOrderNo = Trim(llun(rsGetOrderNo!orderNo))
End If
DoEvents

End Function

Public Function amendSPVATCode(VATCode, TaxPointDate As Date)

' 27/11/2008 created for VAT change to 15% 1/12/2008
' modified again for change back to 17.5% 1/1/2010
' modified again 7/1/2011 for change to 20.0% from 4/1/2011

' only applies to invoices since all other credits, debits etc must use the VAT rate on the original invoice

' Just before this version goes live all UK customers and addresses will be editted so VAT code = UKOUTPUT20.0%
' Any tax point dates prior to 4/1/2011 will have VAT code overidden here to UKOUTPUT17.5%

' Note that the code is now UKOUTPUT17.5% whereas before 2008 it was UKOUTPUT17.5

amendSPVATCode = VATCode

If Trim(amendSPVATCode) <> "UKOUTPUT20.0%" Then Exit Function

' Get rid of any hh:mm:ss from TaxPointdate
gdteWork = DateSerial(Year(TaxPointDate), Month(TaxPointDate), Day(TaxPointDate))

' If Delivery date prior to 4/1/2011 then change supplier VAT code to 17.5%
' this only applies up to cut-off. from that point we create all invoices with 20.0%

If gdteWork < DateSerial(2011, 1, 4) Then
    ' next line commented out after cutoff so no more 17.5% invoices can be produced
    ' amendSPVATCode = "UKOUTPUT17.5%"
End If

End Function
Public Function amendBPVATCode(VATCode, TaxPointDate As Date)

' 27/11/2008 created for VAT change from 17.5 to 15% 1/12/2008
' modified again for change back to 17.5% 2010
' and again 7/1/2011 for change to 20% on 4th Jan

' only applies to invoices since all other credits, debits etc must use the VAT rate on the original invoice

' Just before this version goes live all UK suppliers and addresses will be editted so VAT code = UKINPUT20.0%
' Any tax point dates prior to 4/1/2011 will have VAT code overidden here to UKINPUT17.5%

amendBPVATCode = VATCode

' we are only interested in the UK VAT code

If Trim(amendBPVATCode) <> "UKINPUT20.0%" Then Exit Function

' this is a UK VAT supplier

' Get rid of any hh:mm:ss from TaxPointdate
gdteWork = DateSerial(Year(TaxPointDate), Month(TaxPointDate), Day(TaxPointDate))

' If Delivery date prior to 4/1/2011 then change supplier VAT code to 17.5%

If gdteWork < DateSerial(2011, 1, 4) Then
    amendBPVATCode = "UKINPUT17.5%"
End If

End Function


 Public Sub TestPMAdviceNoteUnique(Supplier As String, AdviceNote As String)

' initially only used by EDI

' returns true if Supplier/Advice Note is unique

' It is possible but unusual that an Advice Note is invoiced on separate invoices,
' but throw it out for manual attention anyway

OK = False

' invoices posted before will be in pidet
qsql = "SELECT AdviceNote FROM dbo_pidet WHERE SUPPLIER ='" & Supplier & "'"
qsql = qsql & " AND AdviceNote = '" & AdviceNote & "'"
Set rsPiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPiDet.EOF And rsPiDet.BOF Then
Else
  Exit Sub
End If

' invoices posted in this batch will be in pidettmp
qsql = "SELECT AdviceNote FROM dbo_pidettmp WHERE SUPPLIER ='" & Supplier & "'"
qsql = qsql & " AND AdviceNote = '" & AdviceNote & "'"
Set rsPiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPiDet.EOF And rsPiDet.BOF Then
Else
  Exit Sub
End If

OK = True ' shows it is unique OK

End Sub
Public Sub TestRMAdviceNoteUnique(Supplier As String, AdviceNote As String, bothTables As Boolean)

' initially only used by EDI

' returns true if Supplier/Advice Note is unique in Sales side

' It is possible but unusual that an Advice Note is invoiced on separate invoices,
' but throw it out for manual attention anyway

OK = False

' invoices posted before today will be in sidet
qsql = "SELECT AdviceNote FROM dbo_sidet WHERE SUPPLIER ='" & Supplier & "'"
qsql = qsql & " AND AdviceNote = '" & AdviceNote & "'"

If Supplier = "TAYLOR0001" Then
qsql = qsql & " AND Branch = '" & AdviceNote & "'"
End If

Set rsSiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSiDet.EOF And rsSiDet.BOF Then
Else
  Exit Sub
End If

' only search both tables for new records.
' if editing an existing invoice it will be expected is sidettmp
If bothTables Then
  OK = True ' shows it is unique
  Exit Sub
End If

' invoices posted in this batch will be in sidettmp
qsql = "SELECT AdviceNote FROM dbo_sidettmp WHERE SUPPLIER ='" & Supplier & "'"
qsql = qsql & " AND AdviceNote = '" & AdviceNote & "'"
Set rsPiDet = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPiDet.EOF And rsPiDet.BOF Then
Else
  Exit Sub
End If

OK = True ' shows it is unique OK

End Sub




Public Sub testuniqueBPInvoice()

' this routine tests that this invoice hasn't been entered already

' note that MakePMVoucherUnique will have made t
End Sub

Function tidyname(tname As String)

' Converts "'" characters in data to
' "`" characters to allow concatenation
' updates

Dim cpos As Integer, fpos As Integer
cpos = 1
Do While cpos <= Len(tname)
    fpos = InStr(cpos, tname, "'")
    If fpos > 0 Then
        Mid(tname, fpos, 1) = "`"
        cpos = fpos + 1
    Else
        Exit Do
    End If
Loop
        
tidyname = tname
        
End Function
        


Public Function getstring(bigstring As String, start_posn As Integer, delimiter As String)
Dim posn_space As Integer

If bigstring = "" Then
  getstring = ""
  GoTo endit
End If
posn_space = InStr(start_posn, bigstring, delimiter)
getstring = Mid(bigstring, start_posn, posn_space - start_posn)

endit:
End Function '
Public Function price(qty As Double, pricePer As Double, Per As String)
' use volume variable to pass volume or area
Select Case RTrim(Per)
Case "l/sum"
    price = pricePer
Case "each", "pallet", "lnm", "sqm", "tonne", "metre", "hour", "m3", "EACH", "m2", "mtrrun", "no", "sqy"
    price = pricePer * qty
Case "1000", "1000.00"
    price = pricePer * qty / 1000
Case "100m", "100", "100.00"
    price = pricePer * qty / 100
Case "10"
    price = pricePer * qty / 10
Case Else
    MsgBox "I Can't yet price in " & Per
    price = 0
End Select

End Function

Public Function PerQty(qty As Currency, volume As Currency, Per As String)
PerQty = 0
End Function


Public Sub setSuppressOff(orderNo)

TSQL = "UPDATE sop_header SET Suppress = 0 WHERE orderno = '" & orderNo & "'"
TMBInvConnection.Execute TSQL ' dbSeeChanges '+ dbSQLPassThrough

End Sub '


Function suppressdecimals(x As Currency) As String
' 1/4/99 add
' suppresses decimal places after . if not required
Dim f1 As String
f1 = "###,##0"
' add 10/6/99
If x > 10000 Then GoTo zzz
If (x * 1000) Mod 10 <> 0 Then
  f1 = "0.000"
ElseIf (x * 100) Mod 10 <> 0 Then
  f1 = "0.00"
ElseIf (x * 10) Mod 10 <> 0 Then
  f1 = "0.0"
Else
  f1 = "###,###"
End If
zzz:
suppressdecimals = Format(x, f1)
End Function

Sub test_key(KeyAscii)

cr_or_tab = False
If KeyAscii = Asc(vbCr) Or KeyAscii = Asc(vbTab) Then
    cr_or_tab = True
    KeyAscii = 0
End If

End Sub
Function AlignRight(print_var As Variant, printchars As Integer)

Dim ix As Integer

If IsNull(print_var) Then print_var = gconstOneSpace
    For ix = 1 To (printchars - Len(print_var))
        Printer.Print " ";
    Next ix
Printer.Print print_var;

End Function
Function AlignOnDecimalPoint(value As Currency, columns As Integer)
Dim print_var As String
Dim ix As Integer
If IsNull(value) Then
    print_var = gconstOneSpace
Else
    print_var = Format(value, "#,###,##0.00")
End If

For ix = 1 To (columns - Len(print_var))
    Printer.Print " ";
Next ix
Printer.Print print_var;
End Function
Public Function TMQuarter(CalendarQuarter As Integer) As String

' returns some text


If Right(CalendarQuarter, 1) = 1 Then
    TMQuarter = (Int(Left(CalendarQuarter, 4)) - 1) & " TM Quarter 4"
    
Else
    TMQuarter = Left(CalendarQuarter, 4)
    TMQuarter = TMQuarter & " TM Quarter " & (Int(Right(CalendarQuarter, 1) - 1))
End If

End Function

Public Function unitprice(qty As Double, lineprice As Double, Per As String)
Dim q As Currency

If qty = 0 Then
    MsgBox "Cannot set unit price if quantity is zero", vbOKOnly, "Invalid Qty"
    Exit Function
End If

Select Case RTrim(Per)
Case "l/sum"
    unitprice = lineprice
Case "each", "pallet", "lnm", "sqm", "tonne", "metre", "m3", "mtrrun", "no", "sqy"
    unitprice = lineprice / qty
Case "1000", "1000.00"
    q = qty / 1000
    unitprice = lineprice / q
Case "100m", "100"
    q = qty / 100
    unitprice = lineprice / q
Case "10"
    q = qty / 10
    unitprice = lineprice / q
Case Else
    MsgBox "I Can't yet price in " & Per
    unitprice = 0
End Select

End Function

Sub Helvetica(i)

Printer.FontName = "Helvetica"
Printer.FontSize = i

End Sub

Public Sub times(i)

Printer.FontName = "Times New Roman"
Printer.FontSize = i

End Sub

Public Function setInvoiceDate(DeliveryDate As Date)

' sets invoice date using the period end dates displayed on the menu screen

setInvoiceDate = Date ' set invoice date to today

' how many periods are open ?
If gdteSLPeriod1EndDate = gdteSLPeriod2EndDate Then
    ' only 1 period open. This is normal after cut off and also for the first few days of a month
    If DeliveryDate < gdteSLPeriod1StartDate Then
        ' delivery date before first day of period so set invoice date to first day of first period
        setInvoiceDate = gdteSLPeriod1StartDate
    Else
        ' leave invoice date as today
    End If
Else
    ' 2 periods open so presume we are in early days of the month
    If DeliveryDate <= gdteSLPeriod1EndDate Then
        ' delivery date before last day of first open period so make it last day of first period
        setInvoiceDate = gdteSLPeriod1EndDate
    Else
        ' leave invoice date as today
    End If
End If

' invoice date cannot be after last day of open periods
If setInvoiceDate > gdteSLPeriod2EndDate Then setInvoiceDate = gdteSLPeriod2EndDate

End Function '
Public Function SetOpenPeriodDates(series As String)

' called once from login

' Sets pubvars PLstartDate and PLEndDate to earliest and latest dates for open periods
' Sets pubvars gdteSLPeriod1StartDate and gdteSLPeriod2EndDate to earliest and latest dates for open periods

' Function returns false if errors or unexpected stuff

Select Case series
Case Is = "SALES"
    
    'Get all open periods into recordset
    ' series 3 is SL
    ' would be better to use pseries_6 as does PL below rather than closed as I
    ' cannot see how closed can be set in Dynamics (Close All ?)
    qsql = "SELECT perioddt,periodid,year1,PERDENDT FROM sy40100 WHERE " & _
        "closed=0 AND series=3 AND forigin=0 AND periodid>0 AND " & _
        "odesctn='Receivables Sales Entry' ORDER BY perioddt"
    Set rsOpenperiods = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsOpenperiods.BOF And rsOpenperiods.EOF Then
        MsgBox "There are no Sales periods open!", vbOKOnly, "Sales Periods"
        SetOpenPeriodDates = False
        Exit Function
    End If
    
    rsOpenperiods.MoveLast
    rsOpenperiods.MoveFirst
    
    ' set first open period start and finish dates
    gdteSLPeriod1StartDate = rsOpenperiods!perioddt
    gdteSLPeriod1EndDate = rsOpenperiods!PERDENDT
    
    ' now goto last open period
    rsOpenperiods.MoveLast
    
    ' Make sure that there is a period following the last open period
    If rsOpenperiods!periodid < 12 Then
        qsql = "SELECT perioddt FROM sy40100 WHERE " & _
            "series=3 AND forigin=0 AND odesctn='Receivables Sales Entry' " & _
            "AND periodid=" + Str(rsOpenperiods!periodid + 1) + " AND " & _
            "year1=" + Str(rsOpenperiods!year1)
    Else
        qsql = "SELECT perioddt FROM sy40100 WHERE " & _
            "series=3 AND forigin=0 AND odesctn='Receivables Sales Entry' " & _
            "AND periodid=1 AND year1=" + Str(rsOpenperiods!year1 + 1)
    End If
    
    Set rsNextPeriod = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsNextPeriod.BOF And rsNextPeriod.EOF Then
        SetOpenPeriodDates = False
        MsgBox "You need to generate year " + Str(rsOpenperiods!year1 + 1) + " in Dynamics now", vbOKOnly, "SL Setup issue"
        Exit Function
    Else
        ' set last open day
        gdteSLPeriod2EndDate = rsNextPeriod!perioddt - 1
        SetOpenPeriodDates = True
    End If
    menu.txtSLStartDate = gdteSLPeriod1StartDate
    menu.txtSLPeriod1EndDate = gdteSLPeriod1EndDate
    menu.txtSlEndDate = gdteSLPeriod2EndDate


'PURCHASE OPEN PERIOD
Case Is = "PURCHASES"
    'Get all open periods into recordset
    'QSQL = "SELECT perioddt,periodid,year1 FROM sy40100 WHERE " & _
    '    "closed=0 AND series=4 AND forigin=0 AND periodid>0 AND " & _
    '    "odesctn='Payables Trn Entry' ORDER BY perioddt"
    ' series 0 is pL
    qsql = "SELECT perioddt,periodid,year1 FROM sy40100 WHERE " & _
        "series=0 AND periodid>0 AND pseries_6=0 ORDER BY perioddt"
    Set rsOpenperiods = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsOpenperiods.BOF And rsOpenperiods.EOF Then
        MsgBox "There are no Purcasing periods open!", vbOKOnly, "Purchasing Periods"
        SetOpenPeriodDates = False
        Exit Function
    End If
    rsOpenperiods.MoveLast
    rsOpenperiods.MoveFirst
    PLStartDate = rsOpenperiods!perioddt
    rsOpenperiods.MoveLast
    
    ' Find the period following the first open period
    ' This restricts the user to only 2 open periods but could easily be changed
    
    If rsOpenperiods!periodid < 12 Then
        ' first period not 12 so just get next one
        qsql = "SELECT * FROM sy40100 WHERE " & _
            "series=0 AND periodid=" & Str(rsOpenperiods!periodid + 1) & " AND " & _
            "year1=" & Str(rsOpenperiods!year1)
    Else
        ' if first open period is 12 then we need to get the next period from next year
        qsql = "SELECT * FROM sy40100 WHERE " & _
            "series=0 AND periodid=1 AND year1=" + Str(rsOpenperiods!year1 + 1)
    End If
    
    Set rsNextPeriod = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
    If rsNextPeriod.BOF And rsNextPeriod.EOF Then
        ' No next period found
        PLEndDate = PLStartDate
        MsgBox "You need to generate year " + Str(rsOpenperiods!year1 + 1) + " in Dynamics now", vbOKOnly, "PL Setup issue"
        Exit Function
    Else
        ' we have a next period but is it open ?
        'If rsNextPeriod!closed Then
        '    MsgBox "Please ask accounts to open the next one now", , "There is only 1 PL Period open"
        '    Exit Function
        'End If
        ' found next period Ok
        PLEndDate = rsNextPeriod!perioddt - 1
        
        SetOpenPeriodDates = True
    End If
    menu.txtPLStartDate = PLStartDate
    menu.txtPLEndDate = PLEndDate
    
End Select

End Function

'
Function SalesPInList(CntrlName As ComboBox, StringSought As String)

Dim nx12 As Integer
For nx12 = 0 To CntrlName.ListCount
    If Trim(StringSought) = Trim(Left(CntrlName.List(nx12), 4)) Then
        SalesPInList = nx12
        Exit Function
    End If
Next nx12
SalesPInList = 0
Exit Function

End Function

Public Sub UKDateCheck(strdate As String, dtdate As Date)

' this routine converts a string that should contain a date into a date type
' the date string must be in UK format
' public variable ok is set to indicate validity

Dim strday As String
Dim intday As Integer
Dim strmonth As String
Dim intmonth As Integer
Dim stryear As String
Dim intyear As Integer

If Not IsDate(strdate) Then GoTo invalid

OK = False

strday = getstring(strdate, 1, "/")
If IsNumeric(strday) Then
 intday = CInt(strday)
Else
 GoTo invalid
End If

strmonth = getstring(strdate, 2 + Len(strday), "/")
If IsNumeric(strmonth) Then
 intmonth = CInt(strmonth)
Else
 GoTo invalid
End If
If intmonth > 12 Then GoTo invalid


stryear = Right(Trim(strdate), Len(strdate) - 2 - Len(strmonth) - Len(strday))
If IsNumeric(stryear) Then
 intyear = CInt(stryear)
Else
 GoTo invalid
End If

' century check
If Right(stryear, 2) > 90 Then intyear = 1900 + Right(stryear, 2)

dtdate = DateSerial(intyear, intmonth, intday)

If Not IsDate(dtdate) Then GoTo invalid
OK = True
Exit Sub

invalid:

End Sub ''
Public Sub getSysNos(sysCode As String)

' reads any record from SysNos table, such as next Invoice No etc

OK = False
qsql = "SELECT NUMVAL FROM dbo_sysnos WHERE NUMCODE = '" & sysCode & "'"
Set rsSysNos = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSysNos.BOF And rsSysNos.EOF Then
  MsgBox "Cannot find  " & sysCode, vbOKOnly, "Missing record from dbo_sysnos"
  Exit Sub
End If
OK = True

End Sub
Public Sub getSysKey(sysCode As String)

' reads any record from SysNos table, such as next Invoice No etc

OK = False
qsql = "SELECT KeyVal FROM dbo_sysKeys WHERE KeyTag = '" & sysCode & "'"
Set rsSysKeys = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsSysKeys.BOF And rsSysKeys.EOF Then
  MsgBox "Cannot find  " & sysCode, vbOKOnly, "Missing record from dbo_syskeys"
  Exit Sub
End If
OK = True
rsSysKeys.MoveFirst
End Sub
Public Sub getTrnLogSPHaulierDateRange(customer As String, fromdate As Date, EndDate As Date, onlygoodsmoved As Boolean, DeliveryType As Integer)
Dim wrkdate As Date


OK = False

' this routine gets lines  from trnlogsp for insurance reports

' Haulage lines are included but there could be arguments to exclude

' customer can be specific or *

' either all records or only where goods have moved

' Shipmthd from trnlogsp is used in tests rther than haulier from the orde header aas this is what actually happened.
' some orders show haulier = COLLECTED but some loads may be delivered by haulier.
' Edinburggh yard orders all start as haulier =COLLECTED but then may be DELIVERED

wrkdate = DateAdd("d", 1, EndDate)

qsql = "SELECT AdviceNote,SupplierCodeAmended,SPLineValGBP,dbo_trnlogsp.OrderNo,TMInvoiceDate,haulier,dbo_trnlogsp.Shipmthd ,CustomerCodeAmended ,dbo_trnlogsp.OriginCountry,dbo_trnlogsp.DorE,dbo_trnlogsp.Works FROM dbo_trnlogsp,dbo_sop_header "
qsql = qsql & " WHERE TMInvoiceDate >= #" & Format(fromdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMInvoiceDate < #" & Format(wrkdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND dbo_trnlogsp.orderno = dbo_sop_header.orderno"

Select Case DeliveryType

Case 1 ' works
    qsql = qsql & " AND dbo_trnlogsp.DorE = 'D'"
    ' qsql = qsql & " AND haulier = 'WORKS'"
Case 2 ' haulier
    qsql = qsql & " AND dbo_trnlogsp.DorE = 'E'"
    qsql = qsql & " AND dbo_trnlogsp.Shipmthd = '" & gconstDELIVERED & "'"
    'qsql = qsql & " AND haulier <> 'WORKS'"
    'qsql = qsql & " AND haulier <> 'COLLECTED'"
Case 3 ' collected
    qsql = qsql & " AND dbo_trnlogsp.DorE = 'E'"
    qsql = qsql & " AND dbo_trnlogsp.Shipmthd <> '" & gconstDELIVERED & "'"
    ' qsql = qsql & " AND haulier = 'COLLECTED'"
Case Else

End Select


' basis of valuation is invoice price to customer so haulage must be included

' exclude haulage lines here if wanted
'qsql = qsql & " AND left(AnalysisCode,1) <> 'H'"

If Trim(customer) = gconstAsterisk Then
Else
    qsql = qsql & " AND CUSTOMERCODEAMENDED = '" & customer & "'"
End If

If onlygoodsmoved Then qsql = qsql & " AND GOODSMOVED"

qsql = qsql & " ORDER BY TMInvoiceDate DESC, SupplierCodeAmended,AdviceNote"

Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenDynaset)
If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then Exit Sub
OK = True

End Sub '
Public Sub getTrnLogSPTotalsDateRange(customer As String, fromdate As Date, EndDate As Date, onlygoodsmoved As Boolean)
Dim wrkdate As Date

OK = False

' this routine gets all lines from trnlogsp for insurance reports
' the cost of external haulage is now included but can be excluded below

' customer can be specific or *

' either all records or only where goods have moved

wrkdate = DateAdd("d", 1, EndDate)

qsql = "SELECT sum(SPLineValGBP) as TotalSP FROM dbo_trnlogsp "
qsql = qsql & " WHERE TMInvoiceDate >= #" & Format(fromdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMInvoiceDate < #" & Format(wrkdate, "mm/dd/yyyy") & "#"



' basis of valuation is invoice price to customer so haulage must be included
' exclude haulage lines here if wanted
'qsql = qsql & " AND left(AnalysisCode,1) <> 'H'"

If Trim(customer) = gconstAsterisk Then
Else
    qsql = qsql & " AND CUSTOMERCODEAMENDED = '" & customer & "'"
End If

If onlygoodsmoved Then qsql = qsql & " AND GOODSMOVED"


Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenDynaset)
If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then Exit Sub
rsTrnLogSP.MoveFirst
OK = True

End Sub '

Public Sub getTrnLogSPWorksDateRange(customer As String, fromdate As Date, EndDate As Date, onlygoodsmoved As Boolean)
Dim wrkdate As Date

OK = False

' this routine gets all WORKS & COLLECTED lines from trnlogsp for insurance reports
' the cost of external haulage is also included just to get a reconciliation

' customer can be specific or *

' either all records or only where goods have moved

wrkdate = DateAdd("d", 1, EndDate)

qsql = "SELECT sum(SPLineValGBP) as TotalSP FROM dbo_trnlogsp,dbo_sop_header "
qsql = qsql & " WHERE TMInvoiceDate >= #" & Format(fromdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMInvoiceDate < #" & Format(wrkdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND dbo_trnlogsp.orderno = dbo_sop_header.orderno"

' WORKS haulage is responsibility of manufacturer
qsql = qsql & " AND (haulier = 'WORKS' OR haulier = 'COLLECTED')"

If Trim(customer) = gconstAsterisk Then
Else
    qsql = qsql & " AND CUSTOMERCODEAMENDED = '" & customer & "'"
End If

If onlygoodsmoved Then qsql = qsql & " AND GOODSMOVED"

'qsql = qsql & " ORDER BY TMInvoiceDate "

Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenDynaset)
If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then Exit Sub
rsTrnLogSP.MoveFirst
OK = True

End Sub
Public Sub getTrnLogSPDateRange(customer As String, fromdate As Date, EndDate As Date, onlygoodsmoved As Boolean)
Dim wrkdate As Date

OK = False

' this routine gets all WORKS & COLLECTED lines from trnlogsp for insurance reports
' the cost of external haulage is also included just to get a reconciliation

' customer can be specific or *

' either all records or only where goods have moved

wrkdate = DateAdd("d", 1, EndDate)

qsql = "SELECT sum(SPLineValGBP) as TotalSP FROM dbo_trnlogsp,dbo_sop_header "
qsql = qsql & " WHERE TMInvoiceDate >= #" & Format(fromdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMInvoiceDate < #" & Format(wrkdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND dbo_trnlogsp.orderno = dbo_sop_header.orderno"

' WORKS haulage is responsibility of manufacturer
'qsql = qsql & " AND (haulier = 'WORKS' OR haulier = 'COLLECTED')"

If Trim(customer) = gconstAsterisk Then
Else
    qsql = qsql & " AND CUSTOMERCODEAMENDED = '" & customer & "'"
End If

If onlygoodsmoved Then qsql = qsql & " AND GOODSMOVED"

'qsql = qsql & " ORDER BY TMInvoiceDate "

Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenDynaset)
If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then Exit Sub
rsTrnLogSP.MoveFirst
OK = True

End Sub
Public Sub getTrnLogSPExportsDateRange(fromdate As Date, EndDate As Date, onlygoodsmoved As Boolean)
Dim wrkdate As Date

OK = False

' this routine gets all lines from trnlogsp for insurance reports

' customer delivery address cannot be UNITED KINGDOM or empty

' either all records or only where goods have moved

wrkdate = DateAdd("d", 1, EndDate)

qsql = "SELECT AdviceNote,AnalysisCode,SupplierCodeAmended,BPTHeoLineValGBP,OrderNo,TMInvoiceDate,dbo_trnlogsp.Shipmthd ,CustomerCodeOriginal ,Country FROM dbo_trnlogsp,RM00102 "
qsql = qsql & " WHERE TMInvoiceDate >= #" & Format(fromdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND TMInvoiceDate < #" & Format(wrkdate, "mm/dd/yyyy") & "#"
qsql = qsql & " AND CUSTNMBR = CustomerCodeAmended"
qsql = qsql & " AND ADRSCODE = DelAddrCode"
qsql = qsql & " AND (COUNTRY <> 'UNITED KINGDOM' AND COUNTRY <> '')"

' include haulage lines as we have to report Cost, Insurance and Freight
'qsql = qsql & " AND left(AnalysisCode,1) <> 'H'"

If onlygoodsmoved Then qsql = qsql & " AND GOODSMOVED"

qsql = qsql & " ORDER BY TMInvoiceDate DESC, SupplierCodeAmended,AdviceNote"

Set rsTrnLogSP = dbCM.OpenRecordset(qsql, dbOpenDynaset)
If rsTrnLogSP.BOF And rsTrnLogSP.EOF Then Exit Sub
OK = True

End Sub '
Public Function getVatRate(VATCode) As Currency

' returns the vat rate for a given taxdtlid, taken from Tx00201

OK = False
getVatRate = 0

Dim i As Integer
For i = 1 To UBound(garrTaxCodes)
  If Trim(VATCode) = Trim(garrTaxCodes(i)) Then
    getVatRate = garrTaxRates(i)
    OK = True
    Exit Function
  End If
Next i
'MsgBox VATCode, , "Cant find Tax detail code "

End Function





Public Sub updateTheoLineValGBP(BranchNumber, AdviceNote, orderNo, Line As Integer, Rev As Integer, coff_no As Long, COFF_Suffix As Integer, TrxType As Integer, TheoLineValGBP As Currency, boolAddToExisting As Boolean, ModifBy)

' Change the theoretical GBP for a specified trnlogsp line

' include Rev to exactly match the main key

TSQL = "UPDATE dbo_trnlogsp "
If boolAddToExisting Then
    TSQL = TSQL & " SET BPTheoLinevalGBP = BPTheoLinevalGBP + " & TheoLineValGBP & ","
Else
    TSQL = TSQL & " SET BPTheoLinevalGBP = " & TheoLineValGBP & ","
End If
TSQL = TSQL & " modifdt = '" & Str(Now()) & "',"
TSQL = TSQL & " modifby = '" & ModifBy & "'"
TSQL = TSQL & " WHERE branch = '" & BranchNumber & "'"
TSQL = TSQL & " AND advicenote = '" & AdviceNote & "'"
TSQL = TSQL & " AND orderno = '" & orderNo & "'"
TSQL = TSQL & " AND line = " & Line
TSQL = TSQL & " AND rev = '" & Rev & "'"
TSQL = TSQL & " AND coff_no = " & coff_no
TSQL = TSQL & " AND coff_suffix = " & COFF_Suffix
TSQL = TSQL & " AND trxtype = " & TrxType

dbCM.Execute TSQL, dbSeeChanges '& dbSQLPassThrough
If dbCM.RecordsAffected <> 1 Then
    MsgBox TSQL, , dbCM.RecordsAffected & " Non fatal error - Please do a screen-dump for Andy"
End If
End Sub

Public Function UpToTheSpace(inputString) As String

' this routine returns a string consisting of all the characters in the supplied string
' until the first space character is found

If IsNull(inputString) Then
    UpToTheSpace = ""
    Exit Function
End If

If InStr(inputString, " ") = 0 Then
    UpToTheSpace = Trim(inputString)
    Exit Function
End If
UpToTheSpace = Mid(inputString, 1, InStr(inputString, " ") - 1)

End Function '
Public Function FromTheCharacter(inputString, Character) As String

' this routine returns a string consisting of all the characters in the supplied string
' from the first space character to the end of the string

If IsNull(inputString) Then
    FromTheCharacter = ""
    Exit Function
End If

If InStr(inputString, " ") = 0 Then
    FromTheCharacter = ""
    Exit Function
End If
FromTheCharacter = Mid(inputString, InStr(inputString, Character) + 1)

End Function
Public Function VATRateIsReasonable(SupplierNet As Currency, SupplierVAT As Currency, RateSelected As Currency) As Boolean
    
' 7/1/2009 - more stuff to help with the VAT change to 15%
' returns true or false if vat rate chosen by selecting VAT code is within 1% of the actual
' numeric rate calculated from the supplier invoice or credit

    VATRateIsReasonable = False
    
    If Format((100 * SupplierVAT / SupplierNet), "0") = Int(RateSelected) Then
        
        VATRateIsReasonable = True
        Exit Function
    End If
    
    ' Vat rate doesnt look right
    If MsgBox("You have selected " & RateSelected & "% - Proceed with Save ?", vbYesNo + vbDefaultButton2, "VAT rate from supplier is " & Format(100 * SupplierVAT / SupplierNet, "0.00")) = vbNo Then Exit Function

    ' operator has approved the rate
    VATRateIsReasonable = True

End Function

Public Function verify_string(test_text As String, boxlabel As String) As Boolean
'apostrophe not allowed so make sure it is not passed through!
verify_string = False
If InStr(1, test_text, "'", 0) <> 0 Then
    MsgBox "Apostrophe ' character is not allowed - please delete it", , boxlabel
    Exit Function
End If
If InStr(1, test_text, Chr(34), 0) <> 0 Then
    MsgBox "Quotes character is not allowed - please delete it", , boxlabel
    Exit Function
End If
verify_string = True
End Function
Public Function QuotesRemoved(OriginalString As String)
Dim kk As Integer

' get rid of leading and trailing crap
OriginalString = Trim(OriginalString)
QuotesRemoved = gconstEmptyString

For kk = 1 To Len(OriginalString)

    If Mid(OriginalString, kk, 1) = "'" Then GoTo next_Character
    If Mid(OriginalString, kk, 1) = Chr(34) Then GoTo next_Character
    
    ' this character is ok so add to string
    QuotesRemoved = QuotesRemoved & Mid(OriginalString, kk, 1)
    
next_Character:
Next kk

End Function
'
Public Function SpacesRemoved(OriginalString As String)
Dim kk As Integer

' get rid of leading and trailing crap
OriginalString = Trim(OriginalString)
SpacesRemoved = gconstEmptyString

For kk = 1 To Len(OriginalString)

    If Mid(OriginalString, kk, 1) = " " Then GoTo next_Character
        
    ' this character is ok so add to string
    SpacesRemoved = SpacesRemoved & Mid(OriginalString, kk, 1)
    
next_Character:
Next kk

End Function
'
Public Function CheckDynDocNo(TempDocNo As String)
Dim nI As Integer

qsql = "SELECT docnumbr FROM pm_key_mstr WHERE docnumbr='" + Trim(TempDocNo) + "'"
Set rsPMkeyMstr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPMkeyMstr.EOF And rsPMkeyMstr.BOF Then
    'OK, no duplication
    CheckDynDocNo = Trim(TempDocNo)
    Exit Function
Else
    TempDocNo = Trim(Left(TempDocNo, 19))
    For nI = 1 To 26
        CheckDynDocNo = TempDocNo + Chr(nI + 64)
        qsql = "SELECT docnumbr FROM pm_key_mstr WHERE docnumbr='" + Trim(CheckDynDocNo) + "'"
        Set rsPMkeyMstr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
        If rsPMkeyMstr.EOF And rsPMkeyMstr.BOF Then
            'OK, no duplication
            Exit Function
        End If
    Next nI
End If
    
End Function

Public Function CheckFileExists(strPath As String) As Boolean
If Dir$(strPath) <> "" Then
    CheckFileExists = True
Else
    CheckFileExists = False
End If
End Function
Public Function CheckSalesperson(salesperson As String, branch As Integer) As Boolean
Dim strSQL As String
Dim rsSalesArea As Recordset


CheckSalesperson = False
OtherBranch = False
gstrSalsterr = ""

strSQL = "SELECT * FROM RM00301 WHERE SLPRSNID = '" & Trim(salesperson) & "'"

Set rsSalesArea = dbCM.OpenRecordset(strSQL, dbOpenSnapshot)
If rsSalesArea.BOF And rsSalesArea.EOF Then
    CheckSalesperson = False
Else
    If rsSalesArea!salsterr = branch Then
        CheckSalesperson = True
    Else
        OtherBranch = True
        CheckSalesperson = True
        gstrSalsterr = CStr(rsSalesArea!salsterr)
    End If
End If

Set rsSalesArea = Nothing

End Function

Public Sub TestPMVoucherUnique(TempVoucherNo As String)

' returns OK if the voucher is unique

' On entry to this routine TempVoucherNo should be suppliers invoice number & Suppliers Code appended

' First limit the invoice number to 10 characters. This is probably limited by trnlogbp

OK = False
qsql = "SELECT CNTRLNUM FROM pm_key_mstr WHERE CNTRLNUM='" & Left(TempVoucherNo, 10) & "'"
Set rsPMkeyMstr = dbCM.OpenRecordset(qsql, dbOpenSnapshot)
If rsPMkeyMstr.EOF And rsPMkeyMstr.BOF Then
  OK = True
  Exit Sub
End If
End Sub

Public Sub OpenCloseCallOffs()

Dim sql As String
Dim TempDate As Date
Dim rsTempCoffHeader As Recordset
Dim rsTempTrnlogsp As Recordset
Dim rsTempCoffLine As Recordset

TempDate = "01/03/2008"

'SELECT ALL CALL-OFFS CREATED AFTER 01/03/2008
sql = "SELECT * FROM dbo_coff_header"
sql = sql & " WHERE modifdt >= #" & Format(TempDate, "mm/dd/yyyy") & "#"
Set rsTempCoffHeader = dbCM.OpenRecordset(sql, dbOpenDynaset)
Do While Not rsTempCoffHeader.EOF
'HAS THIS CALL OFF BEEN INVOICED?
sql = "SELECT * FROM dbo_trnlogsp"
sql = sql & " WHERE branch = '" & rsTempCoffHeader!branch & "'"
sql = sql & " AND coff_no = " & rsTempCoffHeader!coff_no
Set rsTempTrnlogsp = dbCM.OpenRecordset(sql, dbOpenDynaset)
If rsTempTrnlogsp.EOF And rsTempTrnlogsp.BOF Then
With rsTempCoffHeader
    .Edit
        !Complete = False
        !ModifDt = Now
        !RecordChanged = 2
    .Update
End With
'UPDATE THE CALL-OFF LINES TO MATCH
sql = "SELECT * FROM dbo_coff_line"
sql = sql & " WHERE branch = '" & rsTempCoffHeader!branch & "'"
sql = sql & " AND coff_no = " & rsTempCoffHeader!coff_no
Set rsTempCoffLine = dbCM.OpenRecordset(sql, dbOpenDynaset)
Do While Not rsTempCoffLine.EOF
With rsTempCoffLine
    .Edit
        !Complete = False
        !ModifDt = Now
        !RecordChanged = 2
    .Update
End With
rsTempCoffLine.MoveNext
Loop
Else
    With rsTempCoffHeader
        .Edit
            !Complete = True
            !ModifDt = Now
            !RecordChanged = 2
        .Update
    End With
    'UPDATE THE CALL-OFF LINES TO MATCH
    sql = "SELECT * FROM dbo_coff_line"
    sql = sql & " WHERE branch = '" & rsTempCoffHeader!branch & "'"
    sql = sql & " AND coff_no = " & rsTempCoffHeader!coff_no
    Set rsTempCoffLine = dbCM.OpenRecordset(sql, dbOpenDynaset)
    Do While Not rsTempCoffLine.EOF
    With rsTempCoffLine
        .Edit
            !Complete = True
            !ModifDt = Now
            !RecordChanged = 2
        .Update
    End With
    rsTempCoffLine.MoveNext
    Loop
End If
rsTempCoffHeader.MoveNext
Loop

MsgBox "COMPLETE!"

End Sub

Public Sub NewDataForTrnlogsp(TempOrder As String, TempLine As String, TempCustBO As String, TempCustSC As String, TempContO As String, TempContA As String, TempContBO As String, TempContSC As String, TempDelAddrCode As String)

'Dim rsInvoices As New ADODB.Recordset
Dim rsOrderHeader As New ADODB.Recordset
Dim rsCustomer As New ADODB.Recordset
Dim rsContractor As New ADODB.Recordset
Dim TempString As String
Dim TempStart As Integer

cmd.ActiveConnection = "DSN=" & gstrCompanyID & "Inv" & ";UID=HUB;PASSWORD=Alls0rts"
cmd.CommandText = "SELECT customer, CustomerBuyingOffice, Contractor, ContractorBuyingOffice, DelAddrCode FROM [sop_header]"
cmd.CommandText = cmd.CommandText & " WHERE orderno = '" & Trim(TempOrder) & "'"
cmd.CommandText = cmd.CommandText & " ORDER BY orderno"
cmd.CommandTimeout = 15
cmd.CommandType = adCmdText
Set rsOrderHeader = cmd.Execute()
If rsOrderHeader.EOF And rsOrderHeader.BOF Then
MsgBox "Cannot find order: " & TempOrder & ", Line: " & TempLine, vbExclamation, "Please note...."
'GoTo NextRecordPlease
End If

TempCustBO = Trim(llun(rsOrderHeader!CustomerBuyingOffice))
TempContO = Trim(llun(rsOrderHeader!Contractor))
TempContA = Trim(llun(rsOrderHeader!Contractor))
TempContBO = Trim(llun(rsOrderHeader!ContractorBuyingOffice))
TempDelAddrCode = Trim(llun(rsOrderHeader!DelAddrCode))

'MsgBox rsOrderHeader!DelAddrCode

cmd.ActiveConnection = "DSN=" & gstrCompanyID & ";UID=HUB;PASSWORD=Alls0rts"
cmd.CommandText = "SELECT GOVINDID FROM [RM00101]"
cmd.CommandText = cmd.CommandText & " WHERE CUSTNMBR = '" & Trim(rsOrderHeader!customer) & "'"
cmd.CommandText = cmd.CommandText & " ORDER BY CUSTNMBR"
cmd.CommandTimeout = 15
cmd.CommandType = adCmdText
Set rsCustomer = cmd.Execute()
'If rsCustomer.EOF And rsCustomer.BOF Then
'MsgBox "Cannot find customer: " & rsInvoices!CustomerCodeAmended, vbExclamation, "Please note...."
'GoTo NextRecordPlease
'End If

If rsCustomer.EOF And rsCustomer.BOF Then
TempContSC = ""
Else
    TempCustSC = Trim(llun(Mid(rsCustomer!GOVINDID, 2, 1)))
End If

cmd.ActiveConnection = "DSN=" & gstrCompanyID & ";UID=HUB;PASSWORD=Alls0rts"
cmd.CommandText = "SELECT GOVINDID FROM [RM00101]"
cmd.CommandText = cmd.CommandText & " WHERE CUSTNMBR = '" & Trim(rsOrderHeader!Contractor) & "'"
cmd.CommandText = cmd.CommandText & " ORDER BY CUSTNMBR"
cmd.CommandTimeout = 15
cmd.CommandType = adCmdText
Set rsContractor = cmd.Execute()
'If rsContractor.EOF And rsContractor.BOF Then
'MsgBox "Cannot find contractor: " & rsOrderHeader!Contractor, vbExclamation, "Please note...."
'GoTo NextRecordPlease
'End If

If rsContractor.EOF And rsContractor.BOF Then
TempContSC = ""
Else
    TempContSC = Trim(llun(Mid(rsContractor!GOVINDID, 2, 1)))
End If

'TempString = Trim(rsOrderHeader!CustomerBuyingOffice) & "/" & _
'             Trim(Mid(rsCustomer!GOVINDID, 2, 1)) & "/" & _
'             Trim(rsOrderHeader!Contractor) & "/" & _
'             Trim(rsOrderHeader!Contractor) & "/" & _
'             Trim(rsOrderHeader!ContractorBuyingOffice) & "/" & _
'             Trim(Mid(rsContractor!GOVINDID, 2, 1)) & "/" & _
'             Trim(rsOrderHeader!DelAddrCode)

'TempStart = 1
'TempCustBO = Mid(TempString, TempStart, InStr(TempStart, TempString, "/") - 1)
'
'TempStart = InStr(TempStart, TempString, "/") + 1
'TempCustSC = Mid(TempString, TempStart, InStr(TempStart, TempString, "/") - TempStart)
'
'TempStart = InStr(TempStart, TempString, "/") + 1
'TempContO = Mid(TempString, TempStart, InStr(TempStart, TempString, "/") - TempStart)
'
'TempStart = InStr(TempStart, TempString, "/") + 1
'TempContA = Mid(TempString, TempStart, InStr(TempStart, TempString, "/") - TempStart)
'
'TempStart = InStr(TempStart, TempString, "/") + 1
'TempContBO = Mid(TempString, TempStart, InStr(TempStart, TempString, "/") - TempStart)
'
'TempStart = InStr(TempStart, TempString, "/") + 1
'TempContSC = Mid(TempString, TempStart, InStr(TempStart, TempString, "/") - TempStart)
'
'TempStart = InStr(TempStart, TempString, "/") + 1
'TempDelAddrCode = Mid(TempString, TempStart)

Set rsOrderHeader = Nothing
Set rsCustomer = Nothing
Set rsContractor = Nothing

'NextRecordPlease:
'rsInvoices.MoveNext
'Loop

End Sub

Public Function ActiveCustomer(TempCustomer)

Dim rsTempCustomers As Recordset

qsql = "SELECT INACTIVE FROM RM00101"
qsql = qsql & " WHERE CUSTNMBR = '" & TempCustomer & "'"
qsql = qsql & " ORDER BY CUSTNMBR "
Set rsTempCustomers = dbCM.OpenRecordset(qsql, dbOpenSnapshot)

If rsTempCustomers.EOF And rsTempCustomers.BOF Then
MsgBox "CUSTOMER ERROR!" & Chr(10) & Chr(10) & "Unable to find customer code in RM00101.", vbCritical, "Please note...."
Else
    If rsTempCustomers!INACTIVE <> 0 Then
    ActiveCustomer = False
    Else
        ActiveCustomer = True
    End If
End If

End Function

Public Function LoginVerified(TempUserID As String, TempPassword As String)

'LoginVerified = False
'
''NEW *********************************************************************************************************************************************************
'On Error Resume Next
'
'Dim cn As New ADODB.Connection
'Dim rst As New ADODB.Recordset
'Dim cmd As New ADODB.Command
'Dim GPConnObj As GPConn.GPConnection
'Dim RetCode As Long
'
''Create and initialize the connection object
'Set GPConnObj = CreateObject("GPConn.GPConnection")
'GPConnObj.Init "TaylorMaxwellCoLtd", "`w72X8UT330587OXHA^40_032%488s549`75b-"
'
''Create the connection
'GPConnObj.ADOConnect cn, "msdasql", "Dynamics", TempUserID, TempPassword, RetCode 'for testing Dynamics  GP 2015
'
''Check for a failed login
'If (RetCode And GPConn.FailedLogin) = GPConn.FailedLogin Then
'LoginVerified = False
''MsgBox "LOGIN FAILED!" & Chr(10) & Chr(10) & "Please try again.", vbExclamation, "Please note...."
''txtPassword.SetFocus
'Else
'    'Set connection properties
'    cn.CursorLocation = adUseClient
'    'cn.DefaultDatabase = "TMBInv"
'    'Create a command to select all customers
'    cmd.ActiveConnection = cn
'    cmd.CommandType = adCmdText
'    cmd.CommandText = "Select * From SY01400"
'    Set rst = cmd.Execute
    'Display the number of records retrieved
    LoginVerified = True
    'MsgBox "LOGIN SUCCESSFUL!" & Chr(10) & Chr(10) & "Found " & rst.RecordCount & " customers in RM00101.", vbInformation, "Please note...."
'    'Close the connection
'    cn.Close
'End If

'OLD *********************************************************************************************************************************************************
'Set DYNAMICSConnection = Nothing
'Set DYNAMICSConnection = New ADODB.Connection
'gstrDYNAMICSConnection = "FRED"
'gstrDYNAMICSConnection = "Driver={SQL Server};Server=192.168.10.2;Uid=sa;Pwd=bowie;Database=DYNAMICS"
'DYNAMICSConnection.Open "Driver={SQL Server};Server=192.168.10.2;Uid=sa;Pwd=bowie;Database=DYNAMICS"
'
'Set rsTM00101 = New ADODB.Recordset
'Set rsPWSuppliers = New ADODB.Recordset
''Set rsTM00101.ActiveConnection = DYNAMICSConnection
''rsTM00101.CursorType = adOpenKeyset
''rsTM00101.LockType = adLockBatchOptimistic
'rsTM00101.Open "SELECT * FROM TM00101 WHERE UserID = '" & UCase(Trim(Login.txtUserid)) & "'", gstrDYNAMICSConnection, adOpenKeyset, , adCmdText
'
''rsPWSuppliers.Open "SELECT * FROM PM00200 WHERE VENDORID = 'WESSEX0001'", DYNAMICSConnection
'
'If rsTM00101.EOF And rsTM00101.BOF Then
'MsgBox "USER ID ERROR!" & Chr(10) & Chr(10) & "You are not currently set up to use this program, please contact IT for assistance.", vbCritical, "Please note...."
'Login.txtUserid.SetFocus
'Exit Function
'Else
'    If IsNull(rsTM00101!Password) Or Len(Trim(rsTM00101!Password)) = 0 Then
'        If rsTM00101!UserMustChange = True Then
'        rsTM00101!Password = Trim(Login.txtPwd)
'        rsTM00101!UserMustChange = False
'        rsTM00101!modifdt = Now
'        rsTM00101.UpdateBatch
'        Else
'            MsgBox "PASSWORD ERROR!" & Chr(10) & Chr(10) & "There is no password currently set for this program, please contact IT for assistance.", vbCritical, "Please note...."
'            Login.cmdCancel.SetFocus
'            Exit Function
'        End If
'    Else
'        If Trim(TempPassword) <> Trim(rsTM00101!Password) Then
'        MsgBox "PASSWORD ERROR!" & Chr(10) & Chr(10) & "You have entered an incorrect password, please try again or contact IT for assistance.", vbCritical, "Please note...."
'        Login.txtPwd.SetFocus
'        Exit Function
'        End If
'    End If
'End If
'
'LoginVerified = True

End Function

Public Function HowManyQCRs(ByVal TempOrderNo As String) As Integer

TempOrderNo = gstrBranchLetters & TempOrderNo

qsql$ = "SELECT * FROM dbo_QCRForms"
qsql$ = qsql$ & " WHERE ORDERNO = '" & Trim(TempOrderNo) & "'"
qsql$ = qsql$ & " ORDER BY CoffNo"
Set rsQCRs = dbCM.OpenRecordset(qsql$, dbOpenDynaset, dbSeeChanges)
DBEngine.Idle dbRefreshCache
DBEngine.Idle dbFreeLocks
DoEvents

If rsQCRs.EOF And rsQCRs.BOF Then
HowManyQCRs = 0
Else
    rsQCRs.MoveLast
    rsQCRs.MoveFirst
    HowManyQCRs = rsQCRs.RecordCount
End If

End Function
Public Function YYYYQ(invoiceDate) As Integer
    YYYYQ = CInt(Format(invoiceDate, "yyyy") & Format(invoiceDate, "q"))
End Function

Public Function GetLongDate(ByVal TempDate As Date) As String

Select Case Day(TempDate)
    Case "1", "01", "21", "31"
        GetLongDate = Format(TempDate, "D") & "st " & Format(TempDate, "MMMM YYYY")
    Case "2", "02", "22"
        GetLongDate = Format(TempDate, "D") & "nd " & Format(TempDate, "MMMM YYYY")
    Case "3", "03", "23"
        GetLongDate = Format(TempDate, "D") & "rd " & Format(TempDate, "MMMM YYYY")
    Case Else
        GetLongDate = Format(TempDate, "D") & "th " & Format(TempDate, "MMMM YYYY")
End Select

End Function

Public Sub PrintLogoNEW(ByVal WhichBranch As String, ByVal PrintHeader As Boolean, ByVal PrintAddress As Boolean)

Dim LogoHeight As Single
Dim LogoWidth As Single
Dim LogoTop As Single
Dim LogoLeft As Single

Dim PDF_Adjust As Long

If PrintHeader = True Then
'LogoHeight = 2250
'LogoWidth = 5500
LogoTop = 250

If UCase(Left(Printer.DeviceName, 7)) = "BULLZIP" Then
PDF_Adjust = 100
Else
    PDF_Adjust = 0
End If

LogoLeft = Printer.ScaleWidth - 3900 - PDF_Adjust

menu.picLogo.Picture = LoadPicture("\\tmavdfslgx.file.core.windows.net\tmfileshares\Logos\TMLogo.jpg")
Printer.PaintPicture menu.picLogo, LogoLeft, LogoTop ', LogoWidth, LogoHeight
End If
DoEvents

If PrintAddress = True Then
Printer.FontBold = False
Printer.CurrentY = 1525
Call OfficePrintNEW(Printer.ScaleWidth - 3400 - PDF_Adjust)
End If
DoEvents

End Sub

Public Sub PrintLogo(ByVal WhichBranch As String, ByVal PrintHeader As Boolean, ByVal PrintFooter As Boolean, ByVal PrintAddress As Boolean)

Dim WhichDrive As String
Dim WhichColour As String
Dim LogoHeight As Single
Dim LogoWidth As Single
Dim LogoTop As Single
Dim LogoLeft As Single

WhichDrive = "\\tmavdfslgx.file.core.windows.net\tmfileshares\Logos\TMB\" '"\\192.168.10.4\New TM Logo\Logos\TMB\"

If InStr(1, Printer.DeviceName, "PDF") <> 0 Then
WhichColour = "Blue"
Else
    WhichColour = "Black"
End If

If PrintHeader = True Then
LogoHeight = 2250
LogoWidth = 5500
LogoTop = -225
LogoLeft = 6400


menu.picLogo.Picture = LoadPicture(WhichDrive & WhichColour & "\" & WhichBranch & "H.jpg")
Printer.PaintPicture menu.picLogo, LogoLeft, LogoTop, LogoWidth, LogoHeight

DoEvents
End If

If PrintFooter = True Then
LogoHeight = 4200
LogoWidth = 10200
LogoTop = 12450
LogoLeft = 1700
menu.picLogo.Picture = LoadPicture(WhichDrive & "Blue\" & WhichBranch & "F.jpg ")
Printer.PaintPicture menu.picLogo, LogoLeft, LogoTop, LogoWidth, LogoHeight
DoEvents
End If

If PrintAddress = True Then
Printer.FontBold = False
Printer.CurrentY = 2325 - 300
Call OfficePrint(8625)
End If

End Sub

Public Function GetBONFromOrder(ByVal TempWhich As String, ByVal TempOrder As String, ByVal TempLine As Long) As String

Dim rsRecordset As ADODB.Recordset

TempOrder = Trim(TempOrder)

Select Case TempWhich
    Case "HEAD"
        Set rsRecordset = New ADODB.Recordset
        Set rsRecordset.ActiveConnection = TMBInvConnection
        qsql = "SELECT buyers_order AS BON FROM sop_header"
        qsql = qsql & " WHERE orderno = '" & TempOrder & "'"
        rsRecordset.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
    Case "LINE"
        Set rsRecordset = New ADODB.Recordset
        Set rsRecordset.ActiveConnection = TMBInvConnection
        qsql = "SELECT buyers_order_line AS BON FROM sop_lines"
        qsql = qsql & " WHERE orderno = '" & TempOrder & "'"
        qsql = qsql & " AND line = " & TempLine
        rsRecordset.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
End Select
DoEvents

If rsRecordset.EOF And rsRecordset.BOF Then
GetBONFromOrder = ""
Else
    GetBONFromOrder = Trim(llun(rsRecordset!BON))
End If
DoEvents

rsRecordset.Close
DoEvents

End Function

Public Function GetPlotFromOrder(ByVal TempOrder As String, ByVal TempLine As Long) As String

Dim rsRecordset As ADODB.Recordset

TempOrder = Trim(TempOrder)

Set rsRecordset = New ADODB.Recordset
Set rsRecordset.ActiveConnection = TMBInvConnection
qsql = "SELECT PlotNotes FROM sop_lines"
qsql = qsql & " WHERE orderno = '" & TempOrder & "'"
qsql = qsql & " AND line = " & TempLine
rsRecordset.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsRecordset.EOF And rsRecordset.BOF Then
GetPlotFromOrder = ""
Else
    GetPlotFromOrder = Trim(llun(rsRecordset!PlotNotes))
End If
DoEvents

rsRecordset.Close
DoEvents

End Function

Public Function CurrencySymbol(CurncyID)
' print currency symbol
If IsNull(CurncyID) Then
    CurrencySymbol = "£ #,###,##0.00"
    Exit Function
End If
Select Case CurncyID
Case gconstGBP
    CurrencySymbol = "£ #,###,##0.00"
Case "EUR"
    CurrencySymbol = Chr(128) & " #,###,##0.00"
Case Else
    CurrencySymbol = "#,###,##0.00"
End Select
End Function

Public Function getCurrencySymbol(CurncyID)
' print currency symbol
If IsNull(CurncyID) Then
    getCurrencySymbol = "£"
    Exit Function
End If
Select Case CurncyID
Case gconstGBP
    getCurrencySymbol = "£"
Case "EUR"
    getCurrencySymbol = Chr(128)
Case Else
    getCurrencySymbol = ""
End Select
End Function

Public Sub PrintOurVATCode(OurVATCode)

' created 11/9/07

Select Case Left(OurVATCode, 2)
    Case "IE"
        Printer.Print "VAT No: IE 9661821K";
    Case Else
        Printer.Print "VAT No: GB 433 7113 75";
End Select

End Sub

Public Sub SelectPrinter()
On Error GoTo errhandler
menu.CmDialog1.CancelError = True

PrintOK = False
Printer.TrackDefault = True
menu.CmDialog1.ShowPrinter
Printer.Copies = menu.CmDialog1.Copies
Screen.MousePointer = 1
DoEvents
PrintOK = True

Exit Sub

errhandler:
    
Select Case ERR
Case 32755 '  Dialog Cancelled
    Exit Sub
Case Else
    MsgBox "Unexpected error. Err " & ERR & " : " & Error
End Select
    
End Sub

Public Function GetOUNumberFromCust(ByVal WorkCustomer As String) As String

Dim rsGetOUNumberFromCust As ADODB.Recordset

GetOUNumberFromCust = ""
DoEvents

Set rsGetOUNumberFromCust = New ADODB.Recordset
Set rsGetOUNumberFromCust.ActiveConnection = TMBConnection
qsql = "SELECT CUSTNAME FROM RM00101"
qsql = qsql & " WHERE CUSTNMBR = '" & WorkCustomer & "'"
rsGetOUNumberFromCust.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetOUNumberFromCust.EOF And rsGetOUNumberFromCust.BOF Then
GetOUNumberFromCust = ""
Else
    'debug.print InStr(1, Trim(rsGetOUNumberFromCust!custname), "OU")
    If InStr(1, Trim(rsGetOUNumberFromCust!custname), "OU") > 0 Then
    GetOUNumberFromCust = Trim(Mid(Trim(rsGetOUNumberFromCust!custname), InStr(1, Trim(rsGetOUNumberFromCust!custname), "OU") + 2, 4))
    Else
        GetOUNumberFromCust = ""
    End If
End If
DoEvents

If Len(Trim(GetOUNumberFromCust)) <> 4 Then
GetOUNumberFromCust = ""
End If

End Function

Public Function GetOUNumberFromOrder(ByVal WorkOrder As String) As String

Dim rsGetOUNumberFromOrder As ADODB.Recordset
Dim TempCustomer As String
Dim TempSpecOffice As String

GetOUNumberFromOrder = ""
TempCustomer = ""
TempSpecOffice = ""
DoEvents

Set rsGetOUNumberFromOrder = New ADODB.Recordset
Set rsGetOUNumberFromOrder.ActiveConnection = TMBInvConnection
qsql = "SELECT CustomerCodeAmended, CustomerBuyingOffice FROM trnlogsp"
qsql = qsql & " WHERE OrderNo = '" & WorkOrder & "'"
rsGetOUNumberFromOrder.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetOUNumberFromOrder.EOF And rsGetOUNumberFromOrder.BOF Then
TempCustomer = ""
TempSpecOffice = ""
Else
    TempCustomer = Trim(rsGetOUNumberFromOrder!CustomerCodeAmended)
    TempSpecOffice = Trim(rsGetOUNumberFromOrder!CustomerBuyingOffice)
End If
DoEvents

rsGetOUNumberFromOrder.Close
DoEvents

Set rsGetOUNumberFromOrder = New ADODB.Recordset
Set rsGetOUNumberFromOrder.ActiveConnection = TMBConnection
qsql = "SELECT CNTCPRSN FROM RM00102"
qsql = qsql & " WHERE CUSTNMBR = '" & TempCustomer & "'"
qsql = qsql & " AND ADRSCODE = '" & TempSpecOffice & "'"
qsql = qsql & " AND STATE = 'B'"
rsGetOUNumberFromOrder.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetOUNumberFromOrder.EOF And rsGetOUNumberFromOrder.BOF Then
GetOUNumberFromOrder = ""
Else
    'debug.print InStr(1, Trim(rsGetOUNumberFromOrder!custname), "OU")
    If InStr(1, Trim(rsGetOUNumberFromOrder!CNTCPRSN), "(") > 0 And Right(Trim(rsGetOUNumberFromOrder!CNTCPRSN), 1) = ")" Then
    GetOUNumberFromOrder = Trim(Mid(Trim(rsGetOUNumberFromOrder!CNTCPRSN), InStr(1, Trim(rsGetOUNumberFromOrder!CNTCPRSN), "(") + 1, 4))
    Else
        GetOUNumberFromOrder = ""
    End If
End If
DoEvents

If Len(Trim(GetOUNumberFromOrder)) <> 4 Then
GetOUNumberFromOrder = ""
End If

End Function

Public Function GetOB10Number(ByVal WorkOUNumber As String) As String

Dim rsGetOB10Number As ADODB.Recordset

GetOB10Number = ""
DoEvents

Set rsGetOB10Number = New ADODB.Recordset
Set rsGetOB10Number.ActiveConnection = TMBInvConnection
qsql = "SELECT CustomerNumber FROM customer_operatingunits"
qsql = qsql & " WHERE OperatingUnit = '" & WorkOUNumber & "'"
rsGetOB10Number.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetOB10Number.EOF And rsGetOB10Number.BOF Then
GetOB10Number = ""
Else
    'debug.print Trim(rsGetOB10Number!CustomerNumber)
    GetOB10Number = Trim(rsGetOB10Number!CustomerNumber)
End If
DoEvents

End Function

Public Function GetSalespersonTerr(ByVal TempSalesperson) As String

Dim rsGetSalespersonTerr As ADODB.Recordset

GetSalespersonTerr = ""

Set rsGetSalespersonTerr = New ADODB.Recordset
Set rsGetSalespersonTerr.ActiveConnection = TMBConnection
qsql = "SELECT SALSTERR FROM RM00301"
qsql = qsql & " WHERE SLPRSNID = '" & TempSalesperson & "'"
rsGetSalespersonTerr.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetSalespersonTerr.EOF And rsGetSalespersonTerr.BOF Then
GetSalespersonTerr = ""
Else
    GetSalespersonTerr = Trim(llun(rsGetSalespersonTerr!salsterr))
End If
DoEvents

End Function

Public Function GetSalespersonComm(ByVal TempSalesperson) As Currency

Dim rsGetSalespersonComm As ADODB.Recordset

GetSalespersonComm = 0

Set rsGetSalespersonComm = New ADODB.Recordset
Set rsGetSalespersonComm.ActiveConnection = TMBConnection
qsql = "SELECT PHONE3 FROM RM00301"
qsql = qsql & " WHERE SLPRSNID = '" & TempSalesperson & "'"
rsGetSalespersonComm.Open qsql, gstrTMBConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetSalespersonComm.EOF And rsGetSalespersonComm.BOF Then
GetSalespersonComm = 0
Else
    GetSalespersonComm = LlunNo(rsGetSalespersonComm!PHONE3)
End If
DoEvents

End Function

Public Function GetFirstOrderNoFromTempInvoiceSP(ByVal wrkInvoiceNo As String) As String

Dim rsGetFirstOrderNoFromTempInvoiceSP As ADODB.Recordset

GetFirstOrderNoFromTempInvoiceSP = ""

Set rsGetFirstOrderNoFromTempInvoiceSP = New ADODB.Recordset
Set rsGetFirstOrderNoFromTempInvoiceSP.ActiveConnection = TMBInvConnection
qsql = "SELECT OrderNo FROM sidettmp"
qsql = qsql & " WHERE TMInvoiceNo = '" & wrkInvoiceNo & "'"
rsGetFirstOrderNoFromTempInvoiceSP.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetFirstOrderNoFromTempInvoiceSP.EOF And rsGetFirstOrderNoFromTempInvoiceSP.BOF Then
GetFirstOrderNoFromTempInvoiceSP = ""
Else
    GetFirstOrderNoFromTempInvoiceSP = LlunNo(rsGetFirstOrderNoFromTempInvoiceSP!orderNo)
End If
DoEvents

End Function

Public Function GetFirstOrderNoFromTempInvoiceBP(ByVal wrkInvoiceNo As String) As String

Dim rsGetFirstOrderNoFromTempInvoiceBP As ADODB.Recordset

GetFirstOrderNoFromTempInvoiceBP = ""

Set rsGetFirstOrderNoFromTempInvoiceBP = New ADODB.Recordset
Set rsGetFirstOrderNoFromTempInvoiceBP.ActiveConnection = TMBInvConnection
qsql = "SELECT OrderNo FROM pidettmp"
qsql = qsql & " WHERE IntInvNo = '" & wrkInvoiceNo & "'"
rsGetFirstOrderNoFromTempInvoiceBP.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetFirstOrderNoFromTempInvoiceBP.EOF And rsGetFirstOrderNoFromTempInvoiceBP.BOF Then
GetFirstOrderNoFromTempInvoiceBP = ""
Else
    GetFirstOrderNoFromTempInvoiceBP = LlunNo(rsGetFirstOrderNoFromTempInvoiceBP!orderNo)
End If
DoEvents

End Function

Public Function GetSalesperson1FromOrder(ByVal wrkOrderNo As String) As String

Dim rsGetSalesperson1FromOrder As ADODB.Recordset

GetSalesperson1FromOrder = ""

Set rsGetSalesperson1FromOrder = New ADODB.Recordset
Set rsGetSalesperson1FromOrder.ActiveConnection = TMBInvConnection
qsql = "SELECT salesperson1 FROM sop_header"
qsql = qsql & " WHERE orderno = '" & wrkOrderNo & "'"
rsGetSalesperson1FromOrder.Open qsql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsGetSalesperson1FromOrder.EOF And rsGetSalesperson1FromOrder.BOF Then
GetSalesperson1FromOrder = ""
Else
    GetSalesperson1FromOrder = Trim(llun(rsGetSalesperson1FromOrder!Salesperson1))
End If
DoEvents

End Function

Public Function GetTMCoffNoFromCustCoffNo(ByVal tmpCustCoffNo As String) As String

Dim rsGetTMCoffNoFromCustCoffNo As Recordset
Dim wrkSQL As String

GetTMCoffNoFromCustCoffNo = ""
DoEvents

wrkSQL = "SELECT coff_no FROM dbo_coff_header"
wrkSQL = wrkSQL & " WHERE branch = '" & gstrBranchNumber & "'"
wrkSQL = wrkSQL & " AND CustCoff_No = '" & tmpCustCoffNo & "'"
Set rsGetTMCoffNoFromCustCoffNo = dbCM.OpenRecordset(wrkSQL, dbOpenSnapshot)
DoEvents

If rsGetTMCoffNoFromCustCoffNo.EOF And rsGetTMCoffNoFromCustCoffNo.BOF Then
GetTMCoffNoFromCustCoffNo = tmpCustCoffNo
Else
    GetTMCoffNoFromCustCoffNo = Trim(rsGetTMCoffNoFromCustCoffNo!coff_no)
End If
DoEvents

End Function

Public Function TranslateVehicleType(ByVal WorkType As String) As String

Select Case WorkType
    Case "Tail Lift"
         TranslateVehicleType = "TAIL LIFT"
    Case "Artic"
         TranslateVehicleType = "ARTIC"
    Case "Artic & Crane"
         TranslateVehicleType = "ARTIC+CRNE"
    Case "Artic Open"
         TranslateVehicleType = "ARTIC OPEN"
    Case "Rigid"
         TranslateVehicleType = "RIGID"
    Case "Rigid & Crane"
         TranslateVehicleType = "RIGID+CRNE"
    Case "Rigid & Moffett"
         TranslateVehicleType = "RIGID+MOFF"
    Case "Drawbar"
         TranslateVehicleType = "DRAWBAR"
    Case "Drawbar With Crane"
         TranslateVehicleType = "DRAWB+CRNE"
    Case "MOF Mounty"
         TranslateVehicleType = "MOF MOUNTY"
    Case "Flatbed"
         TranslateVehicleType = "FLATBED"
    Case "Crane"
         TranslateVehicleType = "CRANE"
    Case "Curtain"
         TranslateVehicleType = "CURTAIN"
    Case "Drop & Go"
         TranslateVehicleType = "DROPANDGO"
    Case "Tipper"
         TranslateVehicleType = "TIPPER"
    Case "Any"
         TranslateVehicleType = "ANY"
    Case "Courier"
         TranslateVehicleType = "COURIER"
    Case "Manitou"
         TranslateVehicleType = "MANITOU"
    Case "Urban Artic"
         TranslateVehicleType = "URBANARTIC"
    Case "Pallet Network"
         TranslateVehicleType = "PALLETNET"
    Case "Artic-Retractable Roof"
        TranslateVehicleType = "ARTIC+RETR"
    Case "Artic-Fors Silver"
        TranslateVehicleType = "ARTIC+SILVER"
    Case "Artic-Fors Gold"
        TranslateVehicleType = "ARTIC+GOLD"
    Case "Artic-Fors Bronze"
        TranslateVehicleType = "ARTIC+BRONZE"
    Case Else
        TranslateVehicleType = "" '"ANY"
End Select

End Function

Public Sub UpdateUserLog(ByVal WhichDirection As String)

Dim rsUserLog As ADODB.Recordset

Set rsUserLog = New ADODB.Recordset
Set rsUserLog.ActiveConnection = TMBInvConnection
qsql = "SELECT * From UserLog"
rsUserLog.Open qsql, gstrTMBInvConnection, adOpenStatic, adLockOptimistic, adCmdText
DoEvents

With rsUserLog
    .AddNew
    !UserName = DBUser
    !UserLog = Now
    !InOrOut = WhichDirection
    !Program = "Invoicing"
    .Update
    DoEvents
    
    .Close
End With 'rsUserLog

End Sub

Public Function ComputerName()

'ComputerName = "124.0.1.238"
'Exit Function

Dim StrBuffer As String
Dim LngBufSize As Long
Dim LngStatus As Long
  
LngBufSize = 255
StrBuffer = String$(LngBufSize, " ")
LngStatus = GetComputerName(StrBuffer, LngBufSize)

If LngStatus <> 0 Then
ComputerName = Left(StrBuffer, LngBufSize)
Else
    ComputerName = ""
End If

End Function

Public Function IsCutOff(ByVal lngYear As Long, ByVal lngMonth As Long, ByVal lngDay As Long) As Boolean

Dim rsIsCutOff As ADODB.Recordset
Dim sql As String

IsCutOff = False
DoEvents

Set rsIsCutOff = New ADODB.Recordset
Set rsIsCutOff.ActiveConnection = TMBInvConnection
sql = "SELECT * FROM cut_off_dates"
sql = sql & " WHERE Year = " & lngYear
sql = sql & " AND Month = " & lngMonth
sql = sql & " AND Day = " & lngDay
sql = sql & " AND Active <> 0"
rsIsCutOff.Open sql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsIsCutOff.EOF And rsIsCutOff.BOF Then
IsCutOff = False
Else
    IsCutOff = True
End If
DoEvents

End Function

Public Function WhenCutOff(ByVal lngYear As Long, ByVal lngMonth As Long, ByVal lngDay As Long) As String

Dim rsWhenCutOff As ADODB.Recordset
Dim sql As String

WhenCutOff = False
DoEvents

Set rsWhenCutOff = New ADODB.Recordset
Set rsWhenCutOff.ActiveConnection = TMBInvConnection
sql = "SELECT * FROM cut_off_dates"
sql = sql & " WHERE Year = " & lngYear
sql = sql & " AND Month = " & lngMonth
'SQL = SQL & " AND Day = " & lngDay
sql = sql & " AND Active <> 0"
rsWhenCutOff.Open sql, gstrTMBInvConnection, adOpenForwardOnly, adLockReadOnly, adCmdText
DoEvents

If rsWhenCutOff.EOF And rsWhenCutOff.BOF Then
WhenCutOff = ""
Else
    WhenCutOff = Format(rsWhenCutOff!Day, "00") & "/" & Format(rsWhenCutOff!Month, "00") & "/" & Format(rsWhenCutOff!Year, "00")
End If
DoEvents

End Function

Public Sub SetCellBold(ByVal grdGrid As MSFlexGrid, ByVal intRow As Integer, ByVal intCol As Integer, ByVal bolBold As Boolean)

grdGrid.Row = intRow
grdGrid.Col = intCol
grdGrid.CellFontBold = bolBold
DoEvents

End Sub

Public Sub SetCellBackColour(ByVal grdGrid As MSFlexGrid, ByVal intRow As Integer, ByVal intCol As Integer, ByVal strColour As String)

grdGrid.Row = intRow
grdGrid.Col = intCol
grdGrid.CellBackColor = strColour
DoEvents

End Sub

Public Sub SetCellForeColour(ByVal grdGrid As MSFlexGrid, ByVal intRow As Integer, ByVal intCol As Integer, ByVal strColour As String)

grdGrid.Row = intRow
grdGrid.Col = intCol
grdGrid.CellForeColor = strColour
DoEvents

End Sub
