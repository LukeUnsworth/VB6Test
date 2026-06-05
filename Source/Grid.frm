VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmBookCodes 
   Caption         =   "Cheque Amounts By Book Code"
   ClientHeight    =   6345
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   6132
   MaxButton       =   0   'False
   MinButton       =   0   'False
   OleObjectBlob   =   "Grid.dsx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmBookCodes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim HQDB As Database
Dim rsBooks As Recordset
Dim c1, c2, c3, c4, c5, c6, c7, c8, c9, c10, c11, c12 As Currency
Dim c13, c14, c15, c16, c17, c18, c19, c20, c21, c22, c23, c24 As Currency
Dim Supplier As String
Dim SupplierName As String
Dim BookName As String
Dim Brick As Boolean
'Dim UserID As String
'Dim UserPassword As String
Dim WhatDB As String
Dim SQLString As String

Private Sub Book1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book1
End Sub

Private Sub Cheque1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book1
End Sub

Private Sub Book2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book2
End Sub

Private Sub Cheque2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book2
End Sub

Private Sub Book3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book3
End Sub

Private Sub Cheque3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book3
End Sub

Private Sub Book4_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book4
End Sub

Private Sub Cheque4_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book4
End Sub

Private Sub Book5_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book5
End Sub

Private Sub Cheque5_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book5
End Sub

Private Sub Book6_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book6
End Sub

Private Sub Cheque6_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book6
End Sub

Private Sub Book7_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book7
End Sub

Private Sub Cheque7_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book7
End Sub

Private Sub Book8_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book8
End Sub

Private Sub Cheque8_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book8
End Sub

Private Sub Book9_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book9
End Sub

Private Sub Cheque9_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book9
End Sub

Private Sub Book10_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book10
End Sub

Private Sub Cheque10_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book10
End Sub

Private Sub Book11_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book11
End Sub

Private Sub Cheque11_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book11
End Sub

Private Sub Book12_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book12
End Sub

Private Sub Cheque12_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book12
End Sub

Private Sub Book13_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book13
End Sub

Private Sub Cheque13_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book13
End Sub

Private Sub Book14_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book14
End Sub

Private Sub Cheque14_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book14
End Sub

Private Sub Book15_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book15
End Sub

Private Sub Cheque15_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book15
End Sub

Private Sub Book16_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book16
End Sub

Private Sub Cheque16_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book16
End Sub

Private Sub Book17_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book17
End Sub

Private Sub Cheque17_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book17
End Sub

Private Sub Book18_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book18
End Sub

Private Sub Cheque18_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book18
End Sub

Private Sub Book19_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book19
End Sub

Private Sub Cheque19_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book19
End Sub

Private Sub Book20_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book20
End Sub

Private Sub Cheque20_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book20
End Sub

Private Sub Book21_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book21
End Sub

Private Sub Cheque21_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book21
End Sub

Private Sub Book22_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book22
End Sub

Private Sub Cheque22_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book22
End Sub

Private Sub Book23_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book23
End Sub

Private Sub Cheque23_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book23
End Sub

Private Sub Book24_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book24
End Sub

Private Sub Cheque24_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
ChangeBranch Book24
End Sub

Private Sub cmdOK_Click()
Unload Me

End Sub

Private Sub UserForm_Activate()
Screen.MousePointer = fmMousePointerDefault
End Sub

Private Sub UserForm_Initialize()
Dim SQLStatement As String
Dim WhatCode As String
Dim i As Integer
Dim SuppTotal As Currency

Me.MousePointer = fmMousePointerHourGlass

ResetCurrencies
ResetLabels
lstBookCodes.Clear

Supplier = Trim(Left(Holds.cboSupplier, 10))
SupplierName = Trim(Mid(Holds.cboSupplier, 13))

Select Case DBName
    Case "TMB", "TMY", "TMX"
        Brick = True
        If OpenBranchDB = False Then Exit Sub
        SQLStatement = "SELECT tmBranchLetters, branchname FROM dbo_Branch"
        SQLStatement = SQLStatement & " ORDER BY tmBranchLetters ASC" 'regioncode ASC,
        Set rsBooks = dbCM.OpenRecordset(SQLStatement, dbOpenSnapshot)
        rsBooks.MoveFirst
MyLoop:
        If rsBooks.EOF Then GoTo MyExit
        WhatCode = rsBooks("tmBranchLetters")
        BookName = rsBooks("branchname")
        
        For i = 0 To lstBookCodes.ListCount - 1
            If lstBookCodes.List(i) = WhatCode Then
                GoTo NextItem
            End If
        Next i
        lstBookCodes.AddItem WhatCode & " " & BookName
        
NextItem:
        rsBooks.MoveNext
        GoTo MyLoop
    Case Else
        Brick = False
        If Trim(Supplier) = "KRONOS0001" Then
            TimberBooks "K"
        ElseIf Trim(Supplier) = "EUROBL0001" Then
            TimberBooks "E"
        Else
            TimberBooks ""
        End If
End Select

MyExit:

If Brick = True Then
    lstBookCodes.AddItem "Imported from BCT"
    Me.Caption = "Cheque Amounts By Branch Code"
Else
    Me.Caption = "Cheque Amounts By Book Code"
End If

LabelID.Caption = Supplier
If Len(SupplierName) > 15 Then
    LabelSupp.Caption = Left(SupplierName, 11) & "..."
Else
    LabelSupp.Caption = SupplierName
End If
LabelID.ControlTipText = Supplier
LabelSupp.ControlTipText = SupplierName
FillCells (Supplier)
lblTotal.ControlTipText = "Total Cheque Amount for " & SupplierName

SuppTotal = c1 + c2 + c3 + c4 + c5 + c6 + c7 + c8 + c9 + c10 + c11 + c12 + _
    c13 + c14 + c15 + c16 + c17 + c18 + c19 + c20 + c21 + c22 + c23 + c24

lblTotal.Caption = CStr(Format(SuppTotal, "£#,##0.00"))
           
Me.MousePointer = fmMousePointerDefault

Set rsBooks = Nothing

MyEnd:
End Sub

Sub FillCells(Supplier As String)
Dim ChequeTip As String
Dim BookTip As String
Dim InterTip As String
Dim LabelNo As String
Dim ImportTextLabel As Label
Dim ImportValueLabel As Label

If Brick = True Then
    ChequeTip = "Cheque Total for "
    InterTip = " Branch for "
Else
    ChequeTip = "Cheque Total for "
    InterTip = " Book for "
End If

If lstBookCodes.ListCount <> 0 Then
    If lstBookCodes.ListCount > 24 Then
        If Brick = True Then
            MsgBox "There are more than 24 Branches in the Database.  Only the first 24 branches (and their total) will be displayed in the grid." _
                & vbCrLf & "Please inform the IT Department immediately to have more lines added."
        Else
            MsgBox "There are more than 24 Book Codes in the Branch Database.  Only the first 24 codes (and their total) will be displayed in the grid." _
                & vbCrLf & "Please inform the IT Department immediately to have more lines added."
        End If
        GoTo Continue
    End If

Continue:
'1
If (lstBookCodes.ListCount = 1) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book1.Caption = " " & Left(lstBookCodes.List(0), 2)
    Cheque1.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(0), 2))
    Book1.ControlTipText = Trim(Mid(lstBookCodes.List(0), 3))
    BookTip = Trim(Mid(lstBookCodes.List(0), 3))
    Cheque1.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c1 = CCur(Cheque1.Caption)
    If lstBookCodes.ListCount = 1 Then GoTo MyExit
'2
If (lstBookCodes.ListCount = 2) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book2.Caption = " " & Left(lstBookCodes.List(1), 2)
    Cheque2.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(1), 2))
    Book2.ControlTipText = Trim(Mid(lstBookCodes.List(1), 3))
    BookTip = Trim(Mid(lstBookCodes.List(1), 3))
    Cheque2.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c2 = CCur(Cheque2.Caption)
    If lstBookCodes.ListCount = 2 Then GoTo MyExit
'3
If (lstBookCodes.ListCount = 3) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book3.Caption = " " & Left(lstBookCodes.List(2), 2)
    Cheque3.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(2), 2))
    Book3.ControlTipText = Trim(Mid(lstBookCodes.List(2), 3))
    BookTip = Trim(Mid(lstBookCodes.List(2), 3))
    Cheque3.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c3 = CCur(Cheque3.Caption)
    If lstBookCodes.ListCount = 3 Then GoTo MyExit
'4
If (lstBookCodes.ListCount = 4) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book4.Caption = " " & Left(lstBookCodes.List(3), 2)
    Cheque4.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(3), 2))
    Book4.ControlTipText = Trim(Mid(lstBookCodes.List(3), 3))
    BookTip = Trim(Mid(lstBookCodes.List(3), 3))
    Cheque4.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c4 = CCur(Cheque4.Caption)
    If lstBookCodes.ListCount = 4 Then GoTo MyExit
'5
If (lstBookCodes.ListCount = 5) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book5.Caption = " " & Left(lstBookCodes.List(4), 2)
    Cheque5.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(4), 2))
    Book5.ControlTipText = Trim(Mid(lstBookCodes.List(4), 3))
    BookTip = Trim(Mid(lstBookCodes.List(4), 3))
    Cheque5.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c5 = CCur(Cheque5.Caption)
    If lstBookCodes.ListCount = 5 Then GoTo MyExit
'6
If (lstBookCodes.ListCount = 6) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book6.Caption = " " & Left(lstBookCodes.List(5), 2)
    Cheque6.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(5), 2))
    Book6.ControlTipText = Trim(Mid(lstBookCodes.List(5), 3))
    BookTip = Trim(Mid(lstBookCodes.List(5), 3))
    Cheque6.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c6 = CCur(Cheque6.Caption)
    If lstBookCodes.ListCount = 6 Then GoTo MyExit
'7
If (lstBookCodes.ListCount = 7) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book7.Caption = " " & Left(lstBookCodes.List(6), 2)
    Cheque7.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(6), 2))
    Book7.ControlTipText = Trim(Mid(lstBookCodes.List(6), 3))
    BookTip = Trim(Mid(lstBookCodes.List(6), 3))
    Cheque7.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c7 = CCur(Cheque7.Caption)
    If lstBookCodes.ListCount = 7 Then GoTo MyExit
'8
If (lstBookCodes.ListCount = 8) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book8.Caption = " " & Left(lstBookCodes.List(7), 2)
    Cheque8.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(7), 2))
    Book8.ControlTipText = Trim(Mid(lstBookCodes.List(7), 3))
    BookTip = Trim(Mid(lstBookCodes.List(7), 3))
    Cheque8.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c8 = CCur(Cheque8.Caption)
    If lstBookCodes.ListCount = 8 Then GoTo MyExit
'9
If (lstBookCodes.ListCount = 9) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book9.Caption = " " & Left(lstBookCodes.List(8), 2)
    Cheque9.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(8), 2))
    Book9.ControlTipText = Trim(Mid(lstBookCodes.List(8), 3))
    BookTip = Trim(Mid(lstBookCodes.List(8), 3))
    Cheque9.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c9 = CCur(Cheque9.Caption)
    If lstBookCodes.ListCount = 9 Then GoTo MyExit
'10
If (lstBookCodes.ListCount = 10) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book10.Caption = " " & Left(lstBookCodes.List(9), 2)
    Cheque10.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(9), 2))
    Book10.ControlTipText = Trim(Mid(lstBookCodes.List(9), 3))
    BookTip = Trim(Mid(lstBookCodes.List(9), 3))
    Cheque10.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c10 = CCur(Cheque10.Caption)
    If lstBookCodes.ListCount = 10 Then GoTo MyExit
'11
If (lstBookCodes.ListCount = 11) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book11.Caption = " " & Left(lstBookCodes.List(10), 2)
    Cheque11.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(10), 2))
    Book11.ControlTipText = Trim(Mid(lstBookCodes.List(10), 3))
    BookTip = Trim(Mid(lstBookCodes.List(10), 3))
    Cheque11.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c11 = CCur(Cheque11.Caption)
    If lstBookCodes.ListCount = 11 Then GoTo MyExit
'12
If (lstBookCodes.ListCount = 12) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book12.Caption = " " & Left(lstBookCodes.List(11), 2)
    Cheque12.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(11), 2))
    Book12.ControlTipText = Trim(Mid(lstBookCodes.List(11), 3))
    BookTip = Trim(Mid(lstBookCodes.List(11), 3))
    Cheque12.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c12 = CCur(Cheque12.Caption)
    If lstBookCodes.ListCount = 12 Then GoTo MyExit
'13
If (lstBookCodes.ListCount = 13) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book13.Caption = " " & Left(lstBookCodes.List(12), 2)
    Cheque13.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(12), 2))
    Book13.ControlTipText = Trim(Mid(lstBookCodes.List(12), 3))
    BookTip = Trim(Mid(lstBookCodes.List(12), 3))
    Cheque13.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c13 = CCur(Cheque13.Caption)
    If lstBookCodes.ListCount = 13 Then GoTo MyExit
'14
If (lstBookCodes.ListCount = 14) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book14.Caption = " " & Left(lstBookCodes.List(13), 2)
    Cheque14.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(13), 2))
    Book14.ControlTipText = Trim(Mid(lstBookCodes.List(13), 3))
    BookTip = Trim(Mid(lstBookCodes.List(13), 3))
    Cheque14.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c14 = CCur(Cheque14.Caption)
    If lstBookCodes.ListCount = 14 Then GoTo MyExit
'15
If (lstBookCodes.ListCount = 15) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book15.Caption = " " & Left(lstBookCodes.List(14), 2)
    Cheque15.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(14), 2))
    Book15.ControlTipText = Trim(Mid(lstBookCodes.List(14), 3))
    BookTip = Trim(Mid(lstBookCodes.List(14), 3))
    Cheque15.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c15 = CCur(Cheque15.Caption)
    If lstBookCodes.ListCount = 15 Then GoTo MyExit
'16
If (lstBookCodes.ListCount = 16) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book16.Caption = " " & Left(lstBookCodes.List(15), 2)
    Cheque16.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(15), 2))
    Book16.ControlTipText = Trim(Mid(lstBookCodes.List(15), 3))
    BookTip = Trim(Mid(lstBookCodes.List(15), 3))
    Cheque16.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c16 = CCur(Cheque16.Caption)
    If lstBookCodes.ListCount = 16 Then GoTo MyExit
'17
If (lstBookCodes.ListCount = 17) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book17.Caption = " " & Left(lstBookCodes.List(16), 2)
    Cheque17.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(16), 2))
    Book17.ControlTipText = Trim(Mid(lstBookCodes.List(16), 3))
    BookTip = Trim(Mid(lstBookCodes.List(16), 3))
    Cheque17.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c17 = CCur(Cheque17.Caption)
    If lstBookCodes.ListCount = 17 Then GoTo MyExit
'18
If (lstBookCodes.ListCount = 18) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book18.Caption = " " & Left(lstBookCodes.List(17), 2)
    Cheque18.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(17), 2))
    Book18.ControlTipText = Trim(Mid(lstBookCodes.List(17), 3))
    BookTip = Trim(Mid(lstBookCodes.List(17), 3))
    Cheque18.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c18 = CCur(Cheque18.Caption)
    If lstBookCodes.ListCount = 18 Then GoTo MyExit
'19
If (lstBookCodes.ListCount = 19) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book19.Caption = " " & Left(lstBookCodes.List(18), 2)
    Cheque19.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(18), 2))
    Book19.ControlTipText = Trim(Mid(lstBookCodes.List(18), 3))
    BookTip = Trim(Mid(lstBookCodes.List(18), 3))
    Cheque19.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c19 = CCur(Cheque19.Caption)
    If lstBookCodes.ListCount = 19 Then GoTo MyExit
'20
If (lstBookCodes.ListCount = 20) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book20.Caption = " " & Left(lstBookCodes.List(19), 2)
    Cheque20.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(19), 2))
    Book20.ControlTipText = Trim(Mid(lstBookCodes.List(19), 3))
    BookTip = Trim(Mid(lstBookCodes.List(19), 3))
    Cheque20.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c20 = CCur(Cheque20.Caption)
    If lstBookCodes.ListCount = 20 Then GoTo MyExit
'21
If (lstBookCodes.ListCount = 21) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book21.Caption = " " & Left(lstBookCodes.List(20), 2)
    Cheque21.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(20), 2))
    Book21.ControlTipText = Trim(Mid(lstBookCodes.List(20), 3))
    BookTip = Trim(Mid(lstBookCodes.List(20), 3))
    Cheque21.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c21 = CCur(Cheque21.Caption)
    If lstBookCodes.ListCount = 21 Then GoTo MyExit
'22
If (lstBookCodes.ListCount = 22) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book22.Caption = " " & Left(lstBookCodes.List(21), 2)
    Cheque22.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(21), 2))
    Book22.ControlTipText = Trim(Mid(lstBookCodes.List(21), 3))
    BookTip = Trim(Mid(lstBookCodes.List(21), 3))
    Cheque22.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c22 = CCur(Cheque22.Caption)
    If lstBookCodes.ListCount = 22 Then GoTo MyExit
'23
If (lstBookCodes.ListCount = 23) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book23.Caption = " " & Left(lstBookCodes.List(22), 2)
    Cheque23.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(22), 2))
    Book23.ControlTipText = Trim(Mid(lstBookCodes.List(22), 3))
    BookTip = Trim(Mid(lstBookCodes.List(22), 3))
    Cheque23.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c23 = CCur(Cheque23.Caption)
    If lstBookCodes.ListCount = 23 Then GoTo MyExit
'24
If (lstBookCodes.ListCount = 24) And (lstBookCodes.List(lstBookCodes.ListCount - 1) = "Imported from BCT") Then GoTo MyExit
    Book24.Caption = " " & Left(lstBookCodes.List(23), 2)
    Cheque24.Caption = HoldsSearch(Supplier, Left(lstBookCodes.List(23), 2))
    Book24.ControlTipText = Trim(Mid(lstBookCodes.List(23), 3))
    BookTip = Trim(Mid(lstBookCodes.List(23), 3))
    Cheque24.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
    c24 = CCur(Cheque24.Caption)
    If lstBookCodes.ListCount = 24 Then GoTo MyExit
End If

MyExit:
'Now we calculate for Imported BCT Invoices
LabelNo = lstBookCodes.ListCount
BookTip = "Imported Invoices from BCT"
Select Case LabelNo
    Case 1
        Book1.Caption = " " & "Imported"
        Cheque1.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book1.ControlTipText = BookTip
        Cheque1.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c1 = CCur(Cheque1.Caption)
    Case 2
        Book2.Caption = " " & "Imported"
        Cheque2.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book2.ControlTipText = BookTip
        Cheque2.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c2 = CCur(Cheque2.Caption)
    Case 3
        Book3.Caption = " " & "Imported"
        Cheque3.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book3.ControlTipText = BookTip
        Cheque3.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c3 = CCur(Cheque3.Caption)
    Case 4
        Book4.Caption = " " & "Imported"
        Cheque4.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book4.ControlTipText = BookTip
        Cheque4.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c4 = CCur(Cheque4.Caption)
    Case 5
        Book5.Caption = " " & "Imported"
        Cheque5.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book5.ControlTipText = BookTip
        Cheque5.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c5 = CCur(Cheque5.Caption)
    Case 6
        Book6.Caption = " " & "Imported"
        Cheque6.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book6.ControlTipText = BookTip
        Cheque6.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c6 = CCur(Cheque6.Caption)
    Case 7
        Book7.Caption = " " & "Imported"
        Cheque7.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book7.ControlTipText = BookTip
        Cheque7.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c7 = CCur(Cheque7.Caption)
    Case 8
        Book8.Caption = " " & "Imported"
        Cheque8.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book8.ControlTipText = BookTip
        Cheque8.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c8 = CCur(Cheque8.Caption)
    Case 9
        Book9.Caption = " " & "Imported"
        Cheque9.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book9.ControlTipText = BookTip
        Cheque9.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c9 = CCur(Cheque9.Caption)
    Case 10
        Book10.Caption = " " & "Imported"
        Cheque10.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book10.ControlTipText = BookTip
        Cheque10.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c10 = CCur(Cheque10.Caption)
    Case 11
        Book11.Caption = " " & "Imported"
        Cheque11.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book11.ControlTipText = BookTip
        Cheque11.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c11 = CCur(Cheque11.Caption)
    Case 12
        Book12.Caption = " " & "Imported"
        Cheque12.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book12.ControlTipText = BookTip
        Cheque12.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c12 = CCur(Cheque12.Caption)
    Case 13
        Book13.Caption = " " & "Imported"
        Cheque13.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book13.ControlTipText = BookTip
        Cheque13.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c13 = CCur(Cheque13.Caption)
    Case 14
        Book14.Caption = " " & "Imported"
        Cheque14.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book14.ControlTipText = BookTip
        Cheque14.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c14 = CCur(Cheque14.Caption)
    Case 15
        Book15.Caption = " " & "Imported"
        Cheque15.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book15.ControlTipText = BookTip
        Cheque15.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c15 = CCur(Cheque15.Caption)
    Case 16
        Book16.Caption = " " & "Imported"
        Cheque16.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book16.ControlTipText = BookTip
        Cheque16.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c16 = CCur(Cheque16.Caption)
    Case 17
        Book17.Caption = " " & "Imported"
        Cheque17.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book17.ControlTipText = BookTip
        Cheque17.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c17 = CCur(Cheque17.Caption)
    Case 18
        Book18.Caption = " " & "Imported"
        Cheque18.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book18.ControlTipText = BookTip
        Cheque18.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c18 = CCur(Cheque18.Caption)
    Case 19
        Book19.Caption = " " & "Imported"
        Cheque19.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book19.ControlTipText = BookTip
        Cheque19.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c19 = CCur(Cheque19.Caption)
    Case 20
        Book20.Caption = " " & "Imported"
        Cheque20.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book20.ControlTipText = BookTip
        Cheque20.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c20 = CCur(Cheque20.Caption)
    Case 21
        Book21.Caption = " " & "Imported"
        Cheque21.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book21.ControlTipText = BookTip
        Cheque21.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c21 = CCur(Cheque21.Caption)
    Case 22
        Book22.Caption = " " & "Imported"
        Cheque22.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book22.ControlTipText = BookTip
        Cheque22.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c22 = CCur(Cheque22.Caption)
    Case 23
        Book23.Caption = " " & "Imported"
        Cheque23.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book23.ControlTipText = BookTip
        Cheque23.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c23 = CCur(Cheque23.Caption)
    Case 24
        Book24.Caption = " " & "Imported"
        Cheque24.Caption = HoldsSearch(Supplier, "IMPORTED")
        Book24.ControlTipText = BookTip
        Cheque24.ControlTipText = ChequeTip & BookTip & InterTip & SupplierName
        c24 = CCur(Cheque24.Caption)
End Select
End Sub

Function OpenBranchDB() As Boolean
Dim LinkDBPath As String
On Error GoTo myerror

''CurrentUser = ReverseString(GetSetting("MJB Dynamics", "User Information", "User ID"))
''CurrentPassword = ReverseString(GetSetting("MJB Dynamics", "User Information", "User Code"))
'
'LinkDBPath = TablePath & "BranchData\"
'
'WhatDB = WhatCompany(Toolbar.CompanyName.Value) & "Inv"
'
'' Create ODBCDirect Workspace object and open Connection objects.
'
'SQLString = "ODBC;DSN=" + DBName + ";UID=" + DBUser + _
'      ";PWD=" + DBPwd + ";DATABASE=" + DBName + ";"
'
'' delete link database if it exists
'If Not Dir(LinkDBPath + "Linkdb.mdb") = "" Then
' Kill LinkDBPath + "Linkdb.mdb"
'Else
' MkDir LinkDBPath
'End If
'
''Close any previously opened data objects (also closes file handles to linkdb.mdb)
'Set dbBranch = Nothing
'Set wsBranch = Nothing
'
'Set wsBranch = DBEngine.Workspaces(0)
'Set dbBranch = wsBranch.CreateDatabase(LinkDBPath + "Linkdb.mdb", dbLangGeneral, dbVersion30)
'
'Set tbBranch = dbBranch.CreateTableDef("Branch")
'tbBranch.Connect = SQLString
'tbBranch.SourceTableName = "Branch"
'dbBranch.TableDefs.Append tbBranch
'dbBranch.CreateTableDef
'DoEvents
OpenBranchDB = True
Exit Function
myerror:
If Err.Number = 429 Then
    OpenBranchDB = False
ElseIf Err.Number = 75 Then
    OpenBranchDB = False
    RmDir LinkDBPath
Else
    MsgBox "The following error has occurred: " & Err.Number & vbCrLf & Err.Description
    OpenBranchDB = False
End If
MsgBox "Sorry but it is not possible to show the grid at this time."
Unload Me
End Function

Sub TimberBooks(WhatSupp As String)

If WhatSupp = "" Then
    lstBookCodes.AddItem "BR Bristol British/Eire"
    lstBookCodes.AddItem "BT Bristol Imported"
    lstBookCodes.AddItem "TM Bristol Berite"
    lstBookCodes.AddItem "LE Leeds British/Eire"
    lstBookCodes.AddItem "LI Leeds Imported"
    lstBookCodes.AddItem "ST Bristol British/Eire"
    lstBookCodes.AddItem "SI Stirling Imported"
    lstBookCodes.AddItem "CR Cambridge British/Eire"
    lstBookCodes.AddItem "CI Cambridge Imported"
    lstBookCodes.AddItem "HR Horsham British/Eire"
    lstBookCodes.AddItem "HI Horsham Imported"
ElseIf WhatSupp = "K" Then
    If DBName = "TMT" Then
        lstBookCodes.AddItem "KB Bristol Kronospan"
    Else
        lstBookCodes.AddItem "CK Cambridge Kronospan"
        lstBookCodes.AddItem "HK Horsham Kronospan"
    End If
ElseIf WhatSupp = "E" Then
    If DBName = "TMT" Then
        lstBookCodes.AddItem "BT Bristol Imported"
        lstBookCodes.AddItem "LI Leeds Imported"
        lstBookCodes.AddItem "SI Stirling Imported"
    Else
        lstBookCodes.AddItem "HE Horsham Euroblock"
        lstBookCodes.AddItem "HI Horsham Imported"
        lstBookCodes.AddItem "CI Cambridge Imported"
    End If
End If

End Sub

Sub ResetCurrencies()
c1 = 0
c2 = 0
c3 = 0
c4 = 0
c5 = 0
c6 = 0
c7 = 0
c8 = 0
c9 = 0
c10 = 0
c11 = 0
c12 = 0
c13 = 0
c14 = 0
c15 = 0
c16 = 0
c17 = 0
c18 = 0
c19 = 0
c20 = 0
c21 = 0
c22 = 0
c23 = 0
c24 = 0

End Sub

Sub ResetLabels()

Book1.Caption = ""
Cheque1.Caption = ""
Book1.ControlTipText = ""
Cheque1.ControlTipText = ""

Book2.Caption = ""
Cheque2.Caption = ""
Book2.ControlTipText = ""
Cheque2.ControlTipText = ""

Book3.Caption = ""
Cheque3.Caption = ""
Book3.ControlTipText = ""
Cheque3.ControlTipText = ""

Book4.Caption = ""
Cheque4.Caption = ""
Book4.ControlTipText = ""
Cheque4.ControlTipText = ""

Book5.Caption = ""
Cheque5.Caption = ""
Book5.ControlTipText = ""
Cheque5.ControlTipText = ""

Book6.Caption = ""
Cheque6.Caption = ""
Book6.ControlTipText = ""
Cheque6.ControlTipText = ""

Book7.Caption = ""
Cheque7.Caption = ""
Book7.ControlTipText = ""
Cheque7.ControlTipText = ""

Book8.Caption = ""
Cheque8.Caption = ""
Book8.ControlTipText = ""
Cheque8.ControlTipText = ""

Book9.Caption = ""
Cheque9.Caption = ""
Book9.ControlTipText = ""
Cheque9.ControlTipText = ""

Book10.Caption = ""
Cheque10.Caption = ""
Book10.ControlTipText = ""
Cheque10.ControlTipText = ""

Book11.Caption = ""
Cheque11.Caption = ""
Book11.ControlTipText = ""
Cheque11.ControlTipText = ""

Book12.Caption = ""
Cheque12.Caption = ""
Book12.ControlTipText = ""
Cheque12.ControlTipText = ""

Book13.Caption = ""
Cheque13.Caption = ""
Book13.ControlTipText = ""
Cheque13.ControlTipText = ""

Book14.Caption = ""
Cheque14.Caption = ""
Book14.ControlTipText = ""
Cheque14.ControlTipText = ""

Book15.Caption = ""
Cheque15.Caption = ""
Book15.ControlTipText = ""
Cheque15.ControlTipText = ""

Book16.Caption = ""
Cheque16.Caption = ""
Book16.ControlTipText = ""
Cheque16.ControlTipText = ""

Book17.Caption = ""
Cheque17.Caption = ""
Book17.ControlTipText = ""
Cheque17.ControlTipText = ""

Book18.Caption = ""
Cheque18.Caption = ""
Book18.ControlTipText = ""
Cheque18.ControlTipText = ""

Book19.Caption = ""
Cheque19.Caption = ""
Book19.ControlTipText = ""
Cheque19.ControlTipText = ""

Book20.Caption = ""
Cheque20.Caption = ""
Book20.ControlTipText = ""
Cheque20.ControlTipText = ""

Book21.Caption = ""
Cheque21.Caption = ""
Book21.ControlTipText = ""
Cheque21.ControlTipText = ""

Book22.Caption = ""
Cheque22.Caption = ""
Book22.ControlTipText = ""
Cheque22.ControlTipText = ""

Book23.Caption = ""
Cheque23.Caption = ""
Book23.ControlTipText = ""
Cheque23.ControlTipText = ""

Book24.Caption = ""
Cheque24.Caption = ""
Book24.ControlTipText = ""
Cheque24.ControlTipText = ""

LabelID.Caption = ""
LabelSupp.Caption = ""
lblTotal.Caption = ""

End Sub

Sub ChangeBranch(Book As String)
Dim Branch As String
Unload Me
If Book = " Imported" Then
    Branch = "Imported from BCT"
Else
    Branch = ConvertBranch(Trim(Book))
End If
Holds.cboBranch.Text = Branch
Holds.CalcHolds
End Sub

