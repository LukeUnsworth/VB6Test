Attribute VB_Name = "LOGOS"
Option Explicit
'next two declarations made by MJB 25/1/00
Public CopyInvoicePrint As Boolean
Dim tbcontrol As Recordset

Sub logo1(x As Long, y As Long)

Select Case Trim(gstrCompanyID)

Case "TMB"

' little is extra horizontal spacing between each character
Dim little As Integer
Dim end_of_lines As Long
Dim kk As Integer

'If (PreprintedPaper = False And CopyInvoicePrint = False) Then Exit Sub
'If preprintedpaper Then Exit Sub
x = x - 50
little = 90
'On Error GoTo printerr
For kk = 0 To Printer.FontCount - 1
 If Printer.Fonts(kk) = "Goudy Old Style ATT" Then
  Printer.FontName = Printer.Fonts(kk)
  GoTo Goudy_OK
 End If
 If Printer.Fonts(kk) = "Goudy Old Style" Then
  Printer.FontName = Printer.Fonts(kk)
  GoTo Goudy_OK
 End If
Next kk
MsgBox "Goudy font doesn't exist - logo aborting"
Exit Sub
Goudy_OK:
Printer.FontSize = 27
Printer.FontBold = False
Printer.CurrentX = x
Printer.CurrentY = y
Printer.Print "T";
mv (little)
Printer.Print "A";
mv (little)
Printer.Print "Y";
mv (little)
Printer.Print "L";
mv (little)
Printer.Print "O";
mv (little)
Printer.Print "R"
Printer.CurrentX = x
Printer.Print "MAXWELL";
end_of_lines = Printer.CurrentX
Printer.Print
'If CopyInvoicePrint = True Then GoTo f_u_2

f_u_2:

' now print the 2 lines between Taylor & Maxwell

Printer.DrawWidth = 3
Printer.CurrentX = x
Printer.CurrentY = y + 600
Printer.Line -Step(end_of_lines - x, 0)
Printer.CurrentX = x
Printer.CurrentY = y + 650
Printer.Line -Step(end_of_lines - x, 0)
Printer.FontBold = False

Call RegionPrint(Column5 + 1280)
Call OfficePrint(Column5 + 1280)

'------------------------------------------------

Case "TMD"
' Michael Douglas
    y = 2530 ' depth of logo
    Printer.PaintPicture backform.Picture1, x, 0, 3300, y
    Printer.CurrentY = y + 50
    Call OfficePrint(x)
    
End Select
End Sub

Sub mv(i)
Printer.CurrentX = Printer.CurrentX + i
End Sub

Public Sub OfficePrint(x As Long)

times (9)

Printer.CurrentY = Printer.CurrentY + 50
Printer.CurrentX = x

With rsInvPBAdr

If Len(!addr1) <> 0 Then
  Printer.Print !addr1
  Printer.CurrentX = x
End If
If Len(!addr2) <> 0 Then
  Printer.Print !addr2
  Printer.CurrentX = x
End If
If Len(!addr3) <> 0 Then
  Printer.Print !addr3
  Printer.CurrentX = x
End If
If Len(!addr4) <> 0 Then
  Printer.Print !addr4
  Printer.CurrentX = x
End If
If Len(!telephone) <> 0 Then
  Printer.Print "Tel : " + !telephone
  Printer.CurrentX = x
End If
If Len(!fax) <> 0 Then
  Printer.Print "Fax : " + !fax
End If
End With
End Sub
Public Sub RegionPrint(x As Long)
Dim kk As Integer
Dim regionname As String * 20
Dim little As Integer
Dim y_stor As Long

Printer.FontSize = 15
Printer.FontBold = True
Printer.FontName = "Times New Roman"
Printer.FontSize = 15
Printer.CurrentX = x
Printer.CurrentY = 1090

With rsInvPBAdr
Select Case !regioncode
Case 1
 regionname = "SOUTH WEST"
 little = 64 ' was 68
Case 2
 regionname = "WALES"
 Printer.FontSize = 16
 little = 380
Case 3
 regionname = "NORTHERN"
 little = 122
Case 4
 regionname = "SOUTH EAST"
 little = 80
Case 5
 regionname = "MIDLANDS"
 little = 140
Case 6
 regionname = "SCOTLAND"
 little = 133
Case Else
 regionname = "LOCKCLAD"
 little = 137
End Select

For kk = 1 To Len(Trim(regionname))
  Printer.Print Mid(regionname, kk, 1);
  mv (little)
Next kk
Printer.Print

Printer.FontSize = 7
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
MsgBox "Univers etc doesn't exist - logo aborting"
Exit Sub

font_ok:

If regionname = "LOCKCLAD" Then GoTo lockclad

Printer.FontSize = 7
Printer.FontBold = False
Printer.FontSize = 7
Printer.FontBold = False
Printer.CurrentX = x
'Printer.CurrentY = Printer.CurrentY - 20
little = 55 ' was 50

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
Printer.Print "S"


lockclad:
y_stor = Printer.CurrentY
' INVOICING BRANCH ADDRESS - right hand side


End With
End Sub

