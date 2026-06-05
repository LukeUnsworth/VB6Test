VERSION 5.00
Begin VB.Form logos 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "logos"
   ClientHeight    =   6450
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   8745
   Icon            =   "logos.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6450
   ScaleWidth      =   8745
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox pictmd 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   3060
      Left            =   360
      Picture         =   "logos.frx":2A8D2
      ScaleHeight     =   3030
      ScaleWidth      =   3960
      TabIndex        =   1
      Top             =   1440
      Width           =   3984
   End
   Begin VB.PictureBox picTMB 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1428
      Left            =   4680
      Picture         =   "logos.frx":3F530
      ScaleHeight     =   1395
      ScaleWidth      =   3465
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   2160
      Width           =   3492
   End
   Begin VB.Label Label2 
      Caption         =   "Paint Image Attributes are 283 wide x 117 deep"
      Height          =   372
      Left            =   4680
      TabIndex        =   3
      Top             =   3840
      Width           =   3972
   End
   Begin VB.Label Label1 
      Caption         =   "Paint/Image/ Attributes are 330 wide x 253 deep"
      Height          =   372
      Left            =   360
      TabIndex        =   2
      Top             =   4680
      Width           =   3972
   End
End
Attribute VB_Name = "logos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub logo1(BranchNumber As Integer, x_tab As Single, y As Single)

Dim little As Integer
Dim kk As Integer
Dim x As Single
Dim branchname As String


' from 2/02 this routine sets x_tab and y for each logo and returns
' them to the calling programs so that other print can be aligned
' with the logo

' note that the physical size of the picture box_tabes doesnt matter
' it is the physical size of the bmp that is used

Select Case gstrCompanyID
Case "TMB"

    ' set required height first
    y = 1500
    ' now set logo width x so it stays in proportion with y
    x = (y * 283) \ 117
    ' now set x coord for printing to start
    x_tab = Printer.ScaleWidth - logos.picTMB.Width - 50
    Printer.PaintPicture logos.picTMB, x_tab, 0, x, y
        
    Printer.CurrentY = y
    
    ' now increase x_tab in an effort to centralise the next lines
    ' under the logo
    x_tab = x_tab + 500
    
    'branchname = regionName(rsBranch!branchcd)
    branchname = regionName(BranchNumber)
    
    Call regionPrint(branchname, x_tab)
    
    Call OfficePrint(x_tab)

    Printer.Print
           
Case "TMD"

    x_tab = Printer.ScaleWidth - logos.pictmd.Width + 350
    
    y = 2530
    Printer.PaintPicture logos.pictmd, x_tab, 0, 3300, y
    
    ' now set ready for next print lines
    x_tab = x_tab + 400
    Printer.CurrentY = y
    
    Call OfficePrint(x_tab)
    
    Printer.CurrentY = y
    Printer.Print
    

End Select

End Sub

