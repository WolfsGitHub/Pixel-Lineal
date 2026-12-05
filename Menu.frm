VERSION 5.00
Begin VB.Form frmMenu 
   Caption         =   "frmMenu"
   ClientHeight    =   4284
   ClientLeft      =   5076
   ClientTop       =   12900
   ClientWidth     =   8700
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.4
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Menu.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   357
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   725
   Visible         =   0   'False
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   4
      Left            =   1800
      Picture         =   "Menu.frx":000C
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   52
      Top             =   1200
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   9
      Left            =   7560
      Picture         =   "Menu.frx":0396
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   51
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   3
      Left            =   1800
      Picture         =   "Menu.frx":0720
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   50
      TabStop         =   0   'False
      Top             =   960
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   5
      Left            =   1800
      Picture         =   "Menu.frx":0AAA
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   49
      Top             =   1440
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   11
      Left            =   1800
      Picture         =   "Menu.frx":0E34
      ScaleHeight     =   16
      ScaleMode       =   0  'Benutzerdefiniert
      ScaleWidth      =   16
      TabIndex        =   48
      Top             =   2964
      Width           =   192
   End
   Begin VB.PictureBox picRulerColor 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   0
      Left            =   495
      ScaleHeight     =   14
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   14
      TabIndex        =   47
      Top             =   120
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   8
      Left            =   7260
      Picture         =   "Menu.frx":11BE
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   46
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   7
      Left            =   6924
      Picture         =   "Menu.frx":1548
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   45
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   6
      Left            =   6600
      Picture         =   "Menu.frx":18D2
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   44
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   5
      Left            =   6264
      Picture         =   "Menu.frx":1C5C
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   43
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   4
      Left            =   5940
      Picture         =   "Menu.frx":1FE6
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   42
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   7
      Left            =   1800
      Picture         =   "Menu.frx":2370
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   41
      Top             =   1920
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   8
      Left            =   1800
      Picture         =   "Menu.frx":26FA
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   40
      Top             =   2160
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   10
      Left            =   1800
      Picture         =   "Menu.frx":2A84
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   39
      Top             =   2640
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   9
      Left            =   1800
      Picture         =   "Menu.frx":2E0E
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   38
      Top             =   2400
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   3
      Left            =   5604
      Picture         =   "Menu.frx":3198
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   37
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   2
      Left            =   5280
      Picture         =   "Menu.frx":3522
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   36
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   1
      Left            =   4944
      Picture         =   "Menu.frx":38AC
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   35
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuRuler 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   0
      Left            =   4620
      Picture         =   "Menu.frx":3C36
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   34
      Top             =   2040
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   6
      Left            =   1800
      Picture         =   "Menu.frx":3FC0
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   33
      Top             =   1680
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   2
      Left            =   1800
      Picture         =   "Menu.frx":434A
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   32
      Top             =   696
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   1
      Left            =   1800
      Picture         =   "Menu.frx":46D4
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   31
      Top             =   372
      Width           =   192
   End
   Begin VB.PictureBox picMenuFile 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   0
      Left            =   1800
      Picture         =   "Menu.frx":4A5E
      ScaleHeight     =   16
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   16
      TabIndex        =   30
      Top             =   156
      Width           =   192
   End
   Begin VB.PictureBox picMenuPal 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   0
      Left            =   2310
      Picture         =   "Menu.frx":4DE8
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   199
      TabIndex        =   29
      Top             =   2475
      Width           =   2415
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   19
      Left            =   5610
      Picture         =   "Menu.frx":5012
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   28
      Top             =   1485
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   17
      Left            =   5610
      Picture         =   "Menu.frx":539C
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   27
      Top             =   1155
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   16
      Left            =   5610
      Picture         =   "Menu.frx":5726
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   26
      Top             =   825
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   15
      Left            =   5610
      Picture         =   "Menu.frx":5AB0
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   25
      Top             =   495
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   14
      Left            =   5280
      Picture         =   "Menu.frx":5E3A
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   24
      Top             =   1485
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   12
      Left            =   5280
      Picture         =   "Menu.frx":61C4
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   23
      Top             =   1155
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   11
      Left            =   5280
      Picture         =   "Menu.frx":654E
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   22
      Top             =   825
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   10
      Left            =   5280
      Picture         =   "Menu.frx":68D8
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   21
      Top             =   495
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   9
      Left            =   4950
      Picture         =   "Menu.frx":6C62
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   20
      Top             =   1485
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   7
      Left            =   4950
      Picture         =   "Menu.frx":6FEC
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   19
      Top             =   1155
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   6
      Left            =   4950
      Picture         =   "Menu.frx":7376
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   18
      Top             =   825
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   5
      Left            =   4950
      Picture         =   "Menu.frx":7700
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   17
      Top             =   495
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   4
      Left            =   4620
      Picture         =   "Menu.frx":7A8A
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   16
      Top             =   1485
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   2
      Left            =   4620
      Picture         =   "Menu.frx":7E14
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   15
      Top             =   1155
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   1
      Left            =   4620
      Picture         =   "Menu.frx":819E
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   14
      Top             =   825
      Width           =   270
   End
   Begin VB.PictureBox picMenuArrow 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   0
      Left            =   4620
      Picture         =   "Menu.frx":8528
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   21
      TabIndex        =   13
      Top             =   495
      Width           =   270
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   6
      Left            =   165
      Picture         =   "Menu.frx":88B2
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   123
      TabIndex        =   12
      Top             =   2475
      Width           =   1500
   End
   Begin VB.PictureBox picTearOff 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H8000000C&
      BorderStyle     =   0  'Kein
      ForeColor       =   &H80000008&
      Height          =   120
      Index           =   0
      Left            =   2805
      Picture         =   "Menu.frx":8C3C
      ScaleHeight     =   10
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   113
      TabIndex        =   11
      Top             =   165
      Width           =   1356
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   12
      Left            =   2280
      Picture         =   "Menu.frx":99C6
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   164
      TabIndex        =   10
      Top             =   2040
      Width           =   1995
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   11
      Left            =   2280
      Picture         =   "Menu.frx":9D50
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   164
      TabIndex        =   9
      Top             =   1680
      Width           =   1995
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   10
      Left            =   2280
      Picture         =   "Menu.frx":A0DA
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   164
      TabIndex        =   8
      Top             =   1320
      Width           =   1995
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   9
      Left            =   2280
      Picture         =   "Menu.frx":A464
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   164
      TabIndex        =   7
      Top             =   960
      Width           =   1995
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   7
      Left            =   2280
      Picture         =   "Menu.frx":A7EE
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   164
      TabIndex        =   6
      Top             =   480
      Width           =   1995
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   5
      Left            =   120
      Picture         =   "Menu.frx":AB78
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   124
      TabIndex        =   5
      Top             =   2040
      Width           =   1515
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   2
      Left            =   120
      Picture         =   "Menu.frx":AF02
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   124
      TabIndex        =   4
      Top             =   960
      Width           =   1515
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   4
      Left            =   120
      Picture         =   "Menu.frx":B28C
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   124
      TabIndex        =   3
      Top             =   1680
      Width           =   1515
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   3
      Left            =   120
      Picture         =   "Menu.frx":B616
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   124
      TabIndex        =   2
      Top             =   1320
      Width           =   1515
   End
   Begin VB.PictureBox picBorder 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   0
      Left            =   120
      Picture         =   "Menu.frx":B9A0
      ScaleHeight     =   21
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   124
      TabIndex        =   1
      Top             =   480
      Width           =   1515
   End
   Begin VB.PictureBox picMenuColor 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F2F2F2&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   192
      Index           =   0
      Left            =   120
      ScaleHeight     =   14
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   14
      TabIndex        =   0
      Top             =   120
      Width           =   192
   End
   Begin VB.Menu MRuler 
      Caption         =   "MRuler"
      Begin VB.Menu mnuOrientation 
         Caption         =   "&Vertikal"
      End
      Begin VB.Menu mnuRMagGlass 
         Caption         =   "&Lupe"
         Shortcut        =   ^L
      End
      Begin VB.Menu mnuScreenShot 
         Caption         =   "&ScreenShot"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuMagColor 
         Caption         =   "&Farb-Pipette"
         Shortcut        =   ^F
      End
      Begin VB.Menu mnuMarker 
         Caption         =   "&Markierer setzen"
         Shortcut        =   ^M
      End
      Begin VB.Menu mnuLine1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuColorCollection 
         Caption         =   "Gesammelte Farben"
         Begin VB.Menu mnuColorCollectionItems 
            Caption         =   "&&H00000000&&"
            Index           =   0
         End
      End
      Begin VB.Menu mnuColorCodes 
         Caption         =   "Farbanzeige"
         Begin VB.Menu mnuColorCode 
            Caption         =   "HTML"
            Checked         =   -1  'True
            Index           =   0
         End
         Begin VB.Menu mnuColorCode 
            Caption         =   "VB"
            Index           =   1
         End
         Begin VB.Menu mnuColorCode 
            Caption         =   "OLEColor"
            Index           =   2
         End
      End
      Begin VB.Menu mnuLine2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRulerColors 
         Caption         =   "Lineal Farben"
         Begin VB.Menu mnuBackColor 
            Caption         =   "Hintergrund-Farbe"
         End
         Begin VB.Menu mnuForeColor 
            Caption         =   "Vordergrund-Farbe"
         End
         Begin VB.Menu mnuFonts 
            Caption         =   "Schriften"
         End
         Begin VB.Menu mnuMarkColor 
            Caption         =   "Markierer"
         End
         Begin VB.Menu mnuLine3 
            Caption         =   "-"
         End
         Begin VB.Menu mnuRestoreSettings 
            Caption         =   "Lineal-Einstellungen zurücksetzen"
         End
      End
      Begin VB.Menu mnuTransparency 
         Caption         =   "&Transparenz"
         Begin VB.Menu mnuTransparencyRuler 
            Caption         =   "0%"
            Checked         =   -1  'True
            Index           =   0
         End
         Begin VB.Menu mnuTransparencyRuler 
            Caption         =   "25%"
            Index           =   1
         End
         Begin VB.Menu mnuTransparencyRuler 
            Caption         =   "50%"
            Index           =   2
         End
         Begin VB.Menu mnuTransparencyRuler 
            Caption         =   "75%"
            Index           =   3
         End
      End
      Begin VB.Menu mnuScale 
         Caption         =   "Einheit"
         Begin VB.Menu mnuScaleMode 
            Caption         =   "Pixel"
            Index           =   0
         End
         Begin VB.Menu mnuScaleMode 
            Caption         =   "Twips"
            Index           =   1
         End
         Begin VB.Menu mnuScaleMode 
            Caption         =   "Selbstdefiniert"
            Index           =   2
         End
         Begin VB.Menu mnuScaleMode 
            Caption         =   "Pixel-Lineal"
            Index           =   3
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuDpi 
         Caption         =   "DPI-Skalierung"
         Begin VB.Menu mnuDpiMode 
            Caption         =   "Physisch"
            Checked         =   -1  'True
            Index           =   0
         End
         Begin VB.Menu mnuDpiMode 
            Caption         =   "Virtuell (skaliert)"
            Index           =   1
         End
      End
      Begin VB.Menu mnuLine4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuHelpR 
         Caption         =   "&Hilfe"
      End
      Begin VB.Menu mnuEnd 
         Caption         =   "&Beenden"
      End
   End
   Begin VB.Menu MScreenShot 
      Caption         =   "MScreenShot"
      Begin VB.Menu mnuRuler 
         Caption         =   "&Pixel-Lineal"
      End
      Begin VB.Menu mnuSMagGlass 
         Caption         =   "&Lupe"
      End
      Begin VB.Menu mnuShowSize 
         Caption         =   "Anzeige der Fenstergröße"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuFesteGroesse 
         Caption         =   "Feste Fenstergröße"
         Begin VB.Menu mnuFix 
            Caption         =   "16 × 16"
            Index           =   0
         End
         Begin VB.Menu mnuFix 
            Caption         =   "24 × 24"
            Index           =   1
         End
         Begin VB.Menu mnuFix 
            Caption         =   "32 × 32"
            Index           =   2
         End
         Begin VB.Menu mnuFix 
            Caption         =   "48 × 48"
            Index           =   3
         End
         Begin VB.Menu mnuFix 
            Caption         =   "64 × 64"
            Index           =   4
         End
         Begin VB.Menu mnuFix 
            Caption         =   "128 × 128"
            Index           =   5
         End
         Begin VB.Menu mnuFix 
            Caption         =   "256 × 256"
            Index           =   6
         End
         Begin VB.Menu mnuFix 
            Caption         =   "Selbstdefiniert"
            Index           =   7
         End
      End
      Begin VB.Menu mnuLine5 
         Caption         =   "-"
      End
      Begin VB.Menu mnuHelpS 
         Caption         =   "&Hilfe"
      End
      Begin VB.Menu mnuClose 
         Caption         =   "&Schließen      Esc"
      End
   End
   Begin VB.Menu MBorderStyle 
      Caption         =   "MBorderStyle"
      Begin VB.Menu mnuBorder 
         Caption         =   "Rahmen"
         Index           =   0
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss oben"
         Index           =   2
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss rechts"
         Index           =   3
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss unten"
         Index           =   4
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss links"
         Index           =   5
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss Mitte"
         Index           =   6
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Schatten"
         Index           =   7
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss oben-rechts"
         Index           =   9
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss unten-rechts"
         Index           =   10
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss unten-links"
         Index           =   11
      End
      Begin VB.Menu mnuBorder 
         Caption         =   "Abriss oben-links"
         Index           =   12
      End
   End
   Begin VB.Menu MFile 
      Caption         =   "MFile"
      Begin VB.Menu mnuFile 
         Caption         =   "Öffnen"
         Index           =   0
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   0
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   1
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   ""
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mruFile 
            Caption         =   "-"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuFileOpen 
            Caption         =   "Bild laden..."
         End
      End
      Begin VB.Menu mnuFileSave 
         Caption         =   "Speichern"
      End
      Begin VB.Menu mnuPaste 
         Caption         =   "Einfügen aus Datei"
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   0
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   1
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   ""
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mruPaste 
            Caption         =   "-"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuFilePaste 
            Caption         =   "Bild laden..."
         End
      End
      Begin VB.Menu mnuRecive 
         Caption         =   "Bild empfangen"
      End
      Begin VB.Menu mnuPrint 
         Caption         =   "Drucken"
      End
      Begin VB.Menu MFileL1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuHelpF 
         Caption         =   "Hilfe"
         Shortcut        =   {F1}
      End
      Begin VB.Menu mnuUpdates 
         Caption         =   "Nach Online-Updates suchen"
      End
      Begin VB.Menu mnuReset 
         Caption         =   "Einstellungen zurücksetzen"
      End
      Begin VB.Menu mnuInternet 
         Caption         =   "Pixel-Lineal im Web"
      End
      Begin VB.Menu mnuInfo 
         Caption         =   "Info"
      End
   End
   Begin VB.Menu MArrow 
      Caption         =   "MArrow"
      Begin VB.Menu mnuArrow 
         Caption         =   "AL1"
         Index           =   0
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AL2"
         Index           =   1
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AL3"
         Index           =   2
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "MP1"
         Index           =   4
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AT1"
         Index           =   5
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AT2"
         Index           =   6
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AT3"
         Index           =   7
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "MP2"
         Index           =   9
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AR1"
         Index           =   10
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AR2"
         Index           =   11
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AR3"
         Index           =   12
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "-"
         Index           =   13
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "MP3"
         Index           =   14
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AB1"
         Index           =   15
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AB2"
         Index           =   16
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "AB3"
         Index           =   17
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "-"
         Index           =   18
      End
      Begin VB.Menu mnuArrow 
         Caption         =   "MP4"
         Index           =   19
      End
   End
   Begin VB.Menu MPal 
      Caption         =   "MPal"
      Begin VB.Menu mnuPal 
         Caption         =   "Standard"
         Index           =   0
      End
      Begin VB.Menu mnuPal 
         Caption         =   "Schwarz-Weiß"
         Index           =   1
      End
      Begin VB.Menu mnuPal 
         Caption         =   "Rot"
         Index           =   2
      End
      Begin VB.Menu mnuPal 
         Caption         =   "Grün"
         Index           =   3
      End
      Begin VB.Menu mnuPal 
         Caption         =   "Blau"
         Index           =   4
      End
      Begin VB.Menu mnuPal 
         Caption         =   "Gelb"
         Index           =   5
      End
      Begin VB.Menu mnuPal 
         Caption         =   "Aquamarin"
         Index           =   6
      End
      Begin VB.Menu mnuPal 
         Caption         =   "Violett"
         Index           =   7
      End
      Begin VB.Menu mnuPal 
         Caption         =   "Gesammelt"
         Index           =   8
         Visible         =   0   'False
      End
   End
End
Attribute VB_Name = "frmMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ==============================================================================
' Modul:   frmMenu
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

Private Type MENUITEMINFO
    cbSize As Long
    fMask As Long
    fType As Long
    fState As Long
    wID As Long
    hSubMenu As Long
    hbmpChecked As Long
    hbmpUnchecked As Long
    dwItemData As Long
    dwTypeData As String
    cch As Long
    hbmpItem As Long
End Type

Private Const SM_CXMENUCHECK As Long = 71
Private Const SM_CYMENUCHECK As Long = 72
Private Const MIIM_BITMAP As Long = &H80
Private Const MIIM_CHECKMARKS As Long = &H8

Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Function SetMenuItemInfo Lib "user32" Alias "SetMenuItemInfoA" (ByVal hMenu As Long, ByVal un As Long, ByVal fByPosition As Long, lpcMenuItemInfo As MENUITEMINFO) As Long

Private mPopupMenuName As String
Private mPopupMenuCaption As String
Private mPopupMenuIndex As Integer
Private mPopupMenuChecked As Boolean
Private mPalette(8, 15) As Long
Private mScaledMenuPics As New Collection

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Function GetPalColors(palIndex As Integer) As Long()
    Dim i As Integer
    Dim palColors(15) As Long

    If palIndex = 8 Then
        For i = 0 To UBound(modMain.ColorCollection): palColors(i) = modMain.ColorCollection(i): Next i
    Else
        For i = 0 To 15: palColors(i) = mPalette(palIndex, i): Next
    End If
    GetPalColors = palColors
End Function

Public Function GetPopupMenu(ByRef Sender As Form, ByVal X As Long, ByVal Y As Long, ByRef Name As String, ByRef Caption As String, ByRef Index As Integer, ByRef Checked As Boolean) As Boolean
Dim isPasteActive As Boolean
    mPopupMenuName = ""
    mPopupMenuCaption = ""
    mPopupMenuIndex = -1
    mPopupMenuChecked = False

    Select Case Name
        Case "File":    Sender.PopupMenu MFile, vbPopupMenuLeftAlign, X, Y
        Case "Border"
            If TypeOf Screen.ActiveForm Is frmImage Then
                isPasteActive = Screen.ActiveForm.picPaste.Visible
            End If
            mnuBorder(tbbTearMiddle).Visible = Not isPasteActive
            Sender.PopupMenu MBorderStyle, vbPopupMenuLeftAlign, X, Y
        Case "Arrow":   Sender.PopupMenu MArrow, vbPopupMenuLeftAlign, X, Y
        Case "Palette": Sender.PopupMenu MPal, vbPopupMenuLeftAlign, X, Y
        Case "ScaleMode"
            mnuScale.Tag = ""
            mnuScaleMode(PL_RULER).Visible = Ruler.RulerScaleMode = PL_USER And Ruler.RulerScaleMulti > 0
            mnuScaleMode(PL_USER).Checked = (Index = PL_USER)
            mnuScaleMode(PL_TWIPS).Checked = (Index = PL_TWIPS)
            mnuScaleMode(PL_PIXEL).Checked = (Index = PL_PIXEL)
            If X <> 0 Or Y <> 0 Then
                Sender.PopupMenu mnuScale, vbPopupMenuLeftAlign, X, Y
            Else
                SetRulerColors
                Sender.PopupMenu MRuler
            End If
            mnuScaleMode(PL_RULER).Visible = False
    End Select
    If Len(mPopupMenuName) > 0 Then
        Name = mPopupMenuName
        Caption = mPopupMenuCaption
        Index = mPopupMenuIndex
        Checked = mPopupMenuChecked
        GetPopupMenu = True
    End If
End Function


Private Sub mnuDpiMode_Click(Index As Integer)
    DpiMode = Index
    mnuDpiMode(Index).Checked = True
    mnuDpiMode(Abs(Index - 1)).Checked = False
    Ruler.ProcRefreshRuler Ruler.Left, Ruler.Top
    SaveSetting App.Title, "Options", "DpiMode", DpiMode
    If Not Capture Is Nothing Then
        If Capture.Visible Then Capture.Resize
    End If
End Sub

Public Sub mnuMarker_Click()
    On Error GoTo mnuMarker_Click_Error
    If mnuMarker.Tag = "+" Then Ruler.SetMarker Else Ruler.RemoveMarker CInt(mnuMarker.Tag)
    mnuMarker.Tag = ""
    Exit Sub

mnuMarker_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuMarker_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuRecive_Click()
    mPopupMenuName = "mnuRecive"
    mPopupMenuIndex = -1
End Sub

Public Sub mnuScaleMode_Click(Index As Integer)
    On Error GoTo mnuScaleMode_Click_Error
    mnuScaleMode(PL_USER).Checked = (Index = PL_USER)
    mnuScaleMode(PL_TWIPS).Checked = (Index = PL_TWIPS)
    mnuScaleMode(PL_PIXEL).Checked = (Index = PL_PIXEL)
    mPopupMenuIndex = Index
    mPopupMenuName = "mnuScaleMode"
    mPopupMenuCaption = mnuScaleMode(Index).Caption
    If mnuScale.Tag = "Ruler" Then
        mnuScale.Tag = ""
        If Index = 0 Then
            Ruler.RulerScaleMulti = 1
        ElseIf Index = PL_TWIPS Then
            If Ruler.Orientation = PL_HORIZONTAL Then Ruler.RulerScaleMulti = LTwipsPerPixelX Else Ruler.RulerScaleMulti = LTwipsPerPixelY
        Else
            Ruler.RulerScaleMulti = -1
        End If
        Ruler.RulerScaleMode = Index
    End If
    Exit Sub

mnuScaleMode_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuScaleMode_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Public Sub mnuTransparencyRuler_Click(Index As Integer)
    Dim i As Integer

    On Error GoTo mnuTransparencyRuler_Click_Error
    For i = 0 To 3
        mnuTransparencyRuler(i).Checked = False
    Next i
    mnuTransparencyRuler(Index).Checked = True
    Select Case Index
        Case 0: Call TransparencyRuler(Ruler.hwnd, 255&)
        Case 1: Call TransparencyRuler(Ruler.hwnd, 192&)
        Case 2: Call TransparencyRuler(Ruler.hwnd, 128&)
        Case 3: Call TransparencyRuler(Ruler.hwnd, 64&)
    End Select
    Ruler.Refresh
    SaveSetting App.Title, "Options", "TransparencyRuler", Index
    Exit Sub

mnuTransparencyRuler_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuTransparencyRuler_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Public Sub SetRulerColors()
    Dim h1 As Long, h2 As Long, h3 As Long

    On Error GoTo SetRulerColors_Error
    h1 = GetMenu(Me.hwnd)   'Hauptmenü
    h2 = GetSubMenu(h1, 0)  'MRuler
    h3 = GetSubMenu(h2, 9)  'Lineal-Farben / mnuColorCollection

    picRulerColor(0).Line (0, 0)-(21, 21), Ruler.picRuler.backColor, BF
    picRulerColor(0).Picture = picRulerColor(0).image
    If PrimaryScaleFactor = 1 Then
        SetMenuItemBitmaps h3, 0, MF_BYPOSITION, picRulerColor(0).Picture, picRulerColor(0).Picture
    Else
        SetScaledMenuIcon h3, 0, picRulerColor(0).Picture, picRulerColor(0).Picture
    End If

    picRulerColor(1).Line (0, 0)-(18, 18), Ruler.picRuler.ForeColor, BF
    picRulerColor(1).Picture = picRulerColor(1).image
    If PrimaryScaleFactor = 1 Then
        SetMenuItemBitmaps h3, 1, MF_BYPOSITION, picRulerColor(1).Picture, picRulerColor(1).Picture
    Else
        SetScaledMenuIcon h3, 1, picRulerColor(1).Picture, picRulerColor(1).Picture
    End If

    picRulerColor(2).Line (0, 0)-(18, 18), Ruler.picRuler.ForeColor, BF
    picRulerColor(2).Picture = picRulerColor(2).image
    If PrimaryScaleFactor = 1 Then
        SetMenuItemBitmaps h3, 2, MF_BYPOSITION, picRulerColor(2).Picture, picRulerColor(2).Picture
    Else
        SetScaledMenuIcon h3, 2, picRulerColor(2).Picture, picRulerColor(2).Picture
    End If

    picRulerColor(3).Line (0, 0)-(18, 18), Ruler.MarkerColor, BF
    picRulerColor(3).Picture = picRulerColor(3).image
    If PrimaryScaleFactor = 1 Then
        SetMenuItemBitmaps h3, 3, MF_BYPOSITION, picRulerColor(3).Picture, picRulerColor(3).Picture
    Else
        SetScaledMenuIcon h3, 3, picRulerColor(3).Picture, picRulerColor(3).Picture
    End If
    Exit Sub

SetRulerColors_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.SetRulerColors." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Public Sub SetScaledMenuIcon(ByVal hMenu As Long, ByVal nPosition As Long, _
                             ByVal srcPicUnchecked As StdPicture, _
                             Optional ByVal srcPicChecked As StdPicture = Nothing)
    Dim targetW As Long, targetH As Long
    Dim scaledUnchecked As StdPicture
    Dim scaledChecked As StdPicture
    Dim hBmp1 As Long, hBmp2 As Long
    Dim useSingleItemBmp As Boolean
    Dim mii As MENUITEMINFO

    If srcPicUnchecked Is Nothing Then Exit Sub

    If srcPicChecked Is Nothing Then
        useSingleItemBmp = True
    ElseIf srcPicChecked Is srcPicUnchecked Then
        useSingleItemBmp = True
    Else
        useSingleItemBmp = False
    End If

    If PrimaryScaleFactor <= 1# Then
        hBmp1 = srcPicUnchecked.Handle
        If Not useSingleItemBmp Then hBmp2 = srcPicChecked.Handle
    Else
        targetW = GetSystemMetrics(SM_CXMENUCHECK)
        targetH = GetSystemMetrics(SM_CYMENUCHECK)
        If targetW <= 0 Then targetW = CLng(16 * PrimaryScaleFactor)
        If targetH <= 0 Then targetH = CLng(16 * PrimaryScaleFactor)
        Set scaledUnchecked = ScalePictureForMenu(srcPicUnchecked, targetW, targetH, &HF2F2F2)

        If scaledUnchecked Is Nothing Then Exit Sub
        mScaledMenuPics.Add scaledUnchecked
        hBmp1 = scaledUnchecked.Handle

        If Not useSingleItemBmp Then
            Set scaledChecked = ScalePictureForMenu(srcPicChecked, targetW, targetH, vbMenuBar)
            If scaledChecked Is Nothing Then Exit Sub
            mScaledMenuPics.Add scaledChecked
            hBmp2 = scaledChecked.Handle
        End If
    End If

    mii.cbSize = Len(mii)
    If useSingleItemBmp Then
        mii.fMask = MIIM_BITMAP
        mii.hbmpItem = hBmp1
    Else
        mii.fMask = MIIM_CHECKMARKS
        mii.hbmpUnchecked = hBmp1
        mii.hbmpChecked = hBmp2
    End If

    SetMenuItemInfo hMenu, nPosition, 1&, mii
End Sub

Public Sub ToggleMagGlass()
    On Error Resume Next
    If MagGlass.Visible Then
        MagGlass.Visible = False
    Else
        With MagGlass
            .Show
            .WindowState = vbNormal
        End With
    End If
End Sub

Public Sub UpdateFileMru(FileName As String)
    Dim i As Integer, j As Integer

    If mruFile(0).Caption <> FileName Then
        For i = 1 To mruFile.UBound - 1
            If FileName = mruFile(i).Caption Then
                For j = i + 1 To mruFile.UBound - 1
                    mruFile(j - 1).Caption = mruFile(j).Caption
                Next j
                mruFile(j - 1).Caption = ""
            End If
        Next i
        For i = mruFile.UBound - 1 To 0 Step -1
            If i > 0 Then
                mruFile(i).Caption = mruFile(i - 1).Caption
            Else
                mruFile(0).Caption = FileName
            End If
            SaveSetting App.Title, "Editor", "LastFile" & (i + 1), mruFile(i).Caption
            mruFile(i).Visible = (Len(mruFile(i).Caption) > 0)
        Next i
    End If
End Sub

Public Sub UpdatePasteMru(FileName As String)
    Dim i As Integer, j As Integer

    If mruPaste(0).Caption <> FileName Then
        For i = 1 To mruPaste.UBound - 1
            If FileName = mruPaste(i).Caption Then
                For j = i + 1 To mruPaste.UBound - 1
                    mruPaste(j - 1).Caption = mruPaste(j).Caption
                Next j
                mruPaste(j - 1).Caption = ""
            End If
        Next i
        For i = mruPaste.UBound - 1 To 0 Step -1
            If i > 0 Then
                mruPaste(i).Caption = mruPaste(i - 1).Caption
            Else
                mruPaste(0).Caption = FileName
            End If
            SaveSetting App.Title, "Editor", "LastPaste" & (i + 1), mruPaste(i).Caption
            mruPaste(i).Visible = (Len(mruPaste(i).Caption) > 0)
        Next i
    End If
End Sub

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Sub FillPalettes()
    Dim i As Integer, j As Integer
    Dim r As Byte

    mPalette(0, 0) = &H0&
    mPalette(0, 1) = &H80&
    mPalette(0, 2) = &H8000&
    mPalette(0, 3) = &H8080&
    mPalette(0, 4) = &H800000
    mPalette(0, 5) = &H800080
    mPalette(0, 6) = &H808000
    mPalette(0, 7) = &H808080
    mPalette(0, 8) = &HC0C0C0
    mPalette(0, 9) = &HFF&
    mPalette(0, 10) = &HFF00&
    mPalette(0, 11) = &HFFFF&
    mPalette(0, 12) = &HFF0000
    mPalette(0, 13) = &HFF00FF
    mPalette(0, 14) = &HFFFF00
    mPalette(0, 15) = &HFFFFFF
    For i = 1 To 7
        mPalette(i, 15) = &HFFFFFF
    Next i
    For i = 1 To 14
        r = i * 17
        mPalette(1, i) = RGB(r, r, r)
        If i <= 7 Then
            r = 45 + (i * 30)
            mPalette(2, i) = RGB(r, 0, 0)
            mPalette(3, i) = RGB(0, r, 0)
            mPalette(4, i) = RGB(0, 0, r)
            mPalette(5, i) = RGB(r, r, 0)
            mPalette(6, i) = RGB(0, r, r)
            mPalette(7, i) = RGB(r, 0, r)
        Else
            r = (i - 7) * 31.8
            mPalette(2, i) = RGB(255, r, r)
            mPalette(3, i) = RGB(r, 255, r)
            mPalette(4, i) = RGB(r, r, 255)
            mPalette(5, i) = RGB(255, 255, r)
            mPalette(6, i) = RGB(r, 255, 255)
            mPalette(7, i) = RGB(255, r, 255)
        End If
    Next

    If WindowsVersion >= 100 Then 'Win10
        For j = 0 To 7
            For i = 0 To 15
                picMenuPal(j).Width = 161
                picMenuPal(j).Line (i * 10, 0)-((i + 1) * 10, 18), mPalette(j, i), BF
            Next i
        Next j
    Else
        For j = 0 To 7
            picMenuPal(j).Width = 18
            If j > 0 Then picMenuPal(j).Line (0, 0)-(18, 18), mPalette(j, 7), BF
        Next j
    End If
End Sub

Private Sub Form_Load()
    Dim i As Integer
    Dim h1 As Long, h2 As Long, h3 As Long

    On Error Resume Next
    If PrimaryScaleFactor = 1 Then
        For i = picMenuFile.LBound To picMenuFile.UBound
            picMenuFile(i).Height = 20: picMenuFile(i).Width = 20
        Next i
        For i = picMenuRuler.LBound To picMenuRuler.UBound
            picMenuRuler(i).Height = 20: picMenuRuler(i).Width = 20
        Next i
    End If

    h1 = Me.hwnd
    For i = 0 To 15
        If i > 0 Then
            Load mnuColorCollectionItems(i)
            mnuColorCollectionItems(i).Visible = False
            Load picMenuColor(i)
            If i <= 4 Then Load picRulerColor(i)
        End If
        If i <= 9 Then    '7 Paletten + 1 gesammelte Farben
            If i > 0 Then Load picMenuPal(i)
            If App.LogMode = 0 Then
                picMenuPal(i).Visible = True
                picMenuPal(i).Top = picMenuPal(0).Top + ((i + 1) * picMenuPal(0).Height)
            End If
            picMenuRuler(i).Picture = picMenuRuler(i).image
        End If
        If i <= picMenuFile.UBound Then picMenuFile(i).Picture = picMenuFile(i).image
    Next i
    Err.Clear

    On Error GoTo Form_Load_Error

    ColorCode = CInt(GetSetting(App.Title, "Options", "ColorCode", 0))
    Call mnuColorCode_Click(CInt(ColorCode))
    modMenuColor.Set_MenuColor nfoMenuColor, h1, &HF2F2F2, 0, True  'MRuler
    modMenuColor.Set_MenuColor nfoMenuColor, h1, &HF2F2F2, 1, True  'MScreenShot
    modMenuColor.Set_MenuColor nfoMenuColor, h1, &HF2F2F2, 2, True  'BorderStyle
    modMenuColor.Set_MenuColor nfoMenuColor, h1, &HF2F2F2, 3, True  'MFile
    modMenuColor.Set_MenuColor nfoMenuColor, h1, &HF2F2F2, 4, True  'MArrow
    modMenuColor.Set_MenuColor nfoMenuColor, h1, &HF2F2F2, 5, True  'MPal

    For i = mruFile.LBound To mruFile.UBound - 1
        mruFile(i).Caption = Trim$(GetSetting(App.Title, "Editor", "LastFile" & (i + 1), ""))
        mruFile(i).Visible = (Len(mruFile(i).Caption) > 0)
    Next i
    mruFile(i).Visible = mruFile(mruFile.LBound).Visible
    For i = mruPaste.LBound To mruPaste.UBound - 1
        mruPaste(i).Caption = Trim$(GetSetting(App.Title, "Editor", "LastPaste" & (i + 1), ""))
        mruPaste(i).Visible = (Len(mruPaste(i).Caption) > 0)
    Next i
    mruPaste(i).Visible = mruPaste(mruPaste.LBound).Visible

    h1 = GetMenu(h1)            'Hauptmenü
    h2 = GetSubMenu(h1, 0&)     'MRuler
    If PrimaryScaleFactor = 1 Then
        SetMenuItemBitmaps h2, 0, MF_BYPOSITION, picMenuRuler(1).Picture, picMenuRuler(1).Picture    'mnuOrientation
        SetMenuItemBitmaps h2, 1, MF_BYPOSITION, picMenuRuler(2).Picture, picMenuRuler(2).Picture    'mnuRMagGlass
        SetMenuItemBitmaps h2, 2, MF_BYPOSITION, picMenuRuler(3).Picture, picMenuRuler(3).Picture    'mnuScreenShot
        SetMenuItemBitmaps h2, 3, MF_BYPOSITION, picMenuRuler(4).Picture, picMenuRuler(4).Picture    'mnuMagColor
        SetMenuItemBitmaps h2, 4, MF_BYPOSITION, picMenuRuler(5).Picture, picMenuRuler(5).Picture    'mnuMarker
        SetMenuItemBitmaps h2, 9, MF_BYPOSITION, picMenuRuler(6).Picture, picMenuRuler(6).Picture    'mnuRulerColors
        SetMenuItemBitmaps h2, 10, MF_BYPOSITION, picMenuRuler(7).Picture, picMenuRuler(7).Picture   'mnuTransparency
        SetMenuItemBitmaps h2, 11, MF_BYPOSITION, picMenuRuler(8).Picture, picMenuRuler(8).Picture   'mnuScale
        SetMenuItemBitmaps h2, 12, MF_BYPOSITION, picMenuRuler(9).Picture, picMenuRuler(9).Picture   'mnuDpiMode
        SetMenuItemBitmaps h2, 14, MF_BYPOSITION, picMenuFile(6).Picture, picMenuFile(6).Picture     'mnuHelpR
        SetMenuItemBitmaps h2, 15, MF_BYPOSITION, picMenuFile(11).Picture, picMenuFile(11).Picture   'mnuEnd
    Else
        SetScaledMenuIcon h2, 0, picMenuRuler(1).Picture, picMenuRuler(1).Picture    'mnuOrientation
        SetScaledMenuIcon h2, 1, picMenuRuler(2).Picture, picMenuRuler(2).Picture    'mnuRMagGlass
        SetScaledMenuIcon h2, 2, picMenuRuler(3).Picture, picMenuRuler(3).Picture    'mnuScreenShot
        SetScaledMenuIcon h2, 3, picMenuRuler(4).Picture, picMenuRuler(4).Picture    'mnuMagColor
        SetScaledMenuIcon h2, 4, picMenuRuler(5).Picture, picMenuRuler(5).Picture    'mnuMarker
        SetScaledMenuIcon h2, 9, picMenuRuler(6).Picture, picMenuRuler(6).Picture    'mnuRulerColors
        SetScaledMenuIcon h2, 10, picMenuRuler(7).Picture, picMenuRuler(7).Picture   'mnuTransparency
        SetScaledMenuIcon h2, 11, picMenuRuler(8).Picture, picMenuRuler(8).Picture   'mnuScale
        SetScaledMenuIcon h2, 12, picMenuRuler(9).Picture, picMenuRuler(9).Picture   'mnuDpiMode
        SetScaledMenuIcon h2, 14, picMenuFile(6).Picture, picMenuFile(6).Picture     'mnuHelpR
        SetScaledMenuIcon h2, 15, picMenuFile(11).Picture, picMenuFile(11).Picture   'mnuEnd
    End If

    h2 = GetSubMenu(h1, 1&)     'MScreenShot
    If PrimaryScaleFactor = 1 Then
        SetMenuItemBitmaps h2, 0, MF_BYPOSITION, picMenuRuler(0).Picture, picMenuRuler(0).Picture    'mnuRuler
        SetMenuItemBitmaps h2, 1, MF_BYPOSITION, picMenuRuler(2).Picture, picMenuRuler(2).Picture    'mnuSMagGlass
        SetMenuItemBitmaps h2, 5, MF_BYPOSITION, picMenuFile(6).Picture, picMenuFile(6).Picture      'mnuHelpS
        SetMenuItemBitmaps h2, 6, MF_BYPOSITION, picMenuFile(11).Picture, picMenuFile(11).Picture    'mnuClose
    Else
        SetScaledMenuIcon h2, 0, picMenuRuler(0).Picture, picMenuRuler(0).Picture    'mnuRuler
        SetScaledMenuIcon h2, 1, picMenuRuler(2).Picture, picMenuRuler(2).Picture    'mnuSMagGlass
        SetScaledMenuIcon h2, 5, picMenuFile(6).Picture, picMenuFile(6).Picture      'mnuHelpS
        SetScaledMenuIcon h2, 6, picMenuFile(11).Picture, picMenuFile(11).Picture    'mnuClose
    End If

    h2 = GetSubMenu(h1, 2&)     'MBorderStyle
    For i = 0 To mnuBorder.UBound
        If mnuBorder(i).Caption <> "-" Then
            h3 = GetMenuItemID(h2, i) 'mnuBorder(i)
            picBorder(i).CurrentX = 20: picBorder(i).CurrentY = 1
            picBorder(i).Print mnuBorder(i).Caption
            picBorder(i).Picture = picBorder(i).image
            If i = 7 Then   'Umbruch
                Call ModifyMenu(h2, i, MF_BYPOSITION Or MF_MENUBREAK Or MF_BITMAP, h3, picBorder(i).Picture.Handle)
            Else
                Call ModifyMenu(h2, h3, MF_BITMAP, h3, picBorder(i).Picture.Handle)
            End If
        End If
    Next i

    h2 = GetSubMenu(h1, 3&)     'MFile
    For i = 0 To picMenuFile.UBound
        If i <> 5 Then  'Trennlinie zwischen Drucker und Hilfe
            If PrimaryScaleFactor = 1 Then
                SetMenuItemBitmaps h2, i, MF_BYPOSITION, picMenuFile(i).Picture, picMenuFile(i).Picture
            Else
                SetScaledMenuIcon h2, i, picMenuFile(i).Picture, picMenuFile(i).Picture
            End If
        End If
    Next

    h2 = GetSubMenu(h1, 4&)     'MArrow
    For i = 0 To mnuArrow.UBound
        h3 = GetMenuItemID(h2, i) 'mnuArrow(i)
        If mnuArrow(i).Caption <> "-" Then
            picMenuArrow(i).Picture = picMenuArrow(i).image
            If i = 5 Or i = 10 Or i = 15 Then   'Umbruch
                Call ModifyMenu(h2, i, MF_BYPOSITION Or MF_MENUBREAK Or MF_BITMAP, h3, picMenuArrow(i).Picture.Handle)
            Else
                Call ModifyMenu(h2, h3, MF_BITMAP, h3, picMenuArrow(i).Picture.Handle)
            End If
        End If
    Next i

    Call FillPalettes
    h2 = GetSubMenu(h1, 5&)     'MPal
    For i = 0 To mnuPal.UBound
        picMenuPal(i).Picture = picMenuPal(i).image
        If PrimaryScaleFactor = 1 Then
            SetMenuItemBitmaps h2, i, MF_BYPOSITION, picMenuPal(i).Picture, picMenuPal(i).Picture
        Else
            SetScaledMenuIcon h2, i, picMenuPal(i).Picture, picMenuPal(i).Picture
        End If
    Next i

    'Abriss-Bilder
    Load picTearOff(1): Load picTearOff(2): Load picTearOff(3)

    picTearOff(1).Width = picTearOff(0).Height: picTearOff(1).Height = picTearOff(0).Width
    picTearOff(1).Picture = modGdiPlus.CopyStdPicture(picTearOff(0).image, 3&)  'rechts

    picTearOff(2).Width = picTearOff(0).Width: picTearOff(2).Height = picTearOff(0).Height
    picTearOff(2).Picture = modGdiPlus.CopyStdPicture(picTearOff(0).image, 2&)  'oben

    picTearOff(3).Width = picTearOff(0).Height: picTearOff(3).Height = picTearOff(0).Width
    picTearOff(3).Picture = modGdiPlus.CopyStdPicture(picTearOff(0).image, 1&)  'links

    mnuShowSize.Checked = CBool(Val(GetSetting(App.Title, "Options", "ShowSize", 1)))
    DpiMode = Val(GetSetting(App.Title, "Options", "DpiMode", 0))
    mnuDpiMode(DpiMode).Checked = True
    mnuDpiMode(Abs(DpiMode - 1)).Checked = False

    Call modMain.CheckVersion(autoCheck:=True)
    Exit Sub

Form_Load_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.Form_Load." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub Form_Unload(cancel As Integer)
    On Error Resume Next
    Set Menu = Nothing
End Sub

Private Function isImgEditor() As Boolean
    Dim f As Form

    For Each f In Forms
        If TypeOf f Is frmImage Then
            isImgEditor = True
            Exit For
        End If
    Next
End Function

Private Sub mnuArrow_Click(Index As Integer)
    mPopupMenuName = "mnuArrow"
    mPopupMenuCaption = mnuArrow(Index).Caption
    mPopupMenuIndex = Index
    mPopupMenuChecked = True
    mnuArrow(Index).Checked = True
End Sub

Private Sub mnuBackColor_Click()
    Dim col As Long

    On Error GoTo errBackColor
    col = Ruler.picRuler.backColor
    col = ShowColorDlg(Ruler.hwnd, col)
    If col > -1 Then
        Ruler.picRuler.backColor = col
        Ruler.ProcRefreshRuler Ruler.Left, Ruler.Top
        SaveSetting App.Title, "Options", "BackColor", col
    End If
    Exit Sub

errBackColor:
    MsgBox "Fehler: " & Err.Number & vbCrLf & Err.Description
End Sub

Private Sub mnuBorder_Click(Index As Integer)
    mPopupMenuName = "mnuBorder"
    mPopupMenuCaption = mnuBorder(Index).Caption
    mPopupMenuIndex = Index
    mPopupMenuChecked = mnuBorder(Index).Checked
End Sub

Private Sub mnuClose_Click()
    On Error Resume Next
    Unload Capture
    Set Capture = Nothing
End Sub

Private Sub mnuColorCode_Click(Index As Integer)
    If Index = 0 Then
        mnuColorCode(0).Checked = True
        mnuColorCode(1).Checked = False
        mnuColorCode(2).Checked = False
        If MagGlass.Visible Then
            With MagGlass
                .mnuColorCode(0).Checked = True
                .mnuColorCode(1).Checked = False
                .mnuColorCode(2).Checked = False
            End With
        End If
    ElseIf Index = 1 Then
        mnuColorCode(0).Checked = False
        mnuColorCode(1).Checked = True
        mnuColorCode(2).Checked = False
        If MagGlass.Visible Then
            With MagGlass
                .mnuColorCode(0).Checked = False
                .mnuColorCode(1).Checked = True
                .mnuColorCode(2).Checked = False
            End With
        End If
    Else
        mnuColorCode(0).Checked = False
        mnuColorCode(1).Checked = False
        mnuColorCode(2).Checked = True
        If MagGlass.Visible Then
            With MagGlass
                .mnuColorCode(0).Checked = False
                .mnuColorCode(1).Checked = False
                .mnuColorCode(2).Checked = True
            End With
        End If
    End If
    ColorCode = Index
    On Error Resume Next
    SaveSetting App.Title, "Options", "ColorCode", ColorCode
End Sub

Private Sub mnuColorCollection_Click()
    On Error GoTo mnuColorCollection_Click_Error
    Call modMain.FillMenuColorCollection(Me, 6&) '6 = Position von Menü in Ruler-Menü
    Exit Sub

mnuColorCollection_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuColorCollection_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuColorCollectionItems_Click(Index As Integer)
    On Error GoTo mnuColorCollectionItems_Click_Error
    Clipboard.Clear
    Clipboard.SetText mnuColorCollectionItems(Index).Caption, vbCFText
    Exit Sub

mnuColorCollectionItems_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuColorCollectionItems_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuEnd_Click()
    On Error Resume Next
    If mnuEnd.Caption = "Schließen" Then
        Ruler.Hide
    Else
        Unload Ruler
    End If
End Sub

Private Sub mnuFileOpen_Click()
    mPopupMenuName = "mnuFileOpen"
    mPopupMenuCaption = mnuFileOpen.Caption
    mPopupMenuIndex = -1
    mPopupMenuChecked = mnuFileOpen.Checked
End Sub

Private Sub mnuFilePaste_Click()
    mPopupMenuName = "mnuFilePaste"
    mPopupMenuCaption = mnuFilePaste.Caption
    mPopupMenuIndex = -1
    mPopupMenuChecked = mnuFilePaste.Checked
End Sub

Private Sub mnuFileSave_Click()
    mPopupMenuName = "mnuFileSave"
    mPopupMenuCaption = mnuFileSave.Caption
    mPopupMenuIndex = -1
    mPopupMenuChecked = mnuFileSave.Checked
End Sub

Private Sub mnuFix_Click(Index As Integer)
    Dim ret As String
    Dim X As Long, Y As Long
    Dim i As Integer
    Dim padPx As Long
    Dim monDpi As Long
    Dim dpiScale As Single

    On Error GoTo mnuFix_Click_Error
    If Capture Is Nothing Then Exit Sub

    With Capture
        padPx = .FramePadPx

        ' Skalierungsfaktor für die linke obere Ecke ermitteln, falls virtueller DPI-Modus aktiv ist
        If DpiMode = 1 Then
            monDpi = modMain.GetDpiForPoint(.Left \ LTwipsPerPixelX, .Top \ LTwipsPerPixelY)
            If monDpi <= 0 Then monDpi = PrimaryScreenDpi
            dpiScale = CSng(monDpi) / 96!
        Else
            dpiScale = 1!
        End If

        Select Case Index
            Case 0: X = 16:  Y = 16
            Case 1: X = 24:  Y = 24
            Case 2: X = 32:  Y = 32
            Case 3: X = 48:  Y = 48
            Case 4: X = 64:  Y = 64
            Case 5: X = 128: Y = 128
            Case 6: X = 256: Y = 256
            Case Else
                ' Aktuelle (bei DpiMode = 1 zurückskalierte) innere Größe als Vorgabe in der InputBox anzeigen
                X = CLng(((.Width \ LTwipsPerPixelX) - (2 * padPx)) / dpiScale)
                Y = CLng(((.Height \ LTwipsPerPixelY) - (2 * padPx)) / dpiScale)
                ret = Trim$(InputBox("Gewünschte Abmessungen im Format x,y eingeben." & vbCrLf & "Für ein Quadrat reicht die Eingabe einer einzelnen Zahl.", "Selbstdefinierter Screenshot", X & "," & Y))
                If Len(ret) = 0 Then Exit Sub
                If IsNumeric(Left$(ret, 1)) Then
                    For i = 1 To Len(ret)
                        If Not IsNumeric(mid$(ret, i, 1)) Then Exit For
                    Next
                    If i > Len(ret) And IsNumeric(ret) Then
                        X = CLng(Val(ret))
                        Y = X
                    Else
                        X = CLng(Val(Left$(ret, i - 1)))
                        Y = CLng(Val(mid$(ret, i + 1)))
                    End If
                    If X < 12 Then X = 12
                    If Y < 12 Then Y = 12
                Else
                    MsgBox ret & vbCrLf & "Wirklich?", vbExclamation, ":-("
                    Exit Sub
                End If
        End Select

        ' Gewünschte Pixelmaße mit dem DPI-Faktor des Zielmonitors in physikalische Pixel umrechnen
        X = CLng(X * dpiScale)
        Y = CLng(Y * dpiScale)
        .Move .Left, .Top, (X + 2 * padPx) * LTwipsPerPixelX, (Y + 2 * padPx) * LTwipsPerPixelY
    End With
    Exit Sub

mnuFix_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuFix_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuFonts_Click()
    Dim TmpFName As String
    Dim LFnt As LOGFONT
    Dim CF_T As CHOOSEFONT_TYPE

    On Error GoTo mnuFonts_Click_Error
    ' Dialog-Eigenschaften setzen
    With CF_T
        .nSizeMax = 12
        .nSizeMin = 4
        .Flags = CF_SCREENFONTS Or CF_FORCEFONTEXIST Or CF_EFFECTS Or CF_INITTOLOGFONTSTRUCT Or CF_LIMITSIZE Or CF_NOSCRIPTSEL
        .hwndOwner = Ruler.hwnd
        .lStructSize = Len(CF_T)
        .lpLogFont = VarPtr(LFnt)
        .hInstance = App.hInstance
        .hDC = 0
        .nFontType = SCREEN_FONTTYPE
        .rgbColors = Convert_OLEtoRBG(Ruler.picRuler.ForeColor)
    End With

    TmpFName = Ruler.picRuler.fontName
    TmpFName = StrConv(TmpFName, vbFromUnicode)
    LFnt.lfFaceName = TmpFName & vbNullChar
    With LFnt
        .lfHeight = Ruler.picRuler.FontSize * -20 / LTwipsPerPixelY
        .lfWeight = IIf(Ruler.picRuler.fontBold, FW_BOLD, FW_NORMAL)
        .lfItalic = Abs(Ruler.picRuler.fontItalic)
        .lfUnderline = Abs(Ruler.picRuler.fontUnderline)
        .lfStrikeOut = Abs(Ruler.picRuler.FontStrikethru)
        .lfOutPrecision = OUT_TT_PRECIS
        .lfQuality = ANTIALIASED_QUALITY
        .lfCharSet = DEFAULT_CHARSET
        .lfPitchAndFamily = VARIABLE_PITCH
    End With

    ' Dialog aufrufen
    If ChooseFont(CF_T) = 0 Then Exit Sub
    TmpFName = StrConv(LFnt.lfFaceName, vbUnicode)

    With Ruler.picRuler
        With .Font
            .Name = Left$(TmpFName, InStr(1, TmpFName, vbNullChar) - 1)
            .bold = CBool(LFnt.lfWeight >= FW_BOLD)
            .Italic = CBool(LFnt.lfItalic)
            .Underline = CBool(LFnt.lfUnderline)
            .Strikethrough = CBool(LFnt.lfStrikeOut)
            .Size = CF_T.iPointSize / 10
            SaveSetting App.Title, "Options", "FontBold", Abs(.bold)
            SaveSetting App.Title, "Options", "FontItalic", Abs(.Italic)
            SaveSetting App.Title, "Options", "FontUnderline", Abs(.Underline)
            SaveSetting App.Title, "Options", "FontStrikethru", Abs(.Strikethrough)
            SaveSetting App.Title, "Options", "FontSize", .Size
            SaveSetting App.Title, "Options", "FontName", .Name
        End With
        .ForeColor = CF_T.rgbColors
        SaveSetting App.Title, "Options", "ForeColor", .ForeColor
    End With
    Ruler.ProcRefreshRuler Ruler.Left, Ruler.Top
    Exit Sub

mnuFonts_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuFonts_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuForeColor_Click()
    Dim col As Long

    On Error GoTo errForeColor
    col = Ruler.picRuler.ForeColor
    col = ShowColorDlg(Ruler.hwnd, col)
    If col > -1 Then
        Ruler.picRuler.ForeColor = col
        Ruler.ProcRefreshRuler Ruler.Left, Ruler.Top
        SaveSetting App.Title, "Options", "ForeColor", col
    End If
    Exit Sub

errForeColor:
    MsgBox "Fehler: " & Err.Number & vbCrLf & Err.Description
End Sub

Private Sub mnuHelpF_Click()
    On Error GoTo mnuHelpF_Click_Error
    ShellExec "https://docs.ww-a.de/doku.php/pixellineal:bildeditor", vbNormalFocus
    Exit Sub

mnuHelpF_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuHelpF_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuHelpR_Click()
    On Error Resume Next
    ShellExec "https://docs.ww-a.de/doku.php/pixellineal:start", vbNormalFocus
End Sub

Private Sub mnuHelpS_Click()
    On Error Resume Next
    ShellExec "https://docs.ww-a.de/doku.php/pixellineal:screenshot", vbNormalFocus
End Sub

Private Sub mnuInfo_Click()
    MsgBox modMain.GetInfo, vbInformation, "Pixel-Lineal"
End Sub

Private Sub mnuInternet_Click()
    On Error GoTo mnuInternet_Click_Error
    ShellExec "https://www.ww-a.de/pixellineal.html", vbNormalFocus
    Exit Sub

mnuInternet_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuInternet_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuMagColor_Click()
    Dim isMagGlass As Boolean

    On Error GoTo mnuMagColor_Click_Error
    If MagGlass.Visible Then
        If WindowsVersion >= 100 Then
            isMagGlass = True
            MagGlass.Visible = False
        End If
    End If
    Set MagColor = New frmMagColor
    MagColor.Show vbModal, Me
    Unload MagColor
    If MagColor.PipColor <> &H1000000 Then
        If MagColor.PipColor > 0 Then CopyRGB MagColor.PipColor
    End If
    Set MagColor = Nothing

mnuMagColor_Click_Resume:
    On Error Resume Next
    If isMagGlass Then MagGlass.Visible = True
    Exit Sub

mnuMagColor_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuMagColor_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
    Resume mnuMagColor_Click_Resume
End Sub

Private Sub mnuMarkColor_Click()
    Dim col As Long

    On Error GoTo errMarkColor
    col = Ruler.MarkerColor
    col = ShowColorDlg(Ruler.hwnd, col)
    If col > -1 Then
        Ruler.MarkerColor = col
        Ruler.ProcRefreshRuler Ruler.Left, Ruler.Top
        SaveSetting App.Title, "Options", "MarkColor", col
    End If
    Exit Sub

errMarkColor:
    MsgBox "Fehler: " & Err.Number & vbCrLf & Err.Description
End Sub

Private Sub mnuOrientation_Click()
    On Error GoTo mnuOrientation_Click_Error
    Ruler.Orientation = Abs(Ruler.Orientation - 1)
    Exit Sub

mnuOrientation_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuOrientation_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuPal_Click(Index As Integer)
    mPopupMenuName = "mnuPal"
    mPopupMenuIndex = Index
    mPopupMenuChecked = mnuBorder(Index).Checked
End Sub

Private Sub mnuPrint_Click()
    mPopupMenuName = "mnuPrint"
    mPopupMenuCaption = mnuFileOpen.Caption
    mPopupMenuIndex = -1
    mPopupMenuChecked = mnuPrint.Checked
End Sub

Private Sub mnuReset_Click()
    mPopupMenuName = "mnuReset"
    mPopupMenuIndex = -1
End Sub

Private Sub mnuRestoreSettings_Click()
    On Error Resume Next
    With Ruler
        .MarkerColor = RGB(255, 0, 0)
        With .picRuler
            With .Font
                .Name = "Arial"
                .bold = False
                .Italic = False
                .Underline = False
                .Strikethrough = False
                .Size = 6
            End With
            .ForeColor = RGB(132, 132, 132)
            .backColor = RGB(255, 255, 231)
        End With
        .ProcRefreshRuler .Left, .Top
    End With
    DeleteSetting App.Title, "Options", "FontBold"
    DeleteSetting App.Title, "Options", "FontItalic"
    DeleteSetting App.Title, "Options", "FontName"
    DeleteSetting App.Title, "Options", "FontSize"
    DeleteSetting App.Title, "Options", "FontStrikethru"
    DeleteSetting App.Title, "Options", "FontUnderline"
    DeleteSetting App.Title, "Options", "BackColor"
    DeleteSetting App.Title, "Options", "ForeColor"
    DeleteSetting App.Title, "Options", "MarkColor"
End Sub

Private Sub mnuRMagGlass_Click()
    On Error GoTo mnuRMagGlass_Click_Error
    ToggleMagGlass
    Exit Sub

mnuRMagGlass_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuRMagGlass_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuRuler_Click()
    On Error GoTo mnuRuler_Click_Error
    Ruler.Show
    Exit Sub

mnuRuler_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuRuler_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuScreenShot_Click()
    On Error GoTo mnuScreenShot_Click_Error
    If Capture Is Nothing Then
        Set Capture = New frmCapture
        Capture.Show vbModeless, Me
    Else
        Unload Capture
        Set Capture = Nothing
    End If
    Exit Sub

mnuScreenShot_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuScreenShot_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuShowSize_Click()
    mnuShowSize.Checked = Not mnuShowSize.Checked
    Capture.lblSize.Visible = mnuShowSize.Checked
    SaveSetting App.Title, "Options", "ShowSize", Abs(mnuShowSize.Checked)
End Sub

Private Sub mnuSMagGlass_Click()
    On Error GoTo mnuSMagGlass_Click_Error
    ToggleMagGlass
    Exit Sub

mnuSMagGlass_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Menu.mnuSMagGlass_Click." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub mnuUpdates_Click()
    On Error Resume Next
    Call modMain.CheckVersion
End Sub

Private Sub MRuler_Click()
    Dim h1 As Long, h2 As Long

    If Capture Is Nothing And isImgEditor = False Then mnuEnd.Caption = "Beenden" Else mnuEnd.Caption = "Schließen"
    If PrimaryScaleFactor > 1 Then
        h1 = GetMenu(Me.hwnd)            'Hauptmenü
        h2 = GetSubMenu(h1, 0&)          'MRuler
        SetScaledMenuIcon h2, 4, picMenuRuler(5).Picture   'mnuMarker (falls Caption geändert wurde)
        SetScaledMenuIcon h2, 15, picMenuFile(11).Picture  'mnuEnd
    End If
End Sub

Private Sub mruFile_Click(Index As Integer)
    mPopupMenuName = "mruFile"
    mPopupMenuCaption = mruFile(Index).Caption
    mPopupMenuIndex = Index
    mPopupMenuChecked = mruFile(Index).Checked
End Sub

Private Sub mruPaste_Click(Index As Integer)
    mPopupMenuName = "mruPaste"
    mPopupMenuCaption = mruPaste(Index).Caption
    mPopupMenuIndex = Index
    mPopupMenuChecked = mruPaste(Index).Checked
End Sub

Private Sub MScreenShot_Click()
    Dim h1 As Long, h2 As Long

    If Capture Is Nothing And isImgEditor = False Then mnuEnd.Caption = "Beenden" Else mnuEnd.Caption = "Schließen"
    If PrimaryScaleFactor > 1 Then
        h1 = GetMenu(Me.hwnd)            'Hauptmenü
        h2 = GetSubMenu(h1, 0&)          'MRuler
        SetScaledMenuIcon h2, 4, picMenuRuler(5).Picture   'mnuMarker (falls Caption geändert wurde)
        SetScaledMenuIcon h2, 14, picMenuFile(11).Picture  'mnuEnd
    End If
End Sub

