VERSION 5.00
Begin VB.UserControl ToolBar 
   Alignable       =   -1  'True
   Appearance      =   0  '2D
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000005&
   ClientHeight    =   1560
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13128
   ScaleHeight     =   130
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   1094
   ToolboxBitmap   =   "toolbar.ctx":0000
   Begin VB.Timer tRefresh 
      Interval        =   1000
      Left            =   10890
      Top             =   0
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   19
      Left            =   5520
      Picture         =   "toolbar.ctx":0402
      ToolTipText     =   "Pfeil"
      Top             =   1200
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   17
      Left            =   5520
      Picture         =   "toolbar.ctx":078C
      ToolTipText     =   "Pfeil"
      Top             =   960
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   16
      Left            =   5520
      Picture         =   "toolbar.ctx":0B16
      ToolTipText     =   "Pfeil"
      Top             =   720
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   15
      Left            =   5520
      Picture         =   "toolbar.ctx":0EA0
      ToolTipText     =   "Pfeil"
      Top             =   480
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   14
      Left            =   5280
      Picture         =   "toolbar.ctx":122A
      ToolTipText     =   "Pfeil"
      Top             =   1200
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   12
      Left            =   5280
      Picture         =   "toolbar.ctx":15B4
      ToolTipText     =   "Pfeil"
      Top             =   960
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   11
      Left            =   5280
      Picture         =   "toolbar.ctx":193E
      ToolTipText     =   "Pfeil"
      Top             =   720
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   10
      Left            =   5280
      Picture         =   "toolbar.ctx":1CC8
      ToolTipText     =   "Pfeil"
      Top             =   480
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   9
      Left            =   5040
      Picture         =   "toolbar.ctx":2052
      ToolTipText     =   "Pfeil"
      Top             =   1200
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   7
      Left            =   5040
      Picture         =   "toolbar.ctx":23DC
      ToolTipText     =   "Pfeil"
      Top             =   960
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   6
      Left            =   5040
      Picture         =   "toolbar.ctx":2766
      ToolTipText     =   "Pfeil"
      Top             =   720
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   5
      Left            =   5040
      Picture         =   "toolbar.ctx":2AF0
      ToolTipText     =   "Pfeil"
      Top             =   480
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   4
      Left            =   4800
      Picture         =   "toolbar.ctx":2E7A
      ToolTipText     =   "Pfeil"
      Top             =   1200
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   2
      Left            =   4800
      Picture         =   "toolbar.ctx":3204
      ToolTipText     =   "Pfeil"
      Top             =   960
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   1
      Left            =   4800
      Picture         =   "toolbar.ctx":358E
      ToolTipText     =   "Pfeil"
      Top             =   720
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image icnArrow 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   216
      Index           =   0
      Left            =   4800
      Picture         =   "toolbar.ctx":3918
      ToolTipText     =   "Pfeil"
      Top             =   480
      Visible         =   0   'False
      Width           =   216
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   10
      Left            =   6972
      Picture         =   "toolbar.ctx":3CA2
      ToolTipText     =   "Legende"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image imgLegend 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   0
      Left            =   2976
      Picture         =   "toolbar.ctx":40A4
      Top             =   492
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgLegend 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   2
      Left            =   2700
      Picture         =   "toolbar.ctx":44A6
      Top             =   660
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgLegend 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   1
      Left            =   2700
      Picture         =   "toolbar.ctx":48A8
      Top             =   456
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   6
      Left            =   5652
      Picture         =   "toolbar.ctx":4CAA
      ToolTipText     =   "Verwischen"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image imgRuler 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   1
      Left            =   660
      Picture         =   "toolbar.ctx":50AC
      ToolTipText     =   "Pixel-Lineal"
      Top             =   660
      Width           =   204
   End
   Begin VB.Image imgRuler 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   0
      Left            =   660
      Picture         =   "toolbar.ctx":54AE
      Top             =   456
      Width           =   204
   End
   Begin VB.Image imgSize 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   0
      Left            =   2316
      Picture         =   "toolbar.ctx":58B0
      ToolTipText     =   "Bild zuschneiden"
      Top             =   456
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgSize 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   1
      Left            =   2316
      Picture         =   "toolbar.ctx":5CB2
      Top             =   660
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   18
      Left            =   1872
      Picture         =   "toolbar.ctx":60B4
      ToolTipText     =   "Pixel-Lineal"
      Top             =   0
      Width           =   204
   End
   Begin VB.Shape shBorder 
      BorderColor     =   &H00C0C000&
      Height          =   285
      Left            =   3630
      Top             =   495
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   14
      Left            =   168
      Picture         =   "toolbar.ctx":64B6
      ToolTipText     =   "Menü"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   11
      Left            =   7308
      Picture         =   "toolbar.ctx":68B8
      ToolTipText     =   "Text"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image imgUndo 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   0
      Left            =   1716
      Picture         =   "toolbar.ctx":6CBA
      Top             =   456
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgUndo 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   1
      Left            =   1716
      Picture         =   "toolbar.ctx":70BC
      Top             =   696
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgRedo 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   0
      Left            =   1956
      Picture         =   "toolbar.ctx":74BE
      Top             =   456
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgRedo 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   1
      Left            =   1956
      Picture         =   "toolbar.ctx":78C0
      Top             =   696
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgNew 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   0
      Left            =   996
      Picture         =   "toolbar.ctx":7CC2
      Top             =   456
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgNew 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   1
      Left            =   996
      Picture         =   "toolbar.ctx":80C4
      Top             =   696
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgCopy 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   0
      Left            =   1236
      Picture         =   "toolbar.ctx":84C6
      ToolTipText     =   "Bild in die Zwischenablage kopieren"
      Top             =   456
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image imgCopy 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   1
      Left            =   1236
      Picture         =   "toolbar.ctx":88C8
      ToolTipText     =   "Bild in die Zwischenablage kopieren"
      Top             =   696
      Visible         =   0   'False
      Width           =   204
   End
   Begin VB.Image tbSeparator 
      Appearance      =   0  '2D
      Height          =   192
      Index           =   2
      Left            =   7512
      Picture         =   "toolbar.ctx":8CCA
      Top             =   0
      Width           =   192
   End
   Begin VB.Image tbTextstyle 
      Appearance      =   0  '2D
      Height          =   84
      Left            =   10200
      Picture         =   "toolbar.ctx":9054
      ToolTipText     =   "Schrifteinstellungen"
      Top             =   96
      Width           =   84
   End
   Begin VB.Label lblTextstyle 
      Appearance      =   0  '2D
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      Caption         =   " 8 - Verdana"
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
      Height          =   216
      Left            =   7740
      TabIndex        =   0
      ToolTipText     =   "Schrifteinstellungen"
      Top             =   0
      Width           =   1116
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   0
      Left            =   3792
      Picture         =   "toolbar.ctx":917E
      ToolTipText     =   "Zeiger"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   1
      Left            =   4092
      Picture         =   "toolbar.ctx":9580
      ToolTipText     =   "Freihand"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   2
      Left            =   4392
      Picture         =   "toolbar.ctx":9982
      ToolTipText     =   "Linie"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   3
      Left            =   4692
      Picture         =   "toolbar.ctx":9D84
      ToolTipText     =   "Rechteck"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   5
      Left            =   5352
      Picture         =   "toolbar.ctx":A186
      ToolTipText     =   "Markierer"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   192
      Index           =   8
      Left            =   6372
      Picture         =   "toolbar.ctx":A588
      ToolTipText     =   "Pfeil"
      Top             =   0
      Width           =   192
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   7
      Left            =   6012
      Picture         =   "toolbar.ctx":A912
      ToolTipText     =   "Füllen"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   4
      Left            =   4992
      Picture         =   "toolbar.ctx":AD14
      ToolTipText     =   "Kreis"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   9
      Left            =   6672
      Picture         =   "toolbar.ctx":B116
      ToolTipText     =   "Legende"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   21
      Left            =   3132
      Picture         =   "toolbar.ctx":B518
      ToolTipText     =   "Rückgängig"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   22
      Left            =   3372
      Picture         =   "toolbar.ctx":B91A
      ToolTipText     =   "Wiederherstellen"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbSeparator 
      Appearance      =   0  '2D
      Height          =   192
      Index           =   1
      Left            =   3612
      Picture         =   "toolbar.ctx":BD1C
      Top             =   0
      Width           =   192
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   16
      Left            =   852
      Picture         =   "toolbar.ctx":C0A6
      ToolTipText     =   "Bild in die Zwischenablage kopieren"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbSeparator 
      Appearance      =   0  '2D
      Height          =   192
      Index           =   0
      Left            =   2988
      Picture         =   "toolbar.ctx":C4A8
      Top             =   0
      Width           =   192
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   15
      Left            =   492
      Picture         =   "toolbar.ctx":C832
      ToolTipText     =   "Neu aus Screenshot"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   19
      Left            =   2172
      Picture         =   "toolbar.ctx":CC34
      ToolTipText     =   "Lupe"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   13
      Left            =   1212
      Picture         =   "toolbar.ctx":D036
      ToolTipText     =   "Bild aus Zwischenablage einfügen"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   12
      Left            =   2748
      Picture         =   "toolbar.ctx":D438
      ToolTipText     =   "Bild zuschneiden"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   17
      Left            =   1572
      Picture         =   "toolbar.ctx":D83A
      ToolTipText     =   "Rahmen/Schatten/Abrisskante(n) einfügen"
      Top             =   0
      Width           =   204
   End
   Begin VB.Image tbTool 
      Appearance      =   0  '2D
      Height          =   204
      Index           =   20
      Left            =   2448
      Picture         =   "toolbar.ctx":DC3C
      ToolTipText     =   "Verkleinern"
      Top             =   0
      Width           =   204
   End
End
Attribute VB_Name = "ToolBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==============================================================================
' Modul:   ucToolBar
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

Private mSelected(1) As Integer
Private mFontSize As Single
Private mArrowStyle As Integer

Public Enum tbButtons
    tbPointer = 0
    tbFreehand = 1
    tbLine = 2
    tbRectangle = 3
    tbCyrcle = 4
    tbMarker = 5
    tbObfus = 6
    tbFill = 7
    tbArrow = 8
    tbLegend = 9
    tbDimension = 10
    tbText = 11
    tbCrop = 12
    tbPaste = 13
    
    tbMenu = 14
    tbNew = 15
    tbCopy = 16
    tbBorderStyle = 17
    tbLineal = 18
    tbMagGlass = 19
    tbScale = 20
    tbUndo = 21
    tbRedo = 22
    tbFont = 23
    tbTear = 24
    tbExtend = 26
End Enum

Public Enum tbBorder
    tbbBorder = 0
    tbbTearTop = 2
    tbbTearRight = 3
    tbbTearBottom = 4
    tbbTearLeft = 5
    tbbTearMiddle = 6
    tbbShadow = 7
    tbbTearTopRight = 9
    tbbTearBottomRight = 10
    tbbTearBottomLeft = 11
    tbbTearTopLeft = 12
End Enum
    

Public Event Click(ByVal Value As tbButtons, ByVal X As Long)
Public Event Change(ByVal NewValue As tbButtons, ByVal OldValue As tbButtons, ByRef cancel As Boolean)
Public Event MenuClick(Name As String, Caption As String, Index As Integer, Checked As Boolean)


Public Property Get Arrow() As Integer
    Arrow = mArrowStyle
End Property

Public Property Let Arrow(ByVal vNewValue As Integer)
Dim i As Integer
    If vNewValue = 3 Or vNewValue = 8 Or vNewValue = 13 Or vNewValue = 18 Or vNewValue > 19 Then vNewValue = 0
    mArrowStyle = vNewValue
    tbTool(tbArrow).Picture = icnArrow(mArrowStyle)
    For i = Menu.mnuArrow.LBound To Menu.mnuArrow.UBound
        Menu.mnuArrow(i).Checked = (i = mArrowStyle)
    Next i
    
    ' Falls Multi-Tool Legende aktiv ist, aber ein Mauszeiger (4, 9, 14, 19) gewählt wurde -> Legende abwählen
    If mSelected(1) = tbLegend And (mArrowStyle = 4 Or mArrowStyle = 9 Or mArrowStyle = 14 Or mArrowStyle = 19) Then
        mSelected(1) = -1
        tbTool(tbLegend).Picture = imgLegend(0).Picture
        tbTool(tbLegend).BorderStyle = vbBSNone
    End If
End Property

Public Property Get Enabled(Button As tbButtons) As Boolean
    Enabled = tbTool(Button).Enabled
End Property

Public Property Let Enabled(Button As tbButtons, ByVal vNewValue As Boolean)
    tbTool(Button).Enabled = vNewValue
    Select Case True
        Case Button = tbUndo And vNewValue
            tbTool(tbUndo).Picture = imgUndo(0).Picture
        Case Button = tbUndo And Not vNewValue
            tbTool(tbUndo).Picture = imgUndo(1).Picture
        Case Button = tbRedo And vNewValue
            tbTool(tbRedo).Picture = imgRedo(0).Picture
        Case Button = tbRedo And Not vNewValue
            tbTool(tbRedo).Picture = imgRedo(1).Picture
    End Select
End Property
Public Property Get FontBackground() As Long
    FontBackground = lblTextstyle.backColor
End Property
Public Property Let FontBackground(ByVal vNewValue As Long)
    lblTextstyle.backColor = vNewValue
End Property
Public Property Get Font() As StdFont
    Set Font = New StdFont
    Font = lblTextstyle.Font
    Font.Size = mFontSize
End Property
Public Property Get fontBold() As Boolean
    fontBold = lblTextstyle.fontBold
End Property
Public Property Let fontBold(ByVal vNewValue As Boolean)
    lblTextstyle.fontBold = vNewValue
End Property
Public Property Get fontColor() As Long
    fontColor = lblTextstyle.ForeColor
End Property
Public Property Let fontColor(ByVal vNewValue As Long)
    If vNewValue > 16777215 Then vNewValue = 16777215
    lblTextstyle.ForeColor = vNewValue
End Property
Public Property Get fontItalic() As Boolean
    fontItalic = lblTextstyle.fontItalic
End Property
Public Property Let fontItalic(ByVal vNewValue As Boolean)
    lblTextstyle.fontItalic = vNewValue
End Property

'========================================

Public Property Get fontName() As String
    fontName = lblTextstyle.fontName
End Property
Public Property Let fontName(ByVal vNewValue As String)
    lblTextstyle.fontName = vNewValue
    lblTextstyle.Caption = mFontSize & " - " & vNewValue
    tbTextstyle.Left = lblTextstyle.Left + lblTextstyle.Width + 8
End Property
Public Property Get FontSize() As Single
    FontSize = mFontSize
End Property
Public Property Let FontSize(ByVal vNewValue As Single)
    mFontSize = vNewValue
    lblTextstyle.Caption = mFontSize & " - " & lblTextstyle.fontName
End Property
Public Property Get FontStrikethru() As Boolean
    FontStrikethru = lblTextstyle.FontStrikethru
End Property
Public Property Let FontStrikethru(ByVal vNewValue As Boolean)
    lblTextstyle.FontStrikethru = vNewValue
End Property
Public Property Get fontUnderline() As Boolean
    fontUnderline = lblTextstyle.fontUnderline
End Property
Public Property Let fontUnderline(ByVal vNewValue As Boolean)
    lblTextstyle.fontUnderline = vNewValue
End Property


Public Property Get Selected() As tbButtons
    Selected = mSelected(0)
End Property

Public Property Let Selected(ByVal vNewValue As tbButtons)
Dim i As Integer
    If vNewValue > tbMenu And vNewValue <> tbTear Then vNewValue = tbPointer
    mSelected(0) = vNewValue
    For i = tbPointer To tbMenu
        tbTool(i).BorderStyle = Abs(mSelected(0) = i)
    Next
End Property

Public Property Get SelectedEx() As tbButtons
    SelectedEx = mSelected(1)
End Property

Public Sub SetButtonShift(Value As Boolean)
    If Value Then
        tbTool(tbNew).Picture = imgNew(1).Picture
        tbTool(tbCopy).Picture = imgCopy(1).Picture
        tbTool(tbCrop).Picture = imgSize(1).Picture
        tbTool(tbLineal).Picture = imgRuler(1).Picture
        If mSelected(0) = tbLine Then
            tbTool(tbLegend).Picture = imgLegend(1).Picture
        ElseIf mSelected(0) = tbArrow Then
            tbTool(tbLegend).Picture = imgLegend(2).Picture
        Else
            tbTool(tbLegend).Picture = imgLegend(0).Picture
        End If
    Else
        tbTool(tbNew).Picture = imgNew(0).Picture
        tbTool(tbCopy).Picture = imgCopy(0).Picture
        tbTool(tbCrop).Picture = imgSize(0).Picture
        tbTool(tbLineal).Picture = imgRuler(0).Picture
        If mSelected(1) = -1 Then tbTool(tbLegend).Picture = imgLegend(0).Picture
    End If
End Sub

Private Sub UserControl_Initialize()
    UserControl.Height = 330
    shBorder.Move 0, 3
    tbTool(tbMenu).Move 4, 4, 17, 17
    tbTool(tbNew).Move tbTool(tbMenu).Left + 20, 4, 17, 17
    tbTool(tbCopy).Move tbTool(tbNew).Left + 20, 4, 17, 17
    tbTool(tbPaste).Move tbTool(tbCopy).Left + 20, 4, 17, 17
    tbTool(tbBorderStyle).Move tbTool(tbPaste).Left + 20, 4, 17, 17
    tbTool(tbLineal).Move tbTool(tbBorderStyle).Left + 20, 4, 17, 17
    tbTool(tbMagGlass).Move tbTool(tbLineal).Left + 20, 4, 17, 17
    tbTool(tbScale).Move tbTool(tbMagGlass).Left + 20, 4, 17, 17
    tbTool(tbCrop).Move tbTool(tbScale).Left + 20, 4, 17, 17
        tbSeparator(0).Move tbTool(tbCrop).Left + 16, 4, 17, 17
    tbTool(tbUndo).Move tbSeparator(0).Left + 16, 4, 17, 17: tbTool(tbUndo).Enabled = False
    tbTool(tbRedo).Move tbTool(tbUndo).Left + 20, 4, 17, 17: tbTool(tbRedo).Enabled = False
        tbSeparator(1).Move tbTool(tbRedo).Left + 16, 4, 17, 17
    tbTool(tbPointer).Move tbSeparator(1).Left + 20, 4, 17, 17
    tbTool(tbFreehand).Move tbTool(tbPointer).Left + 20, 4, 17, 17
    tbTool(tbLine).Move tbTool(tbFreehand).Left + 20, 4, 17, 17
    tbTool(tbRectangle).Move tbTool(tbLine).Left + 20, 4, 17, 17
    tbTool(tbCyrcle).Move tbTool(tbRectangle).Left + 20, 4, 17, 17
    tbTool(tbMarker).Move tbTool(tbCyrcle).Left + 20, 4, 17, 17
    tbTool(tbObfus).Move tbTool(tbMarker).Left + 20, 4, 17, 17
    tbTool(tbFill).Move tbTool(tbObfus).Left + 20, 4, 17, 17
    tbTool(tbArrow).Move tbTool(tbFill).Left + 20, 4, 17, 17
    tbTool(tbLegend).Move tbTool(tbArrow).Left + 20, 4, 17, 17
    tbTool(tbDimension).Move tbTool(tbLegend).Left + 20, 4, 17, 17
    tbTool(tbText).Move tbTool(tbDimension).Left + 20, 4, 17, 17
        tbSeparator(2).Move tbTool(tbText).Left + 16, 4, 17, 17
    lblTextstyle.Move tbSeparator(2).Left + 20, 4
    tbTextstyle.Move lblTextstyle.Left + lblTextstyle.Width - 12, 8
    tbTextstyle.ZOrder
    mFontSize = 8
    lblTextstyle.Caption = mFontSize & " - " & lblTextstyle.fontName
    shBorder.ZOrder
    mSelected(1) = -1
    
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    RaiseEvent Click(-1, CLng(X))
    'Debug.Print tbTool(0).Height; tbTool(1).Height; tbTool(2).Height; tbTool(3).Height; tbTool(4).Height; tbTool(5).Height; tbTool(6).Height; tbTool(7).Height; tbTool(8).Height; tbTool(9).Height; tbTool(10).Height
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    shBorder.Visible = False
    tRefresh.Enabled = False
End Sub


Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    If UserControl.Ambient.UserMode Then tbTool(mSelected(0)).BorderStyle = vbFixedSingle
End Sub

Private Sub UserControl_Resize()
Dim lScaleWidth As Single, lScaleHeight As Single
    UserControl.Height = 375
    lScaleWidth = UserControl.ScaleWidth
    lScaleHeight = UserControl.ScaleHeight
    UserControl.Line (0, lScaleHeight - 1)-(lScaleWidth, lScaleHeight - 1), vbButtonShadow 'H
End Sub


'Click
Private Sub lblTextstyle_Click()
    RaiseEvent Click(tbFont, CLng(lblTextstyle.Left))
End Sub

Private Sub lblTextstyle_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    With lblTextstyle
        shBorder.Move .Left - 1, .Top - 1, lblTextstyle.Width + 2, .Height + 2
        shBorder.Visible = True
        tRefresh.Enabled = True
    End With
End Sub


Private Sub tRefresh_Timer()
Dim tCursorPos As POINTAPI, tToolbarPos As POINTAPI
    If shBorder.Visible Then
        GetCursorPos tCursorPos
        ClientToScreen UserControl.hwnd, tToolbarPos
        If tCursorPos.X > tToolbarPos.X And tCursorPos.X < tToolbarPos.X + UserControl.ScaleWidth Then
            If tCursorPos.Y > tToolbarPos.Y And tCursorPos.Y < tToolbarPos.Y + UserControl.ScaleHeight Then
                If tCursorPos.X > tToolbarPos.X + shBorder.Left And tCursorPos.X < tToolbarPos.X + shBorder.Left + shBorder.Width Then
                    Exit Sub
                End If
            End If
        End If
    End If
    shBorder.Visible = False
    tRefresh.Enabled = False
    
End Sub
Private Sub tbTextstyle_Click()
    RaiseEvent Click(tbFont, CLng(lblTextstyle.Left))
End Sub

Private Sub tbTextstyle_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    With lblTextstyle
        shBorder.Move .Left - 1, .Top - 1, lblTextstyle.Width + 2, .Height + 2
        shBorder.Visible = True
        tRefresh.Enabled = True
    End With
End Sub

Private Sub tbTool_Click(Index As Integer)
Dim i As Integer
Dim cancel As Boolean
Dim pmName As String
Dim pmCaption As String
Dim pmIndex As Integer
Dim pmChecked As Boolean

    If Index < tbMenu Then         'Selektions-Schalter
        If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) And Index = tbCrop Then
            SetButtonShift False
            RaiseEvent Click(tbExtend, tbTool(Index).Left)
            Exit Sub
        End If
        
        If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) And ( _
                (mSelected(0) = tbLine And Index = tbLegend) Or _
                (mSelected(0) = tbArrow And Index = tbLegend And Not (mArrowStyle = 4 Or mArrowStyle = 9 Or mArrowStyle = 14 Or mArrowStyle = 19))) Then
            mSelected(1) = Index
            If mSelected(0) = tbLine Then tbTool(tbLegend).Picture = imgLegend(1).Picture Else tbTool(tbLegend).Picture = imgLegend(2).Picture
            RaiseEvent Change(mSelected(0), Index, cancel)
        ElseIf CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) And ( _
                (mSelected(0) = tbLegend And Index = tbLine) Or _
                (mSelected(0) = tbLegend And Index = tbArrow And Not (mArrowStyle = 4 Or mArrowStyle = 9 Or mArrowStyle = 14 Or mArrowStyle = 19))) Then
            mSelected(1) = mSelected(0)
            If mSelected(0) = tbLine Then tbTool(tbLegend).Picture = imgLegend(1).Picture Else tbTool(tbLegend).Picture = imgLegend(2).Picture
            mSelected(0) = Index
            RaiseEvent Change(mSelected(0), mSelected(1), cancel)
        Else
            mSelected(1) = -1
            tbTool(tbLegend).Picture = imgLegend(0).Picture
            RaiseEvent Change(Index, mSelected(0), cancel)
            If cancel Then
                tbTool(Index).BorderStyle = vbBSNone
                Exit Sub
            Else
                mSelected(0) = Index
            End If
        End If
        
        For i = 0 To tbMenu - 1
            If i = mSelected(0) Or i = mSelected(1) Then
                tbTool(i).BorderStyle = vbFixedSingle
            Else
                tbTool(i).BorderStyle = vbBSNone
            End If
        Next
        
        ' 2. Jetzt erst das Pfeil-Menü öffnen (Button & Mauszeiger sind bereits aktiv!)
        If Index = tbArrow Then
            ' Sicherstellen, dass mSelected(0) = tbArrow auch in UpdateArrowCursor bereits aktiv ist:
            UserControl.Parent.ResetCursor tbArrow
            pmName = "Arrow"
            If Menu.GetPopupMenu(UserControl.Parent, tbTool(Index).Left * LTwipsPerPixelX, UserControl.Height, pmName, pmCaption, pmIndex, pmChecked) Then
                Me.Arrow = pmIndex
                UserControl.Parent.ResetCursor tbArrow
            End If
        End If

    ElseIf Index = tbMenu Then
        RaiseEvent Click(Index, tbTool(Index).Left)
        pmName = "File"
        If Menu.GetPopupMenu(UserControl.Parent, tbTool(Index).Left * LTwipsPerPixelX, UserControl.Height, pmName, pmCaption, pmIndex, pmChecked) Then
            RaiseEvent MenuClick(pmName, pmCaption, pmIndex, pmChecked)
        End If
    ElseIf Index = tbBorderStyle Then
        RaiseEvent Click(Index, tbTool(Index).Left)
        pmName = "Border"
        If Menu.GetPopupMenu(UserControl.Parent, tbTool(Index).Left * LTwipsPerPixelX, UserControl.Height, pmName, pmCaption, pmIndex, pmChecked) Then
            RaiseEvent MenuClick(pmName, pmCaption, pmIndex, pmChecked)
        End If
    Else
        RaiseEvent Click(Index, tbTool(Index).Left)
    End If

End Sub
Private Sub tbTool_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Index >= tbMenu Then
        tbTool(Index).BorderStyle = vbFixedSingle
    End If
End Sub

Private Sub tbTool_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    With tbTool(Index)
        shBorder.Move .Left - 1, .Top - 1, .Width + 2, .Height + 2
        shBorder.Visible = True
        tRefresh.Enabled = True
    End With
End Sub

Private Sub tbTool_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Index >= tbMenu Then
        tbTool(Index).BorderStyle = vbBSNone
    End If
End Sub
