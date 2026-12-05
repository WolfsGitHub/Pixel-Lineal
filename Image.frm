VERSION 5.00
Begin VB.Form frmImage 
   AutoRedraw      =   -1  'True
   Caption         =   "Pixel-Lineal"
   ClientHeight    =   4884
   ClientLeft      =   168
   ClientTop       =   516
   ClientWidth     =   13272
   Icon            =   "Image.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   4884
   ScaleWidth      =   13272
   StartUpPosition =   3  'Windows-Standard
   Begin VB.Timer tLegendTrack 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   120
      Top             =   600
   End
   Begin PixelLineal.ucScrollbar vScrl 
      Height          =   1092
      Left            =   600
      TabIndex        =   5
      Top             =   1200
      Width           =   288
      _ExtentX        =   508
      _ExtentY        =   1926
      SmoothScrollFactor=   0,5
   End
   Begin VB.PictureBox picViewport 
      Appearance      =   0  '2D
      BackColor       =   &H8000000C&
      BorderStyle     =   0  'Kein
      ForeColor       =   &H80000008&
      Height          =   2772
      Left            =   8640
      ScaleHeight     =   2772
      ScaleWidth      =   3852
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   960
      Width           =   3852
      Begin VB.PictureBox picPaste 
         Appearance      =   0  '2D
         AutoRedraw      =   -1  'True
         BackColor       =   &H008080FF&
         BorderStyle     =   0  'Kein
         ForeColor       =   &H80000008&
         Height          =   360
         Left            =   240
         ScaleHeight     =   360
         ScaleWidth      =   360
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   2040
         Visible         =   0   'False
         Width           =   360
      End
      Begin VB.PictureBox picImage 
         Appearance      =   0  '2D
         AutoRedraw      =   -1  'True
         BackColor       =   &H8000000A&
         BorderStyle     =   0  'Kein
         ForeColor       =   &H80000008&
         Height          =   1860
         Left            =   0
         ScaleHeight     =   155
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   211
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   0
         Width           =   2535
         Begin VB.TextBox TxtEditBox 
            BorderStyle     =   0  'Kein
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.4
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   720
            MultiLine       =   -1  'True
            TabIndex        =   4
            Text            =   "Image.frx":4492
            Top             =   480
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.Shape shpTextFrame 
            Height          =   372
            Left            =   1200
            Top             =   1200
            Visible         =   0   'False
            Width           =   972
         End
         Begin VB.Line linDimension 
            BorderColor     =   &H000000FF&
            Index           =   0
            Visible         =   0   'False
            X1              =   11
            X2              =   11
            Y1              =   85
            Y2              =   99
         End
         Begin VB.Line linDimension 
            BorderColor     =   &H000000FF&
            Index           =   1
            Visible         =   0   'False
            X1              =   8
            X2              =   32
            Y1              =   96
            Y2              =   96
         End
         Begin VB.Line linDimension 
            BorderColor     =   &H000000FF&
            Index           =   2
            Visible         =   0   'False
            X1              =   28
            X2              =   28
            Y1              =   85
            Y2              =   99
         End
         Begin VB.Shape shpDimension 
            BorderColor     =   &H000000FF&
            Height          =   75
            Left            =   225
            Top             =   1350
            Visible         =   0   'False
            Width           =   150
         End
      End
   End
   Begin PixelLineal.ToolBar TBar 
      Align           =   1  'Oben ausrichten
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   13272
      _ExtentX        =   23410
      _ExtentY        =   656
   End
   Begin PixelLineal.StatusBar SBar 
      Align           =   2  'Unten ausrichten
      Height          =   456
      Left            =   0
      TabIndex        =   0
      Top             =   4428
      Width           =   13272
      _ExtentX        =   23410
      _ExtentY        =   804
   End
   Begin PixelLineal.ucScrollbar hScrl 
      Height          =   288
      Left            =   240
      TabIndex        =   6
      Top             =   2520
      Width           =   1008
      _ExtentX        =   1778
      _ExtentY        =   508
      Orientation     =   1
      SmoothScrollFactor=   0,5
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   20
      Left            =   7320
      Picture         =   "Image.frx":449D
      Top             =   2520
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   18
      Left            =   7320
      Picture         =   "Image.frx":5167
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   13
      Left            =   7320
      Picture         =   "Image.frx":5E31
      Top             =   1440
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   8
      Left            =   7320
      Picture         =   "Image.frx":6AFB
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   3
      Left            =   6636
      Picture         =   "Image.frx":6C4D
      Top             =   2532
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   106
      Left            =   6636
      Picture         =   "Image.frx":6D9F
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   63
      Left            =   5976
      Picture         =   "Image.frx":6EF1
      Top             =   2532
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   62
      Left            =   5976
      Picture         =   "Image.frx":7043
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   61
      Left            =   5976
      Picture         =   "Image.frx":7195
      Top             =   1452
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   60
      Left            =   5976
      Picture         =   "Image.frx":72E7
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   53
      Left            =   5316
      Picture         =   "Image.frx":7439
      Top             =   2532
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   52
      Left            =   5316
      Picture         =   "Image.frx":758B
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   51
      Left            =   5316
      Picture         =   "Image.frx":76DD
      Top             =   1452
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   50
      Left            =   5316
      Picture         =   "Image.frx":782F
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   40
      Left            =   4656
      Picture         =   "Image.frx":7981
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   4
      Left            =   2016
      Picture         =   "Image.frx":864B
      Top             =   2532
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   9
      Left            =   2676
      Picture         =   "Image.frx":879D
      Top             =   2532
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   14
      Left            =   3336
      Picture         =   "Image.frx":88EF
      Top             =   2532
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   19
      Left            =   3996
      Picture         =   "Image.frx":8A41
      Top             =   2532
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   43
      Left            =   4656
      Picture         =   "Image.frx":8B93
      Top             =   2532
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   42
      Left            =   4656
      Picture         =   "Image.frx":8CE5
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   41
      Left            =   4656
      Picture         =   "Image.frx":8E37
      Top             =   1452
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   71
      Left            =   6636
      Picture         =   "Image.frx":8F89
      Top             =   1452
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   17
      Left            =   3996
      Picture         =   "Image.frx":90DB
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   12
      Left            =   3336
      Picture         =   "Image.frx":922D
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   7
      Left            =   2676
      Picture         =   "Image.frx":937F
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   2
      Left            =   2016
      Picture         =   "Image.frx":94D1
      Top             =   1992
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   16
      Left            =   3996
      Picture         =   "Image.frx":9623
      Top             =   1452
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   11
      Left            =   3336
      Picture         =   "Image.frx":9775
      Top             =   1452
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   6
      Left            =   2676
      Picture         =   "Image.frx":98C7
      Top             =   1452
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   1
      Left            =   2016
      Picture         =   "Image.frx":9A19
      Top             =   1452
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   15
      Left            =   3996
      Picture         =   "Image.frx":9B6B
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   10
      Left            =   3336
      Picture         =   "Image.frx":9CBD
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   5
      Left            =   2676
      Picture         =   "Image.frx":9E0F
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   0
      Left            =   2016
      Picture         =   "Image.frx":9F61
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
   Begin VB.Image curPointer 
      Appearance      =   0  '2D
      BorderStyle     =   1  'Fest Einfach
      Height          =   408
      Index           =   70
      Left            =   6636
      Picture         =   "Image.frx":A0B3
      Top             =   912
      Visible         =   0   'False
      Width           =   408
   End
End
Attribute VB_Name = "frmImage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ==============================================================================
' Modul:   frmImage
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

'---------------------------------------------------------------------------------------
' Enumeration : eAction
' Zweck       : Steuert die Phasen einer mehrstufigen Zeichenaktion (Start/Ende).
'---------------------------------------------------------------------------------------
Private Enum eAction
    ActionStart
    ActionEnd
End Enum

'---------------------------------------------------------------------------------------
' Enumeration : ePasteHandle
' Zweck       : Kennzeichnet die aktive Griffposition (Ecke, Kante oder Innenfläche)
'               beim Verschieben, Skalieren oder Beschneiden von picPaste.
'---------------------------------------------------------------------------------------
Private Enum ePasteHandle
    phNone = 0
    phMove = 1
    phTopLeft = 2
    phTop = 3
    phTopRight = 4
    phRight = 5
    phBottomRight = 6
    phBottom = 7
    phBottomLeft = 8
    phLeft = 9
End Enum

'---------------------------------------------------------------------------------------
' Typ         : tDrawStyle
' Zweck       : Sichert die aktuellen GDI-Zeicheneigenschaften von picImage vor
'               temporären Zeichenoperationen.
'---------------------------------------------------------------------------------------
Private Type tDrawStyle
    DrawStyle As Integer
    DrawMode As Integer
    DrawWidth As Integer
    FillStyle As Integer
End Type

'---------------------------------------------------------------------------------------
' Typ         : tGUID
' Zweck       : Repräsentiert einen 128-Bit-COM-Schnittstellenbezeichner (IID) für
'               OleCreatePictureIndirect.
'---------------------------------------------------------------------------------------
Private Type tGUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

'---------------------------------------------------------------------------------------
' Typ         : tMONITORINFO
' Zweck       : Bildschirmeigenschaften
'---------------------------------------------------------------------------------------
Private Type tMONITORINFO
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As Long
End Type

'---------------------------------------------------------------------------------------
' Typ         : tPictDescIcon
' Zweck       : Beschreibt ein Icon- oder Cursor-Handle für die Konvertierung in ein
'               VB6-StdPicture-Objekt über OleCreatePictureIndirect.
'---------------------------------------------------------------------------------------
Private Type tPictDescIcon
    cbSizeOfStruct As Long
    picType As Long
    hIcon As Long
End Type

'---------------------------------------------------------------------------------------
' Typ         : tWorkControl
' Zweck       : Speichert den aktuellen Zeichenmodus sowie Start-, Zwischen- und
'               Endkoordinaten während laufender Maus-Ziehoperationen.
'---------------------------------------------------------------------------------------
Private Type tWorkControl
    DrawMode As Integer
    x0 As Long
    y0 As Long
    x1 As Long
    y1 As Long
    x2 As Long
    y2 As Long
End Type

'---------------------------------------------------------------------------------------
' Modulweite Status- und Arbeitsvariablen
'---------------------------------------------------------------------------------------
Private mArrowCursor As Long          ' Handle des dynamisch erzeugten GDI+-Pfeil-Cursors
Private mCurrentFileName As String    ' Pfad der aktuell geöffneten bzw. gespeicherten Bilddatei
Private mDrawStyle As tDrawStyle      ' Zwischenspeicher der picImage-Zeicheneigenschaften
Private mArrowLegend As frmArrowLegend 'Fenster für Legende
Private mGradingVisible As Boolean    ' Sichtbarkeit der Lineal-Skalierung an den Bildrändern
Private mPasteCropRect As RECT        ' Aktueller Ausschnitt im Originalbild in Pixeln (Left, Top, Right=Width, Bottom=Height)
Private mPasteHandle As ePasteHandle  ' Aktuell gezogene Kante/Ecke bzw. Verschiebemodus von picPaste
Private mPasteLastWasCrop As Boolean  ' Merkt sich, ob die letzte Transformation ein Zuschnitt (Shift) war
Private mPasteOrigPic As StdPicture   ' Unskaliertes bzw. eingefrorenes Ausgangsbild für picPaste-Transformationen
Private mPasteShadowSteps As Long     ' Für Schatten im Paste-Modus
Private mPasteStartCrop As RECT       ' Ausschnitt zu Beginn des Ziehens
Private mPasteStartRect As RECT       ' Startposition & -größe von picPaste in Twips (Left, Top, Right=Width, Bottom=Height)
Private mTextOverhang As Long         ' Breitenpuffer (in Pixeln) für Zeichenüberhänge in TxtEditBox
Private mUndoStack As clsUndoStack    ' Verlaufsstapel für Rückgängig- und Wiederholen-Schritte
Private mWorkControl As tWorkControl  ' Koordinaten- und Statusspeicher aktiver Zeichenwerkzeuge

'---------------------------------------------------------------------------------------
' Modulweite Konstanten für TextBox-Ränder und Systemmetriken
'---------------------------------------------------------------------------------------
Private Const EM_SETMARGINS = &HD3
Private Const EC_LEFTMARGIN = &H1
Private Const EC_RIGHTMARGIN = &H2
Private Const SM_CXCURSOR As Long = 13
Private Const OPT_WIN_WIDTH As Long = 650

'---------------------------------------------------------------------------------------
' Win32-API-Deklarationen
'---------------------------------------------------------------------------------------
Private Declare Function SendMessageL Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoA" (ByVal hMonitor As Long, lpmi As tMONITORINFO) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Function OleCreatePictureIndirect Lib "olepro32.dll" (lpPictDesc As tPictDescIcon, riid As tGUID, ByVal fOwn As Long, ipic As IPicture) As Long
Private Declare Function TransparentBlt Lib "msimg32.dll" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal nSrcWidth As Long, ByVal nSrcHeight As Long, ByVal crTransparent As Long) As Boolean
Private Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Sub HandleMouseWheel(ByVal zDelta As Integer)
Dim NewValue As Long
Dim scrollStep As Long
    If vScrl.Visible Then
        ' Scroll-Schrittweite festlegen (z. B. 3 Einheiten von SmallChange pro Raste)
        scrollStep = vScrl.SmallChange * 3
        If zDelta > 0 Then
            ' Nach oben scrollen (Wert verringern)
            NewValue = vScrl.Value - scrollStep
            If NewValue < vScrl.Min Then NewValue = vScrl.Min
        Else
            ' Nach unten scrollen (Wert vergrößern)
            NewValue = vScrl.Value + scrollStep
            If NewValue > vScrl.Max Then NewValue = vScrl.Max
        End If
        ' Neuen Wert zuweisen und Bild-Position anwenden
        If vScrl.Value <> NewValue Then
            vScrl.Value = NewValue
            ApplyScrollPosition
        End If
    ElseIf hScrl.Visible Then
        scrollStep = hScrl.SmallChange * 3
        If zDelta > 0 Then
            NewValue = hScrl.Value - scrollStep
            If NewValue < hScrl.Min Then NewValue = hScrl.Min
        Else
            NewValue = hScrl.Value + scrollStep
            If NewValue > hScrl.Max Then NewValue = hScrl.Max
        End If
        If hScrl.Value <> NewValue Then
            hScrl.Value = NewValue
            ApplyScrollPosition
        End If
    End If
End Sub

Public Sub PaintArrow(ByVal pic As PictureBox, ByVal tipX As Single, ByVal tipY As Single, _
                      ByVal sizePx As Long, ByVal arrowDir As Integer, ByVal ForeColor As Long)
    Dim gfx As Long
    If GdipCreateFromHDC(pic.hDC, gfx) <> 0 Then Exit Sub
    GdipSetSmoothingMode gfx, SmoothingModeAntiAlias
    DrawArrowOnGraphics gfx, tipX, tipY, sizePx, arrowDir, ForeColor
    GdipDeleteGraphics gfx
End Sub

Public Sub ReadSettings()
Dim i As Integer
    On Error Resume Next
    mGradingVisible = CBool(Val(GetSetting(App.Title, "Editor", "Grading", 1)))
    i = Abs(CInt(GetSetting(App.Title, "Editor", "Tool", 0)))
    If i > tbMenu Then i = 0
    TBar.Selected = i
    TBar.fontColor = CLng(GetSetting(App.Title, "Textbox", "Color", 0))
    TBar.fontBold = CBool(GetSetting(App.Title, "Textbox", "FontBold", False))
    TBar.fontItalic = GetSetting(App.Title, "Textbox", "FontItalic", 0)
    TBar.fontUnderline = GetSetting(App.Title, "Textbox", "FontUnderline", 0)
    TBar.FontStrikethru = GetSetting(App.Title, "Textbox", "FontStrikethru", 0)
    TBar.FontSize = CInt(GetSetting(App.Title, "Textbox", "FontSize", 9))
    TBar.fontName = GetSetting(App.Title, "Textbox", "FontName", "Verdana")
    TBar.Arrow = Abs(CInt(GetSetting(App.Title, "Editor", "Arrow", 0)))
    SBar.Line = Abs(CInt(GetSetting(App.Title, "Editor", "LineWidth", 0)))
    SBar.ForeColor = CLng(GetSetting(App.Title, "Editor", "ForeColor", 0))
    SBar.backColor = CLng(GetSetting(App.Title, "Editor", "BackColor", vbWhite))
    SBar.Fill = CLng(GetSetting(App.Title, "Editor", "Fill", 0))
    i = CLng(GetSetting(App.Title, "Editor", "Palette", 0))
    If i >= 8 Then i = 0
    SBar.Palette = i
    
    linDimension(0).BorderColor = SBar.ForeColor
    linDimension(1).BorderColor = SBar.ForeColor
    linDimension(2).BorderColor = SBar.ForeColor
    shpDimension.BorderColor = SBar.ForeColor
    
    Call SyncFontAndColor
End Sub


Public Sub ResetCursor(Optional ByVal NewValue As tbButtons = -1)
    If NewValue < 0 Then NewValue = TBar.Selected
    Select Case NewValue
        Case tbFreehand, tbLine, tbRectangle, tbCyrcle
            picImage.MousePointer = vbCustom
            picImage.MouseIcon = curPointer(50 + SBar.Line).Picture
        Case tbMarker
            picImage.MousePointer = vbCustom
            picImage.MouseIcon = curPointer(60 + SBar.Line).Picture
        Case tbText
            picImage.MousePointer = vbCustom
            picImage.MouseIcon = curPointer(70).Picture
        Case tbFill
            picImage.MousePointer = vbCustom
            picImage.MouseIcon = curPointer(71).Picture
        Case tbArrow
            picImage.MousePointer = vbCustom
            Select Case TBar.Arrow
                Case 4, 9, 14, 19
                    If mArrowCursor <> 0 Then
                        DestroyIcon mArrowCursor
                        mArrowCursor = 0
                    End If
                    picImage.MouseIcon = curPointer(TBar.Arrow).Picture
                Case Else
                    UpdateArrowCursor
                    picImage.MousePointer = vbCustom
                    If mArrowCursor <> 0 Then
                        Set picImage.MouseIcon = CursorToPicture(mArrowCursor)
                        mArrowCursor = 0 ' Eigentümerschaft liegt jetzt beim StdPicture (fOwn = 1)
                    Else
                        picImage.MouseIcon = curPointer(TBar.Arrow).Picture
                    End If
                End Select
        Case tbLegend
            picImage.MousePointer = vbCustom
            'picImage.MouseIcon = curPointer(3).Picture
            picImage.MouseIcon = curPointer(40 + SBar.Line).Picture
        Case tbCrop, tbObfus, tbDimension
            picImage.MousePointer = vbCustom
            'picImage.MouseIcon = curPointer(106).Picture
            picImage.MouseIcon = curPointer(106).Picture
        Case Else
            picImage.MousePointer = vbDefault
    End Select
End Sub

Public Sub SaveSettings()
    On Error Resume Next
    If mGradingVisible <> CBool(Val(GetSetting(App.Title, "Editor", "Grading", 1))) Then SaveSetting App.Title, "Editor", "Grading", mGradingVisible
    With TBar
        If .Selected <> Abs(CInt(GetSetting(App.Title, "Editor", "Tool", 0))) Then SaveSetting App.Title, "Editor", "Tool", .Selected
        If .fontColor <> CLng(GetSetting(App.Title, "Textbox", "Color", 0)) Then SaveSetting App.Title, "Textbox", "Color", .fontColor
        If .fontBold <> CBool(GetSetting(App.Title, "Textbox", "FontBold", False)) Then SaveSetting App.Title, "Textbox", "FontBold", Abs(.fontBold)
        If .fontItalic <> GetSetting(App.Title, "Textbox", "FontItalic", 0) Then SaveSetting App.Title, "Textbox", "FontItalic", Abs(.fontItalic)
        If .fontUnderline <> GetSetting(App.Title, "Textbox", "FontUnderline", 0) Then SaveSetting App.Title, "Textbox", "FontUnderline", Abs(.fontUnderline)
        If .FontStrikethru <> GetSetting(App.Title, "Textbox", "FontStrikethru", 0) Then SaveSetting App.Title, "Textbox", "FontStrikethru", Abs(.FontStrikethru)
        If .FontSize <> CInt(GetSetting(App.Title, "Textbox", "FontSize", 9)) Then SaveSetting App.Title, "Textbox", "FontSize", .FontSize
        If .fontName <> GetSetting(App.Title, "Textbox", "FontName", "Verdana") Then SaveSetting App.Title, "Textbox", "FontName", .fontName
        If .Arrow <> Abs(CInt(GetSetting(App.Title, "Editor", "Arrow", 0))) Then SaveSetting App.Title, "Editor", "Arrow", .Arrow
    End With
    With SBar
        If .Line <> Abs(CInt(GetSetting(App.Title, "Editor", "LineWidth", 0))) Then SaveSetting App.Title, "Editor", "LineWidth", .Line
        If .ForeColor <> CLng(GetSetting(App.Title, "Editor", "ForeColor", 0)) Then SaveSetting App.Title, "Editor", "ForeColor", .ForeColor
        If .backColor <> CLng(GetSetting(App.Title, "Editor", "BackColor", vbWhite)) Then SaveSetting App.Title, "Editor", "BackColor", .backColor
        If .Fill <> CLng(GetSetting(App.Title, "Editor", "Fill", 0)) Then SaveSetting App.Title, "Editor", "Fill", .Fill
        If .Palette <> CLng(GetSetting(App.Title, "Editor", "Palette", 0)) Then SaveSetting App.Title, "Editor", "Palette", .Palette
    End With

End Sub

    
    

'=====Neues Bild anlegen========================================
Public Sub ShowCapture(Left As Long, Top As Long, Width As Long, Height As Long, Img As StdPicture)
    Dim offsetX As Single, offsetY As Single
    Dim w As Long, h As Long
    Dim winW As Long, winH As Long
    Dim maxWinW As Long, maxWinH As Long
    Dim defaultMaxW As Long
    Dim hMon As Long
    Dim mi As tMONITORINFO

    Set mUndoStack = New clsUndoStack
    offsetX = Me.Width - ScaleWidth
    offsetY = Me.Height - ScaleHeight + TBar.Height
    
    w = scaleX(Img.Width, vbHimetric, vbTwips)
    h = scaleY(Img.Height, vbHimetric, vbTwips)
    picImage.Move 0, 0, w, h    'WW6.6
    picImage.Picture = Img

    ' Verfügbare Arbeitsfläche (WorkArea ohne Taskleiste) des Ziel-Monitors ermitteln
    hMon = MonitorFromPoint(Left \ LTwipsPerPixelX, Top \ LTwipsPerPixelY, MONITOR_DEFAULTTONEAREST)
    mi.cbSize = Len(mi)
    If hMon <> 0 And GetMonitorInfo(hMon, mi) <> 0 Then
        maxWinW = CLng((mi.rcWork.Right - mi.rcWork.Left) * 0.8) * LTwipsPerPixelX
        maxWinH = CLng((mi.rcWork.Bottom - mi.rcWork.Top) * 0.8) * LTwipsPerPixelY
    Else
        maxWinW = CLng((Screen.Width \ LTwipsPerPixelX) * 0.8) * LTwipsPerPixelX
        maxWinH = CLng((Screen.Height \ LTwipsPerPixelY) * 0.8) * LTwipsPerPixelY
    End If

    defaultMaxW = OPT_WIN_WIDTH * LTwipsPerPixelX
    winW = w + offsetX
    winH = h + offsetY + SBar.Height + 600

    ' Standardmäßig max. OPT_WIN_WIDTH px breit – nur wenn das Capture selbst breiter ist, bis zu 80 % des Bildschirms zulassen
    If winW > defaultMaxW Then
        If (w + offsetX) <= defaultMaxW Then
            winW = defaultMaxW
        ElseIf winW > maxWinW Then
            winW = maxWinW
        End If
    ElseIf winW < defaultMaxW Then
        winW = defaultMaxW
    End If

    ' Optional: Höhe ebenfalls auf max. 80 % des Bildschirms deckeln, falls Screenshot sehr hoch ist
    If winH > maxWinH Then winH = maxWinH

    Me.Move Left, Top, winW, winH
    Me.Show
    PaintGrading
    mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
    TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
End Sub


Public Sub TextStyle(Optional reset As Boolean)
Dim TmpFName As String

  Dim LFnt As LOGFONT
  Dim CF_T As CHOOSEFONT_TYPE
  On Error GoTo mnuFonts_Click_Error
      If Not reset Then
          With CF_T
            .nSizeMax = 72
            .nSizeMin = 4
            .iPointSize = 100
            .Flags = CF_SCREENFONTS Or CF_FORCEFONTEXIST Or CF_EFFECTS Or CF_INITTOLOGFONTSTRUCT Or CF_LIMITSIZE Or CF_NOSCRIPTSEL
            .hwndOwner = Me.hwnd
            .lStructSize = Len(CF_T)
            .lpLogFont = VarPtr(LFnt)
            .hInstance = App.hInstance
            .hDC = 0
            .nFontType = SCREEN_FONTTYPE
            .rgbColors = Convert_OLEtoRBG(TBar.fontColor)
          End With
      
          TmpFName = TBar.fontName
          TmpFName = StrConv(TmpFName, vbFromUnicode)
          LFnt.lfFaceName = TmpFName & vbNullChar
          With LFnt
              .lfHeight = TBar.FontSize * -20 / LTwipsPerPixelY 'Alternativ: 'MM_TEXT mapping mode: lfHeight = -MulDiv(PointSize, GetDeviceCaps(hDC, LOGPIXELSY), 72);
              .lfWeight = IIf(TBar.fontBold, FW_BOLD, FW_NORMAL)
              .lfItalic = Abs(TBar.fontItalic)
              .lfUnderline = Abs(TBar.fontUnderline)
              .lfStrikeOut = Abs(TBar.FontStrikethru)
              .lfOutPrecision = OUT_TT_PRECIS
              .lfQuality = ANTIALIASED_QUALITY
              .lfCharSet = DEFAULT_CHARSET
              .lfPitchAndFamily = VARIABLE_PITCH
          End With
       
        ' Dialog aufrufen
        If ChooseFont(CF_T) = 0 Then GoTo FinalizeProc
        TmpFName = StrConv(LFnt.lfFaceName, vbUnicode)
    End If
    With TBar
      If reset Then
          .fontColor = vbBlack
          .FontSize = 9
          .fontName = "Verdana"
          .fontBold = False
          .fontItalic = False
          .fontUnderline = False
          .FontStrikethru = False
      Else
          .fontColor = CF_T.rgbColors
          .FontSize = CF_T.iPointSize \ 10
          .fontName = Left$(TmpFName, InStr(1, TmpFName, vbNullChar) - 1)
          .fontBold = CBool(LFnt.lfWeight >= FW_BOLD)
          .fontItalic = CBool(LFnt.lfItalic)
          .fontUnderline = CBool(LFnt.lfUnderline)
          .FontStrikethru = CBool(LFnt.lfStrikeOut)
           SaveSetting App.Title, "Textbox", "FontName", .fontName
           SaveSetting App.Title, "Textbox", "FontBold", Abs(.fontBold)
           SaveSetting App.Title, "Textbox", "FontItalic", Abs(.fontItalic)
           SaveSetting App.Title, "Textbox", "FontUnderline", Abs(.fontUnderline)
           SaveSetting App.Title, "Textbox", "FontStrikethru", Abs(.FontStrikethru)
           SaveSetting App.Title, "Textbox", "FontSize", .FontSize
           SaveSetting App.Title, "Textbox", "Color", .fontColor
      End If
      
    End With

  SyncFontAndColor
  SendMessageL TxtEditBox.hwnd, EM_SETMARGINS, EC_LEFTMARGIN, 3
  txtEditBox_Change

  
FinalizeProc:
  On Error Resume Next
  Me.SetFocus
  Exit Sub

mnuFonts_Click_Error:
Screen.MousePointer = vbDefault
MsgBox "Fehler: " & Err.Number & vbCrLf & _
 "Beschreibung: " & Err.Description & vbCrLf & _
 "Quelle: Menu.mnuFonts_Click." & Erl & vbCrLf & Err.Source, _
 vbCritical
 Resume FinalizeProc
End Sub

Public Sub UpdateArrowLegendPreview()
    Dim ptCursor As POINTAPI
    Dim totalLen As Long
    Dim cx As Long, cy As Long
    
    If Not IsArrowLegendActive Then
        If Not mArrowLegend Is Nothing Then mArrowLegend.HideOverlay
        Exit Sub
    End If
    
    GetCursorPos ptCursor
    
    ' Nur anzeigen, solange sich die Maus tatsächlich über picImage befindet
    If WindowFromPoint(ptCursor.X, ptCursor.Y) <> picImage.hwnd Then
        If Not mArrowLegend Is Nothing Then mArrowLegend.HideOverlay
        Exit Sub
    End If
    
    cx = ptCursor.X
    cy = ptCursor.Y
    
    ' Bei Pfeil + Legende den Kreis hinter den Schaft versetzen; bei Legende allein bleibt (cx, cy) zentriert
    If TBar.Selected = tbArrow Then
        totalLen = CLng(GetArrowLegendOffset())
        Select Case TBar.Arrow
            Case 0, 1, 2:    cx = ptCursor.X + totalLen   ' Pfeil nach links  -> Legende rechts
            Case 5, 6, 7:    cy = ptCursor.Y + totalLen   ' Pfeil nach oben   -> Legende unten
            Case 10, 11, 12: cy = ptCursor.Y - totalLen   ' Pfeil nach unten  -> Legende oben
            Case 15, 16, 17: cx = ptCursor.X - totalLen   ' Pfeil nach rechts -> Legende links
        End Select
    End If
    If mArrowLegend Is Nothing Then Set mArrowLegend = New frmArrowLegend
    mArrowLegend.UpdateOverlay cx, cy, SBar.Line, SBar.Fill, _
                                 SBar.ForeColor, SBar.backColor, SBar.legendText, _
                                 TBar.fontColor, TBar.fontName, TBar.fontBold, _
                                 TBar.fontItalic, TBar.fontUnderline, TBar.FontStrikethru
End Sub


' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Sub AdjustingWorkControlEdges()
    With mWorkControl
        If .x2 > picImage.ScaleWidth - 1 Then .x2 = picImage.ScaleWidth - 1     'über rechten Rand verhindern
        If .y2 > picImage.ScaleHeight - 1 Then .y2 = picImage.ScaleHeight - 1   'über unteren Rand verhindern
        If .x2 < 0 Then .x2 = 0                                                 'über linken Rand verhindern
        If .y2 < 0 Then .y2 = 0                                                 'über oberen Rand verhindern
    End With
End Sub

Private Sub ApplyScrollPosition()
    Dim oldLeft As Single, oldTop As Single
    Dim deltaX As Single, deltaY As Single
    
    oldLeft = picImage.Left
    oldTop = picImage.Top
    
    picImage.Left = -hScrl.Value
    picImage.Top = -vScrl.Value
    
    ' Falls picPaste sichtbar ist, um exakt dieselbe Differenz mitverschieben
    If picPaste.Visible Then
        deltaX = picImage.Left - oldLeft
        deltaY = picImage.Top - oldTop
        picPaste.Left = picPaste.Left + deltaX
        picPaste.Top = picPaste.Top + deltaY
    End If
End Sub


Private Function CreateArrowCursor(ByVal sizePx As Long, ByVal hotX As Long, ByVal hotY As Long, ByVal arrowDir As Integer, ByVal ForeColor As Long) As Long
Dim ii As ICONINFO
Dim hbmColor As Long
Dim hbmMask As Long

    hbmColor = modGdiPlus.CreateArrowHBitmap(sizePx, sizePx, arrowDir, ForeColor)
    If hbmColor = 0 Then Exit Function
    hbmMask = CreateBitmap(sizePx, sizePx, 1, 1, ByVal 0&)
    ii.fIcon = 0&           ' 0 = Mauszeiger (Cursor)
    ii.xHotspot = hotX
    ii.yHotspot = hotY
    ii.hbmMask = hbmMask
    ii.hbmColor = hbmColor
    CreateArrowCursor = CreateIconIndirect(ii)
    DeleteObject hbmColor
    DeleteObject hbmMask
End Function

Private Sub CreateTestImage(Optional imgIndex As Integer, Optional ShowImgPaste As Boolean)
Dim i As Integer
    Me.Width = 12000: Me.Height = 6000
    With picImage
        Set .Picture = Nothing
        .Width = (imgIndex + 1) * 300 * LTwipsPerPixelX
        .Height = (imgIndex + 1) * 200 * LTwipsPerPixelX
        .DrawMode = vbCopyPen
        .DrawStyle = vbSolid
        .DrawWidth = 1
        If imgIndex = 0 Then
            picImage.Line (0, 0)-(299, 199), vbWhite, BF
            picImage.Line (0, 0)-(299, 199), vbRed, B
            picImage.Line (1, 1)-(298, 198), vbGreen, B
            For i = 9 To 80 Step 10
                picImage.Line (i, i)-(299 - i - 1, 199 - i - 1), vbRed, B
                picImage.Line (i + 1, i + 1)-(299 - i - 2, 199 - i - 2), vbGreen, B
            Next
        ElseIf imgIndex = 1 Then
            picImage.Line (0, 0)-(599, 399), vbWhite, BF
            For i = 9 To 599 Step 10
                If i Mod 99 < 9 Then
                    If i < 400 Then picImage.Line (0, i)-(600, i), &HAAAAFF
                    picImage.Line (i, 0)-(i, 400), &HAAAAFF
                Else
                    If i < 400 Then picImage.Line (0, i)-(600, i), &HFFAAAA
                    picImage.Line (i, 0)-(i, 400), &HFFAAAA
                End If
            Next
        End If
        mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(.image)
    End With
    TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
    Call PaintGrading
    If ShowImgPaste Then
        picPaste.Move 400 * LTwipsPerPixelX, TBar.Height, picImage.Width, picImage.Height
        picPaste.Visible = True
        picPaste.ZOrder
    Else
        picPaste.Visible = False
    End If
    
End Sub

Private Sub CropOrTearImage()
Dim l&, t&, h&, w&
    With mWorkControl
        If .DrawMode = 0 Then Exit Sub
        picImage.Line (.x1, .y1)-(.x2, .y2), , B
        AdjustingWorkControlEdges
        If .x2 < .x1 Then l = .x2 Else l = .x1
        If .y2 < .y1 Then t = .y2 Else t = .y1
        w = Abs(.x2 - .x1) + 1
        h = Abs(.y2 - .y1) + 1
        .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
    End With
    If l < 0 Then l = 0
    If t < 0 Then t = 0
    If w < 2 Then w = 2
    If h < 2 Then h = 2

    If TBar.Selected = tbCrop Then
        With picPaste
            .Width = w * LTwipsPerPixelX
            .Height = h * LTwipsPerPixelY
            .PaintPicture picImage.image, 0, 0, w * LTwipsPerPixelX, h * LTwipsPerPixelY, l * LTwipsPerPixelX, t * LTwipsPerPixelY, w * LTwipsPerPixelX, h * LTwipsPerPixelY
            picImage.Width = .Width
            picImage.Height = .Height
            Set picImage.Picture = .image
            Set .Picture = Nothing
            .Width = 120: .Height = 120
        End With
    ElseIf TBar.Selected = tbTear Then
        If w > h Then
            TearHorizontal t, t + h
        Else
            TearVertical l, l + w
        End If
    End If
    With picImage
        .MousePointer = vbDefault
        .DrawStyle = mDrawStyle.DrawStyle
        .DrawMode = mDrawStyle.DrawMode
        .DrawWidth = mDrawStyle.DrawWidth
        .FillStyle = mDrawStyle.FillStyle
        .ForeColor = SBar.ForeColor
         mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(.image)
         TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
    End With
    PaintGrading
    TBar.Selected = tbPointer
    
End Sub

Private Function CursorToPicture(ByVal hCursor As Long) As StdPicture
    Dim pd As tPictDescIcon
    Dim iidIPicture As tGUID
    Dim pic As IPicture
    
    If hCursor = 0 Then Exit Function
    
    ' IID_IPicture {7BF80980-BF32-101A-8BBB-00AA00300CAB}
    With iidIPicture
        .Data1 = &H7BF80980
        .Data2 = &HBF32
        .Data3 = &H101A
        .Data4(0) = &H8B: .Data4(1) = &HBB
        .Data4(2) = &H0:  .Data4(3) = &HAA
        .Data4(4) = &H0:  .Data4(5) = &H30
        .Data4(6) = &HC:  .Data4(7) = &HAB
    End With
    
    With pd
        .cbSizeOfStruct = Len(pd)
        .picType = 3 ' vbPicTypeIcon (gilt für Icons und Cursor gleichermaßen)
        .hIcon = hCursor
    End With
    
    ' fOwn = 1 -> StdPicture übernimmt das Handle und gibt es per DestroyIcon frei,
    ' wenn picImage.MouseIcon neu gesetzt oder das Formular entladen wird!
    If OleCreatePictureIndirect(pd, iidIPicture, 1&, pic) = 0 Then
        Set CursorToPicture = pic
    End If
End Function

Private Sub CutLine(r As Double)
Dim f As Double
    With mWorkControl
        f = Math.Sqr(Abs(.x2 - .x1) ^ 2 + Abs(.y2 - .y1) ^ 2)
        If f = 0 Then Exit Sub
        f = (f - (r / 2)) / f
        Select Case True
            Case .x2 >= .x1 And .y2 >= .y1  'SO
                .x2 = ((.x2 - .x1) * f) + .x1
                .y2 = ((.y2 - .y1) * f) + .y1
            Case .x2 < .x1 And .y2 >= .y1   'SW
                .x2 = .x1 - ((.x1 - .x2) * f)
                .y2 = ((.y2 - .y1) * f) + .y1
            Case .x2 >= .x1 And .y2 < .y1   'NO
                .x2 = ((.x2 - .x1) * f) + .x1
                .y2 = .y1 - ((.y1 - .y2) * f)
            Case .x2 < .x1 And .y2 < .y1    'NW
                .x2 = .x1 - ((.x1 - .x2) * f)
                .y2 = .y1 - ((.y1 - .y2) * f)
        End Select
    End With
End Sub

Private Sub DrawArrow(X As Single, Y As Single)
    Dim tCursorPos As POINTAPI
    Dim i As Integer
    Dim iPts() As POINTAPI
    Dim sizePx As Long
    Dim scaleF As Single
    Dim totalLen As Single
    
    With picImage
        mDrawStyle.DrawStyle = .DrawStyle
        mDrawStyle.DrawMode = .DrawMode
        mDrawStyle.DrawWidth = .DrawWidth
        mDrawStyle.FillStyle = .FillStyle
        
        .DrawMode = vbCopyPen
        .DrawStyle = vbSolid
        .DrawWidth = 1
        .FillStyle = vbFSSolid
        
        Select Case TBar.Arrow
            Case 0, 1, 2, 5, 6, 7, 10, 11, 12, 15, 16, 17
                sizePx = GetSystemMetrics(SM_CXCURSOR)
                PaintArrow picImage, X, Y, sizePx, TBar.Arrow, SBar.ForeColor
                
                ' Falls Legende aktiv: Kreismittelpunkt hinter dem Pfeilschaft platzieren
                If TBar.SelectedEx = tbLegend Then
                    totalLen = GetArrowLegendOffset()
                    Select Case TBar.Arrow
                        Case 0, 1, 2:    DrawLegend X + totalLen, Y
                        Case 5, 6, 7:    DrawLegend X, Y + totalLen
                        Case 10, 11, 12: DrawLegend X, Y - totalLen
                        Case 15, 16, 17: DrawLegend X - totalLen, Y
                    End Select
                End If
                
            Case 4, 9, 14, 19 ' Mauszeiger (Sonderfall unverändert)
                ReDim iPts(10) As POINTAPI
                iPts(0).X = X + 3:  iPts(0).Y = Y + 1
                iPts(1).X = X + 3:  iPts(1).Y = Y + 16
                iPts(2).X = X + 6:  iPts(2).Y = Y + 13
                iPts(3).X = X + 6:  iPts(3).Y = Y + 13
                iPts(4).X = X + 7:  iPts(4).Y = Y + 13
                iPts(5).X = X + 11: iPts(5).Y = Y + 20
                iPts(6).X = X + 13: iPts(6).Y = Y + 19
                iPts(7).X = X + 10: iPts(7).Y = Y + 13
                iPts(8).X = X + 10: iPts(8).Y = Y + 11
                iPts(9).X = X + 14: iPts(9).Y = Y + 11
                iPts(10).X = X + 4: iPts(10).Y = Y + 1
                modGdiPlus.PaintPolygon picImage, iPts, vbBSSolid, vbBlack, 1, True, vbBlack, 20   ' Mausschatten
                For i = 0 To UBound(iPts)
                    iPts(i).X = iPts(i).X - 3
                    iPts(i).Y = iPts(i).Y - 1
                Next i
                modGdiPlus.PaintPolygon picImage, iPts, vbBSSolid, vbBlack, 1, True, vbWhite, 100  ' Mauszeiger
                If TBar.Arrow >= 9 Then
                    picImage.Line (X - 3, Y - 1)-(X + 3, Y - 1), SBar.ForeColor
                    picImage.PSet (X - 1, Y - 2), SBar.ForeColor:   picImage.PSet (X - 2, Y - 3), SBar.ForeColor
                    picImage.PSet (X - 1, Y + 0), SBar.ForeColor:   picImage.PSet (X - 2, Y + 1), SBar.ForeColor
                    picImage.PSet (X + 1, Y - 2), SBar.ForeColor:   picImage.PSet (X + 2, Y - 3), SBar.ForeColor
                    picImage.PSet (X, Y - 3), SBar.ForeColor:       picImage.PSet (X, Y - 4), SBar.ForeColor
                    picImage.Line (X - 5, Y + 1)-(X - 5, Y + 4), vbBlack   ' V
                    picImage.Line (X - 9, Y + 4)-(X - 9, Y + 13), vbBlack  ' V
                    picImage.Line (X - 2, Y + 4)-(X - 2, Y + 13), vbBlack  ' V
                    picImage.Line (X - 8, Y + 4)-(X - 2, Y + 4), vbBlack   ' H
                    picImage.Line (X - 8, Y + 7)-(X - 2, Y + 7), vbBlack   ' H
                    picImage.Line (X - 8, Y + 13)-(X - 2, Y + 13), vbBlack ' H
                    If TBar.Arrow = 9 Then
                        picImage.Line (X - 9, Y + 4)-(X - 6, Y + 7), SBar.ForeColor, BF
                    ElseIf TBar.Arrow = 14 Then
                        picImage.Line (X - 7, Y + 4)-(X - 4, Y + 7), SBar.ForeColor, BF
                    ElseIf TBar.Arrow = 19 Then
                        picImage.Line (X - 4, Y + 4)-(X - 2, Y + 7), SBar.ForeColor, BF
                    End If
                End If
        End Select
        
        .DrawMode = mDrawStyle.DrawMode
        .DrawStyle = mDrawStyle.DrawStyle
        .FillStyle = mDrawStyle.FillStyle
        .DrawWidth = mDrawStyle.DrawWidth
        If TBar.SelectedEx <> tbLegend Then
            mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(.image)
            TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
        End If
    End With
    
    If MagGlass.Visible Then
        DoEvents
        GetCursorPos tCursorPos
        MagGlass.PrintMagGlass tCursorPos
    End If
End Sub

Private Sub DrawCyrcle(X As Single, Y As Single, Optional Step As eAction)
Dim tCursorPos As POINTAPI
Dim r As Long
    If Step = ActionStart Then
        If modMain.IsLightColor(SBar.ForeColor) Then picImage.ForeColor = &HEEEEEE
        picImage.DrawMode = vbNotXorPen
        picImage.DrawStyle = vbDash
        picImage.DrawWidth = 1
        With mWorkControl
            .x2 = .x0: .y2 = .y0
            .x1 = X: .y1 = Y
            .x0 = .x1: .y0 = .y1
            .DrawMode = tbCyrcle
        End With
    Else                'Aktion-Ende
        With mWorkControl
            .x2 = .x0: .y2 = .y0
            r = Abs(.x2 - .x1)
            If Abs(.x2 - .x1) > (SBar.Line + 1) Then picImage.Circle (.x1, .y1), r

            modGdiPlus.PaintShape picImage, seShapeCircle, .x1, .y1, r * 2, r * 2, vbBSSolid, SBar.ForeColor, 1 + (SBar.Line * 2), SBar.Fill > 0, SBar.backColor, IIf(SBar.Fill = 1, 50, 100)
            
            mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
            TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
            .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
        End With
        If MagGlass.Visible Then
            DoEvents
            GetCursorPos tCursorPos
            MagGlass.PrintMagGlass tCursorPos
        End If
    End If
End Sub

Private Sub DrawDimension(X As Single, Y As Single, Optional Step As eAction)
Dim tCursorPos As POINTAPI
Dim isVDim As Boolean
Dim txtDimension As String
Dim distUd As Single
Dim distPx As Integer
Dim distStr As String
Dim decChr As String
Dim i As Integer

With mWorkControl
    If Not IsPro Then Exit Sub
    If mWorkControl.DrawMode = 0 And Step = ActionStart Then
        linDimension(0).x1 = X: linDimension(0).y1 = Y: linDimension(0).x2 = X: linDimension(0).y2 = Y
        linDimension(1).x1 = X: linDimension(1).y1 = Y: linDimension(1).x2 = X: linDimension(1).y2 = Y
        linDimension(0).Visible = True: linDimension(1).Visible = True: linDimension(2).Visible = False: shpDimension.Visible = False
        .x0 = X: .y0 = Y
        .DrawMode = tbDimension     'Step1 Bemaßung
    ElseIf mWorkControl.DrawMode > 0 And Step = ActionStart Then
        mWorkControl.DrawMode = -1 * tbDimension
        linDimension(2).Visible = True
        shpDimension.Visible = True
        picImage.Font = TBar.Font
        .x2 = picImage.TextHeight("µÎ") + 1
        linDimension(2).x1 = X: linDimension(2).y1 = Y: linDimension(2).x2 = X: linDimension(2).y2 = Y
        If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then   'vertikale Bemaßung
            txtDimension = Round((Abs(Y - .y0) + 1) * Abs(SBar.RulerScaleMulti), SBar.RulerScaleDec)
            shpDimension.Move X - .x2 - 2, Y - .x2 - 1, .x2 - 1, picImage.TextWidth(txtDimension)
            .y2 = 1 'zeigt an, dass der Bemaßungstext vertikal berechnet wurde
        Else
            txtDimension = Round((Abs(X - .x0) + 1) * Abs(SBar.RulerScaleMulti), SBar.RulerScaleDec)
            shpDimension.Move X, Y - .x2 - 2, picImage.TextWidth(txtDimension), .x2 - 1
            .y2 = 0 'zeigt an, dass der Bemaßungstext horizontal berechnet wurde
        End If
        .x1 = X: .y1 = Y            'Step2 Bemaßung
    Else
        With picImage
            .DrawWidth = 1
            .DrawMode = vbCopyPen
            .DrawStyle = vbSolid
            .ForeColor = SBar.ForeColor
        End With
        isVDim = CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED)
        If isVDim Then
            distPx = (Abs(.y1 - .y0) + 1)  'vertikale Bemaßung
        Else
            distPx = (Abs(.x1 - .x0) + 1)   'horizontale Bemaßung
        End If
        TBar.SetButtonShift False
        txtDimension = InputBox("Beschriftungstext:", "Bemaßung...", Round(distPx * Abs(SBar.RulerScaleMulti), SBar.RulerScaleDec))
        If StrPtr(txtDimension) = 0 Then
            .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
            linDimension(0).Visible = False: linDimension(1).Visible = False: linDimension(2).Visible = False: shpDimension.Visible = False
            Exit Sub
        End If
        txtDimension = Trim$(txtDimension)
        'Urechnungsfaktor und Kommastellen berechnen
        If Len(txtDimension) > 0 And SBar.RulerScaleMode = PL_USER And SBar.RulerScaleMulti = -1 Then
            distStr = txtDimension
            Do While IsNumeric(distStr) = False And Len(distStr) > 0
                distStr = Right$(distStr, (Len(distStr) - 1))
            Loop
            If Len(distStr) > 0 Then distUd = CSng(distStr)
            If distUd <> 0 And distPx <> 0 Then
                distUd = Round(distUd / distPx, 2)
                SBar.RulerScaleMulti = distUd
                decChr = mid$(CStr(1.5), 2, 1)
                distStr = CStr(distUd)
                i = InStr(distStr, decChr)
                If i > 0 Then SBar.RulerScaleDec = Len(mid$(distStr, i + 1)) Else SBar.RulerScaleDec = 0
            End If
            'Debug.Print SBar.RulerScaleMulti & vbTab & SBar.RulerScaleDec
        End If
        'Bemaßung zeichnen
        picImage.Line (linDimension(0).x1, linDimension(0).y1)-(linDimension(0).x2, linDimension(0).y2)
        picImage.Line (linDimension(1).x1, linDimension(1).y1)-(linDimension(1).x2, linDimension(1).y2)
        picImage.Line (linDimension(2).x1, linDimension(2).y1)-(linDimension(2).x2, linDimension(2).y2)
        Select Case True    'Bemaßungspfeile
            Case isVDim And Y < .y1 And .y1 < .y0   'UOO
                picImage.Line (X - 1, .y1 - 2)-(X + 2, .y1 - 2): picImage.Line (X - 2, .y1 - 3)-(X + 3, .y1 - 3): picImage.Line (X - 3, .y1 - 4)-(X + 4, .y1 - 4)
                picImage.Line (X - 1, .y0 + 2)-(X + 2, .y0 + 2): picImage.Line (X - 2, .y0 + 3)-(X + 3, .y0 + 3): picImage.Line (X - 3, .y0 + 4)-(X + 4, .y0 + 4)
                picImage.Line (X, .y0)-(X, .y0 + 10)
            Case isVDim And Y > .y0 And .y1 < .y0   'UOU
                picImage.Line (X - 1, .y1 - 2)-(X + 2, .y1 - 2): picImage.Line (X - 2, .y1 - 3)-(X + 3, .y1 - 3): picImage.Line (X - 3, .y1 - 4)-(X + 4, .y1 - 4)
                picImage.Line (X - 1, .y0 + 2)-(X + 2, .y0 + 2): picImage.Line (X - 2, .y0 + 3)-(X + 3, .y0 + 3): picImage.Line (X - 3, .y0 + 4)-(X + 4, .y0 + 4)
                picImage.Line (X, .y1)-(X, .y1 - 10)
            Case isVDim And Y < .y0 And .y0 < .y1   'OUO
                picImage.Line (X - 2, .y0 - 2)-(X + 2, .y0 - 2): picImage.Line (X - 3, .y0 - 3)-(X + 3, .y0 - 3): picImage.Line (X - 4, .y0 - 4)-(X + 4, .y0 - 4)
                picImage.Line (X - 2, .y1 + 2)-(X + 2, .y1 + 2): picImage.Line (X - 3, .y1 + 3)-(X + 3, .y1 + 3): picImage.Line (X - 4, .y1 + 4)-(X + 4, .y1 + 4)
                picImage.Line (X, .y1)-(X, .y1 + 10)
            Case isVDim And Y > .y1 And .y0 < .y1   'OUU
                picImage.Line (X - 2, .y0 - 2)-(X + 2, .y0 - 2): picImage.Line (X - 3, .y0 - 3)-(X + 3, .y0 - 3): picImage.Line (X - 4, .y0 - 4)-(X + 4, .y0 - 4)
                picImage.Line (X - 2, .y1 + 2)-(X + 2, .y1 + 2): picImage.Line (X - 3, .y1 + 3)-(X + 3, .y1 + 3): picImage.Line (X - 4, .y1 + 4)-(X + 4, .y1 + 4)
                picImage.Line (X, .y0)-(X, .y0 - 10)
            Case isVDim And .y1 < .y0   'UOM
                picImage.Line (X - 2, .y0 - 2)-(X + 2, .y0 - 2): picImage.Line (X - 3, .y0 - 3)-(X + 3, .y0 - 3): picImage.Line (X - 4, .y0 - 4)-(X + 4, .y0 - 4)
                picImage.Line (X - 2, .y1 + 2)-(X + 2, .y1 + 2): picImage.Line (X - 3, .y1 + 3)-(X + 3, .y1 + 3): picImage.Line (X - 4, .y1 + 4)-(X + 4, .y1 + 4)
            Case isVDim                 'OUM
                picImage.Line (X - 1, .y1 - 2)-(X + 2, .y1 - 2): picImage.Line (X - 2, .y1 - 3)-(X + 3, .y1 - 3): picImage.Line (X - 3, .y1 - 4)-(X + 4, .y1 - 4)
                picImage.Line (X - 1, .y0 + 2)-(X + 2, .y0 + 2): picImage.Line (X - 2, .y0 + 3)-(X + 3, .y0 + 3): picImage.Line (X - 3, .y0 + 4)-(X + 4, .y0 + 4)
            Case X < .x1 And .x1 < .x0
                picImage.Line (.x1 - 2, Y - 1)-(.x1 - 2, Y + 2): picImage.Line (.x1 - 3, Y - 2)-(.x1 - 3, Y + 3): picImage.Line (.x1 - 4, Y - 3)-(.x1 - 4, Y + 4)
                picImage.Line (.x0 + 2, Y - 1)-(.x0 + 2, Y + 2): picImage.Line (.x0 + 3, Y - 2)-(.x0 + 3, Y + 3): picImage.Line (.x0 + 4, Y - 3)-(.x0 + 4, Y + 4)
                picImage.Line (.x0, Y)-(.x0 + 10, Y)
            Case X > .x0 And .x1 < .x0
                picImage.Line (.x1 - 2, Y - 1)-(.x1 - 2, Y + 2): picImage.Line (.x1 - 3, Y - 2)-(.x1 - 3, Y + 3): picImage.Line (.x1 - 4, Y - 3)-(.x1 - 4, Y + 4)
                picImage.Line (.x0 + 2, Y - 1)-(.x0 + 2, Y + 2): picImage.Line (.x0 + 3, Y - 2)-(.x0 + 3, Y + 3): picImage.Line (.x0 + 4, Y - 3)-(.x0 + 4, Y + 4)
                picImage.Line (.x1, Y)-(.x1 - 10, Y)
            Case X < .x0 And .x0 < .x1
                picImage.Line (.x0 - 2, Y - 1)-(.x0 - 2, Y + 2): picImage.Line (.x0 - 3, Y - 2)-(.x0 - 3, Y + 3): picImage.Line (.x0 - 4, Y - 3)-(.x0 - 4, Y + 4)
                picImage.Line (.x1 + 2, Y - 1)-(.x1 + 2, Y + 2): picImage.Line (.x1 + 3, Y - 2)-(.x1 + 3, Y + 3): picImage.Line (.x1 + 4, Y - 3)-(.x1 + 4, Y + 4)
                picImage.Line (.x1, Y)-(.x1 + 10, Y)
            Case X > .x1 And .x0 < .x1
                picImage.Line (.x0 - 2, Y - 1)-(.x0 - 2, Y + 2): picImage.Line (.x0 - 3, Y - 2)-(.x0 - 3, Y + 3): picImage.Line (.x0 - 4, Y - 3)-(.x0 - 4, Y + 4)
                picImage.Line (.x1 + 2, Y - 1)-(.x1 + 2, Y + 2): picImage.Line (.x1 + 3, Y - 2)-(.x1 + 3, Y + 3): picImage.Line (.x1 + 4, Y - 3)-(.x1 + 4, Y + 4)
                picImage.Line (.x0, Y)-(.x0 - 10, Y)
            Case .x1 < .x0  'Innen
                picImage.Line (.x0 - 2, Y - 1)-(.x0 - 2, Y + 2): picImage.Line (.x0 - 3, Y - 2)-(.x0 - 3, Y + 3): picImage.Line (.x0 - 4, Y - 3)-(.x0 - 4, Y + 4)
                picImage.Line (.x1 + 2, Y - 1)-(.x1 + 2, Y + 2): picImage.Line (.x1 + 3, Y - 2)-(.x1 + 3, Y + 3): picImage.Line (.x1 + 4, Y - 3)-(.x1 + 4, Y + 4)
            Case Else       'Innen
                picImage.Line (.x0 + 2, Y - 1)-(.x0 + 2, Y + 2): picImage.Line (.x0 + 3, Y - 2)-(.x0 + 3, Y + 3): picImage.Line (.x0 + 4, Y - 3)-(.x0 + 4, Y + 4)
                picImage.Line (.x1 - 2, Y - 1)-(.x1 - 2, Y + 2): picImage.Line (.x1 - 3, Y - 2)-(.x1 - 3, Y + 3): picImage.Line (.x1 - 4, Y - 3)-(.x1 - 4, Y + 4)
        End Select
        .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
        linDimension(0).Visible = False: linDimension(1).Visible = False: linDimension(2).Visible = False: shpDimension.Visible = False
        If isVDim Then
            Dim hFont As Long, fontMem As Long, res As Long
            hFont = CreateFont(picImage.FontSize * 1.55, 0, 900, 0, IIf(picImage.fontBold, 700, 0), _
                    picImage.fontItalic, picImage.fontUnderline, picImage.FontStrikethru, 1, 4, &H10, 2, 4, picImage.fontName)
            fontMem = SelectObject(picImage.hDC, hFont)
            res = TextOut(picImage.hDC, shpDimension.Left, shpDimension.Top + (1.5 * shpDimension.Width), txtDimension, Len(txtDimension))
            res = SelectObject(picImage.hDC, fontMem)
            res = DeleteObject(hFont)
        Else
            TextOut picImage.hDC, shpDimension.Left, shpDimension.Top, txtDimension, Len(txtDimension)
        End If
        mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
        TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
        
        If MagGlass.Visible Then
            DoEvents
            GetCursorPos tCursorPos
            MagGlass.PrintMagGlass tCursorPos
        End If
    End If
End With

End Sub

Private Sub DrawFill(X As Single, Y As Single)
Dim hBrush As Long
Dim tCursorPos As POINTAPI
    hBrush = CreateSolidBrush(SBar.ForeColor)
    With picImage
      SelectObject .hDC, hBrush
      ExtFloodFill .hDC, X, Y, .Point(X, Y), FLOODFILLSURFACE
      mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(.image)
      TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
    End With
    DeleteObject hBrush
    
    If MagGlass.Visible Then
        DoEvents
        GetCursorPos tCursorPos
        MagGlass.PrintMagGlass tCursorPos
    End If
End Sub

Private Sub DrawFreehand(X As Single, Y As Single, Optional Step As eAction)
Dim tCursorPos As POINTAPI
    If Step = ActionStart Then
        picImage.DrawMode = vbCopyPen
        picImage.DrawStyle = vbSolid
        picImage.DrawWidth = (SBar.Line * 2) + 2
        picImage.PSet (X, Y), SBar.ForeColor
        mWorkControl.DrawMode = tbFreehand
    Else
        mWorkControl.DrawMode = 0
        mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
        TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False

        If MagGlass.Visible Then
            DoEvents
            GetCursorPos tCursorPos
            MagGlass.PrintMagGlass tCursorPos
        End If
    End If
End Sub

Private Sub DrawLegend(X As Single, Y As Single)
    Dim tCursorPos As POINTAPI
    Dim sLegend As String
    
    sLegend = SBar.legendText
    With picImage
        modGdiPlus.PaintLegend picImage, X, Y, SBar.Line, SBar.Fill, _
                            SBar.ForeColor, SBar.backColor, sLegend, _
                            TBar.fontColor, TBar.fontName, TBar.fontBold, _
                            TBar.fontItalic, TBar.fontUnderline, TBar.FontStrikethru
        
        .FillStyle = vbFSTransparent
        .FillColor = &H0&
        .ForeColor = SBar.ForeColor
        mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(.image), sLegend
        TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
    End With
    
    SBar.LegendIncrease
    UpdateArrowLegendPreview ' Vorschau sofort auf das nächste Zeichen (z. B. 1 -> 2) aktualisieren!
    
    If MagGlass.Visible Then
        DoEvents
        GetCursorPos tCursorPos
        MagGlass.PrintMagGlass tCursorPos
    End If
End Sub

Private Sub DrawLine(X As Single, Y As Single, Optional Step As eAction)
Dim tCursorPos As POINTAPI
With mWorkControl
    If Step = ActionStart Then
        If modMain.IsLightColor(SBar.ForeColor) Then picImage.ForeColor = &HEEEEEE
        picImage.DrawMode = vbNotXorPen
        picImage.DrawStyle = vbDash
        picImage.DrawWidth = 1
        If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then
            If X <= 10 Then X = 0
            If Y <= 10 Then Y = 0
        End If
        .x0 = X: .y0 = Y: .x1 = X: .y1 = Y: .x2 = X: .y2 = Y
        .DrawMode = tbLine
        If TBar.SelectedEx = tbLegend Then ResetCursor tbLegend
    ElseIf TBar.SelectedEx = tbLegend Then  'Multi-Tool
        .x2 = .x0: .y2 = .y0
        picImage.Line (.x1, .y1)-(.x2, .y2) 'aufheben
        Call CutLine(18 + (SBar.Line * 4))
        modGdiPlus.PaintShape picImage, seShapeLine, .x1, .y1, .x2, .y2, vbBSSolid, SBar.ForeColor, 1 + SBar.Line, , , IIf(SBar.Fill = 0, 80, SBar.Fill * 50)
        DrawLegend X, Y
        ResetCursor tbLine
    Else                'Aktion-Ende
        .x2 = .x0: .y2 = .y0
        picImage.Line (.x1, .y1)-(.x2, .y2) 'aufheben
        modGdiPlus.PaintShape picImage, seShapeLine, .x1, .y1, .x2, .y2, vbBSSolid, SBar.ForeColor, 1 + (SBar.Line * 2), , , (SBar.Fill * 40) + 20
    End If
    
    If Step = ActionEnd Then
        If TBar.SelectedEx <> tbLegend Then
            mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
            TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
        End If
        .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
        If MagGlass.Visible Then
            DoEvents
            GetCursorPos tCursorPos
            MagGlass.PrintMagGlass tCursorPos
        End If
    End If
End With
End Sub


Private Sub DrawMarker(X As Single, Y As Single, Optional Step As eAction)
Dim tCursorPos As POINTAPI
    If Step = ActionStart Then
        picImage.DrawMode = vbMaskPen
        picImage.DrawStyle = vbSolid
        picImage.DrawWidth = (SBar.Line * 6) + 6
        picImage.PSet (X, Y), SBar.ForeColor
        mWorkControl.DrawMode = tbMarker
        If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then mWorkControl.y0 = Y
    Else                'Aktion-Ende
        mWorkControl.DrawMode = 0
        mWorkControl.y0 = 0
        picImage.DrawWidth = SBar.Line + 1
        mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
        TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
        If MagGlass.Visible Then
            DoEvents
            GetCursorPos tCursorPos
            MagGlass.PrintMagGlass tCursorPos
        End If
    End If
End Sub

Private Sub DrawObfus(X As Single, Y As Single, Optional Step As eAction)
Dim tCursorPos As POINTAPI
Dim p As StdPicture
Dim l&, t&, h&, w&
    If Step = ActionStart Then
        picImage.DrawMode = vbNotXorPen
        picImage.DrawStyle = vbDash
        If modMain.IsLightColor(SBar.ForeColor) Then picImage.ForeColor = &HEEEEEE
        picImage.DrawMode = vbNotXorPen
        picImage.DrawStyle = vbDash
        picImage.DrawWidth = 1
        With mWorkControl
            .x0 = X: .y0 = Y: .x1 = X: .y1 = Y: .x2 = X: .y2 = Y
            .DrawMode = tbObfus
        End With
    Else                'Aktion-Ende
        With mWorkControl
            .x2 = .x0: .y2 = .y0
            picImage.Line (.x1, .y1)-(.x2, .y2), , B    'aufheben
            If .x0 <> .x1 And .y0 <> .y1 Then
                AdjustingWorkControlEdges
                If .x2 < .x1 Then l = .x2 Else l = .x1
                If .y2 < .y1 Then t = .y2 Else t = .y1
                w = Abs(.x2 - .x1) + 1
                h = Abs(.y2 - .y1) + 1
                With picPaste
                    .Width = w * LTwipsPerPixelX
                    .Height = h * LTwipsPerPixelY
                    .PaintPicture picImage.image, 0, 0, w * LTwipsPerPixelX, h * LTwipsPerPixelY, l * LTwipsPerPixelX, t * LTwipsPerPixelY, w * LTwipsPerPixelX, h * LTwipsPerPixelY
                    Set p = modGdiPlus.BlurPicture(.image, SBar.Line + 8)
                    .Picture = p
                    picImage.PaintPicture .image, x1:=l, y1:=t
                    Set .Picture = Nothing
                    .Width = 120: .Height = 120
                End With
                mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
                TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
            End If
            .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
        End With
        If MagGlass.Visible Then
            DoEvents
            GetCursorPos tCursorPos
            MagGlass.PrintMagGlass tCursorPos
        End If
    End If
End Sub

Private Sub DrawRectangle(X As Single, Y As Single, Optional Step As eAction)
Dim tCursorPos As POINTAPI
    If Step = ActionStart Then
        picImage.DrawMode = vbNotXorPen
        picImage.DrawStyle = vbDash
        If modMain.IsLightColor(SBar.ForeColor) Then picImage.ForeColor = &HEEEEEE
        picImage.DrawMode = vbNotXorPen
        picImage.DrawStyle = vbDash
        picImage.DrawWidth = 1
        With mWorkControl
            .x0 = X: .y0 = Y: .x1 = X: .y1 = Y: .x2 = X: .y2 = Y
            .DrawMode = tbRectangle
        End With
    Else                'Aktion-Ende
        With mWorkControl
            .x2 = .x0: .y2 = .y0
            picImage.Line (.x1, .y1)-(.x2, .y2), , B    'aufheben
            If .x0 <> .x1 And .y0 <> .y1 Then
                modGdiPlus.PaintShape picImage, seShapeRectangle, .x1, .y1, .x2 - .x1, .y2 - .y1, vbBSSolid, SBar.ForeColor, 1 + (SBar.Line * 2), SBar.Fill > 0, SBar.backColor, IIf(SBar.Fill = 1, 50, 100)
                mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
                TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
            End If
            .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
        End With
        If MagGlass.Visible Then
            DoEvents
            GetCursorPos tCursorPos
            MagGlass.PrintMagGlass tCursorPos
        End If
    End If
End Sub

Private Sub DrawText(Optional X As Single, Optional Y As Single, Optional Step As eAction = ActionEnd)
    Dim tCursorPos As POINTAPI
    Dim minW As Long
    Dim lines() As String
    Dim i As Long
    Dim lineH As Long
    
    If Step = ActionStart Then
        With TxtEditBox
            .Text = ""
             minW = picImage.TextWidth("HHH") + mTextOverhang
            .Move X, Y, minW
            .Visible = True
            .ZOrder 0
            .SetFocus
            SendMessageL .hwnd, EM_SETMARGINS, EC_LEFTMARGIN, 3&
        End With
        Call SyncFontAndColor
        picImage.MousePointer = vbDefault
    Else    ' Aktion-Ende: Text ins Bild übernehmen (oder abbrechen, falls leer)
        shpTextFrame.Visible = False
        With TxtEditBox
            If Len(.Text) > 0 Then
                Dim borderPx As Long
                borderPx = IIf(SBar.Fill > 0 And SBar.Line > 0, SBar.Line, 1)
                
                If SBar.Fill > 0 Then
                    If SBar.Line = 0 Then
                        modGdiPlus.PaintShape picImage, seShapeRectangle, _
                            .Left - borderPx, .Top - borderPx, _
                            .Width + (2 * borderPx) - 2, .Height + (2 * borderPx) - 2, _
                            vbBSSolid, SBar.ForeColor, SBar.Line, True, SBar.backColor, IIf(SBar.Fill = 1, 50, 100)
                        picImage.DrawWidth = 1
                        picImage.DrawStyle = vbDot
                        picImage.Line (.Left - borderPx, .Top - borderPx)- _
                                      (.Left + .Width + borderPx - 2, .Top + .Height + borderPx - 2), SBar.ForeColor, B
                    Else
                        modGdiPlus.PaintShape picImage, seShapeRectangle, _
                            .Left - borderPx, .Top - borderPx, _
                            .Width + (2 * borderPx), .Height + (2 * borderPx), _
                            vbBSSolid, SBar.ForeColor, SBar.Line, True, SBar.backColor, IIf(SBar.Fill = 1, 50, 100)
                    End If
                End If
                
                picImage.ForeColor = TBar.fontColor
                picImage.fontName = .fontName
                picImage.FontSize = .FontSize
                picImage.fontBold = .fontBold
                picImage.fontItalic = .fontItalic
                picImage.fontUnderline = .fontUnderline
                picImage.FontStrikethru = .FontStrikethru
                
                lineH = picImage.TextHeight("µÎ")
                lines = Split(.Text, vbCrLf)
                For i = 0 To UBound(lines)
                    If Len(lines(i)) > 0 Then
                        TextOut picImage.hDC, .Left + 3, .Top + (i * lineH), lines(i), Len(lines(i))
                    End If
                Next i
                
                mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
                TBar.Enabled(tbUndo) = True
                TBar.Enabled(tbRedo) = False
            End If
            .Text = ""
            .Visible = False
        End With
        Call ResetCursor
        If MagGlass.Visible Then
            DoEvents
            GetCursorPos tCursorPos
            MagGlass.PrintMagGlass tCursorPos
        End If
    End If
End Sub

Private Sub Extend()
Dim ret As String, s As String
Dim e(3) As Integer, i As Integer, j As Integer

    ret = Trim$(InputBox("Anzahl Pixel mit bieliebigen Trennzeichen für" & vbCrLf & "Oben, Rechts, Unten, Links eingeben:", "Bild erweitern...", "10,10,10,10"))
    If Len(ret) = 0 Then Exit Sub
    Do
        i = i + 1
        If i > Len(ret) Then Exit Do
        If IsNumeric(mid$(ret, i, 1)) Then
            s = s & mid$(ret, i, 1)
        Else
            e(j) = Val(s)
            s = ""
            j = j + 1
            If j > UBound(e) Then Exit Do
            If i > Len(ret) Then Exit Do
            Do Until IsNumeric(mid$(ret, i + 1, 1))
                i = i + 1
            Loop
        End If
    Loop
    If j <= UBound(e) And IsNumeric(s) Then e(j) = Val(s)
    If e(0) = 0 And e(1) = 0 And e(2) = 0 And e(3) = 0 Then Exit Sub
    picPaste.Picture = picImage.image
    With picImage
        .Cls
        .Width = .Width + (e(1) + e(3)) * LTwipsPerPixelX
        .Height = .Height + (e(0) + e(2)) * LTwipsPerPixelY
        .DrawMode = vbCopyPen
        .DrawStyle = vbSolid
        picImage.Line (0, 0)-(.Width, .Height), SBar.backColor, BF
    End With
    picImage.PaintPicture picPaste.image, e(3), e(0)
    Call PaintGrading
    Set picPaste.Picture = Nothing
    mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
    TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False

End Sub

Private Sub FixPaste()
    Dim relX As Long, relY As Long
    Dim destX As Long, destY As Long
    Dim srcX As Long, srcY As Long
    Dim visW As Long, visH As Long
    Dim oldW As Long, oldH As Long
    Dim newW As Long, newH As Long
    Dim cropX As Long, cropY As Long
    Dim cropW As Long, cropH As Long
    Dim sIdx As Long, sAlpha As Single
    Dim scaleXFactor As Double, scaleYFactor As Double
    Dim pBackup As StdPicture

    If Not picPaste.Visible Then Exit Sub

    ' Relative Position von picPaste zu picImage in Pixeln (berücksichtigt automatisch den aktuellen Scroll-Versatz)
    relX = (picPaste.Left - picImage.Left) \ LTwipsPerPixelX
    relY = (picPaste.Top - picImage.Top) \ LTwipsPerPixelY

    visW = picPaste.ScaleWidth
    visH = picPaste.ScaleHeight
    oldW = picImage.ScaleWidth
    oldH = picImage.ScaleHeight

    ' Überstand links und oben abschneiden
    If relX < 0 Then
        srcX = -relX
        visW = visW - srcX
        destX = 0
    Else
        srcX = 0
        destX = relX
    End If

    If relY < 0 Then
        srcY = -relY
        visH = visH - srcY
        destY = 0
    Else
        srcY = 0
        destY = relY
    End If

    ' Nur fortfahren, wenn nach dem Beschneiden noch sichtbare Pixel übrig sind
    If visW > 0 And visH > 0 Then
        newW = oldW
        If (destX + visW + mPasteShadowSteps) > newW Then newW = destX + visW + mPasteShadowSteps

        newH = oldH
        If (destY + visH + mPasteShadowSteps) > newH Then newH = destY + visH + mPasteShadowSteps

        ' picImage nur rechts und/oder unten vergrößern, falls das beschnittene Bild (inkl. Schatten) darüber hinausragt
        If newW > oldW Or newH > oldH Then
            Set pBackup = modGdiPlus.CopyStdPicture(picImage.image)

            With picImage
                Set .Picture = Nothing
                .Width = newW * LTwipsPerPixelX
                .Height = newH * LTwipsPerPixelY
                .DrawMode = vbCopyPen
                .DrawStyle = vbSolid
                picImage.Line (0, 0)-(newW, newH), SBar.backColor, BF
                .PaintPicture pBackup, 0, 0
            End With
            Set pBackup = Nothing
        End If

        ' Quell-Ausschnitt aus dem Originalbild (mPasteOrigPic) proportional zum sichtbaren Bereich berechnen
        If Not mPasteOrigPic Is Nothing And picPaste.ScaleWidth > 0 And picPaste.ScaleHeight > 0 Then
            scaleXFactor = CDbl(mPasteCropRect.Right) / CDbl(picPaste.ScaleWidth)
            scaleYFactor = CDbl(mPasteCropRect.Bottom) / CDbl(picPaste.ScaleHeight)

            cropX = mPasteCropRect.Left + CLng(srcX * scaleXFactor)
            cropY = mPasteCropRect.Top + CLng(srcY * scaleYFactor)
            cropW = CLng(visW * scaleXFactor)
            cropH = CLng(visH * scaleYFactor)

            ' Originalbild (ohne Auswahlrahmen) hochauflösend in picImage einbrennen
            modGdiPlus.DrawPicturePart mPasteOrigPic, picImage.hDC, visW, visH, cropX, cropY, cropW, cropH, destX, destY
        Else
            ' Fallback, falls kein Originalbild vorliegt
            picImage.PaintPicture picPaste.image, destX, destY, visW, visH, srcX, srcY, visW, visH
        End If

        ' Falls ein Schlagschatten über MakeBorder gewählt wurde, diesen halbtransparent per GDI+ um das eingefügte Bild zeichnen
        If mPasteShadowSteps > 0 Then
            For sIdx = 1 To mPasteShadowSteps
                sAlpha = 65! * (1! - ((sIdx - 1) / CDbl(mPasteShadowSteps)))
                modGdiPlus.PaintShape picImage, seShapeLine, _
                    destX + sIdx, destY + visH - 1 + sIdx, _
                    destX + visW - 1 + sIdx, destY + visH - 1 + sIdx, _
                    vbBSSolid, SBar.backColor, 1, False, vbWhite, sAlpha
                modGdiPlus.PaintShape picImage, seShapeLine, _
                    destX + visW - 1 + sIdx, destY + sIdx, _
                    destX + visW - 1 + sIdx, destY + visH - 2 + sIdx, _
                    vbBSSolid, SBar.backColor, 1, False, vbWhite, sAlpha
            Next sIdx
        End If

        Set picImage.Picture = picImage.image
    End If

    mPasteShadowSteps = 0

    With picPaste
        .Visible = False
        Set .Picture = Nothing
        .ScaleMode = vbTwips
        .Move 0, 0, 120, 120
    End With
    Set mPasteOrigPic = Nothing

    With mWorkControl
        .x0 = 0: .x1 = 0: .x2 = 0
        .y0 = 0: .y1 = 0: .y2 = 0
        .DrawMode = 0
    End With

    Form_Resize
    Call PaintGrading
    If visW > 0 And visH > 0 Then
        mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
        TBar.Enabled(tbUndo) = True
        TBar.Enabled(tbRedo) = False
    End If
    TBar.Selected = tbPointer
End Sub

Private Function GetArrowLegendOffset() As Single
    Dim sizePx As Long
    Dim scaleF As Single
    sizePx = GetSystemMetrics(SM_CXCURSOR)
    scaleF = modGdiPlus.GetArrowScaleFactor(TBar.Arrow)
    ' Gesamtlänge des Pfeils (z.B. 0.42 + 0.26 = 0.68) + halber Legendenkreis + 4 px Abstand
    GetArrowLegendOffset = (sizePx * 0.68! * scaleF) + ((18 + (SBar.Line * 4)) \ 2) '+ 4
End Function

Private Function GetPasteHandle(ByVal X As Single, ByVal Y As Single) As ePasteHandle
    Const GRIP As Single = 6 ' Toleranzbereich in Pixeln am Rand
    Dim w As Single, h As Single
    Dim isLeft As Boolean, isRight As Boolean, isTop As Boolean, isBottom As Boolean
    
    w = picPaste.ScaleWidth
    h = picPaste.ScaleHeight
    
    isLeft = (X <= GRIP)
    isRight = (X >= w - GRIP)
    isTop = (Y <= GRIP)
    isBottom = (Y >= h - GRIP)
    
    If isTop And isLeft Then
        GetPasteHandle = phTopLeft
    ElseIf isTop And isRight Then
        GetPasteHandle = phTopRight
    ElseIf isBottom And isLeft Then
        GetPasteHandle = phBottomLeft
    ElseIf isBottom And isRight Then
        GetPasteHandle = phBottomRight
    ElseIf isTop Then
        GetPasteHandle = phTop
    ElseIf isBottom Then
        GetPasteHandle = phBottom
    ElseIf isLeft Then
        GetPasteHandle = phLeft
    ElseIf isRight Then
        GetPasteHandle = phRight
    Else
        GetPasteHandle = phMove
    End If
End Function

Private Sub InitPasteBox(ByVal p As StdPicture)
    Dim w As Long, h As Long
    mPasteLastWasCrop = True
    Set mPasteOrigPic = p
    ' Bildmaße von HiMetric in Twips umrechnen (ScaleY für die Höhe verwenden!)
    w = scaleX(p.Width, vbHimetric, vbTwips)
    h = scaleY(p.Height, vbHimetric, vbTwips)
    TBar.Enabled(tbUndo) = True
    TBar.Enabled(tbRedo) = False
    With picPaste
        .ScaleMode = vbPixels
        .Move 0, 0, w, h
        Set .Picture = p
        .MousePointer = vbSizeAll
        .Visible = True
        .ZOrder 0
        .SetFocus
    End With
    modGdiPlus.DrawSelectionFrame picPaste
    ' Crop-Bereich auf gesamtes Originalbild in Pixeln setzen
    With mPasteCropRect
        .Left = 0
        .Top = 0
        .Right = w \ LTwipsPerPixelX
        .Bottom = h \ LTwipsPerPixelY
    End With
    Call Form_Resize
End Sub


Private Function IsArrowLegendActive() As Boolean
    If TxtEditBox.Visible Or picPaste.Visible Then Exit Function
    If TBar.Selected = tbLegend Then
        IsArrowLegendActive = True
    ElseIf TBar.Selected = tbArrow And TBar.SelectedEx = tbLegend Then
        If (TBar.Arrow Mod 5) <= 2 Then IsArrowLegendActive = True ' Nicht bei Mauszeigern (4, 9, 14, 19)
    End If
End Function


Private Sub MakeBorder(ByVal Index As tbBorder, Optional crUndoStep As Boolean = True)
    Dim isPasteMode As Boolean
    Dim w As Long, h As Long
    Dim pSrcPaste As StdPicture

    isPasteMode = (TBar.Selected = tbPaste And picPaste.Visible)

    If isPasteMode Then
        ' 1. Sauberes, ungerahmtes Einfügebild in picPaste rendern (ohne Auswahlrahmen)
        w = picPaste.ScaleWidth
        h = picPaste.ScaleHeight
        If w < 1 Or h < 1 Then Exit Sub

        With picPaste
            Set .Picture = Nothing
            .Cls
            If Not mPasteOrigPic Is Nothing Then
                modGdiPlus.DrawPicturePart mPasteOrigPic, .hDC, w, h, _
                                        mPasteCropRect.Left, mPasteCropRect.Top, _
                                        mPasteCropRect.Right, mPasteCropRect.Bottom
            End If
            Set .Picture = .image
        End With

        ' 2. Rahmen, Schatten oder Abriss auf picPaste anwenden
        If Index = tbbShadow Then
            mPasteShadowSteps = (SBar.Line + 1) * 2
            Set pSrcPaste = modGdiPlus.CopyStdPicture(picPaste.image)
            With picPaste
                .ScaleMode = vbTwips
                Set .Picture = Nothing
                .Cls
                .Width = .Width + (2 * LTwipsPerPixelX)
                .Height = .Height + (2 * LTwipsPerPixelY)
                .backColor = vbWhite
                .DrawWidth = 1
                .DrawStyle = vbSolid
                .PaintPicture pSrcPaste, LTwipsPerPixelX, LTwipsPerPixelY
                picPaste.Line (0, 0)-(.Width - LTwipsPerPixelX, .Height - LTwipsPerPixelY), SBar.ForeColor, B
                Set .Picture = .image
                .ScaleMode = vbPixels
            End With
            Set pSrcPaste = Nothing
        Else
            mPasteShadowSteps = 0
            ApplyBorderToPicture picPaste, Index
        End If

        ' 3. Ergebnis als neues unskaliertes Originalbild für FixPaste hinterlegen
        Set mPasteOrigPic = modGdiPlus.CopyStdPicture(picPaste.image)
        With mPasteCropRect
            .Left = 0
            .Top = 0
            .Right = picPaste.ScaleWidth
            .Bottom = picPaste.ScaleHeight
        End With

        ' 4. Bild direkt auf picImage fixieren (inkl. Undo-Schritt & Aufräumen)
        If crUndoStep Then FixPaste
    Else
        ' Standardfall: Effekt direkt auf picImage anwenden
        ApplyBorderToPicture picImage, Index
        Call PaintGrading
        If crUndoStep Then
            mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
            TBar.Enabled(tbUndo) = True
            TBar.Enabled(tbRedo) = False
        End If
    End If
End Sub

Private Sub ApplyBorderToPicture(ByVal targetPic As PictureBox, ByVal Index As tbBorder)
    Dim w As Long, h As Long, tw As Long, th As Long
    Dim i As Integer, fc As Long, bc As Long
    Dim prevScaleMode As ScaleModeConstants
    Dim pSrc As StdPicture
    Dim iPts(2) As POINTAPI

    prevScaleMode = targetPic.ScaleMode
    targetPic.ScaleMode = vbTwips

    w = targetPic.Width
    h = targetPic.Height
    fc = SBar.ForeColor
    bc = SBar.backColor

    Select Case Index
        Case tbbBorder  ' Rahmen
            Set pSrc = modGdiPlus.CopyStdPicture(targetPic.image)
            w = w + (2 * (SBar.Line + 1) * LTwipsPerPixelX)
            h = h + (2 * (SBar.Line + 1) * LTwipsPerPixelY)
            With targetPic
                Set .Picture = Nothing
                .Cls
                .Width = w
                .Height = h
                .backColor = vbWhite
                .DrawWidth = 1
                .DrawStyle = vbSolid
                .PaintPicture pSrc, (1 + SBar.Line) * LTwipsPerPixelX, (1 + SBar.Line) * LTwipsPerPixelY
                targetPic.Line (0, 0)-(w - LTwipsPerPixelX, h - LTwipsPerPixelY), fc, B
                If SBar.Line > 0 Then targetPic.Line (LTwipsPerPixelX, LTwipsPerPixelY)-(w - (2 * LTwipsPerPixelX), h - (2 * LTwipsPerPixelY)), fc, B
                If SBar.Line > 1 Then targetPic.Line (2 * LTwipsPerPixelX, 2 * LTwipsPerPixelY)-(w - (3 * LTwipsPerPixelX), h - (3 * LTwipsPerPixelY)), fc, B
                Set .Picture = .image
            End With
            Set pSrc = Nothing

        Case tbbShadow  ' Schatten (mit GDI+ Alpha-Transparenz)
            Set pSrc = modGdiPlus.CopyStdPicture(targetPic.image)
            Dim wPx As Long, hPx As Long
            Dim shadowSteps As Long, stepIdx As Long
            Dim alphaStep As Single

            wPx = w \ LTwipsPerPixelX
            hPx = h \ LTwipsPerPixelY
            shadowSteps = (SBar.Line + 1) * 2 ' 2, 4 oder 6 Schattenlinien je nach Linienstärke

            With targetPic
                Set .Picture = Nothing
                .Cls
                .Width = (wPx + shadowSteps + 2) * LTwipsPerPixelX
                .Height = (hPx + shadowSteps + 2) * LTwipsPerPixelY
                .ScaleMode = vbPixels
                .backColor = vbWhite
                .DrawWidth = 1
                .DrawStyle = vbSolid

                ' Ausgangsbild um 1 Pixel versetzt in Pixel-Koordinaten einzeichnen
                .PaintPicture pSrc, 1, 1

                ' 1-Pixel-Rahmen um das Bild in Vordergrundfarbe (exakt in Pixeln: 0 bis wPx + 1)
                targetPic.Line (0, 0)-(wPx + 1, hPx + 1), fc, B

                ' Schattenlinien mit GDI+ und abnehmender Opacity zeichnen
                For stepIdx = 1 To shadowSteps
                    alphaStep = 65! * (1! - ((stepIdx - 1) / CDbl(shadowSteps)))
                    ' Horizontale Schattenlinie unten
                    modGdiPlus.PaintShape targetPic, seShapeLine, _
                        stepIdx + 1, hPx + 1 + stepIdx, _
                        wPx + 1 + stepIdx, hPx + 1 + stepIdx, _
                        vbBSSolid, bc, 1, False, vbWhite, alphaStep
                    ' Vertikale Schattenlinie rechts
                    modGdiPlus.PaintShape targetPic, seShapeLine, _
                        wPx + 1 + stepIdx, stepIdx + 1, _
                        wPx + 1 + stepIdx, hPx + stepIdx, _
                        vbBSSolid, bc, 1, False, vbWhite, alphaStep
                Next stepIdx

                Set .Picture = .image
            End With
            Set pSrc = Nothing

        Case tbbTearTop  ' Abriss oben
            tw = Menu.picTearOff(0).Width * LTwipsPerPixelX: th = Menu.picTearOff(0).Height * LTwipsPerPixelY
            For i = 0 To w + tw Step tw
                TransparentBlt hDC:=targetPic.hDC, X:=i \ LTwipsPerPixelX, Y:=0, nWidth:=tw \ LTwipsPerPixelX, nHeight:=th \ LTwipsPerPixelY, _
                               hSrcDC:=Menu.picTearOff(2).hDC, xSrc:=0, ySrc:=0, nSrcWidth:=tw \ LTwipsPerPixelX, nSrcHeight:=th \ LTwipsPerPixelY, crTransparent:=Menu.picTearOff(0).Point(0, 0)
            Next
            Set targetPic.Picture = targetPic.image

        Case tbbTearRight  ' Abriss rechts
            tw = Menu.picTearOff(1).Width * LTwipsPerPixelX: th = Menu.picTearOff(1).Height * LTwipsPerPixelY
            For i = 0 To h + th Step th
                TransparentBlt hDC:=targetPic.hDC, X:=(w - tw) \ LTwipsPerPixelX, Y:=i \ LTwipsPerPixelY, nWidth:=tw \ LTwipsPerPixelX, nHeight:=th \ LTwipsPerPixelY, _
                               hSrcDC:=Menu.picTearOff(1).hDC, xSrc:=0, ySrc:=0, nSrcWidth:=tw \ LTwipsPerPixelX, nSrcHeight:=th \ LTwipsPerPixelY, crTransparent:=Menu.picTearOff(0).Point(0, 0)
            Next
            Set targetPic.Picture = targetPic.image

        Case tbbTearBottom  ' Abriss unten
            tw = Menu.picTearOff(0).Width * LTwipsPerPixelX: th = Menu.picTearOff(0).Height * LTwipsPerPixelY
            For i = 0 To w + tw Step tw
                TransparentBlt hDC:=targetPic.hDC, X:=i \ LTwipsPerPixelX, Y:=(h - th) \ LTwipsPerPixelY, nWidth:=tw \ LTwipsPerPixelX, nHeight:=th \ LTwipsPerPixelY, _
                               hSrcDC:=Menu.picTearOff(0).hDC, xSrc:=0, ySrc:=0, nSrcWidth:=tw \ LTwipsPerPixelX, nSrcHeight:=th \ LTwipsPerPixelY, crTransparent:=Menu.picTearOff(0).Point(0, 0)
            Next
            Set targetPic.Picture = targetPic.image

        Case tbbTearLeft    ' Abriss links
            tw = Menu.picTearOff(1).Width * LTwipsPerPixelX: th = Menu.picTearOff(1).Height * LTwipsPerPixelY
            For i = 0 To h + th Step th
                TransparentBlt hDC:=targetPic.hDC, X:=0, Y:=i \ LTwipsPerPixelY, nWidth:=tw \ LTwipsPerPixelX, nHeight:=th \ LTwipsPerPixelY, _
                               hSrcDC:=Menu.picTearOff(3).hDC, xSrc:=0, ySrc:=0, nSrcWidth:=tw \ LTwipsPerPixelX, nSrcHeight:=th \ LTwipsPerPixelY, crTransparent:=Menu.picTearOff(0).Point(0, 0)
            Next
            Set targetPic.Picture = targetPic.image

        Case tbbTearMiddle    ' Abriss mitte (nur sinnvoll für picImage -> im Paste-Modus einfach ohne Effekt fixieren)
            If targetPic Is picImage Then
                picImage.MousePointer = vbCrosshair
                TBar.Selected = tbTear
            End If

        Case tbbTearTopRight  ' Abriss oben-rechts
            ApplyBorderToPicture targetPic, tbbTearTop
            ApplyBorderToPicture targetPic, tbbTearRight
            iPts(0).X = w \ LTwipsPerPixelX - 6:   iPts(0).Y = 0
            iPts(1).X = w \ LTwipsPerPixelX:       iPts(1).Y = 0
            iPts(2).X = w \ LTwipsPerPixelX:       iPts(2).Y = 6
            modGdiPlus.PaintPolygon targetPic, iPts, vbBSSolid, &HDDDDDD, 0, True, vbWhite, 70
            Set targetPic.Picture = targetPic.image

        Case tbbTearBottomRight  ' Abriss unten-rechts
            ApplyBorderToPicture targetPic, tbbTearBottom
            ApplyBorderToPicture targetPic, tbbTearRight
            iPts(0).X = w \ LTwipsPerPixelX - 8:   iPts(0).Y = h \ LTwipsPerPixelY
            iPts(1).X = w \ LTwipsPerPixelX:       iPts(1).Y = h \ LTwipsPerPixelY
            iPts(2).X = w \ LTwipsPerPixelX:       iPts(2).Y = h \ LTwipsPerPixelY - 8
            modGdiPlus.PaintPolygon targetPic, iPts, vbBSSolid, &HDDDDDD, 0, True, vbWhite, 70
            Set targetPic.Picture = targetPic.image

        Case tbbTearBottomLeft   ' Abriss unten-links
            ApplyBorderToPicture targetPic, tbbTearBottom
            ApplyBorderToPicture targetPic, tbbTearLeft
            iPts(0).X = 0:   iPts(0).Y = h \ LTwipsPerPixelY - 8
            iPts(1).X = 8:   iPts(1).Y = h \ LTwipsPerPixelY
            iPts(2).X = 0:   iPts(2).Y = h \ LTwipsPerPixelY
            modGdiPlus.PaintPolygon targetPic, iPts, vbBSSolid, &HDDDDDD, 0, True, vbWhite, 70
            Set targetPic.Picture = targetPic.image

        Case tbbTearTopLeft   ' Abriss oben-links
            ApplyBorderToPicture targetPic, tbbTearTop
            ApplyBorderToPicture targetPic, tbbTearLeft
            iPts(0).X = 0:   iPts(0).Y = 0
            iPts(1).X = 8:   iPts(1).Y = 0
            iPts(2).X = 0:   iPts(2).Y = 8
            modGdiPlus.PaintPolygon targetPic, iPts, vbBSSolid, &HDDDDDD, 0, True, vbWhite, 70
            Set targetPic.Picture = targetPic.image
    End Select

    targetPic.ScaleMode = prevScaleMode
End Sub

Private Sub PaintGrading()
Dim i As Long, w  As Long, h As Long, v As Long, t As Long
    Me.Cls
    If mGradingVisible Then
        t = TBar.Height / LTwipsPerPixelY
        w = (picImage.Width / LTwipsPerPixelX) + 1
        h = (picImage.Height / LTwipsPerPixelY) + t + 1
        With Me
            .Cls
            .ScaleMode = vbPixels
            .ForeColor = &H8000000C
            .DrawStyle = vbSolid
            .DrawWidth = 1
            .DrawMode = vbCopyPen
            .CurrentY = h + 10
            .fontName = "Arial"
            .FontSize = 6
            'Horizontal
            v = (.TextWidth("000") \ 2) + 1
            For i = 1 To w Step 2
                Line (i, h)-(i, h + 2)
            Next
            For i = 9 To w Step 10
                If (i + 1) Mod 100 = 0 Then
                     Line (i, h + 2)-(i, h + 10)
                    .CurrentX = i - v
                    Print Round((i + 1) * Abs(SBar.RulerScaleMulti), SBar.RulerScaleDec)
                Else
                    Line (i, h + 2)-(i, h + 7)
                End If
            Next
            'Vertikal
            .CurrentX = w + 10
            v = (.TextHeight("0") \ 2)
            For i = t + 1 To h Step 2
                Line (w, i)-(w + 2, i)
            Next
            h = h - t
            For i = 9 To h Step 10
                Line (w, i + t)-(w + 7, i + t)
                If (i + 1) Mod 100 = 0 Then
                    Line (w, i + t)-(w + 10, i + t)
                    .CurrentY = i + t - v
                    Print Round((i + 1) * Abs(SBar.RulerScaleMulti), SBar.RulerScaleDec)
                Else
                    Line (w, i + t)-(w + 7, i + t)
                End If
            Next
            .ScaleMode = vbTwips
        End With
    End If
End Sub

Private Sub RenderPastePreview()
    Dim dstW As Long, dstH As Long
    
    dstW = picPaste.ScaleWidth
    dstH = picPaste.ScaleHeight
    If dstW < 1 Or dstH < 1 Then Exit Sub
    
    With picPaste
        Set .Picture = Nothing
        .Cls
        modGdiPlus.DrawPicturePart mPasteOrigPic, .hDC, dstW, dstH, _
                                mPasteCropRect.Left, mPasteCropRect.Top, _
                                mPasteCropRect.Right, mPasteCropRect.Bottom
        Set .Picture = .image
    End With
    modGdiPlus.DrawSelectionFrame picPaste
End Sub

Private Sub Shrink()
Dim w As Long, h As Long
Dim tCursorPos As POINTAPI

    w = (picImage.Width * 0.9): h = (picImage.Height * 0.9)
    If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then    'verkleinern ohne GDI+
        picPaste.Width = w: picPaste.Height = h
        picPaste.PaintPicture picImage.image, 0, 0, w, h, 0, 0, picImage.Width, picImage.Height
        Set picImage.Picture = picPaste.image
        Set picPaste.Picture = Nothing
        picImage.Width = w: picImage.Height = h
    Else                                    'verkleinern mit GDI+
        picImage.Picture = picImage.image
        w = w \ LTwipsPerPixelX: h = h \ LTwipsPerPixelY
        modGdiPlus.ResizePicture picImage, w, h
        picImage.Width = w * LTwipsPerPixelX: picImage.Height = h * LTwipsPerPixelY
        picImage.Picture = picImage.image
    End If
    PaintGrading
    
    mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
    TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False

    If MagGlass.Visible Then
        DoEvents
        GetCursorPos tCursorPos
        MagGlass.PrintMagGlass tCursorPos
    End If
End Sub

Private Sub SyncFontAndColor()
    Dim txWidth As Long, minW As Long
    Dim borderPx As Long

    With TBar
        picImage.fontName = .fontName
        picImage.fontBold = .fontBold
        picImage.fontItalic = .fontItalic
        picImage.fontUnderline = .fontUnderline
        picImage.FontStrikethru = .FontStrikethru
        picImage.FontSize = .FontSize
        If .Selected = tbText Then picImage.ForeColor = TBar.fontColor Else picImage.ForeColor = SBar.ForeColor
        
        TxtEditBox.fontName = .fontName
        TxtEditBox.fontBold = .fontBold
        TxtEditBox.fontItalic = .fontItalic
        TxtEditBox.fontUnderline = .fontUnderline
        TxtEditBox.FontStrikethru = .FontStrikethru
        TxtEditBox.FontSize = .FontSize
        TxtEditBox.ForeColor = .fontColor
        TxtEditBox.Height = picImage.TextHeight("µÎ") + 0
        mTextOverhang = picImage.TextWidth("H")
    End With
    
    If SBar.Fill = 0 Then   ' Transparenter Hintergrund: Kontrast-Hilfsfarbe für TextBox wählen
        If modMain.IsLightColor(TBar.fontColor, 500) Then
            TBar.FontBackground = &HE0E0E0
            TxtEditBox.backColor = &HE0E0E0
        Else
            TBar.FontBackground = vbWhite
            TxtEditBox.backColor = vbWhite
        End If
    Else
        TBar.FontBackground = SBar.backColor
        TxtEditBox.backColor = SBar.backColor
    End If
    
    If TxtEditBox.Visible Then
        ' Breite an aktuelle Schriftgröße + Text anpassen
        minW = picImage.TextWidth("HHH") + mTextOverhang
        txWidth = picImage.TextWidth(TxtEditBox.Text) + mTextOverhang
        If txWidth < minW Then txWidth = minW
        TxtEditBox.Width = txWidth
        
        ' Vorschau-Rahmen (shpTextFrame) synchronisieren
        With shpTextFrame
            If SBar.Fill > 0 And SBar.Line > 0 Then
                borderPx = SBar.Line
                .BorderStyle = vbBSSolid
                .BorderColor = SBar.ForeColor
                .BorderWidth = borderPx
            Else
                borderPx = 1
                .BorderStyle = vbBSDot
                .BorderColor = IIf(SBar.Fill > 0, SBar.ForeColor, &H808080)
                .BorderWidth = 1
            End If
            .Move TxtEditBox.Left - borderPx, TxtEditBox.Top - borderPx, TxtEditBox.Width + (2 * borderPx), TxtEditBox.Height + SBar.Line + borderPx
            .Visible = True
            .ZOrder 0
        End With
        SendMessageL TxtEditBox.hwnd, EM_SETMARGINS, EC_LEFTMARGIN Or EC_RIGHTMARGIN, (3& * &H10000) Or 3&
        UpdateTextBoxSize
        UpdateTextFramePos
        TxtEditBox.SetFocus
    End If
End Sub

Private Sub TearHorizontal(y1 As Long, y2 As Long)
Dim tw As Long, th As Long, w As Long, h As Long
Dim i As Integer
    'hier Twips
    tw = Menu.picTearOff(0).Width * LTwipsPerPixelX: th = Menu.picTearOff(0).Height * LTwipsPerPixelY
    w = picImage.Width
    h = picImage.Height
    y1 = y1 * LTwipsPerPixelY + th
    y2 = y2 * LTwipsPerPixelY - th
    
    picPaste.Width = w
    picPaste.Height = y1 + (h - y2) + th
    picPaste.PaintPicture picImage.image, 0, 0, w, y1, 0, 0, w, y1
    picPaste.PaintPicture picImage.image, 0, y1 + th, w, h - y2, 0, y2, w, h - y2
    
    picImage.Height = picPaste.Height
    picImage.Picture = picPaste.image
    Set picPaste.Picture = Nothing
    'ab hier Pixel
    For i = 0 To w + tw Step tw
        TransparentBlt hDC:=picImage.hDC, X:=i \ LTwipsPerPixelX, Y:=(y1 - th) \ LTwipsPerPixelY, nWidth:=tw \ LTwipsPerPixelX, nHeight:=th \ LTwipsPerPixelY, _
                       hSrcDC:=Menu.picTearOff(0).hDC, xSrc:=0, ySrc:=0, nSrcWidth:=tw \ LTwipsPerPixelX, nSrcHeight:=th \ LTwipsPerPixelY, crTransparent:=Menu.picTearOff(0).Point(0, 0)
    Next
    For i = 0 To w + tw Step tw
        TransparentBlt hDC:=picImage.hDC, X:=i \ LTwipsPerPixelX, Y:=(y1 + th) \ LTwipsPerPixelX, nWidth:=tw \ LTwipsPerPixelX, nHeight:=th \ LTwipsPerPixelY, _
                       hSrcDC:=Menu.picTearOff(2).hDC, xSrc:=0, ySrc:=0, nSrcWidth:=tw \ LTwipsPerPixelX, nSrcHeight:=th \ LTwipsPerPixelY, crTransparent:=Menu.picTearOff(0).Point(0, 0)
    Next
    Call PaintGrading
    
End Sub

Private Sub TearVertical(x1 As Long, x2 As Long)
Dim tw As Long, th As Long, w As Long, h As Long
Dim i As Integer
    'hier Twips
    tw = Menu.picTearOff(1).Width * LTwipsPerPixelX: th = Menu.picTearOff(1).Height * LTwipsPerPixelY
    w = picImage.Width
    h = picImage.Height
    x1 = x1 * LTwipsPerPixelX + tw
    x2 = x2 * LTwipsPerPixelX - tw
    
    picPaste.Width = x1 + (w - x2) + tw
    picPaste.Height = h
    picPaste.PaintPicture picImage.image, 0, 0, x1, h, 0, 0, x1, h
    picPaste.PaintPicture picImage.image, x1 + tw, 0, w - x2, h, x2, 0, w - x2, h
    
    picImage.Width = picPaste.Width
    picImage.Picture = picPaste.image
    Set picPaste.Picture = Nothing
    'ab hier Pixel
    For i = 0 To h + th Step th
        TransparentBlt hDC:=picImage.hDC, X:=(x1 - tw) \ LTwipsPerPixelX, Y:=i \ LTwipsPerPixelY, nWidth:=tw \ LTwipsPerPixelX, nHeight:=th \ LTwipsPerPixelY, _
                       hSrcDC:=Menu.picTearOff(1).hDC, xSrc:=0, ySrc:=0, nSrcWidth:=tw \ LTwipsPerPixelX, nSrcHeight:=th \ LTwipsPerPixelY, crTransparent:=Menu.picTearOff(0).Point(0, 0)

    Next
    For i = 0 To h + th Step th
        TransparentBlt hDC:=picImage.hDC, X:=(x1 + tw) \ LTwipsPerPixelX, Y:=i \ LTwipsPerPixelY, nWidth:=tw \ LTwipsPerPixelX, nHeight:=th \ LTwipsPerPixelY, _
                       hSrcDC:=Menu.picTearOff(3).hDC, xSrc:=0, ySrc:=0, nSrcWidth:=tw \ LTwipsPerPixelX, nSrcHeight:=th \ LTwipsPerPixelY, crTransparent:=Menu.picTearOff(0).Point(0, 0)
    Next
    Call PaintGrading
End Sub

Private Sub UpdateArrowCursor()
    Dim sizePx As Long
    Dim hotX As Long
    Dim hotY As Long
    
    If mArrowCursor <> 0 Then
        DestroyIcon mArrowCursor
        mArrowCursor = 0
    End If
    
    If TBar.Selected <> tbArrow Then Exit Sub
    
    sizePx = GetSystemMetrics(SM_CXCURSOR) * 2
    
    Select Case TBar.Arrow
        Case 0, 1, 2        ' Pfeil nach links -> Spitze am linken Rand, vertikal mittig
            hotX = 0
            hotY = sizePx \ 2
        Case 5, 6, 7        ' Pfeil nach unten -> Spitze am unteren Rand, horizontal mittig
            hotX = sizePx \ 2
            hotY = 0
        Case 10, 11, 12     ' Pfeil nach oben -> Spitze am oberen Rand, horizontal mittig
            hotX = sizePx \ 2
            hotY = sizePx - 1
        Case 15, 16, 17     ' Pfeil nach rechts -> Spitze am rechten Rand, vertikal mittig
            hotX = sizePx - 1
            hotY = sizePx \ 2
        Case 4, 9, 14, 19   ' Mauszeiger-Pfeil -> Spitze oben links
            hotX = 0
            hotY = 0
        Case Else
            hotX = 0
            hotY = 0
    End Select
    
    mArrowCursor = CreateArrowCursor(sizePx, hotX, hotY, TBar.Arrow, SBar.ForeColor)
End Sub

Private Sub UpdateTextBoxSize()
    Dim lines() As String
    Dim i As Long
    Dim maxW As Long, lineW As Long
    Dim lineH As Long, lineCount As Long
    
    If Not TxtEditBox.Visible Then Exit Sub
    
    lineH = picImage.TextHeight("µÎ")
    
    If Len(TxtEditBox.Text) = 0 Then
        maxW = picImage.TextWidth("HHHH") + mTextOverhang
        lineCount = 1
    Else
        lines = Split(TxtEditBox.Text, vbCrLf)
        lineCount = UBound(lines) + 1
        For i = 0 To UBound(lines)
            lineW = picImage.TextWidth(lines(i)) + mTextOverhang
            If lineW > maxW Then maxW = lineW
        Next i
        ' Mindestbreite bei leerer erster Zeile (z. B. direkt nach Umschalt+Enter)
        If maxW < picImage.TextWidth("H") + mTextOverhang Then
            maxW = picImage.TextWidth("H") + mTextOverhang
        End If
    End If
    
    TxtEditBox.Width = maxW
    TxtEditBox.Height = (lineCount * lineH) + 1
    UpdateTextFramePos
End Sub

Private Sub UpdateTextFramePos()
    Dim borderPx As Long
    If Not shpTextFrame.Visible Then Exit Sub
    borderPx = IIf(SBar.Fill > 0 And SBar.Line > 0, SBar.Line, 1)
    shpTextFrame.Move TxtEditBox.Left - borderPx, TxtEditBox.Top - borderPx, _
                      TxtEditBox.Width + (2 * borderPx), TxtEditBox.Height + (2 * borderPx)
End Sub

'=====FORM========================================
Private Sub Form_Activate()
    Dim cancel As Boolean
    TBar.SetButtonShift CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED)
    If TBar.Selected = tbPaste And Not picPaste.Visible Then TBar.Selected = tbPointer
    If Me.hwnd <> GetForegroundWindow() Then Exit Sub
    If Not picPaste.Visible Then
        TBar_Change TBar.Selected, tbPointer, cancel
        picImage.SetFocus
    Else
        picPaste.SetFocus
    End If
End Sub

Private Sub Form_Click()
    On Error GoTo Form_Click_Error
    If TBar.Selected = tbPaste Then FixPaste
    Exit Sub
    
Form_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
     "Beschreibung: " & Err.Description & vbCrLf & _
     "Quelle: frmImage.Form_Click." & Erl & vbCrLf & Err.Source, _
     vbCritical
End Sub

Private Sub Form_Deactivate()
    TBar.SetButtonShift False
    If Not mArrowLegend Is Nothing Then mArrowLegend.HideOverlay
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim arrowSize As Integer
    Dim newArrow As Integer
    
    On Error GoTo Form_KeyDown_Error
    If KeyCode = vbKeyShift Then
        TBar.SetButtonShift True
    ElseIf KeyCode = vbKeyF1 Then
        ShellExec "https://docs.ww-a.de/doku.php/pixellineal:bildeditor", vbNormalFocus
    ElseIf KeyCode = vbKeyEscape Then
        With mWorkControl
            
            If Abs(.DrawMode) = tbDimension Then  'Abbruch Bemaßung
                .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
                linDimension(0).Visible = False: linDimension(1).Visible = False: linDimension(2).Visible = False: shpDimension.Visible = False
            End If
            
        End With
    ElseIf TBar.Selected = tbArrow And Not TxtEditBox.Visible And Not picPaste.Visible Then
        Select Case KeyCode
            Case vbKeyLeft, vbKeyUp, vbKeyDown, vbKeyRight
                arrowSize = TBar.Arrow Mod 5
                If arrowSize > 2 Then arrowSize = 1 ' Falls vorher ein Mauszeiger (4,9,14,19) aktiv war -> mittlere Größe
                
                Select Case KeyCode
                    Case vbKeyLeft:  newArrow = 0 + arrowSize   ' Pfeil nach links
                    Case vbKeyUp:    newArrow = 5 + arrowSize   ' Pfeil nach oben
                    Case vbKeyDown:  newArrow = 10 + arrowSize  ' Pfeil nach unten
                    Case vbKeyRight: newArrow = 15 + arrowSize  ' Pfeil nach rechts
                End Select
                
                If TBar.Arrow <> newArrow Then
                    TBar.Arrow = newArrow
                    ResetCursor tbArrow
                    UpdateArrowLegendPreview
                End If
                KeyCode = 0 ' Verhindert, dass Fokus/Scrollbars auf die Pfeiltaste reagieren
            Case vbKeyAdd, vbKeySubtract
                arrowSize = TBar.Arrow Mod 5
                ' Mauszeiger-Varianten (4, 9, 14, 19 -> Mod 5 = 4) ignorieren
                If arrowSize <= 2 Then
                    If KeyCode = vbKeyAdd Then
                        If arrowSize < 2 Then arrowSize = arrowSize + 1
                    Else ' vbKeySubtract
                        If arrowSize > 0 Then arrowSize = arrowSize - 1
                    End If
                    
                    newArrow = ((TBar.Arrow \ 5) * 5) + arrowSize
                    If TBar.Arrow <> newArrow Then
                        TBar.Arrow = newArrow
                        ResetCursor tbArrow
                        UpdateArrowLegendPreview
                    End If
                End If
                KeyCode = 0
        End Select
    End If
    Exit Sub
    
Form_KeyDown_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
     "Beschreibung: " & Err.Description & vbCrLf & _
     "Quelle: frmImage.Form_KeyDown." & Erl & vbCrLf & Err.Source, _
     vbCritical
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyShift Then TBar.SetButtonShift False
End Sub

Private Sub Form_Load()
    Dim maxStartWidth As Long

    On Error Resume Next
    Call modMenuColor.Set_MenuColor(nfoSysMenuColor, Me.hwnd, &HF0F0F0)
    Call ReadSettings
    
    TxtEditBox.Text = ""
    TBar.Enabled(tbUndo) = False
    TBar.Enabled(tbRedo) = False
    picViewport.ZOrder 1
    picImage.Move 0, 0
    picPaste.ZOrder
    SBar.ZOrder
    TBar.ZOrder
    picViewport.Move 0, TBar.Height
    vScrl.Top = TBar.Height
    hScrl.Left = 0
    'If App.LogMode = 1 Then modMouseWheel.HookMouseWheel Me
    vScrl.WheelChange = 300: hScrl.WheelChange = 300
    vScrl.TrackMouseWheelOnHwnd picViewport.hwnd
    vScrl.AttachHorizontalScrollBar hScrl
    If App.LogMode = 1 Then vScrl.EnableMouseWheelSupport

    ' Startbreite des Fensters auf max. OPT_WIN_WIDTH Pixel begrenzen
    maxStartWidth = OPT_WIN_WIDTH * LTwipsPerPixelX
    If Me.Width > maxStartWidth Then Me.Width = maxStartWidth
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Not mArrowLegend Is Nothing Then mArrowLegend.HideOverlay
End Sub

Private Sub Form_Resize()
    Dim w As Single, h As Single, sw As Single, sh As Single
    Dim pasteRight As Single, pasteBottom As Single
    Static tb As Single
    Static sb As Single
    Static hs As Single
    Static vs As Single
    
    If tb = 0 Then
        tb = TBar.Height
        sb = SBar.Height
        hs = hScrl.Height
        vs = vScrl.Width
    End If
    
    ' Benötigte Gesamtfläche ermitteln (picImage + ggf. picPaste)
    w = picImage.Width
    h = picImage.Height
    If picPaste.Visible Then
        pasteRight = (picPaste.Left + hScrl.Value) + picPaste.Width
        pasteBottom = (picPaste.Top + vScrl.Value) + picPaste.Height
        If pasteRight > w Then w = pasteRight
        If pasteBottom > h Then h = pasteBottom
    End If
    
    sw = Me.ScaleWidth
    sh = Me.ScaleHeight - tb - sb
    If sh < 0 Then sh = 0
    
    ' Viewport-Größe unter Berücksichtigung der Scrollbalken berechnen
    If w > sw Then sh = sh - hs
    If h > sh Then
        sw = sw - vs
        ' Re-Check: Wenn durch vScrl die Breite zu schmal für w wird, Platz für hScrl abziehen
        If w > sw And w <= (sw + vs) Then sh = sh - hs
    End If
    If sw < 0 Then sw = 0
    If sh < 0 Then sh = 0
    
    picViewport.Width = sw
    picViewport.Height = sh
    
    ' Horizontale Scrollbar
    If w > sw Then
        hScrl.Top = tb + sh
        hScrl.Width = sw
        hScrl.Min = 0
        hScrl.Max = (w - sw)
        hScrl.SmallChange = 10 * LTwipsPerPixelX
        hScrl.LargeChange = sw
        hScrl.Visible = True
        If hScrl.Value > hScrl.Max Then hScrl.Value = hScrl.Max
    Else
        hScrl.Value = 0
        hScrl.Visible = False
    End If
    
    ' Vertikale Scrollbar
    If h > sh Then
        vScrl.Left = sw
        vScrl.Top = tb
        vScrl.Height = sh
        vScrl.Min = 0
        vScrl.Max = 100 + h - sh
        vScrl.SmallChange = 10 * LTwipsPerPixelY
        vScrl.LargeChange = sh
        vScrl.Visible = True
        If vScrl.Value > vScrl.Max Then vScrl.Value = vScrl.Max
    Else
        vScrl.Value = 0
        vScrl.Visible = False
    End If
    
    ' Position auf picImage (und picPaste) anwenden
    ApplyScrollPosition
End Sub

Private Sub Form_Unload(cancel As Integer)
Dim f As Form
    On Error Resume Next
    'modMouseWheel.UnhookMouseWheel
    If Not mArrowLegend Is Nothing Then Unload mArrowLegend
    Call SaveSettings
    If Ruler.Visible Then
        Exit Sub
    Else
        For Each f In Forms 'Prüfen ob die Anwendung geschlossen werden kann
            If TypeOf f Is frmCapture Then Exit Sub
            If TypeOf f Is frmImage And Not f Is Me Then Exit Sub
        Next
        Set f = Nothing
        Set mUndoStack = Nothing
        'modMain.CloseApp = True
        Unload Ruler
    End If
    If mArrowCursor <> 0 Then DestroyIcon mArrowCursor
End Sub

Private Sub hScrl_Change()
    ApplyScrollPosition
End Sub

Private Sub hScrl_Scroll()
    ApplyScrollPosition
End Sub


Private Sub picImage_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo picImage_MouseDown_Error
    If Button = vbLeftButton Then
        Select Case TBar.Selected
            Case tbFreehand:  DrawFreehand X, Y
            Case tbLine:      DrawLine X, Y
            Case tbRectangle: DrawRectangle X, Y
            Case tbCyrcle:    DrawCyrcle X, Y
            Case tbMarker:    DrawMarker X, Y
            Case tbObfus:     DrawObfus X, Y
            Case tbFill:      DrawFill X, Y
            Case tbText:      If TxtEditBox.Visible Then DrawText Else DrawText X, Y, ActionStart
            Case tbArrow:     DrawArrow X, Y
            Case tbLegend:    DrawLegend X, Y
            Case tbDimension: DrawDimension X, Y
            Case tbCrop, tbTear
                With picImage
                     mDrawStyle.DrawStyle = .DrawStyle
                     mDrawStyle.DrawMode = .DrawMode
                     mDrawStyle.DrawWidth = .DrawWidth
                     mDrawStyle.FillStyle = .FillStyle
                     If modMain.IsLightColor(SBar.ForeColor) Then .ForeColor = &HEEEEEE
                    .DrawStyle = vbDash
                    .DrawMode = vbNotXorPen
                    .ForeColor = vbBlack
                    .DrawWidth = 1
                End With
                With mWorkControl
                    If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then
                        If X <= 10 Then X = 0
                        If Y <= 10 Then Y = 0
                    End If
                    .x2 = .x0: .y2 = .y0
                     picImage.Line (.x1, .y1)-(.x2, .y2), , B
                    .x1 = X: .y1 = Y
                    .x0 = .x1: .y0 = .y1
                    .DrawMode = tbCrop
                End With
            Case tbPaste
                FixPaste
        End Select
    End If

Exit Sub

picImage_MouseDown_Error:
Screen.MousePointer = vbDefault
MsgBox "Fehler: " & Err.Number & vbCrLf & _
 "Beschreibung: " & Err.Description & vbCrLf & _
 "Quelle: frmImage.picImage_MouseDown." & Erl & vbCrLf & Err.Source, _
 vbCritical
End Sub

Private Sub picImage_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    
    With mWorkControl
        'Debug.Print .DrawMode
        
        If .DrawMode = tbDimension Then  'Bemaßung1
            If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then   'vertikale Bemaßung
                linDimension(0).x2 = X: linDimension(0).y2 = .y0
                linDimension(1).x1 = X: linDimension(1).y1 = .y0:  linDimension(1).x2 = X: linDimension(1).y2 = Y
            Else                                                'horizontale Bemaßung
                linDimension(0).x2 = .x0: linDimension(0).y2 = Y
                linDimension(1).x1 = .x0: linDimension(1).y1 = Y:  linDimension(1).x2 = X: linDimension(1).y2 = Y
            End If
            SBar.Coordinates X + 1, Y + 1
            Exit Sub
        ElseIf Abs(.DrawMode) = tbDimension Then  'Bemaßung2
            If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then   'vertikale Bemaßung
                linDimension(0).x2 = X: linDimension(0).y2 = .y0
                Select Case True
                    Case Y < .y0 And .y0 < .y1: linDimension(1).y1 = .y1: linDimension(1).y2 = Y - .x2 - 10
                    Case Y > .y1 And .y0 < .y1: linDimension(1).y1 = Y:   linDimension(1).y2 = .y0 - 1
                    Case Y < .y1 And .y1 < .y0: linDimension(1).y1 = .y0: linDimension(1).y2 = Y - .x2 - 10
                    Case Y > .y0 And .y1 < .y0: linDimension(1).y1 = .y1: linDimension(1).y2 = Y
                    Case .y1 < .y0:             linDimension(1).y1 = .y0: linDimension(1).y2 = .y1 - 1
                    Case .y1 > .y0:             linDimension(1).y1 = .y0: linDimension(1).y2 = .y1 + 1
                End Select
                linDimension(1).x1 = X: linDimension(1).x2 = X
                linDimension(2).x2 = X: linDimension(2).y2 = .y1
                If .y2 = 0 Then
                    .y2 = shpDimension.Width
                    shpDimension.Width = shpDimension.Height
                    shpDimension.Height = .y2
                    .y2 = 1
                End If
                shpDimension.Move X - .x2 - 2, Y - .x2
            Else                                                'horizontale Bemaßung
                linDimension(0).x2 = .x0: linDimension(0).y2 = Y
                Select Case True
                    Case X < .x0 And .x1 > .x0:   linDimension(1).x1 = X:   linDimension(1).x2 = .x1 + 1
                    Case X > .x1 And .x1 > .x0:   linDimension(1).x1 = .x0: linDimension(1).x2 = X + .x2 + 10
                    Case X < .x1 And .x1 < .x0:   linDimension(1).x1 = X:   linDimension(1).x2 = .x0 + 1
                    Case X > .x0 And .x1 < .x0:   linDimension(1).x1 = .x1: linDimension(1).x2 = X + .x2 + 10
                    Case .x1 > .x0:               linDimension(1).x1 = .x0: linDimension(1).x2 = .x1 + 1
                    Case .x1 < .x0:               linDimension(1).x1 = .x0: linDimension(1).x2 = .x1 - 1
                End Select
                linDimension(1).y1 = Y:   linDimension(1).y2 = Y
                linDimension(2).x2 = .x1: linDimension(2).y2 = Y
                If .y2 = 1 Then
                    .y2 = shpDimension.Width
                    shpDimension.Width = shpDimension.Height
                    shpDimension.Height = .y2
                    .y2 = 0
                End If
                shpDimension.Move X, Y - .x2 - 2
            End If
            SBar.Coordinates X + 1, Y + 1
            Exit Sub
        End If
        
        
        If Button = vbLeftButton Then
            If .DrawMode = tbFreehand Or .DrawMode = tbMarker Then 'Punkt oder Marker
                If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) And mWorkControl.y0 <> 0 Then Y = mWorkControl.y0
                picImage.PSet (X, Y), SBar.ForeColor
                SBar.Coordinates X + 1, Y + 1
            ElseIf .DrawMode = tbLine Then  'Linie
                If .x1 <> X Or .y1 <> Y Then
                    .x2 = .x0: .y2 = .y0
                    picImage.Line (.x1, .y1)-(.x2, .y2)
                    If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then
                        If Abs(.x1 - X) > Abs(.y1 - Y) Then
                            .x2 = X: .y2 = .y1
                        Else
                            .x2 = .x1: .y2 = Y
                        End If
                    Else
                        .x2 = X: .y2 = Y
                    End If
                    picImage.Line (.x1, .y1)-(.x2, .y2)
                End If
                .x0 = .x2: .y0 = .y2
                SBar.Coordinates X + 1, Y + 1
            ElseIf .DrawMode = tbRectangle Or .DrawMode = tbObfus Or .DrawMode = tbCrop Or .DrawMode = tbTear Then   'Rechteck oder Ausschneiden
                If .x1 <> X Or .y1 <> Y Then
                    .x2 = .x0: .y2 = .y0
                    picImage.Line (.x1, .y1)-(.x2, .y2), , B
                    .x2 = X: .y2 = Y
                    picImage.Line (.x1, .y1)-(.x2, .y2), , B
                    .x0 = .x2: .y0 = .y2
                End If
                SBar.Coordinates X + 1, Y + 1, Abs(.x2 - .x1), Abs(.y2 - .y1)
            ElseIf .DrawMode = tbCyrcle Then  'Kreis
                If .x1 <> X Or .y1 <> Y Then
                    .x2 = .x0: .y2 = .y0
                    If Abs(.x2 - .x1) > (SBar.Line + 1) Then picImage.Circle (.x1, .y1), Abs(.x2 - .x1)
                    .x2 = X: .y2 = Y
                    If Abs(.x2 - .x1) > (SBar.Line + 1) Then picImage.Circle (.x1, .y1), Abs(.x2 - .x1)
                    .x0 = .x2: .y0 = .y2
                End If
                SBar.Coordinates X + 1, Y + 1
            End If
        Else
            SBar.Coordinates X + 1, Y + 1
        End If
    End With
    UpdateArrowLegendPreview
End Sub

Private Sub picImage_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    With mWorkControl
        If Button = vbLeftButton Then
            On Error GoTo picImage_MouseUp_Error
            Select Case Abs(mWorkControl.DrawMode)
                Case tbFreehand:   DrawFreehand X, Y, ActionEnd
                Case tbLine:       DrawLine X, Y, ActionEnd
                Case tbRectangle:  DrawRectangle X, Y, ActionEnd
                Case tbCyrcle:     DrawCyrcle X, Y, ActionEnd
                Case tbMarker:     DrawMarker X, Y, ActionEnd
                Case tbObfus:      DrawObfus X, Y, ActionEnd
                Case tbDimension:  Exit Sub
                Case tbCrop, tbTear
                    With mWorkControl
                        If .DrawMode = 0 Then Exit Sub
                        .x2 = .x0: .y2 = .y0
                    End With
                    Call CropOrTearImage
            End Select
            .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
            TBar.Enabled(tbUndo) = mUndoStack.CanUndo
            TBar.Enabled(tbRedo) = mUndoStack.CanRedo
        
        ElseIf Button = vbRightButton And Abs(.DrawMode) = tbDimension Then     'Abbruch Bemaßung
            .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
            linDimension(0).Visible = False: linDimension(1).Visible = False: linDimension(2).Visible = False: shpDimension.Visible = False
        
        End If
    End With
Exit Sub

picImage_MouseUp_Error:
Screen.MousePointer = vbDefault
MsgBox "Fehler: " & Err.Number & vbCrLf & _
 "Beschreibung: " & Err.Description & vbCrLf & _
 "Quelle: frmImage.picImage_MouseUp." & Erl & vbCrLf & Err.Source, _
 vbCritical
End Sub

Private Sub picPaste_KeyDown(KeyCode As Integer, Shift As Integer)
Dim tCursorPos As POINTAPI
    On Error GoTo Form_KeyDown_Error
    With picPaste
        Select Case KeyCode
            Case vbKeyLeft:     .Left = .Left - LTwipsPerPixelX
            Case vbKeyRight:    .Left = .Left + LTwipsPerPixelX
            Case vbKeyUp:       .Top = .Top - LTwipsPerPixelY
            Case vbKeyDown:     .Top = .Top + LTwipsPerPixelY
            Case vbKeyEscape, vbKeyDelete, vbKeyBack
                .Visible = False
                 Set .Picture = Nothing
                .ScaleMode = vbTwips
                .Width = 1
                .Height = 1
                TBar.Selected = tbPointer
                Set mPasteOrigPic = Nothing
            Case vbKeyReturn, vbKeySpace
                TBar_Click tbPointer, True
        End Select
    End With
    If MagGlass.Visible Then
        DoEvents
        GetCursorPos tCursorPos
        MagGlass.PrintMagGlass tCursorPos
    End If
    Call Form_Resize
Exit Sub

Form_KeyDown_Error:
Screen.MousePointer = vbDefault
MsgBox "Fehler: " & Err.Number & vbCrLf & _
 "Beschreibung: " & Err.Description & vbCrLf & _
 "Quelle: frmImage.Form_KeyDown." & Erl & vbCrLf & Err.Source, _
 vbCritical
    
End Sub


Private Sub picPaste_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim isCrop As Boolean
    
    If Button <> vbRightButton And TBar.Selected = tbPaste Then
        mPasteHandle = GetPasteHandle(X, Y)
        ' Ohne Umschalttaste = Beschneiden (Default); mit Umschalttaste = Skalieren
        isCrop = Not CBool(Shift And vbShiftMask)
        
        ' Wenn zwischen Beschneiden (ohne Shift) und Skalieren (mit Shift) gewechselt wird,
        ' aktuellen Zustand OHNE Auswahlrahmen als neue Arbeitsbasis einfrieren
        If mPasteHandle <> phMove And (isCrop <> mPasteLastWasCrop) Then
            If Not mPasteOrigPic Is Nothing And picPaste.ScaleWidth > 0 And picPaste.ScaleHeight > 0 Then
                With picPaste
                    Set .Picture = Nothing
                    .Cls
                    modGdiPlus.DrawPicturePart mPasteOrigPic, .hDC, .ScaleWidth, .ScaleHeight, _
                                            mPasteCropRect.Left, mPasteCropRect.Top, _
                                            mPasteCropRect.Right, mPasteCropRect.Bottom
                    Set .Picture = .image
                End With
                Set mPasteOrigPic = modGdiPlus.CopyStdPicture(picPaste.image)
                With mPasteCropRect
                    .Left = 0
                    .Top = 0
                    .Right = picPaste.ScaleWidth
                    .Bottom = picPaste.ScaleHeight
                End With
                modGdiPlus.DrawSelectionFrame picPaste
            End If
            mPasteLastWasCrop = isCrop
        End If
        
        With mWorkControl
            .DrawMode = tbPaste
            .x0 = X * LTwipsPerPixelX
            .y0 = Y * LTwipsPerPixelY
        End With
        With mPasteStartRect
            .Left = picPaste.Left
            .Top = picPaste.Top
            .Right = picPaste.Width
            .Bottom = picPaste.Height
        End With
        mPasteStartCrop = mPasteCropRect
    End If
End Sub

Private Sub picPaste_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim dx As Long, dy As Long
    Dim newL As Long, newT As Long, newW As Long, newH As Long
    Dim minW As Long, minH As Long
    Dim isShift As Boolean, isCtrl As Boolean
    Dim ratio As Double
    
    If TBar.Selected <> tbPaste Then Exit Sub
    
    isShift = CBool(Shift And vbShiftMask)
    isCtrl = CBool(Shift And vbCtrlMask)
    
    ' Keine Maustaste gedrückt -> Cursor je nach Rand/Ecke anpassen
    If Button = 0 Then
        Select Case GetPasteHandle(X, Y)
            Case phTopLeft, phBottomRight:
                If isShift Then
                    picPaste.MousePointer = vbSizeNWSE
                Else
                    picPaste.MousePointer = vbCustom
                    picPaste.MouseIcon = curPointer(20).Picture
                End If
            Case phTopRight, phBottomLeft:
                If isShift Then
                    picPaste.MousePointer = vbSizeNESW
                Else
                    picPaste.MousePointer = vbCustom
                    picPaste.MouseIcon = curPointer(18).Picture
                End If
            Case phLeft, phRight
                If isShift Then
                    picPaste.MousePointer = vbSizeWE
                Else
                    picPaste.MousePointer = vbCustom
                    picPaste.MouseIcon = curPointer(8).Picture
                End If
            Case phTop, phBottom
                If isShift Then
                    picPaste.MousePointer = vbSizeNS
                Else
                    picPaste.MousePointer = vbCustom
                    picPaste.MouseIcon = curPointer(13).Picture
                End If
            Case Else
                picPaste.MousePointer = vbSizeAll
        End Select
        Exit Sub
    End If
    
    If (Button <> vbLeftButton And Button <> vbMiddleButton) Or mWorkControl.DrawMode <> tbPaste Then Exit Sub
    
    ' Maus-Delta in Twips
    dx = (X * LTwipsPerPixelX) - mWorkControl.x0
    dy = (Y * LTwipsPerPixelY) - mWorkControl.y0
    
    ' Verschieben
    If mPasteHandle = phMove Then
        newL = picPaste.Left + dx
        newT = picPaste.Top + dy
        picPaste.Move newL, newT
        SBar.Coordinates (newL + hScrl.Value) \ LTwipsPerPixelX, (newT + vScrl.Value) \ LTwipsPerPixelY
        Form_Resize
        Exit Sub
    End If
    
    ' Beschneiden oder Skalieren (Minimum 10 Pixel)
    minW = 10 * LTwipsPerPixelX
    minH = 10 * LTwipsPerPixelY

    
    newL = picPaste.Left
    newT = picPaste.Top
    newW = picPaste.Width
    newH = picPaste.Height
    
    ' Horizontale Kanten berechnen
    Select Case mPasteHandle
        Case phLeft, phTopLeft, phBottomLeft
            newL = picPaste.Left + dx
            newW = picPaste.Width - dx
            If newW < minW Then
                newL = newL - (minW - newW)
                newW = minW
            End If
        Case phRight, phTopRight, phBottomRight
            newW = X * LTwipsPerPixelX
            If newW < minW Then newW = minW
    End Select
    
    ' Vertikale Kanten berechnen
    Select Case mPasteHandle
        Case phTop, phTopLeft, phTopRight
            newT = picPaste.Top + dy
            newH = picPaste.Height - dy
            If newH < minH Then
                newT = newT - (minH - newH)
                newH = minH
            End If
        Case phBottom, phBottomLeft, phBottomRight
            newH = Y * LTwipsPerPixelY
            If newH < minH Then newH = minH
    End Select
    
    If Not isShift Then
        ' === BESCHNEIDEN (Crop - Standard ohne Umschalttaste) ===
        Dim origW As Long, origH As Long
        Dim dLeftPx As Long, dTopPx As Long, dRightPx As Long, dBottomPx As Long
        
        origW = scaleX(mPasteOrigPic.Width, vbHimetric, vbPixels)
        origH = scaleY(mPasteOrigPic.Height, vbHimetric, vbPixels)
        
        ' Begrenzung: beim Beschneiden darf nicht über das Original hinaus vergrößert werden
        dLeftPx = (newL - picPaste.Left) \ LTwipsPerPixelX
        dTopPx = (newT - picPaste.Top) \ LTwipsPerPixelY
        dRightPx = ((picPaste.Left + picPaste.Width) - (newL + newW)) \ LTwipsPerPixelX
        dBottomPx = ((picPaste.Top + picPaste.Height) - (newT + newH)) \ LTwipsPerPixelY
        
        If mPasteCropRect.Left + dLeftPx < 0 Then
            dLeftPx = -mPasteCropRect.Left
            newL = picPaste.Left + (dLeftPx * LTwipsPerPixelX)
            newW = (picPaste.Left + picPaste.Width) - newL
        End If
        If mPasteCropRect.Top + dTopPx < 0 Then
            dTopPx = -mPasteCropRect.Top
            newT = picPaste.Top + (dTopPx * LTwipsPerPixelY)
            newH = (picPaste.Top + picPaste.Height) - newT
        End If
        If mPasteCropRect.Left + mPasteCropRect.Right - dRightPx > origW Then
            dRightPx = (mPasteCropRect.Left + mPasteCropRect.Right) - origW
            newW = ((origW - mPasteCropRect.Left) - dRightPx) * LTwipsPerPixelX
        End If
        If mPasteCropRect.Top + mPasteCropRect.Bottom - dBottomPx > origH Then
            dBottomPx = (mPasteCropRect.Top + mPasteCropRect.Bottom) - origH
            newH = ((origH - mPasteCropRect.Top) - dBottomPx) * LTwipsPerPixelY
        End If
        
        mPasteCropRect.Left = mPasteCropRect.Left + dLeftPx
        mPasteCropRect.Top = mPasteCropRect.Top + dTopPx
        mPasteCropRect.Right = newW \ LTwipsPerPixelX
        mPasteCropRect.Bottom = newH \ LTwipsPerPixelY
    Else
        ' === SKALIEREN (mit Umschalttaste; proportional wenn zusätzlich Strg gedrückt ist) ===
        If isCtrl Then
            ratio = CDbl(mPasteCropRect.Right) / CDbl(mPasteCropRect.Bottom)
            
            Select Case mPasteHandle
                Case phLeft, phRight
                    ' Breite gibt den Ton an -> Höhe proportional anpassen
                    newH = CLng((newW / LTwipsPerPixelX) / ratio) * LTwipsPerPixelY
                    If newH < minH Then
                        newH = minH
                        newW = CLng((newH / LTwipsPerPixelY) * ratio) * LTwipsPerPixelX
                        If mPasteHandle = phLeft Then newL = (picPaste.Left + picPaste.Width) - newW
                    End If
                Case phTop, phBottom
                    ' Höhe gibt den Ton an -> Breite proportional anpassen
                    newW = CLng((newH / LTwipsPerPixelY) * ratio) * LTwipsPerPixelX
                    If newW < minW Then
                        newW = minW
                        newH = CLng((newW / LTwipsPerPixelX) / ratio) * LTwipsPerPixelY
                        If mPasteHandle = phTop Then newT = (picPaste.Top + picPaste.Height) - newH
                    End If
                Case Else
                    ' Ecken: größere Achse bestimmt das Seitenverhältnis
                    If (newW / LTwipsPerPixelX) / ratio > (newH / LTwipsPerPixelY) Then
                        newH = CLng((newW / LTwipsPerPixelX) / ratio) * LTwipsPerPixelY
                        If mPasteHandle = phTopLeft Or mPasteHandle = phTopRight Then
                            newT = (picPaste.Top + picPaste.Height) - newH
                        End If
                    Else
                        newW = CLng((newH / LTwipsPerPixelY) * ratio) * LTwipsPerPixelX
                        If mPasteHandle = phTopLeft Or mPasteHandle = phBottomLeft Then
                            newL = (picPaste.Left + picPaste.Width) - newW
                        End If
                    End If
            End Select
        End If
    End If
    
    ' Neue Größe anwenden und mit GDI+ neu zeichnen
    picPaste.Move newL, newT, newW, newH
    RenderPastePreview
    SBar.Coordinates (newL + hScrl.Value) \ LTwipsPerPixelX, (newT + vScrl.Value) \ LTwipsPerPixelY, newW \ LTwipsPerPixelX, newH \ LTwipsPerPixelY
End Sub

Private Sub picPaste_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button <> vbRightButton Then
        If mWorkControl.DrawMode = tbPaste Then
            mWorkControl.DrawMode = 0
            mPasteHandle = phNone
            Form_Resize
        End If
    End If
End Sub


Private Sub picViewport_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton Then
        If TBar.Selected = tbPaste Then FixPaste
    End If
End Sub

Private Sub picViewport_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Not mArrowLegend Is Nothing Then mArrowLegend.HideOverlay
End Sub


Private Sub SBar_ChangeScaleMode()
    On Error Resume Next
    PaintGrading
End Sub

Private Sub SBar_Click(Button As sbButtons)
Dim isMagGlass As Boolean
    On Error GoTo SBar_Click_Error
    Select Case Button
        Case sbLine0, sbLine1, sbLine2, sbLine3
            picImage.DrawWidth = (SBar.Line * 2) + 2
            SaveSetting App.Title, "Editor", "LineWidth", SBar.Line
            Call ResetCursor
            UpdateArrowLegendPreview
            Call SyncFontAndColor
        Case sbForeColor
            SaveSetting App.Title, "Editor", "ForeColor", SBar.ForeColor
            linDimension(0).BorderColor = SBar.ForeColor
            linDimension(1).BorderColor = SBar.ForeColor
            linDimension(2).BorderColor = SBar.ForeColor
            shpDimension.BorderColor = SBar.ForeColor
            ResetCursor
            UpdateArrowLegendPreview
            Call SyncFontAndColor
        Case sbBackColor
            SaveSetting App.Title, "Editor", "BackColor", SBar.backColor
            UpdateArrowLegendPreview
            SyncFontAndColor
        Case sbFill0, sbFill1, sbFill2
            SaveSetting App.Title, "Editor", "Fill", SBar.Fill
            UpdateArrowLegendPreview
            SyncFontAndColor
        Case sbPicker
            If MagGlass.Visible Then
                isMagGlass = True
                MagGlass.Visible = False
            End If
            Set MagColor = New frmMagColor
            Set MagColor.PicColorTarget = SBar.GetPickerColor
            MagColor.Show vbModal, Me
            SBar.GetPickerColor reset:=True
            Unload MagColor
            If MagColor.PipColor <> &H1000000 Then
                If MagColor.PipColor > 0 Then
                    SBar.ForeColor = MagColor.PipColor
                    CopyRGB MagColor.PipColor, False
                Else
                    SBar.backColor = MagColor.PipColor * -1
                    CopyRGB MagColor.PipColor
                End If
                SyncFontAndColor
            End If
            Set MagColor = Nothing
            UpdateArrowLegendPreview
        Case sbPalette
           SaveSetting App.Title, "Editor", "Palette", SBar.Palette
    End Select
    
SBar_Click_Resume:
    On Error Resume Next
    If isMagGlass Then
        MagGlass.Visible = True
    End If
    If Me.Visible Then picImage.SetFocus
    Exit Sub
    
SBar_Click_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
     "Beschreibung: " & Err.Description & vbCrLf & _
     "Quelle: frmImage.SBar_Click." & Erl & vbCrLf & Err.Source, _
     vbCritical
     Resume SBar_Click_Resume
End Sub


Private Sub TBar_Change(ByVal NewValue As tbButtons, ByVal OldValue As tbButtons, cancel As Boolean)
    On Error GoTo TBar_Change_Error
    tLegendTrack.Enabled = False
    UpdateArrowLegendPreview
    With mWorkControl
        Select Case OldValue
            Case tbPaste:  If picPaste.Visible Then FixPaste
            Case tbText:   If TxtEditBox.Visible Then DrawText
            Case tbDimension
                
                If Abs(.DrawMode) = tbDimension Then  'Abbruch Bemaßung
                    linDimension(0).Visible = False: linDimension(1).Visible = False: linDimension(2).Visible = False: shpDimension.Visible = False
                End If
                
        End Select
        .x0 = 0: .y0 = 0: .x1 = 0: .y1 = 0: .x2 = 0: .y2 = 0: .DrawMode = 0
    End With
    Select Case True
        Case NewValue = tbPaste
            Dim pClip As StdPicture
            If Clipboard.GetFormat(vbCFBitmap) Then
                Set pClip = Clipboard.GetData(vbCFBitmap)
            ElseIf Clipboard.GetFormat(vbCFDIB) Then
                Set pClip = Clipboard.GetData(vbCFDIB)
            Else
                MsgBox "Keine gültigen Bilddaten in der Zwischenablage gefunden.", vbInformation, "Einfügen"
                cancel = True
                TBar.Selected = tbPointer
                Call ResetCursor(NewValue)
                Exit Sub
            End If
            InitPasteBox pClip
            TBar.Enabled(tbUndo) = True
            TBar.Enabled(tbRedo) = False
            With picPaste
                .MousePointer = vbSizeAll
                .Move 0, 0
                .Visible = True
                .SetFocus
            End With
        Case NewValue = tbLegend Or TBar.SelectedEx = tbLegend
            If mArrowLegend Is Nothing Then Set mArrowLegend = New frmArrowLegend
            tLegendTrack.Enabled = True
            SBar.Legend = True
        Case NewValue = tbTear
            cancel = False
    End Select
    SBar.Legend = NewValue = tbLegend Or TBar.SelectedEx = tbLegend
    If Not cancel Then Call ResetCursor(NewValue)
    picImage.SetFocus
    Exit Sub
    
TBar_Change_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
     "Beschreibung: " & Err.Description & vbCrLf & _
     "Quelle: frmImage.TBar_Change." & Erl & vbCrLf & Err.Source, _
     vbCritical
End Sub


Private Sub TBar_Click(ByVal Value As tbButtons, ByVal X As Long)
Dim w As Long, h As Long
Dim isRetry As Boolean
Dim p As StdPicture
Dim stackLgndChar As String

    On Error GoTo TBar_Click_Error
    Select Case Value
        Case tbMenu
            If TBar.Selected = tbPaste And picPaste.Visible Then FixPaste
        Case tbCopy
            If TBar.Selected = tbPaste And picPaste.Visible Then FixPaste
Retry_Copy:
            On Error Resume Next
            Clipboard.Clear
            Clipboard.SetData picImage.image, vbCFDIB
            If Err Then
                Err.Clear
                On Error GoTo TBar_Click_Error
                Sleep 500
                Clipboard.Clear
                Clipboard.SetData picImage.image, vbCFDIB
            End If
            If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then Unload Me
        Case tbMagGlass
            Menu.ToggleMagGlass
        Case tbLineal
            If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then
                mGradingVisible = Not mGradingVisible
                Call PaintGrading
                SaveSetting App.Title, "Editor", "Grading", Abs(mGradingVisible)
            Else
                Ruler.Visible = Not Ruler.Visible
            End If
        Case tbNew
            Set Capture = New frmCapture
            If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then
                If TBar.Selected = tbPaste And picPaste.Visible Then FixPaste
                Capture.Show vbModeless, Me
            Else
                Capture.Move Me.Left, Me.Top, picImage.Width, picImage.Height
                Capture.Show
                Unload Me
            End If
        Case tbScale
            If TBar.Selected = tbPaste And picPaste.Visible Then FixPaste
            Call Shrink
        Case tbExtend
            Call Extend
        Case tbFont
            Call TextStyle
            UpdateArrowLegendPreview
        Case tbUndo
            If TBar.Selected = tbPaste And picPaste.Visible Then
                picPaste.Visible = False
                Set picPaste.Picture = Nothing
                TBar.Enabled(tbUndo) = mUndoStack.CanUndo
                TBar.Enabled(tbRedo) = mUndoStack.CanRedo
                TBar.Selected = tbPointer
                Set mPasteOrigPic = Nothing
                Exit Sub
            End If
            If TxtEditBox.Visible Then
                If SendMessage(TxtEditBox.hwnd, EM_CANUNDO, 0&, 0&) <> 0& Then
                    Call SendMessage(TxtEditBox.hwnd, EM_UNDO, 0&, 0&)
                    Call SendMessage(TxtEditBox.hwnd, EM_EMPTYUNDOBUFFER, 0&, 0&)
                    TBar.Enabled(tbUndo) = SendMessage(TxtEditBox.hwnd, EM_CANUNDO, 0&, 0&) <> 0& Or mUndoStack.CanUndo
                    Exit Sub
                End If
            End If
            If mUndoStack.CanUndo Then
                If mUndoStack.GetUndo(p, stackLgndChar) Then
                    w = scaleX(p.Width, vbHimetric, vbTwips)
                    h = scaleY(p.Height, vbHimetric, vbTwips)
                    If picImage.Width <> w Or h <> picImage.Height Then
                        picImage.Move 0, 0, w, h 'WW6.6
                        Call PaintGrading
                    End If
                    Set picImage.Picture = p
                    TBar.Enabled(tbRedo) = True
                End If
                TBar.Enabled(tbUndo) = mUndoStack.CanUndo
                If Len(stackLgndChar) Then SBar.legendText = stackLgndChar
            End If
        Case tbRedo
            If mUndoStack.CanRedo Then
                If mUndoStack.GetRedo(p, stackLgndChar) Then
                    w = scaleX(p.Width, vbHimetric, vbTwips)
                    h = scaleY(p.Height, vbHimetric, vbTwips)
                    If picImage.Width <> w Or h <> picImage.Height Then
                        picImage.Move 0, 0, w, h 'WW6.6
                        Call PaintGrading
                    End If
                    Set picImage.Picture = p
                    TBar.Enabled(tbUndo) = True
                    TBar.Enabled(tbRedo) = mUndoStack.CanRedo
                    If Len(stackLgndChar) Then SBar.legendText = stackLgndChar
                End If
            End If
        Case tbArrow
            If TBar.Selected = tbPaste And picPaste.Visible Then FixPaste
            PopupMenu Menu.MArrow, vbPopupMenuLeftAlign, X * LTwipsPerPixelX, TBar.Height

        Case -1 'Test-Grafik einfügen
            If App.LogMode = 0 Then
                If TBar.Selected = tbPaste And picPaste.Visible Then
                    picPaste.Visible = False
                    Set picPaste.Picture = Nothing
                End If
                If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then
                    CreateTestImage 0, True
                ElseIf CBool(GetAsyncKeyState(vbKeyControl) And KEY_PRESSED) Then
                    CreateTestImage 1, False
                End If
            End If
    End Select

Exit Sub
 
TBar_Click_Error:
 Screen.MousePointer = vbDefault
 If Err = 521 And Value = tbCopy And Not isRetry Then
    If MsgBox("Fehler: " & Err.Number & vbCrLf & Err.Description, vbInformation Or vbRetryCancel) = vbRetry Then
        isRetry = True
        Resume Retry_Copy
    End If
Else
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
     "Beschreibung: " & Err.Description & vbCrLf & _
     "Quelle: frmImage.TBar_Click." & Erl & vbCrLf & Err.Source, _
     vbCritical
End If
End Sub


Private Sub TBar_MenuClick(Name As String, Caption As String, Index As Integer, Checked As Boolean)
Dim Filter As String, InitialDir As String, Extension As String, FileName As String
Dim Flags As Long
Dim i As Integer
Dim isPaste As Boolean, isSave As Boolean
Dim Picture As StdPicture
Dim faktorSW As Single, faktorSH As Single

    On Error GoTo TBar_MenuClick_Error
    If Name = "mnuFileOpen" Then
        InitialDir = GetSetting(App.Title, "Editor", "FileDir", "C:\")
        Extension = GetSetting(App.Title, "Editor", "Extension", "*.png")
    ElseIf Name = "mnuFilePaste" Then
        isPaste = True
        InitialDir = GetSetting(App.Title, "Editor", "PasteDir", "C:\")
        Extension = GetSetting(App.Title, "Editor", "Extension", "*.png")
    ElseIf Name = "mnuFileSave" Then
        isSave = True
        Flags = OFN_HIDEREADONLY Or OFN_PATHMUSTEXIST Or OFN_EXTENSIONDIFFERENT
        InitialDir = GetSetting(App.Title, "Editor", "FileDir", "C:\")
        Extension = GetSetting(App.Title, "Editor", "Extension", "*.png")
        Filter = "JPG (*.jpg)" & Chr$(0) & "*.jpg" & Chr$(0) & _
                 "BMP (*.bmp)" & Chr$(0) & "*.bmp" & Chr$(0) & _
                 "GIF (*.gif)" & Chr$(0) & "*.gif" & Chr$(0) & _
                 "PNG (*.png)" & Chr$(0) & "*.png" & Chr$(0) & Chr$(0)
        FileName = modMain.ShowSaveFileDlg(Filter, Flags, Me.hwnd, FileName, InitialDir, Extension)
    ElseIf Name = "mruFile" Then
        FileName = Caption
    ElseIf Name = "mruPaste" Then
        isPaste = True
        FileName = Caption
    ElseIf Name = "mnuBorder" Then
        MakeBorder Index
    ElseIf Name = "mnuReset" Then
        Dim fReset As frmReset
        Set fReset = New frmReset
        fReset.Show vbModal, Me
    ElseIf Name = "mnuRecive" Then
        Dim fRecive As frmRecive
        Set fRecive = New frmRecive
        Load fRecive
        If fRecive.GetPicture(Picture, Me) Then
            InitPasteBox Picture
            TBar.Selected = tbPaste
        End If
        
    ElseIf Name = "mnuPrint" Then
        'modPrint.PrintPictureBoxApi Me.hwnd, picImage, "Pixel-Lineal Ausdruck"
        modPrint.ShowPrintPreview Me, picImage, "Pixel-Lineal Ausdruck"
    End If
    
    '====File-Aktionen===
    If Name = "mnuFileOpen" Or Name = "mnuFilePaste" Then
        Flags = modMain.OFN_FILEMUSTEXIST Or modMain.OFN_PATHMUSTEXIST Or modMain.OFN_EXPLORER Or OFN_EXTENSIONDIFFERENT
        Filter = "Alle Bilddateien" & Chr$(0) & "*.jpg;*.jpe;*.jfif;*.gif;*.png;*.jpeg;*.bmp;*.tif;*.tiff;*.ico" & Chr$(0) & _
                "JPG (*.jpg)" & Chr$(0) & "*.jpg" & Chr$(0) & _
                "JPE (*.jpe)" & Chr$(0) & "*.jpe" & Chr$(0) & _
                "JFIF (*.jfif)" & Chr$(0) & "*.jfif" & Chr$(0) & _
                "GIF (*.gif)" & Chr$(0) & "*.gif" & Chr$(0) & _
                "PNG (*.png)" & Chr$(0) & "*.png" & Chr$(0) & _
                "JPEG (*.jpeg)" & Chr$(0) & "*.jepg" & Chr$(0) & _
                "BMP (*.bmp)" & Chr$(0) & "*.bmp" & Chr$(0) & _
                "TIF (*.tif)" & Chr$(0) & "*.tif" & Chr$(0) & _
                "TIFF (*.tiff)" & Chr$(0) & "*.tiff" & Chr$(0) & _
                "ICON (*.ico)" & Chr$(0) & "*.ico" & Chr$(0) & Chr$(0)
        FileName = Trim$(modMain.ShowOpenFileDlg(Filter, Flags, Me.hwnd, "Bild laden...", InitialDir))
    End If
    If Len(FileName) Then
        i = InStrRev(FileName, "\")
        If i > 0 Then
            InitialDir = Left$(FileName, i)
            Extension = LCase$(GetFileExtension(FileName))
            If isPaste Then
                SaveSetting App.Title, "Editor", "PasteDir", InitialDir
                SaveSetting App.Title, "Editor", "Extension", Extension
            Else
                SaveSetting App.Title, "Editor", "FileDir", InitialDir
                SaveSetting App.Title, "Editor", "Extension", Extension
            End If
        End If

        If isPaste Then
            Set Picture = modGdiPlus.OpenPicture(FileName)
            If Not Picture Is Nothing Then
                InitPasteBox Picture
                TBar.Selected = tbPaste
                Menu.UpdatePasteMru FileName
            End If
        ElseIf isSave Then
            picImage.Picture = picImage.image
            If modGdiPlus.SavePicture(picImage.image, FileName) Then
                mCurrentFileName = FileName
                Me.Caption = "Pixel-Lineal - " & mCurrentFileName
                Menu.UpdateFileMru FileName
            End If
        Else
            Set Picture = modGdiPlus.OpenPicture(FileName)
            If Not Picture Is Nothing Then
                picImage.Move 0, 0, scaleX(Picture.Width, vbHimetric, vbTwips), scaleX(Picture.Height, vbHimetric, vbTwips)
                Set picImage = Picture
            End If
            mCurrentFileName = FileName
            Me.Caption = "Pixel-Lineal - " & mCurrentFileName
            mUndoStack.CreateUndoStep modGdiPlus.CopyStdPicture(picImage.image)
            TBar.Enabled(tbUndo) = True: TBar.Enabled(tbRedo) = False
            Menu.UpdateFileMru FileName
            Call PaintGrading
        End If
    End If
    Exit Sub

TBar_MenuClick_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
     "Beschreibung: " & Err.Description & vbCrLf & _
     "Quelle: frmImage.TBar_MenuClick." & Erl & vbCrLf & Err.Source, _
     vbCritical
End Sub



Private Sub tLegendTrack_Timer()
    UpdateArrowLegendPreview
End Sub

Private Sub txtEditBox_Change()
    On Error GoTo txtEditBox_Change_Error
    With TxtEditBox
        If Not TBar.Enabled(tbUndo) Then
            TBar.Enabled(tbUndo) = Not (SendMessage(.hwnd, EM_CANUNDO, 0&, 0&) = 0&)
        End If
        UpdateTextBoxSize
    End With
    UpdateTextFramePos
    Exit Sub
    
txtEditBox_Change_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
     "Beschreibung: " & Err.Description & vbCrLf & _
     "Quelle: frmImage.txtEditBox_Change." & Erl & vbCrLf & Err.Source, _
     vbCritical
End Sub

Private Sub txtEditBox_KeyDown(KeyCode As Integer, Shift As Integer)
Dim txWidth As Long
    On Error GoTo txtEditBox_KeyDown_Error
    Select Case KeyCode
        Case vbKeyEscape
            TxtEditBox.Visible = False
            TxtEditBox.Text = ""
            shpTextFrame.Visible = False
            ResetCursor
        Case vbKeyReturn
            If (Shift And vbShiftMask) = 0 Then
                KeyCode = 0
                Call DrawText
            End If
    End Select
    Exit Sub
    
txtEditBox_KeyDown_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
     "Beschreibung: " & Err.Description & vbCrLf & _
     "Quelle: frmImage.txtEditBox_KeyDown." & Erl & vbCrLf & Err.Source, _
     vbCritical
End Sub

Private Sub txtEditBox_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbMiddleButton Then
        TxtEditBox.MousePointer = vbSizeAll
        With mWorkControl
            .DrawMode = tbText
            .x0 = X \ LTwipsPerPixelX
            .y0 = Y \ LTwipsPerPixelY
        End With
    End If
End Sub

Private Sub txtEditBox_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim xD&, yD&
    If Button = vbMiddleButton Then
        If mWorkControl.DrawMode = tbText Then
            xD = TxtEditBox.Left + ((X \ LTwipsPerPixelX) - mWorkControl.x0)
            yD = TxtEditBox.Top + ((Y \ LTwipsPerPixelY) - mWorkControl.y0)
            If xD < 0 Then xD = 0: If yD < 0 Then yD = 0
            TxtEditBox.Move xD, yD
            SBar.Coordinates CSng(xD), CSng(yD)
        End If
    End If
    UpdateTextFramePos
End Sub

Private Sub txtEditBox_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If mWorkControl.DrawMode = tbText Then
        mWorkControl.DrawMode = 0
        TxtEditBox.MousePointer = vbDefault
    End If
End Sub

Private Sub vScrl_Change()
    ApplyScrollPosition
End Sub

Private Sub vScrl_Scroll()
    ApplyScrollPosition
End Sub




