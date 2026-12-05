VERSION 5.00
Begin VB.Form frmArrowLegend 
   BorderStyle     =   0  'Kein
   Caption         =   "Form1"
   ClientHeight    =   2316
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3624
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   7.8
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "ArrowLegend.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2316
   ScaleWidth      =   3624
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows-Standard
End
Attribute VB_Name = "frmArrowLegend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ==============================================================================
' Modul:   frmArrowLegend
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

Private Const WS_EX_LAYERED As Long = &H80000
Private Const WS_EX_TRANSPARENT As Long = &H20&
Private Const WS_EX_NOACTIVATE As Long = &H8000000
Private Const GWL_EXSTYLE As Long = -20
Private Const ULW_ALPHA As Long = &H2
Private Const AC_SRC_OVER As Byte = &H0
Private Const AC_SRC_ALPHA As Byte = &H1
Private Const SW_SHOWNOACTIVATE As Long = 4
Private Const HWND_TOPMOST As Long = -1
Private Const SWP_NOACTIVATE As Long = &H10
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOSIZE As Long = &H1
Private Const PixelFormat32bppPARGB As Long = &HE200B ' Premultiplied ARGB für UpdateLayeredWindow!
Private Const SmoothingModeAntiAlias As Long = 4
Private Const TextRenderingHintAntiAliasGridFit As Long = 3
Private Const CANVAS_PX As Long = 48

Private Type SIZEAPI
    cx As Long
    cy As Long
End Type

Private Type POINTL
    X As Long
    Y As Long
End Type

Private Type BLENDFUNCTION
    BlendOp As Byte
    BlendFlags As Byte
    SourceConstantAlpha As Byte
    AlphaFormat As Byte
End Type

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" ( _
    ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
    ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function UpdateLayeredWindow Lib "user32" ( _
    ByVal hwnd As Long, ByVal hdcDst As Long, pptDst As POINTL, psize As SIZEAPI, _
    ByVal hdcSrc As Long, pptSrc As POINTL, ByVal crKey As Long, _
    pblend As BLENDFUNCTION, ByVal dwFlags As Long) As Long
Private Declare Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function SetWindowPos Lib "user32" ( _
    ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, _
    ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hDC As Long) As Long

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

Private Declare Function GdipCreateBitmapFromScan0 Lib "GdiPlus" ( _
    ByVal Width As Long, ByVal Height As Long, ByVal stride As Long, _
    ByVal PixelFormat As Long, ByVal scan0 As Long, bitmap As Long) As Long
Private Declare Function GdipGetImageGraphicsContext Lib "GdiPlus" ( _
    ByVal image As Long, graphics As Long) As Long
Private Declare Function GdipSetSmoothingMode Lib "GdiPlus" ( _
    ByVal graphics As Long, ByVal SmoothingMode As Long) As Long
Private Declare Function GdipSetTextRenderingHint Lib "GdiPlus" ( _
    ByVal graphics As Long, ByVal Mode As Long) As Long
Private Declare Function GdipGraphicsClear Lib "GdiPlus" ( _
    ByVal graphics As Long, ByVal color As Long) As Long
Private Declare Function GdipCreateHBITMAPFromBitmap Lib "GdiPlus" ( _
    ByVal bitmap As Long, hbmReturn As Long, ByVal background As Long) As Long
Private Declare Function GdipDeleteGraphics Lib "GdiPlus" (ByVal graphics As Long) As Long
Private Declare Function GdipDisposeImage Lib "GdiPlus" (ByVal image As Long) As Long

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Sub HideOverlay()
    If Me.Visible Then Me.Hide
End Sub


Public Sub UpdateOverlay(ByVal screenCenterX As Long, ByVal screenCenterY As Long, _
                         ByVal lineIdx As Long, ByVal FillMode As Long, _
                         ByVal ForeColor As Long, ByVal backColor As Long, _
                         ByVal legendText As String, ByVal fontColor As Long, _
                         ByVal fontName As String, ByVal fontBold As Boolean, _
                         ByVal fontItalic As Boolean, ByVal fontUnderline As Boolean, _
                         ByVal fontStrikeout As Boolean)
    Dim scrDC As Long, memDC As Long
    Dim bmp As Long, gfx As Long
    Dim hBmp As Long, oldBmp As Long
    Dim ptDst As POINTL, ptSrc As POINTL
    Dim sz As SIZEAPI
    Dim bf As BLENDFUNCTION

    ' Premultiplied 32-Bit-ARGB-Bitmap anlegen (erforderlich für UpdateLayeredWindow)
    If GdipCreateBitmapFromScan0(CANVAS_PX, CANVAS_PX, 0, PixelFormat32bppPARGB, 0, bmp) <> 0 Then Exit Sub
    If GdipGetImageGraphicsContext(bmp, gfx) <> 0 Then
        GdipDisposeImage bmp
        Exit Sub
    End If

    GdipSetSmoothingMode gfx, SmoothingModeAntiAlias
    GdipSetTextRenderingHint gfx, TextRenderingHintAntiAliasGridFit
    GdipGraphicsClear gfx, 0&

    ' Identischen Legendenkreis + Zeichen mittig (CANVAS_PX / 2) zeichnen
    modGdiPlus.DrawLegendOnGraphics gfx, CANVAS_PX / 2!, CANVAS_PX / 2!, _
                                    lineIdx, FillMode, ForeColor, backColor, _
                                    legendText, fontColor, fontName, fontBold, _
                                    fontItalic, fontUnderline, fontStrikeout

    GdipCreateHBITMAPFromBitmap bmp, hBmp, 0&
    GdipDeleteGraphics gfx
    GdipDisposeImage bmp
    If hBmp = 0 Then Exit Sub

    ' Per UpdateLayeredWindow ohne Fokusverlust auf den Bildschirm übertragen
    scrDC = GetDC(0&)
    memDC = CreateCompatibleDC(scrDC)
    oldBmp = SelectObject(memDC, hBmp)

    ptDst.X = screenCenterX - (CANVAS_PX \ 2)
    ptDst.Y = screenCenterY - (CANVAS_PX \ 2)
    ptSrc.X = 0
    ptSrc.Y = 0
    sz.cx = CANVAS_PX
    sz.cy = CANVAS_PX

    bf.BlendOp = AC_SRC_OVER
    bf.BlendFlags = 0
    bf.SourceConstantAlpha = 255
    bf.AlphaFormat = AC_SRC_ALPHA

    UpdateLayeredWindow Me.hwnd, scrDC, ptDst, sz, memDC, ptSrc, 0&, bf, ULW_ALPHA

    SelectObject memDC, oldBmp
    DeleteObject hBmp
    DeleteDC memDC
    ReleaseDC 0&, scrDC

    If Not Me.Visible Then
        ShowWindow Me.hwnd, SW_SHOWNOACTIVATE
        SetWindowPos Me.hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOACTIVATE
    End If
End Sub

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Sub Form_Load()
    Dim exStyle As Long

    exStyle = GetWindowLong(Me.hwnd, GWL_EXSTYLE)
    SetWindowLong Me.hwnd, GWL_EXSTYLE, exStyle Or WS_EX_LAYERED Or WS_EX_TRANSPARENT Or WS_EX_NOACTIVATE
End Sub

