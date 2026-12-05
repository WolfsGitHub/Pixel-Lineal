Attribute VB_Name = "modGdiPlus"
' ==============================================================================
' Modul:   modGdiPlus
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

' ==============================================================================
' Public Enumerationen
' ==============================================================================
Public Enum SEShapeConstants
    seShapeRectangle = vbShapeRectangle ' 0
    seShapeSquare = vbShapeSquare ' 1
    seShapeOval = vbShapeOval ' 2
    seShapeCircle = vbShapeCircle ' 3
    seShapeRoundedRectangle = vbShapeRoundedRectangle ' 4
    seShapeRoundedSquare = vbShapeRoundedSquare ' 5
    seShapeLine
    seShapePolygon
End Enum

' ==============================================================================
' Public Types
' ==============================================================================
Public Type ICONINFO
    fIcon As Long       ' 0 = Cursor, 1 = Icon
    xHotspot As Long    ' X-Koordinate der Klickspitze in Pixeln
    yHotspot As Long    ' Y-Koordinate der Klickspitze in Pixeln
    hbmMask As Long     ' Handle der 1-Bit-AND-Maske
    hbmColor As Long    ' Handle der 32-Bit-ARGB-Farbbitmap
End Type

Public Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

' ==============================================================================
' Public Variablen / Konstanten
' ==============================================================================
Public Const SmoothingModeAntiAlias As Long = &H4
Public Const SmoothingModeNone As Long = &H3
Public Const TextRenderingHintAntiAlias As Long = 4
Public Const TextRenderingHintAntiAliasGridFit As Long = 3
Public Const TextRenderingHintSingleBitPerPixelGridFit As Long = 1
Public Const TextRenderingHintSystemDefault As Long = 0
Public Const UnitPixel = 2

' ==============================================================================
' Public Deklarationen
' ==============================================================================
Public Declare Function CreateBitmap Lib "gdi32" ( _
    ByVal nWidth As Long, _
    ByVal nHeight As Long, _
    ByVal nPlanes As Long, _
    ByVal nBitCount As Long, _
    lpBits As Any) As Long
    
Public Declare Function CreateCompatibleDC Lib "gdi32" ( _
    ByVal hDC As Long) As Long
    
Public Declare Function CreateCompatibleBitmap Lib "gdi32" ( _
    ByVal hDC As Long, _
    ByVal nWidth As Long, _
    ByVal nHeight As Long) As Long

Public Declare Function CreateFont Lib "gdi32" Alias "CreateFontA" ( _
    ByVal h As Long, _
    ByVal w As Long, _
    ByVal e As Long, _
    ByVal O As Long, _
    ByVal w As Long, _
    ByVal i As Long, _
    ByVal u As Long, _
    ByVal s As Long, _
    ByVal c As Long, _
    ByVal OP As Long, _
    ByVal cp As Long, _
    ByVal Q As Long, _
    ByVal PAF As Long, _
    ByVal f As String) As Long

Public Declare Function CreateIconIndirect Lib "user32" ( _
    piconinfo As ICONINFO) As Long

Public Declare Function CreateSolidBrush Lib "gdi32" ( _
    ByVal crColor As Long) As Long

Public Declare Function DeleteDC Lib "gdi32" ( _
    ByVal hDC As Long) As Long
    
Public Declare Function DeleteObject Lib "gdi32" ( _
    ByVal hObject As Long) As Long

Public Declare Function DestroyIcon Lib "user32" ( _
    ByVal hIcon As Long) As Long

Public Declare Function GdipCreateFromHDC Lib "GdiPlus" ( _
    ByVal hDC As Long, _
    ByRef graphics As Long) As Long

Public Declare Function GdipDeleteGraphics Lib "GdiPlus" ( _
    ByVal graphics As Long) As Long

Public Declare Function GdipSetSmoothingMode Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal SmoothingMode As Long) As Long

Public Declare Function GdipSetTextRenderingHint Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal Mode As Long) As Long

Public Declare Function SelectObject Lib "gdi32" ( _
    ByVal hDC As Long, _
    ByVal hObject As Long) As Long

' [UNUSED] In diesem Modul nicht verwendet (externe Nutzung prüfen)
Public Declare Function TextOut Lib "gdi32" Alias "TextOutA" ( _
    ByVal hDC As Long, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal lpString As String, _
    ByVal nCount As Long) As Long

' ==============================================================================
' Private Types
' ==============================================================================
Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type EncoderParameter
    EncoderGUID As GUID
    NumberOfValues As Long
    Type As Long
    Value As Long
End Type

Private Type EncoderParameters
    count As Long
    Parameter(15) As EncoderParameter
End Type

Private Type GDIPlusStartupInput
    GdiPlusVersion As Long
    DebugEventCallback As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

Private Type ImageCodecInfo
    Clsid As GUID
    FormatID As GUID
    CodecNamePtr As Long
    DllNamePtr As Long
    FormatDescriptionPtr As Long
    FilenameExtensionPtr As Long
    MimeTypePtr As Long
    Flags As Long
    Version As Long
    SigCount As Long
    SigSize As Long
    SigPatternPtr As Long
    SigMaskPtr As Long
End Type

Private Type PICTDESC
    cbSizeOfStruct As Long
    picType As Long
    hgdiObj As Long
    hPalOrXYExt As Long
End Type

Private Type POINTF
    X As Single
    Y As Single
End Type

Private Type RECTF
    Left As Single
    Top As Single
    Width As Single
    Height As Single
End Type

' ==============================================================================
' 6. Private Variablen / Konstanten
' ==============================================================================
Private Const FontStyleBold As Long = 1
Private Const FontStyleItalic As Long = 2
Private Const FontStyleRegular As Long = 0
Private Const FontStyleStrikeout As Long = 8
Private Const FontStyleUnderline As Long = 4
Private Const PenAlignmentInset As Long = 1
Private Const PixelFormat32bppARGB As Long = &H26200A
Private Const StringAlignmentCenter As Long = 1
Private Const UnitPoint As Long = 3

Private mGdipToken As Long

    
' ==============================================================================
' 7. Private Deklarationen
' ==============================================================================
Private Declare Function CLSIDFromString Lib "ole32" ( _
    ByVal str As Long, _
    Id As GUID) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    Destination As Any, _
    Source As Any, _
    ByVal Length As Long)


Private Declare Function CreateRectRgn Lib "gdi32" ( _
    ByVal x1 As Long, _
    ByVal y1 As Long, _
    ByVal x2 As Long, _
    ByVal y2 As Long) As Long

Private Declare Function FillRect Lib "user32" ( _
    ByVal hDC As Long, _
    lpRect As RECT, _
    ByVal hBrush As Long) As Long

Private Declare Function GdipCreateBitmapFromFile Lib "GdiPlus" ( _
    ByVal FileName As Long, _
    ByRef bitmap As Long) As Long

Private Declare Function GdipCreateBitmapFromHBITMAP Lib "GdiPlus" ( _
    ByVal hbm As Long, _
    ByVal hPal As Long, _
    ByRef bitmap As Long) As Long

Private Declare Function GdipCreateBitmapFromScan0 Lib "GdiPlus" ( _
    ByVal Width As Long, _
    ByVal Height As Long, _
    ByVal stride As Long, _
    ByVal PixelFormat As Long, _
    ByVal scan0 As Long, _
    bitmap As Long) As Long

Private Declare Function GdipCreateFont Lib "GdiPlus" ( _
    ByVal fontFamily As Long, _
    ByVal emSize As Single, _
    ByVal Style As Long, _
    ByVal unit As Long, _
    Font As Long) As Long

Private Declare Function GdipCreateFontFamilyFromName Lib "GdiPlus" ( _
    ByVal Name As Long, _
    ByVal fontCollection As Long, _
    fontFamily As Long) As Long

Private Declare Function GdipCreateHBITMAPFromBitmap Lib "GdiPlus" ( _
    ByVal bitmap As Long, _
    ByRef hbmReturn As Long, _
    ByVal background As Long) As Long

Private Declare Function GdipCreatePen1 Lib "GdiPlus" ( _
    ByVal color As Long, _
    ByVal Width As Single, _
    ByVal unit As Long, _
    pen As Long) As Long

Private Declare Function GdipCreateSolidFill Lib "GdiPlus" ( _
    ByVal mColor As Long, _
    ByRef mBrush As Long) As Long

Private Declare Function GdipCreateStringFormat Lib "GdiPlus" ( _
    ByVal formatAttributes As Long, _
    ByVal language As Integer, _
    StringFormat As Long) As Long

Private Declare Function GdipDeleteBrush Lib "GdiPlus" ( _
    ByVal mBrush As Long) As Long

Private Declare Function GdipDeleteFont Lib "GdiPlus" ( _
    ByVal Font As Long) As Long

Private Declare Function GdipDeleteFontFamily Lib "GdiPlus" ( _
    ByVal fontFamily As Long) As Long

Private Declare Function GdipDeletePen Lib "GdiPlus" ( _
    ByVal mPen As Long) As Long

Private Declare Function GdipDeleteStringFormat Lib "GdiPlus" ( _
    ByVal StringFormat As Long) As Long

Private Declare Function GdipDisposeImage Lib "GdiPlus" ( _
    ByVal image As Long) As Long

Private Declare Function GdipDrawEllipse Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal pen As Long, _
    ByVal X As Single, _
    ByVal Y As Single, _
    ByVal Width As Single, _
    ByVal Height As Single) As Long

Private Declare Function GdipDrawEllipseI Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal pen As Long, _
    ByVal x1 As Long, _
    ByVal y1 As Long, _
    ByVal x2 As Long, _
    ByVal y2 As Long) As Long
    

Private Declare Function GdipDrawImageRectI Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal Img As Long, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal Width As Long, _
    ByVal Height As Long) As Long

Private Declare Function GdipDrawImageRectRectI Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal Img As Long, _
    ByVal dstX As Long, _
    ByVal dstY As Long, _
    ByVal dstWidth As Long, _
    ByVal dstHeight As Long, _
    ByVal srcX As Long, _
    ByVal srcY As Long, _
    ByVal srcWidth As Long, _
    ByVal srcHeight As Long, _
    ByVal srcUnit As Long, _
    Optional ByVal imageAttributes As Long = 0, _
    Optional ByVal callback As Long = 0, _
    Optional ByVal callbackData As Long = 0) As Long

Private Declare Function GdipDrawLine Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal pen As Long, _
    ByVal x1 As Single, _
    ByVal y1 As Single, _
    ByVal x2 As Single, _
    ByVal y2 As Single) As Long

Private Declare Function GdipDrawPolygon Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal pen As Long, _
    points As POINTF, _
    ByVal count As Long) As Long

Private Declare Function GdipDrawPolygonI Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal pen As Long, _
    ByRef pPoints As Any, _
    ByVal count As Long) As Long
    
Private Declare Function GdipDrawRectangleI Lib "GdiPlus" ( _
    ByVal graphics As Long, ByVal pen As Long, _
    ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long

Private Declare Function GdipDrawString Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal str As Long, _
    ByVal Length As Long, _
    ByVal Font As Long, _
    layoutRect As RECTF, _
    ByVal StringFormat As Long, _
    ByVal brush As Long) As Long

Private Declare Function GdipFillEllipse Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal brush As Long, _
    ByVal X As Single, _
    ByVal Y As Single, _
    ByVal Width As Single, _
    ByVal Height As Single) As Long

Private Declare Function GdipFillEllipseI Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal brush As Long, _
    ByVal x1 As Long, _
    ByVal y1 As Long, _
    ByVal x2 As Long, _
    ByVal y2 As Long) As Long

Private Declare Function GdipFillPolygon Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal brush As Long, _
    points As POINTF, _
    ByVal count As Long, _
    ByVal FillMode As Long) As Long

Private Declare Function GdipFillPolygonI Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal brush As Long, _
    ByRef points As Any, _
    ByVal count As Long, _
    ByVal FillMode As Long) As Long

Private Declare Function GdipGetImageEncoders Lib "GdiPlus" ( _
    ByVal numEncoders As Long, _
    ByVal Size As Long, _
    ByRef Encoders As Any) As Long

Private Declare Function GdipGetImageEncodersSize Lib "GdiPlus" ( _
    ByRef numEncoders As Long, _
    ByRef Size As Long) As Long

Private Declare Function GdipGetImageGraphicsContext Lib "GdiPlus" ( _
    ByVal image As Long, _
    graphics As Long) As Long

Private Declare Function GdipGraphicsClear Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal color As Long) As Long

Private Declare Function GdipImageRotateFlip Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal rfType As Long) As Long

Private Declare Function GdipSaveImageToFile Lib "GdiPlus" ( _
    ByVal image As Long, _
    ByVal FileName As Long, _
    ByRef clsidEncoder As GUID, _
    ByRef encoderParams As Any) As Long

Private Declare Function GdipSetInterpolationMode Lib "GdiPlus" ( _
    ByVal graphics As Long, _
    ByVal InterMode As Long) As Long
    
Private Declare Function GdipSetPenAlignment Lib "GdiPlus" ( _
    ByVal pen As Long, ByVal PenAlignment As Long) As Long

Private Declare Function GdipSetPenDashStyle Lib "GdiPlus" ( _
    ByVal pen As Long, _
    ByVal dStyle As Long) As Long

Private Declare Function GdipSetStringFormatAlign Lib "GdiPlus" ( _
    ByVal StringFormat As Long, _
    ByVal align As Long) As Long

Private Declare Function GdipSetStringFormatLineAlign Lib "GdiPlus" ( _
    ByVal StringFormat As Long, _
    ByVal align As Long) As Long

Private Declare Sub GdiplusShutdown Lib "GdiPlus" ( _
    ByVal token As Long)

Private Declare Function GdiplusStartup Lib "GdiPlus" ( _
    ByRef token As Long, _
    ByRef lpInput As GDIPlusStartupInput, _
    Optional ByRef lpOutput As Any) As Long

Private Declare Function GetClipRgn Lib "gdi32" ( _
    ByVal hDC As Long, _
    ByVal hRgn As Long) As Long

Private Declare Function GetDC Lib "user32" ( _
    ByVal hwnd As Long) As Long

Private Declare Function GetRgnBox Lib "gdi32" ( _
    ByVal hRgn As Long, _
    lpRect As RECT) As Long

Private Declare Function lstrcpyW Lib "kernel32" ( _
    lpString1 As Any, _
    lpString2 As Any) As Long

Private Declare Function lstrlenW Lib "kernel32" ( _
    lpString As Any) As Long

Private Declare Sub OleCreatePictureIndirect Lib "oleaut32.dll" ( _
    lpPictDesc As PICTDESC, _
    riid As GUID, _
    ByVal fOwn As Boolean, _
    lplpvObj As Object)

Private Declare Function ReleaseDC Lib "user32" ( _
    ByVal hwnd As Long, _
    ByVal hDC As Long) As Long

Private Declare Function SelectClipRgn Lib "gdi32" ( _
    ByVal hDC As Long, _
    ByVal hRgn As Long) As Long

Private Declare Function TranslateColor Lib "olepro32.dll" Alias "OleTranslateColor" ( _
    ByVal clr As OLE_COLOR, _
    ByVal palet As Long, _
    col As Long) As Long

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Function BlurPicture( _
    ByVal pic As StdPicture, _
    Optional sngRadius As Single = 2) As StdPicture

    Dim lBitmap As Long
    Dim hBitmap As Long

    If mGdipToken = 0 Then InitGDI
    If GdipCreateBitmapFromHBITMAP(pic.Handle, 0, lBitmap) = 0 Then
        mdBlurBitmap.BlurBitmap lBitmap, sngRadius
        If GdipCreateHBITMAPFromBitmap(lBitmap, hBitmap, 0) = 0 Then Set BlurPicture = HandleToPicture(hBitmap, vbPicTypeBitmap)
        If lBitmap <> 0 Then GdipDisposeImage lBitmap
    End If
End Function

Public Function CopyStdPicture( _
    ByVal pic As StdPicture, _
    Optional RotateFlip As Long) As StdPicture

    Dim lBitmap As Long
    Dim hBitmap As Long

    If mGdipToken = 0 Then InitGDI
    If GdipCreateBitmapFromHBITMAP(pic.Handle, 0, lBitmap) = 0 Then
        If RotateFlip Then GdipImageRotateFlip lBitmap, RotateFlip
        If GdipCreateHBITMAPFromBitmap(lBitmap, hBitmap, 0) = 0 Then Set CopyStdPicture = HandleToPicture(hBitmap, vbPicTypeBitmap)
        If lBitmap <> 0 Then GdipDisposeImage lBitmap
    End If
End Function

Public Function CreateArrowHBitmap( _
    ByVal widthPx As Long, _
    ByVal heightPx As Long, _
    ByVal arrowDir As Integer, _
    ByVal ForeColor As Long) As Long

    Dim bmp As Long, gfx As Long
    Dim hBrush As Long, hPen As Long
    Dim hBmp As Long
    Dim pts(6) As POINTF
    Dim mid As Single, scaleF As Single
    Dim headLen As Single, headHalfW As Single
    Dim shaftLen As Single, shaftHalfW As Single
    Dim argbFill As Long, argbBorder As Long
    Dim i As Long ' [UNUSED]

    If widthPx < 8 Or heightPx < 8 Then Exit Function

    ' 1. Transparente 32-Bit-ARGB-Bitmap anlegen
    If GdipCreateBitmapFromScan0(widthPx, heightPx, 0, PixelFormat32bppARGB, 0, bmp) <> 0 Then Exit Function
    If GdipGetImageGraphicsContext(bmp, gfx) <> 0 Then
        GdipDisposeImage bmp
        Exit Function
    End If

    GdipSetSmoothingMode gfx, SmoothingModeAntiAlias
    GdipGraphicsClear gfx, 0& ' Komplett transparent (Alpha = 0)

    scaleF = GetArrowScaleFactor(arrowDir)

    mid = widthPx / 2!
    headLen = (widthPx * 0.42!) * scaleF
    headHalfW = (widthPx * 0.24!) * scaleF
    shaftLen = (widthPx * 0.26!) * scaleF
    shaftHalfW = (widthPx * 0.09!) * scaleF

    Select Case arrowDir
        Case 0, 1, 2        ' Links -> Spitze bei (0, mid)
            pts(0).X = 0:                  pts(0).Y = mid
            pts(1).X = headLen:            pts(1).Y = mid - headHalfW
            pts(2).X = headLen:            pts(2).Y = mid - shaftHalfW
            pts(3).X = headLen + shaftLen: pts(3).Y = mid - shaftHalfW
            pts(4).X = headLen + shaftLen: pts(4).Y = mid + shaftHalfW
            pts(5).X = headLen:            pts(5).Y = mid + shaftHalfW
            pts(6).X = headLen:            pts(6).Y = mid + headHalfW

        Case 5, 6, 7        ' Oben -> Spitze bei (mid, 0)
            pts(0).X = mid:                pts(0).Y = 0
            pts(1).X = mid + headHalfW:    pts(1).Y = headLen
            pts(2).X = mid + shaftHalfW:   pts(2).Y = headLen
            pts(3).X = mid + shaftHalfW:   pts(3).Y = headLen + shaftLen
            pts(4).X = mid - shaftHalfW:   pts(4).Y = headLen + shaftLen
            pts(5).X = mid - shaftHalfW:   pts(5).Y = headLen
            pts(6).X = mid - headHalfW:    pts(6).Y = headLen

        Case 10, 11, 12     ' Unten -> Spitze bei (mid, heightPx - 1)
            pts(0).X = mid:                pts(0).Y = heightPx - 1
            pts(1).X = mid - headHalfW:    pts(1).Y = (heightPx - 1) - headLen
            pts(2).X = mid - shaftHalfW:   pts(2).Y = (heightPx - 1) - headLen
            pts(3).X = mid - shaftHalfW:   pts(3).Y = (heightPx - 1) - headLen - shaftLen
            pts(4).X = mid + shaftHalfW:   pts(4).Y = (heightPx - 1) - headLen - shaftLen
            pts(5).X = mid + shaftHalfW:   pts(5).Y = (heightPx - 1) - headLen
            pts(6).X = mid + headHalfW:    pts(6).Y = (heightPx - 1) - headLen

        Case 15, 16, 17     ' Rechts -> Spitze bei (widthPx - 1, mid)
            pts(0).X = widthPx - 1:                        pts(0).Y = mid
            pts(1).X = (widthPx - 1) - headLen:            pts(1).Y = mid + headHalfW
            pts(2).X = (widthPx - 1) - headLen:            pts(2).Y = mid + shaftHalfW
            pts(3).X = (widthPx - 1) - headLen - shaftLen: pts(3).Y = mid + shaftHalfW
            pts(4).X = (widthPx - 1) - headLen - shaftLen: pts(4).Y = mid - shaftHalfW
            pts(5).X = (widthPx - 1) - headLen:            pts(5).Y = mid - shaftHalfW
            pts(6).X = (widthPx - 1) - headLen:            pts(6).Y = mid - headHalfW
    End Select

    argbFill = OleToArgb(ForeColor, 255)
    argbBorder = IIf(modMain.IsLightColor(ForeColor), &HFF000000, &HFFFFFFFF)

    GdipCreateSolidFill argbFill, hBrush
    GdipCreatePen1 argbBorder, 1.2!, 2, hPen ' 2 = UnitPixel

    GdipFillPolygon gfx, hBrush, pts(0), 7, 0
    GdipDrawPolygon gfx, hPen, pts(0), 7

    GdipCreateHBITMAPFromBitmap bmp, hBmp, OleToArgb(ForeColor, 0)

    If hBrush <> 0 Then GdipDeleteBrush hBrush
    If hPen <> 0 Then GdipDeletePen hPen
    GdipDeleteGraphics gfx
    GdipDisposeImage bmp

    CreateArrowHBitmap = hBmp
End Function

Public Sub DrawArrowOnGraphics( _
    ByVal gfx As Long, _
    ByVal tipX As Single, _
    ByVal tipY As Single, _
    ByVal sizePx As Long, _
    ByVal arrowDir As Integer, _
    ByVal ForeColor As Long)

    Dim hBrush As Long
    Dim pts(6) As POINTF
    Dim scaleF As Single
    Dim headLen As Single, headHalfW As Single
    Dim shaftLen As Single, shaftHalfW As Single
    Dim argbFill As Long

    ' 1. Größenfaktor
    Select Case (arrowDir Mod 5)
        Case 0: scaleF = 0.72   ' Klein
        Case 1: scaleF = 1.08   ' Mittel
        Case 2: scaleF = 1.42   ' Groß
        Case Else: scaleF = 1.08
    End Select

    headLen = (sizePx * 0.42!) * scaleF
    headHalfW = (sizePx * 0.24!) * scaleF
    shaftLen = (sizePx * 0.26!) * scaleF
    shaftHalfW = (sizePx * 0.09!) * scaleF

    ' 2. Polygon relativ zur Klickspitze (tipX, tipY) berechnen
    Select Case arrowDir
        Case 0, 1, 2        ' Pfeil nach links
            pts(0).X = tipX:                      pts(0).Y = tipY
            pts(1).X = tipX + headLen:            pts(1).Y = tipY - headHalfW
            pts(2).X = tipX + headLen:            pts(2).Y = tipY - shaftHalfW
            pts(3).X = tipX + headLen + shaftLen: pts(3).Y = tipY - shaftHalfW
            pts(4).X = tipX + headLen + shaftLen: pts(4).Y = tipY + shaftHalfW
            pts(5).X = tipX + headLen:            pts(5).Y = tipY + shaftHalfW
            pts(6).X = tipX + headLen:            pts(6).Y = tipY + headHalfW

        Case 5, 6, 7        ' Pfeil nach oben
            pts(0).X = tipX:                      pts(0).Y = tipY
            pts(1).X = tipX + headHalfW:          pts(1).Y = tipY + headLen
            pts(2).X = tipX + shaftHalfW:         pts(2).Y = tipY + headLen
            pts(3).X = tipX + shaftHalfW:         pts(3).Y = tipY + headLen + shaftLen
            pts(4).X = tipX - shaftHalfW:         pts(4).Y = tipY + headLen + shaftLen
            pts(5).X = tipX - shaftHalfW:         pts(5).Y = tipY + headLen
            pts(6).X = tipX - headHalfW:          pts(6).Y = tipY + headLen

        Case 10, 11, 12     ' Pfeil nach unten
            pts(0).X = tipX:                      pts(0).Y = tipY
            pts(1).X = tipX - headHalfW:          pts(1).Y = tipY - headLen
            pts(2).X = tipX - shaftHalfW:         pts(2).Y = tipY - headLen
            pts(3).X = tipX - shaftHalfW:         pts(3).Y = tipY - headLen - shaftLen
            pts(4).X = tipX + shaftHalfW:         pts(4).Y = tipY - headLen - shaftLen
            pts(5).X = tipX + shaftHalfW:         pts(5).Y = tipY - headLen
            pts(6).X = tipX + headHalfW:          pts(6).Y = tipY - headLen

        Case 15, 16, 17     ' Pfeil nach rechts
            pts(0).X = tipX:                      pts(0).Y = tipY
            pts(1).X = tipX - headLen:            pts(1).Y = tipY + headHalfW
            pts(2).X = tipX - headLen:            pts(2).Y = tipY + shaftHalfW
            pts(3).X = tipX - headLen - shaftLen: pts(3).Y = tipY + shaftHalfW
            pts(4).X = tipX - headLen - shaftLen: pts(4).Y = tipY - shaftHalfW
            pts(5).X = tipX - headLen:            pts(5).Y = tipY - shaftHalfW
            pts(6).X = tipX - headLen:            pts(6).Y = tipY - headHalfW
    End Select

    argbFill = OleToArgb(ForeColor, 255)
    GdipCreateSolidFill argbFill, hBrush
    GdipFillPolygon gfx, hBrush, pts(0), 7, 0

    If hBrush <> 0 Then GdipDeleteBrush hBrush
End Sub

' Zeichnet den Legendenkreis + Zeichen zentriert um (centerX, centerY) auf ein GDI+ Graphics-Objekt
Public Sub DrawLegendOnGraphics( _
    ByVal gfx As Long, _
    ByVal centerX As Single, _
    ByVal centerY As Single, _
    ByVal lineIdx As Long, _
    ByVal FillMode As Long, _
    ByVal ForeColor As Long, _
    ByVal backColor As Long, _
    ByVal legendText As String, _
    ByVal fontColor As Long, _
    ByVal fontName As String, _
    ByVal fontBold As Boolean, _
    ByVal fontItalic As Boolean, _
    ByVal fontUnderline As Boolean, _
    ByVal fontStrikeout As Boolean)

    Dim diameter As Single
    Dim borderW As Single
    Dim fillAlpha As Byte
    Dim hFillBrush As Long, hPen As Long, hTextBrush As Long
    Dim hFamily As Long, hFont As Long, hFormat As Long
    Dim fontPt As Single, fontStyle As Long
    Dim rc As RECTF
    Dim ch As String

    ' 1. Exakt dieselben Maße & Transparenzen wie in frmImage.DrawLegend
    diameter = 18! + (lineIdx * 4!)
    borderW = IIf(lineIdx > 1, 2!, 1!)

    ' Transparenz analog zu SBar.Fill (0 -> 80%, 1 -> 50%, 2 -> 100%)
    Select Case FillMode
        Case 0: fillAlpha = CByte((80& * 255&) \ 100&)
        Case 1: fillAlpha = CByte((50& * 255&) \ 100&)
        Case Else: fillAlpha = 255
    End Select

    rc.Left = centerX - (diameter / 2!)
    rc.Top = centerY - (diameter / 2!)
    rc.Width = diameter
    rc.Height = diameter

    ' 2. Kreisfüllung & Rahmen zeichnen
    GdipCreateSolidFill OleToArgb(backColor, fillAlpha), hFillBrush
    GdipCreatePen1 OleToArgb(ForeColor, 255), borderW, 2, hPen ' 2 = UnitPixel

    If hFillBrush <> 0 Then GdipFillEllipse gfx, hFillBrush, rc.Left, rc.Top, rc.Width, rc.Height
    If hPen <> 0 Then GdipDrawEllipse gfx, hPen, rc.Left, rc.Top, rc.Width, rc.Height

    ' 3. Zeichen zentriert im Kreis rendern
    ch = Left$(legendText, 1)
    If Len(ch) > 0 Then
        Select Case lineIdx
            Case 0: fontPt = 8!
            Case 1: fontPt = 10!
            Case 2: fontPt = 12!
            Case Else: fontPt = 14!
        End Select

        fontStyle = FontStyleRegular
        If fontBold Then fontStyle = fontStyle Or FontStyleBold
        If fontItalic Then fontStyle = fontStyle Or FontStyleItalic
        If fontUnderline Then fontStyle = fontStyle Or FontStyleUnderline
        If fontStrikeout Then fontStyle = fontStyle Or FontStyleStrikeout

        GdipCreateFontFamilyFromName StrPtr(fontName), 0&, hFamily
        If hFamily <> 0 Then
            GdipCreateFont hFamily, fontPt, fontStyle, UnitPoint, hFont
            GdipCreateStringFormat 0&, 0, hFormat
            GdipSetStringFormatAlign hFormat, StringAlignmentCenter
            GdipSetStringFormatLineAlign hFormat, StringAlignmentCenter
            GdipCreateSolidFill OleToArgb(fontColor, 255), hTextBrush

            ' Leichte Korrektur für optisch exakte Zentrierung
            If lineIdx > 0 Then rc.Left = rc.Left + 1!
            rc.Top = rc.Top + lineIdx

            GdipDrawString gfx, StrPtr(ch), 1, hFont, rc, hFormat, hTextBrush
        End If
    End If

    ' 4. Ressourcen freigeben
    If hTextBrush <> 0 Then GdipDeleteBrush hTextBrush
    If hFormat <> 0 Then GdipDeleteStringFormat hFormat
    If hFont <> 0 Then GdipDeleteFont hFont
    If hFamily <> 0 Then GdipDeleteFontFamily hFamily
    If hPen <> 0 Then GdipDeletePen hPen
    If hFillBrush <> 0 Then GdipDeleteBrush hFillBrush
End Sub

Public Sub DrawSelectionFrame(targetPictureBox As PictureBox)
    Dim gfx As Long
    Dim hPenOuter As Long
    Dim hPenInner As Long
    Dim wPx As Long, hPx As Long

    wPx = targetPictureBox.ScaleWidth
    hPx = targetPictureBox.ScaleHeight
    If wPx < 2 Or hPx < 2 Then Exit Sub

    If GdipCreateFromHDC(targetPictureBox.hDC, gfx) <> 0 Then Exit Sub

    ' Äußerer 1-px-Rahmen: halbtransparentes Blau (Alpha = &H8C = ca. 55 %)
    If GdipCreatePen1(&H8C0078D7, 1!, UnitPixel, hPenOuter) = 0 Then
        GdipDrawRectangleI gfx, hPenOuter, 0, 0, wPx - 1, hPx - 1
        GdipDeletePen hPenOuter
    End If

    ' Zarter halbtransparenter weißer Innenkontrast (Alpha = &H66 = ca. 40 %),
    ' damit der Rahmen auch auf dunkelblauen Screenshots klar sichtbar bleibt
    If wPx >= 4 And hPx >= 4 Then
        If GdipCreatePen1(&H66FFFFFF, 1!, UnitPixel, hPenInner) = 0 Then
            GdipDrawRectangleI gfx, hPenInner, 1, 1, wPx - 3, hPx - 3
            GdipDeletePen hPenInner
        End If
    End If

    GdipDeleteGraphics gfx
    targetPictureBox.Refresh
End Sub

Public Sub DrawPicturePart( _
    ByVal pic As StdPicture, _
    ByVal targetDC As Long, _
    ByVal dstWidth As Long, _
    ByVal dstHeight As Long, _
    ByVal srcX As Long, _
    ByVal srcY As Long, _
    ByVal srcWidth As Long, _
    ByVal srcHeight As Long, _
    Optional ByVal dstX As Long = 0, _
    Optional ByVal dstY As Long = 0)

    Dim lBitmap As Long
    Dim hGraphics As Long
    Const InterpolationModeHighQualityBicubic As Long = 7&

    If pic Is Nothing Then Exit Sub
    If mGdipToken = 0 Then InitGDI

    If GdipCreateBitmapFromHBITMAP(pic.Handle, 0, lBitmap) = 0 Then
        If GdipCreateFromHDC(targetDC, hGraphics) = 0 Then
            GdipSetInterpolationMode hGraphics, InterpolationModeHighQualityBicubic
            GdipDrawImageRectRectI hGraphics, lBitmap, dstX, dstY, dstWidth, dstHeight, srcX, srcY, srcWidth, srcHeight, UnitPixel
            GdipDeleteGraphics hGraphics
        End If
        GdipDisposeImage lBitmap
    End If
End Sub

Public Function GetArrowScaleFactor(ByVal arrowDir As Integer) As Single
    Select Case (arrowDir Mod 5)
        Case 0: GetArrowScaleFactor = 0.72!   ' Klein
        Case 1: GetArrowScaleFactor = 1.08!   ' Mittel
        Case 2: GetArrowScaleFactor = 1.42!   ' Groß
        Case Else: GetArrowScaleFactor = 1.08!
    End Select
End Function

Public Function OpenPicture(ByVal FileName As String) As StdPicture
    Dim ret As Long
    Dim lBitmap As Long
    Dim hBitmap As Long

    If mGdipToken = 0 Then InitGDI
    ret = GdipCreateBitmapFromFile(StrPtr(FileName), lBitmap)
    If ret = 0 Then
        ret = GdipCreateHBITMAPFromBitmap(lBitmap, hBitmap, 0)
        If ret = 0 Then Set OpenPicture = HandleToPicture(hBitmap, vbPicTypeBitmap)
        Call GdipDisposeImage(lBitmap)
    End If
End Function

' Öffentliche Hilfsmethode zum direkten Zeichnen auf eine PictureBox (für DrawLegend in frmImage)
Public Sub PaintLegend( _
    ByVal pic As PictureBox, _
    ByVal centerX As Single, _
    ByVal centerY As Single, _
    ByVal lineIdx As Long, _
    ByVal FillMode As Long, _
    ByVal ForeColor As Long, _
    ByVal backColor As Long, _
    ByVal legendText As String, _
    ByVal fontColor As Long, _
    ByVal fontName As String, _
    ByVal fontBold As Boolean, _
    ByVal fontItalic As Boolean, _
    ByVal fontUnderline As Boolean, _
    ByVal fontStrikeout As Boolean)

    Dim gfx As Long

    If GdipCreateFromHDC(pic.hDC, gfx) <> 0 Then Exit Sub
    GdipSetSmoothingMode gfx, SmoothingModeAntiAlias
    GdipSetTextRenderingHint gfx, TextRenderingHintAntiAliasGridFit
    DrawLegendOnGraphics gfx, centerX, centerY, lineIdx, FillMode, ForeColor, backColor, _
                         legendText, fontColor, fontName, fontBold, fontItalic, fontUnderline, fontStrikeout
    GdipDeleteGraphics gfx
End Sub

Public Sub PaintPolygon( _
    Canvas As Object, _
    points() As POINTAPI, _
    Optional BorderStyle As BorderStyleConstants = vbBSSolid, _
    Optional BorderColor As OLE_COLOR = vbBlack, _
    Optional BorderWidth As Integer = 1, _
    Optional Filled As Boolean = False, _
    Optional FillColor As OLE_COLOR = vbWhite, _
    Optional Opacity As Single = 100)

    Dim iExpandOutsideForAngle As Long ' [UNUSED]
    Dim iExpandOutsideForFigure As Long ' [UNUSED]
    Dim iGraphics As Long, iExpandForPen As Long
    Dim hRgn As Long
    Dim rgnRect As RECT
    Dim hRgnExpand As Long
    Dim prevAutoRedraw As Boolean
    Dim prevScaleMode As ScaleModeConstants

    prevAutoRedraw = Canvas.AutoRedraw
    prevScaleMode = Canvas.ScaleMode
    Canvas.ScaleMode = vbPixels

    iExpandForPen = BorderWidth / 2
    hRgn = CreateRectRgn(0, 0, 0, 0)
    If GetClipRgn(Canvas.hDC, hRgn) = 0& Then
        DeleteObject hRgn: hRgn = 0
    Else
        GetRgnBox hRgn, rgnRect
        If (iExpandForPen <> 0) Or (iExpandOutsideForAngle <> 0) Or (iExpandOutsideForFigure <> 0) Then
            hRgnExpand = CreateRectRgn( _
                rgnRect.Left - iExpandForPen - iExpandOutsideForAngle - iExpandOutsideForFigure, _
                rgnRect.Top - iExpandForPen - iExpandOutsideForAngle - iExpandOutsideForFigure, _
                rgnRect.Right + iExpandForPen + iExpandOutsideForAngle + iExpandOutsideForFigure, _
                rgnRect.Bottom + iExpandForPen + iExpandOutsideForAngle + iExpandOutsideForFigure)
            SelectClipRgn Canvas.hDC, hRgnExpand
            DeleteObject hRgnExpand
        End If
    End If

    If mGdipToken = 0 Then InitGDI
    If GdipCreateFromHDC(Canvas.hDC, iGraphics) = 0 Then
        Canvas.AutoRedraw = False
        DrawPolygon iGraphics, points, BorderStyle, BorderColor, BorderWidth, Filled, FillColor, Opacity
    End If

    Call GdipDeleteGraphics(iGraphics)
    If hRgnExpand <> 0 Then SelectClipRgn Canvas.hDC, hRgn
    If hRgn <> 0 Then DeleteObject hRgn
    If prevAutoRedraw Then Canvas.Refresh
    Canvas.AutoRedraw = prevAutoRedraw
    Canvas.ScaleMode = prevScaleMode
End Sub

Public Sub PaintShape( _
    Canvas As Object, _
    Shape As SEShapeConstants, _
    ByVal X As Single, _
    ByVal Y As Single, _
    ByVal Width As Long, _
    ByVal Height As Long, _
    Optional BorderStyle As BorderStyleConstants = vbBSSolid, _
    Optional BorderColor As OLE_COLOR = vbBlack, _
    Optional BorderWidth As Integer = 1, _
    Optional Filled As Boolean = False, _
    Optional FillColor As OLE_COLOR = vbWhite, _
    Optional Opacity As Single = 100)

    Dim iExpandForPen As Long
    Dim iExpandOutsideForAngle As Long ' [UNUSED]
    Dim iExpandOutsideForFigure As Long ' [UNUSED]
    Dim iGraphics As Long
    Dim hRgn As Long
    Dim rgnRect As RECT
    Dim hRgnExpand As Long
    Dim prevAutoRedraw As Boolean
    Dim prevScaleMode As ScaleModeConstants

    prevAutoRedraw = Canvas.AutoRedraw
    prevScaleMode = Canvas.ScaleMode
    Canvas.ScaleMode = vbPixels

    If prevScaleMode <> vbPixels Then
        X = Canvas.scaleX(X, prevScaleMode, vbPixels)
        Y = Canvas.scaleY(Y, prevScaleMode, vbPixels)
        Width = Canvas.scaleX(Width, prevScaleMode, vbPixels)
        Height = Canvas.scaleX(Height, prevScaleMode, vbPixels)
    End If

    iExpandForPen = BorderWidth / 2
    hRgn = CreateRectRgn(0, 0, 0, 0)
    If GetClipRgn(Canvas.hDC, hRgn) = 0& Then
        DeleteObject hRgn: hRgn = 0
    Else
        GetRgnBox hRgn, rgnRect
        If (iExpandForPen <> 0) Or (iExpandOutsideForAngle <> 0) Or (iExpandOutsideForFigure <> 0) Then
            hRgnExpand = CreateRectRgn( _
                rgnRect.Left - iExpandForPen - iExpandOutsideForAngle - iExpandOutsideForFigure, _
                rgnRect.Top - iExpandForPen - iExpandOutsideForAngle - iExpandOutsideForFigure, _
                rgnRect.Right + iExpandForPen + iExpandOutsideForAngle + iExpandOutsideForFigure, _
                rgnRect.Bottom + iExpandForPen + iExpandOutsideForAngle + iExpandOutsideForFigure)
            SelectClipRgn Canvas.hDC, hRgnExpand
            DeleteObject hRgnExpand
        End If
    End If

    If mGdipToken = 0 Then InitGDI
    If GdipCreateFromHDC(Canvas.hDC, iGraphics) = 0 Then
        Canvas.AutoRedraw = False
        Select Case Shape
            Case seShapeCircle
                DrawCircle iGraphics, CLng(X - (Width \ 2)), CLng(Y - (Width \ 2)), Width, BorderStyle, BorderColor, BorderWidth, Filled, FillColor, Opacity
            Case seShapeRectangle
                DrawRectangle iGraphics, CLng(X), CLng(Y), Width, Height, BorderStyle, BorderColor, BorderWidth, Filled, FillColor, Opacity
            Case seShapeLine
                DrawLine iGraphics, CLng(X), CLng(Y), Width, Height, BorderStyle, BorderColor, BorderWidth, Opacity
        End Select
    End If

    Call GdipDeleteGraphics(iGraphics)
    If hRgnExpand <> 0 Then SelectClipRgn Canvas.hDC, hRgn
    If hRgn <> 0 Then DeleteObject hRgn
    If prevAutoRedraw Then Canvas.Refresh
    Canvas.AutoRedraw = prevAutoRedraw
    Canvas.ScaleMode = prevScaleMode
End Sub

Public Sub ResizePicture( _
    Canvas As PictureBox, _
    Width As Long, _
    Height As Long, _
    Optional targetDC As Long)

    Dim lBitmap As Long, hBitmap As Long
    Const InterpolationMode As Long = 7&

    If GdipCreateBitmapFromHBITMAP(Canvas.Picture.Handle, 0, lBitmap) = 0 Then
        If targetDC = 0 Then targetDC = Canvas.hDC
        GdipCreateFromHDC targetDC, hBitmap
        GdipSetInterpolationMode hBitmap, InterpolationMode
        GdipDrawImageRectI hBitmap, lBitmap, 0, 0, Width, Height
        If hBitmap <> 0 Then GdipDeleteGraphics hBitmap
        If lBitmap <> 0 Then GdipDisposeImage lBitmap
    End If
End Sub

Public Function SavePicture( _
    ByVal pic As StdPicture, _
    ByRef FileName As String, _
    Optional ByVal Quality As Long = 85) As Boolean

    Dim lBitmap As Long
    Dim tPicEncoder As GUID
    Dim MimeType As String
    Dim tParams As EncoderParameters
    Const ENCODER_PARAMETER_VALUE_TYPE_LONG As Long = 4
    Const ENCODER_QUALITY As String = "{1D5BE4B5-FA4A-452D-9CDD-5DB35105E7EB}"

    If mGdipToken = 0 Then InitGDI
    Select Case LCase$(GetFileExtension(FileName))
        Case "png": MimeType = "image/png"
        Case "bmp": MimeType = "image/bmp"
        Case "gif": MimeType = "image/gif"
        Case "jpg": MimeType = "image/jpeg"
        Case Else
            MimeType = "image/jpeg"
            FileName = FileName & ".jpg"
    End Select

    If MimeType = "image/jpeg" Then
        tParams.count = 1
        If Quality > 100 Then Quality = 100
        If Quality < 0 Then Quality = 0
        With tParams.Parameter(0)
            CLSIDFromString StrPtr(ENCODER_QUALITY), .EncoderGUID
            .NumberOfValues = 1
            .Type = ENCODER_PARAMETER_VALUE_TYPE_LONG
            .Value = VarPtr(Quality)
        End With
    End If

    If GetEncoderClsid(MimeType, tPicEncoder) = False Then
        MsgBox "Es konnte kein passenden Encoder für " & MimeType & "-Dateien gefunden werden.", vbOKOnly, "Encoder Error"
        Exit Function
    End If

    If GdipCreateBitmapFromHBITMAP(pic.Handle, 0, lBitmap) = 0 Then
        If MimeType = "image/jpeg" Then
            SavePicture = CBool(GdipSaveImageToFile(lBitmap, StrPtr(FileName), tPicEncoder, tParams) = 0)
        Else
            SavePicture = CBool(GdipSaveImageToFile(lBitmap, StrPtr(FileName), tPicEncoder, ByVal 0) = 0)
        End If
        Call GdipDisposeImage(lBitmap)
    End If
End Function

Public Function ScalePictureForMenu( _
    ByVal srcPic As StdPicture, _
    ByVal targetW As Long, _
    ByVal targetH As Long, _
    Optional ByVal bgColorOLE As Long = &HF2F2F2) As StdPicture

    Dim scrDC As Long, memDC As Long
    Dim hBmp As Long, hOldBmp As Long
    Dim hBrush As Long, rgbColor As Long
    Dim rc As RECT
    Dim lBitmap As Long, hGraphics As Long
    Const InterpolationModeHighQualityBicubic As Long = 7&

    If srcPic Is Nothing Then Exit Function
    If mGdipToken = 0 Then InitGDI

    scrDC = GetDC(0)
    memDC = CreateCompatibleDC(scrDC)
    hBmp = CreateCompatibleBitmap(scrDC, targetW, targetH)
    ReleaseDC 0, scrDC

    hOldBmp = SelectObject(memDC, hBmp)

    TranslateColor bgColorOLE, 0&, rgbColor
    hBrush = CreateSolidBrush(rgbColor)
    rc.Right = targetW
    rc.Bottom = targetH
    FillRect memDC, rc, hBrush
    DeleteObject hBrush

    If GdipCreateBitmapFromHBITMAP(srcPic.Handle, 0, lBitmap) = 0 Then
        If GdipCreateFromHDC(memDC, hGraphics) = 0 Then
            GdipSetInterpolationMode hGraphics, InterpolationModeHighQualityBicubic
            GdipDrawImageRectI hGraphics, lBitmap, 0, 0, targetW, targetH
            GdipDeleteGraphics hGraphics
        End If
        GdipDisposeImage lBitmap
    End If

    SelectObject memDC, hOldBmp
    DeleteDC memDC

    Set ScalePictureForMenu = HandleToPicture(hBmp, vbPicTypeBitmap)
End Function

Public Sub TerminateGDI()
    If mGdipToken <> 0 Then
        Call GdiplusShutdown(mGdipToken)
        mGdipToken = 0
    End If
End Sub

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Function ConvertColor(nColor As Long, nOpacity As Single) As Long
    Dim bgra(0 To 3) As Byte
    Dim iColor As Long

    TranslateColor nColor, 0&, iColor
    bgra(3) = CByte((nOpacity / 100) * 255)
    bgra(0) = ((iColor \ &H10000) And &HFF)
    bgra(1) = ((iColor \ &H100) And &HFF)
    bgra(2) = (iColor And &HFF)
    CopyMemory iColor, bgra(0), 4&
    ConvertColor = iColor
End Function

Private Sub DrawCircle( _
    iGraphics As Long, _
    X As Long, _
    Y As Long, _
    Width As Long, _
    BorderStyle As BorderStyleConstants, _
    BorderColor As OLE_COLOR, _
    BorderWidth As Integer, _
    iFilled As Boolean, _
    iFillColor As Long, _
    Opacity As Single)

    If iFilled Then FillEllipse iGraphics, iFillColor, Opacity, X, Y, Width, Width
    If BorderStyle <> vbTransparent Then DrawEllipse iGraphics, BorderStyle, BorderColor, BorderWidth, Opacity, X, Y, Width, Width
End Sub

Private Sub DrawEllipse( _
    ByVal nGraphics As Long, _
    ByVal BorderStyle As BorderStyleConstants, _
    ByVal nColor As Long, _
    ByVal nDrawnWidth As Long, _
    Opacity As Single, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal nWidth As Long, _
    ByVal nHeight As Long)

    Dim hPen As Long

    If GdipCreatePen1(ConvertColor(nColor, Opacity), nDrawnWidth, UnitPixel, hPen) = 0 Then
        Call GdipSetSmoothingMode(nGraphics, SmoothingModeAntiAlias)
        If ((BorderStyle > vbBSSolid) And (BorderStyle < vbBSInsideSolid)) Then Call GdipSetPenDashStyle(hPen, BorderStyle - 1)
        If BorderStyle = vbBSInsideSolid Then
            X = X + nDrawnWidth / 2
            Y = Y + nDrawnWidth / 2
            nWidth = nWidth - nDrawnWidth
            nHeight = nHeight - nDrawnWidth
        End If
        GdipDrawEllipseI nGraphics, hPen, X, Y, nWidth, nHeight
        Call GdipDeletePen(hPen)
    End If
End Sub

Private Sub DrawLine( _
    iGraphics As Long, _
    x0 As Long, _
    y0 As Long, _
    x1 As Long, _
    y1 As Long, _
    BorderStyle As BorderStyleConstants, _
    BorderColor As OLE_COLOR, _
    BorderWidth As Integer, _
    Opacity As Single)

    Dim hPen As Long

    If BorderStyle <> vbTransparent Then
        If GdipCreatePen1(ConvertColor(BorderColor, Opacity), BorderWidth, UnitPixel, hPen) = 0 Then
            If BorderWidth = 1 And Opacity = 100 Then
                Call GdipSetSmoothingMode(iGraphics, SmoothingModeNone)
            Else
                Call GdipSetSmoothingMode(iGraphics, SmoothingModeAntiAlias)
            End If
            GdipDrawLine iGraphics, hPen, x0, y0, x1, y1
        End If
    End If
End Sub

Private Sub DrawPolygon( _
    iGraphics As Long, _
    points() As POINTAPI, _
    BorderStyle As BorderStyleConstants, _
    BorderColor As OLE_COLOR, _
    BorderWidth As Integer, _
    iFilled As Boolean, _
    iFillColor As Long, _
    Opacity As Single)

    Dim hPen As Long

    If iFilled Then FillPolygon iGraphics, iFillColor, Opacity, points
    If BorderStyle <> vbTransparent Then
        If GdipCreatePen1(ConvertColor(BorderColor, Opacity), BorderWidth, UnitPixel, hPen) = 0 Then
            If BorderWidth = 1 And Opacity = 100 Then
                Call GdipSetSmoothingMode(iGraphics, SmoothingModeNone)
            Else
                Call GdipSetSmoothingMode(iGraphics, SmoothingModeAntiAlias)
            End If
            GdipDrawPolygonI iGraphics, hPen, points(0), UBound(points) + 1
        End If
    End If
End Sub

Private Sub DrawRectangle( _
    iGraphics As Long, _
    X As Long, _
    Y As Long, _
    Width As Long, _
    Height As Long, _
    BorderStyle As BorderStyleConstants, _
    BorderColor As OLE_COLOR, _
    BorderWidth As Integer, _
    iFilled As Boolean, _
    iFillColor As Long, _
    Opacity As Single)

    Dim hPen As Long
    Dim iPts(3) As POINTAPI

    iPts(0).X = X:         iPts(0).Y = Y
    iPts(1).X = X + Width: iPts(1).Y = Y
    iPts(2).X = X + Width: iPts(2).Y = Y + Height
    iPts(3).X = X:         iPts(3).Y = Y + Height

    If iFilled Then FillPolygon iGraphics, iFillColor, Opacity, iPts
    If BorderStyle <> vbTransparent Then
        If GdipCreatePen1(ConvertColor(BorderColor, Opacity), BorderWidth, UnitPixel, hPen) = 0 Then
            If BorderWidth <= 1 And Opacity = 100 Then
                Call GdipSetSmoothingMode(iGraphics, SmoothingModeNone)
            Else
                Call GdipSetSmoothingMode(iGraphics, SmoothingModeAntiAlias)
            End If
            GdipDrawPolygonI iGraphics, hPen, iPts(0), UBound(iPts) + 1
        End If
    End If
End Sub

Private Sub FillEllipse( _
    ByVal nGraphics As Long, _
    ByVal nColor As Long, _
    Opacity As Single, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal nWidth As Long, _
    ByVal nHeight As Long)

    Dim hBrush As Long

    If GdipCreateSolidFill(ConvertColor(nColor, Opacity), hBrush) = 0 Then
        Call GdipSetSmoothingMode(nGraphics, SmoothingModeAntiAlias)
        GdipFillEllipseI nGraphics, hBrush, X, Y, nWidth, nHeight
        Call GdipDeleteBrush(hBrush)
    End If
End Sub

Private Sub FillPolygon( _
    ByVal nGraphics As Long, _
    ByVal nColor As Long, _
    Opacity As Single, _
    points() As POINTAPI)

    Dim hBrush As Long
    Const Fill_Mode_Alternate = &H0
    Const Fill_Mode_Winding = &H1 ' [UNUSED]

    If GdipCreateSolidFill(ConvertColor(nColor, Opacity), hBrush) = 0 Then
        GdipFillPolygonI nGraphics, hBrush, points(0), UBound(points) + 1, Fill_Mode_Alternate
        Call GdipDeleteBrush(hBrush)
    End If
End Sub

Private Function GetEncoderClsid(MimeType As String, pClsid As GUID) As Boolean
    Dim n As Long, s As Long, j As Long
    Dim pImageCodecInfo() As ImageCodecInfo
    Dim Buffer As String

    Call GdipGetImageEncodersSize(n, s)
    If s = 0 Then
        GetEncoderClsid = False
        Exit Function
    End If

    ReDim pImageCodecInfo(0 To s \ Len(pImageCodecInfo(0)) - 1)
    Call GdipGetImageEncoders(n, s, pImageCodecInfo(0))
    For j = 0 To n - 1
        Buffer = Space$(lstrlenW(ByVal pImageCodecInfo(j).MimeTypePtr))
        Call lstrcpyW(ByVal StrPtr(Buffer), ByVal pImageCodecInfo(j).MimeTypePtr)

        If (StrComp(Buffer, MimeType, vbTextCompare) = 0) Then
            pClsid = pImageCodecInfo(j).Clsid
            Erase pImageCodecInfo
            GetEncoderClsid = True
            Exit Function
        End If
    Next j
    Erase pImageCodecInfo
    GetEncoderClsid = False
End Function

Private Function HandleToPicture( _
    ByVal hGDIHandle As Long, _
    ByVal ObjectType As PictureTypeConstants, _
    Optional ByVal hPal As Long = 0) As StdPicture

    Dim tPictDesc As PICTDESC
    Dim GUID_IPicture As GUID
    Dim oPicture As IPicture

    If mGdipToken = 0 Then InitGDI

    With tPictDesc
        .cbSizeOfStruct = Len(tPictDesc)
        .picType = ObjectType
        .hgdiObj = hGDIHandle
        .hPalOrXYExt = hPal
    End With

    With GUID_IPicture
        .Data1 = &H7BF80981
        .Data2 = &HBF32
        .Data3 = &H101A
        .Data4(0) = &H8B
        .Data4(1) = &HBB
        .Data4(3) = &HAA
        .Data4(5) = &H30
        .Data4(6) = &HC
        .Data4(7) = &HAB
    End With

    OleCreatePictureIndirect tPictDesc, GUID_IPicture, True, oPicture
    Set HandleToPicture = oPicture
End Function

Private Sub InitGDI()
    Dim GdipStartupInput As GDIPlusStartupInput

    GdipStartupInput.GdiPlusVersion = 1&
    Call GdiplusStartup(mGdipToken, GdipStartupInput, ByVal 0)
End Sub

Private Function OleToArgb(ByVal oleColor As Long, ByVal alpha As Byte) As Long
    Dim r As Long, g As Long, b As Long

    r = oleColor And &HFF&
    g = (oleColor \ &H100&) And &HFF&
    b = (oleColor \ &H10000) And &HFF&
    If alpha >= 128 Then
        OleToArgb = ((CLng(alpha - 128) * &H1000000) Or &H80000000) Or (r * &H10000) Or (g * &H100&) Or b
    Else
        OleToArgb = (CLng(alpha) * &H1000000) Or (r * &H10000) Or (g * &H100&) Or b
    End If
End Function

