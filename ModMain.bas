Attribute VB_Name = "modMain"
' ==============================================================================
' Modul:   modMain
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

'DPI-Kompatibilitätseinstellung
'Computer\HKEY_CURRENT_USER\Software\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Layers

' ==============================================================================
' Public Enumerationen
' ==============================================================================
Public Enum MousePos
    mpOther
    mpLeft
    mpTop
    mpRight
    mpBottom
    mpTopLeft
    mpBottomLeft
    mpTopRight
    mpBottomRight
End Enum

Public Enum PL_ColorCode
    PL_HEXHTML = 0
    PL_HEXVB = 1
    PL_OLE = 2
End Enum

Public Enum PL_Orientation
    PL_HORIZONTAL = 0
    PL_VERTICAL = 1
End Enum

' Einheit
Public Enum PL_ScaleMode
    PL_PIXEL
    PL_TWIPS
    PL_USER
    PL_RULER
End Enum

' ==============================================================================
' Public Types
' ==============================================================================
Public Type LOGFONT
    lfHeight As Long
    lfWidth As Long
    lfEscapement As Long
    lfOrientation As Long
    lfWeight As Long
    lfItalic As Byte
    lfUnderline As Byte
    lfStrikeOut As Byte
    lfCharSet As Byte
    lfOutPrecision As Byte
    lfClipPrecision As Byte
    lfQuality As Byte
    lfPitchAndFamily As Byte
    lfFaceName As String * 32
End Type

Public Type CHOOSEFONT_TYPE
    lStructSize As Long
    hwndOwner As Long ' caller's window handle
    hDC As Long ' printer DC/IC or NULL
    lpLogFont As Long ' ptr. to a LOGFONT struct
    iPointSize As Long ' 10 * size in points of selected font
    Flags As Long ' enum. private Type flags
    rgbColors As Long ' returned text color
    lCustData As Long ' data passed to hook fn.
    lpfnHook As Long ' ptr. to hook function
    lpTemplateName As String ' custom template name
    hInstance As Long ' instance handle of.EXE that
    lpszStyle As String ' return the style field here
    nFontType As Integer ' same value reported to the EnumFonts
    MISSING_ALIGNMENT As Integer
    nSizeMin As Long ' minimum pt size allowed &
    nSizeMax As Long ' max pt size allowed if
End Type

Public Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Public Type POINTAPI
    X As Long
    Y As Long
End Type

' ==============================================================================
' Public Variablen / Konstanten
' ==============================================================================
Public Const ANTIALIASED_QUALITY = 4
Public Const CF_EFFECTS = &H100
Public Const CF_FORCEFONTEXIST = &H10000
Public Const CF_INITTOLOGFONTSTRUCT = &H40
Public Const CF_LIMITSIZE = &H2000
Public Const CF_NOSCRIPTSEL = &H800000
Public Const CF_SCREENFONTS = &H1
Public Const DEFAULT_CHARSET = 1
Public Const EM_CANUNDO = &HC6
Public Const EM_EMPTYUNDOBUFFER = &HCD
Public Const EM_UNDO = &HC7
Public Const FLOODFILLSURFACE = 1
Public Const FORCE_REFRESH_RES As Integer = 10 ' nicht kleiner machen, weil sonst die Anzeige in der Lupe verfälscht wird
Public Const FW_BOLD = 700
Public Const FW_NORMAL = 400
Public Const GWL_EXSTYLE As Long = -20&
Public Const GWL_STYLE = -16
Public Const HTCAPTION = 2
Public Const HWND_TOPMOST = -1
Public Const IS_PRO As Boolean = True
Public Const KEY_PRESSED As Long = &H8000
Public Const LF_FACESIZE = 32
Public Const LWA_ALPHA = &H2
Public Const LWA_COLORKEY = &H1
Public Const MF_BITMAP = &H4&
Public Const MF_BYCOMMAND = &H0&
Public Const MF_BYPOSITION = &H400&
Public Const MF_MENUBARBREAK = &H20&
Public Const MF_MENUBREAK = &H40&
Public Const MDT_EFFECTIVE_DPI As Long = 0
Public Const MONITOR_DEFAULTTONEAREST As Long = &H2
Public Const OFN_ALLOWMULTISELECT = &H200
Public Const OFN_EXPLORER = &H80000
Public Const OFN_EXTENSIONDIFFERENT = &H400
Public Const OFN_FILEMUSTEXIST = &H1000
Public Const OFN_HIDEREADONLY = &H4
Public Const OFN_PATHMUSTEXIST = &H800
Public Const OUT_TT_PRECIS = 4
Public Const plBREADTH = 22
Public Const plZeroLine = 1
Public Const SC_SIZE_Bottom As Long = &HF006&
Public Const SC_SIZE_BottomLeft As Long = &HF007&
Public Const SC_SIZE_BottomRight As Long = &HF008&
Public Const SC_SIZE_Left As Long = &HF001&
Public Const SC_SIZE_Right As Long = &HF002&
Public Const SC_SIZE_Top As Long = &HF003&
Public Const SC_SIZE_TopLeft As Long = &HF004&
Public Const SC_SIZE_TopRight As Long = &HF005&
Public Const SCREEN_FONTTYPE = &H2000 ' Bildschirm-Fonts
Public Const SRCCOPY = &HCC0020
Public Const VARIABLE_PITCH = 2
Public Const WM_NCLBUTTONDOWN = &HA1
Public Const WM_SYSCOMMAND = &H112&
Public Const WS_BORDER = &H800000
Public Const WS_EX_LAYERED As Long = &H80000

'Globale Fenster
Public Capture As frmCapture
Public MagColor As frmMagColor
Public MagGlass As frmMagGlass
Public Menu As frmMenu
Public Ruler As frmRuler

Public ColorCode As PL_ColorCode
Public ColorCollection() As Long
Public DpiMode As Integer
Public ForceRefresh As Integer
Public HMarker() As Single
Public LScreenHeight As Long
Public LScreenWidth As Long
Public LTwipsPerPixelX As Long
Public LTwipsPerPixelY As Long
Public PrimaryScaleFactor As Double
Public PrimaryScreenDpi As Long
Public TMarker As Single
Public VMarker() As Single
'Lokaler WebServer
Public Const CLOUD_UPLOAD_BASE_URL As String = "https://ww-a.de/pixlin/upload.php"
Public BoundPort As Long
Public SessionToken As String
Public CloudLastSeq As Long

' ==============================================================================
' Public Deklarationen
' ==============================================================================
Public Declare Function ChooseFont Lib "comdlg32.dll" Alias "ChooseFontA" ( _
    lpcf As CHOOSEFONT_TYPE) As Long

Public Declare Function ClientToScreen Lib "user32" ( _
    ByVal hwnd As Long, _
    lpPoint As POINTAPI) As Long

Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    pDst As Any, _
    pSrc As Any, _
    ByVal ByteLen As Long)

Public Declare Function ExtFloodFill Lib "gdi32" ( _
    ByVal hDC As Long, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal crColor As Long, _
    ByVal wFillType As Long) As Long

Public Declare Function GetAsyncKeyState Lib "user32.dll" ( _
    ByVal nVirtKey As Long) As Integer

Public Declare Function GetCursorPos Lib "user32" ( _
    ByRef lngPunkte As POINTAPI) As Long

Public Declare Function GetDC Lib "user32" ( _
    ByVal hwnd As Long) As Long
    
Public Declare Function GetDpiForMonitor Lib "shcore" ( _
    ByVal hMonitor As Long, ByVal dpiType As Long, _
    ByRef dpiX As Long, ByRef dpiY As Long) As Long

Public Declare Function GetMenu Lib "user32" ( _
    ByVal hwnd As Long) As Long

Public Declare Function GetMenuItemID Lib "user32" ( _
    ByVal hMenu As Long, _
    ByVal nPos As Long) As Long

Public Declare Function GetOpenFileNameW Lib "comdlg32.dll" Alias "GetOpenFileNameA" ( _
    pOpenfilename As OPENFILENAME) As Long

Public Declare Function GetPixel Lib "gdi32" ( _
    ByVal hDC As Long, _
    ByVal X As Long, _
    ByVal Y As Long) As Long

Public Declare Function GetSubMenu Lib "user32" ( _
    ByVal hMenu As Long, _
    ByVal nPos As Long) As Long

Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" ( _
    ByVal hwnd As Long, _
    ByVal nIndex As Long) As Long

Public Declare Function ModifyMenu Lib "user32" Alias "ModifyMenuA" ( _
    ByVal hMenu As Long, _
    ByVal nPosition As Long, _
    ByVal wFlags As Long, _
    ByVal wIDNewItem As Long, _
    ByVal lpString As Any) As Long
    
Public Declare Function MonitorFromPoint Lib "user32" ( _
    ByVal ptX As Long, _
    ByVal ptY As Long, _
    ByVal dwFlags As Long) As Long
    
Public Declare Function MonitorFromWindow Lib "user32" ( _
    ByVal hwnd As Long, ByVal dwFlags As Long) As Long

Public Declare Function PostMessage Lib "user32" Alias "PostMessageA" ( _
    ByVal hwnd As Long, _
    ByVal wMsg As Long, _
    ByVal wParam As Long, _
    ByVal lParam As Long) As Long

Public Declare Function ReleaseCapture Lib "user32" () As Long

Public Declare Function ReleaseDC Lib "user32" ( _
    ByVal hwnd As Long, _
    ByVal hDC As Long) As Long

Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
    ByVal hwnd As Long, _
    ByVal wMsg As Long, _
    ByVal wParam As Long, _
    lParam As Any) As Long

Public Declare Function SetCursorPos Lib "user32" ( _
    ByVal X As Long, _
    ByVal Y As Long) As Long

Public Declare Function SetLayeredWindowAttributes Lib "user32.dll" ( _
    ByVal hwnd As Long, _
    ByVal crKey As Long, _
    ByVal bAlpha As Byte, _
    ByVal dwFlags As Long) As Long

Public Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
    ByVal hwnd As Long, _
    ByVal nIndex As Long, _
    ByVal dwNewLong As Long) As Long

Public Declare Function SetWindowPos Lib "user32" ( _
    ByVal hwnd As Long, _
    ByVal hWndInsertAfter As Long, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal cx As Long, _
    ByVal cy As Long, _
    ByVal wFlags As Long) As Long

Public Declare Sub Sleep Lib "kernel32" ( _
    ByVal dwMilliseconds As Long)

Public Declare Function StretchBlt Lib "gdi32" ( _
    ByVal hDC As Long, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal nWidth As Long, _
    ByVal nHeight As Long, _
    ByVal hSrcDC As Long, _
    ByVal xSrc As Long, _
    ByVal ySrc As Long, _
    ByVal nSrcWidth As Long, _
    ByVal nSrcHeight As Long, _
    ByVal dwRop As Long) As Long

' ==============================================================================
' Private Types
' ==============================================================================
Private Type LPCHOOSECOLOR
    lStructSize As Long
    hwnd As Long
    hInstance As Long
    rgbResult As Long
    lpCustColors As String
    Flags As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Private Type MEMORYSTATUSEX
    dwLength As Long
    dwMemoryLoad As Long
    ullTotalPhys As Currency
    ullAvailPhys As Currency
    ullTotalPageFile As Currency
    ullAvailPageFile As Currency
    ullTotalVirtual As Currency
    ullAvailVirtual As Currency
    ullAvailExtendedVirtual As Currency
End Type

' ==============================================================================
' Private Variablen / Konstanten
' ==============================================================================
Private Const CC_ANYCOLOR = &H100
Private Const CC_FULLOPEN = &H2
Private Const CC_PREVENTFULLOPEN = &H4
Private Const CC_RGBINIT = &H1
Private Const CC_SOLIDCOLOR = &H80
Private Const LOGPIXELSX As Long = 88
Private Const MONITOR_DEFAULTTOPRIMARY As Long = 1
Private Const PRODUCT_BUSINESS As Long = &H6 ' [UNUSED]
Private Const PRODUCT_CORE As Long = &H61 ' 97 dezimal (Home)
Private Const PRODUCT_CORE_N As Long = &H62 ' 98 dezimal (Home N)
Private Const PRODUCT_DATACENTER_SERVER As Long = &H8 ' [UNUSED]
Private Const PRODUCT_EDUCATION As Long = &H79 ' 121 dezimal
Private Const PRODUCT_ENTERPRISE As Long = &H4
Private Const PRODUCT_ENTERPRISE_SERVER As Long = &HA
Private Const PRODUCT_HOME_BASIC As Long = &H2 ' [UNUSED]
Private Const PRODUCT_HOME_PREMIUM As Long = &H3 ' [UNUSED]
Private Const PRODUCT_PRO_WORKSTATION As Long = &H3B
Private Const PRODUCT_PROFESSIONAL As Long = &H30 ' 48 dezimal (Pro)
Private Const PRODUCT_PROFESSIONAL_N As Long = &H31 ' 49 dezimal (Pro N)
Private Const PRODUCT_SMALLBUSINESS_SERVER As Long = &H9 ' [UNUSED]
Private Const PRODUCT_STANDARD_SERVER As Long = &H7 ' [UNUSED]
Private Const PRODUCT_STARTER As Long = &HB ' [UNUSED]
Private Const PRODUCT_ULTIMATE As Long = &H1 ' [UNUSED]
Private Const PRODUCT_UNDEFINED As Long = &H0 ' [UNUSED]
Private Const WM_SETICON As Long = &H80&
Private Const ICON_SMALL As Long = 0&
Private Const ICON_BIG As Long = 1&
Private Const IMAGE_ICON As Long = 1&
Private Const LR_SHARED As Long = &H8000&
Private Const SM_CXICON As Long = 11&
Private Const SM_CYICON As Long = 12&
Private Const SM_CXSMICON As Long = 49&
Private Const SM_CYSMICON As Long = 50&

' ==============================================================================
' Private Deklarationen
' ==============================================================================
Private Declare Function ChooseColor Lib "comdlg32.dll" Alias "ChooseColorA" ( _
    pChoosecolor As LPCHOOSECOLOR) As Long

Private Declare Function GetDeviceCaps Lib "gdi32" ( _
    ByVal hDC As Long, _
    ByVal nIndex As Long) As Long

Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesW" ( _
    ByVal lpFileName As Long) As Long

Private Declare Function GetProductInfo Lib "kernel32" ( _
    ByVal dwOSMajorVersion As Long, _
    ByVal dwOSMinorVersion As Long, _
    ByVal dwSpMajorVersion As Long, _
    ByVal dwSpMinorVersion As Long, _
    ByRef pdwReturnedProductType As Long) As Long

Private Declare Function GetSaveFileNameW Lib "comdlg32.dll" Alias "GetSaveFileNameA" ( _
    pOpenfilename As OPENFILENAME) As Long

Private Declare Function GlobalMemoryStatusEx Lib "kernel32" ( _
    ByRef lpBuffer As MEMORYSTATUSEX) As Long


Private Declare Function ShellExecuteA Lib "shell32.dll" ( _
    ByVal hwnd As Long, _
    ByVal lpOperation As String, _
    ByVal lpFile As String, _
    ByVal lpParameters As String, _
    ByVal lpDirectory As String, _
    ByVal nShowCmd As Long) As Long
    
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long

Private Declare Function LoadImageId Lib "user32" Alias "LoadImageA" ( _
    ByVal hInst As Long, ByVal lpszName As Long, ByVal uType As Long, _
    ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As Long

Private Declare Function LoadImageStr Lib "user32" Alias "LoadImageA" ( _
    ByVal hInst As Long, ByVal lpszName As String, ByVal uType As Long, _
    ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As Long
    
Private Declare Function SendMessageL Lib "user32" Alias "SendMessageA" ( _
    ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    
Public Sub Main()
Dim startCmd As String
    Set Menu = New frmMenu
    Set Ruler = New frmRuler
    Set MagGlass = New frmMagGlass
    startCmd = Command
    If (startCmd = "-s" And Not CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED)) Or (startCmd = "" And CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED)) Then
        Ruler.Visible = False
        Set Capture = New frmCapture
        Capture.Show
    Else
        Ruler.Show
    End If
End Sub

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Sub AddColor(ColorItem As Long)
    DoEvents
    Dim i As Integer, u As Integer, j As Integer

    If UBound(ColorCollection) < 15 Then
        If ColorCollection(0) > -1 Then
            ReDim Preserve ColorCollection(UBound(ColorCollection) + 1)
            If MagGlass.Visible Then MagGlass.mnuColorCollectionItems(UBound(ColorCollection)).Visible = True
            Menu.mnuColorCollectionItems(UBound(ColorCollection)).Visible = True
        End If
    End If

    For i = UBound(ColorCollection) To 1 Step -1
        ColorCollection(i) = ColorCollection(i - 1)
    Next i
    ColorCollection(0) = ColorItem

    With Menu
        u = .mnuPal.UBound
        Set .picMenuPal(u).Picture = Nothing
        j = UBound(ColorCollection)
        If WindowsVersion >= 100 Then ' Win10
            For i = 0 To j
                .picMenuPal(u).Line (i * 10, 0)-((i + 1) * 10, 18), ColorCollection(i), BF
            Next i
        Else
            For i = 0 To j
                .picMenuPal(u).Line (i * (16 \ (j + 1)), 0)-((i + 1) * (16 \ (j + 1)), 18), ColorCollection(i), BF
            Next i
        End If
        .picMenuPal(u).Picture = .picMenuPal(u).image
        .mnuPal(u).Visible = True
        If PrimaryScaleFactor = 1 Then
            SetMenuItemBitmaps GetSubMenu(GetMenu(.hwnd), 5&), u, MF_BYPOSITION, .picMenuPal(u).Picture, .picMenuPal(u).Picture
        Else
            Menu.SetScaledMenuIcon GetSubMenu(GetMenu(.hwnd), 5&), u, .picMenuPal(u).Picture, .picMenuPal(u).Picture
        End If
    End With
End Sub

Public Sub CheckVersion(Optional autoCheck As Boolean)
    Dim xmlhttp As Object
    Dim lastVerInfo As String, lastVer As String, lastVerDate As String
    Dim lastVerArray() As String
    Dim i As Integer ' [UNUSED]

    On Error GoTo CheckVersion_Error
    If autoCheck Then
        lastVerDate = GetSetting(App.Title, "Options", "VerInfo", "")
        If IsDate(lastVerDate) Then
            If DateDiff("d", Now, CDate(lastVerDate)) < 2 Then Exit Sub
        Else
            Exit Sub
        End If
    End If

    Set xmlhttp = CreateObject("MSXML2.ServerXMLHTTP")
    With xmlhttp
        .Open "GET", "https://docs.ww-a.de/lib/exe/fetch.php/pixellineal:verinfo.txt", False
        .setRequestHeader "Content-Type", "text/plain"
        .setRequestHeader "Connection", "keep-alive"
        .send
        lastVerInfo = .responseText
    End With

    If Len(lastVerInfo) Then
        lastVerArray = Split(lastVerInfo, vbCrLf)
        If UBound(lastVerArray) > 0 Then
            lastVerInfo = mid$(lastVerInfo, InStr(lastVerInfo, vbCrLf) + 2)
        Else
            lastVerInfo = ""
        End If
        lastVerArray = Split(lastVerArray(0), vbTab)
        If LCase$(lastVerArray(0)) = "pixlin.exe" Then
            lastVerDate = lastVerArray(2)
            lastVer = lastVerArray(1)
            lastVerArray = Split(lastVer, ".")
            If App.Major < CInt(lastVerArray(0)) Or _
               App.Minor < CInt(lastVerArray(1)) Or _
               App.Revision < CInt(lastVerArray(3)) Then
                If MsgBox("Neue Version " & lastVer & " vom " & lastVerDate & " gefunden." & vbCrLf & "Möchtest du jetzt die neue Version herunterladen?" & vbCrLf & vbCrLf & _
                          IIf(Len(lastVerInfo), vbCrLf & vbCrLf & "Details zur aktuellen Version: " & vbCrLf & lastVerInfo, ""), vbYesNo Or vbInformation Or vbDefaultButton1, "Pixel-Lineal V" & App.Major & "." & App.Minor & ".0." & App.Revision) = vbYes Then
                    On Error GoTo ShellExec_Error
                    'CloseApp = True
                    ShellExec "https://docs.ww-a.de/doku.php/pixellineal:installation", vbNormalFocus
                End If
            Else
                If autoCheck = False Then
                    If MsgBox("Die Version " & App.Major & "." & App.Minor & ".0." & App.Revision & " ist aktuell." & vbCrLf & _
                              "Soll zukünftig automatisch auf neue Versionen geprüft werden?", vbQuestion Or vbYesNo Or vbDefaultButton1, "Online-Update") = vbYes Then
                        SaveSetting App.Title, "Options", "VerInfo", Format$(Now, "dd.mm.yyyy")
                    Else
                        On Error Resume Next
                        DeleteSetting App.Title, "Options", "VerInfo"
                    End If
                End If
            End If
            If autoCheck Then SaveSetting App.Title, "Options", "VerInfo", Format$(Now, "dd.mm.yyyy")
        End If
    End If
    Exit Sub

CheckVersion_Error:
    Exit Sub

ShellExec_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: CheckVersion." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Public Sub CloseCloudUploadSession()
    Dim xmlhttp As Object
    Dim closeUrl As String

    If Len(SessionToken) = 0 Then Exit Sub

    On Error Resume Next
    closeUrl = CLOUD_UPLOAD_BASE_URL & "?t=" & SessionToken & "&action=close"
    Set xmlhttp = CreateObject("MSXML2.ServerXMLHTTP")
    xmlhttp.setTimeouts 1000, 1000, 1000, 1000
    xmlhttp.Open "GET", closeUrl, False
    xmlhttp.send

    SessionToken = ""
    CloudLastSeq = 0
End Sub

Public Sub CopyRGB(lPxColor As Long, Optional cpy As Boolean = True)
    Dim tCursorPos As POINTAPI
    Dim i As Integer

    If cpy Then
        Clipboard.Clear
        If ColorCode = PL_HEXHTML Then
            Clipboard.SetText RGBtoHTML(lPxColor), vbCFText
        ElseIf ColorCode = PL_HEXVB Then
            Clipboard.SetText RGBtoVB(lPxColor), vbCFText
        Else
            Clipboard.SetText lPxColor, vbCFText
        End If
        If MagGlass.Visible Then
            GetCursorPos tCursorPos
            MagGlass.PrintStatus lPxColor, tCursorPos, Abs(Ruler.RulerScaleMulti), Ruler.RulerScaleDec, True
        End If
    End If

    ' auf doppelte Farben prüfen
    For i = 0 To UBound(ColorCollection)
        If ColorCollection(i) = lPxColor Then Exit Sub
    Next i
    AddColor lPxColor
End Sub

Public Function FileExists(FileName As String) As Boolean
    Dim res As Long

    res = GetFileAttributes(StrPtr(FileName))
    If res = -1 Then Exit Function
    FileExists = Not CBool(res And (vbDirectory Or vbVolume))
End Function

Public Sub FillMenuColorCollection(f As Form, Id As Long)
    Dim i As Integer
    Dim h1 As Long, h2 As Long, h3 As Long

    h1 = GetMenu(f.hwnd)
    h2 = GetSubMenu(h1, 0)
    h3 = GetSubMenu(h2, Id)
    For i = 0 To UBound(ColorCollection)
        If ColorCode = PL_HEXHTML Then
            f.mnuColorCollectionItems(i).Caption = RGBtoHTML(ColorCollection(i))
        ElseIf ColorCode = PL_HEXVB Then
            f.mnuColorCollectionItems(i).Caption = RGBtoVB(ColorCollection(i))
        Else
            f.mnuColorCollectionItems(i).Caption = ColorCollection(i)
        End If
        With Menu
            .picMenuColor(i).Line (0, 0)-(18, 18), ColorCollection(i), BF
            .picMenuColor(i).Picture = .picMenuColor(i).image
            If PrimaryScaleFactor = 1 Then
                SetMenuItemBitmaps h3, i, MF_BYPOSITION, .picMenuColor(i).Picture, .picMenuColor(i).Picture
            Else
                Menu.SetScaledMenuIcon h3, i, .picMenuColor(i).Picture, .picMenuColor(i).Picture
            End If
        End With
    Next i
End Sub

Public Function GetFileExtension(FilePath As String)
    GetFileExtension = Right$(FilePath, Len(FilePath) - InStrRev(FilePath, "."))
End Function

Public Function GetInfo() As String
    Dim s As String
    Dim info As String ' [UNUSED]
    Dim winName As String
    Dim winDisplayVer As String
    Dim winBuild As String
    Dim winversion As String
    Dim winUBR As String
    Dim expPack As String ' [UNUSED]
    Dim cpuName As String
    Dim ComputerName As String
    Dim totalRamGB As String
    Dim sh As Object
    Dim net As Object
    Dim memStat As MEMORYSTATUSEX
    Dim edID As String
    Dim ramBytes As Double

    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    Set net = CreateObject("WScript.Network")

    ' Gerätename
    ComputerName = net.ComputerName
    If ComputerName = "" Then ComputerName = Environ$("COMPUTERNAME")

    ' Windows Edition & Version (Registry)
    winversion = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\CurrentVersion")

    If winversion = "6.1" Then
        winName = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProductName")
        winBuild = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\CurrentBuild")
        winDisplayVer = winversion & "." & winBuild
    Else
        edID = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\EditionID")
        winDisplayVer = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\DisplayVersion")
        If winDisplayVer = "" Then winDisplayVer = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ReleaseId")
        winBuild = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\CurrentBuildNumber")
        winName = GetRealWindowsEdition(sh, Val(winBuild))

        winBuild = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\CurrentBuildNumber")
        If Val(winBuild) >= 22000 Then winName = Replace$(winName, "Windows 10", "Windows 11")
    End If

    ' OS Build Revisionsnummer (UBR -> z.B. .1234)
    winUBR = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\UBR")

    ' Prozessor
    cpuName = sh.RegRead("HKEY_LOCAL_MACHINE\HARDWARE\DESCRIPTION\System\CentralProcessor\0\ProcessorNameString")
    cpuName = Trim$(cpuName)

    ' Arbeitsspeicher (RAM) via API
    memStat.dwLength = Len(memStat)
    If GlobalMemoryStatusEx(memStat) <> 0 Then
        ' Currency speichert 64-Bit Integers; Formatierung auf GB
        ramBytes = memStat.ullTotalPhys * 10000#
        totalRamGB = Format$(ramBytes / (1024# ^ 3), "0.00") & " GB"
    Else
        totalRamGB = "Unbekannt"
    End If

    s = "P I X E L - L I N E A L" & vbCrLf
    s = s & "Version: " & App.Major & "." & App.Minor & "." & App.Revision & vbCrLf
    s = s & "-Freeware-" & vbCrLf & vbCrLf
    s = s & "Autor: WW-Anwendungsentwicklung" & vbCrLf
    s = s & "https://www.ww-a.de" & vbCrLf & vbCrLf
    s = s & "Gerätename: " & ComputerName & vbCrLf
    s = s & "Prozessor: " & cpuName & vbCrLf
    s = s & "Installierter RAM: " & totalRamGB & vbCrLf & vbCrLf
    s = s & "Betriebsystem" & vbCrLf
    s = s & "Edition: " & winName & vbCrLf
    s = s & "Version: " & winDisplayVer & vbCrLf
    If winversion <> "6.1" Then s = s & "Betriebsystembuild: " & winBuild & "." & winUBR & vbCrLf
    s = s & vbCrLf & "Primärer Bildschirm " & vbCrLf
    s = s & "DPI: " & PrimaryScreenDpi & vbCrLf
    s = s & "Skalierung: " & (PrimaryScaleFactor * 100) & "%" & vbCrLf
    GetInfo = s
End Function

Public Function GetMousePos( _
    Parent As Object, _
    X As Single, _
    Y As Single, _
    Optional bOrder As Single = 90) As MousePos

    Dim isLeft As Boolean, isTop As Boolean, isRight As Boolean, isBottom As Boolean

    isLeft = X < bOrder
    isTop = Y < bOrder
    isRight = X > Parent.ScaleWidth - bOrder
    isBottom = Y > Parent.ScaleHeight - bOrder
    Select Case True
        Case isTop And isLeft:     GetMousePos = mpTopLeft
        Case isBottom And isLeft:  GetMousePos = mpBottomLeft
        Case isTop And isRight:    GetMousePos = mpTopRight
        Case isBottom And isRight: GetMousePos = mpBottomRight
        Case isLeft:               GetMousePos = mpLeft
        Case isTop:                GetMousePos = mpTop
        Case isRight:              GetMousePos = mpRight
        Case isBottom:             GetMousePos = mpBottom
        Case Else:                 GetMousePos = mpOther
    End Select
End Function

' Gibt den Skalierungsfaktor zurück (z. B. 1.25 bei 125%)
Public Function GetPrimaryScaleFactor() As Double
    GetPrimaryScaleFactor = CDbl(GetPrimaryScreenDpi()) / 96#
End Function

' Ermittelt die DPI des primären Bildschirms (96 = 100%, 120 = 125%, 144 = 150%)
Public Function GetPrimaryScreenDpi() As Long
    Dim hDC As Long
    Dim dpiX As Long
    Dim hMon As Long
    Dim dpiY As Long

    'Versuch über Shcore.dll (Windows 8.1 / 10 / 11 - liefert immer echte effektive Monitor-DPI)
    On Error Resume Next
    hMon = MonitorFromPoint(0, 0, MONITOR_DEFAULTTOPRIMARY)
    If hMon <> 0 Then
        If GetDpiForMonitor(hMon, MDT_EFFECTIVE_DPI, dpiX, dpiY) = 0 Then
            If dpiX > 0 Then
                GetPrimaryScreenDpi = dpiX
                Exit Function
            End If
        End If
    End If
    On Error GoTo 0

    'Fallback über Desktop-DC (funktioniert auf allen Windows-Versionen)
    hDC = GetDC(0)
    If hDC <> 0 Then
        dpiX = GetDeviceCaps(hDC, LOGPIXELSX)
        ReleaseDC 0, hDC
    End If

    If dpiX <= 0 Then dpiX = 96
    GetPrimaryScreenDpi = dpiX
End Function

Public Function GetDpiForPoint(ByVal ptX As Long, ByVal ptY As Long) As Long
    Dim hMon As Long
    Dim dpiX As Long, dpiY As Long
    Dim scrDC As Long

    On Error GoTo Fallback_DPI
    hMon = MonitorFromPoint(ptX, ptY, MONITOR_DEFAULTTONEAREST)
    If hMon <> 0 Then
        'Effektive DPI des Monitors abfragen (Windows 8.1 / 10 / 11)
        If modMain.GetDpiForMonitor(hMon, MDT_EFFECTIVE_DPI, dpiX, dpiY) = 0 Then
            If dpiX > 0 Then
                GetDpiForPoint = dpiX
                Exit Function
            End If
        End If
    End If

Fallback_DPI:
    'Fallback über Desktop-DC (funktioniert auf allen Windows-Versionen)
    scrDC = GetDC(0&)
    GetDpiForPoint = GetDeviceCaps(scrDC, LOGPIXELSX)
    ReleaseDC 0&, scrDC
    If GetDpiForPoint <= 0 Then GetDpiForPoint = 96
End Function


Public Function GetPxColor(tCursorPos As POINTAPI) As Long
    Dim lDeskDC As Long

    lDeskDC = GetDC(0&)
    GetPxColor = GetPixel(lDeskDC, tCursorPos.X, tCursorPos.Y)
    ReleaseDC 0&, lDeskDC
    Exit Function

GetPxColor_Error:
    If lDeskDC Then ReleaseDC 0&, lDeskDC
End Function

Public Function GetWindowDpi(ByVal hwnd As Long) As Long
    Dim hMon As Long
    Dim dpiX As Long, dpiY As Long
    On Error GoTo Fallback
    hMon = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST)
    If hMon <> 0 Then
        If GetDpiForMonitor(hMon, MDT_EFFECTIVE_DPI, dpiX, dpiY) = 0 Then
            GetWindowDpi = dpiX
            Exit Function
        End If
    End If
Fallback:
    GetWindowDpi = PrimaryScreenDpi
End Function

Public Function IsLightColor(c As Long, Optional ref As Long = 700) As Boolean
    Dim b As Long, g As Long, r As Long

    b = c \ 65536
    g = (c - b * 65536) \ 256
    r = c - (b * 65536) - (g * 256)
    IsLightColor = (b + g + r > ref)
End Function

Public Function IsPro() As Boolean
    If Not IS_PRO Then
        If MsgBox("Diese Funktion ist nur in der Pro-Version verfügbar." & vbCrLf & "Möchtest du die Vorteile der Pro-Version kennenlernen?", vbQuestion Or vbYesNo Or vbDefaultButton2, "Pro-Version kennenlernen...") = vbYes Then
            ShellExec "https://docs.ww-a.de/doku.php/pixellineal:proversion", vbNormalFocus
        End If
    Else
        IsPro = True
    End If
End Function

Public Function Lighten(c As Long) As Long
    Dim b As Long, g As Long, r As Long

    b = c \ 65536
    g = (c - b * 65536) \ 256
    r = c - (b * 65536) - (g * 256)
    b = b + ((255 - b) \ 3)
    g = g + ((255 - g) \ 3)
    r = r + ((255 - r) \ 3)
    Lighten = RGB(r, g, b)
End Function

Public Function RGBtoHTML(rgbColor As Long, Optional extended As Boolean) As String
    Dim s As String

    s = Right$("00000" & Hex$(rgbColor), 6)
    RGBtoHTML = "#000000"
    Mid$(RGBtoHTML, 6&, 2&) = Left$(s, 2&)
    Mid$(RGBtoHTML, 4&, 2&) = mid$(s, 3&, 2&)
    Mid$(RGBtoHTML, 2&, 2&) = Right$(s, 2&)
    If extended Then RGBtoHTML = RGBtoHTML & "   RGB: (" & CStr(rgbColor And vbRed) & "," & CStr((rgbColor And vbGreen) \ &H100) & "," & CStr((rgbColor And vbBlue) \ &H10000) & ")"
End Function

Public Function RGBtoVB(rgbColor As Long, Optional extended As Boolean) As String
    Dim s As String
    Dim l As Long
    Const c = 9&

    s = Hex$(rgbColor): l = Len(s)
    RGBtoVB = "&H000000"
    Mid$(RGBtoVB, c - l, l) = s
    If extended Then RGBtoVB = RGBtoVB & "      RGB: (" & CStr(rgbColor And vbRed) & "," & CStr((rgbColor And vbGreen) \ &H100) & "," & CStr((rgbColor And vbBlue) \ &H10000) & ")"
End Function

Public Function RTrimNull(s As String) As String
    RTrimNull = s
    Do
        If Right$(RTrimNull, 1&) <> vbNullChar Then Exit Do
        RTrimNull = Left$(RTrimNull, Len(RTrimNull) - 1&)
    Loop
End Function


Public Function ShellExec( _
    ByVal DokPfad As String, _
    Optional ByVal WindowStyle As VbAppWinStyle = vbNormalFocus) As Boolean

    On Error Resume Next
    ShellExec = (ShellExecuteA(0&, "open", DokPfad, vbNullString, vbNullString, WindowStyle) > 32)
End Function

Public Function ShowColorDlg(ByVal hwnd As Long, ByVal col As Long) As Long
    Dim nResult As Long
    Dim pDialog As LPCHOOSECOLOR

    On Error GoTo ShowColorDlg_Error
    With pDialog
        .lStructSize = Len(pDialog)
        .hwnd = hwnd
        .hInstance = App.hInstance
        .Flags = CC_SOLIDCOLOR Or CC_RGBINIT Or CC_ANYCOLOR Or CC_FULLOPEN
        .lpCustColors = String$(16 * 4, 0)
        .rgbResult = col

        nResult = ChooseColor(pDialog)
        If nResult <> 0 Then
            ShowColorDlg = .rgbResult
        Else
            ShowColorDlg = -1
        End If
    End With
    Exit Function

ShowColorDlg_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: modMain.ShowColorDlg." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Function

Public Function ShowOpenFileDlg( _
    Filter As String, _
    Flags As Long, _
    hwnd As Long, _
    Optional Title As String = "Bild laden...", _
    Optional InitialDir As String, _
    Optional nFilterIndex As Long = 1) As String

    Dim Buffer$, Result&
    Dim ComDlgOpenFileName As OPENFILENAME
    Dim Files() As String
    Dim i As Integer

    If Flags And OFN_ALLOWMULTISELECT Then
        Buffer = String$(32768, 0)
    Else
        Buffer = String$(256, 0)
    End If

    With ComDlgOpenFileName
        .lStructSize = Len(ComDlgOpenFileName)
        .lpstrTitle = Title & vbNullChar
        .hwndOwner = hwnd
        .Flags = Flags
        .nFilterIndex = nFilterIndex
        .nMaxFile = Len(Buffer)
        .lpstrFile = Buffer
        .lpstrFilter = Filter
        .lpstrInitialDir = InitialDir
    End With
    Result = GetOpenFileNameW(ComDlgOpenFileName)

    If Result <> 0 Then
        Files = Split(RTrimNull(ComDlgOpenFileName.lpstrFile), Chr$(0))
        If UBound(Files) = 0 Then
            ShowOpenFileDlg = Files(0)
        Else
            ShowOpenFileDlg = Files(0) & "\" & Files(1)
            For i = 2 To UBound(Files)
                ShowOpenFileDlg = ShowOpenFileDlg & "##" & Files(0) & "\" & Files(i)
            Next
        End If
    End If
End Function

Public Function ShowSaveFileDlg( _
    Filter As String, _
    Flags As Long, _
    hwnd As Long, _
    FileName As String, _
    Optional InitialDir As String, _
    Optional Extension As String) As String

    Dim Buffer As String
    Dim res As Long
    Dim ComDlgOpenFileName As OPENFILENAME

    Buffer = FileName & String$(256 - Len(FileName), 0)
    With ComDlgOpenFileName
        .lStructSize = Len(ComDlgOpenFileName)
        .hwndOwner = hwnd
        .Flags = Flags
        .nFilterIndex = 1
        .nMaxFile = Len(Buffer)
        .lpstrFile = Buffer
        .lpstrFilter = Filter
        .lpstrInitialDir = InitialDir
        .lpstrDefExt = Extension
        Select Case Extension
            Case "bmp": .nFilterIndex = 2
            Case "gif": .nFilterIndex = 3
            Case "png": .nFilterIndex = 4
            Case Else: .nFilterIndex = 0
        End Select
    End With

    res = GetSaveFileNameW(ComDlgOpenFileName)

    If res <> 0 Then
        ShowSaveFileDlg = Left$(ComDlgOpenFileName.lpstrFile, InStr(ComDlgOpenFileName.lpstrFile, Chr$(0)) - 1)
        Select Case ComDlgOpenFileName.nFilterIndex
            Case 1: Extension = "jpg"
            Case 2: Extension = "bmp"
            Case 3: Extension = "gif"
            Case 4: Extension = "png"
            Case Else: Extension = "jpg"
        End Select
        If LCase$(GetFileExtension(ShowSaveFileDlg)) <> Extension Then ShowSaveFileDlg = ShowSaveFileDlg & "." & Extension
    End If
End Function

Public Sub TransparencyRuler(hwnd As Long, Rate As Byte)
    ' Rate: 254 = normal 0 = ganz transparent (also unsichtbar)
    Dim WinInfo As Long

    On Error Resume Next
    WinInfo = GetWindowLong(hwnd, GWL_EXSTYLE)

    If Rate < 255 Then
        WinInfo = WinInfo Or WS_EX_LAYERED
        SetWindowLong hwnd, GWL_EXSTYLE, WinInfo
        SetLayeredWindowAttributes hwnd, 0, Rate, LWA_ALPHA
    Else
        ' Wenn als Rate 255 angegeben wird, so wird der Ausgangszustand wiederhergestellt
        WinInfo = WinInfo Xor WS_EX_LAYERED
        SetWindowLong hwnd, GWL_EXSTYLE, WinInfo
    End If
End Sub

Public Function WindowsVersion() As Long
    ' This is independent of any manifest or any compatibility settings.
    '    OS              WindowsVersion return
    ' Windows 10                100
    ' Windows 8.1                63
    ' Windows 8.0                62
    ' Windows 7                  61
    ' Windows Vista              60
    ' Windows XP                 51
    ' Windows 2000               50
    Static lVersion As Long
    Dim systemSet As Object, system As Object
    Dim s As String
    Dim i As Integer

    If lVersion Then
        WindowsVersion = lVersion
        Exit Function
    End If

    Set systemSet = GetObject("winmgmts:").InstancesOf("Win32_OperatingSystem")
    For Each system In systemSet: s = system.Version: Next

    i = InStr(s, ".")
    s = Left$(s, i - 1) & mid$(s, i + 1)
    i = InStr(s, ".")
    If i Then s = Left$(s, i - 1)
    lVersion = Val(s)
    WindowsVersion = lVersion
End Function

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Function GetRealWindowsEdition(ByRef sh As Object, ByVal winBuild As Long) As String
    Dim prodType As Long
    Dim edName As String

    ' Abfrage über die offizielle Windows Kernel-API
    ' Für Windows 10/11 werden Major=10, Minor=0 übergeben
    If GetProductInfo(10, 0, 0, 0, prodType) <> 0 Then
        Select Case prodType
            Case PRODUCT_PROFESSIONAL, PRODUCT_PROFESSIONAL_N
                edName = "Pro"
            Case PRODUCT_PRO_WORKSTATION
                edName = "Pro for Workstations"
            Case PRODUCT_ENTERPRISE, PRODUCT_ENTERPRISE_SERVER
                edName = "Enterprise"
            Case PRODUCT_EDUCATION
                edName = "Education"
            Case PRODUCT_CORE, PRODUCT_CORE_N
                edName = "Home"
            Case Else
                edName = ""
        End Select
    End If

    ' Falls die API fehlschlägt, Fallback auf Registry
    If edName = "" Then edName = sh.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\EditionID")

    ' Präfix je nach Build (>= 22000 ist Windows 11)
    If winBuild >= 22000 Then
        GetRealWindowsEdition = "Windows 11 " & edName
    Else
        GetRealWindowsEdition = "Windows 10 " & edName
    End If
End Function

