VERSION 5.00
Begin VB.Form frmCapture 
   Appearance      =   0  '2D
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   0  'Kein
   ClientHeight    =   3360
   ClientLeft      =   11136
   ClientTop       =   6780
   ClientWidth     =   4332
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   HelpContextID   =   3
   Icon            =   "Capture.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MouseIcon       =   "Capture.frx":000C
   MousePointer    =   15  'Größenänderung alle
   ScaleHeight     =   3360
   ScaleWidth      =   4332
   ShowInTaskbar   =   0   'False
   Begin VB.Timer timAlpha 
      Interval        =   150
      Left            =   2145
      Top             =   495
   End
   Begin VB.PictureBox picToSave 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   1215
      HelpContextID   =   3
      Left            =   240
      ScaleHeight     =   101
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   111
      TabIndex        =   0
      Top             =   240
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Shape shHole 
      BorderColor     =   &H00FF0000&
      Height          =   372
      Left            =   1920
      Top             =   1080
      Width           =   612
   End
   Begin VB.Label lblSize 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "w×h"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   3465
      TabIndex        =   1
      Top             =   2805
      Width           =   435
   End
   Begin VB.Shape shBorder 
      BorderColor     =   &H000040C0&
      Height          =   1830
      Left            =   30
      Top             =   30
      Width           =   2985
   End
End
Attribute VB_Name = "frmCapture"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ==============================================================================
' Modul:   frmCapture
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

Private Const SRCCOPY As Long = &HCC0020
Private Const HWND_TOPMOST As Long = -1
Private Const LWA_ALPHA As Long = &H2
Private Const GWL_EXSTYLE As Long = -20&
Private Const WS_EX_LAYERED As Long = &H80000
Private Const WM_NCLBUTTONDOWN As Long = &HA1
Private Const HTCAPTION As Long = 2
Private Const LWA_COLORKEY As Long = &H1
Private Const HOLE_COLOR As Long = &HFF00FF ' Magenta als Ausstanz-Farbe
Private Const RGN_DIFF As Long = 4

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare Function GetDesktopWindow Lib "user32.dll" () As Long
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hDC As Long) As Long
Private Declare Function StretchBlt Lib "gdi32" ( _
    ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, _
    ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal nSrcWidth As Long, ByVal nSrcHeight As Long, _
    ByVal dwRop As Long) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetWindowPos Lib "user32" ( _
    ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, _
    ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function SetLayeredWindowAttributes Lib "user32.dll" ( _
    ByVal hwnd As Long, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
    ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Declare Function CreateRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As Long
Private Declare Function CombineRgn Lib "gdi32" (ByVal hDestRgn As Long, ByVal hSrcRgn1 As Long, ByVal hSrcRgn2 As Long, ByVal nCombineMode As Long) As Long
Private Declare Function SetWindowRgn Lib "user32" (ByVal hwnd As Long, ByVal hRgn As Long, ByVal bRedraw As Boolean) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

' ==============================================================================
' Public Properties (alphabetisch)
' ==============================================================================

Public Property Get FramePadPx() As Long
    FramePadPx = CLng(24 * PrimaryScaleFactor)
End Property

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Sub Form_DblClick()
    Dim lDeskDC As Long, hDeskDC As Long
    Dim f As frmImage
    Dim isRetry As Boolean
    Dim rc As RECT
    Dim padPx As Long
    Dim capX As Long, capY As Long
    Dim capW As Long, capH As Long
    Dim capLeftTwips As Long, capTopTwips As Long
    Dim capWidthTwips As Long, capHeightTwips As Long

    On Error GoTo Form_DblClick_Error

    padPx = FramePadPx

    ' Exakte Bildschirmkoordinaten des gesamten Capture-Fensters abfragen
    GetWindowRect Me.hwnd, rc

    ' Koordinaten und Pixelgröße des inneren transparenten Rechtecks ("Loch") berechnen
    capX = rc.Left + padPx
    capY = rc.Top + padPx
    capW = (rc.Right - rc.Left) - (2 * padPx)
    capH = (rc.Bottom - rc.Top) - (2 * padPx)

    ' Twips-Werte des inneren Ausschnitts für f.ShowCapture berechnen
    capLeftTwips = Me.Left + (padPx * LTwipsPerPixelX)
    capTopTwips = Me.Top + (padPx * LTwipsPerPixelY)
    capWidthTwips = capW * LTwipsPerPixelX
    capHeightTwips = capH * LTwipsPerPixelY

    ' Hinweis: Da das innere Loch 100% transparent ist, ist das Motiv bereits unverfälscht sichtbar.
    ' Me.Hide schadet nicht (falls der Rahmen doch knapp überlappt) und erhält das gewohnte Verhalten:
    Me.Hide
    hDeskDC = GetDesktopWindow()
    lDeskDC = GetDC(hDeskDC)
    Sleep 50

    With picToSave
        .Width = capWidthTwips
        .Height = capHeightTwips
        .AutoRedraw = True
        .Cls
        StretchBlt .hDC, 0, 0, capW, capH, lDeskDC, capX, capY, capW, capH, SRCCOPY
    End With

    ReleaseDC hDeskDC, lDeskDC
    lDeskDC = 0

    ' 1. Bei gedrückter Shift-Taste direkt in die Zwischenablage kopieren
    If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then
Retry_Copy:
        Clipboard.Clear
        Clipboard.SetData picToSave.image, vbCFDIB
        If Err Then
            Err.Clear
            On Error GoTo Form_DblClick_Error
            Sleep 500
            Clipboard.Clear
            Clipboard.SetData picToSave.image, vbCFDIB
        End If
        If Not Capture Is Nothing Then Unload Capture
    Else
        ' 2. Ansonsten an den Bild-Editor (frmImage) an exakt der Position des Lochs übergeben
        Set f = New frmImage
        f.ShowCapture capLeftTwips, capTopTwips, capWidthTwips, capHeightTwips, picToSave.image
        If Not Capture Is Nothing Then Unload Capture
    End If
    Exit Sub

Form_DblClick_Error:
    Screen.MousePointer = vbDefault
    If lDeskDC <> 0 Then
        ReleaseDC hDeskDC, lDeskDC
        lDeskDC = 0
    End If
    If Err = 521 And Not isRetry Then
        If MsgBox("Fehler: " & Err.Number & vbCrLf & Err.Description, vbInformation Or vbRetryCancel) = vbRetry Then
            isRetry = True
            Resume Retry_Copy
        End If
    Else
        Me.Show
        MsgBox "Fehler: " & Err.Number & vbCrLf & _
               "Beschreibung: " & Err.Description & vbCrLf & _
               "Quelle: Capture.Form_DblClick." & Erl & vbCrLf & Err.Source, _
               vbCritical
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim tCursorPos As POINTAPI

    On Error GoTo Form_KeyDown_Error
    Select Case KeyCode
        Case vbKeyLeft:     If Shift = vbShiftMask Then Width = Abs(Width - LTwipsPerPixelX) Else Left = Left - LTwipsPerPixelX
        Case vbKeyRight:    If Shift = vbShiftMask Then Width = Abs(Width + LTwipsPerPixelX) Else Left = Left + LTwipsPerPixelX
        Case vbKeyUp:       If Shift = vbShiftMask Then Height = Abs(Height - LTwipsPerPixelY) Else Top = Top - LTwipsPerPixelY
        Case vbKeyDown:     If Shift = vbShiftMask Then Height = Abs(Height + LTwipsPerPixelY) Else Top = Top + LTwipsPerPixelY
        Case vbKeyEscape
            Unload Capture
            Set Capture = Nothing
        Case vbKeyReturn, vbKeySpace
            Call Form_DblClick
            Exit Sub
        Case vbKeyShift
            If MousePointer = vbSizeAll Then MousePointer = vbCustom
        Case vbKeyF1
            ShellExec "https://docs.ww-a.de/doku.php/pixellineal:screenshot", vbNormalFocus
            Exit Sub
    End Select

    If MagGlass.Visible Then
        DoEvents
        GetCursorPos tCursorPos
        MagGlass.PrintMagGlass tCursorPos
    End If
    Exit Sub

Form_KeyDown_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Capture.Form_KeyDown." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = 32 Then Form_DblClick
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    If Shift And vbKeyShift Then
        If MousePointer = vbSizeAll Then MousePointer = vbCustom
    End If
End Sub

Private Sub Form_Load()
    Dim X As Long, Y As Long, w As Long, h As Long
    Dim maxW As Long, maxH As Long
    Dim padPx As Long

    On Error Resume Next
    padPx = FramePadPx

    ' Gespeicherte reine Capture-Größe laden
    w = Abs(CInt(GetSetting(App.Title, "ScreenShot", "Width", 400)))
    h = Abs(CInt(GetSetting(App.Title, "ScreenShot", "Height", 300)))

    maxW = (Screen.Width \ LTwipsPerPixelX) - (2 * padPx)
    maxH = (Screen.Height \ LTwipsPerPixelY) - (2 * padPx)

    If w < 16 Then w = 16
    If h < 16 Then h = 16
    If w > maxW Then w = maxW
    If h > maxH Then h = maxH

    ' Gesamtfenster inkl. äußerem Greifrahmen berechnen
    w = w + (2 * padPx)
    h = h + (2 * padPx)

    X = ((Screen.Width \ LTwipsPerPixelX) - w) \ 2
    Y = ((Screen.Height \ LTwipsPerPixelY) - h) \ 2

    SetWindowPos hwnd, HWND_TOPMOST, X, Y, w, h, 0&
    Menu.mnuScreenShot.Checked = True
    lblSize.Visible = Menu.mnuShowSize.Checked
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim MousePosition As MousePos

    If Button = vbLeftButton Then
        MousePosition = GetMousePos(Me, X, Y)
        ReleaseCapture
        Select Case MousePosition
            Case mpTopLeft:      PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_TopLeft, 0&
            Case mpBottomLeft:   PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_BottomLeft, 0&
            Case mpTopRight:     PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_TopRight, 0&
            Case mpBottomRight:  PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_BottomRight, 0&
            Case mpLeft:         PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_Left, 0&
            Case mpTop:          PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_Top, 0&
            Case mpRight:        PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_Right, 0&
            Case mpBottom:       PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_Bottom, 0&
            Case Else:           SendMessage Me.hwnd, WM_NCLBUTTONDOWN, HTCAPTION, 0&
        End Select
    ElseIf Button = vbRightButton Then
        Menu.PopupMenu Menu.MScreenShot
    End If
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim MousePosition As MousePos

    MousePosition = GetMousePos(Me, X, Y)
    Select Case MousePosition
        Case mpTopLeft:     MousePointer = vbSizeNWSE
        Case mpBottomLeft:  MousePointer = vbSizeNESW
        Case mpTopRight:    MousePointer = vbSizeNESW
        Case mpBottomRight: MousePointer = vbSizeNWSE
        Case mpLeft:        MousePointer = vbSizeWE
        Case mpTop:         MousePointer = vbSizeNS
        Case mpRight:       MousePointer = vbSizeWE
        Case mpBottom:      MousePointer = vbSizeNS
        Case Else:          If CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then MousePointer = vbCustom Else MousePointer = vbSizeAll
    End Select
End Sub

Public Sub Resize()
    Form_Resize
End Sub

Private Sub Form_Resize()
    Dim w As Long, h As Long
    Dim wPx As Long, hPx As Long
    Dim padPx As Long
    Dim padX As Long, padY As Long
    Dim capW As Long, capH As Long
    Dim minW As Long, minH As Long
    Dim rgnOuter As Long, rgnInner As Long
    Dim dpiScale As Single
    Dim monDpi As Long

    On Error Resume Next
    padPx = FramePadPx
    padX = padPx * LTwipsPerPixelX
    padY = padPx * LTwipsPerPixelY

    w = ScaleWidth
    h = ScaleHeight

    ' Mindestgröße: Rahmen + 12x12 px Capture-Loch
    minW = (2 * padX) + (12 * LTwipsPerPixelX)
    minH = (2 * padY) + (12 * LTwipsPerPixelY)

    If w < minW Then w = minW: Width = w
    If h < minH Then h = minH: Height = h

    capW = w - (2 * padX)
    capH = h - (2 * padY)

    ' Äußeren und inneren 1-Pixel-Rahmen positionieren (liegen noch im sichtbaren Rahmen!)
    shBorder.Move 0, 0, w, h
    shHole.BackStyle = 0 ' Transparent
    shHole.Move padX - LTwipsPerPixelX, padY - LTwipsPerPixelY, capW + (2 * LTwipsPerPixelX), capH + (2 * LTwipsPerPixelY)

    ' Inneres Rechteck (capW x capH) vollständig aus dem Fenster ausstanzen
    wPx = w \ LTwipsPerPixelX
    hPx = h \ LTwipsPerPixelY

    rgnOuter = CreateRectRgn(0, 0, wPx, hPx)
    rgnInner = CreateRectRgn(padPx, padPx, wPx - padPx, hPx - padPx)
    CombineRgn rgnOuter, rgnOuter, rgnInner, RGN_DIFF
    DeleteObject rgnInner

    ' Hinweis: Nach erfolgreichem SetWindowRgn gehört rgnOuter Windows (nicht löschen!)
    If SetWindowRgn(Me.hwnd, rgnOuter, True) = 0 Then DeleteObject rgnOuter
    
    If DpiMode = 1 Then
        monDpi = modMain.GetDpiForPoint(Left \ LTwipsPerPixelX, Top \ LTwipsPerPixelY)
        If monDpi <= 0 Then monDpi = PrimaryScreenDpi
        dpiScale = CSng(monDpi) / 96!
    Else
        dpiScale = 1!
    End If

    ' Größenanzeige oben im Rahmen platzieren
    lblSize.Caption = (capW \ LTwipsPerPixelX * dpiScale) & "×" & (capH \ LTwipsPerPixelY * dpiScale)
    lblSize.Visible = Menu.mnuShowSize.Checked
    lblSize.Move padX, (2 * LTwipsPerPixelY)
End Sub

Private Sub Form_Unload(cancel As Integer)
    Dim f As Form
    Dim padPx As Long

    On Error Resume Next
    padPx = FramePadPx

    ' Nur die reine innere Capture-Größe in der Registry speichern
    SaveSetting App.Title, "ScreenShot", "Width", (Me.Width \ LTwipsPerPixelX) - (2 * padPx)
    SaveSetting App.Title, "ScreenShot", "Height", (Me.Height \ LTwipsPerPixelY) - (2 * padPx)

    Menu.mnuScreenShot.Checked = False
    Set Capture = Nothing

    If Ruler.Visible Then
        Exit Sub
    Else
        For Each f In Forms
            If TypeOf f Is frmImage Then Exit Sub
        Next
        Unload Ruler
    End If
End Sub

Private Sub timAlpha_Timer()
    Static WinInfo As Long
    Static alphaValue As Long

    alphaValue = alphaValue + 40&
    If alphaValue > 180& Then
        timAlpha.Enabled = False
        Exit Sub
    End If
    If WinInfo = 0 Then
        WinInfo = GetWindowLong(hwnd, GWL_EXSTYLE)
        WinInfo = WinInfo Or WS_EX_LAYERED
        SetWindowLong hwnd, GWL_EXSTYLE, WinInfo
        SetCursorPos (Me.Left + (Me.Width \ 2)) \ LTwipsPerPixelX, (Me.Top + (Me.Height \ 2)) \ LTwipsPerPixelY
    End If
    ' HOLE_COLOR (&HFF00FF) wird komplett ausgestanzt, der Rahmen bleibt halbtransparent
    SetLayeredWindowAttributes hwnd, 0&, 255& - alphaValue, LWA_ALPHA
End Sub

