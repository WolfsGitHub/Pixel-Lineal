VERSION 5.00
Begin VB.Form frmRuler 
   BorderStyle     =   0  'Kein
   ClientHeight    =   504
   ClientLeft      =   8688
   ClientTop       =   5448
   ClientWidth     =   3288
   ControlBox      =   0   'False
   Icon            =   "Ruler.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   42
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   274
   ShowInTaskbar   =   0   'False
   Begin VB.Timer TimerMagGlass 
      Interval        =   20
      Left            =   2475
      Top             =   0
   End
   Begin VB.PictureBox picRuler 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   375
      Left            =   0
      MouseIcon       =   "Ruler.frx":000C
      MousePointer    =   99  'Benutzerdefiniert
      ScaleHeight     =   31
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   181
      TabIndex        =   0
      Top             =   0
      Width           =   2175
   End
End
Attribute VB_Name = "frmRuler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ==============================================================================
' Modul:   frmRuler
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

' ==============================================================================
' Public Variablen / Konstanten
' ==============================================================================
Public MarkerColor As Long
Public RulerScaleDec As Integer
Public RulerScaleMulti As Single

' ==============================================================================
' Private Variablen / Konstanten
' ==============================================================================
Private Const VK_LBUTTON = &H1
'Private Const VK_RBUTTON = &H2
Private Const VK_MBUTTON = &H4

Private mRedrawRequired As Boolean
Private mRulerHeight As Single
Private mRulerOrientation As PL_Orientation
Private mRulerScaleMode As PL_ScaleMode
Private mRulerWidth As Single
Private mScreenDpi As Long

Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Sub DrawLabelingScaleUser()
    Dim txtMessage As String
    Dim oldSize As Long, hFont As Long, fontMem As Long, bold As Long, res As Long

    oldSize = picRuler.FontSize
    picRuler.FontSize = oldSize + 2
    txtMessage = "Bei gerdückter Strg-Taste auf Lineal klicken um Referenzmaß einzugeben."
    If mRulerOrientation = PL_HORIZONTAL Then
        picRuler.CurrentX = 20: picRuler.CurrentY = 6: picRuler.Print txtMessage;
        picRuler.Line (0, 0)-(0, plBREADTH), MarkerColor
    ElseIf mRulerOrientation = PL_VERTICAL Then
        Me.AutoRedraw = True
        hFont = CreateFont( _
            oldSize + 6, 0, -900, 0, bold, _
            picRuler.fontItalic, picRuler.fontUnderline, 0, 1, 4, &H10, _
            2, 4, picRuler.fontName)
        fontMem = SelectObject(picRuler.hDC, hFont)
        res = TextOut(picRuler.hDC, 14, 10, txtMessage, Len(txtMessage))
        res = SelectObject(picRuler.hDC, fontMem)
        res = DeleteObject(hFont)
        picRuler.Line (0, 0)-(plBREADTH, 0), MarkerColor
        Me.Refresh
    End If
    picRuler.FontSize = oldSize
End Sub

Public Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim i As Integer
    Dim screenDpi As Long, winLeftPx As Long, winTopPx As Long
    On Error GoTo Form_KeyDown_Error
    Select Case KeyCode
        Case vbKeyLeft
            Left = Left - LTwipsPerPixelX
            winLeftPx = Left \ LTwipsPerPixelX
            winTopPx = Top \ LTwipsPerPixelY
            screenDpi = GetDpiForPoint(winLeftPx, winTopPx)
            If screenDpi <> mScreenDpi Then Call ProcRefreshRuler(winLeftPx, Top \ winTopPx, screenDpi)
        Case vbKeyRight
            Left = Left + LTwipsPerPixelX
            winLeftPx = Left \ LTwipsPerPixelX
            winTopPx = Top \ LTwipsPerPixelY
            screenDpi = GetDpiForPoint(winLeftPx, winTopPx)
            If screenDpi <> mScreenDpi Then Call ProcRefreshRuler(winLeftPx, Top \ winTopPx, screenDpi)
        Case vbKeyUp
            Top = Top - LTwipsPerPixelY
            winLeftPx = Left \ LTwipsPerPixelX
            winTopPx = Top \ LTwipsPerPixelY
            screenDpi = GetDpiForPoint(winLeftPx, winTopPx)
            If screenDpi <> mScreenDpi Then Call ProcRefreshRuler(winLeftPx, Top \ winTopPx, screenDpi)
        Case vbKeyDown
            Top = Top + LTwipsPerPixelY
            winLeftPx = Left \ LTwipsPerPixelX
            winTopPx = Top \ LTwipsPerPixelY
            screenDpi = GetDpiForPoint(winLeftPx, winTopPx)
            If screenDpi <> mScreenDpi Then Call ProcRefreshRuler(winLeftPx, Top \ winTopPx, screenDpi)
        Case vbKeyM
            If mRulerOrientation = PL_HORIZONTAL Then
                For i = 1 To UBound(HMarker)
                    If TMarker = HMarker(i) Or TMarker = HMarker(i) - 1 Or TMarker = HMarker(i) + 1 Then
                        RemoveMarker i
                        GoTo REFRESH_MAG_GLASS
                    End If
                Next
            Else
                For i = 1 To UBound(VMarker)
                    If TMarker = VMarker(i) Or TMarker = VMarker(i) - 1 Or TMarker = VMarker(i) + 1 Then
                        RemoveMarker i
                        GoTo REFRESH_MAG_GLASS
                    End If
                Next
            End If
            SetMarker
        Case vbKeyS
            If Capture Is Nothing Then
                Set Capture = New frmCapture
                Capture.Show vbModeless, Me
            Else
                Unload Capture
                Set Capture = Nothing
            End If
        Case vbKeyF1
            ShellExec "https://docs.ww-a.de/doku.php/pixellineal:start", vbNormalFocus
            Exit Sub
        Case Else: Exit Sub
    End Select

REFRESH_MAG_GLASS:
    If MagGlass.Visible Then
        ForceRefresh = FORCE_REFRESH_RES
        TimerMagGlass_Timer
    End If
    Exit Sub

Form_KeyDown_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Ruler.Form_KeyDown." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Public Property Get Orientation() As PL_Orientation
    Orientation = mRulerOrientation
End Property

Public Property Let Orientation(ByVal vNewValue As PL_Orientation)
    Dim tCursorPos As POINTAPI
    Dim tDeltaPos As POINTAPI
    Dim X As Long, Y As Long

    mRulerOrientation = vNewValue
    GetCursorPos tCursorPos
    tDeltaPos.X = tCursorPos.X * LTwipsPerPixelX - Me.Left
    tDeltaPos.Y = tCursorPos.Y * LTwipsPerPixelY - Me.Top

    If mRulerOrientation = PL_HORIZONTAL Then
        Menu.mnuOrientation.Caption = "&Vertikal"
        X = (tCursorPos.X * LTwipsPerPixelX) - tDeltaPos.Y
        Y = (tCursorPos.Y * LTwipsPerPixelY) - tDeltaPos.X
    Else
        Menu.mnuOrientation.Caption = "&Horizontal"
        X = (tCursorPos.X * LTwipsPerPixelX) - tDeltaPos.Y
        Y = (tCursorPos.Y * LTwipsPerPixelY) - tDeltaPos.X
    End If
    If X < 0 Then X = 0
    If Y < 0 Then Y = 0
    Call ProcRefreshRuler(X, Y)
    X = GetMenu(Menu.hwnd)
    Y = GetSubMenu(X, 0&)
    If PrimaryScaleFactor = 1 Then
        SetMenuItemBitmaps Y, 0, MF_BYPOSITION, Menu.picMenuRuler(Abs(mRulerOrientation - 1)).Picture, Menu.picMenuRuler(Abs(mRulerOrientation - 1)).Picture
    Else
        Menu.SetScaledMenuIcon Y, 0, Menu.picMenuRuler(Abs(mRulerOrientation - 1)).Picture, Menu.picMenuRuler(Abs(mRulerOrientation - 1)).Picture
    End If
End Property

'Public Sub ProcRefreshRuler(x As Long, y As Long, Optional newScreenDpi As Long = -1)
'    Dim i As Long
'    Dim iZehner As Long
'    Dim ubMarker As Long
'    Dim sBeschriftung As String
'    'Debug.Print x, y
'
'    picRuler.Cls
'    If mRulerOrientation = PL_HORIZONTAL Then
'        Me.Move x, y, mRulerWidth * LTwipsPerPixelX, plBREADTH * LTwipsPerPixelY ' Breite des Lineals berechnen
'        picRuler.Move 0, 0, mRulerWidth, plBREADTH
'        For i = 2 To mRulerWidth Step 2 ' kleine Gradierungen setzen, werden bei allen Einstellungen benötigt
'            picRuler.Line (i - plZeroLine, 0)-(i - plZeroLine, 2)
'        Next i
'    Else
'        Me.Move x, y, plBREADTH * LTwipsPerPixelY, mRulerHeight * LTwipsPerPixelY ' Höhe des Lineals berechnen
'        picRuler.Move 0, 0, plBREADTH, mRulerHeight
'        For i = 2 To mRulerHeight Step 2 ' kleine Gradierungen setzen, werden bei allen Einstellungen benötigt
'            picRuler.Line (plBREADTH - 2, i - plZeroLine)-(plBREADTH, i - plZeroLine)
'        Next i
'    End If
'
'    Select Case RulerScaleMode
'        Case PL_PIXEL
'            If mRulerOrientation = PL_HORIZONTAL Then
'                For iZehner = 10 To mRulerWidth Step 10
'                    If iZehner Mod 100 <> 0 Then ' 5-er und 10-er setzen, bei 100-er siehe else
'                        picRuler.Line (iZehner - plZeroLine, 0)-(iZehner - plZeroLine, 6)
'                        picRuler.Line (iZehner - plZeroLine - 5, 2)-(iZehner - plZeroLine - 5, 4)
'                        picRuler.CurrentX = iZehner - plZeroLine - 2
'                        picRuler.CurrentY = 5
'                        sBeschriftung = Left$(Right$(CStr(iZehner), 2), 1)
'                        picRuler.Print sBeschriftung;
'                    Else ' bei 100-er, langer Strich, Text tiefer
'                        picRuler.Line (iZehner - plZeroLine, 0)-(iZehner - plZeroLine, 10)
'                        picRuler.Line (iZehner - plZeroLine - 5, 2)-(iZehner - plZeroLine - 5, 4)
'                        sBeschriftung = CStr(iZehner)
'                        picRuler.CurrentX = iZehner - picRuler.TextWidth(sBeschriftung) \ 2
'                        picRuler.CurrentY = 10
'                        picRuler.Print sBeschriftung;
'                    End If
'                Next iZehner
'                ' Marker
'                picRuler.Line (0, 0)-(0, plBREADTH), MarkerColor
'                ubMarker = UBound(HMarker)
'                For i = 1 To ubMarker
'                    picRuler.Line (HMarker(i), 0)-(HMarker(i), plBREADTH), MarkerColor
'                Next i
'            ElseIf mRulerOrientation = PL_VERTICAL Then
'                For iZehner = 10 To mRulerHeight Step 10
'                    If iZehner Mod 100 <> 0 Then ' 5-er und 10-er setzen, bei 100-er siehe else
'                        picRuler.Line (plBREADTH - 6, iZehner - plZeroLine)-(plBREADTH, iZehner - plZeroLine)
'                        picRuler.Line (plBREADTH - 3, iZehner - plZeroLine - 5)-(plBREADTH - 5, iZehner - plZeroLine - 5)
'                        sBeschriftung = Left$(Right$(CStr(iZehner), 2), 1)
'                        picRuler.CurrentX = 15 - picRuler.TextWidth(sBeschriftung)
'                        picRuler.CurrentY = iZehner - plZeroLine - 4
'                        picRuler.Print Left$(Right$(CStr(iZehner), 2), 1);
'                    Else ' bei 100-er, langer Strich, Text weiter rechts
'                        picRuler.Line (plBREADTH - 7, iZehner - plZeroLine)-(plBREADTH, iZehner - plZeroLine)
'                        picRuler.CurrentX = 0
'                        picRuler.CurrentY = iZehner - 4
'                        picRuler.Print iZehner;
'                    End If
'                Next iZehner
'                ' Marker
'                picRuler.Line (0, 0)-(plBREADTH, 0), MarkerColor
'                ubMarker = UBound(VMarker)
'                For i = 1 To ubMarker
'                    picRuler.Line (0, VMarker(i))-(plBREADTH, VMarker(i)), MarkerColor
'                Next i
'            End If
'
'        Case PL_TWIPS
'            If mRulerOrientation = PL_HORIZONTAL Then
'                ' optimale Beschriftung berechnen
'                For i = Abs(RulerScaleMulti) * 10 To mRulerWidth * Abs(RulerScaleMulti) Step Abs(RulerScaleMulti)
'                    If i Mod 100 = 0 Then Exit For
'                Next i
'                picRuler.CurrentX = 2: picRuler.CurrentY = 13: picRuler.Print "x100";
'                i = i / Abs(RulerScaleMulti)
'                For iZehner = i To mRulerWidth Step i
'                    picRuler.Line (iZehner - plZeroLine, 0)-(iZehner - plZeroLine, 6)
'                    picRuler.CurrentY = 5
'                    sBeschriftung = CStr((iZehner * Abs(RulerScaleMulti)) \ 100)
'                    picRuler.CurrentX = iZehner - picRuler.TextWidth(sBeschriftung) \ 2
'                    picRuler.Print sBeschriftung;
'                Next iZehner
'                ' Marker
'                picRuler.Line (0, 0)-(0, plBREADTH), MarkerColor
'                ubMarker = UBound(HMarker)
'                For i = 1 To ubMarker
'                    picRuler.Line (HMarker(i), 0)-(HMarker(i), plBREADTH), MarkerColor
'                Next i
'            ElseIf mRulerOrientation = PL_VERTICAL Then
'                ' optimale Beschriftung berechnen
'                For i = Abs(RulerScaleMulti) * 10 To mRulerHeight * Abs(RulerScaleMulti) Step Abs(RulerScaleMulti)
'                    If i Mod 100 = 0 Then Exit For
'                Next i
'                picRuler.CurrentX = 1: picRuler.CurrentY = 1: picRuler.Print "x100";
'                i = i / Abs(RulerScaleMulti)
'                For iZehner = i To mRulerHeight Step i
'                    picRuler.Line (plBREADTH - 6, iZehner - plZeroLine)-(plBREADTH, iZehner - plZeroLine)
'                    sBeschriftung = CStr(Fix(iZehner * Abs(RulerScaleMulti)) \ 100)
'                    picRuler.CurrentX = 15 - picRuler.TextWidth(sBeschriftung)
'                    picRuler.CurrentY = iZehner - plZeroLine - 4
'                    picRuler.Print sBeschriftung;
'                Next iZehner
'                ' Marker
'                picRuler.Line (0, 0)-(plBREADTH, 0), MarkerColor
'                ubMarker = UBound(VMarker)
'                For i = 1 To ubMarker
'                    picRuler.Line (0, VMarker(i))-(plBREADTH, VMarker(i)), MarkerColor
'                Next i
'            End If
'
'        Case PL_USER
'            If RulerScaleMulti = -1 Then ' Benutzerdefinierter Maßstab ist noch nicht festgelegt
'                DrawLabelingScaleUser
'                Exit Sub
'            End If
'
'            If mRulerOrientation = PL_HORIZONTAL Then
'                For iZehner = 10 To mRulerWidth Step 10
'                    If iZehner Mod 100 <> 0 Then
'                        picRuler.Line (iZehner - plZeroLine, 0)-(iZehner - plZeroLine, 6)
'                        picRuler.Line (iZehner - plZeroLine - 5, 2)-(iZehner - plZeroLine - 5, 4)
'                        picRuler.CurrentX = iZehner - plZeroLine - 2
'                        picRuler.CurrentY = 5
'                    Else
'                        picRuler.Line (iZehner - plZeroLine, 0)-(iZehner - plZeroLine, 10)
'                        picRuler.Line (iZehner - plZeroLine - 5, 2)-(iZehner - plZeroLine - 5, 4)
'                        sBeschriftung = Round(iZehner * Abs(RulerScaleMulti), RulerScaleDec)
'                        picRuler.CurrentX = iZehner - picRuler.TextWidth(sBeschriftung) \ 2
'                        picRuler.CurrentY = 10
'                        picRuler.Print sBeschriftung;
'                    End If
'                Next iZehner
'                ' Marker
'                picRuler.Line (0, 0)-(0, plBREADTH), MarkerColor
'                ubMarker = UBound(HMarker)
'                For i = 1 To ubMarker
'                    picRuler.Line (HMarker(i), 0)-(HMarker(i), plBREADTH), MarkerColor
'                Next i
'            ElseIf mRulerOrientation = PL_VERTICAL Then
'                For iZehner = 10 To mRulerHeight Step 10
'                    If iZehner Mod 100 <> 0 Then
'                        picRuler.Line (plBREADTH - 6, iZehner - plZeroLine)-(plBREADTH, iZehner - plZeroLine)
'                        picRuler.Line (plBREADTH - 3, iZehner - plZeroLine - 5)-(plBREADTH - 5, iZehner - plZeroLine - 5)
'                    Else
'                        picRuler.Line (plBREADTH - 7, iZehner - plZeroLine)-(plBREADTH, iZehner - plZeroLine)
'                        picRuler.CurrentX = 0
'                        picRuler.CurrentY = iZehner - 4
'                        picRuler.Print Round(iZehner * Abs(RulerScaleMulti), RulerScaleDec);
'                    End If
'                Next iZehner
'                ' Marker
'                picRuler.Line (0, 0)-(plBREADTH, 0), MarkerColor
'                ubMarker = UBound(VMarker)
'                For i = 1 To ubMarker
'                    picRuler.Line (0, VMarker(i))-(plBREADTH, VMarker(i)), MarkerColor
'                Next i
'            End If
'    End Select
'    If newScreenDpi >= 0 And newScreenDpi <> mScreenDpi Then
'        mScreenDpi = newScreenDpi
'        Debug.Print "newScreenDpi:" & newScreenDpi
'    End If
'End Sub

Public Sub ProcRefreshRuler(X As Long, Y As Long, Optional newScreenDpi As Long = -1)
    Dim i As Long
    Dim iZehner As Long
    Dim ubMarker As Long
    Dim sBeschriftung As String
    Dim scaleF As Single
    Dim maxUnits As Long
    Dim u As Long, px As Long, px5 As Long
    Dim smallStep As Long

    If newScreenDpi > 0 And newScreenDpi <> mScreenDpi Then
        mScreenDpi = newScreenDpi
    End If
    If mScreenDpi <= 0 Then mScreenDpi = 96
    scaleF = mScreenDpi / 96!
    If DpiMode = 0 Then scaleF = 1!

    ' Kleine Gradierung:
    ' - Bei 100 % (scaleF = 1): jeden 2. Pixel zeichnen
    ' - Ab 150 % (scaleF >= 1.5): jeden 1. logischen Pixel zeichnen
    ' - Dazwischen (z. B. 125 %): kleine Gradierung weglassen (smallStep = 0)
    If scaleF = 1! Then
        smallStep = 2
    ElseIf scaleF >= 1.5! Then
        smallStep = 1
    Else
        smallStep = 0
    End If

    picRuler.Cls
    If mRulerOrientation = PL_HORIZONTAL Then
        Me.Move X, Y, mRulerWidth * LTwipsPerPixelX, plBREADTH * LTwipsPerPixelY ' Breite des Lineals berechnen
        picRuler.Move 0, 0, mRulerWidth, plBREADTH
        maxUnits = CLng(mRulerWidth / scaleF)
        If smallStep > 0 Then
            For u = smallStep To maxUnits Step smallStep ' kleine Gradierungen setzen
                px = CLng(u * scaleF) - plZeroLine
                picRuler.Line (px, 0)-(px, 2)
            Next u
        End If
    Else
        Me.Move X, Y, plBREADTH * LTwipsPerPixelY, mRulerHeight * LTwipsPerPixelY ' Höhe des Lineals berechnen
        picRuler.Move 0, 0, plBREADTH, mRulerHeight
        maxUnits = CLng(mRulerHeight / scaleF)
        If smallStep > 0 Then
            For u = smallStep To maxUnits Step smallStep ' kleine Gradierungen setzen
                px = CLng(u * scaleF) - plZeroLine
                picRuler.Line (plBREADTH - 2, px)-(plBREADTH, px)
            Next u
        End If
    End If

Select Case RulerScaleMode
        Case PL_PIXEL
            If mRulerOrientation = PL_HORIZONTAL Then
                For iZehner = 10 To maxUnits Step 10
                    px = CLng(iZehner * scaleF) - plZeroLine
                    px5 = CLng((iZehner - 5) * scaleF) - plZeroLine
                    If iZehner Mod 100 <> 0 Then ' 5-er und 10-er setzen, bei 100-er siehe else
                        picRuler.Line (px, 0)-(px, 6)
                        picRuler.Line (px5, IIf(smallStep = 0, 0, 2))-(px5, 4)
                        picRuler.CurrentX = px - 2
                        picRuler.CurrentY = 5
                        sBeschriftung = Left$(Right$(CStr(iZehner), 2), 1)
                        picRuler.Print sBeschriftung;
                    Else ' bei 100-er, langer Strich, Text tiefer
                        picRuler.Line (px, 0)-(px, 10)
                        picRuler.Line (px5, IIf(smallStep = 0, 0, 2))-(px5, 4)
                        sBeschriftung = CStr(iZehner)
                        picRuler.CurrentX = CLng(iZehner * scaleF) - picRuler.TextWidth(sBeschriftung) \ 2
                        picRuler.CurrentY = 10
                        picRuler.Print sBeschriftung;
                    End If
                Next iZehner
                ' Marker
                picRuler.Line (0, 0)-(0, plBREADTH), MarkerColor
                ubMarker = UBound(HMarker)
                For i = 1 To ubMarker
                    picRuler.Line (HMarker(i), 0)-(HMarker(i), plBREADTH), MarkerColor
                Next i
            ElseIf mRulerOrientation = PL_VERTICAL Then
                For iZehner = 10 To maxUnits Step 10
                    px = CLng(iZehner * scaleF) - plZeroLine
                    px5 = CLng((iZehner - 5) * scaleF) - plZeroLine
                    If iZehner Mod 100 <> 0 Then ' 5-er und 10-er setzen, bei 100-er siehe else
                        picRuler.Line (plBREADTH - 6, px)-(plBREADTH, px)
                        picRuler.Line (plBREADTH - 5, px5)-(IIf(smallStep = 0, plBREADTH, plBREADTH - 3), px5)
                        sBeschriftung = Left$(Right$(CStr(iZehner), 2), 1)
                        picRuler.CurrentX = 15 - picRuler.TextWidth(sBeschriftung)
                        picRuler.CurrentY = px - 4
                        picRuler.Print sBeschriftung;
                    Else ' bei 100-er, langer Strich, Text weiter rechts
                        picRuler.Line (plBREADTH - 7, px)-(plBREADTH, px)
                        picRuler.Line (plBREADTH - 5, px5)-(IIf(smallStep = 0, plBREADTH, plBREADTH - 3), px5)
                        picRuler.CurrentX = 0
                        picRuler.CurrentY = CLng(iZehner * scaleF) - 4
                        picRuler.Print iZehner;
                    End If
                Next iZehner
                ' Marker
                picRuler.Line (0, 0)-(plBREADTH, 0), MarkerColor
                ubMarker = UBound(VMarker)
                For i = 1 To ubMarker
                    picRuler.Line (0, VMarker(i))-(plBREADTH, VMarker(i)), MarkerColor
                Next i
            End If

        Case PL_TWIPS
            If mRulerOrientation = PL_HORIZONTAL Then
                ' optimale Beschriftung berechnen
                For i = Abs(RulerScaleMulti) * 10 To maxUnits * Abs(RulerScaleMulti) Step Abs(RulerScaleMulti)
                    If i Mod 100 = 0 Then Exit For
                Next i
                picRuler.CurrentX = 2: picRuler.CurrentY = 13: picRuler.Print "x100";
                i = i / Abs(RulerScaleMulti)
                For iZehner = i To maxUnits Step i
                    px = CLng(iZehner * scaleF) - plZeroLine
                    picRuler.Line (px, 0)-(px, 6)
                    picRuler.CurrentY = 5
                    sBeschriftung = CStr((iZehner * Abs(RulerScaleMulti)) \ 100)
                    picRuler.CurrentX = CLng(iZehner * scaleF) - picRuler.TextWidth(sBeschriftung) \ 2
                    picRuler.Print sBeschriftung;
                Next iZehner
                ' Marker
                picRuler.Line (0, 0)-(0, plBREADTH), MarkerColor
                ubMarker = UBound(HMarker)
                For i = 1 To ubMarker
                    picRuler.Line (HMarker(i), 0)-(HMarker(i), plBREADTH), MarkerColor
                Next i
            ElseIf mRulerOrientation = PL_VERTICAL Then
                ' optimale Beschriftung berechnen
                For i = Abs(RulerScaleMulti) * 10 To maxUnits * Abs(RulerScaleMulti) Step Abs(RulerScaleMulti)
                    If i Mod 100 = 0 Then Exit For
                Next i
                picRuler.CurrentX = 1: picRuler.CurrentY = 1: picRuler.Print "x100";
                i = i / Abs(RulerScaleMulti)
                For iZehner = i To maxUnits Step i
                    px = CLng(iZehner * scaleF) - plZeroLine
                    picRuler.Line (plBREADTH - 6, px)-(plBREADTH, px)
                    sBeschriftung = CStr(Fix(iZehner * Abs(RulerScaleMulti)) \ 100)
                    picRuler.CurrentX = 15 - picRuler.TextWidth(sBeschriftung)
                    picRuler.CurrentY = px - 4
                    picRuler.Print sBeschriftung;
                Next iZehner
                ' Marker
                picRuler.Line (0, 0)-(plBREADTH, 0), MarkerColor
                ubMarker = UBound(VMarker)
                For i = 1 To ubMarker
                    picRuler.Line (0, VMarker(i))-(plBREADTH, VMarker(i)), MarkerColor
                Next i
            End If

        Case PL_USER
            If RulerScaleMulti = -1 Then ' Benutzerdefinierter Maßstab ist noch nicht festgelegt
                DrawLabelingScaleUser
                Exit Sub
            End If

            If mRulerOrientation = PL_HORIZONTAL Then
                For iZehner = 10 To maxUnits Step 10
                    px = CLng(iZehner * scaleF) - plZeroLine
                    px5 = CLng((iZehner - 5) * scaleF) - plZeroLine
                    If iZehner Mod 100 <> 0 Then
                        picRuler.Line (px, 0)-(px, 6)
                        picRuler.Line (px5, IIf(smallStep = 0, 0, 2))-(px5, 4)
                        picRuler.CurrentX = px - 2
                        picRuler.CurrentY = 5
                    Else
                        picRuler.Line (px, 0)-(px, 10)
                        picRuler.Line (px5, IIf(smallStep = 0, 0, 2))-(px5, 4)
                        sBeschriftung = Round(iZehner * Abs(RulerScaleMulti), RulerScaleDec)
                        picRuler.CurrentX = CLng(iZehner * scaleF) - picRuler.TextWidth(sBeschriftung) \ 2
                        picRuler.CurrentY = 10
                        picRuler.Print sBeschriftung;
                    End If
                Next iZehner
                ' Marker
                picRuler.Line (0, 0)-(0, plBREADTH), MarkerColor
                ubMarker = UBound(HMarker)
                For i = 1 To ubMarker
                    picRuler.Line (HMarker(i), 0)-(HMarker(i), plBREADTH), MarkerColor
                Next i
            ElseIf mRulerOrientation = PL_VERTICAL Then
                For iZehner = 10 To maxUnits Step 10
                    px = CLng(iZehner * scaleF) - plZeroLine
                    px5 = CLng((iZehner - 5) * scaleF) - plZeroLine
                    If iZehner Mod 100 <> 0 Then
                        picRuler.Line (plBREADTH - 6, px)-(plBREADTH, px)
                        picRuler.Line (plBREADTH - 5, px5)-(IIf(smallStep = 0, plBREADTH, plBREADTH - 3), px5)
                    Else
                        picRuler.Line (plBREADTH - 7, px)-(plBREADTH, px)
                        picRuler.Line (plBREADTH - 5, px5)-(IIf(smallStep = 0, plBREADTH, plBREADTH - 3), px5)
                        picRuler.CurrentX = 0
                        picRuler.CurrentY = CLng(iZehner * scaleF) - 4
                        picRuler.Print Round(iZehner * Abs(RulerScaleMulti), RulerScaleDec);
                    End If
                Next iZehner
                ' Marker
                picRuler.Line (0, 0)-(plBREADTH, 0), MarkerColor
                ubMarker = UBound(VMarker)
                For i = 1 To ubMarker
                    picRuler.Line (0, VMarker(i))-(plBREADTH, VMarker(i)), MarkerColor
                Next i
            End If
    End Select
End Sub

Public Sub RemoveMarker(i As Integer)
    Dim j As Long, ubMarker As Long

    If mRulerOrientation = PL_HORIZONTAL Then
        ubMarker = UBound(HMarker) - 1
        For j = i To ubMarker
            HMarker(j) = HMarker(j + 1)
        Next j
        ReDim Preserve HMarker(ubMarker)
    Else
        ubMarker = UBound(VMarker) - 1
        For j = i To ubMarker
            VMarker(j) = VMarker(j + 1)
        Next j
        ReDim Preserve VMarker(ubMarker)
    End If

    ProcRefreshRuler Left, Top
    TMarker = 0
End Sub

Public Property Get RulerScaleMode() As PL_ScaleMode
    RulerScaleMode = mRulerScaleMode
End Property

Public Property Let RulerScaleMode(ByVal vNewValue As PL_ScaleMode)
    If vNewValue > PL_USER Or vNewValue < PL_PIXEL Then vNewValue = PL_PIXEL
    mRulerScaleMode = vNewValue
    If vNewValue = PL_TWIPS Then
        If mRulerOrientation = PL_HORIZONTAL Then RulerScaleMulti = LTwipsPerPixelX Else RulerScaleMulti = LTwipsPerPixelY
    ElseIf vNewValue = PL_PIXEL Then
        RulerScaleMulti = 1
    End If
End Property

Public Sub SetMarker()
    If mRulerOrientation = PL_HORIZONTAL Then
        ReDim Preserve HMarker(UBound(HMarker) + 1)
        HMarker(UBound(HMarker)) = TMarker
    Else ' Vertikal
        ReDim Preserve VMarker(UBound(VMarker) + 1)
        VMarker(UBound(VMarker)) = TMarker
    End If
    ProcRefreshRuler Left, Top
    TMarker = 0
End Sub

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Sub Form_Load()
    Dim lCurrentStyle As Long
    Dim iTransparencyRuler As Integer

    On Error GoTo Form_Load_Error
    PrimaryScreenDpi = GetPrimaryScreenDpi()
    PrimaryScaleFactor = GetPrimaryScaleFactor()
    'Set Menu = New frmMenu
    Load Menu
'    If CloseApp Then
'        Unload Me
'        Exit Sub
'    End If
    LTwipsPerPixelX = Screen.TwipsPerPixelX
    LTwipsPerPixelY = Screen.TwipsPerPixelY
    LScreenWidth = Screen.Width \ LTwipsPerPixelY
    LScreenHeight = Screen.Height \ LTwipsPerPixelY
    mRulerWidth = LScreenWidth
    mRulerHeight = LScreenHeight
    RulerScaleMulti = 1

    ReDim ColorCollection(0)
    ReDim HMarker(0)
    ReDim VMarker(0)
    ColorCollection(0) = -1

    On Error Resume Next
    MarkerColor = CLng(GetSetting(App.Title, "Options", "MarkColor", RGB(255, 0, 0)))
    With picRuler
        With .Font
            .Name = GetSetting(App.Title, "Options", "FontName", "Arial")
            .bold = GetSetting(App.Title, "Options", "FontBold", 0)
            .Italic = GetSetting(App.Title, "Options", "FontItalic", 0)
            .Underline = GetSetting(App.Title, "Options", "FontUnderline", 0)
            .Strikethrough = GetSetting(App.Title, "Options", "FontStrikethru", 0)
            .Size = GetSetting(App.Title, "Options", "FontSize", 6)
        End With
        .backColor = CLng(GetSetting(App.Title, "Options", "BackColor", RGB(255, 255, 231)))
        .ForeColor = CLng(GetSetting(App.Title, "Options", "ForeColor", RGB(132, 132, 132)))
    End With
    RulerScaleMode = GetSetting(App.Title, "Options", "ScaleMode", PL_PIXEL)
    If RulerScaleMode > PL_TWIPS Then RulerScaleMode = PL_PIXEL
    iTransparencyRuler = GetSetting(App.Title, "Options", "TransparencyRuler", 0)
    If iTransparencyRuler > 0 Then Call Menu.mnuTransparencyRuler_Click(iTransparencyRuler)

    On Error GoTo Form_Load_Error
    lCurrentStyle = GetWindowLong(Me.hwnd, GWL_STYLE)
    Call SetWindowLong(Me.hwnd, GWL_STYLE, lCurrentStyle And Not WS_BORDER)
    mRulerOrientation = PL_HORIZONTAL
    SetWindowPos hwnd, HWND_TOPMOST, 0, LScreenHeight \ 2, LScreenWidth, plBREADTH, 0&
    Call GetAsyncKeyState(VK_LBUTTON) ' initialisieren
    ProcRefreshRuler Left, Top, PrimaryScreenDpi
    Exit Sub

Form_Load_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Ruler.Form_Load." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub Form_Resize()
    If mRulerOrientation = PL_HORIZONTAL Then
        mRulerWidth = ScaleWidth
        If mRulerWidth < 100 Then mRulerWidth = 100
        picRuler.Width = mRulerWidth
        If mRulerWidth < LScreenHeight Then mRulerHeight = mRulerWidth
    Else
        mRulerHeight = ScaleHeight
        If mRulerHeight < 100 Then mRulerHeight = 100
        picRuler.Height = mRulerHeight
        If mRulerHeight > mRulerWidth Then mRulerWidth = mRulerHeight
    End If
    mRedrawRequired = True
End Sub

Private Sub Form_Unload(cancel As Integer)
    Dim f As Form
    Dim regPlScale As PL_ScaleMode

    On Error Resume Next
    TimerMagGlass.Enabled = False
    
    For Each f In Forms
        If Not f Is Me Then Unload f
    Next
    Set f = Nothing
    
    modGdiPlus.TerminateGDI
    regPlScale = GetSetting(App.Title, "Options", "ScaleMode", PL_PIXEL)

    If mRulerScaleMode = PL_TWIPS And regPlScale = PL_PIXEL Or mRulerScaleMode = PL_PIXEL And regPlScale = PL_TWIPS Or regPlScale > PL_TWIPS Then
        regPlScale = mRulerScaleMode
        If regPlScale > PL_TWIPS Then regPlScale = PL_PIXEL
        SaveSetting App.Title, "Options", "ScaleMode", regPlScale
    End If
    
    If Len(SessionToken) Then modMain.CloseCloudUploadSession
    
    Set Menu = Nothing
    Set Ruler = Nothing
    Set MagGlass = Nothing
    Set Capture = Nothing
End Sub

Private Sub picRuler_DblClick()
    On Error GoTo picRuler_DblClick_Error
    Orientation = Abs(Orientation - 1)
    Exit Sub

picRuler_DblClick_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler: " & Err.Number & vbCrLf & _
           "Beschreibung: " & Err.Description & vbCrLf & _
           "Quelle: Ruler.picRuler_DblClick." & Erl & vbCrLf & Err.Source, _
           vbCritical
End Sub

Private Sub picRuler_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Long
    Dim isKeyCtrl As Boolean
    Dim ubMarker As Long
    Dim MousePosition As MousePos
    Dim tCursorPos As POINTAPI
    Dim rc As RECT
    Dim winLeftPx As Long, winTopPx As Long
    Dim screenDpi As Long

    If Button = vbLeftButton Then
        isKeyCtrl = CBool(GetAsyncKeyState(vbKeyControl) And KEY_PRESSED)
        If isKeyCtrl <> 0 And RulerScaleMode = PL_USER Then
            Call SetScaleUser(X, Y)
        Else
            MousePosition = GetMousePos(Me, X, Y, 5)
            ReleaseCapture
            If mRulerOrientation = PL_HORIZONTAL And (MousePosition = mpRight) Then
                PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_Right, 0&
                mRedrawRequired = True
            ElseIf mRulerOrientation = PL_VERTICAL And (MousePosition = mpBottom) Then
                PostMessage hwnd, WM_SYSCOMMAND, SC_SIZE_Bottom, 0&
                mRedrawRequired = True
            Else
                SendMessage hwnd, WM_NCLBUTTONDOWN, HTCAPTION, 0
                ' SendMessage kehrt erst zurück, wenn die Maustaste losgelassen wurde:
                If GetWindowRect(Me.hwnd, rc) <> 0 Then
                    winLeftPx = rc.Left
                    winTopPx = rc.Top
                Else
                    winLeftPx = Me.Left \ LTwipsPerPixelX
                    winTopPx = Me.Top \ LTwipsPerPixelY
                End If
                screenDpi = GetDpiForPoint(winLeftPx, winTopPx)
                If screenDpi <> mScreenDpi Then Call ProcRefreshRuler(Left, Top, screenDpi)
            End If
        End If
    ElseIf Button = vbRightButton Then
        If ColorCollection(0) = -1 Then
            Menu.mnuColorCollection.Enabled = False
        Else
            Menu.mnuColorCollection.Enabled = True
        End If
        ' Marker Menü einstellen auf setzen oder entfernen
        If mRulerOrientation = PL_HORIZONTAL Then
            ubMarker = UBound(HMarker)
            For i = 1 To ubMarker
                If X = HMarker(i) Or X = HMarker(i) - 1 Or X = HMarker(i) + 1 Then
                    Menu.mnuMarker.Caption = "Markierer entfernen"
                    Menu.mnuMarker.Tag = i
                    i = 0
                    Exit For
                End If
            Next i
            If i > 0 Then
                Menu.mnuMarker.Caption = "Markierer setzen          M"
                Menu.mnuMarker.Tag = "+"
            End If
            TMarker = X ' X-Pos zwischenspeichern, damit er in frmMenu abrufbar wird
        Else
            ubMarker = UBound(VMarker)
            For i = 1 To ubMarker
                If Y = VMarker(i) Or Y = VMarker(i) - 1 Or Y = VMarker(i) + 1 Then
                    Menu.mnuMarker.Caption = "Markierer entfernen"
                    Menu.mnuMarker.Tag = i
                    i = 0
                    Exit For
                End If
            Next i
            If i > 0 Then
                Menu.mnuMarker.Caption = "Markierer setzen          M"
                Menu.mnuMarker.Tag = "+"
            End If
            TMarker = Y ' Y-Pos zwischenspeichern, damit er in frmMenu abrufbar wird
        End If
        With Menu
            .mnuScaleMode(PL_RULER).Visible = False
            .mnuScaleMode(PL_USER).Checked = (mRulerScaleMode = PL_USER)
            .mnuScaleMode(PL_TWIPS).Checked = (mRulerScaleMode = PL_TWIPS)
            .mnuScaleMode(PL_PIXEL).Checked = (mRulerScaleMode = PL_PIXEL)
            .mnuScale.Tag = "Ruler"
            .SetRulerColors
            PopupMenu .MRuler
        End With
    ElseIf Button = vbMiddleButton Then
        GetCursorPos tCursorPos
        Me.Move tCursorPos.X * LTwipsPerPixelX, tCursorPos.Y * LTwipsPerPixelY
    End If
End Sub



Private Sub picRuler_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim MousePosition As MousePos
    Dim scaleF As Single

    If mScreenDpi <= 0 Then mScreenDpi = 96
    scaleF = mScreenDpi / 96!
    If DpiMode = 0 Then scaleF = 1!

    MousePosition = GetMousePos(Me, X, Y, 5)
    If mRulerOrientation = PL_HORIZONTAL And (MousePosition = mpRight) Then
        picRuler.MousePointer = vbSizeWE
    ElseIf mRulerOrientation = PL_VERTICAL And (MousePosition = mpBottom) Then
        picRuler.MousePointer = vbSizeNS
    Else
        picRuler.MousePointer = vbCustom
        If mRulerOrientation = PL_HORIZONTAL Then
            picRuler.ToolTipText = Round(((X + plZeroLine) / scaleF) * Abs(RulerScaleMulti), RulerScaleDec)
            TMarker = X ' X-Pos in physischen Pixeln zwischenspeichern, damit er mit der M-Taste abrufbar wird
        Else
            picRuler.ToolTipText = Round(((Y + plZeroLine) / scaleF) * Abs(RulerScaleMulti), RulerScaleDec)
            TMarker = Y ' Y-Pos in physischen Pixeln zwischenspeichern, damit er mit der M-Taste abrufbar wird
        End If
    End If
End Sub

Private Sub SetScaleUser(X As Single, Y As Single)
    Dim benutzerwert As Double
    Dim benutzerwertStr As String
    Dim eingabeok As Boolean
    Dim prompt As String
    Dim decChr As String
    Dim i As Integer
    Dim scaleF As Single

    If mScreenDpi <= 0 Then mScreenDpi = 96
    scaleF = mScreenDpi / 96!
    If DpiMode = 0 Then scaleF = 1!

    decChr = mid$(CStr(1.5), 2, 1)
    prompt = "Bitte Referenzwert eingeben (1-10000):"
    While Not eingabeok
        benutzerwertStr = Trim$(InputBox(prompt, "Referenzwert", benutzerwertStr))
        On Error Resume Next
        benutzerwert = CDbl(benutzerwertStr)
        If Err Or benutzerwert < 1 Or benutzerwert > 10000 Then
            Err.Clear
            prompt = "Ihre Eingabe kann nicht als gültige positive Zahl interpretiert werden. Bitte wiederholen Sie Ihre Eingabe:" & vbCrLf & "(1-10000)"
        Else
            eingabeok = True
            If mRulerOrientation = PL_HORIZONTAL Then
                RulerScaleMulti = Round(benutzerwert / ((X + 1) / scaleF), 2)
            Else
                RulerScaleMulti = Round(benutzerwert / ((Y + 1) / scaleF), 2)
            End If
            benutzerwertStr = CStr(RulerScaleMulti)
            i = InStr(benutzerwertStr, decChr)
            If i > 0 Then RulerScaleDec = Len(mid$(benutzerwertStr, i + 1)) Else RulerScaleDec = 0
            ProcRefreshRuler Ruler.Left, Ruler.Top
            Exit Sub
        End If
    Wend
End Sub


'Private Sub SetScaleUser(x As Single, y As Single)
'    Dim benutzerwert As Double
'    Dim benutzerwertStr As String
'    Dim eingabeok As Boolean
'    Dim prompt As String
'    Dim decChr As String
'    Dim i As Integer
'
'    decChr = mid$(CStr(1.5), 2, 1)
'    prompt = "Bitte Referenzwert eingeben (1-10000):"
'    While Not eingabeok
'        benutzerwertStr = Trim$(InputBox(prompt, "Referenzwert", benutzerwertStr))
'        On Error Resume Next
'        benutzerwert = CDbl(benutzerwertStr)
'        If Err Or benutzerwert < 1 Or benutzerwert > 10000 Then
'            Err.Clear
'            prompt = "Ihre Eingabe kann nicht als gültige positive Zahl interpretiert werden. Bitte wiederholen Sie Ihre Eingabe:" & vbCrLf & "(1-10000)"
'        Else
'            eingabeok = True
'            If mRulerOrientation = PL_HORIZONTAL Then
'                RulerScaleMulti = Round(benutzerwert / (x + 1), 2)
'            Else
'                RulerScaleMulti = Round(benutzerwert / (y + 1), 2)
'            End If
'            benutzerwertStr = CStr(RulerScaleMulti)
'            i = InStr(benutzerwertStr, decChr)
'            If i > 0 Then RulerScaleDec = Len(mid$(benutzerwertStr, i + 1)) Else RulerScaleDec = 0
'            ProcRefreshRuler Ruler.Left, Ruler.Top
'            Exit Sub
'        End If
'    Wend
'End Sub



Private Sub TimerMagGlass_Timer()
    Dim tCursorPos As POINTAPI
    Dim lPxColor As Long
    Static tCursorPos0 As POINTAPI

'    If modMain.CloseApp Then
'        TimerMagGlass.Enabled = False
'        Unload Me
'    End If

    GetCursorPos tCursorPos
    ' Strg+C untersuchen
    If CBool(GetAsyncKeyState(vbKeyControl) And KEY_PRESSED) And GetAsyncKeyState(VK_MBUTTON) Then
        Ruler.Move tCursorPos.X * LTwipsPerPixelX, tCursorPos.Y * LTwipsPerPixelY
        Call GetAsyncKeyState(VK_LBUTTON)
    ElseIf CBool(GetAsyncKeyState(vbKeyControl) And KEY_PRESSED) And CBool(GetAsyncKeyState(vbKeyMenu) And KEY_PRESSED) And CBool(GetAsyncKeyState(vbKeyShift) And KEY_PRESSED) Then
        lPxColor = GetPxColor(tCursorPos)
        CopyRGB lPxColor
        Exit Sub
    End If
    
    If MagGlass.Visible Then
        If (tCursorPos0.X = tCursorPos.X And tCursorPos0.Y = tCursorPos.Y) Then ' keine Änderung der Mauszeigerposition
            ForceRefresh = ForceRefresh - 1
        Else
            ForceRefresh = FORCE_REFRESH_RES
        End If
        If ForceRefresh < 1 Then
            ForceRefresh = -1
            Sleep 50
            Exit Sub
        End If
        MagGlass.PrintMagGlass tCursorPos
    End If

    
    If Not MagColor Is Nothing Then MagColor.PrintMagColor tCursorPos

    Call CopyMemory(tCursorPos0, tCursorPos, LenB(tCursorPos))
    If mRedrawRequired Then
        mRedrawRequired = False
        ProcRefreshRuler Left, Top
    End If
End Sub

