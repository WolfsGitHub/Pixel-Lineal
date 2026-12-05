VERSION 5.00
Begin VB.Form frmPrintPreview 
   Caption         =   "Druckvorschau"
   ClientHeight    =   8016
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   8004
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.4
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Print.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   668
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   667
   StartUpPosition =   1  'Fenstermitte
   Begin VB.PictureBox picStatusbar 
      Align           =   2  'Unten ausrichten
      AutoRedraw      =   -1  'True
      BackColor       =   &H00F0F0F0&
      BorderStyle     =   0  'Kein
      Height          =   315
      Left            =   0
      ScaleHeight     =   26
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   667
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   7704
      Width           =   8004
      Begin VB.Label lblPrinterInfo 
         BackStyle       =   0  'Transparent
         Caption         =   "Drucker:"
         Height          =   192
         Left            =   120
         TabIndex        =   14
         Top             =   48
         Width           =   1800
      End
   End
   Begin VB.PictureBox picToolbar 
      Align           =   3  'Links ausrichten
      Appearance      =   0  '2D
      BackColor       =   &H00F2F2F2&
      BorderStyle     =   0  'Kein
      ForeColor       =   &H80000008&
      Height          =   7704
      Left            =   0
      ScaleHeight     =   642
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   240
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   2880
      Begin VB.CommandButton cmdFitToPage 
         Caption         =   "Auf &Seitengröße anpassen"
         Height          =   336
         Left            =   120
         TabIndex        =   3
         Top             =   480
         Width           =   2640
      End
      Begin VB.TextBox txtLeft 
         Alignment       =   1  'Rechts
         Height          =   300
         Left            =   1200
         MaxLength       =   6
         TabIndex        =   10
         Text            =   "0"
         Top             =   3060
         Width           =   840
      End
      Begin VB.TextBox txtTop 
         Alignment       =   1  'Rechts
         Height          =   300
         Left            =   1200
         MaxLength       =   6
         TabIndex        =   9
         Text            =   "0"
         Top             =   2640
         Width           =   840
      End
      Begin VB.TextBox txtScaleY 
         Alignment       =   1  'Rechts
         Height          =   300
         Left            =   1200
         MaxLength       =   6
         TabIndex        =   8
         Text            =   "100"
         Top             =   2220
         Width           =   840
      End
      Begin VB.TextBox txtScaleX 
         Alignment       =   1  'Rechts
         Height          =   300
         Left            =   1200
         MaxLength       =   6
         TabIndex        =   7
         Text            =   "100"
         Top             =   1800
         Width           =   840
      End
      Begin VB.TextBox txtHeight 
         Alignment       =   1  'Rechts
         Height          =   300
         Left            =   1200
         MaxLength       =   6
         TabIndex        =   6
         Text            =   "100"
         Top             =   1380
         Width           =   840
      End
      Begin VB.TextBox txtWidth 
         Alignment       =   1  'Rechts
         Height          =   300
         Left            =   1200
         MaxLength       =   6
         TabIndex        =   5
         Text            =   "100"
         Top             =   960
         Width           =   840
      End
      Begin VB.CommandButton cmdCancel 
         Cancel          =   -1  'True
         Caption         =   "Abbrechen"
         Height          =   336
         Left            =   1500
         TabIndex        =   12
         Top             =   7284
         Width           =   1260
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "Drucken"
         Default         =   -1  'True
         Height          =   336
         Left            =   120
         TabIndex        =   11
         Top             =   7284
         Width           =   1260
      End
      Begin VB.CommandButton cmdPrinterSetup 
         Caption         =   "&Drucker / Seite anpassen"
         Height          =   336
         Left            =   120
         TabIndex        =   2
         Top             =   72
         Width           =   2640
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "mm"
         Height          =   204
         Index           =   6
         Left            =   2160
         TabIndex        =   26
         Top             =   996
         Width           =   312
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "mm"
         Height          =   204
         Index           =   7
         Left            =   2160
         TabIndex        =   25
         Top             =   1416
         Width           =   312
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         Height          =   204
         Index           =   8
         Left            =   2160
         TabIndex        =   24
         Top             =   1836
         Width           =   180
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         Height          =   204
         Index           =   9
         Left            =   2160
         TabIndex        =   23
         Top             =   2256
         Width           =   180
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "mm"
         Height          =   204
         Index           =   10
         Left            =   2160
         TabIndex        =   22
         Top             =   2676
         Width           =   312
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "mm"
         Height          =   204
         Index           =   11
         Left            =   2160
         TabIndex        =   21
         Top             =   3096
         Width           =   312
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Links"
         Height          =   204
         Index           =   5
         Left            =   300
         TabIndex        =   20
         Top             =   3096
         Width           =   900
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Oben"
         Height          =   204
         Index           =   4
         Left            =   300
         TabIndex        =   19
         Top             =   2676
         Width           =   900
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Y-Maßst."
         Height          =   204
         Index           =   3
         Left            =   300
         TabIndex        =   18
         Top             =   2256
         Width           =   900
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&X-Maßst."
         Height          =   204
         Index           =   2
         Left            =   300
         TabIndex        =   17
         Top             =   1836
         Width           =   900
      End
      Begin VB.Label lblBez 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Höhe"
         Height          =   204
         Index           =   1
         Left            =   300
         TabIndex        =   16
         Top             =   1416
         Width           =   900
      End
      Begin VB.Label lblBez 
         BackStyle       =   0  'Transparent
         Caption         =   "&Breite"
         Height          =   204
         Index           =   0
         Left            =   300
         TabIndex        =   15
         Top             =   996
         Width           =   900
      End
   End
   Begin VB.PictureBox picWorkspace 
      Align           =   4  'Rechts ausrichten
      Appearance      =   0  '2D
      BackColor       =   &H00808080&
      BorderStyle     =   0  'Kein
      ForeColor       =   &H80000008&
      Height          =   7704
      Left            =   3120
      ScaleHeight     =   642
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   407
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      Width           =   4884
      Begin VB.PictureBox picPage 
         Appearance      =   0  '2D
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'Kein
         ForeColor       =   &H80000008&
         Height          =   4215
         Left            =   720
         ScaleHeight     =   351
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   250
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   480
         Width           =   3000
      End
   End
End
Attribute VB_Name = "frmPrintPreview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ==============================================================================
' Modul:   frmPrintPreview
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

Private mJob As tPrintJobState
Private mOwnerHwnd As Long
Private mPageInfo As tPrinterPageInfo
Private mScaleWidth As Long
Private mScaleHeight As Long
Private mSourcePic As PictureBox
Private mUpdatingFields As Boolean


' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Sub InitPreview(ByVal ownerHwnd As Long, ByVal pic As PictureBox, ByVal docTitle As String)

    mOwnerHwnd = ownerHwnd
    Set mSourcePic = pic
    mJob.docTitle = docTitle

    If Not modPrint.InitDefaultPrinterJob(mOwnerHwnd, mJob) Then
        ' Falls kein Standarddrucker gesetzt ist, sofort den Druckdialog öffnen
        If Not modPrint.ShowPrinterSetupDialog(mOwnerHwnd, mJob) Then
            MsgBox "Es ist kein Drucker verfügbar.", vbExclamation, "Druckvorschau"
            Exit Sub
        End If
    End If
    InitDimensionFields
    RefreshPrinterMetrics
End Sub

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================


Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdPrint_Click()
    On Error GoTo cmdPrint_Error
    Screen.MousePointer = vbHourglass
    If modPrint.ExecutePrintJob(mSourcePic, mJob) Then
        Screen.MousePointer = vbDefault
        Unload Me
    Else
        Screen.MousePointer = vbDefault
        MsgBox "Der Druckauftrag konnte nicht gestartet werden.", vbCritical, "Drucken"
    End If
    Exit Sub

cmdPrint_Error:
    Screen.MousePointer = vbDefault
    MsgBox "Fehler beim Drucken: " & Err.Description, vbCritical, "Drucken"
End Sub

Private Sub cmdPrinterSetup_Click()
    If modPrint.ShowPrinterSetupDialog(mOwnerHwnd, mJob) Then
        RefreshPrinterMetrics
    End If
End Sub

Private Sub RenderGripper()
    Dim lStatusHeight As Long
    lStatusHeight = picStatusbar.ScaleHeight
    ' Gripper
    picStatusbar.Cls
    
    picStatusbar.Line (mScaleWidth - 11, lStatusHeight - 3)-(mScaleWidth - 10, lStatusHeight - 2), vbWhite, BF  ' H
    picStatusbar.Line (mScaleWidth - 12, lStatusHeight - 4)-(mScaleWidth - 11, lStatusHeight - 3), &HA5B5BD, BF  ' D
    picStatusbar.Line (mScaleWidth - 7, lStatusHeight - 7)-(mScaleWidth - 6, lStatusHeight - 6), vbWhite, BF    ' H
    picStatusbar.Line (mScaleWidth - 8, lStatusHeight - 8)-(mScaleWidth - 7, lStatusHeight - 7), &HA5B5BD, BF    ' D
    picStatusbar.Line (mScaleWidth - 3, lStatusHeight - 11)-(mScaleWidth - 2, lStatusHeight - 10), vbWhite, BF  ' H
    picStatusbar.Line (mScaleWidth - 4, lStatusHeight - 12)-(mScaleWidth - 3, lStatusHeight - 11), &HA5B5BD, BF  ' D

    picStatusbar.Line (mScaleWidth - 7, lStatusHeight - 3)-(mScaleWidth - 6, lStatusHeight - 2), vbWhite, BF    ' H
    picStatusbar.Line (mScaleWidth - 8, lStatusHeight - 4)-(mScaleWidth - 7, lStatusHeight - 3), &HA5B5BD, BF    ' D
    picStatusbar.Line (mScaleWidth - 3, lStatusHeight - 7)-(mScaleWidth - 2, lStatusHeight - 6), vbWhite, BF    ' H
    picStatusbar.Line (mScaleWidth - 4, lStatusHeight - 8)-(mScaleWidth - 3, lStatusHeight - 7), &HA5B5BD, BF    ' D

    picStatusbar.Line (mScaleWidth - 3, lStatusHeight - 3)-(mScaleWidth - 2, lStatusHeight - 2), vbWhite, BF    ' H
    picStatusbar.Line (mScaleWidth - 4, lStatusHeight - 4)-(mScaleWidth - 3, lStatusHeight - 3), &HA5B5BD, BF    ' D

    picStatusbar.Refresh
End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then Unload Me
End Sub


Private Sub Form_Resize()
    Dim innerH As Long
    Dim ctrlW As Long

    If Me.WindowState = vbMinimized Then Exit Sub
    

    mScaleWidth = ScaleWidth
    mScaleHeight = ScaleHeight

    ' Statusleiste & Workspace-Größe bestimmen
    innerH = mScaleHeight - picStatusbar.Height
    If innerH < 1 Then innerH = 1

    picToolbar.Width = 240
    picWorkspace.Width = IIf(mScaleWidth > picToolbar.Width, mScaleWidth - picToolbar.Width, 1)

    ' Steuerelemente in der linken Seitenleiste (picToolbar) positionieren (10 px Rand)
    ctrlW = picToolbar.ScaleWidth - 20
    If ctrlW < 40 Then ctrlW = 40

    cmdPrinterSetup.Move 10, 10, ctrlW

    ' Aktions-Buttons unten in picToolbar (10 px Abstand von links und unten)
    cmdCancel.Top = picToolbar.ScaleHeight - cmdCancel.Height - 10
    cmdPrint.Top = cmdCancel.Top

    ' Statusleiste & Vorschauseite aktualisieren
    lblPrinterInfo.Width = IIf(mScaleWidth > 30, mScaleWidth - 30, 1)
    RenderGripper
    RenderPreviewPage
End Sub


Private Sub Form_Unload(cancel As Integer)
    On Error Resume Next
    modPrint.FreePrintJobHandles mJob
    Set mSourcePic = Nothing
End Sub

Private Sub RefreshPrinterMetrics()
    mPageInfo = modPrint.GetJobPageInfo(mJob)
    If Len(mPageInfo.PrinterName) > 0 Then
        lblPrinterInfo.Caption = mPageInfo.PrinterName & " (" & _
                                 Round(mPageInfo.PaperWidthPx / mPageInfo.dpiX * 25.4, 0) & " × " & _
                                 Round(mPageInfo.PaperHeightPx / mPageInfo.dpiY * 25.4, 0) & " mm)"
    Else
        lblPrinterInfo.Caption = "Kein Drucker gewählt"
    End If
    RenderPreviewPage
End Sub

Private Sub RenderPreviewPage()
    Dim wsW As Long, wsH As Long
    Dim pageRatio As Double
    Dim dispW As Long, dispH As Long
    Dim scaleToPreview As Double
    Dim prevMarginL As Long, prevMarginT As Long
    Dim prevPrintW As Long, prevPrintH As Long
    Dim prevDpiX As Long, prevDpiY As Long


    If mSourcePic Is Nothing Then Exit Sub
    If mPageInfo.PaperWidthPx <= 0 Or mPageInfo.PaperHeightPx <= 0 Then Exit Sub

    wsW = picWorkspace.ScaleWidth - 40
    wsH = picWorkspace.ScaleHeight - 40
    If wsW < 50 Or wsH < 50 Then Exit Sub

    ' Weißes Blatt proportional in picWorkspace einpassen
    pageRatio = mPageInfo.PaperWidthPx / mPageInfo.PaperHeightPx
    If (wsW / wsH) > pageRatio Then
        dispH = wsH
        dispW = CLng(dispH * pageRatio)
    Else
        dispW = wsW
        dispH = CLng(dispW / pageRatio)
    End If

    picPage.Move (picWorkspace.ScaleWidth - dispW) \ 2, (picWorkspace.ScaleHeight - dispH) \ 2, dispW, dispH
    picPage.Cls

    ' Nicht bedruckbare Seitenränder des gewählten Druckers umrechnen & gestrichelt einzeichnen
    scaleToPreview = dispW / mPageInfo.PaperWidthPx
    prevMarginL = CLng(mPageInfo.MarginLeftPx * scaleToPreview)
    prevMarginT = CLng(mPageInfo.MarginTopPx * scaleToPreview)
    prevPrintW = CLng(mPageInfo.PrintableWidthPx * scaleToPreview)
    prevPrintH = CLng(mPageInfo.PrintableHeightPx * scaleToPreview)

    picPage.DrawStyle = vbDot
    picPage.Line (prevMarginL, prevMarginT)-(prevMarginL + prevPrintW - 1, prevMarginT + prevPrintH - 1), &HC0C0C0, B
    picPage.DrawStyle = vbSolid

    prevDpiX = mPageInfo.dpiX * scaleToPreview
    prevDpiY = mPageInfo.dpiY * scaleToPreview

    modPrint.RenderPageToDC picPage.hDC, prevPrintW, prevPrintH, mSourcePic, _
                            mJob.widthMM, mJob.heightMM, mJob.marginLeftMM, mJob.marginTopMM, _
                            prevDpiX, prevDpiY, prevMarginL, prevMarginT

    ' Äußere Blattkante zeichnen
    picPage.Line (0, 0)-(dispW - 1, dispH - 1), &H404040, B
    picPage.Refresh
End Sub


' Initialisiert die Textfelder mit 100 % Originalgröße (mm) und 0 mm Rand (Anzeige ganzzahlig)
Private Sub InitDimensionFields()
    If mSourcePic Is Nothing Then Exit Sub

    mJob.widthMM = modPrint.GetOriginalWidthMM(mSourcePic.ScaleWidth)
    mJob.heightMM = modPrint.GetOriginalHeightMM(mSourcePic.ScaleHeight)
    mJob.scaleXPct = 100#
    mJob.scaleYPct = 100#
    mJob.marginLeftMM = 0#
    mJob.marginTopMM = 0#

    mUpdatingFields = True
    txtWidth.Text = CStr(CLng(Round(mJob.widthMM, 0)))
    txtHeight.Text = CStr(CLng(Round(mJob.heightMM, 0)))
    txtScaleX.Text = CStr(CLng(Round(mJob.scaleXPct, 0)))
    txtScaleY.Text = CStr(CLng(Round(mJob.scaleYPct, 0)))
    txtLeft.Text = CStr(CLng(Round(mJob.marginLeftMM, 0)))
    txtTop.Text = CStr(CLng(Round(mJob.marginTopMM, 0)))
    mUpdatingFields = False
End Sub

Private Function ParsePositiveInt(ByVal sText As String, ByRef outVal As Long) As Boolean
    Dim sClean As String
    sClean = Trim$(sText)
    If Len(sClean) = 0 Then Exit Function
    If Not IsNumeric(sClean) Then Exit Function
    outVal = CLng(Round(CDbl(sClean), 0))
    ParsePositiveInt = (outVal > 0&)
End Function

Private Function ParseSignedInt(ByVal sText As String, ByRef outVal As Long) As Boolean
    Dim sClean As String
    sClean = Trim$(sText)
    If Len(sClean) = 0 Or sClean = "-" Then Exit Function
    If Not IsNumeric(sClean) Then Exit Function
    outVal = CLng(Round(CDbl(sClean), 0))
    ParseSignedInt = True
End Function

' Überträgt die aktuellen Werte aus mJob ganzzahlig in alle sechs Textfelder
Private Sub SyncFieldsFromJob()
    mUpdatingFields = True
    txtWidth.Text = CStr(CLng(Round(mJob.widthMM, 0)))
    txtHeight.Text = CStr(CLng(Round(mJob.heightMM, 0)))
    txtScaleX.Text = CStr(CLng(Round(mJob.scaleXPct, 0)))
    txtScaleY.Text = CStr(CLng(Round(mJob.scaleYPct, 0)))
    txtLeft.Text = CStr(CLng(Round(mJob.marginLeftMM, 0)))
    txtTop.Text = CStr(CLng(Round(mJob.marginTopMM, 0)))
    mUpdatingFields = False
End Sub

Private Sub cmdFitToPage_Click()
    If mSourcePic Is Nothing Then Exit Sub
    modPrint.ApplyFitToPageMetrics mSourcePic.ScaleWidth, mSourcePic.ScaleHeight, mPageInfo, mJob
    SyncFieldsFromJob
    RenderPreviewPage
End Sub

Private Sub txtScaleY_Change()
    Dim v As Long
    If mUpdatingFields Or mSourcePic Is Nothing Then Exit Sub

    mUpdatingFields = True
    SanitizeIntTextBox txtScaleY, False, True
    mUpdatingFields = False

    If Not ParsePositiveInt(txtScaleY.Text, v) Then Exit Sub

    mJob.scaleYPct = CDbl(v)
    mJob.heightMM = modPrint.CalcHeightMMFromScale(mSourcePic.ScaleHeight, mJob.scaleYPct)

    mUpdatingFields = True
    txtHeight.Text = CStr(CLng(Round(mJob.heightMM, 0)))
    mUpdatingFields = False

    RenderPreviewPage
End Sub

Private Sub txtScaleY_KeyPress(KeyAscii As Integer)
    FilterDigitKeyPress KeyAscii
End Sub

Private Sub txtScaleY_LostFocus()
    If mUpdatingFields Then Exit Sub
    If Len(Trim$(txtScaleY.Text)) = 0 Then
        txtScaleY.Text = "1"
    End If
End Sub

' --- Bidirektionale Berechnung Breite <-> X-Maßstab ---

Private Sub txtWidth_Change()
    Dim v As Long
    If mUpdatingFields Or mSourcePic Is Nothing Then Exit Sub

    mUpdatingFields = True
    SanitizeIntTextBox txtWidth, False, True
    mUpdatingFields = False

    If Not ParsePositiveInt(txtWidth.Text, v) Then Exit Sub

    mJob.widthMM = CDbl(v)
    mJob.scaleXPct = modPrint.CalcScaleFromWidthMM(mSourcePic.ScaleWidth, mJob.widthMM)

    mUpdatingFields = True
    txtScaleX.Text = CStr(CLng(Round(mJob.scaleXPct, 0)))
    mUpdatingFields = False

    RenderPreviewPage
End Sub

Private Sub txtWidth_KeyPress(KeyAscii As Integer)
    FilterDigitKeyPress KeyAscii
End Sub

Private Sub txtWidth_LostFocus()
    If mUpdatingFields Then Exit Sub
    If Len(Trim$(txtWidth.Text)) = 0 Then
        txtWidth.Text = "1"
    End If
End Sub


' --- Bidirektionale Berechnung Höhe <-> Y-Maßstab ---

Private Sub txtHeight_Change()
    Dim v As Long
    If mUpdatingFields Or mSourcePic Is Nothing Then Exit Sub

    mUpdatingFields = True
    SanitizeIntTextBox txtHeight, False, True
    mUpdatingFields = False

    If Not ParsePositiveInt(txtHeight.Text, v) Then Exit Sub

    mJob.heightMM = CDbl(v)
    mJob.scaleYPct = modPrint.CalcScaleFromHeightMM(mSourcePic.ScaleHeight, mJob.heightMM)

    mUpdatingFields = True
    txtScaleY.Text = CStr(CLng(Round(mJob.scaleYPct, 0)))
    mUpdatingFields = False

    RenderPreviewPage
End Sub

Private Sub txtHeight_KeyPress(KeyAscii As Integer)
    FilterDigitKeyPress KeyAscii
End Sub

Private Sub txtHeight_LostFocus()
    If mUpdatingFields Then Exit Sub
    If Len(Trim$(txtHeight.Text)) = 0 Then
        txtHeight.Text = "1"
    End If
End Sub

Private Sub txtScaleX_Change()
    Dim v As Long
    If mUpdatingFields Or mSourcePic Is Nothing Then Exit Sub

    mUpdatingFields = True
    SanitizeIntTextBox txtScaleX, False, True
    mUpdatingFields = False

    If Not ParsePositiveInt(txtScaleX.Text, v) Then Exit Sub

    mJob.scaleXPct = CDbl(v)
    mJob.widthMM = modPrint.CalcWidthMMFromScale(mSourcePic.ScaleWidth, mJob.scaleXPct)

    mUpdatingFields = True
    txtWidth.Text = CStr(CLng(Round(mJob.widthMM, 0)))
    mUpdatingFields = False

    RenderPreviewPage
End Sub

Private Sub txtScaleX_KeyPress(KeyAscii As Integer)
    FilterDigitKeyPress KeyAscii
End Sub

Private Sub txtScaleX_LostFocus()
    If mUpdatingFields Then Exit Sub
    If Len(Trim$(txtScaleX.Text)) = 0 Then
        txtScaleX.Text = "1"
    End If
End Sub

' --- Ränder links & oben (mm) ---

Private Sub txtLeft_Change()
    Dim v As Long
    If mUpdatingFields Then Exit Sub

    mUpdatingFields = True
    SanitizeIntTextBox txtLeft, True, True
    mUpdatingFields = False

    If Len(txtLeft.Text) = 0 Then Exit Sub
    v = CLng(txtLeft.Text)

    mJob.marginLeftMM = CDbl(v)
    RenderPreviewPage
End Sub

Private Sub txtLeft_KeyPress(KeyAscii As Integer)
    FilterDigitKeyPress KeyAscii
End Sub

Private Sub txtLeft_LostFocus()
    If mUpdatingFields Then Exit Sub
    If Len(Trim$(txtLeft.Text)) = 0 Then
        txtLeft.Text = "0"
    End If
End Sub

Private Sub txtTop_Change()
    Dim v As Long
    If mUpdatingFields Then Exit Sub

    mUpdatingFields = True
    SanitizeIntTextBox txtTop, True, True
    mUpdatingFields = False

    If Len(txtTop.Text) = 0 Then Exit Sub
    v = CLng(txtTop.Text)

    mJob.marginTopMM = CDbl(v)
    RenderPreviewPage
End Sub

Private Sub txtTop_KeyPress(KeyAscii As Integer)
    FilterDigitKeyPress KeyAscii
End Sub

Private Sub txtTop_LostFocus()
    If mUpdatingFields Then Exit Sub
    If Len(Trim$(txtTop.Text)) = 0 Then
        txtTop.Text = "0"
    End If
End Sub

' Filtert einzelne Tastendrücke (lässt nur Ziffern 0-9 und Steuerzeichen wie Backspace / Strg+V zu)
Public Sub FilterPositiveIntKeyPress(ByRef KeyAscii As Integer)
    Select Case KeyAscii
        Case 48 To 57          ' Ziffern 0 bis 9
        Case 8                 ' Backspace
        Case 1, 3, 22, 24, 26  ' Strg+A, Strg+C, Strg+V, Strg+X, Strg+Z
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub FilterDigitKeyPress(ByRef KeyAscii As Integer)
    Select Case KeyAscii
        Case 48 To 57          ' Ziffern 0 bis 9
        Case 8                 ' Backspace
        Case 1, 3, 22, 24, 26  ' Strg+A, Strg+C, Strg+V, Strg+X, Strg+Z
        Case Else
            KeyAscii = 0
    End Select
End Sub

' Bereinigt den Textinhalt (auch nach Einfügen aus der Zwischenablage) auf reine Ziffern
Private Function SanitizeIntTextBox(ByVal txt As TextBox, ByVal allowZero As Boolean, ByVal allowEmptyWhileTyping As Boolean) As Boolean
    Dim rawText As String
    Dim cleanText As String
    Dim i As Long
    Dim ch As String
    Dim oldSelStart As Long
    Dim removedBeforeCursor As Long

    rawText = txt.Text
    oldSelStart = txt.SelStart

    ' Alle Nicht-Ziffern entfernen
    For i = 1 To Len(rawText)
        ch = mid$(rawText, i, 1)
        If ch >= "0" And ch <= "9" Then
            cleanText = cleanText & ch
        ElseIf i <= oldSelStart Then
            removedBeforeCursor = removedBeforeCursor + 1
        End If
    Next i

    ' Führende Nullen entfernen (bei allowZero bleibt eine einzelne "0" erhalten)
    If allowZero Then
        Do While Len(cleanText) > 1 And Left$(cleanText, 1) = "0"
            cleanText = mid$(cleanText, 2)
            If oldSelStart > 0 Then removedBeforeCursor = removedBeforeCursor + 1
        Loop
    Else
        Do While Left$(cleanText, 1) = "0"
            cleanText = mid$(cleanText, 2)
            If oldSelStart > 0 Then removedBeforeCursor = removedBeforeCursor + 1
        Loop
    End If

    ' Standardwert setzen, falls das Feld beim Verlassen leer geblieben ist
    If Not allowEmptyWhileTyping And Len(cleanText) = 0 Then
        cleanText = IIf(allowZero, "0", "1")
    End If

    If cleanText <> rawText Then
        txt.Text = cleanText
        oldSelStart = oldSelStart - removedBeforeCursor
        If oldSelStart < 0 Then oldSelStart = 0
        If oldSelStart > Len(cleanText) Then oldSelStart = Len(cleanText)
        txt.SelStart = oldSelStart
        SanitizeIntTextBox = True
    End If
End Function
