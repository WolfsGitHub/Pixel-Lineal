Attribute VB_Name = "modPrint"
' ==============================================================================
' Modul:   modPrint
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

Public Enum ePrintFillMode
    pfmTopLeft = 0
    pfmCentered = 1
    pfmFitToPage = 2
End Enum

' ==============================================================================
' Public Types
' ==============================================================================

Public Type tPrinterPageInfo
    PrinterName As String
    PaperWidthPx As Long      ' Gesamte Blattbreite in Drucker-Pixeln (PHYSICALWIDTH)
    PaperHeightPx As Long     ' Gesamte Blatthöhe in Drucker-Pixeln (PHYSICALHEIGHT)
    PrintableWidthPx As Long  ' Bedruckbare Breite (HORZRES)
    PrintableHeightPx As Long ' Bedruckbare Höhe (VERTRES)
    MarginLeftPx As Long      ' Nicht bedruckbarer linker Rand (PHYSICALOFFSETX)
    MarginTopPx As Long       ' Nicht bedruckbarer oberer Rand (PHYSICALOFFSETY)
    dpiX As Long              ' Horizontale Druckerauflösung (LOGPIXELSX)
    dpiY As Long              ' Vertikale Druckerauflösung (LOGPIXELSY)
End Type

Public Type tPrintJobState
    hDevMode As Long
    hDevNames As Long
    Copies As Integer
    FillMode As ePrintFillMode
    docTitle As String
    widthMM As Double
    heightMM As Double
    marginLeftMM As Double
    marginTopMM As Double
    scaleXPct As Double
    scaleYPct As Double
End Type

' ==============================================================================
' Private Types & Konstanten
' ==============================================================================

Private Type PRINTDLG_TYPE
    lStructSize As Long
    hwndOwner As Long
    hDevMode As Long
    hDevNames As Long
    hDC As Long
    Flags As Long
    nFromPage As Integer
    nToPage As Integer
    nMinPage As Integer
    nMaxPage As Integer
    nCopies As Integer
    hInstance As Long
    lCustData As Long
    lpfnPrintHook As Long
    lpfnSetupHook As Long
    lpPrintTemplateName As String
    lpSetupTemplateName As String
    hPrintTemplate As Long
    hSetupTemplate As Long
End Type

Private Type DEVNAMES
    wDriverOffset As Integer
    wDeviceOffset As Integer
    wOutputOffset As Integer
    wDefault As Integer
End Type

Private Type DOCINFO
    cbSize As Long
    lpszDocName As String
    lpszOutput As String
    lpszDatatype As String
    fwType As Long
End Type

Private Const PRINTDLGA_SIZE As Long = 66
Private Const MM_PER_INCH As Double = 25.4
Private Const PD_ALLPAGES As Long = &H0&
Private Const PD_NOSELECTION As Long = &H4&
Private Const PD_NOPAGENUMS As Long = &H8&
Private Const PD_RETURNDC As Long = &H100&
Private Const PD_RETURNDEFAULT As Long = &H400&
Private Const PD_USEDEVMODECOPIESANDCOLLATE As Long = &H40000

Private Const HORZRES As Long = 8
Private Const VERTRES As Long = 10
Private Const LOGPIXELSX As Long = 88
Private Const LOGPIXELSY As Long = 90
Private Const PHYSICALWIDTH As Long = 110
Private Const PHYSICALHEIGHT As Long = 111
Private Const PHYSICALOFFSETX As Long = 112
Private Const PHYSICALOFFSETY As Long = 113
Private Const COLORONCOLOR As Long = 3

' ==============================================================================
' Private Deklarationen
' ==============================================================================

Private Declare Function PrintDlgByte Lib "comdlg32.dll" Alias "PrintDlgA" (ByRef pPrintdlg As Byte) As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As Long) As Long

Private Declare Function CreateDC Lib "gdi32" Alias "CreateDCA" ( _
    ByVal lpDriverName As String, ByVal lpDeviceName As String, _
    ByVal lpOutput As String, ByVal lpInitData As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
Private Declare Function SetStretchBltMode Lib "gdi32" (ByVal hDC As Long, ByVal nStretchMode As Long) As Long
Private Declare Function StartDoc Lib "gdi32" Alias "StartDocA" (ByVal hDC As Long, lpdi As DOCINFO) As Long
Private Declare Function EndDoc Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function StartPage Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function EndPage Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As Long
Private Declare Function SelectClipRgn Lib "gdi32" (ByVal hDC As Long, ByVal hRgn As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

' Berechnet Breite, Höhe, Maßstab (%) sowie Ränder (mm) zum proportionalen Einpassen auf die Seite
' Ist das Bild kleiner als der bedruckbare Bereich, bleibt der Maßstab bei 100 % und das Bild wird zentriert
Public Sub ApplyFitToPageMetrics(ByVal imgWidthPx As Long, ByVal imgHeightPx As Long, _
                                 ByRef pageInfo As tPrinterPageInfo, ByRef job As tPrintJobState)
    Dim origWMM As Double, origHMM As Double
    Dim printWMM As Double, printHMM As Double
    Dim scaleX As Double, scaleY As Double, scaleFactor As Double

    If imgWidthPx <= 0 Or imgHeightPx <= 0 Then Exit Sub
    If pageInfo.PrintableWidthPx <= 0 Or pageInfo.PrintableHeightPx <= 0 Then Exit Sub
    If pageInfo.dpiX <= 0 Or pageInfo.dpiY <= 0 Then Exit Sub

    origWMM = GetOriginalWidthMM(imgWidthPx)
    origHMM = GetOriginalHeightMM(imgHeightPx)
    If origWMM <= 0# Or origHMM <= 0# Then Exit Sub

    ' Bedruckbaren Bereich des aktuellen Druckers in Millimeter umrechnen
    printWMM = (pageInfo.PrintableWidthPx / pageInfo.dpiX) * MM_PER_INCH
    printHMM = (pageInfo.PrintableHeightPx / pageInfo.dpiY) * MM_PER_INCH

    ' Skalierungsfaktor bestimmen (maximal 1.0 = 100 %, nie hochskalieren)
    scaleX = printWMM / origWMM
    scaleY = printHMM / origHMM
    scaleFactor = IIf(scaleX < scaleY, scaleX, scaleY)
    If scaleFactor > 1# Then scaleFactor = 1#

    job.scaleXPct = Round(scaleFactor * 100#, 2)
    job.scaleYPct = Round(scaleFactor * 100#, 2)
    job.widthMM = Round(origWMM * scaleFactor, 2)
    job.heightMM = Round(origHMM * scaleFactor, 2)

    ' Ränder für zentrierte Ausgabe im bedruckbaren Bereich berechnen
    job.marginLeftMM = Round((printWMM - job.widthMM) / 2#, 2)
    job.marginTopMM = Round((printHMM - job.heightMM) / 2#, 2)
    If job.marginLeftMM < 0# Then job.marginLeftMM = 0#
    If job.marginTopMM < 0# Then job.marginTopMM = 0#
End Sub

' Berechnet die Ausgabehöhe (mm) aus dem Y-Maßstab (%) und der Originalbildhöhe
Public Function CalcHeightMMFromScale(ByVal imgHeightPx As Long, ByVal scaleYPct As Double) As Double
    Dim baseHeightMM As Double
    baseHeightMM = GetOriginalHeightMM(imgHeightPx)
    If baseHeightMM <= 0# Or scaleYPct <= 0# Then Exit Function
    CalcHeightMMFromScale = Round(baseHeightMM * (scaleYPct / 100#), 2)
End Function

' Berechnet den Y-Maßstab (%) aus der gewünschten Ausgabehöhe (mm)
Public Function CalcScaleFromHeightMM(ByVal imgHeightPx As Long, ByVal heightMM As Double) As Double
    Dim baseHeightMM As Double
    baseHeightMM = GetOriginalHeightMM(imgHeightPx)
    If baseHeightMM <= 0# Or heightMM <= 0# Then Exit Function
    CalcScaleFromHeightMM = Round((heightMM / baseHeightMM) * 100#, 2)
End Function

' Berechnet den X-Maßstab (%) aus der gewünschten Ausgabebreite (mm)
Public Function CalcScaleFromWidthMM(ByVal imgWidthPx As Long, ByVal widthMM As Double) As Double
    Dim baseWidthMM As Double
    baseWidthMM = GetOriginalWidthMM(imgWidthPx)
    If baseWidthMM <= 0# Or widthMM <= 0# Then Exit Function
    CalcScaleFromWidthMM = Round((widthMM / baseWidthMM) * 100#, 2)
End Function

' Berechnet die Ausgabebreite (mm) aus dem X-Maßstab (%) und der Originalbildbreite
Public Function CalcWidthMMFromScale(ByVal imgWidthPx As Long, ByVal scaleXPct As Double) As Double
    Dim baseWidthMM As Double
    baseWidthMM = GetOriginalWidthMM(imgWidthPx)
    If baseWidthMM <= 0# Or scaleXPct <= 0# Then Exit Function
    CalcWidthMMFromScale = Round(baseWidthMM * (scaleXPct / 100#), 2)
End Function

' Erzeugt einen Drucker-hDC direkt aus den gespeicherten hDevNames- und hDevMode-Handles
Public Function CreatePrinterDCFromHandles(ByVal hDevNames As Long, ByVal hDevMode As Long, Optional ByRef outDeviceName As String = "") As Long
    Dim pDevNames As Long
    Dim pDevMode As Long
    Dim dn As DEVNAMES
    Dim sDriver As String
    Dim sDevice As String
    Dim sOutput As String

    If hDevNames = 0 Then Exit Function

    pDevNames = GlobalLock(hDevNames)
    If pDevNames = 0 Then Exit Function

    CopyMemory dn, ByVal pDevNames, LenB(dn)
    sDriver = PtrToAnsiString(pDevNames + dn.wDriverOffset)
    sDevice = PtrToAnsiString(pDevNames + dn.wDeviceOffset)
    sOutput = PtrToAnsiString(pDevNames + dn.wOutputOffset)
    outDeviceName = sDevice

    If hDevMode <> 0 Then pDevMode = GlobalLock(hDevMode)

    CreatePrinterDCFromHandles = CreateDC(sDriver, sDevice, sOutput, pDevMode)

    If pDevMode <> 0 Then GlobalUnlock hDevMode
    GlobalUnlock hDevNames
End Function

' Führt den eigentlichen Ausdruck auf Basis des aktuellen PrintJobState aus
Public Function ExecutePrintJob(ByVal pic As PictureBox, ByRef job As tPrintJobState) As Boolean
    Dim hdcPrn As Long
    Dim di As DOCINFO
    Dim pageW As Long, pageH As Long
    Dim dpiX As Long, dpiY As Long

    hdcPrn = CreatePrinterDCFromHandles(job.hDevNames, job.hDevMode)
    If hdcPrn = 0 Then Exit Function

    pageW = GetDeviceCaps(hdcPrn, HORZRES)
    pageH = GetDeviceCaps(hdcPrn, VERTRES)
    dpiX = GetDeviceCaps(hdcPrn, LOGPIXELSX)
    dpiY = GetDeviceCaps(hdcPrn, LOGPIXELSY)

    di.cbSize = LenB(di)
    di.lpszDocName = IIf(Len(job.docTitle) > 0, job.docTitle, "Pixel-Lineal Ausdruck")

    If StartDoc(hdcPrn, di) > 0 Then
        If StartPage(hdcPrn) > 0 Then
            RenderPageToDC hdcPrn, pageW, pageH, pic, _
                           job.widthMM, job.heightMM, job.marginLeftMM, job.marginTopMM, _
                           dpiX, dpiY
            EndPage hdcPrn
            ExecutePrintJob = True
        End If
        EndDoc hdcPrn
    End If

    DeleteDC hdcPrn
End Function

' Gibt die Handles (hDevMode, hDevNames) eines PrintJobState sauber frei
Public Sub FreePrintJobHandles(ByRef job As tPrintJobState)
    If job.hDevMode <> 0 Then
        GlobalFree job.hDevMode
        job.hDevMode = 0
    End If
    If job.hDevNames <> 0 Then
        GlobalFree job.hDevNames
        job.hDevNames = 0
    End If
End Sub

' Liest die Seitenmetriken für die Vorschau aus dem aktuellen PrintJobState aus
Public Function GetJobPageInfo(ByRef job As tPrintJobState) As tPrinterPageInfo
    Dim hdcPrn As Long
    Dim devName As String

    hdcPrn = CreatePrinterDCFromHandles(job.hDevNames, job.hDevMode, devName)
    If hdcPrn = 0 Then Exit Function

    With GetJobPageInfo
        .PrinterName = devName
        .PrintableWidthPx = GetDeviceCaps(hdcPrn, HORZRES)
        .PrintableHeightPx = GetDeviceCaps(hdcPrn, VERTRES)
        .PaperWidthPx = GetDeviceCaps(hdcPrn, PHYSICALWIDTH)
        .PaperHeightPx = GetDeviceCaps(hdcPrn, PHYSICALHEIGHT)
        .MarginLeftPx = GetDeviceCaps(hdcPrn, PHYSICALOFFSETX)
        .MarginTopPx = GetDeviceCaps(hdcPrn, PHYSICALOFFSETY)
        .dpiX = GetDeviceCaps(hdcPrn, LOGPIXELSX)
        .dpiY = GetDeviceCaps(hdcPrn, LOGPIXELSY)
    End With

    DeleteDC hdcPrn
End Function

' Gibt die natürliche Originalhöhe eines Bildes bei 100 % in Millimetern zurück
Public Function GetOriginalHeightMM(ByVal imgHeightPx As Long) As Double
    Dim srcDpi As Long
    If imgHeightPx <= 0 Then Exit Function
    srcDpi = IIf(PrimaryScreenDpi > 0, PrimaryScreenDpi, 96)
    GetOriginalHeightMM = Round((imgHeightPx / srcDpi) * MM_PER_INCH, 2)
End Function

' Gibt die natürliche Originalbreite eines Bildes bei 100 % in Millimetern zurück
Public Function GetOriginalWidthMM(ByVal imgWidthPx As Long) As Double
    Dim srcDpi As Long
    If imgWidthPx <= 0 Then Exit Function
    srcDpi = IIf(PrimaryScreenDpi > 0, PrimaryScreenDpi, 96)
    GetOriginalWidthMM = Round((imgWidthPx / srcDpi) * MM_PER_INCH, 2)
End Function

' Initialisiert job mit dem Windows-Standarddrucker (ohne Dialog anzuzeigen)
Public Function InitDefaultPrinterJob(ByVal hwndOwner As Long, ByRef job As tPrintJobState) As Boolean
    Dim pd As PRINTDLG_TYPE
    Dim buf(0 To PRINTDLGA_SIZE - 1) As Byte

    FreePrintJobHandles job

    pd.lStructSize = PRINTDLGA_SIZE
    pd.hwndOwner = hwndOwner
    pd.Flags = PD_RETURNDEFAULT Or PD_USEDEVMODECOPIESANDCOLLATE
    pd.nCopies = 1

    CopyMemory buf(0), pd, 34&
    If PrintDlgByte(buf(0)) = 0 Then Exit Function
    CopyMemory pd, buf(0), 34&

    job.hDevMode = pd.hDevMode
    job.hDevNames = pd.hDevNames
    job.Copies = IIf(pd.nCopies > 0, pd.nCopies, 1)
    InitDefaultPrinterJob = (job.hDevNames <> 0)
End Function

' Rendert das Bild mit individuellen Millimeter-Maßen und Rändern auf Vorschau-DC oder Drucker-DC
Public Sub RenderPageToDC(ByVal targetDC As Long, ByVal targetW As Long, ByVal targetH As Long, _
                          ByVal pic As PictureBox, _
                          ByVal widthMM As Double, ByVal heightMM As Double, _
                          ByVal marginLeftMM As Double, ByVal marginTopMM As Double, _
                          ByVal dpiX As Double, ByVal dpiY As Double, _
                          Optional ByVal offsetX As Long = 0, Optional ByVal offsetY As Long = 0)
    Dim imgW As Long, imgH As Long
    Dim dstW As Long, dstH As Long
    Dim dstX As Long, dstY As Long
    Dim hClipRgn As Long

    imgW = pic.ScaleWidth
    imgH = pic.ScaleHeight
    If imgW <= 0 Or imgH <= 0 Or targetW <= 0 Or targetH <= 0 Then Exit Sub
    If widthMM <= 0# Or heightMM <= 0# Or dpiX <= 0# Or dpiY <= 0# Then Exit Sub

    ' Millimeter über die jeweilige Ziel-DPI (Vorschau-DPI oder Drucker-DPI) in Ziel-Pixel umrechnen
    dstW = CLng((widthMM / MM_PER_INCH) * dpiX)
    dstH = CLng((heightMM / MM_PER_INCH) * dpiY)
    dstX = offsetX + CLng((marginLeftMM / MM_PER_INCH) * dpiX)
    dstY = offsetY + CLng((marginTopMM / MM_PER_INCH) * dpiY)

    If dstW <= 0 Or dstH <= 0 Then Exit Sub

    ' Clipping-Region auf den bedruckbaren Seitenbereich setzen, damit überstehende Teile sauber abgeschnitten werden
    hClipRgn = CreateRectRgn(offsetX, offsetY, offsetX + targetW, offsetY + targetH)
    If hClipRgn <> 0 Then SelectClipRgn targetDC, hClipRgn

    SetStretchBltMode targetDC, COLORONCOLOR
    StretchBlt targetDC, dstX, dstY, dstW, dstH, pic.hDC, 0, 0, imgW, imgH, SRCCOPY

    If hClipRgn <> 0 Then
        SelectClipRgn targetDC, 0&
        DeleteObject hClipRgn
    End If
End Sub

' Öffnet den nativen Windows-Druckdialog mit den aktuellen Handles (aktualisiert hDevMode/hDevNames/Copies)
Public Function ShowPrinterSetupDialog(ByVal hwndOwner As Long, ByRef job As tPrintJobState) As Boolean
    Dim pd As PRINTDLG_TYPE
    Dim buf(0 To PRINTDLGA_SIZE - 1) As Byte

    pd.lStructSize = PRINTDLGA_SIZE
    pd.hwndOwner = hwndOwner
    pd.hDevMode = job.hDevMode
    pd.hDevNames = job.hDevNames
    pd.Flags = PD_ALLPAGES Or PD_NOSELECTION Or PD_NOPAGENUMS Or PD_USEDEVMODECOPIESANDCOLLATE
    pd.nCopies = IIf(job.Copies > 0, job.Copies, 1)

    CopyMemory buf(0), pd, 34&
    If PrintDlgByte(buf(0)) = 0 Then Exit Function
    CopyMemory pd, buf(0), 34&

    ' PrintDlgA gibt ggf. neue Handles zurück; falls sie sich geändert haben, alte freigeben
    If pd.hDevMode <> 0 And pd.hDevMode <> job.hDevMode Then
        If job.hDevMode <> 0 Then GlobalFree job.hDevMode
        job.hDevMode = pd.hDevMode
    End If
    If pd.hDevNames <> 0 And pd.hDevNames <> job.hDevNames Then
        If job.hDevNames <> 0 Then GlobalFree job.hDevNames
        job.hDevNames = pd.hDevNames
    End If

    job.Copies = IIf(pd.nCopies > 0, pd.nCopies, 1)
    ShowPrinterSetupDialog = True
End Function

' Öffnet die komplette Druckvorschau für eine PictureBox
Public Sub ShowPrintPreview(ByVal ownerForm As Form, ByVal pic As PictureBox, Optional ByVal docTitle As String = "Pixel-Lineal Ausdruck")
    Dim frm As frmPrintPreview
    Set frm = New frmPrintPreview
    frm.InitPreview ownerForm.hwnd, pic, docTitle
    frm.Show vbModal, ownerForm
    Unload frm
    Set frm = Nothing
End Sub

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Function PtrToAnsiString(ByVal lpStr As Long) As String
    Dim nLen As Long
    Dim b() As Byte

    If lpStr = 0 Then Exit Function
    nLen = lstrlenA(lpStr)
    If nLen <= 0 Then Exit Function

    ReDim b(0 To nLen - 1)
    CopyMemory b(0), ByVal lpStr, nLen
    PtrToAnsiString = StrConv(b, vbUnicode)
End Function

