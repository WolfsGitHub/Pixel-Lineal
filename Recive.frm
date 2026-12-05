VERSION 5.00
Begin VB.Form frmRecive 
   Caption         =   "Bild empfangen"
   ClientHeight    =   5640
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   5556
   Icon            =   "Recive.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5640
   ScaleWidth      =   5556
   StartUpPosition =   1  'Fenstermitte
   Begin VB.Timer tmrCloudPoll 
      Enabled         =   0   'False
      Left            =   0
      Top             =   0
   End
   Begin VB.PictureBox picCmd 
      Align           =   2  'Unten ausrichten
      Appearance      =   0  '2D
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'Kein
      ForeColor       =   &H80000008&
      Height          =   1092
      Left            =   0
      ScaleHeight     =   1092
      ScaleWidth      =   5556
      TabIndex        =   1
      Top             =   4548
      Width           =   5556
      Begin VB.CommandButton btnDialog 
         Caption         =   "&Einfügen"
         Default         =   -1  'True
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   372
         Index           =   0
         Left            =   3840
         TabIndex        =   6
         Top             =   120
         Width           =   1600
      End
      Begin VB.CommandButton btnDialog 
         Cancel          =   -1  'True
         Caption         =   "&Abbrechen"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   372
         Index           =   1
         Left            =   3840
         TabIndex        =   5
         Top             =   600
         Width           =   1600
      End
      Begin VB.OptionButton optSource 
         Appearance      =   0  '2D
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Lokaler Webserver"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   252
         Index           =   0
         Left            =   240
         TabIndex        =   3
         Top             =   420
         Width           =   2220
      End
      Begin VB.OptionButton optSource 
         Appearance      =   0  '2D
         BackColor       =   &H00E0E0E0&
         Caption         =   "&WW-A Server"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   7.8
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   252
         Index           =   1
         Left            =   240
         TabIndex        =   2
         Top             =   690
         Width           =   2292
      End
      Begin VB.Image imgSource 
         Height          =   144
         Left            =   2016
         MouseIcon       =   "Recive.frx":038A
         MousePointer    =   99  'Benutzerdefiniert
         Picture         =   "Recive.frx":04DC
         Top             =   120
         Width           =   144
      End
      Begin VB.Label lblSource 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Bild empfange über"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   216
         Left            =   240
         TabIndex        =   4
         Top             =   120
         Width           =   2172
      End
   End
   Begin VB.PictureBox picImage 
      Height          =   3732
      Left            =   480
      ScaleHeight     =   3684
      ScaleWidth      =   4524
      TabIndex        =   0
      Top             =   360
      Width           =   4572
   End
End
Attribute VB_Name = "frmRecive"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ==============================================================================
' Modul:   frmRecive
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit
Private Const MIN_WIDTH As Long = 4500
Private Const MIN_HEIGHT As Long = 6300

Private mPic As StdPicture
Private mRet As Boolean
Private mCurrentQrUrl As String
Private mIsPolling As Boolean

Private Declare Function GetTempPathW Lib "kernel32" ( _
    ByVal nBufferLength As Long, _
    ByVal lpBuffer As Long) As Long
    

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Function GetPicture(ByRef pic As StdPicture, ByRef OvnerForm As Form) As Boolean
    Me.Show vbModal, OvnerForm
    If mRet And Not (mPic Is Nothing) Then
        Set pic = mPic
        GetPicture = True
    End If
    Unload Me
End Function

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Sub btnDialog_Click(Index As Integer)
    If Index = 0 Then
        If mPic Is Nothing And modHttpServer.HasReceivedPicture() Then
            Set mPic = modHttpServer.GetReceivedPicture()
        End If
        If mPic Is Nothing Then
            MsgBox "Es wurde noch kein Bild empfangen.", vbInformation, "Bild empfangen"
            Exit Sub
        End If
        mRet = True
    Else
        mRet = False
    End If
    Me.Hide
End Sub

Private Sub Form_Load()
    Dim recMode As Integer

    Width = MIN_WIDTH
    Height = MIN_HEIGHT
    recMode = Val(GetSetting(App.Title, "Options", "ReciveSource", 0))
    If recMode < 0 Or recMode > 1 Then recMode = 0
    optSource(recMode).Value = True
End Sub


Private Sub Form_Resize()
    Dim sw As Long, sh As Long, sl As Long

    If Me.WindowState = vbMinimized Then Exit Sub
    sw = Width
    sh = Height
    If sw < MIN_WIDTH Then sw = MIN_WIDTH: Width = sw
    If sh < MIN_HEIGHT Then sh = MIN_HEIGHT: Height = sh
    sw = ScaleWidth
    sh = ScaleHeight
    sl = sw \ 8
    picImage.Move sl, sl \ 3, Abs(sw - (2 * sl)), Abs(sw - (2 * sl))

    btnDialog(0).Left = sw - 1720
    btnDialog(1).Left = sw - 1720

    If modHttpServer.HasReceivedPicture() Then
        modHttpServer.RefreshTargetPreview
    ElseIf Len(mCurrentQrUrl) > 0 Then
        Set picImage.Picture = QRCodegenBarcode(mCurrentQrUrl, 0, 120, True)
    End If
End Sub

Private Sub Form_Unload(cancel As Integer)
    modHttpServer.StopLocalHttpServer
    modHttpServer.ClearReceivedPicture
    Set mPic = Nothing
End Sub

Private Sub imgSource_Click()
    Dim txt As String
    txt = "Option 1: Lokaler Webserver, erfordert lokale Firewall-Freigabe." & vbCrLf & _
          "Option 2: Bild wird über WW-A Cloud-Server übertragen."
    MsgBox txt, vbInformation, "Bild empfangen..."
End Sub

Private Function GetTempFolder() As String
    Dim buf As String
    Dim nLen As Long

    buf = String$(260, vbNullChar)
    nLen = GetTempPathW(260, StrPtr(buf))
    If nLen > 0 Then
        GetTempFolder = Left$(buf, nLen)
        If Right$(GetTempFolder, 1) <> "\" Then GetTempFolder = GetTempFolder & "\"
    Else
        GetTempFolder = App.Path & "\"
    End If
End Function

'Private Sub optSource_Click(Index As Integer)
'    Set mPic = Nothing
'    modHttpServer.ClearReceivedPicture
'    Dim uploadUrl As String
'
'    If Index = 0 Then
'        If modHttpServer.StartLocalHttpServer(Me.hwnd, picImage, BoundPort, sessionToken) Then
'            uploadUrl = modHttpServer.GetLocalUploadUrl()
'            Debug.Print uploadUrl
'            Set picImage.picture = QRCodegenBarcode(modHttpServer.GetLocalUploadUrl(), 0, 120, True)
'        Else
'            Set picImage.picture = Nothing
'            picImage.Cls
'            BoundPort = 0
'            sessionToken = ""
'            MsgBox "Der lokale Webserver konnte nicht gestartet werden (keine aktive LAN-Verbindung gefunden).", vbExclamation, "Lokaler Webserver"
'        End If
'    Else
'        modHttpServer.StopLocalHttpServer
'        Set picImage.picture = QRCodegenBarcode("https://ww-a.de/pixlin/upload.php?t=1234567890", 0, 120, True)
'    End If
'
'    SaveSetting App.Title, "Options", "ReciveSource", Index
'End Sub

Private Sub optSource_Click(Index As Integer)
    Dim uploadUrl As String

    tmrCloudPoll.Enabled = False
    Set mPic = Nothing
    modHttpServer.ClearReceivedPicture

    If Index = 0 Then
        If modHttpServer.StartLocalHttpServer(Me.hwnd, picImage, BoundPort, SessionToken) Then
            uploadUrl = modHttpServer.GetLocalUploadUrl()
            Debug.Print uploadUrl
            mCurrentQrUrl = uploadUrl
            Set picImage.Picture = QRCodegenBarcode(uploadUrl, 0, 120, True)
        Else
            Set picImage.Picture = Nothing
            picImage.Cls
            BoundPort = 0
            SessionToken = ""
            mCurrentQrUrl = ""
            MsgBox "Der lokale Webserver konnte nicht gestartet werden (keine aktive LAN-Verbindung gefunden).", vbExclamation, "Lokaler Webserver"
        End If
    Else
        modHttpServer.StopLocalHttpServer
        If Len(SessionToken) = 0 Then SessionToken = modHttpServer.GenerateSessionToken()
        uploadUrl = CLOUD_UPLOAD_BASE_URL & "?t=" & SessionToken
        mCurrentQrUrl = uploadUrl
        Set picImage.Picture = QRCodegenBarcode(uploadUrl, 0, 120, True)
        Debug.Print uploadUrl
        tmrCloudPoll.Interval = 1500
        tmrCloudPoll.Enabled = True
    End If

    SaveSetting App.Title, "Options", "ReciveSource", Index
End Sub

Private Sub tmrCloudPoll_Timer()
    Dim xmlhttp As Object
    Dim pollUrl As String
    Dim imgBytes() As Byte
    Dim tempFile As String
    Dim fn As Integer
    Dim newPic As StdPicture
    Dim seqHeader As String

    If mIsPolling Or Len(SessionToken) = 0 Then Exit Sub
    mIsPolling = True

    On Error GoTo PollCleanup
    pollUrl = CLOUD_UPLOAD_BASE_URL & "?t=" & SessionToken & "&action=poll&last=" & CStr(CloudLastSeq)
    Debug.Print pollUrl
    Set xmlhttp = CreateObject("MSXML2.ServerXMLHTTP")
    xmlhttp.Open "GET", pollUrl, False
    xmlhttp.setRequestHeader "Cache-Control", "no-store"
    xmlhttp.send

    If xmlhttp.Status = 200 Then
        imgBytes = xmlhttp.responseBody
        If UBound(imgBytes) >= 0 Then
            seqHeader = xmlhttp.getResponseHeader("X-Image-Seq")
            If Val(seqHeader) > 0 Then
                CloudLastSeq = Val(seqHeader)
            Else
                CloudLastSeq = CloudLastSeq + 1
            End If

            tempFile = GetTempFolder() & "pl_cloud_" & SessionToken & "_" & CStr(CloudLastSeq) & ".jpg"
            fn = FreeFile
            Open tempFile For Binary Access Write As #fn
            Put #fn, , imgBytes
            Close #fn
            fn = 0

            Set newPic = modGdiPlus.OpenPicture(tempFile)
            On Error Resume Next
            Kill tempFile
            On Error GoTo PollCleanup

            If Not newPic Is Nothing Then
                Set mPic = newPic
                modHttpServer.SetExternalReceivedPicture newPic, picImage
            End If
        End If
    ElseIf xmlhttp.Status = 410 Then
        ' Timer während Dialogausgabe und Token-Erneuerung anhalten
        tmrCloudPoll.Enabled = False
        mIsPolling = False

        ' Neuen Token und neuen QR-Code erzeugen
        SessionToken = modHttpServer.GenerateSessionToken()
        CloudLastSeq = 0
        mCurrentQrUrl = CLOUD_UPLOAD_BASE_URL & "?t=" & SessionToken

        Set mPic = Nothing
        modHttpServer.ClearReceivedPicture
        Set picImage.Picture = QRCodegenBarcode(mCurrentQrUrl, 0, 120, True)

        If MsgBox("Die Server-Sitzung ist abgelaufen." & vbCrLf & _
               "Es wurde ein neuer QR-Code erzeugt. Scanne den Code erneut mit dem Smartphone.", _
               vbInformation Or vbOKCancel, "Sitzung abgelaufen") = vbCancel Then
            mRet = False
            Me.Hide
            Exit Sub
        End If

        ' Polling für die neue Sitzung wieder starten
        tmrCloudPoll.Enabled = True
        Exit Sub
    Else
        Debug.Print xmlhttp.Status
    End If

PollCleanup:
    On Error Resume Next
    If fn <> 0 Then Close #fn
    mIsPolling = False
End Sub
