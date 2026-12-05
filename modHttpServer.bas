Attribute VB_Name = "modHttpServer"
' ==============================================================================
' Modul:   modHttpServer
' Projekt: Pixel-Lineal (Version 4.0)
' Autor:   WW-Anwendungsentwicklung (W. Wolf) - https://www.ww-a.de
' Lizenz:  MIT License - Freie Verwendung, Bearbeitung und Weitergabe gestattet,
'          sofern dieser Urheberrechts- und Lizenzvermerk erhalten bleibt.
'          Ohne Gewährleistung / Haftung für eventuelle Schäden.
' ==============================================================================
Option Explicit

' ==============================================================================
' Private Types
' ==============================================================================
Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type MIB_IPADDRROW
    dwAddr As Long
    dwIndex As Long
    dwMask As Long
    dwBCastAddr As Long
    dwReasmSize As Long
    unused1 As Integer
    wType As Integer
End Type

Private Type SOCKADDR_IN
    sin_family As Integer
    sin_port As Integer
    sin_addr As Long
    sin_zero(0 To 7) As Byte
End Type

Private Type WSADATA
    wVersion As Integer
    wHighVersion As Integer
    szDescription(0 To 256) As Byte
    szSystemStatus(0 To 128) As Byte
    iMaxSockets As Integer
    iMaxUdpDg As Integer
    lpVendorInfo As Long
End Type

' ==============================================================================
' Private Variablen / Konstanten
' ==============================================================================
Private Const AF_INET As Long = 2
Private Const FD_ACCEPT As Long = &H8
Private Const FD_CLOSE As Long = &H20
Private Const FD_READ As Long = &H1
Private Const GWL_WNDPROC As Long = -4
Private Const INADDR_ANY As Long = 0
Private Const INVALID_SOCKET As Long = -1
Private Const IPPROTO_TCP As Long = 6
Private Const MAX_LOCAL_UPLOAD_BYTES As Long = 5000000 ' Max. 5 MB upload
Private Const NO_ERROR As Long = 0
Private Const SOCK_STREAM As Long = 1
Private Const SOCKET_ERROR As Long = -1
Private Const WM_SOCKET As Long = &H400 + 215

Private mBoundPort As Long
Private mClientSocket As Long
Private mContentLength As Long
Private mCurrentRemoteIP As String
Private mHeaderParsed As Boolean
Private mHostHwnd As Long
Private mListenSocket As Long
Private mPinnedClientIP As String
Private mLocalIP As String
Private mPrevWndProc As Long
Private mReceivedPic As StdPicture
Private mRecvBuffer() As Byte
Private mRecvLen As Long
Private mSessionToken As String
Private mTargetPicBox As PictureBox
Private mWsaStarted As Boolean


' ==============================================================================
' Private Deklarationen
' ==============================================================================
Private Declare Function accept Lib "ws2_32.dll" ( _
    ByVal s As Long, _
    ByRef addr As SOCKADDR_IN, _
    ByRef addrlen As Long) As Long

Private Declare Function bind Lib "ws2_32.dll" ( _
    ByVal s As Long, _
    ByRef Name As SOCKADDR_IN, _
    ByVal namelen As Long) As Long
    
Private Declare Function BitBlt Lib "gdi32" ( _
    ByVal hDestDC As Long, ByVal X As Long, _
    ByVal Y As Long, _
    ByVal nWidth As Long, _
    ByVal nHeight As Long, _
    ByVal hSrcDC As Long, _
    ByVal xSrc As Long, _
    ByVal ySrc As Long, _
    ByVal dwRop As Long) As Long

Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" ( _
    ByVal lpPrevWndFunc As Long, _
    ByVal hwnd As Long, _
    ByVal Msg As Long, _
    ByVal wParam As Long, _
    ByVal lParam As Long) As Long

Private Declare Function closesocket Lib "ws2_32.dll" ( _
    ByVal s As Long) As Long

Private Declare Function CoCreateGuid Lib "ole32.dll" ( _
    ByRef pguid As GUID) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    Destination As Any, _
    Source As Any, _
    ByVal Length As Long)

Private Declare Function GetBestInterface Lib "iphlpapi.dll" ( _
    ByVal dwDestAddr As Long, _
    ByRef pdwBestIfIndex As Long) As Long

Private Declare Function GetIpAddrTable Lib "iphlpapi.dll" ( _
    ByRef pIpAddrTable As Any, _
    ByRef pdwSize As Long, _
    ByVal bOrder As Long) As Long

Private Declare Function getsockname Lib "ws2_32.dll" ( _
    ByVal s As Long, _
    ByRef Name As SOCKADDR_IN, _
    ByRef namelen As Long) As Long

Private Declare Function GetTempPathW Lib "kernel32" ( _
    ByVal nBufferLength As Long, _
    ByVal lpBuffer As Long) As Long

Private Declare Function htons Lib "ws2_32.dll" ( _
    ByVal hostshort As Integer) As Integer

Private Declare Function inet_addr Lib "ws2_32.dll" ( _
    ByVal cp As String) As Long

Private Declare Function inet_ntoa Lib "ws2_32.dll" ( _
    ByVal inn As Long) As Long

Private Declare Function listen Lib "ws2_32.dll" ( _
    ByVal s As Long, _
    ByVal backlog As Long) As Long

Private Declare Function lstrcpyA Lib "kernel32" ( _
    ByVal lpString1 As String, _
    ByVal lpString2 As Long) As Long

Private Declare Function lstrlenA Lib "kernel32" ( _
    ByVal lpString As Long) As Long

Private Declare Function ntohs Lib "ws2_32.dll" ( _
    ByVal netshort As Integer) As Integer

Private Declare Function recv Lib "ws2_32.dll" ( _
    ByVal s As Long, _
    ByRef buf As Any, _
    ByVal Length As Long, _
    ByVal Flags As Long) As Long

Private Declare Function send Lib "ws2_32.dll" ( _
    ByVal s As Long, _
    ByRef buf As Any, _
    ByVal Length As Long, _
    ByVal Flags As Long) As Long

Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
    ByVal hwnd As Long, _
    ByVal nIndex As Long, _
    ByVal dwNewLong As Long) As Long

Private Declare Function socket Lib "ws2_32.dll" ( _
    ByVal af As Long, _
    ByVal s_type As Long, _
    ByVal protocol As Long) As Long

Private Declare Function WSAAsyncSelect Lib "ws2_32.dll" ( _
    ByVal s As Long, _
    ByVal hwnd As Long, _
    ByVal wMsg As Long, _
    ByVal lEvent As Long) As Long

Private Declare Function WSACleanup Lib "ws2_32.dll" () As Long

Private Declare Function WSAStartup Lib "ws2_32.dll" ( _
    ByVal wVersionRequired As Integer, _
    ByRef lpWSAData As WSADATA) As Long

' ==============================================================================
' Public Prozeduren (alphabetisch)
' ==============================================================================

Public Sub ClearReceivedPicture()
    Set mReceivedPic = Nothing
End Sub

Public Function GenerateSessionToken() As String
    GenerateSessionToken = CreateRandomToken()
End Function


Public Function GetLocalUploadUrl() As String
    If mListenSocket <> INVALID_SOCKET And mListenSocket <> 0 And Len(mLocalIP) > 0 And mBoundPort > 0 Then
        GetLocalUploadUrl = "http://" & mLocalIP & ":" & CStr(mBoundPort) & "/upload?t=" & mSessionToken
    End If
End Function

Public Function GetReceivedPicture() As StdPicture
    Set GetReceivedPicture = mReceivedPic
End Function

Public Function GetSessionToken() As String
    GetSessionToken = mSessionToken
End Function

Public Function HasReceivedPicture() As Boolean
    HasReceivedPicture = Not (mReceivedPic Is Nothing)
End Function

Public Sub RefreshTargetPreview()
    If Not mReceivedPic Is Nothing And Not mTargetPicBox Is Nothing Then
        DisplayPictureInTargetBox mTargetPicBox, mReceivedPic
    End If
End Sub

Public Sub SetExternalReceivedPicture(ByVal pic As StdPicture, ByVal targetPicBox As PictureBox)
    Set mReceivedPic = pic
    Set mTargetPicBox = targetPicBox
    If Not mReceivedPic Is Nothing And Not mTargetPicBox Is Nothing Then
        DisplayPictureInTargetBox mTargetPicBox, mReceivedPic
    End If
End Sub

Public Function StartLocalHttpServer( _
    ByVal ownerHwnd As Long, _
    ByVal targetPicBox As PictureBox, _
    ByRef portNumber As Long, _
    ByRef SessionToken As String) As Boolean

    Dim wsa As WSADATA
    Dim sa As SOCKADDR_IN
    Dim saLen As Long
    Dim uPort As Long

    StopLocalHttpServer
    Set mReceivedPic = Nothing

    If ownerHwnd = 0 Or targetPicBox Is Nothing Then Exit Function

    mLocalIP = GetActiveLanIPv4()
    If Len(mLocalIP) = 0 Or mLocalIP = "127.0.0.1" Then Exit Function

    If WSAStartup(&H202, wsa) <> NO_ERROR Then Exit Function
    mWsaStarted = True

    mListenSocket = socket(AF_INET, SOCK_STREAM, IPPROTO_TCP)
    If mListenSocket = INVALID_SOCKET Then
        StopLocalHttpServer
        Exit Function
    End If

    sa.sin_family = AF_INET
    sa.sin_addr = INADDR_ANY
    If portNumber > 0 And portNumber <= 65535 Then
        sa.sin_port = HostToNetPort(portNumber)
    Else
        sa.sin_port = 0
    End If

    If bind(mListenSocket, sa, LenB(sa)) = SOCKET_ERROR Then
        ' Falls ein vorbelegter Port inzwischen belegt ist, auf freien Port ausweichen
        If portNumber > 0 Then
            sa.sin_port = 0
            If bind(mListenSocket, sa, LenB(sa)) = SOCKET_ERROR Then
                StopLocalHttpServer
                Exit Function
            End If
        Else
            StopLocalHttpServer
            Exit Function
        End If
    End If

    saLen = LenB(sa)
    If getsockname(mListenSocket, sa, saLen) = SOCKET_ERROR Then
        StopLocalHttpServer
        Exit Function
    End If

    uPort = NetToHostPort(sa.sin_port)
    If uPort <= 0 Then
        StopLocalHttpServer
        Exit Function
    End If

    If listen(mListenSocket, 4) = SOCKET_ERROR Then
        StopLocalHttpServer
        Exit Function
    End If

    If Len(SessionToken) = 0 Then SessionToken = CreateRandomToken()

    portNumber = uPort
    mBoundPort = uPort
    mSessionToken = SessionToken
    mHostHwnd = ownerHwnd
    Set mTargetPicBox = targetPicBox

    mPrevWndProc = SetWindowLong(mHostHwnd, GWL_WNDPROC, AddressOf HttpServerWndProc)
    If WSAAsyncSelect(mListenSocket, mHostHwnd, WM_SOCKET, FD_ACCEPT) = SOCKET_ERROR Then
        StopLocalHttpServer
        Exit Function
    End If

    StartLocalHttpServer = True
End Function

Public Sub StopLocalHttpServer()
    CloseClientSocket

    If mListenSocket <> INVALID_SOCKET And mListenSocket <> 0 Then
        closesocket mListenSocket
        mListenSocket = INVALID_SOCKET
    End If

    If mPrevWndProc <> 0 And mHostHwnd <> 0 Then
        SetWindowLong mHostHwnd, GWL_WNDPROC, mPrevWndProc
        mPrevWndProc = 0
    End If

    If mWsaStarted Then
        WSACleanup
        mWsaStarted = False
    End If

    Set mTargetPicBox = Nothing
    mHostHwnd = 0
    mBoundPort = 0
    mLocalIP = ""
End Sub

' ==============================================================================
' Private Prozeduren (alphabetisch)
' ==============================================================================

Private Sub AppendRecvBytes(ByRef chunk() As Byte, ByVal byteCount As Long)
    Dim newLen As Long

    If byteCount <= 0 Then Exit Sub
    newLen = mRecvLen + byteCount
    If mRecvLen = 0 Then
        ReDim mRecvBuffer(0 To newLen - 1)
    Else
        ReDim Preserve mRecvBuffer(0 To newLen - 1)
    End If
    CopyMemory mRecvBuffer(mRecvLen), chunk(0), byteCount
    mRecvLen = newLen
End Sub

Private Function BuildMobileUploadHtml(ByVal token As String) As String
    Dim h(0 To 52) As String

    h(0) = "<!DOCTYPE html><html lang=""de""><head><meta charset=""utf-8"">"
    h(1) = "<meta name=""viewport"" content=""width=device-width,initial-scale=1,maximum-scale=1"">"
    h(2) = "<title>PixelLineal – Foto senden (Lokal)</title>"
    h(3) = "<style>"
    h(4) = "body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;background:#181a1f;color:#f1f3f5;margin:0;padding:20px;display:flex;flex-direction:column;align-items:center;justify-content:center;min-height:92vh;text-align:center}"
    h(5) = ".card{background:#23272f;border-radius:16px;padding:26px 20px;max-width:400px;width:100%;box-shadow:0 10px 30px rgba(0,0,0,.4)}"
    h(6) = "h1{font-size:1.25rem;margin:0 0 8px}p.sub{font-size:.92rem;color:#adb5bd;margin:0 0 18px}"
    h(7) = ".privacy-box{background:#1b1e24;border:1px solid #323844;border-radius:10px;padding:12px;margin-bottom:18px;text-align:left;font-size:.8rem;color:#cbd5e1;line-height:1.45}"
    h(8) = ".privacy-box ul{margin:6px 0 10px 18px;padding:0}.privacy-box li{margin-bottom:4px}"
    h(9) = ".consent-row{display:flex;align-items:flex-start;gap:9px;cursor:pointer;font-size:.84rem;color:#f8fafc;font-weight:500;padding-top:4px;border-top:1px solid #2c323d}"
    h(10) = ".consent-row input[type=checkbox]{margin-top:2px;width:17px;height:17px;accent-color:#3b82f6;flex-shrink:0}"
    h(11) = ".btn{display:block;width:100%;padding:15px 0;border:none;border-radius:12px;background:#3b82f6;color:#fff;font-size:1.05rem;font-weight:600;cursor:pointer;transition:background .15s}"
    h(12) = ".btn:active{background:#2563eb}.btn.disabled{background:#4b5563;color:#9ca3af;pointer-events:none}"
    h(13) = "input[type=file]{display:none}#st{margin-top:16px;font-size:.94rem;min-height:1.4em;color:#93c5fd}"
    h(14) = "</style></head><body><div class=""card"">"
    h(15) = "<h1>PixelLineal Bild-Transfer (WLAN)</h1>"
    h(16) = "<p class=""sub"">Foto aufnehmen oder aus der Galerie wählen</p>"
    h(17) = "<div class=""privacy-box"">"
    h(18) = "<strong>Datenschutz- &amp; Sicherheitshinweis (Lokales Netz):</strong>"
    h(19) = "<ul>"
    h(20) = "<li>Ihr Bild wird im Browser verkleinert, dabei werden <strong>EXIF-/GPS-Metadaten entfernt</strong>.</li>"
    h(21) = "<li>Die Übertragung erfolgt <strong>direkt im lokalen Netzwerk (WLAN/LAN)</strong> an Ihren PC, ohne Speicherung auf externen Internet-Servern.</li>"
    h(22) = "<li>Hinweis: Die lokale Verbindung nutzt unverschlüsseltes <strong>HTTP</strong> – verwenden Sie diesen Modus nur in <strong>vertrauenswürdigen privaten Netzwerken</strong>.</li>"
    h(23) = "</ul>"
    h(24) = "<label class=""consent-row"" for=""chkConsent"">"
    h(25) = "<input id=""chkConsent"" type=""checkbox"">"
    h(26) = "<span>Ich habe die Hinweise zur lokalen Netzwerkübertragung zur Kenntnis genommen und stimme zu.</span>"
    h(27) = "</label></div>"
    h(28) = "<label id=""btnCam"" class=""btn disabled"" for=""cam"">Kamera / Bild wählen</label>"
    h(29) = "<input id=""cam"" type=""file"" accept=""image/*"" disabled>"
    h(30) = "<div id=""st"">Bitte zuerst Hinweis bestätigen</div></div>"
    h(31) = "<script>"
    h(32) = "const inp=document.getElementById('cam'),st=document.getElementById('st'),btn=document.getElementById('btnCam'),chk=document.getElementById('chkConsent');"
    h(33) = "function updateBtn(){"
    h(34) = "if(chk.checked){inp.disabled=false;btn.classList.remove('disabled');if(st.textContent==='Bitte zuerst Hinweis bestätigen'){st.style.color='#93c5fd';st.textContent='Bereit';}}"
    h(35) = "else{inp.disabled=true;btn.classList.add('disabled');st.style.color='#93c5fd';st.textContent='Bitte zuerst Hinweis bestätigen';}}"
    h(36) = "chk.addEventListener('change',updateBtn);"
    h(37) = "inp.addEventListener('change',async()=>{"
    h(38) = "const f=inp.files&&inp.files[0];if(!f||!chk.checked)return;"
    h(39) = "st.style.color='#93c5fd';st.textContent='Bild wird vorbereitet...';"
    h(40) = "try{"
    h(41) = "const bmp=await createImageBitmap(f);"
    h(42) = "const maxDim=2048;let w=bmp.width,h=bmp.height;"
    h(43) = "if(w>maxDim||h>maxDim){const r=Math.min(maxDim/w,maxDim/h);w=Math.round(w*r);h=Math.round(h*r);}"
    h(44) = "const c=document.createElement('canvas');c.width=w;c.height=h;"
    h(45) = "c.getContext('2d').drawImage(bmp,0,0,w,h);"
    h(46) = "const blob=await new Promise(res=>c.toBlob(res,'image/jpeg',0.9));"
    h(47) = "st.textContent='Übertrage an PixelLineal...';"
    h(48) = "const resp=await fetch('/upload?t=" & token & "',{method:'POST',headers:{'Content-Type':'image/jpeg','X-Privacy-Consent':'1'},body:blob});"
    h(49) = "if(resp.ok){st.style.color='#4ade80';st.textContent='Erfolgreich übertragen!';}"
    h(50) = "else{st.style.color='#f87171';st.textContent='Fehler: HTTP '+resp.status;}"
    h(51) = "}catch(e){st.style.color='#f87171';st.textContent='Fehler: '+e.message;}"
    h(52) = "inp.value='';});</script></body></html>"

    BuildMobileUploadHtml = Join(h, vbCrLf)
End Function

Private Function CheckAndPinClientIP(ByVal clientIP As String) As Boolean
    Dim cleanIP As String

    cleanIP = Trim$(clientIP)
    If Len(cleanIP) = 0 Then Exit Function

    ' IPv6-mapped IPv4-Adressen (z. B. "::ffff:192.168.178.42") vereinheitlichen
    If LCase$(Left$(cleanIP, 7)) = "::ffff:" Then
        cleanIP = mid$(cleanIP, 8)
    End If

    ' Erster Zugriff mit gültigem Token -> IP fest binden (Pinning)
    If Len(mPinnedClientIP) = 0 Then
        mPinnedClientIP = cleanIP
        CheckAndPinClientIP = True
        Exit Function
    End If

    ' Jeder weitere Zugriff muss exakt von derselben Quell-IP stammen
    CheckAndPinClientIP = (StrComp(mPinnedClientIP, cleanIP, vbTextCompare) = 0)
End Function

Private Sub CloseClientSocket()
    If mClientSocket <> INVALID_SOCKET And mClientSocket <> 0 Then
        closesocket mClientSocket
        mClientSocket = INVALID_SOCKET
    End If
    Erase mRecvBuffer
    mRecvLen = 0
    mHeaderParsed = False
    mContentLength = 0
End Sub

Private Function CreateRandomToken() As String
    Dim g As GUID

    CoCreateGuid g
    CreateRandomToken = Right$("00000000" & Hex$(g.Data1), 8) & _
                        Right$("0000" & Hex$(g.Data2), 4) & _
                        Right$("0000" & Hex$(g.Data3), 4)
End Function

Private Sub DisplayPictureInTargetBox(ByVal picBox As PictureBox, ByVal pic As StdPicture)
    Dim oldScaleMode As Integer
    Dim boxW As Long, boxH As Long
    Dim srcW As Long, srcH As Long
    Dim dstW As Long, dstH As Long
    Dim dstX As Long, dstY As Long
    Dim ratio As Double
    Dim memDC As Long, hBmp As Long, hOldBmp As Long

    If picBox Is Nothing Or pic Is Nothing Then Exit Sub

    oldScaleMode = picBox.ScaleMode
    picBox.ScaleMode = vbPixels
    picBox.AutoRedraw = True

    boxW = picBox.ScaleWidth
    boxH = picBox.ScaleHeight
    srcW = picBox.scaleX(pic.Width, vbHimetric, vbPixels)
    srcH = picBox.scaleY(pic.Height, vbHimetric, vbPixels)

    If boxW > 0 And boxH > 0 And srcW > 0 And srcH > 0 Then
        ratio = boxW / srcW
        If (boxH / srcH) < ratio Then ratio = boxH / srcH
        If ratio > 1# Then ratio = 1#

        dstW = CLng(srcW * ratio)
        dstH = CLng(srcH * ratio)
        dstX = (boxW - dstW) \ 2
        dstY = (boxH - dstH) \ 2

        Set picBox.Picture = Nothing
        picBox.Cls

        memDC = CreateCompatibleDC(picBox.hDC)
        hBmp = CreateCompatibleBitmap(picBox.hDC, dstW, dstH)
        hOldBmp = SelectObject(memDC, hBmp)

        modGdiPlus.DrawPicturePart pic, memDC, dstW, dstH, 0, 0, srcW, srcH
        BitBlt picBox.hDC, dstX, dstY, dstW, dstH, memDC, 0, 0, &HCC0020

        SelectObject memDC, hOldBmp
        DeleteObject hBmp
        DeleteDC memDC

        Set picBox.Picture = picBox.image
        picBox.Refresh
    End If

    picBox.ScaleMode = oldScaleMode
End Sub

Private Function FindHeaderEnd(ByRef buf() As Byte, ByVal bufLen As Long) As Long
    Dim i As Long

    FindHeaderEnd = -1
    If bufLen < 4 Then Exit Function

    For i = 0 To bufLen - 4
        If buf(i) = 13 And buf(i + 1) = 10 And buf(i + 2) = 13 And buf(i + 3) = 10 Then
            FindHeaderEnd = i + 4
            Exit Function
        End If
    Next i
End Function

Private Function GetActiveLanIPv4() As String
    Dim bestIfIdx As Long
    Dim destIp As Long
    Dim bufSize As Long
    Dim buf() As Byte
    Dim numEntries As Long
    Dim rowOffset As Long
    Dim row As MIB_IPADDRROW
    Dim i As Long
    Dim ipStr As String

    destIp = inet_addr("8.8.8.8")
    If GetBestInterface(destIp, bestIfIdx) <> NO_ERROR Then Exit Function

    bufSize = 0
    GetIpAddrTable ByVal 0&, bufSize, 0&
    If bufSize <= 0 Then Exit Function

    ReDim buf(0 To bufSize - 1)
    If GetIpAddrTable(buf(0), bufSize, 0&) <> NO_ERROR Then Exit Function

    CopyMemory numEntries, buf(0), 4&
    For i = 0 To numEntries - 1
        rowOffset = 4& + (i * LenB(row))
        If rowOffset + LenB(row) <= bufSize Then
            CopyMemory row, buf(rowOffset), LenB(row)
            If row.dwIndex = bestIfIdx Then
                ipStr = IpLongToString(row.dwAddr)
                If Len(ipStr) > 0 And ipStr <> "0.0.0.0" And ipStr <> "127.0.0.1" Then
                    GetActiveLanIPv4 = ipStr
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function GetHeaderValue(ByVal rawHeader As String, ByVal headerName As String) As String
    Dim lines() As String
    Dim i As Long
    Dim prefix As String

    prefix = LCase$(headerName) & ":"
    lines = Split(rawHeader, vbCrLf)
    For i = 1 To UBound(lines)
        If LCase$(Left$(Trim$(lines(i)), Len(prefix))) = prefix Then
            GetHeaderValue = Trim$(mid$(Trim$(lines(i)), Len(prefix) + 1))
            Exit Function
        End If
    Next i
End Function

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

Private Sub HandleAccept()
    Dim saClient As SOCKADDR_IN
    Dim saLen As Long
    Dim newSock As Long

    saLen = LenB(saClient)
    newSock = accept(mListenSocket, saClient, saLen)
    If newSock = INVALID_SOCKET Then Exit Sub

    CloseClientSocket
    mClientSocket = newSock
    mCurrentRemoteIP = IpLongToString(saClient.sin_addr)

    WSAAsyncSelect mClientSocket, mHostHwnd, WM_SOCKET, FD_READ Or FD_CLOSE
End Sub

Private Sub HandleClientRead()
    Dim chunk(0 To 32767) As Byte
    Dim nRead As Long
    Dim hdrEnd As Long
    Dim hdrBytes() As Byte
    Dim rawHeader As String
    Dim firstLine As String
    Dim parts() As String
    Dim method As String
    Dim urlPath As String
    Dim bodyStart As Long

    Do
        nRead = recv(mClientSocket, chunk(0), 32768, 0)
        If nRead <= 0 Then Exit Do
        AppendRecvBytes chunk, nRead
    Loop

    If mRecvLen <= 0 Then Exit Sub

    hdrEnd = FindHeaderEnd(mRecvBuffer, mRecvLen)
    If hdrEnd < 0 Then Exit Sub

    ReDim hdrBytes(0 To hdrEnd - 1)
    CopyMemory hdrBytes(0), mRecvBuffer(0), hdrEnd
    rawHeader = StrConv(hdrBytes, vbUnicode)

    firstLine = Split(rawHeader, vbCrLf)(0)
    parts = Split(firstLine, " ")
    If UBound(parts) < 1 Then
        SendHttpResponse 400, "text/plain; charset=utf-8", "Bad Request"
        CloseClientSocket
        Exit Sub
    End If

    method = UCase$(parts(0))
    urlPath = parts(1)

    If InStr(1, urlPath, "t=" & mSessionToken, vbBinaryCompare) = 0 Then
        SendHttpResponse 403, "text/plain; charset=utf-8", "Ungueltiger oder abgelaufener Token"
        CloseClientSocket
        Exit Sub
    End If
    
    ' Quell-IP beim ersten gültigen Scan fest binden, danach nur noch diese IP zulassen
    If Not CheckAndPinClientIP(mCurrentRemoteIP) Then
        SendHttpResponse 403, "text/plain; charset=utf-8", "Zugriff verweigert (IP-Bindung aktiv)"
        CloseClientSocket
        Exit Sub
    End If

    If method = "GET" Then
        SendHttpResponse 200, "text/html; charset=utf-8", BuildMobileUploadHtml(mSessionToken)
        CloseClientSocket
        Exit Sub

    ElseIf method = "POST" Then
        If Not mHeaderParsed Then
            mContentLength = Val(GetHeaderValue(rawHeader, "Content-Length"))
            mHeaderParsed = True
        End If

        If mContentLength <= 0 Or mContentLength > MAX_LOCAL_UPLOAD_BYTES Then
            SendHttpResponse 413, "text/plain; charset=utf-8", "Payload Too Large"
            CloseClientSocket
            Exit Sub
        End If

        bodyStart = hdrEnd
        If (mRecvLen - bodyStart) >= mContentLength Then
            ProcessUploadedBody bodyStart, mContentLength
        End If
    Else
        SendHttpResponse 405, "text/plain; charset=utf-8", "Method Not Allowed"
        CloseClientSocket
    End If
End Sub

Private Function HostToNetPort(ByVal hostPort As Long) As Integer
    Dim uVal As Integer

    If hostPort > 32767 Then
        uVal = CInt(hostPort - 65536)
    Else
        uVal = CInt(hostPort)
    End If
    HostToNetPort = htons(uVal)
End Function

Private Function HttpServerWndProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim sockEvent As Long

    If uMsg = WM_SOCKET Then
        sockEvent = lParam And &HFFFF&
        If wParam = mListenSocket And sockEvent = FD_ACCEPT Then
            HandleAccept
        ElseIf wParam = mClientSocket Then
            If (sockEvent And FD_READ) <> 0 Then HandleClientRead
            If (sockEvent And FD_CLOSE) <> 0 Then CloseClientSocket
        End If
        HttpServerWndProc = 0
        Exit Function
    End If

    HttpServerWndProc = CallWindowProc(mPrevWndProc, hwnd, uMsg, wParam, lParam)
End Function

Private Function IpLongToString(ByVal ipAddr As Long) As String
    Dim ptr As Long
    Dim nLen As Long
    Dim buf As String

    ptr = inet_ntoa(ipAddr)
    If ptr = 0 Then Exit Function
    nLen = lstrlenA(ptr)
    If nLen <= 0 Then Exit Function
    buf = String$(nLen, vbNullChar)
    lstrcpyA buf, ptr
    IpLongToString = buf
End Function

Private Function NetToHostPort(ByVal netPort As Integer) As Long
    Dim hVal As Integer

    hVal = ntohs(netPort)
    If hVal < 0 Then
        NetToHostPort = CLng(hVal) + 65536
    Else
        NetToHostPort = CLng(hVal)
    End If
End Function

Private Sub ProcessUploadedBody(ByVal bodyOffset As Long, ByVal bodyLen As Long)
    Dim tempFile As String
    Dim fn As Integer
    Dim imgBytes() As Byte
    Dim picTarget As PictureBox

    On Error GoTo ProcessErr

    ReDim imgBytes(0 To bodyLen - 1)
    CopyMemory imgBytes(0), mRecvBuffer(bodyOffset), bodyLen

    tempFile = GetTempFolder() & "pl_cam_" & mSessionToken & ".jpg"
    fn = FreeFile
    Open tempFile For Binary Access Write As #fn
    Put #fn, , imgBytes
    Close #fn
    fn = 0

    Set mReceivedPic = modGdiPlus.OpenPicture(tempFile)
    On Error Resume Next
    Kill tempFile
    On Error GoTo ProcessErr

    Set picTarget = mTargetPicBox
    If Not mReceivedPic Is Nothing And Not picTarget Is Nothing Then
        DisplayPictureInTargetBox picTarget, mReceivedPic
    End If

    SendHttpResponse 200, "text/plain; charset=utf-8", "OK"
    CloseClientSocket
    Exit Sub

ProcessErr:
    On Error Resume Next
    If fn <> 0 Then Close #fn
    If Len(tempFile) > 0 Then Kill tempFile
    SendHttpResponse 500, "text/plain; charset=utf-8", "Server Error"
    CloseClientSocket
End Sub

Private Sub SendHttpResponse(ByVal statusCode As Long, ByVal contentType As String, ByVal bodyText As String)
    Dim statusText As String
    Dim bodyUtf8() As Byte
    Dim headerText As String
    Dim headerBytes() As Byte
    Dim totalPacket() As Byte
    Dim hLen As Long, bLen As Long

    Select Case statusCode
        Case 200: statusText = "OK"
        Case 400: statusText = "Bad Request"
        Case 403: statusText = "Forbidden"
        Case 405: statusText = "Method Not Allowed"
        Case 413: statusText = "Payload Too Large"
        Case Else: statusText = "Internal Server Error"
    End Select

    bodyUtf8 = ToUtf8Bytes(bodyText)
    bLen = UBound(bodyUtf8) + 1

    headerText = "HTTP/1.1 " & CStr(statusCode) & " " & statusText & vbCrLf & _
                 "Content-Type: " & contentType & vbCrLf & _
                 "Content-Length: " & CStr(bLen) & vbCrLf & _
                 "Cache-Control: no-store" & vbCrLf & _
                 "Connection: close" & vbCrLf & vbCrLf

    headerBytes = StrConv(headerText, vbFromUnicode)
    hLen = UBound(headerBytes) + 1

    ReDim totalPacket(0 To hLen + bLen - 1)
    CopyMemory totalPacket(0), headerBytes(0), hLen
    If bLen > 0 Then CopyMemory totalPacket(hLen), bodyUtf8(0), bLen

    send mClientSocket, totalPacket(0), hLen + bLen, 0
End Sub

Private Function ToUtf8Bytes(ByVal sText As String) As Byte()
    Dim i As Long
    Dim ch As Long
    Dim res() As Byte
    Dim idx As Long

    ReDim res(0 To Len(sText) * 3)
    For i = 1 To Len(sText)
        ch = AscW(mid$(sText, i, 1)) And &HFFFF&
        If ch < &H80& Then
            res(idx) = CByte(ch)
            idx = idx + 1
        ElseIf ch < &H800& Then
            res(idx) = CByte(&HC0& Or (ch \ &H40&))
            res(idx + 1) = CByte(&H80& Or (ch And &H3F&))
            idx = idx + 2
        Else
            res(idx) = CByte(&HE0& Or (ch \ &H1000&))
            res(idx + 1) = CByte(&H80& Or ((ch \ &H40&) And &H3F&))
            res(idx + 2) = CByte(&H80& Or (ch And &H3F&))
            idx = idx + 3
        End If
    Next i

    If idx > 0 Then
        ReDim Preserve res(0 To idx - 1)
    Else
        ReDim res(0 To 0)
    End If
    ToUtf8Bytes = res
End Function

