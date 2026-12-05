Attribute VB_Name = "modMouseWheel"
Option Explicit

Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" ( _
    ByVal hwnd As Long, _
    ByVal nIndex As Long, _
    ByVal dwNewLong As Long) As Long

Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" ( _
    ByVal lpPrevWndFunc As Long, _
    ByVal hwnd As Long, _
    ByVal Msg As Long, _
    ByVal wParam As Long, _
    ByVal lParam As Long) As Long

Private Const GWL_WNDPROC As Long = -4
Public Const WM_MOUSEWHEEL As Long = &H20A

Private m_OldWndProc As Long
Private m_SubclassedHwnd As Long
Private m_TargetForm As Object

' Subclassing starten
Public Sub HookMouseWheel(ByVal frm As Object)
    If m_OldWndProc = 0 Then
        Set m_TargetForm = frm
        m_SubclassedHwnd = frm.hwnd
        m_OldWndProc = SetWindowLong(frm.hwnd, GWL_WNDPROC, AddressOf WindowProc)
    End If
End Sub

' Subclassing aufheben (Zwingend vor dem Schlieﬂen der Form!)
Public Sub UnhookMouseWheel()
    If m_OldWndProc <> 0 Then
        Call SetWindowLong(m_SubclassedHwnd, GWL_WNDPROC, m_OldWndProc)
        m_OldWndProc = 0
        m_SubclassedHwnd = 0
        Set m_TargetForm = Nothing
    End If
End Sub

' Die abgefangene Fenster-Prozedur
Private Function WindowProc(ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    On Error Resume Next
    
    If Msg = WM_MOUSEWHEEL Then
        Dim zDelta As Integer
        ' Das High-Word von wParam enth‰lt die Scroll-Richtung & -Distanz (+120 / -120)
        zDelta = HIWORD(wParam)
        
        ' Verteilung an das aktive Formular
        If Not frmImage Is Nothing Then
            m_TargetForm.HandleMouseWheel zDelta
        End If
        
        ' Botschaft abgefangen -> Ausstieg ohne Weiterleitung
        WindowProc = 0
        Exit Function
    End If
    
    ' Alle anderen Windows-Botschaften an die originale WindowProc weiterleiten
    WindowProc = CallWindowProc(m_OldWndProc, hwnd, Msg, wParam, lParam)
End Function

' Hilfsfunktion zur Extraktion des High-Words
Private Function HIWORD(ByVal LongIn As Long) As Integer
    HIWORD = (LongIn \ &H10000) And &HFFFF&
End Function

