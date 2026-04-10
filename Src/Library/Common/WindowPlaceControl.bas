Attribute VB_Name = "WindowPlaceControl"
Option Explicit

Public Enum E_APPWINDOWPLACE
    enmSW_HIDE = 0
    enmSW_SHOWNORMAL
    enmSW_SHOWMINIMIZED
    enmSW_MAXIMIZE
    enmSW_SHOWNOACTIVATE
    enmSW_SHOW
    enmSW_MINIMIZE
    enmSW_SHOWMINNOACTIVE
    enmSW_SHOWNA
    enmSW_RESTORE
End Enum

'Public Type T_POINTAPIWIN
'    X As Long
'    Y As Long
'End Type

'Public Type T_RECTWIN
'    Left As Long
'    Top As Long
'    Right As Long
'    Bottom As Long
'End Type


'Private Type T_WINDOWPLACEMENT
'    Length As Long
'    Flags As Long
'    ShowCmd As Long
'    MinPos As T_POINTAPIWIN
'    MaxPos As T_POINTAPIWIN
'    NormalPos As T_RECTWIN
'End Type


'Private Declare Function GetWindowPlacement Lib "user32" (ByVal lpdwHWND As Long, lpTPlace As T_WINDOWPLACEMENT) As Long
'Private Declare Function SetWindowPlacement Lib "user32" (ByVal lpdwHWND As Long, lpTPlace As T_WINDOWPLACEMENT) As Long
'Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpszClassName As String, ByVal lpszWindowName As String) As Long
'Private Declare Function SetForegroundWindow Lib "user32" (ByVal lpdwHWND As Long) As Long


' 指定Windowの表示状態の取得
Public Function pfunGetAppWindowState(ByVal strTargetCaption As String, _
                                      enmWS As E_APPWINDOWPLACE, _
                                      typMinPos As POINTAPI, _
                                      typMaxPos As POINTAPI, _
                                      typWinRect As RECT) As Boolean

    Dim blnRet          As Boolean
    Dim target_hwnd     As Long
    Dim wp              As WINDOWPLACEMENT

    Call Err.Clear
    On Error GoTo Err
    
    blnRet = False
    
    ' 対象ｳｨﾝﾄﾞｳを検出
    target_hwnd = FindWindow(vbNullString, strTargetCaption)

    ' ｳｨﾝﾄﾞｳの位置情報を取得
    wp.length = Len(wp)
    Call GetWindowPlacement(target_hwnd, wp)


    ' ｳｨﾝﾄﾞｳの表示状態
    enmWS = E_APPWINDOWPLACE.enmSW_HIDE
    Select Case wp.ShowCmd
        Case 0:     enmWS = E_APPWINDOWPLACE.enmSW_HIDE
        Case 1:     enmWS = E_APPWINDOWPLACE.enmSW_SHOWNORMAL
        Case 2:     enmWS = E_APPWINDOWPLACE.enmSW_SHOWMINIMIZED
        Case 3:     enmWS = E_APPWINDOWPLACE.enmSW_MAXIMIZE
        Case 4:     enmWS = E_APPWINDOWPLACE.enmSW_SHOWMINNOACTIVE
        Case 5:     enmWS = E_APPWINDOWPLACE.enmSW_SHOW
        Case 6:     enmWS = E_APPWINDOWPLACE.enmSW_MINIMIZE
        Case 7:     enmWS = E_APPWINDOWPLACE.enmSW_SHOWMINNOACTIVE
        Case 8:     enmWS = E_APPWINDOWPLACE.enmSW_SHOWNA
        Case 9:     enmWS = E_APPWINDOWPLACE.enmSW_RESTORE
    End Select
    
    ' 最小化時の左上座標
    typMinPos.X = wp.ptMinPosition.X
    typMinPos.Y = wp.ptMinPosition.Y
    
    ' 最大化時の左上座標
    typMaxPos.X = wp.ptMaxPosition.X
    typMaxPos.Y = wp.ptMaxPosition.Y

    ' 通常時の左上と右下
    typWinRect.Left = wp.rcNormalPosition.Left
    typWinRect.Right = wp.rcNormalPosition.Right
    typWinRect.Top = wp.rcNormalPosition.Top
    typWinRect.Bottom = wp.rcNormalPosition.Bottom
    
    blnRet = True

ExitFunc:
    pfunGetAppWindowState = blnRet
    Exit Function
    
Err:
    Resume ExitFunc

End Function

' 指定Windowの表示状態の設定
Public Function pfunSetAppWindowState(ByVal strTargetCaption As String, _
                                      enmWS As E_APPWINDOWPLACE, _
                                      typMinPos As POINTAPI, _
                                      typMaxPos As POINTAPI, _
                                      typWinRect As RECT) As Boolean
    Dim blnRet          As Boolean
    Dim target_hwnd     As Long
    Dim wp              As WINDOWPLACEMENT
    Dim intLp           As Integer

    Call Err.Clear
    On Error GoTo Err
    
    blnRet = False
    
    ' ｳｨﾝﾄﾞｳの表示状態
    wp.length = Len(wp)
    wp.flags = 0
    wp.ShowCmd = 0
    Select Case enmWS
        Case enmSW_HIDE:                wp.ShowCmd = 0
        Case enmSW_SHOWNORMAL:          wp.ShowCmd = 1
        Case enmSW_SHOWMINIMIZED:       wp.ShowCmd = 2
        Case enmSW_MAXIMIZE:            wp.ShowCmd = 3
        Case enmSW_SHOWNOACTIVATE:      wp.ShowCmd = 4
        Case enmSW_SHOW:                wp.ShowCmd = 5
        Case enmSW_MINIMIZE:            wp.ShowCmd = 6
        Case enmSW_SHOWMINNOACTIVE:     wp.ShowCmd = 7
        Case enmSW_SHOWNA:              wp.ShowCmd = 8
        Case enmSW_RESTORE:             wp.ShowCmd = 9
    End Select
        
    ' 最小化時の位置
    wp.ptMinPosition.X = typMinPos.X
    wp.ptMinPosition.Y = typMinPos.Y
    
    ' 最大化時の位置
    wp.ptMaxPosition.X = typMaxPos.X
    wp.ptMaxPosition.Y = typMaxPos.Y

    ' 標準時の位置
    wp.rcNormalPosition.Left = typWinRect.Left
    wp.rcNormalPosition.Right = typWinRect.Right
    wp.rcNormalPosition.Top = typWinRect.Top
    wp.rcNormalPosition.Bottom = typWinRect.Bottom

    ' 対象ｳｨﾝﾄﾞｳを取得
    target_hwnd = FindWindow(vbNullString, strTargetCaption)
    
    ' 対象ｳｨﾝﾄﾞｳへ設定
    Call SetWindowPlacement(target_hwnd, wp)
    
    blnRet = True
    
ExitFunc:
    pfunSetAppWindowState = blnRet
    Exit Function
    
Err:
    Resume ExitFunc
End Function

Public Function pfunSetAppWindowsForground(strTargetCaption As String) As Boolean

    Dim lngRet          As Long
    Dim target_hwnd     As Long

    target_hwnd = FindWindow(vbNullString, strTargetCaption)

    lngRet = SetForegroundWindow(target_hwnd)
    
    pfunSetAppWindowsForground = (lngRet <> 0)

End Function
