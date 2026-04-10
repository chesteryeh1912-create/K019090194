Attribute VB_Name = "ShutDownModule"
Public Const SYS_UPS_INI$ = "\UPS.INI"                '*** UPS設定ファイルの定義
Public Const SYS_UPS_SETTING_MAX% = 16               '*** UPS設定ファイルの定義

Public Type UPSInformationType
    strFindTaskName(1 To SYS_UPS_SETTING_MAX%) As String
End Type
Public typUPSPara    As UPSInformationType          '*** UPS設定情報
'
Public Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Long) As Long
'
Public Const WM_CLOSE = &H10
Public Const WM_QUIT = &H12
'
'*** ================== ***
'*** UPS 設定情報の取得 ***
'*** ================== ***
Public Function blnRead_UPSSetting() As Boolean
    Dim bResult     As Boolean
    Dim intCount    As Integer
    Dim strData()   As String
    Dim strResult   As String
    Dim strFile     As String
    Dim strSection  As String
    Dim strFunction As String
    '
    bResult = True
    '*** ########################## ***
    '*** INI ファイル名フルパス指定 ***
    '*** ########################## ***
    strFile$ = App.Path & SYS_UPS_INI$
    intCount% = intReadTextToString%(strFile$, strData$())
    '*** ############### ***
    '*** UPS設定情報取得 ***
    '*** ############### ***
    If intCount% > 0 Then
        GoSub LsubRead_UPSSetting
    Else
        bResult = False '*** 初期化エラー
    End If
    '
    blnRead_UPSSetting = bResult
    '
    Exit Function
    '
'*** ########### ***
'*** UPS設定情報 ***
'*** ########### ***
LsubRead_UPSSetting:
    '
    strSection$ = "[UPS]"
    With typUPSPara
        For intLp1% = 1 To SYS_UPS_SETTING_MAX%
            strFunction$ = "APPLI" & Format(intLp1%, "00")
            strResult$ = strGetIniFileString$(strSection$, strFunction$, strData$())
            '
            .strFindTaskName(intLp1%) = strResult$
        Next intLp1%
    End With
    '
Return

End Function

'
'*** =========================================== ***
'*** テキストファイル内容をString Bufferに読込む ***
'*** =========================================== ***
Public Function intReadTextToString(ByVal P_strFile As String, _
                                    ByRef O_strBuff() As String) As Integer
    Dim intNum      As Integer
    Dim intCount    As Integer
    Dim str1        As String
    '
    Err.Clear
    On Local Error GoTo LErr
    '
    If Len(Dir$(P_strFile$, 0)) = 0 Then
        GoTo LErr    ' ファイルが無ければ即エラー
    End If
    '
    intCount% = 0
    intNum% = FreeFile
    Open P_strFile$ For Input Lock Read As #intNum%
    '
    Do
        If EOF(intNum%) Then
            Exit Do
        End If
        '
        Line Input #intNum%, str1$          ' １行読込み
        intCount% = intCount% + 1
        '
        ReDim Preserve O_strBuff$(1 To intCount%)
        O_strBuff$(intCount%) = str1$
    Loop
    '
    Close #intNum%
    intReadTextToString% = intCount%
    '
    Exit Function
    '
LErr:
    '
    If intNum% <> 0 Then
        Close intNum%
    End If
    '
    intReadTextToString% = 0
    '
End Function

'
'*** ========================================================================== ***
'*** String-Bufferから "SECTION" と "ENTRY"が示すパラメータの値を検索して返す。 ***
'*** ========================================================================== ***
Public Function strGetIniFileString(ByVal P_strSection As String, _
                                    ByVal P_strEntry As String, _
                                    ByRef P_strBuff() As String) As String
    Dim intFlag         As Integer
    Dim I1              As Integer
    Dim I2              As Integer
    Dim intLp1          As Integer
    Dim intLpMax        As Integer
    Dim strResult       As String
    Dim str1            As String
    Dim str2            As String
    Dim str3            As String
    '
    strResult$ = ""
    intFlag% = 0
    '
    intLpMax% = UBound(P_strBuff$)
    For intLp1% = 1 To intLpMax%
        str1$ = Trim$(P_strBuff$(intLp1%))
        '
        I1% = InStr(str1$, ";")
        If I1% = 1 Then
            str1$ = ""
        ElseIf I1% > 1 Then
            str1$ = Trim$(Mid$(str1$, 1, I1% - 1))
        End If
        If Len(str1$) > 0 Then
            If Mid$(str1$, 1, 1) = "[" Then
                '*** ####### ***
                '*** SECTION ***
                '*** ####### ***
                If str1$ = P_strSection$ Then
                    intFlag% = 1
                Else
                    intFlag% = 0
                End If
            ElseIf intFlag% = 1 Then
                '*** ##### ***
                '*** ENTRY ***
                '*** ##### ***
                I2% = InStr(str1$, "=")
                If I2% > 0 Then
                    str2$ = Trim$(Mid$(str1$, 1, (I2% - 1)))
                    str3$ = Trim$(Mid$(str1$, I2% + 1, Len(str1$)))
                    If str2$ = P_strEntry$ Then
                        strResult$ = str3$
                        Exit For
                    End If
                End If
            End If
        End If
    Next intLp1%
    '
    strGetIniFileString$ = strResult$
    '
End Function

'
'*** ========================================================================== ***
'*** String-Bufferから "SECTION" と "ENTRY"が示すパラメータの値を検索して返す。 ***
'*** ========================================================================== ***
Public Function blnAppli_ShutDownRequest() As Boolean
    Dim blnResult       As Boolean
    Dim intLp1          As Integer
    Dim hWnd            As Long
    Dim lngResult       As Long
    '
    blnResult = False
    With typUPSPara
        For intLp1% = 1 To SYS_UPS_SETTING_MAX%
            If Len(.strFindTaskName(intLp1%)) > 0 Then
                ' ウィンドウ名でウィンドウハンドルを取得
                hWnd = FindWindow(vbNullString, .strFindTaskName(intLp1%))
                If hWnd <> 0& Then
                    '*** ################################## ***
                    '*** ウィンドウハンドルが取得できた場合 ***
                    '*** ################################## ***
                    lngResult = SendMessage(hWnd, WM_CLOSE, 0, 0)
                    '
                    blnResult = True
                End If
            End If
        Next intLp1%
    End With
    '
    blnAppli_ShutDownRequest = blnResult
    '
End Function

