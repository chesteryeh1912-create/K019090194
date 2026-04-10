Attribute VB_Name = "WindowCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           WindowCommonModule    WindowCommon.bas
'
'           Window操作に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                               6th   Revision  Hideharu Tozawa  2002/04/16
'
' =============================================================================
Option Explicit

' SCREEN(画面)情報を保存する
Public Type typScreen
    sngTwipsPerPixelX       As Single
    sngTwipsPerPixelY       As Single
    sngWidth                As Single
    sngHeight               As Single
End Type
Public m_Screen                     As typScreen
' -----------------------------------------------------------------------------

Public Sub ScreenTypeInit()

    ' 画面情報は初期化時に保存する
    With m_Screen
        .sngHeight = Screen.Height
        .sngWidth = Screen.Width
        .sngTwipsPerPixelX = Screen.TwipsPerPixelX
        .sngTwipsPerPixelY = Screen.TwipsPerPixelY
    End With

End Sub
' -----------------------------------------------------------------------------

Public Sub TopSetWindow(You As Form, Optional ByVal lngNo As Long = HWND_TOPMOST&)
    '
    ' ﾌｫｰﾑを最前列に表示する.
    '
    Dim hWnd As Long
    Dim Xleft As Long
    Dim YTop As Long
    Dim XWidth As Long
    Dim YHeight As Long
    '
    hWnd& = You.hWnd
    '
    Xleft& = You.Left \ m_Screen.sngTwipsPerPixelX
    YTop& = You.Top \ m_Screen.sngTwipsPerPixelY
    XWidth& = You.Width \ m_Screen.sngTwipsPerPixelX
    YHeight& = You.Height \ m_Screen.sngTwipsPerPixelY
    '
    Select Case lngNo&
        Case HWND_NOTOPMOST&
            Call SetWindowPos(hWnd&, HWND_NOTOPMOST&, Xleft&, YTop&, XWidth&, YHeight&, SWP_SHOWWINDOW&)
        Case HWND_TOPMOST&
            Call SetWindowPos(hWnd&, HWND_TOPMOST&, Xleft&, YTop&, XWidth&, YHeight&, SWP_SHOWWINDOW&)
        Case HWND_BOTTOM&
            Call SetWindowPos(hWnd&, HWND_BOTTOM&, Xleft&, YTop&, XWidth&, YHeight&, SWP_SHOWWINDOW&)
        Case HWND_TOP&
            Call SetWindowPos(hWnd&, HWND_TOP&, Xleft&, YTop&, XWidth&, YHeight&, SWP_SHOWWINDOW&)
        Case Else
            Call SetWindowPos(hWnd&, HWND_NOTOPMOST&, Xleft&, YTop&, XWidth&, YHeight&, SWP_SHOWWINDOW&)
    End Select
    
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CenterMovetoForm
' 機能：   指定された、ﾌｫｰﾑをｽｸﾘｰﾝの中央へ移動する
' 説明：
'  [引数]
'        frmThis : Formそのもの
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub CenterMovetoForm(frmThis As Form)
    '
    Dim lngCenterHeight As Long
    Dim lngCenterWidth  As Long
    Dim lngFormHeight   As Long
    Dim lngFormWidth    As Long
    '
    ' <<<<< Point of screen center >>>>>
    
    lngCenterHeight& = m_Screen.sngHeight \ 2
    lngCenterWidth& = m_Screen.sngWidth \ 2
    '
    ' <<<<< Form hlfe size >>>>>
    lngFormHeight& = frmThis.Height \ 2
    lngFormWidth& = frmThis.Width \ 2
    '
    ' <<<<< Form point set >>>>>
    frmThis.Top = lngCenterHeight& - lngFormHeight&
    frmThis.Left = lngCenterWidth& - lngFormWidth&
    '
End Sub
    
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetWindowMaximize
' 機能：   ｳｲﾝﾄﾞｳを最大化して表示する
' 説明：
'  [引数]
'    hWnd: 制御するｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetWindowMaximize(hWnd As Long)
    If hWnd& <> 0& Then
        Call ShowWindow(hWnd&, SW_MAXIMIZE)
    End If
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetWindowMinimize
' 機能：   ｳｲﾝﾄﾞｳを最小化して表示する
' 説明：
'  [引数]
'    hWnd: 制御するｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetWindowMinimize(hWnd As Long)
    If hWnd& <> 0& Then
        Call ShowWindow(hWnd&, SW_MINIMIZE)
    End If
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetWindowRestore
' 機能：   ｳｲﾝﾄﾞｳを元に戻すで表示する
' 説明：
'  [引数]
'    hWnd: 制御するｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetWindowRestore(hWnd As Long)
    If hWnd& <> 0& Then
        Call ShowWindow(hWnd&, SW_RESTORE)
    End If
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： RunTextEditor
' 機能：   アプリケーションウインドウを制御する関数
' 説明：
'  [引数]
'       strPath     : 起動するプログラムのフルパス
'       strFileName : 実行するExe名
'       eflg        : ｳｲﾝﾄﾞｳのﾀｲﾌﾟ
'          0      ノーマル表示にてアプリケーションをアクティブにします
'          1      最大化表示にてアプリケーションをアクティブにします
'          2      アプリケーションウインドウをアイコン化します
'          3      アプリケーションのＺオーダーを最下位にします
'          4      アプリケーションウインドウをＳＨＯＷします
'          5      アプリケーションウインドウを非表示にします
'          6      アプリケーションウインドウを終了します
'  [戻値]
'       起動したﾌﾟﾛｸﾞﾗﾑのｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'       hWnd
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RunTextEditor(strPath As String, strFileName As String, Optional eflg As eAppCtrl = AppCtrlNormalActive) As Long
    
    Dim hWnd As Long
    Dim strString As String
    '
    hWnd& = 0&
    If Len(Trim$(strPath$)) > 0 Then hWnd& = RunProgramWindowCom(strPath$ & " " & strFileName$)
    If hWnd& = 0& Then
        hWnd& = RunProgramWindowCom(DEFAULT_TEXT_EDIT & " " & strFileName$)
        If hWnd& = 0& Then
            RunTextEditor& = hWnd&
            Exit Function
        End If
    End If
    strString$ = strFileName$
    Do
        If InStr(strString$, "\") > 0 Then
            strString$ = Right$(strString$, Len(strString$) - InStr(strString$, "\"))
        Else
            Exit Do
        End If
    Loop
    Call SetAppNameActivate(strString$, eflg)
    
    RunTextEditor& = hWnd&

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetAppNameActivate
' 機能：   ｳｲﾝﾄﾞｳﾀｲﾄﾙを元にアプリケーションウインドウを制御する関数
' 説明：
'  [引数]
'    strTitle :   制御するｳｲﾝﾄﾞｳのﾀｲﾄﾙ
'    eflg: 0      ノーマル表示にてアプリケーションをアクティブにします
'          1      最大化表示にてアプリケーションをアクティブにします
'          2      アプリケーションウインドウをアイコン化します
'          3      アプリケーションのＺオーダーを最下位にします
'          4      アプリケーションウインドウをＳＨＯＷします
'          5      アプリケーションウインドウを非表示にします
'          6      アプリケーションウインドウを終了します
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetAppNameActivate(strTitle As String, Optional eflg As eAppCtrl = AppCtrlNormalActive, Optional blnResult As Boolean)
    
    Dim intStrLen       As Integer
    Dim hWnd            As Long
    Dim strString       As String
    '
    If Len(Trim$(strTitle$)) = 0 Then Exit Sub
    hWnd& = GetDesktopWindow()
    hWnd& = GetWindow(hWnd&, GW_CHILD)
    Do
        hWnd& = GetWindow(hWnd&, GW_HWNDNEXT)
        If hWnd& = 0& Then
            blnResult = False
            Exit Do
        End If
        strString$ = Space$(255)
        intStrLen% = GetWindowText(hWnd&, strString$, 64)
        strString$ = Left$(strString$, intStrLen%)
        If InStr(strString$, Trim$(strTitle$)) > 0 Then
            Call AppControlProc(hWnd&, eflg)
            blnResult = True
            Exit Do
        End If
    Loop

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetAppActivate
' 機能：   hWnd を元にアプリケーションウインドウを制御する関数
' 説明：
'  [引数]
'    hWnd: 制御するｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'    eflg: 0      ノーマル表示にてアプリケーションをアクティブにします
'          1      最大化表示にてアプリケーションをアクティブにします
'          2      アプリケーションウインドウをアイコン化します
'          3      アプリケーションのＺオーダーを最下位にします
'          4      アプリケーションウインドウをＳＨＯＷします
'          5      アプリケーションウインドウを非表示にします
'          6      アプリケーションウインドウを終了します
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetAppActivate(hWnd As Long, Optional eflg As eAppCtrl = AppCtrlNormalActive)
    
    Dim lngResult       As Long
    '
    lngResult& = ShowWindow(hWnd&, SW_SHOW)
    Call AppControlProc(hWnd&, eflg)

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： AppControlProc
' 機能：   hWnd を元にアプリケーションウインドウを制御する関数
' 説明：
'  [引数]
'    hWnd: 制御するｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'    eflg: 0      ノーマル表示にてアプリケーションをアクティブにします
'          1      最大化表示にてアプリケーションをアクティブにします
'          2      アプリケーションウインドウをアイコン化します
'          3      アプリケーションのＺオーダーを最下位にします
'          4      アプリケーションウインドウをＳＨＯＷします
'          5      アプリケーションウインドウを非表示にします
'          6      アプリケーションウインドウを終了します
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub AppControlProc(hWnd As Long, Optional eflg As eAppCtrl = AppCtrlNormalActive)
    '
    Dim lngResult As Long
    Dim lpRect As RECT
    '
    Select Case eflg
        Case AppCtrlNormalActive  'ノーマル表示にてアプリケーションをアクティブにします
        
            If vbIsIconic(hWnd&) <> 0 Then
                lngResult& = ShowWindow(hWnd&, SW_SHOWNORMAL)
            Else
                If vbIsZoomed(hWnd&) <> 0 Then _
                    lngResult& = ShowWindow(hWnd&, SW_SHOWNORMAL)
            End If
            If GetWindowRect(hWnd&, lpRect) <> 0 Then _
                ' Zｵｰﾀﾞｰのﾄｯﾌﾟに変更
                lngResult& = SetWindowPos(hWnd&, HWND_TOP, _
                                            lpRect.Left, _
                                            lpRect.Top, _
                                            (lpRect.Right - lpRect.Left), _
                                            (lpRect.Bottom - lpRect.Top), _
                                            SWP_NOSIZE)
            End If
        Case AppCtrlMaxActive   '最大化表示にてアプリケーションをアクティブにします
            If GetWindowRect(hWnd&, lpRect) <> 0 Then
                If vbIsIconic(hWnd&) <> 0 Then
                    lngResult& = ShowWindow(hWnd&, SW_SHOWMAXIMIZED)
                Else
                    If vbIsZoomed(hWnd&) = 0 Then _
                        lngResult& = ShowWindow(hWnd&, SW_SHOWMAXIMIZED)
                    lngResult& = SetWindowPos(hWnd&, HWND_TOPMOST, _
                                                0, _
                                                0, _
                                                (lpRect.Right - lpRect.Left), _
                                                (lpRect.Bottom - lpRect.Top), _
                                                SWP_NOSIZE)
                End If
            End If
        Case AppCtrlIconic  ' アプリケーションウインドウをアイコン化します
            If vbIsIconic(hWnd&) <> 0 Then
                lngResult& = ShowWindow(hWnd&, SW_SHOWMINIMIZED)
            Else
                If vbIsZoomed(hWnd&) <> 0 Then _
                    lngResult& = ShowWindow(hWnd&, SW_SHOWNORMAL)
                lngResult& = GetWindowRect(hWnd&, lpRect)
                lngResult& = SetWindowPos(hWnd&, HWND_NOTOPMOST, _
                                                lpRect.Left, _
                                                lpRect.Top, _
                                                (lpRect.Right - lpRect.Left), _
                                                (lpRect.Bottom - lpRect.Top), _
                                                SWP_NOSIZE)
                lngResult& = ShowWindow(hWnd&, SW_SHOWMINIMIZED)
            End If
        Case AppCtrlNoTopMost  ' アプリケーションのＺオーダーを最下位にします
                lngResult& = GetWindowRect(hWnd&, lpRect)
                lngResult& = SetWindowPos(hWnd&, HWND_NOTOPMOST, _
                                                lpRect.Left, _
                                                lpRect.Top, _
                                                (lpRect.Right - lpRect.Left), _
                                                (lpRect.Bottom - lpRect.Top), _
                                                (SWP_NOSIZE Or SWP_NOACTIVATE))
        Case AppCtrlShow        ' アプリケーションウインドウをＳＨＯＷします
            lngResult& = ShowWindow(hWnd&, SW_SHOW)
        Case AppCtrlHide        ' アプリケーションウインドウを非表示にします
            lngResult& = ShowWindow(hWnd&, SW_HIDE)
        Case AppCtrlEnd         'アプリケーションウインドウを終了します
            lngResult& = SendMessage(hWnd&, WM_QUIT, 0, 0)
            lngResult& = SendMessage(hWnd&, WM_CLOSE, 0, 0)
    End Select

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetWinEnabled
' 機能：   Form(Window)の Enableを設定
' 説明：
'  [引数]
'        hWnd     : ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'        blnFlag  : True（有効）又は、False（無効）
'  [戻り値]
'        True の時 有効
'        Falseの時 無効
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetWinEnabled(ByVal hWnd As Long, blnFlag As Boolean) As Boolean

    Dim blnRet      As Boolean
    Dim lngRet      As Long
    Dim lngEnable   As Long

    blnRet = True
    If IsWindowEnabled&(hWnd&) = 0& Then
        lngEnable& = 0&
        If blnFlag Then lngEnable& = 1&

        lngRet& = EnableWindow&(hWnd&, lngEnable&)

        If lngRet& <> 0& Then blnRet = False
    End If

    SetWinEnabled = blnRet

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetWinEnabled
' 機能：   Form(Window)の Enableを取得
' 説明：
'  [引数]
'        hWnd     : ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'  [戻り値]
'        True の時 有効
'        Falseの時 無効
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetWinEnabled(ByVal hWnd As Long) As Boolean

    Dim blnRet As Boolean

    If IsWindowEnabled&(hWnd&) = 0& Then
        blnRet = False
    Else
        blnRet = True
    End If

    GetWinEnabled = blnRet

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetWindowHandle
' 機能：   ﾌﾟﾛｾｽIDからｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙを取得する
' 説明：   すべてのウインドウハンドルを再帰的に調べ、プロセスハンドル（ｈProcess)を検索する
'          呼び出し側に返す（無い場合０を返す）
'  [引数]
'    hProcess: Shell で起動したﾌﾟﾛｾｽID
' [戻り値]
'      指定された ProcessIDを元に、ﾃﾞｨｽｸﾄｯﾌﾟ内をすべて検索
'      hWnd (ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ）
'      0の場合、失敗
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetWindowHandle(hProcess As Long) As Long
    '
    ' すべてのウインドウハンドルを再帰的に調べ、プロセスハンドル（ｈProcess)を検索する
    ' 呼び出し側に返す（無い場合０を返す）
    '
    GetWindowHandle& = GetWindowHandleLow(GetDesktopWindow(), hProcess&)

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetWinClassName
' 機能：   ﾀｲﾄﾙからｳｲﾝﾄﾞｳのｸﾗｽ名を取得
' 説明：
'  [引数]
'        hWnd         : ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'        strWinTitle  : ｳｲﾝﾄﾞｳのﾀｲﾄﾙ文字列
'        blnOption    : Trueの場合、ｳｲﾝﾄﾞｳﾀｲﾄﾙ名で検索
'                       Falseの場合、hWndを使用して検索
'                      ※Trueの場合は、hWnd引数は使われませんが
'                        指定する必要があります。
'  [戻り値]
'        Window Class名
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetWinClassName(hWnd As Long, Optional strWinTitle As String = "", Optional blnOption As Boolean = False) As String
    
    Dim lngLength   As Long
    Dim strBuff     As String * 128
    
    GetWinClassName$ = vbNullString$
    If blnOption Then
        ' ウィンドウ名でウィンドウハンドルを取得
        hWnd& = FindWindow(vbNullString, strWinTitle)
    End If
    ' ウィンドウハンドルが取得できた場合は
    If hWnd& <> 0& Then
        ' ウィンドウのクラス名を取得
        lngLength& = GetClassName(hWnd&, strBuff$, Len(strBuff$))
        ' ウィンドウのクラス名を表示
        GetWinClassName$ = Left$(strBuff$, InStr(strBuff$, vbNullChar) - 1)
    End If
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetWindowHandleLow
' 機能：   子ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙを検索する。
' 説明：   Shell で起動した時の戻り値である ProcessIDにより
'          子ｳｲﾝﾄﾞｳを検索し、一致するものを戻り値として返す。
'  [引数]
'    hWndStart : 検索する最初のｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'    hProcess  : Shellで起動された時のProcessID
' [戻り値]
'          hWnd (ProcessIDが一致した子ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ）
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function GetWindowHandleLow(ByVal hWndStart As Long, hProcess As Long) As Long
    '
    Dim hWnd        As Long
    Dim hWndReturn  As Long
    Dim hProcessCur As Long
    Dim lngResult   As Long
    '
    ' 最初の子ウインドウを取得する
    hWnd& = GetWindow(hWndStart&, GW_CHILD)
    '
    ' すべての子について一巡する
    Do Until hWnd& = 0&
        '
        ' ウインドウのプロセスハンドルを取得する
        lngResult& = GetWindowThreadProcessId(hWnd&, hProcessCur&)
        '
        ' プロセスハンドルが一致したら、ウインドウのハンドルを返す
        If hProcessCur& = hProcess& Then
            GetWindowHandleLow& = hWnd&
            Exit Function
        End If
        '
        ' このウインドウの子をすべて検索する
        hWndReturn& = GetWindowHandleLow(hWnd&, hProcess&)
        '
        ' 値が０でなければ、ハンドルを呼び出し側に返す
        If hWndReturn& <> 0& Then
            GetWindowHandleLow& = hWndReturn&
            Exit Function
        End If
        '
        ' 一致するものがない。次のウインドウへ移る
        hWnd& = GetWindow(hWnd&, GW_HWNDNEXT)
    Loop
    '
    ' ウインドウハンドルが見つからなかったことを返す
    GetWindowHandleLow& = 0&

End Function

' 指定のウインドウの 表示状態が 最小化かどうか判定する
Public Function vbIsIconic(hWnd As Long) As Integer

    Dim lpWindowPlacement As WINDOWPLACEMENT
            
    If GetWindowPlacement(hWnd&, lpWindowPlacement) Then
        If lpWindowPlacement.ShowCmd = SW_SHOWMINIMIZED Then
            vbIsIconic% = -1
        Else
            vbIsIconic% = 0
        End If
    Else
        vbIsIconic% = -1
    End If
End Function

' 指定のウインドウの 表示状態が 最大化かどうか判定する
Public Function vbIsZoomed(hWnd As Long) As Integer

    Dim lpWindowPlacement As WINDOWPLACEMENT
            
    If GetWindowPlacement(hWnd&, lpWindowPlacement) Then
        If lpWindowPlacement.ShowCmd = SW_SHOWMAXIMIZED Then
            vbIsZoomed% = -1
        Else
            vbIsZoomed% = 0
        End If
    Else
        vbIsZoomed% = -1
    End If
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： FlashTitle
' 機能：   ﾀｲﾄﾙをﾌﾗｯｼｭさせる。
' 説明：
'  [引数]
'        hWnd     : ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'        blnFlag  : Trueのときこの関数を呼び出すたびにｳｲﾝﾄﾞｳがｱｸﾃｨﾌﾞと
'                   ｲﾝｱｸﾃｨﾌﾞを切替える（ﾌﾗｯｼｭする）
'                   Flaseのときｳｲﾝﾄﾞｳは最初の状態（通常に）戻る
'  [戻り値]
'        1のとき、この関数を呼び出した時にｳｲﾝﾄﾞｳがｱｸﾃｨﾌﾞである
'        0のとき、ｱｸﾃｨﾌﾞでなりとき
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FlashTitle(ByVal hWnd As Long, ByVal blnFlag As Boolean) As Long

    Dim lngEnable   As Long

    lngEnable& = 0&
    If blnFlag Then lngEnable& = 1&

    FlashTitle& = FlashWindow&(hWnd&, lngEnable&)

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetMenuHilite
' 機能：   指定したﾒﾆｭｰをﾊｲﾗｲﾄする
' 説明：
'  [引数]
'      hWnd   : ｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'      lngPos : ﾒﾆｭｰ番号 (0～?)
'
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetMenuHilite(ByVal hWnd As Long, ByVal lngPos As Long)
    
    Dim lngResult As Long
    Dim hMenu     As Long
    
    hMenu& = GetMenu(hWnd&)
    lngResult& = HiliteMenuItem(hWnd&, hMenu&, lngPos&, MF_BYPOSITION Or MF_HILITE)

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetMenuUnhilite
' 機能：   指定したﾒﾆｭｰのﾊｲﾗｲﾄ表示を停止する
' 説明：
'  [引数]
'      hWnd   : ｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'      lngPos : ﾒﾆｭｰ番号 (0～?)
'
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetMenuUnhilite(ByVal hWnd As Long, ByVal lngPos As Long)
    
    Dim lngResult As Long
    Dim hMenu  As Long
    
    hMenu& = GetMenu(hWnd&)
    lngResult& = HiliteMenuItem(hWnd&, hMenu&, lngPos&, MF_BYPOSITION Or MF_UNHILITE)

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetDefaultMenuItem
' 機能：   ﾒﾆｭｰの文字をﾎﾞｰﾙﾄﾞ（太字）で表示する
' 説明：
'  [引数]
'      hWnd   : ｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'      lngTopPos : ﾒﾆｭｰ番号 (0～?)
'      lngSubPos : ｻﾌﾞﾒﾆｭｰ番号 (0～?)
'
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetDefaultMenuItem(ByVal hWnd As Long, ByVal lngTopPos As Long, ByVal lngSubPos As Long)
    
    Dim lngResult   As Long
    Dim hSubMenu    As Long
    Dim hMenu       As Long
    
    hMenu& = GetMenu(hWnd&)
    hSubMenu& = GetSubMenu(hMenu&, lngTopPos&)
    lngResult& = SetMenuDefaultItem(hSubMenu&, lngSubPos&, MF_BYPOSITION)
    
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetListboxTabstops
' 機能：   ﾘｽﾄﾎﾞｯｸｽｺﾝﾄﾛｰﾙへ任意のTabStop位置を設定します。
' 説明：
'  [引数]
'      lst               : Listboxコントロール
'      lngTabCount       : 設定するタブ数
'      lngTabStopArray() : 設定するタブ位置を格納したLong配列
'                          (Windows Dialog単位)
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetListboxTabstops(lst As ListBox, lngTabCount As Long, lngTabStopArray() As Long) As Boolean

    Dim blnRet          As Boolean
    Dim intLBound       As Integer
    Dim lngResult       As Long

    intLBound% = LBound(lngTabStopArray&)
    lngResult& = SendMessage(lst.hWnd, LB_SETTABSTOPS, lngTabCount&, lngTabStopArray(intLBound%))
    If lngResult& = 0& Then
        blnRet = False
    Else
        blnRet = True
    End If

    SetListboxTabstops = blnRet

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： RunProgramWindowCom
' 機能：   指定されたプログラムを起動する。
' 説明：   戻り値として、ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙを返す。
'  [引数]
'    strFileName : 実行するExeﾌｧｲﾙ名（ﾌﾙﾊﾟｽ）
'    lngOption   : ウインドウ起動状態
' [戻り値]
'      実行したEXEのｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'      hWnd
' 注, SystemCommonModuleのRunProgramと同一処理の関数です。
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function RunProgramWindowCom(strFileName As String, Optional lngProcessID As Long, _
    Optional lngOption As Long = vbNormalFocus) As Long
    
    Dim hProcessProgram As Long
    Dim hWnd            As Long
    '
    RunProgramWindowCom& = 0&
    ' ｴﾗｰﾄﾗｯﾌﾟ有効
    On Local Error GoTo RunProgram_Error
    '
    If Len(strFileName$) = 0 Then
        Exit Function
    End If
    
    hProcessProgram& = Shell(strFileName$, lngOption&)
    If hProcessProgram& <> 6 Then
        '
        hWnd& = GetWindowHandle(hProcessProgram&)
        If hWnd& <> 6 Then
            RunProgramWindowCom& = hWnd&
        End If
    End If
    '
    lngProcessID& = hProcessProgram&
    '
RunProgram_Error:
End Function
