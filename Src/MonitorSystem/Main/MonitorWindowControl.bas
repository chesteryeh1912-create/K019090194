Attribute VB_Name = "MonitorWindowControlModule"
'============================================================================
'
'       Line Control Monitor
'
'           [ Monitor Window Module ]
'
'           モニタウインドウ制御 プログラム
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2001/02/08
'                                  Code-By  H.Tozawa
'
'============================================================================
Option Explicit

'============================================================================
'   定数宣言
'============================================================================
Private Const SPI_GETSCREENSAVERRUNNING = 114   'ｽｸﾘｰﾝｾｰﾊﾞが起動中かを取得する定数
Private Const WM_SYSCOMMAND = &H112             'ｼｽﾃﾑﾒﾆｭｰが操作された時、そのｳｨﾝﾄﾞｳに送られるﾒｯｾｰｼﾞ
Private Const SC_SCREENSAVE = &HF140&           'ｽｸﾘｰﾝｾｰﾊﾞを起動する　後ろに必ず&を付ける

'============================================================================
'   変数宣言
'============================================================================
Private m_lngPrevWindowProc     As Long
Private m_intWindowLockType     As Integer  '0:Normal 1:New Type
Private m_fNowLock              As Boolean  'True:Lock False:Unlock
Private lngX1                   As Long
Private lngY1                   As Long
Private m_MoP                   As POINTAPI
'----------------------------------------------------------------------------

'-----------------------------------------------------------
' WindowLock状態の取得
'戻値   True:ロック中 False:アンロック中
'-----------------------------------------------------------
Public Function GetSystemWindowLockState() As Boolean
    GetSystemWindowLockState = m_fNowLock
End Function
'----------------------------------------------------------------------------

'-----------------------------------------------------------
' WindowLockの種類の設定
'引数   intType     0:Normal 1:Hook
'-----------------------------------------------------------
Public Sub SetSystemWindowLockType(intType As Integer)
    m_intWindowLockType = intType
End Sub
'----------------------------------------------------------------------------

'-----------------------------------------------------------
' ウインドウの位置を固定します。
'引数   fSw                 True:   ウインドウの固定を設定します。
'                           False:  ウインドウの固定を解除します。
'返値   0                   成功
'       <>0                 失敗（エラーコード）
'備考
'   この関数の呼び出しはfSwがTrue/Falseが必ず対にしてください。
'   もし対で呼び出されずに対象フォームが破棄された場合Windowsの
'   動作は保証されません。
'-----------------------------------------------------------
Public Function SystemWindowLock(fSw As Boolean) As Long
    Dim lngError        As Long

    If m_fNowLock <> fSw Then
        lngError = 0&
        If m_intWindowLockType = 1 Then
            If fSw Then
                m_lngPrevWindowProc = SetWindowLong(frmMonitorMain.hWnd, _
                GWL_WNDPROC, AddressOf WindowLockProc)
            Else
                m_lngPrevWindowProc = SetWindowLong(frmMonitorMain.hWnd, _
                GWL_WNDPROC, m_lngPrevWindowProc)
            End If
            If m_lngPrevWindowProc = 0 Then
                lngError = GetLastError()
            Else
                m_fNowLock = fSw
            End If
        Else
            m_fNowLock = fSw
        End If
    Else
        lngError = -1&
    End If

    SystemWindowLock = lngError
End Function
'----------------------------------------------------------------------------

'-----------------------------------------------------------
' WindowLock用メッセージ処理プロシージャ
'引数   frm                 対象のフォーム
'       fSw                 True:   ウインドウの固定を設定します。
'                           False:  ウインドウの固定を解除します。
'       lngPrevWindowProc   直前のWindowProcのアドレス
'返値   0                   成功
'       <>0                 失敗（エラーコード）
'備考
'   この関数の呼び出しは各フォーム毎にfSwがTrue/Falseが必ず対に
'   してください。もし対で呼び出されずに対象フォームが破棄され
'   た場合Windowsの動作は保証されません。
'-----------------------------------------------------------
Public Function WindowLockProc(ByVal hw As Long, ByVal uMsg As _
Long, ByVal wParam As Long, lParam As WINDOWPOS) As _
Long

    If hw = frmMonitorMain.hWnd Then
        Select Case uMsg
        Case WM_WINDOWPOSCHANGING
            'Ｗｉｎｄｏｗの位置等の変更が来たらここで取り消す
            '無条件画面左上端にする
            lParam.X = 0&

            ' メイン画面ポジションを変更
            lParam.Y = 0&
        End Select
    End If

    'もとのWindowプロシージャを呼び出す。
    WindowLockProc = CallWindowLockProc(m_lngPrevWindowProc, hw, uMsg, wParam, lParam)
End Function
'----------------------------------------------------------------------------

'-----------------------------------------------------------
' WindowLock用(Normal)メッセージ処理プロシージャ
'-----------------------------------------------------------
Public Sub WindowLockProcNormal(Optional ByVal lngLeft As Long = 0, _
                                Optional ByVal lngTop As Long = 0)

    If m_intWindowLockType <> 1 Then
        If m_fNowLock Then
            'ロック中
            With frmMonitorMain
            If .Left <> lngLeft& Or .Top <> lngTop& Then
                '移動してたら戻す
                .Move lngLeft&, lngTop&
            End If
            End With
        End If
    End If
End Sub
'----------------------------------------------------------------------------

'-----------------------------------------------------------
' ｽｸﾘｰﾝｾｰﾊﾞを解除する
'-----------------------------------------------------------
Public Sub ScreenSaverOFF()
    Dim lngSaverOn      As Long
    Dim lngRet          As Long
    
    'ｽｸﾘｰﾝｾｰﾊﾞが起動中かを調べる
    lngRet = SystemParametersInfo(SPI_GETSCREENSAVERRUNNING, 0, lngSaverOn, 0)
    
    If lngSaverOn Then
        GetCursorPos m_MoP
            lngX1 = m_MoP.X
            lngY1 = m_MoP.Y
            m_MoP.X = 0
            m_MoP.Y = 0
        SetCursorPos m_MoP.X, m_MoP.Y     'ｶｰｿﾙを動かす
        DoEvents
            m_MoP.X = lngX1
            m_MoP.Y = lngY1
        SetCursorPos m_MoP.X, m_MoP.Y     'ｶｰｿﾙを元に戻す
        DoEvents
        
        'ｱﾗｰﾑｳｨﾝﾄﾞｳを表示する
        Load frmAlarmList
        frmAlarmList.Show , frmMonitorMain

    End If

End Sub
'----------------------------------------------------------------------------

