VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TcpIpCommClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'================================================================
'
'           TCP/IP通信管理 クラス
'
'                           First Revision  2000/04/27
'                                  Code-By  K.Hirose
'
'================================================================
Option Explicit

'----------------------------------------------------------------
' コマンド フォーマット
'
' @0000########**--------*CR
' ^   ^       ^          ^ ^
' |   |       |          | |__ 1. デミリタ 1byte (&H0D)
' |   |       |          |____ 2. データ   ?byte
' |   |       |_______________ 3. コマンド 8byte
' |   |_______________________ 4. @ ～ CR までのバイト数 6byte
' |___________________________ 5. 開始コード 1byte
'
' ※ ２項のデータ内容は自由に決めてください。
' ※ ３項のコマンドは，TcpIpCommand.Bas を参照して下さい。
' ※ ４項のバイト数は"@"と"CR"は含みません。
' ※ 送信データは３，４項の項目のみの文字列を本クラスに渡して下さい。
' ※ 受信データは３，４項の項目のみの文字列を返します。
'
'----------------------------------------------------------------

'----------------------------------------------------------------

'================================================================
'       定数宣言
'================================================================

Private Const DEF_BUFFER_SIZE   As Integer = 256        ' コマンドバッファサイズ
Private Const DEF_ERROR_LOG     As String = "TCPIPLG"   ' エラーログファイル

Private Const DEF_HEADER_LEN    As Integer = 8
Private Const DEF_LENGTH_LEN    As Integer = 6

Private Const DEF_STX_CODE      As Long = &H2
Private Const DEF_ETX_CODE      As Long = &HD

' 通信エラーステータス
Private Const DEF_ERR_SEND      As Integer = -1         ' 送信エラー
Private Const DEF_ERR_LENGTH    As Integer = -2         ' 受信文字数異常
Private Const DEF_ERR_SEQUENCE  As Integer = -100       ' シーケンス異常

' 通信状況
Private Const DEF_CONNECTTED    As Integer = 1          ' 相手とConnect完了
Private Const DEF_DISCONNECT    As Integer = 0          ' 相手とConnect未完
Private Const DEF_CONNECT_WAIT  As Integer = 50         ' Connectタイムアウト待ち時間

' === TimeOut時の対策 ===
Private Const DEF_RESPONSE_MANAGEMENT_TIMEOUT _
                                As Integer = 110        ' 再接続待ちタイマ(*.* sec)
' === TimeOut時の対策 ===

'================================================================
'       構造体宣言
'================================================================
Private Type TcpIpConnectInfoType
    strClassName                As String               ' クラス識別名
    intHostFlag                 As Integer              ' Host/Client
    strAddress                  As String               ' IPアドレス
    lngPortNo                   As Long                 ' ポート番号
    strErrorLog                 As String               ' エラー履歴ファイル名

    strCommLog                  As String               ' 通信ログ記録Dir名
    fUseLogging                 As Boolean              ' 通信ログ記録の有無
    blnNormalIP                 As Boolean              ' (True)通常Socket通信
End Type

'================================================================
'       変数宣言
'================================================================
Private m_typConnect            As TcpIpConnectInfoType ' 接続情報

Private mintSockNo              As Integer              ' ソケット番号
Private mintConnect             As Integer              ' 1 : 相手先とConnect

Private mstrBeforeFile          As String               ' 前回保存したエラーログ名

' コマンド制御
Private mintPushCount           As Integer              ' 受信バッファ書込みカウンター
Private mintPullCount           As Integer              ' 受信バッファ読込みカウンター
Private mstrRecvBuff(1 To DEF_BUFFER_SIZE%) _
                                As String               ' 受信データ格納

Private mintStartTime           As Long                 ' タイマー用ワーク
Private mstrRecv                As String               ' 受信中ワーク

' === TimeOut時の対策 ===
Private m_blnPortEnable         As Boolean              ' True:Port使用可能
Private m_blnBeforeOpen         As Boolean              ' 前Scan Open
' === TimeOut時の対策 ===
'----------------------------------------------------------------

' 受信データのリフレッシュ
Public Sub TcpIpRefresh()

    Call m_CheckConnectStatus       ' 接続確認
    If m_typConnect.blnNormalIP Then
        ' Free Formatで受信

        Call m_DataRecivie_Free     ' 受信データ処理(Free Format)
    Else
        ' 固定 Formatで受信

        Call m_DataRecivie          ' 受信データ処理(固定Format)
    End If

End Sub
'----------------------------------------------------------------

' 接続確認 処理
Private Sub m_CheckConnectStatus()

    Dim blnOpen     As Boolean
    Dim intLp1      As Integer
    Dim intResult   As Integer
    Dim lngStatus   As Long

    ' === TimeOut時の対策 ===
    blnOpen = False
    ' === TimeOut時の対策 ===
    lngStatus& = TciGetConnectStatus&(mintSockNo%)

    If lngStatus& = sckClosed& Then
        ' 接続開始

        ' === TimeOut時の対策 ===
        If m_blnPortEnable Then

            If CheckWaitTimer%(mintStartTime&, DEF_RESPONSE_MANAGEMENT_TIMEOUT%) <> 0 Then
        ' === TimeOut時の対策 ===
                mintConnect% = DEF_DISCONNECT%
                intResult% = OpenTcpIp()
                mintStartTime& = GetNowTimer&()
        ' === TimeOut時の対策 ===
            End If
        End If
        ' === TimeOut時の対策 ===
    ElseIf lngStatus& = sckClosing& Then
        ' 相手が閉じようとしたときに こちらも閉じて 開く
        mintConnect% = DEF_DISCONNECT%
        intResult% = CloseTcpIp%()

    ElseIf lngStatus& = sckError& Then
        ' Error時 こちらを閉じて 開く
        mintConnect% = DEF_DISCONNECT%
        intResult% = CloseTcpIp%()

    ElseIf lngStatus& = sckConnecting& Then
        ' 接続要求待ち タイムアウト判定
        mintConnect% = DEF_DISCONNECT%
        If m_typConnect.intHostFlag% Then
            ' Client接続
            If CheckWaitTimer(mintStartTime&, DEF_CONNECT_WAIT%) Then
                intResult% = CloseTcpIp%()
            End If
        End If

    ElseIf lngStatus& = sckConnected& Then
        ' 接続中
        ' === TimeOut時の対策 ===
        If m_blnBeforeOpen Then
            mintConnect% = DEF_CONNECTTED%
        Else
            If TciRecivieLength&(mintSockNo%) > 0& Then
                ' 受信データClear
                mstrRecv$ = TciDataRecivie$(mintSockNo%)
                mstrRecv$ = ""
            End If
            For intLp1% = 1 To DEF_BUFFER_SIZE%
                mstrRecvBuff$(intLp1%) = ""
            Next intLp1%
            mintConnect% = DEF_DISCONNECT%
        End If
        blnOpen = True
        ' === TimeOut時の対策 ===

    ElseIf lngStatus& = sckListening& Then
        ' 接続待ち
        mintConnect% = DEF_DISCONNECT%

    End If

    ' === TimeOut時の対策 ===
    m_blnBeforeOpen = blnOpen
    ' === TimeOut時の対策 ===

End Sub
'----------------------------------------------------------------

' 受信データ処理(Free Format)
Private Sub m_DataRecivie_Free()

    If mintConnect% = DEF_DISCONNECT% Then Exit Sub

    If TciRecivieLength&(mintSockNo%) > 0& Then
        ' 受信データ有り

        mstrRecv$ = mstrRecv$ & TciDataRecivie$(mintSockNo%)
    End If

End Sub
'----------------------------------------------------------------

' 受信データ処理(固定 Format)
Private Sub m_DataRecivie()

    Dim lngSt   As Long
    Dim lngEd   As Long
    Dim lngLen  As Long
    Dim str1    As String
    Dim strRecv As String

    If mintConnect% = DEF_DISCONNECT% Then Exit Sub

    If TciRecivieLength&(mintSockNo%) > 0& Or LenB(mstrRecv$) <> 0 Then
        ' 受信データ有り
        mstrRecv$ = mstrRecv$ & TciDataRecivie$(mintSockNo%)
        GoSub Lm_DataRecivie_Check
    End If

    Exit Sub

' 受信データ解析
Lm_DataRecivie_Check:
    Do
        lngSt& = InStr(mstrRecv$, Chr$(DEF_STX_CODE))
        lngEd& = InStr(mstrRecv$, Chr$(DEF_ETX_CODE))
        If lngSt& > 0& And lngEd& > 0& Then
            If lngSt& < lngEd& Then
                str1$ = Mid$(mstrRecv$, lngSt& + 1&, (lngEd& - lngSt&) - 1&)
                If Len(str1$) >= (DEF_HEADER_LEN% + DEF_LENGTH_LEN%) Then
                    lngLen& = CLng("0" & Mid$(str1$, 1, DEF_LENGTH_LEN%))
                    If lngLen& = Len(str1$) Then
                        strRecv$ = Right$(str1$, lngLen& - DEF_LENGTH_LEN%)
                        mstrRecvBuff$(mintPushCount%) = strRecv$
                        mintPushCount% = IncCounter%(mintPushCount%)
                    Else
                        ' 受信バイト異常

                        Call SaveErrorLog("Receive NG (1) : " & mstrRecv$)
                    End If
                Else
                    ' 受信バイト数が少ない

                    Call SaveErrorLog("Receive NG (2) : " & mstrRecv$)
                End If
                mstrRecv$ = Right$(mstrRecv$, Len(mstrRecv$) - lngEd&)
            Else
                ' 受信バイト数が少ない

                Call SaveErrorLog("Receive NG (3) : " & mstrRecv$)
                mstrRecv$ = Mid$(mstrRecv$, lngSt&)
            End If
        Else

            Exit Do
        End If

        ' 終了確認
        If Len(mstrRecv$) = 0 Then Exit Do

        ' 残りデータ異常確認
        If InStr(mstrRecv$, Chr$(DEF_STX_CODE)) = 0 Then
            mstrRecv$ = ""
            Exit Do
        End If
    Loop
Return

End Sub
'----------------------------------------------------------------

' TCP/IP通信モジュール初期化
Public Function InitTcpIp( _
    ByVal strName As String, ByVal intFlag As Integer, _
    ByVal strAddress As String, ByVal lngPortNo As Long, _
    ByVal strLogDir As String, _
    Optional ByVal strCommDir As String = "", _
    Optional ByVal fUseLogging As Boolean = False, _
    Optional ByVal blnNormalIP As Boolean = False) As Integer

    Dim intResult   As Integer

    With m_typConnect

        ' エラーログファイル名生成
        .strErrorLog$ = strLogDir$
        If .strErrorLog$ <> "" Then
            If Right$(.strErrorLog$, 1) <> "\" Then _
                .strErrorLog$ = strLogDir$ & "\"
        End If

        ' 通信ログファイル名生成
        .strCommLog$ = strCommDir$
        If .strCommLog$ <> "" Then
            If Right$(.strCommLog$, 1) <> "\" Then _
                .strCommLog$ = strCommDir$ & "\"
        End If

        ' 通信ログ記録有無の設定
        .fUseLogging = fUseLogging

        ' 変数の初期化
        .strClassName$ = strName$
        .intHostFlag% = intFlag%
        .strAddress$ = strAddress$
        .lngPortNo& = lngPortNo&

        .blnNormalIP = blnNormalIP

        mintPushCount% = 1
        mintPullCount% = 1
        mstrBeforeFile$ = ""
        mintConnect% = DEF_DISCONNECT%
        mstrRecv$ = ""

        ' 使用するソケット番号の取得
        mintSockNo% = TciCleateWinsock%()

        ' TCP/IP通信開始
        intResult% = OpenTcpIp%()
        If intResult% = 0 Then
            ' 初期化完了

            Call subSetTciSocket(Me)
        End If
        ' === TimeOut時の対策 ===
        m_blnPortEnable = True
        ' === TimeOut時の対策 ===
    End With

    ' === TimeOut時の対策 ===
    Call SaveErrorLog(("TCP/IP Port Init   : " & Format$(intResult%)))
    ' === TimeOut時の対策 ===

    InitTcpIp% = intResult%

End Function
'----------------------------------------------------------------

' TCP/IP通信モジュール開始
Public Function OpenTcpIp() As Integer

    Dim intResult   As Integer

    With m_typConnect

        mintPushCount% = 1
        mintPullCount% = 1
        mstrRecv$ = ""

        ' Connect実行
        intResult% _
            = TciAccessON%( _
            mintSockNo%, .intHostFlag%, _
            .strAddress$, .lngPortNo&)
    End With

    ' === TimeOut時の対策 ===
    Call SaveErrorLog(("TCP/IP Port Open   : " & Format$(intResult%)))
    ' === TimeOut時の対策 ===

    OpenTcpIp% = intResult%

End Function
'----------------------------------------------------------------

' TCP/IP通信モジュール終了
Public Function CloseTcpIp() As Integer

    Dim intResult   As Integer

    ' 受信中クリア
    mstrRecv$ = ""
    LibTciRecvDataClear() = mintSockNo%

    ' ソケット Disconnect
    intResult% = TciAccessOFF%(mintSockNo%)

    ' === TimeOut時の対策 ===
    ' 最終送信時刻を保存
    mintStartTime& = GetNowTimer&()
    mintConnect% = DEF_DISCONNECT%

    Call SaveErrorLog(("TCP/IP Port Close  : " & Format$(intResult%)))
    ' === TimeOut時の対策 ===

    CloseTcpIp% = intResult%

End Function
'----------------------------------------------------------------

' === TimeOut時の対策 ===
Public Property Let ptySetPortEnable(ByVal blnEnable As Boolean)

    m_blnPortEnable = blnEnable

    Call SaveErrorLog(("TCP/IP Port Enable : " & CStr(blnEnable)))

End Property
'----------------------------------------------------------------
' === TimeOut時の対策 ===

' データ送信
'  ※ 送信失敗時は "0" 以外を返します。
Public Function TcpIpSend_Free(ByVal strData As String) As Integer

    Dim intResult   As Integer
    Dim strSend     As String

    If mintConnect% = DEF_CONNECTTED% And Len(strData$) > 0 Then
        strSend$ = strData$
        intResult% = TciDataSend%(mintSockNo%, strSend$)
        If intResult% Then
            ' 送信失敗

            ' 再接続
            mintConnect% = DEF_DISCONNECT%

            ' 強制的に一旦Closeする。
            intResult% = CloseTcpIp%()

            Call SaveErrorLog(("Send Error : " & strSend$))
        Else
            ' 送信成功

            ' === TimeOut時の対策 ===
            ' 最終送信時刻を保存
            mintStartTime& = GetNowTimer&()
            ' === TimeOut時の対策 ===

            With m_typConnect
                If .fUseLogging And .intHostFlag = 0 Then
                    ' Host & Log許可時

                    Call WriteTcpIpLog( _
                        TCPIP_LOG_SEND%, .strCommLog$, .strClassName$, strData$)
                End If
            End With
            DoEvents
        End If
    Else

        intResult% = 9999
    End If

    TcpIpSend_Free% = intResult%

End Function
'----------------------------------------------------------------

' データ送信
'  ※ 送信失敗時は "0" 以外を返します。
Public Function TcpIpSend(ByVal strData As String) As Integer

    Dim intResult   As Integer
    Dim lngLen      As Long
    Dim strSend     As String

    intResult% = 0

    If mintConnect% = DEF_CONNECTTED% And Len(strData$) > 0 Then
        lngLen& = Len(strData$)
        strSend$ _
            = Chr$(DEF_STX_CODE&) _
            & Right$(String$(DEF_LENGTH_LEN%, "0") _
            & Trim$(Str$(lngLen& + CLng(DEF_LENGTH_LEN%))), DEF_LENGTH_LEN%) _
            & strData$ & Chr$(DEF_ETX_CODE&)
        intResult% = TciDataSend%(mintSockNo%, strSend$)
        If intResult% Then
            ' 送信失敗

            ' 再接続
            mintConnect% = DEF_DISCONNECT%

            ' 強制的に一旦Closeする。
            intResult% = CloseTcpIp%()

            Call SaveErrorLog(("Send Error : " & strSend$))
        Else
            ' === TimeOut時の対策 ===
            ' 送信成功
            ' 最終送信時刻を保存
            mintStartTime& = GetNowTimer&()
            ' === TimeOut時の対策 ===
            With m_typConnect
                If .fUseLogging And .intHostFlag = 0 Then
                    ' Host & Log許可時

                    Call WriteTcpIpLog( _
                        TCPIP_LOG_SEND%, .strCommLog, .strClassName$, strData$)
                End If
            End With
            DoEvents
        End If
    Else

        intResult% = 9999
    End If

    TcpIpSend% = intResult%

End Function
'----------------------------------------------------------------

' データRollBack
'   ※ 本関数を実行すると受信Dataが更新される為
'      同じDataを２度読み出す事は出来ません。
Public Sub RollBack_TcpIpRead_Free(strData As String)

    If TciRecivieLength&(mintSockNo%) > 0& Then
        ' 受信データ有り

        mstrRecv$ = strData & mstrRecv$
    End If

End Sub
'----------------------------------------------------------------

' データ受信
'   ※ 本関数を実行すると受信Dataが更新される為
'      同じDataを２度読み出す事は出来ません。
Public Function TcpIpRead_Free() As String

    Dim strData     As String

    strData$ = mstrRecv$
    mstrRecv$ = ""
    With m_typConnect
        If .fUseLogging And .intHostFlag = 0 Then
            ' Host & Log許可時

            Call WriteTcpIpLog( _
                TCPIP_LOG_RECV%, .strCommLog$, .strClassName$, strData$)
        End If
    End With

    TcpIpRead_Free$ = strData$

End Function
'----------------------------------------------------------------

' データ受信
'   ※ 本関数を実行すると受信カウンターが更新される為，同じ
'      データを２度読み出す事は出来ません。
Public Function TcpIpRead() As String

    Dim strData     As String

    strData$ = ""
    If mintPushCount% <> mintPullCount% Then
        ' 受信データあり
        strData$ = mstrRecvBuff$(mintPullCount%)
        mintPullCount% = IncCounter%(mintPullCount%)

        With m_typConnect
            If .fUseLogging And .intHostFlag = 0 Then
                ' Host & Log許可時

                Call WriteTcpIpLog( _
                    TCPIP_LOG_RECV%, .strCommLog$, .strClassName$, strData$)
            End If
        End With

    End If

    TcpIpRead$ = strData$

End Function
'----------------------------------------------------------------

' 受信ステータスの読出し
Public Property Get RecvCount() As Integer

    RecvCount% = Abs(mintPushCount% - mintPullCount%)

End Property
'----------------------------------------------------------------

' 現在のソケットの状態を返します
Public Property Get StatusEx() As Long

    StatusEx& = TciGetConnectStatus&(mintSockNo%)

End Property
'----------------------------------------------------------------

' 現在も接続状態を返します
Public Property Get Status() As Integer

    Status% = mintConnect%

End Property
'----------------------------------------------------------------

' === TimeOut時の対策 ===
Public Property Get SocketConnected() As Boolean

    Dim blnRet  As Boolean

    blnRet = False
    If (mintConnect% = DEF_CONNECTTED%) And _
       (StatusEx() = sckConnected) Then
        blnRet = True
    End If

    SocketConnected = blnRet

End Property
'----------------------------------------------------------------
' === TimeOut時の対策 ===

' カウンター更新
Private Function IncCounter(ByRef intCount As Integer) As Integer

    Dim intResult   As Integer

    intResult% = intCount% + 1
    If intResult% > DEF_BUFFER_SIZE% Then
        intResult% = 1
    End If

    IncCounter% = intResult%

End Function
'----------------------------------------------------------------

' エラーログ書込み
Private Sub SaveErrorLog(ByVal strMsg As String)

    Dim intNum      As Integer
    Dim lngLp1      As Long
    Dim strSave     As String
    Dim strFile     As String
    Dim strDate     As String
    Dim strTime     As String
    Dim str1        As String

    Err.Clear: On Local Error GoTo LErr

    If m_typConnect.strErrorLog$ = "" Then Exit Sub

    intNum% = 0

    strDate$ = Format$(Date$, "yyyy-mm-dd")
    strTime$ = Format$(Time$, "hh:nn:ss")

    ' 保存ファイル名の生成
    ' === TimeOut時の対策 ===
    'strFile$ _
    '    = m_typConnect.strErrorLog$ & DEF_ERROR_LOG$ _
    '    & Format$(mintSockNo%, "000") & "-" & Right$(strDate$, 1) & ".TXT"
    strFile$ = m_typConnect.strErrorLog$ & _
               DEF_ERROR_LOG$ & _
               Format$(mintSockNo%, "000") & _
               "-" & _
               Right$(strDate$, 1) & _
               ".LOG"
    ' === TimeOut時の対策 ===

    ' 保存ファイルをチェックし，日付が変わっていれば過去の同一ファイルを
    ' 消去する。
    If Len(mstrBeforeFile$) > 0 And mstrBeforeFile$ <> strFile$ Then
        If Len(Dir$(strFile$, vbNormal)) Then
            Kill (strFile$)
        End If
    End If

    If LenB(mstrBeforeFile$) = 0 Then
        'str1$ = DEF_ERROR_LOG$ & Right$(strDate$, 1) & ".TXT"
        str1$ = DEF_ERROR_LOG$ & Right$(strDate$, 1) & ".LOG"
        If Dir$(strFile$, vbNormal) = str1$ Then
            Kill (strFile$)
        End If
    End If

    ' 制御コードを文字に変換
    str1$ = ""
    For lngLp1& = 1 To Len(strMsg$)
        Select Case Asc(Mid$(strMsg$, lngLp1&, 1))
            Case DEF_STX_CODE:
                str1$ = str1$ & "<STX>"
            Case DEF_ETX_CODE:
                str1$ = str1$ & "<ETX>"
            Case Else
                str1$ = str1$ & Mid$(strMsg$, lngLp1&, 1)
        End Select
    Next lngLp1&

    ' 保存メッセージの作成
    strSave$ = "[" & m_typConnect.strClassName$ & "] "
    strSave$ = strSave$ & strDate$ & "_" & strTime$
    strSave$ = strSave$ & "[" & str1$ & "]"

    ' 保存実行
    intNum% = FreeFile
    Open strFile$ For Append As #intNum%
        Print #intNum%, strSave$
    Close #intNum%

    ' 今回のファイル名を保存
    mstrBeforeFile$ = strFile$

Exit Sub

LErr2:
    If intNum% Then Close #intNum%

Exit Sub

' エラー処理
LErr:
    On Error Resume Next
    Resume LErr2

End Sub
'----------------------------------------------------------------

' ステータス対するメッセージを返します
Public Function GetStatusMessage(ByVal lngStatus As Long, _
                                 ByVal intBilingal As Integer) As String

    Dim strMsg  As String

    Select Case lngStatus&

        Case sckClosed
            strMsg$ = "Closed"

        Case sckOpen
            strMsg$ = "Opening"

        Case sckListening
            strMsg$ = "Wait Connect Request"

        Case sckConnectionPending
            strMsg$ = "Now Connect Pending"

        Case sckResolvingHost
            strMsg$ = "HOST Solution Executing"

        Case sckHostResolved
            strMsg$ = "HOST Solution Complete"

        Case sckConnecting
            strMsg$ = "Connectting"

        Case sckConnected
            strMsg$ = "Connect Complete"

        Case sckClosing
            strMsg$ = "The Other Party Tries to Close"

        Case sckError
            strMsg$ = "Error!!"

        Case Else
            strMsg$ = "ERROR:" & Str$(lngStatus&)
    End Select

    GetStatusMessage$ = strMsg$

End Function
'----------------------------------------------------------------
