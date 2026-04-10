VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RFIDEthernetClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           RFIDEthernetClass   RFIDEthernet.cls
'
'           RFID Ethernet Interface Class
'
'
'                               First Revision  Hirami Yuichi 2013/01/25
'
' =============================================================================
Option Explicit

'================================================================
'   定数宣言
'================================================================
Private Const MDEF_REI_COMM_BUFFER_MAX _
                                As Integer = 255            ' Buffer Max

Private Const MDEF_REI_COMM_RECV_TIMEOUT As Integer = 80    ' 受信TimeOut(*.* sec)
'
'読み取り応答時間 = (150.5ms × (ページ数) + 6.1ms) + 40ms
'　２ページ読み込む場合は、347.1ms 程度となるようである。
'書き込み応答時間 = (468.6ms × (ページ数) + 80.3ms) + 40ms
'　1ページ書き込む場合は、588.9ms 程度となるようである。

Private Const MDEF_REI_LOG_FILE As String = "RFIDLOG"       ' 通信異常LogFile名
'
Private Const MDEF_REI_MAIN_INTERVAL _
                                As Long = 30&               ' Main Interval
'
'================================================================
'   enum宣言
'================================================================

' RFIDErrorステータス
Public Enum enumRFIDErrorStatus
    ereNoError& = 0&                                        ' Error状態
    ereRecvTimeout&                                         ' 受信 Timeout
    ereRecvDataErr&                                         ' 受信 文字Data異常
    ereRecvDataLengthErr&                                   ' 受信 文字列長異常
    ereRecvEndCodeErr&                                      ' 受信 終了Code異常
End Enum

' RFIDBufferテータス
Public Enum enumRFIDBufferStatus
    erbNoUse& = 0&                                          ' Buffer未使用
    erbSendWait&                                            ' 送信待ち
    erbRecvWait&                                            ' 受信待ち
    erbRecvComp&                                            ' 受信完了
    erbErrorCode&                                           ' Error発生中
End Enum

' RFIDコマンド
Public Enum enumRFIDCommand
    enrcRead& = &H100                                       ' リード
    enrcWrite& = &H200                                      ' ライト
    enrcSaWrite& = &H300                                    ' 同一ライト
    enrcBWrite& = &H400                                     ' バイトライト
    enrcTest& = &H10                                        ' テスト
    enrcNAK& = &H12                                         ' NAK
    enrcParaGet& = &H14                                     ' パラメータ取得
    enrcLastCmd& = &H15                                     ' 直前コマンド取得
    enrcComHis& = &H16                                      ' 更新履歴取得
    enrcComHisClr& = &H17                                   ' 更新履歴クリア
    enrcNoiseSens& = &H40                                   ' ノイズ測定
    enrcReset& = &H7F                                       ' リセット
    enrcPsssSet& = &HA2                                     ' WEBパスワード設定
    enrcNetworkSet& = &HA3                                  ' ネットワーク設定
End Enum

' RFID エラーコード
Public Enum enumRFIDEndCode
    erecOk& = &H0                                           ' 正常終了
    erecUpCommErr = &H14                                    ' フォーマットエラー
    erecCommErr1 = &H70                                     ' 更新エラー
    erecCommErr2 = &H71                                     ' ベリファイエラー
    erecCommErr3 = &H72                                     ' IDタグ不在エラー
    erecCommErr4 = &H7B                                     ' ライト領域外エラー
    erecCommErr5 = &H7E                                     ' IDシステムエラー(1)
    erecCommErr6 = &H7F                                     ' IDシステムエラー(2)
    erecCpuErr = &H9A                                       ' CPU内部のハードウェア異常
End Enum

'================================================================
'   構造体宣言
'================================================================

' 内部で使用しているPortを司る構造体
Private Type RFIDLibPortType

    lngSocketPort               As Long                     ' Port番号
    strPortName                 As String                   ' Port名
    strLogFolder                As String                   ' 異常Log保存Folder
    strIpAddress                As String                   ' IP Address
    clsTcpIpComm                As TcpIpCommClass           ' 通信Class
    intReadRetryCount           As Integer                  ' 通信再送Count（Readのみ)
End Type

' 内部で使用している通信状態Buffer構造体
Private Type RFIDLibBufferType

    eBufferStatus               As enumRFIDBufferStatus     ' 送受信状態
    eErrorStatus                As enumRFIDErrorStatus      ' Error状態
    lngRecvTimer                As Long                     ' 送信Time記憶
    lngRecvLength               As Long                     ' 受信予定文字列長
    lngSendCmdCode              As Long                     ' 送信CommandCode(種別部分)
    strSendBody                 As String                   ' 送信BodyData
    strSendCommand              As String                   ' 送信Command
    strRecvNow                  As String                   ' 受信中 Data
    strRecvComp                 As String                   ' 受信完了 Data(EndCode含まない)
    strRecvData                 As String                   ' 受信Data(EndCode含む)
    strRecvEndCode              As String                   ' 受信した終了Code
    intSendCntNow               As Integer                  ' Command再送回数現在値（Readのみ）
End Type

Private Type RFIDLibBufferPortType
    typRFIDPort()             As RFIDLibBufferType          ' Port毎のBuffer Data
End Type

Private Const TIMEOUT_MAX_COUNT     As Long = 1000          ' msec

'================================================================
'   変数宣言
'================================================================
Private m_intRFIDSendPoint      As Integer                  '
Private m_intRFIDStackPoint     As Integer                  '
Private m_typRFIDPort           As RFIDLibPortType          '
Private m_typRFIDBuffer         As RFIDLibBufferPortType    '
Private m_strLastLogFile        As String                   '

Private m_frmRFIDEthernet       As frmRFIDEthernet          ' Timerを配置している土台Form
Private WithEvents m_timRFIDTimer   As Timer                ' MainLoopをCallするTimer
Attribute m_timRFIDTimer.VB_VarHelpID = -1

' RIFD Ethernet通信 初期化
Public Function fncRFIDInitialize( _
    ByVal strPortName As String, ByVal intFlag As Integer, _
    ByVal lngSocketPort As Long, ByVal strIpAddress As String, _
    ByVal strErrorLogDir As String, _
    Optional ByVal intRetryCount As Integer = 0, _
    Optional ByVal strCommLogDir As String = "", _
    Optional ByVal fUseLogging As Boolean = False _
    ) As Boolean

    Dim blnRet      As Boolean
    Dim intLp1      As Integer
    Dim intInit     As Integer

    blnRet = False
    Set m_frmRFIDEthernet = New frmRFIDEthernet
    Set m_timRFIDTimer = m_frmRFIDEthernet.timMainTimer

    Load m_frmRFIDEthernet

    m_timRFIDTimer.Interval = MDEF_REI_MAIN_INTERVAL&
    m_timRFIDTimer.Enabled = True

    m_intRFIDSendPoint% = 1
    m_intRFIDStackPoint% = 1
    m_strLastLogFile$ = ""

    ReDim m_typRFIDBuffer _
        .typRFIDPort(1 To MDEF_REI_COMM_BUFFER_MAX%) As RFIDLibBufferType

    For intLp1% = 1 To MDEF_REI_COMM_BUFFER_MAX%
        Call subInitRFIDLibBufferType( _
            m_typRFIDBuffer.typRFIDPort(intLp1%))
    Next intLp1%

    With m_typRFIDPort
        ' Parameter設定

        .strLogFolder$ = strErrorLogDir$
        .strIpAddress$ = strIpAddress$
        .lngSocketPort& = lngSocketPort&
        .strPortName$ = strPortName$
        .intReadRetryCount% = intRetryCount%

        ' Class設定
        Set .clsTcpIpComm = New TcpIpCommClass

        intInit% _
            = .clsTcpIpComm.InitTcpIp%( _
            "PORT" & strPortName$, intFlag%, strIpAddress$, lngSocketPort&, strErrorLogDir$, _
            strCommLogDir$, fUseLogging, True)

        If intInit% = 0 Then
            ' 初期化成功
            blnRet = True
        End If
    End With

    fncRFIDInitialize = blnRet
End Function
'----------------------------------------------------------------

' RFID Ethernet通信 開放
Public Sub subRFIDTerminate()

    Dim intRet  As Integer

    ' 開放！
    With m_typRFIDPort

        If Not (.clsTcpIpComm Is Nothing) Then

            intRet% = .clsTcpIpComm.CloseTcpIp%()

            ' === TimeOut時の対策 ===
            ' Winsockを置いているフォームを閉じないと勝手に再接続してしまう
            .clsTcpIpComm.ptySetPortEnable() = False
            ' === TimeOut時の対策 ===

            Set .clsTcpIpComm = Nothing
            .lngSocketPort& = 0&
            .strIpAddress$ = ""

        End If
    End With

    If Not (m_frmRFIDEthernet Is Nothing) Then

        m_timRFIDTimer.Enabled = False
        Unload m_frmRFIDEthernet
        Set m_frmRFIDEthernet = Nothing
    End If
End Sub
'----------------------------------------------------------------

' 送信Command Set
Public Function fncRFIDCommandSet( _
    ByVal eRFIDCommand As enumRFIDCommand, _
    ByVal strBody As String, _
    ByRef intStackNo As Integer _
    ) As Boolean

    Dim blnRet          As Boolean
    Dim intPoint        As Integer
    Dim strCommandMake  As String
    Dim strErrorMes     As String
    Dim strSendLogMsg   As String
    Dim strRecvLogMsg   As String
    Dim typRFIDBuffer As RFIDLibBufferType

    ' m_intRFIDStackPoint%がm_intRFIDSendPoint%に追いつくのを防止
    If m_intRFIDSendPoint > m_intRFIDStackPoint% Then
        If (m_intRFIDSendPoint - 1) = m_intRFIDStackPoint% Then
            fncRFIDCommandSet = False
            Exit Function
        End If
    Else
        If (m_intRFIDSendPoint% <= 1) _
        And (m_intRFIDStackPoint% = MDEF_REI_COMM_BUFFER_MAX%) Then
            fncRFIDCommandSet = False
            Exit Function
        End If
    End If

    If (Not m_typRFIDPort.clsTcpIpComm.SocketConnected()) Then
        '*** Connected状態以外
        fncRFIDCommandSet = False
        Exit Function
    End If

    blnRet = False
    intPoint% = fncIncNowStackNo%(m_intRFIDStackPoint%)
    typRFIDBuffer = m_typRFIDBuffer.typRFIDPort(intPoint%)

    If typRFIDBuffer.eBufferStatus = erbRecvComp Then
        typRFIDBuffer.eBufferStatus = erbNoUse
    End If
    If typRFIDBuffer.eBufferStatus = erbNoUse Then

        blnRet _
            = fncRFIDCommandMake( _
            eRFIDCommand, strBody$, strCommandMake$)

        If blnRet Then
            ' Command生成 OK
            With typRFIDBuffer
                .eBufferStatus = erbSendWait&
                .lngSendCmdCode = eRFIDCommand
                .strSendBody = strBody$
                .strSendCommand$ = strCommandMake$
                .lngRecvLength = fncGetRecvDataLength(typRFIDBuffer.lngSendCmdCode, typRFIDBuffer.strSendBody)
            End With

            m_intRFIDStackPoint% = intPoint%
            intStackNo% = intPoint%
            m_typRFIDBuffer.typRFIDPort(intPoint%) = typRFIDBuffer
        Else
            strErrorMes$ = "Send Coammnd Error!"
            strSendLogMsg$ = "Command:" & Hex$(eRFIDCommand) & "," & strBody
            strRecvLogMsg$ = ""
            Call subWriteRFIDErrorLog( _
                m_typRFIDPort.strPortName$, Trim$(m_typRFIDPort.strLogFolder$), _
                m_strLastLogFile$, strErrorMes$, _
                strSendLogMsg$, strRecvLogMsg$)
        End If
    Else
        strErrorMes$ = "No stack!"
        strSendLogMsg$ = "NewData:" & Hex$(eRFIDCommand) & "," & strBody$
        strRecvLogMsg$ = "StackNo" & Format$(m_intRFIDStackPoint%) & " SendCommand:" & Hex$(typRFIDBuffer.lngSendCmdCode) & "," & typRFIDBuffer.strSendBody
        Call subWriteRFIDErrorLog( _
            m_typRFIDPort.strPortName$, Trim$(m_typRFIDPort.strLogFolder$), _
            m_strLastLogFile$, strErrorMes$, _
            strSendLogMsg$, strRecvLogMsg$)
    End If

    fncRFIDCommandSet = blnRet
End Function
'----------------------------------------------------------------

' 送信状態の取得
Public Function fncRFIDRecvStatusGet( _
    ByVal intStackNo As Integer, _
    ByRef blnError As Boolean, _
    Optional eStackStatus As enumRFIDBufferStatus = erbNoUse&, _
    Optional eErrStatus As enumRFIDErrorStatus = ereNoError&) As Boolean

    Dim blnRet  As Boolean

    blnRet = False
    blnError = False
        
    With m_typRFIDBuffer.typRFIDPort(intStackNo%)
        If .eBufferStatus = erbRecvComp Then
            ' 受信完了時のみ
            blnRet = True
        ElseIf .eBufferStatus = erbErrorCode Then
            ' 異常
            blnError = True
        End If

        eStackStatus = .eBufferStatus
        eErrStatus = .eErrorStatus
    End With

    fncRFIDRecvStatusGet = blnRet
End Function
'----------------------------------------------------------------

' 受信状態の取得
Public Function fncRFIDRecvDataGet( _
    ByVal intStackNo As Integer, _
    ByRef blnError As Boolean, _
    ByRef strRecvData As String, _
    Optional eStackStatus As enumRFIDBufferStatus = erbNoUse&, _
    Optional eErrStatus As enumRFIDErrorStatus = ereNoError&) As Boolean

    Dim blnRet  As Boolean

    blnRet = False
    blnError = False
    strRecvData$ = ""
        
    With m_typRFIDBuffer.typRFIDPort(intStackNo%)

        If .eBufferStatus = erbRecvComp Then
            ' 受信完了時のみ
            blnRet = True
            strRecvData$ = .strRecvComp$
        ElseIf .eBufferStatus = erbErrorCode Then
            ' 異常
            blnError = True
        End If

        eStackStatus = .eBufferStatus
        eErrStatus = .eErrorStatus
    End With

    If blnRet Or blnError Then
    ' 受信完了 or 異常
        Call subInitRFIDLibBufferType( _
            m_typRFIDBuffer.typRFIDPort(intStackNo%))
    End If

    fncRFIDRecvDataGet = blnRet
End Function
'----------------------------------------------------------------

' RFID Buffer Error Message Get
Public Function fncRFIDBufferErrMesGet( _
    ByVal eRFIDErrStatus As enumRFIDErrorStatus) As String

    Dim strMes As String

    Select Case eRFIDErrStatus
    Case ereRecvTimeout

        strMes$ = "RFID recv timeout error"
    Case ereRecvDataErr

        strMes$ = "RFID recv data error"
    Case ereRecvDataLengthErr

        strMes$ = "RFID recv data length error"
    Case ereRecvEndCodeErr

        strMes$ = "RFID recv endcode error"
    Case Else
        ' 異常

        strMes$ = ""
    End Select

    fncRFIDBufferErrMesGet = strMes$
End Function
'----------------------------------------------------------------

' RFID Ethernet PortStatus
Public Function fncRFIDPortStatusExGet() As Long

    Dim lngRet  As Long

    lngRet& = 0&
    If Not m_typRFIDPort.clsTcpIpComm Is Nothing Then

        lngRet& = m_typRFIDPort.clsTcpIpComm.StatusEx
    End If

    fncRFIDPortStatusExGet = lngRet&
End Function
'----------------------------------------------------------------

' RFID Ethernet PortErrorStatus
Public Function fncRFIDPortErrMesGet(ByVal lngCode As Long) As String

    Dim strMes  As String

    strMes$ = ""
    If Not m_typRFIDPort.clsTcpIpComm Is Nothing Then

        strMes$ _
            = m_typRFIDPort.clsTcpIpComm.GetStatusMessage$(lngCode&, 0)
    End If

    fncRFIDPortErrMesGet = strMes$
End Function
'----------------------------------------------------------------

' RFID Ethernet Main Loop
Public Sub subRFIDMainLoop()

    Dim intRet      As Integer
    Dim intSend     As Integer
    Dim strRecv     As String
    Dim strRollBack As String
    Static s_blnDouble  As Boolean
    Dim strLogPass  As String

    If s_blnDouble Then Exit Sub

    s_blnDouble = True

    If (Not m_typRFIDPort.clsTcpIpComm.SocketConnected()) Then

        '*** Connected状態以外[Recv Stackを破棄]
        strRecv$ = m_typRFIDPort.clsTcpIpComm.TcpIpRead_Free$()
        s_blnDouble = False
        Exit Sub
    End If

    ' 受信処理
    With m_typRFIDPort
        strRecv$ = .clsTcpIpComm.TcpIpRead_Free
        Call subRecvDataSet(strRecv$, strRollBack$)
        If Len(strRollBack$) > 0 Then
            strRollBack$ = strRollBack$ & .clsTcpIpComm.TcpIpRead_Free
            Call .clsTcpIpComm.RollBack_TcpIpRead_Free(strRollBack$)
        End If
    End With

    If m_intRFIDSendPoint% _
    <> m_intRFIDStackPoint% Then
        ' 送信待ち Buffer有り

        intSend% = m_intRFIDSendPoint%
        If intSend% > 0 Then
            If m_typRFIDBuffer.typRFIDPort(intSend%).eBufferStatus <> erbRecvWait& And _
                m_typRFIDBuffer.typRFIDPort(intSend%).eBufferStatus <> erbSendWait& Then
                ' 受信完了
                intSend% = fncIncNowStackNo%(intSend%)
            End If
        Else

            intSend% = fncIncNowStackNo%(intSend%)
        End If

        ' 送信処理
        With m_typRFIDBuffer.typRFIDPort(intSend%)
            ' 送信待ちであれば 送信

            If .eBufferStatus = erbSendWait& Then
                ' 送信待ち

                intRet% _
                    = m_typRFIDPort.clsTcpIpComm _
                    .TcpIpSend_Free%(.strSendCommand$ & vbCr)
                If intRet% = 0 Then
                    ' 送信成功

                    ' レスポンスが無いCommandに関しては、ここで終了とする
                    If .lngRecvLength <> 0 Then
                        ' Bufferを受信待ちに移行
                        .eBufferStatus = erbRecvWait&
                        .lngRecvTimer& = GetNowTimer&()
                    Else
                        .eBufferStatus = erbRecvComp&
                        .eErrorStatus = ereNoError&
                    End If

                    ' 送信PointerをInc
                    m_intRFIDSendPoint% = intSend%
                    '
                    ' 送信Log作成
                    strLogPass$ = Trim$(m_typRFIDPort.strLogFolder$)
                    If Len(strLogPass$) > 0 Then
                        Call subWriteRFIDErrorLog( _
                            m_typRFIDPort.strPortName$, strLogPass$, _
                            m_strLastLogFile$, "", _
                            .strSendCommand$, "")
                    End If
                    '
                End If
            ElseIf (.eBufferStatus <> erbSendWait&) And (.eBufferStatus <> erbRecvWait&) Then
                ' 送信PointerをInc
                m_intRFIDSendPoint% = intSend%
            End If
        End With
    End If

    s_blnDouble = False
    
End Sub
'----------------------------------------------------------------

Private Sub subInitRFIDLibBufferType(ByRef typRFIDBuffer As RFIDLibBufferType)

    With typRFIDBuffer

        .eBufferStatus = erbNoUse&
        .eErrorStatus = ereNoError&
        .lngRecvTimer& = 0&
        .lngRecvLength& = 0&
        .lngSendCmdCode& = 0
        .strSendBody$ = ""
        .strSendCommand$ = ""
        .strRecvNow$ = ""
        .strRecvComp$ = ""
        .strRecvData$ = ""
        .strRecvEndCode = ""
        .intSendCntNow = 0
    
    End With
End Sub
'----------------------------------------------------------------

Private Function fncRFIDCommandMake( _
    ByVal eRFIDCommand As enumRFIDCommand, _
    ByVal strBody As String, _
    ByRef strSendData As String) As Boolean

    Dim blnRet      As Boolean
    Dim strCmd      As String
    
    ' とりあえずCheck等は無（必要な場合はここに入れる）
    Select Case eRFIDCommand
        Case enrcRead&
            ' リード
            strCmd$ = Right$("0000" & Hex$(eRFIDCommand), 4)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcWrite&
            ' ライト
            strCmd$ = Right$("0000" & Hex$(eRFIDCommand), 4)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcSaWrite&
            ' 同一ライト
            strCmd$ = Right$("0000" & Hex$(eRFIDCommand), 4)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcBWrite&
            ' バイトライト
            strCmd$ = Right$("0000" & Hex$(eRFIDCommand), 4)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcTest&
            ' テスト
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcNAK&
            ' NAK
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcParaGet&
            ' パラメータ取得
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcLastCmd&
            ' 直前コマンド取得
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcComHis&
            ' 更新履歴取得
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcComHisClr&
            ' 更新履歴クリア
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcNoiseSens&
            ' ノイズ測定
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcReset&
            ' リセット
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcPsssSet&
            ' WEBパスワード設定
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
        Case enrcNetworkSet&
            ' ネットワーク設定
            strCmd$ = Right$("00" & Hex$(eRFIDCommand), 2)
            strSendData$ = strCmd$ & strBody$
            blnRet = True
    End Select

    fncRFIDCommandMake = blnRet
End Function
'----------------------------------------------------------------

' BufferのInc
Private Function fncIncNowStackNo(ByVal intCounter As Integer) As Integer

    Dim intIncCount As Integer

    intIncCount% = intCounter% + 1
    If intIncCount% > MDEF_REI_COMM_BUFFER_MAX% Then

        intIncCount% = 1
    End If

    fncIncNowStackNo% = intIncCount%
End Function
'----------------------------------------------------------------

' Bufferの逆Inc
Private Function fncBackIncNowStackNo(ByVal intCounter As Integer) As Integer

    Dim intIncCount As Integer

    intIncCount% = intCounter% - 1
    If intIncCount% < 1 Then
        ' Max値をSet
        intIncCount% = MDEF_REI_COMM_BUFFER_MAX%
    End If

    fncBackIncNowStackNo% = intIncCount%
End Function
'----------------------------------------------------------------

' 受信Buffer制御処理
Private Sub subRecvDataSet(ByVal strRecv As String, ByRef strRollBackData As String)

    Dim blnRecvComp     As Boolean
    Dim blnErrCheck     As Boolean
    Dim intRet          As Integer
    Dim intNowPoint     As Integer
    Dim strLogPass      As String
    Dim strSendData     As String
    Dim strRecvData     As String
    Dim strErrorMes     As String
    Dim typRFIDBuffer As RFIDLibBufferType
    Dim blnRet          As Boolean
    Dim strResetCmd     As String

    Call subInitRFIDLibBufferType(typRFIDBuffer)

    intNowPoint% = m_intRFIDSendPoint%
    If intNowPoint% > 0 Then
        typRFIDBuffer _
            = m_typRFIDBuffer.typRFIDPort(intNowPoint%)

        ' 受信完了確認
        Call subRecvDataCheck( _
            strRecv$, strRecvData$, _
            blnRecvComp, blnErrCheck, typRFIDBuffer, strRollBackData)
    Else
        ' 受信待ちで無いTimingで受信

        If Len(strRecv) > 0 Then

            blnErrCheck = True
            '
            Call subInitRFIDLibBufferType(typRFIDBuffer)
            '
        End If
    End If

    ' 異常Log
    If blnErrCheck Then

        strLogPass$ = Trim$(m_typRFIDPort.strLogFolder$)
        If Len(strLogPass$) > 0 Then
            ' Log有効

            strSendData$ = ""
            If typRFIDBuffer.eBufferStatus = erbErrorCode Then

                strErrorMes$ = fncRFIDBufferErrMesGet(typRFIDBuffer.eErrorStatus)
                strSendData$ = typRFIDBuffer.strSendCommand$
            Else

                strErrorMes$ = "No stack data!"
                strSendData$ = ""
            End If
            Call subWriteRFIDErrorLog( _
                m_typRFIDPort.strPortName$, strLogPass$, _
                m_strLastLogFile$, strErrorMes$, _
                strSendData$, strRecvData$)
        End If
        
        If typRFIDBuffer.eBufferStatus = erbErrorCode& Then
            If typRFIDBuffer.eErrorStatus = ereRecvTimeout& Then
                ' TimeOutが発生した時は一度TCP/IP Portを閉じる
                intRet% = m_typRFIDPort.clsTcpIpComm.CloseTcpIp%()
            ElseIf typRFIDBuffer.eErrorStatus = ereRecvEndCodeErr& Then
                ' とりあえずResetは送らない事とする
                ' 復帰できない終了Codeがある場合は復活する事
'                ' EndCodeErrorが発生した場合はResetCommandを送る（レスポンス無）
'                blnRet = fncRFIDCommandMake(enrcReset, "", strResetCmd$)
'                intRet% = m_typRFIDPort.clsTcpIpComm _
'                    .TcpIpSend_Free%(strResetCmd$ & vbCr)
'                ' 送信Log作成(直接送るので、ここでLogを残す
'                strLogPass$ = Trim$(m_typRFIDPort.strLogFolder$)
'                If Len(strLogPass$) > 0 Then
'                    Call subWriteRFIDErrorLog( _
'                        m_typRFIDPort.strPortName$, strLogPass$, _
'                        m_strLastLogFile$, "", _
'                        .strResetCmd$, "")
'                End If
            End If
        End If
        
        ' ここで再送する為にBufferのStatusを戻す(Readのみ)
        ' Recv関係のDataを一度Resetする
        If typRFIDBuffer.lngSendCmdCode = enrcRead& Then
            If m_typRFIDPort.intReadRetryCount > 0 And _
                typRFIDBuffer.intSendCntNow < m_typRFIDPort.intReadRetryCount Then
                typRFIDBuffer.intSendCntNow = typRFIDBuffer.intSendCntNow + 1
                typRFIDBuffer.eBufferStatus = erbSendWait
                typRFIDBuffer.eErrorStatus = ereNoError
                typRFIDBuffer.lngRecvTimer = 0
                typRFIDBuffer.strRecvNow = ""
                typRFIDBuffer.strRecvComp = ""
                typRFIDBuffer.strRecvData = ""
                typRFIDBuffer.strRecvEndCode = ""
                ' リトライさせる為にSendPointを戻す
                m_intRFIDSendPoint% = fncBackIncNowStackNo(m_intRFIDSendPoint%)
            End If
        End If
    Else
        If blnRecvComp = True Then
            ' 受信Log作成
            strLogPass$ = Trim$(m_typRFIDPort.strLogFolder$)
            If Len(strLogPass$) > 0 Then
                Call subWriteRFIDErrorLog( _
                    m_typRFIDPort.strPortName$, strLogPass$, _
                    m_strLastLogFile$, "", _
                    "", typRFIDBuffer.strRecvData$)
            End If
        End If
    End If

    If intNowPoint% > 0 Then
        m_typRFIDBuffer.typRFIDPort(intNowPoint%) _
            = typRFIDBuffer
    End If
End Sub
'----------------------------------------------------------------

' 受信Dataの確認
Private Sub subRecvDataCheck( _
    ByVal strNowRecv As String, _
    ByRef strRecvData As String, _
    ByRef blnRecvComp As Boolean, ByRef blnErrCheck As Boolean, _
    ByRef typRFIDBuffer As RFIDLibBufferType, _
    ByRef strRollBackData As String)

    Dim lngLength       As Long
    Dim lngRecvLength   As Long
    Dim strEndCode      As String
    Dim strRecv         As String
    Dim strRecvComp     As String
    Dim intCRPos        As Integer

    blnRecvComp = False
    blnErrCheck = False
    If typRFIDBuffer.eBufferStatus = erbRecvWait Then
        ' 受信待ち Buffer

        ' CRまでを取得する
        lngLength& = typRFIDBuffer.lngRecvLength&   ' 受信予定文字列長
        strRecv$ = typRFIDBuffer.strRecvNow$ & strNowRecv$
        typRFIDBuffer.strRecvNow$ = strRecv$
        intCRPos = InStr(strRecv$, vbCr)
        If intCRPos > 0 Then
            strRecvData$ = Left$(strRecv$, intCRPos - 1)
            If Len(strRecvData$) >= 2 Then
                strEndCode$ = Left$(strRecvData$, 2)
            End If
            lngRecvLength = Len(strRecvData$)
            '
            If lngLength& = lngRecvLength Or lngLength& < 0 Then
                ' 受信文字列長 正常
                If lngRecvLength > 2 Then
                    strRecvComp$ = Mid(strRecvData$, 3)
                Else
                    strRecvComp$ = ""
                End If
                If strEndCode$ <> "00" Then
                    ' 終了Code 異常
                    ' 異常 Code Set
                    blnErrCheck = True
                    typRFIDBuffer.strRecvData = strRecvData$
                    typRFIDBuffer.strRecvEndCode = strEndCode$
                    typRFIDBuffer.eBufferStatus = erbErrorCode&
                    typRFIDBuffer.eErrorStatus = ereRecvEndCodeErr&
                Else
                    ' 終了Code 正常
                    blnRecvComp = True
                    typRFIDBuffer.strRecvEndCode = strEndCode$
                    typRFIDBuffer.strRecvComp = strRecvComp$
                    typRFIDBuffer.strRecvData = strRecvData$
                    typRFIDBuffer.eBufferStatus = erbRecvComp&
                    typRFIDBuffer.eErrorStatus = ereNoError&
                End If
            Else
                If strEndCode$ <> "00" Then
                    ' 終了Code 異常
                    ' 異常 Code Set
                    blnErrCheck = True
                    typRFIDBuffer.strRecvData = strRecvData$
                    typRFIDBuffer.strRecvEndCode = strEndCode$
                    typRFIDBuffer.eBufferStatus = erbErrorCode&
                    typRFIDBuffer.eErrorStatus = ereRecvEndCodeErr&
                Else
                    ' 受信文字列長　異常
                    blnErrCheck = True
                    typRFIDBuffer.strRecvComp = strRecvComp$
                    typRFIDBuffer.strRecvData = strRecvData$
                    typRFIDBuffer.eBufferStatus = erbErrorCode&
                    typRFIDBuffer.eErrorStatus = ereRecvDataLengthErr&
                End If
            End If
            '
            ' 余ったDataを次回に持ち越そうと思ったが、TcpIpCommClassの仕様が
            ' 受信が無いと破棄される為、この部分は意味がないが、記述しておく。
            ' Dataが足りない場合は上でDataを足しているので問題無し
            If Len(strRecv$) > intCRPos Then
                ' Data をRollBackする
                strRollBackData$ = Mid$(strRecv$, intCRPos + 1)
            End If
            '
        ElseIf Len(strRecv$) = 0 And lngLength& = 0 Then
            ' 受信Dataが無く、レスポンス不要の場合
            ' 正常処理
            blnRecvComp = True
            typRFIDBuffer.eBufferStatus = erbRecvComp&
            typRFIDBuffer.eErrorStatus = ereNoError&
        Else
            ' 受信待ち
            ' まだCRが入ってこない
            ' *** 受信中
        End If
        
        If (Not blnErrCheck) And (Not blnRecvComp) Then
            ' 受信完了 & 受信異常無し(受信中と判定する)

            If CheckWaitTimer%( _
            typRFIDBuffer.lngRecvTimer&, MDEF_REI_COMM_RECV_TIMEOUT%) <> 0 Then
                ' 受信TimeOut

                blnErrCheck = True
                typRFIDBuffer.eBufferStatus = erbErrorCode&
                typRFIDBuffer.eErrorStatus = ereRecvTimeout&
            Else
                ' 受信待ち
                ' *** 受信待ち(Timeout もしくは 受信完了待ち)
            End If
        End If
        
    ElseIf typRFIDBuffer.eBufferStatus = erbErrorCode& Then
        ' ここでErrorをTrueにするとLogがResponseが取られるまで残るので
        'なにもしないのが正解
'        blnErrCheck = True
    Else
        If Len(strNowRecv$) > 0 Then
            ' 受信待ちで無い(Timing Error)

            blnErrCheck = True
        End If
    End If

    blnRecvComp = (blnRecvComp Or blnErrCheck)
End Sub
'----------------------------------------------------------------

' 受信するDataの長さを計算する（CR含まない）

Private Function fncGetRecvDataLength( _
    ByVal eRFIDCommand As enumRFIDCommand, _
    ByVal strBody As String) As Long

    Dim strPage     As String
    Dim lngPage     As Long
    Dim intPageCnt  As Integer
    Dim intLoop     As Integer
    Dim lngRetLen   As Integer
    
    Select Case eRFIDCommand
        Case enrcRead&
            ' リード
            ' Page数カウント
            strPage = Left$(strBody, 8)
            lngPage = CLng("&H" & strPage)
            For intLoop = 0 To 31
                If LBitGet(lngPage, intLoop) <> 0 Then
                    intPageCnt = intPageCnt + 1
                End If
            Next intLoop
            ' RFID(16文字) x Page数 + 終了Code
            lngRetLen = (intPageCnt * 16) + 2
            '
        Case enrcWrite&
            ' ライト
            ' 終了Code
            lngRetLen = 2
        Case enrcSaWrite&
            ' 同一ライト
            ' 終了Code
            lngRetLen = 2
        Case enrcBWrite&
            ' バイトライト
            ' 終了Code
            lngRetLen = 2
        Case enrcTest&
            ' テスト
            ' 送信文字列長 + 終了Code
            lngRetLen = Len(strBody) + 2
        Case enrcNAK&
            ' NAK
            ' 直前のレスポンスの為不明
            lngRetLen = -1
        Case enrcParaGet&
            ' パラメータ取得
            ' パラメータにより長さが特定できないので不明
            lngRetLen = -1
        Case enrcLastCmd&
            ' 直前コマンド取得
            ' 直前のコマンドがわかならいので不明(2 or 4)
            lngRetLen = -1
        Case enrcComHis&
            ' 更新履歴取得
            ' 回数 + 終了Code
            lngRetLen = 12 + 2
        Case enrcComHisClr&
            ' 更新履歴クリア
            lngRetLen = 2
        Case enrcNoiseSens&
            ' ノイズ測定
            ' ノイズレベル + 終了Code
            lngRetLen = 2 + 2
        Case enrcReset&
            ' リセット
            ' レスポンス無
            lngRetLen = 0
        Case enrcPsssSet&
            ' WEBパスワード設定
            ' 終了Code
            lngRetLen = 2
        Case enrcNetworkSet&
            ' ネットワーク設定
            ' 終了Code
            lngRetLen = 2
    End Select

    fncGetRecvDataLength = lngRetLen
End Function
'----------------------------------------------------------------

' Error Log Save
Private Sub subWriteRFIDErrorLog( _
    ByVal strPortName As String, _
    ByVal strPathName As String, ByRef strLastLogFile As String, _
    ByVal strErrorMes As String, _
    ByVal strSendData As String, ByVal strRecvData As String)

    Dim intFileNumber   As Integer
    Dim strFile         As String
    Dim strFileName     As String
    Dim strDate         As String
    Dim strTime         As String
    Dim strDateNo       As String
    Dim strWriteData    As String

    Err.Clear: On Error Resume Next

    strDate$ = Format$(Date$, "yyyy-mm-dd") ' 現在の日付
    strTime$ = Format$(Time$, "hh:nn:ss")   ' 現在の時間
    strDateNo$ = Right$(strDate$, 2)        ' 現在のFile番号

    strFile$ _
        = MDEF_REI_LOG_FILE$ _
        & strPortName$ & "_" & strDateNo$ & ".log"
    strFileName$ = strPathName$ & strFile$  ' 現在のLogFile名

    ' 保存FileをCheckし，日付が変わっていれば過去の同一Fileを消去する。(送信用)
    If Len(strLastLogFile$) > 0 And strFileName$ <> strLastLogFile$ Then
        If Dir$(strFileName$, vbNormal) = strFile$ Then
            ' 既にFileが存在する。

            Kill (strFileName$)
        End If
    End If

    ' 日付/時刻
    strWriteData$ = strDate$ & "_" & strTime$ & vbCrLf

    ' 異常Message
    strWriteData$ _
        = strWriteData$ & " ErrorMes:[" & strErrorMes$ & "]" & vbCrLf

    ' 送信Message
    strWriteData$ _
        = strWriteData$ & " SendData:[" & strSendData$ & "]" & vbCrLf

    ' 受信Message
    strWriteData$ _
        = strWriteData$ & " RecvData:[" & strRecvData$ & "]" & vbCrLf

    ' Messageの保存
    intFileNumber% = FreeFile
    Open strFileName$ For Append As #intFileNumber%

        Print #intFileNumber%, strWriteData$

    Close #intFileNumber%

    strLastLogFile$ = strFileName$
End Sub
'----------------------------------------------------------------------------

' エラーメッセージ取得
Private Function fncGetRFIDErrMesFromEndCode( _
    ByVal strRFIDEndCode As String) As String

    Dim strMes As String
    Dim lngEndCode  As Long

    lngEndCode = ("&H0" & strRFIDEndCode)
    
    Select Case lngEndCode
        Case erecOk&
        
            strMes$ = ""
        Case erecUpCommErr&
        
            strMes$ = "Command Format Error"
         Case erecCommErr1
        
            strMes$ = "Communication Error"
        Case erecCommErr2
        
            strMes$ = "Verify Error"
        Case erecCommErr3
        
            strMes$ = "No ID Tag Error"
        Case erecCommErr4
        
            strMes$ = "Write Area Error"
        Case erecCommErr5
        
            strMes$ = "ID Tag System Error1"
        Case erecCommErr6
        
            strMes$ = "ID Tag System Error2"
        Case erecCpuErr
        
            strMes$ = "CPU Hardware Error"
    Case Else
        ' 異常
        strMes$ = ""
    End Select

    fncGetRFIDErrMesFromEndCode = strMes$
End Function
'----------------------------------------------------------------


Private Sub m_timRFIDTimer_Timer()

    m_timRFIDTimer.Enabled = False

    Call subRFIDMainLoop

    m_timRFIDTimer.Enabled = True

End Sub
'----------------------------------------------------------------------------

' ReadCommad送信
' Pageだけを指定して読込Commandを送る
' DefaultはPage1とPage2
' Page: Bit0 = Page1, Bit1 = Page2 ...
Public Function fncRFIDReadCommandSet( _
    ByRef intStackNo As Integer, _
    Optional lngPage As Long = &H3 _
    ) As Boolean

    Dim blnRet          As Boolean
    Dim strBody         As String
    Dim lngPageShift    As Long
    
    lngPageShift = lngPage * &H4
    strBody = Right$("00000000" & Hex$(lngPageShift), 8)
    
    blnRet = fncRFIDCommandSet(enrcRead&, strBody, intStackNo)
    fncRFIDReadCommandSet = blnRet
End Function
'----------------------------------------------------------------

' WriteCommad送信
' PageとIDTag書込みCommandを送る
' DefaultはPage1とPage2
' Page: Bit0 = Page1, Bit1 = Page2 ...
' strIDTag: Page分のIDTag文字列　8文字
Public Function fncRFIDWriteCommandSet( _
    ByRef intStackNo As Integer, _
    ByVal lngPage As Long, _
    ByRef strIDTag() As String _
    ) As Boolean

    Dim blnRet          As Boolean
    Dim strBody         As String
    Dim lngPageShift    As Long
    Dim strS1           As String
    Dim strS2           As String
    Dim intLoop1        As Integer
    Dim intLoop2        As Integer
    
    lngPageShift = lngPage * &H4
    strBody = Right$("00000000" & Hex$(lngPageShift), 8)
    
    For intLoop1 = 1 To UBound(strIDTag)
        strS1 = Left$(strIDTag(intLoop1) & Space(8), 8)
        strS2 = ""
        For intLoop2 = 1 To 8
            strS2 = strS2 & Right$("00" & Hex$(Asc(Mid$(strS1, intLoop2))), 2)
        Next intLoop2
        strBody = strBody & strS2
    Next intLoop1
    
    blnRet = fncRFIDCommandSet(enrcWrite&, strBody, intStackNo)
    fncRFIDWriteCommandSet = blnRet
End Function
'----------------------------------------------------------------

' 受信状態の取得
Public Function fncRFIDReadDataGet( _
    ByVal intStackNo As Integer, _
    ByRef blnError As Boolean, _
    ByRef strRecvData() As String, _
    Optional eStackStatus As enumRFIDBufferStatus = erbNoUse&, _
    Optional eErrStatus As enumRFIDErrorStatus = ereNoError&) As Boolean

    Dim blnRet  As Boolean

    blnRet = False
    blnError = False
    ReDim strRecvData(0 To 0) As String
        
    With m_typRFIDBuffer.typRFIDPort(intStackNo%)

        If .eBufferStatus = erbRecvComp Then
            ' 受信完了時のみ
            blnRet = True
            Call subConvertIDTagFromResponse(.strRecvComp$, strRecvData())
        ElseIf .eBufferStatus = erbErrorCode Then
            ' 異常
            blnError = True
        End If

        eStackStatus = .eBufferStatus
        eErrStatus = .eErrorStatus
    End With

    If blnRet Or blnError Then
    ' 受信完了 or 異常
        Call subInitRFIDLibBufferType( _
            m_typRFIDBuffer.typRFIDPort(intStackNo%))
    End If

    fncRFIDReadDataGet = blnRet
End Function
'----------------------------------------------------------------

' ResponseをIDTagDataへ変換する
Public Sub subConvertIDTagFromResponse(strResponse As String, strReturnTag() As String)
    Dim intLoop As Integer
    Dim strS1 As String
    Dim strIDTag As String
    '
    If Len(strResponse$) > 0 Then
        For intLoop = 1 To Len(strResponse$) \ 2
           strS1 = Mid$(strResponse$, ((intLoop - 1) * 2) + 1, 2)
           strIDTag = strIDTag & Chr(CInt("&H" & strS1))
        Next intLoop
        '
        ReDim strReturnTag(1 To 1)
        For intLoop = 1 To Len(strIDTag) \ 8
            ReDim Preserve strReturnTag(1 To intLoop)
            strReturnTag(intLoop) = Mid(strIDTag, ((intLoop - 1) * 8) + 1, 8)
        Next intLoop
    End If
End Sub
'----------------------------------------------------------------

