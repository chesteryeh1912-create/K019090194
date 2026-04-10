VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MelsecEthernetClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           MelsecEthernetClass   MelsecEthernet.cls
'
'           Melsec Ethernet Interface Class
'
'
'                               First Revision  Hideharu Tozawa 2003/04/25
'                               Second Revision Masato Nakahara 2006/12/11
'                               Third Revision  DynamicAccess追加 2008/12/01
'
' =============================================================================
Option Explicit

'================================================================
'   定数宣言
'================================================================
Private Const MDEF_MEI_COMM_BUFFER_MAX _
                                As Integer = 255            ' Buffer Max
Private Const MDEF_MEI_HEADER_BYTE _
                                As Integer = 22             ' Header Bytes
Private Const MDEF_MEI_LENGTH_POINT _
                                As Integer = 15             ' Data Length Point
Private Const MDEF_MEI_ENDCODE_POINT _
                                As Integer = 19             ' End Code Point

' === TimeOut時の対策 ===
'Private Const MDEF_MEI_COMM_RECV_TIMEOUT _
'                                As Integer = 40             ' 受信TimeOut(*.* sec)
Private Const MDEF_MEI_COMM_RECV_TIMEOUT As Integer = 320   ' 受信TimeOut(*.* sec) Default Setting of Melsec PLC is 30 sec
' === TimeOut時の対策 ===
Private Const MDEF_MEI_LOG_FILE As String = "MELSECLOG"     ' 通信異常LogFile名
'
' Private Const MDEF_MEI_MAIN_INTERVAL _
                                As Long = 50&               ' Main Interval
Private Const MDEF_MEI_MAIN_INTERVAL _
                                As Long = 30&               ' Main Interval
'
Private Const MDEF_MEI_SUBHEAD_SD _
                                As String = "5000"          ' 送信 Sub Command
Private Const MDEF_MEI_SUBHEAD_RD _
                                As String = "D000"          ' 受信 Sub Command

Private Const MDEF_MEI_NETWORK_NO_DEF _
                                As Long = &H0&              ' Default Network No
Private Const MDEF_MEI_PC_NO_DEF _
                                As Long = &HFF&             ' Default PC No
'
Private Const MDEF_MEI_REQUNIT_IO_NO _
                                As Long = &H3FF&            ' Unit I/O
Private Const MDEF_MEI_REQUNIT_KYOKU_NO _
                                As Long = &H0&              ' Unit局番号

Private Const MDEF_MEI_CMD_READ_BIT _
                                As String = "04010001"      ' BIT 一括読出
Private Const MDEF_MEI_CMD_READ_WORD _
                                As String = "04010000"      ' WORD一括読出
Private Const MDEF_MEI_CMD_WRITE_BIT _
                                As String = "14010001"      ' BIT 一括書込
Private Const MDEF_MEI_CMD_WRITE_WORD _
                                As String = "14010000"      ' WORD一括書込
'
Private Const MDEF_MEI_CMD_READ_WORD_RANDOM _
                                As String = "04030000"      ' WORD 複合読込
Private Const MDEF_MEI_CMD_WRITE_BIT_RANDOM _
                                As String = "14020001"      ' BIT  複合書込
Private Const MDEF_MEI_CMD_WRITE_WORD_RANDOM _
                                As String = "14020000"      ' WORD 複合書込

Private Const MDEF_MEI_CMD_READ_WORD_MULTI _
                                As String = "04060000"      ' WORD 複数ブロック一括読込
Private Const MDEF_MEI_CMD_WRITE_WORD_MULTI _
                                As String = "14060000"      ' WORD 複数ブロック一括書込

Private Const MDEF_MEI_RESPONSE_WAIT _
                                As Long = 10&               ' CPU応答監視時間

Private Const MDEF_MEI_DEVICE_X     As String = "X*"        ' Device X
Private Const MDEF_MEI_DEVICE_Y     As String = "Y*"        ' Device Y
Private Const MDEF_MEI_DEVICE_M     As String = "M*"        ' Device M
Private Const MDEF_MEI_DEVICE_L     As String = "L*"        ' Device L
Private Const MDEF_MEI_DEVICE_S     As String = "S*"        ' Device S
Private Const MDEF_MEI_DEVICE_B     As String = "B*"        ' Device B
Private Const MDEF_MEI_DEVICE_F     As String = "F*"        ' Device F
Private Const MDEF_MEI_DEVICE_D     As String = "D*"        ' Device D
Private Const MDEF_MEI_DEVICE_W     As String = "W*"        ' Device W
Private Const MDEF_MEI_DEVICE_R     As String = "R*"        ' Device R
Private Const MDEF_MEI_DEVICE_ZR    As String = "ZR"        ' Device ZR

'================================================================
'   enum宣言
'================================================================

Public Enum enumMelsecErrorStatus

    emeNoError& = 0&                                        ' Error状態
    emeRecvTimeout&                                         ' 受信 Timeout
    emeRecvLengthErr&                                       ' 受信 文字列長不足
    emeRecvDataErr&                                         ' 受信 文字Data不足
    emeRecvDataLengthErr&                                   ' 受信 文字列長異常
    emeRecvHeaderErr&                                       ' 受信 Header不一致
    emeRecvEndCodeErr&                                      ' 受信 終了Code異常
    ' === TimeOut時の対策 ===
    emeReconnectErr&                                        ' Socket Reconnect異常
    ' === TimeOut時の対策 ===
End Enum

Public Enum enumMelsecBufferStatus

    embNoUse& = 0&                                          ' Buffer未使用
    embSendWait&                                            ' 送信待ち
    embRecvWait&                                            ' 受信待ち
    embRecvComp&                                            ' 受信完了
    embErrorCode&                                           ' Error発生中
End Enum

Public Enum enumMelsecCommand

    enmcBitRead& = 0&                                       ' Bit  一括読出(0401-0001)
    enmcWordRead&                                           ' Word 一括読出(0401-0000)
    enmcBitWrite&                                           ' Bit  一括書込(1401-0001)
    enmcWordWrite&                                          ' Word 一括書込(1401-0000)

    enmcWordReadRnd&                                        ' Word 複合読出(0403-0000)
    enmcBitWriteRnd&                                        ' Bit  複合書込(1402-0001)
    enmcWordWriteRnd&                                       ' Word 複合書込(1402-0000)

    enmcWordReadMulti&                                      ' Word 複数ブロック一括読出(0406-0000)
    enmcWordWriteMulti&                                     ' Word 複数ブロック一括書込(1406-0000)
End Enum

Public Enum enumMelsecDevice

    emdDeviceMin& = 1&
    emdDeviceX& = emdDeviceMin&                             ' Device X
    emdDeviceY&                                             ' Device Y
    emdDeviceM&                                             ' Device M
    emdDeviceL&                                             ' Device L
    emdDeviceS&                                             ' Device S
    emdDeviceB&                                             ' Device B
    emdDeviceF&                                             ' Device F
    emdDeviceD&                                             ' Device D
    emdDeviceW&                                             ' Device W
    emdDeviceR&                                             ' Device R
    emdDeviceZR&                                            ' Device ZR
    emdDeviceMax& = emdDeviceZR&
End Enum

'================================================================
'   構造体宣言
'================================================================

' 内部で使用しているPortを司る構造体
Private Type MelsecLibPortType

    lngSocketPort               As Long                     ' Port番号
    strPortName                 As String                   ' Port名
    strLogFolder                As String                   ' 異常Log保存Folder
    strIpAddress                As String                   ' IP Address
    clsTcpIpComm                As TcpIpCommClass           ' 通信Class
End Type

' 内部で使用している通信状態Buffer構造体
Private Type MelsecLibBufferType

    eBufferStatus               As enumMelsecBufferStatus   ' 送受信状態
    eErrorStatus                As enumMelsecErrorStatus    ' Error状態
' DynamicAccess追加の為＞＞＞
    blnDynamicAccess            As Boolean                  ' DynamicAccessで作成 True
    intAgreeNo                  As Integer                  ' 上位作成対応No
' ＜＜＜ここまで
    lngRecvTimer                As Long                     ' 送信Time記憶
    lngRecvLength               As Long                     ' 受信予定文字列長
    strSendHeader               As String                   ' 送信 Header
    strRecvHeader               As String                   ' 受信 Header
    strRecvNow                  As String                   ' 受信中 Data
    strRecvComp                 As String                   ' 受信完了 Data
    strSendCommand              As String                   ' 送信Command
End Type

Private Type MelsecLibBufferPortType
    typMelsecPort()             As MelsecLibBufferType      ' Port毎のBuffer Data
End Type

Private Const TIMEOUT_MAX_COUNT     As Long = 1000          ' msec

'================================================================
'   変数宣言
'================================================================
Private m_intMelsecSendPoint    As Integer                  '
Private m_intMelsecStackPoint   As Integer                  '
' DynamicAccess追加の為＞＞＞
Private m_intMelsecAgreePoint   As Integer                  '
' ＜＜＜ここまで

Private m_typMelsecPort         As MelsecLibPortType        '
Private m_typMelsecBuffer       As MelsecLibBufferPortType  '
Private m_strLastLogFile        As String                   '

Private m_frmMelsecEthernet     As frmMelsecEthernet        '
Private WithEvents m_timMelsecTimer        As Timer                    '
Attribute m_timMelsecTimer.VB_VarHelpID = -1

' Melsec Ethernet通信 初期化
Public Function fncMelsecInitialize( _
    ByVal strPortName As String, ByVal intFlag As Integer, _
    ByVal lngSocketPort As Long, ByVal strIpAddress As String, _
    ByVal strErrorLogDir As String, _
    Optional ByVal strCommLogDir As String = "", _
    Optional ByVal fUseLogging As Boolean = False _
    ) As Boolean

    Dim blnRet      As Boolean
    Dim intLp1      As Integer
    Dim intInit     As Integer

    blnRet = False
    Set m_frmMelsecEthernet = New frmMelsecEthernet
    Set m_timMelsecTimer = m_frmMelsecEthernet.timMainTimer

    Load m_frmMelsecEthernet

    m_timMelsecTimer.Interval = MDEF_MEI_MAIN_INTERVAL&
    m_timMelsecTimer.Enabled = True

' DynamicAccess追加の為＞＞＞
    m_intMelsecSendPoint% = 1
    m_intMelsecStackPoint% = 1
    m_intMelsecAgreePoint% = 1                '
' ＜＜＜ここまで
    m_strLastLogFile$ = ""

    ReDim m_typMelsecBuffer _
        .typMelsecPort(1 To MDEF_MEI_COMM_BUFFER_MAX%) As MelsecLibBufferType

    For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
        Call subInitMelsecLibBufferType( _
            m_typMelsecBuffer.typMelsecPort(intLp1%))
    Next intLp1%

    With m_typMelsecPort
        ' Parameter設定

        .strLogFolder$ = strErrorLogDir$
        .strIpAddress$ = strIpAddress$
        .lngSocketPort& = lngSocketPort&
        .strPortName$ = strPortName$

        ' Class設定
        Set .clsTcpIpComm = New TcpIpCommClass

        intInit% _
            = .clsTcpIpComm.InitTcpIp%( _
            strPortName$, intFlag%, strIpAddress$, lngSocketPort&, strErrorLogDir$, _
            strCommLogDir$, fUseLogging, True)

        If intInit% = 0 Then
            ' 初期化成功
            blnRet = True
        End If
    End With

    fncMelsecInitialize = blnRet
End Function
'----------------------------------------------------------------

' Melsec Ethernet通信 開放
Public Sub subMelsecTerminate()

    Dim intRet  As Integer

    ' 開放！
    With m_typMelsecPort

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

    If Not (m_frmMelsecEthernet Is Nothing) Then

        m_timMelsecTimer.Enabled = False
        Unload m_frmMelsecEthernet
        Set m_frmMelsecEthernet = Nothing
    End If
End Sub
'----------------------------------------------------------------

' 送信Command Set
Public Function fncMelsecCommandSet( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal lngAddress As Long, ByVal lngCount As Long, _
    ByVal strCommand As String, _
    ByRef intAgree As Integer, _
    Optional ByVal lngNetworkNo As Long = MDEF_MEI_NETWORK_NO_DEF&, _
    Optional ByVal lngPcNo As Long = MDEF_MEI_PC_NO_DEF&, _
    Optional ByVal lngUnitIoNo As Long = MDEF_MEI_REQUNIT_IO_NO&, _
    Optional ByVal lngUnit As Long = MDEF_MEI_REQUNIT_KYOKU_NO& _
    ) As Boolean

    Dim blnRet          As Boolean
    Dim intPoint        As Integer
    Dim strSendHeader   As String
    Dim strRecvHeader   As String
    Dim strErrorMes     As String
    Dim typMelsecBuffer As MelsecLibBufferType

    ' === TimeOut時の対策 ===
    ' m_intMelsecStackPoint%がm_intMelsecSendPoint%に追いつくのを防止
    If m_intMelsecSendPoint > m_intMelsecStackPoint% Then
        If (m_intMelsecSendPoint - 1) = m_intMelsecStackPoint% Then
            fncMelsecCommandSet = False
            Exit Function
        End If
    Else
        If (m_intMelsecSendPoint% <= 1) _
        And (m_intMelsecStackPoint% = MDEF_MEI_COMM_BUFFER_MAX%) Then
            fncMelsecCommandSet = False
            Exit Function
        End If
    End If

    If (Not m_typMelsecPort.clsTcpIpComm.SocketConnected()) Then
        '*** Connected状態以外
        fncMelsecCommandSet = False
        Exit Function
    End If
    ' === TimeOut時の対策 ===

    blnRet = False
    intPoint% = fncIncNowStackNo%(m_intMelsecStackPoint%)
    typMelsecBuffer = m_typMelsecBuffer.typMelsecPort(intPoint%)

    ' === 仮対策 ===
    If typMelsecBuffer.eBufferStatus = embRecvComp Then
        typMelsecBuffer.eBufferStatus = embNoUse
    End If
    
    If typMelsecBuffer.eBufferStatus = embNoUse Then
        ' 送信Command作成(Sub)
        blnRet = fncMelsecCommandSetSub(eMelsecCommand, eMelsecDevice, _
        lngAddress&, lngCount&, strCommand$, intAgree%, typMelsecBuffer, lngNetworkNo&, lngPcNo&, lngUnitIoNo&, lngUnit&)

        If blnRet Then
            m_intMelsecStackPoint% = intPoint%
            m_intMelsecAgreePoint% = intAgree%
            ' 対応Noを取得
            m_typMelsecBuffer.typMelsecPort(intPoint%) = typMelsecBuffer
        End If
        
    Else
        strErrorMes$ = "No stack!"
        strSendHeader$ = "NewData:" & strCommand$
        strRecvHeader$ = "StackNo" & Format$(m_intMelsecStackPoint%) & " SendHead:" & typMelsecBuffer.strSendHeader & typMelsecBuffer.strSendCommand
        Call subWriteMelsecErrorLog( _
            m_typMelsecPort.strPortName$, Trim$(m_typMelsecPort.strLogFolder$), _
            m_strLastLogFile$, strErrorMes$, _
            strSendHeader$, strRecvHeader$)
    End If

    fncMelsecCommandSet = blnRet
End Function
'----------------------------------------------------------------

Public Function fncMelsecRandomCommandSet( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal strAddress As String, ByVal lngCount As Long, _
    ByVal strCommand As String, _
    ByRef intAgree As Integer, _
    Optional ByVal lngNetworkNo As Long = MDEF_MEI_NETWORK_NO_DEF&, _
    Optional ByVal lngPcNo As Long = MDEF_MEI_PC_NO_DEF&, _
    Optional ByVal lngUnitIoNo As Long = MDEF_MEI_REQUNIT_IO_NO&, _
    Optional ByVal lngUnit As Long = MDEF_MEI_REQUNIT_KYOKU_NO& _
    ) As Boolean

    Dim blnRet          As Boolean
    Dim intPoint        As Integer
    Dim strSendHeader   As String
    Dim strRecvHeader   As String
    Dim strErrorMes     As String
    Dim typMelsecBuffer As MelsecLibBufferType

    ' === TimeOut時の対策 ===
    ' m_intMelsecStackPoint%がm_intMelsecSendPoint%に追いつくのを防止
    If m_intMelsecSendPoint > m_intMelsecStackPoint% Then
        If (m_intMelsecSendPoint - 1) = m_intMelsecStackPoint% Then
            fncMelsecRandomCommandSet = False
            Exit Function
        End If
    Else
        If (m_intMelsecSendPoint% <= 1) _
        And (m_intMelsecStackPoint% = MDEF_MEI_COMM_BUFFER_MAX%) Then
            fncMelsecRandomCommandSet = False
            Exit Function
        End If
    End If

    If (Not m_typMelsecPort.clsTcpIpComm.SocketConnected()) Then
        '*** Connected状態以外
        fncMelsecRandomCommandSet = False
        Exit Function
    End If
    ' === TimeOut時の対策 ===

    blnRet = False
    intPoint% = fncIncNowStackNo%(m_intMelsecStackPoint%)
    typMelsecBuffer = m_typMelsecBuffer.typMelsecPort(intPoint%)

    ' === 仮対策 ===
    If typMelsecBuffer.eBufferStatus = embNoUse Then

        ' 送信Command作成(Sub)
        blnRet = fncMelsecRandomCommandSetSub(eMelsecCommand, eMelsecDevice, _
            strAddress$, lngCount&, strCommand$, intAgree%, typMelsecBuffer, lngNetworkNo&, lngPcNo&, lngUnitIoNo&, lngUnit&)

        If blnRet Then
            m_intMelsecStackPoint% = intPoint%
            m_intMelsecAgreePoint% = intAgree%
            ' 対応Noを取得
            m_typMelsecBuffer.typMelsecPort(intPoint%) = typMelsecBuffer
        End If
    Else
        strErrorMes$ = "No stack!"
        strSendHeader$ = "NewData:" & strCommand$
        strRecvHeader$ = "StackNo" & Format$(m_intMelsecStackPoint%) & " SendHead:" & typMelsecBuffer.strSendHeader & typMelsecBuffer.strSendCommand
        Call subWriteMelsecErrorLog( _
            m_typMelsecPort.strPortName$, Trim$(m_typMelsecPort.strLogFolder$), _
            m_strLastLogFile$, strErrorMes$, _
            strSendHeader$, strRecvHeader$)
    End If

    fncMelsecRandomCommandSet = blnRet
End Function
'----------------------------------------------------------------

' 送信状態の取得
Public Function fncMelsecRecvStatusGet( _
    ByVal intAgree As Integer, _
    ByRef blnError As Boolean, _
    Optional eStackStatus As enumMelsecBufferStatus = embNoUse&, _
    Optional eErrStatus As enumMelsecErrorStatus = emeNoError&, _
    Optional ByRef O_strSendHeader As String = "", _
    Optional ByRef O_strRecvHeader As String = "", _
    Optional ByRef O_strSendCommand As String = "") As Boolean

    Dim blnRet      As Boolean
    Dim intStackNo  As Integer

    blnRet = False
    blnError = False

    intStackNo% = fncGetStackNo%(intAgree%)
    If intStackNo% > 0 Then
        
        With m_typMelsecBuffer.typMelsecPort(intStackNo%)
            If .eBufferStatus = embRecvComp Then
                ' 受信完了時のみ
                blnRet = True
            ElseIf .eBufferStatus = embErrorCode Then
                ' 異常
                blnError = True
            End If

            eStackStatus = .eBufferStatus
            eErrStatus = .eErrorStatus
            ' === TimeOut時の対策 ===
            O_strSendHeader$ = .strSendHeader$
            O_strRecvHeader$ = .strRecvHeader$
            O_strSendCommand$ = .strSendCommand$
            ' === TimeOut時の対策 ===
        End With

    Else
        blnError = True
    End If

    fncMelsecRecvStatusGet = blnRet
End Function
'----------------------------------------------------------------

' 受信状態の取得
Public Function fncMelsecRecvDataGet( _
    ByVal intAgree As Integer, _
    ByRef blnError As Boolean, _
    ByRef strRecvData As String, _
    Optional eStackStatus As enumMelsecBufferStatus = embNoUse&, _
    Optional eErrStatus As enumMelsecErrorStatus = emeNoError&, _
    Optional ByRef O_strSendHeader As String = "", _
    Optional ByRef O_strRecvHeader As String = "", _
    Optional ByRef O_strSendCommand As String = "") As Boolean

    Dim blnRet      As Boolean
    Dim intStackNo  As Integer

    blnRet = False
    blnError = False
    strRecvData$ = ""
    intStackNo% = fncGetStackNo%(intAgree%)
    If intStackNo% > 0 Then
        
        With m_typMelsecBuffer.typMelsecPort(intStackNo%)

            If .eBufferStatus = embRecvComp Then
                ' 受信完了時のみ
                blnRet = True
                strRecvData$ = .strRecvComp$
            ElseIf .eBufferStatus = embErrorCode Then
                ' 異常
                blnError = True
            End If

            eStackStatus = .eBufferStatus
            eErrStatus = .eErrorStatus
            ' === TimeOut時の対策 ===
            O_strSendHeader$ = .strSendHeader$
            O_strRecvHeader$ = .strRecvHeader$
            O_strSendCommand$ = .strSendCommand$
            ' === TimeOut時の対策 ===
        End With

        If blnRet Or blnError Then
        ' 受信完了 or 異常
            Call subInitMelsecLibBufferType( _
                m_typMelsecBuffer.typMelsecPort(intStackNo%))
        End If
    End If

    fncMelsecRecvDataGet = blnRet
End Function
'----------------------------------------------------------------

' Melsec Buffer Error Message Get
Public Function fncMelsecBufferErrMesGet( _
    ByVal eMelsecErrStatus As enumMelsecErrorStatus) As String

    Dim strMes As String

    Select Case eMelsecErrStatus
    Case emeRecvTimeout

        strMes$ = "Melsec recv timeout error"
    Case emeRecvLengthErr

        strMes$ = "Melsec recv length error"
    Case emeRecvDataErr

        strMes$ = "Melsec recv data error"
    Case emeRecvDataLengthErr

        strMes$ = "Melsec recv data length error"
    Case emeRecvHeaderErr

        strMes$ = "Melsec recv header error"
    Case emeRecvEndCodeErr

        strMes$ = "Melsec recv endcode error"
    ' === TimeOut時の対策 ===
    Case emeReconnectErr&
        strMes$ = "Melsec socket reconnect error"
    ' === TimeOut時の対策 ===
    Case Else
        ' 異常

        strMes$ = ""
    End Select

    fncMelsecBufferErrMesGet = strMes$
End Function
'----------------------------------------------------------------

' Melsec Ethernet PortStatus
Public Function fncMelsecPortStatusExGet() As Long

    Dim lngRet  As Long

    lngRet& = 0&
    If Not m_typMelsecPort.clsTcpIpComm Is Nothing Then

        lngRet& = m_typMelsecPort.clsTcpIpComm.StatusEx
    End If

    fncMelsecPortStatusExGet = lngRet&
End Function
'----------------------------------------------------------------

' Melsec Ethernet PortErrorStatus
Public Function fncMelsecPortErrMesGet(ByVal lngCode As Long) As String

    Dim strMes  As String

    strMes$ = ""
    If Not m_typMelsecPort.clsTcpIpComm Is Nothing Then

        strMes$ _
            = m_typMelsecPort.clsTcpIpComm.GetStatusMessage$(lngCode&, 0)
    End If

    fncMelsecPortErrMesGet = strMes$
End Function
'----------------------------------------------------------------

' Melsec Ethernet Main Loop
Public Sub subMelsecMainLoop()

    Dim intRet      As Integer
    Dim intSend     As Integer
    Dim strRecv     As String
    Dim strRollBack As String
    Static s_blnDouble  As Boolean

    If s_blnDouble Then Exit Sub

    s_blnDouble = True

    ' === TimeOut時の対策 ===
    If (Not m_typMelsecPort.clsTcpIpComm.SocketConnected()) Then

        '*** Connected状態以外[Recv Stackを破棄]
        strRecv$ = m_typMelsecPort.clsTcpIpComm.TcpIpRead_Free$()
        s_blnDouble = False
        Exit Sub
    End If
    ' === TimeOut時の対策 ===

    ' 受信処理
    With m_typMelsecPort
        strRecv$ = .clsTcpIpComm.TcpIpRead_Free
        Call subRecvDataSet(strRecv$, strRollBack$)
        If Len(strRollBack$) > 0 Then
            strRollBack$ = strRollBack$ & .clsTcpIpComm.TcpIpRead_Free
            Call .clsTcpIpComm.RollBack_TcpIpRead_Free(strRollBack$)
        End If
    End With

    If m_intMelsecSendPoint% _
    <> m_intMelsecStackPoint% Then
        ' 送信待ち Buffer有り

        intSend% = m_intMelsecSendPoint%
        If intSend% > 0 Then
            If m_typMelsecBuffer.typMelsecPort(intSend%).eBufferStatus _
            <> embRecvWait& Then
                If m_typMelsecBuffer.typMelsecPort(intSend%).eBufferStatus <> embErrorCode& Then
                    ' 受信完了
                    intSend% = fncIncNowStackNo%(intSend%)
                Else
                    Call subInitMelsecLibBufferType(m_typMelsecBuffer.typMelsecPort(intSend%))
                End If
            End If
        Else

            intSend% = fncIncNowStackNo%(intSend%)
        End If

        ' 送信処理
        With m_typMelsecBuffer.typMelsecPort(intSend%)
            ' 送信待ちであれば 送信

            If .eBufferStatus = embSendWait& Then
                ' 送信待ち

                intRet% _
                    = m_typMelsecPort.clsTcpIpComm _
                    .TcpIpSend_Free%(.strSendCommand$)
                If intRet% = 0 Then
                    ' 送信成功

                    ' Bufferを受信待ちに移行
                    .eBufferStatus = embRecvWait&
                    .lngRecvTimer& = GetNowTimer&()

                    ' 送信PointerをInc
                    m_intMelsecSendPoint% = intSend%
                End If
            ' === TimeOut時の対策 ===
            ElseIf (.eBufferStatus <> embSendWait&) And (.eBufferStatus <> embRecvWait&) Then
                ' 送信PointerをInc
                m_intMelsecSendPoint% = intSend%
            ' === TimeOut時の対策 ===
            End If
        End With
    End If

    ' Ins. 2005/01/15 by H.Tozawa ***
    s_blnDouble = False
    ' ***
End Sub
'----------------------------------------------------------------

' DynamicAccess追加の為＞＞＞
' Melsec Ethernet DynamicAccess
' Commandの送受信をまとめて行います。
' 通常送信Commandより優先的に処理します。
' 引数   : 通信種別
'        : 通信DeviceType
'        : Address
'        : Byte数
'        : 送信Data
' 戻り値 : 対応No
Public Function fncMelsecDynamicAccess( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal lngAddress As Long, ByVal lngCount As Long, _
    ByVal strCommand As String, _
    ByRef intAgree As Integer, _
    Optional ByVal lngNetworkNo As Long = MDEF_MEI_NETWORK_NO_DEF&, _
    Optional ByVal lngPcNo As Long = MDEF_MEI_PC_NO_DEF&, _
    Optional ByVal lngUnitIoNo As Long = MDEF_MEI_REQUNIT_IO_NO&, _
    Optional ByVal lngUnit As Long = MDEF_MEI_REQUNIT_KYOKU_NO& _
    ) As Boolean

    Dim blnExit         As Boolean
    Dim blnError        As Boolean
    Dim blnRet          As Boolean
    Dim blnRecvRet      As Boolean
    Dim intLp1          As Integer
    Dim intSend         As Integer
    Dim intStack        As Integer
    Dim intBack         As Integer
    Dim intPointer      As Integer
    Dim intInsertNo     As Integer
    Dim typMelsecBuffer As MelsecLibBufferType
    Static lngTime      As Long

    ' 構造体初期化
    Call subInitMelsecLibBufferType(typMelsecBuffer)

    ' 送信Command作成(Sub)
    blnRet = fncMelsecCommandSetSub(eMelsecCommand, eMelsecDevice, _
        lngAddress&, lngCount&, strCommand$, intAgree%, typMelsecBuffer, lngNetworkNo&, lngPcNo&, lngUnitIoNo&, lngUnit&)

    ' 送信Command作成OK
    If blnRet Then
        ' DynamicAccessにて割り込みを行う為
        typMelsecBuffer.blnDynamicAccess = True
        m_intMelsecAgreePoint% = intAgree%  ' 最後対応Noを記憶

        intSend% = m_intMelsecSendPoint%    ' 現在の送信Pointerを取得
        intStack% = m_intMelsecStackPoint%  ' 現在のStackPointerを取得
        intInsertNo% = 0

        With m_typMelsecBuffer
            If intStack% <= 0 _
            Or intSend% = intStack% Then
                ' 後ろに積む
                intInsertNo% = fncIncNowStackNo%(intStack%)

                .typMelsecPort(intInsertNo%) = typMelsecBuffer
                ' StackPointerを更新
                m_intMelsecStackPoint% = intInsertNo%
            Else
                ' 送信待ちデータがある
                intPointer% = intSend%
                ' 送信Pointerの場所は送信済みなので、
                ' 送信Pointer以降のStackの中身を確認する
                For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
                    intPointer% = fncIncNowStackNo%(intPointer%)
                    With .typMelsecPort(intPointer%)
                        ' DynamicAccess以外なら、割り込む
                        If .blnDynamicAccess = False Then
                            intInsertNo% = intPointer%
                            Exit For
                        End If
                    End With
                Next intLp1%

                If intInsertNo% > 0 Then
                    intPointer% = intStack%
                    For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
                        If intPointer% > intInsertNo% Then
                            ' Stackしてあるものを後ろへずらす
                            intBack% = fncIncNowStackNo%(intPointer%)
                            .typMelsecPort(intBack%) = .typMelsecPort(intPointer%)
                            intPointer% = fncBackIncNowStackNo%(intPointer%)
                        ElseIf intPointer% < intInsertNo% Then
                            ' 結局一番後ろ
                            .typMelsecPort(intInsertNo%) = typMelsecBuffer
                            Exit For
                        Else
                            ' 割り込み場所に到達
                            intBack% = fncIncNowStackNo%(intPointer%)
                            .typMelsecPort(intBack%) = .typMelsecPort(intPointer%)
                            ' 割り込み
                            .typMelsecPort(intPointer%) = typMelsecBuffer
                            Exit For
                        End If
                    Next intLp1%
                    ' StackPointerを更新
                    m_intMelsecStackPoint% = fncIncNowStackNo%(intStack%)

                Else
                    ' 割り込む空きが無い
                    blnRet = False
                End If
            End If

            If blnRet Then
                blnExit = False
                lngTime& = GetTickCount&() And &H7FFFFFFF
                Do
                    DoEvents
                    Call subMelsecMainLoop

                    With .typMelsecPort(intInsertNo%)
                        ' 受信完了を監視
                        If fncMelsecRecvStatusGet(.intAgreeNo%, blnError) Then
                            ' 送受信完了
                            blnExit = True
                        Else
                            If blnError = False Then
                                If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= TIMEOUT_MAX_COUNT& Then

                                    For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
                                        Call subInitMelsecLibBufferType( _
                                            m_typMelsecBuffer.typMelsecPort(intLp1%))
                                    Next intLp1%

                                    m_intMelsecSendPoint% = 1
                                    m_intMelsecStackPoint% = 1
                                    m_intMelsecAgreePoint% = 1
                                    blnExit = True

                                    blnRet = False
                                End If
                            Else
                                blnRet = False
                            End If

                        End If

                    End With
                Loop Until (blnExit Or blnError)

            End If
        End With
    End If

    fncMelsecDynamicAccess = blnRet
End Function
'----------------------------------------------------------------

' DynamicAccess追加の為＞＞＞
' Melsec Ethernet DynamicAccess
' Commandの送受信をまとめて行います。
' 通常送信Commandより優先的に処理します。
' 引数   : 通信種別
'        : 通信DeviceType
'        : Address
'        : Byte数
'        : 送信Data
' 戻り値 : 対応No
Public Function fncMelsecDynamicRandomAccess( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal strAddress As String, ByVal lngCount As Long, _
    ByVal strCommand As String, _
    ByRef intAgree As Integer, _
    Optional ByVal lngNetworkNo As Long = MDEF_MEI_NETWORK_NO_DEF&, _
    Optional ByVal lngPcNo As Long = MDEF_MEI_PC_NO_DEF&, _
    Optional ByVal lngUnitIoNo As Long = MDEF_MEI_REQUNIT_IO_NO&, _
    Optional ByVal lngUnit As Long = MDEF_MEI_REQUNIT_KYOKU_NO& _
    ) As Boolean

    Dim blnExit         As Boolean
    Dim blnError        As Boolean
    Dim blnRet          As Boolean
    Dim intLp1          As Integer
    Dim intSend         As Integer
    Dim intStack        As Integer
    Dim intBack         As Integer
    Dim intPointer      As Integer
    Dim intInsertNo     As Integer
    Dim strRecv         As String
    Dim typMelsecBuffer As MelsecLibBufferType
    Static lngTime      As Long

    ' 構造体初期化
    Call subInitMelsecLibBufferType(typMelsecBuffer)

    ' 送信Command作成(Sub)
    blnRet = fncMelsecRandomCommandSetSub(eMelsecCommand, eMelsecDevice, _
        strAddress$, lngCount&, strCommand$, intAgree%, typMelsecBuffer, lngNetworkNo&, lngPcNo&, lngUnitIoNo&, lngUnit&)

    ' 送信Command作成OK
    If blnRet Then
        ' DynamicAccessにて割り込みを行う為
        typMelsecBuffer.blnDynamicAccess = True
        m_intMelsecAgreePoint% = intAgree%  ' 最後対応Noを記憶

        intSend% = m_intMelsecSendPoint%    ' 現在の送信Pointerを取得
        intStack% = m_intMelsecStackPoint%  ' 現在のStackPointerを取得
        intInsertNo% = 0

        With m_typMelsecBuffer
            If intStack% <= 0 _
            Or intSend% = intStack% Then
                ' 後ろに積む
                intInsertNo% = fncIncNowStackNo%(intStack%)

                .typMelsecPort(intInsertNo%) = typMelsecBuffer
                ' StackPointerを更新
                m_intMelsecStackPoint% = intInsertNo%
            Else
                ' 送信待ちデータがある
                intPointer% = intSend%
                ' 送信Pointerの場所は送信済みなので、
                ' 送信Pointer以降のStackの中身を確認する
                For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
                    intPointer% = fncIncNowStackNo%(intPointer%)
                    With .typMelsecPort(intPointer%)
                        ' DynamicAccess以外なら、割り込む
                        If .blnDynamicAccess = False Then
                            intInsertNo% = intPointer%
                            Exit For
                        End If
                    End With
                Next intLp1%

                If intInsertNo% > 0 Then
                    intPointer% = intStack%
                    For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
                        If intPointer% > intInsertNo% Then
                            ' Stackしてあるものを後ろへずらす
                            intBack% = fncIncNowStackNo%(intPointer%)
                            .typMelsecPort(intBack%) = .typMelsecPort(intPointer%)
                            intPointer% = fncBackIncNowStackNo%(intPointer%)
                        ElseIf intPointer% < intInsertNo% Then
                            ' 結局一番後ろ
                            .typMelsecPort(intInsertNo%) = typMelsecBuffer
                            Exit For
                        Else
                            ' 割り込み場所に到達
                            intBack% = fncIncNowStackNo%(intPointer%)
                            .typMelsecPort(intBack%) = .typMelsecPort(intPointer%)
                            ' 割り込み
                            .typMelsecPort(intPointer%) = typMelsecBuffer
                            Exit For
                        End If
                    Next intLp1%
                    ' StackPointerを更新
                    m_intMelsecStackPoint% = fncIncNowStackNo%(intStack%)

                Else
                    ' 割り込む空きが無い
                    blnRet = False
                End If
            End If

            If blnRet Then
                blnExit = False
                lngTime& = GetTickCount&() And &H7FFFFFFF
                Do
                    DoEvents
                    Call subMelsecMainLoop

                    With .typMelsecPort(intInsertNo%)
                        ' 受信完了を監視
                        If fncMelsecRecvStatusGet(.intAgreeNo%, blnError) Then
                            ' 送受信完了
                            blnExit = True

                        Else
                            If blnError = False Then
                                If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= TIMEOUT_MAX_COUNT& Then

                                    For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
                                        Call subInitMelsecLibBufferType( _
                                            m_typMelsecBuffer.typMelsecPort(intLp1%))
                                    Next intLp1%

                                    m_intMelsecSendPoint% = 1
                                    m_intMelsecStackPoint% = 1
                                    m_intMelsecAgreePoint% = 1
                                    blnExit = True

                                    blnRet = False
                                End If
                            Else
                                blnRet = False
                            End If

                        End If
                    End With
                Loop Until (blnExit Or blnError)
            End If
        End With
    End If

    fncMelsecDynamicRandomAccess = blnRet
End Function
'----------------------------------------------------------------

Private Sub subInitMelsecLibBufferType(ByRef typMelsecBuffer As MelsecLibBufferType)

    With typMelsecBuffer

        .eBufferStatus = embNoUse&
        .eErrorStatus = emeNoError&
        .blnDynamicAccess = False
        .intAgreeNo% = 0
        .lngRecvTimer& = 0&
        .strSendHeader$ = ""
        .strSendCommand$ = ""
        .strRecvHeader$ = ""
        .strRecvComp$ = ""
        .strRecvNow$ = ""
        .lngRecvLength& = 0&

    End With
End Sub
'----------------------------------------------------------------

' Melsec通信Header生成
Private Function fncMelsecHeaderMake( _
    ByVal lngNetworkNo As Long, _
    ByVal lngPcNo As Long, _
    ByVal lngUnitIoNo As Long, _
    ByVal lngUnit As Long, _
    ByVal strCommand As String, _
    ByRef strSendHeader As String, _
    ByRef strRecvHeader As String) As String

    Dim lngDataLen      As Long
    Dim strHeader       As String
    Dim strHeaderSub    As String
    Dim strSendData     As String

    lngDataLen& = Len(strCommand$) + 4&

    strHeader$ _
        = Right$("00" & Trim$(Hex$(lngNetworkNo&)), 2) _
        & Right$("00" & Trim$(Hex$(lngPcNo&)), 2) _
        & Right$("0000" & Trim$(Hex$(lngUnitIoNo&)), 4) _
        & Right$("00" & Trim$(Hex$(lngUnit&)), 2)

    strHeaderSub$ _
        = Right$("0000" & Trim$(Hex$(lngDataLen&)), 4) _
        & Format$(MDEF_MEI_RESPONSE_WAIT&, "0000")

    strSendHeader$ = MDEF_MEI_SUBHEAD_SD$ & strHeader$
    strRecvHeader$ = MDEF_MEI_SUBHEAD_RD$ & strHeader$

    strSendData$ = strSendHeader$ & strHeaderSub$ & strCommand$

    fncMelsecHeaderMake$ = strSendData$
End Function
'----------------------------------------------------------------

' Melsec通信Header生成
Public Function fncMelsecDeviceCodeMake( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByRef lngAddress As Long, ByRef lngCount As Long, _
    ByVal strData As String, ByRef strSendData As String) As Boolean

    Dim blnRet      As Boolean
    Dim intLp1      As Integer
    Dim strAddress  As String
    Dim strCount    As String
    Dim strDev      As String

    blnRet _
        = fncMelsecDeviceGet( _
        eMelsecCommand, eMelsecDevice, lngAddress&, lngCount&, strAddress$, strCount$, strDev$)

    Select Case eMelsecCommand
    Case enmcBitRead&
        ' Bit  一括読出(0401-0001)

        strSendData$ = strSendData$ & strDev$ & strAddress$ & strCount$
    Case enmcWordRead&
        ' Word 一括読出(0401-0000)

        strSendData$ = strSendData$ & strDev$ & strAddress$ & strCount$
    Case enmcBitWrite&
        ' Bit  一括書込(1401-0001)

        strSendData$ = strSendData$ & strDev$ & strAddress$ & strCount$ & strData$
    Case enmcWordWrite&
        ' Word 一括書込(1401-0000)

        strSendData$ = strSendData$ & strDev$ & strAddress$ & strCount$ & strData$
    Case enmcWordReadRnd&
        ' Word 複合読出(0403-0000)

        strSendData$ = strSendData$ & strDev$ & strAddress$
        blnRet = True
    Case enmcBitWriteRnd&
        ' Bit  複合書込(1402-0001)

        strSendData$ = strSendData$ & strDev$ & strAddress$ & strData$

    Case enmcWordWriteRnd&
        ' Word 複合書込(1402-0000)

        strSendData$ = strSendData$ & strDev$ & strAddress$ & strData$

    Case enmcWordReadMulti&
        ' Word 複数ブロック一括読出(0406-0000)

        strSendData$ = strSendData$ & strDev$ & strAddress$ & strCount$

    Case enmcWordWriteMulti&
        ' Word 複数ブロック一括書込(1406-0000)

        strSendData$ = strSendData$ & strDev$ & strAddress$ & strCount$ & strData$

    Case Else

    End Select

    fncMelsecDeviceCodeMake = blnRet
End Function
'----------------------------------------------------------------

' Melsec通信Header生成
Private Function fncMelsecCommandMake( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal lngAddress As Long, ByVal lngCount As Long, _
    ByVal strData As String, ByRef strSendData As String) As Boolean

    Dim blnRet      As Boolean
    Dim strCmd      As String
    Dim strAddress  As String
    Dim strCount    As String
    Dim strDev      As String

    blnRet = fncMelsecDeviceGet( _
        eMelsecCommand, eMelsecDevice, lngAddress&, lngCount&, strAddress$, strCount$, strDev$)

    Select Case eMelsecCommand
    Case enmcBitRead&
        ' Bit  一括読出(0401-0001)

        strCmd$ = MDEF_MEI_CMD_READ_BIT$
        strSendData$ = strCmd$ & strDev$ & strAddress$ & strCount$

    Case enmcWordRead&
        ' Word 一括読出(0401-0000)

        strCmd$ = MDEF_MEI_CMD_READ_WORD$
        strSendData$ = strCmd$ & strDev$ & strAddress$ & strCount$

    Case enmcBitWrite&
        ' Bit  一括書込(1401-0001)

        strCmd$ = MDEF_MEI_CMD_WRITE_BIT$
        strSendData$ = strCmd$ & strDev$ & strAddress$ & strCount$ & strData$

    Case enmcWordWrite&
        ' Word 一括書込(1401-0000)

        strCmd$ = MDEF_MEI_CMD_WRITE_WORD$
        strSendData$ = strCmd$ & strDev$ & strAddress$ & strCount$ & strData$

    Case enmcWordReadRnd&
        ' Word 複合読出(0403-0000)

        strCmd$ = MDEF_MEI_CMD_READ_WORD_RANDOM$
        strSendData$ = strCmd$ & strData$

    Case enmcBitWriteRnd&
        ' Bit  複合書込(1402-0001)

        strCmd$ = MDEF_MEI_CMD_WRITE_BIT_RANDOM$
        strSendData$ = strCmd$ & strData$

    Case enmcWordWriteRnd&
        ' Word 複合読出(1402-0000)

        strCmd$ = MDEF_MEI_CMD_WRITE_WORD_RANDOM$
        strSendData$ = strCmd$ & strData$

    Case enmcWordReadMulti&
        ' Bit  複合読出(0406-0001)

        strCmd$ = MDEF_MEI_CMD_READ_WORD_MULTI$
        strSendData$ = strCmd$ & strData$

    Case enmcWordWriteMulti&
        ' Word 複合書込(1406-0000)

        strCmd$ = MDEF_MEI_CMD_WRITE_WORD_MULTI$
        strSendData$ = strCmd$ & strData$

    Case Else

    End Select

    fncMelsecCommandMake = blnRet
End Function
'----------------------------------------------------------------

' Melsec通信Header生成
Private Function fncMelsecRandomCommandMake( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal strAddress As String, ByVal lngCount As Long, _
    ByVal strData As String, ByRef strSendData As String) As Boolean

    Dim blnRet      As Boolean
    Dim Lp1         As Integer
    Dim strAddr     As String
    Dim strCount    As String
    Dim strDev      As String
    Dim strCmd      As String
    Dim strCmmand   As String

    strSendData$ = ""
    strCmmand$ = ""
    For Lp1% = 1 To CInt(lngCount)
        blnRet = fncMelsecDeviceGet( _
                eMelsecCommand, eMelsecDevice, 0&, 1&, strAddr$, strCount$, strDev$)
        If strData$ = "" Then
            strCmmand$ = strDev$ & Mid$(strAddress$, (Lp1% - 1) * 6 + 1, 6)
        Else
            strCmmand$ = strDev$ & Mid$(strAddress$, (Lp1% - 1) * 6 + 1, 6) & Mid$(strData$, (Lp1% - 1) * 4 + 1, 4)
        End If
        strSendData$ = strSendData$ & strCmmand$
    Next Lp1%

    Select Case eMelsecCommand
        Case enmcWordReadRnd&
            ' Word 複合読出(0403-0000)

            strCmd$ = MDEF_MEI_CMD_READ_WORD_RANDOM$
            strSendData$ = strCmd$ & Right$("00" & (lngCount&), 2) & "00" & strSendData$
            blnRet = True

        Case enmcBitWriteRnd& _
            ' Bit  複合書込(1402-0001)

            strCmd$ = MDEF_MEI_CMD_WRITE_BIT_RANDOM$
            strSendData$ = strCmd$ & Right$("00" & (lngCount&), 2) & "00" & strSendData$
            blnRet = True

        Case enmcWordWriteRnd&
            ' Word 複合読出(1402-0000)

            strCmd$ = MDEF_MEI_CMD_WRITE_WORD_RANDOM$
            strSendData$ = strCmd$ & Right$("00" & (lngCount&), 2) & "00" & strSendData$
            blnRet = True

        Case Else
            blnRet = False

    End Select

    fncMelsecRandomCommandMake = blnRet
End Function
'----------------------------------------------------------------

' Melsec通信Device取得
Private Function fncMelsecDeviceGet( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal lngAddress As Long, ByVal lngCount As Long, _
    ByRef strAddress As String, ByRef strCount As String, _
    ByRef strDev As String) As String

    Dim blnRet  As Boolean

    blnRet = True
    Select Case eMelsecDevice
    Case emdDeviceX&
        ' Device X

        strDev$ = MDEF_MEI_DEVICE_X$
        strAddress$ = Right$("000000" & Trim$(Hex$(lngAddress&)), 6&)
        If eMelsecCommand = enmcBitRead Or eMelsecCommand = enmcBitWrite Or eMelsecCommand = enmcBitWriteRnd Then
            strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
        Else
            If lngCount& Mod 16 = 0 Then
                strCount$ = Right$("0000" & Trim$(Hex$(lngCount& \ 16)), 4&)
            Else
                strCount$ = Right$("0000" & Trim$(Hex$((lngCount& \ 16) + 1)), 4&)
            End If
        End If
    Case emdDeviceY&
        ' Device Y

        strDev$ = MDEF_MEI_DEVICE_Y$
        strAddress$ = Right$("000000" & Trim$(Hex$(lngAddress&)), 6&)
        If eMelsecCommand = enmcBitRead Or eMelsecCommand = enmcBitWrite Or eMelsecCommand = enmcBitWriteRnd Then
            strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
        Else
            If lngCount& Mod 16 = 0 Then
                strCount$ = Right$("0000" & Trim$(Hex$(lngCount& \ 16)), 4&)
            Else
                strCount$ = Right$("0000" & Trim$(Hex$((lngCount& \ 16) + 1)), 4&)
            End If
        End If
    Case emdDeviceM&
        ' Device M

        strDev$ = MDEF_MEI_DEVICE_M$
        strAddress$ = Format$(lngAddress&, "000000")
        If eMelsecCommand = enmcBitRead Or eMelsecCommand = enmcBitWrite Or eMelsecCommand = enmcBitWriteRnd Then
            strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
        Else
            If lngCount& Mod 16 = 0 Then
                strCount$ = Right$("0000" & Trim$(Hex$(lngCount& \ 16)), 4&)
            Else
                strCount$ = Right$("0000" & Trim$(Hex$((lngCount& \ 16) + 1)), 4&)
            End If
        End If
    Case emdDeviceL&
        ' Device L

        strDev$ = MDEF_MEI_DEVICE_L$
        strAddress$ = Format$(lngAddress&, "000000")
        If eMelsecCommand = enmcBitRead Or eMelsecCommand = enmcBitWrite Or eMelsecCommand = enmcBitWriteRnd Then
            strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
        Else
            If lngCount& Mod 16 = 0 Then
                strCount$ = Right$("0000" & Trim$(Hex$(lngCount& \ 16)), 4&)
            Else
                strCount$ = Right$("0000" & Trim$(Hex$((lngCount& \ 16) + 1)), 4&)
            End If
        End If
    Case emdDeviceS&
        ' Device S

        strDev$ = MDEF_MEI_DEVICE_S$
        strAddress$ = Format$(lngAddress&, "000000")
        If eMelsecCommand = enmcBitRead Or eMelsecCommand = enmcBitWrite Or eMelsecCommand = enmcBitWriteRnd Then
            strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
        Else
            If lngCount& Mod 16 = 0 Then
                strCount$ = Right$("0000" & Trim$(Hex$(lngCount& \ 16)), 4&)
            Else
                strCount$ = Right$("0000" & Trim$(Hex$((lngCount& \ 16) + 1)), 4&)
            End If
        End If
    Case emdDeviceB&
        ' Device B

        strDev$ = MDEF_MEI_DEVICE_B$
        strAddress$ = Right$("000000" & Trim$(Hex$(lngAddress&)), 6&)
        If eMelsecCommand = enmcBitRead Or eMelsecCommand = enmcBitWrite Or eMelsecCommand = enmcBitWriteRnd Then
            strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
        Else
            If lngCount& Mod 16 = 0 Then
                strCount$ = Right$("0000" & Trim$(Hex$(lngCount& \ 16)), 4&)
            Else
                strCount$ = Right$("0000" & Trim$(Hex$((lngCount& \ 16) + 1)), 4&)
            End If
        End If
    Case emdDeviceF&
        ' Device F

        strDev$ = MDEF_MEI_DEVICE_F$
        strAddress$ = Format$(lngAddress&, "000000")
        strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
    Case emdDeviceD&
        ' Device D

        strDev$ = MDEF_MEI_DEVICE_D$
        strAddress$ = Format$(lngAddress&, "000000")
        strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
    Case emdDeviceW&
        ' Device W

        strDev$ = MDEF_MEI_DEVICE_W$
        strAddress$ = Right$("000000" & Trim$(Hex$(lngAddress&)), 6&)
        strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
    Case emdDeviceR&
        ' Device R

        strDev$ = MDEF_MEI_DEVICE_R$
        strAddress$ = Format$(lngAddress&, "000000")
        strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
    Case emdDeviceZR&
        ' Device ZR

        strDev$ = MDEF_MEI_DEVICE_ZR$
        strAddress$ = Right$("000000" & Trim$(Hex$(lngAddress&)), 6&)
        strCount$ = Right$("0000" & Trim$(Hex$(lngCount&)), 4&)
    Case Else
        ' 異常

        blnRet = False
    End Select

    fncMelsecDeviceGet = blnRet
End Function
'----------------------------------------------------------------

' BufferのInc
Private Function fncIncNowStackNo(ByVal intCounter As Integer) As Integer

    Dim intIncCount As Integer

    intIncCount% = intCounter% + 1
    If intIncCount% > MDEF_MEI_COMM_BUFFER_MAX% Then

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
        intIncCount% = MDEF_MEI_COMM_BUFFER_MAX%
    End If

    fncBackIncNowStackNo% = intIncCount%
End Function
'----------------------------------------------------------------

' 受信Buffer制御処理
Private Sub subRecvDataSet(ByVal strRecv As String, ByRef strRollBackData As String)

    Dim blnRecvComp     As Boolean
    Dim blnErrCheck     As Boolean
    Dim blnRecvCheck    As Boolean
    Dim intRet          As Integer
    Dim intNowPoint     As Integer
    Dim strLogPass      As String
    Dim strSendData     As String
    Dim strRecvData     As String
    Dim strErrorMes     As String
    Dim typMelsecBuffer As MelsecLibBufferType

    Call subInitMelsecLibBufferType(typMelsecBuffer)

    intNowPoint% = m_intMelsecSendPoint%
    If intNowPoint% > 0 Then
        typMelsecBuffer _
            = m_typMelsecBuffer.typMelsecPort(intNowPoint%)

        ' 受信完了確認
        Call subRecvHeaderCheck( _
            strRecv$, strRecvData$, _
            blnRecvComp, blnErrCheck, typMelsecBuffer, strRollBackData)
    Else
        ' 受信待ちで無いTimingで受信

        If Len(strRecv) > 0 Then

            blnErrCheck = True
            Call subInitMelsecLibBufferType(typMelsecBuffer)
        End If
    End If

    ' 異常Log
    If blnErrCheck Then

        strLogPass$ = Trim$(m_typMelsecPort.strLogFolder$)
        If Len(strLogPass$) > 0 Then
            ' Log有効

            strSendData$ = ""
            If typMelsecBuffer.eBufferStatus = embErrorCode Then

                strErrorMes$ = fncMelsecBufferErrMesGet(typMelsecBuffer.eErrorStatus)
                strSendData$ = typMelsecBuffer.strSendCommand$
            Else

                strErrorMes$ = "No stack data!"
                strSendData$ = ""
            End If
            Call subWriteMelsecErrorLog( _
                m_typMelsecPort.strPortName$, strLogPass$, _
                m_strLastLogFile$, strErrorMes$, _
                strSendData$, strRecv$)
            ' === TimeOut時の対策 ===
            If blnRecvComp Then
                If (typMelsecBuffer.eBufferStatus = embErrorCode&) _
                And (typMelsecBuffer.eErrorStatus = emeRecvTimeout&) Then
                    intRet% = m_typMelsecPort.clsTcpIpComm.CloseTcpIp%()
                    Call subBufferReconnectErrorSet( _
                        intNowPoint%, m_strLastLogFile$, _
                        m_typMelsecPort, m_typMelsecBuffer.typMelsecPort())
                End If
            End If
            ' === TimeOut時の対策 ===
        End If
    End If

    If intNowPoint% > 0 Then
        m_typMelsecBuffer.typMelsecPort(intNowPoint%) _
            = typMelsecBuffer
    End If
End Sub
'----------------------------------------------------------------

' 受信Dataの確認
Private Sub subRecvHeaderCheck( _
    ByVal strNowRecv As String, _
    ByRef strRecvData As String, _
    ByRef blnRecvComp As Boolean, ByRef blnErrCheck As Boolean, _
    ByRef typMelsecBuffer As MelsecLibBufferType, _
    ByRef strRollBackData As String)

    Dim lngLength       As Long
    Dim lngDataLength   As Long
    Dim lngRecvLength   As Long
    Dim strHeader       As String
    Dim strLength       As String
    Dim strEndCode      As String
    Dim strRecv         As String

    blnRecvComp = False
    blnErrCheck = False
    If typMelsecBuffer.eBufferStatus = embRecvWait Then
        ' 受信待ち Buffer

        If HexCheck%(strNowRecv$) = 1 Then

            strRecv$ = typMelsecBuffer.strRecvNow$ & strNowRecv$
            typMelsecBuffer.strRecvNow$ = strRecv$

            If Len(strRecv$) >= MDEF_MEI_HEADER_BYTE% Then
                ' 受信文字列長 正常

                strHeader$ = Left$(strRecv$, (MDEF_MEI_LENGTH_POINT% - 1))
                strLength$ = Mid$(strRecv$, MDEF_MEI_LENGTH_POINT%, 4&)
                strEndCode$ = Mid$(strRecv$, MDEF_MEI_ENDCODE_POINT%, 4&)
                strRecvData$ = Mid$(strRecv$, (MDEF_MEI_ENDCODE_POINT% + 4&))

                lngLength& = CLng("&h" & strLength$)
                lngDataLength& = Len(strRecvData$)
                lngRecvLength& = lngDataLength& + 4&

                If typMelsecBuffer.strRecvHeader$ = strHeader$ Then
                    ' Header Data 照合OK

                    If lngLength& = lngRecvLength& Then
                        ' 受信完了

                        If strEndCode$ <> "0000" Then
                            ' 終了Code 異常

                            ' 異常 Code Set
                            blnErrCheck = True
                            typMelsecBuffer.eBufferStatus = embErrorCode&
                            typMelsecBuffer.eErrorStatus = emeRecvEndCodeErr&
                        Else
                            ' 終了Code 正常

                            ' 受信Length
                            blnRecvComp = True
                            typMelsecBuffer.strRecvComp$ = strRecvData$
                            typMelsecBuffer.eBufferStatus = embRecvComp&
                            typMelsecBuffer.eErrorStatus = emeNoError&
                        End If
                    ElseIf lngLength& < lngRecvLength& Then
                        ' 受信 Length Over異常

                        ' Data をRollBackする
                        strRollBackData$ = Mid$(strRecvData$, lngLength& - 3)

                        ' 受信Length
                        blnRecvComp = True
                        typMelsecBuffer.strRecvHeader$ = strHeader$
                        typMelsecBuffer.strRecvComp$ = Left$(strRecvData$, lngLength& - 4)
                        typMelsecBuffer.eBufferStatus = embRecvComp&
                        typMelsecBuffer.eErrorStatus = emeNoError&

                    Else

                        ' *** 受信中
                    End If
                Else
                    ' Header Data照合異常

                    ' 異常 Code Set
                    blnErrCheck = True
                    typMelsecBuffer.eBufferStatus = embErrorCode&
                    typMelsecBuffer.eErrorStatus = emeRecvHeaderErr&
                End If
            Else
                ' 受信文字 未受信

                ' *** 受信中
            End If
        Else
            If Len(strNowRecv$) > 0 Then
                ' 受信文字Data文字 異常

                ' 異常 Code Set
                blnErrCheck = True
                typMelsecBuffer.eBufferStatus = embErrorCode&
                typMelsecBuffer.eErrorStatus = emeRecvDataErr&
            Else

                ' *** 受信中
            End If
        End If

        If (Not blnErrCheck) And (Not blnRecvComp) Then
            ' 受信完了 & 受信異常無し(受信中と判定する)

            If CheckWaitTimer%( _
            typMelsecBuffer.lngRecvTimer&, MDEF_MEI_COMM_RECV_TIMEOUT%) <> 0 Then
                ' 受信TimeOut

                blnErrCheck = True
                typMelsecBuffer.eBufferStatus = embErrorCode&
                typMelsecBuffer.eErrorStatus = emeRecvTimeout&
            Else
                ' 受信待ち

                ' *** 受信待ち(Timeout もしくは 受信完了待ち)
            End If
        End If

    ElseIf typMelsecBuffer.eBufferStatus = embErrorCode& Then
        blnErrCheck = True
        
    Else
        If Len(strNowRecv$) > 0 Then
            ' 受信待ちで無い(Timing Error)

            blnErrCheck = True
        End If
    End If

    blnRecvComp = (blnRecvComp Or blnErrCheck)
End Sub
'----------------------------------------------------------------

' === TimeOut時の対策 ===
' 未接続時は、送信待ちBuffer、受信待ちBufferを全て接続異常にする。
Private Sub subBufferReconnectErrorSet(ByVal intMelsecSendPoint As Integer, _
                                       ByVal strLastLogFile As String, _
                                       ByRef typMelsecPort As MelsecLibPortType, _
                                       ByRef typMelsecBuffer() As MelsecLibBufferType)

    Dim intLp1          As Integer
    Dim strLogPass      As String
    Dim strSendData     As String
    Dim strErrorMes     As String

    For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
        If intMelsecSendPoint% <> intLp1% Then
            With typMelsecBuffer(intLp1%)
                If (.eBufferStatus = embSendWait&) Or _
                   (.eBufferStatus = embRecvWait&) Then
                    .eBufferStatus = embErrorCode&
                    .eErrorStatus = emeReconnectErr&
                    strLogPass$ = Trim$(typMelsecPort.strLogFolder$)
                    If Len(strLogPass$) > 0 Then
                        ' Log有効
                        strErrorMes$ = fncMelsecBufferErrMesGet$(emeReconnectErr&)
                        strSendData$ = .strSendCommand$
                        Call subWriteMelsecErrorLog(typMelsecPort.strPortName$, _
                                                    strLogPass$, _
                                                    strLastLogFile$, _
                                                    strErrorMes$, _
                                                    strSendData$, "")
                    End If
                End If
            End With
        End If
    Next intLp1%
End Sub
'----------------------------------------------------------------
' === TimeOut時の対策 ===

' Error Log Save
Private Sub subWriteMelsecErrorLog( _
    ByVal strPortName As String, _
    ByVal strPathName As String, ByRef strLastLogFile As String, _
    ByVal strErrorMes As String, _
    ByVal strSendData As String, ByVal strRecvData As String)

    Dim intFileNumber   As Integer
    Dim strFile         As String
    Dim strFilename     As String
    Dim strDate         As String
    Dim strTime         As String
    Dim strDateNo       As String
    Dim strWriteData    As String

    Err.Clear: On Error Resume Next

    strDate$ = Format$(Date$, "yyyy-mm-dd") ' 現在の日付
    strTime$ = Format$(Time$, "hh:nn:ss")   ' 現在の時間
    strDateNo$ = Right$(strDate$, 2)        ' 現在のFile番号

    strFile$ _
        = MDEF_MEI_LOG_FILE$ _
        & strPortName$ & "_" & strDateNo$ & ".log"
    strFilename$ = strPathName$ & strFile$  ' 現在のLogFile名

    ' 保存FileをCheckし，日付が変わっていれば過去の同一Fileを消去する。(送信用)
    If Len(strLastLogFile$) > 0 And strFilename$ <> strLastLogFile$ Then
        If Dir$(strFilename$, vbNormal) = strFile$ Then
            ' 既にFileが存在する。

            Kill (strFilename$)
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
    Open strFilename$ For Append As #intFileNumber%

        Print #intFileNumber%, strWriteData$

    Close #intFileNumber%

    strLastLogFile$ = strFilename$
End Sub
'----------------------------------------------------------------------------

' === TimeOut時の対策 ===
Public Function fncReMelsecCommandSet(ByVal P_intRetryStackNo As Integer, _
                                      ByVal P_strSendHeader As String, _
                                      ByVal P_strRecvHeader As String, _
                                      ByVal P_strSendCommand As String) As Boolean
    Dim intPoint        As Integer
    '*** --------------------------------------------------------------- ***
    '*** m_intMelsecStackPoint%がm_intMelsecSendPoint%に追いつくのを防止 ***
    '*** --------------------------------------------------------------- ***
    If m_intMelsecSendPoint > m_intMelsecStackPoint% Then
        If (m_intMelsecSendPoint - 1) = m_intMelsecStackPoint% Then
            fncReMelsecCommandSet = False
            Exit Function
        End If
    Else
        If (m_intMelsecSendPoint% <= 1) _
        And (m_intMelsecStackPoint% = MDEF_MEI_COMM_BUFFER_MAX%) Then
            fncReMelsecCommandSet = False
            Exit Function
        End If
    End If

    '*** ------------------------------ ***
    '*** 現在のスタック最新ポインタ取得 ***
    '*** ------------------------------ ***
    intPoint% = fncIncNowStackNo%(m_intMelsecStackPoint%)
    '*** -------- ***
    '*** 再セット ***
    '*** -------- ***
    Call subInitMelsecLibBufferType(m_typMelsecBuffer.typMelsecPort(intPoint%))
    m_typMelsecBuffer.typMelsecPort(intPoint%).eBufferStatus = embSendWait&

    m_typMelsecBuffer.typMelsecPort(intPoint%).strSendHeader$ = P_strSendHeader$
    m_typMelsecBuffer.typMelsecPort(intPoint%).strRecvHeader$ = P_strRecvHeader$
    m_typMelsecBuffer.typMelsecPort(intPoint%).strSendCommand$ = P_strSendCommand$
    '*** ------------------------------ ***
    '*** 現在のスタック最新ポインタ更新 ***
    '*** ------------------------------ ***
    m_intMelsecStackPoint% = intPoint%

    fncReMelsecCommandSet = True
End Function
'----------------------------------------------------------------------------
' === TimeOut時の対策 ===

Private Sub m_timMelsecTimer_Timer()

    m_timMelsecTimer.Enabled = False

    Call subMelsecMainLoop

    m_timMelsecTimer.Enabled = True

End Sub
'----------------------------------------------------------------------------

' 送信Command作成(Sub)
' Stackに積む為のCommandDataを作成します。
' 引数   : 通信種別
'        : 通信DeviceType
'        : Address
'        : Byte数
'        : 送信Data
' 戻り値 : 対応No
'        : 送信CommandData(MelsecLibBufferType)
Private Function fncMelsecCommandSetSub( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal lngAddress As Long, ByVal lngCount As Long, _
    ByVal strCommand As String, _
    ByRef intAgree As Integer, _
    ByRef typMelsecBuffer As MelsecLibBufferType, _
    Optional ByVal lngNetworkNo As Long = MDEF_MEI_NETWORK_NO_DEF&, _
    Optional ByVal lngPcNo As Long = MDEF_MEI_PC_NO_DEF&, _
    Optional ByVal lngUnitIoNo As Long = MDEF_MEI_REQUNIT_IO_NO&, _
    Optional ByVal lngUnit As Long = MDEF_MEI_REQUNIT_KYOKU_NO& _
    ) As Boolean

    Dim blnRet          As Boolean
    Dim strHeader       As String
    Dim strSendHeader   As String
    Dim strRecvHeader   As String
    Dim strCommandMake  As String

    If typMelsecBuffer.eBufferStatus = embNoUse Then
        ' Command生成
        blnRet _
            = fncMelsecCommandMake( _
            eMelsecCommand, eMelsecDevice, lngAddress&, lngCount&, _
            strCommand$, strCommandMake$)

        If blnRet Then
            ' Command生成 OK

            strHeader$ _
                = fncMelsecHeaderMake( _
                lngNetworkNo&, lngPcNo&, lngUnitIoNo&, lngUnit&, _
                strCommandMake$, strSendHeader$, strRecvHeader$)

            With typMelsecBuffer
                .eBufferStatus = embSendWait&
                .strSendHeader$ = strSendHeader$
                .strRecvHeader$ = strRecvHeader$

                .strSendCommand$ = strHeader$

                ' 対応Noを取得する。
                intAgree% = fncGetNewAgreePoint%
                If intAgree% > 0 Then
                    ' 対応NoをSet
                    .intAgreeNo% = intAgree%
                Else
                    ' 空きNoが無い→処理不可
                    blnRet = False
                End If
            End With
        End If
    End If

    fncMelsecCommandSetSub = blnRet
End Function
'----------------------------------------------------------------

' 送信Command作成(Sub)
' Stackに積む為のCommandDataを作成します。
' 引数   : 通信種別
'        : 通信DeviceType
'        : Address
'        : Byte数
'        : 送信Data
' 戻り値 : 対応No
'        : 送信CommandData(MelsecLibBufferType)
Private Function fncMelsecRandomCommandSetSub( _
    ByVal eMelsecCommand As enumMelsecCommand, _
    ByVal eMelsecDevice As enumMelsecDevice, _
    ByVal strAddress As String, ByVal lngCount As Long, _
    ByVal strCommand As String, _
    ByRef intAgree As Integer, _
    ByRef typMelsecBuffer As MelsecLibBufferType, _
    Optional ByVal lngNetworkNo As Long = MDEF_MEI_NETWORK_NO_DEF&, _
    Optional ByVal lngPcNo As Long = MDEF_MEI_PC_NO_DEF&, _
    Optional ByVal lngUnitIoNo As Long = MDEF_MEI_REQUNIT_IO_NO&, _
    Optional ByVal lngUnit As Long = MDEF_MEI_REQUNIT_KYOKU_NO& _
    ) As Boolean

    Dim blnRet          As Boolean
    Dim strHeader       As String
    Dim strSendHeader   As String
    Dim strRecvHeader   As String
    Dim strCommandMake  As String

    If typMelsecBuffer.eBufferStatus = embNoUse Then
        ' Command生成
        blnRet _
            = fncMelsecRandomCommandMake( _
            eMelsecCommand, eMelsecDevice, strAddress$, lngCount&, _
            strCommand$, strCommandMake$)

        If blnRet Then
            ' Command生成 OK

            strHeader$ _
                = fncMelsecHeaderMake( _
                lngNetworkNo&, lngPcNo&, lngUnitIoNo&, lngUnit&, _
                strCommandMake$, strSendHeader$, strRecvHeader$)

            With typMelsecBuffer
                .eBufferStatus = embSendWait&
                .strSendHeader$ = strSendHeader$
                .strRecvHeader$ = strRecvHeader$

                .strSendCommand$ = strHeader$

                ' 対応Noを取得する。
                intAgree% = fncGetNewAgreePoint%
                If intAgree% > 0 Then
                    ' 対応NoをSet
                    .intAgreeNo% = intAgree%
                Else
                    ' 空きNoが無い→処理不可
                    blnRet = False
                End If
            End With
        End If
    End If

    fncMelsecRandomCommandSetSub = blnRet
End Function
'----------------------------------------------------------------

' 空き対応Noを取得する
' 戻り値 : 対応No
Private Function fncGetNewAgreePoint() As Integer
    Dim blnSame         As Boolean
    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intPoint        As Integer
    Dim intAgree        As Integer

    blnSame = True
    intAgree% = 1

    ' 現在の対応No以降から先に検索する。
    intPoint% = m_intMelsecAgreePoint%
    For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
        If blnSame Then
            blnSame = False
            intPoint% = fncIncNowStackNo%(intPoint%)
            For intLp2% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
                With m_typMelsecBuffer.typMelsecPort(intLp2%)
                    If .intAgreeNo% = intPoint% Then
                        ' 同じ対応Noがあれば次を探す
                        blnSame = True
                        Exit For
                    End If
                End With
            Next intLp2%
        Else
            ' 空きNoを発見
            intAgree% = intPoint%
            Exit For
        End If
    Next intLp1%

    fncGetNewAgreePoint% = intAgree%
End Function
'----------------------------------------------------------------

' 対応Noから配列の番号を取得する
' 引数   : 対応No
' 戻り値 : 送信コマンドスタックの配列番号
Private Function fncGetStackNo(ByVal intAgree As Integer) As Integer
    Dim intLp1          As Integer
    Dim intStackNo      As Integer

    intStackNo% = 0
    For intLp1% = 1 To MDEF_MEI_COMM_BUFFER_MAX%
        With m_typMelsecBuffer.typMelsecPort(intLp1%)
        If intAgree% = .intAgreeNo% Then
            ' 配列No一致
            intStackNo% = intLp1%
            Exit For
        End If
        End With
    Next intLp1%

    fncGetStackNo% = intStackNo%
End Function
'----------------------------------------------------------------

