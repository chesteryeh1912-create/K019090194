VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LaserEthernetClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           LaserEthernetClass   LaserEthernet.cls
'
'           Laser Ethernet Interface Class
'
'
'                               First Revision  2008/12/01
'
' =============================================================================
Option Explicit

'================================================================
'   定数宣言
'================================================================
Private Const MDEF_MEI_COMM_SEND_TIMEOUT As Integer = 10    ' 送信TimeOut(*.* sec)
Private Const MDEF_MEI_COMM_RECV_TIMEOUT As Integer = 50    ' 受信TimeOut(*.* sec)   billy 20-->50
Private Const MDEF_MEI_COMM_RECV_TIMEOUT2   As Integer = 3000   '600 ' 受信TimeOut(*.* sec) ﾚｰｻﾞﾊﾟﾜｰ測定用
Private Const MDEF_MEI_LOG_FILE As String = "LASERLOG"      ' Laser通信LogFile名

'================================================================
'   enum宣言
'================================================================
Public Enum enumLaserErrorStatus

    emeNoError& = 0&                                        ' Error状態
    emeSendTimeout&                                         ' 送信 Timeout
    emeSendError&                                           ' 送信 異常
    emeRecvTimeout&                                         ' 受信 Timeout
End Enum

'================================================================
'   構造体宣言
'================================================================
' 内部で使用しているPortを司る構造体
Private Type LaserLibPortType

    lngSocketPort               As Long                     ' Port番号
    strPortName                 As String                   ' Port名
    strLogFolder                As String                   ' 異常Log保存Folder
    strIpAddress                As String                   ' IP Address
    clsTcpIpComm                As TcpIpCommClass           ' 通信Class
End Type

'================================================================
'   変数宣言
'================================================================
Private m_typLaserPort          As LaserLibPortType         '
Private m_strLastLogFile        As String                   '


' Laser Ethernet通信 初期化
Public Function fncLaserInitialize( _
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
    m_strLastLogFile$ = ""

    With m_typLaserPort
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

    fncLaserInitialize = blnRet
End Function
'----------------------------------------------------------------

' Laser Ethernet通信 開放
Public Sub subLaserTerminate()

    Dim intRet  As Integer

    ' 開放！
    With m_typLaserPort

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
End Sub
'----------------------------------------------------------------

' Laser Ethernet通信 送信
Public Function fncLaserSend(strSendCommand As String) As Integer

    Dim intRet      As Integer
    Dim WaitTime    As Long


    strSendCommand = strSendCommand & vbCrLf  ''' martin 20170610

    WaitTime& = GetNowTimer&()
    Do While (Not m_typLaserPort.clsTcpIpComm.SocketConnected())
        '*** Connected状態以外
        If CheckWaitTimer%(WaitTime&, MDEF_MEI_COMM_SEND_TIMEOUT%) > 0 Then
            ' 送信TimeOut
            fncLaserSend% = emeSendTimeout
            Exit Function
        End If
        DoEvents
    Loop
    ' 送信処理
    intRet% = m_typLaserPort.clsTcpIpComm.TcpIpSend_Free%(strSendCommand$)
    If intRet% = 0 Then
        ' 送信成功
        fncLaserSend% = emeNoError
    Else
        fncLaserSend% = emeSendError
    End If
End Function
'----------------------------------------------------------------

' Laser Ethernet通信 受信
Public Function fncLaserRecv(ByRef strRecv As String) As Integer

    Dim intRet      As Integer
    Dim WaitTime    As Long

    strRecv$ = ""
    WaitTime& = GetNowTimer&()
    Do While (1)
        ' 受信処理
        strRecv$ = m_typLaserPort.clsTcpIpComm.TcpIpRead_Free
        If Len(strRecv$) = 0 Then
            If CheckWaitTimer%(WaitTime&, MDEF_MEI_COMM_RECV_TIMEOUT%) > 0 Then
                ' 受信TimeOut
                fncLaserRecv% = emeRecvTimeout
                Exit Function
            End If
            DoEvents
        Else
            Exit Do
        End If
    Loop
    fncLaserRecv = emeNoError
End Function
'----------------------------------------------------------------

' Laser Ethernet通信 受信２
Public Function fncLaserRecv2(ByVal plngTime As Long, ByRef strRecv As String) As Boolean

    Dim blnRet      As Boolean
    Dim WaitTime    As Long

    strRecv$ = ""
    blnRet = False
    ' 受信処理
    strRecv$ = m_typLaserPort.clsTcpIpComm.TcpIpRead_Free
    If Len(strRecv$) = 0 Then
        If CheckWaitTimer%(plngTime&, MDEF_MEI_COMM_RECV_TIMEOUT2%) > 0 Then
            ' 受信TimeOut
            fncLaserRecv2 = False
            Exit Function
        End If
    End If
    fncLaserRecv2 = True

End Function
'----------------------------------------------------------------

' Laser Ethernet通信 送受信
Public Function fncLaserSendRecv(strSend As String) As Boolean

    Dim blnRet          As Boolean
    Dim intRet          As Integer
    Dim strRecv         As String
    Dim strRecvData     As String
    Dim strErrorMes     As String

    blnRet = False
    strRecvData$ = ""
    
    
    strSend = strSend & vbCrLf      ''' martin 20170610
    
    
    ' 送信処理
    intRet% = fncLaserSend(strSend$)
'    Call WriteTxt2("Laser 7=" & strSend$ & "    " & CStr(intRet%))
    If intRet% = emeNoError Then
        ' 受信処理
        intRet% = fncLaserRecv(strRecv$)
'        Call WriteTxt2(strRecv$)
        If intRet% = emeNoError Then
            ' 受信完了確認
            If strRecv$ = ("AK" & Chr$(13) & Chr$(10)) Then
                strRecvData$ = "AK"
                strErrorMes$ = "ACK Recv"
                blnRet = True
'                 Call WriteTxt2("Laser 8=" & "ACK Recv")
            ElseIf strRecv$ = ("NK" & Chr$(13) & Chr$(10)) Then
                strRecvData$ = "NK"
                strErrorMes$ = "NAK Recv"
'                 Call WriteTxt2("Laser 9=" & "NAK Recv")
            Else
                strRecvData$ = strRecv$
                strErrorMes$ = "RecvError"
'                Call WriteTxt2("Laser 10=" & strRecv$)
            End If
        ElseIf intRet% = emeRecvTimeout Then
            strErrorMes$ = "RecvTimeout"
'            Call WriteTxt2("Laser 11=" & "RecvTimeout")
        Else
            strErrorMes$ = "RecvError"
'            Call WriteTxt2("Laser 12=" & "RecvTimeout")
        End If
    ElseIf intRet% = emeSendTimeout Then
        strErrorMes$ = "SendTimeout"
'        Call WriteTxt2("Laser 13=" & "SendTimeout")
    Else
        strErrorMes$ = "SendError"
'        Call WriteTxt2("Laser 14=" & "SendError")
    End If
    Call subWriteLaserErrorLog( _
        m_typLaserPort.strPortName$, m_typLaserPort.strLogFolder$, _
        m_strLastLogFile$, strErrorMes$, strSend$, strRecvData$)
    fncLaserSendRecv = blnRet
End Function
'----------------------------------------------------------------

' Laser Ethernet通信 送受信
Public Function fncLaserSendRecv2(strSend As String, strRecv As String) As Boolean

    Dim blnRet          As Boolean
    Dim intRet          As Integer
    Dim strRecvData     As String
    Dim strErrorMes     As String

    blnRet = False
    strRecv$ = ""
    strRecvData$ = ""
    
    strSend = strSend & vbCrLf              ''' martin 20170610
    
    
    ' 送信処理
    intRet% = fncLaserSend(strSend$)
    If intRet% = emeNoError Then
        ' 受信処理
        intRet% = fncLaserRecv(strRecv$)
'        Call WriteTxt2(strRecv$)
        If intRet% = emeNoError Then
            strRecvData$ = strRecv$
            strErrorMes$ = "RecvData"
            blnRet = True
        ElseIf intRet% = emeRecvTimeout Then
            strErrorMes$ = "RecvTimeout"
        Else
            strErrorMes$ = "RecvError"
        End If
    ElseIf intRet% = emeSendTimeout Then
        strErrorMes$ = "SendTimeout"
    Else
        strErrorMes$ = "SendError"
    End If
    Call subWriteLaserErrorLog( _
        m_typLaserPort.strPortName$, m_typLaserPort.strLogFolder$, _
        m_strLastLogFile$, strErrorMes$, strSend$, strRecvData$)
    fncLaserSendRecv2 = blnRet
End Function
'----------------------------------------------------------------

' Laser Ethernet通信 受信データクリア
Public Sub subLaserRecvClear()

    Dim strRecv     As String

    Do While (1)
        ' 受信処理
        strRecv$ = m_typLaserPort.clsTcpIpComm.TcpIpRead_Free
        If Len(strRecv$) = 0 Then
            Exit Do
        End If
    Loop
End Sub
'----------------------------------------------------------------

' Lot Command生成
Public Function fncLotCommandMake(ByVal strLaserFile As String) As String

    Dim strCmd      As String

    strCmd$ = "LOT;;" & strLaserFile$

    fncLotCommandMake = strCmd$
End Function
'----------------------------------------------------------------



''' martin
' Lot2 Command生成
Public Function fncLot2CommandMake(ByVal strLaserFile As String) As String

    Dim strCmd      As String
    
    If UCase(Right(Trim(strLaserFile), 4)) <> ".VLM" Then strLaserFile = Trim(strLaserFile) & ".VLM"

    strCmd$ = "LOT2;1;" & strLaserFile$

    fncLot2CommandMake = strCmd$
End Function
'----------------------------------------------------------------






' SETQPSET Command生成
Public Function fncSETQPSETCommandMake(ByVal strCurrent As String, ByVal strSpeed As String, ByVal strFrequency As String) As String
    Dim strCmd      As String

    strCmd$ = "SETQPSET;LP01;LOCAL;" & strCurrent$ & ";" & strFrequency$ & ";" & strSpeed$ & ";N"

    fncSETQPSETCommandMake = strCmd$
End Function
'----------------------------------------------------------------

' Status Command生成
Public Function fncStatusCommandMake(ByVal strSVID As String, Optional ByVal blnStatusList As Boolean = False) As String

    Dim strCmd      As String
    
    If blnStatusList Then
        strCmd$ = "STATUSLIST;"
    Else
        strCmd$ = "STATUS;"
    End If
    strCmd$ = strCmd$ & strSVID$
    
    fncStatusCommandMake = strCmd$
End Function
'----------------------------------------------------------------

' PWCHECK Command生成
Public Function fncPwcheckCommandMake(ByVal pstrCmd As String) As String

    Dim strCmd      As String

    strCmd$ = "PWCHECK;" & pstrCmd
    fncPwcheckCommandMake = strCmd$

End Function
'----------------------------------------------------------------

' Error Log Save
Private Sub subWriteLaserErrorLog( _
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

    ' Log無効
    If Len(strPathName$) = 0 Then Exit Sub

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

