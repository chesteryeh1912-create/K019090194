VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EthernetCommClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           EthernetCommClass   EthernetComm.cls
'
'           Ethernet Comm Class
'
'
'                               First Revision  2013/01/17 H.Imano
'
' =============================================================================
Option Explicit

'================================================================
'   定数宣言
'================================================================
Private Const MDEF_MEI_COMM_SEND_TIMEOUT As Integer = 10    ' 送信TimeOut(*.* sec)
Private Const MDEF_MEI_COMM_RECV_TIMEOUT As Integer = 30    ' 受信TimeOut(*.* sec)
Private Const MDEF_MEI_LOG_FILE As String = "ECOMMLOG"      ' Ethernet通信LogFile名

'================================================================
'   enum宣言
'================================================================
Public Enum enumECommErrorStatus
    emeNoError& = 0&                                        ' Error状態
    emeSendTimeout&                                         ' 送信 Timeout
    emeSendError&                                           ' 送信 異常
    emeRecvTimeout&                                         ' 受信 Timeout
End Enum

Public Enum enumECommStep
    ecsNone& = 0&                                           ' 初期状態
    ecsSendRead                                             ' 読取コマンド送信
    ecsWaitResp                                             ' 読取レスポンス待ち
    ecsSendRetry                                            ' 読取リトライ
    ecsCmpOK                                                ' 受信成功
    ecsCmpNG                                                ' 受信失敗
End Enum

'================================================================
'   構造体宣言
'================================================================
' 内部で使用しているPortを司る構造体
Private Type ECommLibPortType
    lngSocketPort               As Long                     ' Port番号
    lngRetryCount               As Long                     ' Retry回数
    strPortName                 As String                   ' Port名
    strLogFolder                As String                   ' 異常Log保存Folder
    strIpAddress                As String                   ' IP Address
    clsTcpIpComm                As TcpIpCommClass           ' 通信Class
End Type

'================================================================
'   変数宣言
'================================================================
Private m_typECommPort          As ECommLibPortType         ' Port管理データ
Private m_strLastLogFile        As String                   '
Private m_eStep                 As enumECommStep            ' 通信ステップ
Private m_lngRetry              As Long                     ' 現在のリトライ回数
Private m_strOldRcvData         As String                   ' 前回受信データ(ACKとﾃﾞｰﾀを同時に受け取ったとき用)
Private m_lngWaitTime           As Long                     ' 通信待ち時間
Private m_blnWaitFlg            As Boolean                  ' 通信待ち開始フラグ

' Ethernet通信 初期化
Public Function fncECommInitialize( _
    ByVal strPortName As String, ByVal intFlag As Integer, _
    ByVal lngSocketPort As Long, ByVal strIpAddress As String, _
    ByVal strErrorLogDir As String, _
    ByVal lngRetryCount As Long, _
    Optional ByVal strCommLogDir As String = "", _
    Optional ByVal fUseLogging As Boolean = False _
    ) As Boolean

    Dim blnRet      As Boolean
    Dim intLp1      As Integer
    Dim intInit     As Integer

    blnRet = False
    m_strLastLogFile$ = ""
    m_eStep = ecsNone

    With m_typECommPort
        ' Parameter設定
        .strLogFolder$ = strErrorLogDir$
        .strIpAddress$ = strIpAddress$
        .lngSocketPort& = lngSocketPort&
        .strPortName$ = strPortName$
        .lngRetryCount& = lngRetryCount&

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

    fncECommInitialize = blnRet
End Function
'----------------------------------------------------------------

' Ethernet通信 開放
Public Sub subECommTerminate()

    Dim intRet  As Integer

    ' 開放！
    With m_typECommPort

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

' Ethernet通信 受信データクリア
Public Sub subECommRecvClear()

    Dim strRecv     As String

    Do While (1)
        ' 受信処理
        strRecv$ = m_typECommPort.clsTcpIpComm.TcpIpRead_Free
        If Len(strRecv$) = 0 Then
            Exit Do
        End If
    Loop
End Sub
'----------------------------------------------------------------

' Ethernet通信 送信
Public Function fncECommSend(strSendCommand As String) As Integer

    Dim intRet      As Integer
    Dim WaitTime    As Long

    WaitTime& = GetNowTimer&()
    Do While (Not m_typECommPort.clsTcpIpComm.SocketConnected())
        '*** Connected状態以外
        If CheckWaitTimer%(WaitTime&, MDEF_MEI_COMM_SEND_TIMEOUT%) > 0 Then
            ' 送信TimeOut
            fncECommSend% = emeSendTimeout
            Exit Function
        End If
        DoEvents
    Loop
    ' 送信処理
    intRet% = m_typECommPort.clsTcpIpComm.TcpIpSend_Free%(strSendCommand$)
    If intRet% = 0 Then
        ' 送信成功
        fncECommSend% = emeNoError
    Else
        fncECommSend% = emeSendError
    End If
End Function
'----------------------------------------------------------------

' Ethernet通信 受信
Public Function fncECommRecv(ByRef strRecv As String) As Integer

    Dim intRet      As Integer
    Dim WaitTime    As Long

    strRecv$ = ""
    WaitTime& = GetNowTimer&()
    Do While (1)
        ' 受信処理
        strRecv$ = m_typECommPort.clsTcpIpComm.TcpIpRead_Free
        If Len(strRecv$) = 0 Then
            If CheckWaitTimer%(WaitTime&, MDEF_MEI_COMM_RECV_TIMEOUT%) > 0 Then
                ' 受信TimeOut
                fncECommRecv% = emeRecvTimeout
                Exit Function
            End If
            DoEvents
        Else
            Exit Do
        End If
    Loop
    fncECommRecv = emeNoError
End Function
'----------------------------------------------------------------

' Ethernet通信 単発受信
Public Function fncECommRecvSingle(ByRef strRecv As String) As Integer

    strRecv$ = ""
        
    ' 受信処理
    strRecv$ = m_typECommPort.clsTcpIpComm.TcpIpRead_Free
    If Len(strRecv$) = 0 Then
        fncECommRecvSingle% = emeRecvTimeout
    Else
        fncECommRecvSingle% = emeNoError
    End If
    
End Function
'----------------------------------------------------------------

' Ethernet通信 送受信
Public Function fncECommSendRecv(ByVal strSend As String, ByRef strRecv As String) As Boolean

    Dim blnRet          As Boolean
    Dim intRet          As Integer
    Dim strRecvData     As String
    Dim strErrorMes     As String

    blnRet = False
    strRecv$ = ""
    strRecvData$ = ""
    ' 送信処理
    intRet% = fncECommSend(strSend$)
    If intRet% = emeNoError Then
        ' 受信処理
        intRet% = fncECommRecv(strRecv$)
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
    Call subWriteErrorLog( _
        m_typECommPort.strPortName$, m_typECommPort.strLogFolder$, _
        m_strLastLogFile$, strErrorMes$, strSend$, strRecvData$)
    fncECommSendRecv = blnRet
End Function
'----------------------------------------------------------------

Public Function fncCurrentStepGet() As enumECommStep
    fncCurrentStepGet = m_eStep
End Function
'----------------------------------------------------------------

' Cassette RFID Reader Ethernet通信 送受信
'
'   RFID読取コマンド："0100"+"0000000C"+CR
'                       "0100"      RFID読取コマンド
'                       "00000000C" ページ１／２のみ読取指定
'   RFID読取リプライ："XX"+"XXXXXXXXXXXXXXXX"+"XXXXXXXXXXXXXXXX"+CR
'                       "XX"        終了コード（"00":正常終了、"00"以外:異常終了）
'                       "XXXXXXXXXXXXXXXX" ページ１読取結果
'                       "XXXXXXXXXXXXXXXX" ページ２読取結果
'
Public Function fncCSR_SendRecv(ByRef strRecv As String) As enumECommStep

    Dim intRet          As Integer
    Dim strRecvData     As String
    Dim strErrorMes     As String
    Dim strSend         As String
    Dim lngRetry        As Long
    Dim blnRcvErr       As Boolean
    Dim eRet            As enumECommStep

    strRecv$ = ""
    eRet = ecsNone
    
    If m_eStep = ecsNone Then   ' 最初
        m_lngRetry& = 0
        m_eStep = ecsSendRead
        m_strOldRcvData$ = ""
        m_blnWaitFlg = False
        m_lngWaitTime& = 0
    End If
    
    strRecvData$ = ""
    blnRcvErr = False
    
    Select Case m_eStep
    Case ecsSendRead
        ' 読取コマンド送信処理
        strSend$ = "0100" & "0000000C" & Chr$(13)
        intRet% = fncECommSend(strSend$)
        If intRet% = emeNoError Then            ' 読取コマンド送信成功
            m_eStep = ecsWaitResp
            m_blnWaitFlg = False
        ElseIf intRet% = emeSendTimeout Then    ' 送信タイムアウト
            strErrorMes$ = "SendTimeout"
            m_eStep = ecsSendRetry
        Else
            strErrorMes$ = "SendError"          ' 送信失敗
            m_eStep = ecsSendRetry
        End If
   
        ' コマンド応答ログ出力
        If strErrorMes$ <> "" Then
            Call subWriteErrorLog( _
                m_typECommPort.strPortName$, m_typECommPort.strLogFolder$, _
                m_strLastLogFile$, strErrorMes$ & "-R" & CStr(m_lngRetry&), strSend$, strRecvData$)
        End If
   
    Case ecsWaitResp
        ' 読取レスポンス受信処理
        If Not m_blnWaitFlg Then
            m_lngWaitTime& = GetNowTimer&()
            m_blnWaitFlg = True
        End If
        
        intRet% = fncECommRecvSingle(strRecvData$)
        If intRet% = emeNoError Then
            ' コマンド応答完了
            If zfncRespDataConv(strRecvData$, strRecv$) = True Then
                ' 正常応答受信
                m_eStep = ecsNone
                eRet = ecsCmpOK
            Else
                ' 異常応答受信
                strErrorMes$ = "RecvDataError"
                m_eStep = ecsSendRetry
            End If
        ElseIf CheckWaitTimer%(m_lngWaitTime&, MDEF_MEI_COMM_RECV_TIMEOUT%) > 0 Then
            ' コマンド応答受信タイムアウト
            strErrorMes$ = "RecvTimeout"
            m_blnWaitFlg = False
            blnRcvErr = True
            m_eStep = ecsSendRetry
        End If
        
        ' 受信データエラーログ出力
        If strErrorMes$ <> "" Then
            Call subWriteErrorLog( _
                m_typECommPort.strPortName$, m_typECommPort.strLogFolder$, _
                m_strLastLogFile$, strErrorMes$ & "-R" & CStr(lngRetry&), strSend$, strRecvData$)
        End If

    Case ecsSendRetry
        ' 読取リトライ処理
        m_lngRetry& = m_lngRetry& + 1
        If m_lngRetry& > m_typECommPort.lngRetryCount& Then
            m_lngRetry& = 0
            m_eStep = ecsNone
            eRet = ecsCmpNG             ' リトライオーバー
        Else
            m_eStep = ecsSendRead       ' 読取コマンド送信処理へ
        End If
    End Select
    
    If eRet = ecsNone Then
        fncCSR_SendRecv = m_eStep
    Else
        fncCSR_SendRecv = eRet
    End If

End Function

' RFID読取応答データ変換
Private Function zfncRespDataConv(ByVal strResp As String, ByRef strConv As String) As Boolean

    Dim blnRet      As Boolean
    Dim intLp       As Integer
    Dim strTemp     As String
    Dim bytTemp     As Byte
    
    ' 変換データ保存先クリア
    strConv$ = ""
    
    If Len(strResp$) <> 35 Or Right$(strResp$, 1) <> Chr$(13) Or Left$(strResp$, 2) <> "00" Then
        ' 応答データ異常
        blnRet = False
    Else
        ' 応答データ正常
'rep. 2013/01/17 K.Okutani --->
'        blnRet = False
        blnRet = True
'<--- rep. 2013/01/17 K.Okutani
        
        ' RFIDデータのみ抽出
        strTemp$ = Mid$(strResp$, 3, 32)    ' 終了コード(最初の2文字)とCR（最後）を除外
        
        ' 応答データ変換
        For intLp% = 1 To 31 Step 2
            ' 2文字ずつ切り出し、16進数へ変換
            bytTemp = CByte("&H" & Mid$(strTemp$, intLp%, 2))
            
            ' 変換したバイトデータを文字コードに変換
            If bytTemp <> 0 Then
                strConv$ = strConv$ + Chr$(bytTemp)
            End If
        Next intLp%
    End If

    zfncRespDataConv = blnRet
    
End Function

' Error Log Save
Private Sub subWriteErrorLog( _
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

    ' Log無効
    If Len(strPathName$) = 0 Then Exit Sub

    strDate$ = Format$(Date$, "yyyy-mm-dd") ' 現在の日付
    strTime$ = Format$(Time$, "hh:nn:ss")   ' 現在の時間
    strDateNo$ = Right$(strDate$, 2)        ' 現在のFile番号

    strFile$ _
        = MDEF_MEI_LOG_FILE$ _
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

