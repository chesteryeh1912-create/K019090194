Attribute VB_Name = "P_TcpIpInterface"
'================================================================
'
'           TCP/IP Communication Interface
'                                   for Winsock
'
'                               First Revision  1998/09/29
'                                      Code-By  K.Hirose
'
'================================================================
' ----- Document ------------------------------------------------
' ・自分自身のIP Address [127.0.0.1]
' ・使用ポートの指定には，2200～5000を重複しない様に指定して下さい
' ---------------------------------------------------------------
Option Explicit
'
'================================================================
'   Const宣言
'================================================================
Private Const TCI_WINSOCK_MAX   As Integer = 32          ' 処理可能なソケット数
'
'================================================================
'   変数宣言
'================================================================
Private nSockCount              As Integer              ' 生成したソケット数
Private lpRecvData()            As String               ' 受信データ格納エリア

'----- Program Block --------------------------------------------
' nFlag% = 0 : Host
'          1 : Client
'================================================================
' ソケットの生成
'================================================================
Public Function TciCleateWinsock() As Integer
    '
    Err.Clear: On Local Error Resume Next
    '
    ' ----- Winsock Form Show
    If nSockCount% = 0 Then
        Load frmWinsock
        DoEvents
    End If
    '
    nSockCount% = nSockCount% + 1
    '
    Load frmWinsock!cntWinsock(nSockCount%)         ' Winsock生成
    frmWinsock!cntWinsock(nSockCount%).Protocol = sckTCPProtocol
    ReDim Preserve lpRecvData$(1 To nSockCount%)
    '
    TciCleateWinsock% = nSockCount%
    '
End Function

'================================================================
' ソケットの割当
'================================================================
Public Sub subSetTciSocket(ByRef clsTcpIpComm As TcpIpCommClass)

    Err.Clear: On Local Error Resume Next

    Call frmWinsock.subSetClass(clsTcpIpComm)

End Sub

'================================================================
' TCP/IP Connect
'================================================================
Public Function TciAccessON(nSockNo As Integer, nFlag As Integer, lpAddr As String, nPort As Long) As Integer
    '
    Err.Clear: On Local Error Resume Next
    '
    With frmWinsock!cntWinsock(nSockNo%)
        If nFlag% = 0 Then
            ' Host 設定

            If .State <> sckClosed Then

                .Close
                .LocalPort = 0&
                .RemotePort = 0&
                DoEvents
            End If

            '.RemoteHost = lpAddr$           ' IP Address
            .LocalPort = nPort&             ' Client使用ポート

            .Bind nPort&, lpAddr$           ' Bind
            DoEvents

            .Listen
        Else
            ' Client 設定

            If .State <> sckClosed Then

                .Close
                .LocalPort = 0&
                .RemotePort = 0&
                DoEvents
            End If

            .RemoteHost = lpAddr$           ' IP Address
            .RemotePort = nPort&            ' Host使用ポート
            .Connect
        End If
    End With
    '
    TciAccessON% = Err
    '
End Function
'
'================================================================
' TCP/IP Close
'================================================================
Public Function TciAccessOFF(nSockNo As Integer) As Integer
    Err.Clear: On Local Error Resume Next
    '
    With frmWinsock!cntWinsock(nSockNo%)
        .Close
        .LocalPort = 0&
        .RemotePort = 0&
    End With
    '
    TciAccessOFF% = Err
    '
End Function
'
'================================================================
' TCP/IP Data Send
'================================================================
Public Function TciDataSend(nSockNo As Integer, lpData As String) As Integer
    Dim nResult     As Integer
    '
    Err.Clear: On Local Error Resume Next
    '
    nResult% = 0
    With frmWinsock!cntWinsock(nSockNo%)
        If .State = sckConnected Then
            ' 送信時は必ず相手が接続完了している事を条件とします
            If Len(lpData$) > 0 Then
                .SendData lpData$           ' Data Send
                nResult% = Err
            End If
        Else
            nResult% = CInt((.State * -1))
        End If
    End With
    '
    TciDataSend% = nResult%
    '
End Function
'
'================================================================
' TCP/IP Data Recivie
'================================================================
Public Function TciDataRecivie(nSockNo As Integer) As String
    TciDataRecivie$ = lpRecvData$(nSockNo%)
    LibTciRecvDataClear() = nSockNo%
End Function
'
'================================================================
' TCP/IP Data Recivie Length
'================================================================
Public Function TciRecivieLength(nSockNo As Integer) As Long
    TciRecivieLength& = Len(lpRecvData$(nSockNo%))
End Function
'
'================================================================
' TCP/IP Connect Status Get
'================================================================
Public Function TciGetConnectStatus(nSockNo As Integer) As Long
    Err.Clear: On Local Error Resume Next
    '
    With frmWinsock!cntWinsock(nSockNo%)
        TciGetConnectStatus& = .State
    End With
End Function
'
' ----- 内部で使用するSub-Routin ---------------------------------
'================================================================
' TCP/IP Recivie Buffer Set
'================================================================
Public Property Let LibTciRecvDataSet(nSockNo As Integer, lpData As String)
    lpRecvData$(nSockNo%) = lpRecvData$(nSockNo%) & lpData$
End Property
'
'================================================================
' TCP/IP Recivie Buffer Clear
'================================================================
Public Property Let LibTciRecvDataClear(nSockNo As Integer)
    lpRecvData$(nSockNo%) = ""
End Property
'
