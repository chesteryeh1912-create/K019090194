Attribute VB_Name = "ICMP_Module"
Option Explicit

Public Declare Function IcmpCreateFile Lib "icmp.dll" () As Long
Public Declare Function IcmpCloseHandle Lib "icmp.dll" (ByVal IcmpHandle As Long) As Long
Public Declare Function IcmpSendEcho Lib "icmp.dll" (ByVal IcmpHandle As Long, _
                                                     ByVal DestinationAddress As Long, _
                                                     ByVal RequestData As String, _
                                                     ByVal RequestSize As Long, _
                                                     ByVal RequestOptions As Long, _
                                                     ReplyBuffer As ICMP_ECHO_REPLY, _
                                                     ByVal ReplySize As Long, _
                                                     ByVal Timeout As Long) As Long
Public Declare Function inet_addr Lib "wsock32" (ByVal s As String) As Long

Public Const IP_SUCCESS                             As Long = 0&
Public Const IP_STATUS_BASE                         As Long = 11000&
Public Const IP_BUF_TOO_SMALL                       As Long = IP_STATUS_BASE + 1    ' Buffer Too Small
Public Const IP_DESTINATION_NET_UNREACH             As Long = IP_STATUS_BASE + 2    ' Destination Net Unreachable
Public Const IP_DEST_HOST_UNREACHABLE               As Long = IP_STATUS_BASE + 3    ' Destination Host Unreachable
Public Const IP_DEST_PROT_UNREACHABLE               As Long = IP_STATUS_BASE + 4    ' Destination Protocol Unreachable
Public Const IP_DESTINATION_PORT_UNREACH            As Long = IP_STATUS_BASE + 5    ' Destination Port Unreachable
Public Const IP_NO_RESOURCES                        As Long = IP_STATUS_BASE + 6    ' No Resources
Public Const IP_BAD_OPTION                          As Long = IP_STATUS_BASE + 7    ' Bad Option
Public Const IP_HW_ERROR                            As Long = IP_STATUS_BASE + 8    ' Hardware Error
Public Const IP_PACKET_TOO_BIG                      As Long = IP_STATUS_BASE + 9    ' Packet Too Big
Public Const IP_REQ_TIMED_OUT                       As Long = IP_STATUS_BASE + 10   ' Request Timed Out
Public Const IP_BAD_REQ                             As Long = IP_STATUS_BASE + 11   ' Bad Request
Public Const IP_BAD_ROUTE                           As Long = IP_STATUS_BASE + 12   ' Bad Route
Public Const IP_TTL_EXPIRED_TRANSIT                 As Long = IP_STATUS_BASE + 13   ' TimeToLive Expired Transit
Public Const IP_TTL_EXPIRED_REASSEM                 As Long = IP_STATUS_BASE + 14   ' TimeToLive Expired Reassembly
Public Const IP_PARAM_PROBLEM                       As Long = IP_STATUS_BASE + 15   ' Parameter Problem
Public Const IP_SOURCE_QUENCH                       As Long = IP_STATUS_BASE + 16   ' Source Quench
Public Const IP_OPTION_TOO_BIG                      As Long = IP_STATUS_BASE + 17   ' Option Too Big
Public Const IP_BAD_DESTINATION                     As Long = IP_STATUS_BASE + 18   ' Bad Destination
'
Public Const IP_ADDR_DELETED                        As Long = IP_STATUS_BASE + 19
Public Const IP_SPEC_MTU_CHANGE                     As Long = IP_STATUS_BASE + 20
Public Const IP_MTU_CHANGE                          As Long = IP_STATUS_BASE + 21
Public Const IP_UNLOAD                              As Long = IP_STATUS_BASE + 22
Public Const IP_ADDR_ADDED                          As Long = IP_STATUS_BASE + 23
'
Public Const IP_NEGOTIATING_IPSEC                   As Long = IP_STATUS_BASE + 32   ' Negotiating IPSEC
'
Public Const IP_GENERAL_FAILURE                     As Long = IP_STATUS_BASE + 50   ' General Failure
Public Const MAX_IP_STATUS                          As Long = IP_STATUS_BASE + 50
Public Const IP_PENDING                             As Long = IP_STATUS_BASE + 255
'
Public Const PING_TIMEOUT                           As Long = 500                   ' Ping Timeout Default Value(msec)
Public Const WS_VERSION_REQD                        As Long = &H101
Public Const MIN_SOCKETS_REQD                       As Long = 1
Public Const SOCKET_ERROR                           As Long = -1
Public Const INADDR_NONE                            As Long = &HFFFFFFFF            ' IP Address 異常
Public Const MAX_WSADescription                     As Long = 256
Public Const MAX_WSASYSStatus                       As Long = 128
'
Public Type ICMP_OPTIONS
    Ttl                 As Byte
    Tos                 As Byte
    Flags               As Byte
    OptionsSize         As Byte
    OptionsData         As Long
End Type
'
Public Type ICMP_ECHO_REPLY
    Address             As Long                 ' IP Address
    Status              As Long                 ' IPの状態
    RoundTripTime       As Long                 ' RTT(msec)
    DataSize            As Long                 ' 応答データバイトサイズ
    Reserved            As Integer              ' 予約(未使用)
    DataPointer         As Long                 ' 応答データへのポインタ
    Options             As ICMP_OPTIONS         ' IP_OPTION_INFORMATION構造体
    Data                As String * 250         ' ICMPのペイロード部分（データ部分）へのポインタ
End Type

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： IsEffective_IpAddress
' 機能  ： IP Addressが有効かどうかを判定します。
' 説明  ： Pingを実行し、IP Addressが有効がどうかを判定します。
'  [引数]
'    strLocalIp  : IP Addressを指定します。
'    lngTimeout  : Ping実行Timeout時間(msec)を指定します。
' [戻り値]
'           0    :IP Address有効
'           0以外:IP Address無効
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IsEffective_IpAddress(ByVal strLocalIp As String, Optional ByVal lngTimeout As Long = PING_TIMEOUT&) As Long
    Dim blnRet              As Boolean
    Dim hPort               As Long                 ' Icmpハンドル
    Dim dwAddress           As Long                 ' IPADress(32bit整数表記）
    Dim lngRet              As Long
    Dim pEchoReply          As ICMP_ECHO_REPLY
    Dim strSendData         As String
    
    strSendData$ = "ICMP SEND DATA"
    
    dwAddress = inet_addr(strLocalIp$)       ' 10進数のIPアドレスを32bitの整数に変換
    
    If dwAddress& <> INADDR_NONE& Then
    
        ' ICMP Echo 要求を発行できるハンドルを開く
        hPort& = IcmpCreateFile()
    
        If hPort& > 0 Then
        
            ' Ping 送信
            Call IcmpSendEcho(hPort&, dwAddress&, strSendData$, Len(strSendData$), 0, pEchoReply, Len(pEchoReply), lngTimeout&)
            
            lngRet& = pEchoReply.Status&
            
            ' Icmpファイルハンドルを閉じる
            Call IcmpCloseHandle(hPort)
            
        Else
            lngRet& = -1
            
        End If
    
    Else
        lngRet& = INADDR_NONE&          ' IP Address異常

    End If
    
    IsEffective_IpAddress& = lngRet&

End Function

