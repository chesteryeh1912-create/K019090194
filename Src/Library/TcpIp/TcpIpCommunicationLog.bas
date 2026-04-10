Attribute VB_Name = "TcpIpCommunicationLog"
Option Explicit
'
Public Const TCPIP_LOG_SEND% = 1
Public Const TCPIP_LOG_RECV% = 0
'
Private Const TCPIP_SENDLOG_FILE$ = "SENDLOG"
Private Const TCPIP_RECVLOG_FILE$ = "RECVLOG"
'
Private lpNowSendFile       As String
Private lpNowRecvFile       As String

'*** =========================================================================
'***    機能    : 送受信通信ログ保存機能
'***    譲渡パラメータ説明
'***        P_Mode      [IN]: 送信ログ=1 / 受信ログ=0
'***        P_PathName  [IN]: ログ保存フォルダ構成
'***        P_Msg       [IN]: "SEND" or "RECV"
'***        P_Data      [IN]: 送受信ｶ該当メッセージ
'*** =========================================================================
Public Sub WriteTcpIpLog(P_Mode As Integer, P_PathName As String, P_Msg As String, P_Data As String)
    Dim nFileNum        As Integer
    Dim Ip1             As Integer
    Dim lpFileName      As String
    Dim lpFile          As String
    Dim lpString        As String
    Dim lpDate          As String
    Dim lpTime          As String
    Dim S1              As String
    Dim S2              As String
    Dim intWeek         As Integer
    '
    Err.Clear: On Error Resume Next
    '
    Call GetNowLocalDate(lpDate$, lpTime$, intWeek%)
    S1$ = Right$(lpDate$, 2)    '*** 現在のファイル番号
    '
    Select Case P_Mode%
        Case TCPIP_LOG_SEND%
            lpFile$ = TCPIP_SENDLOG_FILE$ & S1$ & ".log"
            lpFileName$ = P_PathName$ & lpFile$ '*** 現在のログファイル名
            '*** ################################################### ***
            '*** 保存ファイルをチェックし，日付が変わっていれば過去  ***
            '*** の同一ファイルを消去する。(送信用)                  ***
            '*** ################################################### ***
            If lpNowSendFile$ <> "" And lpNowSendFile$ <> lpFileName$ Then
                If Dir$(lpFileName$, vbNormal) = lpFile$ Then
                    Kill (lpFileName$)
                End If
            End If
        Case TCPIP_LOG_RECV%
            lpFile$ = TCPIP_RECVLOG_FILE$ & S1$ & ".log"
            lpFileName$ = P_PathName$ & lpFile$ '*** 現在のログファイル名
            '*** ################################################### ***
            '*** 保存ファイルをチェックし，日付が変わっていれば過去  ***
            '*** の同一ファイルを消去する。(受信信用)                ***
            '*** ################################################### ***
            If lpNowRecvFile$ <> "" And lpNowRecvFile$ <> lpFileName$ Then
                If Dir$(lpFileName$, vbNormal) = lpFile$ Then
                    Kill (lpFileName$)
                End If
            End If
    End Select
    '*** ################ ***
    '*** 日付/時刻の保存  ***
    '*** ################ ***
    lpString$ = lpDate$ & "_" & lpTime$
    '*** ################# ***
    '*** メッセージの保存  ***
    '*** ################# ***
    lpString$ = lpString$ & " " & Trim$(P_Msg$) & " Message:[" & Trim$(P_Data$) & "]"
    '
    nFileNum% = FreeFile
    Open lpFileName$ For Append As #nFileNum%
    Print #nFileNum%, lpString$
    '
    Close #nFileNum%
    '
    Select Case P_Mode%
        Case TCPIP_LOG_SEND%
            lpNowSendFile$ = lpFileName$
        Case TCPIP_LOG_RECV%
            lpNowRecvFile$ = lpFileName$
    End Select
    '
End Sub

