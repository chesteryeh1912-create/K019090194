Attribute VB_Name = "NetworkCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           NetworkCommonModule    NetworkCommon.bas
'
'           ネットワーク操作全般に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                                 2nd Revision  Hideharu Tozawa  2002/04/16
'
' =============================================================================
Option Explicit

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： NetAddConnect
' 機能：   ネットワークドライブに設定
' 説明：
'  [引数]
'        strLocalName   : 接続するﾛｰｶﾙﾄﾞﾗｲﾌﾞの名前（D:）
'        strRemoteName  : 接続するﾘﾓｰﾄﾈｯﾄﾜｰｸ名(\\SERVER\FOLDER)
'        eProfile       : DRIVENETPROFILEUPDATE 接続を復元
'                         DRIVENETPROFILENONE   復元しない
'  [戻り値]
'       ユーザー名
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function NetAddConnect( _
    ByVal strLocalName As String, _
    ByVal strRemoteName As String, _
    Optional eProfile As eDiskNetConnectOptionCode = DRIVENETPROFILEUPDATE) _
    As DiskNetConnectResultCode

    Dim lngResult As Long
    Dim udtNet    As NETRESOURCE

    '' 構造体の設定
    With udtNet

    .lpRemoteName = strRemoteName   '' ネットワークパス
    .lpLocalName = strLocalName     '' ローカルパス
    .dwType = RESOURCETYPE_DISK     '' ネットワークドライブに設定

    End With

    lngResult = WNetAddConnection2(udtNet, vbNullString, vbNullString, eProfile)

    NetAddConnect = lngResult

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： NetCancelConnect
' 機能：   ネットワークドライブを切断する
' 説明：
'  [引数]
'        strLocalName   : 切断するﾛｰｶﾙﾄﾞﾗｲﾌﾞの名前（D:）
'        eProfile       : DRIVENETPROFILEUPDATE 接続を復元
'                         DRIVENETPROFILENONE   復元しない
'  [戻り値]
'       ユーザー名
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function NetCancelConnect( _
    ByVal strLocalName As String, _
    Optional eProfile As eDiskNetConnectOptionCode = DRIVENETPROFILENONE _
    ) As DiskNetConnectResultCode

    Dim lngResult As Long

    If eProfile = DRIVENETPROFILEUPDATE Then
        eProfile = DRIVENETPROFILENONE
    Else
        eProfile = DRIVENETPROFILEUPDATE
    End If

    '' ネットワークドライブの切断
    lngResult& = WNetCancelConnection2(strLocalName$, eProfile, True)

    NetCancelConnect = lngResult&

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： NetConectDialog
' 機能：   ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ接続ﾀﾞｲｱﾛｸﾞの表示
' 説明：
'  [引数]
'        hWnd           : 呼び出し元 ｳｲﾝﾄﾞｳ ﾊﾝﾄﾞﾙ
'        eConnectType   : DRIVECONNECTDISK    ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞの接続
'                         DRIVECONNECTPRINT   ﾈｯﾄﾜｰｸﾌﾟﾘﾝﾀの接続
'  [戻り値]
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function NetConectDialog( _
    ByVal hWnd As Long, _
    Optional ByVal eConnectType As DiskConnectTypeCode = DRIVECONNECTDISK) _
    As DiskConnectResultCode

    Dim lngResult As Long

    '' ネットワークドライブの割り当てダイアログを表示
    lngResult = WNetConnectionDialog(hWnd, eConnectType)
    Select Case lngResult
        Case DRIVECONNECTCANCEL, DRIVECONNECTEXTENDED, DRIVECONNECTINVALIDPASSWORD _
             , DRIVECONNECTNONETWORK, DRIVECONNECTNOTENOUGHMEMORY
            NetConectDialog = lngResult       ' 接続ｴﾗｰ
        Case Else
            NetConectDialog = DRIVECONNECT   ' ﾄﾞﾗｲﾌﾞｺﾈｸﾄ完了
    End Select

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： NetDisConnectDialog
' 機能：   ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ切断ﾀﾞｲｱﾛｸﾞの表示
' 説明：
'  [引数]
'        hWnd           : 呼び出し元 ｳｲﾝﾄﾞｳ ﾊﾝﾄﾞﾙ
'        eConnectType   : DRIVECONNECTDISK    ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞの切断
'                         DRIVECONNECTPRINT   ﾈｯﾄﾜｰｸﾌﾟﾘﾝﾀの切断
'  [戻り値]
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function NetDisConnectDialog( _
    ByVal hWnd As Long, _
    Optional ByVal eConnectType As DiskConnectTypeCode = DRIVECONNECTDISK) _
    As DiskDisConnectResultCode

    Dim lngResult As Long

    '' ネットワークドライブの割り当てダイアログを表示
    lngResult = WNetDisconnectDialog(hWnd, eConnectType)
    Select Case lngResult
        Case DRIVEDISCONNECTCANCEL, DRIVEDISCONNECTEXTENDED, DRIVEDISCONNECTNONETWORK _
             , DRIVEDISCONNECTNOTENOUGHMEMORY
            NetDisConnectDialog = lngResult          ' 切断ｴﾗｰ
        Case Else
            NetDisConnectDialog = DRIVEDISCONNECT   ' 切断完了
    End Select

End Function
