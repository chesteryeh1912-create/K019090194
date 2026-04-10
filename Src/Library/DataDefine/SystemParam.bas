Attribute VB_Name = "ParamSystemModule"
'============================================================================
'
'       Line Control Monitor
'
'           [ System Parameter Module ]
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2000/04/22
'                                  Code-By  K.Hirose
'                           First-Revision  2000/10/17
'                                  Code-By  H.Tozawa
'
'============================================================================
Option Explicit

'============================================================================
'   構造体の宣言
'============================================================================
' 装置情報
Public Type EqipmentInformationType
    strEquipmentName        As String           ' 装置名称
    strEquipmentNo          As String           ' 装置番号
    strEquipmentModel       As String           ' モデル名
    strEquipmentProjectCode      As String   ' allen new 20191111
End Type

' モニタ情報
Public Type MonitorInformationType
    strMonitorName          As String           ' モニタ名称
    strMonitorVersion       As String           ' バージョン
End Type

' システム構成 情報
Public Type FunctionInformationType
    intPasswordEditSupport  As Integer          ' 1 : PASSWORD編集機能 有り
    intAccountSupport       As Integer          ' 1 : ACCOUNT 機能 有り
    intFunctionEditSupport  As Integer          ' 1 : FUNCTION編集機能 有り
    intClockSettingSupport  As Integer          ' 1 : CLOCK SETTING機能 有り
    intSecsSuport           As Integer          ' 1 : SECS接続 有り
    intHsmsSuport           As Integer          ' 1 : HSMS接続 有り
    intDBSuport             As Integer          ' 1 : DB記録 有り
    intUPSService           As Integer          ' 1 : UPS Service有り
    intRFIDSupport          As Integer          ' 1 : RFID接続 有り
    intOHTSupport           As Integer          ' 1 : OHT接続 有り
    intQRReaderSupport      As Integer          ' 0: Omron(V400) 1: IOSS
    ' Ins. 2015/10/06 by Y.Tanabe ***>
    intWaferIDReaderSupport As Integer          ' 1 : WaferID読取有り
    intFrameIDReaderSupport As Integer          ' 1 : FrameID読取有り
    ' <***
    intExTimeFormat         As Integer          ' 拡張フォーマットの指定
                                                ' 1:"YYYY-MM-DDThh:mm:ssZ"          2:"YYYY-MM-DDThh:mm:ss.cZ"
                                                ' 3:"YYYY-MM-DDThh:mm:ss.ccZ"       4:"YYYY-MM-DDThh:mm:ss.cccZ"
                                                ' 5:"YYYY-MM-DDThh:mm:ss+00:00"     6:"YYYY-MM-DDThh:mm:ss.c+00:00"
                                                ' 7:"YYYY-MM-DDThh:mm:ss.cc+00:00"  8:"YYYY-MM-DDThh:mm:ss.ccc+00:00"
                                                ' 9:"YYYYMMDDThhmmssZ"             10:"YYYYMMDDThhmmss+00:00"
End Type

' 通信ポート 情報
Public Type CommPortInformationType
    intSecsPort             As Integer          ' SECS-1通信ポート番号
End Type

' ポジション項目 情報
Public Type EqInformationType
    intEqCount              As Integer          ' Eq数
End Type

Public Type CassInformationType                 ' カセット情報
    intMaxWafer(0 To 3)     As Integer          ' カセット毎のウェハ最大枚数
    intTotalMax             As Integer          ' 2カセット時のﾄｰﾀﾙ
    intPortCount            As Integer
    intOneWayMode           As Integer          ' 2カセット時のモード2仕様
                                                ' (Port1 to Port2 運転モード)
    intWaferIdUse           As Integer          ' 0:WaferID 受信無し 1:WaferID 受信有り
    intGlassIdUse           As Integer          ' 0:GlassID 受信無し 1:GlassID 受信有り
    intWaferCountUse        As Integer          ' 0:Wafer Count 未使用 1:Wafer Count 使用
    intLotMax               As Integer          ' ロット搬入最大
    intStageMax               As Integer        ' ステージポジション数
End Type

Public Type LoadPortInformationType             ' ロードポート情報
    intPortNum              As Integer          ' ポート番号
    strPortName             As String           ' ポート名称
    intPortKind             As Integer          ' ポート種別
    intPortGroup            As Integer          ' グループ番号
    intPosKind              As Integer          ' ポジション種別
    intPosIndex             As Integer          ' インデクス
    intHostPortID           As Integer          ' ホスト指示/報告用のポート番号
    ' Ins. 2015/10/09 by Y.Tanabe ***>
    intCarrierType          As Integer          ' 0:ｶｾｯﾄ 1:FOUP
    ' <***
    '20230109 allen add
    intGlassUnloadPort As Integer
End Type

Public Type PositionInformationType             ' ポジション情報
    strPosName              As String           ' ポジション名称
    intPosKind              As Integer          ' ポジション種別
    intPosIndex             As Integer          ' インデクス
End Type

' レシピー項目 情報
Public Type RecipeInformationType
    intRecipeTypeCount      As Integer          ' RECIPE種別の数
    intRecipeMax            As Integer          ' RECIPEの数
    intRecipeUnit           As Integer          ' 0:Lot単位Recipe 1:Wafer単位Recipe
End Type

' その他の設定
Public Type OtherInformationType
    intBilingal             As Integer          ' 0:英語  1:日本語

    intAccountEnable            As Integer      ' 0 : Login認証有効 1 : Account認証有効
    intFunctionAccountEnable    As Integer      ' (Login認証有効時) 0 : FormLoad時認証 1 : Function実行時認証
    blnAutoLogin                As Boolean      ' オートログイン
    strAutoLoginAccount         As String       ' 自動ログイン名称
    blnNoShutDown               As Boolean      ' 自動シャットダウン停止
End Type

' PLCの設定
Public Type PLCInformationType
    intPLCConnectCount      As Integer          ' PLC通信ユニット数
    strIpAddress            As String           ' PLC　通信用 自Ip Address
End Type

Public Type LaserPortType
    blnCommLog              As Boolean          ' Logの有無(True = 有り)
    lngSocketPort           As Long             ' Port番号
    strIpAddress            As String           ' Ip Address
    ' Ins. 2015/11/19 by Y.Tanabe ***>
    blnDecimalCharComma     As Boolean          ' True:小数点を"."ではなく","で対応する
    ' <***
End Type

' RFID
Public Type RFIDPortType
    blnCommLog              As Boolean          ' Logの有無(True = 有り)
    lngSocketPort           As Long             ' Port番号
    strIpAddress            As String           ' Ip Address
    intReadRetry            As Integer          ' 読込リトライ回数
End Type

' Rep. 2015/10/06 by Y.Tanabe ***>
'' QRリーダー:IOSS社製
'Public Type IOSSInformationType
'    strIOSSType             As String           ' 機種
'    strIpAddress            As String           ' Ip Address
'    intLength               As Integer          ' 切り出し文字数
'End Type

Public Type IOSSInformationType
    intCount                As Integer          ' 数
    strIOSSType()           As String           ' 機種
    strIpAddress()          As String           ' Ip Address
    intQRLength             As Integer          ' QRコード読取データ切り出し文字数
    intWaferIDLength        As Integer          ' WaferID読取データ切り出し文字数
    intFrameIDLength        As Integer          ' FrameID読取データ切り出し文字数
    intSaveSupport          As Integer          ' 0:保存しない 1:保存する(画像取得可能機種のみ)
End Type
' <***

' LOGの設定
Public Type LogInformationType
    strTimeUpLogDir         As String           ' TimeUp Log出力ディレクトリ
    strStepLogDir           As String           ' Step Log出力ディレクトリ
    strEvtLogDir            As String           ' イベント Log出力ディレクトリ
    strOnErrLogDir          As String           ' On Error Log出力ディレクトリ
    strHostErrLogDir        As String           ' Hostエラー Log出力ディレクトリ
    strHostEvtLogDir        As String           ' Hostイベント Log出力ディレクトリ
    strLogFolderCopyDir     As String           ' Logフォルダコピー用ディレクトリ
    strLeazrCommLogDir      As String           ' Leazer通信Log出力ディレクトリ
    strRFIDCommLogDir       As String           ' RFID通信Log出力ディレクトリ
    strReaderBmpLogDir      As String           ' IOSS QRReaderビットマップログ
    ' Ins. 2015/10/06 by Y.Tanabe ***>
    lngReaderPicCapacity    As Long             ' QR保存画像 容量上限(GB)
    ' <***
End Type

' Host IP Address 自動設定
Public Type HostInformationType
    blnGetAutoIpAddress     As Boolean          ' True:ホスト側 IPアドレス自動取得
    strHostPCName           As String           ' ホスト側パソコン名
End Type

'----------------------------------------------------------------------------

Public Type SystemInformationType
    typEquipment    As EqipmentInformationType      ' 装置情報
    typMonitor      As MonitorInformationType       ' モニタ情報
    typFunction     As FunctionInformationType      ' システム構成 情報
    typCommPort     As CommPortInformationType      ' 通信ポート 情報
    typEq           As EqInformationType            ' Line項目 情報
    typRecipe       As RecipeInformationType        ' レシピー項目 情報
    typOther        As OtherInformationType         ' その他の設定
    typPLC          As PLCInformationType           ' PLC情報
    typLaserPort    As LaserPortType                ' Laser通信ポート 情報
    typRFIDPort()   As RFIDPortType                 ' RFID通信ポート 情報
    typLoadPort()   As LoadPortInformationType      ' ロードポート情報
    typPos()        As PositionInformationType      ' ポジション情報
    ' Rep. 2015/10/06 by Y.Tanabe ***>
    typIOSS         As IOSSInformationType          ' IOSS OCRタイプ情報
    ' <***
    typLOG          As LogInformationType           ' LOG 設定
    typWaferMax     As CassInformationType          ' ウェハ枚数最大値
    typeHostIp      As HostInformationType          ' ホスト情報
End Type

'============================================================================
'   変数宣言
'============================================================================
Public g_typSystemParam As SystemInformationType
'----------------------------------------------------------------------------

' システムパラメータの初期化
Public Function InitSystemInformation(ByVal strFilePass As String, _
                                      ByVal strFileName As String) As Boolean

    Dim bResult     As Boolean
    Dim intIp1      As Integer
    Dim intCount    As Integer
    Dim intCnt      As Integer
    Dim intPortMax  As Integer
    Dim intPosMax   As Integer
    Dim strData()   As String
    Dim strNumber   As String
    Dim strResult   As String
    Dim strFile     As String
    Dim strSection  As String
    Dim strEqNo     As String
    Dim strWork     As String

    bResult = True

    ' INI ファイ?名の定義
    strFile$ = strFilePass$ & strFileName$

    ' データの読?み
    intCount% = ReadTextToString%(strFile$, strData$())

    If intCount% > 0 Then
        GoSub LEqipmentInformationType      ' ?置情報
        GoSub LMonitorInformationType       ' ?ニタ情報
        GoSub LFunctionInformationType      ' システ?構成 情報
        GoSub LCommPortInformationType      ' 通信ポート 情報
        GoSub LLineInformationType          ' Line?目 情報
        GoSub LRecipeInformationType        ' ?シピー?目 情報
        GoSub LOtherInformationType         ' その他の設定
        GoSub LPLCInformationType           ' PLC設定
        GoSub LLaserPortType                '
        GoSub LLogInformationType           ' ?グディ?クト?
        GoSub LCasetteInfomationType
        GoSub LLoadPortInfomationType       ' ?ードポート情報
        GoSub LPositionInfomationType       ' ポジシ??情報
        GoSub LRFIDPortType                 ' RFID設定
        GoSub LIOSSInformationType          ' IOSS タイプ情報
        GoSub LHostIpInformationType        ' Host情報
    Else
        ' ?期化エ?ー
        bResult = False
    End If

    InitSystemInformation = bResult

    Exit Function

    ' ?置情報
LEqipmentInformationType:
    strSection$ = "[EQUIPMENT]"

    With g_typSystemParam.typEquipment

        strResult$ = GetIniFileString$(strSection$, "EquipmentName", strData$())
        .strEquipmentName$ = strResult$

        strResult$ = GetIniFileString$(strSection$, "EquipmentNo", strData$())
        .strEquipmentNo$ = strResult$
        
        strResult$ = GetIniFileString$(strSection$, "EquipmentModel", strData$())
        .strEquipmentModel$ = strResult$
'    ' allen new 20191111
'        strResult$ = GetIniFileString$(strSection$, "EquipmentProjectCode", strData$())
'        .strEquipmentProjectCode$ = strResult$
    End With

    Return

    ' ?ニタ情報
LMonitorInformationType:
    strSection$ = "[MONITOR]"

    With g_typSystemParam.typMonitor

        strResult$ = GetIniFileString$(strSection$, "MonitorName", strData$())
        .strMonitorName$ = strResult$
    End With

    Return

    ' システ?構成 情報
LFunctionInformationType:
    strSection$ = "[FUNCTION]"

    With g_typSystemParam.typFunction
        strResult$ = GetIniFileString$(strSection$, "AccountSupport", strData$())
        .intAccountSupport% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "ClockSettingSupport", strData$())
        .intClockSettingSupport% = CInt("0" & strResult$)

        strResult$ = GetIniFileString$(strSection$, "SecsSuport", strData$())
        .intSecsSuport% = CInt("0" & strResult$)

        strResult$ = GetIniFileString$(strSection$, "HsmsSuport", strData$())
        .intHsmsSuport% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "DBSuport", strData$())
        .intDBSuport% = CInt("0" & strResult$)

        strResult$ = GetIniFileString$(strSection$, "UPSService", strData$())
        .intUPSService% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "RFIDSuport", strData$())
        .intRFIDSupport% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "OHTSuport", strData$())
        .intOHTSupport% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "QRReaderSupport", strData$())
        .intQRReaderSupport% = CInt("0" & strResult$)
        
        ' Ins. 2015/10/06 by Y.Tanabe ***>
        strResult$ = GetIniFileString$(strSection$, "WaferIDReaderSupport", strData$())
        .intWaferIDReaderSupport% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "FrameIDReaderSupport", strData$())
        .intFrameIDReaderSupport% = CInt("0" & strResult$)
        ' <***
        
        strResult$ = GetIniFileString$(strSection$, "ExTimeFormat", strData$())
        .intExTimeFormat% = CInt("0" & strResult$)
    End With

    Return

    ' 通信ポート 情報
LCommPortInformationType:
    strSection$ = "[COM_PORT]"

    With g_typSystemParam.typCommPort
        strResult$ = GetIniFileString$(strSection$, "SecsPort", strData$())
        .intSecsPort% = CInt("0" & strResult$)
    End With

    Return

    ' ポジシ???目 情報
LLineInformationType:
    strSection$ = "[LINE]"

    With g_typSystemParam.typEq
        strResult$ = GetIniFileString$(strSection$, "LineCount", strData$())
        .intEqCount% = CInt("0" & strResult$)
    End With

    Return

    ' ?シピー?目 情報
LRecipeInformationType:
    strSection$ = "[RECIPE]"

    With g_typSystemParam.typRecipe

        ' ?シピ種別?
        strResult$ = GetIniFileString$(strSection$, "RecipeTypeCount", strData$())
        .intRecipeTypeCount% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "RecipeMax", strData$())
        .intRecipeMax% = CInt("0" & strResult$)
    
        strResult$ = GetIniFileString$(strSection$, "RecipeUnit", strData$())
        .intRecipeUnit% = CInt("0" & strResult$)
    End With

    Return

    ' カセット 情報
LCasetteInfomationType:
    strSection$ = "[CASSETTE]"
    
    With g_typSystemParam.typWaferMax
        
        strResult$ = GetIniFileString$(strSection$, "Cassette1MaxCount", strData$())
        .intMaxWafer%(0) = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "Cassette2MaxCount", strData$())
        .intMaxWafer%(1) = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "Cassette3MaxCount", strData$())
        .intMaxWafer%(2) = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "Cassette4MaxCount", strData$())
        .intMaxWafer%(3) = CInt("0" & strResult$)
                
        strResult$ = GetIniFileString$(strSection$, "TotalMaxCount", strData$())
        .intTotalMax% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "PortCount", strData$())
        .intPortCount% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "WaferIDUse", strData$())
        .intWaferIdUse% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "GlassIDUse", strData$())
        .intGlassIdUse% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "WaferCountUse", strData$())
        .intWaferCountUse% = CInt("0" & strResult$)
    
        strResult$ = GetIniFileString$(strSection$, "LotMax", strData$())
        .intLotMax% = CInt("0" & strResult$)

        strResult$ = GetIniFileString$(strSection$, "StageMax", strData$())
        .intStageMax% = CInt("0" & strResult$)
    End With
    
    Return

LLoadPortInfomationType:
                
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
                
    If intPortMax% > 0 Then
        ReDim g_typSystemParam.typLoadPort(1 To intPortMax%)
        
        For intIp1% = 1 To intPortMax%
            strSection$ = "[LOADPORT_" & Format$(intIp1%, "00") & "]"
        
            With g_typSystemParam.typLoadPort(intIp1%)
                strResult$ = GetIniFileString$(strSection$, "PortNumber", strData$())
                .intPortNum% = CInt("0" & strResult$)

                .strPortName$ = GetIniFileString$(strSection$, "PortNames", strData$())
                
                strResult$ = GetIniFileString$(strSection$, "PortKind", strData$())
                .intPortKind% = CInt("0" & strResult$)
                
                strResult$ = GetIniFileString$(strSection$, "PortGroup", strData$())
                .intPortGroup% = CInt("0" & strResult$)
                
                strResult$ = GetIniFileString$(strSection$, "PosKind", strData$())
                .intPosKind% = CInt("0" & strResult$)
                
                strResult$ = GetIniFileString$(strSection$, "PosIndex", strData$())
                .intPosIndex% = CInt("0" & strResult$)
                
                strResult$ = GetIniFileString$(strSection$, "HostPortID", strData$())
                .intHostPortID% = CInt("0" & strResult$)
                
                ' Ins. 2014/10/09 by Y.Tanabe ***>
                strResult$ = GetIniFileString$(strSection$, "CarrierType", strData$())
                .intCarrierType% = CInt("0" & strResult$)
                ' <***
            End With

        Next intIp1%
        
    End If
    
    Return

LPositionInfomationType:
                
    intPosMax% = g_typSystemParam.typWaferMax.intStageMax%

    If intPosMax% > 0 Then
        ReDim g_typSystemParam.typPos(1 To intPosMax%)
        
        For intIp1% = 1 To intPosMax%
            strSection$ = "[POS_" & Format$(intIp1%, "00") & "]"
        
            With g_typSystemParam.typPos(intIp1%)
                .strPosName$ = GetIniFileString$(strSection$, "PosName", strData$())
                
                strResult$ = GetIniFileString$(strSection$, "PosKind", strData$())
                .intPosKind% = CInt("0" & strResult$)
                
                strResult$ = GetIniFileString$(strSection$, "PosIndex", strData$())
                .intPosIndex% = CInt("0" & strResult$)
            End With

        Next intIp1%
        
    End If
    
    Return

LRFIDPortType:
    
    intCnt% = g_typSystemParam.typWaferMax.intPortCount%
    
    ReDim g_typSystemParam.typRFIDPort(1 To intCnt%)

    For intIp1% = 1 To intCnt%
        strSection$ = "[RFID_PORT_" & Format(intIp1%, "00") & "]"
    
        With g_typSystemParam.typRFIDPort(intIp1%)
            strResult$ = GetIniFileString$(strSection$, "IpAddress", strData$())
            .strIpAddress$ = Trim(strResult$)
            
            strResult$ = GetIniFileString$(strSection$, "SocketPort", strData$())
            .lngSocketPort& = CLng("0" & strResult$)
    
            strResult$ = GetIniFileString$(strSection$, "LogOnOff", strData$())

            If Trim$(strResult$) = "True" Then
                .blnCommLog = True
            Else
                .blnCommLog = False
            End If
            
            strResult$ = GetIniFileString$(strSection$, "ReadRetryCount", strData$())
            .intReadRetry% = CInt("0" & strResult$)
            
        End With

    Next intIp1%

    Return

    ' その他の設定
LOtherInformationType:
    strSection$ = "[OTHER]"

    With g_typSystemParam.typOther

        strResult$ = GetIniFileString$(strSection$, "StartupBilingal", strData$())
        .intBilingal% = CInt("0" & strResult$)

        strResult$ = GetIniFileString$(strSection$, "AutoLogin", strData$())

        If CInt("0" & strResult$) <> 0 Then
            .blnAutoLogin = True
        Else
            .blnAutoLogin = False
        End If
        
        strResult$ = GetIniFileString$(strSection$, "AutoLoginAccount", strData$())
        .strAutoLoginAccount$ = Trim$(strResult$)

        strResult$ = GetIniFileString$(strSection$, "NoShutdown", strData$())

        If CInt("0" & strResult$) <> 0 Then
            .blnNoShutDown = True
        Else
            .blnNoShutDown = False
        End If

    End With

    Return

    ' PLC設定
LPLCInformationType:
    strSection$ = "[PLC]"

    With g_typSystemParam.typPLC
        strResult$ = GetIniFileString$(strSection$, "PLCConnectCount", strData$())
        .intPLCConnectCount% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "IpAddress", strData$())
        .strIpAddress$ = Trim(strResult$)
    End With

    Return

LLaserPortType:
    strSection$ = "[LASER_PORT]"

    With g_typSystemParam.typLaserPort
        strResult$ = GetIniFileString$(strSection$, "IpAddress", strData$())
        .strIpAddress$ = Trim(strResult$)

        strResult$ = GetIniFileString$(strSection$, "SocketPort", strData$())
        .lngSocketPort& = CLng("0" & Trim(strResult$))

        strResult$ = GetIniFileString$(strSection$, "LogOnOff", strData$())

        If Trim$(strResult$) = "True" Then
            .blnCommLog = True
        Else
            .blnCommLog = False
        End If
        
        ' Ins. 2015/11/19 by Y.Tanabe ***>
        strResult$ = GetIniFileString$(strSection$, "DecimalCharComma", strData$())

        If CInt("0" & strResult$) <> 0 Then
            .blnDecimalCharComma = True
        Else
            .blnDecimalCharComma = False
        End If

        ' <***
    End With

    Return

    ' ?グ設定
LLogInformationType:
    strSection$ = "[LOG]"
    
    If Dir(SYS_LOG_DIR$, vbDirectory) = "" Then
        Call MkDir(SYS_LOG_DIR$)
    End If
    
    If Dir(SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$, vbDirectory) = "" Then
        Call MkDir(SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$)
    End If
    
    If Dir(SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & SYS_TMP_DIR$, vbDirectory) = "" Then
        Call MkDir(SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & SYS_TMP_DIR$)
    End If

    With g_typSystemParam.typLOG
        ' TimeUp Log出力ディ?クト?
        strResult$ = GetIniFileString$(strSection$, "TimeUpLog", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strTimeUpLogDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If

        ' Step Log出力ディ?クト?
        strResult$ = GetIniFileString$(strSection$, "StepLog", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strStepLogDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If
        
        ' Event Log出力ディ?クト?
        strResult$ = GetIniFileString$(strSection$, "EventLog", strData$())

        If Right$(strResult$, 1) = "\" Then
            strResult$ = Left(strResult$, Len(strResult$) - 1)
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strEvtLogDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If
        
        ' On Error Log出力ディ?クト?
        strResult$ = GetIniFileString$(strSection$, "OnErrLog", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strOnErrLogDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If

        ' Hostエ?ー Log出力ディ?クト?
        strResult$ = GetIniFileString$(strSection$, "HostErrLog", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strHostErrLogDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If

        ' Hostイベ?ト Log出力ディ?クト?
        strResult$ = GetIniFileString$(strSection$, "HostEvtLog", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strHostEvtLogDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If

        ' Logフォ?ダコピー用ディ?クト?
        strResult$ = GetIniFileString$(strSection$, "LogFolderCopy", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strLogFolderCopyDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If

        strResult$ = GetIniFileString$(strSection$, "LeazrCommLog", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strLeazrCommLogDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If

        ' RFID通信?グ出力ディ?クト?
        strResult$ = GetIniFileString$(strSection$, "RFIDCommLog", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strRFIDCommLogDir$ = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If
        
        ' QR?ーダー ビットマップ?グ
        strResult$ = GetIniFileString$(strSection$, "ReaderBmpLog", strData$())

        If Right$(strResult$, 1) <> "\" Then
            strResult$ = strResult$ & "\"
        End If

        strResult$ = SYS_LOG_DIR$ & SYS_LINECTRLLOG_DIR$ & strResult$
        .strReaderBmpLogDir = strResult$

        If Dir(strResult$, vbDirectory) = "" Then
            Call MkDir(strResult$)
        End If
        
        ' Ins. 2015/10/06 by Y.Tanabe ***>
        strResult$ = GetIniFileString$(strSection$, "ReaderPicCapacity", strData$())
        .lngReaderPicCapacity = CLng("0" & Trim(strResult$))
        ' <***
    End With

    Return

LHostIpInformationType:

    strSection$ = "[HOST]"

    With g_typSystemParam.typeHostIp
        ' Host側 IPアド?ス自動取得有無
        strResult$ = GetIniFileString$(strSection$, "GetAutoIpAddress", strData$())

        If CInt("0" & strResult$) <> 0 Then
            .blnGetAutoIpAddress = True
        Else
            .blnGetAutoIpAddress = False
        End If
        
        .strHostPCName$ = GetIniFileString$(strSection$, "HostPCName", strData$())
        
    End With

    Return

    ' Ins. GEM300対? QR?ーダー:IOSS社製 ===>
LIOSSInformationType:
    strSection$ = "[IOSS_READER]"

    With g_typSystemParam.typIOSS
        strResult$ = GetIniFileString(strSection, "ReaderConnectCount", strData())
        .intCount = CInt("0" & strResult)
        Erase .strIpAddress()

        If .intCount > 0 Then
            ReDim .strIpAddress(1 To .intCount) As String
            ReDim .strIOSSType(1 To .intCount) As String

            For intIp1 = 1 To .intCount
                strNumber = Format(intIp1, "00")
                strResult = GetIniFileString(strSection, "IpAddress_" & strNumber, strData())
                .strIpAddress(intIp1) = strResult
                strResult = GetIniFileString(strSection, "IOSSType_" & strNumber, strData())
                .strIOSSType(intIp1) = strResult
            Next intIp1

        End If
        
        strResult$ = GetIniFileString$(strSection$, "QRLength", strData$())
        .intQRLength% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "WaferIDLength", strData$())
        .intWaferIDLength% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "FrameIDLength", strData$())
        .intFrameIDLength% = CInt("0" & strResult$)
        
        strResult$ = GetIniFileString$(strSection$, "SaveSupport", strData$())
        .intSaveSupport = CInt("0" & strResult$)
    End With

    ' <***
    Return

End Function
'----------------------------------------------------------------------------

' HOST接続設定 有無
Public Function IsHostSupport() As Boolean
    Dim blnRet      As Boolean
    
    blnRet = False

    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        blnRet = True
    End If
    
    IsHostSupport = blnRet
End Function

' Glassサイズ名を取得する
Public Function GetGlassSizeName(ByVal lngRcpNum As Long) As String
    Dim lngRcpType      As Long
    Dim strName         As String

    strName$ = ""
    If lngRcpNum& > 0 Then
    
        Call RecipeTypeGetByRcpNum&(lngRcpNum&, lngRcpType&)
        
        Select Case g_typSystemParam.typEquipment.strEquipmentModel
        Case "8101"
            If lngRcpType& = 1 Then
                strName$ = "6 Inch"
            Else
                strName$ = "8 Inch"
            End If
            
        Case "12102"
            ' Ins. 2015/11/30 by Y.Tanabe ***>
            If g_typSystemParam.typRecipe.intRecipeTypeCount = 1 Then
                strName$ = "12 Inch"
            Else
            ' <***
                If lngRcpType& = 1 Then
                    strName$ = "8 Inch"
                Else
                    strName$ = "12 Inch"
                End If
            ' Ins. 2015/11/30 by Y.Tanabe ***>
            End If
            ' <***
        End Select
    
    End If
    
    GetGlassSizeName$ = strName$
End Function

