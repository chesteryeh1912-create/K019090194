Attribute VB_Name = "MonitorMapDefineModule"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ MonitorMapDefineModule ]
'
'           モニタで使用する内部データＭＡＰを定義する。
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2000/05/03
'                                  Code-By  K.Hirose
'                             2nd-Revision  2000/10/13
'                                  Code-By  H.Tozawa
'                             3rd-Revision  2007/02/13
'                                  Code-By  T.Moriyama
'                             4th-Revision  2007/06/01
'                                  Code-By  Hideharu Tozawa
'
'============================================================================
Option Explicit

'============================================================================
'  定数宣言
'============================================================================
' 20200218 allen for alarm extend
Public Const SYS_PLC_ALARM_BIT      As Integer = 16     ' Alarm点数
' Rep. 2015/10/05 by Y.Tanabe ***> アラーム拡張により変更(Infineon Dresden FDM1 4Port仕様)
'Public Const SYS_EQ_ALARM_MAX       As Integer = 25
Public Const SYS_EQ_ALARM_MAX       As Integer = 8      ' 8Word固定(変更禁止)
Public Const SYS_EQ_ALARM_FILE_MAX  As Integer = 9  '6      ' 6ﾌｧｲﾙ固定(変更禁止)   ' 20200213 allen modify
' <***
Public Const SYS_ALARM_MAX          As Integer _
    = SYS_PLC_ALARM_BIT% * SYS_EQ_ALARM_MAX%           ' Alarm点数(全体)
'============================================================================
'  enum宣言
'============================================================================

'============================================================================
'   Read/Write Request構造体
'============================================================================
Public Type LinkRelayReadType
    blnDummyReq             As Boolean      ' ?????               読込要求
End Type

Public Type LinkRelayWriteType
    blnAllClearReq          As Boolean      ' 全てOFF             書込要求
    blnAutoRunReq           As Boolean      ' 自動起動要求        書込要求
    blnEqInitReq            As Boolean      ' 装置初期化要求      書込要求
    blnAlarmResetReq        As Boolean      ' AlarmReset          書込要求
    blnBuzzerStopReq        As Boolean      ' BuzzerStop          書込要求
    blnTapeSwReq            As Boolean      ' TapeSw              書込要求
    blnHostSgnlResetReq     As Boolean      ' SgnlTower(byHost)ﾘｾｯﾄ 書込要求
    blnSgnlBuzOnReq         As Boolean      ' BuzzerOn要求        書込要求
    blnSgnlRedOnReq         As Boolean      ' RedOn要求           書込要求
    blnSgnlGrnOnReq         As Boolean      ' GreenOn要求         書込要求
    blnSgnlYelOnReq         As Boolean      ' YellowOn要求        書込要求
    blnSgnlRedOffReq        As Boolean      ' RedOff要求          書込要求
    blnSgnlGrnOffReq        As Boolean      ' GreenOff要求        書込要求
    blnSgnlYelOffReq        As Boolean      ' YellowOff要求       書込要求
    blnSgnlBluOnReq         As Boolean      ' BlueOn要求          書込要求
    blnSgnlBluOffReq        As Boolean      ' BlueOff要求         書込要求
    blnCountResetReq        As Boolean      ' ピールカウンタリセット要求
    blnHostStopReq          As Boolean      ' Stop(byHost)        書込要求
    blnHostPauseReq         As Boolean      ' S2F41 Pause要求     書込要求
    blnHostResumeReq        As Boolean      ' Resume要求        　書込要求

    blnAllClear2Req         As Boolean      ' 全てOFF             書込要求
    blnStart1Req            As Boolean      ' 新規着工要求1       書込要求
    blnStart2Req            As Boolean      ' 新規着工要求2       書込要求
    blnCancel1Req           As Boolean      ' 着工ｷｬﾝｾﾙ要求1      書込要求
    blnCancel2Req           As Boolean      ' 着工ｷｬﾝｾﾙ要求2      書込要求
    blnRestartReq           As Boolean      ' 継続着工要求        書込要求
    blnStart3Req            As Boolean      ' 払出着工要求        書込要求
    blnNumError1Req         As Boolean      ' 新規着工枚数不一致1 書込要求
    blnNumError2Req         As Boolean      ' 新規着工枚数不一致2 書込要求
    blnQrCompleteReq        As Boolean      ' QRｺｰﾄﾞｾｯﾄ完了       書込要求

    blnAllClear3Req         As Boolean      ' 全てOFF             書込要求
    blnErrRetryReq          As Boolean      ' リトライ            書込要求
    blnErrContinueReq       As Boolean      ' 続行                書込要求
    blnErrForceReq          As Boolean      ' 強制続行            書込要求
    blnErrStopReq           As Boolean      ' ストップ            書込要求
    lngErrRecoverALID       As Long         ' ﾘﾄﾗｲ/続行/強制/ｽﾄｯﾌﾟの対象ｱﾗｰﾑID
    blnAllClear4Req         As Boolean      ' 全てOFF             書込要求
    blnQrErrRetryReq        As Boolean      ' リトライ            書込要求
    blnQrErrContinueReq     As Boolean      ' 続行                書込要求
    blnQrErrBackReq         As Boolean      ' カセット収納        書込要求
    blnAllClear5Req         As Boolean      ' 全てOFF             書込要求
    blnAlignErrRetryReq     As Boolean      ' リトライ            書込要求
    blnAlignErrContinueReq  As Boolean      ' 続行                書込要求
    blnAlignErrBackReq      As Boolean      ' カセット収納        書込要求
    blnAllClear6Req         As Boolean      ' 全てOFF             書込要求
    blnPlErrRetryReq        As Boolean      ' リトライ            書込要求
    blnPlErrContinueReq     As Boolean      ' 続行                書込要求
    blnPlErrBackReq         As Boolean      ' カセット収納        書込要求
    blnAllClear11Req         As Boolean     ' 全てOFF             書込要求
    blnWaferIDErrRetryReq    As Boolean     ' リトライ            書込要求
    blnWaferIDErrContinueReq As Boolean     ' 続行                書込要求
    blnWaferIDErrBackReq     As Boolean     ' カセット収納        書込要求
    blnAllClear12Req         As Boolean     ' 全てOFF             書込要求
    blnFrameIDErrRetryReq    As Boolean     ' リトライ            書込要求
    blnFrameIDErrContinueReq As Boolean     ' 続行                書込要求
    blnFrameIDErrBackReq     As Boolean     ' カセット収納        書込要求
    
    ' Ins. 2015/12/04 by Y.Tanabe ***>
    blnAllClearIDAns        As Boolean
    blnQRCodeOK             As Boolean
    blnQRCodeNG             As Boolean
    blnQRCodeMatchNG        As Boolean
    blnWaferIDOK            As Boolean
    blnWaferIDNG            As Boolean
    blnWaferIDMatchNG       As Boolean
    blnFrameIDOK            As Boolean
    blnFrameIDNG            As Boolean
    blnFrameIDMatchNG       As Boolean
    blnFrameIDHostCheck     As Boolean
    ' <***
    
    blnAllClear7Req         As Boolean      ' 全てOFF             書込要求
    blnDataClearSetReq      As Boolean      ' データクリア要求    書込要求
    blnDataClearRstReq      As Boolean      ' データクリア完了    書込要求
    
    intSetStageStatusReq    As Integer      ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ          書込要求
    intSetStageStatusReqD1  As Integer      ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ          Data1(Stage)
    intSetStageStatusReqD2  As Integer      ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ          Data2(StatusNo)
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    intSetDataMoveReq       As Integer      ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ          書込要求
    intSetReqSource         As Integer      ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ          移動元
    intSetReqDestination    As Integer      ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ          移動先
    ' <***
    intSetTeachingReq       As Integer      ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ書込     書込要求
    intSetParameterReq      As Integer      ' ﾊﾟﾗﾒｰﾀ書込          書込要求
    intSetParaTimerReq      As Integer      ' ﾊﾟﾗﾒｰﾀ(ﾀｲﾏ)書込     書込要求
    intSetRecipeReq         As Integer      ' ﾚｼﾋﾟﾃﾞｰﾀ書込        書込要求
    intSetSysParaReq        As Integer      ' ｼｽﾊﾟﾗﾃﾞｰﾀ書込       書込要求
    strSetStartDataReqErr   As String       ' 着工データ書込      異常情報

    intPCAlarmClearReq      As Integer      ' PCｱﾗｰﾑﾘｾｯﾄ要求      要求
    intSetPLCDataSetReq     As Integer      ' ﾃﾞｰﾀｾｯﾄ要求         要求
    intSetLsrPowerCheckReq  As Integer      ' ﾚｰｻﾞ出力測定        要求
    intSetPLCLeazerFileReq  As Integer      ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ要求     要求
    intSetPLCTeachingReq    As Integer      ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ読取要求 要求
    intSetPLCParameterReq   As Integer      ' ﾊﾟﾗﾒｰﾀ読取要求      要求
    intSetPLCLaserFeedback  As Integer      ' ﾚｰｻﾞｰﾃﾞｰﾀのﾌｨｰﾄﾞﾊﾞｯｸ処理ｽﾃｯﾌﾟ値
    intSetPLCRobtRecipeReq  As Integer      ' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ要求処理  要求
    intGetPLCIRLampDatReq   As Integer      ' IR Lamp読取要求処理  要求
    intGetPLCPressureDatReq As Integer      ' 圧力読取要求処理     要求
    intGetPLCThicknessDatReq    As Integer  ' TAIKO厚み測定値読取要求処理 要求
    intSetWaferRptClearReq  As Integer      ' 基板報告ｴﾘｱ初期化    要求
    intSetWaferClearIndex   As Integer      ' 基板報告初期化ｲﾝﾃﾞｯｸｽ
    intSetWaferOutChgReq    As Integer      ' 基板取出指示変更    要求
    intSetWaferOutChgIndex  As Integer      ' 基板取出指示変更ｲﾝﾃﾞｯｸｽ
    ' Ins. 2015/11/26 by Y.Tanabe ***>
    intALHistorySaveIndex   As Integer      ' Alignment履歴保存ｲﾝﾃﾞｯｸｽ
    intLSHistorySaveIndex   As Integer      ' Laser履歴保存ｲﾝﾃﾞｯｸｽ
    intPLHistorySaveIndex   As Integer      ' Peel履歴保存ｲﾝﾃﾞｯｸｽ
    ' <***
    ' Ins. 2015/12/01 by Y.Tanabe ***>
    intCJAllClearIndex      As Integer
    ' <***
    
'<--- ins. 2018/12/11 J.Hsieh
    blnAllClearReqTape      As Boolean
    blnTapeLengthReset      As Boolean
' --->

    'akliu20240822 insert CCD step
    intSetPLC_CCD_FileReq  As Integer

End Type

'============================================================================
'   イベント関係 構造体
'============================================================================
' Scan毎に更新されるFlag(Scan EndでClearされるFlag)
Public Type SysMonitorScanEventType

    strSystemDate           As String       ' モニタ標準日付
    strSystemTime           As String       ' モニタ標準時
    intWeek                 As Integer      ' モニタ標準曜日
                                            ' 0 : Sun ～ 7 : Sat
End Type

' Scanにまたがり保持されるFlag(Scan EndでClearされないFlag)
Public Type SysMonitorSystemEventType
    ' *** MainLoop外部から指示可能なFlag
    blnClockUpdate          As Boolean      ' Clock Update
    lngClockTick            As Long         ' Interface Check Clock
End Type

'============================================================================
'   ＰＬＣからの情報 構造体
'============================================================================
Public Type AlarmRelayDataType
    intAlarmRelay()          As Integer
End Type

'============================================================================
'   アラーム処理 構造体
'============================================================================
Public Type SysAlarmDataType
    blnMPlc                 As Boolean

    typArmList              As AlarmListFileType

    strOnTime               As String
    strOffTime              As String
    strDispOnTime           As String
End Type

Public Type SysAlarmEventType
    intOnCount              As Integer
    typData(1 To SYS_ALARM_MAX%) _
                            As SysAlarmDataType
End Type

Public Type SysAlarmDummy                              ' 未定義アラーム保存データ構造
    intAlarmBitBase(1 To SYS_ALARM_MAX%) As Boolean    ' 0,1 アラーム発生状況
    intAlarmBitData(1 To SYS_ALARM_MAX%) As Integer    ' 0:OFF 1:New-OFF 2:New-ON 3:ON
    lngAlarmCode(1 To SYS_ALARM_MAX%)    As Long       ' アラームコード
End Type

Public intMyTaskID          As Integer
Public intNowBilingalFlag   As Integer      ' 現在の表示モード
'----------------------------------------------------------------------------
