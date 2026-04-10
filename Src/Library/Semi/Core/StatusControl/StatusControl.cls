VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "StatusControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False




' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｽﾃｰﾀｽ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：StatusControl.cls
' ﾌｧｲﾙの説明：ｼｽﾃﾑ全体のｽﾃｰﾀｽを掌握管理する機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/13 By T.Tometsuka. 設計
'                       Rev 00      2009/03/27 By T.Tometsuka. ﾘﾘｰｽ
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | このソフトウェアの著作権は、セファテクノロジー株式会社にあります。 |
' | セファテクノロジー株式会社の書面による許諾を受けることなく、       |
' | 複写・転載・転用すること、複製する事、及び配布する事は禁止します。 |
' | このソフトウェアに搭載された機能・情報の使用による第三者の         |
' | 特許権・実用新案権・意匠権・著作権の侵害について、                 |
' | 弊社はその責任を負いません。                                       |
' | このソフトウェアに搭載された機能・内容は、特に理由を定める事や 、  |
' | 予告する事なく将来変更する場合があります。                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_PortNum
    Port1 = 1                       ' Load Port1
    Port2                           ' Load Port2
    Port3                           ' Load Port3
    Port4                           ' Load Port4
    Port5                           ' Load Port5
    Port6                           ' Load Port6
End Enum

' 装置コントロール状態
Public Enum E_ControlState
    EqOffLine = 1                   ' 1:装置オフライン
    AttemptOnLine                   ' 2:オンライン確立試行
    HostOffLine                     ' 3:ホストオフライン
    OnLine_Local                    ' 4:オンラインローカル
    OnLine_Remote                   ' 5:オンラインリモート
End Enum

' 装置状態
Public Enum E_EQState
    EqManual = 0                    ' 0:装置手動モード
    EqAuto                          ' 1:装置自動モード
End Enum

' 装置プロセス状態
Public Enum E_EQProcessState
    EqInit = 0                      ' 0:装置の初期化状態
    EqIdle                          ' 1:装置待機状態
    EqSetUp                         ' 2:プロセスに必要な準備をしている状態
    EqReady                         ' 3:プロセス開始待ちの状態
    EqExecuting                     ' 4:プロセス実行中の状態
    EqPause                         ' 5:一時停止状態
End Enum

' ﾎﾟｰﾄ関連付け状態
Public Enum E_CarrierAssociation
    NoState = -1                    ' -1:状態なし
    NotAssociated = 0               '  0:ロードポートとキャリアの関連づけがない状態
    Associated                      '  1:ロードポートとキャリアの関連づけがある状態
End Enum

' ﾎﾟｰﾄ予約状態
Public Enum E_PortReserveState
    NoState = -1                    ' -1:状態なし
    NotReserved = 0                 '  0:ロードポートが予約されていない状態
    Reserved                        '  1:ロードポートが予約されている状態
End Enum

' LOAD PORT TRANSFER
Public Enum E_LP_Service
    NoState = 0                     ' 0:状態なし
    OutOfService                    ' 1:OUT OF SERVICE
    InService_NoState               ' 2:IN SERVICE
    TransferBlocked                 ' 3:TRANSFER BLOCKED
    TransferReady                   ' 4:TRANSFER READY
    ReadyToLoad                     ' 5:READY TO LOAD
    ReadyToUnload                   ' 6:READY TO UNLOAD
End Enum

' ﾛｰﾄﾞﾎﾟｰﾄ搬送状態
Public Enum E_LP_TransferState
    NoState = -1                    ' -1:状態なし
    OutOfService = 0                '  0:ポート使用不可状態
    TransferBlocked                 '  1:「ReadyToLoad」でも「ReadyToUnload」でもない状態
    ReadyToLoad                     '  2:キャリア受け入れ可能状態
    ReadyToUnload                   '  3:キャリア取り出し可能状態
End Enum

' ｱﾗｰﾑ発生状態
Public Enum E_AlarmState
    AlarmRelease = 0                ' アラーム解除
    AlarmOccur                      ' アラーム発生
End Enum

' ｼｸﾞﾅﾙﾀﾜｰﾗｲﾄｶﾗｰ
Public Enum E_SignalColor
    LightRed = 1                    ' シグナルライト赤
    LightYellow                     ' シグナルライト黄
    LightGreen                      ' シグナルライト緑
    LightBlue                       ' シグナルライト青
    LightMax = 4
End Enum

' ｼｸﾞﾅﾙﾀﾜｰﾗｲﾄ状態
Public Enum E_SignalLightStatus
    LightsOut = 0                   ' 消灯
    Lighting                        ' 点灯
    Blink                           ' 点滅
End Enum

' ﾎﾟｰﾄｱｸｾｽﾓｰﾄﾞ状態
Public Enum E_AccessModeState
    NoState = -1                    ' -1:状態なし
    AccessModeManual = 0            '  0:手動搬送状態(OHTを使用できない状態)
    AccessModeAuto                  '  1:自動搬送状態(OHTを使用できる状態)
End Enum

' Clamp状態
Public Enum E_ClampState
    Unclamp = 0                     ' 0:キャリアをクランプしていない状態
    Clamp                           ' 1:キャリアをクランプしている状態
End Enum

' Dock状態
Public Enum E_DockState
    NoState = -1                    ' -1: 状態なし(キャリアが置かれていない状態)
    Undock = 0                      '  0:キャリアをドックしていない状態
    Dock                            '  1:キャリアをドックしている状態
End Enum

' RFID使用状態
Public Enum E_RFIDState
    Unuse = 0                       ' 0:RFIDを使用していない状態
    Use                             ' 1:RFIDを使用している状態
End Enum

' キャリアID状態
Public Enum E_CarrierIDStatus
    NoState = -1                    ' -1:状態なし
    ID_NotRead = 0                  '  0:キャリアIDが読み取られていない状態
    WaitingForHost                  '  1:キャリアID読み取り中または照合中状態
    ID_VerificationOK               '  2:キャリアID照合成功状態
    ID_VerificationFailed           '  3:キャリアID照合失敗状態
End Enum

' Opener Door状態
Public Enum E_OpenerState
    DoorClose = 0                   ' 0:オープナーのドアを閉じている状態
    DoorOpen                        ' 1:オープナーのドアを開けている状態
End Enum

' ｽﾛｯﾄﾏｯﾌﾟ状態
Public Enum E_SlotMapState
    NoState = -1                    ' -1:状態なし
    SlotMap_NotRead = 0             '  0:スロットマップが読み取られていない状態
    WaitingForHost                  '  1:スロットマップ読み取り中または照合中状態
    SlotMap_VerificationOK          '  2:スロットマップID照合が成功した状態
    SlotMap_VerificationFailed      '  3:スロットマップID照合が失敗した状態
End Enum

' SlotMap
Public Enum E_SlotMap
    NoState = -1                    ' -1:状態なし
    Undefined = 0                   '  0:不確定
    eEmpty                          '  1:基板なし
    NotEmpty                        '  2:検出できない装置の場合で使用される(この値は使用しない)
    CorrectlyOccupied               '  3:正常に検出できた
    DoubleSlotted                   '  4:ダブルスロット
    CrossSlotted                    '  5:クロススロット
End Enum

' SlotMapNotReadからWaitingForHostへ移行した理由
Public Enum E_Reason
    NoState = -1                    ' -1:状態なし
    VerfNeeded = 0                  '  0:検証必要        (Verification Needed)
    VerByEqUnsuccessful             '  1:装置による検証  (Verification By Equipment Unsuccessful)
    ReadFail                        '  2:読み取り失敗
    ImproperSubstratePosition       '  3:不適当な基板位置(Improper Substrate Position)
End Enum

' ｷｬﾘｱｱｸｾｽ状態
Public Enum E_CarrierAccessState
    NoState = -1                    ' -1:状態なし
    NotAccessed = 0                 '  0:キャリアへのアクセスが始まっていない状態
    InAccess                        '  1:キャリアへのアクセス中状態
    CarrierComplete                 '  2:キャリアへのアクセス終了状態
    CarrierStopped                  '  3:キャリアへのアクセス異常状態
End Enum

' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞ状態
Public Enum E_CJ_State
    NoState = -1                    ' -1:状態なし
    Queued = 0                      '  0:コントロールジョブが生成された状態
    Selected                        '  1:コントロールジョブが予約された状態
    WaitingForStart                 '  2:手動またはHOSTからの始動命令を待っている状態
    Executing                       '  3:プロセスジョブが利用可能と確認できた状態
    Paused                          '  4:コントロールジョブが中断している状態
    Complete                        '  5:コントロールジョブが完了した状態
End Enum

' コントロールジョブ終了状態
Public Enum E_CJCompleteState
    NoState = 0                     ' 0:状態なし
    PJCompleted                     ' 1:PJComplete
    Recv_CJStop                     ' 2:CJStopコマンド受信
    Recv_CJAbort                    ' 3:CJAbortコマンド受信
End Enum

' ﾌﾟﾛｾｽｼﾞｮﾌﾞ状態
Public Enum E_PJ_State
    NoState = -1                    ' -1:状態なし
    Queued = 0                      '  0:プロセスジョブを受け付けた状態
    SettingUp                       '  1:プロセスジョブがキーに作成されている状態
    WaitingForStart                 '  2:手動スタート待ちの状態
    Processing                      '  3:プロセスが開始した状態
    ProcessComplete                 '  4:プロセスが完了した状態
    Reserved                        '  5:(予約)
    Pausing                         '  6:一時停止中の状態
    Paused                          '  7:STOPまたはABORTコマンドを待っている状態
    Stopping                        '  8:プロセス停止処理中の状態
    Aborting                        '  9:実行中の処理を直ちに終了する状態
    Stopped                         ' 10:STOPPINGの最終状態
    Aborted                         ' 11:APORTINGの最終状態
End Enum

' スロット内の基板ステータス
Public Enum E_SlotMaterialStatus
    NoMaterial = 0                  ' 基板なし
    MappingOK                       ' マッピング完了
    Processing                      ' 処理中
    NGWafer                         ' 処理NG ウェハ
    AlignmentOK                     ' アライメント完了
    QRReadOK                        ' QRコード読取完了
    LaserOK                         ' レーザー照射完了
    GlassOK                         ' ガラス剥離完了
    PeelOK                          ' ピール処理完了
    processEnd                      ' 処理完了
    LostWafer                       ' ロストウェハ
End Enum

' ステージ処理ステータス
Public Enum E_StageStatus
    NoWafer = 0                     ' 基板なし
    WithGlass                       ' ガラスあり
    WithWafer                       ' ウェハあり
    NGWafer                         ' 処理NG ウェハ
    WaferALComplete                 ' ウェハアライメント完了
    QRReadComp                      ' QRコード読取完了
    LaserComplete                   ' レーザー照射完了
    GlassDemounted                  ' ガラス剥離完了
    PeelComplete                    ' ピール処理完了
    GlassALComplete = 21            ' ガラスアライメント完了
End Enum

' 基板ロケーション状態
Public Enum E_SubstLocState
    Unoccupied = 0                  '  0:基板ﾛｹｰｼｮﾝに基板がない状態
    Occupied                        '  1:基板ﾛｹｰｼｮﾝに基板がある状態     (ﾃﾞﾏｳﾝﾀ仕様:ｶﾞﾗｽの場合はQRｺｰﾄﾞ読取後)
End Enum

' 基板搬送状態
Public Enum E_SubstState
    NoState = -1                    ' -1:状態なし
    AtSource = 0                    '  0:マッピング後、基板を認識した。 (ﾃﾞﾏｳﾝﾀ仕様:ｶﾞﾗｽの場合はQRｺｰﾄﾞ読取後)
    AtWork                          '  1:キャリアから取り出された
    AtDestination                   '  2:搬出キャリアに収納された
End Enum

' 基板プロセス状態
Public Enum E_SubstProcState
    NoState = -1                    ' -1:状態なし
    NeedsProcessing = 0             '  0:マッピング後、基板を認識した   (ﾃﾞﾏｳﾝﾀ仕様:ｶﾞﾗｽの場合はQRｺｰﾄﾞ読取後)
    InProcess                       '  1:基板プロセス処理中
    Processed                       '  2:正常に処理が完了した
    Aborted                         '  3:プロセスが処理の途中で放棄された
    Stopped                         '  4:処理の途中でプロセスが停止した
    Rejected                        '  5:処理を終了しているが、処理の結果に問題があるかもしれない
    Lost                            '  6:基板が壊れた、または装置より除去された
    Skipped                         '  7:作業者またはホストの指示に従って、基板が処理されなかった
End Enum

' Ins. 2015/10/16 by Y.Tanabe ***>
Public Enum E_SubstIDStatus
    NoState = -1                    ' -1:状態なし
    NotConfirmed = 0                '  0:基板ｵﾌﾞｼﾞｪｸﾄ生成時
    WaitingForHost                  '  1:ID未確認
    Confirmed                       '  2:HOST ID確認済み
    ConfirmationFailed              '  3:HOST 基板ｷｬﾝｾﾙ
End Enum
' <***

' オペレータコマンド
Public Enum E_OperatorCmd
    HostModeChg = 1                 '  1:Host Mode Change
    AccessModeChg                   '  2:Access Mode Change
    ReadCID_OP                      '  3:READ-CARRIER-ID Operation
    ReadCIDPage_OP                  '  4:READ-PAGE PERATION
    WritePage_OP                    '  5:WRITE-PAGE Operation
    E84Reset_OP                     '  6:E84-REET Operation
    ManualTool_OP                   '  7:Manual Tool Operation
    LotStart_OP                     '  8:Lot Start
    LotCancel_OP                    '  9:Lot Cancel
    AllDataClear                    ' 10:All Data Clear
    PositionStatusEdit              ' 11:Position Status Edit
    ParameterEdit                   ' 12:Parameter Edit
    SignalTowerConfigEdit           ' 13:Signal Tower Light Configulation Edit
    RecipeEdit                      ' 14:Recipe Edit
    AccountEdit                     ' 15:Account Edit
    SystemClockChg                  ' 16:System Clock Change
    Recovery_OP                     ' 17:Recovery Operation
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    AccessViolationContnue_OP       ' 18:Access Mode Violation Continue Operation
    InspectionUnit_OP               ' 19:Inspection Unit Operation
    ' <***
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ｼｰｹﾝｽの定義名
Private Const MDEF_SEQNAME_SelectEqStatusRequest    As String = "SelectEqStatusRequest"     ' 装置ｽﾃｰﾀｽ報告ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_StatusVarListRequest     As String = "StatusVarListRequest"      ' 装置ｽﾃｰﾀｽ変数ﾘｽﾄ報告ｼｰｹﾝｽ

' 動的ｽﾄﾗｸﾁｬ生成用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount    As String = "ListCount"     '  SVID数
Private Const MDEF_ITEMNAME_SVID        As String = "SVID"          '  SVID
Private Const MDEF_ITEMNAME_SVNAME      As String = "SVNAME"        '  SVNAME
Private Const MDEF_ITEMNAME_UNITS       As String = "UNITS"         '  UNITS
Private Const MDEF_ITEMNAME_VID_Binary  As String = "vBinary"       '  2進
Private Const MDEF_ITEMNAME_VID_Bool    As String = "vBool"         '  真理値
Private Const MDEF_ITEMNAME_VID_Ascii   As String = "vAscii_*"      '  ｱｽｷｰ
Private Const MDEF_ITEMNAME_VID_SInt1   As String = "vInt1"         '  1ﾊﾞｲﾄ整数(符号付き)
Private Const MDEF_ITEMNAME_VID_SInt2   As String = "vInt2"         '  2ﾊﾞｲﾄ整数(符号付き)
Private Const MDEF_ITEMNAME_VID_SInt4   As String = "vInt4"         '  4ﾊﾞｲﾄ整数(符号付き)
Private Const MDEF_ITEMNAME_VID_Float8  As String = "vFlt8"         '  8ﾊﾞｲﾄ浮動小数点
Private Const MDEF_ITEMNAME_VID_Float4  As String = "vFlt4"         '  4ﾊﾞｲﾄ浮動小数点
Private Const MDEF_ITEMNAME_VID_USInt1  As String = "vUInt1"        '  1ﾊﾞｲﾄ整数(符号無し)
Private Const MDEF_ITEMNAME_VID_USInt2  As String = "vUInt2"        '  2ﾊﾞｲﾄ整数(符号無し)
Private Const MDEF_ITEMNAME_VID_USInt4  As String = "vUInt4"        '  4ﾊﾞｲﾄ整数(符号無し)
Private Const MDEF_ITEMNAME_VID_VARIANT As String = "Variant"       '  値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mtypSessionConfig               As T_SEMI_SessionConfigType ' ｾｯｼｮﾝ設定ﾃﾞｰﾀ
Private mclsListVID                     As VidFolder                ' VIDのﾌｫﾙﾀﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecInitialize
' 機  能：初期化
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecInitialize() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    
    
    lngRet = -1
    
    ' ｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗの起動確認
    If (g_clsEventCtrl Is Nothing) Then
        lngRet = -2     ' ｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗ未起動
        GoTo ExitFunc
    End If
        
    
    ' 自身のVIDﾘｽﾄをｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗから参照する
    Set mclsListVID = g_clsEventCtrl.ListVID
    If (mclsListVID Is Nothing) Then
        lngRet = -3     ' VIDﾘｽﾄ参照不可
        GoTo ExitFunc
    End If
    
    
    ' 動的可変のCEID配列を制定
    Call ExecUpdateCEID
    
    
    ' ｾｯｼｮﾝ設定ﾃﾞｰﾀを取得
    Call SEMILIB_ConfigMemGet(mtypSessionConfig)
    
    
    lngRet = 0
    
ExitFunc:
    ExecInitialize = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecUpdateALID
' 機  能：ALIDの初期化時にSVID変数へ反映する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 20200218 allen for alarm extend
Public Sub ExecUpdateALID()

    Dim L1                  As Integer
    Dim L2                  As Integer
    Dim intMax              As Integer
    Dim lngAlmTextCount     As Long
    Dim lngLp               As Long
    Dim pAlmList            As AlarmListFileType
    Dim pOpal               As New OpalClass
    Dim pList               As New NumericListClass
    
    Call Err.Clear
    On Error Resume Next
    
    Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateALID: alarm enabled/disabled setting updated")
    
    Call pList.Clear
    
    ' Rep. 2015/11/20 by Y.Tanabe ***>
    'lngLp = 1
    'Do While (lngLp <= SYS_ALARM_MAX)
    '    If GetAlarmDatafromAlarmNo(1, lngLp, pAlmList) <> 0 Then
    '        With pAlmList
    '            If g_clsAlarmCtrl.AlarmEnable(.lngAlmID) Then
    '                Call pList.Add(.lngAlmID)
    '            End If
    '        End With
    '    End If
    '    lngLp = lngLp + 1
    'Loop
    
    intMax% = SYS_EQ_ALARM_FILE_MAX%
    For L1% = 1 To intMax%
        lngAlmTextCount& = GetAlarmTextCount&(L1%)
        For L2% = 1 To lngAlmTextCount&
            If GetAlarmDatafromAlarmNo(L1%, L2%, pAlmList) <> 0 Then
                With pAlmList
                    If g_clsAlarmCtrl.AlarmEnable(.lngAlmID) Then
                        Call pList.Add(.lngAlmID)
                    End If
                End With
            End If
        Next L2%
    Next L1%
    ' <***
    
    If 0 < pList.Count Then
        Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateALID: number of alarm active status lists" & Trim(CStr(pList.Count)))
        mclsListVID.UnitBySVID(E_SvidList.AlarmsEnabled).blnReady = True
        Call mclsListVID.UnitBySVID(E_SvidList.AlarmsEnabled).Unit.Resize(pList.Count)
        Call mclsListVID.UnitBySVID(E_SvidList.AlarmsEnabled).Unit.Clear
        lngLp = 0
        Do While (lngLp < pList.Count)
            mclsListVID.UnitBySVID(E_SvidList.AlarmsEnabled).Unit.Value(lngLp) = pList.Numeric(lngLp)
            lngLp = lngLp + 1
        Loop
    Else
        Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateALID: number of alarm active status lists 0")
        mclsListVID.UnitBySVID(E_SvidList.AlarmsEnabled).blnReady = False
    End If
                
    On Error GoTo 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecUpdateAlarmState
' 機  能：現在のｱﾗｰﾑ状況をSVID変数へ反映する
' 引  数：NumericListClass : 発生中のｱﾗｰﾑのALIDを収めたﾘｽﾄ、ｱﾗｰﾑ無き場合はClear状態で良い
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ExecUpdateAlarmState(Optional ByRef pArgList As NumericListClass = Nothing)

    Dim lngLp   As Long
    Dim pOpal   As New OpalClass
    
    
    Call Err.Clear
    On Error Resume Next
    
    Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateAlarmState: perform alarm state update")
    
    If Not (pArgList Is Nothing) Then
        If 0 < pArgList.Count Then
            Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateAlarmState: number of alarm state list" & Trim(CStr(pArgList.Count)))
            mclsListVID.UnitBySVID(E_SvidList.AlarmsSet).blnReady = True
            Call mclsListVID.UnitBySVID(E_SvidList.AlarmsSet).Unit.Resize(pArgList.Count)
            Call mclsListVID.UnitBySVID(E_SvidList.AlarmsSet).Unit.Clear
            lngLp = 0
            Do While (lngLp < pArgList.Count)
                mclsListVID.UnitBySVID(E_SvidList.AlarmsSet).Unit.Value(lngLp) = pArgList.Numeric(lngLp)
                lngLp = lngLp + 1
            Loop
        Else
            Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateAlarmState: mumber of alarm status lists: 0")
            mclsListVID.UnitBySVID(E_SvidList.AlarmsSet).blnReady = False
        End If
    Else
        Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateAlarmState: alarm status list omitted")
        mclsListVID.UnitBySVID(E_SvidList.AlarmsSet).blnReady = False
    End If
                
    On Error GoTo 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecUpdateCEID
' 機  能：CEIDﾘﾝｸの更新時にSVID変数へ反映する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ExecUpdateCEID()

    Dim lngLp   As Long
    Dim pOpal   As New OpalClass
    Dim pList   As New StringListClass
    
    
    Call Err.Clear
    On Error Resume Next
    
    Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateCEID: CEID valid Invalid setting updated")
    
    Call pList.Clear
    
    lngLp = 0
    Do While (lngLp < g_clsEventCtrl.ListCEID.UnitCount)
        With g_clsEventCtrl.ListCEID.UnitByIndex(lngLp)
            If .blnEnable Then
                Call pList.Add(.strCEID)
            End If
        End With
        lngLp = lngLp + 1
    Loop
    
    If 0 < pList.Count Then
        Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateCEID: Number of CEID valid status lists:    " & Trim(CStr(pList.Count)))
        mclsListVID.UnitBySVID(E_SvidList.EventsEnabled).blnReady = True
        Call mclsListVID.UnitBySVID(E_SvidList.EventsEnabled).Unit.Resize(pList.Count)
        Call mclsListVID.UnitBySVID(E_SvidList.EventsEnabled).Unit.Clear
        lngLp = 0
        Do While (lngLp < pList.Count)
            mclsListVID.UnitBySVID(E_SvidList.EventsEnabled).Unit.Value(lngLp) = pOpal.CLngDef(g_clsEventCtrl.ListCEID.UnitByCeid(pList.Strings(lngLp)).strCEID)
            lngLp = lngLp + 1
        Loop
    Else
        Call g_clsSemiControl.LogPrint("StatusControl.ExecUpdateCEID: number of EID valid status lists 0")
        mclsListVID.UnitBySVID(E_SvidList.EventsEnabled).blnReady = False
    End If
                
    On Error GoTo 0
    
End Sub


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ProcessEvent
' 機  能：ｲﾍﾞﾝﾄの推移を受け取る
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  (処理した場合は0として返す)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ProcessEvent(ByRef lngSeqHandle As Long)

    Dim strName As String


    If (g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle) Is Nothing) Then
        Call g_clsSemiControl.LogPrint("StatusControl.ProcessEvent: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        Case UCase(MDEF_SEQNAME_SelectEqStatusRequest)
            Call zsubSeqSelectEqStatusRequest(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_StatusVarListRequest)
            Call zsubSeqStatusVarListRequest(lngSeqHandle)
        
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqStatusVarListRequest
' 機  能：装置ｽﾃｰﾀｽ変数ﾘｽﾄ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqStatusVarListRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngIdx      As Long
    Dim strItem     As String
    Dim pVID        As VidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pSVID       As New StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqStatusVarListRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqStatusVarListRequest: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s1f11 受信完了
                        
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value)
                                Call pSVID.Add(Trim(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SVID).Value(lngLp))))
                                lngLp = lngLp + 1
                            Loop
                            
                        Else
                            Call mclsListVID.SvidList(pSVID)
                        End If
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqStatusVarListRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        
                        ' ﾘｽﾄ数の設定(とｱｲﾃﾑ配列の設定と代入)
                        If pSVID.Count < 1 Then
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 0
                        Else
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = pSVID.Count
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SVID).Resize(pSVID.Count)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SVNAME).Resize(pSVID.Count)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_UNITS).Resize(pSVID.Count)
                        
                            ' ｱｲﾃﾑﾃﾞｰﾀの代入
                            lngLp = 0
                            Do While (lngLp < pSVID.Count)
                        
                                ' SVIDがない場合
                                If (mclsListVID.UnitBySVID(pSVID.Strings(lngLp)) Is Nothing) Then
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SVID).Value(lngLp) = CLng(pSVID.Strings(lngLp))
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SVNAME).Value(lngLp) = ""
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_UNITS).Value(lngLp) = ""
                                    
                                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqStatusVarListRequest: invalid SVID detection" & pSEQ.Name & "." & pSVID.Strings(lngLp), True)
                                
                                ' SVIDがある場合
                                Else
                                    Set pVID = mclsListVID.UnitBySVID(pSVID.Strings(lngLp))
                    
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SVID).Value(lngLp) = CLng(pVID.strVid)
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SVNAME).Value(lngLp) = pVID.strVName
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_UNITS).Value(lngLp) = pVID.strUnits
                            
                                    Set pVID = Nothing
                                    
                                End If
                                lngLp = lngLp + 1
                            Loop
                        End If
            
            
                        Set pSFD = Nothing
                        
                        ' s1f12を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s1f11 受信失敗
                        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqStatusVarListRequest: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f12 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f12 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqStatusVarListRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqStatusVarListRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqStatusVarListRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqSelectEqStatusRequest
' 機  能：装置ｽﾃｰﾀｽ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqSelectEqStatusRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngIdx      As Long
    Dim lngVar1     As Long
    Dim lngVar2     As Long
    Dim lngList1    As Long
    Dim lngList2    As Long
    Dim strItem     As String
    Dim pVID        As VidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pSVID       As New StringListClass
    Dim pStruct     As New StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)

    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝ?????
    Select Case pSEQ.prStep
    
        Case 0

            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: sequence invalid " & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s1f3 受信完了
                        
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value Then
                            lngLp = 0

                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value)
                                Call pSVID.Add(Trim(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SVID).Value(lngLp))))
                                '                                Call WriteTxt2("201==" & Trim(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SVID).Value(lngLp)))) 'billy test1
                                
                                lngLp = lngLp + 1
                            Loop
                            
                        Else
                            Call mclsListVID.SvidList(pSVID)
                        End If
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝ???ｪｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit

                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの内?ﾃﾞｰﾀの?期化
                        Call pSFD.Clear
                        
                        ' 動的ｽﾄﾗｸﾁｬの生成とｱｲﾃﾑﾃﾞｰﾀの代入
                        With pStruct
    
                            Call .Clear
        
                            ' L.VID?
                            Call .Add("L." & Trim(CStr(pSVID.Count)) & " {")
                            lngVCT = 0

                            Do While (lngVCT < pSVID.Count)
                              
                                ' SVIDが無効
                                If (mclsListVID.UnitBySVID(pSVID.Strings(lngVCT)) Is Nothing) Then
                                    Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.0 {")
                                    Call .Add("    }")
                                    
                                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: invalid SVID detection" & pSEQ.Name & "." & pSVID.Strings(lngLp), True)
                                    
                                    ' SVIDが有効
                                Else
                                    Set pVID = mclsListVID.UnitBySVID(pSVID.Strings(lngVCT))
                    
                                    strItem = zfunVidTypeToStr(pVID.Unit.ItemMode)

                                    If strItem = "" Then
                                        ' 未知のｱｲﾃﾑﾀｲﾌﾟ
                                        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: unknown item" & pSFD.Name & "." & strItem, True)
                                        lngSeqHandle = -1
                                        GoTo ExitProc
                                    End If
                    
                                    If pVID.blnReady Then
                                    
                                        If pVID.Unit.IsString Then
                                            ' ｱｲﾃﾑ長を示す文?をFix
                                            strItem = Replace(strItem, "*", Trim(CStr(pVID.Unit.length)), , , vbTextCompare)
                                        End If
                                
                                        ' ｱｲﾃﾑ配列?をFix
                                        lngAns = zfunSetSFItemArray(pSFD, strItem, pVID.Unit.Count, lngIdx)

                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result:" & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                
                                        If 1 < pVID.Unit.Count Then

                                            ' Listの2階層目が?る場?
                                            If pVID.lngList > 1 Then
                                            
                                                lngList2 = pVID.lngList
                                                lngList1 = pVID.Unit.Count \ lngList2
                                                 
                                                ' VIDｲﾝﾃﾞｯｸ?L.ITEM配列?
                                                Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(lngList1)) & " {")
                                                                                        
                                                lngVar& = 0
                                                lngVar1& = 0

                                                Do While (lngVar1 < lngList1)
                                                    ' VIDｲﾝﾃﾞｯｸ?L.ITEM配列?
                                                    Call .Add("       " & Trim(CStr(lngVar1& + 1)) & ",L." & Trim(CStr(lngList2)) & " {")
                                                    
                                                    lngVar2& = 0

                                                    Do While (lngVar2 < lngList2)
                                                        ' ITEMｲﾝﾃﾞｯｸ?<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                                        Call .Add("           " & Trim(CStr(lngVar2 + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar))

                                                        If lngAns <> 0 Then
                                                            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True)
                                                            lngSeqHandle = -1
                                                            GoTo ExitProc
                                                        End If
    
                                                        lngVar2& = lngVar2& + 1
                                                        lngVar = lngVar + 1
                                                    Loop

                                                    Call .Add("        }")
                                                    lngVar1& = lngVar1& + 1
                                                Loop

                                                Call .Add("    }")
                                            
                                                ' Listの1階層のみの場?
                                            Else

                                                If pVID.Unit.LengthZero Then
                                                    Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.0 {")
                                                    Call .Add("    }")
                                                Else
                                                    ' VIDｲﾝﾃﾞｯｸ?L.ITEM配列?
                                                    Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(pVID.Unit.Count)) & " {")
                                                    lngVar = 0

                                                    Do While (lngVar < pVID.Unit.Count)
                                                
                                                        ' ITEMｲﾝﾃﾞｯｸ?<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                                        '                                                      Call WriteTxt2("203==" & "       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>") 'billy test1
                                                        '                                                      Call WriteTxt2("204==" & strItem & "==QQ==" & lngIdx + lngVar - 1& & "==QQ==" & pVID.Unit.Value(lngVar)) 'billy test1
                                                  
                                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar))

                                                        If lngAns <> 0 Then
                                                            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True)
                                                            lngSeqHandle = -1
                                                            GoTo ExitProc
                                                        End If

                                                        lngVar = lngVar + 1
                                                    Loop

                                                    Call .Add("    }")
                                                                                
                                                End If
                                            End If

                                        Else

                                            If pVID.lngList = 1 Then
                                                ' VIDｲﾝﾃﾞｯｸ?L.ITEM配列?
                                                Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(pVID.Unit.Count)) & " {")
                                                '                                                Call WriteTxt2("202==" & "   " & Trim(CStr(lngVCT + 1)) & ",L." & Trim(CStr(pVID.Unit.Count)) & " {") 'billy test1
                                                lngVar = 0

                                                Do While (lngVar < pVID.Unit.Count)
                                            
                                                    ' ITEMｲﾝﾃﾞｯｸ?<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                                    Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx + lngVar - 1&)) & "]>")
                                                    '                                                  Call WriteTxt2("200==" & strItem & "==QQ==" & lngIdx + lngVar - 1& & "==QQ==" & pVID.Unit.Value(lngVar)) 'billy test1
                                                  
                                                    lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx + lngVar - 1&, pVID.Unit.Value(lngVar))

                                                    If lngAns <> 0 Then
                                                        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True)
                                                        lngSeqHandle = -1
                                                        GoTo ExitProc
                                                    End If

                                                    lngVar = lngVar + 1
                                                Loop

                                                Call .Add("    }")
                                            
                                            Else
                                
                                                ' VIDｲﾝﾃﾞｯｸ?<ITEM[0固定]>
                                                Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                                '-------------------------------billy 0215-------------------------------
                                                
                                                '                                                If pVID.Unit.Value = "" Then
                                                Select Case pSVID.Strings(lngVCT)
                                                        
                                                    Case "1001"
                                                        pVID.Unit.Value = frmMonitorMain.lblPeelCount.Caption

                                                    Case "1002"
                                                        pVID.Unit.Value = frmMonitorMain.lblPeelCount2.Caption

                                                    Case "331"
                                                        pVID.Unit.Value = QueueAvailableSpace2 'billy 0615

                                                        ' 20210706 allen add
                                                    Case "1010"
                                                        pVID.Unit.Value = Trim$(frmMonitorMain.lblPres(6).Caption)

                                                    Case "1011"
                                                        pVID.Unit.Value = Trim$(frmMonitorMain.lblPres(7).Caption)

                                                    Case "1012"
                                                        pVID.Unit.Value = Trim$(frmMonitorMain.lblPres(8).Caption)

                                                    Case "1013"
                                                        pVID.Unit.Value = Trim$(frmMonitorMain.lblPres(9).Caption)
                                                        ' ***>
                                                        '''                                                        Case "4001"
                                                        '''                                                                pVID.Unit.Value = DBProcessStart2
                                                        '''                                                        Case "4002"
                                                        '''                                                                pVID.Unit.Value = DBProcessEnd2
                                                        '''                                                        Case "4003"
                                                        '''                                                                pVID.Unit.Value = DBProcessJobID2
                                                        '''
                                                        '''                                                        Case "4004"
                                                        '''                                                                pVID.Unit.Value = DBControlJobID2
                                                        '''                                                        Case "4005"
                                                        '''                                                                pVID.Unit.Value = DBLoadPortNo2
                                                        '''                                                        Case "4006"
                                                        '''                                                                pVID.Unit.Value = DBUnloadPortNo2
                                                        '''
                                                        '''                                                        Case "4007"
                                                        '''                                                                pVID.Unit.Value = DBGlassUnloadPortNo2
                                                        '''                                                        Case "4008"
                                                        '''                                                                pVID.Unit.Value = DBLoadCarrierID2
                                                        '''                                                        Case "4009"
                                                        '''                                                                pVID.Unit.Value = DBWaferUnloadCarrierID2
                                                        '''
                                                        '''                                                        Case "4010"
                                                        '''                                                                pVID.Unit.Value = DBGlassUnloadCarrierID2
                                                        '''                                                        Case "4011"
                                                        '''                                                                pVID.Unit.Value = DBParameterID2
                                                        '''                                                        Case "4012"
                                                        '''                                                                pVID.Unit.Value = DBProcessNumber2
                                                        '''
                                                        '''                                                        Case "4013"
                                                        '''                                                                pVID.Unit.Value = DBProcessNumberResults2
                                                        '''                                                        Case "4014"
                                                        '''                                                                pVID.Unit.Value = DBGlassUnloadNumber2
                                                        '''                                                        Case "4015"
                                                        '''                                                                pVID.Unit.Value = DBRecipeNo2
                                                        '''
                                                        '''                                                        Case "4016"
                                                        '''                                                                pVID.Unit.Value = DBRecipeID2
                                                        '''                                                        Case "4017"
                                                        '''                                                                pVID.Unit.Value = DBRecipeEntry2
                                                        '''                                                        Case "4018"
                                                        '''                                                                pVID.Unit.Value = DBFrameID2
                                                        '''
                                                        '''                                                        Case "4019"
                                                        '''                                                                pVID.Unit.Value = DBReadingFrameID2
                                                        '''                                                        Case "4020"
                                                        '''                                                                pVID.Unit.Value = DBWaferID2
                                                        '''                                                        Case "4021"
                                                        '''                                                                pVID.Unit.Value = DBReadingWaferID2
                                                        '''
                                                        '''                                                        Case "4022"
                                                        '''                                                                pVID.Unit.Value = DBGlassID2
                                                        '''                                                        Case "4023"
                                                        '''                                                                pVID.Unit.Value = DBReadingQRCode2
                                                        '''                                                        Case "4024"
                                                        '''                                                                pVID.Unit.Value = DBTableID2
                                                        '''
                                                        '''                                                        Case "4025"
                                                        ''''                                                                If DBLaserCurrent2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblCurrent.Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserCurrent2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4026"
                                                        ''''                                                                If DBLaserSpeed2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblSpeed.Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserSpeed2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4027"
                                                        ''''                                                                If DBLaserFrequency2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblFrequency.Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserFrequency2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4028"
                                                        ''''                                                                If DBLaserTime2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lbelExecTime.Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserTime2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4029"
                                                        ''''                                                                If DBLaserFileName2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblFilename.Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserFileName2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4030"
                                                        ''''                                                                If DBLaserInitialPower2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.Text2.Text
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserInitialPower2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4031"
                                                        ''''                                                                If DBLaserOffset2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.Text1.Text
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserOffset2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4032"
                                                        ''''                                                                If DBAlignmentXOffset2 = "" Then
                                                        '''                                                                     pVID.Unit.Value = frmMonitorMain.lblALOffsetX.Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBAlignmentXOffset2
                                                        ''''                                                                End If
                                                        '''                                                        Case "4033"
                                                        ''''                                                                If DBAlignmentYOffset2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblALOffsetY.Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBAlignmentYOffset2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4034"
                                                        ''''                                                                If DBLaserStageWaferPressureMin2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(0).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserStageWaferPressureMin2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4035"
                                                        ''''                                                                If DBLaserStageWaferPressureMax2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(0).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserStageWaferPressureMax2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4036"
                                                        ''''                                                                If DBLaserStageTapePressureMin2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(1).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserStageTapePressureMin2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4037"
                                                        ''''                                                                If DBLaserStageTapePressureMax2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(1).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserStageTapePressureMax2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4038"
                                                        ''''                                                                If DBLaserStageFramePressureMin2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(2).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserStageFramePressureMin2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4039"
                                                        ''''                                                                If DBLaserStageFramePressureMax2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(2).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBLaserStageFramePressureMax2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4040"
                                                        ''''                                                                If DBPeelStageWaferPressureMin2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(3).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBPeelStageWaferPressureMin2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4041"
                                                        ''''                                                                If DBPeelStageWaferPressureMax2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(3).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBPeelStageWaferPressureMax2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4042"
                                                        ''''                                                                If DBPeelStageTapePressureMin2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(4).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBPeelStageTapePressureMin2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4043"
                                                        ''''                                                                If DBPeelStageTapePressureMax2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(4).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBPeelStageTapePressureMax2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4044"
                                                        ''''                                                                If DBPeelStageFramePressureMin2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(5).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBPeelStageFramePressureMin2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4045"
                                                        ''''                                                                If DBPeelStageFramePressureMax2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = frmMonitorMain.lblPres(5).Caption
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBPeelStageFramePressureMax2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4046"
                                                        ''''                                                                If DBPeelTorqueMax2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = Trim$(frmMonitorMain.lblPres(6).Caption)
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBPeelTorqueMax2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4047"
                                                        ''''                                                                If DBDemountTorqueMax2 = "" Then
                                                        '''                                                                    pVID.Unit.Value = Trim$(frmMonitorMain.lblPres(8).Caption)
                                                        ''''                                                                Else
                                                        ''''                                                                    pVID.Unit.Value = DBDemountTorqueMax2
                                                        ''''                                                                End If
                                                        '''
                                                        '''                                                        Case "4048"
                                                        '''                                                                pVID.Unit.Value = DBWaferEndData2
                                                        '''
                                                        '''                                                        Case "4049"
                                                        '''                                                                pVID.Unit.Value = DBWaferUnloadPort2
                                                        '''                                                        Case "4050"
                                                        '''                                                                pVID.Unit.Value = DBWaferUnloadSlot2
                                                        '''                                                        Case "4051"
                                                        '''                                                                pVID.Unit.Value = DBGlassUnloadPort2
                                                        '''                                                        Case "4052"
                                                        '''                                                                pVID.Unit.Value = DBGlassUnloadSlot2
                                                        '''                                                        Case "4053"
                                                        '''                                                                pVID.Unit.Value = DBAccount2

                                                End Select
                                                    
                                                '                                                End If
                                                lngLp = lngLp + 1
                                                '-------------------------------billy 0215-------------------------------
                                                lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pVID.Unit.Value)

                                                If lngAns <> 0 Then
                                                    '                                                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True) ' allen 20190826 del for SVID no reply
                                                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & " SVID: " & lngVCT & "]", True) ' allen 20190826 add for SVID no reply
                                                    lngSeqHandle = -1
                                                    GoTo ExitProc
                                                End If
                                            End If
                                        End If

                                    Else
                                        ' 無効化されているVID
                                        
                                        ' VIDｲﾝﾃﾞｯｸ?L.ITEM配列?
                                        Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.0 {")
                                        Call .Add("    }")
                                    End If
                                    
                                    Set pVID = Nothing
                                
                                End If
                                
                                lngVCT = lngVCT + 1
                    
                            Loop
                              
                            Call .Add("}")
                    
                        End With
            
                        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへｽﾄﾗｸﾁｬの登録
                        lngAns = pSFD.ExecDynamicStruct(pStruct)

                        If lngAns <> 0 Then
                            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD dynamic structure definition abnormality [SFD:" & pSFD.NameSF & "result:" & Trim(CStr(lngAns)) & "]", True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        Set pSFD = Nothing
                        
                        ' s1f4を?信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s1f3 受信失敗
                        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If

            End With
            
        Case 1

            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f4 ?信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f4 ﾄﾗﾝｻﾞｸｼｮ??s
                    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: transmission failure " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:

    If lngSeqHandle <> -1 Then
        ' ??後、継続?のﾊﾝﾄﾞ?(?回も続き?り)
        lngSeqHandle = 0
    Else
        ' ??後、ここで終わりのﾊﾝﾄﾞ?(?回は?りません)
        Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
    GoTo ExitFunc

End Sub
' ---------------------------------------------------------------------------
' 関数名：zfunSetSFItemSingle
' 機  能：指定SFﾕﾆｯﾄの指定ｱｲﾃﾑに単一のﾃﾞｰﾀをｾｯﾄ
' 引  数：StreamFunctionUnit : SFﾕﾆｯﾄへの参照
'         String             : ｱｲﾃﾑ名
'         Long               : ｱｲﾃﾑｲﾝﾃﾞｯｸｽ
'         Variant            : ｱｲﾃﾑﾃﾞｰﾀ
'         Long               : ﾊﾞｲﾄｻｲｽﾞ取得用ｵﾌﾟｼｮﾝ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetSFItemSingle(ByRef pSFD As StreamFunctionUnit, _
                                     ByVal strItem As String, _
                                     ByVal lngIndex As Long, _
                                     ByVal vntData As Variant, _
                                     Optional ByRef lngSize As Long) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If (pSFD Is Nothing) Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' 代入 (ｱｲﾃﾑ名の不正や型違い、範囲外などはｴﾗｰでﾄﾗｯﾌﾟしている)
    With pSFD.ListItem.UnitByName(strItem)
        .Value(lngIndex) = vntData
        lngSize = .SizeByte(True)
    End With
        
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    zfunSetSFItemSingle = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetSFItemArray
' 機  能：指定SFﾕﾆｯﾄの指定ｱｲﾃﾑの配列数を調整
' 引  数：StreamFunctionUnit : SFﾕﾆｯﾄへの参照
'         String             : ｱｲﾃﾑ名
'         Long               : 配列数
'         Long               : 変更前配列数格納変数
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetSFItemArray(ByRef pSFD As StreamFunctionUnit, _
                                    ByVal strItem As String, _
                                    ByVal lngCount As Long, _
                                    ByRef lngOldCount As Long) As Long
    
    Dim lngRet  As Long
    Dim lngNow  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If (pSFD Is Nothing) Then
        lngRet = -2 ' 参照不可
        GoTo ExitFunc
    End If
    
    ' 設定 (名前違いや数の不正はｴﾗｰでﾄﾗｯﾌﾟしている)
    lngOldCount = pSFD.ListItem.UnitByName(strItem).Count
    Call pSFD.ListItem.UnitByName(strItem).Resize(lngOldCount + lngCount)
        
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    zfunSetSFItemArray = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunVidTypeToStr
' 機  能：ｱｲﾃﾑﾀｲﾌﾟ指定で動的ｽﾄﾗｸﾁｬ用の文字名称を得る
' 引  数：E_ItemMode : ｱｲﾃﾑﾀｲﾌﾟ列挙値
' 戻り値：String : ｱｲﾃﾑﾀｲﾌﾟ名
' ---------------------------------------------------------------------------
Private Function zfunVidTypeToStr(enmMode As E_ItemMode) As String

    Dim strWork As String
    
    Select Case enmMode
        Case E_ItemMode.eim_F10_Binary: strWork = MDEF_ITEMNAME_VID_Binary  '  2進
        Case E_ItemMode.eim_F11_Bool:   strWork = MDEF_ITEMNAME_VID_Bool    '  真理値
        Case E_ItemMode.eim_F20_Ascii:  strWork = MDEF_ITEMNAME_VID_Ascii   '  ｱｽｷｰ
        'Case E_ItemMode.eim_F21_Jis:    strWork = MDEF_ITEMNAME_VID_Jis     '  JIS-8
        'Case E_ItemMode.eim_F22_Char:   strWork = MDEF_ITEMNAME_VID_Char    '  2ﾊﾞｲﾄｷｬﾗ
        'Case E_ItemMode.eim_F30_SInt8:  strWork = MDEF_ITEMNAME_VID_SInt8   '  8ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F31_SInt1:  strWork = MDEF_ITEMNAME_VID_SInt1   '  1ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F32_SInt2:  strWork = MDEF_ITEMNAME_VID_SInt2   '  2ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F34_SInt4:  strWork = MDEF_ITEMNAME_VID_SInt4   '  4ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F40_Float8: strWork = MDEF_ITEMNAME_VID_Float8  '  8ﾊﾞｲﾄ浮動小数点
        Case E_ItemMode.eim_F44_Float4: strWork = MDEF_ITEMNAME_VID_Float4  '  4ﾊﾞｲﾄ浮動小数点
        'Case E_ItemMode.eim_F50_USInt8: strWork = MDEF_ITEMNAME_VID_USInt8  '  8ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F51_USInt1: strWork = MDEF_ITEMNAME_VID_USInt1  '  1ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F52_USInt2: strWork = MDEF_ITEMNAME_VID_USInt2  '  2ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F54_USInt4: strWork = MDEF_ITEMNAME_VID_USInt4  '  4ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F99_Variant: strWork = MDEF_ITEMNAME_VID_VARIANT '  値
        Case Else:                      strWork = ""
    End Select
    
    zfunVidTypeToStr = strWork
    
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SVID
' 引   数：E_SvidList : SVID
'          Long       : ｲﾝﾃﾞｯｸｽ (拡張予約、現在は0のみ有効)
' 入   力：SVIDが示す変数の値
' ===========================================================================
Public Property Let SVID(ByVal enmSvid As E_SvidList, Optional ByVal lngIndex As Long = 0, ByVal vntVal As Variant)

    Dim pUnit   As ItemUnit
    
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set pUnit = mclsListVID.UnitBySVID(Trim(CStr(CLng(enmSvid)))).Unit
    If Not (pUnit Is Nothing) Then
        With pUnit
            If IsEmpty(vntVal) Then
                .Value(lngIndex) = Empty
            Else
                If .IsString Then
                    .Value(lngIndex) = CStr(vntVal)
                ElseIf .IsNumeric Then
                    .Value(lngIndex) = CLng(vntVal)
                ElseIf .IsFloat Then
                    .Value(lngIndex) = CDbl(vntVal)
                End If
            End If
        End With
    End If
    Set pUnit = Nothing
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SVID
' 引   数：E_SvidList : SVID
'          Long       : ｲﾝﾃﾞｯｸｽ (拡張予約ｵﾌﾟｼｮﾝ)
' 出   力：SVIDが示す変数の値
' ===========================================================================
Public Property Get SVID(ByVal enmSvid As E_SvidList, Optional ByVal lngIndex As Long = 0) As Variant

    Dim vntRet  As Variant
    
    
    Call Err.Clear
    On Error Resume Next
    
    vntRet = Empty
    
    vntRet = mclsListVID.UnitBySVID(Trim(CStr(CLng(enmSvid)))).Unit.Value(lngIndex)
    
    On Error GoTo 0
    
    SVID = vntRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Resize_SVID
' 引   数：E_SvidList : SVID
'          Long       : 変更するサイズ
' ===========================================================================
Public Sub Resize_SVID(ByVal enmSvid As E_SvidList, ByVal lngSize As Long)

    Dim pUnit   As ItemUnit
    
    Call Err.Clear
    On Error Resume Next
    
    Set pUnit = mclsListVID.UnitBySVID(Trim(CStr(CLng(enmSvid)))).Unit
    
    If lngSize <= 0& Then
        pUnit.LengthZero = True
        
    Else
        pUnit.LengthZero = False
        Call pUnit.Resize(lngSize&)
    End If

    Set pUnit = Nothing
    
    On Error GoTo 0
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Resize_DVID
' 引   数：E_SvidList : DVID
'          Long       : 変更するサイズ
' ===========================================================================
Public Sub Resize_DVID(ByVal enmDvid As E_DvidList, ByVal lngSize As Long)

    Dim pUnit   As ItemUnit
    
    Call Err.Clear
    On Error Resume Next
    
    Set pUnit = mclsListVID.UnitByDVID(Trim(CStr(CLng(enmDvid)))).Unit
    
    If lngSize <= 0& Then
        pUnit.LengthZero = True
        
    Else
        pUnit.LengthZero = False
        Call pUnit.Resize(lngSize&)
    End If

    Set pUnit = Nothing
    
    On Error GoTo 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    ' 自身が持っているVIDへの参照を開放しておく
    Set mclsListVID = Nothing
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：DVID
' 引   数：E_DvidList : DVID
'          Long       : ｲﾝﾃﾞｯｸｽ (拡張予約、現在は0のみ有効)
' 入   力：DVIDが示す変数の値
' ===========================================================================
Public Property Let DVID(ByVal enmDvid As E_DvidList, Optional ByVal lngIndex As Long = 0, ByVal vntVal As Variant)
    Dim pUnit   As ItemUnit

    Set pUnit = mclsListVID.UnitByDVID(Trim(CStr(CLng(enmDvid)))).Unit
    If Not (pUnit Is Nothing) Then
        With pUnit
            If IsEmpty(vntVal) Then
                .Value(lngIndex) = Empty
            Else
                If .IsString Then
                    .Value(lngIndex) = CStr(vntVal)
                ElseIf .IsNumeric Then
                    .Value(lngIndex) = CLng(vntVal)
                ElseIf .IsFloat Then
                    .Value(lngIndex) = CDbl(vntVal)
                End If
            End If
        End With
    End If
    Set pUnit = Nothing

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_Clock
' 引   数：なし
' 入   力：SVIDが示す変数の値
' ===========================================================================
Public Sub SetSVID_Clock(ByVal strTime As String)

    Me.SVID(E_SvidList.CLOCK) = strTime$

End Sub

' Ins. 2015/10/14 by Y.Tanabe ***>
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_EqSerialNum
' 引   数：なし
' 入   力：SVIDが示す変数の値
' ===========================================================================
Public Sub SetSVID_EqSerialNum(ByVal strData As String)

    Me.SVID(E_SvidList.EqpSerialNum) = strData$

End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_EqSerialNum
' 引   数：なし
' 入   力：SVIDが示す変数の値
' ===========================================================================
Public Sub SetSVID_EqModel(ByVal strData As String)

    Me.SVID(E_SvidList.EqpModel) = strData$

End Sub
' <***

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_ControlState
' 引   数：E_ControlState : 装置コントロール状態
' 入   力：SVIDが示す変数の値
' ===========================================================================
Public Property Let SetSVID_ControlState(ByVal eValue As E_ControlState)

    Me.SVID(E_SvidList.ControlState) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_EqState
' 引   数：E_ControlState : 装置コントロール状態
' 入   力：SVIDが示す変数の値
' ===========================================================================
Public Property Let SetSVID_EqState(ByVal eValue As E_EQState)

    Me.SVID(E_SvidList.EquipmentStatus) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_EqProcessState
' 引   数：E_EQState    : 装置状態
' 入   力：SVIDが示す変数の値
' ===========================================================================
Public Property Let SetSVID_EqProcessState(ByVal eValue As E_EQProcessState)
    
    Me.SVID(E_SvidList.PreviousProcessState) = Me.SVID(E_SvidList.ProcessState)
    Me.SVID(E_SvidList.ProcessState) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_AlarmState
' 引   数：E_AlarmState   : アラーム発生状態
' 出   力：SVIDが示す変数の値
' ===========================================================================
Public Property Let SetSVID_AlarmState(ByVal eValue As E_AlarmState)
    
    Me.SVID(E_SvidList.AlarmStatus) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_AlarmID
' 引   数：long             : アラームID
' 出   力：SVIDが示す変数の値
' ===========================================================================
Public Property Let SetSVID_AlarmID(ByVal lngAlarmID As Long)
    
    Me.SVID(E_SvidList.AlarmID) = lngAlarmID

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_SignalLightRedStatus
' 引   数：E_SignalLightStatus   : シグナルライト状態
' 出   力：SVIDが示す変数の値
' ===========================================================================
Public Property Let SetSVID_SignalLightStatus(ByVal eColor As E_SignalColor, ByVal eValue As E_SignalLightStatus)
    
    Select Case eColor
    Case E_SignalColor.LightRed:    Me.SVID(E_SvidList.SignalLightRedStatus) = eValue
    Case E_SignalColor.LightYellow: Me.SVID(E_SvidList.SignalLightYellowStatus) = eValue
    Case E_SignalColor.LightGreen:  Me.SVID(E_SvidList.SignalLightGreenStatus) = eValue
    Case E_SignalColor.LightBlue:   Me.SVID(E_SvidList.SignalLightBlueStatus) = eValue
    End Select

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_CarrierID
' 引   数：E_PortNum        : ポート番号
' 入   力：String           : キャリアID
' ===========================================================================
Public Property Let SetSVID_CarrierID(ByVal ePortNum As E_PortNum, ByVal strValue As String)
    
    Me.SVID((E_SvidList.CarrierID1 - 1&) + ePortNum) = strValue$

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_PortID
' 引   数：E_PortNum        : ポート番号
' 入   力：intValue         : ポート番号
' ===========================================================================
Public Property Let SetSVID_PortID(ByVal ePortNum As E_PortNum, ByVal intValue As Integer)
    
    Me.SVID((E_SvidList.PortID1 - 1&) + ePortNum) = intValue%

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_LocationID
' 引   数：E_PortNum        : ポート番号
' 入   力：String           : ロケーションID
' ===========================================================================
Public Property Let SetSVID_LocationID(ByVal ePortNum As E_PortNum, ByVal strValue As String)
    
    Me.SVID((E_SvidList.LocationID1 - 1&) + ePortNum) = strValue$

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_CarrierLocationMatrix
' 引   数：E_PortNum        : ポート番号
' 入   力：String           : ロケーションID
' ===========================================================================
Public Sub SetSVID_CarrierLocMatrix(ByVal ePortNum As E_PortNum, _
                                         ByVal intPortMax As Integer, _
                                         ByVal strLocID As String, _
                                         ByVal strCarrierID As String, _
                                         ByVal blnCarrierOn As Boolean, _
                                         ByVal blnDock As Boolean)
    
    Dim intIndex1     As Integer
    Dim intIndex2     As Integer
            
    intIndex1 = (ePortNum - 1) * 2
    intIndex2 = intPortMax * 2 + intIndex1
        
    ' CarrierOn
    If blnCarrierOn Then
        ' キャリアがLP側の場合
        If Not blnDock Then
            Me.SVID(E_SvidList.CarrierLocMatrix, intIndex1) = strLocID$
            If Trim$(strCarrierID) = "" Then
                Me.SVID(E_SvidList.CarrierLocMatrix, intIndex1 + 1) = "UNKNOWN"
            Else
                Me.SVID(E_SvidList.CarrierLocMatrix, intIndex1 + 1) = strCarrierID$
            End If
            
            Me.SVID(E_SvidList.CarrierLocMatrix, intIndex2) = ""
            Me.SVID(E_SvidList.CarrierLocMatrix, intIndex2 + 1) = ""

        
        ' キャリアFIMS側
        Else
            Me.SVID(E_SvidList.CarrierLocMatrix, intIndex1) = ""
            Me.SVID(E_SvidList.CarrierLocMatrix, intIndex1 + 1) = ""
            
            Me.SVID(E_SvidList.CarrierLocMatrix, intIndex2) = strLocID$
            If Trim$(strCarrierID) = "" Then
                Me.SVID(E_SvidList.CarrierLocMatrix, intIndex2 + 1) = "UNKNOWN"
            Else
                Me.SVID(E_SvidList.CarrierLocMatrix, intIndex2 + 1) = strCarrierID$
            End If
        End If

    ' CarrierOff
    Else
        Me.SVID(E_SvidList.CarrierLocMatrix, intIndex1) = ""
        Me.SVID(E_SvidList.CarrierLocMatrix, intIndex1 + 1) = ""
        Me.SVID(E_SvidList.CarrierLocMatrix, intIndex2) = ""
        Me.SVID(E_SvidList.CarrierLocMatrix, intIndex2 + 1) = ""
    End If

End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_PortAssociationState
' 引   数：E_PortNum            : ポート番号
' 入   力：E_CarrierAssociation : ポート関連付け状態
' ===========================================================================
Public Property Let SetSVID_PortAssociationState(ByVal ePortNum As E_PortNum, ByVal eValue As E_CarrierAssociation)
    
    Me.SVID((E_SvidList.PortAssociationState1 - 1&) + ePortNum) = eValue
    Me.SVID(E_SvidList.PortAssociationStateList, ePortNum - 1&) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_PortReserve
' 引   数：E_PortNum            : ポート番号
' 入   力：E_PortReserveState   : ポート予約状態
' ===========================================================================
Public Property Let SetSVID_PortReserveState(ByVal ePortNum As E_PortNum, ByVal eValue As E_PortReserveState)
    
    Me.SVID((E_SvidList.LoadPortReservationState1 - 1&) + ePortNum) = eValue
    Me.SVID(E_SvidList.LoadPortReservationStateList, ePortNum - 1&) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_PortReserveState
' 引   数：E_PortNum            : ポート番号
' 入   力：E_LP_TransferState   : ポート搬送状態
' ===========================================================================
Public Property Let SetSVID_PortTransferState(ByVal ePortNum As E_PortNum, ByVal eValue As E_LP_TransferState)
    
    Me.SVID((E_SvidList.PortTransferState1 - 1&) + ePortNum) = eValue
    Me.SVID(E_SvidList.PortTransferStateList, ePortNum - 1&) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_PortAccessModeState
' 引   数：E_PortNum            : ポート番号
' 入   力：E_AccessModeState    : ポートアクセスモード状態
' ===========================================================================
Public Property Let SetSVID_PortAccessModeState(ByVal ePortNum As E_PortNum, ByVal eValue As E_AccessModeState)
    
    Me.SVID((E_SvidList.AccessMode1 - 1&) + ePortNum) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_PortClampState
' 引   数：E_PortNum       : ポート番号
' 入   力：E_ClampState    : ポートクランプ状態
' ===========================================================================
Public Property Let SetSVID_PortClampState(ByVal ePortNum As E_PortNum, ByVal eValue As E_ClampState)
    
    Me.SVID((E_SvidList.CarrierClampStatus1 - 1&) + ePortNum) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_CarrierOpenStatus
' 引   数：E_PortNum       : ポート番号
' 入   力：E_OpenerState   : キャリアオープン状態
' ===========================================================================
Public Property Let SetSVID_CarrierOpenStatus(ByVal ePortNum As E_PortNum, ByVal eValue As E_OpenerState)
    
    Me.SVID((E_SvidList.CarrierOpenStatus1 - 1&) + ePortNum) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_CarrierDockStatus
' 引   数：E_PortNum       : ポート番号
' 入   力：E_DockState     : キャリアドック状態
' ===========================================================================
Public Property Let SetSVID_CarrierDockStatus(ByVal ePortNum As E_PortNum, ByVal eValue As E_DockState)
    
    Me.SVID((E_SvidList.CarrierDockStatus1 - 1&) + ePortNum) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_PortRFIDUseState
' 引   数：E_PortNum       : ポート番号
' 入   力：E_RFIDState     : ロードポートRFID使用状態
' ===========================================================================
Public Property Let SetSVID_PortRFIDUseState(ByVal ePortNum As E_PortNum, ByVal eValue As E_RFIDState)
    
    Me.SVID((E_SvidList.PortRFIDStatus1 - 1) + ePortNum) = eValue

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_StageStatus
' 引   数：Integer          : ステージ番号
' 入   力：E_StageStatus    : 各ステージ状態
' ===========================================================================
Public Property Let SetSVID_StageStatus(ByVal eStageKind As E_StageKind, ByVal eValue As E_StageStatus)
                                                                              
    Me.SVID(E_SvidList.SubstMtrlStatus1 + eStageKind) = eValue
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_StagePJID
' 引   数：Integer      : ステージ番号
' 入   力：String       : Process Job ID
' ===========================================================================
Public Property Let SetSVID_StagePJID(ByVal eStageKind As E_StageKind, ByVal strPJID As String)
                                            
    Me.SVID(E_SvidList.StagePRJobID1 + eStageKind) = strPJID$
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_StageCJID
' 引   数：Integer      : ステージ番号
' 入   力：String       : Control Job ID
' ===========================================================================
Public Property Let SetSVID_StageCJID(ByVal eStageKind As E_StageKind, ByVal strCJID As String)
                                            
    Me.SVID(E_SvidList.StageCtrlJobID1 + eStageKind) = strCJID$
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_StagePPID
' 引   数：Integer      : ステージ番号
' 入   力：String       : PPID
' ===========================================================================
Public Property Let SetSVID_StagePPID(ByVal eStageKind As E_StageKind, ByVal strPPID As String)
                                            
    Me.SVID(E_SvidList.StagePPID1 + eStageKind) = strPPID$
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_QueueAvailableSpace
' 入   力：Integer      : 生成可能なジョブ数
' ===========================================================================
Public Property Let SetSVID_QueueAvailableSpace(ByVal intValue As Integer)
                                            
    Me.SVID(E_SvidList.QueueAvailableSpace) = intValue%
    
End Property

' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_QueuedCJobs
' 入   力：Integer      : 生成可能なジョブ数
' 入   力：Integer      : 生成可能なジョブ数

' ===========================================================================
Public Sub SetSVID_QueuedCJobs(ByVal intJobCount As Integer, ByRef strCtrlJobs() As String)
                                            
    Dim Lp1     As Integer
    
    If intJobCount% > 0 Then
        Call Me.Resize_SVID(E_SvidList.QueuedCJobs, CLng(intJobCount%))
        For Lp1% = 1 To intJobCount%
            Me.SVID(E_SvidList.QueuedCJobs, CLng(Lp1% - 1)) = strCtrlJobs(Lp1%)
        Next Lp1%
        
    Else
        Call Me.Resize_SVID(E_SvidList.QueuedCJobs, 0&)
        Me.SVID(E_SvidList.QueuedCJobs, 0) = ""    'steven 20170822

    End If
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_SubstLocID
' 引   数：Integer      : ステージ番号
' 入   力：String       : ロケーションID
' ===========================================================================
Public Property Let SetSVID_SubstLocID(ByVal eStageKind As E_StageKind, ByVal strLocID As String)
                                            
    Me.SVID(E_SvidList.SubstLocID1 + eStageKind) = strLocID$
    Me.SVID(E_SvidList.SubstLocSubstID1 + eStageKind) = strLocID$
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_SubstLocState
' 引   数：Integer      : ステージ番号
' 入   力：String       : ロケーションステータス
' ===========================================================================
Public Property Let SetSVID_SubstLocState(ByVal eStageKind As E_StageKind, ByVal eValue As E_SubstLocState)
                                            
    Me.SVID(E_SvidList.SubstLocState1 + eStageKind) = eValue
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_CarrierMaterialStatusList
' 引   数：Integer      : ステージ番号
' 入   力：String       : ロケーションステータス
' ===========================================================================
' Rep. 2015/12/10 by Y.Tanabe ***>
'Public Property Let SetSVID_CarrierMaterialStatusList(ByVal intPortNum As Integer, _
'                                                      ByVal intIndex As Integer, _
'                                                      ByRef eValue As E_SubstLocState)
'
'    Me.SVID(E_SvidList.CarrierMaterialStatusList1 + CLng(intPortNum% - 1), intIndex) = eValue
'
'End Property
Public Property Let SetSVID_CarrierMaterialStatusList(ByVal intPortNum As Integer, _
                                                      ByVal intSlotNum As Integer, _
                                                      ByVal intValue As Integer)

    Me.SVID(E_SvidList.CarrierMaterialStatusList1 + CLng(intPortNum% - 1), CLng(intSlotNum% - 1)) = intValue

End Property
' <***

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_CarrierSlotPPIDList
' 引   数：Integer      : ポート番号
'        ：Integer      : スロット番号
' 入   力：String       : PPID
' ===========================================================================
Public Property Let SetSVID_CarrierSlotPPIDList(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, ByVal strPPID As String)

    Me.SVID(E_SvidList.CarrierSlotPPIDList1 + CLng(intPortNum% - 1), CLng(intSlotNum% - 1)) = strPPID$

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_CarrierSlotWaferIDList
' 引   数：Integer      : ポート番号
'        ：Integer      : スロット番号
' 入   力：String       : Wafer ID
' ===========================================================================
Public Property Let SetSVID_CarrierSlotWaferIDList(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, ByVal strWaferID As String)

    Me.SVID(E_SvidList.CarrierSlotWaferIDList1 + CLng(intPortNum% - 1), CLng(intSlotNum% - 1)) = strWaferID$

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_CarrierSlotGlassIDList
' 引   数：Integer      : ポート番号
'        ：Integer      : スロット番号
' 入   力：String       : Glass ID
' ===========================================================================
Public Property Let SetSVID_CarrierSlotGlassIDList(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, ByVal strGlassID As String)

    Me.SVID(E_SvidList.CarrierSlotGlassIDList1 + CLng(intPortNum% - 1), CLng(intSlotNum% - 1)) = strGlassID$

End Property

' Ins. 2015/11/24 by Y.Tanabe ***>
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SetSVID_PeelCount
' 引   数：Integer      : ポート番号
'        ：Integer      : スロット番号
' 入   力：String       : Glass ID
' ===========================================================================
Public Property Let SetSVID_PeelCount(ByVal lngValue As Long)

    Me.SVID(E_SvidList.PeelCount) = lngValue&

End Property
' <***

Public Function GetPJStateName(ByVal ePJState As E_PJ_State) As String
    
    Dim strRet  As String
    
    Select Case ePJState
    Case E_PJ_State.NoState:            strRet$ = "No State"
    Case E_PJ_State.Queued:             strRet$ = "Queued"
    Case E_PJ_State.SettingUp:          strRet$ = "SettingUp"
    Case E_PJ_State.WaitingForStart:    strRet$ = "Waiting For Start"
    Case E_PJ_State.Processing:         strRet$ = "Processing"
    Case E_PJ_State.ProcessComplete:    strRet$ = "Process Complete"
    Case E_PJ_State.Pausing:            strRet$ = "Pauseing"
    Case E_PJ_State.Paused:             strRet$ = "Paused"
    Case E_PJ_State.Aborting:           strRet$ = "Aborting"
    Case E_PJ_State.Aborted:            strRet$ = "Aborted"
    Case E_PJ_State.Stopping:           strRet$ = "Stopping"
    Case E_PJ_State.Stopped:            strRet$ = "Stopped"
    End Select
    
    GetPJStateName$ = strRet$

End Function

Public Function GetCJStateName(ByVal eCJState As E_CJ_State) As String

    Dim strRet  As String
    
    Select Case eCJState
    Case E_CJ_State.NoState:            strRet$ = "No State"
    Case E_CJ_State.Queued:             strRet$ = "Queued"
    Case E_CJ_State.Selected:           strRet$ = "Selected"
    Case E_CJ_State.WaitingForStart:    strRet$ = "Waiting For Start"
    Case E_CJ_State.Executing:          strRet$ = "Executing"
    Case E_CJ_State.Paused:             strRet$ = "Paused"
    Case E_CJ_State.Complete:           strRet$ = "Complete"
    End Select
    
    GetCJStateName = strRet$
    
End Function
'<--- ins. 2018/12/21 Increase DBSVID
' allen 20180911 each station time 120 SECS
'Public Sub SetSVID_AlignmentAStart(ByVal strTime As String)
    
'    Me.SVID((E_SvidList.LaserOffset)) = strTime

'End Sub
' --->

'<--- ins. 2018/12/21 Increase DBSVID
Public Property Let SetSVID_PeelLength(ByVal strLength As String)
    Me.SVID(E_SvidList.PeelLength) = strLength
End Property
    

Public Sub SetSVID_DBData(ByVal intSVID As Integer, ByVal strDBData As String)
      Me.SVID(intSVID) = strDBData
End Sub
' --->
