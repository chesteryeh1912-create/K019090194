VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VidUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：VID単体ｸﾗｽ
' ﾌｧｲﾙ正式名：VidUnit.cls
' ﾌｧｲﾙの説明：変数(SVID、DVID)のﾃﾞｰﾀを単体で持つﾐﾆｸﾗｽ
'
'                       FirstRev.   2009/03/06 By T.Tometsuka. 設計
'                       Rev 00      2009/03/06 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/03/07 By T.Tometsuka. Copyﾒｿｯﾄﾞ追加
'                       Rev 02      2009/03/10 By T.TOmetsuka. 実体の機能をｱｲﾃﾑｸﾗｽ化
'                       Rev 03      2009/03/12 By T.TOmetsuka. SVID、DVID列挙値追加
'                       Rev 04      2009/03/24 By T.Tometsuka. VIDﾌﾟﾛﾊﾟﾃｨ追加
'                       Rev 05      2009/03/27 By T.Tometsuka. VIDﾌﾟﾛﾊﾟﾃｨ追加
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
' 外部提供列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_VidCategoryType   ' VIDｶﾃｺﾞﾘ列挙体
    evct_StateVar               '  SVID
    evct_DataVar                '  DVID
    ' Ins. 2015/11/13 by Y.Tanabe ***>
    evct_EqConstVar             '  ECID
    ' <***
End Enum

' SVIDﾘｽﾄ
Public Enum E_SvidList
    AlarmsEnabled = 1                   '   1:有効なアラームリスト
    AlarmsSet                           '   2:セット状態にあるアラームリスト
    CLOCK                               '   3:時刻(フォーマットはTimeForamtの設定に従う)
    EventsEnabled                       '   4:有効なイベントリスト
    ' Ins. 2015/10/14 by Y.Tanabe ***>
    EqpModel = 11                       '  11:装置モデル
    EqpSerialNum                        '  12:製品シリアルナンバー
    ' <***
    ControlState = 101                  ' 101:コントロール状態
    EquipmentStatus                     ' 102:装置状態
    ProcessState                        ' 103:現在の装置プロセス状態
    PreviousProcessState                ' 104:直前の装置プロセス状態
    AlarmStatus                         ' 105:アラーム状態
    AlarmID                             ' 106:アラームID
    SignalLightRedStatus = 111          ' 111:シグナルタワー赤状態
    SignalLightYellowStatus             ' 112:シグナルタワー黄状態
    SignalLightGreenStatus              ' 113:シグナルタワー緑状態
    SignalLightBlueStatus               ' 114:シグナルタワー青状態
    CarrierID1 = 121                    ' 121:ポート1 CarrierID
    PortID1 = 131                       ' 131:ポート1 ポートID
    LocationID1 = 141                   ' 141:ポート1 ロケーションID(ロードポート位置)
    LocationID7 = 147                   ' 147:ポート1 ロケーションID(FIMS位置)
    CarrierLocMatrix = 161              ' 161:キャリアロケーションマトリックス
    PortRFIDStatus1 = 201               ' 201:ポート1 RFID使用状態
    AccessMode1 = 211                   ' 211:ポート1 アクセス状態
    PortTransferState1 = 221            ' 221:ポート1 搬送状態
    PortTransferStateList = 227         ' 227:ポート搬送状態一覧
    PortAssociationState1 = 231         ' 231:ポート1 関連付け状態
    PortAssociationStateList = 237      ' 237:ポート関連付け状態一覧
    LoadPortReservationState1 = 241     ' 241:ポート1 LoadPortReservationState
    LoadPortReservationStateList = 247  ' 247:LoadPortReservationState一覧
    CarrierClampStatus1 = 251           ' 261:ポート1 CarrierClampStatus
    CarrierOpenStatus1 = 261            ' 261:ポート1 CarrierOpenStatus
    CarrierDockStatus1 = 271            ' 271:ポート1 CarrierDockStatus
    QueueAvailableSpace = 331           ' 331:コントロールジョブ生成可能数
    QueuedCJobs = 332                   ' 332:Queued状態のコントロールジョブ一覧
    SubstLocID1 = 401                   ' 401:基板ロケーションID
    SubstLocSubstID1 = 421              ' 421:基板ロケーションの基板ID
    SubstLocState1 = 441                ' 441:基板ロケーション状態(Unoccupied/Oddupied)
    SubstMtrlStatus1 = 501              ' 501:基板ステータス
    StagePRJobID1 = 521                 ' 521:ステージプロセスジョブID
    StageCtrlJobID1 = 541               ' 541:ステージのコントロールジョブID
    StagePPID1 = 561                    ' 561:ステージのPPID
    CarrierMaterialStatusList1 = 601    ' 601:ポート１の全スロットの基板ステータス
    CarrierSlotPPIDList1 = 701          ' 701:ポート１の全スロットのPPID
    CarrierSlotWaferIDList1 = 801       ' 801:ポート１の全スロットのWaferID
    CarrierSlotGlassIDList1 = 901       ' 901:ポート１の全スロットのGlassID
    ' Ins. 2015/11/24 by Y.Tanabe ***>
    PeelCount = 1001                    ' 1001:ﾋﾟｰﾙｶｳﾝﾄ
    ' <***

    PeelLength                          ' 1002
    ' 20210706 allen add
    PeelTorque = 1010
    PeelTorqueMax
    DemountTorque
    DemountTorqueMax = 1013
    ' ***>
    '<--- ins 2018/12/21 J.Hsieh Increase DBSVID
    ' 20210706 allen del.
'    DBProcessStart = 4001
'    DBProcessEnd
'    DBProcessJobID
'    DBControlJobID
'    DBLoadPortNo
'    DBUnloadPortNo
'    DBGlassUnloadPortNo
'    DBLoadCarrierID
'    DBWaferUnloadCarrierID
'    DBGlassUnloadCarrierID
'    DBParameterID
'    DBProcessNumber
'    DBProcessNumberResults
'    DBGlassUnloadNumber
'    DBRecipeNo
'    DBRecipeID
'    DBRecipeEntry
'    DBFrameID
'    DBReadingFrameID
'    DBWaferID
'    DBReadingWaferID
'    DBGlassID
'    DBReadingQRCode
'    DBTableID
'    DBLaserCurrent
'    DBLaserSpeed
'    DBLaserFrequency
'    DBLaserTime
'    DBLaserFileName
'    DBLaserInitialPower
'    DBLaserOffset
'    DBAlignmentXOffset
'    DBAlignmentYOffset
'    DBLaserStageWaferPressureMin
'    DBLaserStageWaferPressureMax
'    DBLaserStageTapePressureMin
'    DBLaserStageTapePressureMax
'    DBLaserStageFramePressureMin
'    DBLaserStageFramePressureMax
'    DBPeelStageWaferPressureMin
'    DBPeelStageWaferPressureMax
'    DBPeelStageTapePressureMin
'    DBPeelStageTapePressureMax
'    DBPeelStageFramePressureMin
'    DBPeelStageFramePressureMax
'    DBPeelTorqueMax
'    DBDemountTorqueMax
'    DBWaferEndData
'    DBWaferUnloadPort
'    DBWaferUnloadSlot
'    DBGlassUnloadPort
'    DBGlassUnloadSlot
'    DBAccount = 4053
' --->
End Enum

' DVIDﾘｽﾄ
Public Enum E_DvidList
    EquipmentConstant = 3001            ' 3001:装置定数
    AlarmID                             ' 3002:アラームID
    OperatorCommand                     ' 3003:オペレータコマンド
    EquipmentMode = 3101                ' 3101:装置動作モード(8Inch/12Inch)
    PPChangeName                        ' 3102:オペレータによって変更されたレシピ名
    PPChangeStatus                      ' 3103:レシピ変更状態(1:作成, 2:編集, 3:削除)
    SignalLightRedStatus = 3111         ' 3111:シグナルタワー赤状態
    SignalLightYellowStatus             ' 3112:シグナルタワー黄状態
    SignalLightGreenStatus              ' 3113:シグナルタワー緑状態
    SignalLightBlueStatus               ' 3114:シグナルタワー青状態
    CarrierID = 3121                    ' 3121:ロードポートのキャリアID
    PortID                              ' 3122:ロードポートのポートID
    LocationID                          ' 3123:キャリアロケーションID
    RFIDMode = 3131                     ' 3131:RFID Mode
    AccessMode                          ' 3132:Access Mode
    PortTransferState = 3141            ' 3141:ポート搬送状態
    PortAssociationState                ' 3142:ポート関連付け状態
    LoadPortReservationState            ' 3143:ポート予約状態
    CarrierClampStatus = 3151           ' 3151:キャリアクランプ状態
    CarrierOpenStatus                   ' 3152:キャリアオープン状態
    CarrierDockStatus                   ' 3153:キャリアドック状態
    CarrierAccessingStatus = 3161       ' 3161:キャリアアクセス状態
    CarrierIDStatus                     ' 3162:キャリアIDステータス
    SlotMapStatus                       ' 3163:スロットマップステータス
    SlotMap                             ' 3164:基板収納状態
    Reason                              ' 3165:SlotMapNotReadからWaitingFotHostへ移行した理由
    CtrlJobID = 3181                    ' 3181:コントロールジョブID
    State                               ' 3182:コントロールステータス
    PRJobID = 3191                      ' 3191:プロセスジョブID
    PRJobState                          ' 3192:プロセスジョブステータス
    TableId = 3201                      ' 3201:TableID
    PPID                                ' 3202:PPID
    WaferID                             ' 3203:WaferID
    GlassID                             ' 3204:GlassID
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    FrameID                             ' 3205:FrameID
    ' <***
    LoadingCarrierID = 3211             ' 3211:搬入ポートキャリアID
    UnloadingCarrierID                  ' 3212:搬出ポートキャリアID
    GlassUnloadingCarrierID             ' 3213:ガラス搬出ポートキャリアID
    LoadingPortID = 3221                ' 3221:搬入ポートのポートID
    UnloadingPortID                     ' 3222:搬出ポートのポートID
    GlassUnloadingPortID                ' 3223:ガラス搬出ポートのポートID
    LotStartTime = 3231                 ' 3231:ロット開始時間
    LotCompleteTime                     ' 3232:ロット完了時間
    WaferStartTime                      ' 3233:ウェハ処理開始時間
    WaferCompleteTime                   ' 3234:ウェハ処理完了時間
    LoadingSlot = 3241                  ' 3241:ウェハ取り出しスロット番号
    UnloadingSlot                       ' 3242:ウェハ搬出スロット番号
    GlassUnloadingSlot                  ' 3243:ガラス搬出スロット番号
    WaferCompleteStatus = 3251          ' 3251:ウェハ処理完了時の状態
    QRcode                              ' 3252:QRコード
    LaserCurrentValue = 3261            ' 3261:レーザー現在値
    LaserSpeedValue                     ' 3262:レーザースピード
    LaserIrradiationTime                ' 3263:レーザー照射時間
    LaserProcessingFile                 ' 3264:レーザー処理ファイル名
    LaserFrequency                      ' 3265:レーザー周波数
    LaserInitialPower                   ' 3266:レーザー初期出力値
    ' Del. 2015/11/19 by Y.Tanabe ***>
    'TableAdsorptionPressureMaximum      ' 3267:テーブル吸着圧力最大
    'TableAdsorptionPressureMinimum      ' 3268:テーブル吸着圧力最小
    'ThicknessInner                      ' 3269:厚み 内周
    'ThicknessOuter                      ' 3270:厚み 外周
    'ThicknessInnerAverage               ' 3271:厚み 内周平均
    'ThicknessOuterAverage               ' 3272:厚み 外周平均
    'ThicknessCorrection                 ' 3273:厚み 補正値
    ' <***
    ' Ins. 2015/11/19 by Y.Tanabe ***>
    WaferOffsetX = 3301                 ' 3301:Wafer偏芯量X
    WaferOffsetY                        ' 3302:Wafer偏芯量Y
    LSTableAdsorptionMin_Wafer = 3311   ' 3311:ﾚｰｻﾞ照射中 Wafer 吸着圧　最小値
    LSTableAdsorptionMax_Wafer          ' 3312:ﾚｰｻﾞ照射中 Wafer 吸着圧　最大値
    LSTableAdsorptionMin_Tape           ' 3313:ﾚｰｻﾞ照射中 Tape  吸着圧　最小値
    LSTableAdsorptionMax_Tape           ' 3314:ﾚｰｻﾞ照射中 Tape  吸着圧　最大値
    LSTableAdsorptionMin_Frame          ' 3315:ﾚｰｻﾞ照射中 Frame 吸着圧　最小値
    LSTableAdsorptionMax_Frame          ' 3316:ﾚｰｻﾞ照射中 Fram e吸着圧　最大値
    PLTableAdsorptionMin_Wafer = 3321   ' 3321:ﾋﾟｰﾙ処理中 Wafer 吸着圧　最小値
    PLTableAdsorptionMax_Wafer          ' 3322:ﾋﾟｰﾙ処理中 Wafer 吸着圧　最大値
    PLTableAdsorptionMin_Tape           ' 3323:ﾋﾟｰﾙ処理中 Tape  吸着圧　最小値
    PLTableAdsorptionMax_Tape           ' 3324:ﾋﾟｰﾙ処理中 Tape  吸着圧　最大値
    PLTableAdsorptionMin_Frame          ' 3325:ﾋﾟｰﾙ処理中 Frame 吸着圧　最小値
    PLTableAdsorptionMax_Frame          ' 3326:ﾋﾟｰﾙ処理中 Fram e吸着圧　最大値
    
    'akliu20240823 insert Peel image DV
    PL3330PA = 3330                       ' 3330: Pos Adj with Pattern Match Match % = 0.000
    PL3331PD                              ' 3331: Profile Defect defect count = 0~120
    PL3332IV                              ' 3332: Judged with Shading Intensity Average = 0~255 format 0.000
    PL3333DF                              ' 3333: Detect Flaw with Contrast with Background labels 0~9999
    ' <***
    '
    SubstID = 3401                      ' 3401:基板ID (WaferID or GlassID)
    SubstSource                         ' 3402:基板取り出しロケーション
    SubstDestination                    ' 3403:基板回収ロケーション
    SubstHistory                        ' 3404:基板ロケーション履歴
    SubstSubstLocID                     ' 3405:基板ロケーションID(SOSM状態遷移で使用する)
    SubstLotID                          ' 3406:基板ロットID
    SubstMtrlStatus                     ' 3407:基板ステータス
    SubstProcState                      ' 3408:基板プロセス状態
    SubstState                          ' 3409:基板状態
    SubstType                           ' 3410:基板タイプ
    SubstUsage                          ' 3411:基板の使用方法
    ' Ins 2015/11/27 by Y.Tanabe ***>
    SubstIDStatus                       ' 3412:基板ID読取ステータス
    AcquiredID = 3421                   ' 3421:基板読み取りID(FrameID)
    AcquiredID2                         ' 3422:基板読み取りID(WaferID)
    AcquiredID3                         ' 3423:基板読み取りID(QRコード)
    ' <***
    SubstIDList = 3431                  ' 3431:基板ID一覧
    SubstSourceList                     ' 3432:基板取り出しロケーション一覧
    SubstDestinationList                ' 3433:基板回収ロケーション一覧
    SubstLocIDList                      ' 3434:基板ロケーションID一覧
    SubstMtrlStatusList                 ' 3435:基板ステータス一覧
    SubstLocID = 3501                   ' 3501:基板ロケーションID(SLSM状態遷移で使用する)
    SubstLocState                       ' 3502:基板ロケーション状態
    SubstLocSubstID                     ' 3503:基板ID(UNOCCUPIEDの時は"":文字数ゼロとする)
    

End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数 (実情はPublic変数)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public enmCategory      As E_VidCategoryType    ' VID記憶ｶﾃｺﾞﾘ
Public strVName         As String               ' VID名称
Public strVid           As String               ' VID名
Public strUnits         As String               ' UNITS
Public blnReady         As Boolean              ' ｽﾃｰﾀｽ
Public lngList          As Long                 ' Listの2階層目のｱｲﾃﾑ数

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmclsItem       As New ItemUnit         ' VIDの実体(ｱｲﾃﾑである)

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身へのｺﾋﾟｰを受ける
' 引  数：VidUnit : ｺﾋﾟｰ元
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Copy(ByRef pSrc As VidUnit) As Boolean

    Dim blnRet  As Boolean
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    If (pSrc Is Nothing) Then
        GoTo ExitFunc
    End If
    
    If (pSrc Is Me) Then
        GoTo ExitFunc
    End If
    
    With pSrc
        Me.enmCategory = .enmCategory   ' VID記憶ｶﾃｺﾞﾘ
        Me.strVName = .strVName         ' VID名称
        Me.strVid = .strVid             ' VID名
        Me.strUnits = .strUnits         ' UNITS
        Me.lngList = .lngList
        Me.blnReady = .blnReady         ' ｽﾃｰﾀｽ
        Call Me.Unit.Copy(.Unit)        ' 実体ｺﾋﾟｰ
    End With
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    Copy = blnRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Unit
' 出   力：VIDの実体への参照
' ===========================================================================
Public Property Get Unit() As ItemUnit

    Set Unit = FmclsItem
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    Call FmclsItem.Release
    
    Me.enmCategory = E_VidCategoryType.evct_DataVar
    Me.strVName = ""
    Me.strVid = ""
    Me.strVName = ""
    Me.strUnits = ""
    Me.blnReady = False
    Me.lngList = 0
End Sub

