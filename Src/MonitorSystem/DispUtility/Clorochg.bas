Attribute VB_Name = "SettingUtility"
Option Explicit

' Ins. 2000/06/12 by H.Tozawa ***
Public Const DEF_CHEMICALCHANGE_DISP_ENG$ = "Chg"
Public Const DEF_BATHOFF_DISP_ENG$ = "Off"
Public Const DEF_CHEMICALCHANGE_DISP_JP$ = "交換"
Public Const DEF_BATHOFF_DISP_JP$ = "停止"
' ***
Public Const LOADER_AREA_NO% = 1
Public Const BATH_AREA_NO% = 2
Public Const UNLOADER_AREA_NO% = 3
Public Const CONVEYER_AREA_NO% = 4
Public Const ARM_AREA_NO% = 5
Public Const EQ_STATUS_AREA_NO% = 6
Public Const ALARM_DISP_AREA_NO% = 7
Public Const REX_DATA_DISP_AREA_NO% = 8
Public Const TIME_DATA_KIND_DISP_AREA_NO% = 9
Public Const TIME_DATA_DISP_AREA_NO% = 10
Public Const SCHEDULER_AREA_NO% = 11
' *** ここまでは 左クリック
' *** ここからは 右クリック > メニュー
Public Const DELIVERY_AREA_NO% = 12
Public Const CHUCKWASH_AREA_NO% = 13
Public Const OTHER_AREA_NO% = 14
' *** MAINだけは 左クリック(必ず使用する項目の最後に設定)
Public Const MAIN_AREA_NO% = 15
'
Public Const LDCONV_AREA_NO% = 16
Public Const SMIF_AREA_NO% = 17
Public Const BOAT_AREA_NO% = 18
'
Public Const SET_AREA_MAX% = 15
'
Private Const FILE_LINE_CHARA_MAX% = 40
Private Const FILE_COMMENT_STR$ = ";"
Private Const FILE_ST_TITLE_STR$ = "["
Private Const FILE_ED_TITLE_STR$ = "]"
Private Const FILE_DIVID_STR$ = "="

' ﾃﾞﾊﾞｯｸﾞ用
'' ﾃﾞﾌｫﾙﾄ設定ﾌｧｲﾙ用
Public Const DEF_FILE_NAME$ = "DispUty.def"
'
'' 作業用設定ﾌｧｲﾙ用
Public Const WORK_FILE_NAME$ = "DispUty.dat"
' 一時保存用設定ﾌｧｲﾙ用
Public Const ONE_TIME_FILE_NAME$ = "DispUty.Bak"
' <<<<< ｴﾘｱ毎の色設定に関する変数構造体 >>>>>

' <<<<< 設定項目構造体 >>>>>
Public Type SettingItemType
    sTitle         As String            ' ｴﾘｱﾀｲﾄﾙ
    SItem(1 To 11) As String            ' 設定項目
    Sdata(1 To 11) As String
    ItemCount      As Integer           ' ｴﾘｱ毎の項目数
End Type
'
Public SetItem()      As SettingItemType     ' 読み出しﾃﾞｰﾀ構造体
' ﾀﾞﾐｰ用読み出しﾃﾞｰﾀ構造体
Public DummySetItem() As SettingItemType
'

' ----- 以下、ﾓﾆﾀ組み込み時使用(現在は部分的に使用)

' <<<<< Loaderに関する設定 >>>>>
Private Type LoaderItemColorType
    AreaUseFlag          As Integer
    PositionNameDispArea As Long
    PositionNameDisp     As Long
    PositionDispDataArea As Long
    PositionDispData     As Long
End Type

' <<<<< Bathに関する設定 >>>>>
Private Type BathItemColorType
    AreaUseFlag             As Integer
    PositionNameDispArea    As Long
    PositionNameDisp        As Long
    PositionDispDataArea    As Long
    PositionDispData        As Long
    HalfAutoDisp            As Long
    ChemicalChangeDisp      As Long
    BathOffDisp             As Long
    ' Ins. 2000/06/03 E.Harasawa **
    ManualDisp              As Long
    ' **
End Type

' <<<<< Unloaderに関する設定 >>>>>
Private Type UnloaderItemColorType
    AreaUseFlag          As Integer
    PositionNameDispArea As Long
    PositionNameDisp     As Long
    PositionDispDataArea As Long
    PositionDispData     As Long
End Type

' <<<<< Conveyorに関する設定 >>>>>
Private Type ConveyorItemColorType
    AreaUseFlag          As Integer
    PositionNameDispArea As Long
    PositionNameDisp     As Long
    PositionDispDataArea As Long
    PositionDispData     As Long
End Type

' <<<<< ARMに関する設定 >>>>>
Private Type ArmItemColorType
    AreaUseFlag As Integer
    ArmMoveArea As Long
    ArmStopArea As Long
    ArmColor    As Long
    ArmHalf     As Long
    ' Ins. 2000/06/03 E.Harasawa **
    ManualDisp  As Long
    ' **
End Type

' <<<<< EquipMent Status Panelに関する設定 >>>>>
Private Type EqStItemColorType
    AreaUseFlag            As Integer
    EqStatusPanel          As Long
    EqStatusDataTitleDisp1 As Long
    EqStatusDataTitleDisp2 As Long
    EqStatusDataDisp1      As Long
    EqStatusDataDisp2      As Long
    EqStatusDataDisp3      As Long
End Type

' <<<<< Alarm Displayに関する設定 >>>>>
Private Type AlarmDispItemColorType
    AreaUseFlag As Integer
    AlarmPanel  As Long
    NoAlarmDisp As Long
End Type

' <<<<< Other Rex Data Panelに関する設定 >>>>>
Private Type OtherRexDataItemColorType
    AreaUseFlag       As Integer
    RexPanelTitleBack As Long
    RexPanelTitle     As Long
    ValueKindBack     As Long
    ValueKindTitle    As Long
    RexKindTitleBack  As Long
    RexKindTitle      As Long
    RexDataBack       As Long
    RexData           As Long
    ' Ins. 2000/03/01 by T.Yamashita ===
    RexData1          As Long
    ' ===
End Type

' <<<<< Other Panelに関する設定 >>>>>
Private Type OtherItemColorType
    AreaUseFlag      As Integer
    OtherPanel       As Long
    OtherTitleDisp1  As Long
    OtherTitleDisp2  As Long
    OtherDataDisp1   As Long
    OtherDataDisp2   As Long
    OtherDataDisp3   As Long
End Type

' <<<<< Time Kind Name Panelに関する設定 >>>>>
Private Type TimeKindPanelItemColorType
    AreaUseFlag    As Integer
    TimeNamePanel1 As Long
    TimeNamePanel2 As Long
    TimeNameDisp   As Long
End Type

' <<<<< Time Data Panelに関する設定 >>>>>
Private Type TimeDataItemColorType
    AreaUseFlag        As Integer
    TimeDataPanel1     As Long
    TimeDataPanel2     As Long
    TimeData           As Long
    QdrDataDispArea    As Long
    QdrData            As Long
    OverEtchDisp       As Long
    ChemicalChangeDisp As Long
    BathOffDisp        As Long
    ' Ins. 2000/06/12 by H.Tozawa ***
    AutoAdditionDisp   As Long
    ' ***
End Type

' <<<<< Loader Conveyorに関する設定 >>>>>
Private Type LoaderConvItemColorType
    AreaUseFlag          As Integer
    PositionNameDispArea As Long
    PositionNameDisp     As Long
    PositionDispDataArea As Long
    PositionDispData     As Long
End Type

' <<<<< Smif Positionに関する設定 >>>>>
Private Type SmifItemColorType
    AreaUseFlag          As Integer
    PositionNameDispArea As Long
    PositionNameDisp     As Long
    PositionDispDataArea As Long
    PositionDispData     As Long
End Type

' <<<<< Boat Cassetteに関する設定 >>>>>
Private Type BoatCassItemColorType
    AreaUseFlag          As Integer
    PositionNameDispArea As Long
    PositionNameDisp     As Long
    PositionDispDataArea As Long
    PositionDispData     As Long
End Type

' <<<<<  >>>>>
Public Type ChuckWashItemColorType
    AreaUseFlag            As Integer
    CCPositionNameDispArea As Long
    CCPositionNameDisp     As Long
    CCPositionArea         As Long
End Type

' <<<<< Scheduler Areaに関する設定 >>>>>
Public Type SchedulerItemColorType
    AreaUseFlag         As Integer
    SchedulerPanel      As Long
    SchedulerTitleDisp1 As Long
    SchedulerTitleDisp2 As Long
    SchedulerDataDisp1  As Long
    SchedulerDataDisp2  As Long
End Type

' <<<<< Delivery Areaに関する設定 >>>>>
Public Type DeliveryItemColorType
    AreaUseFlag             As Integer
    DeliveryPosNameDispArea As Long
    DeliveryPosNameDisp     As Long
End Type

' <<<<< 設定色ｴﾘｱ統括構造体 >>>>>
Public Type MonSetAreaColorType
    MonitorBackColor            As Long
    LdItemColor                 As LoaderItemColorType
    BathItemColor               As BathItemColorType
    UlItemColor                 As UnloaderItemColorType
    ConvItemColor               As ConveyorItemColorType
    ArmItemColor                As ArmItemColorType
    EqStItemColor               As EqStItemColorType
    AlarmItemColor              As AlarmDispItemColorType
    OtherRexDataItemColor       As OtherRexDataItemColorType
    TimeKindItemColor           As TimeKindPanelItemColorType
    TimeDataItemColor           As TimeDataItemColorType
    LdConvItemColor             As LoaderConvItemColorType
    SmifItemColor               As SmifItemColorType
    BoatCassItemColor           As BoatCassItemColorType
    OtherItemColor              As OtherItemColorType
    CWItemColor                 As ChuckWashItemColorType
    wScItemColor                As SchedulerItemColorType
    wDeliveryItemColor          As DeliveryItemColorType
End Type
'
Public MonAreaColor As MonSetAreaColorType

Public DefFileNothing As Integer     ' 0:あり 1:なし
                                     
' 色設定ﾃﾞﾌｫﾙﾄﾌｧｲﾙが無い場合の使用色
Private Const DEF_COLOR_BK& = &H0
Private Const DEF_COLOR_WHT& = &HFFFFFF
Private Const DEF_COLOR_GLY& = &H808080

Public Function AreaColorDataSettingInitialize(nAreaName As String, nSectionName As String, nColorData As String) As Integer
    
    Dim I1     As Integer
    Dim intRet As Integer
    
    intRet% = 0
    Select Case nAreaName$
        Case "MAIN":             I1% = InitSetMainAreaColorData(nSectionName$, nColorData$)
        Case "LOADER":           I1% = InitSetLoaderAreaColorData(nSectionName$, nColorData$)
        Case "BATH":             I1% = InitSetBathAreaColorData(nSectionName$, nColorData$)
        Case "UNLOADER":         I1% = InitSetUnloaderAreaColorData(nSectionName$, nColorData$)
        Case "CONVEYOR":         I1% = InitSetConveyorAreaColorData(nSectionName$, nColorData$)
        Case "ARM":              I1% = InitSetArmAreaColorData(nSectionName$, nColorData$)
        Case "EQUIPMENT_STATUS": I1% = InitSetEqStatusAreaColorData(nSectionName$, nColorData$)
        Case "ALARM_DISPLAY":    I1% = InitSetAlarmAreaColorData(nSectionName$, nColorData$)
        Case "REX_DATA":         I1% = InitSetRexDataAreaColorData(nSectionName$, nColorData$)
        Case "TIME_KIND":        I1% = InitSetTimeKindAreaColorData(nSectionName$, nColorData$)
        Case "TIME_DATA":        I1% = InitSetTimeDataAreaColorData(nSectionName$, nColorData$)
        Case "LOADER_CONV":      I1% = InitSetLdConvAreaColorData(nSectionName$, nColorData$)
        Case "SMIF":             I1% = InitSetSmifAreaColorData(nSectionName$, nColorData$)
        Case "BOAT":             I1% = InitSetBoatCassAreaColorData(nSectionName$, nColorData$)
        Case "OTHER_PANEL":      I1% = InitSetOtherPanelAreaColorData(nSectionName$, nColorData$)
        Case "CHUCK_WASH":       I1% = InitSetChuckWashAreaColorData(nSectionName$, nColorData$)
        Case "SCHEDULER_PANEL":  I1% = InitSetSchedulerPanelAreaColorData(nSectionName$, nColorData$)
        Case "DELIVERY_POS":     I1% = InitSetDeliveryPosAreaColorData(nSectionName$, nColorData$)
        Case Else
            ' 該当ｴﾘｱなし(ｴﾘｱ未定義)
            intRet% = 1
    End Select
    
    If I1% <> 0 Then
        ' 該当項目なし(項目未定義)
        intRet% = 2
    End If
    
    AreaColorDataSettingInitialize% = intRet%
    
End Function

Private Sub DefaultColorSet()
    
    Dim ICount As Integer
    
    ' ﾃﾞﾌｫﾙﾄ設定色ﾌｧｲﾙが存在しない場合このﾙｰﾁﾝで設定する
    
    ' [LOADER]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.LdItemColor.PositionNameDispArea& = DEF_COLOR_GLY&
    MonAreaColor.LdItemColor.PositionNameDisp& = DEF_COLOR_WHT&
    MonAreaColor.LdItemColor.PositionDispDataArea& = DEF_COLOR_WHT&
    MonAreaColor.LdItemColor.PositionDispData& = DEF_COLOR_BK&
    ' [BATH]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.BathItemColor.PositionNameDispArea& = DEF_COLOR_GLY&
    MonAreaColor.BathItemColor.PositionNameDisp& = DEF_COLOR_WHT&
    MonAreaColor.BathItemColor.PositionDispDataArea& = DEF_COLOR_WHT&
    MonAreaColor.BathItemColor.PositionDispData& = DEF_COLOR_BK&
    ' Ins. 2000/06/12 by H.Tozawa ***
    MonAreaColor.BathItemColor.HalfAutoDisp& = DEF_COLOR_GLY&
    MonAreaColor.BathItemColor.ChemicalChangeDisp& = DEF_COLOR_GLY&
    MonAreaColor.BathItemColor.BathOffDisp& = DEF_COLOR_GLY&
    MonAreaColor.BathItemColor.ManualDisp& = DEF_COLOR_GLY&
    ' ***
    ' [UNLOADER]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.UlItemColor.PositionNameDispArea& = DEF_COLOR_GLY&
    MonAreaColor.UlItemColor.PositionNameDisp& = DEF_COLOR_WHT&
    MonAreaColor.UlItemColor.PositionDispDataArea& = DEF_COLOR_WHT&
    MonAreaColor.UlItemColor.PositionDispData& = DEF_COLOR_BK&
    ' [CONVEYOR]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.ConvItemColor.PositionNameDispArea& = DEF_COLOR_GLY&
    MonAreaColor.ConvItemColor.PositionNameDisp& = DEF_COLOR_WHT&
    MonAreaColor.ConvItemColor.PositionDispDataArea& = DEF_COLOR_WHT&
    MonAreaColor.ConvItemColor.PositionDispData& = DEF_COLOR_BK&
    ' [ARM]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.ArmItemColor.ArmMoveArea& = DEF_COLOR_BK&
    MonAreaColor.ArmItemColor.ArmColor& = DEF_COLOR_WHT&
    ' Ins. 2000/06/12 by H.Tozawa ***
    MonAreaColor.ArmItemColor.ArmHalf& = DEF_COLOR_GLY&
    MonAreaColor.ArmItemColor.ManualDisp& = DEF_COLOR_GLY&
    ' ***
    ' [EQUIPMENT_STATUS]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.EqStItemColor.EqStatusPanel& = DEF_COLOR_BK&
    MonAreaColor.EqStItemColor.EqStatusDataTitleDisp1& = DEF_COLOR_WHT&
    MonAreaColor.EqStItemColor.EqStatusDataTitleDisp2& = DEF_COLOR_WHT&
    MonAreaColor.EqStItemColor.EqStatusDataDisp1& = DEF_COLOR_WHT&
    MonAreaColor.EqStItemColor.EqStatusDataDisp2& = DEF_COLOR_WHT&
    MonAreaColor.EqStItemColor.EqStatusDataDisp3& = DEF_COLOR_WHT&
    ' [ALARM_DISPLAY]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.AlarmItemColor.AlarmPanel& = DEF_COLOR_BK&
    MonAreaColor.AlarmItemColor.NoAlarmDisp& = DEF_COLOR_WHT&
    ' [REX_DATA]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.OtherRexDataItemColor.RexPanelTitleBack& = DEF_COLOR_BK&
    MonAreaColor.OtherRexDataItemColor.RexPanelTitle& = DEF_COLOR_WHT&
    MonAreaColor.OtherRexDataItemColor.RexKindTitle& = DEF_COLOR_WHT&
    MonAreaColor.OtherRexDataItemColor.RexData& = DEF_COLOR_WHT&
    ' Ins. 2000/03/01 by T.Yamashita ===
    MonAreaColor.OtherRexDataItemColor.RexData1& = DEF_COLOR_WHT&
    ' ===
    ' [TIME_KIND]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.TimeKindItemColor.TimeNamePanel1& = DEF_COLOR_BK&
    MonAreaColor.TimeKindItemColor.TimeNamePanel2& = DEF_COLOR_GLY&
    MonAreaColor.TimeKindItemColor.TimeNameDisp& = DEF_COLOR_WHT&
    ' [TIME_DATA]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.TimeDataItemColor.TimeDataPanel1& = DEF_COLOR_BK&
    MonAreaColor.TimeDataItemColor.TimeDataPanel2& = DEF_COLOR_GLY&
    MonAreaColor.TimeDataItemColor.TimeData& = DEF_COLOR_WHT&
    MonAreaColor.TimeDataItemColor.QdrDataDispArea& = DEF_COLOR_WHT&
    MonAreaColor.TimeDataItemColor.QdrData& = DEF_COLOR_BK&
    MonAreaColor.TimeDataItemColor.OverEtchDisp& = DEF_COLOR_WHT&
    MonAreaColor.TimeDataItemColor.ChemicalChangeDisp& = DEF_COLOR_WHT&
    MonAreaColor.TimeDataItemColor.BathOffDisp& = DEF_COLOR_WHT&
    ' Ins. 2000/06/12 by H.Tozawa ***
    MonAreaColor.TimeDataItemColor.AutoAdditionDisp& = DEF_COLOR_GLY&
    ' ***
    ' [SCHEDULER_PANEL]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.wScItemColor.SchedulerPanel& = DEF_COLOR_BK&
    MonAreaColor.wScItemColor.SchedulerTitleDisp1& = DEF_COLOR_WHT&
    MonAreaColor.wScItemColor.SchedulerTitleDisp2& = DEF_COLOR_WHT&
    MonAreaColor.wScItemColor.SchedulerDataDisp1& = DEF_COLOR_WHT&
    MonAreaColor.wScItemColor.SchedulerDataDisp2& = DEF_COLOR_WHT&
    ' [DELIVERY_POS]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.wDeliveryItemColor.DeliveryPosNameDispArea& = DEF_COLOR_GLY&
    MonAreaColor.wDeliveryItemColor.DeliveryPosNameDisp& = DEF_COLOR_WHT&
    ' [OTHER_PANEL]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.OtherItemColor.OtherPanel& = DEF_COLOR_BK&
    MonAreaColor.OtherItemColor.OtherTitleDisp1& = DEF_COLOR_WHT&
    MonAreaColor.OtherItemColor.OtherTitleDisp2& = DEF_COLOR_WHT&
    MonAreaColor.OtherItemColor.OtherDataDisp1& = DEF_COLOR_WHT&
    ' [CHUCK_WASH]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.CWItemColor.CCPositionNameDispArea& = DEF_COLOR_GLY&
    MonAreaColor.CWItemColor.CCPositionNameDisp& = DEF_COLOR_WHT&
    MonAreaColor.CWItemColor.CCPositionArea& = DEF_COLOR_GLY&
    ' [MAIN]
    ICount% = ICount% + 1
    GoSub DefaultColorSet_SetItem
    MonAreaColor.MonitorBackColor& = DEF_COLOR_BK&
    '
    Exit Sub
    
' <<<<< ﾃﾞﾌｫﾙﾄﾌｧｲﾙ作成の為構造体に格納 >>>>>
DefaultColorSet_SetItem:
    ' 構造体再定義
    ReDim Preserve SetItem(1 To ICount%) As SettingItemType
    '
    Select Case ICount%
        Case LOADER_AREA_NO%
            SetItem(ICount%).sTitle$ = "LOADER"
            SetItem(ICount%).SItem$(1) = "PositionNameDispArea"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_GLY&
            SetItem(ICount%).SItem$(2) = "PositionName"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "PositionDispArea"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "PositionDispData"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_BK&
            SetItem(ICount%).ItemCount% = 4
        Case BATH_AREA_NO%
            SetItem(ICount%).sTitle$ = "BATH"
            SetItem(ICount%).SItem$(1) = "PositionNameDispArea"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_GLY&
            SetItem(ICount%).SItem$(2) = "PositionName"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "PositionDispArea"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "PositionDispData"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_BK&
            ' Ins. 2000/06/03 E.Harasawa **
            ' SetItem(ICount%).ItemCount% = 4
            SetItem(ICount%).SItem$(5) = "HalfAutoDisplay"
            SetItem(ICount%).Sdata$(5) = DEF_COLOR_GLY& ' &HFF00FF       ' ﾏｾﾞﾝﾀ
            SetItem(ICount%).SItem$(6) = "ChemicalChangeDisplay"
            SetItem(ICount%).Sdata$(6) = DEF_COLOR_GLY& ' &HFF           ' 赤
            SetItem(ICount%).SItem$(7) = "BathOffDisplay"
            SetItem(ICount%).Sdata$(7) = DEF_COLOR_GLY& ' &HFF00         ' 緑
            SetItem(ICount%).SItem$(8) = "ManualDiplay"
            SetItem(ICount%).Sdata$(8) = DEF_COLOR_GLY& ' &HFF00FF       ' ﾏｾﾞﾝﾀ
            SetItem(ICount%).ItemCount% = 8
            ' **
        Case UNLOADER_AREA_NO%
            SetItem(ICount%).sTitle$ = "UNLOADER"
            SetItem(ICount%).SItem$(1) = "PositionNameDispArea"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_GLY&
            SetItem(ICount%).SItem$(2) = "PositionName"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "PositionDispArea"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "PositionDispData"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_BK&
            SetItem(ICount%).ItemCount% = 4
        Case CONVEYER_AREA_NO%
            SetItem(ICount%).sTitle$ = "CONVEYOR"
            SetItem(ICount%).SItem$(1) = "PositionNameDispArea"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_GLY&
            SetItem(ICount%).SItem$(2) = "PositionName"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "PositionDispArea"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "PositionDispData"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_BK&
            SetItem(ICount%).ItemCount% = 4
        Case ARM_AREA_NO%
            SetItem(ICount%).sTitle$ = "ARM"
            SetItem(ICount%).SItem$(1) = "ArmMoveArea"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(2) = "ArmColor"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            ' Ins. 2000/06/03 E.Harasawa **
            ' SetItem(ICount%).ItemCount% = 2
            SetItem(ICount%).SItem$(3) = "ArmHalf"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_GLY& ' &HFF00FF       ' ﾏｾﾞﾝﾀ
            SetItem(ICount%).SItem$(4) = "ManualDisplay"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_GLY& ' &HFF00FF       ' ﾏｾﾞﾝﾀ
            SetItem(ICount%).ItemCount% = 4
            ' **
        Case EQ_STATUS_AREA_NO%
            SetItem(ICount%).sTitle$ = "EQUIPMENT_STATUS"
            SetItem(ICount%).SItem$(1) = "EquipmentStatusPanel"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(2) = "EquipmentDataTitle1"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "EquipmentDataTitle2"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "EquipmentData1"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(5) = "EquipmentData2"
            SetItem(ICount%).Sdata$(5) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(6) = "EquipmentData3"
            SetItem(ICount%).Sdata$(6) = DEF_COLOR_WHT&
            SetItem(ICount%).ItemCount% = 6
        Case ALARM_DISP_AREA_NO%
            SetItem(ICount%).sTitle$ = "ALARM_DISPLAY"
            SetItem(ICount%).SItem$(1) = "AlarmPanel"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(2) = "NoAlarmDisp"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).ItemCount% = 2
        Case REX_DATA_DISP_AREA_NO%
            SetItem(ICount%).sTitle$ = "REX_DATA"
            SetItem(ICount%).SItem$(1) = "RexPanelTitleBack"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(2) = "RexPanelTitle"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "RexKindTitle"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "RexData"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_WHT&
            ' Ins. 2000/03/01 by T.Yamashita ===
            SetItem(ICount%).SItem$(5) = "RexEtcData"
            SetItem(ICount%).Sdata$(5) = DEF_COLOR_WHT&
            ' ===
            ' Rep. 2000/03/01 by T.Yamashita ===
            'SetItem(Icount%).ItemCount% = 4
            SetItem(ICount%).ItemCount% = 5
            ' ===
        Case TIME_DATA_KIND_DISP_AREA_NO%
            SetItem(ICount%).sTitle$ = "TIME_KIND"
            SetItem(ICount%).SItem$(1) = "TimeKindBPanel1"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(2) = "TimeKindBPanel2"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_GLY&
            SetItem(ICount%).SItem$(3) = "TimeKindName"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).ItemCount% = 3
        Case TIME_DATA_DISP_AREA_NO%
            SetItem(ICount%).sTitle$ = "TIME_DATA"
            SetItem(ICount%).SItem$(1) = "TimeDataPanel1"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(2) = "TimeDataPanel2"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_GLY&
            SetItem(ICount%).SItem$(3) = "TimeData"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "QDRDataArea"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(5) = "QDRData"
            SetItem(ICount%).Sdata$(5) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(6) = "OverTimeDisplay"
            SetItem(ICount%).Sdata$(6) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(7) = "ChemicalChangeDisplay"
            SetItem(ICount%).Sdata$(7) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(8) = "BathOffDisplay"
            SetItem(ICount%).Sdata$(8) = DEF_COLOR_WHT&
            ' Ins. 2000/06/12 by H.Tozawa ***
            ' SetItem(ICount%).ItemCount% = 8
            SetItem(ICount%).SItem$(9) = "AutoAdditionDisplay"
            SetItem(ICount%).Sdata$(9) = DEF_COLOR_GLY&
            SetItem(ICount%).ItemCount% = 9
            ' ***
        Case OTHER_AREA_NO%
            SetItem(ICount%).sTitle$ = "OTHER_PANEL"
            SetItem(ICount%).SItem$(1) = "OtherPanel"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(2) = "OtherTitleDisp1"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "OtherTitleDisp2"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "OtherDataDisp1"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_WHT&
            SetItem(ICount%).ItemCount% = 4
        Case CHUCKWASH_AREA_NO%
            SetItem(ICount%).sTitle$ = "CHUCK_WASH"
            SetItem(ICount%).SItem$(1) = "ChuckWashNameDispArea"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_GLY&
            SetItem(ICount%).SItem$(2) = "ChuckWashName"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "ChuckWashDispArea"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_GLY&
            SetItem(ICount%).ItemCount% = 3
        Case MAIN_AREA_NO%
            SetItem(ICount%).sTitle$ = "MAIN"
            SetItem(ICount%).SItem$(1) = "MainMonitor"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).ItemCount% = 1
        Case SCHEDULER_AREA_NO%
            SetItem(ICount%).sTitle$ = "SCHEDULER_PANEL"
            SetItem(ICount%).SItem$(1) = "SchedulerPanel"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_BK&
            SetItem(ICount%).SItem$(2) = "SchedulerTitleDisp1"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(3) = "SchedulerTitleDisp2"
            SetItem(ICount%).Sdata$(3) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(4) = "SchedulerDataDisp1"
            SetItem(ICount%).Sdata$(4) = DEF_COLOR_WHT&
            SetItem(ICount%).SItem$(5) = "SchedulerDataDisp2"
            SetItem(ICount%).Sdata$(5) = DEF_COLOR_WHT&
            SetItem(ICount%).ItemCount% = 5
        Case DELIVERY_AREA_NO%
            SetItem(ICount%).sTitle$ = "DELIVERY_POS"
            SetItem(ICount%).SItem$(1) = "DeliveryPosNameDispArea"
            SetItem(ICount%).Sdata$(1) = DEF_COLOR_GLY&
            SetItem(ICount%).SItem$(2) = "DeliveryPositionName"
            SetItem(ICount%).Sdata$(2) = DEF_COLOR_WHT&
            SetItem(ICount%).ItemCount% = 2
    End Select
Return

End Sub

Private Function InitSetChuckWashAreaColorData(SetSection As String, SetColor As String) As Integer

    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.CWItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "ChuckWashNameDispArea": MonAreaColor.CWItemColor.CCPositionNameDispArea& = SetColor$
        Case "ChuckWashName":         MonAreaColor.CWItemColor.CCPositionNameDisp& = SetColor$
        Case "ChuckWashDispArea":     MonAreaColor.CWItemColor.CCPositionArea& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetChuckWashAreaColorData% = IntRtn%
    
End Function

Private Function InitSetOtherPanelAreaColorData(SetSection As String, SetColor As String) As Integer
        
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.OtherItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "OtherPanel":      MonAreaColor.OtherItemColor.OtherPanel& = SetColor$
        Case "OtherTitleDisp1": MonAreaColor.OtherItemColor.OtherTitleDisp1& = SetColor$
        Case "OtherTitleDisp2": MonAreaColor.OtherItemColor.OtherTitleDisp2& = SetColor$
        Case "OtherDataDisp1":  MonAreaColor.OtherItemColor.OtherDataDisp1& = SetColor$
        Case "OtherDataDisp2":  MonAreaColor.OtherItemColor.OtherDataDisp2& = SetColor$
        Case "OtherDataDisp3":  MonAreaColor.OtherItemColor.OtherDataDisp3& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetOtherPanelAreaColorData% = IntRtn%
    
End Function

'
' ｴﾘｱ毎のﾃﾞｰﾀを取得
'
Public Sub GetSettingItemType(nArea As Integer, ItemSet As SettingItemType)
    
    ItemSet = DummySetItem(nArea%)
    
End Sub

'
' 表示色変更を行う場所の色を格納する
'
Private Function InitSetLoaderAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.LdItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "PositionNameDispArea": MonAreaColor.LdItemColor.PositionNameDispArea& = SetColor$
        Case "PositionName":         MonAreaColor.LdItemColor.PositionNameDisp& = SetColor$
        Case "PositionDispArea":     MonAreaColor.LdItemColor.PositionDispDataArea& = SetColor$
        Case "PositionDispData":     MonAreaColor.LdItemColor.PositionDispData& = SetColor$
        Case Else
            ' 該当項目なし(項目未定義)
            IntRtn% = 1
    End Select
    
    InitSetLoaderAreaColorData% = IntRtn%
    
End Function

Private Function InitSetBathAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.BathItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "PositionNameDispArea":    MonAreaColor.BathItemColor.PositionNameDispArea& = SetColor$
        Case "PositionName":            MonAreaColor.BathItemColor.PositionNameDisp& = SetColor$
        Case "PositionDispArea":        MonAreaColor.BathItemColor.PositionDispDataArea& = SetColor$
        Case "PositionDispData":        MonAreaColor.BathItemColor.PositionDispData& = SetColor$
        Case "HalfAutoDisplay":         MonAreaColor.BathItemColor.HalfAutoDisp& = SetColor$
        Case "ChemicalChangeDisplay":   MonAreaColor.BathItemColor.ChemicalChangeDisp& = SetColor$
        Case "BathOffDisplay":          MonAreaColor.BathItemColor.BathOffDisp& = SetColor$
        ' Ins. 2000/06/03 E.Harasawa **
        Case "ManualDisplay":           MonAreaColor.BathItemColor.ManualDisp& = SetColor$
        ' **
        Case Else
            ' 該当項目なし(項目未定義)
            IntRtn% = 1
    End Select
    
    InitSetBathAreaColorData% = IntRtn%
    
End Function

Private Function InitSetUnloaderAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.UlItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "PositionNameDispArea": MonAreaColor.UlItemColor.PositionNameDispArea& = SetColor$
        Case "PositionName":         MonAreaColor.UlItemColor.PositionNameDisp& = SetColor$
        Case "PositionDispArea":     MonAreaColor.UlItemColor.PositionDispDataArea& = SetColor$
        Case "PositionDispData":     MonAreaColor.UlItemColor.PositionDispData& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetUnloaderAreaColorData% = IntRtn%
    
End Function

Private Function InitSetConveyorAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.ConvItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "PositionNameDispArea": MonAreaColor.ConvItemColor.PositionNameDispArea& = SetColor$
        Case "PositionName":         MonAreaColor.ConvItemColor.PositionNameDisp& = SetColor$
        Case "PositionDispArea":     MonAreaColor.ConvItemColor.PositionDispDataArea& = SetColor$
        Case "PositionDispData":     MonAreaColor.ConvItemColor.PositionDispData& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetConveyorAreaColorData% = IntRtn%
    
End Function

Private Function InitSetArmAreaColorData(SetSection As String, SetColor As String) As Integer
        
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.ArmItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "ArmMoveArea": MonAreaColor.ArmItemColor.ArmMoveArea& = SetColor$
        Case "ArmStopArea": MonAreaColor.ArmItemColor.ArmStopArea& = SetColor$
        Case "ArmColor":    MonAreaColor.ArmItemColor.ArmColor& = SetColor$
        Case "ArmHalf":     MonAreaColor.ArmItemColor.ArmHalf& = SetColor$
        ' Ins. 2000/06/03 E.Harasawa **
        Case "ManualDisplay":   MonAreaColor.ArmItemColor.ManualDisp& = SetColor$
        ' **
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetArmAreaColorData% = IntRtn%
    
End Function

Private Function InitSetEqStatusAreaColorData(SetSection As String, SetColor As String) As Integer
        
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.EqStItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "EquipmentStatusPanel": MonAreaColor.EqStItemColor.EqStatusPanel& = SetColor$
        Case "EquipmentDataTitle1":  MonAreaColor.EqStItemColor.EqStatusDataTitleDisp1& = SetColor$
        Case "EquipmentDataTitle2":  MonAreaColor.EqStItemColor.EqStatusDataTitleDisp2& = SetColor$
        Case "EquipmentData1":       MonAreaColor.EqStItemColor.EqStatusDataDisp1& = SetColor$
        Case "EquipmentData2":       MonAreaColor.EqStItemColor.EqStatusDataDisp2& = SetColor$
        Case "EquipmentData3":       MonAreaColor.EqStItemColor.EqStatusDataDisp3& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetEqStatusAreaColorData% = IntRtn%
    
End Function

Private Function InitSetMainAreaColorData(SetSection As String, SetColor As String) As Integer
        
    Dim IntRtn As Integer
        
    IntRtn% = 0
    Select Case SetSection$
        Case "MainMonitor": MonAreaColor.MonitorBackColor& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetMainAreaColorData% = IntRtn%
    
End Function

Private Function InitSetAlarmAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.AlarmItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "AlarmPanel":  MonAreaColor.AlarmItemColor.AlarmPanel& = SetColor$
        Case "NoAlarmDisp": MonAreaColor.AlarmItemColor.NoAlarmDisp& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetAlarmAreaColorData% = IntRtn%
    
End Function

Private Function InitSetRexDataAreaColorData(SetSection As String, SetColor As String) As Integer
        
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.OtherRexDataItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "RexPanelTitleBack": MonAreaColor.OtherRexDataItemColor.RexPanelTitleBack& = SetColor$
        Case "RexPanelTitle":     MonAreaColor.OtherRexDataItemColor.RexPanelTitle& = SetColor$
        Case "ValueKindBack":     MonAreaColor.OtherRexDataItemColor.ValueKindBack& = SetColor$
        Case "ValueKindTitle":    MonAreaColor.OtherRexDataItemColor.ValueKindTitle& = SetColor$
        Case "RexKindTitleBack":  MonAreaColor.OtherRexDataItemColor.RexKindTitleBack& = SetColor$
        Case "RexKindTitle":      MonAreaColor.OtherRexDataItemColor.RexKindTitle& = SetColor$
        Case "RexDataBack":       MonAreaColor.OtherRexDataItemColor.RexDataBack& = SetColor$
        Case "RexData":           MonAreaColor.OtherRexDataItemColor.RexData = SetColor$
        ' Ins. 2000/03/01 by T.Yamashita ===
        Case "RexEtcData":        MonAreaColor.OtherRexDataItemColor.RexData1 = SetColor$
        ' ===
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetRexDataAreaColorData% = IntRtn%
    
End Function

Private Function InitSetTimeKindAreaColorData(SetSection As String, SetColor As String) As Integer
        
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.TimeKindItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "TimeKindBPanel1": MonAreaColor.TimeKindItemColor.TimeNamePanel1& = SetColor$
        Case "TimeKindBPanel2": MonAreaColor.TimeKindItemColor.TimeNamePanel2& = SetColor$
        Case "TimeKindName":    MonAreaColor.TimeKindItemColor.TimeNameDisp& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetTimeKindAreaColorData% = IntRtn%
    
End Function

Private Function InitSetTimeDataAreaColorData(SetSection As String, SetColor As String) As Integer
        
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.TimeDataItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "TimeDataPanel1":        MonAreaColor.TimeDataItemColor.TimeDataPanel1& = SetColor$
        Case "TimeDataPanel2":        MonAreaColor.TimeDataItemColor.TimeDataPanel2& = SetColor$
        Case "TimeData":              MonAreaColor.TimeDataItemColor.TimeData& = SetColor$
        Case "QDRDataArea":           MonAreaColor.TimeDataItemColor.QdrDataDispArea& = SetColor$
        Case "QDRData":               MonAreaColor.TimeDataItemColor.QdrData& = SetColor$
        Case "OverTimeDisplay":       MonAreaColor.TimeDataItemColor.OverEtchDisp& = SetColor$
        Case "ChemicalChangeDisplay": MonAreaColor.TimeDataItemColor.ChemicalChangeDisp& = SetColor$
        Case "BathOffDisplay":        MonAreaColor.TimeDataItemColor.BathOffDisp& = SetColor$
        ' Ins. 2000/06/12 by H.Tozawa ***
        Case "AutoAdditionDisplay":   MonAreaColor.TimeDataItemColor.AutoAdditionDisp& = SetColor$
        ' ***
        Case Else
            ' 項目未定義
            IntRtn% = 0
    End Select
    
    InitSetTimeDataAreaColorData% = IntRtn%
    
End Function

Private Function InitSetLdConvAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.LdConvItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "PositionNameDispArea": MonAreaColor.LdConvItemColor.PositionNameDispArea& = SetColor$
        Case "PositionName":         MonAreaColor.LdConvItemColor.PositionNameDisp& = SetColor$
        Case "PositionDispArea":     MonAreaColor.LdConvItemColor.PositionDispDataArea& = SetColor$
        Case "PositionDispData":     MonAreaColor.LdConvItemColor.PositionDispData& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetLdConvAreaColorData% = IntRtn%
    
End Function

Private Function InitSetSmifAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.SmifItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "PositionNameDispArea": MonAreaColor.SmifItemColor.PositionNameDispArea& = SetColor$
        Case "PositionName":         MonAreaColor.SmifItemColor.PositionNameDisp& = SetColor$
        Case "PositionDispArea":     MonAreaColor.SmifItemColor.PositionDispDataArea& = SetColor$
        Case "PositionDispData":     MonAreaColor.SmifItemColor.PositionDispData& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetSmifAreaColorData% = IntRtn%
    
End Function

Private Function InitSetBoatCassAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.BoatCassItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "PositionNameDispArea": MonAreaColor.BoatCassItemColor.PositionNameDispArea& = SetColor$
        Case "PositionName":         MonAreaColor.BoatCassItemColor.PositionNameDisp& = SetColor$
        Case "PositionDispArea":     MonAreaColor.BoatCassItemColor.PositionDispDataArea& = SetColor$
        Case "PositionDispData":     MonAreaColor.BoatCassItemColor.PositionDispData& = SetColor$
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetBoatCassAreaColorData% = IntRtn%
    
End Function

Private Function InitSetSchedulerPanelAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.wScItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "SchedulerPanel": MonAreaColor.wScItemColor.SchedulerPanel& = CLng(SetColor$)
        Case "SchedulerTitleDisp1": MonAreaColor.wScItemColor.SchedulerTitleDisp1& = CLng(SetColor$)
        Case "SchedulerTitleDisp2": MonAreaColor.wScItemColor.SchedulerTitleDisp2& = CLng(SetColor$)
        Case "SchedulerDataDisp1": MonAreaColor.wScItemColor.SchedulerDataDisp1& = CLng(SetColor$)
        Case "SchedulerDataDisp2": MonAreaColor.wScItemColor.SchedulerDataDisp2& = CLng(SetColor$)
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetSchedulerPanelAreaColorData% = IntRtn%
    
End Function

Private Function InitSetDeliveryPosAreaColorData(SetSection As String, SetColor As String) As Integer
    
    Dim IntRtn As Integer
    
    IntRtn% = 0
    
    ' ｴﾘｱ使用ﾌﾗｸﾞON
    MonAreaColor.wDeliveryItemColor.AreaUseFlag% = 1
    Select Case SetSection$
        Case "DeliveryPosNameDispArea": MonAreaColor.wDeliveryItemColor.DeliveryPosNameDispArea& = CLng(SetColor$)
        Case "DeliveryPositionName":    MonAreaColor.wDeliveryItemColor.DeliveryPosNameDisp& = CLng(SetColor$)
        Case Else
            ' 項目未定義
            IntRtn% = 1
    End Select
    
    InitSetDeliveryPosAreaColorData% = IntRtn%

End Function

'
' 設定ﾌｧｲﾙのｺﾝﾄﾛｰﾙを行う(ｵｰﾌﾟﾝ、読み出し、構造体格納、ｸﾛｰｽﾞまで)
'
Public Function ItemSetFileControl(FileName As String) As Integer
    
    Dim intReturn As Integer
    Dim FileNum   As Integer
    Dim Ip1       As Integer
    Dim AreaCount As Integer
    Dim ItemCount As Integer
    Dim TitleFlag As Integer
    Dim StrD1     As String
    Dim ReadData  As String
    Dim ItemData  As String
        
    Err = 0: On Local Error Resume Next
    
    FileNum% = FreeFile
    
    intReturn% = 0
    
    ' 指定ﾌｧｲﾙが存在するか確認する
    If Dir(FileName$) <> "" Then
        ' 存在するのでﾌｧｲﾙを開く
        Open FileName$ For Input As FileNum%
        If Err <> 0 Then
            GoSub ItemSetFileControl_ErrExit
        End If
        
        ' ---- ﾌｧｲﾙｵｰﾌﾟﾝ成功、引き続き設定ﾃﾞｰﾀ読み出し
        Do
            Line Input #FileNum%, ReadData$          ' 1行読み出す
            If Err <> 0 Then
                GoSub ItemSetFileControl_ErrExit
            End If
            
            ' 読み出したﾃﾞｰﾀを解析して構造体に格納
            If Left$(ReadData$, 1) <> FILE_COMMENT_STR$ Then
                ' ｺﾒﾝﾄ行以外
                ItemData$ = "": StrD1$ = "": TitleFlag% = 0
                For Ip1% = 1 To FILE_LINE_CHARA_MAX%
                    ' 1文字ずつ取り出す
                    StrD1$ = Mid$(ReadData$, Ip1%, 1)
            
                    If Trim$(StrD1$) <> "" Then
                        If StrD1$ = FILE_ST_TITLE_STR$ Then       ' StrD1$ = "["
                            ' ﾀｲﾄﾙ行
                            AreaCount% = AreaCount% + 1
                            ReDim Preserve SetItem(1 To AreaCount%) As SettingItemType
                            ' ItemData$ = ItemData$ & StrD1$
                            ItemCount% = 0
                            '
                        ElseIf StrD1$ = FILE_ED_TITLE_STR$ Then   ' StrD1$ = "]"
                            ' ﾀｲﾄﾙ行の終わり
                            ' ItemData$ = ItemData$ & StrD1$
                            SetItem(AreaCount%).sTitle$ = Trim$(ItemData$)
                            ItemData$ = ""
                            TitleFlag% = 1
                            Exit For
                            '
                        ElseIf StrD1$ = FILE_DIVID_STR$ Then      ' StrD1$ = "="
                            ' ﾃﾞｰﾀの区切り(ﾃﾞｰﾀﾀｲﾄﾙ)
                            ItemCount% = ItemCount% + 1
                            SetItem(AreaCount%).SItem$(ItemCount%) = Trim$(ItemData$)
                            ItemData$ = ""
                        Else
                            ' ﾃﾞｰﾀ
                            ItemData$ = ItemData$ & StrD1$
                        End If
                    End If
                Next Ip1%
                
                If TitleFlag% = 0 Then
                    ' ﾀｲﾄﾙ行以外
                    SetItem(AreaCount%).Sdata$(ItemCount%) = Trim$(ItemData$)
                    SetItem(AreaCount%).ItemCount% = ItemCount%
                    
                    ' 構造体に格納
                    intReturn% = AreaColorDataSettingInitialize(SetItem(AreaCount%).sTitle$, SetItem(AreaCount%).SItem$(ItemCount%), SetItem(AreaCount%).Sdata$(ItemCount%))
                    '
                End If
            Else
            
            End If
            '
            ' ｱｲﾃﾑ数の格納
            '
        Loop Until EOF(FileNum%)
        
        Close #FileNum%
        
        ' 作業用構造体に移す
        Call SetWorkItemDataCopy(DummySetItem())
        
        If Err <> 0 Then
            intReturn% = Err
        End If
        
        ItemSetFileControl = intReturn%
        
    End If
    
Exit Function

' <<<<< Process Error Exit >>>>>
ItemSetFileControl_ErrExit:
    intReturn% = Err
    ItemSetFileControl = intReturn%
    Exit Function
Return

End Function

'
' ｴﾘｱ毎のﾃﾞｰﾀを返す
'
Public Sub SetSettingItemType(nArea As Integer, ItemSet As SettingItemType)
    
    DummySetItem(nArea%) = ItemSet
    
End Sub

'
' 作業用設定項目構造体に移す
'
Private Sub SetWorkItemDataCopy(Workitem() As SettingItemType)
    
    Dim L1 As Integer
    
    For L1% = 1 To UBound(SetItem)
        ReDim Preserve Workitem(1 To L1%) As SettingItemType
        Workitem(L1%) = SetItem(L1%)
    Next L1%
    
End Sub

Public Function MonSetColorDataSave() As Integer
    '
    '
    '
    Dim L1           As Integer
    Dim IntRtn       As Integer
    Dim WriteCount   As Integer
    Dim FileNum      As Integer
    Dim FileName     As String
    Dim BakFileName  As String
    Dim S1           As String
    Dim SaveData     As String
    
    Err = 0: On Local Error Resume Next
    
    S1$ = "": SaveData$ = "": IntRtn% = 0
    
    If DefFileNothing% = 0 Then
        ' ﾃﾞﾌｫﾙﾄﾌｧｲﾙが存在する
        
        ' 現在設定されているﾃﾞｰﾀを構造体に戻す
        Call SettingItemDataReturn
    
        ' 保存ﾌｧｲﾙの指定(作業用設定ﾌｧｲﾙ)
        ' FileName$ = WORK_FILE_PATH$ & WORK_FILE_NAME$
        FileName$ = SYS_SYSDRIVE$ & SYS_SCRNDIR$ & WORK_FILE_NAME$      ' 作業用設定ﾌｧｲﾙ
        FileNum% = FreeFile
    
    
        ' 前設定ﾌｧｲﾙが存在するか調べる
        If Dir(FileName$) <> "" Then
            ' 元ﾌｧｲﾙは一時保管ﾌｧｲﾙとして名前を変更してｺﾋﾟｰする
            BakFileName$ = SYS_SYSDRIVE$ & SYS_SCRNDIR$ & ONE_TIME_FILE_NAME$
            FileCopy FileName$, BakFileName$
            ' 元名称のﾌｧｲﾙは削除する
            Kill FileName$
        End If
    Else
        ' ﾃﾞﾌｫﾙﾄﾌｧｲﾙが存在しない
        FileName$ = SYS_SYSDRIVE$ & SYS_INIDIR$ & DEF_FILE_NAME$      ' ﾃﾞﾌｫﾙﾄ設定ﾌｧｲﾙ
        FileNum% = FreeFile
    End If
    
    ' **** 保存ﾌｧｲﾙを開く ****
    Open FileName$ For Append As FileNum%
    If Err <> 0 Then
        GoSub MonSetColorDataSave_ErrExit
    End If
    
    ' **** 保存するﾃﾞｰﾀを作成 ****
    ' ﾀｲﾄﾙ
    GoSub MonSetColorDataSave_TitleMake
    ' 各ｴﾘｱのﾃﾞｰﾀ
    GoSub MonSetColorDataSave_AreaDataMake
    
    ' **** 保存ﾌｧｲﾙを閉じる ****
    Close #FileNum%
    If Err <> 0 Then
        GoSub MonSetColorDataSave_ErrExit
    End If
    
    ' ここまで来たら成功とみなし一時保管ﾌｧｲﾙを削除する
    If Dir(BakFileName$) <> "" Then
        Kill BakFileName$
    End If
    
    MonSetColorDataSave% = IntRtn%
    
    Exit Function
    
' -----------------------------------------------

' <<<<< ﾌｧｲﾙへの書き込み >>>>>
MonSetColorDataSave_FileWrite:
    Print #FileNum%, SaveData$
    If Err <> 0 Then
        GoSub MonSetColorDataSave_ErrExit
    End If
    S1$ = "": SaveData$ = ""
Return

' <<<<< ﾀｲﾄﾙの作成 >>>>>
MonSetColorDataSave_TitleMake:
    S1$ = FILE_COMMENT_STR$ & Space$(1) & String$(60, "*") & vbCr
    S1$ = S1$ & FILE_COMMENT_STR$ & vbCr
    S1$ = S1$ & FILE_COMMENT_STR$ & Space$(10) & "Monitor Display Color Setting Item File" & vbCr
    S1$ = S1$ & FILE_COMMENT_STR$ & vbCr
    S1$ = S1$ & FILE_COMMENT_STR$ & Space$(40) & "Make : " & Format$(Date, "YYYY/MM/DD") & vbCr
    S1$ = S1$ & FILE_COMMENT_STR$ & vbCr
    S1$ = S1$ & FILE_COMMENT_STR$ & Space$(1) & String$(60, "*") & vbCr & FILE_COMMENT_STR$
    SaveData$ = S1$
    GoSub MonSetColorDataSave_FileWrite
Return

' <<<<< 各ｴﾘｱ毎のﾃﾞｰﾀ作成 >>>>>
MonSetColorDataSave_AreaDataMake:
    WriteCount% = 1
    Do
        S1$ = FILE_COMMENT_STR$ & vbCr
        Select Case WriteCount%
            Case LOADER_AREA_NO%
                S1$ = S1$ & "[LOADER]" & vbCr
            Case BATH_AREA_NO%
                S1$ = S1$ & "[BATH]" & vbCr
            Case UNLOADER_AREA_NO%
                S1$ = S1$ & "[UNLOADER]" & vbCr
            Case CONVEYER_AREA_NO%
                S1$ = S1$ & "[CONVEYOR]" & vbCr
            Case ARM_AREA_NO%
                S1$ = S1$ & "[ARM]" & vbCr
            Case EQ_STATUS_AREA_NO%
                S1$ = S1$ & "[EQUIPMENT_STATUS]" & vbCr
            Case ALARM_DISP_AREA_NO%
                S1$ = S1$ & "[ALARM_DISPLAY]" & vbCr
            Case REX_DATA_DISP_AREA_NO%
                S1$ = S1$ & "[REX_DATA]" & vbCr
            Case TIME_DATA_KIND_DISP_AREA_NO%
                S1$ = S1$ & "[TIME_KIND]" & vbCr
            Case TIME_DATA_DISP_AREA_NO%
                S1$ = S1$ & "[TIME_DATA]" & vbCr
            Case OTHER_AREA_NO%
                S1$ = S1$ & "[OTHER_PANEL]" & vbCr
            Case CHUCKWASH_AREA_NO%
                S1$ = S1$ & "[CHUCK_WASH]" & vbCr
            Case MAIN_AREA_NO%
                S1$ = S1$ & "[MAIN]" & vbCr
            Case SCHEDULER_AREA_NO%
                S1$ = S1$ & "[SCHEDULER_PANEL]" & vbCr
            Case DELIVERY_AREA_NO%
                S1$ = S1$ & "[DELIVERY_POS]" & vbCr
        End Select
        '
        For L1% = 1 To SetItem(WriteCount%).ItemCount%
            S1$ = S1$ & Left$(Trim$(SetItem(WriteCount%).SItem$(L1%)) & Space$(24), 24) & "= " & "&H" & Hex(SetItem(WriteCount%).Sdata$(L1%)) & vbCr
        Next L1%
        S1$ = S1$ & FILE_COMMENT_STR$
        SaveData$ = S1$
        GoSub MonSetColorDataSave_FileWrite
        WriteCount% = WriteCount% + 1
    Loop Until WriteCount% = UBound(SetItem) + 1
Return

' <<<<< 保存失敗時の処理 >>>>>
MonSetColorDataSave_ErrExit:
    
    If Dir(FileName$) <> "" Then
        ' 保存失敗したﾌｧｲﾙを削除する
        Kill FileName$
        ' 一時保管していたﾌｧｲﾙを元ﾌｧｲﾙとして復元する
        FileCopy BakFileName$, FileName$
        ' 一時保管していたﾌｧｲﾙを削除
        Kill BakFileName$
    End If
    '
    IntRtn% = Err
    MonSetColorDataSave% = IntRtn%
    Exit Function
Return

End Function

Private Sub SettingItemDataReturn()
    '
    ' 作業用のﾃﾞｰﾀ構造体を実ﾃﾞｰﾀ構造体に戻す
    '
    Dim L1 As Integer
    
    For L1% = 1 To UBound(SetItem)
        SetItem(L1%) = DummySetItem(L1%)
    Next L1%
    
End Sub

Public Sub AreaColorInitialize()

    Dim I1       As Integer
    Dim Fname    As String
    Dim DefFName As String
    
    ' 設定ﾌｧｲﾙ読み出し
    Fname$ = SYS_SYSDRIVE$ & SYS_SCRNDIR$ & WORK_FILE_NAME$      ' 作業用設定ﾌｧｲﾙ
    DefFName$ = SYS_SYSDRIVE$ & SYS_INIDIR$ & DEF_FILE_NAME$  ' ﾃﾞﾌｫﾙﾄ設定ﾌｧｲﾙ
    ' Fname$ = "C:\Level-8\Master\Data\" & WORK_FILE_NAME$      ' 作業用設定ﾌｧｲﾙ
    ' DefFName$ = "C:\Level-8\Master\List1\" & DEF_FILE_NAME$  ' ﾃﾞﾌｫﾙﾄ設定ﾌｧｲﾙ
    
    If Dir(Fname$) <> "" Then
        DefFileNothing% = 0
        ' 作業用設定ﾌｧｲﾙが存在する
        I1% = ItemSetFileControl(Fname$)
    Else
        ' ﾃﾞﾌｫﾙﾄﾌｧｲﾙが存在するか確認する
        If Dir(DefFName$) <> "" Then
            DefFileNothing% = 0
            ' 作業用設定ﾌｧｲﾙが無いのでﾃﾞﾌｫﾙﾄﾌｧｲﾙからの読み出し
            I1% = ItemSetFileControl(DefFName$)
        Else
            DefFileNothing% = 1
            ' ﾃﾞﾌｫﾙﾄﾌｧｲﾙも存在しない
            Call DefaultColorSet
            ' ﾃﾞﾌｫﾙﾄﾌｧｲﾙを作成
            I1% = MonSetColorDataSave
        End If
    End If

End Sub
