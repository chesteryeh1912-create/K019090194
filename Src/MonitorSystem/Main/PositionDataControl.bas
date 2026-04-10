Attribute VB_Name = "PositionDataControl"



' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ??????????????????
' ??????PositionControl.bas
' ??????????????????????
'
'
' ===========================================================================
'
'                                                   GEM300??
'
'============================================================================
'
Option Explicit

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'   Externally provisioned enumerated value
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' Load port process status
Public Enum E_LoadPortStatus
    NoCarrier = 0                   ' 0: no carrier
    MappingOK                       ' 1: mapping complete
    Processing                      ' 2: processing
    processEnd                      ' 3: processing end
    Existing = 5                    ' 5: with carrier
    MapWaiting                      ' 6: before mapping processing
End Enum

' Intermediate unit LD
Public Enum E_FrameLoaderStatus
    NoWafer = 0                     ' 0: no work
    WithWafer = 2                   ' 2: with work (Wafer + Glass)
End Enum

'<--- rep. 2018/12/11 J.Hsieh
' Transport robot status
Public Enum E_LoadRobotStatus
    NoWafer = 0                     ' 0: no work
    WithWafer = 2                   ' 2: with work
    Alignment = 21                  ' 21: alignment in progress
    AlignmentOK                     ' 22: alignment complete
    AlignmentNG                     ' 23: alignment NG
    FrameIDReading = 25             ' 25: frameID Reading
    FrameIDOK                       ' 26: frameID read OK
    FrameIDNG                       ' 27: frameID reading NG
    FrameIDCancel                   ' 28: frameIDCancel
    QRReading = 31                  ' 31: QR reading in progress
    QRReadOK                        ' 32: QR code reading complete
    QRReadNG                        ' 33: QR reading NG
    QRForceOK                       ' 34: QRFoceOK
    LaserNG = 43                    ' 43: laser irradiation NG
'    GlassDemountNG = 53             ' 53: glass peeling NG
    PeelOK = 162                    ' 162: peel processing completed
    PeelNG                          ' 63: peel processing NG
    WaferIDAlign = 71               ' 71: waferID Alignment before reading
    WaferIDAlignOK                  ' 72: waferID pre-alignment
    WaferIDAlignNG                  ' 73: waferID pre-alignment NG
    WaferIDReading = 75             ' 75: wafer ID is being read
    WaferIDOK = 176                 ' 176: waferID reading completed
    WaferIDNG = 77                  ' 77: waferID reading NG
    WaferIDCancel                   ' 78: waferIDCancel
    ToInspection = 81               ' 81: alignment return complete (ToIU)
    InspectAlignOK                  ' 82: alignment before inspection OK
    InspectAlignNG                  ' 83: alignment before inspection NG
    InspectionOK = 186              ' 186: inspection OK
    InspectionNG                    ' 187: inspection NG
    ToFrameUld = 192                ' 192: alignment return complete (to intermediate unit)
    NGWaferReturnAlign = 199        ' 199: abnormal wafer alignment return complete (to intermediate unit)
End Enum

' Alignment stage status
Public Enum E_ALStageStatus
    NoWafer = 0                     ' 0: no work
    WithWafer = 2                   ' 2: with work
    Alignment = 21                  ' 21: alignment in progress
    AlignmentOK                     ' 22: alignment complete
    AlignmentNG                     ' 23: alignment NG
    FrameIDReading = 25             ' 25: frameID Reading
    FrameIDOK                       ' 26: frameID reading completed
    FrameIDNG                       ' 27: frameID NG
    FrameIDCancel                   ' 28: frameIDCancel
    QRReading = 31                  ' 31: QR code being read
    QRReadOK                        ' 32: QR code reading complete
    QRReadNG                        ' 33: QR code reading NG
    ' Ins. 2016/03/31 by Y.Tanabe ***>
    LaserNG = 43                    ' 43: laser irradiation NG
    GlassDemountNG = 53             ' 53: glass peeling NG
    ' <***
    PeelOK = 162                    ' 162: peel processing completed
    PeelNG                          ' 163: peel processing NG
    WaferIDAlign = 171              ' 171: waferID Alignment before reading
    WaferIDAlignOK                  ' 172: waferID pre-alignment
    WaferIDAlignNG                  ' 173: waferID pre-alignment NG
    WaferIDReading = 175            ' 175: wafer ID is being read
    WaferIDOK                       ' 176: waferID reading completed
    WaferIDNG                       ' 177: waferID reading NG
    WaferIDCancel                   ' 178: waferIDCancel
    InspectAlign = 181              ' 181: before inspection Alignment
    InspectAlignOK                  ' 182: alignment before inspection OK
    InspectAlignNG                  ' 183: alignment before inspection NG
    InspectionOK = 186              ' 186: inspection OK
    InspectionNG                    ' 187: inspection NG
    ReturnAlign = 191               ' 191: alignment return operation in progress
    ReturnAlignOK                   ' 192: alignment return complete (to intermediate unit)
    ReturnAlignNG                   ' 193: alignment return NG
    NGWaferReturnAlign = 199        ' 199: abnormal wafer alignment return complete (to intermediate unit)
End Enum
Public Enum E_ALStageStatus2 ' 20221216 allen add
    NoWafer = 0                     ' 0: no work
    WithWafer = 2                   ' 2: with work
    Alignment = 21                  ' 21: alignment in progress
    AlignmentOK                     ' 22: alignment complete
    AlignmentNG                     ' 23: alignment NG
    FrameIDReading = 25             ' 25: frameID Reading
    FrameIDOK                       ' 26: frameID reading completed
    FrameIDNG                       ' 27: frameID NG
    FrameIDCancel                   ' 28: frameIDCancel
    QRReading = 31                  ' 31: QR code being read
    QRReadOK                        ' 32: QR code reading complete
    QRReadNG                        ' 33: QR code reading NG
    ' Ins. 2016/03/31 by Y.Tanabe ***>
    LaserNG = 43                    ' 43: laser irradiation NG
    GlassDemountNG = 53             ' 53: glass peeling NG
    ' <***
    PeelOK = 162                    ' 162: peel processing completed
    PeelNG                          ' 163: peel processing NG
    WaferIDAlign = 171              ' 171: waferID Alignment before reading
    WaferIDAlignOK                  ' 172: waferID pre-alignment
    WaferIDAlignNG                  ' 173: waferID pre-alignment NG
    WaferIDReading = 175            ' 175: wafer ID is being read
    WaferIDOK                       ' 176: waferID reading completed
    WaferIDNG                       ' 177: waferID reading NG
    WaferIDCancel                   ' 178: waferIDCancel
    InspectAlign = 181              ' 181: before inspection Alignment
    InspectAlignOK                  ' 82: alignment before inspection OK
    InspectAlignNG                  ' 83: alignment before inspection NG
    InspectionOK = 186              ' 186: inspection OK
    InspectionNG                    ' 187: inspection NG
    ReturnAlign = 191               ' 191: alignment return operation in progress
    ReturnAlignOK                   ' 92: alignment return complete (to intermediate unit)
    ReturnAlignNG                   ' 93: alignment return NG
    NGWaferReturnAlign = 199        ' 199: abnormal wafer alignment return complete (to intermediate unit)
End Enum
' Laser stage status
Public Enum E_LaserStageStatus
    NoWafer = 0                     '0: no work
    ' Ins. 2016/03/31 by Y.Tanabe ***>
    AlignmentOK = 22                ' 22: alignment complete
    ' <***
    WithWafer = 32                  ' 32: with work
    QRForceOK = 34                  ' 34: QRFoceOK
    LaserProcessing = 41            ' 41: during laser irradiation
    LaserOK                         ' 42: laser irradiation complete
    LaserNG                         ' 43: laser irradiation NG
    GlassDemonteing = 51            ' 51: glass peeling in progress
    GlassDemounted = 152            ' 152: glass peeling completed
'    GlassDemountNG = 53             ' 53: glass peeling NG
    PeelOK = 162                    ' 162: peel processing completed
    PeelNG                          ' 63: peel processing NG
End Enum

' Peel Stage Status
Public Enum E_PeelStageStatus
    NoWafer = 0                     ' 0: no work
    GlassDemounted = 152            ' 152: glass peeling completed
    Peeling = 161                   ' 161: peeling in process
    PeelOK                          ' 162: peel processing completed
    PeelNG                          ' 163: peel processing NG
End Enum

' Laser hood status
Public Enum E_LaserHood
    NoWafer = 0                     ' 0: no work
    LaserNG = 43                    ' 43: laser irradiation NG
'    GlassDemountNG = 53             ' 53: glass peeling NG
    WithWafer = 162                 ' 162: peel processing completed
    PeelNG                          ' 163: peel processing NG
End Enum

' Glass stripping unit status
Public Enum E_GlassDemountUnitStatus
    NoGlass = 0                     ' 0: no glass
    GlassDemounted = 252            ' 252: glass peeling completed
End Enum

' Glass Alignment Stage Status
Public Enum E_GlassALStageStatus
    NoGlass = 0                     ' 0: no glass
    WithGlass = 252                 ' 252: with glass (glass peeling completed)
    Alignment = 257                 ' 257: glass alignment now
    AlignmentOK                     ' 258: glass alignment completed
    AlignmentNG                     ' 259: glass alignment NG
End Enum


' Glass storage robot status
Public Enum E_GlassULRobotStatus
    NoGlass = 0                     ' 0: no glass
    GlassDemounted = 52             ' 52: with glass (glass peeling completed)
    WithGlass = 258                 ' 258: for a carrier?
End Enum

' Glass temporary placement stage
Public Enum E_GlassTempStageStatus
    NoGlass = 0                     ' 0: no glass
    WithGlass = 258                 ' 258: with glass
End Enum

' Intermediate unit ULD
Public Enum E_FrameUnloaderStatus
    NoWafer = 0                     ' 0: no work
    OKWafer = 192                   ' 192: alignment return complete (to intermediate unit)
    NGWafer = 199
End Enum

' Inspection cassette
Public Enum E_InsCarrier
    NoWafer = 0                     ' 0: no work
    WithWafer = 182                 ' 182: with work (wafer)
    Inspecting = 185                ' 185: inspection
    InspectOK                       ' 186: inspection OK
    InspectNG                       ' 187: inspection NG
End Enum
'  --->

' Load port type
Public Enum E_PortKind
    LoadPort = 1                    ' 1:load Port
    UnloadPort                      ' 2:unload Port
    GlassUnloadPort                 ' 3:glass Unload Port
End Enum

' Load port position type
Public Enum E_LoadPortPosKind
    LoadPort1 = 0                   ' 0:LP1
    LoadPort2                       ' 1:LP2
    UnloadPort1                     ' 2:UP1
    UnloadPort2                     ' 3:UP2
    GlassUnloadPort1                ' 4:GUP1
    GlassUnloadPort2                ' 5:GUP2
End Enum

' Stage type
Public Enum E_StageKind
    StageMin = 0
    FrameLoader1 = 0                ' 0: intermediate unit 1 LD
    FrameLoader2                    ' 1: intermediate unit 2 LD
    TransferRobot                   ' 2: transport Supply Robot
    Alignment                       ' 3: alignment stage
    TurnTableLaser                  ' 4: laser irradiation stage?????
    TurnTablePeel                   ' 5: peel processing stage
    LaserHood                       ' 6: laser hood
    GlassDemountUnit                ' 7: glass peeling unit
    GlassAlignment                  ' 8: glass Alignment Stage
    GlassStorageRobot               ' 9: glass storage robot
    GlassTempStage                  ' 10: glass temporary placement stage
    FrameUnloader1                  ' 11: Intermediate unit 1 ULD
    FrameUnloader2                  ' 12: Intermediate unit 2 ULD
    InspectionTray1_Upper           ' 13: inspection tray 1 (upper side)
    InspectionTray1_Lower           ' 14: inspection tray 1 (lower side)
    InspectionTray2_Upper           ' 15: inspection tray 2 (upper side)
    InspectionTray2_Lower           ' 16: inspection tray 2 (lower side)
    Alignment2                      ' 17: alignment stage2    ' 20221215 allen add
    StageMax = Alignment2 'InspectionTray2_Lower
End Enum

' Load port position data item
Public Enum E_LoadPortDataItem
    Status = 1                      ' 1: status
    Cover                           ' 2: cover state
    Kind                            ' 3: carrier type
    BatchNo                         ' 4: batch number
    Spare                           ' 5: empty(vacuum hold)
End Enum

' Stage position data item
Public Enum E_StageDataItem
    Status = 1                      ' 1: status
    LDCarrSlot                      ' 2: LD Carrier/Slot
    ULDCarrSlot                     ' 3: ULD Carrier Slot
    BatchNo                         ' 4: batch number
    Inspection                      ' 5: inspection status
End Enum

' Slot work in stock status
Public Enum E_SlotExistStatus
    NoWork = -1                     ' -1: no work
    WaferGlassIn = 0                ' 0: both wafer and glass
    WaferIn                         ' 1: with wafer
    GlassIn                         ' 2: with glass
End Enum

' Slot process status
Public Enum E_SlotProcStatus
    NoWork = 0                      ' 0: no work
    MappingOK                       ' 1: mapping complete
    Processing                      ' 2: processing
    NGWafer                         ' 3: NG Wafer
    LaserEnd                        ' 4: laser processing completed
    PeelEnd                         ' 5: peel processing completed
    DoubleSlot = 7                  ' 7: double slot
    CrossSlot                       ' 8: cross slot
    MatchingNG                      ' 9: match inconsistency
    processEnd = 10                 ' 10: wafer processing completed
    GlassProcessEnd                 ' 11: glass processing completed
    Skipped                         ' 12: skipped (FrameID cancellation, QR cancellation)
    Rejected                        ' 13: reject (WaferID reading NG)
    Stopped                         ' 14: ended in process???
    Aborted                         ' 15: processing was interrupted
    LostWafer                       ' 16: lost wafer (the substrate was taken out of the equipment by the operator)
    NoRecipe = 17                   ' 17: noRecipe = slot recipe set NoRecipe               ''' martin 20170705
End Enum

' Position status status
Public Enum E_PosState
    eOld = 0                        ' previous information
    eNew                            ' latest information
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'   Internal variable
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_intNameType               As Integer          ' Position name notation (0: English, 1: Japanese)
Private m_intStageMax               As Integer
Private m_clsStagePosition()        As StageDataControl
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ポジションデータの初期化を行う
Public Function InitStagePositionData(ByVal intStageMax As Integer, ByVal intNameType As Integer) As Boolean

    Dim blnRet  As Boolean
    Dim Lp1     As Integer
    Dim Lp2     As Integer

    m_intNameType% = intNameType%
    m_intStageMax% = intStageMax
    
    If intStageMax > 0 Then
        ReDim m_clsStagePosition(0& To m_intStageMax% - 1) As StageDataControl
        
        For Lp1% = 0 To m_intStageMax% - 1
            Set m_clsStagePosition(Lp1%) = New StageDataControl
            Call m_clsStagePosition(Lp1%).InitStageData(Lp1%)
            
            If IsHostSupport() Then
                g_clsStatusCtrl.SetSVID_StageStatus(Lp1%) = E_StageStatus.NoWafer
            End If
            
        Next Lp1%
        
        blnRet = True
        
    Else
        blnRet = False
    End If
    
    InitStagePositionData = blnRet
    
End Function

' ポジションデータの開放を行う
Public Sub DisposePositionData()
    Dim Lp1     As Long
    
    For Lp1& = 0 To m_intStageMax% - 1
        Set m_clsStagePosition(Lp1&) = Nothing
    Next Lp1&

    Erase m_clsStagePosition
    
End Sub

' ステージのポジションデータを設定する
Public Sub SetStagePositionData()

    Dim Lp1     As Integer
    
    For Lp1% = 0 To m_intStageMax% - 1
    
        Call m_clsStagePosition(Lp1%).SetPositionData(fncGetStagePosData(Lp1%))
    
    Next Lp1%
    
End Sub

' ステージのポジションデータを取得する
Private Function fncGetStagePosData(ByVal eStageKind As E_StageKind) As Integer()
    Dim Lp1                     As Integer
    Dim intPosData(1 To 5)      As Integer
    Dim lngPlcAddr              As Long
    
    ' ステージポジション読み取り開始アドレス
    lngPlcAddr& = GetStagePosPLCTopAddr(eStageKind)
    
    For Lp1% = 1 To 5
        intPosData(Lp1%) = fncGetMelsecData_WordBCD(lngPlcAddr& + (Lp1% - 1))
    Next Lp1%
    
    fncGetStagePosData = intPosData

End Function

' 指定したポジションの先頭アドレスを取得する
Public Function GetStagePosPLCTopAddr(ByVal eStageKind As E_StageKind) As Long
    
    Dim intPosIndex     As Integer
    Dim lngPlcAddr      As Long
    
    intPosIndex% = g_typSystemParam.typPos(eStageKind + 1&).intPosIndex%
    lngPlcAddr& = 1550& + CLng((intPosIndex) * 5)
    
    GetStagePosPLCTopAddr = lngPlcAddr&

End Function

Public Function GetCarrierPosPLCTopAddr(ByVal lngPosNum As Long) As Long
    
    Dim intPosIndex     As Integer
    Dim lngPlcAddr      As Long
    
    intPosIndex% = g_typSystemParam.typLoadPort(lngPosNum& + 1&).intPosIndex%
    lngPlcAddr& = 1550& + CLng((intPosIndex) * 5)
    
    GetCarrierPosPLCTopAddr = lngPlcAddr&

End Function

' 指定したポジションの先頭アドレスを取得する(スロット)
Public Function GetCarrierSlotPLCTopAddr(ByVal lngPortNum As Long) As Long
    
    Dim intPosKind     As Integer
    Dim lngPlcAddr      As Long

    intPosKind% = g_typSystemParam.typLoadPort(lngPortNum&).intPosKind%
    
    Select Case intPosKind%
    Case E_LoadPortPosKind.LoadPort1:           lngPlcAddr& = 10000&    ' LP1  Slot1
    Case E_LoadPortPosKind.LoadPort2:           lngPlcAddr& = 10130&    ' LP2  Slot1
    Case E_LoadPortPosKind.GlassUnloadPort1:    lngPlcAddr& = 10400&    ' GUP1 Slot1
    Case E_LoadPortPosKind.GlassUnloadPort2:    lngPlcAddr& = 10530&    ' GUP2 Slot1
    End Select
    
    GetCarrierSlotPLCTopAddr = lngPlcAddr&

End Function

' Del. 2015/10/20 by Y.Tanabe ***>
'' ステージポジションステータス変化を監視する
'Public Sub Check_StagePositionStatus()
'
'    Dim Lp1     As Integer
'
'    For Lp1% = 0 To m_intStageMax% - 1
'        Call m_clsStagePosition(Lp1%).Check_Status
'    Next Lp1%
'
'    ' 基板ロケーション変更を監視する
'    For Lp1% = 0 To m_intStageMax% - 1
'        ' Occupied-->Unoccupied
'        Call m_clsStagePosition(Lp1%).Check_SubstrateLocation(False)
'    Next Lp1%
'    For Lp1% = 0 To m_intStageMax% - 1
'        ' Unoccupied-->Occupied
'        Call m_clsStagePosition(Lp1%).Check_SubstrateLocation(True)
'    Next Lp1%
'
'End Sub
' <***

' ロードポートの名称を取得する
Public Function Get_PortName(ByVal ePortPosKind As E_LoadPortPosKind) As String

    Dim strPortName(0 To 1)     As String
    
    Select Case ePortPosKind
    Case E_LoadPortPosKind.LoadPort1
        strPortName(0) = "LP1"
        strPortName(1) = "LP1"
    
    Case E_LoadPortPosKind.LoadPort2
        strPortName(0) = "LP2"
        strPortName(1) = "LP2"
    
    Case E_LoadPortPosKind.UnloadPort1
        strPortName(0) = "UP1"
        strPortName(1) = "UP1"
    
    Case E_LoadPortPosKind.UnloadPort2
        strPortName(0) = "UP2"
        strPortName(1) = "UP2"
    
    Case E_LoadPortPosKind.GlassUnloadPort1
        strPortName(0) = "GUP1"
        strPortName(1) = "GUP1"
    
    Case E_LoadPortPosKind.GlassUnloadPort2
        strPortName(0) = "GUP2"
        strPortName(1) = "GUP2"
    End Select
    
    Get_PortName = strPortName(m_intNameType%)

End Function


' ステージのポジション名称を取得する
Public Function Get_StagePositionName(eStageKind As E_StageKind) As String
    
    Dim strPosName(0 To 1)  As String
    
    Select Case eStageKind
    Case E_StageKind.FrameLoader1
        strPosName(0) = "Frame Loader1"
        strPosName(1) = "ﾌﾚｰﾑﾛｰﾀﾞｰ1"
    
    Case E_StageKind.FrameUnloader1
        strPosName(0) = "Frame Unloader1"
        strPosName(1) = "ﾌﾚｰﾑｱﾝﾛｰﾀﾞｰ1"
    
    Case E_StageKind.FrameLoader2
        strPosName(0) = "Frame Loader2"
        strPosName(1) = "ﾌﾚｰﾑﾛｰﾀﾞｰ2"
    
    Case E_StageKind.FrameUnloader2
        strPosName(0) = "Frame Unloader2"
        strPosName(1) = "ﾌﾚｰﾑｱﾝﾛｰﾀﾞｰ2"
    
    Case E_StageKind.TransferRobot
        strPosName(0) = "Transfer Robot"
        strPosName(1) = "搬送ﾛﾎﾞｯﾄ""

    Case E_StageKind.Alignment
        strPosName(0) = "Alignment1 Stage" 'akliu20241030 change Alignment to Alignment1
        strPosName(1) = "ｱﾗｲﾒﾝﾄｽﾃｰｼﾞ""
    
    Case E_StageKind.Alignment2  ' alignment stage2    ' 20221216 allen add
        strPosName(0) = "Alignment2 Stage"
        strPosName(1) = "ｱﾗｲﾒﾝﾄｽﾃｰｼﾞ""""
        
    Case E_StageKind.TurnTableLaser
        strPosName(0) = "Turntable(Laser)"
        strPosName(1) = "ﾀｰﾝﾃｰﾌﾞﾙ(ﾚｰｻﾞ側)"
    
    Case E_StageKind.TurnTablePeel
        strPosName(0) = "Turntable(Peel)"
        strPosName(1) = "ﾀｰﾝﾃｰﾌﾞﾙ(ﾋﾟｰﾙ側)"
        
    Case E_StageKind.LaserHood
        strPosName(0) = "Laser Hood"
        strPosName(1) = "ﾚｰｻﾞｰﾌｰﾄﾞ""
    
    Case E_StageKind.TransferRobot
        strPosName(0) = "Transfer Robot"
        strPosName(1) = "搬送ﾛﾎﾞｯﾄ""
    
    Case E_StageKind.GlassDemountUnit
        strPosName(0) = "Glass Demount Stage"
        strPosName(1) = "ｶﾞﾗｽ剥離ｽﾃｰｼﾞ""
    
    Case E_StageKind.GlassAlignment
        strPosName(0) = "Glass Alignment Stage"
        strPosName(1) = "ｶﾞﾗｽｱﾗｲﾒﾝﾄｽﾃｰｼﾞ""
    
    Case E_StageKind.GlassStorageRobot
        strPosName(0) = "Glass Storage Robot"
        strPosName(1) = "ｶﾞﾗｽ搬送収納ﾛﾎﾞｯﾄ""
        
    Case E_StageKind.GlassTempStage
        strPosName(0) = "Glass Temptorary Stage"
        strPosName(1) = "ｶﾞﾗｽ仮置きｽﾃｰｼﾞ""
    
    Case E_StageKind.InspectionTray1_Upper
        strPosName(0) = "Inspection1 Upper"
        strPosName(1) = "検査ﾄﾚｲ1 上側"
    
    Case E_StageKind.InspectionTray1_Lower
        strPosName(0) = "Inspection1 Lower"
        strPosName(1) = "検査ﾄﾚｲ1 下側"
    
    Case E_StageKind.InspectionTray2_Upper
        strPosName(0) = "Inspection2 Upper"
        strPosName(1) = "検査ﾄﾚｲ2 上側"
    
    Case E_StageKind.InspectionTray2_Lower
        strPosName(0) = "Inspection2 Lower"
        strPosName(1) = "検査ﾄﾚｲ2 下側"
            
    End Select
    
    Get_StagePositionName = strPosName(m_intNameType%)
    
End Function

' ステージのステータス名称を取得する
Public Function Get_StageStatusName(ByVal eStageKind As E_StageKind, ByVal lngProcStatus As Long) As String

    Dim strStatusName(0 To 1)   As String

    Select Case eStageKind
    ' 中間ユニット LD1 or LD2
    Case E_StageKind.FrameLoader1, E_StageKind.FrameLoader2
        Select Case lngProcStatus&
        Case E_FrameLoaderStatus.NoWafer:           strStatusName(0) = "No wafer":                  strStatusName(1) = "ﾜｰｸ無""
        Case E_FrameLoaderStatus.WithWafer:         strStatusName(0) = "Loaded":                    strStatusName(1) = "ﾛｰﾄﾞﾜｰｸ有"
        End Select
        
    ' 中間ユニット ULD1 or ULD2
    Case E_StageKind.FrameUnloader1, E_StageKind.FrameUnloader2
        Select Case lngProcStatus&
        Case E_FrameUnloaderStatus.NoWafer:         strStatusName(0) = "No wafer":                  strStatusName(1) = "ﾜｰｸ無""
        Case E_FrameUnloaderStatus.OKWafer:         strStatusName(0) = "Unloaded":                  strStatusName(1) = "ｱﾝﾛｰﾄﾞﾜｰｸ有"
        Case E_FrameUnloaderStatus.NGWafer:         strStatusName(0) = "Unloaded (NG)":             strStatusName(1) = "ｱﾝﾛｰﾄﾞﾜｰｸ有(異常)"
        End Select
    
    ' 搬送供給ロボット
    Case E_StageKind.TransferRobot
        Select Case lngProcStatus&
        Case E_LoadRobotStatus.NoWafer:             strStatusName(0) = "No wafer":                                  strStatusName(1) = "ﾜｰｸ無""
        Case E_LoadRobotStatus.WithWafer:           strStatusName(0) = "Loaded wafer (to AL)":                      strStatusName(1) = "ﾛｰﾄﾞﾜｰｸ有"
        Case E_LoadRobotStatus.AlignmentOK:         strStatusName(0) = "Alignment completed":                       strStatusName(1) = "ｱﾗｲﾒﾝﾄ済"
        Case E_LoadRobotStatus.AlignmentNG:         strStatusName(0) = "Alignment failed":                          strStatusName(1) = "ｱﾗｲﾒﾝﾄ失敗"
        Case E_LoadRobotStatus.FrameIDReading:      strStatusName(0) = "FrameID Reading":                           strStatusName(1) = "ﾌﾚｰﾑID読取中"
        Case E_LoadRobotStatus.FrameIDOK:           strStatusName(0) = "With wafer (to QR read)":                   strStatusName(1) = "ﾌﾚｰﾑID読取済"
        Case E_LoadRobotStatus.FrameIDNG:           strStatusName(0) = "FrameID failed":                            strStatusName(1) = "ﾌﾚｰﾑID読取NG"
        Case E_LoadRobotStatus.FrameIDCancel:       strStatusName(0) = "Cancel (to AL)":                            strStatusName(1) = "ﾌﾚｰﾑID読取ｷｬﾝｾﾙ""
        Case E_LoadRobotStatus.QRReading:           strStatusName(0) = "QR code reading":                           strStatusName(1) = "QRｺｰﾄﾞ読取中"
        Case E_LoadRobotStatus.QRReadOK:            strStatusName(0) = "QR reading complete (to table)":            strStatusName(1) = "QRｺｰﾄﾞ読取済"
        Case E_LoadRobotStatus.QRReadNG:            strStatusName(0) = "QR code reading failed":                    strStatusName(1) = "QRｺｰﾄﾞ読取NG"
        Case E_LoadRobotStatus.QRForceOK:           strStatusName(0) = "QR force OK (to table)":                    strStatusName(1) = "QR強制続行"
        Case E_LoadRobotStatus.LaserNG:             strStatusName(0) = "Laser failed (to AL)":                      strStatusName(1) = "ﾚｰｻﾞｰ照射NG"
'        Case E_LoadRobotStatus.GlassDemountNG:      strStatusName(0) = "Glass demount failed (to AL)":              strStatusName(1) = "ｶﾞﾗｽ剥離NG"'billy 0815
        Case E_LoadRobotStatus.PeelOK:              strStatusName(0) = "Peeling completed (to AL)":                 strStatusName(1) = "ﾋﾟｰﾙ処理完了"
        Case E_LoadRobotStatus.PeelNG:              strStatusName(0) = "Peeling failed (to AL)":                    strStatusName(1) = "ﾋﾟｰﾙ処理失敗"
        Case E_LoadRobotStatus.WaferIDAlign:        strStatusName(0) = "Alignment before wafer ID read":            strStatusName(1) = "ｳｪﾊID読取前ｱﾗｲﾒﾝﾄ"
        Case E_LoadRobotStatus.WaferIDReading:      strStatusName(0) = "WaferID reading":                           strStatusName(1) = "ｳｪﾊID読取中"
        Case E_LoadRobotStatus.WaferIDOK:           strStatusName(0) = "WaferID read completed":                    strStatusName(1) = "ｳｪﾊID読取済"
        Case E_LoadRobotStatus.WaferIDNG:           strStatusName(0) = "WaferID read failed":                       strStatusName(1) = "ｳｪﾊID読取NG"
        Case E_LoadRobotStatus.WaferIDCancel:       strStatusName(0) = "Cancel (to AL)":                            strStatusName(1) = "ｳｪﾊID読取NG"
        Case E_LoadRobotStatus.ToInspection:        strStatusName(0) = "To inspection":                             strStatusName(1) = "検査行き"
        Case E_LoadRobotStatus.InspectAlignOK:      strStatusName(0) = "Alignment completed before inspection":     strStatusName(1) = "検査前ｱﾗｲﾒﾝﾄ済"
        Case E_LoadRobotStatus.InspectAlignNG:      strStatusName(0) = "Alignment failed before inspection":        strStatusName(1) = "検査前ｱﾗｲﾒﾝﾄ失敗"
        Case E_LoadRobotStatus.InspectionOK:        strStatusName(0) = "Inspection OK":                             strStatusName(1) = "検査OK"
        Case E_LoadRobotStatus.InspectionNG:        strStatusName(0) = "Inspection NG":                             strStatusName(1) = "検査NG"
        Case E_LoadRobotStatus.ToFrameUld:          strStatusName(0) = "To FLD":                                    strStatusName(1) = "中間ﾕﾆｯﾄ行き"
        Case E_LoadRobotStatus.NGWaferReturnAlign:  strStatusName(0) = "NG wafer (to Frame Unloader)":              strStatusName(1) = "異常ｳｪﾊ中間ﾕﾆｯﾄ行き"
        End Select
        
    ' アライメントステージ
    Case E_StageKind.Alignment
        Select Case lngProcStatus&
        Case E_ALStageStatus.NoWafer:               strStatusName(0) = "No wafer":                                  strStatusName(1) = "ﾜｰｸ無""
        Case E_ALStageStatus.WithWafer:             strStatusName(0) = "Waiting for alignment":                     strStatusName(1) = "ｱﾗｲﾒﾝﾄ待ち"
        Case E_ALStageStatus.Alignment:             strStatusName(0) = "Aligning":                                  strStatusName(1) = "ｱﾗｲﾒﾝﾄ中"
        Case E_ALStageStatus.AlignmentOK:           strStatusName(0) = "Alignment completed":                       strStatusName(1) = "ｱﾗｲﾒﾝﾄ済"
        Case E_ALStageStatus.AlignmentNG:           strStatusName(0) = "Alignment failed":                          strStatusName(1) = "ｱﾗｲﾒﾝﾄ失敗"
        Case E_ALStageStatus.FrameIDReading:        strStatusName(0) = "FrameID reading":                           strStatusName(1) = "ﾌﾚｰﾑID読取中"
        Case E_ALStageStatus.FrameIDOK:             strStatusName(0) = "FrameID read OK":                           strStatusName(1) = "ﾌﾚｰﾑID読取正常"
        Case E_ALStageStatus.FrameIDNG:             strStatusName(0) = "FrameID read NG":                           strStatusName(1) = "ﾌﾚｰﾑID読取異常"
        Case E_ALStageStatus.FrameIDCancel:         strStatusName(0) = "FrameID skipped (to AL)":                   strStatusName(1) = "ﾌﾚｰﾑID読取ｷｬﾝｾﾙ""
        Case E_ALStageStatus.QRReading:             strStatusName(0) = "QR code reading":                           strStatusName(1) = "QRｺｰﾄﾞ読取中"
        Case E_ALStageStatus.QRReadOK:              strStatusName(0) = "QR code reading OK":                        strStatusName(1) = "QRｺｰﾄﾞ読取正常"
        Case E_ALStageStatus.QRReadNG:              strStatusName(0) = "QR code reading NG":                        strStatusName(1) = "QRｺｰﾄﾞ読取異常"
        ' Ins. 2016/03/31 by Y.Tanabe ***>
        Case E_ALStageStatus.LaserNG:               strStatusName(0) = "Laser failed":                              strStatusName(1) = "ﾚｰｻﾞｰ照射NG"
        Case E_ALStageStatus.GlassDemountNG:        strStatusName(0) = "Glass demount failed":                      strStatusName(1) = "ｶﾞﾗｽ剥離NG"
        ' <***
        Case E_ALStageStatus.PeelOK:                strStatusName(0) = "Waiting for align after peel":              strStatusName(1) = "ﾋﾟｰﾙ処理完了"
        Case E_ALStageStatus.PeelNG:                strStatusName(0) = "Peel failed":                               strStatusName(1) = "ﾋﾟｰﾙ処理異常"
        Case E_ALStageStatus.WaferIDAlign:          strStatusName(0) = "AL before wafer ID read":                   strStatusName(1) = "ｳｪﾊID読取前ｱﾗｲﾒﾝﾄ"
        Case E_ALStageStatus.WaferIDAlignOK:        strStatusName(0) = "Aligned before wafer ID read":              strStatusName(1) = "ｳｪﾊID読取前ｱﾗｲﾒﾝﾄ済"
        Case E_ALStageStatus.WaferIDAlignNG:        strStatusName(0) = "AL fail before waferID read":               strStatusName(1) = "ｳｪﾊID読取前ｱﾗｲﾒﾝﾄ失敗"
        Case E_ALStageStatus.WaferIDReading:        strStatusName(0) = "WaferID reading":                           strStatusName(1) = "ｳｪﾊID読取中"
        Case E_ALStageStatus.WaferIDOK:             strStatusName(0) = "WaferID read completed":                    strStatusName(1) = "ｳｪﾊID読取完了"
        Case E_ALStageStatus.WaferIDNG:             strStatusName(0) = "WaferID read failed":                       strStatusName(1) = "ｳｪﾊID読取失敗"
        Case E_ALStageStatus.WaferIDCancel:         strStatusName(0) = "WaferID reject (to AL)":                    strStatusName(1) = "ｳｪﾊID読取NG"
        Case E_ALStageStatus.InspectAlign:          strStatusName(0) = "Alignment for inspection":                  strStatusName(1) = "検査前ｱﾗｲﾒﾝﾄ"
        Case E_ALStageStatus.InspectAlignOK:        strStatusName(0) = "Inspection AL completed":                   strStatusName(1) = "検査前ｱﾗｲﾒﾝﾄ済"
        Case E_ALStageStatus.InspectAlignNG:        strStatusName(0) = "Inspection AL failed":                      strStatusName(1) = "検査前ｱﾗｲﾒﾝﾄ失敗"
        Case E_ALStageStatus.InspectionOK:          strStatusName(0) = "Inspection OK":                             strStatusName(1) = "検査OK"
        Case E_ALStageStatus.InspectionNG:          strStatusName(0) = "Inspection NG":                             strStatusName(1) = "検査NG"
        Case E_ALStageStatus.ReturnAlign:           strStatusName(0) = "Back to original AL angle":                 strStatusName(1) = "ｱﾗｲﾒﾝﾄ戻し動作中"
        Case E_ALStageStatus.ReturnAlignOK:         strStatusName(0) = "To FLU":                                    strStatusName(1) = "中間ﾕﾆｯﾄ行き"
        Case E_ALStageStatus.ReturnAlignNG:         strStatusName(0) = "Original AL angle set fail":                strStatusName(1) = "ｱﾗｲﾒﾝﾄ戻し動作失敗"
        Case E_ALStageStatus.NGWaferReturnAlign:    strStatusName(0) = "NG Wafer (to TR)":                          strStatusName(1) = "NGｳｪﾊｱﾗｲﾒﾝﾄ戻し動作完了""
        End Select
    Case E_StageKind.Alignment2  ' alignment stage2    ' 20221216 allen add 'akliu20241023 merge 0251 and alignment 1 items
        Select Case lngProcStatus&
        Case E_ALStageStatus.NoWafer: strStatusName(0) = "No wafer":              strStatusName(1) = "ﾋﾟｰﾙ処理完了"
        Case E_ALStageStatus.WithWafer:             strStatusName(0) = "Waiting for alignment":                     strStatusName(1) = "ｱﾗｲﾒﾝﾄ待ち"
        Case E_ALStageStatus.AlignmentOK:           strStatusName(0) = "Alignment completed":                       strStatusName(1) = "ｱﾗｲﾒﾝﾄ済"
        Case E_ALStageStatus.PeelOK:         strStatusName(0) = "Waiting for align after peel":                                    strStatusName(1) = "中間ﾕﾆｯﾄ行き"
        ' 20230310 allen add 191
        Case E_ALStageStatus.ReturnAlign:         strStatusName(0) = "Back to original AL angle":                    strStatusName(1) = "Back to original AL angle"
        Case E_ALStageStatus.ReturnAlignOK:         strStatusName(0) = "To FLU":                    strStatusName(1) = "ｳｪﾊID読取NG"
        Case E_ALStageStatus.WaferIDReading:        strStatusName(0) = "WaferID reading":                           strStatusName(1) = "ｳｪﾊID読取中"
        Case E_ALStageStatus.WaferIDAlignOK:             strStatusName(0) = "Aligned before wafer ID read":                       strStatusName(1) = "ｳｪﾊID読取失敗"
        Case E_ALStageStatus.WaferIDOK:         strStatusName(0) = "WaferID read completed":                    strStatusName(1) = "ｳｪﾊID読取NG"
        Case E_ALStageStatus.WaferIDNG:             strStatusName(0) = "WaferID read failed":                       strStatusName(1) = "ｳｪﾊID読取失敗"
        Case E_ALStageStatus.WaferIDCancel:         strStatusName(0) = "WaferID reject (to AL)":                    strStatusName(1) = "ｳｪﾊID読取NG"
        
        Case E_ALStageStatus.FrameIDOK:                strStatusName(0) = "FrameID read OK":              strStatusName(1) = "ﾋﾟｰﾙ処理完了"
        Case E_ALStageStatus.FrameIDCancel:           strStatusName(0) = "FrameID skipped (to AL)":                 strStatusName(1) = "ｱﾗｲﾒﾝﾄ戻し動作中"
        Case E_ALStageStatus.LaserNG:         strStatusName(0) = "Laser failed":                                    strStatusName(1) = "中間ﾕﾆｯﾄ行き"
         Case E_ALStageStatus.GlassDemountNG:        strStatusName(0) = "Glass demount failed":                           strStatusName(1) = "ｳｪﾊID読取中"
        Case E_ALStageStatus.PeelNG:             strStatusName(0) = "Peel failed":                    strStatusName(1) = "ｳｪﾊID読取完了"
        Case E_ALStageStatus.NGWaferReturnAlign:         strStatusName(0) = "NG Wafer (to TR)":                    strStatusName(1) = "ｳｪﾊID読取NG"
        End Select
    ' レーザー照射ステージ
    Case E_StageKind.TurnTableLaser
        Select Case lngProcStatus&
        Case E_LaserStageStatus.NoWafer:            strStatusName(0) = "No wafer":                          strStatusName(1) = "ﾜｰｸ無""
        ' Ins. 2016/03/31 by Y.Tanabe ***>
        Case E_LaserStageStatus.AlignmentOK:        strStatusName(0) = "Alignment completed":               strStatusName(1) = "ｱﾗｲﾒﾝﾄ済"
        ' <***
        Case E_LaserStageStatus.WithWafer:          strStatusName(0) = "Waiting for laser irradiation":     strStatusName(1) = "ﾚｰｻﾞ照射待ち"
        Case E_LaserStageStatus.QRForceOK:          strStatusName(0) = "Waiting for laser irradiation":     strStatusName(1) = "ﾚｰｻﾞ照射待ち"
        Case E_LaserStageStatus.LaserProcessing:    strStatusName(0) = "Laser irradiating":                 strStatusName(1) = "ﾚｰｻﾞ照射中"
        Case E_LaserStageStatus.LaserOK:            strStatusName(0) = "Laser completed":                   strStatusName(1) = "ﾚｰｻﾞ照射完了"
        Case E_LaserStageStatus.LaserNG:            strStatusName(0) = "Laser failed":                      strStatusName(1) = "ﾚｰｻﾞ照射失敗"
        Case E_LaserStageStatus.GlassDemonteing:    strStatusName(0) = "Glass demounting":                  strStatusName(1) = "ｶﾞﾗｽ剥離中"
        Case E_LaserStageStatus.GlassDemounted:     strStatusName(0) = "Glass demounted":                   strStatusName(1) = "ｶﾞﾗｽ剥離完了"
'        Case E_LaserStageStatus.GlassDemountNG:     strStatusName(0) = "Glass demount failed":              strStatusName(1) = "ｶﾞﾗｽ剥離失敗"
        Case E_PeelStageStatus.PeelOK:              strStatusName(0) = "Peeling completed (to LH)":         strStatusName(1) = "ﾋﾟｰﾙ処理完了(ﾚｰｻﾞﾌｰﾄﾞ行き)"
        Case E_PeelStageStatus.PeelNG:              strStatusName(0) = "Peeling failed":                    strStatusName(1) = "ﾋﾟｰﾙ処理失敗"
        End Select
        
    ' ピール処理ステージ
    Case E_StageKind.TurnTablePeel
        Select Case lngProcStatus&
        Case E_PeelStageStatus.NoWafer:             strStatusName(0) = "No wafer":                  strStatusName(1) = "ﾜｰｸ無""
        Case E_PeelStageStatus.GlassDemounted:      strStatusName(0) = "With wafer":                strStatusName(1) = "ﾜｰｸ有"
        Case E_PeelStageStatus.Peeling:             strStatusName(0) = "Peeling Processing":        strStatusName(1) = "ﾋﾟｰﾙ処理中"
        Case E_PeelStageStatus.PeelOK:              strStatusName(0) = "Peeling completed":         strStatusName(1) = "ﾋﾟｰﾙ処理完了"
        Case E_PeelStageStatus.PeelNG:              strStatusName(0) = "Peeling failed":            strStatusName(1) = "ﾋﾟｰﾙ処理失敗"
        End Select
        
    ' レーザーフード
    Case E_StageKind.LaserHood
        Select Case lngProcStatus&
        Case E_LaserHood.NoWafer:                   strStatusName(0) = "No wafer":                  strStatusName(1) = "ﾜｰｸ無""
        Case E_LaserHood.LaserNG:                   strStatusName(0) = "Laser failed":              strStatusName(1) = "搬送ﾛﾎﾞｯﾄ行き"
'        Case E_LaserHood.GlassDemountNG:            strStatusName(0) = "Demount failed":            strStatusName(1) = "搬送ﾛﾎﾞｯﾄ行き"'billy 0815
        Case E_LaserHood.WithWafer:                 strStatusName(0) = "To Transfer Robot":         strStatusName(1) = "搬送ﾛﾎﾞｯﾄ行き"
        Case E_LaserHood.PeelNG:                    strStatusName(0) = "Peeling failed":            strStatusName(1) = "搬送ﾛﾎﾞｯﾄ行き"
        End Select
                
    ' ガラス剥離ユニット
    Case E_StageKind.GlassDemountUnit
        Select Case lngProcStatus&
        Case E_GlassDemountUnitStatus.NoGlass:      strStatusName(0) = "No glass":                  strStatusName(1) = "ｶﾞﾗｽ無"
        Case E_GlassDemountUnitStatus.GlassDemounted: strStatusName(0) = "Glass demounted":         strStatusName(1) = "ｶﾞﾗｽ剥離完了"
        End Select
        
    ' ガラスアライメントステージ
    Case E_StageKind.GlassAlignment
        Select Case lngProcStatus&
        Case E_GlassALStageStatus.NoGlass:          strStatusName(0) = "No glass":                  strStatusName(1) = "ｶﾞﾗｽ無"
        Case E_GlassALStageStatus.WithGlass:        strStatusName(0) = "Waiting for alignment":     strStatusName(1) = "ｱﾗｲﾒﾝﾄ待ち"
        Case E_GlassALStageStatus.Alignment:        strStatusName(0) = "Aligning":                  strStatusName(1) = "ｱﾗｲﾒﾝﾄ中"
        Case E_GlassALStageStatus.AlignmentOK:      strStatusName(0) = "Alignment completed":       strStatusName(1) = "ｱﾗｲﾒﾝﾄ済"
        Case E_GlassALStageStatus.AlignmentNG:      strStatusName(0) = "Alignment failed":          strStatusName(1) = "ｱﾗｲﾒﾝﾄ失敗"
        End Select
        
    ' ガラス収納ロボット
    Case E_StageKind.GlassStorageRobot
        Select Case lngProcStatus&
        Case E_GlassULRobotStatus.NoGlass:          strStatusName(0) = "No glass":                  strStatusName(1) = "ｶﾞﾗｽ無"
        Case E_GlassULRobotStatus.GlassDemounted:   strStatusName(0) = "Glass demounted":           strStatusName(1) = "ｶﾞﾗｽ剥離完了"
        Case E_GlassULRobotStatus.WithGlass:        strStatusName(0) = "Completed (to Carrier)":    strStatusName(1) = "ｶﾞﾗｽｷｬﾘｱ行き"
        End Select
        
    ' ガラス仮置きステージ
    Case E_StageKind.GlassTempStage
        Select Case lngProcStatus&
        Case E_GlassTempStageStatus.NoGlass:        strStatusName(0) = "No glass":                  strStatusName(1) = "ｶﾞﾗｽ無"
        Case E_GlassTempStageStatus.WithGlass:      strStatusName(0) = "With glass":                strStatusName(1) = "ｶﾞﾗｽ有"
        End Select
        
    ' 検査ｶｾｯﾄ
    Case E_StageKind.InspectionTray1_Upper To E_StageKind.InspectionTray2_Lower
        Select Case lngProcStatus&
        Case E_InsCarrier.NoWafer:                  strStatusName(0) = "No wafer":                      strStatusName(1) = "ﾜｰｸ無""
        Case E_InsCarrier.WithWafer:                strStatusName(0) = "Wafer waiting for inspection":  strStatusName(1) = "検査待ちﾜｰｸ有"
        Case E_InsCarrier.Inspecting:               strStatusName(0) = "Inspecting":                    strStatusName(1) = "検査中"
        Case E_InsCarrier.InspectOK:                strStatusName(0) = "Inspection OK":                 strStatusName(1) = "検査正常"
        Case E_InsCarrier.InspectNG:                strStatusName(0) = "Inspection NG":                 strStatusName(1) = "検査異常"
        End Select
        
    End Select
    
    Get_StageStatusName = strStatusName(m_intNameType%)

End Function

' ステージのステータスバックカラーを取得する
Public Function Get_StageStatusBackColor(ByVal eStageKind As E_StageKind, _
                                         ByVal lngProcStatus As Long) As Long

    Dim lngBackColor    As Long
    
    lngBackColor& = vbWhite
    
    Select Case eStageKind
    
            ' ?間?ニット LD1 or LD2
        Case E_StageKind.FrameLoader1, E_StageKind.FrameLoader2

            Select Case lngProcStatus&

                Case E_FrameLoaderStatus.NoWafer:               lngBackColor& = vbWhite

                Case E_FrameLoaderStatus.WithWafer:             lngBackColor& = vbGreen
            End Select
        
            ' ?間?ニット ULD1 or ULD2
        Case E_StageKind.FrameUnloader1, E_StageKind.FrameUnloader2

            Select Case lngProcStatus&

                Case E_FrameUnloaderStatus.NoWafer:             lngBackColor& = vbWhite

                Case E_FrameUnloaderStatus.OKWafer:             lngBackColor& = vbCyan

                Case E_FrameUnloaderStatus.NGWafer:             lngBackColor& = vbRed
            End Select
        
            ' 搬??ボット
        Case E_StageKind.TransferRobot

            Select Case lngProcStatus&

                Case E_LoadRobotStatus.NoWafer:                 lngBackColor& = vbWhite

                Case E_LoadRobotStatus.WithWafer:               lngBackColor& = vbGreen

                Case E_LoadRobotStatus.AlignmentOK:             lngBackColor& = vbCyan

                Case E_LoadRobotStatus.AlignmentNG:             lngBackColor& = vbRed

                Case E_LoadRobotStatus.FrameIDReading:          lngBackColor& = vbGreen

                Case E_LoadRobotStatus.FrameIDOK:               lngBackColor& = vbGreen

                Case E_LoadRobotStatus.FrameIDNG:               lngBackColor& = vbRed

                Case E_LoadRobotStatus.FrameIDCancel:           lngBackColor& = vbRed

                Case E_LoadRobotStatus.QRReading:               lngBackColor& = vbMagenta

                Case E_LoadRobotStatus.QRReadOK:                lngBackColor& = vbCyan

                Case E_LoadRobotStatus.QRReadNG:                lngBackColor& = vbRed

                Case E_LoadRobotStatus.QRForceOK:               lngBackColor& = vbCyan

                Case E_LoadRobotStatus.LaserNG:                 lngBackColor& = vbRed

                    '        Case E_LoadRobotStatus.GlassDemountNG:          lngBackColor& = vbRed'billy 0815
                Case E_LoadRobotStatus.PeelOK:                  lngBackColor& = vbGreen

                Case E_LoadRobotStatus.PeelNG:                  lngBackColor& = vbRed

                Case E_LoadRobotStatus.WaferIDAlign:            lngBackColor& = vbGreen

                Case E_LoadRobotStatus.WaferIDAlignOK:          lngBackColor& = vbCyan

                Case E_LoadRobotStatus.WaferIDAlignNG:          lngBackColor& = vbRed

                Case E_LoadRobotStatus.WaferIDReading:          lngBackColor& = vbGreen

                Case E_LoadRobotStatus.WaferIDOK:               lngBackColor& = vbCyan

                Case E_LoadRobotStatus.WaferIDNG:               lngBackColor& = vbRed

                Case E_LoadRobotStatus.WaferIDCancel:           lngBackColor& = vbRed

                Case E_LoadRobotStatus.InspectAlignOK:          lngBackColor& = vbCyan

                Case E_LoadRobotStatus.InspectAlignNG:          lngBackColor& = vbRed

                Case E_LoadRobotStatus.ToInspection:            lngBackColor& = vbGreen

                Case E_LoadRobotStatus.InspectionOK:            lngBackColor& = vbCyan

                Case E_LoadRobotStatus.InspectionNG:            lngBackColor& = vbRed

                Case E_LoadRobotStatus.ToFrameUld:              lngBackColor& = vbCyan

                Case E_LoadRobotStatus.NGWaferReturnAlign:      lngBackColor& = vbRed
            End Select
        
            ' ア?イ??トステージ
        Case E_StageKind.Alignment

            Select Case lngProcStatus&

                Case E_ALStageStatus.NoWafer:                   lngBackColor& = vbWhite

                Case E_ALStageStatus.WithWafer:                 lngBackColor& = vbGreen

                Case E_ALStageStatus.Alignment:                 lngBackColor& = vbMagenta

                Case E_ALStageStatus.AlignmentOK:               lngBackColor& = vbCyan

                Case E_ALStageStatus.AlignmentNG:               lngBackColor& = vbRed

                Case E_ALStageStatus.FrameIDReading:            lngBackColor& = vbMagenta

                Case E_ALStageStatus.FrameIDOK:                 lngBackColor& = vbCyan

                Case E_ALStageStatus.FrameIDNG:                 lngBackColor& = vbRed

                Case E_ALStageStatus.FrameIDCancel:             lngBackColor& = vbRed

                Case E_ALStageStatus.QRReading:                 lngBackColor& = vbMagenta

                Case E_ALStageStatus.QRReadOK:                  lngBackColor& = vbGreen

                Case E_ALStageStatus.QRReadNG:                  lngBackColor& = vbRed

                Case E_ALStageStatus.PeelOK:                    lngBackColor& = vbGreen

                Case E_ALStageStatus.PeelNG:                    lngBackColor& = vbRed

                Case E_ALStageStatus.WaferIDAlign:              lngBackColor& = vbMagenta

                Case E_ALStageStatus.WaferIDAlignOK:            lngBackColor& = vbCyan

                Case E_ALStageStatus.WaferIDAlignNG:            lngBackColor& = vbRed

                Case E_ALStageStatus.WaferIDReading:            lngBackColor& = vbMagenta

                Case E_ALStageStatus.WaferIDOK:                 lngBackColor& = vbCyan

                Case E_ALStageStatus.WaferIDNG:                 lngBackColor& = vbRed

                Case E_ALStageStatus.WaferIDCancel:             lngBackColor& = vbRed

                Case E_ALStageStatus.InspectAlign:              lngBackColor& = vbMagenta

                Case E_ALStageStatus.InspectAlignOK:            lngBackColor& = vbCyan

                Case E_ALStageStatus.InspectAlignNG:            lngBackColor& = vbRed

                Case E_ALStageStatus.InspectionOK:              lngBackColor& = vbGreen

                Case E_ALStageStatus.InspectionNG:              lngBackColor& = vbRed

                Case E_ALStageStatus.ReturnAlign:               lngBackColor& = vbMagenta

                Case E_ALStageStatus.ReturnAlignOK:             lngBackColor& = vbCyan

                Case E_ALStageStatus.ReturnAlignNG:             lngBackColor& = vbRed

                Case E_ALStageStatus.NGWaferReturnAlign:        lngBackColor& = vbRed

                    ' 20200213 allen add
                Case E_ALStageStatus.GlassDemountNG:        lngBackColor& = vbRed

                Case E_ALStageStatus.LaserNG:        lngBackColor& = vbRed
                    ' 20200213 allen add
            End Select

        Case E_StageKind.Alignment2  ' alignment stage2    '20221216 allen add 'akliu20241023 merge with 0251 tool

            Select Case lngProcStatus&

                Case E_ALStageStatus.NoWafer:                   lngBackColor& = vbWhite
                Case E_ALStageStatus.WithWafer:                 lngBackColor& = vbGreen
                Case E_ALStageStatus.PeelOK:                    lngBackColor& = vbCyan
                Case E_ALStageStatus.WaferIDAlignOK:            lngBackColor& = vbCyan
                Case E_ALStageStatus.WaferIDOK:                 lngBackColor& = vbCyan
                Case E_ALStageStatus.ReturnAlign:               lngBackColor& = vbMagenta
                Case E_ALStageStatus.ReturnAlignOK:             lngBackColor& = vbCyan
                Case E_ALStageStatus.WaferIDReading:            lngBackColor& = vbMagenta
                Case E_ALStageStatus.WaferIDNG:                 lngBackColor& = vbRed
                Case E_ALStageStatus.WaferIDCancel:             lngBackColor& = vbRed
                
                Case E_ALStageStatus.AlignmentOK:            lngBackColor& = vbCyan
                Case E_ALStageStatus.FrameIDOK:            lngBackColor& = vbCyan
                Case E_ALStageStatus.FrameIDCancel:               lngBackColor& = vbRed
                Case E_ALStageStatus.LaserNG:             lngBackColor& = vbRed
                Case E_ALStageStatus.GlassDemountNG:            lngBackColor& = vbRed
                Case E_ALStageStatus.PeelNG:             lngBackColor& = vbRed
                
                Case E_ALStageStatus.NGWaferReturnAlign:             lngBackColor& = vbRed
                '20230310 allen add 191

                
                
            End Select

            ' ?ーザー照射ステージ
        Case E_StageKind.TurnTableLaser

            Select Case lngProcStatus&

                Case E_LaserStageStatus.NoWafer:                lngBackColor& = vbWhite

                Case E_LaserStageStatus.WithWafer:              lngBackColor& = vbGreen

                    ' Ins. 2015/11/27 by Y.Tanabe ***>
                Case E_LaserStageStatus.QRForceOK:              lngBackColor& = vbGreen

                    ' <***
                Case E_LaserStageStatus.LaserProcessing:        lngBackColor& = vbMagenta

                Case E_LaserStageStatus.LaserOK:                lngBackColor& = vbCyan

                Case E_LaserStageStatus.LaserNG:                lngBackColor& = vbRed

                Case E_LaserStageStatus.GlassDemonteing:        lngBackColor& = vbMagenta

                Case E_LaserStageStatus.GlassDemounted:         lngBackColor& = vbCyan

                    '        Case E_LaserStageStatus.GlassDemountNG:         lngBackColor& = vbRed
                Case E_LaserStageStatus.PeelOK:                 lngBackColor& = vbGreen

                Case E_LaserStageStatus.PeelNG:                 lngBackColor& = vbRed

                    ' 20200213 allen add
                Case E_LaserStageStatus.AlignmentOK:         lngBackColor& = vbCyan
            End Select
        
            ' ピー???ステージ
        Case E_StageKind.TurnTablePeel

            Select Case lngProcStatus&

                Case E_PeelStageStatus.NoWafer:                 lngBackColor& = vbWhite

                Case E_PeelStageStatus.GlassDemounted:          lngBackColor& = vbGreen

                Case E_PeelStageStatus.Peeling:                 lngBackColor& = vbMagenta

                Case E_PeelStageStatus.PeelOK:                  lngBackColor& = vbCyan

                Case E_PeelStageStatus.PeelNG:                  lngBackColor& = vbRed
            End Select
        
            ' ?ーザーフード
        Case E_StageKind.LaserHood

            Select Case lngProcStatus&

                Case E_LaserHood.NoWafer:                       lngBackColor& = vbWhite

                Case E_LaserHood.LaserNG:                       lngBackColor& = vbRed

                    '        Case E_LaserHood.GlassDemountNG:                lngBackColor& = vbRed'billy 0815
                Case E_LaserHood.WithWafer:                     lngBackColor& = vbGreen

                Case E_LaserHood.PeelNG:                        lngBackColor& = vbRed
            End Select
                
            ' ガ?ス?離?ニット
        Case E_StageKind.GlassDemountUnit

            Select Case lngProcStatus&

                Case E_GlassDemountUnitStatus.NoGlass:          lngBackColor& = vbWhite

                Case E_GlassDemountUnitStatus.GlassDemounted:   lngBackColor& = vbCyan
            End Select
        
            ' ガ?スア?イ??トステージ
        Case E_StageKind.GlassAlignment

            Select Case lngProcStatus&

                Case E_GlassALStageStatus.NoGlass:              lngBackColor& = vbWhite

                Case E_GlassALStageStatus.WithGlass:            lngBackColor& = vbGreen

                Case E_GlassALStageStatus.Alignment:            lngBackColor& = vbMagenta

                Case E_GlassALStageStatus.AlignmentOK:          lngBackColor& = vbCyan

                Case E_GlassALStageStatus.AlignmentNG:          lngBackColor& = vbRed
            End Select
        
            ' ガ?ス収納?ボット
        Case E_StageKind.GlassStorageRobot

            Select Case lngProcStatus&

                Case E_GlassULRobotStatus.NoGlass:              lngBackColor& = vbWhite

                Case E_GlassULRobotStatus.GlassDemounted:       lngBackColor& = vbGreen

                Case E_GlassULRobotStatus.WithGlass:            lngBackColor& = vbCyan
            End Select
        
            ' ガ?ス仮置きステージ
        Case E_StageKind.GlassTempStage

            Select Case lngProcStatus&

                Case E_GlassTempStageStatus.NoGlass:            lngBackColor& = vbWhite

                Case E_GlassTempStageStatus.WithGlass:          lngBackColor& = vbGreen
            End Select
        
            ' ?査ｶｾｯﾄ
        Case E_StageKind.InspectionTray1_Upper To E_StageKind.InspectionTray2_Lower

            Select Case lngProcStatus&

                Case E_InsCarrier.NoWafer:                      lngBackColor& = vbWhite

                Case E_InsCarrier.WithWafer:                    lngBackColor& = vbGreen

                Case E_InsCarrier.Inspecting:                   lngBackColor& = vbMagenta

                Case E_InsCarrier.InspectOK:                    lngBackColor& = vbCyan

                Case E_InsCarrier.InspectNG:                    lngBackColor& = vbRed
            End Select
        
    End Select

    Get_StageStatusBackColor = lngBackColor&

End Function

' コンボボックスに指定したステージの全てのステータス名称をセットする
Public Sub subSetControlStageStatusName(ByVal ePosKind As E_StageKind, _
                                        ByRef cmbItem As ComboBox)
    
    Dim Lp1                     As Long
    Dim lngMax                  As Long
    Dim strStatusName           As String
    
    Call cmbItem.Clear
        
    Select Case ePosKind

        Case E_StageKind.FrameLoader1, E_StageKind.FrameLoader2
            strStatusName$ = Get_StageStatusName(ePosKind, E_FrameLoaderStatus.NoWafer)
            cmbItem.AddItem CStr(E_FrameLoaderStatus.NoWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_FrameLoaderStatus.WithWafer)
            cmbItem.AddItem CStr(E_FrameLoaderStatus.WithWafer) & ":" & strStatusName$
    
        Case E_StageKind.TransferRobot
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.NoWafer)
            cmbItem.AddItem CStr(E_LoadRobotStatus.NoWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.WithWafer)
            cmbItem.AddItem CStr(E_LoadRobotStatus.WithWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.AlignmentOK)
            cmbItem.AddItem CStr(E_LoadRobotStatus.AlignmentOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.FrameIDOK)
            cmbItem.AddItem CStr(E_LoadRobotStatus.FrameIDOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.QRReadOK)
            cmbItem.AddItem CStr(E_LoadRobotStatus.QRReadOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.LaserNG)
            cmbItem.AddItem CStr(E_LoadRobotStatus.LaserNG) & ":" & strStatusName$
            '        strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.GlassDemountNG)'billy 0815
            '        cmbItem.AddItem CStr(E_LoadRobotStatus.GlassDemountNG) & ":" & strStatusName$'billy 0815
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.PeelOK)
            cmbItem.AddItem CStr(E_LoadRobotStatus.PeelOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.PeelNG)
            cmbItem.AddItem CStr(E_LoadRobotStatus.PeelNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.WaferIDOK)
            cmbItem.AddItem CStr(E_LoadRobotStatus.WaferIDOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.InspectionOK)
            cmbItem.AddItem CStr(E_LoadRobotStatus.InspectionOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.InspectionNG)
            cmbItem.AddItem CStr(E_LoadRobotStatus.InspectionNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.ToFrameUld)
            cmbItem.AddItem CStr(E_LoadRobotStatus.ToFrameUld) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LoadRobotStatus.NGWaferReturnAlign)
            cmbItem.AddItem CStr(E_LoadRobotStatus.NGWaferReturnAlign) & ":" & strStatusName$
    
        Case E_StageKind.Alignment
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.NoWafer)
            cmbItem.AddItem CStr(E_ALStageStatus.NoWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WithWafer)
            cmbItem.AddItem CStr(E_ALStageStatus.WithWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.AlignmentOK)
            cmbItem.AddItem CStr(E_ALStageStatus.AlignmentOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.FrameIDOK)
            cmbItem.AddItem CStr(E_ALStageStatus.FrameIDOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.FrameIDCancel)
            cmbItem.AddItem CStr(E_ALStageStatus.FrameIDCancel) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.LaserNG)
            cmbItem.AddItem CStr(E_ALStageStatus.LaserNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.GlassDemountNG)
            cmbItem.AddItem CStr(E_ALStageStatus.GlassDemountNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.PeelOK)
            cmbItem.AddItem CStr(E_ALStageStatus.PeelOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.PeelNG)
            cmbItem.AddItem CStr(E_ALStageStatus.PeelNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WaferIDAlignOK)
            cmbItem.AddItem CStr(E_ALStageStatus.WaferIDAlignOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WaferIDOK)
            cmbItem.AddItem CStr(E_ALStageStatus.WaferIDOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.InspectAlignOK)
            cmbItem.AddItem CStr(E_ALStageStatus.InspectAlignOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.InspectionOK)
            cmbItem.AddItem CStr(E_ALStageStatus.InspectionOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.InspectionNG)
            cmbItem.AddItem CStr(E_ALStageStatus.InspectionNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.ReturnAlignOK)
            cmbItem.AddItem CStr(E_ALStageStatus.ReturnAlignOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.NGWaferReturnAlign)
            cmbItem.AddItem CStr(E_ALStageStatus.NGWaferReturnAlign) & ":" & strStatusName$
            

        Case E_StageKind.Alignment2 ' alignment stage2    ' 20221216 allen add 'akliu20241023 merge with 251 items, mark same of items
        
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.NoWafer)         '0
            cmbItem.AddItem CStr(E_ALStageStatus.NoWafer) & ":" & strStatusName$
            
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.AlignmentOK)     '22 akliu20241119 22 mapping table ･ｼｨﾏ･ﾎ
            cmbItem.AddItem CStr(E_ALStageStatus.AlignmentOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.PeelOK)          '162
            cmbItem.AddItem CStr(E_ALStageStatus.PeelOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.ReturnAlign)     '191
            cmbItem.AddItem CStr(E_ALStageStatus.ReturnAlign) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.ReturnAlignOK)   '192
            cmbItem.AddItem CStr(E_ALStageStatus.ReturnAlignOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WaferIDAlignOK)  '172
            cmbItem.AddItem CStr(E_ALStageStatus.WaferIDAlignOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WaferIDOK)       '176
            cmbItem.AddItem CStr(E_ALStageStatus.WaferIDOK) & ":" & strStatusName$
            
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WaferIDNG)       '177
            cmbItem.AddItem CStr(E_ALStageStatus.WaferIDNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WaferIDCancel)   '178
            cmbItem.AddItem CStr(E_ALStageStatus.WaferIDCancel) & ":" & strStatusName$
            
            'akliu20241119 merge mapping table insert
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WaferIDAlignNG)   '173
            cmbItem.AddItem CStr(E_ALStageStatus.WaferIDAlignNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_ALStageStatus.WaferIDReading)   '175
            cmbItem.AddItem CStr(E_ALStageStatus.WaferIDReading) & ":" & strStatusName$

        
        Case E_StageKind.TurnTableLaser
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserStageStatus.NoWafer)
            cmbItem.AddItem CStr(E_LaserStageStatus.NoWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserStageStatus.AlignmentOK)
            cmbItem.AddItem CStr(E_LaserStageStatus.AlignmentOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserStageStatus.WithWafer)
            cmbItem.AddItem CStr(E_LaserStageStatus.WithWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserStageStatus.LaserOK)
            cmbItem.AddItem CStr(E_LaserStageStatus.LaserOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserStageStatus.GlassDemounted)
            cmbItem.AddItem CStr(E_LaserStageStatus.GlassDemounted) & ":" & strStatusName$
            '        strStatusName$ = Get_StageStatusName(ePosKind, E_LaserStageStatus.GlassDemountNG)
            '        cmbItem.AddItem CStr(E_LaserStageStatus.GlassDemountNG) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserStageStatus.PeelOK)
            cmbItem.AddItem CStr(E_LaserStageStatus.PeelOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserStageStatus.PeelNG)
            cmbItem.AddItem CStr(E_LaserStageStatus.PeelNG) & ":" & strStatusName$
    
        Case E_StageKind.TurnTablePeel
            strStatusName$ = Get_StageStatusName(ePosKind, E_PeelStageStatus.NoWafer)
            cmbItem.AddItem CStr(E_PeelStageStatus.NoWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_PeelStageStatus.GlassDemounted)
            cmbItem.AddItem CStr(E_PeelStageStatus.GlassDemounted) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_PeelStageStatus.PeelOK)
            cmbItem.AddItem CStr(E_PeelStageStatus.PeelOK) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_PeelStageStatus.PeelNG)
            cmbItem.AddItem CStr(E_PeelStageStatus.PeelNG) & ":" & strStatusName$
    
        Case E_StageKind.LaserHood
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserHood.NoWafer)
            cmbItem.AddItem CStr(E_LaserHood.NoWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserHood.LaserNG)
            cmbItem.AddItem CStr(E_LaserHood.LaserNG) & ":" & strStatusName$
            '        strStatusName$ = Get_StageStatusName(ePosKind, E_LaserHood.GlassDemountNG)'billy 0815
            '        cmbItem.AddItem CStr(E_LaserHood.GlassDemountNG) & ":" & strStatusName$'billy 0815
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserHood.WithWafer)
            cmbItem.AddItem CStr(E_LaserHood.WithWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_LaserHood.PeelNG)
            cmbItem.AddItem CStr(E_LaserHood.PeelNG) & ":" & strStatusName$
    
        Case E_StageKind.GlassDemountUnit
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassDemountUnitStatus.NoGlass)
            cmbItem.AddItem CStr(E_GlassDemountUnitStatus.NoGlass) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassDemountUnitStatus.GlassDemounted)
            cmbItem.AddItem CStr(E_GlassDemountUnitStatus.GlassDemounted) & ":" & strStatusName$
    
        Case E_StageKind.GlassAlignment
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassALStageStatus.NoGlass)
            cmbItem.AddItem CStr(E_GlassALStageStatus.NoGlass) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassALStageStatus.WithGlass)
            cmbItem.AddItem CStr(E_GlassALStageStatus.WithGlass) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassALStageStatus.AlignmentOK)
            cmbItem.AddItem CStr(E_GlassALStageStatus.AlignmentOK) & ":" & strStatusName$
    
        Case E_StageKind.GlassStorageRobot
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassULRobotStatus.NoGlass)
            cmbItem.AddItem CStr(E_GlassULRobotStatus.NoGlass) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassULRobotStatus.WithGlass)
            cmbItem.AddItem CStr(E_GlassULRobotStatus.WithGlass) & ":" & strStatusName$
    
        Case E_StageKind.GlassTempStage
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassTempStageStatus.NoGlass)
            cmbItem.AddItem CStr(E_GlassTempStageStatus.NoGlass) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_GlassTempStageStatus.WithGlass)
            cmbItem.AddItem CStr(E_GlassTempStageStatus.WithGlass) & ":" & strStatusName$
    
        Case E_StageKind.FrameUnloader1, E_StageKind.FrameUnloader2
            strStatusName$ = Get_StageStatusName(ePosKind, E_FrameUnloaderStatus.NoWafer)
            cmbItem.AddItem CStr(E_FrameUnloaderStatus.NoWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_FrameUnloaderStatus.OKWafer)
            cmbItem.AddItem CStr(E_FrameUnloaderStatus.OKWafer) & ":" & strStatusName$
            strStatusName$ = Get_StageStatusName(ePosKind, E_FrameUnloaderStatus.NGWafer)
            cmbItem.AddItem CStr(E_FrameUnloaderStatus.NGWafer) & ":" & strStatusName$
    
    End Select

End Sub

' 指定したステータスのインデックス番号を取得する
Public Function GetStageStatusIndex(ByVal ePosKind As E_StageKind, _
                                    ByVal lngStatus As Long) As Integer
    Dim intIndex            As Integer
    Dim Lp1                 As Long

    intIndex% = -1
    
    Select Case ePosKind

            ' ?間?ニット LD
        Case E_StageKind.FrameLoader1, E_StageKind.FrameLoader2

            Select Case lngStatus&

                Case E_FrameLoaderStatus.NoWafer:               intIndex% = 0

                Case E_FrameLoaderStatus.WithWafer:             intIndex% = 1
            End Select
        
            ' 搬????ボット
        Case E_StageKind.TransferRobot

            Select Case lngStatus&

                Case E_LoadRobotStatus.NoWafer:                 intIndex% = 0

                Case E_LoadRobotStatus.WithWafer:               intIndex% = 1

                Case E_LoadRobotStatus.AlignmentOK:             intIndex% = 2

                Case E_LoadRobotStatus.FrameIDOK:               intIndex% = 3

                Case E_LoadRobotStatus.QRReadOK:                intIndex% = 4

                Case E_LoadRobotStatus.LaserNG:                 intIndex% = 5

                    '        Case E_LoadRobotStatus.GlassDemountNG:          intIndex% = 6 'billy 0815
                Case E_LoadRobotStatus.PeelOK:                  intIndex% = 7

                Case E_LoadRobotStatus.PeelNG:                  intIndex% = 8

                Case E_LoadRobotStatus.WaferIDOK:               intIndex% = 9

                Case E_LoadRobotStatus.InspectionOK:            intIndex% = 10

                Case E_LoadRobotStatus.InspectionNG:            intIndex% = 11

                Case E_LoadRobotStatus.ToFrameUld:              intIndex% = 12

                Case E_LoadRobotStatus.NGWaferReturnAlign:      intIndex% = 13
            End Select
        
            ' ア?イ??トステージ
        Case E_StageKind.Alignment

            Select Case lngStatus&

                Case E_ALStageStatus.NoWafer:                   intIndex% = 0

                Case E_ALStageStatus.WithWafer:                 intIndex% = 1

                Case E_ALStageStatus.AlignmentOK:               intIndex% = 2

                Case E_ALStageStatus.FrameIDOK:                 intIndex% = 3

                Case E_ALStageStatus.FrameIDCancel:             intIndex% = 4

                Case E_ALStageStatus.LaserNG:                   intIndex% = 5

                Case E_ALStageStatus.GlassDemountNG:            intIndex% = 6

                Case E_ALStageStatus.PeelOK:                    intIndex% = 7

                Case E_ALStageStatus.PeelNG:                    intIndex% = 8

                Case E_ALStageStatus.WaferIDAlignOK:            intIndex% = 9

                Case E_ALStageStatus.WaferIDOK:                 intIndex% = 10

                Case E_ALStageStatus.InspectAlignOK:            intIndex% = 11

                Case E_ALStageStatus.InspectionOK:              intIndex% = 12

                Case E_ALStageStatus.InspectionNG:              intIndex% = 13

                Case E_ALStageStatus.ReturnAlignOK:             intIndex% = 14

                Case E_ALStageStatus.NGWaferReturnAlign:        intIndex% = 15
            End Select

        Case E_StageKind.Alignment2  ' alignment stage2    ' 20221216 allen add

            Select Case lngStatus&

                Case E_ALStageStatus2.NoWafer:                   intIndex% = 0

                Case E_ALStageStatus2.WithWafer:                 intIndex% = 1

                Case E_ALStageStatus2.AlignmentOK:               intIndex% = 2

                Case E_ALStageStatus2.FrameIDOK:                 intIndex% = 3

                Case E_ALStageStatus2.FrameIDCancel:             intIndex% = 4

                Case E_ALStageStatus2.LaserNG:                   intIndex% = 5

                Case E_ALStageStatus2.GlassDemountNG:            intIndex% = 6

                Case E_ALStageStatus2.PeelOK:                    intIndex% = 7

                Case E_ALStageStatus2.PeelNG:                    intIndex% = 8

                Case E_ALStageStatus2.WaferIDAlignOK:            intIndex% = 9

                Case E_ALStageStatus2.WaferIDOK:                 intIndex% = 10

                    ' 20210407 allen mark for HW
                    '        Case E_ALStageStatus.InspectAlignOK:            intIndex% = 11
                    '        Case E_ALStageStatus.InspectionOK:              intIndex% = 12
                    '        Case E_ALStageStatus.InspectionNG:              intIndex% = 13
                Case E_ALStageStatus2.ReturnAlignOK:             intIndex% = 11 '14

                Case E_ALStageStatus2.NGWaferReturnAlign:        intIndex% = 12 '15

                Case E_ALStageStatus2.ReturnAlign:        intIndex% = 13
            End Select

            ' ?ーザー照射ステージ
        Case E_StageKind.TurnTableLaser

            Select Case lngStatus&

                Case E_LaserStageStatus.NoWafer:                intIndex% = 0

                Case E_LaserStageStatus.AlignmentOK:            intIndex% = 1

                Case E_LaserStageStatus.WithWafer:              intIndex% = 2

                Case E_LaserStageStatus.LaserOK:                intIndex% = 3

                Case E_LaserStageStatus.GlassDemounted:         intIndex% = 4

                    '        Case E_LaserStageStatus.GlassDemountNG:         intIndex% = 5
                Case E_LaserStageStatus.PeelOK:                 intIndex% = 6

                Case E_LaserStageStatus.PeelNG:                 intIndex% = 7
            End Select
        
            ' ピー???ステージ
        Case E_StageKind.TurnTablePeel

            Select Case lngStatus&

                Case E_PeelStageStatus.NoWafer:                 intIndex% = 0

                Case E_PeelStageStatus.GlassDemounted:          intIndex% = 1

                Case E_PeelStageStatus.PeelOK:                  intIndex% = 2

                Case E_PeelStageStatus.PeelNG:                  intIndex% = 3
            End Select
        
            ' ?ーザーフード
        Case E_StageKind.LaserHood

            Select Case lngStatus&

                Case E_LaserHood.NoWafer:                       intIndex% = 0

                Case E_LaserHood.LaserNG:                       intIndex% = 1

                    '        Case E_LaserHood.GlassDemountNG:                intIndex% = 2'billy 0815
                Case E_LaserHood.WithWafer:                     intIndex% = 3
            End Select
                
            ' ガ?ス?離?ニット
        Case E_StageKind.GlassDemountUnit

            Select Case lngStatus&

                Case E_GlassDemountUnitStatus.NoGlass:          intIndex% = 0

                Case E_GlassDemountUnitStatus.GlassDemounted:   intIndex% = 1
            End Select
        
            ' ガ?スア?イ??トステージ
        Case E_StageKind.GlassAlignment

            Select Case lngStatus&

                Case E_GlassALStageStatus.NoGlass:              intIndex% = 0

                Case E_GlassALStageStatus.WithGlass:            intIndex% = 1

                Case E_GlassALStageStatus.AlignmentOK:          intIndex% = 1
            End Select
        
            ' ガ?ス収納?ボット
        Case E_StageKind.GlassStorageRobot

            Select Case lngStatus&

                Case E_GlassULRobotStatus.NoGlass:              intIndex% = 0

                Case E_GlassULRobotStatus.WithGlass:            intIndex% = 1
            End Select
        
            ' ガ?ス仮置きステージ
        Case E_StageKind.GlassTempStage

            Select Case lngStatus&

                Case E_GlassTempStageStatus.NoGlass:            intIndex% = 0

                Case E_GlassTempStageStatus.WithGlass:          intIndex% = 1
            End Select
                    
            ' ?間?ニット ULD
        Case E_StageKind.FrameUnloader1, E_StageKind.FrameUnloader2

            Select Case lngStatus&

                Case E_FrameUnloaderStatus.NoWafer:             intIndex% = 0

                Case E_FrameUnloaderStatus.OKWafer:             intIndex% = 1

                Case E_FrameUnloaderStatus.NGWafer:             intIndex% = 2
            End Select
        
    End Select
    
    GetStageStatusIndex = intIndex%
    
End Function

Public Function GetStageName(ByVal eStageKind As E_StageKind) As String

    GetStageName$ = m_clsStagePosition(eStageKind).PositionName$

End Function

Public Function GetStageProcStatus(ByVal eStageKind As E_StageKind, _
                                   Optional ByVal eState As E_PosState = E_PosState.eNew) As Integer

    GetStageProcStatus% = m_clsStagePosition(eStageKind).ProcessStatus(eState)

End Function

Public Function GetStageStatusName(ByVal eStageKind As E_StageKind) As String

    GetStageStatusName$ = m_clsStagePosition(eStageKind).StatusName$

End Function

Public Function GetStageStatusBackColor(ByVal eStageKind As E_StageKind) As Long

    GetStageStatusBackColor = m_clsStagePosition(eStageKind).StatusBackColor

End Function

Public Function GetStageBatchNumber(ByVal eStageKind As E_StageKind, _
                                    Optional ByVal eState As E_PosState = E_PosState.eNew) As Integer

    GetStageBatchNumber = m_clsStagePosition(eStageKind).BatchNumber(eState)

End Function

Public Function GetStageLDCarrierNumber(ByVal eStageKind As E_StageKind, _
                                        Optional ByVal eState As E_PosState = E_PosState.eNew) As Integer

    GetStageLDCarrierNumber = m_clsStagePosition(eStageKind).LDCarrierNumber(eState)

End Function

Public Function GetStageLDSlotNumber(ByVal eStageKind As E_StageKind, _
                                     Optional ByVal eState As E_PosState = E_PosState.eNew) As Integer

    GetStageLDSlotNumber = m_clsStagePosition(eStageKind).LDSlotNumber(eState)

End Function

Public Function GetStageExistStatus(ByVal eStageKind As E_StageKind, _
                                    Optional ByVal eState As E_PosState = E_PosState.eNew) As Integer

    GetStageExistStatus = m_clsStagePosition(eStageKind).ExistStatus(eState)

End Function

' Ins. 2015/10/13 by Y.Tanabe ***>
Public Function GetStageInspectStatus(ByVal eStageKind As E_StageKind, _
                             Optional ByVal eState As E_PosState = E_PosState.eNew) As Integer

    GetStageInspectStatus = m_clsStagePosition(eStageKind).InspectionStatus(eState)

End Function

Public Function GetStageInspectPosName(ByVal eStageKind As E_StageKind) As String

    GetStageInspectPosName = m_clsStagePosition(eStageKind).InspectPosName$

End Function
Public Function GetStageLocation(ByVal eStageKind As E_StageKind) As String

    GetStageLocation = m_clsStagePosition(eStageKind).Get_SubstLocID()

End Function
' <***

' Ins. 2015/11/06 by Y.Tanabe ***>
Public Sub GetWaferAllLocation(ByVal intPortNum As Integer, ByRef pLocIDList As StringListClass)

    Call pLocIDList.Clear

    Select Case intPortNum%
    Case 1
        pLocIDList.CommaText = "FLU11,TR,AL,LS,PL,LH,FLU12"
                
    Case 2
        pLocIDList.CommaText = "FLU12,TR,AL,LS,PL,LH,FLU22"

    End Select
    
End Sub

Public Sub GetGlassAllLocation(ByVal intPortNum As Integer, ByRef pLocIDList As StringListClass)

    Call pLocIDList.Clear
    pLocIDList.CommaText = "TR,LS,GD,GAL,GR"

End Sub
' <***

