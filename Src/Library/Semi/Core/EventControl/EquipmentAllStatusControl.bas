Attribute VB_Name = "EquipmentAllStatusControl"



' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｲﾍﾞﾝﾄ報告制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：EquipmentStatusControl.bas
' ﾌｧｲﾙの説明：ｷｬﾘｱﾃﾞｰﾀを管理するﾓｼﾞｭｰﾙ
'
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
Private Enum E_NewOldState
    eOld = 0
    eNew
End Enum

Private Enum E_EqModeState
    eMuaualMode = 0
    eAutoMode
    eMaintenanceMode
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_lngAlarmOnCount(0 To 1)       As Long
Private m_eControlState(0 To 1)         As E_ControlState
Private m_eEqAuto(0 To 1)               As E_EQState
Private m_eEQProState(0 To 1)           As E_EQProcessState
Private m_eSignalLight(1 To 4, 0 To 1)  As E_SignalLightStatus
Private m_clsCarrierData()              As CarrierDataControl
Private m_intPortMax                    As Integer
Private m_intStageMax                   As Integer
Private m_intLotMax                     As Integer
Private m_pOpCmdList                    As StringListClass
Private m_pBathNumList                  As StringListClass
Private m_intLDWorkMax                  As Integer              ' LP1/LP2の基板最大枚数
' Ins. 2015/10/17 by Y.Tanabe ***>
Private m_clsWaferObject()              As SubstrateObject
Private m_clsGlassObject()              As SubstrateObject
' <***

' ステータスの初期化を行う
Public Function InitStatusData() As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim Lp3             As Integer
    Dim blnRet          As Boolean
    Dim intWorkMax      As Integer
    Dim intPortNum      As Integer
    Dim intNameType     As Integer
    Dim intStageMax     As Integer
    Dim intPortKind     As Integer
    
    m_intLotMax% = g_typSystemParam.typWaferMax.intLotMax%
    m_intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    intNameType% = g_typSystemParam.typOther.intBilingal%
    m_intStageMax = g_typSystemParam.typWaferMax.intStageMax%
       
    ' ステータスに?期状態を設定する
    For Lp1% = 0 To 1
        m_eControlState(Lp1%) = E_ControlState.EqOffLine
        m_eEqAuto(Lp1%) = E_EQState.EqManual
        m_eEQProState(Lp1%) = E_EQProcessState.EqInit
        m_lngAlarmOnCount(Lp1%) = 0&
        
        For Lp2% = 1 To E_SignalColor.LightMax
            m_eSignalLight(Lp2%, Lp1%) = E_SignalLightStatus.LightsOut
        Next Lp2%
    Next Lp1%
    
    If IsHostSupport() Then
        g_clsStatusCtrl.SetSVID_ControlState = E_ControlState.EqOffLine
        g_clsStatusCtrl.SetSVID_EqState = E_EQState.EqManual
        g_clsStatusCtrl.SetSVID_AlarmState = E_AlarmState.AlarmRelease
        g_clsStatusCtrl.SetSVID_EqProcessState = E_EQProcessState.EqInit
        
        For Lp2% = 1 To E_SignalColor.LightMax
            g_clsStatusCtrl.SetSVID_SignalLightStatus(Lp2%) = E_SignalLightStatus.LightsOut
        Next Lp2%

    End If
        
    blnRet = InitStagePositionData(m_intStageMax, intNowBilingalFlag%)

    If Not blnRet Then
        InitStatusData = False
        Exit Function
    End If
     
    If m_intPortMax% <= 0 Then
        InitStatusData = False
        Exit Function
    End If

    ReDim m_clsCarrierData(1 To m_intPortMax%) As CarrierDataControl
    
    For Lp1% = 1 To m_intPortMax%
        Set m_clsCarrierData(Lp1%) = New CarrierDataControl
        
        intWorkMax% = g_typSystemParam.typWaferMax.intMaxWafer(Lp1% - 1)
        intPortKind% = g_typSystemParam.typLoadPort(Lp1%).intPortKind%
        Call m_clsCarrierData(Lp1%).InitCarrierData(Lp1%, intWorkMax%, intPortKind%)
        
    Next Lp1%
    
    m_intLDWorkMax% = g_typSystemParam.typWaferMax.intMaxWafer(0)
    ReDim m_clsWaferObject(1 To MDEF_BAT_MAX%, 1 To m_intLDWorkMax%) As SubstrateObject
    ReDim m_clsGlassObject(1 To MDEF_BAT_MAX%, 1 To m_intLDWorkMax%) As SubstrateObject
    
    Set m_pOpCmdList = New StringListClass
    Set m_pBathNumList = New StringListClass
    
    InitStatusData = True

End Function

' ステータスデータの開放を行う
Public Sub StatusDispose()
    Dim Lp1         As Integer
    Dim Lp2         As Long
    
    For Lp1% = 1 To m_intPortMax%
        Set m_clsCarrierData(Lp1%) = Nothing
    Next Lp1%

    Erase m_clsCarrierData
    
    Call DisposePositionData
    
    Erase m_clsWaferObject()
    Erase m_clsGlassObject()
    
    Set m_pOpCmdList = Nothing
    Set m_pBathNumList = Nothing
    

End Sub

' 装置の状態変化を監視する
Public Sub Check_EqAllStatus()

    If Not IsHostSupport() Then
        Exit Sub
    End If

    ' プロセス状態変化を監視する
    Call Check_EQProcessState
    
    ' アラームの発生状況を監視する
    Call Check_AlarmOccur
    
    ' シグナルタワーライト変化を監視する
    Call Check_SignalLight
          
    ' ジョブステータス変化を監視する
    Call Check_JobStatus
  
End Sub

' 信号の変化を設定する
Public Sub subSet_EquipmentStatus()
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intStatus       As Integer
    Dim intWorkMax      As Integer
    Dim intPortNum      As Integer
    Dim intPosKind      As Integer
    Dim Lp3             As Long
    
    ' Auto / Manual
    Set_EqAutoState = (fncGetEqMode() = E_EqModeState.eAutoMode)
    
    ' シグナルタワー表示状態
    For Lp3& = 1 To E_SignalColor.LightMax
        Set_SignalLightStatus(Lp3&) = fncGetSignalLightStatus(Lp3&)
    Next Lp3&
    
    For Lp1% = 1 To m_intPortMax%
    
        intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
        intPosKind% = g_typSystemParam.typLoadPort(Lp1%).intPosKind%
    
        ' ロードポートステータス設定
        m_clsCarrierData(intPortNum%).Set_PortBitStatus = fncGetPortBitStatus(intPosKind% + 1)
        m_clsCarrierData(intPortNum%).Set_PortBitStatus2 = fncGetPortBitStatus2(intPosKind% + 1)
        
        ' ロードポートポジションデータを設定する
        Call m_clsCarrierData(intPortNum%).SetPositionData(fncGetCarrierPosData(intPortNum%))
                
        ' スロットのポジション情報を設定する
        intWorkMax% = g_typSystemParam.typWaferMax.intMaxWafer(intPortNum% - 1)
        For Lp2% = 1 To intWorkMax%
            Call m_clsCarrierData(intPortNum%).SetSlotPositionData(Lp2%, fncGetSlotPosData(intPortNum%, Lp2%))
        Next Lp2%
    
        ' Ins. 2015/10/22 by Y.Tanabe ***>
        Call m_clsCarrierData(intPortNum%).Check_CarrierData
        ' <***
    Next Lp1%
    
    ' ステージのポジションデータを設定する
    Call SetStagePositionData
    
    g_blnPosDataFlag = True
    
End Sub

' ロードポートのポジションデータを取得する
Private Function fncGetCarrierPosData(ByVal intPosNum As Integer) As Integer()
    Dim Lp1                     As Integer
    Dim intPosData(1 To 5)      As Integer
    Dim lngPlcAddr              As Long
    
    ' ローダーキャリアポジション読み取り開始アドレス
    lngPlcAddr& = GetCarrierPosPLCTopAddr(CLng(intPosNum% - 1))
    
    For Lp1% = 1 To 5
        intPosData(Lp1%) = fncGetMelsecData_WordBCD(lngPlcAddr& + (Lp1% - 1))
    Next Lp1%
    
    fncGetCarrierPosData = intPosData

End Function

' スロットポジションステータスを取得する
Private Function fncGetSlotPosData(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As Integer()
    Dim Lp1                     As Integer
    Dim intPosData(1 To 5)      As Integer
    Dim lngPlcAddr              As Long
    
    ' スロットポジション読み取り開始アドレス
    lngPlcAddr& = GetCarrierSlotPLCTopAddr(CLng(intPortNum%))
    lngPlcAddr& = lngPlcAddr& + (intSlotNum - 1) * 5
    
    For Lp1% = 1 To 5
        intPosData(Lp1%) = fncGetMelsecData_WordBCD(lngPlcAddr& + (Lp1% - 1), , emdDeviceR)
    Next Lp1%
    
    fncGetSlotPosData = intPosData

End Function

' 装置コントロール状態がオンラインリモート状態かどうかを取得する
Public Function IsOnlineRemoteState() As Boolean
    
    IsOnlineRemoteState = (m_eControlState(eNew) = E_ControlState.OnLine_Remote)

End Function

' 装置コントロール状態がオンラインローカル状態かどうかを取得する
Public Function IsOnlineLocalState() As Boolean
    
    IsOnlineLocalState = (m_eControlState(eNew) = E_ControlState.OnLine_Local)

End Function

' 装置コントロール状態がオンライン状態かどうかを取得する
Public Function IsOnlineState() As Boolean
    
    IsOnlineState = (m_eControlState(eNew) >= E_ControlState.OnLine_Local)

End Function

' 装置コントロール状態がオフライン状態かどうかを取得する
Public Function IsOfflineState() As Boolean
    
    IsOfflineState = (m_eControlState(eNew) <= E_ControlState.HostOffLine)

End Function

' コントロール状態の変化
Public Sub Check_ControlState()

    Dim intCTLSM    As Integer      ' コントロール状態遷移番号

    Select Case g_clsSemiControl.Status_HostLine
    Case E_HostLineStatus.ehls_AttemptChange        ' 移行中
    Case E_HostLineStatus.ehls_EqOffLine:           m_eControlState(eNew) = E_ControlState.EqOffLine
    Case E_HostLineStatus.ehls_AttemptOnLine:       m_eControlState(eNew) = E_ControlState.AttemptOnLine
    Case E_HostLineStatus.ehls_HostOffLine:         m_eControlState(eNew) = E_ControlState.HostOffLine
    Case E_HostLineStatus.ehls_OnLine
        Select Case g_clsSemiControl.Status_HostCtrl
        Case E_HostControlStatus.ehcs_AttemptChange ' 移行中
        Case E_HostControlStatus.ehcs_ModeLocal:    m_eControlState(eNew) = E_ControlState.OnLine_Local
        Case E_HostControlStatus.ehcs_ModeRemote:   m_eControlState(eNew) = E_ControlState.OnLine_Remote
        End Select
    End Select
        
    If m_eControlState(eNew) = m_eControlState(eOld) Then
        ' 状態変化なし
        Exit Sub
    End If

    ' イベント遷移番号を生成する (Infineon仕様では状態遷移#06～#10を使用する)
    Select Case m_eControlState(eOld)
    ' 装置オフライン
    Case E_ControlState.EqOffLine
        Select Case m_eControlState(eNew)
        Case E_ControlState.OnLine_Local:   intCTLSM% = 2   ' CTLSM#07:ローカル
        Case E_ControlState.OnLine_Remote:  intCTLSM% = 3   ' CTLSM#07:リモート
        End Select
        
    ' ホスト確立試行
    Case E_ControlState.AttemptOnLine
        Select Case m_eControlState(eNew)
        Case E_ControlState.OnLine_Local:   intCTLSM% = 2   ' CTLSM#07:ローカル
        Case E_ControlState.OnLine_Remote:  intCTLSM% = 3   ' CTLSM#07:リモート
        End Select
    
    ' ホストオフライン
    Case E_ControlState.HostOffLine
        Select Case m_eControlState(eNew)
        Case E_ControlState.OnLine_Local:   intCTLSM% = 2   ' CTLSM#07:ローカル
        Case E_ControlState.OnLine_Remote:  intCTLSM% = 3   ' CTLSM#07:リモート
        End Select
    
    ' ローカル
    Case E_ControlState.OnLine_Local
        Select Case m_eControlState(eNew)
        Case E_ControlState.OnLine_Remote:  intCTLSM% = 3   ' CTLSM#08:ローカル⇒リモート
        Case E_ControlState.HostOffLine:    intCTLSM% = 1   ' CTLSM#10:ローカル⇒ホストオフライン
        Case E_ControlState.EqOffLine:      intCTLSM% = 1   ' CTLSM#06:オンライン⇒装置オフライン
        End Select
    
    ' リモート
    Case E_ControlState.OnLine_Remote
        Select Case m_eControlState(eNew)
        Case E_ControlState.OnLine_Local:   intCTLSM% = 2   ' CTLSM#09:リモート⇒ローカル
        Case E_ControlState.HostOffLine:    intCTLSM% = 1   ' CTLSM#10:リモート⇒ホストオフライン
        Case E_ControlState.EqOffLine:      intCTLSM% = 1   ' CTLSM#06:リモード⇒装置オフライン
        End Select
    
    End Select
    
    If IsHostSupport() Then
        ' SVID:ControlState
        g_clsStatusCtrl.SetSVID_ControlState = m_eControlState(eNew)
        ' イベント報告
        Call g_clsEventCtrl.HostEvent_ControlState(intCTLSM%)
    End If
        
    m_eControlState(eOld) = m_eControlState(eNew)
        
End Sub

' 装置自動/手動モード信号状態
Private Property Let Set_EqAutoState(ByVal blnValue As Boolean)

    m_eEqAuto(eOld) = m_eEqAuto(eNew)
    
    If blnValue Then
        m_eEqAuto(eNew) = E_EQState.EqAuto
    Else
        m_eEqAuto(eNew) = E_EQState.EqManual
    End If
    
    If m_eEqAuto(eOld) = m_eEqAuto(eNew) Then
        ' 状態変化なし
        Exit Property
    End If
    
    If Not IsHostSupport() Then
        Exit Property
    End If
    
    Select Case m_eEqAuto(eNew)

            ' ?置手動?ード or ??テナ?ス?ード
        Case E_EQState.EqManual
            g_clsStatusCtrl.SetSVID_EqState = E_EQState.EqManual
            Call g_clsEventCtrl.HostEvent_EqManual

            ' ?置自動?ード
        Case E_EQState.EqAuto
            g_clsStatusCtrl.SetSVID_EqState = E_EQState.EqAuto
            Call g_clsEventCtrl.HostEvent_EqAuto

    End Select
    
    ' 20211221 allen add
    Dim intRet As Integer
    Select Case m_eEqAuto(eNew)

            ' Device manual mode or maintenance mode
        Case E_EQState.EqManual

            intRet% = fncWriteOpLog("Change to Manual", "", "It executed manual.", "", "0", GetCurrentLoginUserName$, intNowBilingalFlag%)

            ' Device automatic mode
        Case E_EQState.EqAuto

            intRet% = fncWriteOpLog("Change to Auto", "", "It executed automatic start-up.", "", "0", GetCurrentLoginUserName$, intNowBilingalFlag%)

    End Select


    
End Property

' 装置自動状態を取得する
Public Function GetEqAuto() As Boolean

    GetEqAuto = (m_eEqAuto(eNew) = E_EQState.EqAuto)

End Function

' 装置手動状態を取得する
Public Function GetEqManual() As Boolean

    GetEqManual = (m_eEqAuto(eNew) = E_EQState.EqManual)

End Function

' 着工中状態を取得する
' Rep. 2015/11/24 by Y.Tanabe ***>
'Private Property Get IsProcessStart() As Boolean
Public Property Get IsProcessStart() As Boolean
' <***
    Dim Lp1         As Integer
    Dim blnRet      As Boolean
    
    blnRet = False
    For Lp1% = 1 To m_intLotMax%
        If fncGetProStart(Lp1%) Then
            blnRet = True
            Exit For
        End If
    Next Lp1%
    
    IsProcessStart = blnRet

End Property

' 指定ポートが着工中かどうか判定する
Public Function IsPortProcessStart(ByVal intPortNum As Integer) As Boolean
    Dim intIndex        As Integer
    Dim blnRet          As Boolean
    
    blnRet = False
    
    If fncGetProStart(intPortNum) Then
        blnRet = True
    End If
    
    IsPortProcessStart = blnRet

End Function

' 指定ポートがロットキャンセル中かどうか判定する
Public Function IsLotCancel(ByVal intPortNum As Integer) As Boolean
    Dim intIndex        As Integer
    Dim blnRet          As Boolean
    
    blnRet = False
    
    If intPortNum% Mod 2 = 1 Then
        intIndex% = 1
    Else
        intIndex% = 2
    End If
    
    If fncGetLotCancel(intIndex%) Then
        blnRet = True
    End If
    
    IsLotCancel = blnRet

End Function

' キャリア在荷状態を取得する
Private Property Get IsCarrierOn() As Boolean

    Dim Lp1         As Integer
    Dim blnRet      As Boolean
    
    blnRet = False
    For Lp1% = 1 To m_intPortMax%
        If m_clsCarrierData(Lp1%).CarrierOn Then
            blnRet = True
            Exit For
        End If
    Next Lp1%
    
    IsCarrierOn = blnRet
    
End Property

' Ins. 2015/11/13 by Y.Tanabe ***>
Public Function IsEqProcess() As Boolean

    Select Case m_eEQProState(eNew)
    Case E_EQProcessState.EqSetUp, E_EQProcessState.EqReady, E_EQProcessState.EqExecuting
        IsEqProcess = True
    Case Else
        IsEqProcess = False
    End Select

End Function
' <***

' 装置プロセス状態の変化
Private Sub Check_EQProcessState()

    Dim Lp1             As Integer
    Dim intPSM          As Integer      ' プロセス状態遷移番号
    Dim intOldStatus    As Integer
    Dim intNewStatus    As Integer
    Dim intIdleStatus   As Integer
    Dim intPauseStatus  As Integer
        
    intOldStatus% = fncGetOldProcesssStatus()
    intNewStatus% = fncGetNewProcesssStatus()
    intIdleStatus% = fncGetIdleStatus()
    intPauseStatus% = fncGetPauseStatus()
    
    Select Case intOldStatus%
    ' INIT
    Case E_EQProcessState.EqInit
        Select Case intNewStatus%
        Case E_EQProcessState.EqIdle
            If m_eEQProState(eNew) <> E_EQProcessState.EqIdle Then
                m_eEQProState(eNew) = E_EQProcessState.EqIdle       ' 1:IDLE
            End If
        End Select
    
    ' IDLE
    Case E_EQProcessState.EqIdle
        Select Case intNewStatus%
        Case E_EQProcessState.EqInit
            If m_eEQProState(eNew) <> E_EQProcessState.EqInit Then
                m_eEQProState(eNew) = E_EQProcessState.EqInit       ' 0:INIT
            End If
            
        Case E_EQProcessState.EqSetUp
            Select Case m_eEQProState(eNew)
            Case E_EQProcessState.EqIdle
                m_eEQProState(eNew) = E_EQProcessState.EqSetUp      ' 2:SETUP
            End Select
        
        Case E_EQProcessState.EqReady
            Select Case m_eEQProState(eNew)
            Case E_EQProcessState.EqIdle
                m_eEQProState(eNew) = E_EQProcessState.EqSetUp      ' 2:SETUP
                
            Case E_EQProcessState.EqSetUp
                m_eEQProState(eNew) = E_EQProcessState.EqReady      ' 3:READY
            End Select
            
        Case E_EQProcessState.EqExecuting
            Select Case m_eEQProState(eNew)
            Case E_EQProcessState.EqIdle
                m_eEQProState(eNew) = E_EQProcessState.EqSetUp      ' 2:SETUP
            
            Case E_EQProcessState.EqSetUp
                m_eEQProState(eNew) = E_EQProcessState.EqReady      ' 3:READY
                
            Case E_EQProcessState.EqReady
                m_eEQProState(eNew) = E_EQProcessState.EqExecuting  ' 4:EXECUTING
            End Select
        End Select
    
    ' SETUP
    Case E_EQProcessState.EqSetUp
        Select Case intNewStatus%
        Case E_EQProcessState.EqInit
            If m_eEQProState(eNew) <> E_EQProcessState.EqInit Then
                m_eEQProState(eNew) = E_EQProcessState.EqInit       ' 0:INIT
            End If
            
        Case E_EQProcessState.EqReady
            Select Case m_eEQProState(eNew)
            Case E_EQProcessState.EqSetUp
                m_eEQProState(eNew) = E_EQProcessState.EqReady      ' 3:READY
            End Select
            
        Case E_EQProcessState.EqExecuting
            Select Case m_eEQProState(eNew)
            Case E_EQProcessState.EqSetUp
                m_eEQProState(eNew) = E_EQProcessState.EqReady      ' 3:READY
            
            Case E_EQProcessState.EqReady
                m_eEQProState(eNew) = E_EQProcessState.EqExecuting  ' 4:EXECUTING
            End Select
            
        Case E_EQProcessState.EqPause
            If m_eEQProState(eNew) <> E_EQProcessState.EqPause Then
                m_eEQProState(eNew) = E_EQProcessState.EqPause      ' 5:PAUSE
            End If
        End Select
    
    ' READY
    Case E_EQProcessState.EqReady
        Select Case intNewStatus%
        Case E_EQProcessState.EqInit
            If m_eEQProState(eNew) <> E_EQProcessState.EqInit Then
                m_eEQProState(eNew) = E_EQProcessState.EqInit       ' 0:INIT
            End If
            
        Case E_EQProcessState.EqExecuting
            Select Case m_eEQProState(eNew)
            Case E_EQProcessState.EqReady
                m_eEQProState(eNew) = E_EQProcessState.EqExecuting  ' 4:EXECUTING
            End Select
            
        Case E_EQProcessState.EqPause
            If m_eEQProState(eNew) <> E_EQProcessState.EqPause Then
                m_eEQProState(eNew) = E_EQProcessState.EqPause      ' 5:PAUSE
            End If
        End Select
    
    ' EXECUTING
    Case E_EQProcessState.EqExecuting
        Select Case intNewStatus%
        Case E_EQProcessState.EqInit
            If m_eEQProState(eNew) <> E_EQProcessState.EqInit Then
                m_eEQProState(eNew) = E_EQProcessState.EqInit       ' 0:INIT
            End If
                
        Case E_EQProcessState.EqIdle
            If m_eEQProState(eNew) <> E_EQProcessState.EqIdle Then
                m_eEQProState(eNew) = E_EQProcessState.EqIdle       ' 1:IDLE
            End If
            
        Case E_EQProcessState.EqPause
            If m_eEQProState(eNew) <> E_EQProcessState.EqPause Then
                m_eEQProState(eNew) = E_EQProcessState.EqPause      ' 5:PAUSE
            End If
        End Select
        
    ' PAUSE
    Case E_EQProcessState.EqPause
        Select Case intNewStatus%
        Case E_EQProcessState.EqIdle
            If m_eEQProState(eNew) <> E_EQProcessState.EqIdle Then
                m_eEQProState(eNew) = E_EQProcessState.EqIdle       ' 1:IDLE
            End If
            
        Case E_EQProcessState.EqSetUp
            If m_eEQProState(eNew) <> E_EQProcessState.EqSetUp Then
                m_eEQProState(eNew) = E_EQProcessState.EqSetUp      ' 2:SETUP
            End If
        
        Case E_EQProcessState.EqReady
            If m_eEQProState(eNew) <> E_EQProcessState.EqReady Then
                m_eEQProState(eNew) = E_EQProcessState.EqReady      ' 3:READY
            End If
        
        Case E_EQProcessState.EqExecuting
            If m_eEQProState(eNew) <> E_EQProcessState.EqExecuting Then
                m_eEQProState(eNew) = E_EQProcessState.EqExecuting  ' 4:EXECUTING
            End If
        End Select
    End Select
    ' <***
        
    If (m_eEQProState(eOld) = m_eEQProState(eNew)) Then
        ' 状態変化なし
        Exit Sub
    End If
    
    Select Case m_eEQProState(eOld)
    ' INIT
    Case E_EQProcessState.EqInit
        If m_eEQProState(eNew) = E_EQProcessState.EqIdle Then
            intPSM% = 1     ' PSM#01:INIT⇒IDLE
        End If
    
    ' IDLE
    Case E_EQProcessState.EqIdle
        Select Case m_eEQProState(eNew)
        Case E_EQProcessState.EqInit
            ' イベント報告なし
            
        Case E_EQProcessState.EqSetUp
            intPSM% = 2     ' PSM#02:IDLE⇒SETUP
            
        Case E_EQProcessState.EqSetUp
            intPSM% = 2     ' PSM#02:IDLE⇒SETUP
            
        End Select
    
    ' SETUP
    Case E_EQProcessState.EqSetUp
        Select Case m_eEQProState(eNew)
        Case E_EQProcessState.EqInit
            ' イベント報告なし
        
        Case E_EQProcessState.EqIdle
            Select Case intIdleStatus%
            ' 停止ボタンを押した場合
            Case 0
                intPSM% = 6     ' PSM#06:SETUP⇒IDILE
            
            ' 通常処理が完了した場合
            Case 1
                intPSM% = 5     ' PSM#05:SETUP⇒IDILE
            
            ' ABORTを受信した場合
            Case 2
                intPSM% = 7     ' PSM#07:SETUP⇒IDILE
            End Select
        
        Case E_EQProcessState.EqReady
            intPSM% = 3     ' PSM#03:SETUP⇒READY
        
        Case E_EQProcessState.EqPause
            If intPauseStatus% = 1 Then
                intPSM% = 8    ' PSM#08:SETUP⇒PAUSE
            Else
                intPSM% = 9    ' PSM#09:SETUP⇒PAUSE
            End If
        End Select
    
    ' READY
    Case E_EQProcessState.EqReady
        Select Case m_eEQProState(eNew)
        Case E_EQProcessState.EqInit
            ' イベント報告なし
            
        Case E_EQProcessState.EqIdle
            Select Case intIdleStatus%
            ' 停止ボタンを押した場合
            Case 0
                intPSM% = 6     ' PSM#06:READY⇒IDILE
            ' 通常処理が完了した場合
            Case 1
                intPSM% = 5     ' PSM#05:READY⇒IDILE
            ' ABORTを受信した場合
            Case 2
                intPSM% = 7     ' PSM#07:READY⇒IDILE
            End Select
            
        Case E_EQProcessState.EqExecuting
            intPSM% = 4     ' PSM#04:READY⇒EXECUTING
        
        Case E_EQProcessState.EqPause
            If intPauseStatus% = 1 Then
                intPSM% = 8    ' PSM#08:READY⇒PAUSE
            Else
                intPSM% = 9    ' PSM#09:READY⇒PAUSE
            End If
        End Select
    
    ' EXECUTING
    Case E_EQProcessState.EqExecuting
        Select Case m_eEQProState(eNew)
        Case E_EQProcessState.EqInit
            ' イベント報告なし
        Case E_EQProcessState.EqIdle
            Select Case intIdleStatus%
            ' 停止ボタンを押した場合
            Case 0
                intPSM% = 6     ' PSM#06:EXECUTING⇒IDILE
            ' 通常処理が完了した場合
            Case 1
                intPSM% = 5     ' PSM#05:EXECUTING⇒IDLE
            ' ABORTを受信した場合
            Case 2
                intPSM% = 7     ' PSM#07:EXECUTING⇒IDILE
            End Select
            
        Case E_EQProcessState.EqPause
            If intPauseStatus% = 1 Then
                intPSM% = 8    ' PSM#08:EXECUTING⇒PAUSE
            Else
                intPSM% = 9    ' PSM#09:EXECUTING⇒PAUSE
            End If
        End Select
    
    ' PAUSE
    Case E_EQProcessState.EqPause
        If m_eEQProState(eNew) = E_EQProcessState.EqExecuting Then
            intPSM% = 10    ' PSM#10:PAUSE⇒EXECUTING
            
        ElseIf m_eEQProState(eNew) = E_EQProcessState.EqReady Then
            intPSM% = 10    ' PSM#10:PAUSE⇒READY
        
        ElseIf m_eEQProState(eNew) = E_EQProcessState.EqSetUp Then
            intPSM% = 10    ' PSM#10:PAUSE⇒SETUP
        
        ElseIf m_eEQProState(eNew) = E_EQProcessState.EqIdle Then
            Select Case intIdleStatus%
            ' 停止ボタンを押した場合
            Case 0
                intPSM% = 6     ' PSM#06:PAUSE⇒IDILE
            ' ABORTを受信した場合
            Case 2
                intPSM% = 7     ' PSM#07:PAUSE⇒IDILE
            End Select
        End If
    
    End Select

    If IsHostSupport() Then
        ' SVID:ProcessState, PreviousProcessState
        g_clsStatusCtrl.SetSVID_EqProcessState = m_eEQProState(eNew)
        ' イベント報告
        Call g_clsEventCtrl.HostEvent_PSM(intPSM%)
    End If
    
    m_eEQProState(eOld) = m_eEQProState(eNew)

End Sub

' アラーム発生件数を設定する
Public Sub Set_AlarmOnCount(ByVal lngCount As Long)

    m_lngAlarmOnCount(eNew) = lngCount

End Sub

' アラーム発生有無
Private Sub Check_AlarmOccur()
    
    If m_lngAlarmOnCount(eNew) = m_lngAlarmOnCount(eOld) Then
        ' 変化なし
        Exit Sub
    End If
      
    If IsHostSupport() Then
    
        If (m_lngAlarmOnCount(eNew) > 0) And (m_lngAlarmOnCount(eOld) = 0) Then
            g_clsStatusCtrl.SetSVID_AlarmState = E_AlarmState.AlarmOccur
        End If
        
        If (m_lngAlarmOnCount(eNew) = 0) And (m_lngAlarmOnCount(eOld) > 0) Then
            g_clsStatusCtrl.SetSVID_AlarmState = E_AlarmState.AlarmRelease
        End If
    
    End If
    
    m_lngAlarmOnCount(eOld) = m_lngAlarmOnCount(eNew)

End Sub

' シグナルタワーライト状態を設定する
Private Property Let Set_SignalLightStatus(ByVal eColor As E_SignalColor, ByVal lngValue As Long)

    If E_SignalLightStatus.LightsOut <= lngValue& And lngValue& <= E_SignalLightStatus.Blink Then
        m_eSignalLight(eColor, eOld) = m_eSignalLight(eColor, eNew)
        m_eSignalLight(eColor, eNew) = lngValue&
    End If
    
End Property

' シグナルタワーライト変化を監視する
Private Sub Check_SignalLight()
    
    Dim blnChanged  As Boolean
    Dim Lp1         As Long
    Dim strValue    As String

    If Not IsHostSupport() Then
        Exit Sub
    End If

    blnChanged = False
    
    For Lp1& = 1 To E_SignalColor.LightMax
        ' シグナルライト変化あり
        If m_eSignalLight(Lp1&, eNew) <> m_eSignalLight(Lp1&, eOld) Then
            g_clsStatusCtrl.SetSVID_SignalLightStatus(Lp1) = m_eSignalLight(Lp1&, eNew)
            blnChanged = True
        End If
    Next Lp1&
    
    ' 変化なし
    If Not blnChanged Then
        Exit Sub
    End If
    
    ' シグナルタワー変化報告
    If IsOnlineState() Then
        strValue$ = String(E_SignalColor.LightMax, "0")
        For Lp1& = 1 To E_SignalColor.LightMax
            Mid(strValue$, Lp1&, 1) = CStr(m_eSignalLight(Lp1&, eNew) And &HF)
        Next Lp1&
        Call g_clsEventCtrl.HostEvent_SignalLightChange(strValue$)
    End If

End Sub

' RFID使用/未使用状態を設定する
Public Function Set_RFIDState(ByVal intPortNum As Integer, ByVal eState As E_RFIDState)

    m_clsCarrierData(intPortNum%).Set_RFIDState = eState

End Function

' RFID使用/未使用状態を取得する
Public Function Get_RFIDState(ByVal intPortNum As Integer) As E_RFIDState

    Get_RFIDState = m_clsCarrierData(intPortNum%).Get_RFIDState()

End Function

' ロードポート搬送状態を取得する
Public Function Get_PortTransferState(ByVal intPortNum As Integer) As E_LP_TransferState

    Get_PortTransferState = m_clsCarrierData(intPortNum%).Get_PortTransferState()

End Function

' ポート予約状態を取得する
Public Function Get_PortReserveState(ByVal intPortNum As Integer) As E_PortReserveState

    Get_PortReserveState = m_clsCarrierData(intPortNum%).Get_PortReserveState()

End Function

' ポートアクセスモード状態を取得する
Public Function Get_AccessModeState(ByVal intPortNum As Integer) As E_AccessModeState

    Get_AccessModeState = m_clsCarrierData(intPortNum%).AccessModeState()

End Function

' ポートアクセスモード状態を設定する
Public Sub Set_AccessModeState(ByVal intPortNum As Integer, ByVal eState As E_AccessModeState)

    m_clsCarrierData(intPortNum%).AccessModeState = eState
    
End Sub

' キャリアクランプ状態を取得する
Public Function Get_CarrierClampState(ByVal intPortNum As Integer) As E_ClampState

    Get_CarrierClampState = m_clsCarrierData(intPortNum%).CarrierClampState()

End Function

' キャリアID読み取り状態を取得する
Public Function Get_CarrierIDStatus(ByVal intPortNum As Integer) As E_CarrierIDStatus

    Get_CarrierIDStatus = m_clsCarrierData(intPortNum%).CarrierIDStatus()

End Function

' キャリアID読み取り状態を設定する
Public Sub Set_CarrierIDStatus(ByVal intPortNum As Integer, ByVal eState As E_CarrierIDStatus)

    m_clsCarrierData(intPortNum%).CarrierIDStatus = eState
    
End Sub

' オープナードアの開閉状態を取得する
Public Function Get_OpenerDoorState(ByVal intPortNum As Integer, _
                           Optional ByVal ePosState As E_PosState = E_PosState.eNew) As E_OpenerState

    Get_OpenerDoorState = m_clsCarrierData(intPortNum%).OpenerDoorState(ePosState)

End Function

' キャリアドック状態を取得する
Public Function Get_CarrierDockStatus(ByVal intPortNum As Integer) As E_DockState

    Get_CarrierDockStatus = m_clsCarrierData(intPortNum%).Get_CarrierDockState()

End Function

' スロットマップ状態を取得する
Public Function Get_SlotMapState(ByVal intPortNum As Integer) As E_SlotMapState

    Get_SlotMapState = m_clsCarrierData(intPortNum%).SlotMapState

End Function

' スロットマップ状態を設定する
Public Sub Set_SlotMapState(ByVal intPortNum As Integer, ByVal eState As E_SlotMapState)

    m_clsCarrierData(intPortNum%).SlotMapState = eState
    
End Sub

' キャリアアクセス状態を取得する
Public Function Get_CarrierAccessState(ByVal intPortNum As Integer) As E_CarrierAccessState

    Get_CarrierAccessState = m_clsCarrierData(intPortNum%).CarrierAccessState()

End Function

' キャリアアクセス状態を取得する
Public Function Get_CarrierAssociationState(ByVal intPortNum As Integer) As E_CarrierAssociation

    Get_CarrierAssociationState = m_clsCarrierData(intPortNum%).CarrierAssociationState()

End Function

Public Function Set_CarrierAssociationState(ByVal intPortNum As Integer, ByVal eState As E_CarrierAssociation)

    m_clsCarrierData(intPortNum%).CarrierAssociationState = eState

End Function

' OHT到着状態を取得する
Public Function Get_OHTArrive(ByVal intPortNum As Integer) As Boolean

    Get_OHTArrive = m_clsCarrierData(intPortNum%).Get_OHTArrive

End Function

' RFIFの読み取り状態を取得する
Public Function Get_RFIDReadReq(ByVal intPortNum As Integer) As Boolean

    Get_RFIDReadReq = m_clsCarrierData(intPortNum%).Get_RFIDReadReq

End Function

' キャリアあり状態を取得する
Public Function Get_PortCarrierOn(ByVal intPortNum As Integer, _
                                  Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    Get_PortCarrierOn = m_clsCarrierData(intPortNum%).CarrierOn(ePosState)

End Function

' キャリアなし状態を取得する
Public Function Get_PortCarrierOff(ByVal intPortNum As Integer, _
                                   Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    Get_PortCarrierOff = m_clsCarrierData(intPortNum%).CarrierOff(ePosState)

End Function

' 搬入可を取得する
Public Function Get_MIR(ByVal intPortNum As Integer, _
                        Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    Get_MIR = m_clsCarrierData(intPortNum%).MIR(ePosState)

End Function

' 搬入完了を取得する
Public Function Get_MIC(ByVal intPortNum As Integer, _
                        Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    Get_MIC = m_clsCarrierData(intPortNum%).MIC(ePosState)

End Function

' 搬出可を取得する
Public Function Get_MOR(ByVal intPortNum As Integer, _
                        Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    Get_MOR = m_clsCarrierData(intPortNum%).MOR(ePosState)

End Function

' 搬出完了を取得する
Public Function Get_MOC(ByVal intPortNum As Integer, _
                        Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    Get_MOC = m_clsCarrierData(intPortNum%).MOC(ePosState)

End Function

' Mapping OK 状態を取得する
Public Function Get_MappingOK(ByVal intPortNum As Integer, _
                              Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean
 
    Get_MappingOK = m_clsCarrierData(intPortNum%).MappingOK(ePosState)

End Function

' Mapping NG 状態を取得する
Public Function Get_MappingNG(ByVal intPortNum As Integer, _
                              Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean
 
    Get_MappingNG = m_clsCarrierData(intPortNum%).MappingNG(ePosState)

End Function

' キャリアキャンセル中 状態を取得する
Public Function Get_CarrierCancel(ByVal intPortNum As Integer, _
                              Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean
                              
    Get_CarrierCancel = m_clsCarrierData(intPortNum%).CarrierCancel(ePosState)
    
End Function

' キャリアマッピング中 状態を取得する
Public Function Get_Mapping(ByVal intPortNum As Integer, _
                              Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean
                              
    Get_Mapping = m_clsCarrierData(intPortNum%).Mapping(ePosState)
    
End Function

' キャリアIDを取得する
Public Function Get_PortCarrierID(ByVal intPortNum As Integer) As String
    Dim strRet      As String
    
    strRet = ""
    
    If 1 <= intPortNum% And intPortNum% <= m_intPortMax% Then
        strRet$ = m_clsCarrierData(intPortNum%).Get_CarrierID()
    End If
    
    Get_PortCarrierID$ = strRet$

End Function

' キャリアIDを設定する
Public Sub Set_PortCarrierID(ByVal intPortNum As Integer, ByVal strCarrierID As String)

    If 1 <= intPortNum% And intPortNum% <= m_intPortMax% Then
        Call m_clsCarrierData(intPortNum%).Set_CarrierID(strCarrierID$)
    End If

End Sub

' 各ポートのキャリアIDを比較し、同じIDが使用されているかどうか判定する
Public Function IsUsedSameID() As Boolean
    Dim blnSame     As Boolean
    Dim Lp1         As Integer
    Dim Lp2         As Integer
    Dim strID       As String
    Dim strID2      As String
    
    blnSame = False
    
    For Lp1% = 1 To m_intPortMax% - 1
        strID$ = Trim$(Get_PortCarrierID(Lp1%))
        If strID$ <> "" Then
            For Lp2% = Lp1% + 1 To m_intPortMax%
                strID2$ = Trim$(Get_PortCarrierID(Lp2%))
                If strID2$ <> "" Then
                    If strID$ = strID2$ Then
                        blnSame = True
                    End If
                End If
                If blnSame Then Exit For
            Next Lp2%
        End If
        If blnSame Then Exit For
    Next Lp1%
    
    IsUsedSameID = blnSame

End Function

' キャリア内の基板枚数を取得する
Public Function GetCarrierWorkCount(ByVal intPortNum As Integer) As Integer

    GetCarrierWorkCount% = m_clsCarrierData(intPortNum%).Get_CarreirWorkCount%

End Function

' キャリア内で未処理の基板枚数を取得する
Public Function GetCarrierWorkProcWaitCount(ByVal intPortNum As Integer) As Integer

    GetCarrierWorkProcWaitCount = m_clsCarrierData(intPortNum%).Get_CarreirWorkProcWaitCount

End Function

' ロードポートのプロセスステータスを取得する
Public Function GetCarrierProcStatus(ByVal intPortNum As Integer, _
                            Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    GetCarrierProcStatus = m_clsCarrierData(intPortNum%).PosStatus(ePosState)
    
End Function

' ロードポートの背景色を取得する
Public Function GetCarrierStatusBackColor(ByVal intPortNum As Integer) As Long

    GetCarrierStatusBackColor = m_clsCarrierData(intPortNum%).StatusBackColor

End Function

' ロードポートのカバー状態を取得する
Public Function GetCarrierCoverStatus(ByVal intPortNum As Integer) As Integer

    GetCarrierCoverStatus = m_clsCarrierData(intPortNum%).CoverStatus

End Function

' ロードポートのキャリア種別を取得する
Public Function GetCarrierKind(ByVal intPortNum As Integer) As Integer

    GetCarrierKind = m_clsCarrierData(intPortNum%).CarrierKind

End Function

' ロードポートのステータス名を取得する
Public Function GetCarrierStatusName(ByVal intPortNum As Integer) As String

    GetCarrierStatusName = m_clsCarrierData(intPortNum%).StatusName

End Function

' ロードポートのバッチ番号を取得する
Public Function GetCarrierBatchNumber(ByVal intPortNum As Integer, _
                             Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    GetCarrierBatchNumber = m_clsCarrierData(intPortNum%).BatchNumber(ePosState)

End Function

' スロット名称を取得する
Public Function GetSlotName(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As String

    GetSlotName = m_clsCarrierData(intPortNum%).Get_SlotName(intSlotNum%)

End Function

' スロットの背景色を取得する
Public Function GetSlotStatusBackColor(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As Long

    GetSlotStatusBackColor = m_clsCarrierData(intPortNum%).Get_SlotStatusBackColor(intSlotNum%)

End Function

' スロットのステータス名を取得する
Public Function GetSlotStatusName(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As String

    GetSlotStatusName = m_clsCarrierData(intPortNum%).Get_SlotStatusName(intSlotNum%)

End Function

' スロットのプロセスステータスを取得する
Public Function GetSlotProcStatus(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, _
                                  Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    GetSlotProcStatus = m_clsCarrierData(intPortNum%).Get_SlotProcStatus(intSlotNum%, ePosState)

End Function

Public Function GetSlotExistStatus(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, _
                                  Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    GetSlotExistStatus = m_clsCarrierData(intPortNum%).Get_SlotExistStatus(intSlotNum%, ePosState)

End Function

' スロットのキャリア番号を取得する
Public Function GetSlotCarrierNumber(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, _
                                     Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer
                                     
    GetSlotCarrierNumber = m_clsCarrierData(intPortNum%).Get_SlotLDCarrierNumber(intSlotNum%, ePosState)

End Function

' スロット情報のスロット番号を取得する
Public Function GetSlotLDSlotNumber(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, _
                                    Optional ByVal ePosState As E_PosState = E_PosState.eNew) As String

    GetSlotLDSlotNumber = m_clsCarrierData(intPortNum%).Get_SlotLDSlotNumber(intSlotNum%, ePosState)

End Function

' スロットのバッチ番号を取得する
Public Function GetSlotBatchNumber(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, _
                                   Optional ByVal ePosState As E_PosState = E_PosState.eNew) As String

    GetSlotBatchNumber = m_clsCarrierData(intPortNum%).Get_SlotBatchNumber(intSlotNum%, ePosState)

End Function

' Ins. 2015/10/13 by Y.Tanabe ***>
Public Function GetSlotInspectionStatus(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, _
                               Optional ByVal ePosState As E_PosState = E_PosState.eNew) As String

    GetSlotInspectionStatus = m_clsCarrierData(intPortNum%).Get_SlotInspectionStatus(intSlotNum%, ePosState)

End Function

Public Function GetSlotInspectPosName(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As String

    GetSlotInspectPosName = m_clsCarrierData(intPortNum%).Get_SlotInspectPosName(intSlotNum%)

End Function
' <***

Public Function Get_CarrierSlotMap(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As E_SlotMap

    Get_CarrierSlotMap = m_clsCarrierData(intPortNum%).Get_SlotMap(intSlotNum%)

End Function

Public Sub Set_CarrierSlotMap(ByVal intPortNum As Integer)

    Call m_clsCarrierData(intPortNum%).Set_CarrierSlotMap

End Sub

Public Sub Set_SlotMapReason(ByVal intPortNum As Integer, ByVal eValue As E_Reason)

    If 1 <= intPortNum% And intPortNum% <= m_intPortMax% Then
        m_clsCarrierData(intPortNum%).Set_SlotMapReason = eValue
    End If

End Sub

Public Function Get_SlotMapReason(ByVal intPortNum As Integer) As E_Reason

    Get_SlotMapReason = m_clsCarrierData(intPortNum%).Get_SlotMapReason

End Function

Public Function Get_PortID(ByVal intPortNum As Integer) As Integer

    Get_PortID = m_clsCarrierData(intPortNum%).Get_PortID

End Function

Public Function Get_CarrierLocationID(ByVal intPortNum As Integer) As String

    Get_CarrierLocationID = m_clsCarrierData(intPortNum%).Get_LocationID$

End Function

Private Function IsValidWaferData(ByVal intBatchNum As Integer, _
                                  ByVal intSlotNum As Integer, _
                                  ByVal eSubstType As E_SubstType) As Boolean

    If eSubstType = E_SubstType.Glass Then
        IsValidWaferData = False
        Exit Function
    End If
    
    If intBatchNum% < 1 Or MDEF_BAT_MAX% < intBatchNum% Then
        IsValidWaferData = False
        Exit Function
    End If
    
    If intSlotNum% < 1 Or m_intLDWorkMax% < intSlotNum% Then
        IsValidWaferData = False
        Exit Function
    End If
    
    IsValidWaferData = True

End Function

Private Function IsValidGlassData(ByVal intBatchNum As Integer, _
                                  ByVal intSlotNum As Integer, _
                                  ByVal eSubstType As E_SubstType) As Boolean

    If eSubstType = E_SubstType.Wafer Then
        IsValidGlassData = False
        Exit Function
    End If
    
    If intBatchNum% < 1 Or MDEF_BAT_MAX% < intBatchNum% Then
        IsValidGlassData = False
        Exit Function
    End If
    
    If intSlotNum% < 1 Or m_intLDWorkMax% < intSlotNum% Then
        IsValidGlassData = False
        Exit Function
    End If

    IsValidGlassData = True

End Function
                    
' Ins. 2015/10/19 by Y.Tanabe ***>
Public Sub Set_SubstrateTransferState_Wafer(ByVal eState As E_SubstState, _
                                            ByVal strLocation As String, _
                                            ByVal intBatchNum As Integer, _
                                            ByVal intSlotNum As Integer, _
                                            ByVal eSubstType As E_SubstType)
    
    If Not IsValidWaferData(intBatchNum%, intSlotNum%, eSubstType) Then
        Exit Sub
    End If
        
    If m_clsWaferObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Exit Sub
    End If
    
    With m_clsWaferObject(intBatchNum%, intSlotNum%)
        Call .SetSubstTrasportState(eState, strLocation$, intBatchNum%, intSlotNum%, eSubstType)
    End With
End Sub

Public Sub Set_SubstrateTransferState_Glass(ByVal eState As E_SubstState, _
                                            ByVal strLocation As String, _
                                            ByVal intBatchNum As Integer, _
                                            ByVal intSlotNum As Integer, _
                                            ByVal eSubstType As E_SubstType)

    If Not IsValidGlassData(intBatchNum%, intSlotNum%, eSubstType) Then
        Exit Sub
    End If
    
    If m_clsGlassObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Exit Sub
    End If
    
    With m_clsGlassObject(intBatchNum%, intSlotNum%)
        Call .SetSubstTrasportState(eState, strLocation$, intBatchNum%, intSlotNum%, eSubstType)
    End With
End Sub

Public Sub Set_SubstProcState_Wafer(ByVal eState As E_SubstProcState, _
                                    ByVal intBatchNum As Integer, _
                                    ByVal intSlotNum As Integer, _
                                    ByVal eSubstType As E_SubstType)

    If Not IsValidWaferData(intBatchNum%, intSlotNum%, eSubstType) Then
        Exit Sub
    End If
    
    If m_clsWaferObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Exit Sub
    End If
    
    With m_clsWaferObject(intBatchNum%, intSlotNum%)
        Call .SetSubstProcState(eState, intBatchNum%, intSlotNum%, eSubstType)
    End With

End Sub

Public Sub Set_SubstProcState_Glass(ByVal eState As E_SubstProcState, _
                                    ByVal intBatchNum As Integer, _
                                    ByVal intSlotNum As Integer, _
                                    ByVal eSubstType As E_SubstType)

    If Not IsValidGlassData(intBatchNum%, intSlotNum%, eSubstType) Then
        Exit Sub
    End If
    
    If m_clsGlassObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Exit Sub
    End If
    
    With m_clsGlassObject(intBatchNum%, intSlotNum%)
        Call .SetSubstProcState(eState, intBatchNum%, intSlotNum%, eSubstType)
    End With
                                    
End Sub

' Ins. 2015/12/03 by Y.Tanabe ***>
Public Sub Set_SubstReadingState_Wafer(ByVal eState As E_SubstIDStatus, _
                                       ByVal intBatchNum As Integer, _
                                       ByVal intSlotNum As Integer)

    If Not IsValidWaferData(intBatchNum%, intSlotNum%, E_SubstType.Wafer) Then
        Exit Sub
    End If
    
    If m_clsWaferObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Exit Sub
    End If
    
    With m_clsWaferObject(intBatchNum%, intSlotNum%)
        Call .SetSubstReadingStatus(eState, intBatchNum%, intSlotNum%, E_SubstType.Wafer)
    End With

End Sub
' <***

Public Sub Create_WaferObject(ByVal strLocation As String, _
                              ByVal strSubstID As String, _
                              ByVal intBatchNum As Integer, _
                              ByVal intSlotNum As Integer)

    If Not IsValidWaferData(intBatchNum%, intSlotNum%, E_SubstType.Wafer) Then
        Exit Sub
    End If
    
    If Not m_clsWaferObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Set m_clsWaferObject(intBatchNum%, intSlotNum%) = Nothing
    End If
    
    Set m_clsWaferObject(intBatchNum%, intSlotNum%) = New SubstrateObject
    With m_clsWaferObject(intBatchNum%, intSlotNum%)
        Call .InitSubstrateObject(strLocation$, strSubstID$, intBatchNum%, intSlotNum%, E_SubstType.Wafer)
    End With

End Sub

Public Sub Dispose_WaferObject(ByVal intBatchNum As Integer, _
                               ByVal intSlotNum As Integer)

    If Not IsValidWaferData(intBatchNum%, intSlotNum%, E_SubstType.Wafer) Then
        Exit Sub
    End If
    
    If Not m_clsWaferObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Set m_clsWaferObject(intBatchNum%, intSlotNum%) = Nothing
    End If
    
End Sub

Public Sub Create_GlassObject(ByVal strLocation As String, _
                              ByVal strSubstID As String, _
                              ByVal intBatchNum As Integer, _
                              ByVal intSlotNum As Integer, _
                     Optional ByVal strReadID As String = "")

    If Not IsValidGlassData(intBatchNum%, intSlotNum%, E_SubstType.Glass) Then
        Exit Sub
    End If
    
    If Not m_clsGlassObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Set m_clsGlassObject(intBatchNum%, intSlotNum%) = Nothing
    End If
    
    Set m_clsGlassObject(intBatchNum%, intSlotNum%) = New SubstrateObject
    With m_clsGlassObject(intBatchNum%, intSlotNum%)
        Call .InitSubstrateObject(strLocation$, strSubstID$, intBatchNum%, intSlotNum%, E_SubstType.Glass)
    End With
    
End Sub

Public Sub Dispose_GlassObject(ByVal intBatchNum As Integer, _
                               ByVal intSlotNum As Integer)

    If Not IsValidGlassData(intBatchNum%, intSlotNum%, E_SubstType.Glass) Then
        Exit Sub
    End If
    
    If Not m_clsGlassObject(intBatchNum%, intSlotNum%) Is Nothing Then
        Set m_clsGlassObject(intBatchNum%, intSlotNum%) = Nothing
    End If
    
End Sub

' 指定したロケーションの基板がWaitingForHost状態かどうか判定する
Public Function IsReadingWaitingForHost(ByVal strLocation As String, _
                                        ByRef intBatchNum As Integer, _
                                        ByRef intLDSlotNum As Integer) As Boolean

    Dim Lp1         As Integer
    Dim Lp2         As Integer

    For Lp1% = 1 To MDEF_BAT_MAX%
        For Lp2% = 1 To m_intLDWorkMax%
            If Not (m_clsWaferObject(Lp1%, Lp2%) Is Nothing) Then
                If m_clsWaferObject(Lp1%, Lp2%).IsReadingWaitingForHost(strLocation$, E_SubstType.Wafer) Then
                    intBatchNum% = Lp1%
                    intLDSlotNum% = Lp2%
                    IsReadingWaitingForHost = True
                    Exit Function
                End If
            End If
        Next Lp2%
    Next Lp1%

    IsReadingWaitingForHost = False

End Function

Public Sub SetProceedWithSubstrate(ByVal strAcquiredID1 As String, _
                                   ByVal intBatchNum As Integer, _
                                   ByVal intSlotNum As Integer)

    Dim lngValue    As Long

    ' Ins. 2015/12/01 by Y.Tanabe ***> Frame用のみ「ReadingStatus」を生成する
    ' ECIDでSubstrateReadingStateModelが有効になっている場合のみ生成する
    lngValue = g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableSubstReadingSM)).lngValue
    If lngValue = 1 Then
    ' <***
        With m_clsWaferObject(intBatchNum%, intSlotNum%)
            g_typBatData(intBatchNum%).typWafer(intSlotNum%).strFrameID_OCR$ = strAcquiredID1$
            Call .SetSubstReadingStatus(E_SubstIDStatus.Confirmed, intBatchNum%, intSlotNum%, E_SubstType.Wafer)
        End With
    ' Ins. 2015/12/04 by Y.Tanabe ***>
    End If
    ' <***
End Sub

Public Sub SetCancelSubstrate(ByVal intBatchNum As Integer, _
                              ByVal intSlotNum As Integer)

    Dim lngValue    As Long

    ' Ins. 2015/12/01 by Y.Tanabe ***> Frame用のみ「ReadingStatus」を生成する
    ' ECIDでSubstrateReadingStateModelが有効になっている場合のみ生成する
    lngValue = g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableSubstReadingSM)).lngValue
    If lngValue = 1 Then
    ' <***
        With m_clsWaferObject(intBatchNum%, intSlotNum%)
            Call .SetSubstReadingStatus(E_SubstIDStatus.ConfirmationFailed, intBatchNum%, intSlotNum%, E_SubstType.Wafer)
        End With
    ' Ins. 2015/12/04 by Y.Tanabe ***>
    End If
    ' <***

End Sub

Public Function Get_SlotLotID(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As String

    Get_SlotLotID = m_clsCarrierData(intPortNum%).SlotLotID(intSlotNum%)

End Function

Public Sub Set_SlotLotID(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, ByVal strLotID As String)

    m_clsCarrierData(intPortNum%).SlotLotID(intSlotNum%) = strLotID

End Sub

Public Function Get_SlotWaferID(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As String

    Get_SlotWaferID = m_clsCarrierData(intPortNum%).SlotWaferID(intSlotNum%)

End Function

Public Sub Set_SlotWaferID(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, ByVal strWaferID As String)

    m_clsCarrierData(intPortNum%).SlotWaferID(intSlotNum%) = strWaferID

End Sub

Public Function Get_SlotGlassID(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As String

    Get_SlotGlassID = m_clsCarrierData(intPortNum%).SlotGlassID(intSlotNum%)

End Function

Public Sub Set_SlotGlassID(ByVal intPortNum As Integer, ByVal intSlotNum As Integer, ByVal strGlassID As String)

    m_clsCarrierData(intPortNum%).SlotGlassID(intSlotNum%) = strGlassID$

End Sub

' 装置内に基板があるかどうか判定する
Private Sub IsExistsEQInSubstrate(ByVal intBatchNum As Integer, _
                           ByVal intSlotNum As Integer, _
                           ByRef blnWafer As Boolean, _
                           ByRef blnGlass As Boolean)
                           
    Dim Lp1                     As Integer
    Dim intStatus               As Integer
    Dim intMin                  As Integer
    Dim intMax                  As Integer
    Dim intStageStatus          As Integer
    Dim intStageBatchNum        As Integer
    Dim intStageSlotNum         As Integer
    Dim intStageExistStatus     As Integer
    Dim intCarrSlotStatus       As Integer
    Dim intCarrSlotBatchNum     As Integer
    Dim intCarrSlotNum          As Integer
    Dim intCarrSlotExistStatus  As Integer
    Dim blnWaferFind            As Boolean
    Dim blnGlassFind            As Boolean
    
    blnWaferFind = False
    blnGlassFind = False
    
    intMin% = CInt(E_StageKind.TransferRobot)
    intMax% = g_typSystemParam.typWaferMax.intStageMax% - 1
    For Lp1% = intMin% To intMax%
        intStageStatus% = GetStageProcStatus(Lp1%)
        intStageBatchNum% = GetStageBatchNumber(Lp1%)
        intStageSlotNum% = GetStageLDSlotNumber(Lp1%)
        intStageExistStatus = GetStageExistStatus(Lp1%)
        If Not blnWaferFind Then
            If intStageStatus% > 0 Then
                Select Case intStageExistStatus
                Case E_SlotExistStatus.WaferGlassIn, E_SlotExistStatus.WaferIn
                    If intStageBatchNum% = intBatchNum% Then
                        If intStageSlotNum% = intSlotNum% Then
                            blnWaferFind = True
                        End If
                    End If
                End Select
            End If
        End If
        If Not blnGlassFind Then
            If intStageStatus% > 0 Then
                Select Case intStageExistStatus
                Case E_SlotExistStatus.WaferGlassIn, E_SlotExistStatus.GlassIn
                    If intStageBatchNum% = intBatchNum% Then
                        If intStageSlotNum% = intSlotNum% Then
                            blnGlassFind = True
                        End If
                    End If
                End Select
            End If
        End If
    Next Lp1%

    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intMax%
        intCarrSlotStatus% = GetSlotProcStatus(Lp1%, intSlotNum%)
        intCarrSlotBatchNum% = GetSlotBatchNumber(Lp1%, intSlotNum%)
        intCarrSlotNum% = GetSlotLDSlotNumber(Lp1%, intSlotNum%)
        intCarrSlotExistStatus = GetSlotExistStatus(Lp1%, intSlotNum%)
        If Not blnWaferFind Then
            If intCarrSlotStatus% > 0 Then
                Select Case intCarrSlotExistStatus
                Case E_SlotExistStatus.WaferGlassIn, E_SlotExistStatus.WaferIn
                    If intCarrSlotBatchNum% = intBatchNum% Then
                        If intCarrSlotNum% = intSlotNum% Then
                            blnWaferFind = True
                        End If
                    End If
                End Select
            End If
        End If
        If Not blnGlassFind Then
            If intCarrSlotStatus% > 0 Then
                Select Case intCarrSlotExistStatus
                Case E_SlotExistStatus.WaferGlassIn, E_SlotExistStatus.GlassIn
                    If intCarrSlotBatchNum% = intBatchNum% Then
                        If intCarrSlotNum% = intSlotNum% Then
                            blnGlassFind = True
                        End If
                    End If
                End Select
            End If
        End If
    Next Lp1%
    
    blnWafer = blnWaferFind
    blnGlass = blnGlassFind

End Sub

' Ins. 2015/10/01 by Y.Tanabe ***>
' 指定したキャリアIDが他のポートで使用中かどうか判定する。
Public Function IsUsedSameCarrierID(ByVal intPortNum As Integer, ByVal strCarrierID As String) As Boolean
    
    Dim blnSame     As Boolean
    Dim Lp1         As Integer
    Dim Lp2         As Integer
    Dim strID       As String
    
    blnSame = False
    
    For Lp1% = 1 To m_intPortMax% - 1
        If intPortNum% <> Lp1% Then
            strID$ = Trim$(Get_PortCarrierID(Lp1%))
            If strID$ = strCarrierID$ Then
                blnSame = True
                Exit For
            End If
        End If
    Next Lp1%
    
    IsUsedSameCarrierID = blnSame

End Function

Public Function GetCarrierSlotMax(ByVal intPortNum As Integer) As Integer

    GetCarrierSlotMax = g_typSystemParam.typWaferMax.intMaxWafer(intPortNum% - 1)

End Function
' <***

' Ins. 2015/10/20 by Y.Tanabe ***>
Public Sub Create_CarrierObject(ByVal intPortNum As Integer, _
                                ByVal eState As E_CarrierIDStatus, _
                                ByVal strCarrierID As String)

    Call m_clsCarrierData(intPortNum%).CreateCarrierObject(eState, strCarrierID$)
    
End Sub

' Ins. 2015/10/20 by Y.Tanabe ***>
' キャリアID読取異常状態を取得する
Public Function Get_PortCarrierIDReadErr(ByVal intPortNum As Integer) As Boolean
    Dim blnRet     As Boolean
    
    blnRet = False
    If 1 <= intPortNum% And intPortNum% <= m_intPortMax% Then
        blnRet = m_clsCarrierData(intPortNum%).Get_CarrierIDReadError()
    End If
    
    Get_PortCarrierIDReadErr = blnRet

End Function

' キャリアID読取異常状態を設定する
Public Sub Set_PortCarrierIDReadErr(ByVal intPortNum As Integer, ByVal blnErr As Boolean)

    If 1 <= intPortNum% And intPortNum% <= m_intPortMax% Then
        m_clsCarrierData(intPortNum%).Set_CarrierIDReadError = blnErr
        
        ' キャリアID読取異常イベント報告
        If blnErr Then
            Call g_clsEventCtrl.HostEvent_CarrierIDReadFail(intPortNum%)
        End If
    End If

End Sub

Public Function IsDoubleCrossSlot(ByVal intPortNum As Integer) As Boolean

    IsDoubleCrossSlot = m_clsCarrierData(intPortNum%).IsDoubleCrossSlot

End Function

Public Sub CreateWaferObject_ForRemote(ByVal intPortNum As Integer, _
                                       ByVal pLotID As StringListClass, _
                                       ByVal pWaferID As StringListClass)

    Dim Lp1                 As Integer
    Dim intCount            As Integer
    Dim intBatchNum         As Integer
    Dim intSlotBatchNum     As Integer
    Dim strLotID            As String
    Dim strSubstID          As String
    Dim strLocationID       As String

    ' LPキャリアの場合は、バッチデータに基板情報を格納する
    If g_typSystemParam.typLoadPort(intPortNum%).intPortKind <> CInt(E_PortKind.LoadPort) Then
        Exit Sub
    End If
    
    intCount% = pWaferID.Count
    For Lp1% = 1 To intCount%
        ' <LOTID>
        strLotID$ = pLotID.Strings(Lp1% - 1)
        m_clsCarrierData(intPortNum%).SlotLotID(Lp1%) = strLotID$
        
        ' <SubstID>
        strSubstID$ = pWaferID.Strings(Lp1% - 1)
        m_clsCarrierData(intPortNum%).SlotWaferID(Lp1%) = strSubstID$
        
        strLocationID$ = ""
        If strSubstID$ <> "" Then
            If Get_CarrierSlotMap(intPortNum%, Lp1%) >= E_SlotMap.CorrectlyOccupied Then
                
                intBatchNum% = m_clsCarrierData(intPortNum%).Get_SlotBatchNumber(Lp1%)
                If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
                    g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstLotID$ = strLotID$
                    g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstGlass.strSubstLotID$ = strLotID$
                    g_typBatData(intBatchNum%).typWafer(Lp1%).strWaferID$ = strSubstID$                 ' WaferID とFrameIDは共通のSubstID
                    g_typBatData(intBatchNum%).typWafer(Lp1%).strFrameID$ = strSubstID$                 ' WaferID とFrameIDは共通のSubstID
                    g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstID$ = strSubstID$
                    g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstLocSubstID = strSubstID$
                    
                    strLocationID$ = Get_PortCarrierID(intPortNum%) & Format$(Lp1%, "00")
                    g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstLocID$ = strLocationID$
                    g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstSubstLocID$ = strLocationID$
                
                    Call Create_WaferObject(strLocationID$, strSubstID$, intBatchNum%, Lp1%)
                    
                    ' Ins. 2015/12/10 by Y.Tanabe ***>
                    g_clsStatusCtrl.SetSVID_CarrierSlotWaferIDList(intPortNum%, Lp1%) = strSubstID$
                    ' <***
                    ' allen 20190730 GUI CJID -> LOTID Remote
                    frmMonitorMain.lblLotID(intPortNum).Caption = strLotID
                    ' allen -------------------------------------
                End If
            End If
        End If
    Next Lp1%

End Sub

Public Sub CreateWaferObject_ForLocal(ByVal intPortNum As Integer)

    Dim Lp1                 As Integer
    Dim intCount            As Integer
    Dim intBatchNum         As Integer
    Dim intSlotBatchNum     As Integer
    Dim strLotID            As String
    Dim strWaferID          As String
    Dim strLocationID       As String
    Dim strCarrierID        As String

    ' LPキャリアの場合は、バッチデータに基板情報を格納する
    If g_typSystemParam.typLoadPort(intPortNum%).intPortKind <> CInt(E_PortKind.LoadPort) Then
        Exit Sub
    End If
    
    strLotID$ = ""
    strCarrierID$ = Get_PortCarrierID(intPortNum%)
    
    For Lp1% = 1 To m_intLDWorkMax%
    
        strWaferID$ = strCarrierID$ & "." & Format$(Lp1%, "00")
        strLocationID$ = strCarrierID$ & Format$(Lp1%, "00")
    
        If Get_CarrierSlotMap(intPortNum%, Lp1%) >= E_SlotMap.CorrectlyOccupied Then
            intBatchNum% = m_clsCarrierData(intPortNum%).Get_SlotBatchNumber(Lp1%)
            If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
                g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstLotID$ = strLotID$
                g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstGlass.strSubstLotID$ = strLotID$
                g_typBatData(intBatchNum%).typWafer(Lp1%).strWaferID$ = strWaferID$
                g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstID$ = strWaferID$
                g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstLocSubstID = strWaferID$
                
                strLocationID$ = Get_PortCarrierID(intPortNum%) & Format$(Lp1%, "00")
                g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstLocID$ = strLocationID$
                g_typBatData(intBatchNum%).typWafer(Lp1%).typSubstWafer.strSubstSubstLocID$ = strLocationID$
            
                Call Create_WaferObject(strLocationID$, strWaferID$, intBatchNum%, Lp1%)
                ' allen 20190730 GUI CJID -> LOTID Local
                frmMonitorMain.lblLotID(intPortNum).Caption = strLotID
                ' allen -------------------------------------
            End If
        End If
    
    Next Lp1%

End Sub
' <***
