VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CarrierDataControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：キャリアデータ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：CarrierDataControl.cls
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

' ポジションステータス
Private Enum E_PositionState
    NoCarrier = 0                   ' 0:キャリアなし
    CarrierMappingComp              ' 1:未処理(マッピング完了)
    CarrierProcessing               ' 2:処理中
    CarrierProcessEnd               ' 3:処理完了
    CarrierExist = 5                ' 5:キャリアあり(マッピング未完了)
    MapWaiting                      ' 6:処理待ち
End Enum

' ポートステータス信号
Private Enum E_PortStatus
    MoveInReq = &H1                 ' 搬入要求
    MoveInComp = &H2                ' 搬入完了
    MoveOutReq = &H4                ' 搬出要求
    MoveOutComp = &H8               ' 搬出完了
    MappingResOK = &H10             ' マッピング結果OK
    MappingResNG = &H20             ' マッピング結果NG
    CarrCancel = &H400              ' キャリアキャンセル中
    MappingStart = &H800            ' マッピング中
End Enum

Private Enum E_PortStatus2
    Reserved = &H1                  ' ポート予約
    OHTArrive = &H2                 ' OHT到着(ロードポート上空)
    Clamp = &H4                     ' キャリアクランプ中
    OpenerDoorOpen = &H8            ' オープナードア開
    RFIDReadReq = &H10              ' RFID読み取り要求
    CarrierDock = &H20              ' キャリアドック(FIMS位置停止)
    AccessViolation_LD = &H40       ' アクセスモード違反(搬入時)
    AccessViolation_ULD = &H80      ' アクセスモード違反(搬出時)
    CarrierTransferFail = &H100     ' キャリア搬送失敗
    CarrierAccessErr = &H200        ' キャリアアクセス異常
    '
    TP1_Err = &H800                 ' TP1 ﾀｲﾑｱｳﾄ発生
    TP2_Err = &H1000                ' TP2 ﾀｲﾑｱｳﾄ発生
    TP3_Err = &H2000                ' TP3 ﾀｲﾑｱｳﾄ発生
    TP4_Err = &H4000                ' TP4 ﾀｲﾑｱｳﾄ発生
    TP5_Err = &H8000                ' TP5 ﾀｲﾑｱｳﾄ発生
End Enum

Public Enum E_CarrierType
    Foup = 0
    Cassette
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_ePortNum                          As E_PortNum
Private m_intWorkMaxCount                   As Integer
Private m_intPortBitStatus(0 To 1)          As Integer
Private m_intPortBitStatus2(0 To 1)         As Integer
Private m_strCarrierID                      As String
Private m_strLocationID                     As String
Private m_intPortKind                       As Integer

Private m_eRFIDState(0 To 1)                As E_RFIDState
Private m_eClampState(0 To 1)               As E_ClampState
Private m_ePortTransferState(0 To 1)        As E_LP_TransferState
Private m_eDockState(0 To 1)                As E_DockState
Private m_ePortServiceState(0 To 1)         As E_LP_Service
Private m_eOpenerState(0 To 1)              As E_OpenerState
Private m_eAccessModeState(0 To 1)          As E_AccessModeState
Private m_eCarrierAssociationState(0 To 1)  As E_CarrierAssociation
Private m_ePortReserveState(0 To 1)         As E_PortReserveState
Private m_eCarrierIDStatus(0 To 1)          As E_CarrierIDStatus
Private m_eSlotMapState(0 To 1)             As E_SlotMapState
Private m_eCarrierAccessState(0 To 1)       As E_CarrierAccessState
Private m_blnCarrierExists(0 To 1)          As Boolean

Private m_strStatusName(0 To 1)             As String           ' ステータス名称
Private m_intNameType                       As Integer          ' ポジション名称表記(0:英語,1:日本語)
Private m_intPosStatus(0 To 1)              As Integer          ' ポジションステータス
Private m_intCover(0 To 1)                  As Integer          ' カバー状態
Private m_intCarrierKind(0 To 1)            As Integer          ' キャリア種別
Private m_intBatchNumber(0 To 1)            As Integer          ' バッチ番号
Private m_clsSlotPosition()                 As SlotDataControl
Private m_eReason                           As E_Reason         ' SlotMapNotReadからWaitingForHostへ遷移した理由
Private m_blnCarrierIDReadErr               As Boolean

' キャリア状態を初期状態に設定する
Public Sub InitCarrierData(ByVal intPortNum As Integer, _
                           ByVal intWorkMax As Integer, _
                           ByVal intPortKind As Integer)
    Dim Lp1         As Integer
    
    ' ポート番号を設定する
    m_ePortNum = intPortNum
    m_intPortKind% = intPortKind%
    
    ' 基板最大枚数を設定する
    m_intWorkMaxCount% = intWorkMax%
    
    ReDim m_clsSlotPosition(1 To intWorkMax%) As SlotDataControl
    For Lp1% = 1 To intWorkMax%
        Set m_clsSlotPosition(Lp1%) = New SlotDataControl
        Call m_clsSlotPosition(Lp1%).InitSlotData(intPortNum%, Lp1%, intPortKind%)
    Next Lp1%

    ' ステータスに初期状態を設定する
    For Lp1% = 0 To 1
        m_eRFIDState(Lp1%) = E_RFIDState.Unuse
        m_eClampState(Lp1%) = E_ClampState.Unclamp
        m_ePortTransferState(Lp1%) = E_LP_TransferState.NoState
        m_eDockState(Lp1%) = E_DockState.NoState
        m_ePortServiceState(Lp1%) = E_LP_Service.NoState
        m_eCarrierIDStatus(Lp1%) = E_CarrierIDStatus.NoState
        m_eOpenerState(Lp1%) = E_OpenerState.DoorClose
        m_eSlotMapState(Lp1%) = E_SlotMapState.NoState
        m_eCarrierAccessState(Lp1%) = E_CarrierAccessState.NoState
        m_eAccessModeState(Lp1%) = E_AccessModeState.NoState
        m_eCarrierAssociationState(Lp1%) = E_CarrierAssociation.NoState
        m_ePortReserveState(Lp1%) = E_PortReserveState.NoState
    Next Lp1%
    
    ' Ins. 2015/10/20 by Y.Tanabe ***>
    ' 起動時の設定を行う
    Me.CarrierAssociationState = E_CarrierAssociation.NotAssociated
    Me.PortReserveState = E_PortReserveState.NotReserved
    ' <***
    
    If IsHostSupport() Then
        g_clsStatusCtrl.SetSVID_PortRFIDUseState(m_ePortNum) = E_RFIDState.Unuse
        g_clsStatusCtrl.SetSVID_PortClampState(m_ePortNum) = E_ClampState.Unclamp
        g_clsStatusCtrl.SetSVID_PortTransferState(m_ePortNum) = E_LP_TransferState.NoState
        g_clsStatusCtrl.SetSVID_CarrierOpenStatus(m_ePortNum) = E_OpenerState.DoorClose
        g_clsStatusCtrl.SetSVID_PortID(m_ePortNum) = m_ePortNum
    End If

End Sub

Private Sub Class_Terminate()

    Dim Lp1         As Integer
    
    For Lp1% = 1 To m_intWorkMaxCount%
        Set m_clsSlotPosition(Lp1%) = Nothing
    Next Lp1%
    
    Erase m_clsSlotPosition
    
End Sub

' ロードポートのポジションデータを設定する
Public Sub SetPositionData(ByRef intBCDData() As Integer)

    m_intPosStatus(E_PosState.eOld) = m_intPosStatus(E_PosState.eNew)
    m_intCover(E_PosState.eOld) = m_intCover(E_PosState.eNew)
    m_intCarrierKind(E_PosState.eOld) = m_intCarrierKind(E_PosState.eNew)
    m_intBatchNumber(E_PosState.eOld) = m_intBatchNumber(E_PosState.eNew)

    m_intPosStatus(E_PosState.eNew) = intBCDData(E_LoadPortDataItem.Status)
    m_intCover(E_PosState.eNew) = intBCDData(E_LoadPortDataItem.Cover)
    m_intCarrierKind(E_PosState.eNew) = intBCDData(E_LoadPortDataItem.Kind)
    m_intBatchNumber(E_PosState.eNew) = intBCDData(E_LoadPortDataItem.BatchNo)
    
End Sub

' ロードポートのスロットポジションデータを設定する
Public Sub SetSlotPositionData(ByVal intSlotNum As Integer, ByRef intBCDData() As Integer)
    
    Call m_clsSlotPosition(intSlotNum).SetPositioData(intBCDData())

End Sub

' ポジションステータスを取得する
Public Property Get PosStatus(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    PosStatus = m_intPosStatus(ePosState)
    
End Property

' カバー状態を取得する
Public Property Get CoverStatus(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    CoverStatus = m_intCover(ePosState)
    
End Property

' キャリア種別を取得する
Public Property Get CarrierKind(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    CarrierKind = m_intCarrierKind(ePosState)
    
End Property

' バッチ番号を取得する
Public Property Get BatchNumber(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    BatchNumber% = m_intBatchNumber(ePosState)
    
End Property

' ステータス名称を取得する
Public Property Get StatusName() As String
    
    Dim lngProcessStatus    As Long
    
    lngProcessStatus& = CLng(Me.PosStatus)

    If lngProcessStatus& > 0 Then
        m_strStatusName(m_intNameType%) = "--" & Format$(lngProcessStatus&, "000") & "--"
    Else
        m_strStatusName(m_intNameType%) = "----"
    End If
    
    Select Case lngProcessStatus&
    Case E_LoadPortStatus.NoCarrier
        m_strStatusName(0) = "No Carrier"
        m_strStatusName(1) = "ｷｬﾘｱ無"
        
    Case E_LoadPortStatus.MappingOK
        m_strStatusName(0) = "Mapping ok"
        m_strStatusName(1) = "未処理"

    Case E_LoadPortStatus.Processing
        m_strStatusName(0) = "Processing"
        m_strStatusName(1) = "処理中"
        
    Case E_LoadPortStatus.ProcessEnd
        m_strStatusName(0) = "Process end"
        m_strStatusName(1) = "処理終了"
        
    Case E_LoadPortStatus.Existing
        m_strStatusName(0) = "Existing"
        m_strStatusName(1) = "ｷｬﾘｱ有"
        
    Case E_LoadPortStatus.MapWaiting
        m_strStatusName(0) = "Map Waiting"
        m_strStatusName(1) = "処理待ち"
    
    End Select

    StatusName$ = m_strStatusName(m_intNameType%)

End Property

' ステータス背景色を取得する
Public Property Get StatusBackColor() As Long
    
    Dim lngBackColor        As Long
    Dim lngProcessStatus    As Long
    
    lngProcessStatus = CLng(Me.PosStatus)
    lngBackColor& = vbWhite
    
    Select Case lngProcessStatus&
    Case E_LoadPortStatus.NoCarrier:    lngBackColor& = vbWhite
    Case E_LoadPortStatus.MappingOK:    lngBackColor& = vbYellow
    Case E_LoadPortStatus.Processing:   lngBackColor& = vbGreen
    Case E_LoadPortStatus.ProcessEnd:   lngBackColor& = vbCyan
    Case E_LoadPortStatus.Existing:     lngBackColor& = vbWhite
    Case E_LoadPortStatus.MapWaiting:   lngBackColor& = &H80FF&
    End Select
    
    StatusBackColor = lngBackColor&
    
End Property

' ポートステータスを設定する
Public Property Let Set_PortBitStatus(ByVal intValue As Integer)

    m_intPortBitStatus(eOld) = m_intPortBitStatus(eNew)
    m_intPortBitStatus(eNew) = intValue%

End Property

' キャリア搬入可信号状態
Public Property Get MIR(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    MIR = (m_intPortBitStatus(ePosState) And CInt(E_PortStatus.MoveInReq))
    
End Property

' キャリア搬入完了信号状態
Public Property Get MIC(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    MIC = (m_intPortBitStatus(ePosState) And CInt(E_PortStatus.MoveInComp))
    
End Property

' キャリア搬出可信号状態
Public Property Get MOR(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    MOR = (m_intPortBitStatus(ePosState) And CInt(E_PortStatus.MoveOutReq))

End Property

' キャリア搬出完了信号状態
Public Property Get MOC(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    MOC = (m_intPortBitStatus(ePosState) And CInt(E_PortStatus.MoveOutComp))
    
End Property

' Mapping OK 状態
Public Property Get MappingOK(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    MappingOK = (m_intPortBitStatus(ePosState) And CInt(E_PortStatus.MappingResOK))
    
End Property

' Mappping NG 状態
Public Property Get MappingNG(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    MappingNG = (m_intPortBitStatus(ePosState) And CInt(E_PortStatus.MappingResNG))
    
End Property

' キャリアキャンセル中 状態
Public Property Get CarrierCancel(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    CarrierCancel = (m_intPortBitStatus(ePosState) And CInt(E_PortStatus.CarrCancel))
    
End Property

' マッピング中 状態
Public Property Get Mapping(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    Mapping = (m_intPortBitStatus(ePosState) And CInt(E_PortStatus.MappingStart))
    
End Property

' ポートステータス２を設定する
Public Property Let Set_PortBitStatus2(ByVal intValue As Integer)
    Dim blnStatus       As Boolean

    m_intPortBitStatus2%(eOld) = m_intPortBitStatus2%(eNew)
    m_intPortBitStatus2%(eNew) = intValue%

    ' ポート予約状態を設定する
    blnStatus = (intValue% And CInt(E_PortStatus2.Reserved))
    If blnStatus Then
        Me.PortReserveState = E_PortReserveState.Reserved
    Else
        Me.PortReserveState = E_PortReserveState.NotReserved
    End If

    ' キャリアクランプ状態を設定する
    blnStatus = (intValue% And CInt(E_PortStatus2.Clamp))
    If blnStatus Then
        Me.CarrierClampState = E_ClampState.Clamp
    Else
        Me.CarrierClampState = E_ClampState.Unclamp
    End If

    ' オープナードア状態を設定する
    blnStatus = (intValue% And CInt(E_PortStatus2.OpenerDoorOpen))
    If blnStatus Then
        Me.OpenerDoorState = E_OpenerState.DoorOpen
    Else
        Me.OpenerDoorState = E_OpenerState.DoorClose
    End If

    ' キャリアドック状態を設定する
    blnStatus = (intValue% And CInt(E_PortStatus2.CarrierDock))
    If Me.CarrierOn Then
        If blnStatus Then
            Me.CarrierDockState = E_DockState.Dock
        Else
            Me.CarrierDockState = E_DockState.Undock
        End If
    Else
        Me.CarrierDockState = E_DockState.NoState
    End If

End Property

' OHT到着状態を取得する
Public Property Get Get_OHTArrive() As Boolean

    Get_OHTArrive = (m_intPortBitStatus2(eNew) And CInt(E_PortStatus2.OHTArrive))
    
End Property

' RFIDの読み取り状態を取得する
Public Property Get Get_RFIDReadReq() As Boolean

    Get_RFIDReadReq = (m_intPortBitStatus2(eNew) And CInt(E_PortStatus2.RFIDReadReq))
    
End Property

' キャリア移載失敗
Public Property Get CarrierTransFail(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    CarrierTransFail = (m_intPortBitStatus2(ePosState) And CInt(E_PortStatus2.CarrierTransferFail))
    
End Property

' キャリアアクセス異常
Public Property Get CarrierAccessError(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    CarrierAccessError = (m_intPortBitStatus2(ePosState) And CInt(E_PortStatus2.CarrierAccessErr))
    
End Property

' Ins. 2015/10/09 by Y.Tanabe ***>
' RFID使用可能/不可
Public Property Get CarrierIDReaderAvailable(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

'    CarrierIDReaderAvailable = (m_intPortBitStatus2(ePosState) And CInt(E_PortStatus2.RFIDReaderAvailable))
    
End Property
' <***

' RFID使用/未使用状態
Public Property Get Get_RFIDState() As E_RFIDState

    Get_RFIDState = m_eRFIDState(eNew)
    
End Property

Public Property Let Set_RFIDState(ByVal eValue As E_RFIDState)

    m_eRFIDState(eOld) = m_eRFIDState(eNew)
    m_eRFIDState(eNew) = eValue
    
    If m_eRFIDState(eNew) = m_eRFIDState(eOld) Then
        ' 変化なし
        Exit Property
    End If
    
    If Not IsHostSupport() Then
        Exit Property
    End If
    
    Select Case m_eRFIDState(eNew)
    ' RFID 未使用状態へ移行
    Case E_RFIDState.Unuse
        g_clsStatusCtrl.SetSVID_PortRFIDUseState(m_ePortNum) = E_RFIDState.Unuse
        Call g_clsEventCtrl.HostEvent_RFIDUnuse(m_ePortNum)
            
    ' RFID 使用状態へ移行
    Case E_RFIDState.Use
        g_clsStatusCtrl.SetSVID_PortRFIDUseState(m_ePortNum) = E_RFIDState.Use
        Call g_clsEventCtrl.HostEvent_RFIDUse(m_ePortNum)
    
    End Select

End Property

' キャリアクランプ状態
Public Property Get CarrierClampState() As E_ClampState

    CarrierClampState = m_eClampState(eNew)
    
End Property

' キャリアクランプ状態の変化
Public Property Let CarrierClampState(ByVal eState As E_ClampState)

    m_eClampState(eOld) = m_eClampState(eNew)
    m_eClampState(eNew) = eState
    
    If m_eClampState(eNew) = m_eClampState(eOld) Then
        ' 変化なし
        Exit Property
    End If
    
    If Not IsHostSupport() Then
        Exit Property
    End If
    
    Select Case m_eClampState(eNew)
    ' クランプ
    Case E_ClampState.Clamp
        g_clsStatusCtrl.SetSVID_PortClampState(m_ePortNum) = E_ClampState.Clamp
        Call g_clsEventCtrl.HostEvent_LoadPortClamp(m_ePortNum)
    
    ' アンクランプ
    Case E_ClampState.Unclamp
        g_clsStatusCtrl.SetSVID_PortClampState(m_ePortNum) = E_ClampState.Unclamp
        Call g_clsEventCtrl.HostEvent_LoadPortUnclamp(m_ePortNum)
    End Select
    
End Property

' キャリアドック状態
Public Property Get Get_CarrierDockState() As E_DockState

    Get_CarrierDockState = m_eDockState(eNew)
    
End Property

Public Property Let CarrierDockState(ByVal eState As E_DockState)

    Dim intPortMax      As Integer
    Dim intPortNum      As Integer

    m_eDockState(eOld) = m_eDockState(eNew)
    m_eDockState(eNew) = eState

    If m_eDockState(eNew) = m_eDockState(eOld) Then
    
        ' 強制的にキャリアデータを削除した時、ロケーションIDが残ったままになるので、初期化する
        If Me.CarrierOff Then
            If m_eDockState(eNew) = E_DockState.NoState Then
                If m_strLocationID$ <> "" Then
                    m_strLocationID$ = ""
                End If
            End If
        End If
        
        ' 変化なし
        Exit Property
    End If
        
    If Not IsHostSupport() Then
        Exit Property
    End If
            
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    intPortNum% = g_typSystemParam.typLoadPort(m_ePortNum).intHostPortID%
    
    ' SVID
    g_clsStatusCtrl.SetSVID_CarrierDockStatus(m_ePortNum) = m_eDockState(eNew)
    
    ' イベント報告判定
    Select Case m_eDockState(eOld)
    ' 状態なし
    Case E_DockState.NoState
        If m_eDockState(eNew) = E_DockState.Undock Then
            m_strLocationID$ = "LP" & CStr(intPortNum%) & "_Clamped"    ' Infineon仕様 (LPx_Clamped)
        
            ' SVID:ロケーションID
            g_clsStatusCtrl.SetSVID_LocationID(m_ePortNum) = m_strLocationID$
            g_clsStatusCtrl.SetSVID_LocationID(intPortMax% + m_ePortNum) = ""
            Call g_clsStatusCtrl.SetSVID_CarrierLocMatrix(m_ePortNum, intPortMax%, m_strLocationID$, m_strCarrierID$, Me.CarrierOn, False)
                                                          
        ElseIf m_eDockState(eNew) = E_DockState.Dock Then
            m_strLocationID$ = "LP" & CStr(intPortNum%) & "_Docked"     ' Infineon仕様 (LPx_Docked)
            ' SVID:ロケーションID
            g_clsStatusCtrl.SetSVID_LocationID(m_ePortNum) = ""
            g_clsStatusCtrl.SetSVID_LocationID(intPortMax% + m_ePortNum) = m_strLocationID$
            Call g_clsStatusCtrl.SetSVID_CarrierLocMatrix(m_ePortNum, intPortMax%, m_strLocationID$, m_strCarrierID$, Me.CarrierOn, True)
        
        End If
    
    ' Undock状態
    Case E_DockState.Undock
        If m_eDockState(eNew) = E_DockState.Dock Then
            
            m_strLocationID$ = "LP" & CStr(intPortNum%) & "_Docked"     ' Infineon仕様 (LPx_Docked)
            ' SVID:ロケーションID
            g_clsStatusCtrl.SetSVID_LocationID(m_ePortNum) = ""
            g_clsStatusCtrl.SetSVID_LocationID(intPortMax% + m_ePortNum) = m_strLocationID$
            Call g_clsStatusCtrl.SetSVID_CarrierLocMatrix(m_ePortNum, intPortMax%, m_strLocationID$, m_strCarrierID$, Me.CarrierOn, True)
            
            ' Dockイベント報告
            Call g_clsEventCtrl.HostEvent_CarrierDocked(m_ePortNum)
            ' ロケーション変更イベント報告
            Call g_clsEventCtrl.HostEvent_CarrierLocationChanged_FIMS(m_ePortNum)
            
        ElseIf m_eDockState(eNew) = E_DockState.NoState Then
            m_strLocationID$ = ""
        
            ' SVID:ロケーションID
            g_clsStatusCtrl.SetSVID_LocationID(m_ePortNum) = ""
            g_clsStatusCtrl.SetSVID_LocationID(intPortMax% + m_ePortNum) = ""
            Call g_clsStatusCtrl.SetSVID_CarrierLocMatrix(m_ePortNum, intPortMax%, m_strLocationID$, m_strCarrierID$, Me.CarrierOn, False)
        End If
        
    ' Dock状態
    Case E_DockState.Dock
        If m_eDockState(eNew) = E_DockState.Undock Then
            
            m_strLocationID$ = "LP" & CStr(intPortNum%) & "_Clamped"    ' Infineon仕様 (LPx_Clamped)
            ' SVID:ロケーションID
            g_clsStatusCtrl.SetSVID_LocationID(m_ePortNum) = m_strLocationID$
            g_clsStatusCtrl.SetSVID_LocationID(intPortMax% + m_ePortNum) = ""
            Call g_clsStatusCtrl.SetSVID_CarrierLocMatrix(m_ePortNum, intPortMax%, m_strLocationID$, m_strCarrierID$, Me.CarrierOn, False)
                                                            
            ' Undockイベント報告
            Call g_clsEventCtrl.HostEvent_CarrierUndocked(m_ePortNum)
            ' ロケーション変更イベント報告
            Call g_clsEventCtrl.HostEvent_CarrierLocationChanged_LP(m_ePortNum)
        End If
    
    End Select
    
End Property

' キャリアOn状態を取得する
Public Property Get CarrierOn(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    CarrierOn = (m_intPosStatus(ePosState) <> CInt(E_PositionState.NoCarrier))

End Property

' キャリアOff状態を取得する
Public Property Get CarrierOff(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    CarrierOff = (m_intPosStatus(ePosState) = CInt(E_PositionState.NoCarrier))
    
End Property

' キャリアの変化チェック
Public Sub Check_CarrierData()

    Dim intCOSM     As Integer      ' キャリアオブジェクト状態遷移番号(#01,#21)
    Dim Lp1         As Integer
    Dim intBatchNum As Integer
    Dim eSubstProcState As E_SubstProcState

    If Not IsHostSupport() Then
        Exit Sub
    End If
    
    ' CarrierOff→CarrierOn
    If Me.CarrierOff(eOld) Then
        If Me.CarrierOn(eNew) Then
            ' イベント報告
            Call g_clsEventCtrl.HostEvent_MaterialReceived(m_ePortNum)
        End If
    End If

    ' CarrierOn
    If Me.CarrierOn(eOld) Then
        If Me.CarrierOff(eNew) Then
            ' イベント報告
            Call DisposeCarrierObject
            Call g_clsEventCtrl.HostEvent_MaterialRemoved(m_ePortNum)
        End If
    End If
    
    ' キャリアアクセス開始判定
    If fncGetProStart(m_ePortNum) Then
        If Me.CarrierAccessState = E_CarrierAccessState.NotAccessed Then
            Me.CarrierAccessState = E_CarrierAccessState.InAccess
        End If
    End If
    
    ' ロードポート状態搬送状態の変化
    Call Check_LoadPortTransferState
    
    ' E84異常の変化を監視する
    Call Check_E84Alarm

End Sub

' ロードポート搬送状態
Public Property Get Get_PortTransferState() As E_LP_TransferState

    Get_PortTransferState = m_ePortTransferState(eNew)
    
End Property

' ロードポート状態搬送状態の変化
Private Sub Check_LoadPortTransferState()

    Dim intLPTSM        As Integer      ' ロートポート受け渡し状態遷移番号

    m_ePortServiceState(eOld) = m_ePortServiceState(eNew)
    
    Select Case m_ePortServiceState(eOld)
    Case E_LP_Service.NoState
        ' InService/OutOfServiceの切り替え機能がないので、デフォルトでInServeiceとする
        m_ePortServiceState(eNew) = E_LP_Service.InService_NoState
        
    Case E_LP_Service.OutOfService
        ' InService/OutOfService切り替え機能がないので、処理なし
    
    Case E_LP_Service.InService_NoState
        If Me.CarrierOff And Me.MIR Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferReady
            
        ElseIf Me.CarrierOn And Me.MOR Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferReady
        
        Else
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
        End If
            
    Case E_LP_Service.TransferBlocked
        If Me.Get_OHTArrive Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
        
        ElseIf Me.CarrierTransFail Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferReady
                
        ElseIf Me.CarrierOff And Me.MIR Then
            m_ePortServiceState(eNew) = E_LP_Service.ReadyToLoad
        
        ElseIf Me.CarrierOn And Me.MOR Then
            m_ePortServiceState(eNew) = E_LP_Service.ReadyToUnload
        End If
    
    Case E_LP_Service.TransferReady
        If Me.CarrierTransFail Then
            If Me.CarrierOff Then
                m_ePortServiceState(eNew) = E_LP_Service.ReadyToLoad
                
            Else
                m_ePortServiceState(eNew) = E_LP_Service.ReadyToUnload
            
            End If
        Else
            If Me.Get_OHTArrive Then
                m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
            
            ElseIf Me.CarrierOff And Me.MIR Then
                m_ePortServiceState(eNew) = E_LP_Service.ReadyToLoad
    
            ElseIf Me.CarrierOn And Me.MOR Then
                m_ePortServiceState(eNew) = E_LP_Service.ReadyToUnload
    
            ElseIf Me.CarrierOff And (Not Me.MIR) And (Not Me.MOR) And (Not Me.MOC) Then
                m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
    
            ElseIf Me.CarrierOn Then
                m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
            End If
        End If
    
    Case E_LP_Service.ReadyToLoad
        ' OHTからの搬送が始まった
        If Me.Get_OHTArrive Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
        
        ElseIf Me.CarrierTransFail Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
        
        ElseIf Me.CarrierOff And (Not Me.MIR) Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
            
        ElseIf Me.CarrierOn Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
        End If
    
    Case E_LP_Service.ReadyToUnload
        If Me.Get_OHTArrive Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
        
        ElseIf Me.CarrierTransFail Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
        
        ElseIf Me.CarrierOff Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
        
        ElseIf Me.CarrierOn And (Not Me.MOR) Then
            m_ePortServiceState(eNew) = E_LP_Service.TransferBlocked
            
        End If
    
    End Select
    
    ' 状態変化チェック
    If m_ePortServiceState(eOld) = m_ePortServiceState(eNew) Then
        ' 変化なし
        Exit Sub
    End If
        
    ' 状態遷移番号を生成する
    Select Case m_ePortServiceState(eOld)
    ' 状態なし
    Case E_LP_Service.NoState
        Select Case m_ePortServiceState(eNew)
        Case E_LP_Service.OutOfService
            m_ePortTransferState(eNew) = E_LP_TransferState.OutOfService
            intLPTSM% = 1   ' LPTSM#01:NoState⇒OutOfService
         
        Case E_LP_Service.InService_NoState
            m_ePortTransferState(eNew) = E_LP_TransferState.NoState
            intLPTSM% = 2   ' LPTSM#01:NoState⇒InService
        End Select
    
    ' OUT OF SERVICE
    Case E_LP_Service.OutOfService
        Select Case m_ePortServiceState(eNew)
        Case E_LP_Service.InService_NoState
            m_ePortTransferState(eNew) = E_LP_TransferState.OutOfService
            intLPTSM% = 3   ' LPTSM#02:OutOfService⇒InService
        End Select
    
    Case E_LP_Service.TransferBlocked
        Select Case m_ePortServiceState(eNew)
        Case E_LP_Service.OutOfService
            m_ePortTransferState(eNew) = E_LP_TransferState.OutOfService
            intLPTSM% = 4   ' LPTSM#03:InService⇒OutOfService
            
        Case E_LP_Service.ReadyToLoad
            m_ePortTransferState(eNew) = E_LP_TransferState.ReadyToLoad
            intLPTSM% = 11   ' LPTSM#08:TransferBlocked⇒ReadyToLoad
            
        Case E_LP_Service.ReadyToUnload
            m_ePortTransferState(eNew) = E_LP_TransferState.ReadyToUnload
            intLPTSM% = 12   ' LPTSM#9:TransferBlocked⇒ReadyToUnload
        
        Case E_LP_Service.TransferReady
            m_ePortTransferState(eNew) = E_LP_TransferState.TransferBlocked
            intLPTSM% = 13  ' LPTSM#10:TransferBlocked⇒TransferReady
        End Select
    
    Case E_LP_Service.InService_NoState
        Select Case m_ePortServiceState(eNew)
        Case E_LP_Service.OutOfService
            m_ePortTransferState(eNew) = E_LP_TransferState.OutOfService
            intLPTSM% = 4   ' LPTSM#03:InService⇒OutOfService
            
        Case E_LP_Service.TransferReady
            m_ePortTransferState(eNew) = E_LP_TransferState.TransferBlocked
            intLPTSM% = 5   ' LPTSM#04:InService⇒TransferReady
                        
        Case E_LP_Service.TransferBlocked
            m_ePortTransferState(eNew) = E_LP_TransferState.TransferBlocked
            intLPTSM% = 6   ' LPTSM#04:InService⇒TransferBlocked
        End Select
    
    Case E_LP_Service.TransferReady
        Select Case m_ePortServiceState(eNew)
        Case E_LP_Service.OutOfService
            m_ePortTransferState(eNew) = E_LP_TransferState.OutOfService
            intLPTSM% = 4   ' LPTSM#03:InService⇒OutOfService
            
        Case E_LP_Service.ReadyToLoad
            m_ePortTransferState(eNew) = E_LP_TransferState.ReadyToLoad
            intLPTSM% = 7   ' LPTSM#05:TransferReady⇒ReadyToLoad
        
        Case E_LP_Service.ReadyToUnload
            m_ePortTransferState(eNew) = E_LP_TransferState.ReadyToUnload
            intLPTSM% = 8   ' LPTSM#05:TransferReady⇒ReadyToUnload
        
        End Select
    
    Case E_LP_Service.ReadyToLoad
        Select Case m_ePortServiceState(eNew)
        Case E_LP_Service.OutOfService
            m_ePortTransferState(eNew) = E_LP_TransferState.OutOfService
            intLPTSM% = 4   ' LPTSM#03:InService⇒OutOfService
            
        Case E_LP_Service.TransferBlocked
            m_ePortTransferState(eNew) = E_LP_TransferState.TransferBlocked
            intLPTSM% = 9   ' LPTSM#06:ReadyToLoad⇒TransferBlocked
        End Select
    
    
    Case E_LP_Service.ReadyToUnload
        Select Case m_ePortServiceState(eNew)
        Case E_LP_Service.OutOfService
            m_ePortTransferState(eNew) = E_LP_TransferState.OutOfService
            intLPTSM% = 4   ' LPTSM#03:InService⇒OutOfService
            
        Case E_LP_Service.TransferBlocked
            m_ePortTransferState(eNew) = E_LP_TransferState.TransferBlocked
            intLPTSM% = 10  ' LPTSM#07:ReadyToUnload⇒TransferBlocked
        End Select
        
    End Select
    
    If IsHostSupport() Then
        g_clsStatusCtrl.SetSVID_PortTransferState(m_ePortNum) = m_ePortTransferState(eNew)
        Call g_clsEventCtrl.HostEvent_LPTSM(intLPTSM%, m_ePortNum)
    End If
    
    m_ePortTransferState(eOld) = m_ePortTransferState(eNew)
    
End Sub

' キャリアオブジェクト生成
Public Sub CreateCarrierObject(ByVal eCarrierIDStatus As E_CarrierIDStatus, _
                               ByVal strCarrierID As String)

    Dim Lp1         As Integer

    Call Set_CarrierID(strCarrierID$)
    
    Me.CarrierAssociationState = E_CarrierAssociation.Associated
    ' イベント報告
    Call g_clsEventCtrl.HostEvent_COSM(1, m_ePortNum)
    Me.CarrierIDStatus = eCarrierIDStatus
    Me.SlotMapState = E_SlotMapState.SlotMap_NotRead
    Me.CarrierAccessState = E_CarrierAccessState.NotAccessed
    
    ' 全ての基板を不確定に設定する
    For Lp1% = 1 To m_intWorkMaxCount%
        m_clsSlotPosition(Lp1%).SlotMap = E_SlotMap.Undefined
    Next Lp1%

End Sub

Private Sub DisposeCarrierObject()

    Dim Lp1             As Integer
    Dim intSlotExist    As Integer
    Dim intBatchNum     As Integer
    Dim blnReport       As Boolean
        
    For Lp1% = 1 To m_intWorkMaxCount%
        
        ' 基板オブジェクトを開放する
        If m_clsSlotPosition(Lp1%).GetSlotMap(eOld) >= E_SlotMap.CorrectlyOccupied Then
            Select Case m_clsSlotPosition(Lp1%).GetSlotMap(eNew)
            Case E_SlotMap.eEmpty, E_SlotMap.NoState
                intBatchNum% = m_clsSlotPosition(Lp1%).BatchNumber(eOld)
                intSlotExist% = m_clsSlotPosition(Lp1%).ExistStatus(eOld)
                Select Case intSlotExist%
                Case E_SlotExistStatus.WaferGlassIn
                    Call Dispose_WaferObject(intBatchNum%, Lp1%)
                    Call Dispose_GlassObject(intBatchNum%, Lp1%)
                Case E_SlotExistStatus.WaferIn
                    Call Dispose_WaferObject(intBatchNum%, Lp1%)
                Case E_SlotExistStatus.GlassIn
                    Call Dispose_GlassObject(intBatchNum%, Lp1%)
                End Select
            End Select
        End If
        
        ' 基板を基板なしに設定する
        m_clsSlotPosition(Lp1%).SlotMap = E_SlotMap.NoState
        ' Ins. 2015/12/10 by Y.Tanabe ***>
        g_clsStatusCtrl.SetSVID_CarrierSlotWaferIDList(m_ePortNum, Lp1%) = ""
        g_clsStatusCtrl.SetSVID_CarrierSlotPPIDList(m_ePortNum, Lp1%) = ""
        g_clsStatusCtrl.SetSVID_CarrierSlotGlassIDList(m_ePortNum, Lp1%) = ""
        ' <***
    Next Lp1%
        
    blnReport = False
    If Me.CarrierIDStatus <> E_CarrierIDStatus.NoState Then
        blnReport = True
    End If
    Me.CarrierIDStatus = E_CarrierIDStatus.NoState
    Me.SlotMapState = E_SlotMapState.NoState
    Me.CarrierAccessState = E_CarrierAccessState.NoState

    If blnReport Then
        Call g_clsEventCtrl.HostEvent_COSM(21, m_ePortNum)    ' COSM#21:Carrier⇒NoState
    End If
        
    Call Set_CarrierID("")
    Me.CarrierAssociationState = E_CarrierAssociation.NotAssociated

End Sub

' キャリアID読み取り状態
Public Property Get CarrierIDStatus() As E_CarrierIDStatus

    CarrierIDStatus = m_eCarrierIDStatus(eNew)
    
End Property

Public Property Let CarrierIDStatus(ByVal eState As E_CarrierIDStatus)

    Dim intCOSM     As Integer      ' キャリアオブジェクト状態遷移番号(#02-#11)
    Dim Lp1         As Integer
    Dim intPortMax  As Integer

    m_eCarrierIDStatus(eOld) = m_eCarrierIDStatus(eNew)
    m_eCarrierIDStatus(eNew) = eState
        
    If m_eCarrierIDStatus(eOld) <> E_CarrierIDStatus.WaitingForHost Then
        If m_eCarrierIDStatus(eNew) = E_CarrierIDStatus.WaitingForHost Then
                intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
                m_strLocationID$ = "LP" & CStr(m_ePortNum)
                ' SVID:キャリアロケーションマトリックス
                Call g_clsStatusCtrl.SetSVID_CarrierLocMatrix(m_ePortNum, intPortMax%, m_strLocationID$, _
                                                              m_strCarrierID$, Me.CarrierOn, False)
        End If
    End If
    
    If m_eCarrierIDStatus(eOld) = m_eCarrierIDStatus(eNew) Then
        ' 変化なし
        Exit Property
    End If
    
    ' 状態遷移番号を生成する
    Select Case m_eCarrierIDStatus(eOld)
    ' 状態なし
    Case E_CarrierIDStatus.NoState
        Select Case m_eCarrierIDStatus(eNew)
        Case E_CarrierIDStatus.ID_NotRead
            intCOSM% = 2                            ' COSM#02:NoState⇒IDNotRead
        Case E_CarrierIDStatus.WaitingForHost
            intCOSM% = 3                            ' COSM#03:NoState⇒WaitingForHost
        Case E_CarrierIDStatus.ID_VerificationOK
            intCOSM% = 4                            ' COSM#04:NoState⇒IDVerificationOK
        Case E_CarrierIDStatus.ID_VerificationFailed
            intCOSM% = 5                            ' COSM#05:NoState⇒IDVerificationFailed
        End Select
    
    ' キャリアIDが読み取られていない状態
    Case E_CarrierIDStatus.ID_NotRead
        Select Case m_eCarrierIDStatus(eNew)
        Case E_CarrierIDStatus.ID_VerificationOK
            If Me.Get_RFIDState = E_RFIDState.Use Then
                intCOSM% = 6                        ' COSM#06:IDNotRead⇒IDVerificationOK
            Else
                intCOSM% = 11                       ' COSM#11:IDNotRead⇒IDVerificationOK
            End If
            
        Case E_CarrierIDStatus.WaitingForHost
            If Me.Get_RFIDState = E_RFIDState.Use Then
                intCOSM% = 7                        ' COSM#07:IDNotRead⇒WaitingForHost
            Else
                intCOSM% = 10                       ' COSM#10:IDNotRead⇒WaitingForHost
            End If
            
        End Select
        
    ' キャリアID読み取り中または照合中
    Case E_CarrierIDStatus.WaitingForHost
        Select Case m_eCarrierIDStatus(eNew)
        Case E_CarrierIDStatus.ID_VerificationOK
            intCOSM% = 8                            ' COSM#08:WaitingForHost⇒IDVerificationOK
        Case E_CarrierIDStatus.ID_VerificationFailed
            intCOSM% = 9                            ' COSM#09:WaitingForHost⇒IDVerificationFailed
        End Select
    
    ' キャリアID照合成功
    Case E_CarrierIDStatus.ID_VerificationOK
        ' 処理なし
        
    ' キャリアID照合失敗
    Case E_CarrierIDStatus.ID_VerificationFailed
        ' 処理なし
        
    End Select
    
    If IsHostSupport() Then
        ' イベント報告
        Call g_clsEventCtrl.HostEvent_COSM(intCOSM%, m_ePortNum)
    End If

End Property

' オープナー開閉状態
Public Property Get OpenerDoorState(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As E_OpenerState

    OpenerDoorState = m_eOpenerState(ePosState)

End Property

Public Property Let OpenerDoorState(Optional ByVal ePosState As E_PosState = E_PosState.eNew, ByVal eState As E_OpenerState)

    m_eOpenerState(eOld) = m_eOpenerState(eNew)
    m_eOpenerState(eNew) = eState

    If Not IsHostSupport() Then
        Exit Property
    End If
                    
    If (m_eOpenerState(eNew) = m_eOpenerState(eOld)) Then
        ' 変化なし
        Exit Property
    End If
    
    Select Case m_eOpenerState(eNew)
    ' オープナーのドア閉
    Case E_OpenerState.DoorClose
        If Me.CarrierAccessState = E_CarrierAccessState.InAccess Then
            If Me.CarrierAccessError(eNew) Then
                ' CJ Stop または CJ Abort受信後にキャリアを搬出した場合
                Me.CarrierAccessState = E_CarrierAccessState.CarrierStopped
            Else
                ' 通常処理で搬出した場合
                Me.CarrierAccessState = E_CarrierAccessState.CarrierComplete
            End If
        End If
    
        g_clsStatusCtrl.SetSVID_CarrierOpenStatus(m_ePortNum) = E_OpenerState.DoorClose
        Call g_clsEventCtrl.HostEvent_CarrierClosed(m_ePortNum)
    
    ' オープナーのドア開
    Case E_OpenerState.DoorOpen
        g_clsStatusCtrl.SetSVID_CarrierOpenStatus(m_ePortNum) = E_OpenerState.DoorOpen
        Call g_clsEventCtrl.HostEvent_CarrierOpened(m_ePortNum)
        
        ' Del. 2015/10/19 by Y.Tanabe ***>
        '' LP1,LP2の基板が処理せずに終了したかどうか判定する
        'If m_intPortKind% = CInt(E_PortKind.LoadPort) Then
        '
        '    intBatchNum% = Me.BatchNumber
        '    If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        '
        '        For Lp1% = 1 To m_intWorkMaxCount%
        '            ' Wafer
        '            eSubstProcState = Get_SubstProcState(intBatchNum%, Lp1%, 1)
        '            If eSubstProcState = E_SubstProcState.NeedsProcessing Then
        '                Call Set_SubstrateTransferState(intBatchNum%, Lp1%, 1, E_SubstProcState.Skipped)
        '            End If
        '
        '            ' Glass
        '            eSubstProcState = Get_SubstProcState(intBatchNum%, Lp1%, 2)
        '            If eSubstProcState = E_SubstProcState.NeedsProcessing Then
        '                Call Set_SubstrateTransferState(intBatchNum%, Lp1%, 2, E_SubstProcState.Skipped)
        '            End If
        '
        '        Next Lp1%
        '
        '    End If
        '
        'End If
        ' <***
    End Select
    
End Property

' スロットマップ状態
Public Property Get SlotMapState() As E_SlotMapState

    SlotMapState = m_eSlotMapState(eNew)
    
End Property

Public Property Let SlotMapState(ByVal eState As E_SlotMapState)

    Dim intCOSM             As Integer      ' キャリアオブジェクト状態遷移番号(#12-#16)
    Dim Lp1                 As Integer
    Dim intSlotBatchNum     As Integer
    Dim strData             As String
    Dim strSubstLoc         As String

    m_eSlotMapState(eOld) = m_eSlotMapState(eNew)
    m_eSlotMapState(eNew) = eState
                    
    If m_eSlotMapState(eNew) = m_eSlotMapState(eOld) Then
        ' 変化なし
        Exit Property
    End If
    
    If Not IsHostSupport() Then
        Exit Property
    End If
    
    ' 状態遷移番号を生成する
    Select Case m_eSlotMapState(eOld)
    ' 状態なし
    Case E_SlotMapState.NoState
        Select Case m_eSlotMapState(eNew)
        Case E_SlotMapState.SlotMap_NotRead:            intCOSM% = 12  ' COSM#12:NoState⇒SlotMapNotRead
        End Select
    
    ' スロットが読み取られていない状態
    Case E_SlotMapState.SlotMap_NotRead
        Select Case m_eSlotMapState(eNew)
        Case E_SlotMapState.SlotMap_VerificationOK:     intCOSM% = 13   ' COSM#13:SlotMapNotRead⇒SlotMapVerificationOK
        Case E_SlotMapState.WaitingForHost:             intCOSM% = 14   ' COSM#14:SlotMapNotRead⇒WaitingForHost
        End Select
    
    ' スロットマップ読み取り中または照合中
    Case E_SlotMapState.WaitingForHost
        Select Case m_eSlotMapState(eNew)
        Case E_SlotMapState.SlotMap_VerificationOK:     intCOSM% = 15   ' COSM#15:WaitingForHost⇒SlotMapVerificationOK
        Case E_SlotMapState.SlotMap_VerificationFailed: intCOSM% = 16   ' COSM#16:WaitingForHost⇒SlotMapVerificationFailed
        End Select
    
    ' スロットマップID照合が成功した状態
    Case E_SlotMapState.SlotMap_VerificationOK
         ' 処理なし
         
    ' スロットマップID照合が失敗した状態
    Case E_SlotMapState.SlotMap_VerificationFailed
        ' 処理なし
        
    End Select
    
    ' イベント報告
    Call g_clsEventCtrl.HostEvent_COSM(intCOSM%, m_ePortNum)
    
End Property

' キャリア処理中
Private Property Get IsProcessing(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    IsProcessing = (m_intPosStatus(ePosState) = CInt(E_PositionState.CarrierProcessing))
    
End Property

' キャリア処理終了
Private Property Get IsProcessEnd(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Boolean

    IsProcessEnd = (m_intPosStatus(ePosState) = CInt(E_PositionState.CarrierProcessEnd))
    
End Property

' キャリアアクセス状態
Public Property Get CarrierAccessState() As E_CarrierAccessState

    CarrierAccessState = m_eCarrierAccessState(eNew)

End Property

Public Property Let CarrierAccessState(ByVal eState As E_CarrierAccessState)

    Dim intCOSM     As Integer      ' キャリアオブジェクト状態遷移番号(#17-#20)
    
    m_eCarrierAccessState(eOld) = m_eCarrierAccessState(eNew)
    m_eCarrierAccessState(eNew) = eState

    If m_eCarrierAccessState(eNew) = m_eCarrierAccessState(eOld) Then
        ' 変化なし
        Exit Property
    End If
    
    If Not IsHostSupport() Then
        Exit Property
    End If
    
    ' 状態遷移番号を生成する
    Select Case m_eCarrierAccessState(eOld)
    ' キャリアなし
    Case E_CarrierAccessState.NoState
        Select Case m_eCarrierAccessState(eNew)
        Case E_CarrierAccessState.NotAccessed:      intCOSM% = 17   ' COSM#17:NoState⇒NotAccessed
        End Select

    ' キャリアへのアクセスが始まっていない状態
    Case E_CarrierAccessState.NotAccessed
        Select Case m_eCarrierAccessState(eNew)
        Case E_CarrierAccessState.InAccess:         intCOSM% = 18   ' COSM#18:NotAccessed⇒InAccess
        End Select
    
    ' キャリアへのアクセス中状態
    Case E_CarrierAccessState.InAccess
        Select Case m_eCarrierAccessState(eNew)
        Case E_CarrierAccessState.CarrierComplete:  intCOSM% = 19   ' COSM#19:InAccess⇒CarrierComplete
        Case E_CarrierAccessState.CarrierStopped:   intCOSM% = 20   ' COSM#20:InAccess⇒CarrierStopped
        End Select
    
    ' キャリアへのアクセス終了状態
    Case E_CarrierAccessState.CarrierComplete
        ' 処理なし
    
    ' キャリアへのアクセス異常状態
    Case E_CarrierAccessState.CarrierStopped
        ' 処理なし
        
    End Select
    
    ' イベント報告
    Call g_clsEventCtrl.HostEvent_COSM(intCOSM%, m_ePortNum)
    
End Property

' ポートアクセスモード状態
Public Property Get AccessModeState() As E_AccessModeState

    AccessModeState = m_eAccessModeState(eNew)
    
End Property

Public Property Let AccessModeState(ByVal eState As E_AccessModeState)

    Dim intAMSM     As Integer      ' アクセスモード状態遷移番号

    m_eAccessModeState(eOld) = m_eAccessModeState(eNew)
    m_eAccessModeState(eNew) = eState
    
    If Not IsHostSupport() Then
        Exit Property
    End If
    
    Select Case m_eAccessModeState(eOld)
    ' 状態なし
    Case E_AccessModeState.NoState
        If m_eAccessModeState(eNew) = E_AccessModeState.AccessModeManual Then
            intAMSM% = 1    ' 1:No State⇒MANUAL
        ElseIf m_eAccessModeState(eNew) = E_AccessModeState.AccessModeAuto Then
            intAMSM% = 2    ' 2:No State⇒AUTO
        End If
    
    ' MANUAL:手動搬送状態(OHTを使用できない状態)
    Case E_AccessModeState.AccessModeManual
        If m_eAccessModeState(eNew) = E_AccessModeState.AccessModeAuto Then
            intAMSM% = 3    ' 3:MANUAL⇒AUTO
        End If
    
    ' AUTO:自動搬送状態(OHTを使用できる状態)
    Case E_AccessModeState.AccessModeAuto
        If m_eAccessModeState(eNew) = E_AccessModeState.AccessModeManual Then
            intAMSM% = 4    ' 4:AUTO⇒MANUAL
        End If
        
    End Select
    
    ' SVID設定 & イベント報告
    g_clsStatusCtrl.SetSVID_PortAccessModeState(m_ePortNum) = m_eAccessModeState(eNew)
    Call g_clsEventCtrl.HostEvent_AMSM(intAMSM%, m_ePortNum)
    
End Property

' キャリア関連付け状態
Public Property Get CarrierAssociationState() As E_CarrierAssociation

    CarrierAssociationState = m_eCarrierAssociationState(eNew)
    
End Property

Public Property Let CarrierAssociationState(ByVal sState As E_CarrierAssociation)
    
    Dim intLPCASM       As Integer      ' キャリア関連付け状態遷移番号
        
    m_eCarrierAssociationState(eOld) = m_eCarrierAssociationState(eNew)
    m_eCarrierAssociationState(eNew) = sState

    If m_eCarrierAssociationState(eNew) = m_eCarrierAssociationState(eOld) Then
        ' 変化なし
        Exit Property
    End If
    
    If Not IsHostSupport() Then
       Exit Property
    End If
        
    ' 状態遷移番号を生成する
    Select Case m_eCarrierAssociationState(eOld)
    ' 状態なし
    Case E_CarrierAssociation.NoState
        If m_eCarrierAssociationState(eNew) = E_CarrierAssociation.NotAssociated Then
            intLPCASM% = 1      ' LPCASM#01:NoState⇒NotAssociated
        End If
    
    ' ロードポートとキャリアの関連づけがない状態
    Case E_CarrierAssociation.NotAssociated
        If m_eCarrierAssociationState(eNew) = E_CarrierAssociation.Associated Then
            intLPCASM% = 2      ' LPCASM#02:NotAssociated⇒Associated
        End If
    
    ' ロードポートとキャリアの関連づけがある状態
    Case E_CarrierAssociation.Associated
        If m_eCarrierAssociationState(eNew) = E_CarrierAssociation.NotAssociated Then
            intLPCASM% = 3      ' LPCASM#03:Associated⇒NotAssociated
        End If
    
    End Select
            
    ' SVID設定 & イベント報告
    g_clsStatusCtrl.SetSVID_PortAssociationState(m_ePortNum) = m_eCarrierAssociationState(eNew)
    Call g_clsEventCtrl.HostEvent_LPCASM(intLPCASM%, m_ePortNum)

End Property

' ポート予約状態
Public Property Get Get_PortReserveState() As E_PortReserveState

    Get_PortReserveState = m_ePortReserveState(eNew)
    
End Property

Public Property Let PortReserveState(ByVal eState As E_PortReserveState)
    
    Dim intLPRSM    As Integer      ' ロードポート予約状態遷移番号
    
    m_ePortReserveState(eOld) = m_ePortReserveState(eNew)
    m_ePortReserveState(eNew) = eState
    
    If m_ePortReserveState(eNew) = m_ePortReserveState(eOld) Then
        ' 変化なし
        Exit Property
    End If
    
    If Not IsHostSupport() Then
        Exit Property
    End If
    
    ' 状態遷移番号を生成する
    Select Case m_ePortReserveState(eOld)
    ' 状態なし
    Case E_PortReserveState.NoState
        If m_ePortReserveState(eNew) = E_PortReserveState.NotReserved Then
            intLPRSM% = 1       ' LPRSM#01:NoState⇒NotReserved
        End If
    
    ' ロードポートが予約されていない状態
    Case E_PortReserveState.NotReserved
        If m_ePortReserveState(eNew) = E_PortReserveState.Reserved Then
            intLPRSM% = 2       ' LPRSM#02:NotReserved⇒Reserved
        End If
    
    ' ロードポートが予約されている状態
    Case E_PortReserveState.Reserved
        If m_ePortReserveState(eNew) = E_PortReserveState.NotReserved Then
            intLPRSM% = 3       ' LPRSM#03:Reserved⇒NotReserved
        End If
    
    End Select
    
    ' SVID
    g_clsStatusCtrl.SetSVID_PortReserveState(m_ePortNum) = m_ePortReserveState(eNew)
    ' イベント報告
    Call g_clsEventCtrl.HostEvent_LPRSM(intLPRSM%, m_ePortNum)
    
End Property

' 現在のキャリアIDを設定する
Public Sub Set_CarrierID(ByVal strCarrierID As String)
    
    Dim Lp1     As Integer

    m_strCarrierID$ = strCarrierID$
    For Lp1% = 1 To m_intWorkMaxCount%
        m_clsSlotPosition(Lp1%).CarrierID$ = strCarrierID$
    Next Lp1%
    
    If Not IsHostSupport() Then
        Exit Sub
    End If
        
    g_clsStatusCtrl.SetSVID_CarrierID(m_ePortNum) = strCarrierID
    
End Sub

' 現在のキャリアIDを取得する
Public Function Get_CarrierID() As String

    Get_CarrierID$ = m_strCarrierID$
    
End Function

' ポート番号を取得する
Public Function Get_PortNum() As Integer

   Get_PortNum% = CInt(m_ePortNum)

End Function

Public Property Get Get_SlotName(ByVal intSlotNum As Integer) As String

    Get_SlotName = m_clsSlotPosition(intSlotNum%).SlotName

End Property

Public Property Get Get_SlotStatusBackColor(ByVal intSlotNum As Integer) As Long

    Get_SlotStatusBackColor = m_clsSlotPosition(intSlotNum%).StatusBackColor

End Property

Public Property Get Get_SlotStatusName(ByVal intSlotNum As Integer) As String

    Get_SlotStatusName = m_clsSlotPosition(intSlotNum%).StatusName$

End Property

Public Property Get Get_SlotProcStatus(ByVal intSlotNum As Integer, _
                                       Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    Get_SlotProcStatus = m_clsSlotPosition(intSlotNum%).ProcessStatus(ePosState)

End Property

Public Property Get Get_SlotExistStatus(ByVal intSlotNum As Integer, _
                                        Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    Get_SlotExistStatus = m_clsSlotPosition(intSlotNum%).ExistStatus(ePosState)

End Property

Public Property Get Get_SlotLDCarrierNumber(ByVal intSlotNum As Integer, _
                                            Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    Get_SlotLDCarrierNumber = m_clsSlotPosition(intSlotNum%).LDCarrierNumber(ePosState)

End Property

Public Property Get Get_SlotLDSlotNumber(ByVal intSlotNum As Integer, _
                                         Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    Get_SlotLDSlotNumber = m_clsSlotPosition(intSlotNum%).LDSlotNumber(ePosState)

End Property

Public Property Get Get_SlotBatchNumber(ByVal intSlotNum As Integer, _
                                        Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    Get_SlotBatchNumber = m_clsSlotPosition(intSlotNum%).BatchNumber(ePosState)

End Property

Public Property Get Get_SlotInspectionStatus(ByVal intSlotNum As Integer, _
                                    Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    Get_SlotInspectionStatus = m_clsSlotPosition(intSlotNum%).InspectionStatus(ePosState)

End Property

Public Property Get Get_SlotInspectPosName(ByVal intSlotNum As Integer) As String

    Get_SlotInspectPosName = m_clsSlotPosition(intSlotNum%).InspectPosName()

End Property

' キャリア内の基板枚数を取得する
Public Property Get Get_CarreirWorkCount() As Integer
    
    Dim Lp1         As Integer
    Dim intCount    As Integer
    
    intCount% = 0
    For Lp1% = 1 To m_intWorkMaxCount%
    
        If Me.Get_SlotProcStatus(Lp1%) > 0 Then
            intCount% = intCount% + 1
        End If
    
    Next Lp1%
    
    Get_CarreirWorkCount% = intCount%
    
End Property

' キャリア内の未処理基板枚数を取得する
Public Property Get Get_CarreirWorkProcWaitCount() As Integer
    
    Dim Lp1         As Integer
    Dim intCount    As Integer
    
    intCount% = 0
    For Lp1% = 1 To m_intWorkMaxCount%
    
        If Me.Get_SlotProcStatus(Lp1%) = CInt(E_SlotProcStatus.MappingOK) Then
            intCount% = intCount% + 1
        End If
    
    Next Lp1%
    
    Get_CarreirWorkProcWaitCount = intCount%
    
End Property

Public Property Get Get_SlotMap(ByVal intSlotNum As Integer) As E_SlotMap

    Get_SlotMap = m_clsSlotPosition(intSlotNum%).GetSlotMap
    
End Property

Public Sub Set_CarrierSlotMap()

    Dim Lp1         As Integer
    
    For Lp1% = 1 To m_intWorkMaxCount%
        Call m_clsSlotPosition(Lp1%).SetSlotMap
    Next Lp1%

End Sub

Public Property Let Set_SlotMapReason(ByVal eValue As E_Reason)

    m_eReason = eValue
    
End Property

Public Property Get Get_SlotMapReason() As E_Reason

    Get_SlotMapReason = m_eReason
    
End Property

Public Property Get Get_PortID() As Integer

    Get_PortID = CInt(m_ePortNum)
    
End Property

Public Property Get Get_LocationID() As String

    Get_LocationID = m_strLocationID$
    
End Property

Public Property Get SlotLotID(ByVal intSlotNum As Integer) As String

    SlotLotID$ = m_clsSlotPosition(intSlotNum%).LotID$

End Property

Public Property Let SlotLotID(ByVal intSlotNum As Integer, ByVal strLotID As String)

    m_clsSlotPosition(intSlotNum%).LotID$ = strLotID$
    
End Property

Public Property Get SlotWaferID(ByVal intSlotNum As Integer) As String

    SlotWaferID$ = m_clsSlotPosition(intSlotNum%).WaferID$

End Property

Public Property Let SlotWaferID(ByVal intSlotNum As Integer, ByVal strWaferID As String)

    m_clsSlotPosition(intSlotNum%).WaferID = strWaferID$
    
End Property

Public Property Get SlotGlassID(ByVal intSlotNum As Integer) As String

    SlotGlassID$ = m_clsSlotPosition(intSlotNum%).GlassID$

End Property

Public Property Let SlotGlassID(ByVal intSlotNum As Integer, ByVal strGlassID As String)

    m_clsSlotPosition(intSlotNum%).GlassID$ = strGlassID$
    
End Property

' E84異常の変化を監視する
Private Sub Check_E84Alarm()

    Dim blnOld      As Boolean
    Dim blnNew      As Boolean

    If m_intPortBitStatus2(eOld) = m_intPortBitStatus2(eNew) Then
        Exit Sub
    End If
    
    If Not IsHostSupport() Then
        Exit Sub
    End If
    
    ' Access Mode Violationアラーム(搬入時) イベント報告判定
    blnOld = m_intPortBitStatus2(eOld) And E_PortStatus2.AccessViolation_LD
    blnNew = m_intPortBitStatus2(eNew) And E_PortStatus2.AccessViolation_LD
    If (Not blnOld) And blnNew Then
        Call g_clsEventCtrl.HostEvent_AccessModeViolation_AlarmSet(m_ePortNum)
    End If
    If blnOld And (Not blnNew) Then
        Call g_clsEventCtrl.HostEvent_AccessModeViolation_AlarmCleared(m_ePortNum)
    End If
    
    ' Access Mode Violationアラーム(搬出時) イベント報告判定
    blnOld = m_intPortBitStatus2(eOld) And E_PortStatus2.AccessViolation_ULD
    blnNew = m_intPortBitStatus2(eNew) And E_PortStatus2.AccessViolation_ULD
    If (Not blnOld) And blnNew Then
        ' イベント報告
        Call g_clsEventCtrl.HostEvent_AccessModeViolation_ULD_AlarmSet(m_ePortNum)
    End If
    If blnOld And (Not blnNew) Then
        ' イベント報告
        Call g_clsEventCtrl.HostEvent_AccessModeViolation_ULD_AlarmCleared(m_ePortNum)
    End If
    
    ' TP1 タイムアウト イベント報告判定
    blnOld = m_intPortBitStatus2(eOld) And E_PortStatus2.TP1_Err
    blnNew = m_intPortBitStatus2(eNew) And E_PortStatus2.TP1_Err
    If (Not blnOld) And blnNew Then
        Call g_clsEventCtrl.HostEvent_TP1_AlarmSet(m_ePortNum)
    End If
    If blnOld And (Not blnNew) Then
        Call g_clsEventCtrl.HostEvent_TP1_AlarmCleared(m_ePortNum)
    End If
    
    ' TP2 タイムアウト イベント報告判定
    blnOld = m_intPortBitStatus2(eOld) And E_PortStatus2.TP2_Err
    blnNew = m_intPortBitStatus2(eNew) And E_PortStatus2.TP2_Err
    If (Not blnOld) And blnNew Then
        Call g_clsEventCtrl.HostEvent_TP2_AlarmSet(m_ePortNum)
    End If
    If blnOld And (Not blnNew) Then
        Call g_clsEventCtrl.HostEvent_TP2_AlarmCleared(m_ePortNum)
    End If
    
    ' TP3 タイムアウト イベント報告判定
    blnOld = m_intPortBitStatus2(eOld) And E_PortStatus2.TP3_Err
    blnNew = m_intPortBitStatus2(eNew) And E_PortStatus2.TP3_Err
    If (Not blnOld) And blnNew Then
        Call g_clsEventCtrl.HostEvent_TP3_AlarmSet(m_ePortNum)
    End If
    If blnOld And (Not blnNew) Then
        Call g_clsEventCtrl.HostEvent_TP3_AlarmCleared(m_ePortNum)
    End If
    
    ' TP4 タイムアウト イベント報告判定
    blnOld = m_intPortBitStatus2(eOld) And E_PortStatus2.TP4_Err
    blnNew = m_intPortBitStatus2(eNew) And E_PortStatus2.TP4_Err
    If (Not blnOld) And blnNew Then
        Call g_clsEventCtrl.HostEvent_TP4_AlarmSet(m_ePortNum)
    End If
    If blnOld And (Not blnNew) Then
        Call g_clsEventCtrl.HostEvent_TP4_AlarmCleared(m_ePortNum)
    End If
    
    ' TP5 タイムアウト イベント報告判定
    blnOld = m_intPortBitStatus2(eOld) And E_PortStatus2.TP5_Err
    blnNew = m_intPortBitStatus2(eNew) And E_PortStatus2.TP5_Err
    If (Not blnOld) And blnNew Then
        Call g_clsEventCtrl.HostEvent_TP5_AlarmSet(m_ePortNum)
    End If
    If blnOld And (Not blnNew) Then
        Call g_clsEventCtrl.HostEvent_TP5_AlarmCleared(m_ePortNum)
    End If
    
End Sub

Public Property Let Set_CarrierIDReadError(ByVal blnError As Boolean)

    m_blnCarrierIDReadErr = blnError

End Property

Public Property Get Get_CarrierIDReadError() As Boolean

    Get_CarrierIDReadError = m_blnCarrierIDReadErr
    
End Property

' ダブルスロットまたはクロススロットがあるか
Public Function IsDoubleCrossSlot() As Boolean

    Dim Lp1             As Integer
    Dim intBatchNum     As Integer
    Dim strPPID         As String
    Dim strGlassID      As String
    Dim strData         As String
    Dim blnRet          As Boolean
    
    blnRet = False
    For Lp1% = 1 To m_intWorkMaxCount%
        Select Case m_clsSlotPosition(Lp1%).GetSlotMap
        ' ダブルスロット
        Case E_SlotMap.DoubleSlotted
            blnRet = True
            Exit For
            
        ' クロススロット
        Case E_SlotMap.CrossSlotted
            blnRet = True
            Exit For
        End Select
    Next Lp1%
    
    IsDoubleCrossSlot = blnRet

End Function
