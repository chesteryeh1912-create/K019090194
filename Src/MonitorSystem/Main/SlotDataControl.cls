VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SlotDataControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：スロットデータ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：SlotDataControl.cls
' ﾌｧｲﾙの説明：ｽﾛｯﾄﾃﾞｰﾀを管理するﾓｼﾞｭｰﾙ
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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_strSlotName(0 To 1)       As String           ' スロット名称
Private m_intNameType               As Integer          ' スロット名称表記(0:英語,1:日本語)
Private m_intPortNumber             As Integer          ' ポート番号
Private m_intSlotNumber             As Integer          ' スロット番号
Private m_intPortKind               As Integer          ' ポート種別
Private m_strStatusName(0 To 1)     As String           ' ステータス名称
Private m_intPosStatus(0 To 1)      As Integer          ' ポジションステータス
Private m_intLDCarrSlot(0 To 1)     As Integer          ' LD  Carrier/Slot
Private m_intULDCarrSlot(0 To 1)    As Integer          ' ULD Carrier/Slot
Private m_intBatchNumber(0 To 1)    As Integer          ' バッチ番号
Private m_intInspection(0 To 1)     As Integer          ' 検査状態
Private m_eSlotMap(0 To 1)          As E_SlotMap        ' SlotMap
Private m_strLotID                  As String           ' LotID
Private m_strWaferID                As String           ' WaferID
Private m_strGlassID                As String           ' GlassID
' Ins. 2015/10/19 by Y.Tanabe ***>
Private m_strCarrierID              As String
Private m_strLocation               As String
Private m_SubstLocObject            As SubstrateLocationObject
' <***
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Public Sub InitSlotData(ByVal intPortNum As Integer, _
                        ByVal intSlotNum As Integer, _
                        ByVal intPortKind As Integer)
    
    m_intPortNumber% = intPortNum%
    m_intSlotNumber% = intSlotNum%
    m_intPortKind% = intPortKind%
    m_strSlotName(0) = "Cassette" & CStr(intPortNum%) & " Slot" & Format$(intSlotNum%, "00")
    m_strSlotName(1) = "Cassette" & CStr(intPortNum%) & " Slot" & Format$(intSlotNum%, "00")
            
End Sub

' ポジションデータを５ワード分セットする
Public Sub SetPositioData(ByRef intBCDData() As Integer)

    m_intPosStatus(E_PosState.eOld) = m_intPosStatus(E_PosState.eNew)
    m_intLDCarrSlot(E_PosState.eOld) = m_intLDCarrSlot(E_PosState.eNew)
    m_intULDCarrSlot(E_PosState.eOld) = m_intULDCarrSlot(E_PosState.eNew)
    m_intBatchNumber(E_PosState.eOld) = m_intBatchNumber(E_PosState.eNew)
    m_intInspection(E_PosState.eOld) = m_intInspection(E_PosState.eNew)
'R10000
    m_intPosStatus(E_PosState.eNew) = intBCDData(E_StageDataItem.Status)
    m_intLDCarrSlot(E_PosState.eNew) = intBCDData(E_StageDataItem.LDCarrSlot)
    m_intULDCarrSlot(E_PosState.eNew) = intBCDData(E_StageDataItem.ULDCarrSlot)
    m_intBatchNumber(E_PosState.eNew) = intBCDData(E_StageDataItem.BatchNo)
    m_intInspection(E_PosState.eNew) = intBCDData(E_StageDataItem.Inspection)
    
    ' Ins. 2015/10/20 by Y.Tanabe ***>
    If Me.ProcessStatus(E_PosState.eOld) <> Me.ProcessStatus(E_PosState.eNew) Then
        Call SetSlotMap
    End If
    ' <***

End Sub

' スロットマップ
Public Property Get GetSlotMap(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As E_SlotMap

    GetSlotMap = m_eSlotMap(ePosState)

End Property

Public Property Let SlotMap(ByVal eState As E_SlotMap)

    m_eSlotMap(eOld) = m_eSlotMap(eNew)
    m_eSlotMap(eNew) = eState

End Property

Public Sub SetSlotMap()

    Select Case Me.ProcessStatus
    ' 基板なし
    Case E_SlotProcStatus.NoWork
        Me.SlotMap = E_SlotMap.eEmpty
                
    ' 基板処理中
    Case E_SlotProcStatus.Processing
        Me.SlotMap = E_SlotMap.eEmpty
        
    ' NG Wafer
    Case E_SlotProcStatus.NGWafer
        Me.SlotMap = E_SlotMap.eEmpty
        
    ' レーザー処理完了
    Case E_SlotProcStatus.LaserEnd
        Me.SlotMap = E_SlotMap.eEmpty
    
    ' ピール処理完了
    Case E_SlotProcStatus.PeelEnd
        Me.SlotMap = E_SlotMap.eEmpty
    
    ' ダブルスロット
    Case E_SlotProcStatus.DoubleSlot
        Me.SlotMap = E_SlotMap.DoubleSlotted
    
    ' クロススロット
    Case E_SlotProcStatus.CrossSlot
        Me.SlotMap = E_SlotMap.CrossSlotted
        
    ' MappingOK
    Case E_SlotProcStatus.MappingOK
        Me.SlotMap = E_SlotMap.CorrectlyOccupied
        
    '　ｳｪﾊｰ処理完了
    Case E_SlotProcStatus.processEnd
        Me.SlotMap = E_SlotMap.CorrectlyOccupied
        Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
        Call Set_SubstProcState_Wafer(E_SubstProcState.Processed, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)

    ' ガラス処理完了
    Case E_SlotProcStatus.GlassProcessEnd
        Me.SlotMap = E_SlotMap.CorrectlyOccupied
        Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        Call Set_SubstProcState_Glass(E_SubstProcState.Processed, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        
    ' 処理をしなかった
    Case E_SlotProcStatus.Skipped
        Me.SlotMap = E_SlotMap.CorrectlyOccupied
        Select Case Me.ExistStatus
        Case E_SubstType.WaferGlass
            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Wafer(E_SubstProcState.Skipped, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            Call Set_SubstProcState_Glass(E_SubstProcState.Skipped, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        Case E_SubstType.Wafer
            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Wafer(E_SubstProcState.Skipped, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
        Case E_SubstType.Glass
            Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            Call Set_SubstProcState_Glass(E_SubstProcState.Skipped, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        End Select
    
    ' 処理は終わったが、基板に問題があるかもしれない
    Case E_SlotProcStatus.Rejected
        Me.SlotMap = E_SlotMap.CorrectlyOccupied
        Select Case Me.ExistStatus
        Case E_SubstType.WaferGlass
            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Wafer(E_SubstProcState.Rejected, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            Call Set_SubstProcState_Glass(E_SubstProcState.Rejected, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        Case E_SubstType.Wafer
            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Wafer(E_SubstProcState.Rejected, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
        Case E_SubstType.Glass
            Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            Call Set_SubstProcState_Glass(E_SubstProcState.Rejected, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        End Select
    
    ' 処理を停止した
    Case E_SlotProcStatus.Stopped
        Me.SlotMap = E_SlotMap.CorrectlyOccupied
        Select Case Me.ExistStatus
        Case E_SubstType.WaferGlass
            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Wafer(E_SubstProcState.Stopped, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            Call Set_SubstProcState_Glass(E_SubstProcState.Stopped, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        Case E_SubstType.Wafer
            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Wafer(E_SubstProcState.Stopped, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
        Case E_SubstType.Glass
            Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            Call Set_SubstProcState_Glass(E_SubstProcState.Stopped, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        End Select
    
    ' 処理を中断した
    Case E_SlotProcStatus.Aborted
        Me.SlotMap = E_SlotMap.CorrectlyOccupied
        Select Case Me.ExistStatus
        Case E_SubstType.WaferGlass
            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Wafer(E_SubstProcState.Aborted, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            Call Set_SubstProcState_Glass(E_SubstProcState.Aborted, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        Case E_SubstType.Wafer
            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Wafer(E_SubstProcState.Aborted, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
        Case E_SubstType.Glass
            Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, Me.Location, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            Call Set_SubstProcState_Glass(E_SubstProcState.Aborted, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
        End Select
    
    ' 基板を取り除いた
    Case E_SlotProcStatus.LostWafer
        Me.SlotMap = E_SlotMap.eEmpty
        Select Case Me.ExistStatus
        Case E_SubstType.WaferGlass
            Call Set_SubstProcState_Wafer(E_SubstProcState.Lost, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            Call Set_SubstProcState_Glass(E_SubstProcState.Lost, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            ' Ins. 2015/12/08 by Y.Tanabe ***>
            Call Dispose_WaferObject(Me.BatchNumber, Me.LDSlotNumber)
            Call Dispose_GlassObject(Me.BatchNumber, Me.LDSlotNumber)
            ' <***
        Case E_SubstType.Wafer
            Call Set_SubstProcState_Wafer(E_SubstProcState.Lost, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Wafer)
            ' Ins. 2015/12/08 by Y.Tanabe ***>
            Call Dispose_WaferObject(Me.BatchNumber, Me.LDSlotNumber)
            ' <***
        Case E_SubstType.Glass
            Call Set_SubstProcState_Glass(E_SubstProcState.Lost, Me.BatchNumber, Me.LDSlotNumber, E_SubstType.Glass)
            ' Ins. 2015/12/08 by Y.Tanabe ***>
            Call Dispose_GlassObject(Me.BatchNumber, Me.LDSlotNumber)
            ' <***
        End Select
    
    End Select
    
    ' Ins. 2015/12/10 by Y.Tanabe ***>
    g_clsStatusCtrl.SetSVID_CarrierMaterialStatusList(m_intPortNumber%, m_intSlotNumber%) = Me.ProcessStatus
    ' <***

End Sub

' プロセスステータスを取得する
Public Property Get ProcessStatus(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    ProcessStatus = m_intPosStatus(ePosState) Mod 100

End Property

' 在荷情報を取得する(0:両方, 1:ｳｪﾊ, 2:ｶﾞﾗｽ)
Public Property Get ExistStatus(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    ExistStatus% = m_intPosStatus(ePosState) \ 100

End Property

' 搬入キャリア番号を取得する
Public Property Get LDCarrierNumber(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    LDCarrierNumber% = m_intLDCarrSlot(ePosState) \ 100

End Property

' 搬入キャリアスロット番号を取得する
Public Property Get LDSlotNumber(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    LDSlotNumber% = m_intLDCarrSlot(ePosState) Mod 100

End Property

' 搬出キャリア番号を取得する
Public Property Get ULDCarrierNumber(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    ULDCarrierNumber% = m_intULDCarrSlot(ePosState) Mod 100

End Property

' 搬出キャリアスロット番号を取得する
Public Property Get ULDSlotNumber(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    ULDSlotNumber% = m_intULDCarrSlot(ePosState) \ 100

End Property

' バッチ番号を取得する
Public Property Get BatchNumber(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    BatchNumber% = m_intBatchNumber(ePosState)

End Property

' Ins. 2015/10/13 by Y.Tanabe ***>
' 検査状態
Public Property Get InspectionStatus(Optional ByVal ePosState As E_PosState = E_PosState.eNew) As Integer

    InspectionStatus = m_intInspection(ePosState) \ 100

End Property

' 検査カセット位置の名称
Public Property Get InspectPosName() As String

    Dim lngStatus       As Long
    Dim strName         As String
    
    lngStatus& = CLng(Me.InspectionStatus)
    
    Select Case lngStatus&
    Case 0  ' 検査なし
        strName$ = ""
            
    Case 1  ' Upper
        strName$ = "[U]"
    
    Case 2  ' Lower
        strName$ = "[L]"
    
    Case Else
        strName$ = ""
    End Select
    
    InspectPosName$ = strName$

End Property
' <***

' ステータス名称を取得する
Public Property Get StatusName() As String
    
    Dim lngProcessStatus    As Long
    
    lngProcessStatus& = CLng(Me.ProcessStatus)

    If lngProcessStatus& > 0 Then
        m_strStatusName(m_intNameType%) = "--" & Format$(lngProcessStatus&, "000") & "--"
    Else
        m_strStatusName(m_intNameType%) = "----"
    End If
    
    Select Case lngProcessStatus&
    Case E_SlotProcStatus.NoWork:           m_strStatusName(0) = "No work":         m_strStatusName(1) = "ﾜｰｸ無""
    Case E_SlotProcStatus.MappingOK:        m_strStatusName(0) = "Mapping ok":      m_strStatusName(1) = "未処理"
    Case E_SlotProcStatus.Processing:       m_strStatusName(0) = "Processing":      m_strStatusName(1) = "処理中"
    Case E_SlotProcStatus.NGWafer:          m_strStatusName(0) = "NgWafer":         m_strStatusName(1) = "異常ｳｪﾊ""
    Case E_SlotProcStatus.LaserEnd:         m_strStatusName(0) = "Laser":       m_strStatusName(1) = "ﾚｰｻﾞｰ処理済""
    Case E_SlotProcStatus.PeelEnd:          m_strStatusName(0) = "Peel":        m_strStatusName(1) = "ﾋﾟｰﾙ処理済"
    Case E_SlotProcStatus.DoubleSlot:       m_strStatusName(0) = "Double":          m_strStatusName(1) = "ﾀﾞﾌﾞﾙｽﾛｯﾄ""
    Case E_SlotProcStatus.CrossSlot:        m_strStatusName(0) = "Cross":           m_strStatusName(1) = "ｸﾛｽｽﾛｯﾄ""
    Case E_SlotProcStatus.LostWafer:        m_strStatusName(0) = "Lost":            m_strStatusName(1) = "ﾛｽﾄｳｪﾊ"
    Case E_SlotProcStatus.MatchingNG:       m_strStatusName(0) = "Matching ng":     m_strStatusName(1) = "照合不一致"
    Case E_SlotProcStatus.processEnd:       m_strStatusName(0) = "Wafer end":       m_strStatusName(1) = "処理終了"
    Case E_SlotProcStatus.GlassProcessEnd:  m_strStatusName(0) = "Glass end":       m_strStatusName(1) = "ｶﾞﾗｽ処理終了"
    Case E_SlotProcStatus.Skipped:          m_strStatusName(0) = "Skipped":         m_strStatusName(1) = "ｽｷｯﾌﾟ""
    Case E_SlotProcStatus.Rejected:         m_strStatusName(0) = "Reject":          m_strStatusName(1) = "ﾘｼﾞｪｸﾄ"
    Case E_SlotProcStatus.Stopped:          m_strStatusName(0) = "Stopped":         m_strStatusName(1) = "処理停止"
    Case E_SlotProcStatus.Aborted:          m_strStatusName(0) = "Aborted":         m_strStatusName(1) = "処理中断"
    Case E_SlotProcStatus.LostWafer:        m_strStatusName(0) = "Lost":            m_strStatusName(1) = "ﾛｽﾄｳｪﾊ"
    Case E_SlotProcStatus.NoRecipe:         m_strStatusName(0) = "NoRecipe":        m_strStatusName(1) = "NoRecipe"
    End Select

    StatusName$ = m_strStatusName(m_intNameType%)

End Property

' ステータス背景色を取得する
Public Property Get StatusBackColor() As Long
    
    Dim lngBackColor        As Long
    Dim lngProcessStatus    As Long
    
    lngProcessStatus = CLng(Me.ProcessStatus)
    lngBackColor& = vbWhite
    
    Select Case lngProcessStatus&
    Case E_SlotProcStatus.NoWork:           lngBackColor& = vbWhite
    Case E_SlotProcStatus.MappingOK:        lngBackColor& = vbYellow
    Case E_SlotProcStatus.Processing:       lngBackColor& = vbGreen
    Case E_SlotProcStatus.NGWafer:          lngBackColor& = vbRed
    Case E_SlotProcStatus.LaserEnd:         lngBackColor& = vbGreen
    Case E_SlotProcStatus.PeelEnd:          lngBackColor& = vbGreen
    Case E_SlotProcStatus.DoubleSlot:       lngBackColor& = vbRed
    Case E_SlotProcStatus.CrossSlot:        lngBackColor& = vbRed
    Case E_SlotProcStatus.MatchingNG:       lngBackColor& = vbRed
    Case E_SlotProcStatus.processEnd:       lngBackColor& = vbCyan
    Case E_SlotProcStatus.GlassProcessEnd:  lngBackColor& = vbCyan
    Case E_SlotProcStatus.Skipped:          lngBackColor& = vbRed
    Case E_SlotProcStatus.Rejected:         lngBackColor& = vbRed
    Case E_SlotProcStatus.Stopped:          lngBackColor& = vbRed
    Case E_SlotProcStatus.Aborted:          lngBackColor& = vbRed
    Case E_SlotProcStatus.LostWafer:        lngBackColor& = vbRed
    Case E_SlotProcStatus.NoRecipe:         lngBackColor& = &HC0C0C0                     ''' martin 20170705 'billy test
    
    
    End Select
    
    StatusBackColor = lngBackColor&
    
End Property

' ポジション名称を取得する
Public Property Get SlotName() As String
    
    SlotName = m_strSlotName(m_intNameType%)
    
End Property

' ロットIDを取得する
Public Property Get LotID() As String

    LotID$ = m_strLotID$

End Property

' ロットIDを設定する
Public Property Let LotID(ByVal strLotID As String)

    m_strLotID$ = strLotID$

End Property

' ウェハーIDを取得する
Public Property Get WaferID() As String

    WaferID$ = m_strWaferID$
    
End Property

' ウェハーIDを設定する
Public Property Let WaferID(ByVal strWaferID As String)

    m_strWaferID$ = strWaferID$

End Property

' ガラスIDを取得する
Public Property Get GlassID() As String

    GlassID$ = m_strGlassID$

End Property

' ガラスIDを設定する
Public Property Let GlassID(ByVal strGlassID As String)

    m_strGlassID$ = strGlassID$

End Property

' ロケーションを取得する
Public Property Get Location() As String

    Location = m_strLocation$

End Property

' キャリアＩＤを取得する
Public Property Get CarrierID() As String

    CarrierID = m_strCarrierID

End Property

' キャリアＩＤを設定する
Public Property Let CarrierID(ByVal strCarrierID As String)

    m_strCarrierID = strCarrierID$
    If strCarrierID$ = "" Then
        m_strLocation$ = ""
    Else
        m_strLocation$ = strCarrierID$ & Format$(m_intSlotNumber%, "00")
    End If

End Property

