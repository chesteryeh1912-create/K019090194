VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "StageDataControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ステージデータ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：StageDataControl.cls
' ﾌｧｲﾙの説明：ｽﾃｰｼﾞﾃﾞｰﾀを管理するﾓｼﾞｭｰﾙ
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
Private m_strPosName(0 To 1)            As String                   ' ポジション名称
Private m_lonPosNumber                  As Long                     ' ポジション番号
Private m_ePosKind                      As E_StageKind              ' ポジション種別
Private m_strStatusName(0 To 1)         As String                   ' ステータス名称
Private m_intPosStatus(0 To 1)          As Integer                  ' ポジションステータス
Private m_intLDCarrSlot(0 To 1)         As Integer                  ' LD  Carrier/Slot
Private m_intULDCarrSlot(0 To 1)        As Integer                  ' ULD Carrier/Slot
Private m_intBatchNumber(0 To 1)        As Integer                  ' バッチ番号
Private m_intInspection(0 To 1)         As Integer                  ' 検査状態
Private m_eSubstLocState(0 To 1)        As E_SubstLocState          ' 基板ロケーション状態
Private m_strSubstLocID                 As String                   ' 基板ロケーションID
Private m_strSubstID                    As String                   ' 基板ID
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Public Sub InitStageData(ByVal ePosKind As E_StageKind)
    
    Dim Lp1         As Integer
    
    For Lp1% = 0 To 1
        m_eSubstLocState(Lp1%) = E_SubstLocState.Unoccupied
    Next Lp1%
    
    m_ePosKind = ePosKind
    
    If IsHostSupport() Then
        g_clsStatusCtrl.SetSVID_StageStatus(m_ePosKind) = Me.ProcessStatus(E_PosState.eNew)
        g_clsStatusCtrl.SetSVID_StagePPID(m_ePosKind) = ""
        g_clsStatusCtrl.SetSVID_StagePJID(m_ePosKind) = ""
        g_clsStatusCtrl.SetSVID_StageCJID(m_ePosKind) = ""
    End If

End Sub

' ポジションデータを５ワード分セットする
Public Sub SetPositionData(ByRef intBCDData() As Integer)

    m_intPosStatus(E_PosState.eOld) = m_intPosStatus(E_PosState.eNew)
    m_intLDCarrSlot(E_PosState.eOld) = m_intLDCarrSlot(E_PosState.eNew)
    m_intLDCarrSlot(E_PosState.eOld) = m_intLDCarrSlot(E_PosState.eNew)
    m_intBatchNumber(E_PosState.eOld) = m_intBatchNumber(E_PosState.eNew)
    m_intInspection(E_PosState.eOld) = m_intInspection(E_PosState.eNew)

    m_intPosStatus(E_PosState.eNew) = intBCDData(E_StageDataItem.Status)
    m_intLDCarrSlot(E_PosState.eNew) = intBCDData(E_StageDataItem.LDCarrSlot)
    m_intULDCarrSlot(E_PosState.eNew) = intBCDData(E_StageDataItem.ULDCarrSlot)
    m_intBatchNumber(E_PosState.eNew) = intBCDData(E_StageDataItem.BatchNo)
    m_intInspection(E_PosState.eNew) = intBCDData(E_StageDataItem.Inspection)
    
    ' ステージOFF判定
    Call Check_Substrate_Unccupied
    
    ' ステージON判定
    Call Check_Substrate_Occupied
    
End Sub

' Del. 2015/10/20 by Y.Tanabe ***>
'' ステータス変化をチェックする
'Public Sub Check_Status()
'    Dim intBatchNum         As Integer
'    Dim intLDCarrierNum     As Integer
'    Dim intLDSlotNum        As Integer
'    Dim intSlotMax          As Integer
'
'    If m_intPosStatus(E_PosState.eOld) = m_intPosStatus(E_PosState.eNew) Then
'        Exit Sub
'    End If
'
'    If IsHostSupport() Then
'
'        g_clsStatusCtrl.SetSVID_StageStatus(m_ePosKind) = Me.ProcessStatus(E_PosState.eNew)
'
'        intBatchNum% = Me.BatchNumber(E_PosState.eNew)
'
'        g_clsStatusCtrl.SetSVID_StagePPID(m_ePosKind) = ""
'        g_clsStatusCtrl.SetSVID_StagePJID(m_ePosKind) = ""
'        g_clsStatusCtrl.SetSVID_StageCJID(m_ePosKind) = ""
'
'        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX Then
'            intLDCarrierNum% = Me.LDCarrierNumber
'            intLDSlotNum% = Me.LDSlotNumber
'
'            If IsExists_PortNum(intLDCarrierNum%) Then
'                intSlotMax% = g_typSystemParam.typWaferMax.intMaxWafer(intLDCarrierNum% - 1)
'                If 0 < intLDSlotNum% And intLDSlotNum% <= intSlotMax% Then
'                    If Me.ProcessStatus > 0 Then
'                        g_clsStatusCtrl.SetSVID_StagePPID(m_ePosKind) = g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strRecipeID$
'                        g_clsStatusCtrl.SetSVID_StagePJID(m_ePosKind) = g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strPRJobID$
'                        g_clsStatusCtrl.SetSVID_StageCJID(m_ePosKind) = g_typBatData(intBatchNum%).strConrolJobID$
'                    End If
'
'                    Select Case Me.ExistStatus
'                    Case E_SlotExistStatus.WaferGlassIn
'                        g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).typSubstWafer.lngSubstMtrlStatus = CLng(Me.ProcessStatus)
'                        g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).typSubstGlass.lngSubstMtrlStatus = CLng(Me.ProcessStatus)
'                    Case E_SlotExistStatus.WaferIn
'                        g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).typSubstWafer.lngSubstMtrlStatus = CLng(Me.ProcessStatus)
'                    Case E_SlotExistStatus.GlassIn
'                        g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).typSubstGlass.lngSubstMtrlStatus = CLng(Me.ProcessStatus)
'                    End Select
'                End If
'            End If
'        End If
'    End If
'
'End Sub
' <***

' Ins. 2015/10/19 by Y.Tanabe ***>
' ステージON判定
Public Sub Check_Substrate_Occupied()
    
    Dim intBatchNum         As Integer
    Dim intLDCarrierNum     As Integer
    Dim intLDSlotNum        As Integer
    Dim intSlotMax          As Integer
    
    If m_intPosStatus(E_PosState.eOld) = 0 Then
        If m_intPosStatus(E_PosState.eNew) > 0 Then
        
            intBatchNum% = Me.BatchNumber
            
            If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX Then
                intLDCarrierNum% = Me.LDCarrierNumber
                intLDSlotNum% = Me.LDSlotNumber
                
                If IsExists_PortNum(intLDCarrierNum%) Then
                    intSlotMax% = g_typSystemParam.typWaferMax.intMaxWafer(intLDCarrierNum% - 1)
                    If 0 < intLDSlotNum% And intLDSlotNum% <= intSlotMax% Then
                        
                        m_strSubstLocID$ = Get_SubstLocID()
                        ' allen 20190730 for Dresden -> PL + TableNum
                        If m_strSubstLocID$ = "PL" Then
                            m_strSubstLocID$ = m_strSubstLocID$ & g_typBatData(intBatchNum%).typWafer(intLDSlotNum).strTableID
                        End If
                        If m_strSubstLocID$ = "LS" Then
                            m_strSubstLocID$ = m_strSubstLocID$ & Right(frmMonitorMain.lblTTID(0).Caption, 1)
                        End If
                        ' allen -------------------------------------------------------------------------------------------------------------
                        
                        ' Ins. 2015/11/25 by Y.Tanabe ***>
                        g_clsStatusCtrl.SetSVID_SubstLocID(m_ePosKind) = m_strSubstLocID$
                        g_clsStatusCtrl.SetSVID_SubstLocState(m_ePosKind) = E_SubstLocState.Occupied
                        ' <***
                        
                        Select Case Me.ExistStatus
                        Case E_SlotExistStatus.WaferGlassIn
                            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtWork, m_strSubstLocID$, intBatchNum%, intLDSlotNum%, E_SubstType.Wafer)
                            Call Set_SubstrateTransferState_Glass(E_SubstState.AtWork, m_strSubstLocID$, intBatchNum%, intLDSlotNum%, E_SubstType.Glass)
                            ' Ins. 2015/12/10 by Y.Tanabe ***>
                            g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).typSubstWafer.lngSubstMtrlStatus = CLng(Me.ProcessStatus)
                            g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).typSubstGlass.lngSubstMtrlStatus = CLng(Me.ProcessStatus)
                            ' <***
                            
                        Case E_SlotExistStatus.WaferIn
                            Call Set_SubstrateTransferState_Wafer(E_SubstState.AtWork, m_strSubstLocID$, intBatchNum%, intLDSlotNum%, E_SubstType.Wafer)
                            ' Ins. 2015/12/10 by Y.Tanabe ***>
                            g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).typSubstWafer.lngSubstMtrlStatus = CLng(Me.ProcessStatus)
                            ' <***
                        
                        
                        Case E_SlotExistStatus.GlassIn
                            Call Set_SubstrateTransferState_Glass(E_SubstState.AtWork, m_strSubstLocID$, intBatchNum%, intLDSlotNum%, E_SubstType.Glass)
                            ' Ins. 2015/12/10 by Y.Tanabe ***>
                            g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).typSubstGlass.lngSubstMtrlStatus = CLng(Me.ProcessStatus)
                            ' <***
                        
                        End Select
                                        
                        ' 処理開始判定
                        If m_ePosKind = E_StageKind.FrameLoader1 Or m_ePosKind = E_StageKind.FrameLoader2 Then
                            Call Set_SubstProcState_Wafer(E_SubstProcState.InProcess, intBatchNum%, intLDSlotNum%, E_SubstType.Wafer)
                        End If
                        
                        ' SVID設定
                        g_clsStatusCtrl.SetSVID_StagePPID(m_ePosKind) = g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strRecipeID$
                        g_clsStatusCtrl.SetSVID_StagePJID(m_ePosKind) = g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strPRJobID$
                        g_clsStatusCtrl.SetSVID_StageCJID(m_ePosKind) = g_typBatData(intBatchNum%).strConrolJobID$
                    End If
                End If
            End If
        End If
    End If
    
    If m_intPosStatus(E_PosState.eOld) <> m_intPosStatus(E_PosState.eNew) Then
        g_clsStatusCtrl.SetSVID_StageStatus(m_ePosKind) = Me.ProcessStatus(E_PosState.eNew)
    End If

    ' ガラス基板オブジェクト生成判定
    Call Check_CreateGlassObject

End Sub

' ステージOFF判定
Public Sub Check_Substrate_Unccupied()

    If m_intPosStatus(E_PosState.eNew) = 0 Then
        If m_intPosStatus(E_PosState.eOld) > 0 Then
            
            ' SVID設定
            g_clsStatusCtrl.SetSVID_StageStatus(m_ePosKind) = 0
            g_clsStatusCtrl.SetSVID_StagePPID(m_ePosKind) = ""
            g_clsStatusCtrl.SetSVID_StagePJID(m_ePosKind) = ""
            g_clsStatusCtrl.SetSVID_StageCJID(m_ePosKind) = ""
            ' Ins. 2015/11/25 by Y.Tanabe ***>
            g_clsStatusCtrl.SetSVID_SubstLocID(m_ePosKind) = ""
            g_clsStatusCtrl.SetSVID_SubstLocState(m_ePosKind) = E_SubstLocState.Unoccupied
            ' <***
            
        End If
    End If

End Sub

' ガラス基板オブジェクト生成判定
Private Sub Check_CreateGlassObject()

    ' 搬送ロボットでQRコードの読取が完了した時、ガラス基板オブジェクトを生成する
    If m_ePosKind <> E_StageKind.TransferRobot Then
        Exit Sub
    End If
    
    If Me.ExistStatus(eNew) <> E_SlotExistStatus.WaferGlassIn Then
        Exit Sub
    End If
    
    If Me.BatchNumber < 1 Or MDEF_BAT_MAX < Me.BatchNumber Then
        Exit Sub
    End If
    
    If Me.LDSlotNumber < 1 Or 25 < Me.LDSlotNumber Then
        Exit Sub
    End If
        
    If Me.ProcessStatus(E_PosState.eOld) = E_LoadRobotStatus.QRReading Then
        If Me.ProcessStatus(E_PosState.eNew) = E_LoadRobotStatus.QRReadOK Then
            ' ガラス基板オブジェクトを生成する
            m_strSubstID$ = g_typBatData(Me.BatchNumber).typWafer(Me.LDSlotNumber).strQRCode_OCR$
            Call Create_GlassObject(m_strSubstLocID$, m_strSubstID$, Me.BatchNumber, Me.LDSlotNumber, m_strSubstID$)
            
        ' Ins. 2015/12/08 by Y.Tanabe ***>
        ElseIf Me.ProcessStatus(E_PosState.eNew) = E_LoadRobotStatus.QRForceOK Then
            ' ガラス基板オブジェクトを生成する
            m_strSubstID$ = g_typBatData(Me.BatchNumber).strGlassULDCarrierID$ & "." & Format$(Me.LDSlotNumber, "00")
            g_typBatData(Me.BatchNumber).typWafer(Me.LDSlotNumber).typSubstGlass.strSubstID$ = m_strSubstID$
            g_typBatData(Me.BatchNumber).typWafer(Me.LDSlotNumber).strGlassID$ = m_strSubstID$
            Call Create_GlassObject(m_strSubstLocID$, m_strSubstID$, Me.BatchNumber, Me.LDSlotNumber, "")
        ' <***
        End If
    
    ' Ins. 2015/12/08 by Y.Tanbae ***> リカバリーで強制続行の時
    ElseIf Me.ProcessStatus(E_PosState.eOld) <> E_LoadRobotStatus.QRForceOK Then
        If Me.ProcessStatus(E_PosState.eNew) = E_LoadRobotStatus.QRForceOK Then
            ' ガラス基板オブジェクトを生成する
            m_strSubstID$ = g_typBatData(Me.BatchNumber).strGlassULDCarrierID$ & "." & Format$(Me.LDSlotNumber, "00")
            g_typBatData(Me.BatchNumber).typWafer(Me.LDSlotNumber).typSubstGlass.strSubstID$ = m_strSubstID$
            g_typBatData(Me.BatchNumber).typWafer(Me.LDSlotNumber).strGlassID$ = m_strSubstID$
            Call Create_GlassObject(m_strSubstLocID$, m_strSubstID$, Me.BatchNumber, Me.LDSlotNumber, "")
        End If
    ' <***
    End If
End Sub

' プロセスステータスを取得する
Public Property Get ProcessStatus(Optional ByVal ePosState As E_PosState = eNew) As Integer

'<--- del. 2018/12/14 J.Hsieh --->
    'ProcessStatus = m_intPosStatus(ePosState) Mod 100
'<--- ins. 2018/12/14 J.Hsieh --->
    ProcessStatus = m_intPosStatus(ePosState)

End Property

' 在荷情報を取得する(0:両方, 1:ｳｪﾊ, 2:ｶﾞﾗｽ)
Public Property Get ExistStatus(Optional ByVal ePosState As E_PosState = eNew) As Integer

    ExistStatus% = m_intPosStatus(ePosState) \ 100

End Property

' 搬入キャリア番号を取得する
Public Property Get LDCarrierNumber(Optional ByVal ePosState As E_PosState = eNew) As Integer

    LDCarrierNumber% = m_intLDCarrSlot(ePosState) \ 100

End Property

' 搬入キャリアスロット番号を取得する
Public Property Get LDSlotNumber(Optional ByVal ePosState As E_PosState = eNew) As Integer

    LDSlotNumber% = m_intLDCarrSlot(ePosState) Mod 100

End Property

' 搬出キャリア番号を取得する
Public Property Get ULDCarrierNumber(Optional ByVal ePosState As E_PosState = eNew) As Integer

    ULDCarrierNumber% = m_intULDCarrSlot(ePosState) Mod 100

End Property

' 搬出キャリアスロット番号を取得する
Public Property Get ULDSlotNumber(Optional ByVal ePosState As E_PosState = eNew) As Integer

    ULDSlotNumber% = m_intULDCarrSlot(ePosState) \ 100

End Property

' バッチ番号を取得する
Public Property Get BatchNumber(Optional ByVal ePosState As E_PosState = eNew) As Integer

    BatchNumber% = m_intBatchNumber(ePosState)

End Property

Public Property Get InspectionStatus(Optional ByVal ePosState As E_PosState = eNew) As Integer

    InspectionStatus = m_intInspection(ePosState) \ 100

End Property

Public Property Get InspectPosName() As String
    
    Dim strName     As String
    
    Select Case Me.InspectionStatus
    Case 1:     strName$ = "[U]"
    Case 2:     strName$ = "[L]"
    Case Else:  strName$ = ""
    End Select
    InspectPosName = strName$

End Property

' ポジション名称を取得する
Public Property Get PositionName() As String
    
    PositionName$ = Get_StagePositionName(m_ePosKind)

End Property

' ステータス名称を取得する
Public Property Get StatusName() As String

    Dim lngProcStatus       As Long
    Dim strName             As String
    
    lngProcStatus& = CLng(Me.ProcessStatus)
    
    strName$ = Get_StageStatusName(m_ePosKind, lngProcStatus&)
    
    If strName$ = "" Then
        If lngProcStatus& > 0 Then
            strName$ = "--" & Format$(lngProcStatus&, "000") & "--"
        Else
            strName$ = "----"
        End If
    End If
            
    StatusName$ = strName$
    
End Property

' ステータス背景色を取得する
Public Property Get StatusBackColor(Optional ByVal ePosState As E_PosState = eNew) As Long
    
    Dim lngProcStatus       As Long
    
    lngProcStatus& = CLng(Me.ProcessStatus(ePosState))
    
    StatusBackColor = Get_StageStatusBackColor(m_ePosKind, lngProcStatus&)
    
End Property

Public Function Get_SubstLocID() As String
    
    Dim strLocID    As String
    
    strLocID$ = ""
    
    Select Case m_ePosKind
    Case E_StageKind.FrameLoader1:          strLocID$ = "FLU11"
    Case E_StageKind.FrameLoader2:          strLocID$ = "FLU21"
    Case E_StageKind.TransferRobot:         strLocID$ = "TR"
    Case E_StageKind.Alignment:             strLocID$ = "AL"
    Case E_StageKind.TurnTableLaser:        strLocID$ = "LS" & Right(frmMonitorMain.lblTTID(0).Caption, 1)  ' allen 20190730
    Case E_StageKind.TurnTablePeel:         strLocID$ = "PL"
    Case E_StageKind.LaserHood:             strLocID$ = "LH"
    Case E_StageKind.GlassDemountUnit:      strLocID$ = "GD"
    Case E_StageKind.GlassAlignment:        strLocID$ = "GAL"
    Case E_StageKind.GlassStorageRobot:     strLocID$ = "GR"
    Case E_StageKind.GlassTempStage:        strLocID$ = "GTS"
    Case E_StageKind.FrameUnloader1:        strLocID$ = "FLU12"
    Case E_StageKind.FrameUnloader2:        strLocID$ = "FLU22"
    Case E_StageKind.InspectionTray1_Upper: strLocID$ = "IU11"
    Case E_StageKind.InspectionTray1_Lower: strLocID$ = "IU12"
    Case E_StageKind.InspectionTray2_Upper: strLocID$ = "IU21"
    Case E_StageKind.InspectionTray2_Lower: strLocID$ = "IU22"
    Case E_StageKind.Alignment2: strLocID$ = "AL2"  ' 20221216 allen add
    End Select

    Get_SubstLocID = strLocID$
    
End Function

Public Function GetSubstHistory_TimeIn(ByVal strSubstHistory As String, ByVal strSubstLocID As String) As String
    
    Dim lngCount        As Long
    Dim strData         As String
    Dim strWork()       As String
    Dim strTime         As String
    Dim strRet          As String
    Dim pWork           As StringListClass
    Dim pList           As StringListClass

    strTime$ = GetNowTime_TimeFormat()
    strData$ = strSubstLocID$ & "|" & strTime$
        
    If strSubstHistory = "" Then
        strRet$ = strData$
        
    Else
        Set pWork = New StringListClass
        pWork.Delimiter = "|"
        Set pList = New StringListClass
        
        pList.CommaText = strSubstHistory$
        
        lngCount& = pList.Count
        If lngCount& > 0 Then
            pWork.CommaText = pList.Strings(lngCount& - 1)
            
            ' TimeOutが記録されていない
            If pWork.Count = 2 Then
                If strSubstLocID$ <> pWork.Strings(0) Then
                    Call pList.Add(strData$)
                End If
                
            ' TimeOut記録済み
            ElseIf pWork.Count = 3 Then
                Call pList.Add(strData$)
            End If
            
            strRet$ = pList.CommaText
        End If
        
        Set pWork = Nothing
        Set pList = Nothing
    End If
    
    GetSubstHistory_TimeIn = strRet$

End Function

Public Function GetSubstHistory_TimeOut(ByVal strSubstHistory As String, ByVal strSubstLocID As String) As String

    Dim lngCount        As Long
    Dim strData         As String
    Dim strWork()       As String
    Dim strTime         As String
    Dim strRet          As String
    Dim pWork           As StringListClass
    Dim pList           As StringListClass

    strTime$ = GetNowTime_TimeFormat()
        
    If strSubstHistory = "" Then
        strRet$ = strSubstHistory$
        
    Else
    
        Set pWork = New StringListClass
        pWork.Delimiter = "|"
        Set pList = New StringListClass
        
        pList.CommaText = strSubstHistory$
        
        lngCount& = pList.Count
        If lngCount& > 0 Then
            pWork.CommaText = pList.Strings(lngCount& - 1)
            
            ' TimeOutが記録されていない
            If pWork.Count = 2 Then
                If strSubstLocID$ = pWork.Strings(0) Then
                    Call pWork.Add(strTime$)
                    pList.Strings(lngCount - 1) = pWork.CommaText
                End If
            End If
            
            strRet$ = pList.CommaText
        End If
        
        Set pWork = Nothing
        Set pList = Nothing
    End If
    
    GetSubstHistory_TimeOut = strRet$

End Function

' Ins. 2015/10/26 by Y.Tanabe ***>
Public Function GetSubstID() As String

    GetSubstID = m_strSubstID

End Function
' <***
