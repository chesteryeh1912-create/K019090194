Attribute VB_Name = "MonitorEventModule"
'============================================================================
'
'       Line Control Monitor
'
'           [ Monitor Event Module ]
'
'           イベント プログラム
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2001/02/20
'                                  Code-By  H.Tozawa
'
'============================================================================
Option Explicit

Private Const MDEF_INTERFACE_CHECKCLOCK As Long = 10000      ' msec
Private Const MDEF_TABLE_LEAZER_POS     As Integer = 53
Private Const MDEF_TABLE_PEEL_POS       As Integer = 54
Private m_clsOpal                       As New OpalClass
Public g_lngComError                    As Long   'steven 20170808 [warning emo]
'----------------------------------------------------------------------------

' 装置イベント処理
Public Sub EquipmentEventControl( _
    ByRef typScanEvent As SysMonitorScanEventType, _
    ByRef typSystemEvent As SysMonitorSystemEventType, _
    ByRef SysMelsecResponseData() As SysMelsecResponseDataType)

    ' 初期化動作(起動後一度のみ)
    Call EventFirstScan(SysMelsecResponseData())

    ' Interface Check Clock
    Call InterfaceCheckClock(SysMelsecResponseData())
    
    ' Process終了確認処理
    Call ProcessEndCheck(SysMelsecResponseData())
    
    ' Process Data 管理処理
    Call subProcessDataControl

    ' アラーム/メンテナンス処理
    Call EqEventAlarmMente(SysMelsecResponseData())
                
    ' ステータスチェック
    
    Call Check_EqAllStatus
        
End Sub
'----------------------------------------------------------------------------

' First Scan Event
Private Sub EventFirstScan(ByRef SysMelsecResponseData() As SysMelsecResponseDataType)

    Static blnExecuteMemory As Boolean

    If blnExecuteMemory Then Exit Sub

    Dim strAccount      As String
    Dim strLoginName    As String
    
    ' 自動ログイン判定
    If g_typSystemParam.typOther.blnAutoLogin Then
    
        strAccount$ = g_typSystemParam.typOther.strAutoLoginAccount$
        strLoginName$ = GetCurrentLoginUserName()
    
        If strAccount$ = strLoginName$ Then
            ' レシピデータ読込(ALL)
            Call RecipeDataAllFileRead
            ' パラメータFile読込み
            Call subParaDataRead(DEFP_TEACHING_DATA$, MDEF_TEACHING_ADR&, MDEF_TEACHING_CNT&)
            Call subParaDataRead(DEFP_PARAMETER_DATA$, MDEF_PARAMETER_ADR&, MDEF_PARAMETER_CNT&)
            Call subParaDataRead(DEFP_PARATIMER_DATA$, MDEF_PARATIMER_ADR&, MDEF_PARATIMER_CNT&)
            Call subParaDataRead(DEFP_GULD_DATA$, MDEF_GULD_PARAM_ADR&, MDEF_GULD_PARAM_CNT&)
        End If
    End If

    blnExecuteMemory = True

End Sub
'----------------------------------------------------------------------------

' Interface Check Clock
Private Function InterfaceCheckClock(ByRef SysMelsecResponseData() As SysMelsecResponseDataType) As Integer

    Dim Iret            As Integer
    Dim strComMsg       As String
    Dim lngPlcAddr      As Long
    Dim lngPC_Addr      As Long
    Dim lngReadCount    As Long
    Dim strCommand      As String
    Dim intNewBit       As Integer
    Static intOldBit    As Integer
    Static lngTime      As Long

    lngPlcAddr& = 1500&
    lngPC_Addr& = 1000&
    lngReadCount& = 1
    strComMsg$ = "I/F ChekClock"
    intNewBit% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&) And &H1
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        ' Interface Chek Clock(PLCと同じ値にする)
        .RelayData%(lngPC_Addr&) = (.RelayData%(lngPC_Addr&) And &HFFFE) Or intNewBit%
    End With
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        InterfaceCheckClock% = 1
        Exit Function
    End If

    If intOldBit% = intNewBit% Then
        If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_CHECKCLOCK& Then
            InterfaceCheckClock% = 2
        Else
            InterfaceCheckClock% = 0
        End If
        Exit Function
    End If
    lngTime& = GetTickCount&() And &H7FFFFFFF
    intOldBit% = intNewBit%

    InterfaceCheckClock% = 0

End Function
'----------------------------------------------------------------------------

' Process終了確認処理
Private Sub ProcessEndCheck(ByRef SysMelsecResponseData() As SysMelsecResponseDataType)

    Dim blnFindResult   As Boolean
    Dim blnNewDat       As Boolean
    Dim intMax          As Integer
    Dim intLp           As Integer
    Dim blnCurr         As Boolean
    Dim blnPrev         As Boolean
    Dim strLog          As String

    strLog$ = "ProcessEndCheck"

    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        ' MOR取得
        blnCurr = Get_MOR(intLp%)
        'blnPrev = Get_MOR(intLp%, E_PosState.eOld)
        'If blnCurr <> blnPrev Then
            ' 変化有り
            '   intLp = loadport1 + glass loadport 1 and loadport2 + glass loadport2
            If blnCurr And intLp% <= 2 Then
                ' MOR ON
                'If fncGet2CasMode Then
                    ' LD
                '    blnFindResult = fncGetFormLoaded("BarcodeReadForm")
                '    If blnFindResult Then ' debug_op
                '        Call frmBarcodeRead.subWindowClose
                '    End If
                'End If
'<--- ins. 2018/12/21 J.Hsieh' 変化有り
                ' MOC ON
                If g_beCancelCst(intLp%) = True Then
                    Dim intBatNo            As Integer
                    Dim lngN                As Long
                    Dim strWfr              As String
                    Dim intWord(1 To 4)     As Integer
                    Dim intBit              As Integer
                    Dim lngPC_Addr          As Long
                    Dim loadPortFirst       As Integer
                    

                    intBatNo% = fncGetMelsecData_WordBCD%((1553& + (intLp% - 1) * 5) + 0, , emdDeviceD&)
                    
                    If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
                    
                        loadPortFirst = 0
                        
                        For lngN = 1 To 25
                            strWfr = g_typBatData(intBatNo%).typWafer(intLp%).typSubstWafer.strSubstID
                            If strWfr = vbNullString Then
                            Else
                                '= J.Hsieh
                                 intBit% = &H200
                                Select Case intLp%
                                
                                    Case 1
                                        lngPC_Addr& = 1504&
                                        intWord(1) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr) And intBit%
                                        lngPC_Addr& = 1506&
                                        intWord(3) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr) And intBit%
                                        If intWord(1) <> 0 Then
                                        ' Load port 1
                                            Call g_clsEventCtrl.HostEvent_SOSM(9, intBatNo%, lngN, E_SubstType.Wafer)
                                            Call g_clsEventCtrl.HostEvent_SOSM(7, intBatNo%, lngN, E_SubstType.Wafer)
                                        End If
                                        ' Glass load port 1
                                        If intWord(3) <> 0 And loadPortFirst <> 1 Then
                                            Call g_clsEventCtrl.HostEvent_SOSM(9, intBatNo%, lngN, E_SubstType.Glass)
                                            Call g_clsEventCtrl.HostEvent_SOSM(7, intBatNo%, lngN, E_SubstType.Glass)
                                        End If
                                    Case 2
 
                                        lngPC_Addr& = 1505&
                                        intWord(2) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr) And intBit%
                                        lngPC_Addr& = 1507&
                                        intWord(4) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr) And intBit%
                                        ' load port 2
                                        If intWord(2) <> 0 Then
                                            Call g_clsEventCtrl.HostEvent_SOSM(9, intBatNo%, lngN, E_SubstType.Wafer)
                                            Call g_clsEventCtrl.HostEvent_SOSM(7, intBatNo%, lngN, E_SubstType.Wafer)
                                            loadPortFirst = 1
                                        End If
                                        ' Glass load port 2
                                        If intWord(4) <> 0 And loadPortFirst <> 1 Then
                                            Call g_clsEventCtrl.HostEvent_SOSM(9, intBatNo%, lngN, E_SubstType.Glass)
                                            Call g_clsEventCtrl.HostEvent_SOSM(7, intBatNo%, lngN, E_SubstType.Glass)
                                        End If
                                End Select
                            End If
                        Next lngN
                         g_beCancelCst(intLp%) = False
                    End If
                End If
            End If
        'End If
' --->
    Next intLp%

End Sub
'----------------------------------------------------------------------------

' Process Data 管理処理
Private Sub subProcessDataControl()

    Dim intLp1              As Integer
    Dim intLp2              As Integer
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intPrev             As Integer
    Dim intBatNo            As Integer
    Dim intMax              As Integer
    Dim intStageMax         As Integer
    Dim intWorkMax          As Integer
    Dim intPos              As Integer
    Dim intTablePos         As Integer
    Dim intPLCPos           As Integer
    Dim intProcStatus       As Integer
    Dim intPortNum          As Integer
    Dim intPortKind         As Integer
    Dim intGroupNum         As Integer
    Dim strStatus           As String
    Dim lngBackColor        As Long
    Dim typProData          As ProcessDataType
    Dim intSlot             As Integer
    Dim intCas              As Integer
    
    ' ターンテーブルの向き
    lngPlcAddr& = 1535&
    intTablePos% = fncGetMelsecData_WordBCD(lngPlcAddr&)
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount
    intStageMax% = g_typSystemParam.typWaferMax.intStageMax
    
    ' スロットの状態変化
    For intLp1% = 1 To intMax%
        
        intWorkMax% = g_typSystemParam.typWaferMax.intMaxWafer(intLp1% - 1)
        intPortNum% = g_typSystemParam.typLoadPort(intLp1%).intPortNum%
        
        For intLp2% = 1 To intWorkMax
        
            intProcStatus% = GetSlotProcStatus(intLp1%, intLp2%)
            intPrev% = GetSlotProcStatus(intLp1%, intLp2%, E_PosState.eOld)
            
            If intProcStatus <> intPrev% Then
            
                intSlot% = GetSlotLDSlotNumber(intLp1%, intLp2%)
                intBatNo% = GetSlotBatchNumber(intLp1%, intLp2%)
            
                If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) And IsExists_PortNum(intPortNum%) Then
                    If 0 < intSlot% And intSlot% <= 25 Then
                
                        typProData.strDate$ = Format(Now(), "yyyymmddhhnnss")
                        ' ステーション名称取得
                        typProData.strStationName$ = GetSlotName(intPortNum%, intLp2%)
                        ' WaferID取得
                        typProData.strWaferID$ = Trim$(g_typBatData(intBatNo%).typWafer(intSlot%).strWaferID$)
                        ' ポジションステータス名称取得
                        typProData.strStatus$ = GetSlotStatusName(intPortNum%, intLp2%)
                
                        typProData.strLot$ = Trim$(g_typBatData(intBatNo%).strLot$)
                        typProData.strRecipeID$ = Trim$(g_typBatData(intBatNo%).strRecipeID$)
                        typProData.strLoginUser$ = Trim$(g_typBatData(intBatNo%).strLoginUser$)
                        intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intPortNum% - 1)
                        If 0 < intSlot% And intSlot% <= intMax% Then
                            typProData.strQRCode$ = Trim$(g_typBatData(intBatNo%).typWafer(intSlot%).strQRCode$)
                            typProData.lngWaterStatusCode& = g_typBatData(intBatNo%).typWafer(intSlot%).lngStatusCode&
                        End If
                        
                        ' プロセスデータ記録
                        Call fncWriteProLog(typProData, intNowBilingalFlag%)
                        
                    End If
                End If
            End If
        
        Next intLp2%
    Next intLp1%

    ' ステージの状態変化
    For intLp1% = 0 To intStageMax% - 1
        
        intProcStatus% = GetStageProcStatus(intLp1%)
        intPrev% = GetStageProcStatus(intLp1%, E_PosState.eOld)
        
        If intProcStatus% <> intPrev% Then
        
            intCas% = GetStageLDCarrierNumber(intLp1%)
            intSlot% = GetStageLDSlotNumber(intLp1%)
            intBatNo% = GetStageBatchNumber(intLp1%)
        
            intPortNum% = fncGetLPNumber(intCas%)
        
            If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) And IsExists_PortNum(intPortNum%) Then
            
                If 0 < intSlot% And intSlot% <= 25 Then
                    typProData.strDate$ = Format(Now(), "yyyymmddhhnnss")
                    ' ステーション名称取得
                    typProData.strStationName$ = GetStageName(intLp1%)
                    ' WaferID取得
                    typProData.strWaferID$ = Trim$(g_typBatData(intBatNo%).typWafer(intSlot%).strWaferID$)
                    ' ポジションステータス名称取得
                    typProData.strStatus$ = GetStageStatusName(intLp1%)
            
                    typProData.strLot$ = Trim$(g_typBatData(intBatNo%).strLot$)
                    typProData.strRecipeID$ = Trim$(g_typBatData(intBatNo%).strRecipeID$)
                    typProData.strLoginUser$ = Trim$(g_typBatData(intBatNo%).strLoginUser$)
                    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intPortNum% - 1)
                    If 0 < intSlot% And intSlot% <= intMax% Then
                        typProData.strQRCode$ = Trim$(g_typBatData(intBatNo%).typWafer(intSlot%).strQRCode$)
                        typProData.lngWaterStatusCode& = g_typBatData(intBatNo%).typWafer(intSlot%).lngStatusCode&
                    End If
                End If
                
                ' プロセスデータ記録
                Call fncWriteProLog(typProData, intNowBilingalFlag%)
                
            End If
            
        End If
        
    Next intLp1%

End Sub
'----------------------------------------------------------------------------

' アラーム/メンテナンス処理
Private Sub EqEventAlarmMente(ByRef SysMelsecResponseData() As SysMelsecResponseDataType)

    Dim lngPlcAddr          As Long
    Dim lngPLC_Cnt          As Long
    Dim intAlramID          As Integer
    Static intOldAlramID    As Integer
    Dim intLp1              As Integer
    Dim intLp2              As Integer
    Dim intWord1            As Integer
    Dim intWord2            As Integer
    Dim intWord3            As Integer

    lngPlcAddr& = 1533&
    intAlramID% = fncGetMelsecData_WordBCD(lngPlcAddr&)
    If intOldAlramID% <> intAlramID% Then
        intOldAlramID% = intAlramID%
        If intAlramID% <> 0 Then
            g_AlarmStatus.intAlramID% = intAlramID%
            g_AlarmStatus.strOccurDate$ = Format$(Now(), "yyyymmddhhnnss")
        Else
            g_AlarmStatus.intAlramID% = 0
            g_AlarmStatus.strOccurDate$ = ""
        End If
        g_AlarmStatus.blnChange = True
    Else
        g_AlarmStatus.blnChange = False
    End If

End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSaveCheck
' 機  能：セーブチェック処理(ｵﾝﾗｲﾝ対応の為外部関数化)
' 引  数：Integer : ｶｾｯﾄ番号
' 　  　：Integer : ﾚｼﾋﾟ番号
' 　  　：String  : PJID
' 　  　：String  : CJID
' 　  　：Integer : 処理枚数
' 戻り値：結果: 正常時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSaveCheck(ByVal intCasNum As Integer, _
                             ByVal intRcpNum As Integer, _
                             ByVal strPJID As String, _
                             ByVal strCJID As String, _
                             ByVal intProcNum As Integer, _
                             Optional ByRef strMsg As String = "") As Boolean

    ' 変?宣言
    Dim intLp       As Integer
    Dim intCnt      As Integer
    Dim intNum      As Integer
    Dim intWork     As Integer
    Dim lngMode     As Long
    Dim lngWork     As Long
    Dim lngAns      As Long
    Dim intMax      As Integer
    Dim intLimit    As Integer
    Dim intLotMax   As Integer
    Dim intWaferMax As Integer
    Dim strLog      As String
    '
    strLog$ = "fncSaveCheck"
    
    strMsg = ""
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%

    If intCasNum% < 1 Or intMax% < intCasNum% Then
        
    End If
    
    intWaferMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intCasNum% - 1)
    
    intCnt% = 0
    intNum% = 0
    
    If strPJID$ <> "" Or strPJID$ <> "" Or intProcNum% <> 0 Then
        If strPJID$ = "" Then

            ' PJIDエ?ー
                strMsg$ = "Please input [PJID]"

            Exit Function
        End If

        If strCJID$ = "" Then

            ' PJIDエ?ー
                strMsg$ = "Please input [CJID]"

            Exit Function
        End If
        
        If g_typSystemParam.typWaferMax.intWaferCountUse% <> 0 Then
            If intProcNum% = 0 Then

                    strMsg$ = "Please input [Wafer]"

                Exit Function
            
            End If
            
            If intProcNum% < 0 Or intProcNum% > intWaferMax% Then
                ' 入力エ?ー
                strMsg$ = "Wafer NG! Please input [Wafer]"
                Exit Function
            End If
        
        End If
        
        If intRcpNum% < 1 Then
            ' 入力エ?ー
            strMsg$ = "Please select the recipe."
            Exit Function
        End If

        intCnt% = intCnt% + 1
    End If

    If intCnt% = 0 Then
        ' 入力エ?ー
        strMsg$ = "The entry is invalid."
        Exit Function
    End If
        
    fncSaveCheck = True
    
End Function
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetCasData
' 機  能：ﾛｯﾄ情報をﾊﾞｯﾁﾃﾞｰﾀへ書き込む(ｵﾝﾗｲﾝ対応の為関数化)
' 引  数：Integer : ｶｾｯﾄ番号
' 　  　：Integer : ﾚｼﾋﾟ番号
' 　  　：String  : ﾛｯﾄ名
' 　  　：Integer : 処理枚数
' 戻り値：結果: 正常時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' allen 20210811
'Public Function SetCasData(ByVal intCasNum As Integer, _
'                           ByVal intBatchNum As Integer, _
'                           ByVal strCJID As String, _
'                           ByVal pPRJOBID As StringListClass, _
'                           ByVal intWaferNum As Integer, _
'                           ByRef intRecipeNo() As Integer) As Long

Public Function SetCasData(ByVal intCasNum As Integer, _
                           ByVal intBatchNum As Integer, _
                           ByVal strCJID As String, _
                           ByVal pPRJOBID As StringListClass, _
                           ByVal intWaferNum As Integer, _
                           ByRef intRecipeNo() As Integer, _
                           ByVal Set_TPJ As String) As Long

    Dim lngRet          As Long
    Dim lngAns          As Long
    Dim lngRcpType      As Long
    Dim intAns          As Integer
    Dim intLp           As Integer
    Dim intMax          As Integer
    Dim intLp1          As Integer
    Dim intCarrNum      As Integer
    Dim intGrpNum       As Integer
    Dim intPortKind     As Integer
    Dim Lp2             As Integer
    Dim strData         As String
    Dim strVid          As String
    Dim strLog          As String
    Dim strWaferSize    As String
    Dim pList           As New StringListClass
    
    Const COMMA As String = ","

    Call Err.Clear
    On Error GoTo ExitFunc
    
    strLog$ = "SetCasData"
    lngRet& = -1
    
    ' ｳｪ????斑ｪｯ?
    intMax% = g_typSystemParam.typWaferMax.intPortCount%

    If intCasNum% < 1 Or intMax% < intCasNum% Then
        ' ｶｾｯﾄ番?範囲ｴﾗ?
        GoTo ExitFunc
    End If

    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNum% - 1)
    
    intCarrNum% = fncGetLPNumber(intCasNum%)
    
    If intCarrNum% <= 0 Then
        ' ｷｬﾘｱ番?範囲ｴﾗ?
        GoTo ExitFunc
    End If
    
    If intBatchNum% < 0 Or MDEF_BAT_MAX < intBatchNum% Then
        GoTo ExitFunc
    End If
    
    With g_typBatData(intBatchNum%)
        .strEndDate$ = ""
        .intCasNo% = intCasNum%
        .strLot$ = strCJID$
        .intProNum% = intWaferNum%
        .intProNum2% = 0
        .intProGlassNum% = 0
        .intLPNum% = intCarrNum%    ' LP No.
        .strGlassULDCarrierID$ = ""    ''20260410 Chester
        
        'ins. 2013/01/17 H.Imano Online-RemoteでﾛｯﾄIDが更新されたいのを対? --->
        If .strLot$ <> .strCassetteID$ Then
            .strCassetteID$ = .strLot$
        End If

        '<--- ins. 2013/01/17 H.Imano Online-RemoteでﾛｯﾄIDが更新されたいのを対?
        
        ' 現在のﾊﾟﾗﾒｰﾀIDを保存
        If 0 < g_intParamNo% And g_intParamNo% <= DEFP_PARAM_MAX% Then
            strData$ = g_typParamData(g_intParamNo%).strParamID$
        End If

        .strParamID$ = strData$
                    
        intAns% = fncGetPeelGapMode%

        If 0 <= intAns% And intAns% <= 2 Then
            .intPeelEdgeFlag% = intAns%
        End If
        
        .lngCasStatus& = 0
        .strConrolJobID$ = strCJID$
        
        intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNum% - 1)
        
        ' ｳｪ??????
        intLp% = 1

        Do While intLp% <= intMax%

            With .typWafer(intLp%)
                .strPRJobID$ = pPRJOBID.Strings(intLp% - 1)
                .strStartDate$ = ""
                .strEndDate$ = ""
                .strGlassEndDate$ = ""
                .strQRCode$ = ""
                .strTableID$ = ""
                .strLaserCurrent$ = ""
                .strLaserFilename$ = ""
                .strLaserSpeed$ = ""
                .strLaserTime$ = ""
                .strLaserFrequency$ = ""
                .strLaserInitialPower = g_strLaserInitialPower$
                .strWaferID_OCR$ = ""
                .strFrameID_OCR = ""
                .strQRCode_OCR = ""
                
                .strGlassUnloadCarrierID = ""  ''20260410 Chester
                
                
                For Lp2% = 1 To 10
                    .strAlingHistory(Lp2%) = ""
                    .strLaserHistory(Lp2%) = ""
                    .strPeelHistory(Lp2%) = ""
                Next Lp2%
                                
                .strWaferEndData$ = ""
                .intRecipeNo = intRecipeNo(intLp%)

                If intRecipeNo(intLp%) > 0 Then
                    .strRecipeID$ = Trim$(g_typRecipeData(intRecipeNo(intLp%)).strRecipeID$)
                    .strRecipeEntDate$ = Trim$(g_typRecipeData(intRecipeNo(intLp%)).strRecipeEntDate$)

                    ' allen 20210811
                    If Set_TPJ <> "9487" Then
                        .SetTPJ_USE_Laser_Current = True ' laser data set by TPJ
                        .strLaserCurrent$ = Set_TPJ
                        .SetTPJ_UES_Laser_Current_Value = Set_TPJ
                        Debug.Print Now
                        Debug.Print intBatchNum%
                        Debug.Print Lp2%
                    Else
                        .strLaserCurrent$ = Trim$(g_typRecipeData(intRecipeNo(intLp%)).strRecipeData(3, 6))
                        .SetTPJ_USE_Laser_Current = False ' laser data set by TPJ
                    End If

                    .strLaserSpeed$ = Trim$(g_typRecipeData(intRecipeNo(intLp%)).strRecipeData(3, 7))
                    .strLaserFrequency$ = Trim$(g_typRecipeData(intRecipeNo(intLp%)).strRecipeData(3, 8))
                    .strLaserFilename$ = Trim$(g_typRecipeData(intRecipeNo(intLp%)).strRecipeData(3, 9))
                    ' Del. 2015/11/30 by Y.Tanabe ***> 12inch固定の?置なので不要
                    'If strWaferSize$ = "" Then
                    '    strWaferSize$ = GetGlassSizeName(.intRecipeNo%)
                    '    g_typBatData(intBatchNum%).strWaferSize$ = strWaferSize$
                    'End If
                    ' <***
                    ' Ins. 2015/12/10 by Y.Tanabe ***>
                    g_clsStatusCtrl.SetSVID_CarrierSlotPPIDList(intCasNum%, intLp%) = .strRecipeID$
                    ' <***
                Else
                    .strRecipeID$ = ""
                    .strRecipeEntDate$ = ""
                    .strLaserCurrent$ = ""
                    .strLaserSpeed$ = ""
                    .strLaserFrequency$ = ""
                    .strLaserFilename$ = ""
                End If
                
                .intLoadPortID% = 0
                .intLoadSlotNum% = 0
                .intUnloadPortID% = 0
                .intUnloadSlotNum% = 0
                .intGlassULDPortID% = 0
                .intGlassULDSlotNum% = 0
            End With

            intLp% = intLp% + 1
        Loop

        '
        ' ｶﾚﾝﾄﾕｰｻﾞ
        .strLoginUser$ = GetCurrentLoginUserName$
        Call subBatDataWrite(DEFP_BAT_DATA$, intBatchNum%)
    End With
    
    lngRet& = 0

ExitFunc:

    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Cas:[" & intCasNum% & "], PJID:[" & pPRJOBID.CommaText & "], CJID:[" & strCJID$ & "]", True)
    End If

    On Error GoTo 0
    SetCasData& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CancelData
' 機  能：ﾛｯﾄ情報をﾊﾞｯﾁﾃﾞｰﾀへ書き込む(ｵﾝﾗｲﾝ対応の為関数化)
' 引  数：Integer : ｶｾｯﾄ番号
' 　  　：Integer : ﾚｼﾋﾟ番号
' 　  　：String  : ﾛｯﾄ名
' 　  　：Integer : 処理枚数
' 戻り値：結果: 正常時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CancelData(ByVal intCasNum As Integer) As Long

    Dim intAns      As Integer
    Dim intMax      As Integer
    Dim lngRet      As Long
    Dim strLog      As String

    Call Err.Clear
    On Error GoTo ExitFunc

    ' キャンセル
    ' 着工キャンセル要求
    strLog$ = "CancelData"
    lngRet& = -1
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        ' ｶｾｯﾄ番号範囲ｴﾗｰ
        GoTo ExitFunc
    End If
    '
    If intCasNum = 2 Then
        g_typWriteReq.blnCancel2Req = True
    Else
        ' 1がﾃﾞﾌｫﾙﾄ
        g_typWriteReq.blnCancel1Req = True
    End If
    intAns% = fncWriteOpLog("Lot start screen", _
                          "Lot start screen", _
                          "Lot start cancel. [Cassette:" & intCasNum% & "]", _
                          "Lot start cancel. [Cassette:" & intCasNum% & "]", _
                          "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                          
    
    lngRet& = intAns%

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Cas:[" & intCasNum% & "]", True)
    End If
    On Error GoTo 0
    CancelData& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetBatNum
' 機  能：ﾛｯﾄ情報をﾊﾞｯﾁﾃﾞｰﾀへ書き込む(ｵﾝﾗｲﾝ対応の為関数化)
' 引  数：Integer : ﾊﾞｯﾁ番号
' 　  　：Integer : ｶｾｯﾄ番号
' 戻り値：結果: 正常時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetBatNum(ByVal intBatNo As Integer, _
                          ByVal intCasNo As Integer, _
                 Optional ByVal blnSetNextBatch As Boolean = False) As Long

    Dim lngRet      As Long
    Dim blnAns      As Boolean
    Dim intAns      As Integer
    Dim intStartReq As Integer
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strLog$ = "SetBatNum"
    lngRet& = -1
    
    ' Start BatNo設定
    blnAns = fncSetStartBatNo(intBatNo%, intCasNo%)
    If Not blnAns Then
        ' PLC書込エラー
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If blnSetNextBatch Then
    
        ' BatNo設定
        blnAns = fncSetBatNo(intBatNo%)
        If Not blnAns Then
            ' PLC書込エラー
            lngRet& = -3
            GoTo ExitFunc
        End If

        ' 次回使用するバッチ番号を設定する
        g_intBatNo% = g_intBatNo% + 1
        If g_intBatNo% > MDEF_BAT_MAX% Then
            g_intBatNo% = 1
        End If
        
    End If
                          
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    SetBatNum& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("MonitorEventModule." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("MonitorEventModule." & strLog$, blnErr)
    
End Sub
