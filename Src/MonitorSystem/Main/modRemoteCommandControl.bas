Attribute VB_Name = "modRemoteCommandControl"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：リモートコマンド制御モジュール
' ﾌｧｲﾙ正式名：modRemoteCommandControl.mod
' ﾌｧｲﾙの説明：ホストから受信したリモートコマンドを制御する機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/25 By H.Tokieda.   設計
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
' 外部提供 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_OperatorCommand   ' ｵﾍﾟﾚｰﾀｺﾏﾝﾄﾞを示す列挙体
    eoc_Void = 0                ' 無効値
    eoc_PPSELECT                ' PP-Select
    eoc_START                   ' PP-Start
    eoc_CANCEL                  ' PP-Cancel
End Enum
Public Enum E_PPChangeStatus    ' ｵﾍﾟﾚｰﾀｺﾏﾝﾄﾞを示す列挙体
    eppcs_Void = 0              ' 無効値
    eppcs_Made                  ' 新規作成
    eppcs_Edited                ' 編集
    eppcs_Erased                ' 削除
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' CPNAME 関連定数
Private Const MDEF_CPNAME_PORTID    As String = "PORTID"
Private Const MDEF_CPNAME_PPID      As String = "PPID"
Private Const MDEF_CPNAME_LOTID     As String = "LOTID"
Private Const MDEF_CPNAME_WAFERID   As String = "WAFERID"
Private Const MDEF_CPNAME_STOP      As String = "STOP"
Private Const MDEF_CPNAME_COLOR     As String = "COLOR"
Private Const MDEF_CPNAME_LIGHT     As String = "LIGHT"
Private Const MDEF_CPNAME_STATUS    As String = "STATUS"
Private Const MDEF_CPNAME_RFID      As String = "RFID"

' CPVALUE 関連定数
Private Const MDEF_CPVALUE_RED      As String = "RED"
Private Const MDEF_CPVALUE_YELLOW   As String = "YELLOW"
Private Const MDEF_CPVALUE_GREEN    As String = "GREEN"
Private Const MDEF_CPVALUE_RECOV    As String = "RECOVERY"

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Private m_clsOpal           As New OpalClass

Public g_enmBackupRcmd      As E_RemoteControlCmdType
Public g_clsBackupCpName    As New StringListClass
Public g_clsBackupCpVal     As New StringListClass

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvHostCommand
' 機  能：ﾎｽﾄからのﾘﾓｰﾄｺﾏﾝﾄﾞを処理する
' 引  数：E_RemoteControlCmdType : ﾘﾓｰﾄｺﾏﾝﾄﾞeNum
' 　  　：StringListClass        : CpNameﾘｽﾄ
' 　  　：StringListClass        : CpValueﾘｽﾄ
' 戻り値：Long : 結果(0:了解  1:ｺﾏﾝﾄﾞ不正  2:Busy  3:ﾊﾟﾗﾒｰﾀ不正)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvHostCommand(ByVal enmCmdType As E_RemoteControlCmdType, _
                                ByRef clsCpNameList As StringListClass, _
                                ByRef clsCpValueList As StringListClass, _
                                ByRef pRetCpName As StringListClass, _
                                ByRef pRetCpAck As StringListClass) As Long
    
    Dim blnAns          As Boolean
    Dim intStatus       As Integer
    Dim intAxnPos       As Integer
    Dim intCount        As Integer
    Dim intCassette     As Integer
    Dim intSlotNum      As Integer
    Dim intGetStat      As Integer
    Dim intGetStat2     As Integer
    Dim intSetStat      As Integer
    Dim intCancelNo     As Integer
    Dim intWaferIdUse   As Integer
    Dim intLp1          As Integer
    Dim lngCmdNum       As Long
    Dim lngAns          As Long
    Dim lngRet          As Long
    Dim strCommand      As String
    Dim strLog          As String
    Dim pList           As New StringListClass
    Dim eStageKind      As E_StageKind
    Dim enmStatus       As E_RecoveryAnsType
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    intWaferIdUse = g_typSystemParam.typWaferMax.intWaferIdUse%

    strLog$ = "RecvHostCommand"
    lngRet& = 3  ' ﾊﾟﾗﾒｰﾀ不正 (ﾃﾞﾌｫﾙﾄAckc)

    If Not fncGetOnLineStat(True) Then
        If enmCmdType <> E_RemoteControlCmdType.erct_ONLINEREMOTE Then
            ' ｵﾝﾗｲﾝﾘﾓｰﾄでなかったら,(ｵﾝﾗｲﾝﾘﾓｰﾄ移行ｺﾏﾝﾄﾞ以外)現在実行できない
            GoTo CantExec
        End If
    End If
    
    Select Case enmCmdType
        Case E_RemoteControlCmdType.erct_AUTO           '  AUTO
            ' 受信ﾃﾞｰﾀﾁｪｯｸ
            lngAns& = zfunRcvHostCmd_Auto&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
            ' 自動起動可取得
            If (fncGetAutoOK() = False) Then
                lngRet& = 5     ' 拒否、既に要求された状態にある
                GoTo ExitFunc
            End If
            
            g_typWriteReq.blnAutoRunReq = True
        
        Case E_RemoteControlCmdType.erct_STOP           '  STOP
            ' 受信ﾃﾞｰﾀﾁｪｯｸ
            lngAns& = zfunRcvHostCmd_Stop&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
            
            ' 自動起動中
            If Not fncGetAutoStartup() Then
                lngRet& = 5     ' 拒否、既に要求された状態にある
                GoTo ExitFunc
            End If
            
            g_typWriteReq.blnHostStopReq = True
            
        ' Ins. 2015/11/13 by Y.Tanabe ***>
        Case E_RemoteControlCmdType.erct_PAUSE          '  PAUSE
            ' 受信ﾃﾞｰﾀﾁｪｯｸ(Autoと同じﾒｯｾｰｼﾞ構造)
            lngAns& = zfunRcvHostCmd_Auto&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
            
            If (fncEnableEqPause() = False) Then
                lngRet& = 2  ' 現在実行できない
                GoTo ExitFunc
            End If
            
            Call Set_CJAllPause
            g_typWriteReq.blnHostPauseReq = True
            
        Case E_RemoteControlCmdType.erct_RESUME          '  RESUME
            ' 受信ﾃﾞｰﾀﾁｪｯｸ(Autoと同じﾒｯｾｰｼﾞ構造)
            lngAns& = zfunRcvHostCmd_Auto&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
                        
            ' 一時停止中のみ
            If (fncGetEqPaused() = False) Then
                lngRet& = 2  ' 現在実行できない
                GoTo ExitFunc
            End If
            
            Call Set_CJAllResume
            g_typWriteReq.blnHostResumeReq = True
        ' <***
            
        Case E_RemoteControlCmdType.erct_SIGNALLIGHT    '  SIGNAL-LIGHT
            ' 受信ﾃﾞｰﾀﾁｪｯｸ
            lngAns& = zfunRcvHostCmd_SignalLight&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
            
            ' PLCｼｸﾞﾅﾙｾｯﾄ
            blnAns = zfunSetSgnlLight(pList)
            If Not blnAns Then
                GoTo ExitFunc
            End If
            
        Case E_RemoteControlCmdType.erct_BZCTRL         '  BUZZER-CTRL
            ' 受信ﾃﾞｰﾀﾁｪｯｸ
            lngAns& = zfunRcvHostCmd_BuzzerCtrl&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
            
            ' 実行ﾀｲﾐﾝｸﾞのﾁｪｯｸ debug_op
            ' PLCｼｸﾞﾅﾙｾｯﾄ
            blnAns = fncSetBuzzerCtrl(CInt(pList.Strings$(0)))
            If Not blnAns Then
                GoTo ExitFunc
            End If
            
        ' Rep. 2015/11/04 by Y.Tanabe ***>
        'Case E_RemoteControlCmdType.erct_QRRECOVER, _
        '     E_RemoteControlCmdType.erct_PLRECOVER, _
        '     E_RemoteControlCmdType.erct_WFRECOVER, _
        '     E_RemoteControlCmdType.erct_NOTCHRECOVER   '  QR-RECV, PEEL-RECV, NOTCH-RECV, WF-RECV
        Case E_RemoteControlCmdType.erct_QRRECOVER, _
             E_RemoteControlCmdType.erct_PLRECOVER, _
             E_RemoteControlCmdType.erct_WFRECOVER, _
             E_RemoteControlCmdType.erct_WIDRECOVER, _
             E_RemoteControlCmdType.erct_FIDRECOVER
        ' <***
            
            ' 受信ﾃﾞｰﾀﾁｪｯｸ
            lngAns& = zfunRcvHostCmd_Recover&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
            
            enmStatus = E_RecoveryAnsType.erat_Cancel
            Select Case m_clsOpal.CIntDef(pList.Strings(0))
            Case 0: enmStatus = E_RecoveryAnsType.erat_Retry
            Case 1: enmStatus = E_RecoveryAnsType.erat_Force
            End Select
            
            ' 実行ﾀｲﾐﾝｸﾞのﾁｪｯｸ
            If enmCmdType = E_RemoteControlCmdType.erct_QRRECOVER Then
                intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovQr
                eStageKind = E_StageKind.TransferRobot
                
            ' Ins. 2015/11/02 by Y.Tanane ***>
            ElseIf enmCmdType = E_RemoteControlCmdType.erct_WIDRECOVER Then
                intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovWID
                eStageKind = E_StageKind.Alignment
                
            ElseIf enmCmdType = E_RemoteControlCmdType.erct_FIDRECOVER Then
                intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovFID
                eStageKind = E_StageKind.Alignment
            ' <***
                
            ElseIf enmCmdType = E_RemoteControlCmdType.erct_PLRECOVER Then
                intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovPl
                eStageKind = E_StageKind.TurnTablePeel

            ElseIf enmCmdType = E_RemoteControlCmdType.erct_WFRECOVER Then
                intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovWf
                eStageKind = E_StageKind.Alignment
                
            ' Del. 2015/11/04 by Y.Tanabe ***>
            'ElseIf enmCmdType = E_RemoteControlCmdType.erct_NOTCHRECOVER Then
            '    intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovNotch
            '    eStageKind = E_StageKind.Alignment
            ' <***
            End If
            
            intCassette% = GetStageLDCarrierNumber(eStageKind)
            
            GoSub CheckExecTiming
            If intGetStat% < 1 Then
                ' 現在実行できない
                GoTo CantExec
            End If
            
            If enmCmdType = E_RemoteControlCmdType.erct_QRRECOVER Then
                lngAns& = g_clsDlg(E_RecoveryProcType.erpt_QrCode).SetExtRecoveryProc(enmStatus)
                
            ElseIf enmCmdType = E_RemoteControlCmdType.erct_PLRECOVER Then
                lngAns& = g_clsDlg(E_RecoveryProcType.erpt_Peel).SetExtRecoveryProc(enmStatus)

            ' Rep. 2015/11/04 by Y.Tanabe ***>
            'ElseIf enmCmdType = E_RemoteControlCmdType.erct_NOTCHRECOVER Then
            '    lngAns& = g_clsDlg(E_RecoveryProcType.erpt_Notch).SetExtRecoveryProc(enmStatus)
            
            ElseIf enmCmdType = E_RemoteControlCmdType.erct_WFRECOVER Then
                lngAns& = g_clsDlg(E_RecoveryProcType.erpt_Wafer).SetExtRecoveryProc(enmStatus)
                
            
            ElseIf enmCmdType = E_RemoteControlCmdType.erct_WIDRECOVER Then
                lngAns& = g_clsDlg(E_RecoveryProcType.erpt_WaferID).SetExtRecoveryProc(enmStatus)
                
            
            ElseIf enmCmdType = E_RemoteControlCmdType.erct_FIDRECOVER Then
                lngAns& = g_clsDlg(E_RecoveryProcType.erpt_FrameID).SetExtRecoveryProc(enmStatus)
            ' <***
            
            End If
            If lngAns& <> 0 Then
                ' ﾛｸﾞ
                Call zsubLog(strLog$, "g_clsDlg(x).SetExtRecoveryProc Ans:[" & lngAns& & "], enmType:[" & enmCmdType & "]", True)
                lngRet& = lngAns&
                GoTo ExitFunc
            End If
                           
        Case E_RemoteControlCmdType.erct_RFID_USE       ' RFID Use
            ' 受信ﾃﾞｰﾀﾁｪｯｸ
            lngAns& = zfunRcvHostCmd_RFIDCtrl&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
            
            ' PLCｼｸﾞﾅﾙｾｯﾄ
            blnAns = SetRFIDModeChange(CInt(pList.Strings$(0)), True)
            lngRet& = 4     ' 確認、ｺﾏﾝﾄﾞは実行され、ｲﾍﾞﾝﾄにより完了が知らされる
            GoTo ExitFunc
        
        Case E_RemoteControlCmdType.erct_RFID_UNUSE     ' RFID Unuse
            ' 受信ﾃﾞｰﾀﾁｪｯｸ
            lngAns& = zfunRcvHostCmd_RFIDCtrl&(pList, clsCpNameList, clsCpValueList, pRetCpName, pRetCpAck)
            If lngAns& <> 0 Then
                ' ｴﾗｰ時のﾛｸﾞはﾌﾟﾛｼｰｼﾞｬ内で記載
                GoTo ExitFunc
            End If
            
            ' PLCｼｸﾞﾅﾙｾｯﾄ
            blnAns = SetRFIDModeChange(CInt(pList.Strings$(0)), False)
            
            lngRet& = 4     ' 確認、ｺﾏﾝﾄﾞは実行され、ｲﾍﾞﾝﾄにより完了が知らされる
            GoTo ExitFunc
        Case E_RemoteControlCmdType.erct_ONLINEREMOTE 'billy 1215
            If g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_EqOffLine Then
        
                ' Ins. 2015/10/01 by Y.Tanabe ***>
                ' On-Line??????????????
                If CheckExecutable(512) <> True Then
                    GoTo ExitFunc
                End If
                ' <***
                
                ' Equipment Off-Line ? On-Line Remote
                g_clsSemiControl.SessionCtrl.Status_LineMode% = 1
                Call g_clsSemiControl.SetOnlineMode(ehls_AttemptOnLine)
                Call g_clsSemiControl.zsubControlState(True, True)        ' ??????????
            
            ElseIf g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_OnLine And _
                g_clsSemiControl.Status_HostCtrl = E_HostControlStatus.ehcs_ModeLocal Then
                
                ' Ins. 2015/10/01 by Y.Tanabe ***>
                ' Remote??????????????
                If CheckExecutable(514) <> True Then
                    GoTo ExitFunc
                End If
                ' <***
                
                ' Local ? Remote
                Call g_clsSemiControl.SetControlMode(ehcs_ModeRemote)
                
            End If
'            strOpLogEn$ = "Change to on-line remote mode"
'            strOpLogJp$ = "???????????????"
            If lngRet& < 0 Then
                ' log
'                strDesc$ = ""
            End If
            
            
            
'            lngRet& = 0     'れる
'            Call g_clsSemiControl.SetControlMode(E_HostControlStatus.ehcs_ModeRemote)
'            GoTo ExitFunc
        Case E_RemoteControlCmdType.erct_ONLINELOCAL 'billy 1215
            If g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_EqOffLine Then
                ' Ins. 2015/10/01 by Y.Tanabe ***>
                ' On-Line??????????????
                If CheckExecutable(512) <> True Then
                    GoTo ExitFunc
                End If
                ' <***
            
                ' Equipment Off-Line ? On-Line Local
                g_clsSemiControl.SessionCtrl.Status_LineMode% = 1
                Call g_clsSemiControl.SetOnlineMode(ehls_AttemptOnLine)
                Call g_clsSemiControl.zsubControlState(False, True)       ' ??????????
            
            ElseIf g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_OnLine And _
                g_clsSemiControl.Status_HostCtrl = E_HostControlStatus.ehcs_ModeRemote Then
                
                ' Ins. 2015/10/01 by Y.Tanabe ***>
                ' Local??????????????
                If CheckExecutable(515) <> True Then
                    GoTo ExitFunc
                End If
                ' <***
                
                ' Remote ? Local
                Call g_clsSemiControl.SetControlMode(ehcs_ModeLocal)
                
            End If
            
'            strOpLogEn$ = "Change to on-line local mode"
'            strOpLogJp$ = "???????????????"
            If lngRet& < 0 Then
                ' log
'                strDesc$ = ""
            End If
            
            
'            lngRet& = 0     'れる
'            Call g_clsSemiControl.SetControlMode(E_HostControlStatus.ehcs_ModeLocal)
'            GoTo ExitFunc
        Case Else
            Call zsubLogEx(strLog$, pList, "RemoteCommandNo:[" & enmCmdType & "]", True)
            lngRet& = 1     ' ｺﾏﾝﾄﾞが存在しない
            GoTo ExitFunc
    End Select
    
    lngRet& = 0 ' 了解 (正常時Ackc)
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngRet& & "], RemoteCommandNo:[" & enmCmdType & "]", True)
    End If
    On Error GoTo 0
    RecvHostCommand& = lngRet&
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    lngRet& = 3  ' ﾊﾟﾗﾒｰﾀ不正 (ﾃﾞﾌｫﾙﾄAckc)
GoTo ExitFunc

CantExec:
    lngRet& = 2  ' 現在実行できない
GoTo ExitFunc

CheckExecTiming:
    ' ﾎｽﾄ実行ﾀｲﾐﾝｸﾞﾁｪｯｸ
    lngAns& = fncGetLotStartStatus&(intCassette%, intAxnPos%, intGetStat%)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "fncGetLotStartStatus:Ans:[" & lngAns& & "], CasNo:[" & intCassette% & "], Status:[" & intGetStat% & "]", True)
        GoTo CantExec
    End If
Return

SetExecTiming:
    ' ﾎｽﾄ実行要求ｾｯﾄ
    lngAns& = fncSetLotStartStatus&(intCassette%, intAxnPos%, intSetStat%)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "fncSetLotStartStatus:Ans:[" & lngAns& & "], CasNo:[" & intCassette% & "], Status:[" & intSetStat% & "]", True)
        GoTo CantExec
    End If
Return

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunRcvHostCmd_Stop
' 機  能：Stopの受信内容をcheckする
' 引  数：StringList : ｺﾏﾝﾄﾞﾊﾟﾗﾒｰﾀ値ﾘｽﾄ
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunRcvHostCmd_Stop(ByRef pList As StringListClass, _
                                     ByRef pNameList As StringListClass, _
                                     ByRef pValList As StringListClass, _
                                     ByRef pRetCpName As StringListClass, _
                                     ByRef pRetCpAck As StringListClass) As Long
                                     
    Dim lngRet      As Long
    Dim strName     As String
    Dim strData     As String
    Dim strLog      As String
    Dim strCpName   As String
    Dim strCpValue  As String
    Dim intLp       As Integer
    Dim intData     As Integer
    Dim intCount    As Integer
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunRcvHostCmd_Stop"
    Call pList.Clear
    
    intCount% = 0
    If pNameList.Count& <> intCount% Or pValList.Count& <> 0 Then
        ' ｱｲﾃﾑ数異常
        lngCount& = pNameList.Count - 1
        For Lp1& = 0 To lngCount&
            Call pRetCpName.Add(pNameList.Strings(Lp1&))
            Call pRetCpAck.Add("3")     ' CPVAL用として、指定異常なフォーマット
        Next Lp1&
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    ' 正常終了
    If pRetCpName.Count = 0 Then
        lngRet& = 0
    End If

ExitFunc:
    If lngRet& <> 0 Then
        ' ｴﾗｰ有
        Call zsubLogEx(strLog$, pList, "ErrItem:[" & strName$ & "] Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    zfunRcvHostCmd_Stop& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    lngRet& = Err.Number&
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunRcvHostCmd_Auto
' 機  能：Autoの受信内容をcheckする
' 引  数：StringList : ｺﾏﾝﾄﾞﾊﾟﾗﾒｰﾀ値ﾘｽﾄ
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunRcvHostCmd_Auto(ByRef pList As StringListClass, _
                                     ByRef pNameList As StringListClass, _
                                     ByRef pValList As StringListClass, _
                                     ByRef pRetCpName As StringListClass, _
                                     ByRef pRetCpAck As StringListClass) As Long
    Dim lngRet      As Long
    Dim strName     As String
    Dim strData     As String
    Dim strLog      As String
    Dim strCpName   As String
    Dim strCpValue  As String
    Dim intLp       As Integer
    Dim intData     As Integer
    Dim intCount    As Integer
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunRcvHostCmd_Auto"
    Call pList.Clear
    
    intCount% = 0
    If pNameList.Count& <> intCount% Or pValList.Count& <> 0 Then
        ' ｱｲﾃﾑ数異常
        lngCount& = pNameList.Count - 1
        For Lp1& = 0 To lngCount&
            Call pRetCpName.Add(pNameList.Strings(Lp1&))
            Call pRetCpAck.Add("3")     ' CPVAL用として、指定異常なフォーマット
        Next Lp1&
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    ' 正常終了
    If pRetCpName.Count = 0 Then
        lngRet& = 0
    End If

ExitFunc:
    If lngRet& <> 0 Then
        ' ｴﾗｰ有
        Call zsubLogEx(strLog$, pList, "ErrItem:[" & strName$ & "] Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    zfunRcvHostCmd_Auto& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    lngRet& = Err.Number&
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunRcvHostCmd_SignalLight
' 機  能：SignalLightの受信内容をcheckする
' 引  数：StringList : ｺﾏﾝﾄﾞﾊﾟﾗﾒｰﾀ値ﾘｽﾄ
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunRcvHostCmd_SignalLight(ByRef pList As StringListClass, _
                                            ByRef pNameList As StringListClass, _
                                            ByRef pValList As StringListClass, _
                                            ByRef pRetCpName As StringListClass, _
                                            ByRef pRetCpAck As StringListClass) As Long

    Dim lngRet      As Long
    Dim strName     As String
    Dim strData     As String
    Dim strLog      As String
    Dim strCpName   As String
    Dim strCpValue  As String
    Dim intLp       As Integer
    Dim intData     As Integer
    Dim intCount    As Integer
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunRcvHostCmd_SignalLight"
    Call pList.Clear
    
    intCount% = 2
    
    If pNameList.Count& <> intCount% Or pValList.Count& <> intCount% Then
        ' ｱｲﾃﾑ数異常
        lngCount& = pNameList.Count - 1
        For Lp1& = 0 To lngCount&
            Call pRetCpName.Add(pNameList.Strings(Lp1&))
            Call pRetCpAck.Add("3")     ' 3:CPVAL用として、指定異常なフォーマット
        Next Lp1&
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    intLp% = 0
    Do While intLp% < intCount%
        '
        strCpName$ = pNameList.Strings$(intLp%)
        strCpValue$ = pValList.Strings$(intLp%)
        
        ' CpNameCheck
        If intLp% = 0 Then
            strName$ = MDEF_CPNAME_COLOR$
        ElseIf intLp% = 1 Then
            strName$ = MDEF_CPNAME_LIGHT$
        End If
        '
        If strCpName$ <> strName$ Then
            ' CpName異常
            lngRet& = -3
            Call pRetCpName.Add(strCpName$)
            Call pRetCpAck.Add("1")         ' 1:CPNAMEは存在しない
        End If
        '
        ' CpValueCheck
        If intLp% = 0 Then
            intData% = zfunCheckSignalColor%(strCpValue$)
            If intData% < 0 Then
                ' 0未満は異常
                lngRet& = -4
                Call pRetCpName.Add(strCpName$)
                Call pRetCpAck.Add("2")         ' 2:CPVALの値が異常
            End If
            strData$ = CStr(intData%)
        
        ElseIf intLp% = 1 Then
            If pValList.Strings$(0) = MDEF_CPVALUE_RECOV$ Then
                strData$ = ""
            Else
                intData% = m_clsOpal.CIntDef%(strCpValue$, -1)
                If intData% < 0 Or 1 < intData% Then
                    ' 値範囲異常
                    lngRet& = -6
                    Call pRetCpName.Add(strCpName$)
                    Call pRetCpAck.Add("2")         ' 2:CPVALの値が異常
                End If
                strData$ = CStr(intData%)
            End If
        End If
        '
        ' 有効値として保存ﾘｽﾄに登録
        Call pList.Add&(strData$)
        '
        intLp% = intLp% + 1
    Loop
    
    ' 正常終了
    If pRetCpName.Count = 0 Then
        lngRet& = 0
    End If

ExitFunc:
    If lngRet& <> 0 Then
        ' ｴﾗｰ有
        Call zsubLogEx(strLog$, pList, "ErrItem:[" & strName$ & "] Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    zfunRcvHostCmd_SignalLight& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    lngRet& = Err.Number&
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunRcvHostCmd_BuzzerCtrl
' 機  能：BuzzerCtrlの受信内容をcheckする
' 引  数：StringList : ｺﾏﾝﾄﾞﾊﾟﾗﾒｰﾀ値ﾘｽﾄ
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunRcvHostCmd_BuzzerCtrl(ByRef pList As StringListClass, _
                                           ByRef pNameList As StringListClass, _
                                           ByRef pValList As StringListClass, _
                                           ByRef pRetCpName As StringListClass, _
                                           ByRef pRetCpAck As StringListClass) As Long
    Dim lngRet      As Long
    Dim strName     As String
    Dim strData     As String
    Dim strLog      As String
    Dim strCpName   As String
    Dim strCpValue  As String
    Dim intLp       As Integer
    Dim intData     As Integer
    Dim intCount    As Integer
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunRcvHostCmd_BuzzerCtrl"
    Call pList.Clear
    
    intCount% = 1
    
    If pNameList.Count& <> intCount% Or pValList.Count& <> intCount% Then
        ' ｱｲﾃﾑ数異常
        lngCount& = pNameList.Count - 1
        For Lp1& = 0 To lngCount&
            Call pRetCpName.Add(pNameList.Strings(Lp1&))
            Call pRetCpAck.Add("3")     ' 3:CPVAL用として、指定異常なフォーマット
        Next Lp1&
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    intLp% = 0
    Do While intLp% < intCount%
        '
        strCpName$ = pNameList.Strings$(intLp%)
        strCpValue$ = pValList.Strings$(intLp%)
        
        ' CpNameCheck
        If intLp% = 0 Then
            strName$ = MDEF_CPNAME_STATUS$
        End If
        '
        If strCpName$ <> strName$ Then
            lngRet& = -3
            Call pRetCpName.Add(strCpName$)
            Call pRetCpAck.Add("1")         ' 1:CPNAMEは存在しない
        End If
        '
        ' CpValueCheck
        If intLp% = 0 Then
            If Len(strCpValue$) <> 1 Then
                ' 文字長異常
                lngRet& = -4
                Call pRetCpName.Add(strCpName$)
                Call pRetCpAck.Add("3")         ' 3:CPVAL用として、指定異常なフォーマット
            End If
            intData% = m_clsOpal.CIntDef%(strCpValue$, -1)
            If intData% < 0 Or 1 < intData% Then
                ' 値範囲異常
                lngRet& = -5
                Call pRetCpName.Add(strCpName$)
                Call pRetCpAck.Add("2")         ' 2:CPVALの値が異常
            End If
            strData$ = CStr(intData%)
                
        End If
        '
        ' 有効値として保存ﾘｽﾄに登録
        Call pList.Add&(strData$)
        '
        intLp% = intLp% + 1
    Loop
    
    ' 正常終了
    If pRetCpName.Count = 0 Then
        lngRet& = 0
    End If

ExitFunc:
    If lngRet& <> 0 Then
        ' ｴﾗｰ有
        Call zsubLogEx(strLog$, pList, "ErrItem:[" & strName$ & "] Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    zfunRcvHostCmd_BuzzerCtrl& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    lngRet& = Err.Number&
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunRcvHostCmd_Recover
' 機  能：RecoverQr,Wafer,Peelｺﾏﾝﾄﾞの受信内容をcheckする
' 引  数：StringList : ｺﾏﾝﾄﾞﾊﾟﾗﾒｰﾀ値ﾘｽﾄ
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunRcvHostCmd_Recover(ByRef pList As StringListClass, _
                                        ByRef pNameList As StringListClass, _
                                        ByRef pValList As StringListClass, _
                                        ByRef pRetCpName As StringListClass, _
                                        ByRef pRetCpAck As StringListClass) As Long
    Dim lngRet      As Long
    Dim strName     As String
    Dim strData     As String
    Dim strLog      As String
    Dim strCpName   As String
    Dim strCpValue  As String
    Dim intLp       As Integer
    Dim intData     As Integer
    Dim intCount    As Integer
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunRcvHostCmd_Recover"
    Call pList.Clear
    
    intCount% = 1
    
    If pNameList.Count& <> intCount% Or pValList.Count& <> intCount% Then
        ' ｱｲﾃﾑ数異常
        lngCount& = pNameList.Count - 1
        For Lp1& = 0 To lngCount&
            Call pRetCpName.Add(pNameList.Strings(Lp1&))
            Call pRetCpAck.Add("3")     ' 3:CPVAL用として、指定異常なフォーマット
        Next Lp1&
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    intLp% = 0
    Do While intLp% < intCount%
        '
        strCpName$ = pNameList.Strings$(intLp%)
        strCpValue$ = pValList.Strings$(intLp%)
        
        ' CpNameCheck
        If intLp% = 0 Then
            strName$ = MDEF_CPNAME_STATUS$
        End If
        '
        If strCpName$ <> strName$ Then
            ' CpName異常
            lngRet& = -3
            Call pRetCpName.Add(strCpName$)
            Call pRetCpAck.Add("1")     ' 1:CPNAMEが存在しない
        End If
        '
        ' CpValueCheck
        If intLp% = 0 Then
            If Len(strCpValue$) <> 1 Then
                ' 文字長異常
                lngRet& = -5
                Call pRetCpName.Add(strCpName$)
                Call pRetCpAck.Add("3")         ' 3:CPVAL用として、指定異常なフォーマット
            End If
            intData% = m_clsOpal.CIntDef%(strCpValue$, -1)
            If intData% < 0 Or 2 < intData% Then
                ' 値範囲異常
                lngRet& = -6
                Call pRetCpName.Add(strCpName$)
                Call pRetCpAck.Add("2")         ' 2:CPVALの値が異常
            End If
            strData$ = CStr(intData%)
                
        End If
        '
        ' 有効値として保存ﾘｽﾄに登録
        Call pList.Add&(strData$)
        '
        intLp% = intLp% + 1
    Loop
    
    ' 正常終了
    If pRetCpName.Count = 0 Then
        lngRet& = 0
    End If

ExitFunc:
    If lngRet& <> 0 Then
        ' ｴﾗｰ有
        Call zsubLogEx(strLog$, pList, "ErrItem:[" & strName$ & "] Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    zfunRcvHostCmd_Recover& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    lngRet& = Err.Number&
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetSgnlLight
' 機  能：ﾎﾟｰﾄ番号として有効な範囲にあるかﾁｪｯｸする
' 引  数：String  : ﾎﾟｰﾄ番号文字列
' 戻り値：Integer : ﾎﾟｰﾄ番号数値
' ---------------------------------------------------------------------------
Private Function zfunSetSgnlLight(ByRef pList As StringListClass) As Boolean

    Dim blnRet  As Boolean
    Dim blnAns  As Boolean
    Dim intCol  As Integer
    Dim blnStat As Boolean
    Dim pLine   As New StringListClass
    
    blnRet = False
    
    blnStat = False
    If m_clsOpal.CIntDef%(pList.Strings$(1)) = 1 Then
        blnStat = True
    End If
    
    intCol% = m_clsOpal.CIntDef%(pList.Strings$(0), -1)
    If intCol% < 0 Then
        
    End If
        
    blnRet = fncSetSgnlLightCtrl(intCol%, blnStat)
    
    zfunSetSgnlLight = blnRet

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunCheckPortID
' 機  能：ﾎﾟｰﾄ番号として有効な範囲にあるかﾁｪｯｸする
' 引  数：String  : ﾎﾟｰﾄ番号文字列
' 戻り値：Integer : ﾎﾟｰﾄ番号数値
' ---------------------------------------------------------------------------
Private Function zfunCheckPortID(ByVal strPortID As String) As Integer

    Dim intMax  As Integer
    Dim intAns  As Integer
    
    If strPortID$ = "" Then Exit Function
    
    intAns% = m_clsOpal.CIntDef%(strPortID$)
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If 0 < intAns% Or intAns% <= intMax% Then
        zfunCheckPortID% = intAns%
    End If

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunCheckPPID
' 機  能：現在有効なﾚｼﾋﾟIDかﾁｪｯｸする
' 引  数：String  : ﾚｼﾋﾟID文字列
' 戻り値：Integer : ﾚｼﾋﾟ番号数値
' ---------------------------------------------------------------------------
Public Function zfunCheckPPID(ByVal strPPID As String) As Integer

    Dim intMax  As Integer
    Dim intLp   As Integer
    Dim intRet  As Integer
    Dim intAns  As Integer
    Dim lngAns  As Long
    Dim strWork As String
    Dim pLine   As New StringListClass
    Dim pWork   As New StringListClass
    
    If strPPID$ = "" Then Exit Function
    
    intRet% = 0
    Call pWork.Clear
    lngAns& = fncGetRcpIdList&(g_intWaferMode%, pWork)
    If lngAns& <> 0 Then
        ' log
    End If
    
    intMax% = pWork.Count&
    intLp% = 0
    Do While intLp% < intMax%
        pLine.CommaText$ = pWork.Strings$(intLp%)
        If UCase(pLine.Strings$(1)) = UCase(strPPID$) Then
            ' match!!
            Exit Do
        End If
        intLp% = intLp% + 1
    Loop
    
    If intLp% < intMax% Then
        ' ﾚｼﾋﾟIDが見つかった
        intRet% = m_clsOpal.CIntDef%(pLine.Strings$(0))
    End If
    
    zfunCheckPPID% = intRet%
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncCheckRemoteEnabled
' 機  能：ｵﾝﾗｲﾝ(ﾘﾓｰﾄ)移行条件
' 引  数：なし
' 戻り値：Boolean : 結果(0:了解  1:ｺﾏﾝﾄﾞ不正  2:Busy  3:ﾊﾟﾗﾒｰﾀ不正)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncCheckRemoteEnabled() As Boolean

    Dim blnRet  As Boolean
    Dim strLog  As String
    Dim intMax  As Integer
    Dim intLp   As Integer
    Dim intAns  As Integer
    Dim blnAns  As Boolean
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "fncCheckRemoteEnabled"
    blnRet = False
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    intLp% = 1
    Do While intLp% <= intMax%
        ' Rep. 2015/10/01 by Y.Tanabe ***>
        'If Get_PortCarrierOn(intLp%) Then
        '    ' 在荷中は移行不可
        If Get_MIC(intLp%) Then
            ' MIC On時は、移行不可
        ' <***
            GoTo ExitFunc
        End If
        
        intLp% = intLp% + 1
    Loop
    
    blnRet = True

ExitFunc:
    On Error GoTo 0
    fncCheckRemoteEnabled = blnRet
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunCheckSignalColor
' 機  能：ｼｸﾞﾅﾙﾀﾜｰの有効な色ｱｲﾃﾑかﾁｪｯｸする
' 引  数：String  : ﾎﾟｰﾄ番号文字列
' 戻り値：Integer : ｼｸﾞﾅﾙﾀﾜｰｱｲﾃﾑ値
' ---------------------------------------------------------------------------
Private Function zfunCheckSignalColor(ByVal strColor As String) As Integer

    Dim intMax  As Integer
    Dim intAns  As Integer
    Dim intRet  As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    intRet% = -1
    If strColor$ = "" Then
        intRet% = -2
        GoTo ExitFunc
    End If
    
    If strColor$ = MDEF_CPVALUE_RED$ Then
        intRet% = 0
    ElseIf strColor$ = MDEF_CPVALUE_YELLOW$ Then
        intRet% = 1
    ElseIf strColor$ = MDEF_CPVALUE_GREEN$ Then
        intRet% = 2
    ElseIf strColor$ = MDEF_CPVALUE_RECOV$ Then
        intRet% = 1000
    Else
        intRet% = -3
    End If
    
ExitFunc:
    On Error GoTo 0
    zfunCheckSignalColor% = intRet%
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("modRemoteCommandControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogEx
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String           : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：StringListClass  : ﾛｸﾞ文字列ﾘｽﾄ(詳細)
' 　  　：Boolean          : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubLogEx(ByVal strModName As String, _
                      ByRef pList As StringListClass, _
             Optional ByVal strDesc As String = "", _
             Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    If pList Is Nothing Then Exit Sub         ' 対象ﾘｽﾄ無し
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    strLog$ = "modRemoteCommandControl." & strLog$
    Call pList.Insert&(0, strLog$)
    
    Call GS_LogEvtEx(pList, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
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
    
    Call GS_LogEvt("modRemoteCommandControl." & strLog$, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunRcvHostCmd_RFIDCtrl
' 機  能：BuzzerCtrlの受信内容をcheckする
' 引  数：StringList : ｺﾏﾝﾄﾞﾊﾟﾗﾒｰﾀ値ﾘｽﾄ
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunRcvHostCmd_RFIDCtrl(ByRef pList As StringListClass, _
                                           ByRef pNameList As StringListClass, _
                                           ByRef pValList As StringListClass, _
                                           ByRef pRetCpName As StringListClass, _
                                           ByRef pRetCpAck As StringListClass) As Long
    Dim lngRet      As Long
    Dim strName     As String
    Dim strData     As String
    Dim strLog      As String
    Dim strCpName   As String
    Dim strCpValue  As String
    Dim intLp       As Integer
    Dim intData     As Integer
    Dim intCount    As Integer
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunRcvHostCmd_RFIDCtrl"
    Call pList.Clear
    
    intCount% = 1
    
    If pNameList.Count& <> intCount% Or pValList.Count& <> intCount% Then
        ' ｱｲﾃﾑ数異常
        lngCount& = pNameList.Count - 1
        For Lp1& = 0 To lngCount&
            Call pRetCpName.Add(pNameList.Strings(Lp1&))
            Call pRetCpAck.Add("3")     ' CPVAL用として、指定異常なフォーマット
        Next Lp1&
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    intLp% = 0
    Do While intLp% < intCount%
        '
        strCpName$ = pNameList.Strings$(intLp%)
        strCpValue$ = pValList.Strings$(intLp%)
        
        ' CpNameCheck
        If intLp% = 0 Then
            strName$ = MDEF_CPNAME_RFID$
        End If
        '
        If strCpName$ <> strName$ Then
            ' CpName異常
            lngRet& = -3
            Call pRetCpName.Add(strCpName$)
            Call pRetCpAck.Add("1")     ' CPNAMEは存在しない
        End If
        '
        ' CpValueCheck
        If intLp% = 0 Then
            If Len(strCpValue$) <> 1 Then
                ' 文字長異常
                lngRet& = -4
                Call pRetCpName.Add(strCpName$)
                Call pRetCpAck.Add("3")     ' CPVAL異常フォーマット
            End If
            intData% = m_clsOpal.CIntDef%(strCpValue$, -1)
            If Not IsExists_PortNum(intData%) Then
                ' 値範囲異常
                lngRet& = -5
                Call pRetCpName.Add(strCpName$)
                Call pRetCpAck.Add("2")     ' CPVALの値が異常
            End If
            strData$ = CStr(intData%)
                
        End If
        '
        ' 有効値として保存ﾘｽﾄに登録
        Call pList.Add&(strData$)
        '
        intLp% = intLp% + 1
    Loop
    
    ' 正常終了
    If pRetCpName.Count = 0 Then
        lngRet& = 0
    End If

ExitFunc:
    If lngRet& <> 0 Then
        ' ｴﾗｰ有
        Call zsubLogEx(strLog$, pList, "ErrItem:[" & strName$ & "] Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    zfunRcvHostCmd_RFIDCtrl& = lngRet&
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    lngRet& = Err.Number&
GoTo ExitFunc

End Function
