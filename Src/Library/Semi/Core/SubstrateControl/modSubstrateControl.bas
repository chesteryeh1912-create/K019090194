Attribute VB_Name = "modSubstrateControl"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：基板制御モジュール
' ﾌｧｲﾙ正式名：modSubstrateControl.bas
' ﾌｧｲﾙの説明：ホストから受信した基板指示コマンドを制御する機能を提供するﾓｼﾞｭｰﾙ
'
'
' ===========================================================================
'
'                                                   GEM300対応
'
'============================================================================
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
' 関数名：RecvSubstrateTrackingService(S14F19)
' 機  能：基板トラッキングサービス指示を処理する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvSubstrateTrackingService(ByVal lngOPID As Long, _
                                             ByVal strObjSpec As String, _
                                             ByVal strSvcName As String, _
                                             ByRef pCmd As StringListClass, _
                                             ByRef pList As StringListClass, _
                                             ByRef pErrCode As StringListClass) As Long
    Dim Lp1                 As Integer
    Dim intMax              As Integer
    Dim intNum              As Integer
    Dim intBatchNum         As Integer
    Dim intLDSlotNum        As Integer
    Dim intCJIndex          As Integer
    Dim lngAns              As Long
    Dim lngCount            As Long
    Dim lngSubstType        As Long
    Dim strLog              As String
    Dim strSpName(0 To 2)   As String
    Dim strSpVal(0 To 2)    As String
    Dim strSubstID          As String
    Dim AcquiredID1         As String
    Dim strCtrlJobID        As String
    Dim strErrLogNum        As String
    Dim blnRet              As Boolean
    Dim pOpal               As OpalClass
    Dim eCJState            As E_CJ_State
    
    Call Err.Clear
    On Error GoTo ErrExit
    Set pOpal = New OpalClass
    
    strLog$ = "RecvSubstrateTrackingService"
    
    Call pErrCode.Clear
    
    strErrLogNum$ = "ErrNum:"
    
    ' On-Line Remote の場合のみ実行可能
    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰﾄでなかったら,(ｵﾝﾗｲﾝﾘﾓｰﾄ移行ｺﾏﾝﾄﾞ以外)現在実行できない
        Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
        lngAns = 2                          ' 現在実行できない
        strErrLogNum$ = strErrLogNum$ & "-1:Not Remote,"
        GoSub ErrExit
    End If
    
    If lngOPID& <> 0& Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' 無効コマンド
        strErrLogNum$ = strErrLogNum$ & "-2:OPID <> 0: OPID=" & CLng(lngOPID&) & ","
    End If
        
    If UCase(strObjSpec$) <> UCase("Equipment") Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' 無効コマンド
        strErrLogNum$ = strErrLogNum$ & "-3:OBJSPEC <> 'Equipment': OBJSPEC=" & strObjSpec$ & ","
    End If
                
    Select Case UCase(strSvcName$)
    Case UCase("ProceedWithSubstrate"), UCase("CancelSubstrate")
        ' コマンド文字正常

    Case Else
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' 無効コマンド
        strErrLogNum$ = strErrLogNum$ & "-4:SVCNAME NG: SVCNAME=" & strSvcName$ & ","
    End Select
        
    If lngAns = 0 Then
        intBatchNum% = GetStageBatchNumber(E_StageKind.Alignment)
        intLDSlotNum% = GetStageLDSlotNumber(E_StageKind.Alignment)
        If intBatchNum% < 1 Or MDEF_BAT_MAX% < intBatchNum% Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 2                          ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-41:Batch Number Error: No.=" & CStr(intBatchNum%) & ","
        End If
        If intLDSlotNum% < 1 Or 25 < intLDSlotNum% Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 2                          ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-42:Slot Number Error: No.=" & CStr(intLDSlotNum%) & ","
        End If
        
        blnRet = IsReadingWaitingForHost("AL", intBatchNum%, intLDSlotNum%)
        If Not blnRet Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 2                          ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-43:SubstIDStatus <> WaitingForHost,"
        End If
    End If
                                                    
    If lngAns = 0 Then
        Select Case UCase(strSvcName$)
        ' "ProceedWithSubstrate"
        Case UCase("ProceedWithSubstrate")
        
            If pList.Count <> 2 Then
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-51:ProceedWithSubstrate NG: List=" & CStr(pList.Count) & ","
                GoSub ErrExit
            End If
            
            strSpName(0) = pCmd.Strings(0)
            strSpVal(0) = pList.Strings(0)
            
            If UCase(strSpName(0)) <> UCase("SubstID") Then
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-52:ProceedWithSubstrate NG: SPNAME[0]=" & strSpName(0) & ","
            End If
            
            strSubstID$ = g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strFrameID$
            If strSpVal(0) <> strSubstID$ Then
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-53:ProceedWithSubstrate NG: AcquiredID=" & strSpVal(0) & ","
            End If
        
            strSpName(1) = pCmd.Strings(1)
            AcquiredID1$ = pList.Strings(1)
            If UCase(strSpName(1)) <> UCase("AcquiredID1") Then
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-54:ProceedWithSubstrate NG: SPNAME[1]=" & strSpName(0) & ","
            End If
        
            If lngAns <> 0 Then
                GoSub ErrExit
            End If
                
            Call SetProceedWithSubstrate(AcquiredID1$, intBatchNum%, intLDSlotNum%)
            ' 処理継続
            g_typWriteReq.blnFrameIDErrContinueReq = True
            
        ' "CancelSubstrate"
        Case UCase("CancelSubstrate")
        
            If pList.Count <> 1 Then
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-61:CancelSubstrate NG: List=" & CStr(pList.Count) & ","
            End If
            
            strSpName(0) = pCmd.Strings(0)
            strSpVal(0) = pList.Strings(0)
            
            If UCase(strSpName(0)) <> UCase("SubstID") Then
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-52:ProceedWithSubstrate NG: SPNAME[0]=" & strSpName(0) & ","
            End If
            
            strSubstID$ = g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strFrameID$
            If strSpVal(0) <> strSubstID$ Then
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-53:ProceedWithSubstrate NG: AcquiredID=" & strSpName(0) & ","
            End If
            
            If lngAns <> 0 Then
                GoSub ErrExit
            End If
            
            ' 中断処理を行うが、キャリアへ収納するため、CJ Stopと同じ動作を指示する
            strCtrlJobID$ = g_typBatData(intBatchNum%).strConrolJobID$
            
            ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞが存在するか判定する
            blnRet = Get_CJState(strCtrlJobID$, eCJState, intCJIndex%)
            If Not blnRet Then
                Call SetErrCode(25, pErrCode)       ' 25:ジョブの中断
                lngAns = 1                          ' エラー
                strErrLogNum$ = strErrLogNum$ & "-62:CancelSubstrate NG [No CtrlJobID]"
                GoSub ErrExit
            End If
        
            ' Ins. 2016/03/29 by Y.Tanabe ***>
            ' PJ Stoppingかどうか判定する
            If Not IsStopping_CJLinkRPJob(intCJIndex%) Then
            ' <***
                
                ' 停止できるﾌﾟﾛｾｽｼﾞｮﾌﾞがあるか判定する
                blnRet = Set_CJLinkRPJobStop(intCJIndex%)
                If Not blnRet Then
                    Call SetErrCode(25, pErrCode)       ' 25:ジョブの中断
                    lngAns = 1                          ' エラー
                    strErrLogNum$ = strErrLogNum$ & "-63:CancelSubstrate NG [No PRJobID]"
                End If
                            
                If lngAns <> 0 Then
                    GoSub ErrExit
                End If
                
                ' CJ Completeの条件をCJ Stopへ設定する
                Call Set_CJCompleteCondition(intCJIndex%, E_CJCompleteState.Recv_CJStop)
                
                ' PJ Stoppingかどうか判定する
                If IsStopping_CJLinkRPJob(intCJIndex%) Then
                    ' 基板取り出し指示変更要求を設定する
                    Call Set_WaferOutChgReq(intCJIndex%)
                End If
        
            ' Ins. 2016/03/29 by Y.Tanabe ***>
            End If
            ' <***
            
            ' Confirmation Failedへ移行する
            Call SetCancelSubstrate(intBatchNum%, intLDSlotNum%)
            
            ' ABORTを設定する
            g_typWriteReq.blnFrameIDErrBackReq = True
            g_typWriteReq.blnFrameIDMatchNG = True
    
        End Select
    End If

ExitFunc:
    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If
    Set pOpal = Nothing
    On Error GoTo 0
    RecvSubstrateTrackingService& = lngAns
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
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
    
    Call GS_LogError("modCarrierCommandControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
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
    
    strLog$ = "modCarrierCommandControl." & strLog$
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
    
    Call GS_LogEvt("modCarrierCommandControl." & strLog$, blnErr)
    
End Sub
