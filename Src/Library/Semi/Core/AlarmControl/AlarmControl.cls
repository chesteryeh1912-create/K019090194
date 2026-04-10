VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "AlarmControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｱﾗｰﾑ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：AlarmControl.cls
' ﾌｧｲﾙの説明：ｱﾗｰﾑ報告制御機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/13 By T.Tometsuka. 設計
'                       Rev 00      2009/03/27 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/03/30 By T.Tometsuka. zsubSeqAlarmEnableDisable修正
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
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Private Const MDEF_LIST_FILE          As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "AlarmFilter.afd"

' ｼｰｹﾝｽの定義名
Private Const MDEF_SEQNAME_AlarmReportSend      As String = "AlarmReportSend"       ' ｱﾗｰﾑ報告処理
Private Const MDEF_SEQNAME_AlarmEnableDisable   As String = "AlarmEnableDisable"    ' HOST主導のｱﾗｰﾑ設定ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_AlarmListRequest     As String = "AlarmListRequest"      ' ｱﾗｰﾑﾘｽﾄ報告の処理


' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount            As String = "ListCount" ' LIST数
Private Const MDEF_ITEMNAME_ALCD                As String = "ALCD"      ' Alarm Code
Private Const MDEF_ITEMNAME_ALID                As String = "ALID"      ' Alarm ID
Private Const MDEF_ITEMNAME_ALTX                As String = "ALTX"      ' Alarm Text
Private Const MDEF_ITEMNAME_ACKC5               As String = "ACKC5"     ' Acknowledge
Private Const MDEF_ITEMNAME_ALED                As String = "ALED"      ' Alarm Enable/Disable
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mtypSessionConfig               As T_SEMI_SessionConfigType ' ｾｯｼｮﾝ設定ﾃﾞｰﾀ
Private mclsDisableList                 As New NumericListClass     ' 無効ｱﾗｰﾑﾘｽﾄ
Private m_lngAlarmID                    As Long                     ' 最新のｱﾗｰﾑID(Infineon特殊仕様)

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：AlarmExist
' 引   数：Long : ｱﾗｰﾑID
' 出   力：Long : 存在有無 0:なし 1～:ﾃｷｽﾄ上のｲﾝﾃﾞｯｸｽ
' ===========================================================================
Public Property Get AlarmExist(ByVal lngALID As Long) As Long

    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngLp1      As Long
    Dim lngLp2      As Long
    Dim lngCount    As Long
    Dim pAlmList    As AlarmListFileType
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = 0
    
    ' Rep. 2015/11/24 by Y.Tanabe ***>
    'lngLp = 1
    'Do While (lngLp <= SYS_ALARM_MAX)
    '    If GetAlarmDatafromAlarmNo(1, lngLp, pAlmList) <> 0 Then
    '        If pAlmList.lngAlmID = lngALID Then
    '            lngRet = lngLp
    '            Exit Do
    '        End If
    '    End If
    '    lngLp = lngLp + 1
    'Loop
    
    For lngLp1& = 1 To SYS_EQ_ALARM_FILE_MAX%
        lngCount& = GetAlarmTextCount&(lngLp1&)
        For lngLp2& = 1 To lngCount&
            If GetAlarmDatafromAlarmNo(lngLp1&, lngLp2&, pAlmList) <> 0 Then
                If pAlmList.lngAlmID = lngALID Then
                    lngRet = lngLp&
                    Exit For
                End If
            End If
        Next lngLp2&
        If lngRet > 0 Then
            Exit For
        End If
    Next lngLp1&
    ' <***
    
ExitFunc:
    On Error GoTo 0
    AlarmExist = lngRet
End Property

' ---------------------------------------------------------------------------
' 関数名：zsubSeqAlarmListRequest
' 機  能：ALIDのﾘｽﾄ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqAlarmListRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngIdx      As Long
    Dim lngALID     As Long
    Dim lngLp1      As Long
    Dim lngLp2      As Long
    Dim lngCount    As Long
    Dim lngIDCount  As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pAlmList    As AlarmListFileType
    Dim pList       As New NumericListClass


    Call Err.Clear
    On Error GoTo ErrFunc

    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqAlarmListRequest: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s5f5 受信完了

                        If Not (.prSFUnit.ListItem.UnitByIndex(pSEQ.prStep).LengthZero) Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListItem.UnitByIndex(pSEQ.prStep).Count)

                                ' ALID取得
                                lngALID = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ALID).Value(lngLp)
                                
                                Call pList.Add(lngALID)
                                
                                lngLp = lngLp + 1
                            Loop
                        Else
                            ' HOSTからの指定がL0 (全部)
                            ' Rep. 2015/11/25 by Y.Tanabe ***>
                            'lngLp = 1
                            'Do While (lngLp <= SYS_ALARM_MAX)
                            '    If GetAlarmDatafromAlarmNo(1, lngLp, pAlmList) <> 0 Then
                            '        ' pAlmListの内容は未ﾁｪｯｸ,ｱｲﾃﾑの戻り値(結果)のみ参照
                            '        Call pList.Add(pAlmList.lngAlmID)
                            '    End If
                            '    lngLp = lngLp + 1
                            'Loop
                            
                            For lngLp1& = 1 To SYS_EQ_ALARM_FILE_MAX
                                lngCount& = GetAlarmTextCount&(lngLp1&)
                                For lngLp2& = 1 To lngCount&
                                    If GetAlarmDatafromAlarmNo(lngLp1&, lngLp2&, pAlmList) <> 0 Then
                                        ' pAlmListの内容は未ﾁｪｯｸ,ｱｲﾃﾑの戻り値(結果)のみ参照
                                        Call pList.Add(pAlmList.lngAlmID)
                                    End If
                                Next lngLp2&
                            Next lngLp1&
                            ' <***
                        End If

                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        Call pSFD.Clear

                        ' ﾘｽﾄ構築
                        If pList.Count = 0 Then
                            ' fix_op 一つ以上の無効なALIDがあった場合、L0を返している
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 0
                        Else
                            ' 検知したﾘｽﾄ数に合わせる
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = pList.Count
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALCD).Resize(pList.Count)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALID).Resize(pList.Count)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALTX).Resize(pList.Count)

                            lngLp = 0
                            ' Rep. 2015/11/25 by Y.Tanabe ***>
                            'Do While (lngLp < pList.Count)
                            '    lngALID = pList.Numeric(lngLp)
                            '    lngIdx = Me.AlarmExist(lngALID)
                            '    If GetAlarmDatafromAlarmNo(1, lngIdx, pAlmList) <> 0 Then
                            '        With pAlmList
                            '            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALCD).Value(lngLp) = fncGetALCD(.lngAlmID, .SECSCode)
                            '            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALID).Value(lngLp) = .lngAlmID
                            '            ' fix_op 日本語ﾃｷｽﾄを報告するには以下の条件を有効に
                            '            If False Then
                            '                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALTX).Value(lngLp) = .AlarmTextJ
                            '            Else
                            '                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALTX).Value(lngLp) = .AlarmTextE
                            '            End If
                            '        End With
                            '    Else
                            '        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: alarm text unknown", True)
                            '        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALCD).Value(lngLp) = 0
                            '        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALID).Value(lngLp) = lngALID
                            '        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALTX).Value(lngLp) = ""
                            '    End If
                            '    lngLp = lngLp + 1
                            'Loop
                            
                            lngLp& = 0
                            Do While (lngLp < pList.Count)
                                lngALID = pList.Numeric(lngLp)
                                If GetAlarmData(lngALID&, pAlmList) <> 0 Then
                                    With pAlmList
                                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALCD).Value(lngLp) = fncGetALCD(.lngAlmID, .SECSCode)
                                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALID).Value(lngLp) = .lngAlmID
                                        ' fix_op 日本語ﾃｷｽﾄを報告するには以下の条件を有効に
                                        If False Then
                                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALTX).Value(lngLp) = .AlarmTextJ
                                        Else
                                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALTX).Value(lngLp) = .AlarmTextE
                                        End If
                                    End With
                                Else
                                    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: alarm text unknown", True)
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALCD).Value(lngLp) = 0
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALID).Value(lngLp) = lngALID
                                    pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ALTX).Value(lngLp) = ""
                                End If
                                lngLp = lngLp + 1
                            Loop
                            ' <***
                        End If

                        Set pSFD = Nothing

                        ' s5f6を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s5f5 受信失敗
                        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: reception failure: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1

                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s5f6 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s5f6 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: sequence complete[" & pSEQ.Name & "]")
    End If


ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmListRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunSetAllAlarmDisable
' 機  能：存在する全てのｱﾗｰﾑをﾌｨﾙﾀへ登録する
' 引  数：なし
' 戻り値：Long : 結果 0:正常 1:失敗
' ---------------------------------------------------------------------------
Private Function zfunSetAllAlarmDisable() As Long

    Dim L1              As Integer
    Dim intMax          As Integer
    Dim L2              As Long
    Dim lngAlmTextCount As Long
    Dim lngLp           As Long
    Dim lngRet          As Long
    Dim pAlmList        As AlarmListFileType
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = 1
    
    ' Rep. 2016/01/05 by Y.Tanabe ***>
    'lngLp = 1
    'Do While (lngLp <= SYS_ALARM_MAX)
    '    If GetAlarmDatafromAlarmNo(1, lngLp, pAlmList) <> 0 Then
    '        With pAlmList
    '            If mclsDisableList.CountMatch(.lngAlmID, E_NumericCompareType.enct_Equal) < 1 Then
    '                Call mclsDisableList.Add(.lngAlmID)
    '            End If
    '        End With
    '    End If
    '    lngLp = lngLp + 1
    'Loop
    
    intMax% = SYS_EQ_ALARM_FILE_MAX%
    For L1% = 1 To intMax%
        lngAlmTextCount& = GetAlarmTextCount&(L1%)
        For L2& = 1 To lngAlmTextCount&
            If GetAlarmDatafromAlarmNo(L1%, L2&, pAlmList) <> 0 Then
                If mclsDisableList.CountMatch(pAlmList.lngAlmID, E_NumericCompareType.enct_Equal) < 1 Then
                    Call mclsDisableList.Add(pAlmList.lngAlmID)
                End If
            End If
        Next L2&
    Next L1%
    ' <***

    ' SV更新
    Call g_clsStatusCtrl.ExecUpdateALID
    
    ' 保存
    If Not mclsDisableList.SaveToFile(MDEF_LIST_FILE) Then
        Call g_clsSemiControl.LogPrint("AlarmControl.zfunSetAllAlarmDisable: can not save alarm filter file", True)
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunSetAllAlarmDisable = lngRet
Exit Function

ErrFunc:
    Call g_clsSemiControl.LogPrint("AlarmControl.zfunSetAllAlarmDisable: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zsubSeqAlarmEnableDisable
' 機  能：HOSTからﾀｰﾐﾅﾙ表示ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqAlarmEnableDisable(ByRef lngSeqHandle As Long)

    Dim lngAck      As Long
    Dim lngALID     As Long
    Dim lngALED     As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pList       As New StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s5f3 受信完了
                        
                        Call pList.Clear
                    
                        ' ALEDとALID取得
                        lngALED = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ALED).Value
                        lngALID = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ALID).Value
                        
                        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: alarm setting notification ALED:" & Trim(CStr(lngALED)) & " ALID:" & Trim(CStr(lngALID)))
                        
                        ' 設定更新
                        If Not pOpal.LBitGet(lngALED, 7) Then
                            ' Disable
                            If lngALID = 0 Then
                                lngAck = zfunSetAllAlarmDisable
                            Else
                                Me.AlarmEnable(lngALID) = False
                                lngAck = 0
                            End If
                            
                        ElseIf pOpal.LBitGet(lngALED, 7) Then
                            ' Enable
                            If lngALID = 0 Then
                                Call mclsDisableList.Clear
                                If Not mclsDisableList.SaveToFile(MDEF_LIST_FILE) Then
                                    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable:??????????????ｫOｦs､｣･i", True)
                                    lngAck = 1
                                Else
                                    ' SVｧs
                                    Call g_clsStatusCtrl.ExecUpdateALID
                                    lngAck = 0
                                End If
                            Else
                                Me.AlarmEnable(lngALID) = True
                                lngAck = 0
                            End If
                            
                        Else
                            ' 未知の操作
                            Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: alarm setting notification (unknown operation)", True)
                            lngAck = 1
                        End If
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' ACKC5 ｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKC5).Value = lngAck
            
                        Set pSFD = Nothing
                        
                        ' s5f4を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s5f3 受信失敗
                        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s5f4 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s5f4 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmEnableDisable: excepton[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CreateAlarmReport
' 機  能：新たなｱﾗｰﾑ報告ｼｰｹﾝｽを追加する
' 引  数：StringListClass : ﾊﾟﾗﾒｰﾀﾘｽﾄ
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  0以下:異常  1～:生成されたｼｰｹﾝｽのﾊﾝﾄﾞﾙ (複数同時生成の場合、先頭のもの)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CreateAlarmReport(ByRef pArgList As StringListClass) As Long
    
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngALID     As Long
    Dim lngHndlSeq  As Long
    Dim strLog      As String
    Dim strEvt      As String
    Dim pSFD        As StreamFunctionUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pOpal       As New OpalClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
        Call g_clsSemiControl.LogPrint("AlarmControl.CreateAlarmReport: omit sequence generation in OFF-LINE state")
        lngRet = 0
        GoTo ExitFunc
    End If
        

    Call g_clsSemiControl.LogPrint("AlarmControl.CreateAlarmReport: Alarm report ALCD: " & pArgList.Strings(0) & " ALID:" & pArgList.Strings(1) & " ALTX='" & pArgList.Strings(2) & "'")
    
    lngALID = pOpal.CLngDef(pArgList.Strings(1))
    If Not Me.AlarmEnable(lngALID) Then
        Call g_clsSemiControl.LogPrint("AlarmControl.CreateAlarmReport: Abbreviated report of invalidation alarm ALID: " & pArgList.Strings(1))
        lngRet = 0
        GoTo ExitFunc
    End If
    
    strLog = "[AlarmReportSend Event]"
    strEvt = MDEF_SEQNAME_AlarmReportSend
    GoSub CreateAlarmReport_MakeSeq
    
    ' ｱｲﾃﾑｾｯﾄ
    pSEQ.StepByIndex(0).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ALCD).Value = pOpal.CLngDef(pArgList.Strings(0))
    pSEQ.StepByIndex(0).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ALID).Value = pOpal.CLngDef(pArgList.Strings(1))
    pSEQ.StepByIndex(0).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ALTX).Value = pArgList.Strings(2)
    
    ' ｼｰｹﾝｽを起動状態にｾｯﾄ
    pSEQ.prStep = 0
    pSEQ.TimerSeq.Limit = 0 ' T3超過のみなのでｼｰｹﾝｽﾀｲﾑｱｳﾄは不要
    Call pSEQ.StepByIndex(0).prSFUnit.StatusSet(E_SFStatus.est_SendWait)

    ' 戻り値(ｼｰｹﾝｽﾊﾝﾄﾞﾙ)をｾｯﾄして完了
    lngAns = lngHndlSeq
    
    ' 生成結果ﾛｸﾞ
    If 0 <= lngAns Then
        strLog = "AlarmControl.CreateAlarmReport:" & strLog & " generation sequence handle <" & Trim(CStr(lngAns)) & ">"
        Call g_clsSemiControl.LogPrint(strLog)
        Call g_clsSemiControl.ChargeEvent(lngAns)
        
    Else
        strLog = "AlarmControl.CreateAlarmReport:" & strLog & " reason for sequence generation failure reason: " & Trim(CStr(lngAns))
        Call g_clsSemiControl.LogPrint(strLog, True)
    End If
    
    lngRet = lngAns
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    CreateAlarmReport = lngRet
Exit Function

ErrFunc:
    lngRet = -1
    Call g_clsSemiControl.LogPrint("AlarmControl.CreateAlarmReport: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

CreateAlarmReport_MakeSeq:
    ' ｼｰｹﾝｽの生成
    lngHndlSeq = g_clsSemiControl.SessionCtrl.ExecSequenceCreate(strEvt)
    If lngHndlSeq <= 0 Then
        Call g_clsSemiControl.LogPrint("AlarmControl.CreateAlarmReport: sequence generation error[SEQ:" & strEvt & " 結果:" & Trim(CStr(lngHndlSeq)) & "]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽにｱﾀｯﾁ
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngHndlSeq)
    If pSEQ Is Nothing Then
        Call g_clsSemiControl.LogPrint("AlarmControl.CreateAlarmReport: sequence reference not possible [SEQ:" & strEvt & "]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｽﾃｯﾌﾟの存在確認
    If (pSEQ.StepByIndex(0) Is Nothing) Then
        Call g_clsSemiControl.LogPrint("AlarmControl.CreateAlarmReport: sequence step reference not possible [SEQ:" & strEvt & " STEP:0]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
Return
    
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：AlarmEnable
' 引   数：Long : ｱﾗｰﾑID
' 入   力：ｱﾗｰﾑの有効/無効
' ===========================================================================
Public Property Let AlarmEnable(ByVal lngALID As Long, ByVal blnEnable As Boolean)

    Dim lngLp       As Long
    Dim blnFlush    As Boolean
    
    
    blnFlush = False
    
    If blnEnable Then
        If Not Me.AlarmEnable(lngALID) Then
            lngLp = 0
            Do While (lngLp < mclsDisableList.Count)
                If mclsDisableList.Numeric(lngLp) = lngALID Then
                    blnFlush = True
                    Call mclsDisableList.Delete(lngLp)
                    Exit Do
                End If
                lngLp = lngLp + 1
            Loop
        End If
    Else
        If Me.AlarmEnable(lngALID) Then
            blnFlush = True
            Call mclsDisableList.Add(lngALID)
        End If
    End If
    
    If blnFlush Then
        
        ' SV更新
        Call g_clsStatusCtrl.ExecUpdateALID
        
        ' 保存
        If Not mclsDisableList.SaveToFile(MDEF_LIST_FILE) Then
            Call g_clsSemiControl.LogPrint("AlarmControl.AlarmEnable: can not write alarm filter file", True)
        End If
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：AlarmEnable
' 引   数：Long : ｱﾗｰﾑID
' 出   力：ｱﾗｰﾑの有効/無効
' ===========================================================================
Public Property Get AlarmEnable(ByVal lngALID As Long) As Boolean

    Dim blnRet  As Boolean
    
    
    blnRet = False
    If mclsDisableList.CountMatch(lngALID, E_NumericCompareType.enct_Equal) < 1 Then
        ' ﾌｨﾙﾀｰにALIDなし(という事は有効)
        blnRet = True
    Else
        ' ﾌｨﾙﾀｰにALIDが存在(無効化されている)
        blnRet = False
    End If
    
    AlarmEnable = blnRet
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ProcessEvent
' 機  能：ｲﾍﾞﾝﾄの推移を受け取る
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  (処理した場合は0として返す)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ProcessEvent(ByRef lngSeqHandle As Long)

    Dim strName As String


    If (g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle) Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TerminalControl.ProcessEvent: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        Case UCase(MDEF_SEQNAME_AlarmReportSend)
            Call zsubSeqAlarmReportSend(lngSeqHandle)

        Case UCase(MDEF_SEQNAME_AlarmEnableDisable)
            Call zsubSeqAlarmEnableDisable(lngSeqHandle)

        Case UCase(MDEF_SEQNAME_AlarmListRequest)
            Call zsubSeqAlarmListRequest(lngSeqHandle)

        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqAlarmReportSend
' 機  能：ｱﾗｰﾑ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqAlarmReportSend(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim pSEQ    As MessageSequenceUnit
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmReportSend: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s5f1 送信完了
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s5F1 送信失敗
                    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmReportSend: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s5f1/2 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmReportSend: transaction failure" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s5f2 受信完了
                    lngSeqHandle = -1
                            
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s5f2 受信失敗
                    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmReportSend: reception failure:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmReportSend: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmReportSend: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("AlarmControl.zsubSeqAlarmReportSend: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecInitialize
' 機  能：初期化
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecInitialize() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim lngLp   As Long
    Dim lngCt   As Long
    Dim blnFlag As Boolean
    Dim pLog    As New StringListClass
    
    
    lngRet = -1
    
    ' ｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗの起動確認
    If (g_clsEventCtrl Is Nothing) Then
        lngRet = -2     ' ｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗ未起動
        GoTo ExitFunc
    End If
        
    
    ' ｽﾃｰﾀｽｺﾝﾄﾛｰﾗの起動確認
    If (g_clsStatusCtrl Is Nothing) Then
        lngRet = -3     ' ｽﾃｰﾀｽｺﾝﾄﾛｰﾗ未起動
        GoTo ExitFunc
    End If
    
    
    ' ｾｯｼｮﾝ設定ﾃﾞｰﾀを取得
    Call SEMILIB_ConfigMemGet(mtypSessionConfig)
    
    
    ' ﾏｽｸﾌｧｲﾙを読む
    If Not mclsDisableList.LoadFromFile(MDEF_LIST_FILE) Then
        ' ﾏｽｸﾌｧｲﾙは読めなくても既定値で続行させる
        Call mclsDisableList.Clear
        Call g_clsSemiControl.LogPrint("AlarmControl.ExecInitialize:Failed to initialize alarm filter file (By default, all alarms are enabled and processing continues)", True)
    Else
        ' 重複検査
        lngLp = 0
        Do While (lngLp < mclsDisableList.Count)
            blnFlag = False
            lngCt = 0
            Do While (lngCt < mclsDisableList.Count)
                If lngLp <> lngCt Then
                    If mclsDisableList.Numeric(lngLp) = mclsDisableList.Numeric(lngCt) Then
                        ' 重複
                        blnFlag = True
                        Call g_clsSemiControl.LogPrint("AlarmControl.ExecInitialize: delete duplicate list of alarm filter files" & Trim(CStr(mclsDisableList.Numeric(lngCt))) & "]", True)
                        Call mclsDisableList.Delete(lngCt)
                        Exit Do
                    End If
                End If
                lngCt = lngCt + 1
            Loop
            
            If Not blnFlag Then
                lngLp = lngLp + 1
            End If
        Loop
        
        Call pLog.Clear
        Call pLog.Add("AlarmControl.ExecInitialize: set number alarm filter [" & Trim(CStr(mclsDisableList.Count)) & "]")
        
        lngLp = 0
        Do While (lngLp < mclsDisableList.Count)
            Call pLog.Add("ALID:" & Trim(CStr(mclsDisableList.Numeric(lngLp))))
            lngLp = lngLp + 1
        Loop
        Call g_clsSemiControl.LogPrintEx(pLog)
        
    End If
    
    ' SV更新
    Call g_clsStatusCtrl.ExecUpdateALID

    lngRet = 0
    
ExitFunc:
    ExecInitialize = lngRet
End Function

' AlarmID
Public Property Let AlarmID(ByVal lngAlarmID As Long)
    
    m_lngAlarmID = lngAlarmID
    
End Property

Public Property Get AlarmID() As Long
    
    AlarmID = m_lngAlarmID
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    ' 特に処理なし
    
End Sub

