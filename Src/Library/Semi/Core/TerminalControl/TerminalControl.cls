VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TerminalControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾀｰﾐﾅﾙ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：TerminalControl.cls
' ﾌｧｲﾙの説明：ﾀｰﾐﾅﾙ表示制御機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/13 By T.Tometsuka. 設計
'                       Rev 00      2009/03/26 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/04/01 By T.Tometsuka. ﾓﾆﾀｰ通知組み込み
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

' ｼｰｹﾝｽの定義名
Private Const MDEF_SEQNAME_TerminalRequest      As String = "TerminalRequest"       ' 装置主導のﾀｰﾐﾅﾙ処理
Private Const MDEF_SEQNAME_TerminalDisplay      As String = "TerminalDisplay"       ' HOST主導のﾀｰﾐﾅﾙ処理
Private Const MDEF_SEQNAME_TerminalDisplayMulti As String = "TerminalDisplayMulti"  ' HOST主導のﾀｰﾐﾅﾙ処理(Multi)

' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_ITEMNAME_TID                 As String = "TID"       ' Terminal ID
Private Const MDEF_ITEMNAME_TEXT                As String = "TEXT"      ' Text
Private Const MDEF_ITEMNAME_ACKC10              As String = "ACKC10"    ' Acknowledge
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mtypSessionConfig               As T_SEMI_SessionConfigType ' ｾｯｼｮﾝ設定ﾃﾞｰﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CreateTerminalRequest
' 機  能：新たなﾀｰﾐﾅﾙ表示ｼｰｹﾝｽを追加する
' 引  数：StringListClass : ﾊﾟﾗﾒｰﾀﾘｽﾄ
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  0以下:異常  1～:生成されたｼｰｹﾝｽのﾊﾝﾄﾞﾙ (複数同時生成の場合、先頭のもの)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CreateTerminalRequest(ByRef pArgList As StringListClass) As Long
    
    Dim lngRet      As Long
    Dim lngAns      As Long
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
        Call g_clsSemiControl.LogPrint("TerminalControl.CreateTerminalRequest: omit sequence generation in OFF-LINE state")
        lngRet = 0
        GoTo ExitFunc
    End If
        

    Call g_clsSemiControl.LogPrint("TerminalControl.CreateTerminalRequest: terminal display report TID: " & pArgList.Strings(0) & " TEXT='" & pArgList.Strings(1) & "'")
    
    strLog = "[TerminalRequest Event] "
    strEvt = MDEF_SEQNAME_TerminalRequest
    GoSub CreateTerminalRequest_MakeSeq
    
    ' ｱｲﾃﾑｾｯﾄ
    pSEQ.StepByIndex(0).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TID).Value = pOpal.CLngDef(pArgList.Strings(0))
    pSEQ.StepByIndex(0).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TEXT).Value = pArgList.Strings(1)
    
    ' ｼｰｹﾝｽを起動状態にｾｯﾄ
    pSEQ.prStep = 0
    pSEQ.TimerSeq.Limit = 0 ' T3超過のみなのでｼｰｹﾝｽﾀｲﾑｱｳﾄは不要
    Call pSEQ.StepByIndex(0).prSFUnit.StatusSet(E_SFStatus.est_SendWait)

    ' 戻り値(ｼｰｹﾝｽﾊﾝﾄﾞﾙ)をｾｯﾄして完了
    lngAns = lngHndlSeq
    
    ' 生成結果ﾛｸﾞ
    If 0 <= lngAns Then
        strLog = "TerminalControl.CreateTerminalRequest:" & strLog & "generation sequence handle <" & Trim(CStr(lngAns)) & ">"
        Call g_clsSemiControl.LogPrint(strLog)
        Call g_clsSemiControl.ChargeEvent(lngAns)
    Else
        strLog = "TerminalControl.CreateTerminalRequest:" & strLog & "reason for nonsequence generation: " & Trim(CStr(lngAns))
        Call g_clsSemiControl.LogPrint(strLog, True)
    End If
    
    lngRet = lngAns
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    CreateTerminalRequest = lngRet
Exit Function

ErrFunc:
    lngRet = -1
    Call g_clsSemiControl.LogPrint("TerminalControl.CreateTerminalRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

CreateTerminalRequest_MakeSeq:
    ' ｼｰｹﾝｽの生成
    lngHndlSeq = g_clsSemiControl.SessionCtrl.ExecSequenceCreate(strEvt)
    If lngHndlSeq <= 0 Then
        Call g_clsSemiControl.LogPrint("TerminalControl.CreateTerminalRequest: sequence generation error [SEQ: " & strEvt & "result:" & Trim(CStr(lngHndlSeq)) & "]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽにｱﾀｯﾁ
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngHndlSeq)
    If pSEQ Is Nothing Then
        Call g_clsSemiControl.LogPrint("TerminalControl.CreateTerminalRequest: sequence reference not possible [SEQ:" & strEvt & "]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｽﾃｯﾌﾟの存在確認
    If (pSEQ.StepByIndex(0) Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TerminalControl.CreateTerminalRequest: sequence step reference not possible [SEQ:" & strEvt & " STEP:0]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
Return
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ProcessEvent
' 機  能：ｲﾍﾞﾝﾄの推移を受け取る
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  (処理した場合は0として返す)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ProcessEvent(ByRef lngSeqHandle As Long)

    Dim strName As String


    If (g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle) Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TerminalControl.ProcessEvent: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        ' 装置主導のﾀｰﾐﾅﾙ処理 (S10F1)
        Case UCase(MDEF_SEQNAME_TerminalRequest)
            Call zsubSeqTerminalRequest(lngSeqHandle)

        ' HOST主導のﾀｰﾐﾅﾙ処理 (S10F3)
        Case UCase(MDEF_SEQNAME_TerminalDisplay)
            Call zsubSeqTerminalDisplaySingle(lngSeqHandle)
        
        '  HOST主導のﾀｰﾐﾅﾙ処理(Multi) (S10F5)
        Case UCase(MDEF_SEQNAME_TerminalDisplayMulti)
            Call zsubSeqTerminalDisplay(lngSeqHandle)
        
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqTerminalRequest
' 機  能：装置主導のﾀｰﾐﾅﾙ表示ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqTerminalRequest(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim pSEQ    As MessageSequenceUnit
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s10f1 送信完了
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s10F1 送信失敗
                    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s10f1/2 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalRequest: transaction failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s10f2 受信完了
                    lngSeqHandle = -1
                            
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s10f2 受信失敗
                    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalRequest: receive failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqTerminalDisplay
' 機  能：HOSTからﾀｰﾐﾅﾙ表示ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqTerminalDisplay(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAck      As Long
    Dim lngTID      As Long
    Dim strText     As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pList       As New StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s10f5 受信完了
                        
                        Call pList.Clear
                    
                        ' TIDとTEXT取得
                        lngTID = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TID).Value
                        Call pList.Add(Trim(CStr(lngTID)))
                        If 0 < .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TEXT).Count Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TEXT).Count)
                                Call pList.Add(Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TEXT).Value(lngLp)))
                                lngLp = lngLp + 1
                            Loop
                        End If
                                
                        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: terminal display notification TIDD: " & pList.Strings(0) & " TEXT='" & pList.Strings(1) & "'")
                        
                        ' ﾓﾆﾀｰへ通知
                        lngAck = RecvTermCommand(pList)
                        
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' ACKC10ｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKC10).Value = lngAck
            
                        Set pSFD = Nothing
                        
                        ' s10f6を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s10f5 受信失敗
                        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s10f6 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s10f6 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqTerminalDisplaySingle
' 機  能：HOSTからﾀｰﾐﾅﾙ表示ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqTerminalDisplaySingle(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAck      As Long
    Dim lngTID      As Long
    Dim strText     As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pList       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s10f3 受信完了
                        
                        Call pList.Clear
                    
                        ' TIDとTEXT取得
                        lngTID = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TID).Value
                        strText = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TEXT).Value)

                        Call pList.Add(Trim(CStr(lngTID)))
                        Call pList.Add(strText)
                        
                        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: terminal display notification TID: " & pList.Strings(0) & " TEXT='" & pList.Strings(1) & "'")
                        
                        ' ﾓﾆﾀｰへ通知
                        lngAck = RecvTermCommandSingle(pList)
                        
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: SFD not referenceable" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' ACKC10ｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKC10).Value = lngAck
            
                        Set pSFD = Nothing
                        
                        ' s10f4 を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s10f3 受信失敗
                        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s10f4 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s10f4 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("TerminalControl.zsubSeqTerminalDisplay: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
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
    
    
    lngRet = -1
    
    ' ｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗの起動確認
    If (g_clsEventCtrl Is Nothing) Then
        lngRet = -2     ' ｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗ未起動
        GoTo ExitFunc
    End If
        
    
    ' ｾｯｼｮﾝ設定ﾃﾞｰﾀを取得
    Call SEMILIB_ConfigMemGet(mtypSessionConfig)
    
    
    lngRet = 0
    
ExitFunc:
    ExecInitialize = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    ' 特に処理なし
    
End Sub

