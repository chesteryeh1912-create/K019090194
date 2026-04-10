VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProcessManagementControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾌﾟﾛｾｽｼﾞｮﾌﾞ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：ProcessManagementControl.cls
' ﾌｧｲﾙの説明：ﾌﾟﾛｾｽ制御機能を提供するﾓｼﾞｭｰﾙ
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
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ｼｰｹﾝｽの定義名
Private Const MDEF_SEQNAME_PRJobCreateEnh           As String = "PRJobCreateEnh"    ' ﾌﾟﾛｾｽｼﾞｮﾌﾞ生成要求
Private Const MDEF_SEQNAME_PRJCommandRequest        As String = "PRJCommandRequest" ' ﾌﾟﾛｾｽｼﾞｮﾌﾞｺﾏﾝﾄﾞ要求
Private Const MDEF_SEQNAME_PRJobMultiCreate         As String = "PRJobMultiCreate"  ' ﾌﾟﾛｾｽｼﾞｮﾌﾞ生成要求
Private Const MDEF_SEQNAME_PRJobEventNotify         As String = "PRJobEventNotify"  ' ﾌﾟﾛｾｽｼﾞｮﾌﾞｲﾍﾞﾝﾄ報告
Private Const MDEF_SEQNAME_PRGetSpace               As String = "PRGetSpace"        ' ﾌﾟﾛｾｽｼﾞｮﾌﾞ生成ｽﾍﾟｰｽ取得
Private Const MDEF_SEQNAME_CJCommandRequestA        As String = "CJCommandRequestA" ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞｺﾏﾝﾄﾞ要求
Private Const MDEF_SEQNAME_CJCommandRequestB        As String = "CJCommandRequestB" ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞｺﾏﾝﾄﾞ要求

' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount                As String = "ListCount"         ' LIST数
Private Const MDEF_ITEMNAME_PREVENTID               As String = "PREVENTID"         ' 状態変化イベント
Private Const MDEF_ITEMNAME_TIMESTAMP               As String = "TIMESTAMP"         ' 日付
Private Const MDEF_ITEMNAME_PRJOBID                 As String = "PRJOBID"           ' プロセスジョブ識別子
Private Const MDEF_ITEMNAME_PRCMDNAME               As String = "PRCMDNAME"         ' プロセスジョブコマンド名称
Private Const MDEF_ITEMNAME_OID                     As String = "OID"               ' Carrier 識別子
Private Const MDEF_ITEMNAME_O                       As String = "O"                 ' Carrier 属性
Private Const MDEF_ITEMNAME_OID2                    As String = "OID2"              ' Carrier 識別子
Private Const MDEF_ITEMNAME_O2                      As String = "O2"                ' Carrier 属性
Private Const MDEF_ITEMNAME_OID3                    As String = "OID3"              ' Carrier 識別子
Private Const MDEF_ITEMNAME_O3                      As String = "O3"                ' Carrier 属性
Private Const MDEF_ITEMNAME_OID4                    As String = "OID4"              ' Carrier 識別子
Private Const MDEF_ITEMNAME_O4                      As String = "O4"                ' Carrier 属性
Private Const MDEF_ITEMNAME_DATAID                  As String = "DATAID"            ' Data ID
Private Const MDEF_ITEMNAME_MF                      As String = "MF"                ' ユニット識別子
Private Const MDEF_ITEMNAME_CARRIERID               As String = "CARRIERID"         ' Carrier ID
Private Const MDEF_ITEMNAME_MID                     As String = "MID"               ' Wafer ID & GlassID
Private Const MDEF_ITEMNAME_PRRECIPEMENTHOD         As String = "PRRECIPEMENTHOD"   ' レシピ特殊処理メソッド
Private Const MDEF_ITEMNAME_PRRECIPEMETHOD          As String = "PRRECIPEMETHOD"    ' レシピ特殊処理メソッド
Private Const MDEF_ITEMNAME_RCPSPEC                 As String = "RCPSPEC"           ' レシピ指定子
Private Const MDEF_ITEMNAME_TPPID                 As String = "RCPPARNM"           ' レシピ指定子' 20210811
Private Const MDEF_ITEMNAME_TPPIDVALUE                As String = "RCPPARVAL"           ' レシピ指定子' 20210811

Private Const MDEF_ITEMNAME_PRPROCESSSTART          As String = "PRPROCESSSTART"    ' プロセス開始メソッド
Private Const MDEF_ITEMNAME_CTLJOBID                As String = "CTLJOBID"          ' Control JOB ID
Private Const MDEF_ITEMNAME_CTLJOBCMD               As String = "CTLJOBCMD"         ' Control JOB Command
Private Const MDEF_ITEMNAME_ACKA                    As String = "ACKA"              ' 確認コード
Private Const MDEF_ITEMNAME_ERRCODE                 As String = "ERRCODE"           ' エラー確認コード
Private Const MDEF_ITEMNAME_ERRTEXT                 As String = "ERRTEXT"           ' エラー内容
Private Const MDEF_ITEMNAME_PRJOBSPACE              As String = "PRJOBSPACE"        ' 生成可能なプロセスジョブの数
Private Const MDEF_ITEMNAME_CPNAME                  As String = "CPNAME"            ' CPNAME
Private Const MDEF_ITEMNAME_CPVAL                   As String = "CPVAL"             ' CPVAL
Private Const MDEF_ITEMNAME_SLOTID                  As String = "SLOTID"            ' SLOTID
Private Const MDEF_VARNAME_ListCount1               As String = "ListCount1"       ' LIST数
Private Const MDEF_VARNAME_ListCount2               As String = "ListCount2"       ' LIST数
Private Const MDEF_DLISTNAME_ListCount1             As String = "DListCount1"      ' ﾀﾞｲﾅﾐｯｸLIST数
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mtypSessionConfig               As T_SEMI_SessionConfigType ' ｾｯｼｮﾝ設定ﾃﾞｰﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ProcessEvent
' 機  能：ｲﾍﾞﾝﾄの推移を受け取る
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  (処理した場合は0として返す)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ProcessEvent(ByRef lngSeqHandle As Long)

    Dim strName As String


    If (g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle) Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.ProcessEvent:不明なシーケンスハンドル [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        ' ﾌﾟﾛｾｽｼﾞｮﾌﾞｺﾏﾝﾄﾞ要求 (S16F5)
        Case UCase(MDEF_SEQNAME_PRJCommandRequest)
            ' Infineon Doresen 不使用
            Call zsubSeqProcessJobCmdRequest(lngSeqHandle)    'steven 20170727 [s16f5]
            
        ' ﾌﾟﾛｾｽｼﾞｮﾌﾞｲﾍﾞﾝﾄ報告 (S16F9)
        Case UCase(MDEF_SEQNAME_PRJobEventNotify)
            ' Infineon Doresen 不使用
            
        ' ﾌﾟﾛｾｽｼﾞｮﾌﾞ生成要求 (S16F11)
        Case UCase(MDEF_SEQNAME_PRJobCreateEnh)
            ' Infineon Doresen 不使用
                    
        ' ﾌﾟﾛｾｽｼﾞｮﾌﾞ生成要求 (S16F15)
        Case UCase(MDEF_SEQNAME_PRJobMultiCreate)
            Call zsubSeqProcessJobMultiCreate(lngSeqHandle)
        
        ' ﾟﾛｾｽｼﾞｮﾌﾞ生成ｽﾍﾟｰｽ取得 (S16F21)
        Case UCase(MDEF_SEQNAME_PRGetSpace)
            Call zsubSeqPRGetSpace(lngSeqHandle)
                    
        ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞｺﾏﾝﾄﾞ要求 (S16F27)
        Case UCase(MDEF_SEQNAME_CJCommandRequestA)
            Call zsubSeqCJCommandRequestA(lngSeqHandle)
            
        ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞｺﾏﾝﾄﾞ要求 (S16F27)
        Case UCase(MDEF_SEQNAME_CJCommandRequestB)
            Call zsubSeqCJCommandRequestB(lngSeqHandle)
            
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub


'steven 20170727 top [s16f5]
' ---------------------------------------------------------------------------
' 関数名：zsubSeqProcessJobCmdRequest(S16F5)
' 機  能：プロセスジョブコマンド要求を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqProcessJobCmdRequest(ByRef lngSeqHandle As Long)

    Dim blnAck          As Boolean
    Dim lngLp           As Long
    Dim lngAns          As Long
    Dim lngCount        As Long
    Dim intErrCode      As Integer
    Dim strPRJobID      As String
    Dim strErrText      As String
    Dim strDataID       As String
    Dim intMF           As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pVal            As StringListClass
    Dim pErrCode        As StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pVal = New StringListClass
    Set pErrCode = New StringListClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCmdRequest:不明なシーケンスハンドル [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理


    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCmdRequest:シーケンス不正 " & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s16f5 受信完了

                        ' Data ID ("PJR" 固定)
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_DATAID).Value)

                        ' Process Job ID
                        strPRJobID$ = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Value
                        Call pVal.Add(strPRJobID$)
                        
                        ' Process Job Command
                        Call pVal.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PRCMDNAME).Value))
                                                
                        ' ｺﾏﾝﾄﾞ実施
                        Call pVal.SetTrim

                        blnAck = RecvProcessJobCommandRequest(pVal, pErrCode)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCmdRequest:SFD参照不可 " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ


                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Value = strPRJobID$
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKA).Value = blnAck
                        pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 0

                        lngCount& = pErrCode.Count
                        If lngCount& > 0 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = lngCount&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Resize(lngCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Resize(lngCount&)
                            
                            ' エラーコードとエラーテキストを設定する
                            For lngLp& = 0 To lngCount& - 1
                            
                                intErrCode% = CInt(pErrCode.Strings(lngLp&))
                                strErrText$ = Get_HostErrCodeToText(intErrCode%)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Value(lngLp&) = intErrCode%
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Value(lngLp&) = strErrText$
                                
                            Next lngLp&

                        End If
                        
                        Set pSFD = Nothing

                        ' s16f6を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s16f5 受信失敗
                        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCmdRequest:受信失敗:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s16f6 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s16f6 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCmdRequest:送信失敗:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCmdRequest:ステップ状態不明 [" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCmdRequest:シーケンス完了 [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pVal = Nothing
    Set pErrCode = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCmdRequest:例外 [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub
'steven 20170727 down

' PeerGroup社製 DiDaCTｼﾐｭﾚｰﾀに合わせる
' ---------------------------------------------------------------------------
' 関数名：zsubSeqProcessJobMultiCreate(S16F15)
' 機  能：プロセスジョブ生成を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqProcessJobMultiCreate(ByRef lngSeqHandle As Long)
    
    Dim blnAck          As Boolean
    Dim lngLp           As Long
    Dim lngLp2          As Long
    Dim lngAns          As Long
    Dim lngCount        As Long
    Dim lngListCount1   As Long
    Dim lngListCount2   As Long
    Dim lngSlotIndex    As Long
    Dim intErrCode      As Integer
    Dim strPRJobID      As String
    Dim strErrText      As String
    Dim strSlotID       As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pListCount2     As StringListClass
    Dim pPRJOBID        As StringListClass
    Dim pMF             As StringListClass
    Dim pCarrierID      As StringListClass
    Dim pSlotID()       As StringListClass
    Dim pSlotIDList     As StringListClass
    Dim pPRRecipeMethod As StringListClass
    Dim pRcpSpec        As StringListClass
    Dim pPRProcessStart As StringListClass
    Dim pErrCode        As StringListClass
    Dim pTPPID        As StringListClass ' 20210811
    Dim pTPPIDVALUE        As StringListClass ' 20210811
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngSlotIndex = 0
    Set pErrCode = New StringListClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)

    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobMultiCreate:不明なシーケ?スハ?ド? [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    ' ｲﾍﾞﾝ?????
    Select Case pSEQ.prStep

        Case 0

            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobMultiCreate:シーケ?ス不正 " & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s16f15 受信完了
                        
                        ' ListCount1
                        lngListCount1& = CLng(.prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount1).Value)

                        If lngListCount1 > 0 Then
                        
                            Set pPRJOBID = New StringListClass
                            Set pMF = New StringListClass
                            Set pCarrierID = New StringListClass
                            Set pListCount2 = New StringListClass
                            Set pPRRecipeMethod = New StringListClass
                            Set pRcpSpec = New StringListClass
                            Set pPRProcessStart = New StringListClass
                            Set pSlotIDList = New StringListClass
                            Set pTPPID = New StringListClass ' 20210811
                            Set pTPPIDVALUE = New StringListClass ' 20210811
                            ReDim pSlotID(0 To lngListCount1 - 1) As StringListClass

                            For lngLp = 0 To lngListCount1 - 1
                                Set pSlotID(lngLp) = New StringListClass
                            Next lngLp
                            
                            For lngLp = 0 To lngListCount1& - 1
                                ' Process Job ID
                                Call pPRJOBID.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Value(lngLp)))
                                
                                ' MF (13=キ??ア単位)
                                Call pMF.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_MF).Value(lngLp)))
                                
                                ' LP CarrierID
                                Call pCarrierID.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERID).Value(lngLp)))
                                                                                                                                                                                                                                    
                                ' ListCount2
                                lngListCount2& = CLng(.prSFUnit.ListDynamic.ListVal(MDEF_DLISTNAME_ListCount1, lngLp))
                                Call pListCount2.Add(CStr(lngListCount2&))
                                                                                                                                                                                                                                 
                                ' SlotID
                                If lngListCount2& > 0 Then

                                    For lngLp2 = 0 To lngListCount2& - 1
                                        strSlotID$ = CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SLOTID).Value(lngSlotIndex))
                                        Call pSlotID(lngLp).Add(strSlotID$)
                                        lngSlotIndex = lngSlotIndex + 1
                                        '
                                        Call pSlotIDList.Add(strSlotID$)    ' SlotID
                                    Next lngLp2

                                End If
                                                                                                                                                                                                                                    
                                ' ?シピ特殊???ソッド
                                Call pPRRecipeMethod.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PRRECIPEMETHOD).Value(lngLp)))
                                                        
                                ' ?シピ指定子
                                Call pRcpSpec.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_RCPSPEC).Value(lngLp)))
                                                                                                                
                                ' 20210811 tuning 20230317
                                If (CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TPPID).Value(lngLp))) <> "" Then
                                    Call pTPPID.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TPPID).Value(lngLp)))
                                    Call pTPPIDVALUE.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TPPIDVALUE).Value(lngLp))) ' pTPPIDVALUE
                                End If

                                ' プ?セス開始?ソッド
                                Call pPRProcessStart.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PRPROCESSSTART).Value(lngLp))
                                
                            Next lngLp
                        
                        End If

                        ' ｺﾏﾝﾄ??{
                        Call pPRJOBID.SetTrim
                        ' allen 20210811
                        '                        blnAck = RecvProcessJobMultiCreate(lngListCount1, pPRJOBID, pMF, pCarrierID, _
                        '                                                            pListCount2, pSlotIDList, pSlotID(), pPRRecipeMethod, _
                        '                                                            pRcpSpec, pPRProcessStart, pErrCode) ', pTPPID, pTPPIDVALUE)
                                                            
                        blnAck = RecvProcessJobMultiCreate(lngListCount1, pPRJOBID, pMF, pCarrierID, pListCount2, pSlotIDList, pSlotID(), pPRRecipeMethod, pRcpSpec, pPRProcessStart, pErrCode, pTPPID, pTPPIDVALUE)
                        '***>
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝ???ｪｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit

                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobMultiCreate:SFD参照不可 " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯ?
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKA).Value = blnAck

                        If blnAck Then
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount1).Value = lngListCount1
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Clear
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Resize (lngListCount1)

                            For lngLp& = 0 To lngListCount1 - 1
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Value(lngLp&) = pPRJOBID.Strings(lngLp&)
                            Next lngLp&

                        Else
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount1).Value = 0
                        End If

                        lngCount& = pErrCode.Count

                        If lngCount& > 0 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount2).Value = lngCount&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Resize(lngCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Resize(lngCount&)
                            
                            ' エ?ーコードとエ?ーテキストを設定する
                            For lngLp& = 0 To lngCount& - 1
                            
                                intErrCode% = CInt(pErrCode.Strings(lngLp&))
                                strErrText$ = Get_HostErrCodeToText(intErrCode%)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Value(lngLp&) = intErrCode%
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Value(lngLp&) = strErrText$
                                
                            Next lngLp&

                        End If
                        
                        Set pSFD = Nothing

                        ' s16f16を?信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)

                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s16f15 受信失敗
                        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobMultiCreate:受信失敗:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If

            End With

        Case 1

            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s16f16 ?信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s16f16 ﾄﾗﾝｻﾞｸｼｮ??s
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobMultiCreate:?信失敗:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobMultiCreate:ステップ状態不明 [" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:

    If lngSeqHandle <> -1 Then
        ' ??後、継続?のﾊﾝﾄﾞ?(?回も続き?り)
        lngSeqHandle = 0
    Else
        ' ??後、ここで終わりのﾊﾝﾄﾞ?(?回は?りません)
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobMultiCreate:シーケ?ス完了 [" & pSEQ.Name & "]")
    End If
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pPRJOBID = Nothing
    Set pMF = Nothing
    Set pCarrierID = Nothing
    Set pListCount2 = Nothing
    Set pPRRecipeMethod = Nothing
    Set pRcpSpec = Nothing
    Set pPRProcessStart = Nothing
    Set pSlotIDList = Nothing
    Set pTPPID = New StringListClass ' 20210811
    Set pTPPIDVALUE = New StringListClass ' 20210811

    If lngListCount1& > 0 Then

        For lngLp = 0 To lngListCount1& - 1
            Set pSlotID(lngLp) = Nothing
        Next lngLp

    End If

    Erase pSlotID
    Set pErrCode = Nothing
    Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCreateB:例外 [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
    GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqPRGetSpace(S16F21)
' 機  能：プロセスジョブ生成スペース取得
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqPRGetSpace(ByRef lngSeqHandle As Long)
    
    Dim blnAck          As Boolean
    Dim lngLp           As Long
    Dim lngAns          As Long
    Dim lngCount        As Long
    Dim intErrCode      As Integer
    Dim strPRJobID      As String
    Dim strErrText      As String
    Dim strDataID       As String
    Dim intMF           As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pVal            As StringListClass
    Dim pErrCode        As StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pVal = New StringListClass
    Set pErrCode = New StringListClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqPRGetSpace:不明なシーケンスハンドル [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqPRGetSpace:シーケンス不正 " & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s16f21 受信完了
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqPRGetSpace:SFD参照不可 " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' 生成可能なプロセスジョブの数を取得する
                        lngCount = GetPRJobSpace
                        
                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBSPACE).Value = lngCount
                        
                        Set pSFD = Nothing

                        ' s16f22を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s16f21 受信失敗
                        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqPRGetSpace:受信失敗:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s16f22 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s16f22 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqPRGetSpace:送信失敗:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqPRGetSpace:ステップ状態不明 [" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqPRGetSpace:シーケンス完了 [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pVal = Nothing
    Set pErrCode = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobCreate:例外 [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqCJCommandRequestA(S16F27)
' 機  能：コントロールジョブコマンド要求を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqCJCommandRequestA(ByRef lngSeqHandle As Long)

    Dim blnAck          As Boolean
    Dim lngLp           As Long
    Dim lngCount        As Long
    Dim lngAns          As Long
    Dim intErrCode      As Integer
    Dim intListCount    As Integer
    Dim strErrText      As String
    Dim strCtrlJobID    As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pVal            As StringListClass
    Dim pErrCode        As StringListClass
    Dim pCmd            As StringListClass
    Dim pOpal           As OpalClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pVal = New StringListClass
    Set pErrCode = New StringListClass
    Set pCmd = New StringListClass
    Set pOpal = New OpalClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:不明なシーケンスハンドル [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:シーケンス不正 " & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s16f27 受信完了

                        ' Control Job ID
                        strCtrlJobID$ = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CTLJOBID).Value
                        Call pVal.Add(strCtrlJobID$)
                        
                        ' CONTROL JOB Command
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CTLJOBCMD).Value)
                                                                                                                                                                                                                                              
                        ' ｺﾏﾝﾄﾞ実施
                        Call pVal.SetTrim
                        Call pCmd.SetTrim
                        
                        lngAns = RecvControlJobCommandRequest(pCmd, pVal, pErrCode)
                        
                        If lngAns = 0 Then
                            blnAck = True
                        ElseIf lngAns = 1 Then
                            blnAck = False
                        Else
                            ' ﾌｫｰﾏｯﾄ異常
                            GoSub zsubSeqCJCommandRequest_NG
                        End If
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:SFD参照不可 " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKA).Value = blnAck
                        pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 0

                        lngCount& = pErrCode.Count
                        If lngCount& = 1 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 2&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Resize(1&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Resize(1&)
                            
                            ' エラーコードとエラーテキストを設定する
                            intErrCode% = CInt(pErrCode.Strings(0&))
                            strErrText$ = Get_HostErrCodeToText(intErrCode%)
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Value = intErrCode%
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Value = strErrText$
                        End If
                        
                        Set pSFD = Nothing

                        ' s16f28を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s16f27 受信失敗
                        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:受信失敗:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s16f28 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s16f28 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:送信失敗:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:ステップ状態不明 [" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:シーケンス完了 [" & pSEQ.Name & "]")
    End If
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pVal = Nothing
    Set pErrCode = Nothing
    Set pCmd = Nothing
    Set pOpal = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:例外 [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqCJCommandRequest_NG:
    lngAns = g_clsSemiControl.SessionCtrl.ExecDispatchS9TypeA(7, pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.Head)
    If lngAns <> 0 Then
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestA:S9F7送出失敗 理由:" & Trim(CStr(lngAns)), True)
    End If
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqCJCommandRequestB(S16F27)
' 機  能：コントロールジョブコマンド要求を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqCJCommandRequestB(ByRef lngSeqHandle As Long)

    Dim blnAck          As Boolean
    Dim lngLp           As Long
    Dim lngCount        As Long
    Dim lngAns          As Long
    Dim intErrCode      As Integer
    Dim strErrText      As String
    Dim strCtrlJobID    As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pVal            As StringListClass
    Dim pErrCode        As StringListClass
    Dim pCmd            As StringListClass
    Dim pOpal           As OpalClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pVal = New StringListClass
    Set pErrCode = New StringListClass
    Set pCmd = New StringListClass
    Set pOpal = New OpalClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:不明なシーケンスハンドル [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:シーケンス不正 " & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s16f27 受信完了

                        ' Control Job ID
                        strCtrlJobID$ = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CTLJOBID).Value
                        Call pVal.Add(strCtrlJobID$)
                        
                        ' CONTROL JOB Command
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CTLJOBCMD).Value)
                                                                                                                       
                        ' CPNAME
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value)
                        
                        ' CPVAL
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPVAL).Value)
                                                                                                                       
                        ' ｺﾏﾝﾄﾞ実施
                        Call pVal.SetTrim
                        Call pCmd.SetTrim
                        
                        lngAns = RecvControlJobCommandRequest(pCmd, pVal, pErrCode)
                        If lngAns = 0 Then
                            blnAck = True
                        ElseIf lngAns = 1 Then
                            blnAck = False
                        Else
                            ' ﾌｫｰﾏｯﾄ異常
                            GoSub zsubSeqCJCommandRequest_NG
                        End If
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:SFD参照不可 " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKA).Value = blnAck
                        pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 0

                        lngCount& = pErrCode.Count
                        If lngCount& = 1 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 2&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Resize(1&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Resize(1&)
                            
                            ' エラーコードとエラーテキストを設定する
                            intErrCode% = CInt(pErrCode.Strings(0&))
                            strErrText$ = Get_HostErrCodeToText(intErrCode%)
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Value = intErrCode%
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Value = strErrText$
                        End If
                        
                        Set pSFD = Nothing

                        ' s16f28を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s16f27 受信失敗
                        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:受信失敗:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s16f28 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s16f28 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:送信失敗:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:ステップ状態不明 [" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:シーケンス完了 [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pVal = Nothing
    Set pErrCode = Nothing
    Set pCmd = Nothing
    Set pOpal = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:例外 [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqCJCommandRequest_NG:
    lngAns = g_clsSemiControl.SessionCtrl.ExecDispatchS9TypeA(7, pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.Head)
    If lngAns <> 0 Then
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCJCommandRequestB:S9F7送出失敗 理由:" & Trim(CStr(lngAns)), True)
    End If
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqProcessJobEventNotify
' 機  能：ﾌﾟﾛｾｽｼﾞｮﾌﾞ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqProcessJobEventNotify(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim pSEQ    As MessageSequenceUnit
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobEventNotify:不明なシーケンスハンドル [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s16f9 送信完了
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s16f9 送信失敗
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobEventNotify:送信失敗:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s16f9/10 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobEventNotify:トランザクション失敗:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s16f10 受信完了
                    lngSeqHandle = -1
                            
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s16f10 受信失敗
                    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobEventNotify:受信失敗:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobEventNotify:ステップ状態不明 [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobEventNotify:シーケンス完了 [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ProcessManagementControl.zsubSeqProcessJobEventNotify:例外 [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub
