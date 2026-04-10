VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RecipeControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾚｼﾋﾟ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：RecipeControl.cls
' ﾌｧｲﾙの説明：ﾚｼﾋﾟ管理制御機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/13 By T.Tometsuka. 設計
'                       Rev 00      2009/04/01 By T.Tometsuka. ﾘﾘｰｽ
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
Private Const MDEF_SEQNAME_RecipeLoadInquire    As String = "RecipeLoadInquire"     ' ﾚｼﾋﾟﾀﾞｳﾝﾛｰﾄﾞ問い合わせ
Private Const MDEF_SEQNAME_CurrentEPPDRequest   As String = "CurrentEPPDRequest"    ' ﾚｼﾋﾟﾘｽﾄ要求
Private Const MDEF_SEQNAME_RecipeDeleteRequest  As String = "RecipeDeleteRequest"   ' ﾚｼﾋﾟ削除要求
Private Const MDEF_SEQNAME_RecipeUpload         As String = "RecipeUpload"          ' ﾚｼﾋﾟｱｯﾌﾟﾛｰﾄﾞ
Private Const MDEF_SEQNAME_RecipeDownload       As String = "RecipeDownload"        ' ﾚｼﾋﾟﾀﾞｳﾝﾛｰﾄﾞ

' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount            As String = "ListCount"             ' LIST数
Private Const MDEF_VARNAME_ListCount2           As String = "ListCount2"            ' LIST数
Private Const MDEF_ITEMNAME_PPID                As String = "PPID"                  ' PPID
Private Const MDEF_ITEMNAME_LENGTH              As String = "LENGTH"                ' LENGTH
Private Const MDEF_ITEMNAME_PPGNT               As String = "PPGNT"                 ' PPGNT
Private Const MDEF_ITEMNAME_ACKC7               As String = "ACKC7"                 ' ACKC7
Private Const MDEF_ITEMNAME_MDLN                As String = "MDLN"                  ' Equipment Model Type
Private Const MDEF_ITEMNAME_SOFTREV             As String = "SOFTREV"               ' Software Revision Code
Private Const MDEF_ITEMNAME_CCODE               As String = "CCODE"                 ' Command Code
Private Const MDEF_ITEMNAME_PPARM               As String = "PPARM"                 ' Process Parameter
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
        Call g_clsSemiControl.LogPrint("RecipeControl.ProcessEvent: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        ' ﾚｼﾋﾟﾀﾞｳﾝﾛｰﾄﾞ問い合わせ (S7F1)
        Case UCase(MDEF_SEQNAME_RecipeLoadInquire)
            Call zsubSeqRecipeLoadInquire(lngSeqHandle)

        ' ﾚｼﾋﾟ削除要求 (S7F17)
        Case UCase(MDEF_SEQNAME_RecipeDeleteRequest)
            Call zsubSeqRecipeDeleteRequest(lngSeqHandle)
        
        ' EPPDﾘｽﾄ報告 (S7F19)
        Case UCase(MDEF_SEQNAME_CurrentEPPDRequest)
            Call zsubSeqCurrentEPPDRequest(lngSeqHandle)
                
        ' ﾚｼﾋﾟﾀﾞｳﾝﾛｰﾄﾞ (S7F23)
        Case UCase(MDEF_SEQNAME_RecipeDownload)
            Call zsubSeqRecipeDownload(lngSeqHandle)
        
        ' ﾚｼﾋﾟｱｯﾌﾟﾛｰﾄﾞ (S7F25)
        Case UCase(MDEF_SEQNAME_RecipeUpload)
            Call zsubSeqRecipeUpload(lngSeqHandle)
                        
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqRecipeLoadInquire (S7F1)
' 機  能：ﾚｼﾋﾟﾀﾞｳﾝﾛｰﾄﾞ問い合わせｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqRecipeLoadInquire(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pList       As New StringListClass


    Call Err.Clear
    On Error GoTo ErrFunc

    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s7f1 受信完了

                        Call pList.Clear
                        Call pList.Add(Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PPID).Value))
                        Call pList.Add(Trim(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_LENGTH).Value)))

                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: confirmation of recipe Inquire PPID: " & pList.Strings(0) & " LENGTH:" & pList.Strings(1))

                        lngAns& = RecvRecipeCommand_0701&(pList, False)

                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: confirmation result of recipe Inquire[" & Trim(CStr(lngAns)) & "]", True)

                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: SFD reference not available " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' PPGNT設定
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PPGNT).Value = lngAns

                        Set pSFD = Nothing

                        ' s7f2を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s7f1 受信失敗
                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1

                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s7f2 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s7f2 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: sequence complete[" & pSEQ.Name & "]")
    End If


ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeLoadInquire: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqRecipeDownload (S7F23)
' 機  能：ﾚｼﾋﾟﾀﾞｳﾝﾛｰﾄﾞｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqRecipeDownload(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngCt       As Long
    Dim lngCcode    As Long
    Dim strPPID     As String
    Dim strMDLN     As String
    Dim strSOFTREV  As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pLog        As New StringListClass
    Dim pList       As New StringListClass


    Call Err.Clear
    On Error GoTo ErrFunc

    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s7f23 受信完了
                        
                        lngAns = 0
                        
                        strPPID = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PPID).Value)
                        strMDLN = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_MDLN).Value)
                        strSOFTREV = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SOFTREV).Value)
                        lngCcode = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CCODE).Value
                        lngCt = .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value
                        
                        ' fix_op MDLNの一致を検査するには以下を有効に
                        If False Then
                            If Not (UCase(Trim(g_clsSemiControl.MDLN)) Like UCase(strMDLN)) Then
                                Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: MDLN mismatch[" & strMDLN & "]", True)
                                
                                lngAns = 1  ' 不許可 (MDLN不一致)
'                                Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss") & "s7f24 MDLN not match") 'billy test
                            End If
                        End If
                        
                        ' fix_op SOFTREVの一致を検査するには以下を有効に
                        If False Then
                            If lngAns = 0 Then
                                If Not (UCase(Trim(g_clsSemiControl.SOFTREV)) Like UCase(strSOFTREV)) Then
                                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload:SOFTREV mismatch[" & strSOFTREV & "]", True)
                                    lngAns = 1  ' 不許可 (SOFTREV不一致)
'                                    Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss") & "s7f24 SOFTREV not match") 'billy test
                                
                                End If
                            End If
                        End If
                        
                        Call pList.Clear
                        
                        If lngAns = 0 Then
                        
                            lngLp = 0
                            Do While (lngLp < lngCt)
                                Call pList.Add(Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PPARM).Value(lngLp)))
                                lngLp = lngLp + 1
                            Loop
                                
                            Call pLog.Clear
                            Call pLog.Add("RecipeControl.zsubSeqRecipeDownload: recipe data set for PPID｡G" & strPPID & " MDLN:" & strMDLN & " SOFTREV:" & strSOFTREV & " CCODE:" & Trim(CStr(lngCcode)))
                            lngLp = 0
                            Do While (lngLp < pList.Count)
                                Call pLog.Add("PPARM:" & pList.Strings(lngLp))
                                lngLp = lngLp + 1
                            Loop
                            Call g_clsSemiControl.LogPrintEx(pLog)
                        
                            lngAns& = RecvRecipeCommand_0723(strPPID, lngCcode, pList)
                            If lngAns <> 0 Then
                                Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: recipe data update result[" & Trim(CStr(lngAns)) & "]", True)
                            Else
                                Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: update of recipe data is completed")
                            End If

                        End If
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ACKC7ｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKC7).Value = lngAns
                        
                        Set pSFD = Nothing

                        ' s7f24を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s7f23 受信失敗
                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: reception failure: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1

                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s7f24 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s7f24 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: transfer failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: unknown step status[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: the sequence is completed[" & pSEQ.Name & "]")
    End If


ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDownload: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqRecipeUpload
' 機  能：ﾚｼﾋﾟｱｯﾌﾟﾛｰﾄﾞｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqRecipeUpload(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngCcode    As Long
    Dim strPPID     As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pList       As New StringListClass


    Call Err.Clear
    On Error GoTo ErrFunc

    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: sequence invalid " & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s7f25 受信完了
                        
                        strPPID = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PPID).Value)
                        lngCcode = 0
                        Call pList.Clear
                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: acquisition of recipe data PPID:" & strPPID)
                        
                        lngAns = RecvRecipeCommand_0725(strPPID$, lngCcode&, pList)
                        If lngAns <> 0 Then
                            Call pList.Clear
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: recipe data acquisition result[" & Trim(CStr(lngAns)) & "]", True)
                        Else
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: recipe data acquisition result CODE:" & Trim(CStr(lngCcode)) & "number of parameters:" & Trim(CStr(pList.Count)))
                        End If

                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        Call pSFD.Clear
                        
                        ' ﾘｽﾄ構築
                        If pList.Count = 0 Then
                            ' L,0 のみを返信する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount2).Value = 0
                        Else
                        
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount2).Value = 4
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PPID).Value = strPPID
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_MDLN).Value = g_clsSemiControl.MDLN
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SOFTREV).Value = g_clsSemiControl.SOFTREV
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CCODE).Value = lngCcode
                        
                            ' 検知したﾊﾟﾗﾒｰﾀ数に合わせる
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = pList.Count
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PPARM).Resize(pList.Count)

                            lngLp = 0
                            Do While (lngLp < pList.Count)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PPARM).Value(lngLp) = Trim$(pList.Strings(lngLp))
                                lngLp = lngLp + 1
                            Loop
                        End If

                        Set pSFD = Nothing

                        ' s7f26を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s7f25 受信失敗
                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1

                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s7f26 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s7f26 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: sequence complete[" & pSEQ.Name & "]")
    End If


ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeUpload: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqRecipeDeleteRequest
' 機  能：ﾚｼﾋﾟ削除要求ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqRecipeDeleteRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pPPID       As New StringListClass
    Dim pLog        As New StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s7f17 受信完了
                        
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value Then
                            lngAns = 0
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value)
                                Call pPPID.Add(Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PPID).Value(lngLp)))
                                lngLp = lngLp + 1
                            Loop
                            
                            Call pLog.Add("RecipeControl.zsubSeqRecipeDeleteRequest: recipe deletion implementation")
                            lngLp = 0
                            Do While (lngLp < pPPID.Count)
                                Call pLog.Add("PPID:" & pPPID.Strings(lngLp))
                                lngLp = lngLp + 1
                            Loop
                            Call g_clsSemiControl.LogPrintEx(pLog)
                            
                            lngAns = RecvRecipeCommand_0717(pPPID)
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: recipe deletion result[" & Trim(CStr(lngAns)) & "]", True)
                        Else
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: no recipes to delete list", True)
                            lngAns = 4  ' 1:不許可 2:LengthErr 3:配列Over 4:PPID不正 5:ModeErr
                            Call pPPID.Clear
                        End If
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: SFD reference is not allowed" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' ACKC7ｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ACKC7).Value = lngAns
                        
                        Set pSFD = Nothing
                        
                        ' s7f18を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s7f18 受信失敗
                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s7f18 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s7f18 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqRecipeDeleteRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqCurrentEPPDRequest
' 機  能：EPPDﾘｽﾄ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqCurrentEPPDRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pList       As New StringListClass


    Call Err.Clear
    On Error GoTo ErrFunc

    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: sequence invalid[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: enumerate the recipe list" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s7f19 受信完了
                        ' このﾒｯｾｰｼﾞはﾍｯﾀﾞｰのみである
                        
                        Call pList.Clear
                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: enumerate the recipe list{")
                        
                        lngAns = RecvRecipeCommand_0719(pList)
                        If lngAns <> 0 Then
                            Call pList.Clear
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: recipe list enumeration resultﾊ [" & Trim(CStr(lngAns)) & "]", True)
                        Else
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: recipe List Enumeration[" & Trim(CStr(pList.Count)) & "]")
                        End If

                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        Call pSFD.Clear

                        ' ﾘｽﾄ構築
                        If pList.Count = 0 Then
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 0
                        Else
                            ' 検知したﾘｽﾄ数に合わせる
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = pList.Count
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PPID).Resize(pList.Count)

                            lngLp = 0
                            Do While (lngLp < pList.Count)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PPID).Value(lngLp) = pList.Strings(lngLp)
                                lngLp = lngLp + 1
                            Loop
                        End If

                        Set pSFD = Nothing

                        ' s7f20を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s7f19 受信失敗
                        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1

                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s7f20 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s7f20 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: sequence complete[" & pSEQ.Name & "]")
    End If


ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RecipeControl.zsubSeqCurrentEPPDRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

