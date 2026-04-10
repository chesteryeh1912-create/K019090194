VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ChangeAccessControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｱｸｾｽﾓｰﾄﾞ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：ChangeAccessControl.cls
' ﾌｧｲﾙの説明：ｱｸｾｽﾓｰﾄﾞ制御機能を提供するﾓｼﾞｭｰﾙ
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
Private Const MDEF_SEQNAME_ChangeAccessRequest  As String = "ChangeAccessRequest"  ' ｱｸｾｽﾓｰﾄﾞ変更要求

' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount            As String = "ListCount"     ' LIST数
Private Const MDEF_ITEMNAME_ACCESSMODE          As String = "ACCESSMODE"    ' Load Portのアクセスモード値
Private Const MDEF_ITEMNAME_PTN                 As String = "PTN"           ' Port ID
Private Const MDEF_ITEMNAME_CAACK               As String = "CAACK"         ' Carrier Action 確認コード
Private Const MDEF_ITEMNAME_ERRCODE             As String = "ERRCODE"       ' Error 確認コード
Private Const MDEF_ITEMNAME_ERRTEXT             As String = "ERRTEXT"       ' エラー内容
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
        Call g_clsSemiControl.LogPrint("ChangeAccessControl.ProcessEvent: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        Case UCase(MDEF_SEQNAME_ChangeAccessRequest)
            Call zsubSeqChangeAccessRequest(lngSeqHandle)
        
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqChangeAccessRequest
' 機  能：ロードポートのアクセスﾓｰﾄﾞ変更指示を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqChangeAccessRequest(ByRef lngSeqHandle As Long)
    Dim lngLp           As Long
    Dim lngAns          As Long
    Dim lngAck          As Long
    Dim lngListCount    As Long
    Dim lngCount        As Long
    Dim intAccessMode   As Integer
    Dim intErrCode      As Integer
    Dim strErrText      As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pVal            As StringListClass
    Dim pErrCode        As StringListClass
    Dim pErrPortNo      As StringListClass
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pVal = New StringListClass
    Set pErrCode = New StringListClass
    Set pErrPortNo = New StringListClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ChangeAccessControl.zsubSeqChangeAccessRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("ChangeAccessControl.zsubSeqChangeAccessRequest: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s3f27 受信完了

                        ' アクセスモード(AUTO or MANUAL)
                        intAccessMode% = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ACCESSMODE).Value
                        Call pVal.Add(CStr(intAccessMode%))
                                                
                        ' ListCount
                        lngListCount& = .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value
                        Call pVal.Add(CStr(lngListCount&))
                                              
                        ' PTN[n]
                        If 0 < lngListCount& Then
                            lngLp = 0
                            Do While (lngLp < lngListCount&)
                                ' 変更するロードポートの番号
                                Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PTN).Value(lngLp))
                                lngLp = lngLp + 1
                            Loop
                        End If

                        ' ｺﾏﾝﾄﾞ実施
                        Call pVal.SetTrim
                        
                        lngAck = RecvChangeAccessCommand(pVal, pErrPortNo, pErrCode)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ChangeAccessControl.zsubSeqChangeAccessRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CAACK).Value = lngAck

                        lngCount& = pErrCode.Count
                        If lngCount& > 0 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = lngCount&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PTN).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PTN).Resize(lngCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Resize(lngCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Resize(lngCount&)
                            
                            ' エラーコードとエラーテキストを設定する
                            For lngLp& = 0 To lngCount& - 1
                            
                                intErrCode% = CInt(pErrCode.Strings(lngLp&))
                                strErrText$ = Get_HostErrCodeToText(intErrCode%)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PTN).Value(lngLp&) = CInt(pErrPortNo.Strings(lngLp&))
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRCODE).Value(lngLp&) = intErrCode%
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ERRTEXT).Value(lngLp&) = strErrText$
                                
                            Next lngLp&

                        End If
                        
                        Set pSFD = Nothing

                        ' s3f28を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s3f27 受信失敗
                        Call g_clsSemiControl.LogPrint("ChangeAccessControl.zsubSeqChangeAccessRequest: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s3f28 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s3f28 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ChangeAccessControl.zsubSeqChangeAccessRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ChangeAccessControl.zsubSeqChangeAccessRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ChangeAccessControl.zsubSeqChangeAccessRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pVal = Nothing
    Set pErrCode = Nothing
    Set pErrPortNo = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ChangeAccessControl.zsubSeqChangeAccessRequest: exception [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub
