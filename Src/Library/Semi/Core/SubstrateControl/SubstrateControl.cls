VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SubstrateControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：基板制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：SubstrateControl.cls
' ﾌｧｲﾙの説明：ｷｬﾘｱｱｸｼｮﾝ制御機能を提供するﾓｼﾞｭｰﾙ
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
Private Const MDEF_SEQNAME_GenericServiceRequest As String = "GenericServiceRequest"    ' 包括的サービス要求

' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount            As String = "ListCount"     ' LIST数
Private Const MDEF_VARNAME_ListCount2           As String = "ListCount2"    ' LIST数
Private Const MDEF_ITEMNAME_DATAID              As String = "DATAID"        ' DATAID
Private Const MDEF_ITEMNAME_OPID                As String = "OPID"          ' OPID
Private Const MDEF_ITEMNAME_OBJSPEC             As String = "OBJSPEC"       ' Object名 "Equipment"
Private Const MDEF_ITEMNAME_SVCNAME             As String = "SVCNAME"       ' SVCNAME
Private Const MDEF_ITEMNAME_SPNAME              As String = "SPNAME"        ' SPNAME
Private Const MDEF_ITEMNAME_SPVAL               As String = "SPVAL"         ' SPVAL
Private Const MDEF_ITEMNAME_SPVAL2              As String = "SPVAL2"         ' SPVAL2
Private Const MDEF_ITEMNAME_SVCACK              As String = "SVCACK"        ' SVCACK
Private Const MDEF_ITEMNAME_LINKID              As String = "LINKID"        ' LINKID
Private Const MDEF_ITEMNAME_ERRCODE             As String = "ERRCODE"       ' Error 確認コード
Private Const MDEF_ITEMNAME_ERRTEXT             As String = "ERRTEXT"       ' エラー内容
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mtypSessionConfig               As T_SEMI_SessionConfigType ' ｾｯｼｮﾝ設定ﾃﾞｰﾀ
Private mclsDisableList                 As New NumericListClass     ' 無効ｱﾗｰﾑﾘｽﾄ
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
        Call g_clsSemiControl.LogPrint("CarrierActionControl.ProcessEvent: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        ' 包括的サービス要求 (S14F19)
        Case UCase(MDEF_SEQNAME_GenericServiceRequest)
            Call zsubSeqGenericServiceRequest(lngSeqHandle)
                    
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqGenericServiceRequest
' 機  能：包括的サービス要求指示を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqGenericServiceRequest(ByRef lngSeqHandle As Long)
    
    Dim lngLp           As Long
    Dim lngAns          As Long
    Dim lngAck          As Long
    Dim lngCount        As Long
    Dim lngOPID         As Long
    Dim lngListCount    As Long
    Dim intErrCode      As Integer
    Dim strErrText      As String
    Dim strLog          As String
    Dim strObjSpec      As String
    Dim strSvcName      As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pCmd            As StringListClass
    Dim pVal            As StringListClass
    Dim pErrCode        As StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    strLog$ = "SubstrateControl.zsubSeqGenericServiceRequest:"
    
    Set pCmd = New StringListClass
    Set pVal = New StringListClass
    Set pErrCode = New StringListClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint(strLog$ & " unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint(strLog$ & "sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                
                Else
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s14f19 受信完了
                        lngOPID& = CLng(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OPID).Value)            ' OPID
                        strObjSpec$ = CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OBJSPEC).Value)      ' OBJSPEC
                        strSvcName$ = CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SVCNAME).Value)      ' SVCNAME
                        
                        lngListCount = .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value
                        If lngListCount > 0 Then
                            For lngLp& = 0 To lngListCount - 1
                                Call pCmd.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SPNAME).Value(lngLp&)))   ' SPNAME[n]
                                Call pVal.Add(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SPVAL).Value(lngLp&)))    ' SPVAL[n]
                            Next lngLp&
                        End If
                                                
                        ' ｺﾏﾝﾄﾞ実施
                        Call pCmd.SetTrim
                        Call pVal.SetTrim
                        
                        lngAck = RecvSubstrateTrackingService(lngOPID&, strObjSpec$, strSvcName$, pCmd, pVal, pErrCode)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGenericServiceRequest:SFD can not refer" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SVCACK).Value = lngAck
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_LINKID).Value = 0    ' LINKIDはゼロ固定とする
                        
                        lngCount& = pErrCode.Count
                        If lngCount& > 0 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 0&
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount2).Value = lngCount&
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
                            
                        Else
                            lngCount& = pCmd.Count
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = lngCount&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SPNAME).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SPVAL).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SPNAME).Resize(lngCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SPVAL).Resize(lngCount&)
                            For lngLp& = 0 To lngCount& - 1
                                ' Rep. 2016/03/24 by Y.Tanabe ***>
                                'pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SPNAME).Value = pCmd.Strings(lngLp&)
                                'pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SPVAL).Value = pVal.Strings(lngLp&)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SPNAME).Value(lngLp&) = pCmd.Strings(lngLp&)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_SPVAL).Value(lngLp&) = pVal.Strings(lngLp&)
                                ' <***
                            Next lngLp&
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount2).Value = 0&
                        End If
                        
                        Set pSFD = Nothing

                        ' s14f20を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s14f19 受信失敗
                        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGenericServiceRequest:Reception failure:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s14f20 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s14f20 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGenericServiceRequest:sending failed:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGenericServiceRequest:Unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGenericServiceRequest:Sequence complete [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pCmd = Nothing
    Set pVal = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint(strLog$ & "execption [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

