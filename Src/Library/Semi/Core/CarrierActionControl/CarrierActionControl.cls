VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CarrierActionControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｷｬﾘｱｱｸｼｮﾝ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：CarrierActionControl.cls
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
Private Const MDEF_SEQNAME_CarrierActionRequestA As String = "CarrierActionRequestA"    ' ｷｬﾘｱｱｸｼｮﾝ実行要求
Private Const MDEF_SEQNAME_CarrierActionRequestB As String = "CarrierActionRequestB"    ' ｷｬﾘｱｱｸｼｮﾝ実行要求

' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount            As String = "ListCount"     ' LIST数
Private Const MDEF_ITEMNAME_DATAID              As String = "DATAID"        ' Data ID
Private Const MDEF_ITEMNAME_CARRIERACTION       As String = "CARRIERACTION" ' Carrier Action Code
Private Const MDEF_ITEMNAME_CARRIERSPEC         As String = "CARRIERSPEC"   ' Carrier ID
Private Const MDEF_ITEMNAME_CARRIERID           As String = "CARRIERID"     ' Carrier ID
Private Const MDEF_ITEMNAME_PTN                 As String = "PTN"           ' Port ID
Private Const MDEF_ITEMNAME_CATTRID             As String = "CATTRID"       ' Carrier属性
Private Const MDEF_ITEMNAME_CATTRDATA           As String = "CATTRDATA"     ' Carrier属性の値
Private Const MDEF_ITEMNAME_CATTRDATA1          As String = "CATTRDATA1"    ' Carrier属性の値
Private Const MDEF_ITEMNAME_CATTRDATA2          As String = "CATTRDATA2"    ' Carrier属性の値
Private Const MDEF_ITEMNAME_CATTRDATA3          As String = "CATTRDATA3"    ' Carrier属性の値
Private Const MDEF_ITEMNAME_LOTID               As String = "LOTID"         ' LotID
Private Const MDEF_ITEMNAME_WAFERID             As String = "WAFERID"       ' WaferID
Private Const MDEF_ITEMNAME_GLASSID             As String = "GLASSID"       ' GlassID
Private Const MDEF_ITEMNAME_SLOTMAP             As String = "SLOTMAP"       ' SlotMap
Private Const MDEF_ITEMNAME_CAACK               As String = "CAACK"         ' Carrier Action 確認コード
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
    
        ' ｷｬﾘｱｱｸｼｮﾝ要求 (S3F17)
        Case UCase(MDEF_SEQNAME_CarrierActionRequestA)
            Call zsubSeqCarrierActionRequestA(lngSeqHandle)
            
        ' ｷｬﾘｱｱｸｼｮﾝ要求 (S3F17)
        Case UCase(MDEF_SEQNAME_CarrierActionRequestB)
            Call zsubSeqCarrierActionRequestB(lngSeqHandle)
        
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqCarrierActionRequestA
' 機  能：キャリアアクション実行指示を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqCarrierActionRequestA(ByRef lngSeqHandle As Long)
    Dim lngLp           As Long
    Dim lngAns          As Long
    Dim lngAck          As Long
    Dim lngCount        As Long
    Dim intErrCode      As Integer
    Dim strErrText      As String
    Dim strAction       As String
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
        Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestA: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestA: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s3f17 受信完了

                        ' キャリアアクションコード
                        strAction$ = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERACTION).Value
                        
                        ' キャリアID
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERID).Value)
                        
                        ' ポートID
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PTN).Value)
                        
                        ' ｺﾏﾝﾄﾞ実施
                        Call pVal.SetTrim
                        
                        lngAck = RecvCarrierActionCommandA(strAction$, pVal, pErrCode)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestA: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CAACK).Value = lngAck
                        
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

                        ' s3f18を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s3f17 受信失敗
                        Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestA: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s3f18 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s3f18 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestA: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestA: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestA: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pVal = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestA: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqCarrierActionRequestB  (HostSlotMap照合後)
' 機  能：キャリアアクション実行指示を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqCarrierActionRequestB(ByRef lngSeqHandle As Long)
    Dim lngLp           As Long
    Dim lngAns          As Long
    Dim lngAck          As Long
    Dim lngCount        As Long
    Dim intErrCode      As Integer
    Dim strErrText      As String
    Dim strAction       As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pCmd            As StringListClass
    Dim pVal            As StringListClass
    Dim pSlotMap        As StringListClass
    Dim pLotID          As StringListClass
    Dim pWaferID        As StringListClass
    Dim pGlassID        As StringListClass
    Dim pErrCode        As StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pCmd = New StringListClass
    Set pVal = New StringListClass
    Set pSlotMap = New StringListClass
    Set pLotID = New StringListClass
    Set pWaferID = New StringListClass
    Set pGlassID = New StringListClass
    Set pErrCode = New StringListClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestB: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestB: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s3f17 受信完了

                        ' キャリアアクションコード
                        strAction$ = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERACTION).Value
                        
                        ' キャリアID
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERID).Value)
                        
                        ' ポートID
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PTN).Value)
                        
                        ' CATTRID
                        For lngLp = 0 To 4
                            Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CATTRID).Value(lngLp))
                        Next lngLp
                        
                        ' CATTRDATA
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CATTRDATA1).Value)
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CATTRDATA2).Value)
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CATTRDATA3).Value)
                        
                        For lngLp = 0 To 24
                            Call pSlotMap.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SLOTMAP).Value(lngLp))
                            Call pLotID.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_LOTID).Value(lngLp))
                            Call pWaferID.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_WAFERID).Value(lngLp))
                        Next lngLp

                        ' ｺﾏﾝﾄﾞ実施
                        Call pCmd.SetTrim
                        Call pVal.SetTrim
                        Call pLotID.SetTrim
                        Call pWaferID.SetTrim
                        Call pGlassID.SetTrim
                        
                        lngAck = RecvCarrierActionCommandB(strAction$, pCmd, pVal, pSlotMap, pLotID, pWaferID, pErrCode)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestB: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CAACK).Value = lngAck
                        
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

                        ' s3f18を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s3f17 受信失敗
                        Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestB: reception failure: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s3f18 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s3f18 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestB: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestB: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestB: sequence complete [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pCmd = Nothing
    Set pVal = Nothing
    Set pLotID = Nothing
    Set pWaferID = Nothing
    Set pGlassID = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("CarrierActionControl.zsubSeqCarrierActionRequestB: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub
