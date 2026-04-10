VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ObjectServiceControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：ObjectServiceControl.cls
' ﾌｧｲﾙの説明：ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞ制御機能を提供するﾓｼﾞｭｰﾙ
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
Private Const MDEF_SEQNAME_CreateObjectRequest      As String = "CreateObjectRequest"       ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞ生成要求
Private Const MDEF_SEQNAME_GetAttrRequest           As String = "GetAttrRequest"            ' 属性要求

' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount                As String = "ListCount"         ' LIST数
Private Const MDEF_VARNAME_ListCount2               As String = "ListCount2"        ' LIST数
Private Const MDEF_VARNAME_ListCount3               As String = "ListCount3"        ' LIST数
Private Const MDEF_ITEMNAME_OBJSPEC                 As String = "OBJSPEC"           ' Object名
Private Const MDEF_ITEMNAME_OBJTYPE                 As String = "OBJTYPE"           ' Object Type
Private Const MDEF_ITEMNAME_OBJID                   As String = "OBJID"             ' ObjectID
Private Const MDEF_ITEMNAME_CARRIERID               As String = "CARRIERID"         ' CarrierID
Private Const MDEF_ITEMNAME_PRJOBID                 As String = "PRJOBID"           ' PRJobID
Private Const MDEF_ITEMNAME_ATTRID                  As String = "ATTRID"            ' Objectの属性識別子
Private Const MDEF_ITEMNAME_ATTRDATA                As String = "ATTRDATA"          ' Objectの属性値
Private Const MDEF_ITEMNAME_ATTRDATA5               As String = "ATTRDATA5"         ' Objectの属性値
Private Const MDEF_ITEMNAME_ATTRDATA6               As String = "ATTRDATA6"         ' Objectの属性値
Private Const MDEF_ITEMNAME_OBJACK                  As String = "OBJACK"            ' オブジェクト生成 確認コード
Private Const MDEF_ITEMNAME_ERRCODE                 As String = "ERRCODE"           ' エラー確認コード
Private Const MDEF_ITEMNAME_ERRTEXT                 As String = "ERRTEXT"           ' エラー内容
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
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.ProcessEvent: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        ' 属性要求 (S14F1)
        Case UCase(MDEF_SEQNAME_GetAttrRequest)
            Call zsubSeqGetAttrRequest(lngSeqHandle)
    
        ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞ生成要求 (S14F9)
        Case UCase(MDEF_SEQNAME_CreateObjectRequest)
            Call zsubSeqCreateObjectRequest(lngSeqHandle)
                    
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqGetAttrRequest(S14F1)
' 機  能：属性取得要求
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqGetAttrRequest(ByRef lngSeqHandle As Long)
    Dim lngLp           As Long
    Dim lngAns          As Long
    Dim lngAck          As Long
    Dim lngCount        As Long
    Dim intErrCode      As Integer
    Dim strErrText      As String
    Dim strCtrlJobID    As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pCmd            As StringListClass
    Dim pVal            As StringListClass
    Dim pObjID          As StringListClass
    Dim pCJState        As StringListClass
    Dim pErrCode        As StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pCmd = New StringListClass
    Set pVal = New StringListClass
    Set pObjID = New StringListClass
    Set pCJState = New StringListClass
    Set pErrCode = New StringListClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGetAttrRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGetAttrRequest: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s14f1 受信完了

                        ' <OBJSPEC>
                        strCtrlJobID$ = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OBJSPEC).Value
                        Call pVal.Add(strCtrlJobID$)
                        
                        ' <OBJTYPE> = "Control"
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OBJTYPE).Value)
                                                                                               
                        ' 指定するオブジェクト数
                        lngCount& = .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value
                        Call pVal.Add(CStr(lngCount&))
                        
                        If lngCount& > 0 Then
                            For lngLp& = 0 To lngCount& - 1
                                Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OBJID).Value(lngLp&))
                            Next lngLp&
                        End If
                        
                        ' <ATTRID> = "State"
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value)
                                                                    
                        ' ｺﾏﾝﾄﾞ実施
                        Call pCmd.SetTrim
                        Call pVal.SetTrim
                        
                        lngAck = RecvGetAttrRequest(pCmd, pVal, pObjID, pCJState, pErrCode)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGetAttrRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_OBJACK).Value = lngAck
                        
                        lngCount& = pObjID.Count
                        pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = lngCount&
                        If lngCount& > 0 Then
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_OBJID).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_OBJID).Resize(lngCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Resize(lngCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA).Resize(lngCount&)
                            For lngLp& = 0 To lngCount& - 1
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_OBJID).Value(lngLp&) = pObjID.Strings(lngLp&)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(lngLp&) = pCmd.Strings(1)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA).Value(lngLp&) = CInt(pCJState.Strings(lngLp&))
                            Next lngLp&
                        End If

                        lngCount& = pErrCode.Count
                        If lngCount& > 0 Then
                            ' 配列を確保する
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

                        End If
                        
                        Set pSFD = Nothing

                        ' s14f1を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s14f2 受信失敗
                        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGetAttrRequest: reception failure: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s14f2 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s14f2 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGetAttrRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGetAttrRequest: unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGetAttrRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pCmd = Nothing
    Set pVal = Nothing
    Set pObjID = Nothing
    Set pCJState = Nothing
    Set pErrCode = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqGetAttrRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' PeerGroup社製 DiDaCTｼﾐｭﾚｰﾀに合わせる
' ---------------------------------------------------------------------------
' 関数名：zsubSeqCreateObjectRequest(S14F9)
' 機  能：コントロールジョブ生成を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqCreateObjectRequest(ByRef lngSeqHandle As Long)
    Dim lngLp           As Long
    Dim lngAns          As Long
    Dim lngAck          As Long
    Dim lngCount        As Long
    Dim lngPRJobList    As Long
    Dim intErrCode      As Integer
    Dim strErrText      As String
    Dim strCtrlJobID    As String
    Dim strObjType      As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pSFD            As StreamFunctionUnit
    Dim pCmd            As StringListClass
    Dim pVal            As StringListClass
    Dim pErrCode        As StringListClass
    Dim pCarrierID      As StringListClass
    Dim pPRJOBID        As StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pCmd = New StringListClass
    Set pVal = New StringListClass
    Set pErrCode = New StringListClass
    Set pCarrierID = New StringListClass
    Set pPRJOBID = New StringListClass
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCreateObjectRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCreateObjectRequest: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s14f9 受信完了

                        ' <OBJTYPE>
                        strObjType$ = CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OBJTYPE).Value)
                        
                        ' "ObjID"
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(0))
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA).Value(0))
                        
                        ' "CarrierInputSpec"
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(1))
                        Call pCarrierID.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERID).Value(0))
                        Call pCarrierID.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERID).Value(1))
                                                                                               
                        ' "MtrlOutSpec"
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(2))
                        
                        ' "ProcessingCtrlSpec"
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(3))
                        lngPRJobList = .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value
                        If lngPRJobList > 0 Then
                            For lngLp = 0 To lngPRJobList - 1
                                Call pPRJOBID.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Value(lngLp))
                            Next lngLp
                        End If
                        
                        ' ProcessOrderMgmt
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(4))
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA5).Value)
                        
                        ' StartMethod
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(5))
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA6).Value)

                        ' ｺﾏﾝﾄﾞ実施
                        Call pCmd.SetTrim
                        Call pVal.SetTrim
                        Call pCarrierID.SetTrim
                        Call pPRJOBID.SetTrim
                        
                        lngAck = RecvCreateObjectRequest(strObjType$, pCmd, pVal, pCarrierID, lngPRJobList, pPRJOBID, pErrCode)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCreateObjectRequest: SFD reference not available " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_OBJACK).Value = lngAck
                        If lngAck = 0 Then
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_OBJSPEC).Value = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OBJTYPE).Value
                            
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 6
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Resize(6)
                            For lngLp& = 0 To 5
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(lngLp&) = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRID).Value(lngLp&)
                            Next lngLp&
                            
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA).Resize(1)
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA).Value(0) = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA).Value(0)
                                                        
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERID).Resize(2)
                            For lngLp& = 0 To 1
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERID).Value(lngLp&) = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CARRIERID).Value(lngLp&)
                            Next lngLp&
                        
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount2).Value = lngPRJobList
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Resize(lngPRJobList)
                            For lngLp& = 0 To lngPRJobList - 1
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Value(lngLp&) = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_PRJOBID).Value(lngLp&)
                            Next lngLp&
                            
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA5).Value = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA5).Value
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA6).Value = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ATTRDATA6).Value
                        Else
                            pSFD.ListItem.UnitByName(MDEF_ITEMNAME_OBJSPEC).Value = ""
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = 0
                        End If
                        '
                        lngCount& = pErrCode.Count
                        pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount3).Value = lngCount&
                        If lngCount& > 0 Then
                            ' 配列を確保する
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

                        ' s14f10を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s14f9 受信失敗
                        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCreateObjectRequest: reception failure: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                                            
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s14f10 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s14f10 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCreateObjectRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCreateObjectRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCreateObjectRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pCmd = Nothing
    Set pVal = Nothing
    Set pErrCode = Nothing
    Set pCarrierID = Nothing
    Set pPRJOBID = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("ObjectServiceControl.zsubSeqCreateObjectRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub
