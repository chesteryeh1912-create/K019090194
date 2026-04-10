VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EcidControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：装置定数制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：EcidControl.cls
' ﾌｧｲﾙの説明：装置定数を制御する機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/13 By T.Tometsuka. 設計
'                       Rev 00      2009/03/25 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/04/24 By T.Tometsuka. ECV更新ｼｰｹﾝｽの判定不具合修正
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
Private Const MDEF_SEQNAME_EquipConstRequest    As String = "EquipConstRequest"     ' 装置ECID報告ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EquipConstSend       As String = "EquipConstSend"        ' HOSTからのECID値設定ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EquipConstList       As String = "EquipConstList"        ' 装置ECIDﾘｽﾄ報告ｼｰｹﾝｽ

' 動的ｽﾄﾗｸﾁｬ生成用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_ListCount    As String = "ListCount"     '  SVID数
Private Const MDEF_ITEMNAME_ECID        As String = "ECID"          '  ECID
Private Const MDEF_ITEMNAME_ECV         As String = "ECV"           '  ECV
Private Const MDEF_ITEMNAME_EAC         As String = "EAC"           '  EAC
Private Const MDEF_ITEMNAME_ECNAME      As String = "ECNAME"        '  ECNAME
Private Const MDEF_ITEMNAME_ECMIN       As String = "ECMIN"         '  ECMIN
Private Const MDEF_ITEMNAME_ECMAX       As String = "ECMAX"         '  ECMAX
Private Const MDEF_ITEMNAME_ECDEF       As String = "ECDEF"         '  ECDEF
Private Const MDEF_ITEMNAME_ECUNIT      As String = "UNITS"         '  UNITS
Private Const MDEF_ITEMNAME_VID_Binary  As String = "vBinary"       '  2進
Private Const MDEF_ITEMNAME_VID_Bool    As String = "vBool"         '  真理値
Private Const MDEF_ITEMNAME_VID_Ascii   As String = "vAscii_*"      '  ｱｽｷｰ
Private Const MDEF_ITEMNAME_VID_SInt1   As String = "vInt1"         '  1ﾊﾞｲﾄ整数(符号付き)
Private Const MDEF_ITEMNAME_VID_SInt2   As String = "vInt2"         '  2ﾊﾞｲﾄ整数(符号付き)
Private Const MDEF_ITEMNAME_VID_SInt4   As String = "vInt4"         '  4ﾊﾞｲﾄ整数(符号付き)
Private Const MDEF_ITEMNAME_VID_Float8  As String = "vFlt8"         '  8ﾊﾞｲﾄ浮動小数点
Private Const MDEF_ITEMNAME_VID_Float4  As String = "vFlt4"         '  4ﾊﾞｲﾄ浮動小数点
Private Const MDEF_ITEMNAME_VID_USInt1  As String = "vUInt1"        '  1ﾊﾞｲﾄ整数(符号無し)
Private Const MDEF_ITEMNAME_VID_USInt2  As String = "vUInt2"        '  2ﾊﾞｲﾄ整数(符号無し)
Private Const MDEF_ITEMNAME_VID_USInt4  As String = "vUInt4"        '  4ﾊﾞｲﾄ整数(符号無し)
Private Const MDEF_ITEMNAME_VID_VARIANT As String = "Variant"       '  値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mtypSessionConfig               As T_SEMI_SessionConfigType ' ｾｯｼｮﾝ設定ﾃﾞｰﾀ
Private mclsListID                      As EcidFolder               ' ECIDのﾌｫﾙﾀﾞ
Private mclsUpdateList                  As New StringListClass      ' 更新用ﾘｽﾄ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecUpdateEcid
' 機  能：ECID変更値をﾘｽﾄに従って実施
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ExecUpdateEcid()

    Dim lngLp   As Long
    Dim lngVal  As Long
    Dim pUnit   As EcidUnit
    Dim pOpal   As New OpalClass
    Dim pLine   As New StringListClass
    Dim pLog    As New StringListClass
    Dim pList   As StringListClass
    
    If mclsUpdateList.Count < 1 Then
        ' 現在、更新ﾘｽﾄなし
        GoTo ExitFunc
    End If
    
    Set pList = New StringListClass
    
    Call pLog.Add("EcidControl.ExecUpdateEcid: ECV one-wheel update")
    
    lngLp = 0
    Do While (lngLp < mclsUpdateList.Count)
        pLine.CommaText = mclsUpdateList.Strings(lngLp)
        
        Set pUnit = mclsListID.UnitByName(pLine.Strings(0))
        If (pUnit Is Nothing) Then
            Call g_clsSemiControl.LogPrint("EcidControl.ExecUpdateEcid: ECID detection does not see[" & pLine.Strings(0) & "]", True)
            GoTo ExitFunc
        End If
        
        pUnit.FormatString = pLine.Strings(1)
        Set pUnit = Nothing
        
        If Not mclsListID.WriteByName(pLine.Strings(0)) Then
            Call g_clsSemiControl.LogPrint("EcidControl.ExecUpdateEcid: ECID detection cannot be updated[" & pLine.Strings(0) & "]", True)
            GoTo ExitFunc
        End If
        
        Call pList.Add(pLine.Strings(0))
        Call pLog.Add(pLine.Strings(0) & "=" & pLine.Strings(1))
        
        lngLp = lngLp + 1
    Loop

    Call g_clsSemiControl.LogPrintEx(pLog)
    
ExitFunc:
    If 0 < mclsUpdateList.Count Then
        Call mclsUpdateList.Clear
    End If
    Set pUnit = Nothing
    Set pList = Nothing

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEquipConstRequest
' 機  能：ECID報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEquipConstRequest(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngIdx      As Long
    Dim strItem     As String
    Dim pVID        As EcidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pEcid       As New StringListClass
    Dim pStruct     As New StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f13 受信完了
                        
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value)
                                Call pEcid.Add(Trim(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ECID).Value(lngLp))))
                                lngLp = lngLp + 1
                            Loop
                            
                        Else
                            lngLp = 0
                            Do While (lngLp < g_clsEcidFolder.UnitCount)
                                Call pEcid.Add(mclsListID.UnitByIndex(lngLp).strECID)
                                lngLp = lngLp + 1
                            Loop
                        End If
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        
                        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの内蔵ﾃﾞｰﾀの初期化
                        Call pSFD.Clear
                        
                        
                        ' 動的ｽﾄﾗｸﾁｬの生成とｱｲﾃﾑﾃﾞｰﾀの代入
                        With pStruct
    
                            Call .Clear
        
                            ' L.ECID数
                            Call .Add("L." & Trim(CStr(pEcid.Count)) & " {")
                                lngVCT = 0
                                Do While (lngVCT < pEcid.Count)
            
                                    If (mclsListID.UnitByName(pEcid.Strings(lngVCT)) Is Nothing) Then
                                        ' 未知のECID
                                        
                                        Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.0 {")
                                        Call .Add("    }")
                                        
                                        lngVCT = lngVCT + 1
                                        
                                        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: invalid ECID detection" & pSEQ.Name & "." & pEcid.Strings(lngLp), True)
                                    Else
                                        Set pVID = mclsListID.UnitByName(pEcid.Strings(lngVCT))
                                        
                                        strItem = zfunEcidTypeToStr(pVID.enmType)
                                        If strItem = "" Then
                                            ' 未知のｱｲﾃﾑﾀｲﾌﾟ
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: unknown item" & pSFD.Name & "." & strItem, True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                        
                                        If pVID.enmType = E_ItemMode.eim_F20_Ascii Or _
                                           pVID.enmType = E_ItemMode.eim_F21_Jis Or _
                                           pVID.enmType = E_ItemMode.eim_F22_Char Then
                                            ' ｱｲﾃﾑ長を示す文字をFix
                                            strItem = Replace(strItem, "*", Trim(CStr(Len(pVID.strFormat))), , , vbTextCompare)
                                        Else
                                            strItem = Replace(strItem, "*", 5, , , vbTextCompare)
                                        End If
                                
                                        ' ｱｲﾃﾑ配列数をFix (ECIDは常に1ｱｲﾃﾑに1個の値である)
                                        lngAns = zfunSetSFItemArray(pSFD, strItem, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest:SFD item array number set abnormality[SFD:" & pSFD.NameSF & " ITEM:" & strItem & "result:" & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                
                                        ' ECIDｲﾝﾃﾞｯｸｽ,<ITEM[0固定]>
                                        Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        If pVID.enmType = E_ItemMode.eim_F20_Ascii Or _
                                           pVID.enmType = E_ItemMode.eim_F21_Jis Or _
                                           pVID.enmType = E_ItemMode.eim_F22_Char Then
                                            ' Rep. 2015/11/13 by Y.Tanabe ***>
                                            'lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pVID.FormatString)
                                            If Len(pVID.strFormat) = 0 Then
                                                lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pVID.strValue)
                                            Else
                                                lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pVID.FormatString)
                                            End If
                                            ' <***
                                        Else
                                            lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pVID.FormatString)
                                        End If
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                            
                                        Set pVID = Nothing
                                        lngVCT = lngVCT + 1
                                    End If
                                Loop
                              
                            Call .Add("}")
                    
                        End With
            
            
                        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへｽﾄﾗｸﾁｬの登録
                        lngAns = pSFD.ExecDynamicStruct(pStruct)
                        If lngAns <> 0 Then
                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: SFD dynamic structure definition abnormality[SFD:" & pSFD.NameSF & "result:" & Trim(CStr(lngAns)) & "]", True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        Set pSFD = Nothing
                        
                        ' s2f14を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f13 受信失敗
                        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f14 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f14 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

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
        Call g_clsSemiControl.LogPrint("EcidControl.ProcessEvent: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        Case UCase(MDEF_SEQNAME_EquipConstRequest)
            Call zsubSeqEquipConstRequest(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_EquipConstSend)
            Call zsubSeqEquipConstSend(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_EquipConstList)
            Call zsubSeqEquipConstList(lngSeqHandle)
            
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEquipConstSend
' 機  能：HOSTからのECID値設定ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEquipConstSend(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngIdx      As Long
    Dim lngAck      As Long
    Dim lngEcv      As Long
    Dim lngCount    As Long
    Dim strItem     As String
    Dim strECID     As String
    Dim strECV      As String
    Dim vntECV      As Variant
    Dim pVID        As EcidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pWork       As StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    Set pWork = New StringListClass
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f15 受信完了
                        
                        lngAck = 0
                        Call mclsUpdateList.Clear
                        
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value)
                            
                                ' ECIDとECV取得
                                strECID = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ECID).Value(lngLp)
                                vntECV = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ECV).Value(lngLp)
                                
                                ' ECID存在確認
                                Set pVID = mclsListID.UnitByName(strECID)
                                If (pVID Is Nothing) Then
                                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: invalid ECID detection" & pSEQ.Name & "." & strECID, True)
                                    lngAck = 1
                                    Exit Do
                                End If
                                    
                                ' ECV値確認
                                If pVID.CheckValue(vntECV) <> 0 Then
                                    Set pVID = Nothing
                                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: illegal value ECV detection" & pSEQ.Name & "." & strECID & "=" & strECV, True)
                                    lngAck = 3
                                    Exit Do
                                End If
                                
                                ' PCファイルエリア以外は、自動モードで更新不可
                                If pVID.enmArea <> E_EcidAreaType.eeat_PcFile Then
                                    If g_intEQMode% = 3 Then    ' 自動ﾓｰﾄﾞ
                                        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: parameter can not be changed Current automatic mode", True)
                                        lngAck = 2
                                        Exit Do
                                    End If
                                End If
                                
                                ' ECID更新データを作業変数に追加する
                                Call pWork.Add(strECID & "," & CStr(vntECV))
                                
                                Set pVID = Nothing
                                lngLp = lngLp + 1
                            Loop
                            
                            If lngAck <> 0 Then
                                Call pWork.Clear
                            End If
                            
                            ' ECID更新リストに追加する
                            lngCount& = pWork.Count
                            If lngCount& > 0 Then
                                For lngLp& = 0 To lngCount& - 1
                                    Call mclsUpdateList.Add(pWork.Strings(lngLp&))
                                Next lngLp&
                            End If
                        
                        Else
                            
                            ' HOSTからの指定がL0？
                            lngAck = 1
                        End If
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' EACｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_EAC).Value = lngAck
            
                        Set pSFD = Nothing
                        
                        ' s2f16を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f15 受信失敗
                        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: reception failure:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f16 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f16 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pWork = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEquipConstList
' 機  能：ECIDのﾘｽﾄ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEquipConstList(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngIdx      As Long
    Dim lngAck      As Long
    Dim strItem     As String
    Dim strECID     As String
    Dim pVID        As EcidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pEcid       As New StringListClass
    Dim pStruct     As New StringListClass
    Dim pSCOM       As ScomClass
    
    Set pSCOM = New ScomClass

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f29 受信完了
                        
                        lngAck = 0
                        
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value)
                            
                                ' ECID取得
                                strECID = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ECID).Value(lngLp)
                                    
                                ' 報告ﾘｽﾄに加える
                                Call pEcid.Add(strECID)
                                
                                lngLp = lngLp + 1
                            Loop
                        Else
                            ' HOSTからの指定がL0 (全部)
                            lngLp = 0
                            Do While (lngLp < mclsListID.UnitCount)
                                Call pEcid.Add(mclsListID.UnitByIndex(lngLp).strECID)
                                lngLp = lngLp + 1
                            Loop
                        End If
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        Call pSFD.Clear
                        
                        ' 動的ｽﾄﾗｸﾁｬの生成とｱｲﾃﾑﾃﾞｰﾀの代入
                        With pStruct
    
                            Call .Clear
        
                            ' L.ECID数
                            Call .Add("L." & Trim(CStr(pEcid.Count)) & " {")
                              lngVCT = 0
                              Do While (lngVCT < pEcid.Count)
                        
                                If 0 < pEcid.Count Then
                                    If (mclsListID.UnitByName(pEcid.Strings(lngVCT)) Is Nothing) Then
                                        ' 未知のECID
                                        strItem = Replace(MDEF_ITEMNAME_VID_Ascii, "*", "1", , , vbTextCompare)

                                        ' L.ITEM配列数
                                        Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.6" & " {")
                                        
                                        ' ECID
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_ECID, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality[SFD:" & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        lngVar& = 0&
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & MDEF_ITEMNAME_ECID & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_ECID, lngIdx - 1&, pOpal.CLngDef(pEcid.Strings(lngVCT)))
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set Abnormal [SFD:" & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' ECNAME
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_ECNAME, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & MDEF_ITEMNAME_ECNAME & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_ECNAME, lngIdx - 1&, vbNullString$)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' ECMIN
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, strItem, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality [SFD:" & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, vbNullString$)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' ECMAX
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, strItem, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend:SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, vbNullString$)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' ECDEF
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, strItem, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality [SFD:" & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, vbNullString$)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error[SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' UNIT
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_ECUNIT, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality[SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & MDEF_ITEMNAME_ECUNIT & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_ECUNIT, lngIdx - 1&, vbNullString$)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error[SFD:" & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result:" & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        
                                        Call .Add("    }")
                                                                                
                                    Else
                                        ' L.ITEM配列数
                                        Call .Add("   " & Trim(CStr(lngVCT + 1)) & ",L.6" & " {")
                                        Set pVID = mclsListID.UnitByName(pEcid.Strings(lngVCT))
                        
                                        strItem = zfunEcidTypeToStr(pVID.enmType)
                                        If strItem = "" Then
                                            ' 未知のｱｲﾃﾑﾀｲﾌﾟ
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstRequest: unknown item" & pSFD.Name & "." & strItem, True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                        
                                        If pVID.enmType = E_ItemMode.eim_F20_Ascii Or _
                                           pVID.enmType = E_ItemMode.eim_F21_Jis Or _
                                           pVID.enmType = E_ItemMode.eim_F22_Char Then
                                            ' ｱｲﾃﾑ長を示す文字をFix
                                            strItem = Replace(strItem, "*", Trim(CStr(Len(pVID.strFormat))), , , vbTextCompare)
                                        Else
                                            strItem = Replace(strItem, "*", 5, , , vbTextCompare)
                                        End If
                                        
                                        ' ECID
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_ECID, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality[SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        lngVar& = 0&
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & MDEF_ITEMNAME_ECID & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_ECID, lngIdx - 1&, pOpal.CLngDef(pVID.strECID))
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error[SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' ECNAME
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_ECNAME, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & MDEF_ITEMNAME_ECNAME & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_ECNAME, lngIdx - 1&, pVID.strECNAME)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set abnormal [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' ECMIN
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, strItem, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pSCOM.DIEFormlize(pVID.lngValueMin, pVID.strFormat, True))
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' ECMAX
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, strItem, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pSCOM.DIEFormlize(pVID.lngValueMax, pVID.strFormat, True))
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' ECDEF
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, strItem, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & strItem & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, strItem, lngIdx - 1&, pSCOM.DIEFormlize(pVID.lngValueDef, pVID.strFormat, True))
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        ' UNIT
                                        ' ｱｲﾃﾑ配列数をFix
                                        lngAns = zfunSetSFItemArray(pSFD, MDEF_ITEMNAME_ECUNIT, 1, lngIdx)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        
                                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                                        Call .Add("       " & Trim(CStr(lngVar + 1)) & ",<" & MDEF_ITEMNAME_ECUNIT & "[" & Trim(CStr(lngIdx - 1&)) & "]>")
                                        lngAns = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_ECUNIT, lngIdx - 1&, pVID.strUnit)
                                        If lngAns <> 0 Then
                                            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & strItem & "(" & Trim(CStr(lngVar)) & ")result: " & Trim(CStr(lngAns)) & "]", True)
                                            lngSeqHandle = -1
                                            GoTo ExitProc
                                        End If
                                        lngVar = lngVar + 1
                                        
                                        
                                        Call .Add("    }")
                                    
                                    End If
                                Else
                                    ' ECIDが無かった場合L0を返す
                                    Call .Add("   " & Trim(CStr(1)) & ",L.0" & " {")
                                    Call .Add("    }")
                                End If
                                
                                Set pVID = Nothing
                                lngVCT = lngVCT + 1

                              Loop
                              
                            Call .Add("}")
                    
                        End With
            
                        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへｽﾄﾗｸﾁｬの登録
                        lngAns = pSFD.ExecDynamicStruct(pStruct)
                        If lngAns <> 0 Then
                            Call g_clsSemiControl.LogPrint("StatusControl.zsubSeqSelectEqStatusRequest: SFD dynamic structure definition abnormality [SFD: " & pSFD.NameSF & "result: " & Trim(CStr(lngAns)) & "]", True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        Set pSFD = Nothing
                        
                        ' s2f30を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f29 受信失敗
                        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f30 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f30 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Set pSCOM = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("EcidControl.zsubSeqEquipConstSend: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunSetSFItemArray
' 機  能：指定SFﾕﾆｯﾄの指定ｱｲﾃﾑの配列数を調整
' 引  数：StreamFunctionUnit : SFﾕﾆｯﾄへの参照
'         String             : ｱｲﾃﾑ名
'         Long               : 配列数
'         Long               : 変更前配列数格納変数
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetSFItemArray(ByRef pSFD As StreamFunctionUnit, _
                                    ByVal strItem As String, _
                                    ByVal lngCount As Long, _
                                    ByRef lngOldCount As Long) As Long
    
    Dim lngRet  As Long
    Dim lngNow  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If (pSFD Is Nothing) Then
        lngRet = -2 ' 参照不可
        GoTo ExitFunc
    End If
    
    ' 設定 (名前違いや数の不正はｴﾗｰでﾄﾗｯﾌﾟしている)
    lngOldCount = pSFD.ListItem.UnitByName(strItem).Count
    Call pSFD.ListItem.UnitByName(strItem).Resize(lngOldCount + lngCount)
        
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    zfunSetSFItemArray = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetSFItemSingle
' 機  能：指定SFﾕﾆｯﾄの指定ｱｲﾃﾑに単一のﾃﾞｰﾀをｾｯﾄ
' 引  数：StreamFunctionUnit : SFﾕﾆｯﾄへの参照
'         String             : ｱｲﾃﾑ名
'         Long               : ｱｲﾃﾑｲﾝﾃﾞｯｸｽ
'         Variant            : ｱｲﾃﾑﾃﾞｰﾀ
'         Long               : ﾊﾞｲﾄｻｲｽﾞ取得用ｵﾌﾟｼｮﾝ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetSFItemSingle(ByRef pSFD As StreamFunctionUnit, _
                                     ByVal strItem As String, _
                                     ByVal lngIndex As Long, _
                                     ByVal vntData As Variant, _
                                     Optional ByRef lngSize As Long) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If (pSFD Is Nothing) Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' 代入 (ｱｲﾃﾑ名の不正や型違い、範囲外などはｴﾗｰでﾄﾗｯﾌﾟしている)
    With pSFD.ListItem.UnitByName(strItem)
        .Value(lngIndex) = vntData
        lngSize = .SizeByte(True)
    End With
        
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    zfunSetSFItemSingle = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEcidTypeToStr
' 機  能：ｱｲﾃﾑﾀｲﾌﾟ指定で動的ｽﾄﾗｸﾁｬ用の文字名称を得る
' 引  数：E_ItemMode : ｱｲﾃﾑﾀｲﾌﾟ列挙値
' 戻り値：String : ｱｲﾃﾑﾀｲﾌﾟ名
' ---------------------------------------------------------------------------
Private Function zfunEcidTypeToStr(enmMode As E_ItemMode) As String

    Dim strWork As String
    
    Select Case enmMode
        Case E_ItemMode.eim_F10_Binary: strWork = MDEF_ITEMNAME_VID_Binary  '  2進
        Case E_ItemMode.eim_F11_Bool:   strWork = MDEF_ITEMNAME_VID_Bool    '  真理値
        Case E_ItemMode.eim_F20_Ascii:  strWork = MDEF_ITEMNAME_VID_Ascii   '  ｱｽｷｰ
        'Case E_ItemMode.eim_F21_Jis:    strWork = MDEF_ITEMNAME_VID_Jis     '  JIS-8
        'Case E_ItemMode.eim_F22_Char:   strWork = MDEF_ITEMNAME_VID_Char    '  2ﾊﾞｲﾄｷｬﾗ
        'Case E_ItemMode.eim_F30_SInt8:  strWork = MDEF_ITEMNAME_VID_SInt8   '  8ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F31_SInt1:  strWork = MDEF_ITEMNAME_VID_SInt1   '  1ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F32_SInt2:  strWork = MDEF_ITEMNAME_VID_SInt2   '  2ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F34_SInt4:  strWork = MDEF_ITEMNAME_VID_SInt4   '  4ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F40_Float8: strWork = MDEF_ITEMNAME_VID_Float8  '  8ﾊﾞｲﾄ浮動小数点
        Case E_ItemMode.eim_F44_Float4: strWork = MDEF_ITEMNAME_VID_Float4  '  4ﾊﾞｲﾄ浮動小数点
        'Case E_ItemMode.eim_F50_USInt8: strWork = MDEF_ITEMNAME_VID_USInt8  '  8ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F51_USInt1: strWork = MDEF_ITEMNAME_VID_USInt1  '  1ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F52_USInt2: strWork = MDEF_ITEMNAME_VID_USInt2  '  2ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F54_USInt4: strWork = MDEF_ITEMNAME_VID_USInt4  '  4ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F99_Variant: strWork = MDEF_ITEMNAME_VID_VARIANT  '  値
        Case Else:                      strWork = ""
    End Select
    
    zfunEcidTypeToStr = strWork
    
End Function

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
    
    ' ECIDﾌｫﾙﾀﾞの起動確認
    If (g_clsEcidFolder Is Nothing) Then
        lngRet = -2     ' ECIDﾌｫﾙﾀﾞ未起動
        GoTo ExitFunc
    End If
    
    ' 自身のVIDﾘｽﾄをｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗから参照する
    Set mclsListID = g_clsEcidFolder
    If (mclsListID Is Nothing) Then
        lngRet = -3     ' ECIDﾘｽﾄ参照不可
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

    ' 自身が持っているVIDへの参照を開放しておく
    Set mclsListID = Nothing
    
End Sub

'Ins. 2015/11/13 by Y.Tanabe ***> s06f11.sfdにASCII_0,ASCII_6を追加
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ECID
' 引   数：Long : ECID
'          Long       : ｲﾝﾃﾞｯｸｽ (拡張予約ｵﾌﾟｼｮﾝ)
' 出   力：ECIDが示す変数の値
' ===========================================================================
Public Property Get ECID(ByVal lngEcid As Long, Optional ByVal lngIndex As Long = 0) As Variant

    Dim vntRet  As Variant
    
    Call Err.Clear
    On Error Resume Next
    
    vntRet = Empty
    
    With mclsListID.UnitByName(Trim(CStr(lngEcid)))
        If .enmType = eim_F20_Ascii And Len(Trim(.strFormat)) = 0 Then
            vntRet = .strValue
        Else
            vntRet = .FormatString
        End If
    End With
    On Error GoTo 0
    
    ECID = vntRet
    
End Property
' <***

