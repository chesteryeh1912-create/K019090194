VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TraceControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾄﾚｰｽ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：TraceControl.cls
' ﾌｧｲﾙの説明：ﾄﾚｰｽ機能を掌握管理するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/23 By T.Tometsuka. 設計
'                       Rev 00      2009/03/30 By T.Tometsuka. ﾘﾘｰｽ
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

Private Const MDEF_LIST_FILE          As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "TraceMap.tmd"
Private Const DEF_TRACE_FILE          As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR & "TRACE\"

' ｼｰｹﾝｽの定義名
Private Const MDEF_SEQNAME_TraceInitializeSend      As String = "TraceInitializeSend"   ' ﾄﾚｰｽ定義ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_TraceDataSend            As String = "TraceDataSend"         ' ﾄﾚｰｽ報告ｼｰｹﾝｽ

' ｱｲﾃﾑ定義名
Private Const MDEF_VARNAME_ListCount    As String = "ListCount"     ' ListCount変数名
Private Const MDEF_ITEMNAME_TRID        As String = "TRID"          ' Trace要求ID
Private Const MDEF_ITEMNAME_DSPER       As String = "DSPER"         ' Data収集時間 "hhmmss" (DSPER=Min "000060")
Private Const MDEF_ITEMNAME_TOTSMP      As String = "TOTSMP"        ' 総Sample数
Private Const MDEF_ITEMNAME_REPGSZ      As String = "REPGSZ"        ' 1Message当たりのReport-Groupの大きさ
Private Const MDEF_ITEMNAME_SMPLN       As String = "SMPLN"         ' SMPLN
Private Const MDEF_ITEMNAME_SVID        As String = "SVID"          ' 状態変数ID
Private Const MDEF_ITEMNAME_STIME       As String = "STIME"         ' STIME
Private Const MDEF_ITEMNAME_TIAACK      As String = "TIAACK"        ' TIAACK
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

' 極限値
Private Const MDEF_LIMIT_SVID_MAX                   As Long = 255                       ' 1つのﾄﾚｰｽに指定できる最大SVID数
Private Const MDEF_LIMIT_TRID_MAX                   As Long = 10                        ' TRACE最大定義数 0:無制限
' Ins. 2014/09/16 by Y.Tanabe ***>
'Private Const MDEF_LIMIT_DSPER_MIN                  As Long = 60                        ' TRACE間隔 最小値
Private Const MDEF_LIMIT_DSPER_MIN                  As Long = 1                         ' TRACE間隔 最小値
Private Const MDEF_LIMIT_TOTSMP_MAX                 As Long = 65535                     ' 総サンプル数 最大値
' <***
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mblnInit                        As Boolean
Private mtypSessionConfig               As T_SEMI_SessionConfigType ' ｾｯｼｮﾝ設定ﾃﾞｰﾀ
Private mclsListVID                     As VidFolder                ' VIDのﾌｫﾙﾀﾞ
Private mclsTraceWdt()                  As TimeScaleClass           ' ﾄﾚｰｽWDT
Private mclsTraceList                   As New StringListClass      ' ﾄﾚｰｽ設定ﾘｽﾄ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExistTrace
' 機  能：ﾄﾚｰｽ定義の有無を返す
' 引  数：String : TRID
' 戻り値：Long   : ｲﾝﾃﾞｯｸｽ  0未満:なし 0～:定義されているｲﾝﾃﾞｯｸｽ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExistTrace(ByVal strTRID As String) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    
    
    lngAns = mclsTraceList.SearchStringsEx(strTRID, , , 0, 1, True, 1)
    If lngAns < 0 Then
        lngRet = -1
    Else
        lngRet = lngAns
    End If
    
    ExistTrace = lngRet
    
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
        Call g_clsSemiControl.LogPrint("StatusControl.ProcessEvent: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        Case UCase(MDEF_SEQNAME_TraceInitializeSend)
            Call zsubSeqTraceInitializeSend(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_TraceDataSend)
            Call zsubSeqTraceDataSend(lngSeqHandle)
        
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqTraceInitializeSend
' 機  能：ﾄﾚｰｽﾘｽﾄ定義ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqTraceInitializeSend(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngDSPER    As Long
    Dim lngTOTSMP   As Long
    Dim lngREPGSZ   As Long
    Dim lngCount    As Long
    Dim strTRID     As String
    Dim strDSPER    As String
    Dim pVID        As VidUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pLog        As New StringListClass
    Dim pSVID       As New StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: unauthorized sequence" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f23 受信完了
                        
                        strTRID = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TRID).Value)
                        strDSPER = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_DSPER).Value)
                        lngTOTSMP = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TOTSMP).Value
                        lngREPGSZ = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_REPGSZ).Value
                        lngCount& = 0
                        lngDSPER = pOpal.CLngDef(strDSPER, -1)
                        
                        Call pSVID.Clear
                        
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value)
                                Call pSVID.Add(Trim(CStr(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SVID).Value(lngLp))))
                                lngLp = lngLp + 1
                            Loop
                        End If
                        
                        Call pLog.Clear
                        Call pLog.Add("TraceControl.zsubSeqTraceInitializeSend: Trace definition implementation ")
                        Call pLog.Add("TRID  :" & strTRID)
                        Call pLog.Add("DSPER :" & strDSPER)
                        Call pLog.Add("TOTSMP:" & CStr(lngTOTSMP&))
                        Call pLog.Add("REPGSZ:" & CStr(lngREPGSZ&))
                        Call pLog.Add("SVID数:" & Trim(CStr(pSVID.Count)))
                        
                        lngLp = 0
                        Do While (lngLp < pSVID.Count)
                            Call pLog.Add("SVID:" & pSVID.Strings(lngLp))
                            lngLp = lngLp + 1
                        Loop
                        Call g_clsSemiControl.LogPrintEx(pLog)
                        
                        ' ﾄﾚｰｽ定義
                        If lngTOTSMP& > 0 Then
                            If 0 <= Me.ExistTrace(strTRID) Then
                                Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: delete existing trace definition ")
                                
                                lngAns& = Me.DelTrace(strTRID, pSVID)
                                If lngAns& = 0 Then
                                    lngAns& = Me.AddTrace&(strTRID$, lngDSPER&, lngTOTSMP&, 1&, lngREPGSZ&, lngCount&, pSVID)
                                End If
                            Else
                                lngAns& = Me.AddTrace&(strTRID$, lngDSPER&, lngTOTSMP&, 1&, lngREPGSZ&, lngCount&, pSVID)
                            End If
                        Else
                            lngAns = Me.DelTrace(strTRID)
                        End If
                        Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: trace definition result " & Trim(CStr(lngAns)))
                        Call Me.WriteTrace
                        
                        
                        pSEQ.prStep = 1
                        
                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend:SFD reference not possible " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If
                        
                        ' ｱｲﾃﾑ代入
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_TIAACK).Value = lngAns
                        
                        Set pSFD = Nothing
                        
                        ' s2f24を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f23 受信失敗
                        Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: reception failure: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f24 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f24 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: sending failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: step state unknown [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: sequence completion [" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceInitializeSend: exception [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqTraceDataSend
' 機  能：ﾄﾚｰｽ報告ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqTraceDataSend(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim pSEQ    As MessageSequenceUnit
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceDataSend: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s6f1 送信完了
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s6F1 送信失敗
                    Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceDataSend: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f1/2 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceDataSend: transaction failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s6f2 受信完了
                    lngSeqHandle = -1
                            
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s6f2 受信失敗
                    Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceDataSend: receive failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
            End With
    
        Case Else
            Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceDataSend: step state unknown [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceDataSend: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("TraceControl.zsubSeqTraceDataSend: exception [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CycleTrace
' 機  能：ﾄﾚｰｽ状態の監視
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub CycleTrace()

    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim lngTOTSMP   As Long
    Dim lngDSPER    As Long
    Dim lngSMPLN    As Long
    Dim lngREPGSZ   As Long
    Dim lngCount    As Long
    Dim blnFlush    As Boolean
    Dim strTRID     As String
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
        ' ON-LINE中以外はﾄﾚｰｽｻｲｸﾙを停止させておく
        lngLp = 0
        Do While (lngLp < mclsTraceList.Count)
            Call mclsTraceWdt(lngLp).Reset
            lngLp = lngLp + 1
        Loop
        GoTo ExitFunc
    End If
    
    
    blnFlush = False
    lngLp = 0
    Do While (lngLp < mclsTraceList.Count)
    
        If mclsTraceWdt(lngLp).Status Then
            Call mclsTraceWdt(lngLp).Reset
            
            blnFlush = True
            pLine.CommaText = mclsTraceList.Strings(lngLp)
            strTRID = pLine.Strings(0)
            lngDSPER = pOpal.CLngDef(pLine.Strings(1))
            lngTOTSMP = pOpal.CLngDef(pLine.Strings(2))
            lngSMPLN = pOpal.CLngDef(pLine.Strings(3))
            lngREPGSZ& = pOpal.CLngDef(pLine.Strings$(4))
            lngCount& = pOpal.CLngDef(pLine.Strings$(5))
                        
            ' データサンプリング
            Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace: trace data sampling execution TRID: " & strTRID$)
            lngAns& = Me.ExecSumpllingTrace&(strTRID$)
            
            If lngAns& = 0 Then
                lngCount& = lngCount& + 1&
                pLine.Strings$(5) = Trim(CStr(lngCount&))
                mclsTraceList.Strings$(lngLp&) = pLine.CommaText$
            End If
            
            If lngCount& >= lngREPGSZ& Or lngSMPLN& >= lngTOTSMP& Then
                ' 送信タイミングになりましたのでEvent送信
                Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace: trace report implementation TRID: " & strTRID$)
                lngAns& = Me.ExecCreateTrace&(strTRID$)
                If lngAns < 0 Then
                    Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace:TRID:" & strTRID & "trace report sequence can not be generated reason:" & Trim(CStr(lngAns)), True)
                End If
                lngCount& = 0&
                pLine.Strings$(5) = Trim(CStr(lngCount&))
                mclsTraceList.Strings$(lngLp&) = pLine.CommaText$
                
            End If
            
            If lngAns < 0 Then
                Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace:TRID:" & strTRID$ & "trace report sequence can not be generated reason: " & Trim(CStr(lngAns&)), True)
            Else
                If lngSMPLN& < lngTOTSMP& Then
                    Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace:TRID:" & strTRID$ & "number of traces" & Trim(CStr(lngSMPLN&)) & "/" & Trim(CStr(lngTOTSMP&)) & "next time: " & Trim(CStr(lngDSPER&)) & "seconds")
                    lngSMPLN& = lngSMPLN& + 1&
                    pLine.Strings$(3) = Trim(CStr(lngSMPLN&))
                    mclsTraceList.Strings$(lngLp&) = pLine.CommaText$
                Else
                    Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace:TRID:" & strTRID$ & "last trace ended")
                    Call DelTrace(strTRID$)
                End If
            End If
            ' <===
            
        End If
        lngLp = lngLp + 1
    Loop
    
    If blnFlush Then
        Call Me.WriteTrace
    End If
            
            
ExitFunc:
    On Error GoTo 0
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DelTrace
' 機  能：ﾄﾚｰｽ定義を削除する
' 引  数：Long : TRID
' 戻り値：Long : 0:OK 1:SVIDが多すぎる 2:TRACE定義数過多 3:無効TRACE間隔 4:指定されたSVID不明 5:無効なREPGSZ
' 備  考：戻り値は追加時と同じACKCなので意味的に合致していない
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DelTrace(ByVal strTRID As String, Optional ByRef pSVID As StringListClass = Nothing) As Long

    Dim lngRet  As Long
    Dim lngIdx  As Long
    Dim lngLp   As Long
    Dim strLog  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    
    If Not mblnInit Then
        lngRet = 6
        strLog = "Uninitialized"
        GoTo ExitFunc
    End If
    
    If Trim(strTRID) = "" Then
        lngRet = 2
        strLog = "TRID illegal"
        GoTo ExitFunc
    End If
    
    lngIdx = Me.ExistTrace(strTRID)
    If lngIdx < 0 Then
        lngRet = 2
        strLog = "TRID not defined"
        GoTo ExitFunc
    End If
    
    If Not (pSVID Is Nothing) Then
        If MDEF_LIMIT_SVID_MAX < pSVID.Count Then
            lngRet = 1
            strLog = "SVID excess"
            GoTo ExitFunc
        End If
    End If

    Set mclsTraceWdt(lngIdx) = Nothing
    
    lngLp = lngIdx
    Do While (lngLp < (mclsTraceList.Count - 1))
        Set mclsTraceWdt(lngLp) = mclsTraceWdt(lngLp + 1)
        Set mclsTraceWdt(lngLp + 1) = Nothing
        lngLp = lngLp + 1
    Loop
    
    Call mclsTraceList.Delete(lngIdx)
    
    If 0 < mclsTraceList.Count Then
        ReDim Preserve mclsTraceWdt(0 To (mclsTraceList.Count - 1))
    Else
        Erase mclsTraceWdt
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    If lngRet <> 0 Then
        Call g_clsSemiControl.LogPrint("TraceControl:DelTrace:TRID [" & strTRID & "] TRACE can not be deleted reason: " & strLog, True)
    End If
    DelTrace = lngRet
Exit Function

ErrFunc:
    lngRet = 9
    Call g_clsSemiControl.LogPrint("TraceControl.DelTrace: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecSumpllingTrace
' 機  能：ﾄﾚｰｽ報告ﾃﾞｰﾀを取得する
' 引  数：String : TRID
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  0以下:異常  1～:生成されたｼｰｹﾝｽのﾊﾝﾄﾞﾙ (複数同時生成の場合、先頭のもの)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecSumpllingTrace(ByVal strTRID As String) As Long
    
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim lngIdx      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngSMPLN    As Long
    Dim lngCount    As Long
    Dim lngSvid     As Long
    Dim pVID        As VidUnit
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    Dim pSVID       As New StringListClass
    Dim strValue()  As String
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    ReDim strValue$(1& To 1&)
    lngRet& = -1&
    
    lngIdx& = Me.ExistTrace(strTRID$)
    If lngIdx& < 0& Then
        Call g_clsSemiControl.LogPrint("TraceControl.ExecSumpllingTrace: specified TRID None TRID: " & strTRID$, True)
        lngRet& = -1&
        GoTo ExitFunc
    End If
    
    If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
        Call g_clsSemiControl.LogPrint("TraceControl.ExecSumpllingTrace: omit trace generation for states other than ON-LINE")
        lngRet& = 0&
        GoTo ExitFunc
    End If
    
    Call g_clsSemiControl.LogPrint("TraceControl.ExecSumpllingTrace: data sampling TRID:" & strTRID$)

    ' ｻﾝﾌﾟﾘﾝｸﾞﾃﾞｰﾀｾｯﾄ
    pLine.CommaText = mclsTraceList.Strings$(lngIdx&)
    lngSMPLN& = pOpal.CLngDef(pLine.Strings$(3))
    lngCount& = pOpal.CLngDef(pLine.Strings$(5))
    
    ' <VALUE>
    lngLp& = 6&
    Do While (lngLp& < pLine.Count&)
        Call pSVID.Add(pLine.Strings$(lngLp&))
        lngLp& = lngLp& + 1&
    Loop
    
    lngVCT& = 0&
    lngSvid& = 0&
    Do While (lngSvid& < pSVID.Count&)

        Set pVID = mclsListVID.UnitBySVID(pSVID.Strings$(lngSvid&))

        ReDim Preserve strValue$(1& To lngVCT& + 1&)
        
        If 1& < pVID.Unit.Count& Then
            lngVar& = 0&
            Do While (lngVar& < pVID.Unit.Count&)
                ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                strValue$(lngVCT& + 1&) = CStr(pVID.Unit.Value(lngVar&))
                lngVar& = lngVar& + 1&
                If (lngVar& <= pVID.Unit.Count&) Then
                    lngVCT& = lngVCT& + 1&
                    ReDim Preserve strValue$(1& To lngVCT& + 1&)
                End If
            Loop
        Else
            ' VIDｲﾝﾃﾞｯｸｽ,<ITEM[0固定]>
            strValue$(lngVCT& + 1&) = CStr(pVID.Unit.Value)
            lngVCT& = lngVCT& + 1&
        End If
        lngSvid& = lngSvid& + 1&
        
        Set pVID = Nothing
    Loop

    ' 送信データファイルセーブ
    lngAns& = SaveTraceValue&(strTRID$, lngCount&, strValue$())
   
    lngRet& = lngAns&
    
ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    ExecSumpllingTrace& = lngRet&
Exit Function

ErrFunc:
    lngRet& = -1&
    Call g_clsSemiControl.LogPrint("TraceControl.ExecSumpllingTrace: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc
   
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecCreateTrace
' 機  能：ﾄﾚｰｽ報告ｼｰｹﾝｽを生成する
' 引  数：String : TRID
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  0以下:異常  1～:生成されたｼｰｹﾝｽのﾊﾝﾄﾞﾙ (複数同時生成の場合、先頭のもの)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecCreateTrace(ByVal strTRID As String) As Long

    Dim lngL1       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim lngIdx      As Long
    Dim lngVCT      As Long
    Dim lngVar      As Long
    Dim lngHndlSeq  As Long
    Dim lngSMPLN    As Long
    Dim lngREPGSZ   As Long
    Dim lngItemCnt  As Long
    Dim lngValue    As Long
    Dim lngFileCnt  As Long
    Dim lngUnit     As Long
    Dim strLog      As String
    Dim strEvt      As String
    Dim strSTIME    As String
    Dim strItem     As String
    Dim Value()     As Variant
    Dim pVID        As VidUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    Dim pSVID       As New StringListClass
    Dim pStruct     As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    ReDim Value(1& To MDEF_LIMIT_SVID_MAX&)
    lngRet& = -1&
    
    lngIdx& = Me.ExistTrace&(strTRID$)
    If lngIdx& < 0& Then
        Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: specified TRID None TRID: " & strTRID$, True)
        lngRet& = -1&
        GoTo ExitFunc
    End If
    
    If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
        Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: omit trace generation for states other than ON-LINE")
        lngRet& = 0&
        GoTo ExitFunc
    End If
    
    Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: trace report TRID: " & strTRID$)
    
    strLog$ = "[TraceDataSend Event] "
    strEvt$ = MDEF_SEQNAME_TraceDataSend
    GoSub ExecCreateTrace_MakeSeq
    
    ' SVID列挙
    pLine.CommaText$ = mclsTraceList.Strings$(lngIdx&)
    lngSMPLN& = pOpal.CLngDef(pLine.Strings$(3))
    lngREPGSZ& = pOpal.CLngDef(pLine.Strings$(4))
    lngLp& = 6&
    Do While (lngLp& < pLine.Count&)
        Call pSVID.Add(pLine.Strings$(lngLp&))
        lngLp& = lngLp& + 1&
    Loop

    ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
    Set pSFD = pSEQ.StepByIndex(0).prSFUnit     ' ←は As New ﾒﾝﾊﾞなので必ず参照できる

    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの内蔵ﾃﾞｰﾀの初期化
    Call pSFD.Clear

    ' 動的ｽﾄﾗｸﾁｬの生成とｱｲﾃﾑﾃﾞｰﾀの代入
    With pStruct

        Call .Clear

        ' L.4
        Call .Add("L.4 {")

        ' 1,<TRID>
        Call .Add("  1,<" & MDEF_ITEMNAME_TRID$ & ">")
        lngAns& = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_TRID$, 0&, strTRID$)
        If lngAns& <> 0& Then
            Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_TRID$ & "result:" & Trim(CStr(lngAns&)) & "]", True)
            lngRet& = -13&
            GoTo ExitFunc
        End If

        ' 2,<SMPLN>
        Call .Add("  2,<" & MDEF_ITEMNAME_SMPLN$ & ">")
        lngAns& = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_SMPLN$, 0&, lngSMPLN&)
        If lngAns& <> 0& Then
            Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_SMPLN$ & "result:" & Trim(CStr(lngAns&)) & "]", True)
            lngRet& = -13&
            GoTo ExitFunc
        End If

        ' 3,<STIME>
        Call .Add("  3,<" & MDEF_ITEMNAME_STIME$ & ">")
        
        ' ECIDのTimeFormatの設定に従う
        strSTIME$ = GetNowTime_TimeFormat()
        lngAns& = zfunSetSFItemSingle(pSFD, MDEF_ITEMNAME_STIME$, 0&, strSTIME$)
        If lngAns& <> 0& Then
            Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: SFD item set error [SFD: " & pSFD.NameSF & " ITEM:" & MDEF_ITEMNAME_STIME$ & "result:" & Trim(CStr(lngAns&)) & "]", True)
            lngRet& = -13&
            GoTo ExitFunc
        End If

        ' 送信データファイルリード
        lngValue& = 0&
        lngFileCnt& = 0&
        For lngL1& = 0& To lngREPGSZ& - 1&
            lngAns& = LoadTraceValue&(strTRID$, lngL1&, lngValue&, lngFileCnt&, Value())
        Next lngL1&
        
        lngValue& = pSVID.Count& * lngFileCnt&
        ' 4,L.SVID数
        Call .Add("  4,L." & Trim(CStr(lngValue&)) & " {")

        lngItemCnt& = 1&
        lngVar& = 0&
        For lngL1& = 0& To lngFileCnt& - 1&
        
            lngVCT& = 0&
            Do While (lngVCT& < pSVID.Count&)
    
                Set pVID = mclsListVID.UnitBySVID(pSVID.Strings$(lngVCT&))
    
                strItem$ = zfunVidTypeToStr$(pVID.Unit.ItemMode)
                If strItem$ = "" Then
                    ' 未知のｱｲﾃﾑﾀｲﾌﾟ
                    lngRet& = -6&
                    GoTo ExitFunc
                End If
        
                If pVID.Unit.IsString Then
                    ' ｱｲﾃﾑ長を示す文字をFix
                    strItem$ = Replace(strItem$, "*", Trim(CStr(pVID.Unit.length%)), , , vbTextCompare)
                End If
    
                ' ｱｲﾃﾑ配列数をFix
                lngAns& = zfunSetSFItemArray(pSFD, strItem$, pVID.Unit.Count&, lngIdx&)
                If lngAns& <> 0& Then
                    Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: SFD item array number set abnormality [SFD: " & pSFD.NameSF & " ITEM:" & strItem$ & "result:" & Trim(CStr(lngAns&)) & "]", True)
                    lngRet& = -13&
                    GoTo ExitFunc
                End If
    
                If 1& < pVID.Unit.Count& Then
    
                    ' VIDｲﾝﾃﾞｯｸｽ,L.ITEM配列数
                    Call .Add("      " & Trim(CStr(lngItemCnt&)) & ",L." & Trim(CStr(pVID.Unit.Count&)) & " {")
    
                    lngUnit& = 0&
                    Do While (lngUnit& < pVID.Unit.Count&)
    
                        lngVar& = lngVar& + 1&
                                                
                        ' ITEMｲﾝﾃﾞｯｸｽ,<ITEM[ITEMｲﾝﾃﾞｯｸｽ]>
                        If pVID.Unit.ItemMode = E_ItemMode.eim_F20_Ascii Or _
                            pVID.Unit.ItemMode = E_ItemMode.eim_F21_Jis Or _
                            pVID.Unit.ItemMode = E_ItemMode.eim_F22_Char Then
                            
                            Value(lngVar&) = Value(lngVar&)
                            
                        Else
                            If Value(lngVar&) = "" Then
                                Value(lngVar&) = vbEmpty
                            Else
                                Value(lngVar&) = Value(lngVar&)
                            End If
                        End If
    
                        Call .Add("           " & Trim(CStr(lngUnit& + 1&)) & ",<" & strItem$ & "[" & Trim(CStr(lngIdx& + lngUnit& - 1&)) & "]>")
                        lngAns& = zfunSetSFItemSingle(pSFD, strItem$, lngIdx& + lngUnit& - 1&, Value(lngVar&))
                        If lngAns& <> 0& Then
                            Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: SFD item set error [SFD:" & pSFD.NameSF & " ITEM:" & strItem$ & "(" & Trim(CStr(lngVar&)) & ")result:" & Trim(CStr(lngAns&)) & "]", True)
                            lngRet& = -13&
                            GoTo ExitFunc
                        End If
                        lngUnit& = lngUnit& + 1&
                    Loop
                    Call .Add("           }")
    
                Else
    
                    lngVar& = lngVar& + 1&
                                        
                    ' VIDｲﾝﾃﾞｯｸｽ,<ITEM[0固定]>
                    If pVID.Unit.ItemMode = E_ItemMode.eim_F20_Ascii Or _
                        pVID.Unit.ItemMode = E_ItemMode.eim_F21_Jis Or _
                        pVID.Unit.ItemMode = E_ItemMode.eim_F22_Char Then
                        
                        Value(lngVar&) = Value(lngVar&)
                        
                    Else
                        If Value(lngVar&) = "" Then
                            Value(lngVar&) = vbEmpty
                        Else
                            Value(lngVar&) = Value(lngVar&)
                        End If
                    End If
    
                    Call .Add("           " & Trim(CStr(lngItemCnt&)) & ",<" & strItem$ & "[" & Trim(CStr(lngIdx& - 1&)) & "]>")
                    lngAns& = zfunSetSFItemSingle(pSFD, strItem$, lngIdx& - 1&, Value(lngVar&))
                    If lngAns& <> 0& Then
                        Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: SFD item set error [SFD:" & pSFD.NameSF & " ITEM:" & strItem$ & "result: " & Trim(CStr(lngAns&)) & "]", True)
                        lngRet& = -13&
                        GoTo ExitFunc
                    End If
                End If
    
                Set pVID = Nothing
                lngVCT& = lngVCT& + 1&
                lngItemCnt& = lngItemCnt& + 1&
                
            Loop
            
            ' データファイル削除
            lngAns& = DeleteTraceValue&(strTRID$, lngL1&)
        Next lngL1&
        Call .Add("    }")
        Call .Add("}")
    
    End With

    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへｽﾄﾗｸﾁｬの登録
    lngAns& = pSFD.ExecDynamicStruct&(pStruct)
    If lngAns& <> 0& Then
        Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: SFD dynamic structure definition abnormality [SFD:" & pSFD.NameSF & "result: " & Trim(CStr(lngAns&)) & "]", True)
        lngRet& = -14&
        GoTo ExitFunc
    End If


    ' ｼｰｹﾝｽを起動状態にｾｯﾄ
    pSEQ.prStep& = 0&
    pSEQ.TimerSeq.Limit& = 0& ' T3超過のみなのでｼｰｹﾝｽﾀｲﾑｱｳﾄは不要
    Call pSEQ.StepByIndex(0).prSFUnit.StatusSet(E_SFStatus.est_SendWait)

    ' 戻り値(ｼｰｹﾝｽﾊﾝﾄﾞﾙ)をｾｯﾄして完了
    lngAns& = lngHndlSeq&

    ' 生成結果ﾛｸﾞ
    If 0& <= lngAns& Then
        strLog$ = "TraceControl.ExecCreateTrace:" & strLog$ & "generation sequence handle <" & Trim(CStr(lngAns&)) & ">"
        Call g_clsSemiControl.LogPrint(strLog$)
        Call g_clsSemiControl.ChargeEvent(lngAns&)
    Else
        strLog = "TraceControl.ExecCreateTrace:" & strLog & "reason for nonsequence generation: " & Trim(CStr(lngAns&))
        Call g_clsSemiControl.LogPrint(strLog$, True)
    End If

    lngRet& = lngAns&

ExitFunc:
    On Error GoTo 0
    Set pVID = Nothing
    Set pSFD = Nothing
    Set pSEQ = Nothing
    ExecCreateTrace& = lngRet&
Exit Function

ErrFunc:
    lngRet& = -1&
    Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

ExecCreateTrace_MakeSeq:
    ' ｼｰｹﾝｽの生成
    lngHndlSeq& = g_clsSemiControl.SessionCtrl.ExecSequenceCreate&(strEvt$)
    If lngHndlSeq& <= 0& Then
        Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: sequence generation error [SEQ: " & strEvt$ & "result:" & Trim(CStr(lngHndlSeq&)) & "]", True)
        lngRet& = -2&
        GoTo ExitFunc
    End If

    ' ｼｰｹﾝｽにｱﾀｯﾁ
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngHndlSeq&)
    If pSEQ Is Nothing Then
        Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: sequence unavailable [SEQ:" & strEvt$ & "]", True)
        lngRet& = -2&
        GoTo ExitFunc
    End If

    ' ｽﾃｯﾌﾟの存在確認
    If (pSEQ.StepByIndex(0) Is Nothing) Then
        Call g_clsSemiControl.LogPrint("TraceControl.ExecCreateTrace: sequence step reference not possible [SEQ:" & strEvt$ & " STEP:0]", True)
        lngRet& = -2&
        GoTo ExitFunc
    End If
Return
' <===

End Function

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
' 関数名：zfunVidTypeToStr
' 機  能：ｱｲﾃﾑﾀｲﾌﾟ指定で動的ｽﾄﾗｸﾁｬ用の文字名称を得る
' 引  数：E_ItemMode : ｱｲﾃﾑﾀｲﾌﾟ列挙値
' 戻り値：String : ｱｲﾃﾑﾀｲﾌﾟ名
' ---------------------------------------------------------------------------
Private Function zfunVidTypeToStr(enmMode As E_ItemMode) As String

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
    
    zfunVidTypeToStr = strWork
    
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
        
    
    ' 自身のVIDﾘｽﾄをｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗから参照する
    Set mclsListVID = g_clsEventCtrl.ListVID
    If (mclsListVID Is Nothing) Then
        lngRet = -3     ' VIDﾘｽﾄ参照不可
        GoTo ExitFunc
    End If
    
    
    ' ｾｯｼｮﾝ設定ﾃﾞｰﾀを取得
    Call SEMILIB_ConfigMemGet(mtypSessionConfig)
    
    
    ' ﾄﾚｰｽ設定ﾘｽﾄの復元
    Call zsubLoadFromFile
    
    ' ﾄﾚｰｽﾃﾞｰﾀ保存フォルダの確認
    If Trim$(Dir$(DEF_TRACE_FILE$, vbDirectory)) = "" Then
        MkDir (DEF_TRACE_FILE$)
    End If
    
    lngRet = 0
    
ExitFunc:
    ExecInitialize = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AddTrace
' 機  能：ﾄﾚｰｽ定義を追加する
' 引  数：Long            : TRID
'         Long            : DSPER
'         Long            : TOTSMP
'         Long            : SMPLN
'         Long            : REPGSZ
'         Long            : COUNT
'         StringListClass : SVID
' 戻り値：Long : 0:OK 1:SVIDが多すぎる 2:TRACE定義数過多 3:無効TRACE間隔 4:指定されたSVID不明 5:無効なREPGSZ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function AddTrace(ByVal strTRID As String, _
                         ByVal lngDSPER As Long, _
                         ByVal lngTOTSMP As Long, _
                         ByVal lngSMPLN As Long, _
                         ByVal lngREPGSZ As Long, _
                         ByVal lngCount As Long, _
                         ByRef pSVID As StringListClass) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim strLog  As String
    Dim pLine   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    
    Call pLine.Clear
    Call pLine.Add(Trim(strTRID))
    Call pLine.Add(Trim(CStr(lngDSPER)))
    Call pLine.Add(Trim(CStr(lngTOTSMP)))
    Call pLine.Add(Trim(CStr(lngSMPLN)))
    Call pLine.Add(Trim(CStr(lngREPGSZ)))
    Call pLine.Add(Trim(CStr(lngCount&)))
    Call pLine.Add(pSVID.CommaText)
    
    If Not mblnInit Then
        lngRet = 6
        strLog = "Uninitialized"
        GoTo ExitFunc
    End If
    
    If MDEF_LIMIT_TRID_MAX <= mclsTraceList.Count Then
        lngRet = 2
        strLog = "TRACE too many definitions"
        GoTo ExitFunc
    End If
    
    If (pSVID Is Nothing) Then
        lngRet = 4
        strLog = "SVID illegal"
        GoTo ExitFunc
    Else
        If pSVID.Count = 0 Then
            lngRet = 4
            strLog = "SVID illegal"
            GoTo ExitFunc
        End If
    End If
    
    If Trim(strTRID) = "" Then
        lngRet = 2
        strLog = "TRID illegal"
        GoTo ExitFunc
    End If
    
    If 0 < Me.ExistTrace(strTRID) Then
        lngRet = 2
        strLog = "Duplicate TRID"
        GoTo ExitFunc
    End If
    
    If lngDSPER < MDEF_LIMIT_DSPER_MIN Or lngDSPER < 0 Then
        lngRet = 3
        strLog = "DSPER illegal"
        GoTo ExitFunc
    End If
    
    If lngTOTSMP <= 0 Or lngTOTSMP <= lngSMPLN Then
        lngRet = 3
        strLog = "TOTSMP illegal"
        GoTo ExitFunc
        
    ElseIf MDEF_LIMIT_TOTSMP_MAX < lngTOTSMP Then
        lngRet = 3
        strLog = "TOTSMP excess"
        GoTo ExitFunc
    End If
    
    If lngREPGSZ < 0 Then
        lngRet = 5
        strLog = "REPGSZ illegal"
        GoTo ExitFunc
    End If
    
    If lngCount& < 0& Then
        lngRet& = 3
        strLog$ = "COUNT illegal"
        GoTo ExitFunc
    End If

    If MDEF_LIMIT_SVID_MAX < pSVID.Count Then
        lngRet = 1
        strLog = "SVID excess"
        GoTo ExitFunc
    End If
        
    lngLp = 0
    Do While (lngLp < pSVID.Count)
        If (mclsListVID.UnitBySVID(pSVID.Strings(lngLp)) Is Nothing) Then
            lngRet = 8
            strLog = "SVID not applicable"
            GoTo ExitFunc
        End If
        lngLp = lngLp + 1
    Loop

    ReDim Preserve mclsTraceWdt(0 To mclsTraceList.Count)
    
    Set mclsTraceWdt(mclsTraceList.Count) = New TimeScaleClass
    mclsTraceWdt(mclsTraceList.Count).Limit = (lngDSPER * 1000&)
    
    Call mclsTraceList.Add(pLine.CommaText)
    
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    If lngRet <> 0 Then
        Call g_clsSemiControl.LogPrint("TraceControl:AddTrace: illegal TRACE reason for definition:" & strLog & " '" & pLine.CommaText & "'", True)
    End If
    AddTrace = lngRet
Exit Function

ErrFunc:
    lngRet = 9
    strLog = "exception"
    Call g_clsSemiControl.LogPrint("TraceControl.AddTrace: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Function
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：WriteTrace
' 機  能：ﾄﾚｰｽ状態の書き出し
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub WriteTrace()

    If mblnInit Then
        Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace: Trace status preservation implementationd")
        If Not mclsTraceList.SaveToFile(MDEF_LIST_FILE) Then
            Call g_clsSemiControl.LogPrint("TraceControl.WriteTrace: TRACE data can not be saved ", True)
        End If
    Else
        Call g_clsSemiControl.LogPrint("TraceControl.CycleTrace: Trace status save request in uninitialized state", True)
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLoadFromFile
' 機  能：ﾄﾚｰｽ定義ﾌｧｲﾙを読み込む
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubLoadFromFile()

    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim lngCt       As Long
    Dim lngDSPER    As Long
    Dim lngTOTSMP   As Long
    Dim lngSMPLN    As Long
    Dim lngREPGSZ   As Long
    Dim lngCount    As Long
    Dim strTRID     As String
    Dim strSVID     As String
    Dim strLog      As String
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    Dim pSVID       As New StringListClass
    Dim pFile       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    mblnInit = True
    
    ' 初期化
    Call mclsTraceList.Clear
    
    ' 読み込み
    If Not pFile.LoadFromFile(MDEF_LIST_FILE, True) Then
        Call g_clsSemiControl.LogPrint("TraceControl.zsubLoadFromFile: Trace definition file can not be loaded (Processing continues)", True)
        GoTo ExitFunc
    End If
    
    ' 空白除去(内側も)＆大文字化
    Call pFile.SetTrim(True)
    Call pFile.SetUCase
    
    ' 分解
    lngLp = 0
    Do While (lngLp < pFile.Count)
        pLine.CommaText = pFile.Strings(lngLp)
        If pLine.Count < 6 Then
            strLog = "Definition field shortage"
            strTRID = ""
        Else
            strTRID = pLine.Strings(0)
            lngDSPER = pOpal.CLngDef(pLine.Strings(1), -1)
            lngTOTSMP = pOpal.CLngDef(pLine.Strings(2), -1)
            lngSMPLN = pOpal.CLngDef(pLine.Strings(3))
            lngREPGSZ = pOpal.CLngDef(pLine.Strings(4), -1)
            lngCount& = 0&
            
            Call pSVID.Clear
            lngCt = 6
            Do While (lngCt < pLine.Count)
                Call pSVID.Add(pLine.Strings(lngCt))
                lngCt = lngCt + 1
            Loop
            
            lngAns& = Me.AddTrace(strTRID$, lngDSPER&, lngTOTSMP&, lngSMPLN&, lngREPGSZ&, lngCount&, pSVID)
            
        End If
        
        If lngAns <> 0 Then
            ' 無効な定義ﾚｺｰﾄﾞ(AddTraceで理由はﾛｸﾞられている)
            Exit Do
        End If
        lngLp = lngLp + 1
    Loop
    
    Call g_clsSemiControl.LogPrint("TraceControl:zsubLoadFromFile: effective tracking definition" & Trim(CStr(mclsTraceList.Count)) & "something")
    
    If 0 < mclsTraceList.Count Then
        Call pLine.Clear
        lngLp = 0
        Do While (lngLp < mclsTraceList.Count)
            Call pLine.Add("TRACE定義:" & mclsTraceList.Strings(lngLp))
            lngLp = lngLp + 1
        Loop
        Call g_clsSemiControl.LogPrintEx(pLine)
    End If
    
    
ExitFunc:
    On Error GoTo 0
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("TraceControl.zsubLoadFromFile: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

'=================================================================
'       トレースデータの保存
'=================================================================
Public Function SaveTraceValue(strTraceID As String, lngCount As Long, _
                         strValue() As String) As Long
    
    Dim intNum      As Integer
    Dim Ip1         As Long
    Dim strFile     As String
    Dim S1          As String
    '
    Err.Clear: On Local Error Resume Next
    '
    S1$ = strTraceID$ & Right$("0000" & CStr(lngCount&), 4) & ".TXT"
    strFile$ = DEF_TRACE_FILE & S1$
    If Dir$(strFile$) = S1$ Then
        ' 何故か同じファイルが在った場合は迷わず"KILL"
        Kill strFile$
    End If
    '
    intNum% = FreeFile
    Open strFile$ For Output As #intNum%
    '
    For Ip1& = 1& To UBound(strValue())
        Print #intNum%, strValue$(Ip1&)
    Next Ip1&
    '
    Close #intNum%
    '
    SaveTraceValue& = Err
    '
End Function

'=================================================================
'       トレースデータの読み出し
'=================================================================
Public Function LoadTraceValue(strTraceID As String, lngCount As Long, _
                        lngValue As Long, lngFileCnt As Long, Value() As Variant) As Long
    
    Dim intNum      As Integer
    Dim strFile     As String
    Dim S1          As String
    '
    Err.Clear: On Local Error Resume Next
    '
    S1$ = strTraceID$ & Right$("0000" & CStr(lngCount&), 4) & ".TXT"
    strFile$ = DEF_TRACE_FILE & S1$
    If Dir$(strFile$) <> S1$ Then
        ' ファイルが無かったら無視
    
    Else
        ' データの読み込み
        lngFileCnt& = lngFileCnt& + 1&
        intNum% = FreeFile
        Open strFile$ For Input As #intNum%
        '
        Do
            lngValue& = lngValue& + 1&
            ReDim Preserve Value(1& To lngValue&)
            Line Input #intNum%, Value(lngValue&)
        Loop Until EOF(intNum%)
        '
        Close #intNum%
        '
    End If
    '
    If Err.Number > 0 Then
        Debug.Print "debug"
    End If
    
    LoadTraceValue& = Err
    '
End Function

'=================================================================
'       トレースデータのファイル削除
'=================================================================
Public Function DeleteTraceValue(strTraceID As String, lngCount As Long) As Long
    
    Dim strFile     As String
    Dim S1          As String
    '
    Err.Clear: On Local Error Resume Next
    '
    S1$ = strTraceID$ & Right$("0000" & CStr(lngCount&), 4) & ".TXT"
    strFile$ = DEF_TRACE_FILE & S1$
    If Dir$(strFile$) = S1$ Then
        Kill strFile$
    End If
    '
    DeleteTraceValue& = Err
    '
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Dim lngLp   As Long
    
    
    If mblnInit Then
        ' 動作中なら現状を保存
        Call Me.WriteTrace
    End If
    
    
    ' 自身が持っているVIDへの参照を開放しておく
    Set mclsListVID = Nothing
    
    Call Err.Clear
    On Error Resume Next
    
    ' ﾀｲﾏｰｲﾝｽﾀﾝｽの開放
    lngLp = 0
    Do While (lngLp < mclsTraceList.Count)
        If Not (mclsTraceWdt(lngLp) Is Nothing) Then
            Set mclsTraceWdt(lngLp) = Nothing
        End If
        lngLp = lngLp + 1
    Loop
    Erase mclsTraceWdt
    
    On Error GoTo 0
    
End Sub

