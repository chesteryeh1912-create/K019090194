VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RemoteControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾘﾓｰﾄ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：RemoteControl.cls
' ﾌｧｲﾙの説明：ﾘﾓｰﾄ制御処理機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/13 By T.Tometsuka. 設計
'                       Rev 00      2009/03/27 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/04/01 By T.Tometsuka. zfunExecRemoteControl修正
'                       Rev 02      2009/05/12 By T.Tometsuka. CreateWaitRcmdSeq追加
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
' 外部提供
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_RemoteControlCmdType  ' ﾘﾓｰﾄｺﾏﾝﾄﾞ種別列挙体
    erct_AUTO                       '  AUTO
    erct_STOP                       '  STOP
    erct_PAUSE                      '  PAUSE
    erct_RESUME                     '  RESUME
    erct_SIGNALLIGHT                '  SIGNAL-LIGHT
    erct_BZCTRL                     '  BUZZER-CTRL
    erct_ONLINEREMOTE               '  REMOTE
    erct_ONLINELOCAL                '  LOCAL
    erct_WFRECOVER                  '  WF-RECV
    erct_QRRECOVER                  '  QR-RECV
    ' Ins. 2015/11/02 by Y.Tanane ***>
    erct_WIDRECOVER                 '  WID-RECV
    erct_FIDRECOVER                 '  FID-RECV
    ' <***
    erct_PLRECOVER                  '  PEEL-RECV
    ' Del. 2015/11/04 by Y.Tanabe ***>
    'erct_NOTCHRECOVER               '  NOTCH-RECV
    ' <***
    erct_RFID_USE                   '  RFID Use
    erct_RFID_UNUSE                 '  RFID Unuse
    erct_Void = &H7FFF&             '  無効値
End Enum
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ｼｰｹﾝｽの定義名
Private Const MDEF_SEQNAME_HostCommandSendA     As String = "HostCommandSendA"  ' HOSTｺﾏﾝﾄﾞ処理 Type-A
Private Const MDEF_SEQNAME_HostCommandSendE     As String = "HostCommandSendE"  ' HOSTｺﾏﾝﾄﾞ処理 Type-E
Private Const MDEF_SEQNAME_HostCommandSendF     As String = "HostCommandSendF"  ' HOSTｺﾏﾝﾄﾞ処理 Type-F
Private Const MDEF_SEQNAME_HostCommandSendG     As String = "HostCommandSendG"  ' HOSTｺﾏﾝﾄﾞ処理 Type-G

' ｽﾄﾗｸﾁｬ用のｱｲﾃﾑ名定義
Private Const MDEF_VARNAME_CPCount              As String = "CPCount"   ' CP数
Private Const MDEF_VARNAME_ListCount            As String = "ListCount" ' LIST数
Private Const MDEF_ITEMNAME_RCMD                As String = "RCMD"      ' Remote Control Command
Private Const MDEF_ITEMNAME_CPNAME              As String = "CPNAME"    ' Command Parameter名
Private Const MDEF_ITEMNAME_CPVAL               As String = "CPVAL"     ' Command Parameter値
Private Const MDEF_ITEMNAME_CPVAL2              As String = "CPVAL2"    ' Command Parameter値
Private Const MDEF_ITEMNAME_HCACK               As String = "HCACK"     ' Host Command Acknowledge
Private Const MDEF_ITEMNAME_WPNAME              As String = "WPNAME"    ' WAFER-NAME ｱｲﾃﾑ名
Private Const MDEF_ITEMNAME_WPVAL               As String = "WPVAL"     ' WAFER-NAME ﾃﾞｰﾀ値
Private Const MDEF_VARNAME_PpCount              As String = "PpCount"   ' PPID数 変数名
Private Const MDEF_ITEMNAME_PPNAME              As String = "PPNAME"    ' PPID-NAME ｱｲﾃﾑ名
Private Const MDEF_ITEMNAME_PPVAL               As String = "PPVAL"     ' PPID-NAME ﾃﾞｰﾀ値
Private Const MDEF_ITEMNAME_CPACK               As String = "CPACK"     ' コマンドパラメータ確認コード

' 対応ｺﾏﾝﾄﾞ定義
Private Const MDEF_RCMD_AUTO                    As String = "AUTO"
Private Const MDEF_RCMD_STOP                    As String = "STOP"
Private Const MDEF_RCMD_PAUSE                   As String = "PAUSE"
Private Const MDEF_RCMD_RESUME                  As String = "RESUME"
Private Const MDEF_RCMD_SIGLIGHT                As String = "SIGNAL-LIGHT"
Private Const MDEF_RCMD_BZCTRL                  As String = "BUZZER-CTRL"
Private Const MDEF_RCMD_QRRECOVER               As String = "QR-RECV"
Private Const MDEF_RCMD_WIDRECOVER              As String = "WID-RECV"
Private Const MDEF_RCMD_FIDRECOVER              As String = "FID-RECV"
Private Const MDEF_RCMD_PLRECOVER               As String = "PEEL-RECV"
Private Const MDEF_RCMD_WFRECOVER               As String = "AL-RECV"
Private Const MDEF_RCMD_RFID_USE                As String = "RFID-USE"
Private Const MDEF_RCMD_RFID_UNUSE              As String = "RFID-UNUSE"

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
    
    ' ﾊﾞｯｸｱｯﾌﾟｺﾏﾝﾄﾞを初期化する
    Call g_clsBackupCpName.Clear
    Call g_clsBackupCpVal.Clear
    g_enmBackupRcmd = E_RemoteControlCmdType.erct_Void
    
    lngRet = 0
    
ExitFunc:
    ExecInitialize = lngRet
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
        Call g_clsSemiControl.LogPrint("RemoteControl.ProcessEvent: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け (とは言え、このﾓｼﾞｭｰﾙではｲﾍﾞﾝﾄﾚﾎﾟｰﾄしか対応してない)
    Select Case strName
    
        Case UCase(MDEF_SEQNAME_HostCommandSendA)
            Call zsubSeqHostCommandSendA(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_HostCommandSendE)
            Call zsubSeqHostCommandSendE(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_HostCommandSendF)
            Call zsubSeqHostCommandSendF(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_HostCommandSendG)
            Call zsubSeqHostCommandSendG(lngSeqHandle)
        
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub
' ---------------------------------------------------------------------------
' 関数名：zfunExecRemoteControl
' 機  能：ﾘﾓｰﾄｺﾏﾝﾄﾞをﾓﾆﾀｰへ通知して結果を返す
' 引  数：String     : ｺﾏﾝﾄﾞ文字列
'         StringList : ｺﾏﾝﾄﾞﾊﾟﾗﾒｰﾀ名ﾘｽﾄ
'         StringList : ｺﾏﾝﾄﾞﾊﾟﾗﾒｰﾀ値ﾘｽﾄ
' 戻り値：Long : ｺﾏﾝﾄﾞｱｸﾉﾘｯｼﾞ  0:了解  1:ｺﾏﾝﾄﾞ不正  2:Busy  3:ﾊﾟﾗﾒｰﾀ不正
' ---------------------------------------------------------------------------
Private Function zfunExecRemoteControl(ByVal strCmd As String, _
                                       ByRef pCpName As StringListClass, _
                                       ByRef pCpVal As StringListClass, _
                                       ByRef pRetCpName As StringListClass, _
                                       ByRef pRetCpAck As StringListClass) As Long
    Dim lngLp       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim blnAns      As Boolean
    Dim strModel    As String
    Dim enmCmd      As E_RemoteControlCmdType
    Dim pList       As New StringListClass
    Dim pLog        As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc

    Call pRetCpName.Clear
    Call pRetCpAck.Clear
    
    lngRet = 1
    
    ' ﾊﾟﾗﾒｰﾀﾁｪｯｸ
    If pCpName.Count <> pCpVal.Count Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zfunExecRemoteControl: parameter name and list the number of mismatches for the value", True)
        lngRet = 3      ' 少なくとも１つのパラメータは無効
        GoTo ExitFunc
    End If
    
    ' ﾛｸﾞ
    Call pLog.Clear
    Call pLog.Add("RemoteControl.zfunExecRemoteControl: command notification")
    Call pLog.Add("RCMD [" & strCmd & "]")
    lngLp = 0
    Do While (lngLp < pCpName.Count)
        Call pLog.Add("PARAM:" & pCpName.Strings(lngLp) & "='" & pCpVal.Strings(lngLp) & "'")
        lngLp = lngLp + 1
    Loop
    Call g_clsSemiControl.LogPrintEx(pLog)
    
    ' ｺﾏﾝﾄﾞ振分
    Select Case UCase(strCmd)
        Case MDEF_RCMD_AUTO:            enmCmd = E_RemoteControlCmdType.erct_AUTO
        Case MDEF_RCMD_STOP:            enmCmd = E_RemoteControlCmdType.erct_STOP
        Case MDEF_RCMD_PAUSE:           enmCmd = E_RemoteControlCmdType.erct_PAUSE
        Case MDEF_RCMD_RESUME:          enmCmd = E_RemoteControlCmdType.erct_RESUME
        Case MDEF_RCMD_SIGLIGHT:        enmCmd = E_RemoteControlCmdType.erct_SIGNALLIGHT
        Case MDEF_RCMD_BZCTRL:          enmCmd = E_RemoteControlCmdType.erct_BZCTRL
        Case MDEF_RCMD_PLRECOVER:       enmCmd = E_RemoteControlCmdType.erct_PLRECOVER
        Case MDEF_RCMD_WFRECOVER:       enmCmd = E_RemoteControlCmdType.erct_WFRECOVER
        Case MDEF_RCMD_RFID_USE:        enmCmd = E_RemoteControlCmdType.erct_RFID_USE
        Case MDEF_RCMD_RFID_UNUSE:      enmCmd = E_RemoteControlCmdType.erct_RFID_UNUSE
        Case "REMOTE":                  enmCmd = E_RemoteControlCmdType.erct_ONLINEREMOTE 'billy 1215
        Case "LOCAL":                   enmCmd = E_RemoteControlCmdType.erct_ONLINELOCAL 'billy 1215
            
        ' 未知のｺﾏﾝﾄﾞ
        Case Else
            Call g_clsSemiControl.LogPrint("RemoteControl.zfunExecRemoteControl: unknown command[" & strCmd & "]", True)
            lngRet = 1      ' ｺﾏﾝﾄﾞは存在しない
            GoTo ExitFunc
            
    End Select
    
    ' ﾓﾆﾀｰへ通知 (ﾓﾆﾀｰは、0:了解  1:ｺﾏﾝﾄﾞ不正  2:Busy  3:ﾊﾟﾗﾒｰﾀ不正 を返す)
    lngAns = RecvHostCommand(enmCmd, pCpName, pCpVal, pRetCpName, pRetCpAck)
    
    Call g_clsSemiControl.LogPrint("RemoteControl.zfunExecRemoteControl: command processing result[" & Trim(CStr(lngAns)) & "]", (lngAns <> 0))
    
    lngRet = lngAns
        
ExitFunc:
    On Error GoTo 0
    zfunExecRemoteControl = lngRet
Exit Function

ErrFunc:
    lngRet = 2
    Call g_clsSemiControl.LogPrint("RemoteControl.zfunExecRemoteControl: excepton[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zsubSeqHostCommandSendA
' 機  能：HOSTｺﾏﾝﾄﾞｼｰｹﾝｽ(Aﾀｲﾌﾟ)を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqHostCommandSendA(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngLp2      As Long
    Dim lngAns      As Long
    Dim lngAck      As Long
    Dim lngLCount   As Long
    Dim eItemMode   As E_ItemMode
    Dim sCmd        As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pCmd        As New StringListClass
    Dim pVal        As New StringListClass
    Dim pRetCpName  As New StringListClass
    Dim pRetCpAck   As New StringListClass
    Dim strArray()  As String


    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f41 受信完了

                        sCmd = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_RCMD).Value)
                        
                        If 0 < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_CPCount).Value Then
                            lngLp = 0
                            Do While (lngLp < .prSFUnit.ListVar.UnitByName(MDEF_VARNAME_CPCount).Value)
                                Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value(lngLp))
                                Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPVAL).Value(lngLp))
                                lngLp = lngLp + 1
                            Loop
                        Else
                            Call pCmd.Clear
                            Call pVal.Clear
                        End If

                        ' ｺﾏﾝﾄﾞ実施
                        Call pCmd.SetTrim
                        Call pVal.SetTrim
                        lngAck = zfunExecRemoteControl(sCmd, pCmd, pVal, pRetCpName, pRetCpAck)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: SFD reference not available  " & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_HCACK).Value = lngAck

                        lngLCount& = pRetCpName.Count
                        If lngLCount& > 0 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = lngLCount&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Resize(lngLCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Resize(lngLCount&)
                            
                            ' エラーコードとエラーテキストを設定する
                            For lngLp2& = 0 To lngLCount& - 1
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value(lngLp2&) = pRetCpName.Strings(lngLp2&)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Value(lngLp2&) = pRetCpAck.Strings(lngLp2&)
                            Next lngLp2&

                        End If
                        
                        Set pSFD = Nothing

                        ' s2f42を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f41 受信失敗
                        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvTimeOut Then
                        ' s2f41待ち時間切れ(T9超過)
                        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: T9 excess: " & .prSFUnit.NameSF, True)
                        GoSub zsubSeqHostCommandSendA_T9
                        lngSeqHandle = -1
                        
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f42 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f42 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Erase strArray
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqHostCommandSendA_T9:
    ReDim strArray(0 To 1)
    strArray(0) = "S02F41"  ' MEXP
    strArray(1) = "HCS"     ' EDID
    lngAns = g_clsSemiControl.SessionCtrl.ExecDispatchS9TypeC(13, strArray)
    If lngAns <> 0 Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendA: S9F13 reason for transmission failure: " & Trim(CStr(lngAns)), True)
    End If
Return

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqHostCommandSendE
' 機  能：HOSTｺﾏﾝﾄﾞｼｰｹﾝｽ(Aﾀｲﾌﾟ)を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqHostCommandSendE(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngLp2      As Long
    Dim lngAns      As Long
    Dim lngAck      As Long
    Dim lngLCount   As Long
    Dim sCmd        As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pCmd        As New StringListClass
    Dim pVal        As New StringListClass
    Dim pRetCpName  As New StringListClass
    Dim pRetCpAck   As New StringListClass
    Dim strArray()  As String


    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f41 受信完了

                        sCmd = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_RCMD).Value)
                        
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value(0))
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPVAL).Value)
                        
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value(1))
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPVAL2).Value)
                            
                        ' ｺﾏﾝﾄﾞ実施
                        Call pCmd.SetTrim
                        Call pVal.SetTrim
                        lngAck = zfunExecRemoteControl(sCmd, pCmd, pVal, pRetCpName, pRetCpAck)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_HCACK).Value = lngAck
                        
                        lngLCount& = pRetCpName.Count
                        If lngLCount& > 0 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = lngLCount&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Resize(lngLCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Resize(lngLCount&)
                            
                            ' エラーコードとエラーテキストを設定する
                            For lngLp2& = 0 To lngLCount& - 1
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value(lngLp2&) = pRetCpName.Strings(lngLp2&)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Value(lngLp2&) = pRetCpAck.Strings(lngLp2&)
                            Next lngLp2&

                        End If

                        Set pSFD = Nothing

                        ' s2f42を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f41 受信失敗
                        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvTimeOut Then
                        ' s2f41待ち時間切れ(T9超過)
                        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: T9 excess: " & .prSFUnit.NameSF, True)
                        GoSub zsubSeqHostCommandSendE_T9
                        lngSeqHandle = -1
                        
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f42 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f42 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Erase strArray
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqHostCommandSendE_T9:
    ReDim strArray(0 To 1)
    strArray(0) = "S02F41"  ' MEXP
    strArray(1) = "HCS"     ' EDID
    lngAns = g_clsSemiControl.SessionCtrl.ExecDispatchS9TypeC(13, strArray)
    If lngAns <> 0 Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendE: S9F13 reason for transmission failure: " & Trim(CStr(lngAns)), True)
    End If
Return

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqHostCommandSendF
' 機  能：HOSTｺﾏﾝﾄﾞｼｰｹﾝｽ(Fﾀｲﾌﾟ)を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqHostCommandSendF(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngLp2      As Long
    Dim lngAns      As Long
    Dim lngAck      As Long
    Dim lngLCount   As Long
    Dim eItemMode   As E_ItemMode
    Dim sCmd        As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pCmd        As New StringListClass
    Dim pVal        As New StringListClass
    Dim pRetCpName  As New StringListClass
    Dim pRetCpAck   As New StringListClass
    Dim strArray()  As String


    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f41 受信完了

                        sCmd = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_RCMD).Value)
                        Call pVal.Clear

                        ' ｺﾏﾝﾄﾞ実施
                        Call pCmd.SetTrim
                        Call pVal.SetTrim
                        lngAck = zfunExecRemoteControl(sCmd, pCmd, pVal, pRetCpName, pRetCpAck)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_HCACK).Value = lngAck
                        
                        lngLCount& = pRetCpName.Count
                        If lngLCount& > 0 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = lngLCount&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Resize(lngLCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Resize(lngLCount&)
                            
                            ' エラーコードとエラーテキストを設定する
                            For lngLp2& = 0 To lngLCount& - 1
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value(lngLp2&) = pRetCpName.Strings(lngLp2&)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Value(lngLp2&) = pRetCpAck.Strings(lngLp2&)
                            Next lngLp2&

                        End If

                        Set pSFD = Nothing

                        ' s2f42を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f41 受信失敗
                        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvTimeOut Then
                        ' s2f41待ち時間切れ(T9超過)
                        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: T9 excess: " & .prSFUnit.NameSF, True)
                        GoSub zsubSeqHostCommandSendF_T9
                        lngSeqHandle = -1
                        
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f42 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f42 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Erase strArray
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqHostCommandSendF_T9:
    ReDim strArray(0 To 1)
    strArray(0) = "S02F41"  ' MEXP
    strArray(1) = "HCS"     ' EDID
    lngAns = g_clsSemiControl.SessionCtrl.ExecDispatchS9TypeC(13, strArray)
    If lngAns <> 0 Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendF: S9F13 reason for transmission failure: " & Trim(CStr(lngAns)), True)
    End If
Return

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqHostCommandSendG
' 機  能：HOSTｺﾏﾝﾄﾞｼｰｹﾝｽ(Aﾀｲﾌﾟ)を処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqHostCommandSendG(ByRef lngSeqHandle As Long)

    Dim lngLp       As Long
    Dim lngLp2      As Long
    Dim lngAns      As Long
    Dim lngAck      As Long
    Dim lngLCount   As Long
    Dim sCmd        As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pSFD        As StreamFunctionUnit
    Dim pOpal       As New OpalClass
    Dim pCmd        As New StringListClass
    Dim pVal        As New StringListClass
    Dim pRetCpName  As New StringListClass
    Dim pRetCpAck   As New StringListClass
    Dim strArray()  As String


    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If


    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else

                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f41 受信完了

                        sCmd = Trim(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_RCMD).Value)
                        
                        Call pCmd.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value)
                        Call pVal.Add(.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_CPVAL2).Value)
                            
                        ' ｺﾏﾝﾄﾞ実施
                        Call pCmd.SetTrim
                        Call pVal.SetTrim
                        lngAck = zfunExecRemoteControl(sCmd, pCmd, pVal, pRetCpName, pRetCpAck)
                        
                        pSEQ.prStep = 1

                        ' ｼｰｹﾝｽの先頭ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを参照
                        Set pSFD = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit
                        If (pSFD Is Nothing) Then
                            Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: SFD reference not available" & pSFD.Name & " STEP:" & Trim(CStr(pSEQ.prStep)), True)
                            lngSeqHandle = -1
                            GoTo ExitProc
                        End If

                        ' ｱｲﾃﾑﾃﾞｰﾀのｾｯﾄ
                        pSFD.ListItem.UnitByName(MDEF_ITEMNAME_HCACK).Value = lngAck
                        
                        lngLCount& = pRetCpName.Count
                        If lngLCount& > 0 Then
                            ' 配列を確保する
                            pSFD.ListVar.UnitByName(MDEF_VARNAME_ListCount).Value = lngLCount&
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Clear
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Resize(lngLCount&)
                            Call pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Resize(lngLCount&)
                            
                            ' エラーコードとエラーテキストを設定する
                            For lngLp2& = 0 To lngLCount& - 1
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPNAME).Value(lngLp2&) = pRetCpName.Strings(lngLp2&)
                                pSFD.ListItem.UnitByName(MDEF_ITEMNAME_CPACK).Value(lngLp2&) = pRetCpAck.Strings(lngLp2&)
                            Next lngLp2&

                        End If

                        Set pSFD = Nothing

                        ' s2f42を送信待機へ
                        Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f41 受信失敗
                        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: reception failure:" & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvTimeOut Then
                        ' s2f41待ち時間切れ(T9超過)
                        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: T9 exceeded:" & .prSFUnit.NameSF, True)
                        GoSub zsubSeqHostCommandSendG_T9
                        lngSeqHandle = -1
                        
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f42 送信完了
                    lngSeqHandle = -1

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f42 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If

            End With

        Case Else
            Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pSEQ = Nothing
    Erase strArray
Exit Sub

ErrFunc:
    Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqHostCommandSendG_T9:
    ReDim strArray(0 To 1)
    strArray(0) = "S02F41"  ' MEXP
    strArray(1) = "HCS"     ' EDID
    lngAns = g_clsSemiControl.SessionCtrl.ExecDispatchS9TypeC(13, strArray)
    If lngAns <> 0 Then
        Call g_clsSemiControl.LogPrint("RemoteControl.zsubSeqHostCommandSendG: S9F13 reason for transmission failure::" & Trim(CStr(lngAns)), True)
    End If
Return

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CreateWaitRcmdSeq
' 機  能：ﾘﾓｰﾄｺﾏﾝﾄﾞ待ちｲﾍﾞﾝﾄを追加する
' 引  数：Long : 待ち時間(ﾐﾘ秒)
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  0以下:異常  1～:生成されたｼｰｹﾝｽのﾊﾝﾄﾞﾙ (複数同時生成の場合、先頭のもの)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CreateWaitRcmdSeq(ByVal lngWaitTime As Long) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    ' ｼｰｹﾝｽの待ち追加実施 (ﾏｽﾀｰﾘｽﾄの登録名と同じ名前の新たなｼｰｹﾝｽﾕﾆｯﾄを生成して、ｼｰｹﾝｽﾊﾝﾄﾞﾙを取得する)
    lngAns = g_clsSemiControl.SessionCtrl.ExecSequenceCreate(MDEF_SEQNAME_HostCommandSendA)
    If lngAns <= 0 Then
        Call g_clsSemiControl.LogPrint("RemoteControl.CreateWaitRcmdSeq: the reason for generating a remote command wait sequence: " & Trim(CStr(lngAns)), True)
        GoTo ExitFunc
    End If
    
    If (g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngAns) Is Nothing) Then
        Call g_clsSemiControl.LogPrint("RemoteControl.CreateWaitRcmdSeq: can not refer to remote command wait sequence", True)
        GoTo ExitFunc
    End If
    
    With g_clsSemiControl.SessionCtrl.ExecSequenceAtach(lngAns)
    
        ' s2f41を受信待機へ
        .prStep = 0
        Call .StepByIndex(.prStep).prSFUnit.StatusSet(E_SFStatus.est_RecvWait)

        ' s2f41待ちT9起動
        If 0 < lngWaitTime Then
            .TimerSeq.Limit = lngWaitTime
        Else
            .TimerSeq.Limit = mtypSessionConfig.lngTimerSeq
        End If
        
    End With
    
    Call g_clsSemiControl.ChargeEvent(lngAns)

    lngRet = lngAns
    
ExitFunc:
    CreateWaitRcmdSeq = lngRet
Exit Function

ErrFunc:
    lngRet = -1
    Call g_clsSemiControl.LogPrint("RemoteControl.CreateWaitRcmdSeq: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    ' 特に処理なし
    
End Sub

