VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SessionUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：SessionUnit
' ﾌｧｲﾙ正式名：SessionUnit.cls
' ﾌｧｲﾙの説明：ｾｯｼｮﾝの持つ機能を提供する
'
'                       FirstRev.   2007/10/30 By T.Tometsuka. 設計
'                       Rev 00      2007/11/16 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/25 By T.Tometsuka. SEMIｼﾘｰｽﾞとして標準ｸﾗｽ化
'                       Rev 02      2009/02/26 By T.Tometsuka. 起動時と切断時の挙動の詳細制御追加
'                       Rev 03      2009/02/27 By T.Tometsuka. 他ﾓｼﾞｭｰﾙへの通知機能を強化
'                       Rev 04      2009/03/11 By T.Tometsuka. ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ型の参照ﾁｪｯｸを修正
'                       Rev 05      2009/03/17 By T.Tometsuka. ｾｯｼｮﾝ制御ﾀｲﾏｰｺﾝﾎﾟｰﾈﾝﾄの名称修正と初期化時の処理追加
'                       Rev 06      2009/03/24 By T.Tometsuka. 例外処理系の修正
'                       Rev 07      2009/03/30 By T.Tometsuka. zsubEvtRecvComp修正
'                       Rev 08      2009/04/08 By T.Tometsuka. 通信ﾃﾞｰﾀの外部提供機能追加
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
' 外部提供 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Public Enum E_SessionEventKindStatus        ' ｾｯｼｮﾝｲﾍﾞﾝﾄ種別ｽﾃｰﾀｽ (※1はHSMSのみ、※2はSECSのみ)
    seks_Void = 0                           '  無効ｲﾍﾞﾝﾄ
    seks_T5Over                             '  T5超過 (※1)
    seks_ChgConnect                         '  接続状態変化
    seks_ChgSelect                          '  ｾﾚｸﾄ状態変化 (※1)
    seks_RecvLink                           '  LinkReqの応答を正常に受けた (※1)
    seks_RecvReject                         '  Reject通知を受けた (※1)
    seks_RecvAbort                          '  受信ｱﾎﾞｰﾄ (SxF0) が発生
    seks_RecvIllegal                        '  ﾍｯﾀﾞ判定不能なﾒｯｾｰｼﾞを受けた (ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝとして信頼できないもの)
    seks_RecvUnPlan                         '  期待した時期以外に正規1次ﾒｯｾｰｼﾞを受信した
    seks_RecvUDN                            '  ｾｯｼｮﾝ/ﾃﾞﾊﾞｲｽ ID 不一致ﾒｯｾｰｼﾞを受信
    seks_RecvUSN                            '  未定義ｽﾄﾘｰﾑ 受信
    seks_RecvUFN                            '  未定義ﾌｧﾝｸｼｮﾝ 受信
    seks_RecvIDN                            '  ﾃﾞｰﾀ異常ﾒｯｾｰｼﾞ 受信
    seks_RecvDLN                            '  ﾃﾞｰﾀ長が多すぎるﾒｯｾｰｼﾞ 受信
    seks_RecvT1Over                         '  受信T1超過 (※2)
    seks_RecvT2Over                         '  受信T2超過 (※2)
    seks_RecvT3Over                         '  受信T3超過 (※2)
    seks_RecvT4Over                         '  受信T4超過 (※2)
    seks_RecvT6Over                         '  受信T6超過 (※1)
    seks_RecvT7Over                         '  受信T7超過 (※1)
    seks_RecvT8Over                         '  受信T8超過 (※1)
    seks_SendAbort                          '  送信ｱﾎﾞｰﾄ (送信不良) が発生
    seks_SendRtyOver                        '  送信試行回数超過 (※2)
    seks_Terminate                          '  ｾｯｼｮﾝ機能の完全停止完了
End Enum

Public Enum E_SessionConnectStatus          ' ｾｯｼｮﾝ接続ｽﾃｰﾀｽ
    eSCS_DisConnect = 0                     '  未接続 (SECS/HSMS)
    eSCS_WaitEstablish                      '  確立待ち(HSMSのみ)
    eSCS_Connected                          '  接続完了 (SECS/HSMS)
End Enum

Public Enum E_SessionSelectStatus           ' ｾｯｼｮﾝｾﾚｸﾄｽﾃｰﾀｽ
    eSSS_Deselect = 0                       '  非ｾﾚｸﾄ(HSMSのみ)
    eSSS_WaitSelect                         '  完了待ち(HSMSのみ)
    eSSS_Select                             '  ｾﾚｸﾄ(HSMSのみ)
End Enum

Public Enum E_SessionOperateStatus          ' ｾｯｼｮﾝ動作状態
    esm_Void = 0                            '  無効ｾｯｼｮﾝ
    esm_CompleteStop                        '  待機状態
    esm_WaitStart                           '  起動待機(起動処理が完全完結していない。完了後→esm_Startへ)
    esm_Start                               '  動作中
    esm_WaitStop                            '  停止待機(停止処理が完了していない。完了後→待機へ)
End Enum


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 ｲﾍﾞﾝﾄﾄﾞﾗｲﾊﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Event NotifyEvent(ByVal enmEvtKind As E_SessionEventKindStatus)      ' 一般ｲﾍﾞﾝﾄの通知
Public Event NotifyHandleCreate(ByVal lngSeqHandle As Long)                 ' ｼｰｹﾝｽ生成ｲﾍﾞﾝﾄの通知
Public Event NotifyHandleUpdate(ByVal lngSeqHandle As Long)                 ' ｼｰｹﾝｽ更新ｲﾍﾞﾝﾄの通知
Public Event NotifyMsgMon(ByVal strPipeFeedString As String)                ' 通信ﾓﾆﾀ用ｲﾍﾞﾝﾄの通知


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Status_LineMode      As Integer      ' 0:OffLine 1:Attempnt 2:OnLineLocal 6:OnLineRemote
Public Status_Error         As Integer      ' 0:正常

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmlngErrNum     As Long                     ' ｴﾗｰ番号
Private FmstrErrMsg     As String                   ' ｴﾗｰﾒｯｾｰｼﾞ記憶
Private FmstrErrProc    As String                   ' ｴﾗｰ機能記憶
Private FmlngLMode      As Long                     ' 言語ﾓｰﾄﾞ 0:日本語
Private FmintCapaLimit  As Integer                  ' ﾛｸﾞ空き容量ﾘﾐｯﾄ
Private FmclsOwner      As Form                     ' ｵｰﾅｰｸﾗｽへの参照
Private FmclsLog        As EventsLogClass           ' ｲﾍﾞﾝﾄﾛｸﾞｸﾗｽへの参照
Private FmenmOpeStatus  As E_SessionOperateStatus   ' 動作ｽﾃｰﾀｽ


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_TIMER_CTRLNAME   As String = "timCycle_Session"  ' ﾀｲﾏｰｺﾝﾎﾟｰﾈﾝﾄ名ﾌﾟﾘﾌｨｯｸｽ (fix_op 複数ｾｯｼｮﾝ同時使用の場合、要検討)
Private Const MDEF_DLLLOG_FILENAME  As String = "SessionDll.log"    ' ｾｯｼｮﾝDLLｲﾍﾞﾝﾄﾛｸﾞﾌｧｲﾙ名
Private Const MDEF_BINLOG_FILENAME  As String = "SessionBin.log"    ' ｾｯｼｮﾝDLLﾊﾞｲﾅﾘﾛｸﾞﾌｧｲﾙ名
Private Const MDEF_TXTLOG_FILENAME  As String = "SessionTxt.log"    ' ｾｯｼｮﾝDLLﾃｷｽﾄﾛｸﾞﾌｧｲﾙ名
Private Const MDEF_SFNAME_ABORT     As String = "s00f00_From_Eq"    ' ｱﾎﾞｰﾄﾌｧﾝｸｼｮﾝ専用のﾒｯｾｰｼﾞ
Private Const MDEF_CONFIG_FILE      As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "SessionDefine" & DEF_SEMILIB_TDF_FILEEXT

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private WithEvents mclsTimer        As Timer                        ' ﾀｲﾏｰｺﾝﾎﾟｰﾈﾝﾄの動的宣言
Attribute mclsTimer.VB_VarHelpID = -1
Private mblnInitFirst               As Boolean                      ' 起動時判定記憶
Private mlngHndlSession             As Long                         ' ｾｯｼｮﾝDLLのﾊﾝﾄﾞﾙ値
Private mintQuitQue                 As Integer                      ' 終了ｷｭｰ
Private mintProcessStep             As Integer                      ' 周回ﾌﾟﾛｾｽｽﾃｯﾌﾟ
Private mdtmBlogLastCheck           As Date                         ' ﾊﾞｲﾅﾘﾛｸﾞの最終検査日時(履歴日数管理用)
Private mdtmDlogLastCheck           As Date                         ' DLLｲﾍﾞﾝﾄﾛｸﾞの最終検査日時(履歴日数管理用)
Private mclsOpal                    As New OpalClass                ' 最適化ｸﾗｽ
Private mclsSFDMaster               As New StreamFunctionFolder     ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのﾏｽﾀｰﾘｽﾄ
Private mclsSeqMaster               As New MessageSequenceFolder    ' ｼｰｹﾝｽのﾏｽﾀｰﾘｽﾄ
Private mclsSeqStack                As New MessageSequenceFolder    ' 処理中ﾒｯｾｰｼﾞｼｰｹﾝｽｽﾀｯｸ
Private mclsEvtStack                As New SessionStackFolder       ' DLLｲﾍﾞﾝﾄｽﾀｯｸ
Private mclsLinkWdt                 As New TimeScaleClass           ' ﾘﾝｸﾁｪｯｸ間隔ﾀｲﾏｰ
Private mclsTLog                    As New UnitLogControl           ' ﾃｷｽﾄﾛｸﾞｸﾗｽ
Private mclsMsgHis                  As New UnitHisControl           ' ﾒｯｾｰｼﾞ履歴ｸﾗｽ
Private mclsQuitWdt                 As New TimeScaleClass           ' 終了ｷｭｰﾌﾟﾛｾｽWDT
Private mtypConfig                  As T_SEMI_SessionConfigType     ' ｾｯｼｮﾝｺﾝﾌｨｷﾞｭﾚｰｼｮﾝ情報
Private mclsIpCheckTime             As TimeScaleClass

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：設定や各種情報を初期化する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    Call zsubLog("SessionUnit.Clear: perform data initialization")
    
    ' DLLｲﾍﾞﾝﾄｽﾀｯｸ開放
    Call zfunEvtStack_Del(-1)
    
    ' ｼｰｹﾝｽｽﾀｯｸ開放
    Call zfunSeqStack_Del(-1)
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄ初期化
    Call mclsSFDMaster.Clear
    
    ' ｼｰｹﾝｽのﾏｽﾀｰﾘｽﾄ初期化
    Call mclsSeqMaster.Clear
    
    
    FmlngErrNum = 0
    FmstrErrMsg = ""
    FmstrErrProc = ""
    
End Sub


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DebugStop
' 機  能：ﾃﾞﾊﾞｯｸﾞ用の問答無用停止機能
' 引  数：なし
' 戻り値：なし
' 備  考：本関数はﾃﾞﾊﾞｯｸﾞの進み具合に従って削除します。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub DebugStop()

    ' debug_op そのうち消す
    
    Call Err.Clear
    On Error Resume Next
    
    Call zsubLog("SessionUnit.DebugStop: forced to stop")
    
    Call zsubCycleBrake
    
    If Not (mclsTimer Is Nothing) Then
        mclsTimer.Enabled = False
    End If
    
    On Error GoTo 0
    
    Call MsgBox("DLLは安全に停止しました。")
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecSeparate
' 機  能：ｾﾊﾟﾚｰﾄ要求を送信する
' 引  数：なし
' 戻り値：Long : 結果値  -1:失敗  0:完了
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecSeparate() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strMBC  As String
    
    
    ' ｾﾊﾟﾚｰﾄ関数の引数
    '
    '   引数のMBC識別IDはSCTHsmsMsgLibDllにてﾕｰｻﾞｰが独自ﾍｯﾀﾞを作成した場合に返されるIDを指定しますが、
    '   独自ﾍｯﾀﾞを使わない場合は長さが0の空白を指定します。
    '   (通常、強制的に不正ﾍｯﾀﾞを用意する場合などを除いて独自のﾍｯﾀﾞを使用する必要はありません)
    '
    
    ' ｾﾊﾟﾚｰﾄ関数実施後の挙動
    '
    '   ﾊﾟｯｼﾌﾞ、ｱｸﾃｨﾌﾞ いずれの場合も本関数からはすぐに戻り、
    '   本関数呼出し後は、DLLがｾﾊﾟﾚｰﾄを実施します。
    '
    '   HSMS-SSの場合ｾﾊﾟﾚｰﾄ実施後は、切断され接続手順設定に従いT5ﾀｲﾏｰが起動します。
    '   その後T5超過により再接続が行われた後はｾﾚｸﾄ確立設定に従った動作を行います。
    '   (ｾﾚｸﾄ確立が自動の場合、成功するまで繰り返しｾﾚｸﾄ確立が行われますが、
    '   HcislExecDisconnect関数呼び出しによりその挙動を止める事も可能です。)
    '
    '   通常想定しうるDLLのｲﾍﾞﾝﾄは、「ｾﾊﾟﾚｰﾄ送信完了」と「切断発生」の2つです。
    
    lngRet = -1
    
    If mlngHndlSession = 0 Then
        Call zsubLog("SessionUnit.ExecSeparate: uninitialized", True)
        GoTo ExitFunc
    End If
    
    Call zsubLog("SessionUnit.ExecSeparate:Separate delivery implementation")
    
    If Not mtypConfig.blnType Then
        ' SECS型では使えない関数
        lngRet = -2
        Call zsubLog("SessionUnit.ExecSeparate:Trying to perform separation in the SECS mode state", True)
        GoTo ExitFunc
    End If
    
    strMBC = ""
    lngAns = HcislExecSeparate(mlngHndlSession, strMBC)
    If lngAns <> DEF_HCI_RESULT_SUCCESS Then
        Call zsubLog("SessionUnit.ExecSeparate:HcislExecSeparate function error:" & pfunCnvHsmsSessionResult(lngAns), True)
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    ExecSeparate = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecSequenceAtach
' 機  能：実行ｼｰｹﾝｽへの参照を返す
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ
' 戻り値：MessageSequenceUnit : ｼｰｹﾝｽﾕﾆｯﾄへの参照
' 備  考：指定するﾊﾝﾄﾞﾙ値はCreateした時に得た値である
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecSequenceAtach(ByVal lngHandle As Long) As MessageSequenceUnit

    
    Dim pRet    As MessageSequenceUnit
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pRet = mclsSeqStack.UnitByHandle(lngHandle)
    
ExitFunc:
    On Error GoTo 0
    Set ExecSequenceAtach = pRet
Exit Function

ErrFunc:
    Set pRet = Nothing
    Call zsubLog("SessionUnit.ExecSequenceAtach: sequence stack reference error [" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecSequenceCreate
' 機  能：実行ｼｰｹﾝｽを追加する
' 引  数：String  : ｼｰｹﾝｽ名
'         Boolean : 高優先処理順位ﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  0以下の場合、ｴﾗｰ
' 備  考：戻すﾊﾝﾄﾞﾙ値はｼｽﾃﾑ唯一の値である為、そのｼｰｹﾝｽが終了するまで有効
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecSequenceCreate(ByVal strSeqName As String, Optional ByVal blnTopSet As Boolean = False) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    lngAns = zfunSeqStack_Add(strSeqName, blnTopSet)
    If lngAns <= 0 Then
        ' 追加ｴﾗｰ
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    lngRet = lngAns
    
    Call zsubLog("SessionUnit.ExecSequenceAtach: sequence stack reference error[" & strSeqName & " <" & Trim(CStr(lngRet)) & "> priority attribute: " & Trim(CStr(blnTopSet)) & " ]")
    
ExitFunc:
    On Error GoTo 0
    ExecSequenceCreate = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.ExecSequenceCreate: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description & "]", True)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecSequenceDelete
' 機  能：実行ｼｰｹﾝｽを削除する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' 備  考：指定するﾊﾝﾄﾞﾙ値はCreateした時に得た値である
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecSequenceDelete(ByVal lngHandle As Long) As Long

    Dim lngRet  As Long
    Dim lngIdx  As Long
    Dim lngAns  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    lngIdx = mclsSeqStack.HandleToIndex(lngHandle)
    If lngIdx < 0 Then
        ' 当該ﾊﾝﾄﾞﾙなし
        lngRet = -2
        GoTo ExitFunc
    End If
    
    lngAns = zfunSeqStack_Del(lngIdx)
    If lngAns <> 0 Then
        ' 削除ｴﾗｰ
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    ExecSequenceDelete = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.ExecSequenceDelete: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description & "]", True)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecDispatchS9TypeA
' 機  能：S9F1,3,5,7,11を発行する
' 引  数：Integer            : ﾌｧﾝｸｼｮﾝ番号 (1,3,5,7,11 のいずれか)
'         StreamFunctionHead : 対象となった受信ﾒｯｾｰｼﾞのﾍｯﾀﾞ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecDispatchS9TypeA(ByVal intFNum As Integer, ByRef MHEAD As StreamFunctionHead) As Long

    Dim intLp       As Integer
    Dim lngRet      As Long
    Dim lngSeq      As Long
    Dim strSeq      As String
    Dim bytHead()   As Byte
    Dim pSEQ        As MessageSequenceUnit
    Dim pStep       As MessageSequenceStep
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If mlngHndlSession = 0 Then
        Call zsubLog("SessionUnit.ExecDispatchS9TypeA: uninitialized", True)
        GoTo ExitFunc
    End If
    
    If Me.Status_LineMode < 2 Then
        ' Ins. S9Fx処理修正 ===>
        If Not (intFNum% = 1 Or intFNum% = 7) Then
        ' <===
            Call zsubLog("SessionUnit.ExecDispatchS9TypeA: OFF-LINE mode s9f" & Trim(CStr(intFNum)) & "transmission omitted")
            lngRet = 0
            GoTo ExitFunc
        ' Ins. S9Fx処理修正 ===>
        End If
        ' <===
    End If
    
    Call zsubLog("SessionUnit.ExecDispatchS9TypeA:s9f" & Trim(CStr(intFNum)) & "delivery implementation")
    
    ' S9Fxｼｰｹﾝｽ名の生成
    Select Case intFNum
        Case 1:     strSeq = DEF_SEMILIB_DISPATCH_S09F01
        Case 3:     strSeq = DEF_SEMILIB_DISPATCH_S09F03
        Case 5:     strSeq = DEF_SEMILIB_DISPATCH_S09F05
        Case 7:     strSeq = DEF_SEMILIB_DISPATCH_S09F07
        Case 11:    strSeq = DEF_SEMILIB_DISPATCH_S09F11
        Case Else
            lngRet = -2
            Call zsubLog("SessionUnit.ExecDispatchS9TypeA: the specified function number is incorrectﾝ:" & Trim(CStr(intFNum)), True)
            GoTo ExitFunc
    End Select
    
    ' 引数参照確認
    If (MHEAD Is Nothing) Then
        ' ﾍｯﾀﾞｰ参照不可
        lngRet = -3
        Call zsubLog("SessionUnit.ExecDispatchS9TypeA: can not refer to specified header", True)
        GoTo ExitFunc
    End If
    
    ' 送信用のMHEADｱｲﾃﾑﾃﾞｰﾀを引数のﾍｯﾀﾞから取得
    ReDim bytHead(0 To 9)
    For intLp = 0 To 9
        bytHead(intLp) = MHEAD.ByteData(intLp)
    Next intLp
    
    ' ｼｰｹﾝｽの登録 (優先属性で登録)
    lngSeq = Me.ExecSequenceCreate(strSeq, True)
    If lngSeq < 0 Then
        lngRet = -4
        Call zsubLog("SessionUnit.ExecDispatchS9TypeA:S9F" & Trim(CStr(intFNum)) & "can not register sequence", True)
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽの参照
    Set pSEQ = Me.ExecSequenceAtach(lngSeq)
    If (pSEQ Is Nothing) Then
        lngRet = -5
        Call zsubLog("SessionUnit.ExecDispatchS9TypeA:S9F" & Trim(CStr(intFNum)) & "sequence unavailable sequence handle <" & Trim(CStr(lngSeq)) & ">", True)
        GoTo ExitFunc
    End If
    pSEQ.prReserve = 1
    
    ' ｼｰｹﾝｽｽﾃｯﾌﾟの参照
    Set pStep = pSEQ.StepByIndex(0)
    If (pSEQ Is Nothing) Then
        lngRet = -6
        Call zsubLog("SessionUnit.ExecDispatchS9TypeA:S9F" & Trim(CStr(intFNum)) & "sequence step not allowed sequence:" & pSEQ.Name & "handle <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
        GoTo ExitFunc
    End If
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのｱｲﾃﾑを調整 (定義ﾌｧｲﾙの内容によっては不要な作業かもしれない)
    Call pStep.prSFUnit.ListItem.UnitByName(DEF_SEMILIB_ITEM_MHEAD).Resize(10)
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのｱｲﾃﾑへﾃﾞｰﾀをｾｯﾄ
    Call pStep.prSFUnit.Clear
    For intLp = 0 To 9
        pStep.prSFUnit.ListItem.UnitByName(DEF_SEMILIB_ITEM_MHEAD).Value(intLp) = bytHead(intLp)
    Next intLp
        
    ' ｼｰｹﾝｽｽﾃｯﾌﾟを初期化
    pSEQ.prStep = 0
    pSEQ.TimerSeq.Limit = (mtypConfig.lngTimerT3 * 1.2)
    
    ' ﾒｯｾｰｼﾞを送信待機状態へ (この状態のﾒｯｾｰｼﾞは やがてｼｰｹﾝｽ処理ﾙｰﾌﾟで発見され DLLへﾁｬｰｼﾞされる)
    Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendWait)
    
    ' 他ﾓｼﾞｭｰﾙへｼｰｹﾝｽﾊﾝﾄﾞﾙ値を通知
    Call zsubNotifyHandleCreate(lngSeq)
    
    If Me.Status_Error = 0 Then
        Me.Status_Error = intFNum
    End If
    
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    Erase bytHead
    ExecDispatchS9TypeA = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.ExecDispatchS9TypeA: exception[" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecDispatchS9TypeB
' 機  能：S9F9を発行する
' 引  数：Integer            : ﾌｧﾝｸｼｮﾝ番号 (現状 9のみ)
'         StreamFunctionHead : 対象となった送信ﾒｯｾｰｼﾞのﾍｯﾀﾞ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecDispatchS9TypeB(ByVal intFNum As Integer, ByRef SHEAD As StreamFunctionHead) As Long

    Dim intLp       As Integer
    Dim lngRet      As Long
    Dim lngSeq      As Long
    Dim strSeq      As String
    Dim bytHead()   As Byte
    Dim pSEQ        As MessageSequenceUnit
    Dim pStep       As MessageSequenceStep
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If mlngHndlSession = 0 Then
        Call zsubLog("SessionUnit.ExecDispatchS9TypeB: uninitialized", True)
        GoTo ExitFunc
    End If
    
    ' Del. S9F9処理修正 ===>
    'If Me.Status_LineMode < 2 Then
    '    Call zsubLog("SessionUnit.ExecDispatchS9TypeB: OFF-LINE mode s9f" & Trim(CStr(intFNum)) & "transmission omitted")
    '    lngRet = 0
    '    GoTo ExitFunc
    'End If
    ' <===
    
    Call zsubLog("SessionUnit.ExecDispatchS9TypeB: s9f" & Trim(CStr(intFNum)) & "delivery implementation")

    ' S9Fxｼｰｹﾝｽ名の生成
    Select Case intFNum
        Case 9:     strSeq = DEF_SEMILIB_DISPATCH_S09F09
        Case Else
            lngRet = -2
            Call zsubLog("SessionUnit.ExecDispatchS9TypeB: error in specified function number" & Trim(CStr(intFNum)), True)
            GoTo ExitFunc
    End Select
    
    ' 引数参照確認
    If (SHEAD Is Nothing) Then
        ' ﾍｯﾀﾞｰ参照不可
        lngRet = -3
        Call zsubLog("SessionUnit.ExecDispatchS9TypeB: can not refer to specified header", True)
        GoTo ExitFunc
    End If
    
    ' 送信用のSHEADｱｲﾃﾑﾃﾞｰﾀを引数のﾍｯﾀﾞから取得
    ReDim bytHead(0 To 9)
    For intLp = 0 To 9
        bytHead(intLp) = SHEAD.ByteData(intLp)
    Next intLp
    
    ' ｼｰｹﾝｽの登録 (優先属性で登録)
    lngSeq = Me.ExecSequenceCreate(strSeq, True)
    If lngSeq < 0 Then
        lngRet = -4
        Call zsubLog("SessionUnit.ExecDispatchS9TypeB:S9F" & Trim(CStr(intFNum)) & "sequence registration not possible", True)
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽの参照
    Set pSEQ = Me.ExecSequenceAtach(lngSeq)
    If (pSEQ Is Nothing) Then
        lngRet = -5
        Call zsubLog("SessionUnit.ExecDispatchS9TypeB:S9F" & Trim(CStr(intFNum)) & "sequence unavailable sequence handle <" & Trim(CStr(lngSeq)) & ">", True)
        GoTo ExitFunc
    End If
    pSEQ.prReserve = 1
    
    ' ｼｰｹﾝｽｽﾃｯﾌﾟの参照
    Set pStep = pSEQ.StepByIndex(0)
    If (pSEQ Is Nothing) Then
        lngRet = -6
        Call zsubLog("SessionUnit.ExecDispatchS9TypeB:S9F" & Trim(CStr(intFNum)) & "sequence step not allowed sequence:" & pSEQ.Name & "handle <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
        GoTo ExitFunc
    End If
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのｱｲﾃﾑを調整 (定義ﾌｧｲﾙの内容によっては不要な作業かもしれない)
    Call pStep.prSFUnit.ListItem.UnitByName(DEF_SEMILIB_ITEM_SHEAD).Resize(10)
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのｱｲﾃﾑへﾃﾞｰﾀをｾｯﾄ
    Call pStep.prSFUnit.Clear
    For intLp = 0 To 9
        pStep.prSFUnit.ListItem.UnitByName(DEF_SEMILIB_ITEM_SHEAD).Value(intLp) = bytHead(intLp)
    Next intLp
        
    ' ｼｰｹﾝｽｽﾃｯﾌﾟを初期化
    pSEQ.prStep = 0
    pSEQ.TimerSeq.Limit = (mtypConfig.lngTimerT3 * 1.2)
    
    ' ﾒｯｾｰｼﾞを送信待機状態へ (この状態のﾒｯｾｰｼﾞは やがてｼｰｹﾝｽ処理ﾙｰﾌﾟで発見され DLLへﾁｬｰｼﾞされる)
    Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendWait)
    
    ' 他ﾓｼﾞｭｰﾙへｼｰｹﾝｽﾊﾝﾄﾞﾙ値を通知
    Call zsubNotifyHandleCreate(lngSeq)
    
    If Me.Status_Error = 0 Then
        Me.Status_Error = intFNum
    End If
    
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    Erase bytHead
    ExecDispatchS9TypeB = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.ExecDispatchS9TypeB: exception[" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecDispatchS9TypeC
' 機  能：S9F13を発行する
' 引  数：Integer    : ﾌｧﾝｸｼｮﾝ番号 (現状 13のみ)
'         String配列 : 各ｱｲﾃﾑ (今回は <MEXP asc6> と <EDID asc4>)
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' 備  考：引数と関数構造は通信仕様により異なる為、仕様にあわせた解釈・改造が必要である
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecDispatchS9TypeC(ByVal intFNum As Integer, ByRef strItemData() As String) As Long

    Dim intLp       As Integer
    Dim lngRet      As Long
    Dim lngSeq      As Long
    Dim strSeq      As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pStep       As MessageSequenceStep
    Dim pSCOM       As New ScomClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If mlngHndlSession = 0 Then
        Call zsubLog("SessionUnit.ExecDispatchS9TypeC: uninitialized", True)
        GoTo ExitFunc
    End If
    
    ' Del. S9F13処理修正 ===> Off-LineでもS9F13を送信する
    'If Me.Status_LineMode < 2 Then
    '    Call zsubLog("SessionUnit.ExecDispatchS9TypeC: OFF-LINE mode s9f" & Trim(CStr(intFNum)) & "transmission omitted")
    '    lngRet = 0
    '    GoTo ExitFunc
    'End If
    ' <===
    
    Call zsubLog("SessionUnit.ExecDispatchS9TypeC:s9f" & Trim(CStr(intFNum)) & "delivery implementation")
    
    ' S9Fxｼｰｹﾝｽ名の生成
    Select Case intFNum
        Case 13:    strSeq = DEF_SEMILIB_DISPATCH_S09F13
        Case Else
            lngRet = -2
            Call zsubLog("SessionUnit.ExecDispatchS9TypeC: error in specified function number " & Trim(CStr(intFNum)), True)
            GoTo ExitFunc
    End Select
    
    ' 引数参照確認
    If Not mclsOpal.CheckArray(strItemData) Then
        ' ｱｲﾃﾑ参照不可
        lngRet = -3
        Call zsubLog("SessionUnit.ExecDispatchS9TypeC: can not refer to designated item", True)
        GoTo ExitFunc
    End If
    
    intLp = LBound(strItemData)
    If UBound(strItemData) <= intLp Then
        ' ｱｲﾃﾑ参照不可
        lngRet = -3
        Call zsubLog("SessionUnit.ExecDispatchS9TypeC: can not refer to designated item", True)
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽの登録 (優先属性で登録)
    lngSeq = Me.ExecSequenceCreate(strSeq, True)
    If lngSeq < 0 Then
        lngRet = -4
        Call zsubLog("SessionUnit.ExecDispatchS9TypeC:S9F" & Trim(CStr(intFNum)) & "can not register sequence", True)
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽの参照
    Set pSEQ = Me.ExecSequenceAtach(lngSeq)
    If (pSEQ Is Nothing) Then
        lngRet = -5
        Call zsubLog("SessionUnit.ExecDispatchS9TypeC:S9F" & Trim(CStr(intFNum)) & "sequence unavailable sequence handle <" & Trim(CStr(lngSeq)) & ">", True)
        GoTo ExitFunc
    End If
    pSEQ.prReserve = 1
    
    ' ｼｰｹﾝｽｽﾃｯﾌﾟの参照
    Set pStep = pSEQ.StepByIndex(0)
    If (pSEQ Is Nothing) Then
        lngRet = -6
        Call zsubLog("SessionUnit.ExecDispatchS9TypeC:S9F" & Trim(CStr(intFNum)) & "sequence step not allowed sequence:" & pSEQ.Name & "handle <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
        GoTo ExitFunc
    End If
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのｱｲﾃﾑを設定
    ' ↓ fix_op ここからﾒｯｾｰｼﾞの構造に依存するので改造が必要な仕様の場合あり
    ' ----------------------------------------------------------------------
    '                             ↓ With で直指定している為、必ずOn Error対象範囲にして例外対応を行う事
    With pStep.prSFUnit.ListItem.UnitByName("MEXP")
        .Value = pSCOM.SuperLeft(strItemData(intLp), .length, True)
    End With
    
    intLp = intLp + 1
    
    With pStep.prSFUnit.ListItem.UnitByName("EDID")
        .Value = pSCOM.SuperLeft(strItemData(intLp), .length, True)
    End With
    ' ↑ fix_op ここまで
    ' ----------------------------------------------------------------------
    
    ' ｼｰｹﾝｽｽﾃｯﾌﾟを初期化
    pSEQ.prStep = 0
    pSEQ.TimerSeq.Limit = (mtypConfig.lngTimerT3 * 1.2)
    
    ' ﾒｯｾｰｼﾞを送信待機状態へ (この状態のﾒｯｾｰｼﾞは やがてｼｰｹﾝｽ処理ﾙｰﾌﾟで発見され DLLへﾁｬｰｼﾞされる)
    Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendWait)
    
    ' 他ﾓｼﾞｭｰﾙへｼｰｹﾝｽﾊﾝﾄﾞﾙ値を通知
    Call zsubNotifyHandleCreate(lngSeq)
    
    If Me.Status_Error = 0 Then
        Me.Status_Error = intFNum
    End If
    
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    ExecDispatchS9TypeC = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.ExecDispatchS9TypeC: exception[" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc

End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status_RecvTrCount
' 出   力：受信ｵｰﾌﾟﾝﾄﾗﾝｻﾞｸｼｮﾝ数
' ===========================================================================
Public Property Get Status_RecvTrCount() As Long

    Dim lngRet  As Long
    
    lngRet = Me.GetTransactionCount(True)
    
    Status_RecvTrCount = lngRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status_SendTrCount
' 出   力：送信ｵｰﾌﾟﾝﾄﾗﾝｻﾞｸｼｮﾝ数
' ===========================================================================
Public Property Get Status_SendTrCount() As Long

    Dim lngRet  As Long
    
    lngRet = Me.GetTransactionCount(False)
    
    Status_SendTrCount = lngRet
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zfunHisMakeHead
' 機  能：履歴用のﾍｯﾀﾞ文字列を生成
' 引  数：Integer : ｽﾄﾘｰﾑ番号
'         Integer : ﾌｧﾝｸｼｮﾝ番号
' 戻り値：String : 'YY/MM/DD HH:NN:SS sXXfXX ' という文字を返す
' ---------------------------------------------------------------------------
Private Function zfunHisMakeHead(ByVal intSNum As Integer, ByVal intFNum As Integer) As String

    Dim strRet  As String
    
'    strRet = Format(Now(), "YY/MM/DD HH:NN:SS") & " "' 20240801 allen fix
    strRet = Format(Now(), "YYYY/MM/DD HH:NN:SS") & " "
    
    If intSNum < 0 Then
        strRet = strRet & "s--"
    Else
        strRet = strRet & "s" & Format(intSNum, "00")
    End If
    
    If intFNum < 0 Then
        strRet = strRet & "f-- "
    Else
        strRet = strRet & "f" & Format(intFNum, "00") & " "
    End If
    
    zfunHisMakeHead = strRet
        
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSdInterLvCheck
' 機  能：送信可否条件を確認する
' 引  数：なし
' 戻り値：Boolean : 送信可否
' ---------------------------------------------------------------------------
Private Function zfunSdInterLvCheck() As Boolean

    Dim blnRet  As Boolean
    Dim lngAns  As Long
    Dim lngLp   As Long
    Dim lngStc  As Long
    Dim pSEQ    As MessageSequenceUnit
    Dim pStep   As MessageSequenceStep
    Dim pSFD    As StreamFunctionUnit
    
    
    blnRet = False

    lngStc = 0
    lngLp = 0
    Do While (lngLp < mclsSeqStack.Count)
    
        ' ｼｰｹﾝｽの参照
        Set pSEQ = mclsSeqStack.UnitByIndex(lngLp)
        If Not (pSEQ Is Nothing) Then
    
            ' ｽﾃｯﾌﾟ参照
            Set pStep = pSEQ.StepByIndex(pSEQ.prStep)
            If Not (pStep Is Nothing) Then
    
                ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ参照
                Set pSFD = pStep.prSFUnit   ' ←は As New ﾒﾝﾊﾞなので必ず参照できる
                If Not (pSFD Is Nothing) Then
                
                    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ状態ごとの処理
                    Select Case pSFD.Status
                        Case E_SFStatus.est_SendExec:   lngStc = lngStc + 1
                        Case E_SFStatus.est_WaitReply:  lngStc = lngStc + 1
                        Case Else
                            'case E_SFStatus.est_Void
                            'case E_SFStatus.est_Ready
                            'case E_SFStatus.est_SendWait
                            'case E_SFStatus.est_RecvWait            '  受信待機中(ﾌﾟﾗｲﾏﾘの受信待ち)
                            'case E_SFStatus.est_Complete            '  送受信正常終了 (ﾄﾗﾝｻﾞｸｼｮﾝが完結した)
                            'case E_SFStatus.est_SendAbort           '  送信失敗(DLLにﾁｬｰｼﾞした後、何らかの失敗があり、送信完了を保障できない状態)
                            'case E_SFStatus.est_ReplyTimeOut        '  返信T3切れ (送信は完了しているが必要な応答が得られなかった場合)
                            'case E_SFStatus.est_RecvAbort           '  受信不正 (1次ﾒｯｾｰｼﾞを受けた場合、或いは応答を受けた場合に不正だった)
                            'case E_SFStatus.est_RecvTimeOut         '  T9異常
                            'case E_SFStatus.est_TransactionFail     '  異常終了 (ﾄﾗﾝｻﾞｸｼｮﾝは失敗終了した)
                    End Select
                End If
                Set pSFD = Nothing
            End If
            Set pStep = Nothing
        End If
        Set pSEQ = Nothing
        
        lngLp = lngLp + 1
    Loop
    
    lngAns = lngStc + Me.Status_SendTrCount

    If Not mtypConfig.blnSdInterLv Then
        ' ｲﾝﾀｰﾘｰﾌﾞ有効時 (新たにｵｰﾌﾟﾝできるﾄﾗﾝｻﾞｸｼｮﾝは制限設定値により制限される)
        
        If 0 < mtypConfig.intOpenTr Then
            If lngAns <= CLng(mtypConfig.intOpenTr) Then
                blnRet = True   ' ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数が許可以内なので OK
            Else
                blnRet = False  ' ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数が制限に達している為 NG
            End If
        Else
            blnRet = True   ' ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数の制限が無いので OK
        End If
    
    Else
        ' ｲﾝﾀｰﾘｰﾌﾞ無効時 (新たにｵｰﾌﾟﾝできるﾄﾗﾝｻﾞｸｼｮﾝは常に１個に制限される)
        If lngAns < 1 Then
            blnRet = True   ' ｵｰﾌﾟﾝ中のﾄﾗﾝｻﾞｸｼｮﾝが存在しない為 OK
        Else
            blnRet = False  ' ｵｰﾌﾟﾝ中のﾄﾗﾝｻﾞｸｼｮﾝがある為 NG
        End If
    End If
    
    Set pSFD = Nothing
    Set pStep = Nothing
    Set pSEQ = Nothing

    zfunSdInterLvCheck = blnRet
    
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSeqStack_Add
' 機  能：ｼｰｹﾝｽのｽﾀｯｸを追加する
' 引  数：String  : ｼｰｹﾝｽ定義名
'         Boolean : 優先ﾌﾗｸﾞ
' 戻　値：Long : 0以下:ｴﾗｰ 1～:ｼｰｹﾝｽﾊﾝﾄﾞﾙ
' ---------------------------------------------------------------------------
Private Function zfunSeqStack_Add(ByVal strName As String, ByVal blnTop As Boolean) As Long

    Dim lngRet      As Long
    Dim lngVal      As Long
    Dim strAlias    As String
    Dim pSrc        As MessageSequenceUnit
    Dim pDest       As New MessageSequenceUnit
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    Set pSrc = mclsSeqMaster.UnitByName(strName)
    
    If (pSrc Is Nothing) Then
        ' 指定名のｼｰｹﾝｽは存在しない
        lngRet = -2
        GoTo ExitFunc
    End If
    
    lngVal = SEMILIB_GetSerialID
    
    strAlias = pSrc.Name & "_" & Trim(CStr(lngVal))
    
    Call pDest.Copy(pSrc, strAlias)
    Call pDest.Clear
    
    pDest.prHandle = lngVal     ' ﾊﾝﾄﾞﾙ
    pDest.TimerSeq.Limit = mtypConfig.lngTimerSeq
        
    Call mclsSeqStack.AllocateCopy(pDest, blnTop)
    
    lngRet = lngVal
    
ExitFunc:
    On Error GoTo 0
    Set pSrc = Nothing
    zfunSeqStack_Add = lngRet
Exit Function

ErrFunc:
    lngRet = -1
    Call zsubLog("SessionUnit.zsubSeqStack_Add: sequence stack addition error [" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc
    
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSeqStack_Del
' 機  能：ｼｰｹﾝｽのｽﾀｯｸを開放する
' 引  数：Long : 対象ｲﾝﾃﾞｯｸｽ -1:全て n:個別
' 戻　値：Long : 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSeqStack_Del(ByVal lngIndex As Long) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngAns  As Long
    Dim lngHndl As Long
    Dim pSEQ    As MessageSequenceUnit
    Dim pStep   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    ' 当該ｼｰｹﾝｽの残存ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙを開放する (というか、通常はここでしか開放処理はしない)
    Set pSEQ = mclsSeqStack.UnitByIndex(lngIndex)
    If Not (pSEQ Is Nothing) Then
        
        With pSEQ
        
            ' ｼｰｹﾝｽ中の全ｽﾃｯﾌﾟ対象
            Do While (lngLp < .Count)
                
                ' 各ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ対象
                Set pStep = .StepByIndex(lngLp)
                If Not (pStep Is Nothing) Then
                    
                    With pStep
                        
                        ' ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙ参照
                        lngHndl = .prSFUnit.MsgHandle
                        If lngHndl <> 0 Then
                        
                            ' ﾊﾝﾄﾞﾙ開放
                            lngAns = HmiDeleteMessage(lngHndl)
                            If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                                ' 失敗時はﾛｸﾞだけ取っておく
                                Call zsubLog("SessionUnit.zfunSeqStack_Del: message handle release warning : " & .prSFUnit.Name & " '" & pfunCnvHsmsMessageResult(lngAns) & "'", True)
                            End If
                        End If
                    End With
                    
                End If
                Set pStep = Nothing
                lngLp = lngLp + 1
            Loop
            
        End With
        
    End If
    Set pSEQ = Nothing
    
    Call mclsSeqStack.ReleaseByIndex(lngIndex)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunSeqStack_Del = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.zfunSeqStack_Del: sequence stack deletion error [" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetSFDMaster
' 機  能：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾌｫﾙﾀﾞからﾏｽﾀｰﾘｽﾄをｺﾋﾟｰ受けする
' 引  数：StreamFunctionFolder : ｼｽﾃﾑ全体で唯一の完成済みSFﾌｫﾙﾀﾞへの参照
' 戻り値：Long : 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetSFDMaster(ByRef pSFList As StreamFunctionFolder) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc

    lngRet = -1
    
    Call zsubLog("SessionUnit.SetSFDMaster: execution of underwriting of stream function master list")
    
    If 0 < mclsSFDMaster.Count Then
        ' 既に所持
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｺﾋﾟｰ実施 (ｴﾗｰ判定はﾏｽﾀｰﾘｽﾄ任せ)
    Call mclsSFDMaster.Copy(pSFList)
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄ反映
    lngLp = 0
    Do While (lngLp < mclsSFDMaster.Count)
        If Not mtypConfig.blnType Then
            mclsSFDMaster.UnitByIndex(lngLp).MediaType = False
        Else
            mclsSFDMaster.UnitByIndex(lngLp).MediaType = True
        End If
        lngLp = lngLp + 1
    Loop
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    SetSFDMaster = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.SetSFDMaster exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description & "]", True)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetSEQMaster
' 機  能：ｼｰｹﾝｽﾌｫﾙﾀﾞからﾏｽﾀｰﾘｽﾄをｺﾋﾟｰ受けする
' 引  数：MessageSequenceFolder : ｼｽﾃﾑ全体で唯一の完成済みｼｰｹﾝｽﾌｫﾙﾀﾞへの参照
' 戻り値：Long : 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetSEQMaster(ByRef pSeqList As MessageSequenceFolder) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc

    lngRet = -1
    
    Call zsubLog("SessionUnit.SetSEQMaster: performing underwriting of sequence master list")
    
    If 0 < mclsSeqMaster.Count Then
        ' 既に所持
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｺﾋﾟｰ実施 (ｴﾗｰ判定はﾏｽﾀｰﾘｽﾄ任せ)
    Call mclsSeqMaster.Copy(pSeqList)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    SetSEQMaster = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.SetSEQMaster: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description & "]", True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEvtStack_Add
' 機  能：ｾｯｼｮﾝDLLｲﾍﾞﾝﾄのｽﾀｯｸを追加する
' 引  数：Long   : ｲﾍﾞﾝﾄｺｰﾄﾞ (ｵﾌﾟｼｮﾝ、既定では省略される)
'         String : MBC識別ID (ｵﾌﾟｼｮﾝ、既定では省略される)
' 戻　値：Long : 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunEvtStack_Add(Optional ByVal lngEvcd As Long = 0, Optional ByVal strMbcId As String = "") As Long

    Dim lngAns  As Long
    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    lngAns = mclsEvtStack.UnitAdd(lngEvcd, strMbcId)
    If lngAns < 0 Then
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunEvtStack_Add = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.zfunEvtStack_Add: event stack addition error [" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zsubCycleBrake
' 機  能：ｾｯｼｮﾝ管理のｻｲｸﾙを完全停止させる
' 引  数：なし
' 戻　値：なし
' ---------------------------------------------------------------------------
Private Sub zsubCycleBrake()

    Dim lngAns  As Long
    
    
    ' DLLｲﾍﾞﾝﾄｽﾀｯｸ開放
    Call zfunEvtStack_Del(-1)
    
    ' ｼｰｹﾝｽｽﾀｯｸ開放
    Call zfunSeqStack_Del(-1)
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのﾏｽﾀｰﾘｽﾄ開放
    Call mclsSFDMaster.ReleaseByIndex(-1)
    
    ' ｼｰｹﾝｽのﾏｽﾀｰﾘｽﾄ開放
    Call mclsSeqMaster.ReleaseByIndex(-1)
    
    ' ﾃｷｽﾄﾛｸﾞ停止
    Call mclsTLog.LogTerminate
    
    ' 履歴停止
    Call mclsMsgHis.Terminate
    
    ' ﾒｯｾｰｼﾞDLL停止
    Call SEMILIB_DllSystemStop
    
    ' ｾｯｼｮﾝDLL停止
    If mlngHndlSession <> 0 Then
        If Not mtypConfig.blnType Then
            lngAns = SciSessionLibraryEnd(mlngHndlSession)
            If lngAns <> DEF_SCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.zsubCycleBrake: warning at session release [" & pfunCnvSecsSessionResult(lngAns) & "]", True)
            End If
        Else
            lngAns = HciSessionLibraryEnd(mlngHndlSession)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.zsubCycleBrake: warning at session release [" & pfunCnvHsmsSessionResult(lngAns) & "]", True)
            End If
        End If
    End If
    
    ' 設定情報開放
    Call SEMILIB_SessionConfigClear(mtypConfig)

    FmintCapaLimit = 0
    FmenmOpeStatus = E_SessionOperateStatus.esm_Void
    
    Status_LineMode = 0
    
    mlngHndlSession = 0
    mblnInitFirst = False
        
    mdtmBlogLastCheck = CDate(0)
    mdtmDlogLastCheck = CDate(0)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtRecvNG
' 機  能：受信動作は完結したが、ﾍｯﾀﾞやﾒｯｾｰｼﾞが信頼できない状態の処理
' 引  数：long    : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
'         Integer : 状態  0:ﾍｯﾀﾞ不正 1:ﾚﾝｸﾞｽ不正 2:ﾁｪｯｸｻﾑｴﾗｰ 3:HSMS不正制御ﾒｯｾｰｼﾞ
' ---------------------------------------------------------------------------
Private Sub zsubEvtRecvNG(ByVal lngStackPos As Long, ByVal intState As Integer)

    Dim strMbcId    As String
    Dim strState    As String
    Dim strLine     As String


    ' ﾌﾗｸﾞ処理
    mclsEvtStack.Unit(lngStackPos).prComplete = True
    
    ' MBC識別IDの取り出し
    strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
    
    ' 状態名生成
    Select Case intState
        Case 0:     strState = "Receive header NG"
        Case 1:     strState = "Receive length NG"
        Case 2:     strState = "Receive checksum NG"
        Case 3:     strState = "Receive reserve S-type"
    End Select
        
    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", strState, , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvNG: can not save history", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvIllegal)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 907
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtRecvDLN
' 機  能：処理可能長以上のﾃﾞｰﾀ受信
' 引  数：Long : DLLｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubEvtRecvDLN(ByVal lngStackPos As Long)

    Dim lngAns      As Long
    Dim strMbcId    As String
    Dim strLine     As String
    Dim pHead       As New StreamFunctionHead

    
    ' ﾌﾗｸﾞ処理
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' MBC識別IDの取り出し
    strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
    
    ' 受信ﾒｯｾｰｼﾞﾍｯﾀﾞを取得
    If mtypConfig.blnType Then
        Call pHead.SetHsmsMode
    Else
        Call pHead.SetSecsMode
    End If
    lngAns = pHead.MbcGet(mlngHndlSession, strMbcId)
    If lngAns <> 0 Then
        ' 送信ﾍｯﾀﾞが取得できない不明なｴﾗｰ(代替処理はできない為、継続不可)
        Call zsubLog("SessionUnit.zsubEvtRecvDLN: MBC target Message header unknown MBCID:" & strMbcId, True)
        GoTo ExitFunc
    End If
        
    ' この時点で履歴生成
    strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
    strLine = strLine & "Receive data too long"
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvDLN: message history can not be saved [" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvDLN)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    ' S9F11の発行
    lngAns = ExecDispatchS9TypeA(11, pHead)
    If lngAns <> 0 Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvDLN: S9F11 can not be generated [" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
    End If
    
    Me.Status_Error = 911
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtSendComp
' 機  能：送信完了一括処理
' 引  数：Long : DLLｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ番号
'         Integer : 送信状態 0:正常 1:異常(おそらく相手側に通知は完了) 2:異常(通知できてない可能性)
'                            3:試行回数超過(SECSの)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubEvtSendComp(ByVal lngStackPos As Long, Optional ByVal intState As Integer = 0)

    Dim lngAns      As Long
    Dim strMbcId    As String
    Dim strLine     As String
    Dim strDlm      As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pStep       As MessageSequenceStep
    Dim pSFD        As StreamFunctionUnit
    Dim pHead       As New StreamFunctionHead

    
    ' ﾌﾗｸﾞ処理 fix_op 本関数での処理を正常に終了した時にﾌﾗｸﾞをTrueへ設定する方式も検討の余地あり
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' MBC識別IDの取り出し
    strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
    
    ' 送信ﾍｯﾀﾞを取得
    If mtypConfig.blnType Then
        Call pHead.SetHsmsMode
    Else
        Call pHead.SetSecsMode
    End If
    lngAns = pHead.MbcGet(mlngHndlSession, strMbcId)
    If lngAns <> 0 Then
        ' 送信ﾍｯﾀﾞが取得できない不明なｴﾗｰ(でも継続は可能)
        Call zsubLog("SessionUnit.zsubEvtSendComp: MBC target message header unknown MBCID: " & strMbcId, True)
    End If
    
    ' MBC識別IDにて当該ｼｰｹﾝｽをｻｰﾁ
    Set pSEQ = mclsSeqStack.UnitByMbcId(strMbcId)
    If (pSEQ Is Nothing) Then
        ' 対象ｼｰｹﾝｽが見つからない不明なｴﾗｰ
        ' Ins. SxF0処理修正 ===>
        ' SxF0送信完了時にs00f00のデータをクリアしておく
        Set pSFD = mclsSFDMaster.UnitByName(MDEF_SFNAME_ABORT)
        With pSFD.Head
            .BitWait = False
            .SessionID = 0
            .StreamNum = 0
            .FunctionNum = 0
            .SystemByte = 0
        End With
        ' <===
        Call zsubLog("SessionUnit.zsubEvtSendComp: MBC target sequence unknown MBCID: " & strMbcId, True)
        GoTo ExitFunc
    End If
    
    ' 当該ｼｰｹﾝｽ中のｽﾃｯﾌﾟをｻｰﾁ
    Set pStep = pSEQ.StepByMbc(strMbcId)
    If (pStep Is Nothing) Then
        ' 対象ｽﾃｯﾌﾟが見つからない不明なｴﾗｰ
        Call zsubLog("SessionUnit.zsubEvtSendComp: target step unknown MBCID:" & strMbcId & "sequence:" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
        GoTo ExitFunc
    End If
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの参照
    Set pSFD = pStep.prSFUnit   ' ←は As New ﾒﾝﾊﾞなので必ず参照できる
    
    ' ｽﾃｰﾀｽの確認
    If pSFD.Status <> E_SFStatus.est_SendExec Then
        ' fix_op 厳密な状態ﾁｪｯｸが不要なら以下を無効化する
        Call zsubLog("SessionUnit.zsubEvtSendComp: target SFD state mismatch MBCID: " & strMbcId & "sequence: " & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & "> SFD:" & pSFD.Name, True)
        GoTo ExitFunc
    End If
        
    ' OFF-LINE特定処理  (0:OffLine 1:Attempnt 2:OnLineLocal 6:OnLineRemote)
    If Status_LineMode = 0 Then
        If (pHead.StreamNum = 1 And pHead.FunctionNum = 13) Or (pHead.StreamNum = 1 And pHead.FunctionNum = 14) Then
            'S1F13,S1F14は送信可能
            
        ElseIf (pHead.StreamNum = 1 And pHead.FunctionNum = 1) Or (pHead.StreamNum = 1 And pHead.FunctionNum = 2) Then
            'S1F1,S1F2は送信可能

        ElseIf (pHead.StreamNum = 1 And pHead.FunctionNum = 18) Then
            'S1F18は送信可能
        Else
            Call zsubLog("SessionUnit.zsubEvtSendComp: Transmission in OFF-LINE state: " & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)))
            Call pSFD.StatusSet(E_SFStatus.est_SendAbort)
            If intState = 2 Then
                ' ｲﾍﾞﾝﾄ通知
                Call zsubNotifyEvent(E_SessionEventKindStatus.seks_SendAbort)
            ElseIf intState = 3 Then
                ' ｲﾍﾞﾝﾄ通知
                Call zsubNotifyEvent(E_SessionEventKindStatus.seks_SendRtyOver)
            End If
            GoTo ExitFunc
        End If
    End If
    
    ' ｽﾃｰﾀｽの遷移
    If intState = 0 Then
        If pSFD.Head.BitWait Then
            ' 応答あり
            Call pSFD.StatusSet(E_SFStatus.est_WaitReply)
            pSFD.ReplyTimer.Limit = (mtypConfig.lngTimerT3 * 1.2)   ' DLLのｲﾍﾞﾝﾄを紛失した場合の非常用のﾀｲﾏｰなので2割長くしてある
            Call pSFD.ReplyTimer.Reset
        Else
            ' 応答なし
            Call pSFD.StatusSet(E_SFStatus.est_Complete)
        End If
    Else
        Call pSFD.StatusSet(E_SFStatus.est_SendAbort)
        If intState = 2 Then
            ' ｲﾍﾞﾝﾄ通知
            Call zsubNotifyEvent(E_SessionEventKindStatus.seks_SendAbort)
        ElseIf intState = 3 Then
            ' ｲﾍﾞﾝﾄ通知
            Call zsubNotifyEvent(E_SessionEventKindStatus.seks_SendRtyOver)
        End If
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyHandleUpdate(pSEQ.prHandle)

' fix_op 以下のﾃｷｽﾄ生成は、ここでもできる事だが、zsubExecSendの段階で構築可能な為 そこで実施している。
'        その差は、ここ:送信後  zsubExecSend:送信前  という事である。
'
'    ' ﾛｸﾞ用ﾃｷｽﾄ生成
'    lngAns = pSFD.ExecMakeText
'    If lngAns <> 0 Then
'        ' 生成失敗時はﾛｸﾞ取って脱出
'        Call zsubLog("SessionUnit.zsubEvtSendComp: message text can not be generated [" & Trim(CStr(lngAns)) & "] SFD:" & pSFD.Name, True)
'        GoTo ExitFunc
'    End If

    ' ﾃｷｽﾄﾛｸﾞ保存
    If Not mclsTLog.LogPutEx(pSFD.ListText) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtSendComp: message text can not be generated [" & Trim(CStr(lngAns)) & "] SFD:" & pSFD.Name, True)
        GoTo ExitFunc
    End If
    
    ' 履歴ﾍｯﾀﾞｰ作成
    strLine = zfunHisMakeHead(pSFD.Head.StreamNum, pSFD.Head.FunctionNum)
    Select Case intState
        Case 0:     strLine = strLine & "SEND"
        Case 1:     strLine = strLine & "SEND ALERT"
        Case 2:     strLine = strLine & "SEND ERROR"
        Case Else:  strLine = strLine & "SEND OTHER"
    End Select
    
    ' 履歴生成
    strDlm = pSFD.ListText.Delimiter
    pSFD.ListText.Delimiter = DEF_SEMILIB_HIST_FILE_DELIMIT
    strLine = strLine & "," & pSFD.ListText.CommaText
    pSFD.ListText.Delimiter = strDlm
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtSendComp: message history can not be saved [" & Trim(CStr(lngAns)) & "] SFD:" & pSFD.Name, True)
    End If
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
ExitFunc:
    Set pSFD = Nothing
    Set pStep = Nothing
    Set pSEQ = Nothing
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtT1Over
' 機  能：受信中のT1切れの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtT1Over(ByVal lngStackPos As Long)

    Dim strLine As String


    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "T1 Timeout", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtT1Over: message history can not be saved [", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvT1Over)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 1
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtT3Over
' 機  能：受信待ちT3切れの処理
' 引  数：Long               : DLLｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ番号
'         StreamFunctionUnit : T3の対象ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを強制指定する場合のｵﾌﾟｼｮﾝ引数
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubEvtT3Over(ByVal lngStackPos As Long, Optional ByRef pForceSFUnit As StreamFunctionUnit)

    Dim lngAns      As Long
    Dim strMbcId    As String
    Dim strLine     As String
    Dim strDlm      As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pStep       As MessageSequenceStep
    Dim pSFD        As StreamFunctionUnit
    Dim pHead       As New StreamFunctionHead

    
    If (pForceSFUnit Is Nothing) Then
    
        ' ﾌﾗｸﾞ処理
        mclsEvtStack.Unit(lngStackPos).prComplete = True
    
        ' MBC識別IDの取り出し
        strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
        
        ' MBC識別IDにて当該ｼｰｹﾝｽをｻｰﾁ
        Set pSEQ = mclsSeqStack.UnitByMbcId(strMbcId)
        If (pSEQ Is Nothing) Then
            ' 対象ｼｰｹﾝｽが見つからない不明なｴﾗｰ
            Call zsubLog("SessionUnit.zsubEvtT3Over: MBC target sequence unknown MBCID: " & strMbcId, True)
            GoTo ExitFunc
        End If
        
        ' 当該ｼｰｹﾝｽ中のｽﾃｯﾌﾟをｻｰﾁ
        Set pStep = pSEQ.StepByMbc(strMbcId)
        If (pStep Is Nothing) Then
            ' 対象ｽﾃｯﾌﾟが見つからない不明なｴﾗｰ
            Call zsubLog("SessionUnit.zsubEvtT3Over: target step unknown MBCID:" & strMbcId & "sequence: " & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
            GoTo ExitFunc
        End If
    
        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの参照
        Set pSFD = pStep.prSFUnit   ' ←は As New ﾒﾝﾊﾞなので必ず参照できる
    
        ' この時点で履歴生成
        strLine = zfunHisMakeHead(pSFD.Head.StreamNum, pSFD.Head.FunctionNum)
        strLine = strLine & "Reply time out"
        If Not mclsMsgHis.HisPut(strLine) Then
            ' 失敗時はﾛｸﾞのみ取っておく
            Call zsubLog("SessionUnit.zsubEvtT3Over: message history can not be saved MBCID:" & strMbcId, True)
        End If
        
        ' 表示ｲﾍﾞﾝﾄ通知
        Call zsubNotifyMsgMon(strLine)
        
    Else
        If lngStackPos <> 0 Then
            ' 強制指定ﾓｰﾄﾞのｽﾀｯｸｲﾝﾃﾞｯｸｽが0以外の場合はそれをｼｰｹﾝｽのﾊﾝﾄﾞﾙとした扱いとなる
            Set pSEQ = mclsSeqStack.UnitByHandle(lngStackPos)
        Else
            Set pSEQ = Nothing
        End If
    
        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの参照
        Set pSFD = pForceSFUnit
        If (pSFD Is Nothing) Then
            ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝが参照できない不明なｴﾗｰ
            Call zsubLog("SessionUnit.zsubEvtT3Over: target SFD unknown", True)
            GoTo ExitFunc
        End If
    
        ' この時点で履歴生成
        strLine = zfunHisMakeHead(pSFD.Head.StreamNum, pSFD.Head.FunctionNum)
        strLine = strLine & "Reply time out"
        If Not mclsMsgHis.HisPut(strLine) Then
            ' 失敗時はﾛｸﾞのみ取っておく
            Call zsubLog("SessionUnit.zsubEvtT3Over: message history can not be saved SFD:" & pSFD.Name, True)
        End If
        
        ' 表示ｲﾍﾞﾝﾄ通知
        Call zsubNotifyMsgMon(strLine)
        
    End If
    
    ' ｽﾃｰﾀｽの確認
    If pSFD.Status <> E_SFStatus.est_WaitReply Then
        ' fix_op 厳密な状態ﾁｪｯｸが不要なら以下を無効化する
        Call zsubLog("SessionUnit.zsubEvtT3Over: target SFD state mismatch SFD: " & pSFD.Name & "state value: " & Trim(CStr(CLng(pSFD.Status))), True)
    End If
        
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvT3Over)
    
    ' ｽﾃｰﾀｽの遷移 (このｽﾃｰﾀｽに遷移させる事でS9F9のﾄﾘｶﾞｰとなる)
    Call pSFD.StatusSet(E_SFStatus.est_ReplyTimeOut)
    
    ' 進行中のｼｰｹﾝｽがあれば通知
    If Not (pSEQ Is Nothing) Then
        Call zsubNotifyHandleUpdate(pSEQ.prHandle)
    End If
    
    ' S9F9の発行
    lngAns = ExecDispatchS9TypeB(9, pSFD.Head)
    If lngAns <> 0 Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtT3Over: S9F9 can not be generated [" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pSFD.Head.StreamNum)) & "f" & Trim(CStr(pSFD.Head.FunctionNum)), True)
    End If
    
    Me.Status_Error = 909
    
ExitFunc:
    Set pSFD = Nothing
    Set pStep = Nothing
    Set pSEQ = Nothing
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtT4Over
' 機  能：受信中のT4切れの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtT4Over(ByVal lngStackPos As Long)

    Dim strLine As String


    ' ﾌﾗｸﾞ確認はしない (この後、RecvCompの失敗版で処理しているから)
    ' mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "T4 Timeout", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtT4Over: history can not be saved", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvT4Over)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 4
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtT5Over
' 機  能：T5切れの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtT5Over(ByVal lngStackPos As Long)

    Dim strLine As String


    ' ﾌﾗｸﾞ確認はしない
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "T5 Timeout", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtT5Over: history can not be saved", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_T5Over)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 5
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtT2Over
' 機  能：受信中のT2切れの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtT2Over(ByVal lngStackPos As Long)

    Dim strLine As String


    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "T2 Timeout", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtT2Over: history can not be saved", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvT2Over)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 2
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtT6Over
' 機  能：T6時間切れの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtT6Over(ByVal lngStackPos As Long)

    Dim strLine As String


    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "T6 timeout", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtT6Over: history can not be saved", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvT6Over)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 6
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtT7Over
' 機  能：T7時間切れの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtT7Over(ByVal lngStackPos As Long)

    Dim strLine As String


    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "T7 timeout", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtT7Over: history can not be saved", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvT7Over)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 7
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtT8Over
' 機  能：T8時間切れの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtT8Over(ByVal lngStackPos As Long)

    Dim strLine As String


    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "T8 timeout", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtT8Over: history can not be saved", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvT8Over)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 8
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubExecSend
' 機  能：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ型を構築し、DLLへﾁｬｰｼﾞする
' 引  数：MessageSequenceStep : 対象ｼｰｹﾝｽｽﾃｯﾌﾟ
'         Long                : 強制ｼｽﾃﾑﾊﾞｲﾄ指定
' 戻り値：なし (結果は引数の対照ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾕﾆｯﾄのﾌﾟﾛﾊﾟﾃｨが記憶する)
' 備  考：本関数実行後、ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙが増加する為、対象ﾕﾆｯﾄの削除時にﾊﾝﾄﾞﾙ開放が必要となる
' ---------------------------------------------------------------------------
Private Sub zsubExecSend(ByRef pStep As MessageSequenceStep, Optional ByVal lngForceSysByte As Long = 0)

    Dim lngAns  As Long
    Dim lngVal  As Long
    Dim lngLen  As Long
    Dim strMBC  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    
    ' ｼｽﾃﾑﾊﾞｲﾄの引継ぎ
    If lngForceSysByte = 0 Then
    
        ' 自動生成式
        If mtypConfig.blnType Then
            lngAns = HcislGetNextSystemByte(mlngHndlSession, lngVal)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.zsubExecSend:HcislGetNextSystemByte function error'" & pfunCnvHsmsSessionResult(lngAns) & "'", True)
                lngVal = 0
            End If
        Else
            lngAns = ScislGetNextSystemByte(mlngHndlSession, lngVal)
            If lngAns <> DEF_SCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.zsubExecSend:ScislGetNextSystemByte function error'" & pfunCnvSecsSessionResult(lngAns) & "'", True)
                lngVal = 0
            End If
        End If
    Else
    
        ' 指定値
        lngVal = lngForceSysByte
    End If
    
    pStep.prSFUnit.MediaType = mtypConfig.blnType
    pStep.prSFUnit.Head.SystemByte = lngVal
    pStep.prSFUnit.Head.SessionID = mtypConfig.intSessionID
    
    ' ﾒｯｾｰｼﾞ構築
    lngAns = pStep.prSFUnit.ExecBuild
    If lngAns <> 0 Then
        Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendAbort)
        Call zsubLog("SessionUnit.zsubExecSend: message build error [" & Trim(CStr(lngAns)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' MBC生成
    strMBC = Space(20)
    lngAns = HmiBuildMessage(pStep.prSFUnit.MsgHandle, strMBC, Len(strMBC))
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendAbort)
        Call zsubLog("SessionUnit.zsubExecSend: hmiBuildMessage function error'" & pfunCnvHsmsMessageResult(lngAns) & "'", True)
        GoTo ExitFunc
    End If
    
    ' ﾛｸﾞ用ﾃｷｽﾄ生成
    lngAns = pStep.prSFUnit.ExecMakeText
    If lngAns <> 0 Then
        ' 生成失敗時はﾛｸﾞを取っておく(処理は続行)
        Call zsubLog("SessionUnit.zsubExecSend: message text can not be generated [" & Trim(CStr(lngAns)) & "] SFD:" & pStep.prSFUnit.Name, True)
    End If
    
    ' 送信ｾｯﾄ
    If mtypConfig.blnType Then
        lngAns = HcislExecSecsSend(mlngHndlSession, strMBC)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendAbort)
            Call zsubLog("SessionUnit.zsubExecSend: HcislExecSecsSend function error'" & pfunCnvHsmsSessionResult(lngAns) & "'", True)
            GoTo ExitFunc
        End If
    Else
        lngAns = ScislExecSecsSend(mlngHndlSession, strMBC)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendAbort)
            Call zsubLog("SessionUnit.zsubExecSend:ScislExecSecsSend function error" & pfunCnvSecsSessionResult(lngAns) & "'", True)
            GoTo ExitFunc
        End If
    End If
    
    ' MBCIDの成型
    lngLen = InStr(1, strMBC, Chr(0), vbTextCompare)
    If 1 < lngLen Then
        strMBC = Left(strMBC, (lngLen - 1))
    End If

    pStep.prMbcID = strMBC
    
    ' HMIのMBCﾒﾓﾘ開放
    lngAns = HmiCloseMbc(strMBC)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        Call zsubLog("SessionUnit.zsubExecSend:HmiCloseMbc function error" & pfunCnvHsmsMessageResult(lngAns) & "'", True)
        ' 但し、開放できなくても送信そのものは実施される
    End If
    
    ' ﾒｯｾｰｼﾞのｽﾃｰﾀｽを送信中へ
    Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendExec)
    
ExitFunc:
    On Error GoTo 0
Exit Sub

ErrFunc:
    Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendAbort)
    Call zsubLog("SessionUnit.zsubExecSend: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description & "]", True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogCheckLimit
' 機  能：ﾛｸﾞのﾘﾐｯﾄ処理を行う
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubLogCheckLimit()

    Dim lngAns  As Long
    
    
    ' ※ 本関数はﾒｲﾝﾀｲﾏｰにより約1分に一度の頻度で自己呼び出しする
    
    
    ' ﾃｷｽﾄﾛｸﾞ(←は書込みから削除までの一連の処理をUnitLogｸﾗｽに実装している)
    If mtypConfig.typTxtLog.blnSw Then
        ' ①使用量、②残容量 の順にﾁｪｯｸして削除
        ' 日数制限は新たな書き込みの際にUnitLogｸﾗｽで検証している
        Call mclsTLog.CheckLimit
    End If
    
    ' 履歴(←は書込みから削除までの一連の処理をUnitHisｸﾗｽに実装している)
    If mtypConfig.blnHistorySw Then
        ' ①使用量、②残容量 の順にﾁｪｯｸして削除
        ' 日数制限は新たな書き込みの際にUnitHisｸﾗｽで検証している
        Call mclsMsgHis.CheckLimit
    End If
    
    
    ' ﾊﾞｲﾅﾘﾛｸﾞ(←は書込みがDLLだがDLLには日毎管理が無い為、削除は本ﾓｼﾞｭｰﾙで実施。その為 他のﾛｸﾞに比べて変則的)
    If mtypConfig.typBinLog.blnSw Then
        
        ' 日毎管理(の内部で履歴日数ﾁｪｯｸを実施)
        If 0 < DateDiff("d", mdtmBlogLastCheck, Now()) Then
            Call zsubLog("SessionUnit.zsubLogCheckLimit: daily folder update time for binary log")
            lngAns = zfunBLogInit
            If lngAns <> 0 Then
                Call zsubLog("SessionUnit.zsubLogCheckLimit: binary log invalidated")
            End If
            mdtmBlogLastCheck = Now()
        End If
        
        ' 使用量ﾁｪｯｸ
        Call zsubBlogCapaLimit
        
        ' 残容量ﾁｪｯｸ
        Call zsubBlogFreeLimit
    End If
    
    
    ' DLLｲﾍﾞﾝﾄﾛｸﾞ(←は書込みがDLLだがDLLには日毎管理が無い為、削除は本ﾓｼﾞｭｰﾙで実施。その為 他のﾛｸﾞに比べて変則的)
    If mtypConfig.typDllLog.blnSw Then
        
        ' 日毎管理(の内部で履歴日数ﾁｪｯｸを実施)
        If 0 < DateDiff("d", mdtmDlogLastCheck, Now()) Then
            Call zsubLog("SessionUnit.zsubLogCheckLimit: daily folder update time of DLL event log")
            lngAns = zfunDLogInit
            If lngAns <> 0 Then
                Call zsubLog("SessionUnit.zsubLogCheckLimit: DLL event log invalidated")
            End If
            mdtmDlogLastCheck = Now()
        End If
        
        ' 使用量ﾁｪｯｸ
        Call zsubDlogCapaLimit
        
        ' 残容量ﾁｪｯｸ
        Call zsubDlogFreeLimit
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubBlogFreeLimit
' 機  能：DLLﾊﾞｲﾅﾘﾛｸﾞ書込みﾄﾞﾗｲﾌﾞの残り容量制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubBlogFreeLimit()

    Dim dblAns      As Double
    Dim dblMax      As Double
    Dim strPath     As String
    Dim pList       As New StringListClass
    
    
    If Not mtypConfig.typBinLog.blnSw Then
        Exit Sub    ' 非稼動
    End If
    
    If FmintCapaLimit = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dblMax = (CDbl(FmintCapaLimit) * 1024# * 1024# * 1024#)
    
    dblAns = mclsOpal.GetDriveFreeByte(mtypConfig.typBinLog.strRoot)
    If dblAns = 0 Then
        Call zsubLog("SessionUnit.zsubBlogFreeLimit: DLL binary log recording remaining capacity of drive can not be acquired [" & mtypConfig.typBinLog.strRoot & "]", True)
        Exit Sub
    End If
    
    If dblMax < dblAns Then
        Exit Sub    ' 残り容量が勝っている
    End If
    
    
    ' 最も古い物から 1ﾌｫﾙﾀﾞ分 削除して再帰的にﾁｪｯｸさせる
    strPath = mtypConfig.typBinLog.strRoot
    Call mclsOpal.DirectoryListUp(strPath, pList)
    Call pList.Sort     ' ← ﾃﾞｨﾚｸﾄﾘ名ﾘｽﾄをｿｰﾄする事で最も古いﾃﾞｨﾚｸﾄﾘ名が先頭に来ます
    
    strPath = mtypConfig.typBinLog.strRoot & "\" & pList.Strings(0)
    Call zsubLog("SessionUnit.zsubBlogFreeLimit: DLL Binary log recording Delete folder by remaining drive capacity limit [" & strPath & "]")
    If Not mclsOpal.DeleteTreeEx(strPath) Then    ' ← ﾃﾞｨﾚｸﾄﾘ名ﾘｽﾄの先頭(最も古い)から1個削除します。
        Call zsubLog("SessionUnit.zsubBlogFreeLimit: DLL binary log folder can not be deleted [" & strPath & "]", True)
        Exit Sub
    End If
    
    ' 再帰呼出(ﾘﾐｯﾄ以下なら戻ってくるが、ﾘﾐｯﾄを超えていると更に再帰的に次を呼び出す)
    Call zsubBlogFreeLimit
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubBlogCapaLimit
' 機  能：DLLﾊﾞｲﾅﾘﾛｸﾞ書込みﾌｫﾙﾀﾞの使用容量制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubBlogCapaLimit()

    Dim dblAns      As Double
    Dim dblMax      As Double
    Dim strPath     As String
    Dim pList       As New StringListClass
    
    
    If Not mtypConfig.typBinLog.blnSw Then
        Exit Sub    ' 非稼動
    End If
    
    If mtypConfig.typBinLog.intSize = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dblMax = (CDbl(mtypConfig.typBinLog.intSize) * 1024# * 1024# * 1024#)

    strPath = mtypConfig.typBinLog.strRoot
    dblAns = mclsOpal.GetTreeUseByte(strPath)
    If dblAns < 0 Then
        Call zsubLog("SessionUnit.zsubBlogCapaLimit: DLL usable capacity of the current recording folder of the binary log can not be acquired [" & strPath & "]", True)
        Exit Sub
    End If
    
    If dblAns < dblMax Then
        Exit Sub    ' 制限内である(制限処理完了、呼び出し元へ戻る)
    End If
    
    
    ' 最も古い物から 1ﾌｫﾙﾀﾞ分 削除して再帰的にﾁｪｯｸさせる
    strPath = mtypConfig.typBinLog.strRoot
    Call mclsOpal.DirectoryListUp(strPath, pList)
    Call pList.Sort
    
    strPath = mtypConfig.typBinLog.strRoot & "\" & pList.Strings(0)
    Call zsubLog("SessionUnit.zsubBlogCapaLimit: the DLL deletes the folder according to the usage limit of the current log folder of the binary log [" & strPath & "]")
    If Not mclsOpal.DeleteTreeEx(strPath) Then
        Call zsubLog("SessionUnit.zsubBlogCapaLimit:DLL binary log folder can not be deleted [", True)
        Exit Sub
    End If
    
    ' 再帰呼出(ﾘﾐｯﾄ以下なら戻ってくるが、ﾘﾐｯﾄを超えていると更に再帰的に次を呼び出す)
    Call zsubBlogCapaLimit
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubDlogCapaLimit
' 機  能：DLLｲﾍﾞﾝﾄﾛｸﾞ書込みﾌｫﾙﾀﾞの使用容量制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubDlogCapaLimit()

    Dim dblAns      As Double
    Dim dblMax      As Double
    Dim strPath     As String
    Dim pList       As New StringListClass
    
    
    If Not mtypConfig.typDllLog.blnSw Then
        Exit Sub    ' 非稼動
    End If
    
    If mtypConfig.typDllLog.intSize = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dblMax = (CDbl(mtypConfig.typDllLog.intSize) * 1024# * 1024# * 1024#)

    strPath = mtypConfig.typDllLog.strRoot
    dblAns = mclsOpal.GetTreeUseByte(strPath)
    If dblAns < 0 Then
        Call zsubLog("SessionUnit.zsubBlogCapaLimit:DLL usage capacity of the current recording folder of the event log can not be acquired [" & strPath & "]", True)
        Exit Sub
    End If
    
    If dblAns < dblMax Then
        Exit Sub    ' 制限内である(制限処理完了、呼び出し元へ戻る)
    End If
    
    
    ' 最も古い物から 1ﾌｫﾙﾀﾞ分 削除して再帰的にﾁｪｯｸさせる
    strPath = mtypConfig.typDllLog.strRoot
    Call mclsOpal.DirectoryListUp(strPath, pList)
    Call pList.Sort
    
    strPath = mtypConfig.typDllLog.strRoot & "\" & pList.Strings(0)
    Call zsubLog("SessionUnit.zsubBlogCapaLimit: the DLL deletes the folder according to the usage limit of the current log folder of the binary log [" & strPath & "]")
    If Not mclsOpal.DeleteTreeEx(strPath) Then
        Call zsubLog("SessionUnit.zsubBlogCapaLimit: DLL event log folder can not be deleted [" & strPath & "]", True)
        Exit Sub
    End If
    
    ' 再帰呼出(ﾘﾐｯﾄ以下なら戻ってくるが、ﾘﾐｯﾄを超えていると更に再帰的に次を呼び出す)
    Call zsubDlogCapaLimit
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecInitialize
' 機  能：設定ﾌｧｲﾙに従って初期化する
' 引  数：Form   : ｾｯｼｮﾝのｵｰﾅｰ権を持つﾌｫｰﾑへの参照
'         String : 設定ﾌｧｲﾙ名 (ﾌﾙﾊﾟｽ)
' 戻り値：Long : 0:正常 n:ｴﾗｰ
' 備  考：実際の接続と周回起動は別途 ExecStartを実行する事
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecInitialize(ByRef pOwner As Form, ByVal strConfigFile As String) As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngErr      As Long
    Dim lngVal1     As Long
    Dim lngVal2     As Long
    Dim lngVal3     As Long
    Dim lngPortNum  As Long
    Dim lngBps      As Long
    Dim lngChrBit   As Long
    Dim lngPrtBit   As Long
    Dim lngStopBit  As Long
    Dim lngRtyCnt   As Long
    Dim lngTimTcp   As Long
    Dim lngTimT1    As Long
    Dim lngTimT2    As Long
    Dim lngTimT3    As Long
    Dim lngTimT4    As Long
    Dim lngTimT5    As Long
    Dim lngTimT6    As Long
    Dim lngTimT7    As Long
    Dim lngTimT8    As Long
    Dim lngMode     As Long
    Dim lngSeq      As Long
    Dim pConfig     As T_SEMI_SessionConfigType
    Dim pLog        As New StringListClass
    
    
    lngRet = -1
    
    Call zsubLog("SessionUnit.ExecInitialize: initialization file:" & Trim(strConfigFile))
    
    ' 実施時期 判定
    If mlngHndlSession <> 0 Then
        Call zsubLog("SessionUnit.ExecInitialize: repeated initialization", True)
        lngRet = -2     ' 時期不正(既に初期化済みのはず)
        GoTo ExitFunc
    End If
    
    ' ｵｰﾅｰの妥当性
    If (pOwner Is Nothing) Then
        Call zsubLog("SessionUnit.ExecInitialize: management fraud", True)
        lngRet = -3     ' ｵｰﾅｰ参照不可
        GoTo ExitFunc
    End If
    
    ' 設定初期化
    Call zsubCycleBrake
    
    ' 設定ﾌｧｲﾙﾛｰﾄﾞ
    lngAns = SEMILIB_SessionConfigLoad(strConfigFile, pConfig)
    If lngAns <> 0 Then
        Call zsubLog("SessionUnit.ExecInitialize:configuration load error[" & Trim(CStr(lngAns)) & "]", True)
        lngRet = lngAns     ' 設定ﾌｧｲﾙ読み込みｴﾗｰ
        GoTo ExitFunc
    End If
    
    ' 設定値検証
    lngAns = SEMILIB_SessionConfigCheck(pConfig)
    If lngAns <> 0 Then
        Call zsubLog("SessionUnit.ExecInitialize: configuration check error[" & Trim(CStr(lngAns)) & "]", True)
        lngRet = lngAns     ' 設定内容ｴﾗｰ
        GoTo ExitFunc
    End If
    
    ' ｵｰﾅｰ情報受け入れ
    Set FmclsOwner = pOwner
    
    ' 設定確定
    mtypConfig = pConfig
    
    ' 諸元記録
    With mtypConfig
        
        Call pLog.Add("SessionUnit.ExecInitialize: set the session with the following values")
        Call pLog.Add("Terminal definition name:" & .strName)
        Call pLog.Add("Processing cycle clock:" & Trim(CStr(.lngCycle)) & "MS")
        
        If Not .blnType Then

            Call pLog.Add("Session type: SECS mode")
            Call pLog.Add("Device ID: 0x is" & Right$("0000" & Hex(.intSessionID), 4))
            
        Else
            
            Call pLog.Add("Session type: HSMS mode")
            Call pLog.Add("Device ID: 0x" & Right("0000" & Hex(.intSessionID), 4))
        End If
        
        If Not .blnType Then
            Call pLog.Add("Intercharacter timer (T1): " & Trim(CStr(.typSecsSet.lngTimerT1)) & "millisecond")
            Call pLog.Add("Protocol timer (T2): " & Trim(CStr(.typSecsSet.lngTimerT2)) & "millisecond")
            
        End If
    
        Call pLog.Add("Trading timer (T3): " & Trim(CStr(.lngTimerT3)) & "millisecond")
    
        If Not .blnType Then
            Call pLog.Add("Inter-block timer (T4): " & Trim(CStr(.typSecsSet.lngTimerT4)) & "millisecond")
            Call pLog.Add("Retry" & Trim(CStr(.typSecsSet.intRetryCount)))
            
        Else
            Call pLog.Add("Separation timer (T5): " & Trim(CStr(.typHsmsSet.lngTimerT5)) & "millisecond")
            Call pLog.Add("Control timer (T6): " & Trim(CStr(.typHsmsSet.lngTimerT6)) & "millisecond")
            Call pLog.Add("Connection idle timer (T7): " & Trim(CStr(.typHsmsSet.lngTimerT7)) & "millisecond")
            Call pLog.Add("Intercharacter timer (T8): " & Trim(CStr(.typHsmsSet.lngTimerT8)) & "millisecond")
            Call pLog.Add("Link confirmation interval timer: " & Trim(CStr(.typHsmsSet.lngTimerLink)) & "millisecond")
            Call pLog.Add("Tcp connection wait timer" & Trim(CStr(.typHsmsSet.lngTimerTcp)) & "millisecond")
            
        End If
            
        Call pLog.Add("Session between timers (T9): " & Trim(CStr(.lngTimerSeq)) & "millisecond")
        Call pLog.Add("Trading volume limit: " & Trim(CStr(.intOpenTr)))
        Call pLog.Add("Interlaced" & Trim(CStr(.blnSdInterLv)))
        
        
        If Not .blnType Then
            Call pLog.Add("Serial port number: " & Trim(CStr(.typSecsSet.intComPort)))
            Call pLog.Add("Baud rate setting: " & Trim(CStr(.typSecsSet.intBps)) & "bps")
            Call pLog.Add("Character bit length: " & Trim(CStr(.typSecsSet.intCBit)) & "bit")
            Call pLog.Add("Stop bit length: " & Trim(CStr(.typSecsSet.intSBit)) & "bit")
            
            
        
            Select Case .typSecsSet.intPBit
                Case 0: Call pLog.Add("Parity type: non (none)")
                Case 1: Call pLog.Add("Check digit type: odd (odd)")
                Case 2: Call pLog.Add("Parity type: even (even)")
                
            End Select
        
            If Not .typSecsSet.blnSlave Then
                Call pLog.Add("Master/Slave:Master")
            Else
                Call pLog.Add("Master/Slave:Slave")
            End If
        
            If Not .typSecsSet.blnHost Then
                Call pLog.Add("Equip/Host:Equip")
            Else
                Call pLog.Add("Equip/Host:Host")
            End If
        Else
            If Not .typHsmsSet.blnPassiveMode Then
                Call pLog.Add("  Active/Passive : Active")
                If .typHsmsSet.strLocalIp = "" Then
                    Call pLog.Add("Native IP address and port: automatic resolution")
                Else
                    Call pLog.Add("Local IP address and port: " & Trim(.typHsmsSet.strLocalIp & ":" & Trim(CStr(.typHsmsSet.lngLocalPort))))
                End If
                Call pLog.Add("Remote IP address and port: " & Trim(.typHsmsSet.strRemoteIP & ":" & Trim(CStr(.typHsmsSet.lngRemotePort))))
            Else
                Call pLog.Add("Active/Passive:Passive")
                Call pLog.Add("Local IP address and port: " & Trim(.typHsmsSet.strLocalIp & ":" & Trim(CStr(.typHsmsSet.lngLocalPort))))
                
                If .typHsmsSet.strRemoteIP = "" Then
                    Call pLog.Add("Remote IP address and port: unspecified")
                Else
                    Call pLog.Add("Remote IP address and port: " & Trim(.typHsmsSet.strRemoteIP & ":" & Trim(CStr(.typHsmsSet.lngRemotePort))))
                End If
            End If
            
            Call pLog.Add("Startup connection setup time: " & Trim(CStr(.typHsmsSet.intInitType)))
            Call pLog.Add("Reconnect settings during the cutting process: " & Trim(CStr(.typHsmsSet.intBreakeType)))
        End If

        Call pLog.Add("DLL log configuration" & Trim(CStr(.typDllLog.blnSw)))
        Call pLog.Add("DLL log path: " & Trim(.typDllLog.strRoot))
        Call pLog.Add("DLL log size limit: " & Trim(CStr(.typDllLog.intSize)))
        Call pLog.Add("DLL record history day: " & Trim(CStr(.typDllLog.intHis)))
        
        Call pLog.Add("Guest log configuration" & Trim(CStr(.typBinLog.blnSw)))
        Call pLog.Add("Guest log path:" & Trim(.typBinLog.strRoot))
        Call pLog.Add("Guest log size limit: " & Trim(CStr(.typBinLog.intSize)))
        Call pLog.Add("Guest record history day: " & Trim(CStr(.typBinLog.intHis)))
        
        Call pLog.Add("Text log configuration｡G" & Trim(CStr(.typTxtLog.blnSw)))
        Call pLog.Add("Text log path: " & Trim(.typTxtLog.strRoot))
        Call pLog.Add("Text log size limit: " & Trim(CStr(.typTxtLog.intSize)))
        Call pLog.Add("Text record history day: " & Trim(CStr(.typTxtLog.intHis)))

    End With
    
    Call zsubLogEx(pLog)
    
    
    ' 以下、設定実施
    
    ' このｲﾝｽﾀﾝｽ用にｾｯｼｮﾝDLLを起動してﾊﾝﾄﾞﾙを取得します。
    Call Err.Clear
    On Error Resume Next
    If Not mtypConfig.blnType Then
        lngAns = SciSessionLibraryStart(mlngHndlSession)
    Else
        lngAns = HciSessionLibraryStart(mlngHndlSession)
    End If
    lngErr = Err.Number
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Call zsubLog("SessionUnit.ExecInitialize: start session dll error, get up: " & Error(lngErr), True)
        lngRet = lngErr
        GoTo ExitFunc
    End If
    
    If Not mtypConfig.blnType Then
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: conference DLL activation is impossible" & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
    Else
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: conference DLL activation is impossible" & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
    End If
    
    lngAns = SEMILIB_DllSystemStart
    If lngAns <> 0 Then
        Call zsubLog("SessionUnit.ExecInitialize: start the message dll error and get up: " & Trim(CStr(lngAns)), True)
        lngRet = lngErr
        GoTo ExitFunc
    End If
    
    
    ' ﾀｲﾌﾟ別処理
    If Not mtypConfig.blnType Then
    
        ' SECS型
        
        ' COMﾎﾟｰﾄの設定
        lngPortNum = mtypConfig.typSecsSet.intComPort
        lngBps = mtypConfig.typSecsSet.intBps
        lngChrBit = mtypConfig.typSecsSet.intCBit
        lngPrtBit = mtypConfig.typSecsSet.intPBit
        If mtypConfig.typSecsSet.intSBit = 1 Then
            lngStopBit = DEF_SCI_COM_STOP_BIT_1
        Else
            lngStopBit = DEF_SCI_COM_STOP_BIT_2
        End If
        lngAns = ScislSetSessionPort(mlngHndlSession, lngPortNum, lngBps, lngChrBit, lngPrtBit, lngStopBit)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: COM port cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
        
        ' 各ﾀｲﾏｰ設定
        lngTimT1 = mtypConfig.typSecsSet.lngTimerT1
        lngTimT2 = mtypConfig.typSecsSet.lngTimerT2
        lngTimT3 = CLng(mtypConfig.lngTimerT3 / 1000&)
        lngTimT4 = CLng(mtypConfig.typSecsSet.lngTimerT4 / 1000&)
        lngRtyCnt = mtypConfig.typSecsSet.intRetryCount
        lngAns = ScislSetTimerSetting(mlngHndlSession, lngTimT1, lngTimT2, lngTimT3, lngTimT4, lngRtyCnt)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: timer cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' ｾｯｼｮﾝID
        lngVal1 = CLng(mtypConfig.intSessionID)

        ' Master/Slave
        If Not mtypConfig.typSecsSet.blnSlave Then
            lngVal2 = DEF_SCI_CONNECTIONMODE_MASTER
        Else
            lngVal2 = DEF_SCI_CONNECTIONMODE_SLAVE
        End If

        ' 端末ﾀｲﾌﾟ (Eq/Host)
        If Not mtypConfig.typSecsSet.blnHost Then
            lngVal3 = DEF_SCI_ENTITYTYPE_EQUIPMENT
        Else
            lngVal3 = DEF_SCI_ENTITYTYPE_HOST
        End If

        lngAns = ScislSetSessionConfig(mlngHndlSession, lngVal1, lngVal2, lngVal3)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: connection specifications cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' ﾄﾗﾝｻﾞｸｼｮﾝﾘﾐｯﾄ
        lngVal1 = CLng(mtypConfig.intOpenTr)
        lngAns = ScislSetTransactionLimit(mlngHndlSession, lngVal1, 0, 0)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: ppen transaction limit cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' S9ｼﾘｰｽﾞの自動送出OFF (内部処理により実装している為、全て自動で送出しない事とする)
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_STREAM9_DISABLE_BIT, CLng(&H3F))
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: S9 automatic transmission disconnection cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' S9F3/5の自動検出OFF (内部処理により実装している為、検出しない事とする)
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_S9F3F5_CHECK_DISABLE, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: S9F3/5 automatic detection can not be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' T4超過時S9自動送出OFF (内部処理により実装している為、全て自動で送出しない事とする)
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_T4TIMEOUT_S9DISABLE, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: T4 overflow S9 automatic transmission disconnection cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' 2次MSGのみの送信許可
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_SECONDARY_SEND, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: secondary MSG single transfer cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' 2次MSGのみの受信許可
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_SECONDARY_RECV, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: secondary MSG single transfer cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        
        ' fix_op 以下はｵﾌﾟｼｮﾅﾙ設定の為、顧客仕様に応じて適宜変更する事
        '--------------------------------------------------------------------------------------------------
        
        ' 会話競合回数制限を有効にする
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_COMPETITION_BREAK, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: conversation conflict limit cannot be set: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
        
        ' ｼｽﾃﾑﾊﾞｲﾄ上限 (上限を指定しない設定)
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_SYSTEMBYTE_MAX, 0)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: system byte upper limit is not released: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' ﾏﾙﾁﾌﾞﾛｯｸ送信中の別ﾒｯｾｰｼﾞ受信拒否設定
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_MULTISEND_INTERRECVOFF, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: Multi-block another message reception rejection cannot be set during transmission: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' ﾏﾙﾁﾌﾞﾛｯｸ受信中の別ﾒｯｾｰｼﾞ送信禁止設定
        lngAns = ScislExecSetOptionParam(mlngHndlSession, DEF_SCI_OPT_MULTIRECV_INTERSENDOFF, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: another message transmission of multiple blocks is prohibited from being set during reception: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
        '--------------------------------------------------------------------------------------------------
        
    Else
        
        ' HSMS型
        
        ' ﾛｰｶﾙIPｱﾄﾞﾚｽとﾎﾟｰﾄの設定
        If mtypConfig.typHsmsSet.strLocalIp <> "" Then
            lngAns = HcislSetLocalEntity(mlngHndlSession, mtypConfig.typHsmsSet.strLocalIp, mtypConfig.typHsmsSet.lngLocalPort)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.ExecInitialize: local IP cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
                lngRet = lngAns
                GoTo ExitFunc
            End If
        End If

        ' ﾘﾓｰﾄIPｱﾄﾞﾚｽとﾎﾟｰﾄの設定
        If mtypConfig.typHsmsSet.strRemoteIP <> "" Then
            lngAns = HcislSetRemoteEntity(mlngHndlSession, mtypConfig.typHsmsSet.strRemoteIP, mtypConfig.typHsmsSet.lngRemotePort)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.ExecInitialize: remote IP cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
                lngRet = lngAns
                GoTo ExitFunc
            End If
        End If

        ' 各ﾀｲﾏｰ設定
        lngTimTcp = CLng(mtypConfig.typHsmsSet.lngTimerTcp / 1000&)
        lngTimT3 = CLng(mtypConfig.lngTimerT3 / 1000&)
        lngTimT5 = CLng(mtypConfig.typHsmsSet.lngTimerT5 / 1000&)
        lngTimT6 = CLng(mtypConfig.typHsmsSet.lngTimerT6 / 1000&)
        lngTimT7 = CLng(mtypConfig.typHsmsSet.lngTimerT7 / 1000&)
        lngTimT8 = CLng(mtypConfig.typHsmsSet.lngTimerT8 / 1000&)
        lngVal1 = lngTimT3  ' 送信完了監視(SEMI規定なし)はT3と同じとしておく
        lngAns = HcislSetTimerSetting(mlngHndlSession, lngTimTcp, lngTimT3, lngTimT5, lngTimT6, lngTimT7, lngTimT8, lngVal1)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: timer cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' ﾘﾝｸ確認間隔の設定
        mclsLinkWdt.Limit = mtypConfig.typHsmsSet.lngTimerLink
        
        ' ｾｯｼｮﾝID
        lngVal1 = CLng(mtypConfig.intSessionID)
        lngAns = HcislSetSessionID(mlngHndlSession, lngVal1)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: the session ID cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' 端末ﾀｲﾌﾟ (HSMS-SSではEqﾀｲﾌﾟに固定でEq/Hostのどちらにも振舞う事が可能)
        lngVal1 = DEF_HCI_ENTITYTYPE_EQUIPMENT
        lngAns = HcislSetEntityType(mlngHndlSession, lngVal1)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: terminal type cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' 接続諸元
        If Not mtypConfig.typHsmsSet.blnPassiveMode Then
            lngMode = DEF_HCI_CONNECTIONMODE_ACTIVE         ' Activeﾓｰﾄﾞ
            If mtypConfig.typHsmsSet.lngTimerT5 = 0 Then
                lngSeq = DEF_HCI_CONNECTSEQTYPE_REPEATOFF   ' T5なしの場合、自動再接続せず
            Else
                ' 切断後、再接続を行う
                lngSeq = DEF_HCI_CONNECTSEQTYPE_REPEATON    ' T5ありの場合、切断後 T5経過で再接続施行
            End If
        Else
            lngMode = DEF_HCI_CONNECTIONMODE_PASSIVE        ' Passiveﾓｰﾄﾞ
            lngSeq = DEF_HCI_CONNECTSEQTYPE_ACKAUTO         ' 自動で接続要求を受け入れ
        End If
        lngAns = HcislSetSessionConfig(mlngHndlSession, _
                                       lngMode, _
                                       DEF_HCI_OPERATIONTYPE_SINGLE, _
                                       lngSeq, _
                                       DEF_HCI_SELECTSEQTYPE_ACKAUTO, _
                                       DEF_HCI_SELECTREFUSE_NORESPONSE, _
                                       DEF_HCI_REJECTOPTION_DISABLE, _
                                       DEF_HCI_LINKRSPOPTION_ENABLE)
                                       ' 以下、ﾊﾟﾗﾒｰﾀ内訳
                                       ' ・HSMSｰSSﾓｰﾄﾞ、ｾﾚｸﾄ要求に自動応答、ｾﾚｸﾄ拒否動作は無応答型、Rejectは不使用、Link応答は自動
                                       ' 詳細はﾍﾙﾌﾟを参照して
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: connection specifications cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' ﾄﾗﾝｻﾞｸｼｮﾝﾘﾐｯﾄ
        lngVal1 = CLng(mtypConfig.intOpenTr)
        lngAns = HcislSetTransactionLimit(mlngHndlSession, lngVal1, 0, 0, 0, 0)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: open transaction limit cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' S9ｼﾘｰｽﾞの自動送出OFF (内部処理により実装している為、全て自動で送出しない事とする)
        lngAns = HcislExecSetOptionParam(mlngHndlSession, DEF_HCI_OPT_STREAM9_DISABLE_BIT, CLng(&H3F))
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: S9 automatic transmission disconnection cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' S9F3/5の自動検出OFF (内部処理により実装している為、検出しない事とする)
        lngAns = HcislExecSetOptionParam(mlngHndlSession, DEF_HCI_OPT_S9F3F5_CHECK_DISABLE, 1)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: S9F3/ 5 automatic detection OFF can not be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' 2次MSGのみの送信許可
        lngAns = HcislExecSetOptionParam(mlngHndlSession, DEF_HCI_OPT_SECONDARY_SEND, 1)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: secondary MSG single transfer cannot be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        ' 2次MSGのみの受信許可
        lngAns = HcislExecSetOptionParam(mlngHndlSession, DEF_HCI_OPT_SECONDARY_RECV, 1)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: secondary MSG alone can not be set: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If


        ' fix_op 以下はｵﾌﾟｼｮﾅﾙ設定の為、顧客仕様に応じて適宜変更する事
        '--------------------------------------------------------------------------------------------------
        
        ' ｼｽﾃﾑﾊﾞｲﾄ上限 (上限を指定しない設定)
        lngAns = HcislExecSetOptionParam(mlngHndlSession, DEF_HCI_OPT_SYSTEMBYTE_MAX, 0)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.ExecInitialize: system byte upper limit is not released: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If

        '--------------------------------------------------------------------------------------------------
        
    End If
    
    ' DLLｲﾍﾞﾝﾄﾛｸﾞ設定
    If mtypConfig.typDllLog.blnSw Then
        lngAns = zfunDLogInit()
        If lngAns <> 0 Then
            Call zsubLog("SessionUnit.ExecInitialize: DLL this is disabled event log")
        Else
            Call zsubLog("SessionUnit.ExecInitialize: Start in the DLL event log")
        End If
    Else
        Call zsubLog("SessionUnit.ExecInitialize: DLL event log OFF")
    End If

    ' Binﾛｸﾞ設定
    If mtypConfig.typBinLog.blnSw Then
        lngAns = zfunBLogInit()
        If lngAns <> 0 Then
            Call zsubLog("SessionUnit.ExecInitialize: DLL this is disabled binary log")
        Else
            Call zsubLog("SessionUnit.ExecInitialize: DLL binary log begins to complete")
        End If
    Else
        Call zsubLog("SessionUnit.ExecInitialize: DLL binary log OFF")
    End If

    ' ﾃｷｽﾄﾛｸﾞ設定
    If mtypConfig.typTxtLog.blnSw Then
        lngAns = mclsTLog.Initialize(mtypConfig.typTxtLog.strRoot, MDEF_TXTLOG_FILENAME, "Session Text Log")
        If lngAns <> 0 Then
            ' ﾃｷｽﾄﾛｸﾞの初期化は失敗しても動作に影響無い為、親ﾛｸﾞに記載した後そのまま継続させる。
            Call zsubLog("SessionUnit.ExecInitialize: reasons for text log activation impossible: " & Trim(CStr(lngAns)), True)
            
            ' fix_op ﾃｷｽﾄﾛｸﾞの初期化失敗で何か対処が必要ならここで実施
            
            mtypConfig.typTxtLog.blnSw = False
        Else
            lngAns = mclsTLog.LogSetConfig(mtypConfig.typTxtLog.blnSw, mtypConfig.typTxtLog.intHis, mtypConfig.typTxtLog.intSize)
            If lngAns <> 0 Then
                ' ﾃｷｽﾄﾛｸﾞの設定は失敗しても動作に影響無い為、親ﾛｸﾞに記載した後そのまま継続させる。
                Call zsubLog("SessionUnit.ExecInitialize: DLL text log setting is not ready reason:" & Trim(CStr(lngAns)), True)
                
                ' fix_op ﾃｷｽﾄﾛｸﾞの設定失敗で何か対処が必要ならここで実施
                
                mtypConfig.typTxtLog.blnSw = False
            Else
                Call zsubLog("SessionUnit.ExecInitialize: DLL text log begins to complete")
            End If
        End If
    Else
        Call zsubLog("SessionUnit.ExecInitialize:DLL text logout")
    End If

    ' 履歴設定
    If mtypConfig.blnHistorySw Then
        lngAns = mclsMsgHis.Initialize(mtypConfig.strHistoryRoot, DEF_SEMILIB_HIST_FILE_PREFIX)
        If lngAns <> 0 Then
            ' 履歴の初期化は失敗しても動作に影響無い為、親ﾛｸﾞに記載した後そのまま継続させる。
            Call zsubLog("SessionUnit.ExecInitialize: history is not ready for reasons: " & Trim(CStr(lngAns)), True)
            
            ' fix_op 履歴の初期化失敗で何か対処が必要ならここで実施
            
            mtypConfig.blnHistorySw = False
        Else
            lngAns = mclsMsgHis.SetConfig(mtypConfig.blnHistorySw, mtypConfig.intHistoryDay, 0)
            If lngAns <> 0 Then
                ' 履歴の設定は失敗しても動作に影響無い為、親ﾛｸﾞに記載した後そのまま継続させる。
                Call zsubLog("SessionUnit.ExecInitialize: history is not ready for reasons: " & Trim(CStr(lngAns)), True)
                
                ' fix_op 履歴の設定失敗で何か対処が必要ならここで実施
                
                mtypConfig.blnHistorySw = False
            Else
                Call zsubLog("SessionUnit.ExecInitialize: history begins to complete")
            End If
        End If
    Else
        Call zsubLog("SessionUnit.ExecInitialize: history set to OFF")
    End If
    
    ' ｾｯｼｮﾝ監視ﾀｲﾏｰ生成(周回制御用、10mSec)
    If (mclsTimer Is Nothing) Then
        Call Err.Clear
        On Error Resume Next
        Set mclsTimer = FmclsOwner.Controls.Add("VB.Timer", (MDEF_TIMER_CTRLNAME)) ' & mtypConfig.strName))
        mclsTimer.Enabled = False
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            Call zsubLog("SessionUnit.ExecInitialize: timer activation error[" & Error(lngErr) & "]", True)
            lngRet = lngErr
            GoTo ExitFunc
        End If
    Else
        Call zsubLog("SessionUnit.ExecInitialize: when starting a timer, re-use the existing timer")
    End If
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄ(が既にあれば)反映
    lngVal1 = 0
    Do While (lngVal1 < mclsSFDMaster.Count)
        If Not mtypConfig.blnType Then
            mclsSFDMaster.UnitByIndex(lngVal1).MediaType = False
        Else
            mclsSFDMaster.UnitByIndex(lngVal1).MediaType = True
        End If
        lngVal1 = lngVal1 + 1
    Loop
    
    ' ｺﾝﾌｨｷﾞｭﾚｰｼｮﾝをｷｬｯｼｭへ登録しておく
    Call SEMILIB_ConfigMemPut(mtypConfig)
    
    mblnInitFirst = False
    mintProcessStep = 0
    mintQuitQue = 0
    
    FmenmOpeStatus = E_SessionOperateStatus.esm_WaitStart
    
    mclsTimer.Interval = mtypConfig.lngCycle
    mclsTimer.Enabled = True

    lngRet = 0

ExitFunc:
    ExecInitialize = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecLinkCheck
' 機  能：LinkCheck要求を送信する
' 引  数：なし
' 戻り値：Long : 結果値  0以外:失敗  0:完了
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecLinkCheck() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strMBC  As String
    
    
    ' ﾘﾝｸﾁｪｯｸ要求
    '
    '   引数のMBC識別IDはSCTHsmsMsgLibDllにてﾕｰｻﾞｰが独自ﾍｯﾀﾞを作成した場合に返されるIDを指定します。
    '   独自ﾍｯﾀﾞを使わない場合は長さが0の空白を指定します。
    '   (通常、強制的に不正ﾍｯﾀﾞを用意する場合などを除いて独自のﾍｯﾀﾞを使用する必要はありません)
    '
    '   ﾊﾟｯｼﾌﾞ、ｱｸﾃｨﾌﾞ いずれの場合も本関数からはすぐに戻り、
    '   本関数呼出し後は、DLLが内部で応答監視処理を別ｽﾚｯﾄﾞで行います。
    '   その監視はT6ﾀｲﾏｰに設定した時間だけ行われます。
    '
    '   T6時間内に応答がなかった場合は、T6超過ｲﾍﾞﾝﾄを生成してｲﾍﾞﾝﾄｽﾀｯｸへ積みます。
    '   ﾕｰｻﾞｰは、そのｽﾀｯｸを取り出す事によってｾﾚｸﾄ確立の可否を読み取ります。
    '
    '   想定しうるDLLｲﾍﾞﾝﾄは、「LinkReq送信完了」と「LinkRsp受信完了」が普通です。
    '   異常な場合「LinkReq送信完了」後 T6経過した時点で「受信T6超過」となり「LinkRsp受信完了」は発生しません。
    '   また、異常ｹｰｽではHSMS-SSの場合 T6超過＝切断の仕様に従い「切断完了」も発生します。
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    If mlngHndlSession = 0 Then
        Call zsubLog("SessionUnit.ExecLinkCheck: uninitialized", True)
        GoTo ExitFunc
    End If
    
    Call zsubLog("SessionUnit.ExecLinkCheck:LinkReq delivery implementation")
    
    If Not mtypConfig.blnType Then
        lngRet = -2
        Call zsubLog("SessionUnit.ExecLinkCheck: attempt to confirm link in SECS mode state", True)
        GoTo ExitFunc
    End If
    
    If Me.Status_Selected <> E_SessionSelectStatus.eSSS_Select Then
        lngRet = -3
        Call zsubLog("SessionUnit.ExecLinkCheck: attempting to confirm the link in a non-selected state", True)
        GoTo ExitFunc
    End If
    
    strMBC = ""
    lngAns = HcislExecLinkReq(mlngHndlSession, strMBC)
    If lngAns <> DEF_HCI_RESULT_SUCCESS Then
        lngRet = -4
        Call zsubLog("SessionUnit.ExecLinkCheck: HcislExecLinkReq function Error: " & pfunCnvHsmsSessionResult(lngAns), True)
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    ExecLinkCheck = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecSelect
' 機  能：ｾﾚｸﾄ要求を送信する
' 引  数：なし
' 戻り値：Long : 結果値  -1:失敗  0:完了
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecSelect() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strMBC  As String
    
    
    ' ｾﾚｸﾄ関数の引数
    '
    '   引数のMBC識別IDはSCTHsmsMsgLibDllにてﾕｰｻﾞｰが独自ﾍｯﾀﾞを作成した場合に返されるIDを指定しますが、
    '   独自ﾍｯﾀﾞを使わない場合は長さが0の空白を指定します。
    '   (通常、強制的に不正ﾍｯﾀﾞを用意する場合などを除いて独自のﾍｯﾀﾞを使用する必要はありません)
    '
    
    ' ｾﾚｸﾄ関数実施後の挙動
    '
    '   ﾊﾟｯｼﾌﾞ、ｱｸﾃｨﾌﾞ いずれの場合も本関数からはすぐに戻り、
    '   本関数呼出し後は、DLLがｾﾚｸﾄを実施します。
    '
    '   HSMS-SSの場合ｾﾚｸﾄ実施後は、T6時間内にｾﾚｸﾄ応答が返されるか待機し、応答があればｾﾚｸﾄ完了します。
    '   T6超過によりｾﾚｸﾄ完了しなかった場合や応答内容が拒否を示す場合、回線は切断されます。
    '
    '   通常想定しうるDLLのｲﾍﾞﾝﾄは、「ｾﾚｸﾄ送信完了」と「ｾﾚｸﾄ応答受信」の2つです。
    '   異常ｹｰｽでは、「ｾﾚｸﾄ送信完了」の後、「T6超過」・「ｾﾚｸﾄ拒否受信」等が発生し、続いて「切断」となります。
    
    
    lngRet = -1
    
    If mlngHndlSession = 0 Then
        Call zsubLog("SessionUnit.ExecSelect: uninitialized", True)
        GoTo ExitFunc
    End If
    
    Call zsubLog("SessionUnit.ExecSelect:SelectReq delivery implementation")
    
    If Not mtypConfig.blnType Then
        ' SECS型では使えない関数
        lngRet = -2
        Call zsubLog("SessionUnit.ExecSelect: trying to select the SECS mode status", True)
        GoTo ExitFunc
    End If
    
    strMBC = ""
    lngAns = HcislExecSelectReq(mlngHndlSession, strMBC)
    If lngAns <> DEF_HCI_RESULT_SUCCESS Then
        Call zsubLog("SessionUnit.ExecSelect: HcislExecSelectReq function Error: " & pfunCnvHsmsSessionResult(lngAns), True)
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    ExecSelect = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecDisconnect
' 機  能：切断を開始する
' 引  数：Boolean : 強制切断ｵﾌﾟｼｮﾝ
' 戻り値：Long : 結果値  -1:失敗  0:完了  1:処理中
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecDisconnect(Optional blnForce As Boolean = False) As Long
    
    Dim lngRet  As Long
    Dim lngAns  As Long
    
    
    lngRet = -1
    
    mblnInitFirst = False
    
    If mlngHndlSession = 0 Then
        Call zsubLog("SessionUnit.ExecDisconnect: uninitialized", True)
        GoTo ExitFunc
    End If
    
    If Me.Status_Connect = E_SessionConnectStatus.eSCS_WaitEstablish Then
        Call zsubLog("SessionUnit.ExecDisconnect: executing ExecDisconnect while waiting for connection (response during processing)", True)
    End If

    Call zsubLog("SessionUnit.ExecDisconnect: disconnected")
    
    If blnForce Or Me.Status_Connect <> E_SessionConnectStatus.eSCS_DisConnect Then
        ' 切断要求を立てます
        If mtypConfig.blnType Then
            lngAns = HcislExecDisconnect(mlngHndlSession)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.ExecDisconnect:HcislExecDisconnect function Error: " & pfunCnvHsmsSessionResult(lngAns), True)
                GoTo ExitFunc
            End If
        Else
            lngAns = ScislExecDisconnect(mlngHndlSession)
            If lngAns <> DEF_SCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.ExecDisconnect:ScislExecDisconnect function Error: " & pfunCnvSecsSessionResult(lngAns), True)
                GoTo ExitFunc
            End If
        End If
        
        lngRet = 0
        GoTo ExitFunc
    End If
    
    
    If Me.Status_Connect = E_SessionConnectStatus.eSCS_DisConnect Then
        
        ' ↓---- 以下の処理は顧客仕様である
        Call g_clsSemiControl.SetControlMode(E_HostControlStatus.ehcs_ModeLocal)
        If g_clsSemiControl.LineStateSetErrOperate = 1 Then
            Call g_clsSemiControl.SetOnlineMode(E_HostLineStatus.ehls_HostOffLine)
        Else
            Call g_clsSemiControl.SetOnlineMode(E_HostLineStatus.ehls_EqOffLine)
        End If
        ' ↑----
        
        Me.Status_LineMode = 0
        lngRet = 0
        GoTo ExitFunc
    End If
    
ExitFunc:
    ExecDisconnect = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecConnect
' 機  能：接続を開始する
' 引  数：なし
' 戻り値：Long : 結果値  -1:失敗  0:完了  1:処理中
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecConnect() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim lngVal  As Long
    Dim blnRet  As Boolean
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    If mlngHndlSession = 0 Then
        Call zsubLog("SessionUnit.ExecConnect: uninitialized", True)
        GoTo ExitFunc
    End If
    
    If Me.Status_Connect = E_SessionConnectStatus.eSCS_WaitEstablish Then
        lngRet = -2
        Call zsubLog("SessionUnit.ExecConnect: Exec_Connect executed (connection in progress) while waiting for connection", True)
        GoTo ExitFunc
    End If

    If Me.Status_Connect = E_SessionConnectStatus.eSCS_DisConnect Then
        
        ' 接続要求を立てます
        If mtypConfig.blnType Then
        
            ' チェック監視時間を超えたかどうか判定する
            blnRet = mclsIpCheckTime.Status
            If blnRet Then
                Call zsubLog("SessionUnit.ExecConnect: connection implementation")
            
                ' IP Addressが有効かどうかを判定する
                lngAns& = IsEffective_IpAddress(mtypConfig.typHsmsSet.strLocalIp$, 50&)
                If lngAns& <> 0& Then
                    ' チェック監視タイマーをリセットする
                    Call mclsIpCheckTime.Reset
                    
                    lngRet = -5
                    Call zsubLog("SessionUnit.ExecConnect:IsEffective_IpAddress function error: " & CStr(lngAns&), True)
                    GoTo ExitFunc
                End If
                
            Else
                ' チェック監視時間より短いので抜ける
                lngRet = -1
                GoTo ExitFunc
            End If
        
            ' ｾｯｼｮﾝ状態判定
            lngAns = HcislGetSessionReady(mlngHndlSession, lngVal)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.ExecConnect:HcislGetSessionReady function error: " & pfunCnvHsmsSessionResult(lngAns), True)
                lngVal = 0
            End If
            
            ' ｾｯｼｮﾝ起動
            If lngVal = 0 Then
                Call zsubLog("SessionUnit.ExecConnect: HcislExecSessionInitiate implementation")
                lngAns = HcislExecSessionInitiate(mlngHndlSession)
                If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                    lngRet = -3
                    Call zsubLog("SessionUnit.ExecConnect: session start failure: " & pfunCnvHsmsSessionResult(lngAns), True)
                    GoTo ExitFunc
                End If
            Else
                Call zsubLog("SessionUnit.ExecConnect: HcislExecSessionInitiate omission")
            End If
                
            ' ｾｯｼｮﾝ接続開始(TCP-Connect開始)
            lngAns = HcislExecConnect(mlngHndlSession)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                lngRet = -4
                Call zsubLog("SessionUnit.ExecConnect:HcislExecConnect function error: " & pfunCnvHsmsSessionResult(lngAns), True)
                GoTo ExitFunc
            End If
            
        Else
        
            Call zsubLog("SessionUnit.ExecConnect: connection implementation: ")
            
            ' ｾｯｼｮﾝ状態判定
            lngAns = ScislGetSessionReady(mlngHndlSession, lngVal)
            If lngAns <> DEF_SCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.ExecConnect:ScislGetSessionReady function error: " & pfunCnvSecsSessionResult(lngAns), True)
                lngVal = 0
            End If
            
            ' ｾｯｼｮﾝ起動
            If lngVal = 0 Then
                Call zsubLog("SessionUnit.ExecConnect:ScislExecSessionInitiate implementation")
                lngAns = ScislExecSessionInitiate(mlngHndlSession)
                If lngAns <> DEF_SCI_RESULT_SUCCESS Then
                    lngRet = -3
                    Call zsubLog("SessionUnit.ExecConnect: session start failure: " & pfunCnvSecsSessionResult(lngAns), True)
                    GoTo ExitFunc
                End If
            Else
                Call zsubLog("SessionUnit.ExecConnect:ScislExecSessionInitiate short")
            End If
            
            ' ｾｯｼｮﾝ接続開始(COMﾎﾟｰﾄ開く)
            lngAns = ScislExecConnect(mlngHndlSession)
            If lngAns <> DEF_SCI_RESULT_SUCCESS Then
                lngRet = -4
                Call zsubLog("SessionUnit.ExecConnect:ScislExecConnect function error: " & pfunCnvSecsSessionResult(lngAns), True)
                GoTo ExitFunc
            End If
        End If
        
        lngRet = 0
        GoTo ExitFunc
        
    End If
    
    
    If Me.Status_Connect = E_SessionConnectStatus.eSCS_Connected Then
        lngRet = 0
        GoTo ExitFunc
    End If
    
    
ExitFunc:
    On Error GoTo 0
    ExecConnect = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecTerminate
' 機  能：ｾｯｼｮﾝ制御の停止
' 引  数：Boolean : 強制即停止ﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：Long : 処理結果  0:正常  n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecTerminate(Optional ByVal blnForceStop As Boolean = False) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    lngRet = -1
    
    Call zsubLog("SessionUnit.ExecTerminate: completed")
    
    If Not blnForceStop Then
        ' 通常終了
        
        If mlngHndlSession = 0 Then
            Call zsubLog("SessionUnit.ExecTerminate: uninitialized", True)
            GoTo ExitFunc
        End If
            
        If FmenmOpeStatus <> E_SessionOperateStatus.esm_Void And _
           FmenmOpeStatus <> E_SessionOperateStatus.esm_CompleteStop Then
            '  終了ｷｭｰの生成
            If mintQuitQue = 0 Then
                mintQuitQue = 1
                FmenmOpeStatus = E_SessionOperateStatus.esm_WaitStop
                Call zsubLog("SessionUnit.ExecTerminate: set end queue")
            Else
                Call zsubLog("SessionUnit.ExecTerminate: a reconfiguration request occurs while processing the end queue", True)
            End If
            
            ' 以降の処理はﾀｲﾏｰにより、以下の処理を順次行う
            '  ①.通信中の会話の終了（新たな会話は起動しない）
            '  ②.ｾｯｼｮﾝを通常手順で切断
            '  ③.ｾｯｼｮﾝDLLを停止
            '  ④.終了ﾛｼﾞｯｸを実施
            ' これらの処理が完了するまで FmenmOpeStatus は E_SessionOperateStatus.esm_WaitStop を維持しておく
        Else
            ' 既に停止完了しているので何もしない
        End If
        
    Else
        ' 緊急即停止
        If FmenmOpeStatus <> E_SessionOperateStatus.esm_Void And _
           FmenmOpeStatus <> E_SessionOperateStatus.esm_CompleteStop Then
            ' 直ちにｾｯｼｮﾝ停止と全ﾃﾞｰﾀを開放
            Call zsubCycleBrake
        
            If Not (mclsTimer Is Nothing) Then
                mclsTimer.Enabled = False
            End If
            
            FmenmOpeStatus = E_SessionOperateStatus.esm_CompleteStop
            
            ' ｲﾍﾞﾝﾄ通知
            Call zsubNotifyEvent(E_SessionEventKindStatus.seks_Terminate)
            
        End If
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    ExecTerminate = 0
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunDLogInit
' 機  能：ｾｯｼｮﾝのDLLｲﾍﾞﾝﾄﾛｸﾞ設定を実行する
' 引  数：なし
' 戻　値：Long : 実行成否  0:正常  n:異常
' ---------------------------------------------------------------------------
Private Function zfunDLogInit() As Long

    Dim lngRet          As Long
    Dim lngAns          As Long
    Dim strPath         As String
    Dim strTarget       As String
    Dim strFileName     As String
    
    
    strPath = mtypConfig.typDllLog.strRoot
    
    strTarget = strPath & "\" & Format(Now(), "YYYYMMDD")
    If Not mclsOpal.ForceDirectories(strTarget) Then
        Call zsubLog("SessionUnit.zfunDLogInit: DLL event log folder can not be created", True)
        lngRet = -1     ' 新規ﾌｫﾙﾀﾞ作成失敗
        GoTo ExitFunc
    End If
    strFileName = strTarget & "\" & MDEF_DLLLOG_FILENAME
    
    If mtypConfig.blnType Then
        lngAns = HcislSetLogSetting(mlngHndlSession, 0, strFileName, 0, 0, DEF_HCI_LOGCONTINUE_HOUR, 1)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zfunDLogInit: DLL event log not startable: " & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
    Else
        lngAns = ScislSetLogSetting(mlngHndlSession, 0, strFileName, 0, 0, DEF_SCI_LOGCONTINUE_HOUR, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zfunDLogInit: DLL event log not startable: " & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
    End If
    
    Call zsubLog("SessionUnit.zfunDLogInit: new folder of DLL event log[" & strTarget & "] be set")
    Call zsubDlogDayLimit
    lngRet = 0
    
ExitFunc:
    If lngRet <> 0 Then
        ' 何らかの不具合があった場合にはﾛｸﾞを無効化しておく
        mtypConfig.typDllLog.blnSw = False
    End If
    zfunDLogInit = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunBLogInit
' 機  能：ｾｯｼｮﾝのBinｲﾍﾞﾝﾄﾛｸﾞ設定を実行する
' 引  数：なし
' 戻　値：Long : 実行成否  0:正常  n:異常
' ---------------------------------------------------------------------------
Private Function zfunBLogInit() As Long

    Dim lngRet          As Long
    Dim lngAns          As Long
    Dim strPath         As String
    Dim strTarget       As String
    Dim strFileName     As String
    
    
    strPath = mtypConfig.typBinLog.strRoot
    
    strTarget = strPath & "\" & Format(Now(), "YYYYMMDD")
    If Not mclsOpal.ForceDirectories(strTarget) Then
        Call zsubLog("SessionUnit.zfunBLogInit: DLL binary log folder can not be created", True)
        lngRet = -1     ' 新規ﾌｫﾙﾀﾞ作成失敗
        GoTo ExitFunc
    End If
    strFileName = strTarget & "\" & MDEF_BINLOG_FILENAME
    
    If mtypConfig.blnType Then
        lngAns = HcislSetLogSetting(mlngHndlSession, 1, strFileName, 0, 0, DEF_HCI_LOGCONTINUE_HOUR, 1)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zfunBLogInit: DLL binary log not startable:" & pfunCnvHsmsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
    Else
        lngAns = ScislSetLogSetting(mlngHndlSession, 1, strFileName, 0, 0, DEF_SCI_LOGCONTINUE_HOUR, 1)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zfunBLogInit: DLL binary log not startable:" & pfunCnvSecsSessionResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
    End If
    
    Call zsubLog("SessionUnit.zfunBLogInit: DLL set the new folder of the binary log to [" & strTarget & "] be set")
    Call zsubBlogDayLimit
    lngRet = 0
    
ExitFunc:
    If lngRet <> 0 Then
        ' 何らかの不具合があった場合にはﾛｸﾞを無効化しておく
        mtypConfig.typBinLog.blnSw = False
    End If
    zfunBLogInit = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEvtStack_Del
' 機  能：ｾｯｼｮﾝDLLｲﾍﾞﾝﾄのｽﾀｯｸを開放する
' 引  数：Long : 対象ｲﾝﾃﾞｯｸｽ -1:全て n:個別
' 戻　値：Long : 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunEvtStack_Del(ByVal lngIndex As Long) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Call mclsEvtStack.UnitDel(lngIndex)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunEvtStack_Del = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.zfunEvtStack_Del: Event stack deletion error [" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEvtStack_Search
' 機  能：ｾｯｼｮﾝDLLｲﾍﾞﾝﾄのｽﾀｯｸからMBCIDに一致するｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽを探す
' 引  数：String : ｾｯｼｮﾝDLLのMBCID文字
' 戻　値：Long : ｲﾝﾃﾞｯｸｽ  0～n:正常  0未満:異常
' ---------------------------------------------------------------------------
Private Function zfunEvtStack_Search(ByVal strMbcId As String) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim lngMax  As Long
    Dim lngNum  As Long
    Dim lngVal  As Long
    Dim lngLen  As Long
    Dim strID   As String
    Dim strVal  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    strID = strMbcId
    strID = Trim(strID)
    If strID = "" Then
        Call zsubLog("SessionUnit.zfunEvtStack_Search: rying to search for a null session MBCID", True)
        GoTo ExitFunc
    End If
    
    
    If mtypConfig.blnType Then
        lngAns = HcislGetEventCount(mlngHndlSession, lngMax)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zfunEvtStack_Search :HcislGetEventCount function error:" & pfunCnvHsmsSessionResult(lngAns), True)
            GoTo ExitFunc
        End If
    Else
        lngAns = ScislGetEventCount(mlngHndlSession, lngMax)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zfunEvtStack_Search: ScislGetEventCount functon error:" & pfunCnvSecsSessionResult(lngAns), True)
            GoTo ExitFunc
        End If
    End If
    
    
    lngNum = 0
    Do While lngNum < lngMax
    
        lngLen = 20
        strVal = Space(lngLen)
        
        If mtypConfig.blnType Then
            lngAns = HcislGetEventData(mlngHndlSession, lngNum, lngVal, strVal, lngLen)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.zfunEvtStack_Search: HcislGetEventData function error:" & pfunCnvHsmsSessionResult(lngAns), True)
                GoTo ExitFunc
            End If
        Else
            lngAns = ScislGetEventData(mlngHndlSession, lngNum, lngVal, strVal, lngLen)
            If lngAns <> DEF_SCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.zfunEvtStack_Search: ScislGetEventData function error:" & pfunCnvSecsSessionResult(lngAns), True)
                GoTo ExitFunc
            End If
        End If
            
        lngLen = InStr(1, strVal, Chr(0), vbTextCompare)
        If 1 < lngLen Then
            If strID = Left(strVal, (lngLen - 1)) Then
                lngRet = lngNum
                Exit Do
            End If
        Else
            If strID = strVal Then
                lngRet = lngNum
                Exit Do
            End If
        End If
        
        lngNum = lngNum + 1
    Loop
            
            
ExitFunc:
    On Error GoTo 0
    zfunEvtStack_Search = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call zsubLog("SessionUnit.zfunEvtStack_Search: Event stack search error [" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zsubDlogDayLimit
' 機  能：DLLｲﾍﾞﾝﾄﾛｸﾞ書込みﾌｫﾙﾀﾞの履歴日数制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubDlogDayLimit()

    Dim dtmRef  As Date
    Dim lngVal1 As Long
    Dim lngVal2 As Long
    Dim strDate As String
    Dim strPath As String
    Dim pList   As New StringListClass
    
    
    If Not mtypConfig.typDllLog.blnSw Then
        Exit Sub    ' 非稼動
    End If
    
    If mtypConfig.typDllLog.intHis = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dtmRef = DateAdd("d", ((mtypConfig.typDllLog.intHis + 1) * -1), Now())
    strDate = Format(dtmRef, "YYYYMMDD")
    lngVal1 = mclsOpal.CLngDef(strDate, -1)
    If lngVal1 < 0 Then
        Exit Sub    ' 制限値が無効
    End If
    
    strPath = mtypConfig.typDllLog.strRoot
    Call mclsOpal.DirectoryListUp(strPath, pList)
    
    Do While 0 < pList.Count
        lngVal2 = mclsOpal.CLngDef(pList.Strings(0), -1)
        If 0 <= lngVal2 And lngVal2 <= lngVal1 Then
            strPath = mtypConfig.typDllLog.strRoot & "\" & pList.Strings(0)
            Call zsubLog("SessionUnit.zsubDlogDayLimit: DLL Event log recording Drive history Delete folder by limit Limit [" & strPath & "]")
            If Not mclsOpal.DeleteTreeEx(strPath) Then
                Call zsubLog("SessionUnit.zsubDlogDayLimit: DLL event log folder can not be deleted [" & strPath & "]", True)
            End If
        End If
        Call pList.Delete(0)
    Loop

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubDlogFreeLimit
' 機  能：DLLｲﾍﾞﾝﾄﾛｸﾞ書込みﾄﾞﾗｲﾌﾞの残り容量制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubDlogFreeLimit()

    Dim dblAns      As Double
    Dim dblMax      As Double
    Dim strPath     As String
    Dim pList       As New StringListClass
    
    
    If Not mtypConfig.typDllLog.blnSw Then
        Exit Sub    ' 非稼動
    End If
    
    If FmintCapaLimit = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dblMax = (CDbl(FmintCapaLimit) * 1024# * 1024# * 1024#)
    
    dblAns = mclsOpal.GetDriveFreeByte(mtypConfig.typDllLog.strRoot)
    If dblAns = 0 Then
        Call zsubLog("SessionUnit.zsubDlogFreeLimit: DLL event log recording drive remaining capacity acquisition impossible [" & mtypConfig.typDllLog.strRoot & "]", True)
        Exit Sub
    End If
    
    If dblMax < dblAns Then
        Exit Sub    ' 残り容量が勝っている
    End If
    
    
    ' 最も古い物から 1ﾌｫﾙﾀﾞ分 削除して再帰的にﾁｪｯｸさせる
    strPath = mtypConfig.typDllLog.strRoot
    Call mclsOpal.DirectoryListUp(strPath, pList)
    Call pList.Sort     ' ← ﾃﾞｨﾚｸﾄﾘ名ﾘｽﾄをｿｰﾄする事で最も古いﾃﾞｨﾚｸﾄﾘ名が先頭に来ます
    
    strPath = mtypConfig.typDllLog.strRoot & "\" & pList.Strings(0)
    Call zsubLog("SessionUnit.zsubDlogFreeLimit: DLL event log recording Remove folder by remaining drive capacity limit [" & strPath & "]")
    If Not mclsOpal.DeleteTreeEx(strPath) Then    ' ← ﾃﾞｨﾚｸﾄﾘ名ﾘｽﾄの先頭(最も古い)から1個削除します。
        Call zsubLog("SessionUnit.zsubDlogFreeLimit: DLL event log folder can not be deleted [" & strPath & "]", True)
        Exit Sub
    End If
    
    ' 再帰呼出(ﾘﾐｯﾄ以下なら戻ってくるが、ﾘﾐｯﾄを超えていると更に再帰的に次を呼び出す)
    Call zsubDlogFreeLimit
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubBlogDayLimit
' 機  能：DLLﾊﾞｲﾅﾘﾛｸﾞ書込みﾌｫﾙﾀﾞの履歴日数制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubBlogDayLimit()

    Dim dtmRef  As Date
    Dim lngVal1 As Long
    Dim lngVal2 As Long
    Dim strDate As String
    Dim strPath As String
    Dim pList   As New StringListClass
    
    
    If Not mtypConfig.typBinLog.blnSw Then
        Exit Sub    ' 非稼動
    End If
    
    If mtypConfig.typBinLog.intHis = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dtmRef = DateAdd("d", ((mtypConfig.typBinLog.intHis + 1) * -1), Now())
    strDate = Format(dtmRef, "YYYYMMDD")
    lngVal1 = mclsOpal.CLngDef(strDate, -1)
    If lngVal1 < 0 Then
        Exit Sub    ' 制限値が無効
    End If
    
    strPath = mtypConfig.typBinLog.strRoot
    Call mclsOpal.DirectoryListUp(strPath, pList)
    
    Do While 0 < pList.Count
        lngVal2 = mclsOpal.CLngDef(pList.Strings(0), -1)
        If 0 <= lngVal2 And lngVal2 <= lngVal1 Then
            strPath = mtypConfig.typBinLog.strRoot & "\" & pList.Strings(0)
            Call zsubLog("SessionUnit.zsubBlogDayLimit: DLL binary log recording drive history days delete folder limit [" & strPath & "]")
            If Not mclsOpal.DeleteTreeEx(strPath) Then
                Call zsubLog("SessionUnit.zsubBlogDayLimit: DLL binary log folder can not be deleted [" & strPath & "]", True)
            End If
        End If
        Call pList.Delete(0)
    Loop

End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogClass
' 入   力：ｲﾍﾞﾝﾄﾛｸﾞｸﾗｽへの参照を受け取る
' ===========================================================================
Public Property Set LogClass(ByRef lptrEvtLog As EventsLogClass)

    Set FmclsLog = Nothing
    Set FmclsLog = lptrEvtLog
    
    If Not (lptrEvtLog Is Nothing) Then
        Call zsubLog("SessionUnit.LogClass: undertaking reference to log class")
    Else
        Call zsubLog("SessionUnit.LogClass: reference release to log class")
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：OwnerForm
' 出   力：ｾｯｼｮﾝのｵｰﾅｰ画面を取得する
' ===========================================================================
Public Property Get OwnerForm() As Form

    Set OwnerForm = FmclsOwner
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status_Connect
' 出   力：ｾｯｼｮﾝの接続ｽﾃｰﾀｽを取得する
' ===========================================================================
Public Property Get Status_Connect() As E_SessionConnectStatus

    Dim lngAns      As Long
    Dim lngValue    As Long
    Dim enmRet      As E_SessionConnectStatus
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    enmRet = E_SessionConnectStatus.eSCS_DisConnect
    
    If mlngHndlSession = 0 Then
        GoTo ExitFunc
    End If
    
    ' 接続状態ｺｰﾄﾞを取得
    If mtypConfig.blnType Then
        lngAns = HcislGetConnectStatus(mlngHndlSession, lngValue)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            GoTo ExitFunc
        End If

        ' 状態ｺｰﾄﾞにより戻値を振り分けて返す
        Select Case lngValue
            Case 1:     enmRet = E_SessionConnectStatus.eSCS_WaitEstablish
            Case 2:     enmRet = E_SessionConnectStatus.eSCS_Connected
            Case Else:  enmRet = E_SessionConnectStatus.eSCS_DisConnect
        End Select
    
    Else
    
        lngAns = ScislGetConnectStatus(mlngHndlSession, lngValue)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            GoTo ExitFunc
        End If
    
        ' 状態ｺｰﾄﾞにより戻値を振り分けて返す
        Select Case lngValue
            Case 1:     enmRet = E_SessionConnectStatus.eSCS_Connected
            Case Else:  enmRet = E_SessionConnectStatus.eSCS_DisConnect
        End Select
    
    End If
    
ExitFunc:
    On Error GoTo 0
    Status_Connect = enmRet
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status_Operate
' 出   力：ｾｯｼｮﾝの動作ｽﾃｰﾀｽを取得する
' ===========================================================================
Public Property Get Status_Operate() As E_SessionOperateStatus

    Status_Operate = FmenmOpeStatus
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status_Selected
' 出   力：HSMSｾｯｼｮﾝのｾﾚｸﾄｽﾃｰﾀｽを取得する
' ===========================================================================
Public Property Get Status_Selected() As E_SessionSelectStatus

    Dim lngAns  As Long
    Dim lngVal  As Long
    Dim enmRet  As E_SessionSelectStatus
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    enmRet = E_SessionSelectStatus.eSSS_Deselect
    
    If mlngHndlSession = 0 Then
        GoTo ExitFunc
    End If
    
    ' ｾﾚｸﾄ状態ｺｰﾄﾞを取得
    If mtypConfig.blnType Then
        lngAns = HcislGetSelectStatus(mlngHndlSession, lngVal)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            GoTo ExitFunc
        End If

        ' 状態ｺｰﾄﾞにより戻値を振り分けて返す
        Select Case lngVal
            Case 1:     enmRet = E_SessionSelectStatus.eSSS_Select
            Case Else:  enmRet = E_SessionSelectStatus.eSSS_Deselect
        End Select
    
    Else
        ' fix_op SECSの場合、ここで接続中はｾﾚｸﾄとみなす方法も検討
    End If
    
ExitFunc:
    On Error GoTo 0
    Status_Selected = enmRet
End Property

' ---------------------------------------------------------------------------
' 関数名：zsubErrorRaise
' 機  能：ｴﾗｰ内部発報処理
' 引  数：Long    : ｴﾗｰ番号
'         String  : ｴﾗｰﾒｯｾｰｼﾞ和文
'         String  : ｴﾗｰﾒｯｾｰｼﾞ英文
'         String  : ｴﾗｰ機能名
' ---------------------------------------------------------------------------
Private Sub zsubErrorRaise(ByVal lngErr As Long, _
                           ByVal strErrJ As String, _
                           ByVal strErrE As String, _
                           ByVal strFunc As String)

    FmlngErrNum = lngErr
    If FmlngLMode = 0 Then
        FmstrErrMsg = Trim(strErrJ)
    Else
        FmstrErrMsg = Trim(strErrE)
    End If
    FmstrErrProc = mtypConfig.strName & "." & Trim(strFunc)
    
    Call zsubLog("zsubErrorRaise calling: 'ErrNum=" & Trim(CStr(lngErr)) & "' 'ErrProc=" & ErrProc & "' 'ErrMsg=" & ErrMsg & "'")
    
    Call Err.Raise(FmlngErrNum, FmstrErrProc, FmstrErrMsg)
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrMsg
' 出   力：最新ｴﾗｰﾒｯｾｰｼﾞの記憶文字列
' ===========================================================================
Public Property Get ErrMsg() As String

    ErrMsg = FmstrErrMsg
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrNum
' 出   力：最新ｴﾗｰ番号の記憶値
' ===========================================================================
Public Property Get ErrNum() As Long

    ErrNum = FmlngErrNum
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrProc
' 出   力：最新ｴﾗｰ発生ﾌﾟﾛｼｰｼﾞｬ名の記憶文字列
' ===========================================================================
Public Property Get ErrProc() As String

    ErrProc = FmstrErrProc
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 出   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Get LanguageMode() As Long

    LanguageMode = FmlngLMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 入   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Let LanguageMode(ByVal lngMode As Long)

    FmlngLMode = lngMode
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾛｸﾞ引継ぎ処理
' 引  数：String  : ﾒｯｾｰｼﾞ
'         Boolean : ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strLog As String, Optional blnMark As Boolean = False)

    If strLog <> "" Then
        If Not (FmclsLog Is Nothing) Then
            Call FmclsLog.EventLogPut(strLog, blnMark)
        End If
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogEx
' 機  能：ﾛｸﾞ引継ぎ処理
' 引  数：StringListClass : ﾒｯｾｰｼﾞ
'         Boolean         : ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubLogEx(ByRef pList As StringListClass, Optional blnMark As Boolean = False)

    Dim lngLp   As Long
    
    
    If (pList Is Nothing) Then
        Call zsubLog("SessionUnit.zsubLogEx: call by list which can not be referenced", True)
    Else
        If pList.Count < 1 Then
            Call zsubLog("SessionUnit.zsubLogEx: call with empty list", True)
        Else
            If Not (FmclsLog Is Nothing) Then
                Call FmclsLog.EventLogPutEx(pList, blnMark)
            End If
        End If
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubNotifyEvent
' 機  能：ｾｯｼｮﾝ管理処理によって発生した一般ｲﾍﾞﾝﾄを他ﾓｼﾞｭｰﾙへ通知する
' 引  数：E_SessionEventKindStatus : 通知ｲﾍﾞﾝﾄ値
' 戻り値：なし
' 備  考：「他ﾓｼﾞｭｰﾙ」とは、一般的にﾓﾆﾀｰ側のﾓｼﾞｭｰﾙを指す。
'         通知方法はRaiseEvent方式によって実施している。
' ---------------------------------------------------------------------------
Private Sub zsubNotifyEvent(ByVal enmEvt As E_SessionEventKindStatus)

    Dim lngErr  As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    ' 外部ﾓｼﾞｭｰﾙへ通知
    RaiseEvent NotifyEvent(enmEvt)
    
    lngErr = Err.Number
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Call zsubLog("SessionUnit.zsubNotifyEvent: event notification exception event:" & Trim(CStr(enmEvt)) & " Err:" & Trim(CStr(lngErr)), True)
    End If

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubNotifyHandleCreate
' 機  能：ｾｯｼｮﾝ管理処理によって発生したﾒｯｾｰｼﾞｼｰｹﾝｽのﾊﾝﾄﾞﾙ値を他ﾓｼﾞｭｰﾙへ通知する
' 引  数：Long : 通知ﾊﾝﾄﾞﾙ値
' 戻り値：なし
' 備  考：「他ﾓｼﾞｭｰﾙ」とは、一般的にﾓﾆﾀｰ側のﾓｼﾞｭｰﾙを指す。
'         通知方法はRaiseEvent方式によって実施している。
' ---------------------------------------------------------------------------
Private Sub zsubNotifyHandleCreate(ByVal lngHndl As Long)

    Dim lngErr  As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    ' 外部ﾓｼﾞｭｰﾙへ通知
    RaiseEvent NotifyHandleCreate(lngHndl)
    
    lngErr = Err.Number
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Call zsubLog("SessionUnit.zsubNotifyHandleCreate: handle notification exception handle:" & Trim(CStr(lngHndl)) & " Err:" & Trim(CStr(lngErr)), True)
    End If

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubNotifyHandleUpdate
' 機  能：ｾｯｼｮﾝ管理処理によって変化を検出したﾒｯｾｰｼﾞｼｰｹﾝｽのﾊﾝﾄﾞﾙ値を他ﾓｼﾞｭｰﾙへ通知する
' 引  数：Long : 通知ﾊﾝﾄﾞﾙ値
' 戻り値：なし
' 備  考：「他ﾓｼﾞｭｰﾙ」とは、一般的にﾓﾆﾀｰ側のﾓｼﾞｭｰﾙを指す。
'         通知方法はRaiseEvent方式によって実施している。
' ---------------------------------------------------------------------------
Private Sub zsubNotifyHandleUpdate(ByVal lngHndl As Long)

    Dim lngErr  As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    ' 外部ﾓｼﾞｭｰﾙへ通知
    RaiseEvent NotifyHandleUpdate(lngHndl)
    
    lngErr = Err.Number
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Call zsubLog("SessionUnit.zsubNotifyHandleUpdate: handle notification exception handle:" & Trim(CStr(lngHndl)) & " Err:" & Trim(CStr(lngErr)), True)
    End If

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubNotifyMsgMon
' 機  能：ｾｯｼｮﾝ管理処理によって発生した通信内容表示ｲﾍﾞﾝﾄを他ﾓｼﾞｭｰﾙへ通知する
' 引  数：String : 通知ﾃﾞｰﾀ値 ( '|' 記号改行の1ﾗｲﾝﾃｷｽﾄ)
' 戻り値：なし
' 備  考：「他ﾓｼﾞｭｰﾙ」とは、一般的にﾓﾆﾀｰ側のﾓｼﾞｭｰﾙを指す。
'         通知方法はRaiseEvent方式によって実施している。
' ---------------------------------------------------------------------------
Private Sub zsubNotifyMsgMon(ByVal strLine As String)

    Dim lngErr  As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    ' 外部ﾓｼﾞｭｰﾙへ通知
    RaiseEvent NotifyMsgMon(strLine)
    
    lngErr = Err.Number
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Call zsubLog("SessionUnit.zsubNotifyMsgMon: event notification exception Err:" & Trim(CStr(lngErr)), True)
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSequenceControl
' 機  能：ｼｰｹﾝｽｽﾀｯｸの管理
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSequenceControl()

    Dim lngLp   As Long
    Dim lngAns  As Long
    Dim lngNum  As Long
    Dim lngSys  As Long
    Dim blnExec As Boolean
    Dim pSEQ    As MessageSequenceUnit
    Dim pStep   As MessageSequenceStep
    Dim pSFD    As StreamFunctionUnit
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngLp = 0
    Do While (lngLp < mclsSeqStack.Count)
    
        ' ｼｰｹﾝｽの参照
        Set pSEQ = mclsSeqStack.UnitByIndex(lngLp)
        If (pSEQ Is Nothing) Then
            Call zsubLog("SessionUnit.zsubSequenceControl: detect unreferenceable sequence stack", True)
            Exit Do
        End If
        
        ' 状態ﾁｪｯｸ
        If pSEQ.prStep < 0 Or pSEQ.Count <= pSEQ.prStep Then
            Call zsubLog("SessionUnit.zsubSequenceControl: detect/delete sequence whose execution step is unknown [" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & "> ] Step:" & Trim(CStr(pSEQ.prStep)), True)
            Set pSEQ = Nothing
            Call zfunSeqStack_Del(lngLp)
            Exit Do
        End If
        
        ' ｼｰｹﾝｽの処理可否判定
        If pSEQ.prReserve <> 0 Then
            ' 常に可
            blnExec = True
        Else
            ' ON-LINE中のみ  (0:OffLine 1:Attempnt 2:OnLineLocal 6:OnLineRemote)
            If 1 <= Status_LineMode Then
                blnExec = True
            Else
                blnExec = False
            End If
        End If
        
                
        ' 以下、処理中ｼｰｹﾝｽの扱い
        If blnExec Then
        
            ' ｽﾃｯﾌﾟ参照
            Set pStep = pSEQ.StepByIndex(pSEQ.prStep)
            If (pStep Is Nothing) Then
                Call zsubLog("SessionUnit.zsubSequenceControl: detect step which can not be referred to in processing sequence [" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & "> ] Step:" & Trim(CStr(pSEQ.prStep)), True)
                GoTo ExitFunc
            End If
            
            ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ参照
            Set pSFD = pStep.prSFUnit   ' ←は As New ﾒﾝﾊﾞなので必ず参照できる
            
            ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ状態ごとの処理
            Select Case pSFD.Status
            
            
                ' 何も処理されてない使えない状態のﾒｯｾｰｼﾞ
                Case E_SFStatus.est_Void
                
                    ' 特に処理なくそのまま放置
    
    
                ' 待機状態のﾒｯｾｰｼﾞ
                Case E_SFStatus.est_Ready
                    
                    ' 特に処理なくそのまま放置
    
    
                ' 送信着手待機中のﾒｯｾｰｼﾞ
                Case E_SFStatus.est_SendWait
                
                    If Not mtypConfig.blnType Or _
                       Me.Status_Selected = E_SessionSelectStatus.eSSS_Select Then
                       
                        If zfunSdInterLvCheck Then
                            ' 送信着手
                            If (pSFD.Head.FunctionNum Mod 2) <> 0 Then
                                ' 1次ﾒｯｾｰｼﾞ (ｼｽﾃﾑﾊﾞｲﾄ指定なし、自動生成)
                                Call zsubExecSend(pStep)
                            Else
                                If pSEQ.prStep < 1 Then
                                    ' 失敗時はﾛｸﾞ取って既定値対応させる
                                    Call zsubLog("SessionUnit.zsubSequenceControl: target of secondary message First primary message unknown [" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & "> ] Step:" & Trim(CStr(pSEQ.prStep)) & " SFD:" & pSFD.Name, True)
                                    lngSys = 0
                                Else
                                    lngNum = (pSEQ.prStep - 1)
                                    lngSys = pSEQ.StepByIndex(lngNum).prSFUnit.Head.SystemByte
                                End If
                                Call zsubExecSend(pStep, lngSys)
                            End If
                        Else
                            ' ｲﾝﾀｰﾘｰﾌﾞ回避中
                        End If
                    Else
                        ' HSMSかつ非ｾﾚｸﾄの場合、送信に着手しない
                    End If
                    
                
                ' ﾌﾟﾗｲﾏﾘ受信待機中
                Case E_SFStatus.est_RecvWait
                
                    If 0 < pSEQ.TimerSeq.Limit Then
                        If pSEQ.TimerSeq.Status Then
                            ' ﾌﾟﾗｲﾏﾘ待ち時間切れ(T9)を通知してﾄﾗﾝｻﾞｸｼｮﾝを失敗させる
                            Call pSFD.StatusSet(E_SFStatus.est_RecvTimeOut)
                            Call zsubNotifyHandleUpdate(pSEQ.prHandle)
                        End If
                    End If
                
                
                ' ﾌﾟﾗｲﾏﾘ受信ﾀｲﾑｱｳﾄの事後
                Case E_SFStatus.est_RecvTimeOut
                
                    ' 特に処理なくそのまま放置 (ｼｰｹﾝｽ監視側では歩進させず、ｲﾍﾞﾝﾄﾓｼﾞｭｰﾙ側で処理させるから)
                
                
                ' 送信処理中(まだ送信完了してない)
                Case E_SFStatus.est_SendExec
                    
                    ' 応答待ちﾀｲﾏｰをﾘｾｯﾄし続ける
                    Call pSFD.ReplyTimer.Reset
    
    
                ' 応答待機中
                Case E_SFStatus.est_WaitReply
                    
                    ' T3ﾀｲﾑｱｳﾄにより例外処理を発動させる
                    ' 通常、DLLからのｲﾍﾞﾝﾄにて先に処理される為、ここでT3超過対象を検出する事は稀であるが、
                    ' 例外的に発生した場合の処理が必要
                    If pSFD.ReplyTimer.Status Then
                        Call zsubEvtT3Over(pSEQ.prHandle, pSFD)
                    End If
                    
                    
                ' ﾄﾗﾝｻﾞｸｼｮﾝ正常終了
                Case E_SFStatus.est_Complete
                    
                    ' 特に処理なくそのまま放置 (ｼｰｹﾝｽ監視側では歩進させず、ｲﾍﾞﾝﾄﾓｼﾞｭｰﾙ側で処理させるから)
    
    
                ' 送信失敗
                Case E_SFStatus.est_SendAbort
    
                    ' 失敗した事実を通知
                    Call zsubNotifyHandleUpdate(pSEQ.prHandle)
                    
                
                ' 応答待ちT3超過
                Case E_SFStatus.est_ReplyTimeOut
                    
                    ' 当該ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝは失敗とする
                    Call pSFD.StatusSet(E_SFStatus.est_TransactionFail)
    
    
                ' 受信ﾃﾞｰﾀ不正
                Case E_SFStatus.est_RecvAbort
                    ' S9F7の発行
                    lngAns = ExecDispatchS9TypeA(7, pSFD.Head)
                    If lngAns <> 0 Then
                        ' 失敗時はﾛｸﾞのみ取っておく
                        Call zsubLog("SessionUnit.zsubSequenceControl: S9F7 can not be generated [" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pSFD.Head.StreamNum)) & "f" & Trim(CStr(pSFD.Head.FunctionNum)), True)
                    End If
                    Call pSFD.StatusSet(E_SFStatus.est_TransactionFail)
    
    
                ' ﾄﾗﾝｻﾞｸｼｮﾝ失敗終了
                Case E_SFStatus.est_TransactionFail
                
                    ' 特に処理なくそのまま放置 (ｼｰｹﾝｽ監視側では歩進させず、ｲﾍﾞﾝﾄﾓｼﾞｭｰﾙ側で処理させるから)
                
            
                ' 未知の状態
                Case Else
                
                    ' ﾛｸﾞを取っておき、ｽﾃｰﾀｽを無効値へ戻す
                    Call zsubLog("SessionUnit.zsubSequenceControl: unknown SF status detection" & Trim(CStr(pSFD.Head.StreamNum)) & "f" & Trim(CStr(pSFD.Head.FunctionNum)) & "status:" & Trim(CStr(CLng(pSFD.Status))), True)
                    Call pSFD.StatusSet(E_SFStatus.est_Void)
                    
                    
            End Select
        
            Set pSFD = Nothing
            Set pStep = Nothing
            
        End If
        
        Set pSEQ = Nothing
    
        lngLp = lngLp + 1
    Loop
    
    
ExitFunc:
    On Error GoTo 0
    Set pSFD = Nothing
    Set pStep = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call zsubLog("SessionUnit.zsubSequenceControl: sequence processing error [[" & Err.Source & "," & Trim(CStr(Err.Number)) & "," & Err.Description & "]", True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSessionHsmsControl
' 機  能：HSMS型ｾｯｼｮﾝの管理
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSessionHsmsControl()

    Dim lngAns      As Long
    Dim lngEvc      As Long
    Dim lngLen      As Long
    Dim lngEvtCount As Long
    Dim lngStackPos As Long
    Dim intCount    As Integer
    Dim blnCompFlag As Boolean
    Dim strMbcId    As String
    Dim strLogMbc   As String
    Dim enmEvc      As E_HCI_EBC_STATUS
    Dim enmCS       As E_SessionConnectStatus
    
    
    ' ｲﾍﾞﾝﾄ数の取得
    lngAns = HcislGetEventCount(mlngHndlSession, lngEvtCount)
    If lngAns <> DEF_HCI_RESULT_SUCCESS Then
        Call zsubLog("SessionUnit.zsubSessionHsmsControl :HcislGetEventCount function error: " & pfunCnvHsmsSessionResult(lngAns), True)
        lngEvtCount = 0
    End If

    ' DLLからの取得ﾙｰﾌﾟ
    intCount = 0
    Do
        If lngEvtCount <= mclsEvtStack.Count Then
            Exit Do
        End If

        ' ｲﾍﾞﾝﾄを取り出す
        strMbcId = Space(20)
        lngAns = HcislGetEventData(mlngHndlSession, mclsEvtStack.Count, lngEvc, strMbcId, Len(strMbcId))
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zsubSessionHsmsControl: HcislGetEventData function error: " & pfunCnvHsmsSessionResult(lngAns), True)
            Exit Do
        End If

        ' MBCIDの成型
        lngLen = InStr(1, strMbcId, Chr(0), vbTextCompare)
        If 1 < lngLen Then
            strMbcId = Left(strMbcId, (lngLen - 1))
        End If

        ' ﾛｸﾞる
        Call zsubLog("SessionUnit.zsubSessionHsmsControl:ADD:EVC-" & Right("00000000" & Trim(Hex(lngEvc)), 8) & ":MBCID-[" & Left(strMbcId, 16) & "]")

        ' ｽﾀｯｸを増やす
        lngAns = zfunEvtStack_Add(lngEvc, strMbcId)
        If lngAns <> 0 Then
            Call zsubLog("SessionUnit.zsubSessionHsmsControl: session event can not be stored, stack generation error", True)
            Exit Do
        End If

        intCount = intCount + 1
        If 200 < intCount Then
            Call zsubLog("SessionUnit.zsubSessionHsmsControl: session event acquisition loop exception occurrence", True)
            Exit Do     ' 不具合時の無限ﾙｰﾌﾟ化防止
        End If
    Loop


    ' ｽﾀｯｸ処理ﾙｰﾌﾟ
    lngStackPos = 0
    Do While lngStackPos < mclsEvtStack.Count

        blnCompFlag = mclsEvtStack.Unit(lngStackPos).prComplete

        If Not mclsEvtStack.Unit(lngStackPos).prConfirm Then

            strLogMbc = "Processing Stack:MBCID-["
            
            strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
            If Trim(strMbcId) <> "" Then
                strLogMbc = strLogMbc & Left(strMbcId, 16) & "]"
            Else
                strLogMbc = strLogMbc & String(16, "-") & "]"
            End If

            lngEvc = mclsEvtStack.Unit(lngStackPos).prEventCode

            ' ｲﾍﾞﾝﾄ値をｲﾍﾞﾝﾄ種列挙定数に変換
            enmEvc = pfunCnvHsmsEventCode(lngEvc)

            ' ｲﾍﾞﾝﾄ種による処理
            Select Case enmEvc

                ' 接続ﾀｲﾑｱｳﾄ
                Case E_HCI_EBC_STATUS.eHci_EBC_ConnectTimeout
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": connection timeout:", True)
                    Call zsubEvtTCOver(lngStackPos)

                ' 接続完了
                Case E_HCI_EBC_STATUS.eHci_EBC_Connect
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": connection completed")
                    Call zsubEvtConnect(lngStackPos)

                ' 切断完了
                Case E_HCI_EBC_STATUS.eHci_EBC_Disconnect
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": disconnection complete")
                    Call zsubEvtDisconnect(lngStackPos)

                ' ｾﾚｸﾄ完了
                Case E_HCI_EBC_STATUS.eHci_EBC_Selected
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": select completed")
                    Call zsubEvtSelect(lngStackPos, 9)

                ' 非ｾﾚｸﾄ完了
                Case E_HCI_EBC_STATUS.eHci_EBC_Deselected
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": non select completion")
                    Call zsubEvtDeselect(lngStackPos, 9)

                ' 応答ﾒｯｾｰｼﾞをT3以内に受信できなかった
                Case E_HCI_EBC_STATUS.eHci_EBC_RecvT3over
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": waiting to receive T3 exceeded", True)
                    Call zsubEvtT3Over(lngStackPos)

                ' T3以内に応答ﾒｯｾｰｼﾞを返信しなかった
                Case E_HCI_EBC_STATUS.eHci_EBC_SendT3over
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": waiting for transmission T3 exceeded", True)
                    ' fix_op 返信忘れの処理が必要な場合、以下のﾌﾗｸﾞ操作の代わりに別の処理を実施する
                    blnCompFlag = True

                ' T5 超過
                Case E_HCI_EBC_STATUS.eHci_EBC_T5over
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": T5 exceeded")
                    Call zsubEvtT5Over(lngStackPos)

                ' 応答ﾒｯｾｰｼﾞをT6以内に受信できなかった
                Case E_HCI_EBC_STATUS.eHci_EBC_RecvT6over
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": waiting to receive T6 exceeded", True)
                    Call zsubEvtT6Over(lngStackPos)

                ' T6以内に応答ﾒｯｾｰｼﾞを返信しなかった
                Case E_HCI_EBC_STATUS.eHci_EBC_SendT6over
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": waiting for transmission T6 exceeded", True)
                    ' fix_op 処理が必要な場合、以下のﾌﾗｸﾞ操作の代わりに別の処理を実施する
                    blnCompFlag = True

                ' T7 超過
                Case E_HCI_EBC_STATUS.eHci_EBC_T7over
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": T7 exceeded", True)
                    Call zsubEvtT7Over(lngStackPos)

                ' T8 超過
                Case E_HCI_EBC_STATUS.eHci_EBC_T8over
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": T8 exceeded", True)
                    Call zsubEvtT8Over(lngStackPos)

                ' 送信完了監視ﾀｲﾏｰ超過
                Case E_HCI_EBC_STATUS.eHci_EBC_SendLimitTimeOver
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": transmission completion monitoring timer exceeded", True)
                    Call zsubEvtSendComp(lngStackPos, 2)

                ' 不正ﾍｯﾀﾞ受信
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_HeadNg
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": invalid header reception", True)
                    Call zsubEvtRecvNG(lngStackPos, 0)

                ' 受信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_TooLong
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": invalid reception data length", True)
                    Call zsubEvtRecvDLN(lngStackPos)

                ' 未定義制御ﾒｯｾｰｼﾞを受信、ｴﾗｰではなくSEMI2004の時点で定義されてないものを受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_ReserveSType
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": receive undefined control message", True)
                    Call zsubEvtRecvNG(lngStackPos, 3)

                ' ｾﾚｸﾄ要求を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectReq
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": receive select request")
                    Call zsubEvtSelect(lngStackPos, 1)

                ' ｾﾚｸﾄ応答を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectAck
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": select response reception")
                    Call zsubEvtSelect(lngStackPos, 3)

                ' ｾﾚｸﾄ拒否を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectNak
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": select reject reception")
                    Call zsubEvtSelect(lngStackPos, 5)

                ' 非ｾﾚｸﾄ要求を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectReq
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": nonselect request reception")
                    Call zsubEvtDeselect(lngStackPos, 1)

                ' 非ｾﾚｸﾄ応答を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectAck
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": nonselect response reception")
                    Call zsubEvtDeselect(lngStackPos, 3)

                ' 非ｾﾚｸﾄ拒否を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectNak
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": nonselect reject reception")
                    Call zsubEvtDeselect(lngStackPos, 5)

                ' ｾﾊﾟﾚｰﾄ通知を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_Separate
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": separate notification received")
                    Call zsubEvtSeparate(lngStackPos, 1)

                ' ﾘﾝｸﾁｪｯｸ要求を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_LinkReq
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": receive link check request")
                    Call zsubEvtLinkCheck(lngStackPos, 1)

                ' ﾘﾝｸﾁｪｯｸ応答を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_LinkRsp
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": link check response reception")
                    Call zsubEvtLinkCheck(lngStackPos, 3)

                ' ﾘｼﾞｪｸﾄ通知を受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_Reject
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": receive notification of rejection")
                    Call zsubEvtReject(lngStackPos, 1)

                ' ｾｯｼｮﾝ不一致ﾒｯｾｰｼﾞを受信
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SessionNg
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": invalid session ID reception", True)
                    Call zsubEvtRecvUDN(lngStackPos)

                ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の受信ﾒｯｾｰｼﾞと重複
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SysByteNg
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": duplicate system byte reception", True)
                    Call zsubEvtRecvComp(lngStackPos, 1)

                ' いきなり二次ﾒｯｾｰｼﾞを受けた
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_ReplyFirst
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": receive only secondary message", True)
                    Call zsubEvtRecvComp(lngStackPos, 1)

                ' 未定義ｽﾄﾘｰﾑ受信
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_UnrecognizedStream
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": receive undefined stream", True)
                    Call zsubEvtRecvUSN(lngStackPos)

                ' 未定義ﾌｧﾝｸｼｮﾝ受信
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_UnrecognizedFunction
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": receiving undefined function", True)
                    Call zsubEvtRecvUFN(lngStackPos)

                ' ﾒｯｾｰｼﾞを正常に受信した
                Case E_HCI_EBC_STATUS.eHci_EBC_RCV_MSG_Normal
                    Call zsubEvtRecvComp(lngStackPos)

                ' 不正ﾍｯﾀﾞを送信しようとした(ﾚﾝｸﾞｽとﾎﾞﾃﾞｨが一致しない等)
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_HeadNg
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": illegal header transmission", True)
                    Call zsubEvtSendComp(lngStackPos, 2)

                ' 送信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_TooLong
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": invalid transmission data length", True)
                    Call zsubEvtSendComp(lngStackPos, 2)

                ' 未定義制御ﾒｯｾｰｼﾞを送信、ｴﾗｰではなくSEMI2004の時点で定義されてないものを送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_ReserveSType
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": undefined control message transmission", True)
                    ' fix_op 処理が必要な場合、以下のﾌﾗｸﾞ操作の代わりに別の処理を実施する
                    blnCompFlag = True

                ' ｾﾚｸﾄ要求を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_SelectReq
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": send select request")
                    Call zsubEvtSelect(lngStackPos, 0)

                ' ｾﾚｸﾄ応答を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_SelectAck
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": send select response")
                    Call zsubEvtSelect(lngStackPos, 2)

                ' ｾﾚｸﾄ拒否を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_SelectNak
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": select reject transmission")
                    Call zsubEvtSelect(lngStackPos, 4)

                ' 非ｾﾚｸﾄ要求を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectReq
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": send non select request")
                    Call zsubEvtDeselect(lngStackPos, 0)

                ' 非ｾﾚｸﾄ応答を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectAck
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": non-select response transmission")
                    Call zsubEvtDeselect(lngStackPos, 2)

                ' 非ｾﾚｸﾄ拒否を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectNak
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": nonselect reject send")
                    Call zsubEvtDeselect(lngStackPos, 4)

                ' ｾﾊﾟﾚｰﾄ通知を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_Separate
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": separate notification sent")
                    Call zsubEvtSeparate(lngStackPos, 0)

                ' ﾘﾝｸﾁｪｯｸ要求を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_LinkReq
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": send link check request")
                    Call zsubEvtLinkCheck(lngStackPos, 0)

                ' ﾘﾝｸﾁｪｯｸ応答を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_LinkRsp
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": link check response transmission")
                    Call zsubEvtLinkCheck(lngStackPos, 2)

                ' ﾘｼﾞｪｸﾄ通知を送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_Reject
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": send reject notification")
                    Call zsubEvtReject(lngStackPos, 0)

                ' ｾｯｼｮﾝ不一致ﾒｯｾｰｼﾞを送信
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_SessionNg
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": sending unauthorized session ID", True)
                    Call zsubEvtSendComp(lngStackPos, 1)

                ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の送信ﾒｯｾｰｼﾞと重複
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_SysByteNg
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": duplicate system byte transmission", True)
                    Call zsubEvtSendComp(lngStackPos, 1)

                ' いきなり二次ﾒｯｾｰｼﾞを送った
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_ReplyFirst
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": only send secondary messages", True)
                    Call zsubEvtSendComp(lngStackPos, 1)

                ' ﾒｯｾｰｼﾞを正常に送信した
                Case E_HCI_EBC_STATUS.eHci_EBC_SND_MSG_Normal
                    Call zsubEvtSendComp(lngStackPos, 0)

                ' その他ｴﾗｰ
                Case E_HCI_EBC_STATUS.eHci_EBC_InternalError
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": DLL internal errorｰ"", True)
                    blnCompFlag = True

                ' ﾒﾓﾘｰ不足
                Case E_HCI_EBC_STATUS.eHci_EBC_WorkMemoryEnough
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": insufficient working memory", True)
                    blnCompFlag = True

                ' 未定義ｲﾍﾞﾝﾄ
                Case Else
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl:" & strLogMbc & ": undefined event", True)
                    ' fix_op 処理が必要な場合、以下のﾌﾗｸﾞ操作の代わりに別の処理を実施する
                    blnCompFlag = True

            End Select

            mclsEvtStack.Unit(lngStackPos).prConfirm = True
            If blnCompFlag Then
                mclsEvtStack.Unit(lngStackPos).prComplete = True
            End If

        End If

        lngStackPos = lngStackPos + 1

    Loop


    ' ｽﾀｯｸ開放ﾙｰﾌﾟ
    enmCS = Me.Status_Connect
    lngStackPos = 0
    Do While lngStackPos < mclsEvtStack.Count

        If mclsEvtStack.Unit(lngStackPos).prComplete Then

            ' ﾛｸﾞる
            Call zsubLog("SessionUnit.zsubSessionHsmsControl:DEL:EVC-" & Right("00000000" & Trim(Hex(lngEvc)), 8) & ":MBCID-[" & Left(mclsEvtStack.Unit(lngStackPos).prMbcID, 16) & "]")

            If lngStackPos < lngEvtCount Then
                lngAns = HcislDelEventData(mlngHndlSession, lngStackPos)
            Else
                Call zsubLog("SessionUnit.zsubSessionHsmsControl: session event deletion loop exception occurrence", True)
                lngAns = 0
            End If

            If lngAns = 0 Then
                lngAns = zfunEvtStack_Del(lngStackPos)
                If lngAns = 0 Then
                    ' 1ｽﾀｯｸ消滅
                Else
                    ' ｽﾀｯｸ削除失敗 (実際は理論的に生じないが、生じてしまうとこれに対する対処方法が無いのでﾛｸﾞって継続)
                    Call zsubLog("SessionUnit.zsubSessionHsmsControl: event stack release error", True)
                End If
            Else
                Call zsubLog("SessionUnit.zsubSessionHsmsControl: HcislDelEventData function error: " & pfunCnvHsmsSessionResult(lngAns), True)
                lngStackPos = lngStackPos + 1
            End If
        Else
            lngStackPos = lngStackPos + 1
        End If

    Loop
    
    
    ' ﾘﾝｸ確認WDT判定
    If 0 < mtypConfig.typHsmsSet.lngTimerLink Then
        If mclsLinkWdt.Status Then
            ' ﾀｲﾐﾝｸﾞ来たる
            If Me.Status_Selected = E_SessionSelectStatus.eSSS_Select Then
                Call Me.ExecLinkCheck
            End If
            Call mclsLinkWdt.Reset
        End If
    End If
    
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtConnect
' 機  能：接続完了ｲﾍﾞﾝﾄの処理
' 引  数：Long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtConnect(ByVal lngStackPos As Long)

    Dim lngAns  As Long
    Dim blnExec As Boolean
    Dim strLine As String
    
    
    If mtypConfig.blnType Then
        
        ' HSMS型のみ処理が必要
        If Not mtypConfig.typHsmsSet.blnPassiveMode Then
            
            If Not mblnInitFirst Then
                
                ' 通常の接続完了時 (任意に切断して再び接続を実施した場合を含む)
                If mtypConfig.typHsmsSet.intInitType = 2 Then
                    blnExec = True
                    Call zsubLog("SessionUnit.zsubEvtConnect: selected by connection completion")
                Else
                    blnExec = False
                    Call zsubLog("SessionUnit.zsubEvtConnect: wait for connection completion")
                End If
            Else
            
                ' 切断(任意の切断以外の)後の再接続完了時
                If mtypConfig.typHsmsSet.intBreakeType = 2 Then
                    blnExec = True
                    Call zsubLog("SessionUnit.zsubEvtConnect: select by reconnection completion")
                Else
                    blnExec = False
                    Call zsubLog("SessionUnit.zsubEvtConnect: standby due to completion of reconnection")
                End If
            End If
        
            If blnExec Then
                lngAns = HcislExecSelectReq(mlngHndlSession, "")
                If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                    Call zsubLog("SessionUnit.zsubEvtConnect: select transmission error: " & pfunCnvHsmsSessionResult(lngAns), True)
                End If
            End If
        End If
        
    End If
    
    mblnInitFirst = True
    
    ' ﾌﾗｸﾞ処理
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "Connected", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtConnect: history can not be saved", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_ChgConnect)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtDisconnect
' 機  能：切断ｲﾍﾞﾝﾄの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtDisconnect(ByVal lngStackPos As Long)

    Dim lngAns  As Long
    Dim lngVal  As Long
    Dim lngLp   As Long
    Dim strLine As String
    Dim pSEQ    As MessageSequenceUnit
    Dim pStep   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    If mtypConfig.blnType Then
        
        ' HSMS 型
        
        If mtypConfig.typHsmsSet.intBreakeType = 0 Then
            ' 切断時、待機設定
            
            Call zsubLog("SessionUnit.zsubEvtDisconnect: start waiting by cutting")
            
            ' ｾｯｼｮﾝ状態判定
            lngAns = HcislGetSessionReady(mlngHndlSession, lngVal)
            If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.zsubEvtDisconnect: HcislGetSessionReady function error" & pfunCnvHsmsSessionResult(lngAns), True)
                lngVal = 1
            End If
            
            If lngVal <> 0 Then
                Call zsubLog("SessionUnit.zsubEvtDisconnect: HcislExecSessionTerminate implementation")
                lngAns = HcislExecSessionTerminate(mlngHndlSession)
                If lngAns <> DEF_HCI_RESULT_SUCCESS Then
                    Call zsubLog("SessionUnit.zsubEvtDisconnect: session stop failure: " & pfunCnvHsmsSessionResult(lngAns), True)
                End If
            Else
                Call zsubLog("SessionUnit.zsubEvtDisconnect: HcislExecSessionTerminate short")
            End If
        Else
            ' 切断時、T5経過後 再接続
            
            Call zsubLog("SessionUnit.zsubEvtDisconnect: start waiting by cutting, reconnect after T5 has elapsed")
        End If
        
    Else
        
        ' SECS 型
        
        ' ｾｯｼｮﾝ状態判定
        lngAns = ScislGetSessionReady(mlngHndlSession, lngVal)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zsubEvtDisconnect:ScislGetSessionReady function error" & pfunCnvSecsSessionResult(lngAns), True)
            lngVal = 1
        End If
        
        If lngVal <> 0 Then
            Call zsubLog("SessionUnit.zsubEvtDisconnect:ScislExecSessionTerminate implementation")
            lngAns = ScislExecSessionTerminate(mlngHndlSession)
            If lngAns <> DEF_SCI_RESULT_SUCCESS Then
                Call zsubLog("SessionUnit.zsubEvtDisconnect: session stop failure: " & pfunCnvSecsSessionResult(lngAns), True)
            End If
        Else
            Call zsubLog("SessionUnit.zsubEvtDisconnect:ScislExecSessionTerminate short")
        End If
    End If
        
    ' ↓---- 以下の処理は顧客仕様である
    lngLp = 0
    Do While (lngLp < mclsSeqStack.Count)
        Set pSEQ = mclsSeqStack.UnitByIndex(lngLp)
        If Not (pSEQ Is Nothing) Then
            If 0 <= pSEQ.prStep Then
                Set pStep = pSEQ.StepByIndex(pSEQ.prStep)
                If Not (pStep Is Nothing) Then
                    If pStep.prSFUnit.Status = E_SFStatus.est_SendWait Then
                        ' 送信待ち→送信失敗
                        Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendAbort)
                    
                    ElseIf pStep.prSFUnit.Status = E_SFStatus.est_SendExec Then
                        ' 送信中→送信失敗
                        Call pStep.prSFUnit.StatusSet(E_SFStatus.est_SendAbort)
                    
                    ElseIf pStep.prSFUnit.Status = E_SFStatus.est_WaitReply Then
                        ' 応答待ち→T3時間切れ
                        Call pStep.prSFUnit.StatusSet(E_SFStatus.est_ReplyTimeOut)
                        Call zsubNotifyHandleUpdate(pSEQ.prHandle)
                        
                    ElseIf pStep.prSFUnit.Status = E_SFStatus.est_RecvWait Then
                        ' 受信待ち→T9時間切れ
                        Call pStep.prSFUnit.StatusSet(E_SFStatus.est_RecvAbort)
                        Call zsubNotifyHandleUpdate(pSEQ.prHandle)
                    End If
                End If
                Set pStep = Nothing
            End If
        End If
        Set pSEQ = Nothing
        lngLp = lngLp + 1
    Loop
    Call g_clsSemiControl.SetControlMode(E_HostControlStatus.ehcs_ModeLocal)
    If g_clsSemiControl.LineStateSetErrOperate = 1 Then
        Call g_clsSemiControl.SetOnlineMode(E_HostLineStatus.ehls_HostOffLine)
    Else
        Call g_clsSemiControl.SetOnlineMode(E_HostLineStatus.ehls_EqOffLine)
    End If
    ' ↑----
    
    Me.Status_LineMode = 0
    
    ' ﾌﾗｸﾞ処理
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "Disconnect", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtDisconnect: can not save history", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_ChgConnect)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
ExitFunc:
    Set pStep = Nothing
    Set pSEQ = Nothing
    On Error GoTo 0
Exit Sub

ErrFunc:
    Call zsubLog("SessionUnit.zsubEvtDisconnect: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
    GoTo ExitFunc
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtTCOver
' 機  能：接続時間切れの処理
' 引  数：long : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Sub zsubEvtTCOver(ByVal lngStackPos As Long)

    Dim strLine As String


    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", "Connect timeout", , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtTCOver: can not save history", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_ChgConnect)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    Me.Status_Error = 9
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtRecvUDN
' 機  能：不正ﾃﾞﾊﾞｲｽID受信
' 引  数：Long : DLLｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubEvtRecvUDN(ByVal lngStackPos As Long)

    Dim lngAns      As Long
    Dim strMbcId    As String
    Dim strLine     As String
    Dim pHead       As New StreamFunctionHead

    
    ' ﾌﾗｸﾞ処理
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' MBC識別IDの取り出し
    strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
    
    ' 受信ﾒｯｾｰｼﾞﾍｯﾀﾞを取得
    If mtypConfig.blnType Then
        Call pHead.SetHsmsMode
    Else
        Call pHead.SetSecsMode
    End If
    lngAns = pHead.MbcGet(mlngHndlSession, strMbcId)
    If lngAns <> 0 Then
        ' 送信ﾍｯﾀﾞが取得できない不明なｴﾗｰ(代替処理はできない為、継続不可)
        Call zsubLog("SessionUnit.zsubEvtRecvUDN: MBC target message header unknown MBCID: " & strMbcId, True)
        GoTo ExitFunc
    End If
        
    ' この時点で履歴生成
    strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
    strLine = strLine & "Unrecognized device ID"
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvUDN: message history can not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvUDN)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    ' S9F1の発行
    lngAns = ExecDispatchS9TypeA(1, pHead)
    If lngAns <> 0 Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvUDN: S9F1 can not be generated[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
    End If
    
    Me.Status_Error = 901
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtRecvUSN
' 機  能：未定義ｽﾄﾘｰﾑ受信
' 引  数：Long : DLLｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubEvtRecvUSN(ByVal lngStackPos As Long)

    Dim lngAns      As Long
    Dim strMbcId    As String
    Dim strLine     As String
    Dim pHead       As New StreamFunctionHead

    
    ' ﾌﾗｸﾞ処理
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' MBC識別IDの取り出し
    strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
    
    ' 受信ﾒｯｾｰｼﾞﾍｯﾀﾞを取得
    If mtypConfig.blnType Then
        Call pHead.SetHsmsMode
    Else
        Call pHead.SetSecsMode
    End If
    lngAns = pHead.MbcGet(mlngHndlSession, strMbcId)
    If lngAns <> 0 Then
        ' 送信ﾍｯﾀﾞが取得できない不明なｴﾗｰ(代替処理はできない為、継続不可)
        Call zsubLog("SessionUnit.zsubEvtRecvUSN: MBC target message header unknown MBCID: " & strMbcId, True)
        GoTo ExitFunc
    End If
        
    ' この時点で履歴生成
    strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
    strLine = strLine & "Unrecognized stream type"
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvUSN: message history can not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvUSN)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    ' S9F3の発行
    lngAns = ExecDispatchS9TypeA(3, pHead)
    If lngAns <> 0 Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvUSN: S9F3 can not be generated[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
    End If
    
    Me.Status_Error = 903
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtRecvUFN
' 機  能：未定義ﾌｧﾝｸｼｮﾝ受信
' 引  数：Long : DLLｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubEvtRecvUFN(ByVal lngStackPos As Long)

    Dim lngAns      As Long
    Dim strMbcId    As String
    Dim strLine     As String
    Dim pHead       As New StreamFunctionHead

    
    ' ﾌﾗｸﾞ処理
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' MBC識別IDの取り出し
    strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
    
    ' 受信ﾒｯｾｰｼﾞﾍｯﾀﾞを取得
    If mtypConfig.blnType Then
        Call pHead.SetHsmsMode
    Else
        Call pHead.SetSecsMode
    End If
    lngAns = pHead.MbcGet(mlngHndlSession, strMbcId)
    If lngAns <> 0 Then
        ' 送信ﾍｯﾀﾞが取得できない不明なｴﾗｰ(代替処理はできない為、継続不可)
        Call zsubLog("SessionUnit.zsubEvtRecvUFN: MBC target message header unknown MBCID: " & strMbcId, True)
        GoTo ExitFunc
    End If
        
    ' この時点で履歴生成
    strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
    strLine = strLine & "Unrecognized function type"
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvUFN: message history can not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvUFN)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
    ' S9F5の発行
    lngAns = ExecDispatchS9TypeA(5, pHead)
    If lngAns <> 0 Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvUFN: S9F5 can not be generated[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
    End If
    
    Me.Status_Error = 905
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtSelect
' 機  能：ｾﾚｸﾄ系の処理
' 引  数：Long    : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
'         Integer : 状態  0:2:4:送信系 要求・応答・拒否
'                         1:3:5:受信系 要求・応答・拒否
'                         9:完了
' ---------------------------------------------------------------------------
Private Sub zsubEvtSelect(ByVal lngStackPos As Long, ByVal intState As Integer)

    Dim strLine     As String
    Dim strState    As String
    Dim blnEvt      As Boolean
    
    
    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    Call mclsLinkWdt.Reset
    
    blnEvt = False
    
    ' 状態名生成
    Select Case intState
        Case 0:     strState = "Send Select Request"
        Case 1:     strState = "Recv Select Request"
        Case 2:     strState = "Send Select Permit"
        Case 3:     strState = "Recv Select Permit"
        Case 4:     strState = "Send Select Refuse"
        Case 5:     strState = "Recv Select Refuse"
        Case 9:     strState = "Selected":          blnEvt = True
    End Select
        
    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", strState, , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtSelect: can not save history", True)
    End If
    
    If blnEvt Then
        ' ｲﾍﾞﾝﾄ通知
        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_ChgSelect)
    End If
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtDeselect
' 機  能：非ｾﾚｸﾄ系の処理
' 引  数：Long    : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
'         Integer : 状態  0:2:4:送信系 要求・応答・拒否
'                         1:3:5:受信系 要求・応答・拒否
'                         9:完了
' ---------------------------------------------------------------------------
Private Sub zsubEvtDeselect(ByVal lngStackPos As Long, ByVal intState As Integer)

    Dim strLine     As String
    Dim strState    As String
    Dim blnEvt      As Boolean
    
    
    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    blnEvt = False
    
    ' 状態名生成
    Select Case intState
        Case 0:     strState = "Send Deselect Request"
        Case 1:     strState = "Recv Deselect Request"
        Case 2:     strState = "Send Deselect Permit"
        Case 3:     strState = "Recv Deselect Permit"
        Case 4:     strState = "Send Deselect Refuse"
        Case 5:     strState = "Recv Deselect Refuse"
        Case 9:     strState = "Deselected":            blnEvt = True
    End Select
        
    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", strState, , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtDeselect: can not save history", True)
    End If
    
    If blnEvt Then
        ' ｲﾍﾞﾝﾄ通知
        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_ChgSelect)
    End If
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtLinkCheck
' 機  能：ﾘﾝｸﾃｽﾄ系の処理
' 引  数：Long    : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
'         Integer : 状態  0:2:送信系 要求・応答
'                         1:3:受信系 要求・応答
' ---------------------------------------------------------------------------
Private Sub zsubEvtLinkCheck(ByVal lngStackPos As Long, ByVal intState As Integer)

    Dim strLine     As String
    Dim strState    As String
    Dim blnEvt      As Boolean
    
    
    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    blnEvt = False
    
    ' 状態名生成
    Select Case intState
        Case 0:     strState = "Send Link Request"
        Case 1:     strState = "Recv Link Request"
        Case 2:     strState = "Send Link Response"
        Case 3:     strState = "Recv Link Response":    blnEvt = True
    End Select
        
    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", strState, , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtLinkCheck: can not save history", True)
    End If
    
    If blnEvt Then
        ' ｲﾍﾞﾝﾄ通知
        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvLink)
    End If
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtRecvComp
' 機  能：受信完了一括処理
' 引  数：Long : DLLｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ番号
'         Integer : 受信状態 0:正常 1:異常
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubEvtRecvComp(ByVal lngStackPos As Long, Optional ByVal intState As Integer = 0)

    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim lngMsgHndl  As Long
    Dim lngSeqHndl  As Long
    Dim lngStep     As Long
    Dim lngWorkHndl As Long
    Dim lngWorkAns  As Long
    Dim strMbcId    As String
    Dim strLine     As String
    Dim strDlm      As String
    Dim blnReply    As Boolean
    Dim blnTrig     As Boolean
    Dim pSEQ        As MessageSequenceUnit
    Dim pStep       As MessageSequenceStep
    Dim pSFD        As StreamFunctionUnit
    Dim pWorkSFD    As New StreamFunctionUnit
    Dim pHead       As New StreamFunctionHead

    
    blnReply = False
    blnTrig = False
    
    ' ﾌﾗｸﾞ処理
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' MBC識別IDの取り出し
    strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
    
    ' 受信ﾍｯﾀﾞを取得
    If mtypConfig.blnType Then
        Call pHead.SetHsmsMode
    Else
        Call pHead.SetSecsMode
    End If
    lngAns = pHead.MbcGet(mlngHndlSession, strMbcId)
    If lngAns <> 0 Then
        ' 受信ﾍｯﾀﾞが取得できない不明なｴﾗｰ(継続不可)
        Call zsubLog("SessionUnit.zsubEvtRecvComp: MBC subject message header unknown MBCID: " & strMbcId, True)
        GoTo ExitFunc
    End If
    
    
    ' OFF-LINE特定処理  (0:OffLine 1:Attempnt 2:OnLineLocal 6:OnLineRemote)
    If Status_LineMode = 0 Then
        If (pHead.StreamNum = 1 And pHead.FunctionNum = 13) Or (pHead.StreamNum = 1 And pHead.FunctionNum = 14) Then
            ' Establish from HOST. (このまま受信処理を継続させる)
            
        ElseIf (pHead.StreamNum = 1 And pHead.FunctionNum = 2) Then
            ' Establish from HOST. (このまま受信処理を継続させる)
        
        ElseIf (pHead.StreamNum = 1 And pHead.FunctionNum = 17) Then
            ' Request On-Line from HOST. (このまま受信処理を継続させる)
        Else
            ' Abort (s*f0処理へﾘﾀﾞｲﾚｸﾄ)
            
            ' この時点で履歴生成
            strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
            strLine = strLine & "Receive at OFF-LINE"
            If Not mclsMsgHis.HisPut(strLine) Then
                ' 失敗時はﾛｸﾞのみ取っておく
                Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
            End If
            
            ' 表示ｲﾍﾞﾝﾄ通知
            Call zsubNotifyMsgMon(strLine)
        
            Call zsubLog("SessionUnit.zsubEvtRecvComp: the reception is offline: " & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)))
            Call zsubEvtRecvOffLine(lngStackPos)
            GoTo ExitFunc
        End If
        
    End If
    
    
    ' 受信ﾃﾞｰﾀ分解 (判定は後で)
    lngWorkAns = HmiAnalyzeMessage(lngWorkHndl, strMbcId)
    
    ' 受信ﾃﾞｰﾀ分解結果が不正な場合、今ここで判定
    If lngWorkAns <> DEF_HMI_RESULT_SUCCESS Then
        ' 分解不能な場合 ﾛｸﾞを取り、ﾊﾝﾄﾞﾙを無効値に
        Call zsubLog("SessionUnit.zsubEvtRecvComp:HmiAnalyzeMessage function error: " & pfunCnvHsmsMessageResult(lngWorkAns) & "' s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
        If lngWorkHndl <> 0 Then
            Call HmiDeleteMessage(lngWorkHndl)
        End If
        lngWorkHndl = 0
    End If
    
    ' HMIのMBCを開放
    lngAns = HmiCloseMbc(strMbcId)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        ' MBCの開放ができない場合、ﾛｸﾞって続行
        Call zsubLog("SessionUnit.zsubEvtRecvComp: message MBCID [" & strMbcId & "]do not delete: " & pfunCnvHsmsMessageResult(lngAns), True)
    End If

    
    ' ﾘﾌﾟﾗｲ・ﾌﾟﾗｲﾏﾘ判定
    blnReply = ((pHead.FunctionNum Mod 2) = 0)
    
    
    
    ' 応答の場合
    If blnReply Then
        
        ' ｼｽﾃﾑﾊﾞｲﾄにて当該ｼｰｹﾝｽをｻｰﾁ
        Set pSEQ = mclsSeqStack.UnitBySysByte(pHead.SystemByte)
        If (pSEQ Is Nothing) Then
            ' 対象ｼｰｹﾝｽが見つからない不明なｴﾗｰ
            Call zsubLog("SessionUnit.zsubEvtRecvComp: system byte target sequence unknown SysByte:0x" & Right("00000000" & Trim(Hex(pHead.SystemByte)), 4), True)
            GoTo ExitFunc
        End If
        
        ' 当該ｼｰｹﾝｽ中のｽﾃｯﾌﾟをｻｰﾁ
        Set pStep = pSEQ.StepBySysByte(pHead.SystemByte)
        If (pStep Is Nothing) Then
            ' 対象ｽﾃｯﾌﾟが見つからない不明なｴﾗｰ
            Call zsubLog("SessionUnit.zsubEvtRecvComp: target step unknown SysByte:0x" & Right("00000000" & Trim(Hex(pHead.SystemByte)), 4) & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
            GoTo ExitFunc
        End If
        
        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの参照
        Set pSFD = pStep.prSFUnit
        If (pSFD Is Nothing) Then
            ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝが参照できない不明なｴﾗｰ
            Call zsubLog("SessionUnit.zsubEvtRecvComp: target SFD unknown SysByte:0x" & Right("00000000" & Trim(Hex(pHead.SystemByte)), 4) & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
            GoTo ExitFunc
        End If
    
        ' ｽﾃｰﾀｽの確認
        If pSFD.Status <> E_SFStatus.est_WaitReply Then
            ' fix_op 厳密な状態ﾁｪｯｸが不要なら以下を無効化する
            Call zsubLog("SessionUnit.zsubEvtRecvComp: target SFD status mismatch SysByte:0x" & Right("00000000" & Trim(Hex(pHead.SystemByte)), 4) & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & "> SFD:" & pSFD.Name, True)
            GoTo ExitFunc
        End If
            
        ' ｽﾃｰﾀｽの遷移
        If intState = 0 Then
            
            Call pSFD.StatusSet(E_SFStatus.est_TransactionFail)
            
            ' ｱﾎﾞｰﾄﾌｧﾝｸｼｮﾝの判定
            If pHead.FunctionNum = 0 Then
            
                ' この時点で履歴生成
                strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
                strLine = strLine & "Abort function receive"
                If Not mclsMsgHis.HisPut(strLine) Then
                    ' 失敗時はﾛｸﾞのみ取っておく
                    Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
                End If
                
                ' ｲﾍﾞﾝﾄ通知
                Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvAbort)
                Call zsubNotifyHandleUpdate(pSEQ.prHandle)
                            
                ' 表示ｲﾍﾞﾝﾄ通知
                Call zsubNotifyMsgMon(strLine)
                
                ' ｱﾎﾞｰﾄなら、受信以降のｼｰｹﾝｽは遷移させたくないので、受信後の処理は継続せず、ここで打ち切っている)
                GoTo ExitFunc
            End If
        Else
            ' fix_op 応答ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝが一致したものの不正受信だった場合の処理が必要なら、ここで実施
        End If
        
        ' 送信時のｽﾃｯﾌﾟとｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへの参照を外す
        Set pSFD = Nothing
        Set pStep = Nothing
        
        ' 当該ｼｰｹﾝｽ中のｽﾃｯﾌﾟを受信へ
        If pSEQ.prStep < (pSEQ.Count - 1) Then
            pSEQ.prStep = pSEQ.prStep + 1
        Else
            ' ｼｰｹﾝｽｽﾃｯﾌﾟが不足
            Call zsubLog("SessionUnit.zsubEvtRecvComp: incoming step missing" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)) & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
            GoTo ExitFunc
        End If
        
        ' 当該ｼｰｹﾝｽ中の受信ｽﾃｯﾌﾟを参照
        Set pStep = pSEQ.StepByIndex(pSEQ.prStep)
        If (pStep Is Nothing) Then
            ' 受信ｽﾃｯﾌﾟが見つからない不明なｴﾗｰ
            Call zsubLog("SessionUnit.zsubEvtRecvComp: the receiving step is unknown" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)) & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & "> step: " & Trim(CStr(pSEQ.prStep)), True)
            GoTo ExitFunc
        End If
    
    Else
        ' 一次ﾒｯｾｰｼﾞの場合

        ' SF番号にて処理中ｼｰｹﾝｽから当該ｼｰｹﾝｽをｻｰﾁ
        Set pSEQ = Nothing
        Set pStep = Nothing
        lngLp = 0
        Do While (lngLp < mclsSeqStack.Count)
        
            Set pSEQ = mclsSeqStack.UnitByIndex(lngLp)
            If (pSEQ Is Nothing) Then
                ' 処理中ｼｰｹﾝｽなし
                Exit Do
            End If
            
            ' 当該ｼｰｹﾝｽ中のｽﾃｯﾌﾟをｻｰﾁ
            Set pStep = pSEQ.StepBySFNum(pHead.StreamNum, pHead.FunctionNum, lngStep)
            If Not (pStep Is Nothing) Then
                ' ｽﾃｯﾌﾟが見つかった場合、仕掛かり中のｼｰｹﾝｽが存在したという事なので分解ﾃｽﾄを実施
                Call pWorkSFD.Copy(pStep.prSFUnit)
                
                Call pWorkSFD.Clear
                pWorkSFD.MediaType = mtypConfig.blnType
                lngAns = pWorkSFD.ExecAnalyze(lngWorkHndl)
                If lngAns = 0 Then
                    ' 分解がOKならｽﾄﾗｸﾁｬも一致している
                    Exit Do
                Else
                    ' 別のｼｰｹﾝｽから探すため、今回のを放す
                    Call pWorkSFD.Clear
                    Set pSEQ = Nothing
                    Set pStep = Nothing
                End If
            Else
                ' 別のｼｰｹﾝｽから探すため、今回のを放す
                Set pSEQ = Nothing
            End If
            
            lngLp = lngLp + 1
        Loop
            
        If Not (pSEQ Is Nothing) Then
            
            If (pStep Is Nothing) Then
                ' ｼｰｹﾝｽは検出したが対象ｽﾃｯﾌﾟが見つからない矛盾したｴﾗｰ
                Call zsubLog("SessionUnit.zsubEvtRecvComp: target step unknown MBCID: " & strMbcId & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
                GoTo ExitFunc
            End If
            
            ' 検出できたｽﾃｯﾌﾟに合わす
            pSEQ.prStep = lngStep
            
        Else
        
            ' SF番号にてｼｰｹﾝｽﾏｽﾀｰﾘｽﾄからから当該ｼｰｹﾝｽをｻｰﾁ
            Set pSEQ = Nothing
            Set pStep = Nothing
            lngLp = 0
            Do While (lngLp < mclsSeqMaster.Count)
            
                Set pSEQ = mclsSeqMaster.UnitByIndex(lngLp)
                If (pSEQ Is Nothing) Then
                    ' ｼｰｹﾝｽなし
                    Exit Do
                End If
                
                ' 当該ｼｰｹﾝｽ中のｽﾃｯﾌﾟをｻｰﾁ
                Set pStep = pSEQ.StepByIndex(0)
                If Not (pStep Is Nothing) Then
                    If Not pStep.prSFUnit.Head.BitDir Then
                        If pStep.prSFUnit.Head.StreamNum = pHead.StreamNum And _
                           pStep.prSFUnit.Head.FunctionNum = pHead.FunctionNum Then
                            ' ｽﾃｯﾌﾟが見つかった場合、ｼｰｹﾝｽが存在したという事なので分解ﾃｽﾄを実施
                            Call pWorkSFD.Copy(pStep.prSFUnit)
                            
                            Call pWorkSFD.Clear
                            pWorkSFD.MediaType = mtypConfig.blnType
                            lngAns = pWorkSFD.ExecAnalyze(lngWorkHndl)
                            If lngAns = 0 Then
                                ' 分解がOKならｽﾄﾗｸﾁｬも一致している
                                Exit Do
                            Else
                                ' 別のｼｰｹﾝｽから探すため、今回のを放す
                                Call pWorkSFD.Release
                                Set pSEQ = Nothing
                                Set pStep = Nothing
                            End If
                        Else
                            ' 別のｼｰｹﾝｽから探すため、今回のを放す
                            Set pSEQ = Nothing
                            Set pStep = Nothing
                        End If
                    Else
                        ' 別のｼｰｹﾝｽから探すため、今回のを放す
                        Set pSEQ = Nothing
                        Set pStep = Nothing
                    End If
                End If
                
                lngLp = lngLp + 1
            Loop
            Set pStep = Nothing
                
            If Not (pSEQ Is Nothing) Then
            
                ' ｼｰｹﾝｽﾄﾘｶﾞ記憶
                blnTrig = True
                
                ' 処理中ｼｰｹﾝｽの追加実施 (ﾏｽﾀｰﾘｽﾄの登録名と同じ名前の新たなｼｰｹﾝｽﾕﾆｯﾄを生成して、ｼｰｹﾝｽﾊﾝﾄﾞﾙを取得する)
                lngSeqHndl = Me.ExecSequenceCreate(pSEQ.Name)
                If lngSeqHndl < 0 Then
                    ' ｼｰｹﾝｽ追加生成ｴﾗｰ
                    Call zsubLog("SessionUnit.zsubEvtRecvComp: no new sequence generation MBCID: " & strMbcId & "master sequence: " & pSEQ.Name, True)
                    GoTo ExitFunc
                End If
                
                ' ｼｰｹﾝｽの持ち直し
                Set pSEQ = Nothing
                Set pSEQ = Me.ExecSequenceAtach(lngSeqHndl)
                If (pSEQ Is Nothing) Then
                    ' ｼｰｹﾝｽ持ち替えｴﾗｰ
                    Call zsubLog("SessionUnit.zsubEvtRecvComp: generation sequence can not be referred to MBCID: " & strMbcId & "handle" & Trim(CStr(lngSeqHndl)), True)
                    GoTo ExitFunc
                End If
                pSEQ.prReserve = 1
                
                ' 先頭ｽﾃｯﾌﾟｱﾀｯﾁ
                pSEQ.prStep = 0
                Set pStep = pSEQ.StepByIndex(pSEQ.prStep)
                If (pStep Is Nothing) Then
                    ' ｽﾃｯﾌﾟが見つからない不明なｴﾗｰ
                    Call zsubLog("SessionUnit.zsubEvtRecvComp: the previous step is unknown" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)) & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">step: " & Trim(CStr(pSEQ.prStep)), True)
                    GoTo ExitFunc
                End If
            Else
                
                ' SFDﾏｽﾀｰﾘｽﾄの全体から一致判定
                If Not (mclsSFDMaster.UnitBySFN(pHead.StreamNum, pHead.FunctionNum) Is Nothing) Then
                
                    ' 一致ありの場合、SFDが存在したという事なので分解ﾃｽﾄを実施
                    Call pWorkSFD.Copy(mclsSFDMaster.UnitBySFN(pHead.StreamNum, pHead.FunctionNum))
                    Call pWorkSFD.Clear
                    pWorkSFD.MediaType = mtypConfig.blnType
                    lngAns = pWorkSFD.ExecAnalyze(lngWorkHndl)
                    Call pWorkSFD.Release
                    
                    If lngAns = 0 Then
                        ' 分解がOKならｽﾄﾗｸﾁｬも一致している (期待してない時期に正規ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを受信したという事)
                
                        ' この時点で履歴生成
                        strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
                        strLine = strLine & "Receive at Abnormal Scenario"
                        If Not mclsMsgHis.HisPut(strLine) Then
                            ' 失敗時はﾛｸﾞのみ取っておく
                            Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
                        End If
                        
                        ' 一致あり
                        Call zsubLog("SessionUnit.zsubEvtRecvComp: receive SFD is out of sequence s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)) & " SysByte:0x" & Right("00000000" & Trim(Hex(pHead.SystemByte)), 4), True)
                        
                        ' ｲﾍﾞﾝﾄ通知
                        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvUnPlan)
                        
                        ' 表示ｲﾍﾞﾝﾄ通知
                        Call zsubNotifyMsgMon(strLine)
                    
                    Else
                        ' 分解がNGならｽﾄﾗｸﾁｬが不一致の正規ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを受信したという事
                        
                        ' この時点で履歴生成
                        strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
                        strLine = strLine & "Receive data illegal"
                        If Not mclsMsgHis.HisPut(strLine) Then
                            ' 失敗時はﾛｸﾞのみ取っておく
                            Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
                        End If
                        
                        ' ｲﾍﾞﾝﾄ通知
                        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvIDN)
                    
                        ' 表示ｲﾍﾞﾝﾄ通知
                        Call zsubNotifyMsgMon(strLine)
                
                        ' S9F7の発行
                        lngAns = ExecDispatchS9TypeA(7, pHead)
                        If lngAns <> 0 Then
                            ' 失敗時はﾛｸﾞのみ取っておく
                            Call zsubLog("SessionUnit.zsubEvtRecvUFN: S9F5 can not generate[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
                        End If
                        
                    End If
                    
                    GoTo ExitFunc
                Else
                    
                    ' fix_op ※重要※
                    '   既定の動作では、ここで未定義物を検出しているが、
                    '   既定値でOFFのDLL側の持つ S9F3/F5 判定機能をONにして検出する方式を採用した場合、
                    '   DLLへのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄ登録に漏れが無ければ、ここに到達しなくなるのが正常である。
                    '
                    '   DLL側の持つ S9F3/F5 判定機能を有効にしてもここに来る場合は、
                    '   DLLへのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄ登録に漏れがあるという事になるので必ず精密調査を行う事。
                    
                    ' 知らないｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ
                    If mclsSFDMaster.ExistSFN(pHead.StreamNum) Then
                        ' ｽﾄﾘｰﾑ番号はﾋｯﾄあり (という事は、未定義ﾌｧﾝｸｼｮﾝ)
                        
                        ' この時点で履歴生成
                        strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
                        strLine = strLine & "Unrecognized function type"
                        If Not mclsMsgHis.HisPut(strLine) Then
                            ' 失敗時はﾛｸﾞのみ取っておく
                            Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
                        End If
                        
                        ' ｲﾍﾞﾝﾄ通知
                        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvUFN)
                    
                        ' 表示ｲﾍﾞﾝﾄ通知
                        Call zsubNotifyMsgMon(strLine)
                
                        ' S9F5の発行
                        lngAns = ExecDispatchS9TypeA(5, pHead)
                        If lngAns <> 0 Then
                            ' 失敗時はﾛｸﾞのみ取っておく
                            Call zsubLog("SessionUnit.zsubEvtRecvUFN: S9F5 can not generate[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
                        End If
                    Else
                        ' ｽﾄﾘｰﾑ番号すら一致せず (という事は、未定義ｽﾄﾘｰﾑ)
                    
                        ' この時点で履歴生成
                        strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
                        strLine = strLine & "Unrecognized stream type"
                        If Not mclsMsgHis.HisPut(strLine) Then
                            ' 失敗時はﾛｸﾞのみ取っておく
                            Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
                        End If
                        
                        ' ｲﾍﾞﾝﾄ通知
                        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvUSN)
                        
                        ' 表示ｲﾍﾞﾝﾄ通知
                        Call zsubNotifyMsgMon(strLine)
                
                        ' S9F3の発行
                        lngAns = ExecDispatchS9TypeA(3, pHead)
                        If lngAns <> 0 Then
                            ' 失敗時はﾛｸﾞのみ取っておく
                            Call zsubLog("SessionUnit.zsubEvtRecvUSN: S9F3 can not generate[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
                        End If
                    End If
                    ' 未定義 S/F の場合、続きはない
                    GoTo ExitFunc
                End If
            End If
        End If
    End If
    
        
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの参照
    Set pSFD = pStep.prSFUnit
    If (pSFD Is Nothing) Then
        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝが参照できない不明なｴﾗｰ
        Call zsubLog("SessionUnit.zsubEvtRecvComp: target SFD unknown MBCID:｡G" & strMbcId & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">", True)
        GoTo ExitFunc
    End If
    
    ' ｽﾃｰﾀｽの確認
    If blnTrig Then
        If pSFD.Status <> E_SFStatus.est_Ready Then
            ' fix_op 厳密な状態ﾁｪｯｸが不要なら以下を無効化する
            Call zsubLog("SessionUnit.zsubEvtRecvComp: target SFD state mismatch MBCID｡G" & strMbcId & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">｡]trigger｡^SFD｡G" & pSFD.Name, True)
            GoTo ExitFunc
        End If
    Else
        If pSFD.Status <> E_SFStatus.est_Ready And pSFD.Status <> E_SFStatus.est_RecvWait Then
            ' Del. SFD状態チェックを外す ===>
            '' fix_op 厳密な状態ﾁｪｯｸが不要なら以下を無効化する
            'Call zsubLog("SessionUnit.zsubEvtRecvComp: target SFD state mismatch MBCID::" & strMbcId & "standby" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">(待機) SFD:" & pSFD.Name, True)
            'GoTo ExitFunc
            ' <===
        End If
    End If

    ' 受信ﾃﾞｰﾀ分解結果を判定
    If lngWorkAns <> DEF_HMI_RESULT_SUCCESS Then
        ' 分解不能な場合 ﾛｸﾞを取り、ﾊﾝﾄﾞﾙを無効値に
        Call zsubLog("SessionUnit.zsubEvtRecvComp: HmiAnalyzeMessage function error｡G'" & pfunCnvHsmsMessageResult(lngWorkAns) & "' s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)) & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">step: " & Trim(CStr(pSEQ.prStep)), True)
        lngWorkHndl = 0
    End If
    lngMsgHndl = lngWorkHndl
    
    If lngMsgHndl = 0 Then

        ' この時点で履歴生成
        strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
        strLine = strLine & "Receive data illegal"
        If Not mclsMsgHis.HisPut(strLine) Then
            ' 失敗時はﾛｸﾞのみ取っておく
            Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
        End If
        
        ' 受信不正ｽﾃｰﾀｽのｾｯﾄ (やがてS9F7へ)
        Call pSFD.StatusSet(E_SFStatus.est_RecvAbort)
        
        ' ｲﾍﾞﾝﾄ通知
        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvIDN)
    
        ' 表示ｲﾍﾞﾝﾄ通知
        Call zsubNotifyMsgMon(strLine)
                
        ' 更新
        Call zsubNotifyHandleUpdate(pSEQ.prHandle)
        
        GoTo ExitFunc
    End If

    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝへ変換代入
    Call pSFD.Clear
    pSFD.MediaType = mtypConfig.blnType
    lngAns = pSFD.ExecAnalyze(lngMsgHndl)
    If lngAns <> 0 Then
        Call zsubLog("SessionUnit.zsubEvtRecvComp: receive stream function interpretation error s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)) & "squence" & pSEQ.Name & " <" & Trim(CStr(pSEQ.prHandle)) & ">step｡G" & Trim(CStr(pSEQ.prStep)), True)
        
        ' この時点で履歴生成
        strLine = zfunHisMakeHead(pHead.StreamNum, pHead.FunctionNum)
        strLine = strLine & "Receive data illegal"
        If Not mclsMsgHis.HisPut(strLine) Then
            ' 失敗時はﾛｸﾞのみ取っておく
            Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] s" & Trim(CStr(pHead.StreamNum)) & "f" & Trim(CStr(pHead.FunctionNum)), True)
        End If
        
        ' 受信不正ｽﾃｰﾀｽのｾｯﾄ (やがてS9F7へ)
        Call pSFD.StatusSet(E_SFStatus.est_RecvAbort)
        
        ' ｲﾍﾞﾝﾄ通知
        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvIDN)
        
        ' 表示ｲﾍﾞﾝﾄ通知
        Call zsubNotifyMsgMon(strLine)
                
        ' 更新
        Call zsubNotifyHandleUpdate(pSEQ.prHandle)
        
        GoTo ExitFunc
    End If

    ' 受信完了(かつ正常)
    If intState = 0 Then
        Call pSFD.StatusSet(E_SFStatus.est_Complete)
    Else
        ' fix_op 正常でなかった場合の受信について対象ｼｰｹﾝｽのSFDｽﾃｰﾀｽへ何らかの処理が必要ならここを変更
    End If
    
    
    ' ﾛｸﾞ用ﾃｷｽﾄ生成
    lngAns = pSFD.ExecMakeText
    If lngAns <> 0 Then
        ' 生成失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvComp: message text can not be generated[" & Trim(CStr(lngAns)) & "] SFD:" & pSFD.Name, True)
    End If
    
    
    ' 他ﾓｼﾞｭｰﾙへ通知
    If blnTrig Then
        ' 新規
        Call zsubNotifyHandleCreate(pSEQ.prHandle)
    Else
        ' 更新
        Call zsubNotifyHandleUpdate(pSEQ.prHandle)
    End If
    
    ' ﾃｷｽﾄﾛｸﾞ保存
    If Not mclsTLog.LogPutEx(pSFD.ListText) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvComp: can not save message text log[" & Trim(CStr(lngAns)) & "] SFD:" & pSFD.Name, True)
        GoTo ExitFunc
    End If
    
    ' 履歴ﾍｯﾀﾞｰ作成
    strLine = zfunHisMakeHead(pSFD.Head.StreamNum, pSFD.Head.FunctionNum)
    Select Case intState
        Case 0:     strLine = strLine & "RECV"
        Case 1:     strLine = strLine & "RECV ERROR"
        Case Else:  strLine = strLine & "RECV OTHER"
    End Select
    
    ' 履歴生成
    strDlm = pSFD.ListText.Delimiter
    pSFD.ListText.Delimiter = DEF_SEMILIB_HIST_FILE_DELIMIT
    strLine = strLine & "," & pSFD.ListText.CommaText
    pSFD.ListText.Delimiter = strDlm
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtRecvComp: message history will not be saved[" & Trim(CStr(lngAns)) & "] SFD:" & pSFD.Name, True)
    End If
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
ExitFunc:
    Set pSFD = Nothing
    Set pStep = Nothing
    Set pSEQ = Nothing
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtRecvOffLine
' 機  能：ｵﾌﾗｲﾝ中の受信一括処理
' 引  数：Long : DLLｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubEvtRecvOffLine(ByVal lngStackPos As Long)

    Dim lngAns      As Long
    Dim strMBC      As String
    Dim blnReply    As Boolean
    Dim pSFD        As StreamFunctionUnit
    Dim pHead       As New StreamFunctionHead

    
    blnReply = False
    
    ' MBC識別IDの取り出し
    strMBC = mclsEvtStack.Unit(lngStackPos).prMbcID
    
    ' 受信ﾍｯﾀﾞを取得
    If mtypConfig.blnType Then
        Call pHead.SetHsmsMode
    Else
        Call pHead.SetSecsMode
    End If
    lngAns = pHead.MbcGet(mlngHndlSession, strMBC)
    If lngAns <> 0 Then
        ' 受信ﾍｯﾀﾞが取得できない不明なｴﾗｰ(継続不可)
        Call zsubLog("SessionUnit.zsubEvtRecvOffLine: MBC target message header unknown MBCID: " & strMBC, True)
        GoTo ExitFunc
    End If
    
    
    ' ﾘﾌﾟﾗｲ・ﾌﾟﾗｲﾏﾘ判定
    blnReply = ((pHead.FunctionNum Mod 2) = 0)
    If blnReply Then
        ' ﾘﾌﾟﾗｲは処理なし (捨てるだけ)
        GoTo ExitFunc
    End If


    ' ﾌﾟﾗｲﾏﾘは対応するs*f0を生成して送出する
    Call zsubLog("SessionUnit.zsubEvtRecvOffLine: abort response: " & Trim(CStr(pHead.StreamNum)) & "f0")

    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの参照
    Set pSFD = mclsSFDMaster.UnitByName(MDEF_SFNAME_ABORT)
    If (pSFD Is Nothing) Then
        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝが参照できない不明なｴﾗｰ
        Call zsubLog("SessionUnit.zsubEvtRecvOffLine: s * f 0 SFD not referenceable", True)
        GoTo ExitFunc
    End If

    pSFD.MediaType = mtypConfig.blnType
    With pSFD.Head
        .BitWait = False
        .SessionID = mtypConfig.intSessionID
        .StreamNum = pHead.StreamNum
        .FunctionNum = 0
        .SystemByte = pHead.SystemByte
    End With

    ' ﾒｯｾｰｼﾞ構築
    lngAns = pSFD.ExecBuild
    If lngAns <> 0 Then
        Call zsubLog("SessionUnit.zsubEvtRecvOffLine: s * f 0 message build error [" & Trim(CStr(lngAns)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' MBC生成
    strMBC = Space(20)
    lngAns = HmiBuildMessage(pSFD.MsgHandle, strMBC, Len(strMBC))
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        Call zsubLog("SessionUnit.zsubEvtRecvOffLine: HmiBuildMessage function error" & pfunCnvHsmsMessageResult(lngAns) & "'", True)
        GoTo ExitFunc
    End If
    
    ' 送信ｾｯﾄ
    If mtypConfig.blnType Then
        lngAns = HcislExecSecsSend(mlngHndlSession, strMBC)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zsubEvtRecvOffLine: HcislExecSecsSend function error" & pfunCnvHsmsSessionResult(lngAns) & "'", True)
            GoTo ExitFunc
        End If
    Else
        lngAns = ScislExecSecsSend(mlngHndlSession, strMBC)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zsubEvtRecvOffLine: ScislExecSecsSend function error'" & pfunCnvSecsSessionResult(lngAns) & "'", True)
            GoTo ExitFunc
        End If
    End If
    
    ' HMIのMBCﾒﾓﾘ開放
    lngAns = HmiCloseMbc(strMBC)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        Call zsubLog("SessionUnit.zsubEvtRecvOffLine:HmiCloseMbc function error" & pfunCnvHsmsMessageResult(lngAns) & "'", True)
        ' 但し、開放できなくても送信そのものは実施される
    End If
        
ExitFunc:
    Set pSFD = Nothing
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtSeparate
' 機  能：ｾﾊﾟﾚｰﾄ系の処理
' 引  数：long    : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
'         Integer : 状態  0:送信  1:受信
' ---------------------------------------------------------------------------
Private Sub zsubEvtSeparate(ByVal lngStackPos As Long, ByVal intState As Integer)

    Dim strLine     As String
    Dim strState    As String


    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    ' 状態名生成
    Select Case intState
        Case 0:     strState = "Send Separate"
        Case 1:     strState = "Recv Separate"
    End Select
        
    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", strState, , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtSeparate: can not save history", True)
    End If
    
    ' ｲﾍﾞﾝﾄ通知
    Call zsubNotifyEvent(E_SessionEventKindStatus.seks_ChgSelect)
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubEvtReject
' 機  能：ﾘｼﾞｪｸﾄ系の処理
' 引  数：long    : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
'         Integer : 状態  0:送信  1:受信
' ---------------------------------------------------------------------------
Private Sub zsubEvtReject(ByVal lngStackPos As Long, ByVal intState As Integer)

    Dim strLine     As String
    Dim strState    As String
    Dim blnEvt      As Boolean


    ' ﾌﾗｸﾞ確認のみ
    mclsEvtStack.Unit(lngStackPos).prComplete = True

    blnEvt = False
    
    ' 状態名生成
    Select Case intState
        Case 0:     strState = "Send Reject"
        Case 1:     strState = "Recv Reject":   blnEvt = True
    End Select
        
    ' 履歴生成
    strLine = zfunHisMakeHead(-1, -1)
    strLine = Replace(strLine, "s--f--", strState, , , vbTextCompare)
    If Not mclsMsgHis.HisPut(strLine) Then
        ' 失敗時はﾛｸﾞのみ取っておく
        Call zsubLog("SessionUnit.zsubEvtReject: history can not be saved", True)
    End If
    
    If blnEvt Then
        ' ｲﾍﾞﾝﾄ通知
        Call zsubNotifyEvent(E_SessionEventKindStatus.seks_RecvReject)
    End If
    
    ' 表示ｲﾍﾞﾝﾄ通知
    Call zsubNotifyMsgMon(strLine)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSessionSecsControl
' 機  能：SECS型ｾｯｼｮﾝの管理
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSessionSecsControl()

    Dim lngAns      As Long
    Dim lngLen      As Long
    Dim lngEvc      As Long
    Dim lngEvtCount As Long
    Dim lngStackPos As Long
    Dim intCount    As Integer
    Dim blnCompFlag As Boolean
    Dim strMbcId    As String
    Dim strLogMbc   As String
    Dim enmEvc      As E_SCI_EBC_STATUS
    Dim enmCS       As E_SessionConnectStatus
    
    
    
    ' ｲﾍﾞﾝﾄ数の取得
    lngAns = ScislGetEventCount(mlngHndlSession, lngEvtCount)
    If lngAns <> DEF_SCI_RESULT_SUCCESS Then
        Call zsubLog("SessionUnit.zsubSessionSecsControl: ScislGetEventCount function error" & pfunCnvSecsSessionResult(lngAns), True)
        lngEvtCount = 0
    End If

    ' DLLからの取得ﾙｰﾌﾟ
    intCount = 0
    Do
        If lngEvtCount <= mclsEvtStack.Count Then
            Exit Do
        End If
    
        ' ｲﾍﾞﾝﾄを取り出す
        strMbcId = Space(20)
        lngAns = ScislGetEventData(mlngHndlSession, mclsEvtStack.Count, lngEvc, strMbcId, Len(strMbcId))
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            Call zsubLog("SessionUnit.zsubSessionSecsControl: ScislGetEventData function error" & pfunCnvSecsSessionResult(lngAns), True)
            Exit Do
        End If
        
        ' MBCIDの成型
        lngLen = InStr(1, strMbcId, Chr(0), vbTextCompare)
        If 1 < lngLen Then
            strMbcId = Left(strMbcId, (lngLen - 1))
        End If
        
        ' ﾛｸﾞる
        Call zsubLog("SessionUnit.zsubSessionSecsControl:ADD:EVC-" & Right("00000000" & Trim(Hex(lngEvc)), 8) & ":MBCID-[" & Left(strMbcId, 16) & "]")
        
        ' ｽﾀｯｸを増やす
        lngAns = zfunEvtStack_Add(lngEvc, strMbcId)
        If lngAns <> 0 Then
            Call zsubLog("SessionUnit.zsubSessionSecsControl: session event can not be stored, stack generation error", True)
            Exit Do
        End If
        
        intCount = intCount + 1
        If 200 < intCount Then
            Call zsubLog("SessionUnit.zsubSessionSecsControl: session event acquisition loop exception occurrence", True)
            Exit Do     ' 不具合時の無限ﾙｰﾌﾟ化防止
        End If
    Loop
    
    
    ' ｽﾀｯｸ処理ﾙｰﾌﾟ
    lngStackPos = 0
    Do While lngStackPos < mclsEvtStack.Count
    
        blnCompFlag = mclsEvtStack.Unit(lngStackPos).prComplete
        
        If Not mclsEvtStack.Unit(lngStackPos).prConfirm Then
    
            strLogMbc = "Processing Stack:MBCID-["
            
            strMbcId = mclsEvtStack.Unit(lngStackPos).prMbcID
            If Trim(strMbcId) <> "" Then
                strLogMbc = strLogMbc & Left(strMbcId, 16) & "]"
            Else
                strLogMbc = strLogMbc & String(16, "-") & "]"
            End If
                
            lngEvc = mclsEvtStack.Unit(lngStackPos).prEventCode
            
            ' ｲﾍﾞﾝﾄ値をｲﾍﾞﾝﾄ種列挙定数に変換
            enmEvc = pfunCnvSecsEventCode(lngEvc)
        
            ' ｲﾍﾞﾝﾄ種による処理
            Select Case enmEvc
            
                ' 回線開いた
                Case E_SCI_EBC_STATUS.eSci_EBC_Opened
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": line initialization complete")
                    Call zsubEvtConnect(lngStackPos)

                ' 回線閉じた
                Case E_SCI_EBC_STATUS.eSci_EBC_Closed
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": disconnection complete")
                    Call zsubEvtDisconnect(lngStackPos)

                ' 受信中にT1超過を検出
                Case E_SCI_EBC_STATUS.eSci_EBC_RecvT1over
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": receiving in excess of T1", True)
                    Call zsubEvtT1Over(lngStackPos)
                    
                ' 受信中にT2超過を検出
                Case E_SCI_EBC_STATUS.eSci_EBC_RecvT2over
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": receiving in excess of T2", True)
                    Call zsubEvtT2Over(lngStackPos)
                    
                ' 応答ﾒｯｾｰｼﾞをT3以内に受信できなかった
                Case E_SCI_EBC_STATUS.eSci_EBC_RecvT3over
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": waiting to receive T3 exceeded", True)
                    Call zsubEvtT3Over(lngStackPos)
                    
                ' T3以内に応答ﾒｯｾｰｼﾞを返信しなかった
                Case E_SCI_EBC_STATUS.eSci_EBC_SendT3over
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": waiting for transmission T3 exceeded", True)
                    ' fix_op 返信忘れの処理が必要な場合、以下のﾌﾗｸﾞ操作の代わりに別の処理を実施する
                    blnCompFlag = True
                    
                ' ﾏﾙﾁﾌﾞﾛｯｸの次ﾌﾞﾛｯｸをT4以内に受信できなかった
                Case E_SCI_EBC_STATUS.eSci_EBC_RecvT4over
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": waiting to receive T4 exceeded", True)
                    Call zsubEvtT4Over(lngStackPos)
                    Call zsubEvtRecvComp(lngStackPos, 1)
                    
                ' ﾏﾙﾁﾌﾞﾛｯｸの次ﾌﾞﾛｯｸをT4以内に送信できなかった
                Case E_SCI_EBC_STATUS.eSci_EBC_SendT4over
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": waiting for transmission T4 exceede", True)
                    Call zsubEvtSendComp(lngStackPos, 2)
                    
                ' 送信再試行回数超過
                Case E_SCI_EBC_STATUS.eSci_EBC_SendRetryOver
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": excess transmission retry count exceeded", True)
                    Call zsubEvtSendComp(lngStackPos, 3)
                    
                ' その他の再試行超過(仕様上残したが通常起きない)
                Case E_SCI_EBC_STATUS.eSci_EBC_RetryOver
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": number of retries exceeded", True)
                    Call zsubEvtSendComp(lngStackPos, 3)
                    
                ' その他ｴﾗｰ
                Case E_SCI_EBC_STATUS.eSci_EBC_InternalError
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": DLL internal error", True)
                    blnCompFlag = True
                    
                ' ﾒﾓﾘｰ不足
                Case E_SCI_EBC_STATUS.eSci_EBC_WorkMemoryEnough
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": insufficient working memory", True)
                    blnCompFlag = True
                    
                ' 不正ﾍｯﾀﾞ受信
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_HeadNg
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": invalid header reception", True)
                    Call zsubEvtRecvNG(lngStackPos, 0)
                    
                ' 不正ﾚﾝｸﾞｽ
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_LengthNG
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": illegal length reception", True)
                    Call zsubEvtRecvNG(lngStackPos, 1)
                    
                ' 受信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_TooLong
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": invalid reception data length", True)
                    Call zsubEvtRecvDLN(lngStackPos)
                    
                ' 不正ﾁｪｯｸｻﾑ
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_CheckSumNG
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": illegal checksum reception", True)
                    Call zsubEvtRecvNG(lngStackPos, 2)
                    
                ' ﾃﾞﾊﾞｲｽID不一致ﾒｯｾｰｼﾞを受信
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_DeviceNg
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": invalid device ID reception", True)
                    Call zsubEvtRecvUDN(lngStackPos)
                                    
                ' R,W,E ﾋﾞｯﾄの状態が不正
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_ControlBitNg
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": illegal control bit reception", True)
                    Call zsubEvtRecvNG(lngStackPos, 0)
                    
                ' 矛盾したﾌﾞﾛｯｸ番号
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_BlockNoErr
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": receive incorrect block number", True)
                    Call zsubEvtRecvNG(lngStackPos, 0)
                    
                ' 矛盾したｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号(ﾏﾙﾁ中で変化など)
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_StreamFunctionNg
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": inconsistent stream function number received", True)
                    Call zsubEvtRecvNG(lngStackPos, 0)
                    
                ' 重複ﾌﾞﾛｯｸ
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_DuplicateBlock
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": duplicate block number reception", True)
                    Call zsubEvtRecvComp(lngStackPos, 1)
                    
                ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の受信ﾒｯｾｰｼﾞと重複
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_SysByteNg
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": duplicate system byte reception", True)
                    Call zsubEvtRecvComp(lngStackPos, 1)
                    
                ' いきなり二次ﾒｯｾｰｼﾞを受けた
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_ReplyFirst
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": receive only secondary message", True)
                    Call zsubEvtRecvComp(lngStackPos, 1)
                    
                ' 未定義ｽﾄﾘｰﾑを受けた(s9f3相当)
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_UnrecognizedStream
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": receive undefined stream", True)
                    Call zsubEvtRecvUSN(lngStackPos)
                    
                ' 未定義ﾌｧﾝｸｼｮﾝを受けた(s9f5相当)
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_UnrecognizedFunction
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": received undefined function", True)
                    Call zsubEvtRecvUFN(lngStackPos)
                    
                ' ﾒｯｾｰｼﾞを正常に受信した
                Case E_SCI_EBC_STATUS.eSci_EBC_RCV_MSG_Normal
                    Call zsubEvtRecvComp(lngStackPos)

                ' 不正ﾍｯﾀﾞを送信しようとした(ﾚﾝｸﾞｽとﾎﾞﾃﾞｨが一致しない等)
                Case E_SCI_EBC_STATUS.eSci_EBC_SND_HeadNg
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": illegal header transmission", True)
                    Call zsubEvtSendComp(lngStackPos, 2)
                    
                ' 送信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
                Case E_SCI_EBC_STATUS.eSci_EBC_SND_TooLong
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": invalid transmission data length", True)
                    Call zsubEvtSendComp(lngStackPos, 2)
                    
                ' ﾃﾞﾊﾞｲｽID不一致ﾒｯｾｰｼﾞを送信
                Case E_SCI_EBC_STATUS.eSci_EBC_SND_DeviceNg
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": sending unauthorized session ID", True)
                    Call zsubEvtSendComp(lngStackPos, 1)
                                    
                ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の送信ﾒｯｾｰｼﾞと重複
                Case E_SCI_EBC_STATUS.eSci_EBC_SND_SysByteNg
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": duplicate system byte transmission", True)
                    Call zsubEvtSendComp(lngStackPos, 1)
                    
                ' いきなり二次ﾒｯｾｰｼﾞを送った
                Case E_SCI_EBC_STATUS.eSci_EBC_SND_ReplyFirst
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": send only secondary messages", True)
                    Call zsubEvtSendComp(lngStackPos, 1)
                    
                ' ﾒｯｾｰｼﾞを正常に送信した
                Case E_SCI_EBC_STATUS.eSci_EBC_SND_MSG_Normal
                    Call zsubEvtSendComp(lngStackPos, 0)

                ' 未定義ｲﾍﾞﾝﾄ
                Case Else
                    Call zsubLog("SessionUnit.zsubSessionSecsControl:" & strLogMbc & ": undefined event", True)
                    ' fix_op 処理が必要な場合、以下のﾌﾗｸﾞ操作の代わりに別の処理を実施する
                    blnCompFlag = True
                    
            End Select
        
            mclsEvtStack.Unit(lngStackPos).prConfirm = True
            If blnCompFlag Then
                mclsEvtStack.Unit(lngStackPos).prComplete = True
            End If
            
        End If
        
        lngStackPos = lngStackPos + 1
        
    Loop
        
        
        
    ' ｽﾀｯｸ開放ﾙｰﾌﾟ
    enmCS = Me.Status_Connect
    lngStackPos = 0
    Do While lngStackPos < mclsEvtStack.Count
    
        If mclsEvtStack.Unit(lngStackPos).prComplete Then
            
            ' ﾛｸﾞる
            Call zsubLog("SessionUnit.zsubSessionSecsControl:DEL:EVC-" & Right("00000000" & Trim(Hex(lngEvc)), 8) & ":MBCID-[" & Left(mclsEvtStack.Unit(lngStackPos).prMbcID, 16) & "]")
            
            If lngStackPos < lngEvtCount Then
                lngAns = ScislDelEventData(mlngHndlSession, lngStackPos)
            Else
                Call zsubLog("SessionUnit.zsubSessionSecsControl: session event deletion loop exception occurrence", True)
                lngAns = 0
            End If
            
            If lngAns = 0 Then
                lngAns = zfunEvtStack_Del(lngStackPos)
                If lngAns = 0 Then
                    ' 1ｽﾀｯｸ消滅
                Else
                    ' ｽﾀｯｸ削除失敗 (実際は理論的に生じないが、生じてしまうとこれに対する対処方法が無いのでﾛｸﾞって継続)
                    Call zsubLog("SessionUnit.zsubSessionSecsControl: event stack release error", True)
                End If
            Else
                Call zsubLog("SessionUnit.zsubSessionSecsControl: ScislDelEventData function error" & pfunCnvSecsSessionResult(lngAns), True)
                lngStackPos = lngStackPos + 1
            End If
        Else
            lngStackPos = lngStackPos + 1
        End If
    
    Loop
    
        
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    Set FmclsLog = Nothing
    
    Set mclsIpCheckTime = New TimeScaleClass
    mclsIpCheckTime.Limit = 10000               ' 10000 msec
    Call mclsIpCheckTime.Upset                  ' タイムアップに設定する
    
    mlngHndlSession = 0
    
    Call zsubCycleBrake
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Err.Clear
    On Error Resume Next
    
    Call zsubLog("SessionUnit.Terminate: call destructor")
    
    ' 全停止
    Call zsubCycleBrake
    
    ' ﾀｲﾏｰ開放
    If Not (mclsTimer Is Nothing) Then
        mclsTimer.Enabled = False
        If Not (FmclsOwner Is Nothing) Then
            Call FmclsOwner.Controls.Remove(MDEF_TIMER_CTRLNAME)
        End If
        Set mclsTimer = Nothing
    End If

    Set FmclsOwner = Nothing
    
    Set FmclsLog = Nothing
    
    Set mclsIpCheckTime = Nothing

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：mclsTimer_Timer
' 機  能：ｾｯｼｮﾝ監視ﾀｲﾏｰ周回処理
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub mclsTimer_Timer()

    Dim lngAns          As Long
    Dim blnNextTimer    As Boolean
    Dim strRemoteIP     As String
    Dim strLocalIp      As String

    mclsTimer.Enabled = False
    
    blnNextTimer = True
    
    
    Select Case mintProcessStep
    
    
        Case 0  ' ﾌﾟﾘﾌﾟﾛｾｽ
        
            ' fix_op ｽﾃｯﾌﾟ1以降の本流に入るまでに実施が必要な処理はここで行っておく
            '        (ｽﾃｯﾌﾟ0はｾｯｼｮﾝを再度起動しない限り発生しないので初回限りの処理に向いてる)
            
            If Not mtypConfig.blnType Then
                ' SECSの場合、起動時は無条件に接続
                Call zsubLog("SessionUnit.mclsTimer_Timer: implementation of startup connection")
                lngAns = Me.ExecConnect
                If lngAns <> 0 Then
                    Call zsubLog("SessionUnit.mclsTimer_Timer: implementation result of startup connection[" & Trim(CStr(lngAns)) & "]", True)
                Else
                    FmenmOpeStatus = E_SessionOperateStatus.esm_Start
                End If
                ' 次はﾒｲﾝｽﾃｯﾌﾟへ
                mintProcessStep = 2
            
            Else
                ' HSMSの場合、起動時設定に従う
                If mtypConfig.typHsmsSet.intInitType = 0 Then
                    ' 起動時待機
                    FmenmOpeStatus = E_SessionOperateStatus.esm_Start
                    Call zsubLog("SessionUnit.mclsTimer_Timer: wait without connecting at startup")
                Else
                    ' 起動時自動接続処理
                    Call zsubLog("SessionUnit.mclsTimer_Timer: implementation of startup connection")
                    ' 起動時はｽﾃｯﾌﾟ1へ
                    mintProcessStep = 1
                End If
            End If
                    
        Case 1  ' 再接続処理(HSMSの場合のみ)
        
            ' HSMS
            If mtypConfig.blnType And g_typSystemParam.typeHostIp.blnGetAutoIpAddress Then
                ' ローカルIPアドレスを設定する
                If GetLocalIpAddress(strLocalIp$, True, mlngHndlSession) Then
                    If mtypConfig.typHsmsSet.strLocalIp$ <> strLocalIp$ Then
                        lngAns& = Set_HcislSetLocalEntity(strLocalIp$)
                    End If
                End If
                
                If Not mtypConfig.typHsmsSet.blnPassiveMode Then
                    ' リモートIPアドレスを設定する
                    If GetRemoteIPAddress(strRemoteIP$) Then
                        If mtypConfig.typHsmsSet.strRemoteIP$ <> strRemoteIP$ Then
                            lngAns& = Set_HcislSetRemoteEntity(strRemoteIP$)
                        End If
                    End If
                End If
                If lngAns <> 0 Then
                    Call zsubLog("SessionUnit.mclsTimer_Timer: reconnection result[" & Trim(CStr(lngAns)) & "]", True)
                Else
                    ' ファイルへ保存
                    lngAns = Set_SEMILIB_SessionConfig(strLocalIp$, strRemoteIP$)
                    
                    If lngAns = 0 Then
                        lngAns = Me.ExecConnect
                    End If
                    FmenmOpeStatus = E_SessionOperateStatus.esm_Start
                    ' 元のインターバル(設定値)に戻す
                    mclsTimer.Interval = mtypConfig.lngCycle
                    mintProcessStep = 2
                End If
            Else
                lngAns = Me.ExecConnect
                If lngAns = 0 Then
                    FmenmOpeStatus = E_SessionOperateStatus.esm_Start
                    ' 元のインターバル(設定値)に戻す
                    mclsTimer.Interval = mtypConfig.lngCycle
                    mintProcessStep = 2
                    
                End If
            End If
        
        Case 2  ' ﾒｲﾝﾌﾟﾛｾｽ
        
            ' ｼｰｹﾝｽ管理
            Call zsubSequenceControl
            
            ' ｾｯｼｮﾝ管理
            If Not mtypConfig.blnType Then
                Call zsubSessionSecsControl
            Else
                Call zsubSessionHsmsControl
            End If
            
            If mtypConfig.blnType Then
                If Me.Status_Connect = E_SessionConnectStatus.eSCS_DisConnect Then
                    ' 接続が切れたので、再接続処理へ
                    mintProcessStep = 1
                End If
            End If
            
            ' 終了ｷｭｰ監視
            If mintQuitQue <> 0 Then
                Call zsubLog("SessionUnit.mclsTimer_Timer: end queue detection")
                mclsQuitWdt.Limit = CLng(CSng(mtypConfig.lngTimerT3) * 1.2!)    ' T3の2割増し
                mintProcessStep = 9
            End If
        
        
        Case 9  ' 終了ﾌﾟﾛｾｽ
        
            If Not mtypConfig.blnType Then
                ' SECSの場合、切断へ
                mintProcessStep = 11
            Else
                ' HSMSの場合、ｾﾊﾟﾚｰﾄ実施
                If Me.Status_Selected = E_SessionSelectStatus.eSSS_Select Then
                    Call zsubLog("SessionUnit.mclsTimer_Timer: separate implementation")
                    Call ExecSeparate
                End If
                ' ｾﾊﾟﾚｰﾄ待機へ
                mintProcessStep = 10
            End If
                
        
        Case 10 ' ｾﾊﾟﾚｰﾄ待機
        
            If Me.Status_Selected = E_SessionSelectStatus.eSSS_Deselect Then
                ' 切断へ
                mintProcessStep = 11
            End If
            
        
        Case 11 ' 切断実施
        
            If Me.Status_Connect = E_SessionConnectStatus.eSCS_Connected Then
                Call zsubLog("SessionUnit.mclsTimer_Timer: disconnected")
                Call ExecDisconnect(True)
            End If
            ' 切断待機へ
            mintProcessStep = 12
        

        Case 12 ' 切断待機
        
            If Me.Status_Connect = E_SessionConnectStatus.eSCS_DisConnect Then
                Call zsubLog("SessionUnit.mclsTimer_Timer: disconnection completed")
                mintProcessStep = 13
            End If
            
            
        Case 13 ' 切断完了
        
            ' 全停止
            Call zsubCycleBrake
            
            ' 次は無し
            blnNextTimer = False
            
            FmenmOpeStatus = E_SessionOperateStatus.esm_CompleteStop
            
            ' ｲﾍﾞﾝﾄ通知
            Call zsubNotifyEvent(E_SessionEventKindStatus.seks_Terminate)
            
    End Select
        
    If blnNextTimer And mintQuitQue <> 0 Then
        ' 終了WDT超過判定
        If mclsQuitWdt.Status Then
            Call zsubLog("SessionUnit.mclsTimer_Timer: end monitoring WDT exceeded (forced termination)", True)
            mintProcessStep = 13
        End If
    End If
            
            
ExitSub:
    mclsTimer.Enabled = blnNextTimer
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：GetTransactionCount
' 引   数：Boolean : 受信/送信の種別ﾌﾗｸﾞ True:受信側 False:送信側 (規定値 True)
' 出   力：仕掛かり中のﾄﾗﾝｻﾞｸｼｮﾝ数を返す
' ===========================================================================
Public Property Get GetTransactionCount(Optional ByVal blnRecv As Boolean = False) As Long

    Dim lngAns  As Long
    Dim lngRet  As Long
    Dim lngVal  As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    If blnRecv Then
        lngVal = &H2
    Else
        lngVal = &H1
    End If
    
    If Not mtypConfig.blnType Then
        ' SECSﾓｰﾄﾞ
        lngAns = ScislGetOpenTransactionCount(mlngHndlSession, lngVal, lngRet)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            ' 本当はDLL関数の失敗を示すが、使用頻度を考慮して結果を0で返した処理とする
            lngRet = 0
        End If
    Else
        ' HSMSﾓｰﾄﾞ
        lngAns = HcislGetOpenTransactionCount(mlngHndlSession, lngVal, lngRet)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            ' 本当はDLL関数の失敗を示すが、使用頻度を考慮して結果を0で返した処理とする
            lngRet = 0
        End If
    End If
    
    On Error GoTo 0
    
    GetTransactionCount = lngRet
    
End Property

Public Function Set_HcislSetLocalEntity(strIP As String) As Long
    
    Dim lngRet          As Long
    
    lngRet& = 0&
    
    Call SEMILIB_ConfigMemGet(mtypConfig)
    
    mtypConfig.typHsmsSet.strLocalIp$ = strIP$
    
    ' ﾛｰｶﾙIPｱﾄﾞﾚｽとﾎﾟｰﾄの設定
    If mtypConfig.typHsmsSet.strLocalIp$ <> "" Then
        lngRet& = HcislSetLocalEntity(mlngHndlSession&, mtypConfig.typHsmsSet.strLocalIp$, mtypConfig.typHsmsSet.lngLocalPort&)
        If lngRet& = DEF_HCI_RESULT_SUCCESS Then
            Call SEMILIB_ConfigMemPut(mtypConfig)
        Else
            Call zsubLog("SessionUnit.Set_HcislSetLocalEntity: local IP setting not possible: " & pfunCnvHsmsSessionResult(lngRet), True)
        End If
    End If
    
    Set_HcislSetLocalEntity& = lngRet&
    
End Function

Public Function Set_HcislSetRemoteEntity(strIP As String) As Long
    
    Dim lngRet          As Long
    
    lngRet& = 0&
    
    Call SEMILIB_ConfigMemGet(mtypConfig)
    
    mtypConfig.typHsmsSet.strRemoteIP$ = strIP$
    
    ' ﾘﾓｰﾄIPｱﾄﾞﾚｽとﾎﾟｰﾄの設定
    If mtypConfig.typHsmsSet.strRemoteIP$ <> "" Then
        lngRet& = HcislSetRemoteEntity(mlngHndlSession&, mtypConfig.typHsmsSet.strRemoteIP$, mtypConfig.typHsmsSet.lngRemotePort&)
        If lngRet& = DEF_HCI_RESULT_SUCCESS Then
            Call SEMILIB_ConfigMemPut(mtypConfig)
        Else
            Call zsubLog("SessionUnit.Set_HcislSetRemoteEntity: local IP setting not possible: " & pfunCnvHsmsSessionResult(lngRet), True)
        End If
    End If
    
    Set_HcislSetRemoteEntity& = lngRet&

End Function

' 有効なローカルIPアドレスを全て取得する
Public Function Get_IPAddressList(ByRef pList As StringListClass) As Long
    
    Dim intIndex            As Integer
    Dim lngRet              As Long
    Dim strIpList           As String
    Dim strList             As String

    strIpList$ = Space(1024)
    '
    lngRet& = HcislGetValidateLocalIP(mlngHndlSession&, 1024&, strIpList$)

    If lngRet& = DEF_HCI_RESULT_SUCCESS Then
        Call pList.Clear
        intIndex% = InStr(1, strIpList$, vbNullChar)
        strList$ = Left$(strIpList$, intIndex% - 1)

        pList.CommaText$ = strList$
    End If

    Get_IPAddressList& = lngRet&

End Function

Public Function Set_SEMILIB_SessionConfig(strLocalIp As String, strRemoteIP As String) As Long

    Dim lngRet      As Long
       
    lngRet& = SEMILIB_SessionConfigLoad(MDEF_CONFIG_FILE, mtypConfig)
    If lngRet& <> 0 Then
        Set_SEMILIB_SessionConfig& = lngRet&
        Exit Function
    End If
    
    If mtypConfig.typHsmsSet.strLocalIp$ = strLocalIp$ And _
        mtypConfig.typHsmsSet.strRemoteIP$ = strRemoteIP$ Then
        
        Exit Function
    End If
        
    If strLocalIp$ <> "" Then
        mtypConfig.typHsmsSet.strLocalIp$ = strLocalIp$
    End If
    If strRemoteIP$ <> "" Then
        mtypConfig.typHsmsSet.strRemoteIP$ = strRemoteIP$
    End If
    
    lngRet& = SEMILIB_SessionConfigSave(MDEF_CONFIG_FILE, mtypConfig)
    If lngRet& <> 0 Then
        Set_SEMILIB_SessionConfig& = lngRet&
        Exit Function
    End If
        
    Set_SEMILIB_SessionConfig& = lngRet&
    
End Function

