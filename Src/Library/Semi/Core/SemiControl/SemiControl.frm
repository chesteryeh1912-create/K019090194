VERSION 5.00
Begin VB.Form SemiControl 
   Caption         =   "SemiControl"
   ClientHeight    =   2490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5880
   LinkTopic       =   "Form1"
   ScaleHeight     =   2490
   ScaleWidth      =   5880
   StartUpPosition =   3  'ｨtｲﾎｹwｳ]ｭﾈ
   Begin VB.Timer timCycle 
      Enabled         =   0   'False
      Left            =   0
      Top             =   0
   End
   Begin VB.TextBox txtDisp 
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2490
      Left            =   0
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'ｨ筱ﾌｬﾒｦｳ
      TabIndex        =   0
      Top             =   0
      Width           =   5880
   End
End
Attribute VB_Name = "SemiControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：SEMI ﾒｲﾝ制御機能画面
' ﾌｧｲﾙ正式名：SemiControl.frm
' ﾌｧｲﾙの説明：ｵﾝﾗｲﾝ系のﾒｲﾝ制御機能を提供する非表示画面ﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/10 By T.Tometsuka. 設計
'                       Rev 00      2009/03/24 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/04/01 By T.Tometsuka. 各部修正
'                       Rev 02      2009/04/08 By T.Tometsuka. 通信ﾃﾞｰﾀの外部提供機能追加
'                       Rev 03      2009/04/23 By T.Tometsuka. ﾙｰﾌﾟﾊﾞｯｸﾃﾞｰﾀのﾓﾆﾀｰ通知追加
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
' 外部参照可能な定義
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public WithEvents SessionCtrl           As SessionUnit
Attribute SessionCtrl.VB_VarHelpID = -1
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_HostLineStatus            ' HOSTｵﾝﾗｲﾝ接続状態列挙体
    ehls_EqOffLine                      '  Equipment OFF-LINE
    ehls_HostOffLine                    '  Host OFF-LINE
    ehls_AttemptOnLine                  '  Attempt On-Line
    ehls_AttemptChange                  '  移行中
    ehls_OnLine                         '  ON-LINE
End Enum

Public Enum E_HostControlStatus         ' HOSTｵﾝﾗｲﾝ制御状態列挙体 (OFF-LINE中は値の意味を成さない)
    ehcs_ModeLocal                      '  LOCAL
    ehcs_AttemptChange                  '  移行中
    ehcs_ModeRemote                     '  REMOTE
End Enum

Public Enum E_EstablishControlState     ' ESTABLISH制御状態列挙体
    eecs_NoOperation                    '  何もしていない
    eecs_Attempt                        '  s1f13/14 ﾄﾗﾝｻﾞｸｸｼｮﾝ中
    eecs_Wait                           '  再試行時期待ち
    eecs_Fail                           '  再試行超過等、ESTABLISH完全失敗 (OFF-LINE維持)
    eecs_Comp                           '  ESTABLISH成功
End Enum

Public Enum E_SemiCtrlEVTID             ' SemiControlｸﾗｽの標準ｼｰｹﾝｽ識別ID列挙体
    escd_EstablishFromEq = 1            '  Establish実施
    escd_TimeDemandFromEq               '  日時ﾃﾞｰﾀ要求
    escd_LoopBackFromEq                 '  LoopBack要求
    escd_OnLineCheckFromEq              '  装置主導On-Line切替実施
End Enum
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ﾌｫﾙﾀﾞ類
Private Const MDEF_LOG_PATH             As String = SYS_LOG_DIR & SYS_LINECTRLLOG_DIR & SYS_HOST_LOG2_DIR & "Evt"
Private Const MDEF_CONFIG_FILE          As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "SessionDefine" & DEF_SEMILIB_TDF_FILEEXT
Private Const MDEF_SFD_PATH             As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SFD
Private Const MDEF_SEQ_PATH             As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEQ

' HOST系ｲﾍﾞﾝﾄﾛｸﾞの設定
Private Const MDEF_EVTLOG_HMAX          As Long = 9                     ' 履歴ﾌｧｲﾙ数
Private Const MDEF_EVTLOG_RMAX          As Long = 30000                 ' 1ﾌｧｲﾙのﾚｺｰﾄﾞ数
Private Const MDEF_EVTLOG_TITLE         As String = "Host Event Log"    ' ﾛｸﾞﾀｲﾄﾙ
Private Const MDEF_EVTLOG_FILE          As String = "HostEvent.log"     ' ﾛｸﾞﾌｧｲﾙ名

' その他定数
Private Const MDEF_CYCLE_INTERVAL       As Long = 500                   ' 巡回速度(ﾐﾘ秒) ※低速でよい
Private Const MDEF_DISP_TEXT_MAX        As Long = 5000                  ' 表示ｴﾘｱの許容文字数

' 特定ｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EstablishFromEq      As String = "EstablishFromEq"       ' 装置主導の通信開始(s1f13/14)のｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EstablishFromHost    As String = "EstablishFromHost"     ' HOST主導の通信開始(s1f13/14)のｼｰｹﾝｽ
Private Const MDEF_SEQNAME_EstablishNowOnLine   As String = "EstablishNowOnLine"    ' ON-LINE中のHOST主導のs1f17/18のｼｰｹﾝｽ
Private Const MDEF_SEQNAME_OffLineFromHost      As String = "OffLineFromHost"       ' HOST主導のOFF-LINE移行
Private Const MDEF_SEQNAME_OnLineCheckFromEq    As String = "OnLineCheckFromEq"     ' 装置主導のON-LINE確認
Private Const MDEF_SEQNAME_OnLineCheckFromHost  As String = "OnLineCheckFromHost"   ' HOST主導のON-LINE確認
Private Const MDEF_SEQNAME_RequestTimeData      As String = "RequestTimeData"       ' 装置主導の時刻合わせ
Private Const MDEF_SEQNAME_ReportTimeData       As String = "ReportTimeData"        ' 時刻報告
Private Const MDEF_SEQNAME_TimeDataSetRequest   As String = "TimeDataSetRequest"    ' HOST主導の時刻合わせ
Private Const MDEF_SEQNAME_LoopBackFromEq       As String = "LoopBackFromEq"        ' 装置主導のLoopBack
Private Const MDEF_SEQNAME_LoopBackFromHost     As String = "LoopBackFromHost"      ' HOST主導のLoopBack

' 各ｼｰｹﾝｽ用のｱｲﾃﾑ
Private Const MDEF_ITEMNAME_MDLN                As String = "MDLN"              ' MDLN
Private Const MDEF_ITEMNAME_SOFTREV             As String = "SOFTREV"           ' SOFTREV
Private Const MDEF_ITEMNAME_COMMACK             As String = "COMMACK"           ' COMMACK
Private Const MDEF_ITEMNAME_ONLACK              As String = "ONLACK"            ' ONLACK
Private Const MDEF_ITEMNAME_OFLACK              As String = "OFLACK"            ' OFLACK
Private Const MDEF_ITEMNAME_TIME                As String = "TIME"              ' TIME
Private Const MDEF_ITEMNAME_TIACK               As String = "TIACK"             ' TIACK
Private Const MDEF_ITEMNAME_ABS                 As String = "ABS"               ' ABS
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmintInit                       As Integer                  ' 初期化済みﾌﾗｸﾞ
Private FmenmLineStatus                 As E_HostLineStatus         ' HOST接続ｽﾃｰﾀｽ
Private FmenmCtrlStatus                 As E_HostControlStatus      ' HOST制御ｽﾃｰﾀｽ
Private FmenmEstablishState             As E_EstablishControlState  ' ESTABLISH制御ｽﾃｰﾀｽ
Private FmclsMasterSFD                  As StreamFunctionFolder     ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾏｽﾀｰﾘｽﾄ
Private FmclsMasterSEQ                  As MessageSequenceFolder    ' ｼｰｹﾝｽ定義ﾏｽﾀｰﾘｽﾄ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mblnCritical                    As Boolean                      ' 通信例外拒否が必要な時期ﾌﾗｸﾞ
Private mblnModeRemote                  As Boolean                      ' 目標の制御ﾓｰﾄﾞ True:ﾘﾓｰﾄ False:ﾛｰｶﾙ
Private mblnBooted                      As Boolean                      ' 起動時ﾌﾗｸﾞ
Private mblnActive                      As Boolean                      ' 表示中ﾌﾗｸﾞ
Private mblnView                        As Boolean                      ' 表示ﾓｰﾄﾞﾌﾗｸﾞ
Private mclsLog                         As EventsLogClass               ' ﾛｸﾞｸﾗｽ
Private mclsSeqStack                    As NumericListClass             ' ｼｰｹﾝｽﾊﾝﾄﾞﾙｽﾀｯｸ
Private mtypSessionConfig               As T_SEMI_SessionConfigType     ' ｾｯｼｮﾝ定義情報
Private mtypLineStateSet                As T_SEMI_StateControlSetType   ' LINE状態制御設定ﾃﾞｰﾀ
Private mlngEstablishCount              As Long                         ' s1f13/14 試行回数
Private mclsEstablishWdt                As New TimeScaleClass           ' s1f13/14 試行間隔
Private m_strNowTime                    As String
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CreateStdSequence
' 機  能：新たなｲﾍﾞﾝﾄを追加する
' 引  数：E_SemiCtrlEVTID : 標準ｼｰｹﾝｽ識別ID
'         StringListClass : 付帯ﾊﾟﾗﾒｰﾀﾘｽﾄ (省略可能)
' 戻り値：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  0以下:異常  1～:生成されたｼｰｹﾝｽのﾊﾝﾄﾞﾙ (複数同時生成の場合、先頭のもの)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CreateStdSequence(ByVal enmEvtId As E_SemiCtrlEVTID, _
                                  Optional ByRef pArgList As StringListClass = Nothing) As Long

    Dim lngLp       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngValue    As Long
    Dim lngHndlSeq  As Long
    Dim strLog      As String
    Dim strEvt      As String
    Dim strValue    As String
    Dim pSFD        As StreamFunctionUnit
    Dim pSEQ        As MessageSequenceUnit
    Dim pArray()    As Byte
    Dim pSCOM       As New ScomClass
    Dim pList       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
        If (enmEvtId <> E_SemiCtrlEVTID.escd_EstablishFromEq) And (enmEvtId <> E_SemiCtrlEVTID.escd_OnLineCheckFromEq) Then
            Call Me.LogPrint("SemiControl.CreateStdSequence:Sequence generation in OFF-LINE state omitted [EVTID: " & Trim(CStr(CLng(enmEvtId))) & "]")
            lngRet = 0
            GoTo ExitFunc
        End If
    End If
        
    
    ' EVTID 振り分け
    Select Case enmEvtId
    
        '  Establish実施
        Case E_SemiCtrlEVTID.escd_EstablishFromEq
            strLog = "EVTID:" & Trim(CStr(CLng(enmEvtId))) & "[EstablishFromEq event]"
            strEvt = MDEF_SEQNAME_EstablishFromEq
            GoSub CreateStdSequence_MakeSeq
            
            ' s1f13にｱﾀｯﾁ
            Set pSFD = pSEQ.StepByIndex(0).prSFUnit ' ← prSFUnitは As New ﾒﾝﾊﾞなので必ず参照できる
            With pSFD.ListItem
                .UnitByName(MDEF_ITEMNAME_MDLN).Value = Me.MDLN
                .UnitByName(MDEF_ITEMNAME_SOFTREV).Value = "1.0." & Me.SOFTREV
            End With
            
            ' ｼｰｹﾝｽを起動状態にｾｯﾄ
            pSEQ.prReserve = 1
            pSEQ.prStep = 0
            pSEQ.TimerSeq.Limit = 0 ' EstablishはWdtで管理する為、ｼｰｹﾝｽﾀｲﾑｱｳﾄ機能を止めておく
            Call pSEQ.StepByIndex(0).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
        
            ' 戻り値(ｼｰｹﾝｽﾊﾝﾄﾞﾙ)をｾｯﾄして完了
            lngAns = lngHndlSeq
            
        
        '  日時ﾃﾞｰﾀ要求
        Case E_SemiCtrlEVTID.escd_TimeDemandFromEq
            strLog = "EVTID:" & Trim(CStr(CLng(enmEvtId))) & "[TimeDemandFromEq event]"
            strEvt = MDEF_SEQNAME_RequestTimeData
            GoSub CreateStdSequence_MakeSeq
            
            ' ｼｰｹﾝｽを起動状態にｾｯﾄ
            pSEQ.prStep = 0
            pSEQ.TimerSeq.Limit = 0 ' T3超過のみなのでｼｰｹﾝｽﾀｲﾑｱｳﾄは不要
            Call pSEQ.StepByIndex(0).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
        
            ' 戻り値(ｼｰｹﾝｽﾊﾝﾄﾞﾙ)をｾｯﾄして完了
            lngAns = lngHndlSeq
            
        
        '  LoopBack要求
        Case E_SemiCtrlEVTID.escd_LoopBackFromEq
            strLog = "EVTID:" & Trim(CStr(CLng(enmEvtId))) & "[LoopBackFromEq event]"
            strEvt = MDEF_SEQNAME_LoopBackFromEq
            GoSub CreateStdSequence_MakeSeq
        
            ' s2f25にｱﾀｯﾁ
            Set pSFD = pSEQ.StepByIndex(0).prSFUnit ' ← prSFUnitは As New ﾒﾝﾊﾞなので必ず参照できる
            With pSFD.ListItem.UnitByName(MDEF_ITEMNAME_ABS)
                Call .Clear
                strValue = pSCOM.SuperLeft(pArgList.Strings(0), .Count, True)
                lngValue = pSCOM.StoB(strValue, pArray)
                If lngValue <> .length Then
                    ' fix_op Ascii→Byteｱﾚｲへの変換でﾊﾞｲﾄ数が合わない (何か処理が必要か？)
                End If
                lngLp = 0
                Do While (lngLp < lngValue)
                    .Value(lngLp) = pArray(lngLp)
                    lngLp = lngLp + 1
                Loop
            End With
        
            ' ﾓﾆﾀｰへ通知
            Call pList.Clear
            Call pList.Add("")
            Call pList.Add(pArgList.Strings(0))
            Call RecvLoopback(pList)
            
            ' ｼｰｹﾝｽを起動状態にｾｯﾄ
            pSEQ.prStep = 0
            pSEQ.TimerSeq.Limit = 0 ' T3超過のみなのでｼｰｹﾝｽﾀｲﾑｱｳﾄは不要
            Call pSEQ.StepByIndex(0).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
        
            ' 戻り値(ｼｰｹﾝｽﾊﾝﾄﾞﾙ)をｾｯﾄして完了
            lngAns = lngHndlSeq
            
        '  装置主導On-Line切替実施
        Case E_SemiCtrlEVTID.escd_OnLineCheckFromEq
            strLog = "EVTID:" & Trim(CStr(CLng(enmEvtId))) & "[OnLineCheckFromEq event]"
            strEvt = MDEF_SEQNAME_OnLineCheckFromEq
            GoSub CreateStdSequence_MakeSeq
            
            ' ｼｰｹﾝｽを起動状態にｾｯﾄ
            pSEQ.prReserve = 1
            pSEQ.prStep = 0
            pSEQ.TimerSeq.Limit = 0 ' EstablishはWdtで管理する為、ｼｰｹﾝｽﾀｲﾑｱｳﾄ機能を止めておく
            Call pSEQ.StepByIndex(0).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
        
            ' 戻り値(ｼｰｹﾝｽﾊﾝﾄﾞﾙ)をｾｯﾄして完了
            lngAns& = lngHndlSeq&
        
        ' 未知のEVTID
        Case Else
            strLog = "EVTID:" & Trim(CStr(CLng(enmEvtId))) & "[Undefined event]"
            lngAns = -1
            
    End Select
    
    
    ' 生成結果ﾛｸﾞ
    If 0 <= lngAns Then
        strLog = "SemiControl.CreateStdSequence:" & strLog & "Generation sequence handle <" & Trim(CStr(lngAns)) & ">"
        Call Me.LogPrint(strLog)
        Call Me.ChargeEvent(lngAns)
    Else
        strLog = "SemiControl.CreateStdSequence:" & strLog & "Sequence can not be generated Reason:" & Trim(CStr(lngAns))
        Call Me.LogPrint(strLog, True)
    End If
    
    lngRet = lngAns
    
    
ExitFunc:
    On Error GoTo 0
    Erase pArray
    Set pSFD = Nothing
    Set pSEQ = Nothing
    CreateStdSequence = lngRet
Exit Function

ErrFunc:
    lngRet = -1
    Call Me.LogPrint("SemiControl.CreateStdSequence:Exception [" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

CreateStdSequence_MakeSeq:
    ' ｼｰｹﾝｽの生成
    lngHndlSeq = Me.SessionCtrl.ExecSequenceCreate(strEvt)
    If lngHndlSeq <= 0 Then
        Call Me.LogPrint("SemiControl.CreateStdSequence:Sequence generation abnormality [SEQ: " & strEvt & "result: " & Trim(CStr(lngHndlSeq)) & "]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｼｰｹﾝｽにｱﾀｯﾁ
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngHndlSeq)
    If pSEQ Is Nothing Then
        Call Me.LogPrint("SemiControl.CreateStdSequence:Sequence unavailable [SEQ: " & strEvt & "]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｽﾃｯﾌﾟの存在確認
    If (pSEQ.StepByIndex(0) Is Nothing) Then
        Call Me.LogPrint("SemiControl.CreateStdSequence:Sequence step reference not possible [SEQ: " & strEvt & " STEP:0]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
Return

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：EstablishStart
' 機  能：Establishｼｰｹﾝｽの発動
' 引  数：Boolean : 開始時ﾘﾓｰﾄﾓｰﾄﾞﾌﾗｸﾞ
'         Boolean : 継続開始ﾓｰﾄﾞﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' 備  考：Establishの進行状態は別途ｽﾃｰﾀｽ変数を見る事
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function EstablishStart(ByVal blnRemote As Boolean, Optional ByVal blnCont As Boolean = False) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    
    lngRet& = -1&
    
    If Me.SessionCtrl.Status_Selected < E_SessionSelectStatus.eSSS_Select Then
        Call Me.LogPrint("SemiControl.EstablishStart:Establish request in non- select state", True)
        lngRet& = -2&
        GoTo ExitFunc
    End If
    
    ' Establish状態別処理
    Select Case Me.Status_Establish
    
        '  何もしていない もしくは ESTABLISH完全失敗後
        Case E_EstablishControlState.eecs_NoOperation, E_EstablishControlState.eecs_Fail
            mlngEstablishCount& = 0&
            mclsEstablishWdt.Limit = mtypLineStateSet.lngEstablishWdt
            lngAns = Me.CreateStdSequence(E_SemiCtrlEVTID.escd_EstablishFromEq)
            If lngAns <= 0 Then
                Call Me.LogPrint("SemiControl.EstablishStart:Sequence can not be generated Reason: " & Trim(CStr(lngAns&)), True)
                lngRet& = -5&
                GoTo ExitFunc
            End If
            Call Me.LogPrint("SemiControl.EstablishStart:Establish request acceptance")
            Call zsubSetEstablishState(E_EstablishControlState.eecs_Wait)
            mblnCritical = True
            lngRet& = 0&
        
        '  s1f13/14 ﾄﾗﾝｻﾞｸｸｼｮﾝ中
        Case E_EstablishControlState.eecs_Attempt
            Call Me.LogPrint("SemiControl.EstablishStart:Establish request during Establish", True)
            lngRet& = -3&
        
        '  再試行時期待ち
        Case E_EstablishControlState.eecs_Wait
            If blnCont Then
                mclsEstablishWdt.Limit = mtypLineStateSet.lngEstablishWdt
                lngAns& = Me.CreateStdSequence(E_SemiCtrlEVTID.escd_EstablishFromEq)
                If lngAns& <= 0& Then
                    Call Me.LogPrint("SemiControl.EstablishStart:Sequence regeneration not possible Reason: " & Trim(CStr(lngAns&)), True)
                    lngRet& = -5&
                    GoTo ExitFunc
                End If
                Call Me.LogPrint("SemiControl.EstablishStart:Establish request re-acceptance")
                Call zsubSetEstablishState(E_EstablishControlState.eecs_Attempt)
                mblnCritical = True
                lngRet& = 0&
            Else
                Call Me.LogPrint("SemiControl.EstablishStart:Establish Request while waiting for retry ", True)
                lngRet& = -4&
            End If
        
        '  ESTABLISH成功
        Case E_EstablishControlState.eecs_Comp
            Call Me.LogPrint("SemiControl.EstablishStart:Establish request again after completion ", True)
            lngRet& = -2&
            
        ' 状態不明
        Case Else
            ' ｼｰｹﾝｽ発動不可
            Call Me.LogPrint("SemiControl.EstablishStart:State unknown ", True)
            lngRet& = -6&
    
    End Select
    
ExitFunc:
    EstablishStart& = lngRet&
End Function
' <===

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：EstablishStop
' 機  能：Establishｼｰｹﾝｽの中止
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function EstablishStop() As Long

    Dim lngRet  As Long
    
    
    lngRet = -1
    
    mblnCritical = False
    
    Call Me.LogPrint("SemiControl.EstablishStop:Cancel acceptance")
    If mtypLineStateSet.lngErrOperate = 1 Then
        Call Me.SetOnlineMode(E_HostLineStatus.ehls_HostOffLine)
    Else
        Call Me.SetOnlineMode(E_HostLineStatus.ehls_EqOffLine)
    End If
    
    ' コントロール状態変化イベント報告
    If IsHostSupport() Then
        Call Check_ControlState
    End If
    
    Call zsubSetEstablishState(E_EstablishControlState.eecs_NoOperation)
    
    Me.SessionCtrl.Status_LineMode = 0
    
    lngRet = 0
    
ExitFunc:
    EstablishStop = lngRet
End Function


' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：MDLN
' 出   力：MDLN
' ===========================================================================
Public Property Get MDLN() As String

    MDLN = mtypSessionConfig.strMDLN
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetControlMode
' 機  能：外部からのLineControlｽﾃｰﾀｽの操作
' 引  数：E_HostControlStatus : ｽﾃｰﾀｽ値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetControlMode(ByVal enmState As E_HostControlStatus)

    If Me.Status_HostCtrl <> enmState Then
        Call Me.LogPrint("SemiControl.SetControlMode:Receiving set of status [" & Trim(CStr(CLng(enmState))) & "]")
        FmenmCtrlStatus = enmState
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetOnlineMode
' 機  能：外部からのOnLineｽﾃｰﾀｽの操作
' 引  数：E_HostControlStatus : ｽﾃｰﾀｽ値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetOnlineMode(ByVal enmState As E_HostLineStatus)

    If Me.Status_HostLine <> enmState Then
        Call Me.LogPrint("SemiControl.SetOnlineMode:Receiving set of status [" & Trim(CStr(CLng(enmState))) & "]")
        FmenmLineStatus = enmState
    End If
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SOFTREV
' 出   力：SOFTREV
' ===========================================================================
Public Property Get SOFTREV() As String
'=======================akliu20181107
    SOFTREV = Right(mtypSessionConfig.strSOFTREV, 6)
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status_Establish
' 出   力：Establish制御ｽﾃｰﾀｽ
' ===========================================================================
Public Property Get Status_Establish() As E_EstablishControlState

    Status_Establish = FmenmEstablishState
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status_HostCtrl
' 出   力：HOSTｵﾝﾗｲﾝ制御ｽﾃｰﾀｽ
' ===========================================================================
Public Property Get Status_HostCtrl() As E_HostControlStatus

    Status_HostCtrl = FmenmCtrlStatus
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status_HostLine
' 出   力：HOSTｵﾝﾗｲﾝ接続ｽﾃｰﾀｽ
' ===========================================================================
Public Property Get Status_HostLine() As E_HostLineStatus

    Status_HostLine = FmenmLineStatus
    
End Property

Public Property Get LineStateSetErrOperate() As Long

    LineStateSetErrOperate = mtypLineStateSet.lngErrOperate

End Property

Public Property Let LineStateSetEstablishWdt(ByVal lngValue As Long)

    mtypLineStateSet.lngEstablishWdt = lngValue

End Property

Public Property Let LineStateSetTimeFormat(ByVal lngValue As Long)

    mtypLineStateSet.lngTimeFormat = lngValue

End Property

Public Property Let LineStateSetBootModeRemote(ByVal blnValue As Boolean)

    mtypLineStateSet.blnBootModeRemote = blnValue

End Property

Public Property Let LineStateSetBootOnLine(ByVal lngValue As Long)

    mtypLineStateSet.lngBootOnLine = lngValue

End Property

Public Property Let LineStateSetErrOperate(ByVal lngValue As Long)

    mtypLineStateSet.lngErrOperate = lngValue

End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SessionStart
' 機  能：ｾｯｼｮﾝの動作を開始させる (条件が整っていれば接続まで行きます)
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SessionStart() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    
    
    If FmintInit <> 2 Then
        Call Me.LogPrint("SemiControl.SessionStart:I tried to start with uninitialized ", True)
        lngRet = -1
        GoTo ExitFunc
    End If
    
    lngAns = Me.SessionCtrl.ExecInitialize(Me, MDEF_CONFIG_FILE)
    If lngAns <> 0 Then
        Call Me.LogPrint("SemiControl.SessionStart:Session start result [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -2
        GoTo ExitFunc
    End If
    
    lngAns = Me.SessionCtrl.SetSFDMaster(FmclsMasterSFD)
    If lngAns <> 0 Then
        Call Me.LogPrint("SemiControl.SessionStart:Stream function definition to session can not be registered [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -3
        GoTo ExitFunc
    End If
    
    lngAns = Me.SessionCtrl.SetSEQMaster(FmclsMasterSEQ)
    If lngAns <> 0 Then
        Call Me.LogPrint("SemiControl.SessionStart:Sequence definition registration to session can not be registered [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -4
        GoTo ExitFunc
    End If
    
    Call Me.LogPrint("SemiControl.SessionStart:Session start completed")
    
    lngRet = 0
    
ExitFunc:
    SessionStart = lngRet
End Function
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SessionStart
' 機  能：ｾｯｼｮﾝの動作を開始させる (条件が整っていれば接続まで行きます)
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SessionStop() As Long

    Dim lngAns  As Long
    Dim lngRet  As Long
    
    
    If FmintInit <> 2 Then
        ' 未初期化
        lngRet = -1
        GoTo ExitFunc
    End If
    
    
    If Me.SessionCtrl.Status_Operate = E_SessionOperateStatus.esm_Start Then
        lngAns = Me.SessionCtrl.ExecTerminate(False)
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.SessionStop:Session stop result [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -2
            GoTo ExitFunc
        End If
    ElseIf Me.SessionCtrl.Status_Operate = E_SessionOperateStatus.esm_WaitStop Then
        Call Me.LogPrint("SemiControl.SessionStop:Stop request occurred again (waiting for session) waiting for session stop")
    Else
        Call Me.LogPrint("SemiControl.SessionStop:Stop request occurred during session halt (process omitted) ")
    End If
    
    Call Me.LogPrint("SemiControl.SessionStop:Session stop request acceptance")
    
    lngRet = 0
    
ExitFunc:
    SessionStop = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubCycleEstablish
' 機  能：Establish周回管理
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubCycleEstablish()

    ' Establish状態遷移処理
    Select Case Me.Status_Establish

        '  何もしていない
        Case E_EstablishControlState.eecs_NoOperation
            ' Establish動作を開始
            Call Me.LogPrint("SemiControl.zsubCycleEstablish:Start Establish operation at startup")
            Call Me.EstablishStart(True)

        '  s1f13/14 ﾄﾗﾝｻﾞｸｸｼｮﾝ中
        Case E_EstablishControlState.eecs_Attempt
            ' CompもしくはFailを待つだけ

        '  再試行時期待ち
        Case E_EstablishControlState.eecs_Wait
            If mclsEstablishWdt.Status Then
                Call Me.EstablishStart(True, True)
            End If

        '  再試行超過等、ESTABLISH完全失敗 (OFF-LINE維持)
        Case E_EstablishControlState.eecs_Fail
            Call zsubSetEstablishState(E_EstablishControlState.eecs_NoOperation)
            
        '  ESTABLISH成功
        Case E_EstablishControlState.eecs_Comp
            ' 成功検出時にﾌﾗｸﾞ類はｾｯﾄされるのでここでは処理なし

    End Select

Exit Sub

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubControlState
' 機  能：コントロール状態周回管理
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Public Sub zsubControlState(Optional ByVal blnRemote As Boolean = False, Optional ByVal blnMode As Boolean = False)

    Dim lngAns      As Long
    
    If Status_Establish = E_EstablishControlState.eecs_Comp Then
        ' 通信確立状態(S1F13,14送受信完了)
        If Me.SessionCtrl.Status_LineMode < 2 Then
            ' Off-Line中
            Select Case Status_HostLine
            
                Case E_HostLineStatus.ehls_EqOffLine
                    ' 装置Off-Line状態
                    ' オペレータ操作待ち
                    
                Case E_HostLineStatus.ehls_AttemptOnLine
                    ' オンライン確立試行
                    If blnMode Then
                        mblnModeRemote = blnRemote
                    Else
                        mblnModeRemote = mtypLineStateSet.blnBootModeRemote
                    End If
                    lngAns& = Me.CreateStdSequence(E_SemiCtrlEVTID.escd_OnLineCheckFromEq)
                    If lngAns& <= 0& Then
                        Call Me.LogPrint("SemiControl.zsubControlState:Sequence can not be generated Reason: " & Trim(CStr(lngAns&)), True)
                    End If
                    
                    Me.SessionCtrl.Status_LineMode = 1
                    Call Me.SetOnlineMode(ehls_AttemptChange)
                                        
                Case E_HostLineStatus.ehls_HostOffLine
                    ' Host Off-Line状態
                    ' HostからのS1F15受信待ち
                                    
                Case E_HostLineStatus.ehls_OnLine
                    ' オンライン状態
                    If mtypLineStateSet.blnBootModeRemote Then
                        Me.SessionCtrl.Status_LineMode = 6
                        Call Me.SetControlMode(ehcs_ModeRemote)
                        Call Me.SetOnlineMode(ehls_OnLine)
                    Else
                        Me.SessionCtrl.Status_LineMode = 2
                        Call Me.SetControlMode(ehcs_ModeLocal)
                        Call Me.SetOnlineMode(ehls_OnLine)
                    End If
                    ' コントロール状態変化イベント報告
                    Call Check_ControlState
                    
            End Select
        End If
    End If

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubCycleSessionErr
' 機  能：ｾｯｼｮﾝｴﾗｰ周回管理
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubCycleSessionErr()

    Dim blnAns  As Boolean
    Dim blnMode As Boolean

    ' 定常時のｴﾗｰ
    If Me.Status_HostLine = E_HostLineStatus.ehls_OnLine And _
       (Me.Status_Establish = E_EstablishControlState.eecs_NoOperation Or _
        Me.Status_Establish = E_EstablishControlState.eecs_Comp) Then

        ' ｾｯｼｮﾝｴﾗｰの場合
        If Me.SessionCtrl.Status_Error <> 0 Then

            Select Case mtypLineStateSet.lngErrOperate&

                Case 0&  ' 1:Equipment OFF-LINE
                    ' Equipment OFF-LINEへ
                    Call Me.LogPrint("SemiControl.zsubCycleSessionErr:Session error stored value [" & Trim(CStr(Me.SessionCtrl.Status_Error)) & "] 'equipment OFF-LINE transition'")
                    If Me.SessionCtrl.Status_Error = 8 Then ' T8 Timeout時
                        Me.SessionCtrl.Status_LineMode = 0
                        Call Me.SetControlMode(E_HostControlStatus.ehcs_ModeLocal)
                        Call Me.SetOnlineMode(E_HostLineStatus.ehls_EqOffLine)
                    End If
                    Me.SessionCtrl.Status_Error = 0

                Case 1&  ' 1:Host OFF-LINE
                    ' Host OFF-LINEへ
                    Call Me.LogPrint("SemiControl.zsubCycleSessionErr: Session error stored value [" & Trim(CStr(Me.SessionCtrl.Status_Error)) & "] 'equipment Host OFF-LINE transition'")

                    If Me.SessionCtrl.Status_Error = 8 Then ' T8 Timeout時
                        Me.SessionCtrl.Status_LineMode = 0
                        Call Me.SetControlMode(E_HostControlStatus.ehcs_ModeLocal)
                        Call Me.SetOnlineMode(E_HostLineStatus.ehls_HostOffLine)
                    End If
                    Me.SessionCtrl.Status_Error = 0
                    
                Case Else ' 未知の設定
                    Call Me.LogPrint("SemiControl.zsubCycleSessionErr:Session error stored value [" & Trim(CStr(Me.SessionCtrl.Status_Error)) & "]unknown processing")
                    Me.SessionCtrl.Status_Error = 0

            End Select
        End If
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubCycleStackCtrl
' 機  能：ｽﾀｯｸ管理
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubCycleStackCtrl()

    Dim lngLp   As Long
    Dim lngHndl As Long
    
    
    ' 残存ｼｰｹﾝｽの監視と必要に応じた開放
    lngLp = 0
    Do While (lngLp < mclsSeqStack.Count)
    
        lngHndl = mclsSeqStack.Numeric(lngLp)
        
        If (Me.SessionCtrl.ExecSequenceAtach(lngHndl) Is Nothing) Then
            Call Me.LogPrint("SemiControl.timCycle_Timer:Delete sequence stack which can not be referenced ", True)
            lngHndl = 0
        Else
            If Me.SessionCtrl.ExecSequenceAtach(lngHndl).TimerSeq.Limit = 0 Then
                ' このｼｰｹﾝｽは滞留ﾀｲﾏｰ無効
            Else
                If Not Me.SessionCtrl.ExecSequenceAtach(lngHndl).TimerSeq.Status Then
                    ' このｼｰｹﾝｽはまだ処理中
                    If g_clsSemiControl.SessionCtrl.Status_LineMode = 0 Then
                        Call Me.LogPrint("SemiControl.timCycle_Timer:Deletion of residual sequence at OFF-LINE [" & Me.SessionCtrl.ExecSequenceAtach(lngHndl).Name & "]")
                        Call Me.SessionCtrl.ExecSequenceDelete(lngHndl)
                        lngHndl = 0
                    End If
                Else
                    ' 時間切れｼｰｹﾝｽ発見
                    
                    Call Me.LogPrint("SemiControl.timCycle_Timer: Delete dwelling sequence [" & Me.SessionCtrl.ExecSequenceAtach(lngHndl).Name & "]")
                    Call Me.SessionCtrl.ExecSequenceDelete(lngHndl)
                    lngHndl = 0
                End If
            End If
        End If
        
        If lngHndl = 0 Then
            Call mclsSeqStack.Delete(lngLp)
        Else
            lngLp = lngLp + 1
        End If
    Loop
                    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubPrint
' 機  能：画面のﾃｷｽﾄへﾃﾞｰﾀを表示する
' 引  数：String : 表示文字列
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubPrint(ByVal strText As String)

    Dim intPos  As Integer
    Dim strNow  As String
    
    
    Do While (MDEF_DISP_TEXT_MAX < Len(txtDisp.Text))
        intPos = InStrRev(txtDisp.Text, vbCrLf, , vbTextCompare)
        If intPos < 1 Then
            Exit Do
        End If
        txtDisp.Text = Left(txtDisp.Text, (intPos - 1))
    Loop
    
    If strText <> "" Then
        strNow = Format(Now(), "HH:NN:SS") & " "
        txtDisp.Text = strNow & strText & vbCrLf & txtDisp.Text
    End If
    
End Sub


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecInitialize
' 機  能：SEMI制御ﾓｼﾞｭｰﾙ全体の初期化
' 引  数：Boolean : ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞｵﾌﾟｼｮﾝ
' 戻り値：Long : 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecInitialize(Optional ByVal blnView As Boolean = False) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strFile As String
    Dim pEcid   As EcidUnit
    Dim pOpal   As New OpalClass
    Dim pList   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    
    ' 重複初期化ﾁｪｯｸ
    If FmintInit <> 0 Then
        If FmintInit = 1 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Reinitialization occurred during initialization ", True)
        Else
            Call Me.LogPrint("SemiControl.ExecInitialize:Duplicate initialization occurred ", True)
        End If
        lngRet = -2
        GoTo ExitFunc
    End If
    FmintInit = 1
    
    
    Call Me.LogPrint("SemiControl.ExecInitialize:Initialization start")
    
    
    ' ｾｯｼｮﾝ定義情報初期化
    Call SEMILIB_SessionConfigClear(mtypSessionConfig)
    lngAns = SEMILIB_SessionConfigLoad(MDEF_CONFIG_FILE, mtypSessionConfig)
    If lngAns <> 0 Then
        Call Me.LogPrint("SemiControl.ExecInitialize:Session definition file load error [" & Trim(CStr(lngAns)) & "]", True)
        lngRet = -3
        GoTo ExitFunc
    End If
    Call SEMILIB_ConfigMemPut(mtypSessionConfig)
    
    
    ' ｾｯｼｮﾝ制御ｸﾗｽ
    Set SessionCtrl = New SessionUnit
    Call Me.LogPrint("SemiControl.ExecInitialize:Instantiation of session control module completed")
    
    Set SessionCtrl.LogClass = mclsLog
    
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾏｽﾀｰﾘｽﾄ
    Set FmclsMasterSFD = New StreamFunctionFolder
    Call Me.LogPrint("SemiControl.ExecInitialize:Instance generation of stream function master list completed")
    
    If Not pOpal.GetTreeFileList(MDEF_SFD_PATH, "*" & DEF_SEMILIB_SFD_FILEEXT, pList) Then
        Call Me.LogPrint("SemiControl.ExecInitialize:Enumeration of stream function definition file ", True)
        lngRet = -4
        GoTo ExitFunc
    End If
    
    If pList.Count < 1 Then
        Call Me.LogPrint("SemiControl.ExecInitialize:Number of stream function definition files insufficient ", True)
        lngRet = -4
        GoTo ExitFunc
    End If
    
    Do While (0 < pList.Count)
        strFile = pList.Strings(0)
        Call FmclsMasterSFD.AllocateLoad(strFile)
        Call pList.Delete(0)
    Loop
    Call Me.LogPrint("SemiControl.ExecInitialize:Stream function definition complete")
    
    
    ' ｼｰｹﾝｽ定義ﾏｽﾀｰﾘｽﾄ
    Set FmclsMasterSEQ = New MessageSequenceFolder
    Call Me.LogPrint("SemiControl.ExecInitialize:Completed instance creation of sequence master list")
    
    If Not pOpal.GetTreeFileList(MDEF_SEQ_PATH, "*" & DEF_SEMILIB_SEQ_FILEEXT, pList) Then
        Call Me.LogPrint("SemiControl.ExecInitialize:Unable to enumerate sequence definition file", True)
        lngRet = -5
        GoTo ExitFunc
    End If
    
    If pList.Count < 1 Then
        Call Me.LogPrint("SemiControl.ExecInitialize:Number of sequence definition files insufficient", True)
        lngRet = -5
        GoTo ExitFunc
    End If
    
    Do While (0 < pList.Count)
        strFile = pList.Strings(0)
        Call FmclsMasterSEQ.AllocateLoad(strFile, FmclsMasterSFD)
        Call pList.Delete(0)
    Loop
    Call Me.LogPrint("SemiControl.ExecInitialize:Sequence definition complete")
    
    
    ' ｼｰｹﾝｽﾊﾝﾄﾞﾙｽﾀｯｸ
    Set mclsSeqStack = New NumericListClass
    Call Me.LogPrint("SemiControl.ExecInitialize:Instance generation completed for sequence handle stack")
    
    
    ' ECID機能初期化
    If (g_clsEcidFolder Is Nothing) Then
        Set g_clsEcidFolder = New EcidFolder
        lngAns = g_clsEcidFolder.ExecInitialize(True)
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:ECID list initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -6
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Completed initialization of ECID list")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of ECID list")
    End If
        
        
    ' ｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗ初期化
    If (g_clsEventCtrl Is Nothing) Then
        Set g_clsEventCtrl = New EventControl
        lngAns = g_clsEventCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Event controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -7
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Event controller initialization completed")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of event controller")
    End If


    ' ｽﾃｰﾀｽｺﾝﾄﾛｰﾗ初期化
    If (g_clsStatusCtrl Is Nothing) Then
        Set g_clsStatusCtrl = New StatusControl
        lngAns = g_clsStatusCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Status controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -8
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:: Status controller initialization completed")
        
        ' Ins. 2015/10/14 by Y.Tanabe ***>
        Call g_clsStatusCtrl.SetSVID_EqSerialNum(g_typSystemParam.typEquipment.strEquipmentNo$)
        Call g_clsStatusCtrl.SetSVID_EqModel(g_typSystemParam.typEquipment.strEquipmentModel$)
        ' <***
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of status controller")
    End If
    
    
    ' ECIDｺﾝﾄﾛｰﾗ初期化
    If (g_clsEcidCtrl Is Nothing) Then
        Set g_clsEcidCtrl = New EcidControl
        lngAns = g_clsEcidCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:ECID controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -9
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Completion of initialization of ECID controller")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of ECID controller")
    End If
    
    
    ' ﾘﾓｰﾄｺﾝﾄﾛｰﾗ初期化
    If (g_clsRemoteCtrl Is Nothing) Then
        Set g_clsRemoteCtrl = New RemoteControl
        lngAns = g_clsRemoteCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Remote controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -10
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Remote controller initialization completed")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of remote controller")
    End If
    
    
    ' ﾀｰﾐﾅﾙｺﾝﾄﾛｰﾗ初期化
    If (g_clsTerminalCtrl Is Nothing) Then
        Set g_clsTerminalCtrl = New TerminalControl
        lngAns = g_clsTerminalCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Terminal controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -11
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Terminal controller initialization completed")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omit initialization of terminal controller")
    End If
    
    
    ' ｱﾗｰﾑｺﾝﾄﾛｰﾗ初期化
    If (g_clsAlarmCtrl Is Nothing) Then
        Set g_clsAlarmCtrl = New AlarmControl
        lngAns = g_clsAlarmCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Alarm controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -12
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Alarm controller initialization completed")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omit the initialization of the alarm controller")
    End If
    
    
    ' ﾚｼﾋﾟｺﾝﾄﾛｰﾗ初期化
    If (g_clsRecipeCtrl Is Nothing) Then
        Set g_clsRecipeCtrl = New RecipeControl
        lngAns = g_clsRecipeCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Recipe controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -13
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Completion of initialization of recipe controller")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of recipe controller")
    End If
    
        
    ' ﾄﾚｰｽｺﾝﾄﾛｰﾗ初期化
    If (g_clsTraceCtrl Is Nothing) Then
        Set g_clsTraceCtrl = New TraceControl
        lngAns = g_clsTraceCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Trace controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -13
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Trace controller initialization completed")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of trace controller")
    End If
    
    ' ｷｬﾘｱｱｸｼｮﾝｺﾝﾄﾛｰﾗ初期化
    If (g_clsCarrierActionCtrl Is Nothing) Then
        Set g_clsCarrierActionCtrl = New CarrierActionControl
        lngAns = g_clsCarrierActionCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Carrier action controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -13
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Completed initialization of carrier action controller")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of carrier action controller")
    End If
    
    ' ｱｸｾｽﾓｰﾄﾞ変更ｺﾝﾄﾛｰﾗ初期化
    If (g_clsChangeAccessCtrl Is Nothing) Then
        Set g_clsChangeAccessCtrl = New ChangeAccessControl
        lngAns = g_clsChangeAccessCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Access mode change controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -13
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Initialization completed for access mode change controller")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omit initialization of access mode change controller")
    End If
    
    ' ﾌﾟﾛｾｽ管理ｺﾝﾄﾛｰﾗ初期化
    If (g_clsProcessManageCtrl Is Nothing) Then
        Set g_clsProcessManageCtrl = New ProcessManagementControl
        lngAns = g_clsProcessManageCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Process management controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -13
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Process management controller initialization completed")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of process management controller")
    End If
    
    ' ｵﾌﾞｼﾞｪｸﾄｻｰﾋﾞｽｺﾝﾄﾛｰﾗ初期化
    If (g_clsObjectServiceCtrl Is Nothing) Then
        Set g_clsObjectServiceCtrl = New ObjectServiceControl
        lngAns = g_clsObjectServiceCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize:Object service controller initialization error [" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -13
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize:Completed initialization of object service controller")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize:Omitting initialization of object service controller")
    End If
    
    ' Ins. 2015/12/01 by Y.Tanabe ***>
    ' 基板ﾄﾗｯｷﾝｸﾞｻｰﾋﾞｽｺﾝﾄﾛｰﾗ初期化
    If (g_clsSubstrateTrackingCtrl Is Nothing) Then
        Set g_clsSubstrateTrackingCtrl = New SubstrateControl
        lngAns = g_clsSubstrateTrackingCtrl.ExecInitialize
        If lngAns <> 0 Then
            Call Me.LogPrint("SemiControl.ExecInitialize: initialization error of board tracking service controller[" & Trim(CStr(lngAns)) & "]", True)
            lngRet = -13
            GoTo ExitFunc
        End If
        Call Me.LogPrint("SemiControl.ExecInitialize: completion of substrate tracking service controller initialization")
    Else
        Call Me.LogPrint("SemiControl.ExecInitialize: initialization of substrate tracking service controller omitted")
    End If
    ' <***
            
    ' 起動時設定の取得
    With mtypLineStateSet
                
        '  起動時接続 0:Equipment Off-Line 1:Attempt On-Line 2:Host Off-Line 3: On-Line
        Set pEcid = g_clsEcidFolder.UnitByName(CStr(E_EcidList.InitControlState))
        If (pEcid Is Nothing) Then
            Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.InitControlState) & "Unable to acquire (set to OFF-LINE at startup)", True)
            .lngBootOnLine& = E_HostLineStatus.ehls_EqOffLine
        Else
            If pEcid.lngValue < pEcid.lngValueMin Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.InitControlState) & "Less than the lower limit (ON-LINE) at startup is the default value" & Trim(CStr(pEcid.lngValueDef)) & "be set)", True)
                .lngBootOnLine& = CLng(pEcid.lngValueDef)
            ElseIf pEcid.lngValueMax < pEcid.lngValue Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.InitControlState) & "Upper limit exceeded (ON-LINE) at startup is the default value" & Trim(CStr(pEcid.lngValueDef)) & "be set)", True)
                .lngBootOnLine& = CLng(pEcid.lngValueDef)
            Else
                If pEcid.lngValue = 0 Then
                    Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.InitControlState) & "Setting value Set to OFF-LINE at startup")
                    .lngBootOnLine& = E_HostLineStatus.ehls_EqOffLine
                ElseIf pEcid.lngValue = 1 Then
                    Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.InitControlState) & "Setting value Startup Attempt Set to ON-LINE")
                    .lngBootOnLine& = E_HostLineStatus.ehls_AttemptOnLine
                ElseIf pEcid.lngValue = 2 Then
                    Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.InitControlState) & "Setting value Set to Host OFF-LINE at startup")
                    .lngBootOnLine& = E_HostLineStatus.ehls_HostOffLine
                ElseIf pEcid.lngValue = 3 Then
                    Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.InitControlState) & "Setting value Set to ON-LINE at startup")
                    .lngBootOnLine& = E_HostLineStatus.ehls_OnLine
                Else
                    Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.InitControlState) & "Setting value Startup device OFF-LINE be set")
                    .lngBootOnLine& = E_HostLineStatus.ehls_EqOffLine
                End If
            End If
        End If
        Set pEcid = Nothing
        
        '  起動時接続の場合の制御ﾓｰﾄﾞ True:ﾘﾓｰﾄ False:ﾛｰｶﾙ
        Set pEcid = g_clsEcidFolder.UnitByName(CStr(E_EcidList.LocalRemoteState))
        If (pEcid Is Nothing) Then
            Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.LocalRemoteState) & "Unable to acquire (startup control state set locally)", True)
            .blnBootModeRemote = False
        Else
            If pEcid.lngValue < pEcid.lngValueMin Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.LocalRemoteState) & "Less than the lower limit (the control state at startup is the default value" & Trim(CStr(pEcid.lngValueDef)) & " be set)", True)
                .blnBootModeRemote = CLng(pEcid.lngValueDef)
            ElseIf pEcid.lngValueMax < pEcid.lngValue Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.LocalRemoteState) & "Upper limit exceeded (activation control state is default value ", True)
                .blnBootModeRemote = CLng(pEcid.lngValueDef)
            Else
                If pEcid.lngValue = 0 Then
                    Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.LocalRemoteState) & "Setting value At startup Control state is local setting")
                    .blnBootModeRemote = False
                Else
                    Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.LocalRemoteState) & "Setting value At startup Control state is remote setting")
                    .blnBootModeRemote = True
                End If
            End If
        End If
        Set pEcid = Nothing
        
        ' Establish試行間隔
        Set pEcid = g_clsEcidFolder.UnitByName(CStr(E_EcidList.CommTimeout))
        If (pEcid Is Nothing) Then
            Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommTimeout) & "Acquisition not possible (Establish interval set to fixed value 30 seconds)", True)
            .lngEstablishWdt = 30000&   ' 既定値30秒
        Else
            If pEcid.lngValue < pEcid.lngValueMin Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommTimeout) & "Lower limit value (Establish interval is default value" & Trim(CStr(pEcid.lngValueDef)) & "be set for seconds)", True)
                .lngEstablishWdt = pEcid.lngValueDef    ' 既定値
                
            ElseIf pEcid.lngValueMax < pEcid.lngValue Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommTimeout) & "Upper limit exceeded (Establish interval is the default value " & Trim(CStr(pEcid.lngValueDef)) & "be set for seconds)", True)
                .lngEstablishWdt = pEcid.lngValueDef    ' 既定値
            Else
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommTimeout) & "Set value Establish interval" & Trim(CStr(pEcid.lngValue)) & "seconds")
                .lngEstablishWdt = pEcid.lngValue       ' 取得値
            End If
        End If
        .lngEstablishWdt = .lngEstablishWdt * 1000&
        Set pEcid = Nothing
        
        ' Establish試行回数 (0:制限なし n:試行上限)
        .lngEstablishCount = 0  ' 今回、仕様無いので 0
        
        '  Err後の挙動 0:Equipment Off-Line 1:Host Off-Line
        Set pEcid = g_clsEcidFolder.UnitByName(CStr(E_EcidList.CommErrorState))
        If (pEcid Is Nothing) Then
            Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommErrorState) & "Unable to acquire (Behavior when Err is fixed value 0: Device OFF - LINE set to setting", True)
            .lngErrOperate& = E_HostLineStatus.ehls_EqOffLine
        Else
            If pEcid.lngValue < pEcid.lngValueMin Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommErrorState) & "Below the lower limit value (Behavior at Err is the default value" & Trim(CStr(pEcid.lngValueDef)) & "be set", True)
                .lngErrOperate& = pEcid.lngValueDef      ' 既定値
                
            ElseIf pEcid.lngValueMax < pEcid.lngValue Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommErrorState) & "Upper limit exceeded (Behavior at Err is default value" & Trim(CStr(pEcid.lngValueDef)) & "be set", True)
                .lngErrOperate& = pEcid.lngValueDef      ' 既定値

            Else
                Select Case pEcid.lngValue
                    Case 0:     .lngErrOperate& = E_HostLineStatus.ehls_EqOffLine: Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommErrorState) & "Err behavior setting device OFF-LINE")
                    Case 1:     .lngErrOperate& = E_HostLineStatus.ehls_HostOffLine: Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommErrorState) & "Err behavior setting device Host OFF-LINE")
                    Case Else:  .lngErrOperate& = pEcid.lngValueDef: Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommErrorState) & "behavior setting when Err Default value")
                End Select
            End If
        End If
        Set pEcid = Nothing
        
        ' Time Format
        Set pEcid = g_clsEcidFolder.UnitByName(CStr(E_EcidList.TimeFormat))
        If (pEcid Is Nothing) Then
            Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.TimeFormat) & "Acquisition not possible (Time Format is set to Extendde Format)", True)
            .lngTimeFormat = 2&   ' Extendde Format
        Else
            If pEcid.lngValue < pEcid.lngValueMin Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.TimeFormat) & "Less than the lower limit (Time Format is the default value" & Trim(CStr(pEcid.lngValueDef)) & "be set", True)
                .lngTimeFormat = pEcid.lngValueDef    ' 既定値
                
            ElseIf pEcid.lngValueMax < pEcid.lngValue Then
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommTimeout) & "Upper limit exceeded (Time Format is the default value " & Trim(CStr(pEcid.lngValueDef)) & "be set", True)
                .lngTimeFormat = pEcid.lngValueDef    ' 既定値
            Else
                Call Me.LogPrint("SemiControl.ExecInitialize:ECID-" & CStr(E_EcidList.CommTimeout) & "Set value Time Format is" & Trim(CStr(pEcid.lngValue)))
                .lngTimeFormat = pEcid.lngValue       ' 取得値
            End If
        End If
        Set pEcid = Nothing
    
    End With
    
    ' 表示ﾓｰﾄﾞ記憶
    mblnView = blnView
    If mblnView Then
        Call Me.LogPrint("SemiControl.ExecInitialize: display mode argument valid", True)
    End If
        
        
    mlngEstablishCount = 0
    mclsEstablishWdt.Limit = mtypLineStateSet.lngEstablishWdt
    
    Me.SessionCtrl.Status_LineMode = 0
    If mtypLineStateSet.lngBootOnLine& = 0& Then
        Call SetOnlineMode(E_HostLineStatus.ehls_EqOffLine)
    ElseIf mtypLineStateSet.lngBootOnLine& = 1& Then
        Call SetOnlineMode(E_HostLineStatus.ehls_HostOffLine)
    ElseIf mtypLineStateSet.lngBootOnLine& = 2& Then
        Call SetOnlineMode(E_HostLineStatus.ehls_AttemptOnLine)
    ElseIf mtypLineStateSet.lngBootOnLine& = 4& Then
        Call SetOnlineMode(E_HostLineStatus.ehls_OnLine)
    End If
    
    Call SetControlMode(E_HostControlStatus.ehcs_ModeLocal)
    Call zsubSetEstablishState(E_EstablishControlState.eecs_NoOperation)
    
    
    timCycle.Interval = MDEF_CYCLE_INTERVAL
    timCycle.Enabled = True
        
    Me.Caption = "SEMI I/F - " & mtypSessionConfig.strName
    
    
    ' 初期化完了を記憶
    FmintInit = 2
    mblnCritical = False
    
    
    Call Me.LogPrint("SemiControl.ExecInitialize: initialization completion")
        
        
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    Set pEcid = Nothing
    ExecInitialize = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecTerminate
' 機  能：SEMI制御ﾓｼﾞｭｰﾙ全体の終了
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ExecTerminate()

    Call Err.Clear
    On Error Resume Next
    
    
    Call Me.LogPrint("SemiControl.ExecTerminate: end")
    
    timCycle.Enabled = False
    
    Me.Caption = "SemiControl"
    
    Set g_clsCarrierActionCtrl = Nothing
    Set g_clsChangeAccessCtrl = Nothing
    Set g_clsProcessManageCtrl = Nothing
    Set g_clsObjectServiceCtrl = Nothing
    ' Ins. 2015/12/01 by Y.Tanabe ***>
    Set g_clsSubstrateTrackingCtrl = Nothing
    ' <***
    
    Set g_clsTraceCtrl = Nothing        ' ﾄﾚｰｽｺﾝﾄﾛｰﾗ開放
    Set g_clsRecipeCtrl = Nothing       ' ﾚｼﾋﾟｺﾝﾄﾛｰﾗ開放
    Set g_clsAlarmCtrl = Nothing        ' ｱﾗｰﾑｺﾝﾄﾛｰﾗ開放
    Set g_clsTerminalCtrl = Nothing     ' ﾀｰﾐﾅﾙｺﾝﾄﾛｰﾗ開放
    Set g_clsRemoteCtrl = Nothing       ' ﾘﾓｰﾄｺﾝﾄﾛｰﾗ開放
    Set g_clsEcidCtrl = Nothing         ' ECIDｺﾝﾄﾛｰﾗ開放
    Set g_clsStatusCtrl = Nothing       ' ｽﾃｰﾀｽｺﾝﾄﾛｰﾗ開放
    Set g_clsEventCtrl = Nothing        ' ｲﾍﾞﾝﾄｺﾝﾄﾛｰﾗ開放
    
    
    ' ECID機能停止＆開放
    Call g_clsEcidFolder.ExecTerminate
    Set g_clsEcidFolder = Nothing
    
    
    ' ｾｯｼｮﾝ制御ｸﾗｽ停止
    If Not (SessionCtrl Is Nothing) Then
        Call SessionCtrl.ExecTerminate(True)    ' 即停止型で呼ぶ
        Call Me.LogPrint("SemiControl.Form_Unload: completion of suspension of session control module")
    
        Set SessionCtrl = Nothing
        Call Me.LogPrint("SemiControl.Form_Unload: release of instance of session control module completed")
    End If
    
    
    ' ｼｰｹﾝｽﾊﾝﾄﾞﾙのｽﾀｯｸ開放(途中でも捨てる)
    If Not (mclsSeqStack Is Nothing) Then
        Set mclsSeqStack = Nothing
        Call Me.LogPrint("SemiControl.Form_Unload: instance release of sequence handle stack completed")
    End If
    
    
    ' ｼｰｹﾝｽ定義ﾏｽﾀｰﾘｽﾄ開放
    If Not (FmclsMasterSEQ Is Nothing) Then
        Call FmclsMasterSEQ.ReleaseByIndex(-1)
        Set FmclsMasterSEQ = Nothing
        Call Me.LogPrint("SemiControl.Form_Unload: instance release of sequence master list completed")
    End If
    
    
    ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾏｽﾀｰﾘｽﾄ開放
    If Not (FmclsMasterSFD Is Nothing) Then
        Call FmclsMasterSFD.ReleaseByIndex(-1)
        Set FmclsMasterSFD = Nothing
        Call Me.LogPrint("SemiControl.Form_Unload: release of instance of stream function master list completed")
    End If
    
    
    ' 落とし忘れ対策
    Call SEMILIB_DllSystemStop(True)
    
    
    Call Me.LogPrint("SemiControl.ExecTerminate: finish complete")


    mblnCritical = False
    mblnActive = False
    mblnView = False
    FmintInit = 0
    
    Call Me.Hide
    
    On Error GoTo 0
    
End Sub


' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListSEQ
' 出   力：ｼｰｹﾝｽ定義ﾏｽﾀｰﾘｽﾄへの参照
' ===========================================================================
Public Property Get ListSEQ() As MessageSequenceFolder

    Set ListSEQ = FmclsMasterSEQ
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListSFD
' 出   力：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾏｽﾀｰﾘｽﾄへの参照
' ===========================================================================
Public Property Get ListSFD() As StreamFunctionFolder

    Set ListSFD = FmclsMasterSFD
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LogPrint
' 機  能：ｲﾍﾞﾝﾄﾛｸﾞを書き込む
' 引  数：String : ﾛｸﾞ文字
'         Boolean : ﾏｰｸﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub LogPrint(ByVal strMsg As String, Optional ByVal blnFlag As Boolean = False)

    Call mclsLog.EventLogPut(strMsg, blnFlag)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LogPrintEx
' 機  能：ｲﾍﾞﾝﾄﾛｸﾞを書き込む
' 引  数：StringListClass : ﾛｸﾞ文字
'         Boolean : ﾏｰｸﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub LogPrintEx(ByRef pList As StringListClass, Optional ByVal blnFlag As Boolean = False)

    If (pList Is Nothing) Then
        Call Me.LogPrint("SemiControl.LogPrintEx: argument list which can not be referred", True)
    Else
        Call mclsLog.EventLogPutEx(pList, blnFlag)
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubProcessEvent
' 機  能：ｼｰｹﾝｽｽﾀｯｸのﾊﾝﾄﾞﾙを処理する
' 引  数：Long : ｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubProcessEvent(ByVal lngIndex As Long)

    Dim lngSeqHandle    As Long
    Dim lngResult       As Long
    
    
    lngSeqHandle = mclsSeqStack.Numeric(lngIndex)
    lngResult = lngSeqHandle
    
    
    ' 自身のﾓｼﾞｭｰﾙ内で対応しているｼｰｹﾝｽの処理
    Call Me.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ制御ｸﾗｽによる対応
    Call g_clsEventCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    
    ' ｽﾃｰﾀｽ制御ｸﾗｽによる対応
    Call g_clsStatusCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    
    ' ECID制御ｸﾗｽによる対応
    Call g_clsEcidCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    
    ' ﾘﾓｰﾄ制御ｸﾗｽによる対応
    Call g_clsRemoteCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    
    ' ﾀｰﾐﾅﾙ制御ｸﾗｽによる対応
    Call g_clsTerminalCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    
    ' ｱﾗｰﾑ制御ｸﾗｽによる対応
    Call g_clsAlarmCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    
    ' ﾚｼﾋﾟ制御ｸﾗｽによる対応
    Call g_clsRecipeCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    
    ' ﾄﾚｰｽ制御ｸﾗｽによる対応
    Call g_clsTraceCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    ' ｷｬﾘｱｱｸｼｮﾝｸﾗｽによる対応
    Call g_clsCarrierActionCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    ' ｱｸｾｽﾓｰﾄﾞ変更ｸﾗｽによる対応
    Call g_clsChangeAccessCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    ' ﾌﾟﾛｾｽ管理ｸﾗｽによる対応
    Call g_clsProcessManageCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If

    ' ｵﾌﾞｼﾞｪｸﾄｻｰﾋﾞｽｸﾗｽによる対応
    Call g_clsObjectServiceCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    
    ' Ins. 2015/12/01 by Y.Tanabe ***>
    ' ｵﾌﾞｼﾞｪｸﾄｻｰﾋﾞｽｸﾗｽによる対応
    Call g_clsSubstrateTrackingCtrl.ProcessEvent(lngResult)
    If lngResult <= 0 Then
        If lngResult < 0 Then
            ' 終了したので削除まで実施
            GoSub zsubProcessEvent_Del
        End If
        GoTo ExitFunc
    End If
    ' <***
    
    ' fix_op 次のﾓｼﾞｭｰﾙをここ以降に
    
    
    If lngSeqHandle <> 0 Then
        Call Me.LogPrint("SemiControl.zsubProcessEvent: unknown sequence cannot find target processing mode[" & Trim(CStr(lngSeqHandle)) & "]", True)
    End If


ExitFunc:
Exit Sub

zsubProcessEvent_Del:
    Call mclsSeqStack.Delete(lngIndex)
    lngResult = SessionCtrl.ExecSequenceDelete(lngSeqHandle)
    If lngResult = 0 Then
        Call Me.LogPrint("SemiControl.zsubProcessEvent: remove the handle sequentially: " & Trim(CStr(lngSeqHandle)))
    Else
        Call Me.LogPrint("SemiControl.zsubProcessEvent: Sequence missing fault handling: " & Trim(CStr(lngSeqHandle)), True)
    End If
Return

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ProcessEvent
' 機  能：ｲﾍﾞﾝﾄの推移を受け取る
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ  (処理した場合は0として返す)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ProcessEvent(ByRef lngSeqHandle As Long)

    Dim strName As String


    If (Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle) Is Nothing) Then
        Call Me.LogPrint("SemiControl.ProcessEvent: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    strName = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle).Name
    strName = Left(strName, InStrRev(strName, "_", , vbTextCompare) - 1)
    
    
    ' 本ﾓｼﾞｭｰﾙの対応ｼｰｹﾝｽごとに振り分け
    Select Case strName
    
        Case UCase(MDEF_SEQNAME_EstablishFromEq)        ' 装置主導のEstablishｼｰｹﾝｽ
            Call zsubSeqEstablishFromEq(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_EstablishFromHost)      ' HOST主導のEstablishｼｰｹﾝｽ
            Call zsubSeqEstablishFromHost(lngSeqHandle)
        
        Case UCase(MDEF_SEQNAME_EstablishNowOnLine)     ' HOST主導のONLINE中のEstablish開始
            Call zsubSeqEstablishNowOnLine(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_OffLineFromHost)        ' HOST主導のOFF-LINE移行
            Call zsubSeqOffLineFromHost(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_OnLineCheckFromEq)      ' 装置主導のON-LINE確認
            Call zsubSeqOnLineCheckFromEq(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_OnLineCheckFromHost)    ' HOST主導のON-LINE確認
            Call zsubSeqOnLineCheckFromHost(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_RequestTimeData)        ' 装置主導の時刻合わせｼｰｹﾝｽ
            Call zsubSeqRequestTimeData(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_ReportTimeData)         ' 時刻報告
            Call zsubSeqReportTimeData(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_TimeDataSetRequest)     ' HOST主導の時刻合わせｼｰｹﾝｽ
            Call zsubSeqTimeDataSetRequest(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_LoopBackFromEq)         ' 装置主導のLoopBack
            Call zsubSeqLoopBackFromEq(lngSeqHandle)
            
        Case UCase(MDEF_SEQNAME_LoopBackFromHost)       ' HOST主導のLoopBack
            Call zsubSeqLoopBackFromHost(lngSeqHandle)
            
        Case UCase(DEF_SEMILIB_DISPATCH_S09F01)         ' S9F1 送出ｼｰｹﾝｽの固定名
            Call zsubSeqStream9(lngSeqHandle)
        
        Case UCase(DEF_SEMILIB_DISPATCH_S09F03)         ' S9F3 送出ｼｰｹﾝｽの固定名
            Call zsubSeqStream9(lngSeqHandle)
        
        Case UCase(DEF_SEMILIB_DISPATCH_S09F05)         ' S9F5 送出ｼｰｹﾝｽの固定名
            Call zsubSeqStream9(lngSeqHandle)
        
        Case UCase(DEF_SEMILIB_DISPATCH_S09F07)         ' S9F7 送出ｼｰｹﾝｽの固定名
            Call zsubSeqStream9(lngSeqHandle)
        
        Case UCase(DEF_SEMILIB_DISPATCH_S09F09)         ' S9F9 送出ｼｰｹﾝｽの固定名
            Call zsubSeqStream9(lngSeqHandle)
        
        Case UCase(DEF_SEMILIB_DISPATCH_S09F11)         ' S9F11 送出ｼｰｹﾝｽの固定名
            Call zsubSeqStream9(lngSeqHandle)
        
        Case UCase(DEF_SEMILIB_DISPATCH_S09F13)         ' S9F13 送出ｼｰｹﾝｽの固定名
            Call zsubSeqStream9(lngSeqHandle)
        
        Case Else
            ' このﾓｼﾞｭｰﾙ用のｼｰｹﾝｽではないので他のﾓｼﾞｭｰﾙへ伝播させる為、抜けます
            ' ※ 重要：他のﾓｼﾞｭｰﾙでｼｰｹﾝｽ推移処理させる為、ﾊﾝﾄﾞﾙ値はそのまま呼び出し元へ返す事
            
    End Select
    
ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEstablishFromEq
' 機  能：装置主導のEstablishのｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEstablishFromEq(ByRef lngSeqHandle As Long)

    Dim lngAns      As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pITEM       As ItemUnit
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle&)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: unknown sequence handle[" & Trim$(CStr(lngSeqHandle&)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s1f13 送信完了
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s1F13 送信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: transfer failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle& = -1&
                    mblnCritical = False
                    GoSub zsubSeqEstablishFromEq_NG
                    
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f13/14 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: transaction failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle& = -1&
                    mblnCritical = False
                    GoSub zsubSeqEstablishFromEq_NG
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f14 受信完了
                    
                    Set pITEM = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_COMMACK)
                    If (pITEM Is Nothing) Then
                        Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: project reference is not allowed" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_COMMACK, True)
                        lngSeqHandle& = -1&
                        mblnCritical = False
                    Else
                        Select Case pITEM.Value
                            Case 0      ' 了解応答
                                If Me.Status_Establish <> E_EstablishControlState.eecs_Comp Then
                                    Call zsubSetEstablishState(E_EstablishControlState.eecs_Comp)
                                    Call Me.SetOnlineMode(mtypLineStateSet.lngBootOnLine)
                                End If
                                lngSeqHandle& = -1&
                                
                            Case 1      ' 再試行応答
                                Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: rejection: " & .prSFUnit.NameSF, True)
                                lngSeqHandle& = -1&
                                mblnCritical = False
                                GoSub zsubSeqEstablishFromEq_NG
                                
                            Case Else   ' その他 (要するにs1f13は受付られない)
                                Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: project exception: " & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_COMMACK & "=" & Trim(CStr(pITEM.Value)), True)
                                lngSeqHandle& = -1&
                                mblnCritical = False
                                GoSub zsubSeqEstablishFromEq_NG
                        End Select
                    End If
                            
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f14 受信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: receiving fault｡G" & .prSFUnit.NameSF, True)
                    lngSeqHandle& = -1&
                    mblnCritical = False
                    GoSub zsubSeqEstablishFromEq_NG
                
                End If
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: unknown step status[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle& <> -1& Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: the sequence is completed[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pITEM = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqEstablishFromEq_NG:
    If Me.Status_Establish <> E_EstablishControlState.eecs_NoOperation Then
        If mtypLineStateSet.lngEstablishCount& = 0& Or mlngEstablishCount& < mtypLineStateSet.lngEstablishCount& Then
            ' 再試行可能
            If mtypLineStateSet.lngEstablishCount& = 0& Then
                Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq:Establish retry waiting for startup retry: unlimited waiting time: " & Trim(CStr(mclsEstablishWdt.Limit)) & "mSec]")
            Else
                mlngEstablishCount& = mlngEstablishCount& + 1&
                Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq:Establish retry waiting for startup retry｡G" & Trim(CStr(mlngEstablishCount&)) & "/" & Trim(CStr(mtypLineStateSet.lngEstablishCount&)) & "time waiting time: " & Trim(CStr(mclsEstablishWdt.Limit)) & "mSec]")
            End If
            Call mclsEstablishWdt.Reset
            Call zsubSetEstablishState(E_EstablishControlState.eecs_Wait)
        Else
            Call zsubSetEstablishState(E_EstablishControlState.eecs_Fail)
            Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: establish fault exit", True)
        End If
    Else
        Call Me.LogPrint("SemiControl.zsubSeqEstablishFromEq: in addition to the period of establishment process to establish the remaining behavior of the detection sequence (establishment stop)")
    End If
Return

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEstablishFromHost
' 機  能：HOST主導のEstablishのｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEstablishFromHost(ByRef lngSeqHandle As Long)

    Dim blnAns          As Boolean
    Dim lngAns          As Long
    Dim lngValue        As Long
    Dim strArray()      As String
    Dim strModel        As String
    Dim pSEQ            As MessageSequenceUnit
    Dim pList           As New StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc

    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle&)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: unknown sequence handle[" & Trim(CStr(lngSeqHandle&)) & "]", True)
        GoTo ExitFunc
    End If

    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)

                If pSEQ.Count <= pSEQ.prStep Then
                    Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle& = -1&
                    mblnCritical = False
                Else
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s1f13 受信完了

                        mblnCritical = True

                        pSEQ.prStep = 1
                        With pSEQ.StepByIndex(pSEQ.prStep)

                            ' ｱｲﾃﾑ操作前の確認
                            If (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_COMMACK) Is Nothing) Then
                                Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_COMMACK, True)
                                lngSeqHandle& = -1&
                                mblnCritical = False

                            ElseIf (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_MDLN) Is Nothing) Then
                                Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_MDLN, True)
                                lngSeqHandle& = -1&
                                mblnCritical = False

                            ElseIf (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SOFTREV) Is Nothing) Then
                                Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_SOFTREV, True)
                                lngSeqHandle& = -1&
                                mblnCritical = False

                            Else
                                ' COMMACK
                                If False Then
                                    ' fix_op ﾓﾆﾀｰのON-LINE移行不可理由が得られるのなら、以下で実施
                                    ' Call zsubSetEstablishState(E_EstablishControlState.eecs_NoOperation)
                                    ' .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_COMMACK).Value = n
                                    ' Me.SessionCtrl.Status_LineMode = 0 / 1
                                Else
                                    ' S1F13を2回以上受信した時、"NAK"を返す
                                    .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_COMMACK).Value = 0
                                End If

                                ' MDLN
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_MDLN).Value = Me.MDLN
' 20211221
                                ' SOFTREV
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SOFTREV).Value = "1.0." & Me.SOFTREV

                                ' s1f14を送信待機へ
                                Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                            End If

                        End With


                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s1f13 受信不良/ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                        Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: transaction illegal: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                        mblnCritical = False
                    End If
                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f14 送信完了
                    lngSeqHandle = -1

                    If Me.Status_Establish <> E_EstablishControlState.eecs_Comp Then
                        Call zsubSetEstablishState(E_EstablishControlState.eecs_Comp)
                        Call Me.SetOnlineMode(mtypLineStateSet.lngBootOnLine)
                        Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: HOST led Establish completed ")
                    End If

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f14 送信不良/ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: transaction illegal: " & .prSFUnit.NameSF, True)
                    mblnCritical = False
                End If
            End With

        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: sequence complete[" & pSEQ.Name & "]")
    End If


ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
    Erase strArray
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqEstablishNowOnLine
' 機  能：HOST主導のON-LINE中のEstablishのｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqEstablishNowOnLine(ByRef lngSeqHandle As Long)

    Dim lngAns      As Long
    Dim pSEQ        As MessageSequenceUnit

    Call Err.Clear
    On Error GoTo ErrFunc

    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqEstablishNowOnLine: unknown sequence handle [" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If

    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f17 受信完了

                    pSEQ.prStep = 1

                    With pSEQ.StepByIndex(pSEQ.prStep)

                        ' ｱｲﾃﾑ操作前の確認
                        If (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ONLACK) Is Nothing) Then
                            Call Me.LogPrint("SemiControl.zsubSeqEstablishNowOnLine: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_ONLACK, True)
                            lngSeqHandle = -1
                        Else
                            ' ONLACK
                            If Status_HostLine = E_HostLineStatus.ehls_HostOffLine Then
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ONLACK).Value = 0
                                Me.SessionCtrl.Status_LineMode = 1
                                Call Me.SetOnlineMode(ehls_AttemptChange)
                            
                            ElseIf Me.Status_HostLine = E_HostLineStatus.ehls_OnLine Then
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ONLACK).Value = 2
                            
                            Else
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ONLACK).Value = 1
                            End If

                            ' s1f18を送信待機へ
                            Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        End If

                    End With

                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f17 受信不良/ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqEstablishNowOnLine: transaction invalid" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With


        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f18 送信完了
                    lngSeqHandle = -1
                    
                    If .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ONLACK).Value = 0 Then
                        If mtypLineStateSet.blnBootModeRemote Then
                            Me.SessionCtrl.Status_LineMode = 6
                            Call Me.SetControlMode(ehcs_ModeRemote)
                            Call Me.SetOnlineMode(ehls_OnLine)
                        Else
                            Me.SessionCtrl.Status_LineMode = 2
                            Call Me.SetControlMode(ehcs_ModeLocal)
                            Call Me.SetOnlineMode(ehls_OnLine)
                        End If
                        
                        ' コントロール状態変化イベント報告
                        Call Check_ControlState
                    
                    End If
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f18 送信不良/ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqEstablishNowOnLine: transaction illegal:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With

        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqEstablishNowOnLine: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqEstablishNowOnLine: sequence complete[" & pSEQ.Name & "]")
    End If


ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqEstablishNowOnLine: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub
' <===

' ---------------------------------------------------------------------------
' 関数名：zsubSeqRequestTimeData
' 機  能：装置主導の時刻合わせｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqRequestTimeData(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim dtmAns  As Date
    Dim strVal  As String
    Dim pSEQ    As MessageSequenceUnit
    Dim pITEM   As ItemUnit
    Dim pOpal   As New OpalClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s2f17 送信完了
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s2F17 送信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    mblnCritical = False
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f17/18 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: transaction failure:" & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    mblnCritical = False
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f18 受信完了
                    
                    lngSeqHandle = -1   ' 結果を問わず、ここでｼｰｹﾝｽは完了させる
                    
                    Set pITEM = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TIME)
                    If (pITEM Is Nothing) Then
                        Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME, True)
                        mblnCritical = False
                    Else
                        strVal = pITEM.Value
                        lngAns& = fncSetTime(strVal$)
                        If lngAns = 0 Then
                            Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: time alignment implementation[" & strVal & "]")
                        
                        ElseIf lngAns& = -1 Then
                            Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: invalid item data" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME & ":'" & strVal & "'", True)
                            GoSub zsubSeqRequestTimeData_NG
                            
                        ElseIf lngAns& = -2 Then
                            Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: failed to change time zone" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME & ":'" & strVal & "'", True)
                            GoSub zsubSeqRequestTimeData_NG
                            
                        ElseIf lngAns& = -3 Then
                            Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: incorrect date / time data" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME & ":'" & strVal & "'", True)
                            GoSub zsubSeqRequestTimeData_NG
                            
                        End If
                    End If
                    Set pITEM = Nothing
                            
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f18 受信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: reception failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pITEM = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqRequestTimeData_NG:
    lngAns = Me.SessionCtrl.ExecDispatchS9TypeA(7, pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.Head)
    If lngAns <> 0 Then
        Call Me.LogPrint("SemiControl.zsubSeqRequestTimeData: reason for S9F7 transmission failure: " & Trim(CStr(lngAns)), True)
    End If
Return

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqTimeDataSetRequest
' 機  能：HOST主導の時刻合わせｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqTimeDataSetRequest(ByRef lngSeqHandle As Long)

    Dim lngAns      As Long
    Dim lngRet      As Long
    Dim dtmAns      As Date
    Dim strVal      As String
    Dim strArray()  As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pITEM       As ItemUnit
    Dim pOpal       As New OpalClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                    GoTo ExitProc
                End If
                    
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f31 受信完了
                
                    lngAns = 0
                    
                    Set pITEM = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TIME)
                    If (pITEM Is Nothing) Then
                        Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME, True)
                        lngAns = 1
                    End If
                    
                    If lngAns = 0 Then
                    
                        strVal = pITEM.Value
                        lngRet& = fncSetTime(strVal$)
                        If lngRet& = 0 Then
                            Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: time adjustment implementation[" & strVal & "]")
                        
                        ElseIf lngRet& = -1 Then
                            Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: invalid item data" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME & ":'" & strVal & "'", True)
                            lngAns = 1
                            
                        ElseIf lngRet& = -2 Then
                            Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: failed to change time zone" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME & ":'" & strVal & "'", True)
                            lngAns = 1
                            
                        ElseIf lngRet& = -3 Then
                            Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: incorrect date/time data " & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME & ":'" & strVal & "'", True)
                            lngAns = 1
                            
                        End If
                    End If
                    
                    Set pITEM = Nothing
                        
                    pSEQ.prStep = 1
                        
                    With pSEQ.StepByIndex(pSEQ.prStep)
                            
                        ' ｱｲﾃﾑ操作前の確認
                        If (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TIACK) Is Nothing) Then
                            Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIACK, True)
                            lngSeqHandle = -1
                        Else
                            ' TIACK
                            .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TIACK).Value = lngAns
                            
                            ' s2f32を送信待機へ
                            Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        End If
                        
                    End With
                    
                    Set pITEM = Nothing
                    
                        
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvTimeOut Then
                    ' s2f31 待機T9時間切れ
                    Call Me.LogPrint("SemiControl.zsubSeqEstablishFromHost: T9 exceeded:" & .prSFUnit.NameSF, True)
                    GoSub zsubSeqTimeDataSetRequest_T9
                    lngSeqHandle = -1
                    
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f31 受信不良/ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: transaction illegal: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    GoTo ExitProc
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f32 送信完了
                    lngSeqHandle = -1
                    GoTo ExitProc
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f32 送信不良/ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: transaction illegal: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    GoTo ExitProc
                End If
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
ExitProc:
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pITEM = Nothing
    Set pSEQ = Nothing
    Erase strArray
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

' fix_op s9f7送出用
zsubSeqTimeDataSetRequest_NG:
    lngAns = Me.SessionCtrl.ExecDispatchS9TypeA(7, pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.Head)
    If lngAns <> 0 Then
        Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest: reason for S9F7 transmission failure: " & Trim(CStr(lngAns)), True)
    End If
Return

zsubSeqTimeDataSetRequest_T9:
    ReDim strArray(0 To 1)
    strArray(0) = "S02F31"  ' MEXP
    strArray(1) = "DTS"     ' EDID
    lngAns = Me.SessionCtrl.ExecDispatchS9TypeC(13, strArray)
    If lngAns <> 0 Then
        Call Me.LogPrint("SemiControl.zsubSeqTimeDataSetRequest:reason for S9F13 transmission failure: " & Trim(CStr(lngAns)), True)
    End If
Return

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqLoopBackFromEq
' 機  能：装置主導のLoopBackｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqLoopBackFromEq(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim lngLp   As Long
    Dim dtmAns  As Date
    Dim strVal  As String
    Dim pSEQ    As MessageSequenceUnit
    Dim pItemP  As ItemUnit
    Dim pItemS  As ItemUnit
    Dim pAbs()  As Byte
    Dim pOpal   As New OpalClass
    Dim pSCOM   As New ScomClass
    Dim pList   As New StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s2f25 送信完了
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s2F25 送信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f25/26 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: transaction failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f26 受信完了
                    
                    Set pItemP = pSEQ.StepByIndex(0).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ABS)
                    Set pItemS = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ABS)
                    If (pItemS Is Nothing) Or (pItemP Is Nothing) Then
                        Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: item reference not available[" & MDEF_ITEMNAME_ABS & "]", True)
                    Else
                    
                        ' ﾓﾆﾀｰへ通知を先行
                        ReDim pAbs(0 To (pItemS.Count - 1))
                        lngLp = 0
                        Do While (lngLp < pItemS.Count)
                            pAbs(lngLp) = pItemS.Value(lngLp)
                            lngLp = lngLp + 1
                        Loop
                        strVal = pSCOM.BtoS(pAbs)
                        Call pList.Clear
                        Call pList.Add(strVal)  ' Recv
                        Call pList.Add("")      ' Send (書き換えない事で直前の物が表示される)
                        Call RecvLoopback(pList)
                        
                        If pItemS.Count <> pItemP.Count Then
                            Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: item data mismatch[" & MDEF_ITEMNAME_TIME & "]", True)
                            GoSub zsubSeqLoopBackFromEq_NG
                        Else
                            lngLp = 0
                            Do While (lngLp < pItemS.Count)
                                If pItemP.Value(lngLp) <> pItemS.Value(lngLp) Then
                                    Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: item data mismatch[" & MDEF_ITEMNAME_TIME & " (" & Trim(CStr(lngLp)) & ") ]", True)
                                    GoSub zsubSeqLoopBackFromEq_NG
                                    Exit Do
                                End If
                                lngLp = lngLp + 1
                            Loop
                            If pItemS.Count <= lngLp Then
                                Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: item collation completed")
                            End If
                        End If
                    End If
                    lngSeqHandle = -1
                            
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f26 受信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: reception failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Erase pAbs
    Set pItemP = Nothing
    Set pItemS = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq:exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

zsubSeqLoopBackFromEq_NG:
    lngAns = Me.SessionCtrl.ExecDispatchS9TypeA(7, pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.Head)
    If lngAns <> 0 Then
        Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromEq: reason for S9F7 transmission failure: " & Trim(CStr(lngAns)), True)
    End If
Return

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqLoopBackFromHost
' 機  能：HOST主導のLoopBackｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqLoopBackFromHost(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim lngLp   As Long
    Dim dtmAns  As Date
    Dim strVal  As String
    Dim pSEQ    As MessageSequenceUnit
    Dim pItemP  As ItemUnit
    Dim pItemS  As ItemUnit
    Dim pAbs()  As Byte
    Dim pOpal   As New OpalClass
    Dim pSCOM   As New ScomClass
    Dim pList   As New StringListClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromHost: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f25 受信完了
                    
                    pSEQ.prStep = 1
                    
                    Set pItemS = pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ABS)
                    Set pItemP = .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_ABS)
                    If (pItemS Is Nothing) Or (pItemP Is Nothing) Then
                        Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromHost: item reference not available[" & MDEF_ITEMNAME_ABS & "]", True)
                    Else
                        Call pItemS.Resize(pItemP.Count)
                        ReDim pAbs(0 To (pItemP.Count - 1))
                        lngLp = 0
                        Do While (lngLp < pItemP.Count)
                            pAbs(lngLp) = pItemP.Value(lngLp)
                            pItemS.Value(lngLp) = pAbs(lngLp)
                            lngLp = lngLp + 1
                        Loop
                    End If
                    
                    ' ﾓﾆﾀｰへ通知
                    strVal = pSCOM.BtoS(pAbs)
                    Call pList.Clear
                    Call pList.Add(strVal)  ' Recv
                    Call pList.Add(strVal)  ' Send (同じ物を送り返しているので同じ変数とした)
                    Call RecvLoopback(pList)
                    
                    ' s2f26を送信待機へ
                    Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                    
                            
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f25 受信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromHost: receive failed: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f26 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f26 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromHost: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromHost: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromHost: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Erase pAbs
    Set pItemP = Nothing
    Set pItemS = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqLoopBackFromHost: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqOffLineFromHost
' 機  能：HOST主導のOFF-LINE移行ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqOffLineFromHost(ByRef lngSeqHandle As Long)

    Dim lngAns      As Long
    Dim strModel    As String
    Dim pSEQ        As MessageSequenceUnit
    Dim pITEM       As ItemUnit
    Dim pOpal       As New OpalClass
    Dim pList       As New StringListClass

    Call Err.Clear
    On Error GoTo ErrFunc

    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqOffLineFromHost: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep

        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f15 受信完了

                    pSEQ.prStep = 1
                    With pSEQ.StepByIndex(pSEQ.prStep)

                        ' ｱｲﾃﾑ操作前の確認
                        If (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OFLACK) Is Nothing) Then
                            Call Me.LogPrint("SemiControl.zsubSeqOffLineFromHost: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_OFLACK, True)
                            lngSeqHandle& = -1&
                        Else
                            ' OFLACK
                            If Me.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
                                ' fix_op そもそもここに来ている事が誤りだが．．．
                                Call Me.LogPrint("SemiControl.zsubSeqOffLineFromHost: receive OFF-LINE transition during OFF-LINE" & .prSFUnit.NameSF, True)
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OFLACK).Value = 0
                            Else
                                Me.SessionCtrl.Status_LineMode = 2
                                Call Me.SetOnlineMode(E_HostLineStatus.ehls_HostOffLine)
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_OFLACK).Value = 0
                            End If

                            ' s1f16を送信待機へ
                            Call .prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                        End If
                    End With

                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f15 受信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqOffLineFromHost: reception failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle& = -1&

                End If
            End With

        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)

                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f16 送信完了
                    lngSeqHandle& = -1&

                    Call Me.SetControlMode(ehcs_ModeLocal)
                    Call Me.SetOnlineMode(ehls_HostOffLine)
                    
                    ' コントロール状態変化イベント報告
                    Call Check_ControlState

                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f16 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqOffLineFromHost: reception failure: " & .prSFUnit.NameSF, True)

                    Call Me.SetControlMode(ehcs_ModeLocal)
                    Call Me.SetOnlineMode(ehls_HostOffLine)
                    
                    ' コントロール状態変化イベント報告
                    Call Check_ControlState

                    lngSeqHandle& = -1&
                End If

            End With

        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqOffLineFromHost: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select

    If lngSeqHandle& <> -1& Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqOffLineFromHost: sequence complete[" & pSEQ.Name & "]")
    End If

ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqOffLineFromHost: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqOnLineCheckFromEq
' 機  能：装置主導のON-LINE確認ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqOnLineCheckFromEq(ByRef lngSeqHandle As Long)

    Dim lngAns      As Long
    Dim pSEQ        As MessageSequenceUnit
    Dim pITEM       As ItemUnit
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    If (Status_HostLine <> E_HostLineStatus.ehls_AttemptChange) Then
        Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromEq: execution timing error[" & Trim(CStr(lngSeqHandle&)) & "]", True)
        GoTo ExitFunc
    End If
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle&)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromEq: unknown sequence handle[" & Trim(CStr(lngSeqHandle&)) & "]", True)
        GoTo ExitFunc
    End If
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s1f1 送信完了
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s1F1 送信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromEq: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle& = -1&
                    mblnCritical = False
                    GoSub zsubSeqOnLineCheckFromEq_NG
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f13/14 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromEq: transaction failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle& = -1&
                    mblnCritical = False
                    GoSub zsubSeqOnLineCheckFromEq_NG
                End If
            End With
    
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f2 受信完了
                    lngSeqHandle& = -1&
                    
                    If mblnModeRemote Then
                        Me.SessionCtrl.Status_LineMode = 6
                        Call Me.SetControlMode(ehcs_ModeRemote)
                        Call Me.SetOnlineMode(ehls_OnLine)
                    Else
                        Me.SessionCtrl.Status_LineMode = 2
                        Call Me.SetControlMode(ehcs_ModeLocal)
                        Call Me.SetOnlineMode(ehls_OnLine)
                    End If
                    
                    ' コントロール状態変化イベント報告
                    Call Check_ControlState
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f2 受信失敗
                    
                    Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromEq: reception failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle& = -1&
                    mblnCritical = False
                    GoSub zsubSeqOnLineCheckFromEq_NG
                End If
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromEq: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
            GoSub zsubSeqOnLineCheckFromEq_NG
    End Select
    
    
    If lngSeqHandle& <> -1& Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromEq: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pITEM = Nothing
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromEq: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
    GoSub zsubSeqOnLineCheckFromEq_NG
GoTo ExitFunc

zsubSeqOnLineCheckFromEq_NG:
    Me.SessionCtrl.Status_LineMode = 0
    If mtypLineStateSet.lngErrOperate = 1 Then
        Call Me.SetOnlineMode(ehls_HostOffLine)
    Else
        Call Me.SetOnlineMode(ehls_EqOffLine)
    End If
Return

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqOnLineCheckFromHost
' 機  能：HOST主導のON-LINE確認ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqOnLineCheckFromHost(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim pSEQ    As MessageSequenceUnit
    Dim pOpal   As New OpalClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s1f1 受信完了
                        
                        pSEQ.prStep = 1
                        With pSEQ.StepByIndex(pSEQ.prStep)
                        
                            ' ｱｲﾃﾑ操作前の確認
                            If (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_MDLN) Is Nothing) Then
                                Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_MDLN, True)
                                lngSeqHandle = -1
                            
                            ElseIf (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SOFTREV) Is Nothing) Then
                                Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_SOFTREV, True)
                                lngSeqHandle = -1
                            
                            Else
                                
                                ' MDLN
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_MDLN).Value = Me.MDLN
                            ' 20211221 allen add
                                ' SOFTREV
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_SOFTREV).Value = "1.0." & Me.SOFTREV
                            
                                ' s1f2を送信待機へ
                                Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                            End If
                            
                        End With
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s1f1 受信失敗
                        Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s1f2 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s1f2 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: unknown step state [" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqOnLineCheckFromHost: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqReportTimeData
' 機  能：HOST主導の時刻報告要求ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqReportTimeData(ByRef lngSeqHandle As Long)

    Dim lngAns  As Long
    Dim pSEQ    As MessageSequenceUnit
    Dim pOpal   As New OpalClass
    

    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqReportTimeData: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                
                If pSEQ.Count <= pSEQ.prStep Then
                    Call Me.LogPrint("SemiControl.zsubSeqReportTimeData: sequence invalid" & pSEQ.Name, True)
                    lngSeqHandle = -1
                Else
                
                    If .prSFUnit.Status = E_SFStatus.est_Complete Then
                        ' s2f17 受信完了
                        
                        pSEQ.prStep = 1
                        With pSEQ.StepByIndex(pSEQ.prStep)
                        
                            ' ｱｲﾃﾑ操作前の確認
                            If (.prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TIME) Is Nothing) Then
                                Call Me.LogPrint("SemiControl.zsubSeqReportTimeData: item reference not available" & .prSFUnit.NameSF & "." & MDEF_ITEMNAME_TIME, True)
                                lngSeqHandle = -1
                            
                            Else
                                
                                ' TIME 'YYYYMMDDHHNNSSCC'
                                .prSFUnit.ListItem.UnitByName(MDEF_ITEMNAME_TIME).Value = GetNowTime_TimeFormat()
                            
                                ' s2f18を送信待機へ
                                Call pSEQ.StepByIndex(pSEQ.prStep).prSFUnit.StatusSet(E_SFStatus.est_SendWait)
                            End If
                            
                        End With
                            
                    ElseIf .prSFUnit.Status = E_SFStatus.est_RecvAbort Or _
                           .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                        ' s2f17 受信失敗
                        Call Me.LogPrint("SemiControl.zsubSeqReportTimeData: receive failed: " & .prSFUnit.NameSF, True)
                        lngSeqHandle = -1
                    
                    End If
                End If
            End With
            
        Case 1
            With pSEQ.StepByIndex(pSEQ.prStep)
            
                If .prSFUnit.Status = E_SFStatus.est_Complete Then
                    ' s2f18 送信完了
                    lngSeqHandle = -1
                
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s2f18 ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqReportTimeData: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
    
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqReportTimeData: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)

    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqReportTimeData: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
    Call Me.LogPrint("SemiControl.zsubSeqReportTimeData: exception[" & Trim(CStr(Err.Number)) & ":" & Err.Source & ":" & Err.Description, True)
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSeqStream9
' 機  能：ｽﾄﾘｰﾑ9の送出ｼｰｹﾝｽを処理する
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ (処理後、0:継続 -1:終了 を返す)
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSeqStream9(ByRef lngSeqHandle As Long)

    Dim pSEQ    As MessageSequenceUnit
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    Set pSEQ = Me.SessionCtrl.ExecSequenceAtach(lngSeqHandle)
    If (pSEQ Is Nothing) Then
        Call Me.LogPrint("SemiControl.zsubSeqStream9: unknown sequence handle[" & Trim(CStr(lngSeqHandle)) & "]", True)
        GoTo ExitFunc
    End If
    
    
    ' ｲﾍﾞﾝﾄ推移処理
    Select Case pSEQ.prStep
    
        Case 0
            With pSEQ.StepByIndex(pSEQ.prStep)
                If .prSFUnit.Status = E_SFStatus.est_Complete Or _
                   .prSFUnit.Status = E_SFStatus.est_WaitReply Then
                    ' s9fx 送信完了
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_SendAbort Then
                    ' s9Fx 送信失敗
                    Call Me.LogPrint("SemiControl.zsubSeqStream9: transmission failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                    
                ElseIf .prSFUnit.Status = E_SFStatus.est_ReplyTimeOut Or _
                       .prSFUnit.Status = E_SFStatus.est_TransactionFail Then
                    ' s9fx ﾄﾗﾝｻﾞｸｼｮﾝ失敗
                    Call Me.LogPrint("SemiControl.zsubSeqStream9: transaction failure: " & .prSFUnit.NameSF, True)
                    lngSeqHandle = -1
                End If
            End With
    
        Case Else
            Call Me.LogPrint("SemiControl.zsubSeqStream9: unknown step state[" & Trim(CStr(pSEQ.prStep)) & "]", True)
    
    End Select
    
    
    If lngSeqHandle <> -1 Then
        ' 処理後、継続中のﾊﾝﾄﾞﾙ (次回も続きあり)
        lngSeqHandle = 0
    Else
        ' 処理後、ここで終わりのﾊﾝﾄﾞﾙ (次回はありません)
        Call Me.LogPrint("SemiControl.zsubSeqStream9: sequence complete[" & pSEQ.Name & "]")
    End If
    
    
ExitFunc:
    On Error GoTo 0
    Set pSEQ = Nothing
Exit Sub

ErrFunc:
GoTo ExitFunc

End Sub

' ---------------------------------------------------------------------------
' 関数名：SetControlMode
' 機  能：外部からのLineControlｽﾃｰﾀｽの操作
' 引  数：E_HostControlStatus : ｽﾃｰﾀｽ値
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubSetEstablishState(ByVal enmState As E_EstablishControlState)

    If Me.Status_Establish <> enmState Then
        Call Me.LogPrint("SemiControl.zsubSetEstablishState: receiving a set of status: [" & Trim(CStr(CLng(enmState))) & "]")
        FmenmEstablishState = enmState
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Activate
' 機  能：自身の活性化ｲﾍﾞﾝﾄ
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Activate()

    mblnActive = True
    
    If Not mblnView Then
        Call Me.Hide
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_DblClick
' 機  能：ﾒｲﾝ画面のﾀﾞﾌﾞﾙｸﾘｯｸ処理
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_DblClick()

    Dim strMsg  As String
    Dim pOpal   As New OpalClass
    
    
    ' VBPからの実行時かつ表示ﾓｰﾄﾞ付き初期化の場合に限り、ﾊﾞｰｼﾞｮﾝﾀﾞｲｱﾛｸﾞを表示
    If pOpal.CheckIdeMode And mblnView Then
        strMsg = pOpal.GetAppVersionStr
        strMsg = "SEMI standard control module." & vbCrLf & "Module version " & strMsg
        Call MsgBox(strMsg, (vbInformation + vbOKOnly), "Confirm")
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Load
' 機  能：ﾌｫｰﾑﾛｰﾄﾞ処理
' 引  数：なし
' 戻り値：なし
' 備  考：このﾓｼﾞｭｰﾙの初期化を行う
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Load()

    Dim pOpal   As New OpalClass
    
    
    FmintInit = 0
    mblnCritical = False
    mblnView = False
    mblnActive = False
    mblnBooted = False
    
    timCycle.Enabled = False
    
    ' HOST系ﾛｸﾞ機能のｲﾝｽﾀﾝｽ生成と設定
    Set mclsLog = New EventsLogClass
    
    If pOpal.ForceDirectories(MDEF_LOG_PATH) Then
        With mclsLog
            .HistoryMax = MDEF_EVTLOG_HMAX
            .RecordMax = MDEF_EVTLOG_RMAX
            .TitleText = MDEF_EVTLOG_TITLE
            .LogLabel = "Event Log"
            .LogMSec = True
            .LogPathName = MDEF_LOG_PATH
            .LogFileName = MDEF_EVTLOG_FILE
            Call .LogStart
        End With
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_QueryUnload
' 機  能：ﾌｫｰﾑｱﾝﾛｰﾄﾞ直前ｲﾍﾞﾝﾄ
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    Dim blnMode As Boolean
    
    
    blnMode = False
    Select Case UnloadMode
    
        Case vbFormControlMenu
            Call Me.LogPrint("SemiControl.Form_QueryUnload: select [Close] on the control menu or press the end button (reject)")
            Cancel = 1
            
        Case vbFormCode
            Call Me.LogPrint("SemiControl.Form_QueryUnload: termination processing is executed on code (permission)")
            Cancel = 0
            blnMode = True
            
        Case vbAppWindows
            Call Me.LogPrint("SemiControl.Form_QueryUnload: Detects the end of Windows (forced permission)")
            Cancel = 0
            
        Case vbAppTaskManager
            Call Me.LogPrint("SemiControl.Form_QueryUnload: task manager is notified of termination (forced permission)")
            Cancel = 0
            
        Case vbFormMDIForm
            Call Me.LogPrint("SemiControl.Form_QueryUnload: owner control is about to finish (reject)")
            Cancel = 1
            
        Case vbFormOwner
            Call Me.LogPrint("SemiControl.Form_QueryUnload: owner control closed (rejected)")
            Cancel = 1
            
    End Select
    
    If Cancel = 0 Then
        If blnMode Then
            Call Me.LogPrint("SemiControl.Form_QueryUnload:ending by termination sequence")
        Else
            Call Me.LogPrint("SemiControl.Form_QueryUnload: implement forced termination")
        End If
    Else
        Call Me.Hide
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Resize
' 機  能：表示ｻｲｽﾞ変化
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Resize()

    If Not mblnActive Then
        Exit Sub
    End If
    
    txtDisp.Top = 0
    txtDisp.Left = 0
    txtDisp.Width = Me.ScaleWidth
    txtDisp.Height = Me.ScaleHeight
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Unload
' 機  能：ﾌｫｰﾑｱﾝﾛｰﾄﾞ処理
' 引  数：なし
' 戻り値：なし
' 備  考：このﾓｼﾞｭｰﾙの完全終了を行う
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Unload(Cancel As Integer)

    ' ※ 基本事項：この関数に処理が及んだ場合、正常なら全てのｲﾝｽﾀﾝｽやﾃﾞｰﾀは
    '           　 直ちに開放しても良い状態に処理されている。
    '              例外は、停電検出など強制的な終了手順を実施する場合のみであり、
    '              こうした緊急終了時はｲﾝｽﾀﾝｽやﾃﾞｰﾀが残存している可能性があるため、ここで開放している

    mblnBooted = False
    mblnCritical = False
    
    Call Me.LogPrint("SemiControl.Form_Unload: Opening process of SEMI control module", True)

    If FmintInit <> 0 Then
        Call Me.LogPrint("SemiControl.Form_Unload: Processing of data that has not been released")
        Call Me.ExecTerminate
    End If
        
    ' ﾛｸﾞ停止
    If Not (mclsLog Is Nothing) Then
        Call mclsLog.LogStop
        Set mclsLog = Nothing
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SessionCtrl_NotifyEvent
' 機  能：ｾｯｼｮﾝﾕﾆｯﾄからのｲﾍﾞﾝﾄ通知受け取り
' 引  数：E_SessionEventKindStatus : ｲﾍﾞﾝﾄ種別ｺｰﾄﾞ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub SessionCtrl_NotifyEvent(ByVal enmEvtKind As E_SessionEventKindStatus)

    Select Case enmEvtKind
        Case E_SessionEventKindStatus.seks_T5Over       '  T5超過 (※1)
            Call zsubPrint("Excessive T5")
            
        Case E_SessionEventKindStatus.seks_ChgConnect   '  接続状態変化
            Select Case SessionCtrl.Status_Connect
                Case E_SessionConnectStatus.eSCS_Connected
                    Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: connection completed")
                    Call zsubPrint("Connection completed")
                    
                Case E_SessionConnectStatus.eSCS_DisConnect
                    Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: disconnect completed")
                    Call zsubPrint("disconnect completed")
                    
                Case E_SessionConnectStatus.eSCS_WaitEstablish
                    Call zsubPrint("In connection state transition")
                    
                Case Else
                    Call zsubPrint("Unknown connection status")
            End Select
                
        Case E_SessionEventKindStatus.seks_ChgSelect    '  ｾﾚｸﾄ状態変化 (※1)
            Select Case SessionCtrl.Status_Selected
                Case E_SessionSelectStatus.eSSS_Select
                    Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: selection completed")
                    Call zsubPrint("Selection completed")
                    
                Case E_SessionSelectStatus.eSSS_Deselect
                    Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: selection completed")
                    Call zsubPrint("Non-selection completed")
                    
                Case E_SessionSelectStatus.eSSS_WaitSelect
                    Call zsubPrint("In the selected state transition")
                    
                Case Else
                    Call zsubPrint("Unknown selection status")
            End Select
        Case E_SessionEventKindStatus.seks_RecvLink     '  LinkReqの応答を正常に受けた (※1)
            Call zsubPrint("Link confirmation")
            
        Case E_SessionEventKindStatus.seks_RecvReject   '  Reject通知を受けた (※1)
            Call zsubPrint("Reject notice")
            
        Case E_SessionEventKindStatus.seks_RecvAbort    '  受信ｱﾎﾞｰﾄ (SxF0) が発生
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: abort function reception", True)
            Call zsubPrint("Abort function reception")
            
        Case E_SessionEventKindStatus.seks_RecvIllegal  '  ﾍｯﾀﾞ判定不能なﾒｯｾｰｼﾞを受けた (ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝとして信頼できないもの)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: abnormal data reception", True)
            Call zsubPrint("Abnormal data reception")
            
        Case E_SessionEventKindStatus.seks_RecvUnPlan   '  期待した時期以外に正規1次ﾒｯｾｰｼﾞを受信した
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: out of order message reception", True)
            Call zsubPrint("Out of order message reception")
            
        Case E_SessionEventKindStatus.seks_RecvUDN      '  ｾｯｼｮﾝ/ﾃﾞﾊﾞｲｽ ID 不一致ﾒｯｾｰｼﾞを受信
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: session/device number does not match", True)
            Call zsubPrint("Session/device number does not match")
            
        Case E_SessionEventKindStatus.seks_RecvUSN      '  未定義ｽﾄﾘｰﾑ 受信
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: undefined stream reception", True)
            Call zsubPrint("Undefined stream reception")
            
        Case E_SessionEventKindStatus.seks_RecvUFN      '  未定義ﾌｧﾝｸｼｮﾝ 受信
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: undefined function receiving", True)
            Call zsubPrint("Undefined function receiving")         '''' ("未定義ファンクション受信")
            
        Case E_SessionEventKindStatus.seks_RecvIDN      '  ﾃﾞｰﾀ異常ﾒｯｾｰｼﾞ 受信
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: abnormal format", True)
            Call zsubPrint("Formatted unauthorized reception")
            
        Case E_SessionEventKindStatus.seks_RecvDLN      '  ﾃﾞｰﾀ長が多すぎるﾒｯｾｰｼﾞ 受信
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: incorrect data length", True)
            Call zsubPrint("Wrong data length reception")
            
        Case E_SessionEventKindStatus.seks_RecvT1Over   '  受信T1超過 (※2)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: T1 exceeded the standard", True)
            Call zsubPrint("Receive T1 excess")
            
        Case E_SessionEventKindStatus.seks_RecvT2Over   '  受信T2超過 (※2)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: T2 exceeded the standard", True)
            Call zsubPrint("Receive T2 excess")
            
        Case E_SessionEventKindStatus.seks_RecvT3Over   '  受信T3超過 (※2)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: T3 exceeded the standard", True)
            Call zsubPrint("Receive T3 excess")
            
        Case E_SessionEventKindStatus.seks_RecvT4Over   '  受信T4超過 (※2)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: T4 exceeded the standard", True)
            Call zsubPrint("Receive T4 excess")
            
        Case E_SessionEventKindStatus.seks_RecvT6Over   '  受信T6超過 (※1)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent:T6 exceeded the standard", True)
            Call zsubPrint("Receive T6 excess")
            
        Case E_SessionEventKindStatus.seks_RecvT7Over   '  受信T7超過 (※1)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: T7 exceeded the standard", True)
            Call zsubPrint("Receive T7 excess")
            
        Case E_SessionEventKindStatus.seks_RecvT8Over   '  受信T8超過 (※1)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: T8 exceeded the standard", True)
            Call zsubPrint("Receive T8 excess")
            
        Case E_SessionEventKindStatus.seks_SendAbort    '  送信ｱﾎﾞｰﾄ (送信不良) が発生
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: transmission error", True)
            Call zsubPrint("Transmission error")
            
        Case E_SessionEventKindStatus.seks_SendRtyOver  '  送信試行回数超過 (※2)
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: the number of transmission attempts exceeds the number of retries", True)
            Call zsubPrint("The number of transmission attempts exceeds the number of retries")
            
        Case E_SessionEventKindStatus.seks_Terminate    '  ｾｯｼｮﾝ機能の完全停止完了
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: session stopped", True)
            Call zsubPrint("Session stop")
            
        Case Else
            Call Me.LogPrint("SemiControl.SessionCtrl_NotifyEvent: unknown event", True)
            Call zsubPrint("Invalid event｡G" & Trim(CStr(enmEvtKind)))
            
    End Select
    
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SessionCtrl_NotifyHandleCreate
' 機  能：ｾｯｼｮﾝﾕﾆｯﾄからのﾊﾝﾄﾞﾙ生成通知受け取り
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub SessionCtrl_NotifyHandleCreate(ByVal lngSeqHandle As Long)

    Dim lngAns  As Long
    
    
    lngAns = mclsSeqStack.Add(lngSeqHandle)
    If lngAns < 0 Then
        Call Me.LogPrint("SemiControl.SessionCtrl_NotifyHandleCreate: sequence handle can not be stored", True)
        Exit Sub
    End If
    
    Call zsubProcessEvent(lngAns)
    
End Sub
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ChargeEvent
' 機  能：外部ﾕﾆｯﾄからのﾊﾝﾄﾞﾙ受け取り
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ChargeEvent(ByVal lngSeqHandle As Long)

    Dim lngAns  As Long
    
    
    lngAns = mclsSeqStack.Add(lngSeqHandle)
    If lngAns < 0 Then
        Call Me.LogPrint("SemiControl.ChargeEvent: sequence handle can not be stored", True)
        Exit Sub
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SessionCtrl_NotifyHandleUpdate
' 機  能：ｾｯｼｮﾝﾕﾆｯﾄからのﾊﾝﾄﾞﾙ更新通知受け取り
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub SessionCtrl_NotifyHandleUpdate(ByVal lngSeqHandle As Long)

    Dim lngIndex    As Long
    
    ' ｽﾀｯｸから検索
    lngIndex = 0
    Do While (lngIndex < mclsSeqStack.Count)
        If mclsSeqStack.Numeric(lngIndex) = lngSeqHandle Then
            ' ｽﾀｯｸ番号をﾌﾟﾛｾｽﾙｰﾁﾝへ引き継ぐ
            Call zsubProcessEvent(lngIndex)
            Exit Do
        End If
        lngIndex = lngIndex + 1
    Loop
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SessionCtrl_NotifyMsgMon
' 機  能：ｾｯｼｮﾝﾕﾆｯﾄからの表示ｲﾍﾞﾝﾄ通知受け取り
' 引  数：String : 表示ﾃﾞｰﾀ ( '|' 記号改行のﾃｷｽﾄ)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub SessionCtrl_NotifyMsgMon(ByVal strPipeFeedString As String)

    Dim strCategoly As String

    
    ' 本関数に引き渡されるﾃｷｽﾄの一覧
    '
    ' 正常送受信 (SECS型)  振り分けは 'sXXfXX SEND' とか 'sXXfXX RECV' で可能
    ' 00/00/00 00:00:00 sXXfXX SEND,sXXfXX Wbit:1 H>E BlockCount:1 (Single) Device:0000 SysByte:00000001 MsgSize:28byte.|L,2|  1. Ascii[6] = "SEFA. "|  2. Ascii[6] = "090319"
    ' 00/00/00 00:00:00 sXXfXX RECV,sXXfXX Wbit:0 H>E BlockCount:1 (Single) Device:0000 SysByte:00000001 MsgSize:17byte.|L,2|  1. Binary[1] = { 00 }|  2. L,0
    '
    ' 正常送受信 (HSMS型)  振り分けは 'sXXfXX SEND' とか 'sXXfXX RECV' で可能
    ' 00/00/00 00:00:00 sXXfXX RECV,sXXfXX Wbit:1 Session:0000 SysByte:00000001 MsgSize:12byte.|L,0
    ' 00/00/00 00:00:00 sXXfXX SEND,sXXfXX Wbit:0 Session:0000 SysByte:00000001 MsgSize:33byte.|L,2|  1. Binary[1] = { 00 }|  2. L,2|       1. Ascii[6] = "SEFA. "|       2. Ascii[6] = "090401"
    '
    ' 異常 (SECS/HSMS共通でSF番号判定可能なもの)   振り分けは 上記以外かつ 'sXXfXX' で可能
    ' 00/00/00 00:00:00 sXXfXX RECV ERROR,(不定)
    ' 00/00/00 00:00:00 sXXfXX RECV OTHER,(不定)
    ' 00/00/00 00:00:00 sXXfXX SEND ALERT,(不定)
    ' 00/00/00 00:00:00 sXXfXX SEND ERROR,(不定)
    ' 00/00/00 00:00:00 sXXfXX SEND OTHER,(不定)
    ' 00/00/00 00:00:00 sXXfXX Receive at OFF-LINE
    ' 00/00/00 00:00:00 sXXfXX Receive at Abnormal Scenario
    ' 00/00/00 00:00:00 sXXfXX Reply time out
    ' 00/00/00 00:00:00 sXXfXX Receive data too long
    ' 00/00/00 00:00:00 sXXfXX Receive data illegal
    ' 00/00/00 00:00:00 sXXfXX Unrecognized device ID
    ' 00/00/00 00:00:00 sXXfXX Unrecognized stream type
    ' 00/00/00 00:00:00 sXXfXX Unrecognized function type
    ' 00/00/00 00:00:00 sXXfXX Abort function receive
    '
    ' 通信制御 (HSMSで制御ﾒｯｾｰｼﾞを表す)   振り分けは 'SEND' もしくは 'RECV' で可能
    ' 00/00/00 00:00:00 Send Select Request
    ' 00/00/00 00:00:00 Send Select Permit
    ' 00/00/00 00:00:00 Send Select Refuse
    ' 00/00/00 00:00:00 Send Deselect Request
    ' 00/00/00 00:00:00 Send Deselect Permit
    ' 00/00/00 00:00:00 Send Deselect Refuse
    ' 00/00/00 00:00:00 Send Link Request
    ' 00/00/00 00:00:00 Send Link Response
    ' 00/00/00 00:00:00 Send Separate
    ' 00/00/00 00:00:00 Send Reject
    ' 00/00/00 00:00:00 Recv Select Request
    ' 00/00/00 00:00:00 Recv Select Permit
    ' 00/00/00 00:00:00 Recv Select Refuse
    ' 00/00/00 00:00:00 Recv Deselect Request
    ' 00/00/00 00:00:00 Recv Deselect Permit
    ' 00/00/00 00:00:00 Recv Deselect Refuse
    ' 00/00/00 00:00:00 Recv Link Request
    ' 00/00/00 00:00:00 Recv Link Response
    ' 00/00/00 00:00:00 Recv Separate
    ' 00/00/00 00:00:00 Recv Reject
    '
    ' 回線制御 (SECS/HSMS共通で制御ﾒｯｾｰｼﾞを表す)   振り分けは 'Connected' などのｷｰﾜｰﾄﾞ一致で (^^ゞ
    ' 00/00/00 00:00:00 Connected
    ' 00/00/00 00:00:00 Disconnect
    ' 00/00/00 00:00:00 Deselected
    ' 00/00/00 00:00:00 Connect timeout
    ' 00/00/00 00:00:00 Selected
    '
    ' 異常 (SECS/HSMS共通でSF番号不明なもの)  振り分けは上記の全て以外
    ' 00/00/00 00:00:00 Receive header NG
    ' 00/00/00 00:00:00 Receive length NG
    ' 00/00/00 00:00:00 Receive checksum NG
    ' 00/00/00 00:00:00 Receive reserve S-type
    ' 00/00/00 00:00:00 T1 Timeout
    ' 00/00/00 00:00:00 T2 Timeout
    ' 00/00/00 00:00:00 T4 Timeout
    ' 00/00/00 00:00:00 T5 Timeout
    ' 00/00/00 00:00:00 T6 Timeout
    ' 00/00/00 00:00:00 T7 Timeout
    ' 00/00/00 00:00:00 T8 Timeout
    '
    
    ' 振分例
    If (strPipeFeedString Like "##/##/## ##:##:## s##f## SEND,*") Or _
       (strPipeFeedString Like "##/##/## ##:##:## s##f## RECV,*") Then
        ' 正常送受信 (SECS/HSMS共通)
        strCategoly = "正常送受"
        
    ElseIf (strPipeFeedString Like "##/##/## ##:##:## s##f## *") Then
        ' 送受信異常 (SECS/HSMS共通でSF番号判定可能なもの)
        strCategoly = "異常送受"
    
    ElseIf (strPipeFeedString Like "##/##/## ##:##:## Send *") Or _
           (strPipeFeedString Like "##/##/## ##:##:## Recv *") Then
        ' 通信制御 (HSMSで制御ﾒｯｾｰｼﾞを表す)
        strCategoly = "制御通信"
    
    ElseIf (strPipeFeedString Like "##/##/## ##:##:## Connect ") Or _
           (strPipeFeedString Like "##/##/## ##:##:## Connected ") Or _
           (strPipeFeedString Like "##/##/## ##:##:## Disconnect ") Or _
           (strPipeFeedString Like "##/##/## ##:##:## Deselected ") Or _
           (strPipeFeedString Like "##/##/## ##:##:## Connect timeout ") Or _
           (strPipeFeedString Like "##/##/## ##:##:## Selected ") Then
        ' 回線制御 (SECS/HSMS共通で制御ﾒｯｾｰｼﾞを表す)
        strCategoly = "回線制御"
    
    Else
        ' 異常 (SECS/HSMS共通でSF番号不明なもの)
        strCategoly = "他の異常"
        
    End If
    
    
    ' ﾓﾆﾀｰへ渡すのはここで
    Call g_frmHostMonitor.UpdateList(strPipeFeedString)
    
    
    ' 表示ﾓｰﾄﾞONなら自身にも表示
    If mblnView Then
        Call zsubPrint(strCategoly & ":" & strPipeFeedString)
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：timCycle_Timer
' 機  能：周回ﾀｲﾏｰ
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub timCycle_Timer()

    Dim strTime     As String

    timCycle.Enabled = False
            
    ' 現在時刻をSVID変数へｾｯﾄ
    If Not (g_clsStatusCtrl Is Nothing) Then
        strTime$ = GetNowTime_TimeFormat
        If strTime$ <> m_strNowTime$ Then
            m_strNowTime$ = strTime$
            Call g_clsStatusCtrl.SetSVID_Clock(strTime$)
        End If
    End If
    
    ' Selectedが成立している時の処理
    If Me.SessionCtrl.Status_Selected = E_SessionSelectStatus.eSSS_Select Then
        
        Call zsubCycleEstablish             ' ESTABLISH管理
        Call zsubControlState               ' コントロール状態管理
        Call zsubCycleSessionErr            ' ｾｯｼｮﾝｴﾗｰ対応管理
        Call g_clsEcidCtrl.ExecUpdateEcid   ' ECID変更更新
        Call g_clsTraceCtrl.CycleTrace      ' ﾄﾚｰｽ報告時期更新
        
    Else
        ' 念のためESTABLISH制御状態をクリアしておく
        If Status_Establish <> E_EstablishControlState.eecs_NoOperation Then
            Call Me.EstablishStop&
        End If
    End If
    
    ' ｾｯｼｮﾝの稼動と無関係に常時行う処理
    
    Call zsubCycleStackCtrl         ' ｽﾀｯｸ管理

    timCycle.Enabled = True
    
End Sub
